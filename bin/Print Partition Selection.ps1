param(
    [int]$SelectedDisk = 1,
    [int]$SelectedPartition = 0
)

function Convert-Size($bytes) {
    if ($bytes -ge 1GB) { return ("{0:N2} GB" -f ($bytes/1GB)) }
    elseif ($bytes -ge 1MB) { return ("{0:N2} MB" -f ($bytes/1MB)) }
    elseif ($Bytes -ge 1KB) { return ("{0:N2} KB" -f ($bytes/1KB)) }
    else { return ("$bytes B") }
}

# --- 1. DISKPART: Get Authoritative Partition List for Reference ---

# Create diskpart script and get output
$DiskpartScript = "select disk $SelectedDisk`nlist partition" 
$DiskpartOutput = $DiskpartScript | diskpart.exe 
$Regex = '^ *Partition (\d+)\s+(.+?)\s+(\d+)\s+(MB|GB|KB)'

# Gather list of ALL diskpart partitions
$DiskpartPartitions = $DiskpartOutput | Select-String -Pattern $Regex | ForEach-Object {
    # eg. Partition 1    Reserved            15 MB    17 KB
    if ($_.ToString() -match $Regex) {
        # Convert size to bytes for comparison
        $SizeInBytes = "$([int]$matches[3])$($matches[4])"/1

        [PSCustomObject]@{
            # Diskpart partitions start at 1, so the index is the matched number
            Index = [int]$matches[1]	# 1
            Type = $matches[2].Trim()	# Reserved
            SizeRaw = $SizeInBytes		# 15728640
            SizeFormatted = "$($matches[3]) $($matches[4])" # 15 MB
            Used = $false # Flag to ensure one-to-one matching
        }
    }
} | Sort-Object Index # Ensure list is sequential

# --- 2. WMI Volumes (for fallback matching by size)

$AllVolumes = Get-WmiObject -Class Win32_Volume | Select-Object DriveLetter, Label, FileSystem, 
@{N='CapacityGB'; E={[Math]::Round($_.Capacity / 1GB, 2)}},
@{N='Used'; E={$false}} # Flag to ensure one-to-one mapping in the fallback

# Define a tolerance for matching sizes
$Tolerance = 0.02
$FinalOutput = @()
$Index = 0
$PrevDisk

# --- 3. CORE WMI LOOP ---

Get-WmiObject -Class Win32_DiskPartition | #Where-Object DiskIndex -EQ $SelectedDisk |
    Sort-Object DiskIndex, Index |
    ForEach-Object {
        $partition = $_
        
        $DriveLetter = ""; $VolumeLabel = ""; $FileSystem  = ""; $LogicalDisk = $null
        
        $PartitionSizeGB = [Math]::Round($partition.Size / 1GB, 2)

        if ($partition.DiskIndex -ne $PrevDisk) { $Index = 0; $PrevDisk= $partition.DiskIndex}

        $MatchedVolume = $AllVolumes | Where-Object { 
            $_.Used -eq $false -and ([Math]::Abs($_.CapacityGB - $PartitionSizeGB) -le 0.01)
        } | Select-Object -First 1
        
        # *** 3a. PROXIMITY CHECK FOR MISSING RESERVED PARTITIONS ***

        Do {
            # Find the Diskpart partition same as DiskPart Index, which is Reserved and has NOT been used.
            $DiskpartPartition = $DiskpartPartitions | Where-Object {
                $_.Used -eq $false -and $_.Index -eq ($Index +1) -and ($_.Type -eq 'Reserved' -or $_.Type -eq 'Unknown')
            } | Select-Object -First 1

            if ($DiskpartPartition) {
                $isSelected = ($_.DiskIndex -eq $SelectedDisk -and ($DiskpartPartition.Index - 1) -eq $SelectedPartition)

                # Inject the Reserved partition into the list before the current WMI partition
                $FinalOutput += [PSCustomObject]@{
                    DiskNum      = if ($isSelected) { "-> $($partition.DiskIndex)" } else { "   $($partition.DiskIndex)" }
                    PartNum      = $DiskpartPartition.Index - 1 # Use diskpart index for sequence
                    DriveLetter  = ""
                    VolumeName   = "Microsoft Reserved"
                    Size         = Convert-Size $DiskpartPartition.SizeRaw # Use Diskpart size
                    FileSystem   = "None"
                    IsActive     = $false
                    Type         = if ($isSelected) { "GPT: Reserved <-" } else { "GPT: Reserved" }
                }
                # Mark the diskpart partition as used
                $DiskpartPartition.Used = $true
                if ($MatchedVolume) {$MatchedVolume.Used = $true}
                $Index++
            }
        } While ($DiskpartPartition)
        
        # 1. *** PRIMARY METHOD: GetRelated("Win32_LogicalDisk") ***
        try {
            # This is the most stable link, but only works for drive-lettered partitions.
            $LogicalDisk = $partition.GetRelated("Win32_LogicalDisk")
        }
        catch { 
            # Suppress errors for partitions that don't have a drive letter (most of them)
        }

        $DiskObject = if ($LogicalDisk -is [System.Array]) {$LogicalDisk[0]} else {$LogicalDisk}
        
        # 2. *** PROCESS PRIMARY RESULT OR FALLBACK ***
        if ($LogicalDisk -ne $null -and $DiskObject.FileSystem -ne $null) {
            # WMI succeeded with the drive-lettered partition
            
            $DriveLetter = $DiskObject.DeviceID
            $VolumeLabel = $DiskObject.VolumeName
            $FileSystem  = $DiskObject.FileSystem

            if ($MatchedVolume) {$MatchedVolume.Used = $true}
        } 
        else {
            # WMI failed (no drive letter or link is broken) - use size-match FALLBACK
            
            # Search UNUSED volumes for a size match
            $FallbackVolume = $AllVolumes | Where-Object { 
                $_.Used -eq $false -and ([Math]::Abs($_.CapacityGB - $PartitionSizeGB) -le $Tolerance)
            } | Select-Object -First 1

            if ($FallbackVolume) {
                
                $DriveLetter = $FallbackVolume.DriveLetter
                $VolumeLabel = $FallbackVolume.Label
                $FileSystem  = $FallbackVolume.FileSystem
                
                # Mark the volume as USED to prevent double-matching
                $FallbackVolume.Used = $true
            }
        }

        $isSelected = ($_.DiskIndex -eq $SelectedDisk -and $Index -eq $SelectedPartition)
        
        # Create the custom object
        $FinalOutput += [PSCustomObject]@{
            DiskNum            = if ($isSelected) { "-> $($partition.DiskIndex)" } else { "   $($partition.DiskIndex)" }
            PartNum            = $Index
            DriveLetter        = $DriveLetter
            VolumeName         = $VolumeLabel
            Size               = Convert-Size $partition.Size
            FileSystem         = $FileSystem
            IsActive           = $partition.Bootable # <-- NEW PROPERTY ADDED HERE
            Type               = if ($isSelected) { "$($partition.Type) <-" } else { "$($partition.Type)" }
        }
        $Index++
    }

# --- 4. FINAL FORMATTING (Using the original list of objects) ---

$FinalOutput | Where-Object DiskNum -Like *$SelectedDisk |
    Format-Table  -AutoSize DiskNum,
        @{Label="PartNum"; Expression={$_.PartNum}; Align="Center"},
        @{Label="Drive"; Expression={$_.DriveLetter}; Align="Center"},
        VolumeName,
        @{Label="  Size   "; Expression={" $($_.Size) "}; Align="Right"}, # Fixed size separator line by padding header
        @{Label="FS   "; Expression={$_.FileSystem}},
        @{Label="IsActive"; Expression={$_.IsActive}},
        @{Label="Type           "; Expression={$_.Type}}
