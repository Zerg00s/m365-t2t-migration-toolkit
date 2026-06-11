Set-Location "C:\Migration\PowerShell\Waves"
# Load the CSV file containing the paths
$paths = Import-Csv -Path "All_waves.csv"

# Load existing results to avoid reprocessing
$outputPath = "OutputPaths-PST-Files.csv"
if (Test-Path $outputPath) {
    $existingResults = Import-Csv -Path $outputPath
} else {
    $existingResults = @()
}

# Total number of paths
$totalPaths = $paths.Count

# Process each path
for ($i = 0; $i -lt $totalPaths; $i++) {
    $path = $paths[$i].Path
    Write-Host $path

    # Skip processing if this path has already been processed
    if ($existingResults.Path -contains $path) {
        continue
    }

    # Check if the path exists
    if (Test-Path $path) {
        # Find all .pst files in the path
        $pstFiles = Get-ChildItem -Path $path -Recurse -Include *.pst -File -ErrorAction SilentlyContinue

        Write-Host $pstFiles

        foreach ($file in $pstFiles) {
            $result = [PSCustomObject]@{
                Name         = $file.Name
                Email        = $file.BaseName
                Path         = $file.FullName
                SizeInMB     = [math]::Round($file.Length / 1MB, 2)
                LastModified = $file.LastWriteTime
                Created      = $file.CreationTime
            }

            # Append the result to the existing results and export immediately
            $result | Export-Csv -Path $outputPath -NoTypeInformation -Append
        }
    }

    # Display progress
    Write-Progress -Activity "Processing Paths" -Status "Step $([math]::Round((($i+1) / $totalPaths) * 100)) of $totalPaths - $path" -PercentComplete (($i / $totalPaths) * 100)
}
