
# Check if PAC CLI is available
if (-not (Get-Command pac -ErrorAction SilentlyContinue)) {
    throw "PAC CLI is not installed or not in PATH. Please install PAC CLI and try again."
}

# Function to execute a PAC CLI fetch command using an existing XML file.
# The function accepts the XML file name and the output file name.
function Execute-PacFetch {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [string]$fetchXmlFileName,
        
        [Parameter(Mandatory = $true)]
        [string]$outputFileName
    )
    
    # Validate that the XML file exists in the current folder
    if (-not (Test-Path -Path $fetchXmlFileName)) {
        throw "The FetchXML file '$fetchXmlFileName' was not found in the current directory."
    }
    
    Write-Verbose "Using FetchXML file: $fetchXmlFileName..."
    
    # Execute the PAC CLI fetch command directly using the provided XML file
    $output = & pac env fetch --xmlFile $fetchXmlFileName
    if ($LASTEXITCODE -ne 0) {
        throw "Failed to execute the fetch command. Check your Dataverse environment authentication and try again."
    }
    
    # Combine output lines into a single string and save it to the output file with UTF8 encoding
    $jsonOutput = $output -join "`n"
    Set-Content -Path $outputFileName -Value $jsonOutput -Encoding UTF8
    Write-Host "Results saved to '$outputFileName'"
}

# Execute the PAC fetch commands with the respective XML and JSON file names.

Execute-PacFetch -fetchXmlFileName "modeldrivenAppsFetchXml.xml" -outputFileName "modeldrivenapps.txt" #ok
Write-Host "All fetch commands executed successfully."
 