# Import the Sharegate module
Import-Module Sharegate

# Path to the CSV file
$csvFilePath = "C:\Migration\SharePoint-OneDrive-Teams-Migration Mapping.csv"

# Read the CSV file
$rows = Import-Csv -Path $csvFilePath

# Create a new MappingSettings object
$mappingSettings = New-MappingSettings

# Iterate over each row in the CSV
foreach ($row in $rows) {
    # Read the Email column (source)
    $source = $row.Email

    # Read the "Temporary UPN" column (target)
    $target = $row."Temporary UPN"

    # Map the user and group settings
    $mappingSettings = Set-UserAndGroupMapping -MappingSettings $mappingSettings -Source $source -Destination $target

    
    # Read the Email column (source)
    $source = $row."Email Default Domain"

    # Read the "Temporary UPN" column (target)
    $target = $row."Temporary UPN"

    # Map the user and group settings
    $mappingSettings = Set-UserAndGroupMapping -MappingSettings $mappingSettings -Source $source -Destination $target

    # Optionally output the source value for debugging
    Write-Output $source
}



# Set unresolved users or groups to the destination "SHAREPOINT\system"
$mappingSettings = Set-UserAndGroupMapping -MappingSettings $mappingSettings -UnresolvedUserOrGroup -Destination "SHAREPOINT\system" 

# Export the mapping settings to a file
Export-UserAndGroupMapping -MappingSettings $mappingSettings -Path "C:\Migration\MappingFile-Post-Cutover" -Overwrite
