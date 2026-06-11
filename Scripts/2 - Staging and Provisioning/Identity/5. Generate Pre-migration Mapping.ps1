Import-Module Sharegate

$ErrorActionPreference = "Stop"
$FilePath = ".\User Mapping.xlsx" # TODO: User mapping is exported for Quest

$mappingRows = Import-Excel -Path $FilePath
$mappingRows.Count

$mappingSettings = New-MappingSettings

# Import existing mapping that contains security groups and M365 groups mapping:
Import-UserAndGroupMapping -MappingSettings $mappingSettings -Path ".\Premigration Mappings All Groups.sgum"
foreach ($row in $mappingRows) {
    $results = Set-UserAndGroupMapping -MappingSettings $mappingSettings -Source $row.'Source UPN' -Destination $row.'Target UPN'
    $row.'Source UPN' 
}

# Export the final mapping that contains users as well as security groups and M365 groups:
Export-UserAndGroupMapping -MappingSettings $mappingSettings -Path ".\Premigration Mappings All Groups.sgum"