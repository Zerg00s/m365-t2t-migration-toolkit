# Import required module
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "ImportExcel module not found. Installing..." -ForegroundColor Yellow
    Install-Module -Name ImportExcel -Force -Scope CurrentUser
}

# Import the Excel file
$excelFile = '.\Contoso All Groups from ODM.xlsx'
$outputXmlFile = '.\ShareGate_M365Groups_Mapping.xml'

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "ShareGate M365 Group Identity Mapping Generator" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

Write-Host "Reading Excel file: $excelFile" -ForegroundColor Green
$rows = Import-Excel $excelFile

Write-Host "Total rows found: $($rows.Count)" -ForegroundColor Green
Write-Host ""

# Create XML document
$xmlDoc = New-Object System.Xml.XmlDocument
$xmlDeclaration = $xmlDoc.CreateXmlDeclaration("1.0", $null, $null)
$xmlDoc.AppendChild($xmlDeclaration) | Out-Null

# Create root element with namespaces
$root = $xmlDoc.CreateElement("UserAndGroupMappings")
$root.SetAttribute("xmlns:xsd", "http://www.w3.org/2001/XMLSchema")
$root.SetAttribute("xmlns:xsi", "http://www.w3.org/2001/XMLSchema-instance")
$xmlDoc.AppendChild($root) | Out-Null

# Add the Unresolved element (keeping as-is per requirements)
$unresolved = $xmlDoc.CreateElement("Unresolved")
$unresolved.SetAttribute("AccountName", "i:0#.f|membership|svc-migration@fabrikam.onmicrosoft.com")
$unresolved.SetAttribute("DisplayName", "Sharepoint Migration ")
$unresolved.SetAttribute("PrincipalType", "User")
$root.AppendChild($unresolved) | Out-Null

# Create Mappings container
$mappings = $xmlDoc.CreateElement("Mappings")
$root.AppendChild($mappings) | Out-Null

# Process each row
$processedCount = 0
$skippedCount = 0

Write-Host "Processing groups..." -ForegroundColor Yellow
Write-Host "----------------------------------------" -ForegroundColor Gray

foreach ($row in $rows) {
    $sourceName = $row.'Source Name'
    $sourceGroupId = $row.'GroupId'
    $targetGroupId = $row.'Target GroupId'
    
    # Check if required fields are present
    if ([string]::IsNullOrWhiteSpace($sourceGroupId)) {
        $skippedCount++
        Write-Host "  [SKIPPED] Row $($processedCount + $skippedCount) - Missing Source GroupId for '$sourceName'" -ForegroundColor Red
        continue
    }
    
    if ([string]::IsNullOrWhiteSpace($targetGroupId)) {
        $skippedCount++
        Write-Host "  [SKIPPED] Row $($processedCount + $skippedCount) - Missing Target GroupId for '$sourceName'" -ForegroundColor Red
        continue
    }
    
    if ([string]::IsNullOrWhiteSpace($sourceName)) {
        $skippedCount++
        Write-Host "  [SKIPPED] Row $($processedCount + $skippedCount) - Missing Source Name" -ForegroundColor Red
        continue
    }
    
    # Create mapping element
    $mapping = $xmlDoc.CreateElement("Mapping")
    
    # Create Source element
    $source = $xmlDoc.CreateElement("Source")
    $source.SetAttribute("AccountName", "c:0o.c|federateddirectoryclaimprovider|$($sourceGroupId.ToLower())")
    $source.SetAttribute("DisplayName", $sourceName)
    $source.SetAttribute("PrincipalType", "SecurityGroup")
    $mapping.AppendChild($source) | Out-Null
    
    # Create Destination element
    $destination = $xmlDoc.CreateElement("Destination")
    $destination.SetAttribute("AccountName", "c:0o.c|federateddirectoryclaimprovider|$($targetGroupId.ToLower())")
    $destination.SetAttribute("DisplayName", $sourceName)  # Using same display name for destination
    $destination.SetAttribute("PrincipalType", "SecurityGroup")
    $mapping.AppendChild($destination) | Out-Null
    
    # Add mapping to mappings container
    $mappings.AppendChild($mapping) | Out-Null
    
    $processedCount++
    Write-Host "  [MAPPED] '$sourceName' (Source: $sourceGroupId -> Target: $targetGroupId)" -ForegroundColor Green
}

Write-Host "----------------------------------------" -ForegroundColor Gray
Write-Host ""

# Save the XML file with proper formatting
$settings = New-Object System.Xml.XmlWriterSettings
$settings.Indent = $true
$settings.IndentChars = "  "
$settings.NewLineChars = "`r`n"
$settings.NewLineHandling = [System.Xml.NewLineHandling]::Replace

$writer = [System.Xml.XmlWriter]::Create($outputXmlFile, $settings)
$xmlDoc.Save($writer)
$writer.Close()

# Display summary
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Processing Complete!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Total rows in Excel: $($rows.Count)" -ForegroundColor White
Write-Host "  Successfully mapped: $processedCount" -ForegroundColor Green
Write-Host "  Skipped (missing data): $skippedCount" -ForegroundColor Yellow
Write-Host ""
Write-Host "Output file saved: $outputXmlFile" -ForegroundColor Green
Write-Host ""

# Display a sample of the generated XML
Write-Host "Sample of generated XML:" -ForegroundColor Cyan
Write-Host "----------------------------------------" -ForegroundColor Gray
Get-Content $outputXmlFile -Head 20 | Write-Host -ForegroundColor DarkGray
Write-Host "..." -ForegroundColor DarkGray
Write-Host "----------------------------------------" -ForegroundColor Gray