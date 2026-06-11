# Preprocess-GroupData.ps1
# Converts GroupMemberships.csv to JSON for the web application

$scriptPath = Split-Path -Parent $MyInvocation.MyCommand.Path
$csvPath = Join-Path $scriptPath "GroupMemberships.csv"
$jsonPath = Join-Path $scriptPath "data.js"

if (-not (Test-Path $csvPath)) {
    Write-Error "GroupMemberships.csv not found at: $csvPath"
    exit 1
}

Write-Host "Reading CSV file..." -ForegroundColor Cyan
$data = Import-Csv -Path $csvPath

Write-Host "Processing $($data.Count) records..." -ForegroundColor Cyan

# Group the data
$groups = @{}

foreach ($row in $data) {
    $groupName = $row.GroupName
    if (-not $groupName) { $groupName = $row.GroupID }
    if (-not $groupName) { continue }

    if (-not $groups.ContainsKey($groupName)) {
        $groups[$groupName] = @{
            name = $groupName
            scope = $row.GroupScope
            members = @()
        }
    }

    $groups[$groupName].members += @{
        id = $row.MemberID
        name = $row.MemberName
        type = $row.MemberType
        displayName = $row.DisplayName
        title = $row.Title
        department = $row.Department
        email = $row.Email
        enabled = $row.Enabled
    }
}

# Convert to array and sort
$groupsArray = $groups.Values | Sort-Object { $_.name }

# Calculate stats
$totalGroups = $groupsArray.Count
$totalMembers = ($groupsArray | ForEach-Object { $_.members.Count } | Measure-Object -Sum).Sum

Write-Host "Found $totalGroups groups with $totalMembers total memberships" -ForegroundColor Green

# Output as JavaScript variable
$json = $groupsArray | ConvertTo-Json -Depth 4 -Compress
$jsContent = "const GROUP_DATA = $json;"

$jsContent | Out-File -FilePath $jsonPath -Encoding UTF8

Write-Host "Output written to: $jsonPath" -ForegroundColor Green
Write-Host "Done!" -ForegroundColor Cyan
