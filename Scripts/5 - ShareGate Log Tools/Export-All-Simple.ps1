Import-Module ShareGate
$sessions = Find-CopySessions
New-Item -ItemType Directory -Path ".\Exported Logs" -Force | Out-Null
for ($i = 0; $i -lt $sessions.Count; $i++) {
    Write-Progress -Activity "Exporting ShareGate Logs" -Status "$($sessions[$i].Id)" -PercentComplete (($i / $sessions.Count) * 100)
    Export-Report $sessions[$i] -Path ".\Exported Logs\$($sessions[$i].Id).csv" -Overwrite
}
Write-Progress -Activity "Exporting ShareGate Logs" -Completed
Write-Host "Exported $($sessions.Count) sessions to 'Exported Logs' folder" -ForegroundColor Green
