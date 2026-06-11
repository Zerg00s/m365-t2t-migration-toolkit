param (
    [string]$Path
)

$host.ui.RawUI.WindowTitle = "Unblock Files"

Write-Host ""
Write-Host "=== Unblock All Toolkit Files ===" -ForegroundColor "Cyan"
Write-Host ""

# The .bat passes the package root (one level up from this folder).
$target = (Resolve-Path $Path).Path

$files = Get-ChildItem -Path $target -Recurse -File
Write-Host "Found $($files.Count) files in:" -ForegroundColor "White"
Write-Host "  $target" -ForegroundColor "White"
Write-Host ""

$unblocked = 0
foreach ($file in $files) {
    $zone = Get-Item $file.FullName -Stream "Zone.Identifier" -ErrorAction SilentlyContinue
    if ($zone) {
        Unblock-File -Path $file.FullName
        Write-Host "  Unblocked: $($file.FullName -replace [regex]::Escape($target), '.')" -ForegroundColor "Green"
        $unblocked++
    }
}

Write-Host ""
if ($unblocked -eq 0) {
    Write-Host "No blocked files found. All clear!" -ForegroundColor "Green"
} else {
    Write-Host "Unblocked $unblocked file(s)." -ForegroundColor "Green"
}
Write-Host ""
