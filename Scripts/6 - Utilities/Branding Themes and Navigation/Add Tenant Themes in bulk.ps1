
# =========================================================
# Add Tenant Themes in bulk
# each theme is defined in a separate JSON file
# the name of the JSON file is used as the theme name
# =========================================================
# Site used to generate themes
# https://fluentuipr.z22.web.core.windows.net/heads/master/theming-designer/index.html
# =========================================================
#    VARIABLES
# =========================================================
$TenantURL = "https://yourtenant-admin.sharepoint.com" 
# ==========================================================

Connect-PnPOnline -Url $TenantURL -UseWebLogin

$themeFiles = Get-ChildItem -Path ".\Themes" -Filter "*.json"

for($i=0; $i -lt $themeFiles.Count; $i++) {
    $file = $themeFiles[$i]
    $themeName = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
    
    # Read the JSON content
    $jsonContent = Get-Content -Path $file.FullName -Raw
    $jsonObject = ConvertFrom-Json -InputObject $jsonContent
    
    # Manually convert to hashtable
    $color_palette = @{}
    
    # Convert properties to array first
    $properties = @($jsonObject.PSObject.Properties)
    
    for($j=0; $j -lt $properties.Count; $j++) {
        $prop = $properties[$j]
        $color_palette[$prop.Name] = $prop.Value
    }
    
    Write-Host "Adding Tenant theme: '$themeName'" -ForegroundColor Green
    Add-PnPTenantTheme -Identity $themeName -Palette $color_palette -IsInverted $false
}

# If you need to remove a theme:
# Remove-PnPTenantTheme -Identity "ThemeName"