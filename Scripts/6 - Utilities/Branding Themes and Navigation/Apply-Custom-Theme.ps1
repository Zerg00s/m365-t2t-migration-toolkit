Connect-pnpOnline -url "https://contoso.sharepoint.com/sites/UniversalProperty" -UseWebLogin

$themepalette = @{
    "themePrimary" = "#376a3a";
    "themeLighterAlt" = "#f4f9f5";
    "themeLighter" = "#d6e7d7";
    "themeLight" = "#b4d3b6";
    "themeTertiary" = "#76a67a";
    "themeSecondary" = "#487d4c";
    "themeDarkAlt" = "#326035";
    "themeDark" = "#2a512d";
    "themeDarker" = "#1f3c21";
    "neutralLighterAlt" = "#faf9f8";
    "neutralLighter" = "#f3f2f1";
    "neutralLight" = "#edebe9";
    "neutralQuaternaryAlt" = "#e1dfdd";
    "neutralQuaternary" = "#d0d0d0";
    "neutralTertiaryAlt" = "#c8c6c4";
    "neutralTertiary" = "#595959";
    "neutralSecondary" = "#373737";
    "neutralSecondaryAlt" = "#373737";
    "neutralPrimaryAlt" = "#2f2f2f";
    "neutralPrimary" = "#000000";
    "neutralDark" = "#151515";
    "black" = "#0b0b0b";
"white" = "#ffffff";
}

Add-PnPTenantTheme -Identity "Corporate Green" -Palette $themepalette -IsInverted $false