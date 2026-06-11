$ClientID = 
$ClientSecret = 


$ErrorActionPreference = "Stop"

$AllSheets = Get-ExcelSheetInfo "C:\Migration\Migration Mapping.xlsx"

for ($j = 1; $j -lt $AllSheets.Count; $j++) {
    Write-Host $AllSheets[$j].Name -ForegroundColor Yellow $("$j / $($AllSheets.Count)")
    $Rows  = Import-Excel $AllSheets[$j].Path -WorksheetName $AllSheets[$j].Name
    # Get the first for with 'Target Site' value that is not null or empty
    $TargetSite = @($Rows | Where-Object {$_.'Target Site' -ne ""})
    $TargetSiteURL = $TargetSite[0].'Target Site'

    Connect-PnPOnline -Url $TargetSiteURL -ClientId $ClientID -ClientSecret $ClientSecret     
    
    $QuickLaunch = Get-PnPNavigationNode -Location QuickLaunch

    # Remove links with the Titles "Notebook", "Pages" and "Resent"
    $QuickLaunch | Where-Object { $_.Title -eq "Notebook" -or $_.Title -eq "Pages" -or $_.Title -eq "Recent" } | ForEach-Object {
        Remove-PnPNavigationNode -Identity $_.Id -Force
    }

    # Create a hash table to track checked libraries
    $checkedLibraries = @{}

    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $row = $Rows[$i]

        if ($row.'Decision' -match "Do Not Migrate") {
            continue
        }

        $LibraryInternalName = $row.'Library Internal Name'
        $TargetLibrary = $row.'Target Library'

        # Skip if the library has already been checked
        if ($checkedLibraries.ContainsKey($LibraryInternalName)) {
            continue
        }

       
        # Check if the link to the library already exists
        $existingLink = $QuickLaunch | Where-Object { $_.Title -eq $TargetLibrary }
        if ($existingLink) {
            Write-Host "Link to library '$TargetLibrary' already exists."
            
        }else{
            # Add a link to the library if it doesn't exist
            Add-PnPNavigationNode -Title $TargetLibrary -Url "$TargetSiteURL/$LibraryInternalName" -Location QuickLaunch 
        }       

        # Add the library to the hash table
        $checkedLibraries[$LibraryInternalName] = $true
    }

    $Context = Get-PnPContext
        
    $QuickLaunch = Get-PnPNavigationNode -Location QuickLaunch
    # iterate each link and if it contains "APPX - WinServer Files - " in the title, rename it to remove the prefix
    $QuickLaunch | Where-Object { $_.Title -match "APPX - WinServer Files - " } | ForEach-Object {
        $_.Title = $_.Title -replace "APPX - WinServer Files - ", ""
        $_.Update()
        $Context.ExecuteQuery()
        Write-host "Navigation Link has been updated!"
        
    }

    # ==================================================================== #
    #               Remove duplicate links
    # ==================================================================== #
    $QuickLaunch = Get-PnPNavigationNode -Location QuickLaunch
    
    $QuickLaunch | Group-Object Url | Where-Object { $_.Count -gt 1 } | ForEach-Object {
        $duplicateLinks = $_.Group | Select-Object -Skip 1
        $duplicateLinks | ForEach-Object {
            Remove-PnPNavigationNode -Identity $_.Id -Force
        }
    }

    # ==================================================================== #
    #               Order links by Title
    # ==================================================================== #
    # Sort the links by Title
    $SortedQuickLaunch = $QuickLaunch | Sort-Object Title

    # Remove all existing QuickLaunch links
    $QuickLaunch | ForEach-Object {
        Remove-PnPNavigationNode -Identity $_.Id -Force
    }

    # Add the sorted links back
    $SortedQuickLaunch | ForEach-Object {
        Add-PnPNavigationNode -Location QuickLaunch -Title $_.Title -Url $_.Url -Parent $_.ParentId 
    }
    

    # iterate each document library title on the site and if it contains "APPX - WinServer Files - " - rename the library
    $DocumentLibraries = Get-PnPList
    $DocumentLibraries | Where-Object { $_.Title -match "APPX - WinServer Files - " } | ForEach-Object {
        $newTitle = $_.Title -replace "APPX - WinServer Files - ", ""
        Write-Host "Renaming library '$($_.Title)' to '$newTitle'"
        Set-PnPList -Identity $_.Title -Title $newTitle
    }

}
