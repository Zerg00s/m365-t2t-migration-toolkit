# Connect to SharePoint site
Connect-PnPOnline -url https://contoso.sharepoint.com/sites/Hood -UseWebLogin

# Get the top navigation
$topNav = Get-PnPNavigationNode -Location TopNavigationBar

# Remove the existing nodes
$topNav | ForEach-Object {
    Remove-PnPNavigationNode -Identity $_.Id -Force
}

# Add top-level nodes
$nodes = @(
    @{
        Title = "Sites / Departments"
        Children = @(
            @{
                Title = "Paper Division"
                Children = @("Burlington Paper", "Calgary Paper", "Crossett", "East Angus", "Hamlet / Anniston / Goose Creek", "Hazleton", "Madison", "Monticello", "Sibley", "Summerville", "Vancouver", "Wilmington")
            },
            @{
                Title = "Plastic Division"
                Children = @("Calgary Plastics", "Minneapolis (BagTape)", "Tyler")
            },
            @{
                Title = "Burlington Corporate"
                Children = @(
                    @{
                        Title = "North Region"
                        Children = @("Arden Hills", "Grand Forks", "Roseville")
                    },
                    "Glopak / Montreal / Cornwall", "Guelph", "Hanford", "Tifton"
                )
            }
        )
    },
    @{
        Title = "COVID-19"
    },
    @{
        Title = "Hood Anniversaries"
    },
    @{
        Title = "eHood CRM - Ardexus"
    },
    @{
        Title = "Flintfox"
    },
    @{
        Title = "Human Resources"
    },
    @{
        Title = "IT Department"
    },
    @{
        Title = "Purchasing"
    },
    @{
        Title = "Safety"
    },
    @{
        Title = "SQF"
    },
    @{
        Title = "Links"
        Children = @("Client Center", "Hood Shop Floor Reports", "Hood Project Central", "Hood Trial Development Reporting System", "Web Scheduling Live", "Web Schedule Train", "TMS Shipping Schedule", "Hood Lunch and Learn", "Bizware Reporting page", "Login page for Microsoft Online", "Employee Safety & Training", "Visitor Kiosk")
    }
)

# Function to add navigation nodes recursively
function Add-NavigationNode {
    param (
        [string]$Title,
        [string]$ParentNodeId,
        [array]$Children
    )

    if ($ParentNodeId) {
        $newNode = Add-PnPNavigationNode -Title $Title -Url "#" -Location TopNavigationBar -Parent $ParentNodeId 
    } else {
        $newNode = Add-PnPNavigationNode -Title $Title -Url "#" -Location TopNavigationBar 
    }

    if ($newNode -ne $null -and $Children) {
        foreach ($child in $Children) {
            if ($child -is [string]) {
                Add-NavigationNode -Title $child -ParentNodeId $newNode.Id -Children @()
            } else {
                Add-NavigationNode -Title $child.Title -ParentNodeId $newNode.Id -Children $child.Children
            }
        }
    }
}

# Add nodes to top navigation
foreach ($node in $nodes) {
    Add-NavigationNode -Title $node.Title -Children $node.Children
}
