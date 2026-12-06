# ------------------------------------------------------------
# QMS Inventory - Project Server Subscription Edition
# REST-based version
# Runs from a workstation using Windows Authentication
# ------------------------------------------------------------

$PwaRoots = @(
    "https://epmp2m.coc.ca/PWA",
    "https://epmp2m.coc.ca/pwa-2-cg"
)

$ExpectedLists = @(
    "A - Summary Sheet",
    "B - IP Prioritization",
    "C - Project Stage Initiation",
    "D - Consultant Procurement",
    "E - Feasibility Level Design",
    "F - Prelim (30%) Design",
    "G - Detailed (60%) Design",
    "H - Final (90%) Design",
    "I - Contractor Procurement",
    "J - NtP & Construction Initiation",
    "K - Course of Construction",
    "L - CCC & Close-out",
    "M - Warranty Checklist"
)

$StandardItemCount = 641
$BAItemCount       = 1128

$Results = @()

function Invoke-SPRest {
    param(
        [string]$Url
    )

    Invoke-RestMethod `
        -Uri $Url `
        -UseDefaultCredentials `
        -Headers @{Accept="application/json;odata=verbose"} `
        -ErrorAction Stop
}

foreach ($Root in $PwaRoots)
{
    Write-Host ""
    Write-Host "Scanning Site Collection: $Root" -ForegroundColor Cyan

    try
    {
        $Webs = Invoke-SPRest `
            "$Root/_api/web/webs?`$select=Title,Url&`$top=5000"

        foreach ($Web in $Webs.d.results)
        {
            Write-Host "Checking $($Web.Url)"

            $FoundLists = 0
            $TotalItems = 0
            $PresentLists = @()

            foreach ($ListName in $ExpectedLists)
            {
                try
                {
                    $EncodedList =
                    [System.Uri]::EscapeDataString($ListName)

                    $ListResult = Invoke-SPRest `
                        "$($Web.Url)/_api/web/lists/getbytitle('$EncodedList')?`$select=Title,ItemCount"

                    $FoundLists++
                    $TotalItems += [int]$ListResult.d.ItemCount
                    $PresentLists += $ListName
                }
                catch
                {
                    # List not found
                }
            }

            if ($FoundLists -eq 0)
            {
                $Classification = "No QMS"
            }
            elseif ($FoundLists -lt 13)
            {
                $Classification = "Partial QMS"
            }
            else
            {
                if ($TotalItems -ge 600 -and $TotalItems -le 700)
                {
                    $Classification = "QMS Standard"
                }
                elseif ($TotalItems -ge 1050 -and $TotalItems -le 1200)
                {
                    $Classification = "QMS B&A"
                }
                else
                {
                    $Classification = "Modified QMS"
                }
            }

            if ($FoundLists -gt 0)
            {
                $Results += [PSCustomObject]@{
                    SiteCollection    = $Root
                    ProjectTitle      = $Web.Title
                    ProjectSiteURL    = $Web.Url
                    QMSListsFound     = $FoundLists
                    TotalItems        = $TotalItems
                    Classification    = $Classification
                    ListsPresent      = ($PresentLists -join "; ")
                }
            }
        }
    }
    catch
    {
        Write-Warning "Could not scan $Root"
        Write-Warning $_.Exception.Message
    }
}

# ------------------------------------------------------------
# Export
# ------------------------------------------------------------

$InventoryFile = "C:\QMS\QMS-ProjectSite-Inventory.csv"

$Results |
    Sort-Object SiteCollection, ProjectTitle |
    Export-Csv `
        -Path $InventoryFile `
        -NoTypeInformation `
        -Encoding UTF8

# ------------