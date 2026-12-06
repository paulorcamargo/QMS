<#
.SYNOPSIS
    READ-ONLY report of the Check no / link columns and the views of the QMS lists on one or
    more SharePoint sites. Changes nothing.

.DESCRIPTION
    For every QMS list (custom list titled like "A - ...") it reports:
      - every column whose name or title contains "check" or "link": internal name, title,
        type, hidden, rich text settings
      - every view: default or not, personal, hidden, URL, and the columns it shows - both as
        returned by the ViewFields API and as written in the view XML - with any column that
        appears more than once, and any two columns that share the same title

    Writes QMS-ViewDiagnostics-<timestamp>.txt next to the script. Send that file back.

.EXAMPLE
    .\Get-QMS-ViewDiagnostics.ps1 -SiteUrl "https://epmp2m.coc.ca/PWA/FM-PLAN-Animal%20Services%20Growth"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string[]] $SiteUrl,
    [string] $QmsListPattern = '^[A-Z] - ',
    [System.Management.Automation.PSCredential] $Credential,
    [string] $OutputPath
)

$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -ne 'Core') {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
}
if (-not $OutputPath) {
    $dir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $OutputPath = Join-Path $dir ("QMS-ViewDiagnostics-{0}.txt" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
}

function Get-SP {
    param([string]$Site, [string]$Path)
    $p = @{ Uri = "$($Site.TrimEnd('/'))/$($Path.TrimStart('/'))"; Headers = @{ Accept = 'application/json;odata=verbose' }; UseBasicParsing = $true }
    if ($Credential) { $p.Credential = $Credential } else { $p.UseDefaultCredentials = $true }
    $r = Invoke-WebRequest @p
    $c = $r.Content
    if ($c -is [byte[]]) { $c = [Text.Encoding]::UTF8.GetString($c) }
    try { $o = $c | ConvertFrom-Json } catch { $o = ($c -creplace '"ID":', '"ID_dup":') | ConvertFrom-Json }
    return $o.d
}
function Get-Results($x) { if ($null -eq $x) { @() } elseif ($x.PSObject.Properties['results']) { @($x.results) } else { @($x) } }

$out = New-Object System.Collections.Generic.List[string]
function Say([string]$s) { $out.Add($s); Write-Host $s }

Say "QMS VIEW DIAGNOSTICS  $(Get-Date -Format 'yyyy-MM-dd HH:mm')  (read-only)"
foreach ($siteRaw in $SiteUrl) {
    $site = $siteRaw.Trim().TrimEnd('/')
    Say ""
    Say ("=" * 100)
    Say "SITE: $site"
    try {
        $web = Get-SP $site '_api/web?$select=Title,UIVersion'
        Say "Title: $($web.Title)   UIVersion: $($web.UIVersion)"
        $lists = @((Get-Results (Get-SP $site '_api/web/lists?$select=Id,Title,Hidden,BaseTemplate,ItemCount&$top=5000')) |
                   Where-Object { -not $_.Hidden -and [int]$_.BaseTemplate -eq 100 -and [string]$_.Title -match $QmsListPattern } |
                   Sort-Object Title)
        Say "QMS lists found: $($lists.Count)"

        foreach ($l in $lists) {
            $lp = "_api/web/lists(guid'$($l.Id)')"
            Say ""
            Say ("-" * 100)
            Say "LIST: $($l.Title)   ($($l.ItemCount) items)"

            $fields = @(Get-Results (Get-SP $site "$lp/fields?`$select=Id,InternalName,Title,TypeAsString,Hidden,ReadOnlyField,SchemaXml"))
            $byName = @{}; foreach ($f in $fields) { $byName[[string]$f.InternalName] = $f }
            Say "  Columns with 'check' or 'link' in the name or title:"
            foreach ($f in ($fields | Where-Object { ([string]$_.Title + ' ' + [string]$_.InternalName) -match '(?i)check|link' } | Sort-Object Title)) {
                $rt = ''; $rtm = ''
                try { $el = ([xml][string]$f.SchemaXml).DocumentElement; $rt = $el.GetAttribute('RichText'); $rtm = $el.GetAttribute('RichTextMode') } catch {}
                Say ("    {0,-40} title='{1}'  type={2}  hidden={3}  readonly={4}  RichText={5}  RichTextMode={6}" -f `
                    $f.InternalName, $f.Title, $f.TypeAsString, $f.Hidden, $f.ReadOnlyField, $rt, $rtm)
            }
            $sameTitle = @($fields | Where-Object { -not $_.Hidden } | Group-Object Title | Where-Object { $_.Count -gt 1 })
            foreach ($g in $sameTitle) { Say ("  !! {0} visible columns share the title '{1}': {2}" -f $g.Count, $g.Name, (($g.Group | ForEach-Object { $_.InternalName }) -join ', ')) }

            $views = @(Get-Results (Get-SP $site "$lp/views?`$select=Id,Title,DefaultView,PersonalView,Hidden,ServerRelativeUrl,RowLimit,ViewQuery,ListViewXml"))
            Say "  Views: $($views.Count)"
            foreach ($v in $views) {
                Say ""
                Say ("  VIEW '{0}'  default={1} personal={2} hidden={3} rows={4}" -f $v.Title, $v.DefaultView, $v.PersonalView, $v.Hidden, $v.RowLimit)
                Say "    URL: $($v.ServerRelativeUrl)"
                $api = @()
                try {
                    $vf  = Get-SP $site "$lp/views(guid'$($v.Id)')/ViewFields"
                    $api = @(Get-Results $vf.Items | ForEach-Object { [string]$_ })
                } catch { Say "    ViewFields API failed: $_" }
                $xmlRefs = @()
                try {
                    $doc = [xml]("<r>" + [string]$v.ListViewXml + "</r>")
                    $xmlRefs = @($doc.SelectNodes('//ViewFields/FieldRef') | ForEach-Object { $_.GetAttribute('Name') })
                } catch { Say "    Could not read the view XML: $_" }
                Say ("    Columns (API, {0}): {1}" -f $api.Count, ($api -join ', '))
                Say ("    Columns (XML, {0}): {1}" -f $xmlRefs.Count, ($xmlRefs -join ', '))
                foreach ($g in @($xmlRefs | Group-Object | Where-Object { $_.Count -gt 1 })) { Say "    !! '$($g.Name)' appears $($g.Count) times in this view" }
                $titles = @($xmlRefs | ForEach-Object { if ($byName.Contains($_)) { [string]$byName[$_].Title } else { $_ } })
                foreach ($g in @($titles | Group-Object | Where-Object { $_.Count -gt 1 })) { Say "    !! title '$($g.Name)' is shown $($g.Count) times in this view" }
                Say "    Sort: $($v.ViewQuery)"
            }
        }
    } catch {
        Say "ERROR on $site : $_"
    }
}
[IO.File]::WriteAllLines($OutputPath, $out, (New-Object Text.UTF8Encoding($true)))
Write-Host ""
Write-Host "Report saved: $OutputPath" -ForegroundColor Green
