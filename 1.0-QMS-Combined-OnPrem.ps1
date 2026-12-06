# 1.0 QMS lists (Standard / B&A / F&P) - SharePoint Server on-prem
# Combines 1.1-QMS-Standard-OnPrem.ps1, 1.2-QMS-BA-OnPrem.ps1 and 1.3-QMS-FP-OnPrem.ps1 into one
# script that asks which QMS option to deploy, and folds in the Check no fix that used to need
# a separate run of Update-QMS-CheckNo-AndViews-REST.ps1. Self-contained: needs no other file.
<#
.SYNOPSIS
    Deploys the Standard, B&A or F&P QMS Appendix lists (columns + items) to SharePoint Server
    (on-premises) sites, and normalises the "Check no" column while doing it.

.DESCRIPTION
    Asks which QMS option to deploy (or take it from -Option):

        1  Standard  - Standard QMS Appendix A-M lists
        2  BA        - Building and Architecture QMS Appendix A-M lists
        3  FP        - Facilities and Places QMS Appendix A-M lists
        4  Fix existing lists only - deploy nothing; fix Check no, default views, the
           N/A choice, add the Reference Links column and convert link columns

    The three datasets are built in, exactly as they were in scripts 1.1, 1.2 and 1.3. Deployment
    behaves as before (lists, columns, default view columns, items, Quick Launch heading).

    Check no handling (replaces Update-QMS-CheckNo-AndViews-REST.ps1):
    - Values are normalised in the dataset BEFORE upload, so new items arrive correct:
          1-1-1 -> 01.01.01    1.2-3 -> 01.02.03    1-x-1 -> 01.xx.01    9-20 -> 09.20
    - On every deployed list that already exists on the target, existing Check no values are
      normalised too (including lists whose items are skipped because they are not empty).
    - The default view is sorted by Check no ascending, shows $ViewRowLimit rows per page with
      paging on, and gets the Check no column if it is missing.
    - Every public view of a list with Check no is cleaned of duplicate columns (e.g.
      Check no shown 3 times after repeated runs of the old script): the first
      occurrence of each column is kept, in the same order.
    N/A choice handling:
    - Every Choice column whose only way out is "N/A" (e.g. "Not Applicable") gets an extra
      choice, -ResetChoice ("Applicable" by default), so a user who picked N/A by mistake can
      change it back. Added to new lists before creation and to existing lists on the target.
      Existing item values are not touched.

    Reference Links column:
    - Every QMS list gets a "Reference Links" column (-ReferenceLinksColumn): a rich text
      column where users paste one or more clickable links to existing documents or
      standards. It is added to every list in the dataset before creation, to existing QMS
      lists on the target, and shown in each list's default view. Existing link columns
      (FileLinks, Links, More Links, ...) are left as they are.
    - With -FixOnly, a "QMS list" is a custom list whose title matches -QmsListPattern
      ("A - Summary Sheet", "M - Warranty Checklist", ...).

    Link columns (FileLinks, Links, More Links, Links to Shared Folder - see -LinkColumns):
    - New lists: created as rich text, so a cell can hold several clickable links. Values in
      the dataset are converted (URLs and \\server\share paths become links).
    - Existing plain text columns (Links, More Links, Links to Shared Folder) are switched
      to rich text and each value is rewritten with clickable links; text and line breaks
      are kept.
    - Existing Hyperlink columns (FileLinks) cannot change type in SharePoint. A rich text
      copy "<name>Rich" (e.g. FileLinksRich) is added under the same display name, every
      link is copied into it with its description, and it takes the old column's place in
      the default view. The old column is renamed "<name> (old)" and hidden from the
      forms but NOT deleted, so the original data stays.
    - Every old value is written to the change log before it is replaced.

    Left menu:
    - As the last step on each site, the "Recent" heading SharePoint adds to the Quick
      Launch when lists are created is removed, together with the links under it. Only the
      menu links go; the lists stay (and the QMS lists keep their own heading).
      -KeepRecentNav skips this.

    Every change is written to QMS-Fix-Changes-<timestamp>.csv in -LogDirectory.

    Runs in Windows PowerShell 5.1 and PowerShell 7. Signs in as the current Windows user,
    or as -Credential when supplied. Use -DryRun first on a site you have not run against.

.EXAMPLE
    # Asks for the option and the target site
    .\1.0-QMS-Combined-OnPrem.ps1

.EXAMPLE
    # Preview a B&A deployment to one site
    .\1.0-QMS-Combined-OnPrem.ps1 -Option BA -TargetSiteUrls "https://server/PWA/Project A" -DryRun

.EXAMPLE
    # Deploy F&P to every site listed in a CSV (column SiteUrl, Url, ProjectSiteUrl or ProjectUrl)
    .\1.0-QMS-Combined-OnPrem.ps1 -Option FP -CsvPath .\ProjectSites.csv

.EXAMPLE
    # Only fix Check no, default views and the N/A choice on sites that already have QMS lists
    .\1.0-QMS-Combined-OnPrem.ps1 -FixOnly -CsvPath .\ProjectSites.csv -DryRun
#>

[CmdletBinding()]
param(
    # QMS dataset to deploy. Asked interactively when omitted.
    [ValidateSet('Standard', 'BA', 'FP')]
    [string]   $Option,
    # Do not deploy anything: only fix Check no, default views and the N/A choice on the targets.
    [Alias('CheckNoOnly')]
    [switch]   $FixOnly,
    # Target sites. Combined with -CsvPath when both are given.
    [string[]] $TargetSiteUrls    = @(),
    # CSV of target sites (column SiteUrl, Url, ProjectSiteUrl or ProjectUrl).
    [string]   $CsvPath,
    # Site to read from live instead of a built-in dataset.
    [string]   $SourceSiteUrl,
    [string[]] $ListNames         = @(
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
    ),
    # Column used to match lookup items on the target (must be unique per lookup list)
    [string]   $LookupMatchColumn = "Title",
    # Read source, then write schema + items to this JSON file.
    [string]   $ExportPath,
    # Deploy from this JSON snapshot instead of a built-in dataset.
    [string]   $ImportPath,
    # Quick Launch heading to group the copied lists under. "" leaves navigation alone.
    [string]   $NavigationHeading = "QMS Appendix",
    # Display or internal name of the check number column.
    [string]   $CheckNoColumn     = "Check no",
    # Rows per page in the default view of lists that have the Check no column.
    [ValidateRange(1, 5000)]
    [int]      $ViewRowLimit      = 200,
    # Leave Check no values and default view sorting untouched.
    [switch]   $SkipCheckNoFix,
    # Choice added next to "N/A" so a value can be changed back from N/A.
    [ValidateNotNullOrEmpty()]
    [string]   $ResetChoice       = "Applicable",
    # Leave N/A choice columns untouched.
    [switch]   $SkipNAChoiceFix,
    # Rich text column for links to existing documents or standards, added to every QMS list.
    [ValidateNotNullOrEmpty()]
    [string]   $ReferenceLinksColumn = "Reference Links",
    # Do not add the Reference Links column.
    [switch]   $SkipReferenceLinks,
    # Link columns made rich text with clickable links (internal or display names).
    [string[]] $LinkColumns       = @('FileLinks', 'Links', 'More Links', 'Links to Shared Folder'),
    # Leave link columns and their values untouched.
    [switch]   $SkipLinkConversion,
    # Leave the "Recent" heading in the left menu (Quick Launch).
    [switch]   $KeepRecentNav,
    # Title of the Quick Launch heading SharePoint adds for new lists.
    [string]   $RecentHeading     = 'Recent',
    # -FixOnly: titles of the lists that count as QMS lists (regular expression).
    [string]   $QmsListPattern    = '^[A-Z] - ',
    # Folder for the change log. Defaults to the script's folder.
    [string]   $LogDirectory,
    # Sign in as a different Windows account than the one running the script.
    [System.Management.Automation.PSCredential] $Credential,
    # Bearer token instead of Windows authentication (SharePoint Online, or testing).
    [string]   $AccessToken,
    # Report what would happen without writing anything to a target.
    [switch]   $DryRun,
    # Copy items into target lists that already contain items (off by default:
    # a create always appends, so a re-run would duplicate data).
    [switch]   $AllowNonEmptyTarget
)

# ==============================================================================
# EMBEDDED DATA - copied unchanged from scripts 1.1, 1.2 and 1.3.
# Do not edit these blocks: a changed character makes the script refuse to use them.
# ==============================================================================
$script:EmbeddedSets = [ordered]@{}

# -- Standard  (from 1.1-QMS-Standard-OnPrem.ps1)
# Standard QMS Appendix A-M lists: 13 lists, 641 items (snapshot of 2026-08-12).
# File: qms-snapshot.json  (532661 bytes, SHA-256 92C6BC8B771EFF59C3CDE3FE96E879CE2A0C83E9EA149F5E44C8AFDAE7E946C8)
$script:EmbeddedSets['Standard'] = @{ FileName = 'qms-snapshot.json'; Sha256 = '92C6BC8B771EFF59C3CDE3FE96E879CE2A0C83E9EA149F5E44C8AFDAE7E946C8'; Data = @'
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
'@ }

# -- BA  (from 1.2-QMS-BA-OnPrem.ps1.ps1)
# Building and Architecture QMS Appendix A-M lists: 13 lists, 1128 items (workbook: Project-Milestones-Checklists_B&A_Rev-B_SharePoint List Version.xlsx).
# File: qms-ba-snapshot.json  (1017322 bytes, SHA-256 3EDF80718C112A93C73E34D35C1C191BDECB61448E17DDAFFD0B3B709DBD5E21)
$script:EmbeddedSets['BA'] = @{ FileName = 'qms-ba-snapshot.json'; Sha256 = '3EDF80718C112A93C73E34D35C1C191BDECB61448E17DDAFFD0B3B709DBD5E21'; Data = @'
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
'@ }

# -- FP  (from 1.3-QMS-FP-OnPrem.ps1)
# Facilities and Places QMS Appendix A-M lists: 13 lists, 675 items (workbook: FacilitiesAndPlacesMasterChecklist_Rev-A_SharePoint List Version.xlsx).
# File: qms-fp-snapshot.json  (564288 bytes, SHA-256 8D6EA500AD2E13E4AEB04E0DC311A06BECA665590A0068C9B212859F511D992B)
$script:EmbeddedSets['FP'] = @{ FileName = 'qms-fp-snapshot.json'; Sha256 = '8D6EA500AD2E13E4AEB04E0DC311A06BECA665590A0068C9B212859F511D992B'; Data = @'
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
'@ }

$script:OptionLabels = [ordered]@{
    Standard = 'Standard QMS'
    BA       = 'Building and Architecture (B&A) QMS'
    FP       = 'Facilities and Places (F&P) QMS'
}

# Unpacks one embedded dataset to a temp file (UTF-8 with BOM, so Windows PowerShell 5.1
# reads it correctly) after checking it is intact. Returns the path.
function Expand-EmbeddedData {
    param([string]$Key)
    $set = $script:EmbeddedSets[$Key]
    try {
        $packed = [Convert]::FromBase64String(($set.Data -replace '\s', ''))
        $in  = New-Object System.IO.MemoryStream(, $packed)
        $gz  = New-Object System.IO.Compression.GZipStream($in, [System.IO.Compression.CompressionMode]::Decompress)
        $out = New-Object System.IO.MemoryStream
        $gz.CopyTo($out); $gz.Dispose()
        $bytes = $out.ToArray()
    } catch {
        throw "The $Key data embedded in this script is damaged ($($_.Exception.Message)). Copy the script again from the original."
    }
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $hash = ([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-', '')
    $sha.Dispose()
    if ($hash -ne $set.Sha256) {
        throw "The $Key data embedded in this script is damaged (checksum mismatch). Copy the script again from the original."
    }
    $path = Join-Path ([IO.Path]::GetTempPath()) $set.FileName
    $hasBom = ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)
    $fs = [IO.File]::Create($path)
    try {
        if (-not $hasBom) { $fs.Write([byte[]](0xEF, 0xBB, 0xBF), 0, 3) }
        $fs.Write($bytes, 0, $bytes.Length)
    } finally { $fs.Dispose() }
    Write-Host "Using the data built into this script: $($set.FileName)" -ForegroundColor DarkGray
    return $path
}

$script:TargetsExplicit = $PSBoundParameters.ContainsKey('TargetSiteUrls') -or [bool]$CsvPath

$ErrorActionPreference = 'Continue'
$SnapshotSchemaVersion = 1

if ($PSVersionTable.PSVersion.Major -lt 5) {
    throw "Windows PowerShell 5.1 or PowerShell 7 is required (running $($PSVersionTable.PSVersion))."
}
if ($ExportPath -and $ImportPath)  { throw "Use -ExportPath or -ImportPath, not both." }
if ($Credential -and $AccessToken) { throw "Use -Credential or -AccessToken, not both." }

$IsWindowsPowerShell = $PSVersionTable.PSEdition -ne 'Core'
if ($IsWindowsPowerShell) {
    # TLS 1.2 is not on by default in Windows PowerShell 5.1.
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    # "Expect: 100-continue" makes NTLM re-send POST bodies and can fail writes.
    [Net.ServicePointManager]::Expect100Continue = $false
    # 5.1's Array.Count type data makes ConvertTo-Json emit {"value":[..],"Count":n}
    # instead of [..], which SharePoint rejects. Removing it is session-scoped.
    Remove-TypeData System.Array -ErrorAction SilentlyContinue
}

# Built-in Title column: exists on every new list, so it is RENAMED rather than added.
$TitleFieldId = 'fa564e0f-0c70-4ab9-b863-0177e6ddd247'

# Physical-storage and provenance attributes that must not transfer to a new list.
$StripAttributes = @('ColName','ColName2','ColName3','ColName4','RowOrdinal','RowOrdinal2','RowOrdinal3','RowOrdinal4','SourceID','Version')

# SP.AddFieldOptions.AddFieldInternalNameHint - honour the Name attribute in the XML.
$AddFieldInternalNameHint = 8

# Secondary guard only. The PRIMARY filter is field metadata (ReadOnlyField/Hidden).
$SkipFields = @(
    'ID', 'Author', 'Editor', 'Created', 'Modified', 'FileRef', 'FileDirRef',
    'FileLeafRef', 'FSObjType', 'UniqueId', 'GUID', 'owshiddenversion',
    '_UIVersionString', 'Attachments', 'MetaInfo', 'ContentTypeId', 'ContentType',
    '_ModerationStatus', '_ModerationComments', 'InstanceID', 'WorkflowVersion',
    'WorkflowInstanceID', 'Last_x0020_Modified', 'Created_x0020_Date',
    'ServerUrl', 'EncodedAbsUrl', 'BaseName', 'HTML_x0020_File_x0020_Type',
    '_EditMenuTableStart', '_EditMenuTableStart2', '_EditMenuTableEnd',
    'LinkFilenameNoMenu', 'LinkFilename', 'LinkFilename2', 'DocIcon',
    'Edit', 'SelectTitle', 'SelectFilename', 'ItemChildCount', 'FolderChildCount',
    '_IsCurrentVersion', 'AppAuthor', 'AppEditor', 'CheckoutUser',
    'SMTotalSize', 'SMLastModifiedDate', 'SMTotalFileStreamSize', 'SMTotalFileCount',
    'Order', 'TaxCatchAll', 'TaxCatchAllLabel'
)

$script:DigestCache = @{}
$script:UserIdCache = @{}

# == REST transport ============================================================

# Accepts a pasted browser URL and returns the site root.
function Get-SiteRoot {
    param([string]$Url)
    $u = $Url.Trim()
    $u = $u -replace '(?i)/(SitePages|Pages)/[^/]+\.aspx(\?.*)?$', ''
    $u = $u -replace '(?i)/default\.aspx(\?.*)?$', ''
    $u = $u -replace '(?i)/_layouts/.*$', ''
    return $u.TrimEnd('/')
}

# REST property names for internal names that start with "_" carry an "OData_" prefix.
function Get-RestName {
    param([string]$InternalName)
    if ($InternalName.StartsWith('_')) { return "OData_$InternalName" }
    return $InternalName
}

# SharePoint item payloads can contain both "ID" and "Id"; PowerShell object keys are
# case-insensitive, so ConvertFrom-Json refuses them. Rename the uppercase one and retry.
function ConvertFrom-SPJson {
    param([string]$Text)
    try {
        return ($Text | ConvertFrom-Json)
    } catch {
        if ($_.Exception.Message -match 'duplicat|different casing') {
            return (($Text -creplace '"ID":', '"ID_dup":') | ConvertFrom-Json)
        }
        throw
    }
}

function Get-SPErrorMessage {
    param($ErrorRecord)
    $status = $null
    try { $status = [int]$ErrorRecord.Exception.Response.StatusCode } catch {}

    $body = $null
    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        $body = $ErrorRecord.ErrorDetails.Message
    } else {
        try {
            $reader = New-Object System.IO.StreamReader($ErrorRecord.Exception.Response.GetResponseStream())
            $body = $reader.ReadToEnd()
        } catch {}
    }

    $msg = $null
    if ($body) {
        try {
            $j = $body | ConvertFrom-Json
            if ($j.error -and $j.error.message) {
                $msg = if ($j.error.message.value) { $j.error.message.value } else { [string]$j.error.message }
            }
        } catch {}
        if (-not $msg) { $msg = ($body -replace '\s+', ' ').Trim() }
        if ($msg.Length -gt 400) { $msg = $msg.Substring(0, 400) + '...' }
    }
    if (-not $msg) { $msg = $ErrorRecord.Exception.Message }
    if ($status) { return "HTTP $status - $msg" }
    return $msg
}

function Invoke-SPRest {
    param(
        [Parameter(Mandatory)] [string] $SiteUrl,
        [Parameter(Mandatory)] [string] $Path,
        [ValidateSet('GET','POST')] [string] $Method = 'GET',
        $Body,
        [hashtable] $ExtraHeaders,
        [switch] $NoDigest
    )
    $uri = if ($Path -match '^https?://') { $Path } else { "$($SiteUrl.TrimEnd('/'))/$($Path.TrimStart('/'))" }

    $headers = @{ Accept = 'application/json;odata=verbose' }
    if ($AccessToken) { $headers['Authorization'] = "Bearer $AccessToken" }
    if ($Method -eq 'POST' -and -not $NoDigest) { $headers['X-RequestDigest'] = Get-SPDigest -SiteUrl $SiteUrl }
    if ($ExtraHeaders) { foreach ($k in $ExtraHeaders.Keys) { $headers[$k] = $ExtraHeaders[$k] } }

    $params = @{ Uri = $uri; Method = $Method; Headers = $headers; UseBasicParsing = $true; ErrorAction = 'Stop' }
    if (-not $AccessToken) {
        if ($Credential) { $params['Credential'] = $Credential } else { $params['UseDefaultCredentials'] = $true }
    }

    if ($Method -eq 'POST') {
        $json = ''
        if ($null -ne $Body) {
            $json = if ($Body -is [string]) { $Body } else { ConvertTo-Json -InputObject $Body -Depth 20 -Compress }
        }
        # Always send a body: IIS answers a POST without Content-Length with 411.
        $params['Body']        = [System.Text.Encoding]::UTF8.GetBytes($json)
        $params['ContentType'] = 'application/json;odata=verbose;charset=utf-8'
    }

    try {
        $resp = Invoke-WebRequest @params
    } catch {
        throw (Get-SPErrorMessage $_)
    }

    $content = $resp.Content
    if ($content -is [byte[]]) { $content = [System.Text.Encoding]::UTF8.GetString($content) }
    if ([string]::IsNullOrWhiteSpace([string]$content)) { return $null }

    $obj = ConvertFrom-SPJson ([string]$content)
    if ($obj.PSObject.Properties['d']) { return $obj.d }
    return $obj
}

# Form digests expire (30 minutes by default); refresh a little early.
function Get-SPDigest {
    param([string]$SiteUrl)
    $key = $SiteUrl.TrimEnd('/').ToLowerInvariant()
    $cached = $script:DigestCache[$key]
    if ($cached -and $cached.Expires -gt (Get-Date)) { return $cached.Value }

    $r    = Invoke-SPRest -SiteUrl $SiteUrl -Path '_api/contextinfo' -Method POST -NoDigest
    $info = $r.GetContextWebInformation
    $secs = [int]$info.FormDigestTimeoutSeconds
    if ($secs -le 0) { $secs = 1800 }
    $script:DigestCache[$key] = @{
        Value   = $info.FormDigestValue
        Expires = (Get-Date).AddSeconds([math]::Max(60, $secs - 120))
    }
    return $info.FormDigestValue
}

function Get-SPAllItems {
    param([string]$SiteUrl, [string]$ListId, [string]$Select, [string]$Expand)
    $path = ("_api/web/lists(guid'{0}')/items" -f $ListId) + '?$top=500&$select=' + $Select
    if ($Expand) { $path += '&$expand=' + $Expand }

    $all  = New-Object System.Collections.Generic.List[object]
    $next = $path
    while ($next) {
        $r = Invoke-SPRest -SiteUrl $SiteUrl -Path $next
        foreach ($i in @($r.results)) { if ($null -ne $i) { $all.Add($i) } }
        $next = $null
        if ($r.PSObject.Properties['__next'] -and $r.__next) { $next = [string]$r.__next }
    }
    return ,$all.ToArray()
}

# Title -> list, matched in PowerShell so titles with %, &, ' or () never have to be
# encoded into a getbytitle() URL. Everything afterwards addresses lists by GUID.
function Get-SPListIndex {
    param([string]$SiteUrl)
    $r = Invoke-SPRest -SiteUrl $SiteUrl -Path '_api/web/lists?$select=Id,Title,ItemCount,Description,BaseTemplate'
    $index = @{}
    foreach ($l in @($r.results)) { if ($l) { $index[[string]$l.Title] = $l } }
    return $index
}

function Get-SPFields {
    param([string]$SiteUrl, [string]$ListId)
    $r = Invoke-SPRest -SiteUrl $SiteUrl -Path (("_api/web/lists(guid'{0}')/fields" -f $ListId) + '?$select=Id,InternalName,Title,TypeAsString,ReadOnlyField,Hidden,SchemaXml')
    return ,@($r.results)
}

function Resolve-SPUserId {
    param([string]$SiteUrl, [string]$Logon)
    $key = "$($SiteUrl.ToLowerInvariant())|$($Logon.ToLowerInvariant())"
    if ($script:UserIdCache.Contains($key)) { return $script:UserIdCache[$key] }
    $id = $null
    try {
        $r  = Invoke-SPRest -SiteUrl $SiteUrl -Path '_api/web/ensureuser' -Method POST -Body @{ logonName = $Logon }
        $id = $r.Id
    } catch { $id = $null }
    $script:UserIdCache[$key] = $id
    return $id
}

# matchValue -> targetItemId for a lookup list, in one read.
function Get-SPLookupIdMap {
    param([string]$SiteUrl, [string]$ListTitle, [string]$MatchColumn)
    $map   = @{}
    $index = Get-SPListIndex -SiteUrl $SiteUrl
    if (-not $index.Contains($ListTitle)) { return $map }
    $rn    = Get-RestName $MatchColumn
    $items = Get-SPAllItems -SiteUrl $SiteUrl -ListId $index[$ListTitle].Id -Select "Id,$rn"
    foreach ($i in $items) {
        $p = $i.PSObject.Properties[$rn]
        if ($p -and $null -ne $p.Value) {
            $k = [string]$p.Value
            if ($k -and -not $map.Contains($k)) { $map[$k] = [int]$i.Id }
        }
    }
    return $map
}

# == Snapshot / schema helpers =================================================

# Turns ConvertFrom-Json output into nested ordered dictionaries and arrays, so the rest
# of the script behaves identically on 5.1 (no -AsHashtable) and 7.
function ConvertTo-HashtableDeep {
    param($InputObject)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [System.Collections.IDictionary]) {
        $h = [ordered]@{}
        foreach ($k in $InputObject.Keys) { $h[[string]$k] = ConvertTo-HashtableDeep $InputObject[$k] }
        return $h
    }
    if ($InputObject -is [System.Management.Automation.PSCustomObject]) {
        $h = [ordered]@{}
        foreach ($p in $InputObject.PSObject.Properties) { $h[[string]$p.Name] = ConvertTo-HashtableDeep $p.Value }
        return $h
    }
    if ($InputObject -is [System.Collections.IEnumerable] -and $InputObject -isnot [string]) {
        $arr = @(foreach ($i in $InputObject) { , (ConvertTo-HashtableDeep $i) })
        return , $arr
    }
    return $InputObject
}

function ConvertTo-PortableFieldXml {
    param([string]$SchemaXml, [string[]]$Strip)
    try {
        $doc = [xml]$SchemaXml
        $el  = $doc.DocumentElement
        foreach ($a in $Strip) { if ($el.HasAttribute($a)) { $null = $el.RemoveAttribute($a) } }
        # Column formatting does not exist before SharePoint Server 2019; an empty value
        # carries nothing, so drop it rather than risk older farms rejecting it.
        if ($el.HasAttribute('CustomFormatter') -and -not $el.GetAttribute('CustomFormatter')) {
            $null = $el.RemoveAttribute('CustomFormatter')
        }
        return $el.OuterXml
    } catch {
        Write-Warning "     Could not normalise field XML, using as-is: $_"
        return $SchemaXml
    }
}

function Remove-FieldXmlId {
    param([string]$Xml)
    try {
        $doc = [xml]$Xml
        if ($doc.DocumentElement.HasAttribute('ID')) { $null = $doc.DocumentElement.RemoveAttribute('ID') }
        return $doc.DocumentElement.OuterXml
    } catch { return $Xml }
}

# InternalName -> TypeAsString from the snapshot's field XML (used when a dry run cannot
# read the target list because it does not exist yet).
function Get-SnapshotFieldTypes {
    param($FieldXml)
    $types = @{ Title = 'Text' }
    foreach ($f in @($FieldXml)) {
        try {
            $el = ([xml][string]$f.Xml).DocumentElement
            $types[[string]$f.Name] = [string]$el.GetAttribute('Type')
        } catch {}
    }
    return $types
}

function ConvertTo-UtcDate {
    param([datetime]$Date)
    if ($Date.Kind -eq [DateTimeKind]::Local)       { return $Date.ToUniversalTime() }
    if ($Date.Kind -eq [DateTimeKind]::Unspecified) { return [datetime]::SpecifyKind($Date, [DateTimeKind]::Utc) }
    return $Date
}

# -- SOURCE SIDE: REST item -> normalised, serialisable records -----------------
# Record kinds match Copy-SharePointList.ps1 exactly: plain / date / user / url / lookup.
function ConvertTo-PortableItemRest {
    param($Item, $Fields, $LookupFieldMap, $LookupValueMaps)
    $records = New-Object System.Collections.Generic.List[object]

    foreach ($f in @($Fields)) {
        $name = [string]$f.InternalName
        $rn   = Get-RestName $name
        $prop = $Item.PSObject.Properties[$rn]
        if (-not $prop) { continue }
        $v    = $prop.Value
        if ($null -eq $v) { continue }
        $type = [string]$f.TypeAsString

        if ($type -eq 'User' -or $type -eq 'UserMulti') {
            $people = if ($v.PSObject.Properties['results']) { @($v.results) } else { @($v) }
            $logons = @()
            foreach ($p in $people) {
                if ($null -eq $p) { continue }
                if ($p.PSObject.Properties['EMail'] -and $p.EMail)    { $logons += [string]$p.EMail }
                elseif ($p.PSObject.Properties['Name'] -and $p.Name)  { $logons += [string]$p.Name }
            }
            if ($logons.Count) { $records.Add([ordered]@{ Name = $name; Kind = 'user'; Value = [object[]]$logons }) }
            continue
        }

        if ($type -eq 'Lookup' -or $type -eq 'LookupMulti') {
            if (-not $LookupFieldMap -or -not $LookupFieldMap.Contains($name)) { continue }
            $info     = $LookupFieldMap[$name]
            $valueMap = $LookupValueMaps[[string]$info.ListName]
            $refs     = if ($v.PSObject.Properties['results']) { @($v.results) } else { @($v) }
            $mvs      = @()
            foreach ($ref in $refs) {
                if ($null -eq $ref -or -not $ref.PSObject.Properties['Id'] -or $null -eq $ref.Id) { continue }
                $k = [string]$ref.Id
                if ($valueMap -and $valueMap.Contains($k) -and $valueMap[$k]) { $mvs += [string]$valueMap[$k] }
            }
            if ($mvs.Count) {
                $records.Add([ordered]@{ Name = $name; Kind = 'lookup'; Value = [object[]]$mvs; List = [string]$info.ListName; Multi = [bool]$info.IsMulti })
            }
            continue
        }

        if ($type -eq 'URL') {
            if ($v.PSObject.Properties['Url'] -and $v.Url) {
                $records.Add([ordered]@{ Name = $name; Kind = 'url'; Value = [string]$v.Url; Desc = [string]$v.Description })
            }
            continue
        }

        if ($type -eq 'DateTime') {
            $iso = if ($v -is [datetime]) { (ConvertTo-UtcDate $v).ToString('o') } else { [string]$v }
            if ($iso) { $records.Add([ordered]@{ Name = $name; Kind = 'date'; Value = $iso }) }
            continue
        }

        if ($v -is [System.Management.Automation.PSCustomObject]) {
            # MultiChoice arrives as {results:[..]}; anything else complex is not understood.
            if ($v.PSObject.Properties['results']) {
                $records.Add([ordered]@{ Name = $name; Kind = 'plain'; Value = [object[]]@($v.results) })
            }
            continue
        }

        $records.Add([ordered]@{ Name = $name; Kind = 'plain'; Value = $v })
    }
    return , $records.ToArray()
}

# -- TARGET SIDE: records -> REST create body -----------------------------------
function New-SPItemBody {
    param(
        $Records,
        [string]    $EntityType,
        [hashtable] $FieldTypes,        # target InternalName -> TypeAsString
        [hashtable] $TargetLookupMaps,  # listTitle -> {matchValue -> id}
        [string]    $SiteUrl,
        [switch]    $NoUserResolution,  # dry run: never call ensureuser
        [ref]       $Unresolved,
        [ref]       $MissingFields
    )
    $body = [ordered]@{ '__metadata' = @{ type = $EntityType } }

    foreach ($r in @($Records)) {
        if ($null -eq $r) { continue }
        $name = [string]$r.Name
        if (-not $FieldTypes.Contains($name)) { $MissingFields.Value++; continue }
        $ftype = [string]$FieldTypes[$name]
        $rn    = Get-RestName $name

        switch ([string]$r.Kind) {
            'user' {
                $ids = @()
                foreach ($logon in @($r.Value)) {
                    if ($NoUserResolution) { $ids += 0; continue }
                    $id = Resolve-SPUserId -SiteUrl $SiteUrl -Logon ([string]$logon)
                    if ($id) { $ids += [int]$id } else { $Unresolved.Value++ }
                }
                if ($ids.Count) {
                    if ($ftype -eq 'UserMulti') { $body["${rn}Id"] = @{ results = [object[]]$ids } }
                    else                        { $body["${rn}Id"] = $ids[0] }
                }
            }
            'lookup' {
                $map = $TargetLookupMaps[[string]$r.List]
                $ids = @()
                foreach ($mv in @($r.Value)) {
                    $k = [string]$mv
                    if ($map -and $map.Contains($k)) { $ids += [int]$map[$k] } else { $Unresolved.Value++ }
                }
                if ($ids.Count) {
                    if ($ftype -eq 'LookupMulti' -or $r.Multi) { $body["${rn}Id"] = @{ results = [object[]]$ids } }
                    else                                       { $body["${rn}Id"] = $ids[0] }
                }
            }
            'url' {
                $desc = if ($r.Desc) { [string]$r.Desc } else { [string]$r.Value }
                $body[$rn] = [ordered]@{
                    '__metadata' = @{ type = 'SP.FieldUrlValue' }
                    Url          = [string]$r.Value
                    Description  = $desc
                }
            }
            'date' {
                # ConvertFrom-Json in PowerShell 7 hands back [datetime]; 5.1 hands back a
                # string. Never re-parse a [datetime] through the current culture.
                $d = $r.Value
                if ($d -is [datetime]) { $body[$rn] = (ConvertTo-UtcDate $d).ToString('o') }
                else                   { $body[$rn] = [string]$d }
            }
            default {
                $v = $r.Value
                if ($ftype -eq 'MultiChoice') {
                    $body[$rn] = [ordered]@{
                        '__metadata' = @{ type = 'Collection(Edm.String)' }
                        results      = [object[]]@(@($v) | ForEach-Object { [string]$_ })
                    }
                } else {
                    $body[$rn] = $v
                }
            }
        }
    }
    return $body
}

# == Check no normalisation ====================================================

# 1-2-3 -> 01.02.03, 1.2-3 -> 01.02.03, 1-x-3 -> 01.xx.03, 1-X-9 -> 01.XX.09, 9-20 -> 09.20.
# Values that do not look like a check number (fewer than two parts) are returned unchanged.
function ConvertTo-QMSCheckNumber {
    param([AllowNull()] [AllowEmptyString()] [string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $Value }
    $v = $Value.Trim().Replace('-', '.')
    if ($v -notmatch '^[^.]+(\.[^.]+)+$') { return $Value }
    $parts = @()
    foreach ($raw in $v.Split('.')) {
        $p = $raw.Trim()
        if ($p.Length -eq 0) { return $Value }
        if ($p -cmatch '^[0-9]$') { $p = '0' + $p }
        elseif ($p -ceq 'x')      { $p = 'xx' }
        elseif ($p -ceq 'X')      { $p = 'XX' }
        $parts += $p
    }
    return ($parts -join '.')
}

function Test-QMSCheckNoField {
    param([string]$InternalName, [string]$DisplayName)
    return ($InternalName -eq $CheckNoColumn -or
            $InternalName -eq ($CheckNoColumn -replace ' ', '_x0020_') -or
            $DisplayName  -eq $CheckNoColumn)
}

# Internal name of the Check no column in a snapshot list, or $null.
function Get-SnapshotCheckNoName {
    param($FieldXml)
    foreach ($f in @($FieldXml)) {
        if (-not $f) { continue }
        $name = [string]$f['Name']
        $disp = $null
        try { $disp = ([xml][string]$f['Xml']).DocumentElement.GetAttribute('DisplayName') } catch {}
        if (Test-QMSCheckNoField -InternalName $name -DisplayName $disp) { return $name }
    }
    return $null
}

function Set-ViewSortQuery {
    param([string]$Query, [string]$InternalName)
    $xml = New-Object Xml.XmlDocument
    $xml.LoadXml('<Query>' + [string]$Query + '</Query>')
    foreach ($node in @($xml.DocumentElement.SelectNodes('OrderBy'))) { [void]$xml.DocumentElement.RemoveChild($node) }
    $orderBy  = $xml.CreateElement('OrderBy')
    $fieldRef = $xml.CreateElement('FieldRef')
    [void]$fieldRef.SetAttribute('Name', $InternalName)
    [void]$fieldRef.SetAttribute('Ascending', 'TRUE')
    [void]$orderBy.AppendChild($fieldRef)
    [void]$xml.DocumentElement.AppendChild($orderBy)
    return $xml.DocumentElement.InnerXml
}

function Test-ViewSortQuery {
    param([string]$Query, [string]$InternalName)
    try {
        $xml = New-Object Xml.XmlDocument
        $xml.LoadXml('<Query>' + [string]$Query + '</Query>')
        $refs = @($xml.DocumentElement.SelectNodes('OrderBy/FieldRef'))
        if ($refs.Count -ne 1) { return $false }
        return ($refs[0].GetAttribute('Name') -eq $InternalName -and $refs[0].GetAttribute('Ascending') -ne 'FALSE')
    } catch { return $false }
}

$script:FixLog = New-Object System.Collections.Generic.List[object]

function Add-QMSFixLog {
    param([string]$Fix, [string]$SiteUrl, [string]$List, [string]$ItemId, [string]$Column,
          [string]$OldValue, [string]$NewValue, [string]$Status, [string]$Message)
    $script:FixLog.Add([PSCustomObject]@{
        Time     = Get-Date
        Fix      = $Fix
        SiteUrl  = $SiteUrl
        List     = $List
        ItemId   = $ItemId
        Column   = $Column
        OldValue = $OldValue
        NewValue = $NewValue
        Status   = $Status
        Error    = $Message
    })
}

function Write-QMSFixLog {
    if ($script:FixLog.Count -eq 0) { return }
    $dir = $LogDirectory
    if (-not $dir) { $dir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path } }
    try {
        if (-not (Test-Path -LiteralPath $dir -PathType Container)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $path = Join-Path $dir ("QMS-Fix-Changes-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
        $script:FixLog | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8
        Write-Host "Change log: $path ($($script:FixLog.Count) row(s))" -ForegroundColor Green
    } catch {
        Write-Warning "Could not write the change log to '$dir': $_"
    }
}

# == N/A choice: add a way back ================================================

# N/A, N.A., NA, Not Applicable (any case or punctuation).
function Test-IsNotApplicableChoice {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $false }
    return (($Value.Trim().ToLowerInvariant() -replace '[^a-z0-9]', '') -in @('na', 'notapplicable'))
}

# Choices from a Choice/MultiChoice field's SchemaXml (empty for anything else).
function Get-FieldXmlChoices {
    param([string]$SchemaXml)
    try {
        $el = ([xml]$SchemaXml).DocumentElement
        if ($el.GetAttribute('Type') -notin @('Choice', 'MultiChoice')) { return @() }
        return @($el.SelectNodes('CHOICES/CHOICE') | ForEach-Object { [string]$_.InnerText })
    } catch { return @() }
}

# True when the field offers N/A but not yet the reset choice.
function Test-NeedsResetChoice {
    param([string[]]$Choices)
    $list     = @($Choices | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($list.Count -eq 0) { return $false }
    $hasNA    = @($list | Where-Object { Test-IsNotApplicableChoice $_ }).Count -gt 0
    $hasReset = @($list | Where-Object { $_.Trim() -ieq $ResetChoice.Trim() }).Count -gt 0
    return ($hasNA -and -not $hasReset)
}

# Returns the field XML with <CHOICE>$ResetChoice</CHOICE> appended, or $null if not needed.
function Add-ResetChoiceToFieldXml {
    param([string]$SchemaXml)
    if (-not (Test-NeedsResetChoice (Get-FieldXmlChoices $SchemaXml))) { return $null }
    $doc     = [xml]$SchemaXml
    $choices = $doc.DocumentElement.SelectSingleNode('CHOICES')
    $node    = $doc.CreateElement('CHOICE')
    $node.InnerText = $ResetChoice
    [void]$choices.AppendChild($node)
    return $doc.DocumentElement.OuterXml
}

# Adds $ResetChoice to every N/A choice column of one existing list. Returns the number of
# columns changed (or that would change, with -Preview).
function Invoke-QMSNAChoiceFix {
    param([string]$SiteUrl, [string]$ListId, [string]$ListTitle, [switch]$Preview)
    $changed = 0
    foreach ($f in (Get-SPFields -SiteUrl $SiteUrl -ListId $ListId)) {
        if ($f.ReadOnlyField -or $f.Hidden -or [string]$f.TypeAsString -notin @('Choice', 'MultiChoice')) { continue }
        $choices = @(Get-FieldXmlChoices ([string]$f.SchemaXml))
        if (-not (Test-NeedsResetChoice $choices)) { continue }
        $new = @($choices + $ResetChoice)
        $old = $choices -join ' | '
        $internal = [string]$f.InternalName
        if ($Preview) {
            $changed++
            Add-QMSFixLog 'NAChoice' $SiteUrl $ListTitle '' $internal $old ($new -join ' | ') 'WouldAddChoice' ''
            continue
        }
        try {
            Invoke-SPRest -SiteUrl $SiteUrl -Path "_api/web/lists(guid'$ListId')/fields(guid'$($f.Id)')" -Method POST -Body ([ordered]@{
                '__metadata' = @{ type = 'SP.FieldChoice' }
                Choices      = [ordered]@{
                    '__metadata' = @{ type = 'Collection(Edm.String)' }
                    results      = [object[]]$new
                }
            }) -ExtraHeaders @{ 'X-HTTP-Method' = 'MERGE'; 'IF-MATCH' = '*' } | Out-Null
            $changed++
            Add-QMSFixLog 'NAChoice' $SiteUrl $ListTitle '' $internal $old ($new -join ' | ') 'ChoiceAdded' ''
        } catch {
            Add-QMSFixLog 'NAChoice' $SiteUrl $ListTitle '' $internal $old ($new -join ' | ') 'Failed' "$_"
            throw "Could not add '$ResetChoice' to '$($f.Title)': $_"
        }
    }
    return $changed
}

# Removes duplicate columns from every public view of one list (first occurrence kept,
# order unchanged). Returns @{ Views = n; Removed = n }. -Preview reports without writing.
function Repair-QMSViewFields {
    param([string]$SiteUrl, [string]$ListId, [string]$ListTitle, [switch]$Preview)
    $res      = [PSCustomObject]@{ Views = 0; Removed = 0 }
    $listPath = "_api/web/lists(guid'$ListId')"
    $views    = @((Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/views?`$select=Id,Title,Hidden,PersonalView").results |
                  Where-Object { $_ -and -not $_.Hidden -and -not $_.PersonalView })
    foreach ($v in $views) {
        $vPath = "$listPath/views(guid'$($v.Id)')/ViewFields"
        $vf    = Invoke-SPRest -SiteUrl $SiteUrl -Path $vPath
        $names = @($(if ($vf.Items.PSObject.Properties['results']) { $vf.Items.results } else { $vf.Items }) |
                   Where-Object { $_ } | ForEach-Object { [string]$_ })
        $seen  = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
        $keep  = @($names | Where-Object { $seen.Add($_) })
        if ($keep.Count -eq $names.Count) { continue }

        $dups = @($names | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { "$($_.Name) x$($_.Count)" }) -join ', '
        $res.Views++
        $res.Removed += $names.Count - $keep.Count
        $status = if ($Preview) { 'WouldRemoveDuplicates' } else { 'DuplicatesRemoved' }
        Add-QMSFixLog 'ViewColumns' $SiteUrl $ListTitle '' "view '$($v.Title)'" ($names -join ', ') ($keep -join ', ') $status $dups
        if ($Preview) { continue }

        # Rebuild the view's columns in their original order, each once.
        Invoke-SPRest -SiteUrl $SiteUrl -Path "$vPath/removeallviewfields" -Method POST | Out-Null
        foreach ($n in $keep) {
            Invoke-SPRest -SiteUrl $SiteUrl -Path ("$vPath/addviewfield('{0}')" -f $n.Replace("'", "''")) -Method POST | Out-Null
        }
    }
    return $res
}

# Normalises existing Check no values on one list and fixes its default view
# (sort by Check no, $ViewRowLimit rows, paging, Check no column shown).
function Invoke-QMSCheckNoFix {
    param([string]$SiteUrl, [string]$ListId, [string]$ListTitle, [switch]$Preview)

    $res = [PSCustomObject]@{ Matched = $false; Changed = 0; Failed = 0; ViewUpdated = $false; DupViews = 0; DupRemoved = 0 }
    $listPath = "_api/web/lists(guid'$ListId')"

    $field = (Get-SPFields -SiteUrl $SiteUrl -ListId $ListId) |
        Where-Object { -not $_.ReadOnlyField -and (Test-QMSCheckNoField -InternalName ([string]$_.InternalName) -DisplayName ([string]$_.Title)) } |
        Select-Object -First 1
    if (-not $field) { return $res }
    if ([string]$field.TypeAsString -notin @('Text', 'Note')) {
        Write-Warning "     CheckNo: '$ListTitle' skipped - '$($field.Title)' is a $($field.TypeAsString) column, not text"
        return $res
    }
    $res.Matched = $true
    $internal = [string]$field.InternalName
    $rn       = Get-RestName $internal

    # -- Values ---------------------------------------------------------------
    $entityType = [string](Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath`?`$select=ListItemEntityTypeFullName").ListItemEntityTypeFullName
    foreach ($item in (Get-SPAllItems -SiteUrl $SiteUrl -ListId $ListId -Select "Id,$rn")) {
        $p = $item.PSObject.Properties[$rn]
        if (-not $p -or $null -eq $p.Value) { continue }
        $old = [string]$p.Value
        $new = ConvertTo-QMSCheckNumber $old
        if ([string]::IsNullOrWhiteSpace($old) -or $new -ceq $old) { continue }
        $itemId = [string]$item.Id
        if ($Preview) {
            $res.Changed++
            Add-QMSFixLog 'CheckNo' $SiteUrl $ListTitle $itemId $internal $old $new 'WouldUpdate' ''
            continue
        }
        try {
            $body = [ordered]@{ '__metadata' = @{ type = $entityType } }
            $body[$rn] = $new
            Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/items($itemId)" -Method POST -Body $body `
                -ExtraHeaders @{ 'X-HTTP-Method' = 'MERGE'; 'IF-MATCH' = '*' } | Out-Null
            $res.Changed++
            Add-QMSFixLog 'CheckNo' $SiteUrl $ListTitle $itemId $internal $old $new 'Updated' ''
        } catch {
            $res.Failed++
            Add-QMSFixLog 'CheckNo' $SiteUrl $ListTitle $itemId $internal $old $new 'Failed' "$_"
            Write-Warning "     CheckNo: '$ListTitle' item $itemId ($old -> $new) failed: $_"
        }
    }

    # -- Duplicate columns in views (Check no shown several times) ------------
    $dup = Repair-QMSViewFields -SiteUrl $SiteUrl -ListId $ListId -ListTitle $ListTitle -Preview:$Preview
    $res.DupViews   = $dup.Views
    $res.DupRemoved = $dup.Removed

    # -- Default view ---------------------------------------------------------
    $view   = Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/DefaultView?`$select=Id,ViewQuery,RowLimit,Paged"
    $viewId = [string]$view.Id
    $query  = [string]$view.ViewQuery
    $needs  = $false
    if (-not (Test-ViewSortQuery -Query $query -InternalName $internal)) {
        $query = Set-ViewSortQuery -Query $query -InternalName $internal
        $needs = $true
    }
    if ([int]$view.RowLimit -ne $ViewRowLimit -or -not [bool]$view.Paged) { $needs = $true }

    $vf      = Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/views(guid'$viewId')/ViewFields"
    $shown   = if ($vf.Items.PSObject.Properties['results']) { @($vf.Items.results) } else { @($vf.Items) }
    $addCol  = $internal -notin @($shown | ForEach-Object { [string]$_ })
    if ($addCol) { $needs = $true }

    if ($needs) {
        $res.ViewUpdated = $true
        if (-not $Preview) {
            Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/views(guid'$viewId')" -Method POST -Body ([ordered]@{
                '__metadata' = @{ type = 'SP.View' }
                ViewQuery    = $query
                RowLimit     = $ViewRowLimit
                Paged        = $true
            }) -ExtraHeaders @{ 'X-HTTP-Method' = 'MERGE'; 'IF-MATCH' = '*' } | Out-Null
            if ($addCol) {
                Invoke-SPRest -SiteUrl $SiteUrl -Path ("$listPath/views(guid'$viewId')/ViewFields/addviewfield('{0}')" -f $internal.Replace("'", "''")) -Method POST | Out-Null
            }
        }
    }
    return $res
}

# == Reference Links column ====================================================

# "Reference Links" -> "ReferenceLinks" (letters and digits only, so no _x0020_ escapes).
function Get-ReferenceLinksInternalName {
    $n = $ReferenceLinksColumn -replace '[^A-Za-z0-9]', ''
    if (-not $n) { throw "-ReferenceLinksColumn must contain at least one letter or digit." }
    if ($n -match '^[0-9]') { $n = "C$n" }
    return $n
}

# Enhanced rich text: several clickable links (documents, standards) per item.
function New-ReferenceLinksFieldXml {
    $name = Get-ReferenceLinksInternalName
    $disp = [System.Security.SecurityElement]::Escape($ReferenceLinksColumn)
    return ('<Field Type="Note" DisplayName="{0}" Name="{1}" StaticName="{1}" Required="FALSE" ' +
            'NumLines="6" RichText="TRUE" RichTextMode="FullHtml" IsolateStyles="TRUE" ' +
            'Sortable="FALSE" AppendOnly="FALSE" Group="QMS" ' +
            'Description="Links to existing documents or standards" />') -f $disp, $name
}

function Test-ReferenceLinksField {
    param([string]$InternalName, [string]$DisplayName)
    return ($InternalName -eq (Get-ReferenceLinksInternalName) -or $DisplayName -eq $ReferenceLinksColumn)
}

# Makes sure one existing list has the Reference Links column and shows it in its default view.
# Returns 'Added', 'AddedToView' or '' (already fine). -Preview reports without writing.
function Invoke-QMSReferenceLinksFix {
    param([string]$SiteUrl, [string]$ListId, [string]$ListTitle, [switch]$Preview)
    $listPath = "_api/web/lists(guid'$ListId')"
    $baseName = Get-ReferenceLinksInternalName
    # Exact internal name first, then ReferenceLinks0, ReferenceLinks1, ... (extra copies).
    $matches_ = @((Get-SPFields -SiteUrl $SiteUrl -ListId $ListId) |
        Where-Object { $_ -and -not $_.ReadOnlyField -and (Test-ReferenceLinksField -InternalName ([string]$_.InternalName) -DisplayName ([string]$_.Title)) } |
        Sort-Object @{ Expression = { if ([string]$_.InternalName -eq $baseName) { 0 } else { 1 } } }, @{ Expression = { [string]$_.InternalName } })
    $field = if ($matches_.Count) { $matches_[0] } else { $null }

    # Earlier runs could add the column more than once. Delete extra copies that hold no data;
    # keep (and report) any copy someone has already typed into.
    foreach ($extra in @($matches_ | Select-Object -Skip 1)) {
        $xName = [string]$extra.InternalName
        $xRest = Get-RestName $xName
        $used  = @((Get-SPAllItems -SiteUrl $SiteUrl -ListId $ListId -Select "Id,$xRest") |
                   Where-Object { $pv = $_.PSObject.Properties[$xRest]; $pv -and -not [string]::IsNullOrWhiteSpace([string]$pv.Value) }).Count
        if ($used) {
            Add-QMSFixLog 'ReferenceLinks' $SiteUrl $ListTitle '' $xName "duplicate of $([string]$field.InternalName)" 'kept' 'DuplicateKept' "$used item(s) have data in it"
            Write-Warning "     Links: '$ListTitle' has an extra '$ReferenceLinksColumn' column ($xName) with data in $used item(s) - kept, please merge by hand"
            continue
        }
        if ($Preview) {
            Add-QMSFixLog 'ReferenceLinks' $SiteUrl $ListTitle '' $xName "duplicate of $([string]$field.InternalName), empty" 'deleted' 'WouldDeleteDuplicate' ''
            continue
        }
        Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/fields(guid'$($extra.Id)')" -Method POST `
            -ExtraHeaders @{ 'X-HTTP-Method' = 'DELETE'; 'IF-MATCH' = '*' } | Out-Null
        Add-QMSFixLog 'ReferenceLinks' $SiteUrl $ListTitle '' $xName "duplicate of $([string]$field.InternalName), empty" 'deleted' 'DuplicateDeleted' ''
        Write-Host "     Links: '$ListTitle' - removed empty duplicate column $xName" -ForegroundColor Green
    }

    $status = ''
    if (-not $field) {
        $status = 'Added'
        if ($Preview) {
            Add-QMSFixLog 'ReferenceLinks' $SiteUrl $ListTitle '' (Get-ReferenceLinksInternalName) '' $ReferenceLinksColumn 'WouldAddColumn' ''
            return $status
        }
        try {
            Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/fields/createfieldasxml" -Method POST -Body @{
                parameters = [ordered]@{
                    '__metadata' = @{ type = 'SP.XmlSchemaFieldCreationInformation' }
                    SchemaXml    = (New-ReferenceLinksFieldXml)
                    Options      = $AddFieldInternalNameHint
                }
            } | Out-Null
        } catch {
            Add-QMSFixLog 'ReferenceLinks' $SiteUrl $ListTitle '' (Get-ReferenceLinksInternalName) '' $ReferenceLinksColumn 'Failed' "$_"
            throw "Could not add column '$ReferenceLinksColumn': $_"
        }
        $field = (Get-SPFields -SiteUrl $SiteUrl -ListId $ListId) |
            Where-Object { Test-ReferenceLinksField -InternalName ([string]$_.InternalName) -DisplayName ([string]$_.Title) } |
            Select-Object -First 1
        if (-not $field) { throw "Column '$ReferenceLinksColumn' was created but cannot be found." }
        Add-QMSFixLog 'ReferenceLinks' $SiteUrl $ListTitle '' ([string]$field.InternalName) '' $ReferenceLinksColumn 'ColumnAdded' ''
    }

    $internal = [string]$field.InternalName
    $vf    = Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/DefaultView/ViewFields"
    $shown = if ($vf.Items.PSObject.Properties['results']) { @($vf.Items.results) } else { @($vf.Items) }
    if ($internal -notin @($shown | ForEach-Object { [string]$_ })) {
        if (-not $status) { $status = 'AddedToView' }
        if (-not $Preview) {
            Invoke-SPRest -SiteUrl $SiteUrl -Path ("$listPath/DefaultView/ViewFields/addviewfield('{0}')" -f $internal.Replace("'", "''")) -Method POST | Out-Null
        }
        if ($status -eq 'AddedToView') {
            $s = if ($Preview) { 'WouldAddToView' } else { 'AddedToView' }
            Add-QMSFixLog 'ReferenceLinks' $SiteUrl $ListTitle '' $internal '' 'default view' $s ''
        }
    }
    return $status
}

# == Link columns: rich text with clickable links ==============================

# Rich text copy of a Hyperlink column on an existing list: FileLinks -> FileLinksRich.
$script:RichSuffix = 'Rich'

function Test-QMSLinkColumn {
    param([string]$InternalName, [string]$DisplayName)
    foreach ($c in @($LinkColumns)) {
        if (-not $c) { continue }
        if ($InternalName -eq $c -or $InternalName -eq ($c -replace ' ', '_x0020_') -or $DisplayName -eq $c) { return $true }
    }
    return $false
}

function Test-LooksLikeHtml {
    param([string]$Value)
    return ($Value -match '<\s*/?\s*(a|div|p|br|span|font|b|i|u|ul|ol|li|table)\b')
}

function Get-LinkHref {
    param([string]$Address)
    if ($Address -match '^\\\\')     { return 'file:' + ($Address -replace '\\', '/') }   # \\srv\share -> file://srv/share
    if ($Address -match '^(?i)www\.') { return "http://$Address" }
    return $Address
}

# Makes the addresses in a piece of HTML-safe text clickable.
# "Name (https://server/Shared Documents/a b.xlsx)" -> the whole bracketed address, spaces
# included, becomes the link (QMS values are written this way). Other addresses end at the
# first space. Handles http(s)://, www. and \\server\share.
function Add-LinksToText {
    param([string]$Text)
    $evaluator = [System.Text.RegularExpressions.MatchEvaluator] {
        param($m)
        if ($m.Groups['p'].Success) {
            $u = $m.Groups['p'].Value.Trim(); $pre = '('; $tail = ')'
        } else {
            $u = $m.Groups['b'].Value; $pre = ''; $tail = ''
            while ($u.Length -gt 1 -and '.,;:)]!?'.IndexOf($u[$u.Length - 1]) -ge 0) {
                $tail = $u.Substring($u.Length - 1) + $tail
                $u    = $u.Substring(0, $u.Length - 1)
            }
        }
        $href = (Get-LinkHref ([System.Net.WebUtility]::HtmlDecode($u))) -replace ' ', '%20'
        return ('{0}<a href="{1}" target="_blank">{2}</a>{3}' -f $pre, [System.Net.WebUtility]::HtmlEncode($href), $u, $tail)
    }
    $pattern = '(?i)\((?<p>\s*(?:https?://|\\\\|www\.)[^()<>"\r\n]+)\)|(?<b>(?:https?://|\\\\|www\.)[^\s<>"]+)'
    return [regex]::Replace($Text, $pattern, $evaluator)
}

# Plain text -> HTML: text kept (encoded), line breaks kept, addresses made clickable.
function ConvertTo-LinkHtml {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $Text }
    $lines = foreach ($line in ($Text.Trim() -split "\r?\n")) {
        Add-LinksToText ([System.Net.WebUtility]::HtmlEncode($line.TrimEnd()))
    }
    return '<div>' + ($lines -join '<br>') + '</div>'
}

# HTML value without links (e.g. old plain text that SharePoint now returns wrapped in
# <div class="ExternalClass...">) -> same HTML with the addresses in its text made clickable
# and its line breaks kept. Tags are left as they are. Returns the value unchanged when it
# already contains a link.
function Add-LinksToHtml {
    param([string]$Html)
    if ([string]::IsNullOrWhiteSpace($Html) -or $Html -match '<\s*a\s') { return $Html }
    $parts = [regex]::Split($Html, '(<[^>]+>)')
    $out = foreach ($part in $parts) {
        if ($part.StartsWith('<') -or -not $part.Trim()) { $part; continue }
        (Add-LinksToText $part.Trim("`r", "`n")) -replace "\r?\n", '<br>'
    }
    return ($out -join '')
}
# Hyperlink value -> HTML link (description as text).
function ConvertTo-UrlHtml {
    param([string]$Url, [string]$Description)
    if ([string]::IsNullOrWhiteSpace($Url)) { return $null }
    $text = if ([string]::IsNullOrWhiteSpace($Description)) { $Url } else { $Description }
    return ('<div><a href="{0}" target="_blank">{1}</a></div>' -f
            [System.Net.WebUtility]::HtmlEncode((Get-LinkHref $Url)), [System.Net.WebUtility]::HtmlEncode($text))
}

function New-RichNoteFieldXml {
    param([string]$Name, [string]$DisplayName, [string]$Description)
    $doc = New-Object System.Xml.XmlDocument
    $el  = $doc.CreateElement('Field')
    foreach ($kv in ([ordered]@{
        Type = 'Note'; DisplayName = $DisplayName; Name = $Name; StaticName = $Name; Required = 'FALSE'
        NumLines = '6'; RichText = 'TRUE'; RichTextMode = 'FullHtml'; IsolateStyles = 'TRUE'
        Sortable = 'FALSE'; AppendOnly = 'FALSE'; Group = 'QMS'
    }).GetEnumerator()) { [void]$el.SetAttribute($kv.Key, $kv.Value) }
    if ($Description) { [void]$el.SetAttribute('Description', $Description) }
    [void]$doc.AppendChild($el)
    return $el.OuterXml
}

# Field XML with rich text switched on, or $null when it already is.
function Set-RichTextFieldXml {
    param([string]$SchemaXml)
    $el = ([xml]$SchemaXml).DocumentElement
    if ($el.GetAttribute('RichText') -eq 'TRUE' -and $el.GetAttribute('RichTextMode') -eq 'FullHtml') { return $null }
    [void]$el.SetAttribute('RichText', 'TRUE')
    [void]$el.SetAttribute('RichTextMode', 'FullHtml')
    [void]$el.SetAttribute('IsolateStyles', 'TRUE')
    return $el.OuterXml
}

# Converts the link columns of one existing list. Returns counts.
function Invoke-QMSLinkColumnsFix {
    param([string]$SiteUrl, [string]$ListId, [string]$ListTitle, [switch]$Preview)

    $res      = [PSCustomObject]@{ Columns = 0; Values = 0; Failed = 0 }
    $listPath = "_api/web/lists(guid'$ListId')"
    $fields   = @((Get-SPFields -SiteUrl $SiteUrl -ListId $ListId) | Where-Object { $_ })
    $byName   = @{}
    foreach ($f in $fields) { $byName[[string]$f.InternalName] = $f }
    $entityType = $null
    $wouldStatus = if ($Preview) { 'WouldConvert' } else { 'Converted' }

    foreach ($f in $fields) {
        if ($f.ReadOnlyField -or $f.Hidden) { continue }
        $internal = [string]$f.InternalName
        $type     = [string]$f.TypeAsString
        if (-not (Test-QMSLinkColumn -InternalName $internal -DisplayName ([string]$f.Title))) { continue }
        # A FileLinksRich copy is handled together with its Hyperlink column.
        if ($internal.EndsWith($script:RichSuffix) -and $byName.Contains($internal.Substring(0, $internal.Length - $script:RichSuffix.Length))) { continue }
        if (-not $entityType) {
            $entityType = [string](Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath`?`$select=ListItemEntityTypeFullName").ListItemEntityTypeFullName
        }

        if ($type -eq 'Note') {
            # -- Plain text column: switch to rich text, then rewrite values -------
            $fieldPath = "$listPath/fields(guid'$($f.Id)')"
            $xml = Set-RichTextFieldXml ([string]$f.SchemaXml)
            if ($xml) {
                $res.Columns++
                Add-QMSFixLog 'LinkColumn' $SiteUrl $ListTitle '' $internal 'plain text' 'rich text' $wouldStatus ''
                if (-not $Preview) {
                    try {
                        Invoke-SPRest -SiteUrl $SiteUrl -Path "$fieldPath" -Method POST `
                            -Body ([ordered]@{ '__metadata' = @{ type = 'SP.Field' }; SchemaXml = $xml }) `
                            -ExtraHeaders @{ 'X-HTTP-Method' = 'MERGE'; 'IF-MATCH' = '*' } | Out-Null
                    } catch { Write-Warning "     Links: '$ListTitle' column '$($f.Title)' - schema update refused ($_), trying the rich text setting" }
                }
            }

            # Some farms accept the schema update without applying it. Check the column really
            # is rich text before rewriting any value - HTML in a plain text column would show
            # as raw <div><a ...> tags.
            if (-not $Preview) {
                $isRich = [bool](Invoke-SPRest -SiteUrl $SiteUrl -Path "$fieldPath`?`$select=RichText").RichText
                if (-not $isRich) {
                    Invoke-SPRest -SiteUrl $SiteUrl -Path "$fieldPath" -Method POST `
                        -Body ([ordered]@{ '__metadata' = @{ type = 'SP.FieldMultiLineText' }; RichText = $true }) `
                        -ExtraHeaders @{ 'X-HTTP-Method' = 'MERGE'; 'IF-MATCH' = '*' } | Out-Null
                    $isRich = [bool](Invoke-SPRest -SiteUrl $SiteUrl -Path "$fieldPath`?`$select=RichText").RichText
                }
                if (-not $isRich) {
                    Add-QMSFixLog 'LinkColumn' $SiteUrl $ListTitle '' $internal 'plain text' 'rich text' 'Failed' 'SharePoint did not switch the column to rich text'
                    throw "SharePoint did not switch column '$($f.Title)' to rich text - its values were left unchanged."
                }
                if ($xml) { Write-Host "     Links: '$ListTitle' column '$($f.Title)' is now rich text" -ForegroundColor Green }
            }

            $rn = Get-RestName $internal
            $columnValues = 0
            foreach ($item in (Get-SPAllItems -SiteUrl $SiteUrl -ListId $ListId -Select "Id,$rn")) {
                $pr = $item.PSObject.Properties[$rn]
                if (-not $pr -or $null -eq $pr.Value) { continue }
                $old = [string]$pr.Value
                if ([string]::IsNullOrWhiteSpace($old)) { continue }
                # Once the column is rich text SharePoint returns old plain values wrapped in a
                # <div>; those still need their links. Values that already have a link are left.
                $new = if (Test-LooksLikeHtml $old) { Add-LinksToHtml $old } else { ConvertTo-LinkHtml $old }
                if ($new -ceq $old) { continue }
                $itemId = [string]$item.Id
                if ($Preview) { $res.Values++; Add-QMSFixLog 'LinkValue' $SiteUrl $ListTitle $itemId $internal $old $new 'WouldConvert' ''; continue }
                try {
                    $body = [ordered]@{ '__metadata' = @{ type = $entityType } }
                    $body[$rn] = $new
                    Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/items($itemId)" -Method POST -Body $body `
                        -ExtraHeaders @{ 'X-HTTP-Method' = 'MERGE'; 'IF-MATCH' = '*' } | Out-Null
                    $res.Values++
                    $columnValues++
                    Add-QMSFixLog 'LinkValue' $SiteUrl $ListTitle $itemId $internal $old $new 'Converted' ''
                } catch {
                    $res.Failed++
                    Add-QMSFixLog 'LinkValue' $SiteUrl $ListTitle $itemId $internal $old $new 'Failed' "$_"
                    Write-Warning "     Links: '$ListTitle' item $itemId ($internal) failed: $_"
                }
            }
            if ($columnValues) { Write-Host "     Links: '$ListTitle' column '$($f.Title)' - $columnValues value(s) made clickable" -ForegroundColor Green }
        }
        elseif ($type -eq 'URL') {
            # -- Hyperlink column: rich text copy alongside, old column kept -----
            $newName     = "$internal$($script:RichSuffix)"
            $display     = [string]$f.Title
            $baseDisplay = $display -replace ' \(old\)$', ''
            $hasCopy     = $byName.Contains($newName)

            if (-not $hasCopy) {
                $res.Columns++
                Add-QMSFixLog 'LinkColumn' $SiteUrl $ListTitle '' $internal "Hyperlink '$display'" "rich text copy $newName; old column renamed '$baseDisplay (old)'" $wouldStatus ''
                if (-not $Preview) {
                    if ($display -notmatch ' \(old\)$') {
                        Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/fields(guid'$($f.Id)')" -Method POST `
                            -Body ([ordered]@{ '__metadata' = @{ type = 'SP.Field' }; Title = "$baseDisplay (old)" }) `
                            -ExtraHeaders @{ 'X-HTTP-Method' = 'MERGE'; 'IF-MATCH' = '*' } | Out-Null
                    }
                    Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/fields/createfieldasxml" -Method POST -Body @{
                        parameters = [ordered]@{
                            '__metadata' = @{ type = 'SP.XmlSchemaFieldCreationInformation' }
                            SchemaXml    = (New-RichNoteFieldXml -Name $newName -DisplayName $baseDisplay -Description 'Links to existing documents or standards')
                            Options      = $AddFieldInternalNameHint
                        }
                    } | Out-Null
                    foreach ($m in 'setshowinnewform(false)', 'setshowineditform(false)') {
                        try { Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/fields(guid'$($f.Id)')/$m" -Method POST | Out-Null }
                        catch { Write-Warning "     Links: could not hide '$display' from the forms: $_" }
                    }
                    $hasCopy = $true
                }
            }

            # Copy each link into the rich text column (only where the copy is still empty).
            $rn     = Get-RestName $internal
            $rnNew  = Get-RestName $newName
            $select = if ($hasCopy) { "Id,$rn,$rnNew" } else { "Id,$rn" }
            foreach ($item in (Get-SPAllItems -SiteUrl $SiteUrl -ListId $ListId -Select $select)) {
                $pr = $item.PSObject.Properties[$rn]
                if (-not $pr -or $null -eq $pr.Value -or -not $pr.Value.PSObject.Properties['Url'] -or -not $pr.Value.Url) { continue }
                if ($hasCopy) {
                    $cur = $item.PSObject.Properties[$rnNew]
                    if ($cur -and -not [string]::IsNullOrWhiteSpace([string]$cur.Value)) { continue }
                }
                $old    = "$($pr.Value.Url), $($pr.Value.Description)"
                $new    = ConvertTo-UrlHtml ([string]$pr.Value.Url) ([string]$pr.Value.Description)
                $itemId = [string]$item.Id
                if ($Preview) { $res.Values++; Add-QMSFixLog 'LinkValue' $SiteUrl $ListTitle $itemId $newName $old $new 'WouldCopy' ''; continue }
                try {
                    $body = [ordered]@{ '__metadata' = @{ type = $entityType } }
                    $body[$rnNew] = $new
                    Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/items($itemId)" -Method POST -Body $body `
                        -ExtraHeaders @{ 'X-HTTP-Method' = 'MERGE'; 'IF-MATCH' = '*' } | Out-Null
                    $res.Values++
                    Add-QMSFixLog 'LinkValue' $SiteUrl $ListTitle $itemId $newName $old $new 'Copied' ''
                } catch {
                    $res.Failed++
                    Add-QMSFixLog 'LinkValue' $SiteUrl $ListTitle $itemId $newName $old $new 'Failed' "$_"
                    Write-Warning "     Links: '$ListTitle' item $itemId ($newName) failed: $_"
                }
            }

            # Default view: the rich text copy takes the old column's place.
            if (-not $Preview -and $hasCopy) {
                try {
                    $view   = Invoke-SPRest -SiteUrl $SiteUrl -Path "$listPath/DefaultView?`$select=Id"
                    $vPath  = "$listPath/views(guid'$($view.Id)')/ViewFields"
                    $vf     = Invoke-SPRest -SiteUrl $SiteUrl -Path $vPath
                    $names  = @($(if ($vf.Items.PSObject.Properties['results']) { $vf.Items.results } else { $vf.Items }) | ForEach-Object { [string]$_ })
                    $oldIdx = [array]::IndexOf($names, $internal)
                    if ($newName -notin $names) {
                        Invoke-SPRest -SiteUrl $SiteUrl -Path ("$vPath/addviewfield('{0}')" -f $newName) -Method POST | Out-Null
                        if ($oldIdx -ge 0) {
                            try { Invoke-SPRest -SiteUrl $SiteUrl -Path "$vPath/moveviewfieldto" -Method POST -Body @{ field = $newName; index = $oldIdx } | Out-Null } catch {}
                        }
                    }
                    if ($oldIdx -ge 0) {
                        Invoke-SPRest -SiteUrl $SiteUrl -Path ("$vPath/removeviewfield('{0}')" -f $internal) -Method POST | Out-Null
                    }
                } catch { Write-Warning "     Links: could not update the default view of '$ListTitle': $_" }
            }
        }
    }
    return $res
}

# == Left menu: remove "Recent" ================================================

# Removes the "Recent" Quick Launch heading (and the links under it) from one site.
# Returns the number of headings removed (or that would be, with -Preview).
function Remove-QMSRecentNav {
    param([string]$SiteUrl, [switch]$Preview)
    $top     = @((Invoke-SPRest -SiteUrl $SiteUrl -Path '_api/web/navigation/QuickLaunch?$select=Id,Title').results | Where-Object { $_ })
    $removed = 0
    foreach ($node in @($top | Where-Object { ([string]$_.Title).Trim() -eq $RecentHeading })) {
        $children = @()
        try {
            $children = @((Invoke-SPRest -SiteUrl $SiteUrl -Path ('_api/web/navigation/GetNodeById({0})/Children?$select=Title' -f [int]$node.Id)).results |
                          Where-Object { $_ } | ForEach-Object { [string]$_.Title })
        } catch {}
        $removed++
        $status = if ($Preview) { 'WouldRemoveNav' } else { 'NavRemoved' }
        Add-QMSFixLog 'RecentNav' $SiteUrl '' '' "Quick Launch '$($node.Title)'" ($children -join ', ') '' $status ''
        if ($Preview) { continue }
        Invoke-SPRest -SiteUrl $SiteUrl -Path ('_api/web/navigation/GetNodeById({0})' -f [int]$node.Id) -Method POST `
            -ExtraHeaders @{ 'X-HTTP-Method' = 'DELETE'; 'IF-MATCH' = '*' } | Out-Null
    }
    return $removed
}

# == Target sites ==============================================================

# -TargetSiteUrls plus -CsvPath rows, de-duplicated; asks for one URL when neither is given.
function Get-QMSTargetSites {
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $urls = New-Object System.Collections.Generic.List[string]
    $raw  = New-Object System.Collections.Generic.List[string]
    foreach ($u in @($TargetSiteUrls)) { if ($u) { $raw.Add([string]$u) } }

    if ($CsvPath) {
        if (-not (Test-Path -LiteralPath $CsvPath -PathType Leaf)) { throw "CSV not found: $CsvPath" }
        foreach ($row in @(Import-Csv -LiteralPath $CsvPath)) {
            $u = $null
            foreach ($col in 'SiteUrl', 'Url', 'ProjectSiteUrl', 'ProjectUrl') {
                $p = $row.PSObject.Properties[$col]
                if ($p -and -not [string]::IsNullOrWhiteSpace([string]$p.Value)) { $u = [string]$p.Value; break }
            }
            if ($u) { $raw.Add($u) } else { Write-Warning "CSV row without a site URL skipped." }
        }
    }

    if ($raw.Count -eq 0 -and -not $ExportPath -and -not $script:TargetsExplicit) {
        Write-Host "`nNo target site specified." -ForegroundColor Yellow
        try {
            $entered = Read-Host "Paste the target SharePoint site URL (or press Enter to cancel)"
        } catch {
            throw "No target site supplied. Re-run with: -TargetSiteUrls ""https://<server>/sites/<site>"" or -CsvPath <file>"
        }
        if ([string]::IsNullOrWhiteSpace($entered)) { throw "No target site supplied - nothing to do." }
        $raw.Add($entered.Trim())
    }

    foreach ($u in $raw) {
        if ([string]::IsNullOrWhiteSpace($u)) { continue }
        $root = Get-SiteRoot $u
        if ($seen.Add($root)) { $urls.Add($root) }
    }
    return $urls.ToArray()
}

# == Choose the QMS option =====================================================

if ($Option -and ($ImportPath -or $SourceSiteUrl)) {
    Write-Warning "-Option is ignored because -ImportPath or -SourceSiteUrl was given."
}

if (-not $FixOnly -and -not $ImportPath -and -not $SourceSiteUrl -and -not $Option) {
    Write-Host ""
    Write-Host "Which QMS option do you want to deploy?" -ForegroundColor Cyan
    Write-Host "  1  Standard  - $($script:OptionLabels['Standard'])"
    Write-Host "  2  BA        - $($script:OptionLabels['BA'])"
    Write-Host "  3  FP        - $($script:OptionLabels['FP'])"
    Write-Host "  4  Fix existing lists only (Check no, N/A choice, links - no deployment)"
    $chosen = $false
    while (-not $chosen) {
        try {
            $answer = Read-Host "Enter 1, 2, 3 or 4 (or Standard / BA / FP), Enter to cancel"
        } catch {
            throw "No option chosen. Re-run with -Option Standard, -Option BA or -Option FP (or -FixOnly)."
        }
        $a = ([string]$answer).Trim()
        if (-not $a) { throw "No option chosen - nothing to do." }
        if     ($a -match '^(1|s|std|standard)$') { $Option = 'Standard'; $chosen = $true }
        elseif ($a -match '^(2|ba|b&a)$')         { $Option = 'BA';       $chosen = $true }
        elseif ($a -match '^(3|fp|f&p)$')         { $Option = 'FP';       $chosen = $true }
        elseif ($a -match '^(4|fix( only)?)$')    { $FixOnly = $true;     $chosen = $true }
        else   { Write-Host "  '$a' is not one of the options." -ForegroundColor Yellow }
    }
}

# == Mode: fix existing lists only =============================================

if ($FixOnly) {
    if ($SkipCheckNoFix -and $SkipNAChoiceFix -and $SkipReferenceLinks -and $SkipLinkConversion) { throw "-FixOnly with every -Skip* switch leaves nothing to do." }
    $sites = @(Get-QMSTargetSites)
    if ($sites.Count -eq 0) { Write-Host "`nNo target sites - nothing to do.`n" -ForegroundColor Cyan; return }

    Write-Host "`n=== FIX EXISTING LISTS (no deployment) ===" -ForegroundColor Cyan
    Write-Host "  Sites    : $($sites.Count)"
    if (-not $SkipCheckNoFix)  { Write-Host "  Check no : $CheckNoColumn (1-2-3 -> 01.02.03); default view sorted, $ViewRowLimit rows per page" }
    if (-not $SkipNAChoiceFix) { Write-Host "  N/A      : add '$ResetChoice' to choice columns that only offer N/A" }
    if (-not $SkipReferenceLinks) { Write-Host "  Links    : add '$ReferenceLinksColumn' to custom lists titled like '$QmsListPattern'" }
    if (-not $SkipLinkConversion) { Write-Host "  Links    : make $($LinkColumns -join ', ') rich text with clickable links (same lists)" }
    if (-not $KeepRecentNav)      { Write-Host "  Menu     : remove the '$RecentHeading' heading from the left menu" }
    if ($DryRun) { Write-Host "`n*** DRY RUN - nothing will be written to any target ***" -ForegroundColor Magenta }

    $totals = [ordered]@{ Sites = 0; SitesFailed = 0; ListsChecked = 0; ValuesFixed = 0; ValuesFailed = 0; ViewsUpdated = 0; NAColumnsFixed = 0; LinkColumnsAdded = 0; LinkColumnsConverted = 0; LinkValuesConverted = 0; DuplicateColumnsRemoved = 0; RecentMenusRemoved = 0; ListErrors = 0 }
    foreach ($siteUrl in $sites) {
        $totals.Sites++
        Write-Host "`n  -> $siteUrl" -ForegroundColor Yellow
        try {
            try {
                $web = Invoke-SPRest -SiteUrl $siteUrl -Path '_api/web?$select=Title'
            } catch {
                $m = [string]$_
                if ($m -match '^HTTP 401') { throw "Sign-in rejected ($m). Run as a Windows account with access to this site, or pass -Credential (Get-Credential)." }
                throw "Could not reach site: $m"
            }
            Write-Host "     Connected: $($web.Title)" -ForegroundColor Gray
            $lists = @((Invoke-SPRest -SiteUrl $siteUrl -Path '_api/web/lists?$select=Id,Title,Hidden,BaseTemplate&$top=5000').results |
                       Where-Object { $_ -and -not $_.Hidden })
            $found = 0
            foreach ($l in $lists) {
                $parts = @()
                $color = 'Green'
                $verb  = if ($DryRun) { 'would ' } else { '' }
                if (-not $SkipCheckNoFix) {
                    try {
                        $fix = Invoke-QMSCheckNoFix -SiteUrl $siteUrl -ListId ([string]$l.Id) -ListTitle ([string]$l.Title) -Preview:$DryRun
                        if ($fix.Matched) {
                            $totals.ValuesFixed  += $fix.Changed
                            $totals.ValuesFailed += $fix.Failed
                            if ($fix.ViewUpdated) { $totals.ViewsUpdated++ }
                            if ($fix.Failed) { $color = 'Yellow' }
                            $vtext  = if ($fix.ViewUpdated) { "${verb}update view" } else { 'view OK' }
                            if ($fix.DupViews) { $vtext += ", ${verb}remove $($fix.DupRemoved) duplicate column(s) in $($fix.DupViews) view(s)" }
                            $totals.DuplicateColumnsRemoved += $fix.DupRemoved
                            $parts += "Check no: ${verb}fix $($fix.Changed), $vtext"
                        }
                    } catch {
                        $totals.ListErrors++; $color = 'Yellow'
                        Add-QMSFixLog 'CheckNo' $siteUrl ([string]$l.Title) '' $CheckNoColumn '' '' 'Failed' "$_"
                        Write-Warning "     '$($l.Title)' Check no failed: $_"
                    }
                }
                if (-not $SkipNAChoiceFix) {
                    try {
                        $na = Invoke-QMSNAChoiceFix -SiteUrl $siteUrl -ListId ([string]$l.Id) -ListTitle ([string]$l.Title) -Preview:$DryRun
                        if ($na) {
                            $totals.NAColumnsFixed += $na
                            $parts += "N/A: ${verb}add '$ResetChoice' to $na column(s)"
                        }
                    } catch {
                        $totals.ListErrors++; $color = 'Yellow'
                        Write-Warning "     '$($l.Title)' N/A choice failed: $_"
                    }
                }
                if (-not $SkipReferenceLinks -and [int]$l.BaseTemplate -eq 100 -and [string]$l.Title -match $QmsListPattern) {
                    try {
                        $rl = Invoke-QMSReferenceLinksFix -SiteUrl $siteUrl -ListId ([string]$l.Id) -ListTitle ([string]$l.Title) -Preview:$DryRun
                        if ($rl -eq 'Added')       { $totals.LinkColumnsAdded++; $parts += "${verb}add '$ReferenceLinksColumn'" }
                        if ($rl -eq 'AddedToView') { $parts += "${verb}show '$ReferenceLinksColumn' in view" }
                    } catch {
                        $totals.ListErrors++; $color = 'Yellow'
                        Write-Warning "     '$($l.Title)' Reference Links failed: $_"
                    }
                }
                if (-not $SkipLinkConversion -and [int]$l.BaseTemplate -eq 100 -and [string]$l.Title -match $QmsListPattern) {
                    try {
                        $lc = Invoke-QMSLinkColumnsFix -SiteUrl $siteUrl -ListId ([string]$l.Id) -ListTitle ([string]$l.Title) -Preview:$DryRun
                        if ($lc.Columns -or $lc.Values -or $lc.Failed) {
                            $totals.LinkColumnsConverted += $lc.Columns
                            $totals.LinkValuesConverted  += $lc.Values
                            $totals.ValuesFailed         += $lc.Failed
                            if ($lc.Failed) { $color = 'Yellow' }
                            $parts += "link columns: ${verb}convert $($lc.Columns) column(s), $($lc.Values) value(s)"
                        }
                    } catch {
                        $totals.ListErrors++; $color = 'Yellow'
                        Write-Warning "     '$($l.Title)' link columns failed: $_"
                    }
                }
                if ($parts.Count) {
                    $found++
                    $totals.ListsChecked++
                    Write-Host ("     {0,-40} {1}" -f $l.Title, ($parts -join '; ')) -ForegroundColor $color
                }
            }
            if (-not $found) { Write-Host "     Nothing to fix in the lists on this site." -ForegroundColor Gray }

            # Last step: drop the "Recent" heading from the left menu.
            if (-not $KeepRecentNav) {
                try {
                    $rn = Remove-QMSRecentNav -SiteUrl $siteUrl -Preview:$DryRun
                    if ($rn) {
                        $totals.RecentMenusRemoved += $rn
                        $verb = if ($DryRun) { 'would remove' } else { 'removed' }
                        Write-Host "     Menu: $verb the '$RecentHeading' heading from the left menu" -ForegroundColor Green
                    }
                } catch {
                    $totals.ListErrors++
                    Write-Warning "     Menu: could not remove '$RecentHeading': $_"
                }
            }
        } catch {
            $totals.SitesFailed++
            Add-QMSFixLog 'Site' $siteUrl '' '' '' '' '' 'Failed' "$_"
            Write-Warning "  FAILED: $siteUrl - $_"
        }
    }

    Write-Host "`n================== SUMMARY ==================" -ForegroundColor Cyan
    if ($DryRun) { Write-Host "  (DRY RUN - nothing was written)" -ForegroundColor Magenta }
    foreach ($kv in $totals.GetEnumerator()) { Write-Host ("  {0,-24}: {1}" -f $kv.Key, $kv.Value) }
    Write-Host ""
    Write-QMSFixLog
    return
}

# == Mode: deploy ==============================================================

if (-not $ImportPath -and -not $SourceSiteUrl) {
    Write-Host "`nOption: $($script:OptionLabels[$Option])" -ForegroundColor Cyan
    $ImportPath = Expand-EmbeddedData $Option
}

# == Acquire the payload: load a snapshot, or read the source site =============

$payload = $null

if ($ImportPath) {
    Write-Host "`n[1/3] Loading snapshot (no source site will be contacted)..." -ForegroundColor Cyan
    if (-not (Test-Path $ImportPath)) { throw "Snapshot not found: $ImportPath" }
    $payload = ConvertTo-HashtableDeep (Get-Content -Path $ImportPath -Raw | ConvertFrom-Json)
    if ([int]$payload['SchemaVersion'] -ne $SnapshotSchemaVersion) {
        Write-Warning "  Snapshot schema version $($payload['SchemaVersion']) != expected $SnapshotSchemaVersion - proceeding, but verify results."
    }
    Write-Host "  Snapshot : $ImportPath" -ForegroundColor Gray
    Write-Host "  Captured : $($payload['CapturedUtc']) UTC  from  $($payload['SourceSiteUrl'])" -ForegroundColor Gray
    $total = 0
    foreach ($l in @($payload['ListOrder'])) { $total += @($payload['Lists'][[string]$l]['Items']).Count }
    Write-Host "  Contents : $(@($payload['ListOrder']).Count) list(s), $total item(s)" -ForegroundColor Gray

    # -ListNames narrows a snapshot deployment, e.g. to pilot a single list first.
    if ($PSBoundParameters.ContainsKey('ListNames')) {
        $inSnapshot = @($payload['ListOrder'] | ForEach-Object { [string]$_ })
        $notFound   = @($ListNames | Where-Object { $_ -notin $inSnapshot })
        if ($notFound.Count) { Write-Warning "  Not in snapshot, ignored: $($notFound -join ', ')" }
        $payload['ListOrder'] = [object[]]@($inSnapshot | Where-Object { $_ -in $ListNames })
        Write-Host "  Selected : $(@($payload['ListOrder']).Count) list(s) via -ListNames" -ForegroundColor Gray
    }

    # A snapshot may name its own Quick Launch heading (the B&A one does); -NavigationHeading wins.
    if (-not $PSBoundParameters.ContainsKey('NavigationHeading') -and $payload['NavigationHeading']) {
        $NavigationHeading = [string]$payload['NavigationHeading']
    }

    # Snapshots from the Online script may carry attributes older farms do not know.
    foreach ($l in @($payload['ListOrder'])) {
        foreach ($f in @($payload['Lists'][[string]$l]['FieldXml'])) {
            if ($f) { $f['Xml'] = ConvertTo-PortableFieldXml -SchemaXml ([string]$f['Xml']) -Strip $StripAttributes }
        }
    }
} else {
    $src = Get-SiteRoot $SourceSiteUrl
    Write-Host "`n[1/3] Reading source site..." -ForegroundColor Cyan
    try {
        $web = Invoke-SPRest -SiteUrl $src -Path '_api/web?$select=Title,ServerRelativeUrl'
    } catch {
        $m = [string]$_
        if ($m -match '^HTTP 401') { throw "Source rejected the sign-in ($m). Run as a Windows account with access to $src, or pass -Credential (Get-Credential)." }
        throw "Could not reach source $src : $m"
    }
    Write-Host "  Source: $($web.Title)" -ForegroundColor Gray

    $index       = Get-SPListIndex -SiteUrl $src
    $lists       = [ordered]@{}
    $order       = New-Object System.Collections.Generic.List[string]
    $meta        = @{}   # listName -> { Id, Fields }
    $lookupNames = New-Object System.Collections.Generic.List[string]

    foreach ($listName in $ListNames) {
        if (-not $index.Contains($listName)) { Write-Warning "  '$listName' not found on source - skipped"; continue }
        $l = $index[$listName]
        try {
            $fields   = Get-SPFields -SiteUrl $src -ListId $l.Id
            $writable = @($fields | Where-Object { -not $_.ReadOnlyField -and -not $_.Hidden -and ([string]$_.InternalName) -notin $SkipFields })

            $fieldXml = New-Object System.Collections.Generic.List[object]
            $lfMap    = [ordered]@{}
            $ufNames  = New-Object System.Collections.Generic.List[string]
            $titleDisplayName = $null

            foreach ($f in $writable) {
                if ([string]$f.Id -eq $TitleFieldId) { $titleDisplayName = [string]$f.Title; continue }
                $fieldXml.Add([ordered]@{ Name = [string]$f.InternalName; Xml = (ConvertTo-PortableFieldXml -SchemaXml ([string]$f.SchemaXml) -Strip $StripAttributes) })

                $t = [string]$f.TypeAsString
                if ($t -eq 'User' -or $t -eq 'UserMulti') { $ufNames.Add([string]$f.InternalName) }
                elseif ($t -eq 'Lookup' -or $t -eq 'LookupMulti') {
                    $refTitle = $null
                    $m = [regex]::Match([string]$f.SchemaXml, 'List="\{?([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})\}?"')
                    if ($m.Success) {
                        try {
                            $refTitle = (Invoke-SPRest -SiteUrl $src -Path (("_api/web/lists(guid'{0}')" -f $m.Groups[1].Value) + '?$select=Title')).Title
                        } catch { Write-Warning "    Cannot resolve lookup list for '$($f.InternalName)': $_" }
                    } elseif ([string]$f.SchemaXml -match 'List="Self"') {
                        $refTitle = $listName
                    }
                    if ($refTitle) {
                        $lfMap[[string]$f.InternalName] = [ordered]@{ ListName = $refTitle; IsMulti = ($t -eq 'LookupMulti') }
                        if ($refTitle -notin $lookupNames) { $lookupNames.Add($refTitle) }
                    }
                }
            }

            $viewTitle = $null; $viewFields = @()
            try {
                $dv        = Invoke-SPRest -SiteUrl $src -Path (("_api/web/lists(guid'{0}')/DefaultView" -f $l.Id) + '?$select=Title')
                $viewTitle = [string]$dv.Title
                $vf        = Invoke-SPRest -SiteUrl $src -Path ("_api/web/lists(guid'{0}')/DefaultView/ViewFields" -f $l.Id)
                $viewFields = if ($vf.Items.PSObject.Properties['results']) { @($vf.Items.results) } else { @($vf.Items) }
            } catch { Write-Warning "    Could not read default view for '$listName': $_" }

            $lists[$listName] = [ordered]@{
                FieldXml         = [object[]]$fieldXml.ToArray()
                ViewFields       = [object[]]@($viewFields | ForEach-Object { [string]$_ })
                ViewTitle        = $viewTitle
                Description      = [string]$l.Description
                OnQuickLaunch    = $false
                TitleDisplayName = $titleDisplayName
                WritableFields   = [object[]]@($writable | ForEach-Object { [string]$_.InternalName })
                UserFields       = [object[]]$ufNames.ToArray()
                LookupFields     = $lfMap
                Items            = @()
            }
            $meta[$listName] = @{ Id = [string]$l.Id; Fields = $writable }
            $order.Add($listName)

            Write-Host ("  {0,-36} {1,2} field(s), {2,2} view col(s), {3,2} user, {4,2} lookup" -f `
                $listName, $fieldXml.Count, @($viewFields).Count, $ufNames.Count, $lfMap.Count) -ForegroundColor Gray
        } catch {
            Write-Warning "  Could not capture '$listName': $_"
        }
    }

    Write-Host "`n[2/3] Reading items from source..." -ForegroundColor Cyan

    # Lookup lists: source item ID -> match value, so lookups can be stored by value.
    $lookupValueMaps = @{}
    foreach ($ln in $lookupNames) {
        $map = @{}
        if ($index.Contains($ln)) {
            $rn = Get-RestName $LookupMatchColumn
            foreach ($i in (Get-SPAllItems -SiteUrl $src -ListId $index[$ln].Id -Select "Id,$rn")) {
                $p = $i.PSObject.Properties[$rn]
                if ($p -and $null -ne $p.Value) { $map[[string]$i.Id] = [string]$p.Value }
            }
        }
        $lookupValueMaps[$ln] = $map
        Write-Host "    $($map.Count) item(s) indexed in lookup list '$ln'" -ForegroundColor Gray
    }

    $totalItems = 0
    foreach ($listName in $order) {
        $fields = $meta[$listName].Fields
        $select = New-Object System.Collections.Generic.List[string]
        $expand = New-Object System.Collections.Generic.List[string]
        $select.Add('Id')
        foreach ($f in $fields) {
            $rn = Get-RestName ([string]$f.InternalName)
            $t  = [string]$f.TypeAsString
            if ($t -eq 'User' -or $t -eq 'UserMulti')         { $select.Add("$rn/EMail"); $select.Add("$rn/Name"); $expand.Add($rn) }
            elseif ($t -eq 'Lookup' -or $t -eq 'LookupMulti') { $select.Add("$rn/Id"); $expand.Add($rn) }
            else                                              { $select.Add($rn) }
        }

        $items    = Get-SPAllItems -SiteUrl $src -ListId $meta[$listName].Id -Select ($select -join ',') -Expand ($expand -join ',')
        $portable = New-Object System.Collections.Generic.List[object]
        foreach ($it in $items) {
            $portable.Add((ConvertTo-PortableItemRest -Item $it -Fields $fields -LookupFieldMap $lists[$listName]['LookupFields'] -LookupValueMaps $lookupValueMaps))
        }
        $lists[$listName]['Items'] = [object[]]$portable.ToArray()
        $totalItems += $items.Count
        Write-Host ("    {0,-36} {1,4} item(s)" -f $listName, $items.Count) -ForegroundColor Gray
    }
    Write-Host "  Total items captured: $totalItems" -ForegroundColor Gray

    $payload = [ordered]@{
        SchemaVersion     = $SnapshotSchemaVersion
        CapturedUtc       = ([datetime]::UtcNow).ToString('o')
        SourceSiteUrl     = $src
        SourcePlatform    = 'SharePointServer-REST'
        LookupMatchColumn = $LookupMatchColumn
        ListOrder         = [object[]]$order.ToArray()
        Lists             = $lists
    }

    if ($ExportPath) {
        try {
            $dir = Split-Path -Parent $ExportPath
            if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            ConvertTo-Json -InputObject $payload -Depth 20 | Set-Content -Path $ExportPath -Encoding UTF8
            Write-Host "`n  Snapshot written: $ExportPath  ($([math]::Round((Get-Item $ExportPath).Length / 1KB, 1)) KB)" -ForegroundColor Green
        } catch {
            Write-Warning "  Could not write snapshot to '$ExportPath': $_"
        }
    }
}

# A view column listed twice in the dataset would be shown twice; keep the first of each.
foreach ($ln in @($payload['ListOrder'])) {
    $s = $payload['Lists'][[string]$ln]
    if (-not $s -or -not $s['ViewFields']) { continue }
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $s['ViewFields'] = [object[]]@(@($s['ViewFields']) | Where-Object { $_ } | ForEach-Object { [string]$_ } | Where-Object { $seen.Add($_) })
}

# Normalise Check no in the dataset so items are created with the right values.
if (-not $SkipCheckNoFix) {
    $fixedInSnapshot = 0
    foreach ($ln in @($payload['ListOrder'])) {
        $s = $payload['Lists'][[string]$ln]
        if (-not $s) { continue }
        $cn = Get-SnapshotCheckNoName $s['FieldXml']
        if (-not $cn) { continue }
        foreach ($records in @($s['Items'])) {
            foreach ($r in @($records)) {
                if ($null -eq $r -or [string]$r['Name'] -ne $cn -or [string]$r['Kind'] -ne 'plain' -or $r['Value'] -isnot [string]) { continue }
                $n = ConvertTo-QMSCheckNumber $r['Value']
                if ($n -cne $r['Value']) { $r['Value'] = $n; $fixedInSnapshot++ }
            }
        }
    }
    Write-Host "  Check no : $fixedInSnapshot value(s) normalised before upload (e.g. 1-2-3 -> 01.02.03)" -ForegroundColor Gray
}

# Add the reset choice to N/A columns so new lists are created with a way back from N/A.
if (-not $SkipNAChoiceFix) {
    $naColumns = 0
    foreach ($ln in @($payload['ListOrder'])) {
        $s = $payload['Lists'][[string]$ln]
        if (-not $s) { continue }
        foreach ($f in @($s['FieldXml'])) {
            if (-not $f) { continue }
            $xml = Add-ResetChoiceToFieldXml ([string]$f['Xml'])
            if ($xml) { $f['Xml'] = $xml; $naColumns++ }
        }
    }
    Write-Host "  N/A      : '$ResetChoice' added to $naColumns N/A choice column(s) before upload" -ForegroundColor Gray
}

# Add the Reference Links column (and show it in the default view) on every list.
if (-not $SkipReferenceLinks) {
    $rlName  = Get-ReferenceLinksInternalName
    $rlLists = 0
    foreach ($ln in @($payload['ListOrder'])) {
        $s = $payload['Lists'][[string]$ln]
        if (-not $s) { continue }
        $has = $false
        foreach ($f in @($s['FieldXml'])) {
            if (-not $f) { continue }
            $disp = $null
            try { $disp = ([xml][string]$f['Xml']).DocumentElement.GetAttribute('DisplayName') } catch {}
            if (Test-ReferenceLinksField -InternalName ([string]$f['Name']) -DisplayName $disp) { $has = $true; $rlName = [string]$f['Name']; break }
        }
        if (-not $has) {
            $s['FieldXml'] = [object[]](@($s['FieldXml'] | Where-Object { $_ }) + [ordered]@{ Name = $rlName; Xml = (New-ReferenceLinksFieldXml) })
            $rlLists++
        }
        $vfs = @($s['ViewFields'] | Where-Object { $_ } | ForEach-Object { [string]$_ })
        if ($vfs.Count -and $rlName -notin $vfs) { $s['ViewFields'] = [object[]]($vfs + $rlName) }
        $rlName = Get-ReferenceLinksInternalName
    }
    Write-Host "  Links    : '$ReferenceLinksColumn' column added to $rlLists list(s) before upload" -ForegroundColor Gray
}

# Link columns are created as rich text; their values become clickable links.
if (-not $SkipLinkConversion) {
    $lcCols = 0; $lcVals = 0
    foreach ($ln in @($payload['ListOrder'])) {
        $s = $payload['Lists'][[string]$ln]
        if (-not $s) { continue }
        $convert = @{}
        foreach ($f in @($s['FieldXml'])) {
            if (-not $f) { continue }
            try { $el = ([xml][string]$f['Xml']).DocumentElement } catch { continue }
            $name = [string]$f['Name']
            if (-not (Test-QMSLinkColumn -InternalName $name -DisplayName $el.GetAttribute('DisplayName'))) { continue }
            switch ($el.GetAttribute('Type')) {
                'Note' {
                    $xml = Set-RichTextFieldXml ([string]$f['Xml'])
                    if ($xml) { $f['Xml'] = $xml; $lcCols++ }
                    $convert[$name] = 'Note'
                }
                'URL' {
                    $f['Xml'] = New-RichNoteFieldXml -Name $name -DisplayName $el.GetAttribute('DisplayName') -Description $el.GetAttribute('Description')
                    $convert[$name] = 'URL'
                    $lcCols++
                }
            }
        }
        if ($convert.Count -eq 0) { continue }
        foreach ($records in @($s['Items'])) {
            foreach ($r in @($records)) {
                if ($null -eq $r -or -not $convert.Contains([string]$r['Name'])) { continue }
                if ([string]$r['Kind'] -eq 'url') {
                    $r['Value'] = ConvertTo-UrlHtml ([string]$r['Value']) ([string]$r['Desc'])
                    $r['Kind']  = 'plain'
                    $lcVals++
                } elseif ([string]$r['Kind'] -eq 'plain' -and $r['Value'] -is [string] -and -not [string]::IsNullOrWhiteSpace($r['Value'])) {
                    $v = [string]$r['Value']
                    $n = if (Test-LooksLikeHtml $v) { Add-LinksToHtml $v } else { ConvertTo-LinkHtml $v }
                    if ($n -cne $v) { $r['Value'] = $n; $lcVals++ }
                }
            }
        }
    }
    Write-Host "  Links    : $lcCols link column(s) set to rich text, $lcVals value(s) made clickable before upload" -ForegroundColor Gray
}

# == Targets ===================================================================

$TargetSiteUrls = @(Get-QMSTargetSites)

if ($TargetSiteUrls.Count -eq 0) {
    Write-Host "`n[3/3] No target sites specified - nothing to deploy.`n" -ForegroundColor Cyan
    return
}

if ($DryRun) { Write-Host "`n*** DRY RUN - nothing will be written to any target ***" -ForegroundColor Magenta }
Write-Host "`n[3/3] Deploying to $($TargetSiteUrls.Count) target site(s)...`n" -ForegroundColor Cyan

$results = New-Object System.Collections.Generic.List[object]

foreach ($rawTarget in $TargetSiteUrls) {
    $targetUrl = Get-SiteRoot $rawTarget
    $result = [PSCustomObject]@{
        TargetSite  = $targetUrl
        Status      = 'Pending'
        ItemsCopied = [ordered]@{}
        Skipped     = New-Object System.Collections.Generic.List[string]
        Errors      = New-Object System.Collections.Generic.List[string]
        Unresolved  = 0
        Missing     = 0
    }

    try {
        Write-Host "  -> $targetUrl" -ForegroundColor Yellow
        try {
            $web = Invoke-SPRest -SiteUrl $targetUrl -Path '_api/web?$select=Title,ServerRelativeUrl'
        } catch {
            $m = [string]$_
            if ($m -match '^HTTP 401') { throw "Sign-in rejected ($m). Run as a Windows account with access to this site, or pass -Credential (Get-Credential)." }
            throw "Could not reach site: $m"
        }
        Write-Host "     Connected: $($web.Title)" -ForegroundColor Gray

        $index      = Get-SPListIndex -SiteUrl $targetUrl
        $listIds    = @{}
        $unresolved = 0
        $missing    = 0

        foreach ($listNameObj in @($payload['ListOrder'])) {
            $listName = [string]$listNameObj
            $s = $payload['Lists'][$listName]
            if (-not $s) { continue }
            $items = @($s['Items'])

            # -- Provision list -----------------------------------------------
            $listId  = $null
            $created = $false
            if ($index.Contains($listName)) {
                $listId = [string]$index[$listName].Id
                Write-Host "     List   -- : '$listName' already exists" -ForegroundColor Gray
            } elseif ($DryRun) {
                Write-Host "     List   DRY: would CREATE '$listName' (+$(@($s['FieldXml']).Count) field(s))" -ForegroundColor Magenta
            } else {
                try {
                    $new = Invoke-SPRest -SiteUrl $targetUrl -Path '_api/web/lists' -Method POST -Body ([ordered]@{
                        '__metadata' = @{ type = 'SP.List' }
                        BaseTemplate = 100
                        Title        = $listName
                        Description  = [string]$s['Description']
                    })
                    $listId  = [string]$new.Id
                    $created = $true
                    Write-Host "     List   OK : created '$listName'" -ForegroundColor Green
                } catch {
                    $result.Errors.Add("Create list '$listName': $_")
                    Write-Warning "     List   FAIL: '$listName': $_"
                    continue
                }
            }
            if ($listId) { $listIds[$listName] = $listId }
            $listPath = if ($listId) { "_api/web/lists(guid'$listId')" } else { $null }

            if (-not $DryRun -and $listId) {
                # -- Rename built-in Title if the source renamed it -----------
                $tdn = [string]$s['TitleDisplayName']
                if ($tdn -and $tdn -ne 'Title') {
                    try {
                        Invoke-SPRest -SiteUrl $targetUrl -Path "$listPath/fields/getbyinternalnameortitle('Title')" -Method POST `
                            -Body ([ordered]@{ '__metadata' = @{ type = 'SP.Field' }; Title = $tdn }) `
                            -ExtraHeaders @{ 'X-HTTP-Method' = 'MERGE'; 'IF-MATCH' = '*' } | Out-Null
                    } catch { Write-Warning "     Could not rename Title to '$tdn': $_" }
                }

                # -- Add fields (in captured order) --------------------------
                $existingNames = @((Get-SPFields -SiteUrl $targetUrl -ListId $listId) | ForEach-Object { [string]$_.InternalName })
                foreach ($f in @($s['FieldXml'])) {
                    if (-not $f -or ([string]$f['Name']) -in $existingNames) { continue }
                    $xml = [string]$f['Xml']
                    $ok  = $false
                    foreach ($attempt in 1..2) {
                        try {
                            Invoke-SPRest -SiteUrl $targetUrl -Path "$listPath/fields/createfieldasxml" -Method POST -Body @{
                                parameters = [ordered]@{
                                    '__metadata' = @{ type = 'SP.XmlSchemaFieldCreationInformation' }
                                    SchemaXml    = $xml
                                    Options      = $AddFieldInternalNameHint
                                }
                            } | Out-Null
                            $ok = $true
                            break
                        } catch {
                            # A site column with the same field ID may already exist on
                            # this farm; retry once with SharePoint assigning a new ID.
                            if ($attempt -eq 1) { $xml = Remove-FieldXmlId $xml; continue }
                            $result.Errors.Add("Field '$listName'.'$($f['Name'])': $_")
                            Write-Warning "     Field  FAIL: '$listName'.'$($f['Name'])': $_"
                        }
                    }
                }

                # -- Default view columns ------------------------------------
                $viewFields = @($s['ViewFields'])
                if ($viewFields.Count) {
                    try {
                        $present = @((Get-SPFields -SiteUrl $targetUrl -ListId $listId) | ForEach-Object { [string]$_.InternalName })
                        $keep    = @($viewFields | Where-Object { ([string]$_) -in $present })
                        $miss    = @($viewFields | Where-Object { ([string]$_) -notin $present })
                        if ($keep.Count) {
                            Invoke-SPRest -SiteUrl $targetUrl -Path "$listPath/DefaultView/ViewFields/removeallviewfields" -Method POST | Out-Null
                            foreach ($vfName in $keep) {
                                Invoke-SPRest -SiteUrl $targetUrl -Path ("$listPath/DefaultView/ViewFields/addviewfield('{0}')" -f ([string]$vfName).Replace("'", "''")) -Method POST | Out-Null
                            }
                        }
                        if ($miss.Count) { Write-Warning "     View: skipped missing column(s) on '$listName': $($miss -join ', ')" }
                    } catch { Write-Warning "     Could not set default view for '$listName': $_" }
                }
            }

            # -- Check no: normalise existing values + default view sort/paging --
            # Replaces the separate Update-QMS-CheckNo-AndViews-REST.ps1 run.
            if ($listId -and -not $SkipCheckNoFix) {
                try {
                    $fix = Invoke-QMSCheckNoFix -SiteUrl $targetUrl -ListId $listId -ListTitle $listName -Preview:$DryRun
                    if ($fix.Matched) {
                        $verb  = if ($DryRun) { 'would fix' } else { 'fixed' }
                        $vtext = if ($fix.ViewUpdated) { if ($DryRun) { 'view would be updated' } else { 'view updated' } } else { 'view already OK' }
                        if ($fix.DupViews) {
                            $dverb  = if ($DryRun) { 'would remove' } else { 'removed' }
                            $vtext += ", $dverb $($fix.DupRemoved) duplicate column(s) in $($fix.DupViews) view(s)"
                        }
                        $color = if ($fix.Failed) { 'Yellow' } else { 'Green' }
                        Write-Host "     CheckNo OK: '$listName' - $verb $($fix.Changed) value(s), $vtext" -ForegroundColor $color
                        if ($fix.Failed) { $result.Errors.Add("Check no '$listName': $($fix.Failed) item(s) could not be updated") }
                    }
                } catch {
                    $result.Errors.Add("Check no '$listName': $_")
                    Write-Warning "     CheckNo FAIL: '$listName': $_"
                }
            }

            # -- N/A choice: add the reset choice to existing N/A columns -------
            # New lists already got it from the snapshot; this covers lists created earlier.
            if ($listId -and -not $created -and -not $SkipNAChoiceFix) {
                try {
                    $na = Invoke-QMSNAChoiceFix -SiteUrl $targetUrl -ListId $listId -ListTitle $listName -Preview:$DryRun
                    if ($na) {
                        $verb = if ($DryRun) { 'would add' } else { 'added' }
                        Write-Host "     N/A    OK : '$listName' - $verb '$ResetChoice' to $na column(s)" -ForegroundColor Green
                    }
                } catch {
                    $result.Errors.Add("N/A choice '$listName': $_")
                    Write-Warning "     N/A    FAIL: '$listName': $_"
                }
            }

            # -- Reference Links: make sure existing lists have the column in view --
            # Already added from the snapshot above when writing; this reports it on a dry
            # run and catches a list whose column add failed.
            if ($listId -and -not $created -and -not $SkipReferenceLinks) {
                try {
                    $rl = Invoke-QMSReferenceLinksFix -SiteUrl $targetUrl -ListId $listId -ListTitle $listName -Preview:$DryRun
                    if ($rl) {
                        $verb = if ($DryRun) { 'would add' } else { 'added' }
                        $what = if ($rl -eq 'Added') { "column '$ReferenceLinksColumn'" } else { "'$ReferenceLinksColumn' to the default view" }
                        Write-Host "     Links  OK : '$listName' - $verb $what" -ForegroundColor Green
                    }
                } catch {
                    $result.Errors.Add("Reference Links '$listName': $_")
                    Write-Warning "     Links  FAIL: '$listName': $_"
                }
            }

            # -- Link columns: rich text with clickable links, existing data kept --
            if ($listId -and -not $created -and -not $SkipLinkConversion) {
                try {
                    $lc = Invoke-QMSLinkColumnsFix -SiteUrl $targetUrl -ListId $listId -ListTitle $listName -Preview:$DryRun
                    if ($lc.Columns -or $lc.Values -or $lc.Failed) {
                        $verb  = if ($DryRun) { 'would convert' } else { 'converted' }
                        $color = if ($lc.Failed) { 'Yellow' } else { 'Green' }
                        Write-Host "     Links  OK : '$listName' - $verb $($lc.Columns) link column(s), $($lc.Values) value(s)" -ForegroundColor $color
                        if ($lc.Failed) { $result.Errors.Add("Link columns '$listName': $($lc.Failed) value(s) could not be converted") }
                    }
                } catch {
                    $result.Errors.Add("Link columns '$listName': $_")
                    Write-Warning "     Links  FAIL: '$listName': $_"
                }
            }

            # -- Copy items ---------------------------------------------------
            if (-not $DryRun -and -not $AllowNonEmptyTarget -and $listId -and -not $created) {
                $fresh = Invoke-SPRest -SiteUrl $targetUrl -Path "$listPath`?`$select=ItemCount"
                if ([int]$fresh.ItemCount -gt 0) {
                    $msg = "'$listName' already has $($fresh.ItemCount) item(s) on target - items skipped (use -AllowNonEmptyTarget to append)"
                    $result.Skipped.Add($msg)
                    Write-Warning "     $msg"
                    continue
                }
            }

            # Target column types are authoritative; the snapshot is the fallback when a
            # dry run cannot read a list that does not exist yet.
            $fieldTypes = Get-SnapshotFieldTypes -FieldXml $s['FieldXml']
            $entityType = 'SP.Data.DryRunListItem'
            if ($listId) {
                $fieldTypes = @{}
                foreach ($tf in (Get-SPFields -SiteUrl $targetUrl -ListId $listId)) { $fieldTypes[[string]$tf.InternalName] = [string]$tf.TypeAsString }
                $entityType = [string](Invoke-SPRest -SiteUrl $targetUrl -Path "$listPath`?`$select=ListItemEntityTypeFullName").ListItemEntityTypeFullName
            }

            $targetLookupMaps = @{}
            $lookupFields = $s['LookupFields']
            if ($lookupFields) {
                foreach ($k in @($lookupFields.Keys)) {
                    $dep = [string]$lookupFields[$k]['ListName']
                    if ($dep -and -not $targetLookupMaps.Contains($dep)) {
                        $targetLookupMaps[$dep] = Get-SPLookupIdMap -SiteUrl $targetUrl -ListTitle $dep -MatchColumn $LookupMatchColumn
                    }
                }
            }

            $linkRemap = @{}
            if (-not $SkipLinkConversion) {
                foreach ($k in @($fieldTypes.Keys)) {
                    if ($fieldTypes[$k] -eq 'URL' -and $fieldTypes.Contains("$k$($script:RichSuffix)")) { $linkRemap[$k] = "$k$($script:RichSuffix)" }
                }
            }

            $copied = 0; $failed = 0; $shown = $false
            foreach ($records in $items) {
                if ($linkRemap.Count) {
                    $records = @(foreach ($rec in @($records)) {
                        if ($rec -and $linkRemap.Contains([string]$rec['Name'])) {
                            $copy = [ordered]@{}
                            foreach ($kk in @($rec.Keys)) { $copy[$kk] = $rec[$kk] }
                            $copy['Name'] = $linkRemap[[string]$rec['Name']]
                            $copy
                        } else { $rec }
                    })
                }
                try {
                    $ur   = [ref]$unresolved
                    $mf   = [ref]$missing
                    $body = New-SPItemBody -Records $records -EntityType $entityType -FieldTypes $fieldTypes `
                                -TargetLookupMaps $targetLookupMaps -SiteUrl $targetUrl -NoUserResolution:$DryRun `
                                -Unresolved $ur -MissingFields $mf
                    $unresolved = $ur.Value
                    $missing    = $mf.Value

                    if (-not $shown) {
                        Write-Verbose ("     Sample body for '{0}': {1}" -f $listName, (ConvertTo-Json -InputObject $body -Depth 10 -Compress))
                        $shown = $true
                    }
                    if ($body.Count -gt 1) {
                        if (-not $DryRun) { Invoke-SPRest -SiteUrl $targetUrl -Path "$listPath/items" -Method POST -Body $body | Out-Null }
                        $copied++
                    }
                } catch {
                    $failed++
                    $result.Errors.Add("'$listName': $_")
                    Write-Warning "     Item in '$listName' failed: $_"
                }
            }
            $result.ItemsCopied[$listName] = $copied
            $verb  = if ($DryRun) { 'would copy' } else { 'copied' }
            $color = if ($failed) { 'Yellow' } else { 'Green' }
            $tail  = if ($failed) { ", $failed FAILED" } else { '' }
            Write-Host "     Items  OK : '$listName' - $verb $copied item(s)$tail" -ForegroundColor $color
        }

        # -- Quick Launch: group the lists under one heading -----------------
        if ($NavigationHeading) {
            if ($DryRun) {
                Write-Host "     Nav    DRY: would group $(@($payload['ListOrder']).Count) list(s) under '$NavigationHeading'" -ForegroundColor Magenta
            } else {
                try {
                    $top     = @((Invoke-SPRest -SiteUrl $targetUrl -Path '_api/web/navigation/QuickLaunch?$select=Id,Title,Url').results)
                    $heading = $top | Where-Object { $_.Title -eq $NavigationHeading } | Select-Object -First 1

                    if (-not $heading) {
                        $nodeBody = [ordered]@{ '__metadata' = @{ type = 'SP.NavigationNode' }; Title = $NavigationHeading; Url = ''; IsExternal = $true }
                        try {
                            $heading = Invoke-SPRest -SiteUrl $targetUrl -Path '_api/web/navigation/QuickLaunch' -Method POST -Body $nodeBody
                        } catch {
                            # Some farms refuse a link-less node; point the heading at the
                            # site root instead, which is what the QMS source site does.
                            $nodeBody['Url'] = [string]$web.ServerRelativeUrl
                            $nodeBody['IsExternal'] = $false
                            $heading = Invoke-SPRest -SiteUrl $targetUrl -Path '_api/web/navigation/QuickLaunch' -Method POST -Body $nodeBody
                        }
                        Write-Host "     Nav    OK : created heading '$NavigationHeading'" -ForegroundColor Green
                    } else {
                        Write-Host "     Nav    -- : heading '$NavigationHeading' already exists" -ForegroundColor Gray
                    }

                    $hid         = [int]$heading.Id
                    $childTitles = @((Invoke-SPRest -SiteUrl $targetUrl -Path (('_api/web/navigation/GetNodeById({0})/Children' -f $hid) + '?$select=Id,Title')).results | ForEach-Object { [string]$_.Title })

                    $placed = 0
                    foreach ($listNameObj in @($payload['ListOrder'])) {
                        $listName = [string]$listNameObj
                        foreach ($flat in @($top | Where-Object { $_.Title -eq $listName })) {
                            try {
                                Invoke-SPRest -SiteUrl $targetUrl -Path ('_api/web/navigation/GetNodeById({0})' -f [int]$flat.Id) -Method POST `
                                    -ExtraHeaders @{ 'X-HTTP-Method' = 'DELETE'; 'IF-MATCH' = '*' } | Out-Null
                            } catch { Write-Warning "     Nav: could not remove flat node '$listName': $_" }
                        }
                        if ($listName -in $childTitles -or -not $listIds.Contains($listName)) { continue }
                        try {
                            $dv = Invoke-SPRest -SiteUrl $targetUrl -Path (("_api/web/lists(guid'{0}')/DefaultView" -f $listIds[$listName]) + '?$select=ServerRelativeUrl')
                            Invoke-SPRest -SiteUrl $targetUrl -Path ('_api/web/navigation/GetNodeById({0})/Children' -f $hid) -Method POST -Body ([ordered]@{
                                '__metadata' = @{ type = 'SP.NavigationNode' }
                                Title        = $listName
                                Url          = [string]$dv.ServerRelativeUrl
                            }) | Out-Null
                            $placed++
                        } catch {
                            $result.Errors.Add("Nav '$listName': $_")
                            Write-Warning "     Nav: could not add '$listName': $_"
                        }
                    }
                    Write-Host "     Nav    OK : $placed list(s) placed under '$NavigationHeading'" -ForegroundColor Green
                } catch {
                    $result.Errors.Add("Navigation: $_")
                    Write-Warning "     Nav    FAIL: $_"
                }
            }
        }

        # -- Left menu: remove the "Recent" heading (last step) -----------------
        if (-not $KeepRecentNav) {
            try {
                $rn = Remove-QMSRecentNav -SiteUrl $targetUrl -Preview:$DryRun
                if ($rn) {
                    $verb = if ($DryRun) { 'would remove' } else { 'removed' }
                    Write-Host "     Menu   OK : $verb the '$RecentHeading' heading from the left menu" -ForegroundColor Green
                }
            } catch {
                $result.Errors.Add("Menu '$RecentHeading': $_")
                Write-Warning "     Menu   FAIL: could not remove '$RecentHeading': $_"
            }
        }

        $result.Unresolved = $unresolved
        $result.Missing    = $missing
        $result.Status     = if ($result.Errors.Count) { 'PARTIAL' } else { 'OK' }
    } catch {
        $result.Status = 'FAILED'
        $result.Errors.Add("$_")
        Write-Warning "  FAILED: $targetUrl - $_"
    }

    $results.Add($result)
}

# -- Summary -------------------------------------------------------------------
Write-Host "`n================== SUMMARY ==================" -ForegroundColor Cyan
if ($DryRun) { Write-Host "  (DRY RUN - nothing was written)" -ForegroundColor Magenta }
foreach ($r in $results) {
    $color = switch ($r.Status) { 'OK' { 'Green' } 'PARTIAL' { 'Yellow' } default { 'Red' } }
    Write-Host "  $($r.TargetSite)  [$($r.Status)]" -ForegroundColor $color
    $total = 0
    foreach ($kv in $r.ItemsCopied.GetEnumerator()) {
        Write-Host ("    {0,-36} {1,4} item(s)" -f $kv.Key, $kv.Value) -ForegroundColor Gray
        $total += $kv.Value
    }
    Write-Host "    TOTAL: $total item(s)" -ForegroundColor Gray
    if ($r.Unresolved)    { Write-Host "    $($r.Unresolved) user/lookup reference(s) could not be resolved and were dropped" -ForegroundColor Yellow }
    if ($r.Missing)       { Write-Host "    $($r.Missing) value(s) dropped because the column does not exist on the target" -ForegroundColor Yellow }
    if ($r.Skipped.Count) { $r.Skipped | ForEach-Object { Write-Host "    SKIPPED: $_" -ForegroundColor Yellow } }
    if ($r.Errors.Count)  { $r.Errors  | ForEach-Object { Write-Host "    ERROR: $_" -ForegroundColor Red } }
}
Write-Host ""

Write-QMSFixLog

