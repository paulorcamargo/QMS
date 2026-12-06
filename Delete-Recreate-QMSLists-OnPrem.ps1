<#
.SYNOPSIS
    Deletes and recreates the QMS Appendix A-M SharePoint Server on-premises lists.

.DESCRIPTION
    This wrapper deletes the selected QMS lists from each target site, then invokes one
    of the existing self-contained portable deployment scripts to recreate the lists,
    columns, items, default views, and Quick Launch navigation.

    Destructive execution requires -ConfirmDelete. Use -DryRun first.
    Lists are deleted in reverse order to reduce lookup/dependency conflicts.

.EXAMPLE
    .\Delete-Recreate-QMSLists-OnPrem.ps1 `
        -TemplateScriptPath '.\1.1-QMS-Standard-OnPrem - Copy.txt' `
        -TargetSiteUrls 'https://sharepoint.contoso.local/sites/project' `
        -DryRun

.EXAMPLE
    .\Delete-Recreate-QMSLists-OnPrem.ps1 `
        -TemplateScriptPath '.\1.2-QMS-BA-OnPrem - Copy.txt' `
        -TargetSiteUrls 'https://sharepoint.contoso.local/sites/project' `
        -ConfirmDelete
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string] $TemplateScriptPath,

    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string[]] $TargetSiteUrls,

    [string[]] $ListNames = @(
        'A - Summary Sheet',
        'B - IP Prioritization',
        'C - Project Stage Initiation',
        'D - Consultant Procurement',
        'E - Feasibility Level Design',
        'F - Prelim (30%) Design',
        'G - Detailed (60%) Design',
        'H - Final (90%) Design',
        'I - Contractor Procurement',
        'J - NtP & Construction Initiation',
        'K - Course of Construction',
        'L - CCC & Close-out',
        'M - Warranty Checklist'
    ),

    [string] $NavigationHeading = 'QMS Appendix',
    [System.Management.Automation.PSCredential] $Credential,
    [string] $AccessToken,
    [switch] $DryRun,
    [switch] $ConfirmDelete
)

$ErrorActionPreference = 'Stop'

if ($PSVersionTable.PSVersion.Major -lt 5) {
    throw "Windows PowerShell 5.1 or PowerShell 7 is required."
}
if ($Credential -and $AccessToken) {
    throw 'Use -Credential or -AccessToken, not both.'
}
if (-not $DryRun -and -not $ConfirmDelete) {
    throw 'This operation permanently deletes lists and their contents. Re-run with -ConfirmDelete, or use -DryRun to preview.'
}

if ($PSVersionTable.PSEdition -ne 'Core') {
    [Net.ServicePointManager]::SecurityProtocol =
        [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    [Net.ServicePointManager]::Expect100Continue = $false
}

$script:DigestCache = @{}

function Get-SiteRoot {
    param([string] $Url)
    $u = $Url.Trim()
    $u = $u -replace '(?i)/(SitePages|Pages)/[^/]+\.aspx(\?.*)?$', ''
    $u = $u -replace '(?i)/default\.aspx(\?.*)?$', ''
    $u = $u -replace '(?i)/_layouts/.*$', ''
    return $u.TrimEnd('/')
}

function Get-SPErrorMessage {
    param($ErrorRecord)
    $status = $null
    try { $status = [int] $ErrorRecord.Exception.Response.StatusCode } catch {}
    $body = $null
    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        $body = $ErrorRecord.ErrorDetails.Message
    } else {
        try {
            $reader = New-Object System.IO.StreamReader($ErrorRecord.Exception.Response.GetResponseStream())
            $body = $reader.ReadToEnd()
        } catch {}
    }
    $message = $ErrorRecord.Exception.Message
    if ($body) {
        try {
            $json = $body | ConvertFrom-Json
            if ($json.error.message.value) { $message = [string] $json.error.message.value }
        } catch {
            $message = ($body -replace '\s+', ' ').Trim()
        }
    }
    if ($status) { return "HTTP $status - $message" }
    return $message
}

function Invoke-SPRest {
    param(
        [Parameter(Mandatory)] [string] $SiteUrl,
        [Parameter(Mandatory)] [string] $Path,
        [ValidateSet('GET','POST')] [string] $Method = 'GET',
        [hashtable] $ExtraHeaders,
        [switch] $NoDigest
    )

    $uri = if ($Path -match '^https?://') { $Path } else { "$($SiteUrl.TrimEnd('/'))/$($Path.TrimStart('/'))" }
    $headers = @{ Accept = 'application/json;odata=verbose' }
    if ($AccessToken) { $headers.Authorization = "Bearer $AccessToken" }
    if ($Method -eq 'POST' -and -not $NoDigest) {
        $headers.'X-RequestDigest' = Get-SPDigest -SiteUrl $SiteUrl
    }
    if ($ExtraHeaders) {
        foreach ($key in $ExtraHeaders.Keys) { $headers[$key] = $ExtraHeaders[$key] }
    }

    $parameters = @{
        Uri = $uri
        Method = $Method
        Headers = $headers
        UseBasicParsing = $true
        ErrorAction = 'Stop'
    }
    if (-not $AccessToken) {
        if ($Credential) { $parameters.Credential = $Credential }
        else { $parameters.UseDefaultCredentials = $true }
    }
    if ($Method -eq 'POST') {
        $parameters.Body = [Text.Encoding]::UTF8.GetBytes('')
        $parameters.ContentType = 'application/json;odata=verbose;charset=utf-8'
    }

    try { $response = Invoke-WebRequest @parameters }
    catch { throw (Get-SPErrorMessage $_) }

    if ([string]::IsNullOrWhiteSpace([string] $response.Content)) { return $null }
    $result = $response.Content | ConvertFrom-Json
    if ($result.PSObject.Properties['d']) { return $result.d }
    return $result
}

function Get-SPDigest {
    param([string] $SiteUrl)
    $key = $SiteUrl.TrimEnd('/').ToLowerInvariant()
    $cached = $script:DigestCache[$key]
    if ($cached -and $cached.Expires -gt (Get-Date)) { return $cached.Value }

    $result = Invoke-SPRest -SiteUrl $SiteUrl -Path '_api/contextinfo' -Method POST -NoDigest
    $info = $result.GetContextWebInformation
    $seconds = [int] $info.FormDigestTimeoutSeconds
    if ($seconds -le 0) { $seconds = 1800 }
    $script:DigestCache[$key] = @{
        Value = $info.FormDigestValue
        Expires = (Get-Date).AddSeconds([Math]::Max(60, $seconds - 120))
    }
    return $info.FormDigestValue
}

function Get-SPListIndex {
    param([string] $SiteUrl)
    $result = Invoke-SPRest -SiteUrl $SiteUrl -Path '_api/web/lists?$select=Id,Title,Hidden,BaseTemplate'
    $index = @{}
    foreach ($list in @($result.results)) {
        if ($list) { $index[[string] $list.Title] = $list }
    }
    return $index
}

function Remove-SPListById {
    param([string] $SiteUrl, [string] $ListId)
    Invoke-SPRest -SiteUrl $SiteUrl `
        -Path ("_api/web/lists(guid'{0}')" -f $ListId) `
        -Method POST `
        -ExtraHeaders @{ 'X-HTTP-Method' = 'DELETE'; 'IF-MATCH' = '*' } | Out-Null
}

# A .txt portable template cannot be invoked directly, so copy it unchanged to a temporary .ps1.
$templateSource = (Resolve-Path -LiteralPath $TemplateScriptPath).Path
$templateToRun = $templateSource
$tempTemplate = $null
if ([IO.Path]::GetExtension($templateSource) -ne '.ps1') {
    $tempTemplate = Join-Path ([IO.Path]::GetTempPath()) ("QMS-Deploy-{0}.ps1" -f [guid]::NewGuid())
    Copy-Item -LiteralPath $templateSource -Destination $tempTemplate -Force
    $templateToRun = $tempTemplate
}

try {
    $deleteOrder = @($ListNames)
    [array]::Reverse($deleteOrder)

    foreach ($rawTarget in $TargetSiteUrls) {
        $target = Get-SiteRoot $rawTarget
        Write-Host "`nTarget: $target" -ForegroundColor Cyan

        # Validate connectivity and permissions before reporting/deleting.
        $web = Invoke-SPRest -SiteUrl $target -Path '_api/web?$select=Title'
        Write-Host "Connected: $($web.Title)" -ForegroundColor Gray
        $index = Get-SPListIndex -SiteUrl $target

        foreach ($listName in $deleteOrder) {
            if (-not $index.ContainsKey($listName)) {
                Write-Host "  MISSING : '$listName'" -ForegroundColor DarkGray
                continue
            }
            $list = $index[$listName]
            if ($list.Hidden) {
                throw "Refusing to delete hidden list '$listName'."
            }
            if ([int] $list.BaseTemplate -ne 100) {
                throw "Refusing to delete '$listName' because BaseTemplate is $($list.BaseTemplate), not Generic List (100)."
            }

            if ($DryRun) {
                Write-Host "  DRY RUN : would DELETE '$listName'" -ForegroundColor Magenta
            } else {
                Remove-SPListById -SiteUrl $target -ListId ([string] $list.Id)
                Write-Host "  DELETED : '$listName'" -ForegroundColor Yellow
            }
        }
    }

    if ($DryRun) {
        Write-Host "`nDRY RUN complete. No lists were deleted and the deployment template was not run." -ForegroundColor Magenta
        return
    }

    Write-Host "`nRecreating lists from template: $templateSource" -ForegroundColor Cyan
    $deployParameters = @{
        TargetSiteUrls = $TargetSiteUrls
        ListNames = $ListNames
        NavigationHeading = $NavigationHeading
    }
    if ($Credential)  { $deployParameters.Credential = $Credential }
    if ($AccessToken) { $deployParameters.AccessToken = $AccessToken }

    & $templateToRun @deployParameters
    if (-not $?) { throw 'The deployment template reported a failure.' }

    Write-Host "`nDelete-and-recreate operation completed." -ForegroundColor Green
}
finally {
    if ($tempTemplate -and (Test-Path -LiteralPath $tempTemplate)) {
        Remove-Item -LiteralPath $tempTemplate -Force -ErrorAction SilentlyContinue
    }
}
