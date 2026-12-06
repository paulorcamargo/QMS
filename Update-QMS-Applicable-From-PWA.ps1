<#
.SYNOPSIS
  Adds the "Applicable" option to eligible QMS Summary Sheet choice fields
  across project sites discovered beneath the PWA root site.

.DESCRIPTION
  Uses the current Windows credentials to query the SharePoint child webs under:
      https://epmp2m.coc.ca/PWA/

  For each child web, the script looks for a known QMS Summary list. In each
  detected Summary list, it finds writable Choice or MultiChoice fields that:
    - already contain an N/A-type choice; and
    - do not already contain "Applicable".

  The script adds "Applicable" to the field definition without changing any
  existing list item values.

  Run with -WhatIf first. The script writes change and error CSV logs.

.EXAMPLE
  .\Update-QMS-Applicable-From-PWA.ps1 -WhatIf

.EXAMPLE
  .\Update-QMS-Applicable-From-PWA.ps1 -ChoiceFieldTitle 'Applicability' -WhatIf

.EXAMPLE
  .\Update-QMS-Applicable-From-PWA.ps1 -Confirm:$false
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
  [string]$PwaUrl = 'https://epmp2m.coc.ca/PWA/',
  [string]$LogDirectory = 'C:\QMS',
  [string[]]$SummaryListTitles = @(
    'A - Summary Sheet',
    'A- Summary Sheet',
    'A - Summary',
    'QMS Summary Sheet'
  ),
  [string]$ChoiceFieldTitle,
  [string]$NewChoice = 'Applicable',
  [switch]$IncludeHiddenLists,
  [switch]$IncludePwaRoot
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

if ($PSVersionTable.PSVersion.Major -lt 5) {
  throw 'Windows PowerShell 5.1 or PowerShell 7 is required.'
}
if ([string]::IsNullOrWhiteSpace($NewChoice)) {
  throw 'NewChoice cannot be blank.'
}
if (-not (Test-Path -LiteralPath $LogDirectory -PathType Container)) {
  New-Item -ItemType Directory -Path $LogDirectory -Force | Out-Null
}
if ($PSVersionTable.PSEdition -ne 'Core') {
  [Net.ServicePointManager]::SecurityProtocol =
    [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  [Net.ServicePointManager]::Expect100Continue = $false
}

$PwaUrl = $PwaUrl.TrimEnd('/') + '/'
$script:DigestCache = @{}

function Get-SPErrorMessage {
  param($ErrorRecord)

  $status = $null
  $body = $null
  $message = $null

  try { $status = [int]$ErrorRecord.Exception.Response.StatusCode } catch {}

  if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
    $body = [string]$ErrorRecord.ErrorDetails.Message
  }
  else {
    try {
      $stream = $ErrorRecord.Exception.Response.GetResponseStream()
      if ($stream) {
        $reader = New-Object IO.StreamReader($stream)
        $body = $reader.ReadToEnd()
        $reader.Dispose()
      }
    }
    catch {}
  }

  if ($body) {
    try {
      $json = $body | ConvertFrom-Json
      if ($json.error -and $json.error.message) {
        if ($json.error.message.value) { $message = [string]$json.error.message.value }
        else { $message = [string]$json.error.message }
      }
    }
    catch {}

    if (-not $message) { $message = ($body -replace '\s+', ' ').Trim() }
    if ($message.Length -gt 500) { $message = $message.Substring(0,500) + '...' }
  }

  if (-not $message) { $message = [string]$ErrorRecord.Exception.Message }
  if ($status) { return "HTTP $status - $message" }
  return $message
}

function ConvertFrom-SPJson {
  param([string]$Text)

  try {
    return ($Text | ConvertFrom-Json)
  }
  catch {
    if ($_.Exception.Message -match 'duplicat|different casing') {
      return (($Text -creplace '"ID":', '"ID_dup":') | ConvertFrom-Json)
    }
    throw
  }
}

function Invoke-SPRest {
  param(
    [Parameter(Mandatory)][string]$SiteUrl,
    [Parameter(Mandatory)][string]$Path,
    [ValidateSet('GET','POST')][string]$Method = 'GET',
    $Body,
    [hashtable]$ExtraHeaders,
    [switch]$NoDigest
  )

  $uri = if ($Path -match '^https?://') {
    $Path
  }
  else {
    "$($SiteUrl.TrimEnd('/'))/$($Path.TrimStart('/'))"
  }

  $headers = @{ Accept = 'application/json;odata=verbose' }
  if ($Method -eq 'POST' -and -not $NoDigest) {
    $headers['X-RequestDigest'] = Get-SPDigest -SiteUrl $SiteUrl
  }
  if ($ExtraHeaders) {
    foreach ($key in $ExtraHeaders.Keys) { $headers[$key] = $ExtraHeaders[$key] }
  }

  $parameters = @{
    Uri = $uri
    Method = $Method
    Headers = $headers
    UseDefaultCredentials = $true
    ErrorAction = 'Stop'
  }

  if ($PSVersionTable.PSEdition -ne 'Core') {
    $parameters['UseBasicParsing'] = $true
  }

  if ($Method -eq 'POST') {
    $jsonBody = if ($null -eq $Body) {
      ''
    }
    elseif ($Body -is [string]) {
      [string]$Body
    }
    else {
      ConvertTo-Json -InputObject $Body -Depth 20 -Compress
    }

    $parameters['Body'] = [Text.Encoding]::UTF8.GetBytes($jsonBody)
    $parameters['ContentType'] = 'application/json;odata=verbose;charset=utf-8'
  }

  try {
    $response = Invoke-WebRequest @parameters
  }
  catch {
    throw (Get-SPErrorMessage -ErrorRecord $_)
  }

  $content = $response.Content
  if ($content -is [byte[]]) {
    $content = [Text.Encoding]::UTF8.GetString($content)
  }
  if ([string]::IsNullOrWhiteSpace([string]$content)) {
    return $null
  }

  $object = ConvertFrom-SPJson -Text ([string]$content)
  if ($object.PSObject.Properties['d']) { return $object.d }
  return $object
}

function Get-SPDigest {
  param([Parameter(Mandatory)][string]$SiteUrl)

  $key = $SiteUrl.TrimEnd('/').ToLowerInvariant()
  $cached = $script:DigestCache[$key]

  if ($cached -and $cached.Expires -gt (Get-Date)) {
    return $cached.Value
  }

  $response = Invoke-SPRest -SiteUrl $SiteUrl -Path '_api/contextinfo' -Method POST -NoDigest
  $information = $response.GetContextWebInformation
  $seconds = [int]$information.FormDigestTimeoutSeconds
  if ($seconds -le 0) { $seconds = 1800 }

  $script:DigestCache[$key] = @{
    Value = $information.FormDigestValue
    Expires = (Get-Date).AddSeconds([math]::Max(60, $seconds - 120))
  }

  return $information.FormDigestValue
}

function Get-SPPagedResults {
  param(
    [Parameter(Mandatory)][string]$SiteUrl,
    [Parameter(Mandatory)][string]$Path
  )

  $allResults = New-Object Collections.Generic.List[object]
  $nextPath = $Path

  while ($nextPath) {
    $response = Invoke-SPRest -SiteUrl $SiteUrl -Path $nextPath

    if ($response.PSObject.Properties['results']) {
      foreach ($result in @($response.results)) {
        if ($null -ne $result) { $allResults.Add($result) }
      }
    }
    elseif ($null -ne $response) {
      $allResults.Add($response)
    }

    $nextPath = $null
    if ($response.PSObject.Properties['__next'] -and $response.__next) {
      $nextPath = [string]$response.__next
    }
  }

  return ,$allResults.ToArray()
}

function Test-IsNotApplicableChoice {
  param([string]$Value)

  if ([string]::IsNullOrWhiteSpace($Value)) { return $false }
  $normalized = ($Value.Trim().ToLowerInvariant() -replace '[^a-z0-9]', '')
  return $normalized -in @('na','notapplicable')
}

function Get-FieldChoices {
  param($Field)

  if ($null -eq $Field.Choices) { return @() }
  if ($Field.Choices.PSObject.Properties['results']) {
    return @($Field.Choices.results | ForEach-Object { [string]$_ })
  }
  return @($Field.Choices | ForEach-Object { [string]$_ })
}

function Get-UpnFromSiteUrl {
  param([string]$SiteUrl)

  try {
    $uri = [uri]$SiteUrl
    $segments = @($uri.AbsolutePath.Trim('/') -split '/' | Where-Object { $_ })
    if (@($segments).Count -gt 0) {
      return [uri]::UnescapeDataString([string]$segments[-1])
    }
  }
  catch {}

  return $null
}

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$changePath = Join-Path $LogDirectory "QMS-Applicable-PWA-Changes-$stamp.csv"
$errorPath = Join-Path $LogDirectory "QMS-Applicable-PWA-Errors-$stamp.csv"
$inventoryPath = Join-Path $LogDirectory "QMS-Applicable-PWA-Inventory-$stamp.csv"

$changes = New-Object Collections.Generic.List[object]
$errors = New-Object Collections.Generic.List[object]
$inventory = New-Object Collections.Generic.List[object]

$stats = [ordered]@{
  ChildSitesDiscovered = 0
  SitesInspected = 0
  SitesFailed = 0
  QmsSitesFound = 0
  SummaryListsFound = 0
  ChoiceFieldsInspected = 0
  FieldsWithNA = 0
  FieldsChanged = 0
  FieldsAlreadyCorrect = 0
}

Write-Host "PWA: $PwaUrl" -ForegroundColor Cyan
Write-Host 'Authentication: current Windows credentials' -ForegroundColor Cyan
Write-Host "New choice: $NewChoice" -ForegroundColor Cyan
if ($WhatIfPreference) {
  Write-Host 'WHATIF MODE: no SharePoint field definitions will be changed.' -ForegroundColor Magenta
}

$webPath = '_api/web/webs?$select=Id,Title,Url,ServerRelativeUrl&$top=5000'
$childSites = @(Get-SPPagedResults -SiteUrl $PwaUrl -Path $webPath)
$stats.ChildSitesDiscovered = @($childSites).Count

$sitesToInspect = @($childSites)
if ($IncludePwaRoot) {
  $rootWeb = Invoke-SPRest -SiteUrl $PwaUrl -Path '_api/web?$select=Id,Title,Url,ServerRelativeUrl'
  $sitesToInspect = @($rootWeb) + $sitesToInspect
}

Write-Host "Child sites discovered: $(@($childSites).Count)" -ForegroundColor Cyan

foreach ($site in $sitesToInspect) {
  $siteUrl = ([string]$site.Url).Trim().TrimEnd('/')
  $siteTitle = [string]$site.Title
  $upn = Get-UpnFromSiteUrl -SiteUrl $siteUrl
  $stats.SitesInspected++

  Write-Host "`nChecking: $upn | $siteTitle" -ForegroundColor Gray

  try {
    $listPath = '_api/web/lists?$select=Id,Title,Hidden&$top=500'
    $lists = @(Get-SPPagedResults -SiteUrl $siteUrl -Path $listPath)

    $summaryLists = @(
      $lists | Where-Object {
        ($IncludeHiddenLists -or -not [bool]$_.Hidden) -and
        ([string]$_.Title -in $SummaryListTitles)
      }
    )

    if (@($summaryLists).Count -eq 0) {
      $inventory.Add([pscustomobject]@{
        UPN = $upn
        SiteTitle = $siteTitle
        SiteUrl = $siteUrl
        QMSDetected = $false
        SummaryList = ''
        FieldsWithNA = 0
        FieldsMissingApplicable = 0
        FieldsAlreadyCorrect = 0
        WhatIf = [bool]$WhatIfPreference
      })
      continue
    }

    $stats.QmsSitesFound++
    $siteNaFields = 0
    $siteMissingFields = 0
    $siteCorrectFields = 0

    foreach ($list in $summaryLists) {
      $stats.SummaryListsFound++
      $listId = [string]$list.Id
      $listTitle = [string]$list.Title
      Write-Host "  QMS Summary list: $listTitle" -ForegroundColor Yellow

      $fieldPath = "_api/web/lists(guid'$listId')/fields?`$select=Id,InternalName,Title,TypeAsString,ReadOnlyField,Hidden,Choices&`$top=500"
      $fields = @(Get-SPPagedResults -SiteUrl $siteUrl -Path $fieldPath)

      foreach ($field in $fields) {
        if ([bool]$field.ReadOnlyField) { continue }
        if ([string]$field.TypeAsString -notin @('Choice','MultiChoice')) { continue }
        if ($ChoiceFieldTitle -and [string]$field.Title -ne $ChoiceFieldTitle) { continue }

        $stats.ChoiceFieldsInspected++
        $choices = @(Get-FieldChoices -Field $field)
        $hasNA = @($choices | Where-Object { Test-IsNotApplicableChoice -Value $_ }).Count -gt 0
        if (-not $hasNA) { continue }

        $stats.FieldsWithNA++
        $siteNaFields++

        $alreadyApplicable = @(
          $choices | Where-Object { $_.Trim() -ieq $NewChoice.Trim() }
        ).Count -gt 0

        if ($alreadyApplicable) {
          $stats.FieldsAlreadyCorrect++
          $siteCorrectFields++
          Write-Host "    Already correct: $($field.Title)" -ForegroundColor DarkGray
          continue
        }

        $siteMissingFields++
        $updatedChoices = @($choices + $NewChoice)
        $target = "$upn | $siteUrl | $listTitle | field $($field.Title) | add '$NewChoice'"

        if ($PSCmdlet.ShouldProcess($target, 'Update SharePoint choice field')) {
          $fieldType = if ([string]$field.TypeAsString -eq 'MultiChoice') {
            'SP.FieldMultiChoice'
          }
          else {
            'SP.FieldChoice'
          }

          $body = [ordered]@{
            '__metadata' = @{ type = $fieldType }
            Choices = [ordered]@{
              '__metadata' = @{ type = 'Collection(Edm.String)' }
              results = $updatedChoices
            }
          }

          $fieldId = [string]$field.Id
          $updatePath = "_api/web/lists(guid'$listId')/fields(guid'$fieldId')"

          Invoke-SPRest -SiteUrl $siteUrl -Path $updatePath -Method POST -Body $body -ExtraHeaders @{
            'X-HTTP-Method' = 'MERGE'
            'IF-MATCH' = '*'
          } | Out-Null
        }

        $stats.FieldsChanged++
        $changes.Add([pscustomobject]@{
          Time = Get-Date
          UPN = $upn
          SiteTitle = $siteTitle
          SiteUrl = $siteUrl
          List = $listTitle
          FieldTitle = [string]$field.Title
          InternalName = [string]$field.InternalName
          FieldType = [string]$field.TypeAsString
          OldChoices = ($choices -join ' | ')
          NewChoices = ($updatedChoices -join ' | ')
          WhatIf = [bool]$WhatIfPreference
        })

        Write-Host "    Proposed change: $($field.Title) -> add '$NewChoice'" -ForegroundColor Green
      }
    }

    $inventory.Add([pscustomobject]@{
      UPN = $upn
      SiteTitle = $siteTitle
      SiteUrl = $siteUrl
      QMSDetected = $true
      SummaryList = (@($summaryLists.Title) -join ' | ')
      FieldsWithNA = $siteNaFields
      FieldsMissingApplicable = $siteMissingFields
      FieldsAlreadyCorrect = $siteCorrectFields
      WhatIf = [bool]$WhatIfPreference
    })
  }
  catch {
    $stats.SitesFailed++
    $errors.Add([pscustomobject]@{
      Time = Get-Date
      UPN = $upn
      SiteTitle = $siteTitle
      SiteUrl = $siteUrl
      Operation = 'Inspect or update site'
      Error = [string]$_
    })
    Write-Warning "Failed: $siteUrl : $_"
  }
}

if ($changes.Count -gt 0) {
  $changes | Export-Csv -LiteralPath $changePath -NoTypeInformation -Encoding UTF8
}
else {
  'Time,UPN,SiteTitle,SiteUrl,List,FieldTitle,InternalName,FieldType,OldChoices,NewChoices,WhatIf' |
    Set-Content -LiteralPath $changePath -Encoding UTF8
}

if ($errors.Count -gt 0) {
  $errors | Export-Csv -LiteralPath $errorPath -NoTypeInformation -Encoding UTF8
}
else {
  'Time,UPN,SiteTitle,SiteUrl,Operation,Error' |
    Set-Content -LiteralPath $errorPath -Encoding UTF8
}

if ($inventory.Count -gt 0) {
  $inventory |
    Sort-Object QMSDetected, UPN -Descending |
    Export-Csv -LiteralPath $inventoryPath -NoTypeInformation -Encoding UTF8
}
else {
  'UPN,SiteTitle,SiteUrl,QMSDetected,SummaryList,FieldsWithNA,FieldsMissingApplicable,FieldsAlreadyCorrect,WhatIf' |
    Set-Content -LiteralPath $inventoryPath -Encoding UTF8
}

Write-Host "`n================ QMS APPLICABLE REMEDIATION SUMMARY ================" -ForegroundColor Cyan
foreach ($entry in $stats.GetEnumerator()) {
  Write-Host ('{0,-26}: {1}' -f $entry.Key, $entry.Value)
}
Write-Host "Inventory : $inventoryPath" -ForegroundColor Green
Write-Host "Change log: $changePath" -ForegroundColor Green
Write-Host "Error log : $errorPath" -ForegroundColor Green
if ($WhatIfPreference) {
  Write-Host 'No SharePoint changes were saved because -WhatIf was used.' -ForegroundColor Magenta
  Write-Host 'FieldsChanged represents proposed changes.' -ForegroundColor Magenta
}
