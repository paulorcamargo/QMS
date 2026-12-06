<#
.SYNOPSIS
  Adds an "Applicable" choice to QMS Summary Sheet choice fields across SharePoint sites.

.DESCRIPTION
  Reads on-premises SharePoint site URLs from a CSV file and connects through
  SharePoint REST. On each site, the script finds the QMS Summary Sheet list and
  adds "Applicable" to eligible Choice or MultiChoice fields that already contain
  an N/A choice.

  Existing list items and existing selections are not changed.

  By default, the script looks for these list titles:
    A - Summary Sheet
    A- Summary Sheet
    A - Summary
    QMS Summary Sheet

  By default, an eligible field must:
    - Be a Choice or MultiChoice field
    - Be writable
    - Already contain N/A, N.A., NA, or Not Applicable
    - Not already contain Applicable

  Use -ChoiceFieldTitle to restrict the update to one named field.
  Run with -WhatIf first.

.EXAMPLE
  .\Add-QMS-Applicable-Option-REST.ps1 -WhatIf

.EXAMPLE
  .\Add-QMS-Applicable-Option-REST.ps1 `
      -CsvPath 'C:\QMS\ProjectSites.csv' `
      -WhatIf

.EXAMPLE
  .\Add-QMS-Applicable-Option-REST.ps1 `
      -ChoiceFieldTitle 'Applicability' `
      -WhatIf

.EXAMPLE
  .\Add-QMS-Applicable-Option-REST.ps1 -Confirm:$false
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
  [string]$CsvPath = 'C:\QMS\ProjectSites.csv',
  [string]$LogDirectory = 'C:\QMS',
  [string[]]$SummaryListTitles = @(
    'A - Summary Sheet',
    'A- Summary Sheet',
    'A - Summary',
    'QMS Summary Sheet'
  ),
  [string]$ChoiceFieldTitle,
  [string]$NewChoice = 'Applicable',
  [System.Management.Automation.PSCredential]$Credential,
  [string]$AccessToken,
  [switch]$IncludeHiddenLists
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

if ($PSVersionTable.PSVersion.Major -lt 5) {
  throw 'Windows PowerShell 5.1 or PowerShell 7 is required.'
}
if ($Credential -and $AccessToken) {
  throw 'Use -Credential or -AccessToken, not both.'
}
if (-not (Test-Path -LiteralPath $CsvPath -PathType Leaf)) {
  throw "CSV not found: $CsvPath"
}
if (-not (Test-Path -LiteralPath $LogDirectory -PathType Container)) {
  New-Item -ItemType Directory -Path $LogDirectory -Force | Out-Null
}
if ([string]::IsNullOrWhiteSpace($NewChoice)) {
  throw 'NewChoice cannot be blank.'
}

if ($PSVersionTable.PSEdition -ne 'Core') {
  [Net.ServicePointManager]::SecurityProtocol =
    [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  [Net.ServicePointManager]::Expect100Continue = $false
}

$script:DigestCache = @{}

function Get-SiteUrlFromRow {
  param($Row)

  foreach ($name in @('SiteUrl','Url','ProjectSiteUrl','ProjectUrl','UPNUrl')) {
    $property = $Row.PSObject.Properties[$name]
    if ($property -and -not [string]::IsNullOrWhiteSpace([string]$property.Value)) {
      return ([string]$property.Value).Trim().TrimEnd('/')
    }
  }

  return $null
}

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
      $reader = New-Object IO.StreamReader($ErrorRecord.Exception.Response.GetResponseStream())
      $body = $reader.ReadToEnd()
      $reader.Dispose()
    }
    catch {}
  }

  if ($body) {
    try {
      $json = $body | ConvertFrom-Json
      if ($json.error -and $json.error.message) {
        if ($json.error.message.value) {
          $message = [string]$json.error.message.value
        }
        else {
          $message = [string]$json.error.message
        }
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
    [string]$SiteUrl,
    [string]$Path,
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
  if ($AccessToken) { $headers['Authorization'] = "Bearer $AccessToken" }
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
    ErrorAction = 'Stop'
  }

  if ($PSVersionTable.PSEdition -ne 'Core') {
    $parameters['UseBasicParsing'] = $true
  }
  if (-not $AccessToken) {
    if ($Credential) { $parameters['Credential'] = $Credential }
    else { $parameters['UseDefaultCredentials'] = $true }
  }

  if ($Method -eq 'POST') {
    $json = if ($null -eq $Body) {
      ''
    }
    elseif ($Body -is [string]) {
      [string]$Body
    }
    else {
      ConvertTo-Json -InputObject $Body -Depth 20 -Compress
    }

    $parameters['Body'] = [Text.Encoding]::UTF8.GetBytes($json)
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
  param([string]$SiteUrl)

  $key = $SiteUrl.TrimEnd('/').ToLowerInvariant()
  $cached = $script:DigestCache[$key]

  if ($cached -and $cached.Expires -gt (Get-Date)) {
    return $cached.Value
  }

  $response = Invoke-SPRest -SiteUrl $SiteUrl -Path '_api/contextinfo' -Method POST -NoDigest
  $info = $response.GetContextWebInformation
  $seconds = [int]$info.FormDigestTimeoutSeconds
  if ($seconds -le 0) { $seconds = 1800 }

  $script:DigestCache[$key] = @{
    Value = $info.FormDigestValue
    Expires = (Get-Date).AddSeconds([math]::Max(60, $seconds - 120))
  }

  return $info.FormDigestValue
}

function Get-SPPagedResults {
  param([string]$SiteUrl, [string]$Path)

  $all = New-Object Collections.Generic.List[object]
  $next = $Path

  while ($next) {
    $response = Invoke-SPRest -SiteUrl $SiteUrl -Path $next

    foreach ($result in @($response.results)) {
      if ($null -ne $result) { $all.Add($result) }
    }

    $next = $null
    if ($response.PSObject.Properties['__next'] -and $response.__next) {
      $next = [string]$response.__next
    }
  }

  return ,$all.ToArray()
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

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$changePath = Join-Path $LogDirectory "QMS-Applicable-Changes-$stamp.csv"
$errorPath = Join-Path $LogDirectory "QMS-Applicable-Errors-$stamp.csv"
$changes = New-Object Collections.Generic.List[object]
$errors = New-Object Collections.Generic.List[object]
$stats = [ordered]@{
  SitesRead = 0
  SitesSucceeded = 0
  SitesFailed = 0
  SummaryListsFound = 0
  FieldsInspected = 0
  FieldsMatched = 0
  FieldsChanged = 0
  FieldsAlreadyCorrect = 0
}

$rows = @(Import-Csv -LiteralPath $CsvPath)
if (@($rows).Count -eq 0) { throw 'CSV contains no rows.' }

$siteCandidates = @(
  foreach ($row in $rows) {
    $siteUrl = Get-SiteUrlFromRow -Row $row
    if ($siteUrl) {
      $siteUrl
    }
    else {
      $errors.Add([pscustomobject]@{
        Time = Get-Date
        SiteUrl = ''
        List = ''
        Field = ''
        Operation = 'Read CSV'
        Error = 'Missing URL. Supported columns: SiteUrl, Url, ProjectSiteUrl, ProjectUrl, UPNUrl.'
      })
    }
  }
)

$sites = @($siteCandidates | Sort-Object -Unique)
if (@($sites).Count -eq 0) { throw 'No valid site URLs were found in the CSV.' }

Write-Host "CSV: $CsvPath" -ForegroundColor Cyan
Write-Host "Sites: $(@($sites).Count) | New choice: $NewChoice" -ForegroundColor Cyan
if ($ChoiceFieldTitle) {
  Write-Host "Restricted field title: $ChoiceFieldTitle" -ForegroundColor Cyan
}
if ($WhatIfPreference) {
  Write-Host 'WHATIF MODE: no SharePoint field definitions will be changed.' -ForegroundColor Magenta
}

foreach ($siteUrl in $sites) {
  $stats.SitesRead++

  try {
    Write-Host "`nSite: $siteUrl" -ForegroundColor Yellow
    $web = Invoke-SPRest -SiteUrl $siteUrl -Path '_api/web?$select=Title'
    Write-Host "  Connected: $($web.Title)" -ForegroundColor Gray

    $listPath = '_api/web/lists?$select=Id,Title,Hidden&$top=500'
    $lists = @(Get-SPPagedResults -SiteUrl $siteUrl -Path $listPath)

    $summaryLists = @(
      $lists | Where-Object {
        ($IncludeHiddenLists -or -not [bool]$_.Hidden) -and
        ([string]$_.Title -in $SummaryListTitles)
      }
    )

    if (@($summaryLists).Count -eq 0) {
      throw "No QMS Summary list found. Expected one of: $($SummaryListTitles -join ', ')"
    }

    foreach ($list in $summaryLists) {
      $stats.SummaryListsFound++
      $listId = [string]$list.Id
      $listTitle = [string]$list.Title
      Write-Host "  Summary list: $listTitle" -ForegroundColor Gray

      $fieldPath = "_api/web/lists(guid'$listId')/fields?`$select=Id,InternalName,Title,TypeAsString,ReadOnlyField,Hidden,Choices&`$top=500"
      $fields = @(Get-SPPagedResults -SiteUrl $siteUrl -Path $fieldPath)

      foreach ($field in $fields) {
        $stats.FieldsInspected++

        if ([bool]$field.ReadOnlyField) { continue }
        if ([string]$field.TypeAsString -notin @('Choice','MultiChoice')) { continue }
        if ($ChoiceFieldTitle -and [string]$field.Title -ne $ChoiceFieldTitle) { continue }

        $choices = @(Get-FieldChoices -Field $field)
        $hasNotApplicable = @($choices | Where-Object { Test-IsNotApplicableChoice -Value $_ }).Count -gt 0
        if (-not $hasNotApplicable) { continue }

        $stats.FieldsMatched++
        $alreadyHasChoice = @($choices | Where-Object { $_.Trim() -ieq $NewChoice.Trim() }).Count -gt 0

        if ($alreadyHasChoice) {
          $stats.FieldsAlreadyCorrect++
          Write-Host "    Already correct: $($field.Title)" -ForegroundColor DarkGray
          continue
        }

        $updatedChoices = @($choices + $NewChoice)
        $target = "$siteUrl | $listTitle | field $($field.Title) | add '$NewChoice'"

        if ($PSCmdlet.ShouldProcess($target, 'Update SharePoint choice field')) {
          $body = [ordered]@{
            '__metadata' = @{ type = 'SP.FieldChoice' }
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
          SiteUrl = $siteUrl
          List = $listTitle
          FieldTitle = [string]$field.Title
          InternalName = [string]$field.InternalName
          OldChoices = ($choices -join ' | ')
          NewChoices = ($updatedChoices -join ' | ')
          WhatIf = [bool]$WhatIfPreference
        })

        Write-Host "    Proposed change: $($field.Title) -> add '$NewChoice'" -ForegroundColor Green
      }
    }

    $stats.SitesSucceeded++
  }
  catch {
    $stats.SitesFailed++
    $errors.Add([pscustomobject]@{
      Time = Get-Date
      SiteUrl = $siteUrl
      List = ''
      Field = ''
      Operation = 'Process site'
      Error = [string]$_
    })
    Write-Warning "Failed: $siteUrl : $_"
  }
}

if ($changes.Count -gt 0) {
  $changes | Export-Csv -LiteralPath $changePath -NoTypeInformation -Encoding UTF8
}
else {
  'Time,SiteUrl,List,FieldTitle,InternalName,OldChoices,NewChoices,WhatIf' |
    Set-Content -LiteralPath $changePath -Encoding UTF8
}

if ($errors.Count -gt 0) {
  $errors | Export-Csv -LiteralPath $errorPath -NoTypeInformation -Encoding UTF8
}
else {
  'Time,SiteUrl,List,Field,Operation,Error' |
    Set-Content -LiteralPath $errorPath -Encoding UTF8
}

Write-Host "`n================ QMS APPLICABLE OPTION SUMMARY ================" -ForegroundColor Cyan
foreach ($entry in $stats.GetEnumerator()) {
  Write-Host ('{0,-22}: {1}' -f $entry.Key, $entry.Value)
}
Write-Host "Change log: $changePath" -ForegroundColor Green
Write-Host "Error log : $errorPath" -ForegroundColor Green
if ($WhatIfPreference) {
  Write-Host 'No SharePoint changes were saved because -WhatIf was used.' -ForegroundColor Magenta
  Write-Host 'FieldsChanged represents proposed changes.' -ForegroundColor Magenta
}
