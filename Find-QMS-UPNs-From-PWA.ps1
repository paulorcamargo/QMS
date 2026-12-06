<#
.SYNOPSIS
  Discovers PWA project sites and identifies UPNs containing QMS Summary lists.

.DESCRIPTION
  Uses the current Windows credentials to query an on-premises Project Web App
  instance. It first tries the ProjectData OData endpoint and then falls back to
  Project Server REST if needed.

  For every discovered project site, the script checks whether one of the known
  QMS Summary list titles exists. It also inspects choice fields on the Summary
  list and reports whether N/A and Applicable choices are present.

  The script is read-only. It does not change PWA, Project Server, SharePoint
  lists, fields, views, or list items.

.EXAMPLE
  .\Find-QMS-UPNs-From-PWA.ps1

.EXAMPLE
  .\Find-QMS-UPNs-From-PWA.ps1 -IncludeSitesWithoutQMS

.EXAMPLE
  .\Find-QMS-UPNs-From-PWA.ps1 -OutputDirectory 'C:\QMS'
#>

[CmdletBinding()]
param(
  [string]$PwaUrl = 'https://epmp2m.coc.ca/PWA/',
  [string]$OutputDirectory = 'C:\QMS',
  [string[]]$SummaryListTitles = @(
    'A - Summary Sheet',
    'A- Summary Sheet',
    'A - Summary',
    'QMS Summary Sheet'
  ),
  [switch]$IncludeSitesWithoutQMS,
  [switch]$IncludeHiddenLists
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

if ($PSVersionTable.PSVersion.Major -lt 5) {
  throw 'Windows PowerShell 5.1 or PowerShell 7 is required.'
}

if ($PSVersionTable.PSEdition -ne 'Core') {
  [Net.ServicePointManager]::SecurityProtocol =
    [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  [Net.ServicePointManager]::Expect100Continue = $false
}

if (-not (Test-Path -LiteralPath $OutputDirectory -PathType Container)) {
  New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
}

$PwaUrl = $PwaUrl.TrimEnd('/') + '/'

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

function Invoke-WindowsRest {
  param(
    [Parameter(Mandatory)][string]$Uri,
    [string]$Accept = 'application/json;odata=verbose'
  )

  $parameters = @{
    Uri = $Uri
    Method = 'GET'
    Headers = @{ Accept = $Accept }
    UseDefaultCredentials = $true
    ErrorAction = 'Stop'
  }

  if ($PSVersionTable.PSEdition -ne 'Core') {
    $parameters['UseBasicParsing'] = $true
  }

  try {
    return Invoke-WebRequest @parameters
  }
  catch {
    throw (Get-SPErrorMessage -ErrorRecord $_)
  }
}

function ConvertFrom-RestJson {
  param([Parameter(Mandatory)][string]$Content)

  try {
    return ($Content | ConvertFrom-Json)
  }
  catch {
    if ($_.Exception.Message -match 'duplicat|different casing') {
      return (($Content -creplace '"ID":', '"ID_dup":') | ConvertFrom-Json)
    }
    throw
  }
}

function Get-VerboseResults {
  param($Object)

  if ($null -eq $Object) { return @() }
  if ($Object.PSObject.Properties['d']) {
    if ($Object.d.PSObject.Properties['results']) { return @($Object.d.results) }
    return @($Object.d)
  }
  if ($Object.PSObject.Properties['value']) { return @($Object.value) }
  return @($Object)
}

function Get-AllRestPages {
  param(
    [Parameter(Mandatory)][string]$InitialUri,
    [string]$Accept = 'application/json;odata=verbose'
  )

  $all = New-Object Collections.Generic.List[object]
  $nextUri = $InitialUri

  while ($nextUri) {
    $response = Invoke-WindowsRest -Uri $nextUri -Accept $Accept
    $content = [string]$response.Content
    $json = ConvertFrom-RestJson -Content $content

    foreach ($item in @(Get-VerboseResults -Object $json)) {
      if ($null -ne $item) { $all.Add($item) }
    }

    $nextUri = $null

    if ($json.PSObject.Properties['d'] -and $json.d.PSObject.Properties['__next'] -and $json.d.__next) {
      $nextUri = [string]$json.d.__next
    }
    elseif ($json.PSObject.Properties['odata.nextLink'] -and $json.'odata.nextLink') {
      $nextUri = [string]$json.'odata.nextLink'
    }
    elseif ($json.PSObject.Properties['@odata.nextLink'] -and $json.'@odata.nextLink') {
      $nextUri = [string]$json.'@odata.nextLink'
    }
  }

  return ,$all.ToArray()
}

function Get-FirstPropertyValue {
  param(
    [Parameter(Mandatory)]$Object,
    [Parameter(Mandatory)][string[]]$Names
  )

  foreach ($name in $Names) {
    $property = $Object.PSObject.Properties[$name]
    if ($property -and $null -ne $property.Value -and -not [string]::IsNullOrWhiteSpace([string]$property.Value)) {
      return [string]$property.Value
    }
  }

  return $null
}

function Get-PwaProjectsFromProjectData {
  param([Parameter(Mandatory)][string]$BaseUrl)

  $select = 'ProjectId,ProjectName,ProjectWorkspaceInternalUrl,ProjectWorkspaceUrl'
  $uri = $BaseUrl + "_api/ProjectData/Projects?`$select=$select"
  $items = @(Get-AllRestPages -InitialUri $uri)
  $projects = New-Object Collections.Generic.List[object]

  foreach ($item in $items) {
    $siteUrl = Get-FirstPropertyValue -Object $item -Names @(
      'ProjectWorkspaceInternalUrl',
      'ProjectWorkspaceUrl'
    )

    $projects.Add([pscustomobject]@{
      ProjectId = Get-FirstPropertyValue -Object $item -Names @('ProjectId','Id')
      ProjectName = Get-FirstPropertyValue -Object $item -Names @('ProjectName','Name')
      SiteUrl = $siteUrl
      DiscoveryMethod = 'ProjectData OData'
    })
  }

  return ,$projects.ToArray()
}

function Get-PwaProjectsFromProjectServerRest {
  param([Parameter(Mandatory)][string]$BaseUrl)

  $uri = $BaseUrl + '_api/ProjectServer/Projects?$select=Id,Name,ProjectSiteUrl'
  $items = @(Get-AllRestPages -InitialUri $uri)
  $projects = New-Object Collections.Generic.List[object]

  foreach ($item in $items) {
    $projects.Add([pscustomobject]@{
      ProjectId = Get-FirstPropertyValue -Object $item -Names @('Id','ProjectId')
      ProjectName = Get-FirstPropertyValue -Object $item -Names @('Name','ProjectName')
      SiteUrl = Get-FirstPropertyValue -Object $item -Names @(
        'ProjectSiteUrl',
        'ProjectWorkspaceInternalUrl',
        'ProjectWorkspaceUrl'
      )
      DiscoveryMethod = 'Project Server REST'
    })
  }

  return ,$projects.ToArray()
}

function Get-UpnFromProjectSite {
  param(
    [string]$SiteUrl,
    [string]$ProjectName
  )

  if (-not [string]::IsNullOrWhiteSpace($SiteUrl)) {
    try {
      $uri = [uri]$SiteUrl
      $segments = @($uri.AbsolutePath.Trim('/') -split '/' | Where-Object { $_ })
      if (@($segments).Count -gt 0) {
        $candidate = $segments[-1]
        if (-not [string]::IsNullOrWhiteSpace($candidate)) {
          return [uri]::UnescapeDataString($candidate)
        }
      }
    }
    catch {}
  }

  if ($ProjectName -match '(?i)\bUPN[\s_-]*([A-Za-z0-9.-]+)') {
    return 'UPN' + $Matches[1]
  }

  return $null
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

function Get-QmsSiteStatus {
  param(
    [Parameter(Mandatory)][string]$SiteUrl,
    [Parameter(Mandatory)][string[]]$KnownSummaryTitles,
    [switch]$ShowHidden
  )

  $baseUrl = $SiteUrl.TrimEnd('/') + '/'
  $webUri = $baseUrl + '_api/web?$select=Title,Url'
  $webResponse = Invoke-WindowsRest -Uri $webUri
  $webJson = ConvertFrom-RestJson -Content ([string]$webResponse.Content)
  $webObject = if ($webJson.PSObject.Properties['d']) { $webJson.d } else { $webJson }

  $listUri = $baseUrl + '_api/web/lists?$select=Id,Title,Hidden&$top=500'
  $lists = @(Get-AllRestPages -InitialUri $listUri)

  $summaryLists = @(
    $lists | Where-Object {
      ($ShowHidden -or -not [bool]$_.Hidden) -and
      ([string]$_.Title -in $KnownSummaryTitles)
    }
  )

  if (@($summaryLists).Count -eq 0) {
    return [pscustomobject]@{
      WebTitle = [string]$webObject.Title
      QMSDetected = $false
      SummaryList = ''
      NAAwareFields = 0
      ApplicablePresent = $false
      ApplicableMissing = $false
      ApplicableFieldTitles = ''
      MissingApplicableFieldTitles = ''
    }
  }

  $naFieldTitles = New-Object Collections.Generic.List[string]
  $applicableFieldTitles = New-Object Collections.Generic.List[string]
  $missingFieldTitles = New-Object Collections.Generic.List[string]

  foreach ($list in $summaryLists) {
    $listId = [string]$list.Id
    $fieldUri = $baseUrl + "_api/web/lists(guid'$listId')/fields?`$select=Title,InternalName,TypeAsString,ReadOnlyField,Hidden,Choices&`$top=500"
    $fields = @(Get-AllRestPages -InitialUri $fieldUri)

    foreach ($field in $fields) {
      if ([bool]$field.ReadOnlyField) { continue }
      if ([string]$field.TypeAsString -notin @('Choice','MultiChoice')) { continue }

      $choices = @(Get-FieldChoices -Field $field)
      $hasNA = @($choices | Where-Object { Test-IsNotApplicableChoice -Value $_ }).Count -gt 0
      if (-not $hasNA) { continue }

      $title = [string]$field.Title
      $naFieldTitles.Add($title)
      $hasApplicable = @($choices | Where-Object { $_.Trim() -ieq 'Applicable' }).Count -gt 0

      if ($hasApplicable) { $applicableFieldTitles.Add($title) }
      else { $missingFieldTitles.Add($title) }
    }
  }

  return [pscustomobject]@{
    WebTitle = [string]$webObject.Title
    QMSDetected = $true
    SummaryList = (@($summaryLists.Title) -join ' | ')
    NAAwareFields = $naFieldTitles.Count
    ApplicablePresent = $applicableFieldTitles.Count -gt 0
    ApplicableMissing = $missingFieldTitles.Count -gt 0
    ApplicableFieldTitles = (@($applicableFieldTitles) -join ' | ')
    MissingApplicableFieldTitles = (@($missingFieldTitles) -join ' | ')
  }
}

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$resultPath = Join-Path $OutputDirectory "PWA-QMS-UPNs-$stamp.csv"
$errorPath = Join-Path $OutputDirectory "PWA-QMS-Discovery-Errors-$stamp.csv"
$results = New-Object Collections.Generic.List[object]
$errors = New-Object Collections.Generic.List[object]

Write-Host "PWA: $PwaUrl" -ForegroundColor Cyan
Write-Host 'Authentication: current Windows credentials' -ForegroundColor Cyan
Write-Host 'Mode: read-only discovery' -ForegroundColor Cyan

$projects = @()
$discoveryErrors = New-Object Collections.Generic.List[string]

try {
  Write-Host '`nTrying ProjectData OData...' -ForegroundColor Gray
  $projects = @(Get-PwaProjectsFromProjectData -BaseUrl $PwaUrl)
  Write-Host "Discovered $(@($projects).Count) project records through ProjectData." -ForegroundColor Green
}
catch {
  $discoveryErrors.Add("ProjectData OData: $($_)")
  Write-Warning "ProjectData discovery failed: $_"
}

if (@($projects).Count -eq 0) {
  try {
    Write-Host 'Trying Project Server REST fallback...' -ForegroundColor Gray
    $projects = @(Get-PwaProjectsFromProjectServerRest -BaseUrl $PwaUrl)
    Write-Host "Discovered $(@($projects).Count) project records through Project Server REST." -ForegroundColor Green
  }
  catch {
    $discoveryErrors.Add("Project Server REST: $($_)")
    Write-Warning "Project Server REST discovery failed: $_"
  }
}

if (@($projects).Count -eq 0) {
  $detail = @($discoveryErrors) -join ' || '
  throw "No projects could be discovered from PWA. $detail"
}

$projectsWithSites = @(
  $projects |
    Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.SiteUrl) } |
    Sort-Object SiteUrl, ProjectId -Unique
)

Write-Host "Projects with site URLs: $(@($projectsWithSites).Count)" -ForegroundColor Cyan

foreach ($project in $projectsWithSites) {
  $siteUrl = ([string]$project.SiteUrl).Trim().TrimEnd('/')
  $projectName = [string]$project.ProjectName
  $upn = Get-UpnFromProjectSite -SiteUrl $siteUrl -ProjectName $projectName

  Write-Host "Checking: $projectName | $siteUrl" -ForegroundColor Gray

  try {
    $status = Get-QmsSiteStatus -SiteUrl $siteUrl -KnownSummaryTitles $SummaryListTitles -ShowHidden:$IncludeHiddenLists

    if ($status.QMSDetected -or $IncludeSitesWithoutQMS) {
      $results.Add([pscustomobject]@{
        UPN = $upn
        ProjectName = $projectName
        ProjectId = [string]$project.ProjectId
        SiteUrl = $siteUrl
        WebTitle = [string]$status.WebTitle
        QMSDetected = [bool]$status.QMSDetected
        SummaryList = [string]$status.SummaryList
        NAAwareFields = [int]$status.NAAwareFields
        ApplicablePresent = [bool]$status.ApplicablePresent
        ApplicableMissing = [bool]$status.ApplicableMissing
        ApplicableFieldTitles = [string]$status.ApplicableFieldTitles
        MissingApplicableFieldTitles = [string]$status.MissingApplicableFieldTitles
        DiscoveryMethod = [string]$project.DiscoveryMethod
      })
    }
  }
  catch {
    $errors.Add([pscustomobject]@{
      Time = Get-Date
      UPN = $upn
      ProjectName = $projectName
      ProjectId = [string]$project.ProjectId
      SiteUrl = $siteUrl
      Error = [string]$_
    })
    Write-Warning "Could not inspect $siteUrl : $_"
  }
}

if ($results.Count -gt 0) {
  $results |
    Sort-Object UPN, ProjectName |
    Export-Csv -LiteralPath $resultPath -NoTypeInformation -Encoding UTF8
}
else {
  'UPN,ProjectName,ProjectId,SiteUrl,WebTitle,QMSDetected,SummaryList,NAAwareFields,ApplicablePresent,ApplicableMissing,ApplicableFieldTitles,MissingApplicableFieldTitles,DiscoveryMethod' |
    Set-Content -LiteralPath $resultPath -Encoding UTF8
}

if ($errors.Count -gt 0) {
  $errors | Export-Csv -LiteralPath $errorPath -NoTypeInformation -Encoding UTF8
}
else {
  'Time,UPN,ProjectName,ProjectId,SiteUrl,Error' |
    Set-Content -LiteralPath $errorPath -Encoding UTF8
}

$qmsResults = @($results | Where-Object { $_.QMSDetected })
$missingApplicable = @($qmsResults | Where-Object { $_.ApplicableMissing })

Write-Host "`n================ PWA QMS DISCOVERY SUMMARY ================" -ForegroundColor Cyan
Write-Host ('{0,-28}: {1}' -f 'PWA projects discovered', @($projects).Count)
Write-Host ('{0,-28}: {1}' -f 'Projects with site URLs', @($projectsWithSites).Count)
Write-Host ('{0,-28}: {1}' -f 'Sites successfully inspected', ($results.Count))
Write-Host ('{0,-28}: {1}' -f 'Sites with QMS Summary', @($qmsResults).Count)
Write-Host ('{0,-28}: {1}' -f 'QMS sites missing Applicable', @($missingApplicable).Count)
Write-Host ('{0,-28}: {1}' -f 'Site inspection errors', $errors.Count)
Write-Host "Results: $resultPath" -ForegroundColor Green
Write-Host "Errors : $errorPath" -ForegroundColor Green

if (@($qmsResults).Count -gt 0) {
  Write-Host "`nDetected UPNs with QMS:" -ForegroundColor Cyan
  $qmsResults |
    Select-Object UPN, ProjectName, SiteUrl, SummaryList, ApplicableMissing |
    Format-Table -AutoSize
}
