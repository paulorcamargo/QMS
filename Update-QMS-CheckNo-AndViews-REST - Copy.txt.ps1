<#
.SYNOPSIS
  Normalizes QMS "Check no" values and updates default views using SharePoint REST.
.DESCRIPTION
  Requires no SharePoint PowerShell snap-in. Reads site URLs from a CSV and uses
  the current Windows account by default. For every visible list containing the
  "Check no" field, it applies these rules to period-delimited segments:
    1 -> 01, 9 -> 09, 10 -> 10, x -> xx, X -> XX, xx -> xx
  Examples: 1.1.1 -> 01.01.01; 1.x.1 -> 01.xx.01; x.1.1 -> xx.01.01.
  It then makes Check no the sole ascending sort in the default view, sets the
  row limit to 200, enables paging, and adds Check no to the view if necessary.
.NOTES
  Compatible with Windows PowerShell 5.1 and PowerShell 7.
  Run with -WhatIf first. The account must have permission to edit list items
  and manage views on every target site.
.EXAMPLE
  .\Update-QMS-CheckNo-AndViews-REST.ps1 -WhatIf
.EXAMPLE
  .\Update-QMS-CheckNo-AndViews-REST.ps1 -Confirm:$false
.EXAMPLE
  $cred = Get-Credential
  .\Update-QMS-CheckNo-AndViews-REST.ps1 -Credential $cred -WhatIf
#>
[CmdletBinding(SupportsShouldProcess=$true,ConfirmImpact='High')]
param(
  [string]$CsvPath='C:\QMS\ProjectSites.csv',
  [ValidateRange(1,5000)][int]$ViewRowLimit=200,
  [string]$CheckNumberColumn='Check no',
  [string]$LogDirectory='C:\QMS',
  [System.Management.Automation.PSCredential]$Credential,
  [string]$AccessToken,
  [switch]$IncludeHiddenLists
)
Set-StrictMode -Version 2.0
$ErrorActionPreference='Stop'
if ($PSVersionTable.PSVersion.Major -lt 5) { throw 'Windows PowerShell 5.1 or PowerShell 7 is required.' }
if ($Credential -and $AccessToken) { throw 'Use -Credential or -AccessToken, not both.' }
if ($PSVersionTable.PSEdition -ne 'Core') {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  [Net.ServicePointManager]::Expect100Continue=$false
}
$script:DigestCache=@{}

function ConvertTo-QMSCheckNumber {
  param([AllowNull()][AllowEmptyString()][string]$Value)
  if ([string]::IsNullOrWhiteSpace($Value)) { return $Value }
  $v=$Value.Trim()
  if ($v -notmatch '^[^.]+(\.[^.]+)+$') { return $Value }
  $parts=foreach($raw in $v.Split('.')) {
    $p=$raw.Trim()
    if ($p.Length -eq 0) { return $Value }
    if ($p.Length -eq 1) {
      if ($p -match '^\d$') { '0'+$p }
      elseif ($p -ceq 'x') { 'xx' }
      elseif ($p -ceq 'X') { 'XX' }
      else { $p }
    } else { $p }
  }
  return ($parts -join '.')
}
function Get-SiteUrlFromRow {
  param($Row)
  foreach($n in @('SiteUrl','Url','ProjectSiteUrl','ProjectUrl')) {
    $p=$Row.PSObject.Properties[$n]
    if ($p -and -not [string]::IsNullOrWhiteSpace([string]$p.Value)) { return ([string]$p.Value).Trim().TrimEnd('/') }
  }
  return $null
}
function Get-SPErrorMessage {
  param($ErrorRecord)
  $status=$null; $body=$null
  try { $status=[int]$ErrorRecord.Exception.Response.StatusCode } catch {}
  if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) { $body=$ErrorRecord.ErrorDetails.Message }
  else { try { $r=New-Object IO.StreamReader($ErrorRecord.Exception.Response.GetResponseStream()); $body=$r.ReadToEnd(); $r.Dispose() } catch {} }
  $msg=$null
  if ($body) {
    try { $j=$body|ConvertFrom-Json; if($j.error.message.value){$msg=[string]$j.error.message.value}else{$msg=[string]$j.error.message} } catch {}
    if(-not $msg){$msg=($body -replace '\s+',' ').Trim()}
    if($msg.Length -gt 500){$msg=$msg.Substring(0,500)+'...'}
  }
  if(-not $msg){$msg=$ErrorRecord.Exception.Message}
  if($status){return "HTTP $status - $msg"}; return $msg
}
function ConvertFrom-SPJson {
  param([string]$Text)
  try { return ($Text|ConvertFrom-Json) } catch {
    if($_.Exception.Message -match 'duplicat|different casing'){return (($Text -creplace '"ID":','"ID_dup":')|ConvertFrom-Json)}
    throw
  }
}
function Invoke-SPRest {
  param([string]$SiteUrl,[string]$Path,[ValidateSet('GET','POST')][string]$Method='GET',$Body,[hashtable]$ExtraHeaders,[switch]$NoDigest)
  $uri=if($Path -match '^https?://'){$Path}else{"$($SiteUrl.TrimEnd('/'))/$($Path.TrimStart('/'))"}
  $headers=@{Accept='application/json;odata=verbose'}
  if($AccessToken){$headers.Authorization="Bearer $AccessToken"}
  if($Method -eq 'POST' -and -not $NoDigest){$headers['X-RequestDigest']=Get-SPDigest $SiteUrl}
  if($ExtraHeaders){foreach($k in $ExtraHeaders.Keys){$headers[$k]=$ExtraHeaders[$k]}}
  $p=@{Uri=$uri;Method=$Method;Headers=$headers;ErrorAction='Stop'}
  if($PSVersionTable.PSEdition -ne 'Core'){$p.UseBasicParsing=$true}
  if(-not $AccessToken){if($Credential){$p.Credential=$Credential}else{$p.UseDefaultCredentials=$true}}
  if($Method -eq 'POST'){
    $json=if($null -eq $Body){''}elseif($Body -is [string]){$Body}else{ConvertTo-Json -InputObject $Body -Depth 20 -Compress}
    $p.Body=[Text.Encoding]::UTF8.GetBytes($json); $p.ContentType='application/json;odata=verbose;charset=utf-8'
  }
  try{$resp=Invoke-WebRequest @p}catch{throw (Get-SPErrorMessage $_)}
  $content=$resp.Content
  if($content -is [byte[]]){$content=[Text.Encoding]::UTF8.GetString($content)}
  if([string]::IsNullOrWhiteSpace([string]$content)){return $null}
  $o=ConvertFrom-SPJson ([string]$content); if($o.PSObject.Properties['d']){return $o.d}; return $o
}
function Get-SPDigest {
  param([string]$SiteUrl)
  $key=$SiteUrl.TrimEnd('/').ToLowerInvariant(); $c=$script:DigestCache[$key]
  if($c -and $c.Expires -gt (Get-Date)){return $c.Value}
  $r=Invoke-SPRest $SiteUrl '_api/contextinfo' POST $null $null -NoDigest
  $i=$r.GetContextWebInformation; $secs=[int]$i.FormDigestTimeoutSeconds; if($secs -le 0){$secs=1800}
  $script:DigestCache[$key]=@{Value=$i.FormDigestValue;Expires=(Get-Date).AddSeconds([math]::Max(60,$secs-120))}
  return $i.FormDigestValue
}
function Get-SPPagedResults {
  param([string]$SiteUrl,[string]$Path)
  $all=New-Object Collections.Generic.List[object]; $next=$Path
  while($next){$r=Invoke-SPRest $SiteUrl $next; foreach($x in @($r.results)){if($null-ne$x){$all.Add($x)}}; $next=$null; if($r.PSObject.Properties['__next'] -and $r.__next){$next=[string]$r.__next}}
  return ,$all.ToArray()
}
function Get-EncodedODataString { param([string]$Value) return [uri]::EscapeDataString($Value.Replace("'","''")) }
function Get-FieldForList {
  param([string]$SiteUrl,[string]$ListId,[string]$ColumnName)
  $fields=Get-SPPagedResults $SiteUrl ("_api/web/lists(guid'{0}')/fields?`$select=InternalName,Title,TypeAsString,ReadOnlyField,Hidden&`$top=500" -f $ListId)
  return $fields|Where-Object{([string]$_.Title -eq $ColumnName -or [string]$_.InternalName -eq $ColumnName) -and -not $_.ReadOnlyField}|Select-Object -First 1
}
function Set-ViewSortQuery {
  param([string]$Query,[string]$InternalName)
  $xml=New-Object Xml.XmlDocument; $xml.PreserveWhitespace=$false; $xml.LoadXml('<Query>'+[string]$Query+'</Query>')
  foreach($n in @($xml.DocumentElement.SelectNodes('OrderBy'))){[void]$xml.DocumentElement.RemoveChild($n)}
  $ob=$xml.CreateElement('OrderBy'); $fr=$xml.CreateElement('FieldRef'); [void]$fr.SetAttribute('Name',$InternalName); [void]$fr.SetAttribute('Ascending','TRUE'); [void]$ob.AppendChild($fr); [void]$xml.DocumentElement.AppendChild($ob)
  return $xml.DocumentElement.InnerXml
}
function Test-ViewSortQuery {
  param([string]$Query,[string]$InternalName)
  try{$xml=New-Object Xml.XmlDocument;$xml.LoadXml('<Query>'+[string]$Query+'</Query>');$r=@($xml.DocumentElement.SelectNodes('OrderBy/FieldRef'));return($r.Count-eq 1-and$r[0].GetAttribute('Name')-eq$InternalName-and$r[0].GetAttribute('Ascending')-ne'FALSE')}catch{return $false}
}

if (-not (Test-Path -LiteralPath $CsvPath -PathType Leaf)) { throw "CSV not found: $CsvPath"}
if (-not (Test-Path -LiteralPath $LogDirectory -PathType Container)) { [void](New-Item -ItemType Directory -Path $LogDirectory -Force)}
$stamp=Get-Date -Format 'yyyyMMdd-HHmmss';$changePath=Join-Path $LogDirectory "QMS-CheckNo-Changes-$stamp.csv";$errorPath=Join-Path $LogDirectory "QMS-CheckNo-Errors-$stamp.csv"
$changes=New-Object Collections.Generic.List[object];$errors=New-Object Collections.Generic.List[object]
$stats=[ordered]@{SitesRead=0;SitesSucceeded=0;SitesFailed=0;ListsInspected=0;ListsMatched=0;ItemsInspected=0;ItemsChanged=0;ValuesSkipped=0;ViewsChanged=0}
$rows=@(Import-Csv -LiteralPath $CsvPath);if($rows.Count-eq 0){throw 'CSV contains no rows.'}
$sites=@(foreach($row in $rows){$u=Get-SiteUrlFromRow $row;if($u){$u}else{$errors.Add([pscustomobject]@{Time=Get-Date;SiteUrl='';List='';ItemId='';Operation='Read CSV';Error='Missing URL column/value.'})}})|Sort-Object -Unique
# Preserve array behavior when the CSV contains only one unique site.
$sites = @($sites)

if($sites.Count-eq 0){throw 'No valid site URLs in CSV.'}
Write-Host "CSV: $CsvPath" -ForegroundColor Cyan;Write-Host "Sites: $(@($sites).Count) | Column: $CheckNumberColumn | Row limit: $ViewRowLimit" -ForegroundColor Cyan
if($WhatIfPreference){Write-Host 'WHATIF MODE: no SharePoint changes will be saved.' -ForegroundColor Magenta}

foreach($siteUrl in $sites){
  $stats.SitesRead++
  try{
    Write-Host "`nSite: $siteUrl" -ForegroundColor Yellow
    $web=Invoke-SPRest $siteUrl '_api/web?$select=Title';Write-Host "  Connected: $($web.Title)" -ForegroundColor Gray
    $lists=Get-SPPagedResults $siteUrl '_api/web/lists?$select=Id,Title,Hidden,BaseTemplate&$top=500'
    foreach($list in $lists){
      if (-not $IncludeHiddenLists -and $list.Hidden){continue};$stats.ListsInspected++
      $listId=[string]$list.Id;$field=Get-FieldForList $siteUrl $listId $CheckNumberColumn;if (-not $field){continue}
      $stats.ListsMatched++;$internal=[string]$field.InternalName;Write-Host "  List: $($list.Title) | Field: $internal" -ForegroundColor Gray
      $rn=if($internal.StartsWith('_')){"OData_$internal"}else{$internal}
      $items=Get-SPPagedResults $siteUrl (("_api/web/lists(guid'{0}')/items?`$select=Id,{1}&`$top=500" -f $listId,$rn))
      foreach($item in $items){
        $stats.ItemsInspected++;$prop=$item.PSObject.Properties[$rn];if (-not $prop -or $null -eq $prop.Value){continue};$old=[string]$prop.Value;if([string]::IsNullOrWhiteSpace($old)){continue};$new=ConvertTo-QMSCheckNumber $old
        if($new-ceq$old){if($old.Trim()-notmatch'^[^.]+(\.[^.]+)+$'){$stats.ValuesSkipped++};continue}
        $target="$siteUrl | $($list.Title) | item $($item.Id) | $old -> $new"
        if($PSCmdlet.ShouldProcess($target,"Normalize '$CheckNumberColumn'")){
          # Hashtable dynamic key assignment must occur after construction.
          $body=[ordered]@{'__metadata'=@{type='SP.ListItem'}};$body[$rn]=$new
          Invoke-SPRest $siteUrl ("_api/web/lists(guid'{0}')/items({1})" -f $listId,[int]$item.Id) POST $body @{'X-HTTP-Method'='MERGE';'IF-MATCH'='*'}|Out-Null
        }
        $stats.ItemsChanged++;$changes.Add([pscustomobject]@{Time=Get-Date;SiteUrl=$siteUrl;List=$list.Title;ItemId=$item.Id;Column=$internal;OldValue=$old;NewValue=$new;WhatIf=[bool]$WhatIfPreference})
      }
      $view=Invoke-SPRest $siteUrl (("_api/web/lists(guid'{0}')/DefaultView?`$select=Id,Title,ViewQuery,RowLimit,Paged,ViewFields" -f $listId))
      if($view){
        $needs=$false;$query=[string]$view.ViewQuery
        if (-not (Test-ViewSortQuery $query $internal)){$query=Set-ViewSortQuery $query $internal;$needs=$true}
        if([int]$view.RowLimit-ne$ViewRowLimit){$needs=$true};if (-not [bool]$view.Paged){$needs=$true}
        $fields=@();if($view.ViewFields-and$view.ViewFields.PSObject.Properties['Items']){$fields=@($view.ViewFields.Items)}
        $addField=($internal-notin@($fields|ForEach-Object{[string]$_}));if($addField){$needs=$true}
        if($needs){
          $vtarget="$siteUrl | $($list.Title) | $($view.Title)"
          if($PSCmdlet.ShouldProcess($vtarget,"Set sort by '$internal', row limit $ViewRowLimit, and paging")){
            $vbody=[ordered]@{'__metadata'=@{type='SP.View'};ViewQuery=$query;RowLimit=$ViewRowLimit;Paged=$true}
            Invoke-SPRest $siteUrl ("_api/web/lists(guid'{0}')/views(guid'{1}')" -f $listId,[string]$view.Id) POST $vbody @{'X-HTTP-Method'='MERGE';'IF-MATCH'='*'}|Out-Null
            if($addField){$escaped=$internal.Replace("'","''");Invoke-SPRest $siteUrl ("_api/web/lists(guid'{0}')/views(guid'{1}')/ViewFields/addviewfield('{2}')" -f $listId,[string]$view.Id,$escaped) POST $null $null|Out-Null}
          }
          $stats.ViewsChanged++
        }
      }
    }
    $stats.SitesSucceeded++
  }catch{$stats.SitesFailed++;$errors.Add([pscustomobject]@{Time=Get-Date;SiteUrl=$siteUrl;List='';ItemId='';Operation='Process site';Error=[string]$_});Write-Warning "Failed: $siteUrl : $_"}
}
$changes|Export-Csv -LiteralPath $changePath -NoTypeInformation -Encoding UTF8;$errors|Export-Csv -LiteralPath $errorPath -NoTypeInformation -Encoding UTF8
Write-Host "`n================ QMS REST UPDATE SUMMARY ================" -ForegroundColor Cyan;foreach($e in $stats.GetEnumerator()){Write-Host("{0,-18}: {1}"-f$e.Key,$e.Value)}
Write-Host "Change log: $changePath" -ForegroundColor Green;Write-Host "Error log : $errorPath" -ForegroundColor Green;if($WhatIfPreference){Write-Host 'No SharePoint changes were saved because -WhatIf was used.' -ForegroundColor Magenta}
