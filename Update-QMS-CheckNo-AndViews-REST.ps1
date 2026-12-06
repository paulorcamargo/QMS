<#
.SYNOPSIS
    Normalizes QMS Check no values and updates SharePoint default views.

.DESCRIPTION
    Reads SharePoint site URLs from a CSV.

    Finds visible lists containing the Check no column.

    Normalization examples:

        1-1-1    -> 01.01.01
        1.1.1    -> 01.01.01
        1-2.3    -> 01.02.03
        1.2-3    -> 01.02.03
        1-x-1    -> 01.xx.01
        x-1-1    -> xx.01.01
        1-X-9    -> 01.XX.09
        10-10-10 -> 10.10.10

    Updates default views:
        - Sort by Check no ascending
        - Row limit 200
        - Enable paging
        - Add Check no to view if missing

    Supports Windows authentication, credentials, or access token.

    Compatible with Windows PowerShell 5.1 and PowerShell 7.

.EXAMPLE
    .\Update-QMS-CheckNo-AndViews-REST.ps1 -WhatIf

.EXAMPLE
    .\Update-QMS-CheckNo-AndViews-REST.ps1 -Confirm:$false

.NOTES
    Test with -WhatIf before applying changes.
    Requires permission to edit list items and manage views.
#>

[CmdletBinding(
    SupportsShouldProcess = $true,
    ConfirmImpact = 'High'
)]
param(
    [string]$CsvPath = 'C:\QMS\ProjectSites.csv',

    [ValidateRange(1,5000)]
    [int]$ViewRowLimit = 200,

    [string]$CheckNumberColumn = 'Check no',

    [string]$LogDirectory = 'C:\QMS',

    [System.Management.Automation.PSCredential]$Credential,

    [string]$AccessToken,

    [switch]$IncludeHiddenLists
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

if ($PSVersionTable.PSVersion.Major -lt 5) {
    throw 'PowerShell 5.1 or later is required.'
}

if ($Credential -and $AccessToken) {
    throw 'Use Credential or AccessToken, not both.'
}

if ($PSVersionTable.PSEdition -ne 'Core') {
    [Net.ServicePointManager]::SecurityProtocol =
        [Net.ServicePointManager]::SecurityProtocol -bor
        [Net.SecurityProtocolType]::Tls12
}

$script:DigestCache = @{}


# ============================================================
# NORMALIZE CHECK NUMBER
# ============================================================

function ConvertTo-QMSCheckNumber {

    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Value
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $Value
    }

    $v = $Value.Trim()

    # Convert hyphens to periods.
    $v = $v.Replace('-', '.')

    # Require at least two nonempty segments.
    if ($v -notmatch '^[^.]+(\.[^.]+)+$') {
        return $Value
    }

    $parts = @()

    foreach ($raw in $v.Split('.')) {

        $p = $raw.Trim()

        if ($p.Length -eq 0) {
            return $Value
        }

        if ($p -cmatch '^[0-9]$') {
            $p = '0' + $p
        }
        elseif ($p -ceq 'x') {
            $p = 'xx'
        }
        elseif ($p -ceq 'X') {
            $p = 'XX'
        }

        $parts += $p
    }

    return ($parts -join '.')
}


# ============================================================
# GET SITE URL FROM CSV
# ============================================================

function Get-SiteUrlFromRow {

    param($Row)

    foreach ($name in @(
        'SiteUrl',
        'Url',
        'ProjectSiteUrl',
        'ProjectUrl'
    )) {

        $property = $Row.PSObject.Properties[$name]

        if (
            $property -and
            -not [string]::IsNullOrWhiteSpace(
                [string]$property.Value
            )
        ) {
            return ([string]$property.Value).Trim().TrimEnd('/')
        }
    }

    return $null
}


# ============================================================
# SHAREPOINT REST ERROR MESSAGE
# ============================================================

function Get-SPErrorMessage {

    param($ErrorRecord)

    $status = $null
    $body = $null

    try {
        $status = [int]$ErrorRecord.Exception.Response.StatusCode
    }
    catch {}

    if (
        $ErrorRecord.ErrorDetails -and
        $ErrorRecord.ErrorDetails.Message
    ) {
        $body = $ErrorRecord.ErrorDetails.Message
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

    $message = $ErrorRecord.Exception.Message

    if ($body) {
        try {
            $json = $body | ConvertFrom-Json

            if ($json.error.message.value) {
                $message = [string]$json.error.message.value
            }
            elseif ($json.error.message) {
                $message = [string]$json.error.message
            }
        }
        catch {
            $message = ($body -replace '\s+', ' ').Trim()
        }
    }

    if ($message.Length -gt 500) {
        $message = $message.Substring(0,500) + '...'
    }

    if ($status) {
        return "HTTP $status - $message"
    }

    return $message
}


# ============================================================
# CONVERT SHAREPOINT JSON
# ============================================================

function ConvertFrom-SPJson {

    param([string]$Text)

    try {
        return ($Text | ConvertFrom-Json)
    }
    catch {

        if (
            $_.Exception.Message -match
            'duplicat|different casing'
        ) {
            return (
                ($Text -creplace '"ID":','"ID_dup":') |
                ConvertFrom-Json
            )
        }

        throw
    }
}


# ============================================================
# SHAREPOINT REST REQUEST
# ============================================================

function Invoke-SPRest {

    param(
        [string]$SiteUrl,

        [string]$Path,

        [ValidateSet('GET','POST')]
        [string]$Method = 'GET',

        $Body,

        [hashtable]$ExtraHeaders,

        [switch]$NoDigest
    )

    if ($Path -match '^https?://') {
        $uri = $Path
    }
    else {
        $uri = "$($SiteUrl.TrimEnd('/'))/$($Path.TrimStart('/'))"
    }

    $headers = @{
        Accept = 'application/json;odata=verbose'
    }

    if ($AccessToken) {
        $headers.Authorization = "Bearer $AccessToken"
    }

    if ($Method -eq 'POST' -and -not $NoDigest) {
        $headers['X-RequestDigest'] = Get-SPDigest $SiteUrl
    }

    if ($ExtraHeaders) {
        foreach ($key in $ExtraHeaders.Keys) {
            $headers[$key] = $ExtraHeaders[$key]
        }
    }

    $parameters = @{
        Uri         = $uri
        Method      = $Method
        Headers     = $headers
        ErrorAction = 'Stop'
    }

    if ($PSVersionTable.PSEdition -ne 'Core') {
        $parameters.UseBasicParsing = $true
    }

    if (-not $AccessToken) {

        if ($Credential) {
            $parameters.Credential = $Credential
        }
        else {
            $parameters.UseDefaultCredentials = $true
        }
    }

    if ($Method -eq 'POST') {

        if ($null -eq $Body) {
            $json = ''
        }
        elseif ($Body -is [string]) {
            $json = $Body
        }
        else {
            $json = ConvertTo-Json `
                -InputObject $Body `
                -Depth 20 `
                -Compress
        }

        $parameters.Body = [Text.Encoding]::UTF8.GetBytes($json)

        $parameters.ContentType =
            'application/json;odata=verbose;charset=utf-8'
    }

    try {
        $response = Invoke-WebRequest @parameters
    }
    catch {
        throw (Get-SPErrorMessage $_)
    }

    $content = $response.Content

    if ($content -is [byte[]]) {
        $content = [Text.Encoding]::UTF8.GetString($content)
    }

    if ([string]::IsNullOrWhiteSpace([string]$content)) {
        return $null
    }

    $result = ConvertFrom-SPJson ([string]$content)

    if ($result.PSObject.Properties['d']) {
        return $result.d
    }

    return $result
}


# ============================================================
# SHAREPOINT REQUEST DIGEST
# ============================================================

function Get-SPDigest {

    param([string]$SiteUrl)

    $key = $SiteUrl.TrimEnd('/').ToLowerInvariant()

    $cached = $script:DigestCache[$key]

    if ($cached -and $cached.Expires -gt (Get-Date)) {
        return $cached.Value
    }

    $result = Invoke-SPRest `
        -SiteUrl $SiteUrl `
        -Path '_api/contextinfo' `
        -Method POST `
        -NoDigest

    $info = $result.GetContextWebInformation

    $seconds = [int]$info.FormDigestTimeoutSeconds

    if ($seconds -le 0) {
        $seconds = 1800
    }

    $script:DigestCache[$key] = @{
        Value   = $info.FormDigestValue
        Expires = (Get-Date).AddSeconds(
            [math]::Max(60,$seconds-120)
        )
    }

    return $info.FormDigestValue
}


# ============================================================
# SHAREPOINT PAGED RESULTS
# ============================================================

function Get-SPPagedResults {

    param(
        [string]$SiteUrl,
        [string]$Path
    )

    $all = New-Object Collections.Generic.List[object]

    $next = $Path

    while ($next) {

        $result = Invoke-SPRest `
            -SiteUrl $SiteUrl `
            -Path $next

        if ($null -eq $result) {
            break
        }

        if ($result.PSObject.Properties['results']) {

            foreach ($item in @($result.results)) {
                if ($null -ne $item) {
                    $all.Add($item)
                }
            }

        }
        else {
            $all.Add($result)
        }

        $next = $null

        if (
            $result.PSObject.Properties['__next'] -and
            $result.__next
        ) {
            $next = [string]$result.__next
        }
    }

    return ,$all.ToArray()
}


# ============================================================
# FIND CHECK NO FIELD
# ============================================================

function Get-FieldForList {

    param(
        [string]$SiteUrl,
        [string]$ListId,
        [string]$ColumnName
    )

    $path = "_api/web/lists(guid'$ListId')/fields?" +
            "`$select=InternalName,Title,TypeAsString,ReadOnlyField,Hidden" +
            "&`$top=500"

    $fields = Get-SPPagedResults `
        -SiteUrl $SiteUrl `
        -Path $path

    return $fields |
        Where-Object {
            (
                [string]$_.Title -eq $ColumnName -or
                [string]$_.InternalName -eq $ColumnName
            ) -and
            -not $_.ReadOnlyField
        } |
        Select-Object -First 1
}


# ============================================================
# SET DEFAULT VIEW SORT
# ============================================================

function Set-ViewSortQuery {

    param(
        [string]$Query,
        [string]$InternalName
    )

    $xml = New-Object Xml.XmlDocument

    $xml.PreserveWhitespace = $false

    $xml.LoadXml(
        '<Query>' + [string]$Query + '</Query>'
    )

    foreach (
        $node in @(
            $xml.DocumentElement.SelectNodes('OrderBy')
        )
    ) {
        [void]$xml.DocumentElement.RemoveChild($node)
    }

    $orderBy = $xml.CreateElement('OrderBy')

    $fieldRef = $xml.CreateElement('FieldRef')

    [void]$fieldRef.SetAttribute(
        'Name',
        $InternalName
    )

    [void]$fieldRef.SetAttribute(
        'Ascending',
        'TRUE'
    )

    [void]$orderBy.AppendChild($fieldRef)

    [void]$xml.DocumentElement.AppendChild($orderBy)

    return $xml.DocumentElement.InnerXml
}


# ============================================================
# TEST DEFAULT VIEW SORT
# ============================================================

function Test-ViewSortQuery {

    param(
        [string]$Query,
        [string]$InternalName
    )

    try {

        $xml = New-Object Xml.XmlDocument

        $xml.LoadXml(
            '<Query>' + [string]$Query + '</Query>'
        )

        $fields = @(
            $xml.DocumentElement.SelectNodes(
                'OrderBy/FieldRef'
            )
        )

        if ($fields.Count -ne 1) {
            return $false
        }

        return (
            $fields[0].GetAttribute('Name') -eq $InternalName -and
            $fields[0].GetAttribute('Ascending') -ne 'FALSE'
        )
    }
    catch {
        return $false
    }
}


# ============================================================
# LOG ERRORS
# ============================================================

function Add-QMSError {

    param(
        [string]$SiteUrl,
        [string]$List,
        [string]$ItemId,
        [string]$Operation,
        [string]$Message
    )

    $script:Errors.Add(
        [pscustomobject]@{
            Time      = Get-Date
            SiteUrl   = $SiteUrl
            List      = $List
            ItemId    = $ItemId
            Operation = $Operation
            Error     = $Message
        }
    )
}


# ============================================================
# VALIDATE INPUTS
# ============================================================

if (-not (Test-Path -LiteralPath $CsvPath -PathType Leaf)) {
    throw "CSV not found: $CsvPath"
}

if (-not (Test-Path -LiteralPath $LogDirectory -PathType Container)) {
    New-Item -ItemType Directory -Path $LogDirectory -Force
}


# ============================================================
# INITIALIZE LOGGING
# ============================================================

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'

$changePath = Join-Path `
    $LogDirectory `
    "QMS-CheckNo-Changes-$stamp.csv"

$errorPath = Join-Path `
    $LogDirectory `
    "QMS-CheckNo-Errors-$stamp.csv"

$script:Changes = New-Object Collections.Generic.List[object]

$script:Errors = New-Object Collections.Generic.List[object]


# ============================================================
# INITIALIZE STATISTICS
# ============================================================

$stats = [ordered]@{
    SitesRead      = 0
    SitesSucceeded = 0
    SitesFailed    = 0
    ListsInspected = 0
    ListsMatched   = 0
    ItemsInspected = 0
    ItemsChanged   = 0
    ItemsFailed    = 0
    ValuesSkipped  = 0
    ViewsChanged   = 0
}


# ============================================================
# READ CSV
# ============================================================

$rows = @(Import-Csv -LiteralPath $CsvPath)

if ($rows.Count -eq 0) {
    throw 'CSV contains no rows.'
}

$siteList = New-Object Collections.Generic.List[string]

foreach ($row in $rows) {

    $url = Get-SiteUrlFromRow $row

    if ($url) {
        $siteList.Add($url)
    }
    else {
        Add-QMSError `
            -SiteUrl '' `
            -List '' `
            -ItemId '' `
            -Operation 'Read CSV' `
            -Message 'Missing site URL.'
    }
}

$sites = @($siteList.ToArray() | Sort-Object -Unique)

if ($sites.Count -eq 0) {
    throw 'No valid site URLs found in CSV.'
}


# ============================================================
# STARTUP INFORMATION
# ============================================================

Write-Host ""
Write-Host "==================================================" -ForegroundColor Cyan
Write-Host " QMS CHECK NUMBER NORMALIZATION" -ForegroundColor Cyan
Write-Host "==================================================" -ForegroundColor Cyan

Write-Host "CSV: $CsvPath"
Write-Host "Sites: $($sites.Count)"
Write-Host "Column: $CheckNumberColumn"
Write-Host "View row limit: $ViewRowLimit"

Write-Host ""
Write-Host "Normalization examples:" -ForegroundColor Gray
Write-Host "  1-2-3   -> 01.02.03"
Write-Host "  1.2.3   -> 01.02.03"
Write-Host "  1-x-3   -> 01.xx.03"
Write-Host "  1-X-9   -> 01.XX.09"

if ($WhatIfPreference) {
    Write-Host ""
    Write-Host "WHATIF MODE: No SharePoint updates will be saved." `
        -ForegroundColor Magenta
}


# ============================================================
# PROCESS SITES
# ============================================================

foreach ($siteUrl in $sites) {

    $stats.SitesRead++

    Write-Host ""
    Write-Host "--------------------------------------------------" `
        -ForegroundColor Yellow

    Write-Host "Site: $siteUrl" -ForegroundColor Yellow

    try {

        # ----------------------------------------------------
        # CONNECT TO SITE
        # ----------------------------------------------------

        $web = Invoke-SPRest `
            -SiteUrl $siteUrl `
            -Path '_api/web?$select=Title'

        Write-Host "Connected: $($web.Title)" -ForegroundColor Green


        # ----------------------------------------------------
        # GET LISTS
        # ----------------------------------------------------

        $lists = Get-SPPagedResults `
            -SiteUrl $siteUrl `
            -Path '_api/web/lists?$select=Id,Title,Hidden,BaseTemplate,ListItemEntityTypeFullName&$top=500'


        foreach ($list in $lists) {

            if (-not $IncludeHiddenLists -and $list.Hidden) {
                continue
            }

            $stats.ListsInspected++

            $listId = [string]$list.Id
            $listTitle = [string]$list.Title

            try {

                # --------------------------------------------
                # FIND CHECK NO FIELD
                # --------------------------------------------

                $field = Get-FieldForList `
                    -SiteUrl $siteUrl `
                    -ListId $listId `
                    -ColumnName $CheckNumberColumn

                if (-not $field) {
                    continue
                }

                # Only update text fields.
                if ([string]$field.TypeAsString -notin @('Text','Note')) {

                    Write-Warning (
                        "Skipping list '$listTitle': Check no is not a text field."
                    )

                    $stats.ValuesSkipped++
                    continue
                }

                $stats.ListsMatched++

                $internal = [string]$field.InternalName

                Write-Host ""
                Write-Host "  List: $listTitle" -ForegroundColor Cyan
                Write-Host "  Field: $internal"


                # --------------------------------------------
                # GET ACTUAL SHAREPOINT ENTITY TYPE
                # --------------------------------------------

                $entityType = [string]$list.ListItemEntityTypeFullName

                if ([string]::IsNullOrWhiteSpace($entityType)) {
                    throw "Unable to determine list item entity type."
                }


                # --------------------------------------------
                # DETERMINE REST FIELD NAME
                # --------------------------------------------

                if ($internal.StartsWith('_')) {
                    $restField = "OData_$internal"
                }
                else {
                    $restField = $internal
                }


                # --------------------------------------------
                # GET LIST ITEMS
                # --------------------------------------------

                $itemPath = "_api/web/lists(guid'$listId')/items?" +
                            "`$select=Id,$restField" +
                            "&`$top=500"

                $items = Get-SPPagedResults `
                    -SiteUrl $siteUrl `
                    -Path $itemPath

                Write-Host "  Items found: $($items.Count)"


                # --------------------------------------------
                # PROCESS ITEMS
                # --------------------------------------------

                foreach ($item in $items) {

                    $stats.ItemsInspected++

                    $itemId = [int]$item.Id

                    try {

                        $property = $item.PSObject.Properties[$restField]

                        if (-not $property) {
                            continue
                        }

                        if ($null -eq $property.Value) {
                            continue
                        }

                        $old = [string]$property.Value

                        if ([string]::IsNullOrWhiteSpace($old)) {
                            continue
                        }


                        # ------------------------------------
                        # NORMALIZE VALUE
                        # ------------------------------------

                        $new = ConvertTo-QMSCheckNumber $old


                        # ------------------------------------
                        # SKIP UNCHANGED VALUES
                        # ------------------------------------

                        if ($new -ceq $old) {

                            if (
                                $old.Trim() -notmatch
                                '^[^.-]+([.-][^.-]+)+$'
                            ) {
                                $stats.ValuesSkipped++
                            }

                            continue
                        }


                        # ------------------------------------
                        # DISPLAY PROPOSED CHANGE
                        # ------------------------------------

                        Write-Host (
                            "    Item {0}: {1} -> {2}" -f
                            $itemId,
                            $old,
                            $new
                        ) -ForegroundColor Yellow


                        # ------------------------------------
                        # UPDATE ITEM
                        # ------------------------------------

                        $target = (
                            "$siteUrl | $listTitle | Item $itemId"
                        )

                        $applied = $false
                        $status = 'Proposed'

                        if (
                            $PSCmdlet.ShouldProcess(
                                $target,
                                "Change Check no from '$old' to '$new'"
                            )
                        ) {

                            $body = @{
                                '__metadata' = @{
                                    type = $entityType
                                }
                            }

                            $body[$restField] = $new

                            $updatePath = (
                                "_api/web/lists(guid'$listId')/items($itemId)"
                            )

                            Invoke-SPRest `
                                -SiteUrl $siteUrl `
                                -Path $updatePath `
                                -Method POST `
                                -Body $body `
                                -ExtraHeaders @{
                                    'X-HTTP-Method' = 'MERGE'
                                    'IF-MATCH' = '*'
                                } | Out-Null

                            $applied = $true
                            $status = 'Updated'
                        }


                        # ------------------------------------
                        # LOG CHANGE
                        # ------------------------------------

                        $script:Changes.Add(
                            [pscustomobject]@{
                                Time     = Get-Date
                                SiteUrl  = $siteUrl
                                List     = $listTitle
                                ItemId   = $itemId
                                Column   = $internal
                                OldValue = $old
                                NewValue = $new
                                Status   = $status
                                WhatIf   = [bool]$WhatIfPreference
                            }
                        )

                        if ($applied -or $WhatIfPreference) {
                            $stats.ItemsChanged++
                        }

                    }
                    catch {

                        $stats.ItemsFailed++

                        Add-QMSError `
                            -SiteUrl $siteUrl `
                            -List $listTitle `
                            -ItemId ([string]$itemId) `
                            -Operation 'Update item' `
                            -Message ([string]$_)

                        Write-Warning (
                            "Item $itemId failed: $_"
                        )
                    }
                }


                # =================================================
                # DEFAULT VIEW
                # =================================================

                $viewPath = "_api/web/lists(guid'$listId')/DefaultView?" +
                            "`$select=Id,Title,ViewQuery,RowLimit,Paged"

                $view = Invoke-SPRest `
                    -SiteUrl $siteUrl `
                    -Path $viewPath

                if ($view) {

                    $needsUpdate = $false

                    $query = [string]$view.ViewQuery


                    # ----------------------------------------
                    # SORT
                    # ----------------------------------------

                    if (
                        -not (
                            Test-ViewSortQuery `
                                -Query $query `
                                -InternalName $internal
                        )
                    ) {

                        $query = Set-ViewSortQuery `
                            -Query $query `
                            -InternalName $internal

                        $needsUpdate = $true
                    }


                    # ----------------------------------------
                    # ROW LIMIT
                    # ----------------------------------------

                    if ([int]$view.RowLimit -ne $ViewRowLimit) {
                        $needsUpdate = $true
                    }


                    # ----------------------------------------
                    # PAGING
                    # ----------------------------------------

                    if (-not [bool]$view.Paged) {
                        $needsUpdate = $true
                    }


                    # ----------------------------------------
                    # GET VIEW FIELDS
                    # ----------------------------------------

                    $viewId = [string]$view.Id

                    $viewFieldsPath = (
                        "_api/web/lists(guid'$listId')/" +
                        "views(guid'$viewId')/ViewFields"
                    )

                    $viewFieldsResult = Invoke-SPRest `
                        -SiteUrl $siteUrl `
                        -Path $viewFieldsPath

                    $viewFields = @()

                    if (
                        $viewFieldsResult -and
                        $viewFieldsResult.PSObject.Properties['Items']
                    ) {
                        $viewFields = @($viewFieldsResult.Items)
                    }

                    $addField = (
                        $internal -notin @(
                            $viewFields | ForEach-Object {
                                [string]$_
                            }
                        )
                    )

                    if ($addField) {
                        $needsUpdate = $true
                    }


                    # ----------------------------------------
                    # UPDATE DEFAULT VIEW
                    # ----------------------------------------

                    if ($needsUpdate) {

                        $viewTarget = (
                            "$siteUrl | $listTitle | Default View"
                        )

                        if (
                            $PSCmdlet.ShouldProcess(
                                $viewTarget,
                                "Update Check no sort, paging and row limit"
                            )
                        ) {

                            $viewBody = @{
                                '__metadata' = @{
                                    type = 'SP.View'
                                }

                                ViewQuery = $query
                                RowLimit = $ViewRowLimit
                                Paged = $true
                            }

                            $updateViewPath = (
                                "_api/web/lists(guid'$listId')/" +
                                "views(guid'$viewId')"
                            )

                            Invoke-SPRest `
                                -SiteUrl $siteUrl `
                                -Path $updateViewPath `
                                -Method POST `
                                -Body $viewBody `
                                -ExtraHeaders @{
                                    'X-HTTP-Method' = 'MERGE'
                                    'IF-MATCH' = '*'
                                } | Out-Null


                            # --------------------------------
                            # ADD CHECK NO TO VIEW
                            # --------------------------------

                            if ($addField) {

                                $escaped = $internal.Replace("'","''")

                                $addFieldPath = (
                                    "_api/web/lists(guid'$listId')/" +
                                    "views(guid'$viewId')/" +
                                    "ViewFields/addviewfield('$escaped')"
                                )

                                Invoke-SPRest `
                                    -SiteUrl $siteUrl `
                                    -Path $addFieldPath `
                                    -Method POST | Out-Null
                            }

                            Write-Host (
                                "  Default view updated."
                            ) -ForegroundColor Green
                        }

                        if ($WhatIfPreference -or $applied) {
                            # View change counted separately below.
                        }

                        $stats.ViewsChanged++
                    }
                }

            }
            catch {

                Add-QMSError `
                    -SiteUrl $siteUrl `
                    -List $listTitle `
                    -ItemId '' `
                    -Operation 'Process list' `
                    -Message ([string]$_)

                Write-Warning (
                    "List '$listTitle' failed: $_"
                )
            }
        }

        $stats.SitesSucceeded++

    }
    catch {

        $stats.SitesFailed++

        Add-QMSError `
            -SiteUrl $siteUrl `
            -List '' `
            -ItemId '' `
            -Operation 'Process site' `
            -Message ([string]$_)

        Write-Warning (
            "Site '$siteUrl' failed: $_"
        )
    }
}


# ============================================================
# EXPORT CHANGE LOG
# ============================================================

if ($script:Changes.Count -gt 0) {

    $script:Changes |
        Export-Csv `
            -LiteralPath $changePath `
            -NoTypeInformation `
            -Encoding UTF8 `
            -WhatIf:$false

}
else {

    "Time,SiteUrl,List,ItemId,Column,OldValue,NewValue,Status,WhatIf" |
        Set-Content `
            -LiteralPath $changePath `
            -Encoding UTF8 `
            -WhatIf:$false
}


# ============================================================
# EXPORT ERROR LOG
# ============================================================

if ($script:Errors.Count -gt 0) {

    $script:Errors |
        Export-Csv `
            -LiteralPath $errorPath `
            -NoTypeInformation `
            -Encoding UTF8 `
            -WhatIf:$false

}
else {

    "Time,SiteUrl,List,ItemId,Operation,Error" |
        Set-Content `
            -LiteralPath $errorPath `
            -Encoding UTF8 `
            -WhatIf:$false
}


# ============================================================
# FINAL SUMMARY
# ============================================================

Write-Host ""
Write-Host "==================================================" `
    -ForegroundColor Cyan

Write-Host " QMS REST UPDATE SUMMARY" `
    -ForegroundColor Cyan

Write-Host "==================================================" `
    -ForegroundColor Cyan

foreach ($entry in $stats.GetEnumerator()) {

    Write-Host (
        "{0,-18}: {1}" -f
        $entry.Key,
        $entry.Value
    )
}

Write-Host ""
Write-Host "Change log: $changePath" -ForegroundColor Green
Write-Host "Error log : $errorPath" -ForegroundColor Green

if ($WhatIfPreference) {

    Write-Host ""
    Write-Host (
        "WHATIF COMPLETE: No SharePoint changes were saved."
    ) -ForegroundColor Magenta
}

Write-Host ""
Write-Host "QMS processing completed." -ForegroundColor Cyan