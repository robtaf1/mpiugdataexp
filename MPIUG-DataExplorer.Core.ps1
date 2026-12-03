#requires -Version 5.1
Set-StrictMode -Version Latest

function Get-ExplorerField {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    if ($Object -is [System.Collections.IDictionary]) { return $Object[$Name] }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -ne $property) { return $property.Value }
    return $null
}

function Write-ExplorerJson {
    param([string]$Path, $Value)
    $temporary = "$Path.pending"
    $json = ConvertTo-Json -InputObject $Value -Depth 60 -ErrorAction Stop -WarningAction Stop
    [IO.File]::WriteAllText($temporary, $json, [Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $temporary -Destination $Path -Force -ErrorAction Stop
}

function Read-ExplorerJson {
    param([string]$Path)
    return (Get-Content -LiteralPath $Path -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop)
}

$script:ExplorerWorkloadNames = @{ SPO = 'SharePoint'; ODB = 'OneDrive'; EXO = 'Exchange Online'; Teams = 'Teams'; Copilot = 'Copilot' }

function Assert-ExplorerConnection {
    param([string]$ConnectionId, [guid]$TenantId)
    $connections = @(Get-ConnectionInformation -ErrorAction Stop)
    if ($connections.Count -ne 1 -or
        [string](Get-ExplorerField $connections[0] 'ConnectionId') -ne $ConnectionId -or
        [string](Get-ExplorerField $connections[0] 'TenantID') -ne $TenantId.ToString() -or
        [string](Get-ExplorerField $connections[0] 'State') -ne 'Connected' -or
        (Get-ExplorerField $connections[0] 'IsEopSession') -ne $true) {
        throw 'Session expired, multiple sessions, or different tenant. Reconnect in a dedicated process.'
    }
}

function Connect-Explorer {
    param([hashtable]$Session, [string]$Upn, [switch]$DisableWam)
    if ($Upn -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
        throw 'Enter a full UPN.'
    }
    if ($Session.ConnectionId) { throw 'Disconnect the previous session first.' }
    Import-Module ExchangeOnlineManagement -MinimumVersion 3.9.0 -Global -ErrorAction Stop
    if (@(Get-ConnectionInformation -ErrorAction Stop).Count -ne 0) { throw 'The process already contains Exchange/Purview connections.' }
    $parameters = @{
        UserPrincipalName = $Upn; ShowBanner = $false
        ConnectionUri = 'https://ps.compliance.protection.outlook.com/powershell-liveid/'
    }
    if ($DisableWam) { $parameters.DisableWAM = $true }
    try { Connect-IPPSSession @parameters -ErrorAction Stop }
    finally {
        $connections = @(Get-ConnectionInformation -ErrorAction Stop)
        if ($connections.Count -eq 1) {
            # Retain ownership on failure so the user can disconnect.
            $Session.ConnectionId = [string]$connections[0].ConnectionId
        }
    }
    $connections = @(Get-ConnectionInformation -ErrorAction Stop)
    $tenant = [guid]::Empty
    if ($connections.Count -ne 1 -or -not [guid]::TryParse([string](Get-ExplorerField $connections[0] 'TenantID'), [ref]$tenant) -or $tenant -eq [guid]::Empty) {
        throw 'The tenant ID could not be determined from the authentication result.'
    }
    $Session.TenantId = $tenant.ToString()
    Assert-ExplorerConnection $Session.ConnectionId $tenant
    $Session.Validated = $true
}

function Disconnect-Explorer {
    param([hashtable]$Session)
    if (-not $Session.ConnectionId) { return }
    $connections = @(Get-ConnectionInformation -ErrorAction Stop)
    if ($connections.Count -gt 0) {
        if ($connections.Count -ne 1 -or [string]$connections[0].ConnectionId -ne $Session.ConnectionId) {
            throw 'Other sessions are present and will not be disconnected. Manage them from the dedicated process.'
        }
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop
    }
    $Session.ConnectionId = ''; $Session.TenantId = ''; $Session.Validated = $false
}

function New-ExplorerQuery {
    param(
        [ValidateSet('SensitiveInformationType', 'Sensitivity', 'Retention', 'TrainableClassifier')][string]$TagType,
        [string]$TagName,
        [ValidateSet('All', 'SPO', 'ODB', 'EXO', 'Teams')][string]$Workload = 'All',
        [ValidateSet('All', 'low', 'medium', 'high')][string]$Confidence = 'All',
        [string]$SiteUrl, [string]$UserPrincipalName,
        [ValidateRange(1, 10000)][int]$PageSize = 100
    )
    if ([string]::IsNullOrWhiteSpace($TagName)) { throw 'Specify the exact name of the classifier or label.' }
    $query = [ordered]@{ TagType = $TagType; TagName = $TagName.Trim(); PageSize = $PageSize }
    if ($Workload -ne 'All') { $query.Workload = $Workload }
    if ($Confidence -ne 'All') {
        if ($TagType -ne 'SensitiveInformationType') { throw 'The confidence filter is only available for SITs.' }
        $query.ConfidenceLevel = $Confidence
    }
    if (-not [string]::IsNullOrWhiteSpace($SiteUrl)) {
        $uri = $null
        if ($Workload -notin @('SPO', 'ODB') -or
            -not [uri]::TryCreate($SiteUrl.Trim(), [UriKind]::Absolute, [ref]$uri) -or
            $uri.Scheme -ne 'https' -or $uri.Host -notmatch '\.sharepoint\.com$' -or
            $uri.UserInfo -or $uri.Query -or $uri.Fragment) {
            throw 'Site URL requires SPO/ODB and a commercial SharePoint HTTPS URL without credentials, query, or fragment.'
        }
        $query.SiteUrl = $uri.AbsoluteUri.TrimEnd('/')
    }
    if (-not [string]::IsNullOrWhiteSpace($UserPrincipalName)) {
        if ($Workload -notin @('EXO', 'Teams') -or $UserPrincipalName.Trim() -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
            throw 'The UPN filter requires EXO/Teams and a full UPN address.'
        }
        $query.UserPrincipalName = $UserPrincipalName.Trim()
    }
    return $query
}

function ConvertTo-ExplorerPage {
    param([object[]]$Response)
    if ($Response.Count -eq 0) { throw 'Empty Purview response: pagination summary is missing.' }
    $header = $Response[0]
    $more = $false
    $count = 0
    $total = 0L
    if (-not [bool]::TryParse([string](Get-ExplorerField $header 'MorePagesAvailable'), [ref]$more) -or
        -not [int]::TryParse([string](Get-ExplorerField $header 'RecordsReturned'), [ref]$count) -or $count -lt 0 -or
        -not [long]::TryParse([string](Get-ExplorerField $header 'TotalCount'), [ref]$total) -or $total -lt 0) {
        throw 'Unrecognized Purview schema: expected MorePagesAvailable, RecordsReturned and TotalCount.'
    }
    if ($Response.Count -ne ($count + 1)) {
        throw "Inconsistent response: $count records declared, $($Response.Count - 1) received. No page saved."
    }
    $cookie = [string](Get-ExplorerField $header 'PageCookie')
    if ($more -and [string]::IsNullOrWhiteSpace($cookie)) { throw 'Purview declares more pages but returns no PageCookie.' }
    $records = @()
    if ($count -gt 0) {
        $records = @($Response[1..$count])
        foreach ($record in $records) {
            if ($null -eq $record -or $record -is [string] -or $record.GetType().IsPrimitive) {
                throw 'Unrecognized Purview record schema. Expected one object per record.'
            }
        }
    }
    return [pscustomobject]@{
        TotalCount = $total; MorePagesAvailable = $more; RecordsReturned = $count
        PageCookie = $cookie; Records = $records
    }
}

function Get-ExplorerCatalog {
    param([string]$ConnectionId, [guid]$TenantId, [scriptblock]$Log = { param($message) Write-Verbose $message })
    $items = [Collections.Generic.List[object]]::new()
    $sections = [Collections.Generic.List[object]]::new()
    foreach ($definition in @(
        @{ Type = 'SensitiveInformationType'; Command = 'Get-DlpSensitiveInformationType' },
        @{ Type = 'Sensitivity'; Command = 'Get-Label' },
        @{ Type = 'Retention'; Command = 'Get-ComplianceTag' },
        @{ Type = 'RetentionPolicy'; Command = 'Get-RetentionCompliancePolicy' }
    )) {
        Assert-ExplorerConnection $ConnectionId $TenantId
        try {
            $raw = @(& $definition.Command -ErrorAction Stop)
            foreach ($entry in $raw) {
                $name = [string](Get-ExplorerField $entry 'Name')
                if (-not $name) { throw "$($definition.Command): object without Name." }
                $display = [string](Get-ExplorerField $entry 'DisplayName')
                if (-not $display) { $display = $name }
                $identity = [string](Get-ExplorerField $entry 'Identity')
                $items.Add([pscustomobject]@{
                    Type = $definition.Type; Name = $name; DisplayName = $display
                    Identity = $identity; Description = [string](Get-ExplorerField $entry 'Description')
                    Source = $definition.Command; Raw = $entry
                })
            }
            $sections.Add([pscustomobject]@{ Type = $definition.Type; Status = 'Read'; Count = $raw.Count; Error = '' })
            & $Log "$($definition.Type): $($raw.Count) items read."
        }
        catch {
            # A failed section is not an empty catalog.
            for ($i = $items.Count - 1; $i -ge 0; $i--) {
                if ($items[$i].Type -eq $definition.Type) { $items.RemoveAt($i) }
            }
            $sections.Add([pscustomobject]@{ Type = $definition.Type; Status = 'Failed'; Count = $null; Error = $_.Exception.Message })
            & $Log "ERROR $($definition.Type): $($_.Exception.Message)"
        }
    }
    $sections.Add([pscustomobject]@{
        Type = 'TrainableClassifier'; Status = 'Manual'; Count = $null
        Error = 'Automatic enumeration not implemented: enter the exact name from the portal to export matches.'
    })
    return [pscustomobject]@{
        SchemaVersion = 1; TenantId = $TenantId.ToString(); CreatedUtc = [datetime]::UtcNow.ToString('o')
        Sections = $sections.ToArray(); Items = $items.ToArray()
    }
}

function New-ExplorerExport {
    param([string]$ParentDirectory, [guid]$TenantId, [System.Collections.IDictionary]$Query)
    if ($TenantId -eq [guid]::Empty) { throw 'Empty Tenant ID.' }
    if (-not (Test-Path -LiteralPath $ParentDirectory -PathType Container)) { throw 'The destination folder does not exist.' }
    $name = 'MPIUG-DataExplorer-{0}-{1}' -f [datetime]::UtcNow.ToString('yyyyMMdd-HHmmss'), [guid]::NewGuid().ToString('N').Substring(0, 8)
    $directory = Join-Path $ParentDirectory $name
    $null = New-Item -ItemType Directory -Path $directory -ErrorAction Stop
    $null = New-Item -ItemType Directory -Path (Join-Path $directory 'pages') -ErrorAction Stop
    Write-ExplorerJson (Join-Path $directory 'manifest.json') ([ordered]@{
        SchemaVersion = 1; TenantId = $TenantId.ToString(); Cloud = 'Commercial'
        CreatedUtc = [datetime]::UtcNow.ToString('o'); Query = $Query; Status = 'Pending'; Error = ''
    })
    return $directory
}

function Get-ExplorerExportState {
    param([string]$Directory)
    $manifest = Read-ExplorerJson (Join-Path $Directory 'manifest.json')
    if ((Get-ExplorerField $manifest 'SchemaVersion') -ne 1 -or
        (Get-ExplorerField $manifest 'Cloud') -ne 'Commercial') { throw 'Unsupported manifest format.' }
    $tenant = [guid]::Empty
    if (-not [guid]::TryParse([string]$manifest.TenantId, [ref]$tenant) -or $tenant -eq [guid]::Empty) {
        throw 'Invalid Tenant ID in manifest.'
    }
    $queryObject = $manifest.Query
    $options = @{
        TagType = [string](Get-ExplorerField $queryObject 'TagType')
        TagName = [string](Get-ExplorerField $queryObject 'TagName')
        PageSize = Get-ExplorerField $queryObject 'PageSize'
    }
    foreach ($key in @('Workload', 'SiteUrl', 'UserPrincipalName')) {
        $value = Get-ExplorerField $queryObject $key
        if ($null -ne $value) { $options[$key] = $value }
    }
    if (Get-ExplorerField $queryObject 'ConfidenceLevel') { $options.Confidence = $queryObject.ConfidenceLevel }
    $query = New-ExplorerQuery @options
    if (@($queryObject.PSObject.Properties).Count -ne $query.Count) { throw 'Unexpected parameters in manifest.' }
    $files = @(Get-ChildItem -LiteralPath (Join-Path $Directory 'pages') -Filter 'page-*.json' -File -ErrorAction Stop | Sort-Object Name)
    $cookie = ''
    $more = $true
    $count = 0L
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $index = 0
    foreach ($file in $files) {
        $page = Read-ExplorerJson $file.FullName
        $expectedName = 'page-{0:D8}.json' -f ($index + 1)
        if (-not $more -or $file.Name -ne $expectedName -or $page.Index -ne ($index + 1) -or
            [string]$page.RequestCookie -cne $cookie) { throw "Inconsistent page chain: $($file.Name)." }
        $validated = ConvertTo-ExplorerPage (@($page.Header) + @($page.Records))
        $cookie = $validated.PageCookie
        $more = $validated.MorePagesAvailable
        if ($more -and -not $seen.Add($cookie)) { throw 'Repeated PageCookie in saved pages.' }
        $count += $validated.RecordsReturned
        $index++
    }
    return [pscustomobject]@{
        Manifest = $manifest; Query = $query; Files = $files; PageCount = $index
        RecordCount = $count; NextCookie = $cookie; MorePages = $more; SeenCookies = $seen
    }
}

function Invoke-ExplorerExport {
    param(
        [string]$Directory, [string]$ConnectionId, [guid]$TenantId,
        [ValidateRange(1, 100000)][int]$MaxPages = 100,
        [ValidateRange(0, 5)][int]$MaxRetries = 3,
        [scriptblock]$Log = { param($message) Write-Verbose $message },
        [scriptblock]$ShouldStop = { $false }
    )
    $state = Get-ExplorerExportState $Directory
    if ([string]$state.Manifest.TenantId -ne $TenantId.ToString()) { throw 'This export belongs to another tenant.' }
    Assert-ExplorerConnection $ConnectionId $TenantId
    $manifestPath = Join-Path $Directory 'manifest.json'
    try {
        $state.Manifest.Status = 'Running'; $state.Manifest.Error = ''
        Write-ExplorerJson $manifestPath $state.Manifest
        $pagesThisRun = 0
        while ($state.MorePages -and $pagesThisRun -lt $MaxPages) {
            if (& $ShouldStop) { break }
            Assert-ExplorerConnection $ConnectionId $TenantId
            $parameters = @{}
            foreach ($key in $state.Query.Keys) { $parameters[$key] = $state.Query[$key] }
            if ($state.NextCookie) { $parameters.PageCookie = $state.NextCookie }
            $attempt = 0
            while ($true) {
                try {
                    $response = @(Export-ContentExplorerData @parameters -ErrorAction Stop)
                    break
                }
                catch {
                    if ($attempt -ge $MaxRetries -or $_.Exception.Message -notmatch '(?i)\b429\b|\b503\b|throttl|TooManyRequests|server busy|temporarily unavailable') { throw }
                    $seconds = [int][math]::Pow(2, $attempt + 1)
                    & $Log "Service temporarily busy: retrying in $seconds seconds ($($attempt + 1)/$MaxRetries)."
                    Start-Sleep -Seconds $seconds
                    $attempt++
                    Assert-ExplorerConnection $ConnectionId $TenantId
                }
            }
            $page = ConvertTo-ExplorerPage $response
            if ($page.MorePagesAvailable -and -not $state.SeenCookies.Add($page.PageCookie)) {
                throw 'Repeated PageCookie from the service: export stopped to avoid duplicates and loops.'
            }
            $index = $state.PageCount + 1
            $path = Join-Path (Join-Path $Directory 'pages') ('page-{0:D8}.json' -f $index)
            if (Test-Path -LiteralPath $path) { throw "Page already exists: $path. It will not be overwritten." }
            Write-ExplorerJson $path ([ordered]@{
                Index = $index; RetrievedUtc = [datetime]::UtcNow.ToString('o'); RequestCookie = $state.NextCookie
                Header = [ordered]@{
                    TotalCount = $page.TotalCount; MorePagesAvailable = $page.MorePagesAvailable
                    RecordsReturned = $page.RecordsReturned; PageCookie = $page.PageCookie
                }
                Records = @($page.Records)
            })
            $state.PageCount = $index; $state.RecordCount += $page.RecordsReturned
            $state.NextCookie = $page.PageCookie; $state.MorePages = $page.MorePagesAvailable
            $pagesThisRun++
            & $Log "Page $index saved: $($page.RecordsReturned) records; read $($state.RecordCount); service-declared total $($page.TotalCount)."
        }
        $state.Manifest.Status = 'Complete'
        if ($state.MorePages) { $state.Manifest.Status = 'Paused' }
        if ($state.MorePages -and (& $ShouldStop)) { $state.Manifest.Status = 'Cancelled' }
        Write-ExplorerJson $manifestPath $state.Manifest
        return $state.Manifest.Status
    }
    catch {
        $original = $_
        $state.Manifest.Status = 'Failed'; $state.Manifest.Error = $_.Exception.Message
        try { Write-ExplorerJson $manifestPath $state.Manifest }
        catch { & $Log "ERROR while also saving the state: $($_.Exception.Message)" }
        throw $original
    }
}

function Get-ExplorerText {
    param($Record, [string[]]$Aliases)
    foreach ($alias in $Aliases) {
        foreach ($property in $Record.PSObject.Properties) {
            if (($property.Name -replace '[ _-]', '') -ieq ($alias -replace '[ _-]', '') -and
                $null -ne $property.Value -and [string]$property.Value -ne '') { return [string]$property.Value }
        }
    }
    return ''
}

function ConvertTo-ExplorerRow {
    param($Record, $Query, [string]$TenantId, [int]$Page)
    $site = Get-ExplorerText $Record @('SiteUrl')
    $upn = Get-ExplorerText $Record @('UserPrincipalName', 'UPN')
    $source = Get-ExplorerText $Record @('FileSourceUrl')
    $location = Get-ExplorerText $Record @('Location')
    $locationWorkload = switch -Regex ($location.Trim()) {
        '^(SPO|SharePoint|SharePoint Online)$' { 'SPO'; break }
        '^(ODB|OneDrive|OneDrive for Business)$' { 'ODB'; break }
        '^(EXO|Exchange|Exchange Online)$' { 'EXO'; break }
        '^(Teams|Microsoft Teams)$' { 'Teams'; break }
        '^(Copilot|Microsoft Copilot)$' { 'Copilot'; break }
    }
    $repository = 'Not exposed by the service'
    $kind = 'Unknown'
    if ($site) { $repository = $site; $kind = 'SiteUrl' }
    elseif ($upn) { $repository = $upn; $kind = 'UserPrincipalName' }
    elseif ($source) { $repository = $source; $kind = 'Origin reported by Purview' }
    elseif (Get-ExplorerField $Query 'SiteUrl') { $repository = [string]$Query.SiteUrl; $kind = 'SiteUrl' }
    elseif (Get-ExplorerField $Query 'UserPrincipalName') { $repository = [string]$Query.UserPrincipalName; $kind = 'UserPrincipalName' }
    else {
        $position = Get-ExplorerText $Record @('SiteName')
        if (-not $position -and -not $locationWorkload) { $position = $location }
        if ($position) { $repository = $position; $kind = 'Location reported by Purview (detail not available)' }
    }
    $workload = Get-ExplorerText $Record @('Workload')
    if (-not $workload -and $locationWorkload) { $workload = $locationWorkload }
    if (-not $workload) { $workload = [string](Get-ExplorerField $Query 'Workload') }
    if (-not $workload) { $workload = 'Not exposed' }
    if ($script:ExplorerWorkloadNames.ContainsKey($workload)) { $workload = $script:ExplorerWorkloadNames[$workload] }
    return [pscustomobject][ordered]@{
        TenantId = $TenantId; TagType = [string]$Query.TagType; TagName = [string]$Query.TagName
        Workload = $workload; RepositoryKind = $kind; Repository = $repository
        ItemName = Get-ExplorerText $Record @('FileName', 'ItemName', 'Name', 'Subject')
        ItemUrl = Get-ExplorerText $Record @('FileUrl', 'ItemUrl', 'Url', 'Path')
        ItemId = Get-ExplorerText $Record @('ItemId', 'FileId', 'Id', 'Identity')
        Confidence = Get-ExplorerText $Record @('ConfidenceLevel', 'Confidence')
        Page = $Page
    }
}

function ConvertTo-ExplorerCsvCell {
    param($Value)
    $text = [string]$Value
    # Quoting alone does not stop spreadsheet formula execution.
    if ($text -match '^[\s\x00-\x20]*[=+@-]' -or $text -match '^[\t\r\n]') { $text = "'" + $text }
    return '"' + $text.Replace('"', '""') + '"'
}

function Write-ExplorerCsv {
    param([string]$Path, [object[]]$Rows, [string[]]$Columns)
    $writer = [IO.StreamWriter]::new($Path, $false, [Text.UTF8Encoding]::new($true))
    try {
        $writer.WriteLine((@($Columns | ForEach-Object { ConvertTo-ExplorerCsvCell $_ }) -join ';'))
        foreach ($row in $Rows) {
            $writer.WriteLine((@($Columns | ForEach-Object { ConvertTo-ExplorerCsvCell (Get-ExplorerField $row $_) }) -join ';'))
        }
    }
    finally { $writer.Dispose() }
}

function Write-ExplorerCatalog {
    param([string]$Directory, $Catalog)
    Write-ExplorerJson (Join-Path $Directory 'catalog.json') $Catalog
    Write-ExplorerCsv (Join-Path $Directory 'catalog.csv') @($Catalog.Items) @('Type', 'Name', 'DisplayName', 'Identity', 'Description', 'Source')
    Write-ExplorerCsv (Join-Path $Directory 'catalog-status.csv') @($Catalog.Sections) @('Type', 'Status', 'Count', 'Error')
}

$script:ExplorerSummaryWorkloads = [ordered]@{ SPO = 'SharePoint'; ODB = 'OneDrive'; EXO = 'Exchange Online'; Teams = 'Teams' }
$script:ExplorerLabelAliases = @('SensitivityLabel', 'SensitivityLabelName', 'SensitivityLabelDisplayName', 'Label', 'LabelName')

function Format-ExplorerPercent {
    param([long]$Part, [long]$Whole)
    if ($Whole -le 0) { return '0%' }
    return ([math]::Round(100.0 * $Part / $Whole, 1)).ToString('0.#', [Globalization.CultureInfo]::InvariantCulture) + '%'
}

function ConvertTo-ExplorerSummaryRow {
    param(
        [string]$SitName,
        [System.Collections.IDictionary]$WorkloadCounts,
        [System.Collections.IDictionary]$LabelCounts,
        [string]$ErrorText = ''
    )
    $total = 0L
    foreach ($key in $script:ExplorerSummaryWorkloads.Keys) { $total += [long]$WorkloadCounts[$key] }
    $workloadText = @(foreach ($key in $script:ExplorerSummaryWorkloads.Keys) {
        '{0} {1}' -f (Format-ExplorerPercent ([long]$WorkloadCounts[$key]) $total), $script:ExplorerWorkloadNames[$key]
    }) -join ', '
    $labelTotal = 0L
    foreach ($key in $LabelCounts.Keys) { $labelTotal += [long]$LabelCounts[$key] }
    # 'none' is listed last so that real labels lead the text.
    $ordered = @($LabelCounts.Keys | Where-Object { $_ -ne 'none' -and [long]$LabelCounts[$_] -gt 0 } |
        Sort-Object @{ Expression = { [long]$LabelCounts[$_] }; Descending = $true }, @{ Expression = { $_ } })
    if ($LabelCounts.Contains('none') -and [long]$LabelCounts['none'] -gt 0) { $ordered += 'none' }
    $labelText = @(foreach ($key in $ordered) { '{0} {1}' -f (Format-ExplorerPercent ([long]$LabelCounts[$key]) $labelTotal), $key }) -join ', '
    $percentages = [ordered]@{}
    foreach ($key in $script:ExplorerSummaryWorkloads.Keys) { $percentages[$key] = Format-ExplorerPercent ([long]$WorkloadCounts[$key]) $total }
    $labelPercentages = [ordered]@{}
    foreach ($key in $ordered) { $labelPercentages[$key] = Format-ExplorerPercent ([long]$LabelCounts[$key]) $labelTotal }
    $workloadLines = @(foreach ($key in $script:ExplorerSummaryWorkloads.Keys) {
        '{0}: {1} ({2})' -f $script:ExplorerWorkloadNames[$key], $percentages[$key], [long]$WorkloadCounts[$key]
    })
    $labelLines = @(foreach ($key in $ordered) { '{0}: {1} ({2})' -f $key, $labelPercentages[$key], [long]$LabelCounts[$key] })
    return [pscustomobject][ordered]@{
        SitName = $SitName; SitDetailLines = (@("$total files") + $workloadLines) -join [Environment]::NewLine
        LabelsDetailLines = (@("$labelTotal labels") + $labelLines) -join [Environment]::NewLine; TotalItems = $total; WorkloadCounts = $WorkloadCounts; WorkloadPercent = $percentages
        LabelItems = $labelTotal; LabelCounts = $LabelCounts; LabelPercent = $labelPercentages
        SitDetail = "$total files - $workloadText"; LabelsDetail = "$labelTotal labels - $labelText"; Error = $ErrorText
    }
}

function Invoke-ExplorerContentQuery {
    param([System.Collections.IDictionary]$Query, [string]$ConnectionId, [guid]$TenantId, [int]$MaxRetries = 3, [scriptblock]$Log = { param($message) Write-Verbose $message })
    $Parameters = @{}
    foreach ($key in $Query.Keys) { $Parameters[$key] = $Query[$key] }
    $attempt = 0
    while ($true) {
        try { return ConvertTo-ExplorerPage @(Export-ContentExplorerData @Parameters -ErrorAction Stop) }
        catch {
            if ($attempt -ge $MaxRetries -or $_.Exception.Message -notmatch '(?i)\b429\b|\b503\b|throttl|TooManyRequests|server busy|temporarily unavailable') { throw }
            $seconds = [int][math]::Pow(2, $attempt + 1)
            & $Log "Service temporarily busy: retrying in $seconds seconds ($($attempt + 1)/$MaxRetries)."
            Start-Sleep -Seconds $seconds
            $attempt++
            Assert-ExplorerConnection $ConnectionId $TenantId
        }
    }
}

function Get-ExplorerInformationProtectionSummary {
    param(
        [string]$ConnectionId, [guid]$TenantId, $Catalog, [string]$Mail, [string[]]$SitNames,
        [ValidateRange(1, 100000)][int]$MaxPagesPerSit = 3,
        [ValidateRange(1, 10000)][int]$PageSize = 1000,
        [scriptblock]$Log = { param($message) Write-Verbose $message },
        [scriptblock]$ShouldStop = { $false }
    )
    $sections = @($Catalog.Sections | Where-Object { $_.Type -eq 'SensitiveInformationType' })
    if ($sections.Count -eq 0 -or $sections[0].Status -ne 'Read') { throw 'The SIT catalog is not available: summary not generated.' }
    if (@($SitNames).Count -eq 0) { throw 'Select at least one Sensitive Information Type.' }
    $sits = @($Catalog.Items | Where-Object { $_.Type -eq 'SensitiveInformationType' -and $_.Name -in $SitNames } | Sort-Object DisplayName)
    # Records may carry the label GUID: resolve every known identifier to the display name.
    $labelLookup = @{}
    foreach ($item in @($Catalog.Items | Where-Object { $_.Type -eq 'Sensitivity' })) {
        $display = [string]$item.DisplayName
        $raw = Get-ExplorerField $item 'Raw'
        $parent = if ($null -ne $raw) { (Get-ExplorerText $raw @('ParentLabelDisplayName')).Trim() } else { '' }
        if ($parent -and $parent -ne $display) { $display = "$parent / $display" }
        foreach ($id in @((Get-ExplorerField $item 'Name'), (Get-ExplorerField $item 'Identity'), $(if ($null -ne $raw) { Get-ExplorerText $raw @('Guid', 'ImmutableId', 'Id') }))) {
            if ([string]$id) { $labelLookup[([string]$id).Trim().ToLowerInvariant()] = $display }
        }
    }
    $labelCatalog = @($labelLookup.Values | Sort-Object -Unique)
    $rows = [Collections.Generic.List[object]]::new()
    $stopped = $false
    foreach ($sit in $sits) {
        if (& $ShouldStop) { $stopped = $true; break }
        Assert-ExplorerConnection $ConnectionId $TenantId
        $workloadCounts = [ordered]@{}; $labelCounts = [ordered]@{ none = 0L }
        foreach ($label in $labelCatalog) { $labelCounts[$label] = 0L }
        $errors = [Collections.Generic.List[string]]::new()
        foreach ($workload in $script:ExplorerSummaryWorkloads.Keys) {
            $workloadCounts[$workload] = 0L
            try {
                $query = New-ExplorerQuery -TagType SensitiveInformationType -TagName $sit.Name -Workload $workload -PageSize 1
                $workloadCounts[$workload] = [long](Invoke-ExplorerContentQuery $query $ConnectionId $TenantId -Log $Log).TotalCount
            }
            catch { $errors.Add("${workload}: $($_.Exception.Message)") }
        }
        try {
            $query = New-ExplorerQuery -TagType SensitiveInformationType -TagName $sit.Name -PageSize $PageSize
            $pagesRead = 0
            do {
                if ($pagesRead -gt 0 -and (& $ShouldStop)) { $stopped = $true; break }
                $page = Invoke-ExplorerContentQuery $query $ConnectionId $TenantId -Log $Log
                foreach ($record in $page.Records) {
                    $label = (Get-ExplorerText $record $script:ExplorerLabelAliases).Trim()
                    if (-not $label) { $label = 'none' }
                    elseif ($labelLookup.ContainsKey($label.ToLowerInvariant())) { $label = $labelLookup[$label.ToLowerInvariant()] }
                    $known = @($labelCounts.Keys | Where-Object { $_ -ieq $label })
                    if ($known.Count -gt 0) { $label = $known[0] } elseif (-not $labelCounts.Contains($label)) { $labelCounts[$label] = 0L }
                    $labelCounts[$label] = [long]$labelCounts[$label] + 1
                }
                $pagesRead++
                $query.PageCookie = $page.PageCookie
            } while ($page.MorePagesAvailable -and $pagesRead -lt $MaxPagesPerSit)
        }
        catch { $errors.Add("Labels: $($_.Exception.Message)") }
        $row = ConvertTo-ExplorerSummaryRow $sit.DisplayName $workloadCounts $labelCounts ($errors -join ' | ')
        $rows.Add($row)
        & $Log "SIT '$($sit.DisplayName)': $($row.TotalItems) items."
        if ($stopped) { break }
    }
    $status = 'Complete'
    if ($stopped) { $status = 'Cancelled' }
    elseif (@($rows | Where-Object { $_.Error }).Count -gt 0) { $status = 'Partial' }
    return [pscustomobject]@{
        SchemaVersion = 1; Mail = $Mail; TenantId = $TenantId.ToString(); CreatedUtc = [datetime]::UtcNow.ToString('o')
        Status = $status; SitsInCatalog = $sits.Count; Rows = $rows.ToArray()
        Notes = @(
            'Item totals and workload percentages use the TotalCount declared by Purview for each workload (SPO, ODB, EXO, Teams).'
            "Label percentages are computed on the records actually read (at most $MaxPagesPerSit pages of $PageSize per SIT) and can differ from the full population."
            'none = records for which Purview exposes no sensitivity label field value.'
            'Classification records, NOT unique documents. Counts may change while reading.'
        )
    }
}

function Write-ExplorerSummary {
    param([string]$Directory, $Summary)
    Write-ExplorerJson (Join-Path $Directory 'summary-information-protection.json') $Summary
    $csvRows = @($Summary.Rows | ForEach-Object {
        [pscustomobject]@{ SitName = $_.SitName; SitDetail = $_.SitDetail; LabelsDetail = $_.LabelsDetail; Error = $_.Error }
    })
    Write-ExplorerCsv (Join-Path $Directory 'summary-information-protection.csv') $csvRows @('SitName', 'SitDetail', 'LabelsDetail', 'Error')
    $encode = { param($value) [Net.WebUtility]::HtmlEncode([string]$value) }
    $html = [Text.StringBuilder]::new()
    $null = $html.Append('<!doctype html><html lang="en"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src ''none''; style-src ''unsafe-inline''"><title>Summary Information Protection</title><style>body{font:15px system-ui;margin:32px}table{border-collapse:collapse;width:100%}th,td{text-align:left;padding:8px;border-bottom:1px solid #ddd}</style></head><body><h1>Summary Information Protection</h1>')
    $null = $html.Append('<p>Mail: ').Append((& $encode $Summary.Mail)).Append('<br>Tenant: ').Append((& $encode $Summary.TenantId)).Append('<br>Status: ').Append((& $encode $Summary.Status)).Append('</p>')
    $null = $html.Append('<table><thead><tr><th>Sit Name</th><th>Sit Detail</th><th>Labels Detail</th></tr></thead><tbody>')
    foreach ($row in $Summary.Rows) {
        $null = $html.Append('<tr><td>').Append((& $encode $row.SitName)).Append('</td><td>').Append((& $encode $row.SitDetail)).Append('</td><td>').Append((& $encode $row.LabelsDetail)).Append('</td></tr>')
    }
    $null = $html.Append('</tbody></table><ul>')
    foreach ($note in $Summary.Notes) { $null = $html.Append('<li>').Append((& $encode $note)).Append('</li>') }
    $null = $html.Append('</ul></body></html>')
    [IO.File]::WriteAllText((Join-Path $Directory 'summary-information-protection.html'), $html.ToString(), [Text.UTF8Encoding]::new($false))
}

function New-ExplorerReport {
    param([string]$Directory)
    $state = Get-ExplorerExportState $Directory
    $columns = @('TenantId', 'TagType', 'TagName', 'Workload', 'RepositoryKind', 'Repository', 'ItemName', 'ItemUrl', 'ItemId', 'Confidence', 'Page')
    $repositories = @{}
    $missing = 0L
    $count = 0L
    $totals = [Collections.Generic.List[long]]::new()
    $csvPath = Join-Path $Directory 'items.csv'
    $writer = [IO.StreamWriter]::new("$csvPath.pending", $false, [Text.UTF8Encoding]::new($true))
    try {
        $writer.WriteLine((@($columns | ForEach-Object { ConvertTo-ExplorerCsvCell $_ }) -join ';'))
        foreach ($file in $state.Files) {
            $page = Read-ExplorerJson $file.FullName
            $totals.Add([long]$page.Header.TotalCount)
            foreach ($record in @($page.Records)) {
                $row = ConvertTo-ExplorerRow $record $state.Manifest.Query $state.Manifest.TenantId $page.Index
                $writer.WriteLine((@($columns | ForEach-Object { ConvertTo-ExplorerCsvCell (Get-ExplorerField $row $_) }) -join ';'))
                $key = ConvertTo-Json -InputObject @($row.Workload, $row.RepositoryKind, $row.Repository) -Compress
                if (-not $repositories.ContainsKey($key)) {
                    $repositories[$key] = [pscustomobject]@{
                        Workload = $row.Workload; Kind = $row.RepositoryKind; Repository = $row.Repository; Records = 0L
                    }
                }
                $repositories[$key].Records++
                if ($row.RepositoryKind -eq 'Unknown') { $missing++ }
                $count++
            }
        }
    }
    finally { $writer.Dispose() }
    Move-Item -LiteralPath "$csvPath.pending" -Destination $csvPath -Force -ErrorAction Stop
    $repoRows = @($repositories.Values | Sort-Object Records -Descending)
    $status = 'Partial'
    if ($state.PageCount -gt 0 -and -not $state.MorePages) { $status = 'Complete' }
    $summary = [pscustomobject]@{
        SchemaVersion = 1; TenantId = $state.Manifest.TenantId; Query = $state.Manifest.Query
        CreatedUtc = [datetime]::UtcNow.ToString('o'); ExportStartedUtc = $state.Manifest.CreatedUtc
        Status = $status; LastRunStatus = $state.Manifest.Status; LastError = $state.Manifest.Error
        Pages = $state.PageCount; Records = $count; MissingRepository = $missing
        ServiceTotals = @($totals | Select-Object -Unique); Repositories = $repoRows
        Notes = @(
            'Classification records, NOT unique documents and NOT a complete Microsoft 365 inventory.'
            'Only metadata returned by Purview; no document content is downloaded.'
            'Location may indicate the workload (SPO, ODB, EXO, Teams, Copilot), not the repository. FileSourceUrl identifies the origin reported by Purview.'
            'Location reported by Purview (detail not available): generic reference returned without a site, UPN or FileSourceUrl. Not exposed does not mean absence of data.'
            'Counts may change while reading; pagination does not guarantee an atomic snapshot.'
            'No bypass of RBAC, administrative units, licenses, indexing delays or service limits.'
        )
    }
    Write-ExplorerCsv (Join-Path $Directory 'repositories.csv') $repoRows @('Workload', 'Kind', 'Repository', 'Records')
    Write-ExplorerJson (Join-Path $Directory 'report.json') $summary
    $html = [Text.StringBuilder]::new()
    $null = $html.Append(@'
<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">
<title>MPIUG - Data Explorer - Report</title><style>
body{font:15px system-ui;margin:32px;background:#f4f6fa;color:#17233a}
main{max-width:1400px;margin:auto}section{background:white;border-radius:10px;padding:20px;margin:18px 0}
table{border-collapse:collapse;width:100%}th,td{text-align:left;padding:10px;border-bottom:1px solid #ddd;overflow-wrap:anywhere}
.table-scroll{overflow-x:auto}#items{min-width:1600px}
input{padding:10px;width:90%;max-width:600px}strong{color:#8b3200}.meta{white-space:pre-wrap}
</style></head><body><main><h1>MPIUG - Data Explorer</h1>
'@)
    $encode = { param($value) [Net.WebUtility]::HtmlEncode([string]$value) }
    $null = $html.Append('<section class="meta">')
    foreach ($line in @(
        "Tenant: $($summary.TenantId)", "Classifier: $($summary.Query.TagType) / $($summary.Query.TagName)",
        "Data status: $status | Last run: $($summary.LastRunStatus)",
        "Generated UTC: $($summary.CreatedUtc) | Export started UTC: $($summary.ExportStartedUtc)",
        "Pages: $($summary.Pages) | Exported records: $count | Repository not exposed: $missing",
        "Totals declared by the service: $($summary.ServiceTotals -join ', ')",
        "Last error: $($summary.LastError)",
        ('Query: ' + (ConvertTo-Json -InputObject $summary.Query -Compress))
    )) { $null = $html.Append((& $encode $line)).Append("`n") }
    $null = $html.Append('</section><section><strong>Coverage and limits</strong><ul>')
    foreach ($note in $summary.Notes) { $null = $html.Append('<li>').Append((& $encode $note)).Append('</li>') }
    $null = $html.Append('</ul><p>The tables below correspond to repositories.csv (groups) and items.csv (individual records). Originals and cursors: pages. Summary: report.json.</p></section>')
    $null = $html.Append('<section><h2>Detected repositories</h2><input id="repository-filter" aria-label="Filter repositories" placeholder="Filter workload, URL, UPN..."><p id="repository-count"></p><table id="repositories"><thead><tr><th>Workload</th><th>Reference type</th><th>Repository</th><th>Records</th></tr></thead><tbody>')
    foreach ($repo in $repoRows) {
        $null = $html.Append('<tr>')
        foreach ($value in @($repo.Workload, $repo.Kind, $repo.Repository, $repo.Records)) {
            $null = $html.Append('<td>').Append((& $encode $value)).Append('</td>')
        }
        $null = $html.Append('</tr>')
    }
    $null = $html.Append('</tbody></table></section><section><h2>Record details</h2><p>Same columns and records as items.csv, with no exclusions. CSVs prefix possible formula characters with an apostrophe; here the original text is displayed safely.</p><input id="item-filter" aria-label="Filter records" placeholder="Filter file name, origin, workload, classifier..."><p id="item-count"></p><div class="table-scroll"><table id="items"><thead><tr>')
    foreach ($column in $columns) { $null = $html.Append('<th>').Append((& $encode $column)).Append('</th>') }
    $null = $html.Append('</tr></thead><tbody>')
    $htmlPath = Join-Path $Directory 'report.html'
    $htmlWriter = [IO.StreamWriter]::new("$htmlPath.pending", $false, [Text.UTF8Encoding]::new($false))
    try {
        $htmlWriter.Write($html.ToString())
        foreach ($file in $state.Files) {
            $page = Read-ExplorerJson $file.FullName
            foreach ($record in @($page.Records)) {
                $row = ConvertTo-ExplorerRow $record $state.Manifest.Query $state.Manifest.TenantId $page.Index
                $htmlWriter.Write('<tr>')
                foreach ($column in $columns) {
                    $htmlWriter.Write('<td>' + (& $encode (Get-ExplorerField $row $column)) + '</td>')
                }
                $htmlWriter.Write('</tr>')
            }
        }
        $htmlWriter.Write(@'
</tbody></table></div></section></main><script>
function setupFilter(inputId,tableId,countId,unit){
const input=document.getElementById(inputId),rows=[...document.querySelectorAll('#'+tableId+' tbody tr')];
function filter(){let n=0;const q=input.value.toLocaleLowerCase();for(const r of rows){r.hidden=!r.textContent.toLocaleLowerCase().includes(q);if(!r.hidden)n++;}document.getElementById(countId).textContent=n+' '+unit+' shown of '+rows.length;}
input.addEventListener('input',filter);filter();
}
setupFilter('repository-filter','repositories','repository-count','groups');
setupFilter('item-filter','items','item-count','records');
</script></body></html>
'@)
    }
    finally { $htmlWriter.Dispose() }
    Move-Item -LiteralPath "$htmlPath.pending" -Destination $htmlPath -Force -ErrorAction Stop
    return $summary
}

