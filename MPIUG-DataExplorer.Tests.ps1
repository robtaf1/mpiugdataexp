$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\MPIUG-DataExplorer.Core.ps1"

function Get-ConnectionInformation { [CmdletBinding()]param() }
function Export-ContentExplorerData {
    [CmdletBinding()]
    param($TagType, $TagName, $PageSize, $Workload, $ConfidenceLevel, $SiteUrl, $UserPrincipalName, $PageCookie)
}
function Get-DlpSensitiveInformationType { [CmdletBinding()]param() }
function Get-Label { [CmdletBinding()]param() }
function Get-ComplianceTag { [CmdletBinding()]param() }
function Get-RetentionCompliancePolicy { [CmdletBinding()]param() }
function Disconnect-ExchangeOnline { [CmdletBinding(SupportsShouldProcess)]param() }
function Connect-IPPSSession {
    [CmdletBinding()]
    param($UserPrincipalName, $ShowBanner, $ConnectionUri, $AzureADAuthorizationEndpointUri, [switch]$DisableWAM)
}

function New-TestExplorerResponse {
    param([object[]]$Records = @(), [bool]$More = $false, [string]$Cookie = '', [long]$Total = 10)
    [pscustomobject]@{ TotalCount = $Total; RecordsReturned = $Records.Count; MorePagesAvailable = $More; PageCookie = $Cookie }
    foreach ($record in $Records) { $record }
}

function Read-TestExplorerHtmlTable {
    param([string]$Html, [string]$Id)
    $match = [regex]::Match($Html, '(?s)<table id="' + [regex]::Escape($Id) + '">(.*?)</table>')
    if (-not $match.Success) { throw "HTML table $Id is missing." }
    $table = $match.Groups[1].Value
    $headers = @([regex]::Matches($table, '(?s)<th>(.*?)</th>') | ForEach-Object { [Net.WebUtility]::HtmlDecode($_.Groups[1].Value) })
    $body = [regex]::Match($table, '(?s)<tbody>(.*?)</tbody>').Groups[1].Value
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($row in [regex]::Matches($body, '(?s)<tr>(.*?)</tr>')) {
        $cells = @([regex]::Matches($row.Groups[1].Value, '(?s)<td>(.*?)</td>') | ForEach-Object { [Net.WebUtility]::HtmlDecode($_.Groups[1].Value) })
        $rows.Add($cells)
    }
    return [pscustomobject]@{ Headers = $headers; Rows = $rows.ToArray() }
}

Describe 'Purview query and schema' {
    It 'keeps the exact tag and validates workload filters' {
        $query = New-ExplorerQuery -TagType SensitiveInformationType -TagName ' Test SIT ' -Workload SPO -SiteUrl 'https://example.sharepoint.com/sites/test/'
        $query.TagName | Should Be 'Test SIT'
        $query.SiteUrl | Should Be 'https://example.sharepoint.com/sites/test'
        $query.Contains('ConfidenceLevel') | Should Be $false
        { New-ExplorerQuery -TagType Sensitivity -TagName 'Label' -Confidence high } | Should Throw
        { New-ExplorerQuery -TagType Retention -TagName 'Label' -SiteUrl 'https://example.sharepoint.com/sites/test' } | Should Throw
        { New-ExplorerQuery -TagType SensitiveInformationType -TagName 'SIT' -Workload EXO -UserPrincipalName 'bad' } | Should Throw
        { New-ExplorerQuery -TagType SensitiveInformationType -TagName 'SIT' -Workload SPO -SiteUrl 'https://example.sharepoint.com.attacker.test/sites/a' } | Should Throw
        { New-ExplorerQuery -TagType SensitiveInformationType -TagName ' ' } | Should Throw
    }
    It 'handles zero records without generating phantom records' {
        $page = ConvertTo-ExplorerPage @(New-TestExplorerResponse -Total 0)
        $page.RecordsReturned | Should Be 0
        @($page.Records).Count | Should Be 0
        $page.MorePagesAvailable | Should Be $false
    }
    It 'does not interpret the string False as True' {
        $page = ConvertTo-ExplorerPage @([pscustomobject]@{ TotalCount = '0'; RecordsReturned = '0'; MorePagesAvailable = 'False'; PageCookie = '' })
        $page.MorePagesAvailable | Should Be $false
    }
    It 'rejects truncated responses, unknown schemas and missing cursors' {
        { ConvertTo-ExplorerPage @() } | Should Throw
        { ConvertTo-ExplorerPage @([pscustomobject]@{ RecordsReturned = 0 }) } | Should Throw
        { ConvertTo-ExplorerPage @([pscustomobject]@{ RecordsReturned = 1; TotalCount = 1; MorePagesAvailable = $false }) } | Should Throw
        { ConvertTo-ExplorerPage @(New-TestExplorerResponse -More $true) } | Should Throw
        { ConvertTo-ExplorerPage @(New-TestExplorerResponse -Records @('not an object')) } | Should Throw
    }
}

Describe 'Acquisition, resume and offline report' {
    BeforeEach {
        $script:tenant = [guid]'11111111-1111-1111-1111-111111111111'
        $script:query = New-ExplorerQuery -TagType SensitiveInformationType -TagName 'Test SIT' -Workload SPO
        $script:directory = New-ExplorerExport $TestDrive $script:tenant $script:query
        $script:calls = 0
        Mock Get-ConnectionInformation {
            [pscustomobject]@{ ConnectionId = 'owned'; TenantID = '11111111-1111-1111-1111-111111111111'; State = 'Connected'; IsEopSession = $true }
        }
        Mock Start-Sleep {}
        Mock Export-ContentExplorerData {
            $script:calls++
            if (-not $PageCookie) {
                New-TestExplorerResponse -Records @([pscustomobject]@{ SiteUrl = 'https://example.sharepoint.com/sites/a'; FileName = 'first.docx'; Extra = 'preserved' }) -More $true -Cookie 'cookie-1'
            }
            else {
                New-TestExplorerResponse -Records @([pscustomobject]@{ SiteUrl = 'https://example.sharepoint.com/sites/a'; FileName = 'second.docx' }) -Total 12
            }
        }
    }
    It 'reads all pages and preserves originals, variable totals and counts' {
        (Invoke-ExplorerExport $script:directory 'owned' $script:tenant) | Should Be 'Complete'
        $script:calls | Should Be 2
        $state = Get-ExplorerExportState $script:directory
        $state.RecordCount | Should Be 2
        $state.MorePages | Should Be $false
        $raw = Read-ExplorerJson $state.Files[0].FullName
        $raw.Records[0].Extra | Should Be 'preserved'
        $report = New-ExplorerReport $script:directory
        $report.Status | Should Be 'Complete'
        $report.Records | Should Be 2
        $report.Repositories[0].Records | Should Be 2
        $report.ServiceTotals.Count | Should Be 2
        @(Import-Csv -LiteralPath (Join-Path $script:directory 'items.csv') -Delimiter ';').Count | Should Be 2
        Test-Path -LiteralPath (Join-Path $script:directory 'report.html') | Should Be $true
    }
    It 'pauses at the limit and resumes without duplicating the first page' {
        (Invoke-ExplorerExport $script:directory 'owned' $script:tenant -MaxPages 1) | Should Be 'Paused'
        (New-ExplorerReport $script:directory).Status | Should Be 'Partial'
        (Invoke-ExplorerExport $script:directory 'owned' $script:tenant) | Should Be 'Complete'
        $script:calls | Should Be 2
        (Get-ExplorerExportState $script:directory).RecordCount | Should Be 2
        (Invoke-ExplorerExport $script:directory 'owned' $script:tenant) | Should Be 'Complete'
        $script:calls | Should Be 2
    }
    It 'resumes from confirmed pages even if the manifest status stayed Running' {
        $null = Invoke-ExplorerExport $script:directory 'owned' $script:tenant -MaxPages 1
        $manifestPath = Join-Path $script:directory 'manifest.json'
        $manifest = Read-ExplorerJson $manifestPath
        $manifest.Status = 'Running'; Write-ExplorerJson $manifestPath $manifest
        (Invoke-ExplorerExport $script:directory 'owned' $script:tenant) | Should Be 'Complete'
        $script:calls | Should Be 2
    }
    It 'keeps valid pages after an error and allows partial reports and resume' {
        Mock Export-ContentExplorerData {
            if ($PageCookie) { throw 'Access denied' }
            New-TestExplorerResponse -Records @([pscustomobject]@{ FileName = 'valid.docx' }) -More $true -Cookie 'cookie-1'
        }
        { Invoke-ExplorerExport $script:directory 'owned' $script:tenant } | Should Throw
        (Get-ExplorerExportState $script:directory).Manifest.Status | Should Be 'Failed'
        $report = New-ExplorerReport $script:directory
        $report.Status | Should Be 'Partial'
        $report.Records | Should Be 1
        $report.MissingRepository | Should Be 1
        $report.LastError | Should Match 'Access denied'
        Assert-MockCalled Export-ContentExplorerData -Times 2 -Exactly -Scope It
    }
    It 'prevents a cursor loop without saving the duplicate page' {
        Mock Export-ContentExplorerData {
            New-TestExplorerResponse -Records @([pscustomobject]@{ Name = 'a' }) -More $true -Cookie 'same'
        }
        { Invoke-ExplorerExport $script:directory 'owned' $script:tenant } | Should Throw
        (Get-ExplorerExportState $script:directory).PageCount | Should Be 1
    }
    It 'continues after an empty page if the service indicates more pages' {
        Mock Export-ContentExplorerData {
            if (-not $PageCookie) { New-TestExplorerResponse -More $true -Cookie 'empty-page' }
            else { New-TestExplorerResponse -Records @([pscustomobject]@{ Name = 'last' }) }
        }
        (Invoke-ExplorerExport $script:directory 'owned' $script:tenant) | Should Be 'Complete'
        $state = Get-ExplorerExportState $script:directory
        $state.PageCount | Should Be 2
        $state.RecordCount | Should Be 1
    }
    It 'detects a missing page before querying the service' {
        $null = Invoke-ExplorerExport $script:directory 'owned' $script:tenant
        Remove-Item -LiteralPath (Join-Path $script:directory 'pages\page-00000001.json')
        { Invoke-ExplorerExport $script:directory 'owned' $script:tenant } | Should Throw
        $script:calls | Should Be 2
    }
    It 'rejects wrong tenant and multiple connections before downloading' {
        { Invoke-ExplorerExport $script:directory 'owned' ([guid]'22222222-2222-2222-2222-222222222222') } | Should Throw
        Mock Get-ConnectionInformation {
            [pscustomobject]@{ ConnectionId = 'owned'; TenantID = '11111111-1111-1111-1111-111111111111'; State = 'Connected'; IsEopSession = $true }
            [pscustomobject]@{ ConnectionId = 'other'; TenantID = '11111111-1111-1111-1111-111111111111'; State = 'Connected'; IsEopSession = $true }
        }
        { Invoke-ExplorerExport $script:directory 'owned' $script:tenant } | Should Throw
        Assert-MockCalled Export-ContentExplorerData -Times 0 -Exactly -Scope It
    }
    It 'retries transient errors but not authorization errors' {
        Mock Export-ContentExplorerData {
            $script:calls++
            if ($script:calls -lt 3) { throw 'HTTP 429 TooManyRequests' }
            New-TestExplorerResponse -Total 0
        }
        (Invoke-ExplorerExport $script:directory 'owned' $script:tenant) | Should Be 'Complete'
        $script:calls | Should Be 3
        Assert-MockCalled Start-Sleep -Times 2 -Exactly -Scope It
    }
    It 'stops transient retries at the limit and keeps the Failed status' {
        Mock Export-ContentExplorerData { throw '503 temporarily unavailable' }
        { Invoke-ExplorerExport $script:directory 'owned' $script:tenant -MaxRetries 2 } | Should Throw
        Assert-MockCalled Export-ContentExplorerData -Times 3 -Exactly -Scope It
        (Get-ExplorerExportState $script:directory).Manifest.Status | Should Be 'Failed'
    }
    It 'honors stop between pages and does not report completion' {
        (Invoke-ExplorerExport $script:directory 'owned' $script:tenant -ShouldStop { $true }) | Should Be 'Cancelled'
        (New-ExplorerReport $script:directory).Status | Should Be 'Partial'
        Assert-MockCalled Export-ContentExplorerData -Times 0 -Exactly -Scope It
    }
    It 'creates valid empty reports when the service returns zero results' {
        Mock Export-ContentExplorerData { New-TestExplorerResponse -Total 0 }
        $null = Invoke-ExplorerExport $script:directory 'owned' $script:tenant
        $report = New-ExplorerReport $script:directory
        $report.Status | Should Be 'Complete'
        $report.Records | Should Be 0
        @($report.Repositories).Count | Should Be 0
        @(Import-Csv -LiteralPath (Join-Path $script:directory 'items.csv') -Delimiter ';').Count | Should Be 0
    }
    It 'neutralizes CSV formulas and HTML-escapes without altering original JSON' {
        Mock Export-ContentExplorerData {
            New-TestExplorerResponse -Records @([pscustomobject]@{ SiteUrl = '<script>alert(1)</script>'; FileName = '=HYPERLINK("https://example.test")' })
        }
        $null = Invoke-ExplorerExport $script:directory 'owned' $script:tenant
        $null = New-ExplorerReport $script:directory
        $csv = @(Import-Csv -LiteralPath (Join-Path $script:directory 'items.csv') -Delimiter ';')
        $csv[0].ItemName.StartsWith("'=") | Should Be $true
        $html = Get-Content -LiteralPath (Join-Path $script:directory 'report.html') -Raw
        $html.Contains('<script>alert(1)</script>') | Should Be $false
        $html.Contains('&lt;script&gt;') | Should Be $true
        (Read-ExplorerJson (Join-Path $script:directory 'pages\page-00000001.json')).Records[0].FileName.StartsWith('=') | Should Be $true
    }
    It 'does not label Location as a certain site and preserves unexposed workload' {
        $query = New-ExplorerQuery -TagType TrainableClassifier -TagName 'Manual classifier'
        $row = ConvertTo-ExplorerRow ([pscustomobject]@{ Location = 'some folder' }) $query 'tenant' 1
        $row.RepositoryKind | Should Be 'Location reported by Purview (detail not available)'
        $row.Workload | Should Be 'Not exposed'
    }
    It 'uses Location as workload and FileSourceUrl as origin for the real Purview schema' {
        $query = New-ExplorerQuery -TagType SensitiveInformationType -TagName 'Example'
        foreach ($sample in @(
            @{ Location = 'SPO'; FileSourceUrl = 'https://example.sharepoint.com/sites/a' },
            @{ Location = 'ODB'; FileSourceUrl = 'https://example-my.sharepoint.com/personal/user' },
            @{ Location = 'Copilot'; FileSourceUrl = 'user@example.com' }
        )) {
            $row = ConvertTo-ExplorerRow ([pscustomobject]$sample) $query 'tenant' 1
            $row.Workload | Should Be @{ SPO = 'SharePoint'; ODB = 'OneDrive'; Copilot = 'Copilot' }[$sample.Location]
            $row.Repository | Should Be $sample.FileSourceUrl
            $row.RepositoryKind | Should Be 'Origin reported by Purview'
        }
        $row = ConvertTo-ExplorerRow ([pscustomobject]@{ Location = 'SPO' }) $query 'tenant' 1
        $row.Workload | Should Be 'SharePoint'
        $row.RepositoryKind | Should Be 'Unknown'
        $row.Repository | Should Not Be 'SPO'
    }
    It 'keeps HTML details and groups aligned cell by cell with the respective CSVs' {
        Mock Export-ContentExplorerData {
            New-TestExplorerResponse -Records @(
                [pscustomobject]@{ Location = 'ODB'; FileSourceUrl = 'https://example-my.sharepoint.com/personal/user'; FileName = 'A & B.docx'; FileUrl = 'https://example.test/a?x=1&y=2' },
                [pscustomobject]@{ Location = 'SPO'; FileSourceUrl = 'https://example.sharepoint.com/sites/a'; FileName = 'Test <document>.docx' },
                [pscustomobject]@{ Location = 'Copilot'; FileSourceUrl = 'user@example.com'; FileName = 'Chat 1' },
                [pscustomobject]@{ Location = 'Copilot'; FileSourceUrl = 'user2@example.com'; FileName = 'Chat 2' }
            )
        }
        $null = Invoke-ExplorerExport $script:directory 'owned' $script:tenant
        $report = New-ExplorerReport $script:directory
        $report.Records | Should Be 4
        $report.Repositories.Count | Should Be 4
        $html = Get-Content -LiteralPath (Join-Path $script:directory 'report.html') -Raw
        $details = Read-TestExplorerHtmlTable $html 'items'
        $csv = @(Import-Csv -LiteralPath (Join-Path $script:directory 'items.csv') -Delimiter ';')
        ($details.Headers -join '|') | Should Be ($csv[0].PSObject.Properties.Name -join '|')
        $details.Rows.Count | Should Be $csv.Count
        for ($i = 0; $i -lt $csv.Count; $i++) {
            for ($j = 0; $j -lt $details.Headers.Count; $j++) {
                $details.Rows[$i][$j] | Should Be ([string]$csv[$i].($details.Headers[$j]))
            }
        }
        $groups = Read-TestExplorerHtmlTable $html 'repositories'
        $repoCsv = @(Import-Csv -LiteralPath (Join-Path $script:directory 'repositories.csv') -Delimiter ';')
        $groups.Rows.Count | Should Be $repoCsv.Count
        for ($i = 0; $i -lt $repoCsv.Count; $i++) {
            ($groups.Rows[$i] -join '|') | Should Be (@($repoCsv[$i].Workload, $repoCsv[$i].Kind, $repoCsv[$i].Repository, $repoCsv[$i].Records) -join '|')
        }
    }
}

Describe 'Catalogs and session management' {
    BeforeEach {
        Mock Get-ConnectionInformation {
            [pscustomobject]@{ ConnectionId = 'owned'; TenantID = '11111111-1111-1111-1111-111111111111'; State = 'Connected'; IsEopSession = $true }
        }

        Mock Get-DlpSensitiveInformationType { [pscustomobject]@{ Name = 'Example SIT'; Identity = 'id'; Description = 'Example' } }
        Mock Get-Label { throw 'Insufficient permissions' }
        Mock Get-ComplianceTag {}
        Mock Get-RetentionCompliancePolicy { [pscustomobject]@{ Name = 'Example policy'; Identity = 'pid' } }
        Mock Disconnect-ExchangeOnline {}
    }
    It 'distinguishes empty catalog, access denied and manual classifiers in exported files' {
        $catalog = Get-ExplorerCatalog 'owned' ([guid]'11111111-1111-1111-1111-111111111111')
        @($catalog.Sections | Where-Object { $_.Status -eq 'Failed' }).Count | Should Be 1
        @($catalog.Sections | Where-Object { $_.Type -eq 'Retention' -and $_.Count -eq 0 -and $_.Status -eq 'Read' }).Count | Should Be 1
        @($catalog.Sections | Where-Object { $_.Type -eq 'TrainableClassifier' -and $_.Status -eq 'Manual' }).Count | Should Be 1
        $catalog.Items.Count | Should Be 2
        @($catalog.Sections | Where-Object { $_.Type -eq 'RetentionPolicy' -and $_.Count -eq 1 }).Count | Should Be 1
        @($catalog.Sections | Where-Object { $_.Type -eq 'RulePackage' }).Count | Should Be 0
        Write-ExplorerCatalog $TestDrive $catalog
        Test-Path -LiteralPath "$TestDrive\catalog-status.csv" | Should Be $true
        (Read-ExplorerJson "$TestDrive\catalog.json").Items[0].Raw.Description | Should Be 'Example'
    }
    It 'does not disconnect sessions it does not own' {
        $session = @{ ConnectionId = 'not-owned'; TenantId = 'tenant'; Validated = $true }
        { Disconnect-Explorer $session } | Should Throw
        Assert-MockCalled Disconnect-ExchangeOnline -Times 0 -Exactly -Scope It
    }
    It 'disconnects only its own session and invalidates the state' {
        $session = @{ ConnectionId = 'owned'; TenantId = 'tenant'; Validated = $true }
        Disconnect-Explorer $session
        $session.Validated | Should Be $false
        $session.ConnectionId | Should Be ''
        Assert-MockCalled Disconnect-ExchangeOnline -Times 1 -Exactly -Scope It
    }
}

Describe 'Interactive login with mocked cmdlets' {
    BeforeEach {
        $script:authenticated = $false
        $script:actualTenant = '11111111-1111-1111-1111-111111111111'
        Mock Import-Module {}
        Mock Connect-IPPSSession { $script:authenticated = $true }
        Mock Get-ConnectionInformation {
            if ($script:authenticated) {
                [pscustomobject]@{ ConnectionId = 'new-owned'; TenantID = $script:actualTenant; State = 'Connected'; IsEopSession = $true }
            }
        }
    }
    It 'derives the tenant from the authentication result and allows disabled WAM only on request' {
        $session = @{ ConnectionId = ''; TenantId = ''; Validated = $false }
        Connect-Explorer $session 'admin@example.com' -DisableWam
        $session.Validated | Should Be $true
        $session.TenantId | Should Be '11111111-1111-1111-1111-111111111111'
        Assert-MockCalled Connect-IPPSSession -Times 1 -Exactly -Scope It -ParameterFilter {
            $UserPrincipalName -eq 'admin@example.com' -and $DisableWAM -eq $true
        }
    }
    It 'does not validate the session when the tenant cannot be determined but keeps it so it can be disconnected' {
        $session = @{ ConnectionId = ''; TenantId = ''; Validated = $false }
        $script:actualTenant = ''
        { Connect-Explorer $session 'admin@example.com' } | Should Throw
        $session.Validated | Should Be $false
        $session.ConnectionId | Should Be 'new-owned'
    }
}
Describe 'Summary Information Protection' {
    BeforeEach {
        Mock Get-ConnectionInformation {
            [pscustomobject]@{ ConnectionId = 'owned'; TenantID = '11111111-1111-1111-1111-111111111111'; State = 'Connected'; IsEopSession = $true }
        }
        Mock Export-ContentExplorerData {
            if ($PageSize -eq 1) {
                $total = @{ SPO = 10; ODB = 90; EXO = 0; Teams = 0 }[$Workload]
                New-TestExplorerResponse -Total $total
            }
            else {
                $records = @(1..7 | ForEach-Object { [pscustomobject]@{ FileName = "f$_"; SensitivityLabel = 'Confidential' } }) +
                    @(1..3 | ForEach-Object { [pscustomobject]@{ FileName = "g$_" } })
                New-TestExplorerResponse -Records $records -Total 10
            }
        }
    }
    $catalog = [pscustomobject]@{
        Sections = @([pscustomobject]@{ Type = 'SensitiveInformationType'; Status = 'Read'; Count = 1; Error = '' })
        Items = @(
            [pscustomobject]@{ Type = 'SensitiveInformationType'; Name = 'All Full Names'; DisplayName = 'All Full Names' }
            [pscustomobject]@{ Type = 'Sensitivity'; Name = 'guid'; DisplayName = 'Secret' }
        )
    }
    It 'computes totals, workload percentages and label percentages including none' {
        $summary = Get-ExplorerInformationProtectionSummary 'owned' ([guid]'11111111-1111-1111-1111-111111111111') $catalog 'admin@example.com' @('All Full Names')
        $summary.Mail | Should Be 'admin@example.com'
        $summary.Status | Should Be 'Complete'
        $summary.Rows[0].SitName | Should Be 'All Full Names'
        $summary.Rows[0].SitDetail | Should Be '100 files - 10% SharePoint, 90% OneDrive, 0% Exchange Online, 0% Teams'
        $summary.Rows[0].LabelsDetail | Should Be '10 labels - 70% Confidential, 30% none'
    }
    It 'shows the sensitivity label display name instead of its GUID' {
        Mock Export-ContentExplorerData {
            if ($PageSize -eq 1) { New-TestExplorerResponse -Total 4 }
            else {
                $records = @(1..3 | ForEach-Object { [pscustomobject]@{ FileName = "f$_"; SensitivityLabel = 'DD7BDD68-E541-4D8E-A3C0-2243F31F85F0' } }) +
                    @([pscustomobject]@{ FileName = 'g'; SensitivityLabel = 'unknown-guid' })
                New-TestExplorerResponse -Records $records -Total 4
            }
        }
        $withGuid = [pscustomobject]@{
            Sections = $catalog.Sections
            Items = @($catalog.Items) + [pscustomobject]@{ Type = 'Sensitivity'; Name = 'dd7bdd68-e541-4d8e-a3c0-2243f31f85f0'; DisplayName = 'Highly Confidential'; Identity = 'x'; Raw = $null }
        }
        $summary = Get-ExplorerInformationProtectionSummary 'owned' ([guid]'11111111-1111-1111-1111-111111111111') $withGuid 'a@b.com' @('All Full Names')
        $summary.Rows[0].LabelsDetail | Should Be '4 labels - 75% Highly Confidential, 25% unknown-guid'
        $summary.Rows[0].LabelsDetailLines | Should Match 'Highly Confidential: 75% \(3\)'
    }
    It 'requires a SIT selection and ignores unselected SITs' {
        { Get-ExplorerInformationProtectionSummary 'owned' ([guid]'11111111-1111-1111-1111-111111111111') $catalog 'a@b.com' @() } | Should Throw
        $summary = Get-ExplorerInformationProtectionSummary 'owned' ([guid]'11111111-1111-1111-1111-111111111111') $catalog 'a@b.com' @('Other')
        @($summary.Rows).Count | Should Be 0
    }
    It 'refuses a summary when the SIT catalog failed and writes CSV/HTML otherwise' {
        $failed = [pscustomobject]@{ Sections = @([pscustomobject]@{ Type = 'SensitiveInformationType'; Status = 'Failed' }); Items = @() }
        { Get-ExplorerInformationProtectionSummary 'owned' ([guid]'11111111-1111-1111-1111-111111111111') $failed 'a@b.com' @('x') } | Should Throw
        $summary = Get-ExplorerInformationProtectionSummary 'owned' ([guid]'11111111-1111-1111-1111-111111111111') $catalog '=cmd@example.com' @('All Full Names')
        Write-ExplorerSummary $TestDrive $summary
        (Get-Content -LiteralPath "$TestDrive\summary-information-protection.csv" -Raw) | Should Match 'All Full Names'
        (Get-Content -LiteralPath "$TestDrive\summary-information-protection.html" -Raw) | Should Match 'Labels Detail'
    }
}


