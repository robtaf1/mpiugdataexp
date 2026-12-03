#requires -Version 5.1
[CmdletBinding()]
param([switch]$SmokeTest)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) { throw 'This interface requires Windows.' }
if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Start PowerShell with -STA. See README.md.' }
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

# MPIUG - Data Explorer: read-only Microsoft Purview Content Explorer front end

$script:Explorer = @{
    Shared = [hashtable]::Synchronized(@{
        Session = @{ ConnectionId = ''; TenantId = ''; Validated = $false }
        Logs = [Collections.Concurrent.ConcurrentQueue[string]]::new()
        Stop = $false; Error = ''; Result = $null; LastDirectory = ''
    })
    Worker = $null; Handle = $null; Catalog = $null; Report = $null
        Summary = $null; Checked = @{}; Mail = ''; Rebinding = $false
    Directory = ''; Operation = ''; Closing = $false; Selection = @(); SettingTag = $false
    SmokeDirectory = ''; SmokeError = ''; IsSmokeTest = [bool]$SmokeTest
    CorePath = Join-Path $PSScriptRoot 'MPIUG-DataExplorer.Core.ps1'
}
$script:Explorer.Runspace = [RunspaceFactory]::CreateRunspace()
$script:Explorer.Runspace.ApartmentState = 'STA'
$script:Explorer.Runspace.ThreadOptions = 'ReuseThread'
$script:Explorer.Runspace.Open()
$script:Ui = @{}
$script:ExplorerCatalogTypes = @('SensitiveInformationType', 'Sensitivity', 'Retention', 'RetentionPolicy')
$script:Ui.Form = [Windows.Forms.Form]::new()
$script:Ui.Form.Text = 'MPIUG - Data Explorer - read-only - Microsoft 365 Commercial'
$script:Ui.Form.Size = [Drawing.Size]::new(1220, 850)
$script:Ui.Form.MinimumSize = [Drawing.Size]::new(1050, 740)
$script:Ui.Form.StartPosition = 'CenterScreen'
$script:Ui.Form.Font = [Drawing.Font]::new('Segoe UI', 9)
try {
    # Explicit AppUserModelID so Windows groups the window and shows its own icon in the taskbar.
    Add-Type -Namespace MpiugNative -Name Shell -MemberDefinition '[System.Runtime.InteropServices.DllImport("shell32.dll")] public static extern int SetCurrentProcessExplicitAppUserModelID([System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.LPWStr)] string appId);'
    $null = [MpiugNative.Shell]::SetCurrentProcessExplicitAppUserModelID('MPIUG.DataExplorer')
}
catch { }
$iconPath = Join-Path $PSScriptRoot 'assets\mpiug-logo.ico'
if (Test-Path -LiteralPath $iconPath) { try { $script:Ui.Form.Icon = [Drawing.Icon]::new($iconPath) } catch { } }

function Add-ExplorerControl {
    param($Parent, [string]$Kind, [string]$Name, [string]$Text, [int]$X, [int]$Y, [int]$Width, [int]$Height = 26)
    $control = New-Object "System.Windows.Forms.$Kind"
    $control.Text = $Text; $control.Location = [Drawing.Point]::new($X, $Y)
    $control.Size = [Drawing.Size]::new($Width, $Height)
    $Parent.Controls.Add($control)
    if ($Name) { $script:Ui[$Name] = $control }
    return $control
}

function Write-ExplorerUiLog {
    param([string]$Message)
    $script:Ui.Log.AppendText(('[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message) + [Environment]::NewLine)
}

function Update-ExplorerUi {
    $busy = $null -ne $script:Explorer.Worker
    $session = $script:Explorer.Shared.Session
    $connected = [bool]$session.Validated
    foreach ($name in @('Upn', 'DisableWam', 'Connect')) { $script:Ui[$name].Enabled = -not $busy -and -not $session.ConnectionId }
    $script:Ui.Disconnect.Enabled = -not $busy -and [bool]$session.ConnectionId
    $hasCatalog = $null -ne $script:Explorer.Catalog
    $script:Ui.LoadCatalog.Enabled = -not $busy -and $connected
    $script:Ui.CheckShown.Enabled = $hasCatalog
    $script:Ui.ClearChecks.Enabled = $hasCatalog
    $script:Ui.CatalogFilter.Enabled = $true
    $script:Ui.CatalogType.Enabled = $true
    $script:Ui.RunSummary.Enabled = -not $busy -and $connected -and $hasCatalog -and $script:Explorer.Checked.Count -gt 0
    $script:Ui.RunSummary2.Enabled = $script:Ui.RunSummary.Enabled
    $script:Ui.SaveSummary.Enabled = -not $busy -and $null -ne $script:Explorer.Summary
    $script:Ui.SaveCatalog.Enabled = -not $busy -and $hasCatalog
    $script:Ui.Export.Enabled = -not $busy -and $connected
    $script:Ui.Resume.Enabled = -not $busy -and $connected
    $script:Ui.Offline.Enabled = -not $busy
    $script:Ui.Cancel.Enabled = $busy -and $script:Explorer.Operation -in @('Export', 'Resume', 'Summary')
    $script:Ui.OpenReport.Enabled = -not $busy -and [bool]$script:Explorer.Directory -and
        (Test-Path -LiteralPath (Join-Path $script:Explorer.Directory 'report.html'))
    $script:Ui.OpenFolder.Enabled = -not $busy -and [bool]$script:Explorer.Directory
    foreach ($name in @('TagType', 'TagName', 'Workload', 'Confidence', 'SiteUrl', 'FilterUpn', 'PageSize', 'MaxPages',     'Destination', 'Browse')) {
        $script:Ui[$name].Enabled = -not $busy
    }
        $script:Ui.UseTag.Enabled = -not $busy -and $script:Explorer.Checked.Count -gt 0
    $multi = @($script:Explorer.Selection).Count -gt 1
    if (-not $busy) { $script:Ui.TagName.Enabled = -not $multi }
    if ($busy) { $script:Ui.Status.Text = "$($script:Explorer.Operation) in progress. Please wait; Stop acts between pages." }
    elseif ($connected) { $script:Ui.Status.Text = "Connected to tenant $($session.TenantId) | Read-only" }
    else { $script:Ui.Status.Text = 'Disconnected. Sign in to load the Sensitive Information Types; offline reports are available without login.' }
}

function Update-ExplorerCheckCount {
    $shown = $script:Ui.CatalogGrid.Rows.Count
    $total = if ($null -ne $script:Explorer.Catalog) { @($script:Explorer.Catalog.Items | Where-Object { $_.Type -in $script:ExplorerCatalogTypes }).Count } else { 0 }
    $script:Ui.CheckCount.Text = "$($script:Explorer.Checked.Count) checked | $shown of $total items shown"
    Update-ExplorerUi
}

function Select-ExplorerFolder {
    param([string]$Description)
    $dialog = [Windows.Forms.FolderBrowserDialog]::new()
    $dialog.Description = $Description
    try {
        if ($dialog.ShowDialog($script:Ui.Form) -eq 'OK') { return $dialog.SelectedPath }
        return ''
    }
    finally { $dialog.Dispose() }
}

function Show-ExplorerCatalog {
    $table = [Data.DataTable]::new()
    $null = $table.Columns.Add('Selected', [bool])
    foreach ($column in @('Type', 'Name', 'DisplayName', 'Description')) { $null = $table.Columns.Add($column) }
    if ($null -ne $script:Explorer.Catalog) {
        $filter = $script:Ui.CatalogFilter.Text.Trim()
        $typeFilter = [string]$script:Ui.CatalogType.SelectedItem
        foreach ($item in $script:Explorer.Catalog.Items) {
            if ($item.Type -notin $script:ExplorerCatalogTypes) { continue }
            if ($typeFilter -and $typeFilter -ne 'All' -and $item.Type -ne $typeFilter) { continue }
            if ($filter -and ("$($item.Name) $($item.DisplayName) $($item.Description)").IndexOf($filter, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
            $null = $table.Rows.Add([object[]]@($script:Explorer.Checked.ContainsKey("$($item.Type)|$($item.Name)"), $item.Type, $item.Name, $item.DisplayName, $item.Description))
        }
    }
    $grid = $script:Ui.CatalogGrid
    $script:Explorer.Rebinding = $true
    try {
        $grid.DataSource = $table
        foreach ($column in $grid.Columns) { $column.ReadOnly = ($column.Name -ne 'Selected') }
        if ($grid.Columns.Contains('Selected')) {
            $grid.Columns['Selected'].AutoSizeMode = 'None'; $grid.Columns['Selected'].Width = 60
            $grid.Columns['Selected'].HeaderText = 'Select'; $grid.Columns['Selected'].FillWeight = 10
            $grid.Columns['Type'].FillWeight = 14; $grid.Columns['Name'].FillWeight = 26
            $grid.Columns['DisplayName'].FillWeight = 26; $grid.Columns['Description'].FillWeight = 34
            $grid.Columns['Name'].HeaderText = 'Name (key)'; $grid.Columns['DisplayName'].HeaderText = 'Display name'
        }
    }
    finally { $script:Explorer.Rebinding = $false }
    Update-ExplorerCheckCount
}

function Get-ExplorerCheckedItems {
    param([string[]]$Types)
    if ($null -eq $script:Explorer.Catalog) { return @() }
    return @($script:Explorer.Catalog.Items | Where-Object { $_.Type -in $Types -and $script:Explorer.Checked.ContainsKey("$($_.Type)|$($_.Name)") })
}

function Get-ExplorerCheckedSitNames {
    return @(Get-ExplorerCheckedItems @('SensitiveInformationType') | ForEach-Object { [string]$_.Name } | Select-Object -Unique)
}

function Show-ExplorerSummary {
    $table = [Data.DataTable]::new()
    foreach ($column in @('Sit Name', 'Sit Detail', 'Labels Detail')) { $null = $table.Columns.Add($column) }
    $summary = $script:Explorer.Summary
    if ($null -eq $summary) {
        $script:Ui.SummaryHeader.Text = "Mail: $($script:Explorer.Mail)`r`nTenant: $($script:Explorer.Shared.Session.TenantId)`r`nCheck one or more SITs in the Catalogs tab, then choose Run summary."
    }
    else {
        foreach ($row in $summary.Rows) { $null = $table.Rows.Add([object[]]@($row.SitName, $row.SitDetailLines, $row.LabelsDetailLines)) }
        $script:Ui.SummaryHeader.Text = "Mail: $($summary.Mail)`r`nTenant: $($summary.TenantId)`r`nStatus: $($summary.Status) | $(@($summary.Rows).Count) SIT(s)"
    }
    $script:Ui.SummaryGrid.DataSource = $table
    if ($script:Ui.SummaryGrid.Columns.Count -eq 3) {
        $weights = @(22, 30, 48)
        for ($i = 0; $i -lt 3; $i++) { $script:Ui.SummaryGrid.Columns[$i].FillWeight = $weights[$i] }
    }
}

function Show-ExplorerReport {
    param($Report)
    $script:Explorer.Report = $Report
    $table = [Data.DataTable]::new()
    foreach ($column in @('Workload', 'Kind', 'Repository')) { $null = $table.Columns.Add($column) }
    $null = $table.Columns.Add('Records', [long])
    foreach ($repo in $Report.Repositories) {
        $null = $table.Rows.Add([object[]]@($repo.Workload, $repo.Kind, $repo.Repository, [long]$repo.Records))
    }
    $script:Ui.ReportGrid.DataSource = $table
    $script:Ui.ReportSummary.Text = "Data: $($Report.Status) | Records: $($Report.Records) | Pages: $($Report.Pages) | Repository not exposed: $($Report.MissingRepository)`r`n$($Report.Query.TagType): $($Report.Query.TagName) | Tenant: $($Report.TenantId)`r`nRecords, not unique documents. Sites without classifications are not included."
    $script:Ui.Tabs.SelectedIndex = 2
}

function Start-ExplorerWork {
    param([string]$Operation, [hashtable]$Request)
    if ($null -ne $script:Explorer.Worker) { throw 'An operation is already in progress.' }
    $shared = $script:Explorer.Shared
    $shared.Stop = $false; $shared.Error = ''; $shared.Result = $null; $shared.LastDirectory = ''
    if ($Operation -in @('Export', 'Resume', 'Offline')) {
        $script:Explorer.Report = $null; $script:Explorer.Directory = ''
        $script:Ui.ReportGrid.DataSource = $null
        $script:Ui.ReportSummary.Text = 'Waiting for the result of the new operation. No current report.'
    }
    $script:Explorer.Operation = $Operation
    $worker = [PowerShell]::Create()
    $worker.Runspace = $script:Explorer.Runspace
    $null = $worker.AddScript({
        param($core, $operation, $request, $shared)
        $ErrorActionPreference = 'Stop'
        . $core
        $log = { param($message) $shared.Logs.Enqueue([string]$message) }
        try {
            $session = $shared.Session
            switch ($operation) {
                'Connect' {
                    Connect-Explorer $session $request.Upn -DisableWam:$request.DisableWam
                    & $log "Login verified: tenant $($session.TenantId)."
                }
                'Disconnect' { Disconnect-Explorer $session; & $log 'Session disconnected.' }
                'Catalog' {
                    $shared.Result = Get-ExplorerCatalog $session.ConnectionId ([guid]$session.TenantId) $log
                }
                'Summary' {
                    $shared.Result = Get-ExplorerInformationProtectionSummary $session.ConnectionId ([guid]$session.TenantId) $request.Catalog $request.Mail $request.SitNames -Log $log -ShouldStop { $shared.Stop }
                }
                'SaveSummary' {
                    if (-not (Test-Path -LiteralPath $request.Parent -PathType Container)) { throw 'The selected folder does not exist.' }
                    $directory = Join-Path $request.Parent ('Summary-' + [guid]::NewGuid().ToString('N'))
                    $null = New-Item -ItemType Directory -Path $directory -ErrorAction Stop
                    Write-ExplorerSummary $directory $request.Summary
                    & $log "Summary Information Protection saved: $directory"
                }
                'SaveCatalog' {
                    if (-not (Test-Path -LiteralPath $request.Parent -PathType Container)) { throw 'The selected folder does not exist.' }
                    $directory = Join-Path $request.Parent ('Catalog-' + [guid]::NewGuid().ToString('N'))
                    $null = New-Item -ItemType Directory -Path $directory -ErrorAction Stop
                    Write-ExplorerCatalog $directory $request.Catalog
                    & $log "Catalogs and statuses saved: $directory"
                }
                { $_ -in @('Export', 'Resume') } {
                    $jobs = @($request.Queries)
                    if ($operation -eq 'Resume') { $jobs = @($null) }
                    $number = 0
                    foreach ($job in $jobs) {
                        $number++
                        if ($number -gt 1 -and $shared.Stop) { & $log 'Stop requested: remaining selected tags skipped.'; break }
                        $directory = $request.Directory
                        if ($operation -eq 'Export') {
                            $queryOptions = $job
                            $query = New-ExplorerQuery @queryOptions
                            if ($jobs.Count -gt 1) { & $log "Analysis $number of $($jobs.Count): $($job.TagType) '$($job.TagName)'" }
                            $directory = New-ExplorerExport $request.Parent ([guid]$session.TenantId) $query
                        }
                        $shared.LastDirectory = $directory
                        & $log "Export folder: $directory"
                        $status = Invoke-ExplorerExport $directory $session.ConnectionId ([guid]$session.TenantId) -MaxPages $request.MaxPages -Log $log -ShouldStop { $shared.Stop }
                        & $log "Acquisition: $status. Generating report..."
                        $shared.Result = New-ExplorerReport $directory
                    }
                }
                'Offline' {
                    $shared.LastDirectory = $request.Directory
                    $shared.Result = New-ExplorerReport $request.Directory
                }
                default { throw "Unsupported operation: $operation" }
            }
        }
        catch {
            $shared.Error = $_.Exception.Message
            $shared.Logs.Enqueue("ERROR: $($_.Exception.Message)")
        }
    }).AddArgument($script:Explorer.CorePath).AddArgument($Operation).AddArgument($Request).AddArgument($shared)
    $script:Explorer.Worker = $worker
    $script:Explorer.Handle = $worker.BeginInvoke()
    Update-ExplorerUi
}

$form = $script:Ui.Form
$null = Add-ExplorerControl $form Label '' 'UPN Microsoft 365' 15 12 200
$null = Add-ExplorerControl $form TextBox 'Upn' '' 15 38 300
$null = Add-ExplorerControl $form CheckBox 'DisableWam' 'Disable WAM (login issues only)' 340 38 300
$null = Add-ExplorerControl $form Button 'Connect' 'Sign in / MFA' 15 76 140 32
$null = Add-ExplorerControl $form Button 'Disconnect' 'Disconnect' 165 76 130 32
$null = Add-ExplorerControl $form Button 'Cancel' 'Stop between pages' 310 76 165 32
$null = Add-ExplorerControl $form Label 'Status' '' 490 80 680
$logoPath = Join-Path $PSScriptRoot 'assets\mpiug-logo.png'
if (Test-Path -LiteralPath $logoPath) {
    try {
        $logo = [Windows.Forms.PictureBox]::new()
        $logo.Image = [Drawing.Image]::FromFile($logoPath)
        $logo.SizeMode = 'Zoom'; $logo.Size = [Drawing.Size]::new(72, 72)
        $logo.Location = [Drawing.Point]::new(1110, 8); $logo.Anchor = 'Top, Right'
        $form.Controls.Add($logo)
    }
    catch { }
}
$tabs = Add-ExplorerControl $form TabControl 'Tabs' '' 15 122 1170 490
$tabs.Anchor = 'Top, Bottom, Left, Right'
$pages = @()
foreach ($title in @('1. Catalogs', '2. Analysis / export', '3. Report', '4. Summary Information Protection')) {
    $page = [Windows.Forms.TabPage]::new($title); $tabs.TabPages.Add($page); $pages += $page
}
$null = Add-ExplorerControl $pages[0] Button 'LoadCatalog' 'Reload SITs' 12 12 120 32
$null = Add-ExplorerControl $pages[0] Button 'SaveCatalog' 'Export catalogs' 142 12 130 32
$null = Add-ExplorerControl $pages[0] Button 'UseTag' 'Use checked items for analysis' 282 12 215 32
$null = Add-ExplorerControl $pages[0] Button 'RunSummary' 'Run summary for checked SITs' 507 12 205 32
$null = Add-ExplorerControl $pages[0] Button 'CheckShown' 'Check all shown' 12 52 140 28
$null = Add-ExplorerControl $pages[0] Button 'ClearChecks' 'Uncheck all' 162 52 120 28
$checkCount = Add-ExplorerControl $pages[0] Label 'CheckCount' '0 checked' 295 58 330 20
$null = Add-ExplorerControl $pages[0] Label '' 'Type:' 640 58 40
$catType = Add-ExplorerControl $pages[0] ComboBox 'CatalogType' '' 683 54 170
$catType.DropDownStyle = 'DropDownList'
$catType.Items.AddRange([object[]]@('All', 'SensitiveInformationType', 'Sensitivity', 'Retention', 'RetentionPolicy')); $catType.SelectedIndex = 0
$null = Add-ExplorerControl $pages[0] Label '' 'Search:' 868 58 50
$null = Add-ExplorerControl $pages[0] TextBox 'CatalogFilter' '' 920 54 215
$grid = Add-ExplorerControl $pages[0] DataGridView 'CatalogGrid' '' 12 88 1135 350
$pages[0].Padding = [Windows.Forms.Padding]::new(12, 88, 12, 8)
$grid.Dock = 'Fill'
$script:Ui.CatalogFilter.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Escape') { $s.Clear() } })

$null = Add-ExplorerControl $pages[1] Label '' 'Tag type' 15 12 210
$type = Add-ExplorerControl $pages[1] ComboBox 'TagType' '' 15 40 245
$type.DropDownStyle = 'DropDownList'
$type.Items.AddRange([object[]]@('SensitiveInformationType', 'Sensitivity', 'Retention', 'TrainableClassifier'))
$type.SelectedIndex = 0
$null = Add-ExplorerControl $pages[1] Label '' 'Exact tag name (editable; also trainable classifiers)' 280 12 650
$null = Add-ExplorerControl $pages[1] TextBox 'TagName' '' 280 40 700
$null = Add-ExplorerControl $pages[1] Label '' 'Workload' 15 82 150
$workload = Add-ExplorerControl $pages[1] ComboBox 'Workload' '' 15 110 150
$workload.DropDownStyle = 'DropDownList'; $workload.Items.AddRange([object[]]@('All', 'SPO', 'ODB', 'EXO', 'Teams')); $workload.SelectedIndex = 0
$null = Add-ExplorerControl $pages[1] Label '' 'Confidence (SIT only)' 185 82 180
$confidence = Add-ExplorerControl $pages[1] ComboBox 'Confidence' '' 185 110 150
$confidence.DropDownStyle = 'DropDownList'; $confidence.Items.AddRange([object[]]@('All', 'low', 'medium', 'high')); $confidence.SelectedIndex = 0
$null = Add-ExplorerControl $pages[1] Label '' 'Records per page (1-10000)' 360 82 230
$size = Add-ExplorerControl $pages[1] NumericUpDown 'PageSize' '' 360 110 150
$size.Minimum = 1; $size.Maximum = 10000; $size.Value = 100
$null = Add-ExplorerControl $pages[1] Label '' 'Max pages per run (then Paused)' 540 82 350
$max = Add-ExplorerControl $pages[1] NumericUpDown 'MaxPages' '' 540 110 150
$max.Minimum = 1; $max.Maximum = 100000; $max.Value = 100
$null = Add-ExplorerControl $pages[1] Label '' 'Site URL (optional, SPO/ODB only)' 15 155 500
$null = Add-ExplorerControl $pages[1] TextBox 'SiteUrl' '' 15 182 550
$null = Add-ExplorerControl $pages[1] Label '' 'UPN to analyze (optional, EXO/Teams only)' 585 155 500
$null = Add-ExplorerControl $pages[1] TextBox 'FilterUpn' '' 585 182 500
$null = Add-ExplorerControl $pages[1] Label '' 'Existing local folder for new exports (contains sensitive metadata: avoid synced/shared folders)' 15 228 1100
$null = Add-ExplorerControl $pages[1] TextBox 'Destination' $env:LOCALAPPDATA 15 256 920
$null = Add-ExplorerControl $pages[1] Button 'Browse' 'Browse...' 950 254 130 30
$null = Add-ExplorerControl $pages[1] Button 'Export' 'New analysis / export' 15 308 205 36
$null = Add-ExplorerControl $pages[1] Button 'Resume' 'Resume from export folder' 235 308 235 36
$null = Add-ExplorerControl $pages[1] Label '' 'One analysis per tag, as recommended by Microsoft; if several tags are selected in the catalog they are exported one after another, each in its own folder. All = all workloads exposed by the service. No content scanning or tenant changes. Stop keeps the pages already read; a remote call in progress must finish.' 15 362 1100 65

$null = Add-ExplorerControl $pages[2] Button 'Offline' 'Open / regenerate offline report' 12 12 240 32
$null = Add-ExplorerControl $pages[2] Button 'OpenReport' 'Open HTML in browser' 265 12 200 32
$null = Add-ExplorerControl $pages[2] Button 'OpenFolder' 'Open results folder' 480 12 190 32
$null = Add-ExplorerControl $pages[2] Label 'ReportSummary' 'No report loaded.' 12 57 1120 65
$reportGrid = Add-ExplorerControl $pages[2] DataGridView 'ReportGrid' '' 12 134 1135 305
$reportGrid.Anchor = 'Top, Bottom, Left, Right'

$null = Add-ExplorerControl $pages[3] Button 'RunSummary2' 'Run summary for checked SITs' 12 12 215 32
$null = Add-ExplorerControl $pages[3] Button 'SaveSummary' 'Export summary' 237 12 160 32
$summaryHeader = Add-ExplorerControl $pages[3] Label 'SummaryHeader' '' 415 6 730 48
$summaryHeader.Font = [Drawing.Font]::new('Segoe UI', 9, [Drawing.FontStyle]::Bold)
$summaryGrid = Add-ExplorerControl $pages[3] DataGridView 'SummaryGrid' '' 12 64 1135 340
$pages[3].Padding = [Windows.Forms.Padding]::new(12, 64, 12, 48)
$summaryGrid.Dock = 'Fill'
$summaryNote = Add-ExplorerControl $pages[3] Label 'SummaryNote' 'Percentages per workload come from the totals declared by Purview; label percentages are computed on the records actually read (at most 3 pages of 1000 per SIT) and may differ from the full population. none = no label.' 12 410 1135 32
$summaryNote.Anchor = 'Bottom, Left, Right'
foreach ($name in @('CatalogGrid', 'ReportGrid', 'SummaryGrid')) {
    $script:Ui[$name].ReadOnly = $true; $script:Ui[$name].AllowUserToAddRows = $false
    $script:Ui[$name].AllowUserToDeleteRows = $false
    $script:Ui[$name].AutoSizeColumnsMode = 'Fill'
    $script:Ui[$name].SelectionMode = 'FullRowSelect';     $script:Ui[$name].MultiSelect = ($name -eq 'CatalogGrid')
}
$script:Ui.CatalogGrid.ReadOnly = $false
$cg = $script:Ui.CatalogGrid
$cg.RowHeadersVisible = $false; $cg.BackgroundColor = [Drawing.Color]::White
$cg.AlternatingRowsDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(243, 246, 250)
$cg.EnableHeadersVisualStyles = $false; $cg.ColumnHeadersDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(222, 230, 242)
$cg.ColumnHeadersDefaultCellStyle.Font = [Drawing.Font]::new('Segoe UI', 9, [Drawing.FontStyle]::Bold)

$sg = $script:Ui.SummaryGrid
$sg.RowHeadersVisible = $false; $sg.AllowUserToResizeRows = $false; $sg.BackgroundColor = [Drawing.Color]::White
$sg.DefaultCellStyle.WrapMode = 'True'; $sg.DefaultCellStyle.Padding = [Windows.Forms.Padding]::new(6)
$sg.DefaultCellStyle.Alignment = 'TopLeft'; $sg.AutoSizeRowsMode = 'AllCells'
$sg.AlternatingRowsDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(243, 246, 250)
$sg.ColumnHeadersDefaultCellStyle.Font = [Drawing.Font]::new('Segoe UI', 10, [Drawing.FontStyle]::Bold)
$sg.EnableHeadersVisualStyles = $false; $sg.ColumnHeadersDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(222, 230, 242)
$sg.ColumnHeadersHeight = 32; $sg.CellBorderStyle = 'SingleHorizontal'; $sg.ScrollBars = 'Both'
$resizeSummaryRows = { $script:Ui.SummaryGrid.AutoResizeRows('AllCells') }
$sg.Add_SizeChanged($resizeSummaryRows)
$sg.Add_ColumnWidthChanged($resizeSummaryRows)
$sg.Add_DataBindingComplete($resizeSummaryRows)
$logBox = Add-ExplorerControl $form TextBox 'Log' '' 15 624 1170 175
$logBox.Multiline = $true; $logBox.ScrollBars = 'Vertical'; $logBox.ReadOnly = $true
$logBox.Anchor = 'Bottom, Left, Right'

$script:Ui.SaveSummary.Add_Click({
    $folder = Select-ExplorerFolder 'Summary destination (may contain confidential data)'
    if ($folder) { Start-ExplorerWork 'SaveSummary' @{ Parent = $folder; Summary = $script:Explorer.Summary } }
})
$script:Ui.Connect.Add_Click({
    $script:Explorer.Catalog = $null; $script:Explorer.Summary = $null; $script:Explorer.Checked.Clear(); Show-ExplorerCatalog; Show-ExplorerSummary
    $script:Explorer.Mail = $script:Ui.Upn.Text.Trim()
    Start-ExplorerWork 'Connect' @{ Upn = $script:Ui.Upn.Text.Trim(); DisableWam = $script:Ui.DisableWam.Checked }
})
$script:Ui.Disconnect.Add_Click({ Start-ExplorerWork 'Disconnect' @{} })
$script:Ui.LoadCatalog.Add_Click({
    $script:Explorer.Catalog = $null; $script:Explorer.Summary = $null; $script:Explorer.Checked.Clear(); Show-ExplorerCatalog; Show-ExplorerSummary
    Start-ExplorerWork 'Catalog' @{}
})
$runSummary = {
    $names = @(Get-ExplorerCheckedSitNames)
    if ($names.Count -eq 0) { Write-ExplorerUiLog 'Check one or more Sensitive Information Types in the catalog first.'; return }
    $script:Explorer.Summary = $null; Show-ExplorerSummary
    $script:Ui.Tabs.SelectedIndex = 3
    Start-ExplorerWork 'Summary' @{ Catalog = $script:Explorer.Catalog; Mail = $script:Explorer.Mail; SitNames = $names }
}
$script:Ui.RunSummary.Add_Click($runSummary)
$script:Ui.RunSummary2.Add_Click($runSummary)
$script:Ui.CatalogGrid.Add_CurrentCellDirtyStateChanged({
    if ($script:Ui.CatalogGrid.IsCurrentCellDirty) { $null = $script:Ui.CatalogGrid.CommitEdit('CurrentCellChange') }
})
$script:Ui.CatalogGrid.Add_CellValueChanged({
    param($sender, $e)
    if ($script:Explorer.Rebinding -or $e.RowIndex -lt 0 -or $sender.Columns[$e.ColumnIndex].Name -ne 'Selected') { return }
    $row = $sender.Rows[$e.RowIndex]
    $key = "$($row.Cells['Type'].Value)|$($row.Cells['Name'].Value)"
    if ($row.Cells['Selected'].Value -eq $true) { $script:Explorer.Checked[$key] = $true } else { $script:Explorer.Checked.Remove($key) }
    Update-ExplorerCheckCount
})
$script:Ui.CatalogGrid.Add_CellClick({
    param($sender, $e)
    if ($e.RowIndex -ge 0 -and $sender.Columns[$e.ColumnIndex].Name -ne 'Selected') {
        $cell = $sender.Rows[$e.RowIndex].Cells['Selected']; $cell.Value = -not [bool]$cell.Value
    }
})
$script:Ui.CheckShown.Add_Click({
    foreach ($row in $script:Ui.CatalogGrid.Rows) { $script:Explorer.Checked["$($row.Cells['Type'].Value)|$($row.Cells['Name'].Value)"] = $true }
    Show-ExplorerCatalog
})
$script:Ui.ClearChecks.Add_Click({ $script:Explorer.Checked.Clear(); Show-ExplorerCatalog })
$script:Ui.CatalogFilter.Add_TextChanged({ Show-ExplorerCatalog })
$script:Ui.CatalogType.Add_SelectedIndexChanged({ Show-ExplorerCatalog })
$script:Ui.UseTag.Add_Click({
    $checked = @(Get-ExplorerCheckedItems @('SensitiveInformationType', 'Sensitivity', 'Retention'))
    if ($checked.Count -eq 0) {
        Write-ExplorerUiLog 'Check one or more SITs, sensitivity labels or retention labels first (retention policies cannot be analyzed in Content Explorer).'; return
    }
    $tags = @($checked | ForEach-Object { @{ TagType = [string]$_.Type; TagName = [string]$_.Name } })
    $script:Explorer.Selection = @()
    $script:Explorer.SettingTag = $true
    try {
        $script:Ui.TagType.SelectedItem = $tags[0].TagType; $script:Ui.TagName.Text = $tags[0].TagName
        if ($tags.Count -gt 1) {
            $script:Explorer.Selection = $tags
            $script:Ui.TagName.Text = "[$($tags.Count) tags selected - one export folder per tag]"
            Write-ExplorerUiLog "Selected for analysis: $($tags.Count) tags (sequential exports)."
        }
    }
    finally { $script:Explorer.SettingTag = $false }
    Update-ExplorerUi
    $script:Ui.Tabs.SelectedIndex = 1
})
$clearSelection = {
    if ($script:Explorer.SettingTag -or @($script:Explorer.Selection).Count -eq 0) { return }
    $script:Explorer.Selection = @()
    Update-ExplorerUi
}
$script:Ui.TagName.Add_TextChanged($clearSelection)
$script:Ui.TagType.Add_SelectedIndexChanged($clearSelection)
$script:Ui.TagType.Add_SelectedIndexChanged({
    if ([string]$script:Ui.TagType.SelectedItem -ne 'SensitiveInformationType') { $script:Ui.Confidence.SelectedItem = 'All' }
})
$script:Ui.Browse.Add_Click({
    $folder = Select-ExplorerFolder 'Protected local destination for reports'
    if ($folder) { $script:Ui.Destination.Text = $folder }
})
$script:Ui.SaveCatalog.Add_Click({
    $folder = Select-ExplorerFolder 'Catalog destination (may contain confidential configurations)'
    if ($folder) { Start-ExplorerWork 'SaveCatalog' @{ Parent = $folder; Catalog = $script:Explorer.Catalog } }
})
$script:Ui.Export.Add_Click({
    $tags = @($script:Explorer.Selection)
    if ($tags.Count -eq 0) { $tags = @(@{ TagType = [string]$script:Ui.TagType.SelectedItem; TagName = $script:Ui.TagName.Text }) }
    $queries = @(foreach ($tag in $tags) {
        @{
            TagType = [string]$tag.TagType; TagName = [string]$tag.TagName
            Workload = [string]$script:Ui.Workload.SelectedItem
            Confidence = $(if ([string]$tag.TagType -eq 'SensitiveInformationType') { [string]$script:Ui.Confidence.SelectedItem } else { 'All' })
            SiteUrl = $script:Ui.SiteUrl.Text; UserPrincipalName = $script:Ui.FilterUpn.Text; PageSize = [int]$script:Ui.PageSize.Value
        }
    })
    Start-ExplorerWork 'Export' @{
        Directory = ''; Parent = $script:Ui.Destination.Text.Trim(); MaxPages = [int]$script:Ui.MaxPages.Value
        Queries = $queries
    }
})
$script:Ui.Resume.Add_Click({
    $folder = Select-ExplorerFolder 'Export folder containing manifest.json and pages'
    if ($folder) { Start-ExplorerWork 'Resume' @{ Directory = $folder; MaxPages = [int]$script:Ui.MaxPages.Value } }
})
$script:Ui.Offline.Add_Click({
    $folder = Select-ExplorerFolder 'Export folder: generates a report even with partial data, no login'
    if ($folder) { Start-ExplorerWork 'Offline' @{ Directory = $folder } }
})
$script:Ui.Cancel.Add_Click({
    $script:Explorer.Shared.Stop = $true
    Write-ExplorerUiLog 'Stop requested: waiting for the current call to finish and saving the partial report.'
    $script:Ui.Cancel.Enabled = $false
})
$script:Ui.OpenReport.Add_Click({ Start-Process -FilePath (Join-Path $script:Explorer.Directory 'report.html') })
$script:Ui.OpenFolder.Add_Click({ Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f $script:Explorer.Directory) })

$timer = [Windows.Forms.Timer]::new()
$timer.Interval = 200
$timer.Add_Tick({
    $message = ''
    while ($script:Explorer.Shared.Logs.TryDequeue([ref]$message)) { Write-ExplorerUiLog $message }
    if ($null -eq $script:Explorer.Worker -or -not $script:Explorer.Handle.IsCompleted) { return }
    try {
        $null = $script:Explorer.Worker.EndInvoke($script:Explorer.Handle)
        if ($script:Explorer.Worker.HadErrors -and -not $script:Explorer.Shared.Error) {
            $script:Explorer.Shared.Error = ($script:Explorer.Worker.Streams.Error | Out-String)
        }
    }
    catch { $script:Explorer.Shared.Error = $_.Exception.Message }
    finally {
        $script:Explorer.Worker.Dispose(); $script:Explorer.Worker = $null; $script:Explorer.Handle = $null
    }
    if ($script:Explorer.Shared.LastDirectory) { $script:Explorer.Directory = $script:Explorer.Shared.LastDirectory }
    if ($script:Explorer.Shared.Error) {
        $script:Explorer.Closing = $false
        Write-ExplorerUiLog "Operation not completed: $($script:Explorer.Shared.Error)"
        if ($script:Explorer.IsSmokeTest) { $script:Explorer.SmokeError = $script:Explorer.Shared.Error }
        else { $null = [Windows.Forms.MessageBox]::Show($script:Ui.Form, $script:Explorer.Shared.Error, 'Error - no tenant changes', 'OK', 'Error') }
    }
    else {
        switch ($script:Explorer.Operation) {
            'Catalog' { $script:Explorer.Catalog = $script:Explorer.Shared.Result; Show-ExplorerCatalog }
            'Summary' {
                $script:Explorer.Summary = $script:Explorer.Shared.Result; Show-ExplorerSummary
                $script:Ui.Tabs.SelectedIndex = 3
            }
            'Disconnect' {
                $script:Explorer.Catalog = $null; $script:Explorer.Summary = $null; $script:Explorer.Checked.Clear(); Show-ExplorerCatalog; Show-ExplorerSummary
                $script:Ui.TagName.Clear()
            }
            { $_ -in @('Export', 'Resume', 'Offline') } { Show-ExplorerReport $script:Explorer.Shared.Result }
        }
        Write-ExplorerUiLog "Operation $($script:Explorer.Operation) finished."
    }
    Update-ExplorerUi
    if (-not $script:Explorer.Shared.Error -and -not $script:Explorer.IsSmokeTest -and -not $script:Explorer.Closing -and $script:Explorer.Operation -eq 'Connect') {
        # After sign-in, load the SIT catalog automatically.
        Start-ExplorerWork 'Catalog' @{}; return
    }
    if ($script:Explorer.IsSmokeTest) {
        if (-not $script:Explorer.SmokeError -and
            ($null -eq $script:Explorer.Report -or $script:Explorer.Report.Records -ne 1 -or
            $script:Ui.ReportGrid.Rows.Count -ne 1 -or -not $script:Ui.OpenReport.Enabled)) {
            $script:Explorer.SmokeError = 'Invalid worker or GUI binding report.'
        }
        $script:Ui.Form.Close()
        return
    }
    if ($script:Explorer.Closing) { $script:Ui.Form.Close() }
})
$form.Add_FormClosing({
    param($sender, $eventArgs)
    if ($null -ne $script:Explorer.Worker) {
        $eventArgs.Cancel = $true; $script:Explorer.Shared.Stop = $true
        Write-ExplorerUiLog 'Operation in progress: stop requested. Close again after it completes.'
        return
    }
    if ($script:Explorer.Shared.Session.ConnectionId) {
        $eventArgs.Cancel = $true; $script:Explorer.Closing = $true
        Start-ExplorerWork 'Disconnect' @{}
    }
})

Write-ExplorerUiLog 'MPIUG - Data Explorer: interactive Microsoft/MFA sign-in; the tool stores no password or token.'
Write-ExplorerUiLog 'Purview RBAC and licenses are required. The APIs do not exceed the service coverage limits.'
Update-ExplorerUi
$timer.Start()
if ($SmokeTest) {
    $form.Opacity = 0; $form.ShowInTaskbar = $false
    $form.Add_Shown({
        try {
            if ($script:Ui.Tabs.TabPages.Count -ne 4 -or $script:Ui.Export.Enabled -or -not $script:Ui.Offline.Enabled -or $script:Ui.RunSummary.Enabled -or $script:Ui.LoadCatalog.Enabled) {
                throw 'Invalid initial GUI state.'
            }
            $script:Explorer.Catalog = [pscustomobject]@{ Items = @(
                [pscustomobject]@{ Type = 'SensitiveInformationType'; Name = 'sit-a'; DisplayName = 'Alpha'; Description = 'first' }
                [pscustomobject]@{ Type = 'SensitiveInformationType'; Name = 'sit-b'; DisplayName = 'Beta'; Description = 'second' }
                [pscustomobject]@{ Type = 'Sensitivity'; Name = 'label-1'; DisplayName = 'Label'; Description = '' }
                [pscustomobject]@{ Type = 'Retention'; Name = 'ret-1'; DisplayName = 'Keep 7y'; Description = '' }
                [pscustomobject]@{ Type = 'RetentionPolicy'; Name = 'pol-1'; DisplayName = 'Policy'; Description = '' }
                [pscustomobject]@{ Type = 'Unknown'; Name = 'x'; DisplayName = 'Hidden'; Description = '' }
            ) }
            Show-ExplorerCatalog
            if ($script:Ui.CatalogGrid.Rows.Count -ne 5) { throw 'Catalog grid must list SITs, labels, retention labels and policies.' }
            $script:Ui.CatalogFilter.Text = 'beta'
            if ($script:Ui.CatalogGrid.Rows.Count -ne 1) { throw 'Catalog filter failed.' }
            $script:Ui.CatalogFilter.Text = ''
            $script:Ui.CatalogType.SelectedItem = 'Sensitivity'
            if ($script:Ui.CatalogGrid.Rows.Count -ne 1) { throw 'Catalog type filter failed.' }
            $script:Ui.CatalogType.SelectedItem = 'All'
            $script:Ui.CheckShown.PerformClick()
            if (@(Get-ExplorerCheckedSitNames).Count -ne 2 -or @(Get-ExplorerCheckedItems @('Sensitivity', 'Retention')).Count -ne 2) { throw 'Check all shown failed.' }
            $script:Ui.ClearChecks.PerformClick()
            if (@(Get-ExplorerCheckedSitNames).Count -ne 0) { throw 'Uncheck all failed.' }
            $script:Explorer.Catalog = $null; Show-ExplorerCatalog
            . $script:Explorer.CorePath
            $parent = Join-Path ([IO.Path]::GetTempPath()) ('MPIUG-DataExplorer-Smoke-' + [guid]::NewGuid().ToString('N'))
            $null = New-Item -ItemType Directory -Path $parent -ErrorAction Stop
            $script:Explorer.SmokeDirectory = $parent
            $query = New-ExplorerQuery -TagType SensitiveInformationType -TagName 'Synthetic smoke test' -Workload SPO
            $directory = New-ExplorerExport $parent ([guid]'11111111-1111-1111-1111-111111111111') $query
            Write-ExplorerJson (Join-Path $directory 'pages\page-00000001.json') @{
                Index = 1; RequestCookie = ''
                Header = @{ TotalCount = 1; RecordsReturned = 1; MorePagesAvailable = $false; PageCookie = '' }
                Records = @(@{ SiteUrl = 'https://example.sharepoint.com/sites/synthetic'; FileName = 'Synthetic.txt' })
            }
            Start-ExplorerWork 'Offline' @{ Directory = $directory }
        }
        catch { $script:Explorer.SmokeError = $_.Exception.Message; $script:Ui.Form.Close() }
    })
}
try { $null = $form.ShowDialog() }
finally {
    $timer.Stop(); $timer.Dispose()
    $script:Explorer.Runspace.Close(); $script:Explorer.Runspace.Dispose(); $form.Dispose()
    if ($script:Explorer.SmokeDirectory) {
        Remove-Item -LiteralPath $script:Explorer.SmokeDirectory -Recurse -Force -ErrorAction Stop
    }
}
if ($SmokeTest) {
    if ($script:Explorer.SmokeError) { throw $script:Explorer.SmokeError }
    Write-Output 'GUI smoke test OK: 4 tabs, catalog grid (SITs, labels, retention) with type filter, search and check/uncheck, offline worker, report generation and grid binding; no login.'
}
