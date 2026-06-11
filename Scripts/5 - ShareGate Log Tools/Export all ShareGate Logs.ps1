#Requires -Version 5.1
<#
.SYNOPSIS
    ShareGate Migration Report Export GUI
.DESCRIPTION
    A modern WinForms interface for exporting ShareGate migration session reports.
    Supports CSV and Excel formats, date filtering, text search, and batch exports.
.NOTES
    Author: Denis Molodtsov
    Requires: ShareGate PowerShell module
#>

# Load required assemblies
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Enable visual styles for modern look
[System.Windows.Forms.Application]::EnableVisualStyles()

#region Debug Tracing
# Use DebugView (Sysinternals) to see trace output - filter by "SGExport"
function Write-Trace {
    param([string]$Message)
    $timestamp = Get-Date -Format "HH:mm:ss.fff"
    [System.Diagnostics.Trace]::WriteLine("SGExport [$timestamp] $Message")
}

Write-Trace "Script starting..."
#endregion

#region Configuration
$script:ConfigPath = Join-Path $PSScriptRoot "Export-ShareGate-Config.json"
$script:DefaultConfig = @{
    OutputFolder = Join-Path $PSScriptRoot "ShareGate Logs"
    ExportFormat = "CSV"
    MergeFiles = $false
    NoItems = $false
    NoItemVersions = $false
}

function Load-Config {
    if (Test-Path $script:ConfigPath) {
        try {
            $config = Get-Content $script:ConfigPath -Raw | ConvertFrom-Json
            return @{
                OutputFolder = if ($config.OutputFolder) { $config.OutputFolder } else { $script:DefaultConfig.OutputFolder }
                ExportFormat = if ($config.ExportFormat) { $config.ExportFormat } else { $script:DefaultConfig.ExportFormat }
                MergeFiles = if ($null -ne $config.MergeFiles) { $config.MergeFiles } else { $script:DefaultConfig.MergeFiles }
                NoItems = if ($null -ne $config.NoItems) { $config.NoItems } else { $script:DefaultConfig.NoItems }
                NoItemVersions = if ($null -ne $config.NoItemVersions) { $config.NoItemVersions } else { $script:DefaultConfig.NoItemVersions }
            }
        } catch {
            return $script:DefaultConfig.Clone()
        }
    }
    return $script:DefaultConfig.Clone()
}

function Save-Config {
    param($Config)
    try {
        $Config | ConvertTo-Json | Set-Content $script:ConfigPath -Force
    } catch {
        Write-Warning "Failed to save config: $_"
    }
}
#endregion

#region Color Scheme (ShareGate-inspired)
$script:Colors = @{
    FormBackground = [System.Drawing.Color]::White
    HeaderTeal = [System.Drawing.Color]::FromArgb(0, 165, 181)        # #00A5B5
    DarkTeal = [System.Drawing.Color]::FromArgb(0, 122, 135)          # #007A87
    LightGray = [System.Drawing.Color]::FromArgb(224, 224, 224)       # #E0E0E0
    ButtonGreen = [System.Drawing.Color]::FromArgb(40, 167, 69)       # #28A745
    ButtonGreenHover = [System.Drawing.Color]::FromArgb(33, 136, 56)  # #218838
    ButtonGray = [System.Drawing.Color]::FromArgb(233, 236, 239)      # #E9ECEF
    TextDark = [System.Drawing.Color]::FromArgb(51, 51, 51)           # #333333
    TextMedium = [System.Drawing.Color]::FromArgb(102, 102, 102)      # #666666
    RowSuccess = [System.Drawing.Color]::FromArgb(232, 245, 233)      # Light green
    RowWarning = [System.Drawing.Color]::FromArgb(255, 249, 196)      # Light yellow
    RowError = [System.Drawing.Color]::FromArgb(255, 235, 238)        # Light red
}
#endregion

#region Load ShareGate Sessions
Write-Host "Loading ShareGate module and retrieving sessions..." -ForegroundColor Cyan
Write-Trace "Loading ShareGate module..."

try {
    # Attempt to load ShareGate module if not already loaded
    if (-not (Get-Module -Name ShareGate -ErrorAction SilentlyContinue)) {
        Write-Trace "ShareGate module not loaded, importing..."
        Import-Module ShareGate -ErrorAction Stop
        Write-Trace "ShareGate module imported successfully"
    } else {
        Write-Trace "ShareGate module already loaded"
    }

    Write-Trace "Calling Find-CopySessions..."
    $script:AllSessions = @(Find-CopySessions | Sort-Object StartDate -Descending)
    Write-Trace "Find-CopySessions returned $($script:AllSessions.Count) sessions"

    # Log first few sessions for debugging
    if ($script:AllSessions.Count -gt 0) {
        Write-Trace "Sample session data (first session):"
        $firstSession = $script:AllSessions[0]
        Write-Trace "  Id: '$($firstSession.Id)' (Type: $($firstSession.Id.GetType().FullName))"
        Write-Trace "  StartDate: $($firstSession.StartDate)"
        Write-Trace "  SourceTitle: $($firstSession.SourceTitle)"
        Write-Trace "  DestinationTitle: $($firstSession.DestinationTitle)"
        Write-Trace "  Details: $($firstSession.Details)"
    }

    Write-Host "$($script:AllSessions.Count) sessions found" -ForegroundColor Green
} catch {
    Write-Trace "ERROR loading ShareGate: $($_.Exception.Message)"
    Write-Trace "Stack trace: $($_.ScriptStackTrace)"
    [System.Windows.Forms.MessageBox]::Show(
        "Failed to load ShareGate sessions.`n`nError: $_`n`nPlease ensure the ShareGate module is installed and you have access to the ShareGate database.",
        "ShareGate Module Error",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    )
    exit 1
}

if ($script:AllSessions.Count -eq 0) {
    [System.Windows.Forms.MessageBox]::Show(
        "No migration sessions found in ShareGate.",
        "No Sessions",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    )
    exit 0
}
#endregion

#region Helper Functions
function Get-FilteredSessions {
    param(
        [datetime]$FromDate,
        [datetime]$ToDate,
        [string]$SearchText
    )

    $filtered = $script:AllSessions | Where-Object {
        $_.StartDate -ge $FromDate -and $_.StartDate -le $ToDate.AddDays(1).AddSeconds(-1)
    }

    if (-not [string]::IsNullOrWhiteSpace($SearchText)) {
        $searchLower = $SearchText.ToLower()
        $filtered = $filtered | Where-Object {
            $_.Id.ToLower().Contains($searchLower) -or
            $_.SourceTitle.ToLower().Contains($searchLower) -or
            $_.DestinationTitle.ToLower().Contains($searchLower)
        }
    }

    return $filtered
}

function Update-DataGridView {
    param(
        [System.Windows.Forms.DataGridView]$Grid,
        $Sessions,
        [hashtable]$CheckedState
    )

    $Grid.SuspendLayout()
    $Grid.Rows.Clear()

    foreach ($session in $Sessions) {
        $rowIndex = $Grid.Rows.Add()
        $row = $Grid.Rows[$rowIndex]

        # Preserve checked state or default to true
        $isChecked = if ($CheckedState.ContainsKey($session.Id)) { $CheckedState[$session.Id] } else { $true }

        $row.Cells["Select"].Value = $isChecked
        $row.Cells["SessionId"].Value = $session.Id
        $row.Cells["StartDate"].Value = $session.StartDate.ToString("MM/dd/yy h:mm tt")
        $row.Cells["Source"].Value = $session.SourceTitle
        $row.Cells["Destination"].Value = $session.DestinationTitle
        $row.Cells["Details"].Value = $session.Details

        # Store full session object in tag for reference
        $row.Tag = $session

        # Color rows based on status
        if ($session.Details -match "(\d+)\s+Errors?" -and [int]$Matches[1] -gt 0) {
            $row.DefaultCellStyle.BackColor = $script:Colors.RowError
        } elseif ($session.Details -match "(\d+)\s+Warnings?" -and [int]$Matches[1] -gt 0) {
            $row.DefaultCellStyle.BackColor = $script:Colors.RowWarning
        } else {
            $row.DefaultCellStyle.BackColor = $script:Colors.RowSuccess
        }

        # Set tooltips for truncated cells
        $row.Cells["Source"].ToolTipText = $session.SourceTitle
        $row.Cells["Destination"].ToolTipText = $session.DestinationTitle
    }

    $Grid.ResumeLayout()
}

function Update-SelectionLabel {
    param(
        [System.Windows.Forms.DataGridView]$Grid,
        [System.Windows.Forms.GroupBox]$GroupBox
    )

    $selected = 0
    $total = $Grid.Rows.Count

    foreach ($row in $Grid.Rows) {
        if ($row.Cells["Select"].Value -eq $true) {
            $selected++
        }
    }

    $GroupBox.Text = "Sessions ($selected selected of $total total)"
}

function Get-CheckedState {
    param([System.Windows.Forms.DataGridView]$Grid)

    $state = @{}
    foreach ($row in $Grid.Rows) {
        $sessionId = $row.Cells["SessionId"].Value
        $state[$sessionId] = $row.Cells["Select"].Value -eq $true
    }
    return $state
}
#endregion

#region Build Form
$config = Load-Config

# Main Form
$form = New-Object System.Windows.Forms.Form
$form.Text = "ShareGate Report Export"
$form.Size = New-Object System.Drawing.Size(920, 730)
$form.MinimumSize = New-Object System.Drawing.Size(700, 550)
$form.StartPosition = "CenterScreen"
$form.BackColor = $script:Colors.FormBackground
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$form.Padding = New-Object System.Windows.Forms.Padding(0, 0, 0, 15)

# Header Panel
$headerPanel = New-Object System.Windows.Forms.Panel
$headerPanel.Location = New-Object System.Drawing.Point(0, 0)
$headerPanel.Size = New-Object System.Drawing.Size(920, 60)
$headerPanel.BackColor = $script:Colors.HeaderTeal
$headerPanel.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($headerPanel)

# Header Title
$headerLabel = New-Object System.Windows.Forms.Label
$headerLabel.Text = "ShareGate Migration Report Export"
$headerLabel.Font = New-Object System.Drawing.Font("Segoe UI", 16, [System.Drawing.FontStyle]::Bold)
$headerLabel.ForeColor = [System.Drawing.Color]::White
$headerLabel.Location = New-Object System.Drawing.Point(20, 15)
$headerLabel.AutoSize = $true
$headerPanel.Controls.Add($headerLabel)

# Export Options GroupBox
$exportOptionsGroup = New-Object System.Windows.Forms.GroupBox
$exportOptionsGroup.Text = "Export Options"
$exportOptionsGroup.Location = New-Object System.Drawing.Point(15, 70)
$exportOptionsGroup.Size = New-Object System.Drawing.Size(180, 90)
$exportOptionsGroup.ForeColor = $script:Colors.DarkTeal
$exportOptionsGroup.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$exportOptionsGroup.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
$form.Controls.Add($exportOptionsGroup)

# Format Label
$formatLabel = New-Object System.Windows.Forms.Label
$formatLabel.Text = "Format:"
$formatLabel.Location = New-Object System.Drawing.Point(10, 25)
$formatLabel.Size = New-Object System.Drawing.Size(50, 20)
$formatLabel.ForeColor = $script:Colors.TextDark
$formatLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$exportOptionsGroup.Controls.Add($formatLabel)

# Format ComboBox
$formatCombo = New-Object System.Windows.Forms.ComboBox
$formatCombo.Location = New-Object System.Drawing.Point(65, 22)
$formatCombo.Size = New-Object System.Drawing.Size(100, 25)
$formatCombo.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$formatCombo.Items.AddRange(@("CSV", "Excel (.xlsx)"))
$formatCombo.SelectedIndex = if ($config.ExportFormat -eq "XLSX") { 1 } else { 0 }
$formatCombo.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$exportOptionsGroup.Controls.Add($formatCombo)

# Merge Checkbox
$mergeCheckbox = New-Object System.Windows.Forms.CheckBox
$mergeCheckbox.Text = "Merge files"
$mergeCheckbox.Location = New-Object System.Drawing.Point(10, 55)
$mergeCheckbox.Size = New-Object System.Drawing.Size(150, 20)
$mergeCheckbox.Checked = $config.MergeFiles
$mergeCheckbox.ForeColor = $script:Colors.TextDark
$mergeCheckbox.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$exportOptionsGroup.Controls.Add($mergeCheckbox)

# Date Range GroupBox
$dateRangeGroup = New-Object System.Windows.Forms.GroupBox
$dateRangeGroup.Text = "Date Range"
$dateRangeGroup.Location = New-Object System.Drawing.Point(205, 70)
$dateRangeGroup.Size = New-Object System.Drawing.Size(680, 90)
$dateRangeGroup.ForeColor = $script:Colors.DarkTeal
$dateRangeGroup.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$dateRangeGroup.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($dateRangeGroup)

# From Label
$fromLabel = New-Object System.Windows.Forms.Label
$fromLabel.Text = "From:"
$fromLabel.Location = New-Object System.Drawing.Point(10, 28)
$fromLabel.Size = New-Object System.Drawing.Size(40, 20)
$fromLabel.ForeColor = $script:Colors.TextDark
$fromLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($fromLabel)

# Calculate date range from sessions
$minDate = ($script:AllSessions | Measure-Object -Property StartDate -Minimum).Minimum
$maxDate = ($script:AllSessions | Measure-Object -Property StartDate -Maximum).Maximum

# From DatePicker
$fromDatePicker = New-Object System.Windows.Forms.DateTimePicker
$fromDatePicker.Location = New-Object System.Drawing.Point(55, 25)
$fromDatePicker.Size = New-Object System.Drawing.Size(130, 25)
$fromDatePicker.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
$fromDatePicker.Value = $minDate.Date
$fromDatePicker.MinDate = $minDate.Date
$fromDatePicker.MaxDate = $maxDate.Date
$fromDatePicker.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($fromDatePicker)

# To Label
$toLabel = New-Object System.Windows.Forms.Label
$toLabel.Text = "To:"
$toLabel.Location = New-Object System.Drawing.Point(200, 28)
$toLabel.Size = New-Object System.Drawing.Size(25, 20)
$toLabel.ForeColor = $script:Colors.TextDark
$toLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($toLabel)

# To DatePicker
$toDatePicker = New-Object System.Windows.Forms.DateTimePicker
$toDatePicker.Location = New-Object System.Drawing.Point(230, 25)
$toDatePicker.Size = New-Object System.Drawing.Size(130, 25)
$toDatePicker.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
$toDatePicker.Value = $maxDate.Date
$toDatePicker.MinDate = $minDate.Date
$toDatePicker.MaxDate = $maxDate.Date
$toDatePicker.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($toDatePicker)

# Filter Label
$filterLabel = New-Object System.Windows.Forms.Label
$filterLabel.Text = "Filter:"
$filterLabel.Location = New-Object System.Drawing.Point(10, 60)
$filterLabel.Size = New-Object System.Drawing.Size(40, 20)
$filterLabel.ForeColor = $script:Colors.TextDark
$filterLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($filterLabel)

# Filter TextBox
$filterTextBox = New-Object System.Windows.Forms.TextBox
$filterTextBox.Location = New-Object System.Drawing.Point(55, 57)
$filterTextBox.Size = New-Object System.Drawing.Size(250, 25)
$filterTextBox.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($filterTextBox)

# Clear Filter Button
$clearFilterButton = New-Object System.Windows.Forms.Button
$clearFilterButton.Text = "Clear"
$clearFilterButton.Location = New-Object System.Drawing.Point(315, 55)
$clearFilterButton.Size = New-Object System.Drawing.Size(60, 27)
$clearFilterButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$clearFilterButton.BackColor = $script:Colors.ButtonGray
$clearFilterButton.ForeColor = $script:Colors.TextDark
$clearFilterButton.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($clearFilterButton)

# Sessions GroupBox
$sessionsGroup = New-Object System.Windows.Forms.GroupBox
$sessionsGroup.Text = "Sessions (0 selected of 0 total)"
$sessionsGroup.Location = New-Object System.Drawing.Point(15, 170)
$sessionsGroup.Size = New-Object System.Drawing.Size(870, 330)
$sessionsGroup.ForeColor = $script:Colors.DarkTeal
$sessionsGroup.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$sessionsGroup.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($sessionsGroup)

# DataGridView
$dataGridView = New-Object System.Windows.Forms.DataGridView
$dataGridView.Location = New-Object System.Drawing.Point(10, 22)
$dataGridView.Size = New-Object System.Drawing.Size(850, 298)
$dataGridView.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$dataGridView.AllowUserToAddRows = $false
$dataGridView.AllowUserToDeleteRows = $false
$dataGridView.AllowUserToResizeRows = $false
$dataGridView.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::Fill
$dataGridView.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
$dataGridView.MultiSelect = $true
$dataGridView.RowHeadersVisible = $false
$dataGridView.BackgroundColor = [System.Drawing.Color]::White
$dataGridView.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$dataGridView.GridColor = $script:Colors.LightGray
$dataGridView.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dataGridView.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$dataGridView.ColumnHeadersDefaultCellStyle.BackColor = $script:Colors.HeaderTeal
$dataGridView.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::White
$dataGridView.EnableHeadersVisualStyles = $false
$dataGridView.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::AutoSize
$sessionsGroup.Controls.Add($dataGridView)

# Add Columns
$checkboxCol = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
$checkboxCol.Name = "Select"
$checkboxCol.HeaderText = ""
$checkboxCol.Width = 30
$checkboxCol.FillWeight = 8
$checkboxCol.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
$dataGridView.Columns.Add($checkboxCol) | Out-Null

$sessionIdCol = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$sessionIdCol.Name = "SessionId"
$sessionIdCol.HeaderText = "Session ID"
$sessionIdCol.FillWeight = 15
$sessionIdCol.ReadOnly = $true
$dataGridView.Columns.Add($sessionIdCol) | Out-Null

$startDateCol = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$startDateCol.Name = "StartDate"
$startDateCol.HeaderText = "Start Date"
$startDateCol.FillWeight = 18
$startDateCol.ReadOnly = $true
$dataGridView.Columns.Add($startDateCol) | Out-Null

$sourceCol = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$sourceCol.Name = "Source"
$sourceCol.HeaderText = "Source"
$sourceCol.FillWeight = 22
$sourceCol.ReadOnly = $true
$dataGridView.Columns.Add($sourceCol) | Out-Null

$destCol = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$destCol.Name = "Destination"
$destCol.HeaderText = "Destination"
$destCol.FillWeight = 22
$destCol.ReadOnly = $true
$dataGridView.Columns.Add($destCol) | Out-Null

$detailsCol = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$detailsCol.Name = "Details"
$detailsCol.HeaderText = "Details"
$detailsCol.FillWeight = 15
$detailsCol.ReadOnly = $true
$dataGridView.Columns.Add($detailsCol) | Out-Null

# Data Options GroupBox
$dataOptionsGroup = New-Object System.Windows.Forms.GroupBox
$dataOptionsGroup.Text = "Data Options"
$dataOptionsGroup.Location = New-Object System.Drawing.Point(15, 508)
$dataOptionsGroup.Size = New-Object System.Drawing.Size(870, 50)
$dataOptionsGroup.ForeColor = $script:Colors.DarkTeal
$dataOptionsGroup.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$dataOptionsGroup.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($dataOptionsGroup)

# NoItems Checkbox
$noItemsCheckbox = New-Object System.Windows.Forms.CheckBox
$noItemsCheckbox.Text = "Exclude item data (NoItems)"
$noItemsCheckbox.Location = New-Object System.Drawing.Point(15, 20)
$noItemsCheckbox.Size = New-Object System.Drawing.Size(220, 20)
$noItemsCheckbox.Checked = $config.NoItems
$noItemsCheckbox.ForeColor = $script:Colors.TextDark
$noItemsCheckbox.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dataOptionsGroup.Controls.Add($noItemsCheckbox)

# NoItemVersions Checkbox
$noItemVersionsCheckbox = New-Object System.Windows.Forms.CheckBox
$noItemVersionsCheckbox.Text = "Exclude version history (NoItemVersions)"
$noItemVersionsCheckbox.Location = New-Object System.Drawing.Point(260, 20)
$noItemVersionsCheckbox.Size = New-Object System.Drawing.Size(280, 20)
$noItemVersionsCheckbox.Checked = $config.NoItemVersions
$noItemVersionsCheckbox.ForeColor = $script:Colors.TextDark
$noItemVersionsCheckbox.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dataOptionsGroup.Controls.Add($noItemVersionsCheckbox)

# Output Folder Label
$outputLabel = New-Object System.Windows.Forms.Label
$outputLabel.Text = "Output:"
$outputLabel.Location = New-Object System.Drawing.Point(15, 565)
$outputLabel.Size = New-Object System.Drawing.Size(50, 20)
$outputLabel.ForeColor = $script:Colors.TextDark
$outputLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
$form.Controls.Add($outputLabel)

# Output Folder TextBox
$outputTextBox = New-Object System.Windows.Forms.TextBox
$outputTextBox.Location = New-Object System.Drawing.Point(70, 562)
$outputTextBox.Size = New-Object System.Drawing.Size(720, 25)
$outputTextBox.Text = $config.OutputFolder
$outputTextBox.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$outputTextBox.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($outputTextBox)

# Browse Button
$browseButton = New-Object System.Windows.Forms.Button
$browseButton.Text = "Browse..."
$browseButton.Location = New-Object System.Drawing.Point(800, 560)
$browseButton.Size = New-Object System.Drawing.Size(85, 27)
$browseButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$browseButton.BackColor = $script:Colors.ButtonGray
$browseButton.ForeColor = $script:Colors.TextDark
$browseButton.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$browseButton.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($browseButton)

# Progress Bar
$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(15, 590)
$progressBar.Size = New-Object System.Drawing.Size(870, 23)
$progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
$progressBar.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($progressBar)

# Status Label
$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Text = "Ready"
$statusLabel.Location = New-Object System.Drawing.Point(15, 616)
$statusLabel.Size = New-Object System.Drawing.Size(870, 20)
$statusLabel.ForeColor = $script:Colors.TextMedium
$statusLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($statusLabel)

# Button Panel
$buttonPanel = New-Object System.Windows.Forms.Panel
$buttonPanel.Location = New-Object System.Drawing.Point(15, 640)
$buttonPanel.Size = New-Object System.Drawing.Size(870, 35)
$buttonPanel.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($buttonPanel)

# Select All Button
$selectAllButton = New-Object System.Windows.Forms.Button
$selectAllButton.Text = "Select All"
$selectAllButton.Location = New-Object System.Drawing.Point(200, 0)
$selectAllButton.Size = New-Object System.Drawing.Size(100, 30)
$selectAllButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$selectAllButton.BackColor = $script:Colors.ButtonGray
$selectAllButton.ForeColor = $script:Colors.TextDark
$selectAllButton.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$buttonPanel.Controls.Add($selectAllButton)

# Deselect All Button
$deselectAllButton = New-Object System.Windows.Forms.Button
$deselectAllButton.Text = "Deselect All"
$deselectAllButton.Location = New-Object System.Drawing.Point(310, 0)
$deselectAllButton.Size = New-Object System.Drawing.Size(100, 30)
$deselectAllButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$deselectAllButton.BackColor = $script:Colors.ButtonGray
$deselectAllButton.ForeColor = $script:Colors.TextDark
$deselectAllButton.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$buttonPanel.Controls.Add($deselectAllButton)

# Export Button
$exportButton = New-Object System.Windows.Forms.Button
$exportButton.Text = "Export"
$exportButton.Location = New-Object System.Drawing.Point(530, 0)
$exportButton.Size = New-Object System.Drawing.Size(120, 30)
$exportButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$exportButton.BackColor = $script:Colors.ButtonGreen
$exportButton.ForeColor = [System.Drawing.Color]::White
$exportButton.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$exportButton.FlatAppearance.BorderSize = 0
$buttonPanel.Controls.Add($exportButton)

# Cancel Button
$cancelButton = New-Object System.Windows.Forms.Button
$cancelButton.Text = "Cancel"
$cancelButton.Location = New-Object System.Drawing.Point(660, 0)
$cancelButton.Size = New-Object System.Drawing.Size(100, 30)
$cancelButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$cancelButton.BackColor = $script:Colors.ButtonGray
$cancelButton.ForeColor = $script:Colors.TextDark
$cancelButton.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$buttonPanel.Controls.Add($cancelButton)
#endregion

#region Event Handlers
# Debounce timer for filter text
$script:FilterTimer = New-Object System.Windows.Forms.Timer
$script:FilterTimer.Interval = 300

$script:FilterTimer.Add_Tick({
    $script:FilterTimer.Stop()
    $checkedState = Get-CheckedState -Grid $dataGridView
    $filteredSessions = Get-FilteredSessions -FromDate $fromDatePicker.Value -ToDate $toDatePicker.Value -SearchText $filterTextBox.Text
    Update-DataGridView -Grid $dataGridView -Sessions $filteredSessions -CheckedState $checkedState
    Update-SelectionLabel -Grid $dataGridView -GroupBox $sessionsGroup
})

# Date picker events
$fromDatePicker.Add_ValueChanged({
    $script:FilterTimer.Stop()
    $script:FilterTimer.Start()
})

$toDatePicker.Add_ValueChanged({
    $script:FilterTimer.Stop()
    $script:FilterTimer.Start()
})

# Filter text event
$filterTextBox.Add_TextChanged({
    $script:FilterTimer.Stop()
    $script:FilterTimer.Start()
})

# Clear filter button
$clearFilterButton.Add_Click({
    $filterTextBox.Text = ""
    $fromDatePicker.Value = $minDate.Date
    $toDatePicker.Value = $maxDate.Date
})

# DataGridView cell value changed (for checkbox)
$dataGridView.Add_CellValueChanged({
    param($sender, $e)
    if ($e.ColumnIndex -eq 0) {
        Update-SelectionLabel -Grid $dataGridView -GroupBox $sessionsGroup
    }
})

# Need to commit edit immediately for checkbox
$dataGridView.Add_CurrentCellDirtyStateChanged({
    if ($dataGridView.IsCurrentCellDirty) {
        $dataGridView.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
    }
})

# Select All button
$selectAllButton.Add_Click({
    foreach ($row in $dataGridView.Rows) {
        $row.Cells["Select"].Value = $true
    }
    Update-SelectionLabel -Grid $dataGridView -GroupBox $sessionsGroup
})

# Deselect All button
$deselectAllButton.Add_Click({
    foreach ($row in $dataGridView.Rows) {
        $row.Cells["Select"].Value = $false
    }
    Update-SelectionLabel -Grid $dataGridView -GroupBox $sessionsGroup
})

# Browse button
$browseButton.Add_Click({
    $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
    $folderBrowser.Description = "Select output folder for ShareGate reports"
    $folderBrowser.SelectedPath = $outputTextBox.Text

    if ($folderBrowser.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $outputTextBox.Text = $folderBrowser.SelectedPath
    }
})

# Cancel button
$cancelButton.Add_Click({
    $form.Close()
})

# Export button hover effects
$exportButton.Add_MouseEnter({
    $exportButton.BackColor = $script:Colors.ButtonGreenHover
})

$exportButton.Add_MouseLeave({
    $exportButton.BackColor = $script:Colors.ButtonGreen
})

# Export button
$exportButton.Add_Click({
    Write-Trace "=== Export button clicked ==="

    # Get selected sessions
    Write-Trace "Gathering selected sessions from grid..."
    $selectedSessions = @()
    foreach ($row in $dataGridView.Rows) {
        if ($row.Cells["Select"].Value -eq $true) {
            $sessionId = $row.Cells["SessionId"].Value
            Write-Trace "  Selected row - SessionId from grid: '$sessionId' (Type: $($sessionId.GetType().FullName))"
            $session = $script:AllSessions | Where-Object { $_.Id -eq $sessionId }
            if ($session) {
                Write-Trace "  Found matching session - Id: '$($session.Id)' (Type: $($session.Id.GetType().FullName))"
                $selectedSessions += $session
            } else {
                Write-Trace "  WARNING: No matching session found for '$sessionId'"
            }
        }
    }
    Write-Trace "Total selected sessions: $($selectedSessions.Count)"

    if ($selectedSessions.Count -eq 0) {
        Write-Trace "No sessions selected - showing warning"
        [System.Windows.Forms.MessageBox]::Show(
            "Please select at least one session to export.",
            "No Selection",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        return
    }

    # Validate output folder
    $outputFolder = $outputTextBox.Text
    Write-Trace "Output folder: '$outputFolder'"
    if ([string]::IsNullOrWhiteSpace($outputFolder)) {
        Write-Trace "Output folder is empty - showing warning"
        [System.Windows.Forms.MessageBox]::Show(
            "Please specify an output folder.",
            "Missing Output Folder",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        return
    }

    # Create output folder if needed
    if (-not (Test-Path $outputFolder)) {
        Write-Trace "Creating output folder..."
        try {
            New-Item -ItemType Directory -Path $outputFolder -Force | Out-Null
            Write-Trace "Output folder created successfully"
        } catch {
            Write-Trace "ERROR creating folder: $_"
            [System.Windows.Forms.MessageBox]::Show(
                "Failed to create output folder: $_",
                "Error",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Error
            )
            return
        }
    }

    # Determine file extension
    $extension = if ($formatCombo.SelectedIndex -eq 1) { "xlsx" } else { "csv" }
    Write-Trace "Export format: $extension (ComboBox index: $($formatCombo.SelectedIndex))"
    Write-Trace "Merge files: $($mergeCheckbox.Checked)"
    Write-Trace "NoItems: $($noItemsCheckbox.Checked)"
    Write-Trace "NoItemVersions: $($noItemVersionsCheckbox.Checked)"

    # Disable controls during export
    $exportButton.Enabled = $false
    $cancelButton.Enabled = $false
    $selectAllButton.Enabled = $false
    $deselectAllButton.Enabled = $false
    $dataGridView.Enabled = $false

    try {
        $exportedFiles = @()

        if ($mergeCheckbox.Checked) {
            # Merged export - single file with all sessions using array of session IDs
            Write-Trace "=== Starting MERGED export ==="
            $statusLabel.Text = "Merging $($selectedSessions.Count) sessions..."
            $progressBar.Value = 0
            $progressBar.Maximum = 100
            [System.Windows.Forms.Application]::DoEvents()

            $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
            $outputPath = Join-Path $outputFolder "ShareGate_Merged_$timestamp.$extension"
            Write-Trace "Output path: $outputPath"

            # Build array of session IDs (not a comma-joined string)
            $sessionIdArray = @($selectedSessions | ForEach-Object { $_.Id })
            Write-Trace "Session ID array: $($sessionIdArray -join ', ')"
            Write-Trace "Session ID array type: $($sessionIdArray.GetType().FullName)"
            Write-Trace "Session ID array count: $($sessionIdArray.Count)"

            # Build export command
            $exportParams = @{
                SessionId = $sessionIdArray
                Path = $outputPath
                Overwrite = $true
            }

            if ($noItemsCheckbox.Checked) {
                $exportParams.NoItems = $true
            }
            if ($noItemVersionsCheckbox.Checked) {
                $exportParams.NoItemVersions = $true
            }

            Write-Trace "Export parameters:"
            foreach ($key in $exportParams.Keys) {
                $val = $exportParams[$key]
                $typeStr = if ($null -ne $val) { $val.GetType().FullName } else { "null" }
                Write-Trace "  $key = $val (Type: $typeStr)"
            }

            Write-Trace "Calling Export-Report with multiple SessionIds..."
            Export-Report @exportParams
            Write-Trace "Export-Report completed successfully"

            $exportedFiles += $outputPath
            $progressBar.Value = 100
            Write-Trace "Merged export completed: $outputPath"

        } else {
            # Individual exports
            Write-Trace "=== Starting INDIVIDUAL exports ==="
            $progressBar.Value = 0
            $progressBar.Maximum = $selectedSessions.Count

            $i = 0
            foreach ($session in $selectedSessions) {
                $i++
                Write-Trace "--- Exporting session $i of $($selectedSessions.Count) ---"
                Write-Trace "Session object type: $($session.GetType().FullName)"
                Write-Trace "Session.Id: '$($session.Id)'"

                $statusLabel.Text = "Exporting session $i of $($selectedSessions.Count): $($session.Id)..."
                [System.Windows.Forms.Application]::DoEvents()

                $outputPath = Join-Path $outputFolder "ShareGate_$($session.Id).$extension"
                Write-Trace "Output path: $outputPath"

                # Build export command - pass session OBJECT, not ID
                $exportParams = @{
                    Session = $session
                    Path = $outputPath
                    Overwrite = $true
                }

                if ($noItemsCheckbox.Checked) {
                    $exportParams.NoItems = $true
                }
                if ($noItemVersionsCheckbox.Checked) {
                    $exportParams.NoItemVersions = $true
                }

                Write-Trace "Export parameters:"
                foreach ($key in $exportParams.Keys) {
                    $val = $exportParams[$key]
                    $typeStr = if ($null -ne $val) { $val.GetType().FullName } else { "null" }
                    Write-Trace "  $key = $val (Type: $typeStr)"
                }

                Write-Trace "Calling Export-Report..."
                Export-Report @exportParams
                Write-Trace "Export-Report completed successfully for session $($session.Id)"
                $exportedFiles += $outputPath

                $progressBar.Value = $i
                [System.Windows.Forms.Application]::DoEvents()
            }
        }

        Write-Trace "=== All exports completed successfully ==="
        Write-Trace "Total files exported: $($exportedFiles.Count)"

        # Save config on successful export
        $newConfig = @{
            OutputFolder = $outputFolder
            ExportFormat = if ($formatCombo.SelectedIndex -eq 1) { "XLSX" } else { "CSV" }
            MergeFiles = $mergeCheckbox.Checked
            NoItems = $noItemsCheckbox.Checked
            NoItemVersions = $noItemVersionsCheckbox.Checked
        }
        Save-Config -Config $newConfig
        Write-Trace "Config saved"

        $statusLabel.Text = "Export complete!"

        # Success message
        $message = "Successfully exported $($exportedFiles.Count) file(s) to:`n$outputFolder"
        if ($mergeCheckbox.Checked) {
            $message = "Successfully merged $($selectedSessions.Count) sessions into:`n$($exportedFiles[0])"
        }

        $result = [System.Windows.Forms.MessageBox]::Show(
            "$message`n`nWould you like to open the output folder?",
            "Export Complete",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )

        if ($result -eq [System.Windows.Forms.DialogResult]::Yes) {
            Start-Process "explorer.exe" -ArgumentList $outputFolder
        }

    } catch {
        Write-Trace "=== EXPORT FAILED ==="
        Write-Trace "Exception Type: $($_.Exception.GetType().FullName)"
        Write-Trace "Exception Message: $($_.Exception.Message)"
        Write-Trace "Exception Source: $($_.Exception.Source)"
        Write-Trace "Stack Trace: $($_.ScriptStackTrace)"
        if ($_.Exception.InnerException) {
            Write-Trace "Inner Exception Type: $($_.Exception.InnerException.GetType().FullName)"
            Write-Trace "Inner Exception Message: $($_.Exception.InnerException.Message)"
        }

        $statusLabel.Text = "Export failed!"
        [System.Windows.Forms.MessageBox]::Show(
            "Export failed: $_",
            "Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
    } finally {
        Write-Trace "Re-enabling controls"
        # Re-enable controls
        $exportButton.Enabled = $true
        $cancelButton.Enabled = $true
        $selectAllButton.Enabled = $true
        $deselectAllButton.Enabled = $true
        $dataGridView.Enabled = $true
    }
})
#endregion

#region Initialize and Show Form
Write-Trace "Initializing DataGridView with $($script:AllSessions.Count) sessions..."
# Initial population of DataGridView
Update-DataGridView -Grid $dataGridView -Sessions $script:AllSessions -CheckedState @{}
Update-SelectionLabel -Grid $dataGridView -GroupBox $sessionsGroup
Write-Trace "DataGridView initialized. Rows: $($dataGridView.Rows.Count)"

# Show the form
Write-Trace "Showing form..."
[void]$form.ShowDialog()

# Cleanup
Write-Trace "Form closed. Cleaning up..."
$script:FilterTimer.Dispose()
$form.Dispose()
Write-Trace "Script completed."
#endregion
