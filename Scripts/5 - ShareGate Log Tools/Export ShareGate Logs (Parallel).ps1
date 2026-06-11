#Requires -Version 5.1
<#
.SYNOPSIS
    ShareGate Migration Report Export GUI - Parallel (multi-threaded) edition
.DESCRIPTION
    Same WinForms UX as "Export all ShareGate Logs.ps1" (session list, date / text
    filtering, batch selection, CSV / Excel output, NoItems / NoItemVersions options),
    but individual session exports run concurrently across a runspace pool instead of
    one-at-a-time.

    The "trick" (borrowed from "Multi-threaded export.ps1"):
      - A [runspacefactory]::CreateRunspacePool spreads Export-Report calls across N
        background threads.
      - Each export retries with exponential backoff + jitter and treats ShareGate's
        transient "Collection was modified" / "Object reference not set" errors as
        contention (skipped, not failed - re-run to pick them up).
      - The UI thread is never blocked: a System.Windows.Forms.Timer polls the pool,
        drains completed jobs, advances the progress bar, and submits replacements
        (with a stagger gate to reduce startup contention).

    Merge mode stays a single Export-Report call (one merged file) but still runs off
    the UI thread so the window stays responsive.
.NOTES
    Author: Denis Molodtsov
    Requires: ShareGate (Sharegate) PowerShell module + ShareGate desktop installed.
    Do NOT run multiple instances against the same ShareGate database at once.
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

Write-Trace "Script starting (parallel edition)..."
#endregion

#region Configuration
$script:ConfigPath = Join-Path $PSScriptRoot "Export-ShareGate-Config-Parallel.json"
$script:DefaultConfig = @{
    OutputFolder   = Join-Path $PSScriptRoot "ShareGate Logs"
    ExportFormat   = "CSV"
    MergeFiles     = $false
    NoItems        = $false
    NoItemVersions = $false
    Threads        = 4
    StaggerSeconds = 2
}

function Load-Config {
    if (Test-Path $script:ConfigPath) {
        try {
            $config = Get-Content $script:ConfigPath -Raw | ConvertFrom-Json
            return @{
                OutputFolder   = if ($config.OutputFolder) { $config.OutputFolder } else { $script:DefaultConfig.OutputFolder }
                ExportFormat   = if ($config.ExportFormat) { $config.ExportFormat } else { $script:DefaultConfig.ExportFormat }
                MergeFiles     = if ($null -ne $config.MergeFiles) { $config.MergeFiles } else { $script:DefaultConfig.MergeFiles }
                NoItems        = if ($null -ne $config.NoItems) { $config.NoItems } else { $script:DefaultConfig.NoItems }
                NoItemVersions = if ($null -ne $config.NoItemVersions) { $config.NoItemVersions } else { $script:DefaultConfig.NoItemVersions }
                Threads        = if ($config.Threads) { [int]$config.Threads } else { $script:DefaultConfig.Threads }
                StaggerSeconds = if ($null -ne $config.StaggerSeconds) { [int]$config.StaggerSeconds } else { $script:DefaultConfig.StaggerSeconds }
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
    FormBackground   = [System.Drawing.Color]::White
    HeaderTeal       = [System.Drawing.Color]::FromArgb(0, 165, 181)        # #00A5B5
    DarkTeal         = [System.Drawing.Color]::FromArgb(0, 122, 135)        # #007A87
    LightGray        = [System.Drawing.Color]::FromArgb(224, 224, 224)      # #E0E0E0
    ButtonGreen      = [System.Drawing.Color]::FromArgb(40, 167, 69)        # #28A745
    ButtonGreenHover = [System.Drawing.Color]::FromArgb(33, 136, 56)        # #218838
    ButtonGray       = [System.Drawing.Color]::FromArgb(233, 236, 239)      # #E9ECEF
    TextDark         = [System.Drawing.Color]::FromArgb(51, 51, 51)         # #333333
    TextMedium       = [System.Drawing.Color]::FromArgb(102, 102, 102)      # #666666
    RowSuccess       = [System.Drawing.Color]::FromArgb(232, 245, 233)      # Light green
    RowWarning       = [System.Drawing.Color]::FromArgb(255, 249, 196)      # Light yellow
    RowError         = [System.Drawing.Color]::FromArgb(255, 235, 238)      # Light red
}
#endregion

#region Load ShareGate module + sessions
Write-Host "Loading ShareGate module and retrieving sessions..." -ForegroundColor Cyan
Write-Trace "Resolving ShareGate module..."

# Resolve the module path ONCE here so the background runspaces can import it the same
# way (ShareGate's manifest uses relative nested-module paths - importing by full .psd1
# path from its own folder via Push-Location avoids the "no valid module was found" trap).
$script:SGModulePath = $null
$script:SGModuleDir  = $null

try {
    $sgInfo = Get-Module -ListAvailable -Name Sharegate | Select-Object -First 1
    if (-not $sgInfo) {
        # Fall back to the simple name; some installs register it differently.
        $sgInfo = Get-Module -ListAvailable -Name ShareGate | Select-Object -First 1
    }
    if (-not $sgInfo) {
        throw "ShareGate PowerShell module not found. Is ShareGate desktop installed?"
    }

    $script:SGModulePath = $sgInfo.Path
    $script:SGModuleDir  = Split-Path -Parent $sgInfo.Path
    Write-Trace "ShareGate module path: $script:SGModulePath"

    if (-not (Get-Module -Name Sharegate -ErrorAction SilentlyContinue)) {
        Write-Trace "Importing ShareGate module (Push-Location to install dir)..."
        Push-Location $script:SGModuleDir
        try {
            Import-Module $script:SGModulePath -ErrorAction Stop
        } finally {
            Pop-Location
        }
        Write-Trace "ShareGate module imported successfully"
    } else {
        Write-Trace "ShareGate module already loaded"
    }

    Write-Trace "Calling Find-CopySessions..."
    $script:AllSessions = @(Find-CopySessions | Sort-Object StartDate -Descending)
    Write-Trace "Find-CopySessions returned $($script:AllSessions.Count) sessions"

    if ($script:AllSessions.Count -gt 0) {
        $firstSession = $script:AllSessions[0]
        Write-Trace "Sample session - Id: '$($firstSession.Id)' StartDate: $($firstSession.StartDate)"
    }

    Write-Host "$($script:AllSessions.Count) sessions found" -ForegroundColor Green
} catch {
    Write-Trace "ERROR loading ShareGate: $($_.Exception.Message)"
    Write-Trace "Stack trace: $($_.ScriptStackTrace)"
    [System.Windows.Forms.MessageBox]::Show(
        "Failed to load ShareGate sessions.`n`nError: $($_.Exception.Message)`n`nPlease ensure the ShareGate module is installed and you have access to the ShareGate database. If you see an 'update of your local ShareGate user data is required' message, open the ShareGate desktop app once, let it sync, close it, then re-run.",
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

        $isChecked = if ($CheckedState.ContainsKey($session.Id)) { $CheckedState[$session.Id] } else { $true }

        $row.Cells["Select"].Value = $isChecked
        $row.Cells["SessionId"].Value = $session.Id
        $row.Cells["StartDate"].Value = $session.StartDate.ToString("MM/dd/yy h:mm tt")
        $row.Cells["Source"].Value = $session.SourceTitle
        $row.Cells["Destination"].Value = $session.DestinationTitle
        $row.Cells["Details"].Value = $session.Details

        $row.Tag = $session

        if ($session.Details -match "(\d+)\s+Errors?" -and [int]$Matches[1] -gt 0) {
            $row.DefaultCellStyle.BackColor = $script:Colors.RowError
        } elseif ($session.Details -match "(\d+)\s+Warnings?" -and [int]$Matches[1] -gt 0) {
            $row.DefaultCellStyle.BackColor = $script:Colors.RowWarning
        } else {
            $row.DefaultCellStyle.BackColor = $script:Colors.RowSuccess
        }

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

# Sanitize a session id / title into a safe Windows file name fragment.
function Get-SafeFileNameFragment {
    param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return "Unnamed" }
    $clean = $Name -replace '[^A-Za-z0-9\-_]', '_'
    $clean = ($clean -replace '_+', '_').Trim('_')
    if ([string]::IsNullOrWhiteSpace($clean)) { $clean = "Unnamed" }
    if ($clean.Length -gt 80) { $clean = $clean.Substring(0, 80).Trim('_') }
    return $clean
}

# Build (and BeginInvoke) one runspace export job. $Spec carries the work item.
# Returns a tracking object the polling timer drains later.
function New-SGExportJob {
    param(
        [System.Management.Automation.Runspaces.RunspacePool]$Pool,
        [hashtable]$Spec,
        [string]$SGModulePath,
        [string]$SGModuleDir
    )

    $ps = [powershell]::Create()
    $ps.RunspacePool = $Pool

    [void]$ps.AddScript({
        param(
            [string[]]$SessionIds,
            [string]$ExportPath,
            [bool]$NoItems,
            [bool]$NoItemVersions,
            [string]$SGModulePath,
            [string]$SGModuleDir
        )

        $out = [pscustomobject]@{
            ExportPath = $ExportPath
            Exported   = $false
            Reason     = ""
        }

        # ShareGate transient errors under concurrency - treat as contention, not failure.
        $contentionPatterns = @(
            "Collection was modified",
            "Object reference not set to an instance of an object"
        )

        try {
            # Import by full .psd1 path from its own dir (relative nested-module trap).
            if ($SGModuleDir -and (Test-Path $SGModuleDir)) {
                Push-Location $SGModuleDir
                try { Import-Module $SGModulePath -Force -ErrorAction Stop }
                finally { Pop-Location }
            } else {
                Import-Module Sharegate -Force -ErrorAction Stop
            }

            $exportParams = @{
                SessionId = $SessionIds
                Path      = $ExportPath
                Overwrite = $true
            }
            if ($NoItems)        { $exportParams.NoItems = $true }
            if ($NoItemVersions) { $exportParams.NoItemVersions = $true }

            $maxRetries = 3
            $lastError = ""
            $lastIsContention = $false
            for ($attempt = 1; $attempt -le $maxRetries; $attempt++) {
                try {
                    # Suppress Export-Report's own pipeline output so the runspace
                    # returns ONLY our $out status object (otherwise EndInvoke hands
                    # back a collection and the status object gets lost).
                    Export-Report @exportParams | Out-Null
                    $out.Exported = $true
                    $out.Reason = "Exported"
                    break
                } catch {
                    $lastError = $_.Exception.Message
                    $lastIsContention = $false
                    foreach ($cp in $contentionPatterns) {
                        if ($lastError -match [regex]::Escape($cp)) {
                            $lastIsContention = $true
                            break
                        }
                    }
                    if ($attempt -lt $maxRetries) {
                        $baseDelay = $attempt * 3
                        $jitter = Get-Random -Minimum 1 -Maximum 5
                        Start-Sleep -Seconds ($baseDelay + $jitter)
                    }
                }
            }

            if (-not $out.Exported) {
                if ($lastIsContention) { $out.Reason = "CONTENTION_SKIP" }
                else { $out.Reason = $lastError }
            }
            return $out
        } catch {
            $out.Reason = $_.Exception.Message
            return $out
        }
    })

    [void]$ps.AddArgument([string[]]$Spec.SessionIds)
    [void]$ps.AddArgument([string]$Spec.ExportPath)
    [void]$ps.AddArgument([bool]$Spec.NoItems)
    [void]$ps.AddArgument([bool]$Spec.NoItemVersions)
    [void]$ps.AddArgument([string]$SGModulePath)
    [void]$ps.AddArgument([string]$SGModuleDir)

    $handle = $ps.BeginInvoke()
    return [pscustomobject]@{
        PowerShell  = $ps
        Handle      = $handle
        Spec        = $Spec
    }
}
#endregion

#region Build Form
$config = Load-Config

$form = New-Object System.Windows.Forms.Form
$form.Text = "ShareGate Report Export (Parallel)"
$form.Size = New-Object System.Drawing.Size(920, 730)
$form.MinimumSize = New-Object System.Drawing.Size(700, 580)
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

$headerLabel = New-Object System.Windows.Forms.Label
$headerLabel.Text = "ShareGate Report Export - Parallel"
$headerLabel.Font = New-Object System.Drawing.Font("Segoe UI", 16, [System.Drawing.FontStyle]::Bold)
$headerLabel.ForeColor = [System.Drawing.Color]::White
$headerLabel.Location = New-Object System.Drawing.Point(20, 15)
$headerLabel.AutoSize = $true
$headerPanel.Controls.Add($headerLabel)

# Export Options GroupBox
$exportOptionsGroup = New-Object System.Windows.Forms.GroupBox
$exportOptionsGroup.Text = "Export Options"
$exportOptionsGroup.Location = New-Object System.Drawing.Point(15, 70)
$exportOptionsGroup.Size = New-Object System.Drawing.Size(180, 130)
$exportOptionsGroup.ForeColor = $script:Colors.DarkTeal
$exportOptionsGroup.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$exportOptionsGroup.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
$form.Controls.Add($exportOptionsGroup)

$formatLabel = New-Object System.Windows.Forms.Label
$formatLabel.Text = "Format:"
$formatLabel.Location = New-Object System.Drawing.Point(10, 25)
$formatLabel.Size = New-Object System.Drawing.Size(50, 20)
$formatLabel.ForeColor = $script:Colors.TextDark
$formatLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$exportOptionsGroup.Controls.Add($formatLabel)

$formatCombo = New-Object System.Windows.Forms.ComboBox
$formatCombo.Location = New-Object System.Drawing.Point(65, 22)
$formatCombo.Size = New-Object System.Drawing.Size(100, 25)
$formatCombo.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$formatCombo.Items.AddRange(@("CSV", "Excel (.xlsx)"))
$formatCombo.SelectedIndex = if ($config.ExportFormat -eq "XLSX") { 1 } else { 0 }
$formatCombo.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$exportOptionsGroup.Controls.Add($formatCombo)

$mergeCheckbox = New-Object System.Windows.Forms.CheckBox
$mergeCheckbox.Text = "Merge into one file"
$mergeCheckbox.Location = New-Object System.Drawing.Point(10, 55)
$mergeCheckbox.Size = New-Object System.Drawing.Size(160, 20)
$mergeCheckbox.Checked = $config.MergeFiles
$mergeCheckbox.ForeColor = $script:Colors.TextDark
$mergeCheckbox.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$exportOptionsGroup.Controls.Add($mergeCheckbox)

# Threads label + numeric (the parallel control)
$threadsLabel = New-Object System.Windows.Forms.Label
$threadsLabel.Text = "Threads:"
$threadsLabel.Location = New-Object System.Drawing.Point(10, 85)
$threadsLabel.Size = New-Object System.Drawing.Size(55, 20)
$threadsLabel.ForeColor = $script:Colors.TextDark
$threadsLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$exportOptionsGroup.Controls.Add($threadsLabel)

$threadsNumeric = New-Object System.Windows.Forms.NumericUpDown
$threadsNumeric.Location = New-Object System.Drawing.Point(65, 83)
$threadsNumeric.Size = New-Object System.Drawing.Size(50, 25)
$threadsNumeric.Minimum = 1
$threadsNumeric.Maximum = 10
$threadsNumeric.Value = [Math]::Min(10, [Math]::Max(1, [int]$config.Threads))
$threadsNumeric.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$exportOptionsGroup.Controls.Add($threadsNumeric)

# Stagger label + numeric
$staggerLabel = New-Object System.Windows.Forms.Label
$staggerLabel.Text = "Stagger (s):"
$staggerLabel.Location = New-Object System.Drawing.Point(10, 110)
$staggerLabel.Size = New-Object System.Drawing.Size(70, 20)
$staggerLabel.ForeColor = $script:Colors.TextDark
$staggerLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$exportOptionsGroup.Controls.Add($staggerLabel)

$staggerNumeric = New-Object System.Windows.Forms.NumericUpDown
$staggerNumeric.Location = New-Object System.Drawing.Point(80, 108)
$staggerNumeric.Size = New-Object System.Drawing.Size(45, 25)
$staggerNumeric.Minimum = 0
$staggerNumeric.Maximum = 30
$staggerNumeric.Value = [Math]::Min(30, [Math]::Max(0, [int]$config.StaggerSeconds))
$staggerNumeric.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$exportOptionsGroup.Controls.Add($staggerNumeric)

# Date Range GroupBox
$dateRangeGroup = New-Object System.Windows.Forms.GroupBox
$dateRangeGroup.Text = "Date Range"
$dateRangeGroup.Location = New-Object System.Drawing.Point(205, 70)
$dateRangeGroup.Size = New-Object System.Drawing.Size(680, 90)
$dateRangeGroup.ForeColor = $script:Colors.DarkTeal
$dateRangeGroup.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$dateRangeGroup.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($dateRangeGroup)

$fromLabel = New-Object System.Windows.Forms.Label
$fromLabel.Text = "From:"
$fromLabel.Location = New-Object System.Drawing.Point(10, 28)
$fromLabel.Size = New-Object System.Drawing.Size(40, 20)
$fromLabel.ForeColor = $script:Colors.TextDark
$fromLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($fromLabel)

$minDate = ($script:AllSessions | Measure-Object -Property StartDate -Minimum).Minimum
$maxDate = ($script:AllSessions | Measure-Object -Property StartDate -Maximum).Maximum

$fromDatePicker = New-Object System.Windows.Forms.DateTimePicker
$fromDatePicker.Location = New-Object System.Drawing.Point(55, 25)
$fromDatePicker.Size = New-Object System.Drawing.Size(130, 25)
$fromDatePicker.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
$fromDatePicker.Value = $minDate.Date
$fromDatePicker.MinDate = $minDate.Date
$fromDatePicker.MaxDate = $maxDate.Date
$fromDatePicker.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($fromDatePicker)

$toLabel = New-Object System.Windows.Forms.Label
$toLabel.Text = "To:"
$toLabel.Location = New-Object System.Drawing.Point(200, 28)
$toLabel.Size = New-Object System.Drawing.Size(25, 20)
$toLabel.ForeColor = $script:Colors.TextDark
$toLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($toLabel)

$toDatePicker = New-Object System.Windows.Forms.DateTimePicker
$toDatePicker.Location = New-Object System.Drawing.Point(230, 25)
$toDatePicker.Size = New-Object System.Drawing.Size(130, 25)
$toDatePicker.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
$toDatePicker.Value = $maxDate.Date
$toDatePicker.MinDate = $minDate.Date
$toDatePicker.MaxDate = $maxDate.Date
$toDatePicker.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($toDatePicker)

$filterLabel = New-Object System.Windows.Forms.Label
$filterLabel.Text = "Filter:"
$filterLabel.Location = New-Object System.Drawing.Point(10, 60)
$filterLabel.Size = New-Object System.Drawing.Size(40, 20)
$filterLabel.ForeColor = $script:Colors.TextDark
$filterLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($filterLabel)

$filterTextBox = New-Object System.Windows.Forms.TextBox
$filterTextBox.Location = New-Object System.Drawing.Point(55, 57)
$filterTextBox.Size = New-Object System.Drawing.Size(250, 25)
$filterTextBox.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dateRangeGroup.Controls.Add($filterTextBox)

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
$sessionsGroup.Location = New-Object System.Drawing.Point(15, 205)
$sessionsGroup.Size = New-Object System.Drawing.Size(870, 295)
$sessionsGroup.ForeColor = $script:Colors.DarkTeal
$sessionsGroup.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$sessionsGroup.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($sessionsGroup)

$dataGridView = New-Object System.Windows.Forms.DataGridView
$dataGridView.Location = New-Object System.Drawing.Point(10, 22)
$dataGridView.Size = New-Object System.Drawing.Size(850, 263)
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

$noItemsCheckbox = New-Object System.Windows.Forms.CheckBox
$noItemsCheckbox.Text = "Exclude item data (NoItems)"
$noItemsCheckbox.Location = New-Object System.Drawing.Point(15, 20)
$noItemsCheckbox.Size = New-Object System.Drawing.Size(220, 20)
$noItemsCheckbox.Checked = $config.NoItems
$noItemsCheckbox.ForeColor = $script:Colors.TextDark
$noItemsCheckbox.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dataOptionsGroup.Controls.Add($noItemsCheckbox)

$noItemVersionsCheckbox = New-Object System.Windows.Forms.CheckBox
$noItemVersionsCheckbox.Text = "Exclude version history (NoItemVersions)"
$noItemVersionsCheckbox.Location = New-Object System.Drawing.Point(260, 20)
$noItemVersionsCheckbox.Size = New-Object System.Drawing.Size(280, 20)
$noItemVersionsCheckbox.Checked = $config.NoItemVersions
$noItemVersionsCheckbox.ForeColor = $script:Colors.TextDark
$noItemVersionsCheckbox.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$dataOptionsGroup.Controls.Add($noItemVersionsCheckbox)

# Output Folder
$outputLabel = New-Object System.Windows.Forms.Label
$outputLabel.Text = "Output:"
$outputLabel.Location = New-Object System.Drawing.Point(15, 565)
$outputLabel.Size = New-Object System.Drawing.Size(50, 20)
$outputLabel.ForeColor = $script:Colors.TextDark
$outputLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
$form.Controls.Add($outputLabel)

$outputTextBox = New-Object System.Windows.Forms.TextBox
$outputTextBox.Location = New-Object System.Drawing.Point(70, 562)
$outputTextBox.Size = New-Object System.Drawing.Size(720, 25)
$outputTextBox.Text = $config.OutputFolder
$outputTextBox.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$outputTextBox.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($outputTextBox)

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

$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(15, 590)
$progressBar.Size = New-Object System.Drawing.Size(870, 23)
$progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
$progressBar.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($progressBar)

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

$selectAllButton = New-Object System.Windows.Forms.Button
$selectAllButton.Text = "Select All"
$selectAllButton.Location = New-Object System.Drawing.Point(200, 0)
$selectAllButton.Size = New-Object System.Drawing.Size(100, 30)
$selectAllButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$selectAllButton.BackColor = $script:Colors.ButtonGray
$selectAllButton.ForeColor = $script:Colors.TextDark
$selectAllButton.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$buttonPanel.Controls.Add($selectAllButton)

$deselectAllButton = New-Object System.Windows.Forms.Button
$deselectAllButton.Text = "Deselect All"
$deselectAllButton.Location = New-Object System.Drawing.Point(310, 0)
$deselectAllButton.Size = New-Object System.Drawing.Size(100, 30)
$deselectAllButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$deselectAllButton.BackColor = $script:Colors.ButtonGray
$deselectAllButton.ForeColor = $script:Colors.TextDark
$deselectAllButton.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$buttonPanel.Controls.Add($deselectAllButton)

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

$cancelButton = New-Object System.Windows.Forms.Button
$cancelButton.Text = "Close"
$cancelButton.Location = New-Object System.Drawing.Point(660, 0)
$cancelButton.Size = New-Object System.Drawing.Size(100, 30)
$cancelButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$cancelButton.BackColor = $script:Colors.ButtonGray
$cancelButton.ForeColor = $script:Colors.TextDark
$cancelButton.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$buttonPanel.Controls.Add($cancelButton)
#endregion

#region Parallel export state (script scope - shared between Export click and the poll timer)
$script:ExportInProgress = $false
$script:CancelRequested  = $false
$script:Pool             = $null
$script:ExportJobs       = $null   # System.Collections.Generic.List[object]
$script:ExportQueue      = @()     # array of work-item hashtables
$script:QueueIndex       = 0
$script:MaxParallel      = 1
$script:StaggerSeconds   = 0
$script:NextSubmitTime   = $null
$script:OutputFolder     = ""
$script:ErrorCsvPath     = ""
$script:IsMergeMode      = $false
$script:MergeFilePath    = ""

# Counters
$script:TotalToProcess   = 0
$script:CompletedCount   = 0
$script:ExportedOk       = 0
$script:ExportFailed     = 0
$script:ContentionSkipped = 0

$script:ExportTimer = New-Object System.Windows.Forms.Timer
$script:ExportTimer.Interval = 250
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

$fromDatePicker.Add_ValueChanged({
    $script:FilterTimer.Stop()
    $script:FilterTimer.Start()
})

$toDatePicker.Add_ValueChanged({
    $script:FilterTimer.Stop()
    $script:FilterTimer.Start()
})

$filterTextBox.Add_TextChanged({
    $script:FilterTimer.Stop()
    $script:FilterTimer.Start()
})

$clearFilterButton.Add_Click({
    $filterTextBox.Text = ""
    $fromDatePicker.Value = $minDate.Date
    $toDatePicker.Value = $maxDate.Date
})

$dataGridView.Add_CellValueChanged({
    param($sender, $e)
    if ($e.ColumnIndex -eq 0) {
        Update-SelectionLabel -Grid $dataGridView -GroupBox $sessionsGroup
    }
})

$dataGridView.Add_CurrentCellDirtyStateChanged({
    if ($dataGridView.IsCurrentCellDirty) {
        $dataGridView.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
    }
})

$selectAllButton.Add_Click({
    foreach ($row in $dataGridView.Rows) {
        $row.Cells["Select"].Value = $true
    }
    Update-SelectionLabel -Grid $dataGridView -GroupBox $sessionsGroup
})

$deselectAllButton.Add_Click({
    foreach ($row in $dataGridView.Rows) {
        $row.Cells["Select"].Value = $false
    }
    Update-SelectionLabel -Grid $dataGridView -GroupBox $sessionsGroup
})

$browseButton.Add_Click({
    $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
    $folderBrowser.Description = "Select output folder for ShareGate reports"
    $folderBrowser.SelectedPath = $outputTextBox.Text

    if ($folderBrowser.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $outputTextBox.Text = $folderBrowser.SelectedPath
    }
})

# Close / Stop button. While exporting it acts as Stop; otherwise it closes the form.
$cancelButton.Add_Click({
    if ($script:ExportInProgress) {
        Write-Trace "Stop requested by user"
        $script:CancelRequested = $true
        $statusLabel.Text = "Stopping... waiting for running threads to finish"
        $cancelButton.Enabled = $false
    } else {
        $form.Close()
    }
})

$exportButton.Add_MouseEnter({
    if ($exportButton.Enabled) { $exportButton.BackColor = $script:Colors.ButtonGreenHover }
})
$exportButton.Add_MouseLeave({
    if ($exportButton.Enabled) { $exportButton.BackColor = $script:Colors.ButtonGreen }
})

# Re-enable controls + tear down pool when an export run finishes (or is stopped).
function Complete-ExportRun {
    Write-Trace "=== Completing export run ==="
    $script:ExportTimer.Stop()

    if ($null -ne $script:Pool) {
        try { $script:Pool.Close() } catch {}
        try { $script:Pool.Dispose() } catch {}
        $script:Pool = $null
    }
    $script:ExportInProgress = $false

    # Restore controls
    $exportButton.Enabled = $true
    $exportButton.Text = "Export"
    $exportButton.BackColor = $script:Colors.ButtonGreen
    $cancelButton.Enabled = $true
    $cancelButton.Text = "Close"
    $selectAllButton.Enabled = $true
    $deselectAllButton.Enabled = $true
    $dataGridView.Enabled = $true
    $formatCombo.Enabled = $true
    $mergeCheckbox.Enabled = $true
    $threadsNumeric.Enabled = $true
    $staggerNumeric.Enabled = $true
    $noItemsCheckbox.Enabled = $true
    $noItemVersionsCheckbox.Enabled = $true
    $progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous

    # Persist config
    $newConfig = @{
        OutputFolder   = $script:OutputFolder
        ExportFormat   = if ($formatCombo.SelectedIndex -eq 1) { "XLSX" } else { "CSV" }
        MergeFiles     = $mergeCheckbox.Checked
        NoItems        = $noItemsCheckbox.Checked
        NoItemVersions = $noItemVersionsCheckbox.Checked
        Threads        = [int]$threadsNumeric.Value
        StaggerSeconds = [int]$staggerNumeric.Value
    }
    Save-Config -Config $newConfig

    $summary = "OK=$($script:ExportedOk)  Failed=$($script:ExportFailed)  Skipped(contention)=$($script:ContentionSkipped)"
    if ($script:CancelRequested) {
        $statusLabel.Text = "Stopped. $summary"
    } else {
        $statusLabel.Text = "Export complete. $summary"
    }

    $msg = ""
    if ($script:IsMergeMode -and $script:ExportedOk -gt 0) {
        $msg = "Merged $($script:TotalToProcess) job(s) into:`n$script:MergeFilePath`n`n$summary"
    } else {
        $msg = "Exported $($script:ExportedOk) file(s) to:`n$script:OutputFolder`n`n$summary"
    }
    if ($script:ExportFailed -gt 0 -or $script:ContentionSkipped -gt 0) {
        $msg += "`n`nSome exports failed or were skipped due to ShareGate contention."
        $msg += "`nRe-run Export to retry them."
        if (Test-Path $script:ErrorCsvPath) {
            $msg += "`nError details: $script:ErrorCsvPath"
        }
    }

    $icon = if ($script:ExportFailed -gt 0) { [System.Windows.Forms.MessageBoxIcon]::Warning } else { [System.Windows.Forms.MessageBoxIcon]::Information }
    $result = [System.Windows.Forms.MessageBox]::Show(
        "$msg`n`nWould you like to open the output folder?",
        "Export Finished",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        $icon
    )
    if ($result -eq [System.Windows.Forms.DialogResult]::Yes) {
        Start-Process "explorer.exe" -ArgumentList $script:OutputFolder
    }
}

# Submit as many jobs as the pool and the stagger gate currently allow.
function Submit-PendingJobs {
    while ($script:QueueIndex -lt $script:ExportQueue.Count -and
           $script:ExportJobs.Count -lt $script:MaxParallel) {

        if ($script:StaggerSeconds -gt 0 -and $script:ExportJobs.Count -gt 0) {
            if ((Get-Date) -lt $script:NextSubmitTime) { break }
        }

        $spec = $script:ExportQueue[$script:QueueIndex]
        $job = New-SGExportJob -Pool $script:Pool -Spec $spec -SGModulePath $script:SGModulePath -SGModuleDir $script:SGModuleDir
        $script:ExportJobs.Add($job)
        $script:QueueIndex++
        $script:NextSubmitTime = (Get-Date).AddSeconds($script:StaggerSeconds)

        # Only one submission per tick when staggering, so the gate has effect.
        if ($script:StaggerSeconds -gt 0) { break }
    }
}

# Poll the runspace pool, drain completed jobs, update UI, submit replacements.
$script:ExportTimer.Add_Tick({
    # Drain completed jobs
    for ($j = $script:ExportJobs.Count - 1; $j -ge 0; $j--) {
        $job = $script:ExportJobs[$j]
        if (-not $job.Handle.IsCompleted) { continue }

        $result = $null
        try {
            $result = $job.PowerShell.EndInvoke($job.Handle)
        } catch {
            $result = [pscustomobject]@{ ExportPath = $job.Spec.ExportPath; Exported = $false; Reason = $_.Exception.Message }
        }
        try { $job.PowerShell.Dispose() } catch {}
        $script:ExportJobs.RemoveAt($j)

        # EndInvoke returns a collection; grab the single result object.
        $r = $result
        if ($r -is [System.Collections.IEnumerable] -and $r -isnot [string]) {
            foreach ($item in $r) { $r = $item; break }
        }

        if ($null -ne $r -and $r.Exported) {
            $script:ExportedOk++
        } elseif ($null -ne $r -and $r.Reason -eq "CONTENTION_SKIP") {
            $script:ContentionSkipped++
        } else {
            $script:ExportFailed++
            $reason = if ($null -ne $r) { $r.Reason } else { "Unknown error" }
            $path   = if ($null -ne $r) { $r.ExportPath } else { $job.Spec.ExportPath }
            try {
                [pscustomobject]@{
                    TimeStamp    = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
                    DisplayName  = $job.Spec.DisplayName
                    ExportPath   = $path
                    ErrorMessage = $reason
                } | Export-Csv -Path $script:ErrorCsvPath -NoTypeInformation -Append -Encoding UTF8
            } catch {
                Write-Trace "Failed to write error CSV: $($_.Exception.Message)"
            }
        }

        $script:CompletedCount++
    }

    # Update progress / status
    if (-not $script:IsMergeMode) {
        if ($script:CompletedCount -le $progressBar.Maximum) {
            $progressBar.Value = $script:CompletedCount
        }
    }
    $running = $script:ExportJobs.Count
    $statusLabel.Text = "Exporting: $($script:CompletedCount)/$($script:TotalToProcess) done  |  OK=$($script:ExportedOk) Fail=$($script:ExportFailed) Skip=$($script:ContentionSkipped)  |  $running running"

    # Submit more work unless stopping
    if (-not $script:CancelRequested) {
        Submit-PendingJobs
    }

    # Done? (queue drained or stopped) and no jobs in flight
    $queueDone = ($script:QueueIndex -ge $script:ExportQueue.Count) -or $script:CancelRequested
    if ($queueDone -and $script:ExportJobs.Count -eq 0) {
        if (-not $script:IsMergeMode) { $progressBar.Value = $progressBar.Maximum }
        Complete-ExportRun
    }
})

# Export button - sets up the queue + pool, then hands control to the poll timer.
$exportButton.Add_Click({
    if ($script:ExportInProgress) { return }
    Write-Trace "=== Export button clicked ==="

    # Gather selected sessions
    $selectedSessions = @()
    foreach ($row in $dataGridView.Rows) {
        if ($row.Cells["Select"].Value -eq $true) {
            $sessionId = $row.Cells["SessionId"].Value
            $session = $script:AllSessions | Where-Object { $_.Id -eq $sessionId } | Select-Object -First 1
            if ($session) { $selectedSessions += $session }
        }
    }
    Write-Trace "Total selected sessions: $($selectedSessions.Count)"

    if ($selectedSessions.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show(
            "Please select at least one session to export.",
            "No Selection",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        return
    }

    # Validate / create output folder
    $script:OutputFolder = $outputTextBox.Text
    if ([string]::IsNullOrWhiteSpace($script:OutputFolder)) {
        [System.Windows.Forms.MessageBox]::Show(
            "Please specify an output folder.",
            "Missing Output Folder",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        return
    }
    try {
        if (-not (Test-Path $script:OutputFolder)) {
            New-Item -ItemType Directory -Path $script:OutputFolder -Force | Out-Null
        }
        $errorFolder = Join-Path $script:OutputFolder "Errors"
        if (-not (Test-Path $errorFolder)) {
            New-Item -ItemType Directory -Path $errorFolder -Force | Out-Null
        }
        $script:ErrorCsvPath = Join-Path $errorFolder "Errors-LogExport.csv"
        # Start each run with a clean error log so stale failures don't carry over.
        if (Test-Path $script:ErrorCsvPath) { Remove-Item $script:ErrorCsvPath -Force -ErrorAction SilentlyContinue }
    } catch {
        [System.Windows.Forms.MessageBox]::Show(
            "Failed to create output folder: $($_.Exception.Message)",
            "Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
        return
    }

    $extension       = if ($formatCombo.SelectedIndex -eq 1) { "xlsx" } else { "csv" }
    $noItems         = [bool]$noItemsCheckbox.Checked
    $noItemVersions  = [bool]$noItemVersionsCheckbox.Checked
    $script:IsMergeMode    = [bool]$mergeCheckbox.Checked
    $script:StaggerSeconds = [int]$staggerNumeric.Value

    # Build the work queue
    $script:ExportQueue = @()
    if ($script:IsMergeMode) {
        # Single merged export - one job, one thread.
        $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
        $script:MergeFilePath = Join-Path $script:OutputFolder "ShareGate_Merged_$timestamp.$extension"
        $idArray = @($selectedSessions | ForEach-Object { [string]$_.Id })
        $script:ExportQueue += @{
            SessionIds     = $idArray
            ExportPath     = $script:MergeFilePath
            DisplayName    = "Merged ($($idArray.Count) sessions)"
            NoItems        = $noItems
            NoItemVersions = $noItemVersions
        }
        $script:MaxParallel = 1
    } else {
        foreach ($session in $selectedSessions) {
            $idStr = [string]$session.Id
            $frag  = Get-SafeFileNameFragment -Name $idStr
            $path  = Join-Path $script:OutputFolder "ShareGate_$frag.$extension"
            $script:ExportQueue += @{
                SessionIds     = @($idStr)
                ExportPath     = $path
                DisplayName    = $idStr
                NoItems        = $noItems
                NoItemVersions = $noItemVersions
            }
        }
        $script:MaxParallel = [int]$threadsNumeric.Value
    }

    # Reset counters / state
    $script:QueueIndex        = 0
    $script:TotalToProcess    = $script:ExportQueue.Count
    $script:CompletedCount    = 0
    $script:ExportedOk        = 0
    $script:ExportFailed      = 0
    $script:ContentionSkipped = 0
    $script:CancelRequested   = $false
    $script:NextSubmitTime    = Get-Date
    $script:ExportJobs        = New-Object System.Collections.Generic.List[object]

    Write-Trace "Queue: $($script:TotalToProcess) job(s), MaxParallel=$($script:MaxParallel), Stagger=$($script:StaggerSeconds)s, Merge=$($script:IsMergeMode)"

    # Create the runspace pool
    try {
        $script:Pool = [runspacefactory]::CreateRunspacePool(1, $script:MaxParallel)
        $script:Pool.Open()
    } catch {
        [System.Windows.Forms.MessageBox]::Show(
            "Failed to create runspace pool: $($_.Exception.Message)",
            "Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
        return
    }

    # Lock UI for the run
    $script:ExportInProgress = $true
    $exportButton.Enabled = $false
    $exportButton.BackColor = $script:Colors.ButtonGray
    $cancelButton.Text = "Stop"
    $selectAllButton.Enabled = $false
    $deselectAllButton.Enabled = $false
    $dataGridView.Enabled = $false
    $formatCombo.Enabled = $false
    $mergeCheckbox.Enabled = $false
    $threadsNumeric.Enabled = $false
    $staggerNumeric.Enabled = $false
    $noItemsCheckbox.Enabled = $false
    $noItemVersionsCheckbox.Enabled = $false

    # Progress bar style
    if ($script:IsMergeMode) {
        $progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
        $progressBar.MarqueeAnimationSpeed = 30
    } else {
        $progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
        $progressBar.Minimum = 0
        $progressBar.Maximum = $script:TotalToProcess
        $progressBar.Value = 0
    }

    $statusLabel.Text = "Starting $($script:TotalToProcess) export job(s) across $($script:MaxParallel) thread(s)..."

    # Prime the first batch and let the timer take over.
    Submit-PendingJobs
    $script:ExportTimer.Start()
})

# If the user closes the window mid-run, stop the pool cleanly.
$form.Add_FormClosing({
    param($sender, $e)
    if ($script:ExportInProgress) {
        $confirm = [System.Windows.Forms.MessageBox]::Show(
            "An export is still running. Stop it and close?",
            "Export In Progress",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question
        )
        if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) {
            $e.Cancel = $true
            return
        }
        $script:CancelRequested = $true
        $script:ExportTimer.Stop()
        if ($null -ne $script:ExportJobs) {
            foreach ($job in $script:ExportJobs) {
                try { $job.PowerShell.Stop() } catch {}
                try { $job.PowerShell.Dispose() } catch {}
            }
        }
        if ($null -ne $script:Pool) {
            try { $script:Pool.Close() } catch {}
            try { $script:Pool.Dispose() } catch {}
            $script:Pool = $null
        }
    }
})
#endregion

#region Initialize and Show Form
Write-Trace "Initializing DataGridView with $($script:AllSessions.Count) sessions..."
Update-DataGridView -Grid $dataGridView -Sessions $script:AllSessions -CheckedState @{}
Update-SelectionLabel -Grid $dataGridView -GroupBox $sessionsGroup
Write-Trace "DataGridView initialized. Rows: $($dataGridView.Rows.Count)"

Write-Trace "Showing form..."
[void]$form.ShowDialog()

Write-Trace "Form closed. Cleaning up..."
$script:FilterTimer.Dispose()
$script:ExportTimer.Dispose()
if ($null -ne $script:Pool) {
    try { $script:Pool.Close() } catch {}
    try { $script:Pool.Dispose() } catch {}
}
$form.Dispose()
Write-Trace "Script completed."
#endregion
