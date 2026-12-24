<#
.SYNOPSIS
    Main window of DP Content Manager, a tool that shows and repairs Configuration Manager distribution point content.

.DESCRIPTION
    Sidebar navigation across three views (DPs, Content, Status Issues),
    inline action bar (Refresh, filter, status filter, exports), modal
    dialogs for Options, Redistribute, Remove from DP, Validate. Status
    Issues view is a triage list of every (DP, content) pair currently in
    a non-OK state.

    Requirements:
      - PowerShell 5.1
      - .NET Framework 4.7.2+
      - MahApps.Metro DLLs in .\Lib\
      - DPContentMgrCommon module under .\Module\
      - Configuration Manager console (provides the ConfigurationManager module with Get-CMDistributionPoint and the other cmdlets)

.NOTES
    ScriptName : start-dpcontentmgr.ps1
    Version    : 2026.12.24.0036
    Updated    : 2026-11-06
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidGlobalVars', '', Justification='Per feedback_ps_wpf_handler_rules.md and PS51-WPF-001..003: $global: survives closure scope-strip.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification='WPF event handler scriptblocks bind positional sender/args ($s, $e).')]
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

$__txDir = Join-Path $PSScriptRoot 'Logs'
try {
    if (-not (Test-Path -LiteralPath $__txDir)) { New-Item -ItemType Directory -Path $__txDir -Force | Out-Null }
    $__tx = Join-Path $__txDir ('DPCM-startup-{0}.txt' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    Start-Transcript -LiteralPath $__tx -Force | Out-Null
} catch { $null = $_ }

if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $psExe = (Get-Process -Id $PID).Path
    # This guard runs before the module imports, so SuiteCommon can be missing here.
    if (-not (Get-Command -Name Get-SuiteStaRelaunchArgument -ErrorAction SilentlyContinue)) {
        Import-Module (Join-Path $PSScriptRoot 'Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking
    }
    $fwd   = Get-SuiteStaRelaunchArgument -ScriptPath $PSCommandPath -BoundParameter $PSBoundParameters -Prefix @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA')
    Start-Process -FilePath $psExe -ArgumentList $fwd | Out-Null
    try { Stop-Transcript | Out-Null } catch { $null = $_ }
    exit 0
}

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

$libDir = Join-Path $PSScriptRoot 'Lib'
if (-not (Test-Path -LiteralPath $libDir)) { throw "Lib/ directory not found at: $libDir." }
Get-ChildItem -LiteralPath $libDir -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'Microsoft.Xaml.Behaviors.dll'))
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'ControlzEx.dll'))
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'MahApps.Metro.dll'))

$__modulePath = Join-Path $PSScriptRoot 'Module\DPContentMgrCommon.psd1'
if (-not (Test-Path -LiteralPath $__modulePath)) { throw "Shared module not found at: $__modulePath" }
Import-Module -Name $__modulePath -Force -DisableNameChecking

$global:PrefsPath = Join-Path $PSScriptRoot 'DPContentMgr.prefs.json'

# The site is chosen in the suite launcher. With a site, the first start copies the old site data into
# sites\<SITE>\tools\dp-content-manager (old files stay). With no site the tool keeps its old paths.
$script:Site = Resolve-SuiteToolSite -Tool 'dp-content-manager' -ToolRoot $PSScriptRoot -LegacyPrefsPath $global:PrefsPath

function Get-DpcmPreferences {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Returns the full preferences hashtable by design.')]
    param()
    $site = if ($script:Site) { $script:Site } else { [pscustomobject]@{ Active = $false } }
    # With a site, SiteCode and SMSProvider come from the prefs of the site. The other keys stay in the old file.
    return Read-SuiteToolPrefs -Path $global:PrefsPath -Site $site -SiteKeys @('SiteCode', 'SMSProvider') -Defaults @{ DarkMode = $true; SiteCode = ''; SMSProvider = '' }
}
function Save-DpcmPreferences {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Writes the full preferences hashtable by design.')]
    param([Parameter(Mandatory)][hashtable]$Prefs)
    $site = if ($script:Site) { $script:Site } else { [pscustomobject]@{ Active = $false } }
    if (-not (Save-SuiteToolPrefs -Path $global:PrefsPath -Settings $Prefs -Site $site -SiteKeys @('SiteCode', 'SMSProvider'))) { try { Write-Log 'The settings were not saved completely. The next save tries again.' -Level WARN -Quiet } catch { $null = $_ } }
}
$global:Prefs = Get-DpcmPreferences

# The suite launcher hands its site code and provider to each tool it starts. With a site, the site decides and
# these two variables are ignored here. With no site, a value saved in this tool wins and the variable fills an empty one.
if (-not $script:Site.Active) {
    if (-not $global:Prefs.SiteCode    -and $env:SUITE_CM_SITECODE) { $global:Prefs.SiteCode    = [string]$env:SUITE_CM_SITECODE }
    if (-not $global:Prefs.SMSProvider -and $env:SUITE_CM_PROVIDER) { $global:Prefs.SMSProvider = [string]$env:SUITE_CM_PROVIDER }
}

$script:ToolLogPath = Join-Path $__txDir ('DPCM-{0}.log' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
Initialize-Logging -LogPath $script:ToolLogPath
if ($script:Site.Active) { Write-Log ('Site {0}; data in {1}' -f $script:Site.SiteFolder, $script:Site.ToolFolder) }
elseif ($script:Site.Reason -and $script:Site.Reason -notlike 'No site is chosen*') { Write-Log ('No site data folder: {0}' -f $script:Site.Reason) }

$xamlPath = Join-Path $PSScriptRoot 'MainWindow.xaml'
[xml]$xaml = Get-Content -LiteralPath $xamlPath -Raw
$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [System.Windows.Markup.XamlReader]::Load($reader)

$txtAppTitle        = $window.FindName('txtAppTitle')
$txtVersion         = $window.FindName('txtVersion')
# Installed version: the script header is the single source of truth for the
# sidebar label and the About panel.
$script:AppVersion = '0.0.0'
foreach ($headerLine in (Get-Content -LiteralPath $PSCommandPath -TotalCount 80)) {
    if ($headerLine -match '^\s*Version\s*:\s*([0-9][0-9\.]*[0-9])\s*$') { $script:AppVersion = $Matches[1]; break }
}
if ($txtVersion) { $txtVersion.Text = 'v' + $script:AppVersion }
$txtThemeLabel      = $window.FindName('txtThemeLabel')
$toggleTheme        = $window.FindName('toggleTheme')

$btnViewDPs          = $window.FindName('btnViewDPs')
$btnViewContent      = $window.FindName('btnViewContent')
$btnViewStatusIssues = $window.FindName('btnViewStatusIssues')
$btnOptions          = $window.FindName('btnOptions')

$txtModuleTitle    = $window.FindName('txtModuleTitle')
$txtModuleSubtitle = $window.FindName('txtModuleSubtitle')

$btnRefresh      = $window.FindName('btnRefresh')
$txtFilter       = $window.FindName('txtFilter')
$cboStatusFilter = $window.FindName('cboStatusFilter')
$btnExportCsv    = $window.FindName('btnExportCsv')
$btnExportHtml   = $window.FindName('btnExportHtml')

$viewDPs          = $window.FindName('viewDPs')
$viewContent      = $window.FindName('viewContent')
$viewStatusIssues = $window.FindName('viewStatusIssues')

$gridDPs          = $window.FindName('gridDPs')
$txtDPDetail      = $window.FindName('txtDPDetail')

$gridContent       = $window.FindName('gridContent')
$gridContentPerDP  = $window.FindName('gridContentPerDP')
$btnRedistribute   = $window.FindName('btnRedistribute')
$btnRemoveFromDP   = $window.FindName('btnRemoveFromDP')
$btnValidate       = $window.FindName('btnValidate')

$gridStatusIssues       = $window.FindName('gridStatusIssues')
$btnRedistributeIssues  = $window.FindName('btnRedistributeIssues')
$btnRemoveIssues        = $window.FindName('btnRemoveIssues')
$txtIssueCount          = $window.FindName('txtIssueCount')

$progressOverlay  = $window.FindName('progressOverlay')
$btnCancelWork     = $window.FindName('btnCancelWork')
$txtProgressTitle = $window.FindName('txtProgressTitle')
$txtProgressStep  = $window.FindName('txtProgressStep')

$lblLogOutput = $window.FindName('lblLogOutput')
$txtLog       = $window.FindName('txtLog')
$txtStatus    = $window.FindName('txtStatus')

$null = $txtAppTitle, $txtVersion

function Add-LogLine {
    param([Parameter(Mandatory)][string]$Message)
    $ts = (Get-Date).ToString('HH:mm:ss')
    $line = '{0}  {1}' -f $ts, $Message
    if ([string]::IsNullOrWhiteSpace($txtLog.Text)) { $txtLog.Text = $line }
    else { $txtLog.AppendText([Environment]::NewLine + $line) }
    $txtLog.ScrollToEnd()
}

function Set-StatusText {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates an in-window TextBlock only.')]
    param([Parameter(Mandatory)][string]$Text)
    $txtStatus.Text = $Text
}

function Sync-FooterSite {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates an in-window TextBlock only.')]
    param()
    try { Update-SuiteFooter -Window $window -SiteCode ([string]$global:Prefs.SiteCode) -SiteServer ([string]$global:Prefs.SMSProvider) }
    catch { Write-Log ('Footer: {0}' -f $_.Exception.Message) -Level ERROR -Quiet; Add-LogLine 'The footer failed. The log file has the details.' }
}

# === Title-bar drag fallback (PS51-WPF-033): SuiteCommon owns the hook ===
Install-TitleBarDragFallback -Window $window

# === Theme (palette, sidebar, title bar, dialogs: SuiteCommon) ===
[void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Dark.Steel')

$script:ViewButtons = @(
    @{ Name = 'DPs';            Button = $btnViewDPs }
    @{ Name = 'Content';        Button = $btnViewContent }
    @{ Name = 'Status Issues';  Button = $btnViewStatusIssues }
)
$script:ActiveView = 'DPs'

# Every button that is not a sidebar button takes the shared button theme (SuiteCommon Set-ButtonTheme).
$script:WorkflowButtons = @($btnRefresh, $btnCancelWork, $btnExportCsv, $btnExportHtml, $btnRedistribute, $btnRemoveFromDP, $btnValidate, $btnRedistributeIssues, $btnRemoveIssues)

Initialize-SuiteTheme -Window $window `
    -IsDarkGetter { [bool]$global:Prefs['DarkMode'] } `
    -ActiveViewGetter { $script:ActiveView } `
    -ViewButtons $script:ViewButtons `
    -OptionsButton $btnOptions `
    -LogLabel $lblLogOutput `
    -WorkflowButtons $script:WorkflowButtons `
    -OptionsButtons @()

# A dialog button takes the look of a themed toolbar button, so it matches in both themes.
function Set-DialogButtonTheme {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window brush properties only.')]
    param([Parameter(Mandatory)]$Dialog, [Parameter(Mandatory)][string[]]$Name)
    foreach ($n in $Name) {
        $b = $Dialog.FindName($n)
        if (-not $b) { continue }
        $b.Background  = $btnRefresh.Background
        $b.BorderBrush = $btnRefresh.BorderBrush
        if ($btnRefresh.ReadLocalValue([System.Windows.Controls.Control]::ForegroundProperty) -eq [System.Windows.DependencyProperty]::UnsetValue) { $b.ClearValue([System.Windows.Controls.Control]::ForegroundProperty) }
        else { $b.Foreground = $btnRefresh.Foreground }
    }
}

$__startIsDark = [bool]$global:Prefs['DarkMode']
$toggleTheme.IsOn = $__startIsDark
$txtThemeLabel.Text = if ($__startIsDark) { 'Dark Theme' } else { 'Light Theme' }
Update-SidebarButtonTheme
Set-ButtonTheme
# The title bar brushes and the accent and neutral button templates of the window, for the theme at start-up.
Update-TitleBarBrushes

$toggleTheme.Add_Toggled({
    $isDark = [bool]$toggleTheme.IsOn
    if ($isDark) { [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Dark.Steel'); $txtThemeLabel.Text = 'Dark Theme' }
    else         { [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Light.Blue'); $txtThemeLabel.Text = 'Light Theme' }
    $global:Prefs['DarkMode'] = $isDark
    Save-DpcmPreferences -Prefs $global:Prefs
    Update-SidebarButtonTheme
    Set-ButtonTheme
    Update-TitleBarBrushes
    Add-LogLine ('Theme: {0}' -f $(if ($isDark) { 'dark' } else { 'light' }))
})

# === View switching ===
$script:ViewMeta = @{
    'DPs'           = @{ Title = 'DPs';            Subtitle = 'Content totals for each distribution point: installed, in progress and failed.' }
    'Content'       = @{ Title = 'Content';        Subtitle = 'Distribution status of each content object. Select a row to see its status on each distribution point.' }
    'Status Issues' = @{ Title = 'Status Issues';  Subtitle = 'Each distribution point and content pair that is not in the Success state. Select several rows for a bulk action.' }
}
function Set-ActiveView {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='In-window Visibility + header text only.')]
    param([Parameter(Mandatory)][ValidateSet('DPs','Content','Status Issues')][string]$View)
    $script:ActiveView = $View
    $viewDPs.Visibility          = if ($View -eq 'DPs')           { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $viewContent.Visibility      = if ($View -eq 'Content')       { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $viewStatusIssues.Visibility = if ($View -eq 'Status Issues') { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $meta = $script:ViewMeta[$View]
    if ($meta) {
        $txtModuleTitle.Text    = $meta.Title
        $txtModuleSubtitle.Text = $meta.Subtitle
    }
    Update-SidebarButtonTheme
    Update-ActionBarVisibility
    Update-Filter
    Update-StatusBarSummary
}
$btnViewDPs.Add_Click({          Set-ActiveView -View 'DPs'           })
$btnViewContent.Add_Click({      Set-ActiveView -View 'Content'       })
$btnViewStatusIssues.Add_Click({ Set-ActiveView -View 'Status Issues' })

# === Crash handlers ===
$global:__crashLog = Join-Path $__txDir ('DPCM-crash-{0}.txt' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
$global:__writeCrash = {
    param($Source, $Exception)
    try {
        $lines = @(('=== ' + $Source + ' @ ' + (Get-Date -Format 'o') + ' ==='))
        $lines += ('Type   : ' + $Exception.GetType().FullName)
        $lines += ('Message: ' + $Exception.Message)
        $lines += ([string]$Exception.StackTrace).Split([Environment]::NewLine)
        [System.IO.File]::AppendAllText($global:__crashLog, (($lines -join [Environment]::NewLine) + [Environment]::NewLine))
    } catch { $null = $_ }
}
$window.Dispatcher.Add_UnhandledException({ param($s, $e) & $global:__writeCrash 'DispatcherUnhandledException' $e.Exception; $e.Handled = $false })
[AppDomain]::CurrentDomain.Add_UnhandledException({ param($s, $e) & $global:__writeCrash 'AppDomainUnhandledException' ([Exception]$e.ExceptionObject) })

# === State ===
$script:RawDPs            = @()
$script:RawContent        = @()
$script:RawStatus         = @()
$script:DPRows            = @()
$script:ContentRows       = @()
$script:StatusIssueRows   = @()
$script:LastRefreshTime   = $null
$script:IsConnectedFromBg = $false

# === Action bar visibility ===
function Update-ActionBarVisibility {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Toggles in-window Visibility.')]
    param()
    switch ($script:ActiveView) {
        'DPs' {
            $cboStatusFilter.Visibility = [System.Windows.Visibility]::Visible
            $txtFilter.Visibility       = [System.Windows.Visibility]::Visible
            $btnExportCsv.Visibility    = [System.Windows.Visibility]::Visible
            $btnExportHtml.Visibility   = [System.Windows.Visibility]::Visible
            $txtFilter.Tag              = 'Filter by DP name...'
            $cboStatusFilter.Items.Clear()
            foreach ($it in @('All','Healthy Only','Has Failures','Has In-Progress')) {
                $cboItem = New-Object System.Windows.Controls.ComboBoxItem
                $cboItem.Content = $it
                if ($it -eq 'All') { $cboItem.IsSelected = $true }
                [void]$cboStatusFilter.Items.Add($cboItem)
            }
        }
        'Content' {
            $cboStatusFilter.Visibility = [System.Windows.Visibility]::Visible
            $txtFilter.Visibility       = [System.Windows.Visibility]::Visible
            $btnExportCsv.Visibility    = [System.Windows.Visibility]::Visible
            $btnExportHtml.Visibility   = [System.Windows.Visibility]::Visible
            $txtFilter.Tag              = 'Filter by content name or PackageID...'
            $cboStatusFilter.Items.Clear()
            foreach ($it in @('All','Application','Package','SU Deployment Pkg','Boot Image','OS Image','Driver Package','Task Sequence')) {
                $cboItem = New-Object System.Windows.Controls.ComboBoxItem
                $cboItem.Content = $it
                if ($it -eq 'All') { $cboItem.IsSelected = $true }
                [void]$cboStatusFilter.Items.Add($cboItem)
            }
        }
        'Status Issues' {
            $cboStatusFilter.Visibility = [System.Windows.Visibility]::Visible
            $txtFilter.Visibility       = [System.Windows.Visibility]::Visible
            $btnExportCsv.Visibility    = [System.Windows.Visibility]::Visible
            $btnExportHtml.Visibility   = [System.Windows.Visibility]::Visible
            $txtFilter.Tag              = 'Filter by DP or content name...'
            $cboStatusFilter.Items.Clear()
            foreach ($it in @('All','Failed Only','In Progress Only')) {
                $cboItem = New-Object System.Windows.Controls.ComboBoxItem
                $cboItem.Content = $it
                if ($it -eq 'All') { $cboItem.IsSelected = $true }
                [void]$cboStatusFilter.Items.Add($cboItem)
            }
        }
    }
    [MahApps.Metro.Controls.TextBoxHelper]::SetWatermark($txtFilter, [string]$txtFilter.Tag)
}

function Update-StatusBarSummary {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='In-window TextBlock update.')]
    param()
    $parts = @()
    if ($script:IsConnectedFromBg -and $global:Prefs.SiteCode) { $parts += "Connected to $($global:Prefs.SiteCode)" }
    elseif (-not $global:Prefs.SiteCode -or -not $global:Prefs.SMSProvider) { $parts += 'Open Options to configure site code and SMS Provider' }
    else { $parts += 'Ready. Select Refresh.' }
    if (@($script:RawDPs).Count -gt 0)          { $parts += ('{0} DPs' -f @($script:RawDPs).Count) }
    if (@($script:RawContent).Count -gt 0)      { $parts += ('{0} content' -f @($script:RawContent).Count) }
    if (@($script:StatusIssueRows).Count -gt 0) { $parts += ('{0} issues' -f @($script:StatusIssueRows).Count) }
    if ($script:LastRefreshTime) { $parts += ('last refresh {0}' -f $script:LastRefreshTime.ToString('HH:mm:ss')) }
    Set-StatusText ($parts -join '   |   ')
}

# === Filter ===
function Get-StatusFilterValue {
    if (-not $cboStatusFilter.SelectedItem) { return 'All' }
    $item = $cboStatusFilter.SelectedItem
    if ($item -is [System.Windows.Controls.ComboBoxItem]) { return [string]$item.Content }
    return [string]$item
}
function Update-Filter {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Recomputes ItemsSource on the active grid.')]
    param()
    $needle = ([string]$txtFilter.Text).Trim().ToLowerInvariant()
    $statusFilter = Get-StatusFilterValue
    switch ($script:ActiveView) {
        'DPs' {
            $rows = $script:DPRows
            if ($needle) { $rows = @($rows | Where-Object { ([string]$_.ServerName).ToLowerInvariant().Contains($needle) }) }
            switch ($statusFilter) {
                'Healthy Only'    { $rows = @($rows | Where-Object { [int]$_.FailedCount -eq 0 -and [int]$_.InProgressCount -eq 0 }) }
                'Has Failures'    { $rows = @($rows | Where-Object { [int]$_.FailedCount -gt 0 }) }
                'Has In-Progress' { $rows = @($rows | Where-Object { [int]$_.InProgressCount -gt 0 }) }
            }
            $gridDPs.ItemsSource = $rows
        }
        'Content' {
            $rows = $script:ContentRows
            if ($needle) {
                $rows = @($rows | Where-Object {
                    ([string]$_.Name).ToLowerInvariant().Contains($needle) -or
                    ([string]$_.PackageID).ToLowerInvariant().Contains($needle)
                })
            }
            if ($statusFilter -ne 'All') {
                $rows = @($rows | Where-Object { ([string]$_.ContentType) -eq $statusFilter })
            }
            $gridContent.ItemsSource = $rows
        }
        'Status Issues' {
            $rows = $script:StatusIssueRows
            if ($needle) {
                $rows = @($rows | Where-Object {
                    ([string]$_.DPName).ToLowerInvariant().Contains($needle) -or
                    ([string]$_.ContentName).ToLowerInvariant().Contains($needle)
                })
            }
            switch ($statusFilter) {
                'Failed Only'      { $rows = @($rows | Where-Object { [int]$_.State -in 3,6 }) }
                'In Progress Only' { $rows = @($rows | Where-Object { [int]$_.State -in 1,2,4,5,7 }) }
            }
            $gridStatusIssues.ItemsSource = $rows
            $txtIssueCount.Text = ('{0} issue rows' -f @($rows).Count)
        }
    }
}
$txtFilter.Add_TextChanged({ Update-Filter })
$cboStatusFilter.Add_SelectionChanged({ Update-Filter })

# === Detail panels ===
$gridDPs.Add_SelectionChanged({
    $row = $gridDPs.SelectedItem
    if (-not $row) { $txtDPDetail.Text = 'Select a distribution point to see its content totals and storage analysis.'; return }
    $lines = @(
        ('DP:               {0}' -f $row.ServerName),
        ('Site:             {0}' -f $row.SiteCode),
        ('Pull DP:          {0}' -f $row.IsPullDP),
        ('Total Content:    {0}' -f $row.TotalContent),
        ('Installed:        {0}' -f $row.InstalledCount),
        ('In Progress:      {0}' -f $row.InProgressCount),
        ('Failed:           {0}' -f $row.FailedCount),
        ('Pct Complete:     {0}' -f $row.PctComplete)
    )
    if ($row.PSObject.Properties['TotalSizeGB']) {
        $lines += ('Total Storage:    {0} GB' -f $row.TotalSizeGB)
    }
    $txtDPDetail.Text = $lines -join [Environment]::NewLine
})

$gridContent.Add_SelectionChanged({
    $row = $gridContent.SelectedItem
    if (-not $row) { $gridContentPerDP.ItemsSource = $null; return }
    $perDp = @(ConvertTo-ContentPerDPRows -Status $script:RawStatus -PackageID ([string]$row.PackageID))
    $gridContentPerDP.ItemsSource = $perDp
})

# === Bg runspace + refresh ===
$script:BgRunspace     = $null
$script:BgPowerShell   = $null
$script:BgInvokeHandle = $null
$script:BgState        = $null
$script:BgTimer        = $null
$script:BgGraveyard    = @()

function Initialize-BgRunspace {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Lazy-init; idempotent.')]
    param()
    if ($script:BgRunspace -and $script:BgRunspace.RunspaceStateInfo.State -eq 'Opened') { return }
    $script:BgRunspace = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\DPContentMgrCommon.psd1') -LogPath $script:ToolLogPath
}

function Dispose-BgWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '', Justification='Dispose semantics intentional.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Tears down ephemeral runspace plumbing.')]
    param()
    $script:BgGraveyard = @(Stop-SuiteBgWork -PowerShell $script:BgPowerShell -Timer $script:BgTimer -Graveyard $script:BgGraveyard)
    $script:BgTimer = $null
    $script:BgPowerShell = $null
    $script:BgInvokeHandle = $null
}

# Cancel stops the running load. The cancel flag lets a worker that reads it stop at its next step; the pipeline is stopped
# without blocking the window, and the background runspace is dropped, so that the next load never queues behind a call
# that is stuck on an unresponsive provider.
function Invoke-CancelWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Stops ephemeral background work only.')]
    param()
    if (-not $script:BgPowerShell) { return }
    if ($script:BgState) { $script:BgState['Cancel'] = $true }
    Dispose-BgWork
    Close-SuiteBgRunspace -Runspace $script:BgRunspace
    $script:BgRunspace = $null
    $script:BgState = $null
    $script:IsConnectedFromBg = $false
    $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
    $btnRefresh.IsEnabled = $true
    Add-LogLine 'Cancelled. Nothing was changed.'
    Set-StatusText 'Cancelled.'
}$btnCancelWork.Add_Click({ Invoke-CancelWork })

function Invoke-Refresh {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Posts work to bg runspace.')]
    param()
    if (-not $global:Prefs.SiteCode -or -not $global:Prefs.SMSProvider) {
        Add-LogLine 'Refresh: site code and SMS Provider must be set in Options first.'
        Set-StatusText 'Open Options to configure site code and SMS Provider, then refresh.'
        return
    }
    Initialize-BgRunspace
    Dispose-BgWork
    $script:BgState = [hashtable]::Synchronized(@{ Step = 'Connecting...'; Done = $false; Result = $null; ErrorMsg = $null; Notes = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList)) })
    $btnRefresh.IsEnabled = $false
    $txtProgressTitle.Text = 'Loading distribution point content status'
    $txtProgressStep.Text  = 'Connecting...'
    $progressOverlay.Visibility = [System.Windows.Visibility]::Visible
    Add-LogLine ('Refresh: site={0} provider={1}' -f $global:Prefs.SiteCode, $global:Prefs.SMSProvider)
    Set-StatusText 'Refreshing...'

    $siteCode    = [string]$global:Prefs.SiteCode
    $smsProvider = [string]$global:Prefs.SMSProvider

    $script:BgPowerShell = [powershell]::Create()
    $script:BgPowerShell.Runspace = $script:BgRunspace
    [void]$script:BgPowerShell.AddScript({
        param($SiteCode, $SMSProvider, $State)
        try {
            if (-not (Test-CMConnection)) {
                $State.Step = "Connecting to $SiteCode..."
                $ok = Connect-CMSite -SiteCode $SiteCode -SMSProvider $SMSProvider
                if (-not $ok) { $State.ErrorMsg = "Failed to connect to site $SiteCode (provider $SMSProvider)."; return }
            }
            $State.Step = 'Loading distribution points...'
            $dps = @(Get-AllDistributionPoints)

            $State.Step = 'Loading content objects (apps, packages, updates, images, drivers, TS refs)...'
            $content = @(Get-AllContentObjects -State $State)

            $State.Step = ('Querying bulk distribution status across {0} content x {1} DPs...' -f $content.Count, $dps.Count)
            $status = @(Get-BulkDistributionStatus -SMSProvider $SMSProvider -SiteCode $SiteCode)

            $State.Step = 'Aggregating per-content + per-DP rollups...'
            $byContent = @(ConvertTo-ContentStatusSummary -StatusRows $status)
            $byDP      = @(ConvertTo-DPStatusSummary      -StatusRows $status)
            $storage   = @(Get-DPStorageAnalysis          -StatusRows $status -ContentObjects $content)

            $State.Result = [PSCustomObject]@{
                DPs              = $dps
                Content          = $content
                Status           = $status
                ByContent        = $byContent
                ByDP             = $byDP
                StorageByDP      = $storage
            }
        }
        catch { $State.ErrorDetail = $_.Exception.Message; $State.ErrorMsg = 'The refresh failed.' }
        finally { $State.Done = $true }
    }).AddArgument($siteCode).AddArgument($smsProvider).AddArgument($script:BgState)

    $script:BgInvokeHandle = $script:BgPowerShell.BeginInvoke()
    $script:BgTimer = New-Object System.Windows.Threading.DispatcherTimer
    $script:BgTimer.Interval = [TimeSpan]::FromMilliseconds(150)
    $script:BgTimer.Add_Tick({
        if ($script:BgState) { $current = [string]$script:BgState.Step; if ($txtProgressStep.Text -ne $current) { $txtProgressStep.Text = $current } }
        if ($script:BgState -and $script:BgState.Done) {
            $script:BgTimer.Stop()
            try { [void]$script:BgPowerShell.EndInvoke($script:BgInvokeHandle) } catch { $null = $_ }
            try { $script:BgPowerShell.Dispose() } catch { $null = $_ }
            $script:BgPowerShell   = $null
            $script:BgInvokeHandle = $null

            if ($script:BgState.ErrorMsg) {
                $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
                $btnRefresh.IsEnabled = $true
                $script:IsConnectedFromBg = $false
                Write-Log ('Refresh failed: {0}' -f $(if ($script:BgState.ErrorDetail) { $script:BgState.ErrorDetail } else { $script:BgState.ErrorMsg })) -Level ERROR -Quiet
                Add-LogLine ('Refresh failed: {0}' -f $script:BgState.ErrorMsg)
                Set-StatusText 'Refresh failed.'
                return
            }

            $script:IsConnectedFromBg = $true
            foreach ($note in @($script:BgState.Notes)) { Add-LogLine ('Refresh: {0}' -f $note) }
            $r = $script:BgState.Result
            $script:RawDPs     = @($r.DPs)
            $script:RawContent = @($r.Content)
            $script:RawStatus  = @($r.Status)
            $script:LastRefreshTime = Get-Date

            $script:DPRows          = @(ConvertTo-DPRows -DPs $script:RawDPs -ByDP $r.ByDP -StorageByDP $r.StorageByDP)
            $script:ContentRows     = @(ConvertTo-ContentRows -Content $script:RawContent -ByContent $r.ByContent)
            $script:StatusIssueRows = @(ConvertTo-StatusIssueRows -Status $script:RawStatus -Content $script:RawContent)
            $gridDPs.ItemsSource = $script:DPRows
            $gridContent.ItemsSource = $script:ContentRows
            $gridStatusIssues.ItemsSource = $script:StatusIssueRows
            $txtIssueCount.Text = ('{0} issue rows' -f @($script:StatusIssueRows).Count)

            Update-Filter
            Update-StatusBarSummary
            Sync-FooterSite
            $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
            $btnRefresh.IsEnabled = $true
            Add-LogLine ('Refresh complete: {0} DPs, {1} content, {2} issues.' -f @($script:RawDPs).Count, @($script:RawContent).Count, @($script:StatusIssueRows).Count)
        }
    })
    $script:BgTimer.Start()
}
$btnRefresh.Add_Click({ Invoke-Refresh })

# =============================================================================
# Bulk operation confirmation dialog. Renders the full impact list, asks for
# explicit confirmation, then runs the per-op action scriptblock and logs
# success/failure per row. Every destructive bulk action funnels through here
# so the user always sees exactly what is about to happen before it happens.
# =============================================================================
$script:BulkOp = $null

function Start-BulkOpWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The user selected Run in the dialog that lists the operations.')]
    param()
    $b = $script:BulkOp
    if (-not $b -or $b.Work -or $script:BulkOpDone) { return }
    try {
        $b.Runspace = New-SuiteBgRunspace -ModulePath $__modulePath -LogPath $script:ToolLogPath
    }
    catch {
        Write-Log ('{0}: the background session could not start: {1}' -f $b.Verb, $_.Exception.Message) -Level ERROR -Quiet
        $b.Status.Text = 'The background session could not start. The log file has the details. Nothing was changed.'
        return
    }
    $b.Run.IsEnabled = $false
    $b.Close.Content = 'Cancel'
    $b.Status.Text = 'Connecting...'
    $operations = [object[]]@($b.Rows | ForEach-Object { $_.Op })
    $b.Work = Start-SuiteBgWork -Runspace $b.Runspace -MaxItemsPerTick 200 `
        -ArgumentList ([string]$global:Prefs.SiteCode), ([string]$global:Prefs.SMSProvider), $operations, $b.ActionText, $b.Verb -ScriptBlock {
            param($State, $SiteCode, $SMSProvider, $Operations, $ActionText, $Verb)
            if (-not (Test-CMConnection)) {
                if (-not (Connect-CMSite -SiteCode $SiteCode -SMSProvider $SMSProvider)) { throw "Could not connect to site $SiteCode (provider $SMSProvider)." }
            }
            [void](Invoke-DpBulkOperation -State $State -Operations $Operations -ActionText $ActionText -ActionVerb $Verb)
        } -OnItem {
            param($item)
            $row = $script:BulkOp.Rows[[int]$item.Index]
            $row.Result = $item.Result
            $row.Detail = $item.Detail
            $script:BulkOp.Grid.Items.Refresh()
        } -OnDone {
            param($state)
            Complete-BulkOpWork -State $state
        }
    $b.Progress = New-Object System.Windows.Threading.DispatcherTimer
    $b.Progress.Interval = [TimeSpan]::FromMilliseconds(200)
    $b.Progress.Add_Tick({
        $w = $script:BulkOp.Work
        if (-not $w) { return }
        if ($w.State['Cancel']) { return }
        $text = [string]$w.State['Progress']
        if ($text) { $script:BulkOp.Status.Text = $text }
    })
    $b.Progress.Start()
}

function Request-BulkOpCancel {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The Cancel button of the dialog.')]
    param()
    $b = $script:BulkOp
    if (-not $b -or -not $b.Work -or $b.Work.State['Cancel']) { return }
    $b.Work.State['Cancel'] = $true
    $b.Close.IsEnabled = $false
    $b.Status.Text = 'Cancel requested. The operation that runs now finishes first. No further operation starts.'
}

function Complete-BulkOpWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Shows the result of the work.')]
    param([Parameter(Mandatory)]$State)
    $b = $script:BulkOp
    if ($b.Progress) { $b.Progress.Stop() }
    $b.Work = $null
    $script:BulkOpDone = $true
    $b.Close.Content = 'Close'
    $b.Close.IsEnabled = $true
    $out = $State['Result']
    $ok = if ($out) { [int]$out.Ok } else { 0 }
    $failed = if ($out) { [int]$out.Failed } else { 0 }
    $total = @($b.Rows).Count
    foreach ($row in $b.Rows) { if ($row.Result -eq '-') { $row.Result = 'NOT RUN' } }
    if ($out -and $out.Current -ge 0) {
        $b.Rows[[int]$out.Current].Result = 'UNKNOWN'
        $b.Rows[[int]$out.Current].Detail = 'The work ended during this operation. Check it in the console.'
    }
    $b.Grid.Items.Refresh()
    $notRun = @($b.Rows | Where-Object { $_.Result -eq 'NOT RUN' }).Count
    if ($State['Error']) {
        Write-Log ('{0} stopped: {1}' -f $b.Verb, $State['Error']) -Level ERROR -Quiet
        $b.Status.Text = ('The work stopped with an error. {0} succeeded, {1} failed, {2} not run. The log file has the details.' -f $ok, $failed, $notRun)
    }
    elseif ($notRun -gt 0) {
        $b.Status.Text = ('Cancelled. {0} succeeded, {1} failed, {2} not run. The Result column shows each pair.' -f $ok, $failed, $notRun)
    }
    else {
        $b.Status.Text = ('Done. {0} succeeded, {1} failed. The Detail column shows each failure.' -f $ok, $failed)
    }
    Add-LogLine ('{0}: {1} succeeded, {2} failed, {3} not run across {4} operations.' -f $b.Verb, $ok, $failed, $notRun, $total)
}

function Show-BulkOpDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param(
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$ActionVerb,
        [Parameter(Mandatory)][AllowEmptyCollection()][array]$Operations,
        [Parameter(Mandatory)][scriptblock]$ActionScript
    )

    if (@($Operations).Count -eq 0) {
        Add-LogLine ('{0}: no matching operations to perform.' -f $ActionVerb)
        return $false
    }

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="" Width="780" Height="600" MinWidth="640" MinHeight="480"
    WindowStartupLocation="CenterOwner" TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1" ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>

                <Setter Property="BorderThickness" Value="1"/>

                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="DialogAccentButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square.Accent}">
                <Setter Property="Template" Value="{DynamicResource SuiteAccentButtonTemplate}"/>
                <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>

                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="MinWidth" Value="120"/><Setter Property="Height" Value="32"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock x:Name="txtImpactHeader" Grid.Row="0" FontSize="13" Margin="0,4,0,8" TextWrapping="Wrap"/>
        <DataGrid x:Name="gridOps" Grid.Row="1" AutoGenerateColumns="False"
                  CanUserAddRows="False" CanUserDeleteRows="False" IsReadOnly="True"
                  SelectionMode="Single" SelectionUnit="FullRow"
                  Background="{DynamicResource MahApps.Brushes.ThemeBackground}"
                  Foreground="{DynamicResource MahApps.Brushes.ThemeForeground}"
                  AlternatingRowBackground="{DynamicResource MahApps.Brushes.Control.Background}"
                  RowHeaderWidth="0" BorderThickness="1"
                  BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                  GridLinesVisibility="Horizontal" FontSize="11"
                  ToolTip="The operations that the dialog runs, with the result of each one.">
            <DataGrid.RowStyle>
                <Style TargetType="DataGridRow" BasedOn="{StaticResource MahApps.Styles.DataGridRow}">
                    <Style.Triggers>
                        <Trigger Property="IsSelected" Value="True">
                            <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.Accent}"/>
                            <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                        </Trigger>
                    </Style.Triggers>
                </Style>
            </DataGrid.RowStyle>
            <DataGrid.CellStyle>
                <Style TargetType="DataGridCell" BasedOn="{StaticResource MahApps.Styles.DataGridCell}">
                    <Style.Triggers>
                        <Trigger Property="IsSelected" Value="True">
                            <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.Accent}"/>
                            <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                        </Trigger>
                    </Style.Triggers>
                </Style>
            </DataGrid.CellStyle>
            <DataGrid.Columns>
                <DataGridTextColumn Header="Result"   Width="80"  Binding="{Binding Result}"/>
                <DataGridTextColumn Header="DP"       Width="2*"  Binding="{Binding DPName}"><DataGridTextColumn.HeaderStyle><Style TargetType="DataGridColumnHeader" BasedOn="{StaticResource MahApps.Styles.DataGridColumnHeader}"><Setter Property="ToolTip" Value="The distribution point on which the operation runs."/></Style></DataGridTextColumn.HeaderStyle></DataGridTextColumn>
                <DataGridTextColumn Header="Content"  Width="3*"  Binding="{Binding ContentName}"/>
                <DataGridTextColumn Header="PackageID" Width="100" Binding="{Binding PackageID}"/>
                <DataGridTextColumn Header="Detail"   Width="2*"  Binding="{Binding Detail}"/>
            </DataGrid.Columns>
        </DataGrid>
        <TextBlock x:Name="txtBulkStatus" Grid.Row="2" FontSize="11" Margin="0,8,0,0"
                   Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
        <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="btnRun"   Content="" Style="{StaticResource DialogAccentButton}" IsDefault="True" ToolTip="Run the operation on each distribution point and content pair in the list."/>
            <Button x:Name="btnClose" Content="Close" Style="{StaticResource DialogButton}" IsCancel="True" ToolTip="Close the dialog, or stop after the current operation while the operations run."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    $dlg.Title = $Title
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg
    Set-DialogButtonTheme -Dialog $dlg -Name 'btnClose'

    $txtImpactHeader = $dlg.FindName('txtImpactHeader')
    $gridOps         = $dlg.FindName('gridOps')
    $txtBulkStatus   = $dlg.FindName('txtBulkStatus')
    $btnRun          = $dlg.FindName('btnRun')
    $btnClose        = $dlg.FindName('btnClose')

    $opCount = @($Operations).Count
    $txtImpactHeader.Text = ('You are about to {0} {1} (DP, Content) pair(s). Review the list below, then select "{0} {1}" to proceed.' -f $ActionVerb, $opCount)
    $btnRun.Content = ('{0} {1}' -f $ActionVerb, $opCount)

    # Decorate ops with mutable Result/Detail fields for live status updates
    $script:BulkOpRows = New-Object System.Collections.ObjectModel.ObservableCollection[psobject]
    foreach ($op in @($Operations)) {
        $row = [PSCustomObject]@{
            Result      = '-'
            DPName      = $op.DPName
            ContentName = $op.ContentName
            PackageID   = $op.PackageID
            Detail      = ''
            Op          = $op
        }
        $script:BulkOpRows.Add($row)
    }
    $gridOps.ItemsSource = $script:BulkOpRows
    $txtBulkStatus.Text = ('Ready. {0} operation(s) queued.' -f $opCount)

    # The operations run in a background runspace (Q-143). While they run, Close reads Cancel: the operation that runs now
    # finishes, no further operation starts, and the dialog shows what ran and what did not. The state lives in a script
    # variable, because the timer calls the item and end blocks from the work module.
    $script:BulkOpDone = $false
    $script:BulkOp = @{
        Dialog = $dlg; Grid = $gridOps; Status = $txtBulkStatus; Run = $btnRun; Close = $btnClose; Rows = $script:BulkOpRows
        Verb = $ActionVerb; ActionText = $ActionScript.ToString(); Work = $null; Runspace = $null; Progress = $null
    }
    $btnRun.Add_Click({ Start-BulkOpWork })
    $btnClose.Add_Click({
        if ($script:BulkOp.Work) { Request-BulkOpCancel; return }
        $script:BulkOp.Dialog.DialogResult = $script:BulkOpDone
        $script:BulkOp.Dialog.Close()
    })
    $dlg.Add_Closing({
        param($s, $e)
        $null = $s
        if ($script:BulkOp -and $script:BulkOp.Work) { $e.Cancel = $true; Request-BulkOpCancel }
    })

    [void]$dlg.ShowDialog()
    if ($script:BulkOp.Runspace) { Close-SuiteBgRunspace -Runspace $script:BulkOp.Runspace }
    $script:BulkOp = $null
    return $script:BulkOpDone
}

# =============================================================================
# Wired action button handlers.
# =============================================================================
function Get-FailedOpsForContent {
    param([Parameter(Mandatory)][array]$ContentSelection)
    $ops = @()
    foreach ($c in $ContentSelection) {
        $packageId = [string]$c.PackageID
        $name      = [string]$c.Name
        $failures = @($script:RawStatus | Where-Object { $_.PackageID -eq $packageId -and [int]$_.State -in 3,6 })
        foreach ($f in $failures) {
            $ops += [PSCustomObject]@{ DPName = $f.DPName; PackageID = $packageId; ContentName = $name }
        }
    }
    return $ops
}

function Get-OpsForContentToAllDPs {
    param([Parameter(Mandatory)][array]$ContentSelection)
    $ops = @()
    foreach ($c in $ContentSelection) {
        $packageId = [string]$c.PackageID
        $name      = [string]$c.Name
        $rows = @($script:RawStatus | Where-Object { $_.PackageID -eq $packageId })
        foreach ($r in $rows) {
            $ops += [PSCustomObject]@{ DPName = $r.DPName; PackageID = $packageId; ContentName = $name }
        }
    }
    return $ops
}

$btnRedistribute.Add_Click({
    $sel = @($gridContent.SelectedItems)
    if ($sel.Count -eq 0) { Add-LogLine 'Redistribute Failed: select one or more content rows first.'; return }
    if (-not $script:IsConnectedFromBg) { Add-LogLine 'Redistribute Failed: refresh first to establish a ConfigMgr connection.'; return }
    $ops = @(Get-FailedOpsForContent -ContentSelection $sel)
    if (Show-BulkOpDialog -Title 'Redistribute Failed Content' -ActionVerb 'Redistribute' -Operations $ops -ActionScript {
        param($op) Assert-ContentActionResult -Result (Invoke-RedistributeContent -PackageID $op.PackageID -DPName $op.DPName)
    }) { Invoke-Refresh }
})

$btnRemoveFromDP.Add_Click({
    $sel = @($gridContent.SelectedItems)
    if ($sel.Count -eq 0) { Add-LogLine 'Remove from DP: select one or more content rows first.'; return }
    if (-not $script:IsConnectedFromBg) { Add-LogLine 'Remove from DP: refresh first to establish a ConfigMgr connection.'; return }
    $ops = @(Get-OpsForContentToAllDPs -ContentSelection $sel)
    if (Show-BulkOpDialog -Title 'Remove Content from DPs' -ActionVerb 'Remove' -Operations $ops -ActionScript {
        param($op) Assert-ContentActionResult -Result (Remove-ContentFromDP -PackageID $op.PackageID -DPName $op.DPName)
    }) { Invoke-Refresh }
})

$btnValidate.Add_Click({
    $sel = @($gridContent.SelectedItems)
    if ($sel.Count -eq 0) { Add-LogLine 'Validate: select one or more content rows first.'; return }
    if (-not $script:IsConnectedFromBg) { Add-LogLine 'Validate: refresh first to establish a ConfigMgr connection.'; return }
    $ops = @(Get-OpsForContentToAllDPs -ContentSelection $sel)
    if (Show-BulkOpDialog -Title 'Validate Content on DPs' -ActionVerb 'Validate' -Operations $ops -ActionScript {
        param($op) Assert-ContentActionResult -Result (Invoke-ContentValidation -PackageID $op.PackageID -DPName $op.DPName)
    }) { Invoke-Refresh }
})

$btnRedistributeIssues.Add_Click({
    $sel = @($gridStatusIssues.SelectedItems)
    if ($sel.Count -eq 0) { Add-LogLine 'Redistribute Selected Issues: multi-select issue rows first.'; return }
    if (-not $script:IsConnectedFromBg) { Add-LogLine 'Redistribute: refresh first.'; return }
    $ops = @($sel | ForEach-Object { [PSCustomObject]@{ DPName = $_.DPName; PackageID = $_.PackageID; ContentName = $_.ContentName } })
    if (Show-BulkOpDialog -Title 'Redistribute Selected Issues' -ActionVerb 'Redistribute' -Operations $ops -ActionScript {
        param($op) Assert-ContentActionResult -Result (Invoke-RedistributeContent -PackageID $op.PackageID -DPName $op.DPName)
    }) { Invoke-Refresh }
})

$btnRemoveIssues.Add_Click({
    $sel = @($gridStatusIssues.SelectedItems)
    if ($sel.Count -eq 0) { Add-LogLine 'Remove Failures: multi-select issue rows first.'; return }
    if (-not $script:IsConnectedFromBg) { Add-LogLine 'Remove: refresh first.'; return }
    $ops = @($sel | ForEach-Object { [PSCustomObject]@{ DPName = $_.DPName; PackageID = $_.PackageID; ContentName = $_.ContentName } })
    if (Show-BulkOpDialog -Title 'Remove Failures' -ActionVerb 'Remove' -Operations $ops -ActionScript {
        param($op) Assert-ContentActionResult -Result (Remove-ContentFromDP -PackageID $op.PackageID -DPName $op.DPName)
    }) { Invoke-Refresh }
})

# =============================================================================
# Export buttons.
# =============================================================================
function Get-ActiveExportRows {
    switch ($script:ActiveView) {
        'DPs'           { return @{ Name = 'DPs'           ; Rows = $gridDPs.ItemsSource } }
        'Content'       { return @{ Name = 'Content'       ; Rows = $gridContent.ItemsSource } }
        'Status Issues' { return @{ Name = 'StatusIssues'  ; Rows = $gridStatusIssues.ItemsSource } }
    }
}

function Save-RowsAsCsv {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes to a user-chosen path; idempotent.')]
    param([Parameter(Mandatory)][array]$Rows, [Parameter(Mandatory)][string]$OutputPath)
    Export-SuiteCsv -InputObject $Rows -Path $OutputPath
}

$btnExportCsv.Add_Click({
    $info = Get-ActiveExportRows
    if (-not $info -or @($info.Rows).Count -eq 0) { Add-LogLine 'Export CSV: nothing to export.'; return }
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.Filter = 'CSV Files (*.csv)|*.csv'
    $sfd.FileName = ('DPCM-{0}-{1}.csv' -f $info.Name, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $sfd.InitialDirectory = Resolve-DpcmReportsPath -ToolRoot $PSScriptRoot -Site $script:Site -Create
    if ($sfd.ShowDialog() -eq $true) {
        Save-RowsAsCsv -Rows @($info.Rows) -OutputPath $sfd.FileName
        Add-LogLine ('Exported CSV: {0}' -f $sfd.FileName)
    }
})

$btnExportHtml.Add_Click({
    $info = Get-ActiveExportRows
    if (-not $info -or @($info.Rows).Count -eq 0) { Add-LogLine 'Export HTML: nothing to export.'; return }
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.Filter = 'HTML Files (*.html)|*.html'
    $sfd.FileName = ('DPCM-{0}-{1}.html' -f $info.Name, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $sfd.InitialDirectory = Resolve-DpcmReportsPath -ToolRoot $PSScriptRoot -Site $script:Site -Create
    if ($sfd.ShowDialog() -eq $true) {
        @($info.Rows) | ConvertTo-Html -Title ('DPCM ' + $info.Name) | Set-Content -LiteralPath $sfd.FileName -Encoding UTF8
        Add-LogLine ('Exported HTML: {0}' -f $sfd.FileName)
    }
})

function Show-OptionsDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param()
    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Options" Width="640" Height="380"
    MinWidth="560" MinHeight="380"
    WindowStartupLocation="CenterOwner" TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1" ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <Style x:Key="CategoryRowStyle" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>

                <Setter Property="BorderThickness" Value="1"/>

                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="Height" Value="36"/>
                <Setter Property="HorizontalContentAlignment" Value="Left"/>
                <Setter Property="Padding" Value="14,0,14,0"/>
                <Setter Property="FontSize" Value="13"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
                <Setter Property="Margin" Value="0"/>
            </Style>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>

                <Setter Property="BorderThickness" Value="1"/>

                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="DialogAccentButton" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square.Accent}">
                <Setter Property="Template" Value="{DynamicResource SuiteAccentButtonTemplate}"/>
                <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>

                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid>
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="180"/>
            <ColumnDefinition Width="1"/>
            <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <Grid.RowDefinitions>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <Border Grid.Column="0" Grid.Row="0" Padding="6,12,0,12">
            <StackPanel>
                <Button x:Name="btnCatConnection" Content="Connection" Style="{StaticResource CategoryRowStyle}" ToolTip="Show the site code and the SMS Provider settings."/>
                <Button x:Name="btnCatAbout"      Content="About"      Style="{StaticResource CategoryRowStyle}" ToolTip="Show the version, the description and the license of the app."/>
            </StackPanel>
        </Border>
        <Border Grid.Column="1" Grid.Row="0" Background="{DynamicResource MahApps.Brushes.Gray8}"/>
        <Grid Grid.Column="2" Grid.Row="0" Margin="20,16,20,16">
            <StackPanel x:Name="paneConnection" Visibility="Visible">
                <TextBlock Text="Configuration Manager Connection" FontSize="13" FontWeight="SemiBold" Margin="0,0,0,10"/>
                <TextBlock Text="Site Code" FontSize="14" FontWeight="Bold" Margin="0,4,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <TextBox x:Name="txtSiteCode" FontSize="12" Padding="6,4,6,4"
                         Controls:TextBoxHelper.Watermark="e.g. MCM" Width="120" HorizontalAlignment="Left"
                         ToolTip="Enter the three-character site code of the site to connect to."/>
                <TextBlock Text="SMS Provider" FontSize="14" FontWeight="Bold" Margin="0,12,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <TextBox x:Name="txtSmsProvider" FontSize="12" Padding="6,4,6,4"
                         Controls:TextBoxHelper.Watermark="e.g. cm01.contoso.com"
                         ToolTip="Enter the name or the FQDN of the SMS Provider computer."/>
                <TextBlock Text="The app uses these values for the ConfigMgr drive and the WMI distribution status queries. The account that runs the app needs read access to the SMS Provider. It needs write access to redistribute or remove content."
                           FontSize="11" TextWrapping="Wrap" Margin="0,16,0,0"
                           Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            </StackPanel>
            <StackPanel x:Name="paneAbout" Visibility="Collapsed">
                <TextBlock Text="About" FontSize="13" FontWeight="SemiBold" Margin="0,0,0,10"/>
                <TextBlock x:Name="txtAboutVersion" Text="DP Content Manager v1.2.1" FontSize="13" FontWeight="SemiBold"/>
                <TextBlock Text="Audit content distribution on your distribution points. The app shows totals for each distribution point and for each content object. It lists the content that is not in the Success state. It redistributes, removes and validates content in bulk. One WMI query gets the status of all content, which keeps the query count low."
                           FontSize="12" TextWrapping="Wrap" Margin="0,8,0,0"/>
                <TextBlock Text="Author: Jason Ulbright. License: MIT."
                           FontSize="11" Margin="0,16,0,0" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            </StackPanel>
        </Grid>
        <Border Grid.Row="1" Grid.ColumnSpan="3" Padding="16,12,16,12">
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button x:Name="btnOk"     Content="OK"     Style="{StaticResource DialogAccentButton}" IsDefault="True" ToolTip="Save the site code and the SMS Provider, then close the dialog."/>
                <Button x:Name="btnCancel" Content="Cancel" Style="{StaticResource DialogButton}"        IsCancel="True" ToolTip="Close the dialog and discard the changes."/>
            </StackPanel>
        </Border>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg
    Set-DialogButtonTheme -Dialog $dlg -Name 'btnCatConnection', 'btnCatAbout', 'btnCancel'
    $btnCatConnection = $dlg.FindName('btnCatConnection')
    $btnCatAbout      = $dlg.FindName('btnCatAbout')
    $paneConnection   = $dlg.FindName('paneConnection')
    $paneAbout        = $dlg.FindName('paneAbout')
    $txtAboutVersion  = $dlg.FindName('txtAboutVersion')
    if ($txtAboutVersion) { $txtAboutVersion.Text = ($txtAboutVersion.Text -replace 'v[0-9][0-9\.]*[0-9]\s*$', ('v' + $script:AppVersion)) }
    $txtSiteCode      = $dlg.FindName('txtSiteCode')
    $txtSmsProvider   = $dlg.FindName('txtSmsProvider')
    $btnOk            = $dlg.FindName('btnOk')
    $btnCancel        = $dlg.FindName('btnCancel')
    $txtSiteCode.Text    = [string]$global:Prefs.SiteCode
    $txtSmsProvider.Text = [string]$global:Prefs.SMSProvider
    if ($script:Site.Active) {
        # The launcher chooses the site. A tool that is open keeps its site until it restarts.
        $txtSiteCode.IsReadOnly = $true
        $txtSiteCode.ToolTip = 'Change the site in the AppPackager Suite launcher, then restart this tool.'
    }
    $btnCatConnection.Add_Click({ $paneConnection.Visibility = [System.Windows.Visibility]::Visible; $paneAbout.Visibility = [System.Windows.Visibility]::Collapsed })
    $btnCatAbout.Add_Click({      $paneConnection.Visibility = [System.Windows.Visibility]::Collapsed; $paneAbout.Visibility = [System.Windows.Visibility]::Visible })
    $btnOk.Add_Click({
        $newSite     = ([string]$txtSiteCode.Text).Trim()
        if ($script:Site.Active) { $newSite = [string]$global:Prefs.SiteCode }
        $newProvider = ([string]$txtSmsProvider.Text).Trim()
        $changed = ($newSite -ne [string]$global:Prefs.SiteCode) -or ($newProvider -ne [string]$global:Prefs.SMSProvider)
        $global:Prefs.SiteCode    = $newSite
        $global:Prefs.SMSProvider = $newProvider
        Save-DpcmPreferences -Prefs $global:Prefs
        Sync-FooterSite
        if ($changed) {
            Dispose-BgWork
            Close-SuiteBgRunspace -Runspace $script:BgRunspace
            $script:BgRunspace = $null
            $script:BgState = $null
            $script:IsConnectedFromBg = $false
            $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
            $btnRefresh.IsEnabled = $true
        }
        $dlg.DialogResult = $true; $dlg.Close()
    })
    $btnCancel.Add_Click({ $dlg.DialogResult = $false; $dlg.Close() })
    [void]$dlg.ShowDialog()
    Update-StatusBarSummary
}
$btnOptions.Add_Click({ Show-OptionsDialog })

# === Window state (geometry logic: SuiteCommon) ===
$global:WindowStatePath = Join-Path $PSScriptRoot 'DPContentMgr.windowstate.json'

$window.Add_Closing({
    param($s, $e)
    $null = $s
    # A site change in progress is not cut off: the window stays until the bulk operation has reported.
    if ($script:BulkOp -and $script:BulkOp.Work) { $e.Cancel = $true; Request-BulkOpCancel; return }
    Save-WindowState -Window $window -Path $global:WindowStatePath -ExtraState @{ ActiveView = $script:ActiveView }
    Dispose-BgWork
    Close-SuiteBgRunspace -Runspace $script:BgRunspace
})

$window.Add_Loaded({
    # The first start, with no saved window state, opens maximized: the design size is a 1080p work area.
    if (-not (Test-Path -LiteralPath $global:WindowStatePath)) { $window.WindowState = [System.Windows.WindowState]::Maximized }
    Restore-WindowState -Window $window -Path $global:WindowStatePath -OnStateLoaded {
        param($s)
        if ($s.ActiveView -in @('DPs','Content','Status Issues')) { Set-ActiveView -View ([string]$s.ActiveView) }
    }
    $isDark = [bool]$global:Prefs['DarkMode']
    if (-not $isDark) { [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Light.Blue') }
    Update-TitleBarBrushes
    Update-ActionBarVisibility
    Update-StatusBarSummary
    try { [void](Initialize-SuiteFooter -Window $window -StatusName 'txtStatus' -OnOpenOptions { Show-OptionsDialog }) }
    catch { Write-Log ('Footer: {0}' -f $_.Exception.Message) -Level ERROR -Quiet; Add-LogLine 'The footer failed. The log file has the details.' }
    Sync-FooterSite
    $null = Start-SuiteSiteWatch -Window $window -Site $script:Site
    if ($script:Site.Active) { Add-LogLine ('Site {0}; data in {1}' -f $script:Site.SiteFolder, $script:Site.ToolFolder) }
    Add-LogLine 'DP Content Manager ready. Configure Site Code / SMS Provider in Options, then select Refresh.'
})

# Suite update notice: one shared daily lookup across the suite tools; the launcher installs.
$null = Start-SuiteUpdateNotice -Path $PSScriptRoot -OnResult { param($u) if ($u.Available) { Add-LogLine ('Suite update available: v{0}. Update from the AppPackager Suite Launcher.' -f $u.Latest) } }
[void]$window.ShowDialog()
try { Stop-Transcript | Out-Null } catch { $null = $_ }
