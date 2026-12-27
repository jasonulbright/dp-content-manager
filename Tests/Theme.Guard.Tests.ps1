#Requires -Modules Pester
# Guard tests for the theme rules. They parse the files and create no WPF control, so they run on
# Windows PowerShell 5.1 and PowerShell 7 and open no window.
#   (a) Every blue background in XAML and PowerShell has a white foreground.
#   (b) No font size, weight, style or text decoration depends on the theme.
#   (c) No banned word is in a tooltip, a UI string, the README or the user guide.

BeforeDiscovery {
    . "$PSScriptRoot\ThemeGuardHelpers.ps1"
    $script:RepoRootD = Split-Path -Parent $PSScriptRoot
    $script:PsFilesD = @(
        'start-dpcontentmgr.ps1', 'Module\DPContentMgrCommon.psm1', 'Lib\SuiteCommon\SuiteCommon.psm1'
    ) | ForEach-Object { @{ Name = $_; Path = (Join-Path $script:RepoRootD $_) } }
}

BeforeAll {
    . "$PSScriptRoot\ThemeGuardHelpers.ps1"
    $script:XamlDocs = @(Get-XamlDocument)
}

Describe 'Blue backgrounds have white text (a)' {
    It 'finds XAML to check' {
        $script:XamlDocs.Count | Should -BeGreaterThan 1
    }

    It 'sets a white foreground on every blue background in <_.Source>' -ForEach @(Get-XamlDocument) {
        $bad = @(Get-BlueWithoutWhite -Text $_.Text -Source $_.Source)
        $bad | Should -BeNullOrEmpty
    }

    It 'recognizes blue and white brushes' {
        Test-BlueBrush '{DynamicResource MahApps.Brushes.Accent}' | Should -BeTrue
        Test-BlueBrush '#0078D4' | Should -BeTrue
        Test-BlueBrush '#1E1E1E' | Should -BeFalse
        Test-BlueBrush '#3A3A3A' | Should -BeFalse
        Test-WhiteBrush '{DynamicResource MahApps.Brushes.IdealForeground}' | Should -BeTrue
        Test-WhiteBrush 'Black' | Should -BeFalse
    }

    It 'flags a blue background that has no white foreground' {
        $xaml = '<Style xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" TargetType="Button"><Setter Property="Background" Value="#0078D4"/></Style>'
        @(Get-BlueWithoutWhite -Text $xaml -Source 'sample').Count | Should -Be 1
        $ok = '<Style xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" TargetType="Button"><Setter Property="Background" Value="#0078D4"/><Setter Property="Foreground" Value="White"/></Style>'
        @(Get-BlueWithoutWhite -Text $ok -Source 'sample').Count | Should -Be 0
    }

    It 'has no blue brush literal in <Name>, and each CSS rule with a blue background has white text' -ForEach @(
        @{ Name = 'start-dpcontentmgr.ps1'; Path = (Join-Path (Split-Path -Parent $PSScriptRoot) 'start-dpcontentmgr.ps1') }
        @{ Name = 'DPContentMgrCommon.psm1'; Path = (Join-Path (Split-Path -Parent $PSScriptRoot) 'Module\DPContentMgrCommon.psm1') }
    ) {
        $bad = foreach ($s in @(Get-ScriptString -Path $Path)) {
            if ($s -notmatch '<' -and (Test-BlueBrush $s)) { 'literal ' + $s }
            foreach ($m in [regex]::Matches($s, '\{([^}]*)\}')) {
                $rule = $m.Groups[1].Value
                $bg = [regex]::Match($rule, '(?i)(?<![-\w])background(?:-color)?\s*:\s*(#[0-9A-F]{6,8})\b')
                if ($bg.Success -and (Test-BlueBrush $bg.Groups[1].Value) -and $rule -notmatch '(?i)(?<![-\w])color\s*:\s*(#fff(fff)?|white)\b') { 'css ' + $rule }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }

    It 'paints the light theme buttons of SuiteCommon with white text' {
        $path = Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psm1'
        $text = Get-Content -LiteralPath $path -Raw
        $text | Should -Match "OnBlue\s*=\s*\`$bc\.ConvertFrom\('#FFFFFF'\)"
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        foreach ($name in 'Update-SidebarButtonTheme', 'Set-ButtonTheme') {
            $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
            $fn | Should -Not -BeNullOrEmpty -Because $name
            $fn.Extent.Text | Should -Match 'Set-ThemeForeground' -Because ('{0} sets the foreground with each background' -f $name)
        }
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Set-ThemeForeground' }, $true)
        $fn.Extent.Text | Should -Match '\.Foreground\s*=\s*\$OnBlue'
    }
}

Describe 'Fonts do not depend on the theme (b)' {
    It 'has no font property in a theme branch of <Name>' -ForEach $script:PsFilesD {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
        $assigns = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.MemberExpressionAst] }, $true)
        $bad = foreach ($a in $assigns) {
            $member = [string]$a.Left.Member.Value
            if ($script:ThemeProperty -notcontains $member) { continue }
            $p = $a.Parent
            while ($p) {
                $condText = ''
                if ($p -is [System.Management.Automation.Language.IfStatementAst]) { $condText = (@($p.Clauses | ForEach-Object { $_.Item1.Extent.Text }) -join ' ') }
                elseif ($p -is [System.Management.Automation.Language.SwitchStatementAst]) { $condText = $p.Condition.Extent.Text }
                if ($condText -match '(?i)IsDark|DarkMode|Light|Theme|IsOn') { '{0}:{1} sets {2} in a theme branch' -f $Name, $a.Extent.StartLineNumber, $member; break }
                $p = $p.Parent
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }

    It 'sets no font property in the theme functions of SuiteCommon except the connection boxes' {
        $path = Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psm1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        foreach ($name in 'Set-ThemeForeground', 'Update-SidebarButtonTheme', 'Set-ButtonTheme', 'Set-DialogTheme', 'Update-TitleBarBrushes', 'Initialize-SuiteTheme') {
            $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
            $fn | Should -Not -BeNullOrEmpty -Because $name
            $fn.Extent.Text | Should -Not -Match '\.(FontSize|FontWeight|FontStyle|TextDecorations)\s*=' -Because $name
        }
    }

    It 'makes the field titles bold and 14 pt or larger the same way in both themes' {
        $path = Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psm1'
        $text = Get-Content -LiteralPath $path -Raw
        $text | Should -Match 'FieldTitleFontSize\s*=\s*14'
        $text | Should -Match '\.FontWeight\s*=\s*\[System\.Windows\.FontWeights\]::Bold'
    }

    It 'uses no theme trigger on a font property in <_.Source>' -ForEach @(Get-XamlDocument) {
        [xml]$x = $_.Text
        $bad = foreach ($s in @($x.SelectNodes("//*[local-name()='Setter']"))) {
            if ($script:ThemeProperty -contains $s.GetAttribute('Property')) {
                $p = $s.ParentNode
                if ($p.LocalName -match 'Trigger') { $p.OuterXml.Substring(0, [Math]::Min(80, $p.OuterXml.Length)) }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }
}

Describe 'No banned word in the UI text and the documents (c)' {
    It 'finds the banned word <Word>' -ForEach @(@{ Word = 'simply' }, @{ Word = 'Helps you' }, @{ Word = 'streamlines' }) {
        $Word | Should -Match $script:BannedPattern
    }

    It 'has no banned word in the XAML text of <_.Source>' -ForEach @(Get-XamlDocument) {
        $bad = @(Get-XamlUiText -Text $_.Text | Where-Object { $_ -match $script:BannedPattern })
        $bad | Should -BeNullOrEmpty
    }

    It 'has no banned word in the strings of <Name>' -ForEach $script:PsFilesD {
        $bad = @(Get-ScriptString -Path $Path | Where-Object { $_ -match $script:BannedPattern })
        $bad | Should -BeNullOrEmpty
    }

    It 'has no banned word in the README or the user guide' {
        $files = @(Get-Item -LiteralPath (Join-Path $script:RepoRoot 'README.md')) + @(Get-ChildItem -LiteralPath (Join-Path $script:RepoRoot 'docs') -Filter '*.md' -File -Recurse)
        $bad = foreach ($f in $files) {
            $n = 0
            foreach ($line in (Get-Content -LiteralPath $f.FullName)) {
                $n++
                if ($line -match $script:BannedPattern) { '{0}:{1}: {2}' -f $f.Name, $n, $Matches[0] }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }
}

Describe 'Theme helpers of SuiteCommon behave and are used (a, b, d)' {
    BeforeAll {
        $script:SuitePath = Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psm1'
        $script:SuiteAst = [System.Management.Automation.Language.Parser]::ParseFile($script:SuitePath, [ref]$null, [ref]$null)
        function Get-SuiteFunction {
            param([string]$Name)
            $script:SuiteAst.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $Name }, $true)
        }
        function Get-CommandCount {
            param($Ast, [string]$Name)
            @($Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq $Name }, $true)).Count
        }
        # Set-ThemeForeground names WPF types. No earlier test file is needed to load them (Q-305).
        Add-Type -AssemblyName WindowsBase, PresentationCore, PresentationFramework
        . ([scriptblock]::Create((Get-SuiteFunction 'Set-ThemeForeground').Extent.Text))
    }

    It 'Set-ThemeForeground sets the on-blue brush in light mode and clears it in dark mode' {
        $c = [pscustomobject]@{ Foreground = $null }
        Set-ThemeForeground -Control $c -IsDark $false -OnBlue 'White'
        $c.Foreground | Should -Be 'White'
        Set-ThemeForeground -Control $c -IsDark $true -OnBlue 'White'
        $c.Foreground | Should -BeNullOrEmpty
    }

    It '<Name> calls Set-ThemeForeground' -ForEach @(@{ Name = 'Set-ButtonTheme' }, @{ Name = 'Update-SidebarButtonTheme' }) {
        (Get-CommandCount (Get-SuiteFunction $Name) 'Set-ThemeForeground') | Should -BeGreaterThan 0
    }

    It '<Name> calls Set-ConnectionTextTheme' -ForEach @(@{ Name = 'Set-ButtonTheme' }, @{ Name = 'Update-SidebarButtonTheme' }) {
        (Get-CommandCount (Get-SuiteFunction $Name) 'Set-ConnectionTextTheme') | Should -BeGreaterThan 0
    }

    It 'the script starts the theme and every dialog calls Set-DialogTheme' {
        $shell = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'start-dpcontentmgr.ps1'), [ref]$null, [ref]$null)
        (Get-CommandCount $shell 'Initialize-SuiteTheme') | Should -BeGreaterThan 0
        (Get-CommandCount $shell 'Update-SidebarButtonTheme') | Should -BeGreaterThan 0
        $dialogs = @($script:XamlDocs | Where-Object { $_.Source -like 'start-dpcontentmgr*here-string*' }).Count
        (Get-CommandCount $shell 'Set-DialogTheme') | Should -BeGreaterOrEqual $dialogs
        (Get-SuiteFunction 'Set-DialogTheme') | Should -Not -BeNullOrEmpty
    }

    It 'sets a white foreground in every style based on an accent style, in <_.Source>' -ForEach @(Get-XamlDocument | Where-Object { $_.Source -notlike 'SuiteCommon.psm1*' }) {
        [xml]$x = $_.Text
        $bad = foreach ($st in @($x.SelectNodes("//*[local-name()='Style']"))) {
            if ($st.GetAttribute('BasedOn') -match 'Accent') {
                $fg = $st.ChildNodes | Where-Object { $_.LocalName -eq 'Setter' -and $_.GetAttribute('Property') -eq 'Foreground' } | Select-Object -First 1
                if (-not $fg -or -not (Test-WhiteBrush (Get-SetterValue $fg))) { 'Style {0} has no white Foreground' -f $st.GetAttribute('Key') }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }

    It 'has the site code and SMS Provider boxes with a bold 14 pt title and a normal value' {
        foreach ($name in 'txtSiteCode', 'txtSmsProvider') {
            $hits = @()
            foreach ($d in $script:XamlDocs) {
                [xml]$x = $d.Text
                $el = $x.SelectSingleNode(("//*[@*[local-name()='Name']='{0}']" -f $name))
                if ($el) { $hits += [pscustomobject]@{ Value = $el; Title = (Get-FieldTitleElement $el) } }
            }
            $hits.Count | Should -BeGreaterThan 0 -Because ('{0} must exist in a document' -f $name)
            foreach ($h in $hits) {
                $h.Title | Should -Not -BeNullOrEmpty -Because ('{0} needs a title TextBlock before it' -f $name)
                [double]$h.Title.GetAttribute('FontSize') | Should -BeGreaterOrEqual 14 -Because ('title of {0}' -f $name)
                $h.Title.GetAttribute('FontWeight') | Should -Be 'Bold' -Because ('title of {0}' -f $name)
                $h.Value.GetAttribute('FontWeight') | Should -BeIn @('', 'Normal') -Because ('value {0}' -f $name)
                if ($h.Value.GetAttribute('FontSize')) { [double]$h.Value.GetAttribute('FontSize') | Should -BeLessThan 14 -Because ('value {0}' -f $name) }
            }
        }
    }

    It 'SuiteCommon bolds the titles with 14 pt and not the values' {
        $text = Get-Content -LiteralPath $script:SuitePath -Raw
        $text | Should -Match 'FieldTitleFontSize\s*=\s*14'
        $text | Should -Match 'Find-FieldTitle'
        $text | Should -Not -Match '\$box\.FontWeight'
    }
}

Describe 'Every button takes the shared themed style' {
    BeforeAll {
        function Get-StyleChain {
            param($Doc, [string]$Key)
            $guard = 0
            while ($Key -and $guard -lt 10) {
                $guard++
                $st = $Doc.SelectSingleNode(("//*[local-name()='Style'][@*[local-name()='Key']='{0}']" -f $Key))
                if (-not $st) { return $false }
                $based = $st.GetAttribute('BasedOn')
                if ($based -match 'MahApps\.Styles\.Button') { return $true }
                $Key = if ($based -match 'StaticResource\s+([^\}\s]+)') { $Matches[1] } else { '' }
            }
            return $false
        }
        $script:ShellText = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'start-dpcontentmgr.ps1') -Raw
    }

    # The dialogs of the vendored SuiteCommon are outside this scope: the app does not open them, and the fix belongs upstream.
    It 'gives each Button in <_.Source> a style that is based on a MahApps button style' -ForEach @(Get-XamlDocument | Where-Object { $_.Source -notlike 'SuiteCommon.psm1*' }) {
        [xml]$x = $_.Text
        $bad = foreach ($b in @($x.SelectNodes("//*[local-name()='Button']"))) {
            $style = $b.GetAttribute('Style')
            $key = if ($style -match '(?:Static|Dynamic)Resource\s+([^\}\s]+)') { $Matches[1] } else { '' }
            if (-not $key -or -not (Get-StyleChain -Doc $x -Key $key)) { 'Button {0} has no shared style' -f $b.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml') }
        }
        @($bad) | Should -BeNullOrEmpty
    }

    It 'creates no button in code' {
        foreach ($f in 'start-dpcontentmgr.ps1', 'Module\DPContentMgrCommon.psm1') {
            (Get-Content -LiteralPath (Join-Path $script:RepoRoot $f) -Raw) | Should -Not -Match 'Controls\.Button\]|New-Object\s+(-TypeName\s+)?System\.Windows\.Controls\.Button' -Because $f
        }
    }

    It 'themes every button of the main window through SuiteCommon' {
        [xml]$x = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'MainWindow.xaml') -Raw
        $names = @($x.SelectNodes("//*[local-name()='Button']") | ForEach-Object { $_.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml') })
        $names.Count | Should -BeGreaterThan 5
        $wf = [regex]::Match($script:ShellText, '\$script:WorkflowButtons\s*=\s*@\(([^)]*)\)').Groups[1].Value
        $views = ([regex]::Matches($script:ShellText, 'Button\s*=\s*\$(\w+)') | ForEach-Object { $_.Groups[1].Value }) -join ' '
        $opt = [regex]::Match($script:ShellText, '-OptionsButton\s+\$(\w+)').Groups[1].Value
        $themed = ($wf + ' ' + $views + ' ' + $opt)
        $unthemed = $names | Where-Object { $themed -notmatch ('\b{0}\b' -f $_) }
        @($unthemed) | Should -BeNullOrEmpty
        $script:ShellText | Should -Match '-WorkflowButtons\s+\$script:WorkflowButtons'
        $script:ShellText | Should -Match '(?m)^Set-ButtonTheme'
    }

    It 'themes every button of each dialog: an accent style or Set-DialogButtonTheme' {
        $docs = @($script:XamlDocs | Where-Object { $_.Source -like 'start-dpcontentmgr*here-string*' })
        $docs.Count | Should -BeGreaterThan 0
        $called = ([regex]::Matches($script:ShellText, 'Set-DialogButtonTheme\s+-Dialog\s+\$dlg\s+-Name\s+([^\r\n]+)') | ForEach-Object { $_.Groups[1].Value }) -join ' '
        $bad = foreach ($d in $docs) {
            [xml]$x = $d.Text
            foreach ($b in @($x.SelectNodes("//*[local-name()='Button']"))) {
                $name = $b.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
                $style = $b.GetAttribute('Style')
                $key = if ($style -match 'StaticResource\s+([^\}\s]+)') { $Matches[1] } else { '' }
                $st = $x.SelectSingleNode(("//*[local-name()='Style'][@*[local-name()='Key']='{0}']" -f $key))
                $accent = $st -and $st.GetAttribute('BasedOn') -match 'Accent'
                if (-not $accent -and $called -notmatch ("'{0}'" -f $name)) { '{0}: {1} is not themed' -f $d.Source, $name }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }
}

Describe 'No raw exception text in the UI' {
    It 'flags raw exception text in a UI sink' {
        @(Get-RawExceptionToUi -ScriptText 'try { 1 } catch { Add-LogLine ("x {0}" -f $_.Exception.Message) }').Count | Should -Be 1
        @(Get-RawExceptionToUi -ScriptText 'try { 1 } catch { $row.Detail = $_.Exception.Message }').Count | Should -Be 1
        @(Get-RawExceptionToUi -ScriptText 'try { 1 } catch { Write-Log ("x {0}" -f $_.Exception.Message) -Level ERROR -Quiet; Add-LogLine "Failed. See the log file." }').Count | Should -Be 0
    }

    It 'sends no raw exception text to a UI sink in <Name>' -ForEach $script:PsFilesD {
        @(Get-RawExceptionToUi -Path $Path) | Should -BeNullOrEmpty
    }
}

Describe 'No hard-coded color in a style or a template' {
    It 'sets no color literal in any Style or ControlTemplate of <_.Source>' -ForEach @(Get-XamlDocument | Where-Object { $_.Source -notlike 'SuiteCommon.psm1*' }) {
        [xml]$x = $_.Text
        $nodes = @($x.SelectNodes('//*[local-name()="Style" or local-name()="ControlTemplate"]'))
        @(Get-HardColor -Nodes $nodes -Label $_.Source) | Should -BeNullOrEmpty
    }

    It 'scans the styles and templates of the main window (the scan is not empty)' {
        $doc = @($script:XamlDocs | Where-Object { $_.Source -eq 'MainWindow.xaml' })[0]
        [xml]$x = $doc.Text
        @($x.SelectNodes('//*[local-name()="Style"]')).Count | Should -BeGreaterThan 3
        @($x.SelectNodes('//*[local-name()="ControlTemplate"]')).Count | Should -BeGreaterThan 0
    }

    It 'detects a color literal in a style, a template and an attribute (the check itself)' {
        [xml]$x = '<ResourceDictionary xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"><Style x:Key="S" TargetType="Button"><Setter Property="Foreground" Value="White"/><Setter Property="Background"><Setter.Value><SolidColorBrush Color="#1E1E1E"/></Setter.Value></Setter><Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Accent}"/></Style><ControlTemplate x:Key="T" TargetType="Button"><Border BorderBrush="#555555" Background="{TemplateBinding Background}"/></ControlTemplate></ResourceDictionary>'
        $nodes = @($x.SelectNodes('//*[local-name()="Style" or local-name()="ControlTemplate"]'))
        $found = @(Get-HardColor -Nodes $nodes -Label 'sample')
        $found.Count | Should -Be 3
        ($found -join ' ') | Should -Match 'White'
        ($found -join ' ') | Should -Match '#1E1E1E'
        ($found -join ' ') | Should -Match '#555555'
    }
}
Describe 'Titles are in Title Case' {
    It 'recognizes Title Case' {
        Test-TitleCase 'Redistribute Failed...' | Should -BeTrue
        Test-TitleCase 'Remove from DP...' | Should -BeTrue
        Test-TitleCase 'Export CSV' | Should -BeTrue
        Test-TitleCase 'Configuration Manager Connection' | Should -BeTrue
        Test-TitleCase 'Status issues' | Should -BeFalse
        Test-TitleCase 'Export csv' | Should -BeFalse
    }

    It 'has Title Case for every button, header and window title in <_.Source>' -ForEach @(Get-XamlDocument | Where-Object { $_.Source -notlike 'SuiteCommon.psm1*' }) {
        @(Get-XamlTitle -Text $_.Text | Where-Object { -not (Test-TitleCase $_) }) | Should -BeNullOrEmpty
    }

    It 'finds titles to check in the main window and in the dialogs' {
        $docs = @(Get-XamlDocument)
        @(Get-XamlTitle -Text @($docs | Where-Object { $_.Source -eq 'MainWindow.xaml' })[0].Text).Count | Should -BeGreaterThan 10
        @($docs | Where-Object { $_.Source -like 'start-dpcontentmgr.ps1 here-string*' }).Count | Should -BeGreaterOrEqual 2
    }

    It 'has Title Case in the title of every bulk operation dialog of the script' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'start-dpcontentmgr.ps1'), [ref]$null, [ref]$null)
        $calls = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Show-BulkOpDialog' }, $true))
        $calls.Count | Should -BeGreaterThan 3
        $bad = foreach ($call in $calls) {
            $els = @($call.CommandElements)
            for ($i = 0; $i -lt $els.Count - 1; $i++) {
                if ($els[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and $els[$i].ParameterName -in 'Title', 'ActionVerb' -and $els[$i + 1] -is [System.Management.Automation.Language.StringConstantExpressionAst]) {
                    $t = [string]$els[$i + 1].Value
                    if (-not (Test-TitleCase $t)) { $t }
                }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }

    # A small word in the middle of a title stays in lower case. Test-TitleCase accepts both forms.
    It 'keeps the small words in lower case in the middle of a title' {
        $shell = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'start-dpcontentmgr.ps1') -Raw
        $xaml = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'MainWindow.xaml') -Raw
        $titles = @(Get-XamlTitle -Text $xaml) + @([regex]::Matches($shell, "Show-BulkOpDialog -Title '([^']+)'") | ForEach-Object { $_.Groups[1].Value })
        $titles.Count | Should -BeGreaterThan 10
        @($titles | Where-Object { $_ -cmatch '\s(A|An|The|And|Or|Of|To|In|On|For|Per|By|At|As|But|Nor|With|From)\s' }) | Should -BeNullOrEmpty
    }

    It 'has Title Case for every entry of the filter lists' {
        $shell = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'start-dpcontentmgr.ps1') -Raw
        $lists = @([regex]::Matches($shell, 'foreach \(\$it in @\(([^)]*)\)\)'))
        $lists.Count | Should -Be 3
        $entries = foreach ($l in $lists) { [regex]::Matches($l.Groups[1].Value, "'([^']+)'") | ForEach-Object { $_.Groups[1].Value } }
        @($entries).Count | Should -BeGreaterThan 10
        @($entries | Where-Object { -not (Test-TitleCase $_) -or $_ -cmatch '\s(A|An|The|And|Or|Of|To|In|On|For|With|From)\s' }) | Should -BeNullOrEmpty
    }

    It 'handles every filter entry in Update-Filter' {
        $shell = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'start-dpcontentmgr.ps1') -Raw
        foreach ($name in 'Healthy Only', 'Has Failures', 'Has In-Progress', 'Failed Only', 'In Progress Only') {
            $shell | Should -Match ("(?m)^\s+'" + [regex]::Escape($name) + "'\s+\{")
        }
    }

    It 'has Title Case in the file type of every save dialog filter' {
        $shell = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'start-dpcontentmgr.ps1') -Raw
        $filters = @([regex]::Matches($shell, "\.Filter = '([^|']+?) \(\*") | ForEach-Object { $_.Groups[1].Value })
        $filters.Count | Should -Be 2
        @($filters | Where-Object { -not (Test-TitleCase $_) }) | Should -BeNullOrEmpty
    }

    It 'has Title Case for every field label of the detail pane' {
        $shell = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'start-dpcontentmgr.ps1') -Raw
        $labels = @([regex]::Matches($shell, "(?m)^\s+\('([A-Za-z #]+):\s+\{0\}") | ForEach-Object { $_.Groups[1].Value })
        $labels.Count | Should -BeGreaterThan 6
        @($labels | Where-Object { -not (Test-TitleCase $_) }) | Should -BeNullOrEmpty
    }

    It 'has Title Case for every content type and every state name that the module supplies' {
        $mod = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'Module\DPContentMgrCommon.psm1') -Raw
        $types = @([regex]::Matches($mod, "ContentType\s*=\s*'([^']+)'") | ForEach-Object { $_.Groups[1].Value })
        $states = @([regex]::Matches($mod, "(?m)^\s+\d \{ '([^']+)' \}") | ForEach-Object { $_.Groups[1].Value })
        $types.Count | Should -BeGreaterOrEqual 7
        $states.Count | Should -Be 9
        @(($types + $states) | Where-Object { -not (Test-TitleCase $_) }) | Should -BeNullOrEmpty
    }
}


Describe 'Vendored SuiteCommon dialogs take ThemedButtonStyle (e)' {
    # The dialogs of SuiteCommon are vendored code. The suite repository (app-packager-suite) fixes them. This check keeps them fixed.
    It 'has no unthemed button in the vendored SuiteCommon XAML in <_.Source>' -ForEach @(Get-SuiteCommonXamlDocument | Where-Object { $_.Text -match '<Button\b' }) {
        $bad = @(Get-SuiteDialogButtonViolation -Text $_.Text -Source $_.Source)
        $bad | Should -BeNullOrEmpty
    }

    It 'finds the dialogs of SuiteCommon' {
        @(Get-SuiteCommonXamlDocument | Where-Object { $_.Text -match '<Button\b' }).Count | Should -BeGreaterOrEqual 3
    }

    It 'flags a button that has no style, a style based on MahApps and a literal color' {
        $ns = 'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"'
        $themed = '<Style x:Key="ThemedButtonStyle" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}"/>'
        @(Get-SuiteDialogButtonViolation -Text "<Grid $ns><Button x:Name=`"a`"/></Grid>" -Source 's').Count | Should -Be 1
        @(Get-SuiteDialogButtonViolation -Text "<Grid $ns><Grid.Resources>$themed<Style x:Key=`"S`" TargetType=`"Button`" BasedOn=`"{StaticResource MahApps.Styles.Button.Square}`"/></Grid.Resources><Button x:Name=`"a`" Style=`"{StaticResource S}`"/></Grid>" -Source 's').Count | Should -Be 2
        @(Get-SuiteDialogButtonViolation -Text "<Grid $ns><Grid.Resources>$themed</Grid.Resources><Button x:Name=`"a`" Style=`"{StaticResource ThemedButtonStyle}`" Background=`"Red`"/></Grid>" -Source 's').Count | Should -Be 1
        @(Get-SuiteDialogButtonViolation -Text "<Grid $ns><Grid.Resources>$themed<Style x:Key=`"S`" TargetType=`"Button`" BasedOn=`"{StaticResource ThemedButtonStyle}`"/></Grid.Resources><Button x:Name=`"a`" Style=`"{StaticResource S}`"/></Grid>" -Source 's').Count | Should -Be 0
    }
}
