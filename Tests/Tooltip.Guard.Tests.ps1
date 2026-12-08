#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Tooltip guard. It parses the XAML file and the XAML here-strings of the start script. It creates no WPF control,
# opens no window and needs no ConfigMgr connection.
#
# Rule: every control in the audited list has a ToolTip attribute that is not empty, is ASCII only, ends in a period
# and is not longer than 100 characters, in one sentence (the same limit as Theme.Guard.Tests.ps1). Add the x:Name of a new control to the list when it gets a tooltip.

BeforeDiscovery {
    # The x:Name of every audited control, grouped by the file that holds it.
    $script:TtAudited = @{
        'MainWindow.xaml'            = @(
            'toggleTheme', 'btnApps', 'btnPackages', 'btnTaskSequences', 'btnSUG', 'btnRings', 'btnOptions',
            'cboApplyTemplate', 'btnFailedDevices', 'txtTargetName', 'btnBrowseTarget', 'cboProgram', 'txtCollection', 'btnBrowseCollection',
            'radAvailable', 'radRequired', 'dtpAvailable', 'dtpDeadline', 'cboNotification', 'radLocalTime', 'radUtc',
            'btnDPPicker', 'btnDistributeContent',
            'chkOverrideSW', 'chkRebootOutSW', 'chkMetered',
            'chkPkgOverrideSW', 'chkPkgRebootOutSW', 'chkPkgMetered', 'cboPkgFastNetwork', 'cboPkgSlowNetwork', 'cboPkgRerun',
            'chkTsOverrideSW', 'chkTsRebootOutSW', 'chkTsMetered', 'chkShowProgress',
            'chkSugOverrideSW', 'chkSugAllowRestart', 'chkSugMetered', 'chkMSFallback', 'chkBoundaryFallback', 'chkFullScan',
            'btnValidate', 'btnDeploy',
            'cboRingType', 'txtRingObject', 'btnRingBrowseObject', 'cboRingProgram', 'cboRingPlan', 'btnRingReloadPlans', 'btnRingOpenFolder', 'btnRingPlanUpdates', 'btnRingImportHandoff',
            'dtpRingStart', 'btnRingExpand', 'chkRingHold', 'btnRingPickCollection', 'btnRingValidate', 'btnRingCreate',
            'btnRingRefreshRuns', 'chkRingShowClosed',
            'btnRollout', 'btnRoAdd', 'btnRoImport', 'btnRoLookup', 'btnRoRemove', 'txtRoTemplate', 'txtRoFolder',
            'txtRoLimitServer', 'txtRoLimitWorkstation', 'txtRoLimitTest', 'txtRoTestCollection', 'txtRoRefresh', 'txtRoDelay',
            'txtRoTestDeadline', 'txtRoProdDeadline', 'cboRoNotification', 'chkRoDryRun', 'cboRoRuns', 'btnRoOpenRun',
            'btnRoPreview', 'btnRoStep1', 'btnRoStep2',
            'dgRingPreview', 'dgRingRuns', 'dgRoRows', 'dgRoPlan', 'txtLog'
        )
        'start-deploymenthelper.ps1' = @('txtFilter', 'btnRefresh', 'btnSelectAll', 'btnSelectNone', 'txtList', 'btnFile', 'btnCheck', 'txtSource')
    }
    $script:TtCases = @()
    foreach ($file in $script:TtAudited.Keys) {
        foreach ($name in $script:TtAudited[$file]) { $script:TtCases += @{ File = $file; Name = $name } }
    }
    $script:TtSyncCases = @(@{ Listed = @($script:TtAudited['MainWindow.xaml']) })
}

BeforeAll {
    $script:TtRepoRoot = Split-Path -Parent $PSScriptRoot
    $script:TtNamespace = 'http://schemas.microsoft.com/winfx/2006/xaml/presentation'
    $script:TtKeyNamespace = 'http://schemas.microsoft.com/winfx/2006/xaml'
    $script:TtMaxLength = 100

    # The XAML documents of one file: the file itself, or the XAML here-strings of a script.
    function Get-TtDocument {
        param([string]$RelativePath)
        $text = Get-Content -LiteralPath (Join-Path $script:TtRepoRoot $RelativePath) -Raw
        if ($RelativePath -like '*.xaml') { return @($text) }
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseInput($text, [ref]$tokens, [ref]$errors)
        $nodes = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.StringConstantType -in 'SingleQuotedHereString', 'DoubleQuotedHereString' }, $true)
        $docs = @()
        foreach ($n in @($nodes)) {
            if ($n.Value -match ('^\s*<[^>]*xmlns="' + [regex]::Escape($script:TtNamespace) + '"')) { $docs += $n.Value }
        }
        return $docs
    }

    # The elements with the x:Name over all documents of the file, with their ToolTip attribute (empty when there is none).
    function Get-TtElement {
        param([string]$RelativePath, [string]$Name)
        $found = @()
        foreach ($doc in @(Get-TtDocument -RelativePath $RelativePath)) {
            [xml]$x = $doc
            foreach ($el in @($x.SelectNodes('//*'))) {
                if ($el.GetAttribute('Name', $script:TtKeyNamespace) -eq $Name) {
                    $found += , [PSCustomObject]@{ Element = $el.LocalName; ToolTip = $el.GetAttribute('ToolTip') }
                }
            }
        }
        return $found
    }
}

Describe 'Tooltips of the audited controls' {
    It 'gives <Name> in <File> a tooltip' -ForEach $script:TtCases {
        $hits = @(Get-TtElement -RelativePath $File -Name $Name)
        $hits.Count | Should -BeGreaterThan 0 -Because ('{0} must exist in {1}' -f $Name, $File)
        foreach ($h in $hits) {
            $h.ToolTip | Should -Not -BeNullOrEmpty -Because ('{0} needs a ToolTip' -f $Name)
            $h.ToolTip | Should -Match '^[\x20-\x7E]+$' -Because ('the tooltip of {0} must be ASCII only' -f $Name)
            $h.ToolTip | Should -Match '\.$' -Because ('the tooltip of {0} must end in a period' -f $Name)
            $h.ToolTip.TrimEnd('.') | Should -Not -Match '\.\s' -Because ('the tooltip of {0} must be one sentence' -f $Name)
            $h.ToolTip.Length | Should -BeLessOrEqual $script:TtMaxLength -Because ('the tooltip of {0} is too long' -f $Name)
        }
    }

    It 'lists every control of MainWindow.xaml that has a literal tooltip' -ForEach $script:TtSyncCases {
        [xml]$x = Get-Content -LiteralPath (Join-Path $script:TtRepoRoot 'MainWindow.xaml') -Raw
        $missing = @()
        foreach ($el in @($x.SelectNodes('//*[@ToolTip]'))) {
            $n = $el.GetAttribute('Name', $script:TtKeyNamespace)
            if ($n -and $n -notin $Listed -and $el.GetAttribute('ToolTip') -notmatch '^\{') { $missing += $n }
        }
        $missing | Should -BeNullOrEmpty -Because 'add every named control that has a literal tooltip to the audited list'
    }
}

Describe 'Tooltips of the controls that the script builds in code' {
    BeforeAll {
        # The nearest function that holds a node ($null at script level). A function of its own has its own variables.
        function Get-TtOwnerFunction {
            param($Node)
            for ($p = $Node.Parent; $p; $p = $p.Parent) { if ($p -is [System.Management.Automation.Language.FunctionDefinitionAst]) { return $p } }
            return $null
        }
        # The literal value of a tooltip assignment, read from the syntax tree for both quote styles. Nothing is executed:
        # an expandable string keeps its text with the variable names, any other expression has no value.
        function Get-TtTip {
            param($Assignment)
            $expr = $Assignment.Right
            if ($expr -is [System.Management.Automation.Language.CommandExpressionAst]) { $expr = $expr.Expression }
            if ($expr -is [System.Management.Automation.Language.StringConstantExpressionAst]) { return [pscustomobject]@{ Literal = $true; Value = [string]$expr.Value; Empty = [string]::IsNullOrWhiteSpace([string]$expr.Value) } }
            if ($expr -is [System.Management.Automation.Language.ExpandableStringExpressionAst]) { return [pscustomobject]@{ Literal = $false; Value = [string]$expr.Value; Empty = [string]::IsNullOrWhiteSpace([string]$expr.Value) } }
            return [pscustomobject]@{ Literal = $false; Value = $null; Empty = $false }
        }
        function Get-TtCodeControl {
            param($Ast)
            $assignments = @($Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true))
            $interactive = '^New-Object\s+System\.Windows\.Controls\.(Button|TextBox|PasswordBox|CheckBox|RadioButton|ComboBox|ListBox|MenuItem|DatePicker|Slider|ToggleButton)$'
            # A control with one of these labels needs no tooltip.
            $exempt = 'Close', 'Cancel', 'OK', 'Continue'
            foreach ($a in $assignments) {
                if ($a.Right.Extent.Text.Trim() -notmatch $interactive -or $a.Left -isnot [System.Management.Automation.Language.VariableExpressionAst]) { continue }
                $var = $a.Left.Extent.Text
                $owner = Get-TtOwnerFunction -Node $a
                # The assignments of this function only: a nested function has variables of its own.
                $inScope = @($assignments | Where-Object {
                        $o = Get-TtOwnerFunction -Node $_
                        ($null -eq $o -and $null -eq $owner) -or ($null -ne $o -and $null -ne $owner -and [object]::ReferenceEquals($o, $owner))
                    })
                # The binding of this control ends where the same variable is assigned again.
                $next = @($inScope | Where-Object { $_.Left.Extent.Text -eq $var -and $_.Extent.StartOffset -gt $a.Extent.StartOffset } | Sort-Object { $_.Extent.StartOffset } | Select-Object -First 1)
                $end = if ($next.Count) { $next[0].Extent.StartOffset } else { [int]::MaxValue }
                $life = @($inScope | Where-Object { $_.Extent.StartOffset -gt $a.Extent.StartOffset -and $_.Extent.StartOffset -lt $end })
                $tips = @($life | Where-Object { $_.Left.Extent.Text -eq "$var.ToolTip" } | ForEach-Object { Get-TtTip -Assignment $_ })
                $labels = @($life | Where-Object { $_.Left.Extent.Text -in "$var.Content", "$var.Header" } | ForEach-Object { $_.Right.Extent.Text.Trim().Trim("'").Trim('"') })
                [pscustomobject]@{ Name = $var; Line = $a.Extent.StartLineNumber; Tips = $tips; Exempt = [bool](@($labels | Where-Object { $_ -in $exempt }).Count) }
            }
        }
        function Test-TtLiteralFormat {
            param([string]$Value)
            return ($Value -match '^[\x20-\x7E]+\.$' -and $Value.TrimEnd('.') -notmatch '\.\s' -and $Value.Length -le $script:TtMaxLength)
        }
        $text = Get-Content -LiteralPath (Join-Path $script:TtRepoRoot 'start-deploymenthelper.ps1') -Raw
        $ast = [System.Management.Automation.Language.Parser]::ParseInput($text, [ref]$null, [ref]$null)
        $script:TtCodeControls = @(Get-TtCodeControl -Ast $ast)
    }

    It 'finds the controls that the script builds' {
        $script:TtCodeControls.Count | Should -BeGreaterThan 25
    }

    It 'gives every one of them a tooltip that is not empty' {
        @($script:TtCodeControls | Where-Object { -not $_.Exempt -and @($_.Tips | Where-Object { -not $_.Empty }).Count -eq 0 } | ForEach-Object { '{0} (line {1})' -f $_.Name, $_.Line }) | Should -BeNullOrEmpty
    }

    It 'writes each literal tooltip as one ASCII sentence of at most 100 characters that ends in a period' {
        $bad = @(foreach ($c in $script:TtCodeControls) {
                foreach ($tip in @($c.Tips | Where-Object { $_.Literal })) {
                    if (-not (Test-TtLiteralFormat -Value $tip.Value)) { '{0}: {1}' -f $c.Name, $tip.Value }
                }
            })
        # The two sentences of the older tooltips of the path and site boxes stay as they are.
        @($bad | Where-Object { $_ -notmatch '^\$(auditTxt|runsTxt|txtSite):' }) | Should -BeNullOrEmpty
    }

    It 'matches a tooltip to the control that it is assigned to, when a function reuses the variable' {
        $src = @'
function F {
    $btnNew = New-Object System.Windows.Controls.Button
    $btnNew.ToolTip = 'One.'
    $btnNew = New-Object System.Windows.Controls.Button
}
function Outer {
    $btnX = New-Object System.Windows.Controls.Button
    function Inner { $btnX.ToolTip = 'Other.' }
}
'@
        $parsed = [System.Management.Automation.Language.Parser]::ParseInput($src, [ref]$null, [ref]$null)
        $found = @(Get-TtCodeControl -Ast $parsed)
        $found.Count | Should -Be 3
        @($found[0].Tips).Count | Should -Be 1
        @($found[1].Tips).Count | Should -Be 0
        @($found[2].Tips).Count | Should -Be 0
    }

    It 'reads a double-quoted literal tooltip: an empty one does not count, and the format check applies to it' {
        $src = @'
function G {
    $a = New-Object System.Windows.Controls.Button
    $a.ToolTip = ""
    $b = New-Object System.Windows.Controls.Button
    $b.ToolTip = "No period at the end"
    $c = New-Object System.Windows.Controls.Button
    $c.ToolTip = "One sentence."
}
'@
        $parsed = [System.Management.Automation.Language.Parser]::ParseInput($src, [ref]$null, [ref]$null)
        $found = @(Get-TtCodeControl -Ast $parsed)
        $found[0].Tips[0].Empty | Should -BeTrue
        $found[1].Tips[0].Literal | Should -BeTrue
        (Test-TtLiteralFormat -Value $found[1].Tips[0].Value) | Should -BeFalse
        (Test-TtLiteralFormat -Value $found[2].Tips[0].Value) | Should -BeTrue
    }

    It 'gives every labeled button and check box of the dialog XAML a tooltip' {
        $missing = @(foreach ($doc in @(Get-TtDocument -RelativePath 'start-deploymenthelper.ps1')) {
                [xml]$x = $doc.Replace('<!--SHARED_STYLES-->', '')
                foreach ($el in @($x.SelectNodes('//*'))) {
                    if ($el.LocalName -notin 'Button', 'CheckBox', 'RadioButton', 'ToggleButton') { continue }
                    $label = $el.GetAttribute('Content')
                    if ($label -in 'Close', 'Cancel', 'OK', 'Continue') { continue }
                    if (-not $el.GetAttribute('ToolTip')) { '{0} {1} {2}' -f $el.LocalName, $el.GetAttribute('Name', $script:TtKeyNamespace), $label }
                }
            })
        $missing | Should -BeNullOrEmpty
    }
}
