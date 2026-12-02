#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
[System.Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseDeclaredVarsMoreThanAssignments', '', Justification = 'The cut-out shell functions read these stand-in controls through scope.')]
param ()
# The site work of the window runs in a background runspace (Q-143). These tests check what Cancel leaves undone and what
# the window reports, and that the start script makes no Configuration Manager call on the UI thread. The module
# functions run here with mocked cmdlet wrappers. No window opens and no site is needed.

BeforeAll {
    . "$PSScriptRoot\TestHelpers.ps1"
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction SilentlyContinue
    Import-AppModule
    Initialize-Logging -LogPath (Join-Path $TestDrive 'site-work.log')

    function New-WorkState { return @{ Cancel = $false; Progress = ''; Result = $null; Queue = (New-Object System.Collections.Queue) } }
    function New-Ring {
        param([int]$Index, [string]$DPGroup = '')
        [PSCustomObject]@{ Index = $Index; Name = "R$Index"; Purpose = 'Required'; CollectionID = "MCM0000$Index"; DPGroup = $DPGroup
            AvailableDateTime = [datetime]'2098-12-01T08:00:00'; DeadlineDateTime = [datetime]'2098-12-02T08:00:00'; SuccessThresholdPercent = $null }
    }
    function New-Validated {
        param([object[]]$Rows)
        $collections = @{}
        foreach ($r in $Rows) { $collections[[int]$r.Index] = [PSCustomObject]@{ Name = $r.Name; CollectionID = $r.CollectionID; MemberCount = 1 } }
        @{ Type = 'Application'; Name = 'App'; ProgramName = ''; Object = [PSCustomObject]@{ LocalizedDisplayName = 'App'; SoftwareVersion = '1.0'; CI_ID = 1; CI_UniqueID = 'A/1'; ModelName = 'A' }
            Plan = [PSCustomObject]@{ Name = 'Plan'; TimeBasedOn = 'LocalTime' }; Rows = $Rows; Collections = $collections }
    }
}

Describe 'Cancel of one deployment' {
    BeforeEach {
        $script:State = New-WorkState
        $script:Audit = Join-Path $TestDrive ('audit-{0}.jsonl' -f [guid]::NewGuid().ToString('N'))
        $script:Params = @{
            Application = [PSCustomObject]@{ LocalizedDisplayName = 'App'; SoftwareVersion = '1.0' }
            Collection = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00001'; MemberCount = 2 }
            DeployPurpose = 'Available'; AvailableDateTime = [datetime]'2026-12-01T08:00:00'
        }
        Mock Get-DhDuplicateBlockMessage -ModuleName DeploymentHelperCommon { '' }
        Mock Invoke-ApplicationDeployment -ModuleName DeploymentHelperCommon { @{ Success = $true; DeploymentID = 16777300; Error = $null } }
    }

    It 'creates nothing and writes no audit record when Cancel is set before the start' {
        $script:State.Cancel = $true
        $out = Invoke-DhGuardedDeployment -State $script:State -Type Application -Parameters $script:Params -AuditLogPath $script:Audit
        $out.Outcome | Should -Be 'Cancelled'
        Should -Invoke Invoke-ApplicationDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
        Test-Path -LiteralPath $script:Audit | Should -BeFalse
    }

    It 'creates nothing when Cancel is selected during the duplicate check' {
        Mock Get-DhDuplicateBlockMessage -ModuleName DeploymentHelperCommon { $global:DhTestState.Cancel = $true; '' }
        $global:DhTestState = $script:State
        try { $out = Invoke-DhGuardedDeployment -State $script:State -Type Application -Parameters $script:Params -AuditLogPath $script:Audit }
        finally { Remove-Variable -Name DhTestState -Scope Global }
        $out.Outcome | Should -Be 'Cancelled'
        Should -Invoke Invoke-ApplicationDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }

    It 'finishes a create that has started, writes its audit record and says that Cancel came late' {
        Mock Invoke-ApplicationDeployment -ModuleName DeploymentHelperCommon { $global:DhTestState.Cancel = $true; @{ Success = $true; DeploymentID = 16777300; Error = $null } }
        $global:DhTestState = $script:State
        try { $out = Invoke-DhGuardedDeployment -State $script:State -Type Application -Parameters $script:Params -AuditLogPath $script:Audit }
        finally { Remove-Variable -Name DhTestState -Scope Global }
        $out.Outcome | Should -Be 'Done'
        $out.CancelLate | Should -BeTrue
        $out.Audit.Success | Should -BeTrue
        (Get-Content -LiteralPath $script:Audit -Raw) | Should -Match '16777300'
    }

    It 'leaves the outcome Creating when the create call does not return' {
        Mock Invoke-ApplicationDeployment -ModuleName DeploymentHelperCommon { throw 'The pipeline broke.' }
        { Invoke-DhGuardedDeployment -State $script:State -Type Application -Parameters $script:Params -AuditLogPath $script:Audit } | Should -Throw
        $script:State.Result.Outcome | Should -Be 'Creating'
    }

    It 'reports a duplicate and creates nothing' {
        Mock Get-DhDuplicateBlockMessage -ModuleName DeploymentHelperCommon { 'A matching deployment now exists.' }
        $out = Invoke-DhGuardedDeployment -State $script:State -Type Application -Parameters $script:Params -AuditLogPath $script:Audit
        $out.Outcome | Should -Be 'Duplicate'
        Should -Invoke Invoke-ApplicationDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }
}

Describe 'Cancel of a content distribution' {
    It 'stops before the next group and names what was sent and what was not' {
        $global:DhTestState = New-WorkState
        Mock Get-DhDistributionTarget -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ PackageID = 'MCM00001'; LocalizedDisplayName = 'App' } }
        Mock Invoke-ContentDistributionToGroups -ModuleName DeploymentHelperCommon { $global:DhTestState.Cancel = $true; @{ Group = $DPGroupNames[0]; Success = $true } }
        try { $out = Invoke-DhContentDistribution -State $global:DhTestState -Workflow Apps -Name 'App' -DPGroupNames 'G1', 'G2', 'G3' }
        finally { Remove-Variable -Name DhTestState -Scope Global }
        $out.Cancelled | Should -BeTrue
        @($out.Results).Count | Should -Be 1
        $out.NotSent -join ',' | Should -Be 'G2,G3'
        Should -Invoke Invoke-ContentDistributionToGroups -ModuleName DeploymentHelperCommon -Times 1 -Exactly
    }
}

Describe 'Cancel of a ring run' {
    BeforeEach {
        $script:Audit = Join-Path $TestDrive ('audit-{0}.jsonl' -f [guid]::NewGuid().ToString('N'))
        $global:DhTestState = New-WorkState
        Mock Get-RingObjectIdentity -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ ID = 'A'; Name = 'App' } }
        Mock Test-RingPreflight -ModuleName DeploymentHelperCommon {
            @{ Ok = $true; Object = [PSCustomObject]@{ LocalizedDisplayName = 'App'; SoftwareVersion = '1.0' }; ObjectMessage = ''
                Rings = @(@{ Collection = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00001'; MemberCount = 1 }; Message = '' }) }
        }
        Mock Invoke-RingDeployment -ModuleName DeploymentHelperCommon { @{ Success = $true; DeploymentID = 100; DeploymentUniqueID = 'U'; Error = $null } }
        Mock New-RingAuditRecord -ModuleName DeploymentHelperCommon { @{ DeploymentType = 'Application'; Result = 'x' } }
    }
    AfterEach { Remove-Variable -Name DhTestState -Scope Global -ErrorAction SilentlyContinue }

    It 'creates no deployment after Cancel during the distribution, and says that the content was sent' {
        Mock Invoke-ContentDistributionToGroups -ModuleName DeploymentHelperCommon { $global:DhTestState.Cancel = $true; @{ Group = 'DPG'; Success = $true } }
        $v = New-Validated -Rows @(New-Ring -Index 1 -DPGroup 'DPG')
        $r = Invoke-DhRingStep -State $global:DhTestState -Validated $v -Ring $v.Rows[0] -Collection $v.Collections[1] -RunId 'R1' -AuditLogPath $script:Audit
        $r.Success | Should -BeFalse
        $r.Cancelled | Should -BeTrue
        $r.Error | Should -Match 'content was sent to distribution point group DPG; the deployment was not created'
        Should -Invoke Invoke-RingDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }

    It 'finishes the ring in work and starts no further ring' {
        Mock Invoke-RingDeployment -ModuleName DeploymentHelperCommon { $global:DhTestState.Cancel = $true; @{ Success = $true; DeploymentID = 100; DeploymentUniqueID = 'U'; Error = $null } }
        $v = New-Validated -Rows @((New-Ring -Index 1), (New-Ring -Index 2), (New-Ring -Index 3))
        $out = Invoke-DhRingRunAll -State $global:DhTestState -Validated $v -RunId 'R1' -AuditLogPath $script:Audit
        $out.Cancelled | Should -BeTrue
        @($out.Created) -join ',' | Should -Be '1'
        $out.Failure | Should -BeNullOrEmpty
        $out.Checks[1] | Should -Be 'Created: 100'
        Should -Invoke Invoke-RingDeployment -ModuleName DeploymentHelperCommon -Times 1 -Exactly
    }

    It 'writes no run file when a held run is cancelled before it starts' {
        $global:DhTestState.Cancel = $true
        $folder = Join-Path $TestDrive 'runs-cancelled'
        $v = New-Validated -Rows @(New-Ring -Index 1)
        $out = Invoke-DhRingRunHeld -State $global:DhTestState -Validated $v -RunId 'R1' -AuditLogPath $script:Audit -RunFolder $folder
        $out.Cancelled | Should -BeTrue
        $out.Message | Should -Match 'Nothing was created and no run file was written'
        Test-Path -LiteralPath $folder | Should -BeFalse
    }

    It 'reads no further run from the site after Cancel, and still lists every run' {
        Mock Get-RingRunFile -ModuleName DeploymentHelperCommon { @([PSCustomObject]@{ Name = 'a.json'; FullName = 'C:\none\a.json' }, [PSCustomObject]@{ Name = 'b.json'; FullName = 'C:\none\b.json' }) }
        Mock Get-RingLiveSummary -ModuleName DeploymentHelperCommon { throw 'The site must not be read.' }
        Mock Enter-RingRunLock -ModuleName DeploymentHelperCommon { throw 'No lock after Cancel.' }
        Mock Read-RingRun -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ Rings = @() } }
        $global:DhTestState.Cancel = $true
        $entries = Get-DhRingRunState -State $global:DhTestState -RunFolder 'C:\none' -Live
        @($entries).Count | Should -Be 2
        @($entries | Where-Object { $_.Live }).Count | Should -Be 0
        Should -Invoke Enter-RingRunLock -ModuleName DeploymentHelperCommon -Times 0 -Exactly
        ($global:DhTestState.Queue.ToArray() -join "`n") | Should -Match '2 run\(s\) were not reconciled'
    }
}

Describe 'Cancel of a rollout stage' {
    It 'finishes the item in work, saves the run and leaves the next items planned' {
        $global:DhTestState = New-WorkState
        Mock Invoke-RolloutItem -ModuleName DeploymentHelperCommon { $global:DhTestState.Cancel = $true; @{ Success = $true; CollectionId = 'MCM00099'; DeploymentId = '5'; Error = ''; Created = $true } }
        Mock Save-RolloutRun -ModuleName DeploymentHelperCommon { 'file' }
        $items = 1..3 | ForEach-Object { [PSCustomObject]@{ Index = $_; CollectionName = "C$_"; CollectionId = ''; Exists = $false; Status = 'Planned'; Message = ''; DeploymentId = '' } }
        try {
            $out = Invoke-DhRolloutStage -State $global:DhTestState -Items $items -Settings @{} -Schedule @{} -RunId 'RO' -AuditLogPath 'a' -RunFolder 'f' -DryRun $false -Run ([PSCustomObject]@{ RunId = 'RO' })
        }
        finally { Remove-Variable -Name DhTestState -Scope Global }
        $out.Done | Should -Be 1
        $out.Cancelled | Should -BeTrue
        $out.NotRun -join ',' | Should -Be '2,3'
        $items[0].Status | Should -Be 'Done'
        $items[1].Status | Should -Be 'Planned'
        Should -Invoke Save-RolloutRun -ModuleName DeploymentHelperCommon -Times 1 -Exactly
    }
}

Describe 'A ring step re-checks Cancel and the deadline at the create' {
    BeforeEach {
        $script:Audit = Join-Path $TestDrive ('audit-{0}.jsonl' -f [guid]::NewGuid().ToString('N'))
        $global:DhTestState = New-WorkState
        $global:DhProbeCount = 0
        Mock Get-RingObjectIdentity -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ ID = 'A'; Name = 'App' } }
        Mock Test-RingPreflight -ModuleName DeploymentHelperCommon {
            @{ Ok = $true; Object = [PSCustomObject]@{ LocalizedDisplayName = 'App'; SoftwareVersion = '1.0' }; ObjectMessage = ''
                Rings = @(@{ Collection = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00001'; MemberCount = 1 }; Message = '' }) }
        }
        Mock Invoke-RingDeployment -ModuleName DeploymentHelperCommon { @{ Success = $true; DeploymentID = 100; DeploymentUniqueID = 'U'; Error = $null } }
        Mock New-RingAuditRecord -ModuleName DeploymentHelperCommon { @{ DeploymentType = 'Application'; Result = 'x' } }
    }
    AfterEach {
        Remove-Variable -Name DhTestState -Scope Global -ErrorAction SilentlyContinue
        Remove-Variable -Name DhProbeCount -Scope Global -ErrorAction SilentlyContinue
    }

    It 'creates nothing when Cancel is selected while the final audit probe runs' {
        Mock Test-DeploymentLogWritable -ModuleName DeploymentHelperCommon { $global:DhTestState.Cancel = $true; @{ Success = $true; Error = '' } }
        $v = New-Validated -Rows @(New-Ring -Index 1)
        $r = Invoke-DhRingStep -State $global:DhTestState -Validated $v -Ring $v.Rows[0] -Collection $v.Collections[1] -RunId 'R1' -AuditLogPath $script:Audit
        $r.Success | Should -BeFalse
        $r.Cancelled | Should -BeTrue
        $r.Error | Should -Match 'Nothing was changed'
        Should -Invoke Invoke-RingDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }

    It 'keeps the fact that the content was sent when Cancel comes during the final audit probe' {
        Mock Invoke-ContentDistributionToGroups -ModuleName DeploymentHelperCommon { @{ Group = 'DPG'; Success = $true } }
        Mock Test-DeploymentLogWritable -ModuleName DeploymentHelperCommon {
            $global:DhProbeCount++
            if ($global:DhProbeCount -ge 2) { $global:DhTestState.Cancel = $true }
            @{ Success = $true; Error = '' }
        }
        $v = New-Validated -Rows @(New-Ring -Index 1 -DPGroup 'DPG')
        $r = Invoke-DhRingStep -State $global:DhTestState -Validated $v -Ring $v.Rows[0] -Collection $v.Collections[1] -RunId 'R1' -AuditLogPath $script:Audit
        $r.Cancelled | Should -BeTrue
        $r.Error | Should -Match 'content was sent to distribution point group DPG; the deployment was not created'
        Should -Invoke Invoke-RingDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }

    It 'does not create a Required ring whose deadline has passed by the time of the create' {
        $ring = New-Ring -Index 1
        $ring.AvailableDateTime = [datetime]'2020-01-01T08:00:00'
        $ring.DeadlineDateTime = [datetime]'2020-01-02T08:00:00'
        $v = New-Validated -Rows @($ring)
        $r = Invoke-DhRingStep -State $global:DhTestState -Validated $v -Ring $v.Rows[0] -Collection $v.Collections[1] -RunId 'R1' -AuditLogPath $script:Audit
        $r.Success | Should -BeFalse
        $r.Error | Should -Match 'has passed'
        $r.Error | Should -Match 'Review a new schedule'
        Should -Invoke Invoke-RingDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }

    It 'creates the ring when the deadline is still ahead' {
        $v = New-Validated -Rows @(New-Ring -Index 1)
        $r = Invoke-DhRingStep -State $global:DhTestState -Validated $v -Ring $v.Rows[0] -Collection $v.Collections[1] -RunId 'R1' -AuditLogPath $script:Audit
        $r.Success | Should -BeTrue
        Should -Invoke Invoke-RingDeployment -ModuleName DeploymentHelperCommon -Times 1 -Exactly
    }
}

Describe 'A held ring run under the run lock' {
    BeforeEach {
        $script:Audit = Join-Path $TestDrive ('audit-{0}.jsonl' -f [guid]::NewGuid().ToString('N'))
        $global:DhTestState = New-WorkState
        $global:DhSaveCount = 0
        Mock Get-RingObjectIdentity -ModuleName DeploymentHelperCommon { @{ ID = 'A'; Name = 'App'; Type = 'Application'; ProgramName = '' } }
        Mock Test-RingPreflight -ModuleName DeploymentHelperCommon {
            @{ Ok = $true; Object = [PSCustomObject]@{ LocalizedDisplayName = 'App'; SoftwareVersion = '1.0' }; ObjectMessage = ''
                Rings = @(@{ Collection = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00001'; MemberCount = 1 }; Message = '' }) }
        }
        Mock New-RingAuditRecord -ModuleName DeploymentHelperCommon { @{ DeploymentType = 'Application'; Result = 'x' } }
    }
    AfterEach {
        Remove-Variable -Name DhTestState -Scope Global -ErrorAction SilentlyContinue
        Remove-Variable -Name DhSaveCount -Scope Global -ErrorAction SilentlyContinue
    }

    It 'starts nothing when another session advanced ring 1 before the lock was taken' {
        Mock Invoke-RingDeployment -ModuleName DeploymentHelperCommon { @{ Success = $true; DeploymentID = 100; DeploymentUniqueID = 'U'; Error = $null } }
        Mock Read-RingRun -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ Rings = @([PSCustomObject]@{ Index = 1; Status = 'Created' }) } }
        $folder = Join-Path $TestDrive 'runs-advanced'
        $v = New-Validated -Rows @((New-Ring -Index 1), (New-Ring -Index 2))
        $out = Invoke-DhRingRunHeld -State $global:DhTestState -Validated $v -RunId 'R1' -AuditLogPath $script:Audit -RunFolder $folder
        $out.Title | Should -Be 'Ring Run Not Started'
        $out.Message | Should -Match 'ring 1 is Created'
        Should -Invoke Invoke-RingDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
        @(Get-ChildItem -LiteralPath $folder -Filter '*.lock' -ErrorAction SilentlyContinue).Count | Should -Be 0
    }

    It 'says that ring 1 is still Creating when the rollback cannot be saved' {
        Mock Invoke-RingDeployment -ModuleName DeploymentHelperCommon { @{ Success = $false; DeploymentID = $null; DeploymentUniqueID = $null; Error = 'The create failed.' } }
        Mock Save-RingRun -ModuleName DeploymentHelperCommon { $global:DhSaveCount++; if ($global:DhSaveCount -ge 2) { throw 'disk full' } }
        $folder = Join-Path $TestDrive 'runs-rollback-fails'
        $v = New-Validated -Rows @((New-Ring -Index 1), (New-Ring -Index 2))
        $out = Invoke-DhRingRunHeld -State $global:DhTestState -Validated $v -RunId 'R1' -AuditLogPath $script:Audit -RunFolder $folder
        $out.Title | Should -Be 'Ring 1 Failed'
        $out.Message | Should -Match 'still saved as Creating'
    }

    It 'says only that the run stays open when the rollback was saved' {
        Mock Invoke-RingDeployment -ModuleName DeploymentHelperCommon { @{ Success = $false; DeploymentID = $null; DeploymentUniqueID = $null; Error = 'The create failed.' } }
        Mock Save-RingRun -ModuleName DeploymentHelperCommon { $global:DhSaveCount++ }
        $folder = Join-Path $TestDrive 'runs-rollback-saved'
        $v = New-Validated -Rows @((New-Ring -Index 1), (New-Ring -Index 2))
        $out = Invoke-DhRingRunHeld -State $global:DhTestState -Validated $v -RunId 'R1' -AuditLogPath $script:Audit -RunFolder $folder
        $out.Title | Should -Be 'Ring 1 Failed'
        $out.Message | Should -Not -Match 'still saved as Creating'
        $out.Message | Should -Match 'The run stays open'
    }
}

Describe 'A rollout stage stops when the run file cannot record progress' {
    It 'starts no further item and names the items that did not run' {
        $global:DhTestState = New-WorkState
        Mock Invoke-RolloutItem -ModuleName DeploymentHelperCommon { @{ Success = $true; CollectionId = 'MCM00099'; DeploymentId = '5'; Error = ''; Created = $true } }
        Mock Save-RolloutRun -ModuleName DeploymentHelperCommon { throw 'The folder is not available.' }
        $items = 1..3 | ForEach-Object { [PSCustomObject]@{ Index = $_; CollectionName = "C$_"; CollectionId = ''; Exists = $false; Status = 'Planned'; Message = ''; DeploymentId = '' } }
        try {
            $out = Invoke-DhRolloutStage -State $global:DhTestState -Items $items -Settings @{} -Schedule @{} -RunId 'RO' -AuditLogPath 'a' -RunFolder 'f' -DryRun $false -Run ([PSCustomObject]@{ RunId = 'RO' })
            $queued = $global:DhTestState.Queue.ToArray() -join "`n"
        }
        finally { Remove-Variable -Name DhTestState -Scope Global }
        $out.Done | Should -Be 1
        $out.RunFileFailed | Should -BeTrue
        $out.NotRun -join ',' | Should -Be '2,3'
        Should -Invoke Invoke-RolloutItem -ModuleName DeploymentHelperCommon -Times 1 -Exactly
        $queued | Should -Match 'Item\(s\) 2, 3 did not run'
    }
}

Describe 'The window reports a cancelled or unfinished deployment' {
    BeforeAll {
        $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot 'start-deploymenthelper.ps1'), [ref]$null, [ref]$null)
        foreach ($n in 'Complete-DhDeploymentWork', 'Show-DhNotice', 'Show-DhOutcome', 'Get-DhWorkErrorText', 'Add-LogLine', 'Set-StatusText') {
            $def = $script:Ast.Find({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $n }, $true)
            if (-not $def) { throw "function $n not found in the script" }
            . ([scriptblock]::Create($def.Extent.Text))
        }
        function New-Work {
            param($Result, [string]$ErrorText, [switch]$CancelRequested)
            [PSCustomObject]@{ Result = $Result; Error = $(if ($ErrorText) { $ErrorText } else { $null }); ErrorRecord = $null; ConnectFailed = $false; Abandoned = $false; CancelRequested = [bool]$CancelRequested }
        }
    }
    BeforeEach {
        $txtStatus = [PSCustomObject]@{ Text = '' }
        $txtLog = [PSCustomObject]@{ Text = '' }
        $txtLog | Add-Member -MemberType ScriptMethod -Name AppendText -Value { param($t) $this.Text += $t }
        $txtLog | Add-Member -MemberType ScriptMethod -Name ScrollToEnd -Value { }
        $window = [PSCustomObject]@{ Name = 'owner' }
        $btnDeploy = [PSCustomObject]@{ Visibility = 'Visible' }
        $script:Shown = [System.Collections.ArrayList]::new()
        Mock Show-ThemedMessage { [void]$script:Shown.Add(@{ Title = $Title; Message = $Message }); 'OK' }
        function Reset-ValidationUi { }
        function Show-AuditWriteFailure { }
    }

    It 'says that nothing was created after a cancel' {
        Complete-DhDeploymentWork -Type Application -Work (New-Work -Result @{ Outcome = 'Cancelled' } -CancelRequested)
        $txtStatus.Text | Should -Be 'Deployment cancelled. Nothing was created.'
        $script:Shown[0].Message | Should -Match 'Nothing was created'
    }

    It 'says that the result is not known when the create call did not return' {
        Complete-DhDeploymentWork -Type Application -Work (New-Work -Result @{ Outcome = 'Creating' } -ErrorText 'The provider went away.')
        $script:Shown[0].Title | Should -Be 'Deployment Result Not Known'
        $script:Shown[0].Message | Should -Match 'not known whether the deployment exists'
        $script:Shown[0].Message | Should -Match 'The provider went away'
    }

    It 'says that the deployment exists when Cancel came after the create' {
        $out = @{ Outcome = 'Done'; CancelLate = $true; Result = @{ Success = $true; DeploymentID = 77 }; Audit = @{ Success = $true } }
        Complete-DhDeploymentWork -Type Application -Work (New-Work -Result $out -CancelRequested)
        $txtLog.Text | Should -Match 'Deployment succeeded\. AssignmentID=77'
        $script:Shown[0].Title | Should -Be 'Cancel Came After the Create'
        $script:Shown[0].Message | Should -Match 'The deployment exists \(ID 77\)'
    }
}

Describe 'The window makes no Configuration Manager call on the UI thread' {
    BeforeAll {
        $siteRx = '^(Get|New|Set|Add|Remove|Start|Stop|Invoke|Update|Move|Import|Copy|Rename|Enable|Disable|Publish|Approve|Deny|Clear|Suspend|Resume|Sync)-CM(?!ConnectionInfo$|Connection$|Site$|Schedule$)\w*$|^(Get-CimInstance|Invoke-CimMethod|Set-CimInstance|Invoke-WmiMethod|Get-WmiObject|Connect-CMSite|Test-CMConnection)$'
        $moduleAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot 'Module\DeploymentHelperCommon.psm1'), [ref]$null, [ref]$null)
        $calls = @{}
        foreach ($fd in $moduleAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
            $calls[$fd.Name] = @($fd.Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
        }
        $site = @{}
        do {
            $changed = $false
            foreach ($k in @($calls.Keys)) {
                if (-not $site.ContainsKey($k) -and @($calls[$k] | Where-Object { $_ -match $siteRx -or $site.ContainsKey($_) }).Count) { $site[$k] = $true; $changed = $true }
            }
        } while ($changed)

        # The calls of the window thread. A script block is background work only when it binds to -ScriptBlock of Invoke-DhWork
        # (or to AddScript): the script block of -OnItem runs on the dispatcher. Get-DhRingRunState reads local run files, unless
        # -Live (or a splat, which may hold it) is given.
        function Test-LiveArgument {
            param($Command)
            foreach ($el in @($Command.CommandElements)) {
                if ($el -is [System.Management.Automation.Language.CommandParameterAst] -and 'Live'.StartsWith($el.ParameterName, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
                if ($el -is [System.Management.Automation.Language.VariableExpressionAst] -and $el.Splatted) { return $true }
            }
            return $false
        }
        function Test-WorkerScriptBlock {
            param($Command, $ScriptBlockAst)
            $elements = @($Command.CommandElements)
            for ($k = 1; $k -lt $elements.Count; $k++) {
                $el = $elements[$k]
                if ($el -isnot [System.Management.Automation.Language.CommandParameterAst] -or $el.ParameterName -ne 'ScriptBlock') { continue }
                if ($el.Argument -and [object]::ReferenceEquals($el.Argument, $ScriptBlockAst)) { return $true }
                if (-not $el.Argument -and ($k + 1) -lt $elements.Count -and [object]::ReferenceEquals($elements[$k + 1], $ScriptBlockAst)) { return $true }
            }
            return $false
        }
        function Get-UiSiteCall {
            param($Ast, [hashtable]$SiteMap, [string]$SiteRegex)
            foreach ($c in $Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
                $name = $c.GetCommandName()
                if (-not $name -or -not ($SiteMap.ContainsKey($name) -or $name -match $SiteRegex)) { continue }
                if ($name -eq 'Get-DhRingRunState' -and -not (Test-LiveArgument -Command $c)) { continue }
                $inBackground = $false
                for ($p = $c.Parent; $p; $p = $p.Parent) {
                    if ($p -isnot [System.Management.Automation.Language.ScriptBlockExpressionAst]) { continue }
                    $q = $p.Parent
                    if ($q -is [System.Management.Automation.Language.CommandAst] -and $q.GetCommandName() -eq 'Invoke-DhWork' -and (Test-WorkerScriptBlock -Command $q -ScriptBlockAst $p)) { $inBackground = $true }
                    if ($q -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $q.Member.Extent.Text -eq 'AddScript') { $inBackground = $true }
                }
                if (-not $inBackground) { '{0} (line {1})' -f $name, $c.Extent.StartLineNumber }
            }
        }
        $script:SiteRx = $siteRx
        $shellAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot 'start-deploymenthelper.ps1'), [ref]$null, [ref]$null)
        $script:UiCalls = @(Get-UiSiteCall -Ast $shellAst -SiteMap $site -SiteRegex $siteRx)
        $script:SiteFunctions = $site
    }

    It 'exempts only the script block of -ScriptBlock of Invoke-DhWork' {
        $inWorker = [System.Management.Automation.Language.Parser]::ParseInput('Invoke-DhWork -Title t -ScriptBlock { Get-CimInstance X }', [ref]$null, [ref]$null)
        $inOnItem = [System.Management.Automation.Language.Parser]::ParseInput('Invoke-DhWork -Title t -OnItem { Get-CimInstance X } -ScriptBlock { 1 }', [ref]$null, [ref]$null)
        @(Get-UiSiteCall -Ast $inWorker -SiteMap @{} -SiteRegex $script:SiteRx) | Should -BeNullOrEmpty
        @(Get-UiSiteCall -Ast $inOnItem -SiteMap @{} -SiteRegex $script:SiteRx).Count | Should -Be 1
    }

    It 'exempts Get-DhRingRunState only for a local read' {
        $map = @{ 'Get-DhRingRunState' = $true }
        $local = [System.Management.Automation.Language.Parser]::ParseInput('Get-DhRingRunState -RunFolder $f -Closed:$c', [ref]$null, [ref]$null)
        $live = [System.Management.Automation.Language.Parser]::ParseInput('Get-DhRingRunState -RunFolder $f -Live', [ref]$null, [ref]$null)
        $splat = [System.Management.Automation.Language.Parser]::ParseInput('Get-DhRingRunState @args1', [ref]$null, [ref]$null)
        @(Get-UiSiteCall -Ast $local -SiteMap $map -SiteRegex $script:SiteRx) | Should -BeNullOrEmpty
        @(Get-UiSiteCall -Ast $live -SiteMap $map -SiteRegex $script:SiteRx).Count | Should -Be 1
        @(Get-UiSiteCall -Ast $splat -SiteMap $map -SiteRegex $script:SiteRx).Count | Should -Be 1
    }

    It 'knows the site functions of the module' {
        foreach ($n in 'Invoke-ApplicationDeployment', 'Invoke-RolloutItem', 'Test-RingPreflight', 'Invoke-DhRingStep') { $script:SiteFunctions.ContainsKey($n) | Should -BeTrue -Because $n }
    }

    It 'calls a site function from the window thread only to read run files without the site' {
        # Get-DhRingRunState without -Live reads the run files only.
        @($script:UiCalls) | Should -BeNullOrEmpty
    }

    It 'keeps the window open while a site action runs' {
        $text = Get-Content -LiteralPath (Join-Path $script:AppRoot 'start-deploymenthelper.ps1') -Raw
        $closing = [regex]::Match($text, '(?s)\$window\.Add_Closing\(\{.*??
\}\)').Value
        $closing | Should -Match '(?s)if \(Test-SuiteUiWorkActive\) \{ \$e\.Cancel = \$true; return \}.*Close-SuiteBgRunspace'
    }

    It 'has no Dispatcher pump that stands in for background work' {
        (Get-Content -LiteralPath (Join-Path $script:AppRoot 'start-deploymenthelper.ps1') -Raw) | Should -Not -Match 'Dispatcher\.Invoke\(\[Action\]'
    }
}

Describe 'The window handles the site settings, a cancelled connect and a failed stage' {
    BeforeAll {
        $script:Ast2 = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot 'start-deploymenthelper.ps1'), [ref]$null, [ref]$null)
        $script:ShellText = Get-Content -LiteralPath (Join-Path $script:AppRoot 'start-deploymenthelper.ps1') -Raw
        function Get-ShellFunctionText {
            param([string]$Name)
            $def = $script:Ast2.Find({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $Name }, $true)
            if (-not $def) { throw "function $Name not found in the script" }
            return $def.Extent.Text
        }
    }

    It 'sends no work to the site when the site code or the SMS Provider is not set' {
        . ([scriptblock]::Create((Get-ShellFunctionText -Name 'Invoke-DhWork')))
        function Invoke-SuiteUiWork { param($Owner, $Runspace, $Title, $Message, $ScriptBlock, $ArgumentList, [switch]$ReadOnly, $SiteCode, $SMSProvider, $OnItem) $null = $Owner, $Runspace, $Title, $Message, $ScriptBlock, $ArgumentList, $ReadOnly, $SiteCode, $SMSProvider, $OnItem; $script:SuiteCalled = $true; [PSCustomObject]@{ Result = 'ran'; ConnectFailed = $false } }
        $window = $null
        $script:WorkRunspace = [PSCustomObject]@{ RunspaceStateInfo = [PSCustomObject]@{ State = 'Opened' } }
        $script:SuiteCalled = $false
        $script:ConnectedToCM = $true
        $global:Prefs = @{ SiteCode = ''; SMSProvider = 'prov.example' }
        try {
            $w = Invoke-DhWork -Title 'T' -Message 'M' -ScriptBlock { }
            $w.Error | Should -Match 'not set'
            $w.ConnectFailed | Should -BeTrue
            $script:SuiteCalled | Should -BeFalse
            $script:ConnectedToCM | Should -BeFalse
            $global:Prefs = @{ SiteCode = 'ABC'; SMSProvider = 'prov.example' }
            (Invoke-DhWork -Title 'T' -Message 'M' -ScriptBlock { }).Result | Should -Be 'ran'
            $script:SuiteCalled | Should -BeTrue
        }
        finally { Remove-Variable -Name Prefs -Scope Global -ErrorAction SilentlyContinue }
    }

    It 'does not accept the result of a connect that the user cancelled' {
        . ([scriptblock]::Create((Get-ShellFunctionText -Name 'Connect-IfNeeded')))
        function Add-LogLine { param($Message) $null = $Message }
        function Set-StatusText { param($Text) $null = $Text }
        function Update-FooterSite { }
        function Invoke-DhWork { param($Owner, [switch]$ReadOnly, $Title, $Message, $ScriptBlock) $null = $Owner, $ReadOnly, $Title, $Message, $ScriptBlock; $script:ConnectWork }
        $window = $null
        $global:Prefs = @{ SiteCode = 'ABC'; SMSProvider = 'prov.example' }
        try {
            $script:ConnectedToCM = $false
            $script:ConnectWork = [PSCustomObject]@{ Result = $true; Abandoned = $true }
            Connect-IfNeeded | Should -BeFalse
            $script:ConnectedToCM | Should -BeFalse
            $script:ConnectWork = [PSCustomObject]@{ Result = $true; Abandoned = $false }
            Connect-IfNeeded | Should -BeTrue
            $script:ConnectedToCM | Should -BeTrue
        }
        finally { Remove-Variable -Name Prefs -Scope Global -ErrorAction SilentlyContinue }
    }

    It 'resets the validation when the site code or the SMS Provider changes' {
        $m = [regex]::Match($script:ShellText, '(?s)\$applyConnectionChange = \{.*?\r?\n    \}')
        $m.Success | Should -BeTrue
        $m.Value | Should -Match 'Reset-ValidationUi'
        $m.Value | Should -Match 'Disconnect-CMSite'
    }

    It 'says that every group was sent only when no group failed' {
        (Get-ShellFunctionText -Name 'Invoke-DhDistribute') | Should -Match 'if \(\$work\.CancelRequested -and \$failed\.Count -eq 0\) \{ Add-LogLine -Message ''Cancel was selected during the last group'
    }

    It 'reports a dry run that stopped by an error as a failure in both steps' {
        foreach ($fn in 'Invoke-RolloutStep1', 'Invoke-RolloutStep2') {
            $text = Get-ShellFunctionText -Name $fn
            $text | Should -Match 'if \(\$dry\) \{ Set-StatusText -Text \$\(if \(\$stage\.Failed\) \{ ''Dry run stopped by an error' -Because $fn
        }
    }

    It 'says that an offset of 0 leaves the deadline unchanged' {
        $script:ShellText | Should -Match 'Hours from the available time to the deadline, or 0 to leave the deadline unchanged\.'
        $script:ShellText | Should -Not -Match '0 for no deadline'
    }
}
