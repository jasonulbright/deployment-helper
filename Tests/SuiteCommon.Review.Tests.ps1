#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }

<#
.SYNOPSIS
    Headless tests of the vendored SuiteCommon: the handoff guards and the background work of a site action.

.DESCRIPTION
    Covers the review findings of the work off the UI thread: a handoff that is too deep or is an array, a relative
    path, an error that a worker writes without throwing, a Cancel while the queue is delivered, the first progress
    text, the site drive on reuse, the Cancel while the connection is made, and the disposal of an abandoned pipeline.
    No window opens. Nothing touches the real profile or a site.
#>

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    Get-Module SuiteCommon | Remove-Module -Force -ErrorAction SilentlyContinue
    $script:manifest = Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psd1'
    Import-Module $script:manifest -Force -DisableNameChecking -WarningAction SilentlyContinue -ErrorAction Stop

    function New-PlanJson {
        param([string]$Producer = 'UpdatePlanner')
        return ('{{ "Format": "SuiteRingPlan", "SchemaVersion": 1, "CreatedUtc": "2026-11-23T10:00:00Z", "Producer": {{ "Name": "{0}", "Version": "1.2.3" }}, "Site": {{ "SiteCode": "AB1" }}, "Rings": [ ] }}' -f $Producer)
    }

    function Wait-Handle {
        param($Handle, [int]$TimeoutSec = 30)
        $until = (Get-Date).AddSeconds($TimeoutSec)
        while (-not (Receive-SuiteBgWork -Handle $Handle)) {
            if ((Get-Date) -gt $until) { throw 'The background work did not end.' }
            Start-Sleep -Milliseconds 50
        }
    }
}

AfterAll {
    Get-Module SuiteCommon | Remove-Module -Force -ErrorAction SilentlyContinue
}

Describe 'Write-SuiteHandoff guards' {
    It 'refuses a text that is nested too deep to check, and writes nothing' {
        $deep = '{"a":' * 14 + '{"password":"x"}' + '}' * 14
        $root = Join-Path $TestDrive 'deep'
        $r = Write-SuiteHandoff -SiteCode 'AB1' -Kind 'ring-plan' -Json $deep -DataRoot $root
        $r.Ok | Should -BeFalse
        $r.Message | Should -Match 'cannot be checked'
        Test-Path -LiteralPath $r.Path | Should -BeFalse
    }

    It 'still refuses a secret name and accepts a shallow clean object' {
        $root = Join-Path $TestDrive 'shallow'
        (Write-SuiteHandoff -SiteCode 'AB1' -Kind 'ring-plan' -Json '{"a":{"b":{"token":"x"}}}' -DataRoot $root).Ok | Should -BeFalse
        (Write-SuiteHandoff -SiteCode 'AB1' -Kind 'ring-plan' -Json (New-PlanJson) -DataRoot $root).Ok | Should -BeTrue
    }

    It 'refuses a one-element array and a longer array' {
        $root = Join-Path $TestDrive 'array'
        $one = Write-SuiteHandoff -SiteCode 'AB1' -Kind 'ring-plan' -Json ('[ ' + (New-PlanJson) + ' ]') -DataRoot $root
        $one.Ok | Should -BeFalse
        $one.Message | Should -Match 'not a JSON object'
        (Write-SuiteHandoff -SiteCode 'AB1' -Kind 'ring-plan' -Json ('[ ' + (New-PlanJson) + ', ' + (New-PlanJson) + ' ]') -DataRoot $root).Ok | Should -BeFalse
        Test-Path -LiteralPath $one.Path | Should -BeFalse
    }

    It 'writes below the location of the runspace when the data root is relative' {
        $base = Join-Path $TestDrive 'relwrite'
        $loc = Join-Path $base 'loc'
        $proc = Join-Path $base 'proc'
        [void](New-Item -ItemType Directory -Path $loc, $proc -Force)
        $saved = [Environment]::CurrentDirectory
        try {
            [Environment]::CurrentDirectory = $proc
            Push-Location -LiteralPath $loc
            $r = Write-SuiteHandoff -SiteCode 'AB1' -Kind 'ring-plan' -Json (New-PlanJson) -DataRoot 'data'
        }
        finally { Pop-Location; [Environment]::CurrentDirectory = $saved }
        $r.Ok | Should -BeTrue -Because $r.Message
        Test-Path -LiteralPath (Join-Path $loc 'data\sites\AB1\handoff\ring-plan.json') | Should -BeTrue
        Test-Path -LiteralPath (Join-Path $proc 'data') | Should -BeFalse
    }
}

Describe 'Read-SuiteHandoff guards' {
    It 'calls a file with a one-element array malformed' {
        $file = Join-Path $TestDrive 'array.json'
        [IO.File]::WriteAllText($file, ('[ ' + (New-PlanJson) + ' ]'))
        $r = Read-SuiteHandoff -Path $file -ExpectedKind 'SuiteRingPlan' -NowUtc ([datetime]'2026-11-23 12:00:00')
        $r.Status | Should -Be 'Malformed'
        $r.Data | Should -BeNullOrEmpty
    }

    It 'reads the file that it finds, not the file of the process directory, for a relative path' {
        $base = Join-Path $TestDrive 'relread'
        $loc = Join-Path $base 'loc'
        $proc = Join-Path $base 'proc'
        [void](New-Item -ItemType Directory -Path $loc, $proc -Force)
        [IO.File]::WriteAllText((Join-Path $loc 'plan.json'), (New-PlanJson -Producer 'FromLocation'))
        [IO.File]::WriteAllText((Join-Path $proc 'plan.json'), (New-PlanJson -Producer 'FromProcess'))
        $saved = [Environment]::CurrentDirectory
        try {
            [Environment]::CurrentDirectory = $proc
            Push-Location -LiteralPath $loc
            $r = Read-SuiteHandoff -Path 'plan.json' -ExpectedKind 'SuiteRingPlan' -NowUtc ([datetime]'2026-11-23 12:00:00')
        }
        finally { Pop-Location; [Environment]::CurrentDirectory = $saved }
        $r.Status | Should -Be 'Ok'
        $r.ProducerName | Should -Be 'FromLocation'
    }
}

Describe 'Background work of a site action' {
    BeforeAll {
        $script:rs = New-SuiteBgRunspace -ModulePath $script:manifest
        $script:worker = & (Get-Module SuiteCommon) { Get-SuiteUiWorkScript }
    }
    AfterAll { $script:rs.Close(); $script:rs.Dispose() }

    It 'reports an error that the work writes without throwing, with the result of the first step' {
        $work = { param($State) $State['Result'] = 'step 1 done'; Write-Error 'step 2 failed' }
        $h = Start-SuiteBgWork -Runspace $script:rs -ScriptBlock $script:worker -ArgumentList '', '', $work.ToString(), @() -CaptureErrorStream -NoTimer
        Wait-Handle $h
        $h.State['Error'] | Should -Be 'step 2 failed'
        $h.State['ErrorRecord'] | Should -Not -BeNullOrEmpty
        $h.State['Result'] | Should -Be 'step 1 done'
    }

    It 'leaves Error empty for a clean run' {
        $work = { param($State) $State['Result'] = 'done' }
        $h = Start-SuiteBgWork -Runspace $script:rs -ScriptBlock $script:worker -ArgumentList '', '', $work.ToString(), @() -CaptureErrorStream -NoTimer
        Wait-Handle $h
        $h.State['Error'] | Should -BeNullOrEmpty
        $h.State['ErrorRecord'] | Should -BeNullOrEmpty
        $h.State['Result'] | Should -Be 'done'
    }

    It 'takes an error of the error stream only when the caller asks for it' {
        $work = { param($State) $State['Result'] = 'partial'; Write-Error 'no throw' }
        $plain = Start-SuiteBgWork -Runspace $script:rs -ScriptBlock $work -NoTimer
        Wait-Handle $plain
        $plain.State['Error'] | Should -BeNullOrEmpty
        $asked = Start-SuiteBgWork -Runspace $script:rs -ScriptBlock $work -CaptureErrorStream -NoTimer
        Wait-Handle $asked
        $asked.State['Error'] | Should -Be 'no throw'
        $asked.State['Result'] | Should -Be 'partial'
    }

    It 'seeds the first progress text before the worker starts' {
        $work = { param($State) $State['Seen'] = [string]$State['Progress'] }
        $h = Start-SuiteBgWork -Runspace $script:rs -ScriptBlock $work -InitialProgress 'first text' -NoTimer
        Wait-Handle $h
        $h.State['Seen'] | Should -Be 'first text'
        $h.State['Progress'] | Should -Be 'first text'
    }

    It 'stops delivering queued items when read-only work is cancelled inside the tick' {
        $work = { param($State) 1..5 | ForEach-Object { $State['Queue'].Enqueue($_) } }
        $script:delivered = 0
        $script:cancelHandle = $null
        $onItem = { param($Item, $State) $script:delivered++; $script:cancelHandle.Discarded = $true }
        $h = Start-SuiteBgWork -Runspace $script:rs -ScriptBlock $work -OnItem $onItem -MaxItemsPerTick 200 -NoTimer
        $script:cancelHandle = $h
        $until = (Get-Date).AddSeconds(30)
        while (-not $h.State['Done'] -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 50 }
        [void](Receive-SuiteBgWork -Handle $h)
        $script:delivered | Should -Be 1
    }
}

Describe 'The site connection of the worker script' {
    BeforeAll {
        $script:rs2 = New-SuiteBgRunspace -ModulePath $script:manifest
        $script:worker = & (Get-Module SuiteCommon) { Get-SuiteUiWorkScript }
        $stubs = [powershell]::Create()
        $stubs.Runspace = $script:rs2
        [void]$stubs.AddScript({
                function global:Get-CMConnectionInfo { [pscustomobject]@{ SiteCode = 'ABC'; SMSProvider = 'prov' } }
                function global:Test-CMConnection { $true }
                function global:Disconnect-CMSite { }
                function global:Connect-CMSite { param($SiteCode, $SMSProvider) $env:RV_CONNECT_CALLS = [string]([int]$env:RV_CONNECT_CALLS + 1); Start-Sleep -Milliseconds 1500; $true }
            }).Invoke()
        $stubs.Dispose()
        $env:RV_CONNECT_CALLS = '0'
    }
    AfterAll { $script:rs2.Close(); $script:rs2.Dispose(); $env:RV_CONNECT_CALLS = $null }

    It 'enters the site drive again when the location is not on it, and marks the connection phase' {
        $work = { param($State) $State['Result'] = 'ran' }
        $h = Start-SuiteBgWork -Runspace $script:rs2 -ScriptBlock $script:worker -ArgumentList 'ABC', 'prov', $work.ToString(), @() -NoTimer
        $sawConnecting = $false
        $until = (Get-Date).AddSeconds(30)
        while (-not (Receive-SuiteBgWork -Handle $h)) {
            if ($h.State['Connecting']) { $sawConnecting = $true }
            if ((Get-Date) -gt $until) { throw 'The background work did not end.' }
            Start-Sleep -Milliseconds 25
        }
        $sawConnecting | Should -BeTrue
        $h.State['Connecting'] | Should -BeFalse
        $h.State['Result'] | Should -Be 'ran'
        [int]$env:RV_CONNECT_CALLS | Should -Be 1
    }

    It 'makes no connection when Cancel was set before the worker started' {
        $before = [int]$env:RV_CONNECT_CALLS
        $gate = {
            param($State, $WorkerText, $WorkText)
            $State['Cancel'] = $true
            & ([scriptblock]::Create($WorkerText)) $State 'ABC' 'prov' $WorkText @()
        }
        $work = { param($State) $State['Result'] = 'ran' }
        $h = Start-SuiteBgWork -Runspace $script:rs2 -ScriptBlock $gate -ArgumentList $script:worker.ToString(), $work.ToString() -NoTimer
        Wait-Handle $h
        $h.State['Cancelled'] | Should -BeTrue
        $h.State['Result'] | Should -BeNullOrEmpty
        [int]$env:RV_CONNECT_CALLS | Should -Be $before
    }
}

Describe 'Abandoned pipelines' {
    It 'are disposed after they have stopped' {
        $rs = [runspacefactory]::CreateRunspace()
        $rs.Open()
        try {
            $ps = [powershell]::Create()
            $ps.Runspace = $rs
            [void]$ps.AddScript({ Start-Sleep -Seconds 30 })
            [void]$ps.BeginInvoke()
            $until = (Get-Date).AddSeconds(10)
            while ([string]$ps.InvocationStateInfo.State -ne 'Running' -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 20 }
            & (Get-Module SuiteCommon) { param($p) Add-SuiteBgReap -PowerShell $p } $ps
            $until = (Get-Date).AddSeconds(30)
            $left = 1
            while ($left -gt 0 -and (Get-Date) -lt $until) {
                Start-Sleep -Milliseconds 100
                $left = & (Get-Module SuiteCommon) { Invoke-SuiteBgReap; $script:SuiteBgReapList.Count }
            }
            $left | Should -Be 0
        }
        finally { $rs.Close(); $rs.Dispose() }
    }
}
