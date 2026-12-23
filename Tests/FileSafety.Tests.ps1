#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }

<#
.SYNOPSIS
    Pester 5 tests for the file handling of DeploymentHelperCommon: the read size cap, the
    atomic write, the audit log append, the encoded reports and the run lock.

.DESCRIPTION
    Unit tests. No Configuration Manager cmdlet runs.
    Run: Invoke-Pester -Path .\Tests\FileSafety.Tests.ps1 -Output Detailed
#>

BeforeAll {
    . (Join-Path $PSScriptRoot 'CMStubs.ps1')
    Import-Module (Join-Path $PSScriptRoot '..\Module\DeploymentHelperCommon.psd1') -Force
    Initialize-Logging -LogPath (Join-Path $TestDrive 'filesafety.log')
}

Describe 'Read-DhBoundedText' {
    It 'reads a file that is under the cap' {
        $path = Join-Path $TestDrive 'small.txt'
        [System.IO.File]::WriteAllText($path, 'abc')
        Read-DhBoundedText -Path $path | Should -Be 'abc'
    }

    It 'refuses a file that is over the cap and names the cap' {
        $path = Join-Path $TestDrive 'big.txt'
        [System.IO.File]::WriteAllText($path, ('x' * 2048))
        { Read-DhBoundedText -Path $path -MaxBytes 1024 } | Should -Throw "*larger than*"
    }

    It 'refuses a plan, a run file and a template that are over the cap' {
        $big = ('x' * (11MB))
        $plan = Join-Path $TestDrive 'big-plan.json'
        [System.IO.File]::WriteAllText($plan, $big)
        { Import-RingPlan -Path $plan } | Should -Throw '*larger than 10 MB*'
        { Read-RingRun -Path $plan } | Should -Throw '*larger than 10 MB*'
        { Read-RolloutRun -Path $plan } | Should -Throw '*larger than 10 MB*'
        $dir = Join-Path $TestDrive 'big-templates'
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $dir 'big.json'), $big)
        [System.IO.File]::WriteAllText((Join-Path $dir 'ok.json'), '{"Name":"Ok"}')
        $templates = @(Get-DeploymentTemplates -TemplatePath $dir)
        $templates.Count | Should -Be 1
        $templates[0].Name | Should -Be 'Ok'
    }
}

Describe 'Get-DeploymentHistory' {
    It 'reads every record of a log under the cap' {
        $path = Join-Path $TestDrive 'history-small.jsonl'
        $lines = 1..50 | ForEach-Object { '{"ApplicationName":"App' + $_ + '","Result":"Success"}' }
        [System.IO.File]::WriteAllLines($path, $lines)
        $records = @(Get-DeploymentHistory -LogPath $path)
        $records.Count | Should -Be 50
        $records[49].ApplicationName | Should -Be 'App50'
    }

    It 'loads only the newest part of a log over the cap and leaves the file whole' {
        $path = Join-Path $TestDrive 'history-big.jsonl'
        $filler = 'y' * 4000
        $writer = New-Object System.IO.StreamWriter($path)
        try {
            for ($i = 1; $i -le 2800; $i++) { $writer.WriteLine('{"ApplicationName":"App' + $i + '","Note":"' + $filler + '"}') }
        }
        finally { $writer.Dispose() }
        $before = (Get-Item -LiteralPath $path).Length
        $before | Should -BeGreaterThan 10MB
        $records = @(Get-DeploymentHistory -LogPath $path)
        $records.Count | Should -BeLessThan 2800
        $records.Count | Should -BeGreaterThan 2000
        $records[-1].ApplicationName | Should -Be 'App2800'
        (Get-Item -LiteralPath $path).Length | Should -Be $before
    }
}

Describe 'Write-DhFileAtomic' {
    It 'creates a file and replaces an existing file without a leftover temporary file' {
        $path = Join-Path $TestDrive 'atomic.json'
        Write-DhFileAtomic -Path $path -Text 'one'
        Write-DhFileAtomic -Path $path -Text 'two'
        [System.IO.File]::ReadAllText($path) | Should -Be 'two'
        @(Get-ChildItem -LiteralPath $TestDrive -Filter 'atomic.json*.tmp').Count | Should -Be 0
    }

    It 'keeps the old file whole when the write fails' {
        $path = Join-Path $TestDrive 'atomic-keep.json'
        Write-DhFileAtomic -Path $path -Text 'old'
        $holder = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None)
        try { { Write-DhFileAtomic -Path $path -Text 'new' } | Should -Throw }
        finally { $holder.Dispose() }
        [System.IO.File]::ReadAllText($path) | Should -Be 'old'
        @(Get-ChildItem -LiteralPath $TestDrive -Filter 'atomic-keep.json*.tmp').Count | Should -Be 0
    }

    It 'saves a template and seeds the plan folder through the atomic write' {
        $template = Join-Path $TestDrive 'tpl\One.json'
        Save-DeploymentTemplate -TemplatePath $template -TemplateName 'One' -Config @{ TargetCollectionName = 'Pilot'; TargetCollectionID = 'MCM00010' }
        (Get-DeploymentTemplates -TemplatePath (Split-Path $template -Parent))[0].Name | Should -Be 'One'
        $folder = Join-Path $TestDrive 'seeded-plans'
        Initialize-RingPlanFolder -Path $folder | Should -BeGreaterThan 0
        @(Get-ChildItem -LiteralPath $folder -Filter '*.tmp').Count | Should -Be 0
    }
}

Describe 'Write-DeploymentLog append' {
    BeforeAll {
        $script:Rec = @{
            DeploymentType = 'Application'; ApplicationName = 'App1'; ApplicationVersion = '1.0'
            CollectionName = 'Col1'; CollectionID = 'MCM00010'; MemberCount = 1
            DeployPurpose = 'Available'; DeadlineDateTime = ''; DeploymentID = '1'; Result = 'Success'
        }
    }

    It 'appends one line per call and a reader can read while the log is open' {
        $path = Join-Path $TestDrive 'append.jsonl'
        [void](Write-DeploymentLog -LogPath $path -Record $script:Rec)
        $reader = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        try { (Write-DeploymentLog -LogPath $path -Record $script:Rec).Success | Should -BeTrue }
        finally { $reader.Dispose() }
        @(Get-DeploymentHistory -LogPath $path).Count | Should -Be 2
    }

    It 'tries again when another writer holds the file for a moment' {
        $path = Join-Path $TestDrive 'append-retry.jsonl'
        [System.IO.File]::WriteAllText($path, '')
        $holder = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        $release = [powershell]::Create().AddScript({
            param($h) Start-Sleep -Milliseconds 150; $h.Dispose()
        }).AddArgument($holder)
        $async = $release.BeginInvoke()
        try { & (Get-Module DeploymentHelperCommon) { param($P) Add-DhLogLine -Path $P -Line '{"a":1}' -Attempts 10 -DelayMilliseconds 100 } $path }
        finally { [void]$release.EndInvoke($async); $release.Dispose() }
        [System.IO.File]::ReadAllText($path) | Should -Match '"a":1'
    }

    It 'fails after the last try when the file stays locked' {
        $path = Join-Path $TestDrive 'append-locked.jsonl'
        [System.IO.File]::WriteAllText($path, '')
        $holder = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        try { { & (Get-Module DeploymentHelperCommon) { param($P) Add-DhLogLine -Path $P -Line 'x' -Attempts 2 -DelayMilliseconds 10 } $path } | Should -Throw }
        finally { $holder.Dispose() }
    }
}

Describe 'Export-DeploymentHistoryHtml encoding' {
    BeforeAll {
        $script:Hostile = [PSCustomObject]@{
            Timestamp = '2026-04-14'; User = 'T\A'; DeploymentType = 'Application'
            ApplicationName = '<script>alert(1)</script>'; ApplicationVersion = '1.0'
            CollectionName = '<img src=x onerror=alert(2)>'; MemberCount = 1; DeployPurpose = 'Available'
            DeadlineDateTime = ''; DeploymentID = '1'; Result = "Success' onmouseover='x"; PlanName = 'P&Q'; RingName = '"R"'
        }
    }

    It 'encodes every cell' {
        $path = Join-Path $TestDrive 'hostile.html'
        Export-DeploymentHistoryHtml -Records @($script:Hostile) -OutputPath $path
        $html = [System.IO.File]::ReadAllText($path)
        $html | Should -Not -Match '<script>alert'
        $html | Should -Not -Match '<img src'
        $html | Should -Match '&lt;script&gt;alert\(1\)&lt;/script&gt;'
        $html | Should -Match 'P&amp;Q'
    }

    It 'takes the cell class from the fixed list and never from the result text' {
        $path = Join-Path $TestDrive 'hostile-class.html'
        Export-DeploymentHistoryHtml -Records @($script:Hostile) -OutputPath $path
        $html = [System.IO.File]::ReadAllText($path)
        $html | Should -Match "<td class='success'>"
        $html | Should -Not -Match "onmouseover='x"
    }
}

Describe 'Export-DeploymentHistoryCsv formula text' {
    It 'puts an apostrophe before a text that starts like a formula and leaves other values' -ForEach @(
        @{ Value = '=HYPERLINK("http://x","y")'; Expected = '''=HYPERLINK("http://x","y")' }
        @{ Value = '+1+1'; Expected = '''+1+1' }
        @{ Value = '-2'; Expected = '-2' }
        @{ Value = '-x'; Expected = '''-x' }
        @{ Value = '@SUM(A1)'; Expected = '''@SUM(A1)' }
        @{ Value = '7-Zip'; Expected = '7-Zip' }
    ) {
        $path = Join-Path $TestDrive 'formula.csv'
        Export-DeploymentHistoryCsv -Records @([PSCustomObject]@{ ApplicationName = $Value; MemberCount = 5 }) -OutputPath $path
        $row = @(Import-Csv -LiteralPath $path)[0]
        $row.ApplicationName | Should -BeExactly $Expected
        $row.MemberCount | Should -Be '5'
    }

    It 'keeps the ring columns of a mixed log' {
        $path = Join-Path $TestDrive 'formula-mixed.csv'
        Export-DeploymentHistoryCsv -Records @(
            [PSCustomObject]@{ ApplicationName = 'A' }
            [PSCustomObject]@{ ApplicationName = 'B'; RingName = '=cmd' }) -OutputPath $path
        @(Import-Csv -LiteralPath $path)[1].RingName | Should -BeExactly "'=cmd"
    }

    It 'writes a UTF-8 byte order mark and replaces an existing file without a temp file' {
        $path = Join-Path $TestDrive 'replace.csv'
        Set-Content -LiteralPath $path -Value 'old content'
        Export-DeploymentHistoryCsv -Records @([PSCustomObject]@{ ApplicationName = 'New' }) -OutputPath $path
        ([System.IO.File]::ReadAllBytes($path)[0..2] -join ',') | Should -Be '239,187,191'
        (Get-Content -LiteralPath $path -Raw) | Should -Not -Match 'old content'
        @(Import-Csv -LiteralPath $path)[0].ApplicationName | Should -Be 'New'
        @(Get-ChildItem -LiteralPath $TestDrive -Filter 'replace.csv.*.tmp').Count | Should -Be 0
    }
}

Describe 'Test-RingPlan offset range' {
    BeforeAll {
        function Get-PlanErrorText {
            param($Available, $Deadline, [string]$Purpose = 'Required')
            $ring = @{ Name = 'QA'; CollectionID = 'MCM00101'; Purpose = $Purpose; AvailableOffsetDays = $Available }
            if ($null -ne $Deadline) { $ring.DeadlineOffsetDays = $Deadline }
            $plan = @{ Name = 'Range'; TimeBasedOn = 'LocalTime'; HoldLaterRings = $false; Rings = @($ring) }
            return (@((ConvertTo-RingPlan -InputObject $plan).Errors) -join '|')
        }
    }

    It 'accepts the limit of 3650 days' {
        Get-PlanErrorText -Available 0 -Deadline 3650 | Should -BeNullOrEmpty
    }

    It 'refuses an available offset over 3650 days' {
        Get-PlanErrorText -Available 4000 -Deadline $null -Purpose 'Available' | Should -Match 'AvailableOffsetDays must be a number of days, 0 to 3650'
    }

    It 'refuses a deadline offset over 3650 days' {
        Get-PlanErrorText -Available 0 -Deadline 99999999 | Should -Match 'DeadlineOffsetDays, 0 to 3650'
    }
}

Describe 'Run lock with owner and time' {
    BeforeEach {
        $script:RunPath = Join-Path $TestDrive ('lock-{0}.json' -f [guid]::NewGuid().ToString('N'))
        $script:Lock = $script:RunPath + '.lock'
    }

    It 'records the user, the computer, the process id and the UTC time' {
        $lock = Enter-RingRunLock -Path $script:RunPath
        try {
            $text = [System.IO.File]::ReadAllText($lock)
            $text | Should -Match ('process {0}, UTC \d{{4}}-\d{{2}}-\d{{2}}T\d{{2}}:\d{{2}}:\d{{2}}Z\)' -f $PID)
            $text | Should -Match ([regex]::Escape($env:COMPUTERNAME))
        }
        finally { Exit-RingRunLock -LockPath $lock }
    }

    It 'keeps a fresh lock of a live session' {
        $lock = Enter-RingRunLock -Path $script:RunPath
        try {
            Test-RingRunLockStale -LockPath $lock | Should -BeFalse
            { Enter-RingRunLock -Path $script:RunPath } | Should -Throw "*delete $lock*"
        }
        finally { Exit-RingRunLock -LockPath $lock }
    }

    It 'treats an old lock of a process that is gone as stale and takes it again' {
        $taken = [datetime]::UtcNow.AddHours(-30).ToString('yyyy-MM-ddTHH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
        Mock Get-Process { $null } -ModuleName DeploymentHelperCommon
        [System.IO.File]::WriteAllText($script:Lock, ('DOM\user on {0} at 2026-01-01 08:00:00 (process 4242, UTC {1}Z)' -f $env:COMPUTERNAME, $taken))
        Test-RingRunLockStale -LockPath $script:Lock | Should -BeTrue
        $lock = Enter-RingRunLock -Path $script:RunPath
        try { [System.IO.File]::ReadAllText($lock) | Should -Match ('process {0}' -f $PID) }
        finally { Exit-RingRunLock -LockPath $lock }
    }

    It 'treats an old lock as stale when the process id now belongs to a newer process' {
        $taken = [datetime]::UtcNow.AddHours(-30).ToString('yyyy-MM-ddTHH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
        Mock Get-Process { [PSCustomObject]@{ StartTime = [datetime]::Now.AddHours(-1) } } -ModuleName DeploymentHelperCommon
        [System.IO.File]::WriteAllText($script:Lock, ('DOM\user on {0} at 2026-01-01 08:00:00 (process 4242, UTC {1}Z)' -f $env:COMPUTERNAME, $taken))
        Test-RingRunLockStale -LockPath $script:Lock | Should -BeTrue
        Remove-Item -LiteralPath $script:Lock -Force
    }

    It 'keeps an old lock of a process that has run since before the lock was taken' {
        $taken = [datetime]::UtcNow.AddHours(-30).ToString('yyyy-MM-ddTHH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
        Mock Get-Process { [PSCustomObject]@{ StartTime = [datetime]::Now.AddHours(-100) } } -ModuleName DeploymentHelperCommon
        [System.IO.File]::WriteAllText($script:Lock, ('DOM\user on {0} at 2026-01-01 08:00:00 (process 4242, UTC {1}Z)' -f $env:COMPUTERNAME, $taken))
        Test-RingRunLockStale -LockPath $script:Lock | Should -BeFalse
        Remove-Item -LiteralPath $script:Lock -Force
    }

    It 'keeps a recent lock even when its process is gone' {
        $taken = [datetime]::UtcNow.AddHours(-1).ToString('yyyy-MM-ddTHH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
        Mock Get-Process { $null } -ModuleName DeploymentHelperCommon
        [System.IO.File]::WriteAllText($script:Lock, ('DOM\user on {0} at 2026-01-01 08:00:00 (process 4242, UTC {1}Z)' -f $env:COMPUTERNAME, $taken))
        Test-RingRunLockStale -LockPath $script:Lock | Should -BeFalse
        Remove-Item -LiteralPath $script:Lock -Force
    }

    It 'keeps a lock whose time is not a real date' {
        [System.IO.File]::WriteAllText($script:Lock, ('DOM\user on {0} at 2026-01-01 08:00:00 (process 4242, UTC 2026-13-45T99:99:99Z)' -f $env:COMPUTERNAME))
        Test-RingRunLockStale -LockPath $script:Lock | Should -BeFalse
        { Enter-RingRunLock -Path $script:RunPath } | Should -Throw "*delete $($script:Lock)*"
        Remove-Item -LiteralPath $script:Lock -Force
    }

    It 'does not remove a lock that another session replaced after it was judged stale' {
        $global:Fx = $script:Lock
        $global:FxNew = 'DOM\other on PC at 2026-12-01 08:00:00 (process 7, UTC 2026-12-01T08:00:00Z)'
        [System.IO.File]::WriteAllText($script:Lock, 'DOM\user on OTHERPC at 2026-01-01 08:00:00 (process 1, UTC 2026-01-01T08:00:00Z)')
        # The first check says stale; at that moment another session swaps in a new lock.
        Mock Test-RingRunLockStale { [System.IO.File]::WriteAllText($global:Fx, $global:FxNew); $true } -ModuleName DeploymentHelperCommon
        { Enter-RingRunLock -Path $script:RunPath } | Should -Throw '*locked by*other*'
        [System.IO.File]::ReadAllText($script:Lock) | Should -Be $global:FxNew
        Remove-Item -LiteralPath $script:Lock -Force
        Remove-Variable -Name Fx, FxNew -Scope Global -ErrorAction SilentlyContinue
    }

    It 'keeps an old lock of another computer and a lock in the old format' -ForEach @(
        @{ Text = 'DOM\user on OTHERPC at 2026-01-01 08:00:00 (process 0, UTC 2026-01-01T08:00:00Z)' }
        @{ Text = 'DOM\user on PC at 2026-01-01 08:00:00' }
    ) {
        [System.IO.File]::WriteAllText($script:Lock, $Text)
        Test-RingRunLockStale -LockPath $script:Lock | Should -BeFalse
        { Enter-RingRunLock -Path $script:RunPath } | Should -Throw "*delete $($script:Lock)*"
        Remove-Item -LiteralPath $script:Lock -Force
    }
}
