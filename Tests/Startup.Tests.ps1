#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Start-up without the ConfigMgr console: the message is plain text, the call
# returns $false, and no raw exception reaches the user.

BeforeAll {
    . "$PSScriptRoot\TestHelpers.ps1"
    Import-AppModule
}

Describe 'Connect-CMSite without the ConfigMgr module' {
    BeforeEach {
        $script:logged = [System.Collections.ArrayList]::new()
        Mock Write-Log { [void]$script:logged.Add(@{ Message = $Message; Level = $Level }) } -ModuleName SuiteCommon
        Mock Get-Module { $null } -ModuleName SuiteCommon -ParameterFilter { $Name -eq 'ConfigurationManager' }
        Mock Resolve-ConfigurationManagerModulePath { $null } -ModuleName SuiteCommon
    }

    It 'returns false and logs a plain error when no console is installed' {
        Connect-CMSite -SiteCode 'MCM' -SMSProvider 'cm01.contoso.com' | Should -BeFalse
        $script:logged.Count | Should -Be 1
        $script:logged[0].Level | Should -Be 'ERROR'
        $script:logged[0].Message | Should -Be 'ConfigurationManager module not found. Make sure that the Configuration Manager console is installed.'
    }

    It 'returns false when the given module path does not exist' {
        Connect-CMSite -SiteCode 'MCM' -SMSProvider 'cm01' -CMModulePath (Join-Path $TestDrive 'nope\ConfigurationManager.psd1') | Should -BeFalse
        $script:logged[0].Message | Should -BeLike 'ConfigurationManager module not found*'
    }

    It 'writes no PowerShell error text such as a stack trace or exception type' {
        $null = Connect-CMSite -SiteCode 'MCM' -SMSProvider 'cm01'
        $script:logged[0].Message | Should -Not -Match 'Exception|at <ScriptBlock>|CategoryInfo|FullyQualifiedErrorId'
    }

    It 'reports not connected afterwards' {
        $null = Connect-CMSite -SiteCode 'MCM' -SMSProvider 'cm01'
        Test-CMConnection | Should -BeFalse
        Get-CMConnectionInfo | Should -BeNullOrEmpty
    }

}

Describe 'STA relaunch guard of the start script' {
    BeforeAll {
        if (-not ('StaRelaunchArgv' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class StaRelaunchArgv {
    [DllImport("shell32.dll", SetLastError = true)]
    static extern IntPtr CommandLineToArgvW([MarshalAs(UnmanagedType.LPWStr)] string commandLine, out int argc);
    [DllImport("kernel32.dll")]
    static extern IntPtr LocalFree(IntPtr handle);
    public static string[] Split(string commandLine) {
        int argc;
        IntPtr list = CommandLineToArgvW(commandLine, out argc);
        if (list == IntPtr.Zero) { throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error()); }
        try {
            string[] result = new string[argc];
            for (int i = 0; i < argc; i++) { result[i] = Marshal.PtrToStringUni(Marshal.ReadIntPtr(list, i * IntPtr.Size)); }
            return result;
        }
        finally { LocalFree(list); }
    }
}
'@
        }
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot 'start-deploymenthelper.ps1'), [ref]$null, [ref]$null)
        $guard = $ast.Find({
                param($n)
                $n -is [System.Management.Automation.Language.IfStatementAst] -and $n.Clauses[0].Item1.Extent.Text -match 'GetApartmentState'
            }, $true)
        $script:GuardFound = [bool]$guard
        $statements = @($guard.Clauses[0].Item2.Statements | Where-Object { $_ -isnot [System.Management.Automation.Language.ExitStatementAst] })
        $script:GuardText = ($statements | ForEach-Object { $_.Extent.Text }) -join "`n"
        $script:GuardRun = $script:GuardText.Replace('Start-Process', 'Save-StaLaunch').Replace('Stop-Transcript', 'Invoke-StaTranscriptStop').Replace('$PSCommandPath', '$guardScriptPath').Replace('$PSBoundParameters', '$guardBound').Replace('$PSScriptRoot', '$guardRoot')

        # Runs the guard with a stand-in for Start-Process and Stop-Transcript and returns the argument line that the guard passes on.
        function Invoke-StaGuard {
            param([string]$ScriptPath, [System.Collections.IDictionary]$Bound = [ordered]@{})
            $guardScriptPath = $ScriptPath
            $guardBound = $Bound
            $guardRoot = $script:AppRoot
            function Save-StaLaunch { param($FilePath, $ArgumentList) $script:StaFile = $FilePath; $script:StaLine = $ArgumentList }
            function Invoke-StaTranscriptStop { }
            $script:StaFile = $null
            $script:StaLine = $null
            & ([scriptblock]::Create($script:GuardRun))
            return $script:StaLine
        }
    }

    It 'finds the guard in the start script' {
        $script:GuardFound | Should -BeTrue
    }

    It 'builds the new command line with Get-SuiteStaRelaunchArgument and loads SuiteCommon when it is missing' {
        $script:GuardText | Should -Match 'Get-SuiteStaRelaunchArgument -ScriptPath \$PSCommandPath -BoundParameter \$PSBoundParameters'
        $script:GuardText | Should -Match 'Import-Module \(Join-Path \$PSScriptRoot ''Lib\\SuiteCommon\\SuiteCommon\.psd1''\) -Global'
        $script:GuardText | Should -Not -Match "'-File'"
    }

    It 'passes one command line string to the new process' {
        $line = Invoke-StaGuard -ScriptPath 'C:\Program Files\Jane''s Tools\start-deploymenthelper.ps1'
        $line | Should -BeOfType [string]
        $script:StaFile | Should -Be (Get-Process -Id $PID).Path
    }

    It 'keeps a script path with a space and an apostrophe as one argument' {
        $scriptPath = 'C:\Program Files\Jane''s Tools\start-deploymenthelper.ps1'
        $line = Invoke-StaGuard -ScriptPath $scriptPath
        $argv = [StaRelaunchArgv]::Split('program.exe ' + $line)
        ($argv[1..4] -join '|') | Should -Be '-NoProfile|-ExecutionPolicy|Bypass|-STA'
        $argv[5] | Should -Be '-File'
        $argv[6] | Should -Be $scriptPath
        $argv.Count | Should -Be 7
    }

    It 'forwards the site code and the provider as separate arguments, also with a space and an apostrophe' {
        $scriptPath = 'C:\Program Files\Jane''s Tools\start-deploymenthelper.ps1'
        $bound = [ordered]@{ SiteCode = 'M C1'; SMSProvider = 'cm 01''s.contoso.com' }
        $line = Invoke-StaGuard -ScriptPath $scriptPath -Bound $bound
        $argv = [StaRelaunchArgv]::Split('program.exe ' + $line)
        $argv[6] | Should -Be $scriptPath
        $argv[7] | Should -Be '-SiteCode'
        $argv[8] | Should -Be 'M C1'
        $argv[9] | Should -Be '-SMSProvider'
        $argv[10] | Should -Be 'cm 01''s.contoso.com'
        $argv.Count | Should -Be 11
    }
}
