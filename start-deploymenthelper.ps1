<#
.SYNOPSIS
    Main window of Deployment Helper, a tool that creates Configuration Manager deployments with validation and an audit log.

.DESCRIPTION
    MahApps.Metro 2.4.10 WPF shell for deploying Apps, Packages, Task Sequences,
    and Software Update Groups to Configuration Manager device collections.

    Four deployment types appear as sidebar buttons. All types share a unified
    form pane in the right column. Session 2 fully wires the Apps type
    (5-check validation plus Invoke-ApplicationDeployment). Packages, Task
    Sequences, and Software Update Groups ship their wiring in later sessions.

    The Ring deployment entry expands one object through a ring plan
    (Rings\*.json) into one ordinary deployment per ring.

    Shared pre-execution validation for Apps: Test-ApplicationExists,
    Test-ContentDistributed, Test-CollectionValid, Test-CollectionSafe,
    Test-DuplicateDeployment. All implemented in
    Module/DeploymentHelperCommon.psm1 (preserved as-is).

.PARAMETER SiteCode
    Configuration Manager site code (three alphanumeric characters). Optional on the
    command line; when omitted, the value from DeploymentHelper.prefs.json
    is used, and Options > Connection lets the user set it at runtime.

.PARAMETER SMSProvider
    Fully qualified SMS Provider host name. Optional on the command line;
    when omitted, the value from DeploymentHelper.prefs.json is used.

.NOTES
    Requirements:
      - PowerShell 5.1
      - .NET Framework 4.7.2+
      - MahApps.Metro 2.4.10 DLLs in .\Lib\
      - ConfigurationManager admin console (for CM cmdlets)

    ScriptName : start-deploymenthelper.ps1
    Version    : 2026.12.19.0041
    Updated    : 2026-09-27
#>

param(
    # Empty defaults: the shipped app should not assume any particular
    # lab or production site. On first launch the user sets these via
    # Options > Connection; the values persist to
    # DeploymentHelper.prefs.json next to the script.
    [string]$SiteCode    = '',
    [string]$SMSProvider = ''
)

$ErrorActionPreference = 'Stop'

# =============================================================================
# Crash capture -- if anything throws at startup the user otherwise sees
# "powershell crashed" with no log. Transcript + catch-all => we get a file
# to read. Path is per-launch so transcripts never collide.
# =============================================================================
try {
    $__tx = $null
    try {
        $__txDir = Join-Path $PSScriptRoot 'Logs'
        if (-not (Test-Path -LiteralPath $__txDir)) { New-Item -ItemType Directory -Path $__txDir -Force | Out-Null }
        $__tx = Join-Path $__txDir ('DeploymentHelper-startup-{0}.txt' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
        Start-Transcript -LiteralPath $__tx -Force | Out-Null
    } catch { <# Starting the startup transcript is best-effort, and the tool runs without it. #> $null = $_ }
}
catch { <# The outer guard around the transcript setup is best-effort, and the tool runs without a transcript. #> $null = $_ }

# STA guard: WPF requires STA. Some hosts launch MTA.
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $psExe = (Get-Process -Id $PID).Path
    # This guard runs before the module imports, so SuiteCommon can be missing here.
    if (-not (Get-Command -Name Get-SuiteStaRelaunchArgument -ErrorAction SilentlyContinue)) {
        Import-Module (Join-Path $PSScriptRoot 'Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking
    }
    $fwd = Get-SuiteStaRelaunchArgument -ScriptPath $PSCommandPath -BoundParameter $PSBoundParameters -Prefix @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA')
    Start-Process -FilePath $psExe -ArgumentList $fwd | Out-Null
    try { Stop-Transcript | Out-Null } catch { <# Stopping the transcript before the restart in STA mode is cleanup, and the result does not change. #> $null = $_ }
    exit 0
}

# =============================================================================
# Assembly loading
# =============================================================================
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

$libDir = Join-Path $PSScriptRoot 'Lib'

Get-ChildItem -LiteralPath $libDir -File -ErrorAction SilentlyContinue |
    Unblock-File -ErrorAction SilentlyContinue

[System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'Microsoft.Xaml.Behaviors.dll')) | Out-Null
[System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'ControlzEx.dll')) | Out-Null
[System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'MahApps.Metro.dll')) | Out-Null

# =============================================================================
# Module import (DeploymentHelperCommon)
# =============================================================================
# Import the shared module. Do NOT SilentlyContinue: if this fails, the
# script would continue but every downstream call to Initialize-Logging /
# Connect-CMSite / Test-ApplicationExists etc. would throw
# CommandNotFoundException at runtime, which crashes the pipeline. Fail
# loudly here instead.
$__modulePath = Join-Path $PSScriptRoot 'Module\DeploymentHelperCommon.psd1'
if (-not (Test-Path -LiteralPath $__modulePath)) {
    throw "Shared module not found at: $__modulePath"
}
Import-Module -Name $__modulePath -Force -DisableNameChecking
if (-not (Get-Command Initialize-Logging -ErrorAction SilentlyContinue)) {
    throw "Shared module imported but Initialize-Logging is not exported. Check DeploymentHelperCommon.psd1."
}

# =============================================================================
# Preferences (DeploymentHelper.prefs.json)
#
# Prefs use $global: scope because they are mutated from inside closures
# (panel Commit scriptblocks that need .GetNewClosure() to capture local
# textbox refs). Per feedback_ps_wpf_handler_rules.md Rule 1 caveat,
# .GetNewClosure() strips access to $script: scope variables, so a
# $script:Prefs read from inside a committed closure resolves to null.
# Global scope survives the stripping and keeps shared mutable state
# reachable across the closure chain.
# =============================================================================
$global:PrefsPath = Join-Path $PSScriptRoot 'DeploymentHelper.prefs.json'

# The site is chosen in the suite launcher. With a site, the first start copies the old site data into
# sites\<SITE>\tools\deployment-helper (old files stay). With no site the tool keeps its old paths.
$script:Site = Resolve-SuiteToolSite -Tool 'deployment-helper' -ToolRoot $PSScriptRoot -LegacyPrefsPath $global:PrefsPath
$global:DhSite = $script:Site

function Get-DhPreferences {
    # Plain hashtable (NOT [ordered]) -- PS 5.1 doesn't expose OrderedDictionary
    # entries as properties, so `$prefs.SiteCode = 'X'` assignments fail.
    # The three path keys default to empty: empty means the site store (or the old place with no site).
    $defaults = @{
        SiteCode                = ''
        SMSProvider             = ''
        DeploymentAuditLogPath  = ''
        RingRunStatePath        = ''
        RolloutRunPath          = ''
        HandoffStaleValue       = 3
        HandoffStaleUnit        = 'days'
    }
    foreach ($__kv in (Get-RolloutSettingDefault).GetEnumerator()) { if (-not $defaults.ContainsKey($__kv.Key)) { $defaults[$__kv.Key] = $__kv.Value } }
    $site = if ($script:Site) { $script:Site } else { [pscustomobject]@{ Active = $false } }
    if ($site.Active) {
        # The site keys come from the site's prefs file, and a key that file lacks takes the default, so one site never shows
        # the values of another. The other keys come from the old file beside the script.
        $prefs = Read-SuiteToolPrefs -Path $global:PrefsPath -Defaults $defaults -Site $site -SiteKeys @('SiteCode', 'SMSProvider')
    }
    else {
        $prefs = @{}
        foreach ($__kv in $defaults.GetEnumerator()) { $prefs[$__kv.Key] = $__kv.Value }
        if (Test-Path -LiteralPath $global:PrefsPath) {
            try {
                $loaded = Get-Content -LiteralPath $global:PrefsPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
                foreach ($k in @($defaults.Keys)) {
                    $val = $loaded.$k
                    if ($null -ne $val -and -not [string]::IsNullOrWhiteSpace([string]$val)) {
                        $prefs[$k] = $val
                    }
                }
            } catch {
                # The saved defaults are optional. The built-in defaults stay in use.
                $null = $_
            }
        }
    }
    # A path that an older version saved as the default under the tool folder is stale: it counts as empty.
    foreach ($__pair in @(@('DeploymentAuditLogPath', 'AuditLog'), @('RingRunStatePath', 'RingRuns'), @('RolloutRunPath', 'Rollouts'))) {
        $prefs[$__pair[0]] = ConvertTo-DhPathPref -Value $prefs[$__pair[0]] -LegacyPath (Get-DhLegacyStorePath -Store $__pair[1] -ToolRoot $PSScriptRoot)
    }
    return $prefs
}

function Save-DhPreferences {
    param([hashtable]$Prefs)
    $site = if ($script:Site) { $script:Site } else { [pscustomobject]@{ Active = $false } }
    $ok = Save-SuiteToolPrefs -Path $global:PrefsPath -Settings $Prefs -Site $site -SiteKeys @('SiteCode', 'SMSProvider')
    if (-not $ok) { Write-Log 'The settings could not be saved.' -Level WARN }
}

$global:Prefs = Get-DhPreferences

# The suite launcher hands its site code and provider to each tool it starts. With a site, the site decides and
# these two variables are ignored here. With no site, a value saved in this tool wins and the variable fills an empty one.
if (-not $script:Site.Active) {
    if (-not $global:Prefs.SiteCode    -and $env:SUITE_CM_SITECODE) { $global:Prefs.SiteCode    = [string]$env:SUITE_CM_SITECODE }
    if (-not $global:Prefs.SMSProvider -and $env:SUITE_CM_PROVIDER) { $global:Prefs.SMSProvider = [string]$env:SUITE_CM_PROVIDER }
}

# Script params override prefs only when non-empty. Empty-by-default
# means the shipped app reads from DeploymentHelper.prefs.json (user-
# supplied on first run via Options > Connection) and any CLI override
# overrides that. Never auto-populates a site code or provider the
# user hasn't configured.
if (-not [string]::IsNullOrWhiteSpace($SiteCode) -and -not $script:Site.Active) { $global:Prefs['SiteCode'] = $SiteCode }
if (-not [string]::IsNullOrWhiteSpace($SMSProvider)) { $global:Prefs['SMSProvider'] = $SMSProvider }

# A -SiteCode on the command line cannot move the data to another site: the site is chosen in the launcher.
if ($script:Site.Active -and -not [string]::IsNullOrWhiteSpace($SiteCode) -and $SiteCode.Trim() -ne $script:Site.SiteCode) {
    $__siteCodeIgnored = $SiteCode
}

# Initialize tool log
$toolLogDir = Join-Path $PSScriptRoot 'Logs'
if (-not (Test-Path -LiteralPath $toolLogDir)) {
    New-Item -ItemType Directory -Path $toolLogDir -Force | Out-Null
}
$toolLogPath = Join-Path $toolLogDir ('DeploymentHelper-{0}.log' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
Initialize-Logging -LogPath $toolLogPath
if ($script:Site.Active) {
    Write-Log ('Site {0}; data in {1}' -f $script:Site.SiteFolder, $script:Site.ToolFolder)
    if ($__siteCodeIgnored) { Write-Log ('The parameter -SiteCode {0} is ignored. The site is chosen in the AppPackager Suite launcher.' -f $__siteCodeIgnored) -Level WARN }
}
elseif ($script:Site.Reason) { Write-Log ('No site data folder: {0}' -f $script:Site.Reason) }

# Deployment audit log (JSONL) -- drive off prefs so the Options window can change it
# An empty pref means the site store. The default is never written to the prefs.
$script:DeploymentAuditLog = Resolve-DhStorePath -Store AuditLog -ToolRoot $PSScriptRoot -Pref $global:Prefs['DeploymentAuditLogPath'] -Site $script:Site -Create

# =============================================================================
# First-run template seed. Writes four default deployment templates to
# the Templates\ folder if (and only if) the folder is absent or empty.
# Templates the user creates or edits are never overwritten.
# =============================================================================
$__templatesDir = Join-Path $PSScriptRoot 'Templates'
if (-not (Test-Path -LiteralPath $__templatesDir)) {
    New-Item -ItemType Directory -Path $__templatesDir -Force | Out-Null
}
if (-not (Get-ChildItem -LiteralPath $__templatesDir -Filter '*.json' -ErrorAction SilentlyContinue)) {
    $__seed = @(
        [ordered]@{
            Name                       = 'Workstation Pilot'
            DeployPurpose              = 'Available'
            UserNotification           = 'DisplaySoftwareCenterOnly'
            TimeBasedOn                = 'LocalTime'
            OverrideServiceWindow      = $false
            RebootOutsideServiceWindow = $false
            AllowMeteredConnection     = $false
            AllowBoundaryFallback      = $true
            AllowMicrosoftUpdate       = $false
            RequirePostRebootFullScan  = $true
            DefaultDeadlineOffsetHours = 0
        },
        [ordered]@{
            Name                       = 'Workstation Production'
            DeployPurpose              = 'Required'
            UserNotification           = 'DisplayAll'
            TimeBasedOn                = 'LocalTime'
            OverrideServiceWindow      = $false
            RebootOutsideServiceWindow = $false
            AllowMeteredConnection     = $true
            AllowBoundaryFallback      = $true
            AllowMicrosoftUpdate       = $false
            RequirePostRebootFullScan  = $true
            DefaultDeadlineOffsetHours = 72
        },
        [ordered]@{
            Name                       = 'Server Pilot'
            DeployPurpose              = 'Available'
            UserNotification           = 'DisplaySoftwareCenterOnly'
            TimeBasedOn                = 'LocalTime'
            OverrideServiceWindow      = $false
            RebootOutsideServiceWindow = $false
            AllowMeteredConnection     = $false
            AllowBoundaryFallback      = $true
            AllowMicrosoftUpdate       = $false
            RequirePostRebootFullScan  = $true
            DefaultDeadlineOffsetHours = 0
        },
        [ordered]@{
            Name                       = 'Server Production'
            DeployPurpose              = 'Required'
            UserNotification           = 'HideAll'
            TimeBasedOn                = 'LocalTime'
            OverrideServiceWindow      = $false
            RebootOutsideServiceWindow = $false
            AllowMeteredConnection     = $true
            AllowBoundaryFallback      = $true
            AllowMicrosoftUpdate       = $false
            RequirePostRebootFullScan  = $true
            DefaultDeadlineOffsetHours = 168
        }
    )
    foreach ($t in $__seed) {
        $__fname = ($t.Name -replace '\s+','') + '.json'
        $__fpath = Join-Path $__templatesDir $__fname
        try {
            Write-DhFileAtomic -Path $__fpath -Text ($t | ConvertTo-Json -Depth 4)
        } catch {
            # A template that cannot be written is skipped. The seed continues with the next one.
            $null = $_
        }
    }
}

# =============================================================================
# Ring plans: *.json in the rings store of the site (old place: Rings\ beside the script).
# First run writes two seed plans that name no collection. Run state for held rings
# lives in the folder set in Options > Logging (default: rings\runs in the site store;
# a UNC path lets a team share it).
# =============================================================================
$script:RingPlanDir = Resolve-DhStorePath -Store RingPlans -ToolRoot $PSScriptRoot -Site $script:Site -Create
try { [void](Initialize-RingPlanFolder -Path $script:RingPlanDir) }
catch { Write-Log ('Ring plan seed failed: {0}' -f $_.Exception.Message) -Level WARN }
$script:RingRunStatePath = Resolve-DhStorePath -Store RingRuns -ToolRoot $PSScriptRoot -Pref $global:Prefs['RingRunStatePath'] -Site $script:Site

# =============================================================================
# Deployment type state
# =============================================================================
$script:CurrentType = 'Apps'
$script:ConnectedToCM = $false

$script:ValidatedApp        = $null
$script:ValidatedCollection = $null
$script:AllChecksPassed     = $false

$script:ValidatedPackage      = $null
$script:ValidatedProgram      = $null
$script:ValidatedTaskSequence = $null
$script:ValidatedSUG          = $null

# Distribution point group cache + per-type selection state (global: for closure safety)
$global:DPGroupsCache    = $null   # string[] of distribution point group names; $null = not loaded
$global:SelectedDPGroups = @()     # names currently selected in the picker

$script:TypeMeta = @{
    'Apps' = @{
        Header      = 'Apps Deployment'
        Subheader   = 'Select an application and a device collection, then configure the deployment.'
        TargetLabel = 'Application:'
        Watermark   = 'For example, 7-Zip 26.00'
        Check1Text  = 'Application Exists in Configuration Manager'
    }
    'Packages' = @{
        Header      = 'Packages Deployment'
        Subheader   = 'Select a classic package, program, and device collection.'
        TargetLabel = 'Package:'
        Watermark   = 'Classic package name'
        Check1Text  = 'Package and Program Exist in Configuration Manager'
    }
    'TaskSequences' = @{
        Header      = 'Task Sequences Deployment'
        Subheader   = 'Select a task sequence and a device collection.'
        TargetLabel = 'Task Sequence:'
        Watermark   = 'Task sequence name'
        Check1Text  = 'Task Sequence Exists in Configuration Manager'
    }
    'SUG' = @{
        Header      = 'Software Update Groups Deployment'
        Subheader   = 'Select a software update group and a device collection.'
        TargetLabel = 'Software Update Group:'
        Watermark   = 'Software update group name'
        Check1Text  = 'Software Update Group Exists in Configuration Manager'
    }
}

# =============================================================================
# Log drawer and status helpers
# =============================================================================
function Add-LogLine {
    param([Parameter(Mandatory)][string]$Message)

    $ts = (Get-Date).ToString('HH:mm:ss')
    $line = '{0}  {1}' -f $ts, $Message

    if ([string]::IsNullOrWhiteSpace($txtLog.Text)) {
        $txtLog.Text = $line
    }
    else {
        $txtLog.AppendText([Environment]::NewLine + $line)
    }
    $txtLog.ScrollToEnd()
}

function Set-StatusText {
    param([Parameter(Mandatory)][string]$Text)
    $txtStatus.Text = $Text
}

# "Not found" and "the read failed" are different results. A lookup that ended in an error leaves its text in
# Get-DeploymentLookupFault; the status line then names the failure instead of saying the object does not exist.
function Get-LookupStatusText {
    param([Parameter(Mandatory)][string]$NotFound)
    $fault = Get-DeploymentLookupFault
    if ($fault) { Add-LogLine -Message $fault; return ('Lookup failed. {0}' -f $fault) }
    return $NotFound
}
# Shows the site code and the site server of the saved settings at the right end of the footer. The footer is read-only text.
function Update-FooterSite {
    try { Update-SuiteFooter -Window $window -SiteCode ([string]$global:Prefs['SiteCode']) -SiteServer ([string]$global:Prefs['SMSProvider']) }
    catch { Add-LogLine -Message 'The footer was not updated.' }
}

function Show-AuditWriteFailure {
    param(
        [Parameter(Mandatory)][hashtable]$AuditResult,
        [bool]$DeploymentCreated,
        [string]$DeploymentID
    )

    $message = if ($DeploymentCreated) {
        "Configuration Manager created deployment $DeploymentID, but the audit record could not be written to $script:DeploymentAuditLog. Record the deployment ID and restore audit logging before continuing. Error: $($AuditResult.Error)"
    } else {
        "The deployment attempt could not be written to the audit log at $script:DeploymentAuditLog. Error: $($AuditResult.Error)"
    }
    Add-LogLine -Message $message
    Set-StatusText -Text $(if ($DeploymentCreated) { 'Deployment created; audit write failed.' } else { 'Audit write failed.' })
    [void](Show-ThemedMessage -Owner $window -Title 'Audit Log Write Failed' -Message $message -Buttons OK -Icon Warn)
}

function Test-DeploymentAuditReady {
    $check = Test-DeploymentLogWritable -LogPath $script:DeploymentAuditLog
    if ($check.Success) { return $true }

    $message = ("Deployment was blocked because the audit log is not writable at {0}: {1}" -f $script:DeploymentAuditLog, $check.Error)
    Add-LogLine -Message $message
    Set-StatusText -Text 'Deployment blocked: audit log unavailable.'
    [void](Show-ThemedMessage -Owner $window -Title 'Deployment Blocked' -Message $message -Buttons OK -Icon Error)
    return $false
}

# =============================================================================
# Site work off the UI thread (Q-143)
# =============================================================================
# Every Configuration Manager call of the window runs in a background runspace behind the work dialog of SuiteCommon
# (Invoke-SuiteUiWork). The dialog has Cancel. A write is never stopped in the middle: the module functions read the
# Cancel flag between two steps and report what was and was not done. -ReadOnly work is dropped at once on Cancel.
$script:WorkRunspace = $null

function Invoke-DhWork {
    param(
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$Message,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [object[]]$ArgumentList = @(),
        [switch]$ReadOnly,
        $Owner = $window
    )
    if ([string]::IsNullOrWhiteSpace([string]$global:Prefs['SiteCode']) -or [string]::IsNullOrWhiteSpace([string]$global:Prefs['SMSProvider'])) {
        # Without the site settings the work would skip its connection and run on the session of an earlier site.
        $script:ConnectedToCM = $false
        return [PSCustomObject]@{ Result = $null; Error = 'The site code and the SMS Provider are not set. Open Options > Connection.'; ErrorRecord = $null; CancelRequested = $false; Abandoned = $false; ConnectFailed = $true; State = @{} }
    }
    if (-not $script:WorkRunspace -or $script:WorkRunspace.RunspaceStateInfo.State -ne 'Opened') {
        $startText = ''
        try { $script:WorkRunspace = New-SuiteBgRunspace -ModulePath $__modulePath -LogPath $toolLogPath }
        catch { $startText = Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The background session could not start. See the log file.' }
        if ($startText) {
            return [PSCustomObject]@{ Result = $null; Error = $startText; ErrorRecord = $null; CancelRequested = $false; Abandoned = $false; ConnectFailed = $false; State = @{} }
        }
    }
    $work = Invoke-SuiteUiWork -Owner $Owner -Runspace $script:WorkRunspace -Title $Title -Message $Message `
        -ScriptBlock $ScriptBlock -ArgumentList $ArgumentList -ReadOnly:$ReadOnly `
        -SiteCode ([string]$global:Prefs['SiteCode']) -SMSProvider ([string]$global:Prefs['SMSProvider']) `
        -OnItem { param($item) Add-LogLine -Message ([string]$item) }
    if ($work.ConnectFailed) { $script:ConnectedToCM = $false }
    return $work
}

function Get-DhWorkErrorText {
    # The text of a failed work for the window. A failed connection already says what to check.
    param([Parameter(Mandatory)]$Work, [string]$Fallback = 'The site call failed. See the log file.')
    if ($Work.ConnectFailed -or -not $Work.ErrorRecord) { return [string]$Work.Error }
    return (Get-UserErrorText -ErrorRecord $Work.ErrorRecord -LogDetail -Fallback $Fallback)
}

function Show-DhOutcome {
    # The one message box of the site work with a title that comes from the caller or from the work.
    param([Parameter(Mandatory)][string]$Title, [Parameter(Mandatory)][string]$Message, [string]$Icon = 'Info')
    [void](Show-ThemedMessage -Owner $window -Title $Title -Message $Message -Buttons OK -Icon $Icon)
}

function Show-DhReadFailure {
    # A read that failed or that the user cancelled. Returns $true when the caller must stop.
    param([Parameter(Mandatory)]$Work, [Parameter(Mandatory)][string]$Action)
    if ($Work.Abandoned) {
        $text = ('{0} cancelled. Nothing was changed.' -f $Action)
        Add-LogLine -Message $text
        Set-StatusText -Text $text
        return $true
    }
    if ($Work.Error) {
        $text = ('{0} failed: {1}' -f $Action, (Get-DhWorkErrorText -Work $Work))
        Add-LogLine -Message $text
        Set-StatusText -Text ('{0} failed. See the log.' -f $Action)
        Show-DhOutcome -Title ('{0} Failed' -f $Action) -Message $text -Icon Error
        return $true
    }
    return $false
}

function Show-DhNotice {
    # Log line, status text and dialog for a result that the user must see.
    param([Parameter(Mandatory)][string]$Title, [Parameter(Mandatory)][string]$Message, [Parameter(Mandatory)][string]$Status, [string]$Icon = 'Warn')
    Add-LogLine -Message ($Message -replace "(`r?`n)+", ' ')
    Set-StatusText -Text $Status
    Show-DhOutcome -Title $Title -Message $Message -Icon $Icon
}

function Complete-DhDeploymentWork {
    # Reports the result of one deployment: what was created, what was not, and what is not known.
    param(
        [Parameter(Mandatory)]$Work,
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type
    )
    $out = $Work.Result
    if ($Work.Error) {
        $why = Get-DhWorkErrorText -Work $Work
        if ($out -and $out.Outcome -eq 'Creating') {
            Show-DhNotice -Title 'Deployment Result Not Known' -Status 'Deployment result not known. Check the console.' -Message (
                "The create call did not finish: {0}`n`nIt is not known whether the deployment exists, and no audit record was written. Check the deployments of the collection in the console before you try again." -f $why)
        }
        elseif ($out -and $out.Outcome -eq 'Done') {
            Show-DhNotice -Title 'Deployment' -Status 'Deployment finished with an error.' -Message ("The deployment call returned, and a later step failed: {0}" -f $why)
        }
        else {
            Show-DhNotice -Title 'Deployment Failed' -Status 'Deployment failed. Nothing was created.' -Icon Error -Message ("Nothing was created: {0}" -f $why)
        }
        return
    }
    if (-not $out -or $out.Outcome -eq 'Cancelled') {
        Show-DhNotice -Title 'Deployment Cancelled' -Status 'Deployment cancelled. Nothing was created.' -Icon Info -Message 'The deployment was cancelled before the create call. Nothing was created and no audit record was written.'
        return
    }
    if ($out.Outcome -eq 'Duplicate') {
        Show-DhNotice -Title 'Deployment Blocked' -Status 'Deployment blocked by the final duplicate check.' -Message $out.Message
        return
    }
    if ($out.Outcome -eq 'AuditBlocked') {
        Show-DhNotice -Title 'Deployment Blocked' -Status 'Deployment blocked: audit log unavailable.' -Icon Error -Message ("Deployment was blocked because the audit log is not writable at {0}: {1}" -f $script:DeploymentAuditLog, $out.Message)
        return
    }

    $result = $out.Result
    $texts = switch ($Type) {
        'Application'  { @{ Ok = 'Deployment succeeded. AssignmentID={0}'; Bad = 'Deployment failed: {0}' } }
        'Package'      { @{ Ok = 'Package deployment succeeded. DeploymentID={0}'; Bad = 'Package deployment failed: {0}' } }
        'TaskSequence' { @{ Ok = 'Task sequence deployment succeeded. DeploymentID={0}'; Bad = 'Task sequence deployment failed: {0}' } }
        'SUG'          { @{ Ok = 'SUG deployment succeeded. AssignmentID={0}'; Bad = 'SUG deployment failed: {0}' } }
    }
    if ($result.Success) {
        Add-LogLine -Message ($texts.Ok -f $result.DeploymentID)
        Set-StatusText -Text 'Deployment succeeded.'
        $btnDeploy.Visibility = [System.Windows.Visibility]::Collapsed
        Reset-ValidationUi
    }
    else {
        Add-LogLine -Message ($texts.Bad -f $result.Error)
        Set-StatusText -Text 'Deployment failed.'
    }
    if (-not $out.Audit.Success) { Show-AuditWriteFailure -AuditResult $out.Audit -DeploymentCreated ([bool]$result.Success) -DeploymentID ([string]$result.DeploymentID) }
    if ($out.CancelLate) {
        $late = if ($result.Success) { ('Cancel was selected after the create call started. The deployment exists (ID {0}). Delete it in the console if you do not want it.' -f $result.DeploymentID) }
                else { 'Cancel was selected after the create call started. The create failed.' }
        Add-LogLine -Message $late
        [void](Show-ThemedMessage -Owner $window -Title 'Cancel Came After the Create' -Message $late -Buttons OK -Icon Warn)
    }
}

function Invoke-DhDeploymentWork {
    param(
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type,
        [Parameter(Mandatory)][hashtable]$Parameters
    )
    Set-StatusText -Text 'Deploying...'
    $work = Invoke-DhWork -Title 'Deploy' -Message 'Checking again for a matching deployment...' `
        -ArgumentList $Type, $Parameters, $script:DeploymentAuditLog -ScriptBlock {
            param($State, $Type, $Parameters, $AuditLogPath)
            [void](Invoke-DhGuardedDeployment -State $State -Type $Type -Parameters $Parameters -AuditLogPath $AuditLogPath)
        }
    Complete-DhDeploymentWork -Work $work -Type $Type
}

# =============================================================================
# Window state persistence (geometry logic: SuiteCommon)
# =============================================================================
function Get-WindowStatePath {
    Join-Path $PSScriptRoot 'DeploymentHelper.windowstate.json'
}

# =============================================================================
# Parse XAML and create window
# =============================================================================
$xamlPath = Join-Path $PSScriptRoot 'MainWindow.xaml'
[xml]$xaml = Get-Content -LiteralPath $xamlPath -Raw

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [System.Windows.Markup.XamlReader]::Load($reader)

# The dialogs take their button, list and grid styles from MainWindow.xaml, so each style exists once.
# The marker below sits in the Resources of each dialog XAML and is replaced by the shared styles.
$script:SharedStyleMarker = '<!--SHARED_STYLES-->'
function Get-SharedStyleXaml {
    $keys = 'ThemedButtonTemplate', 'ThemedButtonStyle', 'DialogAccentButton', 'DialogButton', 'InlineButtonStyle', 'GridRowStyle', 'GridCellStyle'
    $nodes = @($xaml.SelectNodes("//*[local-name()='ResourceDictionary']/*[local-name()='ControlTemplate' or local-name()='Style']") | Where-Object {
            $key = $_.GetAttribute('Key', 'http://schemas.microsoft.com/winfx/2006/xaml')
            ($key -in $keys) -or (-not $key -and $_.GetAttribute('TargetType') -in 'ComboBoxItem', 'ListBoxItem')
        })
    return (($nodes | ForEach-Object { $_.OuterXml }) -join [Environment]::NewLine)
}

# Installed version: the script header is the single source of truth for the
# About panel.
$script:AppVersion = '0.0.0'
foreach ($headerLine in (Get-Content -LiteralPath $PSCommandPath -TotalCount 80)) {
    if ($headerLine -match '^\s*Version\s*:\s*([0-9][0-9\.]*[0-9])\s*$') { $script:AppVersion = $Matches[1]; break }
}

# =============================================================================
# Title-bar drag fallback. PS51-WPF-033. SuiteCommon owns the hook.
# =============================================================================
Install-TitleBarDragFallback -Window $window

# =============================================================================
# Find named controls
# =============================================================================
$toggleTheme        = $window.FindName('toggleTheme')
$txtThemeLabel      = $window.FindName('txtThemeLabel')
$btnApps            = $window.FindName('btnApps')
$btnFailedDevices   = $window.FindName('btnFailedDevices')
$btnPackages        = $window.FindName('btnPackages')
$btnTaskSequences   = $window.FindName('btnTaskSequences')
$btnSUG             = $window.FindName('btnSUG')
$btnOptions         = $window.FindName('btnOptions')
$txtModuleHeader    = $window.FindName('txtModuleHeader')
$txtModuleSubheader = $window.FindName('txtModuleSubheader')
$lblTargetName      = $window.FindName('lblTargetName')
$txtTargetName      = $window.FindName('txtTargetName')
$btnBrowseTarget    = $window.FindName('btnBrowseTarget')
$txtCollection      = $window.FindName('txtCollection')
$btnBrowseCollection = $window.FindName('btnBrowseCollection')
$radAvailable       = $window.FindName('radAvailable')
$radRequired        = $window.FindName('radRequired')
$dtpAvailable       = $window.FindName('dtpAvailable')
$lblDeadline        = $window.FindName('lblDeadline')
$dtpDeadline        = $window.FindName('dtpDeadline')
$cboNotification    = $window.FindName('cboNotification')
$radLocalTime       = $window.FindName('radLocalTime')
$radUtc             = $window.FindName('radUtc')
$pnlRequiredOptions = $window.FindName('pnlRequiredOptions')
$chkOverrideSW      = $window.FindName('chkOverrideSW')
$chkRebootOutSW     = $window.FindName('chkRebootOutSW')
$chkMetered         = $window.FindName('chkMetered')
$lblProgram         = $window.FindName('lblProgram')
$cboProgram         = $window.FindName('cboProgram')
$lblNotification    = $window.FindName('lblNotification')
$pnlPackageOptions  = $window.FindName('pnlPackageOptions')
$chkPkgOverrideSW   = $window.FindName('chkPkgOverrideSW')
$chkPkgRebootOutSW  = $window.FindName('chkPkgRebootOutSW')
$chkPkgMetered      = $window.FindName('chkPkgMetered')
$cboPkgFastNetwork  = $window.FindName('cboPkgFastNetwork')
$cboPkgSlowNetwork  = $window.FindName('cboPkgSlowNetwork')
$cboPkgRerun        = $window.FindName('cboPkgRerun')
$pkgNetworkRows     = @('lblPkgFastNetwork', 'cboPkgFastNetwork', 'lblPkgSlowNetwork', 'cboPkgSlowNetwork', 'lblPkgRerun', 'cboPkgRerun') | ForEach-Object { $window.FindName($_) }
$pnlTaskSequenceOptions = $window.FindName('pnlTaskSequenceOptions')
$chkTsOverrideSW    = $window.FindName('chkTsOverrideSW')
$chkTsRebootOutSW   = $window.FindName('chkTsRebootOutSW')
$chkTsMetered       = $window.FindName('chkTsMetered')
$chkShowProgress    = $window.FindName('chkShowProgress')
$pnlSUGOptions      = $window.FindName('pnlSUGOptions')
$chkSugOverrideSW   = $window.FindName('chkSugOverrideSW')
$chkSugAllowRestart = $window.FindName('chkSugAllowRestart')
$chkSugMetered      = $window.FindName('chkSugMetered')
$chkMSFallback      = $window.FindName('chkMSFallback')
$chkBoundaryFallback = $window.FindName('chkBoundaryFallback')
$chkFullScan        = $window.FindName('chkFullScan')
$lblDistribute      = $window.FindName('lblDistribute')
$pnlDistribute      = $window.FindName('pnlDistribute')
$btnDPPicker        = $window.FindName('btnDPPicker')
$btnDistributeContent = $window.FindName('btnDistributeContent')
$lblCheck1          = $window.FindName('lblCheck1')
$glyphCheck1        = $window.FindName('glyphCheck1')
$glyphCheck2        = $window.FindName('glyphCheck2')
$glyphCheck3        = $window.FindName('glyphCheck3')
$glyphCheck4        = $window.FindName('glyphCheck4')
$glyphCheck5        = $window.FindName('glyphCheck5')
$btnValidate        = $window.FindName('btnValidate')
$btnDeploy          = $window.FindName('btnDeploy')
$txtLog             = $window.FindName('txtLog')
$lblLogOutput       = $window.FindName('lblLogOutput')
$txtStatus          = $window.FindName('txtStatus')
$cboApplyTemplate   = $window.FindName('cboApplyTemplate')
$pnlApplyTemplate   = $window.FindName('pnlApplyTemplate')
$formPane           = $window.FindName('formPane')
$btnRings           = $window.FindName('btnRings')
$btnRollout         = $window.FindName('btnRollout')
$ringPane           = $window.FindName('ringPane')
$cboRingType        = $window.FindName('cboRingType')
$txtRingObject      = $window.FindName('txtRingObject')
$btnRingBrowseObject = $window.FindName('btnRingBrowseObject')
$lblRingProgram     = $window.FindName('lblRingProgram')
$cboRingProgram     = $window.FindName('cboRingProgram')
$cboRingPlan        = $window.FindName('cboRingPlan')
$btnRingReloadPlans = $window.FindName('btnRingReloadPlans')
$btnRingOpenFolder  = $window.FindName('btnRingOpenFolder')
$dtpRingStart       = $window.FindName('dtpRingStart')
$btnRingExpand      = $window.FindName('btnRingExpand')
$chkRingHold        = $window.FindName('chkRingHold')
$txtRingPlanInfo    = $window.FindName('txtRingPlanInfo')
$pnlRingHandoff     = $window.FindName('pnlRingHandoff')
$txtRingHandoff     = $window.FindName('txtRingHandoff')
$btnRingImportHandoff = $window.FindName('btnRingImportHandoff')
$btnRingPlanUpdates = $window.FindName('btnRingPlanUpdates')
$dgRingPreview      = $window.FindName('dgRingPreview')
$btnRingPickCollection = $window.FindName('btnRingPickCollection')
$btnRingValidate    = $window.FindName('btnRingValidate')
$btnRingCreate      = $window.FindName('btnRingCreate')
$lblRingRuns        = $window.FindName('lblRingRuns')
$btnRingRefreshRuns = $window.FindName('btnRingRefreshRuns')
$chkRingShowClosed  = $window.FindName('chkRingShowClosed')
$dgRingRuns         = $window.FindName('dgRingRuns')

# Seed datetime pickers so SelectedDate is non-null at first render
$dtpAvailable.SelectedDateTime = Get-Date
$dtpDeadline.SelectedDateTime  = (Get-Date).AddHours(24)
$__now = Get-Date
$dtpRingStart.SelectedDateTime = $__now.Date.AddHours($__now.Hour).AddMinutes(($__now.Minute - ($__now.Minute % 5)) + 5)

# =============================================================================
# Theme setup and toggle
# =============================================================================
[void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Dark.Steel')

$script:WorkflowButtons = @($btnApps, $btnPackages, $btnTaskSequences, $btnSUG, $btnRings, $btnRollout)
$script:OptionsButtons  = @($btnOptions)

# Initialize-SuiteTheme must run before the first Set-ButtonTheme call
# (SourceInitialized handler below, and the toggle's Add_Toggled) --
# Set-ButtonTheme throws if the module's theme context is still empty.
Initialize-SuiteTheme -Window $window `
    -IsDarkGetter { $toggleTheme.IsOn -eq $true } `
    -WorkflowButtons $script:WorkflowButtons `
    -OptionsButtons $script:OptionsButtons `
    -LogLabel $lblLogOutput

$toggleTheme.Add_Toggled({
    if ($toggleTheme.IsOn) {
        [ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Dark.Steel')
        $txtThemeLabel.Text = 'Dark Theme'
        Set-ButtonTheme -IsDark $true
        Update-TitleBarBrushes -IsDark $true
    }
    else {
        [ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Light.Blue')
        $txtThemeLabel.Text = 'Light Theme'
        Set-ButtonTheme -IsDark $false
        Update-TitleBarBrushes -IsDark $false
    }
})

# =============================================================================
# Validation pane helpers
# =============================================================================
$script:GlyphPending = [char]0x22EF  # horizontal ellipsis
$script:GlyphPass    = [char]0x2713  # check mark
$script:GlyphFail    = [char]0x2717  # ballot x

function Set-CheckGlyph {
    # Per feedback_no_red_green_in_brand.md, state is carried by the glyph
    # shape only. Pending = horizontal ellipsis, Pass = checkmark, Fail =
    # ballot-x. Foreground is NEVER set here -- it stays at ThemeForeground
    # via inheritance so both themes render at AAA contrast.
    param(
        [Parameter(Mandatory)][ValidateRange(1,5)][int]$Index,
        [Parameter(Mandatory)][ValidateSet('Pending','Pass','Fail')][string]$State
    )
    $glyph = switch ($State) {
        'Pending' { $script:GlyphPending }
        'Pass'    { $script:GlyphPass }
        'Fail'    { $script:GlyphFail }
    }
    $glyphControl = switch ($Index) {
        1 { $glyphCheck1 }
        2 { $glyphCheck2 }
        3 { $glyphCheck3 }
        4 { $glyphCheck4 }
        5 { $glyphCheck5 }
    }
    $glyphControl.Text = [string]$glyph
}

function Reset-ValidationUi {
    for ($i = 1; $i -le 5; $i++) { Set-CheckGlyph -Index $i -State 'Pending' }
    $script:ValidatedApp          = $null
    $script:ValidatedCollection   = $null
    $script:ValidatedPackage      = $null
    $script:ValidatedProgram      = $null
    $script:ValidatedTaskSequence = $null
    $script:ValidatedSUG          = $null
    $script:AllChecksPassed       = $false
    $btnDeploy.Visibility = [System.Windows.Visibility]::Collapsed
}

# =============================================================================
# Notification/Availability dropdown item sets
# =============================================================================
$script:AppsNotificationItems = @(
    @{ Content = 'Display All';                      Tag = 'DisplayAll' },
    @{ Content = 'Display in Software Center Only';  Tag = 'DisplaySoftwareCenterOnly' },
    @{ Content = 'Hide All';                         Tag = 'HideAll' }
)
$script:TaskSequenceAvailabilityItems = @(
    @{ Content = 'Clients';                  Tag = 'Clients' },
    @{ Content = 'Clients, Media, and PXE';  Tag = 'ClientsMediaAndPxe' },
    @{ Content = 'Media and PXE';            Tag = 'MediaAndPxe' },
    @{ Content = 'Media and PXE (Hidden)';   Tag = 'MediaAndPxeHidden' }
)

function Set-NotificationItems {
    param([array]$Items, [string]$LabelText)
    $cboNotification.Items.Clear()
    foreach ($i in $Items) {
        $item = New-Object System.Windows.Controls.ComboBoxItem
        $item.Content = $i.Content
        $item.Tag     = $i.Tag
        [void]$cboNotification.Items.Add($item)
    }
    if ($cboNotification.Items.Count -gt 0) { $cboNotification.SelectedIndex = 0 }
    $lblNotification.Text = $LabelText
}

# =============================================================================
# CM site connect helper
# =============================================================================
function Connect-IfNeeded {
    # Connects the background session of the window. Each later work connects again by itself when the connection is gone.
    param($Owner = $window)
    if ($script:ConnectedToCM) { return $true }

    $sc   = [string]$global:Prefs['SiteCode']
    $smsp = [string]$global:Prefs['SMSProvider']
    if ([string]::IsNullOrWhiteSpace($sc) -or [string]::IsNullOrWhiteSpace($smsp)) {
        Add-LogLine -Message 'Site code and SMS Provider not set. Open Options > Connection.'
        Set-StatusText -Text 'Connection not configured.'
        return $false
    }

    Add-LogLine -Message ('Connecting to ConfigMgr site {0} on {1}...' -f $sc, $smsp)
    Set-StatusText -Text 'Connecting...'
    $work = Invoke-DhWork -Owner $Owner -ReadOnly -Title 'Connect' -Message ('Connecting to site {0}...' -f $sc) -ScriptBlock {
        param($State)
        $State['Result'] = $true
    }
    Update-FooterSite
    # Cancel can come after the worker set its result and before the dialog closed: the cancel wins.
    if ($work.Abandoned) {
        $script:ConnectedToCM = $false
        Add-LogLine -Message 'Connect cancelled.'
        Set-StatusText -Text 'Connect cancelled.'
        return $false
    }
    if ($work.Result -eq $true) {
        $script:ConnectedToCM = $true
        Add-LogLine -Message 'Connected.'
        Set-StatusText -Text ('Connected to {0}.' -f $sc)
        return $true
    }
    $script:ConnectedToCM = $false
    Add-LogLine -Message 'Failed to connect. Check site code, provider, and ConfigurationManager module.'
    Set-StatusText -Text 'Connection failed.'
    return $false
}

# =============================================================================
# Themed message dialog (replaces System.Windows.MessageBox::Show calls so
# every confirmation/error stays within the MahApps theme): SuiteCommon
# =============================================================================

# =============================================================================
# Deployment schedule sanity checks
# Returns @{ Ok = $bool; Level = 'Error'|'Warn'|'Info'; Reason = <string> }.
# - Deadline <= Available for a Required deploy is nonsensical. Block.
# - Deadline in the past for a Required deploy will fire immediately. Block.
# - Available more than 5 minutes in the past is almost always a backdate
#   mistake. Warn + confirm, not block (could be intentional).
# - Available more than 5 years in the future is almost certainly typo. Warn.
# =============================================================================
function Test-DeploymentNotification {
    # Guards the "Available + HideAll" combo. Both halves are individually
    # valid, together they produce a deployment that neither surfaces to
    # the user in Software Center NOR auto-installs -- a silent no-op.
    # ConfigMgr accepts it; we don't.
    param(
        [Parameter(Mandatory)][ValidateSet('Available','Required')][string]$Purpose,
        [Parameter(Mandatory)][ValidateSet('DisplayAll','DisplaySoftwareCenterOnly','HideAll')][string]$Notification
    )
    if ($Purpose -eq 'Available' -and $Notification -eq 'HideAll') {
        return @{
            Ok     = $false
            Level  = 'Error'
            Reason = 'Notification = Hide All is incompatible with Purpose = Available: the deployment would be invisible to users AND never auto-install. Change one.'
        }
    }
    return @{ Ok = $true; Level = 'Info'; Reason = '' }
}

function Test-DeploymentSchedule {
    param(
        [Parameter(Mandatory)][datetime]$Available,
        # Nullable: Available deployments legitimately pass $null here
        # (dtpDeadline.SelectedDateTime is $null when the user hasn't
        # opened the deadline picker). A bare [datetime] parameter binds
        # $null to System.DateTime and throws
        # "Cannot convert null to type 'System.DateTime'" before the
        # function body runs -- the null-check on the next line never
        # gets a chance to fire.
        [Nullable[datetime]]$Deadline,
        [Parameter(Mandatory)][ValidateSet('Available','Required')][string]$Purpose,
        # With time basis UTC the pickers hold UTC wall-clock values; the
        # caller passes UtcNow so a passed UTC deadline is still caught.
        [datetime]$Now = (Get-Date)
    )

    $now = $Now

    if ($Purpose -eq 'Required') {
        if ($null -eq $Deadline) {
            return @{ Ok = $false; Level = 'Error'; Reason = 'Deadline is required when Purpose is Required.' }
        }
        if ($Deadline -le $Available) {
            return @{ Ok = $false; Level = 'Error';
                Reason = ("Deadline ({0}) must be after Available ({1}). A Required deployment with a deadline on or before its available time would fire immediately." -f
                    $Deadline.ToString('yyyy-MM-dd HH:mm'), $Available.ToString('yyyy-MM-dd HH:mm')) }
        }
        if ($Deadline -le $now) {
            return @{ Ok = $false; Level = 'Error';
                Reason = ("Deadline ({0}) is in the past. A Required deployment with a past deadline would fire immediately on every targeted client." -f
                    $Deadline.ToString('yyyy-MM-dd HH:mm')) }
        }
    }

    if ($Available -lt $now.AddMinutes(-5)) {
        return @{ Ok = $true; Level = 'Warn';
            Reason = ("Available time ({0}) is in the past. Clients will see the deployment immediately. Continue anyway?" -f
                $Available.ToString('yyyy-MM-dd HH:mm')) }
    }

    if ($Available -gt $now.AddYears(5)) {
        return @{ Ok = $true; Level = 'Warn';
            Reason = ("Available time ({0}) is more than five years away. Is this correct?" -f
                $Available.ToString('yyyy-MM-dd HH:mm')) }
    }

    return @{ Ok = $true; Level = 'Info'; Reason = '' }
}

# =============================================================================
# Background runspace for browse loads
# =============================================================================
$script:BgRunspace       = $null
$script:BgPowerShell     = $null
$script:BgInvokeHandle   = $null
$script:BgTimer          = $null
$script:BgGraveyard      = @()
$script:BrowseLoadState  = $null
$script:BrowseLoadDialog = $null
$script:BrowseLoadResult = $null
$script:BrowseCache      = @{}

function Initialize-BgRunspace {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Lazy-init of the background runspace; idempotent.')]
    param()
    if ($script:BgRunspace -and $script:BgRunspace.RunspaceStateInfo.State -eq 'Opened') { return }
    $script:BgRunspace = New-SuiteBgRunspace -ModulePath $__modulePath -LogPath $toolLogPath
}

function Stop-BgWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Tears down ephemeral runspace plumbing only.')]
    param()
    $script:BgGraveyard = @(Stop-SuiteBgWork -PowerShell $script:BgPowerShell -Timer $script:BgTimer -Graveyard $script:BgGraveyard)
    $script:BgTimer        = $null
    $script:BgPowerShell   = $null
    $script:BgInvokeHandle = $null
}

# =============================================================================
# Browse loading dialog: runs one bulk read off the dispatcher and returns
# @{ Items; Folders } or $null (cancel / error).
# =============================================================================
function Show-BrowseLoadingDialog {
    param(
        [Parameter(Mandatory)]$Owner,
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][ValidateSet('Apps', 'Packages', 'TaskSequences', 'SUG', 'Collections', 'RolloutApps')][string]$Type
    )

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Loading"
    Width="420" Height="170"
    ResizeMode="NoResize"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    ShowIconOnTitleBar="False"
    ShowCloseButton="False"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0" Orientation="Horizontal" VerticalAlignment="Center">
            <Controls:ProgressRing IsActive="True" Width="36" Height="36" Margin="0,0,16,0"
                                   Foreground="{DynamicResource MahApps.Brushes.Accent}"/>
            <TextBlock x:Name="txtStep" VerticalAlignment="Center" FontSize="13" Text="Connecting..."/>
        </StackPanel>
        <Button x:Name="btnCancel" Grid.Row="1" Content="Cancel" HorizontalAlignment="Right" Margin="0" IsCancel="True"
                Style="{StaticResource DialogButton}"
                ToolTip="Stop the load and close the dialog."/>
    </Grid>
</Controls:MetroWindow>
'@

    [xml]$xml = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader = New-Object System.Xml.XmlNodeReader $xml
    $dlg    = [System.Windows.Markup.XamlReader]::Load($reader)
    Install-TitleBarDragFallback -Window $dlg
    $dlg.Owner = $Owner
    Set-DialogTheme -Dialog $dlg

    $btnCancel = $dlg.FindName('btnCancel')

    # New-SuiteBgRunspace throws when the module bootstrap fails; an
    # uncaught throw here takes down the dispatcher.
    try {
        Initialize-BgRunspace
    }
    catch {
        $loadText = Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The background load could not start. See the log file.'
        Add-LogLine -Message ('Browse load failed: {0}' -f $loadText)
        [void](Show-ThemedMessage -Owner $Owner -Title 'Browse' -Message ('Browse load failed: {0}' -f $loadText) -Buttons OK -Icon Error)
        return $null
    }
    Stop-BgWork

    $script:BrowseLoadDialog = $dlg
    $script:BrowseLoadResult = $null
    $script:BrowseLoadState  = [hashtable]::Synchronized(@{
        Step     = 'Connecting...'
        Done     = $false
        Result   = $null
        ErrorMsg = $null
    })

    $siteCode    = [string]$global:Prefs['SiteCode']
    $smsProvider = [string]$global:Prefs['SMSProvider']

    $script:BgPowerShell = [powershell]::Create()
    $script:BgPowerShell.Runspace = $script:BgRunspace
    [void]$script:BgPowerShell.AddScript({
        param($SiteCode, $SMSProvider, $Type, $State)
        try {
            # The CM site drive and current location are per runspace; the
            # UI-thread connection does not reach this runspace.
            if (-not (Test-CMConnection)) {
                $State.Step = "Connecting to $SiteCode..."
                if (-not (Connect-CMSite -SiteCode $SiteCode -SMSProvider $SMSProvider)) {
                    $State.ErrorMsg = "Failed to connect to site $SiteCode (provider $SMSProvider)."
                    return
                }
            }

            $label = switch ($Type) {
                'Apps'          { 'applications' }
                'RolloutApps'   { 'applications' }
                'Packages'      { 'packages' }
                'TaskSequences' { 'task sequences' }
                'SUG'           { 'software update groups' }
                'Collections'   { 'device collections' }
            }
            $State.Step = "Loading $label..."
            $items   = Get-CMBrowseList -Type $Type
            $folders = @()

            if ($Type -eq 'Collections') {
                $State.Step = 'Loading collection folders...'
                $folderMap = @{}
                try {
                    $info      = Get-CMCollectionFolderInfo -SMSProvider $SMSProvider -SiteCode $SiteCode
                    $folders   = @($info.Folders)
                    $folderMap = $info.FolderMap
                } catch {
                    # A blocked CIM read degrades the picker to a flat root list.
                    Write-Log ("Collection folder read failed; showing a flat list: {0}" -f $_.Exception.Message) -Level WARN
                    $folders   = @()
                    $folderMap = @{}
                }
                $items = @(Add-CollectionFolderId -Collections $items -FolderMap $folderMap)
            }

            $State.Result = [PSCustomObject]@{ Items = $items; Folders = $folders }
        }
        catch {
            $State.ErrorMsg = Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The site read failed. See the log file.'
        }
        finally {
            $State.Done = $true
        }
    }).AddArgument($siteCode).AddArgument($smsProvider).AddArgument($Type).AddArgument($script:BrowseLoadState)

    $script:BgInvokeHandle = $script:BgPowerShell.BeginInvoke()

    # $script: state only in the tick handler: the timer outlives the
    # dialog's Loaded scope and the handler must not depend on lexical refs.
    $script:BgTimer = New-Object System.Windows.Threading.DispatcherTimer
    $script:BgTimer.Interval = [TimeSpan]::FromMilliseconds(150)
    $script:BgTimer.Add_Tick({
        $state = $script:BrowseLoadState
        if (-not $state) { return }
        $step = [string]$state.Step
        $lbl  = $script:BrowseLoadDialog.FindName('txtStep')
        if ($lbl -and $lbl.Text -ne $step) { $lbl.Text = $step }
        if (-not $state.Done) { return }

        $script:BgTimer.Stop()
        try { [void]$script:BgPowerShell.EndInvoke($script:BgInvokeHandle) } catch { $null = $_ }
        try { $script:BgPowerShell.Dispose() } catch { $null = $_ }
        $script:BgPowerShell   = $null
        $script:BgInvokeHandle = $null

        if ($state.ErrorMsg) {
            $script:BrowseLoadResult = $null
            Add-LogLine -Message ('Browse load failed: {0}' -f $state.ErrorMsg)
            [void](Show-ThemedMessage -Owner $script:BrowseLoadDialog -Title 'Browse' -Message ('Load error: {0}' -f $state.ErrorMsg) -Buttons OK -Icon Error)
        }
        else {
            $script:BrowseLoadResult = $state.Result
        }
        $script:BrowseLoadDialog.Close()
    })

    $btnCancel.Add_Click({
        $script:BrowseLoadResult = $null
        Stop-BgWork
        $dlg.Close()
    })

    # Alt+F4 bypasses the Cancel button; the pipeline must not outlive the dialog.
    $dlg.Add_Closing({ Stop-BgWork })

    $dlg.Add_Loaded({ $script:BgTimer.Start() })
    [void]$dlg.ShowDialog()

    $script:BrowseLoadDialog = $null
    $result = $script:BrowseLoadResult
    $script:BrowseLoadResult = $null
    return $result
}

function Get-BrowseList {
    <#
    .SYNOPSIS
        Returns the cached rows for one object type, loading them once per
        session. -Force reloads. $null when the load was cancelled or failed.
    #>
    param(
        [Parameter(Mandatory)]$Owner,
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$Type,
        [switch]$Force
    )
    if (-not $Force -and $script:BrowseCache.ContainsKey($Type)) { return $script:BrowseCache[$Type] }
    $loaded = Show-BrowseLoadingDialog -Owner $Owner -Title $Title -Type $Type
    if ($null -eq $loaded) { return $null }
    $script:BrowseCache[$Type] = $loaded
    return $loaded
}

# =============================================================================
# Themed browse dialog (Application / Package / Task Sequence / SUG)
# =============================================================================
$script:BrowseHeaders = @{
    LocalizedDisplayName   = 'Name'
    SoftwareVersion        = 'Version'
    CI_ID                  = 'CI ID'
    DateLastModified       = 'Modified'
    PackageID              = 'Package ID'
    NumberOfUpdates        = 'Updates'
    NumberOfExpiredUpdates = 'Expired'
    DateCreated            = 'Created'
}

function Show-BrowseDialog {
    param(
        [Parameter(Mandatory)]$Owner,
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$Watermark,
        [Parameter(Mandatory)][ValidateSet('Apps', 'Packages', 'TaskSequences', 'SUG')][string]$Type,
        [Parameter(Mandatory)][string]$NameProperty
    )

    $loaded = Get-BrowseList -Owner $Owner -Title $Title -Type $Type
    if ($null -eq $loaded) { return $null }

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Browse"
    Width="760" Height="520"
    MinWidth="540" MinHeight="360"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    ShowIconOnTitleBar="False"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>

        <TextBox x:Name="txtFilter" Grid.Row="0" Grid.Column="0" FontSize="12" Height="32" VerticalContentAlignment="Center" Margin="0,0,8,8" ToolTip="Enter text to narrow the list."/>
        <Button  x:Name="btnRefresh" Grid.Row="0" Grid.Column="1" Content="Refresh" Margin="0,0,0,8"
                 Style="{StaticResource DialogButton}" ToolTip="Reload the list from the site."/>

        <DataGrid x:Name="dgResults" Grid.Row="1" Grid.ColumnSpan="2"
                  AutoGenerateColumns="False"
                  CanUserAddRows="False"
                  CanUserDeleteRows="False"
                  IsReadOnly="True"
                  SelectionMode="Single"
                  SelectionUnit="FullRow"
                  GridLinesVisibility="Horizontal"
                  HeadersVisibility="Column"
                  RowHeaderWidth="0"
                  BorderThickness="1"
                  BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                  RowStyle="{StaticResource GridRowStyle}" CellStyle="{StaticResource GridCellStyle}"
                  ColumnHeaderHeight="28"
                  EnableRowVirtualization="True"
                  VirtualizingPanel.VirtualizationMode="Recycling"
                  ToolTip="The items of the site that match the filter text."/>

        <TextBlock x:Name="txtStatus" Grid.Row="2" Grid.ColumnSpan="2" FontSize="11" Margin="0,8,0,0"
                   Foreground="{DynamicResource MahApps.Brushes.Gray1}" Text=""/>

        <StackPanel Grid.Row="3" Grid.ColumnSpan="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="btnOK"     Content="OK" IsDefault="True"
                    Style="{StaticResource DialogAccentButton}"
                    ToolTip="Use the selected row and close the dialog."/>
            <Button x:Name="btnCancel" Content="Cancel" Margin="0" IsCancel="True"
                    Style="{StaticResource DialogButton}"
                    ToolTip="Close the dialog without a selection."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@

    [xml]$xml = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader = New-Object System.Xml.XmlNodeReader $xml
    $dlg    = [System.Windows.Markup.XamlReader]::Load($reader)
    Install-TitleBarDragFallback -Window $dlg

    $dlg.Owner = $Owner
    Set-DialogTheme -Dialog $dlg

    $dlg.Title  = $Title
    $txtFilter  = $dlg.FindName('txtFilter')
    $btnRefresh = $dlg.FindName('btnRefresh')
    $dgResults  = $dlg.FindName('dgResults')
    $txtStatus  = $dlg.FindName('txtStatus')
    $btnOK      = $dlg.FindName('btnOK')
    $btnCancel  = $dlg.FindName('btnCancel')
    [MahApps.Metro.Controls.TextBoxHelper]::SetWatermark($txtFilter, $Watermark)

    # Shared mutable rows live in a hashtable so the handlers below can
    # replace the list after a Refresh without a $script: variable.
    $state = @{ All = @($loaded.Items) }

    # No .GetNewClosure() on any handler in this modal dialog: ShowDialog()
    # blocks this function while the handlers fire, so lexical parent scope
    # reaches $dlg / $dgResults / $state / $NameProperty. GetNewClosure would
    # strip script-function lookup (Show-ThemedMessage, Select-BrowseMatch)
    # and $script: writes.
    $applyFilter = {
        $rows = Select-BrowseMatch -Items $state.All -Needle ([string]$txtFilter.Text)
        $dgResults.ItemsSource = $rows
        $total = @($state.All).Count
        if (@($rows).Count -eq $total) { $txtStatus.Text = ('{0} item(s). Type to filter, or pick a row.' -f $total) }
        else                            { $txtStatus.Text = ('{0} of {1} item(s) match.' -f @($rows).Count, $total) }
    }

    $buildColumns = {
        $dgResults.Columns.Clear()
        if (@($state.All).Count -eq 0) { return }
        $props = @($state.All)[0].PSObject.Properties.Name
        foreach ($p in $props) {
            $col = New-Object System.Windows.Controls.DataGridTextColumn
            $col.Header  = if ($script:BrowseHeaders.ContainsKey($p)) { $script:BrowseHeaders[$p] } else { $p }
            $col.Binding = New-Object System.Windows.Data.Binding($p)
            if ($p -eq $props[0]) { $col.Width = [System.Windows.Controls.DataGridLength]::new(1, [System.Windows.Controls.DataGridLengthUnitType]::Star) }
            else                  { $col.Width = [System.Windows.Controls.DataGridLength]::Auto }
            $dgResults.Columns.Add($col) | Out-Null
        }
    }

    & $buildColumns
    & $applyFilter

    $txtFilter.Add_TextChanged({ & $applyFilter })

    $btnRefresh.Add_Click({
        $fresh = Get-BrowseList -Owner $dlg -Title $Title -Type $Type -Force
        if ($null -eq $fresh) { return }
        $state.All = @($fresh.Items)
        & $buildColumns
        & $applyFilter
    })

    $dgResults.Add_MouseDoubleClick({
        if ($dgResults.SelectedItem) { $btnOK.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
    })

    $script:DialogResult = $null
    $btnOK.Add_Click({
        if ($dgResults.SelectedItem) {
            $item = $dgResults.SelectedItem
            $script:DialogResult = [string]$item.$NameProperty
            $dlg.Close()
        }
        else {
            [void](Show-ThemedMessage -Owner $dlg -Title 'Browse' -Message 'Select a row, then select OK.' -Buttons OK -Icon Info)
        }
    })

    $btnCancel.Add_Click({ $script:DialogResult = $null; $dlg.Close() })

    $dlg.Add_Loaded({ $txtFilter.Focus() })
    [void]$dlg.ShowDialog()
    return $script:DialogResult
}

# =============================================================================
# Device collection browse: cached bulk load, then the shared folder-tree
# picker. The shared picker has no Refresh button, so -Force (Shift held on
# the Browse button) reloads. Show-CollectionBrowseItem returns the picked
# row (Name, CollectionID, ...); Show-CollectionBrowse returns its name.
# =============================================================================
function Show-CollectionBrowseItem {
    param(
        [Parameter(Mandatory)]$Owner,
        [switch]$Force
    )

    $loaded = Get-BrowseList -Owner $Owner -Title 'Browse Device Collections' -Type 'Collections' -Force:$Force
    if ($null -eq $loaded) { return $null }
    if (@($loaded.Items).Count -eq 0) {
        [void](Show-ThemedMessage -Owner $Owner -Title 'Browse' -Message 'No device collections were returned by the site.' -Buttons OK -Icon Info)
        return $null
    }

    return Show-CollectionPickerDialog -Owner $Owner -Collections @($loaded.Items) -Folders @($loaded.Folders) -Title 'Pick Device Collection'
}

function Show-CollectionBrowse {
    param(
        [Parameter(Mandatory)]$Owner,
        [switch]$Force
    )

    $picked = Show-CollectionBrowseItem -Owner $Owner -Force:$Force
    if ($picked) { return [string]$picked.Name }
    return $null
}

# =============================================================================
# Validation in the background
# =============================================================================
# The five checks run in the background runspace (Invoke-DeploymentValidation) behind the work dialog: the window shows its
# glyphs, log lines and status text from the events that come back, and never waits for a Configuration Manager call. The
# objects that the deploy step reads (name, ID, member count) come back as data. Cancel drops the checks.
function Start-ValidationWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Starts a read-only background validation.')]
    param(
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type,
        [Parameter(Mandatory)][string]$ObjectName,
        [Parameter(Mandatory)][string]$CollectionName,
        [string]$ProgramName = ''
    )
    $sc   = [string]$global:Prefs['SiteCode']
    $smsp = [string]$global:Prefs['SMSProvider']
    if ([string]::IsNullOrWhiteSpace($sc) -or [string]::IsNullOrWhiteSpace($smsp)) {
        Add-LogLine -Message 'Site code and SMS Provider not set. Open Options > Connection.'
        Set-StatusText -Text 'Connection not configured.'
        return
    }
    Set-StatusText -Text 'Validating...'
    $work = Invoke-DhWork -ReadOnly -Title 'Validate' -Message 'Validating...' `
        -ArgumentList $Type, $ObjectName, $CollectionName, $ProgramName -ScriptBlock {
            param($State, $Type, $ObjectName, $CollectionName, $ProgramName)
            $State['Result'] = Invoke-DeploymentValidation -Type $Type -ObjectName $ObjectName -CollectionName $CollectionName -ProgramName $ProgramName
        }
    Complete-ValidationWork -Work $work -Request @{ Type = $Type; ObjectName = $ObjectName; CollectionName = $CollectionName; ProgramName = $ProgramName }
}

function Complete-ValidationWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Shows the result of a read-only validation.')]
    param([Parameter(Mandatory)]$Work, [Parameter(Mandatory)][hashtable]$Request)
    if ($Work.Abandoned) {
        Add-LogLine -Message 'Validation cancelled.'
        Set-StatusText -Text 'Validation cancelled.'
        return
    }
    if ($Work.Error) {
        try { Write-Log -Message ('Validation failed: {0}' -f $Work.Error) -Level ERROR -Quiet } catch { $null = $_ }
        Add-LogLine -Message 'Validation failed. The log file has the details.'
        Set-StatusText -Text 'Validation failed. See the log.'
        return
    }
    $r = $Work.Result
    $req = $Request
    if ($r.NeedProgram) {
        # A package without a chosen program: fill the dropdown, then go on when the choice is clear.
        if ($cboProgram.Items.Count -eq 0) { Update-PackageProgramDropdown -Programs @($r.Programs) }
        if ($null -eq $cboProgram.SelectedItem) {
            Set-CheckGlyph -Index 1 -State 'Fail'
            Add-LogLine -Message 'Select a program from the dropdown.'
            Set-StatusText -Text 'Program selection required.'
            return
        }
        Start-ValidationWork -Type $req.Type -ObjectName $req.ObjectName -CollectionName $req.CollectionName -ProgramName ([string]$cboProgram.SelectedItem.Content)
        return
    }
    foreach ($e in @($r.Events)) {
        switch ($e.Kind) {
            'Glyph'  { Set-CheckGlyph -Index ([int]$e.Index) -State ([string]$e.State) }
            'Log'    { Add-LogLine -Message ([string]$e.Text) }
            'Status' { Set-StatusText -Text ([string]$e.Text) }
        }
    }
    # The run reached its end when the collection was found and checked: five glyphs are set.
    $finished = ($null -ne $r.Collection) -and (@($r.Events | Where-Object { $_.Kind -eq 'Glyph' }).Count -ge 5)
    if (-not $finished) { return }
    switch ($req.Type) {
        'Application'  { $script:ValidatedApp = $r.Object }
        'Package'      { $script:ValidatedPackage = $r.Object; $script:ValidatedProgram = [string]$req.ProgramName }
        'TaskSequence' { $script:ValidatedTaskSequence = $r.Object }
        'SUG'          { $script:ValidatedSUG = $r.Object }
    }
    $script:ValidatedCollection = $r.Collection
    $passAll = $true
    for ($i = 1; $i -le 5; $i++) {
        $g = switch ($i) { 1 {$glyphCheck1} 2 {$glyphCheck2} 3 {$glyphCheck3} 4 {$glyphCheck4} 5 {$glyphCheck5} }
        if ($g.Text -ne [string]$script:GlyphPass) { $passAll = $false; break }
    }
    $script:AllChecksPassed = $passAll
    if ($script:AllChecksPassed) {
        $btnDeploy.Visibility = [System.Windows.Visibility]::Visible
        Set-StatusText -Text 'All checks passed. Ready to deploy.'
    } else {
        Set-StatusText -Text 'Validation complete. Fix failing checks before deploying.'
    }
}
# =============================================================================
# Apps validation and deploy
# =============================================================================
$script:InvokeAppsValidate = {
    Reset-ValidationUi

    $appName = $txtTargetName.Text
    if ($null -ne $appName) { $appName = $appName.Trim() }
    $collName = $txtCollection.Text
    if ($null -ne $collName) { $collName = $collName.Trim() }

    if ([string]::IsNullOrWhiteSpace($appName) -or [string]::IsNullOrWhiteSpace($collName)) {
        Add-LogLine -Message 'Application and Collection are required.'
        Set-StatusText -Text 'Fill in Application and Collection to validate.'
        return
    }

    Start-ValidationWork -Type 'Application' -ObjectName $appName -CollectionName $collName
}

function Update-PackageProgramDropdown {
    # The programs come from the background read: no Configuration Manager call here.
    param([object[]]$Programs)
    $cboProgram.Items.Clear()
    if ($null -eq $Programs) { return }
    foreach ($p in @($Programs)) {
        $item = New-Object System.Windows.Controls.ComboBoxItem
        $item.Content = $p.ProgramName
        $item.Tag     = $p
        [void]$cboProgram.Items.Add($item)
    }
    if ($cboProgram.Items.Count -eq 1) {
        $cboProgram.SelectedIndex = 0
    }
    elseif ($cboProgram.Items.Count -gt 1) {
        Add-LogLine -Message ('Package has {0} programs. Select one.' -f $cboProgram.Items.Count)
    }
    else {
        Add-LogLine -Message 'Package has no programs defined.'
    }
}

# =============================================================================
# Packages validation and deploy
# =============================================================================
$script:InvokePackagesValidate = {
    Reset-ValidationUi

    $pkgName = $txtTargetName.Text
    if ($null -ne $pkgName) { $pkgName = $pkgName.Trim() }
    $collName = $txtCollection.Text
    if ($null -ne $collName) { $collName = $collName.Trim() }

    if ([string]::IsNullOrWhiteSpace($pkgName) -or [string]::IsNullOrWhiteSpace($collName)) {
        Add-LogLine -Message 'Package and Collection are required.'
        Set-StatusText -Text 'Fill in Package and Collection to validate.'
        return
    }

    # A package needs a program. Without a selection the first pass reads the programs of the package; the window fills the
    # dropdown and, when the choice is clear, runs the checks again with the program.
    $programName = if ($null -ne $cboProgram.SelectedItem) { [string]$cboProgram.SelectedItem.Content } else { '' }

    Start-ValidationWork -Type 'Package' -ObjectName $pkgName -CollectionName $collName -ProgramName $programName
}

$script:InvokePackagesDeploy = {
    if (-not $script:AllChecksPassed -or $null -eq $script:ValidatedPackage -or $null -eq $script:ValidatedProgram -or $null -eq $script:ValidatedCollection) {
        Add-LogLine -Message 'Run Validate first.'
        return
    }

    $purpose   = if ($radRequired.IsChecked) { 'Required' } else { 'Available' }
    $timeBasis = if ($radUtc.IsChecked)      { 'Utc' }      else { 'LocalTime' }

    $available = if ($dtpAvailable.SelectedDateTime) { [datetime]$dtpAvailable.SelectedDateTime } else { Get-Date }
    $deadline  = $null
    if ($purpose -eq 'Required') {
        $deadline = if ($dtpDeadline.SelectedDateTime) { [datetime]$dtpDeadline.SelectedDateTime } else { (Get-Date).AddHours(24) }
    }

    $schedule = Test-DeploymentSchedule -Available $available -Deadline $deadline -Purpose $purpose -Now $(if ($timeBasis -eq 'Utc') { [datetime]::UtcNow } else { Get-Date })
    if (-not $schedule.Ok) {
        [void](Show-ThemedMessage -Owner $window -Title 'Deployment Blocked' -Message $schedule.Reason -Buttons OK -Icon Error)
        Set-StatusText -Text 'Deployment blocked: invalid schedule.'
        return
    }
    if ($schedule.Level -eq 'Warn') {
        $proceed = Show-ThemedMessage -Owner $window -Title 'Check Deployment Schedule' -Message $schedule.Reason -Buttons YesNo -Icon Warn
        if ($proceed -ne 'Yes') {
            Add-LogLine -Message 'Deployment cancelled: schedule warning not confirmed.'
            return
        }
    }

    $confirmMsg = ("Deploy:`n  Package: {0}`n  Program: {1}`n  -> {2} ({3} members)`n  Purpose: {4}`n`nContinue?" -f
        $script:ValidatedPackage.Name,
        $script:ValidatedProgram,
        $script:ValidatedCollection.Name,
        $script:ValidatedCollection.MemberCount,
        $purpose)
    $confirm = Show-ThemedMessage -Owner $window -Title 'Confirm Deployment' -Message $confirmMsg -Buttons OKCancel -Icon Question
    if ($confirm -ne 'OK') {
        Add-LogLine -Message 'Deployment cancelled by user.'
        return
    }

    # Read from the Packages-scoped controls (pnlPackageOptions).
    # Apps-scoped chkOverrideSW/chkRebootOutSW/chkMetered live on
    # pnlRequiredOptions which is Apps-only, so those were silently
    # always $false for Packages. Fast/Slow network + Rerun were
    # never surfaced -- New-CMPackageDeployment was logging two
    # WARN lines ("-FastNetworkOption is not defined ...") on every
    # Packages deploy because defaults were used implicitly.
    $fastNet   = if ($cboPkgFastNetwork.SelectedItem) { [string]$cboPkgFastNetwork.SelectedItem.Tag } else { 'DownloadContentFromDistributionPointAndRunLocally' }
    $slowNet   = if ($cboPkgSlowNetwork.SelectedItem) { [string]$cboPkgSlowNetwork.SelectedItem.Tag } else { 'DoNotRunProgram' }
    $rerunBeh  = if ($cboPkgRerun.SelectedItem)       { [string]$cboPkgRerun.SelectedItem.Tag }       else { 'NeverRerunDeployedProgram' }
    $params = @{
        Package                    = $script:ValidatedPackage
        ProgramName                = $script:ValidatedProgram
        Collection                 = $script:ValidatedCollection
        DeployPurpose              = $purpose
        AvailableDateTime          = $available
        TimeBasedOn                = $timeBasis
        OverrideServiceWindow      = [bool]$chkPkgOverrideSW.IsChecked
        RebootOutsideServiceWindow = [bool]$chkPkgRebootOutSW.IsChecked
        UseMeteredNetwork          = [bool]$chkPkgMetered.IsChecked
        FastNetworkOption          = $fastNet
        SlowNetworkOption          = $slowNet
        RerunBehavior              = $rerunBeh
    }
    if ($deadline) { $params['DeadlineDateTime'] = $deadline }

    Invoke-DhDeploymentWork -Type 'Package' -Parameters $params
}

# =============================================================================
# SUG validation and deploy
# =============================================================================
$script:InvokeSUGValidate = {
    Reset-ValidationUi

    $sugName = $txtTargetName.Text
    if ($null -ne $sugName) { $sugName = $sugName.Trim() }
    $collName = $txtCollection.Text
    if ($null -ne $collName) { $collName = $collName.Trim() }

    if ([string]::IsNullOrWhiteSpace($sugName) -or [string]::IsNullOrWhiteSpace($collName)) {
        Add-LogLine -Message 'Software Update Group and Collection are required.'
        Set-StatusText -Text 'Fill in Software Update Group and Collection to validate.'
        return
    }

    Start-ValidationWork -Type 'SUG' -ObjectName $sugName -CollectionName $collName
}

$script:InvokeSUGDeploy = {
    if (-not $script:AllChecksPassed -or $null -eq $script:ValidatedSUG -or $null -eq $script:ValidatedCollection) {
        Add-LogLine -Message 'Run Validate first.'
        return
    }

    $purpose   = if ($radRequired.IsChecked) { 'Required' } else { 'Available' }
    $timeBasis = if ($radUtc.IsChecked)      { 'Utc' }      else { 'LocalTime' }
    $notifTag  = if ($cboNotification.SelectedItem) { [string]$cboNotification.SelectedItem.Tag } else { 'DisplayAll' }

    $available = if ($dtpAvailable.SelectedDateTime) { [datetime]$dtpAvailable.SelectedDateTime } else { Get-Date }
    $deadline  = $null
    if ($purpose -eq 'Required') {
        $deadline = if ($dtpDeadline.SelectedDateTime) { [datetime]$dtpDeadline.SelectedDateTime } else { (Get-Date).AddHours(24) }
    }

    $schedule = Test-DeploymentSchedule -Available $available -Deadline $deadline -Purpose $purpose -Now $(if ($timeBasis -eq 'Utc') { [datetime]::UtcNow } else { Get-Date })
    if (-not $schedule.Ok) {
        [void](Show-ThemedMessage -Owner $window -Title 'Deployment Blocked' -Message $schedule.Reason -Buttons OK -Icon Error)
        Set-StatusText -Text 'Deployment blocked: invalid schedule.'
        return
    }
    if ($schedule.Level -eq 'Warn') {
        $proceed = Show-ThemedMessage -Owner $window -Title 'Check Deployment Schedule' -Message $schedule.Reason -Buttons YesNo -Icon Warn
        if ($proceed -ne 'Yes') {
            Add-LogLine -Message 'Deployment cancelled: schedule warning not confirmed.'
            return
        }
    }

    $notification = Test-DeploymentNotification -Purpose $purpose -Notification $notifTag
    if (-not $notification.Ok) {
        [void](Show-ThemedMessage -Owner $window -Title 'Deployment Blocked' -Message $notification.Reason -Buttons OK -Icon Error)
        Set-StatusText -Text 'Deployment blocked: invalid notification/purpose combo.'
        return
    }

    $confirmMsg = ("Deploy:`n  SUG: {0} ({1} updates)`n  -> {2} ({3} members)`n  Purpose: {4}`n`nContinue?" -f
        $script:ValidatedSUG.LocalizedDisplayName,
        $script:ValidatedSUG.NumberOfUpdates,
        $script:ValidatedCollection.Name,
        $script:ValidatedCollection.MemberCount,
        $purpose)
    $confirm = Show-ThemedMessage -Owner $window -Title 'Confirm Deployment' -Message $confirmMsg -Buttons OKCancel -Icon Question
    if ($confirm -ne 'OK') {
        Add-LogLine -Message 'Deployment cancelled by user.'
        return
    }

    # Read from the SUG-scoped checkboxes (pnlSUGOptions). The
    # apps-scoped chkOverrideSW / chkRebootOutSW / chkMetered live
    # on pnlRequiredOptions which is collapsed whenever Type=SUG,
    # so their IsChecked was always the default -- the SUG deploy
    # was silently ignoring these three bools for every run.
    $params = @{
        SUG                          = $script:ValidatedSUG
        Collection                   = $script:ValidatedCollection
        DeployPurpose                = $purpose
        AvailableDateTime            = $available
        TimeBasedOn                  = $timeBasis
        UserNotification             = $notifTag
        SoftwareInstallation         = [bool]$chkSugOverrideSW.IsChecked
        AllowRestart                 = [bool]$chkSugAllowRestart.IsChecked
        UseMeteredNetwork            = [bool]$chkSugMetered.IsChecked
        AllowBoundaryFallback        = [bool]$chkBoundaryFallback.IsChecked
        DownloadFromMicrosoftUpdate  = [bool]$chkMSFallback.IsChecked
        RequirePostRebootFullScan    = [bool]$chkFullScan.IsChecked
    }
    if ($deadline) { $params['DeadlineDateTime'] = $deadline }

    Invoke-DhDeploymentWork -Type 'SUG' -Parameters $params
}

# =============================================================================
# Task Sequences validation and deploy
# =============================================================================
$script:InvokeTaskSequencesValidate = {
    Reset-ValidationUi

    $tsName = $txtTargetName.Text
    if ($null -ne $tsName) { $tsName = $tsName.Trim() }
    $collName = $txtCollection.Text
    if ($null -ne $collName) { $collName = $collName.Trim() }

    if ([string]::IsNullOrWhiteSpace($tsName) -or [string]::IsNullOrWhiteSpace($collName)) {
        Add-LogLine -Message 'Task Sequence and Collection are required.'
        Set-StatusText -Text 'Fill in Task Sequence and Collection to validate.'
        return
    }

    Start-ValidationWork -Type 'TaskSequence' -ObjectName $tsName -CollectionName $collName
}

$script:InvokeTaskSequencesDeploy = {
    if (-not $script:AllChecksPassed -or $null -eq $script:ValidatedTaskSequence -or $null -eq $script:ValidatedCollection) {
        Add-LogLine -Message 'Run Validate first.'
        return
    }

    $purpose   = if ($radRequired.IsChecked) { 'Required' } else { 'Available' }
    $timeBasis = if ($radUtc.IsChecked)      { 'Utc' }      else { 'LocalTime' }
    $avail     = if ($cboNotification.SelectedItem) { [string]$cboNotification.SelectedItem.Tag } else { 'Clients' }

    $available = if ($dtpAvailable.SelectedDateTime) { [datetime]$dtpAvailable.SelectedDateTime } else { Get-Date }
    $deadline  = $null
    if ($purpose -eq 'Required') {
        $deadline = if ($dtpDeadline.SelectedDateTime) { [datetime]$dtpDeadline.SelectedDateTime } else { (Get-Date).AddHours(24) }
    }

    $schedule = Test-DeploymentSchedule -Available $available -Deadline $deadline -Purpose $purpose -Now $(if ($timeBasis -eq 'Utc') { [datetime]::UtcNow } else { Get-Date })
    if (-not $schedule.Ok) {
        [void](Show-ThemedMessage -Owner $window -Title 'Deployment Blocked' -Message $schedule.Reason -Buttons OK -Icon Error)
        Set-StatusText -Text 'Deployment blocked: invalid schedule.'
        return
    }
    if ($schedule.Level -eq 'Warn') {
        $proceed = Show-ThemedMessage -Owner $window -Title 'Check Deployment Schedule' -Message $schedule.Reason -Buttons YesNo -Icon Warn
        if ($proceed -ne 'Yes') {
            Add-LogLine -Message 'Deployment cancelled: schedule warning not confirmed.'
            return
        }
    }

    $confirmMsg = ("Deploy:`n  Task Sequence: {0}`n  -> {1} ({2} members)`n  Purpose: {3}`n  Availability: {4}`n`nContinue?" -f
        $script:ValidatedTaskSequence.Name,
        $script:ValidatedCollection.Name,
        $script:ValidatedCollection.MemberCount,
        $purpose,
        $avail)
    $confirm = Show-ThemedMessage -Owner $window -Title 'Confirm Deployment' -Message $confirmMsg -Buttons OKCancel -Icon Question
    if ($confirm -ne 'OK') {
        Add-LogLine -Message 'Deployment cancelled by user.'
        return
    }

    # Same refactor as SUG: read from the TS-scoped checkboxes
    # (pnlTaskSequenceOptions). The apps-scoped trio lives on
    # pnlRequiredOptions which is collapsed whenever Type=TS, so
    # reading chkOverrideSW/chkRebootOutSW/chkMetered here was
    # silently always $false.
    $params = @{
        TaskSequence               = $script:ValidatedTaskSequence
        Collection                 = $script:ValidatedCollection
        DeployPurpose              = $purpose
        AvailableDateTime          = $available
        Availability               = $avail
        TimeBasedOn                = $timeBasis
        ShowTaskSequenceProgress   = [bool]$chkShowProgress.IsChecked
        OverrideServiceWindow      = [bool]$chkTsOverrideSW.IsChecked
        RebootOutsideServiceWindow = [bool]$chkTsRebootOutSW.IsChecked
        UseMeteredNetwork          = [bool]$chkTsMetered.IsChecked
    }
    if ($deadline) { $params['DeadlineDateTime'] = $deadline }

    Invoke-DhDeploymentWork -Type 'TaskSequence' -Parameters $params
}

$script:InvokeAppsDeploy = {
    if (-not $script:AllChecksPassed -or $null -eq $script:ValidatedApp -or $null -eq $script:ValidatedCollection) {
        Add-LogLine -Message 'Run Validate first.'
        return
    }

    $purpose = if ($radRequired.IsChecked) { 'Required' } else { 'Available' }
    $timeBasis = if ($radUtc.IsChecked) { 'Utc' } else { 'LocalTime' }

    $notifTag = if ($cboNotification.SelectedItem) {
        [string]$cboNotification.SelectedItem.Tag
    } else {
        'DisplayAll'
    }

    $available = if ($dtpAvailable.SelectedDateTime) { [datetime]$dtpAvailable.SelectedDateTime } else { Get-Date }
    $deadline  = $null
    if ($purpose -eq 'Required') {
        $deadline = if ($dtpDeadline.SelectedDateTime) { [datetime]$dtpDeadline.SelectedDateTime } else { (Get-Date).AddHours(24) }
    }

    # Schedule sanity. Block inverted Required deadlines; warn-and-confirm
    # on backdated Available. Stops accidental "fires immediately on every
    # client" moments before the ConfigMgr cmdlet accepts them.
    $schedule = Test-DeploymentSchedule -Available $available -Deadline $deadline -Purpose $purpose -Now $(if ($timeBasis -eq 'Utc') { [datetime]::UtcNow } else { Get-Date })
    if (-not $schedule.Ok) {
        [void](Show-ThemedMessage -Owner $window -Title 'Deployment Blocked' -Message $schedule.Reason -Buttons OK -Icon Error)
        Set-StatusText -Text 'Deployment blocked: invalid schedule.'
        return
    }
    if ($schedule.Level -eq 'Warn') {
        $proceed = Show-ThemedMessage -Owner $window -Title 'Check Deployment Schedule' -Message $schedule.Reason -Buttons YesNo -Icon Warn
        if ($proceed -ne 'Yes') {
            Add-LogLine -Message 'Deployment cancelled: schedule warning not confirmed.'
            return
        }
    }

    $notification = Test-DeploymentNotification -Purpose $purpose -Notification $notifTag
    if (-not $notification.Ok) {
        [void](Show-ThemedMessage -Owner $window -Title 'Deployment Blocked' -Message $notification.Reason -Buttons OK -Icon Error)
        Set-StatusText -Text 'Deployment blocked: invalid notification/purpose combo.'
        return
    }

    $confirmMsg = ("Deploy:`n  {0} v{1}`n  -> {2} ({3} members)`n  Purpose: {4}`n`nContinue?" -f
        $script:ValidatedApp.LocalizedDisplayName,
        $script:ValidatedApp.SoftwareVersion,
        $script:ValidatedCollection.Name,
        $script:ValidatedCollection.MemberCount,
        $purpose)
    $confirm = Show-ThemedMessage -Owner $window -Title 'Confirm Deployment' -Message $confirmMsg -Buttons OKCancel -Icon Question
    if ($confirm -ne 'OK') {
        Add-LogLine -Message 'Deployment cancelled by user.'
        return
    }

    $params = @{
        Application                = $script:ValidatedApp
        Collection                 = $script:ValidatedCollection
        DeployPurpose              = $purpose
        AvailableDateTime          = $available
        TimeBasedOn                = $timeBasis
        UserNotification           = $notifTag
        OverrideServiceWindow      = [bool]$chkOverrideSW.IsChecked
        RebootOutsideServiceWindow = [bool]$chkRebootOutSW.IsChecked
        UseMeteredNetwork          = [bool]$chkMetered.IsChecked
    }
    if ($deadline) { $params['DeadlineDateTime'] = $deadline }

    Invoke-DhDeploymentWork -Type 'Application' -Parameters $params
}

# =============================================================================
# Distribution point groups: cache + picker + distribute
# =============================================================================
function Get-DPGroupsLoaded {
    param([switch]$ForceReload, $Owner = $window)
    if ($ForceReload) { $global:DPGroupsCache = $null }
    if ($null -ne $global:DPGroupsCache) { return $global:DPGroupsCache }
    if (-not (Connect-IfNeeded -Owner $Owner)) { return @() }
    $work = Invoke-DhWork -Owner $Owner -ReadOnly -Title 'Distribution Point Groups' -Message 'Reading the distribution point groups...' -ScriptBlock {
        param($State)
        $State['Result'] = @(Get-DPGroupList | ForEach-Object { [string]$_.Name })
    }
    if (Show-DhReadFailure -Work $work -Action 'Distribution point group load') { return @() }
    $names = @($work.Result)
    $global:DPGroupsCache = $names
    Add-LogLine -Message ('Loaded {0} distribution point group(s).' -f $names.Count)
    return $names
}

function Update-DPPickerButtonLabel {
    $sel = @($global:SelectedDPGroups)
    $all = @($global:DPGroupsCache)
    if ($sel.Count -eq 0) {
        $btnDPPicker.Content = 'Select DP Groups...'
    }
    elseif ($all.Count -gt 0 -and $sel.Count -eq $all.Count) {
        $btnDPPicker.Content = ('All {0} DP Groups Selected' -f $all.Count)
    }
    else {
        $btnDPPicker.Content = ('{0} of {1} DP Groups Selected' -f $sel.Count, [math]::Max($all.Count, $sel.Count))
    }
}

function Update-PackageProgramList {
    # Reads the programs of the picked package and fills the program list.
    param([Parameter(Mandatory)][string]$PackageName)
    $work = Invoke-DhWork -ReadOnly -Title 'Package Programs' -Message 'Reading the programs of the package...' -ArgumentList $PackageName -ScriptBlock {
        param($State, $Name)
        $State['Result'] = Get-DhPackageProgramList -PackageName $Name
    }
    if (Show-DhReadFailure -Work $work -Action 'Program read') { return }
    if ($work.Result.Found) { Update-PackageProgramDropdown -Programs @($work.Result.Programs) }
}

function Invoke-DhDpPicker {
    if (-not (Connect-IfNeeded)) { return }
    $name = ([string]$txtTargetName.Text).Trim()
    $cached = $global:DPGroupsCache
    $work = Invoke-DhWork -ReadOnly -Title 'Distribution Point Groups' -Message 'Reading...' `
        -ArgumentList $script:CurrentType, $name, $cached -ScriptBlock {
            param($State, $Workflow, $Name, $Groups)
            $State['Result'] = Get-DhDpPickerData -State $State -Workflow $Workflow -Name $Name -Groups $Groups
        }
    if (Show-DhReadFailure -Work $work -Action 'Distribution point group load') { return }
    $data = $work.Result
    if (-not $data.Found) {
        Add-LogLine -Message ('Enter a valid {0} name before picking distribution point groups.' -f $script:CurrentType)
        return
    }
    if ($null -eq $global:DPGroupsCache) {
        $global:DPGroupsCache = @($data.Groups)
        Add-LogLine -Message ('Loaded {0} distribution point group(s).' -f @($data.Groups).Count)
    }
    $groups = @($global:DPGroupsCache)
    if ($groups.Count -eq 0) {
        Add-LogLine -Message 'No distribution point groups found in this site.'
        return
    }
    $picked = Show-DPGroupPickerDialog -Owner $window -AllGroupNames $groups `
        -PreSelected $global:SelectedDPGroups `
        -AlreadyTargeted @($data.AlreadyTargeted)
    if ($null -ne $picked) {
        $global:SelectedDPGroups = @($picked)
        Update-DPPickerButtonLabel
        if (@($picked).Count -gt 0) {
            Add-LogLine -Message ('Distribution point groups selected: {0}' -f ($picked -join ', '))
        }
    }
}

function Invoke-DhDistribute {
    if (@($global:SelectedDPGroups).Count -eq 0) {
        Add-LogLine -Message 'Select one or more distribution point groups first.'
        return
    }
    if (-not (Get-CurrentDistributionType)) { return }
    $name = ([string]$txtTargetName.Text).Trim()
    if (-not $name) {
        Add-LogLine -Message ('Enter a valid {0} name before distributing.' -f $script:CurrentType)
        return
    }
    if (-not (Connect-IfNeeded)) { return }

    Set-StatusText -Text 'Distributing content...'
    $groups = [string[]]@($global:SelectedDPGroups)
    $work = Invoke-DhWork -Title 'Distribute Content' -Message 'Distributing content...' `
        -ArgumentList $script:CurrentType, $name, $groups -ScriptBlock {
            param($State, $Workflow, $Name, $Groups)
            [void](Invoke-DhContentDistribution -State $State -Workflow $Workflow -Name $Name -DPGroupNames $Groups)
        }
    $out = $work.Result
    if ($out -and -not $out.Found -and -not $work.Error -and -not $work.CancelRequested) {
        Add-LogLine -Message ('Enter a valid {0} name before distributing.' -f $script:CurrentType)
        Set-StatusText -Text 'Nothing was distributed.'
        return
    }
    $results = @(if ($out) { $out.Results })
    $sent = @($results | Where-Object { $_.Success } | ForEach-Object { [string]$_.Group })
    $failed = @($results | Where-Object { -not $_.Success } | ForEach-Object { [string]$_.Group })
    $notSent = @(if ($out) { $out.NotSent } else { $groups })
    if ($results.Count -gt 0) { Add-LogLine -Message ('Distribution submitted: {0} succeeded, {1} failed.' -f $sent.Count, $failed.Count) }
    # Invalidate previous validation so the user re-checks with fresh distribution status
    if ($results.Count -gt 0 -and $script:AllChecksPassed) { Reset-ValidationUi }

    $lists = "Sent: {0}`nFailed: {1}`nNot Sent: {2}" -f $(if ($sent.Count) { $sent -join ', ' } else { 'none' }),
        $(if ($failed.Count) { $failed -join ', ' } else { 'none' }), $(if ($notSent.Count) { $notSent -join ', ' } else { 'none' })
    if ($work.Error) {
        $unknown = if ($out -and $out.Current) { ("`nResult not known: {0}. Check the content status in the console." -f $out.Current) } else { '' }
        Show-DhNotice -Title 'Distribution Stopped' -Status 'Distribution stopped by an error.' -Icon Error -Message (
            "The distribution stopped: {0}`n`n{1}{2}" -f (Get-DhWorkErrorText -Work $work), $lists, $unknown)
        return
    }
    if (-not $out -or $out.Cancelled) {
        Show-DhNotice -Title 'Distribution Cancelled' -Status ('Distribution cancelled. {0} group(s) not sent.' -f $notSent.Count) -Message (
            "The distribution was cancelled. The content that was sent stays on those groups.`n`n{0}" -f $lists)
        return
    }
    if ($failed.Count -eq 0) {
        Set-StatusText -Text ('Distribution submitted for {0} distribution point group(s).' -f $sent.Count)
    } else {
        Set-StatusText -Text ('Distribution completed with {0} failure(s). See log.' -f $failed.Count)
    }
    if ($work.CancelRequested -and $failed.Count -eq 0) { Add-LogLine -Message 'Cancel was selected during the last group. Every selected group was sent to the site.' }
}

function Get-CurrentDistributionType {
    switch ($script:CurrentType) {
        'Apps'          { return 'Application' }
        'Packages'      { return 'Package' }
        'TaskSequences' { return 'TaskSequence' }
        default         { return $null }
    }
}

function Show-DPGroupPickerDialog {
    param(
        [Parameter(Mandatory)]$Owner,
        [Parameter(Mandatory)][string[]]$AllGroupNames,
        [string[]]$PreSelected       = @(),
        [string[]]$AlreadyTargeted   = @()
    )

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Select DP Groups"
    Width="520" Height="480"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    ShowIconOnTitleBar="False"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <TextBlock Grid.Row="0" Text="Check the distribution point groups to distribute content to. Groups that already have this content are pre-checked." FontSize="12" TextWrapping="Wrap" Margin="0,0,0,10"/>

        <StackPanel Grid.Row="1" Orientation="Horizontal" Margin="0,0,0,8">
            <Button x:Name="btnSelectAll"  Content="Select All"
                    Style="{StaticResource DialogButton}" ToolTip="Check every distribution point group in the list."/>
            <Button x:Name="btnSelectNone" Content="Select None"
                    Style="{StaticResource DialogButton}" ToolTip="Clear the check of every distribution point group."/>
        </StackPanel>

        <ListBox x:Name="lstGroups" Grid.Row="2" BorderThickness="1" BorderBrush="{DynamicResource MahApps.Brushes.Gray8}" ToolTip="The distribution point groups of the site, each with a check box.">
            <ListBox.ItemTemplate>
                <DataTemplate>
                    <StackPanel Orientation="Horizontal">
                        <CheckBox IsChecked="{Binding Selected, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" VerticalAlignment="Center" ToolTip="Check to distribute the content to this group."/>
                        <TextBlock Text="{Binding Name}" FontSize="12" Margin="8,0,0,0" VerticalAlignment="Center"/>
                        <TextBlock Text="{Binding Badge}" FontSize="11" Margin="8,0,0,0" VerticalAlignment="Center" Opacity="0.8"/>
                    </StackPanel>
                </DataTemplate>
            </ListBox.ItemTemplate>
        </ListBox>

        <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="btnOK"     Content="OK" IsDefault="True"
                    Style="{StaticResource DialogAccentButton}"
                    ToolTip="Use the checked groups and close the dialog."/>
            <Button x:Name="btnCancel" Content="Cancel" Margin="0" IsCancel="True"
                    Style="{StaticResource DialogButton}"
                    ToolTip="Close the dialog without a selection."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@

    [xml]$xml = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader = New-Object System.Xml.XmlNodeReader $xml
    $dlg    = [System.Windows.Markup.XamlReader]::Load($reader)
    Install-TitleBarDragFallback -Window $dlg

    $dlg.Owner = $Owner
    Set-DialogTheme -Dialog $dlg

    $btnSelectAll  = $dlg.FindName('btnSelectAll')
    $btnSelectNone = $dlg.FindName('btnSelectNone')
    $lstGroups     = $dlg.FindName('lstGroups')
    $btnOK         = $dlg.FindName('btnOK')
    $btnCancel     = $dlg.FindName('btnCancel')

    # Build row view models. Use an ObservableCollection so CheckBox TwoWay bindings
    # round-trip cleanly; each row carries Name/Selected/Badge.
    $rows = New-Object System.Collections.ObjectModel.ObservableCollection[PSObject]
    foreach ($name in $AllGroupNames) {
        $preChecked = ($name -in $PreSelected) -or ($name -in $AlreadyTargeted)
        $badge = if ($name -in $AlreadyTargeted) { '(already targeted)' } else { '' }
        $row = [PSCustomObject]@{
            Name     = $name
            Selected = [bool]$preChecked
            Badge    = $badge
        }
        $rows.Add($row) | Out-Null
    }
    $lstGroups.ItemsSource = $rows

    # No .GetNewClosure() on any handler in this modal dialog -- same
    # rule as Show-ThemedMessage / Show-BrowseDialog: ShowDialog() is
    # still blocking this function when the handlers fire, so lexical
    # parent scope reaches $rows / $lstGroups / $dlg naturally, AND
    # $script:DPPickerResult writes land on the real factory-scope var
    # rather than a stripped copy. GetNewClosure on btnOK was causing
    # the picker to silently return $null no matter what the user
    # checked, which is why "dp no populate after me select" reproduced.
    $btnSelectAll.Add_Click({
        for ($i = 0; $i -lt $rows.Count; $i++) {
            $rows[$i] | Add-Member -MemberType NoteProperty -Name 'Selected' -Value $true -Force
        }
        # Force refresh by re-binding
        $lstGroups.Items.Refresh()
    })

    $btnSelectNone.Add_Click({
        for ($i = 0; $i -lt $rows.Count; $i++) {
            $rows[$i] | Add-Member -MemberType NoteProperty -Name 'Selected' -Value $false -Force
        }
        $lstGroups.Items.Refresh()
    })

    $script:DPPickerResult = $null
    $btnOK.Add_Click({
        $selected = @($rows | Where-Object { $_.Selected } | ForEach-Object { [string]$_.Name })
        $script:DPPickerResult = $selected
        $dlg.Close()
    })

    $btnCancel.Add_Click({ $script:DPPickerResult = $null; $dlg.Close() })

    [void]$dlg.ShowDialog()
    return $script:DPPickerResult
}

# =============================================================================
# Options dialog (Connection, Logging, History, Templates, About)
# =============================================================================
function New-ConnectionPanel {
    $grid = New-Object System.Windows.Controls.StackPanel
    $hdr = New-Object System.Windows.Controls.TextBlock
    $hdr.Text = 'Configuration Manager Connection'
    $hdr.FontSize = 18
    $hdr.FontWeight = 'SemiBold'
    $hdr.Margin = '0,0,0,12'
    [void]$grid.Children.Add($hdr)

    $g = New-Object System.Windows.Controls.Grid
    2..0 | ForEach-Object {
        $rd = New-Object System.Windows.Controls.RowDefinition
        $rd.Height = 'Auto'
        [void]$g.RowDefinitions.Add($rd)
    }
    $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = '140'
    $c2 = New-Object System.Windows.Controls.ColumnDefinition; $c2.Width = '*'
    [void]$g.ColumnDefinitions.Add($c1)
    [void]$g.ColumnDefinitions.Add($c2)

    $lblSite = New-Object System.Windows.Controls.TextBlock
    $lblSite.Text = 'Site Code:'
    $lblSite.FontSize = 14
    $lblSite.FontWeight = 'Bold'
    $lblSite.VerticalAlignment = 'Center'
    $lblSite.Margin = '0,4,8,4'
    [System.Windows.Controls.Grid]::SetRow($lblSite, 0)
    [System.Windows.Controls.Grid]::SetColumn($lblSite, 0)
    [void]$g.Children.Add($lblSite)

    $txtSite = New-Object System.Windows.Controls.TextBox
    $txtSite.ToolTip = 'The three-character code of the ConfigMgr site.'
    $txtSite.Name = 'txtSiteCode'
    $txtSite.Text = [string]$global:Prefs['SiteCode']
    $txtSite.FontSize = 12
    $txtSite.Height = 32
    $txtSite.VerticalContentAlignment = 'Center'
    $txtSite.MaxLength = 3
    $txtSite.Margin = '0,4,0,4'
    $txtSite.Width = 80
    $txtSite.HorizontalAlignment = 'Left'
    if ($global:DhSite.Active) {
        # The launcher chooses the site. A tool that is open keeps its site until it restarts.
        $txtSite.IsReadOnly = $true
        $txtSite.ToolTip = 'Change the site in the AppPackager Suite launcher, then restart this tool.'
    }
    [System.Windows.Controls.Grid]::SetRow($txtSite, 0)
    [System.Windows.Controls.Grid]::SetColumn($txtSite, 1)
    [void]$g.Children.Add($txtSite)

    $lblProv = New-Object System.Windows.Controls.TextBlock
    $lblProv.Text = 'SMS Provider:'
    $lblProv.FontSize = 14
    $lblProv.FontWeight = 'Bold'
    $lblProv.VerticalAlignment = 'Center'
    $lblProv.Margin = '0,4,8,4'
    [System.Windows.Controls.Grid]::SetRow($lblProv, 1)
    [System.Windows.Controls.Grid]::SetColumn($lblProv, 0)
    [void]$g.Children.Add($lblProv)

    $txtProv = New-Object System.Windows.Controls.TextBox
    $txtProv.ToolTip = 'The FQDN of the server that runs the SMS Provider of the site.'
    $txtProv.Name = 'txtSmsProvider'
    $txtProv.Text = [string]$global:Prefs['SMSProvider']
    $txtProv.FontSize = 12
    $txtProv.Height = 32
    $txtProv.VerticalContentAlignment = 'Center'
    $txtProv.Margin = '0,4,0,4'
    [MahApps.Metro.Controls.TextBoxHelper]::SetWatermark($txtProv, 'server.fqdn')
    [System.Windows.Controls.Grid]::SetRow($txtProv, 1)
    [System.Windows.Controls.Grid]::SetColumn($txtProv, 1)
    [void]$g.Children.Add($txtProv)

    [void]$grid.Children.Add($g)

    $note = New-Object System.Windows.Controls.TextBlock
    $note.Text = 'Connect reattempts on OK if the site code or provider changed.'
    $note.FontSize = 11
    $note.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MahApps.Brushes.Gray1')
    $note.TextWrapping = 'Wrap'
    $note.Margin = '0,10,0,16'
    [void]$grid.Children.Add($note)

    $dpHdr = New-Object System.Windows.Controls.TextBlock
    $dpHdr.Text = 'Distribution Point Groups'
    $dpHdr.FontSize = 13
    $dpHdr.FontWeight = 'SemiBold'
    $dpHdr.Margin = '0,6,0,6'
    [void]$grid.Children.Add($dpHdr)

    $dpStatus = New-Object System.Windows.Controls.TextBlock
    $dpStatus.Name = 'lblDPStatus'
    $dpStatus.FontSize = 12
    $dpStatus.Margin = '0,0,0,8'
    $cached = if ($null -ne $global:DPGroupsCache) { @($global:DPGroupsCache).Count } else { 0 }
    $dpStatus.Text = if ($null -ne $global:DPGroupsCache) { ('Cached: {0} group(s).' -f $cached) } else { 'Not loaded yet. Will load on first Select.' }
    [void]$grid.Children.Add($dpStatus)

    $dpBtn = New-Object System.Windows.Controls.Button
    $dpBtn.ToolTip = 'Get the list of distribution point groups from the site again.'
    $dpBtn.Name = 'btnReloadDPGroups'
    $dpBtn.Content = 'Reload DP Groups'
    $dpBtn.MinWidth = 160
    $dpBtn.HorizontalAlignment = 'Left'
    [MahApps.Metro.Controls.ControlsHelper]::SetContentCharacterCasing($dpBtn, [System.Windows.Controls.CharacterCasing]::Normal)
    $dpBtn.SetResourceReference([System.Windows.Controls.Control]::StyleProperty, 'DialogButton')
    [void]$grid.Children.Add($dpBtn)

    # Helper-indirection pattern (see New-TemplatesPanel for the mechanics).
    # Panel factory returns, so handlers fire after the factory is off the
    # stack. GetNewClosure on the outer handler is REQUIRED to capture
    # factory locals ($updateDpStatus, $dpStatus, etc.) but it strips
    # script-scope function lookup AND $script: writes. We wrap each
    # script-scope callee in a PLAIN local scriptblock; plain scriptblocks
    # carry the main-script SessionState at creation, so invoking them via
    # '&' resolves script functions and lands $script: writes correctly.
    $connectIfNeededCall  = { param($Owner) Connect-IfNeeded -Owner $Owner }
    $dpGroupsReloadCall   = { param($Owner) Get-DPGroupsLoaded -ForceReload -Owner $Owner }
    $updateDpPickerCall   = { Update-DPPickerButtonLabel }
    $updateDpStatus = {
        param($groups)
        $dpStatus.Text = ('Cached: {0} group(s).' -f @($groups).Count)
    }.GetNewClosure()
    $dpBtn.Add_Click({
        $owner = [System.Windows.Window]::GetWindow($dpStatus)
        if (-not (& $connectIfNeededCall $owner)) { return }
        $groups = & $dpGroupsReloadCall $owner
        # A cancelled or failed reload leaves no cache. The selection stays as it was.
        if ($null -eq $global:DPGroupsCache) { return }
        & $updateDpStatus $groups
        # If the user had selections that no longer exist after reload, prune them
        if (@($global:SelectedDPGroups).Count -gt 0) {
            $global:SelectedDPGroups = @($global:SelectedDPGroups | Where-Object { $_ -in $groups })
            & $updateDpPickerCall
        }
    }.GetNewClosure())

    # Commit runs AFTER the factory returns (master OK handler invokes
    # $panels[i].Commit later). GetNewClosure is required to reach $txtSite
    # / $txtProv. Script-scope effects (Disconnect-CMSite, Add-LogLine,
    # $script:ConnectedToCM write) are routed through a plain local
    # scriptblock per PS51-WPF-006 so they resolve against main-script
    # SessionState instead of the stripped closure scope.
    $applyConnectionChange = {
        param([string]$Site, [string]$Prov)
        try { Disconnect-CMSite } catch { <# Disconnecting from the CM site is cleanup, and the connection state is reset on the next line. #> $null = $_ }
        $script:ConnectedToCM = $false
        # The validated application, package or collection came from the old site: Deploy needs a new validation.
        Reset-ValidationUi
        Add-LogLine -Message ('Connection settings updated: Site={0} Provider={1}' -f $Site, $Prov)
    }

    return @{
        Name    = 'Connection'
        Element = $grid
        Commit  = {
            $newSite = $txtSite.Text.Trim().ToUpper()
            if ($global:DhSite.Active) { $newSite = [string]$global:Prefs['SiteCode'] }
            $newProv = $txtProv.Text.Trim()
            # Site codes are 3 alphanumerics; anything else could corrupt the
            # WMI namespace path "root\SMS\site_$SiteCode" in downstream queries.
            # Fail closed -- throw, which the master OK handler catches and
            # surfaces via a themed error dialog.
            if ($newSite -and $newSite -notmatch '^[A-Z0-9]{3}$') {
                throw "Site Code '$newSite' is invalid. Site codes must be exactly 3 alphanumeric characters (A-Z or 0-9)."
            }
            # Provider should look like an FQDN or hostname -- whitespace, slashes,
            # quotes mean someone pasted something wrong.
            if ($newProv -and $newProv -notmatch '^[A-Za-z0-9][A-Za-z0-9\.\-]*$') {
                throw "SMS Provider '$newProv' contains invalid characters. Expected a hostname or FQDN."
            }
            $changed = ($newSite -ne [string]$global:Prefs['SiteCode']) -or ($newProv -ne [string]$global:Prefs['SMSProvider'])
            $global:Prefs['SiteCode']    = $newSite
            $global:Prefs['SMSProvider'] = $newProv
            if ($changed) {
                & $applyConnectionChange -Site $newSite -Prov $newProv
            }
        }.GetNewClosure()
    }
}

function New-LoggingPanel {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidGlobalVars', '', Justification='Panel Commit runs in a GetNewClosure scope that cannot reach script scope; prefs live in global scope for that reason (see the Preferences section).')]
    param()
    $grid = New-Object System.Windows.Controls.StackPanel
    $hdr = New-Object System.Windows.Controls.TextBlock
    $hdr.Text = 'Logging'
    $hdr.FontSize = 18
    $hdr.FontWeight = 'SemiBold'
    $hdr.Margin = '0,0,0,12'
    [void]$grid.Children.Add($hdr)

    $lblTool = New-Object System.Windows.Controls.TextBlock
    $lblTool.Text = 'Current Tool Log:'
    $lblTool.FontSize = 12
    $lblTool.FontWeight = 'Bold'
    $lblTool.Margin = '0,0,0,4'
    [void]$grid.Children.Add($lblTool)

    $toolTxt = New-Object System.Windows.Controls.TextBox
    $toolTxt.ToolTip = 'The log file of this session, in a read-only box.'
    $toolTxt.Name = 'txtToolLog'
    $toolTxt.Text = $toolLogPath
    $toolTxt.IsReadOnly = $true
    $toolTxt.FontSize = 11
    $toolTxt.FontFamily = 'Cascadia Code, Consolas, Courier New'
    $toolTxt.Height = 32
    $toolTxt.VerticalContentAlignment = 'Center'
    $toolTxt.Margin = '0,0,0,14'
    [void]$grid.Children.Add($toolTxt)

    $lblAudit = New-Object System.Windows.Controls.TextBlock
    $lblAudit.Text = 'Deployment Audit Log (JSONL):'
    $lblAudit.FontSize = 12
    $lblAudit.FontWeight = 'Bold'
    $lblAudit.Margin = '0,0,0,4'
    [void]$grid.Children.Add($lblAudit)

    $row = New-Object System.Windows.Controls.DockPanel
    $row.LastChildFill = $true
    $auditBtn = New-Object System.Windows.Controls.Button
    $auditBtn.ToolTip = 'Pick the file of the deployment audit log.'
    $auditBtn.Name = 'btnBrowseAuditLog'
    $auditBtn.Content = 'Browse...'
    $auditBtn.Margin = '8,0,0,0'
    [MahApps.Metro.Controls.ControlsHelper]::SetContentCharacterCasing($auditBtn, [System.Windows.Controls.CharacterCasing]::Normal)
    $auditBtn.SetResourceReference([System.Windows.Controls.Control]::StyleProperty, 'DialogButton')
    [System.Windows.Controls.DockPanel]::SetDock($auditBtn, 'Right')
    [void]$row.Children.Add($auditBtn)
    $auditTxt = New-Object System.Windows.Controls.TextBox
    $auditTxt.Name = 'txtAuditLog'
    $dhRoot = $PSScriptRoot
    $dhSite = $global:DhSite
    $auditTxt.Text = [string]$global:Prefs['DeploymentAuditLogPath']
    $auditTxt.ToolTip = 'Enter a path, or leave the box empty for the default path shown below.'
    $auditTxt.FontSize = 11
    $auditTxt.FontFamily = 'Cascadia Code, Consolas, Courier New'
    $auditTxt.Height = 32
    $auditTxt.VerticalContentAlignment = 'Center'
    [void]$row.Children.Add($auditTxt)
    [void]$grid.Children.Add($row)

    $auditHint = New-Object System.Windows.Controls.TextBlock
    $auditHint.Name = 'lblAuditInUse'
    $auditHint.Text = ('In use: {0}' -f (Resolve-DhStorePath -Store AuditLog -ToolRoot $dhRoot -Pref $auditTxt.Text -Site $dhSite))
    $auditHint.FontSize = 11
    $auditHint.TextWrapping = 'Wrap'
    $auditHint.Margin = '0,4,0,0'
    $auditHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MahApps.Brushes.Gray1')
    [void]$grid.Children.Add($auditHint)
    $auditTxt.Add_TextChanged({
        $auditHint.Text = ('In use: {0}' -f (Resolve-DhStorePath -Store AuditLog -ToolRoot $dhRoot -Pref $auditTxt.Text -Site $dhSite))
    }.GetNewClosure())

    $auditBtn.Add_Click({
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Title = 'Deployment Audit Log Location'
        $dlg.Filter = 'JSONL Files (*.jsonl)|*.jsonl|All Files (*.*)|*.*'
        $inUse = Resolve-DhStorePath -Store AuditLog -ToolRoot $dhRoot -Pref $auditTxt.Text -Site $dhSite
        $dlg.FileName = Split-Path -Path $inUse -Leaf
        $dir = Split-Path -Path $inUse -Parent
        if ($dir) { $dlg.InitialDirectory = $dir }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $auditTxt.Text = $dlg.FileName
        }
    }.GetNewClosure())

    $lblRuns = New-Object System.Windows.Controls.TextBlock
    $lblRuns.Text = 'Ring Run-State Folder:'
    $lblRuns.FontSize = 12
    $lblRuns.FontWeight = 'Bold'
    $lblRuns.Margin = '0,14,0,4'
    [void]$grid.Children.Add($lblRuns)

    $runsRow = New-Object System.Windows.Controls.DockPanel
    $runsRow.LastChildFill = $true
    $runsBtn = New-Object System.Windows.Controls.Button
    $runsBtn.ToolTip = 'Pick the folder of the ring run files.'
    $runsBtn.Name = 'btnBrowseRingRuns'
    $runsBtn.Content = 'Browse...'
    $runsBtn.Margin = '8,0,0,0'
    [MahApps.Metro.Controls.ControlsHelper]::SetContentCharacterCasing($runsBtn, [System.Windows.Controls.CharacterCasing]::Normal)
    $runsBtn.SetResourceReference([System.Windows.Controls.Control]::StyleProperty, 'DialogButton')
    [System.Windows.Controls.DockPanel]::SetDock($runsBtn, 'Right')
    [void]$runsRow.Children.Add($runsBtn)
    $runsTxt = New-Object System.Windows.Controls.TextBox
    $runsTxt.Name = 'txtRingRuns'
    $runsTxt.ToolTip = 'Enter a UNC share for a team, or leave empty for the default path.'
    $runsTxt.Text = [string]$global:Prefs['RingRunStatePath']
    $runsTxt.FontSize = 11
    $runsTxt.FontFamily = 'Cascadia Code, Consolas, Courier New'
    $runsTxt.Height = 32
    $runsTxt.VerticalContentAlignment = 'Center'
    [void]$runsRow.Children.Add($runsTxt)
    [void]$grid.Children.Add($runsRow)

    $runsHint = New-Object System.Windows.Controls.TextBlock
    $runsHint.Name = 'lblRingRunsInUse'
    $runsHint.Text = ('In use: {0}' -f (Resolve-DhStorePath -Store RingRuns -ToolRoot $dhRoot -Pref $runsTxt.Text -Site $dhSite))
    $runsHint.FontSize = 11
    $runsHint.TextWrapping = 'Wrap'
    $runsHint.Margin = '0,4,0,0'
    $runsHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MahApps.Brushes.Gray1')
    [void]$grid.Children.Add($runsHint)
    $runsTxt.Add_TextChanged({
        $runsHint.Text = ('In use: {0}' -f (Resolve-DhStorePath -Store RingRuns -ToolRoot $dhRoot -Pref $runsTxt.Text -Site $dhSite))
    }.GetNewClosure())

    $runsBtn.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = 'Folder for ring run-state files'
        $inUse = Resolve-DhStorePath -Store RingRuns -ToolRoot $dhRoot -Pref $runsTxt.Text -Site $dhSite
        if (Test-Path -LiteralPath $inUse) { $dlg.SelectedPath = $inUse }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $runsTxt.Text = $dlg.SelectedPath
        }
    }.GetNewClosure())

    # Commit runs after factory returns; GetNewClosure needed for $auditTxt.
    # Script-scope effects ($script:DeploymentAuditLog write, Add-LogLine call)
    # routed through a plain local scriptblock per PS51-WPF-006 so they
    # resolve against main-script SessionState, not the stripped closure.
    $applyAuditPathChange = {
        param([string]$NewPath)
        $script:DeploymentAuditLog = $NewPath
        Add-LogLine -Message ('Audit log path updated: {0}' -f $NewPath)
    }
    $applyRingRunsPathChange = {
        param([string]$NewPath)
        $script:RingRunStatePath = $NewPath
        Add-LogLine -Message ('Ring run-state folder updated: {0}' -f $NewPath)
    }

    return @{
        Name    = 'Logging'
        Element = $grid
        Commit  = {
            # An empty box, the old default under the tool folder and the default of the site all mean the default place. Only a path of the user is saved.
            $newPath = ConvertTo-DhPathPref -Value $auditTxt.Text -LegacyPath (Get-DhLegacyStorePath -Store AuditLog -ToolRoot $dhRoot) -SitePath (Resolve-DhStorePath -Store AuditLog -ToolRoot $dhRoot -Pref '' -Site $dhSite)
            if ($newPath -ne [string]$global:Prefs['DeploymentAuditLogPath']) {
                $global:Prefs['DeploymentAuditLogPath'] = $newPath
                & $applyAuditPathChange -NewPath (Resolve-DhStorePath -Store AuditLog -ToolRoot $dhRoot -Pref $newPath -Site $dhSite -Create)
            }
            $newRuns = ConvertTo-DhPathPref -Value $runsTxt.Text -LegacyPath (Get-DhLegacyStorePath -Store RingRuns -ToolRoot $dhRoot) -SitePath (Resolve-DhStorePath -Store RingRuns -ToolRoot $dhRoot -Pref '' -Site $dhSite)
            if ($newRuns -ne [string]$global:Prefs['RingRunStatePath']) {
                $global:Prefs['RingRunStatePath'] = $newRuns
                & $applyRingRunsPathChange -NewPath (Resolve-DhStorePath -Store RingRuns -ToolRoot $dhRoot -Pref $newRuns -Site $dhSite)
            }
        }.GetNewClosure()
    }
}

function New-ImportsPanel {
    $root = New-Object System.Windows.Controls.StackPanel
    $hdr = New-Object System.Windows.Controls.TextBlock
    $hdr.Text = 'Imports'
    $hdr.FontSize = 18
    $hdr.FontWeight = 'SemiBold'
    $hdr.Margin = '0,0,0,12'
    [void]$root.Children.Add($hdr)

    $note = New-Object System.Windows.Controls.TextBlock
    $note.Text = 'Deployment Helper shows the tool, the site and the age of the plan from Update Planner and of the result of Check ConfigMgr. Data older than the limit is marked STALE. It is shown and not blocked.'
    $note.TextWrapping = 'Wrap'
    $note.FontSize = 12
    $note.Margin = '0,0,0,12'
    [void]$root.Children.Add($note)

    $row = New-Object System.Windows.Controls.StackPanel
    $row.Orientation = 'Horizontal'
    $lbl = New-Object System.Windows.Controls.TextBlock
    $lbl.Text = 'Mark Data as Stale After:'
    $lbl.FontSize = 14
    $lbl.FontWeight = 'Bold'
    $lbl.VerticalAlignment = 'Center'
    $lbl.Margin = '0,0,12,0'
    [void]$row.Children.Add($lbl)

    $txtValue = New-Object System.Windows.Controls.TextBox
    $txtValue.Name = 'txtStaleValue'
    $txtValue.Text = [string]$global:Prefs['HandoffStaleValue']
    $txtValue.Width = 70
    $txtValue.Height = 32
    $txtValue.FontSize = 12
    $txtValue.MaxLength = 4
    $txtValue.VerticalContentAlignment = 'Center'
    $txtValue.Margin = '0,0,8,0'
    $txtValue.ToolTip = 'A whole number from 1 to 9999.'
    [void]$row.Children.Add($txtValue)

    $cboUnit = New-Object System.Windows.Controls.ComboBox
    $cboUnit.Name = 'cboStaleUnit'
    $cboUnit.Width = 100
    $cboUnit.Height = 32
    $cboUnit.FontSize = 12
    $cboUnit.VerticalContentAlignment = 'Center'
    # The list shows Title Case entries. The preference keeps the lower case value, so a saved file still loads.
    foreach ($u in 'Hours', 'Days') { [void]$cboUnit.Items.Add($u) }
    $cboUnit.SelectedItem = $(if ([string]$global:Prefs['HandoffStaleUnit'] -eq 'hours') { 'Hours' } else { 'Days' })
    $cboUnit.ToolTip = 'The unit of the limit.'
    [void]$row.Children.Add($cboUnit)
    [void]$root.Children.Add($row)

    return @{
        Name    = 'Imports'
        Element = $root
        Commit  = {
            $n = 0
            if (-not [int]::TryParse($txtValue.Text.Trim(), [ref]$n) -or $n -lt 1 -or $n -gt 9999) {
                throw 'Imports: the stale limit must be a whole number from 1 to 9999.'
            }
            $global:Prefs['HandoffStaleValue'] = $n
            $global:Prefs['HandoffStaleUnit'] = ([string]$cboUnit.SelectedItem).ToLowerInvariant()
        }.GetNewClosure()
    }
}

function New-HistoryPanel {
    $grid = New-Object System.Windows.Controls.StackPanel
    $hdr = New-Object System.Windows.Controls.TextBlock
    $hdr.Text = 'Deployment History'
    $hdr.FontSize = 18
    $hdr.FontWeight = 'SemiBold'
    $hdr.Margin = '0,0,0,12'
    [void]$grid.Children.Add($hdr)

    $count = 0
    if (Test-Path -LiteralPath $script:DeploymentAuditLog) {
        try { $count = @(Get-DeploymentHistory -LogPath $script:DeploymentAuditLog).Count } catch {
            # An unreadable audit log shows a count of 0.
            $null = $_
        }
    }
    $info = New-Object System.Windows.Controls.TextBlock
    $info.Name = 'lblHistoryInfo'
    $info.Text = ('{0} record(s) in audit log.' -f $count)
    $info.FontSize = 12
    $info.Margin = '0,0,0,12'
    [void]$grid.Children.Add($info)

    $btnRow = New-Object System.Windows.Controls.StackPanel
    $btnRow.Orientation = 'Horizontal'

    $btnCsv = New-Object System.Windows.Controls.Button
    $btnCsv.ToolTip = 'Save the deployment records of the audit log to a CSV file.'
    $btnCsv.Name = 'btnExportCsv'
    $btnCsv.Content = 'Export CSV...'
    $btnCsv.MinWidth = 120
    $btnCsv.Margin = '0,0,8,0'
    [MahApps.Metro.Controls.ControlsHelper]::SetContentCharacterCasing($btnCsv, [System.Windows.Controls.CharacterCasing]::Normal)
    $btnCsv.SetResourceReference([System.Windows.Controls.Control]::StyleProperty, 'DialogButton')
    [void]$btnRow.Children.Add($btnCsv)

    $btnHtml = New-Object System.Windows.Controls.Button
    $btnHtml.ToolTip = 'Save the deployment records of the audit log to an HTML file.'
    $btnHtml.Name = 'btnExportHtml'
    $btnHtml.Content = 'Export HTML...'
    $btnHtml.MinWidth = 120
    [MahApps.Metro.Controls.ControlsHelper]::SetContentCharacterCasing($btnHtml, [System.Windows.Controls.CharacterCasing]::Normal)
    $btnHtml.SetResourceReference([System.Windows.Controls.Control]::StyleProperty, 'DialogButton')
    [void]$btnRow.Children.Add($btnHtml)

    [void]$grid.Children.Add($btnRow)

    # No .GetNewClosure() on these two handlers -- the body needs
    # $script:DeploymentAuditLog + $window (script scope) and calls
    # Show-ThemedMessage / Add-LogLine (script functions), and
    # GetNewClosure strips both. No factory-local captures are required
    # ($dlg / $records are declared inside the handler, module functions
    # Get-DeploymentHistory / Export-DeploymentHistoryCsv/Html resolve
    # via the module command table).
    $btnCsv.Add_Click({
        if (-not (Test-Path -LiteralPath $script:DeploymentAuditLog)) {
            [void](Show-ThemedMessage -Owner $window -Title 'Export' -Message 'No audit log exists yet.' -Buttons OK -Icon Info)
            return
        }
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Title = 'Export Audit Log as CSV'
        $dlg.Filter = 'CSV Files (*.csv)|*.csv'
        $dlg.FileName = ('deployment-history-{0}.csv' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $records = Get-DeploymentHistory -LogPath $script:DeploymentAuditLog
            Export-DeploymentHistoryCsv -Records $records -OutputPath $dlg.FileName
            Add-LogLine -Message ('Exported CSV: {0}' -f $dlg.FileName)
        }
    })

    $btnHtml.Add_Click({
        if (-not (Test-Path -LiteralPath $script:DeploymentAuditLog)) {
            [void](Show-ThemedMessage -Owner $window -Title 'Export' -Message 'No audit log exists yet.' -Buttons OK -Icon Info)
            return
        }
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Title = 'Export Audit Log as HTML'
        $dlg.Filter = 'HTML Files (*.html)|*.html'
        $dlg.FileName = ('deployment-history-{0}.html' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $records = Get-DeploymentHistory -LogPath $script:DeploymentAuditLog
            Export-DeploymentHistoryHtml -Records $records -OutputPath $dlg.FileName
            Add-LogLine -Message ('Exported HTML: {0}' -f $dlg.FileName)
        }
    })

    return @{
        Name    = 'History'
        Element = $grid
        Commit  = { }
    }
}

function New-TemplatesPanel {
    # Capture $window as a local var so .GetNewClosure()'d handlers inside
    # this factory can reach it. Script-scope variables ($window from
    # FindName) are stripped by GetNewClosure and evaluate to $null inside
    # the closure; local vars survive.
    $ownerWindow = $window

    $root = New-Object System.Windows.Controls.StackPanel
    $hdr = New-Object System.Windows.Controls.TextBlock
    $hdr.Text = 'Deployment Templates'
    $hdr.FontSize = 18
    $hdr.FontWeight = 'SemiBold'
    $hdr.Margin = '0,0,0,12'
    [void]$root.Children.Add($hdr)

    $templatesDir = Join-Path $PSScriptRoot 'Templates'
    if (-not (Test-Path -LiteralPath $templatesDir)) {
        New-Item -ItemType Directory -Path $templatesDir -Force | Out-Null
    }

    # Two-column: list + toolbar on the left, editor form on the right.
    $pane = New-Object System.Windows.Controls.Grid
    $pc1 = New-Object System.Windows.Controls.ColumnDefinition; $pc1.Width = '290'
    $pc2 = New-Object System.Windows.Controls.ColumnDefinition; $pc2.Width = '*'
    [void]$pane.ColumnDefinitions.Add($pc1)
    [void]$pane.ColumnDefinitions.Add($pc2)

    # -----------------------------------------------------------------------
    # LEFT: toolbar + list
    # -----------------------------------------------------------------------
    $left = New-Object System.Windows.Controls.DockPanel
    $left.LastChildFill = $true
    $left.Margin = '0,0,12,0'
    [System.Windows.Controls.Grid]::SetColumn($left, 0)

    $tb = New-Object System.Windows.Controls.StackPanel
    $tb.Orientation = 'Horizontal'
    $tb.Margin = '0,0,0,6'
    [System.Windows.Controls.DockPanel]::SetDock($tb, 'Top')

    $btnNew = New-Object System.Windows.Controls.Button
    $btnNew.ToolTip = 'Clear the form to make a new deployment template.'
    $btnNew.Name = 'btnNew'
    $btnNew.Content = 'New'; $btnNew.Margin = '0,0,4,0'
    [MahApps.Metro.Controls.ControlsHelper]::SetContentCharacterCasing($btnNew, [System.Windows.Controls.CharacterCasing]::Normal)
    $btnNew.SetResourceReference([System.Windows.Controls.Control]::StyleProperty, 'DialogButton')
    [void]$tb.Children.Add($btnNew)

    $btnDup = New-Object System.Windows.Controls.Button
    $btnDup.ToolTip = 'Copy the selected deployment template.'
    $btnDup.Name = 'btnDup'
    $btnDup.Content = 'Duplicate'; $btnDup.Margin = '0,0,4,0'
    [MahApps.Metro.Controls.ControlsHelper]::SetContentCharacterCasing($btnDup, [System.Windows.Controls.CharacterCasing]::Normal)
    $btnDup.SetResourceReference([System.Windows.Controls.Control]::StyleProperty, 'DialogButton')
    [void]$tb.Children.Add($btnDup)

    $btnDel = New-Object System.Windows.Controls.Button
    $btnDel.ToolTip = 'Delete the file of the selected deployment template.'
    $btnDel.Name = 'btnDelete'
    $btnDel.Content = 'Delete'
    [MahApps.Metro.Controls.ControlsHelper]::SetContentCharacterCasing($btnDel, [System.Windows.Controls.CharacterCasing]::Normal)
    $btnDel.SetResourceReference([System.Windows.Controls.Control]::StyleProperty, 'DialogButton')
    [void]$tb.Children.Add($btnDel)

    [void]$left.Children.Add($tb)

    $list = New-Object System.Windows.Controls.ListBox
    $list.ToolTip = 'The saved deployment templates; select one to edit it.'
    $list.Name = 'lstTemplates'
    $list.FontSize = 12
    $list.BorderThickness = '1'
    $list.SetResourceReference([System.Windows.Controls.Control]::BorderBrushProperty, 'MahApps.Brushes.Gray8')
    [void]$left.Children.Add($list)
    [void]$pane.Children.Add($left)

    # -----------------------------------------------------------------------
    # RIGHT: editor form
    # -----------------------------------------------------------------------
    $form = New-Object System.Windows.Controls.Grid
    [System.Windows.Controls.Grid]::SetColumn($form, 1)
    $fc1 = New-Object System.Windows.Controls.ColumnDefinition; $fc1.Width = '140'
    $fc2 = New-Object System.Windows.Controls.ColumnDefinition; $fc2.Width = '*'
    $fc3 = New-Object System.Windows.Controls.ColumnDefinition; $fc3.Width = 'Auto'
    [void]$form.ColumnDefinitions.Add($fc1)
    [void]$form.ColumnDefinitions.Add($fc2)
    [void]$form.ColumnDefinitions.Add($fc3)
    0..8 | ForEach-Object {
        $rd = New-Object System.Windows.Controls.RowDefinition
        $rd.Height = 'Auto'
        [void]$form.RowDefinitions.Add($rd)
    }

    # Row 0: Name
    $lblName = New-Object System.Windows.Controls.TextBlock
    $lblName.Text = 'Name:'; $lblName.FontWeight = 'Bold'; $lblName.FontSize = 12; $lblName.VerticalAlignment = 'Center'; $lblName.Margin = '0,4,8,4'
    [System.Windows.Controls.Grid]::SetRow($lblName, 0); [System.Windows.Controls.Grid]::SetColumn($lblName, 0)
    [void]$form.Children.Add($lblName)
    $txtName = New-Object System.Windows.Controls.TextBox
    $txtName.ToolTip = 'The name of the deployment template.'
    $txtName.Name = 'txtName'
    $txtName.FontSize = 12; $txtName.Height = 32; $txtName.VerticalContentAlignment = 'Center'; $txtName.Margin = '0,4,0,4'
    [MahApps.Metro.Controls.TextBoxHelper]::SetWatermark($txtName, 'For example, Workstations - Pilot (Available)')
    [System.Windows.Controls.Grid]::SetRow($txtName, 0); [System.Windows.Controls.Grid]::SetColumn($txtName, 1); [System.Windows.Controls.Grid]::SetColumnSpan($txtName, 2)
    [void]$form.Children.Add($txtName)

    # Row 1: Target collection
    $lblColl = New-Object System.Windows.Controls.TextBlock
    $lblColl.Text = 'Target Collection:'; $lblColl.FontWeight = 'Bold'; $lblColl.FontSize = 12; $lblColl.VerticalAlignment = 'Center'; $lblColl.Margin = '0,4,8,4'
    [System.Windows.Controls.Grid]::SetRow($lblColl, 1); [System.Windows.Controls.Grid]::SetColumn($lblColl, 0)
    [void]$form.Children.Add($lblColl)
    $txtColl = New-Object System.Windows.Controls.TextBox
    $txtColl.ToolTip = 'The device collection that the template fills in on the deployment form.'
    $txtColl.Name = 'txtColl'
    $txtColl.FontSize = 12; $txtColl.Height = 32; $txtColl.VerticalContentAlignment = 'Center'; $txtColl.Margin = '0,4,0,4'
    [MahApps.Metro.Controls.TextBoxHelper]::SetWatermark($txtColl, 'Device collection name')
    [System.Windows.Controls.Grid]::SetRow($txtColl, 1); [System.Windows.Controls.Grid]::SetColumn($txtColl, 1)
    [void]$form.Children.Add($txtColl)
    $btnBrowseColl = New-Object System.Windows.Controls.Button
    $btnBrowseColl.ToolTip = 'Pick the device collection from the site.'
    $btnBrowseColl.Name = 'btnBrowseColl'
    $btnBrowseColl.Content = 'Browse...'; $btnBrowseColl.Margin = '8,4,0,4'
    [MahApps.Metro.Controls.ControlsHelper]::SetContentCharacterCasing($btnBrowseColl, [System.Windows.Controls.CharacterCasing]::Normal)
    $btnBrowseColl.SetResourceReference([System.Windows.Controls.Control]::StyleProperty, 'DialogButton')
    [System.Windows.Controls.Grid]::SetRow($btnBrowseColl, 1); [System.Windows.Controls.Grid]::SetColumn($btnBrowseColl, 2)
    [void]$form.Children.Add($btnBrowseColl)

    # Row 2: Purpose
    $lblPurp = New-Object System.Windows.Controls.TextBlock
    $lblPurp.Text = 'Purpose:'; $lblPurp.FontWeight = 'Bold'; $lblPurp.FontSize = 12; $lblPurp.VerticalAlignment = 'Center'; $lblPurp.Margin = '0,4,8,4'
    [System.Windows.Controls.Grid]::SetRow($lblPurp, 2); [System.Windows.Controls.Grid]::SetColumn($lblPurp, 0)
    [void]$form.Children.Add($lblPurp)
    $pnlPurp = New-Object System.Windows.Controls.StackPanel
    $pnlPurp.Orientation = 'Horizontal'; $pnlPurp.Margin = '0,4,0,4'
    $rAvail = New-Object System.Windows.Controls.RadioButton
    $rAvail.ToolTip = 'Users can install the deployment from Software Center.'
    $rAvail.Name = 'rAvail'
    $rAvail.Content = 'Available'; $rAvail.GroupName = 'TplPurpose'; $rAvail.IsChecked = $true
    $rAvail.FontSize = 12; $rAvail.VerticalAlignment = 'Center'; $rAvail.Margin = '0,0,16,0'
    [void]$pnlPurp.Children.Add($rAvail)
    $rReq = New-Object System.Windows.Controls.RadioButton
    $rReq.ToolTip = 'ConfigMgr installs the deployment by the deadline.'
    $rReq.Name = 'rReq'
    $rReq.Content = 'Required'; $rReq.GroupName = 'TplPurpose'
    $rReq.FontSize = 12; $rReq.VerticalAlignment = 'Center'
    [void]$pnlPurp.Children.Add($rReq)
    [System.Windows.Controls.Grid]::SetRow($pnlPurp, 2); [System.Windows.Controls.Grid]::SetColumn($pnlPurp, 1); [System.Windows.Controls.Grid]::SetColumnSpan($pnlPurp, 2)
    [void]$form.Children.Add($pnlPurp)

    # Row 3: Notification
    $lblNot = New-Object System.Windows.Controls.TextBlock
    $lblNot.Text = 'Notification:'; $lblNot.FontWeight = 'Bold'; $lblNot.FontSize = 12; $lblNot.VerticalAlignment = 'Center'; $lblNot.Margin = '0,4,8,4'
    [System.Windows.Controls.Grid]::SetRow($lblNot, 3); [System.Windows.Controls.Grid]::SetColumn($lblNot, 0)
    [void]$form.Children.Add($lblNot)
    $cboNot = New-Object System.Windows.Controls.ComboBox
    $cboNot.ToolTip = 'What users see on the device for the deployment.'
    $cboNot.Name = 'cboNot'
    $cboNot.FontSize = 12; $cboNot.Height = 32; $cboNot.VerticalContentAlignment = 'Center'; $cboNot.Margin = '0,4,0,4'
    foreach ($n in @(
        @{C='Display All'; T='DisplayAll'},
        @{C='Display in Software Center Only'; T='DisplaySoftwareCenterOnly'},
        @{C='Hide All'; T='HideAll'}
    )) {
        $item = New-Object System.Windows.Controls.ComboBoxItem
        $item.Content = $n.C; $item.Tag = $n.T
        [void]$cboNot.Items.Add($item)
    }
    $cboNot.SelectedIndex = 0
    [System.Windows.Controls.Grid]::SetRow($cboNot, 3); [System.Windows.Controls.Grid]::SetColumn($cboNot, 1); [System.Windows.Controls.Grid]::SetColumnSpan($cboNot, 2)
    [void]$form.Children.Add($cboNot)

    # Row 4: Time basis
    $lblTime = New-Object System.Windows.Controls.TextBlock
    $lblTime.Text = 'Time Basis:'; $lblTime.FontWeight = 'Bold'; $lblTime.FontSize = 12; $lblTime.VerticalAlignment = 'Center'; $lblTime.Margin = '0,4,8,4'
    [System.Windows.Controls.Grid]::SetRow($lblTime, 4); [System.Windows.Controls.Grid]::SetColumn($lblTime, 0)
    [void]$form.Children.Add($lblTime)
    $pnlTime = New-Object System.Windows.Controls.StackPanel
    $pnlTime.Orientation = 'Horizontal'; $pnlTime.Margin = '0,4,0,4'
    $rLocal = New-Object System.Windows.Controls.RadioButton
    $rLocal.ToolTip = 'The deployment times use the local time of each device.'
    $rLocal.Name = 'rLocal'
    $rLocal.Content = 'Local Time'; $rLocal.GroupName = 'TplTime'; $rLocal.IsChecked = $true
    $rLocal.FontSize = 12; $rLocal.VerticalAlignment = 'Center'; $rLocal.Margin = '0,0,16,0'
    [void]$pnlTime.Children.Add($rLocal)
    $rUtc = New-Object System.Windows.Controls.RadioButton
    $rUtc.ToolTip = 'The deployment times are in UTC for every device.'
    $rUtc.Name = 'rUtc'
    $rUtc.Content = 'UTC'; $rUtc.GroupName = 'TplTime'
    $rUtc.FontSize = 12; $rUtc.VerticalAlignment = 'Center'
    [void]$pnlTime.Children.Add($rUtc)
    [System.Windows.Controls.Grid]::SetRow($pnlTime, 4); [System.Windows.Controls.Grid]::SetColumn($pnlTime, 1); [System.Windows.Controls.Grid]::SetColumnSpan($pnlTime, 2)
    [void]$form.Children.Add($pnlTime)

    # Row 5: Deadline offset hours
    $lblDead = New-Object System.Windows.Controls.TextBlock
    $lblDead.Text = 'Deadline Offset (Hours):'; $lblDead.FontWeight = 'Bold'; $lblDead.FontSize = 12; $lblDead.VerticalAlignment = 'Center'; $lblDead.Margin = '0,4,8,4'
    [System.Windows.Controls.Grid]::SetRow($lblDead, 5); [System.Windows.Controls.Grid]::SetColumn($lblDead, 0)
    [void]$form.Children.Add($lblDead)
    $txtDead = New-Object System.Windows.Controls.TextBox
    $txtDead.ToolTip = 'Hours from the available time to the deadline, or 0 to leave the deadline unchanged.'
    $txtDead.Name = 'txtDead'
    $txtDead.FontSize = 12; $txtDead.Height = 32; $txtDead.VerticalContentAlignment = 'Center'; $txtDead.Margin = '0,4,0,4'
    $txtDead.Width = 80; $txtDead.HorizontalAlignment = 'Left'; $txtDead.Text = '0'
    [System.Windows.Controls.Grid]::SetRow($txtDead, 5); [System.Windows.Controls.Grid]::SetColumn($txtDead, 1)
    [void]$form.Children.Add($txtDead)

    # Row 6: Checkboxes (WrapPanel so they flow on narrow editors)
    $chkPane = New-Object System.Windows.Controls.WrapPanel
    $chkPane.Margin = '0,6,0,0'
    $chkOverride = New-Object System.Windows.Controls.CheckBox; $chkOverride.Name = 'chkOverride'; $chkOverride.Content = 'Override Maintenance Window'; $chkOverride.FontSize = 12; $chkOverride.Margin = '0,0,12,6'; [void]$chkPane.Children.Add($chkOverride); $chkOverride.ToolTip = 'Let the installation run outside maintenance windows.'
    $chkReboot   = New-Object System.Windows.Controls.CheckBox; $chkReboot.Name = 'chkReboot';     $chkReboot.Content   = 'Allow Restart Outside Maintenance Window'; $chkReboot.FontSize   = 12; $chkReboot.Margin   = '0,0,12,6'; [void]$chkPane.Children.Add($chkReboot); $chkReboot.ToolTip = 'Let the device restart outside maintenance windows.'
    $chkMetered  = New-Object System.Windows.Controls.CheckBox; $chkMetered.Name = 'chkMetered';   $chkMetered.Content  = 'Allow Download on Metered Network'; $chkMetered.FontSize  = 12; $chkMetered.Margin  = '0,0,12,6'; [void]$chkPane.Children.Add($chkMetered); $chkMetered.ToolTip = 'Let clients download the content on a metered network connection.'
    $chkMsUpd    = New-Object System.Windows.Controls.CheckBox; $chkMsUpd.Name = 'chkMsUpd';       $chkMsUpd.Content    = 'Fall Back to Microsoft Update'; $chkMsUpd.FontSize    = 12; $chkMsUpd.Margin    = '0,0,12,6'; [void]$chkPane.Children.Add($chkMsUpd); $chkMsUpd.ToolTip = 'Software update groups: let clients download updates from Microsoft Update.'
    $chkBoundary = New-Object System.Windows.Controls.CheckBox; $chkBoundary.Name = 'chkBoundary'; $chkBoundary.Content = 'Allow Fallback to Neighbor Boundary Groups'; $chkBoundary.FontSize = 12; $chkBoundary.Margin = '0,0,12,6'; $chkBoundary.IsChecked = $true; [void]$chkPane.Children.Add($chkBoundary); $chkBoundary.ToolTip = 'Software update groups: let clients use neighbor boundary group distribution points.'
    $chkFull     = New-Object System.Windows.Controls.CheckBox; $chkFull.Name = 'chkFull';         $chkFull.Content     = 'Require Post-Reboot Full Scan'; $chkFull.FontSize     = 12; $chkFull.Margin     = '0,0,12,6'; $chkFull.IsChecked = $true; [void]$chkPane.Children.Add($chkFull); $chkFull.ToolTip = 'Software update groups: scan again after the restart.'
    [System.Windows.Controls.Grid]::SetRow($chkPane, 6); [System.Windows.Controls.Grid]::SetColumn($chkPane, 0); [System.Windows.Controls.Grid]::SetColumnSpan($chkPane, 3)
    [void]$form.Children.Add($chkPane)

    # Row 7: Save button
    $btnSave = New-Object System.Windows.Controls.Button
    $btnSave.ToolTip = 'Save the form as a deployment template file.'
    $btnSave.Name = 'btnSave'
    $btnSave.Content = 'Save Template'; $btnSave.MinWidth = 130
    $btnSave.HorizontalAlignment = 'Left'; $btnSave.Margin = '0,12,0,0'
    [MahApps.Metro.Controls.ControlsHelper]::SetContentCharacterCasing($btnSave, [System.Windows.Controls.CharacterCasing]::Normal)
    $btnSave.SetResourceReference([System.Windows.Controls.Control]::StyleProperty, 'DialogAccentButton')
    [System.Windows.Controls.Grid]::SetRow($btnSave, 7); [System.Windows.Controls.Grid]::SetColumn($btnSave, 0); [System.Windows.Controls.Grid]::SetColumnSpan($btnSave, 3)
    [void]$form.Children.Add($btnSave)

    # Row 8: Status
    $lblStatus = New-Object System.Windows.Controls.TextBlock
    $lblStatus.Name = 'lblTemplatesStatus'
    $lblStatus.FontSize = 11; $lblStatus.Margin = '0,8,0,0'; $lblStatus.TextWrapping = 'Wrap'
    $lblStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MahApps.Brushes.Gray1')
    [System.Windows.Controls.Grid]::SetRow($lblStatus, 8); [System.Windows.Controls.Grid]::SetColumn($lblStatus, 0); [System.Windows.Controls.Grid]::SetColumnSpan($lblStatus, 3)
    [void]$form.Children.Add($lblStatus)

    [void]$pane.Children.Add($form)
    [void]$root.Children.Add($pane)

    # -----------------------------------------------------------------------
    # Local state (per-panel instance) -- captured by handler closures
    # -----------------------------------------------------------------------
    # Holds @{Name; FilePath; Data} entries in the same order as $list.Items.
    $state = @{ Items = New-Object System.Collections.ArrayList }

    # -----------------------------------------------------------------------
    # Helper scriptblocks (LOCAL variables -- NOT $script:).
    #
    # Two scope-strip rules at play:
    #   1. .GetNewClosure() on a WPF handler (invoked via InvokeAsDelegateHelper)
    #      strips script-scope function lookup AND $script: variable access.
    #   2. A scriptblock defined as a LOCAL variable in this factory carries
    #      the factory's SessionState (script scope). Invoking it via `&`
    #      from inside a GetNewClosure'd handler runs the body in its OWN
    #      SessionState -- so script functions and $script: vars resolve
    #      correctly from within the helper body.
    #
    # Therefore: anything a handler needs to call that lives outside the
    # local factory scope (script functions like Show-ThemedMessage, or
    # $script: vars like $script:RefreshApplyTemplateCombo) gets a local
    # helper defined here, and the handler calls `& $helper`.
    #
    # The helpers below (sanitize/refreshList/loadEditor/harvestConfig) use
    # .GetNewClosure() because they reference the local control refs
    # ($txtName, $list, etc.) created in this factory. The "call out to
    # script scope" helpers (showThemed, showCollectionBrowse, connectIfNeeded,
    # refreshMainCombo) are PLAIN (no GetNewClosure) so they keep their
    # factory SessionState and can resolve script-scope callees.
    # -----------------------------------------------------------------------
    $showThemed = {
        param(
            [Parameter(Mandatory)]$Owner,
            [Parameter(Mandatory)][string]$Title,
            [Parameter(Mandatory)][string]$Message,
            [ValidateSet('OK','OKCancel','YesNo')][string]$Buttons = 'OK',
            [ValidateSet('None','Info','Warn','Error','Question')][string]$Icon = 'None'
        )
        Show-ThemedMessage -Owner $Owner -Title $Title -Message $Message -Buttons $Buttons -Icon $Icon
    }

    $showCollectionBrowse = {
        param([Parameter(Mandatory)]$Owner, [switch]$Force)
        Show-CollectionBrowse -Owner $Owner -Force:$Force
    }

    $connectIfNeeded  = { Connect-IfNeeded }
    $refreshMainCombo = {
        if ($null -ne $script:RefreshApplyTemplateCombo) { & $script:RefreshApplyTemplateCombo }
    }

    $sanitize = {
        param($name)
        $s = ($name -replace '[\\/:*?"<>|]', '_').Trim()
        if ([string]::IsNullOrWhiteSpace($s)) { $s = 'Untitled' }
        return $s
    }.GetNewClosure()

    $refreshList = {
        $list.Items.Clear()
        $state.Items.Clear() | Out-Null
        if (Test-Path -LiteralPath $templatesDir) {
            $files = @(Get-ChildItem -LiteralPath $templatesDir -Filter '*.json' -ErrorAction SilentlyContinue | Sort-Object Name)
            foreach ($f in $files) {
                try {
                    $data = (Read-DhBoundedText -Path $f.FullName) | ConvertFrom-Json
                    $name = if ($data.Name) { [string]$data.Name } else { [System.IO.Path]::GetFileNameWithoutExtension($f.Name) }
                    $state.Items.Add(@{ Name = $name; FilePath = $f.FullName; Data = $data }) | Out-Null
                    [void]$list.Items.Add($name)
                } catch {
                    Write-Log ('Skipping unreadable template ' + $f.Name + ': ' + $_) -Level WARN
                }
            }
        }
        $lblStatus.Text = ('{0} template(s) in ' + $templatesDir) -f $state.Items.Count
    }.GetNewClosure()

    $loadEditor = {
        param($data)
        $txtName.Text  = [string]$data.Name
        $txtColl.Text  = [string]$data.TargetCollectionName
        if (([string]$data.DeployPurpose) -eq 'Required') { $rReq.IsChecked = $true } else { $rAvail.IsChecked = $true }
        $target = [string]$data.UserNotification
        $sel = 0
        for ($i = 0; $i -lt $cboNot.Items.Count; $i++) {
            if ([string]$cboNot.Items[$i].Tag -eq $target) { $sel = $i; break }
        }
        $cboNot.SelectedIndex = $sel
        if (([string]$data.TimeBasedOn) -eq 'UTC') { $rUtc.IsChecked = $true } else { $rLocal.IsChecked = $true }
        $txtDead.Text = [string]$(if ($null -ne $data.DefaultDeadlineOffsetHours) { $data.DefaultDeadlineOffsetHours } else { 0 })
        $chkOverride.IsChecked = [bool]$data.OverrideServiceWindow
        $chkReboot.IsChecked   = [bool]$data.RebootOutsideServiceWindow
        $chkMetered.IsChecked  = [bool]$data.AllowMeteredConnection
        $chkBoundary.IsChecked = if ($null -ne $data.AllowBoundaryFallback) { [bool]$data.AllowBoundaryFallback } else { $true }
        $chkMsUpd.IsChecked    = [bool]$data.AllowMicrosoftUpdate
        $chkFull.IsChecked     = if ($null -ne $data.RequirePostRebootFullScan) { [bool]$data.RequirePostRebootFullScan } else { $true }
    }.GetNewClosure()

    $harvestConfig = {
        $purpose   = if ($rReq.IsChecked) { 'Required' } else { 'Available' }
        $timeBasis = if ($rUtc.IsChecked) { 'UTC' } else { 'LocalTime' }
        $notif     = 'DisplayAll'
        if ($cboNot.SelectedItem -and $cboNot.SelectedItem.Tag) { $notif = [string]$cboNot.SelectedItem.Tag }
        $hours = 0
        [int]::TryParse($txtDead.Text.Trim(), [ref]$hours) | Out-Null
        return @{
            TargetCollectionName       = $txtColl.Text.Trim()
            TargetCollectionID         = ''
            DeployPurpose              = $purpose
            UserNotification           = $notif
            TimeBasedOn                = $timeBasis
            OverrideServiceWindow      = [bool]$chkOverride.IsChecked
            RebootOutsideServiceWindow = [bool]$chkReboot.IsChecked
            AllowMeteredConnection     = [bool]$chkMetered.IsChecked
            AllowBoundaryFallback      = [bool]$chkBoundary.IsChecked
            AllowMicrosoftUpdate       = [bool]$chkMsUpd.IsChecked
            RequirePostRebootFullScan  = [bool]$chkFull.IsChecked
            DefaultDeadlineOffsetHours = $hours
        }
    }.GetNewClosure()

    # -----------------------------------------------------------------------
    # Handlers
    # -----------------------------------------------------------------------
    $list.Add_SelectionChanged({
        if ($list.SelectedIndex -lt 0) { return }
        $t = $state.Items[$list.SelectedIndex]
        if ($t) { & $loadEditor $t.Data }
    }.GetNewClosure())

    $btnBrowseColl.Add_Click({
        if (-not (& $connectIfNeeded)) { return }
        $reload = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift) -ne 0
        $picked = & $showCollectionBrowse -Owner $ownerWindow -Force:$reload
        if ($picked) { $txtColl.Text = $picked }
    }.GetNewClosure())

    $btnNew.Add_Click({
        $defaults = [pscustomobject]@{
            Name = 'New Template'
            TargetCollectionName = ''
            TargetCollectionID = ''
            DeployPurpose = 'Available'
            UserNotification = 'DisplayAll'
            TimeBasedOn = 'LocalTime'
            OverrideServiceWindow = $false
            RebootOutsideServiceWindow = $false
            AllowMeteredConnection = $false
            AllowBoundaryFallback = $true
            AllowMicrosoftUpdate = $false
            RequirePostRebootFullScan = $true
            DefaultDeadlineOffsetHours = 0
        }
        $list.SelectedIndex = -1
        & $loadEditor $defaults
        $txtName.Focus() | Out-Null
        $txtName.SelectAll()
        $lblStatus.Text = 'New template. Edit the fields, then select Save Template.'
    }.GetNewClosure())

    $btnDup.Add_Click({
        if ($list.SelectedIndex -lt 0) { return }
        $t = $state.Items[$list.SelectedIndex]
        if (-not $t) { return }
        # Build a copy of the data object with a renamed Name
        $copy = [pscustomobject]@{}
        foreach ($p in $t.Data.PSObject.Properties) {
            Add-Member -InputObject $copy -NotePropertyName $p.Name -NotePropertyValue $p.Value
        }
        $copy.Name = ($t.Name + ' (copy)')
        $list.SelectedIndex = -1
        & $loadEditor $copy
        $txtName.Focus() | Out-Null
        $lblStatus.Text = 'Duplicate template. Rename it, then select Save Template.'
    }.GetNewClosure())

    $btnDel.Add_Click({
        if ($list.SelectedIndex -lt 0) { return }
        $t = $state.Items[$list.SelectedIndex]
        if (-not $t) { return }
        $ans = & $showThemed -Owner $ownerWindow -Title 'Delete Template' `
            -Message ("Delete template '{0}'?" -f $t.Name) -Buttons YesNo -Icon Question
        if ($ans -ne 'Yes') { return }
        try {
            Remove-DeploymentTemplate -TemplatePath $t.FilePath
            Write-Log ('Template deleted: ' + $t.Name)
            & $refreshList
            & $refreshMainCombo
        } catch {
            [void](& $showThemed -Owner $ownerWindow -Title 'Delete Failed' -Message (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The template could not be deleted. See the log file.') -Buttons OK -Icon Error)
        }
    }.GetNewClosure())

    $btnSave.Add_Click({
        $name = $txtName.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($name)) {
            [void](& $showThemed -Owner $ownerWindow -Title 'Save Template' -Message 'Template name cannot be empty.' -Buttons OK -Icon Warn)
            return
        }
        $config   = & $harvestConfig
        $fileBase = & $sanitize $name
        $filePath = Join-Path $templatesDir ($fileBase + '.json')

        # On rename: sanitized name produces a new filename, so the old file stays
        # behind if we don't prune it. Only prune when the user had a previous
        # file loaded and the target path differs.
        if ($list.SelectedIndex -ge 0) {
            $cur = $state.Items[$list.SelectedIndex]
            if ($cur -and $cur.FilePath -and ($cur.FilePath -ne $filePath) -and (Test-Path -LiteralPath $cur.FilePath)) {
                Remove-Item -LiteralPath $cur.FilePath -Force
            }
        }

        try {
            Save-DeploymentTemplate -TemplatePath $filePath -TemplateName $name -Config $config
            Write-Log ('Template saved: ' + $name)
            & $refreshList
            for ($i = 0; $i -lt $list.Items.Count; $i++) {
                if ([string]$list.Items[$i] -eq $name) { $list.SelectedIndex = $i; break }
            }
            & $refreshMainCombo
        } catch {
            [void](& $showThemed -Owner $ownerWindow -Title 'Save Failed' -Message (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The template could not be saved. See the log file.') -Buttons OK -Icon Error)
        }
    }.GetNewClosure())

    # Initial populate
    & $refreshList

    return @{
        Name    = 'Templates'
        Element = $root
        Commit  = { }
    }
}

function New-AboutPanel {
    $grid = New-Object System.Windows.Controls.StackPanel
    $hdr = New-Object System.Windows.Controls.TextBlock
    $hdr.Text = 'About'
    $hdr.FontSize = 18
    $hdr.FontWeight = 'SemiBold'
    $hdr.Margin = '0,0,0,12'
    [void]$grid.Children.Add($hdr)

    $title = New-Object System.Windows.Controls.TextBlock
    $title.Text = 'Deployment Helper'
    $title.FontSize = 20
    $title.FontWeight = 'SemiBold'
    $title.Margin = '0,0,0,4'
    [void]$grid.Children.Add($title)

    $ver = New-Object System.Windows.Controls.TextBlock
    $ver.Text = 'Version ' + $script:AppVersion
    $ver.FontSize = 12
    $ver.Margin = '0,0,0,12'
    [void]$grid.Children.Add($ver)

    $desc = New-Object System.Windows.Controls.TextBlock
    $desc.Text = 'Safe Configuration Manager deployment for Apps, Packages, Task Sequences, and Software Update Groups with 5-check validation, ring deployments, and audit logging.'
    $desc.FontSize = 12
    $desc.TextWrapping = 'Wrap'
    $desc.Margin = '0,0,0,12'
    [void]$grid.Children.Add($desc)

    foreach ($line in @('Author: jasonulbright', 'License: MIT', 'Repo: https://github.com/jasonulbright/deployment-helper')) {
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = $line
        $tb.FontSize = 11
        $tb.Margin = '0,0,0,4'
        [void]$grid.Children.Add($tb)
    }

    return @{
        Name    = 'About'
        Element = $grid
        Commit  = { }
    }
}

function Show-OptionsDialog {
    param(
        [Parameter(Mandatory)]$Owner,
        [string]$InitialSection = 'Connection'
    )

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Options"
    Width="1000" Height="620"
    MinWidth="900" MinHeight="520"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    ShowIconOnTitleBar="False"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <Grid>
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="210"/>
            <ColumnDefinition Width="1"/>
            <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <Grid.RowDefinitions>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <ListBox Grid.Column="0" Grid.Row="0" x:Name="lstNav" BorderThickness="0" Padding="0,8,0,0" ToolTip="The groups of settings, where you select one to show it.">
            <ListBox.ItemContainerStyle>
                <Style TargetType="ListBoxItem" BasedOn="{StaticResource {x:Type ListBoxItem}}">
                    <Setter Property="Padding" Value="16,10,16,10"/>
                    <Setter Property="FontSize" Value="13"/>
                </Style>
            </ListBox.ItemContainerStyle>
        </ListBox>

        <Border Grid.Column="1" Grid.Row="0" Background="{DynamicResource MahApps.Brushes.Gray8}"/>

        <ScrollViewer Grid.Column="2" Grid.Row="0" VerticalScrollBarVisibility="Auto">
            <ContentControl x:Name="contentArea" Margin="20,18,20,18"/>
        </ScrollViewer>

        <Border Grid.Column="0" Grid.ColumnSpan="3" Grid.Row="1"
                BorderBrush="{DynamicResource MahApps.Brushes.Gray8}" BorderThickness="0,1,0,0">
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="20,12,20,12">
                <Button x:Name="btnOK"     Content="OK" IsDefault="True"
                        Style="{StaticResource DialogAccentButton}"
                        ToolTip="Save the options and close the dialog."/>
                <Button x:Name="btnCancel" Content="Cancel" Margin="0" IsCancel="True"
                        Style="{StaticResource DialogButton}"
                        ToolTip="Close the dialog without applying pending option edits."/>
            </StackPanel>
        </Border>
    </Grid>
</Controls:MetroWindow>
'@

    [xml]$xml = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader = New-Object System.Xml.XmlNodeReader $xml
    $dlg    = [System.Windows.Markup.XamlReader]::Load($reader)
    Install-TitleBarDragFallback -Window $dlg

    $dlg.Owner = $Owner
    Set-DialogTheme -Dialog $dlg

    $lstNav      = $dlg.FindName('lstNav')
    $contentArea = $dlg.FindName('contentArea')
    $btnOK       = $dlg.FindName('btnOK')
    $btnCancel   = $dlg.FindName('btnCancel')

    $panels = @(
        (New-ConnectionPanel),
        (New-LoggingPanel),
        (New-ImportsPanel),
        (New-HistoryPanel),
        (New-TemplatesPanel),
        (New-AboutPanel)
    )

    foreach ($p in $panels) { [void]$lstNav.Items.Add($p.Name) }

    # No .GetNewClosure() on these handlers: Show-OptionsDialog is still
    # blocked on $dlg.ShowDialog() when they fire, so $panels / $contentArea /
    # $dlg / $btnOK reach lexical parent scope naturally -- AND so do the
    # script-level helpers (Save-DhPreferences, Show-ThemedMessage) that
    # these handlers call. GetNewClosure would strip script-function lookup
    # via ScriptBlock.InvokeAsDelegateHelper, same pattern as the Session 7
    # main-window Loaded fix.
    $lstNav.Add_SelectionChanged({
        $idx = $lstNav.SelectedIndex
        if ($idx -ge 0 -and $idx -lt $panels.Count) {
            $contentArea.Content = $panels[$idx].Element
        }
    })

    $initialIdx = 0
    for ($i = 0; $i -lt $panels.Count; $i++) {
        if ($panels[$i].Name -eq $InitialSection) { $initialIdx = $i; break }
    }
    $lstNav.SelectedIndex = $initialIdx

    $script:OptionsDlgResult = $false
    $btnOK.Add_Click({
        try {
            foreach ($p in $panels) { if ($p.Commit) { & $p.Commit } }
            Save-DhPreferences -Prefs $global:Prefs
            $script:OptionsDlgResult = $true
            $dlg.Close()
        } catch {
            [void](Show-ThemedMessage -Owner $dlg -Title 'Save Failed' -Message ('The options could not be saved: {0}' -f (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'See the log file.')) -Buttons OK -Icon Error)
        }
    })

    $btnCancel.Add_Click({ $dlg.Close() })

    [void]$dlg.ShowDialog()

    if ($script:OptionsDlgResult) {
        Add-LogLine -Message 'Options saved.'
    }
}

# =============================================================================
# Deployment type switcher
# =============================================================================
$script:SetCurrentType = {
    param([string]$Type)

    $script:CurrentType = $Type
    $formPane.Visibility         = [System.Windows.Visibility]::Visible
    $ringPane.Visibility         = [System.Windows.Visibility]::Collapsed
    $rolloutPane.Visibility      = [System.Windows.Visibility]::Collapsed
    $pnlApplyTemplate.Visibility = [System.Windows.Visibility]::Visible
    $btnFailedDevices.Visibility = if ($Type -eq 'Apps') { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $meta = $script:TypeMeta[$Type]
    $txtModuleHeader.Text    = $meta.Header
    $txtModuleSubheader.Text = $meta.Subheader
    $lblTargetName.Text      = $meta.TargetLabel
    $lblCheck1.Text          = $meta.Check1Text
    [MahApps.Metro.Controls.TextBoxHelper]::SetWatermark($txtTargetName, $meta.Watermark)

    # Program row: Packages only
    $showProgram = ($Type -eq 'Packages')
    $progVis = if ($showProgram) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $lblProgram.Visibility = $progVis
    $cboProgram.Visibility = $progVis
    if (-not $showProgram) { $cboProgram.Items.Clear() }

    # Notification row: Apps + TS + SUG use it with different item sets / labels; Packages hides it
    switch ($Type) {
        'Apps' {
            Set-NotificationItems -Items $script:AppsNotificationItems -LabelText 'Notification:'
            $lblNotification.Visibility = [System.Windows.Visibility]::Visible
            $cboNotification.Visibility = [System.Windows.Visibility]::Visible
        }
        'TaskSequences' {
            Set-NotificationItems -Items $script:TaskSequenceAvailabilityItems -LabelText 'Availability:'
            $lblNotification.Visibility = [System.Windows.Visibility]::Visible
            $cboNotification.Visibility = [System.Windows.Visibility]::Visible
        }
        'SUG' {
            Set-NotificationItems -Items $script:AppsNotificationItems -LabelText 'Notification:'
            $lblNotification.Visibility = [System.Windows.Visibility]::Visible
            $cboNotification.Visibility = [System.Windows.Visibility]::Visible
        }
        default {
            $lblNotification.Visibility = [System.Windows.Visibility]::Collapsed
            $cboNotification.Visibility = [System.Windows.Visibility]::Collapsed
        }
    }

    # Grid.Row=9 is shared by three mutually-exclusive panels:
    #   pnlRequiredOptions      -- Apps + Packages, Purpose=Required only
    #   pnlTaskSequenceOptions  -- TaskSequences (Purpose-independent)
    #   pnlSUGOptions           -- SUG (Purpose-independent)
    # Earlier comment claimed "gating is orthogonal" but that's wrong:
    # Type and Purpose can coexist (e.g. TS + Required), and without
    # explicit gating both the TS panel and the Required panel would
    # render stacked in the same row. Resolve here: pick exactly one
    # panel based on (Type, Purpose) and collapse the other two.
    $showTs       = ($Type -eq 'TaskSequences')
    $showSug      = ($Type -eq 'SUG')
    $showPkg      = ($Type -eq 'Packages')
    # pnlRequiredOptions is now Apps-only. Packages has its own
    # pnlPackageOptions that includes the Required-extras checkboxes
    # scoped to chkPkg* so there's no Grid.Row=9 overlap.
    $showRequired = ($Type -eq 'Apps') -and ($radRequired.IsChecked -eq $true)
    $pnlTaskSequenceOptions.Visibility = if ($showTs)       { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $pnlSUGOptions.Visibility          = if ($showSug)      { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $pnlPackageOptions.Visibility      = if ($showPkg)      { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    foreach ($row in $pkgNetworkRows) { $row.Visibility = $pnlPackageOptions.Visibility }
    $pnlRequiredOptions.Visibility     = if ($showRequired) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }

    # Distribution row: Apps + Packages + TaskSequences. SUG excluded -- update content
    # for SUGs lives in a separate deployment package flow (v1.1 candidate).
    $distVis = if ($Type -in @('Apps','Packages','TaskSequences')) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $lblDistribute.Visibility = $distVis
    $pnlDistribute.Visibility = $distVis
    # Reset selection when type changes -- different target, different DP picks
    $global:SelectedDPGroups = @()
    Update-DPPickerButtonLabel

    # Validate button: all four types wired through session 5
    $btnValidate.Visibility = [System.Windows.Visibility]::Visible

    Reset-ValidationUi
    Set-StatusText -Text ('Viewing {0}.' -f $meta.Header)
}

# =============================================================================
# Ring deployment view
#
# One object, one ring plan, N ordinary deployments. The preview grid holds
# the expanded rings for this run only; plan files are never written here.
# Create-all makes every ring now with future dates. Hold later rings writes
# a run file, creates ring 1, and leaves the rest to Promote in Open Runs.
# =============================================================================
$script:RingPlans           = @()
$script:RingPlanErrors      = @()
$script:RingPreviewRows     = New-Object System.Collections.ObjectModel.ObservableCollection[PSObject]
$script:RingValidated       = $null
$script:RingSuppress        = $false
$script:RingViewInitialized = $false
$dgRingPreview.ItemsSource  = $script:RingPreviewRows

$script:RingTypeBrowse = @{
    'Application'  = @{ Browse = 'Apps';          NameProperty = 'LocalizedDisplayName'; Title = 'Browse Applications';           Watermark = 'Filter by name, version, or CI ID' }
    'Package'      = @{ Browse = 'Packages';      NameProperty = 'Name';                 Title = 'Browse Packages';               Watermark = 'Filter by name, package ID, manufacturer, or version' }
    'TaskSequence' = @{ Browse = 'TaskSequences'; NameProperty = 'Name';                 Title = 'Browse Task Sequences';         Watermark = 'Filter by name, package ID, or description' }
    'SUG'          = @{ Browse = 'SUG';           NameProperty = 'LocalizedDisplayName'; Title = 'Browse Software Update Groups'; Watermark = 'Filter by name' }
}

function Get-RingSelectedType {
    if ($cboRingType.SelectedItem) { return [string]$cboRingType.SelectedItem.Tag }
    return 'Application'
}

function Get-RingSelectedPlan {
    $i = $cboRingPlan.SelectedIndex
    $plans = @($script:RingPlans)
    if ($i -ge 0 -and $i -lt $plans.Count) { return $plans[$i] }
    return $null
}

function Format-RingDate {
    param($Value)
    try { $d = ConvertFrom-RingDateText $Value } catch { return [string]$Value }
    if ($null -eq $d) { return '' }
    return $d.ToString('yyyy-MM-dd HH:mm')
}

function Reset-RingValidation {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    $script:RingValidated = $null
    $btnRingCreate.Visibility = [System.Windows.Visibility]::Collapsed
}

function Update-RingPreviewGrid {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    # Items.Refresh throws while a cell is still in edit mode.
    try { [void]$dgRingPreview.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) } catch { $null = $_ }
    $dgRingPreview.Items.Refresh()
}

function Update-RingPreview {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    Reset-RingValidation
    $script:RingPreviewRows.Clear()
    $plan = Get-RingSelectedPlan
    if (-not $plan) { return }
    $start = if ($dtpRingStart.SelectedDateTime) { [datetime]$dtpRingStart.SelectedDateTime } else { Get-Date }
    foreach ($r in (Expand-RingPlan -Plan $plan -Start $start)) {
        $r | Add-Member -NotePropertyName AvailableText -NotePropertyValue (Format-RingDate $r.AvailableDateTime)
        $r | Add-Member -NotePropertyName DeadlineText  -NotePropertyValue (Format-RingDate $r.DeadlineDateTime)
        $r | Add-Member -NotePropertyName ThresholdText -NotePropertyValue $(if ($null -ne $r.SuccessThresholdPercent) { ('{0}%' -f $r.SuccessThresholdPercent) } else { '' })
        $r | Add-Member -NotePropertyName Checks        -NotePropertyValue ''
        $r | Add-Member -NotePropertyName MemberCount   -NotePropertyValue $null
        $script:RingPreviewRows.Add($r)
    }
    Update-RingPreviewGrid
}

# Handoff: the plan that Update Planner leaves for the site (H-1). The offer shows the source and the age.
# A load never acts: Import Plan copies the file into the plan list, and a deployment keeps Validate and its confirm.
function Get-DhSiteFolder {
    # The site folder name that this window uses (AB1 or AB1~2), or '' when no site is set.
    if ($global:DhSite -and $global:DhSite.Active -and $global:DhSite.SiteFolder) { return [string]$global:DhSite.SiteFolder }
    $code = [string]$global:Prefs['SiteCode']
    if (Test-SuiteSiteCode -SiteCode $code) { return $code.ToUpperInvariant() }
    return ''
}

function Get-DhStaleLimitText {
    $v = $global:Prefs['HandoffStaleValue']; $u = [string]$global:Prefs['HandoffStaleUnit']
    $hours = ConvertTo-DhStaleHours -Prefs $global:Prefs
    if ($u -eq 'hours' -and $hours -le 9999 -and ([string]$v) -match '^\d+$' -and [double]$v -eq $hours) { return ('{0} hour{1}' -f [int]$hours, $(if ($hours -eq 1) { '' } else { 's' })) }
    $days = $hours / 24
    if ($days -eq [math]::Floor($days)) { return ('{0} day{1}' -f [int]$days, $(if ($days -eq 1) { '' } else { 's' })) }
    return ('{0} hours' -f [int]$hours)
}

$script:RingHandoff = $null
function Update-RingHandoffPanel {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    $script:RingHandoff = $null
    $folder = Get-DhSiteFolder
    $lines = New-Object System.Collections.Generic.List[string]
    $canImport = $false
    if ($folder) {
        $h = Get-DhHandoffPlan -SiteFolder $folder -StaleAfterHours (ConvertTo-DhStaleHours -Prefs $global:Prefs)
        $script:RingHandoff = $h
        if ($h.Status -eq 'Ok') {
            $state = Copy-DhHandoffPlan -Handoff $h -RingPlanDir $script:RingPlanDir -CheckOnly
            $line = ('Update Planner plan for site {0}: {1}, {2} rings. {3}' -f $folder, $h.PlanName, $h.RingCount, (Format-DhHandoffText -Handoff $h -StaleLimitText (Get-DhStaleLimitText)))
            if ($state.Status -eq 'AlreadyImported') { $line += ' It is in the plan list.' } else { $canImport = $true }
            $lines.Add($line)
        }
        elseif ($h.Status -ne 'Missing') {
            $lines.Add(('The plan from Update Planner was refused. {0}' -f $h.Message))
            Add-LogLine -Message ('Handoff plan refused: ' + ($h.Message -replace "`r?`n", ' '))
        }
    }
    $plan = Get-RingSelectedPlan
    $hasUpdates = $false
    if ($plan -and $plan.FilePath) { $hasUpdates = (@(Get-RingPlanUpdate -Path $plan.FilePath).Count -gt 0) }
    $txtRingHandoff.Text = ($lines -join ' ')
    $btnRingImportHandoff.Visibility = if ($canImport) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $btnRingPlanUpdates.Visibility = if ($hasUpdates) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $pnlRingHandoff.Visibility = if ($lines.Count -gt 0 -or $hasUpdates) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
}

function Update-RingPlanSelection {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    $plan = Get-RingSelectedPlan
    $refused = @($script:RingPlanErrors).Count
    if (-not $plan) {
        $txtRingPlanInfo.Text = if ($refused -gt 0) {
            ('No plan loaded. {0} plan file(s) in {1} were refused; see the log.' -f $refused, $script:RingPlanDir)
        } else {
            ('No plan files in {0}.' -f $script:RingPlanDir)
        }
        Reset-RingValidation
        $script:RingPreviewRows.Clear()
        Update-RingHandoffPanel
        return
    }
    $info = ('{0} File: {1}. Time Basis: {2}.' -f $plan.Description, $plan.FilePath, $plan.TimeBasedOn).Trim()
    if ($plan.TimeBasedOn -eq 'Utc') { $info += ' Enter the plan start and the preview times in UTC.' }
    if ($refused -gt 0) { $info += (' {0} other plan file(s) were refused; see the log.' -f $refused) }
    $src = Read-SuiteHandoff -Path $plan.FilePath -ExpectedKind 'SuiteRingPlan' -StaleAfterHours (ConvertTo-DhStaleHours -Prefs $global:Prefs) -ActiveSite (Get-DhSiteFolder)
    if ($src.Status -eq 'Ok') { $info += (' ' + (Format-DhHandoffText -Handoff $src -StaleLimitText (Get-DhStaleLimitText))) }
    $txtRingPlanInfo.Text = $info
    $chkRingHold.IsChecked = [bool]$plan.HoldLaterRings
    Update-RingPreview
    Update-RingHandoffPanel
}

function Update-RingPlanCombo {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    $current = Get-RingSelectedPlan
    $previous = if ($current) { $current.Name } else { $null }
    $script:RingSuppress = $true
    try {
        $list = Get-RingPlanList -Path $script:RingPlanDir
        $script:RingPlans      = @($list.Plans)
        $script:RingPlanErrors = @($list.Errors)
        $cboRingPlan.Items.Clear()
        $selected = 0
        for ($i = 0; $i -lt $script:RingPlans.Count; $i++) {
            $p = $script:RingPlans[$i]
            [void]$cboRingPlan.Items.Add(('{0} ({1} rings)' -f $p.Name, @($p.Rings).Count))
            if ($previous -and $p.Name -eq $previous) { $selected = $i }
        }
        if ($script:RingPlans.Count -gt 0) { $cboRingPlan.SelectedIndex = $selected }
        foreach ($e in $script:RingPlanErrors) { Add-LogLine -Message ('Ring plan refused: ' + ($e -replace "`r?`n", ' ')) }
    }
    finally {
        $script:RingSuppress = $false
    }
    Update-RingPlanSelection
}

function Update-RingProgramCombo {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    $cboRingProgram.Items.Clear()
    $name = ([string]$txtRingObject.Text).Trim()
    if ((Get-RingSelectedType) -ne 'Package' -or -not $name) { return }
    if (-not (Connect-IfNeeded)) { return }
    $work = Invoke-DhWork -ReadOnly -Title 'Package Programs' -Message 'Reading the programs of the package...' -ArgumentList $name -ScriptBlock {
        param($State, $Name)
        $State['Result'] = Get-DhPackageProgramList -PackageName $Name
    }
    if (Show-DhReadFailure -Work $work -Action 'Program read') { return }
    foreach ($p in @($work.Result.Programs)) { [void]$cboRingProgram.Items.Add([string]$p.ProgramName) }
    if ($cboRingProgram.Items.Count -eq 1) { $cboRingProgram.SelectedIndex = 0 }
}

function Get-RingPreviewSubmission {
    <#
    .SYNOPSIS
        Commits pending cell edits and parses the edited text back into the
        ring rows. Returns @{ Rows; Errors }.
    #>
    try { [void]$dgRingPreview.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) } catch { $null = $_ }
    $errors = New-Object System.Collections.Generic.List[string]
    foreach ($row in $script:RingPreviewRows) {
        $label = Get-RingLabel -Ring $row
        $row.CollectionID = ([string]$row.CollectionID).Trim().ToUpperInvariant()
        try { $row.AvailableDateTime = ConvertFrom-RingDateText $row.AvailableText }
        catch { $errors.Add(('{0} available: {1}' -f $label, (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The date is not valid.'))) }
        if ($row.Purpose -eq 'Required') {
            try { $row.DeadlineDateTime = ConvertFrom-RingDateText $row.DeadlineText }
            catch { $errors.Add(('{0} deadline: {1}' -f $label, (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The date is not valid.'))) }
        }
        else {
            $row.DeadlineDateTime = $null
        }
    }
    return @{ Rows = @($script:RingPreviewRows); Errors = @($errors) }
}

function Format-RingMessageList {
    param([string[]]$Lines, [int]$Max = 12)
    $list = @($Lines)
    $shown = @($list | Select-Object -First $Max)
    $text = '- ' + ($shown -join "`n- ")
    if ($list.Count -gt $Max) { $text += ("`n({0} more in the log)" -f ($list.Count - $Max)) }
    return $text
}

function Invoke-RingValidate {
    Reset-RingValidation
    $type = Get-RingSelectedType
    $name = ([string]$txtRingObject.Text).Trim()
    $plan = Get-RingSelectedPlan
    $program = if ($cboRingProgram.SelectedItem) { [string]$cboRingProgram.SelectedItem } else { '' }

    if (-not $plan) { Add-LogLine -Message 'Select a ring plan.'; Set-StatusText -Text 'No ring plan selected.'; return }
    if (-not $name) { Add-LogLine -Message 'Enter or browse the object to deploy.'; Set-StatusText -Text 'Object is required.'; return }
    if ($type -eq 'Package' -and -not $program) {
        Update-RingProgramCombo
        if ($cboRingProgram.Items.Count -eq 1) { $program = [string]$cboRingProgram.SelectedItem }
        else { Add-LogLine -Message 'Select the package program.'; Set-StatusText -Text 'Program selection required.'; return }
    }

    $sub = Get-RingPreviewSubmission
    if (@($sub.Errors).Count -gt 0) {
        [void](Show-ThemedMessage -Owner $window -Title 'Ring Preview' -Message ("Fix the preview dates (yyyy-MM-dd HH:mm):`n" + (Format-RingMessageList $sub.Errors)) -Buttons OK -Icon Error)
        return
    }
    foreach ($row in $sub.Rows) { $row.Checks = '' }

    $exp = Test-RingExpansion -Rings $sub.Rows -Now (Get-RingNow -TimeBasedOn $plan.TimeBasedOn)
    if (@($exp.Errors).Count -gt 0) {
        foreach ($e in $exp.Errors) { Add-LogLine -Message ('Ring rule: ' + $e) }
        Update-RingPreviewGrid
        [void](Show-ThemedMessage -Owner $window -Title 'Ring Run Blocked' -Message ("The rings break these rules:`n" + (Format-RingMessageList $exp.Errors)) -Buttons OK -Icon Error)
        Set-StatusText -Text 'Ring run blocked by plan rules.'
        return
    }

    if (-not (Connect-IfNeeded)) { return }
    Set-StatusText -Text 'Validating rings...'
    $work = Invoke-DhWork -ReadOnly -Title 'Validate Rings' -Message 'Validating rings...' `
        -ArgumentList $type, $name, $program, ([object[]]@($sub.Rows)) -ScriptBlock {
            param($State, $Type, $Name, $Program, $Rows)
            $State['Result'] = Test-RingPreflight -Type $Type -ObjectName $Name -ProgramName $Program -Rings $Rows
        }
    if (Show-DhReadFailure -Work $work -Action 'Ring validation') { return }
    $pre = $work.Result

    $collections = @{}
    foreach ($res in $pre.Rings) {
        $row = @($sub.Rows | Where-Object { [int]$_.Index -eq $res.Index })[0]
        if (-not $row) { continue }
        $row.Checks = $res.Message
        if ($res.Collection) {
            $row.CollectionName = [string]$res.Collection.Name
            $row.MemberCount    = $res.Collection.MemberCount
            $collections[[int]$res.Index] = $res.Collection
        }
    }
    Update-RingPreviewGrid
    if ($pre.ObjectMessage) { Add-LogLine -Message $pre.ObjectMessage }

    if ($pre.Ok) {
        $script:RingValidated = @{
            Type        = $type
            Name        = $name
            ProgramName = $program
            Object      = $pre.Object
            Plan        = $plan
            Hold        = [bool]$chkRingHold.IsChecked
            Rows        = @($sub.Rows)
            Collections = $collections
            Warnings    = @($exp.Warnings)
        }
        $btnRingCreate.Visibility = [System.Windows.Visibility]::Visible
        Set-StatusText -Text ('All {0} ring(s) passed. Ready to create.' -f @($sub.Rows).Count)
    }
    else {
        Set-StatusText -Text 'Validation complete. Fix the failing rings before creating.'
    }
}

function Format-RingLine {
    param($Ring, $Collection, [string]$Type, [switch]$Held)
    $when = '{0}, available {1}' -f $Ring.Purpose, (Format-RingDate $Ring.AvailableDateTime)
    if ($Ring.DeadlineDateTime) { $when += ', deadline ' + (Format-RingDate $Ring.DeadlineDateTime) }
    if ($Ring.DPGroup -and $Type -ne 'SUG') { $when += ('; first distribute to distribution point group {0}' -f $Ring.DPGroup) }
    $heldText = if ($Held) { ' (held)' } else { '' }
    return ("{0}{1} -> {2} ({3}, {4} members)`n    {5}" -f (Get-RingLabel -Ring $Ring), $heldText, $Collection.Name, $Collection.CollectionID, $Collection.MemberCount, $when)
}

function Invoke-RingCreate {
    $v = $script:RingValidated
    if (-not $v) { Add-LogLine -Message 'Run Validate first.'; return }
    $rows = @($v.Rows)

    $lines = foreach ($r in $rows) {
        Format-RingLine -Ring $r -Collection $v.Collections[[int]$r.Index] -Type $v.Type -Held:($v.Hold -and [int]$r.Index -gt 1)
    }
    $count = if ($v.Hold) { 1 } else { $rows.Count }
    $msg = ("Create {0} deployment(s) of {1} '{2}' from plan {3}:`n`n{4}" -f $count, $v.Type, $v.Name, $v.Plan.Name, ($lines -join "`n"))
    if ($v.Plan.TimeBasedOn -eq 'Utc') { $msg += "`n`nAll times are UTC." }
    if ($v.Hold) {
        $msg += ("`n`nHeld rings are created later with Promote. A run file is written to {0}." -f $script:RingRunStatePath)
    }
    if (@($v.Warnings).Count -gt 0) { $msg += ("`n`nWarnings:`n" + (Format-RingMessageList $v.Warnings)) }
    $msg += "`n`nContinue?"
    $icon = if (@($v.Warnings).Count -gt 0) { 'Warn' } else { 'Question' }
    $confirm = Show-ThemedMessage -Owner $window -Title 'Confirm Ring Deployment' -Message $msg -Buttons OKCancel -Icon $icon
    if ($confirm -ne 'OK') { Add-LogLine -Message 'Ring deployment cancelled by user.'; return }

    $runId = New-RingRunId
    Add-LogLine -Message ('Ring run {0}: plan {1}, {2} ring(s), hold later rings: {3}.' -f $runId, $v.Plan.Name, $rows.Count, $v.Hold)
    Set-StatusText -Text 'Creating ring deployments...'
    try {
        if ($v.Hold) { Invoke-RingCreateHeld -Validated $v -RunId $runId }
        else         { Invoke-RingCreateAll  -Validated $v -RunId $runId }
    }
    finally {
        Reset-RingValidation
        Update-RingPreviewGrid
    }
    Update-RingRunsGrid -Live:$script:ConnectedToCM
}

function Invoke-RingCreateAll {
    param([Parameter(Mandatory)][hashtable]$Validated, [Parameter(Mandatory)][string]$RunId)
    $rows = @($Validated.Rows)
    $work = Invoke-DhWork -Title 'Ring Deployment' -Message 'Creating ring deployments...' `
        -ArgumentList $Validated, $RunId, $script:DeploymentAuditLog -ScriptBlock {
            param($State, $Validated, $RunId, $AuditLogPath)
            [void](Invoke-DhRingRunAll -State $State -Validated $Validated -RunId $RunId -AuditLogPath $AuditLogPath)
        }
    $out = $work.Result
    if (-not $out) { $out = @{ Created = @(); Checks = @{}; Current = 0; Failure = $null; Cancelled = [bool]$work.CancelRequested } }
    foreach ($r in $rows) { if ($out.Checks.ContainsKey([int]$r.Index)) { $r.Checks = [string]$out.Checks[[int]$r.Index] } }

    $created = @($rows | Where-Object { @($out.Created) -contains [int]$_.Index })
    $notCreated = @($rows | Where-Object { @($out.Created) -notcontains [int]$_.Index } | ForEach-Object { Get-RingLabel -Ring $_ })
    $createdText = if ($created.Count) { ($created | ForEach-Object { Get-RingLabel -Ring $_ }) -join ', ' } else { 'none' }

    if ($work.Error) {
        $unknown = ''
        $current = @($rows | Where-Object { [int]$_.Index -eq [int]$out.Current })
        if ($current.Count) {
            $label = Get-RingLabel -Ring $current[0]
            $notCreated = @($notCreated | Where-Object { $_ -ne $label })
            $unknown = ("`nResult not known: {0}. Check its collection in the console before you create it again." -f $label)
        }
        Show-DhNotice -Title 'Ring Run Stopped' -Status 'Ring run stopped by an error.' -Icon Error -Message (
            "The ring run stopped: {0}`n`nCreated: {1}`nNot Created: {2}{3}`n`nThe created deployments stay in Configuration Manager." -f
            (Get-DhWorkErrorText -Work $work), $createdText, $(if ($notCreated.Count) { $notCreated -join ', ' } else { 'none' }), $unknown)
        return
    }
    if ($out.Cancelled) {
        $detail = @($rows | Where-Object { $out.Checks.ContainsKey([int]$_.Index) -and @($out.Created) -notcontains [int]$_.Index } |
            ForEach-Object { "`n`n{0}: {1}" -f (Get-RingLabel -Ring $_), $_.Checks }) -join ''
        Show-DhNotice -Title 'Ring Run Cancelled' -Status ('Ring run cancelled. {0} of {1} deployment(s) created.' -f $created.Count, $rows.Count) -Message (
            "The ring run was cancelled.`n`nCreated: {0}`nNot Created: {1}{2}`n`nThe created deployments stay in Configuration Manager." -f
            $createdText, $(if ($notCreated.Count) { $notCreated -join ', ' } else { 'none' }), $detail)
        return
    }
    $failure = $out.Failure
    if (-not $failure) {
        Set-StatusText -Text ('Created {0} ring deployment(s).' -f $created.Count)
        $done = "Created {0} of {0} deployment(s). Run ID {1}. Configuration Manager enforces each ring's dates." -f $created.Count, $RunId
        if ($work.CancelRequested) { $done += "`n`nCancel was selected after the last ring started, so every ring was created." }
        [void](Show-ThemedMessage -Owner $window -Title 'Ring Deployment' -Message $done -Buttons OK -Icon Info)
        return
    }
    $failedRing = @($rows | Where-Object { [int]$_.Index -eq [int]$failure.Index })[0]
    Set-StatusText -Text ('Ring run stopped at {0}.' -f (Get-RingLabel -Ring $failedRing))
    if ($failure.Created) {
        $text = ("{0} was created, but its audit record could not be written: {1}`n`nLater rings were not created. Created: {2}`nNot Created: {3}`n`nThe created deployment stays in Configuration Manager." -f
            (Get-RingLabel -Ring $failedRing), $failure.Error, $createdText, ($notCreated -join ', '))
        [void](Show-ThemedMessage -Owner $window -Title 'Ring Run Stopped: Audit Failure' -Message $text -Buttons OK -Icon Warn)
    }
    else {
        $text = ("{0} failed: {1}`n`nCreated: {2}`nNot Created: {3}`n`nThe created deployments stay in Configuration Manager." -f
            (Get-RingLabel -Ring $failedRing), $failure.Error, $createdText, ($notCreated -join ', '))
        [void](Show-ThemedMessage -Owner $window -Title 'Ring Run Stopped' -Message $text -Buttons OK -Icon Error)
    }
}

function Invoke-RingCreateHeld {
    param([Parameter(Mandatory)][hashtable]$Validated, [Parameter(Mandatory)][string]$RunId)
    $work = Invoke-DhWork -Title 'Ring Deployment' -Message 'Creating ring 1...' `
        -ArgumentList $Validated, $RunId, $script:DeploymentAuditLog, $script:RingRunStatePath -ScriptBlock {
            param($State, $Validated, $RunId, $AuditLogPath, $RunFolder)
            [void](Invoke-DhRingRunHeld -State $State -Validated $Validated -RunId $RunId -AuditLogPath $AuditLogPath -RunFolder $RunFolder)
        }
    $out = $work.Result
    if ($out -and $out.RowCheck) { @($Validated.Rows)[0].Checks = [string]$out.RowCheck }
    if ($work.Error -or -not $out -or -not $out.Title) {
        if ($work.Error) {
            $path = if ($out -and $out.RunPath) { ("`n`nRun File: {0}. Refresh Open Runs to reconcile it; do not create ring 1 by hand before that." -f $out.RunPath) } else { "`n`nNo run file was written. Nothing was created." }
            Show-DhNotice -Title 'Ring Deployment' -Status 'Ring run stopped by an error.' -Icon Error -Message ((Get-DhWorkErrorText -Work $work) + $path)
        }
        else {
            Show-DhNotice -Title 'Ring Run Cancelled' -Status 'Ring run cancelled. Nothing was created.' -Icon Info -Message 'The ring run was cancelled before it started. Nothing was created.'
        }
        return
    }
    if ($out.Status) { Set-StatusText -Text $out.Status }
    if ($out.Cancelled) { Add-LogLine -Message ($out.Message -replace "(`r?`n)+", ' ') }
    Show-DhOutcome -Title $out.Title -Message $out.Message -Icon $out.Icon
}

function Update-RingRunsGrid {
    <#
    .SYNOPSIS
        Lists the rings of every open (or closed) run. -Live reads counts from
        the site, reconciles deleted deployments, and closes finished runs.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes only run-state files of this tool; the site is read, not changed.')]
    param([switch]$Live)

    $showClosed = [bool]$chkRingShowClosed.IsChecked
    $lblRingRuns.Text = if ($showClosed) { 'Closed Runs' } else { 'Open Runs' }
    $live = $Live -and -not $showClosed
    $gridRows = New-Object System.Collections.ObjectModel.ObservableCollection[PSObject]

    $entries = $null
    if ($live) {
        # The live read can write run files (reconcile), so Cancel lets the run that is in work finish.
        $work = Invoke-DhWork -Title 'Open Runs' -Message 'Reading the open runs from the site...' -ArgumentList $script:RingRunStatePath -ScriptBlock {
            param($State, $RunFolder)
            [void](Get-DhRingRunState -State $State -RunFolder $RunFolder -Live)
        }
        if ($work.Error) { Add-LogLine -Message ('The live counts could not be read: {0}' -f (Get-DhWorkErrorText -Work $work)) }
        else { $entries = $work.Result }
        if ($null -eq $entries) { $live = $false }
    }
    if ($null -eq $entries) { $entries = Get-DhRingRunState -RunFolder $script:RingRunStatePath -Closed:$showClosed }

    foreach ($e in $entries) {
        $run = $e.Run
        $runNote = [string]$e.Note
        $summaries = $e.Summaries
        $recoveryNotes = $e.RecoveryNotes
        $entryLive = [bool]$e.Live

        if (-not $run) {
            $gridRows.Add([PSCustomObject]@{
                RunLabel = $e.Name; RunPath = $e.FullName; Index = ''; Name = ''; CollectionID = ''; Status = ''
                DeadlineText = ''; Targeted = ''; Success = ''; Errors = ''; InProgress = ''; Note = $runNote
                ShowPromote = $false; CanPromote = $false; PromoteTip = ''
            })
            continue
        }

        $next = Get-RingRunNextHeld -Run $run
        $finished = Test-RingRunFinished -Run $run
        $label = ('{0}: {1} ({2})' -f $run.PlanName, $run.Object.Name, (Format-RingDate $run.CreatedAt))
        foreach ($r in @($run.Rings | Sort-Object { [int]$_.Index })) {
            $idx = [int]$r.Index
            $s = $summaries[$idx]
            $note = $runNote
            $counted = ($s -and $s.Found -eq $true -and $s.Summarized -eq $true)
            if ($s -and $s.Error) { $note = $s.Error }
            elseif ($s -and $s.Found -eq $true -and -not $counted) { $note = 'The site has not summarized this deployment yet.' }
            elseif ([int]$r.ShiftedMinutes -gt 0) { $note = ('Dates moved {0} minutes later at promote.' -f $r.ShiftedMinutes) }
            elseif ($r.Status -eq 'Created' -and -not $entryLive -and -not $showClosed) { $note = 'Refresh to read live counts.' }
            if ($r.Status -eq 'Creating') {
                $note = if ($recoveryNotes.ContainsKey($idx)) { [string]$recoveryNotes[$idx] } else { 'Create outcome unresolved. Refresh and Reconcile before retrying.' }
            }

            $row = [PSCustomObject]@{
                RunLabel     = $label
                RunPath      = $e.FullName
                Index        = $idx
                Name         = [string]$r.Name
                CollectionID = [string]$r.CollectionID
                Status       = [string]$r.Status
                DeadlineText = Format-RingDate $r.DeadlineDateTime
                Targeted     = if ($counted) { $s.Targeted }   else { '' }
                Success      = if ($counted) { $s.Success }    else { '' }
                Errors       = if ($counted) { $s.Errors }     else { '' }
                InProgress   = if ($counted) { $s.InProgress } else { '' }
                Note         = $note
                ShowPromote  = $false
                CanPromote   = $false
                PromoteTip   = ''
            }

            if (-not $showClosed -and -not $finished -and $idx -eq $next -and $r.Status -eq 'Held') {
                $row.ShowPromote = $true
                if ($idx -eq 1) {
                    $row.CanPromote = $true
                    $row.PromoteTip = 'Create ring 1.'
                }
                else {
                    $prev = Get-RingRunRing -Run $run -RingIndex ($idx - 1)
                    $hasThreshold = $null -ne $prev.SuccessThresholdPercent -and ([string]$prev.SuccessThresholdPercent).Trim().Length -gt 0
                    if (-not $hasThreshold) {
                        $row.CanPromote = $true
                        $row.PromoteTip = ('Create ring {0}. Ring {1} has no success threshold.' -f $idx, ($idx - 1))
                    }
                    elseif (-not $entryLive) {
                        $row.PromoteTip = 'Select Refresh and Reconcile to read ring counts first.'
                    }
                    else {
                        $t = Test-RingThreshold -Summary $summaries[$idx - 1] -ThresholdPercent $prev.SuccessThresholdPercent
                        $row.CanPromote = [bool]$t.Met
                        $row.PromoteTip = if ($t.Met) { ('Create ring {0}. Ring {1} success is {2}%.' -f $idx, ($idx - 1), $t.Percent) } else { $t.Reason }
                        if (-not $t.Met) { $row.Note = $t.Reason }
                    }
                }
            }
            $gridRows.Add($row)
        }
    }
    $dgRingRuns.ItemsSource = $gridRows
}

function Invoke-RingPromote {
    param([Parameter(Mandatory)][string]$RunPath, [Parameter(Mandatory)][int]$RingIndex)

    if (-not (Connect-IfNeeded)) { return }
    $lock = $null
    try { $lock = Enter-RingRunLock -Path $RunPath }
    catch {
        [void](Show-ThemedMessage -Owner $window -Title 'Promote Refused' -Message (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The run file could not be locked. See the log file.') -Buttons OK -Icon Warn)
        return
    }

    try {
        $check = Invoke-DhWork -ReadOnly -Title 'Promote' -Message ('Checking ring {0}...' -f $RingIndex) -ArgumentList $RunPath, $RingIndex -ScriptBlock {
            param($State, $RunPath, $RingIndex)
            $State['Result'] = Get-DhRingPromotePlan -State $State -RunPath $RunPath -RingIndex $RingIndex
        }
        if (Show-DhReadFailure -Work $check -Action 'Promote check') { return }
        $plan = $check.Result
        if ($plan.Refused) {
            $reason = if ($plan.Refused.Errors) { Format-RingMessageList $plan.Refused.Errors } else { [string]$plan.Refused.Message }
            [void](Show-ThemedMessage -Owner $window -Title 'Promote Refused' -Message $reason -Buttons OK -Icon $plan.Refused.Icon)
            return
        }
        $run = $plan.Run
        $msg = ("Promote ring {0} of plan {1} for {2} '{3}':`n`n{4}" -f $RingIndex, $run.PlanName, $run.Object.Type, $run.Object.Name,
            (Format-RingLine -Ring $plan.Ring -Collection $plan.Collection -Type $run.Object.Type))
        if ($run.TimeBasedOn -eq 'Utc') { $msg += "`n`nAll times are UTC." }
        if ($plan.Shift -gt 0) {
            $msg += ("`n`nThe planned deadline has passed. This ring and every later held ring move {0} minutes later." -f $plan.Shift)
        }
        if (@($plan.Warnings).Count -gt 0) { $msg += ("`n`nWarnings:`n" + (Format-RingMessageList $plan.Warnings)) }
        $msg += "`n`nContinue?"
        $confirm = Show-ThemedMessage -Owner $window -Title 'Confirm Promote' -Message $msg -Buttons OKCancel -Icon Question
        if ($confirm -ne 'OK') { Add-LogLine -Message 'Promote cancelled by user.'; return }

        $work = Invoke-DhWork -Title 'Promote' -Message ('Creating ring {0}...' -f $RingIndex) `
            -ArgumentList $plan, $RunPath, $RingIndex, $script:DeploymentAuditLog -ScriptBlock {
                param($State, $Plan, $RunPath, $RingIndex, $AuditLogPath)
                [void](Invoke-DhRingPromoteCreate -State $State -Plan $Plan -RunPath $RunPath -RingIndex $RingIndex -AuditLogPath $AuditLogPath)
            }
        $out = $work.Result
        if ($work.Error) {
            Show-DhNotice -Title 'Promote' -Status 'Promote stopped by an error.' -Icon Error -Message (
                "The promote stopped: {0}`n`nRefresh Open Runs to see whether ring {1} was created; do not create it by hand before that." -f (Get-DhWorkErrorText -Work $work), $RingIndex)
        }
        elseif (-not $out) {
            Show-DhNotice -Title 'Promote Cancelled' -Status 'Promote cancelled. Nothing was created.' -Icon Info -Message 'The promote was cancelled before it started. Nothing was created.'
        }
        else {
            if ($out.Status) { Set-StatusText -Text $out.Status }
            if ($out.Cancelled) { Add-LogLine -Message ($out.Message -replace "(`r?`n)+", ' ') }
            if ($out.Title) { Show-DhOutcome -Title $out.Title -Message $out.Message -Icon $out.Icon }
        }
    }
    catch {
        [void](Show-ThemedMessage -Owner $window -Title 'Promote' -Message (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The promote failed. See the log file.') -Buttons OK -Icon Error)
    }
    finally {
        Exit-RingRunLock -LockPath $lock
    }
    Update-RingRunsGrid -Live
}

$script:ShowRingView = {
    $script:CurrentType = 'Rings'
    $formPane.Visibility         = [System.Windows.Visibility]::Collapsed
    $ringPane.Visibility         = [System.Windows.Visibility]::Visible
    $rolloutPane.Visibility      = [System.Windows.Visibility]::Collapsed
    $pnlApplyTemplate.Visibility = [System.Windows.Visibility]::Collapsed
    $txtModuleHeader.Text    = 'Ring Deployment'
    $txtModuleSubheader.Text = 'Deploy one object to the collections of a ring plan, one ring after another.'
    if (-not $script:RingViewInitialized) {
        $script:RingViewInitialized = $true
        Update-RingPlanCombo
    }
    Update-RingRunsGrid -Live:$script:ConnectedToCM
    Set-StatusText -Text 'Viewing Ring Deployment.'
}

$cboRingType.Add_SelectionChanged({
    $isPackage = ((Get-RingSelectedType) -eq 'Package')
    $vis = if ($isPackage) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $lblRingProgram.Visibility = $vis
    $cboRingProgram.Visibility = $vis
    $cboRingProgram.Items.Clear()
    $txtRingObject.Text = ''
    Reset-RingValidation
})

$btnRingBrowseObject.Add_Click({
    if (-not (Connect-IfNeeded)) { return }
    $type = Get-RingSelectedType
    $b = $script:RingTypeBrowse[$type]
    $picked = Show-BrowseDialog -Owner $window -Title $b.Title -Watermark $b.Watermark -Type $b.Browse -NameProperty $b.NameProperty
    if ($picked) {
        $txtRingObject.Text = $picked
        Add-LogLine -Message ('Ring object selected: {0}' -f $picked)
        if ($type -eq 'Package') { Update-RingProgramCombo }
    }
})

$txtRingObject.Add_TextChanged({
    if ((Get-RingSelectedType) -eq 'Package') { $cboRingProgram.Items.Clear() }
    Reset-RingValidation
})
$cboRingProgram.Add_SelectionChanged({ Reset-RingValidation })
$chkRingHold.Add_Click({ Reset-RingValidation })

$cboRingPlan.Add_SelectionChanged({
    if ($script:RingSuppress) { return }
    Update-RingPlanSelection
})

$btnRingReloadPlans.Add_Click({ Update-RingPlanCombo })

function Show-PlannedUpdatesDialog {
    <#
    .SYNOPSIS
        Shows the updates that a plan lists for each ring. The list is read only: it changes nothing and does not drive a deployment.
    #>
    param([Parameter(Mandatory)]$Owner, [Parameter(Mandatory)][string]$Info, [Parameter(Mandatory)]$Rows)
    $dlgXaml = @"
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Planned Updates"
    Width="860" Height="480"
    MinWidth="640" MinHeight="320"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    ShowIconOnTitleBar="False"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock x:Name="txtInfo" Grid.Row="0" TextWrapping="Wrap" FontSize="12" Margin="0,0,0,8"/>
        <DataGrid x:Name="dgUpdates" Grid.Row="1" ColumnHeaderHeight="28" BorderThickness="1" BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                  RowStyle="{StaticResource GridRowStyle}" CellStyle="{StaticResource GridCellStyle}"
                  AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False" IsReadOnly="True"
                  SelectionMode="Single" SelectionUnit="FullRow" GridLinesVisibility="Horizontal" HeadersVisibility="Column" RowHeaderWidth="0" FontSize="12"
                  ToolTip="The software updates that the plan lists for each ring.">
            <DataGrid.Columns>
                <DataGridTextColumn Header="Ring" Binding="{Binding Wave}" Width="150"/>
                <DataGridTextColumn Header="#" Binding="{Binding Sequence}" Width="40"><DataGridTextColumn.HeaderStyle><Style TargetType="DataGridColumnHeader" BasedOn="{StaticResource MahApps.Styles.DataGridColumnHeader}"><Setter Property="ToolTip" Value="The sequence number of the update in the plan of the ring."/></Style></DataGridTextColumn.HeaderStyle></DataGridTextColumn>
                <DataGridTextColumn Header="Article" Binding="{Binding ArticleId}" Width="90"/>
                <DataGridTextColumn Header="Title" Binding="{Binding Title}" Width="*"/>
                <DataGridTextColumn Header="Severity" Binding="{Binding SeverityName}" Width="90"/>
                <DataGridTextColumn Header="Needed" Binding="{Binding NeededDevices}" Width="80"/>
            </DataGrid.Columns>
        </DataGrid>
        <StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="btnClose" Content="Close" IsCancel="True" IsDefault="True" Margin="0" Style="{StaticResource DialogButton}" ToolTip="Close the dialog."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
"@
    [xml]$xml = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader = New-Object System.Xml.XmlNodeReader $xml
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader)
    Install-TitleBarDragFallback -Window $dlg
    $dlg.Owner = $Owner
    Set-DialogTheme -Dialog $dlg
    $dlg.FindName('txtInfo').Text = $Info
    $dlg.FindName('dgUpdates').ItemsSource = @($Rows)
    $dlg.FindName('btnClose').Add_Click({ $dlg.Close() })
    [void]$dlg.ShowDialog()
}

$btnRingPlanUpdates.Add_Click({
    $plan = Get-RingSelectedPlan
    if (-not $plan) { return }
    $rows = @(Get-RingPlanUpdate -Path $plan.FilePath)
    $src = Read-SuiteHandoff -Path $plan.FilePath -ExpectedKind 'SuiteRingPlan' -StaleAfterHours (ConvertTo-DhStaleHours -Prefs $global:Prefs) -ActiveSite (Get-DhSiteFolder)
    $srcText = if ($src.Status -eq 'Ok') { Format-DhHandoffText -Handoff $src -StaleLimitText (Get-DhStaleLimitText) } else { 'Source: not recorded in the file.' }
    $info = ('Plan {0}, {1} update(s). {2} File: {3}. This list is read only. Each ring deploys the software update group that you choose.' -f $plan.Name, $rows.Count, $srcText, $plan.FilePath)
    Show-PlannedUpdatesDialog -Owner $window -Info $info -Rows $rows
})

$btnRingImportHandoff.Add_Click({
    $h = $script:RingHandoff
    if (-not $h -or $h.Status -ne 'Ok') { return }
    $res = Copy-DhHandoffPlan -Handoff $h -RingPlanDir $script:RingPlanDir
    if ($res.Status -eq 'Exists') {
        $ans = Show-ThemedMessage -Owner $window -Title 'Import Plan' -Message ('A plan file named {0} is in the plan list with other content. Replace it with the plan from Update Planner?' -f (Split-Path $res.Path -Leaf)) -Buttons YesNo -Icon Question
        if ($ans -ne 'Yes') { Set-StatusText -Text 'The plan was not imported.'; return }
        $res = Copy-DhHandoffPlan -Handoff $h -RingPlanDir $script:RingPlanDir -Overwrite
    }
    if ($res.Status -in 'Imported', 'AlreadyImported') {
        Add-LogLine -Message ('Plan imported from Update Planner: {0}' -f $res.Path)
        Update-RingPlanCombo
        for ($i = 0; $i -lt @($script:RingPlans).Count; $i++) { if ($script:RingPlans[$i].Name -eq $h.PlanName) { $cboRingPlan.SelectedIndex = $i; break } }
        Set-StatusText -Text 'Plan imported. Check the collections, then Validate.'
    }
    else {
        Add-LogLine -Message ('Plan import failed: {0}' -f $res.Message)
        [void](Show-ThemedMessage -Owner $window -Title 'Import Plan' -Message ('The plan was not imported. {0}' -f $res.Message) -Buttons OK -Icon Error)
    }
})

$btnRingOpenFolder.Add_Click({
    if (-not (Test-Path -LiteralPath $script:RingPlanDir)) { New-Item -ItemType Directory -Path $script:RingPlanDir -Force | Out-Null }
    Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f $script:RingPlanDir)
})

$btnRingExpand.Add_Click({ Update-RingPreview })

$dgRingPreview.Add_CellEditEnding({ Reset-RingValidation })

$btnRingPickCollection.Add_Click({
    $row = $dgRingPreview.SelectedItem
    if (-not $row) { Add-LogLine -Message 'Select a ring row in the preview first.'; return }
    if (-not (Connect-IfNeeded)) { return }
    $reload = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift) -ne 0
    $picked = Show-CollectionBrowseItem -Owner $window -Force:$reload
    if (-not $picked) { return }
    if (Test-CollectionIdBuiltIn -CollectionId ([string]$picked.CollectionID)) {
        [void](Show-ThemedMessage -Owner $window -Title 'Collection Blocked' -Message ('{0} ({1}) is a built-in collection. Rings never target built-in collections.' -f $picked.Name, $picked.CollectionID) -Buttons OK -Icon Error)
        return
    }
    $row.CollectionID   = [string]$picked.CollectionID
    $row.CollectionName = [string]$picked.Name
    $row.Checks         = ''
    Reset-RingValidation
    Update-RingPreviewGrid
    Add-LogLine -Message ('{0}: collection set to {1} ({2}) for this run.' -f (Get-RingLabel -Ring $row), $picked.Name, $picked.CollectionID)
})

$btnRingValidate.Add_Click({ Invoke-RingValidate })
$btnRingCreate.Add_Click({ Invoke-RingCreate })

$btnRingRefreshRuns.Add_Click({
    if ([bool]$chkRingShowClosed.IsChecked) { Update-RingRunsGrid; return }
    if (-not (Connect-IfNeeded)) { Update-RingRunsGrid; return }
    Update-RingRunsGrid -Live
    Set-StatusText -Text 'Ring runs refreshed.'
})

$chkRingShowClosed.Add_Click({ Update-RingRunsGrid })

$dgRingRuns.AddHandler([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, [System.Windows.RoutedEventHandler]{
    $button = $args[1].OriginalSource
    if ($button -isnot [System.Windows.Controls.Button]) { return }
    $row = $button.DataContext
    if ($null -eq $row -or -not $row.RunPath -or -not $row.ShowPromote) { return }
    Invoke-RingPromote -RunPath ([string]$row.RunPath) -RingIndex ([int]$row.Index)
})

# =============================================================================
# Update rollout view
#
# Rows of applications become device collections ('App - Server - Installed - Version LT X') and Required
# deployments. Preview Plan changes nothing. Step 1 deploys to the test targets and saves the run plan.
# Step 2 creates the production collections and deployments of a saved run. The engine is in the module
# (Rollout functions); this block holds the window glue.
# =============================================================================
$rolloutPane         = $window.FindName('rolloutPane')
$dgRoRows            = $window.FindName('dgRoRows')
$dgRoPlan            = $window.FindName('dgRoPlan')
$btnRoAdd            = $window.FindName('btnRoAdd')
$btnRoImport         = $window.FindName('btnRoImport')
$btnRoLookup         = $window.FindName('btnRoLookup')
$btnRoRemove         = $window.FindName('btnRoRemove')
$btnRoPreview        = $window.FindName('btnRoPreview')
$btnRoStep1          = $window.FindName('btnRoStep1')
$btnRoStep2          = $window.FindName('btnRoStep2')
$btnRoOpenRun        = $window.FindName('btnRoOpenRun')
$cboRoRuns           = $window.FindName('cboRoRuns')
$chkRoDryRun         = $window.FindName('chkRoDryRun')
$txtRoRunInfo        = $window.FindName('txtRoRunInfo')
$txtRoTemplate       = $window.FindName('txtRoTemplate')
$txtRoFolder         = $window.FindName('txtRoFolder')
$txtRoLimitServer    = $window.FindName('txtRoLimitServer')
$txtRoLimitWorkstation = $window.FindName('txtRoLimitWorkstation')
$txtRoLimitTest      = $window.FindName('txtRoLimitTest')
$txtRoTestCollection = $window.FindName('txtRoTestCollection')
$txtRoRefresh        = $window.FindName('txtRoRefresh')
$txtRoDelay          = $window.FindName('txtRoDelay')
$txtRoTestDeadline   = $window.FindName('txtRoTestDeadline')
$txtRoProdDeadline   = $window.FindName('txtRoProdDeadline')
$cboRoNotification   = $window.FindName('cboRoNotification')

$script:RolloutRows         = New-Object System.Collections.ObjectModel.ObservableCollection[PSObject]
$script:RolloutPlanRows     = New-Object System.Collections.ObjectModel.ObservableCollection[PSObject]
$script:RolloutPlan         = $null
$script:RolloutRun          = $null
$script:RolloutRunPathFile  = ''
$script:RolloutRunFiles     = @()
$script:RolloutViewInitialized = $false
$script:RolloutSuppress     = $false
$dgRoRows.ItemsSource = $script:RolloutRows
$dgRoPlan.ItemsSource = $script:RolloutPlanRows
$dgRoRows.Columns[4].ItemsSource = @('Server', 'Workstation', 'Both')

function Get-RolloutPrefTable {
    $t = @{}
    foreach ($k in @((Get-RolloutSettingDefault).Keys)) { if ($global:Prefs.ContainsKey($k)) { $t[$k] = $global:Prefs[$k] } }
    return $t
}

function Get-RolloutRunFolder {
    return (Resolve-DhStorePath -Store Rollouts -ToolRoot $PSScriptRoot -Pref $global:Prefs['RolloutRunPath'] -Site $script:Site)
}

function Update-RolloutSettingsUi {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    $s = ConvertTo-RolloutSettings -Prefs (Get-RolloutPrefTable)
    $script:RolloutSuppress = $true
    try {
        $txtRoTemplate.Text         = [string]$s.RolloutNameTemplate
        $txtRoFolder.Text           = [string]$s.RolloutFolder
        $txtRoLimitServer.Text      = [string]$s.RolloutLimitingServer
        $txtRoLimitWorkstation.Text = [string]$s.RolloutLimitingWorkstation
        $txtRoLimitTest.Text        = [string]$s.RolloutLimitingTest
        $txtRoTestCollection.Text   = [string]$s.RolloutTestCollection
        $txtRoRefresh.Text          = [string]$s.RolloutRefreshDays
        $txtRoDelay.Text            = [string]$s.RolloutAvailableDelayHours
        $txtRoTestDeadline.Text     = [string]$s.RolloutTestDeadlineHours
        $txtRoProdDeadline.Text     = [string]$s.RolloutProdDeadlineHours
        $idx = 0
        for ($i = 0; $i -lt $cboRoNotification.Items.Count; $i++) { if ([string]$cboRoNotification.Items[$i].Tag -eq [string]$s.RolloutNotification) { $idx = $i } }
        $cboRoNotification.SelectedIndex = $idx
    }
    finally { $script:RolloutSuppress = $false }
}

function Get-RolloutSettingsFromUi {
    <#
    .SYNOPSIS
        Reads the settings controls. Returns @{ Settings; Errors }. A number that is not a whole number is an error.
    #>
    $errors = New-Object System.Collections.Generic.List[string]
    $num = {
        param($Box, $Label, $Min)
        $i = 0
        if (-not [int]::TryParse(([string]$Box.Text).Trim(), [ref]$i) -or $i -lt $Min -or $i -gt 8760) { $errors.Add(('{0} must be a whole number from {1} to 8760.' -f $Label, $Min)); return 0 }
        return $i
    }
    $prefs = @{
        RolloutNameTemplate        = ([string]$txtRoTemplate.Text).Trim()
        RolloutFolder              = ([string]$txtRoFolder.Text).Trim()
        RolloutLimitingServer      = ([string]$txtRoLimitServer.Text).Trim()
        RolloutLimitingWorkstation = ([string]$txtRoLimitWorkstation.Text).Trim()
        RolloutLimitingTest        = ([string]$txtRoLimitTest.Text).Trim()
        RolloutTestCollection      = ([string]$txtRoTestCollection.Text).Trim()
        RolloutRefreshDays         = (& $num $txtRoRefresh 'Refresh Days' 0)
        RolloutAvailableDelayHours = (& $num $txtRoDelay 'Available in' 0)
        RolloutTestDeadlineHours   = (& $num $txtRoTestDeadline 'Test Deadline' 1)
        RolloutProdDeadlineHours   = (& $num $txtRoProdDeadline 'Production Deadline' 1)
        RolloutNotification        = $(if ($cboRoNotification.SelectedItem) { [string]$cboRoNotification.SelectedItem.Tag } else { 'DisplayAll' })
    }
    if ([string]::IsNullOrWhiteSpace($prefs.RolloutNameTemplate)) { $errors.Add('The name template is empty.') }
    return @{ Settings = (ConvertTo-RolloutSettings -Prefs $prefs); Prefs = $prefs; Errors = $errors.ToArray() }
}

function Save-RolloutSettingsFromUi {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Saves the preferences of this tool.')]
    param()
    if ($script:RolloutSuppress) { return }
    $r = Get-RolloutSettingsFromUi
    if (@($r.Errors).Count -gt 0) { return }
    foreach ($k in @($r.Prefs.Keys)) { $global:Prefs[$k] = $r.Prefs[$k] }
    try { Save-DhPreferences -Prefs $global:Prefs } catch { Add-LogLine -Message 'The rollout settings could not be saved.' }
}

function Format-RolloutPlanLine {
    <#
    .SYNOPSIS
        Returns the confirmation text of one plan item: the collection, whether it is created or reused, the members and the deployment times.
    #>
    param([Parameter(Mandatory)]$Item, [Parameter(Mandatory)]$Schedule)
    $action = if ($Item.Exists) { 'reuse the existing collection' } else { 'create the collection' }
    $count = if ($null -ne $Item.MemberCount) { ('{0} member(s)' -f $Item.MemberCount) } else { 'members not counted' }
    return ("{0} {1} -> {2}`n    {3}, {4}; deploy as Required, available {5}, deadline {6}" -f $Item.Application, $Item.Version, $Item.CollectionName, $action, $count,
        $Schedule.Available.ToString('yyyy-MM-dd HH:mm'), $Schedule.Deadline.ToString('yyyy-MM-dd HH:mm'))
}

function Update-RolloutGrids {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    try { [void]$dgRoRows.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) } catch { $null = $_ }
    $dgRoRows.Items.Refresh()
    $dgRoPlan.Items.Refresh()
}

function Update-RolloutButtons {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    $show1 = $false
    if ($script:RolloutPlan -and $script:RolloutPlan.TestOk) { $show1 = $true }
    $btnRoStep1.Visibility = if ($show1) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $show2 = $false
    if ($script:RolloutRun) { $show2 = (@(Get-RolloutProdItem -Run $script:RolloutRun).Count -gt 0) }
    $btnRoStep2.Visibility = if ($show2) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    if ($script:RolloutRun) {
        $items = @($script:RolloutRun.Items)
        $testDone = @($items | Where-Object { $_.Stage -eq 'Test' -and $_.Status -eq 'Done' }).Count
        $testAll = @($items | Where-Object { $_.Stage -eq 'Test' }).Count
        $prodDone = @($items | Where-Object { $_.Stage -eq 'Prod' -and $_.Status -eq 'Done' }).Count
        $prodAll = @($items | Where-Object { $_.Stage -eq 'Prod' }).Count
        $txtRoRunInfo.Text = ('Run {0}: test {1}/{2} done, production {3}/{4} done.' -f $script:RolloutRun.RunId, $testDone, $testAll, $prodDone, $prodAll)
    }
    else { $txtRoRunInfo.Text = '' }
}

function Reset-RolloutPlan {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    $script:RolloutPlan = $null
    if (-not $script:RolloutRun) { $script:RolloutPlanRows.Clear() }
    Update-RolloutButtons
}

function Update-RolloutRunCombo {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates window controls only.')]
    param()
    $script:RolloutRunFiles = @(Get-RolloutRunList -Folder (Get-RolloutRunFolder))
    $cboRoRuns.Items.Clear()
    foreach ($r in $script:RolloutRunFiles) { [void]$cboRoRuns.Items.Add(('{0} ({1})' -f $r.RunId, $r.State)) }
    if ($cboRoRuns.Items.Count -gt 0) { $cboRoRuns.SelectedIndex = 0 }
}

function Add-RolloutRowSet {
    <#
    .SYNOPSIS
        Adds rows to the grid. A row for an application and version that the grid has already is skipped. Returns the number added.
    #>
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Rows)
    $added = 0
    foreach ($r in $Rows) {
        $dup = @($script:RolloutRows | Where-Object { $_.Application -eq $r.Application -and $_.NewVersion -eq $r.NewVersion }).Count -gt 0
        if ($dup) { continue }
        if (-not $r.SoftwareName) { $r.SoftwareName = Get-RolloutBaseName -Name $r.Application }
        $script:RolloutRows.Add($r)
        $added++
    }
    Update-RolloutGrids
    Reset-RolloutPlan
    return $added
}

function Show-RolloutAppDialog {
    <#
    .SYNOPSIS
        Multi-select list of the applications of the site with a filter box. Returns the selected rows or $null.
    #>
    param([Parameter(Mandatory)]$Owner)
    $loaded = Get-BrowseList -Owner $Owner -Title 'Add Applications' -Type 'RolloutApps'
    if ($null -eq $loaded) { return $null }
    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Add Applications"
    Width="820" Height="540"
    MinWidth="560" MinHeight="360"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    ShowIconOnTitleBar="False"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBox x:Name="txtFilter" Grid.Row="0" FontSize="12" Height="32" VerticalContentAlignment="Center" Margin="0,0,0,8" ToolTip="Enter text to narrow the list."/>
        <DataGrid x:Name="dgResults" Grid.Row="1"
                  AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False" IsReadOnly="True"
                  SelectionMode="Extended" SelectionUnit="FullRow" GridLinesVisibility="Horizontal"
                  HeadersVisibility="Column" RowHeaderWidth="0" BorderThickness="1"
                  BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                  RowStyle="{StaticResource GridRowStyle}" CellStyle="{StaticResource GridCellStyle}"
                  ColumnHeaderHeight="28" EnableRowVirtualization="True" VirtualizingPanel.VirtualizationMode="Recycling"
                  ToolTip="The applications of the site that match the filter, where you select one or more.">
            <DataGrid.Columns>
                <DataGridTextColumn Header="Name" Binding="{Binding LocalizedDisplayName}" Width="*"/>
                <DataGridTextColumn Header="Version" Binding="{Binding SoftwareVersion}" Width="110"/>
                <DataGridTextColumn Header="Revision" Binding="{Binding CIVersion}" Width="80"/>
                <DataGridTextColumn Header="Modified" Binding="{Binding DateLastModified}" Width="150"/>
            </DataGrid.Columns>
        </DataGrid>
        <TextBlock x:Name="txtStatus" Grid.Row="2" FontSize="11" Margin="0,8,0,0" Foreground="{DynamicResource MahApps.Brushes.Gray1}" Text=""/>
        <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="btnOK" Content="Add" IsDefault="True" Style="{StaticResource DialogAccentButton}" ToolTip="Add the selected applications to the rollout rows."/>
            <Button x:Name="btnCancel" Content="Cancel" Margin="0" IsCancel="True" Style="{StaticResource DialogButton}" ToolTip="Close the dialog without a selection."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$xml = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader = New-Object System.Xml.XmlNodeReader $xml
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader)
    Install-TitleBarDragFallback -Window $dlg
    $dlg.Owner = $Owner
    Set-DialogTheme -Dialog $dlg
    $txtFilter = $dlg.FindName('txtFilter')
    $dgResults = $dlg.FindName('dgResults')
    $txtStatus = $dlg.FindName('txtStatus')
    $btnOK     = $dlg.FindName('btnOK')
    $btnCancel = $dlg.FindName('btnCancel')
    [MahApps.Metro.Controls.TextBoxHelper]::SetWatermark($txtFilter, 'Filter by name, version or CI ID')
    $all = @($loaded.Items)
    $applyFilter = {
        $rows = Select-BrowseMatch -Items $all -Needle ([string]$txtFilter.Text)
        $dgResults.ItemsSource = $rows
        $txtStatus.Text = ('{0} of {1} application(s). Select one or more rows (Ctrl or Shift).' -f @($rows).Count, @($all).Count)
    }
    & $applyFilter
    $txtFilter.Add_TextChanged({ & $applyFilter })
    $script:RolloutDialogResult = $null
    $btnOK.Add_Click({
        $sel = @($dgResults.SelectedItems)
        if ($sel.Count -eq 0) {
            [void](Show-ThemedMessage -Owner $dlg -Title 'Add Applications' -Message 'Select one or more rows, then select Add.' -Buttons OK -Icon Info)
            return
        }
        $script:RolloutDialogResult = $sel
        $dlg.Close()
    })
    $btnCancel.Add_Click({ $script:RolloutDialogResult = $null; $dlg.Close() })
    $dlg.Add_Loaded({ $txtFilter.Focus() })
    [void]$dlg.ShowDialog()
    return $script:RolloutDialogResult
}

function Show-RolloutImportDialog {
    <#
    .SYNOPSIS
        Text box for a pasted list or a CSV, with a button that reads a file. Returns the text or $null.
    #>
    param([Parameter(Mandatory)]$Owner)
    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Import List"
    Width="700" Height="460"
    MinWidth="520" MinHeight="320"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    ShowIconOnTitleBar="False"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock Grid.Row="0" TextWrapping="Wrap" FontSize="12" Margin="0,0,0,8"
                   Text="Paste one application for each line: the name, a comma or a tab, and the new version. A CSV with the header Application, NewVersion and the optional columns InstalledSoftwareName, Role and TestCollection works too."/>
        <TextBox x:Name="txtList" Grid.Row="1" AcceptsReturn="True" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"
                 FontFamily="Cascadia Code, Consolas, Courier New" FontSize="12" ToolTip="Paste the list here."/>
        <TextBlock x:Name="txtSource" Grid.Row="2" TextWrapping="Wrap" FontSize="11" Margin="0,8,0,0" MaxHeight="64"
                   ToolTip="The source of the rows from Check Results, with the age of the data."/>
        <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="btnFile" Content="Load File..." Style="{StaticResource DialogButton}" ToolTip="Load a CSV or text file into the box."/>
            <Button x:Name="btnCheck" Content="Check Results" Style="{StaticResource DialogButton}" ToolTip="Fill the box with the updates that Check ConfigMgr found in App Packager."/>
            <Button x:Name="btnOK" Content="Import" IsDefault="True" Style="{StaticResource DialogAccentButton}" ToolTip="Add the rows of the list in the box to the rollout rows."/>
            <Button x:Name="btnCancel" Content="Cancel" Margin="0" IsCancel="True" Style="{StaticResource DialogButton}" ToolTip="Close the dialog and do not import the list."/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$xml = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader = New-Object System.Xml.XmlNodeReader $xml
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader)
    Install-TitleBarDragFallback -Window $dlg
    $dlg.Owner = $Owner
    Set-DialogTheme -Dialog $dlg
    $txtList   = $dlg.FindName('txtList')
    $txtSource = $dlg.FindName('txtSource')
    $btnFile   = $dlg.FindName('btnFile')
    $btnCheck  = $dlg.FindName('btnCheck')
    $btnOK     = $dlg.FindName('btnOK')
    $btnCancel = $dlg.FindName('btnCancel')
    $script:RolloutDialogResult = $null
    $btnFile.Add_Click({
        $ofd = New-Object Microsoft.Win32.OpenFileDialog
        $ofd.Filter = 'CSV and Text Files (*.csv;*.txt)|*.csv;*.txt|All Files (*.*)|*.*'
        if ($ofd.ShowDialog($dlg)) {
            try { $txtList.Text = Read-DhBoundedText -Path $ofd.FileName }
            catch { [void](Show-ThemedMessage -Owner $dlg -Title 'Import List' -Message (Get-UserErrorText -ErrorRecord $_ -Fallback 'The file could not be read.') -Buttons OK -Icon Error) }
        }
    })
    $btnCheck.Add_Click({
        $siteFolder = Get-DhSiteFolder
        $res = Import-RolloutCheckResult -Path (Get-RolloutCheckResultPath -SiteFolder $siteFolder) -StaleAfterHours (ConvertTo-DhStaleHours -Prefs $global:Prefs) -ActiveSite $siteFolder
        foreach ($e in $res.Errors) { Add-LogLine -Message $e }
        if (@($res.Rows).Count -eq 0) { $txtSource.Text = ''; [void](Show-ThemedMessage -Owner $dlg -Title 'Import List' -Message 'No update was found. Run Check ConfigMgr in App Packager first.' -Buttons OK -Icon Info); return }
        $srcLines = @($res.Sources | ForEach-Object { 'Source: ' + (Format-RolloutSourceText -Source $_) })
        if (@($res.Sources | Where-Object { $_.IsStale }).Count -gt 0) { $srcLines += ('Some data is older than {0}. It is shown and not blocked.' -f (Get-DhStaleLimitText)) }
        $txtSource.Text = ($srcLines -join [Environment]::NewLine)
        foreach ($l in $srcLines) { Add-LogLine -Message ('Check Results: ' + $l) }
        $lines = @('Application,NewVersion,InstalledSoftwareName,Role') + @($res.Rows | ForEach-Object { '"{0}","{1}","{2}","{3}"' -f $_.Application, $_.NewVersion, $_.SoftwareName, $_.Role })
        $txtList.Text = ($lines -join [Environment]::NewLine)
    })
    $btnOK.Add_Click({
        if ([string]::IsNullOrWhiteSpace($txtList.Text)) {
            [void](Show-ThemedMessage -Owner $dlg -Title 'Import List' -Message 'The list is empty.' -Buttons OK -Icon Info)
            return
        }
        $script:RolloutDialogResult = [string]$txtList.Text
        $dlg.Close()
    })
    $btnCancel.Add_Click({ $script:RolloutDialogResult = $null; $dlg.Close() })
    $dlg.Add_Loaded({ $txtList.Focus() })
    [void]$dlg.ShowDialog()
    return $script:RolloutDialogResult
}

function Get-RolloutInputRow {
    <#
    .SYNOPSIS
        Commits the pending edit and returns the grid rows as input rows.
    #>
    try { [void]$dgRoRows.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) } catch { $null = $_ }
    return @($script:RolloutRows | ForEach-Object { $_ })
}

function Invoke-RolloutPreview {
    $ui = Get-RolloutSettingsFromUi
    if (@($ui.Errors).Count -gt 0) {
        [void](Show-ThemedMessage -Owner $window -Title 'Update Rollout' -Message ("Fix the settings:`n" + (Format-RingMessageList $ui.Errors)) -Buttons OK -Icon Error)
        return
    }
    $rows = @(Get-RolloutInputRow)
    if ($rows.Count -eq 0) { Add-LogLine -Message 'Add applications first.'; Set-StatusText -Text 'No applications.'; return }
    $plan = New-RolloutPlan -Rows $rows -Settings $ui.Settings
    if (@($plan.Errors).Count -gt 0) {
        foreach ($e in $plan.Errors) { Add-LogLine -Message ('Plan: ' + $e) }
        [void](Show-ThemedMessage -Owner $window -Title 'Update Rollout' -Message ("The plan has errors:`n" + (Format-RingMessageList $plan.Errors)) -Buttons OK -Icon Error)
        Set-StatusText -Text 'The plan has errors.'
        return
    }
    if (-not (Connect-IfNeeded)) { return }
    $script:RolloutRun = $null
    $script:RolloutPlan = $null
    $script:RolloutPlanRows.Clear()
    foreach ($it in $plan.Items) { $script:RolloutPlanRows.Add($it) }
    Update-RolloutGrids
    Set-StatusText -Text 'Checking the plan...'
    $work = Invoke-DhWork -ReadOnly -Title 'Preview Plan' -Message 'Checking the plan...' `
        -ArgumentList ([object[]]@($plan.Items)), $ui.Settings -ScriptBlock {
            param($State, $Items, $Settings)
            [void](Invoke-DhRolloutCheck -State $State -Items $Items -Settings $Settings)
        }
    if (Show-DhReadFailure -Work $work -Action 'Plan preview') {
        $script:RolloutPlanRows.Clear()
        Update-RolloutButtons
        return
    }
    $okAll = [bool]$work.Result.Ok
    $testOk = [bool]$work.Result.TestOk
    Update-RolloutGrids
    $script:RolloutPlan = @{ Items = @($plan.Items); Settings = $ui.Settings; Ok = $okAll; TestOk = $testOk }
    foreach ($it in $plan.Items | Where-Object { $_.Status -eq 'Blocked' }) { Add-LogLine -Message ('Blocked: {0} ({1}): {2}' -f $it.Application, $it.CollectionName, $it.Message) }
    Update-RolloutButtons
    if ($okAll) { Set-StatusText -Text ('Plan ready: {0} item(s). Nothing was created.' -f @($plan.Items).Count) }
    elseif ($testOk) { Set-StatusText -Text 'The test items pass. Some production items are blocked; see Details.' }
    else { Set-StatusText -Text 'Blocked items found. Fix them, then preview again.' }
}

function Invoke-RolloutStepRun {
    <#
    .SYNOPSIS
        Runs the given items of a stage in order in the background. A failed item stops the stage; Cancel stops before
        the next item. The items after the stop stay Planned. Returns Done (the number of items that are Done),
        Cancelled and Failed.
    #>
    param(
        [Parameter(Mandatory)][array]$Items,
        [Parameter(Mandatory)][System.Collections.IDictionary]$Settings,
        [Parameter(Mandatory)]$Schedule,
        [Parameter(Mandatory)][string]$RunId,
        [Parameter(Mandatory)][bool]$DryRun,
        $Run
    )
    $work = Invoke-DhWork -Title 'Update Rollout' -Message 'Running the items...' `
        -ArgumentList ([object[]]@($Items)), $Settings, $Schedule, $RunId, $script:DeploymentAuditLog, (Get-RolloutRunFolder), $DryRun, $Run -ScriptBlock {
            param($State, $Items, $Settings, $Schedule, $RunId, $AuditLogPath, $RunFolder, $DryRun, $Run)
            [void](Invoke-DhRolloutStage -State $State -Items $Items -Settings $Settings -Schedule $Schedule -RunId $RunId `
                -AuditLogPath $AuditLogPath -RunFolder $RunFolder -DryRun $DryRun -Run $Run)
        }
    $out = $work.Result
    $done = if ($out) { [int]$out.Done } else { 0 }
    $cancelled = (-not $work.Error) -and ((-not $out) -or [bool]$out.Cancelled)
    if ($work.Error) {
        $current = @($Items | Where-Object { $out -and [int]$_.Index -eq [int]$out.Current })
        $unknown = ''
        if ($current.Count) {
            $current[0].Status = 'Failed'
            $current[0].Message = 'The run stopped by an error during this item. Check the console before you run it again.'
            $unknown = (" The result of item {0} ({1}) is not known; check its collection in the console." -f $current[0].Index, $current[0].CollectionName)
        }
        Add-LogLine -Message ('The stage stopped: {0}.{1} {2} of {3} item(s) are done.' -f (Get-DhWorkErrorText -Work $work), $unknown, $done, $Items.Count)
    }
    elseif ($cancelled) {
        $notRun = @(if ($out) { $out.NotRun } else { $Items | ForEach-Object { [int]$_.Index } })
        Add-LogLine -Message ('Cancelled: {0} of {1} item(s) done. Not run: item(s) {2}. {3}' -f $done, $Items.Count, ($notRun -join ', '),
            $(if ($DryRun) { 'Dry run: nothing was created.' } else { 'The objects that were created stay in Configuration Manager.' }))
    }
    Update-RolloutGrids
    return @{ Done = $done; Cancelled = $cancelled; Failed = [bool]$work.Error }
}

function Invoke-RolloutStep1 {
    $plan = $script:RolloutPlan
    if (-not $plan -or -not $plan.TestOk) { Add-LogLine -Message 'Run Preview Plan first.'; return }
    $dry = ($chkRoDryRun.IsChecked -eq $true)
    $settings = $plan.Settings
    $testSched = Get-RolloutSchedule -Stage Test -Settings $settings
    $prodSched = Get-RolloutSchedule -Stage Prod -Settings $settings
    $why = Test-RolloutSchedule -Schedule $testSched
    if (-not $why) { $why = Test-RolloutSchedule -Schedule $prodSched }
    if ($why) { [void](Show-ThemedMessage -Owner $window -Title 'Update Rollout' -Message $why -Buttons OK -Icon Error); return }
    $testItems = @($plan.Items | Where-Object { $_.Stage -eq 'Test' })
    $prodCount = @($plan.Items | Where-Object { $_.Stage -eq 'Prod' }).Count
    $lines = foreach ($it in $testItems) { Format-RolloutPlanLine -Item $it -Schedule $testSched }
    if (-not $dry) {
        if (-not (Test-DeploymentAuditReady)) { return }
        $msg = ("Step 1 creates {0} test deployment(s). {1} production item(s) wait for Step 2.`n`n{2}`n`nA run file with the full plan is saved in {3}.`n`nContinue?" -f $testItems.Count, $prodCount, ($lines -join "`n"), (Get-RolloutRunFolder))
        $confirm = Show-ThemedMessage -Owner $window -Title 'Confirm Step 1' -Message $msg -Buttons OKCancel -Icon Question
        if ($confirm -ne 'OK') { Add-LogLine -Message 'Step 1 cancelled by user.'; return }
    }
    $runId = New-RolloutRunId
    $run = [PSCustomObject]@{ RunId = $runId; Created = (Get-Date -Format 'yyyy-MM-ddTHH:mm:ss'); State = 'Planned'; Settings = $settings; Items = @($plan.Items) }
    Add-LogLine -Message ('Rollout run {0}: step 1, {1} item(s){2}.' -f $runId, $testItems.Count, $(if ($dry) { ', dry run' } else { '' }))
    $stage = Invoke-RolloutStepRun -Items $testItems -Settings $settings -Schedule $testSched -RunId $runId -DryRun $dry -Run $run
    $done = $stage.Done
    if ($dry) { Set-StatusText -Text $(if ($stage.Failed) { 'Dry run stopped by an error. Nothing was created. See the log.' } elseif ($stage.Cancelled) { 'Dry run cancelled. Nothing was created.' } else { 'Dry run finished. Nothing was created.' }); return }
    if ($done -eq $testItems.Count) { $run.State = 'TestDone' }
    try { [void](Save-RolloutRun -Folder (Get-RolloutRunFolder) -Run $run) } catch { Add-LogLine -Message 'The run file could not be written.' }
    $script:RolloutRun = $run
    $script:RolloutPlan = $null
    Update-RolloutRunCombo
    Update-RolloutButtons
    if ($done -eq $testItems.Count) {
        Set-StatusText -Text ('Step 1 done: {0} test deployment(s). Check the results, then run Step 2.' -f $done)
        [void](Show-ThemedMessage -Owner $window -Title 'Step 1 Done' -Message ("Created {0} of {0} test deployment(s). Run ID {1}.`n`nWhen the test is good, select Step 2: Create Production. The run is saved, so Step 2 can run later." -f $done, $runId) -Buttons OK -Icon Info)
    }
    elseif ($stage.Cancelled) {
        Set-StatusText -Text ('Step 1 cancelled after {0} of {1} item(s).' -f $done, $testItems.Count)
        [void](Show-ThemedMessage -Owner $window -Title 'Step 1 Cancelled' -Message ("Step 1 was cancelled after {0} of {1} item(s). The other test items were not run. See the Details column and the log.`n`nThe created objects stay in Configuration Manager. Step 2 stays blocked until every test item is done." -f $done, $testItems.Count) -Buttons OK -Icon Warn)
    }
    else {
        Set-StatusText -Text ('Step 1 stopped after {0} of {1} item(s).' -f $done, $testItems.Count)
        [void](Show-ThemedMessage -Owner $window -Title 'Step 1 Stopped' -Message ("Step 1 stopped after {0} of {1} item(s). See the Details column and the log.`n`nStep 2 stays blocked until every test item is done." -f $done, $testItems.Count) -Buttons OK -Icon Error)
    }
}

function Invoke-RolloutStep2 {
    $run = $script:RolloutRun
    if (-not $run) { Add-LogLine -Message 'Open a run first.'; return }
    $pending = @(Get-RolloutProdItem -Run $run)
    if ($pending.Count -eq 0) { Add-LogLine -Message 'No production item can run. Every test item must be done first.'; return }
    $dry = ($chkRoDryRun.IsChecked -eq $true)
    $settings = ConvertTo-RolloutSettings -Prefs $run.Settings
    $sched = Get-RolloutSchedule -Stage Prod -Settings $settings
    $why = Test-RolloutSchedule -Schedule $sched
    if ($why) { [void](Show-ThemedMessage -Owner $window -Title 'Update Rollout' -Message $why -Buttons OK -Icon Error); return }
    if (-not (Connect-IfNeeded)) { return }
    # The checks run on copies: a check that is cancelled must leave the items of the run as they are.
    $copies = [object[]]@($pending | ForEach-Object { $_.PSObject.Copy() })
    $check = Invoke-DhWork -ReadOnly -Title 'Step 2' -Message 'Checking the production items...' -ArgumentList $copies, $settings -ScriptBlock {
        param($State, $Items, $Settings)
        $summary = Invoke-DhRolloutCheck -State $State -Items $Items -Settings $Settings
        $State['Result'] = @{ Ok = $summary.Ok; Items = $Items }
    }
    if (Show-DhReadFailure -Work $check -Action 'Step 2 check') { return }
    $okAll = [bool]$check.Result.Ok
    for ($i = 0; $i -lt $pending.Count; $i++) {
        foreach ($property in 'Status', 'Message', 'Exists', 'CollectionId', 'CollectionName', 'MemberCount') { $pending[$i].$property = $check.Result.Items[$i].$property }
    }
    Update-RolloutGrids
    if (-not $okAll) {
        $bad = @($pending | Where-Object { $_.Status -eq 'Blocked' } | ForEach-Object { '{0}: {1}' -f $_.CollectionName, $_.Message })
        foreach ($b in $bad) { Add-LogLine -Message ('Blocked: ' + $b) }
        [void](Show-ThemedMessage -Owner $window -Title 'Step 2 Blocked' -Message ("These items fail the checks. Nothing was created.`n" + (Format-RingMessageList $bad)) -Buttons OK -Icon Error)
        Set-StatusText -Text 'Step 2 blocked by the checks.'
        return
    }
    $lines = foreach ($it in $pending) { Format-RolloutPlanLine -Item $it -Schedule $sched }
    if (-not $dry) {
        if (-not (Test-DeploymentAuditReady)) { return }
        $msg = ("Step 2 creates {0} production deployment(s) of run {1}:`n`n{2}`n`nContinue?" -f $pending.Count, $run.RunId, ($lines -join "`n"))
        $confirm = Show-ThemedMessage -Owner $window -Title 'Confirm Step 2' -Message $msg -Buttons OKCancel -Icon Question
        if ($confirm -ne 'OK') { Add-LogLine -Message 'Step 2 cancelled by user.'; return }
    }
    Add-LogLine -Message ('Rollout run {0}: step 2, {1} item(s){2}.' -f $run.RunId, $pending.Count, $(if ($dry) { ', dry run' } else { '' }))
    $stage = Invoke-RolloutStepRun -Items $pending -Settings $settings -Schedule $sched -RunId ([string]$run.RunId) -DryRun $dry -Run $run
    $done = $stage.Done
    if ($dry) { Set-StatusText -Text $(if ($stage.Failed) { 'Dry run stopped by an error. Nothing was created. See the log.' } elseif ($stage.Cancelled) { 'Dry run cancelled. Nothing was created.' } else { 'Dry run finished. Nothing was created.' }); return }
    if (@(Get-RolloutProdItem -Run $run).Count -eq 0 -and @($run.Items | Where-Object { $_.Stage -eq 'Prod' -and $_.Status -ne 'Done' }).Count -eq 0) { $run.State = 'Closed' }
    try { [void](Save-RolloutRun -Folder (Get-RolloutRunFolder) -Run $run) } catch { Add-LogLine -Message 'The run file could not be written.' }
    Update-RolloutRunCombo
    Update-RolloutButtons
    if ($done -eq $pending.Count) {
        Set-StatusText -Text ('Step 2 done: {0} production deployment(s).' -f $done)
        [void](Show-ThemedMessage -Owner $window -Title 'Step 2 Done' -Message ("Created {0} of {0} production deployment(s). Run ID {1}." -f $done, $run.RunId) -Buttons OK -Icon Info)
    }
    elseif ($stage.Cancelled) {
        Set-StatusText -Text ('Step 2 cancelled after {0} of {1} item(s).' -f $done, $pending.Count)
        [void](Show-ThemedMessage -Owner $window -Title 'Step 2 Cancelled' -Message ("Step 2 was cancelled after {0} of {1} item(s). The other items were not run and stay planned. See the Details column and the log.`n`nThe created objects stay in Configuration Manager. Open the run again to continue." -f $done, $pending.Count) -Buttons OK -Icon Warn)
    }
    else {
        Set-StatusText -Text ('Step 2 stopped after {0} of {1} item(s).' -f $done, $pending.Count)
        [void](Show-ThemedMessage -Owner $window -Title 'Step 2 Stopped' -Message ("Step 2 stopped after {0} of {1} item(s). See the Details column and the log.`n`nThe created objects stay in Configuration Manager. Open the run again to continue." -f $done, $pending.Count) -Buttons OK -Icon Error)
    }
}

$script:ShowRolloutView = {
    $script:CurrentType = 'Rollout'
    $formPane.Visibility         = [System.Windows.Visibility]::Collapsed
    $ringPane.Visibility         = [System.Windows.Visibility]::Collapsed
    $rolloutPane.Visibility      = [System.Windows.Visibility]::Visible
    $pnlApplyTemplate.Visibility = [System.Windows.Visibility]::Collapsed
    $txtModuleHeader.Text    = 'Update Rollout'
    $txtModuleSubheader.Text = 'Make collections of devices below the new version, then deploy the new version: test first, then production.'
    if (-not $script:RolloutViewInitialized) {
        $script:RolloutViewInitialized = $true
        Update-RolloutSettingsUi
        Update-RolloutRunCombo
        Update-RolloutButtons
    }
    Set-StatusText -Text 'Viewing Update Rollout.'
}

$btnRollout.Add_Click({ & $script:ShowRolloutView })

foreach ($tb in @($txtRoTemplate, $txtRoFolder, $txtRoLimitServer, $txtRoLimitWorkstation, $txtRoLimitTest, $txtRoTestCollection, $txtRoRefresh, $txtRoDelay, $txtRoTestDeadline, $txtRoProdDeadline)) {
    $tb.Add_LostFocus({ Save-RolloutSettingsFromUi })
    $tb.Add_TextChanged({ if (-not $script:RolloutSuppress) { Reset-RolloutPlan } })
}
$cboRoNotification.Add_SelectionChanged({ if (-not $script:RolloutSuppress) { Save-RolloutSettingsFromUi; Reset-RolloutPlan } })
$dgRoRows.Add_CellEditEnding({ if (-not $script:RolloutSuppress) { Reset-RolloutPlan } })

$btnRoAdd.Add_Click({
    if (-not (Connect-IfNeeded)) { return }
    $picked = Show-RolloutAppDialog -Owner $window
    if (-not $picked) { return }
    $s = (Get-RolloutSettingsFromUi).Settings
    $rows = foreach ($a in @($picked)) {
        $ver = [string]$a.SoftwareVersion
        $new = if ($null -ne (ConvertTo-RolloutVersionPart -Version $ver)) { $ver } else { '' }
        New-RolloutRow -Application ([string]$a.LocalizedDisplayName) -NewVersion $new -Role ([string]$s.RolloutDefaultRole) -CurrentVersion $ver
    }
    $n = Add-RolloutRowSet -Rows @($rows)
    Add-LogLine -Message ('Added {0} application(s). Check the new versions and the software names.' -f $n)
    Set-StatusText -Text ('{0} application(s) added.' -f $n)
})

$btnRoImport.Add_Click({
    $text = Show-RolloutImportDialog -Owner $window
    if ($null -eq $text) { return }
    $s = (Get-RolloutSettingsFromUi).Settings
    $r = ConvertFrom-RolloutList -Text $text -DefaultRole ([string]$s.RolloutDefaultRole)
    foreach ($e in $r.Errors) { Add-LogLine -Message ('Import: ' + $e) }
    $n = Add-RolloutRowSet -Rows @($r.Rows)
    Add-LogLine -Message ('Imported {0} row(s); {1} line(s) refused.' -f $n, @($r.Errors).Count)
    if (@($r.Errors).Count -gt 0) {
        [void](Show-ThemedMessage -Owner $window -Title 'Import List' -Message ("Imported {0} row(s). These lines were refused:`n{1}" -f $n, (Format-RingMessageList $r.Errors)) -Buttons OK -Icon Warn)
    }
    Set-StatusText -Text ('{0} row(s) imported.' -f $n)
})

$btnRoRemove.Add_Click({
    $sel = @($dgRoRows.SelectedItems)
    foreach ($r in $sel) { [void]$script:RolloutRows.Remove($r) }
    Update-RolloutGrids
    Reset-RolloutPlan
    Set-StatusText -Text ('{0} row(s) removed.' -f $sel.Count)
})

$btnRoLookup.Add_Click({
    $targets = @($dgRoRows.SelectedItems)
    if ($targets.Count -eq 0) { $targets = @(Get-RolloutInputRow) }
    if ($targets.Count -eq 0) { Add-LogLine -Message 'Add applications first.'; return }
    if (-not (Connect-IfNeeded)) { return }
    $names = [string[]]@($targets | ForEach-Object { [string]$_.Application } | Select-Object -Unique)
    $work = Invoke-DhWork -ReadOnly -Title 'Software Names' -Message 'Reading the software names...' -ArgumentList (, $names) -ScriptBlock {
        param($State, $Names)
        [void](Get-DhRolloutSoftwareName -State $State -Application $Names)
    }
    if (Show-DhReadFailure -Work $work -Action 'Software name lookup') { return }
    foreach ($r in $targets) {
        $sug = $work.Result[[string]$r.Application]
        if (-not $sug) { continue }
        $r.SoftwareName = [string]$sug.Name
        Add-LogLine -Message ("Software name of '{0}': {1} (from {2})." -f $r.Application, $sug.Name, $sug.Source.ToLowerInvariant())
    }
    Update-RolloutGrids
    Reset-RolloutPlan
    Set-StatusText -Text 'Software names read. Check them before you preview the plan.'
})

$btnRoPreview.Add_Click({ Invoke-RolloutPreview })
$btnRoStep1.Add_Click({ Invoke-RolloutStep1 })
$btnRoStep2.Add_Click({ Invoke-RolloutStep2 })

$btnRoOpenRun.Add_Click({
    $i = $cboRoRuns.SelectedIndex
    if ($i -lt 0 -or $i -ge @($script:RolloutRunFiles).Count) { Add-LogLine -Message 'No saved run to open.'; return }
    try { $run = Read-RolloutRun -Path ([string]$script:RolloutRunFiles[$i].Path) }
    catch { Add-LogLine -Message (Get-UserErrorText -ErrorRecord $_ -Fallback 'The run file could not be read.'); return }
    $script:RolloutRun = $run
    $script:RolloutPlan = $null
    $script:RolloutPlanRows.Clear()
    foreach ($it in $run.Items) { $script:RolloutPlanRows.Add($it) }
    Update-RolloutGrids
    Update-RolloutButtons
    Add-LogLine -Message ('Opened run {0}.' -f $run.RunId)
    Set-StatusText -Text ('Run {0} opened.' -f $run.RunId)
})

# =============================================================================
# Wire handlers
# =============================================================================
function Show-FailedApplicationDeploymentDevicesDialog {
    param([Parameter(Mandatory)]$Owner)

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Failed Devices"
    Width="1040" Height="680"
    MinWidth="760" MinHeight="500"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    ShowIconOnTitleBar="False"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <DataGrid x:Name="dgDeployments" Grid.Row="0"
                  AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False" IsReadOnly="True"
                  SelectionMode="Single" SelectionUnit="FullRow" GridLinesVisibility="Horizontal"
                  HeadersVisibility="Column" RowHeaderWidth="0" BorderThickness="1"
                  BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                  RowStyle="{StaticResource GridRowStyle}" CellStyle="{StaticResource GridCellStyle}" ColumnHeaderHeight="28">
            <DataGrid.Columns>
                <DataGridTextColumn Header="Application" Binding="{Binding Application}" Width="*"/>
                <DataGridTextColumn Header="Collection" Binding="{Binding Collection}" Width="*"/>
                <DataGridTextColumn Header="Purpose" Binding="{Binding Purpose}" Width="100"/>
                <DataGridTextColumn Header="Failed Devices" Binding="{Binding FailedDevices}" Width="110"/>
                <DataGridTextColumn Header="Assignment ID" Binding="{Binding AssignmentID}" Width="110"/>
            </DataGrid.Columns>
        </DataGrid>
        <TextBlock x:Name="txtStatus" Grid.Row="1" FontSize="11" Margin="0,8,0,8"
                   Foreground="{DynamicResource MahApps.Brushes.Gray1}" Text="Select a deployment to list failed devices."/>
        <DataGrid x:Name="dgDevices" Grid.Row="2"
                  AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False" IsReadOnly="True"
                  SelectionMode="Single" SelectionUnit="FullRow" GridLinesVisibility="Horizontal"
                  HeadersVisibility="Column" RowHeaderWidth="0" BorderThickness="1"
                  BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                  RowStyle="{StaticResource GridRowStyle}" CellStyle="{StaticResource GridCellStyle}" ColumnHeaderHeight="28">
            <DataGrid.Columns>
                <DataGridTextColumn Header="Device" Binding="{Binding MachineName}" Width="*"/>
                <DataGridTextColumn Header="User" Binding="{Binding UserName}" Width="*"/>
                <DataGridTextColumn Header="Deployment Type" Binding="{Binding DeploymentType}" Width="*"/>
                <DataGridTextColumn Header="Failure" Binding="{Binding Failure}" Width="170"/>
                <DataGridTextColumn Header="Error Code" Binding="{Binding ErrorCodeHex}" Width="110"/>
                <DataGridTextColumn Header="Error Text" Binding="{Binding ErrorText}" Width="2*" MinWidth="120">
                    <DataGridTextColumn.ElementStyle>
                        <Style TargetType="TextBlock">
                            <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
                            <Setter Property="ToolTip" Value="{Binding ErrorText}"/>
                            <Style.Triggers>
                                <Trigger Property="Text" Value="">
                                    <Setter Property="ToolTip" Value="{x:Null}"/>
                                </Trigger>
                            </Style.Triggers>
                        </Style>
                    </DataGridTextColumn.ElementStyle>
                </DataGridTextColumn>
                <DataGridTextColumn Header="Started" Binding="{Binding StartTime}" Width="160"/>
            </DataGrid.Columns>
        </DataGrid>
        <DockPanel Grid.Row="3" Margin="0,12,0,0">
            <Button x:Name="btnRefresh" DockPanel.Dock="Left" Content="Refresh Deployments" Margin="0"
                    Style="{StaticResource DialogButton}" ToolTip="Reload deployments with failed device status from the site."/>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button x:Name="btnExport" Content="Export CSV..." IsEnabled="False" Margin="0,0,8,0"
                        Style="{StaticResource DialogAccentButton}" ToolTip="Save the selected deployment's failed devices to CSV."/>
                <Button x:Name="btnClose" Content="Close" IsCancel="True" Margin="0"
                        Style="{StaticResource DialogButton}" ToolTip="Close this list."/>
            </StackPanel>
        </DockPanel>
    </Grid>
</Controls:MetroWindow>
'@

    [xml]$xml = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader = New-Object System.Xml.XmlNodeReader $xml
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader)
    Install-TitleBarDragFallback -Window $dlg
    $dlg.Owner = $Owner
    Set-DialogTheme -Dialog $dlg

    $dgDeployments = $dlg.FindName('dgDeployments')
    $dgDevices = $dlg.FindName('dgDevices')
    $txtStatus = $dlg.FindName('txtStatus')
    $btnRefresh = $dlg.FindName('btnRefresh')
    $btnExport = $dlg.FindName('btnExport')
    $btnClose = $dlg.FindName('btnClose')
    $state = @{ Devices = @() }

    $loadDevices = {
        $deployment = $dgDeployments.SelectedItem
        $dgDevices.ItemsSource = @()
        $state.Devices = @()
        $btnExport.IsEnabled = $false
        if (-not $deployment) {
            $txtStatus.Text = 'Select a deployment to list failed devices.'
            return
        }
        $work = Invoke-DhWork -Title 'Failed Devices' -Message 'Reading failed devices from the site...' -ReadOnly -Owner $dlg `
            -ArgumentList @([string]$deployment.AssignmentUniqueID) -ScriptBlock {
                param($State, $AssignmentUniqueID)
                Invoke-DhFailedApplicationDeploymentDevicesWorker -State $State -AssignmentUniqueID $AssignmentUniqueID
            }
        if ($work.Abandoned -or $work.CancelRequested) {
            $txtStatus.Text = 'Failed device read cancelled.'
            return
        }
        if ($work.Error) {
            $txtStatus.Text = Get-DhWorkErrorText -Work $work -Fallback 'Failed devices could not be read. See the log file.'
            return
        }
        $state.Devices = @($work.Result)
        $dgDevices.ItemsSource = $state.Devices
        $state.DeviceCount = Get-DhUniqueMachineCount -Rows $state.Devices
        $txtStatus.Text = if ($state.Devices.Count -eq 0) { 'No failed device records were returned for this deployment.' } else { '{0} failed record(s) across {1} device(s).' -f $state.Devices.Count, $state.DeviceCount }
        $btnExport.IsEnabled = $state.Devices.Count -gt 0
    }

    $loadDeployments = {
        $dgDeployments.ItemsSource = @()
        $dgDevices.ItemsSource = @()
        $state.Devices = @()
        $btnExport.IsEnabled = $false
        $work = Invoke-DhWork -Title 'Failed Devices' -Message 'Reading deployments with failed status from the site...' -ReadOnly -Owner $dlg `
            -ScriptBlock {
                param($State)
                Invoke-DhFailedApplicationDeploymentListWorker -State $State
            }
        if ($work.Abandoned -or $work.CancelRequested) {
            $txtStatus.Text = 'Failed deployment read cancelled.'
            return
        }
        if ($work.Error) {
            $txtStatus.Text = Get-DhWorkErrorText -Work $work -Fallback 'Failed deployments could not be read. See the log file.'
            return
        }
        $dgDeployments.ItemsSource = @($work.Result)
        $txtStatus.Text = if (@($work.Result).Count -eq 0) { 'No application deployments with failed devices were found.' } else { 'Select a deployment to list failed devices.' }
    }

    $dgDeployments.Add_SelectionChanged({ & $loadDevices })
    $btnRefresh.Add_Click({ & $loadDeployments })
    $btnExport.Add_Click({
        if ($state.Devices.Count -eq 0) { return }
        $deployment = $dgDeployments.SelectedItem
        $safeName = ([string]$deployment.Application -replace '[^A-Za-z0-9._-]+', '-')
        $dlgSave = New-Object System.Windows.Forms.SaveFileDialog
        $dlgSave.Title = 'Export Failed Devices as CSV'
        $dlgSave.Filter = 'CSV Files (*.csv)|*.csv'
        $dlgSave.FileName = ('failed-devices-{0}-{1}.csv' -f $safeName, (Get-Date -Format 'yyyyMMdd-HHmmss'))
        if ($dlgSave.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            try {
                Export-DhFailedApplicationDeploymentDevicesCsv -Records $state.Devices -OutputPath $dlgSave.FileName
                Add-LogLine -Message ('Exported failed devices CSV: {0}' -f $dlgSave.FileName)
                $txtStatus.Text = ('Exported {0} failed record(s) across {1} device(s).' -f $state.Devices.Count, $state.DeviceCount)
            }
            catch {
                $message = Get-UserErrorText -ErrorRecord $_ -Fallback 'The CSV file could not be written.'
                [void](Show-ThemedMessage -Owner $dlg -Title 'Export Failed Devices' -Message $message -Buttons OK -Icon Error)
            }
        }
    })
    $btnClose.Add_Click({ $dlg.Close() })
    $dlg.Add_Loaded({ & $loadDeployments })
    [void]$dlg.ShowDialog()
}

$btnApps.Add_Click({          & $script:SetCurrentType 'Apps' })
$btnFailedDevices.Add_Click({ Show-FailedApplicationDeploymentDevicesDialog -Owner $window })
$btnPackages.Add_Click({      & $script:SetCurrentType 'Packages' })
$btnTaskSequences.Add_Click({ & $script:SetCurrentType 'TaskSequences' })
$btnSUG.Add_Click({           & $script:SetCurrentType 'SUG' })
$btnRings.Add_Click({         & $script:ShowRingView })

$btnOptions.Add_Click({
    Show-OptionsDialog -Owner $window -InitialSection 'Connection'
    Update-FooterSite
})

$radRequired.Add_Checked({
    $lblDeadline.Visibility = [System.Windows.Visibility]::Visible
    $dtpDeadline.Visibility = [System.Windows.Visibility]::Visible
    # pnlRequiredOptions is Apps-only now. TS/SUG/Packages each own
    # their Required-extras checkboxes inside their own Grid.Row=9
    # panels (chkTs* / chkSug* / chkPkg*). Gating here prevents
    # overlap when CurrentType isn't Apps.
    if ($script:CurrentType -eq 'Apps') {
        $pnlRequiredOptions.Visibility = [System.Windows.Visibility]::Visible
    }
})

$radAvailable.Add_Checked({
    $lblDeadline.Visibility = [System.Windows.Visibility]::Collapsed
    $dtpDeadline.Visibility = [System.Windows.Visibility]::Collapsed
    $pnlRequiredOptions.Visibility = [System.Windows.Visibility]::Collapsed
})

$btnBrowseTarget.Add_Click({
    if (-not (Connect-IfNeeded)) { return }
    switch ($script:CurrentType) {
        'Apps' {
            $picked = Show-BrowseDialog -Owner $window -Title 'Browse Applications' `
                -Watermark 'Filter by name, version, or CI ID' `
                -Type 'Apps' -NameProperty 'LocalizedDisplayName'
            if ($picked) {
                $txtTargetName.Text = $picked
                Add-LogLine -Message ('Selected application: {0}' -f $picked)
            }
        }
        'Packages' {
            $picked = Show-BrowseDialog -Owner $window -Title 'Browse Packages' `
                -Watermark 'Filter by name, package ID, manufacturer, or version' `
                -Type 'Packages' -NameProperty 'Name'
            if ($picked) {
                $txtTargetName.Text = $picked
                Add-LogLine -Message ('Selected package: {0}' -f $picked)
                Update-PackageProgramList -PackageName $picked
            }
        }
        'TaskSequences' {
            $picked = Show-BrowseDialog -Owner $window -Title 'Browse Task Sequences' `
                -Watermark 'Filter by name, package ID, or description' `
                -Type 'TaskSequences' -NameProperty 'Name'
            if ($picked) {
                $txtTargetName.Text = $picked
                Add-LogLine -Message ('Selected task sequence: {0}' -f $picked)
            }
        }
        'SUG' {
            $picked = Show-BrowseDialog -Owner $window -Title 'Browse Software Update Groups' `
                -Watermark 'Filter by name' `
                -Type 'SUG' -NameProperty 'LocalizedDisplayName'
            if ($picked) {
                $txtTargetName.Text = $picked
                Add-LogLine -Message ('Selected SUG: {0}' -f $picked)
            }
        }
        default {
            Add-LogLine -Message ('{0} browse dialog lands in a later session.' -f $script:CurrentType)
        }
    }
})

$btnBrowseCollection.Add_Click({
    if (-not (Connect-IfNeeded)) { return }
    $reload = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift) -ne 0
    $picked = Show-CollectionBrowse -Owner $window -Force:$reload
    if ($picked) {
        $txtCollection.Text = $picked
        Add-LogLine -Message ('Selected collection: {0}' -f $picked)
    }
})

$txtTargetName.Add_TextChanged({
    # Packages: clear program dropdown when target changes (stale program list after a name edit)
    if ($script:CurrentType -eq 'Packages') { $cboProgram.Items.Clear() }
    if ($script:AllChecksPassed) { Reset-ValidationUi }
})
$txtCollection.Add_TextChanged({ if ($script:AllChecksPassed) { Reset-ValidationUi } })
$cboProgram.Add_SelectionChanged({ if ($script:AllChecksPassed) { Reset-ValidationUi } })

$btnDPPicker.Add_Click({ Invoke-DhDpPicker })

$btnDistributeContent.Add_Click({ Invoke-DhDistribute })

$btnValidate.Add_Click({
    switch ($script:CurrentType) {
        'Apps'          { & $script:InvokeAppsValidate }
        'Packages'      { & $script:InvokePackagesValidate }
        'TaskSequences' { & $script:InvokeTaskSequencesValidate }
        'SUG'           { & $script:InvokeSUGValidate }
    }
})

$btnDeploy.Add_Click({
    switch ($script:CurrentType) {
        'Apps'          { & $script:InvokeAppsDeploy }
        'Packages'      { & $script:InvokePackagesDeploy }
        'TaskSequences' { & $script:InvokeTaskSequencesDeploy }
        'SUG'           { & $script:InvokeSUGDeploy }
    }
})

# =============================================================================
# Log drawer polish: context menu (Clear / Copy all)
# =============================================================================
$logContextMenu = New-Object System.Windows.Controls.ContextMenu
$miClearLog = New-Object System.Windows.Controls.MenuItem
$miClearLog.ToolTip = 'Remove all lines from the log pane without changing the log file.'
$miClearLog.Header = 'Clear Log'
$miCopyLog  = New-Object System.Windows.Controls.MenuItem
$miCopyLog.ToolTip = 'Copy all lines of the log pane to the clipboard.'
$miCopyLog.Header  = 'Copy Log to Clipboard'
[void]$logContextMenu.Items.Add($miClearLog)
[void]$logContextMenu.Items.Add($miCopyLog)
$txtLog.ContextMenu = $logContextMenu
$miClearLog.Add_Click({ $txtLog.Clear() })
$miCopyLog.Add_Click({
    if (-not [string]::IsNullOrEmpty($txtLog.Text)) {
        [System.Windows.Clipboard]::SetText($txtLog.Text)
        Set-StatusText -Text 'Log copied to clipboard.'
    }
})

# =============================================================================
# Apply Template combo (main window header)
#
# Combo always has "(Select a template...)" at index 0 as a sentinel so the
# user can pick any template by selecting it from the list. Changing selection
# off the sentinel prefills the form fields from the template. Selecting the
# sentinel is a no-op. Repopulating is idempotent -- the Templates panel calls
# $script:RefreshApplyTemplateCombo after every New / Duplicate / Save /
# Delete so the combo stays in sync without a full app restart.
# =============================================================================
$script:ApplyTemplateSuppress = $false
$script:ApplyTemplateTemplatesDir = Join-Path $PSScriptRoot 'Templates'

$script:RefreshApplyTemplateCombo = {
    $script:ApplyTemplateSuppress = $true
    try {
        $cboApplyTemplate.Items.Clear()
        $sentinel = New-Object System.Windows.Controls.ComboBoxItem
        $sentinel.Content = '(Select a Template...)'
        $sentinel.Tag = $null
        [void]$cboApplyTemplate.Items.Add($sentinel)

        if (Test-Path -LiteralPath $script:ApplyTemplateTemplatesDir) {
            $files = @(Get-ChildItem -LiteralPath $script:ApplyTemplateTemplatesDir -Filter '*.json' -ErrorAction SilentlyContinue | Sort-Object Name)
            foreach ($f in $files) {
                try {
                    $data = (Read-DhBoundedText -Path $f.FullName) | ConvertFrom-Json
                    $name = if ($data.Name) { [string]$data.Name } else { [System.IO.Path]::GetFileNameWithoutExtension($f.Name) }
                    $item = New-Object System.Windows.Controls.ComboBoxItem
                    $item.Content = $name
                    $item.Tag     = $data
                    [void]$cboApplyTemplate.Items.Add($item)
                } catch { Write-Log ('Apply-template combo skipping ' + $f.Name + ': ' + $_) -Level WARN }
            }
        }
        $cboApplyTemplate.SelectedIndex = 0
    } finally {
        $script:ApplyTemplateSuppress = $false
    }
}

# Map notification tag -> index in the main form's $cboNotification (matches
# MainWindow.xaml item order).
$script:NotificationTagIndex = @{
    'DisplayAll'                  = 0
    'DisplaySoftwareCenterOnly'   = 1
    'HideAll'                     = 2
}

$script:ApplyTemplateToForm = {
    param($data)
    # Collection (all four types share $txtCollection)
    if ($data.TargetCollectionName) { $txtCollection.Text = [string]$data.TargetCollectionName }

    # Purpose
    if (([string]$data.DeployPurpose) -eq 'Required') {
        $radRequired.IsChecked = $true
    } else {
        $radAvailable.IsChecked = $true
    }

    # Notification (Apps only -- template still carries it, but main form
    # only exposes it for Apps; safe to set regardless since the control
    # exists and is just hidden for other types)
    $notifTag = [string]$data.UserNotification
    if ($notifTag -and $script:NotificationTagIndex.ContainsKey($notifTag)) {
        $cboNotification.SelectedIndex = $script:NotificationTagIndex[$notifTag]
    }

    # Time basis
    if (([string]$data.TimeBasedOn) -eq 'UTC') {
        $radUtc.IsChecked = $true
    } else {
        $radLocalTime.IsChecked = $true
    }

    # Required-only options. Four parallel sets of checkboxes live on
    # four type-scoped panels (Apps -> pnlRequiredOptions; Packages ->
    # pnlPackageOptions; SUG -> pnlSUGOptions; TS -> pnlTaskSequenceOptions).
    # Set all four from the same template fields so switching Type
    # preserves intent.
    $chkOverrideSW.IsChecked      = [bool]$data.OverrideServiceWindow
    $chkRebootOutSW.IsChecked     = [bool]$data.RebootOutsideServiceWindow
    $chkMetered.IsChecked         = [bool]$data.AllowMeteredConnection
    $chkPkgOverrideSW.IsChecked   = [bool]$data.OverrideServiceWindow
    $chkPkgRebootOutSW.IsChecked  = [bool]$data.RebootOutsideServiceWindow
    $chkPkgMetered.IsChecked      = [bool]$data.AllowMeteredConnection
    $chkSugOverrideSW.IsChecked   = [bool]$data.OverrideServiceWindow
    $chkSugAllowRestart.IsChecked = [bool]$data.RebootOutsideServiceWindow
    $chkSugMetered.IsChecked      = [bool]$data.AllowMeteredConnection
    $chkTsOverrideSW.IsChecked    = [bool]$data.OverrideServiceWindow
    $chkTsRebootOutSW.IsChecked   = [bool]$data.RebootOutsideServiceWindow
    $chkTsMetered.IsChecked       = [bool]$data.AllowMeteredConnection

    # SUG options (checkbox names on the main form)
    $chkBoundaryFallback.IsChecked = if ($null -ne $data.AllowBoundaryFallback) { [bool]$data.AllowBoundaryFallback } else { $true }
    $chkMSFallback.IsChecked       = [bool]$data.AllowMicrosoftUpdate
    $chkFullScan.IsChecked         = if ($null -ne $data.RequirePostRebootFullScan) { [bool]$data.RequirePostRebootFullScan } else { $true }

    # Deadline offset -- only meaningful when Required. If Required and offset > 0,
    # compute Deadline from current Available.
    if ($data.DeployPurpose -eq 'Required' -and $null -ne $data.DefaultDeadlineOffsetHours) {
        $hours = [int]$data.DefaultDeadlineOffsetHours
        if ($hours -gt 0) {
            $base = $dtpAvailable.SelectedDateTime
            if ($null -eq $base) { $base = Get-Date }
            $dtpDeadline.SelectedDateTime = $base.AddHours($hours)
        }
    }

    Add-LogLine -Message ('Template applied: {0}' -f [string]$data.Name)
}

$cboApplyTemplate.Add_SelectionChanged({
    if ($script:ApplyTemplateSuppress) { return }
    if ($cboApplyTemplate.SelectedIndex -le 0) { return }
    $item = $cboApplyTemplate.SelectedItem
    if ($null -eq $item -or $null -eq $item.Tag) { return }
    & $script:ApplyTemplateToForm $item.Tag
})

# =============================================================================
# Window lifecycle
# =============================================================================
$script:SavedDarkTheme = $true
$script:SavedType      = 'Apps'
Restore-WindowState -Window $window -Path (Get-WindowStatePath) -OnStateLoaded {
    param($s)
    $script:SavedDarkTheme = if ($null -ne $s.DarkTheme) { [bool]$s.DarkTheme } else { $true }
    $script:SavedType      = if ($s.CurrentType)         { [string]$s.CurrentType } else { 'Apps' }
}

$window.Add_SourceInitialized({
    if (-not $script:SavedDarkTheme) {
        $toggleTheme.IsOn = $false
    }
    else {
        Set-ButtonTheme -IsDark $true
    }
})

# The view row takes its own height and the log row takes the rest. A window that is smaller than the view scrolls the view:
# the view row gets a MaxHeight of the free height above the minimum log pane.
$script:ContentGrid = $window.FindName('contentGrid')
$script:RowView     = $window.FindName('rowView')
$script:UpdateViewMax = {
    $g = $script:ContentGrid
    if (-not $g -or $g.ActualHeight -le 0) { return }
    $other = 0.0
    foreach ($i in 0, 2, 4) { $other += $g.RowDefinitions[$i].ActualHeight }
    $script:RowView.MaxHeight = [Math]::Max($script:RowView.MinHeight, $g.ActualHeight - $other - $g.RowDefinitions[3].MinHeight)
}
$script:ContentGrid.Add_SizeChanged({ & $script:UpdateViewMax })

$window.Add_Loaded({
    # The first start, with no saved window state, opens maximized: the design size is a 1080p work area.
    if (-not (Test-Path -LiteralPath (Get-WindowStatePath))) { $window.WindowState = [System.Windows.WindowState]::Maximized }
    try {
        Initialize-SuiteFooter -Window $window -StatusName 'txtStatus' -OnOpenOptions {
            Show-OptionsDialog -Owner $window -InitialSection 'Connection'
            Update-FooterSite
        } | Out-Null
    }
    catch { Add-LogLine -Message 'The footer was not set up.' }
    Update-FooterSite
    $null = Start-SuiteSiteWatch -Window $window -Site $script:Site
    if ($script:SavedType -eq 'Rings') {
        & $script:SetCurrentType 'Apps'
        & $script:ShowRingView
    }
    elseif ($script:SavedType -eq 'Rollout') {
        & $script:SetCurrentType 'Apps'
        & $script:ShowRolloutView
    }
    elseif ($script:TypeMeta.ContainsKey($script:SavedType)) {
        & $script:SetCurrentType $script:SavedType
    }
    else {
        & $script:SetCurrentType 'Apps'
    }
    & $script:RefreshApplyTemplateCombo
    Add-LogLine -Message ('Deployment Helper loaded. Site={0} Provider={1}' -f $global:Prefs['SiteCode'], $global:Prefs['SMSProvider'])
    Add-LogLine -Message ('Tool log: {0}' -f $toolLogPath)
    if ($script:Site.Active) { Add-LogLine -Message ('Site {0}; data in {1}' -f $script:Site.SiteFolder, $script:Site.ToolFolder) }
    Set-StatusText -Text 'Ready.'
})

$window.Add_Closing({
    param($s, $e)
    $null = $s
    # A site action in progress is not cut off: the window stays until the action has reported.
    if (Test-SuiteUiWorkActive) { $e.Cancel = $true; return }
    Save-WindowState -Window $window -Path (Get-WindowStatePath) -ExtraState @{
        DarkTheme   = ($toggleTheme.IsOn -eq $true)
        CurrentType = $script:CurrentType
    }
    Stop-BgWork
    Close-SuiteBgRunspace -Runspace $script:BgRunspace
    Close-SuiteBgRunspace -Runspace $script:WorkRunspace
    $script:BgRunspace = $null
    try { Disconnect-CMSite } catch { <# Disconnecting from the CM site when the window closes is cleanup. #> $null = $_ }
})

# =============================================================================
# Show window
# =============================================================================
# Unhandled-exception capture. Normal transcripts don't flush during a
# process-terminating crash, so write directly to a dedicated file from
# both handlers. Two places an unhandled exception can come from:
#   - WPF dispatcher (UI-thread event handlers: SourceInitialized, Loaded,
#     button Click, etc.)
#   - AppDomain (background threads, finalizers, P/Invoke callbacks)
$global:__crashLog = Join-Path $__txDir ('DeploymentHelper-crash-{0}.txt' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))

$__writeCrash = {
    param($Source, $Exception)
    try {
        $lines = @()
        $lines += ('=== ' + $Source + ' @ ' + (Get-Date -Format 'o') + ' ===')
        $lines += ('Type   : ' + $Exception.GetType().FullName)
        $lines += ('Message: ' + $Exception.Message)
        $lines += ('Stack  :')
        $lines += ([string]$Exception.StackTrace).Split([Environment]::NewLine)
        $inner = $Exception.InnerException
        $depth = 1
        while ($inner) {
            $lines += ('--- InnerException depth ' + $depth + ' ---')
            $lines += ('Type   : ' + $inner.GetType().FullName)
            $lines += ('Message: ' + $inner.Message)
            $lines += ('Stack  :')
            $lines += ([string]$inner.StackTrace).Split([Environment]::NewLine)
            $inner = $inner.InnerException
            $depth++
        }
        [System.IO.File]::AppendAllText($global:__crashLog, (($lines -join [Environment]::NewLine) + [Environment]::NewLine))
    } catch { <# Writing the crash log is best-effort, and a failure here must not hide the original error. #> $null = $_ }
}
$global:__writeCrash = $__writeCrash

# WPF dispatcher event uses Add_UnhandledException in PS event syntax.
$window.Dispatcher.Add_UnhandledException({
    param($s, $e)
    & $global:__writeCrash 'DispatcherUnhandledException' $e.Exception
    $e.Handled = $false
})

# AppDomain for non-UI-thread exceptions.
[AppDomain]::CurrentDomain.Add_UnhandledException({
    param($s, $e)
    & $global:__writeCrash 'AppDomainUnhandledException' ([Exception]$e.ExceptionObject)
})

# Suite update notice: one shared daily lookup across the suite tools; the launcher installs.
$null = Start-SuiteUpdateNotice -Path $PSScriptRoot -OnResult { param($u) if ($u.Available) { Add-LogLine ('Suite update available: v{0}. Update from the AppPackager Suite Launcher.' -f $u.Latest) } }
[void]$window.ShowDialog()
