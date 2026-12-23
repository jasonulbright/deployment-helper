<#
.SYNOPSIS
    Core module for Deployment Helper.

.DESCRIPTION
    Import this module to get:
      - Structured logging and ConfigMgr site connection management by using the
        vendored SuiteCommon module (Lib\SuiteCommon)
      - Pre-execution validation (Test-ApplicationExists, Test-ContentDistributed, Test-CollectionValid, Test-CollectionSafe, Test-DuplicateDeployment)
      - Distribution point group management (Get-DPGroupList, Start-ContentDistributionToGroups)
      - Deployment preview and execution (Get-DeploymentPreview, Invoke-ApplicationDeployment)
      - Immutable deployment audit log (Write-DeploymentLog, Get-DeploymentHistory)
      - Deployment templates (Get-DeploymentTemplates)
      - Export to CSV and HTML (Export-DeploymentHistoryCsv, Export-DeploymentHistoryHtml)
      - Ring plans and ring runs (Import-RingPlan, Expand-RingPlan, Test-RingExpansion,
        New-RingRun, Test-RingRunPromotable, Update-RingRunReconcile, Invoke-RingDeployment)

.EXAMPLE
    Import-Module "$PSScriptRoot\Module\DeploymentHelperCommon.psd1" -Force
    Initialize-Logging -LogPath "C:\temp\dh.log"
    Connect-CMSite -SiteCode 'MCM' -SMSProvider 'sccm.domain.com'
#>

# ---------------------------------------------------------------------------
# Shared core (vendored SuiteCommon)
# ---------------------------------------------------------------------------
# Logging (Initialize-Logging, Write-Log), CM connection (Connect-CMSite,
# Disconnect-CMSite, Test-CMConnection, Get-CMConnectionInfo), and settings
# persistence come from the vendored copy at Lib\SuiteCommon\. -Global makes
# the functions resolvable from the shell script and from this module alike;
# the guard keeps a -Force reimport of this module from resetting SuiteCommon
# state mid-session.
if (-not (Get-Module SuiteCommon)) {
    Import-Module (Join-Path $PSScriptRoot '..\Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking
}

# ---------------------------------------------------------------------------
# User-facing error text
# ---------------------------------------------------------------------------

function Get-UserErrorText {
    <#
    .SYNOPSIS
        Returns the text of an error that the window may show.

    .DESCRIPTION
        A message that this tool throws itself (throw 'text') is written for the user and passes
        through. Any other error (a Configuration Manager, WMI, file or .NET exception) is raw
        exception text. It goes to the log file and the caller gets the fallback sentence.
        Every catch block that feeds the window, a dialog or a result property uses this function.
        Only a throw statement of this tool has the category OperationStopped. An engine error, such as
        a method call on $null, is a RuntimeException too, but it has another category and it never shows.
        -LogDetail writes the raw text to the log file. A caller that logs the error itself leaves it out.
    #>
    param(
        [Parameter(Mandatory)]$ErrorRecord,
        [Parameter(Mandatory)][string]$Fallback,
        [switch]$LogDetail
    )
    $ex = $ErrorRecord.Exception
    if ($null -ne $ex -and $ErrorRecord.CategoryInfo.Category -eq [System.Management.Automation.ErrorCategory]::OperationStopped -and
        $ex.GetType().FullName -eq 'System.Management.Automation.RuntimeException' -and $null -eq $ex.InnerException) {
        return [string]$ex.Message
    }
    if ($LogDetail -and $null -ne $ex) { Write-Log ('Error detail kept out of the window: {0}' -f $ex.Message) -Level ERROR }
    return $Fallback
}

function Get-ErrorDetailText {
    <#
    .SYNOPSIS
        Returns the raw text of an error, for the audit record and nothing else.

    .DESCRIPTION
        The audit log is a file. It keeps the reason of a failed deployment. The window never reads this text:
        a result carries it in ErrorDetail, and only the audit record takes it.
    #>
    param([Parameter(Mandatory)]$ErrorRecord)
    if ($null -eq $ErrorRecord.Exception) { return '' }
    return [string]$ErrorRecord.Exception.Message
}

# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------

# The text of the last lookup that failed with an error (not "not found"). Empty when the last lookup ended without an
# error. The shell reads it to tell "the object does not exist" from "the read failed".
$script:LookupFault = ''
function Get-DeploymentLookupFault {
    return [string]$script:LookupFault
}

function Add-SiteValueSnapshot {
    # A ConfigMgr object shows its values only in a session that loaded the ConfigurationManager module.
    # The window session does not load it, so this copies the values to the object in the background session.
    param($InputObject)
    if ($null -eq $InputObject) { return }
    $names = @()
    try { $names = @($InputObject.PropertyNames | Where-Object { $_ }) } catch { return }
    foreach ($name in $names) {
        try { Add-Member -InputObject $InputObject -NotePropertyName $name -NotePropertyValue $InputObject.$name -Force -ErrorAction Stop }
        catch { Write-Log "Site value '$name' not copied: $_" -Level WARN }
    }
}

function Test-ApplicationExists {
    param([Parameter(Mandatory)][string]$ApplicationName)

    $script:LookupFault = ''
    try {
        $app = Invoke-SuiteCMRead -Description "Application lookup '$ApplicationName'" -ScriptBlock { Get-CMApplication -Name $ApplicationName -DisableWildcardHandling -ErrorAction Stop }
        if ($null -eq $app) {
            Write-Log "Application not found: $ApplicationName" -Level WARN
            return $null
        }
        Write-Log "Application found: $ApplicationName v$($app.SoftwareVersion) (PackageID: $($app.PackageID))"
        Add-SiteValueSnapshot -InputObject $app
        return $app
    }
    catch {
        Write-Log "Error querying application '$ApplicationName': $_" -Level ERROR
        $script:LookupFault = 'Could not read application. The log file has the reason.'
        return $null
    }
}

function Search-CMApplicationByName {
    param([Parameter(Mandatory)][string]$SearchText)

    try {
        # @(...) wrap so a single-hit result is still an array; otherwise
        # $apps.Count is $null on exactly-one-match and the log line
        # reads "  result(s)" with the number missing.
        $apps = @(Get-CMApplication -Name "*$SearchText*" -Fast -ErrorAction Stop |
            Select-Object LocalizedDisplayName, SoftwareVersion, CI_ID, DateLastModified |
            Sort-Object LocalizedDisplayName)
        Write-Log "Application search '$SearchText': $($apps.Count) result(s)"
        return $apps
    }
    catch {
        Write-Log "Error searching applications: $_" -Level ERROR
        $script:LookupFault = 'Could not read applications. The log file has the reason.'
        return @()
    }
}

function Search-CMCollectionByName {
    param([Parameter(Mandatory)][string]$SearchText)

    try {
        $cols = @(Get-CMCollection -Name "*$SearchText*" -CollectionType Device -ErrorAction Stop |
            Select-Object Name, CollectionID, MemberCount, LastRefreshTime |
            Sort-Object Name)
        Write-Log "Collection search '$SearchText': $($cols.Count) result(s)"
        return $cols
    }
    catch {
        Write-Log "Error searching collections: $_" -Level ERROR
        $script:LookupFault = 'Could not read collections. The log file has the reason.'
        return @()
    }
}

# ---------------------------------------------------------------------------
# Browse (bulk load + client-side filter)
# ---------------------------------------------------------------------------

function Get-CMBrowseList {
    <#
    .SYNOPSIS
        Returns every object of one type as flat rows for the browse dialogs.
        One provider read per call; the dialogs filter the rows locally.
    #>
    param(
        [Parameter(Mandatory)]
        [ValidateSet('Apps', 'Packages', 'TaskSequences', 'SUG', 'Collections', 'RolloutApps')]
        [string]$Type
    )

    # -Fast skips lazy properties, which then read as empty: SMS_Application
    # PackageID and SMS_TaskSequencePackage BootImageID. The rows carry only
    # properties that -Fast returns.
    $rows = switch ($Type) {
        'Apps' {
            @(Get-CMApplication -Fast -ErrorAction Stop |
                Select-Object LocalizedDisplayName, SoftwareVersion, CI_ID, DateLastModified |
                Sort-Object LocalizedDisplayName)
        }
        'RolloutApps' {
            @(Get-RolloutApplicationList | ForEach-Object { $_ } | Select-Object LocalizedDisplayName, SoftwareVersion, CIVersion, DateLastModified, CI_ID)
        }
        'Packages' {
            @(Get-CMPackage -Fast -ErrorAction Stop |
                Select-Object Name, PackageID, Manufacturer, Version |
                Sort-Object Name)
        }
        'TaskSequences' {
            @(Get-CMTaskSequence -Fast -ErrorAction Stop |
                Select-Object Name, PackageID, Description |
                Sort-Object Name)
        }
        'SUG' {
            @(Get-CMSoftwareUpdateGroup -ErrorAction Stop |
                Select-Object LocalizedDisplayName, NumberOfUpdates, NumberOfExpiredUpdates, DateCreated |
                Sort-Object LocalizedDisplayName)
        }
        'Collections' {
            # One SELECT of plain columns lists every device collection. Get-CMCollection makes one provider round trip for
            # each collection (89 s at 2,000 collections on a LAN).
            @(Invoke-CMWmiQuery -Query 'SELECT CollectionID, Name, MemberCount, LastRefreshTime FROM SMS_Collection WHERE CollectionType = 2' -Option Fast -ErrorAction Stop | ForEach-Object {
                $builtIn = if ($null -ne $_.IsBuiltIn) { [bool]$_.IsBuiltIn } else { ([string]$_.CollectionID) -like 'SMS*' }
                [PSCustomObject]@{
                    Name            = [string]$_.Name
                    CollectionID    = [string]$_.CollectionID
                    MemberCount     = [int]$_.MemberCount
                    LastRefreshTime = $_.LastRefreshTime
                    IsBuiltIn       = $builtIn
                }
            } | Sort-Object Name)
        }
    }

    $rows = @($rows)
    Write-Log "Browse load '$Type': $($rows.Count) object(s)"
    return ,$rows
}

function Get-CMCollectionFolderInfo {
    <#
    .SYNOPSIS
        Returns the device-collection console folders and the
        CollectionID -> folder map. Two CIM reads, independent of row count.
    #>
    param(
        [Parameter(Mandatory)][string]$SMSProvider,
        [Parameter(Mandatory)][string]$SiteCode
    )

    $namespace = "root\sms\site_$SiteCode"

    $folders = @(
        Get-CimInstance -ComputerName $SMSProvider -Namespace $namespace `
            -ClassName SMS_ObjectContainerNode -Filter 'ObjectType = 5000' -ErrorAction Stop |
        ForEach-Object {
            [PSCustomObject]@{
                FolderID = [int]$_.ContainerNodeID
                Name     = [string]$_.Name
                ParentID = [int]$_.ParentContainerNodeID
            }
        }
    )

    $items = @(
        Get-CimInstance -ComputerName $SMSProvider -Namespace $namespace `
            -ClassName SMS_ObjectContainerItem -Filter 'ObjectType = 5000' -ErrorAction Stop
    )
    $map = @{}
    foreach ($i in $items) { $map[[string]$i.InstanceKey] = [int]$i.ContainerNodeID }

    Write-Log "Collection folders: $($folders.Count) folder(s), $($map.Count) placed collection(s)"
    return @{ Folders = $folders; FolderMap = $map }
}

function Add-CollectionFolderId {
    <#
    .SYNOPSIS
        Adds a FolderID property to each collection row. A collection absent
        from the map lives at the tree root (FolderID 0).
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][array]$Collections,
        [hashtable]$FolderMap = @{}
    )

    $out = @(foreach ($c in $Collections) {
        $key = [string]$c.CollectionID
        $fid = if ($FolderMap.ContainsKey($key)) { [int]$FolderMap[$key] } else { 0 }
        $c | Add-Member -MemberType NoteProperty -Name FolderID -Value $fid -Force -PassThru
    })
    return ,$out
}

function Select-BrowseMatch {
    <#
    .SYNOPSIS
        Filters browse rows by a case-insensitive substring over the given
        properties (default: every property). An empty needle returns all
        rows in their original order.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][array]$Items,
        [AllowEmptyString()][AllowNull()][string]$Needle,
        [string[]]$Property
    )

    $needle = ([string]$Needle).Trim()
    if ($needle.Length -eq 0) { return ,@($Items) }

    $out = @(foreach ($item in $Items) {
        $names = if ($Property -and $Property.Count -gt 0) { $Property } else { @($item.PSObject.Properties.Name) }
        $hit = $false
        foreach ($n in $names) {
            $v = $item.$n
            if ($null -eq $v) { continue }
            if (([string]$v).IndexOf($needle, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { $hit = $true; break }
        }
        if ($hit) { $item }
    })
    return ,$out
}

function Test-ContentDistributed {
    param([Parameter(Mandatory)]$Application)

    try {
        $status = Get-CMDistributionStatus -Id $Application.PackageID -ErrorAction Stop
        if ($null -eq $status) {
            Write-Log "No distribution status found for $($Application.LocalizedDisplayName) - content may not be distributed to any distribution point" -Level WARN
            return @{ Targeted = 0; NumberSuccess = 0; NumberInProgress = 0; NumberErrors = 0; IsFullyDistributed = $false }
        }

        $result = @{
            Targeted           = $status.Targeted
            NumberSuccess      = $status.NumberSuccess
            NumberInProgress   = $status.NumberInProgress
            NumberErrors       = $status.NumberErrors
            IsFullyDistributed = ($status.NumberSuccess -ge $status.Targeted -and $status.Targeted -gt 0 -and $status.NumberErrors -eq 0)
        }

        if ($result.IsFullyDistributed) {
            Write-Log "Content fully distributed: $($result.NumberSuccess)/$($result.Targeted) distribution points"
        } else {
            Write-Log ("Content NOT fully distributed: {0}/{1} success, {2} errors, {3} in progress" -f
                $result.NumberSuccess, $result.Targeted, $result.NumberErrors, $result.NumberInProgress) -Level WARN
        }
        return $result
    }
    catch {
        Write-Log "Error checking distribution status: $_" -Level ERROR
        return @{ Targeted = 0; NumberSuccess = 0; NumberInProgress = 0; NumberErrors = 0; IsFullyDistributed = $false; Error = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The distribution status could not be read. See the log file.') }
    }
}

function Get-DPGroupList {
    try {
        $groups = Get-CMDistributionPointGroup -ErrorAction Stop | Sort-Object Name
        Write-Log "Retrieved $($groups.Count) distribution point group(s)"
        return $groups
    }
    catch {
        Write-Log "Error retrieving distribution point groups: $_" -Level ERROR
        return @()
    }
}

function Start-ContentDistributionToGroups {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'The window does not call this function. It calls Invoke-ContentDistributionToGroups. The command takes no -WhatIf.')]
    param(
        [Parameter(Mandatory)]$Application,
        [Parameter(Mandatory)][string[]]$DPGroupNames
    )

    $results = @()
    foreach ($groupName in $DPGroupNames) {
        try {
            Start-CMContentDistribution -ApplicationName $Application.LocalizedDisplayName -DistributionPointGroupName $groupName -ErrorAction Stop
            Write-Log "Content distribution started to distribution point group '$groupName'"
            $results += @{ Group = $groupName; Success = $true }
        }
        catch {
            if ($_.Exception.Message -match 'already been targeted') {
                Write-Log "Content already distributed to distribution point group '$groupName'" -Level INFO
                $results += @{ Group = $groupName; Success = $true; AlreadyTargeted = $true }
            } else {
                Write-Log "Error distributing to distribution point group '$groupName': $_" -Level ERROR
                $results += @{ Group = $groupName; Success = $false; Error = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The content could not be distributed. See the log file.') }
            }
        }
    }
    return $results
}

function Invoke-ContentDistributionToGroups {
    <#
    .SYNOPSIS
        Distribute content (application / package / task sequence) to one or
        more distribution point groups. Polymorphic; dispatches by -Type.

    .DESCRIPTION
        Wraps Start-CMContentDistribution. 'already been targeted' is treated
        as an informational success so re-submitting a distribution point group is harmless.
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('Application','Package','TaskSequence')][string]$Type,
        [Parameter(Mandatory)]$TargetObject,
        [Parameter(Mandatory)][string[]]$DPGroupNames
    )

    $results = @()
    foreach ($groupName in $DPGroupNames) {
        $p = @{ DistributionPointGroupName = $groupName; ErrorAction = 'Stop' }
        switch ($Type) {
            'Application'  { $p['ApplicationName']  = $TargetObject.LocalizedDisplayName }
            'Package'      { $p['PackageId']         = $TargetObject.PackageID }
            'TaskSequence' { $p['TaskSequenceId']    = $TargetObject.PackageID }
        }
        try {
            Start-CMContentDistribution @p
            Write-Log "Content distribution started to distribution point group '$groupName' ($Type)"
            $results += @{ Group = $groupName; Success = $true }
        }
        catch {
            # Different CM builds phrase "already distributed" differently; accept a
            # broad match rather than brittle exact wording.
            if ($_.Exception.Message -match 'already been targeted' -or
                $_.Exception.Message -match 'already been distributed' -or
                $_.Exception.Message -match 'No content destination.*already been distributed') {
                Write-Log "Distribution point group '$groupName' already has this content"
                $results += @{ Group = $groupName; Success = $true; AlreadyTargeted = $true }
            } else {
                Write-Log "Error distributing to distribution point group '$groupName': $_" -Level ERROR
                $results += @{ Group = $groupName; Success = $false; Error = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The content could not be distributed. See the log file.') }
            }
        }
    }
    return $results
}

function Get-ContentTargetedDPGroups {
    <#
    .SYNOPSIS
        Returns the list of distribution point group names that currently hold this content.

    .DESCRIPTION
        Queries SMS_DPGroupContentInfo against the connected site's WMI
        namespace. ObjectID format differs by content type:
          - Packages, Task Sequences, OS Images, Boot Images, Driver Packages:
            PackageID (for example, "MCM00289")
          - Applications: CI_UniqueID / ModelName (for example,
            "ScopeId_.../Application_...")
        Pass the right identifier for the target type. For a convenience
        helper that picks the right identifier automatically, see the
        calling code in start-deploymenthelper.ps1.

        Falls back to an empty list with a WARN on any error so the UI can
        still proceed with "nothing pre-checked". Requires an active
        Connect-CMSite; ConnectedSiteCode + ConnectedSMSProvider are set
        by Connect-CMSite in this module.
    #>
    param(
        [Parameter(Mandatory)][string]$ObjectID
    )

    if (-not $script:ConnectedSiteCode -or -not $script:ConnectedSMSProvider) {
        return @()
    }

    try {
        $ns = "root\SMS\site_$($script:ConnectedSiteCode)"

        # Skip -ComputerName when the provider is the local machine: avoids the
        # second-hop auth failure ("specified logon session does not exist") that
        # happens when WMI is asked to remote-authenticate back to itself from
        # inside a PSSession. Works transparently whether the GUI runs on the
        # site server itself or on a separate engineer box with AdminUI.
        $provider = [string]$script:ConnectedSMSProvider
        $isLocal = $false
        if ($provider) {
            $localNames = @($env:COMPUTERNAME, "$env:COMPUTERNAME.$env:USERDNSDOMAIN", 'localhost', '.')
            foreach ($n in $localNames) {
                if ($n -and $provider -ieq $n) { $isLocal = $true; break }
            }
        }
        $common = @{ Namespace = $ns; ErrorAction = 'Stop' }
        if (-not $isLocal) { $common['ComputerName'] = $provider }

        # WQL filter needs backslashes in CI_UniqueID app IDs escaped: they aren't
        # in the ModelName, but forward slashes are. Escape single quotes just in case.
        $esc = $ObjectID.Replace("'", "''")
        $entries = Get-CimInstance @common -ClassName SMS_DPGroupContentInfo -Filter "ObjectID='$esc'"

        $names = @()
        foreach ($e in $entries) {
            $common2 = @{ Namespace = $ns; ErrorAction = 'SilentlyContinue' }
            if (-not $isLocal) { $common2['ComputerName'] = $provider }
            $g = Get-CimInstance @common2 -ClassName SMS_DistributionPointGroup -Filter "GroupID='$($e.GroupID)'"
            if ($g) { $names += [string]$g.Name }
        }
        $unique = @($names | Sort-Object -Unique)
        Write-Log "Content '$ObjectID' is already targeted to distribution point groups: $($unique -join ', ')"
        return $unique
    }
    catch {
        Write-Log "Get-ContentTargetedDPGroups WMI query failed: $_" -Level WARN
        return @()
    }
}

function Test-CollectionValid {
    [CmdletBinding(DefaultParameterSetName = 'ByName')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'ByName')][string]$CollectionName,
        [Parameter(Mandatory, ParameterSetName = 'ById')][string]$CollectionId
    )

    $script:LookupFault = ''
    $label = if ($PSCmdlet.ParameterSetName -eq 'ById') { $CollectionId } else { $CollectionName }
    try {
        $col = Invoke-SuiteCMRead -Description "Collection lookup '$label'" -ScriptBlock {
            if ($PSCmdlet.ParameterSetName -eq 'ById') {
                Get-CMCollection -Id $CollectionId -ErrorAction Stop
            } else {
                Get-CMCollection -Name $CollectionName -DisableWildcardHandling -ErrorAction Stop
            }
        }
        if ($null -eq $col) {
            Write-Log "Collection not found: $label" -Level WARN
            return $null
        }
        if ($col.CollectionType -ne 2) {
            Write-Log "Collection '$label' is a User collection, not Device. Deployment requires a Device collection." -Level WARN
            return $null
        }
        Write-Log "Collection found: $($col.Name) (ID: $($col.CollectionID), Members: $($col.MemberCount))"
        Add-SiteValueSnapshot -InputObject $col
        return $col
    }
    catch {
        Write-Log "Error querying collection '$label': $_" -Level ERROR
        $script:LookupFault = 'Could not read collection. The log file has the reason.'
        return $null
    }
}

# Built-in collections carry the reserved "SMS" prefix (SMS00001 All Systems,
# SMSDM003 All Desktop and Server Clients). No site can use the site code
# SMS, so the prefix never matches a custom collection.
$script:BuiltInCollectionPrefixes = @('SMSDM', 'SMS')

function Test-CollectionIdBuiltIn {
    param([AllowEmptyString()][AllowNull()][string]$CollectionId)

    $id = ([string]$CollectionId).Trim()
    if ($id.Length -eq 0) { return $false }
    foreach ($p in $script:BuiltInCollectionPrefixes) {
        if ($id.StartsWith($p, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
}

function Test-CollectionSafe {
    param([Parameter(Mandatory)]$Collection)

    $collectionId = [string]$Collection.CollectionID

    if ([string]::IsNullOrWhiteSpace($collectionId)) {
        Write-Log "BLOCKED: Collection '$($Collection.Name)' has no CollectionID. Deployment not allowed." -Level ERROR
        return @{ IsSafe = $false; Reason = 'The collection has no CollectionID, so the built-in check cannot run.' }
    }
    if (Test-CollectionIdBuiltIn -CollectionId $collectionId) {
        Write-Log "BLOCKED: Collection '$($Collection.Name)' ($collectionId) is a built-in system collection. Deployment not allowed." -Level ERROR
        return @{ IsSafe = $false; Reason = "Built-in system collection ($collectionId) is blocked for safety." }
    }

    Write-Log "Collection '$($Collection.Name)' ($collectionId) passed safety check"
    return @{ IsSafe = $true; Reason = '' }
}

function Get-UnsafeCollectionResult {
    <#
    .SYNOPSIS
        Returns a failed deployment result when the target is not safe, or
        $null when it is. Every Invoke-*Deployment function calls this before
        its New-CM* cmdlet.
    #>
    param([Parameter(Mandatory)]$Collection)

    $safe = Test-CollectionSafe -Collection $Collection
    if ($safe.IsSafe) { return $null }
    return @{
        Success            = $false
        DeploymentID       = $null
        DeploymentUniqueID = $null
        Error              = $safe.Reason
    }
}

function Test-DuplicateDeployment {
    param(
        [Parameter(Mandatory)][string]$ApplicationName,
        [Parameter(Mandatory)][string]$CollectionName
    )

    try {
        $existing = Get-CMApplicationDeployment -Name $ApplicationName -CollectionName $CollectionName -DisableWildcardHandling -ErrorAction Stop
        if ($null -ne $existing -and @($existing).Count -gt 0) {
            Write-Log "Duplicate deployment found: '$ApplicationName' already deployed to '$CollectionName'" -Level WARN
            return $existing
        }
        Write-Log "No duplicate deployment: '$ApplicationName' to '$CollectionName'"
        return $null
    }
    catch {
        Write-Log "Error checking for duplicate deployment: $_" -Level ERROR
        return [PSCustomObject]@{ DuplicateCheckFailed = $true; Error = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The duplicate check failed. See the log file.') }
    }
}

function Get-DeploymentPreview {
    param(
        [Parameter(Mandatory)]$TargetObject,
        [Parameter(Mandatory)]$Collection,
        [string]$DeploymentType = 'Application'
    )

    if ($DeploymentType -eq 'SUG') {
        return @{
            ApplicationName    = $TargetObject.LocalizedDisplayName
            ApplicationVersion = "($($TargetObject.NumberOfUpdates) updates)"
            CollectionName     = $Collection.Name
            CollectionID       = $Collection.CollectionID
            MemberCount        = $Collection.MemberCount
        }
    } else {
        return @{
            ApplicationName    = $TargetObject.LocalizedDisplayName
            ApplicationVersion = $TargetObject.SoftwareVersion
            CollectionName     = $Collection.Name
            CollectionID       = $Collection.CollectionID
            MemberCount        = $Collection.MemberCount
        }
    }
}

# ---------------------------------------------------------------------------
# SUG Validation
# ---------------------------------------------------------------------------

function Invoke-DeploymentValidation {
    <#
    .SYNOPSIS
        Runs the five pre-execution checks of one deployment target and returns what the window shows.
    .DESCRIPTION
        The checks are the same as before: the object exists, its content is distributed, the collection is valid,
        the collection is safe, and no duplicate deployment exists. The function changes nothing and makes no
        window call, so the shell runs it in the background runspace. It returns Events (Glyph, Log and Status
        entries in the order the window plays them), the Object and the Collection that were found, and Programs.
        For a package without a ProgramName it stops after the package lookup with NeedProgram = $true and the
        programs of the package.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type,
        [Parameter(Mandatory)][string]$ObjectName,
        [Parameter(Mandatory)][string]$CollectionName,
        [string]$ProgramName = ''
    )
    $script:LookupFault = ''
    $events = New-Object System.Collections.Generic.List[object]
    $result = [pscustomobject]@{ Events = @(); Object = $null; Collection = $null; ProgramName = $ProgramName; Programs = @(); NeedProgram = $false }
    $finish = { $result.Events = $events.ToArray(); return $result }
    $addGlyph = { param($Index, $State) [void]$events.Add(@{ Kind = 'Glyph'; Index = $Index; State = $State }) }
    $addLog = { param($Text) [void]$events.Add(@{ Kind = 'Log'; Text = $Text }) }
    $addStatus = { param($Text) [void]$events.Add(@{ Kind = 'Status'; Text = $Text }) }
    $notFound = @{ Application = 'Application not found.'; Package = 'Package not found.'; TaskSequence = 'Task sequence not found.'; SUG = 'SUG not found.' }
    $lookupStatus = {
        param($NotFoundText)
        $fault = Get-DeploymentLookupFault
        if ($fault) { & $addLog $fault; return ('Lookup failed. {0}' -f $fault) }
        return $NotFoundText
    }

    # Check 1: the object exists
    $object = switch ($Type) {
        'Application'  { Test-ApplicationExists -ApplicationName $ObjectName }
        'Package'      { Test-PackageExists -PackageName $ObjectName }
        'TaskSequence' { Test-TaskSequenceExists -TaskSequenceName $ObjectName }
        'SUG'          { Test-SUGExists -SUGName $ObjectName }
    }
    if ($null -eq $object) {
        & $addGlyph 1 'Fail'
        & $addStatus (& $lookupStatus $notFound[$Type])
        return (& $finish)
    }
    $result.Object = $object
    if ($Type -eq 'Package') {
        $result.Programs = @(Get-CMPackagePrograms -Package $object)
        if ([string]::IsNullOrWhiteSpace($ProgramName)) {
            $result.NeedProgram = $true
            return (& $finish)
        }
    }
    & $addGlyph 1 'Pass'

    # Check 2: content distributed
    switch ($Type) {
        { $_ -in 'Application', 'Package' } {
            $dist = Test-ContentDistributed -Application $object
            if ($dist.IsFullyDistributed) { & $addGlyph 2 'Pass' }
            else {
                & $addGlyph 2 'Fail'
                & $addLog ('Content not fully distributed: {0}/{1} distribution point(s) succeeded.' -f $dist.NumberSuccess, $dist.Targeted)
            }
        }
        'SUG' { & $addGlyph 2 'Pass' }
        'TaskSequence' {
            & $addGlyph 2 'Pass'
            & $addLog 'Check 2 (content) skipped for TS: referenced-content distribution enforced by Configuration Manager at deploy time. Verify in console if needed.'
        }
    }

    # Check 3: the collection is valid
    $col = Test-CollectionValid -CollectionName $CollectionName
    if ($null -eq $col) {
        & $addGlyph 3 'Fail'
        & $addStatus (& $lookupStatus 'Collection invalid.')
        return (& $finish)
    }
    & $addGlyph 3 'Pass'
    $result.Collection = $col

    # Check 4: the collection is safe
    $safe = Test-CollectionSafe -Collection $col
    if ($safe.IsSafe) { & $addGlyph 4 'Pass' }
    else {
        & $addGlyph 4 'Fail'
        & $addLog ('Collection blocked: {0}' -f $safe.Reason)
        & $addStatus 'Collection unsafe.'
        return (& $finish)
    }

    # Check 5: no duplicate deployment
    $dup = switch ($Type) {
        'Application'  { Test-DuplicateDeployment -ApplicationName $ObjectName -CollectionName $CollectionName }
        'Package'      { Test-DuplicatePackageDeployment -PackageID $object.PackageID -ProgramName $ProgramName -CollectionName $CollectionName }
        'TaskSequence' { Test-DuplicateTaskSequenceDeployment -TaskSequencePackageId $object.PackageID -CollectionName $CollectionName }
        'SUG'          { Test-DuplicateSUGDeployment -SUGName $object.LocalizedDisplayName -CollectionName $CollectionName }
    }
    $dupFailure = Get-DuplicateCheckFailure -Result $dup
    $dupText = @{ Application = 'Duplicate deployment already exists.'; Package = 'Duplicate package/program deployment already exists.'; TaskSequence = 'Duplicate task sequence deployment already exists.'; SUG = 'Duplicate SUG deployment already exists.' }
    if ($dupFailure) {
        & $addGlyph 5 'Fail'
        & $addLog ('Duplicate check failed; deployment is blocked: {0}' -f $dupFailure.Error)
    } elseif ($null -eq $dup) {
        & $addGlyph 5 'Pass'
    } else {
        & $addGlyph 5 'Fail'
        & $addLog $dupText[$Type]
    }
    return (& $finish)
}
function Test-SUGExists {
    param([Parameter(Mandatory)][string]$SUGName)

    $script:LookupFault = ''
    try {
        $sug = Invoke-SuiteCMRead -Description "Software update group lookup '$SUGName'" -ScriptBlock { Get-CMSoftwareUpdateGroup -Name $SUGName -DisableWildcardHandling -ErrorAction Stop }
        if ($null -eq $sug) {
            Write-Log "Software Update Group not found: $SUGName" -Level WARN
            return $null
        }
        Write-Log "SUG found: $SUGName ($($sug.NumberOfUpdates) updates, $($sug.NumberOfExpiredUpdates) expired)"
        if ($sug.NumberOfUpdates -eq 0) {
            Write-Log "SUG '$SUGName' contains 0 updates" -Level WARN
        }
        Add-SiteValueSnapshot -InputObject $sug
        return $sug
    }
    catch {
        Write-Log "Error querying SUG '$SUGName': $_" -Level ERROR
        $script:LookupFault = 'Could not read SUG. The log file has the reason.'
        return $null
    }
}

# ---------------------------------------------------------------------------
# Execution
# ---------------------------------------------------------------------------

function Invoke-ApplicationDeployment {
    param(
        [Parameter(Mandatory)]$Application,
        [Parameter(Mandatory)]$Collection,
        [Parameter(Mandatory)][ValidateSet('Required','Available')][string]$DeployPurpose,
        [Parameter(Mandatory)][datetime]$AvailableDateTime,
        [datetime]$DeadlineDateTime,
        [ValidateSet('LocalTime','Utc')][string]$TimeBasedOn = 'LocalTime',
        [ValidateSet('DisplayAll','DisplaySoftwareCenterOnly','HideAll')]
        [string]$UserNotification = 'DisplayAll',
        [bool]$OverrideServiceWindow = $false,
        [bool]$RebootOutsideServiceWindow = $false,
        [bool]$UseMeteredNetwork = $false
    )

    $blocked = Get-UnsafeCollectionResult -Collection $Collection
    if ($blocked) { return $blocked }

    $params = @{
        Name              = $Application.LocalizedDisplayName
        CollectionName    = $Collection.Name
        DeployPurpose     = $DeployPurpose
        DeployAction      = 'Install'
        AvailableDateTime = $AvailableDateTime
        TimeBaseOn        = $TimeBasedOn
        UserNotification  = $UserNotification
        ErrorAction       = 'Stop'
    }

    if ($DeployPurpose -eq 'Required') {
        if ($DeadlineDateTime) { $params['DeadlineDateTime'] = $DeadlineDateTime }
        $params['OverrideServiceWindow']      = $OverrideServiceWindow
        $params['RebootOutsideServiceWindow'] = $RebootOutsideServiceWindow
    }
    if ($UseMeteredNetwork) {
        $params['UseMeteredNetwork'] = $true
    }

    try {
        Write-Log ("Executing deployment: {0} v{1} -> {2} ({3} devices) as {4}" -f
            $Application.LocalizedDisplayName, $Application.SoftwareVersion,
            $Collection.Name, $Collection.MemberCount, $DeployPurpose)

        $deployment = New-CMApplicationDeployment @params

        Write-Log "Deployment created successfully (ID: $($deployment.AssignmentID))"
        return @{
            Success            = $true
            DeploymentID       = $deployment.AssignmentID
            DeploymentUniqueID = [string]$deployment.AssignmentUniqueID
            Error              = $null
        }
    }
    catch {
        Write-Log "Deployment FAILED: $_" -Level ERROR
        return @{
            Success            = $false
            DeploymentID       = $null
            DeploymentUniqueID = $null
            Error              = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The deployment could not be created. See the log file.')
            ErrorDetail        = (Get-ErrorDetailText -ErrorRecord $_)
        }
    }
}

function Invoke-SUGDeployment {
    param(
        [Parameter(Mandatory)]$SUG,
        [Parameter(Mandatory)]$Collection,
        [Parameter(Mandatory)][ValidateSet('Required','Available')][string]$DeployPurpose,
        [Parameter(Mandatory)][datetime]$AvailableDateTime,
        [datetime]$DeadlineDateTime,
        [ValidateSet('LocalTime','Utc')][string]$TimeBasedOn = 'LocalTime',
        [ValidateSet('DisplayAll','DisplaySoftwareCenterOnly','HideAll')]
        [string]$UserNotification = 'DisplayAll',
        [bool]$SoftwareInstallation = $false,
        [bool]$AllowRestart = $false,
        [bool]$UseMeteredNetwork = $false,
        [bool]$AllowBoundaryFallback = $true,
        [bool]$DownloadFromMicrosoftUpdate = $false,
        [bool]$RequirePostRebootFullScan = $true
    )

    $blocked = Get-UnsafeCollectionResult -Collection $Collection
    if ($blocked) { return $blocked }

    $params = @{
        SoftwareUpdateGroupName    = $SUG.LocalizedDisplayName
        CollectionName             = $Collection.Name
        DeploymentType             = $DeployPurpose
        AvailableDateTime          = $AvailableDateTime
        TimeBasedOn                = $TimeBasedOn
        UserNotification           = $UserNotification
        SoftwareInstallation       = $SoftwareInstallation
        AllowRestart               = $AllowRestart
        RequirePostRebootFullScan  = $RequirePostRebootFullScan
        ErrorAction                = 'Stop'
    }

    if ($DeployPurpose -eq 'Required' -and $DeadlineDateTime) {
        $params['DeadlineDateTime'] = $DeadlineDateTime
    }

    # Required SUG: download fallback settings
    if ($DeployPurpose -eq 'Required') {
        $params['ProtectedType']   = 'RemoteDistributionPoint'
        $params['UnprotectedType'] = if ($AllowBoundaryFallback) { 'UnprotectedDistributionPoint' } else { 'NoInstall' }
    }

    if ($UseMeteredNetwork) {
        $params['UseMeteredNetwork'] = $true
    }
    if ($DownloadFromMicrosoftUpdate) {
        $params['DownloadFromMicrosoftUpdate'] = $true
    }

    try {
        Write-Log ("Executing SUG deployment: {0} ({1} updates) -> {2} ({3} devices) as {4}" -f
            $SUG.LocalizedDisplayName, $SUG.NumberOfUpdates,
            $Collection.Name, $Collection.MemberCount, $DeployPurpose)

        $deployment = New-CMSoftwareUpdateDeployment @params

        Write-Log "SUG deployment created successfully (ID: $($deployment.AssignmentID))"
        return @{
            Success            = $true
            DeploymentID       = $deployment.AssignmentID
            DeploymentUniqueID = [string]$deployment.AssignmentUniqueID
            Error              = $null
        }
    }
    catch {
        Write-Log "SUG deployment FAILED: $_" -Level ERROR
        return @{
            Success            = $false
            DeploymentID       = $null
            DeploymentUniqueID = $null
            Error              = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The deployment could not be created. See the log file.')
            ErrorDetail        = (Get-ErrorDetailText -ErrorRecord $_)
        }
    }
}

# ---------------------------------------------------------------------------
# File helpers: size cap, atomic write, CSV text
# ---------------------------------------------------------------------------

# The largest file that the tool reads whole: history, plans, run files, templates and import lists.
$script:DhMaxReadBytes = 10MB

function Read-DhBoundedText {
    <#
    .SYNOPSIS
        Reads a text file as UTF-8 and refuses a file that is larger than the cap.
    .DESCRIPTION
        The size is checked before the read, so a very large or hostile file never loads into memory.
        The message names the file and the cap and is written for the window.
    #>
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][string]$Path,
        [int64]$MaxBytes = $script:DhMaxReadBytes
    )
    $length = (Get-Item -LiteralPath $Path -ErrorAction Stop).Length
    if ($length -gt $MaxBytes) {
        throw ("The file '{0}' is larger than {1} MB and was not read." -f (Split-Path -Path $Path -Leaf), [int]($MaxBytes / 1MB))
    }
    return [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
}

function Write-DhFileAtomic {
    <#
    .SYNOPSIS
        Writes a text file through a temporary file in the same folder and a replace.
    .DESCRIPTION
        A crash in the middle of the write leaves the old file whole. The temporary file is removed when the write fails.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Writes a file of this tool.')]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Text
    )
    $tmp = '{0}.{1}.tmp' -f $Path, [guid]::NewGuid().ToString('N').Substring(0, 8)
    try {
        [System.IO.File]::WriteAllText($tmp, $Text, (New-Object System.Text.UTF8Encoding $true))
        if (Test-Path -LiteralPath $Path) {
            # File.Replace rejects "" as the backup path, so [NullString] passes a real null.
            [System.IO.File]::Replace($tmp, $Path, [NullString]::Value)
        }
        else {
            [System.IO.File]::Move($tmp, $Path)
        }
    }
    finally {
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    }
}

function ConvertTo-DhCsvSafeText {
    <#
    .SYNOPSIS
        Returns a text that a spreadsheet does not read as a formula.
    .DESCRIPTION
        A text that starts with = + - or @ (after control characters and spaces), or with a tab or a line break,
        gets a leading apostrophe. Any other value, also a number, comes back as it is.
    #>
    param([AllowNull()]$Value)
    if ($Value -isnot [string]) { return $Value }
    if ($Value -match '^[\x00-\x20]*[=+@-]' -or $Value -match '^[\t\r\n]') { return "'" + $Value }
    return $Value
}

function Save-DeploymentTemplate {
    param(
        [Parameter(Mandatory)][string]$TemplatePath,
        [Parameter(Mandatory)][string]$TemplateName,
        [Parameter(Mandatory)][hashtable]$Config
    )

    $parentDir = Split-Path -Path $TemplatePath -Parent
    if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }

    $template = [ordered]@{
        Name                        = $TemplateName
        TargetCollectionName        = [string]$Config.TargetCollectionName
        TargetCollectionID          = [string]$Config.TargetCollectionID
        DeployPurpose               = $Config.DeployPurpose
        UserNotification            = $Config.UserNotification
        TimeBasedOn                 = if ($Config.TimeBasedOn) { $Config.TimeBasedOn } else { 'LocalTime' }
        OverrideServiceWindow       = $Config.OverrideServiceWindow
        RebootOutsideServiceWindow  = $Config.RebootOutsideServiceWindow
        AllowMeteredConnection      = $Config.AllowMeteredConnection
        AllowBoundaryFallback       = if ($null -ne $Config.AllowBoundaryFallback) { $Config.AllowBoundaryFallback } else { $true }
        AllowMicrosoftUpdate        = if ($null -ne $Config.AllowMicrosoftUpdate) { $Config.AllowMicrosoftUpdate } else { $false }
        RequirePostRebootFullScan   = if ($null -ne $Config.RequirePostRebootFullScan) { $Config.RequirePostRebootFullScan } else { $true }
        DefaultDeadlineOffsetHours  = $Config.DefaultDeadlineOffsetHours
    }

    Write-DhFileAtomic -Path $TemplatePath -Text ($template | ConvertTo-Json)
    Write-Log "Saved deployment template '$TemplateName' to $TemplatePath"
}

function Remove-DeploymentTemplate {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'The window asks the user to confirm each removal. The command takes no -WhatIf.')]
    param(
        [Parameter(Mandatory)][string]$TemplatePath
    )

    if (-not (Test-Path -LiteralPath $TemplatePath)) {
        Write-Log "Template to remove not found: $TemplatePath" -Level WARN
        return
    }
    Remove-Item -LiteralPath $TemplatePath -Force
    Write-Log "Removed deployment template: $TemplatePath"
}

# ---------------------------------------------------------------------------
# Deployment Log (JSONL - one JSON object per line, append-only)
# ---------------------------------------------------------------------------

function Test-DeploymentLogWritable {
    param([Parameter(Mandatory)][string]$LogPath)

    $stream = $null
    try {
        $parentDir = Split-Path -Path $LogPath -Parent
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
            New-Item -ItemType Directory -Path $parentDir -Force -ErrorAction Stop | Out-Null
        }
        # The probe shares the file the way the host's Add-Content does, so
        # it fails exactly when the append after it would: Windows
        # PowerShell opens with FileShare.None and fails while any reader
        # holds the log; PowerShell 7 opens with FileShare.ReadWrite and
        # fails only against a reader that shares nothing.
        $share = $(if ($PSVersionTable.PSEdition -eq 'Core') { [System.IO.FileShare]::ReadWrite } else { [System.IO.FileShare]::None })
        $stream = [System.IO.File]::Open($LogPath, [System.IO.FileMode]::OpenOrCreate,
            [System.IO.FileAccess]::Write, $share)
        $stream.Flush()
        $stream.Dispose()
        $stream = $null
        return @{ Success = $true; Error = $null }
    }
    catch {
        return @{ Success = $false; Error = (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The audit log file cannot be written. See the log file.') }
    }
    finally {
        if ($null -ne $stream) { try { $stream.Dispose() } catch { $null = $_ } }
    }
}

function Add-DhLogLine {
    <#
    .SYNOPSIS
        Appends one line to the audit log. A short retry covers a second instance that writes at the same moment.
    .DESCRIPTION
        The file opens for append with FileShare.Read, so a reader never blocks the write and two writers
        take turns. A failure that stays after the last try throws the last error.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Appends to the audit log of this tool.')]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Line,
        [int]$Attempts = 5,
        [int]$DelayMilliseconds = 100
    )
    $bytes = (New-Object System.Text.UTF8Encoding $false).GetBytes($Line + "`r`n")
    for ($try = 1; $try -le $Attempts; $try++) {
        $stream = $null
        try {
            $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, [System.IO.FileShare]::Read)
            $stream.Write($bytes, 0, $bytes.Length)
            return
        }
        catch [System.IO.IOException] {
            if ($try -ge $Attempts) { throw }
            Start-Sleep -Milliseconds $DelayMilliseconds
        }
        finally {
            if ($null -ne $stream) { $stream.Dispose() }
        }
    }
}

function Write-DeploymentLog {
    param(
        [Parameter(Mandatory)][string]$LogPath,
        [Parameter(Mandatory)][hashtable]$Record
    )

    try {
        $parentDir = Split-Path -Path $LogPath -Parent
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
            New-Item -ItemType Directory -Path $parentDir -Force -ErrorAction Stop | Out-Null
        }

        $entry = [ordered]@{
            Timestamp          = (Get-Date -Format 'yyyy-MM-ddTHH:mm:ss')
            User               = "$env:USERDOMAIN\$env:USERNAME"
            DeploymentType     = $Record.DeploymentType
            ApplicationName    = $Record.ApplicationName
            ApplicationVersion = $Record.ApplicationVersion
            CollectionName     = $Record.CollectionName
            CollectionID       = $Record.CollectionID
            MemberCount        = $Record.MemberCount
            DeployPurpose      = $Record.DeployPurpose
            DeployAction       = 'Install'
            DeadlineDateTime   = $Record.DeadlineDateTime
            DeploymentID       = $Record.DeploymentID
            Result             = $Record.Result
        }
        if ($Record.ContainsKey('PlanName')) {
            $entry['PlanName']  = $Record.PlanName
            $entry['RingIndex'] = $Record.RingIndex
            $entry['RingName']  = $Record.RingName
            $entry['RunId']     = $Record.RunId
        }

        $json = $entry | ConvertTo-Json -Compress
        Add-DhLogLine -Path $LogPath -Line $json
        Write-Log "Deployment log entry written to $LogPath"
        return @{ Success = $true; Error = $null }
    }
    catch {
        Write-Log ("Audit log write failed ({0}): {1}" -f $LogPath, $_.Exception.Message) -Level WARN
        return @{ Success = $false; Error = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The audit log file cannot be written. See the log file.') }
    }
}

function Get-DeploymentHistory {
    param([Parameter(Mandatory)][string]$LogPath)

    if (-not (Test-Path -LiteralPath $LogPath)) {
        Write-Log "Deployment log not found at $LogPath" -Level WARN
        return @()
    }

    # The log is append-only and can grow past the read cap. The newest part that fits the cap is read; the file stays whole.
    $records = New-Object System.Collections.Generic.List[object]
    $reader = $null
    $stream = $null
    try {
        $stream = [System.IO.File]::Open($LogPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $skipFirstLine = $false
        if ($stream.Length -gt $script:DhMaxReadBytes) {
            [void]$stream.Seek(-$script:DhMaxReadBytes, [System.IO.SeekOrigin]::End)
            $skipFirstLine = $true
            Write-Log ("Deployment log {0} is larger than {1} MB. Only the newest entries are loaded." -f $LogPath, [int]($script:DhMaxReadBytes / 1MB)) -Level WARN
        }
        $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
        if ($skipFirstLine) { [void]$reader.ReadLine() }
        while ($null -ne ($line = $reader.ReadLine())) {
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            try {
                $records.Add((ConvertTo-RingJsonText -InputObject ($line | ConvertFrom-Json)))
            } catch {
                Write-Log "Skipped malformed log entry" -Level WARN
            }
        }
    }
    finally {
        if ($null -ne $reader) { $reader.Dispose() }
        elseif ($null -ne $stream) { $stream.Dispose() }
    }

    Write-Log "Loaded $($records.Count) deployment history records"
    return $records.ToArray()
}

# ---------------------------------------------------------------------------
# Templates
# ---------------------------------------------------------------------------

function Get-DeploymentTemplates {
    param([Parameter(Mandatory)][string]$TemplatePath)

    if (-not (Test-Path -LiteralPath $TemplatePath)) {
        Write-Log "Templates folder not found: $TemplatePath" -Level WARN
        return @()
    }

    $templates = @()
    $files = Get-ChildItem -LiteralPath $TemplatePath -Filter '*.json' -ErrorAction SilentlyContinue
    foreach ($f in $files) {
        try {
            $t = ConvertTo-RingJsonText -InputObject ((Read-DhBoundedText -Path $f.FullName) | ConvertFrom-Json)
            $templates += $t
        } catch {
            Write-Log "Failed to parse template $($f.Name): $_" -Level WARN
        }
    }

    Write-Log "Loaded $($templates.Count) deployment templates"
    return $templates
}

# ---------------------------------------------------------------------------
# Export
# ---------------------------------------------------------------------------

function Export-DeploymentHistoryCsv {
    param(
        [Parameter(Mandatory)][array]$Records,
        [Parameter(Mandatory)][string]$OutputPath
    )

    $parentDir = Split-Path -Path $OutputPath -Parent
    if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }

    # Export-Csv takes its columns from the first record only; ring records
    # carry four extra fields, so the union keeps them in a mixed log.
    $columns = New-Object System.Collections.Generic.List[string]
    foreach ($r in $Records) {
        foreach ($n in $r.PSObject.Properties.Name) {
            if (-not $columns.Contains($n)) { $columns.Add($n) }
        }
    }
    # Names of applications and collections come from the site. A text that starts like a formula gets a leading apostrophe.
    $safeRecords = foreach ($r in $Records) {
        $row = [ordered]@{}
        foreach ($n in $columns) {
            $p = $r.PSObject.Properties[$n]
            $row[$n] = if ($p) { ConvertTo-DhCsvSafeText -Value $p.Value } else { $null }
        }
        [PSCustomObject]$row
    }
    $safeRecords | Export-Csv -LiteralPath $OutputPath -NoTypeInformation -Encoding UTF8
    Write-Log "Exported deployment history CSV to $OutputPath"
}

function Export-DeploymentHistoryHtml {
    param(
        [Parameter(Mandatory)][array]$Records,
        [Parameter(Mandatory)][string]$OutputPath
    )

    $parentDir = Split-Path -Path $OutputPath -Parent
    if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }

    $css = @(
        '<style>',
        '  body { font-family: "Segoe UI", sans-serif; margin: 20px; background: #f8f9fa; }',
        '  h1 { color: #0078D4; margin-bottom: 4px; }',
        '  .subtitle { color: #666; margin-bottom: 16px; }',
        '  table { border-collapse: collapse; width: 100%; background: white; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }',
        '  th { background: #0078D4; color: white; padding: 10px 12px; text-align: left; font-size: 13px; }',
        '  td { padding: 8px 12px; border-bottom: 1px solid #e0e0e0; font-size: 13px; }',
        '  tr:nth-child(even) { background: #f5f7fa; }',
        '  tr:hover { background: #e8f0fe; }',
        '  .success { font-weight: bold; }',
        '  .failed { font-weight: bold; }',
        '  .success::before { content: "\2713  "; }',
        '  .failed::before  { content: "\2717  "; }',
        '</style>'
    ) -join "`r`n"

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $headerHtml = "<h1>Deployment History Report</h1><div class='subtitle'>Generated: $timestamp</div>"

    $columns = @('Timestamp','User','DeploymentType','ApplicationName','ApplicationVersion','CollectionName','MemberCount','DeployPurpose','DeadlineDateTime','DeploymentID','Result','PlanName','RingName')
    # The header cells show Title Case labels. The record properties keep their names, so the CSV export and the data do not change.
    $columnLabels = @{ DeploymentType = 'Deployment Type'; ApplicationName = 'Application Name'; ApplicationVersion = 'Application Version'; CollectionName = 'Collection Name'; MemberCount = 'Member Count'; DeployPurpose = 'Deploy Purpose'; DeadlineDateTime = 'Deadline'; DeploymentID = 'Deployment ID'; PlanName = 'Plan Name'; RingName = 'Ring Name' }
    # Every value is encoded: names of applications and collections come from the site and from the log file.
    $thRow = ($columns | ForEach-Object { '<th>{0}</th>' -f [System.Net.WebUtility]::HtmlEncode([string]$(if ($columnLabels.ContainsKey($_)) { $columnLabels[$_] } else { $_ })) }) -join ""

    $bodyRows = foreach ($rec in $Records) {
        $cells = foreach ($col in $columns) {
            $val = [System.Net.WebUtility]::HtmlEncode([string]$rec.$col)
            if ($col -eq 'Result') {
                # The class comes from a fixed list and never from the value.
                $cls = if ([string]$rec.$col -match '^Success') { 'success' } else { 'failed' }
                "<td class='$cls'>$val</td>"
            } else {
                "<td>$val</td>"
            }
        }
        "<tr>$($cells -join '')</tr>"
    }

    $html = @(
        '<!DOCTYPE html>',
        '<html><head><meta charset="UTF-8"><title>Deployment History Report</title>',
        $css,
        '</head><body>',
        $headerHtml,
        '<table>',
        "<tr>$thRow</tr>",
        ($bodyRows -join "`r`n"),
        '</table>',
        '</body></html>'
    ) -join "`r`n"

    Set-Content -LiteralPath $OutputPath -Value $html -Encoding UTF8
    Write-Log "Exported deployment history HTML to $OutputPath"
}

# ---------------------------------------------------------------------------
# Packages (legacy Package + Program deployment)
# ---------------------------------------------------------------------------

function Search-CMPackageByName {
    param([Parameter(Mandatory)][string]$SearchText)

    try {
        $pkgs = @(Get-CMPackage -Name "*$SearchText*" -Fast -ErrorAction Stop |
            Select-Object Name, PackageID, Manufacturer, Version |
            Sort-Object Name)
        Write-Log "Package search '$SearchText': $($pkgs.Count) result(s)"
        return $pkgs
    }
    catch {
        Write-Log "Error searching packages: $_" -Level ERROR
        $script:LookupFault = 'Could not read packages. The log file has the reason.'
        return @()
    }
}

function Test-PackageExists {
    param([Parameter(Mandatory)][string]$PackageName)

    $script:LookupFault = ''
    try {
        $pkg = Invoke-SuiteCMRead -Description "Package lookup '$PackageName'" -ScriptBlock { Get-CMPackage -Name $PackageName -Fast -DisableWildcardHandling -ErrorAction Stop }
        if ($null -eq $pkg) {
            Write-Log "Package not found: $PackageName" -Level WARN
            return $null
        }
        Write-Log "Package found: $PackageName (PackageID: $($pkg.PackageID))"
        Add-SiteValueSnapshot -InputObject $pkg
        return $pkg
    }
    catch {
        Write-Log "Error querying package '$PackageName': $_" -Level ERROR
        $script:LookupFault = 'Could not read package. The log file has the reason.'
        return $null
    }
}

function Get-CMPackagePrograms {
    param([Parameter(Mandatory)]$Package)

    try {
        $programs = Get-CMProgram -PackageId $Package.PackageID -ErrorAction Stop |
            Select-Object ProgramName, CommandLine, PackageID |
            Sort-Object ProgramName
        Write-Log "Programs for package $($Package.PackageID): $($programs.Count)"
        return $programs
    }
    catch {
        Write-Log "Error listing programs for package '$($Package.Name)': $_" -Level ERROR
        return @()
    }
}

function Test-DuplicatePackageDeployment {
    param(
        [Parameter(Mandatory)][string]$PackageID,
        [Parameter(Mandatory)][string]$ProgramName,
        [Parameter(Mandatory)][string]$CollectionName
    )

    try {
        $existing = Get-CMPackageDeployment -PackageId $PackageID -ProgramName $ProgramName -CollectionName $CollectionName -DisableWildcardHandling -ErrorAction Stop
        if ($null -ne $existing -and @($existing).Count -gt 0) {
            Write-Log "Duplicate package deployment: PackageID=$PackageID Program='$ProgramName' Collection='$CollectionName'" -Level WARN
            return $existing
        }
        Write-Log "No duplicate package deployment: PackageID=$PackageID Program='$ProgramName' Collection='$CollectionName'"
        return $null
    }
    catch {
        Write-Log "Error checking duplicate package deployment: $_" -Level ERROR
        return [PSCustomObject]@{ DuplicateCheckFailed = $true; Error = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The duplicate check failed. See the log file.') }
    }
}

# ---------------------------------------------------------------------------
# Software Update Groups (search + duplicate check)
# ---------------------------------------------------------------------------

function Search-CMSoftwareUpdateGroupByName {
    param([Parameter(Mandatory)][string]$SearchText)

    try {
        $sugs = @(Get-CMSoftwareUpdateGroup -Name "*$SearchText*" -ErrorAction Stop |
            Select-Object LocalizedDisplayName, NumberOfUpdates, NumberOfExpiredUpdates, DateCreated |
            Sort-Object LocalizedDisplayName)
        Write-Log "SUG search '$SearchText': $($sugs.Count) result(s)"
        return $sugs
    }
    catch {
        Write-Log "Error searching SUGs: $_" -Level ERROR
        $script:LookupFault = 'Could not read SUGs. The log file has the reason.'
        return @()
    }
}

function Test-DuplicateSUGDeployment {
    param(
        [Parameter(Mandatory)][string]$SUGName,
        [Parameter(Mandatory)][string]$CollectionName
    )

    try {
        $existing = Get-CMUpdateGroupDeployment -Name $SUGName -CollectionName $CollectionName -DisableWildcardHandling -ErrorAction Stop
        if ($null -ne $existing -and @($existing).Count -gt 0) {
            Write-Log "Duplicate SUG deployment: SUG='$SUGName' Collection='$CollectionName'" -Level WARN
            return $existing
        }
        Write-Log "No duplicate SUG deployment: SUG='$SUGName' Collection='$CollectionName'"
        return $null
    }
    catch {
        Write-Log "Error checking duplicate SUG deployment: $_" -Level ERROR
        return [PSCustomObject]@{ DuplicateCheckFailed = $true; Error = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The duplicate check failed. See the log file.') }
    }
}

# ---------------------------------------------------------------------------
# Task Sequences
# ---------------------------------------------------------------------------

function Search-CMTaskSequenceByName {
    param([Parameter(Mandatory)][string]$SearchText)

    try {
        $tsList = @(Get-CMTaskSequence -Name "*$SearchText*" -Fast -ErrorAction Stop |
            Select-Object Name, PackageID, Description |
            Sort-Object Name)
        Write-Log "Task sequence search '$SearchText': $($tsList.Count) result(s)"
        return $tsList
    }
    catch {
        Write-Log "Error searching task sequences: $_" -Level ERROR
        $script:LookupFault = 'Could not read task sequence. The log file has the reason.'
        return @()
    }
}

function Test-TaskSequenceExists {
    param([Parameter(Mandatory)][string]$TaskSequenceName)

    $script:LookupFault = ''
    try {
        $ts = Invoke-SuiteCMRead -Description "Task sequence lookup '$TaskSequenceName'" -ScriptBlock { Get-CMTaskSequence -Name $TaskSequenceName -Fast -DisableWildcardHandling -ErrorAction Stop }
        if ($null -eq $ts) {
            Write-Log "Task sequence not found: $TaskSequenceName" -Level WARN
            return $null
        }
        Write-Log "Task sequence found: $TaskSequenceName (PackageID: $($ts.PackageID))"
        Add-SiteValueSnapshot -InputObject $ts
        return $ts
    }
    catch {
        Write-Log "Error querying task sequence '$TaskSequenceName': $_" -Level ERROR
        $script:LookupFault = 'Could not read task sequence. The log file has the reason.'
        return $null
    }
}

function Test-DuplicateTaskSequenceDeployment {
    param(
        [Parameter(Mandatory)][string]$TaskSequencePackageId,
        [Parameter(Mandatory)][string]$CollectionName
    )

    try {
        $existing = Get-CMTaskSequenceDeployment -TaskSequenceId $TaskSequencePackageId -CollectionName $CollectionName -Fast -DisableWildcardHandling -ErrorAction Stop
        if ($null -ne $existing -and @($existing).Count -gt 0) {
            Write-Log "Duplicate TS deployment: TaskSequencePackageId=$TaskSequencePackageId Collection='$CollectionName'" -Level WARN
            return $existing
        }
        Write-Log "No duplicate TS deployment: TaskSequencePackageId=$TaskSequencePackageId Collection='$CollectionName'"
        return $null
    }
    catch {
        Write-Log "Error checking duplicate TS deployment: $_" -Level ERROR
        return [PSCustomObject]@{ DuplicateCheckFailed = $true; Error = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The duplicate check failed. See the log file.') }
    }
}

function Invoke-TaskSequenceDeployment {
    <#
    .SYNOPSIS
        Deploys a task sequence to a device collection using New-CMTaskSequenceDeployment.

    .DESCRIPTION
        Wraps New-CMTaskSequenceDeployment with -InputObject.
        UTC flag drives both UseUtcForAvailableSchedule and UseUtcForExpireSchedule
        so the available + expire times stay in the same zone.
        The Required deadline goes to -Schedule; the cmdlet's -DeadlineDateTime
        is the expiry, which this function never sets.
    #>
    param(
        [Parameter(Mandatory)]$TaskSequence,
        [Parameter(Mandatory)]$Collection,
        [Parameter(Mandatory)][ValidateSet('Required','Available')][string]$DeployPurpose,
        [Parameter(Mandatory)][datetime]$AvailableDateTime,
        [datetime]$DeadlineDateTime,
        [ValidateSet('Clients','ClientsMediaAndPxe','MediaAndPxe','MediaAndPxeHidden')]
        [string]$Availability = 'Clients',
        [ValidateSet('LocalTime','Utc')][string]$TimeBasedOn = 'LocalTime',
        [bool]$ShowTaskSequenceProgress = $true,
        [bool]$OverrideServiceWindow = $false,
        [bool]$RebootOutsideServiceWindow = $false,
        [bool]$UseMeteredNetwork = $false
    )

    $blocked = Get-UnsafeCollectionResult -Collection $Collection
    if ($blocked) { return $blocked }

    $params = @{
        InputObject               = $TaskSequence
        CollectionId              = $Collection.CollectionID
        DeployPurpose             = $DeployPurpose
        AvailableDateTime         = $AvailableDateTime
        Availability              = $Availability
        ShowTaskSequenceProgress  = $ShowTaskSequenceProgress
        ErrorAction               = 'Stop'
    }

    if ($TimeBasedOn -eq 'Utc') {
        $params['UseUtcForAvailableSchedule'] = $true
        $params['UseUtcForExpireSchedule']    = $true
    }
    if ($OverrideServiceWindow)      { $params['SoftwareInstallation'] = $true }
    if ($RebootOutsideServiceWindow) { $params['SystemRestart']        = $true }
    # UseMeteredNetwork is a Required-only param. Passing it on Available
    # TS deploys triggers a cmdlet WARN that leaks into the audit log
    # (ConfigMgr surfaces "Parameter X does not apply to deployments with Purpose
    # Available"). Apps + Packages already model this gating via their
    # $params hashtable conditions; mirror it here.
    if ($DeployPurpose -eq 'Required' -and $UseMeteredNetwork) {
        $params['UseMeteredNetwork'] = $true
    }

    try {
        if ($DeployPurpose -eq 'Required' -and $DeadlineDateTime) {
            $params['Schedule'] = @(New-RequiredAssignmentSchedule -Deadline $DeadlineDateTime -TimeBasedOn $TimeBasedOn)
        }

        Write-Log ("Executing TS deployment: {0} -> {1} ({2} devices) as {3}, Availability={4}" -f
            $TaskSequence.Name, $Collection.Name, $Collection.MemberCount, $DeployPurpose, $Availability)

        $deployment = New-CMTaskSequenceDeployment @params

        # Same fix as packages: New-CMTaskSequenceDeployment returns
        # SMS_Advertisement -- AdvertisementID, not DeploymentID.
        Write-Log "TS deployment created (AdvertisementID: $($deployment.AdvertisementID))"
        return @{
            Success            = $true
            DeploymentID       = $deployment.AdvertisementID
            DeploymentUniqueID = [string]$deployment.AdvertisementID
            Error              = $null
        }
    }
    catch {
        Write-Log "TS deployment FAILED: $_" -Level ERROR
        return @{
            Success            = $false
            DeploymentID       = $null
            DeploymentUniqueID = $null
            Error              = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The deployment could not be created. See the log file.')
            ErrorDetail        = (Get-ErrorDetailText -ErrorRecord $_)
        }
    }
}

function New-RequiredAssignmentSchedule {
    <#
    .SYNOPSIS
        Returns the one-time schedule token that New-CMPackageDeployment and
        New-CMTaskSequenceDeployment take as -Schedule (the Required deadline).
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Returns a schedule token object; the site is not changed.')]
    param(
        [Parameter(Mandatory)][datetime]$Deadline,
        [ValidateSet('LocalTime','Utc')][string]$TimeBasedOn = 'LocalTime'
    )

    $p = @{ Start = $Deadline; Nonrecurring = $true; ErrorAction = 'Stop' }
    if ($TimeBasedOn -eq 'Utc') { $p['IsUtc'] = $true }
    return New-CMSchedule @p
}

function Invoke-PackageDeployment {
    <#
    .SYNOPSIS
        Deploys a legacy package + program to a device collection using New-CMPackageDeployment.

    .DESCRIPTION
        Wraps New-CMPackageDeployment with the standard-program parameter set.
        Success/failure is returned as a hashtable with DeploymentID.

        UTC semantics: TimeBasedOn='Utc' sets both -UseUtcForAvailableSchedule and
        -UseUtcForExpireSchedule. The package cmdlet treats these independently in ConfigMgr;
        for safety-critical tool usage we keep them in lockstep.

        The Required deadline goes to -Schedule; the cmdlet's -DeadlineDateTime
        is the expiry, which this function never sets.

        Maintenance-window semantics:
          -OverrideServiceWindow maps to -SoftwareInstallation $true (install outside MW)
          -RebootOutsideServiceWindow maps to -SystemRestart $true
    #>
    param(
        [Parameter(Mandatory)]$Package,
        [Parameter(Mandatory)][string]$ProgramName,
        [Parameter(Mandatory)]$Collection,
        [Parameter(Mandatory)][ValidateSet('Required','Available')][string]$DeployPurpose,
        [Parameter(Mandatory)][datetime]$AvailableDateTime,
        [datetime]$DeadlineDateTime,
        [ValidateSet('LocalTime','Utc')][string]$TimeBasedOn = 'LocalTime',
        [bool]$OverrideServiceWindow = $false,
        [bool]$RebootOutsideServiceWindow = $false,
        [bool]$UseMeteredNetwork = $false,
        # MS enum asymmetry: Fast has "AndRunLocally", Slow has "AndLocally"
        # (no "Run"). Slow also uses "FromDistributionPoint", not
        # "FromRemoteDistributionPoint". Do not "normalize" these -- the
        # cmdlet rejects any other spelling with a cryptic enum-bind error.
        [ValidateSet('DownloadContentFromDistributionPointAndRunLocally','RunProgramFromDistributionPoint')]
        [string]$FastNetworkOption = 'DownloadContentFromDistributionPointAndRunLocally',
        [ValidateSet('DoNotRunProgram','DownloadContentFromDistributionPointAndLocally','RunProgramFromDistributionPoint')]
        [string]$SlowNetworkOption = 'DoNotRunProgram',
        [ValidateSet('NeverRerunDeployedProgram','AlwaysRerunProgram','RerunIfFailedPreviousAttempt','RerunIfSucceededOnPreviousAttempt')]
        [string]$RerunBehavior = 'NeverRerunDeployedProgram'
    )

    $blocked = Get-UnsafeCollectionResult -Collection $Collection
    if ($blocked) { return $blocked }

    $params = @{
        StandardProgram   = $true
        PackageId         = $Package.PackageID
        ProgramName       = $ProgramName
        CollectionId      = $Collection.CollectionID
        DeployPurpose     = $DeployPurpose
        AvailableDateTime = $AvailableDateTime
        FastNetworkOption = $FastNetworkOption
        SlowNetworkOption = $SlowNetworkOption
        RerunBehavior     = $RerunBehavior
        ErrorAction       = 'Stop'
    }

    if ($TimeBasedOn -eq 'Utc') {
        $params['UseUtcForAvailableSchedule'] = $true
        $params['UseUtcForExpireSchedule']    = $true
    }
    if ($OverrideServiceWindow)      { $params['SoftwareInstallation'] = $true }
    if ($RebootOutsideServiceWindow) { $params['SystemRestart']        = $true }
    if ($UseMeteredNetwork)          { $params['UseMeteredNetwork']    = $true }

    try {
        if ($DeployPurpose -eq 'Required' -and $DeadlineDateTime) {
            $params['Schedule'] = @(New-RequiredAssignmentSchedule -Deadline $DeadlineDateTime -TimeBasedOn $TimeBasedOn)
        }

        Write-Log ("Executing package deployment: {0} / {1} -> {2} ({3} devices) as {4}" -f
            $Package.Name, $ProgramName, $Collection.Name, $Collection.MemberCount, $DeployPurpose)

        $deployment = New-CMPackageDeployment @params

        # New-CMPackageDeployment returns SMS_Advertisement (legacy pkg
        # deployment shape). The ID property is AdvertisementID; the
        # earlier $deployment.DeploymentID read was returning $null.
        Write-Log "Package deployment created (AdvertisementID: $($deployment.AdvertisementID))"
        return @{
            Success            = $true
            DeploymentID       = $deployment.AdvertisementID
            DeploymentUniqueID = [string]$deployment.AdvertisementID
            Error              = $null
        }
    }
    catch {
        Write-Log "Package deployment FAILED: $_" -Level ERROR
        return @{
            Success            = $false
            DeploymentID       = $null
            DeploymentUniqueID = $null
            Error              = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The deployment could not be created. See the log file.')
            ErrorDetail        = (Get-ErrorDetailText -ErrorRecord $_)
        }
    }
}

# ---------------------------------------------------------------------------
# Ring plans
# ---------------------------------------------------------------------------
# A ring plan is data: Rings\<plan>.json. Loading validates the plan and
# refuses one that names a built-in collection. Expansion turns day offsets
# into absolute dates for one start time; nothing here calls the site.

$script:RingDateFormat     = 'yyyy-MM-ddTHH:mm:ss'
# The largest offset in days. AddDays fails above about 3 million days; ten years is far past any plan.
$script:RingMaxOffsetDays = 3650
$script:RingNotification   = @('DisplayAll', 'DisplaySoftwareCenterOnly', 'HideAll')
$script:RingTsAvailability = @('Clients', 'ClientsMediaAndPxe', 'MediaAndPxe', 'MediaAndPxeHidden')
$script:RingFastNetwork    = @('DownloadContentFromDistributionPointAndRunLocally', 'RunProgramFromDistributionPoint')
$script:RingSlowNetwork    = @('DoNotRunProgram', 'DownloadContentFromDistributionPointAndLocally', 'RunProgramFromDistributionPoint')
$script:RingRerun          = @('NeverRerunDeployedProgram', 'AlwaysRerunProgram', 'RerunIfFailedPreviousAttempt', 'RerunIfSucceededOnPreviousAttempt')

function ConvertTo-RingJsonText {
    <#
    .SYNOPSIS
        Turns every DateTime inside an object read by ConvertFrom-Json back
        into the text the file held. PowerShell 7 parses date-shaped strings
        into DateTime; Windows PowerShell leaves them as text, which the
        ring code and its callers compare and print as text.
    #>
    param([AllowNull()]$InputObject)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [datetime]) {
        $d = [datetime]$InputObject
        if ($d.Kind -eq [System.DateTimeKind]::Unspecified) { return $d.ToString($script:RingDateFormat, [System.Globalization.CultureInfo]::InvariantCulture) }
        return $d.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    if ($InputObject -is [string] -or $InputObject -is [System.ValueType]) { return $InputObject }
    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($k in @($InputObject.Keys)) { $InputObject[$k] = ConvertTo-RingJsonText -InputObject $InputObject[$k] }
        return $InputObject
    }
    if ($InputObject -is [System.Collections.IList]) {
        for ($i = 0; $i -lt $InputObject.Count; $i++) { $InputObject[$i] = ConvertTo-RingJsonText -InputObject $InputObject[$i] }
        return $InputObject
    }
    if ($InputObject -is [System.Management.Automation.PSCustomObject]) {
        foreach ($p in @($InputObject.PSObject.Properties)) {
            if ($p.IsSettable) { $p.Value = ConvertTo-RingJsonText -InputObject $p.Value }
        }
    }
    return $InputObject
}

function ConvertFrom-RingDateText {
    <#
    .SYNOPSIS
        Parses a ring date. Accepts a DateTime or invariant text
        (yyyy-MM-ddTHH:mm:ss, yyyy-MM-dd HH:mm:ss, yyyy-MM-dd HH:mm).
        Returns $null for empty input and throws on anything else.
    #>
    param([AllowNull()][AllowEmptyString()]$Value)

    if ($null -eq $Value) { return $null }
    if ($Value -is [datetime]) { return [datetime]$Value }
    $s = ([string]$Value).Trim()
    if ($s.Length -eq 0) { return $null }
    $formats = [string[]]@('yyyy-MM-ddTHH:mm:ss', 'yyyy-MM-dd HH:mm:ss', 'yyyy-MM-ddTHH:mm', 'yyyy-MM-dd HH:mm')
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact($s, $formats, [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::None, [ref]$d)) {
        return $d
    }
    throw "Date '$s' is not in the form yyyy-MM-dd HH:mm."
}

function ConvertTo-RingDateText {
    param([AllowNull()][AllowEmptyString()]$Value)
    $d = ConvertFrom-RingDateText -Value $Value
    if ($null -eq $d) { return $null }
    return $d.ToString($script:RingDateFormat, [System.Globalization.CultureInfo]::InvariantCulture)
}

function ConvertTo-RingNumber {
    param([AllowNull()]$Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [string] -and $Value.Trim().Length -eq 0) { return $null }
    $n = 0.0
    if ([double]::TryParse([string]$Value, [System.Globalization.NumberStyles]::Float,
            [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)) {
        return $n
    }
    return [double]::NaN
}

function Get-RingPropertyValue {
    param($InputObject, [Parameter(Mandatory)][string]$Name, $Default)
    if ($null -eq $InputObject) { return $Default }
    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($Name)) { return $InputObject[$Name] }
        return $Default
    }
    $p = $InputObject.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $Default
}

function Get-RingPlanSeed {
    <#
    .SYNOPSIS
        Returns the two plans written on first run. Every CollectionID is
        empty so a seed cannot deploy anywhere until an operator sets targets.
    #>
    $ring = {
        param($Name, $Avail, $Dead, $Notify, $Threshold)
        [ordered]@{
            Name                       = $Name
            CollectionID               = ''
            CollectionName             = ''
            Purpose                    = 'Required'
            AvailableOffsetDays        = $Avail
            DeadlineOffsetDays         = $Dead
            UserNotification           = $Notify
            OverrideServiceWindow      = $false
            RebootOutsideServiceWindow = $false
            AllowMeteredConnection     = $false
            DPGroup                    = ''
            SuccessThresholdPercent    = $Threshold
        }
    }
    return @(
        [ordered]@{
            Name           = 'Workstation-Rings'
            Description    = 'Four workstation rings. Set each CollectionID before use.'
            HoldLaterRings = $false
            TimeBasedOn    = 'LocalTime'
            Rings          = @(
                (& $ring 'QA'         0  1 'DisplayAll' $null),
                (& $ring 'Pilot'      2  5 'DisplayAll' 90),
                (& $ring 'Prod 1'     7 10 'DisplayAll' 95),
                (& $ring 'Prod Final' 14 17 'DisplayAll' $null)
            )
        },
        [ordered]@{
            Name           = 'Server-Rings'
            Description    = 'Two server rings; Prod waits for Promote. Set each CollectionID before use.'
            HoldLaterRings = $true
            TimeBasedOn    = 'LocalTime'
            Rings          = @(
                (& $ring 'Test' 0 2 'HideAll' 95),
                (& $ring 'Prod' 7 9 'HideAll' $null)
            )
        }
    )
}

function Initialize-RingPlanFolder {
    <#
    .SYNOPSIS
        Creates the plan folder and writes the seed plans when it holds no
        *.json file. Existing plans are never overwritten. Returns the number
        of seed files written.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='First-run seed of an empty local folder; never overwrites.')]
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }
    if (Get-ChildItem -LiteralPath $Path -Filter '*.json' -File -ErrorAction SilentlyContinue) { return 0 }

    $written = 0
    foreach ($plan in Get-RingPlanSeed) {
        $file = Join-Path $Path ($plan.Name + '.json')
        Write-DhFileAtomic -Path $file -Text ($plan | ConvertTo-Json -Depth 6)
        $written++
    }
    Write-Log "Seeded $written ring plan(s) in $Path"
    return $written
}

function ConvertTo-RingPlan {
    <#
    .SYNOPSIS
        Normalizes a plan read from JSON (or a hashtable) and validates it.
        Returns @{ Plan; Errors }. Missing ring options take the defaults the
        single-deployment flow uses.
    #>
    param([Parameter(Mandatory)][AllowNull()]$InputObject)

    $errors = New-Object System.Collections.Generic.List[string]
    if ($null -eq $InputObject) {
        $errors.Add('The plan file is empty.')
        return @{ Plan = $null; Errors = @($errors) }
    }

    $rings = @()
    $i = 0
    foreach ($r in @(Get-RingPropertyValue -InputObject $InputObject -Name 'Rings' -Default @())) {
        if ($null -eq $r) { continue }
        $i++
        $rings += [PSCustomObject][ordered]@{
            Index                      = $i
            Name                       = ([string](Get-RingPropertyValue -InputObject $r -Name 'Name' -Default '')).Trim()
            CollectionID               = ([string](Get-RingPropertyValue -InputObject $r -Name 'CollectionID' -Default '')).Trim().ToUpperInvariant()
            CollectionName             = ([string](Get-RingPropertyValue -InputObject $r -Name 'CollectionName' -Default '')).Trim()
            Purpose                    = [string](Get-RingPropertyValue -InputObject $r -Name 'Purpose' -Default 'Required')
            AvailableOffsetDays        = ConvertTo-RingNumber (Get-RingPropertyValue -InputObject $r -Name 'AvailableOffsetDays' -Default 0)
            DeadlineOffsetDays         = ConvertTo-RingNumber (Get-RingPropertyValue -InputObject $r -Name 'DeadlineOffsetDays' -Default $null)
            UserNotification           = [string](Get-RingPropertyValue -InputObject $r -Name 'UserNotification' -Default 'DisplayAll')
            OverrideServiceWindow      = [bool](Get-RingPropertyValue -InputObject $r -Name 'OverrideServiceWindow' -Default $false)
            RebootOutsideServiceWindow = [bool](Get-RingPropertyValue -InputObject $r -Name 'RebootOutsideServiceWindow' -Default $false)
            AllowMeteredConnection     = [bool](Get-RingPropertyValue -InputObject $r -Name 'AllowMeteredConnection' -Default $false)
            AllowBoundaryFallback      = [bool](Get-RingPropertyValue -InputObject $r -Name 'AllowBoundaryFallback' -Default $true)
            AllowMicrosoftUpdate       = [bool](Get-RingPropertyValue -InputObject $r -Name 'AllowMicrosoftUpdate' -Default $false)
            RequirePostRebootFullScan  = [bool](Get-RingPropertyValue -InputObject $r -Name 'RequirePostRebootFullScan' -Default $true)
            ShowTaskSequenceProgress   = [bool](Get-RingPropertyValue -InputObject $r -Name 'ShowTaskSequenceProgress' -Default $true)
            TaskSequenceAvailability   = [string](Get-RingPropertyValue -InputObject $r -Name 'TaskSequenceAvailability' -Default 'Clients')
            FastNetworkOption          = [string](Get-RingPropertyValue -InputObject $r -Name 'FastNetworkOption' -Default 'DownloadContentFromDistributionPointAndRunLocally')
            SlowNetworkOption          = [string](Get-RingPropertyValue -InputObject $r -Name 'SlowNetworkOption' -Default 'DoNotRunProgram')
            RerunBehavior              = [string](Get-RingPropertyValue -InputObject $r -Name 'RerunBehavior' -Default 'NeverRerunDeployedProgram')
            DPGroup                    = ([string](Get-RingPropertyValue -InputObject $r -Name 'DPGroup' -Default '')).Trim()
            SuccessThresholdPercent    = ConvertTo-RingNumber (Get-RingPropertyValue -InputObject $r -Name 'SuccessThresholdPercent' -Default $null)
        }
    }

    $plan = [PSCustomObject][ordered]@{
        Name           = ([string](Get-RingPropertyValue -InputObject $InputObject -Name 'Name' -Default '')).Trim()
        Description    = [string](Get-RingPropertyValue -InputObject $InputObject -Name 'Description' -Default '')
        HoldLaterRings = [bool](Get-RingPropertyValue -InputObject $InputObject -Name 'HoldLaterRings' -Default $false)
        TimeBasedOn    = [string](Get-RingPropertyValue -InputObject $InputObject -Name 'TimeBasedOn' -Default 'LocalTime')
        Rings          = $rings
        FilePath       = ''
    }

    foreach ($e in @(Test-RingPlan -Plan $plan)) { $errors.Add($e) }
    return @{ Plan = $plan; Errors = @($errors) }
}

function Get-RingLabel {
    param([Parameter(Mandatory)]$Ring)
    return ("Ring {0} '{1}'" -f $Ring.Index, $Ring.Name)
}

function Test-RingPlan {
    <#
    .SYNOPSIS
        Returns the list of problems in a normalized plan. An empty list means
        the plan loads. An empty CollectionID is allowed here (seed plans);
        Test-RingExpansion refuses it before anything runs.
    #>
    param([Parameter(Mandatory)]$Plan)

    $errors = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrWhiteSpace($Plan.Name)) { $errors.Add('The plan has no Name.') }
    if ($Plan.TimeBasedOn -notin @('LocalTime', 'Utc')) {
        $errors.Add(("TimeBasedOn '{0}' is not LocalTime or Utc." -f $Plan.TimeBasedOn))
    }
    $rings = @($Plan.Rings)
    if ($rings.Count -eq 0) { $errors.Add('The plan has no rings.') }

    $seen = @{}
    $lastDeadline = $null
    $lastDeadlineLabel = ''
    foreach ($r in $rings) {
        $label = Get-RingLabel -Ring $r
        if ([string]::IsNullOrWhiteSpace($r.Name)) { $errors.Add(("Ring {0} has no Name." -f $r.Index)) }

        if ($r.CollectionID) {
            if (Test-CollectionIdBuiltIn -CollectionId $r.CollectionID) {
                $errors.Add(("{0} targets built-in collection {1}. Built-in collections are blocked." -f $label, $r.CollectionID))
            }
            elseif ($r.CollectionID -notmatch '^[A-Z0-9]{8}$') {
                $errors.Add(("{0} CollectionID '{1}' is not an 8-character collection ID." -f $label, $r.CollectionID))
            }
            if ($seen.ContainsKey($r.CollectionID)) {
                $errors.Add(("{0} targets {1}, which {2} also targets. Rings must not share a collection." -f $label, $r.CollectionID, $seen[$r.CollectionID]))
            }
            else { $seen[$r.CollectionID] = $label }
        }

        $availOk = ($null -ne $r.AvailableOffsetDays -and -not [double]::IsNaN($r.AvailableOffsetDays) -and $r.AvailableOffsetDays -ge 0 -and $r.AvailableOffsetDays -le $script:RingMaxOffsetDays)
        if ($r.Purpose -notin @('Available', 'Required')) {
            $errors.Add(("{0} Purpose '{1}' is not Available or Required." -f $label, $r.Purpose))
        }
        if (-not $availOk) {
            $errors.Add(("{0} AvailableOffsetDays must be a number of days, 0 to 3650." -f $label))
        }
        if ($r.Purpose -eq 'Required') {
            if ($null -eq $r.DeadlineOffsetDays -or [double]::IsNaN($r.DeadlineOffsetDays) -or $r.DeadlineOffsetDays -lt 0 -or $r.DeadlineOffsetDays -gt $script:RingMaxOffsetDays) {
                $errors.Add(("{0} is Required and needs DeadlineOffsetDays, 0 to 3650." -f $label))
            }
            else {
                if ($availOk -and $r.DeadlineOffsetDays -le $r.AvailableOffsetDays) {
                    $errors.Add(("{0} deadline offset ({1}) must be later than its available offset ({2})." -f $label, $r.DeadlineOffsetDays, $r.AvailableOffsetDays))
                }
                if ($null -ne $lastDeadline -and $r.DeadlineOffsetDays -le $lastDeadline) {
                    $errors.Add(("{0} deadline offset ({1}) must be later than the {2} deadline offset ({3})." -f $label, $r.DeadlineOffsetDays, $lastDeadlineLabel, $lastDeadline))
                }
                $lastDeadline = $r.DeadlineOffsetDays
                $lastDeadlineLabel = $label
            }
        }

        if ($r.UserNotification -notin $script:RingNotification) {
            $errors.Add(("{0} UserNotification '{1}' is not valid." -f $label, $r.UserNotification))
        }
        elseif ($r.Purpose -eq 'Available' -and $r.UserNotification -eq 'HideAll') {
            $errors.Add(("{0} is Available with HideAll: users never see it and it never installs." -f $label))
        }
        if ($r.TaskSequenceAvailability -notin $script:RingTsAvailability) {
            $errors.Add(("{0} TaskSequenceAvailability '{1}' is not valid." -f $label, $r.TaskSequenceAvailability))
        }
        if ($r.FastNetworkOption -notin $script:RingFastNetwork) {
            $errors.Add(("{0} FastNetworkOption '{1}' is not valid." -f $label, $r.FastNetworkOption))
        }
        if ($r.SlowNetworkOption -notin $script:RingSlowNetwork) {
            $errors.Add(("{0} SlowNetworkOption '{1}' is not valid." -f $label, $r.SlowNetworkOption))
        }
        if ($r.RerunBehavior -notin $script:RingRerun) {
            $errors.Add(("{0} RerunBehavior '{1}' is not valid." -f $label, $r.RerunBehavior))
        }
        if ($null -ne $r.SuccessThresholdPercent -and
            ([double]::IsNaN($r.SuccessThresholdPercent) -or $r.SuccessThresholdPercent -lt 0 -or $r.SuccessThresholdPercent -gt 100)) {
            $errors.Add(("{0} SuccessThresholdPercent must be empty or 0 to 100." -f $label))
        }
    }
    return @($errors)
}

function Import-RingPlan {
    <#
    .SYNOPSIS
        Loads one plan file. Throws when the file does not parse or the plan
        fails validation; the message names each failing ring.
    #>
    param([Parameter(Mandatory)][string]$Path)

    $leaf = Split-Path -Path $Path -Leaf
    try {
        $raw = Read-DhBoundedText -Path $Path
        $obj = ConvertTo-RingJsonText -InputObject ($raw | ConvertFrom-Json -ErrorAction Stop)
    }
    catch {
        throw ("Plan {0} failed to load: {1}" -f $leaf, (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The file cannot be read or is not valid JSON.'))
    }
    $result = ConvertTo-RingPlan -InputObject $obj
    if (@($result.Errors).Count -gt 0) {
        throw ("Plan {0} failed to load:`n- {1}" -f $leaf, (@($result.Errors) -join "`n- "))
    }
    $result.Plan.FilePath = $Path
    return $result.Plan
}

function Get-RingPlanList {
    <#
    .SYNOPSIS
        Loads every *.json plan in a folder. Returns @{ Plans; Errors }; a plan
        that fails to load is left out and its error returned.
    #>
    param([Parameter(Mandatory)][string]$Path)

    $plans  = @()
    $errors = @()
    if (-not (Test-Path -LiteralPath $Path)) { return @{ Plans = @(); Errors = @() } }
    foreach ($f in @(Get-ChildItem -LiteralPath $Path -Filter '*.json' -File -ErrorAction SilentlyContinue | Sort-Object Name)) {
        try { $plans += Import-RingPlan -Path $f.FullName }
        catch {
            $errors += (Get-UserErrorText -ErrorRecord $_ -Fallback ('Plan {0} could not be loaded.' -f $f.Name))
            Write-Log ('Ring plan {0} refused: {1}' -f $f.Name, $_.Exception.Message) -Level WARN
        }
    }
    Write-Log ("Ring plans: {0} loaded, {1} refused" -f $plans.Count, $errors.Count)
    return @{ Plans = $plans; Errors = $errors }
}

function Expand-RingPlan {
    <#
    .SYNOPSIS
        Expands a plan into one row per ring with absolute dates. Pure: the
        start time is the only clock input.
    #>
    param(
        [Parameter(Mandatory)]$Plan,
        [Parameter(Mandatory)][datetime]$Start
    )

    $rows = foreach ($r in @($Plan.Rings)) {
        $row = [ordered]@{}
        foreach ($p in $r.PSObject.Properties) { $row[$p.Name] = $p.Value }
        $row['AvailableDateTime'] = $Start.AddDays([double]$r.AvailableOffsetDays)
        $row['DeadlineDateTime']  = if ($r.Purpose -eq 'Required' -and $null -ne $r.DeadlineOffsetDays) { $Start.AddDays([double]$r.DeadlineOffsetDays) } else { $null }
        [PSCustomObject]$row
    }
    return ,@($rows)
}

function Get-RingNow {
    <#
    .SYNOPSIS
        The clock that ring times are compared with. Ring times of a plan with
        TimeBasedOn Utc are UTC wall-clock values, so they compare with
        UtcNow; DateTime comparison ignores Kind and compares ticks only.
    #>
    param([ValidateSet('LocalTime', 'Utc')][string]$TimeBasedOn = 'LocalTime')
    if ($TimeBasedOn -eq 'Utc') { return [datetime]::UtcNow }
    return Get-Date
}

function Test-RingExpansion {
    <#
    .SYNOPSIS
        Validates the rows a ring run submits. Returns @{ Errors; Warnings }.
        Errors block the run; warnings need the operator to confirm.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][array]$Rings,
        [datetime]$Now = (Get-Date)
    )

    $errors   = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]
    if (@($Rings).Count -eq 0) { $errors.Add('There are no rings to run.') }

    $seen = @{}
    $lastDeadline = $null
    $lastLabel = ''
    foreach ($r in @($Rings)) {
        $label = Get-RingLabel -Ring $r
        $cid = ([string]$r.CollectionID).Trim().ToUpperInvariant()
        if ($cid.Length -eq 0) {
            $errors.Add(("{0} has no target collection." -f $label))
        }
        elseif (Test-CollectionIdBuiltIn -CollectionId $cid) {
            $errors.Add(("{0} targets built-in collection {1}. Built-in collections are blocked." -f $label, $cid))
        }
        elseif ($seen.ContainsKey($cid)) {
            $errors.Add(("{0} targets {1}, which {2} also targets. Rings must not share a collection." -f $label, $cid, $seen[$cid]))
        }
        else { $seen[$cid] = $label }

        $available = ConvertFrom-RingDateText $r.AvailableDateTime
        $deadline  = ConvertFrom-RingDateText $r.DeadlineDateTime
        if ($null -eq $available) { $errors.Add(("{0} has no available time." -f $label)); continue }

        if ($r.Purpose -eq 'Required') {
            if ($null -eq $deadline) {
                $errors.Add(("{0} is Required and has no deadline." -f $label))
            }
            else {
                if ($deadline -le $available) {
                    $errors.Add(("{0} deadline {1} must be later than its available time {2}." -f $label,
                        $deadline.ToString('yyyy-MM-dd HH:mm'), $available.ToString('yyyy-MM-dd HH:mm')))
                }
                if ($deadline -le $Now) {
                    $errors.Add(("{0} deadline {1} is in the past; the deployment would enforce at once." -f $label, $deadline.ToString('yyyy-MM-dd HH:mm')))
                }
                if ($null -ne $lastDeadline -and $deadline -le $lastDeadline) {
                    $errors.Add(("{0} deadline {1} must be later than the {2} deadline {3}." -f $label,
                        $deadline.ToString('yyyy-MM-dd HH:mm'), $lastLabel, $lastDeadline.ToString('yyyy-MM-dd HH:mm')))
                }
                $lastDeadline = $deadline
                $lastLabel = $label
            }
        }
        if ($r.Purpose -eq 'Available' -and $r.UserNotification -eq 'HideAll') {
            $errors.Add(("{0} is Available with HideAll: users never see it and it never installs." -f $label))
        }
        if ($available -lt $Now.AddMinutes(-5)) {
            $warnings.Add(("{0} available time {1} is in the past; clients see it at once." -f $label, $available.ToString('yyyy-MM-dd HH:mm')))
        }
    }
    return @{ Errors = @($errors); Warnings = @($warnings) }
}

# ---------------------------------------------------------------------------
# Ring runs (hold later rings)
# ---------------------------------------------------------------------------
# Run file: <plan>_<objectKey>_<yyyyMMdd-HHmmss>.json in the run-state folder.
# Ring status moves Held -> Creating -> Created and Created -> Removed
# (Reconcile). A finished run moves to the closed subfolder.

function New-RingRunId {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Returns a new GUID string.')]
    param()
    return [guid]::NewGuid().ToString()
}

function Get-RingSafeFileToken {
    param([AllowEmptyString()][AllowNull()][string]$Text)
    $s = ([string]$Text) -replace '[^A-Za-z0-9_\-]', '_'
    if ([string]::IsNullOrWhiteSpace($s)) { $s = 'unnamed' }
    return $s
}

function Get-RingRunFileName {
    param(
        [Parameter(Mandatory)][string]$PlanName,
        [Parameter(Mandatory)][string]$ObjectKey,
        [Parameter(Mandatory)][datetime]$Stamp
    )
    return ('{0}_{1}_{2}.json' -f (Get-RingSafeFileToken $PlanName), (Get-RingSafeFileToken $ObjectKey), $Stamp.ToString('yyyyMMdd-HHmmss'))
}

function Get-RingFreePath {
    <#
    .SYNOPSIS
        Returns Path when no file exists there, else the first free
        <name>-2.json, <name>-3.json, ... beside it. With -AlsoCheckFolder, a
        name taken in that folder counts as taken too.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$AlsoCheckFolder
    )
    $dir  = Split-Path -Path $Path -Parent
    $base = [System.IO.Path]::GetFileNameWithoutExtension($Path)
    $ext  = [System.IO.Path]::GetExtension($Path)
    $n = 1
    $candidate = $Path
    while ((Test-Path -LiteralPath $candidate) -or
           ($AlsoCheckFolder -and (Test-Path -LiteralPath (Join-Path $AlsoCheckFolder (Split-Path -Path $candidate -Leaf))))) {
        $n++
        $candidate = Join-Path $dir ('{0}-{1}{2}' -f $base, $n, $ext)
    }
    return $candidate
}

function New-RingRunFile {
    <#
    .SYNOPSIS
        Writes a new run file under a name no open or closed run uses. The
        file is opened with FileMode.CreateNew, so two sessions that pick the
        same name at the same moment cannot both write it. Returns the path.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Creates the tool''s own run-state file.')]
    param(
        [Parameter(Mandatory)]$Run,
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][string]$FileName
    )

    if (-not (Test-Path -LiteralPath $Folder)) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null }
    $closed = Join-Path $Folder 'closed'
    $json = $Run | ConvertTo-Json -Depth 8
    $bytes = (New-Object System.Text.UTF8Encoding $false).GetBytes($json)
    for ($attempt = 0; $attempt -lt 20; $attempt++) {
        $path = Get-RingFreePath -Path (Join-Path $Folder $FileName) -AlsoCheckFolder $closed
        try {
            $fs = [System.IO.File]::Open($path, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        }
        catch {
            if (Test-Path -LiteralPath $path) { continue }
            throw
        }
        try { $fs.Write($bytes, 0, $bytes.Length) } finally { $fs.Dispose() }
        return $path
    }
    throw "No free run file name for $FileName in $Folder."
}

function Get-RingObjectIdentity {
    param(
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type,
        [Parameter(Mandatory)]$TargetObject,
        [string]$ProgramName
    )
    switch ($Type) {
        'Application'  { $id = [string]$TargetObject.PackageID; $name = [string]$TargetObject.LocalizedDisplayName }
        'Package'      { $id = [string]$TargetObject.PackageID; $name = [string]$TargetObject.Name }
        'TaskSequence' { $id = [string]$TargetObject.PackageID; $name = [string]$TargetObject.Name }
        'SUG'          { $id = [string]$TargetObject.CI_ID;     $name = [string]$TargetObject.LocalizedDisplayName }
    }
    return [ordered]@{
        Type        = $Type
        ID          = $id
        Name        = $name
        ProgramName = if ($Type -eq 'Package') { $ProgramName } else { $null }
    }
}

function Get-DuplicateCheckFailure {
    param([AllowNull()]$Result)

    foreach ($candidate in @($Result)) {
        if ($null -eq $candidate) { continue }
        $marker = $candidate.PSObject.Properties['DuplicateCheckFailed']
        if ($null -ne $marker -and [bool]$marker.Value) { return $candidate }
    }
    return $null
}

function Get-RingDeploymentReference {
    param(
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type,
        [Parameter(Mandatory)]$Deployment
    )

    $idProperties = switch ($Type) {
        'Application'  { @('AssignmentUniqueID', 'DeploymentUniqueID', 'DeploymentID') }
        'Package'      { @('AdvertisementID', 'DeploymentID') }
        'TaskSequence' { @('AdvertisementID', 'DeploymentID') }
        'SUG'          { @('AssignmentUniqueID', 'DeploymentUniqueID', 'DeploymentID') }
    }
    $deploymentId = ''
    foreach ($propertyName in $idProperties) {
        $property = $Deployment.PSObject.Properties[$propertyName]
        if ($null -ne $property -and -not [string]::IsNullOrWhiteSpace([string]$property.Value)) {
            $deploymentId = [string]$property.Value
            break
        }
    }
    $assignmentId = $null
    $assignmentProperty = $Deployment.PSObject.Properties['AssignmentID']
    if ($null -ne $assignmentProperty -and $null -ne $assignmentProperty.Value) {
        $assignmentId = [string]$assignmentProperty.Value
    }
    if ([string]::IsNullOrWhiteSpace($deploymentId)) {
        throw ("Could not determine the deployment ID for a {0} deployment during recovery." -f $Type)
    }
    return @{ DeploymentID = $deploymentId; AssignmentID = $assignmentId }
}

function New-RingRun {
    <#
    .SYNOPSIS
        Builds the run-state object for a hold-later-rings run. Every ring
        starts Held; the caller creates ring 1 and records it.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Builds an in-memory run object.')]
    param(
        [Parameter(Mandatory)][string]$PlanName,
        [Parameter(Mandatory)][System.Collections.IDictionary]$Object,
        [Parameter(Mandatory)][array]$Rings,
        [Parameter(Mandatory)][string]$RunId,
        [ValidateSet('LocalTime', 'Utc')][string]$TimeBasedOn = 'LocalTime',
        [datetime]$CreatedAt = (Get-Date)
    )

    # Display-only columns of the preview grid; the run file keeps data only.
    $skip = @('AvailableText', 'DeadlineText', 'ThresholdText', 'Checks')
    $ringRows = foreach ($r in $Rings) {
        $row = [ordered]@{}
        foreach ($p in $r.PSObject.Properties) { if ($p.Name -notin $skip) { $row[$p.Name] = $p.Value } }
        $row['AvailableDateTime'] = ConvertTo-RingDateText $r.AvailableDateTime
        $row['DeadlineDateTime']  = ConvertTo-RingDateText $r.DeadlineDateTime
        $row['Status']            = 'Held'
        $row['DeploymentID']      = $null
        $row['AssignmentID']      = $null
        $row['CreatingAt']        = $null
        $row['CreatedAt']         = $null
        $row['RemovedAt']         = $null
        $row['ShiftedMinutes']    = 0
        $row
    }

    $run = [ordered]@{
        SchemaVersion  = 1
        RunId          = $RunId
        PlanName       = $PlanName
        TimeBasedOn    = $TimeBasedOn
        HoldLaterRings = $true
        CreatedAt      = ConvertTo-RingDateText $CreatedAt
        CreatedBy      = "$env:USERDOMAIN\$env:USERNAME"
        ClosedAt       = $null
        Object         = $Object
        Rings          = @($ringRows)
    }
    $copy = ConvertTo-RingJsonText -InputObject ($run | ConvertTo-Json -Depth 8 | ConvertFrom-Json)
    $copy.Rings = @($copy.Rings)
    return $copy
}

function Save-RingRun {
    <#
    .SYNOPSIS
        Writes the run file through a temporary file and a replace, so a
        reader never sees a half-written file.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes the tool''s own run-state file.')]
    param(
        [Parameter(Mandatory)]$Run,
        [Parameter(Mandatory)][string]$Path
    )

    $dir = Split-Path -Path $Path -Parent
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $json = $Run | ConvertTo-Json -Depth 8
    $tmp  = $Path + '.tmp'
    [System.IO.File]::WriteAllText($tmp, $json, (New-Object System.Text.UTF8Encoding $false))
    if (Test-Path -LiteralPath $Path) {
        # PowerShell converts $null to "" for a string argument; File.Replace
        # rejects "" as a backup path. [NullString] passes a real null.
        [System.IO.File]::Replace($tmp, $Path, [NullString]::Value)
    }
    else {
        [System.IO.File]::Move($tmp, $Path)
    }
}

function Read-RingRun {
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) { throw "Run file not found: $Path" }
    $run = ConvertTo-RingJsonText -InputObject ((Read-DhBoundedText -Path $Path) | ConvertFrom-Json)
    if ($null -eq $run -or $null -eq $run.PSObject.Properties['RunId'] -or $null -eq $run.PSObject.Properties['Rings']) {
        throw "Run file is not a ring run: $Path"
    }
    $run.Rings = @($run.Rings)
    return $run
}

function Get-RingRunRing {
    param([Parameter(Mandatory)]$Run, [Parameter(Mandatory)][int]$RingIndex)
    foreach ($r in @($Run.Rings)) { if ([int]$r.Index -eq $RingIndex) { return $r } }
    return $null
}

function Set-RingRunRingStatus {
    <#
    .SYNOPSIS
        Applies one status transition: Held -> Creating -> Created, a failed
        Creating -> Held retry, or Created -> Removed. Held -> Created remains
        accepted for compatibility with existing callers and run files.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates an in-memory run object only.')]
    param(
        [Parameter(Mandatory)]$Run,
        [Parameter(Mandatory)][int]$RingIndex,
        [Parameter(Mandatory)][ValidateSet('Creating', 'Held', 'Created', 'Removed')][string]$Status,
        [string]$DeploymentID,
        $AssignmentID,
        [datetime]$At = (Get-Date)
    )

    $ring = Get-RingRunRing -Run $Run -RingIndex $RingIndex
    if ($null -eq $ring) { throw "Ring $RingIndex is not in this run." }
    $current = [string]$ring.Status

    if ($Status -eq 'Creating') {
        if ($current -ne 'Held') { throw "Ring $RingIndex is $current; only a Held ring can become Creating." }
        $ring.Status       = 'Creating'
        $ring.CreatingAt   = ConvertTo-RingDateText $At
        $ring.DeploymentID = $null
        $ring.AssignmentID = $null
    }
    elseif ($Status -eq 'Held') {
        if ($current -ne 'Creating') { throw "Ring $RingIndex is $current; only a Creating ring can return to Held." }
        $ring.Status       = 'Held'
        $ring.CreatingAt   = $null
        $ring.DeploymentID = $null
        $ring.AssignmentID = $null
    }
    elseif ($Status -eq 'Created') {
        if ($current -notin @('Held', 'Creating')) { throw "Ring $RingIndex is $current; only a Held ring can become Created." }
        if ([string]::IsNullOrWhiteSpace($DeploymentID)) { throw "Ring $RingIndex needs a deployment ID to become Created." }
        $ring.Status       = 'Created'
        $ring.DeploymentID = $DeploymentID
        $ring.AssignmentID = if ($null -ne $AssignmentID) { [string]$AssignmentID } else { $null }
        $ring.CreatedAt    = ConvertTo-RingDateText $At
        $ring.CreatingAt   = $null
    }
    else {
        if ($current -ne 'Created') { throw "Ring $RingIndex is $current; only a Created ring can become Removed." }
        $ring.Status    = 'Removed'
        $ring.RemovedAt = ConvertTo-RingDateText $At
    }
    return $Run
}

function Get-RingRunNextHeld {
    <#
    .SYNOPSIS
        Returns the index of the first Held or Creating ring, or 0 when none
        is pending. Creating rings block later rings until reconciliation.
    #>
    param([Parameter(Mandatory)]$Run)
    foreach ($r in @($Run.Rings | Sort-Object { [int]$_.Index })) {
        if ([string]$r.Status -in @('Held', 'Creating')) { return [int]$r.Index }
    }
    return 0
}

function Test-RingRunFinished {
    <#
    .SYNOPSIS
        A run is finished when no ring is Held or Creating, or when the ring
        before the next pending ring was Removed (nothing can be promoted).
    #>
    param([Parameter(Mandatory)]$Run)
    $next = Get-RingRunNextHeld -Run $Run
    if ($next -eq 0) { return $true }
    $nextRing = Get-RingRunRing -Run $Run -RingIndex $next
    if ([string]$nextRing.Status -eq 'Creating') { return $false }
    $prev = Get-RingRunRing -Run $Run -RingIndex ($next - 1)
    return ($null -ne $prev -and [string]$prev.Status -eq 'Removed')
}

function Test-RingRunPromotable {
    <#
    .SYNOPSIS
        Decides whether a ring can be promoted, from a run object read fresh
        from disk. Returns @{ Ok; Reason }.
    #>
    param(
        [Parameter(Mandatory)]$Run,
        [Parameter(Mandatory)][int]$RingIndex
    )

    if ($Run.ClosedAt) { return @{ Ok = $false; Reason = 'The run is closed.' } }
    $ring = Get-RingRunRing -Run $Run -RingIndex $RingIndex
    if ($null -eq $ring) { return @{ Ok = $false; Reason = "Ring $RingIndex is not in this run." } }
    if ([string]$ring.Status -eq 'Creating') {
        return @{ Ok = $false; Reason = ("Ring {0} has an unresolved create attempt. Refresh and Reconcile before trying again." -f $RingIndex) }
    }
    if ([string]$ring.Status -ne 'Held') {
        return @{ Ok = $false; Reason = ("Ring {0} is {1}, not Held. The run file changed after it was loaded." -f $RingIndex, $ring.Status) }
    }
    $next = Get-RingRunNextHeld -Run $Run
    if ($next -ne $RingIndex) {
        return @{ Ok = $false; Reason = ("Ring {0} is not the next held ring; ring {1} is." -f $RingIndex, $next) }
    }
    if ($RingIndex -gt 1) {
        $prev = Get-RingRunRing -Run $Run -RingIndex ($RingIndex - 1)
        if ([string]$prev.Status -ne 'Created') {
            return @{ Ok = $false; Reason = ("Ring {0} is {1}; Promote needs it Created." -f ($RingIndex - 1), $prev.Status) }
        }
    }
    return @{ Ok = $true; Reason = '' }
}

function Get-RingPromoteShift {
    <#
    .SYNOPSIS
        Returns the minutes to add to a held ring whose deadline passed, so it
        becomes available at the next whole minute and keeps its
        available-to-deadline gap. Returns 0 when the deadline is still ahead
        or there is none.
    #>
    param(
        [Parameter(Mandatory)]$Ring,
        [datetime]$Now = (Get-Date)
    )
    $deadline  = ConvertFrom-RingDateText $Ring.DeadlineDateTime
    $available = ConvertFrom-RingDateText $Ring.AvailableDateTime
    if ($null -eq $deadline -or $deadline -gt $Now) { return 0 }
    $start = $Now.Date.AddHours($Now.Hour).AddMinutes($Now.Minute + 1)
    return [int][math]::Ceiling(($start - $available).TotalMinutes)
}

function Move-RingRunSchedule {
    <#
    .SYNOPSIS
        Adds minutes to the dates of every Held ring from FromIndex on.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates an in-memory run object only.')]
    param(
        [Parameter(Mandatory)]$Run,
        [Parameter(Mandatory)][int]$FromIndex,
        [Parameter(Mandatory)][int]$Minutes
    )
    if ($Minutes -eq 0) { return $Run }
    foreach ($r in @($Run.Rings)) {
        if ([int]$r.Index -lt $FromIndex -or [string]$r.Status -ne 'Held') { continue }
        $r.AvailableDateTime = ConvertTo-RingDateText ((ConvertFrom-RingDateText $r.AvailableDateTime).AddMinutes($Minutes))
        if ($r.DeadlineDateTime) {
            $r.DeadlineDateTime = ConvertTo-RingDateText ((ConvertFrom-RingDateText $r.DeadlineDateTime).AddMinutes($Minutes))
        }
        $r.ShiftedMinutes = [int]$r.ShiftedMinutes + $Minutes
    }
    return $Run
}

function Test-RingRunLockStale {
    <#
    .SYNOPSIS
        Returns $true when a run lock is left over from a session that no longer exists.
    .DESCRIPTION
        The lock text holds the computer name, the process id and the UTC time of the session that took it.
        The lock is stale only when all three hold: it was taken on this computer, it is older than
        StaleAfterHours, and no process with that id has run since the lock was taken. A lock from another
        computer, and a lock in an older format, is never stale: this computer cannot see that session.
    #>
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)][string]$LockPath,
        [int]$StaleAfterHours = 12
    )
    try { $text = [System.IO.File]::ReadAllText($LockPath) } catch { return $false }
    if ($text -notmatch ' on (?<computer>\S+) at .*\(process (?<pid>\d+), UTC (?<utc>\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})Z\)') { return $false }
    if ($Matches['computer'] -ne $env:COMPUTERNAME) { return $false }
    $parsed = [datetime]::MinValue
    if (-not [datetime]::TryParseExact($Matches['utc'], 'yyyy-MM-ddTHH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) { return $false }
    $taken = [datetime]::SpecifyKind($parsed, [System.DateTimeKind]::Utc)
    if (([datetime]::UtcNow - $taken).TotalHours -lt $StaleAfterHours) { return $false }
    $owner = Get-Process -Id ([int]$Matches['pid']) -ErrorAction SilentlyContinue
    if ($null -eq $owner) { return $true }
    # A process that started after the lock was taken reuses the id; the session of the lock is gone.
    try { return ($owner.StartTime.ToUniversalTime() -gt $taken.AddMinutes(1)) } catch { return $false }
}

function Enter-RingRunLock {
    <#
    .SYNOPSIS
        Takes <run>.lock with FileMode.CreateNew, which fails when the lock
        exists (also on an SMB share). Returns the lock path; throws when
        another session holds it.
    .DESCRIPTION
        The lock records the user, the computer, the process id and the UTC time. A lock that
        Test-RingRunLockStale reports as stale is removed once, with a log entry, and taken again.
    #>
    param([Parameter(Mandatory)][string]$Path)

    $lock = $Path + '.lock'
    $fs = $null
    for ($attempt = 1; $attempt -le 2 -and $null -eq $fs; $attempt++) {
        try {
            $fs = [System.IO.File]::Open($lock, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        }
        catch {
            if ($attempt -eq 1) {
                # Remove the lock only when it still holds the text that was judged stale: another session may have removed it
                # and taken a new lock in the meantime.
                $judged = $null
                try { $judged = [System.IO.File]::ReadAllText($lock) } catch { $null = $_ }
                if ($null -ne $judged -and (Test-RingRunLockStale -LockPath $lock)) {
                    $now = $null
                    try { $now = [System.IO.File]::ReadAllText($lock) } catch { $null = $_ }
                    if ($judged -ceq $now) {
                        Write-Log ("Removed the stale run lock {0}." -f $lock) -Level WARN
                        Remove-Item -LiteralPath $lock -Force -ErrorAction SilentlyContinue
                        continue
                    }
                }
            }
            $owner = 'an unknown session'
            try { $owner = [System.IO.File]::ReadAllText($lock) } catch { $null = $_ }
            throw ("The run file is locked by {0}. If nobody is working on this run, delete {1}." -f $owner, $lock)
        }
    }
    try {
        $text = "{0}\{1} on {2} at {3} (process {4}, UTC {5}Z)" -f $env:USERDOMAIN, $env:USERNAME, $env:COMPUTERNAME, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $PID, [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($text)
        $fs.Write($bytes, 0, $bytes.Length)
    }
    finally { $fs.Dispose() }
    return $lock
}

function Exit-RingRunLock {
    param([AllowEmptyString()][AllowNull()][string]$LockPath)
    if ($LockPath -and (Test-Path -LiteralPath $LockPath)) { Remove-Item -LiteralPath $LockPath -Force -ErrorAction SilentlyContinue }
}

function Get-RingDeploymentSummary {
    <#
    .SYNOPSIS
        Reads live counts for one deployment with Get-CMDeployment
        -DeploymentId. Found is $true, $false (the site has no such
        deployment), or $null (the read failed; Error says why).
    #>
    param([AllowEmptyString()][AllowNull()][string]$DeploymentId)

    $empty = [ordered]@{ Found = $null; Summarized = $false; Targeted = 0; Success = 0; Errors = 0; InProgress = 0; Unknown = 0; Other = 0; SummarizationTime = $null; Error = $null }
    if ([string]::IsNullOrWhiteSpace($DeploymentId)) {
        $empty.Error = 'No deployment ID is recorded for this ring.'
        return [PSCustomObject]$empty
    }
    try {
        $d = @(Get-CMDeployment -DeploymentId $DeploymentId -ErrorAction Stop)
    }
    catch {
        $empty.Error = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The deployment status could not be read. See the log file.')
        Write-Log ("Deployment summary read failed for {0}: {1}" -f $DeploymentId, $_.Exception.Message) -Level WARN
        return [PSCustomObject]$empty
    }
    if ($d.Count -eq 0 -or $null -eq $d[0]) {
        $empty.Found = $false
        return [PSCustomObject]$empty
    }
    return ConvertTo-RingSummary -Deployment $d[0]
}

function Get-DhFailedApplicationDeploymentList {
    <#
    .SYNOPSIS
        Returns application deployments that have failed devices.

    .DESCRIPTION
        Reads failed-status summaries and counts unique devices from error
        asset records. It does not change the deployment or any device.

    .EXAMPLE
        Get-DhFailedApplicationDeploymentList

    .INPUTS
        None.

    .OUTPUTS
        System.Management.Automation.PSCustomObject. One row per application
        deployment with AssignmentID, AssignmentUniqueID, Application,
        Collection, CollectionID, Purpose, and FailedDevices.

    .NOTES
        Version: 1.0.20261210.0
    #>
    [CmdletBinding()]
    param()

    $query = 'SELECT AssignmentID, AssignmentUniqueID, AppName, CollectionID, CollectionName, DeploymentIntent, Total FROM SMS_AppDeploymentStatus WHERE StatusType = 5'
    $rows = @(Invoke-CMWmiQuery -Query $query -Option Fast -ErrorAction Stop)
    if ($rows.Count -eq 0) { return @() }

    # The status summary is keyed by deployment type and enforcement state.
    # Count unique machines from the asset records so a device with more than
    # one failed deployment type is counted once for its application deployment.
    $deviceQuery = 'SELECT AssignmentUniqueID, MachineName FROM SMS_AppDeploymentErrorAssetDetails'
    $deviceRows = @(Invoke-CMWmiQuery -Query $deviceQuery -Option Fast -ErrorAction Stop)
    $devicesByAssignment = @{}
    foreach ($deviceRow in $deviceRows) {
        $uniqueId = [string]$deviceRow.AssignmentUniqueID
        $machineName = [string]$deviceRow.MachineName
        if ([string]::IsNullOrWhiteSpace($uniqueId) -or [string]::IsNullOrWhiteSpace($machineName)) { continue }
        $key = $uniqueId.ToUpperInvariant()
        if (-not $devicesByAssignment.ContainsKey($key)) {
            $devicesByAssignment[$key] = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        }
        [void]$devicesByAssignment[$key].Add($machineName)
    }

    $byAssignment = @{}
    foreach ($row in $rows) {
        $uniqueId = [string]$row.AssignmentUniqueID
        if ([string]::IsNullOrWhiteSpace($uniqueId)) { continue }
        $key = $uniqueId.ToUpperInvariant()
        if ($byAssignment.ContainsKey($key)) {
            continue
        }
        $purpose = switch ([int]$row.DeploymentIntent) {
            1 { 'Required' }
            2 { 'Available' }
            3 { 'Simulate' }
            default { 'Unknown' }
        }
        $byAssignment[$key] = [PSCustomObject][ordered]@{
            AssignmentID       = [int]$row.AssignmentID
            AssignmentUniqueID = $uniqueId
            Application        = [string]$row.AppName
            Collection         = [string]$row.CollectionName
            CollectionID       = [string]$row.CollectionID
            Purpose            = $purpose
            FailedDevices      = if ($devicesByAssignment.ContainsKey($key)) { $devicesByAssignment[$key].Count } else { 0 }
        }
    }
    return @($byAssignment.Values | Sort-Object Application, Collection, AssignmentID)
}

function Get-DhFailedApplicationDeploymentDevices {
    <#
    .SYNOPSIS
        Returns failed devices for one application deployment.

    .DESCRIPTION
        Reads error assets from the SMS Provider by assignment unique ID.
        It does not trigger a retry or change a device. ErrorText holds the text
        of the error code, and is empty for 0 and for a code with no known text.

    .PARAMETER AssignmentUniqueID
        The assignment unique ID of one application deployment.

    .EXAMPLE
        Get-DhFailedApplicationDeploymentDevices -AssignmentUniqueID $deployment.AssignmentUniqueID

    .INPUTS
        None.

    .OUTPUTS
        System.Management.Automation.PSCustomObject. One row per failed device.

    .NOTES
        Version: 1.0.20261210.0
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$AssignmentUniqueID)

    $escapedId = $AssignmentUniqueID.Replace('\', '\\').Replace("'", "\'")
    $query = "SELECT AssignmentID, AssignmentUniqueID, AppName, CollectionID, CollectionName, DeploymentIntent, DTName, EnforcementState, ErrorCode, MachineName, StartTime, UserName FROM SMS_AppDeploymentErrorAssetDetails WHERE AssignmentUniqueID = '$escapedId'"
    $rows = @(Invoke-CMWmiQuery -Query $query -Option Fast -ErrorAction Stop)
    foreach ($row in $rows) {
        $state = switch ([int]$row.EnforcementState) {
            5000 { 'Error' }
            5001 { 'Evaluation failed' }
            5002 { 'Install failed' }
            5003 { 'Content download failed' }
            5004 { 'Dependency install failed' }
            5005 { 'Dependency content download failed' }
            5006 { 'Rules conflict' }
            5007 { 'Waiting for retry after an error' }
            5008 { 'Superseded uninstall failed' }
            5009 { 'Superseded download failed' }
            5010 { 'Virtual environment update failed' }
            5011 { 'License install failed' }
            5012 { 'Allow all trusted apps read failed' }
            5013 { 'No licenses available' }
            5014 { 'OS not supported' }
            default { 'Error (state ' + [int]$row.EnforcementState + ')' }
        }
        [PSCustomObject][ordered]@{
            Application        = [string]$row.AppName
            Collection         = [string]$row.CollectionName
            CollectionID       = [string]$row.CollectionID
            MachineName        = [string]$row.MachineName
            UserName           = [string]$row.UserName
            DeploymentType     = [string]$row.DTName
            Failure            = $state
            EnforcementState   = [int]$row.EnforcementState
            ErrorCode          = [uint32]$row.ErrorCode
            ErrorCodeHex       = ('0x{0:X8}' -f [uint32]$row.ErrorCode)
            ErrorText          = [string]$(if (Get-Command -Name Get-SuiteErrorText -ErrorAction SilentlyContinue) { Get-SuiteErrorText -Code ([uint32]$row.ErrorCode) })
            StartTime          = $row.StartTime
            AssignmentID       = [int]$row.AssignmentID
            AssignmentUniqueID = [string]$row.AssignmentUniqueID
        }
    }
}

function Get-DhUniqueMachineCount {
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Rows)

    $machines = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($row in $Rows) {
        $machineName = [string]$row.MachineName
        if (-not [string]::IsNullOrWhiteSpace($machineName)) { [void]$machines.Add($machineName) }
    }
    return $machines.Count
}

function Export-DhFailedApplicationDeploymentDevicesCsv {
    <#
    .SYNOPSIS
        Exports failed application deployment devices to CSV.

    .DESCRIPTION
        Writes the selected deployment's failed-device rows to a CSV file.

    .PARAMETER Records
        Failed-device rows returned by Get-DhFailedApplicationDeploymentDevices.

    .PARAMETER OutputPath
        Destination CSV file path.

    .EXAMPLE
        Export-DhFailedApplicationDeploymentDevicesCsv -Records $rows -OutputPath 'C:\Reports\failed-devices.csv'

    .INPUTS
        System.Management.Automation.PSCustomObject.

    .OUTPUTS
        None.

    .NOTES
        Version: 1.0.20261210.0
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Records,
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$OutputPath
    )

    if ($Records.Count -eq 0) { throw 'There are no failed devices to export.' }
    $columns = @('Application', 'Collection', 'CollectionID', 'MachineName', 'UserName', 'DeploymentType', 'Failure', 'EnforcementState', 'ErrorCode', 'ErrorCodeHex', 'ErrorText', 'StartTime', 'AssignmentID', 'AssignmentUniqueID')
    $textColumns = @('Application', 'Collection', 'CollectionID', 'MachineName', 'UserName', 'DeploymentType', 'Failure', 'ErrorCodeHex', 'ErrorText', 'AssignmentUniqueID')
    $safeRecords = foreach ($record in $Records) {
        $values = [ordered]@{}
        foreach ($column in $columns) {
            $value = $record.PSObject.Properties[$column].Value
            if ($column -in $textColumns -and $null -ne $value) {
                $value = ConvertTo-DhCsvSafeText -Value ([string]$value)
            }
            $values[$column] = $value
        }
        [PSCustomObject]$values
    }
    $safeRecords | Export-Csv -LiteralPath $OutputPath -NoTypeInformation -Encoding UTF8
    Write-Log ("Exported failed application deployment devices CSV to {0}" -f $OutputPath)
}

function Invoke-DhFailedApplicationDeploymentListWorker {
    <#
    .SYNOPSIS
        Runs the failed-application deployment list worker.

    .DESCRIPTION
        Stores the deployment list in the shared worker result state.

    .PARAMETER State
        The shared state hashtable provided by Invoke-SuiteUiWork.

    .EXAMPLE
        Invoke-DhFailedApplicationDeploymentListWorker -State $State

    .INPUTS
        System.Collections.IDictionary.

    .OUTPUTS
        None. The function sets State['Result'].

    .NOTES
        Version: 1.0.20261210.1
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Collections.IDictionary]$State)

    $State['Result'] = @(Get-DhFailedApplicationDeploymentList)
}

function Invoke-DhFailedApplicationDeploymentDevicesWorker {
    <#
    .SYNOPSIS
        Runs the failed-device detail worker for one deployment.

    .DESCRIPTION
        Stores the selected deployment's failed-device records in the shared worker result state.

    .PARAMETER State
        The shared state hashtable provided by Invoke-SuiteUiWork.

    .PARAMETER AssignmentUniqueID
        The selected application's deployment assignment unique ID.

    .EXAMPLE
        Invoke-DhFailedApplicationDeploymentDevicesWorker -State $State -AssignmentUniqueID $id

    .INPUTS
        System.Collections.IDictionary.

    .OUTPUTS
        None. The function sets State['Result'].

    .NOTES
        Version: 1.0.20261210.1
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Collections.IDictionary]$State,
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$AssignmentUniqueID
    )

    $State['Result'] = @(Get-DhFailedApplicationDeploymentDevices -AssignmentUniqueID $AssignmentUniqueID)
}

function ConvertTo-RingSummary {
    param([Parameter(Mandatory)]$Deployment, [string]$CorrectedDeploymentID)
    return [PSCustomObject][ordered]@{
        Found                 = $true
        Summarized            = $true
        Targeted              = [int]$Deployment.NumberTargeted
        Success               = [int]$Deployment.NumberSuccess
        Errors                = [int]$Deployment.NumberErrors
        InProgress            = [int]$Deployment.NumberInProgress
        Unknown               = [int]$Deployment.NumberUnknown
        Other                 = [int]$Deployment.NumberOther
        SummarizationTime     = $Deployment.SummarizationTime
        Error                 = $null
        CorrectedDeploymentID = if ($CorrectedDeploymentID) { $CorrectedDeploymentID } else { $null }
    }
}

function Test-RingDeploymentExist {
    <#
    .SYNOPSIS
        Reads the deployment object itself (SMS_ApplicationAssignment,
        SMS_UpdateGroupAssignment, or SMS_Advertisement) by its deployment ID,
        not its summary row. Returns @{ Exists; Error }: Exists is $true,
        $false, or $null when the read failed.
    #>
    param(
        [Parameter(Mandatory)][string]$DeploymentId,
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$ObjectType
    )

    try {
        $found = switch ($ObjectType) {
            'Application'  { Get-CMApplicationDeployment -DeploymentId $DeploymentId -ErrorAction Stop }
            'Package'      { Get-CMPackageDeployment -DeploymentId $DeploymentId -ErrorAction Stop }
            'TaskSequence' { Get-CMTaskSequenceDeployment -DeploymentId $DeploymentId -Fast -ErrorAction Stop }
            'SUG'          { Get-CMUpdateGroupDeployment -DeploymentId $DeploymentId -ErrorAction Stop }
        }
    }
    catch {
        return @{ Exists = $null; Error = (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The deployment could not be read from the site. See the log file.') }
    }
    return @{ Exists = (@($found | Where-Object { $null -ne $_ }).Count -gt 0); Error = $null }
}

function Test-RingDeploymentIdForm {
    <#
    .SYNOPSIS
        True when the ID has the form the per-type cmdlets take: a GUID
        (AssignmentUniqueID) for an application or software update group, an
        8-character AdvertisementID for a package or task sequence.
    #>
    param(
        [AllowEmptyString()][AllowNull()][string]$DeploymentId,
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$ObjectType
    )
    $id = ([string]$DeploymentId).Trim()
    if ($ObjectType -in @('Application', 'SUG')) {
        $g = [guid]::Empty
        return [guid]::TryParse($id, [ref]$g)
    }
    return ($id -match '^[A-Za-z0-9]{8}$')
}

function Get-RingLiveSummary {
    <#
    .SYNOPSIS
        Live counts for one created ring, in three reads:
          1. the summary row by deployment ID;
          2. the summary rows of the ring's collection, matched on the
             recorded DeploymentID or AssignmentID (a match under another
             DeploymentID returns CorrectedDeploymentID);
          3. the deployment object itself by deployment ID.
        The summary rows come from site summarization and can lag a new
        deployment, so only read 3 decides a deletion: Found = $false only
        when the object is gone. An object without a summary row returns
        Found = $true, Summarized = $false.
    #>
    param(
        [Parameter(Mandatory)]$Ring,
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$ObjectType
    )

    $recordedId = [string]$Ring.DeploymentID
    $s = Get-RingDeploymentSummary -DeploymentId $recordedId
    if ($s.Found -ne $false) { return $s }

    $collectionName = [string]$Ring.CollectionName
    if (-not [string]::IsNullOrWhiteSpace($collectionName)) {
        $feature = switch ($ObjectType) {
            'Application'  { 'Application' }
            'Package'      { 'Package' }
            'TaskSequence' { 'TaskSequence' }
            'SUG'          { 'SoftwareUpdate' }
        }
        try {
            $all = @(Get-CMDeployment -CollectionName $collectionName -FeatureType $feature -ErrorAction Stop)
        }
        catch {
            $s.Found = $null
            $s.Error = (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The deployments of the collection could not be read. See the log file.')
            return $s
        }
        $recordedAssignment = [string]$Ring.AssignmentID
        foreach ($d in $all) {
            if ($null -eq $d) { continue }
            $idMatch = ([string]$d.DeploymentID) -eq $recordedId
            $assignmentMatch = $recordedAssignment -and $recordedAssignment -ne '0' -and ([string]$d.AssignmentID) -eq $recordedAssignment
            if ($idMatch -or $assignmentMatch) {
                $corrected = if ($idMatch) { '' } else { [string]$d.DeploymentID }
                return ConvertTo-RingSummary -Deployment $d -CorrectedDeploymentID $corrected
            }
        }
    }

    if (-not (Test-RingDeploymentIdForm -DeploymentId $recordedId -ObjectType $ObjectType)) {
        $s.Found = $null
        $s.Error = ("Deployment ID '{0}' does not have the form of a {1} deployment ID, so a deletion cannot be confirmed." -f $recordedId, $ObjectType)
        return $s
    }
    $exists = Test-RingDeploymentExist -DeploymentId $recordedId -ObjectType $ObjectType
    if ($null -eq $exists.Exists) {
        $s.Found = $null
        $s.Error = $exists.Error
        return $s
    }
    if ($exists.Exists) {
        $s.Found = $true
        $s.Summarized = $false
        return $s
    }
    $s.Found = $false
    return $s
}

function Update-RingRunReconcile {
    <#
    .SYNOPSIS
        Reconciles Creating rings from live duplicate-check results, marks each
        Created ring Removed when its summary says the site has no deployment,
        and corrects IDs when needed. Failed reads never change a status.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates an in-memory run object only.')]
    param(
        [Parameter(Mandatory)]$Run,
        [Parameter(Mandatory)][hashtable]$Summaries,
        [hashtable]$CreatingCandidates = @{},
        [ValidateRange(0, 1440)][int]$RecoveryDelayMinutes = 5,
        [datetime]$At = (Get-Date)
    )

    $removed   = @()
    $corrected = @()
    $recovered = @()
    $reset     = @()
    $recoveryNotes = @{}

    foreach ($r in @($Run.Rings | Where-Object { [string]$_.Status -eq 'Creating' })) {
        $idx = [int]$r.Index
        if (-not $CreatingCandidates.ContainsKey($idx)) {
            $recoveryNotes[$idx] = 'Create outcome is unresolved. Refresh with a live site connection to reconcile it.'
            continue
        }
        $candidateCheck = $CreatingCandidates[$idx]
        if ($candidateCheck.CheckFailed) {
            $recoveryNotes[$idx] = ('Could not reconcile the create attempt: {0}' -f $candidateCheck.Error)
            continue
        }
        $found = @($candidateCheck.Deployments | Where-Object { $null -ne $_ })
        if ($found.Count -eq 1) {
            try {
                $reference = Get-RingDeploymentReference -Type ([string]$Run.Object.Type) -Deployment $found[0]
                [void](Set-RingRunRingStatus -Run $Run -RingIndex $idx -Status Created `
                    -DeploymentID $reference.DeploymentID -AssignmentID $reference.AssignmentID -At $At)
                $recovered += $idx
                $recoveryNotes[$idx] = ('Recovered the existing deployment {0} into the run.' -f $reference.DeploymentID)
            }
            catch {
                $recoveryNotes[$idx] = (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The existing deployment could not be recovered into the run. See the log file.')
            }
            continue
        }
        if ($found.Count -gt 1) {
            $recoveryNotes[$idx] = ('Found {0} matching deployments. Remove extras, then refresh to recover this ring.' -f $found.Count)
            continue
        }

        $creatingAt = ConvertFrom-RingDateText $r.CreatingAt
        if ($null -ne $creatingAt -and ($At - $creatingAt).TotalMinutes -ge $RecoveryDelayMinutes) {
            [void](Set-RingRunRingStatus -Run $Run -RingIndex $idx -Status Held -At $At)
            $reset += $idx
            $recoveryNotes[$idx] = 'No matching deployment was found; the ring returned to Held and can be retried.'
        }
        else {
            $recoveryNotes[$idx] = 'No matching deployment is visible yet. Refresh again after the recovery wait before retrying.'
        }
    }

    foreach ($r in @($Run.Rings)) {
        if ([string]$r.Status -ne 'Created') { continue }
        $idx = [int]$r.Index
        if (-not $Summaries.ContainsKey($idx)) { continue }
        $s = $Summaries[$idx]
        if ($null -eq $s) { continue }
        if ($s.Found -eq $false) {
            [void](Set-RingRunRingStatus -Run $Run -RingIndex $idx -Status Removed -At $At)
            $removed += $idx
        }
        elseif ($s.Found -eq $true -and $s.PSObject.Properties['CorrectedDeploymentID'] -and $s.CorrectedDeploymentID) {
            $r.DeploymentID = [string]$s.CorrectedDeploymentID
            $corrected += $idx
        }
    }
    return @{
        Changed        = (($removed.Count + $corrected.Count + $recovered.Count + $reset.Count) -gt 0)
        Removed        = $removed
        Corrected      = $corrected
        Recovered      = $recovered
        Reset          = $reset
        RecoveryNotes  = $recoveryNotes
        Finished       = (Test-RingRunFinished -Run $Run)
    }
}

function Test-RingThreshold {
    <#
    .SYNOPSIS
        Compares a ring's live success rate with its threshold. An empty
        threshold is always met. Returns @{ Met; Percent; Reason }.
    #>
    param(
        [AllowNull()]$Summary,
        [AllowNull()]$ThresholdPercent
    )

    if ($null -eq $ThresholdPercent -or ([string]$ThresholdPercent).Trim().Length -eq 0) {
        return @{ Met = $true; Percent = $null; Reason = '' }
    }
    $t = [double]$ThresholdPercent
    if ($null -eq $Summary -or $Summary.Found -ne $true) {
        return @{ Met = $false; Percent = $null; Reason = ('No live counts; the {0}% threshold cannot be checked.' -f $t) }
    }
    if ($Summary.PSObject.Properties['Summarized'] -and $Summary.Summarized -eq $false) {
        return @{ Met = $false; Percent = $null; Reason = ('The site has not summarized this ring yet; the {0}% threshold cannot be checked.' -f $t) }
    }
    if ([int]$Summary.Targeted -le 0) {
        return @{ Met = $false; Percent = 0; Reason = ('No clients targeted yet; the threshold is {0}%.' -f $t) }
    }
    $pct = [math]::Round(([double]$Summary.Success * 100.0) / [double]$Summary.Targeted, 1)
    if ($pct -ge $t) { return @{ Met = $true; Percent = $pct; Reason = '' } }
    return @{ Met = $false; Percent = $pct; Reason = ('Success {0}% is below the {1}% threshold.' -f $pct, $t) }
}

function Get-RingRunFile {
    <#
    .SYNOPSIS
        Lists run files: open runs sit in the folder, closed runs in its
        closed subfolder.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [switch]$Closed
    )
    $dir = if ($Closed) { Join-Path $Path 'closed' } else { $Path }
    if (-not (Test-Path -LiteralPath $dir)) { return @() }
    return @(Get-ChildItem -LiteralPath $dir -Filter '*.json' -File -ErrorAction SilentlyContinue | Sort-Object Name)
}

function Close-RingRun {
    <#
    .SYNOPSIS
        Stamps ClosedAt, saves, and moves the run file to the closed
        subfolder. Returns the new path.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Moves the tool''s own run-state file.')]
    param(
        [Parameter(Mandatory)]$Run,
        [Parameter(Mandatory)][string]$Path,
        [datetime]$At = (Get-Date)
    )

    $Run.ClosedAt = ConvertTo-RingDateText $At
    Save-RingRun -Run $Run -Path $Path
    $closedDir = Join-Path (Split-Path -Path $Path -Parent) 'closed'
    if (-not (Test-Path -LiteralPath $closedDir)) { New-Item -ItemType Directory -Path $closedDir -Force | Out-Null }
    $dest = Get-RingFreePath -Path (Join-Path $closedDir (Split-Path -Path $Path -Leaf))
    # Move without -Force: an existing closed file is never replaced.
    Move-Item -LiteralPath $Path -Destination $dest
    Write-Log "Ring run closed: $dest"
    return $dest
}

# ---------------------------------------------------------------------------
# Ring deployment (one call to the per-type deployment function)
# ---------------------------------------------------------------------------

function Invoke-RingDeployment {
    <#
    .SYNOPSIS
        Creates one ring's deployment through the existing per-type function
        with the ring's computed dates and options. Returns that function's
        result hashtable.
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type,
        [Parameter(Mandatory)]$TargetObject,
        [Parameter(Mandatory)]$Collection,
        [Parameter(Mandatory)]$Ring,
        [string]$ProgramName,
        [ValidateSet('LocalTime', 'Utc')][string]$TimeBasedOn = 'LocalTime'
    )

    $available = ConvertFrom-RingDateText $Ring.AvailableDateTime
    $deadline  = ConvertFrom-RingDateText $Ring.DeadlineDateTime
    $purpose   = [string]$Ring.Purpose

    switch ($Type) {
        'Application' {
            $p = @{
                Application                = $TargetObject
                Collection                 = $Collection
                DeployPurpose              = $purpose
                AvailableDateTime          = $available
                TimeBasedOn                = $TimeBasedOn
                UserNotification           = [string]$Ring.UserNotification
                OverrideServiceWindow      = [bool]$Ring.OverrideServiceWindow
                RebootOutsideServiceWindow = [bool]$Ring.RebootOutsideServiceWindow
                UseMeteredNetwork          = [bool]$Ring.AllowMeteredConnection
            }
            if ($deadline) { $p['DeadlineDateTime'] = $deadline }
            return Invoke-ApplicationDeployment @p
        }
        'Package' {
            $p = @{
                Package                    = $TargetObject
                ProgramName                = $ProgramName
                Collection                 = $Collection
                DeployPurpose              = $purpose
                AvailableDateTime          = $available
                TimeBasedOn                = $TimeBasedOn
                OverrideServiceWindow      = [bool]$Ring.OverrideServiceWindow
                RebootOutsideServiceWindow = [bool]$Ring.RebootOutsideServiceWindow
                UseMeteredNetwork          = [bool]$Ring.AllowMeteredConnection
                FastNetworkOption          = [string]$Ring.FastNetworkOption
                SlowNetworkOption          = [string]$Ring.SlowNetworkOption
                RerunBehavior              = [string]$Ring.RerunBehavior
            }
            if ($deadline) { $p['DeadlineDateTime'] = $deadline }
            return Invoke-PackageDeployment @p
        }
        'TaskSequence' {
            $p = @{
                TaskSequence               = $TargetObject
                Collection                 = $Collection
                DeployPurpose              = $purpose
                AvailableDateTime          = $available
                Availability               = [string]$Ring.TaskSequenceAvailability
                TimeBasedOn                = $TimeBasedOn
                ShowTaskSequenceProgress   = [bool]$Ring.ShowTaskSequenceProgress
                OverrideServiceWindow      = [bool]$Ring.OverrideServiceWindow
                RebootOutsideServiceWindow = [bool]$Ring.RebootOutsideServiceWindow
                UseMeteredNetwork          = [bool]$Ring.AllowMeteredConnection
            }
            if ($deadline) { $p['DeadlineDateTime'] = $deadline }
            return Invoke-TaskSequenceDeployment @p
        }
        'SUG' {
            $p = @{
                SUG                         = $TargetObject
                Collection                  = $Collection
                DeployPurpose               = $purpose
                AvailableDateTime           = $available
                TimeBasedOn                 = $TimeBasedOn
                UserNotification            = [string]$Ring.UserNotification
                SoftwareInstallation        = [bool]$Ring.OverrideServiceWindow
                AllowRestart                = [bool]$Ring.RebootOutsideServiceWindow
                UseMeteredNetwork           = [bool]$Ring.AllowMeteredConnection
                AllowBoundaryFallback       = [bool]$Ring.AllowBoundaryFallback
                DownloadFromMicrosoftUpdate = [bool]$Ring.AllowMicrosoftUpdate
                RequirePostRebootFullScan   = [bool]$Ring.RequirePostRebootFullScan
            }
            if ($deadline) { $p['DeadlineDateTime'] = $deadline }
            return Invoke-SUGDeployment @p
        }
    }
}

function New-RingAuditRecord {
    <#
    .SYNOPSIS
        Builds the Write-DeploymentLog record for one ring: the fields the
        single-deployment flow writes, plus PlanName, RingIndex, RingName,
        and RunId.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Builds an in-memory audit record.')]
    param(
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type,
        [Parameter(Mandatory)]$TargetObject,
        [Parameter(Mandatory)]$Collection,
        [Parameter(Mandatory)]$Ring,
        [Parameter(Mandatory)][hashtable]$Result,
        [Parameter(Mandatory)][string]$PlanName,
        [Parameter(Mandatory)][string]$RunId,
        [string]$ProgramName
    )

    switch ($Type) {
        'Application'  { $name = $TargetObject.LocalizedDisplayName; $version = $TargetObject.SoftwareVersion }
        'Package'      { $name = $TargetObject.Name;                 $version = $ProgramName }
        'TaskSequence' { $name = $TargetObject.Name;                 $version = [string]$Ring.TaskSequenceAvailability }
        'SUG'          { $name = $TargetObject.LocalizedDisplayName; $version = "($($TargetObject.NumberOfUpdates) updates)" }
    }
    $deadline = ConvertFrom-RingDateText $Ring.DeadlineDateTime
    return @{
        DeploymentType     = $Type
        ApplicationName    = $name
        ApplicationVersion = $version
        CollectionName     = $Collection.Name
        CollectionID       = $Collection.CollectionID
        MemberCount        = $Collection.MemberCount
        DeployPurpose      = [string]$Ring.Purpose
        DeadlineDateTime   = if ($deadline) { $deadline.ToString('yyyy-MM-ddTHH:mm:ss') } else { $null }
        DeploymentID       = $Result.DeploymentID
        Result             = if ($Result.Success) { 'Success' } else { ('Failed: {0}' -f $(if ($Result.ErrorDetail) { $Result.ErrorDetail } else { $Result.Error })) }
        PlanName           = $PlanName
        RingIndex          = [int]$Ring.Index
        RingName           = [string]$Ring.Name
        RunId              = $RunId
    }
}

function Test-RingPreflight {
    <#
    .SYNOPSIS
        Runs the five pre-execution checks for each ring: object exists,
        content distributed, collection valid (by CollectionID), collection
        safe, no duplicate deployment. Object and content checks run once and
        count for every ring. Returns @{ Ok; Object; ObjectMessage; Rings }
        where each ring entry is @{ Index; Collection; CollectionSafe; Passed;
        Ok; Message; DuplicateCheckError; ExistingDeployments }.

        -SkipContentCheck counts the content check as passed without a read.
        Rechecks at create time use it: distribution to a ring's new distribution point group
        leaves the content in progress, and a content check there would block
        that ring and every later ring of the run.
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type,
        [Parameter(Mandatory)][string]$ObjectName,
        [Parameter(Mandatory)][AllowEmptyCollection()][array]$Rings,
        [string]$ProgramName,
        [string]$ExpectedObjectId,
        [switch]$SkipContentCheck
    )

    $object = switch ($Type) {
        'Application'  { Test-ApplicationExists -ApplicationName $ObjectName }
        'Package'      { Test-PackageExists -PackageName $ObjectName }
        'TaskSequence' { Test-TaskSequenceExists -TaskSequenceName $ObjectName }
        'SUG'          { Test-SUGExists -SUGName $ObjectName }
    }

    $objectOk = $null -ne $object
    $objectMessage = ''
    if (-not $objectOk) {
        $fault = Get-DeploymentLookupFault
        $objectMessage = if ($fault) { ("{0} '{1}' could not be read: {2}" -f $Type, $ObjectName, $fault) } else { ("{0} '{1}' was not found." -f $Type, $ObjectName) }
    }

    if ($objectOk -and $ExpectedObjectId) {
        $identity = Get-RingObjectIdentity -Type $Type -TargetObject $object -ProgramName $ProgramName
        if ($identity.ID -ne $ExpectedObjectId) {
            $objectOk = $false
            $objectMessage = ("{0} '{1}' now has ID {2}; the run was created for {3}." -f $Type, $ObjectName, $identity.ID, $ExpectedObjectId)
        }
    }
    if ($objectOk -and $Type -eq 'Package') {
        $programs = @(Get-CMPackagePrograms -Package $object | ForEach-Object { [string]$_.ProgramName })
        if ([string]::IsNullOrWhiteSpace($ProgramName) -or $ProgramName -notin $programs) {
            $objectOk = $false
            $objectMessage = ("Package '{0}' has no program '{1}'." -f $ObjectName, $ProgramName)
        }
    }

    $contentOk = $true
    $contentMessage = ''
    if ($objectOk -and -not $SkipContentCheck -and $Type -in @('Application', 'Package')) {
        $dist = Test-ContentDistributed -Application $object
        if (-not $dist.IsFullyDistributed) {
            $contentOk = $false
            $contentMessage = ('Content is not fully distributed: {0}/{1} distribution point(s) succeeded.' -f $dist.NumberSuccess, $dist.Targeted)
        }
    }

    $ringResults = foreach ($r in @($Rings)) {
        $passed = 0
        $message = ''
        $collection = $null
        $collectionSafe = $false
        $duplicateCheckError = ''
        $existingDeployments = @()
        if ($objectOk) { $passed++ } else { $message = $objectMessage }
        if ($contentOk) { $passed++ } elseif (-not $message) { $message = $contentMessage }

        $cid = ([string]$r.CollectionID).Trim().ToUpperInvariant()
        if ($cid) { $collection = Test-CollectionValid -CollectionId $cid }
        if ($null -ne $collection) {
            $passed++
            $safe = Test-CollectionSafe -Collection $collection
            if ($safe.IsSafe) {
                $collectionSafe = $true
                $passed++
                $dup = if ($objectOk) {
                    switch ($Type) {
                        'Application'  { Test-DuplicateDeployment -ApplicationName $object.LocalizedDisplayName -CollectionName $collection.Name }
                        'Package'      { Test-DuplicatePackageDeployment -PackageID $object.PackageID -ProgramName $ProgramName -CollectionName $collection.Name }
                        'TaskSequence' { Test-DuplicateTaskSequenceDeployment -TaskSequencePackageId $object.PackageID -CollectionName $collection.Name }
                        'SUG'          { Test-DuplicateSUGDeployment -SUGName $object.LocalizedDisplayName -CollectionName $collection.Name }
                    }
                } else { $null }
                $dupFailure = Get-DuplicateCheckFailure -Result $dup
                if ($objectOk -and $null -ne $dupFailure) {
                    $duplicateCheckError = [string]$dupFailure.Error
                    if (-not $message) { $message = ("Could not check for an existing deployment: {0}" -f $duplicateCheckError) }
                }
                elseif ($objectOk -and $null -eq $dup) { $passed++ }
                elseif ($objectOk) {
                    $existingDeployments = @($dup)
                    if (-not $message) { $message = ("A deployment of this object to '{0}' already exists." -f $collection.Name) }
                }
            }
            elseif (-not $message) { $message = $safe.Reason }
        }
        elseif (-not $message) {
            $message = if ($cid) { ("Collection {0} was not found or is not a device collection." -f $cid) } else { 'No target collection.' }
        }

        @{
            Index      = [int]$r.Index
            Collection = $collection
            CollectionSafe = $collectionSafe
            Passed     = $passed
            Ok         = ($passed -eq 5)
            Message    = if ($passed -eq 5) { '5/5 checks passed' } else { ('{0}/5: {1}' -f $passed, $message) }
            DuplicateCheckError = $duplicateCheckError
            ExistingDeployments = $existingDeployments
        }
    }

    $ringResults = @($ringResults)
    return @{
        Ok            = ($objectOk -and $contentOk -and $ringResults.Count -gt 0 -and @($ringResults | Where-Object { -not $_.Ok }).Count -eq 0)
        Object        = $object
        ObjectMessage = if ($objectMessage) { $objectMessage } else { $contentMessage }
        Rings         = $ringResults
    }
}

# ---------------------------------------------------------------------------
# Update rollout
#
# One row names an application, the new version (XXX) and the name of the installed software. The rollout makes
# device collections named by a template, for example 'App - Server - Installed - Version LT XXX', whose query
# lists the devices that have the software installed with a version below XXX, and one Required deployment of the
# new application to each collection. Step 1 deploys to a test target. Step 2 creates the production collections
# and their deployments. The run plan (every object, with its query) is written to a run file at Step 1, so
# that Step 2 can run days later. Nothing outside the objects of the run plan is created, changed or removed.
# ---------------------------------------------------------------------------

$script:RolloutRoles          = @('Server', 'Workstation', 'Both')
$script:RolloutDefaultName    = '{App} - {Role} - Installed - Version LT {Version}'
$script:RolloutRuleName       = 'Installed version below'
$script:RolloutPlanName       = 'Update rollout'
$script:RolloutArpClasses     = @('SMS_G_System_ADD_REMOVE_PROGRAMS', 'SMS_G_System_ADD_REMOVE_PROGRAMS_64')
$script:RolloutNotification   = @('DisplayAll', 'DisplaySoftwareCenterOnly', 'HideAll')
$script:RolloutNameMaxLength  = 255

# ---- Versions and the query ------------------------------------------------

function ConvertTo-RolloutVersionPart {
    <#
    .SYNOPSIS
        Splits a dotted version into its numeric components, or returns $null when the text is not a plain dotted version.
    .DESCRIPTION
        Accepts one to six components of digits, with an optional leading v. Leading zeros of a component are dropped.
    #>
    param([AllowEmptyString()][AllowNull()][string]$Version)
    $text = ([string]$Version).Trim()
    if ($text -match '^[vV](?=\d)') { $text = $text.Substring(1) }
    if ($text -notmatch '^\d{1,9}(\.\d{1,9}){0,5}$') { return $null }
    # The comma keeps a one-component version an array; a bare return would unroll it to a string.
    return ,@($text.Split('.') | ForEach-Object { [string][decimal]$_ })
}

function Compare-RolloutVersion {
    <#
    .SYNOPSIS
        Compares two dotted versions by number, component by component. A missing component counts as 0.
        Returns -1, 0 or 1.
    #>
    param([Parameter(Mandatory)][string]$Left, [Parameter(Mandatory)][string]$Right)
    $l = ConvertTo-RolloutVersionPart -Version $Left
    $r = ConvertTo-RolloutVersionPart -Version $Right
    if ($null -eq $l) { throw ("Version '{0}' is not a dotted number such as 24.8 or 1.2.3.4." -f $Left) }
    if ($null -eq $r) { throw ("Version '{0}' is not a dotted number such as 24.8 or 1.2.3.4." -f $Right) }
    $n = [Math]::Max($l.Count, $r.Count)
    for ($i = 0; $i -lt $n; $i++) {
        $a = if ($i -lt $l.Count) { [decimal]$l[$i] } else { [decimal]0 }
        $b = if ($i -lt $r.Count) { [decimal]$r[$i] } else { [decimal]0 }
        if ($a -lt $b) { return -1 }
        if ($a -gt $b) { return 1 }
    }
    return 0
}

function Get-RolloutDigitClass {
    param([int]$Low, [int]$High)
    if ($Low -eq $High) { return [string]$Low }
    return ('[{0}-{1}]' -f $Low, $High)
}

function Get-RolloutBelowPattern {
    <#
    .SYNOPSIS
        Returns the LIKE patterns (without a terminator) of every whole number below one component. A whole number is
        written without leading zeros. The patterns use the character ranges that the LIKE operator of WQL supports.
    #>
    param([Parameter(Mandatory)][string]$Component)
    $digits = $Component.Length
    $out = New-Object System.Collections.Generic.List[string]
    for ($len = 1; $len -lt $digits; $len++) {
        if ($len -eq 1) { $out.Add('[0-9]') } else { $out.Add('[1-9]' + ('[0-9]' * ($len - 1))) }
    }
    for ($p = 1; $p -le $digits; $p++) {
        $digit = [int][string]$Component[$p - 1]
        $low = if ($p -eq 1 -and $digits -gt 1) { 1 } else { 0 }
        $high = $digit - 1
        if ($high -lt $low) { continue }
        $out.Add($Component.Substring(0, $p - 1) + (Get-RolloutDigitClass -Low $low -High $high) + ('[0-9]' * ($digits - $p)))
    }
    return $out.ToArray()
}

function Get-RolloutPrefixForm {
    <#
    .SYNOPSIS
        Returns every way that the first components of a version can be written when a component may carry one
        leading zero (7-Zip writes 26.03.00.0 for 26.3). Each form ends with a dot unless -NoTrailingDot is set.
    #>
    param([Parameter(Mandatory)][string[]]$Part, [switch]$NoTrailingDot)
    $forms = New-Object System.Collections.Generic.List[string]
    $forms.Add('')
    foreach ($component in $Part) {
        $next = New-Object System.Collections.Generic.List[string]
        foreach ($f in $forms) {
            $lead = $(if ($f.Length -eq 0) { '' } else { $f + '.' })
            $next.Add($lead + $component)
            $next.Add($lead + '0' + $component)
        }
        $forms = $next
    }
    if ($NoTrailingDot) { return $forms.ToArray() }
    return @($forms | ForEach-Object { $_ + '.' })
}

function Get-RolloutVersionLikeClause {
    <#
    .SYNOPSIS
        Returns the LIKE patterns that match every version text below the given version.
    .DESCRIPTION
        WQL compares strings, not versions: '9.0' < '10.0' is false for a string compare. This function builds the
        numeric compare with LIKE patterns. A version text is below V when its first different component is smaller
        than the component of V, or when it ends early and the rest of V is not all zero. A component below N is a
        number with fewer digits, or a number with the same digits whose first different digit is smaller.
        A component may carry leading zeros: one in the components that must equal a component of V, up to two in the
        component that is smaller (26.03.00.0 is read as 26.3.0.0).
        Limits: the components up to the first difference must be digits (a text such as 2024a or v1.2 never matches),
        the text after that component is not read (1.2.3-beta is below 30.0 because 1 is below 30), and a component
        with more leading zeros than above is not matched. Compare-RolloutVersion defines the order that these
        patterns reproduce; the tests check the two against each other.
    #>
    param([Parameter(Mandatory)][string]$Version)
    $parts = ConvertTo-RolloutVersionPart -Version $Version
    if ($null -eq $parts) { throw ("Version '{0}' is not a dotted number such as 24.8 or 1.2.3.4." -f $Version) }
    $n = $parts.Count
    $clauses = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $n; $i++) {
        $prefixes = @('')
        if ($i -gt 0) { $prefixes = @(Get-RolloutPrefixForm -Part @($parts[0..($i - 1)])) }
        foreach ($prefix in $prefixes) {
            foreach ($p in (Get-RolloutBelowPattern -Component $parts[$i])) {
                foreach ($zeros in '', '0', '00') {
                    $clauses.Add($prefix + $zeros + $p)
                    $clauses.Add($prefix + $zeros + $p + '.%')
                }
            }
        }
    }
    for ($m = 1; $m -lt $n; $m++) {
        $rest = @($parts[$m..($n - 1)])
        if (@($rest | Where-Object { $_ -ne '0' }).Count -gt 0) { foreach ($f in (Get-RolloutPrefixForm -Part @($parts[0..($m - 1)]) -NoTrailingDot)) { $clauses.Add($f) } }
    }
    $unique = @($clauses | Select-Object -Unique)
    if ($unique.Count -gt 3000) { throw ("Version '{0}' has too many parts for one query." -f $Version) }
    return $unique
}

function ConvertTo-RolloutLikeText {
    <#
    .SYNOPSIS
        Escapes a text for the inside of a WQL string that a LIKE operator reads: the quote, and the characters
        that LIKE treats as wildcards.
    #>
    param([AllowEmptyString()][string]$Text)
    $t = [string]$Text
    $t = $t.Replace('[', '[[]').Replace('%', '[%]').Replace('_', '[_]')
    return $t.Replace("'", "''")
}

function New-RolloutQuery {
    <#
    .SYNOPSIS
        Builds the WQL query of a rollout collection: the devices with software installed (ADD_REMOVE_PROGRAMS and
        the 64-bit class) whose display name contains the software name and whose version is below the new version.
    .DESCRIPTION
        -LimitingCollectionId adds the limiting collection to the query. Only the member count preview uses it; a
        collection takes its limit from its own limiting collection.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Builds a query text in memory.')]
    param(
        [Parameter(Mandatory)][string]$SoftwareName,
        [Parameter(Mandatory)][string]$Version,
        [string]$LimitingCollectionId
    )
    $name = ([string]$SoftwareName).Trim()
    if ($name.Length -eq 0) { throw 'The name of the installed software is empty.' }
    $clauses = @(Get-RolloutVersionLikeClause -Version $Version)
    $like = ConvertTo-RolloutLikeText -Text $name
    $subs = foreach ($class in $script:RolloutArpClasses) {
        $ver = ($clauses | ForEach-Object { "{0}.Version like '{1}'" -f $class, $_ }) -join ' or '
        "SMS_R_System.ResourceId in (select {0}.ResourceID from {0} where {0}.DisplayName like '%{1}%' and ({2}))" -f $class, $like, $ver
    }
    $where = '(' + ($subs -join ' or ') + ')'
    if ($LimitingCollectionId) {
        if ($LimitingCollectionId -notmatch '^[A-Za-z0-9]{8}$') { throw 'The limiting collection ID is not valid.' }
        $where += (" and SMS_R_System.ResourceId in (select ResourceID from SMS_CM_RES_COLL_{0})" -f $LimitingCollectionId.ToUpperInvariant())
    }
    return ('select SMS_R_System.ResourceID,SMS_R_System.ResourceType,SMS_R_System.Name,SMS_R_System.SMSUniqueIdentifier,SMS_R_System.ResourceDomainORWorkgroup,SMS_R_System.Client from SMS_R_System where ' + $where)
}

# ---- Names and settings ----------------------------------------------------

function Expand-RolloutName {
    <#
    .SYNOPSIS
        Fills the collection name template: {App}, {Role} and {Version}.
    #>
    param(
        [Parameter(Mandatory)][string]$Template,
        [Parameter(Mandatory)][string]$Application,
        [Parameter(Mandatory)][string]$Role,
        [Parameter(Mandatory)][string]$Version
    )
    $name = $Template
    $name = [regex]::Replace($name, '\{App\}', { param($m) $Application }, 'IgnoreCase')
    $name = [regex]::Replace($name, '\{Role\}', { param($m) $Role }, 'IgnoreCase')
    $name = [regex]::Replace($name, '\{Version\}', { param($m) $Version }, 'IgnoreCase')
    return $name.Trim()
}

function Test-RolloutName {
    <#
    .SYNOPSIS
        Returns the reason that a collection name is not usable, or an empty string when it is.
    #>
    param([AllowEmptyString()][string]$Name)
    $n = [string]$Name
    if ($n.Trim().Length -eq 0) { return 'The collection name is empty.' }
    if ($n -match '\{[A-Za-z]*\}') { return ("The collection name '{0}' still has a placeholder. Use {{App}}, {{Role}} and {{Version}}." -f $n) }
    if ($n.Length -gt $script:RolloutNameMaxLength) { return ("The collection name is longer than {0} characters." -f $script:RolloutNameMaxLength) }
    if ($n -match '[\x00-\x1F]') { return 'The collection name has a control character.' }
    return ''
}

function Get-RolloutSettingDefault {
    <#
    .SYNOPSIS
        Returns the default of every rollout setting. The window keeps the values in the preferences file.
    #>
    return @{
        RolloutNameTemplate          = $script:RolloutDefaultName
        RolloutLimitingServer        = 'All Systems'
        RolloutLimitingWorkstation   = 'All Systems'
        RolloutLimitingTest          = 'All Systems'
        RolloutTestCollection        = ''
        RolloutDefaultRole           = 'Both'
        RolloutFolder                = ''
        RolloutRefreshDays           = 1
        RolloutAvailableDelayHours   = 0
        RolloutTestDeadlineHours     = 24
        RolloutProdDeadlineHours     = 72
        RolloutNotification          = 'DisplayAll'
        RolloutRunPath               = ''
    }
}

function ConvertTo-RolloutSettings {
    <#
    .SYNOPSIS
        Reads the rollout settings from a preferences table. A missing or invalid value takes its default.
    #>
    param($Prefs = @{})
    $s = Get-RolloutSettingDefault
    if ($Prefs -isnot [System.Collections.IDictionary]) {
        $table = @{}
        if ($null -ne $Prefs) { foreach ($pp in $Prefs.PSObject.Properties) { $table[$pp.Name] = $pp.Value } }
        $Prefs = $table
    }
    foreach ($k in @($s.Keys)) {
        if (-not $Prefs.Contains($k)) { continue }
        $v = $Prefs[$k]
        if ($null -eq $v) { continue }
        if ($s[$k] -is [int]) {
            $i = 0
            if ([int]::TryParse(([string]$v), [ref]$i) -and $i -ge 0 -and $i -le 8760) { $s[$k] = $i }
        }
        else {
            $s[$k] = ([string]$v).Trim()
        }
    }
    if ([string]::IsNullOrWhiteSpace($s.RolloutNameTemplate)) { $s.RolloutNameTemplate = $script:RolloutDefaultName }
    if ($s.RolloutDefaultRole -notin $script:RolloutRoles) { $s.RolloutDefaultRole = 'Both' }
    if ($s.RolloutNotification -notin $script:RolloutNotification) { $s.RolloutNotification = 'DisplayAll' }
    return $s
}

# ---- Rows: input, import ---------------------------------------------------

function ConvertTo-RolloutRole {
    param([AllowEmptyString()][AllowNull()][string]$Text, [string]$Default = 'Both')
    $t = ([string]$Text).Trim()
    if ($t.Length -eq 0) { return $Default }
    switch -Regex ($t) {
        '^(?i)servers?$'                          { return 'Server' }
        '^(?i)(workstations?|clients?|desktops?)$' { return 'Workstation' }
        '^(?i)(both|all|server/workstation|workstation/server)$' { return 'Both' }
    }
    return $null
}

function New-RolloutRow {
    <#
    .SYNOPSIS
        Makes one input row of the rollout grid.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Builds an object in memory.')]
    param(
        [Parameter(Mandatory)][string]$Application,
        [string]$NewVersion = '',
        [string]$SoftwareName = '',
        [string]$Role = 'Both',
        [string]$TestCollection = '',
        [string]$CurrentVersion = ''
    )
    return [PSCustomObject]@{
        Application    = $Application.Trim()
        NewVersion     = $NewVersion.Trim()
        SoftwareName   = $SoftwareName.Trim()
        Role           = $Role
        TestCollection = $TestCollection.Trim()
        CurrentVersion = $CurrentVersion.Trim()
    }
}

function ConvertFrom-RolloutList {
    <#
    .SYNOPSIS
        Reads a pasted list or a CSV text into rollout rows.
    .DESCRIPTION
        With a header line (Application, NewVersion, optional InstalledSoftwareName, Role, TestCollection), the text is a CSV
        with a comma, a semicolon or a tab. Without a header, every line is 'Application, Version' with one of those
        separators, or 'Application Version' with a space. Returns Rows and Errors (one text per refused line).
    #>
    param([AllowEmptyString()][string]$Text, [string]$DefaultRole = 'Both')
    $rows = New-Object System.Collections.Generic.List[object]
    $errors = New-Object System.Collections.Generic.List[string]
    $lines = @(([string]$Text) -split "`r?`n" | Where-Object { $_.Trim().Length -gt 0 })
    if ($lines.Count -eq 0) { return @{ Rows = @(); Errors = @('The list is empty.') } }
    $delim = ','
    foreach ($d in "`t", ';', ',') { if ($lines[0].Contains($d)) { $delim = $d; break } }
    $first = @($lines[0].Split($delim) | ForEach-Object { $_.Trim().Trim('"') })
    $hasHeader = ($first -contains 'Application') -or ($first -contains 'App') -or ($first -contains 'Name')
    if ($hasHeader) {
        $names = @{}
        for ($i = 0; $i -lt $first.Count; $i++) { $names[$first[$i].ToLowerInvariant()] = $i }
        $col = {
            param($keys)
            foreach ($k in $keys) { if ($names.ContainsKey($k)) { return $names[$k] } }
            return -1
        }
        $iApp = & $col @('application', 'app', 'name')
        $iVer = & $col @('newversion', 'version', 'new version')
        $iSw  = & $col @('installedsoftwarename', 'installed software name', 'softwarename', 'displayname', 'installedsoftware')
        $iRole = & $col @('role')
        $iTest = & $col @('testcollection', 'test collection')
        if ($iVer -lt 0) { return @{ Rows = @(); Errors = @('The header has no NewVersion column.') } }
        $number = 1
        foreach ($line in @($lines | Select-Object -Skip 1)) {
            $number++
            $f = @($line.Split($delim) | ForEach-Object { $_.Trim().Trim('"') })
            $get = { param($i) if ($i -ge 0 -and $i -lt $f.Count) { return $f[$i] }; return '' }
            $app = & $get $iApp
            $ver = & $get $iVer
            $roleText = & $get $iRole
            $role = ConvertTo-RolloutRole -Text $roleText -Default $DefaultRole
            if (-not $app) { $errors.Add(('Line {0}: the application name is empty.' -f $number)); continue }
            if ($null -eq (ConvertTo-RolloutVersionPart -Version $ver)) { $errors.Add(('Line {0}: version ''{1}'' is not a dotted number.' -f $number, $ver)); continue }
            if (-not $role) { $errors.Add(('Line {0}: role ''{1}'' is not Server, Workstation or Both.' -f $number, $roleText)); continue }
            $rows.Add((New-RolloutRow -Application $app -NewVersion $ver -SoftwareName (& $get $iSw) -Role $role -TestCollection (& $get $iTest)))
        }
        return @{ Rows = $rows.ToArray(); Errors = $errors.ToArray() }
    }
    $number = 0
    foreach ($line in $lines) {
        $number++
        $app = ''; $ver = ''
        $lineDelim = $delim
        foreach ($d in "`t", ';', ',') { if ($line.Contains($d)) { $lineDelim = $d; break } }
        $parts = @($line.Split($lineDelim) | ForEach-Object { $_.Trim().Trim('"') })
        if ($parts.Count -ge 2) { $app = $parts[0]; $ver = $parts[1] }
        elseif ($line.Trim() -match '^(.*\S)\s+[vV]?(\d+(\.\d+)*)$') { $app = $Matches[1]; $ver = $Matches[2] }
        if (-not $app -or $null -eq (ConvertTo-RolloutVersionPart -Version $ver)) {
            $errors.Add(('Line {0}: expected an application name and a dotted version.' -f $number)); continue
        }
        $rows.Add((New-RolloutRow -Application $app -NewVersion $ver -Role $DefaultRole))
    }
    return @{ Rows = $rows.ToArray(); Errors = $errors.ToArray() }
}

# ---- The plan --------------------------------------------------------------

function New-RolloutPlan {
    <#
    .SYNOPSIS
        Expands the input rows into the items of the run plan: for every row one test item, and one production item per role.
    .DESCRIPTION
        A test item is an existing collection (the row's TestCollection, or the TestCollection setting), or, when
        both are empty, a collection named by the template with the role Test and the test limiting collection.
        A production item is a collection named by the template with the role Server or Workstation, limited by
        the limiting collection of that role. Returns Items and Errors. A plan with an error is not run.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Builds a plan in memory.')]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][array]$Rows,
        [Parameter(Mandatory)][System.Collections.IDictionary]$Settings
    )
    $items = New-Object System.Collections.Generic.List[object]
    $errors = New-Object System.Collections.Generic.List[string]
    $template = [string]$Settings.RolloutNameTemplate
    $index = 0
    foreach ($r in @($Rows)) {
        $label = ('{0} {1}' -f $r.Application, $r.NewVersion).Trim()
        if ([string]::IsNullOrWhiteSpace([string]$r.Application)) { $errors.Add('A row has no application name.'); continue }
        $parts = ConvertTo-RolloutVersionPart -Version ([string]$r.NewVersion)
        if ($null -eq $parts) { $errors.Add(("{0}: version '{1}' is not a dotted number such as 24.8 or 1.2.3.4." -f $r.Application, $r.NewVersion)); continue }
        $version = $parts -join '.'
        $shown = ([string]$r.NewVersion).Trim() -replace '^[vV]', ''
        $role = ConvertTo-RolloutRole -Text ([string]$r.Role) -Default ([string]$Settings.RolloutDefaultRole)
        if (-not $role) { $errors.Add(("{0}: role '{1}' is not Server, Workstation or Both." -f $label, $r.Role)); continue }
        $software = ([string]$r.SoftwareName).Trim()
        if (-not $software) { $errors.Add(("{0}: the name of the installed software is empty." -f $label)); continue }

        $make = {
            param($Stage, $RoleName, $LimitName, $Existing, $ExistingName)
            $name = if ($Existing) { $ExistingName } else { Expand-RolloutName -Template $template -Application ([string]$r.Application) -Role $RoleName -Version $shown }
            $query = ''
            if (-not $Existing) { $query = New-RolloutQuery -SoftwareName $software -Version $shown }
            [PSCustomObject]@{
                Index          = 0
                Key            = ('{0}|{1}|{2}' -f $r.Application, $version, $RoleName)
                Stage          = $Stage
                Application    = [string]$r.Application
                Version        = $shown
                SoftwareName   = $software
                Role           = $RoleName
                CollectionName = $name
                CollectionId   = ''
                UseExisting    = [bool]$Existing
                LimitingName   = $LimitName
                Query          = $query
                Exists         = $false
                MemberCount    = $null
                Status         = 'Planned'
                Message        = ''
                DeploymentId   = ''
            }
        }
        $testExisting = if (-not [string]::IsNullOrWhiteSpace([string]$r.TestCollection)) { ([string]$r.TestCollection).Trim() } else { ([string]$Settings.RolloutTestCollection).Trim() }
        if ($testExisting) { $items.Add((& $make 'Test' 'Test' '' $true $testExisting)) }
        else               { $items.Add((& $make 'Test' 'Test' ([string]$Settings.RolloutLimitingTest) $false '')) }
        if ($role -in 'Server', 'Both')      { $items.Add((& $make 'Prod' 'Server' ([string]$Settings.RolloutLimitingServer) $false '')) }
        if ($role -in 'Workstation', 'Both') { $items.Add((& $make 'Prod' 'Workstation' ([string]$Settings.RolloutLimitingWorkstation) $false '')) }
    }
    $seen = @{}
    foreach ($it in $items) {
        $index++
        $it.Index = $index
        $why = Test-RolloutName -Name $it.CollectionName
        if ($why) { $errors.Add(('{0} ({1}): {2}' -f $it.Application, $it.Role, $why)) }
        # One existing test collection serves every application; two items of one application must not share a collection.
        $k = ('{0}|{1}' -f $it.Stage, $it.CollectionName.ToLowerInvariant())
        if ($it.UseExisting) { $k += ('|' + $it.Application.ToLowerInvariant() + '|' + $it.Version) }
        if ($seen.ContainsKey($k)) { $errors.Add(("Two items have the collection name '{0}'. Change the name template or the rows." -f $it.CollectionName)) }
        $seen[$k] = $true
        if (-not $it.UseExisting -and [string]::IsNullOrWhiteSpace($it.LimitingName)) { $errors.Add(('{0} ({1}): the limiting collection is empty.' -f $it.Application, $it.Role)) }
    }
    return @{ Items = $items.ToArray(); Errors = $errors.ToArray() }
}

function Get-RolloutSchedule {
    <#
    .SYNOPSIS
        Returns the available time and the deadline of one stage, counted from the given time.
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('Test', 'Prod')][string]$Stage,
        [Parameter(Mandatory)][System.Collections.IDictionary]$Settings,
        [datetime]$Now = (Get-Date)
    )
    $available = $Now.AddHours([int]$Settings.RolloutAvailableDelayHours)
    $hours = if ($Stage -eq 'Test') { [int]$Settings.RolloutTestDeadlineHours } else { [int]$Settings.RolloutProdDeadlineHours }
    return @{ Available = $available; Deadline = $available.AddHours($hours); DeadlineHours = $hours }
}

function Test-RolloutSchedule {
    <#
    .SYNOPSIS
        Applies the schedule rules of a Required deployment to one stage: the deadline must be later than the available time.
        Returns the reason that blocks the run, or an empty string.
    #>
    param([Parameter(Mandatory)]$Schedule)
    if ([int]$Schedule.DeadlineHours -lt 1) {
        return 'The deadline must be at least 1 hour after the available time. A Required deployment with a deadline on or before its available time would run at once on every device.'
    }
    if ($Schedule.Deadline -le $Schedule.Available) { return 'The deadline must be after the available time.' }
    return ''
}

# ---- Reads from the site ---------------------------------------------------

function Get-RolloutApplicationList {
    <#
    .SYNOPSIS
        Returns the applications of the site with the version and the revision of the newest revision.
        One provider read; the window filters the rows.
    #>
    $rows = @(Get-CMApplication -Fast -ErrorAction Stop |
        Select-Object LocalizedDisplayName, SoftwareVersion, CIVersion, CI_ID, DateLastModified, IsExpired |
        Where-Object { -not $_.IsExpired } | Sort-Object LocalizedDisplayName)
    Write-Log "Rollout application list: $($rows.Count) application(s)"
    return ,$rows
}

function Get-RolloutBaseName {
    <#
    .SYNOPSIS
        Cuts the version and what follows from the display name of a software title ('7-Zip 24.08 (x64)' becomes '7-Zip').
    #>
    param([AllowEmptyString()][string]$Name)
    $n = ([string]$Name).Trim()
    $cut = [regex]::Replace($n, '\s+[vV]?\d+(\.\d+)*\b.*$', '')
    if ($cut.Trim().Length -eq 0) { return $n }
    return $cut.Trim()
}

function Get-RolloutSoftwareNameSuggestion {
    <#
    .SYNOPSIS
        Suggests the installed-software name (the ARP display name) of an application.
    .DESCRIPTION
        Two reads of the inventory classes of installed software. The first looks up the MSI product code of the
        application's deployment types in ProdID; the second searches the display names for the application name
        without its version. The result is the display name without its version, and the candidates found.
        With no inventory hit the base name of the application is the suggestion.
    #>
    param(
        [Parameter(Mandatory)][string]$ApplicationName,
        [string]$ProductCode
    )
    $base = Get-RolloutBaseName -Name $ApplicationName
    $found = @()
    $source = 'Application name'
    try {
        if ($ProductCode -match '^[^''"\\<>]{1,200}$') {
            foreach ($class in $script:RolloutArpClasses) {
                $found += @(Invoke-CMWmiQuery -Query ("select DisplayName from {0} where ProdID = '{1}'" -f $class, $ProductCode) -Option Fast -ErrorAction Stop |
                    ForEach-Object { [string]$_.DisplayName })
            }
            if ($found.Count -gt 0) { $source = 'Product code' }
        }
        if ($found.Count -eq 0) {
            $like = ConvertTo-RolloutLikeText -Text $base
            foreach ($class in $script:RolloutArpClasses) {
                $found += @(Invoke-CMWmiQuery -Query ("select DisplayName from {0} where DisplayName like '%{1}%'" -f $class, $like) -Option Fast -ErrorAction Stop |
                    ForEach-Object { [string]$_.DisplayName })
            }
            if ($found.Count -gt 0) { $source = 'Inventory' }
        }
    }
    catch {
        Write-Log ("Software name lookup for '{0}' failed: {1}" -f $ApplicationName, $_.Exception.Message) -Level WARN
        $found = @()
        $source = 'Application name'
    }
    $names = @($found | Where-Object { $_ } | ForEach-Object { Get-RolloutBaseName -Name $_ } | Group-Object | Sort-Object Count -Descending)
    if ($names.Count -eq 0) { return @{ Name = $base; Source = 'Application name'; Candidates = @() } }
    return @{ Name = [string]$names[0].Name; Source = $source; Candidates = @($names | Select-Object -First 5 | ForEach-Object { [string]$_.Name }) }
}

function Get-RolloutApplicationProductCode {
    <#
    .SYNOPSIS
        Reads the name of the uninstall key (the MSI product code, or the key name of a registry detection rule) from the detection data of the deployment types of an application, or returns an empty string.
    #>
    param([Parameter(Mandatory)][string]$ApplicationName)
    try {
        foreach ($dt in @(Get-CMDeploymentType -ApplicationName $ApplicationName -ErrorAction Stop)) {
            $xml = [string]$dt.SDMPackageXML
            if ($xml -match '(?is)Uninstall\\([^<\\''"]{1,200})</Key>') { return $Matches[1].Trim() }
            if ($xml -match '(?is)ProductCode[^{]{0,120}(\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\})') { return $Matches[1].ToUpperInvariant() }
        }
    }
    catch { Write-Log ("Product code lookup for '{0}' failed: {1}" -f $ApplicationName, $_.Exception.Message) -Level WARN }
    return ''
}

function Get-RolloutMemberPreview {
    <#
    .SYNOPSIS
        Counts the devices that a rollout query finds inside its limiting collection, without making a collection.
        One provider query. Returns @{ Count; Error }.
    #>
    param([Parameter(Mandatory)][string]$Query, [Parameter(Mandatory)][string]$LimitingCollectionId)
    try {
        if ($LimitingCollectionId -notmatch '^[A-Za-z0-9]{8}$') { throw 'The limiting collection ID is not valid.' }
        $full = $Query + (" and SMS_R_System.ResourceId in (select ResourceID from SMS_CM_RES_COLL_{0})" -f $LimitingCollectionId.ToUpperInvariant())
        $rows = @(Invoke-CMWmiQuery -Query $full -Option Fast -ErrorAction Stop)
        return @{ Count = $rows.Count; Error = '' }
    }
    catch {
        Write-Log ("Rollout member preview failed: {0}" -f $_.Exception.Message) -Level WARN
        return @{ Count = $null; Error = 'The member count could not be read. The log file has the reason.' }
    }
}

function Test-RolloutFolder {
    <#
    .SYNOPSIS
        Returns $true when the console folder exists. The path is relative to the Device Collections node,
        for example 'Updates\2026'. An empty path means the root.
    #>
    param([AllowEmptyString()][string]$Folder)
    $f = ([string]$Folder).Trim().Trim('\')
    if ($f.Length -eq 0) { return $true }
    $info = Get-CMConnectionInfo
    if ($null -eq $info) { return $false }
    return [bool](Test-Path -LiteralPath ('{0}:\DeviceCollection\{1}' -f $info.SiteCode, $f))
}

function Resolve-RolloutCollection {
    <#
    .SYNOPSIS
        Finds a device collection by name or by CollectionID. Returns the collection or $null.
    #>
    param([Parameter(Mandatory)][string]$Reference)
    $ref = $Reference.Trim()
    if ($ref -match '^[A-Za-z0-9]{3}[0-9A-Fa-f]{5}$') {
        $c = Test-CollectionValid -CollectionId $ref.ToUpperInvariant()
        if ($null -ne $c) { return $c }
    }
    return (Test-CollectionValid -CollectionName $ref)
}

function Test-RolloutPlanOnSite {
    <#
    .SYNOPSIS
        Runs the checks of one stage of the run plan against the site and previews the member count of every query.
        Changes nothing. Returns Ok and the items, each with Status, Message, CollectionId, MemberCount and Exists.
    .DESCRIPTION
        -Cache is a hashtable that several calls share, so that the application, limiting collection and folder reads run
        once for a whole plan.
        Per application: the application exists and its content is fully distributed (the first two of the five
        checks of Deployment Helper). Per item: the limiting collection is a device collection, the console folder
        exists, a collection of that name already exists (the item then reuses it and creates nothing), the
        collection is not a built-in collection, and no deployment of the application exists on it. For an item that
        creates a collection the member count comes from the query inside its limiting collection.
    #>
    param(
        [Parameter(Mandatory)][array]$Items,
        [Parameter(Mandatory)][System.Collections.IDictionary]$Settings,
        [hashtable]$Cache = @{}
    )
    if (-not $Cache.ContainsKey('Apps')) { $Cache['Apps'] = @{} }
    if (-not $Cache.ContainsKey('Limits')) { $Cache['Limits'] = @{} }
    if (-not $Cache.ContainsKey('FolderOk')) { $Cache['FolderOk'] = Test-RolloutFolder -Folder ([string]$Settings.RolloutFolder) }
    $apps = $Cache['Apps']
    $limits = $Cache['Limits']
    $folderOk = $Cache['FolderOk']
    $allOk = $true
    foreach ($it in @($Items)) {
        $it.Status = 'Checking'; $it.Message = ''
        $problem = ''
        $warn = ''
        if (-not $apps.ContainsKey($it.Application)) {
            $app = Test-ApplicationExists -ApplicationName $it.Application
            $dist = $null
            if ($null -ne $app) { $dist = Test-ContentDistributed -Application $app }
            $apps[$it.Application] = @{ App = $app; Dist = $dist }
        }
        $a = $apps[$it.Application]
        if ($null -eq $a.App) { $problem = ("Application '{0}' was not found." -f $it.Application) }
        elseif (-not $a.Dist.IsFullyDistributed) { $problem = ('Content is not fully distributed: {0}/{1} distribution point(s) succeeded.' -f $a.Dist.NumberSuccess, $a.Dist.Targeted) }
        elseif ($a.App.SoftwareVersion -and ([string]$a.App.SoftwareVersion).Trim() -and
                $null -ne (ConvertTo-RolloutVersionPart -Version ([string]$a.App.SoftwareVersion)) -and
                (Compare-RolloutVersion -Left ([string]$a.App.SoftwareVersion) -Right $it.Version) -ne 0) {
            $warn = ("The application has version {0}, the row says {1}." -f $a.App.SoftwareVersion, $it.Version)
        }

        $existing = $null
        if (-not $problem) {
            $existing = Test-CollectionValid -CollectionName $it.CollectionName
            if ($it.UseExisting) {
                $existing = Resolve-RolloutCollection -Reference $it.CollectionName
                if ($null -eq $existing) { $problem = ("The test collection '{0}' was not found, or it is not a device collection." -f $it.CollectionName) }
            }
        }
        if (-not $problem -and $null -ne $existing) {
            $it.Exists = $true
            $it.CollectionId = [string]$existing.CollectionID
            $it.CollectionName = [string]$existing.Name
            $it.MemberCount = $existing.MemberCount
            $safe = Test-CollectionSafe -Collection $existing
            if (-not $safe.IsSafe) { $problem = $safe.Reason }
            else {
                $dup = Test-DuplicateDeployment -ApplicationName $a.App.LocalizedDisplayName -CollectionName $existing.Name
                $dupFailure = Get-DuplicateCheckFailure -Result $dup
                if ($dupFailure) { $problem = ('Could not check for an existing deployment: {0}' -f $dupFailure.Error) }
                elseif ($null -ne $dup) { $problem = ("A deployment of this application to '{0}' already exists." -f $existing.Name) }
            }
        }
        elseif (-not $problem) {
            $it.Exists = $false
            if (-not $folderOk) { $problem = ("The console folder '{0}' does not exist." -f $Settings.RolloutFolder) }
            if (-not $problem) {
                if (-not $limits.ContainsKey($it.LimitingName)) { $limits[$it.LimitingName] = Resolve-RolloutCollection -Reference $it.LimitingName }
                $lim = $limits[$it.LimitingName]
                if ($null -eq $lim) { $problem = ("The limiting collection '{0}' was not found, or it is not a device collection." -f $it.LimitingName) }
                else {
                    $p = Get-RolloutMemberPreview -Query $it.Query -LimitingCollectionId ([string]$lim.CollectionID)
                    if ($null -eq $p.Count) { $problem = $p.Error } else { $it.MemberCount = $p.Count }
                }
            }
        }
        if ($problem) { $it.Status = 'Blocked'; $it.Message = $problem; $allOk = $false }
        elseif ($it.Exists) { $it.Status = 'Exists'; $it.Message = ('Collection exists; it is reused and nothing is created. {0}' -f $warn).Trim() }
        else { $it.Status = 'Ready'; $it.Message = $warn }
    }
    return @{ Ok = ($allOk -and @($Items).Count -gt 0); Items = @($Items) }
}

# ---- Execution -------------------------------------------------------------

function Add-RolloutAudit {
    <#
    .SYNOPSIS
        Writes the audit record of one rollout object (a collection or a deployment) with Write-DeploymentLog.
        The outcome is the result table of the step that made the object.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes the audit record; it is the only write.')]
    param(
        [Parameter(Mandatory)][string]$LogPath,
        [Parameter(Mandatory)]$Item,
        [Parameter(Mandatory)][ValidateSet('Collection', 'Application')][string]$Kind,
        [Parameter(Mandatory)][string]$RunId,
        [Parameter(Mandatory)][hashtable]$Outcome,
        [string]$DeploymentId = '',
        $Deadline = $null,
        [string]$Version = ''
    )
    $record = @{
        DeploymentType     = $Kind
        ApplicationName    = [string]$Item.Application
        ApplicationVersion = $(if ($Version) { $Version } else { [string]$Item.Version })
        CollectionName     = [string]$Item.CollectionName
        CollectionID       = [string]$Item.CollectionId
        MemberCount        = $Item.MemberCount
        DeployPurpose      = $(if ($Kind -eq 'Application') { 'Required' } else { '' })
        DeadlineDateTime   = $(if ($null -ne $Deadline) { ([datetime]$Deadline).ToString('yyyy-MM-ddTHH:mm:ss') } else { $null })
        DeploymentID       = $(if ($DeploymentId) { $DeploymentId } else { $null })
        Result             = $(if ($Outcome.Success) { 'Success' } else { ('Failed: {0}' -f $(if ($Outcome.ErrorDetail) { $Outcome.ErrorDetail } else { $Outcome.Error })) })
        PlanName           = $script:RolloutPlanName
        RingIndex          = [int]$Item.Index
        RingName           = [string]$Item.Stage
        RunId              = $RunId
    }
    return (Write-DeploymentLog -LogPath $LogPath -Record $record)
}

function New-RolloutCollection {
    <#
    .SYNOPSIS
        Creates one rollout device collection: the collection, its refresh schedule, its query rule, its console folder,
        and a first membership update. When a step after the create fails, the new collection is removed again: it
        is an object of this run. Returns a table with Success, CollectionId, Error and the raw text for the audit record.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The window confirms the run plan before this function runs.')]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$LimitingCollectionId,
        [Parameter(Mandatory)][string]$Query,
        [int]$RefreshDays = 1,
        [string]$Folder = ''
    )
    $col = $null
    try {
        $p = @{ Name = $Name; LimitingCollectionId = $LimitingCollectionId; ErrorAction = 'Stop' }
        if ($RefreshDays -gt 0) {
            $p['RefreshType'] = 'Periodic'
            $p['RefreshSchedule'] = New-CMSchedule -RecurInterval Days -RecurCount $RefreshDays -ErrorAction Stop
        }
        else { $p['RefreshType'] = 'Manual' }
        $col = New-CMDeviceCollection @p
        Write-Log ("Rollout collection created: {0} ({1})" -f $Name, $col.CollectionID)
        Add-CMDeviceCollectionQueryMembershipRule -CollectionId $col.CollectionID -RuleName $script:RolloutRuleName -QueryExpression $Query -ErrorAction Stop | Out-Null
        $f = ([string]$Folder).Trim().Trim('\')
        if ($f.Length -gt 0) {
            $info = Get-CMConnectionInfo
            Move-CMObject -FolderPath ('{0}:\DeviceCollection\{1}' -f $info.SiteCode, $f) -InputObject $col -ErrorAction Stop
        }
        Invoke-CMCollectionUpdate -CollectionId $col.CollectionID -ErrorAction Stop
        return @{ Success = $true; CollectionId = [string]$col.CollectionID; Error = $null }
    }
    catch {
        $failure = @{ Success = $false; CollectionId = $(if ($null -ne $col) { [string]$col.CollectionID } else { '' }); Error = (Get-UserErrorText -ErrorRecord $_ -Fallback 'The collection could not be created. See the log file.'); ErrorDetail = (Get-ErrorDetailText -ErrorRecord $_) }
        Write-Log ("Rollout collection FAILED: {0}" -f $_.Exception.Message) -Level ERROR
        if ($null -ne $col) {
            try { Remove-CMCollection -Id $col.CollectionID -Force -ErrorAction Stop; $failure.Error += ' The new collection was removed again.' }
            catch { $failure.Error += ' The new collection could not be removed again; remove it by hand.'; Write-Log ("Rollback of {0} failed: {1}" -f $col.CollectionID, $_.Exception.Message) -Level ERROR }
        }
        return $failure
    }
}

function Invoke-RolloutItem {
    <#
    .SYNOPSIS
        Runs one item of the run plan: creates the collection when it does not exist, checks it again, creates the
        Required deployment of the application, and writes one audit record for each object.
    .DESCRIPTION
        Fail closed: when the audit log cannot be written, nothing is created. The collection guardrail and the
        duplicate check run again right before the deployment, as in every deployment of this tool.
        -DryRun creates nothing and writes no audit record; the result says what the run would do.
        Returns @{ Success; CollectionId; DeploymentId; Error; Created }.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The window confirms the run plan before this function runs; -DryRun creates nothing.')]
    param(
        [Parameter(Mandatory)]$Item,
        [Parameter(Mandatory)][System.Collections.IDictionary]$Settings,
        [Parameter(Mandatory)]$Schedule,
        [Parameter(Mandatory)][string]$RunId,
        [Parameter(Mandatory)][string]$AuditLogPath,
        [switch]$DryRun
    )
    $result = @{ Success = $false; CollectionId = [string]$Item.CollectionId; DeploymentId = ''; Error = ''; Created = $false }
    if ($DryRun) {
        $result.Success = $true
        $result.Error = $(if ($Item.Exists) { 'Dry run: would deploy to the existing collection.' } else { 'Dry run: would create the collection and deploy to it.' })
        return $result
    }
    $gate = Test-DeploymentLogWritable -LogPath $AuditLogPath
    if (-not $gate.Success) { $result.Error = ('Audit log unavailable; nothing was created: {0}' -f $gate.Error); return $result }

    $app = Test-ApplicationExists -ApplicationName $Item.Application
    if ($null -eq $app) { $result.Error = ("Application '{0}' was not found." -f $Item.Application); return $result }

    if (-not $Item.Exists) {
        $limit = Resolve-RolloutCollection -Reference $Item.LimitingName
        if ($null -eq $limit) { $result.Error = ("The limiting collection '{0}' was not found." -f $Item.LimitingName); return $result }
        $clash = Test-CollectionValid -CollectionName $Item.CollectionName
        if ($null -ne $clash) { $result.Error = ("A collection named '{0}' now exists. Nothing was created." -f $Item.CollectionName); return $result }
        $made = New-RolloutCollection -Name $Item.CollectionName -LimitingCollectionId ([string]$limit.CollectionID) -Query $Item.Query `
            -RefreshDays ([int]$Settings.RolloutRefreshDays) -Folder ([string]$Settings.RolloutFolder)
        $Item.CollectionId = [string]$made.CollectionId
        $audit = Add-RolloutAudit -LogPath $AuditLogPath -Item $Item -Kind Collection -RunId $RunId -Outcome $made
        if (-not $made.Success) { $result.Error = [string]$made.Error; return $result }
        $result.Created = $true
        $result.CollectionId = [string]$made.CollectionId
        if (-not $audit.Success) { $result.Error = ('The collection {0} was created, but its audit record failed: {1}. No deployment was created.' -f $made.CollectionId, $audit.Error); return $result }
    }

    $col = Test-CollectionValid -CollectionId $Item.CollectionId
    if ($null -eq $col) { $result.Error = ("Collection {0} was not found after the create." -f $Item.CollectionId); return $result }
    $dup = Test-DuplicateDeployment -ApplicationName $app.LocalizedDisplayName -CollectionName $col.Name
    $dupFailure = Get-DuplicateCheckFailure -Result $dup
    if ($dupFailure) { $result.Error = ('Could not recheck for an existing deployment: {0}. No deployment was created.' -f $dupFailure.Error); return $result }
    if ($null -ne $dup) { $result.Error = ("A deployment of this application to '{0}' now exists. No duplicate was created." -f $col.Name); return $result }
    $gate = Test-DeploymentLogWritable -LogPath $AuditLogPath
    if (-not $gate.Success) { $result.Error = ('Audit log unavailable; the deployment was not created: {0}' -f $gate.Error); return $result }

    $dep = Invoke-ApplicationDeployment -Application $app -Collection $col -DeployPurpose Required `
        -AvailableDateTime $Schedule.Available -DeadlineDateTime $Schedule.Deadline `
        -UserNotification ([string]$Settings.RolloutNotification)
    $Item.MemberCount = $col.MemberCount
    $audit = Add-RolloutAudit -LogPath $AuditLogPath -Item $Item -Kind Application -RunId $RunId -Outcome $dep `
        -DeploymentId ([string]$dep.DeploymentID) -Deadline $Schedule.Deadline -Version ([string]$app.SoftwareVersion)
    if (-not $dep.Success) { $result.Error = [string]$dep.Error; return $result }
    $result.DeploymentId = [string]$dep.DeploymentID
    $result.Success = $true
    if (-not $audit.Success) { $result.Error = ('Deployment {0} was created, but its audit record failed: {1}' -f $dep.DeploymentID, $audit.Error) }
    return $result
}

# ---- Run file --------------------------------------------------------------

function New-RolloutRunId {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Returns a text; changes nothing.')]
    param()
    return ('RO-{0}-{1}' -f (Get-Date -Format 'yyyyMMdd-HHmmss'), ([guid]::NewGuid().ToString('N').Substring(0, 4)))
}

function Save-RolloutRun {
    <#
    .SYNOPSIS
        Writes the run file: the run plan with the status of every item. Returns the file path.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes the run file of this tool.')]
    param([Parameter(Mandatory)][string]$Folder, [Parameter(Mandatory)]$Run)
    if (-not (Test-Path -LiteralPath $Folder)) { New-Item -ItemType Directory -Path $Folder -Force -ErrorAction Stop | Out-Null }
    $path = Join-Path $Folder ('Rollout-{0}.json' -f $Run.RunId)
    $json = $Run | ConvertTo-Json -Depth 6
    $tmp = $path + '.tmp'
    Set-Content -LiteralPath $tmp -Value $json -Encoding UTF8 -ErrorAction Stop
    Move-Item -LiteralPath $tmp -Destination $path -Force -ErrorAction Stop
    return $path
}

function Read-RolloutRun {
    <#
    .SYNOPSIS
        Reads a run file. Returns the run with its Items as objects, or throws a message for the user.
    #>
    param([Parameter(Mandatory)][string]$Path)
    $unreadable = "The run file '{0}' could not be read." -f $Path
    try { $text = Read-DhBoundedText -Path $Path }
    catch { throw (Get-UserErrorText -ErrorRecord $_ -Fallback $unreadable) }
    try { $run = $text | ConvertFrom-Json -ErrorAction Stop }
    catch { throw $unreadable }
    if (-not $run.RunId -or $null -eq $run.Items) { throw ("The run file '{0}' is not a rollout run." -f $Path) }
    $run.Items = @($run.Items)
    return $run
}

function Get-RolloutRunList {
    <#
    .SYNOPSIS
        Lists the run files of a folder, newest first. A closed run is left out unless -IncludeClosed is set.
    #>
    param([Parameter(Mandatory)][string]$Folder, [switch]$IncludeClosed)
    if (-not (Test-Path -LiteralPath $Folder)) { return @() }
    $list = foreach ($f in @(Get-ChildItem -LiteralPath $Folder -Filter 'Rollout-*.json' -File | Sort-Object LastWriteTime -Descending)) {
        try { $run = Read-RolloutRun -Path $f.FullName } catch { continue }
        if (-not $IncludeClosed -and [string]$run.State -eq 'Closed') { continue }
        [PSCustomObject]@{ Path = $f.FullName; RunId = [string]$run.RunId; State = [string]$run.State; Created = [string]$run.Created; Items = @($run.Items).Count }
    }
    return @($list)
}

function Get-RolloutProdItem {
    <#
    .SYNOPSIS
        Returns the production items of a run that Step 2 may run: the test deployment of the application
        and version succeeded, and the item is not done yet.
    #>
    param([Parameter(Mandatory)]$Run)
    $items = @($Run.Items)
    $ready = foreach ($p in @($items | Where-Object { $_.Stage -eq 'Prod' })) {
        $tests = @($items | Where-Object { $_.Stage -eq 'Test' -and $_.Application -eq $p.Application -and $_.Version -eq $p.Version })
        $tested = ($tests.Count -gt 0) -and (@($tests | Where-Object { $_.Status -ne 'Done' }).Count -eq 0)
        if ($tested -and $p.Status -ne 'Done') { $p }
    }
    return @($ready)
}

function Get-RolloutCheckResultPath {
    <#
    .SYNOPSIS
        Returns the places where the packager apps write the result file of Check ConfigMgr, the newest layout first.
    .DESCRIPTION
        With a site folder name (AB1 or AB1~2) the first path is results\ of that site in the data root. The older
        places follow: SRLPackr under APP_PACKAGER_DATA_ROOT, SRLPackr and AppPackager under the local app data folder.
        A file in an older place does not record its site.
    #>
    param([string]$SiteFolder, [string]$DataRoot)
    $paths = New-Object System.Collections.Generic.List[string]
    if ($SiteFolder) {
        try {
            $args2 = @{ SiteCode = $SiteFolder; Area = 'results' }
            if ($DataRoot) { $args2['DataRoot'] = $DataRoot }
            $paths.Add((Join-Path (Get-SuiteSiteFolder @args2) 'CheckConfigMgrResult.csv'))
        }
        catch { $null = $_ }
    }
    $local = [string]$env:LOCALAPPDATA
    $root = [string]$env:APP_PACKAGER_DATA_ROOT
    if ($root) {
        try { $sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value; $paths.Add((Join-Path (Join-Path (Join-Path $root 'Users') $sid) 'SRLPackr\CheckConfigMgrResult.csv')) } catch { $null = $_ }
    }
    if ($local) {
        $paths.Add((Join-Path $local 'SRLPackr\CheckConfigMgrResult.csv'))
        $paths.Add((Join-Path $local 'AppPackager\CheckConfigMgrResult.csv'))
    }
    return $paths.ToArray()
}

function ConvertTo-RolloutCheckTime {
    # Parses the CheckedAtUtc text of a result row (yyyy-MM-ddTHH:mm:ssZ). Returns a UTC [datetime] or $null.
    param([AllowNull()]$Value)
    return (ConvertFrom-SuiteUtcText -Value $Value)
}

function Import-RolloutCheckResult {
    <#
    .SYNOPSIS
        Reads the CSV result files of Check ConfigMgr (APD and App Packager) and returns the rows whose status is
        UpdateAvailable as rollout rows. Of two rows for one application the newer check wins.
    .DESCRIPTION
        The new version is LatestVersion. The software name is the first Add/Remove Programs name of the result
        row without its wildcards. A row without a dotted LatestVersion is left out. Returns Rows, Errors and Sources.
        Sources has one entry for each file that gave a row: Path, Source (the tool that wrote it), SiteCode (from the
        site folder of the path, empty for an older place), CheckedAtUtc (the newest row of the file), AgeText, IsStale,
        SiteMismatch (the file is for another site than -ActiveSite) and Rows (the rows taken from the file).
        A file that has no valid CheckedAtUtc has an empty AgeText and counts as stale: its age is not known.
    .PARAMETER StaleAfterHours
        A file whose newest row is older than this is flagged stale. The rows are still returned.
    .PARAMETER ActiveSite
        The site folder name that this window uses. A file for another site is flagged.
    #>
    param(
        [string[]]$Path = (Get-RolloutCheckResultPath),
        [string]$DefaultRole = 'Both',
        [double]$StaleAfterHours = 72,
        [string]$ActiveSite,
        [datetime]$NowUtc
    )
    if (-not $PSBoundParameters.ContainsKey('NowUtc')) { $NowUtc = [datetime]::UtcNow }
    $best = @{}
    $errors = New-Object System.Collections.Generic.List[string]
    $files = New-Object System.Collections.Generic.List[object]
    foreach ($f in $Path) {
        if (-not (Test-Path -LiteralPath $f)) { continue }
        try { $data = @(Import-Csv -LiteralPath $f -Encoding UTF8 -ErrorAction Stop) }
        catch { $errors.Add(("The result file '{0}' could not be read." -f $f)); continue }
        $siteCode = ''
        $m = [regex]::Match($f, '[\\/]sites[\\/]([^\\/]+)[\\/]results[\\/]', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($m.Success) { $parsed = ConvertFrom-SuiteSiteFolderName -Name $m.Groups[1].Value; if ($parsed) { $siteCode = $parsed.SiteCode } }
        $newest = $null
        $sourceNames = @{}
        foreach ($r in $data) {
            $t = ConvertTo-RolloutCheckTime -Value $r.CheckedAtUtc
            if ($t -and (-not $newest -or $t -gt $newest)) { $newest = $t }
            if ([string]$r.Source) { $sourceNames[[string]$r.Source] = $true }
        }
        $entry = [pscustomobject]@{ Path = $f; Source = (@($sourceNames.Keys | Sort-Object) -join ', '); SiteCode = $siteCode; CheckedAtUtc = $newest; AgeText = ''; IsStale = $true; SiteMismatch = $false; Rows = 0 }
        if ($newest) { $age = Get-SuiteDataAge -CreatedUtc $newest -StaleAfterHours $StaleAfterHours -NowUtc $NowUtc; $entry.AgeText = $age.AgeText; $entry.IsStale = $age.IsStale }
        if ($ActiveSite -and $siteCode) { $pa = ConvertFrom-SuiteSiteFolderName -Name $ActiveSite; $entry.SiteMismatch = ($pa -and $pa.SiteCode -ne $siteCode) }
        $files.Add($entry)
        foreach ($r in $data) {
            if ([string]$r.Status -ne 'UpdateAvailable') { continue }
            if ($null -eq (ConvertTo-RolloutVersionPart -Version ([string]$r.LatestVersion))) { continue }
            $name = if ([string]$r.CMName) { [string]$r.CMName } else { [string]$r.Application }
            if (-not $name) { continue }
            if ($best.ContainsKey($name) -and [string]$best[$name].Row.CheckedAtUtc -ge [string]$r.CheckedAtUtc) { continue }
            $best[$name] = @{ Row = $r; File = $entry }
        }
    }
    foreach ($k in $best.Keys) { $best[$k].File.Rows++ }
    $rows = foreach ($k in ($best.Keys | Sort-Object)) {
        $r = $best[$k].Row
        $sw = ([string]$r.InstalledSoftwareName -split '\|')[0].Trim() -replace '[*?]', ''
        New-RolloutRow -Application $k -NewVersion ([string]$r.LatestVersion) -SoftwareName $sw -Role $DefaultRole -CurrentVersion ([string]$r.ConfigMgrVersion)
    }
    $sources = @($files | Where-Object { $_.Rows -gt 0 })
    return @{ Rows = @($rows); Errors = $errors.ToArray(); Sources = $sources }
}

function Format-RolloutSourceText {
    <#
    .SYNOPSIS
        Returns the text that shows where the imported rows came from: the tool, the site, the file and the age, with a stale mark.
    .PARAMETER Source
        One entry of the Sources list that Import-RolloutCheckResult returns.
    #>
    param([Parameter(Mandatory)]$Source)
    $tool = if ($Source.Source) { $Source.Source } else { 'unknown tool' }
    $site = if ($Source.SiteCode) { 'site ' + $Source.SiteCode } else { 'site not recorded' }
    $age = if ($Source.AgeText) { $Source.AgeText } else { 'age not known' }
    $text = ('{0}, {1}, {2}, {3}' -f $tool, $site, $Source.Path, $age)
    if ($Source.IsStale) { $text += ' - STALE' }
    if ($Source.SiteMismatch) { $text += ' - for another site than this window' }
    return $text
}

function ConvertTo-DhStaleHours {
    <#
    .SYNOPSIS
        Returns the stale limit of the user in hours from the prefs: HandoffStaleValue and HandoffStaleUnit (hours or days).
        The default is 3 days.
    #>
    param($Prefs)
    $value = 3; $unit = 'days'
    if ($Prefs) {
        if ($Prefs -is [System.Collections.IDictionary]) {
            if ($Prefs.Contains('HandoffStaleValue')) { $value = $Prefs['HandoffStaleValue'] }
            if ($Prefs.Contains('HandoffStaleUnit')) { $unit = [string]$Prefs['HandoffStaleUnit'] }
        }
        else {
            if ($Prefs.PSObject.Properties['HandoffStaleValue']) { $value = $Prefs.HandoffStaleValue }
            if ($Prefs.PSObject.Properties['HandoffStaleUnit']) { $unit = [string]$Prefs.HandoffStaleUnit }
        }
    }
    return (ConvertTo-SuiteStaleHours -Value $value -Unit $unit -Default 72)
}

function Get-DhHandoffPlan {
    <#
    .SYNOPSIS
        Reads the plan that Update Planner left for a site and checks that it loads as a ring plan. Never throws.
    .DESCRIPTION
        Returns the result of Read-SuiteHandoff (Status, Message, Path, ProducerName, ProducerVersion, SiteCode, AgeText,
        IsStale, SiteMismatch) with three more fields: PlanName and RingCount (from the ring plan loader) and Updates
        (the planned updates, read-only rows). A plan that the ring plan loader refuses gets Status Invalid and the message
        of the loader. A missing file gives Status Missing. Nothing is written.
    #>
    param(
        [Parameter(Mandatory)][string]$SiteFolder,
        [double]$StaleAfterHours = 72,
        [string]$DataRoot,
        [string]$Path
    )
    if (-not $Path) {
        $args2 = @{ SiteCode = $SiteFolder; Kind = 'ring-plan' }
        if ($DataRoot) { $args2['DataRoot'] = $DataRoot }
        $Path = Get-SuiteHandoffPath @args2
    }
    $r = Read-SuiteHandoff -Path $Path -ExpectedKind 'SuiteRingPlan' -KnownSchemaVersion 1 -StaleAfterHours $StaleAfterHours -ActiveSite $SiteFolder
    $r | Add-Member -NotePropertyName PlanName -NotePropertyValue '' -Force
    $r | Add-Member -NotePropertyName RingCount -NotePropertyValue 0 -Force
    $r | Add-Member -NotePropertyName Updates -NotePropertyValue @() -Force
    if ($r.Status -ne 'Ok') { return $r }
    try {
        $plan = Import-RingPlan -Path $Path
        $r.PlanName = [string]$plan.Name
        $r.RingCount = @($plan.Rings).Count
        $r.Updates = @(Get-RingPlanUpdate -Plan $r.Data)
    }
    catch {
        $r.Status = 'Invalid'
        $r.Message = Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The plan is not a valid ring plan. The log file has the details.'
    }
    return $r
}

function Get-RingPlanUpdate {
    <#
    .SYNOPSIS
        Returns the planned updates of a Suite ring plan as flat read-only rows: Wave, Sequence, ArticleId, Title, SeverityName, NeededDevices, CIId.
    .DESCRIPTION
        Import-RingPlan keeps no Updates list, so this reads the parsed file (-Plan) or the file (-Path). A ring with no
        Updates list gives no rows. A plan with no Updates at all gives an empty list.
    #>
    param($Plan, [string]$Path)
    if (-not $Plan -and $Path) {
        try { $Plan = (Read-DhBoundedText -Path $Path) | ConvertFrom-Json -ErrorAction Stop } catch { return @() }
    }
    if (-not $Plan -or -not $Plan.PSObject.Properties['Rings']) { return @() }
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($ring in @($Plan.Rings)) {
        if (-not $ring.PSObject.Properties['Updates']) { continue }
        foreach ($u in @($ring.Updates)) {
            if ($null -eq $u) { continue }
            $rows.Add([pscustomobject]@{
                Wave         = [string]$ring.Name
                Sequence     = [int]$u.Sequence
                ArticleId    = [string]$u.ArticleId
                Title        = [string]$u.Title
                SeverityName = [string]$u.SeverityName
                NeededDevices = [int]$u.NeededDevices
                CIId         = [int]$u.CIId
            })
        }
    }
    return $rows.ToArray()
}

function Format-DhHandoffText {
    <#
    .SYNOPSIS
        Returns the text that shows the source and the age of a plan file: the tool and its version, the site and the age, with a stale mark.
    .PARAMETER Handoff
        The result of Read-SuiteHandoff or Get-DhHandoffPlan.
    .PARAMETER StaleLimitText
        The limit of the user as text, for example "3 days". It is shown in the stale mark.
    #>
    param([Parameter(Mandatory)]$Handoff, [string]$StaleLimitText)
    if ($Handoff.Status -ne 'Ok') { return [string]$Handoff.Message }
    $tool = if ($Handoff.ProducerName) { ('{0} {1}' -f $Handoff.ProducerName, $Handoff.ProducerVersion).Trim() } else { 'unknown tool' }
    $site = if ($Handoff.SiteCode) { 'site ' + $Handoff.SiteCode } else { 'site not recorded' }
    $text = ('Source: {0}, {1}, {2}.' -f $tool, $site, $Handoff.AgeText)
    if ($Handoff.IsStale) {
        $text += if ($StaleLimitText) { (' STALE: older than {0}.' -f $StaleLimitText) } else { ' STALE.' }
    }
    if ($Handoff.SiteMismatch) { $text += ' The plan is for another site than this window.' }
    return $text
}

function Copy-DhHandoffPlan {
    <#
    .SYNOPSIS
        Copies the handoff plan into the ring plan folder as <plan name>.json, through a temp file and a swap. Never throws.
    .DESCRIPTION
        Returns Status (Imported, AlreadyImported, Exists, Failed), Path and Message. The plan is read with Get-DhHandoffPlan first,
        so a file that is malformed, too new or not a valid ring plan is not copied. When a plan file of that name exists with other
        content, Status is Exists and nothing is written, unless -Overwrite is set. The load does not deploy anything.
    #>
    param(
        [Parameter(Mandatory)]$Handoff,
        [Parameter(Mandatory)][string]$RingPlanDir,
        [switch]$Overwrite,
        [switch]$CheckOnly
    )
    $result = [pscustomobject]@{ Status = 'Failed'; Path = ''; Message = '' }
    $temp = $null
    try {
        if ($Handoff.Status -ne 'Ok') { $result.Message = [string]$Handoff.Message; return $result }
        $safe = ([string]$Handoff.PlanName) -replace '[^A-Za-z0-9._-]', '_'
        if (-not $safe) { $result.Message = 'The plan has no name.'; return $result }
        if (-not (Test-Path -LiteralPath $RingPlanDir)) { [void](New-Item -ItemType Directory -Path $RingPlanDir -Force -ErrorAction Stop) }
        $target = Join-Path $RingPlanDir ($safe + '.json')
        $result.Path = $target
        $bytes = [IO.File]::ReadAllBytes($Handoff.Path)
        if (Test-Path -LiteralPath $target -PathType Leaf) {
            $existing = [IO.File]::ReadAllBytes($target)
            $same = ($existing.Length -eq $bytes.Length)
            if ($same) { for ($i = 0; $i -lt $bytes.Length; $i++) { if ($existing[$i] -ne $bytes[$i]) { $same = $false; break } } }
            if ($same) { $result.Status = 'AlreadyImported'; $result.Message = 'The plan is already in the ring plan folder.'; return $result }
            if (-not $Overwrite) { $result.Status = 'Exists'; $result.Message = ('A plan file named {0} exists with other content.' -f ($safe + '.json')); return $result }
        }
        if ($CheckOnly) { $result.Status = 'Ready'; $result.Message = 'The plan can be imported.'; return $result }
        $temp = '{0}.{1}.tmp' -f $target, [guid]::NewGuid().ToString('N')
        [IO.File]::WriteAllBytes($temp, $bytes)
        if (Test-Path -LiteralPath $target -PathType Leaf) { [IO.File]::Replace($temp, $target, [NullString]::Value) } else { [IO.File]::Move($temp, $target) }
        $temp = $null
        $result.Status = 'Imported'
        $result.Message = 'Imported.'
    }
    catch { $result.Message = Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The plan could not be copied. The log file has the details.' }
    finally { if ($temp -and (Test-Path -LiteralPath $temp)) { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue } }
    return $result
}

# ---------------------------------------------------------------------------
# Per-site stores (Q-112f)
# ---------------------------------------------------------------------------
# The audit log, the ring plans, the ring run files and the rollout run files belong to the site. With an active site
# they live in sites\<SITE>\tools\deployment-helper (store names: deployment-audit.jsonl, rings, rings\runs, rollouts).
# With no site the tool keeps the old paths beside the script. A path that the user typed in Options always wins.

function Get-DhLegacyStorePath {
    <#
    .SYNOPSIS
        Returns the old path of a store: the place beside the script, as the tool used before the per-site layout.
    .PARAMETER Store
        AuditLog, RingPlans, RingRuns or Rollouts.
    .PARAMETER ToolRoot
        The folder of the tool (the folder of the start script).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][ValidateSet('AuditLog', 'RingPlans', 'RingRuns', 'Rollouts')][string]$Store,
        [Parameter(Mandatory)][string]$ToolRoot
    )
    switch ($Store) {
        'AuditLog'  { return (Join-Path $ToolRoot 'Logs\deployment-audit.jsonl') }
        'RingPlans' { return (Join-Path $ToolRoot 'Rings') }
        'RingRuns'  { return (Join-Path $ToolRoot 'Rings\runs') }
        'Rollouts'  { return (Join-Path $ToolRoot 'Rollouts') }
    }
}

function ConvertTo-DhPathPref {
    <#
    .SYNOPSIS
        Returns the path value that the tool keeps in its prefs: empty for "use the default", else the path the user chose.
    .DESCRIPTION
        An older version wrote the computed default path into the prefs. A value that equals the old default under the
        tool folder is stale after the move to the site folder, so it counts as empty. A value that equals the default of the
        site (-SitePath) counts as empty too: the Browse dialog starts there, and accepting it is not a choice. Any other value is a choice of the user.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        $Value,
        [Parameter(Mandatory)][string]$LegacyPath,
        [string]$SitePath
    )
    $text = ([string]$Value).Trim()
    if (-not $text) { return '' }
    $a = Get-DhComparablePath -Path $text
    foreach ($default in @($LegacyPath, $SitePath)) {
        if ($default -and $a.Equals((Get-DhComparablePath -Path $default), [StringComparison]::OrdinalIgnoreCase)) { return '' }
    }
    return $text
}

function Get-DhComparablePath {
    # A path without a trailing separator, with the separators and dot segments of the full path, for a comparison only.
    param([Parameter(Mandatory)][string]$Path)
    $full = $Path
    try { $full = [IO.Path]::GetFullPath($Path) } catch { $full = $Path }
    return $full.TrimEnd('\', '/')
}

function Resolve-DhStorePath {
    <#
    .SYNOPSIS
        Returns the path in use for a store: the path of the user, else the site store, else the old path.
    .PARAMETER Pref
        The saved path value of the store. Empty or the stale old default means "use the default".
    .PARAMETER Site
        The result of Resolve-SuiteToolSite, or $null for no site.
    .PARAMETER Create
        Create the folder of the site store (the parent folder for the audit log).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][ValidateSet('AuditLog', 'RingPlans', 'RingRuns', 'Rollouts')][string]$Store,
        [Parameter(Mandatory)][string]$ToolRoot,
        $Pref,
        $Site,
        [switch]$Create
    )
    $legacy = Get-DhLegacyStorePath -Store $Store -ToolRoot $ToolRoot
    if ($Store -ne 'RingPlans') {
        $chosen = ConvertTo-DhPathPref -Value $Pref -LegacyPath $legacy
        if ($chosen) { return $chosen }
    }
    if (-not $Site -or -not $Site.Active) { return $legacy }
    $name = switch ($Store) { 'AuditLog' { 'deployment-audit.jsonl' } 'RingPlans' { 'rings' } 'RingRuns' { 'rings\runs' } 'Rollouts' { 'rollouts' } }
    return (Resolve-SuiteToolPath -Site $Site -Name $name -LegacyPath $legacy -File:($Store -eq 'AuditLog') -Create:$Create)
}

# =============================================================================
# Site work of the window (Q-143)
# =============================================================================
# The window runs each function below in a background runspace with Invoke-SuiteUiWork. A function shows no dialog and
# touches no control. It gets the shared State hashtable ($null in a test without a window): it sets State['Progress']
# for the progress dialog, reads the Cancel flag between two steps (never inside a write), and hands each log line to
# the window with Add-SuiteWorkItem. It sets State['Result'] before the first write and updates it as it goes, so that
# a cancelled or failed run still says what was and was not done.

function Set-DhWorkProgress {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Sets the text of the progress dialog.')]
    param($State, [Parameter(Mandatory)][string]$Text)
    if ($State) { $State['Progress'] = $Text }
}

function Set-DhWorkResult {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Sets the result of the work in memory.')]
    param($State, [Parameter(Mandatory)]$Result)
    if ($State) { $State['Result'] = $Result }
}

function Get-DhDuplicateBlockMessage {
    <#
    .SYNOPSIS
        Reads the duplicate check right before a create. Returns '' when no matching deployment exists, else the
        text that says why nothing is created.
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type,
        [Parameter(Mandatory)]$TargetObject,
        [Parameter(Mandatory)]$Collection,
        [string]$ProgramName
    )

    $duplicate = switch ($Type) {
        'Application'  { Test-DuplicateDeployment -ApplicationName $TargetObject.LocalizedDisplayName -CollectionName $Collection.Name }
        'Package'      { Test-DuplicatePackageDeployment -PackageID $TargetObject.PackageID -ProgramName $ProgramName -CollectionName $Collection.Name }
        'TaskSequence' { Test-DuplicateTaskSequenceDeployment -TaskSequencePackageId $TargetObject.PackageID -CollectionName $Collection.Name }
        'SUG'          { Test-DuplicateSUGDeployment -SUGName $TargetObject.LocalizedDisplayName -CollectionName $Collection.Name }
    }
    $checkFailure = Get-DuplicateCheckFailure -Result $duplicate
    if ($checkFailure) { return ("Could not recheck for a duplicate deployment: {0}. No deployment was created." -f $checkFailure.Error) }
    if ($null -ne $duplicate) { return ("A matching deployment now exists on '{0}'. No duplicate was created." -f $Collection.Name) }
    return ''
}

function Invoke-DhGuardedDeployment {
    <#
    .SYNOPSIS
        Creates one deployment from the window: duplicate recheck, audit log check, create, audit record.
    .OUTPUTS
        Outcome: Cancelled (nothing was created), Duplicate or AuditBlocked (nothing was created, Message says why),
        Creating (the create call did not return: the result is not known), Done (Result and Audit are set).
        CancelLate is true when Cancel was selected after the create call started.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The window confirms the deployment before this function runs.')]
    param(
        $State,
        [Parameter(Mandatory)][ValidateSet('Application', 'Package', 'TaskSequence', 'SUG')][string]$Type,
        [Parameter(Mandatory)][hashtable]$Parameters,
        [Parameter(Mandatory)][string]$AuditLogPath
    )
    $targetKey = if ($Type -eq 'SUG') { 'SUG' } else { $Type }
    $target = $Parameters[$targetKey]
    $collection = $Parameters['Collection']
    $program = [string]$Parameters['ProgramName']
    $out = @{ Outcome = 'Cancelled'; Message = ''; Result = $null; Audit = $null; CancelLate = $false }
    Set-DhWorkResult -State $State -Result $out
    if (Test-SuiteWorkCancel -State $State) { return $out }

    Set-DhWorkProgress -State $State -Text 'Checking again for a matching deployment...'
    $duplicate = Get-DhDuplicateBlockMessage -Type $Type -TargetObject $target -Collection $collection -ProgramName $program
    if ($duplicate) { $out.Outcome = 'Duplicate'; $out.Message = $duplicate; return $out }
    $gate = Test-DeploymentLogWritable -LogPath $AuditLogPath
    if (-not $gate.Success) { $out.Outcome = 'AuditBlocked'; $out.Message = [string]$gate.Error; return $out }
    if (Test-SuiteWorkCancel -State $State) { return $out }

    Set-DhWorkProgress -State $State -Text 'Creating the deployment. This step cannot be stopped.'
    $out.Outcome = 'Creating'
    $result = switch ($Type) {
        'Application'  { Invoke-ApplicationDeployment @Parameters }
        'Package'      { Invoke-PackageDeployment @Parameters }
        'TaskSequence' { Invoke-TaskSequenceDeployment @Parameters }
        'SUG'          { Invoke-SUGDeployment @Parameters }
    }
    $out.Result = $result

    $purpose = [string]$Parameters['DeployPurpose']
    $deadline = if ($Parameters['DeadlineDateTime']) { ([datetime]$Parameters['DeadlineDateTime']).ToString('yyyy-MM-ddTHH:mm:ss') } else { $null }
    $name = switch ($Type) {
        'Package'      { $target.Name }
        'TaskSequence' { $target.Name }
        default        { $target.LocalizedDisplayName }
    }
    $version = switch ($Type) {
        'Application'  { $target.SoftwareVersion }
        'Package'      { $program }
        'TaskSequence' { [string]$Parameters['Availability'] }
        'SUG'          { "($($target.NumberOfUpdates) updates)" }
    }
    $record = @{
        DeploymentType     = $Type
        ApplicationName    = $name
        ApplicationVersion = $version
        CollectionName     = $collection.Name
        CollectionID       = $collection.CollectionID
        MemberCount        = $collection.MemberCount
        DeployPurpose      = $purpose
        DeadlineDateTime   = $deadline
        DeploymentID       = $result.DeploymentID
        Result             = if ($result.Success) { 'Success' } else { ('Failed: {0}' -f $(if ($result.ErrorDetail) { $result.ErrorDetail } else { $result.Error })) }
    }
    $out.Audit = Write-DeploymentLog -LogPath $AuditLogPath -Record $record
    $out.CancelLate = Test-SuiteWorkCancel -State $State
    $out.Outcome = 'Done'
    return $out
}

function Get-DhDistributionTarget {
    <#
    .SYNOPSIS
        Reads the object of a workflow (Apps, Packages, TaskSequences) by name. Nothing for another workflow.
    #>
    param([Parameter(Mandatory)][string]$Workflow, [AllowEmptyString()][AllowNull()][string]$Name)
    if ($null -ne $Name) { $Name = $Name.Trim() }
    if ([string]::IsNullOrWhiteSpace($Name)) { return $null }
    switch ($Workflow) {
        'Apps'          { return Test-ApplicationExists -ApplicationName $Name }
        'Packages'      { return Test-PackageExists     -PackageName     $Name }
        'TaskSequences' { return Test-TaskSequenceExists -TaskSequenceName $Name }
        default         { return $null }
    }
}

function Get-DhContentObjectId {
    # The content tracking ID differs by type: an application is tracked by its ModelName (CI_UniqueID without the
    # revision suffix), the other objects by their PackageID.
    param([Parameter(Mandatory)][string]$Workflow, [Parameter(Mandatory)]$TargetObject)
    if ($Workflow -eq 'Apps' -and $TargetObject.PSObject.Properties['CI_UniqueID'] -and $TargetObject.CI_UniqueID) {
        return (([string]$TargetObject.CI_UniqueID) -replace '/\d+$', '')
    }
    return [string]$TargetObject.PackageID
}

function Get-DhDpPickerData {
    <#
    .SYNOPSIS
        Reads what the distribution point group picker needs: the object, the groups of the site and the groups that
        have the content already. -Groups gives the cached group names, so that they are not read again.
    #>
    param(
        $State,
        [Parameter(Mandatory)][string]$Workflow,
        [AllowEmptyString()][string]$Name,
        [AllowNull()][string[]]$Groups
    )
    $out = @{ Found = $false; Groups = $null; AlreadyTargeted = @() }
    Set-DhWorkResult -State $State -Result $out
    Set-DhWorkProgress -State $State -Text 'Reading the object...'
    $target = Get-DhDistributionTarget -Workflow $Workflow -Name $Name
    if (-not $target) { return $out }
    $out.Found = $true
    if ($null -eq $Groups) {
        Set-DhWorkProgress -State $State -Text 'Reading the distribution point groups...'
        $Groups = @(Get-DPGroupList | ForEach-Object { [string]$_.Name })
    }
    $out.Groups = @($Groups)
    if ($out.Groups.Count -gt 0) {
        Set-DhWorkProgress -State $State -Text 'Reading which groups have the content...'
        $out.AlreadyTargeted = @(Get-ContentTargetedDPGroups -ObjectID (Get-DhContentObjectId -Workflow $Workflow -TargetObject $target))
    }
    return $out
}

function Invoke-DhContentDistribution {
    <#
    .SYNOPSIS
        Distributes the content of one object to distribution point groups, one group at a time. Cancel stops before
        the next group. The result names the groups that were sent and the groups that were not.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The user selects the groups and Distribute Content.')]
    param(
        $State,
        [Parameter(Mandatory)][ValidateSet('Apps', 'Packages', 'TaskSequences')][string]$Workflow,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Name,
        [Parameter(Mandatory)][string[]]$DPGroupNames
    )
    $out = @{ Found = $false; Results = @(); NotSent = @($DPGroupNames); Current = ''; Cancelled = $false }
    Set-DhWorkResult -State $State -Result $out
    Set-DhWorkProgress -State $State -Text 'Reading the object...'
    $target = Get-DhDistributionTarget -Workflow $Workflow -Name $Name
    if (-not $target) { return $out }
    $out.Found = $true
    $type = switch ($Workflow) { 'Apps' { 'Application' } 'Packages' { 'Package' } 'TaskSequences' { 'TaskSequence' } }
    $n = 0
    foreach ($group in $DPGroupNames) {
        if (Test-SuiteWorkCancel -State $State) { $out.Cancelled = $true; break }
        $n++
        Set-DhWorkProgress -State $State -Text ('Distributing to group {0} of {1}: {2}' -f $n, $DPGroupNames.Count, $group)
        $out.Current = $group
        $one = @(Invoke-ContentDistributionToGroups -Type $type -TargetObject $target -DPGroupNames @($group))
        $out.Results += $one
        $out.Current = ''
        $out.NotSent = @($DPGroupNames | Select-Object -Skip $n)
    }
    return $out
}

function Get-DhPackageProgramList {
    <#
    .SYNOPSIS
        Reads the programs of a package by name. Found is false when the package is not found.
    #>
    param([Parameter(Mandatory)][string]$PackageName)
    $package = Test-PackageExists -PackageName $PackageName
    if (-not $package) { return @{ Found = $false; Programs = @() } }
    return @{ Found = $true; Programs = @(Get-CMPackagePrograms -Package $package) }
}

function Invoke-DhRingStep {
    <#
    .SYNOPSIS
        Distributes to the ring's distribution point group when it has one, creates the ring's
        deployment, and writes its audit record. Returns the deployment result.
    .DESCRIPTION
        Cancel stops before the content is distributed or before the deployment is created. The result then has
        Cancelled and an error text that says what was done. A create call that started is not stopped.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The window confirms the ring run before this function runs.')]
    param(
        $State,
        [Parameter(Mandatory)][hashtable]$Validated,
        [Parameter(Mandatory)]$Ring,
        [Parameter(Mandatory)]$Collection,
        [Parameter(Mandatory)][string]$RunId,
        [Parameter(Mandatory)][string]$AuditLogPath
    )

    $label = Get-RingLabel -Ring $Ring
    if (Test-SuiteWorkCancel -State $State) {
        return @{ Success = $false; Cancelled = $true; DeploymentID = $null; DeploymentUniqueID = $null; AuditLogged = $true; AuditError = ''; Error = 'Cancelled before this ring started. Nothing was changed.' }
    }
    $result = $null
    $sent = $false
    $current = @{} + $Validated
    $identity = Get-RingObjectIdentity -Type $Validated.Type -TargetObject $Validated.Object -ProgramName $Validated.ProgramName
    Set-DhWorkProgress -State $State -Text ('{0}: checking...' -f $label)
    $pre = Test-RingPreflight -Type $Validated.Type -ObjectName $Validated.Name -ProgramName $Validated.ProgramName `
        -Rings @($Ring) -ExpectedObjectId $identity.ID -SkipContentCheck
    if (-not $pre.Ok) {
        $why = if ($pre.ObjectMessage) { $pre.ObjectMessage } else { $pre.Rings[0].Message }
        $result = @{ Success = $false; DeploymentID = $null; DeploymentUniqueID = $null; Error = ("Pre-create validation failed: {0}" -f $why) }
    }
    else {
        $current.Object = $pre.Object
        $Collection = $pre.Rings[0].Collection

        if ($Ring.DPGroup -and $current.Type -ne 'SUG') {
            $auditGate = Test-DeploymentLogWritable -LogPath $AuditLogPath
            if (-not $auditGate.Success) {
                $result = @{ Success = $false; DeploymentID = $null; DeploymentUniqueID = $null; Error = ("Audit log unavailable; content and deployment were not changed: {0}" -f $auditGate.Error) }
            }
        }

        if ($Ring.DPGroup -and $current.Type -ne 'SUG' -and $null -eq $result) {
            if (Test-SuiteWorkCancel -State $State) {
                return @{ Success = $false; Cancelled = $true; DeploymentID = $null; DeploymentUniqueID = $null; AuditLogged = $true; AuditError = ''; Error = 'Cancelled before the content was distributed. Nothing was changed.' }
            }
            Set-DhWorkProgress -State $State -Text ('{0}: distributing content to {1}...' -f $label, $Ring.DPGroup)
            $dp = @(Invoke-ContentDistributionToGroups -Type $current.Type -TargetObject $current.Object -DPGroupNames @([string]$Ring.DPGroup))
            $failed = @($dp | Where-Object { -not $_.Success })
            if ($failed.Count -gt 0) {
                $msg = ("Distribution to distribution point group '{0}' failed: {1}. The deployment was not created." -f $Ring.DPGroup, $failed[0].Error)
                $result = @{ Success = $false; DeploymentID = $null; DeploymentUniqueID = $null; Error = $msg }
            }
            else {
                $sent = $true
                Add-SuiteWorkItem -State $State -Item ('{0}: content sent to distribution point group {1}.' -f $label, $Ring.DPGroup)
                # A deployment another session creates during the distribution
                # call would pass the first check; the check runs again here.
                $pre = Test-RingPreflight -Type $current.Type -ObjectName $current.Name -ProgramName $current.ProgramName `
                    -Rings @($Ring) -ExpectedObjectId $identity.ID -SkipContentCheck
                if (-not $pre.Ok) {
                    $why = if ($pre.ObjectMessage) { $pre.ObjectMessage } else { $pre.Rings[0].Message }
                    $result = @{ Success = $false; DeploymentID = $null; DeploymentUniqueID = $null; Error = ("Pre-create validation failed after content distribution: {0}" -f $why) }
                }
                else {
                    $current.Object = $pre.Object
                    $Collection = $pre.Rings[0].Collection
                }
            }
        }

        if ($null -eq $result -and (Test-SuiteWorkCancel -State $State)) {
            $why = if ($sent) { ('Cancelled. The content was sent to distribution point group {0}; the deployment was not created.' -f $Ring.DPGroup) } else { 'Cancelled before the deployment was created. Nothing was changed.' }
            if (-not $sent) {
                return @{ Success = $false; Cancelled = $true; DeploymentID = $null; DeploymentUniqueID = $null; AuditLogged = $true; AuditError = ''; Error = $why }
            }
            $result = @{ Success = $false; Cancelled = $true; DeploymentID = $null; DeploymentUniqueID = $null; Error = $why }
        }

        if ($null -eq $result) {
            $auditGate = Test-DeploymentLogWritable -LogPath $AuditLogPath
            if (-not $auditGate.Success) {
                $result = @{ Success = $false; DeploymentID = $null; DeploymentUniqueID = $null; Error = ("Audit log unavailable; deployment was not created: {0}" -f $auditGate.Error) }
            }
            elseif (Test-SuiteWorkCancel -State $State) {
                # The audit probe opens a file and can take time: Cancel in that time still stops the create.
                if (-not $sent) {
                    return @{ Success = $false; Cancelled = $true; DeploymentID = $null; DeploymentUniqueID = $null; AuditLogged = $true; AuditError = ''; Error = 'Cancelled before the deployment was created. Nothing was changed.' }
                }
                $result = @{ Success = $false; Cancelled = $true; DeploymentID = $null; DeploymentUniqueID = $null; Error = ('Cancelled. The content was sent to distribution point group {0}; the deployment was not created.' -f $Ring.DPGroup) }
            }
            else {
                # The deadline was checked when the plan was validated. Distribution or an earlier ring can take long, so it is
                # checked again at the moment of the create: a deadline in the past makes the site enforce at once.
                $expired = $null
                if ([string]$Ring.Purpose -eq 'Required') {
                    $deadline = ConvertFrom-RingDateText $Ring.DeadlineDateTime
                    if ($null -ne $deadline -and $deadline -le (Get-RingNow -TimeBasedOn ([string]$current.Plan.TimeBasedOn))) { $expired = $deadline }
                }
                if ($null -ne $expired) {
                    $sentText = if ($sent) { (' The content was sent to distribution point group {0}.' -f $Ring.DPGroup) } else { '' }
                    $result = @{ Success = $false; DeploymentID = $null; DeploymentUniqueID = $null
                        Error = ('The deadline {0} of {1} has passed. The deployment was not created.{2} Review a new schedule and run the ring again.' -f $expired.ToString('yyyy-MM-dd HH:mm'), $label, $sentText) }
                }
                else {
                    Set-DhWorkProgress -State $State -Text ('{0}: creating the deployment. This step cannot be stopped.' -f $label)
                    $result = Invoke-RingDeployment -Type $current.Type -TargetObject $current.Object -Collection $Collection `
                        -Ring $Ring -ProgramName $current.ProgramName -TimeBasedOn $current.Plan.TimeBasedOn
                }
            }
        }
    }
    $record = New-RingAuditRecord -Type $current.Type -TargetObject $current.Object -Collection $Collection -Ring $Ring `
        -Result $result -PlanName $Validated.Plan.Name -RunId $RunId -ProgramName $Validated.ProgramName
    $audit = Write-DeploymentLog -LogPath $AuditLogPath -Record $record
    $result.AuditLogged = [bool]$audit.Success
    $result.AuditError = [string]$audit.Error

    if ($result.Success) {
        Add-SuiteWorkItem -State $State -Item ('{0} created: {1} -> {2} (DeploymentID {3}).' -f $label, $Validated.Name, $Collection.Name, $result.DeploymentID)
        if (-not $audit.Success) {
            Add-SuiteWorkItem -State $State -Item ('{0}: deployment exists, but the audit record failed: {1}' -f $label, $audit.Error)
        }
    }
    else {
        if (-not $audit.Success) { $result.Error += (" Audit record also failed: {0}" -f $audit.Error) }
        Add-SuiteWorkItem -State $State -Item ('{0} failed: {1}' -f $label, $result.Error)
    }
    return $result
}

function Get-DhRingRecordedId {
    param([Parameter(Mandatory)][hashtable]$Result)
    if ($Result.DeploymentUniqueID) { return [string]$Result.DeploymentUniqueID }
    Write-Log ('No unique deployment ID returned; recording {0}. Reconcile confirms it by collection.' -f $Result.DeploymentID) -Level WARN
    return [string]$Result.DeploymentID
}

function Invoke-DhRingRunAll {
    <#
    .SYNOPSIS
        Creates the deployment of every ring in order. A failure or Cancel stops the run before the next ring.
    .OUTPUTS
        Created (ring indexes), Checks (ring index to row text), Current (the ring that was in work when the work
        ended without a result), Failure (Index, Error, Created) or $null, Cancelled.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The window confirms the ring run before this function runs.')]
    param(
        $State,
        [Parameter(Mandatory)][hashtable]$Validated,
        [Parameter(Mandatory)][string]$RunId,
        [Parameter(Mandatory)][string]$AuditLogPath
    )
    $out = @{ Created = @(); Checks = @{}; Current = 0; Failure = $null; Cancelled = $false }
    Set-DhWorkResult -State $State -Result $out
    foreach ($r in @($Validated.Rows)) {
        $index = [int]$r.Index
        if (Test-SuiteWorkCancel -State $State) { $out.Cancelled = $true; break }
        $out.Current = $index
        $res = Invoke-DhRingStep -State $State -Validated $Validated -Ring $r -Collection $Validated.Collections[$index] -RunId $RunId -AuditLogPath $AuditLogPath
        $out.Current = 0
        if ($res.Success) {
            $text = ('Created: {0}' -f $res.DeploymentID)
            $out.Created += $index
            if (-not $res.AuditLogged) {
                $out.Checks[$index] = $text + ' (audit write failed)'
                $out.Failure = @{ Index = $index; Error = [string]$res.AuditError; Created = $true }
                break
            }
            $out.Checks[$index] = $text
        }
        elseif ($res.Cancelled) {
            $out.Cancelled = $true
            $out.Checks[$index] = [string]$res.Error
            break
        }
        else {
            $out.Checks[$index] = ('Failed: {0}' -f $res.Error)
            $out.Failure = @{ Index = $index; Error = $res.Error; Created = $false }
            break
        }
    }
    return $out
}

function Invoke-DhRingRunHeld {
    <#
    .SYNOPSIS
        Starts a run with held rings: writes the run file, creates ring 1 and saves its state.
    .OUTPUTS
        Title, Message and Icon of the dialog that the window shows, Status (status bar text) and RowCheck (text of
        the ring 1 row).
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The window confirms the ring run before this function runs.')]
    param(
        $State,
        [Parameter(Mandatory)][hashtable]$Validated,
        [Parameter(Mandatory)][string]$RunId,
        [Parameter(Mandatory)][string]$AuditLogPath,
        [Parameter(Mandatory)][string]$RunFolder
    )
    $out = @{ Title = ''; Message = ''; Icon = 'Info'; Status = ''; RowCheck = $null; Cancelled = $false; RunPath = '' }
    Set-DhWorkResult -State $State -Result $out
    if (Test-SuiteWorkCancel -State $State) {
        $out.Cancelled = $true; $out.Title = 'Ring Run Cancelled'; $out.Message = 'Cancelled. Nothing was created and no run file was written.'; $out.Status = 'Ring run cancelled. Nothing was created.'
        return $out
    }
    $identity = Get-RingObjectIdentity -Type $Validated.Type -TargetObject $Validated.Object -ProgramName $Validated.ProgramName
    $run = New-RingRun -PlanName $Validated.Plan.Name -Object $identity -Rings @($Validated.Rows) -RunId $RunId -TimeBasedOn $Validated.Plan.TimeBasedOn
    $fileName = Get-RingRunFileName -PlanName $Validated.Plan.Name -ObjectKey $identity.ID -Stamp (Get-Date)

    # The file exists before ring 1 is created, so a crash after the create
    # still leaves a run that Promote can find.
    try { $path = New-RingRunFile -Run $run -Folder $RunFolder -FileName $fileName }
    catch {
        $out.Title = 'Ring Run Not Started'; $out.Icon = 'Error'
        $out.Message = ("The run file could not be written: {0}`n`nNothing was created." -f (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'See the log file.'))
        return $out
    }
    $out.RunPath = $path
    Add-SuiteWorkItem -State $State -Item ('Run file written: {0}' -f $path)

    $lock = $null
    try {
        $lock = Enter-RingRunLock -Path $path
        # The file was visible before this lock: another session can have promoted ring 1 in between. Read it again and
        # stop when ring 1 is no longer held, so that this start does not overwrite the newer state.
        $onDisk = Read-RingRun -Path $path
        $diskRing1 = Get-RingRunRing -Run $onDisk -RingIndex 1
        if ($null -eq $diskRing1 -or [string]$diskRing1.Status -ne 'Held') {
            $diskStatus = if ($diskRing1) { [string]$diskRing1.Status } else { 'missing' }
            $out.Title = 'Ring Run Not Started'; $out.Icon = 'Warn'
            $out.Message = ("Another session changed ring 1 of this run before it started (ring 1 is {0}). This start created nothing.`n`nRefresh Open Runs to see the run." -f $diskStatus)
            $out.Status = 'Ring run not started. Another session changed ring 1.'
            return $out
        }
        $run = $onDisk
        $ring1 = Get-RingRunRing -Run $run -RingIndex 1
        [void](Set-RingRunRingStatus -Run $run -RingIndex 1 -Status Creating)
        try { Save-RingRun -Run $run -Path $path }
        catch {
            $out.Title = 'Ring Run Not Started'; $out.Icon = 'Error'
            $out.Message = ("The run could not record its create intent: {0}`n`nNothing was created." -f (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'See the log file.'))
            return $out
        }
        $res = Invoke-DhRingStep -State $State -Validated $Validated -Ring $ring1 -Collection $Validated.Collections[1] -RunId $RunId -AuditLogPath $AuditLogPath
        if (-not $res.Success) {
            [void](Set-RingRunRingStatus -Run $run -RingIndex 1 -Status Held)
            $rolledBack = $true
            try { Save-RingRun -Run $run -Path $path }
            catch {
                $rolledBack = $false
                Add-SuiteWorkItem -State $State -Item ("Ring 1 remains Creating until live reconciliation can confirm no deployment exists: {0}" -f (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'See the log file.'))
            }
            if ($res.Cancelled) {
                $out.Cancelled = $true; $out.Title = 'Ring Run Cancelled'; $out.Icon = 'Warn'
                $out.RowCheck = [string]$res.Error
                $out.Message = if ($rolledBack) { ("Ring 1: {0}`n`nThe run file was written. The run stays open with every ring held. Use Promote in Open Runs to create ring 1." -f $res.Error) }
                else { ("Ring 1: {0}`n`nThe run file could not be updated, so ring 1 is still saved as Creating. Refresh Open Runs to reconcile it. Promote does not accept a Creating ring until then." -f $res.Error) }
                $out.Status = 'Ring run cancelled. Ring 1 was not created.'
                return $out
            }
            $out.RowCheck = ('Failed: {0}' -f $res.Error)
            $out.Title = 'Ring 1 Failed'; $out.Icon = 'Error'
            $out.Message = if ($rolledBack) { ("{0}`n`nThe run stays open." -f $res.Error) }
            else { ("{0}`n`nThe run file could not be updated, so ring 1 is still saved as Creating. Refresh Open Runs after the create recovery wait." -f $res.Error) }
            return $out
        }
        $out.RowCheck = ('Created: {0}' -f $res.DeploymentID)
        [void](Set-RingRunRingStatus -Run $run -RingIndex 1 -Status Created -DeploymentID (Get-DhRingRecordedId -Result $res) -AssignmentID $res.DeploymentID)
        try { Save-RingRun -Run $run -Path $path }
        catch {
            $out.Title = 'Run File Not Updated'; $out.Icon = 'Warn'
            $out.Message = ("Ring 1 was created (DeploymentID {0}), but the run file could not be updated: {1}`n`nThe saved run marks ring 1 Creating. Refresh Open Runs to reconcile and adopt the deployment; do not retry it manually." -f $res.DeploymentID, (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'See the log file.'))
            return $out
        }
        $out.Status = 'Ring 1 created; later rings held.'
        $out.Title = 'Ring Deployment'
        $out.Message = ("Ring 1 created (DeploymentID {0}). {1} later ring(s) are held.`n`nUse Promote in Open Runs after you check ring 1." -f $res.DeploymentID, (@($Validated.Rows).Count - 1))
        if (Test-SuiteWorkCancel -State $State) { $out.Message += "`n`nCancel was selected after the create of ring 1 started, so ring 1 exists." }
        if (-not $res.AuditLogged) { $out.Message += ("`n`nThe deployment exists, but its audit record failed: {0}" -f $res.AuditError) }
        $out.Icon = $(if ($res.AuditLogged) { 'Info' } else { 'Warn' })
        return $out
    }
    catch {
        $out.Title = 'Ring Deployment'; $out.Icon = 'Error'
        $out.Message = (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The ring deployment failed. See the log file.')
        return $out
    }
    finally {
        Exit-RingRunLock -LockPath $lock
    }
}

function Get-DhRingPromotePlan {
    <#
    .SYNOPSIS
        The read part of a promote, under the run lock of the caller: reads the run again, the counts of the ring
        before, and the checks of the ring. Changes nothing on the site and writes no file.
    .OUTPUTS
        Refused (Message, Icon) or Run, Ring, Collection, Object, Shift and Warnings.
    #>
    param(
        $State,
        [Parameter(Mandatory)][string]$RunPath,
        [Parameter(Mandatory)][int]$RingIndex
    )
    Set-DhWorkProgress -State $State -Text ('Checking ring {0}...' -f $RingIndex)
    # Re-read under the lock: another operator may have promoted or
    # reconciled this run after the grid was drawn.
    $run = Read-RingRun -Path $RunPath
    $check = Test-RingRunPromotable -Run $run -RingIndex $RingIndex
    if (-not $check.Ok) { return @{ Refused = @{ Message = [string]$check.Reason; Icon = 'Warn' } } }
    $ring = Get-RingRunRing -Run $run -RingIndex $RingIndex

    if ($RingIndex -gt 1) {
        $prev = Get-RingRunRing -Run $run -RingIndex ($RingIndex - 1)
        $prevSummary = Get-RingLiveSummary -Ring $prev -ObjectType $run.Object.Type
        $t = Test-RingThreshold -Summary $prevSummary -ThresholdPercent $prev.SuccessThresholdPercent
        if (-not $t.Met) { return @{ Refused = @{ Message = ('{0}: {1}' -f (Get-RingLabel -Ring $prev), $t.Reason); Icon = 'Warn' } } }
    }

    $pre = Test-RingPreflight -Type $run.Object.Type -ObjectName $run.Object.Name -ProgramName $run.Object.ProgramName `
        -Rings @($ring) -ExpectedObjectId $run.Object.ID
    if (-not $pre.Ok) {
        $why = if ($pre.ObjectMessage) { $pre.ObjectMessage } else { $pre.Rings[0].Message }
        return @{ Refused = @{ Message = ('{0}: {1}' -f (Get-RingLabel -Ring $ring), $why); Icon = 'Error' } }
    }

    $now = Get-RingNow -TimeBasedOn ([string]$run.TimeBasedOn)
    $shift = Get-RingPromoteShift -Ring $ring -Now $now
    if ($shift -gt 0) { [void](Move-RingRunSchedule -Run $run -FromIndex $RingIndex -Minutes $shift) }
    $exp = Test-RingExpansion -Rings @($ring) -Now $now
    if (@($exp.Errors).Count -gt 0) { return @{ Refused = @{ Message = ''; Errors = @($exp.Errors); Icon = 'Error' } } }
    return @{ Refused = $null; Run = $run; Ring = $ring; Collection = $pre.Rings[0].Collection; Object = $pre.Object; Shift = $shift; Warnings = @($exp.Warnings) }
}

function Invoke-DhRingPromoteCreate {
    <#
    .SYNOPSIS
        The write part of a confirmed promote, under the run lock of the caller: records the create intent, creates
        the ring and saves its state. Cancel before the create leaves the ring held.
    .OUTPUTS
        Title, Message and Icon of the dialog that the window shows ('' when no dialog is due), Status, Created.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The window confirms the promote before this function runs.')]
    param(
        $State,
        [Parameter(Mandatory)][hashtable]$Plan,
        [Parameter(Mandatory)][string]$RunPath,
        [Parameter(Mandatory)][int]$RingIndex,
        [Parameter(Mandatory)][string]$AuditLogPath
    )
    $run = $Plan.Run
    $ring = $Plan.Ring
    $out = @{ Title = ''; Message = ''; Icon = 'Info'; Status = ''; Created = $false; Cancelled = $false }
    Set-DhWorkResult -State $State -Result $out
    if (Test-SuiteWorkCancel -State $State) {
        $out.Cancelled = $true; $out.Title = 'Promote Cancelled'; $out.Message = 'Cancelled. Nothing was created and the run file is unchanged.'; $out.Status = 'Promote cancelled. Nothing was created.'
        return $out
    }
    $validated = @{
        Type        = [string]$run.Object.Type
        Name        = [string]$run.Object.Name
        ProgramName = [string]$run.Object.ProgramName
        Object      = $Plan.Object
        Plan        = [PSCustomObject]@{ Name = [string]$run.PlanName; TimeBasedOn = [string]$run.TimeBasedOn }
    }
    [void](Set-RingRunRingStatus -Run $run -RingIndex $RingIndex -Status Creating)
    try { Save-RingRun -Run $run -Path $RunPath }
    catch {
        $out.Title = 'Promote Not Started'; $out.Icon = 'Error'
        $out.Message = ("The run could not record its create intent: {0}`n`nNothing was created." -f (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'See the log file.'))
        return $out
    }
    $res = Invoke-DhRingStep -State $State -Validated $validated -Ring $ring -Collection $Plan.Collection -RunId ([string]$run.RunId) -AuditLogPath $AuditLogPath
    if (-not $res.Success) {
        [void](Set-RingRunRingStatus -Run $run -RingIndex $RingIndex -Status Held)
        $rolledBack = $true
        try { Save-RingRun -Run $run -Path $RunPath }
        catch {
            $rolledBack = $false
            Add-SuiteWorkItem -State $State -Item ("Ring {0} remains Creating until live reconciliation can confirm no deployment exists: {1}" -f $RingIndex, (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'See the log file.'))
        }
        if ($res.Cancelled) {
            $out.Cancelled = $true; $out.Title = 'Promote Cancelled'; $out.Icon = 'Warn'
            $out.Message = if ($rolledBack) { ("Ring {0}: {1}`n`nThe ring stays held." -f $RingIndex, $res.Error) }
            else { ("Ring {0}: {1}`n`nThe run file could not be updated, so the ring is still saved as Creating. Refresh Open Runs to reconcile it before you promote it again." -f $RingIndex, $res.Error) }
            $out.Status = ('Promote cancelled. Ring {0} was not created.' -f $RingIndex)
            return $out
        }
        $out.Title = 'Promote Failed'; $out.Icon = 'Error'
        $out.Message = if ($rolledBack) { ("{0}`n`nThe ring stays held." -f $res.Error) }
        else { ("{0}`n`nThe run file could not be updated, so the ring is still saved as Creating. Refresh Open Runs after the create recovery wait." -f $res.Error) }
        return $out
    }
    $out.Created = $true
    [void](Set-RingRunRingStatus -Run $run -RingIndex $RingIndex -Status Created -DeploymentID (Get-DhRingRecordedId -Result $res) -AssignmentID $res.DeploymentID)
    try { Save-RingRun -Run $run -Path $RunPath }
    catch {
        $out.Title = 'Run File Not Updated'; $out.Icon = 'Warn'
        $out.Message = ("Ring {0} was created (DeploymentID {1}), but the run file could not be updated: {2}`n`nThe saved run marks this ring Creating. Refresh Open Runs to reconcile and adopt the deployment; do not retry it manually." -f $RingIndex, $res.DeploymentID, (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'See the log file.'))
        return $out
    }
    $out.Status = ('Ring {0} created.' -f $RingIndex)
    Add-SuiteWorkItem -State $State -Item ('Promote: ring {0} of {1} created.' -f $RingIndex, (Split-Path -Path $RunPath -Leaf))
    if (Test-SuiteWorkCancel -State $State) {
        $out.Title = 'Promote'; $out.Message = ('Cancel was selected after the create of ring {0} started, so the ring exists.' -f $RingIndex)
    }
    if (-not $res.AuditLogged) {
        $auditMessage = ("Ring {0} exists, but its audit record failed: {1}" -f $RingIndex, $res.AuditError)
        Add-SuiteWorkItem -State $State -Item $auditMessage
        $out.Status = 'Ring created; audit write failed.'
        $out.Title = 'Audit Log Write Failed'; $out.Message = $auditMessage; $out.Icon = 'Warn'
    }
    return $out
}

function Get-DhRingRunState {
    <#
    .SYNOPSIS
        Reads every run file of a folder. -Live reads counts from the site, reconciles deleted deployments, and
        closes finished runs. Cancel stops before the next run file; the other runs are then read without the site.
    .OUTPUTS
        One entry per run that stays in the list: Name, FullName, Run ($null when unreadable), Note, Summaries,
        RecoveryNotes, Live.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes only run-state files of this tool; the site is read, not changed.')]
    param(
        $State,
        [Parameter(Mandatory)][string]$RunFolder,
        [switch]$Closed,
        [switch]$Live
    )
    $entries = New-Object System.Collections.Generic.List[object]
    Set-DhWorkResult -State $State -Result $entries
    $files = @(Get-RingRunFile -Path $RunFolder -Closed:$Closed)
    $skipped = 0
    $n = 0
    foreach ($f in $files) {
        $n++
        $run = $null
        $runNote = ''
        $summaries = @{}
        $recoveryNotes = @{}
        $rec = $null
        $readLive = [bool]$Live
        if ($readLive -and (Test-SuiteWorkCancel -State $State)) { $readLive = $false; $skipped++ }
        if ($readLive) {
            Set-DhWorkProgress -State $State -Text ('Reading run {0} of {1} from the site...' -f $n, $files.Count)
            $lock = $null
            try {
                $lock = Enter-RingRunLock -Path $f.FullName
                $run = Read-RingRun -Path $f.FullName
                foreach ($r in @($run.Rings | Where-Object { $_.Status -eq 'Created' })) {
                    $summaries[[int]$r.Index] = Get-RingLiveSummary -Ring $r -ObjectType $run.Object.Type
                }
                $creatingCandidates = @{}
                foreach ($r in @($run.Rings | Where-Object { $_.Status -eq 'Creating' })) {
                    $pre = Test-RingPreflight -Type $run.Object.Type -ObjectName $run.Object.Name -ProgramName $run.Object.ProgramName `
                        -Rings @($r) -ExpectedObjectId $run.Object.ID -SkipContentCheck
                    $ringCheck = $pre.Rings[0]
                    $checkFailed = -not $ringCheck.Collection -or -not $ringCheck.CollectionSafe -or
                        -not [string]::IsNullOrWhiteSpace([string]$pre.ObjectMessage) -or
                        -not [string]::IsNullOrWhiteSpace([string]$ringCheck.DuplicateCheckError)
                    $creatingCandidates[[int]$r.Index] = @{
                        CheckFailed = $checkFailed
                        Error = if ($checkFailed) {
                            if ($pre.ObjectMessage) { [string]$pre.ObjectMessage }
                            elseif (-not $ringCheck.Collection) { [string]$ringCheck.Message }
                            elseif (-not $ringCheck.CollectionSafe) { [string]$ringCheck.Message }
                            else { [string]$ringCheck.DuplicateCheckError }
                        } else { '' }
                        Deployments = @($ringCheck.ExistingDeployments)
                    }
                }
                $rec = Update-RingRunReconcile -Run $run -Summaries $summaries -CreatingCandidates $creatingCandidates
                $recoveryNotes = $rec.RecoveryNotes
                foreach ($i in $rec.Recovered) { Add-SuiteWorkItem -State $State -Item ('Reconcile: {0} ring {1} deployment adopted into the run.' -f $f.Name, $i) }
                foreach ($i in $rec.Reset)     { Add-SuiteWorkItem -State $State -Item ('Reconcile: {0} ring {1} had no matching deployment and returned to Held.' -f $f.Name, $i) }
                foreach ($i in $rec.Removed)   { Add-SuiteWorkItem -State $State -Item ('Reconcile: {0} ring {1} deployment is gone from the site; marked Removed.' -f $f.Name, $i) }
                foreach ($i in $rec.Corrected) { Add-SuiteWorkItem -State $State -Item ('Reconcile: {0} ring {1} deployment ID corrected.' -f $f.Name, $i) }
                foreach ($i in $rec.Recovered) {
                    $recoveredRing = Get-RingRunRing -Run $run -RingIndex ([int]$i)
                    $summaries[[int]$i] = Get-RingLiveSummary -Ring $recoveredRing -ObjectType $run.Object.Type
                }
                if ($rec.Changed) { Save-RingRun -Run $run -Path $f.FullName }
                if ($rec.Finished) {
                    $dest = Close-RingRun -Run $run -Path $f.FullName
                    Add-SuiteWorkItem -State $State -Item ('Reconcile: run finished and moved to {0}.' -f $dest)
                    continue
                }
            }
            catch {
                $runNote = (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The run state could not be saved. See the log file.')
                if ($rec) {
                    foreach ($i in $rec.Recovered) {
                        $recoveryNotes[[int]$i] = ("A matching deployment was found, but the recovered run state could not be saved: {0}" -f $runNote)
                    }
                    foreach ($i in $rec.Reset) {
                        $recoveryNotes[[int]$i] = ("No matching deployment was found, but the reset to Held could not be saved: {0}" -f $runNote)
                    }
                }
                try { $run = Read-RingRun -Path $f.FullName } catch { $run = $null }
            }
            finally {
                Exit-RingRunLock -LockPath $lock
            }
        }
        else {
            try { $run = Read-RingRun -Path $f.FullName } catch { $runNote = (Get-UserErrorText -ErrorRecord $_ -LogDetail -Fallback 'The run file could not be read. See the log file.') }
        }
        $entries.Add([PSCustomObject]@{ Name = $f.Name; FullName = $f.FullName; Run = $run; Note = $runNote; Summaries = $summaries; RecoveryNotes = $recoveryNotes; Live = $readLive })
    }
    if ($skipped -gt 0) { Add-SuiteWorkItem -State $State -Item ('Refresh cancelled: {0} run(s) were not reconciled with the site.' -f $skipped) }
    return , $entries.ToArray()
}

function Invoke-DhRolloutCheck {
    <#
    .SYNOPSIS
        Checks the items of a rollout plan against the site, one item at a time. Changes nothing on the site.
    #>
    param(
        $State,
        [Parameter(Mandatory)][array]$Items,
        [Parameter(Mandatory)][System.Collections.IDictionary]$Settings
    )
    $cache = @{}
    $okAll = $true
    $testOk = $true
    $n = 0
    foreach ($it in $Items) {
        if (Test-SuiteWorkCancel -State $State) { throw (New-Object System.OperationCanceledException('The check was cancelled.')) }
        $n++
        Set-DhWorkProgress -State $State -Text ('Checking item {0} of {1}...' -f $n, $Items.Count)
        $r = Test-RolloutPlanOnSite -Items @($it) -Settings $Settings -Cache $cache
        if (-not $r.Ok) { $okAll = $false; if ($it.Stage -eq 'Test') { $testOk = $false } }
    }
    $out = @{ Ok = $okAll; TestOk = $testOk }
    Set-DhWorkResult -State $State -Result $out
    return $out
}

function Update-RolloutItemResult {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates a plan item in memory.')]
    param([Parameter(Mandatory)]$Item, [Parameter(Mandatory)][hashtable]$Result, [switch]$DryRun)
    if ($Result.CollectionId) { $Item.CollectionId = [string]$Result.CollectionId }
    if ($DryRun) { $Item.Message = [string]$Result.Error; return }
    if ($Result.Success) {
        $Item.Status = 'Done'
        $Item.DeploymentId = [string]$Result.DeploymentId
        $Item.Exists = $true
        $Item.Message = $(if ($Result.Created) { ('Collection {0} created; deployment {1}.' -f $Item.CollectionId, $Item.DeploymentId) } else { ('Deployment {0} created.' -f $Item.DeploymentId) })
        if ($Result.Error) { $Item.Message += ' ' + $Result.Error }
    }
    else {
        $Item.Status = 'Failed'
        $Item.Message = [string]$Result.Error
        if ($Result.Created) { $Item.Exists = $true }
    }
}

function Invoke-DhRolloutStage {
    <#
    .SYNOPSIS
        Runs the items of a stage in order and saves the run file after each one. A failed item stops the stage.
        Cancel stops before the next item: an item that started (its collection and its deployment) finishes, so no
        item is left half done. The items that did not run keep their status.
    .OUTPUTS
        Done, Total, Cancelled, NotRun (item indexes), Current (the item that was in work when the work ended
        without a result), RunFileFailed.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The window confirms the run plan before this function runs.')]
    param(
        $State,
        [Parameter(Mandatory)][array]$Items,
        [Parameter(Mandatory)][System.Collections.IDictionary]$Settings,
        [Parameter(Mandatory)]$Schedule,
        [Parameter(Mandatory)][string]$RunId,
        [Parameter(Mandatory)][string]$AuditLogPath,
        [Parameter(Mandatory)][string]$RunFolder,
        [bool]$DryRun,
        $Run
    )
    $out = @{ Done = 0; Total = $Items.Count; Cancelled = $false; NotRun = @(); Current = 0; RunFileFailed = $false }
    Set-DhWorkResult -State $State -Result $out
    for ($i = 0; $i -lt $Items.Count; $i++) {
        $it = $Items[$i]
        if (Test-SuiteWorkCancel -State $State) {
            $out.Cancelled = $true
            $out.NotRun = @($Items | Select-Object -Skip $i | ForEach-Object { [int]$_.Index })
            break
        }
        Set-DhWorkProgress -State $State -Text ('Running item {0}: {1}. Cancel stops after this item.' -f $it.Index, $it.CollectionName)
        $out.Current = [int]$it.Index
        $res = Invoke-RolloutItem -Item $it -Settings $Settings -Schedule $Schedule -RunId $RunId -AuditLogPath $AuditLogPath -DryRun:$DryRun
        Update-RolloutItemResult -Item $it -Result $res -DryRun:$DryRun
        $out.Current = 0
        if (-not $DryRun -and $Run) {
            try { [void](Save-RolloutRun -Folder $RunFolder -Run $Run) }
            catch { $out.RunFileFailed = $true; Add-SuiteWorkItem -State $State -Item 'The run file could not be written.' }
        }
        if ($res.Success) {
            $out.Done++
            Add-SuiteWorkItem -State $State -Item ('Item {0} {1}: {2}' -f $it.Index, $(if ($DryRun) { 'dry run' } else { 'done' }), $(if ($it.Message) { $it.Message } else { $it.CollectionName }))
        }
        else {
            Add-SuiteWorkItem -State $State -Item ('Item {0} failed: {1}' -f $it.Index, $res.Error)
            break
        }
        if ($out.RunFileFailed) {
            # The next item would create objects that the run file cannot record. Stop here and name what did not run.
            $out.NotRun = @($Items | Select-Object -Skip ($i + 1) | ForEach-Object { [int]$_.Index })
            if ($out.NotRun.Count -gt 0) {
                Add-SuiteWorkItem -State $State -Item ('The stage stopped because the run file cannot be written. Item(s) {0} did not run. Fix the run folder, then run the step again.' -f ($out.NotRun -join ', '))
            }
            break
        }
    }
    return $out
}

function Get-DhRolloutSoftwareName {
    <#
    .SYNOPSIS
        Reads the software name suggestion of each application. Changes nothing. Cancel stops before the next one.
    #>
    param($State, [Parameter(Mandatory)][string[]]$Application)
    $out = @{}
    foreach ($name in $Application) {
        if (Test-SuiteWorkCancel -State $State) { break }
        Set-DhWorkProgress -State $State -Text ('Looking up {0}...' -f $name)
        $code = Get-RolloutApplicationProductCode -ApplicationName $name
        $out[$name] = Get-RolloutSoftwareNameSuggestion -ApplicationName $name -ProductCode $code
    }
    Set-DhWorkResult -State $State -Result $out
    return $out
}
