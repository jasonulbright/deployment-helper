#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }

<#
.SYNOPSIS
    Pester 5 tests for DeploymentHelperCommon module.

.DESCRIPTION
    Unit tests with mocked ConfigurationManager cmdlets.
    Run: Invoke-Pester -Path .\Tests\DeploymentHelperCommon.Tests.ps1 -Output Detailed
#>

BeforeAll {
    # Stub CM cmdlets so Pester can mock them without the CM console installed.
    # These do nothing by default -- each test overrides them via Mock.
    $cmStubs = @(
        'Get-CMSite', 'Get-CMApplication', 'Get-CMCollection',
        'Get-CMPackage', 'Get-CMTaskSequence',
        'Get-CMSoftwareUpdateGroup', 'Get-CMDistributionStatus',
        'Get-CMDistributionPointGroup', 'Get-CMDeployment',
        'Get-CMApplicationDeployment',
        'Start-CMContentDistribution',
        'New-CMApplicationDeployment', 'New-CMSoftwareUpdateDeployment'
    )
    foreach ($name in $cmStubs) {
        if (-not (Get-Command $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path "function:global:$name" -Value { }
        }
    }

    . (Join-Path $PSScriptRoot 'CMStubs.ps1')
    Set-CMTestStub -Name 'Get-CMCollection', 'Invoke-CMWmiQuery', 'New-CMPackageDeployment', 'New-CMTaskSequenceDeployment', 'New-CMSchedule',
        'Get-CMApplication', 'Get-CMPackage', 'Get-CMTaskSequence', 'Get-CMSoftwareUpdateGroup',
        'Get-CMApplicationDeployment', 'Get-CMPackageDeployment', 'Get-CMTaskSequenceDeployment', 'Get-CMUpdateGroupDeployment'

    $modulePath = Join-Path $PSScriptRoot '..\Module\DeploymentHelperCommon.psd1'
    Import-Module $modulePath -Force

    # Temp paths for test artifacts
    $script:TestLogPath = Join-Path $TestDrive 'test.log'
    $script:TestDeployLogPath = Join-Path $TestDrive 'deployment-log.jsonl'
    $script:TestTemplatePath = Join-Path $TestDrive 'Templates'
    New-Item -ItemType Directory -Path $script:TestTemplatePath -Force | Out-Null
}

Describe 'Initialize-Logging' {
    It 'Creates log file with header' {
        Initialize-Logging -LogPath $script:TestLogPath
        $script:TestLogPath | Should -Exist
        $content = Get-Content -LiteralPath $script:TestLogPath -Raw
        $content | Should -Match 'Log initialized'
    }

    It 'Creates parent directory if missing' {
        $nestedPath = Join-Path $TestDrive 'sub\dir\test.log'
        Initialize-Logging -LogPath $nestedPath
        $nestedPath | Should -Exist
    }
}

Describe 'Write-Log' {
    BeforeAll {
        Initialize-Logging -LogPath $script:TestLogPath
    }

    It 'Writes INFO message to log file' {
        Write-Log 'Test info message' -Quiet
        $content = Get-Content -LiteralPath $script:TestLogPath -Raw
        $content | Should -Match 'INFO.*Test info message'
    }

    It 'Writes WARN message to log file' {
        Write-Log 'Test warning' -Level WARN -Quiet
        $content = Get-Content -LiteralPath $script:TestLogPath -Raw
        $content | Should -Match 'WARN.*Test warning'
    }

    It 'Writes ERROR message to log file' {
        Write-Log 'Test error' -Level ERROR -Quiet
        $content = Get-Content -LiteralPath $script:TestLogPath -Raw
        $content | Should -Match 'ERROR.*Test error'
    }

    It 'Accepts empty string message' {
        { Write-Log '' -Quiet } | Should -Not -Throw
    }
}

# Connect-CMSite lives in the vendored SuiteCommon module now, so the mocks
# target that module's scope.
Describe 'Connect-CMSite' {
    BeforeAll {
        Mock Import-Module { } -ModuleName SuiteCommon -ParameterFilter { $Name -like '*ConfigurationManager*' }
        Mock Get-Module { $null } -ModuleName SuiteCommon -ParameterFilter { $Name -eq 'ConfigurationManager' }
        Mock Get-PSDrive { $null } -ModuleName SuiteCommon -ParameterFilter { $PSProvider -eq 'CMSite' }
        Mock New-PSDrive { [PSCustomObject]@{ Name = 'MCM' } } -ModuleName SuiteCommon
        Mock Set-Location { } -ModuleName SuiteCommon
        Mock Get-CMSite { [PSCustomObject]@{ SiteCode = 'MCM'; SiteName = 'Test Site' } } -ModuleName SuiteCommon
    }

    It 'Returns true on successful connection' {
        $cmBin = Join-Path $TestDrive 'AdminConsole\bin'
        New-Item -ItemType Directory -Path $cmBin -Force | Out-Null
        $env:SMS_ADMIN_UI_PATH = $cmBin
        Set-Content -Path (Join-Path $TestDrive 'AdminConsole\ConfigurationManager.psd1') -Value '@{ ModuleVersion = "1.0" }'

        $result = Connect-CMSite -SiteCode 'MCM' -SMSProvider 'sms.example.com'
        $result | Should -BeTrue
    }

    It 'Returns false when CM module not found' {
        # Clearing SMS_ADMIN_UI_PATH is not enough on a workstation with a
        # real console install: SuiteCommon's resolver falls through to the
        # known install paths. Mock the resolver to simulate no console.
        Mock Resolve-ConfigurationManagerModulePath { $null } -ModuleName SuiteCommon
        $savedPath = $env:SMS_ADMIN_UI_PATH
        $env:SMS_ADMIN_UI_PATH = $null
        $result = Connect-CMSite -SiteCode 'MCM' -SMSProvider 'sms.example.com'
        $result | Should -BeFalse
        $env:SMS_ADMIN_UI_PATH = $savedPath
    }
}

Describe 'Test-CMConnection' {
    It 'Returns false when not connected' {
        Disconnect-CMSite
        $result = Test-CMConnection
        $result | Should -BeFalse
    }
}

Describe 'Test-ApplicationExists' {
    Context 'Application found' {
        BeforeAll {
            Mock Get-CMApplication -ModuleName DeploymentHelperCommon {
                [PSCustomObject]@{
                    LocalizedDisplayName = '7-Zip'
                    SoftwareVersion      = '24.09'
                    PackageID            = 'MCM00001'
                }
            }
        }

        It 'Returns application object when found' {
            $result = Test-ApplicationExists -ApplicationName '7-Zip'
            $result | Should -Not -BeNullOrEmpty
            $result.LocalizedDisplayName | Should -Be '7-Zip'
            $result.SoftwareVersion | Should -Be '24.09'
        }
    }

    Context 'Application not found' {
        BeforeAll {
            Mock Get-CMApplication -ModuleName DeploymentHelperCommon { $null }
        }

        It 'Returns null when not found' {
            $result = Test-ApplicationExists -ApplicationName 'NonExistent'
            $result | Should -BeNullOrEmpty
        }
    }

    Context 'CM cmdlet throws' {
        BeforeAll {
            Mock Get-CMApplication -ModuleName DeploymentHelperCommon { throw 'Connection error' }
        }

        It 'Returns null on error' {
            $result = Test-ApplicationExists -ApplicationName 'Broken'
            $result | Should -BeNullOrEmpty
        }
    }
}

Describe 'Search-CMApplicationByName' {
    Context 'Results found' {
        BeforeAll {
            Mock Get-CMApplication -ModuleName DeploymentHelperCommon {
                @(
                    [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; SoftwareVersion = '24.09'; PackageID = 'MCM00001'; DateLastModified = (Get-Date) },
                    [PSCustomObject]@{ LocalizedDisplayName = '7-Zip (x86)'; SoftwareVersion = '24.09'; PackageID = 'MCM00002'; DateLastModified = (Get-Date) }
                )
            }
        }

        It 'Returns matching applications' {
            $results = Search-CMApplicationByName -SearchText '7-Zip'
            @($results).Count | Should -Be 2
        }
    }

    Context 'No results' {
        BeforeAll {
            Mock Get-CMApplication -ModuleName DeploymentHelperCommon { @() }
        }

        It 'Returns empty array' {
            $results = Search-CMApplicationByName -SearchText 'XYZZY'
            @($results).Count | Should -Be 0
        }
    }
}

Describe 'Search-CMCollectionByName' {
    Context 'Results found' {
        BeforeAll {
            Mock Get-CMCollection -ModuleName DeploymentHelperCommon {
                @(
                    [PSCustomObject]@{ Name = 'Pilot Workstations'; CollectionID = 'MCM00010'; MemberCount = 5; LastRefreshTime = (Get-Date) },
                    [PSCustomObject]@{ Name = 'Pilot Servers'; CollectionID = 'MCM00011'; MemberCount = 2; LastRefreshTime = (Get-Date) }
                )
            }
        }

        It 'Returns matching device collections' {
            $results = Search-CMCollectionByName -SearchText 'Pilot'
            @($results).Count | Should -Be 2
        }
    }
}

Describe 'Get-CMBrowseList' {
    Context 'Applications' {
        BeforeAll {
            Mock Get-CMApplication -ModuleName DeploymentHelperCommon {
                @(
                    [PSCustomObject]@{ LocalizedDisplayName = 'Zulu'; SoftwareVersion = '1'; PackageID = 'MCM00002'; DateLastModified = (Get-Date); CI_ID = 9 },
                    [PSCustomObject]@{ LocalizedDisplayName = 'Alpha'; SoftwareVersion = '2'; PackageID = 'MCM00001'; DateLastModified = (Get-Date); CI_ID = 8 }
                )
            }
        }

        It 'Loads every application in one read, sorted by name, with only the browse columns' {
            $rows = Get-CMBrowseList -Type Apps
            Should -Invoke Get-CMApplication -ModuleName DeploymentHelperCommon -Times 1 -Exactly
            @($rows).Count | Should -Be 2
            $rows[0].LocalizedDisplayName | Should -Be 'Alpha'
            @($rows[0].PSObject.Properties.Name) | Should -Be @('LocalizedDisplayName', 'SoftwareVersion', 'CI_ID', 'DateLastModified')
            $rows[0].CI_ID | Should -Be 8
        }

        # @() around the call wraps the returned array a second time; the
        # browse dialog then shows one row of array properties.
        It 'Returns the rows as one array object that callers assign without @()' {
            @(Get-CMBrowseList -Type Apps).Count | Should -Be 1
            $entry = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\start-deploymenthelper.ps1') -Raw
            $entry | Should -Not -Match '@\(\s*Get-CMBrowseList'
        }
    }

    Context 'Packages, task sequences, update groups' {
        BeforeAll {
            Mock Get-CMPackage -ModuleName DeploymentHelperCommon {
                @([PSCustomObject]@{ Name = 'Pkg'; PackageID = 'MCM00010'; Manufacturer = 'M'; Version = '1' })
            }
            Mock Get-CMTaskSequence -ModuleName DeploymentHelperCommon {
                @([PSCustomObject]@{ Name = 'TS'; PackageID = 'MCM00020'; BootImageID = 'MCM00021'; Description = 'd' })
            }
            Mock Get-CMSoftwareUpdateGroup -ModuleName DeploymentHelperCommon {
                @([PSCustomObject]@{ LocalizedDisplayName = 'SUG'; NumberOfUpdates = 3; NumberOfExpiredUpdates = 0; DateCreated = (Get-Date) })
            }
        }

        It 'Returns package rows' {
            $rows = Get-CMBrowseList -Type Packages
            @($rows).Count | Should -Be 1
            $rows[0].PackageID | Should -Be 'MCM00010'
        }

        It 'Returns task sequence rows' {
            $rows = Get-CMBrowseList -Type TaskSequences
            $rows[0].Name | Should -Be 'TS'
            @($rows[0].PSObject.Properties.Name) | Should -Be @('Name', 'PackageID', 'Description')
        }

        It 'Returns software update group rows' {
            $rows = Get-CMBrowseList -Type SUG
            $rows[0].LocalizedDisplayName | Should -Be 'SUG'
        }
    }

    Context 'Collections' {
        BeforeAll {
            Mock Invoke-CMWmiQuery -ModuleName DeploymentHelperCommon {
                @(
                    [PSCustomObject]@{ Name = 'All Systems'; CollectionID = 'SMS00001'; MemberCount = 100; LastRefreshTime = (Get-Date); IsBuiltIn = $true },
                    [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00010'; MemberCount = 5; LastRefreshTime = (Get-Date) }
                )
            }
        }

        It 'Requests device collections only, with one SELECT of plain columns, and marks built-in rows' {
            $rows = Get-CMBrowseList -Type Collections
            Should -Invoke Invoke-CMWmiQuery -ModuleName DeploymentHelperCommon -Times 1 -Exactly -ParameterFilter { $Query -match '^SELECT CollectionID, Name, MemberCount, LastRefreshTime FROM SMS_Collection WHERE CollectionType = 2$' -and $Option -eq 'Fast' }
            @($rows).Count | Should -Be 2
            ($rows | Where-Object CollectionID -eq 'SMS00001').IsBuiltIn | Should -BeTrue
            ($rows | Where-Object CollectionID -eq 'MCM00010').IsBuiltIn | Should -BeFalse
        }
    }

    Context 'Empty site' {
        BeforeAll {
            Mock Get-CMPackage -ModuleName DeploymentHelperCommon { @() }
        }

        It 'Returns an empty array' {
            $rows = Get-CMBrowseList -Type Packages
            @($rows).Count | Should -Be 0
        }
    }
}

Describe 'Get-CMCollectionFolderInfo' {
    BeforeAll {
        Mock Get-CimInstance -ModuleName DeploymentHelperCommon -ParameterFilter { $ClassName -eq 'SMS_ObjectContainerNode' } {
            @(
                [PSCustomObject]@{ ContainerNodeID = 16777217; Name = 'Servers'; ParentContainerNodeID = 0 },
                [PSCustomObject]@{ ContainerNodeID = 16777218; Name = 'SQL'; ParentContainerNodeID = 16777217 }
            )
        }
        Mock Get-CimInstance -ModuleName DeploymentHelperCommon -ParameterFilter { $ClassName -eq 'SMS_ObjectContainerItem' } {
            @([PSCustomObject]@{ InstanceKey = 'MCM00010'; ContainerNodeID = 16777218 })
        }
    }

    It 'Reads folders and placements from the site namespace with two CIM reads' {
        $info = Get-CMCollectionFolderInfo -SMSProvider 'sccm.contoso.com' -SiteCode 'MCM'
        Should -Invoke Get-CimInstance -ModuleName DeploymentHelperCommon -Times 2 -Exactly -ParameterFilter {
            $ComputerName -eq 'sccm.contoso.com' -and $Namespace -eq 'root\sms\site_MCM' -and $Filter -eq 'ObjectType = 5000'
        }
        @($info.Folders).Count | Should -Be 2
        ($info.Folders | Where-Object Name -eq 'SQL').ParentID | Should -Be 16777217
        $info.FolderMap['MCM00010'] | Should -Be 16777218
    }
}

Describe 'Add-CollectionFolderId' {
    It 'Maps placed collections to their folder and the rest to the root' {
        $rows = @(
            [PSCustomObject]@{ Name = 'A'; CollectionID = 'MCM00010' },
            [PSCustomObject]@{ Name = 'B'; CollectionID = 'MCM00011' }
        )
        $out = Add-CollectionFolderId -Collections $rows -FolderMap @{ 'MCM00010' = 42 }
        ($out | Where-Object CollectionID -eq 'MCM00010').FolderID | Should -Be 42
        ($out | Where-Object CollectionID -eq 'MCM00011').FolderID | Should -Be 0
    }

    It 'Returns an empty array for no collections' {
        $out = Add-CollectionFolderId -Collections @() -FolderMap @{}
        @($out).Count | Should -Be 0
    }
}

Describe 'Select-BrowseMatch' {
    BeforeAll {
        $script:BrowseRows = @(
            [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; SoftwareVersion = '24.09'; PackageID = 'MCM00001' },
            [PSCustomObject]@{ LocalizedDisplayName = 'Notepad++'; SoftwareVersion = '8.6'; PackageID = 'MCM00002' },
            [PSCustomObject]@{ LocalizedDisplayName = 'Zip Utility'; SoftwareVersion = $null; PackageID = 'MCM00003' }
        )
    }

    It 'Returns every row in order for an empty needle' {
        $out = Select-BrowseMatch -Items $script:BrowseRows -Needle ''
        @($out).Count | Should -Be 3
        $out[0].PackageID | Should -Be 'MCM00001'
    }

    It 'Returns every row for a null needle' {
        $out = Select-BrowseMatch -Items $script:BrowseRows -Needle $null
        @($out).Count | Should -Be 3
    }

    It 'Matches a case-insensitive substring on any column' {
        $out = Select-BrowseMatch -Items $script:BrowseRows -Needle 'ZIP'
        @($out.LocalizedDisplayName) | Should -Be @('7-Zip', 'Zip Utility')
    }

    It 'Matches on the ID column' {
        $out = Select-BrowseMatch -Items $script:BrowseRows -Needle 'mcm00002'
        @($out).Count | Should -Be 1
        $out[0].LocalizedDisplayName | Should -Be 'Notepad++'
    }

    It 'Restricts the match to the given properties' {
        $out = Select-BrowseMatch -Items $script:BrowseRows -Needle 'MCM' -Property LocalizedDisplayName
        @($out).Count | Should -Be 0
    }

    It 'Trims the needle and skips null values' {
        $out = Select-BrowseMatch -Items $script:BrowseRows -Needle '  8.6  '
        @($out).Count | Should -Be 1
    }

    It 'Returns an empty array when nothing matches' {
        $out = Select-BrowseMatch -Items $script:BrowseRows -Needle 'xyzzy'
        @($out).Count | Should -Be 0
    }

    It 'Returns an empty array for no items' {
        $out = Select-BrowseMatch -Items @() -Needle 'a'
        @($out).Count | Should -Be 0
    }
}

Describe 'Test-CollectionValid' {
    Context 'Valid device collection' {
        BeforeAll {
            Mock Get-CMCollection -ModuleName DeploymentHelperCommon {
                [PSCustomObject]@{ Name = 'Test Collection'; CollectionID = 'MCM00010'; CollectionType = 2; MemberCount = 3 }
            }
        }

        It 'Returns collection object for device collection' {
            $result = Test-CollectionValid -CollectionName 'Test Collection'
            $result | Should -Not -BeNullOrEmpty
            $result.CollectionType | Should -Be 2
        }
    }

    Context 'User collection rejected' {
        BeforeAll {
            Mock Get-CMCollection -ModuleName DeploymentHelperCommon {
                [PSCustomObject]@{ Name = 'User Collection'; CollectionID = 'MCM00020'; CollectionType = 1; MemberCount = 10 }
            }
        }

        It 'Returns null for user collection' {
            $result = Test-CollectionValid -CollectionName 'User Collection'
            $result | Should -BeNullOrEmpty
        }
    }

    Context 'Collection not found' {
        BeforeAll {
            Mock Get-CMCollection -ModuleName DeploymentHelperCommon { $null }
        }

        It 'Returns null when not found' {
            $result = Test-CollectionValid -CollectionName 'Ghost'
            $result | Should -BeNullOrEmpty
        }
    }
}

Describe 'Test-CollectionSafe' {
    It 'Blocks SMS00001 (All Systems)' {
        $col = [PSCustomObject]@{ Name = 'All Systems'; CollectionID = 'SMS00001' }
        $result = Test-CollectionSafe -Collection $col
        $result.IsSafe | Should -BeFalse
        $result.Reason | Should -Match 'system collection'
    }

    It 'Blocks SMS00004 (All Unknown Computers)' {
        $col = [PSCustomObject]@{ Name = 'All Unknown Computers'; CollectionID = 'SMS00004' }
        $result = Test-CollectionSafe -Collection $col
        $result.IsSafe | Should -BeFalse
    }

    It 'Blocks any SMS000* pattern' {
        $col = [PSCustomObject]@{ Name = 'All Desktop and Server Clients'; CollectionID = 'SMS000C1' }
        $result = Test-CollectionSafe -Collection $col
        $result.IsSafe | Should -BeFalse
    }

    It 'Allows custom collections' {
        $col = [PSCustomObject]@{ Name = 'Pilot Workstations'; CollectionID = 'MCM00010' }
        $result = Test-CollectionSafe -Collection $col
        $result.IsSafe | Should -BeTrue
    }

    It 'Blocks SMSDM-prefixed collections' {
        $col = [PSCustomObject]@{ Name = 'All Desktop and Server Clients'; CollectionID = 'SMSDM003' }
        $result = Test-CollectionSafe -Collection $col
        $result.IsSafe | Should -BeFalse
        $result.Reason | Should -Match 'SMSDM003'
    }

    It 'Blocks SMS-prefixed IDs outside SMS000*' {
        $col = [PSCustomObject]@{ Name = 'Renamed built-in'; CollectionID = 'SMS10000' }
        (Test-CollectionSafe -Collection $col).IsSafe | Should -BeFalse
    }

    It 'Blocks by ID, not by name' {
        $col = [PSCustomObject]@{ Name = 'Pilot Workstations'; CollectionID = 'sms00001' }
        (Test-CollectionSafe -Collection $col).IsSafe | Should -BeFalse
        $named = [PSCustomObject]@{ Name = 'All Systems'; CollectionID = 'MCM00022' }
        (Test-CollectionSafe -Collection $named).IsSafe | Should -BeTrue
    }

    It 'Blocks a collection with no CollectionID' {
        $col = [PSCustomObject]@{ Name = 'Pilot Workstations'; CollectionID = '' }
        (Test-CollectionSafe -Collection $col).IsSafe | Should -BeFalse
    }
}

Describe 'Test-CollectionIdBuiltIn' {
    It 'Returns true for <Id>' -TestCases @(
        @{ Id = 'SMS00001' }, @{ Id = 'SMS00004' }, @{ Id = 'SMSDM001' }, @{ Id = 'SMSDM003' }, @{ Id = ' smsdm002 ' }
    ) {
        Test-CollectionIdBuiltIn -CollectionId $Id | Should -BeTrue
    }

    It 'Returns false for <Id>' -TestCases @(
        @{ Id = 'MCM00010' }, @{ Id = 'PS100123' }, @{ Id = '' }, @{ Id = $null }, @{ Id = 'XSMS0001' }
    ) {
        Test-CollectionIdBuiltIn -CollectionId $Id | Should -BeFalse
    }
}

Describe 'Deployment functions refuse built-in collections' {
    BeforeAll {
        Mock New-CMApplicationDeployment -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ AssignmentID = 1 } }
        Mock New-CMSoftwareUpdateDeployment -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ AssignmentID = 1 } }
        Mock New-CMPackageDeployment -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ AdvertisementID = 'MCM20001' } }
        Mock New-CMTaskSequenceDeployment -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ AdvertisementID = 'MCM20002' } }
        $script:BuiltIn = [PSCustomObject]@{ Name = 'All Systems'; CollectionID = 'SMS00001'; MemberCount = 900 }
        $script:DmBuiltIn = [PSCustomObject]@{ Name = 'All Desktop and Server Clients'; CollectionID = 'SMSDM003'; MemberCount = 900 }
    }

    It 'Application: no cmdlet call for <Id>' -TestCases @(@{ Id = 'SMS00001' }, @{ Id = 'SMSDM003' }) {
        $col = [PSCustomObject]@{ Name = 'x'; CollectionID = $Id; MemberCount = 1 }
        $r = Invoke-ApplicationDeployment -Application ([PSCustomObject]@{ LocalizedDisplayName = 'A' }) -Collection $col -DeployPurpose Available -AvailableDateTime (Get-Date)
        $r.Success | Should -BeFalse
        $r.Error | Should -Match 'Built-in'
        Should -Invoke New-CMApplicationDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }

    It 'SUG: no cmdlet call' {
        $r = Invoke-SUGDeployment -SUG ([PSCustomObject]@{ LocalizedDisplayName = 'S' }) -Collection $script:DmBuiltIn -DeployPurpose Available -AvailableDateTime (Get-Date)
        $r.Success | Should -BeFalse
        Should -Invoke New-CMSoftwareUpdateDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }

    It 'Package: no cmdlet call' {
        $r = Invoke-PackageDeployment -Package ([PSCustomObject]@{ Name = 'P'; PackageID = 'MCM00001' }) -ProgramName 'Install' -Collection $script:BuiltIn -DeployPurpose Available -AvailableDateTime (Get-Date)
        $r.Success | Should -BeFalse
        Should -Invoke New-CMPackageDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }

    It 'Task sequence: no cmdlet call' {
        $r = Invoke-TaskSequenceDeployment -TaskSequence ([PSCustomObject]@{ Name = 'T'; PackageID = 'MCM00002' }) -Collection $script:DmBuiltIn -DeployPurpose Available -AvailableDateTime (Get-Date)
        $r.Success | Should -BeFalse
        Should -Invoke New-CMTaskSequenceDeployment -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }
}

Describe 'Package and task sequence Required deadline' {
    BeforeAll {
        Mock New-CMSchedule -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ Token = 'sched'; Start = $Start; IsUtc = [bool]$IsUtc } }
        Mock New-CMPackageDeployment -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ AdvertisementID = 'MCM20001' } }
        Mock New-CMTaskSequenceDeployment -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ AdvertisementID = 'MCM20002' } }
        $script:Col = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00010'; MemberCount = 5 }
        $script:Deadline = [datetime]'2026-10-02 08:00'
    }

    It 'Package passes the deadline as -Schedule and never as -DeadlineDateTime' {
        $r = Invoke-PackageDeployment -Package ([PSCustomObject]@{ Name = 'P'; PackageID = 'MCM00001' }) -ProgramName 'Install' `
            -Collection $script:Col -DeployPurpose Required -AvailableDateTime ([datetime]'2026-10-01 08:00') -DeadlineDateTime $script:Deadline
        $r.Success | Should -BeTrue
        $r.DeploymentUniqueID | Should -Be 'MCM20001'
        Should -Invoke New-CMSchedule -ModuleName DeploymentHelperCommon -Times 1 -Exactly -ParameterFilter { $Start -eq $script:Deadline -and $Nonrecurring -and -not $IsUtc }
        Should -Invoke New-CMPackageDeployment -ModuleName DeploymentHelperCommon -Times 1 -Exactly -ParameterFilter {
            $null -ne $Schedule -and -not $PSBoundParameters.ContainsKey('DeadlineDateTime')
        }
    }

    It 'Task sequence passes the deadline as -Schedule with IsUtc for UTC' {
        $r = Invoke-TaskSequenceDeployment -TaskSequence ([PSCustomObject]@{ Name = 'T'; PackageID = 'MCM00002' }) -Collection $script:Col `
            -DeployPurpose Required -AvailableDateTime ([datetime]'2026-10-01 08:00') -DeadlineDateTime $script:Deadline -TimeBasedOn Utc
        $r.Success | Should -BeTrue
        Should -Invoke New-CMSchedule -ModuleName DeploymentHelperCommon -Times 1 -Exactly -ParameterFilter { $IsUtc }
        Should -Invoke New-CMTaskSequenceDeployment -ModuleName DeploymentHelperCommon -Times 1 -Exactly -ParameterFilter {
            $null -ne $Schedule -and -not $PSBoundParameters.ContainsKey('DeadlineDateTime')
        }
    }

    It 'Available package deployment builds no schedule' {
        Invoke-PackageDeployment -Package ([PSCustomObject]@{ Name = 'P'; PackageID = 'MCM00001' }) -ProgramName 'Install' `
            -Collection $script:Col -DeployPurpose Available -AvailableDateTime ([datetime]'2026-10-01 08:00') | Out-Null
        Should -Invoke New-CMSchedule -ModuleName DeploymentHelperCommon -Times 0 -Exactly
    }

    It 'A schedule failure returns a failed result' {
        Mock New-CMSchedule -ModuleName DeploymentHelperCommon { throw 'schedule rejected' }
        $r = Invoke-TaskSequenceDeployment -TaskSequence ([PSCustomObject]@{ Name = 'T'; PackageID = 'MCM00002' }) -Collection $script:Col `
            -DeployPurpose Required -AvailableDateTime ([datetime]'2026-10-01 08:00') -DeadlineDateTime $script:Deadline
        $r.Success | Should -BeFalse
        $r.Error | Should -Match 'schedule rejected'
    }
}

Describe 'Test-DuplicateDeployment' {
    Context 'No duplicate exists' {
        BeforeAll {
            Mock Get-CMApplicationDeployment -ModuleName DeploymentHelperCommon { $null }
        }

        It 'Returns null when no duplicate' {
            $result = Test-DuplicateDeployment -ApplicationName '7-Zip' -CollectionName 'Pilot'
            $result | Should -BeNullOrEmpty
        }
    }

    Context 'Duplicate exists' {
        BeforeAll {
            Mock Get-CMApplicationDeployment -ModuleName DeploymentHelperCommon {
                [PSCustomObject]@{ AssignmentID = 12345; ApplicationName = '7-Zip'; CollectionName = 'Pilot' }
            }
        }

        It 'Returns deployment object when duplicate found' {
            $result = Test-DuplicateDeployment -ApplicationName '7-Zip' -CollectionName 'Pilot'
            $result | Should -Not -BeNullOrEmpty
        }
    }
}

Describe 'Test-ContentDistributed' {
    Context 'Fully distributed' {
        BeforeAll {
            Mock Get-CMDistributionStatus -ModuleName DeploymentHelperCommon {
                [PSCustomObject]@{ Targeted = 3; NumberSuccess = 3; NumberInProgress = 0; NumberErrors = 0 }
            }
        }

        It 'Returns IsFullyDistributed true when all DPs succeeded' {
            $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; PackageID = 'MCM00001' }
            $result = Test-ContentDistributed -Application $app
            $result.IsFullyDistributed | Should -BeTrue
            $result.NumberSuccess | Should -Be 3
            $result.Targeted | Should -Be 3
        }
    }

    Context 'Partially distributed' {
        BeforeAll {
            Mock Get-CMDistributionStatus -ModuleName DeploymentHelperCommon {
                [PSCustomObject]@{ Targeted = 3; NumberSuccess = 2; NumberInProgress = 0; NumberErrors = 1 }
            }
        }

        It 'Returns IsFullyDistributed false when errors exist' {
            $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; PackageID = 'MCM00001' }
            $result = Test-ContentDistributed -Application $app
            $result.IsFullyDistributed | Should -BeFalse
            $result.NumberErrors | Should -Be 1
        }
    }

    Context 'No distribution status' {
        BeforeAll {
            Mock Get-CMDistributionStatus -ModuleName DeploymentHelperCommon { $null }
        }

        It 'Returns not distributed when no status exists' {
            $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; PackageID = 'MCM00001' }
            $result = Test-ContentDistributed -Application $app
            $result.IsFullyDistributed | Should -BeFalse
            $result.Targeted | Should -Be 0
        }
    }
}

Describe 'Get-DPGroupList' {
    BeforeAll {
        Mock Get-CMDistributionPointGroup -ModuleName DeploymentHelperCommon {
            @(
                [PSCustomObject]@{ Name = 'All Distribution Points'; GroupID = 1 },
                [PSCustomObject]@{ Name = 'Branch Office DPs'; GroupID = 2 }
            )
        }
    }

    It 'Returns DP groups' {
        $result = Get-DPGroupList
        @($result).Count | Should -Be 2
    }
}

Describe 'Start-ContentDistributionToGroups' {
    Context 'Successful distribution' {
        BeforeAll {
            Mock Start-CMContentDistribution -ModuleName DeploymentHelperCommon { }
        }

        It 'Returns success for each group' {
            $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip' }
            $results = Start-ContentDistributionToGroups -Application $app -DPGroupNames @('Group1', 'Group2')
            @($results).Count | Should -Be 2
            $results[0].Success | Should -BeTrue
            $results[1].Success | Should -BeTrue
        }
    }

    Context 'Already targeted' {
        BeforeAll {
            Mock Start-CMContentDistribution -ModuleName DeploymentHelperCommon { throw 'already been targeted' }
        }

        It 'Handles already-targeted gracefully' {
            $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip' }
            $results = @(Start-ContentDistributionToGroups -Application $app -DPGroupNames @('Group1'))
            $results[0].Success | Should -BeTrue
            $results[0].AlreadyTargeted | Should -BeTrue
        }
    }

    Context 'Distribution error' {
        BeforeAll {
            Mock Start-CMContentDistribution -ModuleName DeploymentHelperCommon { throw 'Network error' }
        }

        It 'Returns failure with error message' {
            $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip' }
            $results = @(Start-ContentDistributionToGroups -Application $app -DPGroupNames @('Group1'))
            $results[0].Success | Should -BeFalse
            $results[0].Error | Should -Match 'Network error'
        }
    }
}

Describe 'Test-SUGExists' {
    Context 'SUG found' {
        BeforeAll {
            Mock Get-CMSoftwareUpdateGroup -ModuleName DeploymentHelperCommon {
                [PSCustomObject]@{ LocalizedDisplayName = '2026-04 Updates'; NumberOfUpdates = 15; NumberOfExpiredUpdates = 0 }
            }
        }

        It 'Returns SUG object' {
            $result = Test-SUGExists -SUGName '2026-04 Updates'
            $result | Should -Not -BeNullOrEmpty
            $result.NumberOfUpdates | Should -Be 15
        }
    }

    Context 'SUG not found' {
        BeforeAll {
            Mock Get-CMSoftwareUpdateGroup -ModuleName DeploymentHelperCommon { $null }
        }

        It 'Returns null' {
            $result = Test-SUGExists -SUGName 'Nonexistent'
            $result | Should -BeNullOrEmpty
        }
    }
}

Describe 'Get-DeploymentPreview' {
    It 'Returns application preview' {
        $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; SoftwareVersion = '24.09' }
        $col = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00010'; MemberCount = 5 }
        $result = Get-DeploymentPreview -TargetObject $app -Collection $col -DeploymentType 'Application'
        $result.ApplicationName | Should -Be '7-Zip'
        $result.ApplicationVersion | Should -Be '24.09'
        $result.CollectionName | Should -Be 'Pilot'
        $result.MemberCount | Should -Be 5
    }

    It 'Returns SUG preview with update count' {
        $sug = [PSCustomObject]@{ LocalizedDisplayName = '2026-04 Updates'; NumberOfUpdates = 15 }
        $col = [PSCustomObject]@{ Name = 'All Workstations'; CollectionID = 'MCM00020'; MemberCount = 100 }
        $result = Get-DeploymentPreview -TargetObject $sug -Collection $col -DeploymentType 'SUG'
        $result.ApplicationVersion | Should -Match '15 updates'
    }
}

Describe 'Invoke-ApplicationDeployment' {
    Context 'Successful deployment' {
        BeforeAll {
            Mock New-CMApplicationDeployment -ModuleName DeploymentHelperCommon {
                [PSCustomObject]@{ AssignmentID = 16777300; AssignmentUniqueID = '{GUID}' }
            }
        }

        It 'Returns success with deployment ID' {
            $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; SoftwareVersion = '24.09' }
            $col = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00010'; MemberCount = 5 }
            $result = Invoke-ApplicationDeployment -Application $app -Collection $col `
                -DeployPurpose 'Available' -AvailableDateTime (Get-Date)
            $result.Success | Should -BeTrue
            $result.DeploymentID | Should -Be 16777300
            $result.DeploymentUniqueID | Should -Be '{GUID}'
        }

        It 'Calls New-CMApplicationDeployment for Available' {
            $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; SoftwareVersion = '24.09' }
            $col = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00010'; MemberCount = 5 }
            Invoke-ApplicationDeployment -Application $app -Collection $col `
                -DeployPurpose 'Available' -AvailableDateTime (Get-Date) `
                -TimeBasedOn 'Utc' -UserNotification 'DisplaySoftwareCenterOnly'

            Should -Invoke New-CMApplicationDeployment -ModuleName DeploymentHelperCommon -Times 1
        }

        It 'Calls New-CMApplicationDeployment for Required with deadline' {
            $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; SoftwareVersion = '24.09' }
            $col = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00010'; MemberCount = 5 }
            $result = Invoke-ApplicationDeployment -Application $app -Collection $col `
                -DeployPurpose 'Required' -AvailableDateTime (Get-Date) `
                -DeadlineDateTime (Get-Date).AddHours(24) -UseMeteredNetwork $true

            $result.Success | Should -BeTrue
            Should -Invoke New-CMApplicationDeployment -ModuleName DeploymentHelperCommon -Times 1
        }
    }

    Context 'Failed deployment' {
        BeforeAll {
            Mock New-CMApplicationDeployment -ModuleName DeploymentHelperCommon { throw 'Deployment creation failed' }
        }

        It 'Returns failure with error message' {
            $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; SoftwareVersion = '24.09' }
            $col = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00010'; MemberCount = 5 }
            $result = Invoke-ApplicationDeployment -Application $app -Collection $col `
                -DeployPurpose 'Available' -AvailableDateTime (Get-Date)
            $result.Success | Should -BeFalse
            $result.Error | Should -Match 'Deployment creation failed'
        }
    }
}

Describe 'Invoke-SUGDeployment' {
    Context 'Successful SUG deployment' {
        BeforeAll {
            Mock New-CMSoftwareUpdateDeployment -ModuleName DeploymentHelperCommon {
                [PSCustomObject]@{ AssignmentID = 16777400 }
            }
        }

        It 'Returns success with deployment ID' {
            $sug = [PSCustomObject]@{ LocalizedDisplayName = '2026-04 Updates'; NumberOfUpdates = 15 }
            $col = [PSCustomObject]@{ Name = 'All Workstations'; CollectionID = 'MCM00010'; MemberCount = 100 }
            $result = Invoke-SUGDeployment -SUG $sug -Collection $col `
                -DeployPurpose 'Available' -AvailableDateTime (Get-Date)
            $result.Success | Should -BeTrue
            $result.DeploymentID | Should -Be 16777400
        }

        It 'Calls New-CMSoftwareUpdateDeployment for Required with options' {
            $sug = [PSCustomObject]@{ LocalizedDisplayName = '2026-04 Updates'; NumberOfUpdates = 15 }
            $col = [PSCustomObject]@{ Name = 'All Workstations'; CollectionID = 'MCM00010'; MemberCount = 100 }
            $result = Invoke-SUGDeployment -SUG $sug -Collection $col `
                -DeployPurpose 'Required' -AvailableDateTime (Get-Date) `
                -DeadlineDateTime (Get-Date).AddDays(7) `
                -DownloadFromMicrosoftUpdate $true -AllowBoundaryFallback $true

            $result.Success | Should -BeTrue
            Should -Invoke New-CMSoftwareUpdateDeployment -ModuleName DeploymentHelperCommon -Times 1
        }
    }
}

Describe 'Write-DeploymentLog' {
    It 'Creates JSONL file with correct fields' {
        $logPath = Join-Path $TestDrive 'deploy-test.jsonl'
        Write-DeploymentLog -LogPath $logPath -Record @{
            DeploymentType     = 'Application'
            ApplicationName    = '7-Zip'
            ApplicationVersion = '24.09'
            CollectionName     = 'Pilot'
            CollectionID       = 'MCM00010'
            MemberCount        = 5
            DeployPurpose      = 'Available'
            DeadlineDateTime   = ''
            DeploymentID       = '16777300'
            Result             = 'Success'
        }
        $logPath | Should -Exist
        $content = Get-Content -LiteralPath $logPath -Raw
        $entry = $content.Trim() | ConvertFrom-Json
        $entry.DeploymentType | Should -Be 'Application'
        $entry.ApplicationName | Should -Be '7-Zip'
        $entry.DeployAction | Should -Be 'Install'
        $entry.User | Should -Not -BeNullOrEmpty
        $content.Trim() | Should -Match '"Timestamp":"\d{4}-\d{2}-\d{2}T'
    }

    It 'Appends to existing log' {
        $logPath = Join-Path $TestDrive 'deploy-append.jsonl'
        $record = @{
            DeploymentType = 'Application'; ApplicationName = 'App1'; ApplicationVersion = '1.0'
            CollectionName = 'Col1'; CollectionID = 'C1'; MemberCount = 1
            DeployPurpose = 'Available'; DeadlineDateTime = ''; DeploymentID = '1'; Result = 'Success'
        }
        Write-DeploymentLog -LogPath $logPath -Record $record
        $record.ApplicationName = 'App2'
        $record.DeploymentID = '2'
        Write-DeploymentLog -LogPath $logPath -Record $record

        $lines = Get-Content -LiteralPath $logPath
        $lines.Count | Should -Be 2
    }

    It 'Writes no ring fields for a single deployment' {
        $logPath = Join-Path $TestDrive 'deploy-single.jsonl'
        Write-DeploymentLog -LogPath $logPath -Record @{
            DeploymentType = 'Application'; ApplicationName = 'App1'; ApplicationVersion = '1.0'
            CollectionName = 'Col1'; CollectionID = 'MCM00010'; MemberCount = 1
            DeployPurpose = 'Available'; DeadlineDateTime = ''; DeploymentID = '1'; Result = 'Success'
        }
        $entry = (Get-Content -LiteralPath $logPath -Raw).Trim() | ConvertFrom-Json
        $entry.PSObject.Properties.Name | Should -Not -Contain 'PlanName'
        $entry.PSObject.Properties.Name | Should -Not -Contain 'RunId'
    }

    It 'Writes PlanName, RingIndex, RingName, RunId for a ring deployment' {
        $logPath = Join-Path $TestDrive 'deploy-ring.jsonl'
        Write-DeploymentLog -LogPath $logPath -Record @{
            DeploymentType = 'Application'; ApplicationName = 'App1'; ApplicationVersion = '1.0'
            CollectionName = 'Col1'; CollectionID = 'MCM00010'; MemberCount = 1
            DeployPurpose = 'Required'; DeadlineDateTime = '2026-10-02T08:00:00'; DeploymentID = '1'; Result = 'Success'
            PlanName = 'Workstation-Rings'; RingIndex = 2; RingName = 'Pilot'; RunId = 'run-1'
        }
        $entry = (Get-Content -LiteralPath $logPath -Raw).Trim() | ConvertFrom-Json
        $entry.PlanName  | Should -Be 'Workstation-Rings'
        $entry.RingIndex | Should -Be 2
        $entry.RingName  | Should -Be 'Pilot'
        $entry.RunId     | Should -Be 'run-1'
    }
}

Describe 'Test-CollectionValid by ID' {
    It 'Looks the collection up with Get-CMCollection -Id' {
        Mock Get-CMCollection -ModuleName DeploymentHelperCommon {
            [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00010'; CollectionType = 2; MemberCount = 5 }
        } -ParameterFilter { $Id -eq 'MCM00010' }
        $col = Test-CollectionValid -CollectionId 'MCM00010'
        $col.Name | Should -Be 'Pilot'
        Should -Invoke Get-CMCollection -ModuleName DeploymentHelperCommon -Times 1 -Exactly -ParameterFilter { $Id -eq 'MCM00010' }
    }

    It 'Returns null for a user collection' {
        Mock Get-CMCollection -ModuleName DeploymentHelperCommon {
            [PSCustomObject]@{ Name = 'Users'; CollectionID = 'MCM00011'; CollectionType = 1; MemberCount = 5 }
        }
        Test-CollectionValid -CollectionId 'MCM00011' | Should -BeNullOrEmpty
    }
}

Describe 'Get-DeploymentHistory' {
    It 'Reads JSONL records' {
        $logPath = Join-Path $TestDrive 'history-test.jsonl'
        $record = @{
            DeploymentType = 'Application'; ApplicationName = 'TestApp'; ApplicationVersion = '1.0'
            CollectionName = 'TestCol'; CollectionID = 'T1'; MemberCount = 3
            DeployPurpose = 'Required'; DeadlineDateTime = '2026-04-15T00:00:00'; DeploymentID = '99'
            Result = 'Success'
        }
        Write-DeploymentLog -LogPath $logPath -Record $record
        Write-DeploymentLog -LogPath $logPath -Record $record

        $history = Get-DeploymentHistory -LogPath $logPath
        $history.Count | Should -Be 2
        $history[0].ApplicationName | Should -Be 'TestApp'
    }

    It 'Returns empty array for missing log file' {
        $history = Get-DeploymentHistory -LogPath (Join-Path $TestDrive 'nonexistent.jsonl')
        $history.Count | Should -Be 0
    }
}

Describe 'Get-DeploymentTemplates' {
    It 'Loads JSON template files' {
        $tmplDir = Join-Path $TestDrive 'tmpl-test'
        New-Item -ItemType Directory -Path $tmplDir -Force | Out-Null
        @{
            Name = 'Test Template'
            DeployPurpose = 'Available'
            UserNotification = 'DisplayAll'
            TimeBasedOn = 'LocalTime'
            OverrideServiceWindow = $false
            RebootOutsideServiceWindow = $false
            DefaultDeadlineOffsetHours = 0
        } | ConvertTo-Json | Set-Content (Join-Path $tmplDir 'Test.json') -Encoding UTF8

        $templates = Get-DeploymentTemplates -TemplatePath $tmplDir
        @($templates).Count | Should -Be 1
        $templates[0].Name | Should -Be 'Test Template'
    }

    It 'Returns empty for missing directory' {
        $templates = Get-DeploymentTemplates -TemplatePath (Join-Path $TestDrive 'no-such-dir')
        @($templates).Count | Should -Be 0
    }
}

Describe 'Save-DeploymentTemplate' {
    It 'Saves template with all fields' {
        $tmplPath = Join-Path $TestDrive 'saved-template.json'
        Save-DeploymentTemplate -TemplatePath $tmplPath -TemplateName 'My Template' -Config @{
            DeployPurpose              = 'Required'
            UserNotification           = 'HideAll'
            TimeBasedOn                = 'Utc'
            OverrideServiceWindow      = $true
            RebootOutsideServiceWindow = $true
            AllowMeteredConnection     = $true
            AllowBoundaryFallback      = $true
            AllowMicrosoftUpdate       = $false
            RequirePostRebootFullScan  = $true
            DefaultDeadlineOffsetHours = 168
        }

        $tmplPath | Should -Exist
        $loaded = Get-Content -LiteralPath $tmplPath -Raw | ConvertFrom-Json
        $loaded.Name | Should -Be 'My Template'
        $loaded.DeployPurpose | Should -Be 'Required'
        $loaded.TimeBasedOn | Should -Be 'Utc'
        $loaded.DefaultDeadlineOffsetHours | Should -Be 168
    }
}

Describe 'Export-DeploymentHistoryCsv' {
    It 'Exports records to CSV' {
        $csvPath = Join-Path $TestDrive 'export.csv'
        $records = @(
            [PSCustomObject]@{ Timestamp = '2026-04-14'; ApplicationName = '7-Zip'; Result = 'Success' },
            [PSCustomObject]@{ Timestamp = '2026-04-14'; ApplicationName = 'Notepad++'; Result = 'Failed' }
        )
        Export-DeploymentHistoryCsv -Records $records -OutputPath $csvPath
        $csvPath | Should -Exist
        $imported = Import-Csv -LiteralPath $csvPath
        $imported.Count | Should -Be 2
    }

    It 'Keeps ring columns when the first record has none' {
        $csvPath = Join-Path $TestDrive 'export-mixed.csv'
        $records = @(
            [PSCustomObject]@{ Timestamp = '2026-04-14'; ApplicationName = '7-Zip'; Result = 'Success' },
            [PSCustomObject]@{ Timestamp = '2026-10-01'; ApplicationName = '7-Zip'; Result = 'Success'; PlanName = 'Workstation-Rings'; RingIndex = 1; RingName = 'QA'; RunId = 'run-1' }
        )
        Export-DeploymentHistoryCsv -Records $records -OutputPath $csvPath
        $imported = @(Import-Csv -LiteralPath $csvPath)
        $imported[0].PSObject.Properties.Name | Should -Contain 'RunId'
        $imported[1].RingName | Should -Be 'QA'
    }
}

Describe 'Export-DeploymentHistoryHtml' {
    It 'Exports records to HTML with styling' {
        $htmlPath = Join-Path $TestDrive 'export.html'
        $records = @(
            [PSCustomObject]@{ Timestamp = '2026-04-14'; User = 'TEST\Admin'; DeploymentType = 'Application'; ApplicationName = '7-Zip'; ApplicationVersion = '24.09'; CollectionName = 'Pilot'; MemberCount = 5; DeployPurpose = 'Available'; DeadlineDateTime = ''; DeploymentID = '1'; Result = 'Success' }
        )
        Export-DeploymentHistoryHtml -Records $records -OutputPath $htmlPath
        $htmlPath | Should -Exist
        $content = Get-Content -LiteralPath $htmlPath -Raw
        $content | Should -Match '<table>'
        $content | Should -Match 'success'
        $content | Should -Match '<th>Deployment Type</th>'
        $content | Should -Match '<th>Deployment ID</th>'
        $content | Should -Not -Match 'DeploymentType'
    }
}

Describe 'Saved data from a version with sentence case labels' {
    # D-103: the labels of the window are in Title Case. The files that the tool saves hold ids and names that the labels do not change.
    It 'loads a saved template that holds the old notification id and time basis' {
        $tmplDir = Join-Path $TestDrive 'old-templates'
        New-Item -ItemType Directory -Path $tmplDir -Force | Out-Null
        '{"Name":"Old Template","TargetCollectionName":"Pilot","TargetCollectionID":"MCM00010","DeployPurpose":"Required","UserNotification":"DisplaySoftwareCenterOnly","TimeBasedOn":"UTC","OverrideServiceWindow":true,"RebootOutsideServiceWindow":false,"AllowMeteredConnection":true,"AllowBoundaryFallback":true,"AllowMicrosoftUpdate":false,"RequirePostRebootFullScan":true,"DefaultDeadlineOffsetHours":24}' |
            Set-Content -LiteralPath (Join-Path $tmplDir 'Old Template.json') -Encoding UTF8
        $t = @(Get-DeploymentTemplates -TemplatePath $tmplDir)
        $t.Count | Should -Be 1
        $t[0].Name | Should -Be 'Old Template'
        $t[0].UserNotification | Should -Be 'DisplaySoftwareCenterOnly'
        $t[0].TimeBasedOn | Should -Be 'UTC'
        $t[0].DefaultDeadlineOffsetHours | Should -Be 24
    }

    It 'loads a saved ring plan that holds the old option ids' {
        $path = Join-Path $TestDrive 'old-plan.json'
        '{"Format":"SuiteRingPlan","SchemaVersion":1,"Name":"Old Plan","Description":"Plan from an older version.","HoldLaterRings":true,"TimeBasedOn":"Utc","Rings":[{"Name":"Pilot","CollectionID":"MCM00010","CollectionName":"Pilot","Purpose":"Required","AvailableOffsetDays":0,"DeadlineOffsetDays":3,"UserNotification":"HideAll","TaskSequenceAvailability":"MediaAndPxeHidden","FastNetworkOption":"RunProgramFromDistributionPoint","SlowNetworkOption":"DoNotRunProgram","RerunBehavior":"RerunIfSucceededOnPreviousAttempt"}]}' |
            Set-Content -LiteralPath $path -Encoding UTF8
        $plan = Import-RingPlan -Path $path
        $plan.Name | Should -Be 'Old Plan'
        @($plan.Rings).Count | Should -Be 1
        $plan.Rings[0].UserNotification | Should -Be 'HideAll'
        $plan.Rings[0].TaskSequenceAvailability | Should -Be 'MediaAndPxeHidden'
        $plan.Rings[0].FastNetworkOption | Should -Be 'RunProgramFromDistributionPoint'
        $plan.Rings[0].RerunBehavior | Should -Be 'RerunIfSucceededOnPreviousAttempt'
    }

    It 'reads the stale unit of the preferences as the lower case value that the preferences keep' {
        ConvertTo-DhStaleHours -Prefs @{ HandoffStaleValue = 12; HandoffStaleUnit = 'hours' } | Should -Be 12
        ConvertTo-DhStaleHours -Prefs @{ HandoffStaleValue = 2; HandoffStaleUnit = 'days' } | Should -Be 48
    }

    It 'keeps the ids of the list entries; only the shown text changed' {
        $xaml = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\MainWindow.xaml'))
        $shell = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\start-deploymenthelper.ps1'))
        $tags = @([regex]::Matches($xaml, '<ComboBoxItem[^>]*\bTag="([^"]+)"') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
        $expected = @('Application', 'AlwaysRerunProgram', 'DisplayAll', 'DisplaySoftwareCenterOnly', 'DoNotRunProgram', 'DownloadContentFromDistributionPointAndLocally',
            'DownloadContentFromDistributionPointAndRunLocally', 'HideAll', 'NeverRerunDeployedProgram', 'Package', 'RerunIfFailedPreviousAttempt',
            'RerunIfSucceededOnPreviousAttempt', 'RunProgramFromDistributionPoint', 'SUG', 'TaskSequence') | Sort-Object -Unique
        $tags | Should -Be @($expected)
        foreach ($id in 'Clients', 'ClientsMediaAndPxe', 'MediaAndPxe', 'MediaAndPxeHidden') { $shell | Should -Match ("Tag = '{0}'" -f $id) }
    }
}

Describe 'Exact-name lookups treat wildcard characters literally' {
    It '<Function> passes -DisableWildcardHandling to <Command>' -TestCases @(
        @{ Function = 'Test-ApplicationExists';  Command = 'Get-CMApplication';          Call = { Test-ApplicationExists -ApplicationName 'Tool [x64]' } }
        @{ Function = 'Test-PackageExists';      Command = 'Get-CMPackage';              Call = { Test-PackageExists -PackageName 'Tool [x64]' } }
        @{ Function = 'Test-TaskSequenceExists'; Command = 'Get-CMTaskSequence';         Call = { Test-TaskSequenceExists -TaskSequenceName 'OSD [x64]' } }
        @{ Function = 'Test-SUGExists';          Command = 'Get-CMSoftwareUpdateGroup';  Call = { Test-SUGExists -SUGName 'Updates [2026-10]' } }
        @{ Function = 'Test-CollectionValid';    Command = 'Get-CMCollection';           Call = { Test-CollectionValid -CollectionName 'Pilot [EU]' } }
        @{ Function = 'Test-DuplicateDeployment';             Command = 'Get-CMApplicationDeployment';  Call = { Test-DuplicateDeployment -ApplicationName 'Tool [x64]' -CollectionName 'Pilot [EU]' } }
        @{ Function = 'Test-DuplicatePackageDeployment';      Command = 'Get-CMPackageDeployment';      Call = { Test-DuplicatePackageDeployment -PackageID 'MCM00050' -ProgramName 'Install [x64]' -CollectionName 'Pilot [EU]' } }
        @{ Function = 'Test-DuplicateTaskSequenceDeployment'; Command = 'Get-CMTaskSequenceDeployment'; Call = { Test-DuplicateTaskSequenceDeployment -TaskSequencePackageId 'MCM00060' -CollectionName 'Pilot [EU]' } }
        @{ Function = 'Test-DuplicateSUGDeployment';          Command = 'Get-CMUpdateGroupDeployment';  Call = { Test-DuplicateSUGDeployment -SUGName 'Updates [2026-10]' -CollectionName 'Pilot [EU]' } }
    ) {
        Mock $Command -ModuleName DeploymentHelperCommon {
            [PSCustomObject]@{ Name = 'x'; LocalizedDisplayName = 'x'; CollectionID = 'MCM00010'; CollectionType = 2; MemberCount = 1; NumberOfUpdates = 1; NumberOfExpiredUpdates = 0; PackageID = 'MCM00001' }
        } -ParameterFilter { $DisableWildcardHandling }
        & $Call | Should -Not -BeNullOrEmpty
        Should -Invoke $Command -ModuleName DeploymentHelperCommon -Times 1 -Exactly -ParameterFilter { $DisableWildcardHandling }
    }

    It 'The update group duplicate check reads update group deployments by group name and collection' {
        Mock Get-CMUpdateGroupDeployment -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ AssignmentID = 1 } } -ParameterFilter {
            $Name -eq '2026-10 Updates' -and $CollectionName -eq 'Pilot'
        }
        Test-DuplicateSUGDeployment -SUGName '2026-10 Updates' -CollectionName 'Pilot' | Should -Not -BeNullOrEmpty
        Mock Get-CMUpdateGroupDeployment -ModuleName DeploymentHelperCommon { $null }
        Test-DuplicateSUGDeployment -SUGName '2026-10 Updates' -CollectionName 'Other' | Should -BeNullOrEmpty
    }
}

Describe 'Duplicate checks fail closed' {
    It '<Function> returns a failure marker when <Command> throws' -TestCases @(
        @{ Function = 'Test-DuplicateDeployment';             Command = 'Get-CMApplicationDeployment';  Call = { Test-DuplicateDeployment -ApplicationName 'A' -CollectionName 'C' } }
        @{ Function = 'Test-DuplicatePackageDeployment';      Command = 'Get-CMPackageDeployment';      Call = { Test-DuplicatePackageDeployment -PackageID 'MCM00050' -ProgramName 'Install' -CollectionName 'C' } }
        @{ Function = 'Test-DuplicateTaskSequenceDeployment'; Command = 'Get-CMTaskSequenceDeployment'; Call = { Test-DuplicateTaskSequenceDeployment -TaskSequencePackageId 'MCM00060' -CollectionName 'C' } }
        @{ Function = 'Test-DuplicateSUGDeployment';          Command = 'Get-CMUpdateGroupDeployment';  Call = { Test-DuplicateSUGDeployment -SUGName 'S' -CollectionName 'C' } }
    ) {
        Mock $Command -ModuleName DeploymentHelperCommon { throw 'SMS Provider timed out' }
        $result = & $Call
        $result | Should -Not -BeNullOrEmpty
        $failure = Get-DuplicateCheckFailure -Result $result
        $failure.Error | Should -Match 'SMS Provider timed out'
    }

    It 'Get-DuplicateCheckFailure ignores a real deployment and an empty result' {
        Get-DuplicateCheckFailure -Result ([PSCustomObject]@{ AssignmentID = 1 }) | Should -BeNullOrEmpty
        Get-DuplicateCheckFailure -Result $null | Should -BeNullOrEmpty
        Get-DuplicateCheckFailure -Result @([PSCustomObject]@{ AssignmentID = 1 }, [PSCustomObject]@{ DuplicateCheckFailed = $true; Error = 'x' }) | Should -Not -BeNullOrEmpty
    }
}

Describe 'Test-DeploymentLogWritable' {
    It 'Creates a missing folder and file and reports success' {
        $path = Join-Path $TestDrive 'gate\new\audit.jsonl'
        (Test-DeploymentLogWritable -LogPath $path).Success | Should -BeTrue
        $path | Should -Exist
    }

    It 'Fails for a read-only log' {
        $path = Join-Path $TestDrive 'gate-ro.jsonl'
        Set-Content -LiteralPath $path -Value '' -Encoding UTF8
        (Get-Item -LiteralPath $path).IsReadOnly = $true
        try { (Test-DeploymentLogWritable -LogPath $path).Success | Should -BeFalse }
        finally { (Get-Item -LiteralPath $path).IsReadOnly = $false }
    }

    It 'Fails while a reader holds the log, like the append it protects' {
        $path = Join-Path $TestDrive 'gate-reader.jsonl'
        Set-Content -LiteralPath $path -Value '{}' -Encoding UTF8
        # Windows PowerShell's Add-Content fails against any reader; PowerShell 7's
        # fails only against a reader that shares nothing. The probe must agree
        # with the append on the running host, so the reader's share follows it.
        $readerShare = $(if ($PSVersionTable.PSEdition -eq 'Core') { [System.IO.FileShare]::None } else { [System.IO.FileShare]::ReadWrite })
        $reader = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $readerShare)
        try {
            (Test-DeploymentLogWritable -LogPath $path).Success | Should -BeFalse
            { Add-Content -LiteralPath $path -Value '{}' -ErrorAction Stop } | Should -Throw
        }
        finally { $reader.Dispose() }
        (Test-DeploymentLogWritable -LogPath $path).Success | Should -BeTrue
        if ($PSVersionTable.PSEdition -eq 'Core') {
            # A reader that shares writes blocks neither the probe nor the append under PowerShell 7.
            $open = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            try {
                (Test-DeploymentLogWritable -LogPath $path).Success | Should -BeTrue
                { Add-Content -LiteralPath $path -Value '{}' -ErrorAction Stop } | Should -Not -Throw
            }
            finally { $open.Dispose() }
        }
    }
}

Describe 'Write-DeploymentLog result' {
    BeforeAll {
        $script:Rec = @{
            DeploymentType = 'Application'; ApplicationName = 'App1'; ApplicationVersion = '1.0'
            CollectionName = 'Col1'; CollectionID = 'MCM00010'; MemberCount = 1
            DeployPurpose = 'Available'; DeadlineDateTime = ''; DeploymentID = '1'; Result = 'Success'
        }
    }

    It 'Returns Success after the append' {
        (Write-DeploymentLog -LogPath (Join-Path $TestDrive 'result-ok.jsonl') -Record $script:Rec).Success | Should -BeTrue
    }

    It 'Returns the error instead of throwing when the log is locked' {
        $path = Join-Path $TestDrive 'result-locked.jsonl'
        Set-Content -LiteralPath $path -Value '' -Encoding UTF8
        $holder = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        try {
            $r = Write-DeploymentLog -LogPath $path -Record $script:Rec
            $r.Success | Should -BeFalse
            $r.Error | Should -Not -BeNullOrEmpty
        }
        finally { $holder.Dispose() }
    }
}

Describe 'Get-UserErrorText' {
    It 'passes the message of an own throw to the window' {
        try { throw 'The run file is locked by someone.' } catch { $e = $_ }
        Get-UserErrorText -ErrorRecord $e -Fallback 'Fixed sentence.' | Should -Be 'The run file is locked by someone.'
    }

    It 'returns the fixed sentence for a .NET exception and keeps its text out of the result' {
        try { [System.IO.File]::ReadAllText((Join-Path $TestDrive 'does-not-exist.txt')) } catch { $e = $_ }
        $text = Get-UserErrorText -ErrorRecord $e -Fallback 'Fixed sentence.'
        $text | Should -Be 'Fixed sentence.'
        $text | Should -Not -Match 'does-not-exist'
    }

    It 'returns the fixed sentence for a cmdlet error with -ErrorAction Stop' {
        try { Get-Content -LiteralPath (Join-Path $TestDrive 'missing.txt') -ErrorAction Stop } catch { $e = $_ }
        Get-UserErrorText -ErrorRecord $e -Fallback 'Fixed sentence.' | Should -Be 'Fixed sentence.'
    }

    It 'returns the fixed sentence for a thrown exception object' {
        try { throw [System.InvalidOperationException]::new('raw detail') } catch { $e = $_ }
        Get-UserErrorText -ErrorRecord $e -Fallback 'Fixed sentence.' | Should -Be 'Fixed sentence.'
    }

    It 'returns the fixed sentence for an engine error, such as a method call on $null' {
        try { $null.Foo() } catch { $e = $_ }
        $e.Exception.GetType().FullName | Should -Be 'System.Management.Automation.RuntimeException'
        $e.CategoryInfo.Category | Should -Not -Be 'OperationStopped'
        $text = Get-UserErrorText -ErrorRecord $e -Fallback 'Fixed sentence.'
        $text | Should -Be 'Fixed sentence.'
        $text | Should -Not -Match 'Foo'
    }

    It 'returns the fixed sentence for an undefined command and for a failed cast' {
        try { Invoke-NoSuchCommandForTheTest } catch { $e = $_ }
        Get-UserErrorText -ErrorRecord $e -Fallback 'Fixed sentence.' | Should -Be 'Fixed sentence.'
        try { [int]'not a number' } catch { $e = $_ }
        Get-UserErrorText -ErrorRecord $e -Fallback 'Fixed sentence.' | Should -Be 'Fixed sentence.'
    }

    It 'writes the raw text to the log only with -LogDetail' {
        Mock Write-Log -ModuleName DeploymentHelperCommon { }
        try { $null.Foo() } catch { $e = $_ }
        [void](Get-UserErrorText -ErrorRecord $e -Fallback 'Fixed sentence.')
        Should -Invoke Write-Log -ModuleName DeploymentHelperCommon -Times 0 -Exactly
        [void](Get-UserErrorText -ErrorRecord $e -LogDetail -Fallback 'Fixed sentence.')
        Should -Invoke Write-Log -ModuleName DeploymentHelperCommon -Times 1 -Exactly
    }

    It 'is exported by the module' {
        (Get-Command Get-UserErrorText).Source | Should -Be 'DeploymentHelperCommon'
        (Get-Command Get-ErrorDetailText).Source | Should -Be 'DeploymentHelperCommon'
    }
}

Describe 'Result errors keep raw exception text out of the window' {
    It 'Invoke-ApplicationDeployment keeps the reason in ErrorDetail for the audit record, and the fixed sentence in Error' {
        Mock New-CMApplicationDeployment -ModuleName DeploymentHelperCommon { throw [System.TimeoutException]::new('raw provider detail') }
        $app = [PSCustomObject]@{ LocalizedDisplayName = '7-Zip'; SoftwareVersion = '24.09' }
        $col = [PSCustomObject]@{ Name = 'Pilot'; CollectionID = 'MCM00010'; MemberCount = 5 }
        $r = Invoke-ApplicationDeployment -Application $app -Collection $col -DeployPurpose 'Available' -AvailableDateTime (Get-Date)
        $r.Success | Should -BeFalse
        $r.Error | Should -Be 'The deployment could not be created. See the log file.'
        $r.ErrorDetail | Should -Match 'raw provider detail'
    }

    It 'Test-DuplicateDeployment returns the fixed sentence for a .NET exception' {
        Mock Get-CMApplicationDeployment -ModuleName DeploymentHelperCommon { throw [System.TimeoutException]::new('raw provider detail') }
        $r = Test-DuplicateDeployment -ApplicationName 'App1' -CollectionName 'Col1'
        $r.DuplicateCheckFailed | Should -BeTrue
        $r.Error | Should -Be 'The duplicate check failed. See the log file.'
        $r.Error | Should -Not -Match 'raw provider detail'
    }
}

Describe 'A failed lookup is an error, not "not found"' {
    It 'leaves no fault when the object does not exist' {
        Mock Get-CMApplication -ModuleName DeploymentHelperCommon { $null }
        Test-ApplicationExists -ApplicationName 'Nope' | Should -BeNullOrEmpty
        Get-DeploymentLookupFault | Should -BeNullOrEmpty
    }

    It 'names the failure of a read that fails for good' {
        Mock Get-CMApplication -ModuleName DeploymentHelperCommon { throw 'Invalid query' }
        Test-ApplicationExists -ApplicationName 'Broken' | Should -BeNullOrEmpty
        Get-DeploymentLookupFault | Should -Be 'Could not read application. The log file has the reason.'
    }

    It 'clears the fault at the next lookup' {
        Mock Get-CMApplication -ModuleName DeploymentHelperCommon { throw 'Invalid query' }
        $null = Test-ApplicationExists -ApplicationName 'Broken'
        Mock Get-CMApplication -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ LocalizedDisplayName = 'A'; SoftwareVersion = '1'; PackageID = 'P1' } }
        Test-ApplicationExists -ApplicationName 'A' | Should -Not -BeNullOrEmpty
        Get-DeploymentLookupFault | Should -BeNullOrEmpty
    }

    It 'retries a transient fault and finds the object' {
        $global:DhFx = @{ Hit = 0 }
        Mock Get-CMApplication -ModuleName DeploymentHelperCommon { $global:DhFx.Hit++; if ($global:DhFx.Hit -eq 1) { throw 'The operation has timed out.' }; [PSCustomObject]@{ LocalizedDisplayName = 'A'; SoftwareVersion = '1'; PackageID = 'P1' } }
        Test-ApplicationExists -ApplicationName 'A' | Should -Not -BeNullOrEmpty
        $global:DhFx.Hit | Should -Be 2
        Get-DeploymentLookupFault | Should -BeNullOrEmpty
        Remove-Variable -Name DhFx -Scope Global -ErrorAction SilentlyContinue
    }

    It 'names the failure of a collection lookup' {
        Mock Get-CMCollection -ModuleName DeploymentHelperCommon { throw 'Invalid query' }
        Test-CollectionValid -CollectionId 'MCM00001' | Should -BeNullOrEmpty
        Get-DeploymentLookupFault | Should -Match 'Could not read collection'
    }

    It 'says "could not be read" in a ring check when the object read fails' {
        Mock Get-CMApplication -ModuleName DeploymentHelperCommon { throw 'Invalid query' }
        $r = Test-RingPreflight -Type Application -ObjectName 'X' -Rings @()
        $r.ObjectMessage | Should -Match "could not be read"
    }

    It 'reports the fault in the status line of every validate path' {
        $module = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\Module\DeploymentHelperCommon.psm1') -Raw
        $fn = [regex]::Match($module, '(?s)function Invoke-DeploymentValidation \{.*?\r?\nfunction Test-SUGExists').Value
        ([regex]::Matches($fn, '& \$lookupStatus')).Count | Should -BeGreaterOrEqual 2
        $text = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\start-deploymenthelper.ps1') -Raw
        $text | Should -Not -Match "Set-StatusText -Text '(Application|Package|SUG|Task sequence) not found\.'"
    }

}

Describe 'Invoke-DeploymentValidation' {
    BeforeEach {
        Mock Test-ApplicationExists -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ LocalizedDisplayName = 'App A'; PackageID = 'MCM00001' } }
        Mock Test-PackageExists -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ Name = 'Pkg'; PackageID = 'MCM00002' } }
        Mock Test-TaskSequenceExists -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ Name = 'TS'; PackageID = 'MCM00003' } }
        Mock Test-SUGExists -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ LocalizedDisplayName = 'SUG A' } }
        Mock Get-CMPackagePrograms -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ ProgramName = 'Install' }; [PSCustomObject]@{ ProgramName = 'Uninstall' } }
        Mock Test-ContentDistributed -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ IsFullyDistributed = $true; NumberSuccess = 2; Targeted = 2 } }
        Mock Test-CollectionValid -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ Name = 'Coll'; CollectionID = 'MCM00010'; MemberCount = 5 } }
        Mock Test-CollectionSafe -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ IsSafe = $true; Reason = '' } }
        Mock Test-DuplicateDeployment -ModuleName DeploymentHelperCommon { $null }
        Mock Test-DuplicatePackageDeployment -ModuleName DeploymentHelperCommon { $null }
        Mock Test-DuplicateTaskSequenceDeployment -ModuleName DeploymentHelperCommon { $null }
        Mock Test-DuplicateSUGDeployment -ModuleName DeploymentHelperCommon { $null }
    }

    It 'passes all five checks for <Type> and returns the object and the collection' -ForEach @(
        @{ Type = 'Application'; Program = '' }, @{ Type = 'Package'; Program = 'Install' }, @{ Type = 'TaskSequence'; Program = '' }, @{ Type = 'SUG'; Program = '' }
    ) {
        $r = Invoke-DeploymentValidation -Type $Type -ObjectName 'X' -CollectionName 'Coll' -ProgramName $Program
        @($r.Events | Where-Object { $_.Kind -eq 'Glyph' } | ForEach-Object { '{0}{1}' -f $_.Index, $_.State }) | Should -Be @('1Pass', '2Pass', '3Pass', '4Pass', '5Pass')
        $r.Object | Should -Not -BeNullOrEmpty
        $r.Collection.CollectionID | Should -Be 'MCM00010'
        $r.NeedProgram | Should -BeFalse
    }

    It 'stops a package without a program after the lookup and returns the programs' {
        $r = Invoke-DeploymentValidation -Type Package -ObjectName 'Pkg' -CollectionName 'Coll'
        $r.NeedProgram | Should -BeTrue
        @($r.Programs).Count | Should -Be 2
        @($r.Events).Count | Should -Be 0
        Should -Invoke Test-CollectionValid -ModuleName DeploymentHelperCommon -Times 0
    }

    It 'says not found when the object does not exist and has no fault' {
        Mock Test-ApplicationExists -ModuleName DeploymentHelperCommon { $null }
        $r = Invoke-DeploymentValidation -Type Application -ObjectName 'X' -CollectionName 'Coll'
        ($r.Events | Where-Object { $_.Kind -eq 'Status' }).Text | Should -Be 'Application not found.'
        ($r.Events | Where-Object { $_.Kind -eq 'Glyph' }).State | Should -Be 'Fail'
    }

    It 'says the lookup failed when the read failed' {
        Mock Get-CMApplication -ModuleName DeploymentHelperCommon { throw 'Invalid query' }
        Mock Test-ApplicationExists -ModuleName DeploymentHelperCommon { & (Get-Module DeploymentHelperCommon) { $script:LookupFault = 'Could not read application. The log file has the reason.' }; $null }
        $r = Invoke-DeploymentValidation -Type Application -ObjectName 'X' -CollectionName 'Coll'
        ($r.Events | Where-Object { $_.Kind -eq 'Status' }).Text | Should -Be 'Lookup failed. Could not read application. The log file has the reason.'
    }

    It 'fails the content check and goes on' {
        Mock Test-ContentDistributed -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ IsFullyDistributed = $false; NumberSuccess = 1; Targeted = 3 } }
        $r = Invoke-DeploymentValidation -Type Application -ObjectName 'X' -CollectionName 'Coll'
        ($r.Events | Where-Object { $_.Kind -eq 'Glyph' -and $_.Index -eq 2 }).State | Should -Be 'Fail'
        ($r.Events | Where-Object { $_.Kind -eq 'Log' }).Text | Should -Match '1/3 distribution point'
        @($r.Events | Where-Object { $_.Kind -eq 'Glyph' }).Count | Should -Be 5
    }

    It 'stops at an invalid collection and at an unsafe collection' {
        Mock Test-CollectionValid -ModuleName DeploymentHelperCommon { $null }
        $r = Invoke-DeploymentValidation -Type SUG -ObjectName 'X' -CollectionName 'Coll'
        ($r.Events | Where-Object { $_.Kind -eq 'Status' }).Text | Should -Be 'Collection invalid.'
        $r.Collection | Should -BeNullOrEmpty
        Mock Test-CollectionValid -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ Name = 'Coll'; CollectionID = 'SMS00001'; MemberCount = 5 } }
        Mock Test-CollectionSafe -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ IsSafe = $false; Reason = 'built-in' } }
        $r2 = Invoke-DeploymentValidation -Type SUG -ObjectName 'X' -CollectionName 'Coll'
        ($r2.Events | Where-Object { $_.Kind -eq 'Status' }).Text | Should -Be 'Collection unsafe.'
        ($r2.Events | Where-Object { $_.Kind -eq 'Log' }).Text | Should -Be 'Collection blocked: built-in'
    }

    It 'fails the duplicate check when a deployment exists' {
        Mock Test-DuplicateDeployment -ModuleName DeploymentHelperCommon { [PSCustomObject]@{ DeploymentID = 'D1' } }
        $r = Invoke-DeploymentValidation -Type Application -ObjectName 'X' -CollectionName 'Coll'
        ($r.Events | Where-Object { $_.Kind -eq 'Glyph' -and $_.Index -eq 5 }).State | Should -Be 'Fail'
        ($r.Events | Where-Object { $_.Kind -eq 'Log' }).Text | Should -Be 'Duplicate deployment already exists.'
    }

    It 'runs in the background: the validate handlers of the shell make no Configuration Manager call and the window code has no window call in the module function' {
        $shell = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\start-deploymenthelper.ps1') -Raw
        foreach ($name in 'InvokeAppsValidate', 'InvokePackagesValidate', 'InvokeTaskSequencesValidate', 'InvokeSUGValidate') {
            $m = [regex]::Match($shell, "(?s)\`$script:$name = \{.*?\r?\n\}\r?\n")
            $m.Success | Should -BeTrue -Because $name
            $m.Value | Should -Match 'Start-ValidationWork'
            $m.Value | Should -Not -Match 'Connect-IfNeeded|Test-[A-Za-z]+Exists|Test-CollectionValid|Test-ContentDistributed|Get-CM[A-Z]'
        }
        $work = [regex]::Match($shell, '(?s)function Start-ValidationWork \{.*?\r?\nfunction Complete-ValidationWork')
        $work.Value | Should -Match 'Invoke-DhWork -ReadOnly'
        $work.Value | Should -Match 'Invoke-DeploymentValidation'
        $module = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\Module\DeploymentHelperCommon.psm1') -Raw
        $fn = [regex]::Match($module, '(?s)function Invoke-DeploymentValidation \{.*?\r?\nfunction Test-SUGExists')
        $fn.Value | Should -Not -Match '\$window|\$script:glyph|Set-CheckGlyph|Add-LogLine|Set-StatusText'
    }
}

Describe 'Add-SiteValueSnapshot' {
    It 'keeps the values of a site object readable where its value provider is gone' {
        InModuleScope DeploymentHelperCommon {
            $source = @{ Value = 'All Systems' }
            $object = [pscustomobject]@{ PropertyNames = @('Name') }
            $object | Add-Member -MemberType ScriptProperty -Name Name -Value { $source.Value }.GetNewClosure()
            Add-SiteValueSnapshot -InputObject $object
            $source.Value = $null
            $object.Name | Should -Be 'All Systems'
        }
    }

    It 'leaves an object without a value list unchanged' {
        InModuleScope DeploymentHelperCommon {
            $object = [pscustomobject]@{ Name = 'x' }
            { Add-SiteValueSnapshot -InputObject $object; Add-SiteValueSnapshot -InputObject $null } | Should -Not -Throw
            $object.Name | Should -Be 'x'
        }
    }
}
