#Requires -Modules Pester
#Requires -Version 7

BeforeAll {
    function Copy-ObjectHC {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)]
            [object]$InputObject
        )
        $json = $InputObject | ConvertTo-Json -Depth 100
        return ($json | ConvertFrom-Json -AsHashtable)
    }

    function New-TestLogFolderHC {
        (New-Item "TestDrive:/log_$([guid]::NewGuid().ToString('N'))" -ItemType 'Directory').FullName
    }

    # Stub functions that Main.ps1 defines internally, so Pester can mock them.
    function Send-MailKitMessageHC {
        param(
            [string]$MailKitAssemblyPath, [string]$MimeKitAssemblyPath,
            [string]$SmtpServerName, [int]$SmtpPort,
            [string]$Body, [string]$Subject, [string]$From, [string]$FromDisplayName,
            [string[]]$To, [string[]]$Bcc, [string]$Priority,
            [string[]]$Attachments, [string]$SmtpConnectionType, [PSCredential]$Credential
        )
    }
    function Invoke-PrintFileScriptHC {
        param(
            [String]$FilePath, [String]$PrinterName, [Int]$PrinterPort
        )
    }
    function Write-Log {
        param([String]$Message, [String]$Type, [Switch]$Detail)
    }
    function Get-FilesInFolderHC {
        param([String]$Path)
    }

    $testInputFile = @{
        PrintFile = @{
            Folder  = '\\server\share\PrintQueue'
            Printer = @{
                Name = 'thePrinterName'
                Port = 9100
            }
            When    = 'Always'
        }
        Settings  = @{
            ScriptName     = 'Test (Brecht)'
            SendMail       = @{
                From            = 'sender@contoso.com'
                FromDisplayName = 'Test'
                When            = 'Always'
                To              = @('bob@contoso.com')
                Bcc             = @()
                Subject         = ''
                Body            = ''
                Smtp            = @{
                    ServerName     = 'smtp.contoso.com'
                    Port           = 25
                    ConnectionType = 'None'
                    UserName       = ''
                    Password       = ''
                }
                AssemblyPath    = @{
                    MailKit = 'C:\lib\MailKit.dll'
                    MimeKit = 'C:\lib\MimeKit.dll'
                }
            }
            SaveLogFiles   = @{
                Detailed            = $true
                Where               = @{ Folder = (New-Item 'TestDrive:/log' -ItemType 'Directory').FullName }
                DeleteLogsAfterDays = 30
            }
            SaveInEventLog = @{
                Save    = $false
                LogName = 'Scripts'
            }
        }
    }

    $testOutParams = @{
        FilePath = (New-Item 'TestDrive:/Test.json' -ItemType 'File').FullName
        Encoding = 'utf8'
    }

    $testResult = @{
        DateTime         = Get-Date
        FilePath         = '\\server\share\PrintQueue\File1.pdf'
        FileName         = 'File1.pdf'
        FileCreationDate = (Get-Date).AddHours(-1)
        Printer          = 'thePrinterName'
        PrinterPort      = 9100
        Actions          = @("Printed file 'File1.pdf'")
        Info             = @()
        Error            = $null
        Printed          = $true
    }

    $testFile = [PSCustomObject]@{
        FullName     = $testResult.FilePath
        Name         = $testResult.FileName
        CreationTime = $testResult.FileCreationDate
    }

    $testScript = $PSCommandPath.Replace('.Tests.ps1', '.ps1')
    $testParams = @{
        ConfigurationJsonFile = $testOutParams.FilePath
        ScriptPath = @{
            PrintFile = (New-Item 'TestDrive:/u.ps1' -ItemType 'File').FullName
        }
    }

    Mock Invoke-PrintFileScriptHC { $testResult }
    Mock Get-FilesInFolderHC { $testFile }
    Mock Send-MailKitMessageHC
    Mock Write-Log
}

Describe 'the mandatory parameters are' {
    It '<_>' -ForEach @('ConfigurationJsonFile') {
        (Get-Command $testScript).Parameters[$_].Attributes.Mandatory |
        Should -BeTrue
    }
}

Describe 'do not send an e-mail and exit when' {
    BeforeEach {
        $testInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams
    }
    It 'the worker script (ScriptPath.PrintFile) is not found' {
        $testNewParams = Copy-ObjectHC $testParams
        $testNewParams.ScriptPath = @{ PrintFile = 'c:\doesNotExist.ps1' }

        . $testScript @testNewParams

        Should -Invoke Send-MailKitMessageHC -Exactly 0
        Should -Invoke Write-Log -ParameterFilter { $Type -eq 'Error' }
    }
    It 'the ConfigurationJsonFile is not found' {
        $testNewParams = Copy-ObjectHC $testParams
        $testNewParams.ConfigurationJsonFile = 'nonExisting.json'

        . $testScript @testNewParams

        Should -Invoke Send-MailKitMessageHC -Exactly 0
        Should -Invoke Write-Log -ParameterFilter { $Type -eq 'Error' }
    }
    Context 'the property' {
        It "'<_>' is not found (mail not configured yet)" -ForEach @(
            'ScriptName'
        ) {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.$_ = $null

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Exactly 0
            Should -Invoke Write-Log -ParameterFilter { $Type -eq 'Error' }
        }
        It "'SendMail.From' is not found (mail not configured yet)" {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SendMail.From = $null

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Exactly 0
            Should -Invoke Write-Log -ParameterFilter { $Type -eq 'Error' }
        }
        It "'SendMail' has neither To nor Bcc" {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SendMail.To = @()
            $testNewInputFile.Settings.SendMail.Bcc = @()

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Exactly 0
            Should -Invoke Write-Log -ParameterFilter { $Type -eq 'Error' }
        }
        It "'SendMail.When' is not valid" {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SendMail.When = 'wrong'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Exactly 0
            Should -Invoke Write-Log -ParameterFilter { $Type -eq 'Error' }
        }
    }
}

Describe 'send a FAILURE e-mail and exit when' {
    BeforeAll {
        $MailFailureParams = {
            ($Subject -eq 'FAILURE') -and
            ($Priority -eq 'High') -and
            ($To -contains 'bob@contoso.com')
        }
    }
    It 'the log folder cannot be created' {
        $testNewInputFile = Copy-ObjectHC $testInputFile
        $testNewInputFile.Settings.SaveLogFiles.Where.Folder = 'xxx:://notExistingLocation'

        $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

        . $testScript @testParams

        Should -Invoke Send-MailKitMessageHC -Exactly 1 -ParameterFilter $MailFailureParams
        Should -Invoke Write-Log -ParameterFilter { $Type -eq 'Error' }
    }
    Context 'the property' {
        It "'PrintFile.<_>' is not found" -ForEach @('Folder', 'When') {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.PrintFile.$_ = $null

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Exactly 1 -ParameterFilter $MailFailureParams
            Should -Invoke Write-Log -ParameterFilter { $Type -eq 'Error' }
        }
        It "'PrintFile.Printer.<_>' is not found" -ForEach @('Name', 'Port') {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.PrintFile.Printer.$_ = $null

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Exactly 1 -ParameterFilter $MailFailureParams
        }
        It "'PrintFile.When' is not valid" {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.PrintFile.When = 'wrong'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Exactly 1 -ParameterFilter $MailFailureParams
        }
    }
}

Describe "when 'When' is 'Always'" {
    BeforeAll {
        $testNewInputFile = Copy-ObjectHC $testInputFile
        $testLogFolder = New-TestLogFolderHC
        $testNewInputFile.Settings.SaveLogFiles.Where.Folder = $testLogFolder
        $testNewInputFile.PrintFile.When = 'Always'

        $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

        . $testScript @testParams

        $testHistoryFile = Join-Path $testLogFolder 'Test (Brecht) - PrintHistory.json'
    }
    It 'the worker script is called for the file in the folder' {
        Should -Invoke Invoke-PrintFileScriptHC -Times 1 -Exactly -Scope Describe -ParameterFilter {
            ($FilePath -eq $testResult.FilePath) -and
            ($PrinterName -eq $testInputFile.PrintFile.Printer.Name) -and
            ($PrinterPort -eq $testInputFile.PrintFile.Printer.Port)
        }
    }
    It 'an Excel log file is created' {
        Get-ChildItem $testLogFolder -File -Filter '* - log.xlsx' |
        Should -Not -BeNullOrEmpty
    }
    It 'the print history file is created with the printed file' {
        $testHistoryFile | Should -Exist

        $actual = @(Get-Content $testHistoryFile -Raw | ConvertFrom-Json)

        $actual | Should -Not -BeNullOrEmpty
        @($actual[-1].PrintedFiles).FileName | Should -Contain 'File1.pdf'
    }
    It "an e-mail is sent with subject '1 printed'" {
        Should -Invoke Send-MailKitMessageHC -Times 1 -Exactly -Scope Describe -ParameterFilter {
            ($To -contains 'bob@contoso.com') -and
            ($Subject -eq '1 printed') -and
            ($Priority -eq 'Normal') -and
            ($Attachments -like '*- log.xlsx') -and
            ($Body -like '*Summary of this run*') -and
            ($Body -like '*Print history*')
        }
    }
}

Describe "when 'When' is 'OnlyWhenNotPrinted'" {
    Context 'and the file was already printed' {
        BeforeAll {
            $testLogFolder = New-TestLogFolderHC
            $testHistoryFile = Join-Path $testLogFolder 'Test (Brecht) - PrintHistory.json'

            # Seed the history with the file already printed
            @(
                [PSCustomObject]@{
                    ScriptExecutionDateTime = (Get-Date).AddDays(-1).ToString('o')
                    PrintedFiles            = @(
                        [PSCustomObject]@{
                            FullPath             = $testFile.FullName
                            FileName             = $testFile.Name
                            FileCreationDateTime = $testFile.CreationTime.ToString('o')
                            PrintDateTime        = (Get-Date).AddDays(-1).ToString('o')
                        }
                    )
                }
            ) | ConvertTo-Json -Depth 10 -AsArray |
            Set-Content -LiteralPath $testHistoryFile -Encoding 'utf8'

            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SaveLogFiles.Where.Folder = $testLogFolder
            $testNewInputFile.PrintFile.When = 'OnlyWhenNotPrinted'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams
        }
        It 'the worker script is not called' {
            Should -Invoke Invoke-PrintFileScriptHC -Times 0 -Exactly -Scope Context
        }
        It "an e-mail is sent with subject '0 printed'" {
            Should -Invoke Send-MailKitMessageHC -Times 1 -Exactly -Scope Context -ParameterFilter {
                $Subject -eq '0 printed'
            }
        }
        It 'a run with an empty printed-files array is appended to the history' {
            $actual = @(Get-Content $testHistoryFile -Raw | ConvertFrom-Json)
            @($actual[-1].PrintedFiles).Count | Should -Be 0
        }
    }
    Context 'and the file was not printed before' {
        BeforeAll {
            $testLogFolder = New-TestLogFolderHC

            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SaveLogFiles.Where.Folder = $testLogFolder
            $testNewInputFile.PrintFile.When = 'OnlyWhenNotPrinted'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams
        }
        It 'the worker script is called for the file' {
            Should -Invoke Invoke-PrintFileScriptHC -Times 1 -Exactly -Scope Context -ParameterFilter {
                $FilePath -eq $testResult.FilePath
            }
        }
        It "an e-mail is sent with subject '1 printed'" {
            Should -Invoke Send-MailKitMessageHC -Times 1 -Exactly -Scope Context -ParameterFilter {
                $Subject -eq '1 printed'
            }
        }
    }
}

Describe "the report e-mail is sent according to 'SendMail.When'" {
    Context "'Always' sends an e-mail" {
        It 'even when the folder is empty (nothing printed)' {
            $testLogFolder = New-TestLogFolderHC

            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SaveLogFiles.Where.Folder = $testLogFolder
            $testNewInputFile.Settings.SendMail.When = 'Always'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            Mock Get-FilesInFolderHC { @() }

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Times 1 -Exactly -ParameterFilter {
                $Subject -eq '0 printed'
            }

            $testHistoryFile = Join-Path $testLogFolder 'Test (Brecht) - PrintHistory.json'
            $actual = @(Get-Content $testHistoryFile -Raw | ConvertFrom-Json)
            @($actual[-1].PrintedFiles).Count | Should -Be 0
        }
    }
    Context "'Never' never sends an e-mail" {
        It 'even when a file was printed' {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SaveLogFiles.Where.Folder = (New-TestLogFolderHC)
            $testNewInputFile.Settings.SendMail.When = 'Never'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Exactly 0
        }
    }
    Context "'OnError'" {
        It 'does not send an e-mail when there are no errors' {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SaveLogFiles.Where.Folder = (New-TestLogFolderHC)
            $testNewInputFile.Settings.SendMail.When = 'OnError'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Exactly 0
        }
        It 'sends an e-mail when the worker reports an error' {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SaveLogFiles.Where.Folder = (New-TestLogFolderHC)
            $testNewInputFile.Settings.SendMail.When = 'OnError'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            Mock Invoke-PrintFileScriptHC {
                $r = $testResult.Clone()
                $r.Printed = $false
                $r.Error = 'Boom'
                $r
            }

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Times 1 -Exactly -ParameterFilter {
                $Priority -eq 'High'
            }
        }
    }
    Context "'OnErrorOrAction'" {
        It 'sends an e-mail when a file was printed (an action occurred)' {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SaveLogFiles.Where.Folder = (New-TestLogFolderHC)
            $testNewInputFile.Settings.SendMail.When = 'OnErrorOrAction'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Times 1 -Exactly -ParameterFilter {
                $Subject -eq '1 printed'
            }
        }
        It 'does not send an e-mail when nothing was printed and no errors occurred' {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SaveLogFiles.Where.Folder = (New-TestLogFolderHC)
            $testNewInputFile.Settings.SendMail.When = 'OnErrorOrAction'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            Mock Get-FilesInFolderHC { @() }

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Exactly 0
        }
        It 'sends an e-mail when the worker reports an error' {
            $testNewInputFile = Copy-ObjectHC $testInputFile
            $testNewInputFile.Settings.SaveLogFiles.Where.Folder = (New-TestLogFolderHC)
            $testNewInputFile.Settings.SendMail.When = 'OnErrorOrAction'

            $testNewInputFile | ConvertTo-Json -Depth 10 | Out-File @testOutParams

            Mock Invoke-PrintFileScriptHC {
                $r = $testResult.Clone()
                $r.Printed = $false
                $r.Error = 'Boom'
                $r
            }

            . $testScript @testParams

            Should -Invoke Send-MailKitMessageHC -Times 1 -Exactly -ParameterFilter {
                $Priority -eq 'High'
            }
        }
    }
}
