#Requires -Version 7
#Requires -Modules ImportExcel

<#
    .SYNOPSIS
        Print files found in a local or network folder.

    .DESCRIPTION
        This script is intended to be triggered by a scheduled task to
        periodically print files found in a regular folder (local path or UNC
        share).

        Depending on 'PrintFile.When' the script either prints every file in
        the folder on each run ('Always'), or only files that have not been
        printed before ('OnlyWhenNotPrinted'). Printed files are tracked in a
        small JSON history file so the same file is not printed twice and so a
        report can show what was printed over the last 60 days, including runs
        where nothing was printed.

        The script is self-contained: it has no dependency on internal
        'Toolbox.*' modules. The only external module is 'ImportExcel', used to
        write the per-run Excel log. E-mail is sent with MailKit/MimeKit.

    .PARAMETER ConfigurationJsonFile
        Path to the .json configuration file. See 'Example.json' for the full
        schema and 'README.md' for field documentation.

    .PARAMETER ScriptPath
        Internal paths used by the script. 'PrintFile' points to the worker
        script that prints a single file.
#>

[CmdLetBinding()]
Param (
    [Parameter(Mandatory)]
    [String]$ConfigurationJsonFile,
    [HashTable]$ScriptPath = @{
        PrintFile = "$PSScriptRoot\Print file.ps1"
    }
)

Begin {
    #region Embedded helper functions (no Toolbox dependency)
    function Get-StringValueHC {
        <#
            .SYNOPSIS
                Resolve a string value that may be a literal or an
                'ENV:'-prefixed reference to an environment variable.
        #>
        [CmdletBinding()]
        param([String]$Name)

        if ([string]::IsNullOrWhiteSpace($Name)) {
            return $null
        }
        elseif ($Name.StartsWith('ENV:', [System.StringComparison]::OrdinalIgnoreCase)) {
            $envVariableName = $Name.Substring(4).Trim()

            if ([string]::IsNullOrWhiteSpace($envVariableName)) {
                throw "No environment variable name given after 'ENV:'."
            }

            $envStringValue = [System.Environment]::GetEnvironmentVariable($envVariableName)

            if ($null -ne $envStringValue) {
                return $envStringValue
            }
            else {
                throw "Environment variable '$envVariableName' not found."
            }
        }
        else {
            return $Name
        }
    }

    function ConvertTo-HtmlEncodedHC {
        param([String]$Text)
        if ($null -eq $Text) { return '' }
        $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')
    }

    function ConvertTo-HtmlListHC {
        <#
            .SYNOPSIS
                Convert a list of strings into a simple HTML unordered list.
        #>
        [CmdletBinding()]
        param(
            [Parameter(ValueFromPipeline)]
            [String[]]$Items
        )
        begin {
            $all = [System.Collections.Generic.List[String]]::new()
        }
        process {
            foreach ($item in $Items) {
                if ($item) { $all.Add($item) }
            }
        }
        end {
            if ($all.Count) {
                '<ul>' + (($all | ForEach-Object { "<li>$_</li>" }) -join '') + '</ul>'
            }
        }
    }

    function Write-Log {
        <#
            .SYNOPSIS
                Write a log line to the log file and (optionally) the Windows
                event log.
        #>
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)]
            [String]$Message,
            [ValidateSet('Information', 'Warning', 'Error', 'Verbose')]
            [String]$Type = 'Information',
            [Switch]$Detail
        )

        switch ($Type) {
            'Warning' { Write-Warning $Message }
            'Verbose' { Write-Verbose $Message }
            'Error' { Write-Verbose "ERROR: $Message" }
            default { Write-Verbose $Message }
        }

        #region Log file
        if (
            $script:LogFilePath -and
            (-not $Detail -or $script:Detailed)
        ) {
            try {
                $line = '{0} [{1}] {2}' -f
                (Get-Date -Format 's'), $Type.ToUpper(), $Message
                Add-Content -LiteralPath $script:LogFilePath -Value $line -Encoding 'utf8'
            }
            catch {
                Write-Warning "Failed writing to log file: $_"
            }
        }
        #endregion

        #region Event log
        if ($script:EventLogEnabled -and $Type -ne 'Verbose') {
            try {
                if (-not [System.Diagnostics.EventLog]::SourceExists($script:ScriptName)) {
                    [System.Diagnostics.EventLog]::CreateEventSource(
                        $script:ScriptName, $script:EventLogName
                    )
                }
                $entryType = switch ($Type) {
                    'Error' { [System.Diagnostics.EventLogEntryType]::Error }
                    'Warning' { [System.Diagnostics.EventLogEntryType]::Warning }
                    default { [System.Diagnostics.EventLogEntryType]::Information }
                }
                [System.Diagnostics.EventLog]::WriteEntry(
                    $script:ScriptName, $Message, $entryType
                )
            }
            catch {
                Write-Warning "Failed writing to event log: $_"
            }
        }
        #endregion
    }

    function Get-FilesInFolderHC {
        <#
            .SYNOPSIS
                Return the files (not folders) found in a folder.
        #>
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)]
            [String]$Path
        )

        if (-not (Test-Path -LiteralPath $Path -PathType 'Container')) {
            throw "Folder '$Path' not found"
        }

        Get-ChildItem -LiteralPath $Path -File
    }

    function Get-FileKeyHC {
        <#
            .SYNOPSIS
                Build a stable de-duplication key from a file's full path and
                its creation date.
        #>
        [CmdletBinding()]
        param(
            $FullPath,
            $CreationDateTime
        )
        # Normalize to absolute UTC ticks so the key is independent of how the
        # date round-trips through JSON (string vs. [DateTime], local vs. UTC).
        $dt = [DateTime]$CreationDateTime
        '{0}|{1}' -f $FullPath, $dt.ToUniversalTime().Ticks
    }

    function Get-PrintHistoryHC {
        <#
            .SYNOPSIS
                Read the print history JSON file. Returns an empty array when
                the file does not exist yet.
        #>
        [CmdletBinding()]
        param()

        if (-not $script:HistoryFilePath) { return @() }
        if (-not (Test-Path -LiteralPath $script:HistoryFilePath -PathType 'Leaf')) {
            return @()
        }

        try {
            $raw = Get-Content -LiteralPath $script:HistoryFilePath -Raw -Encoding 'utf8'
            if ([string]::IsNullOrWhiteSpace($raw)) { return @() }
            @($raw | ConvertFrom-Json)
        }
        catch {
            Write-Warning "Failed reading print history '$($script:HistoryFilePath)': $_"
            @()
        }
    }

    function Save-PrintHistoryHC {
        <#
            .SYNOPSIS
                Write the print history JSON file.
        #>
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)]
            [AllowEmptyCollection()]
            [Object[]]$History
        )

        $json = $History | ConvertTo-Json -Depth 10 -AsArray
        Set-Content -LiteralPath $script:HistoryFilePath -Value $json -Encoding 'utf8'
    }

    function Build-PrintHistoryTableHC {
        <#
            .SYNOPSIS
                Build an HTML table with the print history of the last N days.
        #>
        [CmdletBinding()]
        param(
            [Object[]]$History,
            [Int]$Days = 60
        )

        $cutoff = (Get-Date).AddDays(-$Days)

        $records = @($History) | Where-Object {
            try { [DateTime]$_.ScriptExecutionDateTime -ge $cutoff } catch { $false }
        } | Sort-Object { [DateTime]$_.ScriptExecutionDateTime } -Descending

        if (-not $records) {
            return "<p><i>No script executions in the last $Days days.</i></p>"
        }

        $rows = foreach ($rec in $records) {
            $exec = ([DateTime]$rec.ScriptExecutionDateTime).ToString('yyyy-MM-dd HH:mm')

            $printedFiles = @($rec.PrintedFiles)

            $filesCell = if ($printedFiles.Count) {
                (
                    $printedFiles | ForEach-Object {
                        '{0} <span class="muted">(printed {1})</span>' -f
                        (ConvertTo-HtmlEncodedHC $_.FileName),
                        ([DateTime]$_.PrintDateTime).ToString('HH:mm:ss')
                    }
                ) -join '<br>'
            }
            else {
                '<i class="muted">Nothing printed</i>'
            }

            "<tr><td>$exec</td><td>$filesCell</td></tr>"
        }

        "<table>
            <tr><th>Execution</th><th>Printed files</th></tr>
            $($rows -join '')
        </table>"
    }

    function Get-MailDocumentHC {
        <#
            .SYNOPSIS
                Wrap an HTML fragment in a complete, styled HTML document.
        #>
        [CmdletBinding()]
        param(
            [String]$Header,
            [String]$Body
        )

        @"
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
    body { font-family: 'Segoe UI', Verdana, Arial, sans-serif; font-size: 14px; color: #1c1c1c; }
    h1 { font-size: 18px; margin-bottom: 4px; }
    h3 { font-size: 15px; margin: 16px 0 6px 0; }
    table { border-collapse: collapse; margin: 4px 0; }
    th, td { border: 1px solid #ddd; padding: 6px 10px; text-align: left; vertical-align: top; }
    th { background: #f3f3f3; }
    .muted { color: #888; font-size: 12px; }
</style>
</head>
<body>
$(if ($Header) { "<h1>$Header</h1>" })
$Body
</body>
</html>
"@
    }

    function Send-MailKitMessageHC {
        <#
            .SYNOPSIS
                Send an HTML e-mail through an SMTP server using
                MailKit/MimeKit.
        #>
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)][string]$MailKitAssemblyPath,
            [Parameter(Mandatory)][string]$MimeKitAssemblyPath,
            [Parameter(Mandatory)][string]$SmtpServerName,
            [Parameter(Mandatory)][int]$SmtpPort,
            [Parameter(Mandatory)][string]$Body,
            [Parameter(Mandatory)][string]$Subject,
            [Parameter(Mandatory)][string]$From,
            [string]$FromDisplayName,
            [string[]]$To,
            [string[]]$Bcc,
            [ValidateSet('High', 'Normal', 'Low')]
            [string]$Priority = 'Normal',
            [string[]]$Attachments,
            [ValidateSet('None', 'Auto', 'SslOnConnect', 'StartTls', 'StartTlsWhenAvailable')]
            [string]$SmtpConnectionType = 'None',
            [PSCredential]$Credential
        )

        foreach ($assembly in @(
                [PSCustomObject]@{ Name = 'MimeKit'; Path = $MimeKitAssemblyPath },
                [PSCustomObject]@{ Name = 'MailKit'; Path = $MailKitAssemblyPath }
            )) {
            if ([string]::IsNullOrWhiteSpace($assembly.Path)) {
                throw "The $($assembly.Name) assembly path is not set. Provide the full path to $($assembly.Name).dll (e.g. via the configuration file or its environment variable)."
            }
            try {
                Add-Type -Path $assembly.Path -ErrorAction Stop
            }
            catch {
                throw "Failed to load the $($assembly.Name) assembly from '$($assembly.Path)'. $($_.Exception.Message) Verify the path is correct and that the MimeKit and MailKit NuGet packages are installed."
            }
        }

        $attachmentStreams = [System.Collections.Generic.List[System.IO.Stream]]::new()
        $smtp = $null

        try {
            $message = New-Object MimeKit.MimeMessage
            $fromAddress = New-Object MimeKit.MailboxAddress($FromDisplayName, $From)
            $message.From.Add($fromAddress)

            foreach ($t in $To) {
                $message.To.Add([MimeKit.MailboxAddress]::Parse($t))
            }
            foreach ($b in $Bcc) {
                $message.Bcc.Add([MimeKit.MailboxAddress]::Parse($b))
            }

            $message.Subject = $Subject

            switch ($Priority) {
                'High' { $message.Headers.Add('X-Priority', '1 (Highest)') }
                'Normal' { $message.Headers.Add('X-Priority', '3 (Normal)') }
                'Low' { $message.Headers.Add('X-Priority', '5 (Lowest)') }
            }

            $bodyPart = New-Object MimeKit.TextPart('html')
            $bodyPart.Text = $Body

            $attachmentParts = @(
                foreach ($path in $Attachments) {
                    if (Test-Path $path) {
                        $file = New-Object MimeKit.MimePart
                        $stream = [System.IO.File]::OpenRead($path)
                        $attachmentStreams.Add($stream)
                        $file.Content = New-Object MimeKit.MimeContent($stream)
                        $file.FileName = [System.IO.Path]::GetFileName($path)
                        $file.ContentDisposition = New-Object MimeKit.ContentDisposition
                        $file.ContentTransferEncoding = [MimeKit.ContentEncoding]::Base64
                        $file
                    }
                }
            )

            if ($attachmentParts.Count -gt 0) {
                $bodyContainer = New-Object MimeKit.Multipart 'mixed'
                $bodyContainer.Add($bodyPart)
                foreach ($file in $attachmentParts) {
                    $bodyContainer.Add($file)
                }
                $message.Body = $bodyContainer
            }
            else {
                $message.Body = $bodyPart
            }

            $smtp = New-Object MailKit.Net.Smtp.SmtpClient
            $smtp.Connect($SmtpServerName, $SmtpPort, [MailKit.Security.SecureSocketOptions]::$SmtpConnectionType)

            if ($Credential) {
                $smtp.Authenticate($Credential.UserName, $Credential.GetNetworkCredential().Password)
            }

            $smtp.Send($message)
        }
        finally {
            if ($smtp) {
                $smtp.Disconnect($true)
                $smtp.Dispose()
            }
            foreach ($stream in $attachmentStreams) {
                if ($stream) { $stream.Dispose() }
            }
        }
    }

    function Send-FailureMailHC {
        <#
            .SYNOPSIS
                Send a high-priority failure e-mail, but only when the mail
                configuration has already been validated.
        #>
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)]
            [String]$Message
        )

        if (-not $script:MailReady) {
            Write-Warning 'Cannot send failure e-mail: mail configuration not available yet'
            return
        }
        if ($script:MailWhen -eq 'Never') {
            Write-Warning "Not sending failure e-mail because 'Settings.SendMail.When' is 'Never'"
            return
        }

        $body = Get-MailDocumentHC -Header $script:ScriptName -Body (
            "<p>The script failed with the following error:</p>" +
            (@($Message) | ConvertTo-HtmlListHC)
        )

        $params = $script:MailParamsBase.Clone()
        $params.Subject = 'FAILURE'
        $params.Priority = 'High'
        $params.Body = $body

        Send-MailKitMessageHC @params
    }

    function Invoke-PrintFileScriptHC {
        <#
            .SYNOPSIS
                Print a single file by calling the worker script.
        #>
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)]
            [String]$FilePath,
            [Parameter(Mandatory)]
            [String]$PrinterName,
            [Parameter(Mandatory)]
            [Int]$PrinterPort
        )

        & $scriptPathItem.PrintFile -FilePath $FilePath -PrinterName $PrinterName -PrinterPort $PrinterPort
    }

    function Invoke-LogCleanupHC {
        <#
            .SYNOPSIS
                Remove timestamped log files older than N days. The print
                history file is never removed.
        #>
        [CmdletBinding()]
        param()

        try {
            $days = $jsonFileContent.Settings.SaveLogFiles.DeleteLogsAfterDays
            if (-not $days -or ([int]$days) -le 0) { return }
            if (-not $logFolderItem) { return }

            $cutoff = (Get-Date).AddDays( - ([int]$days))

            Get-ChildItem -LiteralPath $logFolderItem.FullName -File |
            Where-Object {
                ($_.Name -notlike '*PrintHistory.json') -and
                ($_.LastWriteTime -lt $cutoff)
            } |
            Remove-Item -Force -ErrorAction 'SilentlyContinue'
        }
        catch {
            Write-Warning "Failed cleaning up old log files: $_"
        }
    }
    #endregion

    Try {
        $scriptStartTime = Get-Date
        $Error.Clear()

        $script:LogFilePath = $null
        $script:HistoryFilePath = $null
        $script:EventLogEnabled = $false
        $script:Detailed = $false
        $script:MailReady = $false

        #region Test ScriptPath exists
        $scriptPathItem = @{}

        $ScriptPath.GetEnumerator().ForEach(
            {
                try {
                    $key = $_.Key
                    $value = $_.Value

                    $params = @{
                        Path        = $value
                        ErrorAction = 'Stop'
                    }
                    $scriptPathItem[$key] = (Get-Item @params).FullName
                }
                catch {
                    throw "ScriptPath.$key '$value' not found"
                }
            }
        )
        #endregion

        #region Import .json file
        Write-Verbose "Import .json file '$ConfigurationJsonFile'"

        $params = @{
            LiteralPath = $ConfigurationJsonFile
            Raw         = $true
            ErrorAction = 'Stop'
            Encoding    = 'UTF8'
        }
        $jsonFileContent = Get-Content @params | ConvertFrom-Json
        #endregion

        #region Test ScriptName and event log (needed for logging)
        try {
            if (-not $jsonFileContent.Settings) {
                throw "Property 'Settings' not found"
            }
            if (-not $jsonFileContent.Settings.ScriptName) {
                throw "Property 'Settings.ScriptName' not found"
            }
            $script:ScriptName = $jsonFileContent.Settings.ScriptName

            if (-not $jsonFileContent.Settings.SaveInEventLog) {
                throw "Property 'Settings.SaveInEventLog' not found"
            }
            if ($jsonFileContent.Settings.SaveInEventLog.Save -eq $true) {
                $eventLogName = Get-StringValueHC $jsonFileContent.Settings.SaveInEventLog.LogName
                if (-not $eventLogName) {
                    throw "Property 'Settings.SaveInEventLog.LogName' not found"
                }
                $script:EventLogEnabled = $true
                $script:EventLogName = $eventLogName
            }
        }
        catch {
            throw "Input file '$ConfigurationJsonFile': $_"
        }
        #endregion

        #region Test and resolve SendMail (so failure mails are possible)
        try {
            $sendMail = $jsonFileContent.Settings.SendMail
            if (-not $sendMail) {
                throw "Property 'Settings.SendMail' not found"
            }

            $mailFrom = Get-StringValueHC $sendMail.From
            if (-not $mailFrom) {
                throw "Property 'Settings.SendMail.From' not found"
            }

            $mailTo = @($sendMail.To | Where-Object { $_ })
            $mailBcc = @($sendMail.Bcc | Where-Object { $_ })
            if ((-not $mailTo) -and (-not $mailBcc)) {
                throw "Property 'Settings.SendMail.To' or 'Settings.SendMail.Bcc' must contain at least one address"
            }

            $smtp = $sendMail.Smtp
            if (-not $smtp) {
                throw "Property 'Settings.SendMail.Smtp' not found"
            }

            $smtpServer = Get-StringValueHC $smtp.ServerName
            if (-not $smtpServer) {
                throw "Property 'Settings.SendMail.Smtp.ServerName' not found"
            }

            $smtpPortValue = Get-StringValueHC $smtp.Port
            if (-not $smtpPortValue) {
                throw "Property 'Settings.SendMail.Smtp.Port' not found"
            }
            $smtpPort = [Int]$smtpPortValue

            $smtpConnectionType = Get-StringValueHC $smtp.ConnectionType
            if (-not $smtpConnectionType) { $smtpConnectionType = 'None' }

            $smtpUser = Get-StringValueHC $smtp.UserName
            $smtpPass = Get-StringValueHC $smtp.Password

            $assemblyPath = $sendMail.AssemblyPath
            if (-not $assemblyPath) {
                throw "Property 'Settings.SendMail.AssemblyPath' not found"
            }
            $mailKitPath = Get-StringValueHC $assemblyPath.MailKit
            if (-not $mailKitPath) {
                throw "Property 'Settings.SendMail.AssemblyPath.MailKit' not found"
            }
            $mimeKitPath = Get-StringValueHC $assemblyPath.MimeKit
            if (-not $mimeKitPath) {
                throw "Property 'Settings.SendMail.AssemblyPath.MimeKit' not found"
            }

            $mailFromDisplayName = Get-StringValueHC $sendMail.FromDisplayName

            if (-not $sendMail.When) {
                throw "Property 'Settings.SendMail.When' not found"
            }
            if ($sendMail.When -notMatch '^OnError$|^OnErrorOrAction$|^Always$|^Never$') {
                throw "Property 'Settings.SendMail.When' with value '$($sendMail.When)' is not valid. Accepted values are 'OnError', 'OnErrorOrAction', 'Always' or 'Never'"
            }
            $script:MailWhen = $sendMail.When

            $script:MailSubjectCfg = $sendMail.Subject
            $script:MailBodyCfg = $sendMail.Body

            $script:MailParamsBase = @{
                MailKitAssemblyPath = $mailKitPath
                MimeKitAssemblyPath = $mimeKitPath
                SmtpServerName      = $smtpServer
                SmtpPort            = $smtpPort
                SmtpConnectionType  = $smtpConnectionType
                From                = $mailFrom
                To                  = $mailTo
                Bcc                 = $mailBcc
            }
            if ($mailFromDisplayName) {
                $script:MailParamsBase.FromDisplayName = $mailFromDisplayName
            }
            if ($smtpUser -and $smtpPass) {
                $securePass = ConvertTo-SecureString $smtpPass -AsPlainText -Force
                $script:MailParamsBase.Credential = [PSCredential]::new($smtpUser, $securePass)
            }

            $script:MailReady = $true
        }
        catch {
            throw "Input file '$ConfigurationJsonFile': $_"
        }
        #endregion

        #region Create log folder and log file names
        try {
            if (-not $jsonFileContent.Settings.SaveLogFiles) {
                throw "Property 'Settings.SaveLogFiles' not found"
            }
            $logFolderPath = Get-StringValueHC $jsonFileContent.Settings.SaveLogFiles.Where.Folder
            if (-not $logFolderPath) {
                throw "Property 'Settings.SaveLogFiles.Where.Folder' not found"
            }

            $logFolderItem = New-Item -Path $logFolderPath -ItemType 'Directory' -Force -ErrorAction 'Stop'

            $script:Detailed = [Boolean]$jsonFileContent.Settings.SaveLogFiles.Detailed

            $logStem = '{0} - {1}' -f
            (Get-Date -Format 'yyyy_MM_dd_HHmm_(dddd)'), $script:ScriptName
            $logFile = Join-Path $logFolderItem.FullName $logStem

            $script:LogFilePath = "$logFile - log.txt"
            $script:HistoryFilePath = Join-Path $logFolderItem.FullName (
                '{0} - PrintHistory.json' -f $script:ScriptName
            )
        }
        catch {
            throw "Failed creating the log folder: $_"
        }
        #endregion

        Write-Log -Type 'Information' -Message 'Script started'

        #region Test and resolve PrintFile
        try {
            $printFile = $jsonFileContent.PrintFile
            if (-not $printFile) {
                throw "Property 'PrintFile' not found"
            }

            $printFolder = Get-StringValueHC $printFile.Folder
            if (-not $printFolder) {
                throw "Property 'PrintFile.Folder' not found"
            }

            if (-not $printFile.Printer) {
                throw "Property 'PrintFile.Printer' not found"
            }
            @('Name', 'Port').Where(
                { -not $printFile.Printer.$_ }
            ).foreach(
                { throw "Property 'PrintFile.Printer.$_' not found" }
            )

            if (-not $printFile.When) {
                throw "Property 'PrintFile.When' not found"
            }
            if ($printFile.When -notMatch '^OnlyWhenNotPrinted$|^Always$') {
                throw "Property 'PrintFile.When' with value '$($printFile.When)' is not valid. Accepted values are 'OnlyWhenNotPrinted' or 'Always'"
            }

            $printerName = $printFile.Printer.Name
            $printerPort = $printFile.Printer.Port
            $printWhen = $printFile.When
        }
        catch {
            throw "Input file '$ConfigurationJsonFile': $_"
        }
        #endregion
    }
    Catch {
        Write-Warning $_
        Send-FailureMailHC -Message "$_"
        Write-Log -Type 'Error' -Message "FAILURE:`n`n- $_"
        Exit 1
    }
}
Process {
    Try {
        $now = Get-Date

        #region Read print history
        $history = @(Get-PrintHistoryHC)
        #endregion

        #region Get files in folder
        $filesInFolder = @(Get-FilesInFolderHC -Path $printFolder)

        Write-Log -Type 'Information' -Message (
            "Found {0} file(s) in folder '{1}'" -f $filesInFolder.Count, $printFolder
        )
        #endregion

        #region Determine files to print
        $printedKeys = [System.Collections.Generic.HashSet[String]]::new()

        foreach ($record in $history) {
            foreach ($printed in @($record.PrintedFiles)) {
                $null = $printedKeys.Add(
                    (Get-FileKeyHC -FullPath $printed.FullPath -CreationDateTime $printed.FileCreationDateTime)
                )
            }
        }

        $filesToPrint = if ($printWhen -eq 'Always') {
            $filesInFolder
        }
        else {
            @(
                $filesInFolder | Where-Object {
                    -not $printedKeys.Contains(
                        (Get-FileKeyHC -FullPath $_.FullName -CreationDateTime $_.CreationTime)
                    )
                }
            )
        }
        $filesToPrint = @($filesToPrint)

        Write-Log -Detail -Type 'Information' -Message (
            "{0} file(s) to print ('When' = '{1}')" -f $filesToPrint.Count, $printWhen
        )
        #endregion

        #region Print files
        $results = @(
            foreach ($file in $filesToPrint) {
                Write-Log -Type 'Information' -Message "Print file '$($file.FullName)'"
                Invoke-PrintFileScriptHC -FilePath $file.FullName -PrinterName $printerName -PrinterPort $printerPort
            }
        )
        #endregion

        #region Build and save this run's history record
        $printedThisRun = @(
            foreach ($result in $results) {
                if ($result.Printed) {
                    [PSCustomObject]@{
                        FullPath             = $result.FilePath
                        FileName             = $result.FileName
                        FileCreationDateTime = ([DateTime]$result.FileCreationDate).ToString('o')
                        PrintDateTime        = ([DateTime]$result.DateTime).ToString('o')
                    }
                }
            }
        )

        $executionRecord = [PSCustomObject]@{
            ScriptExecutionDateTime = $now.ToString('o')
            PrintedFiles            = $printedThisRun
        }

        $history = @($history) + $executionRecord

        Save-PrintHistoryHC -History $history
        #endregion

        $script:Results = $results
        $script:History = $history
    }
    Catch {
        Write-Warning $_
        Send-FailureMailHC -Message "$_"
        Write-Log -Type 'Error' -Message "FAILURE:`n`n- $_"
        Exit 1
    }
}
End {
    try {
        $results = @($script:Results)
        $history = @($script:History)

        #region Counters
        $counter = @{
            FilesPrinted = ($results | Where-Object { $_.Printed } | Measure-Object).Count
            Errors       = ($results | Where-Object { $_.Error } | Measure-Object).Count
        }
        #endregion

        #region Create system error html list
        $countSystemErrors = ($Error.Exception.Message | Measure-Object).Count

        $systemErrorsHtmlList = if ($countSystemErrors) {
            "<p>Detected <b>{0} system error{1}</b>:{2}</p>" -f $countSystemErrors,
            $(if ($countSystemErrors -ne 1) { 's' }),
            $(
                $errorList = $Error.Exception.Message | Where-Object { $_ }
                $errorList | ConvertTo-HtmlListHC

                $errorList.foreach(
                    {
                        Write-Log -Type 'Error' -Message "System error: $_"
                    }
                )
            )
        }

        $counter.Errors += $countSystemErrors
        #endregion

        #region Create summary HTML table
        $summaryTable = "
        <table>
            <tr>
                <th>Printed files</th>
                <td>$($counter.FilesPrinted)</td>
            </tr>
            $(
                if ($counter.Errors) {
                    "<tr><th>Errors</th><td>$($counter.Errors)</td></tr>"
                }
            )
        </table>"
        #endregion

        #region Create history HTML table (last 60 days)
        $historyTable = Build-PrintHistoryTableHC -History $history -Days 60
        #endregion

        #region Create Excel objects
        # Build via member access so it works whether a result is a hashtable
        # or a PSCustomObject (Select-Object does not project hashtable keys).
        $exportToExcel = foreach ($result in $results) {
            [PSCustomObject]@{
                DateTime         = $result.DateTime
                FileName         = $result.FileName
                FilePath         = $result.FilePath
                FileCreationDate = $result.FileCreationDate
                When             = $printWhen
                Printed          = $result.Printed
                Actions          = ($result.Actions -join ', ')
                Info             = ($result.Info -join ', ')
                Error            = $result.Error
            }
        }
        $exportToExcel = @($exportToExcel)
        #endregion

        $attachments = @()

        #region Create Excel file
        if ($exportToExcel) {
            $excelParams = @{
                Path          = "$logFile - log.xlsx"
                TableName     = 'Overview'
                WorksheetName = 'Overview'
                FreezeTopRow  = $true
                AutoSize      = $true
                Verbose       = $false
            }

            Write-Log -Type 'Information' -Message (
                "Export {0} row(s) to Excel sheet '{1}'" -f
                @($exportToExcel).Count, $excelParams.WorksheetName
            )

            $exportToExcel | Export-Excel @excelParams

            $attachments += $excelParams.Path
        }
        #endregion

        #region Mail subject and priority
        $subject = if ($script:MailSubjectCfg) {
            $script:MailSubjectCfg
        }
        else {
            $s = "$($counter.FilesPrinted) printed"
            if ($counter.Errors) {
                $s += ', {0} error{1}' -f $counter.Errors,
                $(if ($counter.Errors -ne 1) { 's' })
            }
            $s
        }

        $priority = if ($counter.Errors) { 'High' } else { 'Normal' }
        #endregion

        #region Mail body
        $bodyFragment = ''
        if ($script:MailBodyCfg) {
            $bodyFragment += "<p>$($script:MailBodyCfg)</p>"
        }
        $bodyFragment += $systemErrorsHtmlList
        $bodyFragment += '<h3>Summary of this run</h3>' + $summaryTable
        $bodyFragment += '<h3>Print history (last 60 days)</h3>' + $historyTable
        if ($attachments) {
            $bodyFragment += "<p><i>* See the attachment for details of this run.</i></p>"
        }

        $mailBody = Get-MailDocumentHC -Header $script:ScriptName -Body $bodyFragment
        #endregion

        #region Save mail to disk
        try {
            Set-Content -LiteralPath "$logFile - Mail.html" -Value $mailBody -Encoding 'utf8'
        }
        catch {
            Write-Warning "Failed saving mail to disk: $_"
        }
        #endregion

        #region Send mail (based on Settings.SendMail.When)
        $sendReport = switch ($script:MailWhen) {
            'Never' { $false }
            'Always' { $true }
            'OnError' { $counter.Errors -gt 0 }
            'OnErrorOrAction' { ($counter.Errors -gt 0) -or ($counter.FilesPrinted -gt 0) }
            default { $true }
        }

        if ($sendReport) {
            Write-Log -Type 'Information' -Message "Send e-mail to the user (When = '$($script:MailWhen)')"

            $mailParams = $script:MailParamsBase.Clone()
            $mailParams.Subject = $subject
            $mailParams.Priority = $priority
            $mailParams.Body = $mailBody
            if ($attachments) {
                $mailParams.Attachments = $attachments
            }

            Send-MailKitMessageHC @mailParams
        }
        else {
            Write-Log -Type 'Information' -Message "No e-mail sent (When = '$($script:MailWhen)', printed = $($counter.FilesPrinted), errors = $($counter.Errors))"
        }
        #endregion
    }
    catch {
        Write-Warning $_
        Send-FailureMailHC -Message "$_"
        Write-Log -Type 'Error' -Message "FAILURE:`n`n- $_"
        Exit 1
    }
    finally {
        Invoke-LogCleanupHC
        Write-Log -Type 'Information' -Message 'Script ended'
    }
}
