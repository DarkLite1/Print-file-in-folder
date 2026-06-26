#Requires -Version 7

<#
    .SYNOPSIS
        Print a single file to a network printer.

    .DESCRIPTION
        Sends one file to a network printer over a raw TCP socket (typically
        port 9100). The orchestrator script ('Main.ps1') decides which files
        have to be printed; this script prints exactly one file and returns the
        result.

    .PARAMETER FilePath
        Full path to the file that has to be printed. Can be a local path
        ('C:\Data\Print\file.pdf') or a UNC path
        ('\\server\share\Print\file.pdf').

    .PARAMETER PrinterName
        Name or IP address of the printer.

    .PARAMETER PrinterPort
        TCP port of the printer. Raw (RAW9100) printing typically uses port
        9100.

    .NOTES
        Raw socket printing streams the file bytes to the printer unchanged. It
        works for printer-ready data such as plain text, PCL or PostScript. The
        printer has to understand the file format; a raw job does not render PDF
        or Word documents unless the device supports them directly.
#>

[CmdLetBinding()]
Param (
    [parameter(Mandatory)]
    [String]$FilePath,
    [parameter(Mandatory)]
    [String]$PrinterName,
    [parameter(Mandatory)]
    [Int]$PrinterPort
)

function Out-PrintFileHC {
    <#
        .SYNOPSIS
            Send a file to a printer over a raw TCP socket.

        .DESCRIPTION
            Opens a TCP connection to '<PrinterName>:<PrinterPort>' and streams
            the raw bytes of the file to the printer. This is the equivalent of
            a RAW (port 9100) print job.
    #>
    [CmdletBinding()]
    param (
        [parameter(Mandatory)]
        [String]$FilePath,
        [parameter(Mandatory)]
        [String]$PrinterName,
        [parameter(Mandatory)]
        [Int]$PrinterPort
    )

    $tcpClient = $null
    $networkStream = $null
    $fileStream = $null

    try {
        $tcpClient = [System.Net.Sockets.TcpClient]::new()
        $tcpClient.Connect($PrinterName, $PrinterPort)

        $networkStream = $tcpClient.GetStream()
        $fileStream = [System.IO.File]::Open(
            $FilePath,
            [System.IO.FileMode]::Open,
            [System.IO.FileAccess]::Read,
            [System.IO.FileShare]::ReadWrite
        )

        $fileStream.CopyTo($networkStream)
        $networkStream.Flush()
    }
    finally {
        if ($fileStream) { $fileStream.Dispose() }
        if ($networkStream) { $networkStream.Dispose() }
        if ($tcpClient) { $tcpClient.Dispose() }
    }
}

try {
    $ErrorActionPreference = 'Stop'

    $result = @{
        DateTime         = Get-Date
        FilePath         = $FilePath
        FileName         = $null
        FileCreationDate = $null
        Printer          = $PrinterName
        PrinterPort      = $PrinterPort
        Actions          = @()
        Info             = @()
        Error            = $null
        Printed          = $false
    }

    #region Test file exists
    Write-Verbose "Test file '$FilePath' exists"

    if (-not (Test-Path -LiteralPath $FilePath -PathType 'Leaf')) {
        throw "File '$FilePath' not found"
    }

    $item = Get-Item -LiteralPath $FilePath

    $result.FileName = $item.Name
    $result.FileCreationDate = $item.CreationTime
    #endregion

    #region Print document
    Write-Verbose "Print file '$($item.Name)' on printer '$PrinterName'"

    Out-PrintFileHC -FilePath $item.FullName -PrinterName $PrinterName -PrinterPort $PrinterPort

    $result.Actions += "Printed file '$($item.Name)'"
    #endregion

    $result.Printed = $true
}
catch {
    Write-Warning "Failed: $_"
    $result.Error = $_
}
finally {
    $result
}
