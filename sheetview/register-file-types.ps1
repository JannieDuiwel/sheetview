<#
.SYNOPSIS
    Register or unregister SheetView as a handler for spreadsheet files.
.DESCRIPTION
    Writes per-user entries under HKCU:\Software\Classes. No admin rights are
    needed and nothing outside the current user's profile is touched. Excel is
    left installed and untouched; this only adds SheetView to the "Open with"
    list for the extensions you pass.
.EXAMPLE
    .\register-file-types.ps1 -WhatIf
.EXAMPLE
    .\register-file-types.ps1 -Extensions .csv
.EXAMPLE
    .\register-file-types.ps1 -Unregister
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string[]]$Extensions = @('.csv', '.xls', '.xlsx'),
    [switch]$Unregister
)

$ErrorActionPreference = 'Stop'

$launcher = Join-Path $PSScriptRoot 'launcher.pyw'
$progId = 'SheetView.Spreadsheet'
$classes = 'HKCU:\Software\Classes'

if (-not (Test-Path $launcher)) {
    throw "Launcher not found at $launcher"
}

if ($Unregister) {
    foreach ($ext in $Extensions) {
        $key = Join-Path $classes "$ext\OpenWithProgids"
        if (Test-Path $key) {
            if ($PSCmdlet.ShouldProcess($key, "Remove $progId")) {
                Remove-ItemProperty -Path $key -Name $progId -ErrorAction SilentlyContinue
            }
        }
    }
    $progKey = Join-Path $classes $progId
    if (Test-Path $progKey) {
        if ($PSCmdlet.ShouldProcess($progKey, 'Remove')) {
            Remove-Item -Path $progKey -Recurse -Force
        }
    }
    Write-Host 'SheetView unregistered.'
    Write-Host 'Pick your preferred default again via Open with > Choose another app.'
    return
}

$pythonw = (Get-Command pythonw.exe -ErrorAction SilentlyContinue).Source
if (-not $pythonw) {
    $pythonw = (Get-Command python.exe -ErrorAction SilentlyContinue).Source
}
if (-not $pythonw) {
    throw 'Neither pythonw.exe nor python.exe is on PATH.'
}

$command = '"{0}" "{1}" "%1"' -f $pythonw, $launcher

if ($PSCmdlet.ShouldProcess("$classes\$progId", 'Create ProgID')) {
    New-Item -Path (Join-Path $classes "$progId\shell\open\command") -Force | Out-Null
    Set-ItemProperty -Path (Join-Path $classes $progId) -Name '(Default)' -Value 'Spreadsheet (SheetView)'
    Set-ItemProperty -Path (Join-Path $classes "$progId\shell\open\command") -Name '(Default)' -Value $command
}

foreach ($ext in $Extensions) {
    $key = Join-Path $classes "$ext\OpenWithProgids"
    if ($PSCmdlet.ShouldProcess($key, "Offer $progId")) {
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -Path $key -Name $progId -Value ([byte[]]@()) -Type None
    }
}

Write-Host "SheetView registered for: $($Extensions -join ', ')"
Write-Host "Command: $command"
Write-Host ''
Write-Host 'SheetView now appears under right-click > Open with. To make it the'
Write-Host 'default for an extension: right-click a file > Open with > Choose'
Write-Host 'another app > SheetView > Always use this app.'
