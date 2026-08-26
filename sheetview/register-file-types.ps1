<#
.SYNOPSIS
    Register or unregister SheetView as a handler for spreadsheet files.
.DESCRIPTION
    Writes per-user entries under HKCU:\Software\Classes. No admin rights are
    needed and nothing outside the current user's profile is touched.

    By default this only adds SheetView to the "Open with" list. That is enough
    ONLY when something else already owns the extension and you want to promote
    SheetView through Explorer. If the extension has no handler at all, being
    listed does nothing and Windows keeps asking what to open the file with --
    pass -SetDefault to also make SheetView the handler for double-clicks.

    -SetDefault never touches UserChoice: that key is hash-protected by Windows
    and writing it directly is what gets flagged as association hijacking. It
    sets the per-user default instead, which Windows honours when no explicit
    UserChoice exists. Where one does exist, the script says so and leaves it.
.EXAMPLE
    .\register-file-types.ps1 -WhatIf
.EXAMPLE
    .\register-file-types.ps1 -SetDefault
.EXAMPLE
    .\register-file-types.ps1 -Extensions .csv -SetDefault
.EXAMPLE
    .\register-file-types.ps1 -Unregister
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string[]]$Extensions = @('.csv', '.xls', '.xlsx'),
    [switch]$SetDefault,
    [switch]$Unregister
)

function Get-UserChoiceProgId {
    <#
        The handler Windows actually honours, when the user has picked one.
        It outranks anything under HKCU:\Software\Classes.
    #>
    param([string]$Extension)
    $key = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$Extension\UserChoice"
    if (-not (Test-Path $key)) { return $null }
    return (Get-ItemProperty $key -ErrorAction SilentlyContinue).ProgId
}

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
        # Release the extension only if we are the ones holding it.
        $extKey = Join-Path $classes $ext
        if (Test-Path $extKey) {
            $current = try { (Get-ItemProperty $extKey -Name '(Default)' -ErrorAction Stop).'(Default)' } catch { $null }
            if ($current -eq $progId) {
                if ($PSCmdlet.ShouldProcess($extKey, 'Release default handler')) {
                    Remove-ItemProperty -Path $extKey -Name '(Default)' -ErrorAction SilentlyContinue
                }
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
    # Without this, Explorer names the handler after the executable's version
    # info -- which for pythonw.exe is just "Python".
    Set-ItemProperty -Path (Join-Path $classes $progId) -Name 'FriendlyAppName' -Value 'SheetView'
    Set-ItemProperty -Path (Join-Path $classes "$progId\shell\open\command") -Name '(Default)' -Value $command
}

$blocked = @()
$claimed = @()

foreach ($ext in $Extensions) {
    $key = Join-Path $classes "$ext\OpenWithProgids"
    if ($PSCmdlet.ShouldProcess($key, "Offer $progId")) {
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -Path $key -Name $progId -Value ([byte[]]@()) -Type None
    }

    if (-not $SetDefault) { continue }

    $userChoice = Get-UserChoiceProgId -Extension $ext
    if ($userChoice -and $userChoice -ne $progId) {
        $blocked += "$ext (currently $userChoice)"
        continue
    }
    if ($PSCmdlet.ShouldProcess((Join-Path $classes $ext), "Set default handler to $progId")) {
        New-Item -Path (Join-Path $classes $ext) -Force | Out-Null
        Set-ItemProperty -Path (Join-Path $classes $ext) -Name '(Default)' -Value $progId
        $claimed += $ext
    }
}

Write-Host "SheetView registered for: $($Extensions -join ', ')"
Write-Host "Command: $command"
Write-Host ''

if ($SetDefault) {
    if ($claimed) {
        Write-Host "Now opens on double-click: $($claimed -join ', ')"
        Write-Host 'Explorer caches associations - sign out and back in, or restart'
        Write-Host 'Explorer, if a double-click still asks which app to use.'
    }
    if ($blocked) {
        Write-Host ''
        Write-Host 'Left alone (Windows has an explicit user choice for these, which'
        Write-Host 'outranks this script and must be changed from Explorer):'
        foreach ($b in $blocked) { Write-Host "  $b" }
        Write-Host 'Right-click such a file > Open with > Choose another app >'
        Write-Host 'SheetView > Always use this app.'
    }
} else {
    Write-Host 'SheetView now appears under right-click > Open with, but nothing'
    Write-Host 'opens it on double-click yet. Either promote it from Explorer'
    Write-Host '(Open with > Choose another app > SheetView > Always use this app)'
    Write-Host 'or re-run this script with -SetDefault.'
}
