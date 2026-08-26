<#
.SYNOPSIS
    Build SheetView.exe, the tiny shim Explorer associates files with.
.DESCRIPTION
    Compiles SheetView.cs with the C# compiler that ships with the .NET
    Framework, which is present on every Windows 10 and 11 install. No SDK, no
    NuGet, no bundling -- the result is a ~5 KB native launcher.

    Windows needs a real application to put in the "Open with" list. Without
    this exe the association can only point at pythonw.exe, which shows up as
    "Python" and cannot be selected meaningfully.
.EXAMPLE
    .\build-exe.ps1
#>
[CmdletBinding()]
param(
    [string]$OutputPath
)

$ErrorActionPreference = 'Stop'

if (-not $OutputPath) {
    $OutputPath = Join-Path $PSScriptRoot 'SheetView.exe'
}
$source = Join-Path $PSScriptRoot 'SheetView.cs'
if (-not (Test-Path $source)) { throw "Source not found: $source" }

$csc = Get-ChildItem 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe' -ErrorAction SilentlyContinue
if (-not $csc) {
    $csc = Get-ChildItem 'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe' -ErrorAction SilentlyContinue
}
if (-not $csc) {
    throw 'Could not find csc.exe. Install the .NET Framework 4 developer files.'
}

# /target:winexe keeps a console window from flashing on double-click.
& $csc.FullName `
    /nologo `
    /target:winexe `
    /optimize+ `
    /out:$OutputPath `
    /reference:System.dll `
    /reference:System.Windows.Forms.dll `
    $source

if ($LASTEXITCODE -ne 0) { throw "Compilation failed with exit code $LASTEXITCODE" }

$built = Get-Item $OutputPath
Write-Host ("Built {0} ({1:N0} bytes)" -f $built.FullName, $built.Length)
