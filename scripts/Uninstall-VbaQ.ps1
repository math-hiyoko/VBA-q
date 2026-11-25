[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$InstallDirectory = (Join-Path $env:ProgramFiles "VbaQ")
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Test-IsAdministrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [Security.Principal.WindowsPrincipal]::new($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-RegAsmPaths {
    $relativePaths = @(
        "Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"
    )
    if ([Environment]::Is64BitOperatingSystem) {
        $relativePaths += "Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"
    }

    $paths = @()
    foreach ($relativePath in $relativePaths) {
        $path = Join-Path $env:WINDIR $relativePath
        if (Test-Path -LiteralPath $path) {
            $paths += $path
        }
    }

    if ($paths.Count -eq 0) {
        throw "RegAsm.exe was not found. Install the .NET Framework 4.8 developer tools."
    }

    return $paths
}

if (-not (Test-IsAdministrator)) {
    throw "Run Uninstall-VbaQ.ps1 from an elevated PowerShell session."
}

$targetDirectory = [IO.Path]::GetFullPath($InstallDirectory)
$markerPath = Join-Path $targetDirectory "VbaQ.install"
if (-not (Test-Path -LiteralPath $markerPath)) {
    throw "'$targetDirectory' is not marked as a VbaQ installation directory."
}

$root = [IO.Path]::GetPathRoot($targetDirectory)
if ($targetDirectory -eq $root -or $targetDirectory -eq [IO.Path]::GetFullPath($env:ProgramFiles)) {
    throw "Refusing to remove unsafe install directory '$targetDirectory'."
}

$assemblyPath = Join-Path $targetDirectory "VbaQ.dll"
$typeLibraryPath = Join-Path $targetDirectory "VbaQ.tlb"
if (-not (Test-Path -LiteralPath $assemblyPath)) {
    throw "VbaQ.dll was not found in '$targetDirectory'."
}

if ($PSCmdlet.ShouldProcess($assemblyPath, "Unregister VbaQ COM server")) {
    foreach ($regAsm in Get-RegAsmPaths) {
        & $regAsm $assemblyPath /nologo /unregister "/tlb:$typeLibraryPath"
        if ($LASTEXITCODE -ne 0) {
            throw "RegAsm failed with exit code $LASTEXITCODE while unregistering '$assemblyPath'."
        }
    }
}

$installedFiles = @(
    "VbaQ.dll", "VbaQ.pdb", "VbaQ.xml", "kx.dll", "VbaQ.tlb",
    "Install-VbaQ.ps1", "Uninstall-VbaQ.ps1", "VbaQ.install"
)
foreach ($file in $installedFiles) {
    $path = Join-Path $targetDirectory $file
    if ((Test-Path -LiteralPath $path -PathType Leaf) -and
        $PSCmdlet.ShouldProcess($path, "Remove VbaQ installation file")) {
        Remove-Item -LiteralPath $path -Force
    }
}

if (@(Get-ChildItem -LiteralPath $targetDirectory -Force).Count -eq 0 -and
    $PSCmdlet.ShouldProcess($targetDirectory, "Remove empty VbaQ installation directory")) {
    [IO.Directory]::Delete($targetDirectory, $false)
}

Write-Host "VbaQ was unregistered and its installation files were removed from '$targetDirectory'."
