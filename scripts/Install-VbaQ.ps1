[CmdletBinding(SupportsShouldProcess)]
param(
    [ValidateSet("Auto", "Both", "x86", "x64")]
    [string]$Architecture = "Auto",

    [string]$InstallDirectory = (Join-Path $env:ProgramFiles "VbaQ")
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Test-IsAdministrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [Security.Principal.WindowsPrincipal]::new($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-OfficeBitness {
    $candidates = @(
        [pscustomobject]@{
            Path = "HKCU:\Software\Microsoft\Office\ClickToRun\Configuration"
            Name = "Platform"
        }
        [pscustomobject]@{
            Path = "HKLM:\Software\Microsoft\Office\ClickToRun\Configuration"
            Name = "Platform"
        }
        [pscustomobject]@{
            Path = "HKLM:\Software\WOW6432Node\Microsoft\Office\ClickToRun\Configuration"
            Name = "Platform"
        }
        [pscustomobject]@{
            Path = "HKCU:\Software\Microsoft\Office\16.0\Outlook"
            Name = "Bitness"
        }
        [pscustomobject]@{
            Path = "HKLM:\Software\Microsoft\Office\16.0\Outlook"
            Name = "Bitness"
        }
        [pscustomobject]@{
            Path = "HKLM:\Software\WOW6432Node\Microsoft\Office\16.0\Outlook"
            Name = "Bitness"
        }
        [pscustomobject]@{
            Path = "HKCU:\Software\Microsoft\Office\15.0\Outlook"
            Name = "Bitness"
        }
        [pscustomobject]@{
            Path = "HKLM:\Software\Microsoft\Office\15.0\Outlook"
            Name = "Bitness"
        }
        [pscustomobject]@{
            Path = "HKLM:\Software\WOW6432Node\Microsoft\Office\15.0\Outlook"
            Name = "Bitness"
        }
    )

    $found = @()
    foreach ($candidate in $candidates) {
        $registryPath = $candidate.Path
        $propertyName = $candidate.Name
        if (-not (Test-Path -LiteralPath $registryPath)) {
            continue
        }

        $properties = Get-ItemProperty -LiteralPath $registryPath
        $property = $properties.PSObject.Properties[$propertyName]
        if ($property -eq $null) {
            continue
        }

        $value = [string]$property.Value
        if ($value -eq "x86" -or $value -eq "x64") {
            $found += $value
        }
    }

    return @($found | Select-Object -Unique)
}

function Get-TargetArchitectures {
    param([string]$RequestedArchitecture)

    if ($RequestedArchitecture -eq "Both") {
        return @("x86", "x64")
    }

    if ($RequestedArchitecture -ne "Auto") {
        return @($RequestedArchitecture)
    }

    if (-not [Environment]::Is64BitOperatingSystem) {
        Write-Host "Detected 32-bit Windows; installing for the x86 architecture."
        return @("x86")
    }

    $officeBitness = @(Get-OfficeBitness)
    if ($officeBitness.Count -eq 1) {
        Write-Host ("Detected {0} Office; installing for that architecture." -f $officeBitness[0])
        return $officeBitness
    }

    Write-Warning "Could not determine a single Office bitness; registering both x86 and x64 views."
    return @("x86", "x64")
}

function Get-RegAsmPath {
    param([string]$TargetArchitecture)

    $framework = if ($TargetArchitecture -eq "x64") {
        "Framework64"
    }
    else {
        "Framework"
    }

    $path = Join-Path $env:WINDIR (
        "Microsoft.NET\{0}\v4.0.30319\RegAsm.exe" -f $framework
    )
    if (-not (Test-Path -LiteralPath $path)) {
        throw "RegAsm.exe was not found at '$path'. Install the .NET Framework 4.8 developer tools."
    }

    return $path
}

function Invoke-RegAsm {
    param(
        [string]$RegAsm,
        [string]$AssemblyPath,
        [string]$TypeLibraryPath
    )

    & $RegAsm $AssemblyPath /nologo /codebase "/tlb:$TypeLibraryPath"
    if ($LASTEXITCODE -ne 0) {
        throw "RegAsm failed with exit code $LASTEXITCODE for '$AssemblyPath'."
    }
}

if (-not (Test-IsAdministrator)) {
    throw "Run Install-VbaQ.ps1 from an elevated PowerShell session."
}

$requiredFiles = @("VbaQ.dll", "VbaQ.pdb", "VbaQ.xml", "kx.dll", "VbaQ.tlb", "Uninstall-VbaQ.ps1")
foreach ($file in $requiredFiles) {
    $source = Join-Path $PSScriptRoot $file
    if (-not (Test-Path -LiteralPath $source)) {
        throw "Required package file '$file' was not found next to this installer."
    }
}

$sourceDirectory = [IO.Path]::GetFullPath($PSScriptRoot)
$targetDirectory = [IO.Path]::GetFullPath($InstallDirectory)
$assemblies = Get-TargetArchitectures -RequestedArchitecture $Architecture

if ([Environment]::Is64BitOperatingSystem -eq $false -and $assemblies -contains "x64") {
    throw "This installation is 32-bit Windows and cannot register the x64 COM view."
}

if ($sourceDirectory.TrimEnd([char[]]"\/") -ne $targetDirectory.TrimEnd([char[]]"\/")) {
    if ($PSCmdlet.ShouldProcess($targetDirectory, "Install VbaQ package")) {
        New-Item -ItemType Directory -Path $targetDirectory -Force | Out-Null
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot "VbaQ.dll") -Destination $targetDirectory -Force
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot "VbaQ.pdb") -Destination $targetDirectory -Force
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot "VbaQ.xml") -Destination $targetDirectory -Force
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot "kx.dll") -Destination $targetDirectory -Force
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot "VbaQ.tlb") -Destination $targetDirectory -Force
        Copy-Item -LiteralPath $PSCommandPath -Destination $targetDirectory -Force
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot "Uninstall-VbaQ.ps1") -Destination $targetDirectory -Force
    }
}

if ($PSCmdlet.ShouldProcess($targetDirectory, "Mark VbaQ installation")) {
    Set-Content -LiteralPath (Join-Path $targetDirectory "VbaQ.install") -Value $targetDirectory
}

$assemblyPath = Join-Path $targetDirectory "VbaQ.dll"
$typeLibraryPath = Join-Path $targetDirectory "VbaQ.tlb"

if ($PSCmdlet.ShouldProcess($assemblyPath, "Register VbaQ COM server")) {
    foreach ($targetArchitecture in $assemblies) {
        $regAsm = Get-RegAsmPath -TargetArchitecture $targetArchitecture
        Invoke-RegAsm -RegAsm $regAsm -AssemblyPath $assemblyPath -TypeLibraryPath $typeLibraryPath
    }
}

Write-Host "VbaQ is installed in '$targetDirectory'."
Write-Host "Close and reopen the Office application before testing CreateObject(`"VbaQ.Connection`")."
