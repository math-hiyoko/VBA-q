[CmdletBinding(SupportsShouldProcess)]
param(
    [ValidateSet("Auto", "Both", "x86", "x64")]
    [string]$Architecture = "Auto",

    [string]$PackageDirectory = $PSScriptRoot,

    [switch]$Unregister
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# These IDs match the COM attributes in Connection.cs, IConnection.cs and AssemblyInfo.cs.
$progId = "VbaQ.Connection"
$classId = "{4CADA74B-5929-40B6-9451-376689BCBB1E}"
$typeLibraryId = "{1E04C8BF-A5DD-416D-A868-8F96E059BB49}"
$classesPath = "Software\Classes"
$classPath = "$classesPath\CLSID\$classId"
$interfacePath = "$classesPath\Interface\{2E6E9AAA-835A-4AF4-BE07-A32AC31AB26E}"
$typeLibraryPath = "$classesPath\TypeLib\$typeLibraryId"
$typeLibraryVersion = "0.1"
$typeLibraryVersionPath = "$typeLibraryPath\$typeLibraryVersion"

# CLSID and Interface have separate views on 64-bit Windows. ProgID and TypeLib are shared.
$views = [ordered]@{ x86 = [Microsoft.Win32.RegistryView]::Registry32 }
if ([Environment]::Is64BitOperatingSystem) {
    $views["x64"] = [Microsoft.Win32.RegistryView]::Registry64
}

if ($Architecture -eq "x64" -and -not $views.Contains("x64")) {
    throw "This Windows installation does not have a 64-bit COM registry view."
}
$targets = if ($Architecture -in "Auto", "Both") { $views.Keys } else { $Architecture }
$platforms = @{ x86 = "win32"; x64 = "win64" }

function Set-ComRegistryValues {
    param([Microsoft.Win32.RegistryKey]$Registry, [string]$Path, [hashtable]$Values)

    $key = $Registry.CreateSubKey($Path)
    try {
        foreach ($name in $Values.Keys) {
            $key.SetValue($name, $Values[$name], [Microsoft.Win32.RegistryValueKind]::String)
        }
    }
    finally {
        $key.Dispose()
    }
}

if (-not $Unregister) {
    $package = Get-Item -LiteralPath $PackageDirectory
    if (-not ($package -is [IO.DirectoryInfo])) {
        throw "PackageDirectory must refer to a file system directory."
    }

    $requiredFiles = @("VbaQ.dll", "kx.dll")
    $requiredFiles += foreach ($target in $targets) { "VbaQ.$target.tlb" }
    foreach ($file in $requiredFiles) {
        if (-not (Test-Path -LiteralPath (Join-Path $package.FullName $file) -PathType Leaf)) {
            throw "Required package file '$file' was not found in '$($package.FullName)'."
        }
    }

    $assemblyPath = Join-Path $package.FullName "VbaQ.dll"
    $assemblyName = [Reflection.AssemblyName]::GetAssemblyName($assemblyPath)
    if ($assemblyName.Name -ne "VbaQ") {
        throw "'$assemblyPath' is not a VbaQ assembly."
    }

    # Use the runtime's CodeBase format, as RegAsm does for paths containing spaces.
    $codeBase = $assemblyName.CodeBase
    if ([string]::IsNullOrEmpty($codeBase)) {
        $codeBase = ([Uri]$assemblyPath).ToString()
    }

    $assemblyValues = @{
        Assembly = $assemblyName.FullName
        Class = $progId
        RuntimeVersion = "v4.0.30319"
        CodeBase = $codeBase
    }
}

$action = if ($Unregister) { "Unregister VbaQ" } else { "Register VbaQ from '$($package.FullName)'" }
if (-not $PSCmdlet.ShouldProcess("Current Windows user ($($targets -join ', '))", $action)) {
    return
}

# Serialize changes across sessions of this Windows user.
$sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
$mutex = [Threading.Mutex]::new($false, "Global\VbaQ-COM-$sid")
$lockTaken = $false
try {
    try {
        $lockTaken = $mutex.WaitOne(30000)
    }
    catch [Threading.AbandonedMutexException] {
        $lockTaken = $true
    }
    if (-not $lockTaken) {
        throw "A VbaQ registration operation is already in progress. Try again after it finishes."
    }

    $sharedRegistry = [Microsoft.Win32.Registry]::CurrentUser
    foreach ($target in $targets) {
        $registry = [Microsoft.Win32.RegistryKey]::OpenBaseKey(
            [Microsoft.Win32.RegistryHive]::CurrentUser, $views[$target]
        )
        try {
            $platformPath = "$typeLibraryVersionPath\0\$($platforms[$target])"
            if ($Unregister) {
                $registry.DeleteSubKeyTree($classPath, $false)
                $registry.DeleteSubKeyTree($interfacePath, $false)
                $registry.DeleteSubKeyTree($platformPath, $false)
                continue
            }

            Set-ComRegistryValues $registry $platformPath @{ "" = (Join-Path $package.FullName "VbaQ.$target.tlb") }
            Set-ComRegistryValues $registry $interfacePath @{ "" = "IConnection" }
            Set-ComRegistryValues $registry "$interfacePath\ProxyStubClsid32" @{ "" = "{00020424-0000-0000-C000-000000000046}" }
            Set-ComRegistryValues $registry "$interfacePath\TypeLib" @{ "" = $typeLibraryId; Version = $typeLibraryVersion }
            Set-ComRegistryValues $registry $classPath @{ "" = $progId }
            Set-ComRegistryValues $registry "$classPath\ProgId" @{ "" = $progId }
            Set-ComRegistryValues $registry "$classPath\TypeLib" @{ "" = $typeLibraryId }
            # Include the managed component category emitted by RegAsm.
            Set-ComRegistryValues $registry "$classPath\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}" @{}
            $serverPath = "$classPath\InprocServer32"
            Set-ComRegistryValues $registry "$serverPath\$($assemblyName.Version)" $assemblyValues
            Set-ComRegistryValues $registry $serverPath ($assemblyValues + @{ "" = "mscoree.dll"; ThreadingModel = "Both" })

            # Keep one assembly version in each view so an upgrade also works in reverse.
            $serverKey = $registry.OpenSubKey($serverPath, $true)
            try {
                foreach ($version in $serverKey.GetSubKeyNames()) {
                    if ($version -match '^\d+\.\d+\.\d+\.\d+$' -and $version -ne $assemblyName.Version.ToString()) {
                        $serverKey.DeleteSubKeyTree($version, $false)
                    }
                }
            }
            finally {
                $serverKey.Dispose()
            }
        }
        finally {
            $registry.Dispose()
        }
    }

    if ($Unregister) {
        $keepSharedKeys = $false
        foreach ($architecture in $views.Keys) {
            if ($architecture -in $targets) {
                continue
            }
            $registry = [Microsoft.Win32.RegistryKey]::OpenBaseKey(
                [Microsoft.Win32.RegistryHive]::CurrentUser, $views[$architecture]
            )
            try {
                $remainingClass = $registry.OpenSubKey($classPath)
                if ($null -ne $remainingClass) {
                    $remainingClass.Dispose()
                    $keepSharedKeys = $true
                    break
                }
            }
            finally {
                $registry.Dispose()
            }
        }

        if (-not $keepSharedKeys) {
            $sharedRegistry.DeleteSubKeyTree("$classesPath\$progId", $false)
            $sharedRegistry.DeleteSubKeyTree($typeLibraryPath, $false)
        }
    }
    else {
        Set-ComRegistryValues $sharedRegistry $typeLibraryVersionPath @{ "" = "VbaQ" }
        Set-ComRegistryValues $sharedRegistry "$typeLibraryVersionPath\FLAGS" @{ "" = "0" }
        Set-ComRegistryValues $sharedRegistry "$classesPath\$progId" @{ "" = $progId }
        Set-ComRegistryValues $sharedRegistry "$classesPath\$progId\CLSID" @{ "" = $classId }
    }
}
finally {
    if ($lockTaken) {
        $mutex.ReleaseMutex()
    }
    $mutex.Dispose()
}

Write-Host "$action completed for the current Windows user ($($targets -join ', '))."
