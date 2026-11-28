[CmdletBinding()]
param(
    [string]$Version = "0.1.0",
    [string]$OutputDirectory = (Join-Path (Split-Path $PSScriptRoot -Parent) "artifacts"),
    [switch]$SkipTests
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Find-TypeLibraryExporter {
    $command = Get-Command TlbExp.exe -CommandType Application -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if ($null -ne $command) {
        return $command.Path
    }

    $registry = [Microsoft.Win32.RegistryKey]::OpenBaseKey(
        [Microsoft.Win32.RegistryHive]::LocalMachine, [Microsoft.Win32.RegistryView]::Registry32
    )
    try {
        foreach ($sdkVersion in @("4.8", "4.8.1")) {
            $key = $registry.OpenSubKey(
                "SOFTWARE\Microsoft\Microsoft SDKs\NETFXSDK\$sdkVersion\WinSDK-NetFx40Tools-x86"
            )
            if ($null -eq $key) {
                continue
            }
            try {
                $folder = $key.GetValue("InstallationFolder")
                if ($folder) {
                    $path = Join-Path $folder "TlbExp.exe"
                    if (Test-Path -LiteralPath $path -PathType Leaf) {
                        return $path
                    }
                }
            }
            finally {
                $key.Dispose()
            }
        }
    }
    finally {
        $registry.Dispose()
    }

    throw "TlbExp.exe was not found. Install the .NET Framework 4.8 Developer Pack or add TlbExp.exe to PATH."
}

$repositoryRoot = Split-Path $PSScriptRoot -Parent
$Version = $Version -replace '^v', ''
if ($Version -notmatch "^\d+\.\d+\.\d+$") {
    throw "Version must use the form x.y.z."
}
$tlbExp = Find-TypeLibraryExporter

Push-Location $repositoryRoot
try {
    dotnet restore "VbaQ.sln"
    if ($LASTEXITCODE -ne 0) {
        throw "dotnet restore failed with exit code $LASTEXITCODE."
    }

    if (-not $SkipTests) {
        dotnet test "tests\VbaQ.Tests\VbaQ.Tests.csproj" `
            --configuration Release `
            --no-restore `
            --nologo
        if ($LASTEXITCODE -ne 0) {
            throw "dotnet test failed with exit code $LASTEXITCODE."
        }
    }

    dotnet build "src\VbaQ\VbaQ.csproj" `
        --configuration Release `
        --framework net48 `
        --no-restore `
        --nologo `
        /p:Version=$Version
    if ($LASTEXITCODE -ne 0) {
        throw "dotnet build failed with exit code $LASTEXITCODE."
    }
}
finally {
    Pop-Location
}

$buildDirectory = Join-Path $repositoryRoot "src\VbaQ\bin\Release\net48"
$output = New-Item -ItemType Directory -Path $OutputDirectory -Force
$stagingDirectory = Join-Path $output.FullName ("VbaQ-" + [Guid]::NewGuid().ToString("N"))
$zipPath = Join-Path $output.FullName "VbaQ-$Version-win.zip"

New-Item -ItemType Directory -Path $stagingDirectory | Out-Null
try {
    foreach ($file in @("VbaQ.dll", "kx.dll")) {
        Copy-Item -LiteralPath (Join-Path $buildDirectory $file) -Destination $stagingDirectory
    }

    $assemblyPath = Join-Path $stagingDirectory "VbaQ.dll"
    foreach ($target in @(@{ Architecture = "x86"; Flag = "/win32" }, @{ Architecture = "x64"; Flag = "/win64" })) {
        $typeLibraryPath = Join-Path $stagingDirectory "VbaQ.$($target.Architecture).tlb"
        & $tlbExp $assemblyPath /nologo "/out:$typeLibraryPath" $target.Flag
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $typeLibraryPath -PathType Leaf)) {
            throw "TlbExp failed to generate '$typeLibraryPath' (exit code $LASTEXITCODE)."
        }
    }

    foreach ($file in @("Register-VbaQ.ps1", "Unregister-VbaQ.ps1")) {
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot $file) -Destination $stagingDirectory
    }
    foreach ($file in @("README.md", "LICENSE", "THIRD-PARTY-NOTICES.md", "licenses", "examples")) {
        Copy-Item -LiteralPath (Join-Path $repositoryRoot $file) -Destination $stagingDirectory -Recurse
    }
    $contents = Get-ChildItem -LiteralPath $stagingDirectory
    Compress-Archive -LiteralPath $contents.FullName -DestinationPath $zipPath -Force
}
finally {
    Remove-Item -LiteralPath $stagingDirectory -Recurse -Force
}

Write-Host "Created '$zipPath'."
