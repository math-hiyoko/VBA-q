[CmdletBinding()]
param(
    [string]$Version = "0.1.0",
    [string]$OutputDirectory = (Join-Path (Split-Path $PSScriptRoot -Parent) "artifacts"),
    [switch]$SkipTests
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$repositoryRoot = Split-Path $PSScriptRoot -Parent
$Version = $Version.TrimStart("v")
if ($Version -notmatch "^\d+\.\d+\.\d+$") {
    throw "Version must use the form x.y.z."
}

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
$assemblyPath = Join-Path $buildDirectory "VbaQ.dll"
if (-not (Test-Path -LiteralPath $assemblyPath)) {
    throw "The net48 build did not create '$assemblyPath'."
}

$regAsm = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"
if (-not (Test-Path -LiteralPath $regAsm)) {
    $regAsm = Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"
}
if (-not (Test-Path -LiteralPath $regAsm)) {
    throw "RegAsm.exe was not found. Run this script on Windows with .NET Framework 4.8."
}

$stagingDirectory = Join-Path $OutputDirectory "_staging\VbaQ-$Version"
$registrationFile = Join-Path $buildDirectory "VbaQ.generated.reg"
$typeLibraryPath = Join-Path $buildDirectory "VbaQ.tlb"
if (Test-Path -LiteralPath $stagingDirectory) {
    Remove-Item -LiteralPath $stagingDirectory -Recurse -Force
}
New-Item -ItemType Directory -Path $stagingDirectory -Force | Out-Null

& $regAsm $assemblyPath `
    /nologo `
    /codebase `
    "/tlb:$typeLibraryPath" `
    "/regfile:$registrationFile"
if ($LASTEXITCODE -ne 0) {
    throw "RegAsm failed with exit code $LASTEXITCODE while exporting VbaQ.tlb."
}

if (-not (Test-Path -LiteralPath $typeLibraryPath)) {
    throw "RegAsm did not generate VbaQ.tlb."
}

$filesToCopy = @(
    "VbaQ.dll",
    "VbaQ.pdb",
    "VbaQ.xml",
    "VbaQ.tlb",
    "kx.dll"
)
foreach ($file in $filesToCopy) {
    $source = Join-Path $buildDirectory $file
    if (-not (Test-Path -LiteralPath $source)) {
        throw "Required build output '$file' was not found."
    }
    Copy-Item -LiteralPath $source -Destination $stagingDirectory -Force
}

Copy-Item -LiteralPath (Join-Path $PSScriptRoot "Install-VbaQ.ps1") -Destination $stagingDirectory -Force
Copy-Item -LiteralPath (Join-Path $PSScriptRoot "Uninstall-VbaQ.ps1") -Destination $stagingDirectory -Force
Copy-Item -LiteralPath (Join-Path $repositoryRoot "README.md") -Destination $stagingDirectory -Force
Copy-Item -LiteralPath (Join-Path $repositoryRoot "LICENSE") -Destination $stagingDirectory -Force
Copy-Item -LiteralPath (Join-Path $repositoryRoot "THIRD-PARTY-NOTICES.md") -Destination $stagingDirectory -Force
Copy-Item -LiteralPath (Join-Path $repositoryRoot "licenses") -Destination $stagingDirectory -Recurse -Force
$exampleDirectory = Join-Path $stagingDirectory "examples"
New-Item -ItemType Directory -Path $exampleDirectory -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $repositoryRoot "examples\VbaQDemo.bas") -Destination $exampleDirectory -Force

$zipPath = Join-Path $OutputDirectory "VbaQ-$Version-win.zip"
Compress-Archive -Path (Join-Path $stagingDirectory "*") -DestinationPath $zipPath -Force
if (Test-Path -LiteralPath $registrationFile) {
    Remove-Item -LiteralPath $registrationFile -Force
}

Write-Host "Created '$zipPath'."
