[CmdletBinding(SupportsShouldProcess)]
param(
    [ValidateSet("Both", "x86", "x64")]
    [string]$Architecture = "Both"
)

& (Join-Path $PSScriptRoot "Register-VbaQ.ps1") -Unregister @PSBoundParameters
