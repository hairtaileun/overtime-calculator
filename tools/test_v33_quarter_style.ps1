#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop'
& (Join-Path $PSScriptRoot 'test_v33_summary.ps1') -Workbook $Workbook -ExpectedSha256 $ExpectedSha256
