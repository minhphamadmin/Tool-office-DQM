#Requires -Version 5.1
<#
.SYNOPSIS
    Don sach Office/licensing cu, cai lai Office (tai thang tu Microsoft CDN) va kich hoat Visio/Project qua KMS noi bo.
.DESCRIPTION
    Chi goi cong cu goc Microsoft (SaRA GetHelpCmd.exe, slmgr.vbs, ospp.vbs, ODT setup.exe).
    Microsoft 365 Apps (mac dinh) khong dung KMS; Visio/Project ban Volume kich hoat qua KMS noi bo.
    Xem README.md de biet day du tham so va quy trinh.
.EXAMPLE
    .\Invoke-OfficeReset.ps1 -AddOn Visio,Project -KmsHost kms.congty.local
.EXAMPLE
    .\Invoke-OfficeReset.ps1 -Steps Activate -AddOn Visio,Project -KmsHost kms.congty.local
.EXAMPLE
    .\Invoke-OfficeReset.ps1 -Suite LTSC -Edition 2021 -AddOn Visio -KmsHost kms.congty.local -DryRun
#>
[CmdletBinding()]
param(
    [ValidateSet('RemoveKeys', 'Cleanup', 'Install', 'Activate')]
    [string[]]$Steps = @('RemoveKeys', 'Cleanup', 'Install', 'Activate'),
    [string]$KmsHost,
    [int]$KmsPort = 1688,
    [ValidateSet('M365', 'LTSC', 'None')]
    [string]$Suite = 'M365',
    [ValidateSet('Visio', 'Project')]
    [string[]]$AddOn = @(),
    [ValidateSet('2021', '2024')]
    [string]$Edition = '2021',
    [string]$Channel,
    [string]$Version,
    [ValidateSet('64', '32')]
    [string]$Architecture = '64',
    [string[]]$Language = @('en-us'),
    [string[]]$ExcludeApp = @(),
    [string]$SetupExe,
    [string]$SaraPath,
    [switch]$RemoveWindowsKey,
    [switch]$ShowInstallUI,
    [switch]$DryRun,
    [string]$LogFolder = (Join-Path $env:ProgramData 'OfficeDQM\Logs')
)

Import-Module (Join-Path $PSScriptRoot 'src\OfficeDQM.psm1') -Force
$bound = @{} + $PSBoundParameters
$result = Invoke-OfficeReset @bound
if ($result.Success) { exit 0 } else { exit 1 }
