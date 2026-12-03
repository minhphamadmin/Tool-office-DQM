#Requires -Version 5.1
<#
.SYNOPSIS
    Don sach Office/licensing cu, cai lai Office LTSC bang ODT va kich hoat qua KMS noi bo.
.DESCRIPTION
    Chi goi cong cu goc Microsoft (SaRA GetHelpCmd.exe, slmgr.vbs, ospp.vbs, ODT setup.exe).
    Xem README.md de biet day du tham so va quy trinh.
.EXAMPLE
    .\Invoke-OfficeReset.ps1 -KmsHost kms.congty.local -OfficeSourcePath \\fileserver\Office2021 -Product ProPlus,Visio
.EXAMPLE
    .\Invoke-OfficeReset.ps1 -Steps Activate -KmsHost kms.congty.local
.EXAMPLE
    .\Invoke-OfficeReset.ps1 -KmsHost kms.congty.local -OfficeSourcePath D:\Office2021 -DryRun
#>
[CmdletBinding()]
param(
    [ValidateSet('RemoveKeys', 'Cleanup', 'Install', 'Activate')]
    [string[]]$Steps = @('RemoveKeys', 'Cleanup', 'Install', 'Activate'),
    [string]$KmsHost,
    [int]$KmsPort = 1688,
    [string]$OfficeSourcePath,
    [ValidateSet('ProPlus', 'Visio', 'Project')]
    [string[]]$Product = @('ProPlus'),
    [ValidateSet('2021', '2024')]
    [string]$Edition = '2021',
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
