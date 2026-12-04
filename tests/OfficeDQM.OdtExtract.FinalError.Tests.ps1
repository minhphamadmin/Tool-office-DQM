#Requires -Modules Pester
# HOM-436 (QA Qa-Codex, TC-5): ngoai le cuoi cua Expand-OdtPackage phai co thu muc dich + trang thai setup.exe.
# Tep rieng vi tests/OfficeDQM.OdtExtract.Tests.ps1 da khoa.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\src\OfficeDQM.psm1') -Force
}

Describe 'Expand-OdtPackage - ngoai le cuoi (TC-5)' {
    BeforeEach {
        InModuleScope OfficeDQM {
            $script:DryRun = $false
            Mock Write-DqmLog { }
            Mock Start-Sleep { }
            Mock Invoke-NativeCommand { [pscustomobject]@{ ExitCode = 5; Output = @('loi gia lap'); TimedOut = $false; DryRun = $false } }
        }
    }
    It 'TC-5: 2 lan that bai, khong co setup.exe -> ngoai le nem ra chua thu muc dich cuoi (ODT_2) va "khong co setup.exe"' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $pkg = Join-Path $w 'officedeploymenttool.exe'
            [IO.File]::WriteAllBytes($pkg, [byte[]]::new(200))
            $dir = Join-Path $w 'ODT'
            $err = $null
            try { Expand-OdtPackage -Package $pkg -Dir $dir } catch { $err = $_.Exception.Message }
            $err | Should -BeLike '*Giai nen ODT that bai*'
            $err | Should -BeLike "*$(Join-Path $w 'ODT_2')*"
            $err | Should -BeLike '*khong co setup.exe*'
            $err | Should -BeLike '*exit 5*'
        }
    }
    It 'TC-5: 2 lan that bai exit 5 nhung CO setup.exe o ODT_2 -> ngoai le nem ra ghi "co setup.exe" (khong bao sai "khong co")' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            Mock Invoke-NativeCommand {
                $target = ($ArgumentList | Where-Object { $_ -like '/extract:*' }) -replace '^/extract:', ''
                [void](New-Item -ItemType Directory -Path $target -Force)
                [IO.File]::WriteAllBytes((Join-Path $target 'setup.exe'), [byte[]]::new(10))
                [pscustomobject]@{ ExitCode = 5; Output = @('loi gia lap'); TimedOut = $false; DryRun = $false }
            }
            $pkg = Join-Path $w 'officedeploymenttool.exe'
            [IO.File]::WriteAllBytes($pkg, [byte[]]::new(200))
            $dir = Join-Path $w 'ODT'
            $err = $null
            try { Expand-OdtPackage -Package $pkg -Dir $dir } catch { $err = $_.Exception.Message }
            $err | Should -BeLike '*Giai nen ODT that bai*'
            $err | Should -BeLike "*$(Join-Path $w 'ODT_2')*"
            $err | Should -BeLike '*(co setup.exe)*'
            $err | Should -Not -BeLike '*khong co setup.exe*'
            $err | Should -BeLike '*exit 5*'
        }
    }
}
