#Requires -Modules Pester
# HOM-436: loi dung o buoc giai nen ODT. Ten test = TC-n trong docs/specs/HOM-436.md.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\src\OfficeDQM.psm1') -Force
}

Describe 'TC-2 Invoke-OfficeReset - loi o pha chuan bi phai co dong ERROR' {
    BeforeEach {
        $script:sink = [System.Collections.Generic.List[string]]::new()
        $script:logDir = Join-Path $TestDrive ('log_' + [guid]::NewGuid().ToString('N'))
        InModuleScope OfficeDQM {
            Mock Test-IsAdministrator { $true }
            Mock Assert-DqmInternet { }
            Mock Get-SaraCmd { 'GetHelpCmd.exe' }
            Mock Invoke-DqmRemoveKeys { }
            Mock Invoke-DqmOfficeCleanup { }
            Mock Invoke-DqmOfficeInstall { }
        }
    }
    It 'TC-2: Get-OdtSetup nem loi -> co dung 1 dong ERROR (log file + LogSink) chua thong diep, loi van duoc nem ra' {
        InModuleScope OfficeDQM { Mock Get-OdtSetup { throw 'ODT khong chay' } }
        { Invoke-OfficeReset -Steps Install -LogFolder $script:logDir -LogSink { param($lvl, $msg) $script:sink.Add("$lvl|$msg") } } | Should -Throw '*ODT khong chay*'
        @($script:sink | Where-Object { $_ -like 'ERROR|*ODT khong chay*' }).Count | Should -Be 1
        $file = Get-ChildItem -LiteralPath $script:logDir -Filter 'OfficeDQM_*.log' | Select-Object -First 1
        @(Get-Content -LiteralPath $file.FullName | Where-Object { $_ -match '\[ERROR\].*ODT khong chay' }).Count | Should -Be 1
    }
    It 'TC-2: loi o vong lap tung buoc van chi co dong "Buoc ... THAT BAI" (khong them dong ERROR thu hai), Success = false' {
        InModuleScope OfficeDQM {
            Mock Get-OdtSetup { 'setup.exe' }
            Mock Invoke-DqmOfficeInstall { throw 'cai loi' }
        }
        $r = Invoke-OfficeReset -Steps Install -LogFolder $script:logDir -LogSink { param($lvl, $msg) $script:sink.Add("$lvl|$msg") }
        $r.Success | Should -BeFalse
        @($script:sink | Where-Object { $_ -like 'ERROR|*cai loi*' }).Count | Should -Be 1
    }
}

Describe 'Invoke-NativeCommand - khong khoi chay duoc / ma thoat' {
    BeforeEach {
        $script:logs = $null
        InModuleScope OfficeDQM {
            $script:DryRun = $false
            $script:logs = [System.Collections.Generic.List[string]]::new()
            Mock Write-DqmLog { $script:logs.Add(('{0}|{1}' -f $(if ($PSBoundParameters.ContainsKey('Level')) { $Level } else { 'INFO' }), $Message)) }
        }
    }
    It 'TC-3: Start-Process nem loi -> dong ERROR co duong dan + thong diep goc, loi tieng Viet chua duong dan' {
        InModuleScope OfficeDQM {
            Mock Start-Process { throw 'Access is denied' }
            { Invoke-NativeCommand -FilePath 'C:\x\odt.exe' -ArgumentList @('/quiet') } | Should -Throw '*C:\x\odt.exe*'
            @($script:logs | Where-Object { $_ -like 'ERROR|*' -and $_ -like '*C:\x\odt.exe*' -and $_ -like '*Access is denied*' }).Count | Should -BeGreaterOrEqual 1
        }
    }
    It 'TC-4: giu handle tien trinh; ExitCode doc khong duoc -> tra $null (khong ne loi, khong doi thanh 0) kem dong WARN' {
        InModuleScope OfficeDQM {
            $script:handleReads = 0
            Mock Start-Process {
                $p = [pscustomobject]@{ HasExited = $true; ExitCode = $null; Id = 4242 }
                $p | Add-Member -MemberType ScriptProperty -Name Handle -Value { $script:handleReads++; [IntPtr]::Zero }
                $p | Add-Member -MemberType ScriptMethod -Name WaitForExit -Value { }
                $p | Add-Member -MemberType ScriptMethod -Name Kill -Value { }
                $p
            }
            $r = Invoke-NativeCommand -FilePath 'C:\x\odt.exe' -ArgumentList @('/quiet')
            $r.PSObject.Properties.Name | Should -Contain 'ExitCode'
            $r.ExitCode | Should -BeNullOrEmpty
            $r.TimedOut | Should -BeFalse
            $script:handleReads | Should -BeGreaterOrEqual 1
            @($script:logs | Where-Object { $_ -like 'WARN|*exit code*' }).Count | Should -BeGreaterOrEqual 1
        }
    }
    It 'TC-4: luon ghi dong ket thuc co ma thoat va so giay' -Skip:($IsWindows -or -not (Test-Path /bin/sh)) {
        InModuleScope OfficeDQM {
            $r = Invoke-NativeCommand -FilePath /bin/sh -ArgumentList @('-c', 'exit 3') -TimeoutSec 20
            $r.ExitCode | Should -Be 3
            @($script:logs | Where-Object { $_ -match '^INFO\|Ket thuc .*exit 3 sau \d+ giay' }).Count | Should -Be 1
        }
    }
}

Describe 'Get-OdtSetup - giai nen (HOM-436)' {
    BeforeEach {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:DryRun = $false
            $script:logs = [System.Collections.Generic.List[string]]::new()
            $script:signed = [System.Collections.Generic.List[string]]::new()
            $script:runs = [System.Collections.Generic.List[string]]::new()
            $script:outcomes = [System.Collections.Generic.Queue[object]]::new()
            $script:pkgBytes = 200
            Mock Write-DqmLog { $script:logs.Add(('{0}|{1}' -f $(if ($PSBoundParameters.ContainsKey('Level')) { $Level } else { 'INFO' }), $Message)) }
            Mock Start-Sleep { }
            Mock Invoke-WebRequest {
                if ($OutFile) { [IO.File]::WriteAllBytes($OutFile, [byte[]]::new($script:pkgBytes)); return }
                [pscustomobject]@{ Content = '<a href="https://download.microsoft.com/download/x/officedeploymenttool_1-2.exe">dl</a>' }
            }
            Mock Assert-MicrosoftSigned { $script:signed.Add($Path) }
            Mock Invoke-NativeCommand {
                $o = $script:outcomes.Dequeue()
                $dir = ($ArgumentList | Where-Object { $_ -like '/extract:*' }) -replace '^/extract:', ''
                $script:runs.Add($dir)
                if ($o['Create']) {
                    New-Item -ItemType Directory -Path $dir -Force | Out-Null
                    Set-Content -LiteralPath (Join-Path $dir 'setup.exe') -Value 'x'
                }
                [pscustomobject]@{ ExitCode = $o['Exit']; Output = @($o['Out'] | Where-Object { $_ }); TimedOut = [bool]$o['TimedOut']; DryRun = $false }
            }
        }
    }

    It 'TC-5: ma thoat 5, khong co setup.exe (2 lan) -> ERROR neu ma thoat + duong dan goi + dung luong + thu muc, ne loi, dung 2 lan chay' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:outcomes.Enqueue(@{ Exit = 5; Create = $false; Out = 'loi gia lap' })
            $script:outcomes.Enqueue(@{ Exit = 5; Create = $false; Out = 'loi gia lap' })
            { Get-OdtSetup -WorkFolder $w } | Should -Throw '*Giai nen ODT that bai*'
            $script:runs.Count | Should -Be 2
            $err = @($script:logs | Where-Object { $_ -like 'ERROR|*' })
            $err.Count | Should -BeGreaterOrEqual 1
            $pkg = Join-Path $w 'officedeploymenttool.exe'
            $first = $err | Where-Object { $_ -like '*exit 5*' } | Select-Object -First 1
            $first | Should -Not -BeNullOrEmpty
            $first | Should -BeLike "*$pkg*"
            $first | Should -BeLike '*200 byte*'
            $first | Should -BeLike '*ODT*'
            $first | Should -BeLike '*khong co setup.exe*'
        }
    }
    It 'TC-5: ma thoat 0 nhung khong co setup.exe -> that bai, ERROR neu "khong co setup.exe"' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:outcomes.Enqueue(@{ Exit = 0; Create = $false })
            $script:outcomes.Enqueue(@{ Exit = 0; Create = $false })
            { Get-OdtSetup -WorkFolder $w } | Should -Throw '*Giai nen ODT that bai*'
            @($script:logs | Where-Object { $_ -like 'ERROR|*' -and $_ -like '*exit 0*' -and $_ -like '*khong co setup.exe*' }).Count | Should -BeGreaterOrEqual 1
        }
    }
    It 'TC-5: tien trinh het gio -> ERROR neu "het gio"' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:outcomes.Enqueue(@{ Exit = -1; Create = $false; TimedOut = $true })
            $script:outcomes.Enqueue(@{ Exit = -1; Create = $false; TimedOut = $true })
            { Get-OdtSetup -WorkFolder $w } | Should -Throw '*Giai nen ODT that bai*'
            @($script:logs | Where-Object { $_ -like 'ERROR|*' -and $_ -like '*het gio*' }).Count | Should -BeGreaterOrEqual 1
        }
    }
    It 'TC-6: lan 1 hong -> cho 3 giay, thu lai dung 1 lan vao ODT_2, KHONG tai lai; lan 2 xong thi tra ODT_2\setup.exe da kiem chu ky' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:outcomes.Enqueue(@{ Exit = 5; Create = $false })
            $script:outcomes.Enqueue(@{ Exit = 0; Create = $true })
            $exe = Get-OdtSetup -WorkFolder $w
            Split-Path -Leaf (Split-Path -Parent $exe) | Should -Be 'ODT_2'
            Split-Path -Leaf $exe | Should -Be 'setup.exe'
            $script:runs.Count | Should -Be 2
            Should -Invoke Start-Sleep -Times 1 -Exactly -ParameterFilter { $Seconds -eq 3 }
            Should -Invoke Invoke-WebRequest -Times 1 -Exactly -ParameterFilter { $OutFile }
            $script:signed | Should -Contain $exe
        }
    }
    It 'TC-6: lan 1 hong, lan 2 hong -> khong co lan 3' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            1..3 | ForEach-Object { $script:outcomes.Enqueue(@{ Exit = 5; Create = $false }) }
            { Get-OdtSetup -WorkFolder $w } | Should -Throw
            $script:runs.Count | Should -Be 2
            $script:outcomes.Count | Should -Be 1
        }
    }
    It 'TC-7: ExitCode doc khong duoc ($null) nhung co setup.exe -> thanh cong (1 lan chay) kem WARN va van kiem chu ky setup.exe' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:outcomes.Enqueue(@{ Exit = $null; Create = $true })
            $exe = Get-OdtSetup -WorkFolder $w
            Split-Path -Leaf $exe | Should -Be 'setup.exe'
            $script:runs.Count | Should -Be 1
            @($script:logs | Where-Object { $_ -like 'WARN|*' }).Count | Should -BeGreaterOrEqual 1
            $script:signed | Should -Contain $exe
        }
    }
    It 'TC-7: ma thoat 0 + co setup.exe -> xong ngay lan 1 (thu muc ODT)' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:outcomes.Enqueue(@{ Exit = 0; Create = $true })
            $exe = Get-OdtSetup -WorkFolder $w
            Split-Path -Leaf (Split-Path -Parent $exe) | Should -Be 'ODT'
            $script:runs.Count | Should -Be 1
            Should -Invoke Start-Sleep -Times 0 -Exactly
        }
    }
    It 'TC-8: khong khoi chay duoc (Invoke-NativeCommand nem loi) -> ERROR co duong dan + dung luong + goi y antivirus, ne loi, KHONG thu lai' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            Mock Invoke-NativeCommand { throw 'Access is denied' }
            { Get-OdtSetup -WorkFolder $w } | Should -Throw '*Access is denied*'
            Should -Invoke Invoke-NativeCommand -Times 1 -Exactly
            $pkg = Join-Path $w 'officedeploymenttool.exe'
            $hit = @($script:logs | Where-Object { $_ -like 'ERROR|*' -and $_ -like "*$pkg*" -and $_ -like '*200 byte*' -and $_ -match 'antivirus|Defender' })
            $hit.Count | Should -BeGreaterOrEqual 1
        }
    }
    It 'TC-9: file tai ve rong (0 byte) -> ne loi neu duong dan + dung luong, KHONG chay giai nen' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:pkgBytes = 0
            { Get-OdtSetup -WorkFolder $w } | Should -Throw '*0 byte*'
            Should -Invoke Invoke-NativeCommand -Times 0 -Exactly
        }
    }
    It 'TC-9: goi ky sai -> khong chay giai nen (nhu cu)' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            Mock Assert-MicrosoftSigned { throw 'goi ODT khong ky' } -ParameterFilter { $Path -like '*officedeploymenttool.exe' }
            { Get-OdtSetup -WorkFolder $w } | Should -Throw '*goi ODT khong ky*'
            Should -Invoke Invoke-NativeCommand -Times 0 -Exactly
        }
    }
    It 'TC-9: setup.exe sau giai nen ky sai -> ne loi chu ky, khong tra duong dan' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            Mock Assert-MicrosoftSigned { throw 'setup.exe khong ky' } -ParameterFilter { $Path -like '*setup.exe' }
            $script:outcomes.Enqueue(@{ Exit = 0; Create = $true })
            { Get-OdtSetup -WorkFolder $w } | Should -Throw '*setup.exe khong ky*'
        }
    }
}
