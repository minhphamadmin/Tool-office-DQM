# Test khoa cho HOM-412 (bam dup la chay, KMS dien san, bo cuc man 1/4). Ten test = TC-n trong docs/specs/HOM-412.md.
BeforeAll {
    $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    $script:TestsDir = Join-Path $script:Root 'tests'
    $script:GuiDir = Join-Path $script:Root 'Gui'
    $script:LogicPath = Join-Path $script:GuiDir 'OfficeDQM.GuiLogic.psm1'
    $script:GuiPath = Join-Path $script:GuiDir 'OfficeDQM-Gui.ps1'
    $script:LaunchPath = Join-Path $script:Root 'Launch.cmd'
    $script:CorePath = Join-Path (Join-Path $script:Root 'src') 'OfficeDQM.psm1'
    Import-Module $script:CorePath -Force
    Import-Module $script:LogicPath -Force

    # Phan lenh that cua mot dong cmd: bo '@', '(' o dau dong va dieu kien 'if ...' de lo ra lenh dung sau do.
    function Get-CmdCommandPart {
        param([string]$Line)
        $s = $Line.Trim()
        for ($i = 0; $i -lt 6; $i++) {
            $s = $s -replace '^[@(\s]+', ''
            $n = $s -replace '(?i)^if\s+(?:not\s+)?(?:errorlevel\s+\d+|exist\s+(?:"[^"]*"|\S+)|defined\s+\S+|"[^"]*"\s*==\s*"[^"]*"|\S+\s*==\s*\S+|\S+\s+(?:equ|neq|lss|leq|gtr|geq)\s+\S+)\s*', ''
            if ($n -eq $s) { break }
            $s = $n
        }
        $s
    }
    # Cac dong lenh co hieu luc: bo dong trong, rem, ::, echo, call (chi in chuoi / goi lai, khong thuc thi lenh nam trong chuoi).
    function Get-EffectiveCmdLines {
        param([string]$Text)
        @($Text -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object {
                if ($_ -eq '' -or $_ -match '^::') { return $false }
                $c = Get-CmdCommandPart -Line $_
                $c -ne '' -and $c -notmatch '^::' -and $c -notmatch '(?i)^(?:echo|call|rem)\b'
            })
    }
    # Dong lenh goi powershell: bare, "%PS%", hoac duong dan day du.
    $script:PsLineRx = '(?i)^"?(?:%PS%|%SystemRoot%\\(?:System32|Sysnative)\\WindowsPowerShell\\v1\.0\\powershell\.exe|powershell(?:\.exe)?|pwsh(?:\.exe)?)"?\s'
    function Get-LaunchPsLines {
        param([string]$Text)
        $eff = @(Get-EffectiveCmdLines -Text $Text)
        @(for ($i = 0; $i -lt $eff.Count; $i++) {
                $c = Get-CmdCommandPart -Line $eff[$i]
                if ($c -match $script:PsLineRx) { [pscustomobject]@{ Index = $i; Line = $eff[$i]; Cmd = $c } }
            })
    }
    function Get-UnblockLine {
        param([string]$Text)
        @(Get-LaunchPsLines -Text $Text | Where-Object { $_.Cmd -match '(?i)\bUnblock-File\b' })
    }
    # Chuoi ma PowerShell sau -Command "..." cua mot dong (cmd/CommandLineToArgv: \" thanh ").
    function Get-PsCommandCode {
        param([string]$Cmd)
        if ($Cmd -match '(?i)\s-(?:c|command)\s+"(.*)"\s*$') { return ($Matches[1] -replace '\\"', '"') }
        $null
    }
    function Find-InternalHostRefs {
        param([string]$Text)
        $found = New-Object System.Collections.Generic.List[string]
        foreach ($m in [regex]::Matches($Text, '\b(?:\d{1,3}\.){3}\d{1,3}\b')) { $found.Add($m.Value) }
        foreach ($m in [regex]::Matches($Text, '(?i)\b[a-z0-9_-]+(?:\.[a-z0-9_-]+)*\.(?:local|lan|corp|internal|intranet|home|private|priv|domain|localdomain)\b')) { $found.Add($m.Value.ToLowerInvariant()) }
        foreach ($m in [regex]::Matches($Text, '(?i)\bkms[-_]?\d+\b')) { $found.Add($m.Value.ToLowerInvariant()) }
        @($found)
    }
    # IPv4 thuoc day rieng (10.x.x.x, 192.168.x.x, 172.16-31.x.x). Test khong nhung IP that: chi do theo mau, va chi cho phep vai IP gia dung lam fixture.
    $script:PrivateIpRx = '(?<![\d.])(?:10\.\d{1,3}\.\d{1,3}\.\d{1,3}|192\.168\.\d{1,3}\.\d{1,3}|172\.(?:1[6-9]|2\d|3[01])\.\d{1,3}\.\d{1,3})(?!\d|\.\d)'
    $script:FakePrivateIps = @('10.0.0.5', '10.1.2.3', '192.168.0.1', '172.16.0.1', '172.31.9.9')
    function Find-PrivateIpRefs {
        param([string]$Text)
        @([regex]::Matches($Text, $script:PrivateIpRx) | ForEach-Object { $_.Value })
    }
    # Mo phong dong gui `powershell ... -Command "<ma>"`: chay ma do voi Get-ChildItem/Unblock-File gia (ghi tham so) va DQM_DIR = $DirPath.
    function Invoke-UnblockSimulation {
        param([string]$Cmd, [string]$DirPath)
        $res = [pscustomobject]@{ LiteralPath = $null; Recurse = $false; File = $false; Calls = 0; Unblocked = 0; Error = $null }
        $code = Get-PsCommandCode -Cmd $Cmd
        if (-not $code) { $res.Error = 'khong tach duoc chuoi sau -Command'; return $res }
        $script:unblockSim = $res
        $envBefore = $env:DQM_DIR
        try {
            $env:DQM_DIR = $DirPath
            function Get-ChildItem {
                [CmdletBinding()]
                param([string]$LiteralPath, [switch]$Recurse, [switch]$File, [switch]$Force)
                $script:unblockSim.Calls++
                $script:unblockSim.LiteralPath = $LiteralPath
                $script:unblockSim.Recurse = [bool]$Recurse
                $script:unblockSim.File = [bool]$File
                [pscustomobject]@{ FullName = (Join-Path $LiteralPath 'a.ps1') }
            }
            function Unblock-File {
                [CmdletBinding()]
                param([Parameter(ValueFromPipeline)]$InputObject)
                process { $script:unblockSim.Unblocked++ }
            }
            try { & ([scriptblock]::Create($code)) } catch { $res.Error = $_.Exception.Message }
        }
        finally {
            if ($null -eq $envBefore) { Remove-Item Env:DQM_DIR -ErrorAction SilentlyContinue } else { $env:DQM_DIR = $envBefore }
        }
        $res
    }
    $script:LaunchText = Get-Content -LiteralPath $script:LaunchPath -Raw
    function New-TestRect { param($X, $Y, $W, $H) [pscustomobject]@{ X = $X; Y = $Y; Width = $W; Height = $H } }
}

Describe 'TC-1 Launch.cmd tu go chan (Unblock-File de quy) qua bien moi truong DQM_DIR' {
    It 'co dung mot dong powershell -NoProfile -ExecutionPolicy Bypass -Command chay Get-ChildItem -LiteralPath $env:DQM_DIR -Recurse -File | Unblock-File' {
        $u = @(Get-UnblockLine -Text $script:LaunchText)
        $u.Count | Should -Be 1
        $c = $u[0].Cmd
        $c | Should -Match '(?i)\s-NoProfile\b'
        $c | Should -Match '(?i)-ExecutionPolicy\s+Bypass\b'
        $c | Should -Match '(?i)\s-(?:c|command)\s+"'
        $c | Should -Match '(?i)Get-ChildItem\s+-LiteralPath\s+\$env:DQM_DIR\b'
        $c | Should -Match '(?i)\s-Recurse\b'
        $c | Should -Match '(?i)\s-File\b'
        $c | Should -Match '(?i)\|\s*Unblock-File\b'
    }
    It 'co dung mot dong set "DQM_DIR=%~dp0" dung truoc dong go chan' {
        $eff = @(Get-EffectiveCmdLines -Text $script:LaunchText)
        $set = @(for ($i = 0; $i -lt $eff.Count; $i++) { if ($eff[$i] -match '(?i)^@?set\s+"DQM_DIR=%~dp0"$') { $i } })
        $set.Count | Should -Be 1
        $u = @(Get-UnblockLine -Text $script:LaunchText)
        $u.Count | Should -Be 1
        $set[0] | Should -BeLessThan $u[0].Index
    }
    It 'fixture: Launch.cmd cu (khong co dong go chan) bi bat' {
        $old = @('@echo off', 'set "DQM_SELF=%~f0"', 'net session >nul 2>&1', '"%PS%" -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Gui\OfficeDQM-Gui.ps1"') -join "`r`n"
        @(Get-UnblockLine -Text $old).Count | Should -Be 0
    }
    It 'fixture: dong go chan chi nam trong echo/rem khong tinh' {
        $fx = @('@echo off', 'echo powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath $env:DQM_DIR -Recurse | Unblock-File"',
            'rem powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath $env:DQM_DIR -Recurse | Unblock-File"') -join "`r`n"
        @(Get-UnblockLine -Text $fx).Count | Should -Be 0
    }
}

Describe 'TC-2 go chan va Bypass truoc khi nap bat ky script/module nao' {
    It 'dong go chan dung truoc dong "%PS%" nap GUI va truoc moi dong powershell nap file' {
        $u = @(Get-UnblockLine -Text $script:LaunchText)
        $u.Count | Should -Be 1
        $ps = @(Get-LaunchPsLines -Text $script:LaunchText)
        $gui = @($ps | Where-Object { $_.Cmd -match '(?i)^"%PS%"' -and $_.Cmd -match '(?i)OfficeDQM-Gui\.ps1' })
        $gui.Count | Should -Be 1
        $u[0].Index | Should -BeLessThan $gui[0].Index
        foreach ($p in $ps) {
            if ($p.Cmd -match '(?i)\s-File\s+[^-\s]') { $u[0].Index | Should -BeLessThan $p.Index -Because $p.Line }
        }
    }
    It 'dong go chan khong tu nap file .ps1/.psm1, Import-Module hay -File kem duong dan' {
        $u = @(Get-UnblockLine -Text $script:LaunchText)
        $u.Count | Should -Be 1
        $u[0].Cmd | Should -Not -Match '(?i)\.ps1|\.psm1|Import-Module|\s-File\s+[^-\s]'
    }
    It 'moi dong goi powershell trong Launch.cmd (ca dong xin UAC) deu co -ExecutionPolicy Bypass' {
        $ps = @(Get-LaunchPsLines -Text $script:LaunchText)
        $ps.Count | Should -BeGreaterOrEqual 3
        foreach ($p in $ps) { $p.Cmd | Should -Match '(?i)-ExecutionPolicy\s+Bypass\b' -Because $p.Line }
    }
    It 'fixture: dong powershell thieu Bypass bi bat' {
        $fx = @('powershell -NoProfile -Command "Start-Process -FilePath $env:DQM_SELF -Verb RunAs"') -join "`r`n"
        $ps = @(Get-LaunchPsLines -Text $fx)
        $ps.Count | Should -Be 1
        $ps[0].Cmd | Should -Not -Match '(?i)-ExecutionPolicy\s+Bypass\b'
    }
}

Describe 'TC-3 dong go chan nhan dung duong dan co ky tu dac biet' {
    BeforeAll {
        $u = @(Get-UnblockLine -Text $script:LaunchText)
        $script:unblockCmd = if ($u.Count -eq 1) { $u[0].Cmd } else { '' }
    }
    It 'dong go chan khong chua % va ma sau -Command khong chua dau nhay kep' {
        $script:unblockCmd | Should -Not -BeNullOrEmpty
        $script:unblockCmd.Contains('%') | Should -BeFalse
        (Get-PsCommandCode -Cmd $script:unblockCmd) | Should -Not -BeNullOrEmpty
        (Get-PsCommandCode -Cmd $script:unblockCmd).Contains('"') | Should -BeFalse
    }
    It 'mo phong: -LiteralPath nhan dung nguyen van duong dan (<Name>), Recurse va -File bat, Unblock-File duoc goi, khong loi' -ForEach @(
        @{ Name = 'binh thuong'; Path = 'C:\Tools\OfficeDQM\' }
        @{ Name = 'khoang trang va (x86)'; Path = 'C:\Program Files (x86)\Office DQM\' }
        @{ Name = 'co $'; Path = 'C:\Users\Nam$Admin\Office-DQM\' }
        @{ Name = 'co $env:TEMP'; Path = 'C:\Test$env:TEMP\' }
        @{ Name = 'co $(...) (ma gia chi nem loi)'; Path = 'C:\Test$(throw ''INJECTED'')\Tool Office\' }
        @{ Name = 'co dau huyen'; Path = 'C:\Users\a`b\' }
        @{ Name = 'co dau nhay don'; Path = 'C:\Users\O''Brien\Office-DQM\' }
        @{ Name = 'co ; , {} # @'; Path = 'C:\a;b,{c}#d@e\' }
        @{ Name = 'tieng Viet co dau'; Path = "C:\Th$([char]0x01B0) m$([char]0x1EE5)c\" }) {
        $script:unblockCmd | Should -Not -BeNullOrEmpty
        $r = Invoke-UnblockSimulation -Cmd $script:unblockCmd -DirPath $Path
        $r.Error | Should -BeNullOrEmpty
        $r.Calls | Should -Be 1
        $r.LiteralPath | Should -BeExactly $Path
        $r.Recurse | Should -BeTrue
        $r.File | Should -BeTrue
        $r.Unblocked | Should -Be 1
    }
    It 'fixture: dong dan duong dan thang vao ma (kieu %~dp0 trong -Command) bi bat vi chua %' {
        $bad = 'powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath ''%~dp0'' -Recurse | Unblock-File"'
        $bad.Contains('%') | Should -BeTrue
    }
}

Describe 'TC-4 giu nguyen hanh vi cu: admin, UAC, 64-bit, STA, loi go chan khong chan GUI' {
    It 'van co net session, UAC RunAs voi $env:DQM_SELF, chon Sysnative, "%PS%" -STA -File Gui\OfficeDQM-Gui.ps1' {
        $eff = @(Get-EffectiveCmdLines -Text $script:LaunchText | ForEach-Object { Get-CmdCommandPart -Line $_ })
        @($eff | Where-Object { $_ -match '(?i)^net\s+session\b' }).Count | Should -Be 1
        @($eff | Where-Object { $_ -match '(?i)Start-Process\s+-FilePath\s+\$env:DQM_SELF\s+-Verb\s+RunAs\b' }).Count | Should -Be 1
        @($eff | Where-Object { $_ -match '(?i)Sysnative\\WindowsPowerShell\\v1\.0\\powershell\.exe' }).Count | Should -BeGreaterOrEqual 1
        $run = @($eff | Where-Object { $_ -match '(?i)^"%PS%"' })
        $run.Count | Should -Be 1
        $run[0] | Should -Match '(?i)\s-STA\b'
        $run[0] | Should -Match '(?i)-File\s+"%~dp0Gui\\OfficeDQM-Gui\.ps1"'
    }
    It 'Get-ChildItem va Unblock-File trong dong go chan deu co -ErrorAction SilentlyContinue (loi khong chan viec mo GUI)' {
        $u = @(Get-UnblockLine -Text $script:LaunchText)
        $u.Count | Should -Be 1
        $code = Get-PsCommandCode -Cmd $u[0].Cmd
        $code | Should -Not -BeNullOrEmpty
        $parts = @($code -split '\|')
        $parts.Count | Should -Be 2
        foreach ($p in $parts) { $p | Should -Match '(?i)-ErrorAction\s+SilentlyContinue\b' }
    }
    It 'Launch.cmd van chi ASCII, khong an cua so, khong lenh ma hoa' {
        $bytes = [IO.File]::ReadAllBytes($script:LaunchPath)
        @($bytes | Where-Object { $_ -gt 127 }).Count | Should -Be 0
        $script:LaunchText | Should -Not -Match 'WindowStyle\s+Hidden'
        $script:LaunchText | Should -Not -Match 'EncodedCommand|FromBase64String|DownloadString'
    }
}

Describe 'TC-5 co kms.config.json trong goi: tu dien host va cong' {
    BeforeEach {
        $script:tool = Join-Path $TestDrive ("tool-" + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tool | Out-Null
        $script:user = Join-Path $TestDrive ("user-" + [guid]::NewGuid().ToString('N') + '.json')
    }
    It 'duong dan file la ThuMucTool\kms.config.json' {
        Get-GuiPackageConfigPath -ToolRoot $script:tool | Should -Be (Join-Path $script:tool 'kms.config.json')
    }
    It 'file hop le: lay KmsHost/KmsPort cua file, Source = package' {
        Set-Content -LiteralPath (Join-Path $script:tool 'kms.config.json') -Value '{"KmsHost":"kms.congty.local","KmsPort":1689}'
        $d = Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user
        $d.KmsHost | Should -Be 'kms.congty.local'
        $d.KmsPort | Should -Be 1689
        $d.Source | Should -Be 'package'
    }
    It 'file chi co host: cong 1688' {
        Set-Content -LiteralPath (Join-Path $script:tool 'kms.config.json') -Value '{"KmsHost":"kms.congty.local"}'
        $d = Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user
        $d.KmsHost | Should -Be 'kms.congty.local'
        $d.KmsPort | Should -Be 1688
        $d.Source | Should -Be 'package'
    }
    It 'doc duoc file co BOM UTF-8, CRLF va khoang trang thua quanh host' {
        $json = "{`r`n  `"KmsHost`": `"  kms.congty.local  `",`r`n  `"KmsPort`": `"1688`"`r`n}`r`n"
        [IO.File]::WriteAllText((Join-Path $script:tool 'kms.config.json'), $json, (New-Object System.Text.UTF8Encoding($true)))
        $d = Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user
        $d.KmsHost | Should -Be 'kms.congty.local'
        $d.KmsPort | Should -Be 1688
        $d.Source | Should -Be 'package'
    }
    It 'host la IPv4 hop le cung duoc dien san' {
        Set-Content -LiteralPath (Join-Path $script:tool 'kms.config.json') -Value '{"KmsHost":"192.0.2.10","KmsPort":1688}'
        (Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user).KmsHost | Should -Be '192.0.2.10'
    }
}

Describe 'TC-6 khong co file: de trong nhu cu; co cau hinh da nho thi dung; file trong goi thang' {
    BeforeEach {
        $script:tool = Join-Path $TestDrive ("tool-" + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tool | Out-Null
        $script:user = Join-Path $TestDrive ("user-" + [guid]::NewGuid().ToString('N') + '.json')
    }
    It 'khong co ca hai: host rong, cong 1688, Source = none' {
        $d = Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user
        $d.KmsHost | Should -Be ''
        $d.KmsPort | Should -Be 1688
        $d.Source | Should -Be 'none'
    }
    It 'thu muc tool khong ton tai: van de trong, khong nem loi' {
        { Get-GuiKmsDefaults -ToolRoot (Join-Path $TestDrive 'khong-co-thu-muc') -UserConfigPath $script:user } | Should -Not -Throw
        (Get-GuiKmsDefaults -ToolRoot (Join-Path $TestDrive 'khong-co-thu-muc') -UserConfigPath $script:user).Source | Should -Be 'none'
    }
    It 'chi co cau hinh da nho (ProgramData): dung no, Source = user' {
        Save-GuiConfig -Path $script:user -KmsHost 'kms-cu.congty.local' -KmsPort 1690
        $d = Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user
        $d.KmsHost | Should -Be 'kms-cu.congty.local'
        $d.KmsPort | Should -Be 1690
        $d.Source | Should -Be 'user'
    }
    It 'khong truyen -UserConfigPath: doc %ProgramData%\OfficeDQM\config.json (mac dinh), Source = user' {
        $pd = Join-Path $TestDrive ('pd-' + [guid]::NewGuid().ToString('N'))
        $old = $env:ProgramData
        try {
            $env:ProgramData = $pd
            Save-GuiConfig -Path (Join-Path (Join-Path $pd 'OfficeDQM') 'config.json') -KmsHost 'kms-nho.congty.local' -KmsPort 1691
            $d = Get-GuiKmsDefaults -ToolRoot $script:tool
            $d.KmsHost | Should -Be 'kms-nho.congty.local'
            $d.KmsPort | Should -Be 1691
            $d.Source | Should -Be 'user'
        }
        finally { if ($null -eq $old) { Remove-Item Env:ProgramData -ErrorAction SilentlyContinue } else { $env:ProgramData = $old } }
    }
    It 'khong truyen -UserConfigPath, ProgramData khong co file: de trong, Source = none; file trong goi van thang ProgramData mac dinh' {
        $pd = Join-Path $TestDrive ('pd-' + [guid]::NewGuid().ToString('N'))
        $old = $env:ProgramData
        try {
            $env:ProgramData = $pd
            $d = Get-GuiKmsDefaults -ToolRoot $script:tool
            $d.KmsHost | Should -Be ''
            $d.Source | Should -Be 'none'
            Save-GuiConfig -Path (Join-Path (Join-Path $pd 'OfficeDQM') 'config.json') -KmsHost 'kms-nho.congty.local' -KmsPort 1691
            Set-Content -LiteralPath (Join-Path $script:tool 'kms.config.json') -Value '{"KmsHost":"kms.congty.local","KmsPort":1688}'
            $d2 = Get-GuiKmsDefaults -ToolRoot $script:tool
            $d2.KmsHost | Should -Be 'kms.congty.local'
            $d2.Source | Should -Be 'package'
        }
        finally { if ($null -eq $old) { Remove-Item Env:ProgramData -ErrorAction SilentlyContinue } else { $env:ProgramData = $old } }
    }
    It 'co ca hai: file trong goi thang (host va cong)' {
        Save-GuiConfig -Path $script:user -KmsHost 'kms-cu.congty.local' -KmsPort 1690
        Set-Content -LiteralPath (Join-Path $script:tool 'kms.config.json') -Value '{"KmsHost":"kms.congty.local","KmsPort":1688}'
        $d = Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user
        $d.KmsHost | Should -Be 'kms.congty.local'
        $d.KmsPort | Should -Be 1688
        $d.Source | Should -Be 'package'
    }
}

Describe 'TC-7 file cau hinh trong goi sai: khong nem loi, bo qua dung cach' {
    BeforeEach {
        $script:tool = Join-Path $TestDrive ("tool-" + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tool | Out-Null
        $script:user = Join-Path $TestDrive ("user-" + [guid]::NewGuid().ToString('N') + '.json')
        $script:pkg = Join-Path $script:tool 'kms.config.json'
    }
    It 'noi dung hong (<Name>): khong nem loi, host rong, Source = none' -ForEach @(
        @{ Name = 'JSON sai'; Body = '{ not json' }
        @{ Name = 'rong'; Body = '' }
        @{ Name = 'mang'; Body = '["kms.congty.local"]' }
        @{ Name = 'chuoi'; Body = '"kms.congty.local"' }
        @{ Name = 'thieu host'; Body = '{"KmsPort":1688}' }
        @{ Name = 'host rong'; Body = '{"KmsHost":"","KmsPort":1688}' }
        @{ Name = 'host khong phai chuoi'; Body = '{"KmsHost":12345,"KmsPort":1688}' }
        @{ Name = 'host co khoang trang va dau ;'; Body = '{"KmsHost":"a b; calc","KmsPort":1688}' }
        @{ Name = 'host co ky tu lenh'; Body = '{"KmsHost":"kms.congty.local & calc","KmsPort":1688}' }) {
        Set-Content -LiteralPath $script:pkg -Value $Body
        { Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user } | Should -Not -Throw
        $d = Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user
        $d.KmsHost | Should -Be ''
        $d.KmsPort | Should -Be 1688
        $d.Source | Should -Be 'none'
    }
    It 'host sai: bo ca file, roi ve cau hinh da nho' {
        Save-GuiConfig -Path $script:user -KmsHost 'kms-cu.congty.local' -KmsPort 1690
        Set-Content -LiteralPath $script:pkg -Value '{"KmsHost":"a b; calc","KmsPort":1688}'
        $d = Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user
        $d.KmsHost | Should -Be 'kms-cu.congty.local'
        $d.KmsPort | Should -Be 1690
        $d.Source | Should -Be 'user'
    }
    It 'cong sai (<Port>): giu host, dung cong 1688' -ForEach @(@{ Port = '0' }, @{ Port = '70000' }, @{ Port = '-5' }, @{ Port = '"abc"' }, @{ Port = '1688.5' }, @{ Port = 'null' }) {
        Set-Content -LiteralPath $script:pkg -Value ('{{"KmsHost":"kms.congty.local","KmsPort":{0}}}' -f $Port)
        $d = Get-GuiKmsDefaults -ToolRoot $script:tool -UserConfigPath $script:user
        $d.KmsHost | Should -Be 'kms.congty.local'
        $d.KmsPort | Should -Be 1688
        $d.Source | Should -Be 'package'
    }
}

Describe 'TC-8 GUI lay gia tri ban dau tu Get-GuiKmsDefaults; loi KMS khong doi' {
    BeforeAll {
        $errs = $null; $tok = $null
        $script:guiAst = [System.Management.Automation.Language.Parser]::ParseFile($script:GuiPath, [ref]$tok, [ref]$errs)
        $script:guiParseErrors = @($errs).Count
        $script:guiCmds = @($script:guiAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true))
        $isAssign = { param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }
        $script:guiAssigns = @($script:guiAst.FindAll($isAssign, $true))
        # Ten bien (bo $script:) duoc gan tu mot bieu thuc chua lenh Get-GuiKmsDefaults.
        $script:defaultsVars = @($script:guiAssigns | Where-Object {
                $_.Left -is [System.Management.Automation.Language.VariableExpressionAst] -and
                @($_.Right.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-GuiKmsDefaults' }, $true)).Count -ge 1
            } | ForEach-Object { $_.Left.VariablePath.UserPath -replace '^(?i:script|global|local):', '' })
        # Gan .Text/.Value cua mot o (TxtHost/NumPort) tu thanh vien KmsHost/KmsPort cua bien do.
        function Test-ControlSeededFrom {
            param([string]$Control, [string]$Prop, [string]$Member)
            $hit = @($script:guiAssigns | Where-Object {
                    $l = $_.Left
                    $l -is [System.Management.Automation.Language.MemberExpressionAst] -and "$($l.Member)" -eq $Prop -and
                    $l.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and
                    ($l.Expression.VariablePath.UserPath -replace '^(?i:script|global|local):', '') -eq $Control -and
                    @($_.Right.FindAll({
                                param($n)
                                $n -is [System.Management.Automation.Language.MemberExpressionAst] -and "$($n.Member)" -eq $Member -and
                                $n.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and
                                (($n.Expression.VariablePath.UserPath -replace '^(?i:script|global|local):', '') -in $script:defaultsVars)
                            }, $true)).Count -ge 1
                })
            $hit.Count -ge 1
        }
    }
    It 'GUI parse khong loi va goi Get-GuiKmsDefaults, khong con goi Read-GuiConfig truc tiep' {
        $script:guiParseErrors | Should -Be 0
        @($script:guiCmds | Where-Object { $_.GetCommandName() -eq 'Get-GuiKmsDefaults' }).Count | Should -BeGreaterOrEqual 1
        @($script:guiCmds | Where-Object { $_.GetCommandName() -eq 'Read-GuiConfig' }).Count | Should -Be 0
    }
    It 'Get-GuiKmsDefaults duoc goi voi -ToolRoot la thu muc cha cua Gui' {
        $call = @($script:guiCmds | Where-Object { $_.GetCommandName() -eq 'Get-GuiKmsDefaults' })[0]
        $call | Should -Not -BeNullOrEmpty
        $call.Extent.Text | Should -Match '-ToolRoot'
        $text = Get-Content -LiteralPath $script:GuiPath -Raw
        $text | Should -Match '(?s)Split-Path\s+-Path\s+\$PSScriptRoot\s+-Parent'
    }
    It 'o KMS host (.Text) duoc gan tu .KmsHost va o Cong (.Value) tu .KmsPort cua bien nhan ket qua Get-GuiKmsDefaults (hoac New-GuiSettings cua no)' {
        $script:defaultsVars.Count | Should -BeGreaterOrEqual 1
        (Test-ControlSeededFrom -Control 'TxtHost' -Prop 'Text' -Member 'KmsHost') | Should -BeTrue
        (Test-ControlSeededFrom -Control 'NumPort' -Prop 'Value' -Member 'KmsPort') | Should -BeTrue
    }
    It 'New-GuiSettings -Config (Get-GuiKmsDefaults ...) giu nguyen host va cong cua file trong goi (duong dan gia tri that cua GUI)' {
        $tool = Join-Path $TestDrive 'gui-seed'
        New-Item -ItemType Directory -Path $tool | Out-Null
        Set-Content -LiteralPath (Join-Path $tool 'kms.config.json') -Value '{"KmsHost":"kms.congty.local","KmsPort":1699}'
        $s = New-GuiSettings -Config (Get-GuiKmsDefaults -ToolRoot $tool -UserConfigPath (Join-Path $TestDrive 'none-seed.json'))
        $s.KmsHost | Should -Be 'kms.congty.local'
        $s.KmsPort | Should -Be 1699
    }
    It 'fixture: GUI cu (gan tu Read-GuiConfig, khong qua Get-GuiKmsDefaults) bi bat' {
        $code = '$script:Settings = New-GuiSettings -Config (Read-GuiConfig); $script:TxtHost.Text = [string]$script:Settings.KmsHost'
        $a = [System.Management.Automation.Language.Parser]::ParseInput($code, [ref]$null, [ref]$null)
        @($a.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-GuiKmsDefaults' }, $true)).Count | Should -Be 0
    }
    It 'GUI van luu cau hinh da nhap (Save-GuiConfig) va van kiem tra truoc khi chay (Test-GuiSettings)' {
        @($script:guiCmds | Where-Object { $_.GetCommandName() -eq 'Save-GuiConfig' }).Count | Should -BeGreaterOrEqual 1
        @($script:guiCmds | Where-Object { $_.GetCommandName() -eq 'Test-GuiSettings' }).Count | Should -BeGreaterOrEqual 1
    }
    It 'loi giu nguyen buoc kiem tra ket noi KMS truoc khi kich hoat (Test-KmsConnection duoc goi trong Assert-DqmKmsReachable)' {
        $core = Get-Content -LiteralPath $script:CorePath -Raw
        $core | Should -Match '(?s)function Assert-DqmKmsReachable.*?Test-KmsConnection'
    }
    It 'src/OfficeDQM.psm1 khong doi so voi nhanh goc feat/hom-389-gui (SHA-256 sau khi bo CR)' {
        $text = [IO.File]::ReadAllText($script:CorePath).Replace("`r", '')
        $sha = [Security.Cryptography.SHA256]::Create()
        $hash = -join ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($text)) | ForEach-Object { $_.ToString('x2') })
        $hash | Should -Be 'd3aeb13f45b2458fafaca3c1451df13a446b7744cc15ed1af25464f8af8138c2'
    }
}

Describe 'TC-9 repo: kms.config.json nam trong .gitignore, chi co file mau, khong ro ri IP that' {
    It '.gitignore co dong kms.config.json' {
        $lines = @(Get-Content -LiteralPath (Join-Path $script:Root '.gitignore') | ForEach-Object { $_.Trim() })
        $lines | Should -Contain 'kms.config.json'
    }
    It 'co kms.config.example.json la JSON hop le, co KmsHost va KmsPort, host gia kms.congty.local' {
        $p = Join-Path $script:Root 'kms.config.example.json'
        Test-Path -LiteralPath $p | Should -BeTrue
        $j = Get-Content -LiteralPath $p -Raw | ConvertFrom-Json
        $j.PSObject.Properties.Name | Should -Contain 'KmsHost'
        $j.PSObject.Properties.Name | Should -Contain 'KmsPort'
        $j.KmsHost | Should -Be 'kms.congty.local'
        [int]$j.KmsPort | Should -Be 1688
    }
    It 'file mau doc duoc qua Get-GuiKmsDefaults khi doi ten thanh kms.config.json' {
        $p = Join-Path $script:Root 'kms.config.example.json'
        Test-Path -LiteralPath $p | Should -BeTrue
        $tool = Join-Path $TestDrive 'ex-tool'
        New-Item -ItemType Directory -Path $tool | Out-Null
        Copy-Item -LiteralPath $p -Destination (Join-Path $tool 'kms.config.json')
        $d = Get-GuiKmsDefaults -ToolRoot $tool -UserConfigPath (Join-Path $TestDrive 'none.json')
        $d.KmsHost | Should -Be 'kms.congty.local'
        $d.Source | Should -Be 'package'
    }
    It 'bo do IP rieng bat 10.x / 192.168.x / 172.16-31.x va khong bat dia chi ngoai day rieng, so phien ban, so cong' {
        (Find-PrivateIpRefs -Text 'a 10.1.2.3 b') | Should -Be @('10.1.2.3')
        (Find-PrivateIpRefs -Text 'host=192.168.0.1:1688') | Should -Be @('192.168.0.1')
        (Find-PrivateIpRefs -Text '172.16.0.1 va 172.31.9.9') | Should -Be @('172.16.0.1', '172.31.9.9')
        (Find-PrivateIpRefs -Text '172.15.0.1 172.32.0.1 192.0.2.10 8.8.8.8 127.0.0.1 16.0.4266.1001 10.0.19045.1234') | Should -BeNullOrEmpty
    }
    It 'khong file nao trong repo (tru .git) chua IPv4 thuoc day rieng; chi tep tests/*.Tests.ps1 duoc dung vai IP gia fixture' {
        $files = @(Get-ChildItem -LiteralPath $script:Root -File -Recurse -Force | Where-Object { $_.FullName -notmatch '[\\/]\.git[\\/]' })
        $files.Count | Should -BeGreaterThan 5
        $bad = @()
        foreach ($f in $files) {
            if ($f.Extension -in '.dll', '.exe', '.png', '.jpg', '.zip') { continue }
            $refs = @(Find-PrivateIpRefs -Text (Get-Content -LiteralPath $f.FullName -Raw -ErrorAction SilentlyContinue))
            # IP gia fixture chi duoc mien ngay trong cac tep test (tests/*.Tests.ps1); moi tep khac khong duoc co bat ky IPv4 rieng nao, ke ca IP gia.
            if ($f.DirectoryName -eq $script:TestsDir -and $f.Name -like '*.Tests.ps1') { $refs = @($refs | Where-Object { $_ -notin $script:FakePrivateIps }) }
            if ($refs.Count -gt 0) { $bad += $f.FullName }
        }
        $bad | Should -BeNullOrEmpty -Because 'file chua IPv4 rieng khong thuoc fixture gia (khong in gia tri IP)'
    }
    It 'Gui/, Launch.cmd, kms.config.example.json, README khong co IPv4/hostname noi bo (chi cho phep vi du gia kms.congty.local)' {
        $files = @(Get-ChildItem -LiteralPath $script:GuiDir -File -Recurse) + @(Get-Item $script:LaunchPath) + @(Get-Item (Join-Path $script:Root 'kms.config.example.json')) + @(Get-Item (Join-Path $script:Root 'README.md'))
        foreach ($f in $files) {
            $refs = @(Find-InternalHostRefs -Text (Get-Content -LiteralPath $f.FullName -Raw) | Where-Object { $_ -ne 'kms.congty.local' -and $_ -notmatch '^16\.0\.' })
            $refs | Should -BeNullOrEmpty -Because $f.Name
        }
    }
}

Describe 'TC-10 bo cuc man 1/4: Cong thay du canh KMS host, chu thich xuong dong' {
    BeforeAll {
        $script:hint = Get-GuiKmsHintText
        function Get-RectProps { param($Layout) @('HostLabel', 'HostBox', 'PortLabel', 'PortBox', 'Hint', 'SuiteLabel', 'SuiteBox', 'EditionLabel', 'EditionBox', 'LangLabel', 'LangBox', 'VisioCheck', 'ProjectCheck', 'AdvancedGroup') }
        function Test-RectOverlap {
            param($A, $B)
            ($A.X -lt ($B.X + $B.Width)) -and ($B.X -lt ($A.X + $A.Width)) -and ($A.Y -lt ($B.Y + $B.Height)) -and ($B.Y -lt ($A.Y + $A.Height))
        }
        function Get-NeededHeight { param([string]$Text, [int]$Width) [int]([Math]::Ceiling($Text.Length * 8.0 / $Width)) * 20 }
    }
    It 'chu thich la chuoi tieng Viet khong rong, nhac kms.config.json' {
        $script:hint | Should -Not -BeNullOrEmpty
        $script:hint | Should -Match 'kms\.config\.json'
    }
    It 'bo cuc (be rong <W>) co du cac o, moi o nam tron trong be rong va chua le phai >= 16' -ForEach @(
        @{ W = 744 }, @{ W = 864 }, @{ W = 1200 }) {
        $l = Get-GuiConfigLayout -ClientWidth $W -HintText $script:hint
        foreach ($n in (Get-RectProps -Layout $l)) {
            $l.PSObject.Properties.Name | Should -Contain $n
            $r = $l.$n
            $r.X | Should -BeGreaterOrEqual 0 -Because $n
            $r.Y | Should -BeGreaterOrEqual 0 -Because $n
            $r.Width | Should -BeGreaterThan 0 -Because $n
            $r.Height | Should -BeGreaterThan 0 -Because $n
            ($r.X + $r.Width) | Should -BeLessOrEqual ($W - 16) -Because "$n rong $W"
        }
    }
    It 'o Cong cung hang voi KMS host, nam ben phai, khong de len KMS host (be rong <W>)' -ForEach @(
        @{ W = 744 }, @{ W = 864 }, @{ W = 1200 }) {
        $l = Get-GuiConfigLayout -ClientWidth $W -HintText $script:hint
        $l.PortBox.Y | Should -Be $l.HostBox.Y
        $l.PortLabel.Y | Should -Be $l.HostLabel.Y
        $l.PortBox.X | Should -BeGreaterOrEqual ($l.HostBox.X + $l.HostBox.Width + 8)
        $l.PortBox.Width | Should -BeGreaterOrEqual 80
        $l.HostBox.Width | Should -BeGreaterOrEqual 200
        $l.PortLabel.X | Should -Be $l.PortBox.X
    }
    It 'khong co hai o nao chong nhau (be rong <W>)' -ForEach @(
        @{ W = 744 }, @{ W = 864 }, @{ W = 1200 }) {
        $l = Get-GuiConfigLayout -ClientWidth $W -HintText $script:hint
        $names = @(Get-RectProps -Layout $l)
        for ($i = 0; $i -lt $names.Count; $i++) {
            for ($j = $i + 1; $j -lt $names.Count; $j++) {
                (Test-RectOverlap -A $l.($names[$i]) -B $l.($names[$j])) | Should -BeFalse -Because "$($names[$i]) de len $($names[$j])"
            }
        }
    }
    It 'chu thich rong bang vung chua, cao du cho so dong uoc tinh (8 px/ky tu) cua noi dung that (be rong <W>)' -ForEach @(
        @{ W = 744 }, @{ W = 864 }, @{ W = 1200 }) {
        $l = Get-GuiConfigLayout -ClientWidth $W -HintText $script:hint
        $l.Hint.Width | Should -Be ($W - 32)
        $l.Hint.Height | Should -BeGreaterOrEqual (Get-NeededHeight -Text $script:hint -Width $l.Hint.Width)
    }
    It 'chu thich dai gap doi thi cao hon (chieu cao theo noi dung, khong co dinh)' {
        $short = Get-GuiConfigLayout -ClientWidth 744 -HintText 'Ngan.'
        $long = Get-GuiConfigLayout -ClientWidth 744 -HintText ($script:hint * 3)
        $long.Hint.Height | Should -BeGreaterThan $short.Hint.Height
        $long.Hint.Height | Should -BeGreaterOrEqual (Get-NeededHeight -Text ($script:hint * 3) -Width $long.Hint.Width)
        # cac o phia duoi tu doi xuong, khong de len chu thich
        $long.SuiteBox.Y | Should -BeGreaterThan ($long.Hint.Y + $long.Hint.Height)
    }
    It 'canh bao trong nhom "Nang cao" nam gon trong nhom va du cao; nhom nam gon trong vung man hinh toi thieu (cao 425)' {
        $l = Get-GuiConfigLayout -ClientWidth 744 -HintText $script:hint
        $l.PSObject.Properties.Name | Should -Contain 'AdvancedWarn'
        $l.AdvancedWarn.X | Should -BeGreaterOrEqual 0
        ($l.AdvancedWarn.X + $l.AdvancedWarn.Width) | Should -BeLessOrEqual $l.AdvancedGroup.Width
        ($l.AdvancedWarn.Y + $l.AdvancedWarn.Height) | Should -BeLessOrEqual $l.AdvancedGroup.Height
        $warnText = 'Cảnh báo: Windows sẽ mất kích hoạt cho đến khi nhập lại key hợp lệ. Mặc định tắt, chỉ bật khi thật sự cần.'
        $l.AdvancedWarn.Height | Should -BeGreaterOrEqual (Get-NeededHeight -Text $warnText -Width $l.AdvancedWarn.Width)
        ($l.AdvancedGroup.Y + $l.AdvancedGroup.Height) | Should -BeLessOrEqual 425
    }
}

Describe 'TC-11 GUI khong con Anchor o man 1; moi o man 1 lay toa do/kich thuoc tu Get-GuiConfigLayout qua Set-GuiRect' {
    BeforeAll {
        $errs = $null; $tok = $null
        $script:ast2 = [System.Management.Automation.Language.Parser]::ParseFile($script:GuiPath, [ref]$tok, [ref]$errs)
        $script:cmds2 = @($script:ast2.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true))
        $script:rectNames = @('HostLabel', 'HostBox', 'PortLabel', 'PortBox', 'Hint', 'SuiteLabel', 'SuiteBox', 'EditionLabel', 'EditionBox', 'LangLabel', 'LangBox', 'VisioCheck', 'ProjectCheck', 'AdvancedGroup', 'AdvancedWarn')
        # ten bien (bo $script:) duoc gan tu Get-GuiConfigLayout
        $script:layoutVars = @($script:ast2.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true) | Where-Object {
                $_.Left -is [System.Management.Automation.Language.VariableExpressionAst] -and
                @($_.Right.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-GuiConfigLayout' }, $true)).Count -ge 1
            } | ForEach-Object { $_.Left.VariablePath.UserPath -replace '^(?i:script|global|local):', '' })
        $script:setRectCalls = @($script:cmds2 | Where-Object { $_.GetCommandName() -eq 'Set-GuiRect' })
    }
    It 'khong co lenh gan .Anchor nao trong Gui/OfficeDQM-Gui.ps1' {
        $assigns = @($script:ast2.FindAll({
                    param($n)
                    $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and
                    $n.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and
                    "$($n.Left.Member)" -eq 'Anchor'
                }, $true))
        $assigns.Count | Should -Be 0
    }
    It 'GUI goi Get-GuiConfigLayout (gan vao mot bien) va Get-GuiKmsHintText' {
        @($script:cmds2 | Where-Object { $_.GetCommandName() -eq 'Get-GuiConfigLayout' }).Count | Should -BeGreaterOrEqual 1
        @($script:cmds2 | Where-Object { $_.GetCommandName() -eq 'Get-GuiKmsHintText' }).Count | Should -BeGreaterOrEqual 1
        $script:layoutVars.Count | Should -BeGreaterOrEqual 1
    }
    It 'Set-GuiRect: dat Left/Top/Width/Height cua mot o tu mot o chu nhat (X,Y,Width,Height)' {
        $c = [pscustomobject]@{ Left = 0; Top = 0; Width = 0; Height = 0 }
        Set-GuiRect -Control $c -Rect (New-TestRect 11 22 333 44)
        $c.Left | Should -Be 11
        $c.Top | Should -Be 22
        $c.Width | Should -Be 333
        $c.Height | Should -Be 44
    }
    It 'moi o trong layout (<Name>): DUNG MOT loi goi Set-GuiRect ghep -Control (rieng, khong trung) voi -Rect (bien layout).<Name>' -ForEach @(
        @{ Name = 'HostLabel' }, @{ Name = 'HostBox' }, @{ Name = 'PortLabel' }, @{ Name = 'PortBox' }, @{ Name = 'Hint' }, @{ Name = 'SuiteLabel' }, @{ Name = 'SuiteBox' },
        @{ Name = 'EditionLabel' }, @{ Name = 'EditionBox' }, @{ Name = 'LangLabel' }, @{ Name = 'LangBox' }, @{ Name = 'VisioCheck' }, @{ Name = 'ProjectCheck' },
        @{ Name = 'AdvancedGroup' }, @{ Name = 'AdvancedWarn' }) {
        $strip = '^(?i:script|global|local):'
        # Cac cap (Control, Rect) cua moi loi goi Set-GuiRect: tham so dat ten, ca dang "-Control $x" lan "-Control:$x".
        $pairs = @($script:setRectCalls | ForEach-Object {
                $ctl = $null; $rect = $null; $nCtl = 0; $nRect = 0; $nOther = 0
                $els = @($_.CommandElements)
                $used = @{}
                for ($i = 1; $i -lt $els.Count; $i++) {
                    if ($used.ContainsKey($i)) { continue }
                    $e = $els[$i]
                    if ($e -isnot [System.Management.Automation.Language.CommandParameterAst]) { $nOther++; continue }
                    $arg = $null
                    if ($null -ne $e.Argument) { $arg = $e.Argument }
                    elseif ($i + 1 -lt $els.Count -and $els[$i + 1] -isnot [System.Management.Automation.Language.CommandParameterAst]) { $arg = $els[$i + 1]; $used[$i + 1] = $true }
                    # PowerShell cho viet tat ten tham so (-Con, -R): dem theo tien to, moi lan xuat hien tinh 1.
                    $pn = "$($e.ParameterName)"
                    if ($pn.Length -gt 0 -and 'Control'.StartsWith($pn, [System.StringComparison]::OrdinalIgnoreCase)) { $nCtl++; $ctl = $arg }
                    elseif ($pn.Length -gt 0 -and 'Rect'.StartsWith($pn, [System.StringComparison]::OrdinalIgnoreCase)) { $nRect++; $rect = $arg }
                    else { $nOther++ }
                }
                $rectName = $null
                if ($rect -is [System.Management.Automation.Language.MemberExpressionAst] -and
                    $rect.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and
                    (($rect.Expression.VariablePath.UserPath -replace $strip, '') -in $script:layoutVars)) { $rectName = "$($rect.Member)" }
                $ctlName = $null
                if ($ctl -is [System.Management.Automation.Language.VariableExpressionAst]) { $ctlName = ($ctl.VariablePath.UserPath -replace $strip, '') }
                [pscustomobject]@{ Rect = $rectName; Control = $ctlName; Dup = ($nCtl -gt 1 -or $nRect -gt 1); Extra = ($nOther -gt 0) }
            })
        # Bang cap chuan (o layout -> ten bien control), khoa cung cho CA 15 o: 8 o co san + 7 o nhan/chu thich dung bien rieng.
        $expected = @{
            HostLabel = 'LblHost'; HostBox = 'TxtHost'; PortLabel = 'LblPort'; PortBox = 'NumPort'; Hint = 'LblKmsHint'
            SuiteLabel = 'LblSuite'; SuiteBox = 'CmbSuite'; EditionLabel = 'LblEdition'; EditionBox = 'CmbEdition'
            LangLabel = 'LblLang'; LangBox = 'CmbLang'; VisioCheck = 'ChkVisio'; ProjectCheck = 'ChkProject'
            AdvancedGroup = 'GrpAdvanced'; AdvancedWarn = 'LblWinWarn'
        }
        # Moi loi goi Set-GuiRect phai la mot cap (Control <bien>, Rect <bien layout>.<o>) doc duoc; khong co loi goi thua/khac.
        $script:setRectCalls.Count | Should -Be 15 -Because 'dung 15 loi goi Set-GuiRect, khong them loi goi nao khac'
        @($pairs | Where-Object { $_.Dup }).Count | Should -Be 0 -Because 'moi Set-GuiRect chi co MOT -Control va MOT -Rect (tham so lap lai gay loi bind trong PowerShell va hong GUI)'
        @($pairs | Where-Object { $_.Extra }).Count | Should -Be 0 -Because 'Set-GuiRect khong co doi so thua/vi tri/tham so khac ngoai -Control va -Rect'
        @($pairs | Where-Object { -not $_.Rect -or -not $_.Control }).Count | Should -Be 0 -Because 'moi Set-GuiRect phai co -Control <bien> va -Rect <bien layout>.<o>'
        $mine = @($pairs | Where-Object { $_.Rect -eq $Name })
        $mine.Count | Should -Be 1 -Because "phai co dung 1 loi goi Set-GuiRect cho o $Name"
        $mine[0].Control | Should -Be $expected[$Name] -Because "$Name phai dat cho bien $($expected[$Name])"
        # khong control nao xuat hien o hai loi goi (case-insensitive), du 15 control khac nhau
        @($pairs | Where-Object { $_.Control -eq $expected[$Name] }).Count | Should -Be 1 -Because "control $($expected[$Name]) bi gan o nhieu hon mot loi goi"
        @($pairs | ForEach-Object { $_.Control.ToLowerInvariant() } | Select-Object -Unique).Count | Should -Be 15
    }
    It 'o co san (TxtHost, NumPort, ChkVisio, ChkProject, GrpAdvanced, CmbSuite, CmbEdition, CmbLang) nam trong cac loi goi Set-GuiRect; khong gan lai Location/Size/Left/Top/Width/Height cho chung' {
        $joined = ($script:setRectCalls | ForEach-Object { $_.Extent.Text }) -join "`n"
        foreach ($v in 'TxtHost', 'NumPort', 'ChkVisio', 'ChkProject', 'GrpAdvanced', 'CmbSuite', 'CmbEdition', 'CmbLang') { $joined | Should -Match ('\$(?:script:)?' + $v + '\b') -Because $v }
        $bad = @($script:ast2.FindAll({
                    param($n)
                    $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and
                    $n.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and
                    "$($n.Left.Member)" -in 'Location', 'Size', 'Left', 'Top', 'Width', 'Height' -and
                    $n.Left.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and
                    (($n.Left.Expression.VariablePath.UserPath -replace '^(?i:script|global|local):', '') -in 'TxtHost', 'NumPort', 'ChkVisio', 'ChkProject', 'GrpAdvanced', 'CmbSuite', 'CmbEdition', 'CmbLang')
                }, $true))
        $bad.Count | Should -Be 0
    }
    It 'GUI khong con chuoi chu thich cu viet cung (bi cat chu)' {
        (Get-Content -LiteralPath $script:GuiPath -Raw) | Should -Not -Match 'Được nhớ lại ở thư mục ProgramData'
    }
    It 'khong con New-Label voi toa do so cung cho hang KMS/Bo Office/Phien ban/Ngon ngu (nhan lay toa do tu layout)' {
        $text = Get-Content -LiteralPath $script:GuiPath -Raw
        $text | Should -Not -Match "New-Label\s+'(?:KMS host[^']*|Cổng:|Bộ Office:|Phiên bản:|Ngôn ngữ:)'\s+\d+\s+\d+"
    }
}

Describe 'TC-12 README: muc "Danh cho nguoi dung cuoi" va huong dan kms.config.json' {
    BeforeAll {
        $script:readme = Get-Content -LiteralPath (Join-Path $script:Root 'README.md') -Raw -Encoding UTF8
        $m = [regex]::Match($script:readme, '(?ms)^#{1,4}\s*Dành cho người dùng cuối[^\r\n]*\r?\n(?<body>.*?)(?=^#{1,4}\s|\z)')
        $script:section = if ($m.Success) { $m.Groups['body'].Value } else { '' }
    }
    It 'co muc "Dành cho người dùng cuối"' {
        $script:section | Should -Not -BeNullOrEmpty
    }
    It 'muc do co dung 3 buoc danh so: tai, giai nen, bam dup Launch.cmd' {
        $steps = @([regex]::Matches($script:section, '(?m)^\s*(\d+)\.\s+(.+)$'))
        $steps.Count | Should -Be 3
        $steps[0].Groups[2].Value | Should -Match '(?i)tải'
        $steps[1].Groups[2].Value | Should -Match '(?i)giải nén'
        $steps[2].Groups[2].Value | Should -Match 'Launch\.cmd'
        $steps[2].Groups[2].Value | Should -Match '(?i)bấm đúp'
    }
    It 'muc do neu ban khong ky so va SmartScreen co the hien 1 lan; tu go chan, khong can go lenh Unblock-File' {
        $script:section | Should -Match '(?i)không ký số|chưa ký số'
        $script:section | Should -Match 'SmartScreen'
        $script:section | Should -Match '(?i)một lần|1 lần'
        $script:section | Should -Match 'Unblock-File'
    }
    It 'README huong dan chu so huu tao kms.config.json tu kms.config.example.json (cong 1688), nen goi roi phat; file khong nam trong git' {
        $script:readme | Should -Match 'kms\.config\.example\.json'
        $script:readme | Should -Match 'kms\.config\.json'
        $script:readme | Should -Match '1688'
        $script:readme | Should -Match '(?i)nén'
        $script:readme | Should -Match '(?i)\.gitignore|không (?:nằm|được đưa|commit)[^\r\n]*git|không đưa lên git'
    }
    It 'README khong chua IP that cua KMS' {
        @(Find-PrivateIpRefs -Text $script:readme).Count | Should -Be 0 -Because 'README khong duoc chua IPv4 rieng (khong in gia tri IP)'
    }
}
