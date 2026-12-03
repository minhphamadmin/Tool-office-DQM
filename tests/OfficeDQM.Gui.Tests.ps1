# Test khoa cho HOM-389 (GUI). Ten test = TC-n trong docs/specs/HOM-389.md.
BeforeAll {
    $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    $script:GuiDir = Join-Path $script:Root 'Gui'
    $script:LogicPath = Join-Path $script:GuiDir 'OfficeDQM.GuiLogic.psm1'
    $script:CorePath = Join-Path (Join-Path $script:Root 'src') 'OfficeDQM.psm1'
    Import-Module $script:CorePath -Force
    if (Test-Path -LiteralPath $script:LogicPath) { Import-Module $script:LogicPath -Force }

    function New-TestSettings {
        param($Suite = 'M365', $Edition = '2021', $AddOn = @(), $KmsHost = '', $KmsPort = 1688, $Language = 'en-us', $RemoveWindowsKey = $false)
        [pscustomobject]@{ KmsHost = $KmsHost; KmsPort = $KmsPort; Suite = $Suite; Edition = $Edition; AddOn = @($AddOn); Language = $Language; RemoveWindowsKey = $RemoveWindowsKey }
    }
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
    # Cac dong lenh co hieu luc cua Launch.cmd: bo dong trong, rem, ::, va moi dong ma lenh that la echo/call/rem
    # (ke ca '@echo', '(echo', 'if ... echo', 'call echo'): cac dong do chi in chuoi hoac goi lai, khong thuc thi lenh nam trong chuoi.
    function Get-EffectiveCmdLines {
        param([string]$Text)
        @($Text -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object {
                if ($_ -eq '' -or $_ -match '^::') { return $false }
                $c = Get-CmdCommandPart -Line $_
                $c -ne '' -and $c -notmatch '^::' -and $c -notmatch '(?i)^(?:echo|call|rem)\b'
            })
    }
    # Danh sach loi cua noi dung Launch.cmd (rong = dat): chi tinh dong lenh that, khong tinh rem/::/echo/call.
    function Get-LaunchCmdProblems {
        param([string]$Text)
        $eff = @(Get-EffectiveCmdLines -Text $Text)
        $cmds = @($eff | ForEach-Object { Get-CmdCommandPart -Line $_ })
        $p = New-Object System.Collections.Generic.List[string]
        if (@($cmds | Where-Object { $_ -match '(?i)^net\s+session\b' }).Count -eq 0) { $p.Add('thieu lenh net session (kiem tra quyen quan tri)') }
        # Dong powershell co -Command: duong dan khong duoc noi suy vao ma PowerShell (khong co '%' nao), qua bien moi truong DQM_SELF.
        $psCmd = @($cmds | Where-Object { $_ -match '(?i)^"?(?:%SystemRoot%\\System32\\WindowsPowerShell\\v1\.0\\)?(?:powershell|pwsh)(?:\.exe)?"?\s' -and $_ -match '(?i)\s-(?:c|command)\b' })
        $uac = @($psCmd | Where-Object { $_ -match '(?i)\bStart-Process\b' -and $_ -match '(?i)-Verb\s+RunAs\b' })
        if ($uac.Count -eq 0) { $p.Add('thieu dong powershell -Command "Start-Process -FilePath $env:DQM_SELF -Verb RunAs" (xin UAC)') }
        foreach ($u in $uac) {
            if ($u -notmatch '(?i)-FilePath\s+\$env:DQM_SELF(?=[\s"]|$)') { $p.Add('dong UAC phai co -FilePath $env:DQM_SELF: ' + $u) }
        }
        foreach ($c in $psCmd) {
            if ($c.Contains('%')) { $p.Add('dong powershell -Command khong duoc chua ky tu % (duong dan bi noi suy vao ma PowerShell): ' + $c) }
        }
        $setIdx = @(); $uacIdx = @()
        for ($i = 0; $i -lt $eff.Count; $i++) {
            if ($eff[$i] -match '(?i)^@?set\s+"DQM_SELF=%~f0"$') { $setIdx += $i }
            if ($psCmd -contains $cmds[$i]) { $uacIdx += $i }
        }
        if ($setIdx.Count -ne 1) { $p.Add("can dung 1 dong lenh set `"DQM_SELF=%~f0`", dang co $($setIdx.Count)") }
        elseif ($uacIdx.Count -gt 0 -and $setIdx[0] -gt $uacIdx[0]) { $p.Add('dong set "DQM_SELF=%~f0" phai dung truoc dong powershell -Command') }
        if (@($eff | Where-Object { $_ -match '(?i)^if\s+exist\s+"%SystemRoot%\\Sysnative\\WindowsPowerShell\\v1\.0\\powershell\.exe"\s+set\s+"?PS=' }).Count -eq 0) { $p.Add('thieu dong if exist Sysnative set PS=') }
        if (@($eff | Where-Object { $_ -match '(?i)^set\s+"?PS=%SystemRoot%\\System32\\WindowsPowerShell\\v1\.0\\powershell\.exe' }).Count -eq 0) { $p.Add('thieu dong set PS=...System32...') }
        $run = @($cmds | Where-Object { $_ -match '(?i)^"%PS%"' })
        if ($run.Count -ne 1) { $p.Add("can dung 1 dong lenh bat dau bang `"%PS%`", dang co $($run.Count)") }
        else {
            if ($run[0] -notmatch '(?i)\s-NoProfile\b') { $p.Add('dong "%PS%" thieu -NoProfile') }
            if ($run[0] -notmatch '(?i)\s-STA\b') { $p.Add('dong "%PS%" thieu -STA') }
            if ($run[0] -notmatch '(?i)-ExecutionPolicy\s+Bypass\b') { $p.Add('dong "%PS%" thieu -ExecutionPolicy Bypass') }
            if ($run[0] -notmatch '(?i)-File\s+"%~dp0Gui\\OfficeDQM-Gui\.ps1"') { $p.Add('dong "%PS%" thieu -File "%~dp0Gui\OfficeDQM-Gui.ps1"') }
        }
        @($p)
    }
    # Mo phong (khong can cmd.exe): cmd thay %~f0 bang duong dan vao tung dong lenh co hieu luc; lay DQM_SELF tu dong set; tach chuoi sau
    # -Command (cmd/CommandLineToArgv: \" thanh "); chay ma PowerShell do voi Start-Process gia (chi ghi tham so). Tra ve FilePath/Verb/Error.
    # Gioi han: khong chay cmd.exe nen khong mo phong & % ^ ! trong duong dan cua cmd, va viec tien trinh nang quyen nhan bien moi truong.
    function Invoke-LaunchUacSimulation {
        param([string]$Text, [string]$SelfPath)
        $res = [pscustomobject]@{ FilePath = $null; Verb = $null; Calls = 0; Error = $null }
        $exp = @(Get-EffectiveCmdLines -Text $Text | ForEach-Object { $_.Replace('%~f0', $SelfPath) })
        $envBefore = $env:DQM_SELF
        try {
            Remove-Item Env:DQM_SELF -ErrorAction SilentlyContinue
            foreach ($l in $exp) { if ((Get-CmdCommandPart -Line $l) -match '(?i)^set\s+"DQM_SELF=(.*)"\s*$') { $env:DQM_SELF = $Matches[1] } }
            $line = $exp | Where-Object { (Get-CmdCommandPart -Line $_) -match '(?i)^"?(?:powershell|pwsh)(?:\.exe)?"?\s' -and $_ -match '(?i)\s-(?:c|command)\s' -and $_ -match '(?i)\bStart-Process\b' } | Select-Object -First 1
            if (-not $line) { $res.Error = 'khong co dong powershell -Command'; return $res }
            if ((Get-CmdCommandPart -Line $line) -notmatch '(?i)\s-(?:c|command)\s+"(.*)"\s*$') { $res.Error = 'khong tach duoc chuoi sau -Command'; return $res }
            $code = $Matches[1] -replace '\\"', '"'
            $script:uacSim = $res
            function Start-Process {
                param([Parameter(Position = 0)]$FilePath, $Verb, $ArgumentList)
                $script:uacSim.Calls++; $script:uacSim.FilePath = $FilePath; $script:uacSim.Verb = $Verb
            }
            try { & ([scriptblock]::Create($code)) } catch { $res.Error = $_.Exception.Message }
        }
        finally {
            if ($null -eq $envBefore) { Remove-Item Env:DQM_SELF -ErrorAction SilentlyContinue } else { $env:DQM_SELF = $envBefore }
        }
        $res
    }
    $script:oldLaunch = @(
        '@echo off'
        'net session >nul 2>&1'
        'if %errorlevel% neq 0 ('
        '    powershell -NoProfile -Command "Start-Process -FilePath \"%~f0\" -Verb RunAs"'
        '    exit /b'
        ')'
        'set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"'
        'if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"'
        '"%PS%" -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Gui\OfficeDQM-Gui.ps1"')
    # Kiem tra tinh (AST) cach GUI dung job nen: moi lan goi Receive-GuiJobResult phai co Close-GuiJob phia sau, cung khoi lenh
    # (ham/scriptblock). Chu thich, chuoi, goi sai thu tu hay sai khoi lenh khong tinh. Tra ve danh sach loi (rong = dat).
    function Get-GuiJobWiringProblems {
        param([string]$Text)
        $errs = $null; $tok = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseInput($Text, [ref]$tok, [ref]$errs)
        $p = New-Object System.Collections.Generic.List[string]
        if (@($errs).Count -gt 0) { $p.Add('khong parse duoc'); return @($p) }
        $cmds = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true))
        $recv = @($cmds | Where-Object { $_.GetCommandName() -eq 'Receive-GuiJobResult' })
        $close = @($cmds | Where-Object { $_.GetCommandName() -eq 'Close-GuiJob' })
        if ($recv.Count -eq 0) { $p.Add('GUI khong goi Receive-GuiJobResult') }
        if ($close.Count -eq 0) { $p.Add('GUI khong goi Close-GuiJob') }
        $scopeOf = {
            param($n)
            $x = $n.Parent
            while ($null -ne $x -and $x -isnot [System.Management.Automation.Language.ScriptBlockAst]) { $x = $x.Parent }
            $x
        }
        foreach ($r in $recv) {
            $rs = & $scopeOf $r
            $after = @($close | Where-Object { $_.Extent.StartOffset -gt $r.Extent.StartOffset -and [object]::ReferenceEquals((& $scopeOf $_), $rs) })
            if ($after.Count -eq 0) { $p.Add("Receive-GuiJobResult o dong $($r.Extent.StartLineNumber) khong co Close-GuiJob phia sau trong cung khoi lenh") }
        }
        @($p)
    }
    # Da Dispose chua? Sau Dispose, PowerShell nem ObjectDisposedException khi them lenh; truoc do thi khong.
    function Test-PowerShellDisposed {
        param($PowerShell)
        try { $null = $PowerShell.AddScript('0'); $PowerShell.Commands.Clear(); return $false }
        catch {
            for ($e = $_.Exception; $null -ne $e; $e = $e.InnerException) { if ($e -is [System.ObjectDisposedException]) { return $true } }
            throw
        }
    }
    # Tim ten host noi bo (hau to noi bo) va IPv4 trong mot chuoi; tra ve danh sach khop.
    function Find-InternalHostRefs {
        param([string]$Text)
        $found = New-Object System.Collections.Generic.List[string]
        foreach ($m in [regex]::Matches($Text, '\b(?:\d{1,3}\.){3}\d{1,3}\b')) { $found.Add($m.Value) }
        foreach ($m in [regex]::Matches($Text, '(?i)\b[a-z0-9_-]+(?:\.[a-z0-9_-]+)*\.(?:local|lan|corp|internal|intranet|home|private|priv|domain|localdomain)\b')) { $found.Add($m.Value.ToLowerInvariant()) }
        foreach ($m in [regex]::Matches($Text, '(?i)\bkms[-_]?\d+\b')) { $found.Add($m.Value.ToLowerInvariant()) }
        @($found)
    }
    function Wait-Until {
        param([scriptblock]$Condition, [int]$TimeoutSec = 15)
        $sw = [Diagnostics.Stopwatch]::StartNew()
        while ($sw.Elapsed.TotalSeconds -lt $TimeoutSec) {
            if (& $Condition) { return $true }
            Start-Sleep -Milliseconds 50
        }
        return $false
    }
    # Loi gia lap: cung chu ky cac ham ma GUI dung (Invoke-OfficeReset co -LogSink, Request-DqmCancel), kiem tra huy giua cac buoc nhu loi that.
    $script:FakeCore = Join-Path $TestDrive 'FakeCore.psm1'
    Set-Content -LiteralPath $script:FakeCore -Encoding UTF8 -Value @'
$script:Cancel = $false
function Request-DqmCancel { $script:Cancel = $true }
function Invoke-OfficeReset {
    [CmdletBinding()]
    param(
        [string[]]$Steps = @('RemoveKeys', 'Cleanup', 'Install', 'Activate'),
        [string]$KmsHost, [int]$KmsPort = 1688, [string]$Suite = 'M365', [string[]]$AddOn = @(),
        [switch]$DryRun, [int]$StepMs = 0, [switch]$FailPrepare, [scriptblock]$LogSink
    )
    $script:Cancel = $false
    if ($FailPrepare) { throw 'Khong ket noi duoc toi Microsoft (aka.ms:443), kiem tra Internet/proxy/tuong lua truoc khi cai Office.' }
    & $LogSink 'INFO' ("Params: Steps={0} KmsHost={1} KmsPort={2} Suite={3} AddOn={4} DryRun={5}" -f ($Steps -join ','), $KmsHost, $KmsPort, $Suite, ($AddOn -join ','), [bool]$DryRun)
    $results = New-Object System.Collections.Generic.List[object]
    foreach ($s in $Steps) {
        if ($script:Cancel) { $results.Add([pscustomobject]@{ Step = $s; Success = $false; Error = 'Nguoi dung da huy quy trinh.' }); break }
        & $LogSink 'INFO' "=== BUOC $s ==="
        Start-Sleep -Milliseconds $StepMs
        & $LogSink 'OK' "Buoc $s xong."
        $results.Add([pscustomobject]@{ Step = $s; Success = $true; Error = $null })
    }
    $ok = -not ($results | Where-Object { -not $_.Success })
    [pscustomobject]@{ Success = [bool]$ok; Steps = $results.ToArray(); LogFile = 'C:\fake\OfficeDQM_test.log' }
}
Export-ModuleMember -Function Invoke-OfficeReset, Request-DqmCancel
'@
}

Describe 'TC-1 cau hinh luu/doc' {
    It 'duong dan mac dinh la <ProgramData>\OfficeDQM\config.json' {
        $base = Join-Path $TestDrive 'pd'
        Get-GuiConfigPath -BaseFolder $base | Should -Be (Join-Path (Join-Path $base 'OfficeDQM') 'config.json')
    }
    It 'khong truyen -BaseFolder: lay tu bien moi truong ProgramData' {
        $old = $env:ProgramData
        try {
            $env:ProgramData = Join-Path $TestDrive 'pd-env'
            Get-GuiConfigPath | Should -Be (Join-Path (Join-Path (Join-Path $TestDrive 'pd-env') 'OfficeDQM') 'config.json')
        }
        finally { $env:ProgramData = $old }
    }
    It 'chua co file: tra ve mac dinh KmsHost rong, KmsPort 1688' {
        $c = Read-GuiConfig -Path (Join-Path $TestDrive 'khong-co.json')
        $c.KmsHost | Should -Be ''
        $c.KmsPort | Should -Be 1688
    }
    It 'luu roi doc lai dung gia tri, tu tao thu muc cha' {
        $p = Join-Path $TestDrive 'a\b\config.json'
        Save-GuiConfig -Path $p -KmsHost 'kms.congty.local' -KmsPort 1689
        $c = Read-GuiConfig -Path $p
        $c.KmsHost | Should -Be 'kms.congty.local'
        $c.KmsPort | Should -Be 1689
    }
    It 'file chi chua dung hai truong KmsHost va KmsPort' {
        $p = Join-Path $TestDrive 'only.json'
        Save-GuiConfig -Path $p -KmsHost 'kms01' -KmsPort 1688
        $names = (Get-Content -LiteralPath $p -Raw | ConvertFrom-Json).PSObject.Properties.Name | Sort-Object
        ($names -join ',') | Should -Be 'KmsHost,KmsPort'
    }
    It 'file hong / JSON sai: ve mac dinh, khong nem loi' {
        $p = Join-Path $TestDrive 'hong.json'
        Set-Content -LiteralPath $p -Value '{ not json'
        { Read-GuiConfig -Path $p } | Should -Not -Throw
        (Read-GuiConfig -Path $p).KmsPort | Should -Be 1688
        (Read-GuiConfig -Path $p).KmsHost | Should -Be ''
    }
    It 'port ngoai 1-65535 hoac khong phai so: ve 1688, giu KmsHost' -ForEach @('0', '70000', '"abc"', '-5') {
        $p = Join-Path $TestDrive "port-$([guid]::NewGuid().ToString('N')).json"
        Set-Content -LiteralPath $p -Value ('{{"KmsHost":"kms01","KmsPort":{0}}}' -f $_)
        $c = Read-GuiConfig -Path $p
        $c.KmsPort | Should -Be 1688
        $c.KmsHost | Should -Be 'kms01'
    }
}

Describe 'TC-2 kiem tra cau hinh' {
    It 'New-GuiSettings mac dinh: M365, 2021, khong add-on, en-us, tat RemoveWindowsKey, lay KMS tu cau hinh' {
        $s = New-GuiSettings -Config ([pscustomobject]@{ KmsHost = 'kms01'; KmsPort = 1690 })
        $s.Suite | Should -Be 'M365'
        $s.Edition | Should -Be '2021'
        @($s.AddOn).Count | Should -Be 0
        $s.Language | Should -Be 'en-us'
        $s.RemoveWindowsKey | Should -BeFalse
        $s.KmsHost | Should -Be 'kms01'
        $s.KmsPort | Should -Be 1690
    }
    It 'M365 khong Visio/Project: khong can KMS, host trong van hop le' {
        @(Test-GuiSettings -Settings (New-TestSettings)).Count | Should -Be 0
    }
    It 'co Visio/Project hoac LTSC ma host trong: loi tieng Viet nhac KMS' -ForEach @(
        @{ Suite = 'M365'; AddOn = @('Visio') }, @{ Suite = 'M365'; AddOn = @('Project') }, @{ Suite = 'LTSC'; AddOn = @() }) {
        $e = @(Test-GuiSettings -Settings (New-TestSettings -Suite $Suite -AddOn $AddOn -KmsHost ''))
        $e.Count | Should -BeGreaterThan 0
        ($e -join ' ') | Should -Match 'KMS'
    }
    It 'host KMS hop le thi khong loi' {
        @(Test-GuiSettings -Settings (New-TestSettings -AddOn @('Visio') -KmsHost 'kms.congty.local')).Count | Should -Be 0
    }
    It 'host nguy hiem: loi' -ForEach @('a b', 'x;calc', 'host&cmd', 'a"b') {
        @(Test-GuiSettings -Settings (New-TestSettings -AddOn @('Project') -KmsHost $_)).Count | Should -BeGreaterThan 0
    }
    It 'cong ngoai 1-65535: loi' -ForEach @(0, 70000, -1) {
        @(Test-GuiSettings -Settings (New-TestSettings -AddOn @('Visio') -KmsHost 'kms01' -KmsPort $_)).Count | Should -BeGreaterThan 0
    }
    It 'Suite None ma khong tick san pham nao: loi' {
        @(Test-GuiSettings -Settings (New-TestSettings -Suite None -AddOn @())).Count | Should -BeGreaterThan 0
        @(Test-GuiSettings -Settings (New-TestSettings -Suite None -AddOn @('Visio') -KmsHost 'kms01')).Count | Should -Be 0
    }
    It 'ngon ngu trong: loi' {
        @(Test-GuiSettings -Settings (New-TestSettings -Language '')).Count | Should -BeGreaterThan 0
    }
}

Describe 'TC-3 dung tham so goi loi' {
    It 'M365 + Visio + KMS: du tham so, dung gia tri' {
        $p = ConvertTo-GuiResetParameters -Settings (New-TestSettings -AddOn @('Visio') -KmsHost '  kms.congty.local ' -KmsPort 1689 -Edition 2024 -Language 'vi-vn')
        $p.Suite | Should -Be 'M365'
        $p.Edition | Should -Be '2024'
        @($p.AddOn) | Should -Be @('Visio')
        @($p.Language) | Should -Be @('vi-vn')
        $p.Architecture | Should -Be '64'
        $p.KmsHost | Should -Be 'kms.congty.local'
        $p.KmsPort | Should -Be 1689
        @($p.Steps) | Should -Be @('RemoveKeys', 'Cleanup', 'Install', 'Activate')
    }
    It 'chi M365: khong dua KmsHost/KmsPort, khong RemoveWindowsKey/DryRun' {
        $p = ConvertTo-GuiResetParameters -Settings (New-TestSettings -KmsHost 'kms01')
        $p.ContainsKey('KmsHost') | Should -BeFalse
        $p.ContainsKey('KmsPort') | Should -BeFalse
        $p.ContainsKey('RemoveWindowsKey') | Should -BeFalse
        $p.ContainsKey('DryRun') | Should -BeFalse
    }
    It 'RemoveWindowsKey va DryRun chi khi bat' {
        $p = ConvertTo-GuiResetParameters -Settings (New-TestSettings -RemoveWindowsKey $true) -DryRun
        $p.RemoveWindowsKey | Should -BeTrue
        $p.DryRun | Should -BeTrue
    }
    It 'Steps chi dinh duoc dung nguyen' {
        $p = ConvertTo-GuiResetParameters -Settings (New-TestSettings -AddOn @('Visio') -KmsHost 'kms01') -Steps @('Install', 'Activate')
        @($p.Steps) | Should -Be @('Install', 'Activate')
    }
    It 'khong bao gio dua SetupExe/SaraPath/Channel/Version' {
        $p = ConvertTo-GuiResetParameters -Settings (New-TestSettings -Suite LTSC -AddOn @('Visio', 'Project') -KmsHost 'kms01') -DryRun
        foreach ($k in 'SetupExe', 'SaraPath', 'Channel', 'Version') { $p.ContainsKey($k) | Should -BeFalse }
    }
    It 'moi khoa tra ve deu la tham so that cua Invoke-OfficeReset' {
        $p = ConvertTo-GuiResetParameters -Settings (New-TestSettings -Suite LTSC -AddOn @('Visio', 'Project') -KmsHost 'kms01' -RemoveWindowsKey $true) -DryRun
        $real = (Get-Command Invoke-OfficeReset).Parameters.Keys
        foreach ($k in $p.Keys) { $real | Should -Contain $k }
    }
}

Describe 'TC-4 ke hoach 4 buoc' {
    It 'luon 4 buoc dung thu tu, ten tieng Viet' {
        $plan = @(Get-GuiStepPlan -Settings (New-TestSettings -AddOn @('Visio') -KmsHost 'kms01'))
        ($plan.Id -join ',') | Should -Be 'RemoveKeys,Cleanup,Install,Activate'
        ($plan.Index -join ',') | Should -Be '1,2,3,4'
        $plan[0].Title | Should -Be 'Xóa key cũ'
        $plan[1].Title | Should -Be 'Dọn sạch bằng SaRA'
        $plan[2].Title | Should -Be 'Cài lại bằng ODT'
        $plan[3].Title | Should -Be 'Kích hoạt KMS'
        ($plan | Where-Object { -not $_.Enabled }).Count | Should -Be 0
    }
    It 'chi cai M365: Activate tat, co ly do nhac M365 khong dung KMS' {
        $plan = @(Get-GuiStepPlan -Settings (New-TestSettings))
        $act = $plan | Where-Object Id -eq 'Activate'
        $act.Enabled | Should -BeFalse
        $act.SkipReason | Should -Match 'KMS'
        ($plan | Where-Object { $_.Id -ne 'Activate' } | Where-Object { -not $_.Enabled }).Count | Should -Be 0
    }
    It 'LTSC hoac Visio/Project: Activate bat' -ForEach @(@{ Suite = 'LTSC'; AddOn = @() }, @{ Suite = 'None'; AddOn = @('Project') }) {
        $plan = @(Get-GuiStepPlan -Settings (New-TestSettings -Suite $Suite -AddOn $AddOn -KmsHost 'kms01'))
        ($plan | Where-Object Id -eq 'Activate').Enabled | Should -BeTrue
    }
    It '-FromStep Install: cac buoc truoc Install tat' {
        $plan = @(Get-GuiStepPlan -Settings (New-TestSettings -AddOn @('Visio') -KmsHost 'kms01') -FromStep Install)
        (($plan | Where-Object { $_.Enabled }).Id -join ',') | Should -Be 'Install,Activate'
    }
}

Describe 'TC-5 man hinh xac nhan' {
    BeforeAll { $script:vio = New-TestSettings -AddOn @('Visio') -KmsHost 'kms.congty.local' -KmsPort 1689 }
    It 'nhac dong ung dung Office va khoi dong lai sau buoc 2' {
        $t = (Get-GuiSummary -Settings $script:vio) -join "`n"
        $t | Should -Match 'Lưu và đóng Word/Excel/Outlook/Teams'
        $t | Should -Match 'khởi động lại máy'
    }
    It 'ghi KMS host:cong khi co kich hoat' {
        ((Get-GuiSummary -Settings $script:vio) -join "`n") | Should -Match 'kms\.congty\.local:1689'
    }
    It 'canh bao mat kich hoat Windows khi va chi khi bat RemoveWindowsKey' {
        ((Get-GuiSummary -Settings (New-TestSettings -RemoveWindowsKey $true)) -join "`n") | Should -Match 'Windows'
        ((Get-GuiSummary -Settings (New-TestSettings -RemoveWindowsKey $true)) -join "`n") | Should -Match 'mất kích hoạt'
        ((Get-GuiSummary -Settings (New-TestSettings -RemoveWindowsKey $false)) -join "`n") | Should -Not -Match 'mất kích hoạt'
    }
    It 'ghi chu KMS chi kich hoat ban Volume' {
        ((Get-GuiSummary -Settings $script:vio) -join "`n") | Should -Match 'KMS chỉ kích hoạt bản Volume'
        ((Get-GuiSummary -Settings (New-TestSettings)) -join "`n") | Should -Match 'Microsoft 365'
    }
    It 'khong ghi KMS host khi buoc 4 bi bo qua' {
        ((Get-GuiSummary -Settings (New-TestSettings -KmsHost 'kms.congty.local')) -join "`n") | Should -Not -Match 'kms\.congty\.local'
    }
}

Describe 'TC-6 trang thai tien trinh tu log cua loi' {
    BeforeEach {
        $script:plan = @(Get-GuiStepPlan -Settings (New-TestSettings -AddOn @('Visio') -KmsHost 'kms01'))
        $script:st = New-GuiProgressState -Plan $script:plan
        function Get-St($s) { ($s.Steps | ForEach-Object { $_.Status }) -join ',' }
    }
    It 'luc dau: dang chuan bi, 4 buoc cho' {
        $script:st.Preparing | Should -BeTrue
        (Get-St $script:st) | Should -Be 'Pending,Pending,Pending,Pending'
    }
    It 'dong log chuan bi khong doi trang thai buoc' {
        $null = Update-GuiProgressState -State $script:st -Level INFO -Message 'Kiem tra ket noi HTTPS toi aka.ms:443 ...'
        $script:st.Preparing | Should -BeTrue
        (Get-St $script:st) | Should -Be 'Pending,Pending,Pending,Pending'
    }
    It '=== BUOC n: buoc n chay, buoc truoc xong' {
        $null = Update-GuiProgressState -State $script:st -Level INFO -Message '=== BUOC 1: XOA KEY / KMS HOST CU ==='
        $script:st.Preparing | Should -BeFalse
        (Get-St $script:st) | Should -Be 'Running,Pending,Pending,Pending'
        $null = Update-GuiProgressState -State $script:st -Level INFO -Message '=== BUOC 2: DON SACH OFFICE BANG SaRA (Microsoft) ==='
        (Get-St $script:st) | Should -Be 'Done,Running,Pending,Pending'
    }
    It 'Buoc <Id> THAT BAI: buoc do loi' {
        foreach ($m in '=== BUOC 1: A ===', '=== BUOC 2: B ===', '=== BUOC 3: C ===') { $null = Update-GuiProgressState -State $script:st -Level INFO -Message $m }
        $null = Update-GuiProgressState -State $script:st -Level ERROR -Message 'Buoc Install THAT BAI: ODT setup.exe that bai (exit 17002).'
        (Get-St $script:st) | Should -Be 'Done,Done,Failed,Pending'
    }
    It 'HOAN TAT: buoc cuoi xong' {
        foreach ($m in '=== BUOC 1: A ===', '=== BUOC 2: B ===', '=== BUOC 3: C ===', '=== BUOC 4: D ===') { $null = Update-GuiProgressState -State $script:st -Level INFO -Message $m }
        $null = Update-GuiProgressState -State $script:st -Level OK -Message 'HOAN TAT.'
        (Get-St $script:st) | Should -Be 'Done,Done,Done,Done'
    }
    It 'buoc bi bo qua (M365, khong KMS) giu Skipped suot quy trinh' {
        $st = New-GuiProgressState -Plan @(Get-GuiStepPlan -Settings (New-TestSettings))
        (Get-St $st) | Should -Be 'Pending,Pending,Pending,Skipped'
        foreach ($m in '=== BUOC 1: A ===', '=== BUOC 2: B ===', '=== BUOC 3: C ===') { $null = Update-GuiProgressState -State $st -Level INFO -Message $m }
        $null = Update-GuiProgressState -State $st -Level OK -Message 'HOAN TAT.'
        (Get-St $st) | Should -Be 'Done,Done,Done,Skipped'
    }
    It 'chay lai tu Install: buoc 1-2 Skipped, 3 chay, 4 cho' {
        $st = New-GuiProgressState -Plan @(Get-GuiStepPlan -Settings (New-TestSettings -AddOn @('Visio') -KmsHost 'kms01') -FromStep Install)
        $null = Update-GuiProgressState -State $st -Level INFO -Message '=== BUOC 3: C ==='
        (Get-St $st) | Should -Be 'Skipped,Skipped,Running,Pending'
    }
    It 'thu tu 4 buoc khong doi' {
        (($script:st.Steps | ForEach-Object { $_.Id }) -join ',') | Should -Be 'RemoveKeys,Cleanup,Install,Activate'
    }
}

Describe 'TC-7 thanh tien trinh' {
    BeforeEach {
        $script:st = New-GuiProgressState -Plan @(Get-GuiStepPlan -Settings (New-TestSettings -AddOn @('Visio') -KmsHost 'kms01'))
    }
    It 'dang chuan bi: Marquee' {
        (Get-GuiProgressMode -State $script:st).Mode | Should -Be 'Marquee'
    }
    It 'buoc 2 (SaRA) va 3 (ODT) chay dai: Marquee' -ForEach @(2, 3) {
        for ($i = 1; $i -le $_; $i++) { $null = Update-GuiProgressState -State $script:st -Level INFO -Message "=== BUOC ${i}: X ===" }
        (Get-GuiProgressMode -State $script:st).Mode | Should -Be 'Marquee'
    }
    It 'buoc 1 va 4 chay ngan: Steps, Value = so buoc xong, Max = so buoc bat' {
        $null = Update-GuiProgressState -State $script:st -Level INFO -Message '=== BUOC 1: X ==='
        $m = Get-GuiProgressMode -State $script:st
        $m.Mode | Should -Be 'Steps'; $m.Value | Should -Be 0; $m.Max | Should -Be 4
        foreach ($i in 2, 3, 4) { $null = Update-GuiProgressState -State $script:st -Level INFO -Message "=== BUOC ${i}: X ===" }
        $m = Get-GuiProgressMode -State $script:st
        $m.Mode | Should -Be 'Steps'; $m.Value | Should -Be 3; $m.Max | Should -Be 4
    }
    It 'Max khong dem buoc bi bo qua' {
        $st = New-GuiProgressState -Plan @(Get-GuiStepPlan -Settings (New-TestSettings))
        $null = Update-GuiProgressState -State $st -Level INFO -Message '=== BUOC 1: X ==='
        (Get-GuiProgressMode -State $st).Max | Should -Be 3
    }
}

Describe 'TC-8 mau log' {
    It 'bon muc bon mau khac nhau' {
        $c = 'INFO', 'OK', 'WARN', 'ERROR' | ForEach-Object { Get-GuiLogColor -Level $_ }
        @($c | Select-Object -Unique).Count | Should -Be 4
    }
    It 'muc la nhu INFO' {
        Get-GuiLogColor -Level 'WHATEVER' | Should -Be (Get-GuiLogColor -Level 'INFO')
    }
}

Describe 'TC-9 chay nen khong treo UI' {
    It 'Start tra ve ngay khi loi chay lau, chua hoan thanh' {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $job = Start-GuiResetJob -CoreModulePath $script:FakeCore -Parameters @{ Steps = @('RemoveKeys'); StepMs = 3000 }
        $sw.Stop()
        $sw.ElapsedMilliseconds | Should -BeLessThan 1500
        (Test-GuiJobCompleted -Job $job) | Should -BeFalse
        (Wait-Until { Test-GuiJobCompleted -Job $job } -TimeoutSec 20) | Should -BeTrue
        $null = Receive-GuiJobResult -Job $job
    }
    It 'log qua LogSink vao hang doi, lay ra dung thu tu va dung Level/Message' {
        $job = Start-GuiResetJob -CoreModulePath $script:FakeCore -Parameters @{ Steps = @('RemoveKeys', 'Cleanup') }
        (Wait-Until { Test-GuiJobCompleted -Job $job }) | Should -BeTrue
        $msgs = @(Get-GuiJobMessages -Job $job)
        $null = Receive-GuiJobResult -Job $job
        ($msgs | ForEach-Object { $_.Message }) | Should -Be @(
            ($msgs[0].Message), '=== BUOC RemoveKeys ===', 'Buoc RemoveKeys xong.', '=== BUOC Cleanup ===', 'Buoc Cleanup xong.')
        ($msgs | ForEach-Object { $_.Level }) | Should -Be @('INFO', 'INFO', 'OK', 'INFO', 'OK')
        @(Get-GuiJobMessages -Job $job).Count | Should -Be 0
    }
    It 'tham so truyen dung nguyen van va tra ve ket qua cua loi' {
        $job = Start-GuiResetJob -CoreModulePath $script:FakeCore -Parameters @{ Steps = @('Install'); KmsHost = 'kms.congty.local'; KmsPort = 1689; Suite = 'LTSC'; AddOn = @('Visio', 'Project'); DryRun = $true }
        (Wait-Until { Test-GuiJobCompleted -Job $job }) | Should -BeTrue
        $msgs = @(Get-GuiJobMessages -Job $job)
        $r = Receive-GuiJobResult -Job $job
        $msgs[0].Message | Should -Be 'Params: Steps=Install KmsHost=kms.congty.local KmsPort=1689 Suite=LTSC AddOn=Visio,Project DryRun=True'
        $r.Result.Success | Should -BeTrue
        $r.Result.LogFile | Should -Be 'C:\fake\OfficeDQM_test.log'
        $r.ErrorMessage | Should -BeNullOrEmpty
    }
    It 'bo do Dispose PowerShell phan biet duoc truoc/sau Dispose, va Close chi dong runspace thi van bi bat (fixture)' {
        $rs = [runspacefactory]::CreateRunspace(); $rs.Open()
        $ps = [powershell]::Create(); $ps.Runspace = $rs
        $null = $ps.AddScript('1').Invoke()
        Test-PowerShellDisposed -PowerShell $ps | Should -BeFalse
        $rs.Close()   # kieu Close-GuiJob loi: chi dong runspace
        Test-PowerShellDisposed -PowerShell $ps | Should -BeFalse
        $ps.Dispose()
        Test-PowerShellDisposed -PowerShell $ps | Should -BeTrue
    }
    It 'Receive-GuiJobResult khong tu dong: runspace chua Closed va PowerShell chua Dispose sau Receive' {
        $job = Start-GuiResetJob -CoreModulePath $script:FakeCore -Parameters @{ Steps = @('RemoveKeys') }
        (Wait-Until { Test-GuiJobCompleted -Job $job }) | Should -BeTrue
        $null = Receive-GuiJobResult -Job $job
        $job.Runspace.RunspaceStateInfo.State | Should -Not -Be 'Closed'
        Test-PowerShellDisposed -PowerShell $job.PowerShell | Should -BeFalse
        Close-GuiJob -Job $job
    }
    It 'Close-GuiJob (<Name>): dong runspace VA Dispose PowerShell; goi lan hai khong loi' -ForEach @(
        @{ Name = 'thanh cong'; Params = @{ Steps = @('RemoveKeys') }; Cancel = $false }
        @{ Name = 'loi chuan bi'; Params = @{ FailPrepare = $true }; Cancel = $false }
        @{ Name = 'huy'; Params = @{ Steps = @('RemoveKeys', 'Cleanup'); StepMs = 500 }; Cancel = $true }) {
        $job = Start-GuiResetJob -CoreModulePath $script:FakeCore -Parameters $Params
        if ($Cancel) { Request-GuiJobCancel -Job $job }
        (Wait-Until { Test-GuiJobCompleted -Job $job }) | Should -BeTrue
        $null = Receive-GuiJobResult -Job $job
        $job.Runspace.RunspaceStateInfo.State | Should -Not -Be 'Closed'
        Test-PowerShellDisposed -PowerShell $job.PowerShell | Should -BeFalse
        Close-GuiJob -Job $job
        $job.Runspace.RunspaceStateInfo.State | Should -Be 'Closed'
        Test-PowerShellDisposed -PowerShell $job.PowerShell | Should -BeTrue
        { Close-GuiJob -Job $job } | Should -Not -Throw
    }
    It 'Close-GuiJob khi job con chay: nem loi "chua xong", khong dong runspace' {
        $job = Start-GuiResetJob -CoreModulePath $script:FakeCore -Parameters @{ Steps = @('RemoveKeys', 'Cleanup'); StepMs = 500 }
        { Close-GuiJob -Job $job } | Should -Throw -ExpectedMessage '*chưa xong*'
        $job.Runspace.RunspaceStateInfo.State | Should -Not -Be 'Closed'
        $job.PowerShell.InvocationStateInfo.State | Should -Be 'Running'   # Dispose se dung job dang chay
        Request-GuiJobCancel -Job $job
        (Wait-Until { Test-GuiJobCompleted -Job $job }) | Should -BeTrue
        $null = Receive-GuiJobResult -Job $job
        Close-GuiJob -Job $job
    }
    It 'loi nem ra (loi chuan bi): Receive tra ErrorMessage, khong treo' {
        $job = Start-GuiResetJob -CoreModulePath $script:FakeCore -Parameters @{ FailPrepare = $true }
        (Wait-Until { Test-GuiJobCompleted -Job $job }) | Should -BeTrue
        $r = Receive-GuiJobResult -Job $job
        $r.Result | Should -BeNullOrEmpty
        $r.ErrorMessage | Should -Match 'aka\.ms'
    }
    Context 'GUI goi Receive-GuiJobResult roi Close-GuiJob (kiem tinh bang AST)' {
        BeforeAll {
            $script:wireGood = @'
function Complete-Job { param($Job)
    $r = Receive-GuiJobResult -Job $Job
    Close-GuiJob -Job $Job
    $r
}
$timer.Add_Tick({
    if (Test-GuiJobCompleted -Job $script:job) {
        $res = Receive-GuiJobResult -Job $script:job
        try { Show-Result $res } finally { Close-GuiJob -Job $script:job }
    }
})
'@
        }
        It 'GUI that (Gui/OfficeDQM-Gui.ps1): moi Receive co Close phia sau trong cung khoi lenh' {
            $f = Join-Path $script:GuiDir 'OfficeDQM-Gui.ps1'
            Test-Path -LiteralPath $f | Should -BeTrue
            @(Get-GuiJobWiringProblems -Text (Get-Content -LiteralPath $f -Raw)) | Should -BeNullOrEmpty
        }
        It 'bo kiem nhan mau dung (fixture)' {
            @(Get-GuiJobWiringProblems -Text $script:wireGood) | Should -BeNullOrEmpty
        }
        It 'bo kiem bat cac cach noi sai (fixture): <Name>' -ForEach @(
            @{ Name = 'thieu Close'; Text = "`$r = Receive-GuiJobResult -Job `$j`nShow `$r" }
            @{ Name = 'Close truoc Receive'; Text = "Close-GuiJob -Job `$j`n`$r = Receive-GuiJobResult -Job `$j" }
            @{ Name = 'Close nam trong chu thich'; Text = "`$r = Receive-GuiJobResult -Job `$j`n# Close-GuiJob -Job `$j" }
            @{ Name = 'Close chi la chuoi'; Text = "`$r = Receive-GuiJobResult -Job `$j`nWrite-Host 'Close-GuiJob -Job `$j'" }
            @{ Name = 'Close o ham khac'; Text = "function A { `$r = Receive-GuiJobResult -Job `$j }`nfunction B { Close-GuiJob -Job `$j }" }
            @{ Name = 'Close trong scriptblock con'; Text = "`$r = Receive-GuiJobResult -Job `$j`n& { Close-GuiJob -Job `$j }" }
            @{ Name = 'hai lan Receive, chi co Close cho lan dau'; Text = "function A { Receive-GuiJobResult -Job `$j; Close-GuiJob -Job `$j }`nfunction B { Receive-GuiJobResult -Job `$j }" }
            @{ Name = 'khong co Receive'; Text = "Close-GuiJob -Job `$j" }) {
            @(Get-GuiJobWiringProblems -Text $Text).Count | Should -BeGreaterThan 0
        }
    }
}

Describe 'TC-10 huy o cuoi buoc' {
    It 'Huy giua buoc 1: buoc 1 xong, buoc 2-3 khong chay' {
        $job = Start-GuiResetJob -CoreModulePath $script:FakeCore -Parameters @{ Steps = @('RemoveKeys', 'Cleanup', 'Install'); StepMs = 700 }
        $seen = New-Object System.Collections.Generic.List[string]
        $ok = Wait-Until { foreach ($m in @(Get-GuiJobMessages -Job $job)) { $seen.Add($m.Message) }; $seen -contains '=== BUOC RemoveKeys ===' }
        $ok | Should -BeTrue
        Request-GuiJobCancel -Job $job
        (Wait-Until { Test-GuiJobCompleted -Job $job }) | Should -BeTrue
        foreach ($m in @(Get-GuiJobMessages -Job $job)) { $seen.Add($m.Message) }
        $r = Receive-GuiJobResult -Job $job
        $seen | Should -Contain 'Buoc RemoveKeys xong.'
        $seen | Should -Not -Contain '=== BUOC Cleanup ==='
        $seen | Should -Not -Contain '=== BUOC Install ==='
        $r.Result.Success | Should -BeFalse
        $r.Result.Steps[0].Success | Should -BeTrue
        $r.Result.Steps[1].Error | Should -Match 'huy'
    }
}

Describe 'TC-11 mo hinh ket qua' {
    BeforeAll {
        $script:s = New-TestSettings -AddOn @('Visio', 'Project') -KmsHost 'kms.congty.local' -KmsPort 1689
        $script:allSteps = @('RemoveKeys', 'Cleanup', 'Install', 'Activate')
        function New-Res($ok, $steps, $log = 'C:\Logs\OfficeDQM_1.log') { [pscustomobject]@{ Success = $ok; Steps = @($steps); LogFile = $log } }
        function New-StepRes($id, $ok, $err = $null) { [pscustomobject]@{ Step = $id; Success = $ok; Error = $err } }
    }
    It 'thanh cong: Licenses doc tu log, KmsHost, LogFile; bo qua dong "bo qua"' {
        $res = New-Res $true @($script:allSteps | ForEach-Object { New-StepRes $_ $true })
        $log = @('=== BUOC 4: KICH HOAT QUA KMS NOI BO ===', '  Microsoft Visio Professional 2021: LICENSED', '  Microsoft Project Professional 2021: LICENSED',
            '  Microsoft 365 Apps for enterprise: bo qua (khong phai ban Volume/KMS - Microsoft 365 kich hoat bang dang nhap)', 'HOAN TAT.')
        $m = Get-GuiResultModel -Settings $script:s -Result $res -LogLines $log
        $m.Success | Should -BeTrue
        $m.Cancelled | Should -BeFalse
        @($m.Licenses).Count | Should -Be 2
        $m.Licenses[0].Name | Should -Be 'Microsoft Visio Professional 2021'
        $m.Licenses[0].Status | Should -Be 'LICENSED'
        $m.KmsHost | Should -Be 'kms.congty.local'
        $m.LogFile | Should -Be 'C:\Logs\OfficeDQM_1.log'
    }
    It 'that bai o Install: FailedStep, Error, Hint tieng Viet, ResumeSteps tu buoc loi' {
        $res = New-Res $false @((New-StepRes 'RemoveKeys' $true), (New-StepRes 'Cleanup' $true), (New-StepRes 'Install' $false 'ODT setup.exe that bai (exit 17002).'))
        $m = Get-GuiResultModel -Settings $script:s -Result $res -LogLines @()
        $m.Success | Should -BeFalse
        $m.FailedStep | Should -Be 'Install'
        $m.FailedStepTitle | Should -Be 'Cài lại bằng ODT'
        $m.Error | Should -Be 'ODT setup.exe that bai (exit 17002).'
        $m.Hint | Should -Match '17002'
        ($m.ResumeSteps -join ',') | Should -Be 'Install,Activate'
        $m.Cancelled | Should -BeFalse
    }
    It 'ngoai le truoc khi co ket qua (loi chuan bi): FailedStep=Prepare, ResumeSteps = toan bo buoc ban dau' {
        $m = Get-GuiResultModel -Settings $script:s -Result $null -ErrorMessage 'Khong ket noi duoc toi Microsoft (aka.ms:443), kiem tra Internet.' -LogLines @() -Steps @('Cleanup', 'Install')
        $m.Success | Should -BeFalse
        $m.FailedStep | Should -Be 'Prepare'
        $m.Hint | Should -Match 'Internet'
        ($m.ResumeSteps -join ',') | Should -Be 'Cleanup,Install'
    }
    It 'huy: Cancelled, ResumeSteps tu buoc chua chay' {
        $res = New-Res $false @((New-StepRes 'RemoveKeys' $true), (New-StepRes 'Cleanup' $false 'Nguoi dung da huy quy trinh.'))
        $m = Get-GuiResultModel -Settings $script:s -Result $res -LogLines @()
        $m.Cancelled | Should -BeTrue
        $m.Success | Should -BeFalse
        ($m.ResumeSteps -join ',') | Should -Be 'Cleanup,Install,Activate'
    }
    It 'RestartRecommended khi Cleanup da xong that, khong khi DryRun hoac Cleanup chua chay' {
        $ok = New-Res $true @($script:allSteps | ForEach-Object { New-StepRes $_ $true })
        (Get-GuiResultModel -Settings $script:s -Result $ok -LogLines @()).RestartRecommended | Should -BeTrue
        (Get-GuiResultModel -Settings $script:s -Result $ok -LogLines @() -DryRun).RestartRecommended | Should -BeFalse
        $only = New-Res $true @((New-StepRes 'Activate' $true))
        (Get-GuiResultModel -Settings $script:s -Result $only -LogLines @() -Steps @('Activate')).RestartRecommended | Should -BeFalse
    }
}

Describe 'TC-12 goi y loi tieng Viet' {
    It 'cau loi cua loi -> goi y co dau chua noi dung dang ke' -ForEach @(
        @{ Msg = 'Con ung dung Office dang mo. Dong het Word/Excel/Outlook/Teams... roi chay lai.'; Expect = 'đang mở' }
        @{ Msg = 'Khong ket noi duoc toi KMS noi bo kms01:1688, kiem tra mang/tuong lua truoc khi kich hoat.'; Expect = 'tường lửa' }
        @{ Msg = 'Khong ket noi duoc toi Microsoft (aka.ms:443), kiem tra Internet/proxy/tuong lua truoc khi cai Office.'; Expect = 'Internet' }
        @{ Msg = 'Can chay PowerShell bang quyen Administrator.'; Expect = 'Launch\.cmd' }
        @{ Msg = 'Can chay bang quyen Administrator.'; Expect = 'Launch\.cmd' }
        @{ Msg = 'Hay chay bang PowerShell 64-bit.'; Expect = '64-bit' }
        @{ Msg = 'SaRA bao loi (ma 99, exit 1): x'; Expect = '90 ngày' }
        @{ Msg = 'ODT setup.exe that bai (exit 17002). Xem log ODT trong C:\x'; Expect = '17002' }
        @{ Msg = "File 'C:\x\setup.exe' khong co chu ky so hop le (trang thai: NotSigned). Tu choi chay."; Expect = 'chữ ký' }
        @{ Msg = "Ten/IP KMS khong hop le: 'a b'."; Expect = 'host' }
        @{ Msg = 'Cong KMS khong hop le: 0.'; Expect = 'cổng' }
        @{ Msg = 'ospp /act khong kich hoat thanh cong het san pham Volume (khong thanh cong: 1/2, exit 0). Xem log o tren.'; Expect = 'ospp' }
    ) {
        Get-GuiErrorHint -Message $Msg | Should -Match $Expect
    }
    It 'cau la: goi y chung nhac xem log' {
        Get-GuiErrorHint -Message 'xyz khong biet' | Should -Match 'log'
    }
}

Describe 'TC-13 moi truong' {
    BeforeAll { $script:good = @{ IsWindows = $true; IsAdministrator = $true; Is64BitOs = $true; Is64BitProcess = $true } }
    It 'dung het: khong co van de' {
        @(Get-GuiEnvironmentProblems @script:good).Count | Should -Be 0
    }
    It 'khong phai Windows: loi' {
        $a = $script:good.Clone(); $a.IsWindows = $false
        @(Get-GuiEnvironmentProblems @a).Count | Should -BeGreaterThan 0
    }
    It 'khong quan tri va khong DryRun: loi; DryRun thi khong can quan tri' {
        $a = $script:good.Clone(); $a.IsAdministrator = $false
        (@(Get-GuiEnvironmentProblems @a) -join ' ') | Should -Match 'Administrator'
        @(Get-GuiEnvironmentProblems @a -DryRun).Count | Should -Be 0
    }
    It 'HDH 64-bit ma tien trinh 32-bit: loi 64-bit; HDH 32-bit thi khong' {
        $a = $script:good.Clone(); $a.Is64BitProcess = $false
        (@(Get-GuiEnvironmentProblems @a) -join ' ') | Should -Match '64-bit'
        $b = $a.Clone(); $b.Is64BitOs = $false
        @(Get-GuiEnvironmentProblems @b).Count | Should -Be 0
    }
}

Describe 'TC-14 tep GUI hop le, khong ne AV' {
    BeforeAll {
        $script:guiFiles = @((Join-Path $script:GuiDir 'OfficeDQM-Gui.ps1'), $script:LogicPath)
        $script:launch = Join-Path $script:Root 'Launch.cmd'
        $script:goodLaunch = @(
            '@echo off'
            'set "DQM_SELF=%~f0"'
            'net session >nul 2>&1'
            'if %errorlevel% neq 0 ('
            '    powershell -NoProfile -Command "Start-Process -FilePath $env:DQM_SELF -Verb RunAs"'
            '    exit /b'
            ')'
            'set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"'
            'if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"'
            '"%PS%" -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Gui\OfficeDQM-Gui.ps1"')
    
    }
    It 'parse khong loi: <_>' -ForEach @('OfficeDQM-Gui.ps1', 'OfficeDQM.GuiLogic.psm1') {
        $f = Join-Path $script:GuiDir $_
        Test-Path -LiteralPath $f | Should -BeTrue
        $errs = $null; $tok = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($f, [ref]$tok, [ref]$errs)
        @($errs).Count | Should -Be 0
    }
    It 'khong chua ky thuat ne AV/tai ma: <_>' -ForEach @('OfficeDQM-Gui.ps1', 'OfficeDQM.GuiLogic.psm1') {
        Test-Path -LiteralPath (Join-Path $script:GuiDir $_) | Should -BeTrue
        $t = Get-Content -LiteralPath (Join-Path $script:GuiDir $_) -Raw
        $t.Length | Should -BeGreaterThan 100
        foreach ($bad in 'EncodedCommand', 'FromBase64String', 'Invoke-Expression', '\biex\b', 'Add-Type\s+(-TypeDefinition|-MemberDefinition)', 'WindowStyle\s+Hidden', 'DownloadString', 'DownloadFile') {
            $t | Should -Not -Match $bad
        }
    }
    It 'tep co ky tu ngoai ASCII phai co BOM UTF-8 (Windows PowerShell 5.1): <_>' -ForEach @('OfficeDQM-Gui.ps1', 'OfficeDQM.GuiLogic.psm1') {
        $bytes = [IO.File]::ReadAllBytes((Join-Path $script:GuiDir $_))
        $nonAscii = @($bytes | Where-Object { $_ -gt 127 }).Count
        $nonAscii | Should -BeGreaterThan 0
        ($bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) | Should -BeTrue
    }
    It 'Launch.cmd: chi ASCII' {
        $bytes = [IO.File]::ReadAllBytes($script:launch)
        @($bytes | Where-Object { $_ -gt 127 }).Count | Should -Be 0
    }
    It 'bo loc dong co hieu luc bo rem, ::, echo, call (ke ca @echo, (echo, if ... echo, call echo) va giu lenh that (fixture)' {
        $fx = @(
            '@echo off', 'rem Start-Process -Verb RunAs', ':: Sysnative -STA', '  REM -ExecutionPolicy Bypass', 'echo net session',
            '@echo net session', 'ECHO. Start-Process -Verb RunAs %~f0', '(echo net session)', 'if errorlevel 1 echo Start-Process -Verb RunAs %~f0',
            'call echo "%PS%" -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Gui\OfficeDQM-Gui.ps1"', '@call "%~dp0x.cmd" -Verb RunAs', 'if not exist "%TEMP%\x" echo no',
            'net session >nul 2>&1', 'if exist "C:\a" set "A=1"', '"%PS%" -STA') -join "`r`n"
        $eff = @(Get-EffectiveCmdLines -Text $fx)
        ($eff -join '|') | Should -Be 'net session >nul 2>&1|if exist "C:\a" set "A=1"|"%PS%" -STA'
    }
    It 'fixture: launcher dung chuan khong co loi (de bo kiem khong luon do)' {
        @(Get-LaunchCmdProblems -Text ($script:goodLaunch -join "`r`n")) | Should -BeNullOrEmpty
    }
    It 'fixture: launcher chi in chuoi bang echo (khong thuc su xin UAC/chon Sysnative/chay GUI) bi bat do' {
        $fx = @(
            '@echo off'
            'echo net session'
            'echo powershell Start-Process "%~f0" -Verb RunAs'
            'echo set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"'
            'echo if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=x"'
            'echo "%PS%" -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Gui\OfficeDQM-Gui.ps1"') -join "`r`n"
        $problems = @(Get-LaunchCmdProblems -Text $fx)
        $problems.Count | Should -BeGreaterOrEqual 5
        ($problems -join '|') | Should -Match 'net session'
        ($problems -join '|') | Should -Match 'RunAs'
        ($problems -join '|') | Should -Match 'Sysnative'
        ($problems -join '|') | Should -Match '"%PS%"'
    }
    It 'fixture: bien dong lenh that quan trong thanh echo/call/rem/:: thi bi bat do (dong <Index>, tien to <Prefix>)' -ForEach @(
        foreach ($idx in 1, 2, 4, 7, 8, 9) { foreach ($pre in 'echo ', '@echo ', 'call echo ', 'rem ', ':: ', 'if 1==1 echo ') { @{ Index = $idx; Prefix = $pre } } }) {
        $lines = @($script:goodLaunch)
        $lines[$Index] = "$Prefix$($lines[$Index].Trim())"
        @(Get-LaunchCmdProblems -Text ($lines -join "`r`n")).Count | Should -BeGreaterThan 0
    }
    It 'fixture: UAC chi dung lenh ngoai powershell, thieu -Verb RunAs, -FilePath khong phai $env:DQM_SELF, hoac con noi suy % thi bi bat do' {
        $bad = @(
            '    cmd /c Start-Process -FilePath $env:DQM_SELF -Verb RunAs'
            '    powershell -NoProfile -Command "Start-Process -FilePath $env:DQM_SELF"'
            '    powershell -NoProfile -Command "Start-Process -FilePath ''x.exe'' -Verb RunAs"'
            '    powershell -NoProfile -Command "Start-Process -FilePath $env:OTHER -Verb RunAs"'
            '    powershell -NoProfile -Command "Start-Process -FilePath \"%~f0\" -Verb RunAs"'
            '    powershell -NoProfile -Command "Start-Process -FilePath ''%~f0'' -Verb RunAs"'
            '    powershell -NoProfile -Command "Start-Process -FilePath $env:DQM_SELF -ArgumentList ''%~dp0'' -Verb RunAs"')
        foreach ($line in $bad) {
            $a = @($script:goodLaunch); $a[4] = $line
            @(Get-LaunchCmdProblems -Text ($a -join "`r`n")).Count | Should -BeGreaterThan 0 -Because $line
        }
    }
    It 'fixture: dong set DQM_SELF thieu, sai ten/gia tri/dau nhay, trung lap, hoac dat sau dong UAC thi bi bat do' {
        $noSet = @($script:goodLaunch | Where-Object { $_ -notmatch 'DQM_SELF=' })
        @(Get-LaunchCmdProblems -Text ($noSet -join "`r`n")).Count | Should -BeGreaterThan 0
        foreach ($line in 'set "DQM_SELF=%~dp0"', 'set DQM_SELF=%~f0', 'set "DQM_SELF2=%~f0"', 'set "DQM_SELF=%~f0 "', 'if exist x set "DQM_SELF=%~f0"') {
            $a = @($script:goodLaunch); $a[1] = $line
            @(Get-LaunchCmdProblems -Text ($a -join "`r`n")).Count | Should -BeGreaterThan 0 -Because $line
        }
        $dup = @($script:goodLaunch); $dup[1] = 'set "DQM_SELF=%~f0"' + "`r`n" + 'set "DQM_SELF=%~f0"'
        @(Get-LaunchCmdProblems -Text ($dup -join "`r`n")).Count | Should -BeGreaterThan 0
        $late = @($script:goodLaunch[0], $script:goodLaunch[2], $script:goodLaunch[3], $script:goodLaunch[4], $script:goodLaunch[1]) + @($script:goodLaunch[5..9])
        @(Get-LaunchCmdProblems -Text ($late -join "`r`n")) -join '|' | Should -Match 'dung truoc'
    }
    It 'fixture: launcher cu (noi suy %~f0 vao ma PowerShell) bi bat do' {
        $problems = @(Get-LaunchCmdProblems -Text ($script:oldLaunch -join "`r`n"))
        $problems.Count | Should -BeGreaterThan 0
        ($problems -join '|') | Should -Match 'DQM_SELF'
    }
    It 'mo phong: launcher dung chuan nhan ve dung nguyen van duong dan, Verb RunAs, khong loi (thu muc <Name>)' -ForEach @(
        @{ Name = 'binh thuong'; Path = 'C:\Tools\OfficeDQM\Launch.cmd' }
        @{ Name = 'khoang trang va (x86)'; Path = 'C:\Program Files (x86)\Office DQM\Launch.cmd' }
        @{ Name = 'co $'; Path = 'C:\Users\Nam$Admin\Office-DQM\Launch.cmd' }
        @{ Name = 'co $env:TEMP'; Path = 'C:\Test$env:TEMP\Launch.cmd' }
        @{ Name = 'co $(...) (ma gia chi nem loi)'; Path = 'C:\Test$(throw ''INJECTED'')\Launch.cmd' }
        @{ Name = 'co dau huyen'; Path = 'C:\Users\a`b\Launch.cmd' }
        @{ Name = 'co dau huyen va $'; Path = 'C:\Users\a`$b\Launch.cmd' }
        @{ Name = 'co dau nhay don'; Path = 'C:\Users\O''Brien\Launch.cmd' }
        @{ Name = 'co ; , {} # @'; Path = 'C:\a;b,{c}#d@e\Launch.cmd' }
        @{ Name = 'tieng Viet co dau'; Path = "C:\Th$([char]0x01B0) m$([char]0x1EE5)c\Launch.cmd" }) {
        $r = Invoke-LaunchUacSimulation -Text ($script:goodLaunch -join "`r`n") -SelfPath $Path
        $r.Error | Should -BeNullOrEmpty
        $r.Calls | Should -Be 1
        $r.FilePath | Should -BeExactly $Path
        $r.Verb | Should -Be 'RunAs'
    }
    It 'mo phong: Launch.cmd that nhan ve dung nguyen van duong dan voi thu muc co $, dau huyen, $(...), dau nhay (thu muc <Name>)' -ForEach @(
        @{ Name = 'co khoang trang'; Path = 'C:\Tools\Office DQM\Launch.cmd' }
        @{ Name = 'co $'; Path = 'C:\Users\Nam$Admin\Office-DQM\Launch.cmd' }
        @{ Name = 'co $(...)'; Path = 'C:\Test$(throw ''INJECTED'')\Launch.cmd' }
        @{ Name = 'co dau huyen'; Path = 'C:\Users\a`b\Launch.cmd' }
        @{ Name = 'co dau nhay don'; Path = 'C:\Users\O''Brien\Launch.cmd' }) {
        $r = Invoke-LaunchUacSimulation -Text (Get-Content -LiteralPath $script:launch -Raw) -SelfPath $Path
        $r.Error | Should -BeNullOrEmpty
        $r.Calls | Should -Be 1
        $r.FilePath | Should -BeExactly $Path
        $r.Verb | Should -Be 'RunAs'
    }
    It 'mo phong khong bi lua: launcher cu voi thu muc co $ hoac dau huyen khong nhan ve dung duong dan (do)' -ForEach @(
        @{ Path = 'C:\Users\Nam$Admin\Office-DQM\Launch.cmd' }
        @{ Path = 'C:\Users\a`b\Launch.cmd' }
        @{ Path = 'C:\Test$(throw ''INJECTED'')\Launch.cmd' }) {
        $r = Invoke-LaunchUacSimulation -Text ($script:oldLaunch -join "`r`n") -SelfPath $Path
        ($r.Error -or $r.FilePath -cne $Path) | Should -BeTrue
    }
    It 'mo phong khong bi lua: launcher cu voi thu muc binh thuong van nhan duoc (mo phong dung duoc voi cach cu khi khong co ky tu dac biet)' {
        $r = Invoke-LaunchUacSimulation -Text ($script:oldLaunch -join "`r`n") -SelfPath 'C:\Tools\OfficeDQM\Launch.cmd'
        $r.Error | Should -BeNullOrEmpty
        $r.FilePath | Should -BeExactly 'C:\Tools\OfficeDQM\Launch.cmd'
    }
    It 'mo phong khong bi lua: dong set/UAC bien thanh echo/rem thi mo phong khong nhan duoc lenh Start-Process (do)' {
        foreach ($idx in 1, 4) {
            $a = @($script:goodLaunch); $a[$idx] = 'echo ' + $a[$idx].Trim()
            $r = Invoke-LaunchUacSimulation -Text ($a -join "`r`n") -SelfPath 'C:\Tools\OfficeDQM\Launch.cmd'
            ($r.Error -or $r.FilePath -cne 'C:\Tools\OfficeDQM\Launch.cmd') | Should -BeTrue -Because "dong $idx"
        }
    }
    It 'Launch.cmd that: cac dong LENH co hieu luc (khong tinh rem/::/echo/call) co net session, UAC RunAs, chon Sysnative, goi dung PowerShell -STA -ExecutionPolicy Bypass -File' {
        Test-Path -LiteralPath $script:launch | Should -BeTrue
        @(Get-LaunchCmdProblems -Text (Get-Content -LiteralPath $script:launch -Raw)) | Should -BeNullOrEmpty
    }
    It 'Launch.cmd: khong an cua so, khong lenh ma hoa' {
        Test-Path -LiteralPath $script:launch | Should -BeTrue
        $t = Get-Content -LiteralPath $script:launch -Raw
        $t.Length | Should -BeGreaterThan 50
        $t | Should -Not -Match 'WindowStyle\s+Hidden'
        $t | Should -Not -Match 'EncodedCommand|FromBase64String|DownloadString'
    }
}

Describe 'TC-15 khong ro ri noi bo' {
    It 'bo do tim ro ri bat IPv4, hostname hau to noi bo, kmsNN; cho phep vi du gia kms.congty.local trong spec (fixture)' {
        (Find-InternalHostRefs -Text 'dung 10.1.2.3 nhe') | Should -Contain '10.1.2.3'
        (Find-InternalHostRefs -Text 'KMS la kms.hcm.acme.local:1688') | Should -Contain 'kms.hcm.acme.local'
        (Find-InternalHostRefs -Text 'srv.lan') | Should -Contain 'srv.lan'
        (Find-InternalHostRefs -Text 'host kms01 va KMS-02') | Should -Contain 'kms01'
        @(Find-InternalHostRefs -Text 'aka.ms go.microsoft.com $KmsHost System.Windows.Forms').Count | Should -Be 0
    }
    It 'Gui/ va Launch.cmd khong co IPv4, hostname noi bo hay ten kmsNN nao (ke ca vi du gia)' {
        $files = @(Get-ChildItem -LiteralPath $script:GuiDir -File -Recurse) + @(Get-Item (Join-Path $script:Root 'Launch.cmd'))
        $files.Count | Should -BeGreaterThan 2
        foreach ($f in $files) {
            @(Find-InternalHostRefs -Text (Get-Content -LiteralPath $f.FullName -Raw)) | Should -BeNullOrEmpty -Because $f.Name
        }
    }
    It 'spec chi duoc dung dung mot vi du gia: kms.congty.local; con lai khong co IPv4/hostname noi bo' {
        $refs = @(Find-InternalHostRefs -Text (Get-Content -LiteralPath (Join-Path $script:Root 'docs/specs/HOM-389.md') -Raw) | Where-Object { $_ -ne 'kms.congty.local' })
        $refs | Should -BeNullOrEmpty
    }
    It 'GUI khong co tham so SetupExe/SaraPath' {
        @(Get-ChildItem -LiteralPath $script:GuiDir -File -Recurse -ErrorAction SilentlyContinue).Count | Should -BeGreaterThan 1
        foreach ($f in Get-ChildItem -LiteralPath $script:GuiDir -File -Recurse) {
            (Get-Content -LiteralPath $f.FullName -Raw) | Should -Not -Match 'SetupExe|SaraPath'
        }
    }
}
