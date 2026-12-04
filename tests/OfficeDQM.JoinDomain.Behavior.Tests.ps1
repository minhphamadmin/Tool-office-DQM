# Test khoa HOM-448 (tab Join Domain; giai quyet QUA VONG cua HOM-445). Ten Describe = TC-n trong docs/specs/HOM-445.md.
#
# Nguyen tac: toan bo logic dieu phoi (kiem dau vao, Ignore/ShowErrors/Start, xoa o, khoa nut, dem nguoc, timeout phan giai)
# nam trong ham thuan cua Gui/OfficeDQM.JoinDomain.psm1 va duoc kiem bang HANH VI: seam gia (resolve, TCP, tao job, xoa o,
# restart, hop xac nhan) + dong ho gia, do gia tri tra ve + so lan goi + thoi gian do tren dong ho gia.
# KHONG dung AST/regex/so offset de kiem luong dieu khien; ma GUI (handler WinForms mong) khong tu dong hoa duoc tren Linux
# nen nam trong danh sach "kiem tay" cua docs/specs/HOM-445.md.
#
# Moi bo kiem (checker) chay tren (1) ham that, (2) mau dung tham chieu viet ngay trong test (chung minh bo kiem khong qua gat),
# (3) cac "mau co loi" (mutant) gieo dung 4 loi QA da neu + vai loi khac, moi mau phai bi bo kiem bat do (chung minh test do khi sai):
#   TC-6  seam co dinh 2500 ms (khong ton trong ngan sach con lai)      -> Fault Fixed2500 / NotShrinking / NoBudgetCheck ...
#   TC-7  return chan duong Start                                        -> Fault ReturnBlocksStart
#   TC-11 bo ket qua Get-RefBusy (dem nguoc khong khoa)          -> Fault IgnoreCountdownBusy
#   TC-11 Update (trang thai khoa) tinh truoc return, bi cu                -> Fault StaleLock (Click va Step)
BeforeAll {
    $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    $script:GuiDir = Join-Path $script:Root 'Gui'
    $script:ModulePath = Join-Path $script:GuiDir 'OfficeDQM.JoinDomain.psm1'
    $script:LogicPath = Join-Path $script:GuiDir 'OfficeDQM.GuiLogic.psm1'
    $script:M = 'OfficeDQM.JoinDomain'
    if (Test-Path -LiteralPath $script:LogicPath) { Import-Module $script:LogicPath -Force }
    if (Test-Path -LiteralPath $script:ModulePath) { Import-Module $script:ModulePath -Force }

    function New-TestCred {
        param([string]$User, [string]$Pw)
        $ss = New-Object System.Security.SecureString
        foreach ($ch in $Pw.ToCharArray()) { $ss.AppendChar($ch) }
        $ss.MakeReadOnly()
        New-Object System.Management.Automation.PSCredential($User, $ss)
    }
    function Set-BaselineMocks {
        Mock Get-JoinDomainMachineState -ModuleName $script:M { [pscustomobject]@{ PartOfDomain = $false; Domain = 'WORKGROUP' } }
        Mock Resolve-JoinDomainTarget -ModuleName $script:M { @('203.0.113.10') }
        Mock Test-JoinDomainTcpPort -ModuleName $script:M { $true }
        Mock Add-JoinDomainComputer -ModuleName $script:M { }
        Mock Restart-JoinDomainComputer -ModuleName $script:M { }
        Mock Start-Process -ModuleName $script:M { }
    }
    function New-FakeClock { [pscustomobject]@{ T = [datetime]::SpecifyKind([datetime]'2026-12-04T08:00:00', [DateTimeKind]::Utc) } }

    # ------------------------------------------------------------------------------------------------
    # Ham tham chieu TU CHUA (khong goi ham nao cua mo-dun san pham) de bo kiem + mau dung + mau loi chay duoc ca khi
    # chua co mo-dun (RED) va chung minh tung mau loi bi bat doc lap voi ma san pham. Ten co tien to Ref/Test.
    # ------------------------------------------------------------------------------------------------
    function New-TestSession { [pscustomobject]@{ Job = $null; CountdownActive = $false; CountdownStartedAt = $null; Status = ''; Pending = $false } }
    function Get-RefBusy { param([bool]$JobRunning, [bool]$CountdownActive) [bool]($JobRunning -or $CountdownActive) }
    function Get-RefLock {
        param($Session, [bool]$OfficeRunning)
        $busy = Get-RefBusy -JobRunning ($null -ne $Session.Job) -CountdownActive ([bool]$Session.CountdownActive)
        [pscustomobject]@{ Busy = $busy; JoinEnabled = (-not $busy -and -not $OfficeRunning); OfficeStartEnabled = (-not $busy); CanClose = (-not $busy); ShowCancelRestart = [bool]$Session.CountdownActive }
    }
    function Get-RefInputErrors {
        param($Domain, $Account, $Password)
        $e = New-Object System.Collections.Generic.List[string]
        $label = '[A-Za-z0-9]([A-Za-z0-9-]{0,61}[A-Za-z0-9])?'
        $dom = "^$label(\.$label)*$"
        $d = [string]$Domain
        if ([string]::IsNullOrWhiteSpace($d)) { $e.Add('Chưa nhập tên domain.') } elseif ($d.Trim() -notmatch $dom) { $e.Add('Tên domain không hợp lệ.') }
        $a = [string]$Account
        if ([string]::IsNullOrWhiteSpace($a)) { $e.Add('Chưa nhập tài khoản.') }
        elseif ($a -notmatch '^[^\\@\s]+\\[^\\@\s]+$' -and $a -notmatch '^[^\\@\s]+@[^\\@\s]+$') { $e.Add('Tài khoản sai định dạng (dùng DOMAIN\user hoặc user@domain).') }
        if ([string]::IsNullOrWhiteSpace([string]$Password)) { $e.Add('Chưa nhập mật khẩu.') }
        $e.ToArray()
    }
    function Get-RefClickPlan {
        param($Domain, $Account, $Password, [bool]$JoinBusy, [bool]$OfficeRunning)
        if ($JoinBusy -or $OfficeRunning) { return [pscustomobject]@{ Action = 'Ignore'; Message = ''; Errors = @() } }
        $errs = @(Get-RefInputErrors $Domain $Account $Password)
        if ($errs.Count -gt 0) { return [pscustomobject]@{ Action = 'ShowErrors'; Message = [string]$errs[0]; Errors = $errs } }
        [pscustomobject]@{ Action = 'Start'; Message = ''; Errors = @() }
    }
    function ConvertTo-RefCredential {
        param([string]$Account, [string]$Password)
        $ss = New-Object System.Security.SecureString
        foreach ($ch in $Password.ToCharArray()) { $ss.AppendChar($ch) }
        $ss.MakeReadOnly()
        New-Object System.Management.Automation.PSCredential($Account, $ss)
    }
    function Get-RefConfirmSpec { param([string]$Text) [pscustomobject]@{ Text = $Text; Title = 'Xác nhận vào domain'; Buttons = 'OKCancel'; DefaultButton = 'Button2' } }
    function ConvertTo-RefConfirmAnswer { param($DialogResult) [bool]("$DialogResult" -ceq 'OK') }
    function Get-RefCountdown {
        param([double]$ElapsedSeconds)
        $done = ($ElapsedSeconds -ge 15)
        [pscustomobject]@{ Done = $done; Remaining = $(if ($done) { 0 } else { [int][Math]::Ceiling(15.0 - $ElapsedSeconds) }) }
    }
    function Invoke-RefRestart {
        param([scriptblock]$Restart)
        try { & $Restart; [pscustomobject]@{ Success = $true; Message = 'Đang khởi động lại máy...' } }
        catch { [pscustomobject]@{ Success = $false; Message = 'Máy đã vào domain nhưng chưa khởi động lại được, hãy khởi động lại thủ công.' } }
    }

    # ------------------------------------------------------------------------------------------------
    # TC-6: bo kiem ngan sach thoi gian cua Test-JoinDomainReachable (seam Resolve/Tcp/Now + dong ho gia)
    # Seam duoc goi bang tham so co ten: Resolve -Domain -TimeoutMs ; Tcp -Target -Port -TimeoutMs ; Now.
    # Seam gia ton trong thoi gian duoc xin (ton min(chi phi, TimeoutMs) tren dong ho gia).
    # ------------------------------------------------------------------------------------------------
    function Get-ReachableViolations {
        param([scriptblock]$Impl)
        $v = New-Object System.Collections.Generic.List[string]
        $a1 = '203.0.113.11'; $a2 = '203.0.113.12'; $a3 = '203.0.113.13'
        $six = @(11..16 | ForEach-Object { "203.0.113.$_" })
        $scenarios = @(
            @{ Name = 'R1'; Sec = $null; Addrs = @(); RCost = 50; TCost = 0; TcpOk = @(); Want = $false; MinTcp = 0; MaxTcp = 0; FirstResolveMs = 15000 }
            @{ Name = 'R2'; Sec = 2; Addrs = @($a1, $a2, $a3, '203.0.113.14'); RCost = 500; TCost = 400; TcpOk = @(); Want = $false; MinTcp = 3; MaxTcp = 4; Decreasing = $true }
            @{ Name = 'R3'; Sec = 1; Addrs = @($a1, $a2); RCost = 100000; TCost = 0; TcpOk = @($a1, $a2); Want = $false; MinTcp = 0; MaxTcp = 0 }
            @{ Name = 'R4'; Sec = $null; Addrs = @($a1, $a2, $a3); RCost = 20; TCost = 20; TcpOk = @($a2); Want = $true; MinTcp = 2; MaxTcp = 2; Targets = @($a1, $a2) }
            @{ Name = 'R5'; Sec = $null; Addrs = $six; RCost = 1; TCost = 1; TcpOk = @(); Want = $false; MinTcp = 4; MaxTcp = 4; Targets = @($six[0..3]) }
            @{ Name = 'R6'; Sec = $null; Addrs = @($a1); RCost = 1; TCost = 1; TcpOk = @($a1); ResolveThrows = $true; Want = $false; MinTcp = 0; MaxTcp = 0 }
            @{ Name = 'R7'; Sec = $null; Addrs = @($a1, $a2); RCost = 1; TCost = 1; TcpOk = @($a2); TcpThrowsOn = @($a1); Want = $true; MinTcp = 2; MaxTcp = 2; Targets = @($a1, $a2) }
            @{ Name = 'R9'; Sec = 3; Addrs = @($a1, $a2, $a3); RCost = 100; TCost = 100000; TcpOk = @(); Want = $false; MinTcp = 1; MaxTcp = 1 }
        )
        foreach ($sc in $scenarios) {
            $clk = New-FakeClock
            $t0 = $clk.T
            $budgetMs = 1000.0 * $(if ($null -ne $sc.Sec) { $sc.Sec } else { 15 })
            $rec = New-Object System.Collections.Generic.List[object]
            $seams = @{
                Now     = { $clk.T }.GetNewClosure()
                Resolve = {
                    param($Domain, $TimeoutMs)
                    $left = $budgetMs - ($clk.T - $t0).TotalMilliseconds
                    $rec.Add([pscustomobject]@{ Kind = 'R'; Ms = [double]$TimeoutMs; Left = $left; Target = ''; Port = 0 })
                    $clk.T = $clk.T.AddMilliseconds([Math]::Min([double]$sc.RCost, [double]$TimeoutMs))
                    if ($sc.ResolveThrows) { throw 'DNS loi gia' }
                    $sc.Addrs
                }.GetNewClosure()
                Tcp     = {
                    param($Target, $Port, $TimeoutMs)
                    $left = $budgetMs - ($clk.T - $t0).TotalMilliseconds
                    $rec.Add([pscustomobject]@{ Kind = 'T'; Ms = [double]$TimeoutMs; Left = $left; Target = [string]$Target; Port = [int]$Port })
                    $clk.T = $clk.T.AddMilliseconds([Math]::Min([double]$sc.TCost, [double]$TimeoutMs))
                    if ($sc.TcpThrowsOn -contains $Target) { throw 'TCP loi gia' }
                    [bool]($sc.TcpOk -contains $Target)
                }.GetNewClosure()
            }
            $call = @{ Domain = 'corp.example.local'; Seams = $seams }
            if ($null -ne $sc.Sec) { $call.TimeoutSec = [int]$sc.Sec }
            $res = $null
            try { $res = & $Impl $call }
            catch { $v.Add("$($sc.Name): nem loi: $($_.Exception.Message)"); continue }
            if (-not ($res -is [bool]) -or $res -ne $sc.Want) { $v.Add("$($sc.Name): ket qua '$res', can $($sc.Want)") }
            $elapsed = ($clk.T - $t0).TotalMilliseconds
            if ($elapsed -gt $budgetMs) { $v.Add("$($sc.Name): tong thoi gian $elapsed ms vuot ngan sach $budgetMs ms") }
            $r = @($rec | Where-Object { $_.Kind -eq 'R' })
            $t = @($rec | Where-Object { $_.Kind -eq 'T' })
            if ($r.Count -ne 1) { $v.Add("$($sc.Name): goi seam phan giai $($r.Count) lan, can dung 1") }
            foreach ($x in $rec) {
                if ($x.Ms -le 0) { $v.Add("$($sc.Name): xin seam $($x.Kind) thoi gian $($x.Ms) ms (<= 0)") }
                if ($x.Ms -gt [Math]::Max(0.0, [double]$x.Left)) { $v.Add("$($sc.Name): seam $($x.Kind) bi xin $($x.Ms) ms nhung chi con $($x.Left) ms") }
            }
            foreach ($x in $t) { if ($x.Port -ne 389) { $v.Add("$($sc.Name): TCP cong $($x.Port), can 389") } }
            if ($t.Count -lt $sc.MinTcp -or $t.Count -gt $sc.MaxTcp) { $v.Add("$($sc.Name): goi TCP $($t.Count) lan, can tu $($sc.MinTcp) den $($sc.MaxTcp)") }
            if ($sc.Targets -and (($t | ForEach-Object { $_.Target }) -join ',') -ne ($sc.Targets -join ',')) { $v.Add("$($sc.Name): dia chi thu TCP '$((($t | ForEach-Object { $_.Target }) -join ','))', can '$($sc.Targets -join ',')'") }
            if ($sc.Decreasing) { for ($i = 1; $i -lt $t.Count; $i++) { if ($t[$i].Ms -ge $t[$i - 1].Ms) { $v.Add("$($sc.Name): thoi gian xin khong giam dan ($($t[$i - 1].Ms) -> $($t[$i].Ms))") } } }
            if ($sc.FirstResolveMs -and $r.Count -ge 1 -and $r[0].Ms -ne $sc.FirstResolveMs) { $v.Add("$($sc.Name): lan phan giai dau xin $($r[0].Ms) ms, can $($sc.FirstResolveMs)") }
        }
        , $v
    }
    # Mau tham chieu (dung khi Fault rong; co loi khi Fault dat). Chi dung ham xuat khau cua mo-dun khi can.
    function Invoke-RefReachable {
        param([hashtable]$A, [string]$Fault = '')
        $s = $A.Seams
        $sec = if ($A.ContainsKey('TimeoutSec')) { [int]$A.TimeoutSec } else { 15 }
        if ($Fault -eq 'IgnoreTimeoutSec') { $sec = 15 }
        $deadline = (& $s.Now).AddSeconds($sec)
        $rem = [int][Math]::Floor(($deadline - (& $s.Now)).TotalMilliseconds)
        $ms = if ($Fault -eq 'Fixed2500') { 2500 } else { $rem }
        try { $addrs = @(& $s.Resolve -Domain $A.Domain -TimeoutMs $ms) }
        catch { if ($Fault -eq 'ResolveThrowCrash') { throw }; return $false }
        $n = 0; $any = $false
        foreach ($t in $addrs) {
            if ($Fault -ne 'NoCap4' -and $n -ge 4) { break }
            $n++
            $rem = [int][Math]::Floor(($deadline - (& $s.Now)).TotalMilliseconds)
            if ($rem -le 0 -and $Fault -ne 'NoBudgetCheck') { break }
            $ms = switch ($Fault) { 'Fixed2500' { 2500 } 'NotShrinking' { $sec * 1000 } 'NoBudgetCheck' { [Math]::Max(1.0, [double]$rem) } default { $rem } }
            $ok = $false
            try { $ok = [bool](& $s.Tcp -Target $t -Port 389 -TimeoutMs $ms) }
            catch { if ($Fault -eq 'TcpThrowCrash') { throw }; $ok = $false }
            if ($ok) { if ($Fault -eq 'NoStopOnSuccess') { $any = $true } else { return $true } }
        }
        $any
    }

    # ------------------------------------------------------------------------------------------------
    # TC-2/TC-7/TC-8/TC-11: bo kiem Invoke-JoinDomainClick (seam ClearInputs, StartJob)
    # Seam: ClearInputs (khong tham so); StartJob -Domain -Credential -IsAdministrator -> doi tuong job.
    # ------------------------------------------------------------------------------------------------
    function New-ClickRig {
        $rec = [pscustomobject]@{
            Calls = (New-Object System.Collections.Generic.List[string]); StartArgs = $null; Throw = $null
            Job = [pscustomobject]@{ Id = 'fake-job-' + [guid]::NewGuid().ToString('N') }
        }
        $seams = @{
            ClearInputs = { $rec.Calls.Add('clear') }.GetNewClosure()
            StartJob    = {
                param($Domain, $Credential, $IsAdministrator)
                $rec.Calls.Add('start')
                $rec.StartArgs = [pscustomobject]@{ Domain = $Domain; Credential = $Credential; IsAdministrator = $IsAdministrator }
                if ($rec.Throw) { throw $rec.Throw }
                $rec.Job
            }.GetNewClosure()
        }
        [pscustomobject]@{ Rec = $rec; Seams = $seams }
    }
    function Test-OneClick {
        param($Impl, $V, [string]$Tag, $Rig, $Session, $Domain, $Account, $Password, [bool]$Office, [hashtable]$Expect, [string[]]$Secrets = @())
        $before = $Session.Job
        $call = @{ Session = $Session; Domain = $Domain; Account = $Account; Password = $Password; OfficeRunning = $Office; IsAdministrator = $true; Seams = $Rig.Seams }
        $r = $null
        try { $r = & $Impl $call }
        catch { $V.Add("${Tag}: nem loi: $($_.Exception.Message)"); return }
        if ($null -eq $r) { $V.Add("${Tag}: khong tra ket qua"); return }
        if ([string]$r.Action -ne $Expect.Action) { $V.Add("${Tag}: Action '$($r.Action)', can '$($Expect.Action)'") }
        if (($Rig.Rec.Calls -join ',') -ne ($Expect.Calls -join ',')) { $V.Add("${Tag}: thu tu goi seam '$($Rig.Rec.Calls -join ',')', can '$($Expect.Calls -join ',')'") }
        if ([bool]$r.Started -ne [bool]$Expect.Started) { $V.Add("${Tag}: Started $($r.Started), can $($Expect.Started)") }
        if ($null -eq $r.Lock) { $V.Add("${Tag}: thieu Lock trong ket qua") }
        else {
            if ([bool]$r.Lock.JoinEnabled -ne $Expect.Join) { $V.Add("${Tag}: Lock.JoinEnabled $($r.Lock.JoinEnabled), can $($Expect.Join)") }
            if ([bool]$r.Lock.OfficeStartEnabled -ne $Expect.OfficeStart) { $V.Add("${Tag}: Lock.OfficeStartEnabled $($r.Lock.OfficeStartEnabled), can $($Expect.OfficeStart)") }
            if ([bool]$r.Lock.CanClose -ne $Expect.Close) { $V.Add("${Tag}: Lock.CanClose $($r.Lock.CanClose), can $($Expect.Close)") }
        }
        if ($Expect.JobIsRig -and -not [object]::ReferenceEquals($Session.Job, $Rig.Rec.Job)) { $V.Add("${Tag}: Session.Job khong phai job do StartJob tra ve") }
        if ($Expect.JobUnchanged -and -not [object]::ReferenceEquals($Session.Job, $before)) { $V.Add("${Tag}: Session.Job bi doi") }
        if ($Expect.JobNull -and $null -ne $Session.Job) { $V.Add("${Tag}: Session.Job phai la null") }
        if ($Expect.Message -and [string]::IsNullOrWhiteSpace([string]$r.Message)) { $V.Add("${Tag}: Message rong") }
        if ($Expect.ExactMessage -and [string]$r.Message -ne $Expect.ExactMessage) { $V.Add("${Tag}: Message '$($r.Message)', can '$($Expect.ExactMessage)'") }
        if ($Expect.Errors -and @($r.Errors).Count -eq 0) { $V.Add("${Tag}: Errors rong") }
        if ($Expect.Calls -contains 'start' -and $Expect.Started) {
            $sa = $Rig.Rec.StartArgs
            if ($null -eq $sa) { $V.Add("${Tag}: StartJob khong nhan tham so") }
            else {
                if (([string]$sa.Domain).Trim() -ne $Expect.StartDomain) { $V.Add("${Tag}: StartJob nhan domain '$($sa.Domain)'") }
                if ($sa.Credential -isnot [pscredential] -or $sa.Credential.UserName -ne $Account -or $sa.Credential.GetNetworkCredential().Password -ne $Password) { $V.Add("${Tag}: StartJob khong nhan dung PSCredential tu o da nhap") }
                if ($sa.IsAdministrator -ne $true) { $V.Add("${Tag}: StartJob khong nhan IsAdministrator") }
            }
        }
        $shown = (@([string]$r.Message) + @($r.Errors | ForEach-Object { [string]$_ })) -join "`n"
        foreach ($sec in $Secrets) { if ($shown.Contains($sec)) { $V.Add("${Tag}: thong bao cho nguoi dung chua bi mat '$sec'") } }
    }
    function Get-ClickViolations {
        param([scriptblock]$Impl, [scriptblock]$ErrFn)
        if (-not $ErrFn) { $ErrFn = { param($D, $A, $P) Get-RefInputErrors $D $A $P } }
        $v = New-Object System.Collections.Generic.List[string]
        $pw = 'Pw ' + [guid]::NewGuid().ToString('N')
        $user = 'u' + [guid]::NewGuid().ToString('N').Substring(0, 8)
        $acct = "CORP\$user"
        $secrets = @($pw, $user)

        # C1: hop le (DOMAIN\user), ranh -> xoa o ROI MOI tao job; job nhan PSCredential dung; khoa nut ngay
        $rig = New-ClickRig; $s = New-TestSession
        Test-OneClick $Impl $v 'C1' $rig $s ' corp.example.local ' $acct $pw $false @{ Action = 'Start'; Calls = @('clear', 'start'); Started = $true; Join = $false; OfficeStart = $false; Close = $false; JobIsRig = $true; Message = $true; StartDomain = 'corp.example.local' } $secrets
        # C8: bam lai ngay khi job dang chay -> bo qua, khong tao job thu hai, khong xoa them
        Test-OneClick $Impl $v 'C8' $rig $s 'corp.example.local' $acct $pw $false @{ Action = 'Ignore'; Calls = @('clear', 'start'); Started = $false; Join = $false; OfficeStart = $false; Close = $false; JobIsRig = $true } $secrets
        # C2: hop le (user@domain)
        $rig = New-ClickRig; $s = New-TestSession
        Test-OneClick $Impl $v 'C2' $rig $s 'corp.local' "$user@corp.local" ' a b ' $false @{ Action = 'Start'; Calls = @('clear', 'start'); Started = $true; Join = $false; OfficeStart = $false; Close = $false; JobIsRig = $true; Message = $true; StartDomain = 'corp.local' } @(' a b ', $user)

        # C3: dau vao sai -> ShowErrors (thong bao = loi dau), KHONG xoa o, KHONG tao job, nut van mo
        $cases = @(
            @{ D = 'corp.local'; A = $acct; P = ''; Why = 'thieu mat khau' }
            @{ D = 'corp.local'; A = '   '; P = $pw; Why = 'thieu tai khoan' }
            @{ D = ''; A = $acct; P = $pw; Why = 'thieu domain' }
            @{ D = 'corp.local'; A = $user; P = $pw; Why = 'tai khoan dang tran' }
            @{ D = 'corp local!'; A = $acct; P = $pw; Why = 'ten domain sai' }
        )
        foreach ($c in $cases) {
            $rig = New-ClickRig; $s = New-TestSession
            $first = @(& $ErrFn $c.D $c.A $c.P)[0]
            Test-OneClick $Impl $v "C3($($c.Why))" $rig $s $c.D $c.A $c.P $false @{ Action = 'ShowErrors'; Calls = @(); Started = $false; Join = $true; OfficeStart = $true; Close = $true; JobNull = $true; Message = $true; ExactMessage = $first; Errors = $true } $secrets
        }
        # C4: dang join (job con) -> Ignore
        $rig = New-ClickRig; $s = New-TestSession; $s.Job = [pscustomobject]@{ Id = 'dang-chay' }
        Test-OneClick $Impl $v 'C4' $rig $s 'corp.local' $acct $pw $false @{ Action = 'Ignore'; Calls = @(); Started = $false; Join = $false; OfficeStart = $false; Close = $false; JobUnchanged = $true } $secrets
        # C5: chi dang dem nguoc khoi dong lai (job da xong) -> Ignore (khong ho giua job xong va khoi dong lai)
        $rig = New-ClickRig; $s = New-TestSession; $s.CountdownActive = $true
        Test-OneClick $Impl $v 'C5' $rig $s 'corp.local' $acct $pw $false @{ Action = 'Ignore'; Calls = @(); Started = $false; Join = $false; OfficeStart = $false; Close = $false; JobNull = $true } $secrets
        # C6: dang chay tac vu Office -> Ignore; nut Join khoa nhung nut Office khong bi khoa boi Join
        $rig = New-ClickRig; $s = New-TestSession
        Test-OneClick $Impl $v 'C6' $rig $s 'corp.local' $acct $pw $true @{ Action = 'Ignore'; Calls = @(); Started = $false; Join = $false; OfficeStart = $true; Close = $true; JobNull = $true } $secrets
        # C7: tao job loi (ngoai le chua bi mat) -> StartFailed, thong bao khong lo bi mat, khong co job, nut mo lai
        $rig = New-ClickRig; $rig.Rec.Throw = "khong tao duoc job cho $acct mat khau $pw"; $s = New-TestSession
        Test-OneClick $Impl $v 'C7' $rig $s 'corp.local' $acct $pw $false @{ Action = 'StartFailed'; Calls = @('clear', 'start'); Started = $false; Join = $true; OfficeStart = $true; Close = $true; JobNull = $true; Message = $true } $secrets
        , $v
    }
    function Invoke-RefClick {
        param([hashtable]$A, [string]$Fault = '')
        $s = $A.Session; $seams = $A.Seams; $office = [bool]$A.OfficeRunning
        $cd = [bool]$s.CountdownActive
        if ($Fault -eq 'IgnoreCountdownBusy') { $cd = $false }
        $busy = if ($Fault -eq 'IgnoreBusyEntirely') { $false } else { Get-RefBusy -JobRunning ($null -ne $s.Job) -CountdownActive $cd }
        $plan = Get-RefClickPlan -Domain $A.Domain -Account $A.Account -Password $A.Password -JoinBusy $busy -OfficeRunning $office
        $lock = Get-RefLock -Session $s -OfficeRunning $office
        $action = [string]$plan.Action; $started = $false; $message = ''
        if ($action -eq 'ShowErrors') {
            $message = [string]$plan.Message
            if ($Fault -eq 'ClearOnErrors') { & $seams.ClearInputs }
        }
        elseif ($action -eq 'Start') {
            if ($Fault -eq 'ReturnBlocksStart') { return [pscustomobject]@{ Action = 'Start'; Started = $false; Message = 'x'; Errors = @(); Lock = $lock } }
            $cred = ConvertTo-RefCredential -Account $A.Account -Password $A.Password
            if ($Fault -ne 'NoClear' -and $Fault -ne 'ClearAfterStart') { & $seams.ClearInputs }
            try {
                $s.Job = & $seams.StartJob -Domain $A.Domain -Credential $cred -IsAdministrator ([bool]$A.IsAdministrator)
                $started = $true; $message = 'Đang kiểm tra và vào domain...'
            }
            catch {
                if ($Fault -eq 'StartThrowPropagates') { throw }
                $action = 'StartFailed'
                $message = if ($Fault -eq 'StartMessageEchoesSecret') { $_.Exception.Message } else { 'Không bắt đầu được việc vào domain.' }
            }
            if ($Fault -eq 'ClearAfterStart') { & $seams.ClearInputs }
        }
        if ($Fault -ne 'StaleLock') { $lock = Get-RefLock -Session $s -OfficeRunning $office }
        [pscustomobject]@{ Action = $action; Started = $started; Message = $message; Errors = @($plan.Errors); Lock = $lock }
    }

    # ------------------------------------------------------------------------------------------------
    # TC-8/TC-9/TC-11: bo kiem vong doi phien Join Domain (Step-JoinDomainSession moi nhip Timer + Stop-JoinDomainCountdown)
    # Seam: Now ; JobCompleted -Job ; GetMessages -Job ; Receive -Job ; Close -Job ; Restart ; Confirm -Spec ; SetAnswer -Job -Answer
    # ------------------------------------------------------------------------------------------------
    function New-StepRig {
        $rig = [pscustomobject]@{
            Clock = (New-FakeClock); Done = $false
            Queue = (New-Object System.Collections.Generic.List[object])
            Result = [pscustomobject]@{ Outcome = 'Joined'; Message = 'Vào domain thành công.'; Joined = $true; ShouldRestart = $true }
            ErrorMessage = $null; ReceiveThrows = $false; CloseThrows = $false
            Receives = 0; Closes = 0; Restarts = 0; RestartThrows = $false
            ConfirmSpecs = (New-Object System.Collections.Generic.List[object]); ConfirmReturn = 'OK'; ConfirmThrows = $false
            Answers = (New-Object System.Collections.Generic.List[object])
            Job = [pscustomobject]@{ Id = 'fake-job' }
        }
        $seams = @{
            Now          = { $rig.Clock.T }.GetNewClosure()
            JobCompleted = { param($Job) [bool]$rig.Done }.GetNewClosure()
            GetMessages  = { param($Job) $items = $rig.Queue.ToArray(); $rig.Queue.Clear(); $items }.GetNewClosure()
            Receive      = { param($Job) $rig.Receives++; if ($rig.ReceiveThrows) { throw 'receive loi' }; [pscustomobject]@{ Result = $rig.Result; ErrorMessage = $rig.ErrorMessage } }.GetNewClosure()
            Close        = { param($Job) $rig.Closes++; if ($rig.CloseThrows) { throw 'close loi' } }.GetNewClosure()
            Restart      = { $rig.Restarts++; if ($rig.RestartThrows) { throw 'Access denied' } }.GetNewClosure()
            Confirm      = { param($Spec) $rig.ConfirmSpecs.Add($Spec); if ($rig.ConfirmThrows) { throw 'hop thoai loi' }; $rig.ConfirmReturn }.GetNewClosure()
            SetAnswer    = { param($Job, $Answer) $rig.Answers.Add($Answer) }.GetNewClosure()
        }
        $rig | Add-Member -NotePropertyName Seams -NotePropertyValue $seams
        $rig
    }
    function Move-Clock { param($Rig, [double]$Sec) $Rig.Clock.T = $Rig.Clock.T.AddSeconds($Sec) }
    function Invoke-StepOnce {
        param($Impl, $Rig, $Session, [bool]$Office = $false)
        & $Impl.Step @{ Session = $Session; OfficeRunning = $Office; Seams = $Rig.Seams }
    }
    function Test-LockIs {
        param($V, [string]$Tag, $Lock, [bool]$Join, [bool]$OfficeStart, [bool]$Close)
        if ($null -eq $Lock) { $V.Add("${Tag}: thieu Lock"); return }
        if ([bool]$Lock.JoinEnabled -ne $Join -or [bool]$Lock.OfficeStartEnabled -ne $OfficeStart -or [bool]$Lock.CanClose -ne $Close) {
            $V.Add("${Tag}: Lock (Join=$($Lock.JoinEnabled), OfficeStart=$($Lock.OfficeStartEnabled), CanClose=$($Lock.CanClose)), can ($Join, $OfficeStart, $Close)")
        }
    }
    # Dua phien den luc job vua xong va dem nguoc vua bat (tra ve rig + session + ket qua Step do).
    function Start-CountdownRig {
        param($Impl, $V, [string]$Tag)
        $rig = New-StepRig; $s = New-TestSession; $s.Job = $rig.Job
        $rig.Done = $true
        $r = Invoke-StepOnce $Impl $rig $s
        [pscustomobject]@{ Rig = $rig; Session = $s; R = $r }
    }
    function Get-LifecycleViolations {
        param([hashtable]$Impl)
        $v = New-Object System.Collections.Generic.List[string]

        # L1: job dang chay -> khoa het, chua nhan ket qua, log hang doi duoc chuyen len, trang thai khong rong
        $rig = New-StepRig; $s = New-TestSession; $s.Job = $rig.Job
        $rig.Queue.Add([pscustomobject]@{ Level = 'Info'; Message = 'Đang kiểm tra kết nối domain' })
        $r = $null
        try { $r = Invoke-StepOnce $Impl $rig $s } catch { $v.Add("L1: nem loi: $($_.Exception.Message)") }
        if ($r) {
            if ((@($r.Log) -join "`n") -notmatch 'Đang kiểm tra kết nối domain') { $v.Add('L1: log hang doi khong duoc chuyen len') }
            Test-LockIs $v 'L1' $r.Lock $false $false $false
            if ($rig.Receives -ne 0 -or $rig.Closes -ne 0 -or $rig.Restarts -ne 0) { $v.Add("L1: job chua xong ma da Receive/Close/Restart ($($rig.Receives)/$($rig.Closes)/$($rig.Restarts))") }
            if (-not [object]::ReferenceEquals($s.Job, $rig.Job)) { $v.Add('L1: Session.Job bi doi khi job chua xong') }
            if ([string]::IsNullOrWhiteSpace([string]$r.Status)) { $v.Add('L1: Status rong') }
        }

        # L2/L3: job xong + ShouldRestart -> dem nguoc 15 giay (khoa lien tuc, khong ho) -> khoi dong lai dung 1 lan o giay 15
        $c = Start-CountdownRig $Impl $v 'L2'; $rig = $c.Rig; $s = $c.Session; $r = $c.R
        if ($r) {
            if ($rig.Receives -ne 1 -or $rig.Closes -ne 1) { $v.Add("L2: Receive/Close $($rig.Receives)/$($rig.Closes), can 1/1") }
            if ($null -ne $s.Job) { $v.Add('L2: Session.Job phai null sau khi job xong') }
            if ($s.CountdownActive -ne $true) { $v.Add('L2: dem nguoc phai bat NGAY trong nhip job xong (khong ho)') }
            Test-LockIs $v 'L2' $r.Lock $false $false $false
            if ([string]$r.Status -notmatch '\b15\b') { $v.Add("L2: Status '$($r.Status)' phai noi con 15 giay") }
            if ($rig.Restarts -ne 0 -or $null -ne $r.Restart) { $v.Add('L2: khoi dong lai qua som') }
            foreach ($sec in 1..14) {
                Move-Clock $rig 1
                $r = Invoke-StepOnce $Impl $rig $s
                Test-LockIs $v "L3@${sec}s" $r.Lock $false $false $false
                if ($rig.Restarts -ne 0) { $v.Add("L3@${sec}s: khoi dong lai qua som") }
                if ([string]$r.Status -notmatch "\b$(15 - $sec)\b") { $v.Add("L3@${sec}s: Status '$($r.Status)' phai noi con $(15 - $sec) giay") }
            }
            Move-Clock $rig 0.9
            $r = Invoke-StepOnce $Impl $rig $s
            if ($rig.Restarts -ne 0) { $v.Add('L3@14.9s: khoi dong lai truoc 15 giay') }
            Test-LockIs $v 'L3@14.9s' $r.Lock $false $false $false
            Move-Clock $rig 0.1
            $r = Invoke-StepOnce $Impl $rig $s
            if ($rig.Restarts -ne 1) { $v.Add("L3@15s: khoi dong lai $($rig.Restarts) lan, can 1") }
            if ($null -eq $r.Restart -or $r.Restart.Success -ne $true) { $v.Add('L3@15s: ket qua Restart phai Success') }
            Test-LockIs $v 'L3@15s' $r.Lock $true $true $true
            foreach ($more in 1, 60) {
                Move-Clock $rig $more
                $r = Invoke-StepOnce $Impl $rig $s
                if ($rig.Restarts -ne 1) { $v.Add("L3@+${more}s: khoi dong lai lap lai ($($rig.Restarts) lan)") }
            }
        }

        # L4: lenh khoi dong lai that bai -> bao thu cong, nut mo lai, chi thu 1 lan
        $c = Start-CountdownRig $Impl $v 'L4'; $rig = $c.Rig; $s = $c.Session
        $rig.RestartThrows = $true
        Move-Clock $rig 15
        $r = Invoke-StepOnce $Impl $rig $s
        if ($rig.Restarts -ne 1) { $v.Add("L4: Restart $($rig.Restarts) lan, can 1") }
        if ([string]$r.Status -notmatch 'đã vào domain nhưng chưa khởi động lại được, hãy khởi động lại thủ công') { $v.Add("L4: Status '$($r.Status)' thieu thong bao khoi dong lai thu cong") }
        if ($null -eq $r.Restart -or $r.Restart.Success -ne $false) { $v.Add('L4: ket qua Restart phai Success = false') }
        Test-LockIs $v 'L4' $r.Lock $true $true $true

        # L5/L6: moi ket qua KHONG can khoi dong lai -> mo nut ngay, khong dem nguoc, khong bao gio khoi dong lai
        foreach ($oc in 'JoinFailed', 'Cancelled', 'InvalidInput', 'NotAdmin', 'AlreadyInDomain', 'OtherDomain', 'Unreachable', 'StateUnknown') {
            $rig = New-StepRig; $s = New-TestSession; $s.Job = $rig.Job
            $rig.Result = [pscustomobject]@{ Outcome = $oc; Message = "Ket qua $oc de hieu."; Joined = $false; ShouldRestart = $false }
            $rig.Done = $true
            $r = Invoke-StepOnce $Impl $rig $s
            Test-LockIs $v "L5($oc)" $r.Lock $true $true $true
            if ($s.CountdownActive -eq $true) { $v.Add("L5($oc): khong duoc bat dem nguoc") }
            if ($null -ne $s.Job) { $v.Add("L5($oc): Session.Job phai null") }
            if ($rig.Closes -ne 1) { $v.Add("L5($oc): Close $($rig.Closes) lan, can 1") }
            if ([string]$r.Status -notmatch [regex]::Escape($rig.Result.Message)) { $v.Add("L5($oc): Status '$($r.Status)' phai la thong bao ket qua") }
            foreach ($more in 20, 60, 600) { Move-Clock $rig $more; $null = Invoke-StepOnce $Impl $rig $s }
            if ($rig.Restarts -ne 0) { $v.Add("L5($oc): khoi dong lai $($rig.Restarts) lan o nhanh khong duoc khoi dong lai") }
        }

        # L7: bam "Huy khoi dong lai" giua dem nguoc -> dung dem nguoc, mo nut, khong bao gio khoi dong lai
        $c = Start-CountdownRig $Impl $v 'L7'; $rig = $c.Rig; $s = $c.Session
        Move-Clock $rig 5
        $st = $null
        try { $st = & $Impl.Stop @{ Session = $s; OfficeRunning = $false; Seams = $rig.Seams } } catch { $v.Add("L7: Stop nem loi: $($_.Exception.Message)") }
        if ($st) {
            if ($s.CountdownActive -eq $true) { $v.Add('L7: dem nguoc van con sau khi huy') }
            Test-LockIs $v 'L7' $st.Lock $true $true $true
            if ([string]$st.Status -notmatch 'hủy') { $v.Add("L7: Status '$($st.Status)' phai noi da huy") }
        }
        foreach ($more in 20, 60) { Move-Clock $rig $more; $r = Invoke-StepOnce $Impl $rig $s }
        if ($rig.Restarts -ne 0) { $v.Add("L7: khoi dong lai $($rig.Restarts) lan du da huy") }
        try { $null = & $Impl.Stop @{ Session = $s; OfficeRunning = $false; Seams = $rig.Seams } } catch { $v.Add("L7: Stop khi khong dem nguoc nem loi: $($_.Exception.Message)") }

        # L8: job hong (ErrorMessage hoac Receive nem loi) -> mo nut, khong dem nguoc, khong in nguyen van loi (co the chua bi mat)
        foreach ($mode in 'ErrorMessage', 'ReceiveThrows') {
            $rig = New-StepRig; $s = New-TestSession; $s.Job = $rig.Job
            $rig.Result = $null; $rig.Done = $true
            if ($mode -eq 'ErrorMessage') { $rig.ErrorMessage = 'sap runspace CANARY-LOI-NEN' } else { $rig.ReceiveThrows = $true }
            $r = $null
            try { $r = Invoke-StepOnce $Impl $rig $s } catch { $v.Add("L8($mode): nem loi: $($_.Exception.Message)") }
            if ($r) {
                Test-LockIs $v "L8($mode)" $r.Lock $true $true $true
                if ($null -ne $s.Job -or $s.CountdownActive -eq $true) { $v.Add("L8($mode): Session phai ve trang thai ranh") }
                if ($rig.Closes -ne 1) { $v.Add("L8($mode): Close $($rig.Closes) lan, can 1") }
                if ([string]::IsNullOrWhiteSpace([string]$r.Status) -or [string]$r.Status -match 'CANARY') { $v.Add("L8($mode): Status '$($r.Status)' rong hoac in nguyen van loi nen") }
            }
        }

        # L9: Close nem loi nhung ket qua can khoi dong lai -> van khong ho: dem nguoc bat, job null, khoa
        $rig = New-StepRig; $s = New-TestSession; $s.Job = $rig.Job
        $rig.Done = $true; $rig.CloseThrows = $true
        $r = $null
        try { $r = Invoke-StepOnce $Impl $rig $s } catch { $v.Add("L9: nem loi: $($_.Exception.Message)") }
        if ($r) {
            if ($null -ne $s.Job) { $v.Add('L9: Session.Job phai null du Close loi') }
            if ($s.CountdownActive -ne $true) { $v.Add('L9: dem nguoc phai bat du Close loi') }
            Test-LockIs $v 'L9' $r.Lock $false $false $false
        }

        # L10: job xin xac nhan -> hoi dung 1 lan (OK/Huy, mac dinh Huy), chuyen dap an true CHI khi OK; moi truong hop khac = false
        foreach ($case in @(
                @{ Name = 'OK'; Ret = 'OK'; Throws = $false; Want = $true }, @{ Name = 'Cancel'; Ret = 'Cancel'; Throws = $false; Want = $false },
                @{ Name = 'Yes'; Ret = 'Yes'; Throws = $false; Want = $false }, @{ Name = 'null'; Ret = $null; Throws = $false; Want = $false },
                @{ Name = 'throw'; Ret = 'OK'; Throws = $true; Want = $false })) {
            $rig = New-StepRig; $s = New-TestSession; $s.Job = $rig.Job
            $rig.ConfirmReturn = $case.Ret; $rig.ConfirmThrows = $case.Throws
            $rig.Queue.Add([pscustomobject]@{ Level = 'Confirm'; Message = 'Hãy lưu việc; máy sẽ khởi động lại. Vào domain corp.example.local?' })
            $r = $null
            try { $r = Invoke-StepOnce $Impl $rig $s } catch { $v.Add("L10($($case.Name)): nem loi: $($_.Exception.Message)") }
            if ($r) {
                if ($rig.ConfirmSpecs.Count -ne 1) { $v.Add("L10($($case.Name)): hop xac nhan hien $($rig.ConfirmSpecs.Count) lan, can 1") }
                else {
                    $sp = $rig.ConfirmSpecs[0]
                    if ($sp.Text -ne 'Hãy lưu việc; máy sẽ khởi động lại. Vào domain corp.example.local?' -or $sp.Buttons -ne 'OKCancel' -or $sp.DefaultButton -ne 'Button2') { $v.Add("L10($($case.Name)): Spec hop xac nhan sai (Text/Buttons/DefaultButton)") }
                }
                if ($rig.Answers.Count -ne 1 -or $rig.Answers[0] -ne $case.Want -or $rig.Answers[0] -isnot [bool]) { $v.Add("L10($($case.Name)): dap an chuyen cho job '$($rig.Answers -join ',')', can $($case.Want) (bool)") }
                Test-LockIs $v "L10($($case.Name))" $r.Lock $false $false $false
                $null = Invoke-StepOnce $Impl $rig $s
                if ($rig.ConfirmSpecs.Count -ne 1) { $v.Add("L10($($case.Name)): hop xac nhan bi hien lai o nhip sau") }
            }
        }
        , $v
    }
    function Invoke-RefStep {
        param([hashtable]$A, [string]$Fault = '')
        $s = $A.Session; $seams = $A.Seams; $office = [bool]$A.OfficeRunning
        $lockEarly = Get-RefLock -Session $s -OfficeRunning $office
        $log = New-Object System.Collections.Generic.List[string]
        $status = [string]$s.Status; $restart = $null
        if ($s.Pending) { $s.Pending = $false; $s.CountdownActive = $true; $s.CountdownStartedAt = & $seams.Now }
        if ($s.Job) {
            $job = $s.Job
            $drain = {
                foreach ($m in @(& $seams.GetMessages -Job $job)) {
                    if ([string]$m.Level -eq 'Confirm') {
                        $spec = Get-RefConfirmSpec -Text ([string]$m.Message)
                        $ans = $false; $dr = $null
                        try { $dr = & $seams.Confirm -Spec $spec; $ans = ConvertTo-RefConfirmAnswer -DialogResult $dr } catch { $ans = $false }
                        if ($Fault -eq 'ConfirmDefaultYes') { $ans = ("$dr" -ne 'Cancel') }
                        & $seams.SetAnswer -Job $job -Answer $ans
                    }
                    else { $log.Add("[$($m.Level)] $($m.Message)") }
                }
            }
            & $drain
            $status = 'Đang xử lý...'
            if (& $seams.JobCompleted -Job $job) {
                & $drain
                $received = $null
                try { $received = & $seams.Receive -Job $job } catch { $received = [pscustomobject]@{ Result = $null; ErrorMessage = 'x' } }
                $res = if ($received) { $received.Result } else { $null }
                $should = [bool]($res -and $res.ShouldRestart)
                if ($Fault -eq 'RestartOnFailure') { $should = $true }
                $status = if ($res) { [string]$res.Message } elseif ($Fault -eq 'EchoErrorMessage') { [string]$received.ErrorMessage } else { 'Có lỗi khi chạy tác vụ nền; hãy kiểm tra lại trạng thái máy.' }
                if ($should -and $Fault -eq 'NoCountdownOnDone') { $s.Pending = $true }
                elseif ($should) { $s.CountdownActive = $true; $s.CountdownStartedAt = & $seams.Now }
                try { & $seams.Close -Job $job } catch { if ($Fault -eq 'CloseThrowPropagates') { throw } }
                $s.Job = $null
            }
        }
        if ($s.CountdownActive) {
            $elapsed = ((& $seams.Now) - $s.CountdownStartedAt).TotalSeconds
            $c = Get-RefCountdown -ElapsedSeconds $elapsed
            $done = [bool]$c.Done
            if ($Fault -eq 'EarlyRestart') { $done = ($elapsed -ge 14) }
            if ($done) {
                if ($Fault -ne 'RepeatRestart') { $s.CountdownActive = $false }
                $restart = Invoke-RefRestart -Restart $seams.Restart
                $status = if ($restart.Success) { 'Đang khởi động lại máy...' } else { [string]$restart.Message }
            }
            else { $status = "Đã vào domain thành công. Máy sẽ khởi động lại sau $($c.Remaining) giây." }
        }
        $lock = if ($Fault -eq 'StaleLock') { $lockEarly } else { Get-RefLock -Session $s -OfficeRunning $office }
        [pscustomobject]@{ Log = @($log); Status = $status; Lock = $lock; Restart = $restart }
    }
    function Invoke-RefStop {
        param([hashtable]$A, [string]$Fault = '')
        $s = $A.Session
        if ($Fault -ne 'StopNoop') { $s.CountdownActive = $false }
        [pscustomobject]@{ Status = 'Đã hủy khởi động lại. Máy đã vào domain; hãy tự khởi động lại khi tiện.'; Lock = (Get-RefLock -Session $s -OfficeRunning ([bool]$A.OfficeRunning)) }
    }
}

AfterAll {
    foreach ($v in 'JdLog', 'JdConfirmTexts', 'JdAnswer', 'JdRec', 'JdAdd', 'JdRestartCalls', 'JdCim') { Remove-Variable -Name $v -Scope Global -ErrorAction SilentlyContinue }
}

Describe 'TC-1 trang thai ban dau cua tab (ham thuan Get-JoinDomainInitialState)' {
    BeforeEach {
        $script:dir = Join-Path ([IO.Path]::GetTempPath()) ('hom448-init-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:dir | Out-Null
    }
    AfterEach { Remove-Item -LiteralPath $script:dir -Recurse -Force -ErrorAction SilentlyContinue }

    It 'co domain.config.json hop le -> o domain dien san, tai khoan/mat khau rong, mat khau hien dang cham, o domain sua duoc' {
        Set-Content -LiteralPath (Join-Path $script:dir 'domain.config.json') -Value '{ "JoinDomain": " corp.example.local " }' -Encoding UTF8
        $s = Get-JoinDomainInitialState -ToolRoot $script:dir
        $s.Domain | Should -Be 'corp.example.local'
        $s.Account | Should -Be ''
        $s.Password | Should -Be ''
        $s.PasswordMasked | Should -BeTrue
        $s.DomainEditable | Should -BeTrue
    }
    It 'khong co file / file hong / ten domain sai -> o domain trong, khong loi, mat khau van hien dang cham: <Name>' -ForEach @(
        @{ Name = 'khong co file'; Json = $null }, @{ Name = 'JSON hong'; Json = '{ "JoinDomain": ' }, @{ Name = 'ten sai'; Json = '{ "JoinDomain": "corp local!" }' }
        @{ Name = 'khoa sai kieu'; Json = '{ "JoinDomain": 123 }' }
    ) {
        if ($null -ne $Json) { Set-Content -LiteralPath (Join-Path $script:dir 'domain.config.json') -Value $Json -Encoding UTF8 }
        { Get-JoinDomainInitialState -ToolRoot $script:dir } | Should -Not -Throw
        $s = Get-JoinDomainInitialState -ToolRoot $script:dir
        $s.Domain | Should -Be ''
        $s.Account | Should -Be ''
        $s.Password | Should -Be ''
        $s.PasswordMasked | Should -BeTrue
        $s.DomainEditable | Should -BeTrue
    }
    It 'file co them khoa Account/Password -> trang thai ban dau KHONG lay (tai khoan, mat khau van rong)' {
        Set-Content -LiteralPath (Join-Path $script:dir 'domain.config.json') -Value '{ "JoinDomain": "corp.local", "Account": "CORP\\x", "Password": "pw-khong-duoc-doc" }' -Encoding UTF8
        $s = Get-JoinDomainInitialState -ToolRoot $script:dir
        $s.Account | Should -Be ''
        $s.Password | Should -Be ''
        ($s | Out-String) | Should -Not -Match 'pw-khong-duoc-doc'
    }
}

Describe 'TC-6 ngan sach thoi gian phan giai + lien lac (seam gia + dong ho gia, khong ngu that)' {
    It 'ham that Test-JoinDomainReachable: dung ngan sach, khong goi seam khi het gio, toi da 4 dia chi, dung o dia chi thong dau tien' {
        $v = Get-ReachableViolations -Impl { param($A) Test-JoinDomainReachable @A }
        @($v).Count | Should -Be 0 -Because ($v -join '; ')
    }
    It 'mau dung tham chieu trong test cung sach vi pham (bo kiem khong qua gat)' {
        $v = Get-ReachableViolations -Impl { param($A) Invoke-RefReachable -A $A }
        @($v).Count | Should -Be 0 -Because ($v -join '; ')
    }
    It 'mau co loi <Fault> bi bo kiem bat (<Tag>)' -ForEach @(
        @{ Fault = 'Fixed2500'; Tag = 'R1'; Re = 'xin 2500 ms' }       # seam co dinh 2500 ms
        @{ Fault = 'IgnoreTimeoutSec'; Tag = 'R2'; Re = 'vuot ngan sach|bi xin' }
        @{ Fault = 'NotShrinking'; Tag = 'R2'; Re = 'khong giam dan' }
        @{ Fault = 'NoBudgetCheck'; Tag = 'R3'; Re = 'chi con 0 ms' }
        @{ Fault = 'NoCap4'; Tag = 'R5'; Re = 'goi TCP 6 lan' }
        @{ Fault = 'NoStopOnSuccess'; Tag = 'R4'; Re = 'goi TCP 3 lan' }
        @{ Fault = 'ResolveThrowCrash'; Tag = 'R6'; Re = 'nem loi: DNS loi gia' }
        @{ Fault = 'TcpThrowCrash'; Tag = 'R7'; Re = 'nem loi: TCP loi gia' }
    ) {
        $script:MutFault = $Fault
        $v = Get-ReachableViolations -Impl { param($A) Invoke-RefReachable -A $A -Fault $script:MutFault }
        @($v | Where-Object { $_ -like "$Tag*" -and $_ -match $Re }).Count | Should -BeGreaterThan 0 -Because "mau '$Fault' phai bi bat o kich ban $Tag voi ly do khop /$Re/; vi pham: $($v -join '; ')"
        @($v | Where-Object { $_ -match 'is not recognized|CommandNotFoundException' }).Count | Should -Be 0 -Because "mau '$Fault' khong duoc bi bat vi bo kiem goi ham khong ton tai: $($v -join '; ')"
    }
    It 'luong Join: phan giai an het 15 giay tren dong ho gia -> Unreachable, khong hoi xac nhan, khong join, khong khoi dong lai, khong xin seam qua 15 giay' {
        Set-BaselineMocks
        $clk = New-FakeClock; $t0 = $clk.T
        $asked = New-Object System.Collections.Generic.List[double]
        $seams = @{
            Now     = { $clk.T }.GetNewClosure()
            Resolve = { param($Domain, $TimeoutMs) $asked.Add([double]$TimeoutMs); $clk.T = $clk.T.AddMilliseconds([double]$TimeoutMs); @('203.0.113.10') }.GetNewClosure()
            Tcp     = { param($Target, $Port, $TimeoutMs) $asked.Add([double]$TimeoutMs); $true }.GetNewClosure()
        }
        $global:JdConfirmTexts = New-Object System.Collections.Generic.List[string]
        $cred = New-TestCred 'CORP\admin1' 'x'
        $r = Invoke-JoinDomainFlow -Domain 'corp.example.local' -Credential $cred -IsAdministrator $true -ConfirmCallback { param($t) $global:JdConfirmTexts.Add($t); $true } -Log { param($l, $m) } -Seams $seams
        $r.Outcome | Should -Be 'Unreachable'
        $r.Message | Should -Match 'không thấy máy chủ domain'
        $r.ShouldRestart | Should -BeFalse
        $asked.Count | Should -Be 1
        $asked[0] | Should -BeLessOrEqual 15000
        ($clk.T - $t0).TotalMilliseconds | Should -BeLessOrEqual 15000
        $global:JdConfirmTexts.Count | Should -Be 0
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Restart-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
    It 'luong Join: phan giai/TCP nhanh tren dong ho gia -> vao toi buoc xac nhan va join (ngan sach khong chan duong thanh cong)' {
        Set-BaselineMocks
        $clk = New-FakeClock
        $seams = @{
            Now     = { $clk.T }.GetNewClosure()
            Resolve = { param($Domain, $TimeoutMs) $clk.T = $clk.T.AddMilliseconds(30); @('203.0.113.10') }.GetNewClosure()
            Tcp     = { param($Target, $Port, $TimeoutMs) $clk.T = $clk.T.AddMilliseconds(30); $true }.GetNewClosure()
        }
        $cred = New-TestCred 'CORP\admin1' 'x'
        $r = Invoke-JoinDomainFlow -Domain 'corp.example.local' -Credential $cred -IsAdministrator $true -ConfirmCallback { param($t) $true } -Log { param($l, $m) } -Seams $seams
        $r.Outcome | Should -Be 'Joined'
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 1 -Exactly
    }
}

Describe 'TC-8 hop xac nhan: dac ta hop thoai + doi ket qua nut bam (ham thuan)' {
    It 'Get-JoinDomainConfirmSpec: giu nguyen noi dung, hai nut OK/Huy, nut mac dinh la nut thu 2 (Huy), co tieu de' {
        $sp = Get-JoinDomainConfirmSpec -Text 'Hãy lưu việc. Máy sẽ khởi động lại.'
        $sp.Text | Should -Be 'Hãy lưu việc. Máy sẽ khởi động lại.'
        $sp.Buttons | Should -Be 'OKCancel'
        $sp.DefaultButton | Should -Be 'Button2'
        [string]$sp.Title | Should -Not -BeNullOrEmpty
    }
    It 'ConvertTo-JoinDomainConfirmAnswer: chi "OK" la true; Cancel/No/Yes/None/null/so/doi tuong la false: <Case>' -ForEach @(
        @{ Case = 'OK'; In = 'OK'; Want = $true }, @{ Case = 'Cancel'; In = 'Cancel'; Want = $false }, @{ Case = 'No'; In = 'No'; Want = $false },
        @{ Case = 'Yes'; In = 'Yes'; Want = $false }, @{ Case = 'None'; In = 'None'; Want = $false }, @{ Case = 'Abort'; In = 'Abort'; Want = $false },
        @{ Case = 'null'; In = $null; Want = $false }, @{ Case = 'so 1'; In = 1; Want = $false }, @{ Case = 'chuoi ok thuong'; In = 'ok'; Want = $false },
        @{ Case = 'doi tuong'; In = ([pscustomobject]@{ A = 1 }); Want = $false }
    ) {
        $r = ConvertTo-JoinDomainConfirmAnswer -DialogResult $In
        $r | Should -BeOfType ([bool])
        $r | Should -Be $Want
    }
    It 'Set-JoinDomainConfirmAnswer dat dap an len co cua job; Wait-JoinDomainConfirm doc dung (true/false), chi true khi dap an la true' {
        $job = [pscustomobject]@{ Flag = [hashtable]::Synchronized(@{ ConfirmAnswer = $null; Abort = $false }) }
        Set-JoinDomainConfirmAnswer -Job $job -Answer $true
        Wait-JoinDomainConfirm -Flag $job.Flag -TimeoutSec 5 | Should -BeTrue
        $job2 = [pscustomobject]@{ Flag = [hashtable]::Synchronized(@{ ConfirmAnswer = $null; Abort = $false }) }
        Set-JoinDomainConfirmAnswer -Job $job2 -Answer $false
        Wait-JoinDomainConfirm -Flag $job2.Flag -TimeoutSec 5 | Should -BeFalse
        $job3 = [pscustomobject]@{ Flag = [hashtable]::Synchronized(@{ ConfirmAnswer = $null; Abort = $false }) }
        Set-JoinDomainConfirmAnswer -Job $job3 -Answer 'Yes'
        Wait-JoinDomainConfirm -Flag $job3.Flag -TimeoutSec 5 | Should -BeFalse
    }
}

Describe 'TC-2/TC-7/TC-8/TC-11 bam nut Join: Invoke-JoinDomainClick (seam ClearInputs + StartJob)' {
    It 'ham that: hop le -> xoa o roi moi tao job, job nhan PSCredential dung; sai dau vao/dang ban -> khong xoa, khong job; StartJob loi -> bao khong lo bi mat' {
        $v = Get-ClickViolations -Impl { param($A) Invoke-JoinDomainClick @A } -ErrFn { param($D, $A, $P) Get-JoinDomainInputErrors -Domain $D -Account $A -Password $P }
        @($v).Count | Should -Be 0 -Because ($v -join '; ')
    }
    It 'mau dung tham chieu trong test cung sach vi pham (bo kiem khong qua gat)' {
        $v = Get-ClickViolations -Impl { param($A) Invoke-RefClick -A $A }
        @($v).Count | Should -Be 0 -Because ($v -join '; ')
    }
    It 'mau co loi <Fault> bi bo kiem bat (<Tag>) — <Why>' -ForEach @(
        @{ Fault = 'ReturnBlocksStart'; Tag = 'C1'; Re = 'thu tu goi seam'; Why = 'TC-7: return chan duong Start' }
        @{ Fault = 'IgnoreCountdownBusy'; Tag = 'C5'; Re = 'Action ''Start'', can ''Ignore'''; Why = 'TC-11: bo ket qua Test-JoinDomainBusy (dem nguoc khong khoa)' }
        @{ Fault = 'StaleLock'; Tag = 'C1'; Re = 'Lock\.JoinEnabled'; Why = 'TC-11: trang thai khoa tinh truoc/bi cu sau khi doi trang thai' }
        @{ Fault = 'ClearAfterStart'; Tag = 'C1'; Re = '''start,clear'''; Why = 'xoa o sau khi tao job' }
        @{ Fault = 'NoClear'; Tag = 'C1'; Re = '''start'', can ''clear,start'''; Why = 'khong xoa o' }
        @{ Fault = 'ClearOnErrors'; Tag = 'C3'; Re = '''clear'', can '''''; Why = 'xoa o khi loi dau vao' }
        @{ Fault = 'StartThrowPropagates'; Tag = 'C7'; Re = 'nem loi: khong tao duoc job'; Why = 'StartJob loi lam sap handler' }
        @{ Fault = 'StartMessageEchoesSecret'; Tag = 'C7'; Re = 'chua bi mat'; Why = 'thong bao loi lo bi mat' }
        @{ Fault = 'IgnoreBusyEntirely'; Tag = 'C4'; Re = 'Action ''Start'', can ''Ignore'''; Why = 'bam lap luc dang join van tao job' }
    ) {
        $script:MutFault = $Fault
        $v = Get-ClickViolations -Impl { param($A) Invoke-RefClick -A $A -Fault $script:MutFault }
        @($v | Where-Object { $_ -like "$Tag*" -and $_ -match $Re }).Count | Should -BeGreaterThan 0 -Because "mau '$Fault' phai bi bat o kich ban $Tag voi ly do khop /$Re/; vi pham: $($v -join '; ')"
        @($v | Where-Object { $_ -match 'is not recognized|CommandNotFoundException' }).Count | Should -Be 0 -Because "mau '$Fault' khong duoc bi bat vi bo kiem goi ham khong ton tai: $($v -join '; ')"
    }
    It 'New-JoinDomainSession: phien moi ranh (khong job, khong dem nguoc) va moi phien la doi tuong rieng' {
        $a = New-JoinDomainSession; $b = New-JoinDomainSession
        $a.Job | Should -BeNullOrEmpty
        $a.CountdownActive | Should -Not -BeTrue
        $a.CountdownActive = $true
        $b.CountdownActive | Should -Not -BeTrue
    }
}

Describe 'TC-11 trang thai khoa (Get-JoinDomainLock) + khoang cach cap nhat giao dien' {
    It 'bang chan ly: Job=<Job> Dem nguoc=<Cd> Office=<Off> -> Busy=<Busy> Join=<Join> NutOffice=<OffEn> Dong=<Close> HuyKDL=<Cancel>' -ForEach @(
        @{ Job = $false; Cd = $false; Off = $false; Busy = $false; Join = $true; OffEn = $true; Close = $true; Cancel = $false }
        @{ Job = $true; Cd = $false; Off = $false; Busy = $true; Join = $false; OffEn = $false; Close = $false; Cancel = $false }
        @{ Job = $false; Cd = $true; Off = $false; Busy = $true; Join = $false; OffEn = $false; Close = $false; Cancel = $true }
        @{ Job = $true; Cd = $true; Off = $false; Busy = $true; Join = $false; OffEn = $false; Close = $false; Cancel = $true }
        @{ Job = $false; Cd = $false; Off = $true; Busy = $false; Join = $false; OffEn = $true; Close = $true; Cancel = $false }
        @{ Job = $true; Cd = $false; Off = $true; Busy = $true; Join = $false; OffEn = $false; Close = $false; Cancel = $false }
    ) {
        $s = New-JoinDomainSession
        if ($Job) { $s.Job = [pscustomobject]@{ Id = 'j' } }
        $s.CountdownActive = $Cd
        $l = Get-JoinDomainLock -Session $s -OfficeRunning $Off
        $l.Busy | Should -Be $Busy
        $l.JoinEnabled | Should -Be $Join
        $l.OfficeStartEnabled | Should -Be $OffEn
        $l.CanClose | Should -Be $Close
        $l.ShowCancelRestart | Should -Be $Cancel
    }
    It 'Get-JoinDomainTickIntervalMs: so nguyen duong, <= 2000 (giao dien cap nhat it nhat moi 2 giay)' {
        $ms = Get-JoinDomainTickIntervalMs
        $ms | Should -BeOfType ([int])
        $ms | Should -BeGreaterThan 0
        $ms | Should -BeLessOrEqual 2000
    }
}

Describe 'TC-8/TC-9/TC-11 vong doi phien: job -> (xac nhan) -> ket qua -> dem nguoc 15 giay -> khoi dong lai / huy (Step-JoinDomainSession, dong ho gia)' {
    BeforeAll {
        $script:RealImpl = @{
            Step = { param($A) Step-JoinDomainSession @A }
            Stop = { param($A) Stop-JoinDomainCountdown @A }
        }
    }
    It 'ham that: khoa lien tuc tu luc job chay den het dem nguoc; khoi dong lai dung 1 lan o giay 15; that bai/huy khong khoi dong lai; huy dem nguoc; job hong; Close loi; xac nhan' {
        $v = Get-LifecycleViolations -Impl $script:RealImpl
        @($v).Count | Should -Be 0 -Because ($v -join '; ')
    }
    It 'mau dung tham chieu trong test cung sach vi pham (bo kiem khong qua gat)' {
        $impl = @{ Step = { param($A) Invoke-RefStep -A $A }; Stop = { param($A) Invoke-RefStop -A $A } }
        $v = Get-LifecycleViolations -Impl $impl
        @($v).Count | Should -Be 0 -Because ($v -join '; ')
    }
    It 'mau co loi <Fault> bi bo kiem bat (<Tag>) — <Why>' -ForEach @(
        @{ Fault = 'NoCountdownOnDone'; Tag = 'L2'; Re = 'dem nguoc phai bat NGAY'; Why = 'TC-11: ho giua job xong va dem nguoc (nut mo luc do)' }
        @{ Fault = 'StaleLock'; Tag = 'L3'; Re = 'Lock \(Join=False'; Why = 'TC-11: trang thai khoa tinh truoc khi doi trang thai (Update sau return) -> nhip het dem nguoc con khoa' }
        @{ Fault = 'RestartOnFailure'; Tag = 'L5'; Re = 'khoi dong lai 1 lan o nhanh'; Why = 'TC-9: join that bai van khoi dong lai' }
        @{ Fault = 'EarlyRestart'; Tag = 'L3'; Re = 'truoc 15 giay'; Why = 'TC-9: khoi dong lai truoc 15 giay' }
        @{ Fault = 'RepeatRestart'; Tag = 'L3'; Re = 'lap lai'; Why = 'TC-9: khoi dong lai lap lai' }
        @{ Fault = 'CloseThrowPropagates'; Tag = 'L9'; Re = 'nem loi: close loi'; Why = 'Close loi lam sap nhip Timer' }
        @{ Fault = 'ConfirmDefaultYes'; Tag = 'L10'; Re = 'dap an chuyen cho job'; Why = 'TC-8: tra loi khac OK van la dong y' }
        @{ Fault = 'EchoErrorMessage'; Tag = 'L8'; Re = 'in nguyen van loi nen'; Why = 'TC-10: in nguyen van loi nen (co the chua bi mat)' }
    ) {
        $script:StepFault = $Fault
        $impl = @{ Step = { param($A) Invoke-RefStep -A $A -Fault $script:StepFault }; Stop = { param($A) Invoke-RefStop -A $A } }
        $v = Get-LifecycleViolations -Impl $impl
        @($v | Where-Object { $_ -like "$Tag*" -and $_ -match $Re }).Count | Should -BeGreaterThan 0 -Because "mau '$Fault' phai bi bat o kich ban $Tag voi ly do khop /$Re/; vi pham: $($v -join '; ')"
        @($v | Where-Object { $_ -match 'is not recognized|CommandNotFoundException' }).Count | Should -Be 0 -Because "mau '$Fault' khong duoc bi bat vi bo kiem goi ham khong ton tai: $($v -join '; ')"
    }
    It 'mau co loi StopNoop (nut Huy khoi dong lai khong dung dem nguoc) bi bat (L7)' {
        $impl = @{ Step = { param($A) Invoke-RefStep -A $A }; Stop = { param($A) Invoke-RefStop -A $A -Fault 'StopNoop' } }
        $v = Get-LifecycleViolations -Impl $impl
        @($v | Where-Object { $_ -like 'L7*' -and $_ -match 'dem nguoc van con' }).Count | Should -BeGreaterThan 0 -Because ($v -join '; ')
        @($v | Where-Object { $_ -match 'is not recognized|CommandNotFoundException' }).Count | Should -Be 0 -Because ($v -join '; ')
    }
    It 'Invoke-JoinDomainRestart -Restart: dung seam duoc truyen (khong goi Restart-JoinDomainComputer that), thanh cong -> Success, that bai -> thong bao thu cong, khong nem loi' {
        Set-BaselineMocks
        $calls = New-Object System.Collections.Generic.List[string]
        $ok = Invoke-JoinDomainRestart -Restart { $calls.Add('r') }.GetNewClosure()
        $ok.Success | Should -BeTrue
        $bad = Invoke-JoinDomainRestart -Restart { throw 'Access denied' }
        $bad.Success | Should -BeFalse
        $bad.Message | Should -Match 'đã vào domain nhưng chưa khởi động lại được, hãy khởi động lại thủ công'
        $calls.Count | Should -Be 1
        Should -Invoke Restart-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
}

Describe 'TC-10 (tu dong, gia lap) mau thu (canary) mat khau/tai khoan di qua ca chuoi Click -> job -> Step khong lot ra bat ky chuoi nguoi dung thay/log/hop xac nhan/clipboard/file/tien trinh con' {
    BeforeAll {
        $script:pw = 'Pw-' + [guid]::NewGuid().ToString('N')
        $script:user = 'u' + [guid]::NewGuid().ToString('N').Substring(0, 10)
        $script:acct = 'CNRY' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '\' + $script:user
        $script:sandbox = Join-Path ([IO.Path]::GetTempPath()) ('hom448-sbx-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:sandbox | Out-Null
        $script:saved = @{}
        foreach ($k in 'TEMP', 'TMP', 'TMPDIR', 'HOME', 'ProgramData', 'LOCALAPPDATA', 'APPDATA') { $script:saved[$k] = [Environment]::GetEnvironmentVariable($k) }
        foreach ($k in 'TEMP', 'TMP', 'TMPDIR', 'HOME', 'ProgramData', 'LOCALAPPDATA', 'APPDATA') { [Environment]::SetEnvironmentVariable($k, $script:sandbox) }
        $global:JdClip = New-Object System.Collections.Generic.List[string]
        function global:Set-Clipboard { param([Parameter(ValueFromPipeline)]$Value) process { $global:JdClip.Add([string]$Value) } }
        function global:clip { param([Parameter(ValueFromPipeline)]$Value) process { $global:JdClip.Add([string]$Value) } }
    }
    AfterAll {
        foreach ($k in $script:saved.Keys) { [Environment]::SetEnvironmentVariable($k, $script:saved[$k]) }
        Remove-Item -LiteralPath $script:sandbox -Recurse -Force -ErrorAction SilentlyContinue
        Remove-Item Function:\Set-Clipboard, Function:\clip -ErrorAction SilentlyContinue
        Remove-Variable -Name JdClip -Scope Global -ErrorAction SilentlyContinue
    }
    BeforeEach { Set-BaselineMocks }

    It 'E2E nhanh <Branch>: moi chuoi (thong bao Click, log, Status, hop xac nhan, loi) khong chua mat khau/tai khoan; ket cuc dung (join <Join> lan, khoi dong lai <Restart> lan, nut cuoi <EndJoin>)' -ForEach @(
        @{ Branch = 'thanh cong'; Answer = 'OK'; Setup = 'ok'; Join = 1; Restart = 1; EndJoin = 'mo' }
        @{ Branch = 'huy o hop xac nhan'; Answer = 'Cancel'; Setup = 'ok'; Join = 0; Restart = 0; EndJoin = 'mo' }
        @{ Branch = 'sai mat khau (Windows tra loi chua bi mat)'; Answer = 'OK'; Setup = 'fail'; Join = 1; Restart = 0; EndJoin = 'mo' }
        @{ Branch = 'khong thay domain'; Answer = 'OK'; Setup = 'nodns'; Join = 0; Restart = 0; EndJoin = 'mo' }
        @{ Branch = 'da o domain'; Answer = 'OK'; Setup = 'indomain'; Join = 0; Restart = 0; EndJoin = 'mo' }
    ) {
        $pw = $script:pw; $acct = $script:acct; $user = $script:user
        switch ($Setup) {
            'fail' { Mock Add-JoinDomainComputer -ModuleName $script:M { throw "Logon failure: $($Credential.UserName) / $($Credential.GetNetworkCredential().Password)" } }
            'nodns' { Mock Resolve-JoinDomainTarget -ModuleName $script:M { @() } }
            'indomain' { Mock Get-JoinDomainMachineState -ModuleName $script:M { [pscustomobject]@{ PartOfDomain = $true; Domain = 'corp.local' } } }
        }
        $clk = New-FakeClock
        $rig = New-StepRig
        $rig.ConfirmReturn = $Answer
        $seen = New-Object System.Collections.Generic.List[string]
        $answerNow = ($Answer -eq 'OK')
        $clear = New-Object System.Collections.Generic.List[string]
        $sink = { param($Level, $Message) $rig.Queue.Add([pscustomobject]@{ Level = [string]$Level; Message = [string]$Message }) }.GetNewClosure()
        $confirm = { param($Text) $rig.Queue.Add([pscustomobject]@{ Level = 'Confirm'; Message = [string]$Text }); $answerNow }.GetNewClosure()
        $startJob = {
            param($Domain, $Credential, $IsAdministrator)
            $res = Invoke-JoinDomainFlow -Domain $Domain -Credential $Credential -IsAdministrator $IsAdministrator -ConfirmCallback $confirm -Log $sink
            $rig.Result = $res; $rig.Done = $true
            $rig.Job
        }.GetNewClosure()
        $seams = @{ ClearInputs = { $clear.Add('clear') }.GetNewClosure(); StartJob = $startJob }
        $s = New-JoinDomainSession
        $click = Invoke-JoinDomainClick -Session $s -Domain 'corp.example.local' -Account $acct -Password $pw -OfficeRunning $false -IsAdministrator $true -Seams $seams
        $click.Action | Should -Be 'Start'
        $clear.Count | Should -Be 1
        $seen.Add([string]$click.Message)
        $lockSamples = New-Object System.Collections.Generic.List[bool]
        $endLock = $null; $stepsAfterDone = 0
        for ($i = 0; $i -lt 40; $i++) {
            $r = Step-JoinDomainSession -Session $s -OfficeRunning $false -Seams $rig.Seams
            foreach ($l in @($r.Log)) { $seen.Add([string]$l) }
            $seen.Add([string]$r.Status)
            if ($r.Restart) { $seen.Add([string]$r.Restart.Message) }
            $lockSamples.Add([bool]$r.Lock.JoinEnabled)
            $endLock = $r.Lock
            Move-Clock $rig 1
        }
        foreach ($t in $rig.ConfirmSpecs) { $seen.Add([string]$t.Text) }
        $all = $seen -join "`n"
        $all | Should -Not -Match ([regex]::Escape($pw))
        $all | Should -Not -Match ([regex]::Escape($acct))
        $all | Should -Not -Match ([regex]::Escape($user))
        ($global:JdClip -join "`n") | Should -Not -Match ([regex]::Escape($pw))
        ($global:JdClip -join "`n") | Should -Not -Match ([regex]::Escape($user))
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times $Join -Exactly
        Should -Invoke Start-Process -ModuleName $script:M -Times 0 -Exactly
        $rig.Restarts | Should -Be $Restart
        $endLock.JoinEnabled | Should -BeTrue
        $endLock.OfficeStartEnabled | Should -BeTrue
        # khoa lien tuc: khong co nhip nao mo nut Join truoc khi ca job lan dem nguoc ket thuc
        $firstOpen = [Array]::IndexOf($lockSamples.ToArray(), $true)
        $firstOpen | Should -BeGreaterOrEqual 0
        @($lockSamples.GetRange($firstOpen, $lockSamples.Count - $firstOpen) | Where-Object { $_ -eq $false }).Count | Should -Be 0 -Because 'da mo nut thi khong duoc khoa lai (khong co khoa/mo chap chon)'
        if ($Restart -eq 1) { $firstOpen | Should -BeGreaterOrEqual 15 -Because 'nut Join chi mo lai sau khi het dem nguoc 15 giay' }
    }
    It 'Add-JoinDomainComputer goi Add-Computer dung 1 lan, chi voi -DomainName, -Credential (PSCredential), -Force, -ErrorAction; khong -Restart/-NewName/-OUPath/-UnsecuredJoin/-LocalCredential' {
        $global:JdAdd = New-Object System.Collections.Generic.List[object]
        function global:Add-Computer { $global:JdAdd.Add(@($args)) }
        try {
            $cred = New-TestCred -User $script:acct -Pw $script:pw
            Add-JoinDomainComputer -Domain 'corp.example.local' -Credential $cred
        }
        finally { Remove-Item Function:\Add-Computer -ErrorAction SilentlyContinue }
        $global:JdAdd.Count | Should -Be 1
        $a = @($global:JdAdd[0])
        $names = @($a | Where-Object { $_ -is [string] -and $_ -match '^-' } | ForEach-Object { $_.TrimStart('-').TrimEnd(':') })
        $names | Should -Contain 'DomainName'
        $names | Should -Contain 'Credential'
        foreach ($n in $names) { $n | Should -BeIn @('DomainName', 'Credential', 'Force', 'ErrorAction') }
        @($a | Where-Object { $_ -is [pscredential] }).Count | Should -Be 1
        ($a | Where-Object { $_ -is [string] }) -contains 'corp.example.local' | Should -BeTrue
        (@($a | Where-Object { $_ -is [string] }) -join ' ') | Should -Not -Match ([regex]::Escape($script:pw))
    }
    It 'Restart-JoinDomainComputer goi Restart-Computer dung 1 lan chi voi -Force (+ -ErrorAction); Get-JoinDomainMachineState doc Win32_ComputerSystem' {
        $global:JdRestartCalls = New-Object System.Collections.Generic.List[object]
        $global:JdCim = New-Object System.Collections.Generic.List[object]
        function global:Restart-Computer { $global:JdRestartCalls.Add(@($args)) }
        function global:Get-CimInstance { $global:JdCim.Add(@($args)); [pscustomobject]@{ PartOfDomain = $true; Domain = 'corp.local' } }
        try {
            Restart-JoinDomainComputer
            $st = Get-JoinDomainMachineState
        }
        finally { Remove-Item Function:\Restart-Computer, Function:\Get-CimInstance -ErrorAction SilentlyContinue }
        $global:JdRestartCalls.Count | Should -Be 1
        $rn = @(@($global:JdRestartCalls[0]) | Where-Object { $_ -is [string] -and $_ -match '^-' } | ForEach-Object { $_.TrimStart('-').TrimEnd(':') })
        $rn | Should -Contain 'Force'
        foreach ($n in $rn) { $n | Should -BeIn @('Force', 'ErrorAction') }
        $st.PartOfDomain | Should -BeTrue
        $st.Domain | Should -Be 'corp.local'
        (@($global:JdCim[0]) -join ' ') | Should -Match 'Win32_ComputerSystem'
    }
}

Describe 'TC-11 Start-JoinDomainJob chay nen (khong chan giao dien) va tra ket qua qua ham job cua GuiLogic' {
    It 'nhanh khong admin: Start-JoinDomainJob tra ve ngay (<2 giay), ket qua NotAdmin, log hang doi khong co bi mat, khong co tien trinh con nao mang mat khau' {
        $pw = 'Pw-' + [guid]::NewGuid().ToString('N'); $acct = 'CORP\u' + [guid]::NewGuid().ToString('N').Substring(0, 8)
        $cred = New-TestCred -User $acct -Pw $pw
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $job = Start-JoinDomainJob -ModulePath $script:ModulePath -Domain 'corp.example.local' -Credential $cred -IsAdministrator $false
        $sw.Stop()
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 2 -Because 'Start-JoinDomainJob khong duoc chay dong bo'
        $deadline = [DateTime]::UtcNow.AddSeconds(30)
        while (-not (Test-GuiJobCompleted -Job $job) -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 100 }
        Test-GuiJobCompleted -Job $job | Should -BeTrue
        $msgs = @(Get-GuiJobMessages -Job $job)
        $res = Receive-GuiJobResult -Job $job
        Close-GuiJob -Job $job
        $res.ErrorMessage | Should -BeNullOrEmpty
        $res.Result.Outcome | Should -Be 'NotAdmin'
        (($msgs | ForEach-Object { $_.Message }) -join "`n") | Should -Not -Match ([regex]::Escape($pw))
        ([string]$res.Result.Message) | Should -Not -Match ([regex]::Escape($pw))
        ([string]$res.Result.Message) | Should -Not -Match ([regex]::Escape($acct))
    }
    It 'job co ham xac nhan: Start-JoinDomainJob dat co Flag co ConfirmAnswer/Abort de GUI tra loi qua Set-JoinDomainConfirmAnswer' {
        $cred = New-TestCred -User 'CORP\x' -Pw 'x'
        $job = Start-JoinDomainJob -ModulePath $script:ModulePath -Domain 'corp.example.local' -Credential $cred -IsAdministrator $false
        try {
            $job.Flag | Should -Not -BeNullOrEmpty
            $job.Flag.ContainsKey('ConfirmAnswer') | Should -BeTrue
            $job.Flag.ContainsKey('Abort') | Should -BeTrue
        }
        finally {
            $deadline = [DateTime]::UtcNow.AddSeconds(30)
            while (-not (Test-GuiJobCompleted -Job $job) -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 100 }
            $null = Receive-GuiJobResult -Job $job
            Close-GuiJob -Job $job
        }
    }
}
