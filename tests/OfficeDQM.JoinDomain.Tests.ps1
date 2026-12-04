# Test khoa cho HOM-445 (tab Join Domain). Ten Describe = TC-n trong docs/specs/HOM-445.md.
BeforeAll {
    $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    $script:GuiDir = Join-Path $script:Root 'Gui'
    $script:ModulePath = Join-Path $script:GuiDir 'OfficeDQM.JoinDomain.psm1'
    $script:LogicPath = Join-Path $script:GuiDir 'OfficeDQM.GuiLogic.psm1'
    $script:GuiPath = Join-Path $script:GuiDir 'OfficeDQM-Gui.ps1'
    $script:M = 'OfficeDQM.JoinDomain'
    if (Test-Path -LiteralPath $script:LogicPath) { Import-Module $script:LogicPath -Force }
    if (Test-Path -LiteralPath $script:ModulePath) { Import-Module $script:ModulePath -Force }

    # PSCredential tu chuoi (khong dung -AsPlainText): dung trong test.
    function New-TestCred {
        param([string]$User, [string]$Pw)
        $ss = New-Object System.Security.SecureString
        foreach ($ch in $Pw.ToCharArray()) { $ss.AppendChar($ch) }
        $ss.MakeReadOnly()
        New-Object System.Management.Automation.PSCredential($User, $ss)
    }
    # Chay luong Join voi ham gia; ghi log + noi dung hop xac nhan vao bien global (mock chay trong pham vi mo-dun).
    function Invoke-TestFlow {
        param(
            [string]$Domain = 'corp.example.local', [string]$Account = 'CORP\admin1', [string]$Pw = 'P@ss-word-1',
            [bool]$IsAdmin = $true, $ConfirmAnswer = $true
        )
        $global:JdLog = New-Object System.Collections.Generic.List[string]
        $global:JdConfirmTexts = New-Object System.Collections.Generic.List[string]
        $global:JdAnswer = $ConfirmAnswer
        $cred = New-TestCred -User $Account -Pw $Pw
        $confirm = { param($Text) $global:JdConfirmTexts.Add([string]$Text); $global:JdAnswer }
        $sink = { param($Level, $Message) $global:JdLog.Add("[$Level] $Message") }
        Invoke-JoinDomainFlow -Domain $Domain -Credential $cred -IsAdministrator $IsAdmin -ConfirmCallback $confirm -Log $sink
    }
    # Mock co ban: may o workgroup, domain phan giai duoc, TCP 389 thong, Add-Computer thanh cong.
    function Set-BaselineMocks {
        Mock Get-JoinDomainMachineState -ModuleName $script:M { [pscustomobject]@{ PartOfDomain = $false; Domain = 'WORKGROUP' } }
        Mock Resolve-JoinDomainTarget -ModuleName $script:M { @('203.0.113.10') }
        Mock Test-JoinDomainTcpPort -ModuleName $script:M { $true }
        Mock Add-JoinDomainComputer -ModuleName $script:M { }
        Mock Restart-JoinDomainComputer -ModuleName $script:M { }
        Mock Start-Process -ModuleName $script:M { }
    }
    function Get-FileAst {
        param([string]$Path)
        $errs = $null; $tok = $null
        [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tok, [ref]$errs)
    }
    # Van ban trong khoi '#region Join Domain' ... '#endregion' cua GUI (de kiem cau truc, khong chay WinForms tren Linux).
    function Get-JoinRegionText {
        $t = Get-Content -LiteralPath $script:GuiPath -Raw -Encoding UTF8
        $m = [regex]::Match($t, '(?ms)^\s*#region Join Domain[^\r\n]*\r?\n(?<body>.*?)^\s*#endregion')
        if ($m.Success) { $m.Groups['body'].Value } else { '' }
    }
    function Get-VarBase { param($Ast) ($Ast.VariablePath.UserPath -replace '^(?i:script|global|local):', '') }
    function Get-NormalizedHash {
        param([string]$Path)
        $t = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) -replace "`r", ''
        $sha = [Security.Cryptography.SHA256]::Create()
        try { ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($t))) -replace '-', '').ToLowerInvariant() } finally { $sha.Dispose() }
    }
}

AfterAll {
    foreach ($v in 'JdLog', 'JdConfirmTexts', 'JdAnswer', 'JdRec') { Remove-Variable -Name $v -Scope Global -ErrorAction SilentlyContinue }
}

Describe 'TC-1 doc domain.config.json: o domain dien san, khong crash' {
    BeforeEach {
        $script:dir = Join-Path ([IO.Path]::GetTempPath()) ('hom445-cfg-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:dir | Out-Null
    }
    AfterEach { Remove-Item -LiteralPath $script:dir -Recurse -Force -ErrorAction SilentlyContinue }

    It 'duong dan la domain.config.json canh Launch.cmd (thu muc goc tool), cung cach voi kms.config.json' {
        Get-JoinDomainConfigPath -ToolRoot $script:dir | Should -Be (Join-Path $script:dir 'domain.config.json')
        (Split-Path -Leaf (Get-GuiPackageConfigPath -ToolRoot $script:dir)) | Should -Be 'kms.config.json'
        (Split-Path -Parent (Get-JoinDomainConfigPath -ToolRoot $script:dir)) | Should -Be (Split-Path -Parent (Get-GuiPackageConfigPath -ToolRoot $script:dir))
    }
    It 'khong co file -> chuoi rong, khong loi' {
        { Get-JoinDomainDefault -ToolRoot $script:dir } | Should -Not -Throw
        Get-JoinDomainDefault -ToolRoot $script:dir | Should -Be ''
    }
    It 'file hop le {"JoinDomain":"corp.example.local"} -> corp.example.local' {
        Set-Content -LiteralPath (Join-Path $script:dir 'domain.config.json') -Value '{ "JoinDomain": "corp.example.local" }' -Encoding UTF8
        Get-JoinDomainDefault -ToolRoot $script:dir | Should -Be 'corp.example.local'
    }
    It 'doc duoc file co BOM UTF-8 + CRLF' {
        $bytes = [byte[]](0xEF, 0xBB, 0xBF) + [Text.Encoding]::UTF8.GetBytes("{`r`n  `"JoinDomain`": `"corp.example.local`"`r`n}`r`n")
        [IO.File]::WriteAllBytes((Join-Path $script:dir 'domain.config.json'), $bytes)
        Get-JoinDomainDefault -ToolRoot $script:dir | Should -Be 'corp.example.local'
    }
    It 'gia tri co khoang trang dau/cuoi duoc cat' {
        Set-Content -LiteralPath (Join-Path $script:dir 'domain.config.json') -Value '{ "JoinDomain": "  corp.local  " }' -Encoding UTF8
        Get-JoinDomainDefault -ToolRoot $script:dir | Should -Be 'corp.local'
    }
    It 'file hong/khoa sai kieu/ten khong hop le -> o trong, khong ep kieu, khong ne loi: <Name>' -ForEach @(
        @{ Name = 'JSON hong'; Json = '{ "JoinDomain": ' }
        @{ Name = 'rong'; Json = '' }
        @{ Name = 'goc la mang'; Json = '["corp.local"]' }
        @{ Name = 'goc la chuoi'; Json = '"corp.local"' }
        @{ Name = 'khoa la so'; Json = '{ "JoinDomain": 123 }' }
        @{ Name = 'khoa la true'; Json = '{ "JoinDomain": true }' }
        @{ Name = 'khoa la null'; Json = '{ "JoinDomain": null }' }
        @{ Name = 'khoa la mang'; Json = '{ "JoinDomain": ["corp.local"] }' }
        @{ Name = 'khoa la doi tuong'; Json = '{ "JoinDomain": { "a": "corp.local" } }' }
        @{ Name = 'thieu khoa'; Json = '{ "Other": "corp.local" }' }
        @{ Name = 'ten sai (khoang trang/ky tu la)'; Json = '{ "JoinDomain": "corp local!" }' }
        @{ Name = 'ten sai (dau cham cuoi)'; Json = '{ "JoinDomain": "corp.local." }' }
    ) {
        Set-Content -LiteralPath (Join-Path $script:dir 'domain.config.json') -Value $Json -Encoding UTF8
        { Get-JoinDomainDefault -ToolRoot $script:dir } | Should -Not -Throw
        Get-JoinDomainDefault -ToolRoot $script:dir | Should -Be ''
    }
    It 'domain.config.json la thu muc (khong phai file) -> o trong, khong ne loi' {
        New-Item -ItemType Directory -Path (Join-Path $script:dir 'domain.config.json') | Out-Null
        { Get-JoinDomainDefault -ToolRoot $script:dir } | Should -Not -Throw
        Get-JoinDomainDefault -ToolRoot $script:dir | Should -Be ''
    }
    It 'file co them khoa Account/Password -> chi lay JoinDomain (ham chi tra chuoi domain)' {
        Set-Content -LiteralPath (Join-Path $script:dir 'domain.config.json') -Value '{ "JoinDomain": "corp.local", "Account": "CORP\\x", "Password": "pw-should-not-be-read" }' -Encoding UTF8
        $r = Get-JoinDomainDefault -ToolRoot $script:dir
        $r | Should -BeOfType ([string])
        $r | Should -Be 'corp.local'
    }
    It 'GUI: o domain lay gia tri tu Get-JoinDomainDefault; o tai khoan/mat khau luon rong, mat khau hien dang cham; o domain sua duoc' {
        $ast = Get-FileAst -Path $script:GuiPath
        $assigns = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true))
        # bien nhan ket qua Get-JoinDomainDefault duoc gan vao $TxtJoinDomain.Text (truc tiep hoac qua bien trung gian)
        $defVars = @($assigns | Where-Object {
                $_.Left -is [System.Management.Automation.Language.VariableExpressionAst] -and
                @($_.Right.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-JoinDomainDefault' }, $true)).Count -ge 1
            } | ForEach-Object { Get-VarBase $_.Left })
        $direct = @($assigns | Where-Object {
                $_.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and "$($_.Left.Member)" -eq 'Text' -and
                $_.Left.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $_.Left.Expression) -eq 'TxtJoinDomain'
            })
        $direct.Count | Should -BeGreaterOrEqual 1
        $ok = @($direct | Where-Object {
                @($_.Right.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-JoinDomainDefault' }, $true)).Count -ge 1 -or
                @($_.Right.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $n) -in $defVars }, $true)).Count -ge 1
            })
        $ok.Count | Should -BeGreaterOrEqual 1 -Because 'o domain phai lay gia tri tu Get-JoinDomainDefault'
        # ToolRoot = thu muc cha cua Gui (cung noi voi kms.config.json)
        (Get-Content -LiteralPath $script:GuiPath -Raw -Encoding UTF8) | Should -Match 'Get-JoinDomainDefault\s+-ToolRoot\s+\(Split-Path\s+-Path\s+\$PSScriptRoot\s+-Parent\)'
        # tai khoan/mat khau: moi phep gan .Text (neu co) chi gan chuoi rong; mat khau hien dang cham
        foreach ($c in 'TxtJoinAccount', 'TxtJoinPassword') {
            $textAssigns = @($assigns | Where-Object {
                    $_.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and "$($_.Left.Member)" -eq 'Text' -and
                    $_.Left.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $_.Left.Expression) -eq $c
                })
            foreach ($a in $textAssigns) { $a.Right.Extent.Text | Should -Match "^(''|`"`")$" -Because "$c khong duoc dien san" }
        }
        $pw = @($assigns | Where-Object {
                $_.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and
                "$($_.Left.Member)" -in 'UseSystemPasswordChar', 'PasswordChar' -and
                $_.Left.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $_.Left.Expression) -eq 'TxtJoinPassword'
            })
        $pw.Count | Should -BeGreaterOrEqual 1
        $pw[0].Right.Extent.Text | Should -Not -Match '^(\$false|\$null|\x27\x27)$'
        $ro = @($assigns | Where-Object {
                $_.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and "$($_.Left.Member)" -in 'ReadOnly', 'Enabled' -and
                $_.Left.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $_.Left.Expression) -eq 'TxtJoinDomain' -and
                $_.Right.Extent.Text -match '^\$(true|false)$' -and (("$($_.Left.Member)" -eq 'ReadOnly' -and $_.Right.Extent.Text -eq '$true') -or ("$($_.Left.Member)" -eq 'Enabled' -and $_.Right.Extent.Text -eq '$false'))
            })
        $ro.Count | Should -Be 0 -Because 'o domain phai sua duoc'
    }
}

Describe 'TC-2 bo trong o nao thi bao dung o do' {
    It 'chi thieu mat khau -> dung mot loi "Chưa nhập mật khẩu"' {
        $e = @(Get-JoinDomainInputErrors -Domain 'corp.local' -Account 'CORP\admin1' -Password '')
        $e.Count | Should -Be 1
        $e[0] | Should -Match 'Chưa nhập mật khẩu'
    }
    It 'chi thieu tai khoan -> "Chưa nhập tài khoản"; chi thieu domain -> "Chưa nhập tên domain"' {
        $a = @(Get-JoinDomainInputErrors -Domain 'corp.local' -Account '' -Password 'x')
        $a.Count | Should -Be 1
        $a[0] | Should -Match 'Chưa nhập tài khoản'
        $d = @(Get-JoinDomainInputErrors -Domain '' -Account 'CORP\admin1' -Password 'x')
        $d.Count | Should -Be 1
        $d[0] | Should -Match 'Chưa nhập tên domain'
    }
    It 'chi khoang trang (hoac tab) cung la thieu: <Which>' -ForEach @(
        @{ Which = 'domain'; D = '   '; A = 'CORP\admin1'; P = 'x'; Msg = 'Chưa nhập tên domain' }
        @{ Which = 'tai khoan'; D = 'corp.local'; A = " `t "; P = 'x'; Msg = 'Chưa nhập tài khoản' }
        @{ Which = 'mat khau'; D = 'corp.local'; A = 'CORP\admin1'; P = "  `t "; Msg = 'Chưa nhập mật khẩu' }
        @{ Which = 'null'; D = 'corp.local'; A = 'CORP\admin1'; P = $null; Msg = 'Chưa nhập mật khẩu' }
    ) {
        $e = @(Get-JoinDomainInputErrors -Domain $D -Account $A -Password $P)
        $e.Count | Should -Be 1
        $e[0] | Should -Match $Msg
    }
    It 'thieu ca ba o -> ba loi, theo thu tu domain, tai khoan, mat khau' {
        $e = @(Get-JoinDomainInputErrors -Domain '' -Account '' -Password '')
        $e.Count | Should -Be 3
        $e[0] | Should -Match 'tên domain'
        $e[1] | Should -Match 'tài khoản'
        $e[2] | Should -Match 'mật khẩu'
    }
    It 'nhap du va dung dinh dang -> khong co loi; mat khau co khoang trang o giua/hai dau van hop le' {
        @(Get-JoinDomainInputErrors -Domain ' corp.example.local ' -Account 'CORP\admin1' -Password 'x').Count | Should -Be 0
        @(Get-JoinDomainInputErrors -Domain 'corp.local' -Account 'admin1@corp.local' -Password ' a b ').Count | Should -Be 0
    }
    It 'loi thieu o khong in lai tai khoan hay mat khau da nhap' {
        $pw = 'Pw-' + [guid]::NewGuid().ToString('N')
        $e = (@(Get-JoinDomainInputErrors -Domain '' -Account 'CORP\who' -Password $pw) -join '|')
        $e | Should -Not -Match ([regex]::Escape($pw))
        $e | Should -Not -Match 'who'
    }
}

Describe 'TC-3 ten domain hop le' {
    It 'hop le: <N>' -ForEach @(
        @{ N = 'corp.example.local' }, @{ N = 'CORP' }, @{ N = 'a-b.c1.local' }, @{ N = ' corp.local ' }, @{ N = "`tcorp.local`r`n" },
        @{ N = 'A.B.C.D.E' }, @{ N = 'x' }, @{ N = '1.2.3' }, @{ N = 'a1-b2-c3.example.local' },
        @{ N = ('a' * 63) + '.local' }
    ) { Test-JoinDomainName -Name $N | Should -BeTrue }
    It 'khong hop le: <Label>' -ForEach @(
        @{ Label = 'khoang trang + !'; N = 'corp local!' }, @{ Label = 'bat dau bang gach'; N = '-a.local' }, @{ Label = 'ket thuc bang gach'; N = 'a-.local' },
        @{ Label = 'hai dau cham'; N = 'a..local' }, @{ Label = 'dau cham cuoi'; N = 'corp.local.' }, @{ Label = 'dau cham dau'; N = '.corp.local' },
        @{ Label = 'gach duoi'; N = 'a_b.local' }, @{ Label = 'rong'; N = '' }, @{ Label = 'chi khoang trang'; N = '   ' }, @{ Label = 'null'; N = $null },
        @{ Label = 'khoang trang o giua'; N = 'corp .local' }, @{ Label = 'xuong dong o giua'; N = "corp`n.local" },
        @{ Label = 'ky tu ngoai ASCII'; N = 'cörp.local' }, @{ Label = 'tieng Viet'; N = 'công-ty.local' },
        @{ Label = 'ky tu dac biet'; N = 'corp.local;calc' }, @{ Label = 'gach cheo nguoc'; N = 'CORP\local' }, @{ Label = 'a@b'; N = 'a@corp.local' },
        @{ Label = 'nhan 64 ky tu'; N = ('a' * 64) + '.local' }, @{ Label = 'chi dau cham'; N = '.' }, @{ Label = 'chi gach'; N = '-' }
    ) { Test-JoinDomainName -Name $N | Should -BeFalse }
    It 'tong do dai toi da 253: 253 hop le, 254 khong' {
        $l63 = 'a' * 63
        $ok253 = "$l63.$l63.$l63." + ('b' * 61)           # 63+1+63+1+63+1+61 = 253
        $ok253.Length | Should -Be 253
        Test-JoinDomainName -Name $ok253 | Should -BeTrue
        $bad254 = "$l63.$l63.$l63." + ('b' * 62)
        $bad254.Length | Should -Be 254
        Test-JoinDomainName -Name $bad254 | Should -BeFalse
    }
    It 'khong phan biet hoa thuong' {
        Test-JoinDomainName -Name 'CoRp.ExAmPlE.LoCaL' | Should -BeTrue
    }
    It 'Get-JoinDomainInputErrors: ten domain sai -> bao loi ten domain, khong chay (con tai khoan/mat khau dung)' {
        $e = @(Get-JoinDomainInputErrors -Domain 'corp local!' -Account 'CORP\admin1' -Password 'x')
        $e.Count | Should -Be 1
        $e[0] | Should -Match 'domain'
    }
}

Describe 'TC-7 dinh dang tai khoan: chi DOMAIN\user va user@domain' {
    It 'hop le: <A>' -ForEach @(
        @{ A = 'CORP\admin1' }, @{ A = 'corp.example.local\admin1' }, @{ A = 'admin1@corp.example.local' }, @{ A = 'svc-join@corp.local' },
        @{ A = 'CORP\svc.join_1' }, @{ A = 'CORP\nguyễn.an' }, @{ A = 'a@b' }, @{ A = 'A\b' }, @{ A = 'admin@CORP' }, @{ A = 'CORP\a$' }
    ) { Test-JoinDomainAccount -Account $A | Should -BeTrue }
    It 'sai dinh dang: <Label>' -ForEach @(
        @{ Label = 'rong'; A = '' }, @{ Label = 'null'; A = $null }, @{ Label = 'chi khoang trang'; A = '   ' },
        @{ Label = 'dang tran (khong domain)'; A = 'admin' }, @{ Label = 'chi dau \'; A = '\' }, @{ Label = 'chi dau @'; A = '@' },
        @{ Label = 'thieu user (\)'; A = 'CORP\' }, @{ Label = 'thieu domain (\)'; A = '\admin' },
        @{ Label = 'thieu user (@)'; A = '@corp.local' }, @{ Label = 'thieu domain (@)'; A = 'admin@' },
        @{ Label = 'hai dau \ lien tiep'; A = 'CORP\\admin' }, @{ Label = 'hai dau \ cach nhau'; A = 'CORP\a\b' }, @{ Label = 'ba dau \'; A = 'A\B\C\D' },
        @{ Label = 'hai dau @'; A = 'a@b@corp.local' }, @{ Label = 'hai dau @ lien tiep'; A = 'a@@corp.local' },
        @{ Label = 'vua \ vua @ (\ truoc)'; A = 'CORP\admin@corp.local' }, @{ Label = 'vua \ vua @ (@ truoc)'; A = 'admin@corp.local\x' },
        @{ Label = 'khoang trang dau'; A = ' CORP\admin' }, @{ Label = 'khoang trang cuoi'; A = 'CORP\admin ' }, @{ Label = 'khoang trang sau domain'; A = 'CORP \admin' },
        @{ Label = 'khoang trang truoc user'; A = 'CORP\ admin' }, @{ Label = 'khoang trang trong user'; A = 'CORP\ad min' },
        @{ Label = 'khoang trang quanh @'; A = 'admin @corp.local' }, @{ Label = 'khoang trang sau @'; A = 'admin@ corp.local' },
        @{ Label = 'tab trong user'; A = "CORP\ad`tmin" }, @{ Label = 'xuong dong'; A = "CORP\admin`n" }, @{ Label = 'ky tu dieu khien'; A = "CORP\ad`0min" },
        @{ Label = 'gach cheo xuoi'; A = 'CORP/admin' }, @{ Label = 'dau hai cham trong user'; A = 'CORP\ad:min' }, @{ Label = 'dau phay trong user'; A = 'CORP\a,b' },
        @{ Label = 'dau ngoac vuong'; A = 'CORP\a[b]' }, @{ Label = 'dau nhay kep'; A = 'CORP\a"b' }, @{ Label = 'dau | trong user'; A = 'CORP\a|b' },
        @{ Label = 'domain sai (gach duoi) dang \'; A = 'a_b\admin' }, @{ Label = 'domain bat dau bang gach dang @'; A = 'admin@-bad.local' },
        @{ Label = 'domain dau cham cuoi dang @'; A = 'admin@corp.local.' }, @{ Label = 'domain 2 dau cham dang @'; A = 'admin@corp..local' },
        @{ Label = 'domain dau cham cuoi dang \'; A = 'corp.local.\admin' },
        @{ Label = 'user 257 ky tu'; A = 'CORP\' + ('a' * 257) }
    ) { Test-JoinDomainAccount -Account $A | Should -BeFalse }
    It 'user dai dung 256 ky tu van hop le' {
        Test-JoinDomainAccount -Account ('CORP\' + ('a' * 256)) | Should -BeTrue
    }
    It 'Get-JoinDomainInputErrors: sai dinh dang -> "sai định dạng", khong in lai chuoi da nhap' {
        $acct = 'CORP\\canary' + [guid]::NewGuid().ToString('N').Substring(0, 8)
        $e = @(Get-JoinDomainInputErrors -Domain 'corp.local' -Account $acct -Password 'x')
        $e.Count | Should -Be 1
        $e[0] | Should -Match 'sai định dạng'
        $e[0] | Should -Not -Match ([regex]::Escape($acct))
        $e[0] | Should -Match 'DOMAIN\\user'
        $e[0] | Should -Match 'user@domain'
    }
    It 'luong Join: tai khoan sai dinh dang -> InvalidInput, khong goi bat ky ham Windows nao' {
        Set-BaselineMocks
        $r = Invoke-TestFlow -Account 'admin'
        $r.Outcome | Should -Be 'InvalidInput'
        $r.ShouldRestart | Should -BeFalse
        Should -Invoke Get-JoinDomainMachineState -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Resolve-JoinDomainTarget -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Restart-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
    It 'luong Join: domain sai -> InvalidInput, khong chay' {
        Set-BaselineMocks
        $r = Invoke-TestFlow -Domain 'a..local'
        $r.Outcome | Should -Be 'InvalidInput'
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
}

Describe 'TC-4 khong co quyen quan tri -> bao can quyen admin, khong chay' {
    BeforeEach { Set-BaselineMocks }
    It 'IsAdministrator = false -> NotAdmin + thong bao quyen admin, khong goi seam nao' {
        $r = Invoke-TestFlow -IsAdmin $false
        $r.Outcome | Should -Be 'NotAdmin'
        $r.Message | Should -Match '(?i)quyền (admin|quản trị)'
        $r.Joined | Should -BeFalse
        $r.ShouldRestart | Should -BeFalse
        Should -Invoke Get-JoinDomainMachineState -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Resolve-JoinDomainTarget -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Test-JoinDomainTcpPort -ModuleName $script:M -Times 0 -Exactly
        $global:JdConfirmTexts.Count | Should -Be 0
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Restart-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
    It 'co quyen quan tri -> di tiep toi buoc kiem tra trang thai may' {
        $null = Invoke-TestFlow -IsAdmin $true
        Should -Invoke Get-JoinDomainMachineState -ModuleName $script:M -Times 1 -Exactly
    }
}

Describe 'TC-5 may da o trong domain' {
    BeforeEach {
        Set-BaselineMocks
        Mock Get-JoinDomainMachineState -ModuleName $script:M { [pscustomobject]@{ PartOfDomain = $true; Domain = 'corp.local' } }
    }
    It 'cung domain (khac hoa/thuong): CORP.LOCAL -> "máy đã ở trong domain corp.local"' {
        $r = Invoke-TestFlow -Domain 'CORP.LOCAL'
        $r.Outcome | Should -Be 'AlreadyInDomain'
        $r.Message | Should -Match 'máy đã ở trong domain corp\.local'
        $r.Joined | Should -BeFalse
        $r.ShouldRestart | Should -BeFalse
    }
    It 'cung domain co khoang trang quanh: " corp.local " -> AlreadyInDomain' {
        (Invoke-TestFlow -Domain ' corp.local ').Outcome | Should -Be 'AlreadyInDomain'
    }
    It 'domain khac: other.local -> "máy đang ở domain corp.local, hãy rời domain trước"' {
        $r = Invoke-TestFlow -Domain 'other.local'
        $r.Outcome | Should -Be 'OtherDomain'
        $r.Message | Should -Match 'máy đang ở domain corp\.local, hãy rời domain trước'
        $r.Joined | Should -BeFalse
        $r.ShouldRestart | Should -BeFalse
    }
    It 'ca hai truong hop: khong phan giai, khong ket noi, khong hoi xac nhan, khong join, khong khoi dong lai' {
        foreach ($d in 'CORP.LOCAL', 'other.local') { $null = Invoke-TestFlow -Domain $d }
        Should -Invoke Resolve-JoinDomainTarget -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Test-JoinDomainTcpPort -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Restart-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
        $global:JdConfirmTexts.Count | Should -Be 0
    }
    It 'may o workgroup (PartOfDomain = false) -> khong chan, di tiep' {
        Mock Get-JoinDomainMachineState -ModuleName $script:M { [pscustomobject]@{ PartOfDomain = $false; Domain = 'WORKGROUP' } }
        (Invoke-TestFlow -Domain 'WORKGROUP').Outcome | Should -Be 'Joined'
    }
    It 'khong doc duoc trang thai may -> StateUnknown, khong join' {
        Mock Get-JoinDomainMachineState -ModuleName $script:M { throw 'CIM loi' }
        $r = Invoke-TestFlow
        $r.Outcome | Should -Be 'StateUnknown'
        $r.ShouldRestart | Should -BeFalse
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
}

Describe 'TC-6 kiem tra phan giai + lien lac domain, toi da 15 giay' {
    BeforeEach {
        Set-BaselineMocks
        $global:JdRec = New-Object System.Collections.Generic.List[string]
    }
    It 'phan giai khong ra dia chi nao -> "không thấy máy chủ domain", khong hoi xac nhan/khong join/khong khoi dong lai' {
        Mock Resolve-JoinDomainTarget -ModuleName $script:M { @() }
        $r = Invoke-TestFlow
        $r.Outcome | Should -Be 'Unreachable'
        $r.Message | Should -Match 'không thấy máy chủ domain'
        Should -Invoke Test-JoinDomainTcpPort -ModuleName $script:M -Times 0 -Exactly
        $global:JdConfirmTexts.Count | Should -Be 0
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Restart-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
        $r.ShouldRestart | Should -BeFalse
    }
    It 'phan giai ra nhung khong cong nao mo (TCP 389 that bai) -> Unreachable, khong join' {
        Mock Test-JoinDomainTcpPort -ModuleName $script:M { $false }
        $r = Invoke-TestFlow
        $r.Outcome | Should -Be 'Unreachable'
        $r.Message | Should -Match 'không thấy máy chủ domain'
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
    It 'seam phan giai nem loi -> coi nhu khong thay (khong crash luong)' {
        Mock Resolve-JoinDomainTarget -ModuleName $script:M { throw 'DNS loi' }
        { Invoke-TestFlow } | Should -Not -Throw
        (Invoke-TestFlow).Outcome | Should -Be 'Unreachable'
    }
    It 'thanh cong: thu TCP cong 389 toi dia chi da phan giai' {
        Mock Resolve-JoinDomainTarget -ModuleName $script:M { @('203.0.113.10', '203.0.113.11') }
        Mock Test-JoinDomainTcpPort -ModuleName $script:M { $Target -eq '203.0.113.11' }
        Test-JoinDomainReachable -Domain 'corp.example.local' | Should -BeTrue
        Should -Invoke Test-JoinDomainTcpPort -ModuleName $script:M -ParameterFilter { $Port -eq 389 -and $Target -eq '203.0.113.11' } -Times 1 -Exactly
    }
    It 'mac dinh toi da 15 giay: moi lan goi seam chi duoc xin thoi gian con lai trong 15 giay' {
        Mock Resolve-JoinDomainTarget -ModuleName $script:M { $global:JdRec.Add("R:$TimeoutMs"); @('203.0.113.10') }
        Mock Test-JoinDomainTcpPort -ModuleName $script:M { $global:JdRec.Add("T:$TimeoutMs"); $false }
        $null = Test-JoinDomainReachable -Domain 'corp.example.local'
        $first = [int](($global:JdRec | Where-Object { $_ -like 'R:*' } | Select-Object -First 1) -replace '^R:', '')
        $first | Should -BeLessOrEqual 15000
        $first | Should -BeGreaterThan 13000
        foreach ($x in $global:JdRec) { [int]($x -replace '^[RT]:', '') | Should -BeLessOrEqual 15000 }
    }
    It 'ngan sach chung: seam ton thoi gian nhung ton trong -TimeoutMs duoc xin thi tong thoi gian <= -TimeoutSec (+ sai so nho), thoi gian xin giam dan' {
        # seam gia ton thoi gian nhu seam that (khong vuot TimeoutMs duoc xin); tong cac buoc = 500 + 400*3 + phan con lai > 2 giay
        Mock Resolve-JoinDomainTarget -ModuleName $script:M { $global:JdRec.Add("R:$TimeoutMs"); Start-Sleep -Milliseconds ([Math]::Min(500, [int]$TimeoutMs)); @('203.0.113.10', '203.0.113.11', '203.0.113.12', '203.0.113.13') }
        Mock Test-JoinDomainTcpPort -ModuleName $script:M { $global:JdRec.Add("T:$TimeoutMs"); Start-Sleep -Milliseconds ([Math]::Min(400, [int]$TimeoutMs)); $false }
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $ok = Test-JoinDomainReachable -Domain 'corp.example.local' -TimeoutSec 2
        $sw.Stop()
        $ok | Should -BeFalse
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 2.4 -Because 'tong thoi gian khong duoc vuot -TimeoutSec=2 qua sai so nho (khong cho 3,2 giay)'
        $vals = @($global:JdRec | ForEach-Object { [int]($_ -replace '^[RT]:', '') })
        $vals.Count | Should -BeGreaterOrEqual 3
        foreach ($v in $vals) { $v | Should -BeLessOrEqual 2000 }
        foreach ($v in $vals) { $v | Should -BeGreaterThan 0 }
        for ($i = 1; $i -lt $vals.Count; $i++) { $vals[$i] | Should -BeLessThan $vals[$i - 1] }
    }
    It 'het ngan sach ngay sau buoc phan giai (-TimeoutSec 1): khong goi them seam TCP va tong thoi gian <= 1 giay + sai so nho' {
        # seam phan giai tra ket qua dung luc het han (ton dung TimeoutMs duoc xin)
        Mock Resolve-JoinDomainTarget -ModuleName $script:M { $global:JdRec.Add("R:$TimeoutMs"); Start-Sleep -Milliseconds ([int]$TimeoutMs); @('203.0.113.10', '203.0.113.11') }
        Mock Test-JoinDomainTcpPort -ModuleName $script:M { $global:JdRec.Add("T:$TimeoutMs"); $true }
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $ok = Test-JoinDomainReachable -Domain 'corp.example.local' -TimeoutSec 1
        $sw.Stop()
        $ok | Should -BeFalse
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 1.4
        Should -Invoke Test-JoinDomainTcpPort -ModuleName $script:M -Times 0 -Exactly
        @($global:JdRec | Where-Object { $_ -like 'R:*' }).Count | Should -Be 1
        [int]((@($global:JdRec)[0]) -replace '^R:', '') | Should -BeLessOrEqual 1000
    }
    It 'Resolve-JoinDomainTarget that ton trong -TimeoutMs: ten khong ton tai tra ve trong ~TimeoutMs, khong treo' {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $null = Resolve-JoinDomainTarget -Domain 'khong-ton-tai.invalid' -TimeoutMs 1500
        $sw.Stop()
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 3
    }
    It 'seam that: Test-JoinDomainTcpPort ket noi duoc cong dang mo, that bai nhanh o cong dong (127.0.0.1)' {
        $l = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
        $l.Start()
        try {
            $port = ([System.Net.IPEndPoint]$l.LocalEndpoint).Port
            Test-JoinDomainTcpPort -Target '127.0.0.1' -Port $port -TimeoutMs 3000 | Should -BeTrue
        }
        finally { $l.Stop() }
        Test-JoinDomainTcpPort -Target '127.0.0.1' -Port $port -TimeoutMs 3000 | Should -BeFalse
    }
    It 'seam that: Resolve-JoinDomainTarget tra dia chi cho localhost, tra mang rong (khong loi) cho ten khong ton tai' {
        @(Resolve-JoinDomainTarget -Domain 'localhost' -TimeoutMs 5000).Count | Should -BeGreaterThan 0
        { Resolve-JoinDomainTarget -Domain 'khong-ton-tai.invalid' -TimeoutMs 3000 } | Should -Not -Throw
        @(Resolve-JoinDomainTarget -Domain 'khong-ton-tai.invalid' -TimeoutMs 3000).Count | Should -Be 0
    }
}

Describe 'TC-7 sai tai khoan/mat khau hoac thieu quyen: loi de hieu, khong in mat khau, khong khoi dong lai' {
    BeforeEach { Set-BaselineMocks }
    It 'Add-Computer nem loi (<Case>) -> JoinFailed, thong bao tieng Viet de hieu, khong khoi dong lai' -ForEach @(
        @{ Case = 'sai mat khau'; Err = 'The user name or password is incorrect.'; Hint = '(?i)tài khoản hoặc mật khẩu' }
        @{ Case = 'thieu quyen'; Err = 'Access is denied.'; Hint = '(?i)quyền' }
        @{ Case = 'khong lien lac duoc'; Err = 'The specified domain either does not exist or could not be contacted.'; Hint = '(?i)(máy chủ|liên lạc)' }
        @{ Case = 'loi la'; Err = 'Something unexpected happened 0xDEAD'; Hint = '(?i)(tài khoản|mật khẩu|quyền)' }
    ) {
        $global:JdAnswer = $true
        Mock Add-JoinDomainComputer -ModuleName $script:M -MockWith ([scriptblock]::Create("throw '$Err'"))
        $r = Invoke-TestFlow
        $r.Outcome | Should -Be 'JoinFailed'
        $r.Joined | Should -BeFalse
        $r.ShouldRestart | Should -BeFalse
        $r.Message | Should -Match $Hint
        Should -Invoke Restart-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
    It 'thong bao loi khong chua mat khau/tai khoan/phan user du Windows tra loi chua chung' {
        $tag = [guid]::NewGuid().ToString('N')
        $pw = "Pw-$tag"
        $acct = "CORP\user-$tag"
        $global:JdRec = $tag
        Mock Add-JoinDomainComputer -ModuleName $script:M { throw "Logon failure for $($Credential.UserName): bad password Pw-$($global:JdRec)" }
        $r = Invoke-TestFlow -Account $acct -Pw $pw
        $r.Outcome | Should -Be 'JoinFailed'
        $r.Message | Should -Not -Match ([regex]::Escape($tag))
        ($global:JdLog -join "`n") | Should -Not -Match ([regex]::Escape($tag))
    }
    It 'Get-JoinDomainErrorText: bo chi tiet neu chua bi mat (khong phan biet hoa thuong), giu chi tiet an toan' {
        $t = Get-JoinDomainErrorText -ErrorMessage 'Failed: secret-PW-123 for CORP\Adm1n' -Secret @('SECRET-pw-123', 'CORP\Adm1n', 'Adm1n')
        $t | Should -Not -Match '(?i)secret-pw-123'
        $t | Should -Not -Match '(?i)adm1n'
        $t | Should -Not -BeNullOrEmpty
        (Get-JoinDomainErrorText -ErrorMessage 'The user name or password is incorrect.' -Secret @('x1y2z3')) | Should -Match '(?i)tài khoản hoặc mật khẩu'
        (Get-JoinDomainErrorText -ErrorMessage '' -Secret @('pw')) | Should -Not -BeNullOrEmpty
        (Get-JoinDomainErrorText -ErrorMessage $null -Secret @()) | Should -Not -BeNullOrEmpty
    }
    It 'thong bao loi khong qua dai (toi da 600 ky tu) du Windows tra chuoi rat dai' {
        (Get-JoinDomainErrorText -ErrorMessage ('x' * 50000) -Secret @('pw')).Length | Should -BeLessOrEqual 600
    }
    It 'ConvertTo-JoinDomainCredential: UserName dung, mat khau la SecureString chi doc duoc, khong co ban ro trong thuoc tinh' {
        $c = ConvertTo-JoinDomainCredential -Account 'CORP\admin1' -Password 'P@ss w0rd'
        $c | Should -BeOfType ([pscredential])
        $c.UserName | Should -Be 'CORP\admin1'
        $c.Password | Should -BeOfType ([securestring])
        $c.Password.IsReadOnly() | Should -BeTrue
        $c.Password.Length | Should -Be 9
        $c.GetNetworkCredential().Password | Should -Be 'P@ss w0rd'
    }
}

Describe 'TC-8 hop xac nhan truoc khi join' {
    BeforeEach { Set-BaselineMocks }
    It 'goi hop xac nhan dung 1 lan, noi dung nhac luu viec va may se khoi dong lai, co ten domain, khong co tai khoan/mat khau' {
        $r = Invoke-TestFlow -Account 'CORP\who-am-i' -Pw 'pw-secret-777'
        $global:JdConfirmTexts.Count | Should -Be 1
        $t = $global:JdConfirmTexts[0]
        $t | Should -Match '(?i)lưu'
        $t | Should -Match '(?i)khởi động lại'
        $t | Should -Match 'corp\.example\.local'
        $t | Should -Not -Match 'who-am-i'
        $t | Should -Not -Match 'pw-secret-777'
        $r.Outcome | Should -Be 'Joined'
    }
    It 'hop xac nhan chi hien SAU khi qua cac buoc kiem tra (admin, trang thai, ket noi) va TRUOC khi join' {
        $global:JdRec = New-Object System.Collections.Generic.List[string]
        Mock Get-JoinDomainMachineState -ModuleName $script:M { $global:JdRec.Add('state'); [pscustomobject]@{ PartOfDomain = $false; Domain = 'WORKGROUP' } }
        Mock Test-JoinDomainTcpPort -ModuleName $script:M { $global:JdRec.Add('reach'); $true }
        Mock Add-JoinDomainComputer -ModuleName $script:M { $global:JdRec.Add('join') }
        $global:JdLog = New-Object System.Collections.Generic.List[string]
        $cred = New-TestCred 'CORP\admin1' 'x'
        $null = Invoke-JoinDomainFlow -Domain 'corp.example.local' -Credential $cred -IsAdministrator $true -Log { param($l, $m) } -ConfirmCallback { param($t) $global:JdRec.Add('confirm'); $true }
        ($global:JdRec -join ',') | Should -Be 'state,reach,confirm,join'
    }
    It 'chon Huy (false) -> Cancelled, khong join, khong khoi dong lai' {
        $r = Invoke-TestFlow -ConfirmAnswer $false
        $r.Outcome | Should -Be 'Cancelled'
        $r.Message | Should -Match '(?i)hủy'
        $r.Joined | Should -BeFalse
        $r.ShouldRestart | Should -BeFalse
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Restart-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
    It 'tra loi khac true (null, chuoi, so, loi) deu coi la Huy: <Case>' -ForEach @(
        @{ Case = 'null'; Ans = $null }, @{ Case = 'chuoi Yes'; Ans = 'Yes' }, @{ Case = 'so 1'; Ans = 1 }
    ) {
        $r = Invoke-TestFlow -ConfirmAnswer $Ans
        $r.Outcome | Should -Be 'Cancelled'
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
    It 'callback xac nhan nem loi -> Cancelled (an toan), khong join' {
        $cred = New-TestCred 'CORP\admin1' 'x'
        $r = Invoke-JoinDomainFlow -Domain 'corp.example.local' -Credential $cred -IsAdministrator $true -ConfirmCallback { param($t) throw 'hop thoai loi' } -Log { param($l, $m) }
        $r.Outcome | Should -Be 'Cancelled'
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
    }
    It 'cho tra loi xac nhan giua luong nen (Wait-JoinDomainConfirm): true/false/het gio/huy' {
        $f = [hashtable]::Synchronized(@{ ConfirmAnswer = $true })
        Wait-JoinDomainConfirm -Flag $f -TimeoutSec 5 | Should -BeTrue
        $f = [hashtable]::Synchronized(@{ ConfirmAnswer = $false })
        Wait-JoinDomainConfirm -Flag $f -TimeoutSec 5 | Should -BeFalse
        $f = [hashtable]::Synchronized(@{ ConfirmAnswer = $null })
        $sw = [Diagnostics.Stopwatch]::StartNew()
        Wait-JoinDomainConfirm -Flag $f -TimeoutSec 1 | Should -BeFalse
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 4
        $f = [hashtable]::Synchronized(@{ ConfirmAnswer = $null; Abort = $true })
        Wait-JoinDomainConfirm -Flag $f -TimeoutSec 30 | Should -BeFalse
    }
    It 'GUI: hop xac nhan co hai nut OK/Huy, mac dinh la Huy, nut dong y chi tra true khi chon OK' {
        $r = Get-JoinRegionText
        $r | Should -Not -BeNullOrEmpty
        $r | Should -Match 'OKCancel'
        $r | Should -Match "Button2"
    }
}

Describe 'TC-9 join thanh cong: dem nguoc 15 giay roi khoi dong lai; that bai thi khong khoi dong lai' {
    BeforeEach { Set-BaselineMocks }
    It 'thanh cong -> Joined, bao thanh cong, ShouldRestart, Add-Computer goi 1 lan voi domain da cat khoang trang + credential' {
        $r = Invoke-TestFlow -Domain ' corp.example.local ' -Account 'CORP\admin1'
        $r.Outcome | Should -Be 'Joined'
        $r.Joined | Should -BeTrue
        $r.ShouldRestart | Should -BeTrue
        $r.Message | Should -Match '(?i)thành công'
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 1 -Exactly -ParameterFilter { $Domain -eq 'corp.example.local' -and $Credential.UserName -eq 'CORP\admin1' -and $Credential -is [pscredential] }
    }
    It 'luong Join KHONG tu khoi dong lai o bat ky nhanh nao (viec do cua giao dien sau dem nguoc)' {
        $null = Invoke-TestFlow
        $null = Invoke-TestFlow -ConfirmAnswer $false
        Mock Add-JoinDomainComputer -ModuleName $script:M { throw 'fail' }
        $null = Invoke-TestFlow
        Should -Invoke Restart-JoinDomainComputer -ModuleName $script:M -Times 0 -Exactly
        Should -Invoke Start-Process -ModuleName $script:M -Times 0 -Exactly
    }
    It 'Add-Computer that bai -> JoinFailed, ShouldRestart = false' {
        Mock Add-JoinDomainComputer -ModuleName $script:M { throw 'boom' }
        $r = Invoke-TestFlow
        $r.Outcome | Should -Be 'JoinFailed'
        $r.ShouldRestart | Should -BeFalse
    }
    It 'Invoke-JoinDomainRestart: thanh cong goi Restart-JoinDomainComputer 1 lan' {
        $r = Invoke-JoinDomainRestart
        $r.Success | Should -BeTrue
        Should -Invoke Restart-JoinDomainComputer -ModuleName $script:M -Times 1 -Exactly
    }
    It 'Invoke-JoinDomainRestart: lenh khoi dong lai that bai -> Success = false va thong bao bat thu cong, khong nem loi' {
        Mock Restart-JoinDomainComputer -ModuleName $script:M { throw 'Access denied' }
        { Invoke-JoinDomainRestart } | Should -Not -Throw
        $r = Invoke-JoinDomainRestart
        $r.Success | Should -BeFalse
        $r.Message | Should -Match 'đã vào domain nhưng chưa khởi động lại được, hãy khởi động lại thủ công'
    }
    It 'dem nguoc mac dinh 15 giay: <E>s da troi -> con <R>' -ForEach @(
        @{ E = 0; R = 15; D = $false }, @{ E = 0.4; R = 15; D = $false }, @{ E = 1; R = 14; D = $false }, @{ E = 7.5; R = 8; D = $false },
        @{ E = 14.01; R = 1; D = $false }, @{ E = 15; R = 0; D = $true }, @{ E = 22; R = 0; D = $true }, @{ E = -3; R = 15; D = $false }
    ) {
        $c = Get-JoinDomainCountdown -ElapsedSeconds $E
        $c.Remaining | Should -Be $R
        $c.Done | Should -Be $D
    }
    It 'dem nguoc tuy chinh -TotalSeconds' {
        (Get-JoinDomainCountdown -ElapsedSeconds 2 -TotalSeconds 5).Remaining | Should -Be 3
    }
    It 'GUI: co nut "Hủy khởi động lại"; chi goi Invoke-JoinDomainRestart mot lan, nam trong nhanh dem nguoc da xong (.Done)' {
        $r = Get-JoinRegionText
        $r | Should -Match "Hủy khởi động lại"
        $ast = Get-FileAst -Path $script:GuiPath
        $calls = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Invoke-JoinDomainRestart' }, $true))
        $calls.Count | Should -Be 1
        $p = $calls[0].Parent; $inDone = $false
        while ($p) {
            if ($p -is [System.Management.Automation.Language.IfStatementAst] -and (@($p.Clauses | Where-Object { $_.Item1.Extent.Text -match '\.Done\b' }).Count -ge 1)) { $inDone = $true; break }
            $p = $p.Parent
        }
        $inDone | Should -BeTrue
        @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-JoinDomainCountdown' }, $true)).Count | Should -BeGreaterOrEqual 1
        # nut Huy khoi dong lai dung dem nguoc (khong goi restart)
        (Get-JoinRegionText) | Should -Match 'BtnCancelRestart\.Add_Click'
    }
    It 'GUI: Join that bai/huy khong co duong toi Invoke-JoinDomainRestart (chi goi khi ket qua ShouldRestart)' {
        (Get-JoinRegionText) | Should -Match '\.ShouldRestart'
    }
}

Describe 'TC-2/TC-7/TC-8 Get-JoinDomainClickPlan: quyet dinh khi bam nut (xoa o chi khi that su bat dau chay)' {
    It '<Case>' -ForEach @(
        @{ Case = 'dang join/dem nguoc -> Ignore, khong xoa o'; D = 'corp.local'; A = 'CORP\admin1'; P = 'x'; Join = $true; Office = $false; Act = 'Ignore'; Clear = $false }
        @{ Case = 'dang chay Office -> Ignore, khong xoa o'; D = 'corp.local'; A = 'CORP\admin1'; P = 'x'; Join = $false; Office = $true; Act = 'Ignore'; Clear = $false }
        @{ Case = 'thieu mat khau -> ShowErrors, khong xoa o'; D = 'corp.local'; A = 'CORP\admin1'; P = ''; Join = $false; Office = $false; Act = 'ShowErrors'; Clear = $false }
        @{ Case = 'thieu tai khoan -> ShowErrors, khong xoa o'; D = 'corp.local'; A = '   '; P = 'x'; Join = $false; Office = $false; Act = 'ShowErrors'; Clear = $false }
        @{ Case = 'thieu domain -> ShowErrors, khong xoa o'; D = ''; A = 'CORP\admin1'; P = 'x'; Join = $false; Office = $false; Act = 'ShowErrors'; Clear = $false }
        @{ Case = 'tai khoan sai dinh dang -> ShowErrors, khong xoa o'; D = 'corp.local'; A = 'admin'; P = 'x'; Join = $false; Office = $false; Act = 'ShowErrors'; Clear = $false }
        @{ Case = 'ten domain sai -> ShowErrors, khong xoa o'; D = 'corp local!'; A = 'CORP\admin1'; P = 'x'; Join = $false; Office = $false; Act = 'ShowErrors'; Clear = $false }
        @{ Case = 'hop le (DOMAIN\user) -> Start, xoa hai o'; D = 'corp.local'; A = 'CORP\admin1'; P = 'x'; Join = $false; Office = $false; Act = 'Start'; Clear = $true }
        @{ Case = 'hop le (user@domain) -> Start, xoa hai o'; D = ' corp.local '; A = 'admin1@corp.local'; P = ' a b '; Join = $false; Office = $false; Act = 'Start'; Clear = $true }
    ) {
        $r = Get-JoinDomainClickPlan -Domain $D -Account $A -Password $P -JoinBusy $Join -OfficeRunning $Office
        $r.Action | Should -Be $Act
        $r.ClearInputs | Should -Be $Clear
        if ($Act -eq 'ShowErrors') {
            @($r.Errors).Count | Should -BeGreaterThan 0
            @($r.Errors) | Should -Be @(Get-JoinDomainInputErrors -Domain $D -Account $A -Password $P)
            $r.Message | Should -Be (@($r.Errors)[0])
        }
        else { @($r.Errors).Count | Should -Be 0 }
    }
    It 'ShowErrors/Ignore khong in lai tai khoan/mat khau da nhap' {
        $pw = 'Pw-' + [guid]::NewGuid().ToString('N')
        $r = Get-JoinDomainClickPlan -Domain '' -Account 'CORP\who' -Password $pw -JoinBusy $false -OfficeRunning $false
        ($r | Out-String) | Should -Not -Match ([regex]::Escape($pw))
        $r2 = Get-JoinDomainClickPlan -Domain 'corp.local' -Account 'khong-dinh-dang' -Password $pw -JoinBusy $false -OfficeRunning $false
        ($r2 | Out-String) | Should -Not -Match ([regex]::Escape($pw))
        ($r2 | Out-String) | Should -Not -Match 'khong-dinh-dang'
    }
}

Describe 'TC-10 bi mat (mat khau, tai khoan) khong lot ra log/thong bao/file/tien trinh con/clipboard' {
    BeforeAll {
        $script:pwCanary = 'Pw-' + [guid]::NewGuid().ToString('N')
        $script:acctCanary = 'CNRY' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '\u' + [guid]::NewGuid().ToString('N').Substring(0, 8)
        $script:userPart = ($script:acctCanary -split '\\')[1]
        $script:sandbox = Join-Path ([IO.Path]::GetTempPath()) ('hom445-sbx-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:sandbox | Out-Null
        $script:saved = @{}
        foreach ($k in 'TEMP', 'TMP', 'TMPDIR', 'HOME', 'ProgramData', 'LOCALAPPDATA', 'APPDATA') { $script:saved[$k] = [Environment]::GetEnvironmentVariable($k) }
        foreach ($k in 'TEMP', 'TMP', 'TMPDIR', 'HOME', 'ProgramData', 'LOCALAPPDATA', 'APPDATA') { [Environment]::SetEnvironmentVariable($k, $script:sandbox) }
        # clipboard: gia (Linux khong co); moi lenh ghi clipboard thanh lenh ghi vao bien global de bat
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

    It 'ba nhanh (thanh cong, huy, loi) + cac nhanh chan: moi chuoi do duoc (log, Message, hop xac nhan, loi) khong chua mat khau/tai khoan' {
        $pw = $script:pwCanary; $acct = $script:acctCanary
        $collected = New-Object System.Collections.Generic.List[string]
        $run = {
            param($Result)
            $collected.Add([string]$Result.Message); $collected.Add([string]$Result.Outcome)
            foreach ($l in $global:JdLog) { $collected.Add($l) }
            foreach ($t in $global:JdConfirmTexts) { $collected.Add($t) }
        }
        & $run (Invoke-TestFlow -Account $acct -Pw $pw)                                  # thanh cong
        & $run (Invoke-TestFlow -Account $acct -Pw $pw -ConfirmAnswer $false)            # huy
        Mock Add-JoinDomainComputer -ModuleName $script:M { throw "Logon failure: $($Credential.UserName) / $($Credential.GetNetworkCredential().Password)" }
        & $run (Invoke-TestFlow -Account $acct -Pw $pw)                                  # loi (Windows tra loi chua bi mat)
        Mock Add-JoinDomainComputer -ModuleName $script:M { throw 'Access is denied.' }
        & $run (Invoke-TestFlow -Account $acct -Pw $pw)                                  # loi thieu quyen
        & $run (Invoke-TestFlow -Account $acct -Pw $pw -IsAdmin $false)                  # khong admin
        & $run (Invoke-TestFlow -Account ('sai dinh dang ' + $acct) -Pw $pw)               # sai dinh dang
        Mock Resolve-JoinDomainTarget -ModuleName $script:M { @() }
        & $run (Invoke-TestFlow -Account $acct -Pw $pw)                                  # khong thay domain
        Mock Get-JoinDomainMachineState -ModuleName $script:M { [pscustomobject]@{ PartOfDomain = $true; Domain = 'corp.local' } }
        & $run (Invoke-TestFlow -Account $acct -Pw $pw)                                  # da o domain
        $collected.Count | Should -BeGreaterThan 20
        $all = $collected -join "`n"
        $all | Should -Not -Match ([regex]::Escape($pw))
        $all | Should -Not -Match ([regex]::Escape($acct))
        $all | Should -Not -Match ([regex]::Escape($script:userPart))
    }
    It 'khong tao tien trinh con (Start-Process) o bat ky nhanh nao; seam Restart chi chay khi goi Invoke-JoinDomainRestart' {
        $null = Invoke-TestFlow -Account $script:acctCanary -Pw $script:pwCanary
        $null = Invoke-TestFlow -Account $script:acctCanary -Pw $script:pwCanary -ConfirmAnswer $false
        Should -Invoke Start-Process -ModuleName $script:M -Times 0 -Exactly
    }
    It 'mat khau chi toi ham Add-JoinDomainComputer duoi dang PSCredential (SecureString), khong o tham so nao khac' {
        $null = Invoke-TestFlow -Account $script:acctCanary -Pw $script:pwCanary
        Should -Invoke Add-JoinDomainComputer -ModuleName $script:M -Times 1 -Exactly -ParameterFilter {
            $Credential -is [pscredential] -and $Credential.Password -is [securestring] -and $Domain -notmatch 'Pw-'
        }
    }
    It 'khong ghi bat ky file nao: thu muc tam/ProgramData/HOME gia va ca kho ma khong chua mat khau/tai khoan sau khi chay cac nhanh' {
        $null = Invoke-TestFlow -Account $script:acctCanary -Pw $script:pwCanary
        $null = Invoke-TestFlow -Account $script:acctCanary -Pw $script:pwCanary -ConfirmAnswer $false
        Mock Add-JoinDomainComputer -ModuleName $script:M { throw 'Access is denied.' }
        $null = Invoke-TestFlow -Account $script:acctCanary -Pw $script:pwCanary
        $files = @(Get-ChildItem -LiteralPath $script:sandbox -Recurse -File -Force -ErrorAction SilentlyContinue)
        foreach ($f in $files) {
            $txt = [IO.File]::ReadAllText($f.FullName)
            $txt | Should -Not -Match ([regex]::Escape($script:pwCanary)) -Because $f.FullName
            $txt | Should -Not -Match ([regex]::Escape($script:userPart)) -Because $f.FullName
        }
        $repoFiles = @(Get-ChildItem -LiteralPath $script:Root -Recurse -File -Force -ErrorAction SilentlyContinue | Where-Object { $_.FullName -notmatch '[\\/]\.git[\\/]' -and $_.Length -lt 5MB })
        foreach ($f in $repoFiles) {
            $bytes = [IO.File]::ReadAllBytes($f.FullName)
            $s = [Text.Encoding]::UTF8.GetString($bytes)
            $s.Contains($script:pwCanary) | Should -BeFalse -Because $f.FullName
            $s.Contains($script:userPart) | Should -BeFalse -Because $f.FullName
        }
    }
    It 'clipboard: mau thu (canary) khong vao Set-Clipboard/clip o moi nhanh; mo-dun va khoi Join Domain cua GUI khong dung clipboard' {
        $global:JdClip.Clear()
        $null = Invoke-TestFlow -Account $script:acctCanary -Pw $script:pwCanary
        $null = Invoke-TestFlow -Account $script:acctCanary -Pw $script:pwCanary -ConfirmAnswer $false
        Mock Add-JoinDomainComputer -ModuleName $script:M { throw 'Access is denied.' }
        $null = Invoke-TestFlow -Account $script:acctCanary -Pw $script:pwCanary
        ($global:JdClip -join "`n") | Should -Not -Match ([regex]::Escape($script:pwCanary))
        ($global:JdClip -join "`n") | Should -Not -Match ([regex]::Escape($script:userPart))
        (Get-Content -LiteralPath $script:ModulePath -Raw -Encoding UTF8) | Should -Not -Match '(?i)clipboard|\bclip(\.exe)?\b'
        (Get-JoinRegionText) | Should -Not -Match '(?i)clipboard|\bclip(\.exe)?\b'
        # Dong 'Sao chep log' cu cua tab Office van chi chep RtbLog (log Office), khong chep gi cua tab Join Domain
        $ast = Get-FileAst -Path $script:GuiPath
        $setText = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($n.Member)" -eq 'SetText' }, $true))
        $setText.Count | Should -BeLessOrEqual 1
        foreach ($s in $setText) { $s.Extent.Text | Should -Match 'RtbLog' }
    }
    It 'moi truong (static): mo-dun va khoi Join Domain cua GUI khong ghi file, khong tao tien trinh con, khong lay mat khau ra chuoi ro, khong nho/luu' {
        $mod = Get-Content -LiteralPath $script:ModulePath -Raw -Encoding UTF8
        $reg = Get-JoinRegionText
        $reg | Should -Not -BeNullOrEmpty
        foreach ($t in @($mod, $reg)) {
            foreach ($bad in 'Start-Process', 'Invoke-Item', 'Invoke-Expression', '\biex\b', 'Out-File', 'Set-Content', 'Add-Content', 'Export-Clixml', 'Export-Csv', 'Tee-Object',
                'WriteAllText', 'WriteAllBytes', 'WriteAllLines', 'StreamWriter', 'Start-Transcript', 'Save-GuiConfig', 'Write-EventLog', '-AsPlainText', 'ConvertFrom-SecureString',
                'SecureStringToBSTR', 'PtrToString', 'GetNetworkCredential', 'Remove-Computer', '\bnetdom\b', '\bshutdown\b', '\bcmd(\.exe)?\s', 'EncodedCommand', '\[Console\]::', 'Write-Host') {
                $t | Should -Not -Match $bad -Because "khong duoc co: $bad"
            }
            $t | Should -Not -Match '>\s*[\$"''\w]+\.(txt|log|json|xml)'
        }
    }
    It 'Add-Computer chi trong Add-JoinDomainComputer, chi voi -DomainName -Credential (+ -Force, -ErrorAction); khong -Restart/-NewName/-OUPath/-UnsecuredJoin; Restart-Computer chi trong Restart-JoinDomainComputer' {
        $ast = Get-FileAst -Path $script:ModulePath
        $fns = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true))
        $inFn = { param($Cmd) $p = $Cmd.Parent; while ($p -and $p -isnot [System.Management.Automation.Language.FunctionDefinitionAst]) { $p = $p.Parent }; if ($p) { $p.Name } else { '' } }
        $add = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Add-Computer' }, $true))
        $add.Count | Should -Be 1
        (& $inFn $add[0]) | Should -Be 'Add-JoinDomainComputer'
        $names = @($add[0].CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] } | ForEach-Object { $_.ParameterName })
        $names | Should -Contain 'DomainName'
        $names | Should -Contain 'Credential'
        foreach ($n in $names) { $n | Should -BeIn @('DomainName', 'Credential', 'Force', 'ErrorAction') }
        $rs = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Restart-Computer' }, $true))
        $rs.Count | Should -Be 1
        (& $inFn $rs[0]) | Should -Be 'Restart-JoinDomainComputer'
        $fns.Count | Should -BeGreaterThan 10
    }
    It 'GUI: handler BtnJoin doc o 1 lan, hoi Get-JoinDomainClickPlan, moi nhanh return nam TRUOC khi xoa va chi gan voi Action cua plan; xoa ca hai o vo dieu kien, lien ke truoc Start-JoinDomainJob (khong return/throw o giua)' {
        $ast = Get-FileAst -Path $script:GuiPath
        $handler = @($ast.FindAll({
                    param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($n.Member)" -eq 'Add_Click' -and
                    $n.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $n.Expression) -eq 'BtnJoin'
                }, $true))
        $handler.Count | Should -Be 1
        $h = $handler[0]
        $reads = @($h.FindAll({
                    param($n) $n -is [System.Management.Automation.Language.MemberExpressionAst] -and "$($n.Member)" -eq 'Text' -and
                    $n.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $n.Expression) -in 'TxtJoinAccount', 'TxtJoinPassword'
                }, $true))
        $reads.Count | Should -Be 2 -Because 'doc moi o dung 1 lan'
        $planCall = @($h.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-JoinDomainClickPlan' }, $true))
        $planCall.Count | Should -Be 1
        $pn = @($planCall[0].CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] } | ForEach-Object { $_.ParameterName })
        foreach ($x in 'Domain', 'Account', 'Password', 'JoinBusy', 'OfficeRunning') { $pn | Should -Contain $x }
        $clear = @($h.FindAll({
                    param($n)
                    ($n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($n.Member)" -eq 'Clear' -and $n.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $n.Expression) -in 'TxtJoinAccount', 'TxtJoinPassword') -or
                    ($n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and "$($n.Left.Member)" -eq 'Text' -and $n.Left.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $n.Left.Expression) -in 'TxtJoinAccount', 'TxtJoinPassword' -and $n.Right.Extent.Text -match "^(''|`"`")$")
                }, $true))
        $acctClear = @($clear | Where-Object { $_.Extent.Text -match 'TxtJoinAccount' })
        $pwClear = @($clear | Where-Object { $_.Extent.Text -match 'TxtJoinPassword' })
        $acctClear.Count | Should -Be 1
        $pwClear.Count | Should -Be 1
        $job = @($h.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Start-JoinDomainJob' }, $true))
        $job.Count | Should -Be 1
        $encl = {
            param($Node)
            $p = $Node.Parent
            while ($p -and $p -isnot [System.Management.Automation.Language.NamedBlockAst] -and $p -isnot [System.Management.Automation.Language.StatementBlockAst]) { $p = $p.Parent }
            $p
        }
        # job va hai lenh xoa nam truc tiep trong CUNG mot NamedBlock (khong long trong if/try/vong lap) = vo dieu kien khi da qua cac nhanh return truoc do
        $jobBlock = & $encl $job[0]
        $jobBlock | Should -BeOfType ([System.Management.Automation.Language.NamedBlockAst])
        (& $encl $acctClear[0]) | Should -Be $jobBlock
        (& $encl $pwClear[0]) | Should -Be $jobBlock
        $clearEnd = [Math]::Max($acctClear[0].Extent.EndOffset, $pwClear[0].Extent.EndOffset)
        $clearStart = [Math]::Min($acctClear[0].Extent.StartOffset, $pwClear[0].Extent.StartOffset)
        $clearEnd | Should -BeLessThan $job[0].Extent.StartOffset
        # doc o va goi plan xay ra truoc khi xoa
        foreach ($r in $reads) { $r.Extent.EndOffset | Should -BeLessThan $clearStart }
        $planCall[0].Extent.EndOffset | Should -BeLessThan $clearStart
        # giua lenh xoa dau tien va Start-JoinDomainJob khong co return/throw/exit (khong de o bi xoa ma job khong chay)
        $exits = @($h.FindAll({ param($n) ($n -is [System.Management.Automation.Language.ReturnStatementAst] -or $n -is [System.Management.Automation.Language.ThrowStatementAst] -or $n -is [System.Management.Automation.Language.ExitStatementAst]) }, $true))
        $between = @($exits | Where-Object { $_.Extent.StartOffset -gt $clearStart -and $_.Extent.StartOffset -lt $job[0].Extent.StartOffset })
        $between.Count | Should -Be 0
        # moi return truoc khi xoa phai nam trong if co dieu kien tham chieu Action cua plan (nhanh Ignore/ShowErrors); khong return nao khac
        $before = @($exits | Where-Object { $_.Extent.StartOffset -lt $clearStart })
        $before.Count | Should -BeGreaterOrEqual 1
        foreach ($e in $before) {
            $e | Should -BeOfType ([System.Management.Automation.Language.ReturnStatementAst])
            $q = $e.Parent; $guarded = $false
            while ($q -and $q -ne $h) {
                if ($q -is [System.Management.Automation.Language.IfStatementAst] -and (@($q.Clauses | Where-Object { $_.Item1.Extent.Text -match '\bAction\b' }).Count -ge 1)) { $guarded = $true; break }
                $q = $q.Parent
            }
            $guarded | Should -BeTrue -Because "return o dong $($e.Extent.StartLineNumber) phai chi chay khi plan.Action != Start"
        }
        # job nhan Credential (khong nhan chuoi tai khoan/mat khau tho)
        $jn = @($job[0].CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] } | ForEach-Object { $_.ParameterName })
        $jn | Should -Contain 'Credential'
        foreach ($bad in 'Account', 'Password') { $jn | Should -Not -Contain $bad }
        # thong bao/chuoi trong GUI khong noi suy bien mat khau/tai khoan/credential
        $risky = @($ast.FindAll({
                    param($n) $n -is [System.Management.Automation.Language.ExpandableStringExpressionAst] -and
                    @($n.NestedExpressions | Where-Object { $_.Extent.Text -match '(?i)pass|pwd|secret|cred|account|TxtJoin' }).Count -gt 0
                }, $true))
        $risky.Count | Should -Be 0
    }
    It 'job nen chay trong runspace, tra ket qua qua Receive-GuiJobResult (nhanh khong admin, khong cham mang) va log hang doi khong co bi mat' {
        $cred = New-TestCred -User $script:acctCanary -Pw $script:pwCanary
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
        (($msgs | ForEach-Object { $_.Message }) -join "`n") | Should -Not -Match ([regex]::Escape($script:pwCanary))
        ([string]$res.Result.Message) | Should -Not -Match ([regex]::Escape($script:pwCanary))
        ([string]$res.Result.Message) | Should -Not -Match ([regex]::Escape($script:userPart))
    }
}

Describe 'TC-11 khoa nut, cap nhat giao dien, chuyen tab' {
    It 'Get-GuiTabLockState: <Case>' -ForEach @(
        @{ Case = 'ranh'; Office = $false; Join = $false; JoinEnabled = $true; OfficeEnabled = $true }
        @{ Case = 'dang chay Office -> khoa Join'; Office = $true; Join = $false; JoinEnabled = $false; OfficeEnabled = $true }
        @{ Case = 'dang join/dem nguoc -> khoa nut cai Office va nut Join'; Office = $false; Join = $true; JoinEnabled = $false; OfficeEnabled = $false }
        @{ Case = 'ca hai (khong nen xay ra) -> khoa het'; Office = $true; Join = $true; JoinEnabled = $false; OfficeEnabled = $false }
    ) {
        $s = Get-GuiTabLockState -OfficeRunning $Office -JoinBusy $Join
        $s.JoinEnabled | Should -Be $JoinEnabled
        $s.OfficeStartEnabled | Should -Be $OfficeEnabled
    }
    It 'GUI: nut Join khoa trong chinh handler ngay sau khi gan JoinJob (handler dong bo tren luong UI, khong the bam lap xen giua) va chi khoa/mo lai qua Update-TabLocks (Get-GuiTabLockState)' {
        $ast = Get-FileAst -Path $script:GuiPath
        $handler = @($ast.FindAll({
                    param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($n.Member)" -eq 'Add_Click' -and
                    $n.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $n.Expression) -eq 'BtnJoin'
                }, $true))
        $handler.Count | Should -Be 1
        $h = $handler[0]
        $lock = @($h.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Update-TabLocks' }, $true))
        $lock.Count | Should -BeGreaterOrEqual 1
        $job = @($h.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Start-JoinDomainJob' }, $true))
        $job.Count | Should -Be 1
        $jobAsg = @($h.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $n.Left) -eq 'JoinJob' -and $n.Right.Extent.Text -match 'Start-JoinDomainJob' }, $true))
        $jobAsg.Count | Should -Be 1
        $lock[0].Extent.StartOffset | Should -BeGreaterThan $jobAsg[0].Extent.EndOffset -Because 'Update-TabLocks doc JoinJob nen phai chay sau khi JoinJob duoc gan'
        $fn = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Update-TabLocks' }, $true))
        $fn.Count | Should -Be 1
        $fn[0].Extent.Text | Should -Match 'Get-GuiTabLockState'
        $fn[0].Extent.Text | Should -Match 'BtnJoin\.Enabled\s*=\s*\[bool\]\s*\$\w+\.JoinEnabled|BtnJoin\.Enabled\s*=\s*\$\w+\.JoinEnabled'
        foreach ($b in 'BtnStart', 'BtnDryRun', 'BtnResume') { $fn[0].Extent.Text | Should -Match "$b\.Enabled" }
        # nut Join khong bi gan Enabled o cho khac (chi qua Update-TabLocks)
        $other = @($ast.FindAll({
                    param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and
                    "$($n.Left.Member)" -eq 'Enabled' -and $n.Left.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $n.Left.Expression) -eq 'BtnJoin' -and
                    -not ($n.Extent.StartOffset -ge $fn[0].Extent.StartOffset -and $n.Extent.EndOffset -le $fn[0].Extent.EndOffset)
                }, $true))
        $other.Count | Should -Be 0
    }
    It 'Test-JoinDomainBusy: busy khi job con chay HOAC dem nguoc khoi dong lai con hieu luc (khong ho giua job xong va dem nguoc)' -ForEach @(
        @{ J = $false; C = $false; B = $false }
        @{ J = $true; C = $false; B = $true }
        @{ J = $false; C = $true; B = $true }
        @{ J = $true; C = $true; B = $true }
    ) {
        Test-JoinDomainBusy -JobRunning $J -CountdownActive $C | Should -Be $B
    }
    It 'khoa lien tuc: job chay -> dem nguoc -> xong deu giu Join khoa va nut cai Office khoa; chi mo lai khi het ca hai' {
        $steps = @(
            @{ J = $true; C = $false; JoinEn = $false; OffEn = $false }
            @{ J = $false; C = $true; JoinEn = $false; OffEn = $false }
            @{ J = $false; C = $false; JoinEn = $true; OffEn = $true }
        )
        foreach ($st in $steps) {
            $busy = Test-JoinDomainBusy -JobRunning $st.J -CountdownActive $st.C
            $l = Get-GuiTabLockState -OfficeRunning $false -JoinBusy $busy
            $l.JoinEnabled | Should -Be $st.JoinEn
            $l.OfficeStartEnabled | Should -Be $st.OffEn
        }
    }
    It 'GUI: Update-TabLocks lay JoinBusy tu Test-JoinDomainBusy(JoinJob, JoinCountdownActive) va OfficeRunning tu $script:Job; chi duong nay moi dat khoa' {
        $ast = Get-FileAst -Path $script:GuiPath
        $fn = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Update-TabLocks' }, $true))
        $fn.Count | Should -Be 1
        $busy = @($fn[0].FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Test-JoinDomainBusy' }, $true))
        $busy.Count | Should -Be 1
        $busy[0].Extent.Text | Should -Match 'JoinJob'
        $busy[0].Extent.Text | Should -Match 'JoinCountdownActive'
        $lk = @($fn[0].FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-GuiTabLockState' }, $true))
        $lk.Count | Should -Be 1
        $lk[0].Extent.Text | Should -Match '-OfficeRunning[^\r\n]*\$script:Job\b'
        $lk[0].Extent.Text | Should -Match '-JoinBusy'
        $fn[0].Extent.Text | Should -Match '(?s)Test-JoinDomainBusy.*Get-GuiTabLockState'
    }
    It 'GUI: Start-Run bat dau bang nhanh chan: neu Get-GuiTabLockState bao nut Office khong cho phep -> return, TRUOC khi tao job Office' {
        $ast = Get-FileAst -Path $script:GuiPath
        $fn = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Start-Run' }, $true))
        $fn.Count | Should -Be 1
        $jobStart = @($fn[0].FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Start-GuiResetJob' }, $true))
        $jobStart.Count | Should -Be 1
        $guards = @($fn[0].FindAll({
                    param($n) $n -is [System.Management.Automation.Language.IfStatementAst] -and $n.Extent.EndOffset -lt $jobStart[0].Extent.StartOffset -and
                    @($n.Clauses | Where-Object { $_.Item1.Extent.Text -match 'JoinBusy|Get-GuiTabLockState|OfficeStartEnabled|Test-JoinDomainBusy' -and $_.Item2.Extent.Text -match '\breturn\b' }).Count -ge 1
                }, $true))
        $guards.Count | Should -BeGreaterOrEqual 1 -Because 'Start-Run phai tu choi khi dang join/dem nguoc, khong chi dua vao nut bi disable'
        $gtext = ($guards | ForEach-Object { $_.Extent.Text }) -join "`n"
        $gtext | Should -Match 'Get-GuiTabLockState|Test-JoinDomainBusy'
        # khong co lenh thay doi trang thai Office truoc nhanh chan: nhanh chan la lenh dau tien (hoac sau khai bao tham so)
        $firstStmt = @($fn[0].Body.EndBlock.Statements)[0]
        $firstStmt | Should -BeOfType ([System.Management.Automation.Language.IfStatementAst])
    }
    It 'GUI: JoinJob duoc gan tu Start-JoinDomainJob ngay trong handler BtnJoin, truoc Update-TabLocks truoc job; moi lan JoinJob/JoinCountdownActive doi deu ke Update-TabLocks' {
        $ast = Get-FileAst -Path $script:GuiPath
        $asg = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.VariableExpressionAst] }, $true))
        $jobAsg = @($asg | Where-Object { (Get-VarBase $_.Left) -eq 'JoinJob' })
        $cdAsg = @($asg | Where-Object { (Get-VarBase $_.Left) -eq 'JoinCountdownActive' })
        $jobSet = @($jobAsg | Where-Object { $_.Right.Extent.Text -match 'Start-JoinDomainJob' })
        $jobNull = @($jobAsg | Where-Object { $_.Right.Extent.Text -match '^\$null$' })
        $jobSet.Count | Should -Be 1
        $jobNull.Count | Should -BeGreaterOrEqual 1
        $cdTrue = @($cdAsg | Where-Object { $_.Right.Extent.Text -match '^\$true$' })
        $cdFalse = @($cdAsg | Where-Object { $_.Right.Extent.Text -match '^\$false$' })
        $cdTrue.Count | Should -Be 1
        $cdFalse.Count | Should -BeGreaterOrEqual 2 -Because 'dem nguoc ket thuc (Done) va nut Huy khoi dong lai deu phai tat co'
        # moi lan doi trang thai -> co Update-TabLocks sau no trong cung than ham/script block (khong de nut ket o trang thai cu)
        $encl = { param($Node) $p = $Node.Parent; while ($p -and $p -isnot [System.Management.Automation.Language.NamedBlockAst]) { $p = $p.Parent }; $p }
        foreach ($a in @($jobSet) + @($jobNull) + @($cdTrue) + @($cdFalse)) {
            $blk = & $encl $a
            $after = @($blk.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Update-TabLocks' -and $n.Extent.StartOffset -gt $a.Extent.StartOffset }, $true))
            $after.Count | Should -BeGreaterOrEqual 1 -Because "sau lenh gan o dong $($a.Extent.StartLineNumber) phai goi Update-TabLocks"
        }
                $handler = @($ast.FindAll({
                    param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($n.Member)" -eq 'Add_Click' -and
                    $n.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $n.Expression) -eq 'BtnJoin'
                }, $true))
        ($handler[0].Extent.StartOffset -le $jobSet[0].Extent.StartOffset -and $jobSet[0].Extent.EndOffset -le $handler[0].Extent.EndOffset) | Should -BeTrue
        # khi job xong va ket qua can khoi dong lai: bat co dem nguoc TRUOC khi bo JoinJob (khong co khoang ho mo nut), cung ham/khoi script
        $scopeOf = { param($Node) $p = $Node.Parent; while ($p -and $p -isnot [System.Management.Automation.Language.FunctionDefinitionAst] -and $p -isnot [System.Management.Automation.Language.ScriptBlockExpressionAst]) { $p = $p.Parent }; $p }
        $tScope = & $scopeOf $cdTrue[0]
        $nullSame = @($jobNull | Where-Object { (& $scopeOf $_) -eq $tScope })
        $nullSame.Count | Should -BeGreaterOrEqual 1
        foreach ($n in $nullSame) { $cdTrue[0].Extent.StartOffset | Should -BeLessThan $n.Extent.StartOffset }
        # co dem nguoc chi bat khi ket qua ShouldRestart
        $q = $cdTrue[0].Parent; $inRestart = $false
        while ($q) {
            if ($q -is [System.Management.Automation.Language.IfStatementAst] -and (@($q.Clauses | Where-Object { $_.Item1.Extent.Text -match 'ShouldRestart' }).Count -ge 1)) { $inRestart = $true; break }
            $q = $q.Parent
        }
        $inRestart | Should -BeTrue
    }
    It 'GUI: cap nhat trang thai moi <= 2 giay (Timer.Interval), job nen khong chan giao dien, khong DoEvents/Sleep' {
        $ast = Get-FileAst -Path $script:GuiPath
        $iv = @($ast.FindAll({
                    param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and "$($n.Left.Member)" -eq 'Interval' -and
                    $n.Left.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $n.Left.Expression) -eq 'JoinTimer'
                }, $true))
        $iv.Count | Should -BeGreaterOrEqual 1
        foreach ($a in $iv) { [int]$a.Right.Extent.Text | Should -BeLessOrEqual 2000 }
        $r = Get-JoinRegionText
        $r | Should -Match 'Start-JoinDomainJob'
        $r | Should -Not -Match '(?i)DoEvents|Start-Sleep|\.WaitOne|\.Wait\('
        $r | Should -Match 'LblJoinStatus'
    }
    It 'GUI: dong cua so bi chan khi dang join hoac dem nguoc khoi dong lai' {
        $t = Get-Content -LiteralPath $script:GuiPath -Raw -Encoding UTF8
        $m = [regex]::Match($t, '(?s)\$script:Form\.Add_FormClosing\(\{.*?\n\}\)')
        $m.Success | Should -BeTrue
        $m.Value | Should -Match '(?i)join'
    }
    It 'GUI: TabControl voi hai trang "Office" (chua 4 man cu) va "Join Domain"; chuyen tab khong tao lai/khong xoa gi' {
        $ast = Get-FileAst -Path $script:GuiPath
        $assigns = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true))
        $textOf = { param($var) @($assigns | Where-Object { $_.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and "$($_.Left.Member)" -eq 'Text' -and $_.Left.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and (Get-VarBase $_.Left.Expression) -eq $var } | ForEach-Object { $_.Right.Extent.Text.Trim("'", '"') }) }
        (& $textOf 'TabOffice') | Should -Contain 'Office'
        (& $textOf 'TabJoin') | Should -Contain 'Join Domain'
        (& $textOf 'BtnJoin') | Should -Contain 'Join Domain'
        $t = Get-Content -LiteralPath $script:GuiPath -Raw -Encoding UTF8
        $t | Should -Match 'System\.Windows\.Forms\.TabControl'
        $t | Should -Match 'System\.Windows\.Forms\.TabPage'
        # 4 man cu nam trong TabOffice (khong con them truc tiep vao Form)
        $t | Should -Match '(?s)foreach\s*\(\$c in @\(\$script:Panel1,\s*\$script:Panel2,\s*\$script:Panel3,\s*\$script:Panel4,\s*\$script:LblHeader\)\)\s*\{\s*\[void\]\$script:TabOffice\.Controls\.Add\(\$c\)'
        # khong co xu ly doi tab nao dat lai noi dung
        $t | Should -Not -Match 'Add_(SelectedIndexChanged|Selecting|Selected|Deselecting)'
        # tab Join Domain tao mot lan luc khoi dong: cac o la bien script
        foreach ($v in 'TxtJoinDomain', 'TxtJoinAccount', 'TxtJoinPassword', 'BtnJoin', 'BtnCancelRestart', 'LblJoinStatus', 'TxtJoinLog', 'JoinTimer') { (Get-JoinRegionText) | Should -Match ('\$script:' + $v + '\b') }
    }
    It 'GUI: Join dung phan giai/kiem tra o runspace nen; khong goi Invoke-JoinDomainFlow truc tiep tren luong giao dien' {
        $ast = Get-FileAst -Path $script:GuiPath
        @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Invoke-JoinDomainFlow' }, $true)).Count | Should -Be 0
        @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Start-JoinDomainJob' }, $true)).Count | Should -Be 1
    }
}

Describe 'TC-12 khong hoi quy: 4 tep test cu khong bi sua (cac tep nay phai tu chay dat rieng)' {
    It 'tep test cu giu nguyen noi dung (SHA-256 bo CR): <F>' -ForEach @(
        @{ F = 'OfficeDQM.Tests.ps1'; H = '75fa1e1afe9b5307b1cef86eb89119c6f4cf287cdcee070f8a2a03a4a0c04560' }
        @{ F = 'OfficeDQM.Gui.Tests.ps1'; H = 'daa175d4b326d2c2416334b9926e6c57d2738cbd4aa88b879cb2541483065fcd' }
        @{ F = 'OfficeDQM.GuiLogic.PortType.Tests.ps1'; H = '06fffba8ff96c4c16125dd164ef55641a8549bcd2ffbc4124ea843621d50367f' }
        @{ F = 'OfficeDQM.Launcher.Tests.ps1'; H = '8d4994bee4b6e7d2b6707c6c6f6acbe336bbd58c92d9931e2515a74e2bb67d8d' }
    ) {
        Get-NormalizedHash -Path (Join-Path $PSScriptRoot $F) | Should -Be $H -Because "khong duoc sua $F (HOM-445 TC-12)"
    }
}

Describe 'TC-1/TC-12 tep di kem: mau cau hinh, .gitignore, README' {
    BeforeAll {
        $script:readme = Get-Content -LiteralPath (Join-Path $script:Root 'README.md') -Raw -Encoding UTF8
        $m = [regex]::Match($script:readme, '(?ms)^#{1,4}\s*[^\r\n]*Join Domain[^\r\n]*\r?\n(?<body>.*?)(?=^#{1,3}\s|\z)')
        $script:joinSection = if ($m.Success) { $m.Groups['body'].Value } else { '' }
    }
    It 'co domain.config.example.json hop le: chi JoinDomain = corp.example.local (khong co domain that)' {
        $p = Join-Path $script:Root 'domain.config.example.json'
        Test-Path -LiteralPath $p | Should -BeTrue
        $j = Get-Content -LiteralPath $p -Raw -Encoding UTF8 | ConvertFrom-Json
        $j.JoinDomain | Should -Be 'corp.example.local'
        @($j.PSObject.Properties.Name) | Should -Be @('JoinDomain')
        Test-JoinDomainName -Name $j.JoinDomain | Should -BeTrue
    }
    It '.gitignore co dong domain.config.json (rieng mot dong, nguyen van)' {
        @(Get-Content -LiteralPath (Join-Path $script:Root '.gitignore') | ForEach-Object { $_.Trim() }) | Should -Contain 'domain.config.json'
    }
    It 'README co muc tab Join Domain: domain.config.json tu mau, khong nam trong git, khong luu mat khau, can quyen admin' {
        $script:joinSection | Should -Not -BeNullOrEmpty
        $script:joinSection | Should -Match 'domain\.config\.example\.json'
        $script:joinSection | Should -Match 'domain\.config\.json'
        $script:joinSection | Should -Match '(?i)\.gitignore|không (?:nằm|được đưa|commit)[^\r\n]*git|không đưa lên git'
        $script:joinSection | Should -Match '(?i)không lưu'
        $script:joinSection | Should -Match '(?i)(quyền (admin|quản trị)|Administrator)'
        $script:joinSection | Should -Match '(?i)khởi động lại'
    }
    It 'README khuyen dung tai khoan chi co quyen them may vao domain (khong bat buoc) va khong phat mat khau cho nhan vien' {
        $script:joinSection | Should -Match '(?i)quyền thêm máy'
        $script:joinSection | Should -Match '(?i)khuyên|nên'
        $script:joinSection | Should -Match '(?i)không (?:bắt buộc|phát)'
    }
    It 'README khong chua IPv4 rieng (10.x, 192.168.x, 172.16-31.x) trong muc Join Domain va khong chua domain that' {
        $script:joinSection | Should -Not -BeNullOrEmpty
        $script:joinSection | Should -Not -Match '\b(?:10\.\d{1,3}\.\d{1,3}\.\d{1,3}|192\.168\.\d{1,3}\.\d{1,3}|172\.(?:1[6-9]|2\d|3[01])\.\d{1,3}\.\d{1,3})\b'
        $script:joinSection | Should -Not -Match '(?i)\b(?!corp\.example\.local|example\.local|corp\.local|other\.local)[a-z0-9-]+\.(?:local|lan|corp|internal)\b'
    }
    It 'khong co tep nao trong kho (tru .git, tests/) chua domain that: moi chuoi *.local trong Gui/, README, tep mau chi thuoc danh sach gia' {
        $allowed = @('corp.example.local', 'example.local', 'corp.local', 'other.local', 'kms.congty.local', 'a-b.c1.local', 'a1-b2-c3.example.local')
        $files = @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'Gui') -File) + @(Get-Item -LiteralPath (Join-Path $script:Root 'README.md'), (Join-Path $script:Root 'domain.config.example.json') -ErrorAction SilentlyContinue)
        foreach ($f in $files) {
            $t = [IO.File]::ReadAllText($f.FullName)
            foreach ($m in [regex]::Matches($t, '(?i)\b[a-z0-9][a-z0-9.-]*\.local\b')) {
                $v = $m.Value.ToLowerInvariant()
                ($allowed -contains $v -or $v -match '^(?:.+\.)?(?:example|congty)\.local$' -or $v -eq 'corp.local') | Should -BeTrue -Because "$($f.Name): $v"
            }
        }
    }
}

Describe 'TC-14-like tep moi hop le (AST, BOM, khong ky thuat ne AV)' {
    It 'mo-dun Join Domain: parse khong loi, co BOM UTF-8 (co ky tu ngoai ASCII), khong ky thuat ne AV/tai ma, tuong thich 5.1 (khong ?. ?? && ternary)' {
        Test-Path -LiteralPath $script:ModulePath | Should -BeTrue
        $errs = $null; $tok = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($script:ModulePath, [ref]$tok, [ref]$errs)
        @($errs).Count | Should -Be 0
        $bytes = [IO.File]::ReadAllBytes($script:ModulePath)
        @($bytes | Where-Object { $_ -gt 127 }).Count | Should -BeGreaterThan 0
        ($bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) | Should -BeTrue
        $t = Get-Content -LiteralPath $script:ModulePath -Raw -Encoding UTF8
        foreach ($bad in 'EncodedCommand', 'FromBase64String', 'Invoke-Expression', '\biex\b', 'Add-Type\s+(-TypeDefinition|-MemberDefinition)', 'WindowStyle\s+Hidden', 'DownloadString', 'DownloadFile') { $t | Should -Not -Match $bad }
        $t | Should -Match '#Requires -Version 5\.1'
        @($tok | Where-Object { $_.Kind -in 'QuestionDot', 'QuestionQuestion', 'AndAnd', 'OrOr', 'QuestionMark' }).Count | Should -Be 0
    }
    It 'GUI: van parse khong loi, van co BOM, khong them Anchor, giu dung 15 Set-GuiRect' {
        $errs = $null; $tok = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:GuiPath, [ref]$tok, [ref]$errs)
        @($errs).Count | Should -Be 0
        $bytes = [IO.File]::ReadAllBytes($script:GuiPath)
        ($bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) | Should -BeTrue
        @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Set-GuiRect' }, $true)).Count | Should -Be 15
        (Get-Content -LiteralPath $script:GuiPath -Raw -Encoding UTF8) | Should -Match 'OfficeDQM\.JoinDomain\.psm1'
    }
    It 'khong sua loi src/OfficeDQM.psm1 (SHA-256 bo CR bang nhanh goc a36ae4e)' {
        Get-NormalizedHash -Path (Join-Path $script:Root 'src/OfficeDQM.psm1') | Should -Be '8b0c7cab0eec9672f873136e4f410d30c3b7c591f4e71729545b2143b6a47abe'
    }
}
