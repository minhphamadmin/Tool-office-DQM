BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\src\OfficeDQM.psm1') -Force
}

Describe 'Test-KmsHostName' {
    It 'chap nhan ten mien va IPv4' -ForEach @('kms.corp.local', '10.0.0.5', 'kms01') {
        Test-KmsHostName -Name $_ | Should -BeTrue
    }
    It 'tu choi ky tu nguy hiem va IPv6 (khong ho tro)' -ForEach @('a b', 'x;calc', 'host&cmd', '', '-bad', 'bad-', 'a/b', 'a"b', '2001:db8::1') {
        Test-KmsHostName -Name $_ | Should -BeFalse
    }
}

Describe 'New-OdtConfigXml' {
    It 'khong co SourcePath/AllowCdnFallback: ODT tu tai tu Microsoft CDN' {
        foreach ($args_ in @(@{ Suite = 'M365' }, @{ Suite = 'LTSC' }, @{ Suite = 'None'; AddOn = 'Visio' })) {
            $x = [xml](New-OdtConfigXml @args_)
            $x.Configuration.Add.HasAttribute('SourcePath') | Should -BeFalse
            $x.Configuration.Add.HasAttribute('AllowCdnFallback') | Should -BeFalse
        }
    }
    It 'mac dinh: Microsoft 365 Apps Retail, kenh Current, 64-bit, khong PIDKEY' {
        $x = [xml](New-OdtConfigXml)
        $x.Configuration.Add.Channel | Should -Be 'Current'
        $x.Configuration.Add.OfficeClientEdition | Should -Be '64'
        $x.Configuration.Add.Product.ID | Should -Be 'O365ProPlusRetail'
        $x.Configuration.Add.Product.HasAttribute('PIDKEY') | Should -BeFalse
    }
    It 'M365 + Visio/Project Volume: cung kenh voi M365, add-on co GVLK' {
        $x = [xml](New-OdtConfigXml -Suite M365 -Edition 2021 -AddOn Visio, Project -Channel MonthlyEnterprise)
        $x.Configuration.Add.Channel | Should -Be 'MonthlyEnterprise'
        $ids = $x.Configuration.Add.Product | ForEach-Object { $_.ID }
        $ids | Should -Be @('O365ProPlusRetail', 'VisioPro2021Volume', 'ProjectPro2021Volume')
        ($x.Configuration.Add.Product | Where-Object ID -eq 'ProjectPro2021Volume').PIDKEY | Should -Be 'FTNWT-C6WBT-8HMGF-K9PRX-QV9H8'
        ($x.Configuration.Add.Product | Where-Object ID -eq 'VisioPro2021Volume').PIDKEY | Should -Be 'KNH8D-FGHT4-T8RK3-CTDYJ-K2HT4'
    }
    It 'LTSC 2021 dung kenh PerpetualVL2021 va GVLK dung san pham' {
        $x = [xml](New-OdtConfigXml -Suite LTSC -Edition 2021 -AddOn Visio, Project)
        $x.Configuration.Add.Channel | Should -Be 'PerpetualVL2021'
        $ids = $x.Configuration.Add.Product | ForEach-Object { $_.ID }
        $ids | Should -Be @('ProPlus2021Volume', 'VisioPro2021Volume', 'ProjectPro2021Volume')
    }
    It 'LTSC 2024 dung kenh PerpetualVL2024' {
        $x = [xml](New-OdtConfigXml -Suite LTSC -Edition 2024)
        $x.Configuration.Add.Channel | Should -Be 'PerpetualVL2024'
        $x.Configuration.Add.Product.ID | Should -Be 'ProPlus2024Volume'
    }
    It 'LTSC tu choi kenh khac kenh Perpetual' {
        { New-OdtConfigXml -Suite LTSC -Edition 2021 -Channel Current } | Should -Throw '*PerpetualVL2021*'
    }
    It 'M365 tu choi kenh la' {
        { New-OdtConfigXml -Suite M365 -Channel Foo } | Should -Throw '*khong hop le*'
    }
    It 'Suite None can it nhat mot AddOn; chi Visio mac dinh kenh Perpetual' {
        { New-OdtConfigXml -Suite None } | Should -Throw '*AddOn*'
        ([xml](New-OdtConfigXml -Suite None -Edition 2024 -AddOn Project)).Configuration.Add.Channel | Should -Be 'PerpetualVL2024'
    }
    It 'Version dung dinh dang moi duoc them vao, sai dinh dang bi tu choi' {
        ([xml](New-OdtConfigXml -Version '16.0.17328.20162' -Channel Current)).Configuration.Add.Version | Should -Be '16.0.17328.20162'
        ([xml](New-OdtConfigXml)).Configuration.Add.HasAttribute('Version') | Should -BeFalse
        { New-OdtConfigXml -Version '16.0; calc' } | Should -Throw
    }
    It 'Architecture 32 duoc ghi vao OfficeClientEdition' {
        ([xml](New-OdtConfigXml -Architecture 32)).Configuration.Add.OfficeClientEdition | Should -Be '32'
    }
    It 'Language: nhieu ngon ngu, MatchOS co Fallback, gia tri la bi tu choi' {
        $x = [xml](New-OdtConfigXml -Language vi-vn, en-us)
        @($x.Configuration.Add.Product.Language).ID | Should -Be @('vi-vn', 'en-us')
        $m = [xml](New-OdtConfigXml -Language MatchOS)
        $m.Configuration.Add.Product.Language.Fallback | Should -Be 'en-us'
        { New-OdtConfigXml -Language 'en-us"/><x' } | Should -Throw
    }
    It 'Display None mac dinh, Full khi -ShowUI' {
        ([xml](New-OdtConfigXml)).Configuration.Display.Level | Should -Be 'None'
        ([xml](New-OdtConfigXml -ShowUI)).Configuration.Display.Level | Should -Be 'Full'
    }
    It 'ExcludeApp chi ap dung cho bo ung dung chinh, khong cho Visio/Project; ID la bi tu choi' {
        $x = [xml](New-OdtConfigXml -AddOn Visio -ExcludeApp Groove, Lync)
        @(($x.Configuration.Add.Product | Where-Object ID -eq 'O365ProPlusRetail').ExcludeApp).Count | Should -Be 2
        ($x.Configuration.Add.Product | Where-Object ID -eq 'VisioPro2021Volume').ExcludeApp | Should -BeNullOrEmpty
        { New-OdtConfigXml -ExcludeApp 'Word"/>' } | Should -Throw
    }
    It 'khong co khai bao encoding (file duoc ghi UTF-8, khai bao utf-16 se lech)' {
        (New-OdtConfigXml) | Should -Not -Match '<\?xml'
    }
    It 'escape ky tu XML trong LogPath' {
        $s = New-OdtConfigXml -LogPath 'D:\a&b"<c>'
        { [xml]$s } | Should -Not -Throw
        ([xml]$s).Configuration.Logging.Path | Should -Be 'D:\a&b"<c>'
    }
}

Describe 'Get-OdtDownloadUrl' {
    It 'lay link officedeploymenttool_*.exe tren download.microsoft.com' {
        $html = '<a href="https://download.microsoft.com/download/6c1eeb25-cf8b-41d9-8d0d-cc1dbc032140/officedeploymenttool_20527-20150.exe">x</a>'
        Get-OdtDownloadUrl -Html $html | Should -Be 'https://download.microsoft.com/download/6c1eeb25-cf8b-41d9-8d0d-cc1dbc032140/officedeploymenttool_20527-20150.exe'
    }
    It 'bo qua host la hoac khong co link' {
        Get-OdtDownloadUrl -Html '<a href="https://evil.example/download/x/officedeploymenttool_1-2.exe">x</a>' | Should -BeNullOrEmpty
        Get-OdtDownloadUrl -Html 'http://download.microsoft.com/download/x/officedeploymenttool_1-2.exe' | Should -BeNullOrEmpty
        Get-OdtDownloadUrl -Html '' | Should -BeNullOrEmpty
    }
}

Describe 'Test-OsppKmsProduct' {
    It 'nhan ra san pham Volume KMS va bo qua Microsoft 365' {
        $vl = [pscustomobject]@{ Name = 'Office 21, Office21VisioPro2021R_KMS_Client edition'; Description = 'Office 21, RETAIL(KMS_Client) channel' }
        $m365 = [pscustomobject]@{ Name = 'Office 16, Office16O365ProPlusR_Subscription edition'; Description = 'Office 16, TIMEBASED_SUB channel' }
        Test-OsppKmsProduct -Item $vl | Should -BeTrue
        Test-OsppKmsProduct -Item $m365 | Should -BeFalse
    }
}

Describe 'ConvertFrom-OsppStatus' {
    It 'doc hai san pham, trang thai va 5 ky tu cuoi' {
        $out = @(
            '---Processing--------------------------'
            '---------------------------------------'
            'PRODUCT ID: 00000-00000-000-000000-03-1033-0000.0000-0000000'
            'SKU ID: 47f3b983-7c53-4d45-abc6-bcd91e2dd90a'
            'LICENSE NAME: Office 21, Office21ProPlus2021R_KMS_Client edition'
            'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel'
            'LICENSE STATUS:  ---LICENSED---'
            'Last 5 characters of installed product key: 6F7TH'
            '---------------------------------------'
            'LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition'
            'LICENSE STATUS:  ---NOTIFICATIONS---'
            'ERROR CODE: 0xC004F074'
            'Last 5 characters of installed product key: K2HT4'
            '---------------------------------------'
            '---Exiting-----------------------------'
        )
        $r = @(ConvertFrom-OsppStatus -Output $out)
        $r.Count | Should -Be 2
        $r[0].Status | Should -Be 'LICENSED'
        $r[0].Last5 | Should -Be '6F7TH'
        $r[1].Status | Should -Be 'NOTIFICATIONS'
        $r[1].ErrorCode | Should -Be '0xC004F074'
    }
    It 'tra mang rong khi khong co san pham' {
        @(ConvertFrom-OsppStatus -Output @('---Processing---', '---Exiting---')).Count | Should -Be 0
    }
}

Describe 'SaRA output' {
    It 'doc ma 00 thanh Done' {
        $p = ConvertFrom-SaraOutput -Output @('Starting', '00: Successfully completed this scenario.')
        $p.Code | Should -Be 0
        Get-SaraResultKind -Code $p.Code -ExitCode 0 | Should -Be 'Done'
    }
    It 'ma 68 la khong co gi de go, khong phai loi' {
        $p = ConvertFrom-SaraOutput -Output @('68: We could not find any Office version.')
        Get-SaraResultKind -Code $p.Code -ExitCode 68 | Should -Be 'NothingToRemove'
    }
    It 'ma 06 va 10 duoc nhan dang rieng' {
        Get-SaraResultKind -Code 6 -ExitCode 6 | Should -Be 'OfficeRunning'
        Get-SaraResultKind -Code 10 -ExitCode 10 | Should -Be 'NotElevated'
    }
    It 'ma 09 la loi' {
        Get-SaraResultKind -Code 9 -ExitCode 9 | Should -Be 'Failed'
    }
    It 'khong co dong ma thi dung exit code' {
        $p = ConvertFrom-SaraOutput -Output @('khong co ma')
        $p.Code | Should -BeNullOrEmpty
        Get-SaraResultKind -Code $p.Code -ExitCode 0 | Should -Be 'Done'
        Get-SaraResultKind -Code $p.Code -ExitCode 1 | Should -Be 'Failed'
    }
}

Describe 'Invoke-OfficeReset tham so' {
    It 'thieu -KmsHost khi chay buoc Activate thi bao loi' {
        { Invoke-OfficeReset -Steps Activate -AddOn Visio -DryRun -LogFolder $TestDrive } | Should -Throw '*KmsHost*'
    }
    It 'Microsoft 365 thuan (khong AddOn) bo qua Activate, khong can -KmsHost' {
        $r = Invoke-OfficeReset -Steps Activate -DryRun -LogFolder $TestDrive
        $r.Success | Should -BeTrue
        @($r.Steps).Count | Should -Be 0
    }
    It 'kiem tra tham so cai dat ngay tu dau (kenh sai) truoc khi go gi' {
        { Invoke-OfficeReset -Steps RemoveKeys, Install -Suite LTSC -Channel Current -DryRun -LogFolder $TestDrive } | Should -Throw '*PerpetualVL2021*'
    }
    It 'DryRun cai M365 + Visio: khong can nguon local, khong goi mang, khong ghi file nao' {
        $sink = [System.Collections.Generic.List[string]]::new()
        $logDir = Join-Path $TestDrive 'dry-logs'
        $r = Invoke-OfficeReset -Steps Install -AddOn Visio -DryRun -LogFolder $logDir -LogSink { param($lvl, $msg) $sink.Add($msg) }
        $r.Success | Should -BeTrue
        $r.LogFile | Should -BeNullOrEmpty
        Test-Path -LiteralPath $logDir | Should -BeFalse
        ($sink -join "`n") | Should -Match 'Se chay: .*/configure'
        ($sink -join "`n") | Should -Match 'VisioPro2021Volume'
    }
}

Describe 'Test-KmsConnection' {
    It 'tra ve true khi co server dang lang nghe' {
        $l = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
        $l.Start()
        try { Test-KmsConnection -KmsHost '127.0.0.1' -KmsPort ($l.LocalEndpoint.Port) -TimeoutMs 3000 | Should -BeTrue }
        finally { $l.Stop() }
    }
    It 'tra ve false khi cong dong (khong nem loi)' {
        $l = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
        $l.Start(); $port = $l.LocalEndpoint.Port; $l.Stop()
        Test-KmsConnection -KmsHost '127.0.0.1' -KmsPort $port -TimeoutMs 3000 | Should -BeFalse
    }
    It 'tra ve false khi ten may khong phan giai duoc' {
        Test-KmsConnection -KmsHost 'khong-ton-tai.invalid' -KmsPort 1688 -TimeoutMs 3000 | Should -BeFalse
    }
}

Describe 'Assert-DqmKmsReachable' {
    BeforeAll {
        $l = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
        $l.Start(); $script:deadPort = $l.LocalEndpoint.Port; $l.Stop()
        Initialize-DqmLog -Folder $TestDrive | Out-Null
    }
    It 'nem loi tieng Viet ro rang khi KMS khong ket noi duoc (khong DryRun)' {
        InModuleScope OfficeDQM -Parameters @{ port = $script:deadPort } {
            param($port)
            $script:DryRun = $false
            { Assert-DqmKmsReachable -KmsHost '127.0.0.1' -KmsPort $port } |
                Should -Throw "Khong ket noi duoc toi KMS noi bo 127.0.0.1:${port}, kiem tra mang/tuong lua truoc khi kich hoat."
        }
    }
    It 'khong nem loi khi KMS dang lang nghe' {
        $l = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
        $l.Start()
        try {
            InModuleScope OfficeDQM -Parameters @{ port = $l.LocalEndpoint.Port } {
                param($port)
                $script:DryRun = $false
                { Assert-DqmKmsReachable -KmsHost '127.0.0.1' -KmsPort $port } | Should -Not -Throw
            }
        }
        finally { $l.Stop() }
    }
    It 'DryRun khong ket noi that (cong dong van khong loi)' {
        InModuleScope OfficeDQM -Parameters @{ port = $script:deadPort } {
            param($port)
            $script:DryRun = $true
            try { { Assert-DqmKmsReachable -KmsHost '127.0.0.1' -KmsPort $port } | Should -Not -Throw }
            finally { $script:DryRun = $false }
        }
    }
}

Describe 'Invoke-OfficeReset kiem tra KmsHost som' {
    It 'tu choi KmsHost co ky tu nguy hiem ngay tu dau' {
        { Invoke-OfficeReset -Steps Activate -AddOn Visio -KmsHost 'x;calc' -DryRun -LogFolder $TestDrive } | Should -Throw '*khong hop le*'
    }
    It 'tu choi cong ngoai khoang ngay tu dau' {
        { Invoke-OfficeReset -Steps Activate -AddOn Visio -KmsHost 'kms01' -KmsPort 70000 -DryRun -LogFolder $TestDrive } | Should -Throw '*Cong KMS khong hop le*'
    }
}

Describe 'ConvertTo-QuotedArgument' {
    It 'giu nguyen doi so khong co khoang trang' {
        ConvertTo-QuotedArgument -Value '/dstatus' | Should -Be '/dstatus'
    }
    It 'bao ngoac kep duong dan co khoang trang' {
        ConvertTo-QuotedArgument -Value 'C:\Program Files\Microsoft Office\ospp.vbs' | Should -Be '"C:\Program Files\Microsoft Office\ospp.vbs"'
    }
    It 'nhan doi dau gach cheo cuoi khi quote' {
        ConvertTo-QuotedArgument -Value 'C:\My Dir\' | Should -Be '"C:\My Dir\\"'
    }
    It 'escape dau nhay kep ben trong' {
        ConvertTo-QuotedArgument -Value 'a "b" c' | Should -Be '"a \"b\" c"'
    }
}

Describe 'Invoke-NativeCommand' -Skip:($IsWindows -eq $false -and -not (Test-Path /bin/sh)) {
    It 'truyen dung doi so co khoang trang, bat stdout va exit code' -Skip:($IsWindows) {
        Initialize-DqmLog -Folder $TestDrive | Out-Null
        $r = Invoke-NativeCommand -FilePath /bin/sh -ArgumentList @('-c', 'echo hello world; exit 3') -TimeoutSec 20
        $r.ExitCode | Should -Be 3
        $r.Output | Should -Contain 'hello world'
    }
    It 'dung tien trinh khi qua thoi gian' -Skip:($IsWindows) {
        Initialize-DqmLog -Folder $TestDrive | Out-Null
        $r = Invoke-NativeCommand -FilePath /bin/sleep -ArgumentList @('30') -TimeoutSec 2
        $r.TimedOut | Should -BeTrue
    }
}

Describe 'ConvertFrom-OsppActOutput' {
    It 'doc ket qua tung san pham: thanh cong / that bai kem ma loi' {
        $out = @(
            'LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition'
            'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel'
            '<Product activation successful>'
            'LICENSE NAME: Office 21, Office21ProjectPro2021R_KMS_Client edition'
            '<Product activation failed>'
            'ERROR CODE: 0xC004F074'
        )
        $r = @(ConvertFrom-OsppActOutput -Output $out)
        $r.Count | Should -Be 2
        $r[0].Result | Should -Be 'Success'
        $r[1].Result | Should -Be 'Failed'
        $r[1].ErrorCode | Should -Be '0xC004F074'
    }
    It 'khong co dong nao thi tra mang rong' {
        @(ConvertFrom-OsppActOutput -Output @('---Processing---')).Count | Should -Be 0
    }
}

Describe 'Test-SaraExpired' {
    It 'qua 90 ngay la het han, dung 90 ngay thi chua' {
        $now = [datetime]'2026-12-01'
        Test-SaraExpired -BuildDate $now.AddDays(-91) -Now $now | Should -BeTrue
        Test-SaraExpired -BuildDate $now.AddDays(-90) -Now $now | Should -BeFalse
        Test-SaraExpired -BuildDate $now.AddDays(-1) -Now $now | Should -BeFalse
    }
}

Describe 'Assert-MicrosoftSigned' {
    # Get-AuthenticodeSignature chi co tren Windows: tao ham gia trong module de mo phong ket qua.
    BeforeEach {
        $script:f = Join-Path $TestDrive 'x.exe'
        Set-Content -LiteralPath $script:f -Value 'x'
    }
    AfterEach { InModuleScope OfficeDQM { Remove-Item Function:\Get-AuthenticodeSignature -ErrorAction SilentlyContinue } }
    It 'chap nhan chu ky Valid cua Microsoft Corporation' {
        InModuleScope OfficeDQM -Parameters @{ f = $script:f } {
            param($f)
            function Get-AuthenticodeSignature { param($LiteralPath) [pscustomobject]@{ Status = 'Valid'; SignerCertificate = [pscustomobject]@{ Subject = 'CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond' } } }
            { Assert-MicrosoftSigned -Path $f } | Should -Not -Throw
        }
    }
    It 'tu choi file khong co chu ky hop le' {
        InModuleScope OfficeDQM -Parameters @{ f = $script:f } {
            param($f)
            function Get-AuthenticodeSignature { param($LiteralPath) [pscustomobject]@{ Status = 'HashMismatch'; SignerCertificate = $null } }
            { Assert-MicrosoftSigned -Path $f } | Should -Throw '*chu ky so hop le*'
        }
    }
    It 'tu choi chu ky hop le nhung khong phai Microsoft' {
        InModuleScope OfficeDQM -Parameters @{ f = $script:f } {
            param($f)
            function Get-AuthenticodeSignature { param($LiteralPath) [pscustomobject]@{ Status = 'Valid'; SignerCertificate = [pscustomobject]@{ Subject = 'CN=Evil Ltd, O=Evil Ltd' } } }
            { Assert-MicrosoftSigned -Path $f } | Should -Throw '*Microsoft Corporation ky*'
        }
    }
    It 'Get-OdtSetup voi -SetupExe khong ky thi tu choi, khong chay' {
        InModuleScope OfficeDQM -Parameters @{ f = $script:f } {
            param($f)
            function Get-AuthenticodeSignature { param($LiteralPath) [pscustomobject]@{ Status = 'NotSigned'; SignerCertificate = $null } }
            { Get-OdtSetup -SetupExe $f -WorkFolder $env:TEMP } | Should -Throw '*chu ky so hop le*'
        }
    }
}

Describe 'Invoke-OfficeReset dieu phoi (mock cac buoc)' {
    BeforeEach {
        $script:calls = [System.Collections.Generic.List[string]]::new()
        InModuleScope OfficeDQM -Parameters @{ calls = $script:calls } {
            param($calls)
            $script:testCalls = $calls
            Mock Test-IsAdministrator { $true }
            Mock Assert-DqmKmsReachable { $script:testCalls.Add('Preflight-KMS') }
            Mock Assert-DqmInternet {
                $script:testCalls.Add('Preflight-Internet'); $script:lastInternet = @{ Cdn = [bool]$NeedOfficeCdn; Odt = [bool]$NeedOdtDownload; Sara = [bool]$NeedSaraDownload }
            }
            Mock Get-SaraCmd { $script:testCalls.Add('Prep-SaRA'); 'GetHelpCmd.exe' }
            Mock Get-OdtSetup { $script:testCalls.Add('Prep-ODT'); 'setup.exe' }
            Mock Invoke-DqmRemoveKeys { $script:testCalls.Add('RemoveKeys') }
            Mock Invoke-DqmOfficeCleanup { $script:testCalls.Add('Cleanup') }
            Mock Invoke-DqmOfficeInstall { $script:testCalls.Add('Install') }
            Mock Invoke-DqmOfficeActivate { $script:testCalls.Add('Activate') }
        }
    }
    It 'chay dung thu tu 4 buoc, preflight KMS + Internet truoc buoc pha huy dau tien' {
        $r = Invoke-OfficeReset -AddOn Visio -KmsHost kms01 -LogFolder $TestDrive
        $r.Success | Should -BeTrue
        ($script:calls -join ',') | Should -Be 'Preflight-KMS,Preflight-Internet,Prep-SaRA,Prep-ODT,RemoveKeys,Cleanup,Install,Activate'
    }
    It 'thu tu co dinh ke ca khi nguoi dung nhap -Steps lon xon' {
        $null = Invoke-OfficeReset -Steps Activate, Install, RemoveKeys -AddOn Visio -KmsHost kms01 -LogFolder $TestDrive
        ($script:calls -join ',') | Should -Be 'Preflight-KMS,Preflight-Internet,Prep-ODT,RemoveKeys,Install,Activate'
    }
    It 'KMS khong toi duoc: dung truoc khi go key/Office/cai (khong buoc nao chay)' {
        InModuleScope OfficeDQM { Mock Assert-DqmKmsReachable { throw 'KMS chet' } }
        { Invoke-OfficeReset -AddOn Visio -KmsHost kms01 -LogFolder $TestDrive } | Should -Throw '*KMS chet*'
        ($script:calls -join ',') | Should -Be ''
    }
    It 'Internet toi Microsoft khong toi duoc: dung truoc cac buoc pha huy' {
        InModuleScope OfficeDQM { Mock Assert-DqmInternet { throw 'Khong ket noi duoc toi Microsoft' } }
        { Invoke-OfficeReset -AddOn Visio -KmsHost kms01 -LogFolder $TestDrive } | Should -Throw '*Microsoft*'
        ($script:calls -join ',') | Should -Not -Match 'RemoveKeys|Cleanup|Install|Activate'
    }
    It 'tai/kiem tra SaRA + ODT (chuan bi) loi: dung truoc khi go key/Office, khong buoc pha huy nao chay' {
        InModuleScope OfficeDQM { Mock Get-SaraCmd { throw 'SaRA khong co chu ky hop le' } }
        { Invoke-OfficeReset -AddOn Visio -KmsHost kms01 -LogFolder $TestDrive } | Should -Throw '*SaRA*'
        ($script:calls -join ',') | Should -Not -Match 'RemoveKeys|Cleanup|Install|Activate'
        $script:calls | Should -Not -Contain 'RemoveKeys'
    }
    It 'ODT chuan bi loi: cung dung truoc buoc pha huy' {
        InModuleScope OfficeDQM { Mock Get-OdtSetup { throw 'ODT khong co chu ky hop le' } }
        { Invoke-OfficeReset -AddOn Visio -KmsHost kms01 -LogFolder $TestDrive } | Should -Throw '*ODT*'
        $script:calls | Should -Not -Contain 'RemoveKeys'
    }
    It 'preflight Internet bao dung host can tai: SaRA + ODT; co -SetupExe/-SaraPath thi khong doi tai' {
        $null = Invoke-OfficeReset -LogFolder $TestDrive
        InModuleScope OfficeDQM { $script:lastInternet.Odt | Should -BeTrue; $script:lastInternet.Sara | Should -BeTrue }
        $f = Join-Path $TestDrive 'x.exe'; Set-Content -LiteralPath $f -Value 'x'
        $null = Invoke-OfficeReset -SetupExe $f -SaraPath $f -LogFolder $TestDrive
        InModuleScope OfficeDQM { $script:lastInternet.Odt | Should -BeFalse; $script:lastInternet.Sara | Should -BeFalse }
    }
    It 'chi Cleanup (khong Install): preflight khong doi officecdn, chi host tai SaRA' {
        $null = Invoke-OfficeReset -Steps Cleanup -LogFolder $TestDrive
        InModuleScope OfficeDQM { $script:lastInternet.Cdn | Should -BeFalse; $script:lastInternet.Sara | Should -BeTrue; $script:lastInternet.Odt | Should -BeFalse }
    }
    It 'co Install: preflight doi officecdn' {
        $null = Invoke-OfficeReset -Steps Install -LogFolder $TestDrive
        InModuleScope OfficeDQM { $script:lastInternet.Cdn | Should -BeTrue }
    }
    It 'dung o buoc loi dau tien: Cleanup loi thi Install/Activate khong chay, Success = false' {
        InModuleScope OfficeDQM { Mock Invoke-DqmOfficeCleanup { throw 'SaRA loi' } }
        $r = Invoke-OfficeReset -AddOn Visio -KmsHost kms01 -LogFolder $TestDrive
        $r.Success | Should -BeFalse
        ($script:calls -join ',') | Should -Be 'Preflight-KMS,Preflight-Internet,Prep-SaRA,Prep-ODT,RemoveKeys'
        (@($r.Steps) | Where-Object { -not $_.Success }).Step | Should -Be 'Cleanup'
    }
    It 'M365 thuan: khong preflight KMS, khong chay Activate' {
        $null = Invoke-OfficeReset -LogFolder $TestDrive
        ($script:calls -join ',') | Should -Be 'Preflight-Internet,Prep-SaRA,Prep-ODT,RemoveKeys,Cleanup,Install'
    }
}

Describe 'Invoke-DqmOfficeActivate (mock ospp)' {
    BeforeEach {
        InModuleScope OfficeDQM {
            $script:DryRun = $false
            Mock Write-DqmLog { }
            Mock Get-DqmCscript { 'cscript' }
            Mock Get-OsppPath { 'C:\x\ospp.vbs' }
            Mock Assert-DqmKmsReachable { }
        }
    }
    It 'thanh cong khi /act bao thanh cong va /dstatus LICENSED (bo qua dong Microsoft 365)' {
        InModuleScope OfficeDQM {
            Mock Invoke-NativeCommand {
                $a = $ArgumentList -join ' '
                $out = switch -Regex ($a) {
                    '/act$' { @('LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel', '<Product activation successful>') }
                    '/dstatus$' { @('LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel', 'LICENSE STATUS:  ---LICENSED---',
                                    'LICENSE NAME: Office 16, Office16O365ProPlusR_Subscription edition', 'LICENSE DESCRIPTION: Office 16, TIMEBASED_SUB channel', 'LICENSE STATUS:  ---NOTIFICATIONS---') }
                    default { @() }
                }
                [pscustomobject]@{ ExitCode = 0; Output = $out; TimedOut = $false; DryRun = $false }
            }
            { Invoke-DqmOfficeActivate -KmsHost kms01 -KmsPort 1688 } | Should -Not -Throw
        }
    }
    It '/act that bai thi bao loi du /dstatus van LICENSED tu lan truoc' {
        InModuleScope OfficeDQM {
            Mock Invoke-NativeCommand {
                $a = $ArgumentList -join ' '
                $out = switch -Regex ($a) {
                    '/act$' { @('LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel', '<Product activation failed>', 'ERROR CODE: 0xC004F074') }
                    '/dstatus$' { @('LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel', 'LICENSE STATUS:  ---LICENSED---') }
                    default { @() }
                }
                [pscustomobject]@{ ExitCode = 0; Output = $out; TimedOut = $false; DryRun = $false }
            }
            { Invoke-DqmOfficeActivate -KmsHost kms01 -KmsPort 1688 } | Should -Throw '*khong kich hoat thanh cong*'
        }
    }
    It '/act khong in dau hieu thanh cong nao cung bi coi la that bai' {
        InModuleScope OfficeDQM {
            Mock Invoke-NativeCommand {
                $a = $ArgumentList -join ' '
                $out = if ($a -match '/dstatus$') { @('LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel', 'LICENSE STATUS:  ---LICENSED---') } else { @() }
                [pscustomobject]@{ ExitCode = 0; Output = $out; TimedOut = $false; DryRun = $false }
            }
            { Invoke-DqmOfficeActivate -KmsHost kms01 -KmsPort 1688 } | Should -Throw '*khong kich hoat thanh cong*'
        }
    }
    It '/act qua thoi gian cho thi bao loi' {
        InModuleScope OfficeDQM {
            Mock Invoke-NativeCommand {
                $to = ($ArgumentList -join ' ') -match '/act$'
                [pscustomobject]@{ ExitCode = $(if ($to) { -1 } else { 0 }); Output = @(); TimedOut = $to; DryRun = $false }
            }
            { Invoke-DqmOfficeActivate -KmsHost kms01 -KmsPort 1688 } | Should -Throw '*qua thoi gian*'
        }
    }
}

Describe 'Invoke-DqmOfficeActivate - nhieu san pham Volume' {
    BeforeEach {
        InModuleScope OfficeDQM {
            $script:DryRun = $false
            Mock Write-DqmLog { }
            Mock Get-DqmCscript { 'cscript' }
            Mock Get-OsppPath { 'C:\x\ospp.vbs' }
            Mock Assert-DqmKmsReachable { }
        }
    }
    It 'Visio Success nhung Project khong co ket qua (Unknown) -> loi, du /dstatus deu LICENSED tu truoc' {
        InModuleScope OfficeDQM {
            Mock Invoke-NativeCommand {
                $a = $ArgumentList -join ' '
                $out = switch -Regex ($a) {
                    '/act$' { @('LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel', '<Product activation successful>',
                                'LICENSE NAME: Office 21, Office21ProjectPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel') }
                    '/dstatus$' { @('LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel', 'LICENSE STATUS:  ---LICENSED---',
                                    'LICENSE NAME: Office 21, Office21ProjectPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel', 'LICENSE STATUS:  ---LICENSED---') }
                    default { @() }
                }
                [pscustomobject]@{ ExitCode = 0; Output = $out; TimedOut = $false; DryRun = $false }
            }
            { Invoke-DqmOfficeActivate -KmsHost kms01 -KmsPort 1688 } | Should -Throw '*khong kich hoat thanh cong het*'
        }
    }
    It 'Visio Success + Project Failed -> loi' {
        InModuleScope OfficeDQM {
            Mock Invoke-NativeCommand {
                $out = if (($ArgumentList -join ' ') -match '/act$') {
                    @('LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel', '<Product activation successful>',
                      'LICENSE NAME: Office 21, Office21ProjectPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel', '<Product activation failed>', 'ERROR CODE: 0xC004F074')
                } else { @() }
                [pscustomobject]@{ ExitCode = 0; Output = $out; TimedOut = $false; DryRun = $false }
            }
            { Invoke-DqmOfficeActivate -KmsHost kms01 -KmsPort 1688 } | Should -Throw '*khong kich hoat thanh cong het*'
        }
    }
    It 'ca hai Success va LICENSED -> khong loi' {
        InModuleScope OfficeDQM {
            Mock Invoke-NativeCommand {
                $a = $ArgumentList -join ' '
                $blocks = @('LICENSE NAME: Office 21, Office21VisioPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel')
                $blocks2 = @('LICENSE NAME: Office 21, Office21ProjectPro2021R_KMS_Client edition', 'LICENSE DESCRIPTION: Office 21, RETAIL(KMS_Client) channel')
                $out = switch -Regex ($a) {
                    '/act$' { $blocks + '<Product activation successful>' + $blocks2 + '<Product activation successful>' }
                    '/dstatus$' { $blocks + 'LICENSE STATUS:  ---LICENSED---' + $blocks2 + 'LICENSE STATUS:  ---LICENSED---' }
                    default { @() }
                }
                [pscustomobject]@{ ExitCode = 0; Output = $out; TimedOut = $false; DryRun = $false }
            }
            { Invoke-DqmOfficeActivate -KmsHost kms01 -KmsPort 1688 } | Should -Not -Throw
        }
    }
}

Describe 'Test-MicrosoftPublisher / Get-DnValue' {
    It 'chap nhan dung O=Microsoft Corporation (ke ca O co ngoac kep, thu tu khac)' -ForEach @(
        'CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond, S=Washington, C=US',
        'O="Microsoft Corporation", CN=Microsoft Corporation',
        'CN=Microsoft Windows, O=Microsoft Corporation',
        'CN=Microsoft Code Signing, OU="Dev, Test", O=Microsoft Corporation, C=US'
    ) {
        Test-MicrosoftPublisher -Subject $_ | Should -BeTrue
    }
    It 'tu choi publisher chi chua chuoi Microsoft Corporation / gia mao' -ForEach @(
        'CN=Evil, O=Not Microsoft Corporation',
        'CN=Evil, O=Microsoft Corporation Ltd',
        'CN=Evil, O=Evil Ltd, OU=O=Microsoft Corporation',
        'CN=O=Microsoft Corporation, O=Evil Ltd',
        'CN=Microsoft Corporation',
        'O=microsoft corporation',
        'CN=Evil, OU="x,O=Microsoft Corporation,y", O=Evil Ltd, C=US',
        'CN="Evil,O=Microsoft Corporation,", O=Evil Ltd',
        'CN=Evil\, O=Microsoft Corporation',
        'CN=Evil, O=Microsoft Corporation, O=Evil Ltd',
        'O=Evil Ltd, O=Microsoft Corporation',
        'CN=Evil, O="Microsoft Corporation',
        'O=Microsoft Corporation, garbage',
        'O=\ Microsoft Corporation',
        'O=Microsoft Corporation\ ',
        ''
    ) {
        Test-MicrosoftPublisher -Subject $_ | Should -BeFalse
    }
    It 'Get-DnValue giu khoang trang da thoat, chi cat khoang trang cu phap' {
        Get-DnValue -Subject 'O=\ X\ , C=US' -Key 'O' | Should -Be ' X '
        Get-DnValue -Subject 'O=  X  , C=US' -Key 'O' | Should -Be 'X'
    }
    It 'Get-DnValue doc dung gia tri co dau phay trong ngoac kep' {
        Get-DnValue -Subject 'CN=x, O="A, B Corp", C=US' -Key 'O' | Should -Be 'A, B Corp'
    }
    It 'Get-DnValue khong lay ,O= nam trong gia tri thuoc tinh khac; "" la dau ngoac kep; khong co key -> $null' {
        Get-DnValue -Subject 'CN=Evil, OU="x,O=Microsoft Corporation,y", O=Evil Ltd' -Key 'O' | Should -Be 'Evil Ltd'
        Get-DnValue -Subject 'CN="a ""q"" b", O=X' -Key 'CN' | Should -Be 'a "q" b'
        Get-DnValue -Subject 'CN=x' -Key 'O' | Should -BeNullOrEmpty
    }
}

Describe 'Assert-MicrosoftSigned - publisher gia mao' {
    AfterEach { InModuleScope OfficeDQM { Remove-Item Function:\Get-AuthenticodeSignature -ErrorAction SilentlyContinue } }
    It 'tu choi O=Not Microsoft Corporation du chu ky Valid' {
        $f = Join-Path $TestDrive 'y.exe'; Set-Content -LiteralPath $f -Value 'x'
        InModuleScope OfficeDQM -Parameters @{ f = $f } {
            param($f)
            function Get-AuthenticodeSignature { param($LiteralPath) [pscustomobject]@{ Status = 'Valid'; SignerCertificate = [pscustomobject]@{ Subject = 'CN=Evil, O=Not Microsoft Corporation' } } }
            { Assert-MicrosoftSigned -Path $f } | Should -Throw '*Microsoft Corporation ky*'
        }
    }
}

Describe 'Get-SaraCmd' {
    BeforeEach {
        $script:exe = Join-Path $TestDrive 'GetHelpCmd.exe'
        Set-Content -LiteralPath $script:exe -Value 'x'
        InModuleScope OfficeDQM { $script:DryRun = $false; Mock Write-DqmLog { } }
    }
    It 'kiem tra chu ky Microsoft tren file SaRA (loi chu ky thi nem loi, khong tra duong dan)' {
        InModuleScope OfficeDQM -Parameters @{ exe = $script:exe } {
            param($exe)
            Mock Assert-MicrosoftSigned { throw 'chu ky khong hop le' }
            { Get-SaraCmd -SaraPath $exe -WorkFolder $env:TEMP } | Should -Throw '*chu ky*'
            Should -Invoke Assert-MicrosoftSigned -Times 1 -Exactly
        }
    }
    It 'file cu hon 90 ngay chi canh bao, KHONG chan (mtime khong phai ngay build)' {
        (Get-Item -LiteralPath $script:exe).LastWriteTime = (Get-Date).AddDays(-206)
        InModuleScope OfficeDQM -Parameters @{ exe = $script:exe } {
            param($exe)
            Mock Assert-MicrosoftSigned { }
            Get-SaraCmd -SaraPath $exe -WorkFolder $env:TEMP | Should -Be $exe
            Should -Invoke Write-DqmLog -ParameterFilter { $Level -eq 'WARN' } -Times 1 -Exactly
        }
    }
    It 'file moi khong canh bao' {
        InModuleScope OfficeDQM -Parameters @{ exe = $script:exe } {
            param($exe)
            Mock Assert-MicrosoftSigned { }
            Get-SaraCmd -SaraPath $exe -WorkFolder $env:TEMP | Should -Be $exe
            Should -Invoke Write-DqmLog -ParameterFilter { $Level -eq 'WARN' } -Times 0 -Exactly
        }
    }
}

Describe 'Get-OdtSetup (tai tu Download Center)' {
    It 'kiem tra chu ky ca goi tai ve lan setup.exe sau giai nen; chu ky goi sai thi dung truoc khi giai nen' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:DryRun = $false
            Mock Write-DqmLog { }
            Mock Invoke-WebRequest {
                if ($OutFile) { Set-Content -LiteralPath $OutFile -Value 'x'; return }
                [pscustomobject]@{ Content = '<a href="https://download.microsoft.com/download/x/officedeploymenttool_1-2.exe">dl</a>' }
            }
            $script:signed = [System.Collections.Generic.List[string]]::new()
            Mock Assert-MicrosoftSigned { $script:signed.Add((Split-Path -Leaf $Path)) }
            Mock Invoke-NativeCommand {
                $dir = ($ArgumentList | Where-Object { $_ -like '/extract:*' }) -replace '^/extract:', ''
                New-Item -ItemType Directory -Path $dir -Force | Out-Null
                Set-Content -LiteralPath (Join-Path $dir 'setup.exe') -Value 'x'
                [pscustomobject]@{ ExitCode = 0; Output = @(); TimedOut = $false; DryRun = $false }
            }
            $exe = Get-OdtSetup -WorkFolder $w
            Split-Path -Leaf $exe | Should -Be 'setup.exe'
            $script:signed | Should -Be @('officedeploymenttool.exe', 'setup.exe')

            Mock Assert-MicrosoftSigned { throw 'goi ODT khong ky' } -ParameterFilter { $Path -like '*officedeploymenttool.exe' }
            Remove-Item -LiteralPath (Join-Path $w 'ODT') -Recurse -Force
            { Get-OdtSetup -WorkFolder $w } | Should -Throw '*goi ODT khong ky*'
            Should -Invoke Invoke-NativeCommand -Times 1 -Exactly
        }
    }
}

Describe 'Assert-DqmInternet' {
    BeforeEach { InModuleScope OfficeDQM { $script:DryRun = $false; Mock Write-DqmLog { } } }
    It 'host khong toi duoc thi nem loi tieng Viet neu ten host' {
        InModuleScope OfficeDQM {
            Mock Test-TcpConnection { $false }
            { Assert-DqmInternet -NeedOfficeCdn } | Should -Throw '*officecdn.microsoft.com*'
        }
    }
    It 'kiem tra du cac host se tai tu do: CDN, trang ODT, download.microsoft.com, aka.ms' {
        InModuleScope OfficeDQM {
            $script:seen = [System.Collections.Generic.List[string]]::new()
            Mock Test-TcpConnection { $script:seen.Add($HostName); $true }
            Assert-DqmInternet -NeedOfficeCdn -NeedOdtDownload -NeedSaraDownload
            $script:seen | Should -Contain 'officecdn.microsoft.com'
            $script:seen | Should -Contain 'www.microsoft.com'
            $script:seen | Should -Contain 'download.microsoft.com'
            $script:seen | Should -Contain 'aka.ms'
        }
    }
    It 'khong co -NeedOfficeCdn (chi tai SaRA): khong dong vao officecdn, chan CDN van khong chan Cleanup' {
        InModuleScope OfficeDQM {
            $script:seen = [System.Collections.Generic.List[string]]::new()
            Mock Test-TcpConnection { $script:seen.Add($HostName); $HostName -ne 'officecdn.microsoft.com' }
            { Assert-DqmInternet -NeedSaraDownload } | Should -Not -Throw
            $script:seen | Should -Not -Contain 'officecdn.microsoft.com'
            $script:seen | Should -Contain 'aka.ms'
        }
    }
    It 'host trang ODT bi chan thi nem loi' {
        InModuleScope OfficeDQM {
            Mock Test-TcpConnection { $HostName -ne 'www.microsoft.com' }
            { Assert-DqmInternet -NeedOdtDownload } | Should -Throw '*www.microsoft.com*'
        }
    }
}

Describe 'Invoke-DqmOfficeInstall - goi truc tiep kiem tra lai Internet' {
    It 'khong co ResolvedSetup: kiem tra Internet roi moi lay ODT; Internet loi thi khong tai/chay gi' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:DryRun = $false
            Mock Write-DqmLog { }
            Mock Assert-DqmInternet { throw 'Khong ket noi duoc toi Microsoft' }
            Mock Get-OdtSetup { 'setup.exe' }
            Mock Invoke-NativeCommand { [pscustomobject]@{ ExitCode = 0; Output = @(); TimedOut = $false; DryRun = $false } }
            { Invoke-DqmOfficeInstall -WorkFolder $w } | Should -Throw '*Microsoft*'
            Should -Invoke Get-OdtSetup -Times 0 -Exactly
            Should -Invoke Invoke-NativeCommand -Times 0 -Exactly
        }
    }
    It 'co ResolvedSetup: khong tai lai ODT nhung VAN kiem tra lai officecdn ngay truoc khi chay setup.exe; CDN loi thi khong chay' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:DryRun = $false
            Mock Write-DqmLog { }
            Mock Assert-DqmInternet { throw 'Khong ket noi duoc toi Microsoft' }
            Mock Get-OdtSetup { 'x' }
            Mock Invoke-NativeCommand { [pscustomobject]@{ ExitCode = 0; Output = @(); TimedOut = $false; DryRun = $false } }
            { Invoke-DqmOfficeInstall -WorkFolder $w -ResolvedSetup 'C:\odt\setup.exe' } | Should -Throw '*Microsoft*'
            Should -Invoke Get-OdtSetup -Times 0 -Exactly
            Should -Invoke Invoke-NativeCommand -Times 0 -Exactly
        }
    }
    It 'co ResolvedSetup, CDN thong: dung luon, khong tai ODT, kiem tra dung officecdn (khong host tai ODT)' {
        InModuleScope OfficeDQM -Parameters @{ w = $TestDrive } {
            param($w)
            $script:DryRun = $false
            Mock Write-DqmLog { }
            Mock Assert-DqmInternet { }
            Mock Get-OdtSetup { 'x' }
            Mock Invoke-NativeCommand { [pscustomobject]@{ ExitCode = 0; Output = @(); TimedOut = $false; DryRun = $false } }
            Invoke-DqmOfficeInstall -WorkFolder $w -ResolvedSetup 'C:\odt\setup.exe'
            Should -Invoke Get-OdtSetup -Times 0 -Exactly
            Should -Invoke Assert-DqmInternet -Times 1 -Exactly -ParameterFilter { $NeedOfficeCdn -and -not $NeedOdtDownload -and -not $NeedSaraDownload }
            Should -Invoke Invoke-NativeCommand -Times 1 -Exactly -ParameterFilter { $FilePath -eq 'C:\odt\setup.exe' }
        }
    }
}
