BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\src\OfficeDQM.psm1') -Force
}

Describe 'Test-KmsHostName' {
    It 'chap nhan ten mien va IPv4' -ForEach @('kms.corp.local', '10.0.0.5', 'kms01') {
        Test-KmsHostName -Name $_ | Should -BeTrue
    }
    It 'tu choi ky tu nguy hiem' -ForEach @('a b', 'x;calc', 'host&cmd', '', '-bad', 'bad-', 'a/b', 'a"b') {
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
    It 'DryRun cai M365 + Visio khong can nguon local va khong goi mang' {
        $r = Invoke-OfficeReset -Steps Install -AddOn Visio -DryRun -LogFolder $TestDrive
        $r.Success | Should -BeTrue
        (Get-Content -LiteralPath $r.LogFile -Raw) | Should -Match 'DRY-RUN\] Se chay: .*/configure'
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
