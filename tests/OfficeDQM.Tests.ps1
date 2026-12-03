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
    It 'LTSC 2021 dung kenh PerpetualVL2021 va GVLK dung san pham' {
        $x = [xml](New-OdtConfigXml -Edition 2021 -Product ProPlus, Visio, Project -SourcePath '\\srv\share')
        $x.Configuration.Add.Channel | Should -Be 'PerpetualVL2021'
        $x.Configuration.Add.SourcePath | Should -Be '\\srv\share'
        $ids = $x.Configuration.Add.Product | ForEach-Object { $_.ID }
        $ids | Should -Be @('ProPlus2021Volume', 'VisioPro2021Volume', 'ProjectPro2021Volume')
        ($x.Configuration.Add.Product | Where-Object ID -eq 'ProjectPro2021Volume').PIDKEY | Should -Be 'FTNWT-C6WBT-8HMGF-K9PRX-QV9H8'
    }
    It 'LTSC 2024 dung kenh PerpetualVL2024' {
        $x = [xml](New-OdtConfigXml -Edition 2024 -Product ProPlus -SourcePath 'D:\o')
        $x.Configuration.Add.Channel | Should -Be 'PerpetualVL2024'
        $x.Configuration.Add.Product.ID | Should -Be 'ProPlus2024Volume'
    }
    It 'khong cai san pham Retail / 365' {
        (New-OdtConfigXml -Edition 2021 -Product ProPlus -SourcePath 'D:\o') | Should -Not -Match 'Retail'
    }
    It 'Display None mac dinh, Full khi -ShowUI' {
        ([xml](New-OdtConfigXml -Edition 2021 -Product ProPlus -SourcePath 'D:\o')).Configuration.Display.Level | Should -Be 'None'
        ([xml](New-OdtConfigXml -Edition 2021 -Product ProPlus -SourcePath 'D:\o' -ShowUI)).Configuration.Display.Level | Should -Be 'Full'
    }
    It 'escape ky tu XML trong duong dan' {
        $s = New-OdtConfigXml -Edition 2021 -Product ProPlus -SourcePath 'D:\a&b"<c>'
        { [xml]$s } | Should -Not -Throw
        ([xml]$s).Configuration.Add.SourcePath | Should -Be 'D:\a&b"<c>'
    }
    It 'ExcludeApp chi ap dung cho ProPlus' {
        $x = [xml](New-OdtConfigXml -Edition 2021 -Product ProPlus, Visio -SourcePath 'D:\o' -ExcludeApp Groove, Lync)
        @(($x.Configuration.Add.Product | Where-Object ID -eq 'ProPlus2021Volume').ExcludeApp).Count | Should -Be 2
        ($x.Configuration.Add.Product | Where-Object ID -eq 'VisioPro2021Volume').ExcludeApp | Should -BeNullOrEmpty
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
        { Invoke-OfficeReset -Steps Activate -DryRun -LogFolder $TestDrive } | Should -Throw '*KmsHost*'
    }
    It 'thieu -OfficeSourcePath khi chay buoc Install thi bao loi' {
        { Invoke-OfficeReset -Steps Install -DryRun -LogFolder $TestDrive } | Should -Throw '*OfficeSourcePath*'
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
        { Invoke-OfficeReset -Steps Activate -KmsHost 'x;calc' -DryRun -LogFolder $TestDrive } | Should -Throw '*khong hop le*'
    }
    It 'tu choi cong ngoai khoang ngay tu dau' {
        { Invoke-OfficeReset -Steps Activate -KmsHost 'kms01' -KmsPort 70000 -DryRun -LogFolder $TestDrive } | Should -Throw '*Cong KMS khong hop le*'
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
