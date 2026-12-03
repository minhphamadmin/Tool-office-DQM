# Hoi quy HOM-422 (QA Qa-DS-F): KmsPort khong phai so (mang/doi tuong/bool) phai ve 1688, khong duoc ep chuoi thanh so.
# Tep moi, khong sua tep test da khoa cua HOM-412.
BeforeAll {
    $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    Import-Module (Join-Path (Join-Path $script:Root 'Gui') 'OfficeDQM.GuiLogic.psm1') -Force
    $script:Dir = Join-Path ([IO.Path]::GetTempPath()) ('dqm-port-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $script:Dir | Out-Null
}
AfterAll { Remove-Item -LiteralPath $script:Dir -Recurse -Force -ErrorAction SilentlyContinue }

Describe 'KmsPort sai kieu -> 1688 (Read-GuiConfig, Get-GuiKmsDefaults)' {
    It 'KmsPort = <Json>: Read-GuiConfig tra 1688, giu host' -ForEach @(
        @{ Json = '[1700]' }, @{ Json = '[1700,1701]' }, @{ Json = '{"a":1700}' }, @{ Json = 'true' }, @{ Json = '[]' }
    ) {
        $p = Join-Path $script:Dir 'c.json'
        Set-Content -LiteralPath $p -Value ('{{"KmsHost":"kms.congty.local","KmsPort":{0}}}' -f $Json)
        $c = Read-GuiConfig -Path $p
        $c.KmsPort | Should -Be 1688
        $c.KmsHost | Should -Be 'kms.congty.local'
    }
    It 'KmsPort mang mot phan tu trong goi: Get-GuiKmsDefaults tra 1688, Source package' {
        Set-Content -LiteralPath (Join-Path $script:Dir 'kms.config.json') -Value '{"KmsHost":"kms.congty.local","KmsPort":[1700]}'
        $d = Get-GuiKmsDefaults -ToolRoot $script:Dir -UserConfigPath (Join-Path $script:Dir 'none.json')
        $d.KmsPort | Should -Be 1688
        $d.Source | Should -Be 'package'
    }
    It 'cong hop le dang so van duoc nhan (1700 va "1700")' -ForEach @(@{ Json = '1700' }, @{ Json = '"1700"' }) {
        $p = Join-Path $script:Dir 'ok.json'
        Set-Content -LiteralPath $p -Value ('{{"KmsHost":"kms.congty.local","KmsPort":{0}}}' -f $Json)
        (Read-GuiConfig -Path $p).KmsPort | Should -Be 1700
    }
}
