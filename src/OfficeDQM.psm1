#Requires -Version 5.1
<#
    OfficeDQM - quy trinh don sach / cai lai Office (tai thang tu Microsoft CDN) / kich hoat Visio-Project qua KMS noi bo.
    Chi goi cong cu goc cua Microsoft: GetHelpCmd.exe (SaRA), slmgr.vbs, ospp.vbs, ODT setup.exe.
    Khong tu sua registry, khong ghi de kho licensing, khong dong goi/lam roi ma.
#>

Set-StrictMode -Version 2.0

$script:SaraDownloadUrl = 'https://aka.ms/SaRA_EnterpriseVersionFiles'
$script:SaraMaxAgeDays  = 90
$script:OdtDownloadPage = 'https://www.microsoft.com/en-us/download/details.aspx?id=49117'
$script:OfficeCdnHost   = 'officecdn.microsoft.com'
$script:OdtHost         = 'download.microsoft.com'
$script:OdtPageHost     = 'www.microsoft.com'
$script:SaraShortHost   = 'aka.ms'
$script:LogFile         = $null
$script:LogSink         = $null
$script:CancelRequested = $false
$script:DryRun          = $false

# Microsoft 365 Apps (Retail) khong dung KMS - kich hoat bang dang nhap tai khoan.
$script:M365ProductId    = 'O365ProPlusRetail'
$script:M365DefaultChannel = 'Current'
$script:M365Channels     = @('Current', 'CurrentPreview', 'MonthlyEnterprise', 'SemiAnnual', 'SemiAnnualPreview')

# Ban Volume (LTSC ProPlus, Visio, Project) kich hoat bang KMS. Khoa GVLK la khoa client cong khai cua Microsoft
# (khong kich hoat duoc neu khong co KMS host). Nguon: https://learn.microsoft.com/office/volume-license-activation/gvlks
$script:OfficeCatalog = @{
    '2021' = @{
        Channel  = 'PerpetualVL2021'
        Products = @{
            ProPlus = @{ Id = 'ProPlus2021Volume';    Gvlk = 'FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH' }
            Visio   = @{ Id = 'VisioPro2021Volume';   Gvlk = 'KNH8D-FGHT4-T8RK3-CTDYJ-K2HT4' }
            Project = @{ Id = 'ProjectPro2021Volume'; Gvlk = 'FTNWT-C6WBT-8HMGF-K9PRX-QV9H8' }
        }
    }
    '2024' = @{
        Channel  = 'PerpetualVL2024'
        Products = @{
            ProPlus = @{ Id = 'ProPlus2024Volume';    Gvlk = 'XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB' }
            Visio   = @{ Id = 'VisioPro2024Volume';   Gvlk = 'B7TN8-FJ8V3-7QYCP-HQPMV-YY89G' }
            Project = @{ Id = 'ProjectPro2024Volume'; Gvlk = 'FQQ23-N4YCY-73HQ3-FM9WC-76HF4' }
        }
    }
}

#region Log / tien ich

function Initialize-DqmLog {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [scriptblock]$Sink,
        [switch]$NoFile
    )
    $script:LogSink = $Sink
    $script:CancelRequested = $false
    if ($NoFile) {
        # DryRun: chi in ra man hinh/Sink, khong tao file nao tren dia.
        $script:LogFile = $null
        return $null
    }
    if (-not (Test-Path -LiteralPath $Folder)) {
        New-Item -ItemType Directory -Path $Folder -Force | Out-Null
    }
    $script:LogFile = Join-Path $Folder ('OfficeDQM_{0:yyyyMMdd_HHmmss}.log' -f (Get-Date))
    return $script:LogFile
}

function Write-DqmLog {
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$Message,
        [ValidateSet('INFO', 'OK', 'WARN', 'ERROR')][string]$Level = 'INFO'
    )
    $line = '[{0:HH:mm:ss}] [{1}] {2}' -f (Get-Date), $Level, $Message
    $color = switch ($Level) { 'OK' { 'Green' } 'WARN' { 'Yellow' } 'ERROR' { 'Red' } default { 'Gray' } }
    Write-Host $line -ForegroundColor $color
    if ($script:LogFile) {
        Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8
    }
    if ($script:LogSink) {
        & $script:LogSink $Level $Message
    }
}

function Request-DqmCancel {
    # Huy co hieu luc o ranh gioi giua cac buoc (khong giet SaRA/ODT giua chung de tranh de lai trang thai do).
    $script:CancelRequested = $true
}

function Test-DqmCancel {
    if ($script:CancelRequested) { throw 'Nguoi dung da huy quy trinh.' }
}

function Test-IsAdministrator {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return ([Security.Principal.WindowsPrincipal]$id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-DnValue {
    <# Lay gia tri cua mot thuoc tinh (O, CN...) trong Subject dang X.500 DN; ho tro gia tri co ngoac kep. $null neu khong co. #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Subject, [Parameter(Mandatory)][string]$Key)
    $m = [regex]::Match($Subject, '(?:^|,)\s*' + [regex]::Escape($Key) + '\s*=\s*(?:"((?:[^"]|"")*)"|([^,]*))', 'IgnoreCase')
    if (-not $m.Success) { return $null }
    if ($m.Groups[1].Success) { return $m.Groups[1].Value.Replace('""', '"').Trim() }
    return $m.Groups[2].Value.Trim()
}

function Test-MicrosoftPublisher {
    <# Chi dung neu thuoc tinh O (Organization) cua nguoi ky la CHINH XAC 'Microsoft Corporation' (khong khop mot phan). #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Subject)
    return ((Get-DnValue -Subject $Subject -Key 'O') -ceq 'Microsoft Corporation')
}

function Assert-MicrosoftSigned {
    <# Chi chap nhan file co chu ky Authenticode hop le do Microsoft Corporation ky. #>
    param([Parameter(Mandatory)][string]$Path)
    $sig = Get-AuthenticodeSignature -LiteralPath $Path
    if ($sig.Status -ne 'Valid') {
        throw "File '$Path' khong co chu ky so hop le (trang thai: $($sig.Status)). Tu choi chay."
    }
    if (-not (Test-MicrosoftPublisher -Subject $sig.SignerCertificate.Subject)) {
        throw "File '$Path' khong do Microsoft Corporation ky (nguoi ky: $($sig.SignerCertificate.Subject)). Tu choi chay."
    }
}

function ConvertTo-QuotedArgument {
    <# Start-Process -ArgumentList dang mang KHONG tu bao ngoac kep; tu quote theo quy tac CommandLineToArgvW. #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Value)
    if ($Value.Length -gt 0 -and $Value -notmatch '[\s"]') { return $Value }
    $escaped = [regex]::Replace($Value, '(\\*)"', '$1$1\"')
    $escaped = [regex]::Replace($escaped, '(\\+)$', '$1$1')
    return '"' + $escaped + '"'
}

function Invoke-NativeCommand {
    <#
        Chay mot tien trinh, ghi stdout/stderr vao log theo thoi gian thuc, tra ve ExitCode + Output.
        Tham so duoc truyen dang mang (khong ghep chuoi shell) de tranh injection.
    #>
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [string[]]$ArgumentList = @(),
        [int]$TimeoutSec = 600,
        [string]$WorkingDirectory
    )
    $display = '{0} {1}' -f $FilePath, ($ArgumentList -join ' ')
    if ($script:DryRun) {
        Write-DqmLog "[DRY-RUN] Se chay: $display"
        return [pscustomobject]@{ ExitCode = 0; Output = @(); TimedOut = $false; DryRun = $true }
    }
    Write-DqmLog "Chay: $display"

    $tmp = if ($env:TEMP) { $env:TEMP } else { [IO.Path]::GetTempPath() }
    $outFile = Join-Path $tmp ('dqm_{0}.out' -f [guid]::NewGuid().ToString('N'))
    $errFile = Join-Path $tmp ('dqm_{0}.err' -f [guid]::NewGuid().ToString('N'))
    $startArgs = @{
        FilePath               = $FilePath
        PassThru               = $true
        NoNewWindow            = $true
        RedirectStandardOutput = $outFile
        RedirectStandardError  = $errFile
    }
    if ($ArgumentList.Count -gt 0) {
        $startArgs.ArgumentList = (($ArgumentList | ForEach-Object { ConvertTo-QuotedArgument -Value $_ }) -join ' ')
    }
    if ($WorkingDirectory) { $startArgs.WorkingDirectory = $WorkingDirectory }

    $lines = New-Object System.Collections.Generic.List[string]
    $pos = @{ $outFile = 0; $errFile = 0 }
    $drain = {
        foreach ($f in @($outFile, $errFile)) {
            if (Test-Path -LiteralPath $f) {
                $all = @(Get-Content -LiteralPath $f -ErrorAction SilentlyContinue)
                for ($i = $pos[$f]; $i -lt $all.Count; $i++) {
                    if ($all[$i] -and $all[$i].Trim()) {
                        $lines.Add([string]$all[$i])
                        Write-DqmLog ('  | ' + $all[$i].TrimEnd())
                    }
                }
                $pos[$f] = $all.Count
            }
        }
    }

    $timedOut = $false
    $sw = [Diagnostics.Stopwatch]::StartNew()
    try {
        try { $proc = Start-Process @startArgs }
        catch {
            # Bi chan (antivirus/chinh sach/quyen) thi Start-Process nem loi ngay: phai ghi ro duong dan + nguyen nhan, khong de im lang.
            Write-DqmLog "Khong khoi chay duoc '$FilePath': $($_.Exception.Message)" 'ERROR'
            throw "Khong khoi chay duoc '$FilePath': $($_.Exception.Message)"
        }
        # Giu handle ngay sau khi chay: Windows PowerShell 5.1 co the tra ExitCode rong neu khong cache handle (Start-Process -PassThru khong -Wait).
        try { $null = $proc.Handle } catch { }
        while (-not $proc.HasExited) {
            Start-Sleep -Milliseconds 700
            & $drain
            if ($sw.Elapsed.TotalSeconds -gt $TimeoutSec) {
                $timedOut = $true
                Write-DqmLog "Qua thoi gian cho ($TimeoutSec giay), dung tien trinh: $FilePath" 'ERROR'
                try { $proc.Kill() } catch { }
                break
            }
        }
        $proc.WaitForExit()
        & $drain
        $code = if ($timedOut) { -1 } else { $proc.ExitCode }
        $codeText = if ($null -eq $code) { 'khong doc duoc' } else { [string]$code }
        Write-DqmLog ("Ket thuc {0}: exit {1} sau {2} giay{3}" -f (Split-Path -Leaf $FilePath), $codeText, [int]$sw.Elapsed.TotalSeconds, $(if ($timedOut) { ' (het gio)' } else { '' }))
        if ($null -eq $code) { Write-DqmLog "Khong doc duoc exit code cua '$FilePath' (Windows khong tra ma thoat); khong coi la 0." 'WARN' }
    }
    finally {
        Remove-Item -LiteralPath $outFile, $errFile -Force -ErrorAction SilentlyContinue
    }
    return [pscustomobject]@{ ExitCode = $code; Output = $lines.ToArray(); TimedOut = $timedOut; DryRun = $false }
}

#endregion

#region Phan tich ket qua (ham thuan, co unit test)

function ConvertFrom-SaraOutput {
    <# Doc ma ket qua dang "NN: thong bao" trong stdout cua GetHelpCmd.exe -S OfficeScrubScenario. #>
    param([string[]]$Output)
    $code = $null; $text = ''
    foreach ($l in $Output) {
        if ($l -match '^\s*(\d{2}):\s*(.*)$') { $code = [int]$Matches[1]; $text = $Matches[2] }
    }
    [pscustomobject]@{ Code = $code; Message = $text }
}

function Test-SaraExpired {
    <# $true neu ban SaRA da qua han 90 ngay ke tu ngay build. #>
    param([Parameter(Mandatory)][datetime]$BuildDate, [datetime]$Now = (Get-Date))
    return (($Now - $BuildDate).TotalDays -gt $script:SaraMaxAgeDays)
}

function Get-SaraResultKind {
    <# 0 = xong, 68 = khong thay Office de go (khong phai loi), con lai la loi. #>
    param($Code, [int]$ExitCode)
    $c = $Code
    if ($null -eq $c) { $c = $ExitCode }
    switch ($c) {
        0       { 'Done' }
        68      { 'NothingToRemove' }
        6       { 'OfficeRunning' }
        10      { 'NotElevated' }
        default { 'Failed' }
    }
}

function ConvertFrom-OsppStatus {
    <# Doc ket qua "cscript ospp.vbs /dstatus" thanh danh sach san pham. #>
    param([string[]]$Output)
    $items = New-Object System.Collections.Generic.List[object]
    $cur = $null
    foreach ($l in $Output) {
        if ($l -match '^\s*LICENSE NAME:\s*(.+)$') {
            if ($cur) { $items.Add([pscustomobject]$cur) }
            $cur = [ordered]@{ Name = $Matches[1].Trim(); Description = ''; Status = ''; Last5 = ''; ErrorCode = '' }
        }
        elseif ($cur -and $l -match '^\s*LICENSE DESCRIPTION:\s*(.+)$') { $cur.Description = $Matches[1].Trim() }
        elseif ($cur -and $l -match '^\s*LICENSE STATUS:\s*-*\s*([^-]+?)\s*-*\s*$') { $cur.Status = $Matches[1].Trim() }
        elseif ($cur -and $l -match 'Last 5 characters of installed product key:\s*(\S+)') { $cur.Last5 = $Matches[1].Trim() }
        elseif ($cur -and $l -match 'ERROR CODE:\s*(\S+)') { $cur.ErrorCode = $Matches[1].Trim() }
    }
    if ($cur) { $items.Add([pscustomobject]$cur) }
    return $items.ToArray()
}

function ConvertFrom-OsppActOutput {
    <# Doc ket qua "ospp.vbs /act": moi san pham co khoi LICENSE NAME ... <Product activation successful|failed>. #>
    param([string[]]$Output)
    $items = New-Object System.Collections.Generic.List[object]
    $cur = $null
    foreach ($l in $Output) {
        if ($l -match '^\s*LICENSE NAME:\s*(.+)$') {
            $cur = [pscustomobject]@{ Name = $Matches[1].Trim(); Description = ''; Result = 'Unknown'; ErrorCode = '' }
            $items.Add($cur)
        }
        elseif ($cur -and $l -match '^\s*LICENSE DESCRIPTION:\s*(.+)$') { $cur.Description = $Matches[1].Trim() }
        elseif ($cur -and $l -match '<Product activation successful>') { $cur.Result = 'Success' }
        elseif ($cur -and $l -match '<Product activation failed>') { $cur.Result = 'Failed' }
        elseif ($cur -and $l -match 'ERROR CODE:\s*(\S+)') { $cur.ErrorCode = $Matches[1].Trim() }
    }
    return $items.ToArray()
}

function Get-OdtChannel {
    <# Chon kenh cap nhat cho ca khoi <Add>. Visio/Project Volume di cung M365 Apps phai CUNG kenh voi M365 Apps. #>
    param(
        [Parameter(Mandatory)][ValidateSet('M365', 'LTSC', 'None')][string]$Suite,
        [Parameter(Mandatory)][ValidateSet('2021', '2024')][string]$Edition,
        [string]$Channel
    )
    $perpetual = $script:OfficeCatalog[$Edition].Channel
    switch ($Suite) {
        'M365' {
            if (-not $Channel) { return $script:M365DefaultChannel }
            if ($script:M365Channels -notcontains $Channel) { throw "Kenh '$Channel' khong hop le cho Microsoft 365 Apps. Chon: $($script:M365Channels -join ', ')." }
            return $Channel
        }
        'LTSC' {
            if ($Channel -and $Channel -ne $perpetual) { throw "Office LTSC $Edition bat buoc dung kenh $perpetual, khong dung '$Channel'." }
            return $perpetual
        }
        default {
            # Chi Visio/Project Volume: mac dinh kenh Perpetual; neu may con M365 Apps thi phai truyen -Channel trung kenh M365.
            if (-not $Channel) { return $perpetual }
            if ($Channel -ne $perpetual -and $script:M365Channels -notcontains $Channel) { throw "Kenh '$Channel' khong hop le." }
            return $Channel
        }
    }
}

function New-OdtConfigXml {
    <#
        Sinh configuration.xml cho Office Deployment Tool. KHONG co SourcePath: ODT tu tai thang tu Office CDN cua Microsoft.
        Suite: M365 (O365ProPlusRetail, khong KMS) | LTSC (ProPlus Volume, KMS) | None (chi Visio/Project Volume).
        AddOn: Visio / Project ban Volume (GVLK, KMS).
    #>
    param(
        [ValidateSet('M365', 'LTSC', 'None')][string]$Suite = 'M365',
        [ValidateSet('2021', '2024')][string]$Edition = '2021',
        [ValidateSet('Visio', 'Project')][string[]]$AddOn = @(),
        [string]$Channel,
        [ValidatePattern('^\d+\.\d+\.\d+\.\d+$')][string]$Version,
        [ValidateSet('64', '32')][string]$Architecture = '64',
        [ValidatePattern('^(?i:MatchOS|[a-z]{2,3}(-[a-z0-9]{2,8}){1,2})$')][string[]]$Language = @('en-us'),
        [ValidateSet('Access', 'Excel', 'Groove', 'Lync', 'OneDrive', 'OneNote', 'Outlook', 'OutlookForWindows', 'PowerPoint', 'Publisher', 'Teams', 'Word')]
        [string[]]$ExcludeApp = @(),
        [string]$LogPath,
        [switch]$ShowUI
    )
    if ($Suite -eq 'None' -and $AddOn.Count -eq 0) { throw 'Suite None can it nhat mot -AddOn (Visio/Project).' }
    $cat = $script:OfficeCatalog[$Edition]
    $doc = New-Object System.Xml.XmlDocument
    $root = $doc.AppendChild($doc.CreateElement('Configuration'))
    $add = $root.AppendChild($doc.CreateElement('Add'))
    $add.SetAttribute('OfficeClientEdition', $Architecture)
    $add.SetAttribute('Channel', (Get-OdtChannel -Suite $Suite -Edition $Edition -Channel $Channel))
    if ($Version) { $add.SetAttribute('Version', $Version) }

    $addProduct = {
        param($Id, $Gvlk, [bool]$IsSuite)
        $p = $add.AppendChild($doc.CreateElement('Product'))
        $p.SetAttribute('ID', $Id)
        if ($Gvlk) { $p.SetAttribute('PIDKEY', $Gvlk) }
        foreach ($lang in $Language) {
            $le = $p.AppendChild($doc.CreateElement('Language'))
            $le.SetAttribute('ID', $lang)
            if ($lang -ieq 'MatchOS') { $le.SetAttribute('Fallback', 'en-us') }
        }
        if ($IsSuite) {
            foreach ($app in $ExcludeApp) {
                $ex = $p.AppendChild($doc.CreateElement('ExcludeApp'))
                $ex.SetAttribute('ID', $app)
            }
        }
    }
    # Bo ung dung dung truoc de no quyet dinh First Run Experience.
    if ($Suite -eq 'M365') { & $addProduct $script:M365ProductId $null $true }
    if ($Suite -eq 'LTSC') { & $addProduct $cat.Products.ProPlus.Id $cat.Products.ProPlus.Gvlk $true }
    foreach ($key in @('Visio', 'Project')) {
        if ($AddOn -contains $key) { & $addProduct $cat.Products[$key].Id $cat.Products[$key].Gvlk $false }
    }
    $null = $root.AppendChild($doc.CreateElement('RemoveMSI'))
    $disp = $root.AppendChild($doc.CreateElement('Display'))
    $disp.SetAttribute('Level', $(if ($ShowUI) { 'Full' } else { 'None' }))
    $disp.SetAttribute('AcceptEULA', 'TRUE')
    if ($LogPath) {
        $lg = $root.AppendChild($doc.CreateElement('Logging'))
        $lg.SetAttribute('Level', 'Standard')
        $lg.SetAttribute('Path', $LogPath)
    }
    # Bo khai bao <?xml encoding=...>: StringWriter mac dinh ghi utf-16 nhung file duoc luu UTF-8, ODT co the tu choi.
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.OmitXmlDeclaration = $true
    $sw = New-Object System.IO.StringWriter
    $xw = [System.Xml.XmlWriter]::Create($sw, $settings)
    $doc.Save($xw)
    $xw.Close()
    return $sw.ToString()
}

function Get-OdtDownloadUrl {
    <# Tim link officedeploymenttool_*.exe tren trang Download Center cua Microsoft. Chi chap nhan host download.microsoft.com (https). #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Html)
    $m = [regex]::Matches($Html, 'https://download\.microsoft\.com/download/[A-Za-z0-9\-/]+/officedeploymenttool_[0-9\-]+\.exe')
    if ($m.Count -eq 0) { return $null }
    return $m[0].Value
}

function Test-OsppKmsProduct {
    <# San pham Volume (KMS/MAK) trong ket qua /dstatus. Microsoft 365 Apps (TIMEBASED_SUB) khong thuoc nhom nay. #>
    param([Parameter(Mandatory)]$Item)
    if ($Item.Description -match 'TIMEBASED_SUB|Subscription' -or $Item.Name -match 'Subscription') { return $false }
    return [bool]($Item.Name -match 'KMS|MAK|Volume' -or $Item.Description -match 'KMS|MAK|VOLUME')
}

function Test-KmsHostName {
    # Chi cho phep ten mien / IPv4 (khong ho tro IPv6: dau ':' bi chan); chan ky tu la de khong lot vao dong lenh ospp.
    param([string]$Name)
    return [bool]($Name -match '^[A-Za-z0-9]([A-Za-z0-9\.\-]{0,251}[A-Za-z0-9])?$')
}

#endregion

#region Tim cong cu

function Test-TcpConnection {
    # Thu mo ket noi TCP toi host:port. Tra ve $true/$false, khong nem loi.
    param(
        [Parameter(Mandatory)][string]$HostName,
        [Parameter(Mandatory)][int]$Port,
        [int]$TimeoutMs = 5000
    )
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $iar = $client.BeginConnect($HostName, $Port, $null, $null)
        if (-not $iar.AsyncWaitHandle.WaitOne($TimeoutMs)) { return $false }
        $client.EndConnect($iar)
        return [bool]$client.Connected
    }
    catch { return $false }
    finally { $client.Close() }
}

function Test-KmsConnection {
    param(
        [Parameter(Mandatory)][string]$KmsHost,
        [int]$KmsPort = 1688,
        [int]$TimeoutMs = 5000
    )
    return (Test-TcpConnection -HostName $KmsHost -Port $KmsPort -TimeoutMs $TimeoutMs)
}

function Assert-DqmInternet {
    # Cai Office tai thang tu Microsoft CDN nen phai co Internet; dung som (nem loi) neu khong toi duoc. DryRun chi in ra.
    param([switch]$NeedOdtDownload, [switch]$NeedSaraDownload)
    $hosts = @($script:OfficeCdnHost)
    if ($NeedOdtDownload) { $hosts += $script:OdtPageHost; $hosts += $script:OdtHost }
    if ($NeedSaraDownload) { $hosts += $script:SaraShortHost; $hosts += $script:OdtHost }
    $hosts = @($hosts | Select-Object -Unique)
    if ($script:DryRun) { Write-DqmLog "[DryRun] se kiem tra ket noi HTTPS toi: $($hosts -join ', ')"; return }
    foreach ($h in $hosts) {
        Write-DqmLog "Kiem tra ket noi HTTPS toi ${h}:443 ..."
        if (-not (Test-TcpConnection -HostName $h -Port 443)) {
            throw "Khong ket noi duoc toi Microsoft (${h}:443), kiem tra Internet/proxy/tuong lua truoc khi cai Office."
        }
    }
    Write-DqmLog 'Ket noi Internet toi Microsoft OK.' 'OK'
}

function Assert-DqmKmsReachable {
    # Dung quy trinh (nem loi) neu KMS noi bo khong ket noi duoc; DryRun chi in ra, khong ket noi.
    param(
        [Parameter(Mandatory)][string]$KmsHost,
        [int]$KmsPort = 1688
    )
    if ($script:DryRun) { Write-DqmLog "[DryRun] se kiem tra ket noi TCP toi ${KmsHost}:${KmsPort}"; return }
    Write-DqmLog "Kiem tra ket noi TCP toi KMS ${KmsHost}:${KmsPort} ..."
    if (-not (Test-KmsConnection -KmsHost $KmsHost -KmsPort $KmsPort)) {
        throw "Khong ket noi duoc toi KMS noi bo ${KmsHost}:${KmsPort}, kiem tra mang/tuong lua truoc khi kich hoat."
    }
    Write-DqmLog 'Ket noi KMS OK.' 'OK'
}

function Get-OsppPath {
    $roots = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ }
    foreach ($r in $roots) {
        foreach ($rel in @('Microsoft Office\Office16', 'Microsoft Office\root\Office16')) {
            $p = Join-Path (Join-Path $r $rel) 'ospp.vbs'
            if (Test-Path -LiteralPath $p) { return $p }
        }
    }
    return $null
}

function Get-DqmCscript {
    $p = Join-Path $env:SystemRoot 'System32\cscript.exe'
    if (-not (Test-Path -LiteralPath $p)) { throw 'Khong tim thay cscript.exe.' }
    return $p
}

function Get-SaraCmd {
    <# Tra ve duong dan GetHelpCmd.exe da kiem tra chu ky Microsoft. Tuoi file chi canh bao (mtime khong chinh xac bang ngay build). #>
    param([string]$SaraPath, [string]$WorkFolder)

    if ($SaraPath) {
        $exe = if ((Get-Item -LiteralPath $SaraPath).PSIsContainer) { Join-Path $SaraPath 'GetHelpCmd.exe' } else { $SaraPath }
        if (-not (Test-Path -LiteralPath $exe)) { throw "Khong thay GetHelpCmd.exe tai '$SaraPath'." }
    }
    else {
        $zip = Join-Path $WorkFolder 'SaRA.zip'
        $dir = Join-Path $WorkFolder 'SaRA'
        Write-DqmLog "Tai ban moi nhat cua Microsoft tu $script:SaraDownloadUrl"
        if ($script:DryRun) {
            Write-DqmLog '[DRY-RUN] Bo qua tai SaRA.'
            return $null
        }
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri $script:SaraDownloadUrl -OutFile $zip -UseBasicParsing
        if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
        Expand-Archive -LiteralPath $zip -DestinationPath $dir -Force
        $found = Get-ChildItem -LiteralPath $dir -Filter 'GetHelpCmd.exe' -Recurse | Select-Object -First 1
        if (-not $found) { throw 'Goi tai ve khong chua GetHelpCmd.exe.' }
        $exe = $found.FullName
    }
    Assert-MicrosoftSigned -Path $exe

    # Moi ban SaRA ngung hoat dong 90 ngay sau ngay build (theo tai lieu Microsoft). LastWriteTime chi la uoc luong (goi zip aka.ms
    # thuc te co mtime cu hon ngay build) nen chi canh bao, khong chan cung; SaRA van tu tu choi khi het han -> buoc Cleanup bao loi.
    $built = (Get-Item -LiteralPath $exe).LastWriteTime
    if (Test-SaraExpired -BuildDate $built) {
        Write-DqmLog ("GetHelpCmd.exe co ngay file {0:yyyy-MM-dd} (qua {1} ngay). Day chi la uoc luong (ngay file co the khac ngay build), khong chan; neu that su het han thi chinh SaRA se tu choi va buoc Cleanup bao loi." -f $built, $script:SaraMaxAgeDays) 'WARN'
    }
    return $exe
}

function Get-OdtSetup {
    <# Tra ve duong dan setup.exe cua ODT da kiem tra chu ky Microsoft. Khong co -SetupExe thi tai ban moi nhat tu Download Center. #>
    param([string]$SetupExe, [string]$WorkFolder)
    if ($SetupExe) {
        if (-not (Test-Path -LiteralPath $SetupExe)) { throw "Khong thay ODT setup.exe tai '$SetupExe'." }
        Assert-MicrosoftSigned -Path $SetupExe
        return $SetupExe
    }
    Write-DqmLog "Tim ban ODT moi nhat tai $script:OdtDownloadPage"
    if ($script:DryRun) {
        Write-DqmLog '[DRY-RUN] Bo qua tai ODT.'
        return 'setup.exe'
    }
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $page = Invoke-WebRequest -Uri $script:OdtDownloadPage -UseBasicParsing
    $url = Get-OdtDownloadUrl -Html ([string]$page.Content)
    if (-not $url) { throw "Khong tim thay link tai ODT tren $script:OdtDownloadPage. Tai ODT thu cong roi truyen -SetupExe." }
    $pkg = Join-Path $WorkFolder 'officedeploymenttool.exe'
    $dir = Join-Path $WorkFolder 'ODT'
    Write-DqmLog "Tai ODT: $url"
    Invoke-WebRequest -Uri $url -OutFile $pkg -UseBasicParsing
    $pkgSize = if (Test-Path -LiteralPath $pkg) { (Get-Item -LiteralPath $pkg).Length } else { 0 }
    if ($pkgSize -le 0) {
        $msg = "File ODT tai ve bi rong hoac khong ton tai: '$pkg' ($pkgSize byte). Kiem tra mang/antivirus roi chay lai."
        Write-DqmLog $msg 'ERROR'
        throw $msg
    }
    Write-DqmLog "Da tai ODT: $pkg ($pkgSize byte)"
    Assert-MicrosoftSigned -Path $pkg
    $exe = Expand-OdtPackage -Package $pkg -Dir $dir
    Assert-MicrosoftSigned -Path $exe
    return $exe
}

function Expand-OdtPackage {
    <#
        Giai nen goi ODT (da kiem chu ky) bang '/quiet /extract:', cho tien trinh xong, kiem ma thoat va setup.exe; tra duong dan setup.exe.
        Hong thi ghi ERROR (ma thoat, duong dan + dung luong goi, thu muc dich, dau ra) roi thu lai 1 lan sau 3 giay vao thu muc moi
        (Defender quet/khoa file vua tai la nguyen nhan thuong gap). Khong tai lai: goi da co chu ky hop le nen khong hong.
        Khong khoi chay duoc (bi chan) thi khong thu lai.
    #>
    param([Parameter(Mandatory)][string]$Package, [Parameter(Mandatory)][string]$Dir)
    $pkgSize = (Get-Item -LiteralPath $Package).Length
    $maxTry = 2
    $lastReason = ''
    $lastTarget = $Dir
    $lastHasExe = $false
    for ($try = 1; $try -le $maxTry; $try++) {
        $target = if ($try -eq 1) { $Dir } else { '{0}_{1}' -f $Dir, $try }
        if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Recurse -Force -ErrorAction SilentlyContinue }
        try {
            $r = Invoke-NativeCommand -FilePath $Package -ArgumentList @('/quiet', "/extract:$target") -TimeoutSec 300
        }
        catch {
            $msg = "Khong chay duoc goi ODT '$Package' ($pkgSize byte): $($_.Exception.Message). Co the antivirus/Windows Defender hoac chinh sach may dang chan file vua tai: xem Protection history, cho phep thu muc '$(Split-Path -Parent $Package)' roi chay lai."
            Write-DqmLog $msg 'ERROR'
            throw $msg
        }
        $exe = Join-Path $target 'setup.exe'
        $hasExe = Test-Path -LiteralPath $exe
        $lastTarget = $target
        $lastHasExe = $hasExe
        $exitKnown = $null -ne $r.ExitCode
        if ($hasExe -and -not $r.TimedOut -and (-not $exitKnown -or $r.ExitCode -eq 0)) {
            if (-not $exitKnown) { Write-DqmLog "Khong doc duoc exit code nhung da co $exe nen coi la giai nen xong (se kiem chu ky)." 'WARN' }
            return $exe
        }
        $fileCount = if (Test-Path -LiteralPath $target) { @(Get-ChildItem -LiteralPath $target -Recurse -File -ErrorAction SilentlyContinue).Count } else { 0 }
        $lastReason = if ($r.TimedOut) { 'het gio' } elseif ($exitKnown) { "exit $($r.ExitCode)" } else { 'khong doc duoc exit code' }
        $tail = @($r.Output | Select-Object -Last 5) -join ' / '
        Write-DqmLog ("Giai nen ODT that bai (lan {0}/{1}): {2}; goi '{3}' ({4} byte); thu muc dich '{5}' ({6} tep, {7}).{8}" -f $try, $maxTry, $lastReason, $Package, $pkgSize, $target, $fileCount, $(if ($hasExe) { 'co setup.exe' } else { 'khong co setup.exe' }), $(if ($tail) { " Dau ra: $tail" } else { '' })) 'ERROR'
        if ($try -lt $maxTry) {
            Write-DqmLog 'Cho 3 giay roi thu giai nen lai 1 lan vao thu muc moi.' 'WARN'
            Start-Sleep -Seconds 3
        }
    }
    throw "Giai nen ODT that bai sau $maxTry lan ($lastReason). Goi: '$Package' ($pkgSize byte); thu muc dich '$lastTarget' ($(if ($lastHasExe) { 'co setup.exe' } else { 'khong co setup.exe' })). Xem cac dong [ERROR] o tren; co the do antivirus/Defender."
}

#endregion

#region Cac buoc

function Invoke-DqmRemoveKeys {
    <#
        Buoc 1 - Xoa key/KMS host cu.
        Office: ospp.vbs /unpkey:<5 ky tu cuoi> cho tung key dang cai + /remhst (chi khi Office con).
        Windows: slmgr.vbs /ckms + /cpky. /upk chi chay khi -RemoveWindowsKey (go ca key Windows!).
    #>
    param([switch]$RemoveWindowsKey)
    $cscript = Get-DqmCscript

    Write-DqmLog '=== BUOC 1: XOA KEY / KMS HOST CU ===' 'INFO'
    $ospp = Get-OsppPath
    if ($ospp) {
        Write-DqmLog "Tim thay ospp.vbs: $ospp"
        $st = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, '/dstatus') -TimeoutSec 120
        foreach ($item in (ConvertFrom-OsppStatus -Output $st.Output)) {
            if ($item.Last5) {
                Write-DqmLog "Go key Office ...$($item.Last5) ($($item.Name))"
                $r = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, "/unpkey:$($item.Last5)") -TimeoutSec 120
                if ($r.ExitCode -ne 0) { Write-DqmLog "ospp /unpkey tra ma $($r.ExitCode) (tiep tuc)." 'WARN' }
            }
        }
        $null = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, '/remhst') -TimeoutSec 120
    }
    else {
        Write-DqmLog 'Khong co Office dang cai (khong co ospp.vbs): bo qua phan key Office. KMS host cu se bi ghi de o buoc kich hoat.' 'WARN'
    }

    $slmgr = Join-Path $env:SystemRoot 'System32\slmgr.vbs'
    foreach ($opt in @('/ckms', '/cpky')) {
        $r = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $slmgr, $opt) -TimeoutSec 120
        if ($r.ExitCode -ne 0) { Write-DqmLog "slmgr $opt tra ma $($r.ExitCode) (tiep tuc)." 'WARN' }
    }
    if ($RemoveWindowsKey) {
        Write-DqmLog 'CANH BAO: go key san pham Windows (slmgr /upk) theo yeu cau -RemoveWindowsKey. Windows se mat kich hoat cho den khi nhap lai key hop le.' 'WARN'
        $r = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $slmgr, '/upk') -TimeoutSec 120
        if ($r.ExitCode -ne 0) { Write-DqmLog "slmgr /upk tra ma $($r.ExitCode)." 'WARN' }
    }
    else {
        Write-DqmLog 'Giu nguyen key Windows (khong chay slmgr /upk). Them -RemoveWindowsKey neu that su can.'
    }
    Write-DqmLog 'Buoc 1 xong.' 'OK'
}

function Invoke-DqmOfficeCleanup {
    <# Buoc 2 - SaRA (GetHelpCmd.exe -S OfficeScrubScenario) go sach Office. #>
    param([string]$SaraPath, [string]$WorkFolder, [string]$SaraExe)
    Write-DqmLog '=== BUOC 2: DON SACH OFFICE BANG SaRA (Microsoft) ===' 'INFO'
    # SaraExe: da tai + kiem tra chu ky o buoc chuan bi (truoc cac buoc pha huy); khong co thi tu lay.
    $exe = if ($SaraExe) { $SaraExe } else { Get-SaraCmd -SaraPath $SaraPath -WorkFolder $WorkFolder }
    if (-not $exe -and $script:DryRun) { $exe = 'GetHelpCmd.exe' }
    $r = Invoke-NativeCommand -FilePath $exe -ArgumentList @('-S', 'OfficeScrubScenario', '-AcceptEula', '-OfficeVersion', 'All') -TimeoutSec 3600
    if ($r.DryRun) { return }
    $parsed = ConvertFrom-SaraOutput -Output $r.Output
    switch (Get-SaraResultKind -Code $parsed.Code -ExitCode $r.ExitCode) {
        'Done'            { Write-DqmLog 'SaRA go Office xong. Nen khoi dong lai may truoc khi cai lai neu Microsoft yeu cau.' 'OK' }
        'NothingToRemove' { Write-DqmLog 'SaRA khong tim thay Office de go (may da sach).' 'OK' }
        'OfficeRunning'   { throw 'Con ung dung Office dang mo. Dong het Word/Excel/Outlook/Teams... roi chay lai.' }
        'NotElevated'     { throw 'Can chay bang quyen Administrator.' }
        default           { throw "SaRA bao loi (ma $($parsed.Code), exit $($r.ExitCode)): $($parsed.Message)" }
    }
}

function Invoke-DqmOfficeInstall {
    <# Buoc 3 - Office Deployment Tool cai lai, tai thang tu Microsoft CDN (khong dung nguon local/UNC). #>
    param(
        [string]$Suite = 'M365',
        [string]$Edition = '2021',
        [string[]]$AddOn = @(),
        [string]$Channel,
        [string]$Version,
        [string]$Architecture = '64',
        [string[]]$Language = @('en-us'),
        [string[]]$ExcludeApp = @(),
        [string]$SetupExe,
        [string]$ResolvedSetup,
        [string]$WorkFolder,
        [switch]$ShowUI
    )
    Write-DqmLog '=== BUOC 3: CAI LAI OFFICE BANG ODT (tai tu Microsoft CDN) ===' 'INFO'
    $xmlParams = @{
        Suite = $Suite; Edition = $Edition; AddOn = $AddOn; Architecture = $Architecture
        Language = $Language; ExcludeApp = $ExcludeApp; LogPath = $WorkFolder; ShowUI = $ShowUI
    }
    if ($Channel) { $xmlParams.Channel = $Channel }
    if ($Version) { $xmlParams.Version = $Version }
    $xml = New-OdtConfigXml @xmlParams

    # ResolvedSetup: da tai + kiem tra chu ky o buoc chuan bi (truoc cac buoc pha huy). Goi truc tiep thi tu kiem tra lai Internet va tu lay.
    if ($ResolvedSetup) { $setup = $ResolvedSetup }
    else {
        Assert-DqmInternet -NeedOdtDownload:(-not $SetupExe)
        $setup = Get-OdtSetup -SetupExe $SetupExe -WorkFolder $WorkFolder
    }

    $xmlPath = Join-Path $WorkFolder 'configuration.xml'
    if ($script:DryRun) {
        Write-DqmLog "[DRY-RUN] configuration.xml se la (khong ghi file):"
        foreach ($line in ($xml -split "`r?`n")) { Write-DqmLog "  $line" }
    }
    else {
        Set-Content -LiteralPath $xmlPath -Value $xml -Encoding UTF8
        Write-DqmLog "Da tao $xmlPath"
    }

    $r = Invoke-NativeCommand -FilePath $setup -ArgumentList @('/configure', $xmlPath) -TimeoutSec 7200
    if ($r.DryRun) { return }
    if ($r.ExitCode -ne 0) { throw "ODT setup.exe that bai (exit $($r.ExitCode)). Xem log ODT trong $WorkFolder" }
    Write-DqmLog 'ODT cai xong.' 'OK'
    if ($Suite -eq 'M365') {
        Write-DqmLog 'Microsoft 365 Apps khong kich hoat bang KMS: mo Word > File > Account > Sign in bang tai khoan co ban quyen.' 'INFO'
    }
}

function Invoke-DqmOfficeActivate {
    <# Buoc 4 - kiem tra KMS song, roi ospp.vbs /sethst /setprt /act, kiem tra bang /dstatus. #>
    param(
        [Parameter(Mandatory)][string]$KmsHost,
        [int]$KmsPort = 1688
    )
    Write-DqmLog '=== BUOC 4: KICH HOAT QUA KMS NOI BO ===' 'INFO'
    if (-not (Test-KmsHostName -Name $KmsHost)) { throw "Ten/IP KMS khong hop le: '$KmsHost'." }
    if ($KmsPort -lt 1 -or $KmsPort -gt 65535) { throw "Cong KMS khong hop le: $KmsPort." }
    $cscript = Get-DqmCscript

    Assert-DqmKmsReachable -KmsHost $KmsHost -KmsPort $KmsPort

    $ospp = Get-OsppPath
    if (-not $ospp -and -not $script:DryRun) { throw 'Khong tim thay ospp.vbs - Office chua duoc cai (chay buoc cai truoc).' }
    if (-not $ospp) { $ospp = 'ospp.vbs' }

    foreach ($opt in @("/sethst:$KmsHost", "/setprt:$KmsPort")) {
        $r = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, $opt) -TimeoutSec 120
        if ($r.ExitCode -ne 0) { throw "ospp $opt that bai (exit $($r.ExitCode))." }
    }
    $act = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, '/act') -TimeoutSec 300
    if (-not $act.DryRun) {
        # Khong tin trang thai LICENSED co san: phai thay chinh /act bao thanh cong cho san pham Volume.
        if ($act.TimedOut) { throw 'ospp /act qua thoi gian cho.' }
        $actItems = @(ConvertFrom-OsppActOutput -Output $act.Output | Where-Object { Test-OsppKmsProduct -Item $_ })
        # MOI san pham Volume phai co Result=Success; Failed hoac Unknown (khong thay dau hieu) deu la loi.
        $actNotOk = @($actItems | Where-Object { $_.Result -ne 'Success' })
        foreach ($f in $actNotOk) { Write-DqmLog ("  /act khong thanh cong: {0} (ket qua {1}, ma {2})" -f $f.Name, $f.Result, $f.ErrorCode) 'ERROR' }
        if ($actNotOk.Count -gt 0 -or $actItems.Count -eq 0) {
            $null = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, '/dhistorykms') -TimeoutSec 120
            throw "ospp /act khong kich hoat thanh cong het san pham Volume (khong thanh cong: $($actNotOk.Count)/$($actItems.Count), exit $($act.ExitCode)). Xem log o tren (ma loi ospp /ddescr:<ma>)."
        }
    }
    $st = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, '/dstatus') -TimeoutSec 120
    if ($st.DryRun) { return }

    $all = @(ConvertFrom-OsppStatus -Output $st.Output)
    foreach ($i in ($all | Where-Object { -not (Test-OsppKmsProduct -Item $_) })) {
        Write-DqmLog ("  {0}: bo qua (khong phai ban Volume/KMS - Microsoft 365 kich hoat bang dang nhap)" -f $i.Name)
    }
    $items = @($all | Where-Object { Test-OsppKmsProduct -Item $_ })
    if ($items.Count -eq 0) { throw 'ospp /dstatus khong thay san pham Volume nao - kich hoat chua thanh cong.' }
    $bad = @($items | Where-Object { $_.Status -ne 'LICENSED' })
    foreach ($i in $items) { Write-DqmLog ("  {0}: {1}" -f $i.Name, $i.Status) $(if ($i.Status -eq 'LICENSED') { 'OK' } else { 'WARN' }) }
    if ($bad.Count -gt 0) {
        $null = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, '/dhistorykms') -TimeoutSec 120
        throw "$($bad.Count) san pham chua LICENSED. Xem log o tren (ma loi ospp /ddescr:<ma>)."
    }
    Write-DqmLog 'Tat ca san pham Volume (Visio/Project/LTSC) da LICENSED qua KMS noi bo.' 'OK'
}

#endregion

function Invoke-OfficeReset {
    <#
    .SYNOPSIS
        Chay quy trinh: xoa key cu -> SaRA don sach -> ODT cai lai (tai tu Microsoft CDN) -> kich hoat KMS noi bo (chi ban Volume).
    #>
    [CmdletBinding()]
    param(
        [ValidateSet('RemoveKeys', 'Cleanup', 'Install', 'Activate')]
        [string[]]$Steps = @('RemoveKeys', 'Cleanup', 'Install', 'Activate'),
        [string]$KmsHost,
        [int]$KmsPort = 1688,
        [ValidateSet('M365', 'LTSC', 'None')]
        [string]$Suite = 'M365',
        [ValidateSet('Visio', 'Project')]
        [string[]]$AddOn = @(),
        [ValidateSet('2021', '2024')]
        [string]$Edition = '2021',
        [string]$Channel,
        [string]$Version,
        [ValidateSet('64', '32')]
        [string]$Architecture = '64',
        [string[]]$Language = @('en-us'),
        [string[]]$ExcludeApp = @(),
        [string]$SetupExe,
        [string]$SaraPath,
        [switch]$RemoveWindowsKey,
        [switch]$ShowInstallUI,
        [switch]$DryRun,
        [string]$LogFolder = (Join-Path $env:ProgramData 'OfficeDQM\Logs'),
        [scriptblock]$LogSink
    )
    $script:DryRun = [bool]$DryRun
    try {
        $log = Initialize-DqmLog -Folder $LogFolder -Sink $LogSink -NoFile:$DryRun
        if ($log) { Write-DqmLog "Log: $log" } else { Write-DqmLog '[DRY-RUN] chi in ra, khong tao log/thu muc/file nao tren dia.' }

        # Chi ban Volume (LTSC hoac Visio/Project Volume) moi dung KMS; Microsoft 365 Apps kich hoat bang dang nhap.
        $needsKms = ($Suite -eq 'LTSC') -or ($AddOn.Count -gt 0)
        $effectiveSteps = @($Steps)
        if ($effectiveSteps -contains 'Activate' -and -not $needsKms) {
            Write-DqmLog 'Bo qua buoc Activate: Microsoft 365 Apps khong dung KMS (kich hoat bang dang nhap). Them -AddOn Visio/Project hoac -Suite LTSC neu can KMS.' 'WARN'
            $effectiveSteps = @($effectiveSteps | Where-Object { $_ -ne 'Activate' })
        }
        if ($effectiveSteps -contains 'Activate' -and -not $KmsHost) { throw 'Thieu -KmsHost (ten/IP KMS noi bo).' }
        if (-not $DryRun) {
            if (-not (Test-IsAdministrator)) { throw 'Can chay PowerShell bang quyen Administrator.' }
            if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) { throw 'Hay chay bang PowerShell 64-bit.' }
        }

        if ($effectiveSteps -contains 'Install') {
            # Kiem tra tham so cai dat som (ham thuan), truoc cac buoc pha huy (go key/Office).
            $xmlParams = @{ Suite = $Suite; Edition = $Edition; AddOn = $AddOn; Architecture = $Architecture; Language = $Language; ExcludeApp = $ExcludeApp }
            if ($Channel) { $xmlParams.Channel = $Channel }
            if ($Version) { $xmlParams.Version = $Version }
            $null = New-OdtConfigXml @xmlParams
        }
        if ($effectiveSteps -contains 'Activate') {
            if (-not (Test-KmsHostName -Name $KmsHost)) { throw "Ten/IP KMS khong hop le: '$KmsHost'." }
            if ($KmsPort -lt 1 -or $KmsPort -gt 65535) { throw "Cong KMS khong hop le: $KmsPort." }
        }
        $needSara = ($effectiveSteps -contains 'Cleanup') -and -not $SaraPath
        $needOdt = ($effectiveSteps -contains 'Install') -and -not $SetupExe
        # Kiem tra som (KMS + moi host Microsoft se tai tu do), truoc cac buoc pha huy, de khong bo do may neu khong toi duoc.
        if ($effectiveSteps -contains 'Activate' -and $effectiveSteps.Count -gt 1) { Assert-DqmKmsReachable -KmsHost $KmsHost -KmsPort $KmsPort }
        if ($effectiveSteps -contains 'Install' -or $needSara) { Assert-DqmInternet -NeedOdtDownload:$needOdt -NeedSaraDownload:$needSara }

        $work = Join-Path ([IO.Path]::GetTempPath()) ('OfficeDQM_{0:yyyyMMdd_HHmmss}' -f (Get-Date))
        if (-not $DryRun) { New-Item -ItemType Directory -Path $work -Force | Out-Null }

        # Chuan bi: tai + kiem tra chu ky SaRA/ODT TRUOC khi go key/Office; loi o day thi may chua bi dong cham.
        $saraExe = $null; $odtExe = $null
        if ($effectiveSteps -contains 'Cleanup') { $saraExe = Get-SaraCmd -SaraPath $SaraPath -WorkFolder $work; if (-not $saraExe -and $DryRun) { $saraExe = 'GetHelpCmd.exe' } }
        if ($effectiveSteps -contains 'Install') { $odtExe = Get-OdtSetup -SetupExe $SetupExe -WorkFolder $work }

        # Thu tu co dinh bat chap thu tu nguoi dung nhap: xoa key (can ospp con) -> SaRA -> cai -> kich hoat.
        $order = @('RemoveKeys', 'Cleanup', 'Install', 'Activate') | Where-Object { $effectiveSteps -contains $_ }
        $results = New-Object System.Collections.Generic.List[object]
        foreach ($s in $order) {
            try {
                Test-DqmCancel
                switch ($s) {
                    'RemoveKeys' { Invoke-DqmRemoveKeys -RemoveWindowsKey:$RemoveWindowsKey }
                    'Cleanup'    { Invoke-DqmOfficeCleanup -SaraPath $SaraPath -WorkFolder $work -SaraExe $saraExe }
                    'Install'    { Invoke-DqmOfficeInstall -Suite $Suite -Edition $Edition -AddOn $AddOn -Channel $Channel -Version $Version `
                                       -Architecture $Architecture -Language $Language -ExcludeApp $ExcludeApp -SetupExe $SetupExe -ResolvedSetup $odtExe `
                                       -WorkFolder $work -ShowUI:$ShowInstallUI }
                    'Activate'   { Invoke-DqmOfficeActivate -KmsHost $KmsHost -KmsPort $KmsPort }
                }
                $results.Add([pscustomobject]@{ Step = $s; Success = $true; Error = $null })
            }
            catch {
                Write-DqmLog "Buoc $s THAT BAI: $($_.Exception.Message)" 'ERROR'
                $results.Add([pscustomobject]@{ Step = $s; Success = $false; Error = $_.Exception.Message })
                break
            }
        }
        $ok = -not ($results | Where-Object { -not $_.Success })
        Write-DqmLog $(if ($ok) { 'HOAN TAT.' } else { 'KET THUC VOI LOI. Xem log de biet buoc nao that bai.' }) $(if ($ok) { 'OK' } else { 'ERROR' })
        return [pscustomobject]@{ Success = [bool]$ok; Steps = $results.ToArray(); LogFile = $log }
    }
    catch {
        # Loi o pha kiem tra/chuan bi (tai + giai nen ODT, SaRA, mang...) nam ngoai vong lap tung buoc: phai co dong ERROR trong log roi moi ne loi ra ngoai.
        Write-DqmLog "Quy trinh dung o pha chuan bi/kiem tra truoc khi chay cac buoc: $($_.Exception.Message)" 'ERROR'
        throw
    }
    finally { $script:DryRun = $false; $script:LogSink = $null }
}

Export-ModuleMember -Function Invoke-OfficeReset, Test-MicrosoftPublisher, Get-DnValue, Request-DqmCancel, Test-KmsHostName, Test-KmsConnection, Test-TcpConnection, New-OdtConfigXml, `
    Get-OdtChannel, Get-OdtDownloadUrl, Test-OsppKmsProduct, Test-SaraExpired, ConvertFrom-OsppActOutput, ConvertFrom-OsppStatus, ConvertFrom-SaraOutput, Get-SaraResultKind, Invoke-NativeCommand, Initialize-DqmLog, ConvertTo-QuotedArgument
