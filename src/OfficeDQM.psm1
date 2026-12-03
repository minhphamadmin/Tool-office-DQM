#Requires -Version 5.1
<#
    OfficeDQM - quy trinh don sach / cai lai / kich hoat Office LTSC qua KMS noi bo.
    Chi goi cong cu goc cua Microsoft: GetHelpCmd.exe (SaRA), slmgr.vbs, ospp.vbs, ODT setup.exe.
    Khong tu sua registry, khong ghi de kho licensing, khong dong goi/lam roi ma.
#>

Set-StrictMode -Version 2.0

$script:SaraDownloadUrl = 'https://aka.ms/SaRA_EnterpriseVersionFiles'
$script:SaraMaxAgeDays  = 90
$script:LogFile         = $null
$script:LogSink         = $null
$script:CancelRequested = $false
$script:DryRun          = $false

# Khoa GVLK la khoa client cong khai cua Microsoft (khong kich hoat duoc neu khong co KMS host).
# Nguon: https://learn.microsoft.com/office/volume-license-activation/gvlks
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
        [scriptblock]$Sink
    )
    if (-not (Test-Path -LiteralPath $Folder)) {
        New-Item -ItemType Directory -Path $Folder -Force | Out-Null
    }
    $script:LogFile = Join-Path $Folder ('OfficeDQM_{0:yyyyMMdd_HHmmss}.log' -f (Get-Date))
    $script:LogSink = $Sink
    $script:CancelRequested = $false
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

function Assert-MicrosoftSigned {
    <# Chi chap nhan file co chu ky Authenticode hop le do Microsoft Corporation ky. #>
    param([Parameter(Mandatory)][string]$Path)
    $sig = Get-AuthenticodeSignature -LiteralPath $Path
    if ($sig.Status -ne 'Valid') {
        throw "File '$Path' khong co chu ky so hop le (trang thai: $($sig.Status)). Tu choi chay."
    }
    if ($sig.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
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
    try {
        $proc = Start-Process @startArgs
        $sw = [Diagnostics.Stopwatch]::StartNew()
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
            $cur = [ordered]@{ Name = $Matches[1].Trim(); Status = ''; Last5 = ''; ErrorCode = '' }
        }
        elseif ($cur -and $l -match '^\s*LICENSE STATUS:\s*-*\s*([^-]+?)\s*-*\s*$') { $cur.Status = $Matches[1].Trim() }
        elseif ($cur -and $l -match 'Last 5 characters of installed product key:\s*(\S+)') { $cur.Last5 = $Matches[1].Trim() }
        elseif ($cur -and $l -match 'ERROR CODE:\s*(\S+)') { $cur.ErrorCode = $Matches[1].Trim() }
    }
    if ($cur) { $items.Add([pscustomobject]$cur) }
    return $items.ToArray()
}

function New-OdtConfigXml {
    <# Sinh configuration.xml cho Office Deployment Tool (LTSC Volume, GVLK, nguon cai noi bo). #>
    param(
        [Parameter(Mandatory)][ValidateSet('2021', '2024')][string]$Edition,
        [Parameter(Mandatory)][ValidateSet('ProPlus', 'Visio', 'Project')][string[]]$Product,
        [Parameter(Mandatory)][string]$SourcePath,
        [string[]]$Language = @('en-us'),
        [string[]]$ExcludeApp = @(),
        [string]$LogPath,
        [switch]$ShowUI
    )
    $cat = $script:OfficeCatalog[$Edition]
    $doc = New-Object System.Xml.XmlDocument
    $root = $doc.AppendChild($doc.CreateElement('Configuration'))
    $add = $root.AppendChild($doc.CreateElement('Add'))
    $add.SetAttribute('OfficeClientEdition', '64')
    $add.SetAttribute('Channel', $cat.Channel)
    $add.SetAttribute('SourcePath', $SourcePath)
    $add.SetAttribute('AllowCdnFallback', 'FALSE')
    # ProPlus dung truoc de no quyet dinh First Run Experience.
    foreach ($key in @('ProPlus', 'Visio', 'Project')) {
        if ($Product -notcontains $key) { continue }
        $p = $add.AppendChild($doc.CreateElement('Product'))
        $p.SetAttribute('ID', $cat.Products[$key].Id)
        $p.SetAttribute('PIDKEY', $cat.Products[$key].Gvlk)
        foreach ($lang in $Language) {
            $le = $p.AppendChild($doc.CreateElement('Language'))
            $le.SetAttribute('ID', $lang)
        }
        if ($key -eq 'ProPlus') {
            foreach ($app in $ExcludeApp) {
                $ex = $p.AppendChild($doc.CreateElement('ExcludeApp'))
                $ex.SetAttribute('ID', $app)
            }
        }
    }
    foreach ($prop in @(@('FORCEAPPSHUTDOWN', 'FALSE'), @('AUTOACTIVATE', '0'))) {
        $pe = $root.AppendChild($doc.CreateElement('Property'))
        $pe.SetAttribute('Name', $prop[0])
        $pe.SetAttribute('Value', $prop[1])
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
    $sw = New-Object System.IO.StringWriter
    $xw = New-Object System.Xml.XmlTextWriter($sw)
    $xw.Formatting = 'Indented'
    $doc.Save($xw)
    $xw.Close()
    return $sw.ToString()
}

function Test-KmsHostName {
    # Chi cho phep ten mien / IPv4 / IPv6 don gian; chan ky tu la de khong lot vao dong lenh ospp.
    param([string]$Name)
    return [bool]($Name -match '^[A-Za-z0-9]([A-Za-z0-9\.\-]{0,251}[A-Za-z0-9])?$')
}

#endregion

#region Tim cong cu

function Test-KmsConnection {
    # Thu mo ket noi TCP toi KMS host:port. Tra ve $true/$false, khong nem loi.
    param(
        [Parameter(Mandatory)][string]$KmsHost,
        [int]$KmsPort = 1688,
        [int]$TimeoutMs = 5000
    )
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $iar = $client.BeginConnect($KmsHost, $KmsPort, $null, $null)
        if (-not $iar.AsyncWaitHandle.WaitOne($TimeoutMs)) { return $false }
        $client.EndConnect($iar)
        return [bool]$client.Connected
    }
    catch { return $false }
    finally { $client.Close() }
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
    <# Tra ve duong dan GetHelpCmd.exe da kiem tra chu ky Microsoft va con han 90 ngay. #>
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

    # Moi ban SaRA ngung hoat dong 90 ngay sau ngay tao file (theo tai lieu Microsoft).
    $age = ((Get-Date) - (Get-Item -LiteralPath $exe).CreationTime).TotalDays
    if ($age -gt $script:SaraMaxAgeDays) {
        throw ("GetHelpCmd.exe da qua {0} ngay (>{1}) nen se khong chay. Tai ban moi tu {2}" -f [int]$age, $script:SaraMaxAgeDays, $script:SaraDownloadUrl)
    }
    return $exe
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
    param([string]$SaraPath, [string]$WorkFolder)
    Write-DqmLog '=== BUOC 2: DON SACH OFFICE BANG SaRA (Microsoft) ===' 'INFO'
    $exe = Get-SaraCmd -SaraPath $SaraPath -WorkFolder $WorkFolder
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
    <# Buoc 3 - Office Deployment Tool cai lai tu nguon noi bo. #>
    param(
        [Parameter(Mandatory)][string]$OfficeSourcePath,
        [Parameter(Mandatory)][string[]]$Product,
        [string]$Edition = '2021',
        [string[]]$Language = @('en-us'),
        [string[]]$ExcludeApp = @(),
        [string]$SetupExe,
        [string]$WorkFolder,
        [switch]$ShowUI
    )
    Write-DqmLog '=== BUOC 3: CAI LAI OFFICE BANG ODT ===' 'INFO'
    if (-not $SetupExe) { $SetupExe = Join-Path $OfficeSourcePath 'setup.exe' }
    if (-not $script:DryRun) {
        if (-not (Test-Path -LiteralPath $SetupExe)) { throw "Khong thay ODT setup.exe tai '$SetupExe'." }
        if (-not (Test-Path -LiteralPath (Join-Path $OfficeSourcePath 'Office\Data'))) {
            throw "Nguon '$OfficeSourcePath' thieu thu muc Office\Data (chay 'setup.exe /download' truoc)."
        }
        Assert-MicrosoftSigned -Path $SetupExe
    }
    $xmlPath = Join-Path $WorkFolder 'configuration.xml'
    $xml = New-OdtConfigXml -Edition $Edition -Product $Product -SourcePath $OfficeSourcePath `
        -Language $Language -ExcludeApp $ExcludeApp -LogPath $WorkFolder -ShowUI:$ShowUI
    Set-Content -LiteralPath $xmlPath -Value $xml -Encoding UTF8
    Write-DqmLog "Da tao $xmlPath"

    $r = Invoke-NativeCommand -FilePath $SetupExe -ArgumentList @('/configure', $xmlPath) -TimeoutSec 7200
    if ($r.DryRun) { return }
    if ($r.ExitCode -ne 0) { throw "ODT setup.exe that bai (exit $($r.ExitCode)). Xem log ODT trong $WorkFolder" }
    Write-DqmLog 'ODT cai xong.' 'OK'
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
    $null = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, '/act') -TimeoutSec 300
    $st = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, '/dstatus') -TimeoutSec 120
    if ($st.DryRun) { return }

    $items = @(ConvertFrom-OsppStatus -Output $st.Output)
    $bad = @($items | Where-Object { $_.Status -ne 'LICENSED' })
    if ($items.Count -eq 0) { throw 'ospp /dstatus khong tra san pham nao - kich hoat chua thanh cong.' }
    foreach ($i in $items) { Write-DqmLog ("  {0}: {1}" -f $i.Name, $i.Status) $(if ($i.Status -eq 'LICENSED') { 'OK' } else { 'WARN' }) }
    if ($bad.Count -gt 0) {
        $null = Invoke-NativeCommand -FilePath $cscript -ArgumentList @('//nologo', $ospp, '/dhistorykms') -TimeoutSec 120
        throw "$($bad.Count) san pham chua LICENSED. Xem log o tren (ma loi ospp /ddescr:<ma>)."
    }
    Write-DqmLog 'Tat ca san pham Office da LICENSED qua KMS noi bo.' 'OK'
}

#endregion

function Invoke-OfficeReset {
    <#
    .SYNOPSIS
        Chay quy trinh: xoa key cu -> SaRA don sach -> ODT cai lai -> kich hoat KMS noi bo.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet('RemoveKeys', 'Cleanup', 'Install', 'Activate')]
        [string[]]$Steps = @('RemoveKeys', 'Cleanup', 'Install', 'Activate'),
        [string]$KmsHost,
        [int]$KmsPort = 1688,
        [string]$OfficeSourcePath,
        [ValidateSet('ProPlus', 'Visio', 'Project')]
        [string[]]$Product = @('ProPlus'),
        [ValidateSet('2021', '2024')]
        [string]$Edition = '2021',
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
        $log = Initialize-DqmLog -Folder $LogFolder -Sink $LogSink
        Write-DqmLog "Log: $log"

        if ($Steps -contains 'Install' -and -not $OfficeSourcePath) { throw 'Thieu -OfficeSourcePath (thu muc nguon cai Office, vd \\server\share\Office2021).' }
        if ($Steps -contains 'Activate' -and -not $KmsHost) { throw 'Thieu -KmsHost (ten/IP KMS noi bo).' }
        if (-not $DryRun) {
            if (-not (Test-IsAdministrator)) { throw 'Can chay PowerShell bang quyen Administrator.' }
            if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) { throw 'Hay chay bang PowerShell 64-bit.' }
        }

        if ($Steps -contains 'Activate') {
            if (-not (Test-KmsHostName -Name $KmsHost)) { throw "Ten/IP KMS khong hop le: '$KmsHost'." }
            if ($KmsPort -lt 1 -or $KmsPort -gt 65535) { throw "Cong KMS khong hop le: $KmsPort." }
            # Kiem tra som, truoc cac buoc pha huy (go key/Office), de khong bo do may neu KMS khong toi duoc.
            if ($Steps.Count -gt 1) { Assert-DqmKmsReachable -KmsHost $KmsHost -KmsPort $KmsPort }
        }

        $work = Join-Path ([IO.Path]::GetTempPath()) ('OfficeDQM_{0:yyyyMMdd_HHmmss}' -f (Get-Date))
        New-Item -ItemType Directory -Path $work -Force | Out-Null

        # Thu tu co dinh bat chap thu tu nguoi dung nhap: xoa key (can ospp con) -> SaRA -> cai -> kich hoat.
        $order = @('RemoveKeys', 'Cleanup', 'Install', 'Activate') | Where-Object { $Steps -contains $_ }
        $results = New-Object System.Collections.Generic.List[object]
        foreach ($s in $order) {
            try {
                Test-DqmCancel
                switch ($s) {
                    'RemoveKeys' { Invoke-DqmRemoveKeys -RemoveWindowsKey:$RemoveWindowsKey }
                    'Cleanup'    { Invoke-DqmOfficeCleanup -SaraPath $SaraPath -WorkFolder $work }
                    'Install'    { Invoke-DqmOfficeInstall -OfficeSourcePath $OfficeSourcePath -Product $Product -Edition $Edition `
                                       -Language $Language -ExcludeApp $ExcludeApp -SetupExe $SetupExe -WorkFolder $work -ShowUI:$ShowInstallUI }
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
    finally { $script:DryRun = $false; $script:LogSink = $null }
}

Export-ModuleMember -Function Invoke-OfficeReset, Request-DqmCancel, Test-KmsHostName, Test-KmsConnection, New-OdtConfigXml, `
    ConvertFrom-OsppStatus, ConvertFrom-SaraOutput, Get-SaraResultKind, Invoke-NativeCommand, Initialize-DqmLog, ConvertTo-QuotedArgument
