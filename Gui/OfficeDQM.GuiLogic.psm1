#Requires -Version 5.1
<#
    Logic thuan cho GUI Office-DQM (HOM-389): khong phu thuoc WinForms nen test duoc tren Linux/Windows.
    Giao dien (OfficeDQM-Gui.ps1) chi noi cac ham nay voi Invoke-OfficeReset cua loi (src/OfficeDQM.psm1); khong co logic nghiep vu rieng.
#>

# Dung Test-KmsHostName cua loi de kiem tra host (khong viet lai mau kiem tra).
Import-Module -Name (Join-Path (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'src') 'OfficeDQM.psm1') -ErrorAction Stop

$script:AllSteps = @('RemoveKeys', 'Cleanup', 'Install', 'Activate')
$script:StepTitles = @{
    RemoveKeys = 'Xóa key cũ'
    Cleanup    = 'Dọn sạch bằng SaRA'
    Install    = 'Cài lại bằng ODT'
    Activate   = 'Kích hoạt KMS'
}
$script:DefaultKmsPort = 1688

#region Cau hinh (TC-1)

function Get-GuiConfigPath {
    param([string]$BaseFolder)
    if (-not $BaseFolder) {
        $BaseFolder = $env:ProgramData
        if (-not $BaseFolder) { $BaseFolder = [Environment]::GetFolderPath('CommonApplicationData') }
    }
    Join-Path (Join-Path $BaseFolder 'OfficeDQM') 'config.json'
}

function Read-GuiConfig {
    param([string]$Path = (Get-GuiConfigPath))
    $cfg = [pscustomobject]@{ KmsHost = ''; KmsPort = $script:DefaultKmsPort }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $cfg }
    try {
        $json = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    }
    catch { return $cfg }
    if ($null -eq $json -or $json -isnot [pscustomobject]) { return $cfg }
    $hostProp = $json.PSObject.Properties['KmsHost']
    if ($hostProp -and $hostProp.Value -is [string]) { $cfg.KmsHost = $hostProp.Value.Trim() }
    $portProp = $json.PSObject.Properties['KmsPort']
    # Chi nhan chuoi hoac so; mang/doi tuong khong duoc ep chuoi thanh so (vd [1700] -> '1700').
    if ($portProp -and ($portProp.Value -is [string] -or $portProp.Value -is [ValueType])) {
        $n = 0
        if ([int]::TryParse([string]$portProp.Value, [ref]$n) -and $n -ge 1 -and $n -le 65535) { $cfg.KmsPort = $n }
    }
    $cfg
}

function Get-GuiPackageConfigPath {
    # File cau hinh KMS do chu so huu dat canh Launch.cmd (thu muc goc cua tool); khong nam trong git.
    param([Parameter(Mandatory)][string]$ToolRoot)
    Join-Path $ToolRoot 'kms.config.json'
}

function Get-GuiKmsDefaults {
    # Gia tri ban dau cua o KMS host/Cong: file trong goi thang, roi den cau hinh da nho, roi de trong.
    # Host phai qua Test-KmsHostName (host sai thi bo ca file); cong sai thi 1688. Khong bao gio nem loi.
    param(
        [Parameter(Mandatory)][string]$ToolRoot,
        [string]$UserConfigPath
    )
    $result = [pscustomobject]@{ KmsHost = ''; KmsPort = $script:DefaultKmsPort; Source = 'none' }
    try {
        $pkg = Read-GuiConfig -Path (Get-GuiPackageConfigPath -ToolRoot $ToolRoot)
        if ($pkg.KmsHost -and (Test-KmsHostName -Name $pkg.KmsHost)) {
            $result.KmsHost = $pkg.KmsHost
            $result.KmsPort = $pkg.KmsPort
            $result.Source = 'package'
            return $result
        }
        if (-not $UserConfigPath) { $UserConfigPath = Get-GuiConfigPath }
        $user = Read-GuiConfig -Path $UserConfigPath
        $result.KmsPort = $user.KmsPort
        if ($user.KmsHost -and (Test-KmsHostName -Name $user.KmsHost)) {
            $result.KmsHost = $user.KmsHost
            $result.Source = 'user'
        }
    }
    catch { }
    $result
}

function Save-GuiConfig {
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$KmsHost = '',
        [int]$KmsPort = $script:DefaultKmsPort
    )
    $dir = Split-Path -Path $Path -Parent
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    # Chi luu dung hai truong KmsHost va KmsPort; khong luu mat khau/duong dan/lua chon khac.
    $json = [ordered]@{ KmsHost = $KmsHost.Trim(); KmsPort = $KmsPort } | ConvertTo-Json
    [IO.File]::WriteAllText($Path, $json, (New-Object System.Text.UTF8Encoding($false)))
}

#endregion

#region Cau hinh -> tham so (TC-2, TC-3)

function New-GuiSettings {
    param([pscustomobject]$Config)
    $kmsHost = ''
    $kmsPort = $script:DefaultKmsPort
    if ($Config) {
        if ($Config.KmsHost) { $kmsHost = [string]$Config.KmsHost }
        if ($Config.KmsPort) { $kmsPort = [int]$Config.KmsPort }
    }
    [pscustomobject]@{
        KmsHost          = $kmsHost
        KmsPort          = $kmsPort
        Suite            = 'M365'
        Edition          = '2021'
        AddOn            = @()
        Language         = 'en-us'
        RemoveWindowsKey = $false
    }
}

function Test-GuiNeedsKms {
    # Chi ban Volume (LTSC hoac Visio/Project) moi dung KMS; Microsoft 365 Apps kich hoat bang dang nhap.
    param([Parameter(Mandatory)]$Settings)
    ([string]$Settings.Suite -eq 'LTSC') -or (@($Settings.AddOn).Count -gt 0)
}

function Test-GuiSettings {
    param([Parameter(Mandatory)]$Settings)
    $errs = New-Object System.Collections.Generic.List[string]
    $suite = [string]$Settings.Suite
    $addOn = @($Settings.AddOn)
    if ($suite -notin @('M365', 'LTSC', 'None')) { $errs.Add('Chưa chọn bộ Office hợp lệ.') }
    if ([string]$Settings.Edition -notin @('2021', '2024')) { $errs.Add('Phiên bản Office phải là 2021 hoặc 2024.') }
    if ($suite -eq 'None' -and $addOn.Count -eq 0) { $errs.Add('Chọn "Chỉ Visio/Project" thì phải tick ít nhất một sản phẩm (Visio hoặc Project).') }
    if (-not ([string]$Settings.Language).Trim()) { $errs.Add('Chưa nhập ngôn ngữ (ví dụ en-us, vi-vn).') }
    if (Test-GuiNeedsKms -Settings $Settings) {
        $kmsHost = ([string]$Settings.KmsHost).Trim()
        if (-not $kmsHost) { $errs.Add('Cần nhập KMS host (máy chủ KMS nội bộ) vì có Visio/Project hoặc Office LTSC.') }
        elseif (-not (Test-KmsHostName -Name $kmsHost)) { $errs.Add("KMS host không hợp lệ: '$kmsHost' (chỉ gồm chữ, số, dấu chấm và gạch ngang).") }
        $port = 0
        if (-not ([int]::TryParse([string]$Settings.KmsPort, [ref]$port)) -or $port -lt 1 -or $port -gt 65535) {
            $errs.Add("Cổng KMS không hợp lệ: '$($Settings.KmsPort)' (từ 1 đến 65535).")
        }
    }
    @($errs)
}

function ConvertTo-GuiResetParameters {
    param(
        [Parameter(Mandatory)]$Settings,
        [string[]]$Steps = $script:AllSteps,
        [switch]$DryRun
    )
    $p = @{
        Suite        = [string]$Settings.Suite
        Edition      = [string]$Settings.Edition
        AddOn        = [string[]]@($Settings.AddOn)
        Language     = [string[]]@(([string]$Settings.Language).Trim())
        Architecture = '64'
        Steps        = [string[]]@($Steps)
    }
    if (Test-GuiNeedsKms -Settings $Settings) {
        $p.KmsHost = ([string]$Settings.KmsHost).Trim()
        $p.KmsPort = [int]$Settings.KmsPort
    }
    if ($Settings.RemoveWindowsKey) { $p.RemoveWindowsKey = $true }
    if ($DryRun) { $p.DryRun = $true }
    $p
}

#endregion

#region Bo cuc man 1 (TC-10, TC-11)

function Get-GuiKmsHintText {
    'Chỉ cần khi cài Visio/Project hoặc Office LTSC. Nếu chủ sở hữu đã đặt file kms.config.json cạnh Launch.cmd thì ô này được điền sẵn; nếu không, giá trị bạn nhập được nhớ ở thư mục ProgramData\OfficeDQM (không nằm trong mã nguồn).'
}

function Get-GuiWinWarnText {
    'Cảnh báo: Windows sẽ mất kích hoạt cho đến khi nhập lại key hợp lệ. Mặc định tắt, chỉ bật khi thật sự cần.'
}

function New-GuiRect {
    param([int]$X, [int]$Y, [int]$Width, [int]$Height)
    [pscustomobject]@{ X = $X; Y = $Y; Width = $Width; Height = $Height }
}

function Get-GuiTextHeight {
    # Chieu cao du cho van ban xuong dong: uoc tinh 8 px/ky tu, 20 px/dong (it nhat 1 dong).
    param([string]$Text, [int]$Width)
    $lines = 1
    if ($Width -gt 0 -and $Text) { $lines = [Math]::Max(1, [int][Math]::Ceiling($Text.Length * 8.0 / $Width)) }
    $lines * 20
}

function Get-GuiConfigLayout {
    # Toa do (X, Y, Width, Height) cua MOI o man 1, tinh tu be rong vung chua; o Cong cung hang voi KMS host, chua le phai 16.
    # AdvancedWarn tinh theo nhom "Nang cao" (toa do con), cac o con lai theo panel.
    param(
        [Parameter(Mandatory)][int]$ClientWidth,
        [string]$HintText = (Get-GuiKmsHintText),
        [string]$WarnText = (Get-GuiWinWarnText)
    )
    $margin = 16
    $portWidth = 90
    $portX = $ClientWidth - $margin - $portWidth
    $hostWidth = $portX - $margin - $margin
    $fullWidth = $ClientWidth - (2 * $margin)

    $hintY = 62
    $hintHeight = Get-GuiTextHeight -Text $HintText -Width $fullWidth
    $suiteY = $hintY + $hintHeight + 8
    $checkY = $suiteY + 24 + 46
    $groupY = $checkY + 48
    $warnWidth = $fullWidth - 28
    $warnHeight = Get-GuiTextHeight -Text $WarnText -Width $warnWidth
    $groupHeight = [Math]::Max(96, 52 + $warnHeight + 8)

    [pscustomobject]@{
        HostLabel     = New-GuiRect $margin 10 $hostWidth 22
        HostBox       = New-GuiRect $margin 34 $hostWidth 24
        PortLabel     = New-GuiRect $portX 10 $portWidth 22
        PortBox       = New-GuiRect $portX 34 $portWidth 24
        Hint          = New-GuiRect $margin $hintY $fullWidth $hintHeight
        SuiteLabel    = New-GuiRect 16 $suiteY 200 22
        SuiteBox      = New-GuiRect 16 ($suiteY + 24) 300 24
        EditionLabel  = New-GuiRect 340 $suiteY 100 22
        EditionBox    = New-GuiRect 340 ($suiteY + 24) 100 24
        LangLabel     = New-GuiRect 464 $suiteY 100 22
        LangBox       = New-GuiRect 464 ($suiteY + 24) 120 24
        VisioCheck    = New-GuiRect 16 $checkY 300 24
        ProjectCheck  = New-GuiRect 340 $checkY 300 24
        AdvancedGroup = New-GuiRect $margin $groupY $fullWidth $groupHeight
        AdvancedWarn  = New-GuiRect 14 52 $warnWidth $warnHeight
    }
}

function Set-GuiRect {
    # Dat Left/Top/Width/Height cua mot o tu o chu nhat (X, Y, Width, Height); khong dung Anchor.
    param(
        [Parameter(Mandatory)]$Control,
        [Parameter(Mandatory)]$Rect
    )
    $Control.Left = [int]$Rect.X
    $Control.Top = [int]$Rect.Y
    $Control.Width = [int]$Rect.Width
    $Control.Height = [int]$Rect.Height
}

#endregion

#region Ke hoach + man hinh xac nhan (TC-4, TC-5)

function Get-GuiStepTitle {
    param([Parameter(Mandatory)][string]$Id)
    if ($script:StepTitles.ContainsKey($Id)) { return $script:StepTitles[$Id] }
    $Id
}

function Get-GuiStepPlan {
    param(
        [Parameter(Mandatory)]$Settings,
        [ValidateSet('RemoveKeys', 'Cleanup', 'Install', 'Activate')][string]$FromStep = 'RemoveKeys'
    )
    $from = [array]::IndexOf($script:AllSteps, $FromStep)
    $needsKms = Test-GuiNeedsKms -Settings $Settings
    for ($i = 0; $i -lt $script:AllSteps.Count; $i++) {
        $id = $script:AllSteps[$i]
        $enabled = $true
        $reason = ''
        if ($i -lt $from) {
            $enabled = $false
            $reason = 'Đã xong ở lần chạy trước.'
        }
        elseif ($id -eq 'Activate' -and -not $needsKms) {
            $enabled = $false
            $reason = 'Microsoft 365 Apps kích hoạt bằng đăng nhập tài khoản, không dùng KMS.'
        }
        [pscustomobject]@{ Index = $i + 1; Id = $id; Title = $script:StepTitles[$id]; Enabled = $enabled; SkipReason = $reason }
    }
}

function Get-GuiSuiteText {
    param([string]$Suite)
    switch ($Suite) {
        'M365' { 'Microsoft 365 Apps' }
        'LTSC' { 'Office LTSC (bản Volume)' }
        default { 'Chỉ Visio / Project (bản Volume)' }
    }
}

function Get-GuiSummary {
    param(
        [Parameter(Mandatory)]$Settings,
        [ValidateSet('RemoveKeys', 'Cleanup', 'Install', 'Activate')][string]$FromStep = 'RemoveKeys',
        [switch]$DryRun
    )
    $plan = @(Get-GuiStepPlan -Settings $Settings -FromStep $FromStep)
    $lines = New-Object System.Collections.Generic.List[string]
    $addOn = @($Settings.AddOn)
    $product = Get-GuiSuiteText -Suite ([string]$Settings.Suite)
    if ($addOn.Count -gt 0) { $product += ' + ' + ($addOn -join ' + ') }
    $lines.Add("Sản phẩm: $product, phiên bản $($Settings.Edition), ngôn ngữ $(([string]$Settings.Language).Trim()), 64-bit.")
    if ($DryRun) { $lines.Add('CHẠY THỬ (DryRun): chỉ in các lệnh sẽ chạy, không thay đổi máy, không tạo file/log.') }
    $lines.Add('')
    $lines.Add('Các bước sẽ chạy:')
    foreach ($s in $plan) {
        if ($s.Enabled) { $lines.Add("  $($s.Index). $($s.Title)") }
        else { $lines.Add("  $($s.Index). $($s.Title) - bỏ qua ($($s.SkipReason))") }
    }
    $activate = $plan | Where-Object { $_.Id -eq 'Activate' }
    if ($activate.Enabled) {
        $lines.Add('')
        $lines.Add("KMS dùng để kích hoạt: $(([string]$Settings.KmsHost).Trim()):$($Settings.KmsPort)")
    }
    if ($Settings.RemoveWindowsKey) {
        $lines.Add('')
        $lines.Add('CẢNH BÁO: đã bật "Gỡ cả key Windows" - Windows sẽ mất kích hoạt cho đến khi nhập lại key hợp lệ.')
    }
    $lines.Add('')
    $lines.Add('Trước khi bắt đầu:')
    $lines.Add('  - Lưu và đóng Word/Excel/Outlook/Teams (và mọi ứng dụng Office khác).')
    $lines.Add('  - Máy cần có Internet (tải công cụ trực tiếp từ Microsoft).')
    $lines.Add('  - Nên khởi động lại máy sau bước 2 (Dọn sạch bằng SaRA) nếu Microsoft yêu cầu; sau khi xong có nút khởi động lại.')
    if ($activate.Enabled -or [string]$Settings.Suite -eq 'M365') {
        $lines.Add('')
        $lines.Add('Lưu ý: KMS chỉ kích hoạt bản Volume, không kích hoạt Microsoft 365 (Microsoft 365 kích hoạt bằng đăng nhập tài khoản có bản quyền).')
    }
    @($lines)
}

#endregion

#region Trang thai tien trinh tu log cua loi (TC-6, TC-7, TC-8)

function New-GuiProgressState {
    param([Parameter(Mandatory)][object[]]$Plan)
    $steps = @(foreach ($s in $Plan) {
            $status = if ($s.Enabled) { 'Pending' } else { 'Skipped' }
            [pscustomobject]@{ Index = $s.Index; Id = $s.Id; Title = $s.Title; Status = $status }
        })
    [pscustomobject]@{ Preparing = $true; Finished = $false; Steps = $steps }
}

function Update-GuiProgressState {
    param(
        [Parameter(Mandatory)]$State,
        [string]$Level = 'INFO',
        [Parameter(Mandatory)][AllowEmptyString()][string]$Message
    )
    $steps = @($State.Steps)
    $open = { param($s) $s.Status -eq 'Pending' -or $s.Status -eq 'Running' }
    if ($Message -match '^=== BUOC (\d+)') {
        $n = [int]$Matches[1]
        $target = $steps | Where-Object { $_.Index -eq $n } | Select-Object -First 1
        if ($target) {
            $State.Preparing = $false
            foreach ($s in $steps) { if ($s.Index -lt $n -and (& $open $s)) { $s.Status = 'Done' } }
            if ($target.Status -ne 'Skipped') { $target.Status = 'Running' }
        }
    }
    elseif ($Message -match '^Buoc (\w+) THAT BAI') {
        $target = $steps | Where-Object { $_.Id -eq $Matches[1] } | Select-Object -First 1
        if ($target) {
            $State.Preparing = $false
            foreach ($s in $steps) { if ($s.Index -lt $target.Index -and (& $open $s)) { $s.Status = 'Done' } }
            $target.Status = if ($Message -match 'huy quy trinh') { 'Cancelled' } else { 'Failed' }
        }
    }
    elseif ($Message -match '^HOAN TAT') {
        $State.Preparing = $false
        $State.Finished = $true
        foreach ($s in $steps) { if ($s.Status -eq 'Running') { $s.Status = 'Done' } }
    }
    elseif ($Message -match '^KET THUC VOI LOI') {
        $State.Finished = $true
    }
    $State
}

function Get-GuiProgressMode {
    param([Parameter(Mandatory)]$State)
    $steps = @($State.Steps)
    $max = @($steps | Where-Object { $_.Status -ne 'Skipped' }).Count
    $value = @($steps | Where-Object { $_.Status -eq 'Done' }).Count
    $running = $steps | Where-Object { $_.Status -eq 'Running' } | Select-Object -First 1
    # SaRA/ODT chay lau va khong biet duoc phan tram that: thanh chay vo han, khong gia phan tram.
    if ($State.Preparing -or ($running -and $running.Id -in @('Cleanup', 'Install'))) {
        return [pscustomobject]@{ Mode = 'Marquee'; Value = $value; Max = $max }
    }
    [pscustomobject]@{ Mode = 'Steps'; Value = $value; Max = $max }
}

function Get-GuiLogColor {
    # Ten mau (System.Drawing.Color.FromName) de phan logic khong phu thuoc WinForms.
    param([string]$Level)
    switch ($Level) {
        'OK' { 'ForestGreen' }
        'WARN' { 'DarkOrange' }
        'ERROR' { 'Firebrick' }
        default { 'DimGray' }
    }
}

#endregion

#region Chay nen (TC-9, TC-10)

# Chay trong runspace rieng: nap loi, goi Invoke-OfficeReset, dua log vao hang doi qua -LogSink.
# Neu co yeu cau huy thi -LogSink goi Request-DqmCancel; loi dung o ranh gioi buoc ke tiep (khong giet SaRA/ODT giua chung).
$script:JobScript = {
    param($CoreModulePath, $Parameters, $Queue, $Flag)
    try {
        Import-Module -Name $CoreModulePath -Force -ErrorAction Stop
        $sink = {
            param($Level, $Message)
            $Queue.Enqueue([pscustomobject]@{ Level = [string]$Level; Message = [string]$Message })
            if ($Flag.Cancel) { Request-DqmCancel }
        }.GetNewClosure()
        $splat = @{}
        foreach ($k in $Parameters.Keys) { $splat[$k] = $Parameters[$k] }
        $splat['LogSink'] = $sink
        $out = @(Invoke-OfficeReset @splat)
        $result = $null
        if ($out.Count -gt 0) { $result = $out[$out.Count - 1] }
        [pscustomobject]@{ Result = $result; ErrorMessage = $null }
    }
    catch {
        [pscustomobject]@{ Result = $null; ErrorMessage = $_.Exception.Message }
    }
}

function Start-GuiResetJob {
    param(
        [Parameter(Mandatory)][string]$CoreModulePath,
        [Parameter(Mandatory)][hashtable]$Parameters
    )
    $queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
    $flag = [hashtable]::Synchronized(@{ Cancel = $false })
    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.Open()
    $ps = [powershell]::Create()
    $ps.Runspace = $runspace
    $null = $ps.AddScript($script:JobScript.ToString()).AddArgument($CoreModulePath).AddArgument($Parameters).AddArgument($queue).AddArgument($flag)
    $handle = $ps.BeginInvoke()
    [pscustomobject]@{ Runspace = $runspace; PowerShell = $ps; Handle = $handle; Queue = $queue; Flag = $flag; Received = $null; Closed = $false }
}

function Test-GuiJobCompleted {
    param([Parameter(Mandatory)]$Job)
    [bool]$Job.Handle.IsCompleted
}

function Get-GuiJobMessages {
    param([Parameter(Mandatory)]$Job)
    $item = $null
    while ($Job.Queue.TryDequeue([ref]$item)) { $item }
}

function Request-GuiJobCancel {
    param([Parameter(Mandatory)]$Job)
    $Job.Flag.Cancel = $true
}

function Receive-GuiJobResult {
    # Lay ket qua khi job xong; KHONG dong job (GUI goi Close-GuiJob ngay sau do).
    param([Parameter(Mandatory)]$Job)
    if ($null -ne $Job.Received) { return $Job.Received }
    if (-not $Job.Handle.IsCompleted) { throw 'Tác vụ nền chưa xong, chưa lấy được kết quả.' }
    try {
        $out = @($Job.PowerShell.EndInvoke($Job.Handle))
        $r = $out | Where-Object { $_ -and $_.PSObject.Properties['ErrorMessage'] } | Select-Object -Last 1
        if (-not $r) { $r = [pscustomobject]@{ Result = $null; ErrorMessage = 'Tác vụ nền kết thúc nhưng không trả kết quả.' } }
    }
    catch {
        $r = [pscustomobject]@{ Result = $null; ErrorMessage = $_.Exception.Message }
    }
    $Job.Received = $r
    $r
}

function Close-GuiJob {
    # Giai phong tai nguyen: Dispose PowerShell roi dong + Dispose runspace. Goi lan hai khong loi.
    param([Parameter(Mandatory)]$Job)
    if ($Job.Closed) { return }
    if (-not $Job.Handle.IsCompleted) { throw 'Tác vụ nền chưa xong, không thể đóng.' }
    try { $Job.PowerShell.Dispose() }
    finally {
        try { $Job.Runspace.Close() }
        finally {
            $Job.Runspace.Dispose()
            $Job.Closed = $true
        }
    }
}

#endregion

#region Ket qua + goi y loi (TC-11, TC-12)

function Get-GuiErrorHint {
    param([string]$Message)
    $m = [string]$Message
    $rules = @(
        @{ P = 'Con ung dung Office dang mo'; H = 'Office đang mở: hãy lưu và đóng Word, Excel, Outlook, Teams (và mọi ứng dụng Office khác, kể cả biểu tượng ở khay hệ thống) rồi bấm [Chạy lại từ bước lỗi].' }
        @{ P = 'toi KMS|Thieu -KmsHost'; H = 'Không tới được máy chủ KMS: kiểm tra mạng nội bộ/VPN, tường lửa và đúng KMS host + cổng (mặc định 1688), rồi chạy lại từ bước lỗi.' }
        @{ P = 'toi Microsoft'; H = 'Không tới được Microsoft: kiểm tra kết nối Internet, proxy và tường lửa (cần ra được aka.ms, download.microsoft.com, officecdn.microsoft.com cổng 443), rồi chạy lại.' }
        @{ P = 'quyen Administrator'; H = 'Cần quyền quản trị: đóng cửa sổ này và mở lại bằng Launch.cmd (nó sẽ hiện hộp thoại UAC), chọn Yes.' }
        @{ P = '64-bit'; H = 'Cần PowerShell 64-bit: hãy mở công cụ bằng Launch.cmd (tự chọn PowerShell 64-bit), không chạy trực tiếp bằng bản 32-bit.' }
        @{ P = 'chu ky so|publisher|Microsoft Corporation'; H = 'File tải về không có chữ ký số hợp lệ của Microsoft nên công cụ từ chối chạy. Kiểm tra proxy/phần mềm bảo mật có can thiệp file tải về không, rồi thử lại.' }
        @{ P = 'SaRA'; H = 'SaRA (công cụ gỡ Office của Microsoft) báo lỗi. Mỗi bản SaRA tự hết hạn sau 90 ngày; công cụ luôn tải bản mới nhất, nên hãy kiểm tra Internet rồi thử lại. Xem chi tiết trong file log.' }
        @{ P = 'ODT setup\.exe that bai(?:\s*\(exit (\d+)\))?'; H = $null }
        @{ P = 'Cong KMS khong hop le'; H = 'Cổng KMS không hợp lệ: nhập số từ 1 đến 65535 (mặc định 1688) ở màn hình Cấu hình.' }
        @{ P = 'Ten/IP KMS khong hop le'; H = 'KMS host không hợp lệ: chỉ nhập tên máy hoặc IPv4 (chữ, số, dấu chấm, gạch ngang), không có khoảng trắng hay ký tự đặc biệt.' }
        @{ P = 'ospp'; H = 'Kích hoạt bằng ospp không thành công: kiểm tra KMS host/cổng, mạng tới KMS, và Office Volume đã cài đúng (xem mã lỗi ospp trong log, tra bằng ospp /ddescr).' }
        @{ P = 'LICENSED'; H = 'Có sản phẩm chưa ở trạng thái LICENSED: xem log, kiểm tra KMS host/cổng rồi chạy lại bước Kích hoạt.' }
        @{ P = 'da huy quy trinh'; H = 'Bạn đã hủy quy trình. Các bước đã xong được giữ nguyên; bấm nút chạy tiếp ở màn Kết quả để làm nốt các bước còn lại.' }
    )
    foreach ($r in $rules) {
        if ($m -match $r.P) {
            if ($r.H) { return $r.H }
            $code = if ($Matches.ContainsKey(1)) { $Matches[1] } else { '' }
            $codeText = if ($code) { "mã thoát $code" } else { 'ODT không cài được' }
            return "ODT (setup.exe) báo lỗi ($codeText). Kiểm tra Internet, dung lượng ổ đĩa và không còn Office đang mở; xem log ODT trong thư mục làm việc ghi ở log, rồi chạy lại từ bước lỗi."
        }
    }
    'Chưa có gợi ý riêng cho lỗi này. Hãy xem file log (nút [Mở thư mục log]) để biết chi tiết, hoặc gửi log cho người hỗ trợ.'
}

function Get-GuiResultModel {
    param(
        [Parameter(Mandatory)]$Settings,
        $Result,
        [string]$ErrorMessage,
        [string[]]$LogLines = @(),
        [string[]]$Steps = $script:AllSteps,
        [switch]$DryRun
    )
    $base = @($script:AllSteps | Where-Object { $Steps -contains $_ })
    $plan = @(Get-GuiStepPlan -Settings $Settings)
    $isEnabled = { param([string]$Id) @($plan | Where-Object { $_.Id -eq $Id -and -not $_.Enabled }).Count -eq 0 }
    $resume = {
        param([string]$FromId)
        $from = [array]::IndexOf($script:AllSteps, $FromId)
        @($script:AllSteps | Where-Object { [array]::IndexOf($script:AllSteps, $_) -ge $from -and $base -contains $_ -and (& $isEnabled $_) })
    }
    $model = [pscustomobject]@{
        Success = $false; Cancelled = $false; DryRun = [bool]$DryRun
        Licenses = @(); KmsHost = ''; KmsPort = $null; LogFile = $null
        FailedStep = $null; FailedStepTitle = $null; CancelledBefore = $null
        Error = $null; Hint = $null; ResumeSteps = @(); RestartRecommended = $false
    }
    if ($null -eq $Result) {
        $model.FailedStep = 'Prepare'
        $model.FailedStepTitle = 'Chuẩn bị (kiểm tra mạng, tải và xác minh công cụ)'
        $model.Error = if ($ErrorMessage) { $ErrorMessage } else { 'Quy trình dừng trước khi có kết quả.' }
        $model.Hint = Get-GuiErrorHint -Message $model.Error
        $model.ResumeSteps = @($base | Where-Object { & $isEnabled $_ })
        return $model
    }
    $model.LogFile = $Result.LogFile
    $stepResults = @($Result.Steps)
    $cleanupDone = $stepResults | Where-Object { $_.Step -eq 'Cleanup' -and $_.Success }
    $model.RestartRecommended = ([bool]$cleanupDone -and -not $DryRun)
    if ($Result.Success) {
        $model.Success = $true
        if (-not $DryRun) {
            foreach ($line in $LogLines) {
                if ($line -match '^\s+(?<name>[^<:/][^:]*?):\s+(?<status>[A-Z][A-Z_]+)\s*$') {
                    $model.Licenses += [pscustomobject]@{ Name = $Matches['name']; Status = $Matches['status'] }
                }
            }
        }
        $activated = $stepResults | Where-Object { $_.Step -eq 'Activate' -and $_.Success }
        if ($activated) {
            $model.KmsHost = ([string]$Settings.KmsHost).Trim()
            $model.KmsPort = [int]$Settings.KmsPort
        }
        return $model
    }
    $bad = $stepResults | Where-Object { -not $_.Success } | Select-Object -First 1
    if (-not $bad) {
        $model.FailedStep = 'Prepare'
        $model.FailedStepTitle = 'Chuẩn bị (kiểm tra mạng, tải và xác minh công cụ)'
        $model.Error = if ($ErrorMessage) { $ErrorMessage } else { 'Quy trình kết thúc với lỗi, xem log.' }
        $model.Hint = Get-GuiErrorHint -Message $model.Error
        $model.ResumeSteps = @($base)
        return $model
    }
    $model.Error = [string]$bad.Error
    $model.Hint = Get-GuiErrorHint -Message $model.Error
    if ($model.Error -match 'da huy quy trinh') {
        $model.Cancelled = $true
        $model.CancelledBefore = $bad.Step
    }
    else {
        $model.FailedStep = $bad.Step
        $model.FailedStepTitle = Get-GuiStepTitle -Id $bad.Step
    }
    $model.ResumeSteps = @(& $resume ([string]$bad.Step))
    $model
}

#endregion

#region Moi truong (TC-13)

function Get-GuiEnvironmentProblems {
    param(
        [Parameter(Mandatory)][bool]$IsWindows,
        [Parameter(Mandatory)][bool]$IsAdministrator,
        [Parameter(Mandatory)][bool]$Is64BitOs,
        [Parameter(Mandatory)][bool]$Is64BitProcess,
        [switch]$DryRun
    )
    $p = New-Object System.Collections.Generic.List[string]
    if (-not $IsWindows) { $p.Add('Công cụ chỉ chạy trên Windows.') }
    if (-not $IsAdministrator -and -not $DryRun) { $p.Add('Cần quyền Administrator: hãy mở bằng Launch.cmd và chọn Yes ở hộp thoại UAC.') }
    if ($Is64BitOs -and -not $Is64BitProcess) { $p.Add('Đang chạy bằng PowerShell 32-bit trên Windows 64-bit: hãy mở bằng Launch.cmd để dùng PowerShell 64-bit.') }
    @($p)
}

#endregion

Export-ModuleMember -Function Get-GuiConfigPath, Read-GuiConfig, Save-GuiConfig, Get-GuiPackageConfigPath, Get-GuiKmsDefaults, `
    Get-GuiKmsHintText, Get-GuiWinWarnText, Get-GuiConfigLayout, Set-GuiRect, New-GuiSettings, Test-GuiSettings, ConvertTo-GuiResetParameters, `
    Get-GuiStepPlan, Get-GuiStepTitle, Get-GuiSummary, New-GuiProgressState, Update-GuiProgressState, Get-GuiProgressMode, Get-GuiLogColor, `
    Start-GuiResetJob, Test-GuiJobCompleted, Get-GuiJobMessages, Request-GuiJobCancel, Receive-GuiJobResult, Close-GuiJob, `
    Get-GuiResultModel, Get-GuiErrorHint, Get-GuiEnvironmentProblems
