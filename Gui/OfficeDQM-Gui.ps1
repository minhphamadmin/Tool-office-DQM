#Requires -Version 5.1
<#
.SYNOPSIS
    Giao dien WinForms cho Office-DQM (HOM-389): Cau hinh -> Xac nhan -> Tien trinh -> Ket qua.
.DESCRIPTION
    Lop mong goi Invoke-OfficeReset cua src/OfficeDQM.psm1; moi logic nam o OfficeDQM.GuiLogic.psm1 (da co test).
    Mo bang Launch.cmd (xin UAC, PowerShell 64-bit, -STA). Loi chay trong runspace rieng nen cua so khong bi treo.
#>
$ErrorActionPreference = 'Stop'

$script:IsWin = ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT)
if (-not $script:IsWin) {
    Write-Host 'Cong cu chi chay tren Windows.'
    exit 1
}

Import-Module -Name (Join-Path $PSScriptRoot 'OfficeDQM.GuiLogic.psm1') -Force
$script:CoreModulePath = Join-Path (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'src') 'OfficeDQM.psm1'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

#region Trang thai

$script:IsAdmin = $false
try {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $script:IsAdmin = ([Security.Principal.WindowsPrincipal]$identity).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
catch { $script:IsAdmin = $false }

$script:KmsDefaults = Get-GuiKmsDefaults -ToolRoot (Split-Path -Path $PSScriptRoot -Parent)
$script:Settings = New-GuiSettings -Config $script:KmsDefaults
$script:Job = $null
$script:Timer = $null
$script:TickBusy = $false
$script:TickErrorShown = $false
$script:Progress = $null
$script:RunMessages = New-Object System.Collections.Generic.List[string]
$script:RunSteps = @()
$script:RunDryRun = $false
$script:Stopwatch = New-Object System.Diagnostics.Stopwatch
$script:LastBarMode = ''
$script:Model = $null
$script:CanRealRun = $true

#endregion

#region Ham tro giup giao dien

function New-Point { param([int]$X, [int]$Y) New-Object System.Drawing.Point($X, $Y) }
function New-Size { param([int]$W, [int]$H) New-Object System.Drawing.Size($W, $H) }

function Show-Msg {
    param([string]$Text, [string]$Title = 'Office-DQM', [string]$Icon = 'Information', [string]$Buttons = 'OK', [string]$Default = 'Button1')
    [System.Windows.Forms.MessageBox]::Show($script:Form, $Text, $Title,
        [System.Windows.Forms.MessageBoxButtons]$Buttons, [System.Windows.Forms.MessageBoxIcon]$Icon, [System.Windows.Forms.MessageBoxDefaultButton]$Default)
}

function Invoke-Guarded {
    # Loi trong su kien khong duoc nuot im: hien hop thoai.
    param([scriptblock]$Action)
    try { & $Action }
    catch { $null = Show-Msg -Text ("Lỗi không mong đợi: " + $_.Exception.Message) -Title 'Office-DQM' -Icon 'Error' }
}

function New-Label {
    # X/Y/W/H la toa do tam; o man 1 dung Set-GuiRect + Get-GuiConfigLayout de dat lai.
    param([string]$Text, [int]$X = 0, [int]$Y = 0, [int]$W = 100, [int]$H = 22)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.Location = New-Point $X $Y
    $l.Size = New-Size $W $H
    $l
}

function New-Button {
    param([string]$Text, [int]$W = 170)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Size = New-Size $W 32
    $b.Margin = New-Object System.Windows.Forms.Padding(6)
    $b
}

function New-ButtonBar {
    param([int]$Height = 50)
    $bar = New-Object System.Windows.Forms.FlowLayoutPanel
    $bar.Dock = 'Bottom'
    $bar.Height = $Height
    $bar.FlowDirection = 'LeftToRight'
    $bar.WrapContents = $true
    $bar.Padding = New-Object System.Windows.Forms.Padding(6, 4, 6, 4)
    $bar
}

function New-ReadOnlyText {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Multiline = $true
    $t.ReadOnly = $true
    $t.ScrollBars = 'Vertical'
    $t.Dock = 'Fill'
    $t.BackColor = [System.Drawing.Color]::White
    $t
}

#endregion

#region Khung cua so + 4 man hinh

$script:Form = New-Object System.Windows.Forms.Form
$script:Form.Text = 'Office-DQM'
$script:Form.Size = New-Size 880 660
$script:Form.MinimumSize = New-Size 760 560
$script:Form.StartPosition = 'CenterScreen'
$script:Form.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)

# Man 1: Cau hinh
$script:Panel1 = New-Object System.Windows.Forms.Panel
$script:Panel1.Dock = 'Fill'
$script:SuiteValues = @('M365', 'LTSC', 'None')

# Vi tri/kich thuoc cac o man 1 do Update-ConfigLayout (Get-GuiConfigLayout + Set-GuiRect) dat, khong dung Anchor.
$script:LblHost = New-Label 'KMS host (máy chủ KMS nội bộ):'
$script:TxtHost = New-Object System.Windows.Forms.TextBox
$script:TxtHost.Text = [string]$script:KmsDefaults.KmsHost
$script:LblPort = New-Label 'Cổng:'
$script:NumPort = New-Object System.Windows.Forms.NumericUpDown
$script:NumPort.Minimum = 1
$script:NumPort.Maximum = 65535
$script:NumPort.Value = [int]$script:KmsDefaults.KmsPort
$script:LblSuite = New-Label 'Bộ Office:'
$script:CmbSuite = New-Object System.Windows.Forms.ComboBox
$script:CmbSuite.DropDownStyle = 'DropDownList'
[void]$script:CmbSuite.Items.AddRange(@('Microsoft 365 Apps', 'Office LTSC (bản Volume)', 'Chỉ Visio / Project (bản Volume)'))
$script:CmbSuite.SelectedIndex = 0
$script:LblEdition = New-Label 'Phiên bản:'
$script:CmbEdition = New-Object System.Windows.Forms.ComboBox
$script:CmbEdition.DropDownStyle = 'DropDownList'
[void]$script:CmbEdition.Items.AddRange(@('2021', '2024'))
$script:CmbEdition.SelectedIndex = 0
$script:LblLang = New-Label 'Ngôn ngữ:'
$script:CmbLang = New-Object System.Windows.Forms.ComboBox
$script:CmbLang.DropDownStyle = 'DropDown'
[void]$script:CmbLang.Items.AddRange(@('en-us', 'vi-vn', 'ja-jp', 'ko-kr', 'zh-cn', 'fr-fr', 'de-de'))
$script:CmbLang.Text = [string]$script:Settings.Language
$script:ChkVisio = New-Object System.Windows.Forms.CheckBox
$script:ChkVisio.Text = 'Visio (bản Volume, kích hoạt KMS)'
$script:ChkProject = New-Object System.Windows.Forms.CheckBox
$script:ChkProject.Text = 'Project (bản Volume, kích hoạt KMS)'
$script:GrpAdvanced = New-Object System.Windows.Forms.GroupBox
$script:GrpAdvanced.Text = 'Nâng cao'
$script:ChkWinKey = New-Object System.Windows.Forms.CheckBox
$script:ChkWinKey.Text = 'Gỡ cả key Windows (slmgr /upk)'
$script:ChkWinKey.Location = New-Point 14 26
$script:ChkWinKey.Size = New-Size 300 24
$script:LblWinWarn = New-Label (Get-GuiWinWarnText)
$script:LblWinWarn.ForeColor = [System.Drawing.Color]::Firebrick
[void]$script:GrpAdvanced.Controls.Add($script:ChkWinKey)
[void]$script:GrpAdvanced.Controls.Add($script:LblWinWarn)
$script:LblKmsHint = New-Label (Get-GuiKmsHintText)
$script:LblKmsHint.ForeColor = [System.Drawing.Color]::DimGray
$script:BtnNext1 = New-Button 'Tiếp tục >'
$script:Bar1 = New-ButtonBar
[void]$script:Bar1.Controls.Add($script:BtnNext1)
foreach ($c in @(
        $script:Bar1,
        $script:LblHost, $script:TxtHost, $script:LblPort, $script:NumPort, $script:LblKmsHint,
        $script:LblSuite, $script:CmbSuite, $script:LblEdition, $script:CmbEdition, $script:LblLang, $script:CmbLang,
        $script:ChkVisio, $script:ChkProject, $script:GrpAdvanced)) { [void]$script:Panel1.Controls.Add($c) }

function Update-ConfigLayout {
    # Dat vi tri/kich thuoc moi o man 1 theo be rong that cua panel (goi khi mo va moi lan panel doi kich thuoc).
    $width = $script:Panel1.ClientSize.Width
    if ($width -lt 744) { $width = [Math]::Max(744, $script:Form.ClientSize.Width) }
    $layout = Get-GuiConfigLayout -ClientWidth $width -HintText (Get-GuiKmsHintText) -WarnText (Get-GuiWinWarnText)
    Set-GuiRect -Control $script:LblHost -Rect $layout.HostLabel
    Set-GuiRect -Control $script:TxtHost -Rect $layout.HostBox
    Set-GuiRect -Control $script:LblPort -Rect $layout.PortLabel
    Set-GuiRect -Control $script:NumPort -Rect $layout.PortBox
    Set-GuiRect -Control $script:LblKmsHint -Rect $layout.Hint
    Set-GuiRect -Control $script:LblSuite -Rect $layout.SuiteLabel
    Set-GuiRect -Control $script:CmbSuite -Rect $layout.SuiteBox
    Set-GuiRect -Control $script:LblEdition -Rect $layout.EditionLabel
    Set-GuiRect -Control $script:CmbEdition -Rect $layout.EditionBox
    Set-GuiRect -Control $script:LblLang -Rect $layout.LangLabel
    Set-GuiRect -Control $script:CmbLang -Rect $layout.LangBox
    Set-GuiRect -Control $script:ChkVisio -Rect $layout.VisioCheck
    Set-GuiRect -Control $script:ChkProject -Rect $layout.ProjectCheck
    Set-GuiRect -Control $script:GrpAdvanced -Rect $layout.AdvancedGroup
    Set-GuiRect -Control $script:LblWinWarn -Rect $layout.AdvancedWarn
}
$script:Panel1.Add_Resize({ Invoke-Guarded { Update-ConfigLayout } })

# Man 2: Xac nhan
$script:Panel2 = New-Object System.Windows.Forms.Panel
$script:Panel2.Dock = 'Fill'
$script:TxtSummary = New-ReadOnlyText
$script:BtnStart = New-Button 'Bắt đầu'
$script:BtnDryRun = New-Button 'Chạy thử (DryRun)'
$script:BtnBack2 = New-Button '< Quay lại'
$script:Bar2 = New-ButtonBar
foreach ($b in @($script:BtnStart, $script:BtnDryRun, $script:BtnBack2)) { [void]$script:Bar2.Controls.Add($b) }
[void]$script:Panel2.Controls.Add($script:TxtSummary)
[void]$script:Panel2.Controls.Add($script:Bar2)

# Man 3: Tien trinh
$script:Panel3 = New-Object System.Windows.Forms.Panel
$script:Panel3.Dock = 'Fill'
$script:RtbLog = New-Object System.Windows.Forms.RichTextBox
$script:RtbLog.ReadOnly = $true
$script:RtbLog.Dock = 'Fill'
$script:RtbLog.BackColor = [System.Drawing.Color]::White
$script:RtbLog.Font = New-Object System.Drawing.Font('Consolas', 9.5)
$script:RtbLog.DetectUrls = $false
$script:LblElapsed = New-Label 'Thời gian: 00:00' 0 0 300 24
$script:LblElapsed.Dock = 'Top'
$script:LblElapsed.Padding = New-Object System.Windows.Forms.Padding(8, 4, 0, 0)
$script:Bar3Progress = New-Object System.Windows.Forms.ProgressBar
$script:Bar3Progress.Dock = 'Top'
$script:Bar3Progress.Height = 22
$script:PnlSteps = New-Object System.Windows.Forms.Panel
$script:PnlSteps.Dock = 'Top'
$script:PnlSteps.Height = 112
$script:StepLabels = @()
for ($i = 0; $i -lt 4; $i++) {
    $sl = New-Label '' 14 (6 + 26 * $i) 600 24
    $sl.Font = New-Object System.Drawing.Font('Segoe UI', 11)
    [void]$script:PnlSteps.Controls.Add($sl)
    $script:StepLabels += $sl
}
$script:BtnCancel = New-Button 'Hủy (sau bước hiện tại)' 220
$script:Bar3 = New-ButtonBar
[void]$script:Bar3.Controls.Add($script:BtnCancel)
foreach ($c in @($script:RtbLog, $script:LblElapsed, $script:Bar3Progress, $script:PnlSteps, $script:Bar3)) { [void]$script:Panel3.Controls.Add($c) }

# Man 4: Ket qua
$script:Panel4 = New-Object System.Windows.Forms.Panel
$script:Panel4.Dock = 'Fill'
$script:TxtResult = New-ReadOnlyText
$script:LblResult = New-Label '' 0 0 300 44
$script:LblResult.Dock = 'Top'
$script:LblResult.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
$script:LblResult.Padding = New-Object System.Windows.Forms.Padding(8, 8, 0, 0)
$script:BtnResume = New-Button 'Chạy lại từ bước lỗi' 190
$script:BtnCopyLog = New-Button 'Sao chép log' 150
$script:BtnOpenLog = New-Button 'Mở thư mục log' 150
$script:BtnRestart = New-Button 'Khởi động lại máy' 170
$script:BtnAgain = New-Button 'Làm lại từ đầu' 150
$script:BtnClose = New-Button 'Đóng' 100
$script:Bar4 = New-ButtonBar 88
foreach ($b in @($script:BtnResume, $script:BtnCopyLog, $script:BtnOpenLog, $script:BtnRestart, $script:BtnAgain, $script:BtnClose)) { [void]$script:Bar4.Controls.Add($b) }
foreach ($c in @($script:TxtResult, $script:LblResult, $script:Bar4)) { [void]$script:Panel4.Controls.Add($c) }

# Tieu de man hinh (Dock Top) them sau cung de khong de len cac man Fill
$script:LblHeader = New-Label '' 0 0 300 46
$script:LblHeader.Dock = 'Top'
$script:LblHeader.Font = New-Object System.Drawing.Font('Segoe UI', 15, [System.Drawing.FontStyle]::Bold)
$script:LblHeader.Padding = New-Object System.Windows.Forms.Padding(10, 10, 0, 0)

foreach ($c in @($script:Panel1, $script:Panel2, $script:Panel3, $script:Panel4, $script:LblHeader)) { [void]$script:Form.Controls.Add($c) }
Update-ConfigLayout

#endregion

#region Dieu huong + doc/ghi cau hinh

function Show-Screen {
    param([ValidateSet(1, 2, 3, 4)][int]$Number)
    $titles = @{ 1 = '1/4  Cấu hình'; 2 = '2/4  Xác nhận'; 3 = '3/4  Tiến trình'; 4 = '4/4  Kết quả' }
    $panels = @{ 1 = $script:Panel1; 2 = $script:Panel2; 3 = $script:Panel3; 4 = $script:Panel4 }
    foreach ($k in $panels.Keys) { $panels[$k].Visible = ($k -eq $Number) }
    $script:LblHeader.Text = 'Office-DQM  -  ' + $titles[$Number]
}

function Get-SettingsFromControls {
    $addOn = @()
    if ($script:ChkVisio.Checked) { $addOn += 'Visio' }
    if ($script:ChkProject.Checked) { $addOn += 'Project' }
    [pscustomobject]@{
        KmsHost          = $script:TxtHost.Text.Trim()
        KmsPort          = [int]$script:NumPort.Value
        Suite            = $script:SuiteValues[$script:CmbSuite.SelectedIndex]
        Edition          = [string]$script:CmbEdition.SelectedItem
        AddOn            = $addOn
        Language         = $script:CmbLang.Text.Trim()
        RemoveWindowsKey = [bool]$script:ChkWinKey.Checked
    }
}

#endregion

#region Chay quy trinh

function Complete-Job {
    # Lay ket qua roi giai phong job nen (Receive -> Close moi lan job ket thuc, ke ca khi Receive loi).
    # $script:Job luon ve null, ke ca khi Close-GuiJob ngem loi (neu khong FormClosing se chan dong cua so mai mai).
    try {
        try { $received = Receive-GuiJobResult -Job $script:Job }
        finally { Close-GuiJob -Job $script:Job }
    }
    finally { $script:Job = $null }
    $received
}

function Stop-RunTimer {
    if ($script:Timer) {
        $script:Timer.Stop()
        $script:Timer.Dispose()
        $script:Timer = $null
    }
    $script:Stopwatch.Stop()
}

function Add-LogLine {
    param($Message)
    [void]$script:RunMessages.Add([string]$Message.Message)
    $null = Update-GuiProgressState -State $script:Progress -Level $Message.Level -Message $Message.Message
    $script:RtbLog.SelectionStart = $script:RtbLog.TextLength
    $script:RtbLog.SelectionLength = 0
    $script:RtbLog.SelectionColor = [System.Drawing.Color]::FromName((Get-GuiLogColor -Level $Message.Level))
    $script:RtbLog.AppendText(('[{0:HH:mm:ss}] [{1}] {2}{3}' -f (Get-Date), $Message.Level, $Message.Message, [Environment]::NewLine))
    $script:RtbLog.ScrollToCaret()
}

function Update-ProgressUi {
    $statusText = @{ Pending = 'chờ'; Running = 'đang chạy'; Done = 'xong'; Failed = 'lỗi'; Skipped = 'bỏ qua'; Cancelled = 'đã hủy' }
    $statusColor = @{ Pending = 'Gray'; Running = 'RoyalBlue'; Done = 'ForestGreen'; Failed = 'Firebrick'; Skipped = 'Gray'; Cancelled = 'DarkOrange' }
    $steps = @($script:Progress.Steps)
    for ($i = 0; $i -lt $steps.Count; $i++) {
        $s = $steps[$i]
        $label = $script:StepLabels[$i]
        $label.Text = '{0}. {1}  -  {2}' -f $s.Index, $s.Title, $statusText[$s.Status]
        $label.ForeColor = [System.Drawing.Color]::FromName($statusColor[$s.Status])
        $style = [System.Drawing.FontStyle]::Regular
        if ($s.Status -eq 'Running') { $style = [System.Drawing.FontStyle]::Bold }
        if ($label.Font.Style -ne $style) { $label.Font = New-Object System.Drawing.Font($label.Font.FontFamily, $label.Font.Size, $style) }
    }
    $mode = Get-GuiProgressMode -State $script:Progress
    if ($mode.Mode -eq 'Marquee') {
        if ($script:LastBarMode -ne 'Marquee') {
            $script:Bar3Progress.Style = 'Marquee'
            $script:Bar3Progress.MarqueeAnimationSpeed = 30
            $script:LastBarMode = 'Marquee'
        }
    }
    else {
        if ($script:LastBarMode -ne 'Steps') {
            $script:Bar3Progress.MarqueeAnimationSpeed = 0
            $script:Bar3Progress.Style = 'Continuous'
            $script:LastBarMode = 'Steps'
        }
        $script:Bar3Progress.Maximum = [Math]::Max(1, [int]$mode.Max)
        $script:Bar3Progress.Value = [Math]::Min([int]$mode.Value, $script:Bar3Progress.Maximum)
    }
    $e = $script:Stopwatch.Elapsed
    $script:LblElapsed.Text = 'Thời gian: {0:00}:{1:00}' -f [int][Math]::Floor($e.TotalMinutes), $e.Seconds
}

function Show-Result {
    param($Model)
    $script:Model = $Model
    $lines = New-Object System.Collections.Generic.List[string]
    if ($Model.Success -and $Model.DryRun) {
        $script:LblResult.Text = 'Chạy thử xong (máy không bị thay đổi)'
        $script:LblResult.ForeColor = [System.Drawing.Color]::RoyalBlue
        $lines.Add('Các lệnh sẽ chạy đã được in ở khung log (màn Tiến trình). Không có file hay log nào được tạo.')
    }
    elseif ($Model.Success) {
        $script:LblResult.Text = 'Hoàn tất'
        $script:LblResult.ForeColor = [System.Drawing.Color]::ForestGreen
        if (@($Model.Licenses).Count -gt 0) {
            $lines.Add('Trạng thái kích hoạt:')
            foreach ($l in @($Model.Licenses)) { $lines.Add("  $($l.Name): $($l.Status)") }
        }
        if ($Model.KmsHost) { $lines.Add("KMS đã dùng: $($Model.KmsHost):$($Model.KmsPort)") }
        if ([string]$script:Settings.Suite -eq 'M365') {
            $lines.Add('Microsoft 365 Apps không kích hoạt bằng KMS: mở Word > File > Account > Sign in bằng tài khoản có bản quyền.')
        }
    }
    elseif ($Model.Cancelled) {
        $script:LblResult.Text = 'Đã hủy'
        $script:LblResult.ForeColor = [System.Drawing.Color]::DarkOrange
        $lines.Add('Quy trình dừng ở cuối bước trước. Các bước đã xong được giữ nguyên, bước chưa chạy không chạy.')
        $lines.Add("Bước chưa chạy đầu tiên: $(Get-GuiStepTitle -Id ([string]$Model.CancelledBefore))")
    }
    else {
        $script:LblResult.Text = 'Lỗi ở bước: ' + $Model.FailedStepTitle
        $script:LblResult.ForeColor = [System.Drawing.Color]::Firebrick
        $lines.Add("Lỗi: $($Model.Error)")
        $lines.Add('')
        $lines.Add("Gợi ý: $($Model.Hint)")
    }
    $lines.Add('')
    if ($Model.LogFile) { $lines.Add("Vị trí log: $($Model.LogFile)") } else { $lines.Add('Lần chạy này không tạo file log.') }
    if ($Model.RestartRecommended) { $lines.Add('Nên khởi động lại máy (Office đã được gỡ/cài lại).') }
    $script:TxtResult.Text = ($lines -join [Environment]::NewLine)
    $script:BtnResume.Visible = (-not $Model.Success) -and (@($Model.ResumeSteps).Count -gt 0)
    $script:BtnResume.Text = if ($Model.Cancelled) { 'Chạy tiếp từ bước chưa chạy' } else { 'Chạy lại từ bước lỗi' }
    $script:BtnOpenLog.Enabled = [bool]$Model.LogFile
    Show-Screen 4
}

function Complete-Run {
    Stop-RunTimer
    $received = Complete-Job
    $model = Get-GuiResultModel -Settings $script:Settings -Result $received.Result -ErrorMessage $received.ErrorMessage `
        -LogLines $script:RunMessages.ToArray() -Steps $script:RunSteps -DryRun:$script:RunDryRun
    Show-Result $model
}

function Show-TickError {
    # Chi hien mot lan moi lan chay, de loi lap lai moi 200 ms khong tao hang loat hop thoai.
    param($ErrorRecord)
    if ($script:TickErrorShown) { return }
    $script:TickErrorShown = $true
    $null = Show-Msg -Text ("Lỗi khi theo dõi tiến trình: " + $ErrorRecord.Exception.Message) -Icon 'Error'
}

function Invoke-GuiTick {
    if ($script:TickBusy -or -not $script:Job) { return }
    $script:TickBusy = $true
    try {
        $done = $false
        try {
            foreach ($m in @(Get-GuiJobMessages -Job $script:Job)) { Add-LogLine $m }
            $done = Test-GuiJobCompleted -Job $script:Job
            if ($done) { foreach ($m in @(Get-GuiJobMessages -Job $script:Job)) { Add-LogLine $m } }
            Update-ProgressUi
        }
        catch {
            # Loi giao dien (log/thanh tien trinh) khong duoc bo roi job: van hoi job da xong chua de don dep.
            Show-TickError $_
            $done = Test-GuiJobCompleted -Job $script:Job
        }
        if ($done) { Complete-Run }
    }
    catch {
        Show-TickError $_
        # Job con song thi Timer van chay de tiep tuc theo doi; job da duoc don thi dung Timer va cho ve man hinh dau.
        if (-not $script:Job) {
            Stop-RunTimer
            Show-Screen 1
        }
    }
    finally { $script:TickBusy = $false }
}

function Start-Run {
    param([string[]]$Steps, [string]$FromStep, [bool]$DryRun)
    $problems = @(Get-GuiEnvironmentProblems -IsWindows $script:IsWin -IsAdministrator $script:IsAdmin `
            -Is64BitOs ([Environment]::Is64BitOperatingSystem) -Is64BitProcess ([Environment]::Is64BitProcess) -DryRun:$DryRun)
    if ($problems.Count -gt 0) {
        $null = Show-Msg -Text ($problems -join [Environment]::NewLine) -Icon 'Warning'
        return
    }
    $plan = @(Get-GuiStepPlan -Settings $script:Settings -FromStep $FromStep)
    $runSteps = @($plan | Where-Object { $_.Enabled -and $Steps -contains $_.Id } | ForEach-Object { $_.Id })
    $script:TickErrorShown = $false
    $script:RunSteps = $runSteps
    $script:RunDryRun = $DryRun
    $script:RunMessages = New-Object System.Collections.Generic.List[string]
    $script:Progress = New-GuiProgressState -Plan $plan
    $script:RtbLog.Clear()
    $script:LastBarMode = ''
    $script:BtnCancel.Enabled = $true
    $script:BtnCancel.Text = 'Hủy (sau bước hiện tại)'
    $resetParams = ConvertTo-GuiResetParameters -Settings $script:Settings -Steps $runSteps -DryRun:$DryRun
    Show-Screen 3
    Update-ProgressUi
    $script:Stopwatch.Reset()
    $script:Stopwatch.Start()
    $script:Job = Start-GuiResetJob -CoreModulePath $script:CoreModulePath -Parameters $resetParams
    $script:Timer = New-Object System.Windows.Forms.Timer
    $script:Timer.Interval = 200
    $script:Timer.Add_Tick({ Invoke-GuiTick })
    $script:Timer.Start()
}

#endregion

#region Su kien

$script:BtnNext1.Add_Click({
        Invoke-Guarded {
            $s = Get-SettingsFromControls
            $errs = @(Test-GuiSettings -Settings $s)
            if ($errs.Count -gt 0) {
                $null = Show-Msg -Text ($errs -join [Environment]::NewLine) -Title 'Cấu hình chưa hợp lệ' -Icon 'Warning'
                return
            }
            $script:Settings = $s
            if ($s.KmsHost) {
                try { Save-GuiConfig -Path (Get-GuiConfigPath) -KmsHost $s.KmsHost -KmsPort $s.KmsPort }
                catch { $null = Show-Msg -Text ("Không lưu được cấu hình KMS (tiếp tục bình thường): " + $_.Exception.Message) -Icon 'Warning' }
            }
            $script:TxtSummary.Text = (Get-GuiSummary -Settings $s) -join [Environment]::NewLine
            Show-Screen 2
        }
    })

$script:BtnBack2.Add_Click({ Invoke-Guarded { Show-Screen 1 } })

$script:BtnStart.Add_Click({
        Invoke-Guarded {
            $answer = Show-Msg -Text 'Bắt đầu sẽ gỡ Office hiện có và cài lại. Bạn đã lưu và đóng Word/Excel/Outlook/Teams chưa? Tiếp tục?' -Title 'Xác nhận' -Icon 'Question' -Buttons 'YesNo' -Default 'Button2'
            if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) { Start-Run -Steps @('RemoveKeys', 'Cleanup', 'Install', 'Activate') -FromStep 'RemoveKeys' -DryRun $false }
        }
    })

$script:BtnDryRun.Add_Click({
        Invoke-Guarded { Start-Run -Steps @('RemoveKeys', 'Cleanup', 'Install', 'Activate') -FromStep 'RemoveKeys' -DryRun $true }
    })

$script:BtnCancel.Add_Click({
        Invoke-Guarded {
            if (-not $script:Job) { return }
            $text = 'Hủy chỉ có hiệu lực ở cuối bước đang chạy (SaRA/ODT không bị dừng giữa chừng để tránh để máy ở trạng thái dở dang). Các bước đã xong được giữ nguyên, bước chưa chạy sẽ không chạy. Hủy?'
            $answer = Show-Msg -Text $text -Title 'Hủy quy trình' -Icon 'Question' -Buttons 'YesNo' -Default 'Button2'
            if ($answer -eq [System.Windows.Forms.DialogResult]::Yes -and $script:Job) {
                Request-GuiJobCancel -Job $script:Job
                $script:BtnCancel.Enabled = $false
                $script:BtnCancel.Text = 'Đang chờ hết bước hiện tại...'
            }
        }
    })

$script:BtnResume.Add_Click({
        Invoke-Guarded {
            $resume = @($script:Model.ResumeSteps)
            if ($resume.Count -gt 0) { Start-Run -Steps $resume -FromStep $resume[0] -DryRun $script:RunDryRun }
        }
    })

$script:BtnCopyLog.Add_Click({
        Invoke-Guarded {
            if ($script:RtbLog.TextLength -eq 0) { $null = Show-Msg -Text 'Chưa có log để sao chép.'; return }
            [System.Windows.Forms.Clipboard]::SetText($script:RtbLog.Text)
            $null = Show-Msg -Text 'Đã sao chép log vào clipboard.'
        }
    })

$script:BtnOpenLog.Add_Click({
        Invoke-Guarded {
            $file = [string]$script:Model.LogFile
            if (-not $file) { $null = Show-Msg -Text 'Lần chạy này không tạo file log.'; return }
            if (Test-Path -LiteralPath $file) { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"{0}"' -f $file) }
            else { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f (Split-Path -Path $file -Parent)) }
        }
    })

$script:BtnRestart.Add_Click({
        Invoke-Guarded {
            $text = 'Máy sẽ khởi động lại sau 30 giây. Hãy lưu mọi công việc đang mở. (Muốn hủy, chạy lệnh: shutdown /a). Khởi động lại?'
            $answer = Show-Msg -Text $text -Title 'Khởi động lại máy' -Icon 'Warning' -Buttons 'YesNo' -Default 'Button2'
            if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) { Start-Process -FilePath 'shutdown.exe' -ArgumentList '/r', '/t', '30' }
        }
    })

$script:BtnAgain.Add_Click({ Invoke-Guarded { Show-Screen 1 } })
$script:BtnClose.Add_Click({ $script:Form.Close() })

$script:Form.Add_FormClosing({
        param($sender, $e)
        if ($script:Job) {
            $e.Cancel = $true
            $null = Show-Msg -Text 'Quy trình đang chạy nên chưa đóng được. Bấm [Hủy] và chờ hết bước hiện tại, hoặc chờ chạy xong.' -Icon 'Information'
            return
        }
        Stop-RunTimer
    })

#endregion

#region Khoi dong

$script:SuiteIndex = [Math]::Max(0, [array]::IndexOf($script:SuiteValues, [string]$script:Settings.Suite))
$script:CmbSuite.SelectedIndex = $script:SuiteIndex

$startProblems = @(Get-GuiEnvironmentProblems -IsWindows $script:IsWin -IsAdministrator $script:IsAdmin `
        -Is64BitOs ([Environment]::Is64BitOperatingSystem) -Is64BitProcess ([Environment]::Is64BitProcess))
if ($startProblems.Count -gt 0) {
    $dryProblems = @(Get-GuiEnvironmentProblems -IsWindows $script:IsWin -IsAdministrator $script:IsAdmin `
            -Is64BitOs ([Environment]::Is64BitOperatingSystem) -Is64BitProcess ([Environment]::Is64BitProcess) -DryRun)
    if ($dryProblems.Count -gt 0) {
        [void][System.Windows.Forms.MessageBox]::Show(($dryProblems -join [Environment]::NewLine), 'Office-DQM', 'OK', 'Error')
        exit 1
    }
    $script:CanRealRun = $false
    $script:BtnStart.Enabled = $false
    [void][System.Windows.Forms.MessageBox]::Show((($startProblems -join [Environment]::NewLine) + [Environment]::NewLine + [Environment]::NewLine + 'Bạn vẫn dùng được [Chạy thử (DryRun)]; nút [Bắt đầu] đang bị tắt.'), 'Office-DQM', 'OK', 'Warning')
}

Show-Screen 1
[void]$script:Form.ShowDialog()

#endregion
