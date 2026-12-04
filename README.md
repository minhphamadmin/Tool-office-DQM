# Tool-office-DQM

Quy trình cho IT nội bộ: dọn sạch máy dính crack (KMSpico, Re-Loader...), cài lại **Microsoft 365 Apps** (+ **Visio / Project bản Volume**) bằng Office Deployment Tool **tải thẳng từ Microsoft CDN**, và kích hoạt Visio/Project qua **KMS nội bộ của công ty**.

Toàn bộ quy trình chỉ gọi công cụ gốc của Microsoft. Script **không** tự sửa registry, không ghi đè kho licensing, không nén/làm rối mã, không có kỹ thuật né diệt virus. **Không cần nguồn cài local/UNC**: chỉ cần máy Windows có Internet.

| Công cụ | Dùng để | Tài liệu |
|---|---|---|
| `slmgr.vbs` | Xoá KMS host/key cũ của Windows (`/ckms`, `/cpky`, tuỳ chọn `/upk`) | [Slmgr.vbs options](https://learn.microsoft.com/windows-server/get-started/activation-slmgr-vbs-options) |
| `ospp.vbs` | Gỡ key Office cũ, đặt KMS host, kích hoạt, kiểm tra | cùng trang trên |
| Get Help / SaRA (`GetHelpCmd.exe`) | Gỡ sạch Office (`OfficeScrubScenario`) | [Get Help command line](https://learn.microsoft.com/microsoft-365/troubleshoot/administration/sara-command-line-version) |
| Office Deployment Tool (`setup.exe`) | Cài lại Office, tải từ Office CDN | [ODT options](https://learn.microsoft.com/microsoft-365-apps/deploy/office-deployment-tool-configuration-options) |

## Giới hạn quan trọng (đọc trước)

- **Microsoft 365 Apps (mặc định, `O365ProPlusRetail`) không kích hoạt bằng KMS**: phải đăng nhập tài khoản (Word → File → Account → Sign in). Bước `Activate` tự bỏ qua nếu không có sản phẩm Volume.
- **KMS chỉ kích hoạt bản Volume**: Visio Professional / Project Professional 2021 hoặc 2024 (`-AddOn`), hoặc Office LTSC (`-Suite LTSC`).
- **Visio/Project Volume cài chung với Microsoft 365 Apps** theo [tài liệu Microsoft](https://learn.microsoft.com/microsoft-365-apps/deploy/install-different-office-visio-and-project-versions-on-the-same-computer): cùng 64/32-bit và **cùng kênh cập nhật** với M365 Apps (tool đặt cả khối `<Add>` về một kênh, mặc định `Current`); cần M365 Apps bản 2108+ (2021) hoặc 2408+ (2024) — kênh `Current` luôn thoả. *Chưa kiểm chứng trên máy thật (xem Nghiệm thu).*
- `slmgr /upk` **gỡ cả key Windows** nếu không kèm Activation ID, nên mặc định tool **không** chạy nó. Chỉ chạy khi thêm `-RemoveWindowsKey`.
- Mỗi bản `GetHelpCmd.exe` tự ngừng hoạt động **90 ngày** sau ngày tạo file. Tool luôn tải bản mới nhất từ `https://aka.ms/SaRA_EnterpriseVersionFiles`, kiểm tra chữ ký số Microsoft; tuổi file (`LastWriteTime`) chỉ **cảnh báo** nếu quá 90 ngày, **không chặn** (ngày sửa đổi của file trong gói zip không phải ngày build, nên không đáng tin để chặn) — nếu bản thật sự hết hạn, chính SaRA sẽ từ chối chạy và bước `Cleanup` báo lỗi; **không** đóng gói sẵn trong repo.
- `setup.exe` của ODT cũng **không** đóng gói sẵn: tool lấy link `officedeploymenttool_*.exe` trên [trang tải Microsoft](https://www.microsoft.com/download/details.aspx?id=49117) (chỉ nhận `https://download.microsoft.com`), tải về, kiểm tra chữ ký Microsoft (người ký phải có `O=Microsoft Corporation` đúng nguyên văn, không nhận chuỗi chỉ chứa tên đó), giải nén (`/quiet /extract:`, chờ xong, kiểm mã thoát và `setup.exe`; hỏng thì ghi dòng `[ERROR]` nêu mã thoát/đường dẫn/dung lượng và thử lại 1 lần vào thư mục mới) rồi kiểm tra chữ ký `setup.exe`. Nếu máy không vào được trang đó, tải ODT thủ công và truyền `-SetupExe`.
- Máy cần ra được `officecdn.microsoft.com:443`; nếu không dùng `-SetupExe` thì thêm `www.microsoft.com:443` và `download.microsoft.com:443`; nếu không dùng `-SaraPath` thì thêm `aka.ms:443` và `download.microsoft.com:443`, cùng KMS host qua TCP (mặc định cổng 1688).

## Quy trình

Thứ tự thực hiện cố định, dừng ở bước đầu tiên lỗi:

1. **RemoveKeys** — `ospp.vbs /unpkey:<5 ký tự cuối>` cho từng key đang cài + `/remhst`; `slmgr.vbs /ckms` và `/cpky`. (Chạy *trước* SaRA vì `ospp.vbs` chỉ còn khi Office còn trên máy; nếu không có Office thì bỏ qua phần Office.)
2. **Cleanup** — `GetHelpCmd.exe -S OfficeScrubScenario -AcceptEula -OfficeVersion All`. Mã `68` (không thấy Office) coi là máy đã sạch. Mã `06` (Office đang mở) → đóng Office rồi chạy lại. Khuyến nghị khởi động lại máy sau bước này.
3. **Install** — lấy ODT, sinh `configuration.xml` (không có `SourcePath` nên ODT tải từ CDN; có `RemoveMSI`; sản phẩm Volume kèm khoá GVLK công khai của Microsoft) rồi `setup.exe /configure`.
4. **Activate** — chỉ khi có sản phẩm Volume: kiểm tra TCP tới KMS (không kết nối được thì **dừng**, báo lỗi, không chạy activate), `ospp.vbs /sethst:<host>` + `/setprt:<port>` + `/act`, rồi `/dstatus`. Thành công khi **chính `/act` in `<Product activation successful>` cho TỪNG sản phẩm Volume** (bất kỳ sản phẩm Volume nào `failed` hoặc không có dấu hiệu nào, hoặc quá thời gian → lỗi, không tin trạng thái `LICENSED` có từ lần trước) **và** mọi sản phẩm Volume `LICENSED` trong `/dstatus` (dòng Microsoft 365 bị bỏ qua).

Tool làm **bước chuẩn bị ngay từ đầu** (trước khi gỡ key/Office), để không bỏ dở máy: tham số cài đặt hợp lệ; kết nối tới *mọi* host Microsoft sẽ tải từ đó (CDN, trang ODT, `download.microsoft.com`, `aka.ms`) và tới KMS (khi có `Activate` cùng bước khác); **tải và kiểm tra chữ ký SaRA + ODT** (`Get-SaraCmd`/`Get-OdtSetup`). Bất kỳ lỗi nào ở đây thì dừng trước `RemoveKeys`. Bước `Activate` còn kiểm tra lại KMS ngay trước khi chạy. `-DryRun` chỉ in ra (kể cả nội dung `configuration.xml`), không kết nối mạng và **không tạo log/thư mục/file nào** trên đĩa.

## Cách chạy

Mở PowerShell **64-bit bằng quyền Administrator**:

```powershell
# Microsoft 365 Apps + Visio + Project (Visio/Project kích hoạt KMS nội bộ)
.\Invoke-OfficeReset.ps1 -AddOn Visio,Project -KmsHost <host-kms-noi-bo>

# Chỉ Microsoft 365 Apps (không KMS)
.\Invoke-OfficeReset.ps1

# Chỉ kích hoạt lại Visio/Project
.\Invoke-OfficeReset.ps1 -Steps Activate -AddOn Visio,Project -KmsHost <host-kms-noi-bo>

# Office LTSC 2021 + Visio, kích hoạt KMS; xem trước các lệnh, không thực thi gì
.\Invoke-OfficeReset.ps1 -Suite LTSC -Edition 2021 -AddOn Visio -KmsHost <host> -DryRun
```

| Tham số | Bắt buộc | Mô tả |
|---|---|---|
| `-KmsHost` | khi có bước `Activate` thực chạy | Tên máy hoặc IPv4 KMS nội bộ (IPv6 chưa hỗ trợ). **Không ghi cứng trong repo** (repo công khai). |
| `-KmsPort` | không | Mặc định `1688`. |
| `-Suite` | không | `M365` (mặc định, Retail, không KMS), `LTSC` (Office LTSC Professional Plus Volume, KMS), `None` (chỉ Visio/Project). |
| `-AddOn` | không | `Visio`, `Project` (bản Volume, KMS); chọn nhiều được. `-Suite None` bắt buộc có ít nhất một. |
| `-Edition` | không | `2021` (mặc định) hoặc `2024` — áp dụng cho LTSC và Visio/Project Volume. |
| `-Channel` | không | M365: `Current` (mặc định), `CurrentPreview`, `MonthlyEnterprise`, `SemiAnnual`, `SemiAnnualPreview`. LTSC luôn `PerpetualVL<năm>` (không đổi được). `-Suite None` mặc định `PerpetualVL<năm>`; nếu máy còn M365 Apps phải truyền đúng kênh của nó. |
| `-Version` | không | Ghim bản build, dạng `16.0.xxxxx.yyyyy`; bỏ trống = bản mới nhất của kênh. |
| `-Architecture` | không | `64` (mặc định) hoặc `32`. |
| `-Language` | không | Mặc định `en-us`; nhiều ngôn ngữ (`vi-vn,en-us`) hoặc `MatchOS` (dự phòng `en-us`). Visio/Project hỗ trợ ít ngôn ngữ hơn M365. |
| `-ExcludeApp` | không | Ứng dụng không cài của bộ Office chính: `Access`, `Excel`, `Groove` (OneDrive), `Lync` (Skype for Business), `OneDrive`, `OneNote`, `Outlook`, `OutlookForWindows`, `PowerPoint`, `Publisher`, `Teams`, `Word`. |
| `-Steps` | không | Chọn bước: `RemoveKeys`, `Cleanup`, `Install`, `Activate`. |
| `-SetupExe` | không | ODT `setup.exe` đã tải sẵn (mặc định tự tải từ Microsoft). Vẫn bắt buộc có chữ ký Microsoft. |
| `-SaraPath` | không | Thư mục/`GetHelpCmd.exe` đã tải sẵn (mặc định tải bản mới nhất). |
| `-RemoveWindowsKey` | không | Chạy thêm `slmgr /upk` — **gỡ key Windows**. |
| `-ShowInstallUI` | không | Hiện giao diện cài của ODT. |
| `-DryRun` | không | Chỉ in lệnh sẽ chạy, không ghi file nào. |
| `-LogFolder` | không | Mặc định `%ProgramData%\OfficeDQM\Logs`. |

Mã thoát: `0` thành công, `1` có bước lỗi. Log đầy đủ nằm trong `-LogFolder`.

## Dành cho người dùng cuối

1. Tải gói ZIP của Office-DQM từ nơi chủ sở hữu gửi (không giải nén bằng cách chạy trực tiếp trong trình duyệt).
2. Giải nén ZIP ra một thư mục bất kỳ trên ổ đĩa (ví dụ `C:\Tools\Office-DQM`).
3. Bấm đúp **`Launch.cmd`** trong thư mục vừa giải nén, chọn **Yes** ở hộp thoại quyền quản trị (UAC).

Bản này **chưa ký số** nên Windows SmartScreen có thể hiện cảnh báo một lần khi mở `Launch.cmd`: chọn "More info" → "Run anyway". Sau đó `Launch.cmd` tự gỡ chặn (Unblock-File) cả thư mục và chạy với `-ExecutionPolicy Bypass` (chỉ trong tiến trình đó), nên **không cần gõ lệnh `Unblock-File`** và không bị hỏi "Run once" (`R`) cho từng file `.ps1`/`.psm1`. Nếu máy bị chính sách nhóm (GPO) ép `ExecutionPolicy`, `Bypass` sẽ bị bỏ qua: liên hệ IT.

Nếu chủ sở hữu có đặt file `kms.config.json` cạnh `Launch.cmd` thì ô "KMS host" và "Cổng" ở màn Cấu hình đã có sẵn giá trị; không có file thì ô để trống như trước.

### Dành cho chủ sở hữu: cấu hình KMS có sẵn trong gói

1. Sao chép `kms.config.example.json` thành `kms.config.json` (cùng thư mục với `Launch.cmd`).
2. Sửa `KmsHost` thành tên/IP máy chủ KMS nội bộ thật và `KmsPort` (mặc định `1688`).
3. Nén cả thư mục thành ZIP rồi phát cho người dùng.

`kms.config.json` nằm trong `.gitignore`, **không đưa lên git** (repo công khai chỉ có file mẫu với host giả `kms.congty.local`); không ghi IP/tên KMS thật vào README, mã nguồn hay commit. File sai (JSON hỏng, host chứa ký tự lạ) bị bỏ qua và ô để trống; cổng sai thì dùng `1688`. Khi có cả file trong gói và cấu hình đã nhớ ở `%ProgramData%\OfficeDQM\config.json`, file trong gói được ưu tiên.

## Giao diện (GUI)

Bấm đúp **`Launch.cmd`** → Windows hỏi quyền quản trị (UAC) → mở cửa sổ **Office-DQM** gồm 4 màn hình: **Cấu hình** (KMS host + cổng, bộ Office, phiên bản, Visio/Project, ngôn ngữ; mục "Nâng cao" có "Gỡ cả key Windows", mặc định tắt) → **Xác nhận** ([Bắt đầu] / [Chạy thử (DryRun)] / [Quay lại]) → **Tiến trình** (4 bước, log màu, [Hủy] chỉ có hiệu lực cuối bước đang chạy, cửa sổ không bị treo) → **Kết quả** (trạng thái `LICENSED`, hoặc bước lỗi + gợi ý tiếng Việt + [Chạy lại từ bước lỗi]; [Sao chép log], [Mở thư mục log], [Khởi động lại máy] luôn hỏi xác nhận).

- GUI chỉ là lớp mỏng gọi `Invoke-OfficeReset` (không có logic nghiệp vụ riêng): `Gui/OfficeDQM.GuiLogic.psm1` (logic thuần, có test) + `Gui/OfficeDQM-Gui.ps1` (WinForms).
- KMS host/cổng điền sẵn từ `kms.config.json` cạnh `Launch.cmd` (nếu có, xem "Dành cho người dùng cuối"), nếu không thì từ giá trị đã nhớ ở `%ProgramData%\OfficeDQM\config.json` (chỉ hai trường này; **không** nằm trong repo). Mặc định để trống.
- `Launch.cmd` truyền đường dẫn của chính nó sang tiến trình nâng quyền bằng biến môi trường `DQM_SELF` (không dán vào mã PowerShell), nên chạy được từ thư mục có `$`, dấu huyền, `'`, `(x86)`; thư mục có `%` hoặc `&` trong tên có thể bị cmd.exe từ chối — xem TC-16(i).
- `Launch.cmd` gỡ chặn (`Unblock-File`, đệ quy, chỉ tệp) cả thư mục tool trước khi nạp bất kỳ script/module nào; lỗi gỡ chặn (ổ không NTFS, không ghi được) bị bỏ qua. Đường dẫn đi qua biến môi trường `DQM_DIR`.
- `Launch.cmd` dùng Windows PowerShell 64-bit (`Sysnative` nếu cần), `-STA`, `-ExecutionPolicy Bypass` (chỉ trong tiến trình đó) vì bản này **chưa ký số**; đổi sang `AllSigned` khi có chứng chỉ (`Set-AuthenticodeSignature`). Không có `.exe`, không nén/làm rối mã, không `-EncodedCommand`/`-WindowStyle Hidden`.
- GUI không có tuỳ chọn kênh cập nhật, phiên bản build, 32-bit, nhiều ngôn ngữ cùng lúc, nguồn cài local — dùng dòng lệnh (`Invoke-OfficeReset.ps1`) cho các trường hợp đó.

## Kiểm thử

```powershell
Install-Module Pester -MinimumVersion 5.5 -Scope CurrentUser
Invoke-Pester -Path .\tests
```

`tests\OfficeDQM.Gui.Tests.ps1` kiểm logic GUI (TC-1…TC-15 trong `docs/specs/HOM-389.md`) trên Linux/Windows; **phần WinForms/UAC thật chỉ kiểm tay** (TC-16, bên dưới).

Test phủ: sinh XML cho từng `-Suite`/kênh/ngôn ngữ, tìm link ODT, đọc kết quả `ospp`/SaRA, quote tham số, kiểm tra tham số/kết nối/chữ ký (mô phỏng), và **điều phối** (mock các bước: thứ tự, kiểm tra trước khi phá huỷ, dừng ở bước lỗi, `/act` lỗi). **Chưa có kiểm thử tự động trên Windows thật**: cần chạy thử trên máy/VM Windows có KMS nội bộ (xem mục dưới).

## Nghiệm thu trên máy thật (IT thực hiện)

1. VM Windows 10/11 sạch (hoặc máy từng dính crack), **có Internet**, Windows Defender bật, tài khoản admin.
2. Chạy `-DryRun` rồi chạy đầy đủ; xác nhận Defender không cảnh báo/chặn file hay script nào (Windows Security → Protection history).
3. `cscript "%ProgramFiles%\Microsoft Office\Office16\ospp.vbs" /dstatus` → Visio/Project `---LICENSED---` (dòng Microsoft 365 không tính); `/dhistorykms` thấy KMS host nội bộ. Đăng nhập tài khoản trong Word để kích hoạt Microsoft 365 Apps.
4. Xác nhận Visio/Project Volume mở được **cùng lúc** với M365 Apps (kênh cùng `Current`); nếu ODT báo lỗi kênh/xung đột, báo lại kèm log trong `%TEMP%\OfficeDQM_*`.
5. Nếu Defender hay AV khác cảnh báo ở bước nào, **báo lại**, không thêm kỹ thuật né AV.

### Nghiệm thu GUI (TC-16, kiểm tay trên máy Windows có Internet + KMS)

a. Bấm `Launch.cmd` → hiện UAC → cửa sổ mở bằng PowerShell 64-bit, tiếng Việt hiển thị đúng dấu.
   Thử thêm với thư mục cài có dấu nháy đơn trong tên (vd `C:\Users\O'Brien\OfficeDQM`): UAC vẫn hiện. Thư mục có ký tự `$` hoặc dấu huyền (`` ` ``) trong đường dẫn chưa được hỗ trợ ở bước xin UAC; đặt công cụ ở thư mục khác hoặc bấm chuột phải → Run as administrator.
b. 4 màn hình chuyển được, [Quay lại] giữ dữ liệu.
c. [Chạy thử] in lệnh, không tạo file.
d. Chạy thật: cửa sổ vẫn kéo/thu nhỏ được khi SaRA/ODT chạy, log cuộn, thời gian trôi.
e. [Hủy] giữa SaRA: hộp thoại giải thích, dừng sau khi SaRA xong, không bước sau nào chạy.
f. Lỗi (mở Word rồi chạy) → màn Kết quả báo "Office đang mở", [Chạy lại từ bước lỗi] chạy tiếp.
g. [Sao chép log], [Mở thư mục log], [Khởi động lại máy] (hỏi xác nhận, thử bấm Không).
h. Chạy lại 3 lần liên tiếp (thành công, lỗi, hủy): không còn tiến trình PowerShell con thừa (Task Manager), bộ nhớ không tăng dần.

## Các file cũ

`KMS_Activate.ps1`, `Rearm-Office.ps1`, `Reset-LicensingStore.ps1`, `GetHelpCmd.exe` (bản đóng gói sẵn) của `Office-DQM-v.0.2` **không** nằm trong repo này và không dùng trong quy trình mới; vẫn còn trong lịch sử git của repo cũ để tham khảo.
