# Tool-office-DQM

Quy trình cho IT nội bộ: dọn sạch máy dính crack (KMSpico, Re-Loader...), cài lại **Office LTSC Volume** bằng Office Deployment Tool và kích hoạt qua **KMS nội bộ của công ty**.

Toàn bộ quy trình chỉ gọi công cụ gốc của Microsoft. Script **không** tự sửa registry, không ghi đè kho licensing, không nén/làm rối mã, không có kỹ thuật né diệt virus.

| Công cụ | Dùng để | Tài liệu |
|---|---|---|
| `slmgr.vbs` | Xoá KMS host/key cũ của Windows (`/ckms`, `/cpky`, tuỳ chọn `/upk`) | [Slmgr.vbs options](https://learn.microsoft.com/windows-server/get-started/activation-slmgr-vbs-options) |
| `ospp.vbs` | Gỡ key Office cũ, đặt KMS host, kích hoạt, kiểm tra | cùng trang trên |
| Get Help / SaRA (`GetHelpCmd.exe`) | Gỡ sạch Office (`OfficeScrubScenario`) | [Get Help command line](https://learn.microsoft.com/microsoft-365/troubleshoot/administration/sara-command-line-version) |
| Office Deployment Tool (`setup.exe`) | Cài lại Office từ nguồn nội bộ | [ODT options](https://learn.microsoft.com/microsoft-365-apps/deploy/office-deployment-tool-configuration-options) |

## Giới hạn quan trọng (đọc trước)

- **KMS chỉ kích hoạt được bản Volume**: Office LTSC 2021 / 2024 (Professional Plus, Visio Professional, Project Professional). **Microsoft 365 Apps (O365ProPlusRetail) không kích hoạt bằng KMS** — `ospp.vbs` không áp dụng cho Microsoft 365 Apps; phải đăng nhập tài khoản. Tool này không cài bản 365.
- `slmgr /upk` **gỡ cả key Windows** nếu không kèm Activation ID, nên mặc định tool **không** chạy nó. Chỉ chạy khi thêm `-RemoveWindowsKey`.
- Mỗi bản `GetHelpCmd.exe` tự ngừng hoạt động **90 ngày** sau ngày tạo file. Tool luôn tải bản mới nhất từ `https://aka.ms/SaRA_EnterpriseVersionFiles`, kiểm tra chữ ký số Microsoft và tuổi file; **không** đóng gói sẵn trong repo.
- Máy cần đến được KMS host qua TCP (mặc định cổng 1688) và đường dẫn nguồn cài.

## Quy trình

Thứ tự thực hiện cố định, dừng ở bước đầu tiên lỗi:

1. **RemoveKeys** — `ospp.vbs /unpkey:<5 ký tự cuối>` cho từng key đang cài + `/remhst`; `slmgr.vbs /ckms` và `/cpky`. (Chạy *trước* SaRA vì `ospp.vbs` chỉ còn khi Office còn trên máy; nếu không có Office thì bỏ qua phần Office.)
2. **Cleanup** — `GetHelpCmd.exe -S OfficeScrubScenario -AcceptEula -OfficeVersion All`. Mã `68` (không thấy Office) coi là máy đã sạch. Mã `06` (Office đang mở) → đóng Office rồi chạy lại. Khuyến nghị khởi động lại máy sau bước này.
3. **Install** — sinh `configuration.xml` (kênh `PerpetualVL2021`/`PerpetualVL2024`, khoá GVLK công khai của Microsoft, `SourcePath` = nguồn nội bộ, `RemoveMSI`) rồi `setup.exe /configure`.
4. **Activate** — kiểm tra TCP tới KMS (không kết nối được thì **dừng**, báo lỗi, không chạy activate), `ospp.vbs /sethst:<host>` + `/setprt:<port>` + `/act`, rồi `/dstatus`; thành công khi mọi sản phẩm `LICENSED`.

Khi chạy nhiều bước và có `Activate`, tool kiểm tra KMS **ngay từ đầu** (trước khi gỡ key/Office) để không bỏ dở máy nếu KMS không tới được; bước `Activate` kiểm tra lại một lần nữa ngay trước khi kích hoạt. `-DryRun` chỉ in ra, không kết nối.

## Chuẩn bị nguồn cài (một lần)

Trên một máy có mạng, tải ODT của Microsoft ([trang tải](https://www.microsoft.com/download/details.aspx?id=49117)), rồi tải gói Office về thư mục chia sẻ nội bộ:

Tạo `download.xml` (ví dụ Office LTSC 2021 Professional Plus + Visio + Project, 64-bit):

```xml
<Configuration>
  <Add SourcePath="\\server\share\Office2021" OfficeClientEdition="64" Channel="PerpetualVL2021">
    <Product ID="ProPlus2021Volume"><Language ID="en-us" /></Product>
    <Product ID="VisioPro2021Volume"><Language ID="en-us" /></Product>
    <Product ID="ProjectPro2021Volume"><Language ID="en-us" /></Product>
  </Add>
</Configuration>
```

```powershell
.\setup.exe /download .\download.xml
```

Với LTSC 2024 đổi `2021` → `2024` và kênh thành `PerpetualVL2024`. Copy `setup.exe` vào cùng thư mục nguồn.

Thư mục nguồn phải chứa `setup.exe` (bản ODT gốc, có chữ ký Microsoft) và thư mục `Office\Data`.

## Cách chạy

Mở PowerShell **64-bit bằng quyền Administrator**:

```powershell
# Toàn bộ quy trình
.\Invoke-OfficeReset.ps1 -KmsHost <host-kms-noi-bo> -OfficeSourcePath \\server\share\Office2021 -Product ProPlus,Visio,Project

# Chỉ kích hoạt lại
.\Invoke-OfficeReset.ps1 -Steps Activate -KmsHost <host-kms-noi-bo>

# Xem trước các lệnh sẽ chạy, không thực thi gì
.\Invoke-OfficeReset.ps1 -KmsHost <host> -OfficeSourcePath D:\Office2021 -DryRun
```

| Tham số | Bắt buộc | Mô tả |
|---|---|---|
| `-KmsHost` | khi có bước `Activate` | Tên máy hoặc IP KMS nội bộ. **Không ghi cứng trong repo** (repo công khai). |
| `-KmsPort` | không | Mặc định `1688`. |
| `-OfficeSourcePath` | khi có bước `Install` | Thư mục nguồn cài (chứa `setup.exe` và `Office\Data`). |
| `-Product` | không | `ProPlus` (mặc định), `Visio`, `Project`; có thể chọn nhiều. |
| `-Edition` | không | `2021` (mặc định) hoặc `2024`. |
| `-Language` | không | Mặc định `en-us`. |
| `-ExcludeApp` | không | Ứng dụng không cài của ProPlus (vd `Groove`, `Lync`). |
| `-Steps` | không | Chọn bước: `RemoveKeys`, `Cleanup`, `Install`, `Activate`. |
| `-SetupExe` | không | ODT `setup.exe` ở chỗ khác (mặc định lấy trong `-OfficeSourcePath`). |
| `-SaraPath` | không | Thư mục/`GetHelpCmd.exe` đã tải sẵn (mặc định tải bản mới nhất). |
| `-RemoveWindowsKey` | không | Chạy thêm `slmgr /upk` — **gỡ key Windows**. |
| `-ShowInstallUI` | không | Hiện giao diện cài của ODT. |
| `-DryRun` | không | Chỉ in lệnh sẽ chạy. |
| `-LogFolder` | không | Mặc định `%ProgramData%\OfficeDQM\Logs`. |

Mã thoát: `0` thành công, `1` có bước lỗi. Log đầy đủ nằm trong `-LogFolder`.

## Kiểm thử

```powershell
Install-Module Pester -MinimumVersion 5.5 -Scope CurrentUser
Invoke-Pester -Path .\tests
```

Test hiện chỉ phủ phần logic thuần (sinh XML, đọc kết quả `ospp`/SaRA, quote tham số, kiểm tra tham số). **Chưa có kiểm thử tự động trên Windows thật**: cần chạy thử trên máy/VM Windows có KMS nội bộ (xem mục dưới).

## Nghiệm thu trên máy thật (IT thực hiện)

1. VM Windows 10/11 sạch (hoặc máy từng dính crack), Windows Defender bật, tài khoản admin.
2. Chạy `-DryRun` rồi chạy đầy đủ; xác nhận Defender không cảnh báo/chặn file hay script nào (Windows Security → Protection history).
3. `cscript "%ProgramFiles%\Microsoft Office\Office16\ospp.vbs" /dstatus` → mọi sản phẩm `---LICENSED---`; `/dhistorykms` thấy KMS host nội bộ.
4. Nếu Defender hay AV khác cảnh báo ở bước nào, **báo lại**, không thêm kỹ thuật né AV.

## Các file cũ

`KMS_Activate.ps1`, `Rearm-Office.ps1`, `Reset-LicensingStore.ps1`, `GetHelpCmd.exe` (bản đóng gói sẵn) của `Office-DQM-v.0.2` **không** nằm trong repo này và không dùng trong quy trình mới; vẫn còn trong lịch sử git của repo cũ để tham khảo.
