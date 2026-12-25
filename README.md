<div align="center">

<img src="docs/images/hero-banner.jpg" alt="Excel Doctor — Sửa lỗi & Tiện ích File Excel toàn diện" width="100%" style="border-radius: 14px;" />

<br/>

# Excel Doctor — Sửa lỗi, Giảm dung lượng & Tiện ích File Excel toàn diện

**Chẩn đoán nguyên nhân làm file Excel bị nặng (`.xlsx` / `.xlsm`) và tối ưu dung lượng giảm tới 80–95% chỉ trong vài trăm mili-giây — 100% offline, an toàn tuyệt đối, không bao giờ ghi đè file gốc.**

[![Release](https://img.shields.io/badge/Release-v5.0.0-107C41?style=for-the-badge&logo=github)](https://github.com/phuonglam505/excel-doctor/releases/latest)
[![Rust + Slint](https://img.shields.io/badge/Rust%20%2B%20Slint-v5.0%20(18%20MB)-DEA584?style=for-the-badge&logo=rust)](https://github.com/phuonglam505/excel-doctor/releases/latest/download/ExcelDoctor-v5.0-Rust-Win10-11.exe)
[![.NET WPF](https://img.shields.io/badge/.NET%20WPF-v4.0%20(Win%207--11)-512BD4?style=for-the-badge&logo=dotnet)](https://github.com/phuonglam505/excel-doctor/releases/latest/download/ExcelDoctor-v4.0-NET-Win7-11.exe)
[![Languages](https://img.shields.io/badge/Ngôn%20ngữ-8%20Languages%20(VI%20%7C%20EN)-2563EB?style=for-the-badge)](#đa-ngôn-ngữ--hỗ-trợ-quốc-tế)
[![License: MIT](https://img.shields.io/badge/License-MIT-059669?style=for-the-badge)](LICENSE)

[**⬇️ Tải phần mềm ngay**](#-tải-phần-mềm-chạy-ngay-không-cần-cài-đặt) • [**✨ Tính năng nổi bật**](#-tính-năng-nổi-bật) • [**🖼️ Giao diện thực tế**](#️-hình-ảnh-giao-diện-thực-tế) • [**⚡ So sánh 2 phiên bản**](#-so-sánh-2-phiên-bản-rust-vs-net-wpf) • [**🛠️ Tự biên dịch từ mã nguồn**](#️-tự-biên-dịch-từ-mã-nguồn)

</div>

---

## ⬇️ Tải phần mềm (Chạy ngay, không cần cài đặt)

Excel Doctor cung cấp **2 phiên bản chạy độc lập (Portable 1 file `.exe` duy nhất)** — tải về nhấp đúp là dùng ngay, không cần cài đặt môi trường hay thư viện bổ sung:

| Phiên bản | Hệ điều hành | Dung lượng | Điểm mạnh | Tải trực tiếp |
| :--- | :--- | :---: | :--- | :---: |
| **🚀 Excel Doctor v5.0 (Rust + Slint)** *(Khuyên dùng)* | **Windows 10 / 11 (64-bit)** | **~18.1 MB** | Siêu nhẹ, khởi động tức thì, tốc độ xử lý nhanh gấp ~3 lần (`0.23s`), giao diện Fluent 60 FPS | [**⬇️ Tải bản Rust v5.0**](https://github.com/phuonglam505/excel-doctor/releases/latest/download/ExcelDoctor-v5.0-Rust-Win10-11.exe) |
| **🛡️ Excel Doctor v4.0 (.NET WPF Self-Contained)** | **Windows 7 SP1 / 8 / 10 / 11 (64-bit)** | **~66.6 MB** | Chạy được trên cả **Windows 7 / 8**, chữ ClearType DPI `PerMonitorV2` siêu nét, đính kèm sẵn toàn bộ thư viện | [**⬇️ Tải bản Win 7–11 v4.0**](https://github.com/phuonglam505/excel-doctor/releases/latest/download/ExcelDoctor-v4.0-NET-Win7-11.exe) |

> Xem tất cả các bản phát hành và ghi chú thay đổi tại trang [**GitHub Releases**](https://github.com/phuonglam505/excel-doctor/releases).

---

## 🔍 Vì sao file Excel của bạn bị nặng, mở chậm hoặc đơ?

Trong quá trình làm việc lâu ngày, copy-paste qua lại giữa nhiều báo cáo hoặc tải từ phần mềm kế toán/ERP, cấu trúc bên trong file Excel (OOXML) thường tích tụ hàng loạt "rác ẩn" mà bạn không thể nhìn thấy bằng mắt thường:

- 🖼️ **Hình ảnh đính kèm quá nặng (`xl/media`)**: Ảnh chụp màn hình / ảnh PNG/BMP độ phân giải 4K chiếm 90–98% dung lượng file.
- 👻 **Đối tượng ẩn / kích thước 0×0 (`Phantom Objects`)**: Hàng trăm đến hàng nghìn Shape/TextBox vô hình bị nhân bản khi copy-paste, làm Excel giật lag mỗi khi cuộn chuột.
- 📐 **Vùng định dạng trống dư thừa (`Ghost cells & Dimension`)**: Excel lưu hàng trăm nghìn dòng/cột trống chỉ vì lỡ tô màu hoặc kẻ viền, làm thanh cuộn bé tí và file phình hàng chục MB.
- 🎨 **Phình bảng định dạng (`styles.xml` / `cellXfs`)**: Trùng lặp hàng nghìn kiểu định dạng rác, dễ gây lỗi *"Too many different cell formats"*.
- 📎 **File nhúng ẩn (`OLE Embeddings`), `Defined Names (#REF!)`, `printerSettings`, `CustomXML`, `calcChain.xml`**: Gây mở chậm, treo máy hoặc lỗi tính toán.

<div align="center">
<img src="docs/images/workflow-illustration.jpg" alt="Cơ chế hoạt động của Excel Doctor" width="96%" style="border-radius: 12px;" />
<p><i>Excel Doctor đọc trực tiếp cấu trúc OOXML vào RAM, phân tích chính xác nguyên nhân gây nặng và làm sạch tự động đa luồng mà vẫn bảo toàn 100% công thức, biểu đồ và định dạng bảng tính.</i></p>
</div>

---

## ✨ Tính năng nổi bật

### 1. Chẩn đoán thông minh & Sửa lỗi file Excel bị nặng
- **Phân tích cấu trúc OOXML tức thì:** Đọc tuần tự 1 lần vào RAM (chạy mượt ngay cả khi mở file từ ổ đĩa mạng LAN `X:\...`), thống kê 4 chỉ số KPI và vẽ biểu đồ tỷ trọng dung lượng từng thành phần (`xl/media`, `Worksheet XML`, `OLE Embeddings`, `Shapes/VML`, `styles.xml`, `sharedStrings`, `printerSettings`...).
- **4 Chế độ Đề xuất Thông minh (Smart Presets):**
  - 🛡️ **An toàn (Safe):** Giữ nguyên 100% ảnh & Shapes; chỉ xóa Phantom Objects (`0x0`), Ghost cells, Styles rác, `#REF!` và `printerSettings`.
  - ⚖️ **Cân bằng (Balanced — Khuyên dùng):** Nén ảnh xuống `1600px` (`75% JPEG`, **tự động bảo toàn nền trong suốt Alpha PNG**), dọn Ghost cells & Styles rác.
  - ⚡ **Siêu nhẹ (Max Shrink):** Nén ảnh mạnh (`1024px`, `65%`), xóa Shapes/TextBox/Form Controls/ActiveX/OLE (vẫn giữ ảnh & Charts), dọn `CustomXML`.
  - 📊 **Chỉ giữ bảng (Data Only):** Gỡ toàn bộ Drawings, Media, OLE & Comments — chỉ giữ lại 100% dữ liệu & công thức siêu gọn.
- **Nén hình ảnh đa luồng toàn bộ nhân CPU:** Nén song song bằng `Rayon` (Rust) / `Parallel.For` (.NET WIC), tự chuyển PNG/BMP/TIFF không trong suốt sang JPEG và giữ nguyên logo PNG nền trong suốt.
- **Tùy chọn chọn lọc từng trang tính (Worksheet):** Cho phép tick/bỏ tick từng sheet riêng lẻ và nhận diện ngay các sheet đang bị ẩn (`hidden` / `veryHidden`).

### 2. Chế độ Xử lý hàng loạt (Batch Mode)
- Thêm nhiều file Excel hoặc quét cả thư mục cùng lúc (hỗ trợ kéo thả trực tiếp vào cửa sổ).
- Tối ưu lần lượt toàn bộ danh sách với thanh tiến trình trực quan và báo cáo tổng dung lượng tiết kiệm được.

### 3. Bộ 6 Tiện ích Excel toàn diện (1 nút chọn file duy nhất)
Chỉ cần chọn file **1 lần duy nhất** (dùng chung với Tab Phân tích), sau đó bấm trực tiếp các nút tiện ích để thực thi tức thì:

| # | Tiện ích | Mô tả kỹ thuật |
| :-: | :--- | :--- |
| **1** | **Tách từng Sheet thành file riêng** | Tách mỗi Worksheet thành 1 file `.xlsx` độc lập — giữ nguyên 100% styles, hình ảnh, Charts & công thức. |
| **2** | **Trích xuất Media & OLE Embeddings** | Xuất toàn bộ hình ảnh (`xl/media`) và tài liệu nhúng (`xl/embeddings`: PDF, Word, Excel...) ra thư mục riêng. |
| **3** | **Hiện toàn bộ Sheet ẩn (Unhide All)** | Gỡ đồng loạt cả trạng thái `hidden` lẫn `veryHidden` (sheet ẩn sâu mà menu Excel thường không hiện). |
| **4** | **Chuyển Công thức → Giá trị (Values)** | Gỡ thẻ công thức (`<f>`) và `externalLinks`, giữ nguyên giá trị tính toán (`<v>`) giúp mở file báo cáo tức thì. |
| **5** | **Xóa toàn bộ Siêu liên kết (Hyperlinks)** | Gỡ sạch `<hyperlinks>` và liên kết `.rels` thừa trên mọi sheet mà vẫn giữ nguyên 100% nội dung chữ trong ô. |
| **6** | **Gộp nhiều Workbook thành 1 file** | Hợp nhất toàn bộ Worksheet từ nhiều file Excel thành 1 Workbook duy nhất (tự đồng bộ `sharedStrings` & định dạng ngày tháng). |

---

## 🖼️ Hình ảnh giao diện thực tế

### Giao diện Chẩn đoán & Tối ưu file Excel (Phiên bản Rust + Slint v5.0)
<div align="center">
<img src="docs/images/showcase-dashboard.png" alt="Excel Doctor v5.0 Dashboard" width="100%" />
</div>

### Tab 6 Tiện ích Excel toàn diện — 1 nút chọn file, thực thi 1-click
<div align="center">
<img src="docs/images/showcase-utilities.png" alt="Excel Doctor v5.0 Excel Utilities" width="100%" />
</div>

### Phiên bản .NET WPF v4.0 — Hỗ trợ Windows 7 / 8 / 10 / 11 (ClearType sắc nét)
<div align="center">
<img src="docs/images/showcase-wpf-win7.png" alt="Excel Doctor v4.0 .NET WPF Windows 7-11" width="100%" />
</div>

---

## 🌍 Đa ngôn ngữ & Hỗ trợ quốc tế

Tích hợp sẵn **8 ngôn ngữ phổ biến**, chuyển đổi tức thì ở góc trên bên phải (ưu tiên **Tiếng Việt** và **English** ở đầu danh sách, tự động lưu vào Registry):

> **🇻🇳 Tiếng Việt** • **🇺🇸 English** • **🇨🇳 中文 (简体)** • **🇯🇵 日本語** • **🇰🇷 한국어** • **🇫🇷 Français** • **🇩🇪 Deutsch** • **🇪🇸 Español**

---

## ⚡ So sánh 2 phiên bản (Rust vs .NET WPF)

Kết quả đo thực tế trên cùng file Excel kiểm thử nặng **`7.30 MB`** (chứa ảnh 4K, 175 Shapes/Phantom 0×0, 12.500 Ghost cells, 401 Styles, 15 `#REF!` Names, OLE Embedding, `printerSettings`):

| Tiêu chí | 🚀 Bản Rust + Slint (`v5.0`) | 🛡️ Bản .NET WPF (`v4.0`) |
| :--- | :---: | :---: |
| **Dung lượng file `.exe` độc lập** | **`18.07 MB`** *(nhẹ hơn 3.7x)* | `66.63 MB` *(đính kèm sẵn .NET 6)* |
| **Thời gian lõi tối ưu (`--max`)** | **`0.23 – 0.31 giây`** | `0.65 giây` |
| **Tổng thời gian khởi chạy + xuất file** | **`0.59 giây`** | `1.88 giây` |
| **Dung lượng sau tối ưu** | `7.30 MB → 0.96 MB` (**-86.9%**) | `7.30 MB → 0.87 MB` (**-88.0%**) |
| **Công nghệ giao diện** | Slint Fluent-Light (GPU + Software fallback) | WPF Fluent + ClearType `PerMonitorV2` |
| **Hệ điều hành hỗ trợ** | Windows 10 / 11 (x64) | **Windows 7 SP1 / 8 / 8.1 / 10 / 11 (x64)** |

---

## 🔒 Cam kết An toàn & Quyền riêng tư

- **100% Offline:** Toàn bộ quá trình phân tích và xử lý diễn ra hoàn toàn cục bộ trên máy của bạn — không kết nối Internet, không thu thập dữ liệu.
- **Không bao giờ ghi đè file gốc:** Mọi kết quả luôn được lưu sang file/thư mục mới (`_fixed`, `_unhidden`, `_values`, `_no_links`, `_merged`, `_sheets`, `_media`).
- **Bảo toàn toàn vẹn OOXML:** Tự động đồng bộ mọi liên kết `.rels` và `[Content_Types].xml`, giữ nguyên VML của Comments khi xóa Form Controls, giữ nguyên biểu đồ (Charts) và bảo toàn nền trong suốt PNG.

---

## 📂 Cấu trúc mã nguồn

```text
excel-doctor/
├── assets/                 # Logo ứng dụng độ phân giải cao (logo.ico, logo.png, logo_header.png)
├── docs/images/            # Banner, hình minh họa cơ chế và ảnh giao diện thực tế
├── ExcelDoctorRs/          # Phiên bản v5.0 — Native Rust + Slint (Windows 10/11)
│   ├── Cargo.toml
│   ├── build.rs            # Biên dịch Slint UI (fluent-light) & nhúng icon/bản quyền Windows
│   ├── ui/app.slint        # Giao diện Fluent Slint với hệ thống SVG vector icon
│   └── src/
│       ├── main.rs         # Điều phối UI, đa luồng nền & CLI kiểm thử
│       └── core/           # analyzer.rs, cleaner.rs, tools.rs, image_compressor.rs, ooxml_utils.rs, i18n.rs
├── ExcelDoctorCs/          # Phiên bản v4.0 — .NET 6 WPF Self-Contained (Windows 7/8/10/11)
│   ├── ExcelDoctor.csproj
│   ├── app.manifest        # Khai báo DPI Awareness PerMonitorV2 cho chữ siêu nét
│   ├── App.xaml / MainWindow.xaml
│   └── Core/               # ExcelAnalyzer, ExcelCleaner, ExcelTools, ImageCompressor, OoxmlUtils, I18n
├── build_rust.bat          # Script build 1-click bản Rust → dist-rust/ExcelDoctor.exe
├── build_cs.bat            # Script build 1-click bản .NET → dist-standalone/ExcelDoctor.exe
└── LICENSE                 # Giấy phép MIT
```

---

## 🛠️ Tự biên dịch từ mã nguồn

### Build bản Rust + Slint (`v5.0`)
Yêu cầu: **Rust toolchain** (`x86_64-pc-windows-msvc`) + **MSVC Build Tools**.
```powershell
.\build_rust.bat
# Kết quả: dist-rust\ExcelDoctor.exe (~18 MB)
```

### Build bản .NET WPF Self-Contained (`v4.0`)
Yêu cầu: **.NET SDK** (6.0 trở lên, hỗ trợ build target `net6.0-windows`).
```powershell
.\build_cs.bat
# Kết quả: dist-standalone\ExcelDoctor.exe (~66 MB)
```

---

## © Bản quyền & Liên hệ

- **Tác giả / Bản quyền:** `hophuonglam@outlook.com`
- **Giấy phép:** [MIT License](LICENSE)
- Nếu phần mềm hữu ích, hãy nhấn **⭐ Star** cho dự án trên GitHub hoặc mở **Issue** nếu bạn muốn đề xuất thêm tiện ích mới cho Excel!
