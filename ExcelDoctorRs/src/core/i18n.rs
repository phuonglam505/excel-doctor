use crate::core::models::{FileAnalysis, SmartPreset};
use crate::core::ooxml_utils::{format_number, format_size};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LangId {
    Vi = 0,
    En = 1,
    Zh = 2,
    Ja = 3,
    Ko = 4,
    Fr = 5,
    De = 6,
    Es = 7,
}

impl LangId {
    pub const DISPLAY_NAMES: [&'static str; 8] = [
        "Tiếng Việt",
        "English",
        "中文 (简体)",
        "日本語",
        "한국어",
        "Français",
        "Deutsch",
        "Español",
    ];

    pub const CODES: [&'static str; 8] = ["VI", "EN", "ZH", "JA", "KO", "FR", "DE", "ES"];

    pub fn from_index(i: i32) -> Self {
        match i {
            0 => Self::Vi,
            1 => Self::En,
            2 => Self::Zh,
            3 => Self::Ja,
            4 => Self::Ko,
            5 => Self::Fr,
            6 => Self::De,
            7 => Self::Es,
            _ => Self::Vi,
        }
    }

    pub fn load_saved() -> Self {
        #[cfg(windows)]
        {
            use winreg::enums::HKEY_CURRENT_USER;
            use winreg::RegKey;
            let hkcu = RegKey::predef(HKEY_CURRENT_USER);
            if let Ok(sub) = hkcu.open_subkey("Software\\ExcelDoctor") {
                if let Ok(code) = sub.get_value::<String, _>("Language") {
                    for (idx, c) in Self::CODES.iter().enumerate() {
                        if c.eq_ignore_ascii_case(code.trim()) {
                            return Self::from_index(idx as i32);
                        }
                    }
                }
            }
        }
        Self::Vi
    }

    pub fn save(self) {
        #[cfg(windows)]
        {
            use winreg::enums::HKEY_CURRENT_USER;
            use winreg::RegKey;
            let hkcu = RegKey::predef(HKEY_CURRENT_USER);
            if let Ok((sub, _)) = hkcu.create_subkey("Software\\ExcelDoctor") {
                let _ = sub.set_value("Language", &Self::CODES[self as usize]);
            }
        }
    }
}

pub struct LangPack {
    pub win_title: &'static str,
    pub hdr_title: &'static str,
    pub hdr_sub: &'static str,
    pub footer: &'static str,

    pub tab_single: &'static str,
    pub tab_batch: &'static str,
    pub tab_tools: &'static str,

    pub btn_pick_file: &'static str,
    pub placeholder_no_file: &'static str,
    pub btn_auto_rec: &'static str,

    pub kpi_size: &'static str,
    pub kpi_images: &'static str,
    pub kpi_objects: &'static str,
    pub kpi_bloat: &'static str,

    pub breakdown_title: &'static str,
    pub breakdown_empty: &'static str,

    pub sub_diag: &'static str,
    pub sub_sheets: &'static str,
    pub sub_log: &'static str,
    pub diag_empty: &'static str,
    pub log_empty: &'static str,

    pub right_title: &'static str,
    pub preset_safe: &'static str,
    pub preset_bal: &'static str,
    pub preset_max: &'static str,
    pub preset_data: &'static str,

    pub hint_safe: &'static str,
    pub hint_bal: &'static str,
    pub hint_max: &'static str,
    pub hint_data: &'static str,
    pub hint_custom: &'static str,

    pub sec1_images: &'static str,
    pub chk_compress_img: &'static str,
    pub lbl_max_dim: &'static str,
    pub lbl_quality_prefix: &'static str,
    pub dim_keep_orig: &'static str,
    pub chk_convert_png: &'static str,

    pub sec2_objects: &'static str,
    pub chk_rm_phantom: &'static str,
    pub chk_rm_shapes: &'static str,
    pub chk_rm_drawings: &'static str,
    pub chk_rm_controls: &'static str,
    pub chk_rm_ole: &'static str,

    pub sec3_bloat: &'static str,
    pub chk_trim_cells: &'static str,
    pub chk_clean_styles: &'static str,
    pub chk_clean_strings: &'static str,

    pub sec4_junk: &'static str,
    pub chk_clean_names: &'static str,
    pub chk_clean_printer: &'static str,
    pub chk_clean_calc: &'static str,
    pub chk_clean_cxml: &'static str,
    pub chk_rm_comments: &'static str,

    pub status_ready: &'static str,
    pub status_analyzing: &'static str,
    pub status_cleaning: &'static str,
    pub btn_run_single: &'static str,
    pub btn_open_file: &'static str,
    pub btn_open_folder: &'static str,

    pub btn_batch_files: &'static str,
    pub btn_batch_folder: &'static str,
    pub btn_batch_clear: &'static str,
    pub btn_batch_run: &'static str,
    pub batch_preset_lbl: &'static str,
    pub batch_empty: &'static str,

    pub tools_pick_hint: &'static str,
    pub tools_ready_prefix: &'static str,
    pub tools_ready_suffix: &'static str,
    pub tools_log_hdr: &'static str,
    pub btn_tool_open_out: &'static str,
    pub tools_guide: &'static str,

    pub tool_titles: [&'static str; 6],
    pub tool_descs: [&'static str; 6],
    pub tool_btns: [&'static str; 6],
}

pub fn get_pack(lang: LangId) -> LangPack {
    let en = LangPack {
        win_title: "Excel Doctor v5.0 — Excel Repair & OOXML Toolkit (© hophuonglam@outlook.com)",
        hdr_title: "Excel Doctor — Comprehensive Excel Repair & Utilities",
        hdr_sub: "Drag & drop .xlsx / .xlsm files • Native high-speed Rust engine • Safe, never overwrites originals",
        footer: "© Copyright: hophuonglam@outlook.com   |   Excel Doctor v5.0 (Native Rust Edition)",

        tab_single: "Analyze & Repair",
        tab_batch: "Batch Processing",
        tab_tools: "Excel Utilities",

        btn_pick_file: "Select Excel File",
        placeholder_no_file: "No file selected — pick a file on the left or drag & drop .xlsx / .xlsm here...",
        btn_auto_rec: "Apply Smart Recommendation",

        kpi_size: "Original Size",
        kpi_images: "Images (xl/media)",
        kpi_objects: "Shapes / Phantom (0x0)",
        kpi_bloat: "Ghost Cells / Styles (xf)",

        breakdown_title: "Internal Package Size Breakdown (OOXML)",
        breakdown_empty: "Select or drag & drop an Excel file to inspect internal OOXML storage breakdown...",

        sub_diag: "Diagnostics & Insights",
        sub_sheets: "Worksheet Details",
        sub_log: "Processing Log",
        diag_empty: "Select or drag & drop an Excel file (.xlsx / .xlsm) for automatic diagnostics.\n\nDetects bloat causes: xl/media, Phantom Objects (0x0), Ghost cells, styles.xml, Defined Names (#REF!), OLE Embeddings...",
        log_empty: "Processing log will appear here after running optimization.",

        right_title: "Smart Presets & Technical Optimization Options",
        preset_safe: "Safe",
        preset_bal: "Balanced",
        preset_max: "Max Shrink",
        preset_data: "Data Only",

        hint_safe: "• Safe: Preserve images & shapes, clean Ghost cells, styles.xml, sharedStrings & #REF! names.",
        hint_bal: "• Balanced: Compress images 1600px (75% JPEG, keep alpha PNG), trim Ghost cells & unused Styles (Recommended).",
        hint_max: "• Max Shrink: Compress images 1024px (65%), remove Shapes/Controls/OLE (keep images & Charts), clean CustomXML.",
        hint_data: "• Data Only: Strip all Drawings, Media, Shapes, OLE & Comments — keep worksheet data & formulas.",
        hint_custom: "• Custom: Using your manually configured OOXML options.",

        sec1_images: "1. Embedded Image Compression (xl/media)",
        chk_compress_img: "Compress embedded images (sharp quality, smaller size)",
        lbl_max_dim: "Max dimension (px):",
        lbl_quality_prefix: "JPEG Quality:",
        dim_keep_orig: "0 (Keep original)",
        chk_convert_png: "Convert opaque PNG/BMP/TIFF to JPEG (preserves Alpha PNG)",

        sec2_objects: "2. Remove Objects / Shapes / Controls / OLE",
        chk_rm_phantom: "Remove hidden / 0x0 Phantom Objects (very safe)",
        chk_rm_shapes: "Remove all Shapes / TextBox / Lines (keep images & Charts)",
        chk_rm_drawings: "Remove ALL Drawings & embedded Media (data only)",
        chk_rm_controls: "Remove Form Controls & ActiveX Controls (keep Comment VML)",
        chk_rm_ole: "Remove OLE Embeddings (embedded PDF, Word, Excel...)",

        sec3_bloat: "3. Excess Formatted Range & Styles",
        chk_trim_cells: "Trim excess blank formatted rows/cols (Ghost cells & Dimension)",
        chk_clean_styles: "Deduplicate & prune unused Styles (styles.xml — cellXfs bloat)",
        chk_clean_strings: "Prune unreferenced strings (xl/sharedStrings.xml)",

        sec4_junk: "4. System Junk & Miscellaneous",
        chk_clean_names: "Remove broken Defined Names (#REF!)",
        chk_clean_printer: "Remove redundant printerSettings binary parts",
        chk_clean_calc: "Reset calcChain.xml (faster workbook opening)",
        chk_clean_cxml: "Remove hidden CustomXML parts",
        chk_rm_comments: "Remove all Comments / Threaded Comments",

        status_ready: "Ready — Select or drag & drop an Excel file (.xlsx / .xlsm) to begin.",
        status_analyzing: "Reading & analyzing OOXML package...",
        status_cleaning: "Optimizing Excel file...",
        btn_run_single: "Start Repair & Optimize",
        btn_open_file: "Open File",
        btn_open_folder: "Open Folder",

        btn_batch_files: "Add Excel Files",
        btn_batch_folder: "Add Folder",
        btn_batch_clear: "Clear List",
        btn_batch_run: "Optimize All Files",
        batch_preset_lbl: "Optimization preset for batch:",
        batch_empty: "No files queued — click 'Add Excel Files', 'Add Folder', or drag & drop multiple .xlsx files here.",

        tools_pick_hint: "Select 1 Excel file above (or reuse the file from Tab 1) — then click any utility below.",
        tools_ready_prefix: "Selected: ",
        tools_ready_suffix: "  —  Click any utility below to run immediately!",
        tools_log_hdr: "Utility Output & Log (Safe — never overwrites originals)",
        btn_tool_open_out: "Open Result / Folder",
        tools_guide: "Step 1: Click 'Select Excel File' above (or drag & drop a file).\nStep 2: Click any of the 6 utilities above to execute immediately.",

        tool_titles: [
            "1. Split Workbook by Sheets",
            "2. Extract Media & OLE Embeddings",
            "3. Unhide All Sheets (veryHidden)",
            "4. Convert Formulas → Values",
            "5. Remove All Hyperlinks",
            "6. Merge Multiple Workbooks",
        ],
        tool_descs: [
            "Split each Worksheet into a standalone .xlsx file, preserving 100% styles, images, Charts & formulas.",
            "Extract all embedded images (xl/media) and OLE embeddings (xl/embeddings) to a folder.",
            "Remove hidden & veryHidden states from all Worksheets in xl/workbook.xml.",
            "Strip formula tags (<f>) & externalLinks while keeping cached values (<v>) for instant opening.",
            "Strip all <hyperlinks> tags and external link rels across every sheet while keeping cell text.",
            "Merge Worksheets from the active file and additional Excel workbooks (unified sharedStrings & Dates).",
        ],
        tool_btns: [
            "Split into Files",
            "Extract to Folder",
            "Unhide All Sheets",
            "Convert to Values",
            "Remove Hyperlinks",
            "Pick More Files to Merge",
        ],
    };

    match lang {
        LangId::Vi => LangPack {
            win_title: "Excel Doctor v5.0 — Sửa lỗi & Tiện ích File Excel (© hophuonglam@outlook.com)",
            hdr_title: "Excel Doctor — Sửa lỗi & Tiện ích File Excel toàn diện",
            hdr_sub: "Kéo thả file .xlsx / .xlsm vào cửa sổ • Lõi Rust tốc độ cao • An toàn, không ghi đè file gốc",
            footer: "© Bản quyền thuộc về: hophuonglam@outlook.com   |   Excel Doctor v5.0 (Native Rust Edition)",

            tab_single: "Phân tích & Sửa file",
            tab_batch: "Xử lý hàng loạt",
            tab_tools: "Tiện ích Excel",

            btn_pick_file: "Chọn file Excel",
            placeholder_no_file: "Chưa chọn file nào — chọn file bên trái hoặc kéo thả file .xlsx / .xlsm vào cửa sổ...",
            btn_auto_rec: "Áp dụng Đề xuất Thông minh",

            kpi_size: "Dung lượng gốc",
            kpi_images: "Hình ảnh (xl/media)",
            kpi_objects: "Shapes / Ẩn (0x0)",
            kpi_bloat: "Ô thừa / Styles (xf)",

            breakdown_title: "Phân bổ dung lượng thành phần bên trong file (OOXML)",
            breakdown_empty: "Chọn hoặc kéo thả file Excel để xem phân tích chi tiết tỷ trọng các thành phần...",

            sub_diag: "Chẩn đoán & Đề xuất",
            sub_sheets: "Chi tiết từng Sheet",
            sub_log: "Nhật ký xử lý",
            diag_empty: "Chọn hoặc kéo thả file Excel (.xlsx / .xlsm) để chẩn đoán tự động.\n\nPhân tích nguyên nhân gây nặng: xl/media, Phantom Objects (0x0), Ghost cells, styles.xml, Defined Names (#REF!), OLE Embeddings...",
            log_empty: "Nhật ký tối ưu hóa sẽ hiển thị tại đây sau khi chạy.",

            right_title: "Đề xuất thông minh & Tùy chọn tối ưu hóa",
            preset_safe: "An toàn",
            preset_bal: "Cân bằng",
            preset_max: "Siêu nhẹ",
            preset_data: "Chỉ giữ bảng",

            hint_safe: "• An toàn: Giữ nguyên hình ảnh & shapes, dọn Ghost cells, styles.xml, sharedStrings & tên lỗi #REF!.",
            hint_bal: "• Cân bằng: Nén ảnh 1600px (75% JPEG, giữ alpha PNG), dọn Ghost cells & Styles rác (Khuyên dùng).",
            hint_max: "• Siêu nhẹ: Nén ảnh mạnh (1024px, 65%), xóa Shapes/Controls/OLE (giữ ảnh & Charts), dọn CustomXML.",
            hint_data: "• Chỉ giữ bảng: Xóa toàn bộ Drawings, Media, Shapes, OLE & Comments — chỉ giữ dữ liệu & công thức.",
            hint_custom: "• Tùy chỉnh: Đang áp dụng cấu hình OOXML do bạn tự chọn.",

            sec1_images: "1. Nén hình ảnh đính kèm (xl/media)",
            chk_compress_img: "Nén hình ảnh trong file Excel (giữ nét, giảm dung lượng)",
            lbl_max_dim: "Kích thước tối đa (px):",
            lbl_quality_prefix: "Chất lượng JPEG:",
            dim_keep_orig: "0 (Giữ nguyên)",
            chk_convert_png: "Chuyển PNG/BMP/TIFF không trong suốt sang JPEG (bảo toàn Alpha PNG)",

            sec2_objects: "2. Xóa Objects / Shapes / Controls / OLE",
            chk_rm_phantom: "Xóa Object ẩn / kích thước 0x0 (Phantom Objects — rất an toàn)",
            chk_rm_shapes: "Xóa toàn bộ Shapes / TextBox / Line (giữ nguyên ảnh & Charts)",
            chk_rm_drawings: "Xóa TOÀN BỘ Drawing & Hình ảnh đính kèm (chỉ giữ dữ liệu)",
            chk_rm_controls: "Xóa Form Controls & ActiveX Controls (giữ VML của Comments)",
            chk_rm_ole: "Xóa file nhúng OLE Embeddings (PDF, Word, Excel nhúng...)",

            sec3_bloat: "3. Vùng định dạng thừa & Styles",
            chk_trim_cells: "Cắt gọn dòng/cột trống định dạng thừa (Ghost cells & Dimension)",
            chk_clean_styles: "Dọn dẹp & gộp Styles rác (styles.xml — lỗi quá nhiều cellXfs)",
            chk_clean_strings: "Dọn dẹp chuỗi không sử dụng (xl/sharedStrings.xml)",

            sec4_junk: "4. Dữ liệu rác hệ thống & Khác",
            chk_clean_names: "Xóa Defined Names lỗi (#REF!)",
            chk_clean_printer: "Xóa cấu hình máy in thừa (printerSettings)",
            chk_clean_calc: "Làm mới calcChain.xml",
            chk_clean_cxml: "Xóa dữ liệu ẩn CustomXML",
            chk_rm_comments: "Xóa toàn bộ Comments / Threaded Comments",

            status_ready: "Sẵn sàng — Chọn hoặc kéo thả file Excel (.xlsx / .xlsm) để bắt đầu.",
            status_analyzing: "Đang đọc & phân tích cấu trúc OOXML...",
            status_cleaning: "Đang tối ưu hóa file Excel...",
            btn_run_single: "Bắt đầu Sửa lỗi & Tối ưu",
            btn_open_file: "Mở file",
            btn_open_folder: "Mở thư mục",

            btn_batch_files: "Thêm nhiều file",
            btn_batch_folder: "Thêm cả thư mục",
            btn_batch_clear: "Xóa danh sách",
            btn_batch_run: "Chạy tối ưu tất cả",
            batch_preset_lbl: "Mức tối ưu áp dụng cho cả danh sách:",
            batch_empty: "Chưa có file nào — bấm 'Thêm nhiều file', 'Thêm cả thư mục' hoặc kéo thả nhiều file .xlsx vào cửa sổ.",

            tools_pick_hint: "Chọn 1 file Excel ở trên (hoặc dùng ngay file từ Tab 1) — sau đó bấm chạy tiện ích bên dưới.",
            tools_ready_prefix: "Đang chọn: ",
            tools_ready_suffix: "  —  Bấm trực tiếp các tiện ích bên dưới để chạy ngay!",
            tools_log_hdr: "Kết quả & Nhật ký thực hiện (An toàn — không ghi đè file gốc)",
            btn_tool_open_out: "Mở kết quả / Thư mục",
            tools_guide: "Bước 1: Bấm 'Chọn file Excel' ở trên (hoặc kéo thả file vào cửa sổ).\nBước 2: Bấm trực tiếp 1 trong 6 tiện ích phía trên để thực thi ngay.",

            tool_titles: [
                "1. Tách từng Sheet thành file riêng",
                "2. Trích xuất Media & OLE Embeddings",
                "3. Hiện toàn bộ Sheet ẩn (Unhide All)",
                "4. Chuyển Công thức → Giá trị (Values)",
                "5. Xóa toàn bộ Hyperlinks",
                "6. Gộp nhiều Workbook thành 1 file",
            ],
            tool_descs: [
                "Tách mỗi Worksheet thành 1 file .xlsx độc lập, giữ nguyên 100% styles, hình ảnh, Charts & công thức.",
                "Trích xuất toàn bộ hình ảnh (xl/media) và file nhúng OLE (xl/embeddings) ra thư mục riêng.",
                "Gỡ bỏ trạng thái hidden và veryHidden cho toàn bộ Worksheet trong xl/workbook.xml.",
                "Xóa thẻ công thức (<f>) và externalLinks, giữ nguyên giá trị tính toán (<v>) để mở file tức thì.",
                "Xóa toàn bộ thẻ <hyperlinks> và liên kết .rels thừa trên mọi Sheet, giữ nguyên nội dung chữ.",
                "Gộp toàn bộ Worksheet từ file đang chọn cùng các file Excel khác vào 1 Workbook (hợp nhất sharedStrings & Date).",
            ],
            tool_btns: [
                "Tách thành từng file",
                "Trích xuất ra thư mục",
                "Hiện tất cả Sheet ẩn",
                "Chuyển sang Values",
                "Xóa toàn bộ Hyperlinks",
                "Chọn thêm file để gộp",
            ],
        },
        LangId::En => en,
        LangId::Zh => LangPack {
            hdr_title: "Excel Doctor — Excel 瘦身修复与全能工具箱",
            tab_single: "分析与修复",
            tab_batch: "批量处理",
            tab_tools: "Excel 工具箱",
            btn_pick_file: "选择 Excel 文件",
            btn_auto_rec: "应用智能推荐",
            kpi_size: "原始大小",
            kpi_images: "图片 (xl/media)",
            kpi_objects: "形状 / 隐藏 (0x0)",
            kpi_bloat: "多余单元格 / Styles",
            breakdown_title: "内部结构体积分布 (OOXML)",
            sub_diag: "诊断与建议",
            sub_sheets: "工作表详情",
            sub_log: "处理日志",
            right_title: "智能预设与 OOXML 优化选项",
            preset_safe: "安全",
            preset_bal: "平衡",
            preset_max: "极限瘦身",
            preset_data: "仅保留数据",
            btn_run_single: "开始修复与优化",
            btn_open_file: "打开文件",
            btn_open_folder: "打开目录",
            btn_batch_files: "添加文件",
            btn_batch_folder: "添加文件夹",
            btn_batch_clear: "清空列表",
            btn_batch_run: "批量优化全部",
            tool_titles: [
                "1. 按工作表拆分文件",
                "2. 提取图片与 OLE 嵌入文件",
                "3. 取消隐藏全部工作表",
                "4. 公式转数值 (Values)",
                "5. 清除所有超链接 (Hyperlinks)",
                "6. 合并多个工作簿",
            ],
            tool_btns: ["拆分工作表", "提取到文件夹", "显示隐藏表", "转换为数值", "清除超链接", "选择文件合并"],
            ..en
        },
        LangId::Ja => LangPack {
            hdr_title: "Excel Doctor — Excel 修復・軽量化・ユーティリティ",
            tab_single: "分析と修復",
            tab_batch: "一括処理",
            tab_tools: "Excel ツール",
            btn_pick_file: "Excel ファイルを選択",
            btn_auto_rec: "スマート推奨を適用",
            kpi_size: "元のサイズ",
            kpi_images: "画像 (xl/media)",
            kpi_objects: "図形 / 非表示 (0x0)",
            kpi_bloat: "余剰セル / Styles",
            breakdown_title: "ファイル内部サイズ構成 (OOXML)",
            sub_diag: "診断と提案",
            sub_sheets: "シート詳細",
            sub_log: "処理ログ",
            right_title: "スマートプリセット & 最適化設定",
            preset_safe: "安全",
            preset_bal: "バランス",
            preset_max: "最大圧縮",
            preset_data: "データのみ",
            btn_run_single: "修復・最適化を開始",
            btn_open_file: "ファイルを開く",
            btn_open_folder: "フォルダを開く",
            btn_batch_files: "ファイルを追加",
            btn_batch_folder: "フォルダを追加",
            btn_batch_clear: "リストをクリア",
            btn_batch_run: "すべて最適化",
            tool_titles: [
                "1. シートごとに分割",
                "2. 画像・OLE 埋め込みを抽出",
                "3. 全シート再表示 (veryHidden)",
                "4. 数式 → 値へ変換 (Values)",
                "5. 全ハイパーリンクを削除",
                "6. 複数ブックを1つに結合",
            ],
            tool_btns: ["シート分割", "フォルダに抽出", "全シート表示", "値に変換", "リンク削除", "結合ファイル選択"],
            ..en
        },
        LangId::Ko => LangPack {
            hdr_title: "Excel Doctor — Excel 최적화 및 종합 유틸리티",
            tab_single: "분석 및 복구",
            tab_batch: "일괄 처리",
            tab_tools: "Excel 도구",
            btn_pick_file: "Excel 파일 선택",
            btn_auto_rec: "스마트 추천 적용",
            kpi_size: "원본 크기",
            kpi_images: "이미지 (xl/media)",
            kpi_objects: "도형 / 숨김 (0x0)",
            kpi_bloat: "유령 셀 / Styles",
            breakdown_title: "파일 내부 용량 구성 (OOXML)",
            sub_diag: "진단 및 제안",
            sub_sheets: "시트 상세",
            sub_log: "처리 로그",
            right_title: "스마트 프리셋 & 최적화 옵션",
            preset_safe: "안전",
            preset_bal: "균형",
            preset_max: "최대 압축",
            preset_data: "데이터만 유지",
            btn_run_single: "복구 및 최적화 시작",
            btn_open_file: "파일 열기",
            btn_open_folder: "폴더 열기",
            btn_batch_files: "파일 추가",
            btn_batch_folder: "폴더 추가",
            btn_batch_clear: "목록 지우기",
            btn_batch_run: "전체 최적화",
            tool_titles: [
                "1. 시트별 파일 분할",
                "2. 미디어 & OLE 파일 추출",
                "3. 숨겨진 모든 시트 표시",
                "4. 수식 → 값 변환 (Values)",
                "5. 모든 하이퍼링크 제거",
                "6. 여러 통합 문서 병합",
            ],
            tool_btns: ["시트 분할", "폴더로 추출", "숨김 시트 표시", "값으로 변환", "하이퍼링크 제거", "병합할 파일 선택"],
            ..en
        },
        LangId::Fr => LangPack {
            hdr_title: "Excel Doctor — Réparation & Utilitaires Excel",
            tab_single: "Analyser & Réparer",
            tab_batch: "Traitement par lot",
            tab_tools: "Outils Excel",
            btn_pick_file: "Choisir un fichier Excel",
            btn_auto_rec: "Recommandation auto",
            preset_safe: "Sûr",
            preset_bal: "Équilibré",
            preset_max: "Max Réduction",
            preset_data: "Données seules",
            btn_run_single: "Démarrer l'optimisation",
            btn_open_file: "Ouvrir",
            btn_open_folder: "Dossier",
            ..en
        },
        LangId::De => LangPack {
            hdr_title: "Excel Doctor — Excel-Reparatur & Werkzeuge",
            tab_single: "Analysieren & Reparieren",
            tab_batch: "Stapelverarbeitung",
            tab_tools: "Excel-Tools",
            btn_pick_file: "Excel-Datei wählen",
            btn_auto_rec: "Empfehlung anwenden",
            preset_safe: "Sicher",
            preset_bal: "Ausgewogen",
            preset_max: "Max. Kompakt",
            preset_data: "Nur Daten",
            btn_run_single: "Optimierung starten",
            btn_open_file: "Öffnen",
            btn_open_folder: "Ordner",
            ..en
        },
        LangId::Es => LangPack {
            hdr_title: "Excel Doctor — Reparación y Utilidades Excel",
            tab_single: "Analizar y Reparar",
            tab_batch: "Proceso por lotes",
            tab_tools: "Utilidades Excel",
            btn_pick_file: "Seleccionar archivo Excel",
            btn_auto_rec: "Aplicar recomendación",
            preset_safe: "Seguro",
            preset_bal: "Equilibrado",
            preset_max: "Máxima compresión",
            preset_data: "Solo datos",
            btn_run_single: "Iniciar optimización",
            btn_open_file: "Abrir archivo",
            btn_open_folder: "Abrir carpeta",
            ..en
        },
    }
}

pub fn category_label(lang: LangId, key: &str) -> &'static str {
    let vi = lang == LangId::Vi;
    match key {
        "media" => if vi { "Hình ảnh (xl/media)" } else { "Images (xl/media)" },
        "sheets" => if vi { "Dữ liệu Sheet (XML)" } else { "Worksheet Data (XML)" },
        "ole" => if vi { "File nhúng OLE" } else { "OLE Embeddings" },
        "drawings" => "Objects / Shapes / VML",
        "styles" => if vi { "Định dạng (styles.xml)" } else { "Styles (styles.xml)" },
        "strings" => "SharedStrings (XML)",
        "printer" => if vi { "Cấu hình máy in (printerSettings)" } else { "Printer Settings" },
        "customxml" => "CustomXML",
        _ => if vi { "Thành phần khác" } else { "Other Parts" },
    }
}

pub fn build_diagnostics_text(lang: LangId, a: &FileAnalysis) -> String {
    let vi = lang == LangId::Vi;
    let mut s = String::new();
    s.push_str(&format!(
        "FILE: {}\nSize: {}  |  Uncompressed: {}  |  Entries: {}\nSheets: {}  |  Defined Names: {} (#REF!: {})  |  SharedStrings: {}\n\n",
        a.file_name,
        format_size(a.file_size_bytes),
        format_size(a.uncompressed_size_bytes),
        a.entry_count,
        a.sheets.len(),
        a.defined_names_count,
        a.broken_names_count,
        format_number(a.shared_strings_count),
    ));

    s.push_str(if vi { "--- CHẨN ĐOÁN & ĐỀ XUẤT ---\n" } else { "--- DIAGNOSTICS & INSIGHTS ---\n" });
    let mut idx = 0usize;
    if a.media_bytes > 200 * 1024 {
        idx += 1;
        if vi {
            s.push_str(&format!("{}. Hình ảnh (xl/media) nặng: {} ảnh, tổng {}. Nên bật Nén hình ảnh.\n", idx, a.images.len(), format_size(a.media_bytes)));
        } else {
            s.push_str(&format!("{}. Heavy embedded media (xl/media): {} images totaling {}. Enable image compression.\n", idx, a.images.len(), format_size(a.media_bytes)));
        }
    }
    if a.total_phantom_shapes > 0 {
        idx += 1;
        if vi {
            s.push_str(&format!("{}. Phát hiện {} Phantom Objects (ẩn hoặc kích thước 0x0). Nên xóa.\n", idx, format_number(a.total_phantom_shapes)));
        } else {
            s.push_str(&format!("{}. Found {} Phantom Objects (hidden or 0x0 size). Safe to remove.\n", idx, format_number(a.total_phantom_shapes)));
        }
    } else if a.total_shapes > 30 {
        idx += 1;
        if vi {
            s.push_str(&format!("{}. Có {} Shapes/TextBox trong file. Nếu không cần có thể xóa để giảm lag.\n", idx, format_number(a.total_shapes)));
        } else {
            s.push_str(&format!("{}. Workbook contains {} Shapes/TextBoxes. Consider removing if unused.\n", idx, format_number(a.total_shapes)));
        }
    }
    if a.total_excess_cells > 500 {
        idx += 1;
        if vi {
            s.push_str(&format!("{}. Phát hiện {} Ghost cells (ô trống có định dạng ngoài vùng dữ liệu). Nên cắt gọn.\n", idx, format_number(a.total_excess_cells)));
        } else {
            s.push_str(&format!("{}. Found {} Ghost cells (formatted empty cells beyond data range). Trim excess range.\n", idx, format_number(a.total_excess_cells)));
        }
    }
    if a.cell_xfs_count > 100 {
        idx += 1;
        if vi {
            s.push_str(&format!("{}. styles.xml chứa {} cellXfs ({} cellStyles). Nên gộp & dọn Styles rác.\n", idx, format_number(a.cell_xfs_count), a.cell_styles_count));
        } else {
            s.push_str(&format!("{}. styles.xml has {} cellXfs ({} cellStyles). Deduplicate & prune unused Styles.\n", idx, format_number(a.cell_xfs_count), a.cell_styles_count));
        }
    }
    if a.broken_names_count > 0 {
        idx += 1;
        if vi {
            s.push_str(&format!("{}. Phát hiện {} Defined Names lỗi (#REF!). Nên xóa.\n", idx, a.broken_names_count));
        } else {
            s.push_str(&format!("{}. Found {} broken Defined Names (#REF!). Safe to clean.\n", idx, a.broken_names_count));
        }
    }
    if a.ole_count > 0 {
        idx += 1;
        if vi {
            s.push_str(&format!("{}. Phát hiện {} OLE Embeddings chiếm {}.\n", idx, a.ole_count, format_size(a.ole_bytes)));
        } else {
            s.push_str(&format!("{}. Found {} OLE Embeddings using {}.\n", idx, a.ole_count, format_size(a.ole_bytes)));
        }
    }
    if a.hidden_sheets_count > 0 {
        idx += 1;
        if vi {
            s.push_str(&format!("{}. Có {} Worksheet đang bị ẩn (hidden / veryHidden). Có thể xem ở tab Chi tiết từng Sheet hoặc hiện lại ở tab Tiện ích Excel.\n", idx, a.hidden_sheets_count));
        } else {
            s.push_str(&format!("{}. {} hidden/veryHidden worksheets found (can be unhidden in Excel Utilities tab).\n", idx, a.hidden_sheets_count));
        }
    }
    if a.printer_count > 0 {
        idx += 1;
        if vi {
            s.push_str(&format!("{}. Có {} file printerSettings thừa. Nên dọn dẹp.\n", idx, a.printer_count));
        } else {
            s.push_str(&format!("{}. Found {} redundant printerSettings binary parts.\n", idx, a.printer_count));
        }
    }
    if idx == 0 {
        s.push_str(if vi {
            "• File khá gọn gàng, không có lỗi phình dung lượng nghiêm trọng.\n"
        } else {
            "• Workbook is relatively clean with no severe bloat detected.\n"
        });
    }

    s.push('\n');
    let rec_line = match (vi, a.recommended_preset) {
        (true, SmartPreset::MaxShrink) => "• File có ảnh rất nặng hoặc nhiều Shapes/OLE — khuyên dùng Siêu nhẹ (hoặc Cân bằng nếu cần ảnh nét cao).\n",
        (true, SmartPreset::Balanced) => "• File có ảnh nặng kèm rác định dạng — chế độ Cân bằng giúp giảm mạnh dung lượng mà ảnh vẫn sắc nét.\n",
        (true, _) => "• Chế độ An toàn là phù hợp nhất để dọn rác định dạng mà giữ nguyên hình ảnh.\n",
        (false, SmartPreset::MaxShrink) => "• Heavy media or many Shapes/OLE detected — Max Shrink preset recommended (or Balanced for sharper images).\n",
        (false, SmartPreset::Balanced) => "• Balanced preset recommended to compress media cleanly and trim formatting bloat.\n",
        (false, _) => "• Safe preset recommended to clean XML bloat while leaving media untouched.\n",
    };
    s.push_str(rec_line);

    if !a.images.is_empty() {
        s.push_str("\n--- TOP HEAVY IMAGES (xl/media) ---\n");
        for img in a.images.iter().take(6) {
            if img.width > 0 && img.height > 0 {
                s.push_str(&format!("• {}: {} ({}x{})\n", img.name, format_size(img.size_bytes), img.width, img.height));
            } else {
                s.push_str(&format!("• {}: {}\n", img.name, format_size(img.size_bytes)));
            }
        }
    }

    s
}
