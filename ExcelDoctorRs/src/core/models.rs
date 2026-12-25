use std::collections::HashSet;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SmartPreset {
    Safe = 0,
    Balanced = 1,
    MaxShrink = 2,
    DataOnly = 3,
    Custom = 4,
}

impl SmartPreset {
    pub fn from_index(i: i32) -> Self {
        match i {
            0 => Self::Safe,
            1 => Self::Balanced,
            2 => Self::MaxShrink,
            3 => Self::DataOnly,
            _ => Self::Custom,
        }
    }
}

#[derive(Debug, Clone)]
pub struct CleanOptions {
    pub compress_images: bool,
    pub image_max_dimension: u32,
    pub image_jpeg_quality: u8,
    pub convert_opaque_png_to_jpeg: bool,

    pub remove_phantom_objects: bool,
    pub remove_all_shapes: bool,
    pub remove_all_drawings: bool,
    pub remove_form_and_activex: bool,
    pub remove_ole_embeddings: bool,

    pub trim_excess_cells: bool,
    pub clean_unused_styles: bool,
    pub clean_shared_strings: bool,

    pub clean_broken_names: bool,
    pub clean_printer_settings: bool,
    pub clean_calc_chain: bool,
    pub clean_custom_xml: bool,
    pub remove_comments: bool,

    pub selected_sheets: Option<HashSet<String>>,
}

impl CleanOptions {
    pub fn from_preset(preset: SmartPreset) -> Self {
        match preset {
            SmartPreset::Safe => Self {
                compress_images: false,
                image_max_dimension: 2048,
                image_jpeg_quality: 85,
                convert_opaque_png_to_jpeg: false,
                remove_phantom_objects: true,
                remove_all_shapes: false,
                remove_all_drawings: false,
                remove_form_and_activex: false,
                remove_ole_embeddings: false,
                trim_excess_cells: true,
                clean_unused_styles: true,
                clean_shared_strings: true,
                clean_broken_names: true,
                clean_printer_settings: true,
                clean_calc_chain: true,
                clean_custom_xml: false,
                remove_comments: false,
                selected_sheets: None,
            },
            SmartPreset::Balanced | SmartPreset::Custom => Self {
                compress_images: true,
                image_max_dimension: 1600,
                image_jpeg_quality: 75,
                convert_opaque_png_to_jpeg: true,
                remove_phantom_objects: true,
                remove_all_shapes: false,
                remove_all_drawings: false,
                remove_form_and_activex: false,
                remove_ole_embeddings: false,
                trim_excess_cells: true,
                clean_unused_styles: true,
                clean_shared_strings: true,
                clean_broken_names: true,
                clean_printer_settings: true,
                clean_calc_chain: true,
                clean_custom_xml: false,
                remove_comments: false,
                selected_sheets: None,
            },
            SmartPreset::MaxShrink => Self {
                compress_images: true,
                image_max_dimension: 1024,
                image_jpeg_quality: 65,
                convert_opaque_png_to_jpeg: true,
                remove_phantom_objects: true,
                remove_all_shapes: true,
                remove_all_drawings: false,
                remove_form_and_activex: true,
                remove_ole_embeddings: true,
                trim_excess_cells: true,
                clean_unused_styles: true,
                clean_shared_strings: true,
                clean_broken_names: true,
                clean_printer_settings: true,
                clean_calc_chain: true,
                clean_custom_xml: true,
                remove_comments: false,
                selected_sheets: None,
            },
            SmartPreset::DataOnly => Self {
                compress_images: false,
                image_max_dimension: 1024,
                image_jpeg_quality: 65,
                convert_opaque_png_to_jpeg: true,
                remove_phantom_objects: true,
                remove_all_shapes: true,
                remove_all_drawings: true,
                remove_form_and_activex: true,
                remove_ole_embeddings: true,
                trim_excess_cells: true,
                clean_unused_styles: true,
                clean_shared_strings: true,
                clean_broken_names: true,
                clean_printer_settings: true,
                clean_calc_chain: true,
                clean_custom_xml: true,
                remove_comments: true,
                selected_sheets: None,
            },
        }
    }
}

#[derive(Debug, Clone)]
pub struct ImageInfo {
    pub path: String,
    pub name: String,
    pub size_bytes: u64,
    pub width: u32,
    pub height: u32,
}

#[derive(Debug, Clone)]
pub struct SheetAnalysis {
    pub name: String,
    pub zip_path: String,
    pub hidden_state: String, // "", "hidden", "veryHidden"
    pub xml_size_bytes: u64,
    pub used_rows: u32,
    pub used_cols: u32,
    pub data_rows: u32,
    pub data_cols: u32,
    pub excess_blank_cells: usize,
    pub excess_blank_rows: usize,
    pub shapes_count: usize,
    pub phantom_shapes_count: usize,
    pub controls_count: usize,
    pub comments_count: usize,
}

#[derive(Debug, Clone)]
pub struct BreakdownItem {
    pub category_key: String,
    pub size_bytes: u64,
    pub pct: f64,
    pub color_hex: String,
}

#[derive(Debug, Clone)]
pub struct FileAnalysis {
    pub file_path: String,
    pub file_name: String,
    pub file_size_bytes: u64,
    pub uncompressed_size_bytes: u64,
    pub entry_count: usize,

    pub sheets: Vec<SheetAnalysis>,
    pub images: Vec<ImageInfo>,

    pub media_bytes: u64,
    pub worksheet_bytes: u64,
    pub shared_strings_bytes: u64,
    pub shared_strings_count: usize,
    pub styles_bytes: u64,
    pub cell_xfs_count: usize,
    pub cell_styles_count: usize,
    pub drawings_vml_bytes: u64,
    pub ole_bytes: u64,
    pub ole_count: usize,
    pub custom_xml_bytes: u64,
    pub custom_xml_count: usize,
    pub printer_bytes: u64,
    pub printer_count: usize,
    pub other_bytes: u64,

    pub defined_names_count: usize,
    pub broken_names_count: usize,
    pub total_shapes: usize,
    pub total_phantom_shapes: usize,
    pub total_controls: usize,
    pub total_excess_cells: usize,
    pub total_comments: usize,
    pub hidden_sheets_count: usize,

    pub recommended_preset: SmartPreset,
    pub breakdown: Vec<BreakdownItem>,
}

#[derive(Debug, Clone)]
pub struct CleanResult {
    pub success: bool,
    pub error_message: String,
    pub input_path: String,
    pub output_path: String,
    pub original_size_bytes: u64,
    pub new_size_bytes: u64,
    pub elapsed_seconds: f64,
    pub logs: Vec<String>,
}

impl CleanResult {
    pub fn reduction_percent(&self) -> f64 {
        if self.original_size_bytes == 0 {
            0.0
        } else {
            (1.0 - (self.new_size_bytes as f64 / self.original_size_bytes as f64)) * 100.0
        }
    }
}

#[derive(Debug, Clone)]
pub struct ToolResult {
    pub success: bool,
    pub error_message: String,
    pub output_path: String,
    pub summary: String,
    pub logs: Vec<String>,
}
