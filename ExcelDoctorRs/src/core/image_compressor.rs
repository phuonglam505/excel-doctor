use std::io::Cursor;
use image::codecs::jpeg::JpegEncoder;
use image::codecs::png::PngEncoder;
use image::imageops::FilterType;
use image::{ColorType, DynamicImage, GenericImageView, ImageEncoder, ImageReader};

pub struct ImageCompressOutcome {
    pub changed: bool,
    pub converted_to_jpeg: bool,
    pub new_ext: String,
    pub data: Vec<u8>,
}

/// Instant header-only dimension inspection (zero pixel decoding).
pub fn inspect_dimensions_fast(bytes: &[u8]) -> (u32, u32) {
    let reader = match ImageReader::new(Cursor::new(bytes)).with_guessed_format() {
        Ok(r) => r,
        Err(_) => return (0, 0),
    };
    reader.into_dimensions().unwrap_or((0, 0))
}

fn has_real_transparency(img: &DynamicImage) -> bool {
    if !img.color().has_alpha() {
        return false;
    }
    let rgba = img.to_rgba8();
    // Sample every pixel quickly in release builds (auto-vectorized)
    rgba.pixels().any(|p| p.0[3] < 252)
}

pub fn compress_image(
    bytes: &[u8],
    ext: &str,
    max_dim: u32,
    quality: u8,
    convert_opaque_png_to_jpeg: bool,
) -> ImageCompressOutcome {
    let lower = ext.to_ascii_lowercase();
    if !matches!(
        lower.as_str(),
        "png" | "jpg" | "jpeg" | "bmp" | "tif" | "tiff" | "gif" | "webp"
    ) {
        return ImageCompressOutcome {
            changed: false,
            converted_to_jpeg: false,
            new_ext: lower,
            data: Vec::new(),
        };
    }

    let decoded = match ImageReader::new(Cursor::new(bytes))
        .with_guessed_format()
        .ok()
        .and_then(|r| r.decode().ok())
    {
        Some(img) => img,
        None => {
            return ImageCompressOutcome {
                changed: false,
                converted_to_jpeg: false,
                new_ext: lower,
                data: Vec::new(),
            };
        }
    };

    let (w, h) = decoded.dimensions();
    let resized = if max_dim > 0 && w.max(h) > max_dim {
        decoded.resize(max_dim, max_dim, FilterType::Triangle)
    } else {
        decoded
    };

    let wants_jpeg = matches!(lower.as_str(), "jpg" | "jpeg")
        || (convert_opaque_png_to_jpeg
            && matches!(lower.as_str(), "png" | "bmp" | "tif" | "tiff" | "webp")
            && !has_real_transparency(&resized));

    let q = quality.clamp(35, 95);
    let mut out_buf: Vec<u8> = Vec::with_capacity(bytes.len() / 2);

    if wants_jpeg {
        let rgb = resized.to_rgb8();
        let mut enc = JpegEncoder::new_with_quality(&mut out_buf, q);
        if enc
            .encode(rgb.as_raw(), rgb.width(), rgb.height(), ColorType::Rgb8.into())
            .is_ok()
            && !out_buf.is_empty()
            && out_buf.len() < bytes.len()
        {
            let converted = !matches!(lower.as_str(), "jpg" | "jpeg");
            return ImageCompressOutcome {
                changed: true,
                converted_to_jpeg: converted,
                new_ext: "jpeg".to_string(),
                data: out_buf,
            };
        }
    } else {
        // Preserve alpha transparency as PNG
        let rgba = resized.to_rgba8();
        let enc = PngEncoder::new(&mut out_buf);
        if enc
            .write_image(rgba.as_raw(), rgba.width(), rgba.height(), ColorType::Rgba8.into())
            .is_ok()
            && !out_buf.is_empty()
            && out_buf.len() < bytes.len()
        {
            return ImageCompressOutcome {
                changed: true,
                converted_to_jpeg: false,
                new_ext: "png".to_string(),
                data: out_buf,
            };
        }
    }

    ImageCompressOutcome {
        changed: false,
        converted_to_jpeg: false,
        new_ext: lower,
        data: Vec::new(),
    }
}
