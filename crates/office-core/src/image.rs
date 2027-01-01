//! What a package needs to know about an image: its real type and size.

use crate::error::{OfficeCoreError, Result};
use base64::Engine;
use office_oxide::ir::ImageFormat;
use std::io::Read;

pub const EMU_PER_INCH: u64 = 914_400;
/// Office places images without a stated resolution at 96 pixels per inch.
const EMU_PER_PIXEL: u64 = EMU_PER_INCH / 96;

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ImageInfo {
    pub extension: &'static str,
    pub content_type: &'static str,
    /// Natural size in EMU.
    pub width: u64,
    pub height: u64,
}

impl ImageInfo {
    /// The size scaled down, if needed, to fit `max_width`.
    /// The same image at this width, in proportion.
    pub fn at_width(self, inches: f64) -> Result<Self> {
        let width = emu(inches, 0.01, "width_inches")?;
        let height = u128::from(self.height) * u128::from(width) / u128::from(self.width.max(1));
        if height > u128::from(MAX_INCHES as u64 * EMU_PER_INCH) {
            return Err(OfficeCoreError::Invalid(format!(
                "at {inches} inches wide the image would be over {MAX_INCHES} inches high"
            )));
        }
        Ok(Self { width, height: (height as u64).max(1), ..self })
    }

    pub fn fit_width(&self, max_width: u64) -> (u64, u64) {
        if self.width <= max_width {
            return (self.width, self.height);
        }
        (max_width, (self.height * max_width / self.width).max(1))
    }
}

const MAX_INCHES: f64 = 100.0;

/// A length given in inches, from `min` up to [`MAX_INCHES`].
pub fn emu(inches: f64, min: f64, name: &str) -> Result<u64> {
    if !(min..=MAX_INCHES).contains(&inches) {
        return Err(OfficeCoreError::Invalid(format!(
            "{name} has to be between {min} and {MAX_INCHES}"
        )));
    }
    Ok((inches * EMU_PER_INCH as f64).round() as u64)
}

/// Largest image to put in a document.
const MAX_BYTES: u64 = 100 << 20;

/// Where an image comes from: a file, or its contents.
pub fn load(path: Option<&str>, base64: Option<&str>) -> Result<Vec<u8>> {
    let invalid = |message: String| OfficeCoreError::Invalid(message);
    match (path, base64) {
        (Some(path), None) => {
            let file = std::fs::File::open(path)
                .map_err(|e| invalid(format!("the image {path} can't be read: {e}")))?;
            let mut data = Vec::new();
            file.take(MAX_BYTES + 1).read_to_end(&mut data)?;
            if data.len() as u64 > MAX_BYTES {
                return Err(invalid(format!("the image {path} is larger than 100 MB")));
            }
            Ok(data)
        }
        (None, Some(text)) => base64::engine::general_purpose::STANDARD
            .decode(text.trim())
            .map_err(|e| invalid(format!("the image is not valid base64: {e}"))),
        _ => Err(invalid("give the image either as a path or as base64".into())),
    }
}

/// Works out what kind of image `data` is from its contents.
pub fn identify(data: &[u8]) -> Result<ImageInfo> {
    sniffed(data).map(|(_, info)| info)
}

/// Identifies `data`, failing if it isn't the `declared` format: Office
/// shows a mislabelled image as a red cross.
pub fn inspect(data: &[u8], declared: &ImageFormat) -> Result<ImageInfo> {
    let (format, info) = sniffed(data)?;
    if std::mem::discriminant(&format) != std::mem::discriminant(declared) {
        return Err(OfficeCoreError::Invalid(format!(
            "the image is {}, but was declared as {declared:?}",
            info.extension
        )));
    }
    Ok(info)
}

fn sniffed(data: &[u8]) -> Result<(ImageFormat, ImageInfo)> {
    let (format, extension, content_type, (width, height)) = sniff(data).ok_or_else(|| {
        OfficeCoreError::Invalid(
            "the image is damaged or not a PNG, JPEG, GIF, TIFF, BMP, EMF or WMF".into(),
        )
    })?;
    if width == 0 || height == 0 {
        return Err(OfficeCoreError::Invalid("the image has no width or height".into()));
    }
    Ok((format, ImageInfo { extension, content_type, width, height }))
}

type Sniffed = (ImageFormat, &'static str, &'static str, (u64, u64));

fn sniff(data: &[u8]) -> Option<Sniffed> {
    let pixels = |w: u32, h: u32| (u64::from(w) * EMU_PER_PIXEL, u64::from(h) * EMU_PER_PIXEL);
    let le16 = |at: usize| Some(u16::from_le_bytes(data.get(at..at + 2)?.try_into().ok()?));
    let le32 = |at: usize| Some(u32::from_le_bytes(data.get(at..at + 4)?.try_into().ok()?));
    let be32 = |at: usize| Some(u32::from_be_bytes(data.get(at..at + 4)?.try_into().ok()?));

    if data.starts_with(b"\x89PNG\r\n\x1a\n") {
        Some((ImageFormat::Png, "png", "image/png", pixels(be32(16)?, be32(20)?)))
    } else if data.starts_with(b"\xff\xd8\xff") {
        let (w, h) = jpeg_size(data)?;
        Some((ImageFormat::Jpeg, "jpeg", "image/jpeg", pixels(w, h)))
    } else if data.starts_with(b"GIF8") {
        let size = pixels(le16(6)?.into(), le16(8)?.into());
        Some((ImageFormat::Gif, "gif", "image/gif", size))
    } else if data.starts_with(b"BM") {
        // Height is negative for a top-down bitmap.
        let (w, h) = (le32(18)? as i32, le32(22)? as i32);
        Some((ImageFormat::Bmp, "bmp", "image/bmp", pixels(w.unsigned_abs(), h.unsigned_abs())))
    } else if data.starts_with(b"II*\0") || data.starts_with(b"MM\0*") {
        let (w, h) = tiff_size(data)?;
        Some((ImageFormat::Tiff, "tiff", "image/tiff", pixels(w, h)))
    } else if data.starts_with(&[1, 0, 0, 0]) && data.get(40..44) == Some(b" EMF") {
        // The frame rectangle, in hundredths of a millimetre (360 EMU).
        let edge = |at| le32(at).map(|v| i64::from(v as i32));
        let (w, h) = (edge(32)? - edge(24)?, edge(36)? - edge(28)?);
        let size = (w.unsigned_abs() * 360, h.unsigned_abs() * 360);
        Some((ImageFormat::Emf, "emf", "image/x-emf", size))
    } else if data.starts_with(&[0xd7, 0xcd, 0xc6, 0x9a]) {
        let edge = |at| le16(at).map(|v| i64::from(v as i16));
        let per_inch = u64::from(le16(14)?.max(1));
        let (w, h) = (edge(10)? - edge(6)?, edge(12)? - edge(8)?);
        let scale = |v: i64| v.unsigned_abs() * EMU_PER_INCH / per_inch;
        Some((ImageFormat::Wmf, "wmf", "image/x-wmf", (scale(w), scale(h))))
    } else {
        None
    }
}

fn jpeg_size(data: &[u8]) -> Option<(u32, u32)> {
    let mut at = 2;
    loop {
        if *data.get(at)? != 0xff {
            return None;
        }
        let marker = *data.get(at + 1)?;
        match marker {
            0xff => at += 1,
            0x01 | 0xd0..=0xd8 => at += 2,
            // Start-of-frame markers; C4, C8 and CC are other segments.
            0xc0..=0xcf if !matches!(marker, 0xc4 | 0xc8 | 0xcc) => {
                let field = |i: usize| {
                    Some(u32::from(u16::from_be_bytes(data.get(i..i + 2)?.try_into().ok()?)))
                };
                return Some((field(at + 7)?, field(at + 5)?));
            }
            _ => {
                let length = u16::from_be_bytes(data.get(at + 2..at + 4)?.try_into().ok()?);
                at += 2 + usize::from(length.max(2));
            }
        }
    }
}

fn tiff_size(data: &[u8]) -> Option<(u32, u32)> {
    let little = data[0] == b'I';
    let u16_at = |at: usize| {
        let bytes = data.get(at..at.checked_add(2)?)?.try_into().ok()?;
        Some(if little { u16::from_le_bytes(bytes) } else { u16::from_be_bytes(bytes) })
    };
    let u32_at = |at: usize| {
        let bytes = data.get(at..at.checked_add(4)?)?.try_into().ok()?;
        Some(if little { u32::from_le_bytes(bytes) } else { u32::from_be_bytes(bytes) })
    };
    let directory = u32_at(4)? as usize;
    let (mut width, mut height) = (None, None);
    for i in 0..usize::from(u16_at(directory)?) {
        let entry = directory + 2 + i * 12;
        // Type 3 is a 16-bit value; the other size type, 4, is 32-bit.
        let value =
            if u16_at(entry + 2)? == 3 { u16_at(entry + 8)?.into() } else { u32_at(entry + 8)? };
        match u16_at(entry)? {
            256 => width = Some(value),
            257 => height = Some(value),
            _ => {}
        }
    }
    Some((width?, height?))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn size(data: &[u8], format: ImageFormat) -> (u64, u64) {
        let info = inspect(data, &format).unwrap();
        (info.width / EMU_PER_PIXEL, info.height / EMU_PER_PIXEL)
    }

    #[test]
    fn reads_dimensions_from_each_header() {
        let mut png = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR".to_vec();
        png.extend([0, 0, 0, 30, 0, 0, 0, 20]);
        assert_eq!(size(&png, ImageFormat::Png), (30, 20));

        let jpeg = [
            0xff, 0xd8, 0xff, 0xe0, 0, 4, 1, 2, // an APP0 segment to skip
            0xff, 0xc2, 0, 11, 8, 0, 20, 0, 30, // progressive frame header
        ];
        assert_eq!(size(&jpeg, ImageFormat::Jpeg), (30, 20));

        assert_eq!(size(b"GIF89a\x1e\0\x14\0", ImageFormat::Gif), (30, 20));

        let mut bmp = b"BM".to_vec();
        bmp.resize(18, 0);
        bmp.extend(30i32.to_le_bytes());
        bmp.extend((-20i32).to_le_bytes());
        assert_eq!(size(&bmp, ImageFormat::Bmp), (30, 20));

        let mut tiff = b"MM\0*\0\0\0\x08\0\x02".to_vec();
        tiff.extend([1, 0, 0, 3, 0, 0, 0, 1, 0, 30, 0, 0]);
        tiff.extend([1, 1, 0, 4, 0, 0, 0, 1, 0, 0, 0, 20]);
        assert_eq!(size(&tiff, ImageFormat::Tiff), (30, 20));
    }

    #[test]
    fn rejects_mislabelled_and_truncated_images() {
        assert!(inspect(b"GIF89a\x1e\0\x14\0", &ImageFormat::Png).is_err());
        assert!(inspect(b"\x89PNG\r\n\x1a\n", &ImageFormat::Png).is_err());
        assert!(inspect(b"\xff\xd8\xff", &ImageFormat::Jpeg).is_err());
        assert!(inspect(b"", &ImageFormat::Png).is_err());
    }

    #[test]
    fn scales_down_but_never_up() {
        let info = ImageInfo { extension: "png", content_type: "", width: 400, height: 100 };
        assert_eq!(info.fit_width(200), (200, 50));
        assert_eq!(info.fit_width(1000), (400, 100));
    }
}
