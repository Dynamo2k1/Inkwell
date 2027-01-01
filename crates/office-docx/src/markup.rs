//! WordprocessingML for the content this crate adds. Child elements are in
//! the order the schema requires; Word reports a file as damaged otherwise.

use crate::RunSpec;
use office_core::error::{OfficeCoreError, Result};
use office_core::xml::escape;

pub const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
pub const WP: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";

/// Prefixes the markup below relies on the document to declare.
pub const NAMESPACES: &[(&str, &str)] = &[("w", W), ("wp", WP), ("r", R)];

pub const EMU_PER_TWIP: u64 = 635;

/// `style` is the id of a paragraph style.
pub fn paragraph(
    runs: &[RunSpec],
    alignment: Option<&str>,
    style: Option<&str>,
) -> Result<String> {
    let alignment = match alignment {
        None => "",
        Some("left") => r#"<w:jc w:val="left"/>"#,
        Some("center") => r#"<w:jc w:val="center"/>"#,
        Some("right") => r#"<w:jc w:val="right"/>"#,
        Some("justify") => r#"<w:jc w:val="both"/>"#,
        Some(other) => {
            return Err(OfficeCoreError::Invalid(format!(
                "unknown alignment {other:?} (use left, center, right or justify)"
            )));
        }
    };
    let runs = runs.iter().map(run).collect::<Result<String>>()?;
    let style = style.map(|id| format!(r#"<w:pStyle w:val="{}"/>"#, escape(id)));
    let mut properties = style.unwrap_or_default() + alignment;
    if !properties.is_empty() {
        properties = format!("<w:pPr>{properties}</w:pPr>");
    }
    Ok(format!("<w:p>{properties}{runs}</w:p>"))
}

fn run(spec: &RunSpec) -> Result<String> {
    let mut properties = String::new();
    if let Some(font) = &spec.font_name {
        let font = escape(font);
        properties += &format!(r#"<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/>"#);
    }
    if spec.bold {
        properties += "<w:b/>";
    }
    if spec.italic {
        properties += "<w:i/>";
    }
    if let Some(color) = &spec.color_hex {
        let hex = color.trim_start_matches('#');
        if hex.len() != 6 || !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
            return Err(OfficeCoreError::Invalid(format!(
                "{color:?} is not a colour (use six hex digits, such as FF0000)"
            )));
        }
        properties += &format!(r#"<w:color w:val="{}"/>"#, hex.to_ascii_uppercase());
    }
    if let Some(points) = spec.font_size_pt {
        // The range Word itself accepts. Sizes are stored in half-points.
        if !(1.0..=1638.0).contains(&points) {
            return Err(OfficeCoreError::Invalid(format!(
                "font size {points} is out of range (1 to 1638 points)"
            )));
        }
        let half_points = (points * 2.0).round();
        properties += &format!(r#"<w:sz w:val="{half_points}"/><w:szCs w:val="{half_points}"/>"#);
    }
    if spec.underline {
        properties += r#"<w:u w:val="single"/>"#;
    }
    if !properties.is_empty() {
        properties = format!("<w:rPr>{properties}</w:rPr>");
    }
    Ok(format!("<w:r>{properties}{}</w:r>", text(&spec.text)))
}

/// Run content for `text`, with line breaks and tabs as Word stores them.
pub fn text(text: &str) -> String {
    let mut out = String::new();
    for (i, line) in text.replace("\r\n", "\n").split('\n').enumerate() {
        if i > 0 {
            out += "<w:br/>";
        }
        for (j, piece) in line.split('\t').enumerate() {
            if j > 0 {
                out += "<w:tab/>";
            }
            if !piece.is_empty() {
                out += &format!(r#"<w:t xml:space="preserve">{}</w:t>"#, escape(piece));
            }
        }
    }
    out
}

/// A full-width grid. `styled` says the document has the Table Grid style;
/// without it the borders are spelled out.
pub fn table(rows: &[Vec<String>], styled: bool, width: u64) -> Result<String> {
    let columns = rows.iter().map(Vec::len).max().unwrap_or(0);
    if columns == 0 {
        return Err(OfficeCoreError::Invalid("the table has no cells".into()));
    }
    let column_width = width / columns as u64;
    let style = if styled { r#"<w:tblStyle w:val="TableGrid"/>"# } else { "" };
    let borders = if styled {
        String::new()
    } else {
        let edges = ["top", "left", "bottom", "right", "insideH", "insideV"];
        let edges = edges.map(|edge| {
            format!(r#"<w:{edge} w:val="single" w:sz="4" w:space="0" w:color="auto"/>"#)
        });
        format!("<w:tblBorders>{}</w:tblBorders>", edges.concat())
    };
    let grid = format!(r#"<w:gridCol w:w="{column_width}"/>"#).repeat(columns);
    let mut body = String::new();
    for row in rows {
        body += "<w:tr>";
        for column in 0..columns {
            let content = row.get(column).map_or("", String::as_str);
            let content = if content.is_empty() {
                String::new()
            } else {
                format!("<w:r>{}</w:r>", text(content))
            };
            body += &format!(
                r#"<w:tc><w:tcPr><w:tcW w:w="{column_width}" w:type="dxa"/></w:tcPr><w:p>{content}</w:p></w:tc>"#
            );
        }
        body += "</w:tr>";
    }
    Ok(format!(
        r#"<w:tbl><w:tblPr>{style}<w:tblW w:w="{}" w:type="dxa"/>{borders}</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{body}</w:tbl>"#,
        column_width * columns as u64
    ))
}

/// A paragraph holding one inline image. `size` is in EMU.
pub fn image(relationship: &str, id: u32, (cx, cy): (u64, u64), alt: &str) -> String {
    let alt = escape(alt);
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{id}" name="Picture {id}" descr="{alt}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="{A}" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="{A}"><a:graphicData uri="{PIC}"><pic:pic xmlns:pic="{PIC}"><pic:nvPicPr><pic:cNvPr id="{id}" name="Picture {id}" descr="{alt}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{relationship}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    )
}
