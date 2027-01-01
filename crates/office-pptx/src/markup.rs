//! PresentationML for the content this crate adds. Child elements are in
//! the order the schema requires; PowerPoint offers to repair the file
//! otherwise.

use office_core::error::{OfficeCoreError, Result};
use office_core::xml::escape;

pub const P: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
pub const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
pub const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/// Prefixes the markup below relies on its surroundings to declare.
pub const NAMESPACES: &[(&str, &str)] = &[("p", P), ("a", A), ("r", R)];

const HEADER: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
const EMPTY_GROUP: &str = r#"<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>"#;
/// PowerPoint's default table style, "Medium Style 2 - Accent 1". It is
/// built in, and takes its colours from the deck's theme.
const TABLE_STYLE: &str = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
pub const ROW_HEIGHT: u64 = 370_840;

pub type Size = (u64, u64);

/// A slide-like part: `root` is `sld`, `notes` or `notesMaster`.
fn page(root: &str, shapes: &str, after: &str) -> String {
    format!(
        r#"{HEADER}<p:{root} xmlns:a="{A}" xmlns:r="{R}" xmlns:p="{P}"><p:cSld><p:spTree>{EMPTY_GROUP}{shapes}</p:spTree></p:cSld>{after}</p:{root}>"#
    )
}

const MASTER_COLORS: &str = "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";

pub fn slide(shapes: &str) -> String {
    page("sld", shapes, MASTER_COLORS)
}

/// One paragraph per line of `text`.
pub fn paragraphs(text: &str) -> String {
    let paragraph = |line: &str| {
        let line = line.trim_end_matches('\r');
        if line.is_empty() {
            "<a:p/>".to_string()
        } else {
            format!("<a:p><a:r><a:rPr/><a:t>{}</a:t></a:r></a:p>", escape(line))
        }
    };
    text.split('\n').map(paragraph).collect()
}

/// A shape that takes its position and style from the layout placeholder
/// `ph`, a complete `<p:ph …/>` element.
pub fn placeholder(id: u32, name: &str, ph: &str, paragraphs: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{paragraphs}</p:txBody></p:sp>"#
    )
}

/// A free-standing text box, for decks whose layouts have no placeholder.
pub fn text_box(id: u32, (x, y): Size, (cx, cy): Size, paragraphs: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="TextBox {id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"><a:normAutofit/></a:bodyPr><a:lstStyle/>{paragraphs}</p:txBody></p:sp>"#
    )
}

pub fn picture(
    id: u32,
    relationship: &str,
    alt: &str,
    (x, y): (i64, i64),
    (cx, cy): Size,
) -> String {
    let alt = escape(alt);
    format!(
        r#"<p:pic><p:nvPicPr><p:cNvPr id="{id}" name="Picture {id}" descr="{alt}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{relationship}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#
    )
}

/// A table with its top left corner at `(x, y)`.
pub fn table(id: u32, rows: &[Vec<String>], (x, y): Size, width: u64) -> Result<String> {
    let columns = rows.iter().map(Vec::len).max().unwrap_or(0);
    if columns == 0 {
        return Err(OfficeCoreError::Invalid("the table has no cells".into()));
    }
    let column_width = width / columns as u64;
    let grid = format!(r#"<a:gridCol w="{column_width}"/>"#).repeat(columns);
    let mut body = String::new();
    for row in rows {
        body += &format!(r#"<a:tr h="{ROW_HEIGHT}">"#);
        for column in 0..columns {
            let text = paragraphs(row.get(column).map_or("", String::as_str));
            body += &format!(
                "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>{text}</a:txBody><a:tcPr/></a:tc>"
            );
        }
        body += "</a:tr>";
    }
    Ok(format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id}" name="Table {id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{}" cy="{}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{TABLE_STYLE}</a:tableStyleId></a:tblPr><a:tblGrid>{grid}</a:tblGrid>{body}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#,
        column_width * columns as u64,
        ROW_HEIGHT * rows.len() as u64,
    ))
}

const NOTES_IMAGE_PH: &str = r#"<p:ph type="sldImg"/>"#;
pub const NOTES_BODY_PH: &str = r#"<p:ph type="body" idx="1"/>"#;

fn notes_image(geometry: &str, ph: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr>{geometry}</p:spPr></p:sp>"#
    )
}

pub fn notes_slide(text: &str) -> String {
    let body = placeholder(3, "Notes Placeholder 2", NOTES_BODY_PH, &paragraphs(text));
    page("notes", &(notes_image("", NOTES_IMAGE_PH) + &body), MASTER_COLORS)
}

/// A notes page with the slide above the text. `page_size` is the
/// presentation's `notesSz`, `slide` its `sldSz`.
pub fn notes_master((width, height): Size, slide: Size) -> String {
    let margin = width / 10;
    let text_width = width - 2 * margin;
    // Fit the slide's shape into the top 45% of the page.
    let (max_width, max_height) = (text_width, height * 9 / 20 - margin);
    let image_height = (max_width * slide.1 / slide.0.max(1)).min(max_height);
    let image_width = image_height * slide.0 / slide.1.max(1);
    let geometry = |x: u64, y: u64, cx: u64, cy: u64| {
        format!(
            r#"<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#
        )
    };
    let image_geometry = geometry((width - image_width) / 2, margin, image_width, image_height)
        + r#"<a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln>"#;
    let image = notes_image(&image_geometry, r#"<p:ph type="sldImg" idx="2"/>"#);
    let body = placeholder(
        3,
        "Notes Placeholder 2",
        r#"<p:ph type="body" sz="quarter" idx="3"/>"#,
        "<a:p><a:pPr lvl=\"0\"/><a:r><a:rPr/><a:t>Click to edit Master text styles</a:t></a:r></a:p>",
    )
    .replace("<p:spPr/>", &format!("<p:spPr>{}</p:spPr>", geometry(margin, height / 2, text_width, height * 2 / 5)));
    page(
        "notesMaster",
        &(image + &body),
        r#"<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:notesStyle><a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle>"#,
    )
}
