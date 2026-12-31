//! Read/write/edit surface for `.docx`.
//!
//! Reading and creating go through `office_oxide`. Edits patch the
//! original package instead (see [`office_core::package`]), so nothing
//! else in the document can be lost.

mod document;
mod markup;
mod replace;

use document::Document;
use office_core::error::{OfficeCoreError, Result};
use office_core::opc::{CreateSession, ReadHandle};
use office_oxide::docx::write::{DocxWriter, Run};
use office_oxide::ir::DocumentIR;
use std::path::Path;

/// Reads a `.docx` file and returns its structured IR (paragraphs,
/// headings, tables, images, lists, ...) plus plain-text/Markdown views.
/// This is the single read entry point — `office-mcp`'s `docx_read` tool
/// serializes the IR directly rather than re-shaping it, so nothing it
/// contains is silently dropped on the way out.
pub struct DocxRead {
    pub ir: DocumentIR,
    pub plain_text: String,
    pub markdown: String,
}

pub fn read(path: impl AsRef<Path>) -> Result<DocxRead> {
    let handle = ReadHandle::open(path)?;
    Ok(DocxRead {
        plain_text: handle.plain_text(),
        markdown: handle.to_markdown(),
        ir: handle.to_ir(),
    })
}

/// A single text run for `create`/`append_paragraph`, mirroring
/// `office_oxide::docx::write::Run`'s builder surface without exposing
/// the type itself in this crate's public signatures.
#[derive(Debug, Clone, Default)]
pub struct RunSpec {
    pub text: String,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub color_hex: Option<String>,
    pub font_size_pt: Option<f64>,
    pub font_name: Option<String>,
}

impl RunSpec {
    pub fn plain(text: impl Into<String>) -> Self {
        Self { text: text.into(), ..Default::default() }
    }

    fn into_oxide_run(self) -> Run {
        let mut r = Run::new(self.text);
        if self.bold {
            r = r.bold();
        }
        if self.italic {
            r = r.italic();
        }
        if self.underline {
            r = r.underline();
        }
        if let Some(c) = self.color_hex {
            r = r.color(c);
        }
        if let Some(sz) = self.font_size_pt {
            r = r.font_size(sz);
        }
        if let Some(name) = self.font_name {
            r = r.font(name);
        }
        r
    }
}

/// Creates a brand-new `.docx` at `dest`, failing if it already exists
/// (the office-docs-mcp convention this workspace keeps). `paragraphs`
/// is the document body, one entry per paragraph; an empty-run paragraph
/// is a plain `add_paragraph`, a single plain run is still routed through
/// `add_rich_paragraph` so formatting on later edits is uniform.
pub fn create(dest: impl AsRef<Path>, paragraphs: Vec<Vec<RunSpec>>) -> Result<()> {
    let mut writer = DocxWriter::new();
    for runs in paragraphs {
        let oxide_runs: Vec<Run> = runs.into_iter().map(RunSpec::into_oxide_run).collect();
        writer.add_rich_paragraph(&oxide_runs);
    }
    let session = CreateSession::new(writer);
    session.save(dest, |w, path| Ok(w.save(path)?))
}

/// Appends a paragraph to the end of `source`, saving the result to the
/// new file `dest`. Everything already in the document is left as it was.
pub fn append_paragraph(
    source: impl AsRef<Path>,
    dest: impl AsRef<Path>,
    runs: Vec<RunSpec>,
    alignment: Option<&str>,
) -> Result<()> {
    let mut document = Document::open(source)?;
    document.append(&markup::paragraph(&runs, alignment)?)?;
    document.package.save_new(dest)
}

/// What [`replace_text`] did.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct ReplaceReport {
    pub replacements: usize,
    /// Matches left alone because they cross a link, tracked change, field,
    /// tab or line break, or because Word fills in that text from elsewhere.
    pub skipped: usize,
}

/// Replaces text in the body, headers, footers and notes of an existing
/// `.docx`, in place. Finds text that Word has split into several runs, and
/// gives the replacement the formatting its match started with. Matching is
/// case-sensitive. Without a match the file isn't written at all.
pub fn replace_text(path: impl AsRef<Path>, find: &str, replace: &str) -> Result<ReplaceReport> {
    if find.is_empty() {
        return Err(OfficeCoreError::Invalid("the text to find is empty".into()));
    }
    let mut document = Document::open(path)?;
    let mut total = ReplaceReport::default();
    let mut changed = false;
    for part in document.stories(&["header", "footer", "footnotes", "endnotes"])? {
        let (report, edited) = replace::replace(&document.package.text(&part)?, find, replace)?;
        total.replacements += report.replacements;
        total.skipped += report.skipped;
        if let Some(edited) = edited {
            document.package.set(&part, edited);
            changed = true;
        }
    }
    if changed {
        document.package.save()?;
    }
    Ok(total)
}

/// Appends a table to the end of `source`, saving to the new file `dest`.
/// Short rows are padded with empty cells.
pub fn insert_table(
    source: impl AsRef<Path>,
    dest: impl AsRef<Path>,
    rows: Vec<Vec<String>>,
) -> Result<()> {
    let mut document = Document::open(source)?;
    let styled = document.has_style("TableGrid")?;
    let table = markup::table(&rows, styled, document.text_width()?)?;
    document.append(&table)?;
    document.package.save_new(dest)
}

/// Appends an image in its own paragraph at the end of `source`, saving to
/// the new file `dest`. It appears at its natural size, scaled down if it
/// is wider than the text.
pub fn insert_image(
    source: impl AsRef<Path>,
    dest: impl AsRef<Path>,
    image_bytes: Vec<u8>,
    format: office_oxide::ir::ImageFormat,
    alt_text: Option<String>,
) -> Result<()> {
    let info = office_core::image::inspect(&image_bytes, &format)?;
    let mut document = Document::open(source)?;
    let size = info.fit_width(document.text_width()? * markup::EMU_PER_TWIP);
    let id = document.next_drawing_id()?;

    let part = document.package.unused_name("word/media/image", &format!(".{}", info.extension));
    document.package.declare_extension(info.extension, info.content_type)?;
    document.package.set(&part, image_bytes);
    let relationship = document.package.relate(&document.part, "image", &part)?;

    document.append(&markup::image(&relationship, id, size, alt_text.as_deref().unwrap_or("")))?;
    document.package.save_new(dest)
}
