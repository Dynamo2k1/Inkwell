//! Read/create/edit surface for `.pptx`.
//!
//! Reading and creating go through `office_oxide`. Edits patch the
//! original package instead (see [`office_core::package`]): new slides use
//! the deck's own layouts, and other slides are never rewritten.

mod deck;
mod markup;
mod replace;

use deck::Deck;
use office_core::error::{OfficeCoreError, Result};
use office_core::opc::{CreateSession, ReadHandle};
use office_core::text::Budget;
pub use office_core::text::ReplaceReport;
use office_oxide::ir::DocumentIR;
use office_oxide::pptx::write::PptxWriter;
use std::path::Path;

pub struct PptxRead {
    pub ir: DocumentIR,
    pub plain_text: String,
    pub markdown: String,
}

pub fn read(path: impl AsRef<Path>) -> Result<PptxRead> {
    let handle = ReadHandle::open(path)?;
    Ok(PptxRead { plain_text: handle.plain_text(), markdown: handle.to_markdown(), ir: handle.to_ir() })
}

/// One slide's content for `create`.
#[derive(Debug, Clone, Default)]
pub struct SlideSpec {
    pub title: Option<String>,
    pub bullets: Vec<String>,
    pub notes: Option<String>,
}

/// Creates a brand-new `.pptx`, one slide per `SlideSpec`, failing if
/// `dest` already exists.
pub fn create(dest: impl AsRef<Path>, slides: Vec<SlideSpec>) -> Result<()> {
    let mut writer = PptxWriter::new();
    for spec in slides {
        apply_slide_spec(&mut writer, spec);
    }
    let session = CreateSession::new(writer);
    session.save(dest, |w, path| Ok(w.save(path)?))
}

fn apply_slide_spec(writer: &mut PptxWriter, spec: SlideSpec) {
    let slide = writer.add_slide();
    if let Some(title) = &spec.title {
        slide.set_title(title);
    }
    if !spec.bullets.is_empty() {
        let refs: Vec<&str> = spec.bullets.iter().map(String::as_str).collect();
        slide.add_bullet_list(&refs);
    }
    if let Some(notes) = &spec.notes {
        slide.set_notes(notes);
    }
}

/// Appends a slide to `source`, saving the result to the new file `dest`.
/// The slide uses the deck's own layout, so it matches the slides around it.
pub fn add_slide(source: impl AsRef<Path>, dest: impl AsRef<Path>, spec: SlideSpec) -> Result<()> {
    let mut deck = Deck::open(source)?;
    let slide = deck.add_text_slide(spec.title.as_deref(), &spec.bullets)?;
    if let Some(notes) = &spec.notes {
        deck.set_notes(&slide, notes)?;
    }
    deck.package.save_new(dest)
}

/// Appends a slide holding a table to `source`, saving to the new file
/// `dest`. Short rows are padded with empty cells.
pub fn insert_table(
    source: impl AsRef<Path>,
    dest: impl AsRef<Path>,
    rows: Vec<Vec<String>>,
) -> Result<()> {
    let mut deck = Deck::open(source)?;
    let table = markup::table(&rows, deck.slide_size()?)?;
    deck.add_blank_slide(&table)?;
    deck.package.save_new(dest)
}

/// Appends a slide holding an image to `source`, at position `(x, y)` with
/// size `(cx, cy)`, all in EMU (914400 per inch). Saves to the new file
/// `dest`.
#[allow(clippy::too_many_arguments)]
pub fn insert_image(
    source: impl AsRef<Path>,
    dest: impl AsRef<Path>,
    image_bytes: Vec<u8>,
    format: office_oxide::ir::ImageFormat,
    x: i64,
    y: i64,
    cx: u64,
    cy: u64,
) -> Result<()> {
    let info = office_core::image::inspect(&image_bytes, &format)?;
    let mut deck = Deck::open(source)?;
    let part = deck.package.unused_name("ppt/media/image", &format!(".{}", info.extension));
    deck.package.declare_extension(info.extension, info.content_type)?;
    deck.package.set(&part, image_bytes);
    let slide = deck.add_blank_slide("")?;
    let relationship = deck.package.relate(&slide, "image", &part)?;
    deck.add_shape(&slide, |id| markup::picture(id, &relationship, (x, y), (cx, cy)))?;
    deck.package.save_new(dest)
}

/// Sets the speaker notes of the slide at `slide_index` (0-based), saving
/// to the new file `dest`. Existing notes on that slide are replaced.
pub fn set_notes(
    source: impl AsRef<Path>,
    dest: impl AsRef<Path>,
    slide_index: usize,
    notes: &str,
) -> Result<()> {
    let mut deck = Deck::open(source)?;
    let slide = deck.slide(slide_index)?;
    deck.set_notes(&slide, notes)?;
    deck.package.save_new(dest)
}

/// Replaces text on the slides and in the speaker notes of an existing
/// `.pptx`, in place. Finds text that is split into several runs, and gives
/// the replacement the formatting its match started with. Matching is
/// case-sensitive. Without a match the file isn't written at all.
///
/// Text in charts, SmartArt, layouts and masters is not searched.
pub fn replace_text(path: impl AsRef<Path>, find: &str, replace: &str) -> Result<ReplaceReport> {
    if find.is_empty() {
        return Err(OfficeCoreError::Invalid("the text to find is empty".into()));
    }
    let mut deck = Deck::open(path)?;
    let budget = Budget::default();
    let mut total = ReplaceReport::default();
    let mut changed = false;
    for part in deck.slides_and_notes()? {
        let (report, edited) = replace::replace(&deck.package.text(&part)?, find, replace, &budget)?;
        total.replacements += report.replacements;
        total.skipped += report.skipped;
        if let Some(edited) = edited {
            deck.package.set(&part, edited);
            changed = true;
        }
    }
    if changed {
        deck.package.save()?;
    }
    Ok(total)
}
