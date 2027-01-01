//! Read/create/edit surface for `.pptx`.
//!
//! Reading and creating go through `office_oxide`. Edits patch the
//! original package instead (see [`office_core::package`]): new slides use
//! the deck's own layouts, and other slides are never rewritten.

mod deck;
mod edit;
mod markup;
mod replace;
mod view;

use deck::Deck;
pub use edit::{Operation, edit};
pub use view::{View, ViewOptions, view};
use office_core::error::Result;
use office_core::opc::{CreateSession, ReadHandle};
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
    let (slide, _) = deck.add_text_slide(spec.title.as_deref(), &spec.bullets, None, None)?;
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
    let (width, height) = deck.slide_size()?;
    let margin = width / 12;
    let table = markup::table(2, &rows, (margin, height / 8), width - 2 * margin)?;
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
    office_core::image::inspect(&image_bytes, &format)?;
    let mut deck = Deck::open(source)?;
    let slide = deck.add_blank_slide("")?;
    deck.add_image(&slide, image_bytes, "", (x, y), (cx, cy))?;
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
    let mut deck = Deck::open(path)?;
    let report = deck.replace(find, replace)?;
    deck.package.save()?;
    Ok(report)
}
