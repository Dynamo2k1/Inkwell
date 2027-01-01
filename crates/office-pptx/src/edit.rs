//! Editing a deck with a list of operations.

use crate::deck::Deck;
use crate::markup::{self, A, P, Size};
use crate::view::{body_text, notes_text, shape_id, shapes, table};
use office_core::edit::{Change, EditReport, SaveOptions, run};
use office_core::error::{OfficeCoreError, Result};
use office_core::image::{self, emu};
use office_core::xml::{self, Element, Tree, escape};
use schemars::JsonSchema;
use serde::Deserialize;
use std::collections::HashMap;
use std::path::Path;
use std::rc::Rc;

/// One change to a deck. Slides and shapes are given by the ids that
/// pptx_read shows, which are not the slide numbers.
#[derive(Debug, Clone, Deserialize, JsonSchema)]
#[serde(tag = "op", rename_all = "snake_case", deny_unknown_fields)]
pub enum Operation {
    /// Replace every occurrence of a text on the slides and in the notes.
    /// Case-sensitive. The formatting stays as it is.
    ReplaceText { find: String, replace: String },
    /// Replace all the text of one shape. It keeps its formatting.
    SetText {
        /// The slide's id.
        slide: u32,
        /// The shape's id.
        shape: u32,
        /// Each line becomes a paragraph, or bullet.
        text: String,
    },
    /// Replace all the text of one table cell.
    SetCell {
        /// The slide's id.
        slide: u32,
        /// The table's id.
        shape: u32,
        /// Counted from 1.
        row: usize,
        /// Counted from 1.
        column: usize,
        text: String,
    },
    /// Add a slide in the deck's own style.
    AddSlide {
        #[serde(default)]
        title: Option<String>,
        #[serde(default)]
        bullets: Vec<String>,
        /// Speaker notes.
        #[serde(default)]
        notes: Option<String>,
        /// The name of one of the deck's layouts. Chosen to fit if left out.
        #[serde(default)]
        layout: Option<String>,
        /// The id of the slide to put it after. At the end if left out.
        #[serde(default)]
        after: Option<u32>,
    },
    /// Replace the speaker notes of a slide.
    SetNotes {
        /// The slide's id. If left out, the slide that an earlier add_slide
        /// in this list added.
        #[serde(default)]
        slide: Option<u32>,
        text: String,
    },
    /// Put a table on a slide, across its width unless a place is given.
    InsertTable {
        /// The slide's id. If left out, the slide that an earlier add_slide
        /// in this list added.
        #[serde(default)]
        slide: Option<u32>,
        rows: Vec<Vec<String>>,
        /// From the left edge of the slide.
        #[serde(default)]
        x_inches: Option<f64>,
        /// From the top of the slide.
        #[serde(default)]
        y_inches: Option<f64>,
        #[serde(default)]
        width_inches: Option<f64>,
    },
    /// Put an image on a slide, in the middle unless a place is given. Give
    /// a path or base64.
    InsertImage {
        /// The slide's id. If left out, the slide that an earlier add_slide
        /// in this list added.
        #[serde(default)]
        slide: Option<u32>,
        #[serde(default)]
        path: Option<String>,
        #[serde(default)]
        base64: Option<String>,
        /// A description for people who can't see the image.
        #[serde(default)]
        alt_text: Option<String>,
        /// From the left edge of the slide.
        #[serde(default)]
        x_inches: Option<f64>,
        /// From the top of the slide.
        #[serde(default)]
        y_inches: Option<f64>,
        /// The height follows from it. If left out, the image gets its
        /// natural size, or as much of it as fits.
        #[serde(default)]
        width_inches: Option<f64>,
    },
}

impl Operation {
    /// The file this operation reads, if any.
    pub fn file(&mut self) -> Option<&mut String> {
        match self {
            Self::InsertImage { path, .. } => path.as_mut(),
            _ => None,
        }
    }

    fn name(&self) -> &'static str {
        match self {
            Self::ReplaceText { .. } => "replace_text",
            Self::SetText { .. } => "set_text",
            Self::SetCell { .. } => "set_cell",
            Self::AddSlide { .. } => "add_slide",
            Self::SetNotes { .. } => "set_notes",
            Self::InsertTable { .. } => "insert_table",
            Self::InsertImage { .. } => "insert_image",
        }
    }
}

fn invalid<T>(message: impl Into<String>) -> Result<T> {
    Err(OfficeCoreError::Invalid(message.into()))
}

/// The slides an edit can refer to.
struct Slides {
    parts: HashMap<u32, Rc<str>>,
    added: Option<u32>,
}

impl Slides {
    fn find(&self, id: Option<u32>) -> Result<(u32, Rc<str>)> {
        let Some(id) = id.or(self.added) else {
            return invalid("say which slide, or add one with add_slide first");
        };
        match self.parts.get(&id) {
            Some(part) => Ok((id, part.clone())),
            None => invalid(format!(
                "there is no slide with id {id}; use the ids from pptx_read, not slide numbers"
            )),
        }
    }
}

fn at(slide: u32, shape: u32) -> String {
    format!("slide {slide}, shape {shape}")
}

/// Carries out `operations` in order, and saves the result if all succeed.
pub fn edit(
    path: impl AsRef<Path>,
    operations: &[Operation],
    options: &SaveOptions,
) -> Result<EditReport> {
    let mut deck = Deck::open(path)?;
    deck.package.check_revision(options.expected_revision.as_deref())?;
    let parts = deck.slides()?.into_iter().map(|slide| (slide.id, slide.part)).collect();
    let mut slides = Slides { parts, added: None };
    let size = deck.slide_size()?;
    let mut notes = Vec::new();

    let changes = run(operations, Operation::name, |operation| {
        let change = Change::new(operation.name());
        Ok(match operation {
            Operation::ReplaceText { find, replace } => {
                let report = deck.replace(find, replace)?;
                let replacements = Some(report.replacements);
                Change { replacements, skipped: report.skipped, ..change }
            }
            Operation::SetText { slide, shape, text } => {
                let (_, part) = slides.find(Some(*slide))?;
                let before = deck.set_text(&part, *shape, None, text)?;
                change.at(at(*slide, *shape)).from_to(&before, text)
            }
            Operation::SetCell { slide, shape, row, column, text } => {
                let (_, part) = slides.find(Some(*slide))?;
                let before = deck.set_text(&part, *shape, Some((*row, *column)), text)?;
                change.at(at(*slide, *shape)).from_to(&before, text)
            }
            Operation::AddSlide { title, bullets, notes, layout, after } => {
                let after = after.map(|id| slides.find(Some(id))).transpose()?.map(|(id, _)| id);
                let (part, id) =
                    deck.add_text_slide(title.as_deref(), bullets, layout.as_deref(), after)?;
                if let Some(notes) = notes {
                    deck.set_notes(&part, notes)?;
                }
                slides.parts.insert(id, part.into());
                slides.added = Some(id);
                change.at(format!("slide {id}"))
            }
            Operation::SetNotes { slide, text } => {
                let (id, part) = slides.find(*slide)?;
                let before = match deck.package.related(&part, "notesSlide")? {
                    Some(notes) => notes_text(&deck.package.text(&notes)?)?,
                    None => String::new(),
                };
                deck.set_notes(&part, text)?;
                change.at(format!("slide {id}")).from_to(&before, text)
            }
            Operation::InsertTable { slide, rows, x_inches, y_inches, width_inches } => {
                let (id, part) = slides.find(*slide)?;
                let margin = size.0 / 12;
                let x = position(*x_inches, "x_inches")?.unwrap_or(margin);
                let y = position(*y_inches, "y_inches")?.unwrap_or(size.1 / 4);
                let width = match width_inches {
                    Some(inches) => emu(*inches, 0.01, "width_inches")?,
                    None => size.0.saturating_sub(x + margin).max(size.0 / 4),
                };
                let shape =
                    deck.add_shape(&part, |id| markup::table(id, rows, (x, y), width))?;
                let height = markup::ROW_HEIGHT * rows.len() as u64;
                notes.extend(past_edge(at(id, shape), (x + width, y + height), size));
                change.at(at(id, shape))
            }
            Operation::InsertImage {
                slide,
                path,
                base64,
                alt_text,
                x_inches,
                y_inches,
                width_inches,
            } => {
                let (id, part) = slides.find(*slide)?;
                let data = image::load(path.as_deref(), base64.as_deref())?;
                let info = image::identify(&data)?;
                // Below the title, with a margin around it.
                let area = (size.0 - size.0 / 6, size.1 * 5 / 8);
                let (width, height) = match width_inches {
                    Some(inches) => {
                        let info = info.at_width(*inches)?;
                        (info.width, info.height)
                    }
                    None => fit((info.width, info.height), area),
                };
                let centred = |area: u64, length: u64| area.saturating_sub(length) / 2;
                let x = position(*x_inches, "x_inches")?.unwrap_or(centred(size.0, width));
                let y = position(*y_inches, "y_inches")?
                    .unwrap_or(size.1 / 4 + centred(area.1, height));
                let alt = alt_text.as_deref().unwrap_or_default();
                let place = (x as i64, y as i64);
                let shape = deck.add_image(&part, data, alt, place, (width, height))?;
                notes.extend(past_edge(at(id, shape), (x + width, y + height), size));
                change.at(at(id, shape))
            }
        })
    })?;

    if changes.iter().any(|change| change.skipped > 0) {
        notes.push(
            "Skipped matches run across a link, a line break or a field such as the slide \
             number. Look for a shorter text that lies on one side."
                .into(),
        );
    }
    let saved = deck.package.finish(options)?;
    Ok(EditReport { changes, saved, notes })
}

fn position(inches: Option<f64>, name: &str) -> Result<Option<u64>> {
    inches.map(|inches| emu(inches, 0.0, name)).transpose()
}

/// Scales down to fit, never up.
fn fit((width, height): Size, area: Size) -> Size {
    let scale = (area.0 as f64 / width as f64).min(area.1 as f64 / height as f64).min(1.0);
    let scaled = |length: u64| ((length as f64 * scale) as u64).max(1);
    (scaled(width), scaled(height))
}

fn past_edge(what: String, (right, bottom): Size, slide: Size) -> Option<String> {
    let inches = |emu: u64| (emu as f64 / image::EMU_PER_INCH as f64 * 100.0).round() / 100.0;
    (right > slide.0 || bottom > slide.1).then(|| {
        format!(
            "{what} reaches past the edge of the slide, which is {} by {} inches: its right edge \
             is at {} and its bottom at {} inches",
            inches(slide.0),
            inches(slide.1),
            inches(right),
            inches(bottom)
        )
    })
}

/// New text may repeat a paragraph's formatting for every line.
const MAX_TEXT: usize = 50_000_000;

impl Deck {
    /// Replaces the text of a shape, or of one of its table's cells. Returns
    /// the text it had.
    fn set_text(
        &mut self,
        slide: &str,
        shape: u32,
        cell: Option<(usize, usize)>,
        text: &str,
    ) -> Result<String> {
        let source = self.package.text(slide)?;
        let tree = Tree::parse(&source)?;
        let all = shapes(tree.root());
        let found: Vec<&Element> = all.iter().filter(|e| shape_id(**e) == Some(shape)).collect();
        let element = match found[..] {
            [element] => *element,
            [] => return invalid(format!("the slide has no shape with id {shape}")),
            _ => return invalid(format!("the slide has several shapes with id {shape}")),
        };
        let body = match (table(element), cell) {
            (Some(table), Some((row, column))) => cell_body(table, row, column)?,
            (None, Some(_)) => return invalid(format!("shape {shape} is not a table")),
            (Some(_), None) => return invalid(format!("shape {shape} is a table; use set_cell")),
            (None, None) => match element.child(P, "txBody") {
                Some(body) => body,
                None => return invalid(format!("shape {shape} can't hold text")),
            },
        };
        let edited = xml::apply(&source, set_body(body, text)?)?;
        let before = body_text(body);
        self.package.set(slide, edited);
        Ok(before)
    }
}

fn cell_body(table: Element<'_>, row: usize, column: usize) -> Result<Element<'_>> {
    let rows: Vec<Element> = table.children().filter(|e| e.is(A, "tr")).collect();
    let Some(found) = row.checked_sub(1).and_then(|at| rows.get(at)) else {
        return invalid(format!("the table has no row {row}; it has {}", rows.len()));
    };
    let cells: Vec<Element> = found.children().filter(|e| e.is(A, "tc")).collect();
    let Some(cell) = column.checked_sub(1).and_then(|at| cells.get(at)) else {
        return invalid(format!("the table has no column {column}; it has {}", cells.len()));
    };
    let covered = |name| matches!(cell.attr(name).as_deref(), Some("1" | "true"));
    if covered("hMerge") || covered("vMerge") {
        return invalid("the cell is hidden by a merged one; set the cell at its top left instead");
    }
    match cell.child(A, "txBody") {
        Some(body) => Ok(body),
        None => invalid("the cell can't hold text"),
    }
}

/// An element's markup under another name of the same type.
fn renamed(element: Element, name: &str) -> String {
    let old = element.qualified_name();
    let new = format!("{}{name}", old.strip_suffix(element.local_name()).unwrap_or_default());
    let markup = element.outer_xml();
    let rest = &markup[1 + old.len()..];
    match rest.strip_suffix('>').map(str::trim_end).and_then(|r| r.strip_suffix(old)) {
        Some(inside) if inside.ends_with("</") => format!("<{new}{inside}{new}>"),
        _ => format!("<{new}{rest}"),
    }
}

/// Puts new paragraphs in place of the old ones. Each takes the formatting
/// of the one it replaces; further ones that of the last.
fn set_body(body: Element, text: &str) -> Result<Vec<xml::Edit>> {
    let old: Vec<Element> = body.children().filter(|e| e.is(A, "p")).collect();
    for child in old.iter().flat_map(|p| p.children()) {
        let links = ["hlinkClick", "hlinkMouseOver"];
        let linked = |e: Element| {
            let properties = e.child(A, "rPr");
            properties.is_some_and(|p| links.iter().any(|name| p.child(A, name).is_some()))
        };
        let lost = if child.is(A, "fld") {
            "a field, such as the slide number"
        } else if child.is(A, "r") && linked(child) {
            "a link"
        } else if !["pPr", "r", "br", "endParaRPr"].iter().any(|name| child.is(A, name)) {
            "content other than text, such as an equation"
        } else {
            continue;
        };
        return invalid(format!(
            "the text holds {lost}, which replacing all of it would remove; change part of it \
             with replace_text"
        ));
    }
    let formats: Vec<(String, String)> = old
        .iter()
        .map(|p| {
            let properties = p.child(A, "pPr").map(|e| e.outer_xml().to_string());
            let run = p.children().filter(|e| e.is(A, "r")).find_map(|r| r.child(A, "rPr"));
            let look = run.map(|e| e.outer_xml().to_string());
            let look = look.or_else(|| p.child(A, "endParaRPr").map(|e| renamed(e, "rPr")));
            (properties.unwrap_or_default(), look.unwrap_or_default())
        })
        .collect();
    let plain = (String::new(), String::new());
    // Not `adapt`, because the copied formatting has the prefixes used here.
    let paragraph = format!("<a:p{}>", body.declarations(&[("a", A)]));
    let mut new = String::new();
    for (at, line) in text.replace("\r\n", "\n").split('\n').enumerate() {
        let (properties, look) = formats.get(at).or(formats.last()).unwrap_or(&plain);
        new += &match line {
            "" => format!("{paragraph}{properties}</a:p>"),
            line => {
                let line = escape(line);
                format!("{paragraph}{properties}<a:r>{look}<a:t>{line}</a:t></a:r></a:p>")
            }
        };
        if new.len() > MAX_TEXT {
            return invalid("the new text is too long");
        }
    }
    let mut edits: Vec<xml::Edit> = old.iter().map(|p| p.replace("")).collect();
    edits.push(body.append(new));
    Ok(edits)
}
