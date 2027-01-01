//! Editing a document with a list of operations.

use crate::RunSpec;
use crate::document::{Document, Side, body};
use crate::markup::{self, NAMESPACES, W};
use crate::places::{Places, Ticket, blocks, cells, is_bound, names, rows};
use crate::replace::visible_text;
use office_core::edit::{Change, EditReport, SaveOptions, run};
use office_core::error::{OfficeCoreError, Result};
use office_core::image::{self, EMU_PER_INCH};
use office_core::xml::{self, Element, Tree};
use schemars::JsonSchema;
use serde::Deserialize;
use std::path::Path;

/// One change to a document. Places are given as the ids that docx_read
/// shows; they stay valid for the whole list, whatever is added or deleted.
#[derive(Debug, Clone, Deserialize, JsonSchema)]
#[serde(tag = "op", rename_all = "snake_case", deny_unknown_fields)]
pub enum Operation {
    /// Replace every occurrence of a text, also in headers, footers and
    /// notes. Case-sensitive. The formatting stays as it is.
    ReplaceText { find: String, replace: String },
    /// Replace all the text of one paragraph. It keeps the paragraph's style
    /// and the formatting its text starts with.
    SetText {
        /// The paragraph's id.
        target: String,
        text: String,
    },
    /// Replace all the text of one table cell.
    SetCell {
        /// The table's id.
        target: String,
        /// Counted from 1.
        row: usize,
        /// Counted from 1. A merged cell counts once.
        column: usize,
        text: String,
    },
    /// Add a paragraph, at the end unless after or before is given.
    InsertParagraph {
        /// Plain text. Use runs instead to format parts of it.
        #[serde(default)]
        text: Option<String>,
        #[serde(default)]
        runs: Option<Vec<RunSpec>>,
        /// A paragraph style of the document, such as Heading 1.
        #[serde(default)]
        style: Option<String>,
        /// left, center, right or justify.
        #[serde(default)]
        alignment: Option<String>,
        /// The id of the paragraph or table to put it after.
        #[serde(default)]
        after: Option<String>,
        #[serde(default)]
        before: Option<String>,
    },
    /// Add a table as wide as the text.
    InsertTable {
        rows: Vec<Vec<String>>,
        #[serde(default)]
        after: Option<String>,
        #[serde(default)]
        before: Option<String>,
    },
    /// Add an image in a paragraph of its own. Give a path or base64.
    InsertImage {
        #[serde(default)]
        path: Option<String>,
        #[serde(default)]
        base64: Option<String>,
        /// A description for people who can't see the image.
        #[serde(default)]
        alt_text: Option<String>,
        /// Its natural width if left out, but never wider than the text.
        #[serde(default)]
        width_inches: Option<f64>,
        #[serde(default)]
        after: Option<String>,
        #[serde(default)]
        before: Option<String>,
    },
    /// Delete a paragraph or a whole table.
    Delete {
        /// The id of the paragraph or table.
        target: String,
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
            Self::InsertParagraph { .. } => "insert_paragraph",
            Self::InsertTable { .. } => "insert_table",
            Self::InsertImage { .. } => "insert_image",
            Self::Delete { .. } => "delete",
        }
    }
}

fn invalid<T>(message: impl Into<String>) -> Result<T> {
    Err(OfficeCoreError::Invalid(message.into()))
}

/// Every operation reads the document again, so the work is its size times
/// their number.
const MAX_WORK: usize = 1 << 30;

/// Carries out `operations` in order, and saves the result if all succeed.
pub fn edit(
    path: impl AsRef<Path>,
    operations: &[Operation],
    options: &SaveOptions,
) -> Result<EditReport> {
    let mut document = Document::open(path)?;
    document.package.check_revision(options.expected_revision.as_deref())?;
    let source = document.package.text(&document.part)?;
    if source.len().saturating_mul(operations.len()) > MAX_WORK {
        return invalid("these are too many operations for a document of this size; split them up");
    }
    let mut places = Places::new(names(&blocks(body(&Tree::parse(&source)?)?)));
    let mut tickets: Vec<Option<Ticket>> = Vec::new();

    let mut changes = run(operations, Operation::name, |operation| {
        let change = Change::new(operation.name());
        let (change, ticket) = match operation {
            Operation::ReplaceText { find, replace } => {
                let report = document.replace(find, replace)?;
                let replacements = Some(report.replacements);
                (Change { replacements, skipped: report.skipped, ..change }, None)
            }
            Operation::SetText { target, text } => {
                let ticket = places.find(target)?;
                let before = document.change(places.position(ticket), |block| set_text(block, text))?;
                (change.from_to(&before, text), Some(ticket))
            }
            Operation::SetCell { target, row, column, text } => {
                let ticket = places.find(target)?;
                document.change(places.position(ticket), |block| {
                    set_text(cell_paragraph(block, *row, *column)?, text)
                })?;
                (Change { after: Some(text.clone()), ..change }.shortened(), Some(ticket))
            }
            Operation::Delete { target } => {
                let ticket = places.find(target)?;
                let position = places.position(ticket);
                let before = document.change(position, delete)?;
                places.deleted(position.unwrap());
                (Change { before: Some(before), ..change.at(target) }.shortened(), None)
            }
            Operation::InsertParagraph { text, runs, style, alignment, after, before } => {
                let runs = match (text, runs) {
                    (Some(text), None) => vec![RunSpec::plain(text)],
                    (None, Some(runs)) => runs.clone(),
                    _ => return invalid("give either text or runs"),
                };
                let style = style.as_deref().map(|style| document.style_id(style)).transpose()?;
                let block = markup::paragraph(&runs, alignment.as_deref(), style.as_deref())?;
                let content: String = runs.iter().map(|run| run.text.as_str()).collect();
                let ticket = insert(&mut document, &mut places, &block, after, before)?;
                (Change { after: Some(content), ..change }.shortened(), Some(ticket))
            }
            Operation::InsertTable { rows, after, before } => {
                let block = document.table(rows)?;
                (change, Some(insert(&mut document, &mut places, &block, after, before)?))
            }
            Operation::InsertImage { path, base64, alt_text, width_inches, after, before } => {
                let width = match width_inches {
                    Some(inches) if !(0.01..=100.0).contains(inches) => {
                        return invalid("width_inches has to be between 0.01 and 100");
                    }
                    inches => inches.map(|inches| (inches * EMU_PER_INCH as f64) as u64),
                };
                let data = image::load(path.as_deref(), base64.as_deref())?;
                let block = document.image(data, alt_text.as_deref().unwrap_or_default(), width)?;
                (change, Some(insert(&mut document, &mut places, &block, after, before)?))
            }
        };
        tickets.push(ticket);
        Ok(change)
    })?;

    // Names depend on the text, so they are only final now.
    let source = document.package.text(&document.part)?;
    let names = names(&blocks(body(&Tree::parse(&source)?)?));
    for (change, ticket) in changes.iter_mut().zip(tickets) {
        if let Some(ticket) = ticket {
            change.target = places.position(ticket).map(|at| names[at].clone());
        }
    }
    let mut notes = Vec::new();
    if changes.iter().any(|change| change.skipped > 0) {
        notes.push(
            "Skipped matches run across a link, field, tracked change, tab or line break, or are \
             filled in by Word itself. Look for a shorter text that lies on one side."
                .into(),
        );
    }
    let saved = document.package.finish(options)?;
    Ok(EditReport { changes, saved, notes })
}

fn insert(
    document: &mut Document,
    places: &mut Places,
    block: &str,
    after: &Option<String>,
    before: &Option<String>,
) -> Result<Ticket> {
    let (name, side) = match (after, before) {
        (Some(_), Some(_)) => return invalid("give either after or before, not both"),
        (Some(name), None) => (Some(name), Side::After),
        (None, Some(name)) => (Some(name), Side::Before),
        (None, None) => (None, Side::After),
    };
    let next_to = match name {
        Some(name) => places.position(places.find(name)?).map(|at| (at, side)),
        None => None,
    };
    let (count, first, of_interest) = document.insert(block, next_to)?;
    Ok(places.added(first, count, of_interest))
}

impl Document {
    /// Edits the block at `position`. Returns the text it had.
    fn change(
        &mut self,
        position: Option<usize>,
        make: impl FnOnce(Element) -> Result<Vec<xml::Edit>>,
    ) -> Result<String> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let blocks = blocks(body(&tree)?);
        let Some(&block) = position.and_then(|at| blocks.get(at)) else {
            return invalid("the paragraph is gone");
        };
        let text = if block.is(W, "p") {
            visible_text(block)
        } else {
            let paragraphs = block.descendants().filter(|e| e.is(W, "p"));
            paragraphs.map(visible_text).collect::<Vec<_>>().join(" | ")
        };
        let edited = xml::apply(&source, make(block)?)?;
        self.package.set(&self.part, edited);
        Ok(text)
    }
}

/// What an element is called in Word, for those that an edit can't keep.
fn describe(element: Element) -> String {
    let name = element.local_name();
    let known = match name {
        "hyperlink" => "a link",
        "ins" | "del" | "moveFrom" | "moveTo" | "moveFromRangeStart" | "moveToRangeStart" => {
            "tracked changes"
        }
        "fldSimple" | "fldChar" | "instrText" => "a field, such as a date or page number",
        "drawing" | "pict" | "object" | "AlternateContent" => "a picture or shape",
        "commentRangeStart" | "commentRangeEnd" | "commentReference" => "a comment",
        "footnoteReference" | "endnoteReference" => "a footnote or endnote",
        "sdt" => "a content control",
        "oMath" | "oMathPara" => "an equation",
        "sectPr" => "a section break",
        _ => return format!("content that would be lost ({name})"),
    };
    known.into()
}

/// The paragraph that holds the text of a table cell.
fn cell_paragraph<'t>(table: Element<'t>, row: usize, column: usize) -> Result<Element<'t>> {
    if !table.is(W, "tbl") {
        return invalid("that is a paragraph, not a table; use set_text");
    }
    let rows = rows(table);
    let Some(found) = row.checked_sub(1).and_then(|at| rows.get(at)) else {
        return invalid(format!("the table has no row {row}; it has {}", rows.len()));
    };
    let cells = cells(*found);
    let Some(cell) = column.checked_sub(1).and_then(|at| cells.get(at)) else {
        return invalid(format!("row {row} has no column {column}; it has {}", cells.len()));
    };
    match blocks(*cell)[..] {
        [paragraph] if paragraph.is(W, "p") => Ok(paragraph),
        _ => invalid("the cell holds several paragraphs or a table; use replace_text on its text"),
    }
}

fn set_text(block: Element, text: &str) -> Result<Vec<xml::Edit>> {
    if !block.is(W, "p") {
        return invalid("that is a table; set_text only works on paragraphs");
    }
    if is_bound(block) {
        return invalid("Word fills in this paragraph from data stored elsewhere in the file");
    }
    let is = |element: Element, names: &[&str]| names.iter().any(|name| element.is(W, name));
    let mut runs = Vec::new();
    for child in block.children() {
        if is(child, &["pPr", "bookmarkStart", "bookmarkEnd", "proofErr"]) {
            continue;
        }
        let simple =
            ["rPr", "t", "tab", "br", "cr", "lastRenderedPageBreak", "noBreakHyphen", "softHyphen"];
        let other = match child.is(W, "r") {
            true => child.children().find(|e| !is(*e, &simple)),
            false => Some(child),
        };
        if let Some(other) = other {
            return invalid(format!(
                "the paragraph holds {}, which replacing all its text would remove; change part of \
                 it with replace_text",
                describe(other)
            ));
        }
        runs.push(child);
    }
    let first = runs.iter().position(|run| run.child(W, "t").is_some()).unwrap_or(0);
    let run = block.adapt(&format!("<w:r>{}</w:r>", markup::text(text)), NAMESPACES)?;
    let Some(model) = runs.get(first) else {
        let properties = block.child(W, "pPr");
        return Ok(vec![match properties {
            Some(properties) => properties.insert_after(run),
            None => block.append(run),
        }]);
    };
    // Its formatting, exactly as written.
    let look = model.child(W, "rPr").map(|e| e.outer_xml()).unwrap_or_default();
    let (open, rest) = run.split_at(run.find('>').unwrap() + 1);
    let run = if text.is_empty() { String::new() } else { format!("{open}{look}{rest}") };
    let edits = runs.iter().enumerate();
    Ok(edits.map(|(at, old)| old.replace(if at == first { run.as_str() } else { "" })).collect())
}

fn delete(block: Element) -> Result<Vec<xml::Edit>> {
    if is_bound(block) {
        return invalid("Word fills in this content from data stored elsewhere in the file");
    }
    let (mut bookmarks, mut fields) = (Vec::new(), 0i64);
    for element in block.descendants() {
        let name = element.local_name();
        let lost = match name {
            "ins" | "del" | "moveFrom" | "moveTo" | "sectPr" | "commentRangeStart"
            | "commentRangeEnd" | "commentReference" | "footnoteReference" | "endnoteReference" => {
                element.is(W, name)
            }
            "bookmarkStart" => {
                bookmarks.push(element.attr_ns(W, "id"));
                false
            }
            "bookmarkEnd" => {
                let id = element.attr_ns(W, "id");
                match bookmarks.iter().position(|start| *start == id) {
                    Some(at) => _ = bookmarks.remove(at),
                    None => bookmarks.push(None),
                }
                false
            }
            "fldChar" => {
                match element.attr_ns(W, "fldCharType").as_deref() {
                    Some("begin") => fields += 1,
                    Some("end") => fields -= 1,
                    _ => {}
                }
                false
            }
            _ => false,
        };
        if lost {
            return invalid(format!("it holds {}, so it can't be deleted yet", describe(element)));
        }
    }
    if !bookmarks.is_empty() || fields != 0 {
        return invalid("a bookmark or field, such as a table of contents, starts or ends in it");
    }
    let parent = block.parent();
    let siblings: Vec<Element> = parent.into_iter().flat_map(|p| p.children()).collect();
    let at = siblings.iter().position(|e| e.span() == block.span()).unwrap_or(0);
    let content = siblings.iter().filter(|e| !e.is(W, "sectPr")).count();
    if parent.is_some_and(|p| !p.is(W, "body")) && content == 1 {
        return invalid("it is all that its content control holds; use set_text to empty it");
    }
    let is_table = |at: Option<usize>| at.and_then(|at| siblings.get(at)).is_some_and(|e| e.is(W, "tbl"));
    if is_table(at.checked_sub(1)) && is_table(Some(at + 1)) {
        return invalid("it separates two tables, which Word would join without it");
    }
    Ok(vec![block.replace("")])
}
