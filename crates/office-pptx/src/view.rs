//! Reading a deck a page at a time, as text in which every slide and shape
//! has the id that edits use.

use crate::deck::Deck;
use crate::markup::{A, P};
use crate::replace::visible_text;
use office_core::error::Result;
use office_core::page::{Page, Pager, breaks_line};
use office_core::xml::{Element, Tree};
use std::collections::HashMap;
use std::path::Path;
use std::rc::Rc;

const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

#[derive(Debug, Clone, Default)]
pub struct ViewOptions {
    pub cursor: Option<usize>,
    pub max_chars: Option<usize>,
}

pub struct View {
    pub revision: String,
    /// One entry per slide, with its shapes, tables and notes.
    pub page: Page,
    pub notes: Vec<String>,
}

/// The shapes of a slide, including those in groups, from back to front.
pub fn shapes<'t>(slide: Element<'t>) -> Vec<Element<'t>> {
    let tree = slide.child(P, "cSld").and_then(|e| e.child(P, "spTree"));
    let mut pending: Vec<Element> = tree.into_iter().collect();
    let mut found = Vec::new();
    while let Some(element) = pending.pop() {
        let group = ["spTree", "grpSp"].iter().any(|name| element.is(P, name));
        let inside: Vec<Element> = if group || element.is(MC, "Choice") {
            element.children().collect()
        } else if element.is(MC, "AlternateContent") {
            // The first choice; the rest repeats it for older versions.
            element.child(MC, "Choice").into_iter().collect()
        } else {
            if properties(element).is_some() {
                found.push(element);
            }
            continue;
        };
        pending.extend(inside.into_iter().rev());
    }
    found
}

/// The element with a shape's id, name and description.
fn properties(shape: Element<'_>) -> Option<Element<'_>> {
    shape.children().find_map(|e| e.child(P, "cNvPr"))
}

pub fn shape_id(shape: Element) -> Option<u32> {
    properties(shape)?.attr("id")?.parse().ok()
}

pub fn table(shape: Element<'_>) -> Option<Element<'_>> {
    shape.child(A, "graphic")?.child(A, "graphicData")?.child(A, "tbl")
}

fn one_line(text: &str) -> String {
    text.replace("\r\n", "↵").replace(breaks_line, "↵")
}

/// The text of a shape or cell, given the element that holds its paragraphs.
pub fn body_text(body: Element) -> String {
    let paragraphs = body.children().filter(|e| e.is(A, "p"));
    paragraphs.map(visible_text).collect::<Vec<_>>().join("\n")
}

fn describe_shape(shape: Element) -> String {
    let id = shape_id(shape).map_or("?".to_string(), |id| id.to_string());
    if let Some(table) = table(shape) {
        let rows: Vec<Element> = table.children().filter(|e| e.is(A, "tr")).collect();
        let mut text = format!("  [{id} table, {} rows]", rows.len());
        for (number, row) in (1..).zip(rows) {
            text += &format!("\n    row {number}");
            for cell in row.children().filter(|e| e.is(A, "tc")) {
                let content = cell.child(A, "txBody").map(body_text).unwrap_or_default();
                text += &format!(" | {}", one_line(&content).replace('|', "\\|"));
            }
        }
        return text;
    }
    let placeholder = shape.children().find_map(|e| e.child(P, "nvPr")?.child(P, "ph"));
    let described = || {
        let text = properties(shape).and_then(|e| e.attr("descr")).filter(|text| !text.is_empty());
        text.map(|text| format!(" {}", one_line(&text))).unwrap_or_default()
    };
    if shape.is(P, "pic") {
        return format!("  [{id} picture]{}", described());
    }
    if shape.is(P, "graphicFrame") {
        let data = shape.child(A, "graphic").and_then(|e| e.child(A, "graphicData"));
        let uri = data.and_then(|e| e.attr("uri")).unwrap_or_default();
        let kind = match uri.rsplit('/').next() {
            Some("chart" | "chartex") => "chart",
            Some("diagram") => "SmartArt",
            _ => "embedded object",
        };
        return format!("  [{id} {kind}]{}", described());
    }
    let kind = placeholder.map(|ph| ph.attr("type"));
    let kind = match kind.as_ref().map(|kind| kind.as_deref()) {
        Some(Some("title" | "ctrTitle")) => "title",
        Some(Some("subTitle")) => "subtitle",
        Some(None | Some("body" | "obj")) => "content",
        Some(Some("sldNum")) => "slide number",
        Some(Some("dt")) => "date",
        Some(Some("ftr")) => "footer",
        Some(Some(_)) => "placeholder",
        None if shape.is(P, "cxnSp") => "line",
        None => "shape",
    };
    let text = shape.child(P, "txBody").map(body_text).unwrap_or_default();
    if text.is_empty() {
        return format!("  [{id} {kind}, no text]");
    }
    format!("  [{id} {kind}] {}", one_line(&text))
}

/// The text of a notes page.
pub fn notes_text(source: &str) -> Result<String> {
    let tree = Tree::parse(source)?;
    let is_body = |shape: &Element| {
        let ph = shape.children().find_map(|e| e.child(P, "nvPr")?.child(P, "ph"));
        ph.is_some_and(|ph| ph.attr("type").as_deref() == Some("body"))
    };
    let body = shapes(tree.root()).into_iter().find(is_body);
    Ok(body.and_then(|shape| shape.child(P, "txBody")).map(body_text).unwrap_or_default())
}

fn is_hidden(slide: Element) -> bool {
    matches!(slide.attr("show").as_deref(), Some("0" | "false"))
}

pub fn view(path: impl AsRef<Path>, options: &ViewOptions) -> Result<View> {
    let mut deck = Deck::open(path)?;
    let mut pager = Pager::new(options.cursor, options.max_chars);
    // Shown once each, however often a damaged deck refers to them.
    let mut seen: HashMap<Rc<str>, usize> = HashMap::new();
    let mut layouts: HashMap<String, String> = HashMap::new();
    for (number, slide) in (1..).zip(deck.slides()?) {
        let first = *seen.entry(slide.part.clone()).or_insert(number);
        if !pager.wants() {
            pager.skip();
            continue;
        }
        if first != number {
            pager.push(&format!("slide {number} [id {}]: the same as slide {first}", slide.id));
            continue;
        }
        let source = deck.package.text(&slide.part)?;
        let tree = Tree::parse(&source)?;
        let mut text = format!("slide {number} [id {}]", slide.id);
        if let Some(layout) = deck.package.related(&slide.part, "slideLayout")? {
            if !layouts.contains_key(&layout) {
                let source = deck.package.text(&layout)?;
                let tree = Tree::parse(&source)?;
                let name = tree.root().child(P, "cSld").and_then(|e| e.attr("name"));
                let name = office_core::edit::shorten(&one_line(&name.unwrap_or_default()));
                layouts.insert(layout.clone(), name);
            }
            text += &format!(" layout {:?}", layouts[&layout]);
        }
        if is_hidden(tree.root()) {
            text += " (hidden)";
        }
        for shape in shapes(tree.root()) {
            // In bytes, so never too short.
            if text.len() > 4 * pager.longest() {
                break;
            }
            text += "\n";
            text += &describe_shape(shape);
        }
        if let Some(part) = deck.package.related(&slide.part, "notesSlide")?
            && let None = seen.insert(part.as_str().into(), 0)
        {
            let notes = notes_text(&deck.package.text(&part)?)?;
            if !notes.is_empty() {
                text += &format!("\n  notes: {}", one_line(&notes));
            }
        }
        pager.push(&text);
    }
    let page = pager.finish()?;
    let mut notes = Vec::new();
    if page.content.contains('↵') {
        notes.push("↵ marks a line break or new paragraph within a text".into());
    }
    if page.content.contains("\\|") {
        notes.push("\\| within a table stands for a | in its text".into());
    }
    Ok(View { revision: deck.package.revision().to_string(), page, notes })
}
