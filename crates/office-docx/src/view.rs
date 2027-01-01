//! Reading a document a page at a time, as text in which every paragraph and
//! table has the id that edits use.

use crate::document::{Document, body};
use crate::markup::{W, WP};
use crate::places::{blocks, cells, names, rows};
use crate::replace::visible_text;
use office_core::error::Result;
use office_core::page::{Page, Pager, breaks_line};
use office_core::text::{covers, spans};
use office_core::xml::{Element, Tree};
use std::collections::HashMap;
use std::ops::Range;
use std::path::Path;

const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

#[derive(Debug, Clone, Default)]
pub struct ViewOptions {
    pub cursor: Option<usize>,
    pub max_chars: Option<usize>,
}

pub struct View {
    pub revision: String,
    /// One entry per paragraph or table: `[id style] text`. Then the
    /// headers, footers, notes and comments.
    pub page: Page,
    pub notes: Vec<String>,
}

struct StyleInfo {
    name: String,
    based_on: Option<String>,
    heading: Option<usize>,
    list: Option<bool>,
}

#[derive(Default)]
struct Styles {
    known: HashMap<String, StyleInfo>,
}

/// Styles can inherit from each other, in a circle if the file is damaged.
const MAX_INHERITANCE: usize = 12;

impl Styles {
    fn parse(source: &str) -> Result<Self> {
        let tree = Tree::parse(source)?;
        let styles = tree.root().children().filter(|e| e.is(W, "style"));
        let value = |e: Element, name| e.child(W, name).and_then(|e| e.attr_ns(W, "val"));
        let known = styles
            .filter_map(|e| {
                let properties = e.child(W, "pPr");
                let info = StyleInfo {
                    name: value(e, "name").unwrap_or_default(),
                    based_on: value(e, "basedOn"),
                    heading: properties.and_then(outline_level),
                    list: properties.and_then(in_list),
                };
                Some((e.attr_ns(W, "styleId")?, info))
            })
            .collect();
        Ok(Self { known })
    }

    /// The first answer from a style or those it is based on.
    fn inherited<T>(&self, id: &str, get: impl Fn(&StyleInfo) -> Option<T>) -> Option<T> {
        let mut style = self.known.get(id);
        for _ in 0..MAX_INHERITANCE {
            if let Some(found) = get(style?) {
                return Some(found);
            }
            style = self.known.get(style?.based_on.as_ref()?);
        }
        None
    }
}

/// 1 to 9 for headings; 10 says explicitly that it is none.
fn outline_level(properties: Element) -> Option<usize> {
    let level: usize = properties.child(W, "outlineLvl")?.attr_ns(W, "val")?.parse().ok()?;
    Some(level + 1)
}

/// `Some(false)` if it says explicitly that it isn't in a list.
fn in_list(properties: Element) -> Option<bool> {
    let numbering = properties.child(W, "numPr")?;
    let id = numbering.child(W, "numId")?.attr_ns(W, "val");
    Some(id.as_deref() != Some("0"))
}

/// Line breaks would look like the start of something else.
fn one_line(text: &str) -> String {
    text.replace("\r\n", "↵").replace(breaks_line, "↵")
}

fn describe_paragraph(name: &str, paragraph: Element, styles: &Styles) -> String {
    let properties = paragraph.child(W, "pPr");
    let style = properties.and_then(|p| p.child(W, "pStyle")?.attr_ns(W, "val"));
    let style = style.as_deref().unwrap_or_default();
    let inherited = |get: fn(&StyleInfo) -> Option<usize>| styles.inherited(style, get);
    let heading = properties.and_then(outline_level).or_else(|| inherited(|s| s.heading));
    let list = properties.and_then(in_list).or_else(|| styles.inherited(style, |s| s.list));
    let mark = match (heading, list) {
        (Some(level @ 1..=9), _) => "#".repeat(level) + " ",
        (_, Some(true)) => {
            let level = properties.and_then(|p| p.child(W, "numPr")?.child(W, "ilvl"));
            let level: Option<usize> = level.and_then(|e| e.attr_ns(W, "val")?.parse().ok());
            "  ".repeat(level.unwrap_or(0).min(8)) + "- "
        }
        _ => String::new(),
    };
    let style = match styles.known.get(style) {
        Some(known) => format!(" {}", one_line(&known.name)),
        None => String::new(),
    };
    let mut line = format!("[{name}{style}] {mark}{}", one_line(&visible_text(paragraph)));
    add_drawings(paragraph, &mut line);
    line.trim_end().to_string()
}

/// Pictures, and the text of text boxes, which belong to no other line.
fn add_drawings(block: Element, line: &mut String) {
    // The same again for old versions of Word.
    let copies: Vec<Range<usize>> = spans(block, |e| e.is(MC, "Fallback"));
    for element in block.descendants().filter(|e| !covers(&copies, *e)) {
        if element.is(WP, "docPr") {
            let holds_text = element
                .parent()
                .is_some_and(|drawing| drawing.descendants().any(|e| e.is(W, "txbxContent")));
            if !holds_text {
                let described = element.attr("descr").filter(|text| !text.is_empty());
                let text = described.map(|text| format!(": {}", one_line(&text)));
                *line += &format!(" ⟨picture{}⟩", text.unwrap_or_default());
            }
        } else if element.is(W, "txbxContent") {
            let inside = blocks(element).into_iter().map(block_text);
            *line += &format!("\n  ⟨text box⟩ {}", inside.collect::<Vec<_>>().join("↵"));
        }
    }
}

/// All the text of a paragraph or table, on one line.
fn block_text(block: Element) -> String {
    if block.is(W, "p") {
        return one_line(&visible_text(block));
    }
    // Not all descendants: text boxes get their own line.
    let cells = rows(block).into_iter().flat_map(cells);
    cells.flat_map(blocks).map(block_text).collect::<Vec<_>>().join("↵")
}

fn describe_table(name: &str, table: Element) -> String {
    let rows = rows(table);
    let mut text = format!("[{name}] table, {} rows", rows.len());
    for (number, row) in (1..).zip(rows) {
        text += &format!("\n  row {number}");
        for cell in cells(row) {
            let mut content =
                blocks(cell).into_iter().map(block_text).collect::<Vec<_>>().join("↵");
            add_drawings(cell, &mut content);
            text += &format!(" | {}", content.replace('\n', " ").replace('|', "\\|"));
        }
    }
    text
}

pub fn view(path: impl AsRef<Path>, options: &ViewOptions) -> Result<View> {
    let mut document = Document::open(path)?;
    let styles = match document.package.related(&document.part, "styles")? {
        Some(part) => Styles::parse(&document.package.text(&part)?)?,
        None => Styles::default(),
    };
    let mut pager = Pager::new(options.cursor, options.max_chars);
    let source = document.package.text(&document.part)?;
    let tree = Tree::parse(&source)?;
    let blocks_found = blocks(body(&tree)?);
    for (name, block) in names(&blocks_found).iter().zip(&blocks_found) {
        if !pager.wants() {
            pager.skip();
        } else if block.is(W, "p") {
            pager.push(&describe_paragraph(name, *block, &styles));
        } else {
            pager.push(&describe_table(name, *block));
        }
    }

    let (mut tracked, mut hidden) = (0, 0);
    let mut count = |root: Element| {
        for element in root.descendants() {
            let name = element.local_name();
            if matches!(name, "ins" | "del" | "moveFrom" | "moveTo") && element.is(W, name) {
                tracked += 1;
            } else if name == "vanish" && element.is(W, name) {
                let off = element.attr_ns(W, "val");
                hidden += usize::from(!matches!(off.as_deref(), Some("0" | "false" | "off")));
            }
        }
    };
    count(tree.root());

    for part in document.stories(&["header", "footer", "footnotes", "endnotes", "comments"])? {
        if part == document.part {
            continue;
        }
        let source = document.package.text(&part)?;
        let tree = Tree::parse(&source)?;
        let root = tree.root();
        count(root);
        let stories: Vec<(String, Element)> = match root.local_name() {
            "hdr" => vec![("header".into(), root)],
            "ftr" => vec![("footer".into(), root)],
            _ => {
                let real = root.children().filter(|e| e.attr_ns(W, "type").is_none());
                let real = real.filter(|e| {
                    ["footnote", "endnote", "comment"].iter().any(|name| e.is(W, name))
                });
                real.map(|e| {
                    let author = e.attr_ns(W, "author");
                    let author = author.map(|name| format!(" by {}", one_line(&name)));
                    (format!("{}{}", e.local_name(), author.unwrap_or_default()), e)
                })
                .collect()
            }
        };
        for (label, story) in stories {
            let text = blocks(story).into_iter().map(block_text).collect::<Vec<_>>().join("↵");
            if !text.trim_matches(['↵', ' ']).is_empty() {
                pager.push(&format!("[{label}] {text}"));
            }
        }
    }

    let page = pager.finish()?;
    let mut notes = Vec::new();
    if page.content.contains('↵') {
        notes.push("↵ marks a line break or new paragraph within an entry".into());
    }
    if page.content.contains("\\|") {
        notes.push("\\| within a table stands for a | in its text".into());
    }
    if tracked > 0 {
        notes.push(format!(
            "{tracked} tracked changes are waiting for review: inserted text is shown, deleted \
             text is not"
        ));
    }
    if hidden > 0 {
        notes.push("some of the text is hidden in Word".into());
    }
    Ok(View { revision: document.package.revision().to_string(), page, notes })
}
