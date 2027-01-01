//! An open `.docx` package and the lookups edits need.

use crate::markup::{self, NAMESPACES, W, WP};
use crate::places::{blocks, is_bound};
use crate::replace;
use office_core::error::{OfficeCoreError, Result};
use office_core::package::Package;
use office_core::text::{Budget, ReplaceReport};
use office_core::xml::{self, Element, Tree};
use std::collections::HashSet;
use std::path::Path;

pub const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
/// Word refuses ids above these.
const MAX_PARAGRAPH_ID: u32 = 0x7FFF_FFFF;
const MAX_DRAWING_ID: u32 = 0x7FFF_FFFE;
/// Headers, footers and notes to look through; real documents have dozens.
const MAX_STORIES: usize = 1_000;

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Side {
    Before,
    After,
}

pub struct Document {
    pub package: Package,
    /// The main document part, normally `word/document.xml`.
    pub part: String,
}

pub fn body<'t>(tree: &'t Tree<'t>) -> Result<Element<'t>> {
    tree.root().child(W, "body").filter(|_| tree.root().is(W, "document")).ok_or_else(|| {
        OfficeCoreError::Invalid(
            "not a regular Word document (Strict Open XML files can't be edited; save it as a \
             regular .docx first)"
                .into(),
        )
    })
}

impl Document {
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        let mut package = Package::open(path)?;
        let part = package.main_part()?;
        let source = package.text(&part)?;
        body(&Tree::parse(&source)?)?;
        Ok(Self { package, part })
    }

    /// Adds one block: next to the one at `position`, on the given side, or
    /// at the end of the body. Returns how many blocks were added, the
    /// position of the first, and that of the one asked for.
    pub fn insert(
        &mut self,
        block: &str,
        next_to: Option<(usize, Side)>,
    ) -> Result<(usize, usize, usize)> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let body = body(&tree)?;
        let blocks = blocks(body);
        let is_table = |at: Option<usize>| {
            at.and_then(|at| blocks.get(at)).is_some_and(|block| block.is(W, "tbl"))
        };
        if next_to.is_some_and(|(at, _)| is_bound(blocks[at])) {
            return Err(OfficeCoreError::Invalid(
                "Word fills in that place from data stored elsewhere in the file".into(),
            ));
        }
        let first = match next_to {
            Some((at, Side::Before)) => at,
            Some((at, Side::After)) => at + 1,
            None => blocks.len(),
        };
        // Word merges adjacent tables, so keep a paragraph between them.
        let table = block.starts_with("<w:tbl>");
        let gap_before = table && is_table(first.checked_sub(1));
        let gap_after = table && is_table(Some(first));
        let gap = |needed: bool| if needed { "<w:p/>" } else { "" };
        let markup = format!("{}{block}{}", gap(gap_before), gap(gap_after));
        let markup = body.adapt(&with_paragraph_ids(&markup, body, &tree), NAMESPACES)?;

        // The section properties of the last section must stay last.
        let section = body.children().last().filter(|e| e.is(W, "sectPr"));
        let edit = match (next_to, section) {
            (Some((at, Side::Before)), _) => blocks[at].insert_before(markup),
            (Some((at, Side::After)), _) => blocks[at].insert_after(markup),
            (None, Some(section)) => section.insert_before(markup),
            (None, None) => body.append(markup),
        };
        let edited = xml::apply(&source, vec![edit])?;
        self.package.set(&self.part, edited);
        let count = 1 + usize::from(gap_before) + usize::from(gap_after);
        Ok((count, first, first + usize::from(gap_before)))
    }

    /// Adds a block at the end of the body.
    pub fn append(&mut self, block: &str) -> Result<()> {
        self.insert(block, None).map(drop)
    }

    /// The paragraph styles, as (id, name).
    pub fn paragraph_styles(&mut self) -> Result<Vec<(String, String)>> {
        let Some(part) = self.package.related(&self.part, "styles")? else {
            return Ok(Vec::new());
        };
        let source = self.package.text(&part)?;
        let tree = Tree::parse(&source)?;
        let styles = tree.root().children().filter(|e| e.is(W, "style"));
        let styles = styles.filter(|e| e.attr_ns(W, "type").as_deref() == Some("paragraph"));
        Ok(styles
            .filter_map(|e| {
                let name = e.child(W, "name").and_then(|name| name.attr_ns(W, "val"));
                Some((e.attr_ns(W, "styleId")?, name.unwrap_or_default()))
            })
            .collect())
    }

    /// The id of a paragraph style, given by name or id.
    pub fn style_id(&mut self, wanted: &str) -> Result<String> {
        let styles = self.paragraph_styles()?;
        let same = |text: &str| text.to_lowercase() == wanted.trim().to_lowercase();
        let found = styles.iter().find(|(_, name)| same(name)).or(styles.iter().find(|(id, _)| same(id)));
        if let Some((id, _)) = found {
            return Ok(id.clone());
        }
        let names: Vec<&str> = styles.iter().take(40).map(|(_, name)| name.as_str()).collect();
        Err(OfficeCoreError::Invalid(format!(
            "the document has no paragraph style {wanted:?}; it has: {}",
            names.join(", ")
        )))
    }

    pub fn has_style(&mut self, id: &str) -> Result<bool> {
        let Some(part) = self.package.related(&self.part, "styles")? else {
            return Ok(false);
        };
        let source = self.package.text(&part)?;
        let tree = Tree::parse(&source)?;
        let mut styles = tree.root().children().filter(|e| e.is(W, "style"));
        Ok(styles.any(|e| e.attr_ns(W, "styleId").as_deref() == Some(id)))
    }

    /// Width between the margins of the last section, in twips.
    pub fn text_width(&mut self) -> Result<u64> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let section = body(&tree)?.children().last().filter(|e| e.is(W, "sectPr"));
        let measure = |element: &str, attribute: &str| {
            section?.child(W, element)?.attr_ns(W, attribute)?.parse::<i64>().ok()
        };
        // Letter paper with one-inch margins, if the document doesn't say.
        let page = measure("pgSz", "w").unwrap_or(12240);
        let left = measure("pgMar", "left").unwrap_or(1440);
        let right = measure("pgMar", "right").unwrap_or(1440);
        Ok((page - left - right).max(1440) as u64)
    }

    /// The main part and the parts of these kinds that belong to it.
    pub fn stories(&mut self, kinds: &[&str]) -> Result<Vec<String>> {
        let mut parts = vec![self.part.clone()];
        let mut seen: HashSet<String> = parts.iter().cloned().collect();
        for relationship in self.package.relationships(&self.part)? {
            let kind = relationship.kind.rsplit('/').next().unwrap_or_default();
            if kinds.contains(&kind)
                && !relationship.external
                && self.package.contains(&relationship.target)
                && seen.insert(relationship.target.clone())
            {
                parts.push(relationship.target);
            }
        }
        if parts.len() > MAX_STORIES {
            return Err(OfficeCoreError::Invalid("the document has too many headers to edit safely".into()));
        }
        Ok(parts)
    }

    /// Replaces text in the body, headers, footers and notes.
    pub fn replace(&mut self, find: &str, with: &str) -> Result<ReplaceReport> {
        if find.is_empty() {
            return Err(OfficeCoreError::Invalid("the text to find is empty".into()));
        }
        let budget = Budget::default();
        let mut total = ReplaceReport::default();
        for part in self.stories(&["header", "footer", "footnotes", "endnotes"])? {
            let (report, edited) = replace::replace(&self.package.text(&part)?, find, with, &budget)?;
            total.replacements += report.replacements;
            total.skipped += report.skipped;
            if let Some(edited) = edited {
                self.package.set(&part, edited);
            }
        }
        Ok(total)
    }

    /// Markup for a table as wide as the text.
    pub fn table(&mut self, rows: &[Vec<String>]) -> Result<String> {
        let styled = self.has_style("TableGrid")?;
        markup::table(rows, styled, self.text_width()?)
    }

    /// Adds an image to the package. Returns markup for a paragraph that
    /// shows it, at `width` (in EMU) or its natural size, but no wider than
    /// the text.
    pub fn image(&mut self, data: Vec<u8>, alt: &str, width: Option<u64>) -> Result<String> {
        let mut info = office_core::image::identify(&data)?;
        if let Some(width) = width {
            info.height = (u128::from(info.height) * u128::from(width) / u128::from(info.width)) as u64;
            info.width = width;
        }
        let size = info.fit_width(self.text_width()? * markup::EMU_PER_TWIP);
        let id = self.next_drawing_id()?;
        let part = self.package.unused_name("word/media/image", &format!(".{}", info.extension));
        self.package.declare_extension(info.extension, info.content_type)?;
        self.package.set(&part, data);
        let relationship = self.package.relate(&self.part, "image", &part)?;
        Ok(markup::image(&relationship, id, size, alt))
    }

    /// An id no drawing uses, in the body or in the parts shown with it.
    pub fn next_drawing_id(&mut self) -> Result<u32> {
        let kinds = ["header", "footer", "footnotes", "endnotes", "comments"];
        let mut used = HashSet::new();
        for part in &self.stories(&kinds)? {
            let source = self.package.text(part)?;
            let tree = Tree::parse(&source)?;
            let ids = tree.root().descendants().filter(|e| e.is(WP, "docPr"));
            used.extend(ids.filter_map(|e| e.attr("id")?.parse::<u32>().ok()));
        }
        Ok(FreeIds::new(used, MAX_DRAWING_ID).next())
    }
}

/// Hands out ids that aren't taken: above the highest one in use, or from
/// the lowest gaps once `max` is taken.
struct FreeIds {
    used: HashSet<u32>,
    candidate: u32,
    max: u32,
}

impl FreeIds {
    fn new(used: HashSet<u32>, max: u32) -> Self {
        let highest = used.iter().copied().filter(|&id| id <= max).max().unwrap_or(0);
        Self { used, candidate: highest, max }
    }

    fn next(&mut self) -> u32 {
        loop {
            self.candidate = if self.candidate < self.max { self.candidate + 1 } else { 1 };
            if self.used.insert(self.candidate) {
                return self.candidate;
            }
        }
    }
}

/// Gives new paragraphs and rows a `w14:paraId`, if the document uses them.
/// Word may renumber every id in a file where some are missing, which breaks
/// comment threads. Documents without ids are left that way.
fn with_paragraph_ids(blocks: &str, body: Element, tree: &Tree) -> String {
    let ids = tree.root().descendants().filter_map(|e| e.attr_ns(W14, "paraId"));
    let used: HashSet<u32> = ids.filter_map(|id| u32::from_str_radix(&id, 16).ok()).collect();
    let Some(prefix) = body.prefix_for(W14).filter(|_| !used.is_empty()) else {
        return blocks.to_string();
    };
    let mut free = FreeIds::new(used, MAX_PARAGRAPH_ID);
    let mut out = String::with_capacity(blocks.len() * 2);
    let mut rest = blocks;
    while let Some(at) = rest.find("<w:") {
        let (before, tag) = rest.split_at(at);
        out.push_str(before);
        let name = ["<w:p", "<w:tr"].into_iter().find(|name| {
            tag.strip_prefix(name).is_some_and(|after| after.starts_with(['>', '/']))
        });
        let name = match name {
            Some(name) => {
                out.push_str(&format!("{name} {prefix}:paraId=\"{:08X}\"", free.next()));
                name
            }
            None => {
                out.push_str("<w:");
                "<w:"
            }
        };
        rest = &tag[name.len()..];
    }
    out + rest
}
