//! An open `.docx` package and the lookups edits need.

use crate::markup::{NAMESPACES, W, WP};
use office_core::error::{OfficeCoreError, Result};
use office_core::package::Package;
use office_core::xml::{self, Element, Tree};
use std::collections::HashSet;
use std::path::Path;

const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
/// Word refuses ids above these.
const MAX_PARAGRAPH_ID: u32 = 0x7FFF_FFFF;
const MAX_DRAWING_ID: u32 = 0x7FFF_FFFE;
/// Headers, footers and notes to look through; real documents have dozens.
const MAX_STORIES: usize = 1_000;

pub struct Document {
    pub package: Package,
    /// The main document part, normally `word/document.xml`.
    pub part: String,
}

fn body<'t>(tree: &'t Tree<'t>) -> Result<Element<'t>> {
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

    /// Adds block-level markup at the end of the body.
    pub fn append(&mut self, blocks: &str) -> Result<()> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let body = body(&tree)?;

        // The section properties of the last section must stay last.
        let children: Vec<Element> = body.children().collect();
        let section = children.last().filter(|e| e.is(W, "sectPr"));
        let content = &children[..children.len() - usize::from(section.is_some())];

        // Word merges adjacent tables, so keep a paragraph between them.
        let after_table = content.last().is_some_and(|e| e.is(W, "tbl"));
        let separator = if after_table && blocks.starts_with("<w:tbl>") { "<w:p/>" } else { "" };

        let declarations = body.declarations(NAMESPACES);
        let blocks = with_paragraph_ids(&format!("{separator}{blocks}"), body, &tree);
        let blocks = if declarations.is_empty() {
            blocks
        } else {
            // An unusual document binds our prefixes differently.
            let mut out = blocks;
            for tag in ["<w:p>", "<w:p/>", "<w:p ", "<w:tbl>"] {
                let end = &tag[tag.trim_end_matches(['>', '/', ' ']).len()..];
                let name = &tag[..tag.len() - end.len()];
                out = out.replace(tag, &format!("{name}{declarations}{end}"));
            }
            out
        };
        let edit = match section {
            Some(section) => section.insert_before(blocks),
            None => body.append(blocks),
        };
        let edited = xml::apply(&source, vec![edit])?;
        self.package.set(&self.part, edited);
        Ok(())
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
