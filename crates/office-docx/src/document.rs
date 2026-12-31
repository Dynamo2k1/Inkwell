//! An open `.docx` package and the lookups edits need.

use crate::markup::{NAMESPACES, W, WP};
use office_core::error::{OfficeCoreError, Result};
use office_core::package::Package;
use office_core::xml::{self, Element, Tree};
use std::path::Path;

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
        let blocks = format!("{separator}{blocks}");
        let blocks = if declarations.is_empty() {
            blocks
        } else {
            // An unusual document binds our prefixes differently.
            blocks
                .replace("<w:p>", &format!("<w:p{declarations}>"))
                .replace("<w:p/>", &format!("<w:p{declarations}/>"))
                .replace("<w:tbl>", &format!("<w:tbl{declarations}>"))
        };
        let edit = match section {
            Some(section) => section.insert_before(blocks),
            None => body.append(blocks),
        };
        let edited = xml::apply(&source, vec![edit]);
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

    /// An id no drawing in the document body uses.
    pub fn next_drawing_id(&mut self) -> Result<u32> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let ids = tree.root().descendants().filter(|e| e.is(WP, "docPr"));
        let highest = ids.filter_map(|e| e.attr("id")?.parse::<u32>().ok()).max();
        Ok(highest.unwrap_or(0).saturating_add(1))
    }
}
