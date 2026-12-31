//! An open `.xlsx` package and the parts of it that depend on cells.

use crate::address::Range;
use crate::sheet::{self, S, Writes};
use office_core::error::{OfficeCoreError, Result};
use office_core::package::{Package, REL};
use office_core::xml::{self, Element, Tree};
use std::path::Path;

pub struct Workbook {
    pub package: Package,
    /// The workbook part, normally `xl/workbook.xml`.
    part: String,
}

/// What may come before `calcPr`; Excel insists on the order.
const BEFORE_CALC_PR: &[&str] = &[
    "fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets",
    "functionGroups", "externalReferences", "definedNames",
];

fn invalid(message: String) -> OfficeCoreError {
    OfficeCoreError::Invalid(message)
}

impl Workbook {
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        let mut package = Package::open(path)?;
        let part = package.main_part()?;
        let source = package.text(&part)?;
        if !Tree::parse(&source)?.root().is(S, "workbook") {
            return Err(invalid(
                "not a regular Excel workbook (Strict Open XML files can't be edited; save it as \
                 a regular .xlsx first)"
                    .into(),
            ));
        }
        Ok(Self { package, part })
    }

    /// The worksheet part at `index`, counting every tab from 0.
    fn worksheet(&mut self, index: usize) -> Result<String> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let sheets: Vec<Element> = tree
            .root()
            .child(S, "sheets")
            .map(|e| e.children().filter(|e| e.is(S, "sheet")).collect())
            .unwrap_or_default();
        let Some(sheet) = sheets.get(index) else {
            let names: Vec<String> =
                sheets.iter().take(20).map(|e| e.attr("name").unwrap_or_default()).collect();
            return Err(invalid(format!(
                "there is no sheet {index}; the workbook has {} (counted from 0): {}",
                sheets.len(),
                names.join(", ")
            )));
        };
        let id = sheet.attr_ns(REL, "id").unwrap_or_default();
        let relationships = self.package.relationships(&self.part)?;
        relationships
            .into_iter()
            .find(|r| r.id == id && r.kind == format!("{REL}/worksheet") && !r.external)
            .map(|r| r.target)
            .ok_or_else(|| {
                let name = sheet.attr("name").unwrap_or_default();
                invalid(format!("{name:?} has no cells to write to; it isn't a worksheet"))
            })
    }

    /// Writes cells to one sheet. Returns whether a formula was replaced.
    pub fn write(&mut self, index: usize, writes: &Writes) -> Result<bool> {
        let part = self.worksheet(index)?;
        self.refuse_table_headers(&part, writes)?;
        let written = sheet::write(&self.package.text(&part)?, writes)?;
        self.package.set(&part, written.source);
        Ok(written.removed_formula)
    }

    /// A table stores its column names a second time, and Excel reports
    /// the file as damaged when the two differ.
    fn refuse_table_headers(&mut self, sheet: &str, writes: &Writes) -> Result<()> {
        for relationship in self.package.relationships(sheet)? {
            if relationship.kind != format!("{REL}/table") || relationship.external {
                continue;
            }
            let source = self.package.text(&relationship.target)?;
            let tree = Tree::parse(&source)?;
            let table = tree.root();
            let range = table.attr("ref").and_then(|text| Range::parse(&text));
            let Some(range) = range.filter(|_| table.attr("headerRowCount").as_deref() != Some("0"))
            else {
                continue;
            };
            let header = |cell| range.contains(cell) && cell.row == range.first.row;
            if let Some(cell) = writes.keys().copied().find(|&cell| header(cell)) {
                return Err(invalid(format!(
                    "{cell} is a column header of the table {}; renaming table columns isn't \
                     supported yet",
                    table.attr("displayName").unwrap_or_default()
                )));
            }
        }
        Ok(())
    }

    /// Excel rebuilds the chain, but reports a chain that lists a cell
    /// without a formula as damage.
    pub fn drop_calculation_chain(&mut self) -> Result<()> {
        if let Some(chain) = self.package.related(&self.part, "calcChain")? {
            self.package.remove(&self.part, &chain)?;
        }
        Ok(())
    }

    pub fn has_formulas(&mut self) -> Result<bool> {
        for relationship in self.package.relationships(&self.part)? {
            let sheet = relationship.kind == format!("{REL}/worksheet") && !relationship.external;
            if sheet && has_formula(&self.package.text(&relationship.target)?) {
                return Ok(true);
            }
        }
        Ok(false)
    }

    pub fn recalculate_on_open(&mut self) -> Result<()> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let root = tree.root();
        let edit = match root.child(S, "calcPr") {
            Some(settings) => settings.set_attr("fullCalcOnLoad", Some("1")),
            None => {
                let prefix = root.qualified_name().strip_suffix("workbook").unwrap_or_default();
                let settings = format!(r#"<{prefix}calcPr fullCalcOnLoad="1"/>"#);
                let before = |e: &Element| BEFORE_CALC_PR.iter().any(|name| e.is(S, name));
                match root.children().filter(before).last() {
                    Some(previous) => previous.insert_after(settings),
                    None => return Err(invalid("the workbook lists no sheets".into())),
                }
            }
        };
        let edited = xml::apply(&source, vec![edit])?;
        self.package.set(&self.part, edited);
        Ok(())
    }
}

/// Whether a worksheet has a formula cell. Looks for the tag rather than
/// parsing, since it runs over every sheet. The `xm:f` some extensions use
/// is not a cell formula.
fn has_formula(source: &str) -> bool {
    source.split('<').skip(1).any(|tag| {
        let end = tag.find(|c: char| c.is_ascii_whitespace() || c == '>' || c == '/');
        let name = &tag[..end.unwrap_or(tag.len())];
        name == "f" || (name.ends_with(":f") && name != "xm:f")
    })
}
