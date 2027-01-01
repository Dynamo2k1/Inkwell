//! An open `.xlsx` package and the parts of it that depend on cells.

use crate::CellWriteValue;
use crate::address::Range;
use crate::dates::DateStyles;
use crate::sheet::{self, S, Writes};
use crate::view::TableInfo;
use office_core::edit::shorten;
use office_core::error::{OfficeCoreError, Result};
use office_core::package::{Package, REL};
use office_core::xml::{self, Element, Tree};
use std::collections::HashSet;
use std::path::Path;

pub struct Workbook {
    pub package: Package,
    /// The workbook part, normally `xl/workbook.xml`.
    part: String,
}

pub struct Tab {
    pub name: String,
    pub hidden: bool,
    /// The relationship to its worksheet; charts and dialogs on their own
    /// tab have none.
    pub worksheet: Option<String>,
}

/// The text of a shared or inline string. Leaves out the pronunciation
/// guides (`rPh`) that Japanese text can have.
pub fn rich_text(element: Element) -> String {
    let mut text = String::new();
    for child in element.children() {
        if child.is(S, "t") {
            text += &child.text();
        } else if child.is(S, "r") {
            text.extend(child.child(S, "t").map(|t| t.text()));
        }
    }
    sheet::unescape(&text)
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

    /// Every tab, in order.
    pub fn tabs(&mut self) -> Result<Vec<Tab>> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let relationships = self.package.relationships(&self.part)?;
        let worksheets: HashSet<String> = relationships
            .into_iter()
            .filter(|r| r.kind == format!("{REL}/worksheet") && !r.external)
            .map(|r| r.id)
            .collect();
        let sheets = tree.root().child(S, "sheets").into_iter().flat_map(|e| e.children());
        Ok(sheets
            .filter(|e| e.is(S, "sheet"))
            .map(|e| Tab {
                name: e.attr("name").unwrap_or_default(),
                hidden: e.attr("state").is_some_and(|state| state != "visible"),
                worksheet: e.attr_ns(REL, "id").filter(|id| worksheets.contains(id)),
            })
            .collect())
    }

    /// The position of the tab called `name`. It may only be left out if
    /// there is just one.
    pub fn tab(&mut self, name: Option<&str>) -> Result<usize> {
        let tabs = self.tabs()?;
        let found = match name {
            // Excel doesn't tell sheet names apart by case either.
            Some(name) => tabs.iter().position(|t| t.name.to_lowercase() == name.to_lowercase()),
            None => (tabs.len() == 1).then_some(0),
        };
        found.ok_or_else(|| {
            let names = tabs.iter().take(20).map(|t| format!("{:?}", shorten(&t.name)));
            let names: Vec<String> = names.collect();
            let problem = match name {
                Some(name) => format!("there is no sheet named {name:?}"),
                None => "say which sheet".into(),
            };
            invalid(format!("{problem}; the workbook has {}", names.join(", ")))
        })
    }

    /// The worksheet part at `index`, counting every tab from 0.
    pub fn worksheet(&mut self, index: usize) -> Result<String> {
        let tabs = self.tabs()?;
        let Some(tab) = tabs.get(index) else {
            let names: Vec<String> = tabs.iter().take(20).map(|t| shorten(&t.name)).collect();
            return Err(invalid(format!(
                "there is no sheet {index}; the workbook has {} (counted from 0): {}",
                tabs.len(),
                names.join(", ")
            )));
        };
        let relationships = self.package.relationships(&self.part)?;
        let part = relationships.into_iter().find(|r| Some(&r.id) == tab.worksheet.as_ref());
        part.map(|r| r.target).ok_or_else(|| {
            invalid(format!("{:?} has no cells to read or write; it isn't a worksheet", tab.name))
        })
    }

    pub fn date_styles(&mut self) -> Result<DateStyles> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let settings = tree.root().child(S, "workbookPr").and_then(|e| e.attr("date1904"));
        let from_1904 = matches!(settings.as_deref(), Some("1" | "true"));
        match self.package.related(&self.part, "styles")? {
            Some(styles) => DateStyles::parse(&self.package.text(&styles)?, from_1904),
            None => Ok(DateStyles::none(from_1904)),
        }
    }

    /// The texts that cells refer to by number.
    pub fn shared_strings(&mut self) -> Result<Vec<String>> {
        let Some(part) = self.package.related(&self.part, "sharedStrings")? else {
            return Ok(Vec::new());
        };
        let source = self.package.text(&part)?;
        let tree = Tree::parse(&source)?;
        Ok(tree.root().children().filter(|e| e.is(S, "si")).map(rich_text).collect())
    }

    /// Whether Excel will recalculate the formulas when it opens the file,
    /// so that the results stored now may be out of date.
    pub fn needs_recalculation(&mut self) -> Result<bool> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let settings = tree.root().child(S, "calcPr").and_then(|e| e.attr("fullCalcOnLoad"));
        Ok(matches!(settings.as_deref(), Some("1" | "true")))
    }

    /// Writes cells to one sheet. Returns whether a formula was replaced
    /// or added.
    pub fn write(&mut self, index: usize, writes: &Writes) -> Result<bool> {
        let part = self.worksheet(index)?;
        self.refuse_table_headers(&part, writes)?;
        let dates = self.date_styles()?;
        let written = sheet::write(&self.package.text(&part)?, writes, &dates)?;
        self.package.set(&part, written.source);
        let adds_formula = writes.values().any(|value| matches!(value, CellWriteValue::Formula(_)));
        Ok(written.removed_formula || adds_formula)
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

    /// The tables of a worksheet part, up to `max`.
    pub fn tables(&mut self, sheet: &str, max: usize) -> Result<Vec<TableInfo>> {
        let (mut tables, mut seen) = (Vec::new(), HashSet::new());
        for relationship in self.package.relationships(sheet)? {
            if relationship.kind == format!("{REL}/table")
                && !relationship.external
                && tables.len() < max
                && seen.insert(relationship.target.clone())
            {
                let source = self.package.text(&relationship.target)?;
                let tree = Tree::parse(&source)?;
                let attribute = |name| shorten(&tree.root().attr(name).unwrap_or_default());
                tables.push(TableInfo { name: attribute("displayName"), range: attribute("ref") });
            }
        }
        Ok(tables)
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
