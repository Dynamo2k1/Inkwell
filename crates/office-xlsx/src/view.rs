//! Reading a worksheet a page at a time, as text that names every cell.

use crate::address::{Cell, Range, column_name};
use crate::dates::{self, DateStyles};
use crate::formula;
use crate::sheet::{S, cells_of, rows_of};
use crate::workbook::{Workbook, rich_text};
use office_core::edit::shorten;
use office_core::error::{OfficeCoreError, Result};
use office_core::page::{Page, Pager, breaks_line};
use office_core::xml::{Element, Tree};
use serde::Serialize;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::path::Path;

#[derive(Debug, Clone, Default)]
pub struct ViewOptions {
    /// The first visible sheet if left out.
    pub sheet: Option<String>,
    /// Only these cells, such as `B2:F40`.
    pub range: Option<String>,
    pub cursor: Option<usize>,
    pub max_chars: Option<usize>,
}

#[derive(Debug, Clone, Serialize)]
pub struct SheetInfo {
    pub name: String,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub hidden: bool,
}

#[derive(Debug, Clone, Serialize)]
pub struct TableInfo {
    pub name: String,
    pub range: String,
}

pub struct View {
    pub revision: String,
    pub sheets: Vec<SheetInfo>,
    /// The sheet that was read.
    pub sheet: String,
    /// The smallest range that holds all its cells, if it has any.
    pub used_range: Option<String>,
    pub tables: Vec<TableInfo>,
    pub merged: Vec<String>,
    /// One line per row: `7 | A: North | C: =A1*2 → 30`.
    pub page: Page,
    pub notes: Vec<String>,
}

/// Merged ranges, tables and hidden columns to list; some sheets have
/// thousands.
const MAX_LISTED: usize = 50;
/// Sheets to list.
const MAX_SHEETS: usize = 500;

/// Everything Excel can show as an error.
const ERRORS: &[&str] = &[
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!",
    "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!", "#EXTERNAL!", "#PYTHON!",
];

/// What's needed to show cells as text.
struct Reader<'a> {
    strings: &'a [String],
    dates: &'a DateStyles,
    /// Shared formulas met so far: where their text is, and the text.
    shared: HashMap<String, (Cell, String)>,
}

impl Reader<'_> {
    /// Has to see every cell, since the text of a shared formula is only in
    /// the first one that uses it.
    fn pass(&mut self, at: Cell, cell: Element) {
        if let Some(formula) = cell.child(S, "f")
            && formula.attr("t").as_deref() == Some("shared")
            && let Some(index) = formula.attr("si")
        {
            let text = formula.text();
            if !text.is_empty() {
                self.shared.insert(index, (at, text));
            }
        }
    }

    /// What the cell holds, or `None` if that is nothing.
    fn show(&self, at: Cell, cell: Element) -> Option<String> {
        let value = self.value(cell);
        let Some(element) = cell.child(S, "f") else { return value };
        let mut text = element.text();
        if text.is_empty()
            && let Some((from, original)) = element.attr("si").and_then(|i| self.shared.get(&i))
        {
            let rows = i64::from(at.row) - i64::from(from.row);
            let columns = i64::from(at.column) - i64::from(from.column);
            text = formula::shift(original, rows, columns).unwrap_or_default();
        }
        let text = text.replace("_xlfn._xlws.", "").replace("_xlfn.", "");
        let array = element.attr("t").as_deref() == Some("array");
        let text = if array { format!("{{={text}}}") } else { format!("={text}") };
        let text = if imitates_layout(&text) { in_quotes(&text) } else { text };
        let value = value.unwrap_or_else(|| "not calculated yet".into());
        Some(format!("{text} → {value}"))
    }

    fn value(&self, cell: Element) -> Option<String> {
        if let Some(inline) = cell.child(S, "is") {
            return Some(quote(rich_text(inline)));
        }
        let raw = cell.child(S, "v")?.text();
        match cell.attr("t").as_deref() {
            Some("s") => {
                let text = raw.trim().parse::<usize>().ok().and_then(|i| self.strings.get(i));
                Some(text.map_or("[damaged text reference]".into(), |text| quote(text.clone())))
            }
            Some("str") => Some(quote(crate::sheet::unescape(&raw))),
            Some("b") => Some(if raw.trim() == "1" { "TRUE" } else { "FALSE" }.into()),
            Some("e") if ERRORS.contains(&raw.as_str()) => Some(raw),
            Some("e" | "d") => Some(quote(raw)),
            _ => {
                let number: Option<f64> = raw.trim().parse().ok();
                let date = number
                    .filter(|_| self.dates.is_date(cell.attr("s").as_deref()))
                    .and_then(|number| dates::to_text(number, self.dates.from_1904));
                Some(date.or(number.map(|n| n.to_string())).unwrap_or_else(|| quote(raw)))
            }
        }
    }
}

fn is_used(cell: Element) -> bool {
    cell.children().any(|e| ["v", "f", "is"].iter().any(|name| e.is(S, name)))
}

/// Whether text holds what separates cells and rows.
fn imitates_layout(text: &str) -> bool {
    text.contains(breaks_line)
        || [" | ", " → "].iter().any(|separator| text.contains(separator))
        || text.starts_with(['|', '→'])
        || text.ends_with(['|', '→'])
}

/// As a JSON string, so that it has to end where it says it does.
fn in_quotes(text: &str) -> String {
    let mut out = String::new();
    for c in serde_json::Value::from(text).to_string().chars() {
        if breaks_line(c) {
            out += &format!("\\u{:04x}", u32::from(c));
        } else {
            out.push(c);
        }
    }
    out
}

/// Puts text in quotes if it could be taken for something else: a number,
/// a formula, or the end of the cell.
fn quote(text: String) -> String {
    let ambiguous = text.is_empty()
        || text.trim() != text
        || text.starts_with(['=', '"', '{', '#'])
        || text.contains('\t')
        || imitates_layout(&text)
        || matches!(text.as_str(), "TRUE" | "FALSE")
        || text.parse::<f64>().is_ok()
        || dates::from_text(&text, false).is_some();
    if ambiguous { in_quotes(&text) } else { text }
}

fn worksheet_data<'t>(tree: &'t Tree<'t>) -> Result<Element<'t>> {
    let root = tree.root();
    root.child(S, "sheetData").filter(|_| root.is(S, "worksheet")).ok_or_else(|| {
        OfficeCoreError::Invalid("not a regular worksheet, so its cells can't be read".into())
    })
}

/// What the given cells hold now, shortened, for those that hold something.
pub fn contents(
    workbook: &mut Workbook,
    sheet: usize,
    wanted: &BTreeSet<Cell>,
) -> Result<BTreeMap<Cell, String>> {
    let part = workbook.worksheet(sheet)?;
    let (strings, dates) = (workbook.shared_strings()?, workbook.date_styles()?);
    let source = workbook.package.text(&part)?;
    let tree = Tree::parse(&source)?;
    let mut reader = Reader { strings: &strings, dates: &dates, shared: HashMap::new() };
    let mut found = BTreeMap::new();
    for (number, row) in rows_of(worksheet_data(&tree)?)? {
        for cell in cells_of(row, number)? {
            reader.pass(cell.at, cell.element);
            if wanted.contains(&cell.at)
                && let Some(shown) = reader.show(cell.at, cell.element)
            {
                found.insert(cell.at, shorten(&shown));
            }
        }
    }
    Ok(found)
}

pub fn view(path: impl AsRef<Path>, options: &ViewOptions) -> Result<View> {
    let range = match &options.range {
        Some(text) => Some(Range::parse(text).ok_or_else(|| {
            OfficeCoreError::Invalid(format!("{text:?} is not a range, such as B2:F40"))
        })?),
        None => None,
    };
    let mut workbook = Workbook::open(path)?;
    let tabs = workbook.tabs()?;
    let index = match &options.sheet {
        Some(name) => workbook.tab(Some(name))?,
        None => tabs
            .iter()
            .position(|tab| !tab.hidden && tab.worksheet.is_some())
            .or_else(|| tabs.iter().position(|tab| tab.worksheet.is_some()))
            .ok_or_else(|| OfficeCoreError::Invalid("the workbook has no worksheets".into()))?,
    };
    let part = workbook.worksheet(index)?;
    let (strings, dates) = (workbook.shared_strings()?, workbook.date_styles()?);
    let source = workbook.package.text(&part)?;
    let tree = Tree::parse(&source)?;
    let root = tree.root();
    let mut reader = Reader { strings: &strings, dates: &dates, shared: HashMap::new() };

    let mut pager = Pager::new(options.cursor, options.max_chars);
    let (mut used, mut hidden_rows) = (None::<Range>, 0);
    for (number, row) in rows_of(worksheet_data(&tree)?)? {
        let hidden = matches!(row.attr("hidden").as_deref(), Some("1" | "true"));
        let mut line = format!("{number}{}", if hidden { " (hidden)" } else { "" });
        let mut any = false;
        for cell in cells_of(row, number)? {
            reader.pass(cell.at, cell.element);
            if !is_used(cell.element) {
                continue;
            }
            let only = Range { first: cell.at, last: cell.at };
            used = Some(used.map_or(only, |range| range.including(cell.at)));
            if range.is_some_and(|range| !range.contains(cell.at)) {
                continue;
            }
            any = true;
            // In bytes, so never too short.
            if pager.wants() && line.len() <= 4 * pager.longest() {
                let shown = reader.show(cell.at, cell.element).unwrap_or_default();
                line += &format!(" | {}: {shown}", column_name(cell.at.column));
            }
        }
        if any {
            hidden_rows += usize::from(hidden);
            if pager.wants() { pager.push(&line) } else { pager.skip() }
        }
    }

    let merges = root.child(S, "mergeCells").into_iter().flat_map(|e| e.children());
    let merged: Vec<String> =
        merges.filter_map(|e| Some(Range::parse(&e.attr("ref")?)?.to_string())).collect();
    let mut notes = Vec::new();
    if merged.len() > MAX_LISTED {
        notes.push(format!("{} merged ranges; only the first {MAX_LISTED} are listed", merged.len()));
    }
    if tabs.len() > MAX_SHEETS {
        notes.push(format!("{} sheets; only the first {MAX_SHEETS} are listed", tabs.len()));
    }
    if hidden_rows > 0 {
        notes.push(format!("{hidden_rows} of the rows are hidden in Excel"));
    }
    let hidden_columns = root.child(S, "cols").into_iter().flat_map(|e| e.children());
    let hidden_columns: Vec<String> = hidden_columns
        .filter(|e| matches!(e.attr("hidden").as_deref(), Some("1" | "true")))
        .filter_map(|e| {
            let name = |attribute| Some(column_name(e.attr(attribute)?.parse().ok()?));
            Some(format!("{}:{}", name("min")?, name("max")?))
        })
        .take(MAX_LISTED)
        .collect();
    if !hidden_columns.is_empty() {
        notes.push(format!("columns hidden in Excel: {}", hidden_columns.join(", ")));
    }
    if tabs[index].hidden {
        notes.push("this sheet is hidden in Excel".into());
    }
    if workbook.needs_recalculation()? {
        notes.push(
            "values after → may be out of date: cells were changed since Excel last calculated, \
             and it will do so when it opens the file"
                .into(),
        );
    }
    Ok(View {
        revision: workbook.package.revision().to_string(),
        sheet: tabs[index].name.clone(),
        used_range: used.map(|range| range.to_string()),
        tables: workbook.tables(&part, MAX_LISTED)?,
        merged: merged.into_iter().take(MAX_LISTED).collect(),
        page: pager.finish()?,
        sheets: tabs.into_iter().take(MAX_SHEETS).map(|t| SheetInfo { name: t.name, hidden: t.hidden }).collect(),
        notes,
    })
}
