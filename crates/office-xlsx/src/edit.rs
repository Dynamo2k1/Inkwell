//! Editing a workbook with a list of operations.

use crate::address::{Cell, Range};
use crate::sheet::{self, Writes};
use crate::workbook::Workbook;
use crate::{CellWriteValue, apply, formula, view};
use office_core::edit::{Change, EditReport, SaveOptions, run};
use office_core::error::{OfficeCoreError, Result};
use schemars::JsonSchema;
use serde::{Deserialize, Deserializer};
use std::collections::{BTreeMap, BTreeSet};
use std::path::Path;

/// One change to a workbook.
#[derive(Debug, Clone, Deserialize, JsonSchema)]
#[serde(tag = "op", rename_all = "snake_case", deny_unknown_fields)]
pub enum Operation {
    /// Set single cells. They keep their formatting.
    SetCells {
        /// The sheet's name. May be left out if there is only one.
        #[serde(default)]
        sheet: Option<String>,
        cells: Vec<CellEdit>,
    },
    /// Fill a block of cells, row by row.
    SetRange {
        /// The sheet's name. May be left out if there is only one.
        #[serde(default)]
        sheet: Option<String>,
        /// The top left cell, such as B2.
        start: String,
        /// The values of each row. null clears a cell.
        rows: Vec<Vec<Value>>,
        /// Whether text that starts with = is a formula (true) or plain text
        /// (false). Required if there is any.
        #[serde(default)]
        formulas: Option<bool>,
    },
}

/// A cell and what to put in it: either value or formula.
#[derive(Debug, Clone, Deserialize, JsonSchema)]
#[serde(deny_unknown_fields)]
pub struct CellEdit {
    /// Such as B7.
    pub cell: String,
    /// Text, a number, true, false, or null to clear the cell. In a cell
    /// formatted as a date, text such as 2026-12-31 or 2026-12-31T08:30:00
    /// is stored as a date.
    #[serde(default, deserialize_with = "given")]
    #[schemars(with = "Value")]
    pub value: Option<Value>,
    /// In English with commas, such as SUM(B2:B6).
    #[serde(default)]
    pub formula: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Deserialize, JsonSchema)]
#[serde(untagged)]
#[schemars(inline)]
pub enum Value {
    Boolean(bool),
    Number(f64),
    Text(String),
    Empty(()),
}

/// Tells an explicit null from a field that was left out.
fn given<'de, D: Deserializer<'de>>(value: D) -> std::result::Result<Option<Value>, D::Error> {
    Value::deserialize(value).map(Some)
}

impl From<Value> for CellWriteValue {
    fn from(value: Value) -> Self {
        match value {
            Value::Boolean(b) => Self::Boolean(b),
            Value::Number(n) => Self::Number(n),
            Value::Text(text) if text.is_empty() => Self::Empty,
            Value::Text(text) => Self::Text(text),
            Value::Empty(()) => Self::Empty,
        }
    }
}

fn invalid(message: impl Into<String>) -> OfficeCoreError {
    OfficeCoreError::Invalid(message.into())
}

fn name(operation: &Operation) -> &'static str {
    match operation {
        Operation::SetCells { .. } => "set_cells",
        Operation::SetRange { .. } => "set_range",
    }
}

/// Cells of each operation whose old and new content the report shows.
const SHOWN: usize = 10;

fn parse(cell: &str) -> Result<Cell> {
    Cell::parse(cell).ok_or_else(|| invalid(format!("{cell:?} is not a cell, such as B7")))
}

/// Carries out `operations` in order, and saves the result if all succeed.
pub fn edit(
    path: impl AsRef<Path>,
    operations: &[Operation],
    options: &SaveOptions,
) -> Result<EditReport> {
    let mut workbook = Workbook::open(path)?;
    workbook.package.check_revision(options.expected_revision.as_deref())?;
    let tabs = workbook.tabs()?;
    let sheet_exists =
        |name: &str| tabs.iter().any(|tab| tab.name.to_lowercase() == name.to_lowercase());
    let prepare = |cell: Cell, text: &str| {
        let formula = formula::prepare(text, sheet_exists);
        formula.map(CellWriteValue::Formula).map_err(|e| invalid(format!("{cell}: {e}")))
    };

    let mut all: BTreeMap<usize, Writes> = BTreeMap::new();
    let mut shown: Vec<(usize, Writes)> = Vec::new();
    let mut changes = run(operations, name, |operation| {
        let mut writes = Writes::new();
        let (sheet, target) = match operation {
            Operation::SetCells { sheet, cells } => {
                for edit in cells {
                    let cell = parse(&edit.cell)?;
                    let value = match (&edit.value, &edit.formula) {
                        (None, Some(formula)) => prepare(cell, formula)?,
                        (Some(Value::Text(text)), None) if text.starts_with('=') => {
                            return Err(invalid(format!(
                                "{cell}: to write a formula use \"formula\" instead of \"value\"; to \
                                 write text that starts with =, use set_range with formulas: false"
                            )));
                        }
                        (Some(value), None) => value.clone().into(),
                        _ => return Err(invalid(format!("{cell}: give either a value or a formula"))),
                    };
                    writes.insert(cell, value);
                }
                let first = writes.keys().next().map(Cell::to_string);
                let target = match writes.len() {
                    0 => return Err(invalid("there are no cells to set")),
                    1 => first.unwrap(),
                    n => format!("{} and {} more", first.unwrap(), n - 1),
                };
                (sheet, target)
            }
            Operation::SetRange { sheet, start, rows, formulas } => {
                let first = parse(start)?;
                let mut covered = Range { first, last: first };
                for (row, values) in (first.row..).zip(rows) {
                    for (column, value) in (first.column..).zip(values) {
                        // Checks that it's still on the sheet.
                        let cell = parse(&Cell { row, column }.to_string())?;
                        let value = match (value, formulas) {
                            (Value::Text(text), Some(true)) if text.starts_with('=') => {
                                prepare(cell, text)?
                            }
                            (Value::Text(text), None) if text.starts_with('=') => {
                                return Err(invalid(format!(
                                    "{cell}: {text:?} starts with =; set formulas to true to write \
                                     such text as formulas, or to false to write it as it is"
                                )));
                            }
                            (value, _) => value.clone().into(),
                        };
                        covered = covered.including(cell);
                        writes.insert(cell, value);
                    }
                }
                if writes.is_empty() {
                    return Err(invalid("there are no values to write"));
                }
                (sheet, covered.to_string())
            }
        };
        for (&cell, value) in &writes {
            sheet::check(cell, value)?;
        }
        let index = workbook.tab(sheet.as_deref())?;
        workbook.worksheet(index)?;
        shown.push((index, writes.iter().take(SHOWN).map(|(&c, v)| (c, v.clone())).collect()));
        all.entry(index).or_default().append(&mut writes);
        Ok(Change::new(name(operation)).at(format!("{}!{target}", tabs[index].name)))
    })?;

    // Read each sheet once before and once after, however many operations.
    let mut wanted: BTreeMap<usize, BTreeSet<Cell>> = BTreeMap::new();
    for (index, writes) in &shown {
        wanted.entry(*index).or_default().extend(writes.keys());
    }
    let look = |workbook: &mut Workbook| -> Result<BTreeMap<usize, BTreeMap<Cell, String>>> {
        let sheets = wanted.iter();
        sheets.map(|(&index, cells)| Ok((index, view::contents(workbook, index, cells)?))).collect()
    };
    let before = look(&mut workbook)?;
    let recalculate = apply(&mut workbook, all)?;
    let after = look(&mut workbook)?;
    for (change, (index, writes)) in changes.iter_mut().zip(&shown) {
        let list = |contents: &BTreeMap<usize, BTreeMap<Cell, String>>| {
            let cells = writes.keys().map(|cell| {
                let content = contents[index].get(cell).map_or("empty", String::as_str);
                format!("{cell}: {content}")
            });
            cells.collect::<Vec<_>>().join(" | ")
        };
        *change = std::mem::take(change).from_to(&list(&before), &list(&after));
    }

    let mut notes = Vec::new();
    if recalculate {
        notes.push(
            "The workbook has formulas. Their stored results may be out of date until Excel \
             opens the file and recalculates them."
                .into(),
        );
    }
    let saved = workbook.package.finish(options)?;
    Ok(EditReport { changes, saved, notes })
}
