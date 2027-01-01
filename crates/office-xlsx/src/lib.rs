//! Read/create/edit surface for `.xlsx`.
//!
//! Reading and creating go through `office_oxide`. Editing patches the
//! original package instead (see [`office_core::package`]). For now it only
//! sets cell values: adding sheets and styling cells is possible when
//! creating a workbook, not in an existing one.

mod address;
mod dates;
mod edit;
mod formula;
mod sheet;
mod view;
mod workbook;

use address::Cell;
pub use edit::{CellEdit, Operation, Value, edit};
pub use view::{SheetInfo, TableInfo, View, ViewOptions, view};
use office_core::error::{OfficeCoreError, Result};
use office_core::opc::{CreateSession, ReadHandle};
use office_oxide::ir::DocumentIR;
use office_oxide::xlsx::write::{CellData, CellStyle, XlsxWriter};
use sheet::Writes;
use std::collections::BTreeMap;
use std::path::Path;
use workbook::Workbook;

pub struct XlsxRead {
    pub ir: DocumentIR,
    pub plain_text: String,
    pub markdown: String,
}

pub fn read(path: impl AsRef<Path>) -> Result<XlsxRead> {
    let handle = ReadHandle::open(path)?;
    Ok(XlsxRead { plain_text: handle.plain_text(), markdown: handle.to_markdown(), ir: handle.to_ir() })
}

fn require_xlsx(handle: &ReadHandle) -> Result<()> {
    if handle.format() != office_oxide::DocumentFormat::Xlsx {
        return Err(OfficeCoreError::Io(std::io::Error::new(
            std::io::ErrorKind::InvalidInput,
            "source file is not an xlsx",
        )));
    }
    Ok(())
}

/// A single cell's value plus optional styling, for `create`'s sheet
/// data. Mirrors `office_oxide::xlsx::write::CellData`/`CellStyle`
/// without exposing those types in this crate's public signatures.
#[derive(Debug, Clone, Default)]
pub struct CellSpec {
    pub value: CellKind,
    pub bold: bool,
    pub italic: bool,
    pub font_color_hex: Option<String>,
    pub background_hex: Option<String>,
    pub number_format_code: Option<String>,
}

#[derive(Debug, Clone, Default)]
pub enum CellKind {
    #[default]
    Empty,
    Text(String),
    Number(f64),
    Boolean(bool),
}

impl CellSpec {
    pub fn text(s: impl Into<String>) -> Self {
        Self { value: CellKind::Text(s.into()), ..Default::default() }
    }

    pub fn number(n: f64) -> Self {
        Self { value: CellKind::Number(n), ..Default::default() }
    }

    fn has_style(&self) -> bool {
        self.bold
            || self.italic
            || self.font_color_hex.is_some()
            || self.background_hex.is_some()
            || self.number_format_code.is_some()
    }

    fn style(&self) -> CellStyle {
        let mut style = CellStyle::new();
        if self.bold {
            style = style.bold();
        }
        if self.italic {
            style = style.italic();
        }
        if let Some(c) = &self.font_color_hex {
            style = style.font_color(c.clone());
        }
        if let Some(c) = &self.background_hex {
            style = style.background(c.clone());
        }
        if let Some(code) = &self.number_format_code {
            style = style.number_format_code(code.clone());
        }
        style
    }

    fn into_cell_data(self) -> CellData {
        match self.value {
            CellKind::Empty => CellData::Empty,
            CellKind::Text(s) => CellData::String(s),
            CellKind::Number(n) => CellData::Number(n),
            CellKind::Boolean(b) => CellData::Boolean(b),
        }
    }
}

/// One sheet's worth of rows for `create`.
pub struct SheetSpec {
    pub name: String,
    pub rows: Vec<Vec<CellSpec>>,
}

/// Creates a brand-new `.xlsx` with one or more sheets, failing if `dest`
/// already exists. This is the only place multi-sheet authoring and
/// per-cell styling are available — see the module-level doc for why.
pub fn create(dest: impl AsRef<Path>, sheets: Vec<SheetSpec>) -> Result<()> {
    let mut writer = XlsxWriter::new();
    for sheet in sheets {
        let mut sheet_data = writer.add_sheet(&sheet.name);
        for (row_idx, row) in sheet.rows.into_iter().enumerate() {
            for (col_idx, cell) in row.into_iter().enumerate() {
                if cell.has_style() {
                    let style = cell.style();
                    let data = cell.into_cell_data();
                    sheet_data.set_cell_styled(row_idx, col_idx, data, style);
                } else {
                    let data = cell.into_cell_data();
                    sheet_data.set_cell(row_idx, col_idx, data);
                }
            }
        }
    }
    let session = CreateSession::new(writer);
    session.save(dest, |w, path| Ok(w.save(path)?))
}

/// What [`write_cells`] did.
#[derive(Debug, Clone, PartialEq)]
pub struct WriteReport {
    pub cells_written: usize,
    /// The workbook has formulas. The results stored with them may be out
    /// of date until Excel recalculates them, which it does on opening.
    pub formulas_need_recalculation: bool,
}

/// Sets cell values in an existing workbook, in place. Sheets are counted
/// from 0 in tab order. Either every write succeeds or the file is left
/// alone, and nothing but the given cells changes: they keep their style,
/// and formulas that shared text with an overwritten one get their own.
///
/// Writes that would leave the workbook damaged or be invisible are
/// refused: table headers, parts of an array formula, and cells hidden by
/// a merged one.
pub fn write_cells(
    path: impl AsRef<Path>,
    writes: Vec<(usize, String, CellWriteValue)>,
) -> Result<WriteReport> {
    let mut sheets: BTreeMap<usize, Writes> = BTreeMap::new();
    for (sheet, name, value) in writes {
        let cell = Cell::parse(&name)
            .ok_or_else(|| OfficeCoreError::Invalid(format!("{name:?} is not a cell, such as B7")))?;
        sheet::check(cell, &value)?;
        sheets.entry(sheet).or_default().insert(cell, value);
    }
    let cells_written = sheets.values().map(BTreeMap::len).sum();
    let mut workbook = Workbook::open(path)?;
    let formulas_need_recalculation = apply(&mut workbook, sheets)?;
    workbook.package.save()?;
    Ok(WriteReport { cells_written, formulas_need_recalculation })
}

/// Writes cells, by sheet. Returns whether formulas have to be recalculated.
fn apply(workbook: &mut Workbook, sheets: BTreeMap<usize, Writes>) -> Result<bool> {
    let mut formulas_changed = false;
    for (index, writes) in sheets {
        formulas_changed |= workbook.write(index, &writes)?;
    }
    if formulas_changed {
        workbook.drop_calculation_chain()?;
    }
    let recalculate = workbook.has_formulas()?;
    if recalculate {
        workbook.recalculate_on_open()?;
    }
    Ok(recalculate)
}

#[derive(Debug, Clone)]
pub enum CellWriteValue {
    Empty,
    Text(String),
    Number(f64),
    Boolean(bool),
    /// In the form files hold; see `formula::prepare`.
    Formula(String),
}

/// Validates `path` is an `.xlsx` before any read-side tool trusts it is
/// (format crates must call this explicitly — `office-core` stays
/// format-agnostic).
pub fn assert_is_xlsx(path: impl AsRef<Path>) -> Result<()> {
    let handle = ReadHandle::open(path)?;
    require_xlsx(&handle)
}
