//! Setting cells in a worksheet part without rewriting the rest of it.

use crate::CellWriteValue;
use crate::address::{Cell, MAX_COLUMN, Range};
use crate::dates::{self, DateStyles};
use crate::formula;
use office_core::error::{OfficeCoreError, Result};
use office_core::xml::{self, Edit, Element, Tree, escape};
use std::collections::{BTreeMap, HashMap};

pub const S: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
/// Excel's limit, counted in UTF-16 units.
const MAX_TEXT: usize = 32_767;

pub type Writes = BTreeMap<Cell, CellWriteValue>;

pub struct Written {
    pub source: String,
    pub removed_formula: bool,
}

fn invalid<T>(message: impl Into<String>) -> Result<T> {
    Err(OfficeCoreError::Invalid(message.into()))
}

pub fn check(cell: Cell, value: &CellWriteValue) -> Result<()> {
    match value {
        CellWriteValue::Number(n) if !n.is_finite() => {
            invalid(format!("{cell}: {n} is not a number Excel can store"))
        }
        CellWriteValue::Text(text) if text.encode_utf16().count() > MAX_TEXT => {
            invalid(format!("{cell}: the text is longer than Excel's limit of 32,767 characters"))
        }
        _ => Ok(()),
    }
}

/// A cell already in the sheet.
pub struct Existing<'t> {
    pub at: Cell,
    pub element: Element<'t>,
}

/// The number in a row's or cell's optional `r`, or the one after `previous`.
pub fn cells_of<'t>(row: Element<'t>, number: u32) -> Result<Vec<Existing<'t>>> {
    let mut previous = 0;
    let mut cells = Vec::new();
    for element in row.children().filter(|e| e.is(S, "c")) {
        let at = match element.attr("r") {
            Some(name) => Cell::parse(&name).filter(|at| at.row == number),
            None => Some(Cell { row: number, column: previous + 1 }),
        };
        let at = at.filter(|at| at.column > previous && at.column <= MAX_COLUMN);
        let Some(at) = at else {
            return invalid(format!("the cells in row {number} are damaged or out of order"));
        };
        previous = at.column;
        cells.push(Existing { at, element });
    }
    Ok(cells)
}

pub fn rows_of<'t>(data: Element<'t>) -> Result<Vec<(u32, Element<'t>)>> {
    let mut previous = 0;
    let mut rows = Vec::new();
    for row in data.children().filter(|e| e.is(S, "row")) {
        let number = match row.attr("r") {
            Some(number) => number.parse().ok(),
            None => Some(previous + 1),
        };
        let Some(number) = number.filter(|&number| number > previous) else {
            return invalid("the sheet's rows are damaged or out of order");
        };
        previous = number;
        rows.push((number, row));
    }
    Ok(rows)
}

/// The writes inside `range`, in order.
fn inside(writes: &Writes, range: Range) -> impl Iterator<Item = (Cell, &CellWriteValue)> {
    let first = Cell { row: range.first.row, column: 0 };
    let last = Cell { row: range.last.row, column: u32::MAX };
    writes.range(first..=last).map(|(&cell, value)| (cell, value)).filter(move |(c, _)| range.contains(*c))
}

fn refuse_hidden(root: Element, writes: &Writes) -> Result<()> {
    let merges = root.child(S, "mergeCells");
    let merges = merges.into_iter().flat_map(|e| e.children()).filter(|e| e.is(S, "mergeCell"));
    for range in merges.filter_map(|e| Range::parse(&e.attr("ref")?)) {
        let mut hidden = inside(writes, range)
            .filter(|(cell, value)| *cell != range.first && !matches!(value, CellWriteValue::Empty));
        if let Some((cell, _)) = hidden.next() {
            return invalid(format!(
                "{cell} is hidden by the merged cell {range}; write to {} instead",
                range.first
            ));
        }
    }
    Ok(())
}

/// Puts new cell markup together for one sheet.
struct Markup<'a> {
    dates: &'a DateStyles,
    /// The namespace prefix the sheet uses, with its colon.
    prefix: String,
    /// Default styles of columns, as (first, last, style).
    columns: Vec<(u32, u32, String)>,
}

impl<'a> Markup<'a> {
    fn new(root: Element, dates: &'a DateStyles) -> Self {
        let name = root.qualified_name();
        let prefix = name.strip_suffix(root.local_name()).unwrap_or_default().to_string();
        let columns = root.children().filter(|e| e.is(S, "cols")).flat_map(|e| e.children());
        let columns = columns
            .filter_map(|e| {
                let number = |name| e.attr(name)?.parse().ok();
                Some((number("min")?, number("max")?, e.attr("style")?))
            })
            .take(MAX_COLUMN as usize)
            .collect();
        Self { dates, prefix, columns }
    }

    fn cell(&self, at: Cell, style: Option<&str>, value: &CellWriteValue) -> String {
        let p = &self.prefix;
        // A read shows dates as text, so the same text has to mean a date.
        let date = match value {
            CellWriteValue::Text(text) if self.dates.is_date(style) => {
                dates::from_text(text, self.dates.from_1904).map(CellWriteValue::Number)
            }
            _ => None,
        };
        let value = date.as_ref().unwrap_or(value);
        let style = style.map_or(String::new(), |s| format!(r#" s="{}""#, escape(s)));
        let (kind, content) = match value {
            CellWriteValue::Formula(text) => ("", format!("<{p}f>{}</{p}f>", escape(text))),
            CellWriteValue::Empty => return format!(r#"<{p}c r="{at}"{style}/>"#),
            CellWriteValue::Number(n) => ("", format!("<{p}v>{}</{p}v>", number(*n))),
            CellWriteValue::Boolean(b) => (r#" t="b""#, format!("<{p}v>{}</{p}v>", u8::from(*b))),
            CellWriteValue::Text(text) => (
                r#" t="inlineStr""#,
                format!(r#"<{p}is><{p}t xml:space="preserve">{}</{p}t></{p}is>"#, string(text)),
            ),
        };
        format!(r#"<{p}c r="{at}"{style}{kind}>{content}</{p}c>"#)
    }

    /// New cells take the style of their row, or else their column.
    fn new_cell(&self, at: Cell, row_style: Option<&str>, value: &CellWriteValue) -> String {
        let column = self.columns.iter().find(|(min, max, _)| (*min..=*max).contains(&at.column));
        self.cell(at, row_style.or(column.map(|(_, _, style)| style.as_str())), value)
    }

    fn row(&self, number: u32, cells: &[(Cell, &CellWriteValue)]) -> String {
        let p = &self.prefix;
        let cells: String = cells.iter().map(|(at, value)| self.new_cell(*at, None, value)).collect();
        format!(r#"<{p}row r="{number}">{cells}</{p}row>"#)
    }
}

fn number(n: f64) -> String {
    let plain = n.to_string();
    if plain.len() > 20 { format!("{n:e}") } else { plain }
}

/// Excel reads `_x0041_` in text as an escaped character, so a literal one
/// needs its first underscore escaped.
fn string(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for (at, c) in text.char_indices() {
        let code = text.as_bytes().get(at..at + 7).filter(|_| c == '_');
        let escaped = code.is_some_and(|code| {
            code[1] == b'x' && code[2..6].iter().all(u8::is_ascii_hexdigit) && code[6] == b'_'
        });
        out += if escaped { "_x005F" } else { "" };
        out.push(c);
    }
    escape(&out)
}

/// The reverse of [`string`], for text that has been read.
pub fn unescape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(at) = rest.find("_x") {
        let code = rest.get(at + 2..at + 7).and_then(|code| code.strip_suffix('_'));
        let character = code
            .filter(|code| code.bytes().all(|b| b.is_ascii_hexdigit()))
            .and_then(|code| char::from_u32(u32::from_str_radix(code, 16).ok()?));
        let end = at + if character.is_some() { 7 } else { 2 };
        out += if character.is_some() { &rest[..at] } else { &rest[..end] };
        out.extend(character);
        rest = &rest[end..];
    }
    out + rest
}

/// Sets cells in the worksheet `source`. Everything is checked before the
/// first change, so an error means nothing was written.
pub fn write(source: &str, writes: &Writes, dates: &DateStyles) -> Result<Written> {
    let tree = Tree::parse(source)?;
    let root = tree.root();
    let Some(data) = root.child(S, "sheetData").filter(|_| root.is(S, "worksheet")) else {
        return invalid("not a regular worksheet, so its cells can't be edited");
    };
    refuse_hidden(root, writes)?;
    let markup = Markup::new(root, dates);
    let rows = rows_of(data)?;
    let mut edits: Vec<Edit> = Vec::new();

    let removed = overwritten_formulas(&rows, writes)?;
    if !removed.shared.is_empty() {
        unshare(&rows, writes, &removed.shared, &markup.prefix, &mut edits)?;
    }

    // Clearing a cell that isn't there changes nothing.
    let mut pending: BTreeMap<u32, Vec<(Cell, &CellWriteValue)>> = BTreeMap::new();
    for (&cell, value) in writes {
        pending.entry(cell.row).or_default().push((cell, value));
    }
    let drop_empty = |cells: &mut Vec<(Cell, &CellWriteValue)>| {
        cells.retain(|(_, value)| !matches!(value, CellWriteValue::Empty));
        !cells.is_empty()
    };
    let mut added: Vec<Cell> = Vec::new();
    for (number, row) in rows {
        let later = pending.split_off(&number);
        for (new, mut cells) in std::mem::replace(&mut pending, later) {
            if drop_empty(&mut cells) {
                edits.push(row.insert_before(markup.row(new, &cells)));
                added.extend(cells.iter().map(|(at, _)| at));
            }
        }
        if let Some(cells) = pending.remove(&number) {
            added.extend(write_row(row, number, cells, &markup, &mut edits)?);
        }
    }
    let mut end = String::new();
    for (new, mut cells) in pending {
        if drop_empty(&mut cells) {
            end += &markup.row(new, &cells);
            added.extend(cells.iter().map(|(at, _)| at));
        }
    }
    if !end.is_empty() {
        edits.push(data.append(end));
    }

    // Some readers trust the recorded extent and would miss new cells.
    if let Some(dimension) = root.child(S, "dimension")
        && let Some(old) = dimension.attr("ref").and_then(|text| Range::parse(&text))
    {
        let new = added.iter().fold(old, |range, &cell| range.including(cell));
        if new != old {
            edits.push(dimension.set_attr("ref", Some(&new.to_string())));
        }
    }
    Ok(Written { source: xml::apply(source, edits)?, removed_formula: removed.any })
}

/// Writes to a row that exists. Returns the cells that were added.
fn write_row(
    row: Element,
    number: u32,
    writes: Vec<(Cell, &CellWriteValue)>,
    markup: &Markup,
    edits: &mut Vec<Edit>,
) -> Result<Vec<Cell>> {
    let on = |value: Option<String>| matches!(value.as_deref(), Some("1" | "true"));
    let style = row.attr("s").filter(|_| on(row.attr("customFormat")));
    let existing = cells_of(row, number)?;
    let (mut added, mut end) = (Vec::new(), String::new());
    let mut next = existing.iter().peekable();
    for (at, value) in writes {
        while next.next_if(|cell| cell.at < at).is_some() {}
        match next.peek() {
            Some(cell) if cell.at == at => {
                let style = cell.element.attr("s");
                edits.push(cell.element.replace(markup.cell(at, style.as_deref(), value)));
            }
            _ if matches!(value, CellWriteValue::Empty) => {}
            following => {
                let new = markup.new_cell(at, style.as_deref(), value);
                match following {
                    Some(cell) => edits.push(cell.element.insert_before(new)),
                    None => end += &new,
                }
                added.push(at);
            }
        }
    }
    if !end.is_empty() {
        edits.push(row.append(end));
    }
    if !added.is_empty() {
        // An optional hint about which columns are used, now out of date.
        edits.push(row.set_attr("spans", None));
    }
    Ok(added)
}

#[derive(Default)]
struct Overwritten {
    any: bool,
    /// Shared formulas that lose the cell holding their text, by index.
    shared: HashMap<String, (Cell, String)>,
}

fn overwritten_formulas(rows: &[(u32, Element)], writes: &Writes) -> Result<Overwritten> {
    let mut found = Overwritten::default();
    for (number, row) in rows {
        for cell in cells_of(*row, *number)? {
            let Some(formula) = cell.element.child(S, "f") else { continue };
            let kind = formula.attr("t").unwrap_or_default();
            if kind == "array" || kind == "dataTable" {
                let range = formula.attr("ref").and_then(|text| Range::parse(&text));
                let range = range.filter(|range| range.first != range.last);
                if let Some((at, _)) = range.and_then(|range| inside(writes, range).next()) {
                    return invalid(format!(
                        "{at} is part of an array formula or data table that fills {}; Excel \
                         doesn't allow changing one cell of it",
                        range.unwrap()
                    ));
                }
            }
            if writes.contains_key(&cell.at) {
                found.any = true;
                if let (true, Some(index), Some(_)) =
                    (kind == "shared", formula.attr("si"), formula.attr("ref"))
                {
                    found.shared.insert(index, (cell.at, formula.text()));
                }
            }
        }
    }
    Ok(found)
}

/// Gives every remaining cell of a shared formula its own copy, because
/// the cell that held the text is being overwritten.
fn unshare(
    rows: &[(u32, Element)],
    writes: &Writes,
    shared: &HashMap<String, (Cell, String)>,
    prefix: &str,
    edits: &mut Vec<Edit>,
) -> Result<()> {
    for (number, row) in rows {
        for cell in cells_of(*row, *number)? {
            let Some(formula) = cell.element.child(S, "f") else { continue };
            if writes.contains_key(&cell.at) || formula.attr("t").as_deref() != Some("shared") {
                continue;
            }
            let Some((from, text)) = formula.attr("si").and_then(|index| shared.get(&index)) else {
                continue;
            };
            let rows = i64::from(cell.at.row) - i64::from(from.row);
            let columns = i64::from(cell.at.column) - i64::from(from.column);
            let Some(moved) = formula::shift(text, rows, columns) else {
                return invalid(format!(
                    "{from} holds a formula that {} shares, and it can't be moved there; write \
                     to both cells or neither",
                    cell.at
                ));
            };
            edits.push(formula.replace(format!("<{prefix}f>{}</{prefix}f>", escape(&moved))));
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn text_that_looks_escaped_is_kept_literally() {
        assert_eq!(string("_x0041_ _x00_ é_x0041"), "_x005F_x0041_ _x00_ é_x0041");
        for text in ["_x0041_ _x00_ é_x0041", "_x_x000D_", "plain", "__x005F_x"] {
            assert_eq!(unescape(&string(text)), text);
        }
        assert_eq!(unescape("a_x000D_b"), "a\rb");
    }

    #[test]
    fn numbers_keep_their_exact_value() {
        for n in [0.1 + 0.2, 1e300, -5e-324, 7.0, 123456789012345680.0] {
            assert_eq!(number(n).parse::<f64>().unwrap(), n);
        }
        assert_eq!(number(7.0), "7");
    }

    #[test]
    fn keeps_the_prefix_the_sheet_uses() {
        let source = format!(r#"<x:worksheet xmlns:x="{S}"><x:sheetData/></x:worksheet>"#);
        let writes = Writes::from([(Cell { row: 1, column: 1 }, CellWriteValue::Number(1.0))]);
        let written = write(&source, &writes, &DateStyles::default()).unwrap().source;
        let expected = r#"<x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row></x:sheetData>"#;
        assert!(written.contains(expected), "{written}");
    }
}
