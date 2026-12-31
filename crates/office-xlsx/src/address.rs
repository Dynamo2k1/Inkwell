//! Cell addresses: `B7`, and ranges such as `A1:D5`. All 1-based.

pub const MAX_ROW: u32 = 1_048_576;
/// `XFD`.
pub const MAX_COLUMN: u32 = 16_384;

pub fn column_number(letters: &str) -> Option<u32> {
    if letters.is_empty() || letters.len() > 3 || !letters.bytes().all(|b| b.is_ascii_alphabetic()) {
        return None;
    }
    let digit = |b: u8| u32::from(b.to_ascii_uppercase() - b'A') + 1;
    let number = letters.bytes().fold(0, |total, b| total * 26 + digit(b));
    (number <= MAX_COLUMN).then_some(number)
}

pub fn column_name(mut number: u32) -> String {
    let mut name = Vec::new();
    while number > 0 {
        number -= 1;
        name.push(b'A' + (number % 26) as u8);
        number /= 26;
    }
    name.iter().rev().map(|&b| char::from(b)).collect()
}

/// Ordered by row, then column, as cells are stored in a sheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub struct Cell {
    pub row: u32,
    pub column: u32,
}

impl Cell {
    pub fn parse(text: &str) -> Option<Self> {
        let text = text.strip_prefix('$').unwrap_or(text);
        let (letters, rest) = text.split_at(text.find(|c: char| !c.is_ascii_alphabetic())?);
        let digits = rest.strip_prefix('$').unwrap_or(rest);
        if digits.starts_with(['0', '+']) {
            return None;
        }
        let row = digits.parse().ok().filter(|row| (1..=MAX_ROW).contains(row))?;
        Some(Self { row, column: column_number(letters)? })
    }
}

impl std::fmt::Display for Cell {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "{}{}", column_name(self.column), self.row)
    }
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Range {
    pub first: Cell,
    pub last: Cell,
}

impl Range {
    pub fn parse(text: &str) -> Option<Self> {
        let (first, last) = text.split_once(':').unwrap_or((text, text));
        let (first, last) = (Cell::parse(first)?, Cell::parse(last)?);
        (first.row <= last.row && first.column <= last.column).then_some(Self { first, last })
    }

    pub fn contains(&self, cell: Cell) -> bool {
        (self.first.row..=self.last.row).contains(&cell.row)
            && (self.first.column..=self.last.column).contains(&cell.column)
    }

    /// The smallest range that also covers `cell`.
    pub fn including(self, cell: Cell) -> Self {
        let first = Cell {
            row: self.first.row.min(cell.row),
            column: self.first.column.min(cell.column),
        };
        let last =
            Cell { row: self.last.row.max(cell.row), column: self.last.column.max(cell.column) };
        Self { first, last }
    }
}

impl std::fmt::Display for Range {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        if self.first == self.last {
            write!(f, "{}", self.first)
        } else {
            write!(f, "{}:{}", self.first, self.last)
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn columns_round_trip() {
        for (name, number) in [("A", 1), ("Z", 26), ("AA", 27), ("AZ", 52), ("ZZ", 702), ("XFD", MAX_COLUMN)] {
            assert_eq!(column_number(name), Some(number));
            assert_eq!(column_name(number), name);
        }
        assert_eq!(column_number("XFE"), None);
    }

    #[test]
    fn cells_parse_strictly() {
        assert_eq!(Cell::parse("$b$7"), Some(Cell { row: 7, column: 2 }));
        for bad in ["", "A", "7", "A0", "A01", "A+1", "A1048577", "A1:B2", "A 1", "É1"] {
            assert_eq!(Cell::parse(bad), None, "{bad:?}");
        }
    }
}
