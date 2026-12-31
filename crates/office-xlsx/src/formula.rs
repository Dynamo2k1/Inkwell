//! Moving a formula to another cell the way Excel does when it is filled
//! down or across: relative references move along, everything else stays.

use crate::address::{MAX_COLUMN, MAX_ROW, column_name, column_number};

#[derive(Clone, Copy)]
enum Reference<'a> {
    Cell { column: Part<'a>, row: Part<'a> },
    Column(Part<'a>),
    Row(Part<'a>),
}

/// One half of a reference, such as `$B` or `7`.
#[derive(Clone, Copy)]
struct Part<'a> {
    absolute: bool,
    text: &'a str,
}

fn split_part(text: &str, belongs: impl Fn(u8) -> bool) -> (Part<'_>, &str) {
    let rest = text.strip_prefix('$');
    let (absolute, body) = (rest.is_some(), rest.unwrap_or(text));
    let end = body.bytes().position(|b| !belongs(b)).unwrap_or(body.len());
    (Part { absolute, text: &body[..end] }, &body[end..])
}

fn parse(token: &str) -> Option<Reference<'_>> {
    let (column, rest) = split_part(token, |b| b.is_ascii_alphabetic());
    if column.text.is_empty() {
        let (row, rest) = split_part(token, |b| b.is_ascii_digit());
        let valid = rest.is_empty() && (1..=MAX_ROW).contains(&row.text.parse().ok()?);
        return valid.then_some(Reference::Row(row));
    }
    column_number(column.text)?;
    if rest.is_empty() {
        return Some(Reference::Column(column));
    }
    let (row, rest) = split_part(rest, |b| b.is_ascii_digit());
    let valid = rest.is_empty() && (1..=MAX_ROW).contains(&row.text.parse().ok()?);
    valid.then_some(Reference::Cell { column, row })
}

fn is_word(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '$' | '\\' | '?')
}

/// The length of the word at the start of `text`.
fn word(text: &str) -> usize {
    text.find(|c| !is_word(c)).unwrap_or(text.len())
}

/// The length of a quoted item, where a doubled quote stands for one.
fn quoted(text: &str, quote: char) -> usize {
    let mut rest = 1;
    while let Some(at) = text[rest..].find(quote) {
        rest += at + 1;
        if !text[rest..].starts_with(quote) {
            return rest;
        }
        rest += 1;
    }
    text.len()
}

/// The length of a bracketed item: a table column or another workbook.
fn bracketed(text: &str) -> usize {
    let (mut depth, mut escaped) = (0, false);
    for (at, c) in text.char_indices() {
        match c {
            _ if escaped => escaped = false,
            '\'' => escaped = true,
            '[' => depth += 1,
            ']' => {
                depth -= 1;
                if depth == 0 {
                    return at + 1;
                }
            }
            _ => {}
        }
    }
    text.len()
}

/// `None` if a reference would end up outside the sheet.
pub fn shift(formula: &str, rows: i64, columns: i64) -> Option<String> {
    let column = |part: Part| -> Option<String> {
        if part.absolute {
            return Some(format!("${}", part.text));
        }
        let moved = i64::from(column_number(part.text)?) + columns;
        (1..=i64::from(MAX_COLUMN)).contains(&moved).then(|| column_name(moved as u32))
    };
    let row = |part: Part| -> Option<String> {
        if part.absolute {
            return Some(format!("${}", part.text));
        }
        let moved = part.text.parse::<i64>().ok()? + rows;
        (1..=i64::from(MAX_ROW)).contains(&moved).then(|| moved.to_string())
    };

    let mut out = String::with_capacity(formula.len() + 8);
    let mut rest = formula;
    while let Some(first) = rest.chars().next() {
        let length = match first {
            '"' | '\'' => quoted(rest, first),
            '[' => bracketed(rest),
            // An error value, such as #REF!.
            '#' => {
                let name = rest[1..].find(|c: char| !(c.is_ascii_alphanumeric() || c == '/'));
                let end = 1 + name.unwrap_or(rest.len() - 1);
                end + usize::from(rest[end..].starts_with(['!', '?']) && end > 1)
            }
            c if is_word(c) => {
                let length = word(rest);
                let after = &rest[length..];
                // Not references: functions, sheet names and table names.
                let reference = parse(&rest[..length]).filter(|_| !after.starts_with(['(', '!', '[']));
                // A whole column or row only counts as part of a range.
                let second = after.strip_prefix(':').map(|r| (&r[..word(r)], &r[word(r)..]));
                let second = second.filter(|(_, next)| !next.starts_with(['(', '!', '[']));
                match (reference, second.and_then(|(token, _)| Some((parse(token)?, token)))) {
                    (Some(Reference::Cell { column: c, row: r }), _) => {
                        out += &(column(c)? + &row(r)?);
                    }
                    (Some(Reference::Column(a)), Some((Reference::Column(b), token))) => {
                        out += &format!("{}:{}", column(a)?, column(b)?);
                        rest = &rest[length + 1 + token.len()..];
                        continue;
                    }
                    (Some(Reference::Row(a)), Some((Reference::Row(b), token))) => {
                        out += &format!("{}:{}", row(a)?, row(b)?);
                        rest = &rest[length + 1 + token.len()..];
                        continue;
                    }
                    _ => out += &rest[..length],
                }
                rest = after;
                continue;
            }
            c => c.len_utf8(),
        };
        out += &rest[..length];
        rest = &rest[length..];
    }
    Some(out)
}

#[cfg(test)]
mod tests {
    use super::shift;

    #[test]
    fn moves_only_relative_references() {
        for (formula, moved) in [
            ("A1+$A1+A$1+$A$1", "B3+$A3+B$1+$A$1"),
            ("SUM(A1:B2,C:C,$D:E,1:1,$2:3)", "SUM(B3:C4,D:D,$D:F,3:3,$2:5)"),
            ("LOG10(Z9)+ATAN2(1,2)", "LOG10(AA11)+ATAN2(1,2)"),
            ("Sheet1!A1+'Q1 ''A1'''!A1", "Sheet1!B3+'Q1 ''A1'''!B3"),
            ("[1]Data!A1+Jan:Mar!A1", "[1]Data!B3+Jan:Mar!B3"),
            (r#"IF(A1="A1 ""A1""",TRUE,#N/A)"#, r#"IF(B3="A1 ""A1""",TRUE,#N/A)"#),
            ("Sales[A1]+Sales[[#This Row],[a']A1]]*A1", "Sales[A1]+Sales[[#This Row],[a']A1]]*B3"),
            ("#REF!+A1#*1.5E3+1E+3", "#REF!+B3#*1.5E3+1E+3"),
            ("rate_A1+TAX.A1+ÄA1+total", "rate_A1+TAX.A1+ÄA1+total"),
            ("_xlfn.XLOOKUP(a1,B:B,C:C)", "_xlfn.XLOOKUP(B3,C:C,D:D)"),
            ("ABCD1+A1048577+XFE1", "ABCD1+A1048577+XFE1"),
            ("\"unterminated A1", "\"unterminated A1"),
        ] {
            assert_eq!(shift(formula, 2, 1).as_deref(), Some(moved), "{formula}");
            assert_eq!(shift(formula, 0, 0).map(|f| f.to_uppercase()), Some(formula.to_uppercase()));
        }
    }

    #[test]
    fn refuses_to_leave_the_sheet() {
        assert_eq!(shift("A1", -1, 0), None);
        assert_eq!(shift("A1", 0, -1), None);
        assert_eq!(shift("XFD1", 0, 1), None);
        assert_eq!(shift("1048576:1048576", 1, 0), None);
        assert_eq!(shift("$A$1", -5, -5).as_deref(), Some("$A$1"));
    }
}
