//! Formulas: getting new ones into the form Excel stores, and moving them
//! to another cell the way Excel does when it fills down or across.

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

/// Functions added since Excel 2007. Files store them with a prefix, and
/// Excel shows `#NAME?` without it. The list is from `rust_xlsxwriter`.
const PREFIXED: &[&str] = &[
    "ACOT", "ACOTH", "AGGREGATE", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST", "BETA.INV",
    "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV", "BITAND", "BITLSHIFT", "BITOR",
    "BITRSHIFT", "BITXOR", "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT",
    "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST", "COMBINA", "CONCAT", "CONFIDENCE.NORM",
    "CONFIDENCE.T", "COT", "COTH", "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH", "DAYS",
    "DECIMAL", "DETECTLANGUAGE", "ENCODEURL", "ERF.PRECISE", "ERFC.PRECISE", "EXPON.DIST",
    "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST", "FIELDVALUE", "FILTERXML",
    "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.ETS", "FORECAST.ETS.CONFINT",
    "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.LINEAR", "FORMULATEXT",
    "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE", "GAUSS", "HYPGEOM.DIST", "IFNA",
    "IFS", "IMAGE", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH",
    "IMTAN", "ISFORMULA", "ISOWEEKNUM", "LOGNORM.DIST", "LOGNORM.INV", "MAXIFS", "MINIFS",
    "MODE.MULT", "MODE.SNGL", "MUNIT", "NEGBINOM.DIST", "NORM.DIST", "NORM.INV",
    "NORM.S.DIST", "NORM.S.INV", "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC",
    "PERCENTILE.INC", "PERCENTOF", "PERCENTRANK.EXC", "PERCENTRANK.INC", "PERMUTATIONA",
    "PHI", "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "RANK.AVG", "RANK.EQ",
    "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST", "RRI", "SEC", "SECH", "SHEET", "SHEETS",
    "SKEW.P", "STDEV.P", "STDEV.S", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV",
    "T.INV.2T", "T.TEST", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TRANSLATE", "UNICHAR",
    "UNICODE", "VALUETOTEXT", "VAR.P", "VAR.S", "WEBSERVICE", "WEIBULL.DIST", "XLOOKUP",
    "XMATCH", "XOR", "Z.TEST",
];

/// Functions that return or work through whole arrays. In a file they need
/// extra metadata; without it Excel quietly uses a single cell of each
/// range, which gives wrong results.
const ARRAY_FUNCTIONS: &[&str] = &[
    "ANCHORARRAY", "BYCOL", "BYROW", "CHOOSECOLS", "CHOOSEROWS", "DROP", "EXPAND", "FILTER",
    "GROUPBY", "HSTACK", "IMPORTCSV", "IMPORTTEXT", "LAMBDA", "LET", "MAKEARRAY", "MAP",
    "PIVOTBY", "PY", "RANDARRAY", "REDUCE", "SCAN", "SEQUENCE", "SINGLE", "SORT", "SORTBY",
    "STOCKHISTORY", "TAKE", "TEXTSPLIT", "TOCOL", "TOROW", "TRIMRANGE", "UNIQUE", "VSTACK",
    "WRAPCOLS", "WRAPROWS",
];

const MAX_FORMULA: usize = 8_192;

/// Turns a formula as people write it into the form files hold: no leading
/// `=`, and prefixes on newer functions. Fails on mistakes that would make
/// Excel report the file as damaged.
pub fn prepare(formula: &str, sheet_exists: impl Fn(&str) -> bool) -> Result<String, String> {
    let formula = formula.trim();
    let formula = formula.strip_prefix('=').unwrap_or(formula).trim_start();
    if formula.is_empty() {
        return Err("the formula is empty".into());
    }
    if formula.encode_utf16().count() > MAX_FORMULA {
        return Err(format!("the formula is longer than Excel's limit of {MAX_FORMULA} characters"));
    }
    let mut out = String::with_capacity(formula.len() + 16);
    let (mut open, mut rest) = (Vec::new(), formula);
    while let Some(first) = rest.chars().next() {
        let length = match first {
            '"' | '\'' | '[' => {
                let length = if first == '[' { bracketed(rest) } else { quoted(rest, first) };
                let item = &rest[..length];
                let closing = if first == '[' { ']' } else { first };
                if length < 2 || !item.ends_with(closing) {
                    return Err(format!("the formula has a {first} that is never closed"));
                }
                if first == '\'' && rest[length..].starts_with('!') {
                    check_sheet(&item[1..length - 1].replace("''", "'"), &sheet_exists)?;
                }
                length
            }
            '(' | '{' => {
                open.push(first);
                1
            }
            ')' | '}' => {
                let expected = if first == ')' { '(' } else { '{' };
                if open.pop() != Some(expected) {
                    return Err(format!("the formula has a {first} without a matching {expected}"));
                }
                1
            }
            '#' => match error_value(rest) {
                1 => return Err("references to a spilled range (A1#) can't be written yet".into()),
                length => length,
            },
            ';' if open.last() != Some(&'{') => {
                return Err("separate the arguments with commas, not semicolons".into());
            }
            c if is_word(c) => {
                let length = word(rest);
                let (name, after) = rest.split_at(length);
                // After a bracket, it is a sheet of another workbook.
                if after.starts_with('!') && !out.ends_with(']') {
                    check_sheet(name, &sheet_exists)?;
                } else if after.starts_with('(') {
                    let upper = name.to_ascii_uppercase();
                    let bare = upper.trim_start_matches("_XLFN.").trim_start_matches("_XLWS.");
                    if ARRAY_FUNCTIONS.contains(&bare) {
                        return Err(format!(
                            "{bare} can't be written yet, because Excel would need extra \
                             information in the file to calculate it correctly"
                        ));
                    }
                    if PREFIXED.contains(&upper.as_str()) {
                        out += "_xlfn.";
                    }
                    // Keeps the lower case of the prefixes themselves.
                    out += if name.starts_with("_xl") { name } else { &upper };
                    rest = after;
                    continue;
                }
                length
            }
            c => c.len_utf8(),
        };
        out += &rest[..length];
        rest = &rest[length..];
    }
    match open.last() {
        Some(bracket) => Err(format!("the formula has a {bracket} that is never closed")),
        None => Ok(out),
    }
}

fn check_sheet(name: &str, exists: impl Fn(&str) -> bool) -> Result<(), String> {
    // Another workbook, or a range of sheets, is not ours to judge.
    if name.contains(['[', ']', ':']) || exists(name) {
        return Ok(());
    }
    Err(format!("the formula refers to a sheet named {name:?}, which doesn't exist"))
}

/// The length of an error value, such as `#REF!`, or 1 for a lone `#`.
fn error_value(text: &str) -> usize {
    let name = text[1..].find(|c: char| !(c.is_ascii_alphanumeric() || c == '/'));
    let end = 1 + name.unwrap_or(text.len() - 1);
    end + usize::from(text[end..].starts_with(['!', '?']) && end > 1)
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
            '#' => error_value(rest),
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
    use super::{prepare, shift};

    #[test]
    fn prepares_formulas_for_storage() {
        let sheets = |name: &str| ["Data", "Q1 Ann's"].contains(&name);
        for (formula, stored) in [
            ("=sum(A1:A3)", "SUM(A1:A3)"),
            (" = A1 & \"(;ifs(\" ", "A1 & \"(;ifs(\""),
            ("IFS(A1>1,XLOOKUP(1,A:A,B:B))", "_xlfn.IFS(A1>1,_xlfn.XLOOKUP(1,A:A,B:B))"),
            ("_xlfn.STDEV.S(A1:A3)", "_xlfn.STDEV.S(A1:A3)"),
            ("Data!A1+'Q1 Ann''s'!B2+[1]X!C3", "Data!A1+'Q1 Ann''s'!B2+[1]X!C3"),
            ("SUM({1,2;3,4})+T[[#All],[a]]", "SUM({1,2;3,4})+T[[#All],[a]]"),
            ("IF(#REF!,#N/A,{#DIV/0!})", "IF(#REF!,#N/A,{#DIV/0!})"),
            ("networkdays.intl(A1,B1)", "NETWORKDAYS.INTL(A1,B1)"),
        ] {
            assert_eq!(prepare(formula, sheets).as_deref(), Ok(stored), "{formula}");
        }
        for (formula, problem) in [
            ("=", "empty"),
            ("SUM(A1", "never closed"),
            ("SUM(A1))", "without a matching"),
            ("SUM(A1;A2)", "commas"),
            ("\"abc", "never closed"),
            ("'", "never closed"),
            ("Dta!A1", "\"Dta\""),
            ("'Q2'!A1", "\"Q2\""),
            ("SUM(FILTER(A:A,B:B>1))", "FILTER"),
            ("_xlfn._xlws.SORT(A:A)", "SORT"),
            ("SUM(A1#)", "spilled"),
        ] {
            let error = prepare(formula, sheets).unwrap_err();
            assert!(error.contains(problem), "{formula}: {error}");
        }
    }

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
