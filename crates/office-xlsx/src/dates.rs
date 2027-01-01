//! Dates. Excel stores them as a number of days, and only the cell's
//! number format says that the number is a date.

use crate::sheet::S;
use office_core::error::Result;
use office_core::xml::Tree;
use std::collections::HashMap;

/// Which of a workbook's cell styles show a date or a time of day.
#[derive(Debug, Default)]
pub struct DateStyles {
    styles: Vec<bool>,
    /// Workbooks from old Macs count from 1904.
    pub from_1904: bool,
}

/// Formats built into Excel: dates, and times of day.
const BUILT_IN: &[std::ops::RangeInclusive<u32>] = &[14..=22, 27..=36, 50..=58];

impl DateStyles {
    /// For a workbook without any cell styles.
    pub fn none(from_1904: bool) -> Self {
        Self { styles: Vec::new(), from_1904 }
    }

    pub fn parse(styles: &str, from_1904: bool) -> Result<Self> {
        let tree = Tree::parse(styles)?;
        let root = tree.root();
        let children = |name| root.child(S, name).into_iter().flat_map(|e| e.children());
        let custom: HashMap<u32, bool> = children("numFmts")
            .filter_map(|e| Some((e.attr("numFmtId")?.parse().ok()?, is_date(&e.attr("formatCode")?))))
            .collect();
        let styles = children("cellXfs")
            .filter(|e| e.is(S, "xf"))
            .map(|e| {
                let id = e.attr("numFmtId").and_then(|id| id.parse().ok()).unwrap_or(0);
                custom.get(&id).copied().unwrap_or(BUILT_IN.iter().any(|ids| ids.contains(&id)))
            })
            .collect();
        Ok(Self { styles, from_1904 })
    }

    /// `style` is a cell's `s`.
    pub fn is_date(&self, style: Option<&str>) -> bool {
        let index: usize = style.and_then(|s| s.parse().ok()).unwrap_or(0);
        self.styles.get(index).copied().unwrap_or(false)
    }
}

/// Whether a number format shows a date or time, rather than a number with
/// some text, or a length of time such as `[h]:mm`.
fn is_date(format: &str) -> bool {
    let mut chars = format.chars();
    let mut found = false;
    while let Some(c) = chars.next() {
        match c {
            '"' => _ = chars.by_ref().find(|&c| c == '"'),
            '\\' | '_' | '*' => _ = chars.next(),
            '[' => {
                let inside: String = chars.by_ref().take_while(|&c| c != ']').collect();
                if inside.chars().all(|c| matches!(c, 'h' | 'H' | 'm' | 'M' | 's' | 'S')) {
                    return false;
                }
            }
            // Only the format for positive numbers matters.
            ';' => break,
            'y' | 'Y' | 'm' | 'M' | 'd' | 'D' | 'h' | 'H' | 's' | 'S' => found = true,
            _ => {}
        }
    }
    found
}

/// Days from 1970-01-01 to the day Excel counts as 0.
fn epoch(from_1904: bool) -> i64 {
    if from_1904 { -24_107 } else { -25_569 }
}

/// Excel's last day, 9999-12-31.
const LAST_DAY: f64 = 2_958_466.0;

/// `2026-12-31`, `2026-12-31T08:30:00` or, for a time of day, `08:30:00`.
pub fn to_text(serial: f64, from_1904: bool) -> Option<String> {
    if !(0.0..LAST_DAY).contains(&serial) {
        return None;
    }
    let seconds = (serial * 86_400.0).round() as i64;
    let (day, second) = (seconds / 86_400, seconds % 86_400);
    let time = format!("{:02}:{:02}:{:02}", second / 3600, second / 60 % 60, second % 60);
    if day == 0 && !from_1904 {
        return Some(time);
    }
    // Excel has a 29 February 1900, which never was: day 60.
    if day == 60 && !from_1904 {
        return None;
    }
    let shift = i64::from(day < 60 && !from_1904);
    let (year, month, date) = civil(day + shift + epoch(from_1904));
    let date = format!("{year:04}-{month:02}-{date:02}");
    Some(if second == 0 { date } else { format!("{date}T{time}") })
}

/// The reverse of [`to_text`]. `None` if `text` isn't exactly of that form.
pub fn from_text(text: &str, from_1904: bool) -> Option<f64> {
    let number = |range: std::ops::Range<usize>| -> Option<i64> {
        let digits = text.get(range)?;
        digits.bytes().all(|b| b.is_ascii_digit()).then(|| digits.parse().ok())?
    };
    let bytes = text.as_bytes();
    let (day, time_at) = match text.len() {
        8 => (0, Some(0)),
        10 => (1, None),
        19 if bytes[10] == b'T' => (1, Some(11)),
        _ => return None,
    };
    let mut serial = 0.0;
    if day == 1 {
        if bytes[4] != b'-' || bytes[7] != b'-' {
            return None;
        }
        let (year, month, date) = (number(0..4)?, number(5..7)?, number(8..10)?);
        let day = days(year, month, date);
        if civil(day) != (year, month, date) {
            return None;
        }
        let day = day - epoch(from_1904);
        serial = (day - i64::from(day <= 60 && !from_1904)) as f64;
    }
    if let Some(at) = time_at {
        if bytes[at + 2] != b':' || bytes[at + 5] != b':' {
            return None;
        }
        let (h, m, s) = (number(at..at + 2)?, number(at + 3..at + 5)?, number(at + 6..at + 8)?);
        if h > 23 || m > 59 || s > 59 {
            return None;
        }
        serial += (h * 3600 + m * 60 + s) as f64 / 86_400.0;
    }
    let first = if day == 1 && !from_1904 { 1.0 } else { 0.0 };
    (first..LAST_DAY).contains(&serial).then_some(serial)
}

/// Year, month and day of a day counted from 1970-01-01.
/// From <https://howardhinnant.github.io/date_algorithms.html>.
fn civil(day: i64) -> (i64, i64, i64) {
    let z = day + 719_468;
    let era = z.div_euclid(146_097);
    let doe = z.rem_euclid(146_097);
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let month = if mp < 10 { mp + 3 } else { mp - 9 };
    (yoe + era * 400 + i64::from(month <= 2), month, doy - (153 * mp + 2) / 5 + 1)
}

fn days(year: i64, month: i64, day: i64) -> i64 {
    let y = year - i64::from(month <= 2);
    let yoe = y.rem_euclid(400);
    let doy = (153 * ((month + 9) % 12) + 2) / 5 + day - 1;
    y.div_euclid(400) * 146_097 + yoe * 365 + yoe / 4 - yoe / 100 + doy - 719_468
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dates_match_excel() {
        for (serial, text) in [
            (1.0, "1900-01-01"),
            (59.0, "1900-02-28"),
            (61.0, "1900-03-01"),
            (36_526.0, "2000-01-01"),
            (45_351.0, "2024-02-29"),
            (46_387.5, "2026-12-31T12:00:00"),
            (2_958_465.0, "9999-12-31"),
            (0.25, "06:00:00"),
        ] {
            assert_eq!(to_text(serial, false).as_deref(), Some(text));
            assert_eq!(from_text(text, false), Some(serial));
        }
        assert_eq!(to_text(0.0, true).as_deref(), Some("1904-01-01"));
        assert_eq!(from_text("2026-12-31", true), Some(46_387.0 - 1_462.0));
        assert_eq!(to_text(60.0, false), None);
        assert_eq!(to_text(-1.0, false), None);
        for bad in ["2026-02-30", "2026-13-01", "1899-12-31", "2026/01/01", "24:00:00", "20260101aa", "é026-01-01"] {
            assert_eq!(from_text(bad, false), None, "{bad}");
        }
    }

    #[test]
    fn recognises_date_formats() {
        for format in ["yyyy-mm-dd", "d/m/yy", "[$-409]h:mm AM/PM;@", r#"dd" of "mmmm"#, "[Red]mmm"] {
            assert!(is_date(format), "{format}");
        }
        for format in ["General", "0.00E+00", r#"0" days""#, "[h]:mm", r"0\d", "[Red]0;yyyy", "#,##0_d"] {
            assert!(!is_date(format), "{format}");
        }
    }
}
