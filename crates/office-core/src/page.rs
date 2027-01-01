//! Reading long documents a page at a time.

use crate::error::{OfficeCoreError, Result};

/// Characters a page holds unless the caller says otherwise. Clients cut
/// results off, or move them out of the model's sight, somewhere above this.
pub const DEFAULT_CHARS: usize = 20_000;
pub const MAX_CHARS: usize = 200_000;

#[derive(Debug, Clone, PartialEq)]
pub struct Page {
    pub content: String,
    /// Where the next page starts, unless this is the last.
    pub next_cursor: Option<usize>,
    pub total: usize,
}

/// Joins `entries` with line breaks, from number `cursor` (from 0) until
/// `max_chars` is reached. Always holds at least one entry, cut off if it is
/// longer than a page on its own.
pub fn paginate(
    entries: &[String],
    cursor: Option<usize>,
    max_chars: Option<usize>,
) -> Result<Page> {
    let max = max_chars.unwrap_or(DEFAULT_CHARS).clamp(1, MAX_CHARS);
    let start = cursor.unwrap_or(0);
    if start > 0 && start >= entries.len() {
        return Err(OfficeCoreError::Invalid(format!(
            "cursor {start} is past the end; use a next_cursor from an earlier read, or none to \
             start at the beginning"
        )));
    }
    let (mut content, mut used, mut next) = (String::new(), 0, start);
    for entry in &entries[start.min(entries.len())..] {
        let length = entry.chars().count() + 1;
        if used + length > max && next > start {
            break;
        }
        if length > max {
            content.extend(entry.chars().take(max));
            content += &format!("… [cut off: {} characters in total]\n", length - 1);
        } else {
            content += entry;
            content.push('\n');
        }
        used += length;
        next += 1;
    }
    let next_cursor = (next < entries.len()).then_some(next);
    Ok(Page { content, next_cursor, total: entries.len() })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pages_cover_everything_once() {
        let entries: Vec<String> = (0..100).map(|n| format!("entry {n} é")).collect();
        let (mut cursor, mut all, mut pages) = (None, String::new(), 0);
        loop {
            let page = paginate(&entries, cursor, Some(100)).unwrap();
            assert!(page.content.chars().count() <= 100);
            assert_eq!(page.total, 100);
            all += &page.content;
            pages += 1;
            cursor = page.next_cursor;
            if cursor.is_none() {
                break;
            }
        }
        assert_eq!(all, entries.join("\n") + "\n");
        assert!(pages > 5);
    }

    #[test]
    fn an_entry_longer_than_a_page_is_cut_off_but_passed() {
        let entries = ["é".repeat(50), "next".to_string()];
        let page = paginate(&entries, None, Some(10)).unwrap();
        assert_eq!(page.content, format!("{}… [cut off: 50 characters in total]\n", "é".repeat(10)));
        assert_eq!(page.next_cursor, Some(1));
    }

    #[test]
    fn a_cursor_past_the_end_is_an_error_but_an_empty_document_is_not() {
        assert_eq!(paginate(&[], None, None).unwrap().content, "");
        assert!(paginate(&["a".into()], Some(1), None).is_err());
    }
}
