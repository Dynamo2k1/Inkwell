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

/// Whether a character could make text look like the start of a new line.
pub fn breaks_line(c: char) -> bool {
    (c.is_control() && c != '\t') || matches!(c, '\u{2028}' | '\u{2029}')
}

/// Collects one page out of a series of entries, joined with line breaks:
/// from number `cursor` (from 0) until the page is full. Holds at least one
/// entry, cut off if it is longer than a page on its own.
///
/// Callers go through every entry, but only have to put together the ones
/// that [`Self::wants`] asks for.
pub struct Pager {
    start: usize,
    max: usize,
    content: String,
    used: usize,
    seen: usize,
    /// The first entry that didn't fit.
    next: Option<usize>,
}

impl Pager {
    pub fn new(cursor: Option<usize>, max_chars: Option<usize>) -> Self {
        Self {
            start: cursor.unwrap_or(0),
            max: max_chars.unwrap_or(DEFAULT_CHARS).clamp(1, MAX_CHARS),
            content: String::new(),
            used: 0,
            seen: 0,
            next: None,
        }
    }

    /// Whether the next entry may be part of the page.
    pub fn wants(&self) -> bool {
        self.seen >= self.start && self.next.is_none()
    }

    /// Characters of an entry worth putting together; the rest of a longer
    /// one is cut off anyway.
    pub fn longest(&self) -> usize {
        self.max + 1
    }

    /// Passes over an entry that [`Self::wants`] said no to.
    pub fn skip(&mut self) {
        self.seen += 1;
    }

    pub fn push(&mut self, entry: &str) {
        if self.wants() {
            let length = entry.chars().count() + 1;
            if self.used > 0 && self.used + length > self.max {
                self.next = Some(self.seen);
            } else if length > self.max + 1 {
                self.content.extend(entry.chars().take(self.max));
                self.content += "… [cut off; ask for more with max_chars]\n";
            } else {
                self.content += entry;
                self.content.push('\n');
            }
            self.used += length;
        }
        self.seen += 1;
    }

    pub fn finish(self) -> Result<Page> {
        if self.start > 0 && self.start >= self.seen {
            return Err(OfficeCoreError::Invalid(format!(
                "cursor {} is past the end; use a next_cursor from an earlier read, or none to \
                 start at the beginning",
                self.start
            )));
        }
        Ok(Page { content: self.content, next_cursor: self.next, total: self.seen })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn paginate(entries: &[String], cursor: Option<usize>, max: Option<usize>) -> Result<Page> {
        let mut pager = Pager::new(cursor, max);
        for entry in entries {
            if pager.wants() { pager.push(entry) } else { pager.skip() }
        }
        pager.finish()
    }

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
        assert!(page.content.starts_with(&("é".repeat(10) + "… [cut off")), "{}", page.content);
        assert_eq!(page.next_cursor, Some(1));
        assert_eq!(paginate(&entries, Some(1), Some(10)).unwrap().content, "next\n");
    }

    #[test]
    fn a_cursor_past_the_end_is_an_error_but_an_empty_document_is_not() {
        assert_eq!(paginate(&[], None, None).unwrap().content, "");
        assert!(paginate(&["a".into()], Some(1), None).is_err());
    }
}
