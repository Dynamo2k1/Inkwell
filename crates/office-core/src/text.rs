//! Find and replace in text that a document stores in pieces.
//!
//! Office splits text into runs wherever formatting, spelling marks or edit
//! history change, so a phrase is often spread over several elements. The
//! format crates decide which elements belong together; this module does
//! the replacing.

use crate::error::{OfficeCoreError, Result};
use crate::xml::{Edit, Element, escape};
use std::cell::Cell;
use std::ops::Range;

/// What a find and replace did.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct ReplaceReport {
    pub replacements: usize,
    /// Matches left alone because they cross a link, tracked change, field,
    /// tab or line break, or because Office fills in that text itself.
    pub skipped: usize,
}

/// How much replacement text one call may still add. A small file can hold
/// millions of matches, so the total has to be limited, not just each part.
pub struct Budget(Cell<usize>);

impl Default for Budget {
    fn default() -> Self {
        Self::new(256 << 20)
    }
}

impl Budget {
    pub fn new(bytes: usize) -> Self {
        Self(Cell::new(bytes))
    }

    fn spend(&self, bytes: usize) -> Result<()> {
        let left = self.0.get().checked_sub(bytes).ok_or_else(|| {
            OfficeCoreError::Invalid("the replacements would make the file too large".into())
        })?;
        self.0.set(left);
        Ok(())
    }
}

/// Neighbouring text elements that a match may span, with their text.
pub type Segment<'t> = Vec<(Element<'t>, String)>;

pub struct Paragraph<'t> {
    pub segments: Vec<Segment<'t>>,
    /// What a reader sees, including the text that can't be edited.
    pub visible: String,
}

/// Whether a text element holds only text, as it should. If a damaged or
/// hostile file nests others in it, changes to them could overlap.
pub fn is_plain(element: Element) -> bool {
    element.children().next().is_none()
}

/// How a format writes a text element.
pub struct Style<'a> {
    /// Attributes for the start tag, with a leading space.
    pub attributes: &'a str,
    /// Whether a text element may be left out when nothing remains in it.
    pub drop_empty: bool,
    pub budget: &'a Budget,
    /// The replacement text.
    pub with: &'a str,
    /// Characters that need markup of their own inside the given element,
    /// such as line breaks, with that markup.
    pub special: &'a dyn Fn(Element) -> Vec<(char, String)>,
}

impl Paragraph<'_> {
    /// Replaces every match of `find` that lies within one segment.
    pub fn replace(&self, find: &str, style: &Style, edits: &mut Vec<Edit>) -> Result<ReplaceReport> {
        let mut replaced = 0;
        for segment in &self.segments {
            replaced += replace_in(segment, find, style, edits)?;
        }
        let skipped = self.visible.matches(find).count().saturating_sub(replaced);
        Ok(ReplaceReport { replacements: replaced, skipped })
    }
}

/// The replacement as it goes inside a text element. Nothing is built
/// until `size` has been charged to the budget.
struct Replacement {
    text: String,
    special: Vec<(char, String)>,
    size: usize,
}

impl Replacement {
    fn new(style: &Style, element: Element) -> Self {
        let text = escape(&style.with.replace("\r\n", "\n"));
        let special = (style.special)(element);
        let extra = special.iter().map(|(c, markup)| text.matches(*c).count().saturating_mul(markup.len()));
        let size = extra.fold(text.len(), usize::saturating_add);
        Self { text, special, size }
    }

    fn append_to(&self, out: &mut String) {
        for c in self.text.chars() {
            match self.special.iter().find(|(special, _)| *special == c) {
                Some((_, markup)) => out.push_str(markup),
                None => out.push(c),
            }
        }
    }
}

fn replace_in(
    segment: &Segment,
    find: &str,
    style: &Style,
    edits: &mut Vec<Edit>,
) -> Result<usize> {
    let joined: String = segment.iter().map(|(_, text)| text.as_str()).collect();
    let matches: Vec<Range<usize>> =
        joined.match_indices(find).map(|(at, _)| at..at + find.len()).collect();
    let mut start = 0;
    for (element, text) in segment {
        let end = start + text.len();
        let first = matches.partition_point(|m| m.end <= start);
        let touching: Vec<_> = matches[first..].iter().take_while(|m| m.start < end).collect();
        if !touching.is_empty() {
            let name = element.qualified_name();
            let (open, close) = (format!("<{name}{}>", style.attributes), format!("</{name}>"));
            let replacement = Replacement::new(style, *element);
            let (mut markup, mut position) = (open.clone(), start);
            for found in touching {
                // It goes where the match starts, and so looks like that.
                if found.start >= start {
                    markup += &escape(&joined[position..found.start]);
                    style.budget.spend(replacement.size)?;
                    replacement.append_to(&mut markup);
                }
                position = found.end.min(end);
            }
            markup += &(escape(&joined[position..end]) + &close);
            if style.drop_empty {
                markup = markup.replace(&(open + &close), "");
            }
            edits.push(element.replace(markup));
        }
        start = end;
    }
    Ok(matches.len())
}

/// The spans of the outermost matching elements, in document order.
pub fn spans(root: Element, matches: impl Fn(&Element) -> bool) -> Vec<Range<usize>> {
    let mut found: Vec<Range<usize>> = Vec::new();
    for element in root.descendants() {
        let covered = found.last().is_some_and(|last| element.span().start < last.end);
        if !covered && matches(&element) {
            found.push(element.span());
        }
    }
    found
}

/// Whether `element` lies in one of the `spans`.
pub fn covers(spans: &[Range<usize>], element: Element) -> bool {
    let start = element.span().start;
    let after = spans.partition_point(|span| span.start <= start);
    after > 0 && start < spans[after - 1].end
}
