//! Find and replace in one part of a document.
//!
//! Word splits text into runs wherever formatting, spelling marks or edit
//! history change, so a phrase is often spread over several `w:t` elements.
//! They are searched as one text, up to the next thing that separates them.

use crate::ReplaceReport;
use crate::markup::W;
use office_core::error::Result;
use office_core::xml::{self, Edit, Element, Tree, escape};
use std::ops::Range;

const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

/// Text elements next to each other, all in the same container.
type Segment<'t> = Vec<(Element<'t>, String)>;

struct Paragraph<'t> {
    segments: Vec<Segment<'t>>,
    /// What a reader sees, including the text that can't be edited.
    visible: String,
}

/// The spans of the outermost elements that match, in document order.
fn spans(root: Element, matches: impl Fn(&Element) -> bool) -> Vec<Range<usize>> {
    let mut found: Vec<Range<usize>> = Vec::new();
    for element in root.descendants() {
        let covered = found.last().is_some_and(|last| element.span().start < last.end);
        if !covered && matches(&element) {
            found.push(element.span());
        }
    }
    found
}

fn covers(spans: &[Range<usize>], element: Element) -> bool {
    let start = element.span().start;
    let after = spans.partition_point(|span| span.start <= start);
    after > 0 && start < spans[after - 1].end
}

/// Splits a paragraph where a replacement couldn't cross: at links, tracked
/// changes, fields, notes, pictures, tabs and line breaks. Text in `bound`
/// controls comes from elsewhere, and Word would undo a change to it.
fn read<'t>(paragraph: Element<'t>, bound: &[Range<usize>]) -> Paragraph<'t> {
    let mut segments: Vec<Segment> = vec![Vec::new()];
    let mut visible = String::new();
    let mut container = None;
    let mut skip_to = 0;
    for element in paragraph.descendants() {
        if element.span().start < skip_to {
            continue;
        }
        // Text boxes hold paragraphs of their own. Text that was moved
        // away has to keep matching the place it was moved to.
        if element.is(W, "p") || element.is(W, "moveFrom") {
            skip_to = element.span().end;
            continue;
        }
        let Some(run) = element.parent().filter(|e| e.is(W, "r")) else { continue };
        let is = |name| element.is(W, name);
        if is("rPr") || is("lastRenderedPageBreak") {
            continue;
        }
        let place = run.parent().map(|e| e.span().start);
        if !is("t") || place != container {
            segments.push(Vec::new());
            container = place;
        }
        if is("t") {
            let text = element.text();
            visible += &text;
            if !covers(bound, element) {
                segments.last_mut().unwrap().push((element, text));
            }
        } else if is("tab") {
            visible.push('\t');
        } else if is("br") || is("cr") {
            visible.push('\n');
        }
    }
    Paragraph { segments, visible }
}

/// The replacement as the inside of a `w:t`, closing and reopening it
/// around line breaks and tabs.
fn replacement(text: &str, prefix: &str) -> String {
    let split = |name| format!(r#"</{prefix}t><{prefix}{name}/><{prefix}t xml:space="preserve">"#);
    let text = text.replace("\r\n", "\n");
    escape(&text).replace('\t', &split("tab")).replace('\n', &split("br"))
}

/// Replaces every match in one segment and returns how many there were.
fn replace_in(segment: &Segment, find: &str, with: &str, edits: &mut Vec<Edit>) -> usize {
    let joined: String = segment.iter().map(|(_, text)| text.as_str()).collect();
    let matches: Vec<Range<usize>> =
        joined.match_indices(find).map(|(at, _)| at..at + find.len()).collect();
    let mut start = 0;
    for (element, text) in segment {
        let end = start + text.len();
        let first = matches.partition_point(|m| m.end <= start);
        let touching: Vec<_> = matches[first..].iter().take_while(|m| m.start < end).collect();
        if !touching.is_empty() {
            let prefix = element.qualified_name().strip_suffix('t').unwrap_or_default();
            let open = format!(r#"<{prefix}t xml:space="preserve">"#);
            let close = format!("</{prefix}t>");
            let (mut markup, mut position) = (open.clone(), start);
            for found in touching {
                if found.start >= start {
                    markup += &escape(&joined[position..found.start]);
                    // It goes where the match starts, and so looks like that.
                    markup += &replacement(with, prefix);
                }
                position = found.end.min(end);
            }
            markup += &(escape(&joined[position..end]) + &close);
            edits.push(element.replace(markup.replace(&(open + &close), "")));
        }
        start = end;
    }
    matches.len()
}

/// Replaces `find` throughout a part. Returns the new source if anything
/// changed.
pub fn replace(source: &str, find: &str, with: &str) -> Result<(ReplaceReport, Option<String>)> {
    let tree = Tree::parse(source)?;
    let root = tree.root();
    let bound = spans(root, |e| {
        e.is(W, "sdt") && e.child(W, "sdtPr").is_some_and(|p| p.child(W, "dataBinding").is_some())
    });
    // Copies of a text box for old versions of Word: kept in step, but not
    // counted as separate matches.
    let copies = spans(root, |e| e.is(MC, "Fallback"));

    let mut report = ReplaceReport::default();
    let mut edits = Vec::new();
    for element in root.descendants().filter(|e| e.is(W, "p")) {
        let paragraph = read(element, &bound);
        let mut replaced = 0;
        for segment in &paragraph.segments {
            replaced += replace_in(segment, find, with, &mut edits);
        }
        if !covers(&copies, element) {
            report.replacements += replaced;
            report.skipped += paragraph.visible.matches(find).count().saturating_sub(replaced);
        }
    }
    let edited = (!edits.is_empty()).then(|| xml::apply(source, edits));
    Ok((report, edited))
}
