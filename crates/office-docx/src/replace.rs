//! Find and replace in one part of a document.

use crate::markup::W;
use office_core::error::Result;
use office_core::text::{Budget, Paragraph, ReplaceReport, Segment, Style, covers, is_plain, spans};
use office_core::xml::{self, Element, Tree, escape};
use std::ops::Range;

const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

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
            if is_plain(element) && !covers(bound, element) {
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

/// Replaces `find` throughout a part. Returns the new source if anything
/// changed.
pub fn replace(
    source: &str,
    find: &str,
    with: &str,
    budget: &Budget,
) -> Result<(ReplaceReport, Option<String>)> {
    let tree = Tree::parse(source)?;
    let root = tree.root();
    let bound = spans(root, |e| {
        e.is(W, "sdt") && e.child(W, "sdtPr").is_some_and(|p| p.child(W, "dataBinding").is_some())
    });
    // Copies of a text box for old versions of Word: kept in step, but not
    // counted as separate matches.
    let copies = spans(root, |e| e.is(MC, "Fallback"));

    let inside = |t: Element| {
        replacement(with, t.qualified_name().strip_suffix('t').unwrap_or_default())
    };
    let attributes = r#" xml:space="preserve""#;
    let style = Style { attributes, drop_empty: true, budget, replacement: &inside };
    let mut report = ReplaceReport::default();
    let mut edits = Vec::new();
    for element in root.descendants().filter(|e| e.is(W, "p")) {
        let found = read(element, &bound).replace(find, &style, &mut edits)?;
        if !covers(&copies, element) {
            report.replacements += found.replacements;
            report.skipped += found.skipped;
        }
    }
    let edited = if edits.is_empty() { None } else { Some(xml::apply(source, edits)?) };
    Ok((report, edited))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_replacement_that_would_not_fit_in_memory_is_refused() {
        let source = format!(
            r#"<w:body xmlns:w="{W}"><w:p><w:r><w:t>aaaaaaaaaa</w:t></w:r></w:p></w:body>"#
        );
        let with = "b".repeat(100);
        assert!(replace(&source, "a", &with, &Budget::new(1_000)).is_ok());
        assert!(replace(&source, "a", &with, &Budget::new(999)).is_err());
        let shared = Budget::new(1_500);
        assert!(replace(&source, "a", &with, &shared).is_ok());
        assert!(replace(&source, "a", &with, &shared).is_err(), "counted across parts");
    }
}
