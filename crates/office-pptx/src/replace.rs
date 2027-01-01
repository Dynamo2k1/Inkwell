//! Find and replace in one slide or notes page.

use crate::markup::A;
use office_core::error::Result;
use office_core::text::{Budget, Paragraph, ReplaceReport, Segment, Style, is_plain};
use office_core::xml::{self, Element, Tree};

/// Splits a paragraph where a replacement couldn't cross: at line breaks,
/// fields such as the slide number, and the edges of links.
fn read(paragraph: Element<'_>) -> Paragraph<'_> {
    let mut segments: Vec<Segment> = vec![Vec::new()];
    let mut visible = String::new();
    let mut link = None;
    for child in paragraph.children() {
        let text = child.child(A, "t");
        if child.is(A, "r") {
            let properties = child.child(A, "rPr");
            let target = properties.and_then(|p| p.child(A, "hlinkClick")).map(|e| e.outer_xml());
            if target != link {
                segments.push(Vec::new());
                link = target;
            }
            if let Some(element) = text {
                let text = element.text();
                visible += &text;
                if is_plain(element) {
                    segments.last_mut().unwrap().push((element, text));
                }
            }
        } else if !child.is(A, "pPr") && !child.is(A, "endParaRPr") {
            segments.push(Vec::new());
            visible += &text.map(|e| e.text()).unwrap_or_default();
            if child.is(A, "br") {
                visible.push('\n');
            }
        }
    }
    Paragraph { segments, visible }
}

/// What a reader sees in a paragraph, as a find and replace matches it.
pub fn visible_text(paragraph: Element) -> String {
    read(paragraph).visible
}

/// A line break sits between runs, so the run is closed and reopened around
/// it, with the same formatting on both sides.
fn line_break(element: Element) -> String {
    let p = element.qualified_name().strip_suffix('t').unwrap_or_default();
    let look = element.parent().and_then(|run| run.child(A, "rPr"));
    let look = look.map(|e| e.outer_xml()).unwrap_or_default();
    format!("</{p}t></{p}r><{p}br>{look}</{p}br><{p}r>{look}<{p}t>")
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
    let breaks = with.contains('\n');
    let special =
        |t: Element| if breaks { vec![('\n', line_break(t))] } else { Vec::new() };
    let style = Style { attributes: "", drop_empty: false, budget, with, special: &special };
    let mut report = ReplaceReport::default();
    let mut edits = Vec::new();
    for paragraph in tree.root().descendants().filter(|e| e.is(A, "p")) {
        let found = read(paragraph).replace(find, &style, &mut edits)?;
        report.replacements += found.replacements;
        report.skipped += found.skipped;
    }
    let edited = if edits.is_empty() { None } else { Some(xml::apply(source, edits)?) };
    Ok((report, edited))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Every line break repeats the run's formatting, which can be huge.
    #[test]
    fn repeated_formatting_counts_towards_the_size_limit() {
        let look = format!(r#"<a:rPr lang="{}"/>"#, "x".repeat(1_000));
        let source = format!(
            r#"<a:x xmlns:a="{A}"><a:p><a:r>{look}<a:t>b b</a:t></a:r></a:p></a:x>"#
        );
        assert!(replace(&source, "b", "1\n2", &Budget::new(4_000)).is_err());
        assert!(replace(&source, "b", "1\n2", &Budget::new(5_000)).is_ok());
        assert!(replace(&source, "b", "12", &Budget::new(4)).is_ok(), "no line break, no copies");
    }
}
