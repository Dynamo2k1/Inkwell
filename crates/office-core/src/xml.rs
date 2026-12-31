//! A read-only XML tree that remembers where every element sits in the
//! source text, so an edit can splice new markup into the original instead
//! of re-serialising it. Whatever an edit doesn't touch stays byte-for-byte
//! as the author's application wrote it.

use crate::error::{OfficeCoreError, Result};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;
use std::borrow::Cow;
use std::ops::Range;

#[derive(Debug)]
struct Node {
    parent: Option<usize>,
    first_child: Option<usize>,
    next_sibling: Option<usize>,
    namespace: usize,
    /// Whole element, from `<` of the start tag to past `>` of the end tag.
    span: Range<usize>,
    /// Between the tags; empty at the end of the tag for `<a/>`.
    inner: Range<usize>,
}

#[derive(Debug)]
pub struct Tree<'a> {
    source: &'a str,
    nodes: Vec<Node>,
    namespaces: Vec<String>,
}

fn malformed(detail: impl std::fmt::Display) -> OfficeCoreError {
    OfficeCoreError::Invalid(format!("malformed XML: {detail}"))
}

fn too_complex(what: &str) -> OfficeCoreError {
    OfficeCoreError::Invalid(format!("the document has too many XML {what} to edit safely"))
}

/// A few bytes of markup become a much larger node, so a small file could
/// otherwise be crafted to use up all memory. Far above any real document.
#[derive(Clone, Copy)]
struct Limits {
    elements: usize,
    namespaces: usize,
}

const LIMITS: Limits = Limits { elements: 5_000_000, namespaces: 1_000 };

impl<'a> Tree<'a> {
    pub fn parse(source: &'a str) -> Result<Self> {
        Self::parse_within(source, LIMITS)
    }

    fn parse_within(source: &'a str, limits: Limits) -> Result<Self> {
        let mut reader = quick_xml::NsReader::from_str(source);
        let mut tree = Tree { source, nodes: Vec::new(), namespaces: vec![String::new()] };
        let mut open: Vec<usize> = Vec::new();
        // The most recent child of each open element, to link siblings.
        let mut last_child: Vec<Option<usize>> = Vec::new();
        loop {
            let start = reader.buffer_position() as usize;
            let (resolved, event) = reader.read_resolved_event().map_err(malformed)?;
            let namespace = match (&event, resolved) {
                (Event::Start(_) | Event::Empty(_), ResolveResult::Bound(ns)) => {
                    let uri: &str = ns.0;
                    match tree.namespaces.iter().position(|known| known == uri) {
                        Some(index) => index,
                        None if tree.namespaces.len() >= limits.namespaces => {
                            return Err(too_complex("namespaces"));
                        }
                        None => {
                            tree.namespaces.push(uri.to_string());
                            tree.namespaces.len() - 1
                        }
                    }
                }
                (Event::Start(_) | Event::Empty(_), ResolveResult::Unknown(prefix)) => {
                    return Err(malformed(format!("undeclared prefix {prefix:?}")));
                }
                _ => 0,
            };
            let end = reader.buffer_position() as usize;
            match event {
                Event::Start(_) | Event::Empty(_) => {
                    let id = tree.nodes.len();
                    if id >= limits.elements {
                        return Err(too_complex("elements"));
                    }
                    if open.is_empty() && id > 0 {
                        return Err(malformed("more than one root element"));
                    }
                    if let (Some(&parent), Some(last)) = (open.last(), last_child.last_mut()) {
                        match last.replace(id) {
                            Some(previous) => tree.nodes[previous].next_sibling = Some(id),
                            None => tree.nodes[parent].first_child = Some(id),
                        }
                    }
                    tree.nodes.push(Node {
                        parent: open.last().copied(),
                        first_child: None,
                        next_sibling: None,
                        namespace,
                        span: start..end,
                        inner: end..end,
                    });
                    if matches!(event, Event::Start(_)) {
                        open.push(id);
                        last_child.push(None);
                    }
                }
                Event::End(_) => {
                    let id = open.pop().ok_or_else(|| malformed("unexpected end tag"))?;
                    last_child.pop();
                    tree.nodes[id].inner.end = start;
                    tree.nodes[id].span.end = end;
                }
                Event::Eof => break,
                _ => {}
            }
        }
        if !open.is_empty() {
            return Err(malformed("unexpected end of file"));
        }
        if tree.nodes.is_empty() {
            return Err(malformed("no root element"));
        }
        Ok(tree)
    }

    pub fn root(&self) -> Element<'_> {
        Element { tree: self, id: 0 }
    }
}

#[derive(Clone, Copy)]
pub struct Element<'t> {
    tree: &'t Tree<'t>,
    id: usize,
}

impl<'t> Element<'t> {
    fn node(&self) -> &'t Node {
        &self.tree.nodes[self.id]
    }

    fn at(&self, id: Option<usize>) -> Option<Element<'t>> {
        id.map(|id| Element { tree: self.tree, id })
    }

    /// The start tag's contents, without the angle brackets.
    fn tag(&self) -> BytesStart<'t> {
        let node = self.node();
        let end = if self.is_self_closing() { node.span.end - 2 } else { node.inner.start - 1 };
        let content = &self.tree.source[node.span.start + 1..end];
        let name = content.find(|c: char| c.is_ascii_whitespace()).unwrap_or(content.len());
        BytesStart::from_content(content, name)
    }

    fn is_self_closing(&self) -> bool {
        let node = self.node();
        node.inner.start == node.span.end
    }

    /// The name as written, prefix included.
    pub fn qualified_name(&self) -> &'t str {
        let rest = &self.tree.source[self.node().span.start + 1..];
        let end = rest.find(|c: char| c.is_ascii_whitespace() || c == '/' || c == '>');
        &rest[..end.unwrap_or(rest.len())]
    }

    pub fn local_name(&self) -> &'t str {
        let name = self.qualified_name();
        name.rsplit_once(':').map_or(name, |(_, local)| local)
    }

    pub fn namespace(&self) -> &'t str {
        &self.tree.namespaces[self.node().namespace]
    }

    pub fn is(&self, namespace: &str, local: &str) -> bool {
        self.local_name() == local && self.namespace() == namespace
    }

    pub fn span(&self) -> Range<usize> {
        self.node().span.clone()
    }

    /// The markup between the element's tags.
    pub fn inner_xml(&self) -> &'t str {
        &self.tree.source[self.node().inner.clone()]
    }

    pub fn parent(&self) -> Option<Element<'t>> {
        self.at(self.node().parent)
    }

    pub fn children(&self) -> impl Iterator<Item = Element<'t>> + use<'t> {
        std::iter::successors(self.at(self.node().first_child), |e| e.at(e.node().next_sibling))
    }

    pub fn child(&self, namespace: &str, local: &str) -> Option<Element<'t>> {
        self.children().find(|e| e.is(namespace, local))
    }

    /// Every element below this one, in document order.
    pub fn descendants(&self) -> impl Iterator<Item = Element<'t>> + use<'t> {
        // Nodes are stored in document order, so a subtree is contiguous.
        let (tree, end) = (self.tree, self.node().span.end);
        (self.id + 1..tree.nodes.len())
            .take_while(move |&id| tree.nodes[id].span.start < end)
            .map(move |id| Element { tree, id })
    }

    /// The decoded value of an attribute, by its name as written.
    pub fn attr(&self, name: &str) -> Option<String> {
        let tag = self.tag();
        let found = tag.attributes().flatten().find(|a| {
            let key: &str = a.key.as_ref();
            key == name
        })?;
        Some(unescape(&found.value))
    }

    /// The decoded value of a namespaced attribute, whatever its prefix.
    pub fn attr_ns(&self, namespace: &str, local: &str) -> Option<String> {
        let tag = self.tag();
        let found = tag.attributes().flatten().find(|a| {
            let key: &str = a.key.as_ref();
            key.split_once(':').is_some_and(|(prefix, name)| {
                name == local && self.resolve(prefix).as_deref() == Some(namespace)
            })
        })?;
        Some(unescape(&found.value))
    }

    /// What `prefix` is bound to here (`""` for the default namespace).
    fn resolve(&self, prefix: &str) -> Option<String> {
        let declaration =
            if prefix.is_empty() { "xmlns".to_string() } else { format!("xmlns:{prefix}") };
        std::iter::successors(Some(*self), |e| e.parent()).find_map(|e| e.attr(&declaration))
    }

    /// A prefix bound to `namespace` here, if there is one.
    pub fn prefix_for(&self, namespace: &str) -> Option<String> {
        std::iter::successors(Some(*self), |e| e.parent()).find_map(|e| {
            let tag = e.tag();
            let found = tag.attributes().flatten().find_map(|a| {
                let key: &str = a.key.as_ref();
                let prefix = key.strip_prefix("xmlns:")?;
                (unescape(&a.value) == namespace).then(|| prefix.to_string())
            });
            found.filter(|prefix| self.resolve(prefix).as_deref() == Some(namespace))
        })
    }

    /// The `xmlns` declarations a fragment placed inside this element needs
    /// for its prefixes to mean what it expects. Usually empty.
    pub fn declarations(&self, wanted: &[(&str, &str)]) -> String {
        let mut out = String::new();
        for (prefix, uri) in wanted {
            if self.resolve(prefix).as_deref() != Some(*uri) {
                let colon = if prefix.is_empty() { "" } else { ":" };
                out.push_str(&format!(" xmlns{colon}{prefix}=\"{uri}\""));
            }
        }
        out
    }

    pub fn insert_before(&self, markup: impl Into<String>) -> Edit {
        let start = self.node().span.start;
        Edit { range: start..start, markup: markup.into() }
    }

    pub fn insert_after(&self, markup: impl Into<String>) -> Edit {
        let end = self.node().span.end;
        Edit { range: end..end, markup: markup.into() }
    }

    /// Adds markup after the element's last child.
    pub fn append(&self, markup: impl Into<String>) -> Edit {
        let end = self.node().inner.end;
        if self.is_self_closing() {
            let markup = format!(">{}</{}>", markup.into(), self.qualified_name());
            Edit { range: end - 2..end, markup }
        } else {
            Edit { range: end..end, markup: markup.into() }
        }
    }

    pub fn replace(&self, markup: impl Into<String>) -> Edit {
        Edit { range: self.span(), markup: markup.into() }
    }
}

/// One change to the source text.
#[derive(Debug, Clone)]
pub struct Edit {
    range: Range<usize>,
    markup: String,
}

/// Applies edits that were all computed against `source`.
pub fn apply(source: &str, mut edits: Vec<Edit>) -> String {
    edits.sort_by_key(|e| (e.range.start, e.range.end));
    let mut out = String::with_capacity(source.len() + edits.iter().map(|e| e.markup.len()).sum::<usize>());
    let mut position = 0;
    for edit in edits {
        assert!(edit.range.start >= position, "overlapping edits");
        out.push_str(&source[position..edit.range.start]);
        out.push_str(&edit.markup);
        position = edit.range.end;
    }
    out.push_str(&source[position..]);
    out
}

fn unescape(raw: &str) -> String {
    quick_xml::escape::unescape(raw).unwrap_or(Cow::Borrowed(raw)).into_owned()
}

/// Whether `input` is a complete XML document with balanced tags. Reads it
/// as a stream, so memory use doesn't grow with the number of elements.
pub fn is_well_formed(input: impl std::io::BufRead) -> bool {
    let mut reader = quick_xml::Reader::from_reader(input);
    let (mut depth, mut roots) = (0u64, 0u64);
    let mut buffer = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(_)) => {
                roots += u64::from(depth == 0);
                depth += 1;
            }
            Ok(Event::Empty(_)) => roots += u64::from(depth == 0),
            // The reader itself rejects end tags that don't match.
            Ok(Event::End(_)) => depth -= 1,
            Ok(Event::Eof) => return depth == 0 && roots == 1,
            Ok(_) => {}
            Err(_) => return false,
        }
        buffer.clear();
    }
}

/// Escapes text for use in element content or a quoted attribute, dropping
/// control characters that XML 1.0 cannot represent at all.
pub fn escape(text: &str) -> String {
    let allowed = |c: &char| {
        matches!(c, '\t' | '\n' | '\r' | '\u{20}'..='\u{FFFD}' | '\u{10000}'..='\u{10FFFF}')
    };
    let clean: String = text.chars().filter(allowed).collect();
    quick_xml::escape::escape(clean.as_str()).into_owned()
}

#[cfg(test)]
mod tests {
    use super::*;

    const DOC: &str = r#"<?xml version="1.0"?><x:a xmlns:x="urn:x" xmlns:q="urn:q"><!-- > --><x:b q:id="A&amp;B" note="1 > 0"/><x:c>t</x:c></x:a>"#;

    #[test]
    fn finds_elements_by_namespace_whatever_the_prefix() {
        let tree = Tree::parse(DOC).unwrap();
        let b = tree.root().child("urn:x", "b").unwrap();
        assert_eq!(b.attr_ns("urn:q", "id").as_deref(), Some("A&B"));
        assert_eq!(b.attr("note").as_deref(), Some("1 > 0"));
        assert!(tree.root().child("urn:other", "b").is_none());
        assert_eq!(tree.root().descendants().count(), 2);
    }

    #[test]
    fn edits_leave_the_rest_of_the_source_alone() {
        let tree = Tree::parse(DOC).unwrap();
        let (b, c) = (tree.root().child("urn:x", "b").unwrap(), tree.root().child("urn:x", "c").unwrap());
        let edited = apply(DOC, vec![c.append("!"), b.append("<x:new/>")]);
        let expected = DOC
            .replace(r#"note="1 > 0"/>"#, r#"note="1 > 0"><x:new/></x:b>"#)
            .replace("t</x:c>", "t!</x:c>");
        assert_eq!(edited, expected);
        Tree::parse(&edited).unwrap();
    }

    #[test]
    fn declares_only_the_prefixes_that_are_missing() {
        let tree = Tree::parse(DOC).unwrap();
        let wanted = [("x", "urn:x"), ("q", "urn:different"), ("", "urn:d")];
        assert_eq!(tree.root().declarations(&wanted), r#" xmlns:q="urn:different" xmlns="urn:d""#);
    }

    #[test]
    fn rejects_broken_documents() {
        for bad in ["", "<a>", "<a></b>", "<a/><b/>", "<a><b></a>", "<p:a/>", "<a"] {
            assert!(Tree::parse(bad).is_err(), "accepted {bad:?}");
        }
    }

    #[test]
    fn refuses_documents_built_to_exhaust_memory() {
        let limits = Limits { elements: 3, namespaces: 3 };
        assert!(Tree::parse_within("<a><b/><b/></a>", limits).is_ok());
        assert!(Tree::parse_within("<a><b/><b/><b/></a>", limits).is_err());
        let many = r#"<a><b xmlns="1"/><b xmlns="2"/><b xmlns="3"/></a>"#;
        assert!(Tree::parse_within(many, Limits { elements: 10, namespaces: 3 }).is_err());
    }

    #[test]
    fn streaming_check_agrees_with_the_parser() {
        assert!(is_well_formed(DOC.as_bytes()));
        assert!(is_well_formed(format!("\u{feff}{DOC}").as_bytes()));
        for bad in ["", "text", "<a>", "<a></b>", "<a/><b/>", "<a><b></a>", "<a"] {
            assert!(!is_well_formed(bad.as_bytes()), "accepted {bad:?}");
        }
    }

    #[test]
    fn escape_drops_characters_xml_cannot_hold() {
        assert_eq!(escape("a\u{0}<b>\u{8}&\"c"), "a&lt;b&gt;&amp;&quot;c");
    }
}
