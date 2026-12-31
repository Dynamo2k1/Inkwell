//! A read-only XML tree that remembers where every element sits in the
//! source text, so an edit can splice new markup into the original instead
//! of re-serialising it. Whatever an edit doesn't touch stays byte-for-byte
//! as the author's application wrote it.

use crate::error::{OfficeCoreError, Result};
use quick_xml::events::attributes::Attributes;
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
    /// The innermost `xmlns` declaration in scope.
    scope: Option<usize>,
    /// Whole element, from `<` of the start tag to past `>` of the end tag.
    span: Range<usize>,
    /// Between the tags; empty at the end of the tag for `<a/>`.
    inner: Range<usize>,
}

/// An `xmlns` declaration, linked to the one it was added on top of.
#[derive(Debug)]
struct Declaration<'a> {
    outer: Option<usize>,
    /// Empty for the default namespace.
    prefix: &'a str,
    uri: Cow<'a, str>,
}

#[derive(Debug)]
pub struct Tree<'a> {
    source: &'a str,
    nodes: Vec<Node>,
    declarations: Vec<Declaration<'a>>,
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
    /// Different namespaces in the document, and declarations in scope at once.
    namespaces: usize,
    depth: usize,
}

const LIMITS: Limits = Limits { elements: 5_000_000, namespaces: 500, depth: 1_000 };

impl<'a> Tree<'a> {
    pub fn parse(source: &'a str) -> Result<Self> {
        Self::parse_within(source, LIMITS)
    }

    fn parse_within(source: &'a str, limits: Limits) -> Result<Self> {
        let mut reader = quick_xml::NsReader::from_str(source);
        let mut tree = Tree {
            source,
            nodes: Vec::new(),
            declarations: Vec::new(),
            namespaces: vec![String::new()],
        };
        let mut open: Vec<usize> = Vec::new();
        // How many declarations are in scope inside each open element.
        let mut in_scope: Vec<usize> = Vec::new();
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
            if let Event::Start(tag) | Event::Empty(tag) = &event {
                check_attributes(tag)?;
            }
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
                    if open.len() >= limits.depth {
                        return Err(too_complex("nested elements"));
                    }
                    let outer = open.last().and_then(|&parent| tree.nodes[parent].scope);
                    let closing = if matches!(event, Event::Empty(_)) { 2 } else { 1 };
                    let (scope, added) = tree.declare(&source[start + 1..end - closing], outer);
                    let declared = in_scope.last().unwrap_or(&0) + added;
                    if declared > limits.namespaces || tree.declarations.len() > limits.elements {
                        return Err(too_complex("namespace declarations"));
                    }
                    tree.nodes.push(Node {
                        scope,
                        parent: open.last().copied(),
                        first_child: None,
                        next_sibling: None,
                        namespace,
                        span: start..end,
                        inner: end..end,
                    });
                    if matches!(event, Event::Start(_)) {
                        open.push(id);
                        in_scope.push(declared);
                        last_child.push(None);
                    }
                }
                Event::End(_) => {
                    let id = open.pop().ok_or_else(|| malformed("unexpected end tag"))?;
                    last_child.pop();
                    in_scope.pop();
                    tree.nodes[id].inner.end = start;
                    tree.nodes[id].span.end = end;
                }
                // Office files may not have one, and it could redefine text.
                Event::DocType(_) => return Err(malformed("it has a document type declaration")),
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

    /// Records the declarations in a start tag. Returns the innermost one
    /// now in scope, and how many were added.
    fn declare(&mut self, tag: &'a str, outer: Option<usize>) -> (Option<usize>, usize) {
        let (mut scope, before) = (outer, self.declarations.len());
        if tag.contains("xmlns") {
            let name = tag.find(|c: char| c.is_ascii_whitespace()).unwrap_or(tag.len());
            for attribute in Attributes::new(tag, name).with_checks(false).flatten() {
                let key: &'a str = attribute.key.0;
                let prefix = match key.strip_prefix("xmlns") {
                    Some("") => "",
                    Some(rest) if rest.starts_with(':') => &rest[1..],
                    _ => continue,
                };
                let uri = match attribute.value {
                    Cow::Borrowed(raw) if !raw.contains('&') => Cow::Borrowed(raw),
                    raw => Cow::Owned(unescape(&raw)),
                };
                self.declarations.push(Declaration { outer: scope, prefix, uri });
                scope = Some(self.declarations.len() - 1);
            }
        }
        (scope, self.declarations.len() - before)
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

    /// The element as written, tags included.
    pub fn outer_xml(&self) -> &'t str {
        &self.tree.source[self.span()]
    }

    /// The markup between the element's tags.
    pub fn inner_xml(&self) -> &'t str {
        &self.tree.source[self.node().inner.clone()]
    }

    /// The decoded text directly inside the element.
    pub fn text(&self) -> String {
        let mut reader = quick_xml::Reader::from_str(self.inner_xml());
        let (mut out, mut depth) = (String::new(), 0u32);
        loop {
            match reader.read_event() {
                Ok(Event::Start(_)) => depth += 1,
                Ok(Event::End(_)) => depth = depth.saturating_sub(1),
                Ok(Event::Text(t)) if depth == 0 => out.push_str(&t),
                Ok(Event::CData(t)) if depth == 0 => out.push_str(&t),
                Ok(Event::GeneralRef(name)) if depth == 0 => {
                    out.push_str(&unescape(&format!("&{};", &*name)));
                }
                Ok(Event::Eof) | Err(_) => return out,
                Ok(_) => {}
            }
        }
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
        let found = tag.attributes().with_checks(false).flatten().find(|a| {
            let key: &str = a.key.as_ref();
            key == name
        })?;
        Some(unescape(&found.value))
    }

    /// The decoded value of a namespaced attribute, whatever its prefix.
    pub fn attr_ns(&self, namespace: &str, local: &str) -> Option<String> {
        let tag = self.tag();
        let found = tag.attributes().with_checks(false).flatten().find(|a| {
            let key: &str = a.key.as_ref();
            key.split_once(':').is_some_and(|(prefix, name)| {
                name == local && self.resolve(prefix) == Some(namespace)
            })
        })?;
        Some(unescape(&found.value))
    }

    /// The declarations in scope here, innermost first.
    fn scope(&self) -> impl Iterator<Item = &'t Declaration<'t>> + use<'t> {
        let all = &self.tree.declarations;
        std::iter::successors(self.node().scope, |&id| all[id].outer).map(|id| &all[id])
    }

    /// What `prefix` is bound to here (`""` for the default namespace).
    fn resolve(&self, prefix: &str) -> Option<&'t str> {
        self.scope().find(|d| d.prefix == prefix).map(|d| d.uri.as_ref())
    }

    /// A prefix bound to `namespace` here, if there is one.
    pub fn prefix_for(&self, namespace: &str) -> Option<&'t str> {
        let bound = |d: &&Declaration| {
            d.uri == namespace && !d.prefix.is_empty() && self.resolve(d.prefix) == Some(namespace)
        };
        self.scope().find(bound).map(|d| d.prefix)
    }

    /// The `xmlns` declarations a fragment placed inside this element needs
    /// for its prefixes to mean what it expects. Usually empty.
    pub fn declarations(&self, wanted: &[(&str, &str)]) -> String {
        let mut out = String::new();
        for (prefix, uri) in wanted {
            if self.resolve(prefix) != Some(*uri) {
                out.push_str(&declaration(prefix, uri));
            }
        }
        out
    }

    /// `markup`, one or more elements that use the prefixes in `wanted`,
    /// ready to be placed inside this element: each gets the declarations
    /// that are missing here.
    pub fn adapt(&self, markup: &str, wanted: &[(&str, &str)]) -> Result<String> {
        let declarations = self.declarations(wanted);
        if declarations.is_empty() {
            return Ok(markup.to_string());
        }
        let all: String = wanted.iter().map(|(prefix, uri)| declaration(prefix, uri)).collect();
        let wrapped = format!("<adapt{all}>{markup}</adapt>");
        let tree = Tree::parse(&wrapped)?;
        let mut out = String::with_capacity(markup.len() + declarations.len());
        for element in tree.root().children() {
            let (name, rest) = element.outer_xml().split_at(1 + element.qualified_name().len());
            out.extend([name, &declarations, rest]);
        }
        Ok(out)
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

    /// Sets an attribute, by its name as written, or removes it.
    pub fn set_attr(&self, name: &str, value: Option<&str>) -> Edit {
        let source = self.tree.source;
        let name_end = self.node().span.start + 1 + self.qualified_name().len();
        let tag_end = match self.is_self_closing() {
            true => self.node().span.end - 2,
            false => self.node().inner.start - 1,
        };
        let tag = &source[name_end..tag_end];
        let found = Attributes::new(tag, 0).with_checks(false).flatten().find_map(|a| {
            let (key, Cow::Borrowed(raw)) = (a.key.0, a.value) else { return None };
            let offset = |part: &str| part.as_ptr() as usize - source.as_ptr() as usize;
            (key == name).then(|| (offset(key), offset(raw)..offset(raw) + raw.len()))
        });
        match (found, value) {
            (Some((_, range)), Some(value)) => Edit { range, markup: escape(value) },
            (Some((key, range)), None) => {
                let start = source[..key].trim_end().len();
                Edit { range: start..range.end + 1, markup: String::new() }
            }
            (None, value) => {
                let markup = value.map_or(String::new(), |v| format!(" {name}=\"{}\"", escape(v)));
                Edit { range: name_end..name_end, markup }
            }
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

/// Applies edits that were all computed against `source`. They must not
/// overlap; a strangely nested document can lead to edits that do.
pub fn apply(source: &str, mut edits: Vec<Edit>) -> Result<String> {
    edits.sort_by_key(|e| (e.range.start, e.range.end));
    let mut out = String::with_capacity(source.len() + edits.iter().map(|e| e.markup.len()).sum::<usize>());
    let mut position = 0;
    for edit in edits {
        if edit.range.start < position {
            return Err(malformed("elements are nested in a way that can't be edited"));
        }
        out.push_str(&source[position..edit.range.start]);
        out.push_str(&edit.markup);
        position = edit.range.end;
    }
    out.push_str(&source[position..]);
    Ok(out)
}

fn declaration(prefix: &str, uri: &str) -> String {
    let colon = if prefix.is_empty() { "" } else { ":" };
    format!(" xmlns{colon}{prefix}=\"{uri}\"")
}

/// Attributes of one tag. Real ones have a few dozen at most.
const MAX_ATTRIBUTES: usize = 10_000;

/// Fails if a start tag's attributes are malformed or repeated, which makes
/// Office report the whole file as damaged.
fn check_attributes(tag: &BytesStart) -> Result<()> {
    let mut attributes = tag.attributes();
    // The reader's own check for repeats compares every pair.
    let mut keys = attributes.with_checks(false).map(|a| a.map(|a| a.key.0));
    let Some(first) = keys.next().transpose().map_err(malformed)? else { return Ok(()) };
    let Some(second) = keys.next().transpose().map_err(malformed)? else { return Ok(()) };
    let mut all = vec![first, second];
    for key in keys {
        if all.len() >= MAX_ATTRIBUTES {
            return Err(too_complex("attributes on one element"));
        }
        all.push(key.map_err(malformed)?);
    }
    all.sort_unstable();
    match all.windows(2).find(|pair| pair[0] == pair[1]) {
        Some(pair) => Err(malformed(format!("attribute {:?} is there twice", pair[0]))),
        None => Ok(()),
    }
}

fn unescape(raw: &str) -> String {
    quick_xml::escape::unescape(raw).unwrap_or(Cow::Borrowed(raw)).into_owned()
}

/// Whether `input` is a complete XML document: balanced tags, and no
/// repeated attributes or undeclared element prefixes. Reads it as a
/// stream, so memory use doesn't grow with the number of elements.
pub fn is_well_formed(input: impl std::io::BufRead) -> bool {
    let mut reader = quick_xml::NsReader::from_reader(input);
    let (mut depth, mut roots) = (0u64, 0u64);
    let mut buffer = Vec::new();
    loop {
        let Ok((namespace, event)) = reader.read_resolved_event_into(&mut buffer) else {
            return false;
        };
        if let Event::Start(tag) | Event::Empty(tag) = &event {
            if matches!(namespace, ResolveResult::Unknown(_)) || check_attributes(tag).is_err() {
                return false;
            }
            roots += u64::from(depth == 0);
        }
        match event {
            Event::Start(_) => depth += 1,
            // The reader itself rejects end tags that don't match.
            Event::End(_) => depth -= 1,
            Event::Eof => return depth == 0 && roots == 1,
            _ => {}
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
        let edited = apply(DOC, vec![c.append("!"), b.append("<x:new/>")]).unwrap();
        let expected = DOC
            .replace(r#"note="1 > 0"/>"#, r#"note="1 > 0"><x:new/></x:b>"#)
            .replace("t</x:c>", "t!</x:c>");
        assert_eq!(edited, expected);
        Tree::parse(&edited).unwrap();
    }

    #[test]
    fn refuses_edits_that_overlap() {
        let tree = Tree::parse(DOC).unwrap();
        let b = tree.root().child("urn:x", "b").unwrap();
        assert!(apply(DOC, vec![tree.root().replace(""), b.replace("")]).is_err());
    }

    #[test]
    fn declares_only_the_prefixes_that_are_missing() {
        let tree = Tree::parse(DOC).unwrap();
        let wanted = [("x", "urn:x"), ("q", "urn:different"), ("", "urn:d")];
        assert_eq!(tree.root().declarations(&wanted), r#" xmlns:q="urn:different" xmlns="urn:d""#);
    }

    #[test]
    fn inner_declarations_take_precedence() {
        let source = r#"<a xmlns:x="1"><b xmlns:x="2" xmlns:y="1"><c x:v="in" y:v="out"/></b><d x:v="1"/></a>"#;
        let tree = Tree::parse(source).unwrap();
        let find = |name| tree.root().descendants().find(|e| e.local_name() == name).unwrap();
        assert_eq!(find("c").attr_ns("2", "v").as_deref(), Some("in"));
        assert_eq!(find("c").attr_ns("1", "v").as_deref(), Some("out"));
        assert_eq!(find("c").prefix_for("1"), Some("y"), "x means something else here");
        assert_eq!(find("d").attr_ns("1", "v").as_deref(), Some("1"));
        assert_eq!(find("d").prefix_for("2"), None);
    }

    #[test]
    fn sets_and_removes_attributes_in_place() {
        let tree = Tree::parse(DOC).unwrap();
        let b = tree.root().child("urn:x", "b").unwrap();
        let edit = |name, value| apply(DOC, vec![b.set_attr(name, value)]).unwrap();
        assert_eq!(edit("note", Some("<")), DOC.replace("1 > 0", "&lt;"));
        assert_eq!(edit("note", None), DOC.replace(r#" note="1 > 0""#, ""));
        assert_eq!(edit("new", Some("1")), DOC.replace("<x:b ", r#"<x:b new="1" "#));
        assert_eq!(edit("new", None), DOC);
    }

    #[test]
    fn reads_text_however_it_is_written() {
        let tree = Tree::parse("<a>1 &lt; &#50;<!-- no --><b>no</b><![CDATA[ & 3]]></a>").unwrap();
        assert_eq!(tree.root().text(), "1 < 2 & 3");
    }

    #[test]
    fn rejects_broken_documents() {
        for bad in ["", "<a>", "<a></b>", "<a/><b/>", "<a><b></a>", "<p:a/>", "<a", "<!DOCTYPE a><a/>"] {
            assert!(Tree::parse(bad).is_err(), "accepted {bad:?}");
        }
    }

    #[test]
    fn refuses_documents_built_to_exhaust_memory() {
        let limits = Limits { elements: 3, namespaces: 3, depth: 2 };
        assert!(Tree::parse_within("<a><b/><b/></a>", limits).is_ok());
        assert!(Tree::parse_within("<a><b/><b/><b/></a>", limits).is_err());
        let many = r#"<a><b xmlns="1"/><b xmlns="2"/><b xmlns="3"/></a>"#;
        assert!(Tree::parse_within(many, Limits { elements: 10, namespaces: 3, depth: 9 }).is_err());
        assert!(Tree::parse_within("<a><b><c/></b></a>", limits).is_err(), "too deep");
        let nested = r#"<a xmlns:p="1" xmlns:q="1"><b xmlns:r="1" xmlns:s="1"/></a>"#;
        assert!(Tree::parse_within(nested, limits).is_err(), "too many declarations in scope");
        let siblings = r#"<a><b xmlns:p="1" xmlns:q="1"/><b xmlns:p="1" xmlns:q="1"/></a>"#;
        let limits = Limits { elements: 10, ..limits };
        assert!(Tree::parse_within(siblings, limits).is_ok(), "never more than two in scope");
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

    #[test]
    fn broken_attributes_and_prefixes_are_not_well_formed() {
        for source in [
            r#"<a b="1" c="2" b="1"/>"#,
            r#"<a><b xmlns:x="1" xmlns:x="1"></b></a>"#,
            r#"<a b="1" c/>"#,
            r#"<a b=1/>"#,
        ] {
            assert!(Tree::parse(source).is_err(), "{source}");
            assert!(!is_well_formed(source.as_bytes()), "{source}");
        }
        assert!(!is_well_formed(&b"<a><x:b/></a>"[..]), "undeclared prefix");
        assert!(is_well_formed(&br#"<a b="1" x:b="2" xmlns:x="u"><x:c b="1"/></a>"#[..]));
    }

    #[test]
    fn a_tag_may_not_have_absurdly_many_attributes() {
        let source = |count: usize| {
            let attributes: String = (0..count).map(|n| format!(r#" a{n}="""#)).collect();
            format!("<a{attributes}/>")
        };
        assert!(Tree::parse(&source(MAX_ATTRIBUTES)).is_ok());
        assert!(is_well_formed(source(MAX_ATTRIBUTES).as_bytes()));
        assert!(Tree::parse(&source(MAX_ATTRIBUTES + 1)).is_err());
        assert!(!is_well_formed(source(MAX_ATTRIBUTES + 1).as_bytes()));
    }

    #[test]
    fn adapts_markup_to_the_prefixes_in_scope() {
        let wanted = [("w", "urn:w"), ("p", "urn:p")];
        let markup = r#"<w:p/><w:p id="1"><w:p>&lt;w:p&gt;</w:p></w:p><w:tbl><w:p/></w:tbl>"#;
        let tree = Tree::parse(r#"<w:a xmlns:w="urn:w" xmlns:p="urn:p"/>"#).unwrap();
        assert_eq!(tree.root().adapt(markup, &wanted).unwrap(), markup);
        let tree = Tree::parse(r#"<w:a xmlns:w="urn:w"/>"#).unwrap();
        assert_eq!(
            tree.root().adapt(markup, &wanted).unwrap(),
            r#"<w:p xmlns:p="urn:p"/><w:p xmlns:p="urn:p" id="1"><w:p>&lt;w:p&gt;</w:p></w:p><w:tbl xmlns:p="urn:p"><w:p/></w:tbl>"#
        );
    }
}
