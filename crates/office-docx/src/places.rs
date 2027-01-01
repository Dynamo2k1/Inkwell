//! Names for the paragraphs and tables of a document that stay valid while
//! it is edited, so that a caller can say where a change goes.
//!
//! Word gives paragraphs a `w14:paraId`. Where there is none, the name is
//! the position plus a fingerprint of the text, such as `12#a3f9c1`: still
//! found if something was added before it, and never mistaken for another
//! paragraph that has taken its position.

use crate::document::W14;
use crate::markup::W;
use crate::replace::visible_text;
use office_core::error::{OfficeCoreError, Result};
use office_core::xml::Element;
use std::collections::HashMap;

fn invalid<T>(message: impl Into<String>) -> Result<T> {
    Err(OfficeCoreError::Invalid(message.into()))
}

/// The elements with one of these names, in order, including those that
/// content controls wrap.
fn members<'t>(container: Element<'t>, names: &[&str]) -> Vec<Element<'t>> {
    let is = |element: Element, names: &[&str]| names.iter().any(|name| element.is(W, name));
    let mut found = Vec::new();
    let mut pending: Vec<Element> = container.children().collect();
    pending.reverse();
    while let Some(element) = pending.pop() {
        if is(element, names) {
            found.push(element);
        } else if is(element, &["sdt", "sdtContent", "customXml"]) {
            let mut children: Vec<Element> = element.children().collect();
            children.reverse();
            pending.append(&mut children);
        }
    }
    found
}

/// The paragraphs and tables of a body or table cell, without those in
/// tables within it.
pub fn blocks<'t>(body: Element<'t>) -> Vec<Element<'t>> {
    members(body, &["p", "tbl"])
}

pub fn rows<'t>(table: Element<'t>) -> Vec<Element<'t>> {
    members(table, &["tr"])
}

pub fn cells<'t>(row: Element<'t>) -> Vec<Element<'t>> {
    members(row, &["tc"])
}

/// Whether Word fills in this content from data stored elsewhere, and so
/// would undo a change to it.
pub fn is_bound(block: Element) -> bool {
    let mut parent = block.parent();
    while let Some(element) = parent {
        let properties = element.child(W, "sdtPr").filter(|_| element.is(W, "sdt"));
        if properties.is_some_and(|p| p.child(W, "dataBinding").is_some()) {
            return true;
        }
        parent = element.parent();
    }
    false
}

fn fingerprint(block: Element) -> String {
    // FNV-1a. Only has to tell apart the paragraphs of one document.
    let mut hash = 0xcbf2_9ce4_8422_2325_u64;
    let mut add = |text: &str| {
        for byte in text.bytes() {
            hash = (hash ^ u64::from(byte)).wrapping_mul(0x0100_0000_01b3);
        }
    };
    add(block.local_name());
    if block.is(W, "p") {
        add(&visible_text(block));
    } else {
        block.descendants().filter(|e| e.is(W, "p")).for_each(|p| add(&visible_text(p)));
    }
    format!("{:06x}", (hash ^ (hash >> 24) ^ (hash >> 48)) & 0xff_ffff)
}

/// The name of each block.
pub fn names(blocks: &[Element]) -> Vec<String> {
    let ids: Vec<Option<String>> = blocks
        .iter()
        .map(|block| {
            let id = block.attr_ns(W14, "paraId").filter(|_| block.is(W, "p"))?;
            (id.len() == 8 && id.bytes().all(|b| b.is_ascii_hexdigit())).then(|| id.to_uppercase())
        })
        .collect();
    let mut uses: HashMap<&str, usize> = HashMap::new();
    for id in ids.iter().flatten() {
        *uses.entry(id).or_default() += 1;
    }
    let named = ids.iter().zip(blocks).enumerate();
    named
        .map(|(at, (id, block))| match id {
            Some(id) if uses[id.as_str()] == 1 => id.clone(),
            _ => format!("{}#{}", at + 1, fingerprint(*block)),
        })
        .collect()
}

/// Where the blocks that a caller knows by name are now.
pub struct Places {
    /// Each name with its current position, or `None` once deleted.
    known: Vec<(String, Option<usize>)>,
}

/// A block whose final name will be known when the edit is complete.
pub type Ticket = usize;

impl Places {
    pub fn new(names: Vec<String>) -> Self {
        Self { known: names.into_iter().enumerate().map(|(at, name)| (name, Some(at))).collect() }
    }

    pub fn find(&self, name: &str) -> Result<Ticket> {
        let same = |known: &str| known.eq_ignore_ascii_case(name.trim());
        let mut found = self.known.iter().position(|(known, _)| same(known));
        if found.is_none()
            && let Some((_, print)) = name.split_once('#')
        {
            // Something may have been added or removed before it.
            let ends_same = |(known, _): &(String, _)| {
                known.split_once('#').is_some_and(|(_, p)| p.eq_ignore_ascii_case(print.trim()))
            };
            let mut matching = (0..self.known.len()).filter(|&at| ends_same(&self.known[at]));
            found = matching.next().filter(|_| matching.next().is_none());
        }
        match found.map(|ticket| (ticket, self.known[ticket].1)) {
            Some((ticket, Some(_))) => Ok(ticket),
            Some((_, None)) => invalid(format!("{name} was deleted by an earlier operation")),
            None => invalid(format!(
                "there is no paragraph or table {name}; use an id from docx_read, and read the \
                 document again if it has changed"
            )),
        }
    }

    pub fn position(&self, ticket: Ticket) -> Option<usize> {
        self.known[ticket].1
    }

    /// Records that `count` blocks were added, the first at `position`.
    /// Returns a ticket for the one at `of_interest`.
    pub fn added(&mut self, position: usize, count: usize, of_interest: usize) -> Ticket {
        for (_, at) in &mut self.known {
            if let Some(at) = at.as_mut().filter(|at| **at >= position) {
                *at += count;
            }
        }
        // Not a name anyone can ask for.
        self.known.push((String::new(), Some(of_interest)));
        self.known.len() - 1
    }

    pub fn deleted(&mut self, position: usize) {
        for (_, at) in &mut self.known {
            match at {
                Some(found) if *found == position => *at = None,
                Some(found) if *found > position => *found -= 1,
                _ => {}
            }
        }
    }
}
