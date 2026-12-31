//! Whether the parts of a package fit together: each has a content type,
//! links lead somewhere, and names and ids are unique. Office offers to
//! "repair" files where they don't.

use crate::error::{OfficeCoreError, Result};
use crate::package::{CONTENT_TYPES, CONTENT_TYPES_NS, RELATIONSHIPS_NS, resolve};
use crate::xml::Tree;
use std::collections::{BTreeSet, HashSet};
use std::io::{Read, Seek};
use zip::ZipArchive;

/// Content types and relationships are small in any real file.
const MAX_BYTES: u64 = 256 << 20;

/// Everything wrong with the package, one line each. Real files often have
/// a few faults that Office tolerates, so compare before and after an edit.
pub(crate) fn faults<R: Read + Seek>(archive: &mut ZipArchive<R>) -> Result<BTreeSet<String>> {
    let mut faults = BTreeSet::new();
    let mut left = MAX_BYTES;
    // Part names are case-insensitive.
    let mut names = Vec::new();
    let mut lower = HashSet::new();
    for name in archive.file_names().flatten().filter(|name| !name.ends_with('/')) {
        if !lower.insert(name.to_ascii_lowercase()) {
            faults.insert(format!("two parts are named {}", name.to_ascii_lowercase()));
        }
        names.push(name.into_owned());
    }

    match text(archive, CONTENT_TYPES, &mut left)? {
        Some(source) => content_types(&source, &names, &lower, &mut faults),
        None => _ = faults.insert(format!("{CONTENT_TYPES} is missing or unreadable")),
    }
    for rels in &names {
        let Some(owner) = owner(rels) else { continue };
        match text(archive, rels, &mut left)? {
            Some(source) => relationships(rels, &owner, &source, &lower, &mut faults),
            None => _ = faults.insert(format!("{rels} is unreadable")),
        }
    }
    Ok(faults)
}

fn text<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    name: &str,
    left: &mut u64,
) -> Result<Option<String>> {
    let Ok(entry) = archive.by_name(name) else { return Ok(None) };
    let mut data = Vec::new();
    if entry.take(*left + 1).read_to_end(&mut data).is_err() {
        return Ok(None);
    }
    *left = left.checked_sub(data.len() as u64).ok_or_else(|| {
        OfficeCoreError::Invalid("the file has too many relationships to edit safely".into())
    })?;
    let text = String::from_utf8(data).ok();
    Ok(text.map(|t| t.strip_prefix('\u{feff}').map(str::to_string).unwrap_or(t)))
}

/// The part whose relationships `rels` holds.
fn owner(rels: &str) -> Option<String> {
    let (folder, file) = rels.rsplit_once('/')?;
    let file = file.strip_suffix(".rels")?;
    let folder = folder.strip_suffix("_rels")?;
    (folder.is_empty() || folder.ends_with('/')).then(|| format!("{folder}{file}"))
}

fn content_types(
    source: &str,
    names: &[String],
    lower: &HashSet<String>,
    faults: &mut BTreeSet<String>,
) {
    let Ok(tree) = Tree::parse(source) else {
        faults.insert(format!("{CONTENT_TYPES} is damaged"));
        return;
    };
    let (mut extensions, mut parts) = (HashSet::new(), HashSet::new());
    for entry in tree.root().children() {
        if entry.is(CONTENT_TYPES_NS, "Default") {
            let extension = entry.attr("Extension").unwrap_or_default().to_ascii_lowercase();
            if !extensions.insert(extension.clone()) {
                faults.insert(format!("the file extension {extension} has two content types"));
            }
        } else if entry.is(CONTENT_TYPES_NS, "Override") {
            let name = entry.attr("PartName").unwrap_or_default().to_ascii_lowercase();
            let name = name.trim_start_matches('/').to_string();
            if !lower.contains(&name) {
                faults.insert(format!("{CONTENT_TYPES} lists {name}, which doesn't exist"));
            }
            if !parts.insert(name.clone()) {
                faults.insert(format!("{name} has two content types"));
            }
        }
    }
    for name in names.iter().filter(|name| *name != CONTENT_TYPES) {
        let name = name.to_ascii_lowercase();
        let file = name.rsplit('/').next().unwrap_or_default();
        let extension = file.rsplit_once('.').map_or("", |(_, extension)| extension);
        if !parts.contains(&name) && !extensions.contains(extension) {
            faults.insert(format!("{name} has no content type"));
        }
    }
}

fn relationships(
    rels: &str,
    owner: &str,
    source: &str,
    lower: &HashSet<String>,
    faults: &mut BTreeSet<String>,
) {
    let Ok(tree) = Tree::parse(source) else {
        faults.insert(format!("{rels} is damaged"));
        return;
    };
    let mut ids = HashSet::new();
    for entry in tree.root().children().filter(|e| e.is(RELATIONSHIPS_NS, "Relationship")) {
        let id = entry.attr("Id").unwrap_or_default();
        if !ids.insert(id.clone()) {
            faults.insert(format!("{rels} uses the id {id} twice"));
        }
        if entry.attr("TargetMode").as_deref() == Some("External") {
            continue;
        }
        let target = entry.attr("Target").unwrap_or_default();
        // Just a fragment is a place in the same document.
        let path = target.split('#').next().unwrap_or_default();
        if !path.is_empty() && !lower.contains(&resolve(owner, path).to_ascii_lowercase()) {
            faults.insert(format!("{rels} links to {target}, which doesn't exist"));
        }
    }
}
