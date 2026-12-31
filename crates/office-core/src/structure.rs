//! Whether the parts of a package fit together: each has a content type,
//! links lead somewhere, and names and ids are unique. Office offers to
//! "repair" files where they don't.

use crate::error::{OfficeCoreError, Result};
use crate::package::{CONTENT_TYPES, CONTENT_TYPES_NS, RELATIONSHIPS_NS, resolve};
use crate::xml::Tree;
use std::collections::{BTreeSet, HashSet};
use std::io::{Read, Seek};
use zip::ZipArchive;

/// Far above any real file. A crafted one could otherwise make a check
/// that runs on every save arbitrarily slow or large.
#[derive(Clone, Copy)]
struct Limits {
    /// Content types and relationships read.
    bytes: u64,
    /// Descriptions of faults kept.
    faults: usize,
    relationships: usize,
}

const LIMITS: Limits = Limits { bytes: 256 << 20, faults: 16 << 20, relationships: 1_000_000 };

fn too_complex() -> OfficeCoreError {
    OfficeCoreError::Invalid("the file has too many relationships to edit safely".into())
}

/// A set of descriptions with a limit on their total size.
struct Faults {
    found: BTreeSet<String>,
    left: usize,
}

impl Faults {
    fn add(&mut self, fault: String) -> Result<()> {
        self.left = self.left.checked_sub(fault.len()).ok_or_else(too_complex)?;
        self.found.insert(fault);
        Ok(())
    }
}

/// Everything wrong with the package, one line each. Real files often have
/// a few faults that Office tolerates, so compare before and after an edit.
pub(crate) fn faults<R: Read + Seek>(archive: &mut ZipArchive<R>) -> Result<BTreeSet<String>> {
    faults_within(archive, LIMITS)
}

fn faults_within<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    limits: Limits,
) -> Result<BTreeSet<String>> {
    let mut faults = Faults { found: BTreeSet::new(), left: limits.faults };
    let mut left = limits.bytes;
    let mut links = limits.relationships;
    // Part names are case-insensitive.
    let mut names = Vec::new();
    let mut lower = HashSet::new();
    for name in archive.file_names().flatten().filter(|name| !name.ends_with('/')) {
        if !lower.insert(name.to_ascii_lowercase()) {
            faults.add(format!("two parts are named {}", name.to_ascii_lowercase()))?;
        }
        names.push(name.into_owned());
    }

    match text(archive, CONTENT_TYPES, &mut left)? {
        Some(source) => content_types(&source, &names, &lower, &mut faults)?,
        None => faults.add(format!("{CONTENT_TYPES} is missing or unreadable"))?,
    }
    for rels in &names {
        let Some(owner) = owner(rels) else { continue };
        match text(archive, rels, &mut left)? {
            Some(source) => relationships(rels, &owner, &source, &lower, &mut links, &mut faults)?,
            None => faults.add(format!("{rels} is unreadable"))?,
        }
    }
    Ok(faults.found)
}

fn text<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    name: &str,
    left: &mut u64,
) -> Result<Option<String>> {
    let Ok(entry) = archive.by_name(name) else { return Ok(None) };
    let mut data = Vec::new();
    let read = entry.take(*left + 1).read_to_end(&mut data);
    // Unpacking takes as long whether or not the data turns out valid.
    *left = left.checked_sub(data.len() as u64).ok_or_else(too_complex)?;
    if read.is_err() {
        return Ok(None);
    }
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
    faults: &mut Faults,
) -> Result<()> {
    let Ok(tree) = Tree::parse(source) else {
        faults.add(format!("{CONTENT_TYPES} is damaged"))?;
        return Ok(());
    };
    let (mut extensions, mut parts) = (HashSet::new(), HashSet::new());
    for entry in tree.root().children() {
        if entry.is(CONTENT_TYPES_NS, "Default") {
            let extension = entry.attr("Extension").unwrap_or_default().to_ascii_lowercase();
            if !extensions.insert(extension.clone()) {
                faults.add(format!("the file extension {extension} has two content types"))?;
            }
        } else if entry.is(CONTENT_TYPES_NS, "Override") {
            let name = entry.attr("PartName").unwrap_or_default().to_ascii_lowercase();
            let name = name.trim_start_matches('/').to_string();
            if !lower.contains(&name) {
                faults.add(format!("{CONTENT_TYPES} lists {name}, which doesn't exist"))?;
            }
            if !parts.insert(name.clone()) {
                faults.add(format!("{name} has two content types"))?;
            }
        }
    }
    for name in names.iter().filter(|name| *name != CONTENT_TYPES) {
        let name = name.to_ascii_lowercase();
        let file = name.rsplit('/').next().unwrap_or_default();
        let extension = file.rsplit_once('.').map_or("", |(_, extension)| extension);
        if !parts.contains(&name) && !extensions.contains(extension) {
            faults.add(format!("{name} has no content type"))?;
        }
    }
    Ok(())
}

fn relationships(
    rels: &str,
    owner: &str,
    source: &str,
    lower: &HashSet<String>,
    links: &mut usize,
    faults: &mut Faults,
) -> Result<()> {
    let Ok(tree) = Tree::parse(source) else {
        faults.add(format!("{rels} is damaged"))?;
        return Ok(());
    };
    let mut ids = HashSet::new();
    for entry in tree.root().children().filter(|e| e.is(RELATIONSHIPS_NS, "Relationship")) {
        *links = links.checked_sub(1).ok_or_else(too_complex)?;
        let id = entry.attr("Id").unwrap_or_default();
        if !ids.insert(id.clone()) {
            faults.add(format!("{rels} uses the id {id} twice"))?;
        }
        if entry.attr("TargetMode").as_deref() == Some("External") {
            continue;
        }
        let target = entry.attr("Target").unwrap_or_default();
        // Just a fragment is a place in the same document.
        let path = target.split('#').next().unwrap_or_default();
        if !path.is_empty() && !lower.contains(&resolve(owner, path).to_ascii_lowercase()) {
            faults.add(format!("{rels} links to {target}, which doesn't exist"))?;
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Cursor, Write};

    fn archive(parts: &[(&str, String)]) -> ZipArchive<Cursor<Vec<u8>>> {
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let stored = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        for (name, content) in parts {
            zip.start_file(*name, stored).unwrap();
            zip.write_all(content.as_bytes()).unwrap();
        }
        ZipArchive::new(zip.finish().unwrap()).unwrap()
    }

    fn relationships_to(targets: impl Iterator<Item = String>) -> String {
        let entries: String = targets
            .map(|target| format!(r#"<Relationship Id="{target}" Target="{target}"/>"#))
            .collect();
        format!(r#"<Relationships xmlns="{RELATIONSHIPS_NS}">{entries}</Relationships>"#)
    }

    const SMALL: Limits = Limits { bytes: 10_000, faults: 1_000, relationships: 100 };

    #[test]
    fn unreadable_parts_count_towards_the_limit_too() {
        let parts = ["a", "b", "c"].map(|n| format!("_rels/{n}.rels"));
        let content = "x".repeat(4_000);
        let parts: Vec<_> = parts.iter().map(|name| (name.as_str(), content.clone())).collect();
        let mut bytes = archive(&parts).into_inner().into_inner();
        // Damage the data, so that its checksum is wrong.
        for at in 0..bytes.len() - 8 {
            if bytes[at..].starts_with(b"xxxxxxxx") {
                bytes[at] = b'y';
            }
        }
        let mut damaged = ZipArchive::new(Cursor::new(bytes)).unwrap();
        assert!(faults_within(&mut damaged, SMALL).is_err());
        assert!(faults_within(&mut damaged, Limits { bytes: 12_000, ..SMALL }).is_ok());
    }

    #[test]
    fn many_faults_or_links_are_refused() {
        let check = |targets: Vec<String>| {
            let source = relationships_to(targets.into_iter());
            faults_within(&mut archive(&[("_rels/a.rels", source), ("a", String::new())]), SMALL)
        };
        assert!(check((0..5).map(|n| n.to_string()).collect()).is_ok());
        assert!(check((0..50).map(|n| format!("missing{n}")).collect()).is_err(), "faults");
        let same = vec!["a".to_string(); 101];
        assert!(check(same).is_err(), "relationships");
    }
}
