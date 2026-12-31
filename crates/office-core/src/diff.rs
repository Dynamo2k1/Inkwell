//! Listing the parts of an Office file, for inspection.

use crate::error::Result;
use crate::package::MAX_PART_BYTES;
use crate::xml::is_well_formed;
use std::collections::HashMap;
use std::fs::File;
use std::io::Read;
use std::path::Path;
use zip::ZipArchive;

#[derive(Debug, Clone)]
pub struct PartSnapshot {
    pub size: u64,
    /// Only computed for parts whose name ends in `.xml` or `.rels` — true
    /// if the part's bytes parsed as well-formed XML at snapshot time.
    pub was_well_formed_xml: bool,
}

/// Every part in a document, keyed by its zip entry name (e.g.
/// `word/document.xml`, `word/embeddings/oleObject1.docx`).
pub type PartMap = HashMap<String, PartSnapshot>;

fn looks_like_xml(name: &str) -> bool {
    name.ends_with(".xml") || name.ends_with(".rels")
}

/// Snapshot every part in the OOXML zip container at `path`.
///
/// A raw zip read, so it shows what is really in the file whether or not
/// anything here understands it.
pub fn snapshot(path: &Path) -> Result<PartMap> {
    let file = File::open(path)?;
    let mut zip = ZipArchive::new(file)?;
    let mut parts = PartMap::new();
    for i in 0..zip.len() {
        let entry = zip.by_index(i)?;
        let name = entry.name()?.into_owned();
        let size = entry.size();
        let was_well_formed_xml = if looks_like_xml(&name) {
            // Streamed and capped: the file may be hostile.
            is_well_formed(std::io::BufReader::new(entry.take(MAX_PART_BYTES)))
        } else {
            // Not XML — this check doesn't apply; treat as trivially true
            // so it never falsely fires for binary parts (images, OLE,
            // embedded packages).
            true
        };
        parts.insert(name, PartSnapshot { size, was_well_formed_xml });
    }
    Ok(parts)
}
