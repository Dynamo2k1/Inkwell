//! In-place editing of an OOXML package.
//!
//! A [`Package`] changes only the parts it is told to. On save, every other
//! part is copied across still compressed, so it is identical to the
//! original by construction, whether or not this workspace understands it.
//! The saved file is then re-read and checked before it goes into place.

use crate::edit::{SaveOptions, Saved};
use crate::error::{OfficeCoreError, Result};
use crate::opc::StagedFile;
use crate::structure::faults;
use crate::xml::{self, Element, Tree};
use sha2::Digest;
use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::io::{Cursor, Read, Write};
use std::path::{Path, PathBuf};
use zip::write::SimpleFileOptions;

pub(crate) const CONTENT_TYPES: &str = "[Content_Types].xml";
pub(crate) const CONTENT_TYPES_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
pub(crate) const RELATIONSHIPS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
/// Prefix of every relationship type the format crates use.
pub const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// No legitimate part comes close; a zip bomb does.
pub(crate) const MAX_PART_BYTES: u64 = 1 << 30;
/// XML is held in memory as text and parsed, so it gets a lower limit.
const MAX_XML_BYTES: usize = 256 << 20;
/// For all the parts one edit reads. Many parts could each stay within the
/// limits above and still add up to far too much.
const MAX_TOTAL_BYTES: u64 = 2 << 30;
/// For all the XML one edit goes through. Each operation reads what it
/// changes again, so many of them on a large file take very long.
const MAX_WORK: u64 = 4 << 30;
const MAX_PARTS: usize = 100_000;
const BYTE_ORDER_MARK: &str = "\u{feff}";
/// Windows itself stops at 260 characters by default.
const MAX_NAME: usize = 1_024;

type Archive = zip::ZipArchive<Cursor<Vec<u8>>>;

pub struct Package {
    path: PathBuf,
    revision: String,
    archive: Archive,
    /// Parts replaced or added since opening.
    changed: BTreeMap<String, Vec<u8>>,
    /// Original parts to leave out when saving.
    removed: BTreeSet<String>,
    /// Original parts read so far, which may total `unpack_limit` bytes.
    unpacked: HashSet<String>,
    unpack_limit: u64,
    /// How much of [`MAX_WORK`] is left.
    work_left: u64,
    /// Parts whose text starts with a byte-order mark.
    marked: HashSet<String>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct Relationship {
    pub id: String,
    pub kind: String,
    /// The target part's name, or the raw target when `external`.
    pub target: String,
    pub external: bool,
}

impl Package {
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        let path = path.as_ref().to_path_buf();
        let data = std::fs::read(&path)?;
        let revision = revision_of(&data);
        let mut archive = zip::ZipArchive::new(Cursor::new(data))?;
        if archive.file_names().flatten().any(|name| name.len() > MAX_NAME) {
            return Err(OfficeCoreError::Invalid("the file has a part with an overlong name".into()));
        }
        if archive.len() > MAX_PARTS {
            return Err(OfficeCoreError::Invalid("the file has too many parts to edit safely".into()));
        }
        // Copying shared data once per entry could turn a small file into
        // an enormous one. Office never writes files like that.
        if archive.has_overlapping_files()? {
            return Err(OfficeCoreError::Invalid("the file's zip entries overlap".into()));
        }
        Ok(Self {
            path,
            revision,
            archive,
            changed: BTreeMap::new(),
            removed: BTreeSet::new(),
            unpacked: HashSet::new(),
            unpack_limit: MAX_TOTAL_BYTES,
            work_left: MAX_WORK,
            marked: HashSet::new(),
        })
    }

    pub fn contains(&self, name: &str) -> bool {
        self.changed.contains_key(name)
            || (!self.removed.contains(name) && self.archive.index_for_name(name).is_some())
    }

    pub fn part(&mut self, name: &str) -> Result<Vec<u8>> {
        if let Some(data) = self.changed.get(name) {
            return Ok(data.clone());
        }
        let missing = || OfficeCoreError::Invalid(format!("the file has no part named {name}"));
        if self.removed.contains(name) {
            return Err(missing());
        }
        let entry = self.archive.by_name(name).map_err(|_| missing())?;
        let mut data = Vec::new();
        entry.take(MAX_PART_BYTES + 1).read_to_end(&mut data)?;
        if data.len() as u64 > MAX_PART_BYTES {
            return Err(OfficeCoreError::Invalid(format!("{name} is too large to edit safely")));
        }
        if self.unpacked.insert(name.to_string()) {
            let left = self.unpack_limit.checked_sub(data.len() as u64);
            self.unpack_limit = left.ok_or_else(|| {
                OfficeCoreError::Invalid("the file is too large to edit safely".into())
            })?;
        }
        Ok(data)
    }

    /// An XML part's text, without any byte-order mark. [`Self::set`] puts
    /// the mark back.
    pub fn text(&mut self, name: &str) -> Result<String> {
        let data = self.part(name)?;
        if data.len() > MAX_XML_BYTES {
            return Err(OfficeCoreError::Invalid(format!("{name} is too large to edit safely")));
        }
        self.work_left = self.work_left.checked_sub(data.len() as u64).ok_or_else(|| {
            OfficeCoreError::Invalid(
                "this is too much work for one edit of a file this large; split it up".into(),
            )
        })?;
        let text = String::from_utf8(data)
            .map_err(|_| OfficeCoreError::Invalid(format!("{name} is not UTF-8")))?;
        let Some(rest) = text.strip_prefix(BYTE_ORDER_MARK) else { return Ok(text) };
        self.marked.insert(name.to_string());
        Ok(rest.to_string())
    }

    pub fn set(&mut self, name: &str, data: impl Into<Vec<u8>>) {
        let mut data = data.into();
        let mark = BYTE_ORDER_MARK.as_bytes();
        if self.marked.contains(name) && !data.starts_with(mark) {
            data.splice(0..0, mark.iter().copied());
        }
        self.changed.insert(name.to_string(), data);
    }

    /// Adds a part and declares its content type.
    pub fn add(&mut self, name: &str, content_type: &str, data: impl Into<Vec<u8>>) -> Result<()> {
        let entry = format!(
            r#"<Override PartName="/{}" ContentType="{content_type}"/>"#,
            xml::escape(name)
        );
        self.declare_type(&entry)?;
        self.set(name, data);
        Ok(())
    }

    /// Removes a part that only `owner` refers to, together with its
    /// content type, its own relationships and `owner`'s link to it.
    pub fn remove(&mut self, owner: &str, name: &str) -> Result<()> {
        let is_name = |found: &str| {
            found.strip_prefix('/').is_some_and(|found| found.eq_ignore_ascii_case(name))
        };
        self.remove_from_root(CONTENT_TYPES, |e| {
            e.is(CONTENT_TYPES_NS, "Override") && e.attr("PartName").is_some_and(|n| is_name(&n))
        })?;
        self.remove_from_root(&rels_name(owner), |e| {
            e.is(RELATIONSHIPS_NS, "Relationship")
                && e.attr("TargetMode").as_deref() != Some("External")
                && e.attr("Target").is_some_and(|target| resolve(owner, &target) == name)
        })?;
        for part in [name.to_string(), rels_name(name)] {
            self.changed.remove(&part);
            if self.archive.index_for_name(&part).is_some() {
                self.removed.insert(part);
            }
        }
        Ok(())
    }

    fn remove_from_root(&mut self, part: &str, unwanted: impl Fn(&Element) -> bool) -> Result<()> {
        let source = self.text(part)?;
        let tree = Tree::parse(&source)?;
        let edits = tree.root().children().filter(unwanted).map(|e| e.replace("")).collect();
        let edited = xml::apply(&source, edits)?;
        self.set(part, edited);
        Ok(())
    }

    /// Declares the content type for every part with this file extension,
    /// unless the package already does.
    pub fn declare_extension(&mut self, extension: &str, content_type: &str) -> Result<()> {
        let source = self.text(CONTENT_TYPES)?;
        let declared = Tree::parse(&source)?.root().children().any(|e| {
            e.is(CONTENT_TYPES_NS, "Default")
                && e.attr("Extension").is_some_and(|known| known.eq_ignore_ascii_case(extension))
        });
        if declared {
            return Ok(());
        }
        self.declare_type(&format!(
            r#"<Default Extension="{extension}" ContentType="{content_type}"/>"#
        ))
    }

    fn declare_type(&mut self, entry: &str) -> Result<()> {
        self.append_to_root(CONTENT_TYPES, CONTENT_TYPES_NS, entry)
    }

    /// Appends one element to the root of a part that uses a single
    /// namespace, normally declared as the default.
    fn append_to_root(&mut self, part: &str, namespace: &str, entry: &str) -> Result<()> {
        let source = self.text(part)?;
        let tree = Tree::parse(&source)?;
        let declarations = tree.root().declarations(&[("", namespace)]);
        let entry = entry.replacen(' ', &format!("{declarations} "), 1);
        let edited = xml::apply(&source, vec![tree.root().append(entry)])?;
        self.set(part, edited);
        Ok(())
    }

    /// A part's relationships; `""` means the package itself.
    pub fn relationships(&mut self, part: &str) -> Result<Vec<Relationship>> {
        let rels = rels_name(part);
        if !self.contains(&rels) {
            return Ok(Vec::new());
        }
        let source = self.text(&rels)?;
        let tree = Tree::parse(&source)?;
        let entries = tree.root().children().filter(|e| e.is(RELATIONSHIPS_NS, "Relationship"));
        Ok(entries
            .map(|e| {
                let external = e.attr("TargetMode").as_deref() == Some("External");
                let raw = e.attr("Target").unwrap_or_default();
                Relationship {
                    id: e.attr("Id").unwrap_or_default(),
                    kind: e.attr("Type").unwrap_or_default(),
                    target: if external { raw } else { resolve(part, &raw) },
                    external,
                }
            })
            .collect())
    }

    /// The part `part` points to through its first relationship of `kind`
    /// (the last segment of the type, such as `styles`).
    pub fn related(&mut self, part: &str, kind: &str) -> Result<Option<String>> {
        let wanted = format!("{REL}/{kind}");
        let found = self.relationships(part)?.into_iter().find(|r| r.kind == wanted && !r.external);
        Ok(found.map(|r| r.target))
    }

    /// The document, workbook or presentation part.
    pub fn main_part(&mut self) -> Result<String> {
        self.related("", "officeDocument")?.ok_or_else(|| {
            OfficeCoreError::Invalid(
                "the file has no main document part (Strict Open XML files can't be edited; \
                 save it as a regular Office file first)"
                    .into(),
            )
        })
    }

    /// Links `part` to `target` and returns the new relationship's id.
    pub fn relate(&mut self, part: &str, kind: &str, target: &str) -> Result<String> {
        let used: HashSet<String> = self.relationships(part)?.into_iter().map(|r| r.id).collect();
        let id = (1..).map(|n| format!("rId{n}")).find(|id| !used.contains(id)).unwrap();
        let rels = rels_name(part);
        if !self.contains(&rels) {
            let empty = format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
                 <Relationships xmlns=\"{RELATIONSHIPS_NS}\"></Relationships>"
            );
            self.set(&rels, empty);
        }
        let entry = format!(
            r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{}"/>"#,
            xml::escape(&relative(part, target))
        );
        self.append_to_root(&rels, RELATIONSHIPS_NS, &entry)?;
        Ok(id)
    }

    /// The first free name of the form `{prefix}{n}{suffix}`. Part names
    /// are case-insensitive, and numbers are shared across extensions.
    pub fn unused_name(&self, prefix: &str, suffix: &str) -> String {
        let prefix_lower = prefix.to_ascii_lowercase();
        let existing = self.archive.file_names().flatten();
        // Names of removed parts aren't reused.
        let names = existing.chain(self.changed.keys().map(|name| name.as_str().into()));
        let used: HashSet<String> = names
            .filter_map(|name| {
                let lower = name.to_ascii_lowercase();
                let (number, _) = lower.strip_prefix(&prefix_lower)?.split_once('.')?;
                Some(number.to_string())
            })
            .collect();
        let n = (1..).find(|n: &u32| !used.contains(&n.to_string())).unwrap();
        format!("{prefix}{n}{suffix}")
    }

    /// Identifies the exact contents of the file when it was opened.
    pub fn revision(&self) -> &str {
        &self.revision
    }

    /// Fails if the file isn't the one the caller last saw.
    pub fn check_revision(&self, expected: Option<&str>) -> Result<()> {
        match expected {
            Some(expected) if expected != self.revision => Err(OfficeCoreError::Invalid(format!(
                "the file has changed since revision {expected} (it is now {}); read it again \
                 before editing",
                self.revision
            ))),
            _ => Ok(()),
        }
    }

    /// Saves to a new file, failing if `dest` exists.
    pub fn save_new(self, dest: impl AsRef<Path>) -> Result<()> {
        let output = Some(dest.as_ref().to_path_buf());
        self.finish(&SaveOptions { output, ..Default::default() }).map(drop)
    }

    /// Saves over the file this was opened from.
    pub fn save(self) -> Result<()> {
        self.finish(&SaveOptions::default()).map(drop)
    }

    /// Checks the result and puts it where `options` say. A file is only
    /// ever replaced once the result passes, and only if nobody else has
    /// changed it in the meantime.
    pub fn finish(mut self, options: &SaveOptions) -> Result<Saved> {
        self.check_revision(options.expected_revision.as_deref())?;
        self.forget_unchanged()?;
        let names = self.changed.keys().chain(&self.removed).cloned();
        let parts_changed: Vec<String> = names.collect::<BTreeSet<_>>().into_iter().collect();
        let revision = self.revision.clone();

        if options.dry_run {
            if let Some(output) = &options.output {
                StagedFile::refuse_existing(output)?;
            }
            // Not next to the original: a dry run may be all that is allowed.
            let scratch = tempfile::NamedTempFile::new()?;
            self.write_verified(scratch.path())?;
            return Ok(Saved { revision, parts_changed });
        }
        if let Some(output) = &options.output {
            let staged = StagedFile::for_new(output)?;
            self.write_verified(staged.path())?;
            let revision = revision_of(&std::fs::read(staged.path())?);
            staged.create_new()?;
            return Ok(Saved { revision, parts_changed });
        }
        if parts_changed.is_empty() {
            return Ok(Saved { revision, parts_changed });
        }
        let path = std::mem::take(&mut self.path);
        let staged = StagedFile::new(&path)?;
        let archive = self.write_verified(staged.path())?;
        let opened = archive.into_inner().into_inner();
        if std::fs::read(&path)? != opened {
            return Err(OfficeCoreError::Invalid(format!(
                "{} was changed by something else during the edit; nothing was saved, try again",
                path.display()
            )));
        }
        let revision = revision_of(&std::fs::read(staged.path())?);
        staged.replace()?;
        Ok(Saved { revision, parts_changed })
    }

    /// Drops parts from the list of changes that ended up as they were.
    fn forget_unchanged(&mut self) -> Result<()> {
        let mut changed = std::mem::take(&mut self.changed);
        let mut same = Vec::new();
        for (name, data) in &changed {
            if self.removed.contains(name) || self.archive.index_for_name(name).is_none() {
                continue;
            }
            if self.part(name)? == *data {
                same.push(name.clone());
            }
        }
        for name in same {
            changed.remove(&name);
        }
        self.changed = changed;
        Ok(())
    }

    fn write_verified(mut self, path: &Path) -> Result<Archive> {
        let mut writer = zip::ZipWriter::new(std::fs::File::create(path)?);
        let options = SimpleFileOptions::default();
        for i in 0..self.archive.len() {
            let entry = self.archive.by_index_raw(i)?;
            let name = entry.name()?.into_owned();
            if self.removed.contains(&name) {
                continue;
            }
            match self.changed.get(&name) {
                Some(data) => {
                    writer.start_file(name, options)?;
                    writer.write_all(data)?;
                }
                None => writer.raw_copy_file(entry)?,
            }
        }
        for (name, data) in &self.changed {
            if self.removed.contains(name) || self.archive.index_for_name(name).is_none() {
                writer.start_file(name.as_str(), options)?;
                writer.write_all(data)?;
            }
        }
        writer.finish()?;
        self.verify(path)?;
        Ok(self.archive)
    }

    /// Re-reads the saved file and compares it with what was intended.
    fn verify(&mut self, path: &Path) -> Result<()> {
        let mut saved = zip::ZipArchive::new(std::fs::File::open(path)?)?;
        let (mut missing, mut suspicious) = (Vec::new(), Vec::new());
        for i in 0..self.archive.len() {
            let mut original = self.archive.by_index_raw(i)?;
            let name = original.name()?.into_owned();
            match saved.index_for_name(&name) {
                None if self.removed.contains(&name) => {}
                None => missing.push(name),
                Some(_) if self.changed.contains_key(&name) => {}
                Some(_) if self.removed.contains(&name) => {
                    suspicious.push(format!("{name}: still there after being removed"));
                }
                Some(index) => {
                    let mut copy = saved.by_index_raw(index)?;
                    let same_header = (copy.crc32(), copy.size(), copy.compression())
                        == (original.crc32(), original.size(), original.compression());
                    // Still compressed, so a zip bomb costs nothing extra.
                    let (mut before, mut after) = (Vec::new(), Vec::new());
                    original.read_to_end(&mut before)?;
                    copy.read_to_end(&mut after)?;
                    if !same_header || before != after {
                        suspicious.push(format!("{name}: changed, but wasn't edited"));
                    }
                }
            }
        }
        for (name, intended) in &self.changed {
            let Some(index) = saved.index_for_name(name) else {
                missing.push(name.clone());
                continue;
            };
            let mut written = Vec::new();
            saved.by_index(index)?.read_to_end(&mut written)?;
            if written != *intended {
                suspicious.push(format!("{name}: not saved as intended"));
            } else if (name.ends_with(".xml") || name.ends_with(".rels"))
                && !xml::is_well_formed(&written[..])
            {
                suspicious.push(format!("{name}: no longer valid XML"));
            }
        }
        if !missing.is_empty() {
            return Err(OfficeCoreError::PartLoss { missing_parts: missing });
        }
        let after = faults(&mut saved)?;
        if !after.is_empty() {
            let before = faults(&mut self.archive)?;
            suspicious.extend(after.difference(&before).cloned());
        }
        if !suspicious.is_empty() {
            return Err(OfficeCoreError::SuspiciousPartChange { details: suspicious });
        }
        Ok(())
    }
}

fn revision_of(data: &[u8]) -> String {
    sha2::Sha256::digest(data).iter().take(8).map(|byte| format!("{byte:02x}")).collect()
}

fn folder(part: &str) -> &str {
    part.rsplit_once('/').map_or("", |(folder, _)| folder)
}

fn rels_name(part: &str) -> String {
    let (folder, file) = part.rsplit_once('/').unwrap_or(("", part));
    let separator = if folder.is_empty() { "" } else { "/" };
    format!("{folder}{separator}_rels/{file}.rels")
}

/// Resolves a relationship target against the part that holds it.
pub(crate) fn resolve(part: &str, target: &str) -> String {
    let mut segments: Vec<&str> = match target.strip_prefix('/') {
        Some(_) => Vec::new(),
        None => folder(part).split('/').filter(|s| !s.is_empty()).collect(),
    };
    for segment in target.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            name => segments.push(name),
        }
    }
    segments.join("/")
}

/// The inverse of [`resolve`].
fn relative(part: &str, target: &str) -> String {
    let from: Vec<&str> = folder(part).split('/').filter(|s| !s.is_empty()).collect();
    let to: Vec<&str> = target.split('/').collect();
    let shared = from.iter().zip(&to[..to.len() - 1]).take_while(|(a, b)| a == b).count();
    let mut out = vec![".."; from.len() - shared];
    out.extend(&to[shared..]);
    out.join("/")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn relationship_targets_round_trip() {
        for (part, target, written) in [
            ("", "word/document.xml", "word/document.xml"),
            ("word/document.xml", "word/media/image1.png", "media/image1.png"),
            ("ppt/slides/slide1.xml", "ppt/slideLayouts/l.xml", "../slideLayouts/l.xml"),
            ("word/document.xml", "customXml/item1.xml", "../customXml/item1.xml"),
        ] {
            assert_eq!(relative(part, target), written);
            assert_eq!(resolve(part, written), target);
        }
        assert_eq!(resolve("ppt/slides/slide1.xml", "/ppt/media/a.png"), "ppt/media/a.png");
        assert_eq!(rels_name(""), "_rels/.rels");
        assert_eq!(rels_name("ppt/slides/slide1.xml"), "ppt/slides/_rels/slide1.xml.rels");
    }

    fn write_zip(path: &Path, entries: &[(&str, &[u8])]) {
        let mut zip = zip::ZipWriter::new(std::fs::File::create(path).unwrap());
        for (name, content) in entries {
            zip.start_file(*name, SimpleFileOptions::default()).unwrap();
            zip.write_all(content).unwrap();
        }
        zip.finish().unwrap();
    }

    #[test]
    fn verification_notices_a_changed_part() {
        let dir = tempfile::tempdir().unwrap();
        let [original, same, changed] = ["a", "b", "c"].map(|name| dir.path().join(name));
        write_zip(&original, &[("part.bin", b"one")]);
        write_zip(&same, &[("part.bin", b"one")]);
        write_zip(&changed, &[("part.bin", b"two")]);
        let mut package = Package::open(&original).unwrap();
        package.verify(&same).unwrap();
        let error = package.verify(&changed).unwrap_err();
        assert!(matches!(error, OfficeCoreError::SuspiciousPartChange { .. }), "{error}");
    }

    /// Unpacking untouched parts would let a zip bomb stall every save.
    #[test]
    fn untouched_parts_are_compared_without_unpacking_them() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        write_zip(&path, &[("part.bin", b"one")]);
        let mut bytes = std::fs::read(&path).unwrap();
        bytes[30 + "part.bin".len()] = 0xFF; // The data can no longer be unpacked.
        std::fs::write(&path, &bytes).unwrap();
        let mut package = Package::open(&path).unwrap();
        assert!(package.part("part.bin").is_err());
        package.verify(&path).unwrap();
    }

    /// Otherwise a small file could be copied out into an enormous one.
    #[test]
    fn refuses_entries_that_share_their_data() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        let noise: Vec<u8> =
            (0..5_000u32).map(|n| (n.wrapping_mul(2_654_435_761) >> 24) as u8).collect();
        write_zip(&path, &[("a.bin", &noise), ("b.bin", &noise)]);
        Package::open(&path).unwrap();

        // Point the second directory entry at the first entry's data, and
        // drop the second copy from the file.
        let mut bytes = std::fs::read(&path).unwrap();
        let find = |bytes: &[u8], mark: &[u8]| -> Vec<usize> {
            (0..bytes.len() - 3).filter(|&i| bytes[i..].starts_with(mark)).collect()
        };
        let second = find(&bytes, b"PK\x03\x04")[1];
        let directory = find(&bytes, b"PK\x01\x02");
        bytes[directory[1] + 42..directory[1] + 46].fill(0);
        let end = find(&bytes, b"PK\x05\x06")[0];
        bytes[end + 16..end + 20].copy_from_slice(&(second as u32).to_le_bytes());
        bytes.drain(second..directory[0]);
        std::fs::write(&path, &bytes).unwrap();
        assert_eq!(zip::ZipArchive::new(Cursor::new(bytes)).unwrap().len(), 2);
        let error = Package::open(&path).err().expect("accepted shared data");
        assert!(error.to_string().contains("overlap"), "{error}");
    }

    fn sample(path: &Path) {
        let types = format!(
            r#"<Types xmlns="{CONTENT_TYPES_NS}"><Override PartName="/xl/A.xml" ContentType="a"/><Override PartName="/xl/b.xml" ContentType="b"/></Types>"#
        );
        let rels = format!(
            r#"<Relationships xmlns="{RELATIONSHIPS_NS}"><Relationship Id="r1" Type="{REL}/a" Target="a.xml"/><Relationship Id="r2" Type="{REL}/b" Target="b.xml"/></Relationships>"#
        );
        let parts = [
            (CONTENT_TYPES, types.as_bytes()),
            ("xl/_rels/w.xml.rels", rels.as_bytes()),
            ("xl/a.xml", b"<a/>".as_slice()),
            ("xl/b.xml", b"<b/>"),
        ];
        write_zip(path, &parts);
    }

    #[test]
    fn removing_a_part_removes_every_mention_of_it() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        sample(&path);
        let mut package = Package::open(&path).unwrap();
        package.remove("xl/w.xml", "xl/a.xml").unwrap();
        assert!(!package.contains("xl/a.xml"));
        package.save().unwrap();

        let mut package = Package::open(&path).unwrap();
        assert!(!package.contains("xl/a.xml"));
        assert_eq!(package.text("xl/b.xml").unwrap(), "<b/>");
        let targets = package.relationships("xl/w.xml").unwrap();
        assert_eq!(targets.iter().map(|r| r.target.as_str()).collect::<Vec<_>>(), ["xl/b.xml"]);
        let types = package.text(CONTENT_TYPES).unwrap();
        assert!(!types.contains("A.xml") && types.contains("/xl/b.xml"), "{types}");
    }

    #[test]
    fn refuses_to_overwrite_changes_made_since_opening() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        sample(&path);
        let mut package = Package::open(&path).unwrap();
        package.set("xl/a.xml", "<a>mine</a>");
        write_zip(&path, &[("xl/a.xml", b"<a>theirs</a>")]);
        let theirs = std::fs::read(&path).unwrap();
        let error = package.save().unwrap_err();
        assert!(error.to_string().contains("changed"), "{error}");
        assert_eq!(std::fs::read(&path).unwrap(), theirs);
    }

    #[test]
    fn limits_how_much_is_unpacked_in_total() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        write_zip(&path, &[("a.xml", b"<a>12345</a>"), ("b.xml", b"<b/>")]);
        let mut package = Package::open(&path).unwrap();
        package.unpack_limit = 14;
        for _ in 0..3 {
            package.part("a.xml").expect("reading a part again costs nothing");
        }
        let error = package.part("b.xml").unwrap_err();
        assert!(error.to_string().contains("too large"), "{error}");
    }

    #[test]
    fn limits_how_much_xml_is_gone_through() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        write_zip(&path, &[("a.xml", b"<a>12345</a>")]);
        let mut package = Package::open(&path).unwrap();
        package.work_left = 30;
        assert!(package.text("a.xml").is_ok());
        package.set("a.xml", "<a>1234567890</a>");
        assert!(package.text("a.xml").is_ok(), "17 bytes and 12 are within the limit");
        assert!(package.text("a.xml").unwrap_err().to_string().contains("split"));
    }

    /// Each edit leaves behind something Office would report as damage.
    #[test]
    fn refuses_to_save_a_package_that_no_longer_fits_together() {
        type Break = fn(&mut Package);
        let cases: [(&str, Break); 6] = [
            ("xl/new.bin", |p| p.set("xl/new.bin", "no content type")),
            ("links to gone.xml", |p| {
                p.relate("xl/w.xml", "a", "xl/gone.xml").unwrap();
            }),
            ("xl/ghost.xml", |p| {
                p.add("xl/ghost.xml", "a", "<a/>").unwrap();
                p.changed.remove("xl/ghost.xml");
            }),
            ("r1", |p| {
                let rels = p.text("xl/_rels/w.xml.rels").unwrap();
                p.set("xl/_rels/w.xml.rels", rels.replace("r2", "r1"));
            }),
            ("XL/A.XML", |p| p.set("XL/A.XML", "<a/>")),
            ("xml", |p| {
                p.declare_type(r#"<Default Extension="xml" ContentType="b"/>"#).unwrap();
                p.declare_type(r#"<Default Extension="XML" ContentType="c"/>"#).unwrap();
            }),
        ];
        for (named, damage) in cases {
            let dir = tempfile::tempdir().unwrap();
            let path = dir.path().join("a");
            sample(&path);
            let before = std::fs::read(&path).unwrap();
            let mut package = Package::open(&path).unwrap();
            damage(&mut package);
            let error = package.save().expect_err(named).to_string();
            assert!(error.to_lowercase().contains(&named.to_lowercase()), "{named}: {error}");
            assert_eq!(std::fs::read(&path).unwrap(), before);
        }
    }

    /// Plenty of real files have small faults that Office puts up with.
    #[test]
    fn faults_that_were_already_there_do_not_block_an_edit() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        let rels = format!(
            r#"<Relationships xmlns="{RELATIONSHIPS_NS}"><Relationship Id="r" Type="t" Target="gone.xml"/><Relationship Id="r" Type="t" Target="gone.xml"/></Relationships>"#
        );
        let types = format!(r#"<Types xmlns="{CONTENT_TYPES_NS}"/>"#);
        write_zip(&path, &[
            (CONTENT_TYPES, types.as_bytes()),
            ("_rels/a.xml.rels", rels.as_bytes()),
            ("_rels/b.xml.rels", b"not xml"),
            ("a.xml", b"<a/>"),
        ]);
        let mut package = Package::open(&path).unwrap();
        package.set("a.xml", "<a>new</a>");
        package.save().unwrap();
        assert_eq!(Package::open(&path).unwrap().text("a.xml").unwrap(), "<a>new</a>");
    }

    #[test]
    fn refuses_absurdly_long_part_names() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        write_zip(&path, &[(&"a/".repeat(600), b"x")]);
        assert!(Package::open(&path).is_err());
    }

    #[test]
    fn an_edited_part_keeps_its_byte_order_mark() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        write_zip(&path, &[("a.xml", "\u{feff}<a/>".as_bytes()), ("b.xml", b"<b/>")]);
        let mut package = Package::open(&path).unwrap();
        for name in ["a.xml", "b.xml"] {
            let text = package.text(name).unwrap();
            assert!(text.starts_with('<'));
            package.set(name, text.replace("/>", ">1</>").replace("</>", &format!("</{}>", &name[..1])));
            // Editing twice must not add a second one.
            let text = package.text(name).unwrap();
            package.set(name, text.replace('1', "2"));
        }
        package.save().unwrap();
        let mut saved = Package::open(&path).unwrap();
        assert_eq!(saved.part("a.xml").unwrap(), "\u{feff}<a>2</a>".as_bytes());
        assert_eq!(saved.part("b.xml").unwrap(), b"<b>2</b>");
    }

    fn edited(path: &Path) -> Package {
        let mut package = Package::open(path).unwrap();
        package.set("a.xml", "<b/>");
        package
    }

    #[test]
    fn a_dry_run_reports_and_checks_but_saves_nothing() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        write_zip(&path, &[("a.xml", b"<a/>"), ("b.xml", b"<b/>")]);
        let original = std::fs::read(&path).unwrap();
        let revision = Package::open(&path).unwrap().revision().to_string();
        let output = dir.path().join("new");

        for output in [None, Some(output.clone())] {
            let options = SaveOptions { output, dry_run: true, ..Default::default() };
            let saved = edited(&path).finish(&options).unwrap();
            assert_eq!(saved, Saved { revision: revision.clone(), parts_changed: vec!["a.xml".into()] });
        }
        let mut broken = edited(&path);
        broken.set("a.xml", "<b>");
        let options = SaveOptions { dry_run: true, ..Default::default() };
        assert!(broken.finish(&options).is_err());

        assert_eq!(std::fs::read(&path).unwrap(), original);
        assert_eq!(std::fs::read_dir(dir.path()).unwrap().count(), 1);
    }

    #[test]
    fn a_dry_run_fails_where_saving_would() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        write_zip(&path, &[("a.xml", b"<a/>")]);
        let options = SaveOptions { output: Some(path.clone()), dry_run: true, ..Default::default() };
        assert!(edited(&path).finish(&options).is_err(), "the output exists");
    }

    #[test]
    fn revisions_follow_the_content() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        write_zip(&path, &[("a.xml", b"<a/>")]);
        let package = Package::open(&path).unwrap();
        let first = package.revision().to_string();
        assert!(package.check_revision(None).is_ok());
        assert!(package.check_revision(Some(&first)).is_ok());

        let saved = edited(&path).finish(&SaveOptions::default()).unwrap();
        assert_ne!(saved.revision, first);
        let package = Package::open(&path).unwrap();
        assert_eq!(package.revision(), saved.revision);
        let error = package.check_revision(Some(&first)).unwrap_err().to_string();
        assert!(error.contains(package.revision()), "{error}");

        let before = std::fs::read(&path).unwrap();
        let output = dir.path().join("new");
        for (output, dry_run) in [(None, false), (None, true), (Some(output.clone()), false)] {
            let options = SaveOptions { output, dry_run, expected_revision: Some(first.clone()) };
            assert!(edited(&path).finish(&options).is_err());
        }
        assert_eq!(std::fs::read(&path).unwrap(), before);
        assert!(!output.exists());
    }

    #[test]
    fn saving_without_a_change_leaves_the_file_alone() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("a");
        write_zip(&path, &[("a.xml", b"<a/>")]);
        let modified = |path: &Path| std::fs::metadata(path).unwrap().modified().unwrap();
        let before = modified(&path);
        let mut package = Package::open(&path).unwrap();
        // Setting a part to what it already holds is not a change.
        package.set("a.xml", "<a/>");
        let saved = package.finish(&SaveOptions::default()).unwrap();
        assert_eq!(saved.parts_changed, Vec::<String>::new());
        assert_eq!(modified(&path), before);
    }
}
