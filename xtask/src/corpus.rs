//! `cargo xtask corpus <folder> [<results>]`: makes every kind of edit to
//! every Office file in a folder and checks that nothing else in the file
//! changed. Keeps the edited files if given a folder for the results, for
//! `tests/validator` to check.
//!
//! The checks read the zip directly and don't rely on the ones that run
//! during a save, so they can catch a mistake in those.

use anyhow::{Context, Result, bail};
use office_core::error::OfficeCoreError;
use office_core::xml::Tree;
use std::collections::{BTreeMap, BTreeSet};
use std::io::Read;
use std::panic::{AssertUnwindSafe, catch_unwind};
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::time::{Duration, Instant};

const PNG: &[u8] = include_bytes!("../../tests/fixtures/tiny_red.png");
const ADDED: &str = "Added by Inkwell";
const SLOW: Duration = Duration::from_secs(20);

type Parts = BTreeMap<String, Vec<u8>>;

#[derive(Default)]
pub struct Report {
    pub files: usize,
    pub edits: usize,
    /// Edits that were turned down, by reason.
    pub refused: BTreeMap<String, Vec<String>>,
    pub failures: Vec<String>,
}

/// One edit: makes `out` from `source`, which are the same file for edits
/// that work in place.
struct Edit {
    name: &'static str,
    in_place: bool,
    run: fn(&Path, &Path) -> office_core::error::Result<()>,
    /// Compares the parts before and after.
    check: fn(&Parts, &Parts) -> Result<()>,
}

fn image() -> office_oxide::ir::ImageFormat {
    office_oxide::ir::ImageFormat::Png
}

const DOCX: &[Edit] = &[
    Edit {
        name: "docx append paragraph",
        in_place: false,
        run: |from, to| {
            office_docx::append_paragraph(from, to, vec![office_docx::RunSpec::plain(ADDED)], None)
        },
        check: |before, after| only_inserted(before, after, &["document"], &[]),
    },
    Edit {
        name: "docx insert table",
        in_place: false,
        run: |from, to| office_docx::insert_table(from, to, vec![vec![ADDED.into(), "2".into()]]),
        check: |before, after| only_inserted(before, after, &["document"], &[]),
    },
    Edit {
        name: "docx insert image",
        in_place: false,
        run: |from, to| office_docx::insert_image(from, to, PNG.to_vec(), image(), None),
        check: |before, after| {
            only_inserted(before, after, &["document", ".rels", "[Content_Types]"], &["media/"])
        },
    },
    Edit {
        name: "docx replace text",
        in_place: true,
        run: |path, _| office_docx::replace_text(path, "e", "E").map(drop),
        check: |before, after| same_apart_from_case(before, after, "word/"),
    },
];

const PPTX: &[Edit] = &[
    Edit {
        name: "pptx add slide",
        in_place: false,
        run: |from, to| {
            let spec = office_pptx::SlideSpec {
                title: Some(ADDED.into()),
                bullets: vec!["one".into()],
                notes: Some("note".into()),
            };
            office_pptx::add_slide(from, to, spec)
        },
        check: |before, after| only_inserted(before, after, DECK, NEW_SLIDE),
    },
    Edit {
        name: "pptx insert table",
        in_place: false,
        run: |from, to| office_pptx::insert_table(from, to, vec![vec![ADDED.into(), "2".into()]]),
        check: |before, after| only_inserted(before, after, DECK, NEW_SLIDE),
    },
    Edit {
        name: "pptx insert image",
        in_place: false,
        run: |from, to| office_pptx::insert_image(from, to, PNG.to_vec(), image(), 0, 0, 914_400, 914_400),
        check: |before, after| only_inserted(before, after, DECK, NEW_SLIDE),
    },
    Edit {
        name: "pptx set notes",
        in_place: false,
        run: |from, to| office_pptx::set_notes(from, to, 0, ADDED),
        check: |before, after| {
            let mut before = before.clone();
            // Existing notes are meant to be replaced.
            before.retain(|name, _| !name.contains("notesSlides/notesSlide"));
            only_inserted(&before, after, DECK, NEW_SLIDE)
        },
    },
    Edit {
        name: "pptx replace text",
        in_place: true,
        run: |path, _| office_pptx::replace_text(path, "e", "E").map(drop),
        check: |before, after| same_apart_from_case(before, after, "ppt/"),
    },
];
const DECK: &[&str] = &["ppt/presentation", ".rels", "[Content_Types]"];
const NEW_SLIDE: &[&str] = &["slides/", "notesSlides/", "notesMasters/", "theme/", "media/"];

const XLSX: &[Edit] = &[
    Edit {
        name: "xlsx write new cell",
        in_place: true,
        run: |path, _| {
            let value = office_xlsx::CellWriteValue::Text(ADDED.into());
            office_xlsx::write_cells(path, vec![(0, "XFA999999".into(), value)]).map(drop)
        },
        check: |before, after| only_cells_changed(before, after, 1),
    },
    Edit {
        name: "xlsx overwrite cell",
        in_place: true,
        run: |path, _| {
            let value = office_xlsx::CellWriteValue::Number(12345.0);
            let cell = first_formula(path).unwrap_or("A1".into());
            office_xlsx::write_cells(path, vec![(0, cell, value)]).map(drop)
        },
        check: |before, after| only_cells_changed(before, after, 1),
    },
];

fn edits_for(path: &Path) -> &'static [Edit] {
    let extension = path.extension().and_then(|e| e.to_str()).unwrap_or_default();
    match extension.to_ascii_lowercase().as_str() {
        "docx" | "docm" | "dotx" => DOCX,
        "xlsx" | "xlsm" | "xltx" => XLSX,
        "pptx" | "pptm" | "potx" => PPTX,
        _ => &[],
    }
}

fn parts(path: &Path) -> Result<Parts> {
    let mut zip = zip::ZipArchive::new(std::fs::File::open(path)?)?;
    let mut parts = Parts::new();
    for i in 0..zip.len() {
        let mut entry = zip.by_index(i)?;
        let mut data = Vec::new();
        entry.read_to_end(&mut data)?;
        parts.insert(entry.name()?.into_owned(), data);
    }
    Ok(parts)
}

/// Every part is still there, only parts named in `may_change` differ, and
/// all they have is something extra. New parts are of a kind in `may_add`.
fn only_inserted(before: &Parts, after: &Parts, may_change: &[&str], may_add: &[&str]) -> Result<()> {
    let named = |name: &str, kinds: &[&str]| kinds.iter().any(|kind| name.contains(kind));
    for (name, old) in before {
        let new = after.get(name).with_context(|| format!("{name} was dropped"))?;
        if new == old {
            continue;
        }
        if !named(name, may_change) {
            bail!("{name} changed");
        }
        // The slide list and the notes master are two separate additions.
        if !is_subsequence(old, new) {
            bail!("{name} lost some of its content");
        }
        Tree::parse(utf8(new)?).with_context(|| format!("{name} is damaged"))?;
    }
    let added = after.keys().filter(|name| !before.contains_key(*name));
    for name in added.filter(|name| !name.ends_with(".rels")) {
        // Edits that replace notes leave them out of `before`.
        if !named(name, may_add) {
            bail!("{name} was added");
        }
    }
    Ok(())
}

fn is_subsequence(old: &[u8], new: &[u8]) -> bool {
    let mut rest = new.iter();
    old.iter().all(|byte| rest.any(|other| other == byte))
}

fn utf8(data: &[u8]) -> Result<&str> {
    let text = std::str::from_utf8(data)?;
    Ok(text.strip_prefix('\u{feff}').unwrap_or(text))
}

/// For replacing e with E: the parts only differ in that, apart from how
/// text elements are written.
fn same_apart_from_case(before: &Parts, after: &Parts, folder: &str) -> Result<()> {
    if !before.keys().eq(after.keys()) {
        bail!("parts were added or dropped");
    }
    for (name, old) in before {
        let new = &after[name];
        if new == old {
            continue;
        }
        if !name.starts_with(folder) {
            bail!("{name} changed");
        }
        if outline(utf8(old)?)? != outline(utf8(new)?)? {
            bail!("{name} changed in more than the replaced text");
        }
    }
    Ok(())
}

/// Elements and text of a part, in lower case and without `xml:space`.
fn outline(source: &str) -> Result<Vec<String>> {
    let tree = Tree::parse(source)?;
    let describe = |e: office_core::xml::Element| {
        let markup = e.outer_xml();
        let tag = &markup[..e.inner_xml().as_ptr() as usize - markup.as_ptr() as usize];
        let is_text = e.local_name() == "t";
        let tag = if is_text { e.qualified_name() } else { tag };
        format!("{tag}{}", if is_text { e.text().to_lowercase() } else { String::new() })
    };
    Ok(tree.root().descendants().map(describe).collect())
}

const SHEET: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/// Where each cell is, its formula if any, and its markup.
fn cells(source: &str) -> Result<BTreeMap<String, (bool, String)>> {
    let tree = Tree::parse(source)?;
    let cells = tree.root().descendants().filter(|e| e.is(SHEET, "c"));
    Ok(cells
        .filter_map(|e| {
            let formula = e.child(SHEET, "f").is_some();
            Some((e.attr("r")?, (formula, e.outer_xml().to_string())))
        })
        .collect())
}

fn first_formula(path: &Path) -> Option<String> {
    let parts = parts(path).ok()?;
    let sheet = parts.iter().find(|(name, _)| name.ends_with("worksheets/sheet1.xml"))?.1;
    let cells = cells(utf8(sheet).ok()?).ok()?;
    cells.into_iter().find(|(_, (formula, _))| *formula).map(|(cell, _)| cell)
}

fn only_cells_changed(before: &Parts, after: &Parts, writes: usize) -> Result<()> {
    let mut changed_cells = 0;
    for (name, old) in before {
        let Some(new) = after.get(name) else {
            if name.to_lowercase().contains("calcchain") {
                continue;
            }
            bail!("{name} was dropped");
        };
        if new == old {
            continue;
        }
        let expected = ["workbook", "[Content_Types]"].iter().any(|kind| name.contains(kind));
        if !expected && !name.contains("sheet") {
            bail!("{name} changed");
        }
        if expected {
            Tree::parse(utf8(new)?)?;
            continue;
        }
        let (old, new) = (cells(utf8(old)?)?, cells(utf8(new)?)?);
        for (cell, (formula, markup)) in &old {
            let Some((still_formula, now)) = new.get(cell) else { bail!("{name}: {cell} is gone") };
            // A formula may be written out in full, but has to stay one.
            changed_cells += usize::from(now != markup && !(*formula && *still_formula));
        }
        changed_cells += new.keys().filter(|cell| !old.contains_key(*cell)).count();
    }
    if after.keys().any(|name| !before.contains_key(name)) {
        bail!("parts were added");
    }
    if changed_cells > writes {
        bail!("{changed_cells} cells changed instead of {writes}");
    }
    Ok(())
}

enum Outcome {
    Passed,
    Refused(String),
}

fn try_edit(
    edit: &Edit,
    source: &Path,
    before: &Parts,
    folder: &Path,
    keep: Option<&Path>,
) -> Result<Outcome> {
    let extension = source.extension().and_then(|e| e.to_str()).unwrap_or_default();
    let folder = tempfile::tempdir_in(folder)?;
    let input = folder.path().join(format!("in.{extension}"));
    std::fs::copy(source, &input)?;
    let output = if edit.in_place { input.clone() } else { input.with_file_name(format!("out.{extension}")) };

    let started = Instant::now();
    let result = catch_unwind(AssertUnwindSafe(|| (edit.run)(&input, &output)));
    if started.elapsed() > SLOW {
        bail!("took {:?}", started.elapsed());
    }
    let original = std::fs::read(source)?;
    match result {
        Err(_) => bail!("crashed"),
        Ok(Err(error)) => {
            if std::fs::read(&input)? != original || (!edit.in_place && output.exists()) {
                bail!("was refused but still changed something: {error}");
            }
            if matches!(
                error,
                OfficeCoreError::PartLoss { .. } | OfficeCoreError::SuspiciousPartChange { .. }
            ) {
                bail!("produced a damaged file, caught on saving: {error}");
            }
            Ok(Outcome::Refused(error.to_string()))
        }
        Ok(Ok(())) => {
            if !edit.in_place && std::fs::read(&input)? != original {
                bail!("changed its source");
            }
            if let Some(keep) = keep {
                std::fs::create_dir_all(keep)?;
                std::fs::copy(source, keep.join(format!("before.{extension}")))?;
                std::fs::copy(&output, keep.join(format!("{}.{extension}", edit.name)))?;
            }
            (edit.check)(before, &parts(&output)?)?;
            // A file that could be read before has to be readable after.
            if office_oxide::Document::open(source).is_ok() {
                office_oxide::Document::open(&output).context("can no longer be read")?;
            }
            Ok(Outcome::Passed)
        }
    }
}

fn find(folder: &Path, found: &mut Vec<PathBuf>) -> Result<()> {
    for entry in std::fs::read_dir(folder)? {
        let path = entry?.path();
        if path.is_dir() {
            find(&path, found)?;
        } else if !edits_for(&path).is_empty() {
            found.push(path);
        }
    }
    Ok(())
}

pub fn check(folder: &Path, results: Option<&Path>) -> Result<Report> {
    let mut files = Vec::new();
    find(folder, &mut files).with_context(|| format!("reading {}", folder.display()))?;
    files.sort();
    let scratch = tempfile::tempdir()?;
    let (next, report) = (AtomicUsize::new(0), Mutex::new(Report::default()));
    let threads = std::thread::available_parallelism()?.get().div_ceil(2);
    std::thread::scope(|scope| {
        for _ in 0..threads {
            scope.spawn(|| {
                while let Some(file) = files.get(next.fetch_add(1, Ordering::Relaxed)) {
                    let name = file.strip_prefix(folder).unwrap_or(file).display().to_string();
                    let Ok(before) = parts(file) else {
                        let mut report = report.lock().unwrap();
                        report.refused.entry("not a readable zip file".into()).or_default().push(name);
                        continue;
                    };
                    report.lock().unwrap().files += 1;
                    let keep = results.map(|results| results.join(&name));
                    for edit in edits_for(file) {
                        let outcome =
                            try_edit(edit, file, &before, scratch.path(), keep.as_deref());
                        let mut report = report.lock().unwrap();
                        report.edits += 1;
                        match outcome {
                            Ok(Outcome::Passed) => {}
                            Ok(Outcome::Refused(reason)) => {
                                report.refused.entry(reason).or_default().push(format!("{name}: {}", edit.name));
                            }
                            Err(error) => {
                                report.failures.push(format!("{name}: {}: {error:#}", edit.name));
                            }
                        }
                    }
                }
            });
        }
    });
    let mut report = report.into_inner().unwrap();
    report.failures.sort();
    Ok(report)
}

pub fn run(folder: &Path, results: Option<&Path>) -> Result<()> {
    if let Some(results) = results {
        // Files left from an earlier run would be checked as if they were new.
        std::fs::create_dir(results)
            .with_context(|| format!("{} has to be a new folder", results.display()))?;
    }
    let report = check(folder, results)?;
    let refused: usize = report.refused.values().map(Vec::len).sum();
    println!("{} files, {} edits, {refused} refused", report.files, report.edits);
    for (reason, edits) in &report.refused {
        println!("  {:4}  {reason}  (such as {})", edits.len(), edits[0]);
    }
    let unique: BTreeSet<&String> = report.failures.iter().collect();
    for failure in &unique {
        println!("FAILED  {failure}");
    }
    if !unique.is_empty() {
        bail!("{} edits went wrong", unique.len());
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn every_edit_leaves_the_rest_of_every_corpus_file_alone() {
        let corpus = Path::new(env!("CARGO_MANIFEST_DIR")).join("../tests/fixtures/corpus");
        let report = check(&corpus, None).unwrap();
        assert_eq!(report.failures, Vec::<String>::new());
        assert!(report.files >= 21, "only {} files", report.files);
        // An edit that is turned down tests nothing, so list each here.
        let mut refused: Vec<&str> =
            report.refused.values().flatten().filter_map(|edit| edit.split(['/', '\\']).next_back()).collect();
        refused.sort();
        assert_eq!(refused, EXPECTED_REFUSALS);
    }

    const EXPECTED_REFUSALS: &[&str] = &[
        // Its first formula fills several cells.
        "array_formula.xlsx: xlsx overwrite cell",
        "strict.docx: docx append paragraph",
        "strict.docx: docx insert image",
        "strict.docx: docx insert table",
        "strict.docx: docx replace text",
    ];

    fn some_parts(parts: &[(&str, &str)]) -> Parts {
        parts.iter().map(|(name, text)| (name.to_string(), text.as_bytes().to_vec())).collect()
    }

    #[test]
    fn notices_lost_content_in_an_insertion() {
        let before = some_parts(&[("document.xml", "<a><b/><c/></a>"), ("other.xml", "<o/>")]);
        let check = |parts: &[(&str, &str)]| {
            only_inserted(&before, &some_parts(parts), &["document"], &["media/"]).is_ok()
        };
        let other = ("other.xml", "<o/>");
        assert!(check(&[("document.xml", "<a><b/><new/><c/></a>"), other]));
        assert!(!check(&[("document.xml", "<a><b/><new/></a>"), other]), "lost an element");
        assert!(!check(&[("document.xml", "<a><b/><c/><new></a>"), other]), "malformed");
        assert!(!check(&[("document.xml", "<a><b/><c/></a>")]), "lost a part");
        assert!(!check(&[("document.xml", "<a><b/><c/></a>"), ("other.xml", "<o>1</o>")]));
        assert!(!check(&[("document.xml", "<a><b/><c/></a>"), other, ("odd.xml", "<o/>")]));
    }

    #[test]
    fn notices_more_than_the_replaced_text_changing() {
        let before = some_parts(&[("word/a.xml", r#"<a><r b="1"/><t>one”</t></a>"#)]);
        let check = |text| same_apart_from_case(&before, &some_parts(&[("word/a.xml", text)]), "word/");
        assert!(check(r#"<a><r b="1"/><t xml:space="preserve">onE”</t></a>"#).is_ok());
        assert!(check(r#"<a><r b="1"/><t>on”</t></a>"#).is_err(), "lost a letter");
        assert!(check(r#"<a><r b="2"/><t>onE”</t></a>"#).is_err(), "changed a property");
        assert!(check(r#"<a><t>onE”</t></a>"#).is_err(), "lost an element");
    }

    #[test]
    fn notices_other_cells_changing() {
        let sheet = |cells: &str| {
            let source = format!(r#"<worksheet xmlns="{SHEET}">{cells}</worksheet>"#);
            some_parts(&[("xl/worksheets/sheet1.xml", &source)])
        };
        let one = r#"<c r="A1"><v>1</v></c>"#;
        let formula = r#"<c r="A2"><f>A1</f><v>1</v></c>"#;
        let before = sheet(&format!("{one}{formula}"));
        let check = |cells: &str| only_cells_changed(&before, &sheet(cells), 1).is_ok();
        assert!(check(&format!(r#"{one}{formula}<c r="A3"><v>3</v></c>"#)));
        assert!(!check(one), "lost a formula");
        assert!(!check(r#"<c r="A1"><v>2</v></c><c r="A2"><v>1</v></c>"#), "two cells changed");
    }
}
