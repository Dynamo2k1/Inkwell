//! Structural edits must add to a document without disturbing anything
//! already in it: every original part survives, and every part the edit had
//! no reason to touch is byte-for-byte identical.

use office_docx::RunSpec;
use std::collections::BTreeMap;
use std::io::{Read, Write};
use std::path::{Path, PathBuf};

fn fixture(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../tests/fixtures").join(name)
}

fn parts(path: &Path) -> BTreeMap<String, Vec<u8>> {
    let mut zip = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut entry = zip.by_index(i).unwrap();
            let mut data = Vec::new();
            entry.read_to_end(&mut data).unwrap();
            (entry.name().unwrap().into_owned(), data)
        })
        .collect()
}

const BODY: &str = r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Quarterly plan</w:t></w:r></w:p>
<w:p><w:pPr><w:pStyle w:val="ListBullet"/></w:pPr><w:r><w:t>First bullet</w:t></w:r></w:p>
<w:p><w:r><w:t xml:space="preserve">Body with a </w:t></w:r><w:ins w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>tracked insertion</w:t></w:r></w:ins></w:p>
<w:sdt><w:sdtPr><w:alias w:val="Client"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Content control</w:t></w:r></w:p></w:sdtContent></w:sdt>
"#;

/// The real Word template with a heading, list, tracked change and content
/// control in its body, plus a part no library knows about.
fn rich_document(dir: &Path) -> PathBuf {
    altered_document(dir, |xml| xml)
}

fn altered_document(dir: &Path, alter: impl Fn(String) -> String) -> PathBuf {
    let path = dir.join("rich.docx");
    let mut zip = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
    let options = zip::write::SimpleFileOptions::default();
    for (name, mut data) in parts(&fixture("docx_default_template.docx")) {
        if name == "word/document.xml" {
            let xml = String::from_utf8(data).unwrap();
            data = alter(xml.replace("<w:body>", &format!("<w:body>{BODY}"))).into_bytes();
        }
        zip.start_file(name, options).unwrap();
        zip.write_all(&data).unwrap();
    }
    zip.start_file("custom/unknown.bin", options).unwrap();
    zip.write_all(b"\x00\x01 vendor data").unwrap();
    zip.finish().unwrap();
    path
}

/// Asserts `after` still holds everything in `before`, that only `touched`
/// parts changed, and that the original body survives verbatim.
fn assert_only_added(before: &Path, after: &Path, touched: &[&str]) {
    let (before, after) = (parts(before), parts(after));
    for (name, data) in &before {
        let now = after.get(name).unwrap_or_else(|| panic!("{name} was dropped"));
        if !touched.contains(&name.as_str()) {
            assert!(now == data, "{name} changed but had no reason to");
        }
    }
    let document = String::from_utf8(after["word/document.xml"].clone()).unwrap();
    assert!(document.contains(BODY), "original body was altered:\n{document}");
    let body_end = document.rfind("</w:body>").unwrap();
    let section = document.rfind("<w:sectPr").unwrap();
    assert!(!document[section..body_end].contains("<w:p>"), "content after the final sectPr");
}

#[test]
fn append_paragraph_preserves_everything() {
    let dir = tempfile::tempdir().unwrap();
    let source = rich_document(dir.path());
    let dest = dir.path().join("out.docx");

    let runs = vec![RunSpec { bold: true, ..RunSpec::plain("Q&A <new> ") }];
    office_docx::append_paragraph(&source, &dest, runs, Some("center")).unwrap();

    assert_only_added(&source, &dest, &["word/document.xml"]);
    let read = office_docx::read(&dest).unwrap();
    assert!(read.markdown.contains("# Quarterly plan"), "{}", read.markdown);
    assert!(read.plain_text.trim_end().ends_with("Q&A <new>"), "{}", read.plain_text);
}

#[test]
fn insert_table_preserves_everything() {
    let dir = tempfile::tempdir().unwrap();
    let source = rich_document(dir.path());
    let dest = dir.path().join("out.docx");

    let rows = vec![vec!["Region".into(), "Sales".into()], vec!["North".into(), "R&D".into()]];
    office_docx::insert_table(&source, &dest, rows).unwrap();

    assert_only_added(&source, &dest, &["word/document.xml"]);
    let text = office_docx::read(&dest).unwrap().plain_text;
    assert!(text.contains("Region") && text.contains("R&D"), "{text}");
}

#[test]
fn insert_image_preserves_everything() {
    let dir = tempfile::tempdir().unwrap();
    let source = rich_document(dir.path());
    let (first, second) = (dir.path().join("one.docx"), dir.path().join("two.docx"));
    let png = std::fs::read(fixture("tiny_red.png")).unwrap();

    let touched = ["word/document.xml", "word/_rels/document.xml.rels", "[Content_Types].xml"];
    use office_oxide::ir::ImageFormat::Png;
    office_docx::insert_image(&source, &first, png.clone(), Png, Some("A \"red\" dot".into()))
        .unwrap();
    assert_only_added(&source, &first, &touched);

    // A second image must not displace the first.
    office_docx::insert_image(&first, &second, png.clone(), Png, None).unwrap();
    assert_only_added(&first, &second, &touched);
    let images = parts(&second).into_iter().filter(|(n, d)| n.starts_with("word/media/") && *d == png);
    assert_eq!(images.count(), 2);
}

/// If some paragraphs have ids and others don't, Word may renumber them all,
/// which breaks comment threads and anything else that refers to them.
#[test]
fn added_paragraphs_get_unique_ids_when_the_document_uses_them() {
    let dir = tempfile::tempdir().unwrap();
    let source = altered_document(dir.path(), |xml| {
        // The highest valid id is taken, so the next one can't be max + 1.
        xml.replacen("<w:p>", r#"<w:p w14:paraId="7FFFFFFF">"#, 1).replacen(
            "<w:p>",
            r#"<w:p w14:paraId="00000001">"#,
            1,
        )
    });
    let dest = dir.path().join("out.docx");
    let rows = vec![vec!["a".into(), "b".into()], vec!["c".into(), String::new()]];
    office_docx::insert_table(&source, &dest, rows).unwrap();

    let document = String::from_utf8(parts(&dest)["word/document.xml"].clone()).unwrap();
    let table = &document[document.find("<w:tbl>").unwrap()..];
    let mut ids: Vec<u32> = document
        .split(r#"w14:paraId=""#)
        .skip(1)
        .map(|rest| u32::from_str_radix(&rest[..8], 16).unwrap())
        .collect();
    // Two existing ids, then two rows and four cell paragraphs.
    assert_eq!(ids.len(), 2 + 2 + 4, "{table}");
    assert!(ids.iter().all(|id| (1..0x8000_0000).contains(id)), "{ids:x?}");
    ids.sort();
    ids.dedup();
    assert_eq!(ids.len(), 8, "ids are not unique: {ids:x?}");
}

#[test]
fn image_ids_do_not_clash_with_headers() {
    let dir = tempfile::tempdir().unwrap();
    let png = std::fs::read(fixture("tiny_red.png")).unwrap();
    let rich = rich_document(dir.path());
    let (source, dest) = (dir.path().join("in.docx"), dir.path().join("out.docx"));

    let mut package = office_core::package::Package::open(&rich).unwrap();
    let header = r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="Logo"/></wp:inline></w:drawing></w:r></w:p></w:hdr>"#;
    let kind = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
    package.add("word/header1.xml", kind, header).unwrap();
    package.relate("word/document.xml", "header", "word/header1.xml").unwrap();
    package.save_new(&source).unwrap();

    use office_oxide::ir::ImageFormat::Png;
    office_docx::insert_image(&source, &dest, png, Png, None).unwrap();
    let document = String::from_utf8(parts(&dest)["word/document.xml"].clone()).unwrap();
    assert!(document.contains(r#"<wp:docPr id="2""#), "{document}");
}
