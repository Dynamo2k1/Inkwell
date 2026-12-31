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

/// Files from other programs often declare only the prefixes they use.
#[test]
fn additions_declare_prefixes_the_document_lacks() {
    let dir = tempfile::tempdir().unwrap();
    let drop_prefix = |xml: String| {
        let from = xml.find(" xmlns:wp=").unwrap();
        let end = from + 11 + xml[from + 11..].find('"').unwrap() + 1;
        format!("{}{}", &xml[..from], &xml[end..])
    };
    let source = altered_document(dir.path(), drop_prefix);
    let png = std::fs::read(fixture("tiny_red.png")).unwrap();
    let [text, table, second_table, image] =
        ["text", "table", "second", "image"].map(|name| dir.path().join(format!("{name}.docx")));
    let rows = vec![vec!["Region".into(), "Sales".into()]];
    office_docx::append_paragraph(&source, &text, vec![RunSpec::plain("<w:p>")], None).unwrap();
    office_docx::insert_table(&text, &table, rows.clone()).unwrap();
    office_docx::insert_table(&table, &second_table, rows).unwrap();
    office_docx::insert_image(&second_table, &image, png, office_oxide::ir::ImageFormat::Png, None)
        .unwrap();

    for path in [&text, &table, &second_table, &image] {
        let document = String::from_utf8(parts(path)["word/document.xml"].clone()).unwrap();
        office_core::xml::Tree::parse(&document).unwrap();
    }
    let text = office_docx::read(&image).unwrap().plain_text;
    assert!(text.contains("<w:p>") && text.contains("Region"), "{text}");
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

/// Replaces "old text" in a document whose body starts with `paragraphs`.
fn replaced(paragraphs: &str, with: &str) -> (office_docx::ReplaceReport, String) {
    let dir = tempfile::tempdir().unwrap();
    let path = altered_document(dir.path(), |xml| {
        xml.replace("<w:body>", &format!("<w:body>{paragraphs}<!--end-->"))
    });
    let report = office_docx::replace_text(&path, "old text", with).unwrap();
    let document = String::from_utf8(parts(&path)["word/document.xml"].clone()).unwrap();
    let start = document.find("<w:body>").unwrap() + "<w:body>".len();
    (report, document[start..document.find("<!--end-->").unwrap()].to_string())
}

const T: &str = r#"<w:t xml:space="preserve">"#;

#[test]
fn replaces_text_split_across_runs_and_keeps_formatting() {
    let paragraph = "<w:p><w:r><w:t>An o</w:t></w:r><w:proofErr/><w:r><w:rPr><w:b/></w:rPr>\
        <w:t>ld te</w:t></w:r><w:r><w:t>xt &amp; old text.</w:t></w:r></w:p>";
    let (report, body) = replaced(paragraph, "<new>");
    assert_eq!(report, office_docx::ReplaceReport { replacements: 2, skipped: 0 });
    let expected = format!(
        "<w:p><w:r>{T}An &lt;new&gt;</w:t></w:r><w:proofErr/><w:r><w:rPr><w:b/></w:rPr></w:r>\
         <w:r>{T} &amp; &lt;new&gt;.</w:t></w:r></w:p>"
    );
    assert_eq!(body, expected);
}

#[test]
fn line_breaks_and_tabs_in_a_replacement_become_word_ones() {
    let (_, body) = replaced("<w:p><w:r><w:t>old text!</w:t></w:r></w:p>", "a\tb\nc");
    let expected = format!(
        "<w:p><w:r>{T}a</w:t><w:tab/>{T}b</w:t><w:br/>{T}c!</w:t></w:r></w:p>"
    );
    assert_eq!(body, expected);
}

/// Text that crosses a link or a tracked change has no single place to put
/// the replacement, so it is counted for the caller instead of ignored.
#[test]
fn matches_that_cannot_be_replaced_safely_are_counted() {
    for paragraph in [
        r#"<w:p><w:r><w:t>old </w:t></w:r><w:hyperlink w:anchor="x"><w:r><w:t>text</w:t></w:r></w:hyperlink></w:p>"#,
        r#"<w:p><w:r><w:t>old </w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t>text</w:t></w:r></w:ins></w:p>"#,
        r#"<w:p><w:r><w:t>old </w:t><w:footnoteReference w:id="2"/><w:t>text</w:t></w:r></w:p>"#,
        r#"<w:sdt><w:sdtPr><w:dataBinding w:xpath="/a" w:storeItemID="{0}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>old text</w:t></w:r></w:p></w:sdtContent></w:sdt>"#,
    ] {
        let (report, body) = replaced(paragraph, "new");
        assert_eq!(report, office_docx::ReplaceReport { replacements: 0, skipped: 1 }, "{paragraph}");
        assert_eq!(body, paragraph);
    }
}

#[test]
fn text_inside_one_link_or_text_box_is_replaced_and_deleted_text_is_not() {
    let link = r#"<w:p><w:hyperlink w:anchor="x"><w:r><w:t>old text</w:t></w:r></w:hyperlink><w:del w:id="1" w:author="A"><w:r><w:delText>old text</w:delText></w:r></w:del></w:p>"#;
    let (report, body) = replaced(link, "new");
    assert_eq!((report.replacements, report.skipped), (1, 0));
    assert!(body.contains(&format!("{T}new</w:t>")) && body.contains("<w:delText>old text<"), "{body}");

    // Word stores a text box twice; both copies change, but it is one match.
    let text_box = "<w:txbxContent><w:p><w:r><w:t>old text</w:t></w:r></w:p></w:txbxContent>";
    let text_box = format!(
        r#"<w:p><w:r><w:t>old </w:t></w:r><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">{text_box}</mc:Choice><mc:Fallback>{text_box}</mc:Fallback></mc:AlternateContent></w:r></w:p>"#
    );
    let (report, body) = replaced(&text_box, "new");
    assert_eq!((report.replacements, report.skipped), (1, 0), "{body}");
    assert_eq!(body.matches("new</w:t>").count(), 2, "{body}");
}

#[test]
fn replacing_text_changes_only_the_parts_that_contain_it() {
    let dir = tempfile::tempdir().unwrap();
    let (rich, path) = (rich_document(dir.path()), dir.path().join("with_header.docx"));
    let mut package = office_core::package::Package::open(&rich).unwrap();
    let kind = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
    let header = |text: &str| {
        format!(r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:hdr>"#)
    };
    for (name, text) in [("word/header1.xml", "old text"), ("word/header2.xml", "other")] {
        package.add(name, kind, header(text)).unwrap();
        package.relate("word/document.xml", "header", name).unwrap();
        // The same header can serve several sections.
        package.relate("word/document.xml", "header", name).unwrap();
    }
    package.save_new(&path).unwrap();

    let before = parts(&path);
    let report = office_docx::replace_text(&path, "old text", "new").unwrap();
    assert_eq!((report.replacements, report.skipped), (1, 0));
    let after = parts(&path);
    let changed: Vec<_> = before.keys().filter(|name| before.get(*name) != after.get(*name)).collect();
    assert_eq!(changed, ["word/header1.xml"]);
    assert_eq!(before.len(), after.len());

    // Nothing to replace: the file isn't even rewritten.
    let before = std::fs::read(&path).unwrap();
    assert_eq!(office_docx::replace_text(&path, "not there", "x").unwrap().replacements, 0);
    assert!(std::fs::read(&path).unwrap() == before);
    assert!(office_docx::replace_text(&path, "", "x").is_err());
}

/// Not something Word writes, but a hostile file could contain it.
#[test]
fn text_elements_nested_in_each_other_are_left_alone() {
    let nested = "<w:p><w:r><w:t>old text<w:r><w:t>old text</w:t></w:r></w:t></w:r></w:p>";
    let (report, body) = replaced(nested, "new");
    assert_eq!((report.replacements, report.skipped), (1, 1));
    assert_eq!(body, nested.replace("<w:t>old text</w:t>", &format!("{T}new</w:t>")));
}
