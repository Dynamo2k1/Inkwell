//! Structural edits must add to a deck without disturbing anything already
//! in it: every original part survives, and every part the edit had no
//! reason to touch is byte-for-byte identical.

use office_pptx::SlideSpec;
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

/// Parts that change whenever a slide is added.
const SLIDE_LIST: &[&str] =
    &["ppt/presentation.xml", "ppt/_rels/presentation.xml.rels", "[Content_Types].xml"];

fn assert_untouched(before: &Path, after: &Path, touched: &[&str]) {
    let (before, after) = (parts(before), parts(after));
    for (name, data) in &before {
        let now = after.get(name).unwrap_or_else(|| panic!("{name} was dropped"));
        if !touched.contains(&name.as_str()) {
            assert!(now == data, "{name} changed but had no reason to");
        }
    }
}

fn text(xml: &[u8]) -> String {
    String::from_utf8(xml.to_vec()).unwrap()
}

#[test]
fn add_slide_preserves_deck_and_uses_its_layout() {
    let dir = tempfile::tempdir().unwrap();
    let source = fixture("pptx_h2non_sample.pptx");
    let dest = dir.path().join("out.pptx");

    let spec = SlideSpec {
        title: Some("Q&A".into()),
        bullets: vec!["One".into(), "Two".into()],
        notes: None,
    };
    office_pptx::add_slide(&source, &dest, spec).unwrap();

    assert_untouched(&source, &dest, SLIDE_LIST);
    let after = parts(&dest);
    // "Title and Content" is slideLayout2 in this deck; its placeholders
    // supply the position, font and bullet style.
    assert!(text(&after["ppt/slides/_rels/slide2.xml.rels"]).contains("slideLayout2.xml"));
    let slide = text(&after["ppt/slides/slide2.xml"]);
    assert!(slide.contains(r#"<p:ph type="title"/>"#) && slide.contains(r#"<p:ph idx="1"/>"#), "{slide}");
    let read = office_pptx::read(&dest).unwrap();
    assert_eq!(read.ir.sections.len(), 2);
    for expected in ["hello", "world", "Q&A", "One", "Two"] {
        assert!(read.plain_text.contains(expected), "{expected} missing: {}", read.plain_text);
    }
}

#[test]
fn images_and_tables_preserve_earlier_slides() {
    let dir = tempfile::tempdir().unwrap();
    let source = fixture("pptx_h2non_sample.pptx");
    let (first, second, third) =
        (dir.path().join("1.pptx"), dir.path().join("2.pptx"), dir.path().join("3.pptx"));
    let png = std::fs::read(fixture("tiny_red.png")).unwrap();

    use office_oxide::ir::ImageFormat::Png;
    office_pptx::insert_image(&source, &first, png.clone(), Png, 0, 0, 914_400, 914_400).unwrap();
    assert_untouched(&source, &first, SLIDE_LIST);

    let rows = vec![vec!["Region".into(), "Sales".into()], vec!["North".into(), "R&D".into()]];
    office_pptx::insert_table(&first, &second, rows).unwrap();
    assert_untouched(&first, &second, SLIDE_LIST);

    office_pptx::insert_image(&second, &third, png.clone(), Png, 0, 0, 914_400, 914_400).unwrap();
    assert_untouched(&second, &third, SLIDE_LIST);

    let images = parts(&third).into_iter().filter(|(n, d)| n.starts_with("ppt/media/") && *d == png);
    assert_eq!(images.count(), 2);
    let read = office_pptx::read(&third).unwrap();
    assert_eq!(read.ir.sections.len(), 4);
    assert!(read.plain_text.contains("hello") && read.plain_text.contains("R&D"));
}

#[test]
fn set_notes_preserves_slides_and_replaces_existing_notes() {
    let dir = tempfile::tempdir().unwrap();
    let source = fixture("pptx_h2non_sample.pptx");
    let (first, second) = (dir.path().join("1.pptx"), dir.path().join("2.pptx"));

    office_pptx::set_notes(&source, &first, 0, "Pause here\nThen Q&A").unwrap();
    let mut touched = SLIDE_LIST.to_vec();
    touched.push("ppt/slides/_rels/slide1.xml.rels");
    assert_untouched(&source, &first, &touched);
    let after = parts(&first);
    assert!(after.contains_key("ppt/notesMasters/notesMaster1.xml"), "notes need a notes master");
    let presentation = text(&after["ppt/presentation.xml"]);
    let position = |tag: &str| presentation.find(tag).unwrap_or_else(|| panic!("no {tag}"));
    assert!(position("<p:sldMasterIdLst") < position("<p:notesMasterIdLst"));
    assert!(position("<p:notesMasterIdLst") < position("<p:sldIdLst"));

    office_pptx::set_notes(&first, &second, 0, "Second version").unwrap();
    assert_untouched(&first, &second, &["ppt/notesSlides/notesSlide1.xml"]);
    let read = office_pptx::read(&second).unwrap().plain_text;
    assert!(read.contains("hello") && read.contains("Second version"), "{read}");
    assert!(!read.contains("Pause here"), "{read}");
}

/// The real deck with some of its parts rewritten.
fn altered_deck(dir: &Path, alter: impl Fn(&str, String) -> String) -> PathBuf {
    let path = dir.join("in.pptx");
    let mut zip = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
    for (name, mut data) in parts(&fixture("pptx_h2non_sample.pptx")) {
        if name.ends_with(".xml") || name.ends_with(".rels") {
            data = alter(&name, text(&data)).into_bytes();
        }
        zip.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
        zip.write_all(&data).unwrap();
    }
    zip.finish().unwrap();
    path
}

/// PowerPoint lists every slide again in a deck divided into sections.
#[test]
fn added_slides_join_the_last_section() {
    let dir = tempfile::tempdir().unwrap();
    let sections = r#"<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="A" id="{0E1D5CB0-0000-4000-8000-000000000001}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst>"#;
    let source = altered_deck(dir.path(), |name, xml| match name {
        "ppt/presentation.xml" => xml.replace("</p:extLst>", sections),
        _ => xml,
    });
    let dest = dir.path().join("out.pptx");

    office_pptx::add_slide(&source, &dest, SlideSpec::default()).unwrap();

    let presentation = text(&parts(&dest)["ppt/presentation.xml"]);
    assert!(presentation.contains(r#"<p14:sldId id="256"/><p14:sldId id="257"/>"#), "{presentation}");
}

/// Repeats list entries far beyond any real deck, with the highest slide id
/// taken so that a free one has to be searched for.
#[test]
fn oversized_lists_are_handled_quickly() {
    const COUNT: u32 = 20_000;
    let dir = tempfile::tempdir().unwrap();
    let source = altered_deck(dir.path(), |name, xml| match name {
        "ppt/presentation.xml" => {
            let slide = |id| format!(r#"<p:sldId id="{id}" r:id="rId2"/>"#);
            let slides: String = (256..256 + COUNT).chain([2_147_483_647]).map(slide).collect();
            xml.replace(&slide(256), &slides)
        }
        "ppt/slideMasters/slideMaster1.xml" => {
            let start = xml.find("<p:sldLayoutId ").unwrap();
            let end = start + xml[start..].find("/>").unwrap() + 2;
            let layouts = xml[start..end].repeat(COUNT as usize);
            format!("{}{layouts}{}", &xml[..start], &xml[start..])
        }
        _ => xml,
    });
    let dest = dir.path().join("out.pptx");

    office_pptx::add_slide(&source, &dest, SlideSpec::default()).unwrap();

    let presentation = text(&parts(&dest)["ppt/presentation.xml"]);
    assert!(presentation.contains(&format!(r#"<p:sldId id="{}" "#, 256 + COUNT)));
}

#[test]
fn replacing_text_changes_only_the_slides_that_contain_it() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("deck.pptx");
    let shape = |id: u32, paragraph: &str| {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/>{paragraph}</p:txBody></p:sp>"#
        )
    };
    let split = shape(90, r#"<a:p><a:r><a:rPr b="1"/><a:t>old</a:t></a:r><a:r><a:t> text &amp; more</a:t></a:r></a:p>"#);
    let crossing = shape(91, r#"<a:p><a:r><a:t>old </a:t></a:r><a:fld id="{0}" type="slidenum"><a:t>text</a:t></a:fld></a:p>"#);
    let first = dir.path().join("first.pptx");
    let notes = SlideSpec { notes: Some("say old text".into()), ..Default::default() };
    office_pptx::add_slide(fixture("pptx_h2non_sample.pptx"), &first, notes).unwrap();
    let mut package = office_core::package::Package::open(&first).unwrap();
    let slide = package.text("ppt/slides/slide1.xml").unwrap();
    package.set("ppt/slides/slide1.xml", slide.replace("</p:spTree>", &format!("{split}{crossing}</p:spTree>")));
    package.save_new(&path).unwrap();

    let before = parts(&path);
    let report = office_pptx::replace_text(&path, "old text", "new\nline").unwrap();
    assert_eq!(report, office_core::text::ReplaceReport { replacements: 2, skipped: 1 });
    let after = parts(&path);
    let changed: Vec<_> = before.keys().filter(|name| before.get(*name) != after.get(*name)).collect();
    assert_eq!(changed, ["ppt/notesSlides/notesSlide1.xml", "ppt/slides/slide1.xml"]);
    assert_eq!(before.len(), after.len());

    // A line break sits between runs in a slide, each with its formatting.
    let slide = text(&after["ppt/slides/slide1.xml"]);
    let bold = r#"<a:rPr b="1"/>"#;
    let expected = format!(
        "<a:p><a:r>{bold}<a:t>new</a:t></a:r><a:br>{bold}</a:br><a:r>{bold}<a:t>line</a:t></a:r><a:r><a:t> &amp; more</a:t></a:r></a:p>"
    );
    assert!(slide.contains(&expected), "{slide}");
    assert!(slide.contains(&crossing), "{slide}");
}

#[test]
fn nested_text_elements_do_not_crash_a_replacement() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("deck.pptx");
    let mut package = office_core::package::Package::open(fixture("pptx_h2non_sample.pptx")).unwrap();
    let slide = package.text("ppt/slides/slide1.xml").unwrap();
    let nested = "<a:p><a:r><a:t>old<a:p><a:r><a:t>old</a:t></a:r></a:p></a:t></a:r></a:p>";
    package.set("ppt/slides/slide1.xml", slide.replacen("</a:p>", &format!("</a:p>{nested}"), 1));
    package.save_new(&path).unwrap();
    let report = office_pptx::replace_text(&path, "old", "new").unwrap();
    assert_eq!((report.replacements, report.skipped), (1, 1));
}

#[test]
fn notes_shared_by_two_slides_are_replaced_once() {
    let dir = tempfile::tempdir().unwrap();
    let [first, second, path] = ["1.pptx", "2.pptx", "deck.pptx"].map(|name| dir.path().join(name));
    let notes = SlideSpec { notes: Some("cat".into()), ..Default::default() };
    office_pptx::add_slide(fixture("pptx_h2non_sample.pptx"), &first, notes).unwrap();
    office_pptx::add_slide(&first, &second, SlideSpec::default()).unwrap();
    let mut package = office_core::package::Package::open(&second).unwrap();
    package.relate("ppt/slides/slide3.xml", "notesSlide", "ppt/notesSlides/notesSlide1.xml").unwrap();
    package.save_new(&path).unwrap();

    let report = office_pptx::replace_text(&path, "cat", "cat cat").unwrap();
    assert_eq!(report.replacements, 1);
    let notes = text(&parts(&path)["ppt/notesSlides/notesSlide1.xml"]);
    assert_eq!(notes.matches("cat").count(), 2, "{notes}");
}

/// A notes page without a text box needs not declare the prefix of the
/// text that is about to be added.
#[test]
fn notes_added_to_an_empty_page_declare_their_prefixes() {
    const P: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
    let dir = tempfile::tempdir().unwrap();
    let [first, bare, dest] = ["1.pptx", "bare.pptx", "out.pptx"].map(|name| dir.path().join(name));
    let spec = SlideSpec { notes: Some("cat".into()), ..Default::default() };
    office_pptx::add_slide(fixture("pptx_h2non_sample.pptx"), &first, spec).unwrap();
    let mut package = office_core::package::Package::open(&first).unwrap();
    let page = format!(r#"<p:notes xmlns:p="{P}"><p:cSld><p:spTree/></p:cSld></p:notes>"#);
    package.set("ppt/notesSlides/notesSlide1.xml", page);
    package.save_new(&bare).unwrap();

    let slides = parts(&bare).keys().filter(|name| name.starts_with("ppt/slides/slide")).count();
    office_pptx::set_notes(&bare, &dest, slides - 1, "dog").unwrap();
    let notes = text(&parts(&dest)["ppt/notesSlides/notesSlide1.xml"]);
    office_core::xml::Tree::parse(&notes).unwrap();
    assert!(notes.contains("dog"), "{notes}");
}
