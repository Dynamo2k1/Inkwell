//! Reading a deck as text with ids, and editing it by those ids.

use office_core::edit::{EditReport, SaveOptions};
use office_core::package::Package;
use office_pptx::{Operation, ViewOptions, edit, view};
use serde_json::{Value, json};
use std::path::{Path, PathBuf};

fn fixture(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../tests/fixtures").join(name)
}

const SLIDE: &str = "ppt/slides/slide1.xml";

/// The real sample deck, with more shapes on its only slide.
fn deck(dir: &Path, shapes: &str) -> PathBuf {
    let path = dir.join("deck.pptx");
    std::fs::copy(fixture("pptx_h2non_sample.pptx"), &path).unwrap();
    let mut package = Package::open(&path).unwrap();
    let source = package.text(SLIDE).unwrap();
    package.set(SLIDE, source.replace("</p:spTree>", &format!("{shapes}</p:spTree>")));
    package.save().unwrap();
    path
}

fn shape(id: u32, paragraphs: &str) -> String {
    format!(r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="x"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/>{paragraphs}</p:txBody></p:sp>"#)
}

fn content(path: &Path) -> String {
    view(path, &ViewOptions::default()).unwrap().page.content
}

fn run(path: &Path, operations: Value) -> office_core::error::Result<EditReport> {
    let operations: Vec<Operation> = serde_json::from_value(operations).unwrap();
    edit(path, &operations, &SaveOptions::default())
}

fn part(path: &Path, name: &str) -> String {
    Package::open(path).unwrap().text(name).unwrap()
}

#[test]
fn shows_slides_shapes_tables_and_notes() {
    let dir = tempfile::tempdir().unwrap();
    let group = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="g"/></p:nvGrpSpPr>{}</p:grpSp><p:pic><p:nvPicPr><p:cNvPr id="11" name="p" descr="A cat"/></p:nvPicPr></p:pic>"#,
        shape(10, "<a:p><a:r><a:t>one</a:t></a:r></a:p><a:p><a:r><a:t>two</a:t></a:r></a:p>")
    );
    let path = deck(dir.path(), &group);
    run(&path, json!([
        { "op": "insert_table", "slide": 256, "rows": [["Name", "a | b"], ["x"]] },
        { "op": "set_notes", "slide": 256, "text": "Say hello" },
    ]))
    .unwrap();
    let source = part(&path, SLIDE).replace("<p:sld ", r#"<p:sld show="0" "#);
    let mut package = Package::open(&path).unwrap();
    package.set(SLIDE, source);
    package.save().unwrap();

    let text = content(&path);
    let (first, rest) = text.split_once('\n').unwrap();
    assert!(first.starts_with("slide 1 [id 256] layout \"") && first.ends_with("(hidden)"), "{first}");
    assert_eq!(
        rest,
        "  [2 title] hello\n  [3 subtitle] world\n  [10 shape] one↵two\n  [11 picture] A cat\n\
         \x20 [12 table, 2 rows]\n    row 1 | Name | a \\| b\n    row 2 | x | \n  notes: Say hello\n"
    );
}

#[test]
fn builds_slides_in_one_edit() {
    let dir = tempfile::tempdir().unwrap();
    let path = deck(dir.path(), "");
    let report = run(&path, json!([
        { "op": "add_slide", "title": "Last" },
        { "op": "add_slide", "title": "Second", "bullets": ["a", "b"], "notes": "n", "after": 256 },
        { "op": "add_slide", "title": "Third", "after": 258 },
        { "op": "insert_image", "path": fixture("tiny_red.png"), "alt_text": "A \"dot\"", "x_inches": 1, "y_inches": 2, "width_inches": 3 },
        { "op": "insert_table", "rows": [["q"]] },
        { "op": "set_notes", "text": "third notes" },
    ]))
    .unwrap();
    let text = content(&path);
    let order: Vec<&str> = text.lines().filter(|l| l.contains(" title]")).collect();
    assert_eq!(order, ["  [2 title] hello", "  [2 title] Second", "  [2 title] Third", "  [2 title] Last"]);
    assert!(text.contains("  [3 content] a↵b\n  notes: n"), "{text}");
    assert!(text.contains("[2 title] Third\n  [3 picture] A \"dot\"\n  [4 table, 1 rows]\n    row 1 | q\n  notes: third notes"), "{text}");
    let targets: Vec<_> = report.changes.iter().map(|c| c.target.as_deref().unwrap()).collect();
    assert_eq!(targets, ["slide 257", "slide 258", "slide 259", "slide 259, shape 3", "slide 259, shape 4", "slide 259"]);
    assert!(report.notes.is_empty(), "{:?}", report.notes);

    let third = part(&path, "ppt/slides/slide4.xml");
    assert!(third.contains(r#"<a:off x="914400" y="1828800"/><a:ext cx="2743200""#), "{third}");
}

#[test]
fn set_text_keeps_the_formatting_of_each_paragraph() {
    let dir = tempfile::tempdir().unwrap();
    let body = r#"<a:p><a:pPr algn="ctr"/><a:r><a:rPr b="1"/><a:t>Head</a:t></a:r><a:r><a:t> x</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:endParaRPr i="1"><a:noFill/></a:endParaRPr></a:p>"#;
    let path = deck(dir.path(), &shape(7, body));
    let text = "New & <b>\nitem\n\nlast";
    let report = run(&path, json!([{ "op": "set_text", "slide": 256, "shape": 7, "text": text }])).unwrap();
    assert_eq!(report.changes[0].before.as_deref(), Some("Head x\n"));
    let look = r#"<a:rPr i="1"><a:noFill/></a:rPr>"#;
    let expected = format!(
        r#"<a:bodyPr/><a:p><a:pPr algn="ctr"/><a:r><a:rPr b="1"/><a:t>New &amp; &lt;b&gt;</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:r>{look}<a:t>item</a:t></a:r></a:p><a:p><a:pPr lvl="1"/></a:p><a:p><a:pPr lvl="1"/><a:r>{look}<a:t>last</a:t></a:r></a:p></p:txBody>"#
    );
    let slide = part(&path, SLIDE);
    assert!(slide.contains(&expected), "{slide}");
}

#[test]
fn fills_in_table_cells() {
    let dir = tempfile::tempdir().unwrap();
    let path = deck(dir.path(), "");
    run(&path, json!([{ "op": "insert_table", "slide": 256, "rows": [["Name", ""]] }])).unwrap();
    let cell = |row: usize, column: usize| {
        json!([{ "op": "set_cell", "slide": 256, "shape": 4, "row": row, "column": column, "text": "Ann" }])
    };
    run(&path, cell(1, 2)).unwrap();
    assert!(content(&path).contains("row 1 | Name | Ann"));
    for (row, column, problem) in [(0, 1, "no row 0"), (2, 1, "no row 2"), (1, 3, "no column 3")] {
        let error = run(&path, cell(row, column)).unwrap_err().to_string();
        assert!(error.contains(problem), "{error}");
    }
    let merged = part(&path, SLIDE).replacen("<a:tc>", r#"<a:tc hMerge="1">"#, 1);
    let mut package = Package::open(&path).unwrap();
    package.set(SLIDE, merged);
    package.save().unwrap();
    assert!(run(&path, cell(1, 1)).unwrap_err().to_string().contains("merged"));
}

#[test]
fn mistakes_are_explained_and_change_nothing() {
    let dir = tempfile::tempdir().unwrap();
    let link = r#"<a:p><a:r><a:rPr><a:hlinkClick/></a:rPr><a:t>x</a:t></a:r></a:p>"#;
    let field = r#"<a:p><a:fld type="slidenum"><a:t>1</a:t></a:fld></a:p>"#;
    let path = deck(dir.path(), &[shape(7, link), shape(8, field), shape(9, ""), shape(9, "")].concat());
    let original = std::fs::read(&path).unwrap();
    for (bad, problem) in [
        (json!({ "op": "set_text", "slide": 1, "shape": 2, "text": "x" }), "not slide numbers"),
        (json!({ "op": "set_text", "slide": 256, "shape": 99, "text": "x" }), "no shape"),
        (json!({ "op": "set_text", "slide": 256, "shape": 9, "text": "x" }), "several"),
        (json!({ "op": "set_text", "slide": 256, "shape": 7, "text": "x" }), "a link"),
        (json!({ "op": "set_text", "slide": 256, "shape": 8, "text": "x" }), "a field"),
        (json!({ "op": "set_cell", "slide": 256, "shape": 2, "row": 1, "column": 1, "text": "x" }), "not a table"),
        (json!({ "op": "set_notes", "text": "x" }), "add_slide first"),
        (json!({ "op": "add_slide", "layout": "Nope" }), "the deck has \""),
        (json!({ "op": "add_slide", "after": 9 }), "no slide"),
        (json!({ "op": "insert_image", "slide": 256 }), "either"),
        (json!({ "op": "insert_image", "slide": 256, "path": fixture("tiny_red.png"), "x_inches": -1 }), "x_inches"),
        (json!({ "op": "insert_table", "slide": 256, "rows": [] }), "no cells"),
        (json!({ "op": "replace_text", "find": "", "replace": "x" }), "empty"),
    ] {
        let error = run(&path, json!([{ "op": "set_notes", "slide": 256, "text": "n" }, bad]));
        let error = error.unwrap_err().to_string();
        assert!(error.starts_with("operation 2") && error.contains(problem), "{bad}: {error}");
        assert_eq!(std::fs::read(&path).unwrap(), original);
    }
}

#[test]
fn content_past_the_edge_is_pointed_out() {
    let dir = tempfile::tempdir().unwrap();
    let path = deck(dir.path(), "");
    let report = run(&path, json!([
        { "op": "insert_table", "slide": 256, "rows": [["a"]], "x_inches": 10, "width_inches": 5 },
        { "op": "insert_image", "slide": 256, "path": fixture("tiny_red.png") },
    ]))
    .unwrap();
    assert_eq!(report.notes.len(), 1, "{:?}", report.notes);
    assert!(report.notes[0].contains("13.33 by 7.5"), "{:?}", report.notes);
}

/// A small deck can list one large slide any number of times.
#[test]
fn a_slide_listed_many_times_is_read_once() {
    let dir = tempfile::tempdir().unwrap();
    let path = deck(dir.path(), "");
    let mut package = Package::open(&path).unwrap();
    let entry = r#"<p:sldId id="256" r:id="rId2"/>"#;
    let source = package.text("ppt/presentation.xml").unwrap();
    package.set("ppt/presentation.xml", source.replace(entry, &entry.repeat(5_000)));
    package.set(SLIDE, part(&path, SLIDE).replace("hello", &"h".repeat(5_000)));
    package.save().unwrap();
    let page = view(&path, &ViewOptions { max_chars: Some(200_000), cursor: None }).unwrap().page;
    assert_eq!(page.content.matches("hhh").count(), 5_000 / 3);
    assert!(page.content.contains("slide 2 [id 256]: the same as slide 1"));
}

#[test]
fn reads_in_pages() {
    let dir = tempfile::tempdir().unwrap();
    let path = deck(dir.path(), "");
    let slides: Vec<Value> = (0..20).map(|n| json!({ "op": "add_slide", "title": format!("T{n}") })).collect();
    run(&path, Value::from(slides)).unwrap();
    let (mut cursor, mut all, mut pages) = (None, String::new(), 0);
    loop {
        let page = view(&path, &ViewOptions { cursor, max_chars: Some(300) }).unwrap().page;
        assert_eq!(page.total, 21);
        all += &page.content;
        pages += 1;
        cursor = page.next_cursor;
        if cursor.is_none() {
            break;
        }
    }
    assert!(pages > 3);
    assert_eq!(all, content(&path));
}
