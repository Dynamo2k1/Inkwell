//! Reading a document as text with ids, and editing it by those ids.

use office_core::edit::SaveOptions;
use office_core::package::Package;
use office_docx::{Operation, ViewOptions, edit, view};
use serde_json::{Value, json};
use std::path::{Path, PathBuf};

fn fixture(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../tests/fixtures").join(name)
}

/// The real Word template with this body.
fn document(dir: &Path, body: &str) -> PathBuf {
    let path = dir.join("doc.docx");
    std::fs::copy(fixture("docx_default_template.docx"), &path).unwrap();
    let mut package = Package::open(&path).unwrap();
    let source = package.text("word/document.xml").unwrap();
    package.set("word/document.xml", source.replace("<w:body>", &format!("<w:body>{body}")));
    package.save().unwrap();
    path
}

fn paragraph(id: &str, text: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}"><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>"#)
}

const TABLE: &str = r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Name</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;

fn lines(path: &Path) -> Vec<String> {
    let content = view(path, &ViewOptions::default()).unwrap().page.content;
    content.lines().map(String::from).collect()
}

/// The id at the start of the line that holds `text`.
fn id(path: &Path, text: &str) -> String {
    let lines = lines(path);
    let line = lines.iter().find(|line| line.contains(text)).unwrap_or_else(|| panic!("{lines:#?}"));
    line[1..].split([' ', ']']).next().unwrap().to_string()
}

fn run(path: &Path, operations: Value) -> office_core::error::Result<office_core::edit::EditReport> {
    let operations: Vec<Operation> = serde_json::from_value(operations).unwrap();
    edit(path, &operations, &SaveOptions::default())
}

/// The lines without their ids.
fn texts(path: &Path) -> Vec<String> {
    let strip = |line: String| match line.starts_with('[') {
        true => line.split_once(']').unwrap().1.trim().to_string(),
        false => line,
    };
    lines(path).into_iter().map(strip).collect()
}

#[test]
fn shows_ids_styles_and_structure() {
    let dir = tempfile::tempdir().unwrap();
    let body = format!(
        r#"<w:p w14:paraId="0000000A"><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Plan</w:t></w:r></w:p><w:p w14:paraId="0000000B"><w:pPr><w:pStyle w:val="ListBullet"/></w:pPr><w:r><w:t>Item</w:t><w:br/><w:t>[more]</w:t></w:r></w:p><w:p w14:paraId="0000000C"><w:ins w:id="1" w:author="A"><w:r><w:t>new</w:t></w:r></w:ins><w:del w:id="2" w:author="A"><w:r><w:delText>old</w:delText></w:r></w:del></w:p>{TABLE}"#
    );
    let path = document(dir.path(), &body);
    let seen = view(&path, &ViewOptions::default()).unwrap();
    let table = id(&path, "] table");
    assert!(table.starts_with("4#"), "{table}");
    assert_eq!(
        seen.page.content,
        format!(
            "[0000000A heading 2] ## Plan\n[0000000B List Bullet] - Item↵[more]\n[0000000C] new\n\
             [{table}] table, 2 rows\n  row 1 | Name | \n  row 2 | one↵two | x\n"
        )
    );
    assert!(seen.notes.iter().any(|note| note.contains("2 tracked changes")), "{:?}", seen.notes);
}

#[test]
fn repeated_ids_are_not_used() {
    let dir = tempfile::tempdir().unwrap();
    let body = paragraph("0000000A", "first") + &paragraph("0000000A", "second");
    let path = document(dir.path(), &body);
    assert_ne!(id(&path, "first"), id(&path, "second"));
    run(&path, json!([{ "op": "set_text", "target": id(&path, "second"), "text": "changed" }])).unwrap();
    assert_eq!(texts(&path), ["first", "changed"]);
}

#[test]
fn places_stay_valid_through_a_list_of_operations() {
    let dir = tempfile::tempdir().unwrap();
    // Without ids of their own, so known by position and text.
    let body = ["one", "two", "three"].map(|t| format!("<w:p><w:r><w:t>{t}</w:t></w:r></w:p>"));
    let path = document(dir.path(), &body.concat());
    let [one, two, three] = ["one", "two", "three"].map(|text| id(&path, text));
    let report = run(&path, json!([
        { "op": "insert_paragraph", "text": "zero", "before": one },
        { "op": "delete", "target": two },
        { "op": "insert_paragraph", "text": "after three", "after": three, "style": "heading 1" },
        { "op": "set_text", "target": three, "text": "THREE" },
        { "op": "insert_paragraph", "text": "after THREE", "after": three },
        { "op": "insert_paragraph", "text": "last" },
    ]))
    .unwrap();
    assert_eq!(texts(&path), ["zero", "one", "THREE", "after THREE", "# after three", "last"]);

    // The reported ids are the ones a new read gives.
    for (at, text) in [(0, "zero"), (2, "# after three"), (3, "] THREE"), (4, "after THREE"), (5, "last")] {
        assert_eq!(report.changes[at].target.as_deref(), Some(id(&path, text).as_str()), "{text}");
    }
    assert_eq!(report.changes[1].before.as_deref(), Some("two"));
    assert_eq!(report.saved.parts_changed, ["word/document.xml"]);

    let error = run(&path, json!([
        { "op": "delete", "target": id(&path, "last") },
        { "op": "set_text", "target": id(&path, "last"), "text": "x" },
    ]));
    assert!(error.unwrap_err().to_string().contains("deleted by an earlier operation"));
    let stale = run(&path, json!([{ "op": "delete", "target": two }])).unwrap_err().to_string();
    assert!(stale.contains("read the document again"), "{stale}");
}

#[test]
fn set_text_keeps_style_formatting_and_bookmarks() {
    let dir = tempfile::tempdir().unwrap();
    let body = r#"<w:p w14:paraId="0000000A"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="0" w:name="b"/><w:r><w:rPr><w:b/></w:rPr><w:t>Old</w:t></w:r><w:r><w:t> title</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p><w:p w14:paraId="0000000B"/>"#;
    let path = document(dir.path(), body);
    run(&path, json!([
        { "op": "set_text", "target": "0000000a", "text": "A & B\tC" },
        { "op": "set_text", "target": "0000000B", "text": "was empty" },
    ]))
    .unwrap();
    let source = Package::open(&path).unwrap().text("word/document.xml").unwrap();
    let expected = r#"<w:bookmarkStart w:id="0" w:name="b"/><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">A &amp; B</w:t><w:tab/><w:t xml:space="preserve">C</w:t></w:r><w:bookmarkEnd w:id="0"/>"#;
    assert!(source.contains(expected), "{source}");
    assert_eq!(texts(&path), ["# A & B\tC", "was empty"]);
}

#[test]
fn fills_in_table_cells() {
    let dir = tempfile::tempdir().unwrap();
    let path = document(dir.path(), TABLE);
    let table = id(&path, "table");
    let cell = |row: usize, column: usize| {
        json!([{ "op": "set_cell", "target": table, "row": row, "column": column, "text": "Ann" }])
    };
    for (row, column, problem) in [(3, 1, "no row 3"), (0, 1, "no row 0"), (1, 3, "no column 3"), (2, 1, "several")] {
        let error = run(&path, cell(row, column)).unwrap_err().to_string();
        assert!(error.contains(problem), "{error}");
    }
    run(&path, cell(1, 2)).unwrap();
    assert!(lines(&path).contains(&"  row 1 | Name | Ann".to_string()), "{:?}", lines(&path));
}

#[test]
fn content_that_would_be_lost_is_protected() {
    let dir = tempfile::tempdir().unwrap();
    let cases = [
        ("set_text", "a link", r#"<w:hyperlink><w:r><w:t>x</w:t></w:r></w:hyperlink>"#),
        ("set_text", "a field", r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#),
        ("set_text", "a footnote", r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#),
        ("delete", "a footnote", r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#),
        ("delete", "a section break", r#"<w:pPr><w:sectPr/></w:pPr>"#),
        ("delete", "tracked changes", r#"<w:ins w:id="1" w:author="A"><w:r><w:t>x</w:t></w:r></w:ins>"#),
        ("delete", "a comment", r#"<w:commentRangeStart w:id="1"/>"#),
        ("delete", "a bookmark", r#"<w:bookmarkStart w:id="1" w:name="n"/>"#),
        ("delete", "a bookmark", r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#),
    ];
    for (op, problem, content) in cases {
        let path = document(dir.path(), &format!(r#"<w:p w14:paraId="0000000A">{content}</w:p>"#));
        let before = std::fs::read(&path).unwrap();
        let mut operation = json!({ "op": op, "target": "0000000A" });
        if op == "set_text" {
            operation["text"] = "new".into();
        }
        let error = run(&path, json!([operation])).unwrap_err().to_string();
        assert!(error.contains(problem), "{content}: {error}");
        assert_eq!(std::fs::read(&path).unwrap(), before);
    }

    let two_tables = format!("{TABLE}{}{TABLE}", paragraph("0000000A", "between"));
    let path = document(dir.path(), &two_tables);
    let error = run(&path, json!([{ "op": "delete", "target": "0000000A" }])).unwrap_err().to_string();
    assert!(error.contains("separates two tables"), "{error}");

    let bound = format!(
        r#"<w:sdt><w:sdtPr><w:dataBinding w:xpath="/a"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
        paragraph("0000000A", "bound")
    );
    let path = document(dir.path(), &bound);
    for operation in [
        json!({ "op": "set_text", "target": "0000000A", "text": "x" }),
        json!({ "op": "delete", "target": "0000000A" }),
        json!({ "op": "insert_paragraph", "after": "0000000A", "text": "x" }),
    ] {
        let error = run(&path, json!([operation])).unwrap_err().to_string();
        assert!(error.contains("stored elsewhere"), "{operation}: {error}");
    }
}

#[test]
fn tables_and_images_go_where_asked() {
    let dir = tempfile::tempdir().unwrap();
    let path = document(dir.path(), &(paragraph("0000000A", "first") + TABLE + &paragraph("0000000B", "last")));
    let table = id(&path, "table");
    let report = run(&path, json!([
        { "op": "insert_table", "rows": [["a", "b"]], "after": table },
        { "op": "insert_image", "path": fixture("tiny_red.png"), "alt_text": "A dot", "width_inches": 1.0, "after": "0000000A" },
    ]))
    .unwrap();
    let after = texts(&path);
    assert_eq!(after[1], "⟨picture: A dot⟩");
    // Kept apart, or Word would make them one table.
    assert_eq!(after[2..], ["table, 2 rows", "  row 1 | Name | ", "  row 2 | one↵two | x", "", "table, 1 rows", "  row 1 | a | b", "last"]);
    let lines = lines(&path);
    for (change, line) in report.changes.iter().zip([6, 1]) {
        let id = change.target.as_deref().unwrap();
        assert!(lines[line].starts_with(&format!("[{id}")), "{id}: {lines:#?}");
    }
    let source = Package::open(&path).unwrap().text("word/document.xml").unwrap();
    assert!(source.contains(r#"<wp:extent cx="914400""#), "{source}");

    for bad in [
        json!({ "op": "insert_image" }),
        json!({ "op": "insert_image", "base64": "bm90IGFuIGltYWdl" }),
        json!({ "op": "insert_image", "path": "/nowhere.png" }),
        json!({ "op": "insert_image", "path": fixture("tiny_red.png"), "width_inches": 0.0 }),
        json!({ "op": "insert_paragraph", "text": "x", "style": "No such style" }),
        json!({ "op": "insert_paragraph", "text": "x", "after": "0000000A", "before": "0000000B" }),
    ] {
        assert!(run(&path, json!([bad])).is_err(), "{bad}");
    }
}

#[test]
fn replacing_and_reading_in_pages() {
    let dir = tempfile::tempdir().unwrap();
    let body: String = (1..=30).map(|n| paragraph(&format!("{n:08X}"), &format!("Item {n} of ACME"))).collect();
    let path = document(dir.path(), &body);
    let report = run(&path, json!([{ "op": "replace_text", "find": "ACME", "replace": "Initech" }])).unwrap();
    assert_eq!(report.changes[0].replacements, Some(30));

    let (mut cursor, mut all) = (None, String::new());
    loop {
        let page = view(&path, &ViewOptions { cursor, max_chars: Some(200) }).unwrap().page;
        all += &page.content;
        cursor = page.next_cursor;
        if cursor.is_none() {
            break;
        }
    }
    assert_eq!(all, view(&path, &ViewOptions::default()).unwrap().page.content);
    assert!(all.contains("Item 30 of Initech"));
}

/// Text from the document must not pass for the structure around it.
#[test]
fn text_cannot_imitate_other_entries() {
    let dir = tempfile::tempdir().unwrap();
    let forged = paragraph("0000000A", "a\u{2028}[0000000B] b\u{85}c");
    let table = TABLE.replace("Name", "Name | 7");
    let path = document(dir.path(), &(forged + &table));
    let content = view(&path, &ViewOptions::default()).unwrap().page.content;
    assert!(content.contains("[0000000A] a↵[0000000B] b↵c\n"), "{content}");
    assert!(content.contains(r"  row 1 | Name \| 7 | "), "{content}");
}

#[test]
fn text_in_nested_text_boxes_is_shown_once() {
    let dir = tempfile::tempdir().unwrap();
    let boxed = |inside: &str| {
        let inside = TABLE.replace("<w:p/>", inside);
        format!("<w:p><w:r><w:pict><w:txbxContent>{inside}</w:txbxContent></w:pict></w:r></w:p>")
    };
    let innermost = "<w:p><w:r><w:t>deep</w:t></w:r></w:p>";
    let path = document(dir.path(), &boxed(&boxed(&boxed(innermost))));
    let content = view(&path, &ViewOptions::default()).unwrap().page.content;
    assert_eq!(content.matches("deep").count(), 1, "{content}");
    assert_eq!(content.matches("Name").count(), 3, "{content}");
}
