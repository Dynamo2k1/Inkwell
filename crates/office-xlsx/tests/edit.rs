//! Reading a workbook as text, and editing it with a list of operations.

use office_core::edit::SaveOptions;
use office_xlsx::{Operation, ViewOptions, edit, view};
use serde_json::json;
use std::io::Write;
use std::path::{Path, PathBuf};

const S: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// Style 1 is a date, and `C2:C3` share a formula.
const SALES: &str = r#"<cols><col min="4" max="4" hidden="1"/><col min="5" max="5" style="1"/></cols><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is><t>42</t></is></c><c r="C1" t="s"><v>1</v></c></row><row r="2"><c r="A2" s="1"><v>46387</v></c><c r="B2"><v>12.50</v></c><c r="C2"><f t="shared" ref="C2:C3" si="0">B2*2</f><v>25</v></c></row><row r="3" hidden="1"><c r="B3"><v>3</v></c><c r="C3"><f t="shared" si="0"/></c><c r="D3" t="b"><v>1</v></c><c r="E3" t="e"><v>#N/A</v></c></row></sheetData><mergeCells><mergeCell ref="F1:G2"/></mergeCells>"#;

fn workbook(dir: &Path) -> PathBuf {
    let relationships = |entries: &str| {
        let entries: String = entries
            .split(' ')
            .enumerate()
            .map(|(i, entry)| {
                let (kind, target) = entry.split_once('=').unwrap();
                format!(r#"<Relationship Id="r{i}" Type="{R}/{kind}" Target="{target}"/>"#)
            })
            .collect();
        format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{entries}</Relationships>"#)
    };
    let sheet = |cells: &str| format!(r#"<worksheet xmlns="{S}">{cells}</worksheet>"#);
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="a"/><Default Extension="xml" ContentType="b"/></Types>"#.to_string()),
        ("_rels/.rels", relationships("officeDocument=xl/workbook.xml")),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{S}" xmlns:r="{R}"><sheets><sheet name="Sales" r:id="r0"/><sheet name="Q1 Notes" state="hidden" r:id="r1"/></sheets></workbook>"#)),
        ("xl/_rels/workbook.xml.rels", relationships("worksheet=s1.xml worksheet=s2.xml sharedStrings=strings.xml styles=styles.xml")),
        ("xl/s1.xml", sheet(SALES)),
        ("xl/s2.xml", sheet("<sheetData/>")),
        ("xl/strings.xml", format!(r#"<sst xmlns="{S}"><si><t>Region</t></si><si><r><t>To</t></r><r><t>tal</t></r><rPh><t>x</t></rPh></si></sst>"#)),
        ("xl/styles.xml", format!(r#"<styleSheet xmlns="{S}"><cellXfs><xf/><xf numFmtId="14"/></cellXfs></styleSheet>"#)),
    ];
    let path = dir.join("book.xlsx");
    let mut zip = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
    for (name, content) in parts {
        zip.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    zip.finish().unwrap();
    path
}

fn operations(json: serde_json::Value) -> Vec<Operation> {
    serde_json::from_value(json).unwrap()
}

fn content(path: &Path, sheet: &str) -> String {
    let options = ViewOptions { sheet: Some(sheet.into()), ..Default::default() };
    view(path, &options).unwrap().page.content
}

#[test]
fn shows_every_kind_of_cell_with_its_address() {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook(dir.path());
    let seen = view(&path, &ViewOptions::default()).unwrap();
    assert_eq!(
        seen.page.content,
        "1 | A: Region | B: \"42\" | C: Total\n\
         2 | A: 2026-12-31 | B: 12.5 | C: =B2*2 → 25\n\
         3 (hidden) | B: 3 | C: =B3*2 → not calculated yet | D: TRUE | E: #N/A\n"
    );
    assert_eq!((seen.sheet.as_str(), seen.used_range.as_deref()), ("Sales", Some("A1:E3")));
    assert_eq!(seen.merged, ["F1:G2"]);
    assert_eq!(seen.sheets.iter().map(|s| (s.name.as_str(), s.hidden)).collect::<Vec<_>>(), [("Sales", false), ("Q1 Notes", true)]);
    assert!(seen.notes.iter().any(|note| note.contains("D:D")), "{:?}", seen.notes);

    let part = ViewOptions { range: Some("B2:C2".into()), ..Default::default() };
    assert_eq!(view(&path, &part).unwrap().page.content, "2 | B: 12.5 | C: =B2*2 → 25\n");
}

#[test]
fn reads_in_pages() {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook(dir.path());
    let first = ViewOptions { max_chars: Some(50), ..Default::default() };
    let page = view(&path, &first).unwrap().page;
    assert_eq!((page.next_cursor, page.total), (Some(1), 3));
    let second = ViewOptions { cursor: page.next_cursor, ..first };
    assert!(view(&path, &second).unwrap().page.content.starts_with("2 |"));
}

#[test]
fn writes_values_formulas_and_dates() {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook(dir.path());
    let steps = operations(json!([
        { "op": "set_range", "sheet": "sales", "start": "A4", "formulas": true,
          "rows": [["South", 7, "=B4*2", null], ["=ifs(B4>1,\"yes\")", true]] },
        { "op": "set_cells", "sheet": "Sales", "cells": [
            { "cell": "A2", "value": "2027-01-01" },
            { "cell": "E4", "value": "2027-02-03" },
            { "cell": "B2", "value": null },
            { "cell": "B3", "formula": "SUM('Q1 Notes'!A1:A3)" },
        ] },
        { "op": "set_range", "sheet": "Q1 Notes", "start": "B1", "formulas": false, "rows": [["=not a formula"]] },
    ]));
    let report = edit(&path, &steps, &SaveOptions::default()).unwrap();
    assert_eq!(
        content(&path, "Sales"),
        "1 | A: Region | B: \"42\" | C: Total\n\
         2 | A: 2027-01-01 | C: =B2*2 → 25\n\
         3 (hidden) | B: =SUM('Q1 Notes'!A1:A3) → not calculated yet | C: =B3*2 → not calculated yet | D: TRUE | E: #N/A\n\
         4 | A: South | B: 7 | C: =B4*2 → not calculated yet | E: 2027-02-03\n\
         5 | A: =IFS(B4>1,\"yes\") → not calculated yet | B: TRUE\n"
    );
    assert_eq!(content(&path, "Q1 Notes"), "1 | B: \"=not a formula\"\n");

    assert_eq!(report.changes[0].target.as_deref(), Some("Sales!A4:D5"));
    assert_eq!(report.changes[1].target.as_deref(), Some("Sales!A2 and 3 more"));
    let before = report.changes[1].before.as_deref().unwrap();
    assert!(before.starts_with("A2: 2026-12-31 | B2: 12.5 | B3: 3 | E4: empty"), "{before}");
    assert!(report.changes[1].after.as_deref().unwrap().starts_with("A2: 2027-01-01 | B2: empty"));
    assert_eq!(report.saved.revision, view(&path, &ViewOptions::default()).unwrap().revision);
    assert!(!report.notes.is_empty());
}

#[test]
fn one_bad_operation_cancels_the_whole_edit() {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook(dir.path());
    let original = std::fs::read(&path).unwrap();
    for (bad, problem) in [
        (json!({ "op": "set_cells", "sheet": "Nope", "cells": [{ "cell": "A1", "value": 1 }] }), "\"Q1 Notes\""),
        (json!({ "op": "set_cells", "cells": [{ "cell": "A1", "value": 1 }] }), "which sheet"),
        (json!({ "op": "set_cells", "sheet": "Sales", "cells": [{ "cell": "A1" }] }), "either"),
        (json!({ "op": "set_cells", "sheet": "Sales", "cells": [{ "cell": "A1", "value": "=B1" }] }), "\"formula\""),
        (json!({ "op": "set_cells", "sheet": "Sales", "cells": [{ "cell": "A1", "formula": "SUM(" }] }), "never closed"),
        (json!({ "op": "set_cells", "sheet": "Sales", "cells": [{ "cell": "A1:B2", "value": 1 }] }), "not a cell"),
        (json!({ "op": "set_cells", "sheet": "Sales", "cells": [] }), "no cells"),
        (json!({ "op": "set_range", "sheet": "Sales", "start": "A1", "rows": [["=B1"]] }), "formulas"),
        (json!({ "op": "set_range", "sheet": "Sales", "start": "XFD1", "rows": [[1, 2]] }), "not a cell"),
        (json!({ "op": "set_range", "sheet": "Sales", "start": "G2", "rows": [[1]] }), "hidden by the merged"),
    ] {
        let good = json!({ "op": "set_cells", "sheet": "Sales", "cells": [{ "cell": "A9", "value": 1 }] });
        let error = edit(&path, &operations(json!([good, bad])), &SaveOptions::default()).unwrap_err();
        assert!(error.to_string().contains(problem), "{bad}: {error}");
        assert_eq!(std::fs::read(&path).unwrap(), original);
    }
}

#[test]
fn misspelt_fields_are_refused() {
    for bad in [
        json!({ "op": "set_cells", "cells": [{ "cell": "A1", "valeu": 1 }] }),
        json!({ "op": "set_range", "start": "A1", "rows": [], "formula": true }),
        json!({ "op": "delete_everything" }),
    ] {
        assert!(serde_json::from_value::<Operation>(bad.clone()).is_err(), "{bad}");
    }
}

#[test]
fn a_dry_run_shows_the_result_without_saving() {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook(dir.path());
    let original = std::fs::read(&path).unwrap();
    let steps = operations(json!([{ "op": "set_cells", "sheet": "Sales", "cells": [{ "cell": "B2", "value": 5 }] }]));
    let options = SaveOptions { dry_run: true, ..Default::default() };
    let report = edit(&path, &steps, &options).unwrap();
    assert_eq!(report.changes[0].after.as_deref(), Some("B2: 5"));
    assert_eq!(std::fs::read(&path).unwrap(), original);

    let options = SaveOptions { expected_revision: Some("0123".into()), ..Default::default() };
    assert!(edit(&path, &steps, &options).unwrap_err().to_string().contains("changed since"));
}

/// A small file can refer to one long text from millions of cells.
#[test]
fn only_the_requested_page_is_put_together() {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook(dir.path());
    let long = "x".repeat(30_000);
    let rows: String = (1..=10).map(|row| {
        let cells = r#"<c t="s"><v>0</v></c>"#.repeat(4_000);
        format!(r#"<row r="{row}">{cells}</row>"#)
    }).collect();
    let mut package = office_core::package::Package::open(&path).unwrap();
    package.set("xl/strings.xml", format!(r#"<sst xmlns="{S}"><si><t>{long}</t></si></sst>"#));
    package.set("xl/s1.xml", format!(r#"<worksheet xmlns="{S}"><sheetData>{rows}</sheetData></worksheet>"#));
    package.save().unwrap();

    let started = std::time::Instant::now();
    let seen = view(&path, &ViewOptions::default()).unwrap();
    assert!(seen.page.content.len() < 21_000);
    assert_eq!((seen.page.next_cursor, seen.page.total), (Some(1), 10));
    // All of it together would be over 1 GB.
    assert!(started.elapsed().as_secs() < 20, "took {:?}", started.elapsed());
}

fn with_sheet(path: &Path, cells: &str) {
    let mut package = office_core::package::Package::open(path).unwrap();
    package.set("xl/s1.xml", format!(r#"<worksheet xmlns="{S}"><sheetData>{cells}</sheetData></worksheet>"#));
    package.save().unwrap();
}

/// Nothing a cell holds may pass for another cell or row.
#[test]
fn content_cannot_imitate_other_cells() {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook(dir.path());
    with_sheet(&path, "<row r=\"1\"><c t=\"e\"><v>#N/A | B: 1</v></c><c t=\"e\"><v>#REF!</v></c><c t=\"d\"><v>x\n9 | A: 1</v></c><c><v>1 | E: 2</v></c><c><f>1+\"\n2 | A: 5\"</f><v>3</v></c><c t=\"inlineStr\"><is><t>a\u{2028}b</t></is></c><c t=\"inlineStr\"><is><t>| G: 1</t></is></c></row>");
    assert_eq!(
        content(&path, "Sales"),
        concat!(
            r##"1 | A: "#N/A | B: 1" | B: #REF! | C: "x\n9 | A: 1" | D: "1 | E: 2""##,
            r##" | E: "=1+\"\n2 | A: 5\"" → 3 | F: "a\u2028b" | G: "| G: 1""##,
            "\n"
        )
    );
}

#[test]
fn a_table_listed_many_times_is_read_once() {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook(dir.path());
    let mut package = office_core::package::Package::open(&path).unwrap();
    let links: String = (0..500).map(|i| format!(r#"<Relationship Id="t{i}" Type="{R}/table" Target="t.xml"/>"#)).collect();
    package.set("xl/_rels/s1.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{links}</Relationships>"#));
    package.set("xl/t.xml", format!(r#"<table xmlns="{S}" displayName="{}" ref="A1:B2"/>"#, "T".repeat(5_000)));
    package.save().unwrap();
    let seen = view(&path, &ViewOptions::default()).unwrap();
    assert_eq!(seen.tables.len(), 1);
    assert!(seen.tables[0].name.len() < 300);
}
