//! Writing a cell must change that cell and nothing else.

use office_xlsx::{CellWriteValue, WriteReport, write_cells};
use std::collections::BTreeMap;
use std::io::{Read, Write};
use std::path::{Path, PathBuf};

const S: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

/// `D2:D5` share one formula, `F1:G2` is merged, `A1:D5` is a table and
/// row 2 leaves out the optional cell references.
const DATA: &str = r#"<dimension ref="A1:G5"/><cols><col min="8" max="8" width="9" style="3"/></cols><sheetData><row r="1" spans="1:7"><c r="A1" t="s"><v>0</v></c><c r="D1" t="s"><v>1</v></c><c r="F1"><v>1</v></c></row><row r="2"><c><v>1</v></c><c s="2"><v>2</v></c><c><v>10</v></c><c><f t="shared" ref="D2:D5" si="0">B2*$C$2+SUM(B$2:B2)+LOG10(C2)</f><v>20</v></c></row><row r="3"><c r="B3"><v>3</v></c><c r="D3" s="1"><f t="shared" si="0"/><v>30</v></c></row><row r="5"><c r="B5"><v>5</v></c><c r="D5"><f t="shared" si="0"/><v>50</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="F1:G2"/></mergeCells><tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#;

fn workbook(dir: &Path, sheet: &str) -> PathBuf {
    let sheet = format!(r#"<worksheet xmlns="{S}" xmlns:r="{R}">{sheet}</worksheet>"#);
    let relationships = |entries: &[(&str, &str)]| {
        let entries: String = entries
            .iter()
            .enumerate()
            .map(|(i, (kind, target))| {
                format!(r#"<Relationship Id="rId{}" Type="{R}/{kind}" Target="{target}"/>"#, i + 1)
            })
            .collect();
        format!(r#"<Relationships xmlns="{REL}">{entries}</Relationships>"#)
    };
    let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>"#;
    let parts = [
        ("[Content_Types].xml", types.to_string()),
        ("_rels/.rels", relationships(&[("officeDocument", "xl/workbook.xml")])),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{S}" xmlns:r="{R}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Chart" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="N">Data!$A$1</definedName></definedNames><extLst/></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(&[
                ("worksheet", "worksheets/sheet1.xml"),
                ("chartsheet", "chartsheets/sheet1.xml"),
                ("calcChain", "calcChain.xml"),
            ]),
        ),
        ("xl/worksheets/sheet1.xml", sheet),
        ("xl/worksheets/_rels/sheet1.xml.rels", relationships(&[("table", "../tables/t.xml")])),
        ("xl/tables/t.xml", format!(r#"<table xmlns="{S}" name="T" displayName="T" ref="A1:D5"/>"#)),
        ("xl/chartsheets/sheet1.xml", format!(r#"<chartsheet xmlns="{S}"/>"#)),
        ("xl/calcChain.xml", format!(r#"<calcChain xmlns="{S}"><c r="D2" i="1"/></calcChain>"#)),
        ("xl/custom.bin", "kept as is".to_string()),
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

fn parts(path: &Path) -> BTreeMap<String, String> {
    let mut zip = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut entry = zip.by_index(i).unwrap();
            let mut data = Vec::new();
            entry.read_to_end(&mut data).unwrap();
            (entry.name().unwrap().into_owned(), String::from_utf8_lossy(&data).into_owned())
        })
        .collect()
}

fn number(cell: &str, value: f64) -> (usize, String, CellWriteValue) {
    (0, cell.into(), CellWriteValue::Number(value))
}

fn text(cell: &str, value: &str) -> (usize, String, CellWriteValue) {
    (0, cell.into(), CellWriteValue::Text(value.into()))
}

/// Writes to a fresh copy of the sample and returns its parts afterwards.
fn written(writes: Vec<(usize, String, CellWriteValue)>) -> (WriteReport, BTreeMap<String, String>) {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook(dir.path(), DATA);
    let report = write_cells(&path, writes).unwrap();
    (report, parts(&path))
}

const SHEET: &str = "xl/worksheets/sheet1.xml";

#[test]
fn only_the_written_cell_changes() {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook(dir.path(), DATA);
    let before = parts(&path);
    write_cells(&path, vec![number("B3", 4.5)]).unwrap();
    let after = parts(&path);
    let expected = before[SHEET].replace(r#"<c r="B3"><v>3</v>"#, r#"<c r="B3"><v>4.5</v>"#);
    assert_eq!(after[SHEET], expected);
    let changed: Vec<_> = before.keys().filter(|name| before.get(*name) != after.get(*name)).collect();
    assert_eq!(changed, ["xl/workbook.xml", SHEET], "the workbook only asks for a recalculation");
}

/// This used to turn D3 and D5 into empty formulas while reporting success.
#[test]
fn overwriting_a_shared_formula_keeps_the_other_formulas() {
    let (_, parts) = written(vec![number("D2", 7.0)]);
    let sheet = &parts[SHEET];
    assert!(sheet.contains(r#"<c r="D2"><v>7</v></c>"#), "{sheet}");
    for formula in [
        r#"<c r="D3" s="1"><f>B3*$C$2+SUM(B$2:B3)+LOG10(C3)</f><v>30</v></c>"#,
        r#"<c r="D5"><f>B5*$C$2+SUM(B$2:B5)+LOG10(C5)</f><v>50</v></c>"#,
    ] {
        assert!(sheet.contains(formula), "missing {formula} in {sheet}");
    }
}

#[test]
fn overwriting_a_dependent_leaves_the_shared_formula_alone() {
    let (_, parts) = written(vec![number("D3", 7.0)]);
    let sheet = &parts[SHEET];
    assert!(sheet.contains(r#"<c r="D3" s="1"><v>7</v></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<f t="shared" ref="D2:D5" si="0">"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="D5"><f t="shared" si="0"/>"#), "{sheet}");
}

/// Excel repairs a workbook whose calculation chain lists a cell that no
/// longer has a formula.
#[test]
fn removing_a_formula_drops_the_calculation_chain() {
    let (_, parts) = written(vec![number("D3", 7.0)]);
    assert!(!parts.contains_key("xl/calcChain.xml"));
    assert!(!parts["[Content_Types].xml"].contains("calcChain"));
    assert!(!parts["xl/_rels/workbook.xml.rels"].contains("calcChain"));
}

#[test]
fn stale_results_are_reported_and_recalculated_on_open() {
    let (report, parts) = written(vec![number("B3", 1.0)]);
    assert_eq!(report, WriteReport { cells_written: 1, formulas_need_recalculation: true });
    let workbook = &parts["xl/workbook.xml"];
    let expected = r#"</definedNames><calcPr fullCalcOnLoad="1"/><extLst/>"#;
    assert!(workbook.contains(expected), "{workbook}");

    let dir = tempfile::tempdir().unwrap();
    let plain = workbook_without_formulas(dir.path());
    let before = self::parts(&plain);
    let report = write_cells(&plain, vec![number("F9", 1.0)]).unwrap();
    assert!(!report.formulas_need_recalculation);
    assert_eq!(before["xl/workbook.xml"], self::parts(&plain)["xl/workbook.xml"]);
}

fn workbook_without_formulas(dir: &Path) -> PathBuf {
    workbook(dir, r#"<sheetData/>"#)
}

#[test]
fn new_cells_and_rows_go_in_order() {
    let writes = vec![number("H4", 3.0), text("H1", " a<b\n"), number("AA9", 1.0), number("C3", 2.0)];
    let (report, parts) = written(writes);
    assert_eq!(report.cells_written, 4);
    let sheet = &parts[SHEET];
    // Column H has a default style, which Excel gives to new cells.
    let row4 = r#"</row><row r="4"><c r="H4" s="3"><v>3</v></c></row><row r="5">"#;
    let row1 = "<c r=\"H1\" s=\"3\" t=\"inlineStr\"><is><t xml:space=\"preserve\"> a&lt;b\n</t></is></c></row>";
    let row9 = r#"</row><row r="9"><c r="AA9"><v>1</v></c></row></sheetData>"#;
    let row3 = r#"</c><c r="C3"><v>2</v></c><c r="D3""#;
    for expected in [row4, row1, row9, row3, r#"<dimension ref="A1:AA9"/>"#, r#"<row r="1">"#] {
        assert!(sheet.contains(expected), "missing {expected} in {sheet}");
    }
}

#[test]
fn finds_cells_that_leave_out_their_reference_and_keeps_their_style() {
    let (_, parts) = written(vec![number("B2", 8.0), (0, "A2".into(), CellWriteValue::Boolean(true))]);
    let sheet = &parts[SHEET];
    let expected = r#"<row r="2"><c r="A2" t="b"><v>1</v></c><c r="B2" s="2"><v>8</v></c><c>"#;
    assert!(sheet.contains(expected), "{sheet}");
}

#[test]
fn clearing_keeps_the_style_and_creates_nothing() {
    let clear = |cell: &str| (0, cell.to_string(), CellWriteValue::Empty);
    let (_, parts) = written(vec![clear("B2"), clear("Z99")]);
    assert!(parts[SHEET].contains(r#"<c r="B2" s="2"/>"#), "{}", parts[SHEET]);
    assert!(!parts[SHEET].contains("Z99"));
}

#[test]
fn an_empty_sheet_can_be_filled() {
    let dir = tempfile::tempdir().unwrap();
    let path = workbook_without_formulas(dir.path());
    write_cells(&path, vec![number("F2", 1.0), number("F1", 2.0)]).unwrap();
    let expected = r#"<sheetData><row r="1"><c r="F1"><v>2</v></c></row><row r="2"><c r="F2"><v>1</v></c></row></sheetData>"#;
    assert!(parts(&path)[SHEET].contains(expected), "{}", parts(&path)[SHEET]);
}

#[test]
fn refuses_writes_that_would_damage_the_sheet() {
    let array = DATA.replace(r#"t="shared" ref="D2:D5" si="0""#, r#"t="array" ref="D2:D5""#);
    let array = array.replace(r#"<f t="shared" si="0"/>"#, "");
    for (sheet, write, reason) in [
        (DATA, text("G2", "x"), "F1"),
        (DATA, text("A1", "x"), "header"),
        (array.as_str(), number("D3", 1.0), "array"),
        (DATA, number("B3", f64::NAN), "number"),
        (DATA, text("B3", &"x".repeat(32_768)), "32,767"),
        (DATA, number("XFE1", 1.0), "XFE1"),
        (DATA, number("A0", 1.0), "A0"),
        (DATA, (1, "A1".into(), CellWriteValue::Number(1.0)), "Chart"),
        (DATA, (2, "A1".into(), CellWriteValue::Number(1.0)), "sheet"),
    ] {
        let dir = tempfile::tempdir().unwrap();
        let path = workbook(dir.path(), sheet);
        let before = std::fs::read(&path).unwrap();
        // A refused write must also stop the valid ones next to it.
        let error = write_cells(&path, vec![number("B5", 1.0), write.clone()]);
        let error = error.expect_err(&format!("accepted {write:?}")).to_string();
        assert!(error.contains(reason), "{write:?}: {error}");
        assert!(std::fs::read(&path).unwrap() == before, "{write:?} changed the file");
    }
}

#[test]
fn edits_a_real_workbook() {
    let fixture = concat!(env!("CARGO_MANIFEST_DIR"), "/../../tests/fixtures/xlsx_h2non_sample.xlsx");
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("real.xlsx");
    std::fs::copy(fixture, &path).unwrap();
    let before = parts(&path);
    write_cells(&path, vec![text("B2", "Inkwell was here")]).unwrap();
    assert!(office_xlsx::read(&path).unwrap().plain_text.contains("Inkwell was here"));
    let after = parts(&path);
    for name in before.keys().filter(|name| !name.contains("sheet1.xml") && *name != "xl/workbook.xml") {
        assert_eq!(before.get(name), after.get(name), "{name} changed");
    }
}
