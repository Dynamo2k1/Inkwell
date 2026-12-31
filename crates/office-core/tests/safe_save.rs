//! A save that fails must leave the user's file exactly as it was.

use office_core::opc::CreateSession;
use office_core::package::Package;
use std::io::Write;
use std::path::{Path, PathBuf};

fn write_zip(path: &Path, parts: &[(&str, &[u8])]) {
    let mut zip = zip::ZipWriter::new(std::fs::File::create(path).unwrap());
    for (name, data) in parts {
        zip.start_file(*name, zip::write::SimpleFileOptions::default()).unwrap();
        zip.write_all(data).unwrap();
    }
    zip.finish().unwrap();
}

const ORIGINAL: &[(&str, &[u8])] = &[("a.xml", b"<a/>"), ("b.bin", b"precious")];

fn original_in(dir: &tempfile::TempDir) -> PathBuf {
    let path = dir.path().join("doc.docx");
    write_zip(&path, ORIGINAL);
    path
}

fn file_names(dir: &tempfile::TempDir) -> Vec<String> {
    let mut names: Vec<String> = std::fs::read_dir(dir.path())
        .unwrap()
        .map(|e| e.unwrap().file_name().into_string().unwrap())
        .collect();
    names.sort();
    names
}

fn edited(path: &Path) -> Package {
    let mut package = Package::open(path).unwrap();
    package.set("a.xml", "<a>new</a>");
    package
}

#[test]
fn rejected_edit_leaves_the_original_untouched() {
    let dir = tempfile::tempdir().unwrap();
    let path = original_in(&dir);
    let before = std::fs::read(&path).unwrap();

    let mut package = edited(&path);
    package.set("a.xml", "<a>not closed");
    let error = package.save().unwrap_err();

    assert!(error.to_string().contains("a.xml"), "got {error}");
    assert_eq!(std::fs::read(&path).unwrap(), before, "original was overwritten");
    assert_eq!(file_names(&dir), ["doc.docx"], "temporary file left behind");
}

#[test]
fn accepted_edit_replaces_the_original() {
    let dir = tempfile::tempdir().unwrap();
    let path = original_in(&dir);
    edited(&path).save().unwrap();

    let mut saved = Package::open(&path).unwrap();
    assert_eq!(saved.text("a.xml").unwrap(), "<a>new</a>");
    assert_eq!(saved.part("b.bin").unwrap(), b"precious");
    assert_eq!(file_names(&dir), ["doc.docx"]);
}

#[test]
fn failed_create_leaves_no_partial_file() {
    let dir = tempfile::tempdir().unwrap();
    let dest = dir.path().join("new.docx");

    let result = CreateSession::new(()).save(&dest, |_, path| {
        std::fs::write(path, b"half a file").unwrap();
        Err(office_oxide::core::Error::from(std::io::Error::other("disk full")).into())
    });

    assert!(result.is_err());
    assert!(file_names(&dir).is_empty(), "left behind: {:?}", file_names(&dir));
}

#[cfg(unix)]
#[test]
fn edit_keeps_symlink_and_permissions() {
    use std::os::unix::fs::PermissionsExt;
    let dir = tempfile::tempdir().unwrap();
    let real = original_in(&dir);
    std::fs::set_permissions(&real, std::fs::Permissions::from_mode(0o640)).unwrap();
    let link = dir.path().join("link.docx");
    std::os::unix::fs::symlink(&real, &link).unwrap();

    edited(&link).save().unwrap();

    assert!(link.symlink_metadata().unwrap().file_type().is_symlink(), "symlink was replaced");
    assert_eq!(Package::open(&real).unwrap().text("a.xml").unwrap(), "<a>new</a>");
    assert_eq!(real.metadata().unwrap().permissions().mode() & 0o777, 0o640);
}
