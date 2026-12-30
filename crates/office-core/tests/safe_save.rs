//! A save that fails must leave the user's file exactly as it was.

use office_core::error::OfficeCoreError;
use office_core::opc::{CreateSession, EditSession};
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
const EDITED: &[(&str, &[u8])] = &[("a.xml", b"<a>new</a>"), ("b.bin", b"precious")];
const LOSSY: &[(&str, &[u8])] = &[("a.xml", b"<a>new</a>")];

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

#[test]
fn rejected_edit_leaves_the_original_untouched() {
    let dir = tempfile::tempdir().unwrap();
    let path = original_in(&dir);
    let before = std::fs::read(&path).unwrap();

    let session = EditSession::open(&path, |_| Ok(())).unwrap();
    let err = session
        .save(&path, |_, dest| {
            write_zip(dest, LOSSY);
            Ok(())
        })
        .unwrap_err();

    assert!(matches!(err, OfficeCoreError::PartLoss { .. }), "got {err}");
    assert_eq!(std::fs::read(&path).unwrap(), before, "original was overwritten");
    assert_eq!(file_names(&dir), ["doc.docx"], "temporary file left behind");
}

#[test]
fn accepted_edit_replaces_the_original() {
    let dir = tempfile::tempdir().unwrap();
    let path = original_in(&dir);

    let session = EditSession::open(&path, |_| Ok(())).unwrap();
    session
        .save(&path, |_, dest| {
            write_zip(dest, EDITED);
            Ok(())
        })
        .unwrap();

    let parts = office_core::diff::snapshot(&path).unwrap();
    assert_eq!(parts["a.xml"].size, 10);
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

    // Replaces the path it is given, as office_oxide's own atomic save does.
    let session = EditSession::open(&link, |_| Ok(())).unwrap();
    session
        .save(&link, |_, dest| {
            let tmp = dest.with_extension("inner");
            write_zip(&tmp, EDITED);
            std::fs::rename(&tmp, dest).unwrap();
            Ok(())
        })
        .unwrap();

    assert!(link.symlink_metadata().unwrap().file_type().is_symlink(), "symlink was replaced");
    assert_eq!(office_core::diff::snapshot(&real).unwrap()["a.xml"].size, 10);
    assert_eq!(real.metadata().unwrap().permissions().mode() & 0o777, 0o640);
}
