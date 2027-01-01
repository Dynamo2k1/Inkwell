//! Reading and creating files through `office_oxide`, and the staged saves
//! that every write in this workspace ends with.
//!
//! Format crates read through [`ReadHandle`] and create through
//! [`CreateSession`]. Edits go through [`crate::package::Package`].

use crate::error::{OfficeCoreError, Result};
use std::path::{Path, PathBuf};

/// A read-only handle on an existing document of any supported format.
/// Thin wrapper over `office_oxide::Document` — exists so format crates
/// import `office-core::opc::ReadHandle`, not `office_oxide::Document`.
pub struct ReadHandle {
    inner: office_oxide::Document,
}

impl ReadHandle {
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        Ok(Self { inner: office_oxide::Document::open(path)? })
    }

    pub fn plain_text(&self) -> String {
        self.inner.plain_text()
    }

    pub fn to_markdown(&self) -> String {
        self.inner.to_markdown()
    }

    pub fn to_ir(&self) -> office_oxide::ir::DocumentIR {
        self.inner.to_ir()
    }

    pub fn format(&self) -> office_oxide::DocumentFormat {
        self.inner.format()
    }

    pub fn as_docx(&self) -> Option<&office_oxide::docx::DocxDocument> {
        self.inner.as_docx()
    }

    pub fn as_xlsx(&self) -> Option<&office_oxide::xlsx::XlsxDocument> {
        self.inner.as_xlsx()
    }

    pub fn as_pptx(&self) -> Option<&office_oxide::pptx::PptxDocument> {
        self.inner.as_pptx()
    }
}

/// A new document being built with one of office_oxide's writer types.
/// Nothing existed before, so there is nothing to compare the result with.
pub struct CreateSession<W> {
    writer: W,
}

impl<W> CreateSession<W> {
    pub fn new(writer: W) -> Self {
        Self { writer }
    }

    pub fn writer_mut(&mut self) -> &mut W {
        &mut self.writer
    }

    pub fn writer(&self) -> &W {
        &self.writer
    }

    /// `_create` tools must fail if `dest` already exists — the
    /// office-docs-mcp convention this workspace keeps. Enforced here,
    /// once, rather than in every format crate.
    pub fn save(
        &self,
        dest: impl AsRef<Path>,
        do_save: impl FnOnce(&W, &Path) -> office_oxide::Result<()>,
    ) -> Result<()> {
        let dest = dest.as_ref();
        let staged = StagedFile::for_new(dest)?;
        do_save(&self.writer, staged.path())?;
        staged.create_new()
    }
}

fn already_exists(dest: &Path) -> OfficeCoreError {
    OfficeCoreError::Io(std::io::Error::new(
        std::io::ErrorKind::AlreadyExists,
        format!("{} already exists; Inkwell never overwrites it here", dest.display()),
    ))
}

/// Makes a rename survive a power cut. Best effort: by now the save has
/// succeeded, and some file systems don't support this.
fn sync_folder(dest: &Path) {
    #[cfg(unix)]
    if let Some(folder) = dest.parent() {
        let folder = if folder.as_os_str().is_empty() { Path::new(".") } else { folder };
        let _ = std::fs::File::open(folder).and_then(|folder| folder.sync_all());
    }
    #[cfg(not(unix))]
    let _ = dest;
}

/// A save in progress: a temporary file in the destination's directory,
/// deleted on drop unless it is moved into place.
pub(crate) struct StagedFile {
    dest: PathBuf,
    temp: tempfile::TempPath,
}

impl StagedFile {
    /// Like [`Self::new`], but fails straight away if `dest` exists.
    pub(crate) fn for_new(dest: &Path) -> Result<Self> {
        Self::refuse_existing(dest)?;
        Self::new(dest)
    }

    pub(crate) fn refuse_existing(dest: &Path) -> Result<()> {
        if dest.exists() { Err(already_exists(dest)) } else { Ok(()) }
    }

    pub(crate) fn new(dest: &Path) -> Result<Self> {
        // Follow symlinks, so the link's target is replaced and not the link.
        let dest = dest.canonicalize().unwrap_or_else(|_| dest.to_path_buf());
        let dir = match dest.parent() {
            Some(p) if !p.as_os_str().is_empty() => p,
            _ => Path::new("."),
        };
        let mut builder = tempfile::Builder::new();
        builder.prefix(".inkwell-");
        #[cfg(unix)]
        {
            use std::os::unix::fs::PermissionsExt;
            // The usual mode for a new file; the umask still applies.
            builder.permissions(std::fs::Permissions::from_mode(0o666));
        }
        let temp = builder.tempfile_in(dir)?.into_temp_path();
        Ok(Self { dest, temp })
    }

    pub(crate) fn path(&self) -> &Path {
        &self.temp
    }

    /// Moves the staged file over `dest`, keeping `dest`'s permissions.
    pub(crate) fn replace(self) -> Result<()> {
        self.sync()?;
        if let Ok(existing) = std::fs::metadata(&self.dest) {
            std::fs::set_permissions(&self.temp, existing.permissions())?;
        }
        self.temp.persist(&self.dest).map_err(|e| e.error)?;
        sync_folder(&self.dest);
        Ok(())
    }

    /// Moves the staged file to `dest`, failing if something is there.
    pub(crate) fn create_new(self) -> Result<()> {
        self.sync()?;
        self.temp.persist_noclobber(&self.dest).map_err(|e| {
            if e.error.kind() == std::io::ErrorKind::AlreadyExists {
                already_exists(&self.dest)
            } else {
                e.error.into()
            }
        })?;
        sync_folder(&self.dest);
        Ok(())
    }

    /// Flushes the contents to disk, so a crash can't leave an empty file
    /// under the final name.
    fn sync(&self) -> Result<()> {
        std::fs::OpenOptions::new().write(true).open(&self.temp)?.sync_all()?;
        Ok(())
    }
}
