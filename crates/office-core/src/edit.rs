//! What every edit tool has in common: where the result goes, and what the
//! caller is told about it.

use crate::error::{OfficeCoreError, Result};
use serde::Serialize;
use std::path::PathBuf;

/// How to save an edit. By default it replaces the file.
#[derive(Debug, Clone, Default)]
pub struct SaveOptions {
    /// Save to this new file instead, leaving the original alone.
    pub output: Option<PathBuf>,
    /// The revision a read returned. The edit is refused if the file has
    /// changed since.
    pub expected_revision: Option<String>,
    /// Do everything, checks included, except saving the result.
    pub dry_run: bool,
}

/// What one operation did.
#[derive(Debug, Clone, Default, PartialEq, Serialize)]
pub struct Change {
    pub op: &'static str,
    /// The place that changed, or that was added, as a read would name it.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub target: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub before: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub after: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub replacements: Option<usize>,
    #[serde(skip_serializing_if = "is_zero")]
    pub skipped: usize,
}

fn is_zero(n: &usize) -> bool {
    *n == 0
}

impl Change {
    pub fn new(op: &'static str) -> Self {
        Self { op, ..Self::default() }
    }

    pub fn at(mut self, target: impl Into<String>) -> Self {
        self.target = Some(target.into());
        self
    }

    pub fn shortened(mut self) -> Self {
        self.before = self.before.map(|text| shorten(&text));
        self.after = self.after.map(|text| shorten(&text));
        self
    }

    /// Records the old and new content, shortened if they are long.
    pub fn from_to(mut self, before: &str, after: &str) -> Self {
        self.before = Some(shorten(before));
        self.after = Some(shorten(after));
        self
    }
}

const PREVIEW: usize = 200;

/// `text`, cut off if it is too long for a summary.
pub fn shorten(text: &str) -> String {
    match text.char_indices().nth(PREVIEW) {
        Some((end, _)) => format!("{}…", &text[..end]),
        None => text.to_string(),
    }
}

/// What a whole edit did. Nothing was saved if `dry_run` is set.
#[derive(Debug, Clone, PartialEq, Serialize)]
pub struct EditReport {
    pub changes: Vec<Change>,
    #[serde(flatten)]
    pub saved: Saved,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub notes: Vec<String>,
}

#[derive(Debug, Clone, PartialEq, Serialize)]
pub struct Saved {
    /// The revision of the saved file, or the unchanged one in a dry run.
    pub revision: String,
    /// The parts inside the file that differ. All others are identical.
    pub parts_changed: Vec<String>,
}

/// Operations one call may hold.
pub const MAX_OPERATIONS: usize = 1_000;

/// Runs operations in order, and says which one failed.
pub fn run<O>(
    operations: &[O],
    name: impl Fn(&O) -> &'static str,
    mut apply: impl FnMut(&O) -> Result<Change>,
) -> Result<Vec<Change>> {
    if operations.is_empty() {
        return Err(OfficeCoreError::Invalid("there are no operations to carry out".into()));
    }
    if operations.len() > MAX_OPERATIONS {
        return Err(OfficeCoreError::Invalid(format!(
            "{} operations are too many for one edit (the limit is {MAX_OPERATIONS})",
            operations.len()
        )));
    }
    let numbered = operations.iter().enumerate();
    numbered
        .map(|(n, operation)| {
            apply(operation).map_err(|e| {
                OfficeCoreError::Invalid(format!(
                    "operation {} ({}) failed, so nothing was saved: {e}",
                    n + 1,
                    name(operation)
                ))
            })
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_error_names_the_operation() {
        let apply = |n: &u32| match n {
            7 => Err(OfficeCoreError::Invalid("unlucky".into())),
            _ => Ok(Change::new("count")),
        };
        assert_eq!(run(&[1, 2], |_| "count", apply).unwrap().len(), 2);
        let error = run(&[1, 7, 2], |_| "count", apply).unwrap_err().to_string();
        assert_eq!(error, "operation 2 (count) failed, so nothing was saved: unlucky");
        assert!(run(&[], |_| "count", apply).is_err());
        assert!(run(&[1; MAX_OPERATIONS + 1], |_| "count", apply).is_err());
    }

    #[test]
    fn long_content_is_shortened_at_a_character() {
        let change = Change::new("x").from_to("é", &"é".repeat(500));
        assert_eq!(change.before.unwrap(), "é");
        assert_eq!(change.after.unwrap().chars().count(), PREVIEW + 1);
    }
}
