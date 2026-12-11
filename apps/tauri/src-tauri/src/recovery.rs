//! Crash-recovery copies of Word documents (docs-main.ts `docs:write-recovery`).
//!
//! While a document has unsaved edits the editor sends a full copy every 30
//! seconds. It lands in `<app data>/docs-autosave/<hash of the path>.docx`. A
//! save, or closing the window after Save / Don't Save, removes it; opening
//! the file while a copy exists asks whether to restore it. A copy of an
//! encrypted document is encrypted with the same password as the file on
//! disk.

use std::collections::HashMap;
use std::path::{Path, PathBuf};
use std::sync::{LazyLock, Mutex};

use tauri::{AppHandle, Manager, WebviewWindow};
use tauri_plugin_dialog::{DialogExt, MessageDialogButtons, MessageDialogResult};

use crate::files::{fnv1a, write_atomic};
use crate::strings::{t, S};

/// Bumped by every clear: a write that started before the clear must not
/// leave its copy behind.
static EPOCHS: LazyLock<Mutex<HashMap<PathBuf, u64>>> =
    LazyLock::new(|| Mutex::new(HashMap::new()));

fn dir(app: &AppHandle) -> Option<PathBuf> {
    if let Some(dir) = std::env::var_os("DTO_RECOVERY_DIR") {
        return Some(PathBuf::from(dir));
    }
    app.path()
        .app_data_dir()
        .ok()
        .map(|d| d.join("docs-autosave"))
}

pub fn copy_name(doc: &Path) -> String {
    format!(
        "{:016x}.docx",
        fnv1a(doc.as_os_str().to_string_lossy().as_bytes())
    )
}

fn copy_path(app: &AppHandle, doc: &Path) -> Option<PathBuf> {
    Some(dir(app)?.join(copy_name(doc)))
}

fn epoch(doc: &Path) -> u64 {
    EPOCHS.lock().unwrap().get(doc).copied().unwrap_or(0)
}

/// Remove the copy of `doc` (saved, or its edits were discarded).
pub fn clear(app: &AppHandle, doc: &Path) {
    *EPOCHS.lock().unwrap().entry(doc.to_path_buf()).or_default() += 1;
    if let Some(path) = copy_path(app, doc) {
        let _ = std::fs::remove_file(path);
    }
}

/// Write the copy; `still_open` re-checks after the write that the window
/// still holds `doc`, so a copy never outlives a close that raced with it.
pub fn write(
    app: &AppHandle,
    label: &str,
    doc: &Path,
    plain: Vec<u8>,
    still_open: impl Fn() -> bool,
) -> bool {
    let started = epoch(doc);
    let Some(bytes) = crate::docx_password::recovery_bytes(label, doc, plain) else {
        return false;
    };
    let Some(path) = copy_path(app, doc) else {
        return false;
    };
    if let Some(parent) = path.parent() {
        if std::fs::create_dir_all(parent).is_err() {
            return false;
        }
    }
    if write_atomic(&path, &bytes).is_err() {
        return false;
    }
    if epoch(doc) != started || !still_open() {
        let _ = std::fs::remove_file(&path);
        return false;
    }
    true
}

fn modified(path: &Path) -> Option<std::time::SystemTime> {
    std::fs::metadata(path).ok()?.modified().ok()
}

/// On open: the copy's bytes if the user restores it. Discard removes it.
/// The prompt also says when the file on disk changed after the copy.
pub fn offer(app: &AppHandle, window: &WebviewWindow, doc: &Path) -> Option<Vec<u8>> {
    let copy = copy_path(app, doc)?;
    let copy_time = modified(&copy)?;
    let lang = crate::windows::lang(app);
    let disk_newer = modified(doc).is_some_and(|disk| disk >= copy_time);
    let body = if disk_newer {
        format!(
            "{}\n\n{}",
            t(&lang, S::RecoveryBody),
            t(&lang, S::RecoveryDiskNewer)
        )
    } else {
        t(&lang, S::RecoveryBody).to_string()
    };
    let answer = app
        .dialog()
        .message(body)
        .title(t(&lang, S::RecoveryTitle))
        .parent(window)
        .buttons(MessageDialogButtons::OkCancelCustom(
            t(&lang, S::RecoveryRestore).into(),
            t(&lang, S::RecoveryDiscard).into(),
        ))
        .blocking_show_with_result();
    let restore = match answer {
        MessageDialogResult::Ok => true,
        MessageDialogResult::Custom(text) => text == t(&lang, S::RecoveryRestore),
        _ => false,
    };
    if restore {
        if let Ok(bytes) = std::fs::read(&copy) {
            return Some(bytes);
        }
        return None;
    }
    clear(app, doc);
    None
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn copy_names_are_stable_per_path() {
        let a = copy_name(Path::new("/Users/a/Đề thi.docx"));
        assert_eq!(a, copy_name(Path::new("/Users/a/Đề thi.docx")));
        assert_ne!(a, copy_name(Path::new("/Users/a/Đề thi 2.docx")));
        assert!(a.ends_with(".docx") && a.len() == 21);
    }
}
