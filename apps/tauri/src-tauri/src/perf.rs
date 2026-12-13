//! Opt-in timing log for hunting UI stalls (DTO_PERF).
//!
//! Off unless the app starts with `DTO_PERF` set. `DTO_PERF=1` writes
//! `dto-perf.log` in the temp folder, any other value is taken as the log path.
//! Only timings, sizes and channel names are logged, never document content,
//! file paths or base64 data.

use std::io::Write;
use std::path::PathBuf;
use std::sync::{LazyLock, Mutex};

static LOG_PATH: LazyLock<Option<PathBuf>> = LazyLock::new(|| {
    let value = std::env::var_os("DTO_PERF")?;
    if value == "1" {
        Some(std::env::temp_dir().join("dto-perf.log"))
    } else {
        Some(PathBuf::from(value))
    }
});

static WRITE_LOCK: Mutex<()> = Mutex::new(());

pub fn enabled() -> bool {
    LOG_PATH.is_some()
}

pub fn log(line: &str) {
    let Some(path) = LOG_PATH.as_ref() else {
        return;
    };
    let _guard = WRITE_LOCK.lock().unwrap_or_else(|e| e.into_inner());
    if let Ok(mut file) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(path)
    {
        let line: String = line.chars().take(200).collect();
        let _ = writeln!(file, "{line}");
    }
}

/// Renderer side of the log; answers whether tracing is on so the page can
/// skip all probes when it is not.
#[tauri::command]
pub fn perf_log(line: String) -> bool {
    if !enabled() {
        return false;
    }
    if !line.is_empty() {
        log(&line);
    }
    true
}
