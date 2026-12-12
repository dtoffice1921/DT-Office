//! Per-window document state and persisted settings.

use std::collections::{HashMap, HashSet};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Mutex;

use serde::{Deserialize, Serialize};
use serde_json::Value;
use tauri::{AppHandle, Manager};

/// Which editor a document window hosts.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum DocKind {
    Markdown,
    Html,
    /// Word (.docx): the apps/docs editor.
    Docs,
    /// Excel (.xlsx, .xls, .csv): the apps/sheets editor (phase 4).
    Sheets,
    /// PowerPoint (.pptx): the apps/slides editor (phase 4).
    Slides,
    /// PDF: the apps/pdf viewer and editor (phase 4).
    Pdf,
}

impl DocKind {
    /// Channel prefix used by the app's preload (`markdown:save`, `html:save`).
    pub fn prefix(self) -> &'static str {
        match self {
            DocKind::Markdown => "markdown",
            DocKind::Html => "html",
            DocKind::Docs => "docs",
            DocKind::Sheets => "sheets",
            DocKind::Slides => "slides",
            DocKind::Pdf => "pdf",
        }
    }

    /// Bundled renderer page for this editor.
    pub fn page(self) -> &'static str {
        match self {
            DocKind::Markdown => "markdown/index.html",
            DocKind::Html => "html/index.html",
            DocKind::Docs => "docs/index.html",
            DocKind::Sheets => "sheets/index.html",
            DocKind::Slides => "slides/index.html",
            DocKind::Pdf => "pdf/index.html",
        }
    }

    pub fn from_path(path: &Path) -> Option<DocKind> {
        let ext = path.extension()?.to_str()?.to_ascii_lowercase();
        match ext.as_str() {
            "md" | "markdown" | "txt" => Some(DocKind::Markdown),
            "html" | "htm" => Some(DocKind::Html),
            "docx" => Some(DocKind::Docs),
            "xlsx" | "xlsm" | "xls" | "csv" => Some(DocKind::Sheets),
            "pptx" => Some(DocKind::Slides),
            "pdf" => Some(DocKind::Pdf),
            _ => None,
        }
    }

    pub fn default_ext(self) -> &'static str {
        match self {
            DocKind::Markdown => "md",
            DocKind::Html => "html",
            DocKind::Docs => "docx",
            DocKind::Sheets => "xlsx",
            DocKind::Slides => "pptx",
            DocKind::Pdf => "pdf",
        }
    }
}

/// One open document window.
#[derive(Debug)]
pub struct DocWindow {
    pub kind: DocKind,
    /// Path opened or last saved; `None` for an untitled document.
    pub path: Option<PathBuf>,
    pub dirty: bool,
    /// The renderer finished its close-time save and the window may close.
    pub close_approved: bool,
    /// Latest HTML preview document (html editor only).
    pub preview: String,
    /// Docs: the renderer took its document (`docs:consume-pending-open`).
    pub consumed: bool,
}

/// UI preferences shared by every window, persisted as JSON.
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct Settings {
    /// `vi` or `en`: the two UI languages this build keeps.
    pub language: String,
    /// `light`, `dark` or `system`.
    pub theme: String,
    /// Markdown paper theme, stored as the renderer sends it.
    pub markdown_theme: Value,
    /// Last folder used by an open/save dialog.
    pub last_dir: Option<PathBuf>,
    /// macOS: new documents open as tabs of the focused document window.
    pub tabs: bool,
}

impl Default for Settings {
    fn default() -> Self {
        Settings {
            language: "vi".into(),
            theme: "system".into(),
            markdown_theme: Value::String("default".into()),
            last_dir: None,
            tabs: true,
        }
    }
}

pub struct AppState {
    pub docs: Mutex<HashMap<String, DocWindow>>,
    pub settings: Mutex<Settings>,
    next_id: AtomicU64,
    /// Close requests waiting for the renderer's close-save result, by window label.
    pub close_waiters: Mutex<HashMap<String, std::sync::mpsc::Sender<bool>>>,
    /// Docs close checks waiting for `docs:close-check-result` (dirty?), by window label.
    pub check_waiters: Mutex<HashMap<String, std::sync::mpsc::Sender<bool>>>,
    /// Start of the process, for the launch-time report.
    pub started: std::time::Instant,
    /// Document window that last had focus: new documents join its tab group.
    pub last_focused_doc: Mutex<Option<String>>,
    /// A Quit is walking the open documents; a second one waits for it.
    pub quitting: std::sync::atomic::AtomicBool,
    /// Word: save targets an MCP client asked for (`docs:save-to`), by window label.
    pub mcp_save_grants: Mutex<HashMap<String, HashSet<PathBuf>>>,
}

impl AppState {
    pub fn new(settings: Settings) -> Self {
        AppState {
            docs: Mutex::new(HashMap::new()),
            settings: Mutex::new(settings),
            next_id: AtomicU64::new(1),
            close_waiters: Mutex::new(HashMap::new()),
            check_waiters: Mutex::new(HashMap::new()),
            started: std::time::Instant::now(),
            last_focused_doc: Mutex::new(None),
            quitting: std::sync::atomic::AtomicBool::new(false),
            mcp_save_grants: Mutex::new(HashMap::new()),
        }
    }

    pub fn next_id(&self) -> u64 {
        self.next_id.fetch_add(1, Ordering::Relaxed)
    }
}

fn settings_path(app: &AppHandle) -> Option<PathBuf> {
    app.path()
        .app_config_dir()
        .ok()
        .map(|dir| dir.join("settings.json"))
}

pub fn load_settings(app: &AppHandle) -> Settings {
    let mut settings = settings_path(app)
        .and_then(|path| std::fs::read(path).ok())
        .and_then(|bytes| serde_json::from_slice::<Settings>(&bytes).ok())
        .unwrap_or_default();
    if settings.language != "vi" && settings.language != "en" {
        settings.language = "vi".into();
    }
    settings
}

pub fn save_settings(app: &AppHandle, settings: &Settings) {
    let Some(path) = settings_path(app) else {
        return;
    };
    if let Ok(bytes) = serde_json::to_vec_pretty(settings) {
        let _ = crate::files::write_atomic(&path, &bytes);
    }
}
