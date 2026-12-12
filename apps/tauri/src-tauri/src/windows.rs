//! Document windows: one window per document (the phase-1 stand-in for the
//! Electron shell's WebContentsView tabs), titles, close-with-save, and
//! app-wide theme/language broadcasts.

use std::path::{Path, PathBuf};
use std::time::Duration;

use serde_json::Value;
use tauri::{
    AppHandle, Emitter, EventTarget, Manager, WebviewUrl, WebviewWindow, WebviewWindowBuilder,
    WindowEvent,
};
use tauri_plugin_dialog::{DialogExt, MessageDialogButtons, MessageDialogResult};

use crate::files::file_name;
use crate::state::{save_settings, AppState, DocKind, DocWindow};
use crate::strings::{t, S};

pub fn lang(app: &AppHandle) -> String {
    app.state::<AppState>()
        .settings
        .lock()
        .unwrap()
        .language
        .clone()
}

/// Open a document window; an already-open path focuses its window instead.
pub fn open_document(
    app: &AppHandle,
    kind: DocKind,
    path: Option<PathBuf>,
) -> tauri::Result<WebviewWindow> {
    let state = app.state::<AppState>();
    if let Some(path) = &path {
        let existing = state
            .docs
            .lock()
            .unwrap()
            .iter()
            .find(|(_, doc)| doc.path.as_deref() == Some(path.as_path()))
            .map(|(label, _)| label.clone());
        if let Some(win) = existing.and_then(|label| app.get_webview_window(&label)) {
            let _ = win.set_focus();
            return Ok(win);
        }
    }
    let label = format!("doc-{}", state.next_id());
    state.docs.lock().unwrap().insert(
        label.clone(),
        DocWindow {
            kind,
            path: path.clone(),
            dirty: false,
            close_approved: false,
            preview: String::new(),
            consumed: false,
        },
    );
    let title = window_title(&lang(app), path.as_deref(), false);
    let (width, height) = window_size();
    let host = tab_host(app);
    #[allow(unused_mut)]
    let mut builder = WebviewWindowBuilder::new(app, &label, WebviewUrl::App(kind.page().into()))
        .title(title)
        .inner_size(width, height)
        .min_inner_size(640.0, 480.0)
        // a new tab shows once it joined its group, not first as a window
        .visible(host.is_none())
        // HTML5 drops must reach the editors (image drops); the Tauri file-drop
        // handler would swallow them
        .disable_drag_drop_handler();
    #[cfg(target_os = "macos")]
    if tabs_enabled(app) {
        builder = builder.tabbing_identifier(TAB_GROUP);
    }
    let built = builder.build();
    match &built {
        Ok(window) => {
            if let Some(scale) = layout_scale() {
                apply_layout_scale(window, scale);
            }
            if let Some(host) = host {
                join_tabs(app, host, window.clone());
            }
            crate::sidecar::open(app, &label, kind, path.as_deref());
        }
        Err(_) => {
            state.docs.lock().unwrap().remove(&label);
        }
    }
    built
}

#[cfg(target_os = "macos")]
const TAB_GROUP: &str = "vn.dtoffice.documents";

/// Tabs are on unless the user turned them off (View menu) or a measurement
/// run fixes the window size (a tab bar would take height from the page).
fn tabs_enabled(app: &AppHandle) -> bool {
    cfg!(target_os = "macos")
        && std::env::var_os("DTO_WINDOW_SIZE").is_none()
        && std::env::var("DTO_TABS").map_or(true, |v| v != "0")
        && app.state::<AppState>().settings.lock().unwrap().tabs
}

/// The document window a new document should join as a tab: the one that
/// last had focus, when it is still open and not full screen elsewhere.
fn tab_host(app: &AppHandle) -> Option<WebviewWindow> {
    if !tabs_enabled(app) {
        return None;
    }
    let label = app
        .state::<AppState>()
        .last_focused_doc
        .lock()
        .unwrap()
        .clone()?;
    app.get_webview_window(&label)
}

/// Add `tab` to `host`'s tab group (macOS native window tabs), then show it.
/// Whatever happens, the new window ends up visible and focused.
#[cfg(target_os = "macos")]
fn join_tabs(app: &AppHandle, host: WebviewWindow, tab: WebviewWindow) {
    use objc2_app_kit::{NSWindow, NSWindowOrderingMode};
    let fallback = tab.clone();
    let queued = app.run_on_main_thread(move || {
        if let (Ok(host_ptr), Ok(tab_ptr)) = (host.ns_window(), tab.ns_window()) {
            // SAFETY: both pointers are live NSWindows owned by tao, and this
            // runs on the main thread where AppKit may be called.
            unsafe {
                let host_ns = &*(host_ptr as *const NSWindow);
                let tab_ns = &*(tab_ptr as *const NSWindow);
                host_ns.addTabbedWindow_ordered(tab_ns, NSWindowOrderingMode::Above);
            }
        }
        let _ = tab.show();
        let _ = tab.set_focus();
    });
    if queued.is_err() {
        let _ = fallback.show();
    }
}

#[cfg(not(target_os = "macos"))]
fn join_tabs(_app: &AppHandle, _host: WebviewWindow, tab: WebviewWindow) {
    let _ = tab.show();
}

/// View > Open Documents in Tabs.
pub fn set_tabs(app: &AppHandle, on: bool) {
    let state = app.state::<AppState>();
    {
        let mut settings = state.settings.lock().unwrap();
        settings.tabs = on;
        save_settings(app, &settings);
    }
    if let Ok(menu) = crate::menu::build(app) {
        let _ = app.set_menu(menu);
    }
}

/// File > Quit (Cmd+Q): every document window gets its Save / Don't Save /
/// Cancel in turn; Cancel on any of them keeps the app running.
pub fn quit(app: &AppHandle) {
    use std::sync::atomic::Ordering;
    let state = app.state::<AppState>();
    if state.quitting.swap(true, Ordering::SeqCst) {
        return;
    }
    let mut labels: Vec<String> = state.docs.lock().unwrap().keys().cloned().collect();
    labels.sort_by_key(|l| {
        l.trim_start_matches("doc-")
            .parse::<u64>()
            .unwrap_or(u64::MAX)
    });
    for label in labels {
        if let Some(win) = app.get_webview_window(&label) {
            let _ = win.set_focus();
        }
        if !approve_close(app, &label) {
            state.quitting.store(false, Ordering::SeqCst);
            return;
        }
    }
    app.exit(0);
}

/// DTO_LAYOUT_SCALE=N (trial): lay the Word page out N times finer than it
/// shows, so WebKit's whole-pixel line heights land within 1/N px of
/// Chromium's (see sheets_macos::set_layout_scale).
fn layout_scale() -> Option<f64> {
    std::env::var("DTO_LAYOUT_SCALE")
        .ok()?
        .trim()
        .parse::<f64>()
        .ok()
        .filter(|z| (1.0..=8.0).contains(z) && *z != 1.0)
}

#[cfg(target_os = "macos")]
fn apply_layout_scale(window: &tauri::WebviewWindow, scale: f64) {
    let applied = window.with_webview(move |webview| {
        if let Err(err) = crate::sheets_macos::set_layout_scale(webview.inner(), scale) {
            eprintln!("[dt-office] layout scale {scale}: {err}");
        }
    });
    if let Err(err) = applied {
        eprintln!("[dt-office] layout scale {scale}: {err}");
    }
}

/// Elsewhere only page zoom: the CSS viewport shrinks N times, so this is for
/// measurement runs with an N times larger window (DTO_WINDOW_SIZE).
#[cfg(not(target_os = "macos"))]
fn apply_layout_scale(window: &tauri::WebviewWindow, scale: f64) {
    if let Err(err) = window.set_zoom(scale) {
        eprintln!("[dt-office] layout scale {scale}: {err}");
    }
}

/// Document window size; DTO_WINDOW_SIZE=WxH overrides it for measurement
/// runs (the Word truths are probed at 1360x1500, where width-fit is 100%).
fn window_size() -> (f64, f64) {
    std::env::var("DTO_WINDOW_SIZE")
        .ok()
        .and_then(|v| {
            let (w, h) = v.split_once('x')?;
            Some((w.trim().parse().ok()?, h.trim().parse().ok()?))
        })
        .filter(|(w, h): &(f64, f64)| *w >= 400.0 && *h >= 300.0)
        .unwrap_or((1200.0, 850.0))
}

pub fn open_or_report(app: &AppHandle, kind: DocKind, path: Option<PathBuf>) {
    if let Err(err) = open_document(app, kind, path) {
        eprintln!("[dt-office] could not open window: {err}");
    }
}

/// Open a path routed by its extension, or explain why it cannot open.
pub fn open_path(app: &AppHandle, path: PathBuf) {
    match DocKind::from_path(&path) {
        Some(kind) => open_or_report(app, kind, Some(path)),
        None => {
            app.dialog()
                .message(t(&lang(app), S::UnsupportedFile))
                .title("DT Office")
                .show(|_| {});
        }
    }
}

/// Open dialog for every kind this build hosts; must run off the main thread (blocking dialog).
pub fn pick_and_open(app: &AppHandle) {
    let l = lang(app);
    let mut dialog = app.dialog().file().add_filter(
        t(&l, S::FilterDocuments),
        &[
            "docx", "xlsx", "xlsm", "xls", "csv", "pptx", "pdf", "md", "markdown", "html", "htm",
        ],
    );
    if let Some(dir) = last_dir(app) {
        dialog = dialog.set_directory(dir);
    }
    let Some(picked) = dialog.blocking_pick_files() else {
        return;
    };
    for file in picked {
        if let Ok(path) = file.into_path() {
            remember_dir(app, &path);
            open_path(app, path);
        }
    }
}

pub fn last_dir(app: &AppHandle) -> Option<PathBuf> {
    let state = app.state::<AppState>();
    let remembered = state.settings.lock().unwrap().last_dir.clone();
    remembered
        .filter(|d| d.is_dir())
        .or_else(|| app.path().document_dir().ok())
}

pub fn remember_dir(app: &AppHandle, path: &Path) {
    let Some(dir) = path.parent() else { return };
    let state = app.state::<AppState>();
    let mut settings = state.settings.lock().unwrap();
    settings.last_dir = Some(dir.to_path_buf());
    save_settings(app, &settings);
}

pub fn window_title(lang: &str, path: Option<&Path>, dirty: bool) -> String {
    let name = path
        .map(file_name)
        .unwrap_or_else(|| t(lang, S::Untitled).to_string());
    let mark = if dirty { "● " } else { "" };
    format!("{mark}{name} — DT Office")
}

pub fn refresh_title(app: &AppHandle, label: &str) {
    let state = app.state::<AppState>();
    let title = {
        let docs = state.docs.lock().unwrap();
        let Some(doc) = docs.get(label) else { return };
        window_title(&lang(app), doc.path.as_deref(), doc.dirty)
    };
    if let Some(win) = app.get_webview_window(label) {
        let _ = win.set_title(&title);
    }
}

pub fn focused(app: &AppHandle) -> Option<WebviewWindow> {
    app.webview_windows()
        .into_values()
        .find(|w| w.is_focused().unwrap_or(false))
}

/// Emit a preload channel event (`<prefix>:<name>`) to one window. The payload
/// is the listener's argument list, as the Electron `webContents.send` had it.
pub fn emit_channel(app: &AppHandle, label: &str, channel: &str, args: Vec<Value>) {
    let _ = app.emit_to(
        EventTarget::webview_window(label),
        &crate::ipc::event_name(channel),
        args,
    );
}

/// Menu command for the focused document window (`save-request`, `print-request`...).
pub fn send_to_focused_doc(app: &AppHandle, name: &str, args: Vec<Value>) {
    let Some(win) = focused(app) else { return };
    let label = win.label().to_string();
    let kind = {
        let state = app.state::<AppState>();
        let docs = state.docs.lock().unwrap();
        docs.get(&label).map(|d| d.kind)
    };
    match kind {
        // the Word editor takes its menu commands on one channel (MenuCommand)
        Some(DocKind::Docs) => {
            let command = match (name, args.first().and_then(Value::as_str)) {
                ("save-request", Some("saveAs")) => "save-as",
                ("save-request", _) => "save",
                ("export-request", Some("pdf")) => "export-pdf",
                ("print-request", _) => "print",
                _ => return,
            };
            emit_channel(app, &label, "menu:command", vec![command.into()]);
        }
        Some(kind) if crate::sidecar::hosts(kind) => {
            let command = match (name, args.first().and_then(Value::as_str)) {
                ("save-request", Some("saveAs")) => "save-as",
                ("save-request", _) => "save",
                ("export-request", Some("pdf")) => "export-pdf",
                ("print-request", _) => "print",
                _ => return,
            };
            crate::sidecar::menu(app, &label, command);
        }
        Some(kind) => emit_channel(app, &label, &format!("{}:{name}", kind.prefix()), args),
        None => {}
    }
}

fn broadcast(app: &AppHandle, channel: &str, args: Vec<Value>) {
    for label in app.webview_windows().into_keys() {
        emit_channel(app, &label, channel, args.clone());
    }
}

pub fn set_theme(app: &AppHandle, theme: &str) {
    if !matches!(theme, "light" | "dark" | "system") {
        return;
    }
    {
        let state = app.state::<AppState>();
        let mut settings = state.settings.lock().unwrap();
        settings.theme = theme.to_string();
        save_settings(app, &settings);
    }
    broadcast(app, "app:theme-changed", vec![theme.into()]);
    rebuild_menu(app);
}

pub fn set_language(app: &AppHandle, lang_code: &str) {
    if !matches!(lang_code, "vi" | "en") {
        return;
    }
    {
        let state = app.state::<AppState>();
        let mut settings = state.settings.lock().unwrap();
        settings.language = lang_code.to_string();
        save_settings(app, &settings);
    }
    broadcast(app, "app:language-changed", vec![lang_code.into()]);
    rebuild_menu(app);
    let labels: Vec<String> = app
        .state::<AppState>()
        .docs
        .lock()
        .unwrap()
        .keys()
        .cloned()
        .collect();
    for label in labels {
        refresh_title(app, &label);
    }
}

pub fn rebuild_menu(app: &AppHandle) {
    if let Ok(menu) = crate::menu::build(app) {
        let _ = app.set_menu(menu);
    }
}

/// Window lifecycle: a dirty document asks Save / Don't Save / Cancel first.
pub fn on_window_event(window: &tauri::Window, event: &WindowEvent) {
    let app = window.app_handle().clone();
    let label = window.label().to_string();
    match event {
        WindowEvent::CloseRequested { api, .. } => {
            let state = app.state::<AppState>();
            // the Word editor keeps its dirty state to itself: ask it first
            let must_ask = {
                let docs = state.docs.lock().unwrap();
                docs.get(&label).is_some_and(|d| {
                    !d.close_approved
                        && (d.kind == DocKind::Docs || crate::sidecar::hosts(d.kind) || d.dirty)
                })
            };
            if must_ask {
                api.prevent_close();
                std::thread::spawn(move || {
                    if approve_close(&app, &label) {
                        if let Some(win) = app.get_webview_window(&label) {
                            let _ = win.close();
                        }
                    }
                });
            }
        }
        WindowEvent::Focused(true) => {
            let state = app.state::<AppState>();
            let kind = state.docs.lock().unwrap().get(&label).map(|d| d.kind);
            if let Some(kind) = kind {
                if crate::sidecar::knows(kind) {
                    crate::sidecar::focused(&label);
                }
                *state.last_focused_doc.lock().unwrap() = Some(label);
            }
        }
        WindowEvent::Destroyed => {
            let state = app.state::<AppState>();
            let removed = state.docs.lock().unwrap().remove(&label);
            if removed.is_some_and(|d| crate::sidecar::knows(d.kind))
                || label == crate::ai_settings::LABEL
            {
                crate::sidecar::closed(&label);
            }
            state.mcp_save_grants.lock().unwrap().remove(&label);
            state.close_waiters.lock().unwrap().remove(&label);
            state.check_waiters.lock().unwrap().remove(&label);
            let mut last = state.last_focused_doc.lock().unwrap();
            if last.as_deref() == Some(label.as_str()) {
                *last = None;
            }
            crate::docx_password::forget(&label);
        }
        _ => {}
    }
}

/// Decide whether the document window `label` may close, asking Save /
/// Don't Save / Cancel when it has unsaved edits. The Word editor is asked
/// for its dirty state first (`docs:close-check` → `close-check-result`); a
/// renderer that does not answer counts as dirty, so nothing closes unasked.
/// An approved close drops the document's crash-recovery copy: its edits
/// were saved or deliberately discarded. Blocks: call off the main thread.
pub fn approve_close(app: &AppHandle, label: &str) -> bool {
    let state = app.state::<AppState>();
    let Some((kind, dirty, approved)) = state
        .docs
        .lock()
        .unwrap()
        .get(label)
        .map(|d| (d.kind, d.dirty, d.close_approved))
    else {
        return true;
    };
    if approved {
        return true;
    }
    if crate::sidecar::hosts(kind) {
        let ok = crate::sidecar::approve_close(label);
        if ok {
            if let Some(doc) = state.docs.lock().unwrap().get_mut(label) {
                doc.close_approved = true;
            }
        }
        return ok;
    }
    let dirty = if kind == DocKind::Docs {
        let (tx, rx) = std::sync::mpsc::channel();
        state
            .check_waiters
            .lock()
            .unwrap()
            .insert(label.to_string(), tx);
        emit_channel(app, label, "docs:close-check", vec![]);
        rx.recv_timeout(Duration::from_secs(3)).unwrap_or(true)
    } else {
        dirty
    };
    if dirty && !confirm_close(app, label, kind) {
        return false;
    }
    let path = {
        let mut docs = state.docs.lock().unwrap();
        let Some(doc) = docs.get_mut(label) else {
            return true;
        };
        doc.close_approved = true;
        doc.path.clone().filter(|_| doc.kind == DocKind::Docs)
    };
    if let Some(path) = path {
        crate::recovery::clear(app, &path);
    }
    true
}

/// Save / Don't Save / Cancel; true when the window may close.
fn confirm_close(app: &AppHandle, label: &str, kind: DocKind) -> bool {
    let l = lang(app);
    let Some(win) = app.get_webview_window(label) else {
        return true;
    };
    let answer = app
        .dialog()
        .message(t(&l, S::UnsavedBody))
        .title(t(&l, S::UnsavedTitle))
        .parent(&win)
        .buttons(MessageDialogButtons::YesNoCancelCustom(
            t(&l, S::SaveButton).into(),
            t(&l, S::DontSaveButton).into(),
            t(&l, S::CancelButton).into(),
        ))
        .blocking_show_with_result();
    match answer {
        MessageDialogResult::Yes => request_close_save(app, label, kind),
        MessageDialogResult::Custom(text) if text == t(&l, S::SaveButton) => {
            request_close_save(app, label, kind)
        }
        MessageDialogResult::No => true,
        MessageDialogResult::Custom(text) if text == t(&l, S::DontSaveButton) => true,
        _ => false,
    }
}

/// Ask the renderer to save (it may show Save As) and wait for its verdict.
fn request_close_save(app: &AppHandle, label: &str, kind: DocKind) -> bool {
    let (tx, rx) = std::sync::mpsc::channel();
    app.state::<AppState>()
        .close_waiters
        .lock()
        .unwrap()
        .insert(label.to_string(), tx);
    emit_channel(
        app,
        label,
        &format!("{}:close-save-request", kind.prefix()),
        vec![],
    );
    // generous: the renderer may be waiting on a Save As dialog
    rx.recv_timeout(Duration::from_secs(600)).unwrap_or(false)
}
