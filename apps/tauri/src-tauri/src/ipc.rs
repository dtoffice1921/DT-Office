//! The Rust half of the IPC compatibility layer.
//!
//! The renderers keep calling their preload API (`window.markdownApi.save()`),
//! the preload keeps calling `ipcRenderer.invoke('markdown:save', ...)`, and the
//! JS shim turns that into `invoke('ipc_invoke', { channel, args })`. This
//! module answers those channels. A channel nobody ported yet fails loudly
//! with its name instead of hanging or returning a silent default.

use std::path::{Path, PathBuf};

use base64::Engine as _;
use serde_json::{json, Value};
use tauri::{AppHandle, Manager, WebviewWindow};
use tauri_plugin_dialog::DialogExt;
use tauri_plugin_opener::OpenerExt;

use crate::files::{file_name, mime_for, safe_name, write_atomic};
use crate::pdf::{self, Output};
use crate::state::{save_settings, AppState, DocKind};
use crate::strings::{t, S};
use crate::windows;

/// Event name a preload channel travels under (Tauri allows `a-z0-9-/:_`).
pub fn event_name(channel: &str) -> String {
    let safe: String = channel
        .chars()
        .map(|c| {
            if c.is_ascii_alphanumeric() || matches!(c, '-' | '/' | ':' | '_') {
                c
            } else {
                '_'
            }
        })
        .collect();
    format!("eipc/{safe}")
}

type IpcResult = Result<Value, String>;

fn arg(args: &[Value], index: usize) -> &Value {
    args.get(index).unwrap_or(&Value::Null)
}

fn not_ported(channel: &str) -> IpcResult {
    if std::env::var_os("DTO_DEBUG").is_some() {
        eprintln!("[dt-office] not ported: {channel}");
    }
    Err(format!(
        "tauri-compat: channel '{channel}' is not ported to the Tauri build yet"
    ))
}

#[tauri::command]
pub async fn ipc_invoke(
    app: AppHandle,
    window: WebviewWindow,
    channel: String,
    args: Vec<Value>,
) -> IpcResult {
    if !crate::perf::enabled() {
        return dispatch(&app, &window, &channel, &args).await;
    }
    let started = std::time::Instant::now();
    let result = dispatch(&app, &window, &channel, &args).await;
    crate::perf::log(&format!(
        "rust channel={channel} ms={} ok={}",
        started.elapsed().as_millis(),
        result.is_ok()
    ));
    result
}

/// Fire-and-forget channels (`ipcRenderer.send`).
#[tauri::command]
pub async fn ipc_send(app: AppHandle, window: WebviewWindow, channel: String, args: Vec<Value>) {
    let kind = doc_kind(&app, window.label());
    let hosted = kind.is_some_and(crate::sidecar::hosts)
        // the Word editor's MCP bridge answers the live MCP server in the sidecar
        || (kind == Some(DocKind::Docs) && channel.starts_with("docs:mcp-"))
        || crate::sidecar::serves_ai(&channel);
    if hosted && crate::sidecar::send(&app, window.label(), &channel, &args) {
        return;
    }
    if let Err(err) = dispatch(&app, &window, &channel, &args).await {
        eprintln!("[dt-office] send {channel}: {err}");
    }
}

/// Launcher: open the Markdown/HTML picker.
#[tauri::command]
pub async fn open_document_dialog(app: AppHandle) {
    windows::pick_and_open(&app);
}

/// Launcher: a new untitled document (`markdown` or `html`).
#[tauri::command]
pub fn new_document(app: AppHandle, kind: String) -> Result<(), String> {
    let kind = match kind.as_str() {
        "markdown" => DocKind::Markdown,
        "html" => DocKind::Html,
        "docs" => DocKind::Docs,
        "sheets" => DocKind::Sheets,
        "slides" => DocKind::Slides,
        _ => return Err(format!("unknown document kind '{kind}'")),
    };
    windows::open_document(&app, kind, None)
        .map(|_| ())
        .map_err(|e| e.to_string())
}

/// Milliseconds since process start, reported by the renderer once it painted
/// (the launch-time measurement in tools/tauri/measure-mac.sh).
#[tauri::command]
pub fn report_ready(app: AppHandle, window: WebviewWindow) -> u128 {
    let ms = app.state::<AppState>().started.elapsed().as_millis();
    if std::env::var_os("DTO_REPORT_READY").is_some() {
        println!("DTO_READY window={} ms={ms}", window.label());
    }
    if smoke_mode() {
        // the Word editor runs its own headless export (docs:consume-headless-export)
        if let Some(kind) = doc_kind(&app, window.label()).filter(|k| *k != DocKind::Docs) {
            let label = window.label().to_string();
            std::thread::spawn(move || {
                // give the editor time to load and lay out the document
                std::thread::sleep(std::time::Duration::from_secs(3));
                windows::emit_channel(
                    &app,
                    &label,
                    &format!("{}:export-request", kind.prefix()),
                    vec![json!("pdf")],
                );
            });
        }
    }
    ms
}

/// Unattended PDF smoke test (CI): each opened document exports itself to
/// DTO_EXPORT_DIR once it is ready, then the app exits with the outcome.
fn smoke_mode() -> bool {
    std::env::var_os("DTO_SMOKE_EXPORT").is_some() && std::env::var_os("DTO_EXPORT_DIR").is_some()
}

fn finish_smoke(app: &AppHandle, outcome: &Result<PathBuf, String>) {
    if !smoke_mode() {
        return;
    }
    match outcome {
        Ok(path) => println!("DTO_EXPORTED {}", path.display()),
        Err(error) => println!("DTO_EXPORT_FAILED {error}"),
    }
    let app = app.clone();
    let code = i32::from(outcome.is_err());
    std::thread::spawn(move || {
        std::thread::sleep(std::time::Duration::from_millis(300));
        app.exit(code);
    });
}

fn doc_kind(app: &AppHandle, label: &str) -> Option<DocKind> {
    let state = app.state::<AppState>();
    let docs = state.docs.lock().unwrap();
    docs.get(label).map(|d| d.kind)
}

fn doc_path(app: &AppHandle, label: &str) -> Option<PathBuf> {
    let state = app.state::<AppState>();
    let docs = state.docs.lock().unwrap();
    docs.get(label).and_then(|d| d.path.clone())
}

async fn dispatch(
    app: &AppHandle,
    window: &WebviewWindow,
    channel: &str,
    args: &[Value],
) -> IpcResult {
    let label = window.label().to_string();
    // app-wide channels first
    match channel {
        "app:get-language" => {
            return Ok(json!(
                app.state::<AppState>().settings.lock().unwrap().language
            ))
        }
        "app:get-theme" => {
            return Ok(json!(
                app.state::<AppState>().settings.lock().unwrap().theme
            ))
        }
        "app:get-document-theme" => return Ok(json!("follow")),
        "app:get-auto-save-default" => return Ok(json!({ "on": false, "updatedAt": 0 })),
        "home:open-path" => {
            if let Some(path) = arg(args, 0).as_str() {
                windows::open_path(app, PathBuf::from(path));
            }
            return Ok(Value::Null);
        }
        "app:open-dropped-files" => {
            for path in arg(args, 0).as_array().into_iter().flatten() {
                if let Some(path) = path.as_str() {
                    windows::open_path(app, PathBuf::from(path));
                }
            }
            return Ok(Value::Null);
        }
        "ai:open-model-settings" => {
            crate::ai_settings::open(app)?;
            return Ok(Value::Null);
        }
        // skills live in the home window of the Electron build, which the
        // Lite build does not have
        "ai:open-skills-settings" => return Ok(Value::Null),
        _ if crate::sidecar::serves_ai(channel) => {
            return match crate::sidecar::invoke(app, &label, channel, args).await {
                Some(result) => result,
                None => not_ported(channel),
            };
        }
        _ => {}
    }

    let Some(kind) = doc_kind(app, &label) else {
        return not_ported(channel);
    };
    // Sheets, Slides and PDF: their Electron main-process code answers, in
    // the Node sidecar
    if crate::sidecar::hosts(kind) {
        return match crate::sidecar::invoke(app, &label, channel, args).await {
            Some(result) => result,
            None => not_ported(channel),
        };
    }
    if kind == DocKind::Docs {
        match channel {
            "win:new" => {
                let path = arg(args, 0).as_str().map(PathBuf::from);
                return crate::docs::open_window(app, path);
            }
            "win:focus" => return Ok(Value::Null),
            "win:list" => return Ok(json!([])),
            "app:get-author-name" => return Ok(json!("")),
            "dto-probe:config" => return Ok(crate::docs::probe_config()),
            "dto-probe:log" => {
                eprintln!("[dto-probe] {}", arg(args, 0).as_str().unwrap_or_default());
                return Ok(Value::Null);
            }
            "dto-probe:result" => return crate::docs::probe_result(app, arg(args, 0)),
            _ => {}
        }
        if let Some(op) = channel.strip_prefix("docs:") {
            if let Some(result) = crate::docs::dispatch(app, window, op, args).await {
                return result;
            }
        }
    }
    let Some(op) = channel
        .strip_prefix(kind.prefix())
        .and_then(|s| s.strip_prefix(':'))
    else {
        return not_ported(channel);
    };

    match op {
        "consume-pending" => Ok(doc_path(app, &label)
            .map(|p| json!(p.to_string_lossy()))
            .unwrap_or(Value::Null)),
        "consume-headless-export" => Ok(Value::Null),
        "read-file" => {
            let requested = arg(args, 0).as_str().map(PathBuf::from);
            match (requested, doc_path(app, &label)) {
                (Some(req), Some(own)) if req == own => std::fs::read_to_string(&own)
                    .map(|s| json!(s))
                    .map_err(|e| e.to_string()),
                _ => Err(format!("{}: path not granted to this view", kind.prefix())),
            }
        }
        "save" => save(app, window, kind, arg(args, 0)).await,
        "dirty-changed" => {
            let dirty = arg(args, 0).as_bool() == Some(true);
            if let Some(doc) = app.state::<AppState>().docs.lock().unwrap().get_mut(&label) {
                doc.dirty = dirty;
            }
            windows::refresh_title(app, &label);
            Ok(Value::Null)
        }
        "close-save-result" => {
            let ok = arg(args, 0).as_bool() == Some(true);
            if let Some(tx) = app
                .state::<AppState>()
                .close_waiters
                .lock()
                .unwrap()
                .remove(&label)
            {
                let _ = tx.send(ok);
            }
            Ok(Value::Null)
        }
        "save-request-ack"
        | "read-text-result"
        | "ack-file-changed-on-disk"
        | "headless-export-done" => Ok(Value::Null),
        "provisional-title" => {
            if doc_path(app, &label).is_none() {
                if let Some(title) = arg(args, 0).as_str() {
                    let clean: String = title.split_whitespace().collect::<Vec<_>>().join(" ");
                    if !clean.is_empty() {
                        let _ = window.set_title(&format!("{clean} — DT Office"));
                    }
                }
            }
            Ok(Value::Null)
        }
        "export-pdf" => export_pdf(app, window, kind, arg(args, 0)).await,
        "print-html" => {
            let html = arg(args, 0)
                .get("html")
                .and_then(Value::as_str)
                .unwrap_or_default();
            match pdf::render(
                app,
                html.to_string(),
                Output::Dialog {
                    parent: label.clone(),
                },
            )
            .await
            {
                Ok(true) => Ok(json!({ "ok": true })),
                Ok(false) => Ok(json!({ "ok": true, "canceled": true })),
                Err(error) => Ok(json!({ "ok": false, "error": error })),
            }
        }
        "export-docx" if kind == DocKind::Markdown => {
            export_docx_bytes(app, window, arg(args, 0)).await
        }
        "read-image" => Ok(read_image(app, &label, arg(args, 0))),
        // ---- html live preview (document already carries its <base>, see the JS shim) ----
        "preview-update" => {
            if let Some(text) = arg(args, 0).as_str() {
                if let Some(doc) = app.state::<AppState>().docs.lock().unwrap().get_mut(&label) {
                    doc.preview = text.to_string();
                }
            }
            Ok(Value::Null)
        }
        "preview-info" => Ok(json!({ "url": format!("html-preview://view-{label}/") })),
        "present-fullscreen" => {
            let on = arg(args, 0).as_bool() == Some(true);
            #[cfg(target_os = "macos")]
            let _ = window.set_simple_fullscreen(on);
            #[cfg(not(target_os = "macos"))]
            let _ = window.set_fullscreen(on);
            Ok(Value::Null)
        }
        "present-new-tab" => Ok(json!(false)),
        // ---- markdown settings and wiki (wiki index is not ported: empty answers) ----
        "get-theme" => Ok(app
            .state::<AppState>()
            .settings
            .lock()
            .unwrap()
            .markdown_theme
            .clone()),
        "set-theme" => {
            let state = app.state::<AppState>();
            let mut settings = state.settings.lock().unwrap();
            settings.markdown_theme = arg(args, 0).clone();
            save_settings(app, &settings);
            Ok(settings.markdown_theme.clone())
        }
        "get-image-host" => Ok(Value::Null),
        "take-wiki-fragment" => Ok(json!("")),
        "remember-wiki-fragment" => Ok(Value::Null),
        "resolve-wiki-links" => Ok(json!({})),
        "list-wiki-notes" | "wiki-backlinks" | "wiki-tags" | "wiki-heads" => Ok(json!([])),
        "wiki-graph" => Ok(json!({ "nodes": [], "edges": [], "truncated": false })),
        _ => not_ported(channel),
    }
}

fn save_dialog(
    app: &AppHandle,
    window: &WebviewWindow,
    default_name: &str,
    filter_name: &str,
    exts: &[&str],
    current: Option<&Path>,
) -> Option<PathBuf> {
    let mut dialog = app
        .dialog()
        .file()
        .set_parent(window)
        .set_file_name(default_name)
        .add_filter(filter_name, exts);
    let dir = current
        .and_then(Path::parent)
        .map(Path::to_path_buf)
        .or_else(|| windows::last_dir(app));
    if let Some(dir) = dir {
        dialog = dialog.set_directory(dir);
    }
    let picked = dialog.blocking_save_file()?.into_path().ok()?;
    windows::remember_dir(app, &picked);
    Some(picked)
}

async fn save(
    app: &AppHandle,
    window: &WebviewWindow,
    kind: DocKind,
    request: &Value,
) -> IpcResult {
    let label = window.label().to_string();
    let Some(text) = request.get("text").and_then(Value::as_str) else {
        return Ok(json!({ "ok": false, "error": format!("{}: bad save request", kind.prefix()) }));
    };
    let save_as = request.get("mode").and_then(Value::as_str) == Some("saveAs");
    let current = doc_path(app, &label);
    let target = match (&current, save_as) {
        (Some(path), false) => path.clone(),
        _ => {
            let lang = windows::lang(app);
            let base = request
                .get("defaultName")
                .or_else(|| request.get("suggestedName"))
                .and_then(Value::as_str)
                .map(|n| safe_name(n, t(&lang, S::Untitled)))
                .or_else(|| current.as_deref().map(file_name))
                .unwrap_or_else(|| t(&lang, S::Untitled).to_string());
            let ext = kind.default_ext();
            let name = if Path::new(&base).extension().is_some() {
                base
            } else {
                format!("{base}.{ext}")
            };
            let (filter, exts): (&str, &[&str]) = match kind {
                DocKind::Markdown => (t(&lang, S::FilterMarkdown), &["md", "markdown"]),
                DocKind::Html => (t(&lang, S::FilterHtml), &["html", "htm"]),
                DocKind::Docs => (t(&lang, S::FilterWord), &["docx"]),
                DocKind::Sheets => (t(&lang, S::FilterExcel), &["xlsx"]),
                DocKind::Slides => (t(&lang, S::FilterPowerPoint), &["pptx"]),
                DocKind::Pdf => (t(&lang, S::FilterPdf), &["pdf"]),
            };
            match save_dialog(app, window, &name, filter, exts, current.as_deref()) {
                Some(path) => path,
                None => return Ok(json!({ "ok": true, "canceled": true })),
            }
        }
    };
    if let Err(err) = write_atomic(&target, text.as_bytes()) {
        return Ok(json!({ "ok": false, "error": err.to_string() }));
    }
    if let Some(doc) = app.state::<AppState>().docs.lock().unwrap().get_mut(&label) {
        doc.path = Some(target.clone());
        doc.dirty = false;
    }
    windows::refresh_title(app, &label);
    Ok(json!({ "ok": true, "path": target.to_string_lossy() }))
}

async fn export_pdf(
    app: &AppHandle,
    window: &WebviewWindow,
    kind: DocKind,
    request: &Value,
) -> IpcResult {
    let Some(html) = request.get("html").and_then(Value::as_str) else {
        return Ok(
            json!({ "ok": false, "error": format!("{}: bad export request", kind.prefix()) }),
        );
    };
    let lang = windows::lang(app);
    let base = request
        .get("suggestedName")
        .and_then(Value::as_str)
        .map(|n| safe_name(n, t(&lang, S::Untitled)))
        .unwrap_or_else(|| t(&lang, S::Untitled).to_string());
    let current = doc_path(app, window.label());
    // DTO_EXPORT_DIR: unattended export (CI smoke test) writes without a dialog
    let target = match std::env::var_os("DTO_EXPORT_DIR") {
        Some(dir) => PathBuf::from(dir).join(format!("{base}.pdf")),
        None => match save_dialog(
            app,
            window,
            &format!("{base}.pdf"),
            "PDF",
            &["pdf"],
            current.as_deref(),
        ) {
            Some(path) => path,
            None => return Ok(json!({ "ok": true, "canceled": true })),
        },
    };
    let rendered = pdf::render(app, html.to_string(), Output::File(target.clone())).await;
    finish_smoke(app, &rendered.clone().map(|_| target.clone()));
    match rendered {
        Ok(_) => {
            if std::env::var_os("DTO_EXPORT_DIR").is_none() {
                let _ = app
                    .opener()
                    .open_path(target.to_string_lossy(), None::<&str>);
            }
            Ok(json!({ "ok": true, "path": target.to_string_lossy() }))
        }
        Err(error) => {
            Ok(json!({ "ok": false, "error": format!("{}: {error}", t(&lang, S::ExportFailed)) }))
        }
    }
}

/// Markdown → Word: the renderer already built the .docx; only the bytes land here.
async fn export_docx_bytes(app: &AppHandle, window: &WebviewWindow, request: &Value) -> IpcResult {
    if request.get("mode").and_then(Value::as_str) == Some("openInDocs") {
        return Ok(json!({ "ok": false, "error": "Docs is not part of the phase-1 Tauri build" }));
    }
    let Some(bytes) = request
        .get("base64")
        .and_then(Value::as_str)
        .and_then(|b| base64::engine::general_purpose::STANDARD.decode(b).ok())
    else {
        return Ok(json!({ "ok": false, "error": "markdown: bad export request" }));
    };
    let lang = windows::lang(app);
    let base = request
        .get("suggestedName")
        .and_then(Value::as_str)
        .map(|n| safe_name(n, t(&lang, S::Untitled)))
        .unwrap_or_else(|| t(&lang, S::Untitled).to_string());
    let current = doc_path(app, window.label());
    let Some(target) = save_dialog(
        app,
        window,
        &format!("{base}.docx"),
        "Word",
        &["docx"],
        current.as_deref(),
    ) else {
        return Ok(json!({ "ok": true, "canceled": true }));
    };
    match std::fs::write(&target, bytes) {
        Ok(()) => Ok(json!({ "ok": true, "path": target.to_string_lossy() })),
        Err(err) => Ok(json!({ "ok": false, "error": err.to_string() })),
    }
}

/// Local image as base64 (used by the Word export to embed pictures).
fn read_image(app: &AppHandle, label: &str, src: &Value) -> Value {
    let Some(src) = src.as_str() else {
        return Value::Null;
    };
    if src.starts_with("http:") || src.starts_with("https:") || src.starts_with("data:") {
        return Value::Null;
    }
    let bare = src
        .strip_prefix("md-asset://")
        .map(|rest| rest.strip_prefix("local").unwrap_or(rest));
    let decoded = crate::files::percent_decode(bare.unwrap_or(src));
    let raw = PathBuf::from(&decoded);
    let path = if raw.is_absolute() {
        raw
    } else {
        match doc_path(app, label).as_deref().and_then(Path::parent) {
            Some(dir) => dir.join(raw),
            None => return Value::Null,
        }
    };
    let mime = mime_for(&path);
    if !matches!(mime, "image/png" | "image/jpeg" | "image/gif") {
        return Value::Null;
    }
    match std::fs::read(&path) {
        Ok(bytes) => json!({
            "base64": base64::engine::general_purpose::STANDARD.encode(bytes),
            "mime": mime,
        }),
        Err(_) => Value::Null,
    }
}
