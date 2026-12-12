//! The Node sidecar (apps/tauri/sidecar): the Sheets, Slides and PDF
//! main-process modules of the Electron build, run unchanged by the bundled
//! Node behind an `electron` stand-in.
//!
//! It starts the first time one of those windows opens. Each such window is
//! one fake WebContents there; IPC channels the Rust side does not answer
//! itself are forwarded (`invoke`), and what the modules send back reaches the
//! window as the usual `eipc/<channel>` events. Dialogs, opening files and
//! window changes come back as `call`s, answered here.
//!
//! Protocol: newline-delimited JSON on the child's stdin/stdout, described in
//! apps/tauri/sidecar/host.ts.

use std::collections::HashMap;
use std::io::{BufRead, BufReader, Write};
use std::path::{Path, PathBuf};
use std::process::{ChildStdin, Command, Stdio};
use std::sync::atomic::{AtomicBool, AtomicU64, Ordering};
use std::sync::{Arc, Mutex};

use serde_json::{json, Value};
use tauri::{AppHandle, Manager};
use tauri_plugin_dialog::{
    DialogExt, MessageDialogButtons, MessageDialogKind, MessageDialogResult,
};
use tauri_plugin_opener::OpenerExt;

use crate::state::{AppState, DocKind};
use crate::windows;

type Reply = Result<Value, String>;

pub struct Sidecar {
    stdin: Mutex<ChildStdin>,
    pending: Mutex<HashMap<u64, tokio::sync::oneshot::Sender<Reply>>>,
    next_id: AtomicU64,
    alive: AtomicBool,
}

static RUNNING: Mutex<Option<Arc<Sidecar>>> = Mutex::new(None);
/// Starting failed once (no Node in this build): do not retry on every call.
static UNAVAILABLE: AtomicBool = AtomicBool::new(false);

/// Editors whose main-process half lives in the sidecar.
pub fn hosts(kind: DocKind) -> bool {
    matches!(kind, DocKind::Sheets | DocKind::Slides | DocKind::Pdf)
}

/// Windows the sidecar keeps a WebContents for: every editor. The hosted ones
/// run there; the Word editor is driven by the live MCP server
/// (`docs:mcp-*`), and all of them use the AI code there (`ai:*`).
pub fn knows(_kind: DocKind) -> bool {
    true
}

/// Channels the sidecar answers for any window: the Electron AI code.
pub fn serves_ai(channel: &str) -> bool {
    ["ai:", "project:", "kb:"].iter().any(|p| channel.starts_with(p))
}

/// A window that is not a document (the AI settings window).
pub fn observe(app: &AppHandle, label: &str) {
    if let Some(sidecar) = get(app) {
        sidecar.write(&json!({ "t": "open", "win": label, "kind": "window", "path": null }));
    }
}

/// The socket the live MCP server listens on (the `genoffice mcp` launcher
/// of this app finds it at the same place).
pub fn live_socket(app: &AppHandle) -> Option<PathBuf> {
    app.path()
        .app_data_dir()
        .ok()
        .map(|dir| dir.join("live-mcp.sock"))
}

/// Start the document engine with the app, so MCP clients reach the open
/// documents before any Sheets, Slides or PDF window exists.
pub fn start_early(app: &AppHandle) {
    let app = app.clone();
    std::thread::spawn(move || {
        let _ = get(&app);
    });
}

fn debug() -> bool {
    std::env::var_os("DTO_DEBUG").is_some()
}

/// Where the bundled Node half lives: `Contents/Resources` in the app, or the
/// staged `node-resources` of a development checkout.
fn resource_root(app: &AppHandle) -> Option<PathBuf> {
    if let Some(dir) = std::env::var_os("DTO_NODE_RESOURCES") {
        return Some(PathBuf::from(dir));
    }
    let bundled = app.path().resource_dir().ok();
    if let Some(dir) = bundled.filter(|d| d.join("sidecar/office-sidecar.cjs").is_file()) {
        return Some(dir);
    }
    let dev = Path::new(env!("CARGO_MANIFEST_DIR")).join("node-resources");
    dev.join("sidecar/office-sidecar.cjs")
        .is_file()
        .then_some(dev)
}

impl Sidecar {
    fn write(&self, message: &Value) -> bool {
        let mut line = message.to_string();
        line.push('\n');
        let mut stdin = self.stdin.lock().unwrap();
        stdin
            .write_all(line.as_bytes())
            .and_then(|_| stdin.flush())
            .is_ok()
    }

    async fn request(&self, mut message: Value) -> Reply {
        let id = self.next_id.fetch_add(1, Ordering::Relaxed);
        message["id"] = json!(id);
        let (tx, rx) = tokio::sync::oneshot::channel();
        self.pending.lock().unwrap().insert(id, tx);
        if !self.write(&message) {
            self.pending.lock().unwrap().remove(&id);
            return Err("the document engine stopped".into());
        }
        // no timeout: a handler may be waiting on a dialog the user keeps open
        rx.await
            .unwrap_or_else(|_| Err("the document engine stopped".into()))
    }
}

/// The running sidecar, started on first use.
fn get(app: &AppHandle) -> Option<Arc<Sidecar>> {
    let mut running = RUNNING.lock().unwrap();
    if let Some(sidecar) = running.as_ref().filter(|s| s.alive.load(Ordering::Relaxed)) {
        return Some(sidecar.clone());
    }
    if UNAVAILABLE.load(Ordering::Relaxed) {
        return None;
    }
    match start(app) {
        Ok(sidecar) => {
            *running = Some(sidecar.clone());
            Some(sidecar)
        }
        Err(err) => {
            eprintln!("[dt-office] document engine: {err}");
            UNAVAILABLE.store(true, Ordering::Relaxed);
            None
        }
    }
}

fn running() -> Option<Arc<Sidecar>> {
    RUNNING
        .lock()
        .unwrap()
        .clone()
        .filter(|s| s.alive.load(Ordering::Relaxed))
}

fn start(app: &AppHandle) -> Result<Arc<Sidecar>, String> {
    let root = resource_root(app).ok_or("this build has no Node half (sidecar)")?;
    let node = std::env::var_os("DTO_NODE")
        .map(PathBuf::from)
        .unwrap_or_else(|| root.join("node/node"));
    let script = root.join("sidecar/office-sidecar.cjs");
    let mut child = Command::new(&node)
        .arg(&script)
        // jsdom and its tree ship with the CLI
        .env("NODE_PATH", root.join("cli/node_modules"))
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::inherit())
        .spawn()
        .map_err(|e| format!("cannot start {}: {e}", node.display()))?;
    let stdin = child.stdin.take().ok_or("no stdin")?;
    let stdout = child.stdout.take().ok_or("no stdout")?;
    let sidecar = Arc::new(Sidecar {
        stdin: Mutex::new(stdin),
        pending: Mutex::new(HashMap::new()),
        next_id: AtomicU64::new(1),
        alive: AtomicBool::new(true),
    });
    sidecar.write(&json!({
        "t": "init",
        "paths": paths(app, &root),
        "version": app.package_info().version.to_string(),
        "locale": windows::lang(app),
    }));

    let reader = sidecar.clone();
    let handle = app.clone();
    std::thread::spawn(move || {
        for line in BufReader::new(stdout).lines() {
            let Ok(line) = line else { break };
            match serde_json::from_str::<Value>(&line) {
                Ok(message) => on_message(&handle, &reader, message),
                Err(_) => eprintln!("[sidecar] {line}"),
            }
        }
        reader.alive.store(false, Ordering::Relaxed);
        for (_, waiter) in reader.pending.lock().unwrap().drain() {
            let _ = waiter.send(Err("the document engine stopped".into()));
        }
        let _ = child.wait();
        eprintln!("[dt-office] document engine exited");
    });
    Ok(sidecar)
}

/// The Electron `app.getPath` answers the modules expect.
fn paths(app: &AppHandle, root: &Path) -> Value {
    let p = app.path();
    let s = |r: tauri::Result<PathBuf>| r.ok().map(|d| d.to_string_lossy().into_owned());
    json!({
        "home": s(p.home_dir()),
        "appData": s(p.data_dir()),
        // the Electron build's per-app stores (recent files, signatures...) go
        // under Lite's own data folder, apart from the Electron app's
        "userData": s(p.app_data_dir().map(|d| d.join("apps"))),
        "temp": s(p.temp_dir()),
        "documents": s(p.document_dir()),
        "downloads": s(p.download_dir()),
        "desktop": s(p.desktop_dir()),
        "resources": root.to_string_lossy(),
        "liveSocket": live_socket(app).map(|p| p.to_string_lossy().into_owned()),
    })
}

fn on_message(app: &AppHandle, sidecar: &Arc<Sidecar>, message: Value) {
    match message["t"].as_str() {
        Some("result") => {
            let Some(id) = message["id"].as_u64() else {
                return;
            };
            let waiter = sidecar.pending.lock().unwrap().remove(&id);
            if let Some(waiter) = waiter {
                let reply = if message["ok"].as_bool() == Some(true) {
                    Ok(message["value"].clone())
                } else {
                    Err(message["error"].as_str().unwrap_or("failed").to_string())
                };
                let _ = waiter.send(reply);
            }
        }
        Some("emit") => {
            let (Some(win), Some(channel)) = (message["win"].as_str(), message["channel"].as_str())
            else {
                return;
            };
            let args = message["args"].as_array().cloned().unwrap_or_default();
            windows::emit_channel(app, win, channel, args);
        }
        Some("call") => {
            let id = message["id"].clone();
            let method = message["method"].as_str().unwrap_or_default().to_string();
            let params = message["params"].clone();
            // answered in line, before any later line from the sidecar: the
            // MCP command that follows a grant must find it in place
            if method == "docs.authorizeSave" {
                let reply = match authorize_save(app, &params) {
                    Ok(value) => json!({ "t": "reply", "id": id, "ok": true, "value": value }),
                    Err(error) => json!({ "t": "reply", "id": id, "ok": false, "error": error }),
                };
                sidecar.write(&reply);
                return;
            }
            let app = app.clone();
            let sidecar = sidecar.clone();
            tauri::async_runtime::spawn(async move {
                let reply = match handle_call(&app, &method, &params).await {
                    Ok(value) => json!({ "t": "reply", "id": id, "ok": true, "value": value }),
                    Err(error) => json!({ "t": "reply", "id": id, "ok": false, "error": error }),
                };
                sidecar.write(&reply);
            });
        }
        Some("ready") | Some("channels") if debug() => {
            let count = message["channels"].as_array().map_or(0, Vec::len);
            eprintln!("[dt-office] document engine: {count} channels");
        }
        _ => {}
    }
}

/// A document window of a hosted kind opened: give it its WebContents.
pub fn open(app: &AppHandle, label: &str, kind: DocKind, path: Option<&Path>) {
    if !knows(kind) {
        return;
    }
    if let Some(sidecar) = get(app) {
        sidecar.write(&json!({
            "t": "open",
            "win": label,
            "kind": kind.prefix(),
            "path": path.map(|p| p.to_string_lossy().into_owned()),
        }));
    }
}

pub fn closed(label: &str) {
    if let Some(sidecar) = running() {
        sidecar.write(&json!({ "t": "close", "win": label }));
    }
}

pub fn focused(label: &str) {
    if let Some(sidecar) = running() {
        sidecar.write(&json!({ "t": "focus", "win": label }));
    }
}

/// `ipcRenderer.invoke` from a hosted window; `None` when there is no sidecar.
pub async fn invoke(app: &AppHandle, label: &str, channel: &str, args: &[Value]) -> Option<Reply> {
    if debug() {
        eprintln!("[dt-office] {label} invoke {channel}");
    }
    let sidecar = get(app)?;
    Some(
        sidecar
            .request(json!({ "t": "invoke", "win": label, "channel": channel, "args": args }))
            .await,
    )
}

/// `ipcRenderer.send` from a hosted window.
pub fn send(app: &AppHandle, label: &str, channel: &str, args: &[Value]) -> bool {
    let Some(sidecar) = get(app) else {
        return false;
    };
    sidecar.write(&json!({ "t": "send", "win": label, "channel": channel, "args": args }))
}

/// A File menu command (`save`, `save-as`, `print`, `export-pdf`) for a hosted window.
pub fn menu(app: &AppHandle, label: &str, command: &str) {
    if debug() {
        eprintln!("[dt-office] menu {command} -> {label}");
    }
    if let Some(sidecar) = get(app) {
        sidecar.write(&json!({ "t": "menu", "win": label, "command": command }));
    }
}

/// The app's own close guard (Save / Don't Save / Cancel when there are
/// unsaved changes); true when the window may close. Blocks: call off the
/// main thread.
pub fn approve_close(label: &str) -> bool {
    let Some(sidecar) = running() else {
        return true;
    };
    let message = json!({ "t": "close-request", "win": label });
    match tauri::async_runtime::block_on(sidecar.request(message)) {
        Ok(value) => value.as_bool() != Some(false),
        // the engine is gone: nothing of its state is left to save
        Err(_) => true,
    }
}

// ------------------------------------------------------------------- calls

fn window(app: &AppHandle, params: &Value) -> Option<tauri::WebviewWindow> {
    params["win"]
        .as_str()
        .and_then(|l| app.get_webview_window(l))
}

fn str_param<'a>(params: &'a Value, key: &str) -> Option<&'a str> {
    params[key].as_str().filter(|s| !s.is_empty())
}

async fn handle_call(app: &AppHandle, method: &str, params: &Value) -> Reply {
    match method {
        "dialog.message" => {
            let app = app.clone();
            let params = params.clone();
            blocking(move || Ok(json!(message_box(&app, &params)))).await
        }
        "dialog.open" => {
            let app = app.clone();
            let params = params.clone();
            blocking(move || Ok(json!(open_dialog(&app, &params)))).await
        }
        "dialog.save" => {
            let app = app.clone();
            let params = params.clone();
            blocking(move || Ok(json!(save_dialog(&app, &params)))).await
        }
        "shell.openExternal" => {
            let url = str_param(params, "url").ok_or("no url")?;
            if !(url.starts_with("https://")
                || url.starts_with("http://")
                || url.starts_with("mailto:"))
            {
                return Err("only web and mail links open from documents".into());
            }
            app.opener()
                .open_url(url, None::<&str>)
                .map(|_| Value::Null)
                .map_err(|e| e.to_string())
        }
        "shell.openPath" => {
            let path = str_param(params, "path").ok_or("no path")?;
            match DocKind::from_path(Path::new(path)) {
                // documents DT Office Lite edits open in it
                Some(_) => {
                    windows::open_path(app, PathBuf::from(path));
                    Ok(Value::Null)
                }
                None => app
                    .opener()
                    .open_path(path, None::<&str>)
                    .map(|_| Value::Null)
                    .map_err(|e| e.to_string()),
            }
        }
        "shell.showItemInFolder" => {
            let path = str_param(params, "path").ok_or("no path")?;
            app.opener()
                .reveal_item_in_dir(path)
                .map(|_| Value::Null)
                .map_err(|e| e.to_string())
        }
        "window.setTitle" => Ok(Value::Null),
        "window.setEdited" => {
            let Some(win) = params["win"].as_str() else {
                return Ok(Value::Null);
            };
            let edited = params["edited"].as_bool() == Some(true);
            let changed = app
                .state::<AppState>()
                .docs
                .lock()
                .unwrap()
                .get_mut(win)
                .is_some_and(|doc| std::mem::replace(&mut doc.dirty, edited) != edited);
            if changed {
                windows::refresh_title(app, win);
            }
            Ok(Value::Null)
        }
        "window.reveal" => {
            if let Some(win) = window(app, params) {
                let _ = win.unminimize();
                let _ = win.show();
                let _ = win.set_focus();
            }
            Ok(Value::Null)
        }
        "docs.list" => {
            refresh_docs_dirty(app);
            Ok(open_documents(app))
        }
        "docs.openBlank" => {
            let kind = match params["kind"].as_str() {
                Some("docs") => DocKind::Docs,
                Some("sheets") => DocKind::Sheets,
                Some("slides") => DocKind::Slides,
                _ => return Err("unknown document kind".into()),
            };
            // a fresh file the sidecar wrote (MCP's blank workbook), else untitled
            let path = str_param(params, "path").map(PathBuf::from).filter(|p| p.is_absolute());
            let label = windows::open_document(app, kind, path)
                .map(|w| w.label().to_string())
                .map_err(|e| e.to_string())?;
            if let Some(win) = app.get_webview_window(&label) {
                let _ = win.show();
                let _ = win.set_focus();
            }
            Ok(json!(label))
        }
        "docs.close" => {
            let Some(label) = params["win"].as_str() else {
                return Ok(json!(false));
            };
            Ok(json!(close_without_prompt(app, label)))
        }
        "window.setPath" => {
            let (Some(win), Some(path)) = (params["win"].as_str(), str_param(params, "path"))
            else {
                return Ok(Value::Null);
            };
            if let Some(doc) = app.state::<AppState>().docs.lock().unwrap().get_mut(win) {
                doc.path = Some(PathBuf::from(path));
            }
            windows::refresh_title(app, win);
            Ok(Value::Null)
        }
        "window.close" => {
            if let Some(win) = window(app, params) {
                let _ = win.close();
            }
            Ok(Value::Null)
        }
        "window.focus" => {
            if let Some(win) = window(app, params) {
                let _ = win.set_focus();
            }
            Ok(Value::Null)
        }
        "window.reload" => {
            if let Some(win) = window(app, params) {
                let _ = win.eval("location.reload()");
            }
            Ok(Value::Null)
        }
        "window.print" => {
            let win = window(app, params).ok_or("no such window")?;
            let label = win.label().to_string();
            crate::pdf::print_webview(
                &win,
                crate::pdf::Output::Dialog { parent: label },
                crate::pdf::Page::a4(crate::pdf::Margins::default()),
            )
            .await
            .map(Value::Bool)
        }
        "window.printToPDF" => {
            let win = window(app, params).ok_or("no such window")?;
            let page = print_page(&params["options"]);
            let out = tempfile::Builder::new()
                .suffix(".pdf")
                .tempfile()
                .map_err(|e| e.to_string())?
                .into_temp_path();
            let path = out.to_path_buf();
            crate::pdf::print_webview(&win, crate::pdf::Output::File(path.clone()), page).await?;
            let bytes = std::fs::read(&path).map_err(|e| e.to_string())?;
            use base64::Engine as _;
            Ok(json!({ "__dtoBytes": base64::engine::general_purpose::STANDARD.encode(bytes) }))
        }
        "clipboard.writeText" => Ok(Value::Null),
        _ => Err(format!("the Tauri shell does not do '{method}' yet")),
    }
}

/// The document windows, as the MCP `open_documents` tool lists them.
/// Word windows keep their unsaved state in the renderer: ask each one (the
/// same quiet query a close makes) so the list shows edits made over MCP.
fn refresh_docs_dirty(app: &AppHandle) {
    let state = app.state::<AppState>();
    let labels: Vec<String> = state
        .docs
        .lock()
        .unwrap()
        .iter()
        .filter(|(label, doc)| {
            doc.kind == DocKind::Docs
                && !doc.close_approved
                && app.get_webview_window(label).is_some()
                && !state.check_waiters.lock().unwrap().contains_key(label.as_str())
        })
        .map(|(label, _)| label.clone())
        .collect();
    let waits: Vec<_> = labels
        .into_iter()
        .map(|label| {
            let (tx, rx) = std::sync::mpsc::channel();
            state.check_waiters.lock().unwrap().insert(label.clone(), tx);
            windows::emit_channel(app, &label, "docs:close-check", vec![]);
            (label, rx)
        })
        .collect();
    for (label, rx) in waits {
        if rx.recv_timeout(std::time::Duration::from_secs(2)).is_err() {
            state.check_waiters.lock().unwrap().remove(&label);
        }
    }
}

fn open_documents(app: &AppHandle) -> Value {
    let state = app.state::<AppState>();
    let active = state.last_focused_doc.lock().unwrap().clone();
    let lang = windows::lang(app);
    let docs = state.docs.lock().unwrap();
    let mut list: Vec<(u64, Value)> = docs
        .iter()
        .filter(|(label, _)| app.get_webview_window(label).is_some())
        .map(|(label, doc)| {
            let title = doc
                .path
                .as_deref()
                .map(crate::files::file_name)
                .unwrap_or_else(|| crate::strings::t(&lang, crate::strings::S::Untitled).to_string());
            let order = label
                .strip_prefix("doc-")
                .and_then(|n| n.parse().ok())
                .unwrap_or(u64::MAX);
            let entry = json!({
                "id": label,
                "kind": doc.kind.prefix(),
                "title": title,
                "filePath": doc.path.as_ref().map(|p| p.to_string_lossy().into_owned()),
                "dirty": doc.dirty,
                "active": active.as_deref() == Some(label.as_str()),
            });
            (order, entry)
        })
        .collect();
    list.sort_by_key(|(order, _)| *order);
    Value::Array(list.into_iter().map(|(_, entry)| entry).collect())
}

/// Close a document window with no Save prompt (the MCP client saved or
/// discarded its edits first); false when it is already gone.
fn close_without_prompt(app: &AppHandle, label: &str) -> bool {
    let Some(win) = app.get_webview_window(label) else {
        return false;
    };
    let path = {
        let state = app.state::<AppState>();
        let mut docs = state.docs.lock().unwrap();
        let Some(doc) = docs.get_mut(label) else {
            return false;
        };
        doc.close_approved = true;
        doc.path.clone().filter(|_| doc.kind == DocKind::Docs)
    };
    if let Some(path) = path {
        crate::recovery::clear(app, &path);
    }
    win.close().is_ok()
}

/// Let the Word window `win` write one MCP save to `path` (`docs:save-to`).
fn authorize_save(app: &AppHandle, params: &Value) -> Reply {
    let (Some(win), Some(path)) = (params["win"].as_str(), str_param(params, "path")) else {
        return Err("no window or path".into());
    };
    let path = PathBuf::from(path);
    if !path.is_absolute() {
        return Err("path must be absolute".into());
    }
    let state = app.state::<AppState>();
    let known = state
        .docs
        .lock()
        .unwrap()
        .get(win)
        .is_some_and(|doc| doc.kind == DocKind::Docs);
    if !known {
        return Err("no such Word window".into());
    }
    state
        .mcp_save_grants
        .lock()
        .unwrap()
        .entry(win.to_string())
        .or_default()
        .insert(path);
    Ok(Value::Null)
}

async fn blocking<F>(f: F) -> Reply
where
    F: FnOnce() -> Reply + Send + 'static,
{
    tauri::async_runtime::spawn_blocking(f)
        .await
        .unwrap_or_else(|e| Err(e.to_string()))
}

/// Electron `printToPDF` options: pageSize (name or inches), landscape, margins (inches).
fn print_page(options: &Value) -> crate::pdf::Page {
    use crate::pdf::{Margins, Page, A4_POINTS};
    let (mut width, mut height) = match &options["pageSize"] {
        Value::String(name) => match name.to_ascii_lowercase().as_str() {
            "letter" => (612.0, 792.0),
            "legal" => (612.0, 1008.0),
            "a3" => (841.8898, 1190.5512),
            "a5" => (419.5276, 595.2756),
            _ => A4_POINTS,
        },
        Value::Object(size) => (
            size.get("width")
                .and_then(Value::as_f64)
                .map_or(A4_POINTS.0, |w| w * 72.0),
            size.get("height")
                .and_then(Value::as_f64)
                .map_or(A4_POINTS.1, |h| h * 72.0),
        ),
        _ => A4_POINTS,
    };
    if options["landscape"].as_bool() == Some(true) {
        std::mem::swap(&mut width, &mut height);
    }
    let m = &options["margins"];
    let side = |k: &str, d: f64| {
        m[k].as_f64()
            .filter(|v| v.is_finite() && *v >= 0.0)
            .unwrap_or(d)
    };
    let margins = if m.is_object() {
        Margins {
            top: side("top", 0.0),
            right: side("right", 0.0),
            bottom: side("bottom", 0.0),
            left: side("left", 0.0),
        }
    } else {
        Margins::default()
    };
    Page {
        width,
        height,
        margins,
    }
}

/// Electron `showMessageBox`: answers the index of the chosen button.
fn message_box(app: &AppHandle, params: &Value) -> usize {
    let buttons: Vec<String> = params["buttons"]
        .as_array()
        .map(|a| {
            a.iter()
                .filter_map(|b| b.as_str().map(str::to_string))
                .collect()
        })
        .unwrap_or_default();
    let cancel = params["cancelId"]
        .as_u64()
        .map(|v| v as usize)
        .unwrap_or_else(|| {
            buttons
                .iter()
                .position(|b| {
                    let b = b.to_lowercase();
                    b == "cancel" || b == "hủy" || b == "huỷ" || b == "no" || b == "không"
                })
                .unwrap_or(0)
        });
    let message = str_param(params, "message").unwrap_or_default();
    let body = match str_param(params, "detail") {
        Some(detail) if !message.is_empty() => format!("{message}\n\n{detail}"),
        Some(detail) => detail.to_string(),
        None => message.to_string(),
    };
    let mut dialog = app.dialog().message(body);
    if let Some(title) = str_param(params, "title") {
        dialog = dialog.title(title);
    }
    dialog = dialog.kind(match params["type"].as_str() {
        Some("error") => MessageDialogKind::Error,
        Some("warning") | Some("question") => MessageDialogKind::Warning,
        _ => MessageDialogKind::Info,
    });
    if let Some(win) = window(app, params) {
        dialog = dialog.parent(&win);
    }
    let dialog = match buttons.len() {
        0 | 1 => dialog.buttons(MessageDialogButtons::OkCustom(
            buttons.first().cloned().unwrap_or_else(|| "OK".into()),
        )),
        2 => dialog.buttons(MessageDialogButtons::OkCancelCustom(
            buttons[0].clone(),
            buttons[1].clone(),
        )),
        _ => dialog.buttons(MessageDialogButtons::YesNoCancelCustom(
            buttons[0].clone(),
            buttons[1].clone(),
            buttons[2].clone(),
        )),
    };
    match dialog.blocking_show_with_result() {
        MessageDialogResult::Custom(text) => {
            buttons.iter().position(|b| *b == text).unwrap_or(cancel)
        }
        MessageDialogResult::Ok | MessageDialogResult::Yes => 0,
        MessageDialogResult::No => 1.min(buttons.len().saturating_sub(1)),
        MessageDialogResult::Cancel => {
            if buttons.len() == 2 {
                1
            } else if buttons.len() >= 3 {
                2
            } else {
                cancel
            }
        }
    }
}

fn filters(params: &Value) -> Vec<(String, Vec<String>)> {
    params["filters"]
        .as_array()
        .map(|list| {
            list.iter()
                .filter_map(|f| {
                    let name = f["name"].as_str()?.to_string();
                    let exts: Vec<String> = f["extensions"]
                        .as_array()?
                        .iter()
                        .filter_map(|e| e.as_str().map(str::to_string))
                        .filter(|e| e != "*")
                        .collect();
                    (!exts.is_empty()).then_some((name, exts))
                })
                .collect()
        })
        .unwrap_or_default()
}

fn file_dialog(
    app: &AppHandle,
    params: &Value,
) -> tauri_plugin_dialog::FileDialogBuilder<tauri::Wry> {
    let mut dialog = app.dialog().file();
    if let Some(title) = str_param(params, "title") {
        dialog = dialog.set_title(title);
    }
    for (name, exts) in filters(params) {
        let exts: Vec<&str> = exts.iter().map(String::as_str).collect();
        dialog = dialog.add_filter(name, &exts);
    }
    if let Some(win) = window(app, params) {
        dialog = dialog.set_parent(&win);
    }
    let default = str_param(params, "defaultPath").map(PathBuf::from);
    match default {
        Some(path) if path.is_dir() => dialog = dialog.set_directory(path),
        Some(path) => {
            if let Some(dir) = path.parent().filter(|d| d.is_dir()) {
                dialog = dialog.set_directory(dir);
            } else if let Some(dir) = windows::last_dir(app) {
                dialog = dialog.set_directory(dir);
            }
            if let Some(name) = path.file_name() {
                dialog = dialog.set_file_name(name.to_string_lossy());
            }
        }
        None => {
            if let Some(dir) = windows::last_dir(app) {
                dialog = dialog.set_directory(dir);
            }
        }
    }
    dialog
}

fn open_dialog(app: &AppHandle, params: &Value) -> Vec<String> {
    let props: Vec<&str> = params["properties"]
        .as_array()
        .map(|a| a.iter().filter_map(Value::as_str).collect())
        .unwrap_or_default();
    let dialog = file_dialog(app, params);
    let picked: Vec<PathBuf> = if props.contains(&"openDirectory") {
        dialog
            .blocking_pick_folder()
            .and_then(|p| p.into_path().ok())
            .into_iter()
            .collect()
    } else if props.contains(&"multiSelections") {
        dialog
            .blocking_pick_files()
            .unwrap_or_default()
            .into_iter()
            .filter_map(|p| p.into_path().ok())
            .collect()
    } else {
        dialog
            .blocking_pick_file()
            .and_then(|p| p.into_path().ok())
            .into_iter()
            .collect()
    };
    if let Some(first) = picked.first() {
        windows::remember_dir(app, first);
    }
    picked
        .into_iter()
        .map(|p| p.to_string_lossy().into_owned())
        .collect()
}

fn save_dialog(app: &AppHandle, params: &Value) -> Option<String> {
    let path = file_dialog(app, params)
        .blocking_save_file()
        .and_then(|p| p.into_path().ok())?;
    windows::remember_dir(app, &path);
    Some(path.to_string_lossy().into_owned())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn print_page_reads_electron_options() {
        let page = print_page(&json!({ "pageSize": "Letter", "landscape": true }));
        assert_eq!((page.width, page.height), (792.0, 612.0));
        let page = print_page(&json!({
            "pageSize": { "width": 8.5, "height": 11.0 },
            "margins": { "top": 0.5 }
        }));
        assert_eq!((page.width, page.height), (612.0, 792.0));
        assert_eq!(page.margins.top, 0.5);
        assert_eq!(page.margins.left, 0.0);
    }

    #[test]
    fn filters_drop_wildcards() {
        let f = filters(&json!({ "filters": [
            { "name": "PDF", "extensions": ["pdf"] },
            { "name": "All", "extensions": ["*"] }
        ]}));
        assert_eq!(f, vec![("PDF".to_string(), vec!["pdf".to_string()])]);
    }
}
