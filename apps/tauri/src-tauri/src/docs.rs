//! The Word editor's (`apps/docs`) channels: open, save, fonts, PDF and print.
//!
//! The Electron main process (apps/docs/src/main/docs-main.ts) answers these
//! with a much larger feature set (lazy media, encrypted documents, recovery
//! copies, AI, spelling, mail merge). This port keeps what opening, laying
//! out, saving, exporting and printing a document needs; the rest answers
//! with the renderer's "nothing there" values, and a channel nobody handles
//! still fails loudly through `ipc::not_ported`.
//!
//! Document bytes reach the renderer the way Electron hands them over: a
//! one-shot `genoffice-docx-media://handoff/<token>` URL the renderer fetches
//! (protocols.rs), so a large file never travels through a JSON IPC reply.
//! Bytes the renderer saves arrive base64-tagged (`{ "__dtoBytes": "…" }`),
//! because Tauri's JSON IPC would turn an ArrayBuffer into `{}`.

use std::collections::{HashMap, HashSet};
use std::path::{Path, PathBuf};
use std::sync::{LazyLock, Mutex};
use std::time::{Duration, Instant};

use base64::Engine as _;
use serde_json::{json, Value};
use tauri::{AppHandle, Manager, WebviewWindow};
use tauri_plugin_dialog::DialogExt;
use tauri_plugin_opener::OpenerExt;

use crate::files::{file_name, safe_name, write_atomic};
use crate::pdf::{self, Output, Page};
use crate::state::{AppState, DocKind};
use crate::strings::{t, S};
use crate::windows;

type IpcResult = Result<Value, String>;

/// Same cap as the Electron editor's MAX_OPEN_BYTES order of magnitude: a
/// handoff lives in memory until the renderer fetches it.
const HANDOFF_TTL: Duration = Duration::from_secs(60);
const TWIPS_PER_POINT: f64 = 20.0;

struct Handoff {
    bytes: Vec<u8>,
    created: Instant,
}

static HANDOFFS: LazyLock<Mutex<HashMap<String, Handoff>>> =
    LazyLock::new(|| Mutex::new(HashMap::new()));

/// PDF targets a window may write without a dialog (picked in a dialog, or
/// the headless export target), as Electron's canPdfWrite.
static PDF_GRANTS: LazyLock<Mutex<HashSet<(String, PathBuf)>>> =
    LazyLock::new(|| Mutex::new(HashSet::new()));

fn hand_off(bytes: Vec<u8>, app: &AppHandle) -> String {
    let mut map = HANDOFFS.lock().unwrap();
    map.retain(|_, h| h.created.elapsed() < HANDOFF_TTL);
    let token = format!(
        "{:x}{:x}",
        app.state::<AppState>().next_id(),
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map(|d| d.as_nanos())
            .unwrap_or_default()
    );
    map.insert(
        token.clone(),
        Handoff {
            bytes,
            created: Instant::now(),
        },
    );
    format!("genoffice-docx-media://handoff/{token}")
}

/// The bytes behind a handoff token, released on first take.
pub fn take_handoff(token: &str) -> Option<Vec<u8>> {
    HANDOFFS.lock().unwrap().remove(token).map(|h| h.bytes)
}

/// `{ "__dtoBytes": base64 }` from the JS shim (ipc-renderer.ts encodeBinary).
pub fn bytes_arg(value: &Value) -> Option<Vec<u8>> {
    let encoded = value.get("__dtoBytes")?.as_str()?;
    base64::engine::general_purpose::STANDARD
        .decode(encoded)
        .ok()
}

fn arg(args: &[Value], index: usize) -> &Value {
    args.get(index).unwrap_or(&Value::Null)
}

fn doc_path(app: &AppHandle, label: &str) -> Option<PathBuf> {
    let state = app.state::<AppState>();
    let docs = state.docs.lock().unwrap();
    docs.get(label).and_then(|d| d.path.clone())
}

fn set_doc_path(app: &AppHandle, label: &str, path: &Path) {
    if let Some(doc) = app.state::<AppState>().docs.lock().unwrap().get_mut(label) {
        doc.path = Some(path.to_path_buf());
        doc.dirty = false;
    }
    windows::refresh_title(app, label);
}

/// Why an open did not produce a document.
enum LoadError {
    Decrypt(crate::docx_password::DecryptFail),
    Other(String),
}

impl From<LoadError> for String {
    fn from(err: LoadError) -> String {
        match err {
            LoadError::Decrypt(fail) => fail.reason().to_string(),
            LoadError::Other(text) => text,
        }
    }
}

/// `OpenDocxResult` of docs-main.ts loadDocx (no lazy media). An encrypted
/// file without a known password answers `{ needsPassword }`; the renderer
/// asks for it and retries through `docs:open-decrypt`. Nothing is recorded
/// for the window until the password checks out.
fn load_docx(
    app: &AppHandle,
    window: &WebviewWindow,
    path: &Path,
    password: Option<&str>,
) -> Result<Value, LoadError> {
    use crate::docx_password as pw;
    let label = window.label();
    let is_docx = path
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| e.eq_ignore_ascii_case("docx"));
    if !is_docx {
        return Ok(Value::Null);
    }
    let original =
        std::fs::read(path).map_err(|e| LoadError::Other(format!("{}: {e}", file_name(path))))?;
    let encrypted = pw::is_encrypted(&original);
    let (plain, password) = if encrypted {
        let Some(password) = password
            .map(str::to_string)
            .or_else(|| pw::disk_password(label, path))
        else {
            return Ok(json!({
                "needsPassword": true,
                "path": path.to_string_lossy(),
                "name": file_name(path),
            }));
        };
        let plain = pw::decrypt(&original, &password).map_err(LoadError::Decrypt)?;
        (plain, Some(password))
    } else {
        (original.clone(), None)
    };
    pw::remember_disk(label, path, password.as_deref());
    let hash = format!("{:x}-{}", original.len(), crate::files::fnv1a(&original));
    // a recovery copy of an encrypted file is encrypted with the same password
    let mut recovered = false;
    let mut bytes = plain;
    if let Some(copy) = crate::recovery::offer(app, window, path) {
        let copy = match &password {
            Some(password) if pw::is_encrypted(&copy) => pw::decrypt(&copy, password).ok(),
            _ => Some(copy),
        };
        if let Some(copy) = copy {
            bytes = copy;
            recovered = true;
        }
    }
    set_doc_path(app, label, path);
    windows::remember_dir(app, path);
    let mut result = json!({
        "path": path.to_string_lossy(),
        "name": file_name(path),
        "dataUrl": hand_off(bytes, app),
        "hash": hash,
        "encrypted": encrypted,
    });
    if recovered {
        result["recovered"] = json!(true);
    }
    Ok(result)
}

fn word_dialog_filters(app: &AppHandle) -> (String, Vec<&'static str>) {
    (
        t(&windows::lang(app), S::FilterWord).to_string(),
        vec!["docx"],
    )
}

fn pick_docx(app: &AppHandle, window: &WebviewWindow) -> Option<PathBuf> {
    let (name, exts) = word_dialog_filters(app);
    let mut dialog = app
        .dialog()
        .file()
        .set_parent(window)
        .add_filter(name, &exts);
    if let Some(dir) = windows::last_dir(app) {
        dialog = dialog.set_directory(dir);
    }
    dialog.blocking_pick_file()?.into_path().ok()
}

fn save_dialog(
    app: &AppHandle,
    window: &WebviewWindow,
    default_name: &str,
    filter: &str,
    exts: &[&str],
    near: Option<&Path>,
) -> Option<PathBuf> {
    let mut dialog = app
        .dialog()
        .file()
        .set_parent(window)
        .set_file_name(default_name)
        .add_filter(filter, exts);
    let dir = near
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

fn with_ext(name: &str, ext: &str) -> String {
    let stem = name
        .strip_suffix(".docx")
        .or_else(|| name.strip_suffix(".DOCX"))
        .unwrap_or(name);
    format!("{stem}.{ext}")
}

/// A free `name` (or `name (2)`, …) inside `dir`, like docs-main uniquePathIn.
fn unique_path_in(dir: &Path, name: &str) -> PathBuf {
    let first = dir.join(name);
    if !first.exists() {
        return first;
    }
    let (stem, ext) = match name.rsplit_once('.') {
        Some((stem, ext)) => (stem.to_string(), format!(".{ext}")),
        None => (name.to_string(), String::new()),
    };
    (2..10_000)
        .map(|n| dir.join(format!("{stem} ({n}){ext}")))
        .find(|p| !p.exists())
        .unwrap_or(first)
}

/// Electron's `app.getSystemLocale()` (BCP 47, e.g. `vi-VN`).
fn system_locale() -> String {
    static LOCALE: LazyLock<String> = LazyLock::new(|| {
        #[cfg(target_os = "macos")]
        if let Ok(out) = std::process::Command::new("defaults")
            .args(["read", "-g", "AppleLocale"])
            .output()
        {
            let raw = String::from_utf8_lossy(&out.stdout);
            let tag = raw.trim().split('@').next().unwrap_or("").replace('_', "-");
            if !tag.is_empty() {
                return tag;
            }
        }
        std::env::var("LC_ALL")
            .ok()
            .or_else(|| std::env::var("LANG").ok())
            .and_then(|v| {
                let tag = v.split('.').next().unwrap_or("").replace('_', "-");
                (!tag.is_empty() && tag != "C" && tag != "POSIX").then_some(tag)
            })
            .unwrap_or_else(|| "en-US".into())
    });
    LOCALE.clone()
}

fn smoke_mode() -> bool {
    std::env::var_os("DTO_SMOKE_EXPORT").is_some() && std::env::var_os("DTO_EXPORT_DIR").is_some()
}

/// Valid page geometry in twips, the same bounds as docs-main validPrintGeometry
/// (0.1 in to 50 in a side).
fn page_points(width_twips: &Value, height_twips: &Value) -> Option<(f64, f64)> {
    let w = width_twips.as_f64()?;
    let h = height_twips.as_f64()?;
    let ok = |v: f64| v.is_finite() && (144.0..=72_000.0).contains(&v);
    (ok(w) && ok(h)).then(|| (w / TWIPS_PER_POINT, h / TWIPS_PER_POINT))
}

pub async fn dispatch(
    app: &AppHandle,
    window: &WebviewWindow,
    op: &str,
    args: &[Value],
) -> Option<IpcResult> {
    let label = window.label().to_string();
    let result = match op {
        // ---- opening ----
        "consume-pending-open" => {
            let pending = {
                let state = app.state::<AppState>();
                let mut docs = state.docs.lock().unwrap();
                docs.get_mut(&label).and_then(|doc| {
                    if doc.consumed {
                        return None;
                    }
                    doc.consumed = true;
                    doc.path.clone()
                })
            };
            match pending {
                Some(path) => load_docx(app, window, &path, None).map_err(String::from),
                None => Ok(Value::Null),
            }
        }
        "consume-new-blank" => {
            let state = app.state::<AppState>();
            let mut docs = state.docs.lock().unwrap();
            // a window opened on a document is never blank, whichever of the
            // two consume calls the renderer happens to make first
            Ok(json!(docs.get_mut(&label).is_some_and(|doc| {
                let blank = doc.path.is_none() && !doc.consumed;
                if blank {
                    doc.consumed = true;
                }
                blank
            })))
        }
        "open" => match pick_docx(app, window) {
            Some(path) => load_docx(app, window, &path, None).map_err(String::from),
            None => Ok(Value::Null),
        },
        "open-path" => match arg(args, 0).as_str() {
            Some(path) => load_docx(app, window, Path::new(path), None).map_err(String::from),
            None => Ok(Value::Null),
        },
        "open-decrypt" => Ok(open_decrypt(app, window, arg(args, 0), arg(args, 1))),
        "confirm-document-replace" => Ok(json!(true)),
        "consume-ai-doc-content" => Ok(Value::Null),
        "consume-headless-export" => Ok(headless_target(app, &label)),
        "headless-export-done" => {
            finish_headless(app, arg(args, 0));
            Ok(Value::Null)
        }
        "ready" | "mcp-ready" | "mcp-result" | "spell-diag" | "context-menu-arm"
        | "context-menu-claim" | "view-menu-state" => Ok(Value::Null),
        "recent" => Ok(json!([])),
        "system-locale" => Ok(json!(system_locale())),
        // ---- fonts ----
        "font-metrics" => Ok(arg(args, 0)
            .as_str()
            .and_then(crate::fonts::family_vertical_metrics)
            .map(|m| serde_json::to_value(m).unwrap_or(Value::Null))
            .unwrap_or(Value::Null)),
        "font-aliases" => {
            let mut out = serde_json::Map::new();
            for raw in arg(args, 0).as_array().into_iter().flatten().take(512) {
                let Some(name) = raw.as_str() else { continue };
                if name.is_empty() || name.len() > 256 {
                    continue;
                }
                let aliases = crate::fonts::family_aliases(name);
                if !aliases.is_empty() {
                    out.insert(name.to_string(), json!(aliases));
                }
            }
            Ok(Value::Object(out))
        }
        // ---- passwords (Review > Protect), applied by the next save ----
        "password-intent-revision" => Ok(json!(crate::docx_password::current_revision())),
        "discard-password-intents" => Ok(match arg(args, 0).as_u64() {
            Some(through) => {
                crate::docx_password::discard_intents(&label, through);
                json!({ "ok": true })
            }
            None => json!({ "ok": false }),
        }),
        "set-password" => Ok(set_password(app, &label, arg(args, 0), arg(args, 1))),
        // ---- spelling: WebKit's own checker, no custom dictionary yet ----
        "spell-languages" | "spell-set-languages" => Ok(json!({ "active": [], "available": [] })),
        "spell-add-word" | "spell-ignore-word" | "spell-replace" | "respell-kick" => {
            Ok(Value::Null)
        }
        // ---- saving ----
        "save" => save(app, &label, arg(args, 0), arg(args, 1)),
        "save-as" => save_as(app, window, arg(args, 0), arg(args, 1), arg(args, 2)),
        "save-new" => save_new(app, &label, arg(args, 0), arg(args, 1)),
        "save-to" => save_to(app, &label, arg(args, 0), arg(args, 1), arg(args, 2)),
        "write-recovery" => Ok(write_recovery(app, &label, arg(args, 0), arg(args, 1))),
        // ---- closing ----
        "close-check-result" => {
            let dirty = arg(args, 0).get("dirty").and_then(Value::as_bool) == Some(true);
            if let Some(doc) = app.state::<AppState>().docs.lock().unwrap().get_mut(&label) {
                doc.dirty = dirty;
            }
            if let Some(tx) = app
                .state::<AppState>()
                .check_waiters
                .lock()
                .unwrap()
                .remove(&label)
            {
                let _ = tx.send(dirty);
            }
            Ok(Value::Null)
        }
        // ---- PDF and printing ----
        "export-pdf" => export_pdf(app, window, args).await,
        "print-pdf-buffer" => print_pdf_buffer(app, window, args).await,
        "write-merged-pdf" => write_merged_pdf(app, window, args).await,
        "print" => print(app, window, args).await,
        // sheet-by-sheet PDF (macOS): sheets_macos.rs, docs-handlers.ts
        "sheets-media" => sheets_media(window, args).await,
        "sheets-capture" => sheets_capture(window, args).await,
        "print-pdf-document" => print_pdf_document(window, args).await,
        // no printer list yet: the print dialog offers the system panel
        // ---- pictures ----
        "pick-image" => Ok(pick_image(app, window)),
        "save-image-bytes" => Ok(save_image_bytes(app, window, arg(args, 0), arg(args, 1))),
        "printers" => Ok(json!({
            "printers": [],
            "defaultPrinterName": null,
            "defaultPrinterAvailable": false,
        })),
        "printer-capabilities" => Ok(Value::Null),
        _ => return None,
    };
    Some(result)
}

fn save(app: &AppHandle, label: &str, path: &Value, data: &Value) -> IpcResult {
    let Some(path) = path.as_str().map(PathBuf::from) else {
        return Ok(json!({ "ok": false, "error": "save target is not an opened document" }));
    };
    // only the path this window opened or chose may be overwritten
    if doc_path(app, label).as_deref() != Some(path.as_path()) {
        return Ok(json!({ "ok": false, "error": "save target is not an opened document" }));
    }
    let Some(bytes) = bytes_arg(data) else {
        return Ok(json!({ "ok": false, "error": "docs: bad save request" }));
    };
    match write_doc(app, label, Some(&path), &path, bytes) {
        Ok(pending) => Ok(json!({ "ok": true, "passwordIntentPending": pending })),
        Err(err) => Ok(json!({ "ok": false, "error": err })),
    }
}

/// An MCP client's `save_document`: no dialog, only to a path the live MCP
/// server granted this window (`docs.authorizeSave`), once.
fn save_to(app: &AppHandle, label: &str, path: &Value, data: &Value, overwrite: &Value) -> IpcResult {
    let Some(target) = path.as_str().map(PathBuf::from) else {
        return Ok(json!({ "ok": false, "error": "path must be absolute" }));
    };
    if !target.is_absolute() {
        return Ok(json!({ "ok": false, "error": "path must be absolute" }));
    }
    let is_docx = target
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| e.eq_ignore_ascii_case("docx"));
    if !is_docx {
        return Ok(json!({ "ok": false, "error": "path must point to a .docx file" }));
    }
    let granted = {
        let state = app.state::<AppState>();
        let mut grants = state.mcp_save_grants.lock().unwrap();
        grants.get_mut(label).is_some_and(|set| set.remove(&target))
    };
    if !granted {
        return Ok(json!({ "ok": false, "error": "save target was not authorized" }));
    }
    if overwrite.as_bool() != Some(true) && target.exists() {
        return Ok(json!({
            "ok": false,
            "error": format!("file already exists: {} (pass overwrite:true to replace it)", target.display()),
        }));
    }
    let Some(bytes) = bytes_arg(data) else {
        return Ok(json!({ "ok": false, "error": "docs: bad save request" }));
    };
    let source = doc_path(app, label);
    match write_doc(app, label, source.as_deref(), &target, bytes) {
        Ok(pending) => Ok(json!({
            "ok": true,
            "path": target.to_string_lossy(),
            "passwordIntentPending": pending,
        })),
        Err(err) => Ok(json!({ "ok": false, "error": err })),
    }
}

/// Write a save (encrypted when Review > Protect or the file on disk asks for
/// it), then record the new path and drop recovery copies that it replaces.
/// Answers whether a password change made during the save is still pending.
fn write_doc(
    app: &AppHandle,
    label: &str,
    source: Option<&Path>,
    target: &Path,
    plain: Vec<u8>,
) -> Result<bool, String> {
    use crate::docx_password as pw;
    let snap = pw::snapshot(label, source);
    let bytes = pw::bytes_for_save(&snap, plain).map_err(|e| e.to_string())?;
    write_atomic(target, &bytes).map_err(|e| e.to_string())?;
    let pending = pw::commit_save(label, &snap, target);
    set_doc_path(app, label, target);
    crate::recovery::clear(app, target);
    if let Some(source) = source.filter(|s| *s != target) {
        crate::recovery::clear(app, source);
    }
    Ok(pending)
}

fn save_as(
    app: &AppHandle,
    window: &WebviewWindow,
    default_name: &Value,
    data: &Value,
    source: &Value,
) -> IpcResult {
    let lang = windows::lang(app);
    let Some(bytes) = bytes_arg(data) else {
        return Ok(json!({ "ok": false, "error": "docs: bad save request" }));
    };
    let source = source.as_str().map(PathBuf::from);
    let name = default_name
        .as_str()
        .map(|n| safe_name(n, t(&lang, S::Untitled)))
        .or_else(|| source.as_deref().map(file_name))
        .unwrap_or_else(|| t(&lang, S::Untitled).to_string());
    let (filter, exts) = word_dialog_filters(app);
    let Some(target) = save_dialog(
        app,
        window,
        &with_ext(&name, "docx"),
        &filter,
        &exts,
        source.as_deref(),
    ) else {
        return Ok(json!({ "ok": false }));
    };
    // the source only counts when it is the document this window holds
    let source = source.filter(|s| doc_path(app, window.label()).as_deref() == Some(s.as_path()));
    match write_doc(app, window.label(), source.as_deref(), &target, bytes) {
        Ok(pending) => Ok(
            json!({ "ok": true, "path": target.to_string_lossy(), "passwordIntentPending": pending }),
        ),
        Err(err) => Ok(json!({ "ok": false, "error": err })),
    }
}

fn save_new(app: &AppHandle, label: &str, default_name: &Value, data: &Value) -> IpcResult {
    let lang = windows::lang(app);
    let Some(bytes) = bytes_arg(data) else {
        return Ok(json!({ "ok": false, "error": "docs: bad save request" }));
    };
    let name = default_name
        .as_str()
        .map(|n| safe_name(n, t(&lang, S::Untitled)))
        .unwrap_or_else(|| t(&lang, S::Untitled).to_string());
    let Some(dir) = windows::last_dir(app) else {
        return Ok(json!({ "ok": false, "error": "no folder to save into" }));
    };
    let target = unique_path_in(&dir, &with_ext(&name, "docx"));
    match write_doc(app, label, None, &target, bytes) {
        Ok(pending) => Ok(
            json!({ "ok": true, "path": target.to_string_lossy(), "passwordIntentPending": pending }),
        ),
        Err(err) => Ok(json!({ "ok": false, "error": err })),
    }
}

/// Largest picture Insert > Picture reads (the bytes cross IPC as base64).
const MAX_PICKED_IMAGE: u64 = 64 * 1024 * 1024;

/// `docs:pick-image`: Insert > Picture from a file.
fn pick_image(app: &AppHandle, window: &WebviewWindow) -> Value {
    let lang = windows::lang(app);
    let mut dialog = app
        .dialog()
        .file()
        .set_parent(window)
        .set_title(t(&lang, S::InsertImage))
        .add_filter(t(&lang, S::FilterImages), &["png", "jpg", "jpeg", "gif"]);
    if let Some(dir) = windows::last_dir(app) {
        dialog = dialog.set_directory(dir);
    }
    let Some(path) = dialog.blocking_pick_file().and_then(|p| p.into_path().ok()) else {
        return Value::Null;
    };
    let mime = crate::files::mime_for(&path);
    if !matches!(mime, "image/png" | "image/jpeg" | "image/gif") {
        return Value::Null;
    }
    if std::fs::metadata(&path).map_or(true, |m| m.len() > MAX_PICKED_IMAGE) {
        return Value::Null;
    }
    let Ok(bytes) = std::fs::read(&path) else {
        return Value::Null;
    };
    windows::remember_dir(app, &path);
    json!({
        "base64": base64::engine::general_purpose::STANDARD.encode(bytes),
        "mime": mime,
        "name": file_name(&path),
    })
}

/// Save Image As, second half (image-handlers.ts read the bytes): where to?
fn save_image_bytes(app: &AppHandle, window: &WebviewWindow, name: &Value, data: &Value) -> Value {
    let Some(bytes) = bytes_arg(data) else {
        return json!({ "ok": false, "error": "docs: bad image" });
    };
    let lang = windows::lang(app);
    let name = safe_name(name.as_str().unwrap_or("image.png"), "image.png");
    let ext = Path::new(&name)
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("png")
        .to_ascii_lowercase();
    let filter = ext.to_ascii_uppercase();
    let picked = {
        let mut dialog = app
            .dialog()
            .file()
            .set_parent(window)
            .set_title(t(&lang, S::SaveImage))
            .set_file_name(&name)
            .add_filter(filter, &[ext.as_str()]);
        if let Some(dir) = windows::last_dir(app) {
            dialog = dialog.set_directory(dir);
        }
        dialog.blocking_save_file().and_then(|p| p.into_path().ok())
    };
    let Some(target) = picked else {
        return json!({ "ok": false });
    };
    windows::remember_dir(app, &target);
    match write_atomic(&target, &bytes) {
        Ok(()) => json!({ "ok": true, "path": target.to_string_lossy() }),
        Err(err) => json!({ "ok": false, "error": err.to_string() }),
    }
}

/// `docs:open-decrypt(path, password)`: retry an open that answered
/// `needsPassword`. Only a path this window was offered may be read.
fn open_decrypt(app: &AppHandle, window: &WebviewWindow, path: &Value, password: &Value) -> Value {
    let (Some(path), Some(password)) = (path.as_str(), password.as_str()) else {
        return json!({ "ok": false, "reason": "error", "error": "bad request" });
    };
    let path = Path::new(path);
    if !crate::docx_password::is_encrypted(&std::fs::read(path).unwrap_or_default()) {
        return json!({ "ok": false, "reason": "error", "error": "not an encrypted document" });
    }
    match load_docx(app, window, path, Some(password)) {
        Ok(result) => json!({ "ok": true, "result": result }),
        Err(LoadError::Decrypt(fail)) => json!({ "ok": false, "reason": fail.reason() }),
        Err(LoadError::Other(text)) => json!({ "ok": false, "reason": "error", "error": text }),
    }
}

/// `docs:set-password(path | null, password | null)`: the next save of this
/// window's document uses the password (null removes it).
fn set_password(app: &AppHandle, label: &str, path: &Value, password: &Value) -> Value {
    let password = match password {
        Value::Null => None,
        Value::String(p) if !p.is_empty() => Some(p.clone()),
        _ => return json!({ "ok": false }),
    };
    let path = match path {
        Value::Null => None,
        Value::String(p) => Some(PathBuf::from(p)),
        _ => return json!({ "ok": false }),
    };
    if path.is_some() && path != doc_path(app, label) {
        return json!({ "ok": false });
    }
    crate::docx_password::set_desired(label, path.as_deref(), password);
    json!({ "ok": true })
}

/// `docs:write-recovery(path, bytes)`: the 30-second crash copy.
fn write_recovery(app: &AppHandle, label: &str, path: &Value, data: &Value) -> Value {
    let (Some(path), Some(bytes)) = (path.as_str().map(PathBuf::from), bytes_arg(data)) else {
        return json!({ "ok": false });
    };
    if doc_path(app, label).as_deref() != Some(path.as_path()) {
        return json!({ "ok": false });
    }
    let ok = crate::recovery::write(app, label, &path, bytes, || {
        doc_path(app, label).as_deref() == Some(path.as_path())
    });
    json!({ "ok": ok })
}

// ---- headless export (CI): the renderer runs the File menu's own export ----

fn headless_target(app: &AppHandle, label: &str) -> Value {
    if !smoke_mode() {
        return Value::Null;
    }
    let Some(path) = doc_path(app, label) else {
        return Value::Null;
    };
    let Some(dir) = std::env::var_os("DTO_EXPORT_DIR").map(PathBuf::from) else {
        return Value::Null;
    };
    let out = dir.join(with_ext(&file_name(&path), "pdf"));
    PDF_GRANTS
        .lock()
        .unwrap()
        .insert((label.to_string(), out.clone()));
    json!({ "outPath": out.to_string_lossy(), "format": "pdf" })
}

fn finish_headless(app: &AppHandle, report: &Value) {
    if !smoke_mode() {
        return;
    }
    let ok = report.get("ok").and_then(Value::as_bool) == Some(true);
    if ok {
        println!("DTO_EXPORTED docs");
    } else {
        let error = report
            .get("error")
            .and_then(Value::as_str)
            .unwrap_or("unknown error");
        println!("DTO_EXPORT_FAILED {error}");
    }
    let app = app.clone();
    std::thread::spawn(move || {
        std::thread::sleep(Duration::from_millis(300));
        app.exit(i32::from(!ok));
    });
}

// ---- PDF ----

fn granted(label: &str, path: &Path) -> bool {
    PDF_GRANTS
        .lock()
        .unwrap()
        .contains(&(label.to_string(), path.to_path_buf()))
}

fn grant(label: &str, path: &Path) {
    PDF_GRANTS
        .lock()
        .unwrap()
        .insert((label.to_string(), path.to_path_buf()));
}

/// A PDF target: the authorized `outPath`, or one picked in a save dialog.
fn pdf_target(
    app: &AppHandle,
    window: &WebviewWindow,
    default_name: &Value,
    out_path: &Value,
) -> Result<Option<PathBuf>, String> {
    let label = window.label();
    if let Some(out) = out_path.as_str().map(PathBuf::from) {
        if !granted(label, &out) {
            return Err("export target is not an authorized path".into());
        }
        return Ok(Some(out));
    }
    let lang = windows::lang(app);
    let base = default_name
        .as_str()
        .map(|n| safe_name(n, t(&lang, S::Untitled)))
        .unwrap_or_else(|| t(&lang, S::Untitled).to_string());
    let current = doc_path(app, label);
    let picked = save_dialog(
        app,
        window,
        &with_ext(&base, "pdf"),
        "PDF",
        &["pdf"],
        current.as_deref(),
    );
    if let Some(path) = &picked {
        grant(label, path);
    }
    Ok(picked)
}

fn open_generated(app: &AppHandle, path: &Path) {
    if std::env::var_os("DTO_EXPORT_DIR").is_none() {
        let _ = app.opener().open_path(path.to_string_lossy(), None::<&str>);
    }
}

/// `docs:export-pdf(defaultName, pageWidthTwips, pageHeightTwips, outPath?, scale?, links?)`:
/// the editor window prints itself (its print CSS shows the preview sheets).
async fn export_pdf(app: &AppHandle, window: &WebviewWindow, args: &[Value]) -> IpcResult {
    let Some((w, h)) = page_points(arg(args, 1), arg(args, 2)) else {
        return Ok(json!({ "ok": false, "error": "invalid page size or scale" }));
    };
    let target = match pdf_target(app, window, arg(args, 0), arg(args, 3)) {
        Ok(Some(path)) => path,
        Ok(None) => return Ok(json!({ "ok": false })),
        Err(error) => return Ok(json!({ "ok": false, "error": error })),
    };
    match pdf::print_webview(window, Output::File(target.clone()), Page::sheet(w, h)).await {
        Ok(_) => {
            open_generated(app, &target);
            Ok(json!({ "ok": true, "path": target.to_string_lossy() }))
        }
        Err(error) => Ok(json!({ "ok": false, "error": error, "path": target.to_string_lossy() })),
    }
}

/// `docs:print-pdf-buffer(w, h, scale?)`: one group of a mixed-paper export, as base64.
async fn print_pdf_buffer(app: &AppHandle, window: &WebviewWindow, args: &[Value]) -> IpcResult {
    let Some((w, h)) = page_points(arg(args, 0), arg(args, 1)) else {
        return Ok(json!({ "ok": false, "error": "invalid page size or scale" }));
    };
    let temp = std::env::temp_dir().join(format!(
        "dto-docs-part-{}.pdf",
        app.state::<AppState>().next_id()
    ));
    let printed = pdf::print_webview(window, Output::File(temp.clone()), Page::sheet(w, h)).await;
    let read = printed.and_then(|_| std::fs::read(&temp).map_err(|e| e.to_string()));
    let _ = std::fs::remove_file(&temp);
    match read {
        Ok(bytes) => Ok(json!({
            "ok": true,
            "base64": base64::engine::general_purpose::STANDARD.encode(bytes),
        })),
        Err(error) => Ok(json!({ "ok": false, "error": error })),
    }
}

/// `docs:write-merged-pdf(defaultName, bytes, outPath?)`: the JS side merged
/// the groups with pdf-lib (js-handlers.ts); only the write lands here.
async fn write_merged_pdf(app: &AppHandle, window: &WebviewWindow, args: &[Value]) -> IpcResult {
    let Some(bytes) = bytes_arg(arg(args, 1)) else {
        return Ok(json!({ "ok": false, "error": "docs: bad export request" }));
    };
    let target = match pdf_target(app, window, arg(args, 0), arg(args, 2)) {
        Ok(Some(path)) => path,
        Ok(None) => return Ok(json!({ "ok": false })),
        Err(error) => return Ok(json!({ "ok": false, "error": error })),
    };
    match write_atomic(&target, &bytes) {
        Ok(()) => {
            open_generated(app, &target);
            Ok(json!({ "ok": true, "path": target.to_string_lossy() }))
        }
        Err(err) => {
            Ok(json!({ "ok": false, "error": err.to_string(), "path": target.to_string_lossy() }))
        }
    }
}

/// `docs:print(scale?, job?, paper?)`: the system print panel on the document's paper.
async fn print(app: &AppHandle, window: &WebviewWindow, args: &[Value]) -> IpcResult {
    let paper = arg(args, 2);
    let page = paper
        .get("widthTwips")
        .zip(paper.get("heightTwips"))
        .and_then(|(w, h)| page_points(w, h))
        .map(|(w, h)| Page::sheet(w, h))
        .unwrap_or_else(|| Page::sheet(pdf::A4_POINTS.0, pdf::A4_POINTS.1));
    let _ = app;
    match pdf::print_webview(
        window,
        Output::Dialog {
            parent: window.label().to_string(),
        },
        page,
    )
    .await
    {
        Ok(true) => Ok(json!({ "ok": true })),
        Ok(false) => Ok(json!({ "ok": false })),
        Err(error) => Ok(json!({ "ok": false, "error": error })),
    }
}

// ---- sheet-by-sheet PDF (macOS) ----

/// Most sheets one export may capture: a guard against a runaway request.
const MAX_SHEETS: usize = 5000;

#[cfg(not(target_os = "macos"))]
fn unsupported() -> IpcResult {
    Ok(json!({ "ok": false, "unsupported": true }))
}

/// Parses `[[x, y, width, height], ...]` in CSS px; `None` if any is invalid.
fn sheet_rects(value: &Value) -> Option<Vec<[f64; 4]>> {
    let list = value.as_array()?;
    if list.is_empty() || list.len() > MAX_SHEETS {
        return None;
    }
    list.iter()
        .map(|rect| {
            let n: Vec<f64> = rect.as_array()?.iter().filter_map(Value::as_f64).collect();
            let ok = n.len() == 4
                && n.iter().all(|v| v.is_finite())
                && n[2] > 0.0
                && n[3] > 0.0
                && n[2] < 100_000.0
                && n[3] < 100_000.0;
            ok.then(|| [n[0], n[1], n[2], n[3]])
        })
        .collect()
}

/// Run `job` on the main thread with the window's web view and NSWindow.
#[cfg(target_os = "macos")]
async fn on_web_view<T: Send + 'static>(
    window: &WebviewWindow,
    job: impl FnOnce(*mut std::ffi::c_void, *mut std::ffi::c_void, Box<dyn FnOnce(T) + Send>)
        + Send
        + 'static,
    limit: Duration,
) -> Result<T, String> {
    let (tx, rx) = tokio::sync::oneshot::channel::<T>();
    let reply: Box<dyn FnOnce(T) + Send> = Box::new(move |value| {
        let _ = tx.send(value);
    });
    window
        .with_webview(move |webview| job(webview.inner(), webview.ns_window(), reply))
        .map_err(|e| e.to_string())?;
    match tokio::time::timeout(limit, rx).await {
        Ok(Ok(value)) => Ok(value),
        Ok(Err(_)) => Err("the web view did not answer".into()),
        Err(_) => Err("the web view timed out".into()),
    }
}

/// `docs:sheets-media(print: bool)`: lay the page out for print or screen media.
#[cfg(target_os = "macos")]
async fn sheets_media(window: &WebviewWindow, args: &[Value]) -> IpcResult {
    let on = arg(args, 0).as_bool() == Some(true);
    let done = on_web_view(
        window,
        move |view, _, reply| reply(crate::sheets_macos::set_print_media(view, on)),
        Duration::from_secs(10),
    )
    .await
    .and_then(|r| r);
    Ok(match done {
        Ok(()) => json!({ "ok": true }),
        Err(error) => json!({ "ok": false, "unsupported": true, "error": error }),
    })
}

#[cfg(not(target_os = "macos"))]
async fn sheets_media(_window: &WebviewWindow, _args: &[Value]) -> IpcResult {
    unsupported()
}

/// `docs:sheets-capture(rects)`: each sheet as a one-page PDF, in base64.
async fn sheets_capture(window: &WebviewWindow, args: &[Value]) -> IpcResult {
    let Some(rects) = sheet_rects(arg(args, 0)) else {
        return Ok(json!({ "ok": false, "error": "docs: bad sheet list" }));
    };
    #[cfg(target_os = "macos")]
    {
        let mut parts = Vec::with_capacity(rects.len());
        for rect in rects {
            let captured = on_web_view(
                window,
                move |view, _, reply| crate::sheets_macos::capture(view, rect, reply),
                Duration::from_secs(60),
            )
            .await
            .and_then(|r| r);
            match captured {
                Ok(bytes) => parts.push(base64::engine::general_purpose::STANDARD.encode(bytes)),
                Err(error) => return Ok(json!({ "ok": false, "error": error })),
            }
        }
        Ok(json!({ "ok": true, "parts": parts }))
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = (window, rects);
        unsupported()
    }
}

/// `docs:print-pdf-document(bytes, paper?)`: the print panel for a finished PDF.
async fn print_pdf_document(window: &WebviewWindow, args: &[Value]) -> IpcResult {
    let Some(bytes) = bytes_arg(arg(args, 0)) else {
        return Ok(json!({ "ok": false, "error": "docs: bad print request" }));
    };
    let paper = arg(args, 1);
    let (w, h) = paper
        .get("widthTwips")
        .zip(paper.get("heightTwips"))
        .and_then(|(w, h)| page_points(w, h))
        .unwrap_or(pdf::A4_POINTS);
    #[cfg(target_os = "macos")]
    {
        let page = Page::sheet(w, h);
        let outcome = on_web_view(
            window,
            move |_, ns_window, reply| {
                crate::sheets_macos::print_pdf(&bytes, ns_window, page, reply)
            },
            // the print panel stays open as long as the user likes
            Duration::from_secs(1800),
        )
        .await
        .and_then(|r| r);
        Ok(match outcome {
            Ok(true) => json!({ "ok": true }),
            Ok(false) => json!({ "ok": false }),
            Err(error) => json!({ "ok": false, "error": error }),
        })
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = (window, bytes, w, h);
        unsupported()
    }
}

// ---- layout probe (CI): apps/tauri/src/probe, tools/tauri/compare-layout.mjs ----

/// The cases to measure when the app runs with DTO_LAYOUT_PROBE_OUT, else null.
pub fn probe_config() -> Value {
    if std::env::var_os("DTO_LAYOUT_PROBE_OUT").is_none() {
        return Value::Null;
    }
    let cases = std::env::var_os("DTO_LAYOUT_PROBE_CASES")
        .and_then(|path| std::fs::read_to_string(path).ok())
        .and_then(|text| serde_json::from_str::<Value>(&text).ok())
        .filter(Value::is_array)
        .unwrap_or_else(|| json!([]));
    json!({ "cases": cases })
}

/// Write the probe's measurements and end the run.
pub fn probe_result(app: &AppHandle, result: &Value) -> IpcResult {
    let Some(out) = std::env::var_os("DTO_LAYOUT_PROBE_OUT").map(PathBuf::from) else {
        return Ok(Value::Null);
    };
    let text = serde_json::to_string_pretty(result).map_err(|e| e.to_string())?;
    write_atomic(&out, text.as_bytes()).map_err(|e| e.to_string())?;
    println!("DTO_PROBE_DONE {}", out.display());
    let app = app.clone();
    std::thread::spawn(move || {
        std::thread::sleep(Duration::from_millis(200));
        app.exit(0);
    });
    Ok(Value::Null)
}

/// Open a Word document window (`win:new`), optionally with a document.
pub fn open_window(app: &AppHandle, path: Option<PathBuf>) -> IpcResult {
    windows::open_document(app, DocKind::Docs, path)
        .map(|_| json!(true))
        .map_err(|e| e.to_string())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sheet_rects_accepts_only_finite_positive_boxes() {
        let ok = sheet_rects(&json!([[0, 8, 794, 1123], [0.5, 1140.25, 794, 1123]])).unwrap();
        assert_eq!(ok[1], [0.5, 1140.25, 794.0, 1123.0]);
        assert!(sheet_rects(&json!([])).is_none());
        assert!(sheet_rects(&json!([[0, 0, 0, 10]])).is_none());
        assert!(sheet_rects(&json!([[0, 0, 10]])).is_none());
        assert!(sheet_rects(&json!([[0, "a", 10, 10]])).is_none());
        assert!(sheet_rects(&json!("x")).is_none());
    }

    #[test]
    fn page_geometry_is_bounded_like_electron() {
        assert_eq!(
            page_points(&json!(11906), &json!(16838)),
            Some((595.3, 841.9))
        );
        assert_eq!(page_points(&json!(0), &json!(16838)), None);
        assert_eq!(page_points(&json!(1e9), &json!(16838)), None);
        assert_eq!(page_points(&json!("a"), &json!(16838)), None);
    }

    #[test]
    fn tagged_bytes_decode() {
        assert_eq!(
            bytes_arg(&json!({ "__dtoBytes": "AQID" })),
            Some(vec![1, 2, 3])
        );
        assert_eq!(bytes_arg(&json!({})), None);
    }

    #[test]
    fn export_names_swap_the_extension() {
        assert_eq!(with_ext("Bài 1.docx", "pdf"), "Bài 1.pdf");
        assert_eq!(with_ext("Bài 1", "docx"), "Bài 1.docx");
    }

    #[test]
    fn unique_names_count_up() {
        let dir = tempfile::tempdir().unwrap();
        std::fs::write(dir.path().join("a.docx"), b"x").unwrap();
        assert_eq!(
            unique_path_in(dir.path(), "a.docx"),
            dir.path().join("a (2).docx")
        );
        assert_eq!(
            unique_path_in(dir.path(), "b.docx"),
            dir.path().join("b.docx")
        );
    }
}
