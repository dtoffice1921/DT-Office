//! Custom URL schemes the renderers already use under Electron
//! (`md-asset:`, `html-asset:`, `html-preview:`) plus `dto-print:` for the
//! hidden print windows.

use std::borrow::Cow;
use std::path::Path;
use std::time::Duration;

use tauri::http::{Request, Response, StatusCode};
use tauri::{Manager, Runtime, UriSchemeContext, UriSchemeResponder};

use crate::files::{is_image, mime_for, url_path_to_file};
use crate::state::{AppState, DocKind};

fn respond(status: StatusCode, mime: &str, body: Vec<u8>) -> Response<Cow<'static, [u8]>> {
    Response::builder()
        .status(status)
        .header("Content-Type", mime)
        .header("Cache-Control", "no-store")
        .header("Access-Control-Allow-Origin", "*")
        .body(Cow::Owned(body))
        .unwrap()
}

fn not_found() -> Response<Cow<'static, [u8]>> {
    respond(StatusCode::NOT_FOUND, "text/plain", Vec::new())
}

fn serve_file(path: &Path) -> Response<Cow<'static, [u8]>> {
    match std::fs::read(path) {
        Ok(bytes) => respond(StatusCode::OK, mime_for(path), bytes),
        Err(_) => not_found(),
    }
}

/// `md-asset:///abs/path.png`: images referenced by a Markdown document.
pub fn md_asset<R: Runtime>(
    _ctx: UriSchemeContext<'_, R>,
    request: Request<Vec<u8>>,
) -> Response<Cow<'static, [u8]>> {
    let path = url_path_to_file(request.uri().path());
    if !path.is_absolute() || !is_image(&path) {
        return respond(StatusCode::FORBIDDEN, "text/plain", Vec::new());
    }
    serve_file(&path)
}

/// `html-asset://local/abs/dir/file`: relative assets of an open HTML document,
/// limited to the folders of HTML documents currently open.
pub fn html_asset<R: Runtime>(
    ctx: UriSchemeContext<'_, R>,
    request: Request<Vec<u8>>,
) -> Response<Cow<'static, [u8]>> {
    let path = url_path_to_file(request.uri().path());
    let state = ctx.app_handle().state::<AppState>();
    let allowed = state.docs.lock().unwrap().values().any(|doc| {
        doc.kind == DocKind::Html
            && doc
                .path
                .as_deref()
                .and_then(Path::parent)
                .is_some_and(|dir| path.starts_with(dir))
    });
    if !allowed || path.components().any(|c| c.as_os_str() == "..") {
        return respond(StatusCode::FORBIDDEN, "text/plain", Vec::new());
    }
    serve_file(&path)
}

/// `html-preview://view-<window label>/`: the live preview document.
///
/// The renderer pushes the text (`html:preview-update`, a fire-and-forget IPC)
/// and reloads the frame right after. Electron delivered the two in order;
/// Tauri's IPC and scheme requests are independent, so the answer waits a
/// moment for an in-flight push to land.
pub fn html_preview<R: Runtime>(
    ctx: UriSchemeContext<'_, R>,
    request: Request<Vec<u8>>,
    responder: UriSchemeResponder,
) {
    let app = ctx.app_handle().clone();
    std::thread::spawn(move || {
        std::thread::sleep(Duration::from_millis(PREVIEW_SETTLE_MS));
        let host = request.uri().host().unwrap_or_default();
        let Some(label) = host.strip_prefix("view-") else {
            responder.respond(not_found());
            return;
        };
        let state = app.state::<AppState>();
        let body = state
            .docs
            .lock()
            .unwrap()
            .get(label)
            .map(|doc| doc.preview.clone().into_bytes());
        responder.respond(match body {
            Some(body) => respond(StatusCode::OK, "text/html; charset=utf-8", body),
            None => not_found(),
        });
    });
}

const PREVIEW_SETTLE_MS: u64 = 30;

/// `dto-print://job-<id>/`: the document a hidden print window renders.
pub fn print_job<R: Runtime>(
    _ctx: UriSchemeContext<'_, R>,
    request: Request<Vec<u8>>,
) -> Response<Cow<'static, [u8]>> {
    let host = request.uri().host().unwrap_or_default();
    let Some(id) = host
        .strip_prefix("job-")
        .and_then(|id| id.parse::<u64>().ok())
    else {
        return not_found();
    };
    match crate::pdf::job_html(id) {
        // see apps/tauri/src/compat/md-asset-host.ts: a host-less scheme URL
        // never reaches a Tauri scheme handler
        Some(html) => respond(
            StatusCode::OK,
            "text/html; charset=utf-8",
            html.replace("md-asset:///", "md-asset://local/")
                .into_bytes(),
        ),
        None => not_found(),
    }
}

/// `genoffice-docx-media://handoff/<token>`: the bytes of a Word document the
/// editor just opened (docs.rs), fetched once by the renderer.
pub fn docx_media<R: Runtime>(
    _ctx: UriSchemeContext<'_, R>,
    request: Request<Vec<u8>>,
) -> Response<Cow<'static, [u8]>> {
    if request.uri().host() != Some("handoff") {
        return not_found();
    }
    let token = request.uri().path().trim_start_matches('/');
    match crate::docs::take_handoff(token) {
        Some(bytes) => respond(
            StatusCode::OK,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            bytes,
        ),
        None => not_found(),
    }
}
