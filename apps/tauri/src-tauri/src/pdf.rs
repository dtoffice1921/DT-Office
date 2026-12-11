//! PDF export and printing without Electron's `printToPDF`.
//!
//! The document is loaded into a hidden web view (`dto-print://job-<id>/`),
//! the page signals readiness (fonts and images decoded) through its title,
//! then the platform print operation runs:
//! - macOS: `WKWebView printOperationWithPrintInfo:` with an `NSPrintSaveJob`
//!   disposition, which writes a paginated A4 PDF honouring `@media print`;
//! - Linux (dev/CI only): WebKitGTK's print operation to a PDF file.

use std::collections::HashMap;
use std::path::PathBuf;
use std::sync::{LazyLock, Mutex};
use std::time::Duration;

use tauri::webview::PageLoadEvent;
use tauri::{AppHandle, Manager, WebviewUrl, WebviewWindow, WebviewWindowBuilder};

use crate::state::AppState;

/// A4 at 96 CSS px per inch, the layout width the print view starts from.
const VIEW_WIDTH: f64 = 794.0;
const VIEW_HEIGHT: f64 = 1123.0;
/// Page margins in inches, as the Electron `printToPDF` calls used.
pub const MARGIN_INCHES: f64 = 0.6;

const READY_MARK: &str = "__dto_print_ready__";

/// Same readiness probe as electron-utils PRINT_READY_SCRIPT, capped at 5 s so
/// a script that never yields cannot wedge printing; reports via the title.
/// No requestAnimationFrame: a hidden window never ticks it.
const READY_SCRIPT: &str = r#"(function () {
  var original = document.title;
  var done = function () {
    document.title = '__dto_print_ready__';
    setTimeout(function () { document.title = original; }, 0);
  };
  var waits = [document.fonts ? document.fonts.ready : null].concat(
    Array.from(document.images).map(function (i) { return i.decode().catch(function () {}); })
  );
  Promise.race([
    Promise.all(waits),
    new Promise(function (r) { setTimeout(r, 5000); })
  ]).then(function () { setTimeout(done, 100); }, done);
})();"#;

static JOBS: LazyLock<Mutex<HashMap<u64, String>>> = LazyLock::new(|| Mutex::new(HashMap::new()));

pub fn job_html(id: u64) -> Option<String> {
    JOBS.lock().unwrap().get(&id).cloned()
}

#[derive(Clone, Debug)]
pub enum Output {
    /// Write a PDF to this path without any dialog.
    File(PathBuf),
    /// Show the system print panel (which also offers "Save as PDF") on the
    /// document window labelled `parent`: the print view's own window is hidden,
    /// so a panel attached to it would never be seen.
    Dialog { parent: String },
}

/// Outcome of a print run: `Ok(true)` done, `Ok(false)` the user canceled.
pub type PrintOutcome = Result<bool, String>;

pub async fn render(app: &AppHandle, html: String, output: Output) -> PrintOutcome {
    let id = app.state::<AppState>().next_id();
    // DTO_DUMP_PRINT_DIR: keep the exact print document, to compare engines
    if let Some(dir) = std::env::var_os("DTO_DUMP_PRINT_DIR") {
        let _ = std::fs::write(
            PathBuf::from(dir).join(format!("print-job-{id}.html")),
            &html,
        );
    }
    JOBS.lock().unwrap().insert(id, html);
    let result = render_job(app, id, output).await;
    JOBS.lock().unwrap().remove(&id);
    if let Some(win) = app.get_webview_window(&format!("print-{id}")) {
        let _ = win.destroy();
    }
    result
}

async fn render_job(app: &AppHandle, id: u64, output: Output) -> PrintOutcome {
    let (tx, mut rx) = tokio::sync::mpsc::unbounded_channel::<()>();
    let url: tauri::Url = format!("dto-print://job-{id}/")
        .parse()
        .map_err(|e| format!("bad print url: {e}"))?;
    let window =
        WebviewWindowBuilder::new(app, format!("print-{id}"), WebviewUrl::CustomProtocol(url))
            .title("DT Office print")
            .visible(false)
            .inner_size(VIEW_WIDTH, VIEW_HEIGHT)
            .on_page_load(|win, payload| {
                debug_log(&format!(
                    "print page load {:?} {}",
                    payload.event(),
                    payload.url()
                ));
                if payload.event() == PageLoadEvent::Finished {
                    let _ = win.eval(READY_SCRIPT);
                }
            })
            .on_document_title_changed(move |_win, title| {
                debug_log(&format!("print title {title}"));
                if title == READY_MARK {
                    let _ = tx.send(());
                }
            })
            .build()
            .map_err(|e| format!("print window: {e}"))?;

    // the probe itself gives up after 5 s; this only covers a page that never loads
    if tokio::time::timeout(Duration::from_secs(20), rx.recv())
        .await
        .is_err()
    {
        return Err("print document did not finish loading".into());
    }
    print_window(&window, output).await
}

async fn print_window(window: &WebviewWindow, output: Output) -> PrintOutcome {
    let (tx, rx) = tokio::sync::oneshot::channel::<PrintOutcome>();
    let done: Box<dyn FnOnce(PrintOutcome) + Send> = Box::new(move |outcome| {
        let _ = tx.send(outcome);
    });
    let app = window.app_handle().clone();
    #[cfg(target_os = "macos")]
    let scheduled = window.with_webview(move |webview| {
        let host = match &output {
            Output::Dialog { parent } => app
                .get_webview_window(parent)
                .and_then(|w| w.ns_window().ok())
                .unwrap_or_else(|| webview.ns_window()),
            Output::File(_) => webview.ns_window(),
        };
        crate::pdf_macos::run(webview.inner(), host, output, done);
    });
    #[cfg(target_os = "linux")]
    let scheduled = window.with_webview(move |webview| {
        let parent = match &output {
            Output::Dialog { parent } => app
                .get_webview_window(parent)
                .and_then(|w| w.gtk_window().ok()),
            Output::File(_) => None,
        };
        crate::pdf_linux::run(webview.inner(), parent, output, done);
    });
    #[cfg(not(any(target_os = "macos", target_os = "linux")))]
    let scheduled: tauri::Result<()> = {
        let _ = (window, output);
        done(Err("printing is not implemented on this platform".into()));
        Ok(())
    };
    scheduled.map_err(|e| format!("print: {e}"))?;
    // a system print panel can stay open as long as the user likes
    match tokio::time::timeout(Duration::from_secs(1800), rx).await {
        Ok(Ok(outcome)) => outcome,
        Ok(Err(_)) => Err("print operation ended without a result".into()),
        Err(_) => Err("print operation timed out".into()),
    }
}

pub fn debug_log(message: &str) {
    if std::env::var_os("DTO_DEBUG").is_some() {
        eprintln!("[dt-office] {message}");
    }
}
