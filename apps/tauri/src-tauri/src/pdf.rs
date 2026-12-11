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
/// Page margins in inches where the document sets none: Electron's
/// `printToPDF({ margins: 0.6 in })`.
pub const MARGIN_INCHES: f64 = 0.6;

/// Page margins in inches.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Margins {
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
    pub left: f64,
}

impl Default for Margins {
    fn default() -> Self {
        Margins {
            top: MARGIN_INCHES,
            right: MARGIN_INCHES,
            bottom: MARGIN_INCHES,
            left: MARGIN_INCHES,
        }
    }
}

impl Margins {
    /// Parses the probe's `top,right,bottom,left` list; an empty or invalid
    /// side keeps the default.
    fn from_probe(list: &str) -> Self {
        let mut margins = Margins::default();
        let sides: Vec<Option<f64>> = list
            .split(',')
            .map(|v| {
                v.trim()
                    .parse::<f64>()
                    .ok()
                    .filter(|x| x.is_finite() && *x >= 0.0)
            })
            .collect();
        if sides.len() == 4 {
            if let Some(v) = sides[0] {
                margins.top = v;
            }
            if let Some(v) = sides[1] {
                margins.right = v;
            }
            if let Some(v) = sides[2] {
                margins.bottom = v;
            }
            if let Some(v) = sides[3] {
                margins.left = v;
            }
        }
        margins
    }
}

/// A4 in points.
pub const A4_POINTS: (f64, f64) = (595.2756, 841.8898);

/// Paper size in points and margins in inches for one print run.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Page {
    pub width: f64,
    pub height: f64,
    pub margins: Margins,
    /// Native print scale (1.0 = the engine's own size). Applied by the print
    /// system rather than a CSS zoom: WebKit drops forced page breaks
    /// (`break-after: page`) when the root element is zoomed for print.
    pub scale: f64,
}

/// The native scale that makes WebKit print a CSS pixel as Chromium does
/// (0.75 pt). WebKit on macOS prints one as 0.8 pt; WebKitGTK as 0.9375 pt.
#[cfg(target_os = "linux")]
pub const WEBKIT_PRINT_SCALE: f64 = 0.8;
#[cfg(not(target_os = "linux"))]
pub const WEBKIT_PRINT_SCALE: f64 = 0.75 / 0.8;

/// The native scale for the Word editor's print `scale` argument (the
/// renderer prints its zoomed preview at the inverse zoom, print-zoom.ts).
pub fn sheet_scale(renderer_scale: Option<f64>) -> f64 {
    let s = renderer_scale
        .filter(|s| s.is_finite() && *s > 0.0)
        .unwrap_or(1.0);
    (WEBKIT_PRINT_SCALE * s).clamp(0.1, 4.0)
}

impl Page {
    pub fn a4(margins: Margins) -> Self {
        Page {
            width: A4_POINTS.0,
            height: A4_POINTS.1,
            margins,
            scale: 1.0,
        }
    }

    /// A sheet whose content carries its own margins (the Word editor's
    /// preview pages are the full paper, padding included).
    pub fn sheet(width: f64, height: f64, scale: f64) -> Self {
        Page {
            width,
            height,
            scale,
            margins: Margins {
                top: 0.0,
                right: 0.0,
                bottom: 0.0,
                left: 0.0,
            },
        }
    }

    pub fn is_a4(&self) -> bool {
        (self.width - A4_POINTS.0).abs() < 0.5 && (self.height - A4_POINTS.1).abs() < 0.5
    }
}

const READY_MARK: &str = "__dto_print_ready__";

/// Same readiness probe as electron-utils PRINT_READY_SCRIPT, capped at 5 s so
/// a script that never yields cannot wedge printing; reports via the title.
/// No requestAnimationFrame: a hidden window never ticks it.
///
/// It also reports the document's `@page` margins: Chromium's printToPDF lets
/// them win over the margins Electron passes (the Markdown print CSS sets
/// 2 cm), while WebKit ignores them, so they are applied natively instead.
///
/// And it zooms the document by 0.9375: WebKit prints a CSS pixel as 0.8 pt
/// (1 pt per px, laid out 1.25x wider and shrunk to fit), Chromium as 0.75 pt
/// (96 px per inch). With the zoom, text size and line width match Electron.
const READY_SCRIPT: &str = r#"(function () {
  var original = document.title;
  var root = document.documentElement;
  var zoom = parseFloat(getComputedStyle(root).zoom) || 1;
  root.style.zoom = String(zoom * 0.75 / 0.8);
  var perInch = { px: 96, in: 1, cm: 2.54, mm: 25.4, pt: 72, pc: 6, q: 101.6 };
  var toInches = function (value) {
    var m = /^(-?[0-9.]+)([a-z]*)$/i.exec(String(value).trim());
    if (!m) return null;
    var n = parseFloat(m[1]);
    if (n === 0) return 0;
    var per = perInch[(m[2] || 'px').toLowerCase()];
    return per && n > 0 ? n / per : null;
  };
  var margins = ['', '', '', ''];
  var visit = function (rules) {
    Array.from(rules || []).forEach(function (rule) {
      if (rule.type === 4 && !/^(|.*\b(print|all)\b.*)$/i.test(rule.media.mediaText)) return;
      if (rule.type === 4) return visit(rule.cssRules);
      if (rule.type !== 6 || rule.selectorText) return;
      ['top', 'right', 'bottom', 'left'].forEach(function (side, i) {
        var inches = toInches(rule.style.getPropertyValue('margin-' + side));
        if (inches !== null) margins[i] = String(inches);
      });
    });
  };
  Array.from(document.styleSheets).forEach(function (sheet) {
    try { visit(sheet.cssRules); } catch (e) {}
  });
  var done = function () {
    document.title = '__dto_print_ready__|' + margins.join(',');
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
    let (tx, mut rx) = tokio::sync::mpsc::unbounded_channel::<Margins>();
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
                if let Some(list) = title
                    .strip_prefix(READY_MARK)
                    .and_then(|rest| rest.strip_prefix('|'))
                {
                    let _ = tx.send(Margins::from_probe(list));
                }
            })
            .build()
            .map_err(|e| format!("print window: {e}"))?;

    // the probe itself gives up after 5 s; this only covers a page that never loads
    let margins = match tokio::time::timeout(Duration::from_secs(20), rx.recv()).await {
        Ok(Some(margins)) => margins,
        _ => return Err("print document did not finish loading".into()),
    };
    debug_log(&format!("print margins {margins:?}"));
    print_window(&window, output, Page::a4(margins)).await
}

/// Print a window's own web view as it stands (its `@media print` rules
/// decide what shows): the Word editor prints its pagination preview.
pub async fn print_webview(window: &WebviewWindow, output: Output, page: Page) -> PrintOutcome {
    print_window(window, output, page).await
}

async fn print_window(window: &WebviewWindow, output: Output, page: Page) -> PrintOutcome {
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
        crate::pdf_macos::run(webview.inner(), host, output, page, done);
    });
    #[cfg(target_os = "linux")]
    let scheduled = window.with_webview(move |webview| {
        let parent = match &output {
            Output::Dialog { parent } => app
                .get_webview_window(parent)
                .and_then(|w| w.gtk_window().ok()),
            Output::File(_) => None,
        };
        crate::pdf_linux::run(webview.inner(), parent, output, page, done);
    });
    #[cfg(not(any(target_os = "macos", target_os = "linux")))]
    let scheduled: tauri::Result<()> = {
        let _ = (window, output, page);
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn probe_margins_override_per_side() {
        let m = Margins::from_probe("0.7874015748031495,,1,0");
        assert!((m.top - 0.787).abs() < 1e-3);
        assert_eq!(m.right, MARGIN_INCHES);
        assert_eq!(m.bottom, 1.0);
        assert_eq!(m.left, 0.0);
    }

    #[test]
    fn sheet_scale_folds_the_renderer_scale_in() {
        assert_eq!(sheet_scale(None), WEBKIT_PRINT_SCALE);
        assert_eq!(sheet_scale(Some(f64::NAN)), WEBKIT_PRINT_SCALE);
        assert_eq!(sheet_scale(Some(-2.0)), WEBKIT_PRINT_SCALE);
        assert!((sheet_scale(Some(0.5)) - WEBKIT_PRINT_SCALE * 0.5).abs() < 1e-9);
        assert_eq!(sheet_scale(Some(1e6)), 4.0);
    }

    #[test]
    fn probe_without_page_rule_keeps_electron_defaults() {
        assert_eq!(Margins::from_probe(",,,"), Margins::default());
        assert_eq!(Margins::from_probe("garbage"), Margins::default());
        assert_eq!(Margins::from_probe("-1,NaN,inf,"), Margins::default());
    }
}
