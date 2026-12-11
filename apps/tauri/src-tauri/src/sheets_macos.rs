//! macOS: the Word editor's PDF taken sheet by sheet, with no print pagination.
//!
//! WebKit's print operation slices the document into pages on its own and
//! drifts away from the editor's preview sheets (about 4 mm per page against
//! Electron). Here the web view lays the page out for print media
//! (`WKWebView.mediaType`), each preview sheet is captured on its own with
//! `createPDFWithConfiguration:` (vector, selectable text), and the JS side
//! scales every sheet onto its paper and joins them (docs-handlers.ts).
//! Printing goes through PDFKit with that finished PDF.

use std::cell::Cell;
use std::ffi::c_void;

use block2::RcBlock;
use objc2::rc::Retained;
use objc2::{msg_send, sel, AnyThread, MainThreadMarker};
use objc2_app_kit::{NSPrintInfo, NSPrintingPaginationMode, NSWindow};
use objc2_core_foundation::{CGPoint, CGRect, CGSize};
use objc2_foundation::{NSData, NSError, NSSize, NSString};
use objc2_pdf_kit::{PDFDocument, PDFPrintScalingMode};
use objc2_web_kit::{WKPDFConfiguration, WKWebView};

use crate::pdf::{Page, PrintOutcome};

pub type Captured = Box<dyn FnOnce(Result<Vec<u8>, String>) + Send>;
type Done = Box<dyn FnOnce(PrintOutcome) + Send>;

/// A sheet's rectangle in page coordinates (CSS px): x, y, width, height.
pub type SheetRect = [f64; 4];

fn web_view<'a>(webview: *mut c_void) -> Result<&'a WKWebView, String> {
    if MainThreadMarker::new().is_none() || webview.is_null() {
        return Err("web view unavailable".into());
    }
    // SAFETY: Tauri hands out the live WKWebView of this window, on the main
    // thread, for the duration of the `with_webview` call.
    Ok(unsafe { &*(webview as *const WKWebView) })
}

/// Lay the page out for print (`true`) or screen (`false`) media.
pub fn set_print_media(webview: *mut c_void, on: bool) -> Result<(), String> {
    let webview = web_view(webview)?;
    let supported: bool = unsafe { msg_send![webview, respondsToSelector: sel!(setMediaType:)] };
    if !supported {
        return Err("needs macOS 11 or later".into());
    }
    let print = NSString::from_str("print");
    unsafe { webview.setMediaType(if on { Some(&print) } else { None }) };
    Ok(())
}

/// One sheet as a one-page PDF, its page the size of `rect` (1 pt per CSS px).
pub fn capture(webview: *mut c_void, rect: SheetRect, done: Captured) {
    let webview = match web_view(webview) {
        Ok(view) => view,
        Err(error) => return done(Err(error)),
    };
    let Some(mtm) = MainThreadMarker::new() else {
        return done(Err("capture off the main thread".into()));
    };
    let supported: bool = unsafe {
        msg_send![webview, respondsToSelector: sel!(createPDFWithConfiguration:completionHandler:)]
    };
    if !supported {
        return done(Err("needs macOS 11 or later".into()));
    }
    // the rect is in the page's content coordinates, which page zoom scales
    // (the layout scale below); the sheets are measured in CSS px
    let zoom = unsafe { webview.pageZoom() };
    let zoom = if zoom.is_finite() && zoom > 0.0 {
        zoom
    } else {
        1.0
    };
    let [x, y, width, height] = rect.map(|v| v * zoom);
    let config = unsafe { WKPDFConfiguration::new(mtm) };
    unsafe { config.setRect(CGRect::new(CGPoint::new(x, y), CGSize::new(width, height))) };
    let done = Cell::new(Some(done));
    let handler = RcBlock::new(move |data: *mut NSData, error: *mut NSError| {
        let Some(done) = done.take() else { return };
        // SAFETY: WebKit passes either PDF data or an error, valid for this call
        match unsafe { (data.as_ref(), error.as_ref()) } {
            (Some(data), _) => done(Ok(data.to_vec())),
            (None, Some(error)) => done(Err(error.localizedDescription().to_string())),
            (None, None) => done(Err("WebKit returned no PDF".into())),
        }
    });
    unsafe { webview.createPDFWithConfiguration_completionHandler(Some(&config), &handler) };
}

/// Show the print panel for a finished PDF, on `page`'s paper at full size.
pub fn print_pdf(bytes: &[u8], ns_window: *mut c_void, page: Page, done: Done) {
    let Some(mtm) = MainThreadMarker::new() else {
        return done(Err("print off the main thread".into()));
    };
    if ns_window.is_null() {
        return done(Err("print: window unavailable".into()));
    }
    // SAFETY: the live NSWindow of the document window, on the main thread
    let window: &NSWindow = unsafe { &*(ns_window as *const NSWindow) };
    let data = NSData::with_bytes(bytes);
    let Some(document) = (unsafe { PDFDocument::initWithData(PDFDocument::alloc(), &data) }) else {
        return done(Err("print: the PDF could not be read".into()));
    };
    let shared = NSPrintInfo::sharedPrintInfo();
    let info: Retained<NSPrintInfo> = unsafe { msg_send![&shared, copy] };
    info.setPaperSize(NSSize::new(page.width, page.height));
    info.setTopMargin(0.0);
    info.setBottomMargin(0.0);
    info.setLeftMargin(0.0);
    info.setRightMargin(0.0);
    info.setHorizontalPagination(NSPrintingPaginationMode::Fit);
    info.setVerticalPagination(NSPrintingPaginationMode::Fit);
    let Some(operation) = (unsafe {
        document.printOperationForPrintInfo_scalingMode_autoRotate(
            Some(&info),
            PDFPrintScalingMode::PageScaleNone,
            true,
            mtm,
        )
    }) else {
        return done(Err("print: PDFKit gave no print operation".into()));
    };
    operation.setShowsPrintPanel(true);
    operation.setShowsProgressPanel(true);
    crate::pdf_macos::run_modal(&operation, window, false, done);
}

/// Lay the page out `scale` times finer than it shows: page zoom `scale`
/// (WebKit rounds line heights to whole pixels at the effective zoom, so
/// 17.92 px lines become 17.75 px at 4, not 17 px) and the view drawn at
/// 1/`scale`, so the page keeps its size and its CSS width on screen.
pub fn set_layout_scale(webview: *mut c_void, scale: f64) -> Result<(), String> {
    let webview = web_view(webview)?;
    let view_scale = sel!(_setViewScale:);
    let supported: bool = unsafe { msg_send![webview, respondsToSelector: view_scale] };
    if !supported {
        return Err("this WebKit cannot scale the view".into());
    }
    unsafe {
        let _: () = msg_send![webview, _setViewScale: 1.0 / scale];
        webview.setPageZoom(scale);
    }
    Ok(())
}
