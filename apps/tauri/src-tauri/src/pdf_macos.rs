//! macOS print backend: `WKWebView printOperationWithPrintInfo:` (macOS 11+).
//!
//! `runOperationModalForWindow:delegate:didRunSelector:contextInfo:` is used
//! rather than `runOperation`, because the synchronous variant returns before
//! WebKit's out-of-process rendering lands and yields blank pages. The
//! delegate's did-run selector is the completion signal.

use std::cell::{Cell, RefCell};
use std::ffi::c_void;

use objc2::rc::Retained;
use objc2::runtime::{AnyObject, Bool, NSObject};
use objc2::{define_class, msg_send, sel, AllocAnyThread, DefinedClass, MainThreadMarker};
use objc2_app_kit::{
    NSPrintInfo, NSPrintJobSavingURL, NSPrintOperation, NSPrintSaveJob, NSPrintScalingFactor,
    NSPrintingPaginationMode, NSView, NSWindow,
};
use objc2_foundation::{NSNumber, NSObjectProtocol, NSSize, NSString, NSURL};
use objc2_web_kit::WKWebView;

use crate::pdf::{Output, Page, PrintOutcome};

type Done = Box<dyn FnOnce(PrintOutcome) + Send>;

pub struct DelegateIvars {
    done: Cell<Option<Done>>,
    /// Save-to-file runs report success; a panel run reports the user's choice.
    to_file: bool,
}

define_class!(
    #[unsafe(super(NSObject))]
    #[name = "DTOfficePrintDelegate"]
    #[ivars = DelegateIvars]
    struct PrintDelegate;

    unsafe impl NSObjectProtocol for PrintDelegate {}

    impl PrintDelegate {
        #[unsafe(method(printOperationDidRun:success:contextInfo:))]
        fn did_run(&self, _operation: &NSPrintOperation, success: Bool, _context: *mut c_void) {
            let to_file = self.ivars().to_file;
            if let Some(done) = self.ivars().done.take() {
                done(match (success.as_bool(), to_file) {
                    (true, _) => Ok(true),
                    (false, true) => Err("the print system did not write the PDF".into()),
                    (false, false) => Ok(false),
                });
            }
            let me = self as *const Self;
            LIVE.with(|live| live.borrow_mut().retain(|d| !std::ptr::eq(&**d, me)));
        }
    }
);

thread_local! {
    /// NSPrintOperation does not retain its delegate: keep it until did-run.
    static LIVE: RefCell<Vec<Retained<PrintDelegate>>> = const { RefCell::new(Vec::new()) };
}

impl PrintDelegate {
    fn new(done: Done, to_file: bool) -> Retained<Self> {
        let this = Self::alloc().set_ivars(DelegateIvars {
            done: Cell::new(Some(done)),
            to_file,
        });
        unsafe { msg_send![super(this), init] }
    }
}

const POINTS_PER_INCH: f64 = 72.0;

/// Runs on the main thread (called from `with_webview`).
pub fn run(webview: *mut c_void, ns_window: *mut c_void, output: Output, page: Page, done: Done) {
    if MainThreadMarker::new().is_none() || webview.is_null() || ns_window.is_null() {
        done(Err("print: web view unavailable".into()));
        return;
    }
    // SAFETY: Tauri hands out the live WKWebView / NSWindow of this webview
    // window, on the main thread, for the duration of this call.
    let webview: &WKWebView = unsafe { &*(webview as *const WKWebView) };
    let window: &NSWindow = unsafe { &*(ns_window as *const NSWindow) };

    unsafe {
        let responds: bool =
            msg_send![webview, respondsToSelector: sel!(printOperationWithPrintInfo:)];
        if !responds {
            done(Err("printing needs macOS 11 or later".into()));
            return;
        }
        // Electron printed with printBackground: true; WebKit exposes the
        // same switch on WKPreferences (macOS 13.3+)
        let config: Retained<AnyObject> = msg_send![webview, configuration];
        let prefs: Retained<AnyObject> = msg_send![&config, preferences];
        let can_set: bool = msg_send![&prefs, respondsToSelector: sel!(setShouldPrintBackgrounds:)];
        if can_set {
            let _: () = msg_send![&prefs, setShouldPrintBackgrounds: true];
        }
    }

    let shared = NSPrintInfo::sharedPrintInfo();
    // a copy: settings must not leak into the shared info other print paths use
    let info: Retained<NSPrintInfo> = unsafe { msg_send![&shared, copy] };
    let margins = page.margins;
    info.setPaperSize(NSSize::new(page.width, page.height));
    info.setTopMargin(margins.top * POINTS_PER_INCH);
    info.setBottomMargin(margins.bottom * POINTS_PER_INCH);
    info.setLeftMargin(margins.left * POINTS_PER_INCH);
    info.setRightMargin(margins.right * POINTS_PER_INCH);
    info.setHorizontallyCentered(false);
    info.setVerticallyCentered(false);
    info.setHorizontalPagination(NSPrintingPaginationMode::Fit);
    info.setVerticalPagination(NSPrintingPaginationMode::Automatic);
    // the print system's own scale: a CSS zoom would cost the forced page breaks
    unsafe {
        let dict = info.dictionary();
        let factor = NSNumber::new_f64(page.scale);
        let _: () = msg_send![&dict, setObject: &*factor, forKey: NSPrintScalingFactor];
    }

    let to_file = matches!(output, Output::File(_));
    if let Output::File(path) = &output {
        let _ = std::fs::remove_file(path);
        let url = NSURL::fileURLWithPath(&NSString::from_str(&path.to_string_lossy()));
        unsafe {
            info.setJobDisposition(NSPrintSaveJob);
            let dict = info.dictionary();
            let _: () = msg_send![&dict, setObject: &*url, forKey: NSPrintJobSavingURL];
        }
    }

    let operation: Retained<NSPrintOperation> =
        unsafe { msg_send![webview, printOperationWithPrintInfo: &*info] };
    operation.setShowsPrintPanel(!to_file);
    operation.setShowsProgressPanel(false);
    // WebKit's print view starts with a zero frame; give it the web view's
    // bounds or AppKit paginates an empty view
    if let Some(view) = operation.view() {
        let frame = unsafe {
            let as_view: &NSView = &*(webview as *const WKWebView as *const NSView);
            as_view.frame()
        };
        view.setFrame(frame);
    }

    let delegate = PrintDelegate::new(done, to_file);
    LIVE.with(|live| live.borrow_mut().push(delegate.clone()));
    unsafe {
        operation.runOperationModalForWindow_delegate_didRunSelector_contextInfo(
            window,
            Some(&delegate),
            Some(sel!(printOperationDidRun:success:contextInfo:)),
            std::ptr::null_mut(),
        );
    }
}
