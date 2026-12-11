//! Linux print backend (WebKitGTK). Not a shipping target: it exists so the
//! whole export pipeline can be exercised on Linux CI and dev containers.

use std::sync::{Arc, Mutex};

use gtk::prelude::*;
use webkit2gtk::{PrintOperation, PrintOperationExt};

use crate::pdf::{Output, Page, PrintOutcome};

type Done = Box<dyn FnOnce(PrintOutcome) + Send>;

pub fn run(
    webview: webkit2gtk::WebView,
    parent: Option<gtk::ApplicationWindow>,
    output: Output,
    page: Page,
    done: Done,
) {
    let done = Arc::new(Mutex::new(Some(done)));
    let finish = move |outcome: PrintOutcome| {
        if let Some(done) = done.lock().unwrap().take() {
            done(outcome);
        }
    };

    let operation = PrintOperation::new(&webview);
    let setup = gtk::PageSetup::new();
    let margins = page.margins;
    let paper = if page.is_a4() {
        gtk::PaperSize::new(Some("iso_a4"))
    } else {
        gtk::PaperSize::new_custom(
            "dto-page",
            "Page",
            page.width,
            page.height,
            gtk::Unit::Points,
        )
    };
    setup.set_paper_size(&paper);
    setup.set_top_margin(margins.top * 25.4, gtk::Unit::Mm);
    setup.set_bottom_margin(margins.bottom * 25.4, gtk::Unit::Mm);
    setup.set_left_margin(margins.left * 25.4, gtk::Unit::Mm);
    setup.set_right_margin(margins.right * 25.4, gtk::Unit::Mm);
    operation.set_page_setup(&setup);

    let on_finish = finish.clone();
    operation.connect_finished(move |_| on_finish(Ok(true)));
    let on_fail = finish.clone();
    operation.connect_failed(move |_, err| on_fail(Err(err.to_string())));

    // GtkPrintSettings counts the scale in percent
    let scale = page.scale * 100.0;
    match output {
        Output::File(path) => {
            let settings = gtk::PrintSettings::new();
            settings.set_scale(scale);
            settings.set_printer("Print to File");
            settings.set("output-file-format", Some("pdf"));
            settings.set(
                "output-uri",
                Some(&format!("file://{}", path.to_string_lossy())),
            );
            operation.set_print_settings(&settings);
            operation.print();
        }
        Output::Dialog { .. } => {
            let settings = gtk::PrintSettings::new();
            settings.set_scale(scale);
            operation.set_print_settings(&settings);
            let parent = parent.map(|w| w.upcast::<gtk::Window>());
            let response = operation.run_dialog(parent.as_ref());
            if response != webkit2gtk::PrintOperationResponse::Print {
                finish(Ok(false));
            }
        }
    }
}
