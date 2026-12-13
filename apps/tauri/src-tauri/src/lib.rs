//! DT Office on Tauri (phase 2: Word, Markdown and HTML editors, macOS arm64 target).
//!
//! The web renderers of apps/markdown and apps/html run unchanged; their
//! Electron preloads are rebuilt against a JS `electron` shim (apps/tauri/src)
//! that forwards every channel to `ipc::ipc_invoke`.

mod ai_settings;
mod docs;
mod docx_password;
mod files;
mod fonts;
mod ipc;
mod mcp;
mod menu;
mod pdf;
#[cfg(target_os = "linux")]
mod pdf_linux;
#[cfg(target_os = "macos")]
mod pdf_macos;
mod perf;
mod protocols;
mod recovery;
#[cfg(target_os = "macos")]
mod sheets_macos;
mod sidecar;
mod state;
mod strings;
mod windows;

use std::path::PathBuf;

#[cfg(target_os = "macos")]
use tauri::RunEvent;
use tauri::{Manager, WebviewUrl, WebviewWindowBuilder};

use state::AppState;

fn open_launcher(app: &tauri::AppHandle) {
    if let Some(win) = app.get_webview_window("launcher") {
        let _ = win.show();
        let _ = win.set_focus();
        return;
    }
    let built = WebviewWindowBuilder::new(
        app,
        "launcher",
        WebviewUrl::App("launcher/index.html".into()),
    )
    .title("DT Office")
    .inner_size(620.0, 440.0)
    .resizable(false)
    .build();
    if let Err(err) = built {
        eprintln!("[dt-office] launcher: {err}");
    }
}

/// Document paths passed on the command line (`open -a "DT Office Lite" --args a.md`).
fn argv_documents() -> Vec<PathBuf> {
    std::env::args()
        .skip(1)
        .filter(|a| !a.starts_with('-'))
        .map(PathBuf::from)
        .filter(|p| p.is_file())
        .collect()
}

pub fn run() {
    let started = std::time::Instant::now();
    let app = tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_opener::init())
        .register_uri_scheme_protocol("md-asset", protocols::md_asset)
        .register_uri_scheme_protocol("html-asset", protocols::html_asset)
        .register_asynchronous_uri_scheme_protocol("html-preview", protocols::html_preview)
        .register_uri_scheme_protocol("dto-print", protocols::print_job)
        .register_uri_scheme_protocol("genoffice-docx-media", protocols::docx_media)
        .invoke_handler(tauri::generate_handler![
            ipc::ipc_invoke,
            ipc::ipc_send,
            ipc::open_document_dialog,
            ipc::new_document,
            ipc::report_ready,
            perf::perf_log,
        ])
        .setup(move |app| {
            let settings = state::load_settings(app.handle());
            let mut app_state = AppState::new(settings);
            app_state.started = started;
            app.manage(app_state);
            // index the system fonts while the first window loads
            std::thread::spawn(fonts::warm_up);
            app.set_menu(menu::build(app.handle())?)?;
            app.on_menu_event(menu::handle);
            // the live MCP server (open documents) runs in the document engine
            sidecar::start_early(app.handle());
            let docs = argv_documents();
            if docs.is_empty() {
                open_launcher(app.handle());
            } else {
                for path in docs {
                    windows::open_path(app.handle(), path);
                }
            }
            Ok(())
        })
        .on_window_event(windows::on_window_event)
        .build(tauri::generate_context!())
        .expect("error while building DT Office");

    #[allow(clippy::single_match)]
    app.run(|app, event| match event {
        // Finder "Open With" / dropping files on the Dock icon
        #[cfg(target_os = "macos")]
        RunEvent::Opened { urls } => {
            for url in urls {
                if let Ok(path) = url.to_file_path() {
                    windows::open_path(app, path);
                }
            }
        }
        #[cfg(target_os = "macos")]
        RunEvent::Reopen {
            has_visible_windows: false,
            ..
        } => open_launcher(app),
        _ => {
            let _ = app;
        }
    });
}
