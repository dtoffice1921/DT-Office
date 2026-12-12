//! The AI model settings window. The Electron build shows this pane inside
//! its home window; the Lite build has no home window, so the editors' "AI
//! settings" buttons open it on its own. Its page reads and saves the settings
//! through the sidecar, which runs the Electron AI code.

use tauri::{AppHandle, Manager, WebviewUrl, WebviewWindowBuilder};

use crate::strings::{t, S};

pub const LABEL: &str = "ai-settings";

pub fn open(app: &AppHandle) -> Result<(), String> {
    if let Some(win) = app.get_webview_window(LABEL) {
        let _ = win.unminimize();
        let _ = win.set_focus();
        return Ok(());
    }
    let title = t(&crate::windows::lang(app), S::AiSettings);
    WebviewWindowBuilder::new(app, LABEL, WebviewUrl::App("ai-settings/index.html".into()))
        .title(title)
        .inner_size(760.0, 760.0)
        .min_inner_size(560.0, 480.0)
        .build()
        .map_err(|err| err.to_string())?;
    // the sidecar keeps a WebContents for the window, so the settings page
    // hears `ai:settings-changed` like the editors do
    crate::sidecar::observe(app, LABEL);
    Ok(())
}
