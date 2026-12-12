//! Native menu bar. On macOS the Edit menu is also what makes Cmd+C/V/X/Z
//! reach the web view, so it must always be present.

use tauri::menu::{
    CheckMenuItemBuilder, Menu, MenuBuilder, MenuEvent, MenuItemBuilder, SubmenuBuilder,
};
use tauri::{AppHandle, Manager, Runtime};

use crate::state::{AppState, DocKind};
use crate::strings::{t, S};

pub fn build<R: Runtime>(app: &AppHandle<R>) -> tauri::Result<Menu<R>> {
    let state = app.state::<AppState>();
    let (lang, theme, tabs) = {
        let s = state.settings.lock().unwrap();
        (s.language.clone(), s.theme.clone(), s.tabs)
    };
    let l = lang.as_str();

    let file = SubmenuBuilder::new(app, t(l, S::File))
        .item(&MenuItemBuilder::with_id("new-docs", t(l, S::NewWord)).build(app)?)
        .item(&MenuItemBuilder::with_id("new-sheets", t(l, S::NewExcel)).build(app)?)
        .item(&MenuItemBuilder::with_id("new-slides", t(l, S::NewPowerPoint)).build(app)?)
        .item(
            &MenuItemBuilder::with_id("new-markdown", t(l, S::NewMarkdown))
                .accelerator("CmdOrCtrl+N")
                .build(app)?,
        )
        .item(
            &MenuItemBuilder::with_id("new-html", t(l, S::NewHtml))
                .accelerator("CmdOrCtrl+Shift+N")
                .build(app)?,
        )
        .item(
            &MenuItemBuilder::with_id("open", t(l, S::Open))
                .accelerator("CmdOrCtrl+O")
                .build(app)?,
        )
        .separator()
        .item(
            &MenuItemBuilder::with_id("save", t(l, S::Save))
                .accelerator("CmdOrCtrl+S")
                .build(app)?,
        )
        .item(
            &MenuItemBuilder::with_id("save-as", t(l, S::SaveAs))
                .accelerator("CmdOrCtrl+Shift+S")
                .build(app)?,
        )
        .separator()
        .item(
            &MenuItemBuilder::with_id("export-pdf", t(l, S::ExportPdf))
                .accelerator("CmdOrCtrl+Shift+E")
                .build(app)?,
        )
        .item(&MenuItemBuilder::with_id("export-docx", t(l, S::ExportWord)).build(app)?)
        .item(
            &MenuItemBuilder::with_id("print", t(l, S::Print))
                .accelerator("CmdOrCtrl+P")
                .build(app)?,
        )
        .separator()
        .item(
            &MenuItemBuilder::with_id("close-window", t(l, S::CloseWindow))
                .accelerator("CmdOrCtrl+W")
                .build(app)?,
        );
    // macOS keeps it in the DT Office menu; elsewhere there is no app menu
    #[cfg(not(target_os = "macos"))]
    let file = file
        .separator()
        .item(&MenuItemBuilder::with_id("mcp-connect", t(l, S::McpConnect)).build(app)?);
    let file = file.build()?;

    let edit = SubmenuBuilder::new(app, t(l, S::Edit))
        .undo()
        .redo()
        .separator()
        .cut()
        .copy()
        .paste()
        .select_all()
        .build()?;

    let theme_menu = SubmenuBuilder::new(app, t(l, S::Theme))
        .item(
            &CheckMenuItemBuilder::with_id("theme:light", t(l, S::ThemeLight))
                .checked(theme == "light")
                .build(app)?,
        )
        .item(
            &CheckMenuItemBuilder::with_id("theme:dark", t(l, S::ThemeDark))
                .checked(theme == "dark")
                .build(app)?,
        )
        .item(
            &CheckMenuItemBuilder::with_id("theme:system", t(l, S::ThemeSystem))
                .checked(theme == "system")
                .build(app)?,
        )
        .build()?;
    let lang_menu = SubmenuBuilder::new(app, t(l, S::Language))
        .item(
            &CheckMenuItemBuilder::with_id("lang:vi", "Tiếng Việt")
                .checked(l == "vi")
                .build(app)?,
        )
        .item(
            &CheckMenuItemBuilder::with_id("lang:en", "English")
                .checked(l == "en")
                .build(app)?,
        )
        .build()?;
    #[allow(unused_mut)]
    let mut view = SubmenuBuilder::new(app, t(l, S::View))
        .item(&theme_menu)
        .item(&lang_menu)
        .separator();
    #[cfg(target_os = "macos")]
    {
        view = view
            .item(
                &CheckMenuItemBuilder::with_id("tabs", t(l, S::OpenInTabs))
                    .checked(tabs)
                    .build(app)?,
            )
            .separator();
    }
    #[cfg(not(target_os = "macos"))]
    let _ = tabs;
    let view = view.fullscreen().build()?;

    let window = SubmenuBuilder::new(app, t(l, S::Window))
        .minimize()
        .maximize()
        .build()?;

    #[allow(unused_mut)]
    let mut menu = MenuBuilder::new(app);
    #[cfg(target_os = "macos")]
    {
        let app_menu = SubmenuBuilder::new(app, "DT Office")
            .about(None)
            .separator()
            .item(&MenuItemBuilder::with_id("mcp-connect", t(l, S::McpConnect)).build(app)?)
            .separator()
            .services()
            .separator()
            .hide()
            .hide_others()
            .show_all()
            .separator()
            // not the predefined Quit: that one ends the app without asking
            // to save the open documents
            .item(
                &MenuItemBuilder::with_id("quit", t(l, S::Quit))
                    .accelerator("CmdOrCtrl+Q")
                    .build(app)?,
            )
            .build()?;
        menu = menu.item(&app_menu);
    }
    let menu = menu
        .item(&file)
        .item(&edit)
        .item(&view)
        .item(&window)
        .build()?;
    // macOS lists the windows and adds the tab commands to this menu
    #[cfg(target_os = "macos")]
    window.set_as_windows_menu_for_nsapp()?;
    Ok(menu)
}

pub fn handle(app: &AppHandle, event: MenuEvent) {
    let id = event.id().as_ref();
    match id {
        "mcp-connect" => crate::mcp::connect_claude(app.clone()),
        "new-docs" => crate::windows::open_or_report(app, DocKind::Docs, None),
        "new-sheets" => crate::windows::open_or_report(app, DocKind::Sheets, None),
        "new-slides" => crate::windows::open_or_report(app, DocKind::Slides, None),
        "new-markdown" => crate::windows::open_or_report(app, DocKind::Markdown, None),
        "new-html" => crate::windows::open_or_report(app, DocKind::Html, None),
        "open" => {
            let app = app.clone();
            std::thread::spawn(move || crate::windows::pick_and_open(&app));
        }
        "close-window" => {
            if let Some(win) = crate::windows::focused(app) {
                let _ = win.close();
            }
        }
        "save" => crate::windows::send_to_focused_doc(app, "save-request", vec!["save".into()]),
        "save-as" => {
            crate::windows::send_to_focused_doc(app, "save-request", vec!["saveAs".into()])
        }
        "export-pdf" => {
            crate::windows::send_to_focused_doc(app, "export-request", vec!["pdf".into()])
        }
        "export-docx" => {
            crate::windows::send_to_focused_doc(app, "export-request", vec!["docx".into()])
        }
        "print" => crate::windows::send_to_focused_doc(app, "print-request", vec![]),
        "quit" => {
            let app = app.clone();
            std::thread::spawn(move || crate::windows::quit(&app));
        }
        "tabs" => {
            let on = !app.state::<AppState>().settings.lock().unwrap().tabs;
            crate::windows::set_tabs(app, on);
        }
        _ => {
            if let Some(theme) = id.strip_prefix("theme:") {
                crate::windows::set_theme(app, theme);
            } else if let Some(lang) = id.strip_prefix("lang:") {
                crate::windows::set_language(app, lang);
            }
        }
    }
}
