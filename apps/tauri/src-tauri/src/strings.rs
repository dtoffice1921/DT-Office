//! Native UI strings (menus, dialogs) for the two kept languages.

#[derive(Clone, Copy)]
pub enum S {
    File,
    NewWord,
    NewMarkdown,
    NewHtml,
    Open,
    Save,
    SaveAs,
    ExportPdf,
    ExportWord,
    Print,
    CloseWindow,
    Edit,
    View,
    Theme,
    ThemeLight,
    ThemeDark,
    ThemeSystem,
    Language,
    Window,
    Untitled,
    UnsavedTitle,
    UnsavedBody,
    SaveButton,
    DontSaveButton,
    CancelButton,
    FilterDocuments,
    FilterMarkdown,
    FilterHtml,
    FilterWord,
    UnsupportedFile,
    ExportFailed,
}

pub fn t(lang: &str, key: S) -> &'static str {
    let vi = lang != "en";
    match key {
        S::File => pick(vi, "Tệp", "File"),
        S::NewWord => pick(vi, "Văn bản Word mới", "New Word Document"),
        S::NewMarkdown => pick(vi, "Markdown mới", "New Markdown"),
        S::NewHtml => pick(vi, "HTML mới", "New HTML"),
        S::Open => pick(vi, "Mở…", "Open…"),
        S::Save => pick(vi, "Lưu", "Save"),
        S::SaveAs => pick(vi, "Lưu thành…", "Save As…"),
        S::ExportPdf => pick(vi, "Xuất PDF…", "Export PDF…"),
        S::ExportWord => pick(vi, "Xuất Word…", "Export Word…"),
        S::Print => pick(vi, "In…", "Print…"),
        S::CloseWindow => pick(vi, "Đóng cửa sổ", "Close Window"),
        S::Edit => pick(vi, "Sửa", "Edit"),
        S::View => pick(vi, "Hiển thị", "View"),
        S::Theme => pick(vi, "Giao diện", "Appearance"),
        S::ThemeLight => pick(vi, "Sáng", "Light"),
        S::ThemeDark => pick(vi, "Tối", "Dark"),
        S::ThemeSystem => pick(vi, "Theo hệ thống", "System"),
        S::Language => pick(vi, "Ngôn ngữ", "Language"),
        S::Window => pick(vi, "Cửa sổ", "Window"),
        S::Untitled => pick(vi, "Chưa đặt tên", "Untitled"),
        S::UnsavedTitle => pick(vi, "Lưu thay đổi?", "Save changes?"),
        S::UnsavedBody => pick(
            vi,
            "Tài liệu có thay đổi chưa lưu. Lưu trước khi đóng?",
            "This document has unsaved changes. Save before closing?",
        ),
        S::SaveButton => pick(vi, "Lưu", "Save"),
        S::DontSaveButton => pick(vi, "Không lưu", "Don't Save"),
        S::CancelButton => pick(vi, "Hủy", "Cancel"),
        S::FilterDocuments => pick(
            vi,
            "Tài liệu Word/Markdown/HTML",
            "Word/Markdown/HTML documents",
        ),
        S::FilterMarkdown => "Markdown",
        S::FilterHtml => "HTML",
        S::FilterWord => pick(vi, "Tài liệu Word", "Word documents"),
        S::UnsupportedFile => pick(
            vi,
            "Bản Tauri giai đoạn 2 chỉ mở được tệp Word (.docx), Markdown và HTML.",
            "The phase-2 Tauri build only opens Word (.docx), Markdown and HTML files.",
        ),
        S::ExportFailed => pick(vi, "Xuất tệp không thành công", "Export failed"),
    }
}

fn pick(vi: bool, vi_text: &'static str, en_text: &'static str) -> &'static str {
    if vi {
        vi_text
    } else {
        en_text
    }
}
