//! Native UI strings (menus, dialogs) for the two kept languages.

#[derive(Clone, Copy)]
pub enum S {
    File,
    NewWord,
    NewExcel,
    NewPowerPoint,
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
    FilterExcel,
    FilterPowerPoint,
    FilterPdf,
    UnsupportedFile,
    ExportFailed,
    RecoveryTitle,
    RecoveryBody,
    RecoveryDiskNewer,
    RecoveryRestore,
    RecoveryDiscard,
    InsertImage,
    FilterImages,
    SaveImage,
    #[cfg_attr(not(target_os = "macos"), allow(dead_code))]
    OpenInTabs,
    #[cfg_attr(not(target_os = "macos"), allow(dead_code))]
    Quit,
}

pub fn t(lang: &str, key: S) -> &'static str {
    let vi = lang != "en";
    match key {
        S::File => pick(vi, "Tệp", "File"),
        S::NewWord => pick(vi, "Văn bản Word mới", "New Word Document"),
        S::NewExcel => pick(vi, "Bảng tính Excel mới", "New Excel Workbook"),
        S::NewPowerPoint => pick(vi, "Bản trình chiếu mới", "New Presentation"),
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
        S::FilterExcel => pick(vi, "Bảng tính Excel", "Excel workbooks"),
        S::FilterPowerPoint => pick(vi, "Bản trình chiếu PowerPoint", "PowerPoint presentations"),
        S::FilterPdf => pick(vi, "Tài liệu PDF", "PDF documents"),
        S::UnsupportedFile => pick(
            vi,
            "Bản Tauri giai đoạn 2 chỉ mở được tệp Word (.docx), Markdown và HTML.",
            "The phase-2 Tauri build only opens Word (.docx), Markdown and HTML files.",
        ),
        S::ExportFailed => pick(vi, "Xuất tệp không thành công", "Export failed"),
        // the Electron editor's own wording (docs-main.ts autosave*)
        S::RecoveryTitle => pick(vi, "Tìm thấy phiên bản khôi phục", "Recovered version found"),
        S::RecoveryBody => pick(
            vi,
            "Có những thay đổi chưa được lưu từ phiên làm việc trước của bạn. Khôi phục phiên bản đã lưu tự động?",
            "There are unsaved changes from your last session. Restore the autosaved version?",
        ),
        S::RecoveryDiskNewer => pick(
            vi,
            "Lưu ý: tệp trên đĩa đã được sửa đổi sau khi bản sao khôi phục này được lưu. Khôi phục sẽ thay thế những thay đổi mới hơn đó.",
            "Note: the file on disk was modified after this recovery copy was saved. Restoring replaces those newer changes.",
        ),
        S::RecoveryRestore => pick(vi, "Khôi phục", "Restore"),
        S::RecoveryDiscard => pick(vi, "Bỏ qua", "Discard"),
        S::InsertImage => pick(vi, "Chèn hình ảnh", "Insert Image"),
        S::FilterImages => pick(vi, "Hình ảnh", "Images"),
        S::SaveImage => pick(vi, "Lưu hình ảnh", "Save Image"),
        S::OpenInTabs => pick(vi, "Mở tài liệu thành tab", "Open Documents in Tabs"),
        S::Quit => pick(vi, "Thoát DT Office", "Quit DT Office"),
    }
}

fn pick(vi: bool, vi_text: &'static str, en_text: &'static str) -> &'static str {
    if vi {
        vi_text
    } else {
        en_text
    }
}
