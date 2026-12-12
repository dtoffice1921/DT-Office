//! MCP for Claude (phase 4). The app bundles Node and the genoffice CLI
//! (scripts/stage-node.mjs → Contents/Resources/{node,cli,wasm,native}); the
//! menu command "Connect MCP to Claude" registers `genoffice mcp` (stdio) in
//! Claude Desktop's config and, through the CLI's own `mcp install`, in Claude
//! Code's. Nothing runs in the background: Claude starts the server itself.

use std::path::{Path, PathBuf};
use std::process::Command;

use serde_json::{json, Map, Value};
use tauri::{AppHandle, Manager};
use tauri_plugin_dialog::{DialogExt, MessageDialogButtons, MessageDialogResult};

use crate::strings::{t, S};

/// The name Claude Desktop shows for the server (phase 5; was "genoffice").
pub const SERVER_NAME: &str = "DT Office";
/// The key phase 4 wrote. A DT Office launcher under it is moved to SERVER_NAME.
const LEGACY_NAME: &str = "genoffice";

/// The bundled launcher script (`Resources/cli/genoffice`), when this build ships it.
pub fn launcher(app: &AppHandle) -> Option<PathBuf> {
    if let Some(path) = std::env::var_os("DTO_GENOFFICE_LAUNCHER") {
        return Some(PathBuf::from(path));
    }
    let dir = app.path().resource_dir().ok()?;
    let path = dir.join("cli").join("genoffice");
    path.is_file().then_some(path)
}

/// Claude Desktop's config file (macOS and Linux locations).
fn desktop_config() -> Option<PathBuf> {
    let home = PathBuf::from(std::env::var_os("HOME")?);
    let dir = if cfg!(target_os = "macos") {
        home.join("Library/Application Support/Claude")
    } else {
        std::env::var_os("XDG_CONFIG_HOME")
            .map(PathBuf::from)
            .unwrap_or_else(|| home.join(".config"))
            .join("Claude")
    };
    Some(dir.join("claude_desktop_config.json"))
}

#[derive(Debug, PartialEq, Eq)]
pub enum Merge {
    /// New file contents with the entry added or replaced.
    Write(String, Outcome),
    /// The entry is already exactly ours.
    Unchanged,
    /// An entry named "DT Office" starts another program.
    Occupied(String),
    /// The file is not a JSON object we can edit safely.
    Manual,
}

#[derive(Debug, PartialEq, Eq, Clone, Copy)]
pub enum Outcome {
    Installed,
    /// Replaced an older DT Office launcher (another path, e.g. the Electron app).
    Updated,
}

fn entry(launcher: &str) -> Value {
    json!({ "command": launcher, "args": ["mcp"] })
}

/// A command that is some DT Office build's genoffice launcher.
fn is_genoffice_launcher(command: &str) -> bool {
    command == LEGACY_NAME || command.ends_with("/cli/genoffice")
}

/// Add `mcpServers["DT Office"]` to Claude Desktop's config text and drop the
/// phase 4 `genoffice` entry when it starts a DT Office launcher, so Claude
/// shows the server once, under the new name. `force` replaces an entry that
/// starts another program.
pub fn merge_desktop(text: Option<&str>, launcher: &str, force: bool) -> Merge {
    let mut doc = match text.map(str::trim).filter(|s| !s.is_empty()) {
        None => Map::new(),
        Some(text) => match serde_json::from_str::<Value>(text) {
            Ok(Value::Object(map)) => map,
            _ => return Merge::Manual,
        },
    };
    let servers = doc
        .entry("mcpServers")
        .or_insert_with(|| Value::Object(Map::new()));
    let Some(servers) = servers.as_object_mut() else {
        return Merge::Manual;
    };
    let legacy = servers
        .get(LEGACY_NAME)
        .and_then(|e| e.get("command"))
        .and_then(Value::as_str)
        .is_some_and(is_genoffice_launcher);
    let outcome = match servers.get(SERVER_NAME) {
        None if legacy => Outcome::Updated,
        None => Outcome::Installed,
        Some(existing) => {
            let command = existing
                .get("command")
                .and_then(Value::as_str)
                .unwrap_or("");
            if *existing == entry(launcher) && !legacy {
                return Merge::Unchanged;
            }
            if !force && !is_genoffice_launcher(command) {
                return Merge::Occupied(command.to_string());
            }
            Outcome::Updated
        }
    };
    if legacy {
        servers.remove(LEGACY_NAME);
    }
    servers.insert(SERVER_NAME.into(), entry(launcher));
    let mut out = serde_json::to_string_pretty(&Value::Object(doc)).unwrap_or_default();
    out.push('\n');
    Merge::Write(out, outcome)
}

/// One line of the result dialog.
#[derive(Debug, PartialEq, Eq)]
pub enum Line {
    Done(Outcome),
    Unchanged,
    NotInstalled,
    Kept,
    Manual(PathBuf),
    Failed(String),
}

fn connect_desktop(app: &AppHandle, launcher: &str) -> Line {
    let Some(file) = desktop_config() else {
        return Line::NotInstalled;
    };
    if !file.parent().is_some_and(Path::is_dir) {
        return Line::NotInstalled;
    }
    let text = match std::fs::read_to_string(&file) {
        Ok(text) => Some(text),
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => None,
        Err(e) => return Line::Failed(e.to_string()),
    };
    let mut merged = merge_desktop(text.as_deref(), launcher, false);
    if let Merge::Occupied(command) = &merged {
        let lang = crate::windows::lang(app);
        let answer = app
            .dialog()
            .message(format!("{}\n\n{command}", t(&lang, S::McpOccupied)))
            .title(t(&lang, S::McpTitle))
            .buttons(MessageDialogButtons::OkCancelCustom(
                t(&lang, S::McpReplace).into(),
                t(&lang, S::McpKeep).into(),
            ))
            .blocking_show_with_result();
        let replace = match answer {
            MessageDialogResult::Ok => true,
            MessageDialogResult::Custom(text) => text == t(&lang, S::McpReplace),
            _ => false,
        };
        if !replace {
            return Line::Kept;
        }
        merged = merge_desktop(text.as_deref(), launcher, true);
    }
    match merged {
        Merge::Write(contents, outcome) => {
            match crate::files::write_atomic(&file, contents.as_bytes()) {
                Ok(()) => Line::Done(outcome),
                Err(e) => Line::Failed(e.to_string()),
            }
        }
        Merge::Unchanged => Line::Unchanged,
        Merge::Occupied(_) => Line::Kept,
        Merge::Manual => Line::Manual(file),
    }
}

/// Read `genoffice mcp install claude-code --json` output.
pub fn parse_code_result(stdout: &str) -> Line {
    let Ok(doc) = serde_json::from_str::<Value>(stdout.trim()) else {
        return Line::Failed(stdout.trim().chars().take(200).collect());
    };
    let detail = doc.get("detail").cloned().unwrap_or(Value::Null);
    let status = detail
        .get("agents")
        .and_then(|a| a.get(0))
        .and_then(|a| a.get("status"))
        .or_else(|| detail.get("status"))
        .and_then(Value::as_str)
        .unwrap_or("");
    match status {
        "installed" => Line::Done(Outcome::Installed),
        "updated" => Line::Done(Outcome::Updated),
        "unchanged" => Line::Unchanged,
        "not_detected" => Line::NotInstalled,
        "occupied" => Line::Kept,
        "manual" => Line::Manual(PathBuf::from(
            detail.get("config").and_then(Value::as_str).unwrap_or(""),
        )),
        _ => {
            let message = doc
                .get("message")
                .or_else(|| doc.get("summary"))
                .and_then(Value::as_str)
                .unwrap_or("");
            if message.contains("is not installed on this machine") {
                Line::NotInstalled
            } else {
                Line::Failed(message.to_string())
            }
        }
    }
}

fn connect_code(launcher: &Path) -> Line {
    match Command::new(launcher)
        .args(["mcp", "install", "claude-code", "--json"])
        .output()
    {
        Ok(out) => parse_code_result(&String::from_utf8_lossy(&out.stdout)),
        Err(e) => Line::Failed(e.to_string()),
    }
}

fn describe(lang: &str, line: &Line) -> String {
    match line {
        Line::Done(Outcome::Installed) => t(lang, S::McpAdded).into(),
        Line::Done(Outcome::Updated) => t(lang, S::McpUpdated).into(),
        Line::Unchanged => t(lang, S::McpUnchanged).into(),
        Line::NotInstalled => t(lang, S::McpNotInstalled).into(),
        Line::Kept => t(lang, S::McpKeptOther).into(),
        Line::Manual(file) => format!("{} {}", t(lang, S::McpManual), file.display()),
        Line::Failed(error) => format!("{} {error}", t(lang, S::McpFailed)),
    }
}

/// Menu command: register with both Claude apps, then report. Blocking
/// dialogs, so it runs off the main thread.
pub fn connect_claude(app: AppHandle) {
    std::thread::spawn(move || {
        let lang = crate::windows::lang(&app);
        let Some(launcher) = launcher(&app) else {
            app.dialog()
                .message(t(&lang, S::McpNotBundled))
                .title(t(&lang, S::McpTitle))
                .blocking_show();
            return;
        };
        let desktop = connect_desktop(&app, &launcher.to_string_lossy());
        let code = connect_code(&launcher);
        let mut body = format!(
            "Claude Desktop: {}\nClaude Code: {}",
            describe(&lang, &desktop),
            describe(&lang, &code)
        );
        if matches!(desktop, Line::Done(_)) {
            body.push_str("\n\n");
            body.push_str(t(&lang, S::McpRestartDesktop));
        }
        app.dialog()
            .message(body)
            .title(t(&lang, S::McpTitle))
            .blocking_show();
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    const L: &str = "/Applications/DT Office Lite.app/Contents/Resources/cli/genoffice";

    #[test]
    fn new_file_gets_the_entry() {
        let Merge::Write(text, Outcome::Installed) = merge_desktop(None, L, false) else {
            panic!("expected a write")
        };
        let doc: Value = serde_json::from_str(&text).unwrap();
        assert_eq!(doc["mcpServers"]["DT Office"]["command"], L);
        assert_eq!(doc["mcpServers"]["DT Office"]["args"], json!(["mcp"]));
    }

    #[test]
    fn other_servers_and_keys_are_kept() {
        let text = r#"{"globalShortcut":"","mcpServers":{"files":{"command":"npx","args":["x"]}}}"#;
        let Merge::Write(out, Outcome::Installed) = merge_desktop(Some(text), L, false) else {
            panic!("expected a write")
        };
        let doc: Value = serde_json::from_str(&out).unwrap();
        assert_eq!(doc["mcpServers"]["files"]["command"], "npx");
        assert_eq!(doc["globalShortcut"], "");
        assert!(out.find("globalShortcut").unwrap() < out.find("mcpServers").unwrap());
    }

    #[test]
    fn same_entry_is_unchanged_and_electron_entry_is_updated() {
        let Merge::Write(text, _) = merge_desktop(None, L, false) else {
            panic!()
        };
        assert_eq!(merge_desktop(Some(&text), L, false), Merge::Unchanged);
        let electron = r#"{"mcpServers":{"DT Office":{"command":"/Applications/DT Office.app/Contents/Resources/cli/genoffice","args":["mcp"]}}}"#;
        assert!(matches!(
            merge_desktop(Some(electron), L, false),
            Merge::Write(_, Outcome::Updated)
        ));
    }

    #[test]
    fn phase4_entry_is_renamed_and_foreign_genoffice_is_kept() {
        let old = format!(r#"{{"mcpServers":{{"genoffice":{{"command":"{L}","args":["mcp"]}}}}}}"#);
        let Merge::Write(out, Outcome::Updated) = merge_desktop(Some(&old), L, false) else {
            panic!("expected a rename")
        };
        let doc: Value = serde_json::from_str(&out).unwrap();
        assert!(doc["mcpServers"].get("genoffice").is_none());
        assert_eq!(doc["mcpServers"]["DT Office"]["command"], L);
        let both = format!(
            r#"{{"mcpServers":{{"genoffice":{{"command":"{L}","args":["mcp"]}},"DT Office":{{"command":"{L}","args":["mcp"]}}}}}}"#
        );
        let Merge::Write(out, Outcome::Updated) = merge_desktop(Some(&both), L, false) else {
            panic!("expected the old key dropped")
        };
        let doc: Value = serde_json::from_str(&out).unwrap();
        assert!(doc["mcpServers"].get("genoffice").is_none());
        let other = r#"{"mcpServers":{"genoffice":{"command":"/usr/bin/other"}}}"#;
        let Merge::Write(out, Outcome::Installed) = merge_desktop(Some(other), L, false) else {
            panic!()
        };
        let doc: Value = serde_json::from_str(&out).unwrap();
        assert_eq!(doc["mcpServers"]["genoffice"]["command"], "/usr/bin/other");
    }

    #[test]
    fn foreign_entry_is_left_unless_forced_and_bad_json_is_manual() {
        let foreign = r#"{"mcpServers":{"DT Office":{"command":"/usr/bin/other"}}}"#;
        assert_eq!(
            merge_desktop(Some(foreign), L, false),
            Merge::Occupied("/usr/bin/other".into())
        );
        assert!(matches!(
            merge_desktop(Some(foreign), L, true),
            Merge::Write(_, Outcome::Updated)
        ));
        assert_eq!(merge_desktop(Some("{ nope"), L, false), Merge::Manual);
        assert_eq!(
            merge_desktop(Some(r#"{"mcpServers":[]}"#), L, false),
            Merge::Manual
        );
    }

    #[test]
    fn code_results() {
        let ok =
            r#"{"status":"ok","detail":{"agents":[{"agent":"claude-code","status":"installed"}]}}"#;
        assert_eq!(parse_code_result(ok), Line::Done(Outcome::Installed));
        let missing = r#"{"status":"error","error":"unsupported","message":"Claude Code is not installed on this machine (/x/.claude.json would be written)","detail":{"agent":"claude-code","config":"/x/.claude.json"}}"#;
        assert_eq!(parse_code_result(missing), Line::NotInstalled);
    }
}
