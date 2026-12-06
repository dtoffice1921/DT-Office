# DTOffice upgrade compatibility

| Area                             | Current name and compatibility behavior                                                                                                                                                                                                                                                                                                                                              |
| -------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Desktop profile                  | New installations use `DTOffice`; new dev runs use `DTOffice-Dev`. DTOffice reopens a populated `DT Office`, `GenOffice` or `AI Office` profile in place when the current profile is empty or absent. Dev discovery includes the previous dev directory names. Reusing the directory preserves databases, permissions, DPAPI state and the running instance lock.                    |
| Keychain and Linux keyring       | The Electron startup name stays `DT Office` on macOS and Linux. Changing it would change the synchronous `safeStorage` service (on macOS, `DT Office Safe Storage`). The installer, bundle metadata, windows and menus use `DTOffice`. Builds signed with a different identity may still prompt for Keychain access. The secret store preserves unreadable encrypted values on disk. |
| Document CLI and agent skill     | Use `dtoffice` or `Resources/cli/dtoffice`. The packaged `genoffice` and `genoffice.cmd` aliases forward to it, and old Windows MCP invocations can still load `genoffice.cjs`. The new skill is `dtoffice`. Existing launcher discovery under `~/.genoffice` remains supported for installed skills and scripts.                                                                    |
| Environment                      | New settings use `DTOFFICE_*`. Readers accept the corresponding `GENOFFICE_*` names where the variable was already a supported runtime or release input. If both names are set, the new name wins. `DTOFFICE_USER_DATA` also points a packaged launch to a temporary profile. Use an absolute path to an existing directory.                                                         |
| MCP                              | New registrations use the `dtoffice` key. Existing `genoffice` registrations remain recognized in JSON, Codex TOML and Cordis YAML. Use **Update** in Integrations or `dtoffice mcp install <agent>` if an absolute launcher path still points to a previous app bundle. Existing app-side tool IDs such as `open_in_genoffice` stay stable for clients.                             |
| Install and update               | `com.genoffice.app`, NSIS identity, Linux package name, desktop ID and executable name remain stable for upgrade and association continuity. Current Mac and Windows artifacts use the DTOffice product name. The existing update channel and Ed25519 verification are unchanged. The Mac updater replaces the installed bundle at its existing path.                                |
| Upstream formats and legal names | Font families, on-disk resource manifests and document metadata identifiers that readers depend on retain their historical values. Upstream GenOffice attribution, trademarks, licenses and copyright notices retain their original names. Some community package recipes still fetch their explicitly pinned upstream payloads.                                                     |

## AI setup

Select **Codex CLI** in **Settings → AI Model**. New profiles start with Codex and
use the default model in the installed CLI's current session. Existing profiles
retain their saved provider. Install Codex CLI and run `codex login` if the app
reports that it cannot find a signed-in session. DTOffice shows the session's
available models and accepts an explicit path for custom installations.

Packaged builds omit the Genspark CLI. Automatic web search and separately
configured search and media providers remain available. Document creation,
conversion, editing and rendering use the document engines and `dtoffice`.
