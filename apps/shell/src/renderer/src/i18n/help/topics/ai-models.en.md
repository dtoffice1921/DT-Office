# AI models and settings

## Providers and models

Models and keys are configured in Settings (the Settings button at the bottom left of Home):

![The Settings window](img/settings-general.png)

- **Codex CLI**: New profiles use your current Codex CLI session. Install Codex CLI, run `codex login` in Terminal, then choose a model in Settings → AI Model.
- **Custom endpoints (BYOK)**: Settings ▸ AI takes a base URL and API key per protocol — OpenAI-compatible, Anthropic, Gemini, DeepSeek, DashScope (qwen) and more. Keys are stored in the app's settings file on this machine and sent only in request headers. Atlas Cloud is among the built-in protocols.
- A different model can be picked per capability: chat/generation, image generation, image analysis.
- **Connection test**: verify endpoint reachability and model visibility before saving.
- Base URLs may carry a path and query string (gateway-style); endpoint paths are appended correctly.

## CLI integration — Codex CLI

- DTOffice finds Codex automatically and loads the model list from the signed-in session. For a custom installation, enter the path to the `codex` executable.
- Run `dtoffice` for document commands. Use `codex` to manage the AI session.

## When changes apply

- Model and endpoint changes apply immediately; an in-flight conversation keeps the old configuration until its next turn.
