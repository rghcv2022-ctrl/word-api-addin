# Word API Add-in

A lightweight local Microsoft Word add-in for OpenAI-compatible APIs.

## What it does

- Connects Word to your own API endpoint
- Reads selected text or the full document
- Supports rewrite, summary, translation, and custom prompts
- Writes the result back into the document
- Uses a local proxy to avoid common Office WebView fetch/CORS issues

## Features

- OpenAI-compatible APIs
- `responses` mode
- `chat/completions` mode
- Configurable endpoint / API key / model / system prompt
- Replace selected text
- Insert after the cursor

## Project structure

- `manifest.xml` — Word Add-in manifest
- `server.js` — local HTTPS static server + API proxy
- `taskpane.html/css/js` — task pane UI and logic
- `commands.html/js` — command surface page
- `assets/` — icons
- `start_addin.bat` — one-click start + sideload

## Prerequisites

- Node.js
- Microsoft Word (desktop)
- Office Add-in development certificates
- `office-addin-dev-settings` available on PATH

## Run locally

Double-click:

```text
start_addin.bat
```

It will:

1. Start a local HTTPS server at `https://localhost:3001`
2. Configure loopback / Edge WebView settings for the add-in
3. Sideload `manifest.xml` into Word

You can also run the server manually:

```bash
node server.js
```

## Usage

1. Open Word
2. Open the add-in task pane
3. Configure:
   - API Mode
   - Endpoint
   - API Key
   - Model
   - System Prompt
4. Load selected text or the full document
5. Run a quick action or custom prompt
6. Write the result back into the document

## Notes

- This is a local development add-in, not an Office Store package.
- Replace the default endpoint/model with your own provider settings.
- If you plan to distribute it, update the manifest metadata (for example `ProviderName`, support URLs, and icons) to match your project.
