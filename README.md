# Office Assistant

An AI assistant task pane for Word, Excel and PowerPoint that talks to any OpenAI-compatible
endpoint (a self-hosted gateway such as LiteLLM, a local server, or a hosted provider).

- Streaming chat with a Stop button, a model picker filled from `GET {baseUrl}/models`, and a "Use selection" toggle.
- The model can read and change the open file through tools. Every change is shown in a confirmation card and runs only after you accept it.
- No backend: the task pane calls the endpoint directly. Data goes only to the base URL you configure. No telemetry.

| Host | Read tools | Write tools |
|---|---|---|
| Excel | `get_selection`, `read_range`, `list_sheets` | `write_range`, `set_formula` |
| Word | `get_selection`, `get_document_text` | `replace_selection`, `insert_paragraph` |
| PowerPoint | `get_selected_slide_text`, `list_slides` | `add_text_box`, `add_slide_with_text` |

If a model rejects tool calls, the assistant switches to plain chat for that model and says so.

## Requirements

- Node.js LTS (20 or later) and npm.
- Microsoft 365 desktop apps (Windows or Mac) or Office on the web.
- An OpenAI-compatible endpoint reachable over **HTTPS** that allows the add-in's origin in CORS.
  `http://` base URLs are refused except for `localhost`, because browsers block calls from the
  HTTPS task pane to plain HTTP (mixed content).

## Quick start (development)

```sh
npm install
npx office-addin-dev-certs install   # trust the local HTTPS certificate once
npm start                            # generates manifest.xml, starts https://localhost:3000 and sideloads into Word
```

`npm start -- desktop --app excel` (or `--app powerpoint`) sideloads into another desktop app.
Open the task pane from **Home > Office Assistant (dev)**, then enter the base URL and token in Settings.

### Using a gateway that only speaks plain HTTP on your network

For development only, the dev server can proxy requests so the HTTPS task pane can reach an HTTP gateway:

```sh
cp .env.local.example .env.local     # set GATEWAY_URL (without /v1) and optionally DEFAULT_MODEL
npm run config:dev                   # writes public/config.json with baseUrl https://localhost:3000/gateway/v1
npm start
```

`/gateway/*` on the dev server is forwarded to `GATEWAY_URL`. Production builds have no proxy.

If port 3000 is already taken, set `DEV_SERVER_PORT` in `.env.local` and rerun `npm run config:dev`.
The manifest, the dev server and the dev `config.json` all follow it.
`.env.local` and `public/config.json` are gitignored. Never put a token in either file.

## Sideloading

The add-in uses an add-in only XML manifest. `npm run manifest:dev` (also run by `npm start` and
`npm run validate`) writes `manifest.xml` for `https://localhost:3000`. The dev server must be running.

- **Windows**: `npm start` sideloads automatically. To do it by hand, put `manifest.xml` in a shared
  network folder, add that folder under **File > Options > Trust Center > Trust Center Settings >
  Trusted Add-in Catalogs** (tick "Show in Menu"), restart the app, then pick it under
  **Home > Add-ins > More Add-ins > Shared Folder**.
- **WSL**: run `npm start` inside WSL with the project on a Windows drive (`/mnt/c/...`). It starts the
  dev server in WSL (reachable from Windows through localhost forwarding), adds the development CA to
  your Windows user certificate store (accept the Windows prompt once), registers `manifest.xml` as a
  developer add-in for desktop Office and opens Word (`npm start -- --app excel` or `--app powerpoint`
  for the others). `npm stop` removes the registration.
- **Mac**: copy `manifest.xml` to
  `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` (use `com.microsoft.Excel` or
  `com.microsoft.Powerpoint` for the other apps; create `wef` if it does not exist), restart the app, then
  open it from **Home > Add-ins**.
- **Office on the web**: open a document, go to **Home > Add-ins > More Add-ins > My Add-ins >
  Upload My Add-in** and select `manifest.xml`. Alternatively
  `npm start -- web --document <document URL>`.

## Configuration

At startup the task pane loads `config.json` from the folder it is served from. It can define a
default profile; it never contains a token:

```json
{
  "defaultProfile": {
    "name": "Team gateway",
    "baseUrl": "https://gateway.example.com/v1",
    "defaultModel": "my-model-alias",
    "locked": false
  }
}
```

- No `config.json` (or `"defaultProfile": null`, as in `public/config.example.json`): users configure everything themselves.
- `locked: true`: the base URL is set by the administrator and is read-only in Settings.
- `npm run build` never includes a `config.json`, so a release build has no default endpoint.
  To deploy with a default profile, place `config.json` next to `taskpane.html` on your web server.
- In development, `npm run config:dev` writes `public/config.json`, which only the dev server serves.

In **Settings** the user enters the base URL (unless locked), the token and the model.
"Test connection" calls `GET {baseUrl}/models` and shows the number of models or a readable
error (authentication, network/CORS, mixed content). The token stays in memory unless
"Remember the token on this device" is ticked, in which case it is kept in the browser storage of the add-in.

## Manifests for other targets

The template is `manifests/manifest.template.xml`. Generate a manifest for any target and base URL:

```sh
npm run manifest -- <target> <https base URL> [--name "Display name"] [--provider "Publisher"] [--support-url URL] [--id GUID] [--out file]
# e.g. npm run manifest -- internal https://addin.example.com
```

Each target gets a stable id derived from its name, so several targets can be installed side by side.

## Scripts

| Script | Purpose |
|---|---|
| `npm start` / `npm stop` | Dev server with HTTPS and sideloading |
| `npm run build` | Production bundle in `dist/` |
| `npm run lint` | ESLint and Prettier checks |
| `npm test` | Unit tests (Vitest) against a mock OpenAI-compatible gateway and fake Office objects |
| `npm run validate` | Generates the dev manifest and validates it |
| `npm run config:dev` | Writes `public/config.json` from `.env.local` |
| `npm run manifest` | Generates a manifest for a target |

## Project layout

```
src/
  taskpane/   React UI (chat, settings, confirmation card)
  providers/  OpenAI-compatible client: list models, streamed chat with tool calls, abort
  config/     runtime config, base URL validation, settings storage
  agent/      agent loop and prompts
  tools/      Excel, Word and PowerPoint tools
  host/       host detection and tool selection
manifests/    manifest template and generator
test/         unit tests, mock gateway and Office fakes
```

## Security notes

- Requests go only to the configured base URL. The only other script loaded is Microsoft's `office.js`, which every add-in needs.
- Document content is treated as untrusted data: it is sent in user messages or tool results, never in the system prompt.
- Model output is rendered as Markdown with raw HTML disabled.
