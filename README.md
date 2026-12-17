<h1>
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="design/logo/openpane-logo-horizontal-dark.svg">
    <img src="design/logo/openpane-logo-horizontal.svg" alt="OpenPane" width="320">
  </picture>
</h1>

Open-source AI assistant for Word, Excel and PowerPoint. It works with any OpenAI-compatible
endpoint: a self-hosted gateway such as LiteLLM, a local server such as Ollama or LM Studio, or a
hosted provider. You bring the endpoint and the key; OpenPane ships with neither.

- Streaming chat with a Stop button, a model picker filled from `GET {baseUrl}/models`, and a "Use selection" toggle.
- The model can read and change the open file through tools. Two approval modes, chosen with the **Manual** and **Auto-accept** buttons under the message box (hover over them for a reminder):
  - **Manual** (default): the changes of each model reply are shown together in a card, in full, and nothing is written until you accept them. Every reply with changes asks again, and rejecting refuses only the changes on that card. Just before each accepted change is written, OpenPane previews it again and skips it if it no longer matches the card, for example because an earlier change of the same reply moved the paragraph it targets, or because you edited the file in the meantime. A change that acts on something the same reply creates, such as sorting a new table, gets a card of its own once that thing exists.
  - **Auto-accept**: changes are applied without asking. Use Undo in Office to revert them. It lasts until you close the task pane: every task pane, in every file, starts in Manual.
- In Word, **Track OpenPane's changes** records each change OpenPane makes as a tracked change, which you accept or reject in the Review tab. Your own Track Changes setting stays as it is. With auto-accept, it lets you review everything afterwards. Needs WordApi 1.4. While tracked changes are pending, yours or anyone's, OpenPane reads the document as if all of them were accepted, as Word's No Markup view shows it: deleted text is left out and a paragraph deleted whole has no number.
- No backend: the task pane calls your endpoint directly. No telemetry.

| Host | Read tools | Write tools |
|---|---|---|
| Excel | `get_selection`, `read_range`, `list_sheets` | `write_range`, `set_formula`, `insert_cells`, `delete_cells`, `clear_range`, `format_range`, `create_table`, `sort_range`, `filter_table`, `add_chart`, `add_conditional_format`, `add_sheet`, `rename_sheet`, `delete_sheet` |
| Word | `get_selection`, `get_document_text`, `get_outline`, `read_paragraphs`, `search_text`, `list_comments` | `replace_selection`, `insert_content`, `replace_paragraphs`, `insert_after_paragraph`, `delete_paragraphs`, `replace_text`, `add_comment`, `set_paragraph_style`, `format_text` |
| PowerPoint | `get_selected_slide_text`, `list_slides`, `read_slide`, `list_layouts` | `add_slides`, `add_text_box`, `set_shape_text`, `format_shape_text`, `delete_shape`, `delete_slides` |

In Word, the model writes Markdown and OpenPane turns it into native content: headings use the
Heading 1 to 6 styles, lists become Word lists, tables become Word tables, and bold, italic and
links are kept. In a long document the model reads the outline (headings with paragraph numbers)
first, then the paragraphs it needs, and edits by paragraph number.

In Excel, the model sees formulas next to values, the range in use on each sheet and its tables
and charts. A formula entered over a range is filled as Excel fills it: relative references shift
from one cell to the next. It can also format cells (number formats, fonts, fills, borders, column
widths), insert or delete rows and columns, manage sheets, turn ranges into tables, sort and
filter, add charts and add conditional formatting. Deleting and clearing show the cells that will
go in the confirmation card.

In PowerPoint, new slides use the layouts of the presentation's template: the title and body go
into the layout's placeholders, so they take the template's fonts, colours and positions, and
several slides can be added in one step. Lines starting with "- " become real bullets, indented
lines become sub-bullets, and bold and italic are kept. The model reads a slide shape by shape,
edits or deletes shapes and slides by their id and number, and can change the font, size, colour
and alignment of a shape's text or of a word in it.

Each tool is offered only when the running Office supports the API it needs, so an older version
gets fewer tools rather than tools that fail. The Word writing tools need WordApi 1.3 (Word 2019 or
later, Microsoft 365, Word on the web or on Mac); comments and tracked changes need WordApi 1.4.
The Excel tools need ExcelApi 1.2 (Excel 2016 or later) and conditional formatting needs 1.6.
The PowerPoint tools need PowerPointApi 1.4 and reading the selected slides needs 1.5. With 1.8,
OpenPane recognises placeholders by type and can insert slides after a given slide; without it,
placeholders are recognised by position and size, and new slides go at the end. Sub-bullets need
1.10; before that, they are written as top-level bullets.

If a model rejects tool calls, OpenPane switches to plain chat for that model and says so.

There are three ways to run OpenPane. All three use the same code and differ only in where the task
pane is served from and which manifest points to it.

| | For | Task pane served from |
|---|---|---|
| [Use the hosted version](#use-the-hosted-version) | Anyone, nothing to install | GitHub Pages |
| [Host it yourself](#host-it-yourself) | Organisations, or anyone who prefers to serve the code themselves | Your HTTPS web server |
| [Run it locally](#run-it-locally) | Developers and contributors | `https://localhost:3000` |

## What your endpoint needs

- An OpenAI-compatible API: `GET /models` and `POST /chat/completions` with streaming. Tools are used when the model supports them.
- HTTPS. `http://` base URLs are refused except for `localhost`: the task pane runs on HTTPS, and
  browsers block calls from it to plain HTTP (mixed content).
- CORS that allows the origin the task pane is served from: `https://yodim.github.io` for the
  hosted version, your own origin if you host it yourself. Some servers need a setting for this;
  Ollama, for example, reads the allowed origins from `OLLAMA_ORIGINS`.

## Use the hosted version

1. Download [manifest.xml](https://yodim.github.io/openpane/manifest.xml). It is also attached to
   each [release](https://github.com/yodim/openpane/releases/latest).
2. Add it to Office:
   - **Office on the web**: open a document, go to **Home > Add-ins > More Add-ins > My Add-ins >
     Upload My Add-in** and select `manifest.xml`.
   - **Windows desktop**: download
     [Install-OpenPane.cmd](https://github.com/yodim/openpane/releases/latest/download/Install-OpenPane.cmd)
     and double-click it. It registers OpenPane for Word, Excel and PowerPoint for your Windows user,
     without administrator rights. Windows may warn that the file comes from the internet; on the
     SmartScreen screen choose **More info > Run anyway**. Restart the apps afterwards.
     [Uninstall-OpenPane.cmd](https://github.com/yodim/openpane/releases/latest/download/Uninstall-OpenPane.cmd)
     removes it. If your organisation blocks this, use the shared folder method below or ask your administrator.
   - **Windows desktop, shared folder**: put `manifest.xml` in a shared network folder, add that folder under
     **File > Options > Trust Center > Trust Center Settings > Trusted Add-in Catalogs** (tick
     "Show in Menu"), restart the app, then pick it under **Home > Add-ins > More Add-ins > Shared Folder**.
   - **Mac**: copy `manifest.xml` to `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/`
     (`com.microsoft.Excel` or `com.microsoft.Powerpoint` for the other apps; create `wef` if it
     does not exist), restart the app, then open it from **Home > Add-ins**.
   - **A whole organisation**: a Microsoft 365 administrator can deploy the manifest to chosen
     users from the Microsoft 365 admin center, under **Settings > Integrated apps > Upload custom apps**.
3. Open **Home > OpenPane**. On first use it asks which service you use: OpenAI, OpenRouter,
   Mistral AI, Groq, DeepSeek, Ollama or LM Studio on your computer, or any other OpenAI-compatible
   endpoint such as a company gateway. Choosing one fills in the base URL and links to the page where
   you create a key. Enter your key, click **Test connection**, then pick a model.

The task pane is loaded from GitHub Pages, so new releases reach you without reinstalling the manifest.

## Host it yourself

```sh
npm ci
npm run build                                          # task pane in dist/
npm run manifest -- internal https://addin.example.com # writes manifest.internal.xml
```

Upload the content of `dist/` to any static HTTPS host and distribute the manifest as described in
[Use the hosted version](#use-the-hosted-version). The target name (`internal` above) is up to you.
Each target name gets its own stable add-in id, so several deployments can be installed side by side.
Other options: `--name "Display name"`, `--provider "Publisher"`, `--support-url URL`, `--id GUID`,
`--version 1.2.3.0`, `--out file`. The template is `manifests/manifest.template.xml`.

To preset an endpoint for your users, place a `config.json` next to `taskpane.html`
(see [Configuration](#configuration)). The build never includes one.

## Run it locally

Requirements: Node.js LTS (20 or later) with npm, and Microsoft 365 desktop apps or Office on the web.

```sh
npm install
npx office-addin-dev-certs install   # trust the local HTTPS certificate once
npm start                            # generates manifest.xml, starts https://localhost:3000 and sideloads into Word
```

`npm start -- desktop --app excel` (or `--app powerpoint`) sideloads into another desktop app.
Open the task pane from **Home > OpenPane (dev)**, then enter the base URL and key in Settings.
The dev add-in has its own id, so it can be installed next to the hosted version. Settings are
stored per origin, so the two versions do not share settings or a remembered key.

### Gateway on plain HTTP in your network

For development only, the dev server can proxy requests so the HTTPS task pane can reach an HTTP gateway:

```sh
cp .env.local.example .env.local     # set GATEWAY_URL (without /v1) and optionally DEFAULT_MODEL
npm run config:dev                   # writes public/config.json with baseUrl https://localhost:3000/gateway/v1
npm start
```

`/gateway/*` on the dev server is forwarded to `GATEWAY_URL`. Builds made with `npm run build` have no proxy.

If port 3000 is already taken, set `DEV_SERVER_PORT` in `.env.local` and rerun `npm run config:dev`.
The manifest, the dev server and the dev `config.json` all follow it.
`.env.local` and `public/config.json` are gitignored. Never put a token in either file.

### Sideloading the dev manifest

`npm run manifest:dev` (also run by `npm start` and `npm run validate`) writes `manifest.xml` for
`https://localhost:3000`. The dev server must be running.

- **Windows**: `npm start` sideloads automatically. To do it by hand, use the shared folder steps from
  [Use the hosted version](#use-the-hosted-version) with this `manifest.xml`.
- **WSL**: run `npm start` inside WSL with the project on a Windows drive (`/mnt/c/...`). It starts the
  dev server in WSL (reachable from Windows through localhost forwarding), adds the development CA to
  your Windows user certificate store (accept the Windows prompt once), registers `manifest.xml` as a
  developer add-in for desktop Office and opens Word (`npm start -- --app excel` or `--app powerpoint`
  for the others). `npm stop` removes the registration.
- **Mac**: copy `manifest.xml` to the `wef` folder as described in [Use the hosted version](#use-the-hosted-version).
- **Office on the web**: upload `manifest.xml` through **Upload My Add-in**, or run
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

- No `config.json` (or `"defaultProfile": null`, as in `public/config.example.json`): users configure
  everything themselves. This is how the hosted version runs.
- `locked: true`: the base URL is set by the administrator and is read-only in Settings.
- `npm run build` never includes a `config.json`, so a release build has no default endpoint.
  To deploy with a default profile, place `config.json` next to `taskpane.html` on your web server.
- In development, `npm run config:dev` writes `public/config.json`, which only the dev server serves.

In **Settings** the user picks a service or enters the base URL (unless locked), then the key and the
model. "Test connection" calls `GET {baseUrl}/models` and shows the number of models or a readable
error (authentication, network or CORS, mixed content). The service list lives in
`src/config/presets.ts`; it only contains public services whose API accepts browser requests (CORS).

## Privacy and security

- OpenPane has no backend and no telemetry. Requests go only to the base URL you configure. The only
  other script it loads is Microsoft's `office.js`, which every add-in needs.
- Your endpoint receives your messages, the selection when "Use selection" is on, and the document
  content the model reads through tools.
- The key stays in memory unless you tick "Remember the API key on this device". It is then kept in the
  browser storage of the origin the task pane is served from.
- Document content is treated as untrusted data: it is sent in user messages or tool results, never in
  the system prompt. In manual mode, nothing in the file changes until you accept, and a change is
  written only if it still matches what you accepted. Auto-accept removes
  that check, so text in the document could lead the model to make changes you did not ask for. In
  Word, tracking OpenPane's changes keeps a record of each of them for review.
- Model output is rendered as Markdown with raw HTML disabled.
- The hosted version is a static site on GitHub Pages; GitHub's privacy statement covers its access logs.

To report a vulnerability, see [SECURITY.md](SECURITY.md).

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
| `npm run installer:windows` | Generates the Windows install and uninstall scripts for a hosted manifest URL |
| `npm run site` | Generates the landing page of the hosted version (run by the Release workflow, not part of the build) |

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
assets/       add-in icons (16 to 128 px) used by the manifest
design/logo/  logo sources: mark, small mark and horizontal logo (SVG), icon exports
installers/   Windows install and uninstall script templates and generator
site/         landing page of the hosted version and its generator
test/         unit tests, mock gateway and Office fakes
```

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md).

## Licence

MIT, see [LICENSE](LICENSE).
