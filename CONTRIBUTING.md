# Contributing to OpenPane

Bug reports, fixes and new tools are welcome. For anything larger than a small fix, open an issue
first so the approach can be agreed before you write the code.

## Setup

Follow [Run it locally](README.md#run-it-locally) in the README.

## Before opening a pull request

These commands must all pass. CI runs them on every pull request.

```sh
npm run build
npm run lint
npm test
npm run validate
npm audit --audit-level=critical
```

Keep commits small and focused, with messages in English that follow
[Conventional Commits](https://www.conventionalcommits.org/) (`feat:`, `fix:`, `docs:`, ...).

## Rules for the code

- No organisation-specific value in tracked files: no endpoint URL, model name, key or company name.
  Defaults come from a `config.json` placed next to the task pane at deploy time.
- Never commit a token. `.env.local` and `public/config.json` are gitignored for that reason.
- Office.js calls live only in `src/tools/` and `src/host/`, so the rest of the code can be tested
  without Office.
- Each tool is declared once: name, description, JSON schema for its arguments,
  `kind: "read" | "write"` and an `execute` function. A write tool also has a `preview` that shows
  what will change. In manual approval mode, writes run only after the user accepts the preview;
  the agent loop handles this, so tools never ask on their own. Just before a write runs, the loop
  calls `preview` again and refuses the write if the result differs from what the user accepted.
  A preview must therefore depend only on what the change touches (no count of the whole document,
  no time), and must identify its target in a way that changes when the target moves: by its text,
  or by a hidden `basis` such as slide ids. A write that takes several steps must leave the file as
  it was when a step fails (see `undoPartial`), so that a retry does not do the work twice.
- Word tools read paragraphs, the selection and the body text through `src/tools/wordView.ts`, never
  through `body.paragraphs` or `.text`: it leaves out what pending tracked changes delete, so that
  reads and edits number paragraphs the same way.
- Document content is untrusted input. It goes into user messages or tool results, never into the
  system prompt.
- No third-party scripts, CDNs or telemetry. Requests go only to the configured base URL.
- A service in `src/config/presets.ts` must be public and its API must accept browser requests from
  any origin (check the CORS preflight for `GET /models` and `POST /chat/completions`).
- New behaviour comes with tests. The tests use Vitest, the mock gateway and the Office fakes in `test/`.

## Releasing (maintainers)

One-time setup on GitHub: **Settings > Pages > Source: GitHub Actions**.

1. Set `version` in `package.json` (1.0.0 or higher, since Office rejects lower manifest versions),
   run `npm install --package-lock-only`, then commit and push.
2. Publish a GitHub release whose tag is `v` followed by that version, for example `v1.0.0`.
3. The Release workflow checks that the tag matches `package.json`, runs the tests, deploys the task
   pane and its landing page to GitHub Pages and attaches the public `manifest.xml` and the Windows installer scripts
   (`Install-OpenPane.cmd`, `Uninstall-OpenPane.cmd`) to the release.
