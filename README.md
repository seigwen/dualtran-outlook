# DualTran for Outlook

Translate the **selected text** or the **whole message** inside Outlook — with Google
or your own AI model (BYOK, 20+ providers). The translation is shown next to the
original in the task pane; in a draft you can replace the body or insert at the cursor.

**Open source (MPL-2.0)** — audit it, build it, or point the AI engine at any OpenAI-compatible
endpoint: https://github.com/seigwen/dualtran-outlook

## Features

- **Read mode** — open a message, press **Translate** in the ribbon, then *Load message*
  (or select text first to translate just the selection).
- **Compose mode** — translate a draft and *Replace message* / *Insert at cursor*.
- **Google** needs no account. **AI (BYOK)** takes any OpenAI-compatible endpoint
  (OpenAI, Azure OpenAI, OpenRouter, DeepSeek, Groq, Ollama, …), model and key.
- **No provider by default.** A fresh install shows a disabled *Select a provider*
  placeholder; the model and reasoning pickers stay disabled and the pane never
  guesses OpenAI. Pick a provider in settings and its API base fills the endpoint.
- **No telemetry**: the developer collects nothing. Text goes only to the engine you pick.
- The API key is stored in this browser's `localStorage` and is sent only to your endpoint.

## Install (sideload)

1. Download `manifest.xml` from this repository.
2. Outlook on the web: **Settings → Mail → Custom add-ins → Add a custom add-in → From file**.
   Outlook desktop (Windows): **Get Add-ins → My add-ins → Add a custom add-in → From file**.
3. The ribbon shows **DualTran → Translate**.

The Playwright suite includes an `i18n-locale` scenario: it starts the pane with
`Office.context.displayLanguage = de-DE`, asserts the German labels, status line and
`<html lang>`, then repeats in Arabic to prove `dir=rtl` and the mirrored arrow.

## Development

```bash
npm install
npm test          # unit + conformance tests
npm run conformance  # SPEC 2.1.0 gate over the real settings controls
npm run validate  # validates manifest.xml with office-addin-manifest
npx serve .       # optional: serve locally for the task pane preview
```

The task pane is plain HTML/CSS/JS (no build step) and is hosted on GitHub Pages:
`https://seigwen.github.io/dualtran-outlook/`.

## Privacy

See [PRIVACY.md](PRIVACY.md).

## License

MIT — the DualTran translation engine is MPL-2.0; see NOTICE if present.

## E2E

`npm run e2e` drives the task pane in headless Chromium with a minimal Office.js stub and a local mock for Google/AI: empty provider, settings shape, translation, AI request body, loading state, error path and persistence. Set `CHROME_PATH` to reuse an existing Chromium build instead of downloading one. Artifacts (screenshots, requests) land in `e2e-artifacts/`. CI runs it on every push.
