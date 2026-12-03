# Project Control Hub for Outlook (test version)

A standalone Outlook add-in for construction contract managers and lawyers. It reads the project's contracts once (a "contract digest" the user checks and approves), then assesses each email the user opens: which contract, which clock, the deadline with its working, and an outline view of the merits.

There is no back end. The add-in is a static web app; it talks directly to the firm's own Anthropic API account and stores projects on the user's computer.

## Layout

- `src/` — the add-in (HTML, CSS, JavaScript modules; no build step)
  - `js/deadlines.js` — deadline calculator (no AI), England and Wales bank holidays
  - `js/prompts.js` — AI instructions and the structured response formats
  - `js/claude.js` — direct call to the Anthropic Messages API
  - `js/app.js` — the panel
  - `vendor/` — pdf.js and mammoth (for reading PDF and Word files)
- `tools/build.mjs` — builds `dist/` and writes `manifest.xml` for a given web address
- `tests/` — deadline unit tests and an end-to-end panel test with simulated Outlook and AI

## Build

```
cd tools && npm install
node build.mjs https://<github-username>.github.io/project-control-hub
```

`dist/` is what gets published: copy it to `docs/`, which GitHub Pages serves from the `main` branch at https://gerhardtwill-max.github.io/project-control-hub/. Testers add `dist/manifest.xml` in Outlook via https://aka.ms/olksideload → My add-ins → Custom Addins → Add from File.

## Test

```
node --test tests/deadlines.test.mjs
node tools/build.mjs http://localhost:8765 && node tests/ui.test.mjs
```

## Versioning

Raise the version in `tools/version.json` when the manifest changes; testers then remove and re-add the add-in. Changes to `src/` only need publishing.

Outline views are for professional review and are not legal advice. Deadlines are calculated without AI from the approved digest.
