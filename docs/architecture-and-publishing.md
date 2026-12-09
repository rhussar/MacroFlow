# Architecture and publishing

## How it works

```mermaid
flowchart LR
    A[Electron app] -->|VBA generation request| B[Cloudflare Worker]
    B -->|Claude Sonnet 5| C[Anthropic API]
    A -->|installs + loads| D[MacroFlow.xlam]
    D --> E["Excel workbook and VBA project"]
```

The desktop app never contains an Anthropic key. Requests go through a Cloudflare Worker that holds it. The installer copies `MacroFlow.xlam` into Excel's XLSTART folder and tries to load it into any running Excel instance.

## Deploy the AI Worker

```bash
cd worker
npx wrangler login
npx wrangler secret put ANTHROPIC_API_KEY
npx wrangler deploy
```

Point the app at your Worker with `MACROFLOW_AI_URL`. See [Worker setup guide](../worker/README.md).

## Publish a new installer

**Via GitHub Actions (recommended)**

1. Add these repository secrets: `AWS_ACCESS_KEY_ID`, `AWS_SECRET_ACCESS_KEY`, `S3_ENDPOINT`, `S3_BUCKET`.
2. Push a `v*` tag, or run **Build & Sign Windows** via `workflow_dispatch`.
3. CI builds on `windows-2022` and uploads the `windows-installer` artifact. When the secrets are set, it also publishes to R2 as `installer/MacroFlow-Setup.exe`.

**Locally** (Windows, with R2 keys and optional signing credentials)

```bash
cd App
npm install
npm run make
npm run upload:update
```

`App/scripts/publish-update.js` uploads two things:
- `installer/MacroFlow-Setup.exe`, the installer object in R2
- `updates/RELEASES` plus the `.nupkg`, which form the Squirrel auto-update feed

Both routes need the same environment variables: `AWS_ACCESS_KEY_ID`, `AWS_SECRET_ACCESS_KEY`, `S3_ENDPOINT`, `S3_BUCKET`.

## Key files

| Path | Purpose |
|---|---|
| `App/electron/main.js` | Electron window and app lifecycle |
| `App/electron/excel-addin-installer.js` | Installs and uninstalls the Excel add-in |
| `App/electron/llm-client.js` | Calls the Cloudflare Worker for VBA generation |
| `App/Resources/MacroFlow.xlam` | Excel add-in copied into XLSTART |
| `App/package.json` | App metadata, scripts, and dependencies |
| `docs/excel-bridge-api.md` | The `window.excel` API exposed to the UI |
| `worker/` | Anthropic proxy (Claude Sonnet 5) |
