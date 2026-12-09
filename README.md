# MacroFlow
 
**Tell Excel what you want in plain English. MacroFlow writes the macro, runs it, and keeps it organized for next time.**
 
MacroFlow is a free Windows app that works alongside Excel. It uses AI (Claude Sonnet 5) to turn a simple request, such as *"format every sheet like this one"* or *"pull these columns into a summary tab"*, into working VBA automation. You don't need to know how to code. <!-- confirm "free" and swap in examples that match your demo -->
 
https://github.com/user-attachments/assets/bdd0bf86-2891-4888-b138-cc9bad93df85
 
<p align="center"><em>One-minute demo: MacroFlow automating a real income statement in Excel.</em></p>
<p align="center">
  <a href="https://www.macroflow.ai/download"><strong>⬇️ Download MacroFlow for Windows</strong></a>
  &nbsp;·&nbsp;
  <a href="https://macroflow.ai">macroflow.ai</a>
</p>
---
 
## Why I built this
 
<!-- 2–3 sentences in your own voice. For example: -->
I spent an internship writing VBA to automate hours of repetitive spreadsheet work, and I watched how much time it saved the people who used it. Most Excel users never get that benefit, because writing macros is a skill almost nobody has time to learn. MacroFlow is my attempt to give everyone that superpower.
 
## What it does
 
- **Create:** describe a task in plain English, and MacroFlow generates the VBA.
- **Run:** execute macros on your open workbook straight from the app.
- **Shortcuts:** save the automations you use most and rerun them with one click. <!-- confirm -->
- **Files:** keep your macros and workbooks organized in one place. <!-- confirm -->
- **No account needed:** download it, install it, and start using it.
## Get started

### Try it

You’ll need **Windows 10 or 11** and **desktop Microsoft Excel** (Microsoft 365 or Excel 2019+).

1. Get the Windows installer from the [official MacroFlow download page](https://www.macroflow.ai/download). Run it, then open or restart Excel.
2. On the **Home** tab, open **MacroFlow**. Start with a copy of a workbook, enter a simple request, and review the generated VBA before running it.
3. To have MacroFlow write VBA into Excel, the application needs VBA project access. In Excel, the setting is **File → Options → Trust Center → Trust Center Settings → Macro Settings → Trust access to the VBA project object model**. Check with your organization if it manages those settings.

Save the workbook as **Excel Macro-Enabled Workbook (.xlsm)** to keep macros. You can watch the demo above on any device.

### Run locally

Use **Windows**, **desktop Excel**, and **Node.js 20 with npm**. If npm builds the native Excel module from source, it also needs Python 3 and Visual Studio 2022 Build Tools with **Desktop development with C++**.

```powershell
git clone https://github.com/rhussar/MacroFlow.git
cd MacroFlow/App
npm ci
npm run dev
```

The command starts Vite and opens the Electron app. See the developer notes below for packaging and AI service configuration.

### Use a coding agent

```text
Help me try MacroFlow from https://github.com/rhussar/MacroFlow.
Check whether I have Windows and desktop Excel.
Point me to the official installer or, if I want to work on the source, run the README's development setup.
Use a disposable copy of a workbook to help me preview a simple generated macro.
Let me approve any Excel setting changes and run the macro myself.
```

## Good to know
 
- **Your data:** when you use Create, your request <!-- and what workbook context? be exact --> is sent to Anthropic's Claude to generate the macro. Avoid using MacroFlow on confidential work files unless your company allows it.
- **No keys on your computer:** the AI key stays on MacroFlow's server and never ships in the app.
- **Review before you run:** AI-written macros can make mistakes. Try them on a copy of your file first, because macro changes can't be undone with Ctrl+Z.
- **VBA trust setting:** that option lets any program edit macros, not just MacroFlow, so you can turn it back off when you're done.
- **Updates** install automatically.
- **Uninstall** anytime from **Settings → Apps → Installed apps → MacroFlow**. This also removes the Excel add-in.
## Troubleshooting
 
| Problem | Fix |
|---|---|
| MacroFlow isn't on the Home tab | Close every Excel window (check Task Manager for hidden ones) and reopen Excel. |
| "Programmatic access not trusted" | Turn on the VBA trust setting under **Try it**, then restart Excel. |
| My macros disappeared | Save the file as `.xlsm`, not `.xlsx`. |
| Something else | [Open an issue](../../issues) with your Windows and Excel versions, or reach out below. |
 
## Feedback and follow along
 
I'm building MacroFlow in public while starting my MBA at Yale SOM, and I'd love to hear what you automate with it, what breaks, and what you wish it did.
 
<!-- Add your links: Instagram · YouTube · LinkedIn · email -->
 
⭐ If MacroFlow saves you time, starring the repo helps other people find it.
 
---
 
<details>
<summary><strong>🛠️ For developers: architecture, dev setup, and publishing</strong></summary>
<br>
### How it works
 
```mermaid
flowchart LR
    A[Electron app] -->|VBA generation request| B[Cloudflare Worker]
    B -->|Claude Sonnet 5| C[Anthropic API]
    A -->|installs + loads| D[MacroFlow.xlam]
    D --> E[Excel workbook<br/>VBA project]
```
 
The desktop app never contains an Anthropic key. Requests go through a Cloudflare Worker that holds it. The installer copies `MacroFlow.xlam` into Excel's XLSTART folder and tries to load it into any running Excel instance.
 
### Deploy the AI Worker
 
```bash
cd worker
npx wrangler login
npx wrangler secret put ANTHROPIC_API_KEY
npx wrangler deploy
```
 
Point the app at your Worker with `MACROFLOW_AI_URL`. See [worker/README.md](worker/README.md).
 
### Publish a new installer
 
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
 
### Key files
 
| Path | Purpose |
|---|---|
| `App/electron/main.js` | Electron window and app lifecycle |
| `App/electron/excel-addin-installer.js` | Installs and uninstalls the Excel add-in |
| `App/electron/llm-client.js` | Calls the Cloudflare Worker for VBA generation |
| `App/Resources/MacroFlow.xlam` | Excel add-in copied into XLSTART |
| `App/package.json` | App metadata, scripts, and dependencies |
| `docs/excel-bridge-api.md` | The `window.excel` API exposed to the UI |
| `worker/` | Anthropic proxy (Claude Sonnet 5) |
 
</details>
## License
 
<!-- Choose deliberately. With no license, people can view the code but not reuse it. -->
Copyright © 2026 Ronan. All rights reserved.