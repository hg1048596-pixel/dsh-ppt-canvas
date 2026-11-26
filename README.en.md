<p align="center">
  <img src="https://raw.githubusercontent.com/hg1048596-pixel/dsh-ppt-canvas/main/assets/icon.svg" alt="dsh-ppt-canvas" width="112" height="112">
</p>
<h1 align="center">dsh-ppt-canvas</h1>

<p align="center">
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/README.md">简体中文</a> · <strong>English</strong>
</p>

<p align="center">
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/package.json"><img src="https://img.shields.io/badge/version-1.1.0-2563eb?style=flat-square" alt="Version 1.1.0"></a>
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/SIMULATION-ACCEPTANCE.md"><img src="https://img.shields.io/badge/DSH-Desktop%2FWeb%20simulation-0f766e?style=flat-square" alt="DSH Desktop / Web: simulated validation"></a>
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/package.json"><img src="https://img.shields.io/badge/Node-22%2B-337a48?style=flat-square&amp;logo=nodedotjs&amp;logoColor=white" alt="Node 22+"></a>
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/LICENSE"><img src="https://img.shields.io/badge/license-MIT-64748b?style=flat-square" alt="MIT license"></a>
</p>

<p align="center">
  <strong>Mark what needs changing. Review the AI proposal. Save the batch.</strong><br>
  A PowerPoint editing workbench for DeepSeek Harness.
</p>

<p align="center">
  <a href="#quick-start"><img src="https://img.shields.io/badge/Quick_Start-2563eb?style=for-the-badge" alt="Quick start"></a>
  <a href="#how-it-works"><img src="https://img.shields.io/badge/How_It_Works-0f766e?style=for-the-badge" alt="How it works"></a>
  <a href="#documentation"><img src="https://img.shields.io/badge/Documentation-334155?style=for-the-badge" alt="Documentation"></a>
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/issues"><img src="https://img.shields.io/badge/Issues-334155?style=for-the-badge" alt="Report an issue"></a>
</p>

---

**v1.1.0**, for DSH desktop/web profiles. Windows validation uses local Chromium, the real document engine and LibreOffice. Mac input/paths and DSH/AI sessions use simulation; native Mac and live DSH platform compatibility remain unverified.

- **Direct editing**: select, move, resize and rotate objects; edit text, align selections and undo with byte snapshots.
- **Annotations across pages**: mark objects or regions and send separate instructions with real page images, numbers and coordinates.
- **Review before saving**: compare before/after on the original canvas, inspect each result and confirm one batch with one-step undo.
- **Continuous navigation**: zoom around the pointer, pan with a trackpad, retain page views and local drafts, and follow light/dark themes.

<a id="how-it-works"></a>

## How it works

Open a `.pptx` → edit directly or annotate changes → send to a DSH session → inspect the proposal → confirm and save.

![Light workbench with page navigation and annotation summaries](https://raw.githubusercontent.com/hg1048596-pixel/dsh-ppt-canvas/main/assets/workbench-light.png)

<details>
<summary>Dark theme, proposal review and compact view</summary>

![Dark workbench](https://raw.githubusercontent.com/hg1048596-pixel/dsh-ppt-canvas/main/assets/workbench-dark.png)

![Proposal review on the original canvas](https://raw.githubusercontent.com/hg1048596-pixel/dsh-ppt-canvas/main/assets/annotation-review.png)

![Compact workbench and sidebar editor](https://raw.githubusercontent.com/hg1048596-pixel/dsh-ppt-canvas/main/assets/workbench-compact.png)

</details>

Screenshots use the same components and real document engine in a local preview. The review image uses fixed AI simulation, not a live model. Gestures use a lightweight preview; an exact image replaces it when ready. Assess complex theme shadows, charts and mixed text layout in the exact preview.

<a id="quick-start"></a>

## Installation

Search the plugin market for the npm package **`dsh-ppt-canvas`**, or install/update through the official CLI:

```powershell
dsh plugin --profile desktop add dsh-ppt-canvas@1.1.0
```

Use `web` instead of `desktop` for DSH Web, then restart that DSH profile. Prepare **Node.js 22+** and **LibreOffice**. Exact previews and images sent to AI require LibreOffice; the selected model must accept image input. The plugin has no additional npm runtime dependencies.

See the [development guide][development] for source installation and diagnostics.

## Use from DSH

1. Click **PPT Canvas** in the sidebar footer, or drop one `.pptx` on its entry, minimized launcher or workbench. Alternatively, choose **More → Open local presentation**.
2. Click to select; double-click, Enter or F2 to edit text. Drag handles to resize, or use properties to adjust position and style. Manual edits save directly.
3. Press **A** to mark an object or region and enter its instructions. Continue on other pages. Enter adds a line; Ctrl/⌘ + Enter finishes the note **without sending it**. One editor moves into the sidebar when the viewport is narrow or space is insufficient, preserving text selection.
4. Select notes in the sidebar and send the batch. Check **Before/After** and **Previous/Next change**, then confirm the batch. Generating or discarding a proposal does not write the deck.
5. Choose **Return to DSH** in the top-right corner to collapse the workbench. With focus on the canvas, Esc dismisses the current interaction or selection first. Reopen the workbench to resume editing.

The title bar identifies the save destination. Choose **More → Export saved PPTX** to download the edited copy, or export annotation drafts and completed rounds as JSON. After restarting, **Continue last presentation** reopens the saved file and its local drafts.

| Action | Shortcut |
| --- | --- |
| Select / annotate / hand | V / A / H |
| Add to selection | Shift or Ctrl/⌘ + click |
| Finish editing / cancel | Ctrl/⌘ + Enter / Esc |
| Undo / redo | Ctrl/⌘ + Z / Ctrl/⌘ + Shift + Z |
| Zoom / pan | Ctrl/⌘ + wheel; two-finger scroll, Space + drag or middle button |

**Files and limits:** `.pptx` only, **80 MiB** per file, one open deck. A real local path opens the original file for editing. When the browser provides only file contents, a persistent **imported copy** is opened and labeled in the title bar. Copies default to `~/.dsh/ppt-canvas/imports/`; `DSH_PPT_DATA_ROOT` overrides the data root.

Batches normally allow **4 pages**, subject to lower host image limits. Limits, unsupported changes, conflicts and invalid anchors are reported without deleting drafts. Drafts and the latest 30 batch records stay in this device's localStorage, not cloud sync or native PPT comments. Undo retains up to 50 steps. This edits existing decks; it does not provide full-deck generation from themes/outlines, new pages or local image insertion. See the [protocol and capability limits][contract].

<a id="documentation"></a>

## Documentation

- [Development guide][development]: layout, build, diagnostics and isolated tests.
- [Protocol and capabilities][contract]: Deck, patches, annotation scope, confirmation and storage.
- [UI acceptance][polish] · [Import acceptance][import] · [Mac and DSH simulation scope][simulation].

Detailed technical documentation is currently in Chinese.

## Development

```powershell
npm ci
npm run build
npm test
npm run preview
```

Requires local Chromium and LibreOffice. The preview edits a disposable deck with fixed AI simulation; the plugin uses DSH sessions. Final coverage: **382/382 passing, zero skips**. An outdated Mac zoom expectation failed the first full run and passed a corrected rerun. See the [acceptance record][polish] for the separate results and performance limits.

[Report an issue](https://github.com/hg1048596-pixel/dsh-ppt-canvas/issues) · [MIT License](https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/LICENSE)

[development]: https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/DEVELOPMENT.md
[contract]: https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/CONTRACT.md
[polish]: https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/UI-POLISH-ACCEPTANCE.md
[import]: https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/IMPORT-ACCEPTANCE.md
[simulation]: https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/SIMULATION-ACCEPTANCE.md
