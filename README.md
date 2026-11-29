<div align="center">

# SlideKit

**An AI presentation toolkit that runs inside PowerPoint — not next to it.**

Describe a deck in chat, review the pages as thumbnails, insert only the ones you
need. Or pick one of 24 templates and re-skin a deck in one click.

<sub>PowerPoint task pane · macOS / Windows · Office.js + a local Node backend</sub>

</div>

![SlideKit — chat, templates and icons](assets/hero.png)

---

## What it does

Most AI slide tools hand you a finished `.pptx` and wish you luck. SlideKit works
where you already are: a task pane inside PowerPoint, editing the real deck.

| Feature | What it does |
|---|---|
| **Chat to deck** | Describe what you want. The AI returns a page spec, and every page is drawn as a **thumbnail** so you review before anything touches your slides. Tick the sections you want, then insert. |
| **44 templates** | Eight categories: seven design styles plus **20 real brand identities** (McKinsey, BCG, Deloitte, PwC, Huawei, Tencent, Alibaba, NVIDIA, ...) extracted from ppt-master's brand library. One click re-skins the open deck. |
| **218 offline icons** | Fully local vector set, searchable in English and Chinese. Insert an icon, or replace selected shapes with one, keeping position and size. |
| **Outline to slides** | Paste a Markdown-ish outline; long lists split into `(cont.)` pages automatically, and headings with no body become numbered section dividers. |
| **Plan before you build** | Press **Plan** and the deck is designed in two stages first: the communication contract (audience, objective, core message), then three *structurally different* argument directions with a page-by-page roster. Pick a direction, then generate. |
| **Quality check** | Runs ppt-master's own SVG quality checker against the selected pages. Genuine findings only — convention notes from its authoring format are filtered out. |
| **Traceable exports** | High-fidelity `.pptx` export through a real SVG→DrawingML compiler, with a log of exactly what the compiler decided per page. |

### Everything stays editable

Nothing is flattened to an image. Chat-generated pages, template pages and
exported decks are all **native PowerPoint shapes with real text runs** — you can
keep typing in them after SlideKit is done.

---

## Screenshots

### Chat — generate, review, pick

After the AI responds, each page appears as a live thumbnail with a checkbox. The
button tracks your selection (`Insert 7 pages`), and `Export .pptx` compiles only
the pages you kept.

<img src="assets/shot-chat.png" width="420" alt="Chat tab with generated page thumbnails and selection">

### Template — one-click re-skin

Twenty-four presets with live thumbnails, a category filter, and a large preview
of the selected cover. **Apply to this deck** paints the background, switches text
colour and sets the font family — leaving font sizes alone so your layout survives.

<p>
  <img src="assets/shot-template.png" width="330" alt="Template gallery, light preset">
  <img src="assets/shot-template-dark.png" width="330" alt="Template gallery, dark preset selected">
</p>

### Icons

<img src="assets/shot-icons.png" width="400" alt="Icon library with categories and search">

---

## Architecture

![SlideKit architecture](assets/architecture.svg)

### One display list, three renderers

The whole product rests on one seam. Page layout produces a **display list** — a
plain array of `rect` and `text` operations in points, with no dependency on
Office, the DOM or canvas:

```js
buildPageOps(page, template, size) → [{ kind: 'rect', … }, { kind: 'text', … }]
```

Three renderers consume it:

| Renderer | Output | Used by |
|---|---|---|
| `renderOpsToSlide()` | PowerPoint native shapes | Insert into the open deck |
| `drawOpsToCanvas()` | Canvas 2D | Task pane preview, gallery thumbnails, chat thumbnails |
| `opsToSvg()` | SVG string | The `ppt-master` compiler → standalone `.pptx` |

Because they share one source of truth, **a thumbnail cannot show something the
insert will not produce**. It also makes the layout maths unit-testable in Node,
where Office.js cannot run at all.

### Two lanes, and why

```
page spec (JSON)
   ├─ Lane A ─ Office.js shapes  → inserted into the current deck   (seconds, no backend)
   └─ Lane B ─ SVG → ppt-master  → standalone .pptx                 (1–2 s/page, needs backend)
```

Lane B exists because the compiler output is genuinely higher fidelity. Lane A
exists because of a hard API limit:

> **Office.js has no slide-import capability.** `insertSlides` and `importSlides`
> do not exist in the stable *or* preview API sets. `slides.add()` only creates a
> blank slide from a master layout, so a compiled `.pptx` cannot be merged into the
> deck you have open.

So lane B produces a file, and lane A redraws the same design natively. Both read
the same page spec, so content never drifts between them.

### Component map

```
PowerPoint task pane (Office.js)
├── Chat      → POST /api/generate, insert pages, export
├── Template  → gallery, preview, applyTemplate(), insert page, log viewer
└── Icons     → search, insert, replace shapes
        │
        │  same origin: https://localhost:3000
        ▼
Local backend (Node, no framework)
├── /api/generate   → ai.mjs        → OpenAI-compatible LLM + spec validation
├── /api/compile    → pptmaster.mjs → ppt-master CLI (Python) → .pptx
├── /api/logs       → log.mjs       → JSONL on disk, ring buffer in memory
└── /api/health     → capability report (is ppt-master found? is a model configured?)
```

The API is mounted on the **same origin** as the task pane on purpose: an https
page calling an http endpoint is blocked as mixed content, so a separate port
would have needed CORS and a second certificate.

---

## About ppt-master

[hugohe3/ppt-master](https://github.com/hugohe3/ppt-master) is an excellent
project, and worth describing accurately:

**It is an AI-agent skill, not a service.** No REST API, no HTTP server, nothing
to `import`. You use it by opening the folder in an agent-capable IDE and talking
to it; the agent reads `SKILL.md` and drives Python scripts.

What *is* reusable is its deterministic core: `svg_to_pptx.py`, which compiles SVG
into native DrawingML. SlideKit wraps exactly that as `/api/compile`.

```
[Slide 2/3] 02.svg (Native)
Converted 11 elements, skipped 0, promoted 1 background
```

That output, verified against the produced package: 11 `<p:sp>` shapes, 0
`<p:pic>` images, text preserved as editable runs.

---

## Quick start

**Requires** Node.js 18+ and PowerPoint (verified on macOS 16.115).

```bash
./start.sh
```

That single command does the whole setup: checks Node, installs dependencies,
builds the icon assets and manifest icons, sideloads the add-in into PowerPoint,
reports on the optional pieces (AI key, ppt-master), then starts the local server
with logs streaming to your terminal.

Then **quit PowerPoint completely** (`Cmd+Q`), reopen it, and use
**Home → SlideKit → Open SlideKit**.

```
./start.sh --help              show the options
./start.sh --no-sideload       run the server without touching PowerPoint
./start.sh --skip-install      don't run npm install
```

<details>
<summary>Prefer the individual steps?</summary>

```bash
npm install
npm run setup     # build icon assets + sideload the add-in manifest
npm start         # local server; keep this running
```
</details>

### Optional: AI chat

```bash
cp server/.env.example server/.env   # then set AI_API_KEY
```

Any OpenAI-compatible endpoint works — DeepSeek, OpenAI, Moonshot, or a local
Ollama. Without a key, Chat reports that it is unconfigured and everything else
still works.

### Optional: high-fidelity export

```bash
git clone https://github.com/hugohe3/ppt-master.git ppt-master
cd ppt-master && python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
```

SlideKit finds `slidekit/ppt-master` automatically and prefers its `.venv` for
Python, so no path configuration is needed in the common case.

Check what the backend can see at any time:

```bash
curl -k https://localhost:3000/api/health
```

---

## What SlideKit uses from ppt-master

ppt-master ships 84 Python scripts and 3.2 MB of Markdown procedure. Not all of
it is callable — the Strategist stages are instructions an agent follows, not
programs. This is the honest split:

| ppt-master capability | How SlideKit uses it |
|---|---|
| **Brand identity library** (20 presets) | Parsed at build time into `src/brandTemplates.js` by `npm run brands`. Gives 20 real corporate palettes with a single Markdown read — no Python at runtime. |
| **SVG quality checker** | Wrapped as `POST /api/quality`. SlideKit generates a `spec_lock.md` for the active template first, which is what unlocks the checker's real geometry, text-extent and contrast checks instead of stopping at a configuration error. |
| **SVG → DrawingML compiler** | Wrapped as `POST /api/compile`, the only capability used since the beginning. |
| **Strategist planning** | Not callable (it is Markdown), so the *methodology* is reimplemented as two model calls in `planner.mjs`: contract first, then three directions plus a roster. |
| **Text measurement** | `POST`-free helper in `pptCapabilities.mjs`; available for future preview/exporter agreement. |
| **Animation scaffold** | Wrapped, but returns nothing useful: the scaffolder enumerates `<g id>` groups and SlideKit pages are flat shapes. Reported honestly rather than silently empty. |
| **Confirmation UI** | Not wrapped. `confirm_ui/server.py` is a second HTTP server with its own web app; embedding it in a task pane buys little over the in-chat two-stage flow. |
| **Image generation / search** | Scripts present, not wired: they need API keys and the page spec has no image pages yet. |

Three capabilities are deliberately **not** taken from ppt-master, because
SlideKit implements them itself: the template system, the confirmation flow, and
the page layout (a display list rather than hand-authored SVG).

## Logging

Logs are a **backend** concern, not part of the add-in UI. You watch them in the
terminal where you started `npm start`, or read the JSONL files directly.

```bash
npm run start      # the log lines stream here, human-readable
npm run logs       # or tail the JSONL file in another shell
```

Each line is also written to `logs/backend-YYYY-MM-DD.jsonl`, where every entry
carries a request id so one export can be traced end to end:

```bash
curl -k "https://localhost:3000/api/logs?rid=<id>"        # one export
curl -k "https://localhost:3000/api/logs?level=warn"      # problems only
curl -k "https://localhost:3000/api/logs?day=2026-11-29"  # after a restart
```

| Recorded per export | Why |
|---|---|
| `pages`, `svgBytes`, `avgSvgBytes` | spots an oversized or malformed page |
| per-slide `converted` / `skipped` / `promotedBackground` | what the compiler did on each page |
| `layouts`, `stockShapesRemoved`, `footerHooksRetained` | the master decision |
| `postflight.status`, `warnings`, `checksNotPassing` | the quality verdict, including bypasses |
| `ms`, `msPerPage` | where time goes as decks grow |
| `convertedBeforeFailure`, `lastSlide` | on failure, how far it got |

Tune it in `server/.env`: `LOG_LEVEL`, `LOG_KEEP_DAYS`, `LOG_CONSOLE`,
`LOG_COMPILER_OUTPUT`, `LOG_DIR`.

---

## Key technical decisions

<details>
<summary><b>Backgrounds are rectangles, not slide backgrounds</b></summary>

`slide.background.fill` needs **PowerPointApi 1.10**, a preview tier. So a
full-bleed rectangle is created first and acts as the background, because
z-order follows creation order. For re-skinning an existing deck the rect is
tagged `__slidekit_bg` and pushed down with `setZOrder('SendToBack')`, then
**reused** on the next template change instead of stacking a second one.
</details>

<details>
<summary><b>Templates are palettes, not .potx files</b></summary>

Office.js cannot set a slide master or theme. A template here is a palette, a
type scale and a cover treatment; pages are *painted* with real shapes. That is
why switching templates restyles colours and fonts rather than swapping a theme.
</details>

<details>
<summary><b>Icons are shapes filled with an image</b></summary>

`ShapeCollection.addPicture()` is still BETA-only. `ShapeFill.setImage()` has been
stable since **1.8**, so an icon is a square shape filled with a 512 px PNG
rasterised from an SVG. Stable API, sharp at any realistic slide size.
</details>

<details>
<summary><b>Compiling SVG needs a closed property whitelist</b></summary>

ppt-master rejects text properties outside a fixed set. `dominant-baseline`,
`white-space` and `line-height` are unsupported, so lines get explicit `y`
coordinates and text wrapping is computed by hand. Supported:
`font-family`, `font-size`, `font-weight`, `text-anchor`.
</details>

<details>
<summary><b>Model output is treated as untrusted input</b></summary>

Every response is validated before rendering: unknown page kinds dropped, bullets
capped at six per page, a leading sub-bullet promoted, a missing cover or closing
added. A bad response degrades instead of corrupting the deck.
</details>

<details>
<summary><b>API version floor</b></summary>

| Capability | Needs |
|---|---|
| `slides.add()` | PowerPointApi 1.3 |
| Text formatting | 1.4 |
| Read selected shapes | 1.5 |
| Icon fill, z-order | 1.8 |

PowerPoint 16.115 covers all of it; anything older is reported as an actionable
error rather than failing silently.
</details>

---

## Project layout

```
SlideKit/
├── start.sh                     # one-command setup + start
├── manifest.xml                 # add-in manifest (sideload entry point)
├── server/                      # local backend
│   ├── api.mjs                  # routes: health, generate, compile, download, logs
│   ├── ai.mjs                   # prompt + validation of model output
│   ├── pptmaster.mjs            # drives the compiler, records its decisions
│   ├── compilerReport.mjs       # parses compiler stdout and postflight report
│   ├── pptCapabilities.mjs      # quality check, animations, spec-lock builder
│   ├── planner.mjs              # two-stage planning as LLM calls
│   ├── pyRunner.mjs             # shared Python invocation
│   ├── log.mjs                  # JSONL logging with request ids
│   └── config.mjs               # env + .env, path auto-detection
├── src/
│   ├── taskpane.html/.css/.js   # the UI (3 tabs)
│   ├── templates.js             # 24 design presets, 8 categories
│   ├── brandTemplates.js        # GENERATED: 20 brand identities
│   ├── icons.json               # 218 icons + Chinese aliases
│   ├── core/
│   │   ├── paint.js             # display list + PowerPoint renderer
│   │   ├── opsToSvg.js          # display list → SVG
│   │   ├── preview.js           # display list → canvas
│   │   ├── outline.js           # outline parsing and pagination
│   │   ├── ppt.js               # Office.js wrappers
│   │   └── rasterize.js         # SVG → PNG for icons
│   └── features/                # generate, applyTemplate, icons
├── scripts/                     # dev server, sideload, screenshots, tests
└── test/                        # 177 unit tests
```

## Development

```bash
npm test              # 148 unit tests (layout, parsing, logging, validation)
npm run test:ui       # 37 UI interaction tests in headless Chrome (needs npm start)
npm run test:layout   # 12 layout audit checks: overflow, clipping, bounds
npm run verify        # all of the above

npm run shots         # regenerate the screenshots in this README
npm run hero          # recompose assets/hero.png
```

Test the full chat pipeline without a paid key:

```bash
npm run mock-llm &                                   # fake model on :3999
AI_BASE_URL=http://127.0.0.1:3999/v1 \
AI_API_KEY=mock AI_MODEL=mock npm start
```

---

## Limitations

Being explicit about the edges is more useful than pretending they do not exist:

- **No slide import.** Compiled decks are separate files, not merged pages — see
  [Two lanes](#two-lanes-and-why).
- **Templates restyle, they do not re-layout.** Font sizes and shape positions are
  preserved; only colours and font families change.
- **Shapes with solid fills are not recoloured** — blindly recolouring designed
  graphics tends to make decks worse.
- **Not every Office.js host is equal.** A few operations are feature-checked at
  runtime and reported as an actionable error if the host lacks them.
- **No slide compression or image export** yet.

## License

Code is MIT. Icons come from [Lucide](https://lucide.dev) under ISC.
ppt-master is MIT — keep its attribution files, which it verifies at runtime.
