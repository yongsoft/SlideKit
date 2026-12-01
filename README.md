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
| **Twelve page layouts** | Six textual (cover, section, bullets, prose, quote, closing) and six structural: **stats**, **cards**, **chart**, **table**, **compare**, **timeline**. The AI picks the layout that fits the argument instead of defaulting to bullets. |
| **Outline to slides** | Paste a Markdown-ish outline; long lists split into `(cont.)` pages automatically, and headings with no body become numbered section dividers. |
| **Plan before you build** | Press **Plan** and the deck is designed in two stages first: the communication contract (audience, objective, core message), then three *structurally different* argument directions with a page-by-page roster. Pick a direction, then generate. |
| **Quality check** | Arithmetic over the same display list the export uses: text that will not fit, boxes past the slide edge, WCAG contrast, text collisions. No rendering, ~1 ms, and it points at the page and the cause. |
| **Theme-aware export** | One click writes a native `.pptx` in-process. Every shape references a theme slot, so Design → Themes restyles the deck; chapters become real PowerPoint sections. |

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

### One display list, four renderers

The whole product rests on one seam. Page layout produces a **display list** — a
plain array of drawing operations in points, with no dependency on Office, the
DOM or canvas:

```js
buildPageOps(page, template, size) → [
  { kind: 'rect',    radius: 12, shadow: {…}, stroke: {…} },
  { kind: 'ellipse', transparency: 0.93 },
  { kind: 'text',    size: 30, bold: true, tracking: 1.6 },
  { kind: 'chart',   type: 'column', data: {…} },
  { kind: 'table',   columns: […], rows: […] },
]
```

Each op also carries a **role** — `content`, `chrome` (page numbers, deck mark)
or `decoration` (the offset discs that bleed off the edge on purpose). The
quality checker reads that role instead of guessing, which is what lets it flag a
real overflow while ignoring an intentional crop.

Four renderers consume it:

| Renderer | Output | Used by |
|---|---|---|
| `renderOpsToSlide()` | PowerPoint native shapes | Insert into the open deck |
| `drawOpsToCanvas()` | Canvas 2D | Task pane preview, gallery thumbnails, chat thumbnails |
| `renderOpsToPptx()` | `.pptx` via pptxgenjs | **Default export** — in-process, no Python |
| `opsToSvg()` | SVG string | Optional `ENGINE=pptmaster` export |

Because they share one source of truth, **a thumbnail cannot show something the
export will not produce**. It also makes the layout maths unit-testable in Node,
where Office.js cannot run at all.

The quality checker reads the same display list, so "checked" and "exported" are
the same pages rather than two passes that could disagree.

### The visual system

Layout (`paint.js`) decides what goes where; the look lives in `plate.js` — a
small set of tokens and composite pieces, so a template's character is defined
once rather than repeated in every page builder.

Three rules it enforces, because breaking any one of them is what makes a
generated deck read as machine-made:

1. **No accent stripes.** A bar down one edge as decoration is the most
   recognisable "AI slide" tell. Depth comes from tint and shadow instead —
   there is a test that asserts no cover draws one.
2. **Dominance, not equality.** One field carries most of the visual weight, one
   supports it, and one sharp accent appears sparingly.
3. **One motif, repeated.** A rounded panel with a hairline border and a soft
   shadow appears on cards, stat callouts and comparison columns, so six page
   types read as one system.

Twelve page kinds are available, six of them structural: `stats`, `cards`,
`chart`, `table`, `compare`, `timeline`. A deck of nothing but bullet pages is
possible but the prompt pushes against it — a real generated deck comes back with
charts and stat rows, not paragraphs.

**Gradients are deliberately absent.** pptxgenjs accepts a `gradFill` option and
silently drops it, so a gradient would look right in the preview and vanish from
the export. Depth is built from overlapping translucent geometry instead, which
every renderer draws identically.

**Contrast is resolved against the field, not the template.** A preset's accent
is chosen to look right on its own background; putting that accent on a
deliberately dark section field gave 1.6:1 on one of the 44 presets.
`ensureContrast()` walks the colour toward black *or* white — testing both
directions, because a mid-tone like `#4DA3FF` needs dark ink while its luminance
reads as "dark background" — until the ratio passes. Every page asks for the
palette that suits the field it is painting.

### Three lanes, and why

```
page spec (JSON)
   ├─ Lane A ─ Office.js shapes      → inserted into the current deck   (seconds, no backend)
   ├─ Lane B ─ pptxgenjs in-process  → standalone .pptx                 (~1 ms/page, no Python)
   └─ Lane C ─ SVG → ppt-master      → standalone .pptx                 (~100 ms/page, needs Python)
```

Lane B is the default export. Lane C is opt-in via `ENGINE=pptmaster`; it is the
only one that can carry arbitrary vector paths, which the display list does not
emit today.

Neither B nor C can merge into the open deck, because of a hard API limit:

> **Office.js has no slide-import capability.** `insertSlides` and `importSlides`
> do not exist in the stable *or* preview API sets. `slides.add()` only creates a
> blank slide from a master layout, so a compiled `.pptx` cannot be merged into the
> deck you have open.

So the export lanes produce a file, and lane A redraws the same design natively.
All lanes read the same page spec, so content never drifts between them.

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
├── /api/generate   → ai.mjs       → OpenAI-compatible LLM + spec validation
├── /api/plan       → planner.mjs  → two-stage planning as two LLM calls
├── /api/quality    → quality.mjs  → deterministic checks over the display list
├── /api/compile    → render.mjs   → deck.mjs (pptxgenjs) or pptmaster.mjs (SVG)
├── /api/logs       → log.mjs      → JSONL on disk, ring buffer in memory
└── /api/health     → engine report (which writer is live, is a model configured)
```

The API is mounted on the **same origin** as the task pane on purpose: an https
page calling an http endpoint is blocked as mixed content, so a separate port
would have needed CORS and a second certificate.

---

## Export engines

Export is a swappable writer behind one route, `POST /api/compile`. Both engines
consume the same display list and produce a native, editable `.pptx`.

| | **pptxgenjs** (default) | **ppt-master** (opt-in) |
|---|---|---|
| Runs | in-process Node | Python subprocess |
| 12 pages | **16 ms** | 1,191 ms |
| Per page | **1.3 ms** | 99 ms |
| Install size | 7.5 MB | 548 MB |
| Theme colours | yes — every shape is a `schemeClr` | no — hex baked per shape |
| PowerPoint sections | yes | no |
| Native tables / charts | available | needs a special spec + flag |
| Arbitrary vector paths | no | yes |

Measured on this machine, same 12-page spec, both writing a deck of identical
page count.

```
ENGINE=pptxgenjs   # default; no Python, nothing to install
ENGINE=pptmaster   # needs the ppt-master checkout + its venv
```

### Why the default changed

The old pipeline rendered each page to SVG, then handed the file to a Python CLI
that compiled it into DrawingML. It worked, and it proved the layout maths — but
it also meant every export paid for a process spawn, a temp directory and a
548 MB checkout, in exchange for one capability the display list never uses
(arbitrary paths).

The replacement writes the package directly. Both paths stay honest about the
same thing: the deck is the display list, whichever writer serialises it.

### What pptxgenjs buys that SVG-compiling could not

**Theme references instead of literal colour.** Every shape records a slot
(`bg1`, `tx1`, `accent1`), not a hex value. Verified on a five-page deck: 0
`srgbClr` and 33 `schemeClr` across the slides, so rewriting the twelve slots in
`ppt/theme/theme1.xml` restyles the whole deck — and PowerPoint's own
Design → Themes does the same thing.

**Sections.** A `section` page becomes a real PowerPoint outline group, so the
deck collapses into named chapters in the slide pane instead of being a flat list
of 20 thumbnails.

### What it gives up, honestly

- Arbitrary vector paths. The display list only emits `rect` and `text`, so
  nothing is lost today; if freeform shapes are added later, lane C is why it
  stays available.
- ppt-master's authoring-convention checks — replaced by `server/quality.mjs`,
  which is stricter because it reads the display list instead of the output.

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

### Optional: the SVG engine

Export works out of the box — there is nothing to install. The ppt-master path is
only needed if you want arbitrary vector paths:

```bash
git clone https://github.com/hugohe3/ppt-master.git ppt-master
cd ppt-master && python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
echo 'ENGINE=pptmaster' >> server/.env
```

SlideKit finds `SlideKit/ppt-master` automatically and prefers its `.venv` for
Python, so no path configuration is needed in the common case.

Check what the backend can see at any time:

```bash
curl -k https://localhost:3000/api/health
```

---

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
| `engine`, `slides`, `bytes` | which writer ran, and what came out |
| `ms`, `msPerPage` | where time goes as decks grow |
| `sections`, `theme` | the structural decisions the writer made |
| `ok`, `blocking`, `warnings` | the quality verdict returned with the deck |
| `convertedBeforeFailure`, `lastSlide` | on a ppt-master failure, how far it got |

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
│   ├── api.mjs                  # routes: health, generate, plan, quality, compile
│   ├── ai.mjs                   # prompt + validation of model output
│   ├── deck.mjs                 # spec → .pptx (pptxgenjs), sections, masters
│   ├── opsToPptx.mjs            # display list → pptxgenjs (shapes, charts, tables)
│   ├── theme.mjs                # palette → the twelve OOXML theme slots
│   ├── themeWriter.mjs          # writes them into ppt/theme/theme1.xml
│   ├── quality.mjs              # deterministic checks over the display list
│   ├── render.mjs               # picks the engine, saves the file
│   ├── store.mjs                # output dir: naming, listing
│   ├── planner.mjs              # two-stage planning as LLM calls
│   ├── pptmaster.mjs            # optional: drives the SVG compiler
│   ├── compilerReport.mjs       # optional: parses that compiler's output
│   ├── pyRunner.mjs             # optional: shared Python invocation
│   ├── log.mjs                  # JSONL logging with request ids
│   └── config.mjs               # env + .env, engine choice, path detection
├── src/
│   ├── taskpane.html/.css/.js   # the UI (3 tabs)
│   ├── templates.js             # 24 design presets, 8 categories
│   ├── brandTemplates.js        # GENERATED: 20 brand identities
│   ├── icons.json               # 218 icons + Chinese aliases
│   ├── features/
│   │   ├── ops.js               # the display-list vocabulary
│   │   ├── plate.js             # design tokens, panels, contrast guards
│   │   ├── paint.js             # the twelve page layouts + Office.js renderer
│   │   ├── generate.js          # outline → page plan
│   │   ├── applyTemplate.js     # re-skin the open deck
│   │   └── icons.js             # icon insertion and shape replacement
│   └── core/
│       ├── fallbacks.js         # chart/table → rects+text, for non-native renderers
│       ├── opsToSvg.js          # display list → SVG (optional engine)
│       ├── preview.js           # display list → canvas
│       ├── outline.js           # outline parsing and pagination
│       ├── ppt.js               # Office.js wrappers
│       └── rasterize.js         # SVG → PNG for icons
├── scripts/                     # dev server, sideload, screenshots, tests
└── test/                        # 229 unit tests
```

## Development

```bash
npm test              # 229 unit tests (layout, design system, theme, deck, quality)
npm run test:ui       # 40 UI interaction tests in headless Chrome (needs npm start)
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

- **No slide import.** Exported decks are separate files, not merged pages — see
  [Three lanes](#three-lanes-and-why).
- **The default engine writes rectangles and text only.** That is the whole
  display list today, so nothing is missing in practice; arbitrary vector paths
  need `ENGINE=pptmaster`.
- **No rendered-file QA.** The checker reasons about the display list, not about
  a picture of the result, so it cannot catch a font the user's PowerPoint
  substitutes.
- **No gradients.** pptxgenjs drops them silently, so the design language uses
  layered translucency instead. A true gradient background would need an image.
- **Chart and table colours are literal, not theme slots.** OOXML charts take
  themed colours through a different mechanism that pptxgenjs does not expose, so
  those two page kinds do not follow a theme change.
- **No pictures.** The display list has no image op, so nothing embeds a photo or
  a logo yet.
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
