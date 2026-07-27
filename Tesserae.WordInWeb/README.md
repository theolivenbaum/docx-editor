# Tesserae.WordInWeb

**Tesserae.WordInWeb** is a [Tesserae](https://github.com/curiosity-ai/tesserae) (H5 C#-to-JavaScript) library that wraps the [WordInWeb](https://github.com/theRealestAEP/wordinweb) engine — a **high-fidelity, page-exact DOCX viewer/editor** with **Word-parity layout and pagination**, running fully in the browser with **no JavaScript UI framework** (no React, no Vue).

It is a thin C# wrapper around the framework-agnostic core of WordInWeb (`@wordinweb/core`, Apache-2.0). That core — the OOXML parser, the Word-parity layout/pagination engine, and the editing model — is bundled into this package as **one self-contained browser-global script** (`window.wordinweb`) and embedded through `h5.json`, so there is **no preload step**: referencing the NuGet package is enough.

```bash
dotnet add package Tesserae.WordInWeb
```

## Why WordInWeb

Unlike a continuous-flow editor, WordInWeb parses OOXML into a typed model, runs a layout engine that **breaks lines with real font metrics and paginates like Microsoft Word**, and paints each page as absolutely-positioned DOM. In head-to-head testing against real Word output it reproduces pagination, list markers, headers/footers, and complex layouts far more faithfully than a ProseMirror continuous-flow editor.

## Usage

```csharp
using Tesserae.WordInWeb;
using static Tesserae.UI;

// Interactive, page-exact editor with a Tesserae toolbar:
var editor = WORD.Editor().OnReady(() => Console.WriteLine("ready"));

// Or a read-only viewer seeded with a .docx ArrayBuffer:
var viewer = WORD.Viewer(arrayBuffer);

document.body.appendChild(
    Stack().S().Children(
        HStack().Children(
            Button("Open .docx…").OnClick(OpenFile),
            Button("Download").OnClick(() => editor.Download("my.docx"))
        ),
        editor.Grow()
    ).Render()
);
```

`WordInWebEditor` is a regular `IComponent`, so the usual Tesserae sizing helpers (`.W()`, `.H()`, `.S()`, `.Grow()`, …) all apply. Pass `NoToolbar()` to supply your own toolbar, `ReadOnly()` for a viewer.

### `WordInWebEditor` API

| Area | Methods |
| --- | --- |
| Setup | `WithDocx(arrayBuffer)`, `ReadOnly(bool)`, `NoToolbar()`, `OnChange(handler)`, `OnReady(handler)` |
| Documents | `Load(arrayBuffer, onLoaded?)`, `NewDocument()`, `Save(onSaved)`, `Download(filename)`, `GetText()`, `GetWordCount()`, `GetPageCount()` |
| Marks | `ToggleBold`, `ToggleItalic`, `ToggleUnderline` |
| Paragraph | `SetAlignment("left"\|"center"\|"right"\|"justify")`, `ApplyStyle(styleId)` |
| View | `SetZoom(factor)` |
| History | `Undo()`, `Redo()` |
| Escape hatch | `Controller` — the raw `WordInWebController` JS instance |

## How the JavaScript is embedded

`build/bundle.mjs` uses [esbuild](https://esbuild.github.io/) to produce **one self-contained** browser-global IIFE (readable `.js` + minified `.min.js`; H5 picks the readable one for Debug builds and the minified one for Release):

| File | Global | Contents |
| --- | --- | --- |
| `assets/js/wordinweb.js` | `window.wordinweb` | the WordInWeb core (parser + Word-parity layout/pagination + editing) **and** the vanilla `WordInWebController` (see `src/js/index.ts`) |

The bundle is **self-contained by design**: everything is inlined — no external imports, no runtime network/CDN, no WASM, and no JS UI framework. WordInWeb's layout metrics are embedded in the core, so pagination matches Word without loading font files.

The committed `assets/js/*.js` are what `h5.json` embeds, so the dotnet build works from the committed bundle even without node/npm. The csproj's `BundleWordInWebJs` target regenerates it when node/npm are available (no-op-safe otherwise).

## Building

```bash
# Regenerate the JS bundle (needs node/npm):
cd packages/wordinweb-core && npm install          # core runtime deps (fflate/cfb/wmf/emf-converter)
cd ../../Tesserae.WordInWeb && npm install && npm run bundle

# Build the NuGet package (also re-runs the bundle step):
dotnet build Tesserae.WordInWeb
```

## Layout

| Path | What it is |
| --- | --- |
| `Tesserae.WordInWeb/` | The C# wrapper (NuGet package). `src/Components/WordInWebEditor.cs` — the visual `IComponent`. `src/WORD.cs` — the static factory. `src/js/index.ts` — the JS bundle entry (`window.wordinweb`). |
| `packages/wordinweb-core/` | Vendored WordInWeb core (OOXML parser, Word-parity layout/pagination engine, editing model). Bundled into the wrapper's JS — **not** consumed as a NuGet/npm dependency. |

## Scope note

This wrapper reuses WordInWeb's page-exact painter, so documents open with Word-like pagination (discrete pages, headers/footers, real list markers). The C# method surface exposes the common view/edit operations; the full WordInWeb command set (charts, math, SmartArt, comments, footnotes, fields, track-changes) is available on the underlying `Controller` and can be surfaced incrementally.

## License

Wrapper: MIT © Curiosity GmbH. Bundled WordInWeb core: MIT © its authors. See `LICENSE`.
