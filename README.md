# Tesserae.DocxEditor

**Tesserae.DocxEditor** is a [Tesserae](https://github.com/curiosity-ai/tesserae) ([Transpose](https://github.com/curiosity-ai/transpose) C#-to-JavaScript) library for **viewing and editing `.docx` documents from C#** — a page-exact WYSIWYG editor and a headless document API, with no hand-written JavaScript and **no JavaScript UI framework** (no React, no Vue).

It is a thin C# wrapper around the framework-agnostic core of [WordInWeb](https://github.com/theRealestAEP/wordinweb) (MIT). That core — the OOXML parser, the **Word-parity layout/pagination engine**, the page painter and the editing model — is bundled into this package as **ONE self-contained browser-global script** (`window.docxeditor`) and embedded through `tps.json`, so there is **no preload step**: referencing the NuGet package is enough.

```bash
dotnet add package Tesserae.DocxEditor
```

## Why WordInWeb

Unlike a continuous-flow editor, WordInWeb parses OOXML into a typed model, runs a layout engine that **breaks lines with real font metrics and paginates like Microsoft Word**, and paints each page as absolutely-positioned DOM. In head-to-head testing against real Word output it reproduces pagination, list markers, headers/footers and complex layouts far more faithfully than a ProseMirror continuous-flow editor — documents open as **discrete pages**, not one long scroll.

## Two faces

| | Type | What it is |
| --- | --- | --- |
| **Visual** | `DocxEditor` | A page-exact WYSIWYG editor/viewer as a Tesserae `IComponent`, with a toolbar built entirely from Tesserae components. Open a `.docx`, edit it, save it back — round-tripping the real OOXML (fonts, theme colors, styles, tables, headers/footers, …). |
| **Headless** | `DocxDocument` | A no-DOM programmatic API for reading, editing, templating and saving documents with no UI. |

Both are reached through the static `DOCX` factory, mirroring Tesserae's own `UI` entry point.

## The visual editor

```csharp
using Tesserae.DocxEditor;
using static Tesserae.UI;

var editor = DOCX.Editor()
    .WithText("Type here, use the toolbar, then download as .docx.")
    .OnChange(() => Console.WriteLine("document changed"));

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

`DocxEditor` is a regular `IComponent`, so the usual Tesserae sizing helpers (`.W()`, `.H()`, `.WS()`, `.HS()`, `.S()`, `.Grow()`, …) all apply. The built-in toolbar (bold/italic/underline, alignment, a paragraph-style dropdown, undo/redo and a live word + page count) is composed from Tesserae `Button`/`Dropdown`/`Stack` components and reflects the current selection's formatting. Pass `NoToolbar()` to supply your own, or use `DOCX.Viewer(arrayBuffer)` for a read-only viewer.

### `DocxEditor` API

| Area | Methods |
| --- | --- |
| Setup | `WithText(text)`, `WithDocx(arrayBuffer)`, `ReadOnly(bool)`, `NoToolbar()`, `OnChange(handler)`, `OnReady(handler)` |
| Documents | `Load(arrayBuffer, onLoaded?)`, `NewDocument(text?)`, `Save(onSaved)`, `Download(filename)`, `GetText()`, `GetWordCount()`, `GetPageCount()` |
| Marks | `ToggleBold()`, `ToggleItalic()`, `ToggleUnderline()` |
| Paragraph | `SetAlignment("left"\|"center"\|"right"\|"justify")`, `ApplyStyle(styleId)` |
| View | `SetZoom(factor)` |
| History | `Undo()`, `Redo()` |
| Escape hatch | `Controller` — the raw `DocxEditorController` JS instance |

The full WordInWeb command set (tables, images, lists, comments, footnotes, find/replace, charts, math, track-changes, …) is reachable through `Controller` and can be surfaced in C# incrementally.

## The headless API

```csharp
var doc = DOCX.NewDocument("Invoice for {customer}, total {amount}.");
Console.WriteLine(doc.GetWordCount());                     // 5
Console.WriteLine(string.Join(", ", doc.GetVariables()));  // customer, amount
Console.WriteLine(doc.GetPageCount());                     // 1

doc.SetVariable("customer", "Jane Doe").SetVariable("amount", "1,200 EUR");
await doc.ApplyVariablesAsync();
doc.Download("invoice.docx");

// Or load an existing .docx, substitute, and get the bytes back:
var loaded = await DOCX.LoadAsync(arrayBuffer);
await loaded.ApplyVariablesAsync(new Dictionary<string, string> {
    { "customer", "Jane Doe" }, { "amount", "1,200 EUR" },
});
var bytes = await loaded.ToBytesAsync();
```

Editing methods mutate the underlying model and return `this`, so calls chain naturally from C#.

### `DocxDocument` API

| Area | Methods |
| --- | --- |
| Construction | `DOCX.NewDocument(text?)`, `DOCX.LoadAsync(arrayBuffer)` |
| Reading | `GetText()`, `GetWordCount()`, `GetCharacterCount(includeSpaces?)`, `GetParagraphCount()`, `GetTableCount()`, `GetPageCount()`, `GetVariables()` |
| Editing | `ReplaceText(find, replacement, matchCase?)` |
| Templates | `SetVariable(name, value)`, `ApplyVariablesAsync(variables?)` |
| Export | `ToBytesAsync()`, `Download(filename)` |
| Escape hatch | `Handle` — the raw `DocxHeadless` JS instance |

## Sample app

[`Tesserae.DocxEditor.Sample`](Tesserae.DocxEditor.Sample) is a runnable Tesserae app demonstrating both faces: a page-exact WYSIWYG editor with a Tesserae toolbar, file open/download, a read-only toggle, and a headless `DocxDocument` templating showcase.

```bash
dotnet build Tesserae.DocxEditor.Sample
dotnet serve -d Tesserae.DocxEditor.Sample/bin/Debug/netstandard2.0/tps
```

## How the JavaScript is embedded

`Tesserae.DocxEditor/build/bundle.mjs` uses [esbuild](https://esbuild.github.io/) to produce **ONE self-contained** browser-global IIFE (a readable `.js` and a minified `.min.js` — Transpose picks the readable one for Debug builds and the minified one for Release):

| File | Global | Contents |
| --- | --- | --- |
| `assets/js/docx-editor.js` | `window.docxeditor` | the WordInWeb core (parser + Word-parity layout/pagination + page painter + editing), the vanilla `DocxEditorController`, and the headless `DocxHeadless` API (see `Tesserae.DocxEditor/src/js/index.ts`) |

The bundle is **self-contained by design**: everything is inlined — no external imports, no runtime network/CDN, no WASM, and no JS UI framework. The core's runtime deps (fflate, cfb, wmf, emf-converter) are pure JavaScript and inlined too, and WordInWeb's layout metrics are embedded in the core, so pagination matches Word without loading font files.

## Building

```bash
dotnet tool install --global Transpose.Compiler   # provides the `tps` compiler

cd packages/wordinweb-core && npm install         # core runtime deps
cd ../../Tesserae.DocxEditor && npm install && npm run bundle
dotnet build                                     # builds the package (also re-runs the bundle step)
```

The csproj refreshes the JS bundle before each build via the `BundleDocxEditorJs` MSBuild target, so the embedded JS always matches the current core sources. The step is no-op-safe: if node/npm are unavailable, the previously generated (and committed) bundle under `assets/js/` is used instead.

## Source library

The DOCX parser, Word-parity layout engine, page painter and editing model come from [WordInWeb](https://github.com/theRealestAEP/wordinweb). Its source is vendored in this repository under [`packages/wordinweb-core`](packages/wordinweb-core) and is licensed MIT. See [LICENSE](LICENSE).

## License

The Tesserae.DocxEditor C# wrapper is MIT © Curiosity GmbH. The bundled WordInWeb core is MIT © its respective authors.
