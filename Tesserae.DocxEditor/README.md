# Tesserae.DocxEditor

**Tesserae.DocxEditor** is a [Tesserae](https://github.com/curiosity-ai/tesserae) (Transpose
C#-to-JavaScript) wrapper around the [WordInWeb](https://github.com/theRealestAEP/wordinweb) engine —
a **high-fidelity, page-exact DOCX viewer/editor** with **Word-parity layout and pagination**, running
fully in the browser with **no JavaScript UI framework** (no React, no Vue).

The engine — the OOXML parser, the Word-parity layout/pagination engine, and the editing model — is
bundled into this NuGet package as **one self-contained browser-global script** (`window.docxeditor`)
and embedded through `tps.json`, so there is **no preload step**: referencing the package is enough.

```bash
dotnet add package Tesserae.DocxEditor
```

Two faces are exposed:

- **`DocxEditor`** — a visual, editable, page-exact component (a Tesserae `IComponent`) with a toolbar
  composed entirely from Tesserae components. Open a `.docx`, edit it, save it back — round-tripping
  the real OOXML (fonts, styles, tables, headers/footers, …).
- **`DocxDocument`** — a headless, no-DOM programmatic API for reading, editing, templating and saving
  documents with no UI.

## Why WordInWeb

Unlike a continuous-flow editor, WordInWeb parses OOXML into a typed model, runs a layout engine that
**breaks lines with real font metrics and paginates like Microsoft Word**, and paints each page as
absolutely-positioned DOM. In head-to-head testing against real Word output it reproduces pagination,
list markers, headers/footers and complex layouts far more faithfully than a ProseMirror
continuous-flow editor.

## Usage — the visual editor

```csharp
using Tesserae.DocxEditor;
using static Tesserae.UI;

var editor = DOCX.Editor()
    .WithText("Type here, use the toolbar, then download as .docx.")
    .OnChange(() => Console.WriteLine("document changed"));

// Or a read-only, page-exact viewer seeded with a .docx ArrayBuffer:
// var viewer = DOCX.Viewer(arrayBuffer);

document.body.appendChild(
    Stack().S().Children(
        HStack().Children(
            Button("Download").OnClick(() => editor.Download("my.docx"))
        ),
        editor.Grow()
    ).Render()
);
```

`DocxEditor` is a regular `IComponent`, so the usual Tesserae sizing helpers
(`.W()`, `.H()`, `.WS()`, `.HS()`, `.S()`, `.Grow()`, …) apply. Pass `NoToolbar()` to supply your own
toolbar, `ReadOnly()` for a viewer.

### `DocxEditor` API

| Area         | Methods |
|--------------|---------|
| Setup        | `WithText(text)`, `WithDocx(arrayBuffer)`, `ReadOnly(bool)`, `NoToolbar()`, `OnChange(handler)`, `OnReady(handler)` |
| Documents    | `Load(arrayBuffer, onLoaded?)`, `NewDocument(text?)`, `Save(onSaved)`, `Download(filename)`, `GetText()`, `GetWordCount()`, `GetPageCount()` |
| Marks        | `ToggleBold()`, `ToggleItalic()`, `ToggleUnderline()` |
| Paragraph    | `SetAlignment("left"\|"center"\|"right"\|"justify")`, `ApplyStyle(styleId)` |
| View         | `SetZoom(factor)` |
| History      | `Undo()`, `Redo()` |
| Escape hatch | `Controller` — the raw `DocxEditorController` JS instance |

The built-in toolbar (Bold/Italic/Underline, alignment, paragraph-style dropdown, undo/redo, live
word + page count) is built from Tesserae `Button`/`Dropdown`/`Stack` components and reflects the
current selection's formatting. The full WordInWeb command set (tables, images, lists, comments,
footnotes, find/replace, track-changes, …) is reachable through `Controller`.

## Usage — the headless API

```csharp
var doc = DOCX.NewDocument("Invoice for {customer}, total {amount}.");
Console.WriteLine(doc.GetWordCount());                    // 5
Console.WriteLine(string.Join(", ", doc.GetVariables()));  // customer, amount
Console.WriteLine(doc.GetPageCount());                     // 1

// Template-fill and save:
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

`DocxDocument` also exposes `GetText()`, `GetCharacterCount(includeSpaces)`, `GetParagraphCount()`,
`GetTableCount()` and `ReplaceText(find, replacement, matchCase)`.

## How the JavaScript is embedded

`build/bundle.mjs` uses [esbuild](https://esbuild.github.io/) to produce **one self-contained**
browser-global IIFE (a readable `.js` + a minified `.min.js`; Transpose picks the readable one for
Debug builds and the minified one for Release):

| File | Global | Contents |
|------|--------|----------|
| `assets/js/docx-editor.js` | `window.docxeditor` | the WordInWeb core (parser + Word-parity layout/pagination + editing), the vanilla `DocxEditorController`, and the headless `DocxHeadless` API (see `src/js/index.ts`) |

The bundle is **self-contained by design**: everything is inlined — no external imports, no runtime
network/CDN, no WASM, and no JS UI framework. WordInWeb's layout metrics are embedded in the core, so
pagination matches Word without loading font files.

The committed `assets/js/*.js` are what `tps.json` embeds, so the dotnet build works from the
committed bundle even without node/npm. The csproj's `BundleDocxEditorJs` target regenerates it when
node/npm are available (no-op-safe otherwise).

## Building

```bash
# Regenerate the JS bundle (needs node/npm):
cd ../packages/wordinweb-core && npm install   # core runtime deps (fflate/cfb/wmf/emf-converter)
cd ../../Tesserae.DocxEditor && npm install && npm run bundle

# Build the NuGet package (also re-runs the bundle step):
dotnet build
```

## Scope note

This wrapper reuses WordInWeb's page-exact painter, so documents open with Word-like pagination
(discrete pages, headers/footers, real list markers). The C# method surface exposes the common
view/edit operations; the rest of the WordInWeb command set (charts, math, SmartArt, comments,
footnotes, fields, track-changes) is available on the underlying `Controller` and can be surfaced
incrementally.

## License

Wrapper: MIT © Curiosity GmbH. Bundled WordInWeb core: MIT © its authors.
