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

Three faces are exposed:

- **`DocxViewer`** — a **read-only**, page-exact component. The engine's editing layer is never
  constructed, so the document is inert: no caret, no selection editing. Its toolbar is just zoom and
  page navigation.
- **`DocxEditor`** — an **editable**, page-exact WYSIWYG component. Open a `.docx`, edit it, save it
  back — round-tripping the real OOXML (fonts, styles, tables, headers/footers, …).
- **`DocxDocument`** — a headless, no-DOM programmatic API for reading, editing, templating and saving
  documents with no UI.

**All chrome is Tesserae.** Only the engine's *content rendering* and direct-manipulation affordances
(caret, selection rectangles, drawing handles) are used. The toolbar, the right-click menu (a Tesserae
`ContextMenu`), the prompts the object commands need (Tesserae `Dialog`s) and the bar for a selected
image or shape are all Tesserae components; the engine's own DOM menus, floating toolbars and dialogs
are suppressed.

## Why WordInWeb

Unlike a continuous-flow editor, WordInWeb parses OOXML into a typed model, runs a layout engine that
**breaks lines with real font metrics and paginates like Microsoft Word**, and paints each page as
absolutely-positioned DOM. In head-to-head testing against real Word output it reproduces pagination,
list markers, headers/footers and complex layouts far more faithfully than a ProseMirror
continuous-flow editor.

## Usage — the viewer and the editor

```csharp
using Tesserae.DocxEditor;
using static Tesserae.UI;

// Read-only: the editing layer is never built.
var viewer = DOCX.Viewer(arrayBuffer);

// Editable:
var editor = DOCX.Editor()
    .WithText("Type here, use the toolbar, then download as .docx.")
    .OnChange(() => Console.WriteLine("document changed"));

document.body.appendChild(
    Stack().S().Children(
        HStack().Children(
            Button("Download").OnClick(() => editor.Download("my.docx"))
        ),
        editor.Grow()
    ).Render()
);
```

Both are regular `IComponent`s, so the usual Tesserae sizing helpers
(`.W()`, `.H()`, `.WS()`, `.HS()`, `.S()`, `.Grow()`, …) apply, and both accept `NoToolbar()` if you
want to supply your own.

### `DocxViewer` API (read-only)

| Area         | Methods |
|--------------|---------|
| Setup        | `WithDocx(arrayBuffer)`, `WithZoom(factor)`, `NoToolbar()`, `OnChange(handler)`, `OnReady(handler)` |
| Documents    | `Load(arrayBuffer, onLoaded?)`, `Save(onSaved)`, `Download(filename)`, `GetText()`, `GetWordCount()`, `GetPageCount()` |
| View         | `SetZoom(factor)`, `GetZoom()`, `ScrollToPage(page)`, `GetCurrentPage()` |
| Escape hatch | `Controller` — the raw `DocxViewerController` JS instance |

### `DocxEditor` API (editable)

| Area         | Methods |
|--------------|---------|
| Setup        | `WithText(text)`, `WithDocx(arrayBuffer)`, `NoToolbar()`, `NoContextMenu()`, `OnChange(handler)`, `OnReady(handler)` |
| Documents    | `Load(arrayBuffer, onLoaded?)`, `NewDocument(text?)`, `Save(onSaved)`, `Download(filename)`, `GetText()`, `GetWordCount()`, `GetPageCount()` |
| Marks        | `ToggleBold()`, `ToggleItalic()`, `ToggleUnderline()` |
| Paragraph    | `SetAlignment("left"\|"center"\|"right"\|"justify")`, `SetListType("bullet"\|"number")`, `ApplyStyle(styleId)` |
| Selection    | `HasSelection()`, `SelectAll()` |
| View         | `SetZoom(factor)` |
| History      | `Undo()`, `Redo()` |
| Escape hatch | `Controller` — the raw `DocxEditorController` JS instance |

The editor's toolbar (Bold/Italic/Underline, alignment, lists, paragraph-style dropdown, undo/redo,
live word + page count) is built from Tesserae `Button`/`Dropdown`/`Stack` components and reflects the
current selection's formatting. Right-clicking the document opens a Tesserae `ContextMenu`
(copy/cut/paste, marks, link, lists, alignment, select-all); pass `NoContextMenu()` to drop it. The
full WordInWeb command set (tables, images, comments, footnotes, find/replace, track-changes, …) is
reachable through `Controller`.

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
| `assets/js/docx-editor.js` | `window.docxeditor` | the WordInWeb core (parser + Word-parity layout/pagination + editing), the vanilla `DocxViewerController` / `DocxEditorController`, and the headless `DocxHeadless` API (see `src/js/index.ts`) |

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

## Keeping the chrome Tesserae-only

The vendored core exposes opt-in `EditorHost` hooks that this wrapper sets so the engine draws no UI
of its own:

| Hook | Effect |
| --- | --- |
| `suppressContextMenu` + `onContextMenuRequest` | The engine still normalizes the selection and calls `preventDefault`, then hands the coordinates to the host instead of building its own DOM menu. |
| `suppressObjectToolbar` | The engine draws a selected drawing's border, resize handles and move grip (direct manipulation) but not its floating wrap/size toolbar. |
| `dialogs` | The object commands (exact size, page position, rotation, alt text, fill, outline) prompt through host-supplied providers instead of the engine's built-in dialogs. |

Each hook defaults to off, so other consumers of the core keep the built-in behavior.

## Scope note

This wrapper reuses WordInWeb's page-exact painter, so documents open with Word-like pagination
(discrete pages, headers/footers, real list markers). The C# method surface exposes the common
view/edit operations; the rest of the WordInWeb command set (charts, math, SmartArt, comments,
footnotes, fields, track-changes) is available on the underlying `Controller` and can be surfaced
incrementally.

## License

Wrapper: MIT © Curiosity GmbH. Bundled WordInWeb core: MIT © its authors.
