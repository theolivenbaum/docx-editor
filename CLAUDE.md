# Tesserae.DocxEditor

A [Tesserae](https://github.com/curiosity-ai/tesserae) ([Transpose](https://github.com/curiosity-ai/transpose) C#-to-JavaScript) library for viewing and editing `.docx` documents from C# — a page-exact WYSIWYG editor component and a headless document API, with no JS UI framework. It wraps the framework-agnostic core of [WordInWeb](https://github.com/theRealestAEP/wordinweb) (MIT), bundled into ONE self-contained browser-global script and embedded via `tps.json`.

## Layout

| Path | What it is |
| --- | --- |
| `Tesserae.DocxEditor/` | The C# wrapper (NuGet package). `src/Components/` — `DocxViewer` (read-only `IComponent`), `DocxEditor` (editable `IComponent`), `DocxDocument` (headless). `src/DOCX.cs` — the static factory. `src/js/index.ts` — the JS bundle entry (`window.docxeditor`). `src/js/headless.ts` — the no-DOM document API. |
| `Tesserae.DocxEditor.Sample/` | Runnable Tesserae demo of all three faces (Edit / View tabs + a headless showcase). |
| `packages/wordinweb-core/` | Vendored WordInWeb core (OOXML parser, Word-parity layout/pagination engine, render + edit model). Bundled into the wrapper's JS — **not** consumed as a NuGet/npm dependency. |

## The JS bundle

`Tesserae.DocxEditor/src/js/index.ts` imports from `packages/wordinweb-core/src/...` and is bundled by `Tesserae.DocxEditor/build/bundle.mjs` (esbuild) into ONE browser-global IIFE under `Tesserae.DocxEditor/assets/js/`:

- `docx-editor.js` / `docx-editor.min.js` → `window.docxeditor` — the WordInWeb engine + `DocxViewerController` / `DocxEditorController` + `DocxHeadless`.

The bundle is **self-contained**: everything is inlined (fflate/cfb/wmf/emf-converter are pure JS), no external imports, no runtime network/CDN, no WASM, no React/Vue. WordInWeb's font metrics are embedded in the core, so pagination matches Word without loading font files.

The committed `assets/js/*.js` (and `.min.js`) are what `tps.json` embeds, so **the dotnet build works from the committed bundles even without node/npm**. The csproj's `BundleDocxEditorJs` target regenerates them when node/npm are available (no-op-safe otherwise).

## Build

```bash
# Regenerate the JS bundle (needs node/npm + core deps):
cd packages/wordinweb-core && npm install    # fflate, cfb, wmf, emf-converter
cd ../../Tesserae.DocxEditor && npm install && npm run bundle

# Build the NuGet package:
dotnet build Tesserae.DocxEditor             # also re-runs the bundle step
```

The Transpose compiler is a global dotnet tool: `dotnet tool install --global Transpose.Compiler` (provides `tps`). `bundle.mjs` resolves the core's runtime deps from `packages/wordinweb-core/node_modules`, and rewrites the core's NodeNext `.js` import specifiers to their `.ts` sources via a resolve plugin.

## C# ↔ JS bridge

The C# components drive the bundled JS through Transpose `Script.Write(...)`. On mount (`DomObserver.WhenMounted`) `DocxViewer` constructs `new globalThis.docxeditor.DocxViewerController(host, opts)` and `DocxEditor` constructs `DocxEditorController`; `DocxDocument` wraps the headless `DocxHeadless`. Keep the C# method surface in sync with the controller/headless methods in `src/js/index.ts` and `src/js/headless.ts`.

Tesserae API note: the attributes helper is `Att(...)` (`Div(Att("my-class"))`) — the old `_(...)` spelling was removed in Tesserae 2026.7.

## Chrome must stay Tesserae

Only the engine's **content rendering** and direct-manipulation affordances (caret, selection rects, drawing handles) are used; all UI chrome is Tesserae. The vendored core carries opt-in `EditorHost` hooks that this wrapper sets to keep it that way:

| Hook | Effect |
| --- | --- |
| `suppressContextMenu` + `onContextMenuRequest` | Core skips its own DOM right-click menu (it still normalizes the selection and calls `preventDefault`) and hands coordinates to the host → a Tesserae `ContextMenu`. |
| `suppressObjectToolbar` | Core still draws a selected drawing's border/handles/move grip, but not its floating wrap/size mini toolbar → a Tesserae bar. |
| `dialogs` (`text`/`numberPair`/`color`/`lineStyle`) | Object commands prompt through host providers → Tesserae `Dialog`s, instead of the core's `edit/dialog.ts`. |

Each defaults to off, so other consumers of the core keep upstream behavior. The core also gained public `selectionText()` / `deleteSelection()` for a host-implemented copy/cut (`insertText()` was already public, used for paste).

When touching this: if you add a feature that makes the core paint UI, add a suppression hook and a Tesserae replacement rather than letting the core's chrome through. The regression check is that `[data-dxw-text-context-menu]`, `[data-dxw-input-dialog]` and `.dxw-input-dialog-backdrop` never appear in the DOM.

## Security — untrusted DOCX input

A `.docx` is attacker-controlled zip+XML. The core sanitizes at the parse/trust boundary (see `packages/wordinweb-core/src/parse/`, `zip.ts`, `xml.ts`). When touching parsing/rendering, preserve: no HTML-from-strings, sanitized hrefs, escaped CSS/XML, no DTD/external-entity resolution (XXE), zip-bomb/size caps, no zero-click external fetch (`TargetMode="External"`), recursion/element-count limits, and inert field codes / OLE.

## License

Wrapper: MIT © Curiosity GmbH. Bundled WordInWeb core: MIT. See `LICENSE`.
