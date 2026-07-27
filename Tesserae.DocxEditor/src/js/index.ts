/**
 * Tesserae.DocxEditor — the JS bundle entry (window.docxeditor).
 *
 * Framework-agnostic, vanilla controllers over the WordInWeb core
 * (@wordinweb/core, MIT) — a Word-parity DOCX layout/render/edit engine.
 * There is NO JavaScript UI framework here (no React/Vue), and no UI chrome
 * either: only the core's *content rendering* is used. Menus, toolbars and
 * dialogs are all supplied by the C#/Tesserae side, so the component's chrome
 * is Tesserae end to end.
 *
 * Two controllers, mirroring the two C# components:
 *   DocxViewerController  — parse -> layout -> paint. Read-only; the editing
 *                           layer is never constructed.
 *   DocxEditorController  — extends the viewer with the core's interaction
 *                           layer, and routes every piece of chrome the core
 *                           would otherwise draw itself (context menu, object
 *                           toolbar, dialogs) out to the host.
 *
 * Bundled (esbuild) into a single self-contained browser-global IIFE:
 *   assets/js/docx-editor.js  ->  window.docxeditor
 * No runtime external dependencies, no network, no WASM.
 */
import {
  DocxDocument,
  layoutDocument,
  renderToDom,
  createMeasurer,
  DocxEditor,
  EditHistory,
  applyRunFormat,
  summarizeSelection,
  setParagraphStyle,
  setParagraphAlignment,
  setListType,
  setLink,
  removeLink,
} from "../../../packages/wordinweb-core/src/index";
import { DocxHeadless, docxBytes, blankDocxBytes } from "./headless";

export interface DocxViewerOptions {
  zoom?: number;
  /** Invoked after every re-paint (page count / word count may have changed). */
  onChange?: () => void;
}

export interface DocxEditorOptions extends DocxViewerOptions {
  /** Invoked when the caret/selection moves, so a host toolbar can refresh. */
  onStateChange?: () => void;
  /**
   * Invoked instead of the core's built-in right-click menu, with viewport
   * coordinates and whether text is selected. The host shows its own menu.
   */
  onContextMenu?: (x: number, y: number, hasSelection: boolean) => void;
  /** Invoked when a drawing/image is selected (true) or deselected (false). */
  onObjectSelection?: (selected: boolean) => void;
  /** Host-supplied prompts, replacing the core's built-in dialogs. */
  prompts?: HostPrompts;
}

/**
 * Prompt providers the host installs so the core's object commands ask through
 * the host's UI toolkit. Each resolves with the entered value, or null when the
 * user cancels.
 */
export interface HostPrompts {
  text?: (title: string, label: string, value: string) => Promise<string | null>;
  numberPair?: (
    title: string, firstLabel: string, secondLabel: string, first: number, second: number,
  ) => Promise<{ first: number; second: number } | null>;
  color?: (title: string, value: string | null, allowNone: boolean) => Promise<string | null | undefined>;
  lineStyle?: (
    title: string, color: string, width: number, style: string,
  ) => Promise<{ color: string; width: number; style: string } | null>;
}

/**
 * Read-only, page-exact DOCX surface: parse, lay out, paint. This is the whole
 * viewer — none of the core's editing or chrome code is reachable from here.
 */
export class DocxViewerController {
  protected host: HTMLElement;
  protected container: HTMLElement;
  protected doc: any = null;
  protected layout: any = null;
  protected handle: any = null;
  protected measurer: any = createMeasurer();
  protected zoom: number;

  public onChange: (() => void) | null = null;

  constructor(host: HTMLElement, options: DocxViewerOptions = {}) {
    this.host = host;
    this.zoom = options.zoom ?? 1;
    this.onChange = options.onChange ?? null;

    this.container = document.createElement("div");
    this.container.className = "docx-surface";
    this.container.style.cssText = "width:100%;height:100%;overflow:auto;background:#f3f3f3;";
    this.host.appendChild(this.container);
  }

  /** Whether the interaction layer is active. Always false for a viewer. */
  protected get interactive(): boolean { return false; }

  /** Re-layout + re-paint after a model change; returns the page count. */
  protected rerender(dirtyBlock?: any, _scope?: string, dirtySource?: any): number {
    const { scrollTop, scrollLeft } = this.container;
    this.layout = layoutDocument(this.doc, {
      measurer: this.measurer,
      prev: this.layout ?? undefined,
      dirtyHint: dirtyBlock,
      dirtySource,
    } as any);
    this.handle = renderToDom(this.doc, this.layout, this.container, {
      zoom: this.zoom,
      interactive: this.interactive,
      virtualize: true,
    } as any, this.handle);
    this.container.scrollTop = scrollTop;
    this.container.scrollLeft = scrollLeft;
    this.afterRender();
    this.onChange?.();
    return this.layout.pages.length;
  }

  /** Hook for subclasses to re-sync their interaction layer after a paint. */
  protected afterRender(): void { /* nothing to do for a viewer */ }

  /** Called after a new document is installed; subclasses attach editing here. */
  protected afterLoad(): void { /* nothing to do for a viewer */ }

  /** Called before the current document is replaced or torn down. */
  protected beforeUnload(): void { /* nothing to do for a viewer */ }

  // ── Document I/O ────────────────────────────────────────────────────────────

  /** Load a .docx (ArrayBuffer/Uint8Array) and paint it. */
  loadBuffer(data: ArrayBuffer | Uint8Array): Promise<void> {
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    this.beforeUnload();
    this.doc = DocxDocument.load(bytes);
    this.layout = null;
    this.rerender();
    this.afterLoad();
    return Promise.resolve();
  }

  /** Start a fresh document, optionally seeded with a single line of text. */
  newDocument(text?: string): void {
    this.beforeUnload();
    this.doc = DocxDocument.load(text && text.length ? docxBytes(text) : blankDocxBytes());
    this.layout = null;
    this.rerender();
    this.afterLoad();
  }

  /** Serialize the current document back to .docx bytes. */
  saveBytes(): Uint8Array {
    return this.doc ? this.doc.save() : new Uint8Array();
  }

  /** Serialize to a Blob for download. */
  saveBlob(): Promise<Blob> {
    return Promise.resolve(new Blob([this.saveBytes()], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }));
  }

  // ── Queries ──────────────────────────────────────────────────────────────────

  getPageCount(): number { return this.layout ? this.layout.pages.length : 0; }
  getText(): string { return this.container ? (this.container.innerText || "") : ""; }
  getWordCount(): number {
    const t = this.getText().trim();
    return t.length === 0 ? 0 : t.split(/\s+/).length;
  }

  getZoom(): number { return this.zoom; }
  setZoom(zoom: number): void { this.zoom = zoom; this.rerender(); }

  /** Scroll the surface so that 1-based `page` is at the top. */
  scrollToPage(page: number): void {
    const pages = this.container.querySelectorAll(".dxw-page");
    const el = pages[Math.max(0, Math.min(page, pages.length) - 1)] as HTMLElement | undefined;
    if (el) this.container.scrollTop = el.offsetTop;
  }

  /** 1-based index of the page currently filling most of the viewport. */
  getCurrentPage(): number {
    const pages = this.container.querySelectorAll(".dxw-page");
    const mid = this.container.scrollTop + this.container.clientHeight / 2;
    for (let i = 0; i < pages.length; i++) {
      const el = pages[i] as HTMLElement;
      if (mid >= el.offsetTop && mid < el.offsetTop + el.offsetHeight) return i + 1;
    }
    return pages.length > 0 ? 1 : 0;
  }

  destroy(): void {
    this.beforeUnload();
    try { this.handle?._stopVirtualizer?.(); } catch { /* noop */ }
    if (this.container && this.container.parentNode) this.container.parentNode.removeChild(this.container);
    this.doc = this.layout = this.handle = null;
  }
}

/**
 * Editable surface. Adds the core's interaction layer on top of the viewer and
 * pushes every bit of chrome the core would draw itself out to the host, so the
 * only DOM the core owns here is the painted document plus direct-manipulation
 * affordances (caret, selection rects, drawing handles).
 */
export class DocxEditorController extends DocxViewerController {
  private editor: any = null;
  private history: any = null;
  private opts: DocxEditorOptions;

  public onStateChange: (() => void) | null = null;
  private selListener: (() => void) | null = null;
  private objListener: ((e: Event) => void) | null = null;

  constructor(host: HTMLElement, options: DocxEditorOptions = {}) {
    super(host, options);
    this.opts = options || {};
    this.onStateChange = this.opts.onStateChange ?? null;

    // The core dispatches these on `document` whenever the caret/selection or
    // the drawing selection changes; forward them so host chrome can refresh.
    this.selListener = () => this.onStateChange?.();
    document.addEventListener("dxw-selection", this.selListener);
    this.objListener = (e: Event) =>
      this.opts.onObjectSelection?.(!!(e as CustomEvent).detail);
    document.addEventListener("dxw-object-selection", this.objListener);
  }

  protected get interactive(): boolean { return true; }

  protected afterRender(): void {
    this.editor?.afterRender?.();
    this.onStateChange?.();
  }

  protected afterLoad(): void { this.mountEditor(); }

  protected beforeUnload(): void {
    try { this.editor?.detach?.(); } catch { /* noop */ }
    this.editor = null;
  }

  /** Bridges the host's prompt providers onto the core's dialog contract. */
  private buildDialogs(): any {
    const p = this.opts.prompts;
    if (!p) return undefined;
    const dialogs: any = {};
    if (p.text) {
      dialogs.text = (o: any) => p.text!(o.title, o.label ?? "", o.value ?? "");
    }
    if (p.numberPair) {
      dialogs.numberPair = (o: any) =>
        p.numberPair!(o.title, o.firstLabel, o.secondLabel, o.value.first, o.value.second);
    }
    if (p.color) {
      dialogs.color = (o: any) => p.color!(o.title, o.value, !!o.allowNone);
    }
    if (p.lineStyle) {
      dialogs.lineStyle = (o: any) =>
        p.lineStyle!(o.title, o.color, o.width, o.style).then((r) =>
          r ? { color: r.color, width: r.width, style: r.style as any } : null);
    }
    return dialogs;
  }

  private mountEditor(): void {
    this.history = new EditHistory(this.doc);
    const self = this;
    this.editor = new DocxEditor({
      doc: this.doc,
      container: this.container,
      getHandle: () => self.handle,
      rerender: (dirtyBlock?: any, scope?: string, dirtySource?: any) =>
        self.rerender(dirtyBlock, scope, dirtySource),
      zoom: this.zoom,
      history: this.history,
      onFormatShortcut: (kind: "bold" | "italic" | "underline") => self.applyMark(kind),
      onStyleShortcut: (styleId: string | null) => self.applyStyle(styleId),
      onTextCommand: (command: string) => self.textCommand(command),
      // Chrome the host owns instead of the core:
      suppressContextMenu: !!this.opts.onContextMenu,
      onContextMenuRequest: (info: any) =>
        self.opts.onContextMenu?.(info.x, info.y, info.hasSelection),
      suppressObjectToolbar: true,
      dialogs: this.buildDialogs(),
    } as any);
    this.editor.attach?.();
  }

  // ── Selection state (for host toolbars) ─────────────────────────────────────

  private segments(): any[] { return this.editor?.getSelectionSegments?.() ?? []; }

  getSelectionFormat(): any {
    const segs = this.segments();
    return segs.length === 0 ? null : summarizeSelection(segs);
  }
  isBold(): boolean { return this.getSelectionFormat()?.bold === true; }
  isItalic(): boolean { return this.getSelectionFormat()?.italic === true; }
  isUnderline(): boolean { return this.getSelectionFormat()?.underline === true; }
  hasSelection(): boolean { return this.segments().length > 0; }
  hasSelectedObject(): boolean { return this.editor?.hasSelectedObject?.() ?? false; }

  /** The selected drawing's kind ("image"/"shape"/"line"/…), or null. */
  getSelectedObjectKind(): string | null {
    return this.editor?.getSelectedObjectContext?.()?.kind ?? null;
  }

  /** Runs one of the core's selected-object commands (wrap/size/rotate/…). */
  runObjectCommand(command: string): boolean {
    return this.editor?.runSelectedObjectCommand?.(command) ?? false;
  }

  /** Arranges the selected object (bring to front, align, …). */
  arrangeObject(action: string): boolean {
    return this.editor?.arrangeSelectedObject?.(action) ?? false;
  }

  // ── Commands ────────────────────────────────────────────────────────────────

  /** Mark toggle (bold/italic/underline) over the current selection. */
  applyMark(kind: "bold" | "italic" | "underline"): void {
    const segs = this.segments();
    if (segs.length === 0) return;
    const selectedAll = this.editor.isEntireDocumentSelected?.() ?? false;
    const fmt = summarizeSelection(segs);
    const patch =
      kind === "bold" ? { bold: !fmt?.bold } :
      kind === "italic" ? { italic: !fmt?.italic } :
      { underline: !fmt?.underline };
    this.history?.checkpoint?.();
    const formatted = applyRunFormat(this.doc, segs, patch as any);
    this.rerender();
    if (selectedAll) this.editor.selectAll?.();
    else if (formatted && formatted.length > 0) this.editor.selectRanges?.(formatted);
  }

  /** Paragraph targets: the selected paragraphs, else the caret's paragraph. */
  private paragraphTargets(): any[] {
    const segs = this.segments();
    if (segs.length > 0) return segs.map((s: any) => s.t).filter(Boolean);
    const caret = this.editor?.getCaretTarget?.();
    return caret ? [caret.t] : [];
  }

  /** Apply a paragraph style (e.g. "Heading1", or null for Normal). */
  applyStyle(styleId: string | null): void {
    const targets = this.paragraphTargets();
    if (targets.length === 0) return;
    this.history?.checkpoint?.();
    if (setParagraphStyle(this.doc, targets as any, styleId)) this.rerender();
  }

  /** Alignment and list commands (also the core's keyboard/menu command sink). */
  textCommand(command: string): void {
    const targets = this.paragraphTargets();
    if (targets.length === 0) return;
    if (command === "alignLeft" || command === "alignCenter" || command === "alignRight" || command === "justify") {
      // ParagraphAlignment is "left" | "center" | "right" | "justify" — the core maps
      // "justify" to OOXML's w:jc val="both" itself, so don't pre-translate it here.
      const a = command === "alignLeft" ? "left"
        : command === "alignCenter" ? "center"
          : command === "alignRight" ? "right" : "justify";
      this.history?.checkpoint?.();
      if (setParagraphAlignment(this.doc, targets as any, a as any)) this.rerender();
      return;
    }
    if (command === "bullet" || command === "number") {
      this.history?.checkpoint?.();
      if (setListType(this.doc, targets as any, command as any)) this.rerender();
      return;
    }
    // "link" and "comment" need host input; they are exposed as explicit methods.
  }

  setAlignment(which: "left" | "center" | "right" | "justify"): void {
    this.textCommand(which === "justify" ? "justify"
      : "align" + which.charAt(0).toUpperCase() + which.slice(1));
  }

  setListType(kind: "bullet" | "number"): void { this.textCommand(kind); }

  /** Turns the selection into a hyperlink, or clears it when `url` is empty. */
  setSelectionLink(url: string): boolean {
    const segs = this.segments();
    if (segs.length === 0) return false;
    this.history?.checkpoint?.();
    let ok: boolean;
    if (url && url.length) {
      ok = setLink(this.doc, segs as any, url);
    } else {
      // removeLink works one text element at a time, so clear across the whole
      // selection and report success if any segment carried a link.
      ok = false;
      for (const seg of segs) {
        if (seg.t && removeLink(this.doc, seg.t)) ok = true;
      }
    }
    if (ok) this.rerender();
    return ok;
  }

  /** The selection's plain text (logical order), for a host-owned Copy/Cut. */
  getSelectionText(): string { return this.editor?.selectionText?.() ?? ""; }

  /** Copies the selection to the clipboard; resolves false if nothing/blocked. */
  copySelection(): Promise<boolean> {
    const text = this.getSelectionText();
    if (!text || !navigator.clipboard?.writeText) return Promise.resolve(false);
    return navigator.clipboard.writeText(text).then(() => true, () => false);
  }

  /** Copies then deletes the selection as one undoable edit. */
  cutSelection(): Promise<boolean> {
    const text = this.getSelectionText();
    if (!text || !navigator.clipboard?.writeText) return Promise.resolve(false);
    return navigator.clipboard.writeText(text).then(() => {
      const removed = this.editor?.deleteSelection?.() ?? false;
      if (removed) this.rerender();
      return removed;
    }, () => false);
  }

  /** Pastes clipboard text at the caret; resolves false if blocked/empty. */
  pasteFromClipboard(): Promise<boolean> {
    if (!navigator.clipboard?.readText) return Promise.resolve(false);
    return navigator.clipboard.readText().then((text) => {
      if (!text) return false;
      return this.editor?.insertText?.(text) ?? false;
    }, () => false);
  }

  selectAll(): void { this.editor?.selectAll?.(); }

  undo(): void { if (this.history?.undo?.(this.doc)) this.rerender(); }
  redo(): void { if (this.history?.redo?.(this.doc)) this.rerender(); }

  destroy(): void {
    if (this.selListener) { document.removeEventListener("dxw-selection", this.selListener); this.selListener = null; }
    if (this.objListener) { document.removeEventListener("dxw-object-selection", this.objListener); this.objListener = null; }
    super.destroy();
  }
}

(globalThis as any).docxeditor = {
  DocxViewerController,
  DocxEditorController,
  DocxHeadless,
  blankDocxBytes,
};
