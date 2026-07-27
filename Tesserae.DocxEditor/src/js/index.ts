/**
 * Tesserae.DocxEditor — the JS bundle entry (window.docxeditor).
 *
 * A framework-agnostic, vanilla controller over the WordInWeb core
 * (@wordinweb/core, MIT) — a Word-parity DOCX layout/render/edit engine.
 * There is NO JavaScript UI framework here (no React/Vue): this controller
 * drives the core directly (DocxDocument -> layoutDocument -> renderToDom +
 * DocxEditor) so the C#/Tesserae wrapper can host a page-exact, paginating
 * DOCX viewer/editor.
 *
 * Bundled (esbuild) into a single self-contained browser-global IIFE:
 *   assets/js/docx-editor.js  ->  window.docxeditor
 * No runtime external dependencies, no network, no WASM, no JS UI framework.
 */
import { zipSync, strToU8 } from "fflate";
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
} from "../../../packages/wordinweb-core/src/index";
import { DocxHeadless, docxBytes } from "./headless";

export interface DocxEditorOptions {
  readOnly?: boolean;
  zoom?: number;
  onChange?: () => void;
  onStateChange?: () => void;
}

/** A minimal, valid blank .docx (one empty paragraph, Letter page). */
export function blankDocxBytes(): Uint8Array {
  const files: Record<string, Uint8Array> = {
    "[Content_Types].xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `</Types>`),
    "_rels/.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
      `</Relationships>`),
    "word/document.xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>` +
      `<w:p><w:r><w:t xml:space="preserve"></w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>` +
      `</w:body></w:document>`),
  };
  return zipSync(files);
}

/**
 * The vanilla, framework-free controller that the Tesserae `DocxEditor`
 * component drives. It owns a WordInWeb model + layout + render handle and,
 * when editable, a `DocxEditor` interaction layer.
 */
export class DocxEditorController {
  private host: HTMLElement;
  private container: HTMLElement;
  private opts: DocxEditorOptions;
  private doc: any = null;
  private layout: any = null;
  private handle: any = null;
  private editor: any = null;
  private history: any = null;
  private measurer: any = createMeasurer();
  private zoom: number;
  private editable: boolean;

  public onChange: (() => void) | null = null;
  public onStateChange: (() => void) | null = null;
  private selListener: (() => void) | null = null;

  constructor(host: HTMLElement, options: DocxEditorOptions = {}) {
    this.host = host;
    this.opts = options || {};
    this.zoom = this.opts.zoom ?? 1;
    this.editable = !this.opts.readOnly;
    this.onChange = this.opts.onChange ?? null;
    this.onStateChange = this.opts.onStateChange ?? null;

    this.container = document.createElement("div");
    this.container.className = "docx-surface";
    this.container.style.cssText = "width:100%;height:100%;overflow:auto;background:#f3f3f3;";
    this.host.appendChild(this.container);

    // The core editor dispatches "dxw-selection" on the document whenever the
    // caret/selection changes; reflect that into onStateChange so the host
    // toolbar can update active-state (bold/italic/underline).
    this.selListener = () => this.onStateChange?.();
    document.addEventListener("dxw-selection", this.selListener);
  }

  /** Re-layout + re-paint after a model change; returns the page count. */
  private rerender(dirtyBlock?: any, _scope?: string, dirtySource?: any): number {
    const { scrollTop, scrollLeft } = this.container;
    this.layout = layoutDocument(this.doc, {
      measurer: this.measurer,
      prev: this.layout ?? undefined,
      dirtyHint: dirtyBlock,
      dirtySource,
    } as any);
    const prev = this.handle;
    this.handle = renderToDom(this.doc, this.layout, this.container, {
      zoom: this.zoom,
      interactive: this.editable,
      virtualize: true,
    } as any, prev);
    this.container.scrollTop = scrollTop;
    this.container.scrollLeft = scrollLeft;
    this.editor?.afterRender?.();
    this.onChange?.();
    this.onStateChange?.();
    return this.layout.pages.length;
  }

  private mountEditor(): void {
    if (!this.editable) return;
    this.history = new EditHistory(this.doc);
    const self = this;
    const config: any = {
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
    };
    this.editor = new DocxEditor(config);
    this.editor.attach?.();
  }

  // ── Public API (mirrors the Tesserae wrapper's method surface) ──────────────

  /** Load a .docx (ArrayBuffer/Uint8Array) and render it. */
  loadBuffer(data: ArrayBuffer | Uint8Array): Promise<void> {
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    this.teardownEditor();
    this.doc = DocxDocument.load(bytes);
    this.layout = null;
    this.rerender();
    this.mountEditor();
    return Promise.resolve();
  }

  /** Start a fresh document, optionally seeded with a single line of text. */
  newDocument(text?: string): void {
    this.teardownEditor();
    this.doc = DocxDocument.load(text && text.length ? docxBytes(text) : blankDocxBytes());
    this.layout = null;
    this.rerender();
    this.mountEditor();
  }

  /** Serialize the current document back to .docx bytes. */
  saveBytes(): Uint8Array {
    return this.doc ? this.doc.save() : new Uint8Array();
  }

  /** Serialize to a Blob for download. */
  saveBlob(): Promise<Blob> {
    const bytes = this.saveBytes();
    return Promise.resolve(new Blob([bytes], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }));
  }

  /** Current selection's run format (bold/italic/underline/…), or null. */
  getSelectionFormat(): any {
    if (!this.editor) return null;
    const segs = this.editor.getSelectionSegments?.() ?? [];
    if (segs.length === 0) return null;
    return summarizeSelection(segs);
  }
  isBold(): boolean { return this.getSelectionFormat()?.bold === true; }
  isItalic(): boolean { return this.getSelectionFormat()?.italic === true; }
  isUnderline(): boolean { return this.getSelectionFormat()?.underline === true; }

  getPageCount(): number { return this.layout ? this.layout.pages.length : 0; }
  getText(): string { return this.container ? (this.container.innerText || "") : ""; }
  getWordCount(): number {
    const t = this.getText().trim();
    return t.length === 0 ? 0 : t.split(/\s+/).length;
  }

  setReadOnly(readOnly: boolean): void {
    this.editable = !readOnly;
    if (readOnly) this.teardownEditor();
    this.rerender();
    if (this.editable && !this.editor) this.mountEditor();
  }

  setZoom(zoom: number): void { this.zoom = zoom; this.rerender(); }

  /** Toolbar mark toggle (bold/italic/underline), reusing the shortcut path. */
  applyMark(kind: "bold" | "italic" | "underline"): void {
    if (!this.editor) return;
    const segs = this.editor.getSelectionSegments?.() ?? [];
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

  /** Apply a paragraph style (e.g. "Heading1", or null for Normal). */
  applyStyle(styleId: string | null): void {
    if (!this.editor) return;
    const caret = this.editor.getCaretTarget?.();
    const segs = this.editor.getSelectionSegments?.() ?? [];
    const targets = segs.length > 0 ? segs.map((s: any) => s.t).filter(Boolean) : caret ? [caret.t] : [];
    if (targets.length === 0) return;
    this.history?.checkpoint?.();
    if (setParagraphStyle(this.doc, targets as any, styleId)) this.rerender();
  }

  /** Text/paragraph commands: alignment + lists. */
  textCommand(command: string): void {
    if (!this.editor) return;
    const caret = this.editor.getCaretTarget?.();
    const segs = this.editor.getSelectionSegments?.() ?? [];
    const targets = segs.length > 0 ? segs.map((s: any) => s.t).filter(Boolean) : caret ? [caret.t] : [];
    if (targets.length === 0) return;
    this.history?.checkpoint?.();
    if (command === "alignLeft" || command === "alignCenter" || command === "alignRight" || command === "justify") {
      const a = command === "alignLeft" ? "left" : command === "alignCenter" ? "center" : command === "alignRight" ? "right" : "both";
      if (setParagraphAlignment(this.doc, targets as any, a as any)) this.rerender();
    }
  }

  setAlignment(which: "left" | "center" | "right" | "justify"): void {
    this.textCommand(which === "justify" ? "justify" : "align" + which.charAt(0).toUpperCase() + which.slice(1));
  }

  undo(): void { if (this.history?.undo?.(this.doc)) this.rerender(); }
  redo(): void { if (this.history?.redo?.(this.doc)) this.rerender(); }

  private teardownEditor(): void {
    try { this.editor?.detach?.(); } catch { /* noop */ }
    this.editor = null;
  }

  destroy(): void {
    if (this.selListener) { document.removeEventListener("dxw-selection", this.selListener); this.selListener = null; }
    this.teardownEditor();
    try { this.handle?._stopVirtualizer?.(); } catch { /* noop */ }
    if (this.container && this.container.parentNode) this.container.parentNode.removeChild(this.container);
    this.doc = this.layout = this.handle = null;
  }
}

(globalThis as any).docxeditor = {
  DocxEditorController,
  DocxHeadless,
  blankDocxBytes,
};
