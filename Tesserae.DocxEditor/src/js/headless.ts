/**
 * Headless (no-DOM) document API over the WordInWeb core.
 *
 * Backs the C# `DocxDocument` wrapper. Everything here works without a live
 * editor or a rendered DOM: it walks the parsed WordInWeb model directly for
 * text/counts, uses the core `replaceAll` for `{variable}` substitution, and
 * `layoutDocument` (auto-selecting an approximate measurer under Node/SSR, a
 * canvas measurer in the browser) for a page count.
 */
import { zipSync, strToU8 } from "fflate";
import {
  DocxDocument,
  layoutDocument,
  createMeasurer,
  replaceAll,
} from "../../../packages/wordinweb-core/src/index";

function xmlEscape(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/** A minimal, valid blank .docx (one empty paragraph, Letter page). */
export function blankDocxBytes(): Uint8Array {
  return docxBytes("");
}

/** Build a minimal, valid .docx whose single paragraph holds `text` (may be empty). */
export function docxBytes(text: string): Uint8Array {
  const body = text && text.length
    ? `<w:p><w:r><w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r></w:p>`
    : `<w:p><w:r><w:t xml:space="preserve"></w:t></w:r></w:p>`;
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
      body +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>` +
      `</w:body></w:document>`),
  };
  return zipSync(files);
}

function runText(run: any): string {
  let s = "";
  for (const c of run.content || []) {
    switch (c.kind) {
      case "text": s += c.text; break;
      case "tab": s += "\t"; break;
      case "break": s += "\n"; break;
      case "field": s += c.cachedResult || ""; break;
      default: break;
    }
  }
  return s;
}

function paragraphText(p: any): string {
  if (p.revisionHidden) return "";
  let s = "";
  for (const child of p.children || []) {
    if (child.type === "run") s += runText(child);
    else if (child.type === "hyperlink") for (const r of child.runs || []) s += runText(r);
  }
  return s;
}

function blocksText(blocks: any[], out: string[]): void {
  for (const b of blocks || []) {
    if (b.type === "paragraph") {
      out.push(paragraphText(b));
    } else if (b.type === "table") {
      for (const row of b.rows || [])
        for (const cell of row.cells || [])
          blocksText(cell.blocks, out);
    }
  }
}

function countBlocks(blocks: any[], acc: { paras: number; tables: number }): void {
  for (const b of blocks || []) {
    if (b.type === "paragraph") { if (!b.revisionHidden) acc.paras++; }
    else if (b.type === "table") {
      acc.tables++;
      for (const row of b.rows || [])
        for (const cell of row.cells || [])
          countBlocks(cell.blocks, acc);
    }
  }
}

/**
 * A headless DOCX document. Immutable-friendly: editing methods mutate the
 * underlying model in place (so callers can chain), matching the C# surface.
 */
export class DocxHeadless {
  private doc: any;
  private pendingVars: Record<string, string> = {};

  private constructor(doc: any) { this.doc = doc; }

  /** Underlying WordInWeb `DocxDocument` model (escape hatch). */
  get document(): any { return this.doc; }

  // ── Construction ────────────────────────────────────────────────────────

  static newDocument(text?: string): DocxHeadless {
    return new DocxHeadless(DocxDocument.load(docxBytes(text || "")));
  }

  static fromBuffer(data: ArrayBuffer | Uint8Array): DocxHeadless {
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    return new DocxHeadless(DocxDocument.load(bytes));
  }

  // ── Reading ───────────────────────────────────────────────────────────────

  getText(): string {
    const out: string[] = [];
    for (const s of this.doc.sections || []) blocksText(s.blocks, out);
    return out.join("\n");
  }

  getWordCount(): number {
    const words = this.getText().split(/\s+/).filter(Boolean);
    return words.length;
  }

  getCharacterCount(includeSpaces = true): number {
    const t = this.getText();
    return includeSpaces ? t.length : t.replace(/\s/g, "").length;
  }

  getParagraphCount(): number {
    const acc = { paras: 0, tables: 0 };
    for (const s of this.doc.sections || []) countBlocks(s.blocks, acc);
    return acc.paras;
  }

  getTableCount(): number {
    const acc = { paras: 0, tables: 0 };
    for (const s of this.doc.sections || []) countBlocks(s.blocks, acc);
    return acc.tables;
  }

  /** Page count via the layout engine (approximate under Node, canvas-accurate in browser). */
  getPageCount(): number {
    const result: any = layoutDocument(this.doc, { measurer: createMeasurer() } as any);
    return result.totalPages ?? (result.pages ? result.pages.length : 0);
  }

  /** Distinct `{name}`-style template variable names found in the text. */
  getVariables(): string[] {
    const found = new Set<string>();
    const re = /\{([^{}]+)\}/g;
    const text = this.getText();
    let m: RegExpExecArray | null;
    while ((m = re.exec(text)) !== null) found.add(m[1]);
    return Array.from(found);
  }

  // ── Editing ─────────────────────────────────────────────────────────────

  /** Replace every occurrence of `find` with `replacement`; returns the count. */
  replaceText(find: string, replacement: string, matchCase = true): number {
    return replaceAll(this.doc, find, replacement, { matchCase } as any);
  }

  /** Queue a `{name}` → value substitution (applied by applyVariables). */
  setVariable(name: string, value: string): void {
    this.pendingVars[name] = value;
  }

  /** Apply queued + supplied `{name}` substitutions in place. */
  applyVariables(variables?: Record<string, string>): void {
    const all = { ...this.pendingVars, ...(variables || {}) };
    for (const k of Object.keys(all)) {
      replaceAll(this.doc, `{${k}}`, all[k], { matchCase: true } as any);
    }
    this.pendingVars = {};
  }

  // ── Export ────────────────────────────────────────────────────────────────

  saveBytes(): Uint8Array { return this.doc.save(); }

  saveBlob(): Blob {
    return new Blob([this.doc.save()], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
  }
}
