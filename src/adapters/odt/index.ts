// odtedit: a standalone, framework-agnostic, client-side OpenDocument Text (.odt) editor.
//
// An .odt is a zip of OpenDocument XML; the body lives in content.xml. The read half
// (./read) converts it to HTML, the shared engine edits it, and the write half (./write)
// rebuilds the archive on save, preserving every other part byte-for-byte.
import { createRichEditor } from "../../core/editor";
import { unzipAsync } from "../../core/zip";
import { unzipSync } from "fflate";
import type { Adapter, CommentEdits, CommentMarkers, EditorOptions, NewCommentMeta, NewStyle, Note, PageGeometry, RichDoc, RichEditor, SaveLoss } from "../../core/types";
import { zipNames } from "../../core/zip";
import { odtToParts } from "./read";
import { loadOdtEmbeddedFonts } from "./fonts";
import { htmlToOdtAsync } from "./write";
import { odtShapeHooks } from "./shape-hooks";
import { odtChartHooks } from "./chart-hooks";
import { fodtToOdt, isFlatOdtBytes, odtToFodt } from "./flat";

// Public surface (also consumed by the tests).
export { odtToHtml, odtToParts } from "./read";
export { htmlToOdt } from "./write";
export { fodtToOdt, odtToFodt, isFlatOdtBytes } from "./flat";


export type OdtEditorOptions = EditorOptions;
export type OdtEditor = RichEditor;

/** Wrap a .odt byte array as an engine adapter: parse, serialize, capabilities. */
export function createOdtAdapter(bytes: Uint8Array, preunzipped?: Record<string, Uint8Array>): Adapter {
  // A flat .fodt is edited as the equivalent .odt and saved back flat.
  if (!preunzipped && isFlatOdtBytes(bytes)) {
    let inner: Adapter | undefined;
    let failure: unknown;
    try { inner = createOdtAdapter(fodtToOdt(bytes)); } catch (e) { failure = e; }
    const base = inner ?? createOdtAdapter(new Uint8Array());
    return {
      ...base,
      original: bytes.slice(),
      read() {
        if (!inner) throw failure;
        return inner.read();
      },
      async write(...args: Parameters<Adapter["write"]>) {
        return odtToFodt(await inner!.write(...args));
      },
    };
  }
  const original = bytes.slice();
  let unzipped: Record<string, Uint8Array> | undefined;
  return {
    original,
    read(): RichDoc {
      // Let a parse failure propagate: the engine latches the editor read-only so a
      // blank surface can never overwrite the real file on save.
      const files = preunzipped ?? unzipSync(bytes);
      const p = odtToParts(bytes, files);
      const parts = { ...p, body: p.body || "<p><br></p>" };
      // Fonts embedded in the package (Fonts/, via svg:font-face-uri), registered for display.
      let fonts = { css: "", urls: [] as string[] };
      try {
        if (p.fontFaces) fonts = loadOdtEmbeddedFonts(files, p.fontFaces);
      } catch {
        /* no usable embedded fonts */
      }
      return {
        body: parts.body,
        header: parts.header,
        footer: parts.footer,
        headerPath: parts.header ? "header" : undefined,
        footerPath: parts.footer ? "footer" : undefined,
        sectionBands: parts.sectionBands,
        headerEven: parts.headerEven,
        footerEven: parts.footerEven,
        headerFirst: parts.headerFirst,
        footerFirst: parts.footerFirst,
        notes: parts.notes,
        noteFormats: parts.noteFormats,
        comments: parts.comments,
        page: parts.page,
        paragraphStyles: parts.paragraphStyles,
        characterStyles: parts.characterStyles,
        styleDefs: parts.styleDefs,
        styleCss: parts.styleCss,
        noteCss: parts.noteCss,
        fontCss: fonts.css,
        fontUrls: fonts.urls,
        defaultFont: parts.defaultFont,
        defaultFontEastAsia: parts.defaultFontEastAsia,
        defaultSizeHalfPt: parts.defaultSizeHalfPt,
        hyphenate: parts.hyphenate,
        lang: parts.lang,
      };
    },
    write(bodyHtml: string, parts: { path: string; html: string }[], edits: CommentEdits, page?: PageGeometry, newStyles?: NewStyle[], notes?: Note[]): Promise<Uint8Array> {
      return htmlToOdtAsync(bodyHtml, original, { done: edits.done, parts, page, newStyles, notes, edited: edits.edited });
    },
    newCommentMarkers(meta: NewCommentMeta): CommentMarkers {
      const cmark = (): HTMLElement => {
        const s = document.createElement("span");
        s.className = "docx-cmark";
        s.contentEditable = "false";
        return s;
      };
      const ref = document.createElement("span");
      ref.className = "docx-comment-ref";
      ref.contentEditable = "false";
      ref.textContent = "\u{1F4AC}";
      ref.setAttribute("data-comment-id", meta.id);
      ref.setAttribute("data-comment-new", "1");
      ref.setAttribute("data-comment-paraid", meta.paraId);
      ref.setAttribute("data-comment-author", meta.author);
      if (meta.date) ref.setAttribute("data-comment-date", meta.date);
      ref.setAttribute("data-comment-text", meta.text);
      ref.setAttribute("data-comment-meta", meta.date ? `${meta.author} – ${meta.date.slice(0, 10)}` : meta.author);
      return { start: cmark(), end: cmark(), ref };
    },
    shapes: odtShapeHooks(() => (unzipped ??= preunzipped ?? unzipSync(original))),
    charts: odtChartHooks(() => (unzipped ??= preunzipped ?? unzipSync(original))),
    format: "odt",
    // Parts are carried as they were; a signature over the content no longer matches it.
    saveLosses: (): { code: SaveLoss["code"]; detail?: string[] }[] => {
      const sigs = (preunzipped ? Object.keys(preunzipped) : zipNames(original)).filter((n) => /^META-INF\/.*signatures.*\.xml$/.test(n));
      return sigs.length ? [{ code: "signature", detail: sigs }] : [];
    },
    capabilities: {
      shapes: true,
      formFields: ["checkbox", "dropdown", "combo", "text", "date"],
      floatsFromParagraph: true,
      comments: true,
      commentReplies: false,
      commentReactions: false,
      trackChanges: true,
      images: true,
      pictureLook: "full",
      pictureCrop: true,
      tables: true,
      tableProps: true,
      headerFooter: true,
      pageBreak: true, // written as a paragraph split with fo:break-before="page"
      textColor: true,
      fontControls: true,
      alignment: true,
      verticalText: true,
      fields: true,
      equations: true, // embedded formula objects (draw:object -> MathML sub-document)
      equationDisplay: true,
      sections: "leading",
      pageOptions: { starts: ["nextPage", "evenPage", "oddPage"], columnBreak: true, colSep: true, colWidths: true, gutter: false, hfDistance: false, mirror: true, pageColor: true, noteFormat: true },
      pageNumbering: "format", // style:num-format on the page layout; no page-layout start
      lineNumbering: "basic", // document-level text:linenumbering-configuration (no per-section / start)
      pageVAlign: false, // odt has no page-content vertical alignment
      paragraphProps: true,
    },
  };
}

/** Mount a .odt editor in `container`: the odt adapter driving the shared engine. */
export function createOdtEditor(container: HTMLElement, bytes: Uint8Array, options: OdtEditorOptions = {}): OdtEditor {
  return createRichEditor(container, createOdtAdapter(bytes), options);
}

// Same, but inflate the .odt off the main thread first. The DOM-bound parse still runs on the
// main thread once the map is ready.
export async function createOdtEditorAsync(container: HTMLElement, bytes: Uint8Array, options: OdtEditorOptions = {}, preunzipped?: Record<string, Uint8Array>): Promise<OdtEditor> {
  let files = preunzipped;
  if (!files) {
    try {
      files = await unzipAsync(bytes);
    } catch {
      /* not a readable zip; let the sync adapter surface the parse failure (read-only latch) */
    }
  }
  return createRichEditor(container, createOdtAdapter(bytes, files), options);
}
