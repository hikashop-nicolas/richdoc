// docxedit: a standalone, framework-agnostic, client-side Office Open XML (.docx) editor.
//
// A .docx is a zip of OOXML; the document body lives in word/document.xml. The read half
// (./read) converts that body to HTML, the shared engine edits it in a contenteditable
// surface, and the write half (./write) rebuilds the archive from the edited HTML on save,
// preserving every other part (styles, headers/footers, images, numbering) byte-for-byte.
import { unzipSync } from "fflate";
import { unzipAsync } from "../../core/zip";
import { createRichEditor } from "../../core/editor";
import type { Adapter, CommentEdits, DocDefaultsEdit, EditorOptions, NewCommentMeta, NewStyle, Note, PageGeometry, RichDoc, RichEditor, SaveLoss } from "../../core/types";
import { zipNames } from "../../core/zip";
import "./docxedit.css";
import { W } from "./shared";
import { docxToParts, loadEmbeddedFonts } from "./read";
import { readAutoHyphenation, readDocDefaults, readThemeColors } from "./fonts";
import { chartHooks } from "./charts";
import { docxShapeHooks } from "./shape-hooks";
import type { DocDefaults } from "./fonts";
import type { DocxParts } from "./read";
import { htmlToDocxAsync } from "./write";

// Public surface (also consumed by the tests).
export { docxToHtml, docxToParts, deobfuscateFont } from "./read";
export { htmlToDocx } from "./write";
export type { ReactionEdit, ReplyEdit } from "./write";
export type { CommentReaction, CommentEntry, CommentThread } from "../../core/types";

// ---------------------------------------------------------------------------
// docx adapter over the shared engine
// ---------------------------------------------------------------------------

export type DocxEditorOptions = EditorOptions;
export type DocxEditor = RichEditor;

/** Build the OOXML comment markers (range start/end + reference run) for a new comment. */
function docxCommentMarkers(meta: NewCommentMeta): { start: HTMLElement; end: HTMLElement; ref: HTMLElement } {
  const { id, author, date, text, paraId } = meta;
  const ns = `xmlns:w="${W}"`;
  const markerSpan = (xml: string): HTMLElement => {
    const s = document.createElement("span");
    s.className = "docx-cmark";
    s.contentEditable = "false";
    s.setAttribute("data-comment-id", id);
    s.setAttribute("data-docx-xml", xml);
    return s;
  };
  const start = markerSpan(`<w:commentRangeStart ${ns} w:id="${id}"/>`);
  const end = markerSpan(`<w:commentRangeEnd ${ns} w:id="${id}"/>`);
  const ref = document.createElement("span");
  ref.className = "docx-comment-ref";
  ref.contentEditable = "false";
  ref.textContent = "\u{1F4AC}";
  ref.setAttribute("data-comment-id", id);
  ref.setAttribute("data-comment-new", "1");
  ref.setAttribute("data-comment-paraid", paraId);
  ref.setAttribute("data-comment-author", author);
  if (date) ref.setAttribute("data-comment-date", date);
  ref.setAttribute("data-comment-text", text);
  ref.setAttribute("data-comment-meta", date ? `${author} – ${date.slice(0, 10)}` : author);
  ref.setAttribute(
    "data-docx-xml",
    `<w:r ${ns}><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`,
  );
  return { start, end, ref };
}

/** Wrap a .docx byte array as an engine adapter: parse, serialize, comment markers, capabilities. */
export function createDocxAdapter(bytes: Uint8Array, preunzipped?: Record<string, Uint8Array>): Adapter {
  const original = bytes.slice();
  let themeColors: Record<string, string> | undefined;
  return {
    original,
    read(): RichDoc {
      // Let a parse failure propagate: the engine latches the editor read-only so a
      // blank surface can never overwrite the real file on save.
      const parts: DocxParts = docxToParts(bytes, preunzipped);
      let fontCss = "";
      let fontUrls: string[] = [];
      let defs: DocDefaults = {};
      let hyphenate = false;
      try {
        const fileMap = preunzipped ?? unzipSync(bytes);
        const ff = loadEmbeddedFonts(fileMap);
        fontCss = ff.css;
        fontUrls = ff.urls;
        defs = readDocDefaults(fileMap);
        hyphenate = readAutoHyphenation(fileMap);
      } catch {
        /* no embedded fonts */
      }
      return { ...parts, fontCss, fontUrls, defaultFont: defs.font, defaultFontEastAsia: defs.eastAsia, defaultSizeHalfPt: defs.sizeHalfPt, hyphenate, lang: defs.lang };
    },
    write(bodyHtml: string, editedParts: { path: string; html: string }[], edits: CommentEdits, page?: PageGeometry, newStyles?: NewStyle[], notes?: Note[], docDefaults?: DocDefaultsEdit): Promise<Uint8Array> {
      return htmlToDocxAsync(bodyHtml, original, editedParts, { ...edits, pageGeometry: page, newStyles, notes, docDefaults });
    },
    newCommentMarkers: docxCommentMarkers,
    charts: chartHooks(() => {
      if (!themeColors) try { themeColors = readThemeColors(preunzipped ?? unzipSync(original)); } catch { themeColors = {}; }
      return themeColors;
    }),
    shapes: docxShapeHooks,
    format: "docx",
    // Every part is carried as it was, so only a signature (over the changed parts) is lost.
    saveLosses: (): { code: SaveLoss["code"]; detail?: string[] }[] => {
      const sigs = (preunzipped ? Object.keys(preunzipped) : zipNames(original)).filter((n) => n.startsWith("_xmlsignatures/"));
      return sigs.length ? [{ code: "signature", detail: sigs }] : [];
    },
    capabilities: {
      comments: true,
      commentReplies: true,
      commentReactions: true,
      trackChanges: true,
      images: true,
      pictureLook: "full",
      pictureCrop: true,
      shapes: true,
      formFields: ["checkbox", "dropdown", "combo", "text", "date"],
      tables: true,
      tableProps: true,
      headerFooter: true,
      pageBreak: true,
      textColor: true,
      fontControls: true,
      alignment: true,
      verticalText: true,
      fields: true,
      equations: true,
      equationDisplay: true,
      sections: "trailing",
      pageOptions: { starts: ["nextPage", "continuous", "evenPage", "oddPage"], columnBreak: true, colSep: true, colWidths: true, gutter: true, hfDistance: true, mirror: true, pageColor: true, noteFormat: true },
      pageNumbering: "full",
      lineNumbering: "full",
      pageVAlign: true,
      paragraphProps: true,
    },
  };
}

/** Mount a .docx editor in `container`: the docx adapter driving the shared engine. */
export function createDocxEditor(container: HTMLElement, bytes: Uint8Array, options: DocxEditorOptions = {}): DocxEditor {
  return createRichEditor(container, createDocxAdapter(bytes), options);
}

// Same, but inflate the .docx off the main thread first (single inflate, reused for parse and
// embedded fonts). The DOM-bound parse still runs on the main thread once the map is ready.
export async function createDocxEditorAsync(container: HTMLElement, bytes: Uint8Array, options: DocxEditorOptions = {}, preunzipped?: Record<string, Uint8Array>): Promise<DocxEditor> {
  let files = preunzipped;
  if (!files) {
    try {
      files = await unzipAsync(bytes);
    } catch {
      /* not a readable zip; let the sync adapter surface the parse failure (read-only latch) */
    }
  }
  return createRichEditor(container, createDocxAdapter(bytes, files), options);
}
