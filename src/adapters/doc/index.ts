// docedit: a client-side reader + writer for the Word 97-2003 binary format (MS-DOC).
//
// Unlike docx/odt (XML-in-zip, edited in place), a .doc is an OLE compound file whose text
// position and formatting live in separate offset-indexed tables that cross-reference each
// other, so an in-place span edit is impossible. This adapter therefore reads the binary to
// HTML and, on save, regenerates a complete valid .doc from the edited HTML (from-scratch),
// mapping the subset of formatting richdoc's model represents. Round-trip is validated
// against macOS `textutil` (Apple's real Word engine).
import { createRichEditor } from "../../core/editor";
import type {
  Adapter,
  CommentEdits,
  CommentMarkers,
  EditorOptions,
  NewCommentMeta,
  PageGeometry,
  RichDoc,
  RichEditor,
  SaveLoss,
} from "../../core/types";
import { docDop, docToParts } from "./read";
import { htmlToDoc, type DocComment } from "./write";
import { docShapeHooks } from "./shape-hooks";
import { cfbRootEntries, isCfb } from "./cfb";
import { isWord2 } from "./fib";

export { docToHtml, docToParts } from "./read";
export { htmlToDoc } from "./write";
export { isCfb } from "./cfb";
/** A binary Word file: a compound file (Word 6 to 2003), or a Word 1.x / 2.0 file (no compound file). */
export const isWordBinary = (bytes: Uint8Array): boolean => isCfb(bytes) || isWord2(bytes);

export type DocEditorOptions = EditorOptions;
export type DocEditor = RichEditor;

// Reconstruct the comment set to write: start from the original file's comments, add any
// authored in-session (their author/text ride on the ref markers in the body), apply text
// edits, and drop deleted ones. htmlToDoc only emits those whose ref survives in the body.
function rebuildComments(original: Uint8Array, bodyHtml: string, edits: CommentEdits): DocComment[] {
  const byId = new Map<string, DocComment>();
  for (const c of docToParts(original).comments ?? []) byId.set(c.id, { id: c.id, author: c.author, text: c.text, date: c.date || undefined });
  const dom = new DOMParser().parseFromString(`<body>${bodyHtml}</body>`, "text/html");
  for (const ref of Array.from(dom.querySelectorAll(".docx-comment-ref[data-comment-new]"))) {
    const id = ref.getAttribute("data-comment-id") || "";
    if (id) byId.set(id, { id, author: ref.getAttribute("data-comment-author") || "Author", text: ref.getAttribute("data-comment-text") || "", date: ref.getAttribute("data-comment-date") || undefined });
  }
  for (const e of edits.edited) { const c = byId.get(e.id); if (c) c.text = e.text; }
  for (const id of edits.deletedComments) byId.delete(id);
  return [...byId.values()];
}

// Root entries the writer carries (or that only describe the file); anything else is dropped.
const DOC_KEPT = new Set(["WordDocument", "1Table", "0Table", "Data", "ObjectPool", "\x05SummaryInformation", "\x05DocumentSummaryInformation", "\x01CompObj", "\x01Ole", "\x03ObjInfo"]);

/** What the .doc writer drops from `bytes`: it regenerates the file from the editor's model. */
export function docSaveLosses(bytes: Uint8Array): { code: SaveLoss["code"]; detail?: string[] }[] {
  if (!isCfb(bytes)) return [];
  let names: string[];
  try { names = cfbRootEntries(bytes).map((e) => e.name).filter((n) => !DOC_KEPT.has(n)); } catch { return []; }
  const out: { code: SaveLoss["code"]; detail?: string[] }[] = [];
  const take = (code: SaveLoss["code"], test: (n: string) => boolean): void => {
    const hit = names.filter(test);
    if (hit.length) { out.push({ code, detail: hit }); names = names.filter((n) => !hit.includes(n)); }
  };
  take("macros", (n) => n === "Macros" || n === "_VBA_PROJECT_CUR" || n === "VBA");
  take("signature", (n) => /^(_signatures|_xmlsignatures|\x05DigitalSignature|\x05?MsoDigitalSignature)/i.test(n));
  take("customData", (n) => n === "MsoDataStore");
  // Printable names only (control-prefixed property sets are metadata).
  const rest = names.filter((n) => !/^[\x00-\x1f]/.test(n));
  if (rest.length) out.push({ code: "storage", detail: rest });
  return out;
}

/** Wrap a .doc byte array as an engine adapter: parse, serialize, capabilities. */
export function createDocAdapter(bytes: Uint8Array): Adapter {
  const original = bytes.slice();
  let sourcePage: PageGeometry | undefined;
  return {
    original,
    read(): RichDoc {
      const parts = docToParts(bytes);
      const x = parts.hfExtra;
      // First-page and even-page stories, shown when the section / document asks for them.
      const facing = ((docDop(bytes)?.[0] ?? 0) & 1) === 1;
      sourcePage = parts.page ? { ...parts.page, titlePage: x?.titlePage || undefined, evenOdd: facing || undefined } : parts.page;
      const story = (html: string | undefined, path: string) => (html ? { html, path } : undefined);
      return {
        body: parts.body || "<p><br></p>",
        header: parts.header ?? "",
        footer: parts.footer ?? "",
        headerPath: parts.header ? "header" : undefined,
        footerPath: parts.footer ? "footer" : undefined,
        headerFirst: story(x?.firstHeader, "header:first"),
        footerFirst: story(x?.firstFooter, "footer:first"),
        headerEven: story(x?.evenHeader, "header:even"),
        footerEven: story(x?.evenFooter, "footer:even"),
        comments: parts.comments ?? [],
        page: sourcePage,
        notes: parts.notes,
        noteFormats: parts.noteFormats,
        sectionBands: parts.sectionBands,
        paragraphStyles: parts.paragraphStyles,
        styleDefs: parts.styleDefs,
        styleCss: parts.styleCss,
      };
    },
    // The .doc writer regenerates the whole file from the edited body HTML plus the footnote /
    // endnote bodies, comments and the header/footer. Comments are rebuilt from the original
    // file, overlaid with any in-session additions (data on the ref markers) and text edits.
    write(bodyHtml: string, editedParts, edits: CommentEdits, page, _styles, notes): Uint8Array {
      const comments = rebuildComments(original, bodyHtml, edits);
      const partBy = (path: string) => editedParts.find((p) => p.path === path)?.html;
      // First-page and even-page stories: as edited, else as read; dropped when switched off.
      // The engine passes a geometry only once the user changed it; keep the file's own otherwise.
      const geom = page ?? sourcePage ?? docToParts(original).page;
      const x = docToParts(original).hfExtra ?? {};
      const first = !!geom?.titlePage, even = !!geom?.evenOdd;
      const pick = (path: string, orig: string | undefined, on: boolean) => (on ? partBy(path) ?? orig : undefined);
      const hf = {
        header: partBy("header"), footer: partBy("footer"), titlePage: first,
        firstHeader: pick("header:first", x.firstHeader, first), firstFooter: pick("footer:first", x.firstFooter, first),
        evenHeader: pick("header:even", x.evenHeader, even), evenFooter: pick("footer:even", x.evenFooter, even),
        bands: Object.fromEntries(editedParts.filter((p) => /^(header|footer)@\d+$/.test(p.path)).map((p) => [p.path, p.html])),
      };
      return htmlToDoc(bodyHtml, geom, notes, comments, hf, { source: original, facingPages: even });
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
      ref.setAttribute("data-comment-author", meta.author);
      ref.setAttribute("data-comment-text", meta.text);
      if (meta.date) ref.setAttribute("data-comment-date", meta.date);
      return { start: cmark(), end: cmark(), ref };
    },
    shapes: docShapeHooks,
    format: "doc",
    saveLosses: () => docSaveLosses(original),
    capabilities: {
      shapes: true,
      formFields: ["checkbox", "dropdown", "text", "date"],
      comments: true,
      commentReplies: false,
      commentReactions: false,
      trackChanges: true,
      images: true,
      pictureLook: "floating",
      pictureCrop: true,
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
      pageOptions: { starts: ["nextPage", "continuous", "evenPage", "oddPage"], columnBreak: true, colSep: true, colWidths: true, gutter: true, hfDistance: true, mirror: true, pageColor: false, noteFormat: true },
      pageNumbering: false,
      lineNumbering: false,
      pageVAlign: false,
    },
  };
}

/** Mount a .doc editor in `container`: the doc adapter driving the shared engine. */
export function createDocEditor(container: HTMLElement, bytes: Uint8Array, options: DocEditorOptions = {}): DocEditor {
  return createRichEditor(container, createDocAdapter(bytes), options);
}

// Async form for a uniform host mount path. A .doc is an OLE compound file, not a zip, so
// there is no inflate to offload; the CFB + record parse is inherently main-thread.
export function createDocEditorAsync(container: HTMLElement, bytes: Uint8Array, options: DocEditorOptions = {}): Promise<DocEditor> {
  return Promise.resolve(createDocEditor(container, bytes, options));
}
