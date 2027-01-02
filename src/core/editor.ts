// Shared rich-document editor engine. Renders the editable surface, toolbar, comments
// panel, track changes, image/page chrome and passthrough; the format-specific parse,
// serialize and comment markers come from an Adapter (see core/types.ts). docx is the
// reference adapter; odt reuses this same engine.

import { t, getLocale } from "./i18n";
import { numFmtOf } from "./fieldfmt";
import { formatPageNumber, firstFontFamily, fontSizeToHalfPt } from "./util";
import { defaultPageGeometry, paginate } from "./page";
import { SPLITCOL_ATTR, TSPLIT_ATTR, applyTableLock, createSplitter, readTableLock, removeInnerSpacers } from "./page-split";
import type { Adapter, BlockChanges, BlockPosition, DocExtra, EditorOptions, ReadProblem, RichEditor, RichDoc, SecGeom, SectionStart, Note, UndoHandler } from "./types";
import { classifyReadFailure } from "./inspect";
import { closeTopmost, plainText, setupReadOnly, wordLosses } from "./feature/host-api";
import { setupComments } from "./feature/comments";
import { setupImages } from "./feature/images";
import { setupImageLayout } from "./feature/image-layout";
import { markShapeDirty, setupShapeEdit } from "./feature/shape-edit";
import { setupChartEdit } from "./feature/chart-edit";
import { setupFormFields } from "./feature/form-fields";
import { setupFieldBar } from "./feature/field-bar";
import { setupNoteBar } from "./feature/note-bar";
import { foldZoom } from "./feature/zoom-fold";
import { setupPageView } from "./feature/page-view";
import { setupToolbar } from "./feature/toolbar";
import { setupTableEdit } from "./feature/table-edit";
import { setupOutline } from "./feature/outline";
import { setupFindReplace } from "./feature/find-replace";
import { setupAssist } from "./feature/assist";
import { setupFields, tocEntries } from "./feature/fields";
import { setupHFBar } from "./feature/hf-bar";
import { setupHistory } from "./feature/history";
import { setupPaste } from "./feature/paste";
import { BID, assignBlockIds, blockSnapshot, changedBlocks, stripBlockIds, topLevelBlocks } from "./feature/block-ids";
import { setupPeerCarets, type PeerCaret } from "./feature/peer-carets";
import "../adapters/docx/docxedit.css";

// --- Table pagination across page boundaries ---------------------------------------------
// The paginator fills whole blocks and never slices one, so a table taller than a page would
// otherwise render continuously across the page-card boundary (a row cut in half by the page
// edge). To avoid that, a too-tall table is split at row boundaries into sibling <table>
// fragments (each at most one content page), which the block-level paginator then places
// cleanly. Fragments of one original table share a data-rdoc-tsplit group id; they are merged
// back before every measurement and before saving so the model always sees one whole table.
function tableRowContainer(t: HTMLTableElement): HTMLElement {
  return (t.tBodies[0] as HTMLElement | undefined) ?? t;
}
const TOC_SEL = ".docx-field-toc";
// The row container and per-row list differ between a table (rows in the tbody) and a TOC field
// (its entry rows are direct children); everything else about splitting is shared.
function isTocField(el: Element): el is HTMLElement { return el.classList.contains("docx-field-toc"); }
function splitRowContainer(el: HTMLElement): HTMLElement { return el.tagName === "TABLE" ? tableRowContainer(el as HTMLTableElement) : el; }

function mergeSplitTables(root: HTMLElement): void {
  const groups = new Map<string, HTMLElement[]>();
  for (const t of Array.from(root.querySelectorAll<HTMLElement>(`table[${TSPLIT_ATTR}], ${TOC_SEL}[${TSPLIT_ATTR}]`))) {
    const gid = t.getAttribute(TSPLIT_ATTR)!;
    const arr = groups.get(gid) ?? [];
    arr.push(t);
    groups.set(gid, arr);
  }
  for (const frags of groups.values()) {
    const dst = splitRowContainer(frags[0]!);
    for (let k = 1; k < frags.length; k++) {
      const src = splitRowContainer(frags[k]!);
      while (src.firstChild) dst.appendChild(src.firstChild); // appendChild keeps the caret's node connected
      frags[k]!.remove();
    }
    const main = frags[0]!;
    main.removeAttribute(TSPLIT_ATTR);
    // Undo the fixed-column lock a table split added so the merged table auto-sizes again.
    main.querySelector(`:scope > colgroup[${SPLITCOL_ATTR}]`)?.remove();
    if (main.tagName === "TABLE") { main.style.tableLayout = ""; if (main.dataset.rdocSplitw !== undefined) { main.style.width = main.dataset.rdocSplitw; delete main.dataset.rdocSplitw; } }
  }
}
// Split each too-tall direct child of `parent` (a table, at row boundaries, or a TOC field, at its
// entry rows) into sibling fragments no taller than `contentHeight`. Rows are moved (not cloned) so
// a caret inside one is preserved. `firstBudget` optionally gives a block's first fragment less room
// than a full page, so it fills the space left where the block starts before continuing overleaf.
//
// An auto-layout table re-flows (rows grow) once its widest row moves to another fragment, which
// would make the fragments overflow the page they were split to fit. To keep row heights stable we
// first lock the table to its rendered column widths (table-layout: fixed + a colgroup); the lock
// is a view-only artefact that mergeSplitTables removes.
function splitTallTables(parent: HTMLElement, contentHeight: number, firstBudget?: Map<HTMLElement, number>): void {
  const EPS = 2;
  const MIN_FRAG = 40; // don't bother filling a sliver at the page foot; start clean instead
  // Reads and writes are batched in phases: interleaving them forced a full-document layout per
  // row, which made long documents with big tables take minutes to open.
  type Job = { t: HTMLElement; isTable: boolean; rows: HTMLElement[]; lock?: ReturnType<typeof readTableLock>; heights?: number[] };
  const jobs: Job[] = [];
  for (const el of Array.from(parent.children)) {
    const isTable = el.tagName === "TABLE";
    if (!isTable && !isTocField(el)) continue;
    const t = el as HTMLElement;
    if (t.offsetHeight <= contentHeight + EPS) continue;
    const rc = splitRowContainer(t);
    const rows = (isTable ? Array.from(rc.children) : Array.from(rc.querySelectorAll<HTMLElement>(":scope > .docx-field-toc-row, :scope > .docx-field-toc-title, :scope > .docx-field-toc-empty"))) as HTMLElement[];
    if (rows.length < 2) continue; // a single indivisible row cannot be split further
    jobs.push({ t, isTable, rows, lock: isTable ? readTableLock(t as HTMLTableElement, rows) : undefined });
  }
  for (const j of jobs) if (j.lock) applyTableLock(j.t as HTMLTableElement, j.lock);
  for (const j of jobs) j.heights = j.rows.map((r) => r.offsetHeight); // one layout for all locked tables
  for (const { t, isTable, rows, heights } of jobs) {
    const rc = splitRowContainer(t);
    const gid = "ts" + Math.random().toString(36).slice(2, 9);
    t.setAttribute(TSPLIT_ATTR, gid);
    const hasTbody = isTable && !!(t as HTMLTableElement).tBodies[0];
    const first = firstBudget?.get(t);
    let limit = first != null && first >= MIN_FRAG ? first : contentHeight;
    let curRc = rc;
    let curBlock: HTMLElement = t;
    let acc = 0;
    rows.forEach((row, ri) => {
      const rh = heights![ri]!;
      if (acc > 0 && acc + rh > limit - EPS) {
        const frag = t.cloneNode(false) as HTMLElement; // shell only (attrs + style)
        frag.setAttribute(TSPLIT_ATTR, gid);
        let fragRc: HTMLElement = frag;
        if (isTable) {
          const cg = t.querySelector(`:scope > colgroup[${SPLITCOL_ATTR}]`);
          if (cg) frag.appendChild(cg.cloneNode(true)); // keep the fixed column widths on the fragment
          if (hasTbody) { const tb = document.createElement("tbody"); frag.appendChild(tb); fragRc = tb; }
        }
        curBlock.after(frag);
        curBlock = frag;
        curRc = fragRc;
        acc = 0;
        limit = contentHeight; // fragments after the first get a whole page
      }
      if (row.parentNode !== curRc) curRc.appendChild(row);
      acc += rh;
    });
  }
}
// Greedy fill of page boxes: each box takes as many blocks as fit (`full(box)` says it overflowed;
// a lone oversized block stays). The fitting count is searched (gallop from the previous box's
// count, then bisect), so a box costs a few layouts instead of one per block. A block for which
// `breakBefore(i)` holds starts a new box unless the box is empty. Blocks never leave the document
// (they wait in a holder inside `parent`), so a caret in one survives.
function fillBoxes(parent: HTMLElement, blocks: HTMLElement[], newBox: (index: number) => HTMLElement, full: (box: HTMLElement) => boolean, finalize: (box: HTMLElement) => void, breakBefore?: (i: number) => boolean): HTMLElement[] {
  const boxes: HTMLElement[] = [];
  // Waiting blocks sit in a display:none holder, so each overflow check lays out only the boxes.
  const hold = document.createElement("div");
  hold.style.display = "none";
  parent.appendChild(hold);
  for (const b of blocks) hold.appendChild(b);
  let i = 0, guess = 8;
  do {
    const box = newBox(boxes.length);
    parent.insertBefore(box, hold);
    boxes.push(box);
    let max = blocks.length - i;
    if (breakBefore) for (let j = i + 1; j < blocks.length; j++) if (breakBefore(j)) { max = j - i; break; }
    let n = 0; // blocks currently in the box: blocks[i .. i+n)
    const setCount = (k: number) => {
      for (; n < k; n++) box.appendChild(blocks[i + n]!);
      for (; n > k; n--) hold.insertBefore(blocks[i + n - 1]!, hold.firstChild);
    };
    const fits = (k: number) => { setCount(k); return k <= 1 || !full(box); };
    let lo = Math.min(1, max), hi = max + 1; // fits(lo) holds; hi is a known misfit (or past the end)
    let k = Math.min(Math.max(guess, 1), max);
    if (k > 1 && !fits(k)) hi = k;
    else {
      lo = k;
      for (let step = Math.max(k, 1); lo < max; step *= 2) { k = Math.min(lo + step, max); if (fits(k)) lo = k; else { hi = k; break; } }
    }
    while (hi - lo > 1) { const mid = (lo + hi) >> 1; if (fits(mid)) lo = mid; else hi = mid; }
    setCount(lo);
    finalize(box);
    i += lo;
    if (lo) guess = lo;
  } while (i < blocks.length);
  hold.remove();
  return boxes;
}

const PREVIEW_ATTR = "data-rdoc-preview";
const PREVIEW_MIN_BLOCKS = 120; // shorter bodies lay out whole at once
const PREVIEW_CHARS = 9000; // roughly the first three or four pages of text
const REST_PIECE_CHARS = 20000; // text rendered per task while the rest of a long body loads

export function createRichEditor(container: HTMLElement, adapter: Adapter, options: EditorOptions = {}): RichEditor {
  const original = adapter.original;
  const caps = adapter.capabilities;
  let dirty = false;

  const wrap = document.createElement("div");
  wrap.className = "docxedit-wrap";
  if (caps.floatsFromParagraph) wrap.classList.add("docxedit-floats-para");
  const toolbar = document.createElement("div");
  toolbar.className = "docxedit-toolbar";
  toolbar.setAttribute("role", "toolbar");
  toolbar.setAttribute("aria-label", t("toolbar"));
  const scroll = document.createElement("div");
  scroll.className = "docxedit-scroll";
  const page = document.createElement("div");
  page.className = "docxedit-page";
  const doc = document.createElement("div");
  doc.className = "docxedit-doc";
  doc.contentEditable = "true";
  doc.setAttribute("role", "textbox");
  doc.setAttribute("aria-multiline", "true");
  doc.setAttribute("aria-label", t("documentText"));

  let parts: RichDoc = { body: "<p><br></p>", header: "", footer: "", comments: [] };
  let readFailed = false;
  let readProblem: ReadProblem | null = null;
  try {
    parts = adapter.read();
  } catch (e) {
    console.warn("richdoc: failed to parse document", e);
    // A failed parse must never let the (near-empty) editor overwrite the real
    // file: latch read-only and have getBytes return the original bytes.
    readFailed = true;
    readProblem = classifyReadFailure(original, adapter.format);
  }
  doc.innerHTML = parts.body || "<p><br></p>";
  // A long body arrives in two parts: the rest is rendered and appended after the first paint.
  let pendingRest = parts.bodyRest ?? null;
  // Identity for every block, before anything can edit one. Assigned here rather than on
  // demand so that an id is never newly minted for a block that already existed, which is
  // what makes "these blocks changed" a smaller answer than "the document changed".
  assignBlockIds(doc);
  if (readFailed) {
    doc.setAttribute("contenteditable", "false");
    doc.setAttribute("aria-readonly", "true");
  }

  // Render the document in its own embedded typefaces, if the adapter supplied any.
  const fontUrls: string[] = parts.fontUrls ?? [];
  if (parts.fontCss) {
    const fs = document.createElement("style");
    fs.textContent = parts.fontCss;
    wrap.appendChild(fs);
  }
  // Named paragraph styles: their appearance is driven by injected CSS keyed on data-rdoc-style,
  // so applying a style is just setting the attribute (no inline formatting to compute).
  if (parts.styleCss) {
    const ss = document.createElement("style");
    ss.textContent = parts.styleCss;
    wrap.appendChild(ss);
  }
  // Styles the user authors in-session: collected for save, and their CSS appended live so a
  // new style takes effect immediately (same data-rdoc-style / data-rdoc-cstyle keying).
  const newStyles: import("./types").NewStyle[] = [];
  const newStyleCss = document.createElement("style");
  wrap.appendChild(newStyleCss);
  const defFaces = [parts.defaultFont, parts.defaultFontEastAsia].filter((f): f is string => !!f).map((f) => `"${f.replace(/"/g, "")}"`);
  if (defFaces.length) page.style.setProperty("--docxedit-doc-font", defFaces.join(", "));
  if (parts.defaultSizeHalfPt) page.style.setProperty("--docxedit-doc-size", `${parts.defaultSizeHalfPt / 2}pt`);
  // Automatic hyphenation: the browser hyphenates only text whose language it knows.
  if (parts.hyphenate) page.style.hyphens = "auto";
  if (parts.lang && (parts.hyphenate || parts.styleCss?.includes("hyphens:auto"))) page.lang = parts.lang;

  // Page geometry: render at the document's real size and margins, or the default size
  // (A4 unless options override) when the file declares none. Height is unused until
  // pagination (Phase 1); width and margins apply now.
  const geometry = parts.page ?? defaultPageGeometry(options.defaultPageSize ?? "a4");
  if (parts.noteFormats && !geometry.noteFmt) geometry.noteFmt = { ...parts.noteFormats };
  const applyGeometry = () => {
    page.style.setProperty("--rdoc-page-width", `${geometry.widthPx}px`);
    page.style.setProperty("--rdoc-page-height", `${geometry.heightPx}px`);
    page.style.setProperty("--rdoc-margin-top", `${geometry.margin.top}px`);
    page.style.setProperty("--rdoc-margin-right", `${geometry.margin.right}px`);
    page.style.setProperty("--rdoc-margin-bottom", `${geometry.margin.bottom}px`);
    page.style.setProperty("--rdoc-margin-left", `${geometry.margin.left}px`);
    const cols = geometry.columns && geometry.columns > 1 ? geometry.columns : 1;
    page.classList.toggle("is-columns", cols > 1);
    page.style.setProperty("--rdoc-columns", String(cols));
    page.style.setProperty("--rdoc-column-gap", `${geometry.columnGapPx ?? 36}px`);
    page.style.setProperty("--rdoc-column-rule", cols > 1 && geometry.colSep ? "1px solid #000" : "none");
    if (geometry.pageColor) page.style.setProperty("--rdoc-page-color", `#${geometry.pageColor}`);
    else page.style.removeProperty("--rdoc-page-color");
    page.classList.toggle("has-line-grid", !!geometry.linePitchPx);
    if (geometry.linePitchPx) page.style.setProperty("--rdoc-line-pitch", `${geometry.linePitchPx}px`);
    // Writing direction (re-applied here so it can be toggled live): vertical Japanese tategaki
    // (fixed-height page, columns advancing right-to-left) or horizontal RTL.
    page.classList.toggle("is-vertical", isVertical());
    page.classList.toggle("is-rtl", !isVertical() && caps.verticalText && !!geometry.rtl);
    // Page border, drawn inset on every card via a CSS pseudo-element keyed off this variable.
    const pb = geometry.pageBorder;
    page.classList.toggle("has-pageborder", !!pb);
    if (pb) page.style.setProperty("--rdoc-pageborder", `${pb.widthPx}px ${pb.style} #${pb.color}`);
    else page.style.removeProperty("--rdoc-pageborder");
  };
  // Vertical (Japanese tategaki): fixed-height page, columns top-to-bottom advancing right to
  // left, so the page grows along x and page cards advance right-to-left (see repaginateVertical).
  // Horizontal RTL (Arabic/Hebrew) is just direction:rtl and keeps the normal layout. Live (a
  // function) so the Page setup dialog can switch direction at runtime.
  // Whole-page vertical layout (the optimised tategaki path). A document with section breaks is
  // laid out per-section instead (each box carries its own direction), so this is false there.
  const isVertical = (): boolean => caps.verticalText && !!geometry.vertical && !doc.querySelector("[data-rdoc-secbreak], [data-rdoc-secstart]");
  // A 1-based page number rendered per the document's page-number restart (start at N) + format.
  const formatPage = (n: number, fmt?: string): string => formatPageNumber((geometry.pageNumStart ?? 1) + n - 1, fmt ?? geometry.pageNumFormat);
  applyGeometry();

  const band = (cls: string, label: string, html: string): HTMLElement | null => {
    if (!html) return null;
    const el = document.createElement("div");
    el.className = cls;
    el.contentEditable = "true";
    el.setAttribute("role", "textbox");
    el.setAttribute("aria-multiline", "true");
    el.setAttribute("aria-label", label);
    el.innerHTML = html;
    return el;
  };
  let header = band("docxedit-header", t("header"), parts.header);
  let footer = band("docxedit-footer", t("footer"), parts.footer);
  // First-page / even-page header & footer variants (the default lives in header/footer). Each is an
  // editable source band shown on the matching pages; null when the document doesn't declare it.
  let headerFirst = parts.headerFirst ? band("docxedit-header", t("header"), parts.headerFirst.html) : null;
  let footerFirst = parts.footerFirst ? band("docxedit-footer", t("footer"), parts.footerFirst.html) : null;
  let headerEven = parts.headerEven ? band("docxedit-header", t("header"), parts.headerEven.html) : null;
  let footerEven = parts.footerEven ? band("docxedit-footer", t("footer"), parts.footerEven.html) : null;
  // The source band to show for a role on a given 0-based page: the first-page variant on page 0
  // (titlePage), the even variant on even-numbered pages (evenOdd; page index 1 = page 2), else the
  // default; a missing variant falls back to the default.
  const pickHF = (role: "header" | "footer", page: number): HTMLElement | null => {
    const def = role === "header" ? header : footer;
    if (geometry.titlePage && page === 0) return (role === "header" ? headerFirst : footerFirst) ?? def;
    if (geometry.evenOdd && page % 2 === 1) return (role === "header" ? headerEven : footerEven) ?? def;
    return def;
  };
  // The space a role reserves: the tallest of its present variants, so no page's variant overlaps
  // the body even though the paginator uses one uniform content height for all pages.
  const hfHeight = (role: "header" | "footer"): number => {
    const first = geometry.titlePage ? (role === "header" ? headerFirst : footerFirst) : null;
    const even = geometry.evenOdd ? (role === "header" ? headerEven : footerEven) : null;
    return Math.max(0, ...[role === "header" ? header : footer, first, even].map((b) => b?.offsetHeight ?? 0));
  };
  // Where the body and the header/footer sit. Word (headerFromPx/footerFromPx) puts a band's text at
  // its own distance from the edge and the body below whichever reaches further; else bands add.
  const pageInsets = () => {
    const g = geometry, headerH = hfHeight("header"), footerH = hfHeight("footer");
    if (g.headerFromPx === undefined || g.footerFromPx === undefined)
      return { headerH, footerH, contentTop: g.margin.top + headerH, contentBottomInset: g.margin.bottom + footerH, headerTop: g.margin.top, footerTop: g.heightPx - g.margin.bottom - footerH };
    const box = (role: "header" | "footer") => {
      const b = role === "header" ? header : footer;
      const cs = b ? getComputedStyle(b) : null;
      const top = cs ? (parseFloat(cs.paddingTop) || 0) + (parseFloat(cs.borderTopWidth) || 0) : 0;
      const bottom = cs ? (parseFloat(cs.paddingBottom) || 0) + (parseFloat(cs.borderBottomWidth) || 0) : 0;
      const h = role === "header" ? headerH : footerH;
      return { top, inner: h ? Math.max(0, h - top - bottom) : 0 };
    };
    const hb = box("header"), fb = box("footer");
    return {
      headerH, footerH,
      contentTop: Math.max(g.margin.top, hb.inner ? g.headerFromPx + hb.inner : 0),
      contentBottomInset: Math.max(g.margin.bottom, fb.inner ? g.footerFromPx + fb.inner : 0),
      headerTop: g.headerFromPx - hb.top,
      footerTop: g.heightPx - g.footerFromPx - fb.inner - fb.top,
    };
  };
  // Distinct per-section header/footer source bands, keyed by the key a section's boundary
  // paragraph carries (data-rdoc-sec*key). Each is editable + saved back to its own part.
  const secBands = new Map<string, { el: HTMLElement; path: string }>();
  for (const [key, { html, path }] of Object.entries(parts.sectionBands ?? {})) {
    const el = band("docxedit-header", t("header"), html);
    if (el) secBands.set(key, { el, path });
  }
  // Footnote / endnote bodies, keyed by id. Each is an editable block placed in the notes area
  // at the bottom of the page holding its reference; editing it is the save source.
  // Keyed by kind + id: footnote and endnote ids are separate sequences, so both often hold "1".
  const noteBands = new Map<string, { el: HTMLElement; kind: "footnote" | "endnote"; id: string }>();
  const noteKey = (kind: string, id: string) => `${kind}:${id}`;
  for (const n of parts.notes ?? []) {
    const el = document.createElement("div");
    el.className = "docxedit-note";
    el.contentEditable = "true";
    el.innerHTML = n.html || "<p><br></p>";
    el.addEventListener("focus", () => { activeEl = el; });
    el.addEventListener("input", () => mark("note"));
    noteBands.set(noteKey(n.kind, n.id), { el, kind: n.kind, id: n.id });
  }
  // A band counts as empty when it has no text and no image, so an abandoned new one
  // (created by a double-click but never typed in) is dropped instead of being saved.
  // a field (a page number shows no text until laid out) or an object still makes a band
  // Bands emptied with the header/footer bar's Remove: saved empty, so the file's own part is cleared.
  const removedBands = new WeakSet<HTMLElement>();
  const removedDefault = new Set<"header" | "footer">();
  const isBandEmpty = (el: HTMLElement): boolean => !el.textContent?.trim() && !el.querySelector("img, .docx-field, .doc-pic, .doc-shape, .doc-ole, .docx-textbox");

  // Paginated view: one continuous editable body (doc) on top of a layer of page-card
  // decorations, with inert spacer gaps inserted at page boundaries. Pageless view keeps
  // the body and header/footer stacked in one card (the previous behaviour).
  const paginated = options.paginated ?? true;
  const pagelayer = document.createElement("div"); // page cards, behind the body
  pagelayer.className = "docxedit-pagelayer";
  pagelayer.setAttribute("aria-hidden", "true");
  const hflayer = document.createElement("div"); // header/footer clones, above the body (clickable)
  hflayer.className = "docxedit-hflayer";
  // Off-screen holder so header/footer can be measured (and kept as the save source)
  // without showing as in-flow bands in paginated mode.
  const measure = document.createElement("div");
  measure.className = "docxedit-measure";
  if (paginated) {
    page.classList.add("is-paginated");
    page.append(pagelayer, doc, hflayer);
    for (const b of [header, footer, headerFirst, footerFirst, headerEven, footerEven]) if (b) measure.appendChild(b);
    for (const { el } of secBands.values()) measure.appendChild(el); // off-screen, for measuring
    page.appendChild(measure);
  } else {
    if (header) page.appendChild(header);
    page.appendChild(doc);
    if (footer) page.appendChild(footer);
  }

  // Keep the page centred, with the comments column in the right margin (Google-Docs
  // style): an empty left spacer balances the right comments area so the page stays centred.
  const canvas = document.createElement("div");
  canvas.className = "docxedit-canvas";
  const leftSpacer = document.createElement("div");
  leftSpacer.className = "docxedit-margin";
  const rightArea = document.createElement("div");
  rightArea.className = "docxedit-margin";
  const cmtPanel = document.createElement("div");
  cmtPanel.className = "docxedit-comments";
  rightArea.appendChild(cmtPanel);
  // The page is scaled inside a box sized to the scaled footprint, so zoom is a visual
  // transform that leaves the body's layout (which pagination measures) unscaled.
  const pagebox = document.createElement("div");
  pagebox.className = "docxedit-pagebox";
  pagebox.appendChild(page);

  // The editable regions (body + header/footer). Toolbar actions target whichever last
  // had focus, so formatting works inside the header and footer too.
  const regions = [doc, header, footer].filter(Boolean) as HTMLElement[];
  let activeEl: HTMLElement = doc;

  // Comment id allocation, the side panel, edit bookkeeping and click-to-open live in the
  // comments module; mark() is defined here so it (and the page view) can be handed it.
  // `coalesce` groups consecutive same-key marks into one undo step (typing runs);
  // without it the change is its own step. The history module is created later
  // (it needs cleanBody/reflow), hence the indirection.
  let commitHistory: (key: string | null) => void = () => {};

  // Per-block change reporting, for a collaboration host.
  //
  // The last state every block was seen in, so a change can be described as the blocks
  // that differ rather than as the whole body. Only maintained while someone is listening:
  // the diff walks every block's outerHTML, which is not a cost to pay on every keystroke
  // of a document nobody is sharing.
  let blockReporter: ((changes: BlockChanges) => void) | null = null;
  let extrasReporter: ((extras: DocExtra[]) => void) | null = null;
  let lastExtrasSig: string | null = null;
  let applyingRemoteExtras = false;
  /** Told where this person's caret is, while a session wants to know. */
  let selectionReporter: ((at: BlockPosition | null) => void) | null = null;
  // Set when a reporter subscribes, not at load: with no baseline the first edit would
  // diff against nothing and report every block in the document as new.
  let lastBlocks: Map<string, string> | null = null;
  /** Set while a remote change is being applied, so it is not reported straight back. */
  let applyingRemote = false;
  /** Set while a session owns undo. Null means this editor's own snapshot history. */
  let undoHandler: UndoHandler | null = null;
  /** Set by a host that prints through its platform instead of window.print(). */
  let printHandler: (() => void) | null = null;

  /** Every band this document has, by the path it will be written back to. */
  const bandEntries = (): { path: string; el: HTMLElement }[] => {
    const out: { path: string; el: HTMLElement }[] = [];
    if (header) out.push({ path: parts.headerPath ?? "header", el: header });
    if (footer) out.push({ path: parts.footerPath ?? "footer", el: footer });
    if (headerFirst) out.push({ path: parts.headerFirst?.path ?? "header:first", el: headerFirst });
    if (footerFirst) out.push({ path: parts.footerFirst?.path ?? "footer:first", el: footerFirst });
    if (headerEven) out.push({ path: parts.headerEven?.path ?? "header:even", el: headerEven });
    if (footerEven) out.push({ path: parts.footerEven?.path ?? "footer:even", el: footerEven });
    for (const { el, path } of secBands.values()) out.push({ path, el });
    return out;
  };

  const docExtraList = (): DocExtra[] => {
    const out: DocExtra[] = [];
    for (const { path, el } of bandEntries()) out.push({ kind: "band", id: path, value: el.innerHTML });
    for (const [id, nb] of noteBands) {
      out.push({ kind: "note", id, value: JSON.stringify({ kind: nb.kind, html: nb.el.innerHTML }) });
    }
    for (const e of editEntries()) out.push({ kind: `comment:${e.kind}`, id: e.key, value: e.value });
    out.push({ kind: "geometry", id: "", value: JSON.stringify(geometry) });
    out.push({ kind: "styles", id: "", value: JSON.stringify(newStyles) });
    return out;
  };

  const reportDocExtras = (): void => {
    if (!extrasReporter) return;
    const extras = docExtraList();
    const sig = JSON.stringify(extras);
    if (sig === lastExtrasSig) return;
    lastExtrasSig = sig;
    if (applyingRemoteExtras) return;
    extrasReporter(extras);
  };

  const reportBlocks = () => {
    if (!blockReporter) return;
    assignBlockIds(doc); // an edit may have created blocks; existing ones keep their ids
    const now = blockSnapshot(doc);
    const previous = lastBlocks ?? new Map<string, string>();
    const { changed, added, removed } = changedBlocks(previous, now);
    // The baseline advances either way. A peer's change is now part of what we hold, so
    // the next local edit must be described against it; what differs is only whether the
    // change is ours to announce.
    lastBlocks = now;
    if (applyingRemote) return;
    if (!changed.length && !added.length && !removed.length) return;
    blockReporter({
      changed: [...changed, ...added].map((id) => ({ id, html: now.get(id) ?? "" })),
      removed,
      order: [...now.keys()],
    });
  };

  const mark = (coalesce?: string) => {
    dirty = true;
    options.onChange?.();
    reportBlocks();
    reportDocExtras();
    scheduleReflow(); // content changed: re-paginate (debounced)
    commitHistory(coalesce ?? null);
  };
  const { addThreadCard, positionCards, setActiveComment, allocId, freshParaId, getEdits, editEntries, mergeEdits, snapshot: commentSnapshot } =
    setupComments({ wrap, cmtPanel, pagebox, options, caps, mark });

  // Page geometry write-back is gated on this flag (set when the document geometry is edited via
  // the ruler or Page setup). Owned here so section authoring can set it too.
  let geometryDirty = false;

  // --- Section authoring (insert breaks + per-section page setup) -----------------------------
  // The flat block sequence (descending the column/section wrappers a layout pass may have added).
  const flatBlocks = (): HTMLElement[] => {
    const out: HTMLElement[] = [];
    for (const c of Array.from(doc.children) as HTMLElement[]) {
      if (c.classList.contains("docxedit-secpage") || c.classList.contains("docxedit-colpage")) {
        for (const k of Array.from(c.children) as HTMLElement[]) out.push(...(k.classList.contains("docxedit-vband") ? (Array.from(k.children) as HTMLElement[]) : [k]));
      }
      else if (!c.classList.contains("docxedit-pagespacer") && !c.classList.contains("docxedit-pagetop")) out.push(c);
    }
    return out;
  };
  const caretFlatBlock = (): HTMLElement | null => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return null;
    const node = sel.getRangeAt(0).startContainer;
    return flatBlocks().find((b) => b === node || b.contains(node)) ?? null;
  };
  // Which paragraph carries the caret's section geometry, per the format's convention. null = the
  // caret is in the document (trailing-final / leading-first) section, whose geometry is `geometry`.
  const sectionGeomEl = (): HTMLElement | null => {
    if (!caps.sections) return null;
    const blocks = flatBlocks();
    const b = caretFlatBlock();
    const idx = b ? blocks.indexOf(b) : -1;
    if (idx < 0) return null;
    if (caps.sections === "trailing") {
      for (let i = idx; i < blocks.length; i++) if (blocks[i]!.hasAttribute("data-rdoc-secbreak")) return blocks[i]!;
    } else {
      for (let i = idx; i >= 0; i--) if (blocks[i]!.hasAttribute("data-rdoc-secstart")) return blocks[i]!;
    }
    return null;
  };
  const parseSecGeom = (el: HTMLElement): SecGeom => {
    const attr = caps.sections === "leading" ? "data-rdoc-secstart" : "data-rdoc-secbreak";
    try { return mergeSecGeom(JSON.parse(el.getAttribute(attr) ?? "")); } catch { return docGeom(); }
  };
  const readSectionGeom = (): SecGeom => {
    const el = sectionGeomEl();
    return el ? parseSecGeom(el) : docGeom();
  };
  // Apply a geometry to the caret's section (document geometry, or a mid-document section's
  // boundary paragraph). Mutates the model only; the caller reflows.
  const writeSectionGeom = (g: SecGeom, el: HTMLElement | null = sectionGeomEl()): void => {
    if (!el) {
      geometry.widthPx = g.w;
      geometry.heightPx = g.h;
      geometry.margin = { top: g.mt, right: g.mr, bottom: g.mb, left: g.ml };
      geometry.columns = g.cols && g.cols > 1 ? g.cols : undefined;
      geometry.columnGapPx = geometry.columns ? (g.colGap ?? 36) : undefined;
      geometry.vertical = g.vertical;
      geometry.rtl = g.rtl;
      geometry.pageBorder = g.pageBorder;
      geometry.pageNumStart = g.pageNumStart;
      geometry.pageNumFormat = g.pageNumFormat;
      geometry.lineNumbers = g.lineNumbers;
      geometry.lineNumberInterval = g.lineNumberInterval;
      geometry.lineNumberRestart = g.lineNumberRestart;
      geometry.lineNumberStart = g.lineNumberStart;
      geometry.pageVAlign = g.pageVAlign;
      geometry.start = g.start;
      geometry.colSep = geometry.columns ? g.colSep : undefined;
      geometry.colWidths = geometry.columns ? g.colWidths : undefined;
      geometry.colSpaces = geometry.columns ? g.colSpaces : undefined;
      geometry.gutter = g.gutter;
      geometry.headerFromPx = g.hdrDist;
      geometry.footerFromPx = g.ftrDist;
      geometryDirty = true;
      applyGeometry();
      return;
    }
    const attr = caps.sections === "leading" ? "data-rdoc-secstart" : "data-rdoc-secbreak";
    el.setAttribute(attr, JSON.stringify(g));
    el.setAttribute("data-rdoc-secedited", "1"); // regenerate this section's props on save (vs passthrough)
  };
  let secMasterSeq = 0;
  const secAttr = (): string => (caps.sections === "leading" ? "data-rdoc-secstart" : "data-rdoc-secbreak");
  // Insert a section break after the caret's paragraph (before it with `before`, Word's "this point
  // forward"); the new section inherits the current geometry and starts per `start`. Model only.
  const insertSectionBreak = (start: SectionStart = "nextPage", before = false): void => {
    if (!caps.sections) return;
    const blocks = flatBlocks();
    const caret = caretFlatBlock() ?? blocks[blocks.length - 1];
    if (!caret) return;
    const b = before ? blocks[blocks.indexOf(caret) - 1] : caret;
    if (!b) return; // nothing before the first paragraph: it already starts its section
    const cur = readSectionGeom();
    const st = start === "nextPage" ? undefined : start;
    if (caps.sections === "trailing") {
      // b ends the part before the break (keeping the section's own start); the part after starts per `st`.
      const idx = blocks.indexOf(b);
      const next = blocks.slice(idx + 1).find((x) => x.hasAttribute("data-rdoc-secbreak")) ?? null;
      if (!b.hasAttribute("data-rdoc-secbreak")) {
        b.setAttribute("data-rdoc-secbreak", JSON.stringify(cur));
        b.setAttribute("data-rdoc-secedited", "1");
      }
      if (next) {
        next.setAttribute("data-rdoc-secbreak", JSON.stringify({ ...parseSecGeom(next), start: st }));
        next.setAttribute("data-rdoc-secedited", "1");
      } else if (geometry.start !== st) {
        geometry.start = st;
        geometryDirty = true;
      }
      if (b === blocks[blocks.length - 1]) {
        const p = document.createElement("p");
        p.innerHTML = "<br>";
        b.after(p); // give the new section a paragraph to type in
      }
    } else {
      let c = blocks[blocks.indexOf(b) + 1] ?? null; // the new section starts at the block after b
      if (!c) { c = document.createElement("p"); c.innerHTML = "<br>"; b.after(c); }
      c.setAttribute("data-rdoc-secstart", JSON.stringify({ ...cur, start: st }));
      c.setAttribute("data-rdoc-secedited", "1");
      if (!c.getAttribute("data-odt-masterpage")) c.setAttribute("data-odt-masterpage", `rdoc-sec-${++secMasterSeq}`);
      c.setAttribute("data-odt-break-before", "page");
    }
  };
  // Apply a geometry to every section (Page setup's "whole document"); each keeps how it starts.
  const writeAllSectionGeoms = (g: SecGeom): void => {
    for (const el of flatBlocks().filter((x) => x.hasAttribute(secAttr()))) {
      el.setAttribute(secAttr(), JSON.stringify({ ...g, start: parseSecGeom(el).start }));
      el.setAttribute("data-rdoc-secedited", "1");
    }
    writeSectionGeom({ ...g, start: geometry.start }, null);
  };
  // Toggle a section's header/footer "link to previous": linked = inherits the document default;
  // independent = its own editable band (pre-filled with the inherited content), saved to its own
  // part (docx) / master (odt). Only non-main sections (with a boundary paragraph) can toggle.
  let secBandSeq = 0;
  const toggleSectionBand = (boundaryEl: HTMLElement, role: "header" | "footer"): void => {
    const attr = `data-rdoc-sec${role}key`;
    const existing = boundaryEl.getAttribute(attr);
    if (existing) {
      boundaryEl.removeAttribute(attr); // relink: drop the override, fall back to the default
      secBands.delete(existing);
    } else {
      const inherited = (role === "header" ? header : footer)?.innerHTML || "<p><br></p>";
      let key: string, path: string;
      if (caps.sections === "leading") {
        const master = boundaryEl.getAttribute("data-odt-masterpage");
        if (!master) return; // a leading section always has a master; nothing to attach to otherwise
        key = `${role === "header" ? "oh" : "of"}:${master}`;
        path = `${role}@${master}`;
      } else {
        key = `new${role}:${++secBandSeq}`; // a fresh part minted on save
        path = key;
      }
      const el = band("docxedit-header", t(role), inherited);
      if (!el) return;
      measure.appendChild(el);
      secBands.set(key, { el, path });
      boundaryEl.setAttribute(attr, key);
    }
    if (caps.sections === "trailing") boundaryEl.setAttribute("data-rdoc-secedited", "1"); // regenerate the sectPr ref
    reflow();
    mark();
  };

  // Page view: rulers (margin handles) + zoom + the centred canvas around the page box.
  // Turn the document's first-page / even-odd header & footer variants on or off. On: ensure the
  // variant source bands exist (empty, like Word, so an enabled-but-empty first header just leaves
  // page 1 blank); off: keep any band in memory but stop showing/saving it (pickHF + hfHeight +
  // getBytes all gate on the flag, so re-enabling restores the content).
  const toggleHFVariant = (variant: "first" | "even", on: boolean): void => {
    const ensure = (cur: HTMLElement | null, role: "header" | "footer"): HTMLElement | null => {
      if (!on || cur) return cur;
      const el = band(role === "header" ? "docxedit-header" : "docxedit-footer", t(role), "<p><br></p>");
      if (el) measure.appendChild(el);
      return el;
    };
    if (variant === "first") { geometry.titlePage = on || undefined; headerFirst = ensure(headerFirst, "header"); footerFirst = ensure(footerFirst, "footer"); }
    else { geometry.evenOdd = on || undefined; headerEven = ensure(headerEven, "header"); footerEven = ensure(footerEven, "footer"); }
    geometryDirty = true;
    mark();
    reflow();
  };
  // Back to the body from a band (pages are not re-laid while a band is being edited).
  const leaveBand = () => {
    (document.activeElement as HTMLElement | null)?.closest?.(".docxedit-hf-clone") && (document.activeElement as HTMLElement).blur();
    editingBand = null;
    activeEl = doc;
    doc.focus();
  };
  const hfBar = caps.headerFooter ? setupHFBar({
    wrap, hflayer,
    editing: (clone) => {
      const info = cloneInfo.get(clone);
      if (!info) return null;
      const b = info.boundaryEl;
      const attr = `data-rdoc-sec${info.role}key`;
      return { clone, src: info.src, role: info.role, link: b ? { linked: !b.getAttribute(attr), toggle: () => toggleSectionBand(b, info.role) } : undefined };
    },
    variant: (v) => !!(v === "first" ? geometry.titlePage : geometry.evenOdd),
    toggleVariant: (v, on) => toggleHFVariant(v, on),
    remove: (e) => {
      // The document's own header/footer goes; a first/even or section band is emptied.
      if (e.src === header || e.src === footer) {
        removedDefault.add(e.src === header ? "header" : "footer");
        // The same band also read as the first section's own (odt's default master): empty it too.
        for (const { el } of secBands.values()) if (el.innerHTML === e.src.innerHTML) { el.innerHTML = "<p><br></p>"; removedBands.add(el); }
        if (e.src === header) header = null; else footer = null;
        e.src.remove();
      } else {
        e.src.innerHTML = "<p><br></p>";
        e.clone.innerHTML = "<p><br></p>";
        removedBands.add(e.src);
      }
      delete e.src.dataset.pending;
      mark();
      leaveBand();
      reflow();
    },
    close: () => leaveBand(),
  }) : null;
  const { applyZoom, effectiveZoom, setZoom, zoomSlider, zoomLabel, pageSetupBtn, sectionBreakBtn, teardown: teardownPageView } = setupPageView({
    page, pagebox, canvas, leftSpacer, rightArea, scroll, geometry, options, caps,
    getVertical: () => isVertical(),
    // One undo step per ruler drag or dialog apply, not one per pointer move.
    applyGeometry, mark: () => mark("geom"), positionCards, reflow: () => reflow(), scheduleReflow: () => scheduleReflow(),
    markGeometryDirty: () => { geometryDirty = true; },
    readSectionGeom, writeSectionGeom, writeAllSectionGeoms, insertSectionBreak, toggleHFVariant,
  });
  // Bottom bar: paragraph/character style pickers on the left, zoom on the right. Keeps the
  // top toolbar focused on formatting/insert controls.
  const bottomBar = document.createElement("div");
  bottomBar.className = "docxedit-bottombar";
  const bottomLeft = document.createElement("div");
  bottomLeft.className = "docxedit-bottombar-left";
  const bottomRight = document.createElement("div");
  bottomRight.className = "docxedit-bottombar-right";
  if (sectionBreakBtn) bottomRight.append(sectionBreakBtn);
  bottomRight.append(pageSetupBtn, zoomSlider, zoomLabel);
  const fsBtn = document.createElement("button");
  const FS_ENTER = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="15 3 21 3 21 9"/><polyline points="9 21 3 21 3 15"/><line x1="21" x2="14" y1="3" y2="10"/><line x1="3" x2="10" y1="21" y2="14"/></svg>';
  const FS_EXIT = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="4 14 10 14 10 20"/><polyline points="20 10 14 10 14 4"/><line x1="14" x2="21" y1="10" y2="3"/><line x1="3" x2="10" y1="21" y2="14"/></svg>';
  const labelFs = (exit: boolean): void => {
    fsBtn.innerHTML = exit ? FS_EXIT : FS_ENTER;
    fsBtn.title = t(exit ? "exitFullscreen" : "fullscreen");
    fsBtn.setAttribute("aria-label", fsBtn.title);
  };
  if (options.onFullscreen) {
    fsBtn.type = "button";
    fsBtn.className = "docxedit-fs-btn";
    labelFs(false);
    fsBtn.addEventListener("mousedown", (e) => e.preventDefault());
    // Pin the zoom first: the new window size must not refit the page to it.
    fsBtn.addEventListener("click", () => { setZoom(effectiveZoom()); options.onFullscreen?.(); });
    bottomRight.append(fsBtn);
  }
  // Reading: nothing editable, so no caret, keyboard or selection handles; restored on the way out.
  let frozen: HTMLElement[] = [];
  const readOnly = setupReadOnly(wrap);
  const setReadingMode = (on: boolean): void => {
    wrap.classList.toggle("docxedit-reading", on);
    labelFs(on);
    if (on) {
      (document.activeElement as HTMLElement | null)?.blur?.();
      window.getSelection()?.removeAllRanges();
      frozen = [...wrap.querySelectorAll<HTMLElement>('[contenteditable="true"]')];
      for (const f of frozen) f.setAttribute("contenteditable", "false");
    } else {
      if (readOnly.on()) readOnly.adopt(frozen); // still read-only: stays frozen
      else for (const f of frozen) f.setAttribute("contenteditable", "true");
      frozen = [];
    }
  };
  bottomBar.append(bottomLeft, bottomRight);
  // The outline pane sits left of the scroll area in a flex row; its toggle lives in the status bar.
  const outline = setupOutline({ doc });
  // Find looks in the body, then each header/footer once (its first page copy, or the band itself
  // when pageless), the notes on the pages, and comment text.
  const findRoots = (): HTMLElement[] => {
    const out: HTMLElement[] = [doc];
    const seen = new Set<HTMLElement>();
    for (const c of Array.from(hflayer.querySelectorAll<HTMLElement>(".docxedit-hf-clone"))) {
      const src = cloneInfo.get(c)?.src;
      if (src && !seen.has(src)) { seen.add(src); out.push(c); }
    }
    if (!paginated) out.push(...([header, footer].filter(Boolean) as HTMLElement[]));
    for (const { el } of noteBands.values()) if (el.isConnected) out.push(el);
    out.push(...Array.from(cmtPanel.querySelectorAll<HTMLElement>(".docxedit-cmt-text")));
    return out;
  };
  const findReplace = setupFindReplace({ doc, wrap, roots: findRoots });
  const main = document.createElement("div");
  main.className = "docxedit-main";
  main.append(outline.pane, scroll);
  const printBtn = document.createElement("button");
  printBtn.type = "button";
  printBtn.className = "docxedit-tb-print";
  printBtn.innerHTML =
    '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true">' +
    '<path d="M4 6V2.5h8V6M4 12.5H2.5V7A1 1 0 0 1 3.5 6h9A1 1 0 0 1 13.5 7v5.5H12"/><rect x="4" y="10" width="8" height="3.5"/></svg>';
  printBtn.title = t("printTitle");
  printBtn.setAttribute("aria-label", t("printTitle"));
  printBtn.addEventListener("mousedown", (e) => e.preventDefault());
  // Through the handler when a host has taken printing over: see setPrintHandler.
  printBtn.addEventListener("click", () => (printHandler ? printHandler() : printDocument()));
  toolbar.prepend(printBtn); // leftmost in the top toolbar
  bottomLeft.append(outline.toggleBtn);
  // Live word/character count over the body text.
  const countEl = document.createElement("span");
  countEl.className = "docxedit-count";
  bottomLeft.append(countEl);
  // The left side gives way first, so the bar is full once the count is cut.
  const whole = (e: HTMLElement): boolean => e.scrollWidth <= e.clientWidth + 1;
  const zoomFold = foldZoom({ row: bottomBar, slider: zoomSlider, buttonClass: "docxedit-pagesetup-btn", drop: [countEl], watch: [countEl], fits: () => whole(bottomLeft) && whole(countEl) });
  let countTimer = 0;
  const updateCount = () => {
    const text = doc.textContent ?? "";
    const words = text.match(/[\p{L}\p{N}''-]+/gu)?.length ?? 0;
    countEl.textContent = t("wordCount", { words, chars: [...text.replace(/\s/gu, "")].length });
    countEl.title = countEl.textContent;
    countEl.dataset.short = t("wordCountShort", { words }); // what a phone shows (CSS)
  };
  const scheduleCount = () => {
    window.clearTimeout(countTimer);
    countTimer = window.setTimeout(updateCount, 300);
  };
  doc.addEventListener("input", scheduleCount);
  updateCount();
  if (readFailed) {
    const banner = document.createElement("div");
    banner.className = "docxedit-read-error";
    banner.setAttribute("role", "alert");
    banner.textContent = readProblem?.kind === "encrypted" ? t("readEncrypted") : readProblem?.kind === "unsupported" ? t("readUnsupported", { format: readProblem.format ?? "" }) : t("readFailed");
    wrap.append(toolbar, banner, main, bottomBar);
  } else {
    wrap.append(toolbar, main, bottomBar);
  }
  container.appendChild(wrap);

  // Footnote / endnote area below the pages. References are renumbered in document order and each
  // referenced note's editable body is shown here (per-page-bottom placement is a later refinement).
  // The document's footnote style (font/size/line-height/colour), applied inline to each note area
  // so footnotes render at the document's footnote size instead of the stylesheet's fallback.
  const noteAreaCss = parts.notes?.length ? (parts.noteCss ?? "") : "";
  const noteslayer = document.createElement("div");
  noteslayer.className = "docxedit-noteslayer";
  if (noteAreaCss) noteslayer.style.cssText = noteAreaCss;
  noteslayer.hidden = true;
  scroll.appendChild(noteslayer);
  let footnotesPerPage = false; // the single-section path renders footnotes at each page bottom
  // Number every reference in document order (footnotes and endnotes as separate sequences).
  // Each sequence in the document's number format (Word's endnotes default to i, ii, iii).
  const noteLabel = (kind: "footnote" | "endnote", num: number) => formatPageNumber(num, geometry.noteFmt?.[kind]);
  const numberRefs = (): { ref: HTMLElement; kind: "footnote" | "endnote"; num: string; id: string }[] => {
    let fn = 0, en = 0;
    return Array.from(doc.querySelectorAll<HTMLElement>(".docx-fnref")).map((ref) => {
      const kind = ref.getAttribute("data-fn-kind") === "endnote" ? "endnote" : "footnote";
      const num = noteLabel(kind, kind === "endnote" ? ++en : ++fn);
      ref.textContent = num;
      return { ref, kind, num, id: noteKey(kind, ref.getAttribute("data-fn-id") ?? "") };
    });
  };
  // A "N. <editable note body>" row for the notes area / a page's footnote area.
  const noteRow = (num: string, id: string): HTMLElement | null => {
    const nb = noteBands.get(id);
    if (!nb) return null;
    const row = document.createElement("div");
    row.className = "docxedit-note-row";
    const n = document.createElement("span");
    n.className = "docxedit-note-num";
    n.contentEditable = "false";
    n.textContent = `${num}.`;
    row.append(n, nb.el);
    return row;
  };
  // --- Per-page footnote areas, shared by every paginated layout -------------------------------
  // The page bottom (horizontal) or left edge (vertical) holds the page's referenced footnotes,
  // and the body reserves the space so it does not overlap. The reserve = a base (the separator
  // border + padding) plus each note's measured thickness (row height horizontally, row width in
  // a vertical band).
  const FN_BASE = 8;
  const footnoteRefs = () => numberRefs().filter((r) => r.kind === "footnote" && noteBands.has(r.id));
  // Build each footnote's row once and measure it laid out as it will render (its font, the area's
  // width/height, paragraph margins), so the reserve matches the rendered size. `extent` is the
  // area's fixed cross-size: its width horizontally, its height (column length) in a vertical band.
  const measureFootnotes = (footRefs: ReturnType<typeof footnoteRefs>, vertical: boolean, extent: number) => {
    const fnRow = new Map<string, HTMLElement>();
    const fnSize = new Map<string, number>();
    if (footRefs.length) {
      const probe = document.createElement("div");
      probe.className = vertical ? "docxedit-fnarea is-vertical" : "docxedit-fnarea";
      probe.style.cssText = `${vertical ? `top:0;right:0;height:${extent}px` : `top:0;left:0;width:${extent}px`};visibility:hidden;${noteAreaCss}`;
      hflayer.appendChild(probe);
      for (const fr of footRefs) { const row = noteRow(fr.num, fr.id); if (row) { fnRow.set(fr.id, row); probe.appendChild(row); } }
      for (const fr of footRefs) { const row = fnRow.get(fr.id); if (row) fnSize.set(fr.id, vertical ? row.offsetWidth : row.offsetHeight); }
      probe.remove();
    }
    return { fnRow, fnSize };
  };
  // The reserve per page: FN_BASE plus the thickness of every footnote whose reference is on it.
  const footnoteReserve = (footRefs: ReturnType<typeof footnoteRefs>, fnSize: Map<string, number>, pageOf: (ref: HTMLElement) => number): number[] => {
    const r: number[] = [];
    for (const fr of footRefs) { const p = pageOf(fr.ref); if (p < 0) continue; r[p] = (r[p] || FN_BASE) + (fnSize.get(fr.id) ?? 0); }
    return r;
  };
  // Group the footnotes by their page and draw one area per page; `areaCss(page)` positions it.
  const drawFootnoteAreas = (footRefs: ReturnType<typeof footnoteRefs>, fnRow: Map<string, HTMLElement>, vertical: boolean, pageOf: (ref: HTMLElement) => number, areaCss: (page: number) => string) => {
    const byPage = new Map<number, ReturnType<typeof footnoteRefs>>();
    for (const fr of footRefs) { const p = pageOf(fr.ref); if (p < 0) continue; (byPage.get(p) ?? byPage.set(p, []).get(p)!).push(fr); }
    for (const [p, frs] of byPage) {
      const area = document.createElement("div");
      area.className = vertical ? "docxedit-fnarea is-vertical" : "docxedit-fnarea";
      area.style.cssText = `${areaCss(p)};${noteAreaCss}`;
      for (const fr of frs) { const row = fnRow.get(fr.id); if (row) area.appendChild(row); }
      hflayer.appendChild(area);
    }
  };
  // Doc-end notes area: endnotes always, plus footnotes when the layout does not place them per page.
  const renderNotes = () => {
    const rows: HTMLElement[] = [];
    for (const r of numberRefs()) {
      if (r.kind === "footnote" && footnotesPerPage) continue;
      const row = noteRow(r.num, r.id);
      if (row) rows.push(row);
    }
    noteslayer.replaceChildren(...rows);
    noteslayer.hidden = rows.length === 0;
  };
  // Insert a footnote / endnote at the caret: a reference in the body + a new empty editable note.
  let noteSeq = 0;
  const insertNote = (kind: "footnote" | "endnote", text = "") => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const range = sel.getRangeAt(0);
    const node = range.startContainer;
    const el = node.nodeType === 3 ? node.parentElement : (node as HTMLElement);
    if (!el || !doc.contains(el)) return; // references live in the body
    const id = `rdoc-note-new-${++noteSeq}`;
    const sup = document.createElement("sup");
    sup.className = "docx-fnref";
    sup.setAttribute("data-fn-id", id);
    sup.setAttribute("data-fn-kind", kind);
    sup.contentEditable = "false";
    sup.textContent = "*";
    range.collapse(false);
    range.insertNode(sup);
    const nb = document.createElement("div");
    nb.className = "docxedit-note";
    nb.contentEditable = "true";
    const p = document.createElement("p");
    if (text.trim()) p.textContent = text; else p.innerHTML = "<br>";
    nb.appendChild(p);
    nb.addEventListener("focus", () => { activeEl = nb; });
    nb.addEventListener("input", () => mark("note"));
    noteBands.set(noteKey(kind, id), { el: nb, kind, id });
    mark();
    reflow();
    setTimeout(() => { nb.focus(); placeCaret(nb, 0); }, 0);
  };

  // --- Pagination -----------------------------------------------------------
  // Measure top-level block heights, compute page breaks, then draw page cards behind the
  // body and insert inert spacer gaps so the flow lands at each page's content box. The
  // body stays one contenteditable; spacers are stripped before saving (see cleanBody).
  const PAGE_GAP = 24;
  // The header/footer clones are editable in place (so the browser places the caret at the
  // click point natively). Edits sync into the canonical band (the save source) and, on
  // blur, the pages re-clone its content. editingBand suspends reflow during an edit.
  let editingBand: HTMLElement | null = null;

  // Vertical (tategaki) pagination: the fill axis is x (right to left). Feed paginate() each
  // block's inline-size (its width in vertical-rl) and the page's content width; page cards
  // advance right-to-left and spacer gaps are widths. The doc is an inline-block, right-aligned,
  // fixed at the page height and growing leftward (see the .is-vertical.is-paginated CSS).
  // Blocks that stay with the next one on a page: headings, and paragraphs marked keep-with-next.
  const keepSet = (kids: HTMLElement[]): Set<number> => {
    const set = new Set<number>();
    kids.forEach((k, i) => { if (/^H[1-6]$/.test(k.tagName) || k.hasAttribute("data-rdoc-keepnext")) set.add(i); });
    return set;
  };
  const manualBreaks = (kids: HTMLElement[]): Set<number> => {
    const set = new Set<number>();
    const isMarker = (el: Element) => el.classList.contains("docx-pagebreak") && el.getAttribute("data-docx-pagebreak") === "manual";
    kids.forEach((k, i) => {
      if (isMarker(k)) { if (i + 1 < kids.length) set.add(i + 1); }
      else if (i > 0 && k.querySelector('.docx-pagebreak[data-docx-pagebreak="manual"]')) set.add(i);
    });
    return set;
  };

  // Editable clone of a header/footer band, positioned by posCss (top/left/right/width). Clicking
  // it places the caret natively; edits sync into the canonical band (the save source); on blur the
  // pages re-clone. Shared by horizontal and vertical pagination.
  const cloneInfo = new WeakMap<HTMLElement, { src: HTMLElement; role: "header" | "footer"; boundaryEl?: HTMLElement }>();
  const mkClone = (src: HTMLElement, posCss: string, role: "header" | "footer", boundaryEl?: HTMLElement): HTMLElement => {
    const c = src.cloneNode(true) as HTMLElement;
    cloneInfo.set(c, { src, role, boundaryEl });
    c.removeAttribute("role");
    c.removeAttribute("aria-label");
    c.classList.add("docxedit-hf-clone");
    c.setAttribute("contenteditable", "true");
    c.style.cssText = posCss;
    c.title = t("editHeaderFooter");
    c.addEventListener("focus", () => {
      editingBand = src;
      activeEl = c;
      c.classList.add("is-editing");
    });
    c.addEventListener("input", () => {
      src.innerHTML = c.innerHTML; // keep the canonical (save source) current
      mark("hf");
    });
    c.addEventListener("blur", () => {
      c.classList.remove("is-editing");
      editingBand = null;
      // A band created by double-click but left empty is dropped, not saved. Defer the check so
      // moving between page-clones of the same band does not count as leaving.
      if (src.dataset.pending === "1") {
        setTimeout(() => {
          if ((document.activeElement as HTMLElement | null)?.classList.contains("docxedit-hf-clone")) return;
          if (isBandEmpty(src)) {
            if (src === header) header = null;
            else if (src === footer) footer = null;
            src.remove();
            activeEl = doc;
          } else {
            delete src.dataset.pending; // it has content now: keep it
          }
          reflow();
        }, 0);
        return;
      }
      reflow();
    });
    return c;
  };
  // A corner chip on a non-main section's header/footer toggling "link to previous" (shared
  // default vs the section's own band). Lives in the overlay, outside the editable clone.
  const mkLinkChip = (role: "header" | "footer", boundaryEl: HTMLElement, posCss: string): HTMLElement => {
    const linked = !boundaryEl.getAttribute(`data-rdoc-sec${role}key`);
    const c = document.createElement("button");
    c.type = "button";
    c.className = `docxedit-hf-link${linked ? "" : " is-on"}`;
    c.title = linked ? t("sectionUnlink") : t("sectionLink");
    c.style.cssText = posCss;
    c.innerHTML = linked
      ? `<svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M6.5 9.5l3-3M6 5.5L7.5 4a2.5 2.5 0 0 1 3.5 3.5L9.5 9M10 10.5L8.5 12A2.5 2.5 0 0 1 5 8.5L6.5 7"/></svg>`
      : `<svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M6 5.5L7.5 4a2.5 2.5 0 0 1 3.5 3.5L9.5 9M10 10.5L8.5 12A2.5 2.5 0 0 1 5 8.5L6.5 7M2 2l12 12"/></svg>`;
    c.addEventListener("mousedown", (e) => e.preventDefault()); // keep the caret/selection
    c.addEventListener("click", (e) => { e.preventDefault(); toggleSectionBand(boundaryEl, role); });
    return c;
  };
  // Fields (page number / count / table of contents). Clone bands get per-page values; body
  // fields and the TOC are computed from the laid-out positions after pagination.
  const setCloneFields = (el: HTMLElement, page: number, total: number): void => {
    for (const f of Array.from(el.querySelectorAll<HTMLElement>(".docx-field"))) {
      const k = f.getAttribute("data-field");
      // PAGE honours a page-number restart (start at N) and format (roman / letters / decimal).
      const nf = numFmtOf(f.getAttribute("data-field-fmt"));
      if (k === "PAGE") f.textContent = formatPage(page, nf);
      else if (k === "NUMPAGES") f.textContent = formatPageNumber(total, nf);
    }
  };
  // Clone the header and footer variant that applies to page `p` (0-based) into the overlay, with
  // the given positioning. Shared by every paginate path so first/even variants render everywhere.
  const cloneHF = (p: number, total: number, headerCss: string, footerCss: string): void => {
    const hSrc = pickHF("header", p);
    if (hSrc) { const hc = mkClone(hSrc, headerCss, "header"); setCloneFields(hc, p + 1, total); hflayer.appendChild(hc); }
    const fSrc = pickHF("footer", p);
    if (fSrc) { const fc = mkClone(fSrc, footerCss, "footer"); setCloneFields(fc, p + 1, total); hflayer.appendChild(fc); }
  };
  // Computed-field decoration (page numbers, caption sequences, cross-refs, TOC) is its own module.
  const { decorateFields } = setupFields({ doc, scheduleReflow: () => scheduleReflow(), formatPage });

  const repaginateVertical = () => {
    for (const s of Array.from(doc.querySelectorAll(":scope > .docxedit-pagespacer"))) s.remove();
    pagelayer.replaceChildren();
    hflayer.replaceChildren();
    const { left, right } = geometry.margin;
    const contentExtent = geometry.widthPx - left - right; // usable page width along the fill axis
    const pageStep = geometry.widthPx + PAGE_GAP;
    // Header/footer are horizontal bands at the page top/bottom (measured at page width); the
    // body columns fill the height between them.
    measure.style.width = `${geometry.widthPx}px`;
    const { contentTop, contentBottomInset, headerTop, footerTop } = pageInsets();
    doc.style.height = `${geometry.heightPx}px`;
    doc.style.width = ""; // clear any inline width from a prior vertical-columns layout
    doc.style.padding = `${contentTop}px ${right}px ${contentBottomInset}px ${left}px`;
    // Unwrap vertical band wrappers from a prior multi-column vertical layout.
    for (const w of Array.from(doc.querySelectorAll<HTMLElement>(`.${VBAND}`))) {
      while (w.firstChild) doc.insertBefore(w.firstChild, w);
      w.remove();
    }
    for (const el of Array.from(doc.querySelectorAll(".docxedit-pagetop"))) el.classList.remove("docxedit-pagetop");

    const kids = Array.from(doc.children).filter((c) => !c.classList.contains("docxedit-pagespacer")) as HTMLElement[];
    // progression (right-to-left) size: right edge of block i minus right edge of block i+1.
    const rights = kids.map((k) => k.offsetLeft + k.offsetWidth);
    const sizes = kids.map((k, i) => (i < kids.length - 1 ? rights[i]! - rights[i + 1]! : k.offsetWidth));

    // Footnotes: a vertical band along each page's left edge (the end of the right-to-left flow),
    // mirroring the horizontal per-page area. Its thickness (block-axis width) reserves room via the
    // paginator, so body columns stop before it. Notes are measured laid out vertical-rl, at the
    // column height, so the reserve matches how they render.
    const colHeight = geometry.heightPx - contentTop - contentBottomInset;
    const footRefs = footnoteRefs();
    footnotesPerPage = true;
    const kidIdx = new Map(kids.map((k, i) => [k as Node, i]));
    const kidIndexOf = (ref: HTMLElement) => { let n: Node | null = ref; while (n && n.parentNode !== doc) n = n.parentNode; return n ? kidIdx.get(n) ?? -1 : -1; };
    const { fnRow, fnSize } = measureFootnotes(footRefs, true, colHeight);
    const reserveFor = (pob: number[]): number[] => footnoteReserve(footRefs, fnSize, (ref) => { const ki = kidIndexOf(ref); return ki < 0 ? -1 : pob[ki]!; });
    let reserve = footRefs.length ? reserveFor(paginate(sizes, { pageStep, contentHeight: contentExtent }, manualBreaks(kids)).pageOfBlock) : [];
    const { spacerBefore, cardCount, pageOfBlock } = paginate(sizes, { pageStep, contentHeight: contentExtent, reserveOf: (p) => reserve[p] || 0 }, manualBreaks(kids));
    reserve = footRefs.length ? reserveFor(pageOfBlock) : [];
    for (const [idx, w] of spacerBefore) {
      const sp = document.createElement("div");
      sp.className = "docxedit-pagespacer";
      sp.contentEditable = "false";
      sp.setAttribute("aria-hidden", "true");
      sp.style.width = `${w}px`;
      doc.insertBefore(sp, kids[idx]!);
      kids[idx]!.classList.add("docxedit-pagetop");
    }
    for (let p = 0; p < cardCount; p++) {
      const card = document.createElement("div");
      card.className = "docxedit-pagecard";
      card.style.left = "auto";
      card.style.right = `${p * pageStep}px`;
      card.style.top = "0";
      card.style.width = `${geometry.widthPx}px`;
      card.style.height = `${geometry.heightPx}px`;
      pagelayer.appendChild(card);
      const rightPx = p * pageStep;
      cloneHF(p, cardCount, `top:${headerTop}px;right:${rightPx}px;width:${geometry.widthPx}px`, `top:${footerTop}px;right:${rightPx}px;width:${geometry.widthPx}px`);
    }

    // Footnotes: per page, a vertical band at the left edge of the content (just inside the left
    // margin), holding that page's referenced notes with a separator on the body side.
    drawFootnoteAreas(footRefs, fnRow, true, (ref) => { const ki = kidIndexOf(ref); return ki < 0 ? -1 : pageOfBlock[ki]!; },
      (p) => `top:${contentTop}px;right:${p * pageStep + (geometry.widthPx - geometry.margin.left) - (reserve[p] || 0)}px;width:${reserve[p] || 0}px;height:${colHeight}px`);

    page.style.width = `${cardCount * pageStep - PAGE_GAP}px`;
    page.style.minHeight = `${geometry.heightPx}px`;
    decorateFields(cardCount, pageStep, true);
  };

  // Vertical (tategaki) multi-column pagination. CSS multicol does not fragment vertical-rl text
  // into stacked bands, so each "column" is laid out manually: a page is divided into N horizontal
  // bands stacked top-to-bottom, each a vertical-rl region; blocks are bucketed into bands by
  // block-axis (width) overflow, bands fill a page top-down, and pages advance right-to-left. The
  // caret is preserved across the reparent like the column reflow.
  const VBAND = "docxedit-vband";
  const repaginateVerticalColumns = () => {
    const blocks: HTMLElement[] = [];
    for (const child of Array.from(doc.children) as HTMLElement[]) {
      if (child.classList.contains(VBAND)) blocks.push(...(Array.from(child.children) as HTMLElement[]));
      else if (!child.classList.contains("docxedit-pagespacer")) blocks.push(child);
    }
    const sel = window.getSelection();
    let caretBlock: HTMLElement | null = null;
    let caretOffset = 0;
    if (sel && sel.rangeCount) {
      const r = sel.getRangeAt(0);
      const blk = blocks.find((b) => b === r.startContainer || b.contains(r.startContainer));
      if (blk) { caretBlock = blk; caretOffset = charOffsetIn(blk, r.startContainer, r.startOffset); }
    }
    const N = geometry.columns && geometry.columns > 1 ? geometry.columns : 2;
    const gap = geometry.columnGapPx ?? 36;
    const { left, right } = geometry.margin;
    const contentExtent = geometry.widthPx - left - right;
    measure.style.width = `${geometry.widthPx}px`;
    const { contentTop, contentBottomInset, headerTop, footerTop } = pageInsets();
    const contentHeight = geometry.heightPx - contentTop - contentBottomInset;
    const bandHeight = (contentHeight - (N - 1) * gap) / N;
    const pageStep = geometry.widthPx + PAGE_GAP;
    const EPS = 2;

    doc.style.padding = "0";
    pagelayer.replaceChildren();
    hflayer.replaceChildren();
    // A page reserves a strip at its left edge (where the right-to-left flow runs out) for footnotes
    // by narrowing every band on that page; the footnote band fills the freed strip.
    const newBand = (bandWidth: number): HTMLElement => {
      const b = document.createElement("div");
      b.className = VBAND;
      b.style.cssText = `position:absolute;writing-mode:vertical-rl;width:${bandWidth}px;height:${bandHeight}px;overflow:hidden`;
      return b;
    };
    // vertical-rl overflows leftward, so scrollWidth stays equal to clientWidth; detect overflow by
    // the just-added block crossing the band's left edge instead.
    const vOver = (b: HTMLElement, block: HTMLElement): boolean => block.getBoundingClientRect().left < b.getBoundingClientRect().left - EPS;
    const bucketBands = (reserveOf: (bandIndex: number) => number): HTMLElement[] => {
      const bs: HTMLElement[] = [];
      let band = newBand(contentExtent - reserveOf(0));
      doc.appendChild(band);
      bs.push(band);
      for (const block of blocks) {
        band.appendChild(block);
        if (vOver(band, block) && band.children.length > 1) {
          band.removeChild(block);
          band.style.overflow = "clip";
          band = newBand(contentExtent - reserveOf(bs.length));
          doc.appendChild(band);
          bs.push(band);
          band.appendChild(block);
        }
      }
      band.style.overflow = "clip";
      return bs;
    };
    // Two passes when there are footnotes: find each note's page (a page is N consecutive bands),
    // then re-bucket with that page's left-strip reserve applied to every band on it.
    const footRefs = footnoteRefs();
    footnotesPerPage = true;
    const { fnRow, fnSize } = measureFootnotes(footRefs, true, contentHeight);
    const pageOfBand = (bs: HTMLElement[]) => (ref: HTMLElement) => { const i = bs.findIndex((b) => b.contains(ref)); return i < 0 ? -1 : Math.floor(i / N); };
    let bands = bucketBands(() => 0);
    let reserve: number[] = [];
    if (footRefs.length) {
      reserve = footnoteReserve(footRefs, fnSize, pageOfBand(bands));
      bands = bucketBands((i) => reserve[Math.floor(i / N)] || 0);
      reserve = footnoteReserve(footRefs, fnSize, pageOfBand(bands));
    }
    for (const old of Array.from(doc.children) as HTMLElement[]) {
      if ((old.classList.contains(VBAND) && !bands.includes(old)) || old.classList.contains("docxedit-pagespacer")) old.remove();
    }

    const cardCount = Math.ceil(bands.length / N);
    bands.forEach((b, i) => {
      const p = Math.floor(i / N), c = i % N;
      b.style.right = `${p * pageStep + right}px`;
      b.style.top = `${contentTop + c * (bandHeight + gap)}px`;
    });
    doc.style.width = `${cardCount * pageStep - PAGE_GAP}px`;
    doc.style.height = `${geometry.heightPx}px`;
    for (let p = 0; p < cardCount; p++) {
      const card = document.createElement("div");
      card.className = "docxedit-pagecard";
      card.style.left = "auto";
      card.style.right = `${p * pageStep}px`;
      card.style.top = "0";
      card.style.width = `${geometry.widthPx}px`;
      card.style.height = `${geometry.heightPx}px`;
      pagelayer.appendChild(card);
      cloneHF(p, cardCount, `top:${headerTop}px;right:${p * pageStep}px;width:${geometry.widthPx}px`, `top:${footerTop}px;right:${p * pageStep}px;width:${geometry.widthPx}px`);
    }
    // Footnotes: a vertical band down each page's left edge, beside the narrowed text bands.
    drawFootnoteAreas(footRefs, fnRow, true, pageOfBand(bands),
      (p) => `top:${contentTop}px;right:${p * pageStep + right + (contentExtent - (reserve[p] || 0))}px;width:${reserve[p] || 0}px;height:${contentHeight}px`);
    page.style.width = `${cardCount * pageStep - PAGE_GAP}px`;
    page.style.minHeight = `${geometry.heightPx}px`;
    decorateFields(cardCount, pageStep, true);
    if (caretBlock && caretBlock.isConnected) placeCaret(caretBlock, caretOffset);
  };

  // Multi-column pagination: wrap the body's blocks into one balanced multi-column box per
  // page. The browser's own column flow decides where a page fills (a wrapper sized to the page
  // content with column-fill:auto overflows past N columns when full), so the engine only buckets
  // blocks into pages; column-fill:balance then equalises each page's columns. The same block
  // nodes are moved (not cloned), so the caret survives a reparent (saved + restored here).
  const COLPAGE = "docxedit-colpage";
  // The caret's character offset within a block (walking text nodes), so it can be re-placed
  // after the block is reparented into a column wrapper (moving a node drops the live selection).
  const charOffsetIn = (block: Node, container: Node, offset: number): number => {
    if (container.nodeType !== 3) return 0; // element container (empty block): start
    let total = 0;
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    let n: Node | null;
    while ((n = walker.nextNode())) {
      if (n === container) return total + offset;
      total += (n.textContent ?? "").length;
    }
    return total;
  };
  const placeCaret = (block: HTMLElement, target: number): void => {
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    let n: Node | null;
    let acc = 0;
    let last: Node | null = null;
    while ((n = walker.nextNode())) {
      const len = (n.textContent ?? "").length;
      if (acc + len >= target) {
        last = n;
        break;
      }
      acc += len;
      last = n;
    }
    const s = window.getSelection();
    if (!s) return;
    const r = document.createRange();
    if (last) r.setStart(last, Math.min((last.textContent ?? "").length, Math.max(0, target - acc)));
    else r.setStart(block, 0);
    r.collapse(true);
    s.removeAllRanges();
    s.addRange(r);
  };
  const repaginateColumns = () => {
    // Flatten: collect the body's blocks, unwrapping any wrappers from a previous pass.
    const blocks: HTMLElement[] = [];
    for (const child of Array.from(doc.children) as HTMLElement[]) {
      if (child.classList.contains(COLPAGE)) blocks.push(...(Array.from(child.children) as HTMLElement[]));
      else if (!child.classList.contains("docxedit-pagespacer")) blocks.push(child);
    }
    // Remember the caret as a (block, char-offset) pair so it survives the reparent below.
    const sel = window.getSelection();
    let caretBlock: HTMLElement | null = null;
    let caretOffset = 0;
    if (sel && sel.rangeCount) {
      const r = sel.getRangeAt(0);
      const blk = blocks.find((b) => b === r.startContainer || b.contains(r.startContainer));
      if (blk) {
        caretBlock = blk;
        caretOffset = charOffsetIn(blk, r.startContainer, r.startOffset);
      }
    }
    measure.style.width = `${geometry.widthPx}px`;
    const { contentTop, contentBottomInset, headerTop, footerTop } = pageInsets();
    const contentHeight = geometry.heightPx - contentTop - contentBottomInset;
    const contentWidth = geometry.widthPx - geometry.margin.left - geometry.margin.right;
    const pageStep = geometry.heightPx + PAGE_GAP;
    const interPage = contentBottomInset + PAGE_GAP + contentTop; // gap between consecutive wrappers
    doc.dataset.rdocPageStep = String(pageStep);
    doc.dataset.rdocMarginTop = String(geometry.margin.top);
    doc.style.height = ""; // clear any inline height left by a prior vertical layout
    doc.style.padding = `${contentTop}px ${geometry.margin.right}px ${contentBottomInset}px ${geometry.margin.left}px`;

    // A page reserves a bottom strip for its footnotes (border-box padding keeps the wrapper the
    // same outer height, so the fixed page grid stays aligned); the columns then fill above it.
    const newWrapper = (first: boolean, reserve: number): HTMLElement => {
      const w = document.createElement("div");
      w.className = COLPAGE;
      w.style.boxSizing = "border-box";
      w.style.height = `${contentHeight}px`;
      w.style.width = `${contentWidth}px`;
      if (reserve) w.style.paddingBottom = `${reserve}px`;
      w.style.columnFill = "auto"; // column-by-column during bucketing; balanced when finalized
      w.style.overflow = "hidden"; // a scroll container, so scrollWidth reveals the (N+1)th column
      if (!first) w.style.marginTop = `${interPage}px`;
      return w;
    };
    // Finalize a page: balance its columns and switch to overflow:clip. clip clips without being
    // a scroll container, so the browser stops scrolling the wrapper to chase the caret between
    // columns (the bug overflow:hidden caused); caret scrolling then uses the real viewport.
    const finalize = (w: HTMLElement): void => {
      w.style.columnFill = "balance";
      w.style.overflow = "clip";
    };
    const isManual = (el: Element) => el.classList.contains("docx-pagebreak") && el.getAttribute("data-docx-pagebreak") === "manual";

    // Bucket the blocks into page wrappers, each reserving reserveOf(pageIndex) at its bottom for
    // footnotes. Re-bucket without ever detaching a block from the document: each appendChild moves
    // a block straight from its old parent into the new wrapper, so the node holding the caret stays
    // connected and the selection is not collapsed.
    const EPS = 2;
    const bucket = (reserveOf: (i: number) => number): HTMLElement[] =>
      // scrollWidth grows when content spills into an (N+1)th column: this page is full.
      fillBoxes(doc, blocks, (n) => newWrapper(n === 0, reserveOf(n)), (w) => w.scrollWidth > w.clientWidth + EPS, finalize, (i) => isManual(blocks[i]!));
    // Two passes when there are footnotes: the first finds which page each note lands on, the second
    // re-buckets with that page's reserve baked in so the body stops above the footnote strip.
    const footRefs = footnoteRefs();
    footnotesPerPage = true;
    const { fnRow, fnSize } = measureFootnotes(footRefs, false, contentWidth);
    const pageOf = (ws: HTMLElement[]) => (ref: HTMLElement) => ws.findIndex((w) => w.contains(ref));
    let wrappers = bucket(() => 0);
    let reserve: number[] = [];
    if (footRefs.length) {
      reserve = footnoteReserve(footRefs, fnSize, pageOf(wrappers));
      wrappers = bucket((i) => reserve[i] || 0);
      reserve = footnoteReserve(footRefs, fnSize, pageOf(wrappers));
    }
    // Drop every wrapper that is not part of the final layout, plus leftover spacers.
    for (const old of Array.from(doc.children) as HTMLElement[]) {
      if ((old.classList.contains(COLPAGE) && !wrappers.includes(old)) || old.classList.contains("docxedit-pagespacer")) old.remove();
    }

    pagelayer.replaceChildren();
    hflayer.replaceChildren();
    const cardCount = wrappers.length;
    for (let p = 0; p < cardCount; p++) {
      const base = p * pageStep;
      const card = document.createElement("div");
      card.className = "docxedit-pagecard";
      card.style.top = `${base}px`;
      card.style.height = `${geometry.heightPx}px`;
      pagelayer.appendChild(card);
      cloneHF(p, cardCount, `top:${base + headerTop}px;left:0;width:100%`, `top:${base + footerTop}px;left:0;width:100%`);
    }
    // Footnotes: a full-width area below all columns, just above the footer, on each page.
    drawFootnoteAreas(footRefs, fnRow, false, pageOf(wrappers),
      (p) => `top:${p * pageStep + (geometry.heightPx - contentBottomInset) - (reserve[p] || 0)}px;left:${geometry.margin.left}px;width:${contentWidth}px`);
    page.style.minHeight = `${cardCount * pageStep - PAGE_GAP}px`;
    decorateFields(cardCount, pageStep, false);
    if (geometry.lineNumbers) {
      const pageOfBlock = new Map<HTMLElement, number>();
      wrappers.forEach((w, i) => { for (const c of Array.from(w.children) as HTMLElement[]) pageOfBlock.set(c, i); });
      drawLineNumbers([...pageOfBlock.keys()], (b) => pageOfBlock.get(b) ?? 0, boxLeftOf());
    }
    if (caretBlock && caretBlock.isConnected) placeCaret(caretBlock, caretOffset);
  };

  // Per-section pagination: a document with mid-document section breaks can mix page sizes /
  // orientation / margins / columns. Each section's blocks are bucketed into editable page boxes
  // sized to that section (the box overflows when full, by height for one column or by the
  // (N+1)th column for several), and the boxes are centred + stacked. The caret is preserved as
  // a (block, char-offset) pair across the reparent, like the column reflow.
  const SECPAGE = "docxedit-secpage";
  const docGeom = (): SecGeom => ({ w: geometry.widthPx, h: geometry.heightPx, mt: geometry.margin.top, mr: geometry.margin.right, mb: geometry.margin.bottom, ml: geometry.margin.left, cols: geometry.columns, colGap: geometry.columnGapPx, vertical: geometry.vertical, rtl: geometry.rtl, pageBorder: geometry.pageBorder, pageNumStart: geometry.pageNumStart, pageNumFormat: geometry.pageNumFormat, lineNumbers: geometry.lineNumbers, lineNumberInterval: geometry.lineNumberInterval, lineNumberRestart: geometry.lineNumberRestart, lineNumberStart: geometry.lineNumberStart, pageVAlign: geometry.pageVAlign, start: geometry.start, colSep: geometry.colSep, colWidths: geometry.colWidths, colSpaces: geometry.colSpaces, gutter: geometry.gutter, hdrDist: geometry.headerFromPx, ftrDist: geometry.footerFromPx });
  // Resolve a section's geometry from its (possibly partial) JSON: size + margins fall back to the
  // document, but section-specific fields (columns, direction) are taken only from the section, so
  // a section that omits them does NOT inherit the document's columns / writing direction.
  const mergeSecGeom = (j: Partial<SecGeom>): SecGeom => {
    const d = docGeom();
    return { w: j.w ?? d.w, h: j.h ?? d.h, mt: j.mt ?? d.mt, mr: j.mr ?? d.mr, mb: j.mb ?? d.mb, ml: j.ml ?? d.ml, cols: j.cols, colGap: j.colGap, vertical: j.vertical, rtl: j.rtl, pageBorder: j.pageBorder, pageNumStart: j.pageNumStart, pageNumFormat: j.pageNumFormat, lineNumbers: j.lineNumbers ?? d.lineNumbers, lineNumberInterval: j.lineNumberInterval ?? d.lineNumberInterval, lineNumberRestart: j.lineNumberRestart ?? d.lineNumberRestart, lineNumberStart: j.lineNumberStart ?? d.lineNumberStart, pageVAlign: j.pageVAlign, start: j.start, colSep: j.colSep, colWidths: j.colWidths, colSpaces: j.colSpaces, gutter: j.gutter, hdrDist: j.hdrDist ?? d.hdrDist, ftrDist: j.ftrDist ?? d.ftrDist };
  };
  const repaginateSections = () => {
    const blocks: HTMLElement[] = [];
    const collect = (parent: HTMLElement) => {
      for (const c of Array.from(parent.children) as HTMLElement[]) {
        if (c.classList.contains(VBAND)) collect(c); // descend vertical band wrappers to the real blocks
        else blocks.push(c);
      }
    };
    for (const child of Array.from(doc.children) as HTMLElement[]) {
      if (child.classList.contains(SECPAGE)) collect(child);
      else if (!child.classList.contains("docxedit-pagespacer")) blocks.push(child);
    }
    const sel = window.getSelection();
    let caretBlock: HTMLElement | null = null;
    let caretOffset = 0;
    if (sel && sel.rangeCount) {
      const r = sel.getRangeAt(0);
      const blk = blocks.find((b) => b === r.startContainer || b.contains(r.startContainer));
      if (blk) {
        caretBlock = blk;
        caretOffset = charOffsetIn(blk, r.startContainer, r.startOffset);
      }
    }
    // Segment into sections. Two conventions: docx marks the LAST paragraph of a section
    // (data-rdoc-secbreak = that section's geometry); odt marks the FIRST paragraph of a new
    // section (data-rdoc-secstart = the new section's geometry). The leading run uses the
    // document geometry.
    const parseGeom = (s: string | null): SecGeom => {
      try { return mergeSecGeom(JSON.parse(s ?? "")); } catch { return docGeom(); }
    };
    // Each section resolves its own header/footer source band: a keyed per-section band when its
    // boundary paragraph names one (data-rdoc-sec*key), else the document default. Distinct
    // sections therefore edit + save distinct header/footer parts.
    const resolveBand = (key: string | null, fallback: HTMLElement | null): HTMLElement | null =>
      key && secBands.has(key) ? secBands.get(key)!.el : fallback;
    // boundaryEl is the paragraph carrying the section's keys (null for the main section, which
    // has no break and inherits the document header/footer + cannot toggle its link).
    type Section = { blocks: HTMLElement[]; geom: SecGeom; headerEl: HTMLElement | null; footerEl: HTMLElement | null; boundaryEl: HTMLElement | null };
    const sections: Section[] = [];
    let run: HTMLElement[] = [];
    let runGeom = docGeom();
    let runHKey: string | null = null;
    let runFKey: string | null = null;
    let runBoundary: HTMLElement | null = null;
    const pushRun = () => {
      if (run.length) sections.push({ blocks: run, geom: runGeom, headerEl: resolveBand(runHKey, header), footerEl: resolveBand(runFKey, footer), boundaryEl: runBoundary });
      run = [];
    };
    for (const b of blocks) {
      const start = b.getAttribute("data-rdoc-secstart");
      if (start) {
        pushRun(); // close the previous run with its own keys
        runGeom = parseGeom(start); // this block begins a section with this geometry
        runHKey = b.getAttribute("data-rdoc-secheaderkey");
        runFKey = b.getAttribute("data-rdoc-secfooterkey");
        runBoundary = b; // leading convention: the section starts here
      }
      run.push(b);
      const brk = b.getAttribute("data-rdoc-secbreak");
      if (brk) {
        // Trailing convention: this block ends the section and carries its keys.
        sections.push({ blocks: run, geom: parseGeom(brk), headerEl: resolveBand(b.getAttribute("data-rdoc-secheaderkey"), header), footerEl: resolveBand(b.getAttribute("data-rdoc-secfooterkey"), footer), boundaryEl: b });
        run = [];
        runGeom = docGeom();
        runHKey = null;
        runFKey = null;
        runBoundary = null;
      }
    }
    pushRun();

    const maxW = Math.max(geometry.widthPx, ...sections.map((s) => s.geom.w));
    pagelayer.replaceChildren();
    hflayer.replaceChildren();
    page.style.width = `${maxW}px`;
    doc.style.cssText = `display:flex;flex-direction:column;align-items:center;gap:${PAGE_GAP}px;padding:0`;

    const EPS = 2;
    // A section reserves space at its top/bottom for its header/footer band (0 when absent/empty)
    // so the body does not overlap them.
    const bandH = (el: HTMLElement | null, contentWidth: number): number => {
      if (!el || isBandEmpty(el)) return 0;
      measure.style.width = `${contentWidth}px`;
      return el.offsetHeight;
    };
    // The page's side margins: the gutter joins the inside margin, which mirrored margins put on
    // the right of an even page (page index p is 0-based, so odd p is an even page).
    const sides = (g: SecGeom, p: number): { l: number; r: number } => {
      let l = g.ml + (g.gutter ?? 0), r = g.mr;
      if (geometry.mirrorMargins && p % 2 === 1) [l, r] = [r, l];
      return { l, r };
    };
    // Body insets: Word puts the header at its distance from the edge and the body below both.
    const padTop = (g: SecGeom, hH: number): number => (g.hdrDist != null && hH ? Math.max(g.mt, g.hdrDist + hH) : g.mt + hH);
    const padBottom = (g: SecGeom, fH: number): number => (g.ftrDist != null && fH ? Math.max(g.mb, g.ftrDist + fH) : g.mb + fH);
    // `contH` > 0: the box continues the page above it (a continuous section), this tall.
    const newBox = (g: SecGeom, hH: number, fH: number, plain = false, reserve = 0, p = 0, contH = 0): HTMLElement => {
      const b = document.createElement("div");
      b.className = SECPAGE;
      if (contH) b.classList.add("is-cont");
      b.style.width = `${g.w}px`;
      b.style.height = `${contH || g.h}px`;
      b.style.boxSizing = "border-box";
      // Reserve header/footer space, plus the footnote strip at the block-axis end: the bottom for a
      // horizontal section, the left edge for a vertical one (where its right-to-left flow runs out).
      const { l, r } = sides(g, p);
      const padB = padBottom(g, fH) + (g.vertical ? 0 : reserve);
      const padL = l + (g.vertical ? reserve : 0);
      b.style.padding = `${contH ? 0 : padTop(g, hH)}px ${r}px ${padB}px ${padL}px`;
      b.setAttribute("data-rdoc-secgeom", JSON.stringify(g)); // for the per-page ruler
      b.style.overflow = "hidden"; // a scroll container during bucketing; clipped on finalize
      if (plain) return b; // a frame holding manually-laid bands (vertical multi-column)
      if (g.vertical) b.style.writingMode = "vertical-rl"; // tategaki section: text fills top-down, rl
      else if (g.rtl) b.style.direction = "rtl";
      if (g.cols && g.cols > 1) {
        b.style.columnCount = String(g.cols);
        b.style.columnGap = `${g.colGap ?? 36}px`;
        b.style.columnFill = "auto";
        if (g.colSep) b.style.columnRule = "1px solid #000";
      }
      return b;
    };
    type BoxMeta = { box: HTMLElement; g: SecGeom; hH: number; fH: number; headerEl: HTMLElement | null; footerEl: HTMLElement | null; boundaryEl: HTMLElement | null; page?: number; cont?: boolean };
    // Vertical + multi-column section: lay N vertical-rl bands stacked in each page box (CSS multicol
    // does not fragment vertical text), bucketing blocks by block-axis overflow like the columns path.
    // `reserveOf(boxIndex)` narrows the bands to leave the page's left footnote strip free.
    const layoutVCols = (sec: Section, cw: number, hH: number, fH: number, meta: Omit<BoxMeta, "box">, boxMeta: BoxMeta[], reserveOf: (i: number) => number): void => {
      const g = sec.geom, N = g.cols!, gap = g.colGap ?? 36;
      const bandHeight = (g.h - (g.mt + hH) - (g.mb + fH) - (N - 1) * gap) / N;
      const mkBand = (slot: number, bandWidth: number): HTMLElement => {
        const w = document.createElement("div");
        w.className = VBAND;
        w.style.cssText = `writing-mode:vertical-rl;width:${bandWidth}px;height:${bandHeight}px;overflow:hidden${slot < N - 1 ? `;margin-bottom:${gap}px` : ""}`;
        return w;
      };
      let reserve = reserveOf(boxMeta.length);
      let box = newBox(g, hH, fH, true, reserve);
      box.style.overflow = "clip";
      doc.appendChild(box);
      boxMeta.push({ box, ...meta });
      // vertical-rl overflows leftward, so scrollWidth stays equal to clientWidth; detect overflow
      // by the just-added block crossing the band's left edge instead.
      const vOver = (b: HTMLElement, block: HTMLElement): boolean => block.getBoundingClientRect().left < b.getBoundingClientRect().left - EPS;
      let slot = 0, band = mkBand(0, cw - reserve);
      box.appendChild(band);
      for (const block of sec.blocks) {
        band.appendChild(block);
        if (vOver(band, block) && band.children.length > 1) {
          band.removeChild(block);
          band.style.overflow = "clip";
          if (++slot >= N) { reserve = reserveOf(boxMeta.length); box = newBox(g, hH, fH, true, reserve); box.style.overflow = "clip"; doc.appendChild(box); boxMeta.push({ box, ...meta }); slot = 0; }
          band = mkBand(slot, cw - reserve);
          box.appendChild(band);
          band.appendChild(block);
        }
      }
      band.style.overflow = "clip";
    };
    // Unequal columns (CSS multicol has only equal ones): N bands side by side in each page box,
    // each its own width, filled in turn by height overflow; a separator line is painted between.
    const layoutHCols = (sec: Section, hH: number, fH: number, meta: Omit<BoxMeta, "box">, boxMeta: BoxMeta[], reserveOf: (i: number) => number, firstPage: number, contH: number): void => {
      const g = sec.geom, N = g.cols!, widths = g.colWidths!;
      const space = (i: number) => g.colSpaces?.[i] ?? g.colGap ?? 36;
      const mkBox = (n: number): HTMLElement => {
        const cont = n === 0 && contH > 0;
        const b = newBox(g, hH, fH, true, reserveOf(boxMeta.length), cont ? firstPage - 1 : firstPage + n - (contH ? 1 : 0), cont ? contH : 0);
        b.style.display = "flex";
        b.style.alignItems = "stretch";
        if (g.rtl) b.style.flexDirection = "row-reverse";
        if (g.colSep) {
          // One 1px line centred in each gap, over the band height.
          const lines: string[] = [];
          let x = 0;
          for (let i = 0; i < N - 1; i++) { x += widths[i]!; lines.push(`${x + space(i) / 2}px`); x += space(i); }
          b.style.backgroundImage = lines.map(() => "linear-gradient(#000,#000)").join(",");
          b.style.backgroundSize = lines.map(() => "1px calc(100% - var(--pt) - var(--pb))").join(",");
          b.style.backgroundPosition = lines.map((lx) => `calc(${b.style.paddingLeft} + ${lx}) var(--pt)`).join(",");
          b.style.setProperty("--pt", b.style.paddingTop);
          b.style.setProperty("--pb", b.style.paddingBottom);
          b.style.backgroundRepeat = "no-repeat";
        }
        doc.appendChild(b);
        boxMeta.push({ box: b, ...meta });
        return b;
      };
      const mkBand = (box: HTMLElement, slot: number): HTMLElement => {
        const w = document.createElement("div");
        w.className = VBAND;
        w.style.cssText = `flex:none;width:${widths[slot]}px;overflow:hidden${slot < N - 1 ? `;margin-${g.rtl ? "left" : "right"}:${space(slot)}px` : ""}`;
        box.appendChild(w);
        return w;
      };
      let n = 0, slot = 0;
      let box = mkBox(n), band = mkBand(box, 0);
      for (const block of sec.blocks) {
        band.appendChild(block);
        const brk = block.previousElementSibling?.querySelector?.(".docx-colbreak") ?? null;
        if ((band.scrollHeight > band.clientHeight + EPS && band.children.length > 1) || (brk && band.children.length > 1)) {
          band.removeChild(block);
          band.style.overflow = "clip";
          if (++slot >= N) { box = mkBox(++n); slot = 0; }
          band = mkBand(box, slot);
          band.appendChild(block);
        }
      }
      band.style.overflow = "clip";
    };
    const finalize = (b: HTMLElement, g: SecGeom): void => {
      b.style.overflow = "clip";
      if (g.cols && g.cols > 1) b.style.columnFill = "balance";
    };
    // A vertical or multi-column box fills along the block axis (width); a plain box fills by height.
    const overflowed = (b: HTMLElement, g: SecGeom): boolean =>
      g.vertical || (g.cols && g.cols > 1) ? b.scrollWidth > b.clientWidth + EPS : b.scrollHeight > b.clientHeight + EPS;

    // Bucket every section into its page boxes, each reserving reserveOf(boxIndex) for footnotes.
    // How far down a box its content reaches, in unscaled px from the box's top edge.
    const usedHeight = (box: HTMLElement): number => {
      const r = box.getBoundingClientRect();
      const z = box.offsetHeight ? r.height / box.offsetHeight || 1 : 1;
      let bottom = 0;
      // Manual column bands span the box, so measure what they hold.
      const kids = Array.from(box.children).flatMap((c) => (c.classList.contains(VBAND) ? Array.from(c.children) : [c])) as HTMLElement[];
      for (const c of kids) bottom = Math.max(bottom, (c.getBoundingClientRect().bottom - r.top) / z + (parseFloat(getComputedStyle(c).marginBottom) || 0));
      return Math.ceil(bottom);
    };
    const buildBoxes = (reserveOf: (i: number) => number): BoxMeta[] => {
      const boxMeta: BoxMeta[] = [];
      // Park every block out of layout first: loose blocks are flex items of the doc, and each
      // overflow check would otherwise lay out all of them again.
      const park = document.createElement("div");
      park.style.display = "none";
      doc.appendChild(park);
      for (const sec of sections) for (const b of sec.blocks) park.appendChild(b);
      let pages = 0; // physical pages laid so far
      sections.forEach((sec, si) => {
        const g = sec.geom;
        const cw = g.w - g.ml - g.mr - (g.gutter ?? 0);
        const hH = bandH(sec.headerEl, cw);
        const fH = bandH(sec.footerEl, cw);
        const meta = { g, hH, fH, headerEl: sec.headerEl, footerEl: sec.footerEl, boundaryEl: sec.boundaryEl };
        const prev = boxMeta[boxMeta.length - 1];
        // A continuous section goes on under the section before it, on the same page, when the
        // page size matches and there is room; it starts a page otherwise, as Word does.
        let contH = 0;
        if (si > 0 && g.start === "continuous" && prev && prev.box.children.length && !g.vertical && !prev.g.vertical && prev.g.w === g.w && prev.g.h === g.h) {
          const used = usedHeight(prev.box);
          const room = g.h - used - padBottom(g, fH);
          if (used > 0 && room > 48) {
            prev.box.style.height = `${used}px`;
            prev.box.style.paddingBottom = "0px";
            if (prev.box.style.getPropertyValue("--pb")) prev.box.style.setProperty("--pb", "0px");
            prev.box.classList.add("is-cont-top");
            if (prev.g.cols && prev.g.cols > 1) prev.box.style.columnFill = "balance";
            contH = g.h - used;
          }
        }
        // An odd / even page section adds a blank page when the next page has the other parity.
        if (!contH && si > 0 && prev && (g.start === "oddPage" || g.start === "evenPage") && ((pages + 1) % 2 === 1) !== (g.start === "oddPage")) {
          const blank = newBox(prev.g, prev.hH, prev.fH, true, 0, pages);
          blank.classList.add("is-blank");
          doc.appendChild(blank);
          boxMeta.push({ ...prev, box: blank, page: pages, cont: false });
          pages++;
        }
        if (g.vertical && (g.cols ?? 0) > 1) {
          const from = boxMeta.length;
          layoutVCols(sec, cw, hH, fH, meta, boxMeta, reserveOf);
          for (let i = from; i < boxMeta.length; i++) boxMeta[i]!.page = pages++;
          return;
        }
        if (!g.vertical && (g.cols ?? 0) > 1 && g.colWidths?.length === g.cols) {
          const from = boxMeta.length;
          layoutHCols(sec, hH, fH, meta, boxMeta, reserveOf, pages, contH);
          for (let i = from; i < boxMeta.length; i++) { const cont = i === from && contH > 0; boxMeta[i]!.cont = cont; boxMeta[i]!.page = cont ? pages - 1 : pages++; }
          return;
        }
        const pageOf = (n: number) => (contH ? pages - 1 + n : pages + n);
        const boxes = fillBoxes(doc, sec.blocks, (n) => newBox(g, hH, fH, false, reserveOf(boxMeta.length + n), pageOf(n), n === 0 ? contH : 0), (b) => overflowed(b, g), (b) => finalize(b, g));
        boxes.forEach((box, n) => boxMeta.push({ box, ...meta, page: pageOf(n), cont: n === 0 && contH > 0 }));
        pages += boxes.length - (contH ? 1 : 0);
      });
      park.remove();
      return boxMeta;
    };
    // Two passes when there are footnotes: bucket once to find each note's box (measuring it at that
    // box's content extent and direction), then re-bucket with each box's reserve baked into its
    // padding so the body stops before the footnote strip.
    const footRefs = footnoteRefs();
    footnotesPerPage = true;
    const colHeightOf = (m: BoxMeta) => m.g.h - (m.g.mt + m.hH) - (m.g.mb + m.fH);
    const boxIndexOf = (bm: BoxMeta[]) => (ref: HTMLElement) => bm.findIndex((m) => m.box.contains(ref));
    const fnRow = new Map<string, HTMLElement>();
    const fnSize = new Map<string, number>();
    let boxMeta = buildBoxes(() => 0);
    let reserve: number[] = [];
    if (footRefs.length) {
      boxMeta.forEach((m) => {
        const refs = footRefs.filter((fr) => m.box.contains(fr.ref));
        if (!refs.length) return;
        const meas = measureFootnotes(refs, !!m.g.vertical, m.g.vertical ? colHeightOf(m) : m.g.w - m.g.ml - m.g.mr);
        for (const [id, row] of meas.fnRow) fnRow.set(id, row);
        for (const [id, sz] of meas.fnSize) fnSize.set(id, sz);
      });
      reserve = footnoteReserve(footRefs, fnSize, boxIndexOf(boxMeta));
      boxMeta = buildBoxes((i) => reserve[i] || 0);
      reserve = footnoteReserve(footRefs, fnSize, boxIndexOf(boxMeta));
    }
    for (const old of Array.from(doc.children) as HTMLElement[]) {
      if ((old.classList.contains(SECPAGE) && !boxMeta.some((m) => m.box === old)) || old.classList.contains(VBAND) || old.classList.contains("docxedit-pagespacer")) old.remove();
    }
    // Header/footer clones, positioned over each section box (page-numbered cumulatively). Each box
    // clones its own section's bands; a non-main section also gets a corner chip to link/unlink.
    const dx = doc.offsetLeft, dy = doc.offsetTop;
    const total = boxMeta.filter((m) => !m.cont).length;
    // Read every box position before adding clones: interleaving forced a layout per box.
    const boxPos = boxMeta.map((m) => ({ left: m.box.offsetLeft, top: m.box.offsetTop }));
    boxMeta.forEach(({ g, hH, fH, headerEl, footerEl, boundaryEl, page: pg, cont }, bi) => {
      if (cont) return; // the page's header and footer come from the box that starts it
      const i = pg ?? bi; // the cumulative 0-based page index
      const { l, r } = sides(g, i);
      const cw = g.w - l - r;
      const box = { offsetLeft: boxPos[bi]!.left, offsetTop: boxPos[bi]!.top };
      const left = dx + box.offsetLeft + l;
      // A section using the document default gets the first/even variant for its page; a section with
      // its own band keeps it.
      const hSrc = headerEl === header ? pickHF("header", i) : headerEl;
      const fSrc = footerEl === footer ? pickHF("footer", i) : footerEl;
      if (hSrc && !isBandEmpty(hSrc)) {
        const top = dy + box.offsetTop + (g.hdrDist != null && hH ? g.hdrDist : g.mt);
        const hc = mkClone(hSrc, `top:${top}px;left:${left}px;width:${cw}px`, "header", boundaryEl ?? undefined);
        setCloneFields(hc, i + 1, total);
        hflayer.appendChild(hc);
        if (boundaryEl) hflayer.appendChild(mkLinkChip("header", boundaryEl, `top:${top}px;left:${left + cw - 18}px`));
      }
      if (fSrc && !isBandEmpty(fSrc)) {
        const top = dy + box.offsetTop + g.h - (g.ftrDist != null && fH ? g.ftrDist : g.mb) - fH;
        const fc = mkClone(fSrc, `top:${top}px;left:${left}px;width:${cw}px`, "footer", boundaryEl ?? undefined);
        setCloneFields(fc, i + 1, total);
        hflayer.appendChild(fc);
        if (boundaryEl) hflayer.appendChild(mkLinkChip("footer", boundaryEl, `top:${top}px;left:${left + cw - 18}px`));
      }
    });
    // Footnotes: per section box, an area at its block-axis end (bottom for a horizontal section,
    // a left band for a vertical one), holding the notes whose references land in that box.
    boxMeta.forEach((m, i) => {
      const refs = footRefs.filter((fr) => m.box.contains(fr.ref));
      if (!refs.length) return;
      const g = m.g, sd = sides(g, m.page ?? i), cw = g.w - sd.l - sd.r, left = dx + boxPos[i]!.left + sd.l, top = boxPos[i]!.top;
      const area = document.createElement("div");
      area.className = g.vertical ? "docxedit-fnarea is-vertical" : "docxedit-fnarea";
      area.style.cssText = g.vertical
        ? `top:${dy + top + g.mt + m.hH}px;left:${left}px;width:${reserve[i] || 0}px;height:${colHeightOf(m)}px;${noteAreaCss}`
        : `top:${dy + top + g.h - g.mb - m.fH - (reserve[i] || 0)}px;left:${left}px;width:${cw}px;${noteAreaCss}`;
      for (const fr of refs) { const row = fnRow.get(fr.id); if (row) area.appendChild(row); }
      hflayer.appendChild(area);
    });
    page.style.minHeight = "";
    decorateFields(0, 0, false); // refresh field text (page-number fields show no count here)
    // Line numbers for horizontal sections that enable them, counted page by page (box by box).
    const numbered = new Map<HTMLElement, number>();
    boxMeta.forEach((m, i) => { if (m.g.lineNumbers && !m.g.vertical) for (const c of Array.from(m.box.children) as HTMLElement[]) numbered.set(c, i); });
    if (numbered.size) drawLineNumbers([...numbered.keys()], (b) => numbered.get(b) ?? 0, boxLeftOf());
    if (caretBlock && caretBlock.isConnected) placeCaret(caretBlock, caretOffset);
  };

  // Line numbers in the margin, for the single-column horizontal layout. Counts every wrapped line
  // (via line-box rects), shows one every `interval`, optionally restarting each page. Other layouts
  // (sections / vertical / columns) round-trip the setting but do not render the numbers.
  // Numbers beside each column / section box: left of the block's own box, less its indent.
  const boxLeftOf = (): ((b: HTMLElement) => number) => {
    const pr = page.getBoundingClientRect();
    const z = page.offsetWidth ? pr.width / page.offsetWidth : 1;
    return (b) => (b.getBoundingClientRect().left - pr.left) / (z || 1) - (parseFloat(getComputedStyle(b).marginLeft) || 0) - 36;
  };
  // `pageAt` gives the page a line at y (page px) is on; `leftOf` the x of a block's number, when
  // numbers follow each column or section box rather than the page's left margin.
  const drawLineNumbers = (kids: HTMLElement[], pageAt: (block: HTMLElement, y: number) => number, leftOf?: (block: HTMLElement) => number): void => {
    const interval = Math.max(1, Math.round(geometry.lineNumberInterval ?? 1));
    const start = geometry.lineNumberStart ?? 1;
    const perPage = geometry.lineNumberRestart === "newPage";
    const pageRect = page.getBoundingClientRect();
    const z = page.offsetWidth ? pageRect.width / page.offsetWidth : 1;
    if (!z) return;
    const rtl = !isVertical() && caps.verticalText && !!geometry.rtl;
    const layer = document.createElement("div");
    layer.className = "docxedit-linenumbers";
    layer.setAttribute("aria-hidden", "true");
    const range = document.createRange();
    let n = start, curPage = -1;
    for (const block of kids) {
      if (block.classList.contains("docxedit-pagespacer") || block.classList.contains("docx-pagebreak")) continue;
      const left = leftOf ? leftOf(block) : rtl ? geometry.widthPx - geometry.margin.right + 8 : geometry.margin.left - 36;
      range.selectNodeContents(block);
      const tops: number[] = [];
      // A page break inside the block is a spacer, not a line.
      const gaps = Array.from(block.querySelectorAll(".docxedit-pagespacer")).map((g) => g.getBoundingClientRect());
      for (const r of Array.from(range.getClientRects())) {
        if (r.height <= 1 || gaps.some((g) => Math.abs(g.top - r.top) < 1 && Math.abs(g.height - r.height) < 1)) continue;
        const yU = (r.top - pageRect.top) / z;
        if (!tops.some((y) => Math.abs(y - yU) < 4)) tops.push(yU); // collapse inline fragments to one line
      }
      for (const yU of tops) {
        const pg = pageAt(block, yU);
        if (perPage && pg !== curPage) { n = start; curPage = pg; }
        if (n % interval === 0) {
          const lab = document.createElement("div");
          lab.className = "docxedit-linenumber";
          lab.textContent = String(n);
          lab.style.top = `${yU}px`;
          lab.style.left = `${left}px`;
          layer.appendChild(lab);
        }
        n++;
      }
    }
    hflayer.appendChild(layer);
  };

  const repaginate = () => {
    if (destroyed || typeof document === "undefined") return; // fired after teardown
    if (!paginated || editingBand) return;
    footnotesPerPage = false; // only the single-section path places footnotes per page
    mergeSplitTables(doc); // undo a prior table split so every path measures whole tables
    // Sections, and pages whose margins or columns differ page to page or column to column, lay out
    // in per-page boxes.
    const boxed = !geometry.vertical && (!!geometry.gutter || (!!geometry.mirrorMargins && geometry.margin.left !== geometry.margin.right) || ((geometry.columns ?? 0) > 1 && !!geometry.colWidths));
    if (boxed || doc.querySelector("[data-rdoc-secbreak], [data-rdoc-secstart]")) return repaginateSections();
    if (isVertical()) return (geometry.columns ?? 0) > 1 ? repaginateVerticalColumns() : repaginateVertical();
    // Unwrap any vertical band wrappers left by a prior vertical-columns layout + reset doc sizing.
    for (const w of Array.from(doc.querySelectorAll<HTMLElement>(`.${VBAND}`))) {
      while (w.firstChild) doc.insertBefore(w.firstChild, w);
      w.remove();
    }
    doc.style.width = "";
    // Leaving the per-page boxes (a section or gutter removed): flatten them first.
    for (const w of Array.from(doc.querySelectorAll<HTMLElement>(`:scope > .${SECPAGE}`))) {
      while (w.firstChild) doc.insertBefore(w.firstChild, w);
      w.remove();
    }
    if ((geometry.columns ?? 0) > 1) return repaginateColumns();
    // Single column: unwrap any column/section wrappers left by a previous layout (e.g. after a
    // page-setup change drops the column count back to 1) so the blocks are flat again.
    for (const w of Array.from(doc.querySelectorAll<HTMLElement>(`.${COLPAGE}, .${SECPAGE}`))) {
      while (w.firstChild) doc.insertBefore(w.firstChild, w);
      w.remove();
    }
    for (const s of Array.from(doc.querySelectorAll(":scope > .docxedit-pagespacer"))) s.remove();
    removeInnerSpacers(doc);
    pagelayer.replaceChildren();
    hflayer.replaceChildren();

    // measure header/footer at full page width (their own padding provides the margins)
    measure.style.width = `${geometry.widthPx}px`;
    const { contentTop, contentBottomInset, headerTop, footerTop } = pageInsets();
    const contentHeight = geometry.heightPx - contentTop - contentBottomInset;
    const pageStep = geometry.heightPx + PAGE_GAP;
    // Floats placed from the page find their page's top from these.
    doc.dataset.rdocPageStep = String(pageStep);
    doc.dataset.rdocMarginTop = String(geometry.margin.top);

    // place the body inside each page's content box (overrides the CSS-var padding)
    doc.style.height = ""; // clear any inline height left by a prior vertical layout
    doc.style.padding = `${contentTop}px ${geometry.margin.right}px ${contentBottomInset}px ${geometry.margin.left}px`;

    // clear the previous page-top markers so they don't skew this measurement
    for (const el of Array.from(doc.querySelectorAll(".docxedit-pagetop"))) el.classList.remove("docxedit-pagetop");

    // delta of offsetTop captures each block's height plus its collapsed inter-block margin
    const measureKids = () => {
      const ks = Array.from(doc.children).filter((c) => !c.classList.contains("docxedit-pagespacer")) as HTMLElement[];
      const ts = ks.map((k) => k.offsetTop);
      const hs = ks.map((k, i) => (i < ks.length - 1 ? ts[i + 1]! - ts[i]! : k.offsetHeight));
      return { ks, hs };
    };
    // honor explicit page breaks. A manual break renders either as its own marker element
    // (break before the next block) or inside a block (break before that block).
    const isManualMarker = (el: Element) =>
      el.classList.contains("docx-pagebreak") && el.getAttribute("data-docx-pagebreak") === "manual";
    const forceBreaksOf = (ks: HTMLElement[]) => {
      const set = new Set<number>();
      ks.forEach((k, i) => {
        if (isManualMarker(k)) { if (i + 1 < ks.length) set.add(i + 1); }
        else if (i > 0 && k.querySelector('.docx-pagebreak[data-docx-pagebreak="manual"]')) set.add(i);
      });
      return set;
    };

    let { ks: kids, hs: heights } = measureKids();
    // Tables taller than a page are split at row boundaries so a break lands between rows. A
    // positioning pass (tables whole) tells us how much room is left on the page each tall
    // table starts on, so its first fragment fills that space before continuing on the next.
    const tallBlocks = kids.filter((k) => (k.tagName === "TABLE" || k.classList.contains("docx-field-toc")) && k.offsetHeight > contentHeight + 2);
    if (tallBlocks.length) {
      // Position the tall blocks as if they were zero-height, so paginate reports where each
      // one's top naturally lands (an oversized whole block would otherwise be bumped to the
      // next page top, reporting offset 0 and losing the room left on its starting page).
      const posHeights = heights.map((h, i) => (tallBlocks.includes(kids[i]!) ? 0 : h));
      const pre = paginate(posHeights, { pageStep, contentHeight }, forceBreaksOf(kids));
      const firstBudget = new Map<HTMLElement, number>();
      kids.forEach((k, i) => { if (tallBlocks.includes(k)) firstBudget.set(k, contentHeight - pre.offsetInPage[i]!); });
      splitTallTables(doc, contentHeight, firstBudget);
      ({ ks: kids, hs: heights } = measureKids());
    }
    const forceBreakBefore = forceBreaksOf(kids);
    const keepWithNext = keepSet(kids);
    // A table still taller than a page is one row Word would split: it runs on from where it starts.
    const flowOver = new Set<number>();
    kids.forEach((k, i) => { if (k.tagName === "TABLE" && heights[i]! > contentHeight + 2) flowOver.add(i); });

    // Footnotes: measure each referenced footnote body at content width, then reserve that space at
    // the bottom of the page its reference lands on (paginate accounts for it). Endnotes go to the
    // doc-end notes area (renderNotes), not per page.
    const cw = geometry.widthPx - geometry.margin.left - geometry.margin.right;
    const footRefs = footnoteRefs();
    footnotesPerPage = true;
    const kidIndexOf = (ref: HTMLElement) => kids.findIndex((k) => k.contains(ref));
    const { fnRow, fnSize } = measureFootnotes(footRefs, false, cw);
    const reserveFor = (pob: number[]): number[] => footnoteReserve(footRefs, fnSize, (ref) => { const ki = kidIndexOf(ref); return ki < 0 ? -1 : pob[ki]!; });
    // Paragraphs and lists break at line / item boundaries instead of moving whole to the next page.
    const zoomNow = page.offsetWidth ? page.getBoundingClientRect().width / page.offsetWidth : 1;
    const splitter = createSplitter(kids, zoomNow || 1);
    const splitAt = splitter.splitAt;
    let reserve = footRefs.length ? reserveFor(paginate(heights, { pageStep, contentHeight, keepWithNext, splitAt, flowOver }, forceBreakBefore).pageOfBlock) : [];
    const { spacerBefore, cardCount, pageOfBlock, splits, usedOfPage, pageStart } = paginate(heights, { pageStep, contentHeight, keepWithNext, splitAt, flowOver, reserveOf: (p) => reserve[p] || 0 }, forceBreakBefore);
    reserve = footRefs.length ? reserveFor(pageOfBlock) : [];
    // Page vertical alignment (centre / bottom): each page's content moves down by its share of
    // the room left, through the spacer that starts the page ("both" stays top in the preview).
    let shift0 = 0;
    if (geometry.pageVAlign === "center" || geometry.pageVAlign === "bottom") {
      const part = geometry.pageVAlign === "center" ? 0.5 : 1;
      const shift = (p: number) => Math.max(0, (contentHeight - (reserve[p] || 0) - (usedOfPage[p] ?? 0)) * part);
      shift0 = shift(0);
      let prev = shift0;
      for (let p = 1; p < cardCount; p++) {
        const st = pageStart[p];
        if (!st) continue; // nothing to move this page by: it keeps the previous page's shift
        const d = shift(p) - prev;
        if ("block" in st) spacerBefore.set(st.block, (spacerBefore.get(st.block) ?? 0) + d);
        else splits[st.split]!.spacer += d;
        prev += d;
      }
    }
    splitter.apply(splits);

    for (const [idx, h] of spacerBefore) {
      const sp = document.createElement("div");
      sp.className = "docxedit-pagespacer";
      sp.contentEditable = "false";
      sp.setAttribute("aria-hidden", "true");
      sp.style.height = `${h}px`;
      doc.insertBefore(sp, kids[idx]!);
      // drop the page-starting block's top margin so it aligns to the page content top
      kids[idx]!.classList.add("docxedit-pagetop");
    }

    for (let p = 0; p < cardCount; p++) {
      const base = p * pageStep;
      const card = document.createElement("div");
      card.className = "docxedit-pagecard";
      card.style.top = `${base}px`;
      card.style.height = `${geometry.heightPx}px`;
      pagelayer.appendChild(card);
      cloneHF(p, cardCount, `top:${base + headerTop}px;left:0;width:100%`, `top:${base + footerTop}px;left:0;width:100%`);
    }

    // Footnotes: a per-page area just above the footer, holding the page's referenced notes.
    drawFootnoteAreas(footRefs, fnRow, false, (ref) => { const ki = kidIndexOf(ref); return ki < 0 ? -1 : pageOfBlock[ki]!; },
      (p) => `top:${p * pageStep + (geometry.heightPx - contentBottomInset) - (reserve[p] || 0)}px;left:${geometry.margin.left}px;width:${cw}px`);

    page.style.minHeight = `${cardCount * pageStep - PAGE_GAP}px`;
    decorateFields(cardCount, pageStep, false);
    if (geometry.lineNumbers) drawLineNumbers(kids, (_b, y) => Math.floor(y / pageStep));
    if (shift0 > 0) doc.style.paddingTop = `${contentTop + shift0}px`;
  };

  // Body HTML for saving: the live doc minus pagination artifacts (inert spacers and the
  // transient page-top class the engine adds for alignment).
  //
  // `forSave` additionally strips the block ids. They must survive into a history snapshot,
  // or restoring one would mint fresh ids for every block and report the whole document as
  // changed; they must not survive into the file, or opening a document would add an
  // attribute to it and break the byte-for-byte claim. Two callers, two answers.
  //
  // Both current adapters rebuild their XML from the HTML and drop attributes they do not
  // know, so today they would swallow the id anyway. That is their incidental behaviour,
  // not a promise: an adapter that passed markup through more literally would leak it into
  // every saved file, and nothing else would notice. Cheap to keep, expensive to be wrong
  // about, so it is stripped here rather than left to them.
  const cleanBody = (forSave = false): string => {
    if (!forSave && !doc.querySelector(`.docxedit-pagespacer, .docxedit-pagetop, .docxedit-colpage, .docxedit-secpage, .docxedit-vband, .docx-float, [${TSPLIT_ATTR}]`)) return doc.innerHTML;
    const tmp = doc.cloneNode(true) as HTMLElement;
    if (forSave) stripBlockIds(tmp);
    mergeSplitTables(tmp); // rejoin any split table or TOC so the saved HTML has one whole block
    for (const s of Array.from(tmp.querySelectorAll(".docxedit-pagespacer"))) s.remove();
    for (const el of Array.from(tmp.querySelectorAll(".docxedit-pagetop"))) el.classList.remove("docxedit-pagetop");
    // Floating images ride along to the adapter (the .doc writer re-emits them as anchored
    // OfficeArt shapes); just drop the view-only anchor marker class.
    for (const a of Array.from(tmp.querySelectorAll(".docx-float-anchor"))) a.classList.remove("docx-float-anchor");
    // Unwrap the per-page column / per-section page / vertical band boxes, lifting blocks to the body.
    for (const w of Array.from(tmp.querySelectorAll(".docxedit-colpage, .docxedit-secpage, .docxedit-vband"))) {
      while (w.firstChild) w.parentNode!.insertBefore(w.firstChild, w);
      w.remove();
    }
    return tmp.innerHTML;
  };

  // Other people's cursors, drawn over the page rather than into it.
  const peerCarets = setupPeerCarets({ scroll, doc });

  /** Where this person's caret is, as a block id and an offset into that block. */
  const caretPosition = (): BlockPosition | null => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return null;
    const range = sel.getRangeAt(0);
    if (!doc.contains(range.startContainer)) return null; // in a header, a note, or elsewhere
    let el: Node | null = range.startContainer;
    while (el && el !== doc && !(el.nodeType === 1 && (el as HTMLElement).hasAttribute(BID))) el = el.parentNode;
    if (!el || el === doc) return null;
    const block = el as HTMLElement;
    return { blockId: block.getAttribute(BID)!, offset: charOffsetIn(block, range.startContainer, range.startOffset) };
  };

  const onSelectionChange = (): void => {
    if (!selectionReporter) return;
    selectionReporter(caretPosition());
  };
  document.addEventListener("selectionchange", onSelectionChange);

  let afterReflow = () => {}; // assigned once the toolbar exists (toggles change buttons)
  let destroyed = false; // set on destroy: late timers, frames and load events then do nothing
  // What the last reflow left: the body's size and any body mutation since. A settle-time pass
  // (first frame, font or picture load) is skipped when neither moved, which on a long
  // document saves whole layouts at open.
  let laidOut = "";
  let bodyMutated = true;
  const bodyWatch = typeof MutationObserver === "undefined" ? null : new MutationObserver(() => { bodyMutated = true; });
  bodyWatch?.observe(doc, { childList: true, subtree: true, characterData: true, attributes: true });
  const layoutKey = () => `${doc.offsetWidth}x${doc.offsetHeight}|${scroll.clientWidth}`;
  const reflow = () => {
    if (destroyed || editingBand) return; // don't yank the band currently being edited
    repaginate();
    renderNotes();
    applyZoom();
    positionCards();
    afterReflow();
    peerCarets.reposition(); // the text moved, so the carets drawn over it did too
    bodyWatch?.takeRecords(); // our own spacers and fields are not edits
    bodyMutated = false;
    laidOut = layoutKey();
  };
  // Hide every top-level block past the first few pages' worth of text (a style rule, so
  // the body itself is untouched). Only the plain single-flow layout takes this path.
  const singleFlow = (): boolean =>
    !isVertical() && !((geometry.columns ?? 0) > 1) && !geometry.gutter && !geometry.mirrorMargins && !doc.querySelector("[data-rdoc-secbreak], [data-rdoc-secstart]");
  const startPreview = (): HTMLStyleElement | null => {
    const kids = doc.children;
    if (kids.length < PREVIEW_MIN_BLOCKS || !singleFlow()) return null;
    let chars = 0, cut = 0;
    while (cut < kids.length && chars < PREVIEW_CHARS) chars += (kids[cut++]!.textContent?.length ?? 0) + 200;
    if (cut > kids.length * 0.7) return null;
    const style = document.createElement("style");
    style.textContent = `.docxedit-doc[${PREVIEW_ATTR}] > :nth-child(n+${cut + 1}) { display: none !important; }`;
    wrap.appendChild(style);
    doc.setAttribute(PREVIEW_ATTR, "");
    return style;
  };
  const settleReflow = () => {
    if (destroyed) return;
    if (!bodyMutated && !(bodyWatch?.takeRecords().length) && laidOut === layoutKey()) return;
    reflow();
  };
  let reflowTimer = 0;
  const scheduleReflow = () => {
    window.clearTimeout(reflowTimer);
    reflowTimer = window.setTimeout(reflow, 150);
  };
  let settleTimer = 0;
  const scheduleSettle = () => {
    window.clearTimeout(settleTimer);
    settleTimer = window.setTimeout(settleReflow, 150);
  };

  // Undo/redo over the logical body. A restore swaps the body wholesale and re-runs
  // the same plumbing as an edit; reflow is immediate so the user never sees the
  // unpaginated intermediate state.
  // Everything outside the body that an undo must also take back: header/footer and note text,
  // page geometry (page setup, header variants, ruler drags) and the comment panel.
  const captureExtra = () => {
    const bands = bandEntries().map(({ el }) => ({ el, html: el.innerHTML }));
    const notes = [...noteBands.values()].map(({ el }) => ({ el, html: el.innerHTML }));
    const geom = JSON.stringify(geometry);
    const cmt = commentSnapshot();
    return {
      sig: JSON.stringify([bands.map((b) => b.html), notes.map((n) => n.html), geom, cmt.sig]),
      restore: () => {
        const active = document.activeElement as HTMLElement | null;
        for (const b of bands) if (b.el.innerHTML !== b.html) b.el.innerHTML = b.html;
        for (const n of notes) if (n.el.innerHTML !== n.html) n.el.innerHTML = n.html;
        // A band being edited shows a page copy (pages are not re-laid meanwhile): refresh it.
        const info = active ? cloneInfo.get(active) : undefined;
        if (active && info && active.innerHTML !== info.src.innerHTML) {
          active.innerHTML = info.src.innerHTML;
          placeCaret(active, (active.textContent ?? "").length);
        } else if (active && notes.some((n) => n.el === active)) placeCaret(active, (active.textContent ?? "").length);
        if (JSON.stringify(geometry) !== geom) {
          for (const k of Object.keys(geometry)) delete (geometry as unknown as Record<string, unknown>)[k];
          Object.assign(geometry, JSON.parse(geom));
          geometryDirty = true;
          applyGeometry();
          applyZoom();
        }
        cmt.restore();
      },
    };
  };
  // An edit by the picture or table tools inside a text box flags its text as changed.
  let lastImgShape: Element | null = null;
  const markInShape = () => {
    const n: Node | null | undefined = wrap.querySelector("img.sel") ?? getSelection()?.anchorNode;
    const s = (n?.nodeType === 1 ? (n as Element) : n?.parentElement)?.closest(".docx-shape") ?? (lastImgShape?.isConnected ? lastImgShape : null);
    if (s && regions.some((r) => r.contains(s))) markShapeDirty(s, "text");
    mark();
  };
  // Paint imported borders before the undo baseline and page measurements.
  // Painting them afterwards invalidates every table and schedules a second layout.
  const tableEdit = caps.tables ? setupTableEdit({ wrap, scroll, mark: markInShape, scheduleReflow, tableProps: !!caps.tableProps }) : null;

  // Include comment cards in the first undo snapshot without serializing the body twice.
  for (const thread of parts.comments) addThreadCard(thread);
  const history = setupHistory({
    doc,
    cleanBody,
    charOffsetIn,
    placeCaret,
    captureExtra,
    onRestore: () => {
      dirty = true;
      options.onChange?.();
      reportBlocks(); // an undo changes blocks like any other edit, and must be published
      reflow();
    },
  });
  commitHistory = (key) => history.commit(key);

  // Render and append the rest of a split body. Everything that read the body at setup
  // (borders, picture loads, the toolbar's fonts, the undo baseline) takes the new blocks too.
  let addDocStyles: ((blocks: readonly Element[]) => void) | null = null;
  // Blocks of the rest already rendered and parsed, out of the document until all are in.
  const restHold = document.createDocumentFragment();
  const restHtml: string[] = []; // the same blocks serialized, for the undo baseline
  /** Render the next piece of the rest (all of it without a size) and prepare its blocks as
      setup prepared the first ones; false when none is left. */
  const pullRest = (maxChars?: number): boolean => {
    const piece = pendingRest!(maxChars);
    if (!piece) return false;
    const holder = document.createElement("div");
    holder.innerHTML = piece;
    tableEdit?.paintImported(holder);
    assignBlockIds(holder);
    restHtml.push(holder.innerHTML);
    const blocks = Array.from(holder.children);
    for (const b of blocks) for (const img of b.tagName === "IMG" ? [b] : Array.from(b.querySelectorAll("img"))) img.addEventListener("load", scheduleSettle);
    addDocStyles?.(blocks);
    while (holder.firstChild) restHold.appendChild(holder.firstChild);
    return true;
  };
  function appendRest(): void {
    if (!pendingRest) return;
    try {
      while (pullRest());
    } catch (e) {
      // Same latch as a failed parse: a part-read body must never be saved over the file.
      console.warn("richdoc: failed to read the rest of the document", e);
      pendingRest = null;
      readFailed = true;
      doc.setAttribute("contenteditable", "false");
      doc.setAttribute("aria-readonly", "true");
      return;
    }
    pendingRest = null;
    doc.appendChild(restHold);
    assignBlockIds(doc); // an id minted in two pieces alike
    history.extendBase(restHtml.join(""));
    restHtml.length = 0;
    scheduleCount();
  }
  // Anything the person does first needs the whole body.
  for (const type of ["pointerdown", "keydown", "beforeinput", "paste", "drop"]) wrap.addEventListener(type, () => appendRest(), { capture: true });
  // A view change that hides or shows text (the Review menu's markup modes) re-lays the pages.
  wrap.addEventListener("rdoc-relayout", () => reflow());

  /**
   * Put a peer's blocks into the body.
   *
   * Two paths, and the difference is the caret. When only the content of blocks that
   * already exist has changed, each is replaced where it sits: someone typing in a
   * different paragraph keeps their cursor, which is the ordinary case in a shared
   * document and the one worth protecting. When blocks were added, removed or moved, the
   * body is rebuilt from the logical order instead, and the caret does not survive it.
   * Doing the in-place case properly is worth the branch; doing the reordering case
   * properly means tracking a caret through a reflow, and is not attempted here.
   */
  const applyRemoteBlocks = (changes: BlockChanges): void => {
    applyingRemote = true;
    // Where this person's caret is, so it can be put back. Replacing a block's element
    // collapses the selection to the start of the whole body, even when the caret was in a
    // different block entirely, so without this every edit a peer makes throws this
    // person's cursor to the top of the document.
    const caretWas = caretPosition();
    const viewWas = viewAnchor();
    try {
      const byId = new Map<string, HTMLElement>();
      for (const block of topLevelBlocks(doc)) {
        const id = block.getAttribute(BID);
        if (id) byId.set(id, block);
      }
      const order = [...byId.keys()];
      const inPlace =
        !changes.removed.length &&
        changes.changed.every((b) => byId.has(b.id)) &&
        order.length === changes.order.length &&
        order.every((id, i) => id === changes.order[i]);

      if (inPlace) {
        for (const block of changes.changed) {
          const el = byId.get(block.id);
          if (el) el.outerHTML = block.html;
        }
      } else {
        // Rebuild from the logical body, so pagination wrappers are not in the way. The
        // reflow at the end puts them back.
        const source = document.createElement("div");
        source.innerHTML = cleanBody();
        const have = new Map<string, HTMLElement>();
        for (const block of topLevelBlocks(source)) {
          const id = block.getAttribute(BID);
          if (id) have.set(id, block);
        }
        const incoming = new Map(changes.changed.map((b) => [b.id, b.html]));
        const out = document.createElement("div");
        for (const id of changes.order) {
          const html = incoming.get(id);
          if (html) {
            const holder = document.createElement("div");
            holder.innerHTML = html;
            const el = holder.firstElementChild;
            if (el) out.appendChild(el);
          } else {
            const el = have.get(id);
            if (el) out.appendChild(el);
          }
        }
        doc.innerHTML = out.innerHTML || "<p><br></p>";
      }

      dirty = true;
      options.onChange?.();
      // Through the same path a local edit takes, so the baseline advances by the same
      // rule. The applyingRemote flag is what stops it being announced: without this call
      // the next local edit would diff against what we held before the peer's change and
      // report their blocks as ours.
      reportBlocks();
      restoreCaret(caretWas);
      reflow(); // synchronous, so the page is laid out again before the view is restored
      restoreView(viewWas);
    } finally {
      applyingRemote = false;
    }
  };

  /**
   * What the person is looking at: the topmost block still on screen, and how far its top
   * sits below the top of the viewport.
   *
   * Not the raw scrollTop. A peer editing a paragraph above changes the height of what is
   * above you, so the same scrollTop is a different place in the document; and a rebuild
   * resets it to zero outright. Anchoring to a block keeps the words in front of you in
   * front of you, which is the thing being preserved.
   */
  const viewAnchor = (): { blockId: string; delta: number } | null => {
    const base = scroll.getBoundingClientRect();
    for (const block of topLevelBlocks(doc)) {
      const id = block.getAttribute(BID);
      if (!id) continue;
      const box = block.getBoundingClientRect();
      if (box.bottom > base.top) return { blockId: id, delta: box.top - base.top };
    }
    return null;
  };

  /** Scroll so the anchored block sits where it did. Silent if it has since gone. */
  const restoreView = (anchor: { blockId: string; delta: number } | null): void => {
    if (!anchor) return;
    for (const block of topLevelBlocks(doc)) {
      if (block.getAttribute(BID) !== anchor.blockId) continue;
      const base = scroll.getBoundingClientRect();
      scroll.scrollTop += block.getBoundingClientRect().top - base.top - anchor.delta;
      return;
    }
  };

  /**
   * Put the caret back where it was, if it was in the body at all.
   *
   * Only then: forcing a selection into the body when the person was typing in a header, a
   * footnote or another document would drag them somewhere they did not ask to be. The
   * offset is clamped, since the block it points into may be the one the peer just edited.
   */
  const restoreCaret = (at: BlockPosition | null): void => {
    if (!at) return;
    for (const block of topLevelBlocks(doc)) {
      if (block.getAttribute(BID) !== at.blockId) continue;
      placeCaret(block, Math.min(at.offset, (block.textContent ?? "").length));
      return;
    }
  };

  // Ctrl/Cmd+Z / Shift+Z / Y in the body, a header/footer or a note use the snapshot history
  // (which also holds bands and notes) and suppress the native undo it replaces. Text fields of
  // dialogs and comment boxes keep the browser's own.
  const onUndoKeys = (e: KeyboardEvent) => {
    if (!(e.metaKey || e.ctrlKey) || e.altKey) return;
    const k = e.key.toLowerCase();
    const isUndo = k === "z" && !e.shiftKey;
    const isRedo = (k === "z" && e.shiftKey) || k === "y";
    if (!isUndo && !isRedo) return;
    const tgt = e.target as HTMLElement | null;
    if (!tgt || !wrap.contains(tgt) || tgt.closest("input, textarea, select")) return;
    if (!doc.contains(tgt) && tgt.closest("[contenteditable]")?.getAttribute("contenteditable") !== "true") return;
    e.preventDefault();
    // A session owns the stack while it runs: this editor's own undo restores a whole-body
    // snapshot, which would take a peer's edits back along with this person's.
    if (undoHandler) return void (isUndo ? undoHandler.undo() : undoHandler.redo());
    if (isUndo) history.undo();
    else history.redo();
  };
  wrap.addEventListener("keydown", onUndoKeys);

  // --- Create header/footer on demand --------------------------------------
  // Double-clicking a page's top (or bottom) margin, where none exists yet, starts an
  // empty header (or footer) and drops the caret in it. It is only persisted if typed in
  // (see the clone's blur handler), so an abandoned one never gets added to the file.
  const createBand = (kind: "header" | "footer") => {
    const el = document.createElement("div");
    el.className = kind === "header" ? "docxedit-header" : "docxedit-footer";
    el.contentEditable = "true";
    el.setAttribute("role", "textbox");
    el.setAttribute("aria-multiline", "true");
    el.setAttribute("aria-label", kind === "header" ? t("header") : t("footer"));
    el.innerHTML = "<p><br></p>";
    el.dataset.pending = "1"; // unsaved until typed in
    measure.appendChild(el);
    if (kind === "header") header = el;
    else footer = el;
    reflow(); // clones the new band into the page layer
    const sel = `.docxedit-hf-clone.docxedit-${kind}`;
    (hflayer.querySelector(sel) as HTMLElement | null)?.focus();
  };
  // Insert > Header / Footer: into the first page's band, starting one if there is none.
  const editBand = (kind: "header" | "footer") => {
    // Leave a band being edited first: pages are not re-laid while one is.
    const active = document.activeElement as HTMLElement | null;
    if (active?.classList.contains("docxedit-hf-clone")) { active.blur(); editingBand = null; }
    const clone = hflayer.querySelector<HTMLElement>(`.docxedit-hf-clone.docxedit-${kind}`);
    if (!clone) return createBand(kind);
    clone.focus();
    placeCaret(clone, clone.textContent?.length ?? 0);
  };
  if (paginated && caps.headerFooter) {
    page.addEventListener("dblclick", (e) => {
      if ((e.target as HTMLElement).closest(".docxedit-hf-clone")) return; // editing an existing band
      if (header && footer) return;
      const z = effectiveZoom();
      // Vertical pages share one y band (they stack along x); horizontal pages stack along y.
      const within = isVertical()
        ? (e.clientY - page.getBoundingClientRect().top) / z
        : ((e.clientY - page.getBoundingClientRect().top) / z) % (geometry.heightPx + PAGE_GAP);
      if (within < 0 || within > geometry.heightPx) return; // outside a page (in the gap)
      if (!header && within < geometry.margin.top) createBand("header");
      else if (!footer && within > geometry.heightPx - geometry.margin.bottom) createBand("footer");
    });
  }

  // Lay out pages + comment cards now and once the layout settles (rAF is throttled in
  // background tabs, so also use a timeout), and again whenever heights can shift: after
  // fonts and images load, on container width change, and (debounced) on every edit.
  // A long single-flow document first lays out its opening blocks only, so page 1 paints
  // before the whole body is measured; the full layout follows in the next task.
  // Only the plain single flow can take the rest of a split body after its first layout.
  if (pendingRest && paginated && !singleFlow()) appendRest();
  const previewStyle = paginated ? startPreview() : null;
  reflow();
  let previewTimer = 0;
  // After the first paint: render the rest a piece per task, then append it and lay out the
  // whole body once. Input before then appends the rest at once (appendRest).
  const stepLoad = (): void => {
    if (destroyed) return;
    if (pendingRest) {
      let more = false;
      try {
        more = pullRest(REST_PIECE_CHARS);
      } catch {
        /* appendRest below meets the same failure and latches read-only */
      }
      if (more) {
        previewTimer = window.setTimeout(stepLoad, 0);
        return;
      }
      appendRest();
    }
    previewStyle?.remove();
    doc.removeAttribute(PREVIEW_ATTR);
    reflow();
  };
  const firstFrame = requestAnimationFrame(() => {
    if (previewStyle || pendingRest) previewTimer = window.setTimeout(stepLoad, 0);
    else settleReflow();
  });
  settleTimer = window.setTimeout(settleReflow, 150);
  // Vertical reads right-to-left, so start scrolled to the rightmost page (page 1).
  if (isVertical()) {
    const scrollRight = () => { scroll.scrollLeft = scroll.scrollWidth; };
    requestAnimationFrame(scrollRight);
    setTimeout(scrollRight, 200);
  }
  // Debounced: a document with hundreds of pictures would otherwise lay out once per picture.
  if (document.fonts?.ready) document.fonts.ready.then(scheduleSettle).catch(() => {});
  for (const img of Array.from(doc.querySelectorAll("img"))) img.addEventListener("load", scheduleSettle);
  let lastWidth = scroll.clientWidth;
  const repositionObserver = new ResizeObserver(() => {
    const w = scroll.clientWidth;
    if (w !== lastWidth) {
      lastWidth = w;
      reflow();
    } else {
      positionCards();
    }
  });
  repositionObserver.observe(scroll);
  for (const r of regions) r.addEventListener("input", scheduleReflow);

  // Image select/resize/delete + insert live in the images module; the layout toolbar (wrap
  // mode, alignment, alt, drag-to-position) is a sibling module driven by the selection.
  let images: ReturnType<typeof setupImages>;
  const imageLayout = caps.images
    ? setupImageLayout({ wrap, doc, scroll, mark: markInShape, getZoom: effectiveZoom, reposition: () => images.repositionHandles(), replace: (img) => images.pickReplacement(img), resetSize: (img) => images.resetSize(img), setSize: (img, w, h) => images.setSize(img, w, h), editChart: (chart) => chartEdit?.open(chart), look: caps.pictureLook, crop: caps.pictureCrop })
    : null;
  images = setupImages({ wrap, scroll, regions, mark: markInShape, getActiveEl: () => activeEl, onSelect: (img) => { lastImgShape = img?.closest(".docx-shape") ?? null; imageLayout?.onSelect(img); }, convertPicture: options.convertPicture });
  const { insertImage } = images;
  // Shapes and text boxes: their text is edited in place; the bar edits look and size.
  const shapeEdit = caps.shapes ? setupShapeEdit({ wrap, regions, mark, getActiveEl: () => activeEl, getZoom: effectiveZoom, hooks: adapter.shapes }) : null;
  // Charts: double-click to edit; Insert > Chart adds one (when the adapter supports charts).
  const chartEdit = adapter.charts ? setupChartEdit({ wrap, regions, mark, getActiveEl: () => activeEl, hooks: adapter.charts }) : null;
  // Form fields and content controls: filled in place; Insert > Forms adds them.
  const formFields = setupFormFields({ wrap, regions, mark, getActiveEl: () => activeEl, lang: () => parts.lang });
  // Document fields (page number, date, TOC...): tap one to update, format or delete it.
  const fieldBar = setupFieldBar({
    wrap,
    inDoc: (n) => regions.some((r) => r.contains(n)) || hflayer.contains(n) || noteslayer.contains(n),
    mark: () => mark(),
    now: () => (options.now ? new Date(options.now) : new Date()),
    author: () => options.author || "",
    lang: () => parts.lang,
    fileName: () => options.fileName || "",
    reflow: () => scheduleReflow(),
  });
  // Footnote / endnote tools on a reference or in a note.
  const refKey = (r: HTMLElement) => noteKey(r.getAttribute("data-fn-kind") === "endnote" ? "endnote" : "footnote", r.getAttribute("data-fn-id") ?? "");
  const noteBar = setupNoteBar({
    wrap,
    doc,
    noteOf: (r) => noteBands.get(refKey(r))?.el ?? null,
    // A converted note is filed under its old key too (for undo): take the key with a reference.
    refOf: (el) => Array.from(doc.querySelectorAll<HTMLElement>(".docx-fnref")).find((r) => noteBands.get(refKey(r))?.el === el) ?? null,
    // A fresh id in the other sequence: footnote and endnote ids are numbered apart.
    convert: (r) => {
      const nb = noteBands.get(refKey(r));
      const kind = r.getAttribute("data-fn-kind") === "endnote" ? "footnote" : "endnote";
      const id = `rdoc-note-new-${++noteSeq}`;
      r.setAttribute("data-fn-kind", kind);
      r.setAttribute("data-fn-id", id);
      if (nb) noteBands.set(noteKey(kind, id), { el: nb.el, kind, id });
    },
    mark: () => mark(),
    reflow: () => reflow(),
  });
  // External clipboard HTML is normalized onto the editor vocabulary (see feature/paste.ts).
  setupPaste({ wrap, regions, mark });

  // Print / save as PDF: a same-origin print window gets a single static clone
  // of the canvas. Chrome's print engine paints a flowing box reliably but drops
  // absolutely-positioned content clipped inside fixed-size sheets, so instead
  // of one sheet per card the @page box is sized to the card PITCH (card height
  // plus the on-screen gap, measured from the real card offsets): every paper
  // page then starts exactly at a card boundary and the gap becomes a hair of
  // trailing whitespace. Vertical (tategaki) layouts print the canvas as-is
  // (browsers only fragment vertically).
  const printPaper = (): { rule: string; cardHeight?: number; pitch?: number; zoom: number } => {
    // Cards are measured on screen, so the zoom in use is taken back out.
    const pageRect = page.getBoundingClientRect();
    const zoom = pageRect.width / page.offsetWidth || 1;
    const cards = [...page.querySelectorAll(".docxedit-pagecard")].map((c) => {
      const r = c.getBoundingClientRect();
      return { top: (r.top - pageRect.top) / zoom, w: r.width / zoom, h: r.height / zoom };
    });
    if (!cards.length) return { rule: `@page{margin:15mm;}`, zoom }; // unpaginated: one continuous flow on default paper
    const stacked = cards.length > 1 && cards[1]!.top > cards[0]!.top;
    const pitch = stacked ? cards[1]!.top - cards[0]!.top : cards[0]!.h || geometry.heightPx;
    return {
      rule: `@page{size:${Math.round(cards[0]!.w)}px ${Math.round(pitch)}px;margin:0;}`,
      cardHeight: Math.round(cards[0]!.h),
      pitch: stacked ? pitch : undefined,
      zoom,
    };
  };

  // A paragraph split over two pages holds the gap as one inline block, which a printer cannot
  // break: it moved whole to the next page and pushed the text down. Two parts meet at the edge.
  const splitPrintGaps = (clone: HTMLElement, pitch: number, zoom: number): void => {
    const sel = ".docxedit-pagespacer.is-inner";
    const copies = clone.querySelectorAll<HTMLElement>(sel);
    const top0 = page.getBoundingClientRect().top;
    page.querySelectorAll(sel).forEach((live, i) => {
      const r = live.getBoundingClientRect();
      const top = (r.top - top0) / zoom;
      const bottom = (r.bottom - top0) / zoom;
      const before = Math.ceil(top / pitch) * pitch - top;
      const after = bottom - top - before;
      if (after <= 0) return;
      const second = copies[i]!;
      // Left 2px short, so the second part always starts the page and rounding never adds up.
      if (before > 40) {
        const first = second.cloneNode() as HTMLElement;
        first.style.height = `${before - 2}px`;
        second.before(first);
      }
      second.style.height = `${after}px`;
    });
  };

  /**
   * A clean copy of the pages at full size, with nothing in it that belongs to editing and
   * the page rule that puts each one on a sheet of its own.
   *
   * Printing the live pages prints them as they sit on screen: inside the editor's
   * backdrop, at whatever zoom is in use, under its bars. A host that prints the document
   * itself takes this instead and puts it somewhere of its own.
   */
  // A document with sections lays each page out in its own box, with the headers, footers and notes
  // in a layer over them all: on paper each page takes its part of that layer along. The paper is the
  // most common page size; pages of another size are fitted to it, as one print job has one paper.
  const sectionSheets = (clone: HTMLElement): { rule: string; cardHeight: number } | null => {
    const live = [...page.querySelectorAll<HTMLElement>(`.${SECPAGE}`)];
    const body = clone.querySelector<HTMLElement>(".docxedit-doc");
    const copies = [...clone.querySelectorAll<HTMLElement>(`.${SECPAGE}`)];
    const layer = [...clone.children].find((c) => c.className === hflayer.className) as HTMLElement | undefined;
    if (!live.length || !body || live.length !== copies.length) return null;

    interface PageSheet { el: HTMLElement; over: HTMLElement; left: number; top: number; w: number; h: number }
    const sheets: PageSheet[] = [];
    const places = live.map((b) => ({ left: doc.offsetLeft + b.offsetLeft, top: doc.offsetTop + b.offsetTop }));
    live.forEach((box, i) => {
      const at = places[i]!;
      let sheet = sheets[sheets.length - 1];
      if (!sheet || !box.classList.contains("is-cont")) {
        const g = JSON.parse(box.getAttribute("data-rdoc-secgeom") ?? "{}") as Partial<SecGeom>;
        const el = document.createElement("div");
        const over = document.createElement("div");
        over.className = hflayer.className;
        sheet = { el, over, ...at, w: g.w ?? geometry.widthPx, h: g.h ?? geometry.heightPx };
        el.className = "docxedit-printsheet";
        el.style.cssText = `position:relative;width:${sheet.w}px;height:${sheet.h}px;overflow:hidden;margin:0 auto;`;
        sheets.push(sheet);
      }
      const copy = copies[i]!;
      copy.style.cssText += `;position:absolute;margin:0;box-shadow:none;clip-path:none;left:${at.left - sheet.left}px;top:${at.top - sheet.top}px;`;
      sheet.el.appendChild(copy);
    });

    const take = (el: HTMLElement): void => {
      const top = parseFloat(el.style.top) || 0;
      const sheet = [...sheets].reverse().find((s) => top >= s.top - 1) ?? sheets[0]!;
      el.style.top = `${top - sheet.top}px`;
      el.style.left = `${(parseFloat(el.style.left) || 0) - sheet.left}px`;
      sheet.over.appendChild(el);
    };
    for (const el of [...(layer?.children ?? [])] as HTMLElement[]) {
      if (el.classList.contains("docxedit-linenumbers")) for (const n of [...el.children] as HTMLElement[]) take(n);
      else take(el);
    }
    layer?.remove();

    const sizes = new Map<string, PageSheet[]>();
    for (const s of sheets) sizes.set(`${s.w}x${s.h}`, [...(sizes.get(`${s.w}x${s.h}`) ?? []), s]);
    const { w, h } = [...sizes.values()].sort((a, b) => b.length - a.length)[0]![0]!;
    sheets.forEach((s, i) => {
      if (s.over.childElementCount) s.el.appendChild(s.over);
      const fit = Math.min(w / s.w, h / s.h);
      if (Math.abs(fit - 1) > 0.001) s.el.style.setProperty("zoom", String(fit));
      if (i) s.el.style.breakBefore = "page";
    });
    body.replaceChildren(...sheets.map((s) => s.el));
    body.style.cssText += ";display:block;padding:0;margin:0;width:auto;min-height:0;";
    clone.style.cssText += `;display:block;padding:0;min-height:0;width:${w}px;`;
    const gap = 24; // room for rounding, trimmed by a host that can
    return { rule: `@page{size:${Math.round(w)}px ${Math.round(h) + gap}px;margin:0;}`, cardHeight: Math.round(h) };
  };

  const printClone = (): HTMLElement => {
    const clone = page.cloneNode(true) as HTMLElement;
    for (const el of clone.querySelectorAll(".docxedit-hf-link")) el.remove();
    clone.classList.add("is-printing");
    const sections = paginated ? sectionSheets(clone) : null;
    for (const el of clone.querySelectorAll("[contenteditable]")) el.removeAttribute("contenteditable");
    for (const el of clone.querySelectorAll(".docxedit-img-handle, .docxedit-img-del, .docxedit-change-pop")) el.remove();
    clone.style.transform = "";
    const paper: ReturnType<typeof printPaper> = sections ? { ...sections, zoom: 1 } : printPaper();
    if (paper.pitch) splitPrintGaps(clone, paper.pitch, paper.zoom);
    // The page box is a little taller than the page: a host that can trim it reads the real height here.
    if (paper.cardHeight) clone.dataset.pageHeight = String(paper.cardHeight);
    const rule = document.createElement("style");
    rule.textContent = paper.rule;
    clone.appendChild(rule);
    return clone;
  };

  const printDocument = () => {
    const win = window.open("", "_blank", "width=900,height=700");
    if (!win) return;
    const styles = [...document.querySelectorAll("style, link[rel=stylesheet]")].map((n) => n.outerHTML).join("\n");
    const clone = printClone();
    win.document.write(
      `<!doctype html><html><head><meta charset="utf-8"><title>${t("printTitle")}</title>${styles}` +
        `<style>html,body{margin:0;padding:0;height:auto !important;background:#fff;}` +
        `.docxedit-page{box-shadow:none !important;margin:0 !important;}` +
        `.docxedit-pagecard{box-shadow:none !important;border:none !important;}` +
        `</style></head><body></body></html>`,
    );
    win.document.body.appendChild(win.document.importNode(clone, true));
    win.document.close();
    // Give the cloned fonts/images a moment to load before the dialog opens.
    win.addEventListener("load", () => setTimeout(() => win.print(), 150));
  };
  // Emit inline CSS (text-align, font-weight, ...) the serializer reads back, not legacy tags.
  try {
    document.execCommand("styleWithCSS", false, "true");
  } catch {
    /* not supported; legacy tags still round-trip */
  }

  // A tap in the blank foot of a page lands on its spacer, which cannot hold a caret: the page took
  // focus with nowhere to type (no keyboard on a phone). Put the caret on the nearest line instead.
  doc.addEventListener("click", (e) => {
    const sp = (e.target as HTMLElement).closest?.(".docxedit-pagespacer");
    const cur = getSelection();
    if (!sp || readOnly.on() || (cur && !cur.isCollapsed && doc.contains(cur.focusNode))) return;
    // Pages are columns, so the spacer's own box says little: take the paragraph drawn nearer the tap.
    const prev = sp.previousElementSibling, next = sp.nextElementSibling;
    const gap = (el: Element | null): number => {
      if (!el) return Infinity;
      const b = el.getBoundingClientRect();
      return Math.hypot(Math.max(0, b.left - e.clientX, e.clientX - b.right), Math.max(0, b.top - e.clientY, e.clientY - b.bottom));
    };
    const up = gap(prev) <= gap(next);
    const block = up ? prev : next;
    if (!block) return;
    const r = document.createRange();
    r.selectNodeContents(block);
    r.collapse(!up);
    const sel = getSelection();
    sel?.removeAllRanges();
    sel?.addRange(r);
    doc.focus({ preventScroll: true });
  });

  // Clicking a table-of-contents row scrolls to its heading (rows match headings in order); clicking
  // a cross-reference jumps to its target bookmark / heading.
  doc.addEventListener("click", (e) => {
    // Ctrl/Cmd-click an internal link (href="#name") jumps to the bookmark / heading it targets.
    const link = (e.target as HTMLElement).closest?.("a[href^='#']") as HTMLAnchorElement | null;
    if (link && (e.metaKey || e.ctrlKey)) {
      e.preventDefault();
      const name = decodeURIComponent((link.getAttribute("href") || "").slice(1));
      const tgt = Array.from(doc.querySelectorAll<HTMLElement>("[data-rdoc-bm]")).find((el) => el.getAttribute("data-rdoc-bm") === name)
        ?? Array.from(doc.querySelectorAll<HTMLElement>("[id]")).find((el) => el.id === name);
      tgt?.scrollIntoView({ block: "center", behavior: "smooth" });
      return;
    }
    const xref = (e.target as HTMLElement).closest?.(".docx-xref") as HTMLElement | null;
    if (xref) {
      const name = xref.getAttribute("data-rdoc-xref");
      const target = name ? Array.from(doc.querySelectorAll<HTMLElement>("[data-rdoc-bm]")).find((el) => el.getAttribute("data-rdoc-bm") === name) : null;
      target?.scrollIntoView({ block: "center", behavior: "smooth" });
      return;
    }
    const row = (e.target as HTMLElement).closest?.(".docx-field-toc-row") as HTMLElement | null;
    if (!row || !row.parentElement) return;
    const i = Array.from(row.parentElement.querySelectorAll(".docx-field-toc-row")).indexOf(row);
    const toc = row.closest(".docx-field-toc");
    if (toc) tocEntries(doc, toc)[i]?.el.scrollIntoView({ block: "center", behavior: "smooth" });
  });

  // Remove a footnote/endnote by deleting its reference mark: the mark is an atomic,
  // non-selectable superscript, so Backspace just after it (or Delete just before it) would
  // otherwise be swallowed. Removing the reference drops the note from the view and from the save
  // (getBytes keeps only notes whose reference is still present).
  const removeAdjacentNoteRef = (e: KeyboardEvent): void => {
    if (e.key !== "Backspace" && e.key !== "Delete") return;
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const range = sel.getRangeAt(0);
    if (!range.collapsed) return;
    const c = range.startContainer, o = range.startOffset;
    const adj = e.key === "Backspace"
      ? (c.nodeType === 1 ? (o > 0 ? c.childNodes[o - 1] : null) : (o === 0 ? c.previousSibling : null))
      : (c.nodeType === 1 ? c.childNodes[o] : (o === (c.textContent?.length ?? 0) ? c.nextSibling : null));
    if (adj && adj.nodeType === 1 && (adj as HTMLElement).classList.contains("docx-fnref")) {
      e.preventDefault();
      (adj as HTMLElement).remove();
      mark(); // reflow drops the orphaned note; the save omits it
    }
  };
  for (const r of regions) {
    // Typing coalesces into one undo step per run; band typing only closes runs.
    r.addEventListener("input", () => mark(r === doc ? "t" : "hf"));
    r.addEventListener("keydown", removeAdjacentNoteRef);
    r.addEventListener("focusin", (e) => {
      // A table cell is its own editing host nested in the region; target it directly so
      // toolbar commands act inside the cell instead of stealing focus back to the region.
      const cell = (e.target as HTMLElement | null)?.closest?.(".docx-cell") as HTMLElement | null;
      activeEl = cell && r.contains(cell) ? cell : r;
    });
  }
  // The toolbar (formatting controls + track-changes wiring + the overflow row) lives in
  // its own module; it returns the change-button toggle to hook into the reflow cycle.
  const { updateChangeButtons, addDocStyles: addToolbarStyles, teardown: teardownToolbar } = setupToolbar({
    toolbar, wrap, doc, regions, caps, options, parts, adapter, getActiveEl: () => activeEl, mark,
    // Through the handler when a session owns the stack, exactly as Ctrl+Z does: a toolbar
    // button that went straight to the snapshot history would undo a peer's work.
    undo: () => (undoHandler ? undoHandler.undo() : history.undo()),
    redo: () => (undoHandler ? undoHandler.redo() : history.redo()),
    positionCards, addThreadCard, setActiveComment, allocId, freshParaId, insertImage, styleBar: bottomLeft,
    newStyles, newStyleCss, vertical: isVertical(),
    insertSectionBreak: sectionBreakBtn ? () => { insertSectionBreak(); reflow(); applyZoom(); mark(); } : null,
    insertBreakDialog: sectionBreakBtn ? () => sectionBreakBtn.click() : null,
    insertNote: (kind, text) => insertNote(kind, text),
    insertShape: caps.shapes === true ? shapeEdit?.insert : undefined,
    shapeGallery: adapter.shapes?.gallery ? () => adapter.shapes!.gallery!() : undefined,
    shapeTextBox: !adapter.shapes?.gallery || !!adapter.shapes.textBox,
    insertChart: chartEdit?.insert,
    insertFormField: caps.formFields?.length ? formFields.insert : undefined,
    editBand: paginated && caps.headerFooter ? (kind) => editBand(kind) : undefined,
    updateAllFields: () => fieldBar.updateAll(),
  });
  addDocStyles = addToolbarStyles;
  // Find/replace lives at the right end of the top toolbar (its own margin
  // pushes it past the layout-managed items; the overflow logic ignores it).
  findReplace.toggleBtn.className = "";
  findReplace.toggleBtn.style.marginLeft = "auto";
  toolbar.appendChild(findReplace.toggleBtn);

  // On-device writing assist (translate / elaborate / shorten / write), default on. localml is
  // loaded lazily the first time an action runs, so this stays free until used.
  const assist = options.assist !== false ? setupAssist({ doc, wrap, regions, locale: getLocale() }) : null;
  if (assist) toolbar.appendChild(assist.control);

  afterReflow = () => { updateChangeButtons(); outline.refresh(); };
  updateChangeButtons();

  if (options.readOnly) readOnly.set(true);

  const api: RichEditor = {
    isDirty() {
      return !readFailed && dirty;
    },
    async getBytes() {
      if (readFailed || !dirty) return original.slice();
      const editedParts: { path: string; html: string }[] = [];
      // Use the band's own part path when it came from the file; a band created in-editor
      // has none, so fall back to the "header"/"footer" sentinel the adapters create from.
      const keep = (b: HTMLElement) => !isBandEmpty(b) || removedBands.has(b);
      // A removed header/footer from the file is saved empty, so it shows on no page.
      if (!header && removedDefault.has("header") && parts.headerPath) editedParts.push({ path: parts.headerPath, html: "<p></p>" });
      if (!footer && removedDefault.has("footer") && parts.footerPath) editedParts.push({ path: parts.footerPath, html: "<p></p>" });
      if (header && !isBandEmpty(header)) editedParts.push({ path: parts.headerPath ?? "header", html: header.innerHTML });
      if (footer && !isBandEmpty(footer)) editedParts.push({ path: parts.footerPath ?? "footer", html: footer.innerHTML });
      // First/even variants: saved whenever their flag is on (toggling off drops them), even when
      // empty, so an enabled-but-blank variant means a blank first/even page (which odt can only
      // represent by writing the empty element). The sentinel paths tell the adapter the slot.
      if (geometry.titlePage && headerFirst) editedParts.push({ path: parts.headerFirst?.path ?? "header:first", html: headerFirst.innerHTML });
      if (geometry.titlePage && footerFirst) editedParts.push({ path: parts.footerFirst?.path ?? "footer:first", html: footerFirst.innerHTML });
      if (geometry.evenOdd && headerEven) editedParts.push({ path: parts.headerEven?.path ?? "header:even", html: headerEven.innerHTML });
      if (geometry.evenOdd && footerEven) editedParts.push({ path: parts.footerEven?.path ?? "footer:even", html: footerEven.innerHTML });
      for (const { el, path } of secBands.values()) if (keep(el)) editedParts.push({ path, html: el.innerHTML }); // distinct per-section bands
      // Footnote / endnote bodies still referenced in the body, in document order.
      const refIds = new Set(Array.from(doc.querySelectorAll(".docx-fnref")).map((r) => noteKey(r.getAttribute("data-fn-kind") === "endnote" ? "endnote" : "footnote", r.getAttribute("data-fn-id") ?? "")));
      const notes: Note[] = [];
      for (const [key, nb] of noteBands) if (refIds.has(key)) notes.push({ id: nb.id, kind: nb.kind, html: nb.el.innerHTML });

      // The page-wide font/size set on the surface (a new document's default) is stored as the
      // document default, so the file opens in the font it was written in.
      const docDefaults = { font: firstFontFamily(doc.style.fontFamily), sizeHalfPt: fontSizeToHalfPt(doc.style.fontSize) };
      // A removed band's part may also be listed as a section's band: the removal wins.
      const gone = new Set([removedDefault.has("header") && !header ? parts.headerPath : null, removedDefault.has("footer") && !footer ? parts.footerPath : null].filter(Boolean));
      if (gone.size) for (let i = editedParts.length - 1; i >= 0; i--) if (gone.has(editedParts[i]!.path) && editedParts[i]!.html !== "<p></p>") editedParts.splice(i, 1);
      return adapter.write(cleanBody(true), editedParts, getEdits(), geometryDirty ? geometry : undefined, newStyles, notes, docDefaults.font || docDefaults.sizeHalfPt ? docDefaults : undefined);
    },
    undo() {
      if (undoHandler) return void undoHandler.undo();
      history.undo();
    },
    redo() {
      if (undoHandler) return void undoHandler.redo();
      history.redo();
    },
    canUndo() {
      return undoHandler ? undoHandler.canUndo() : history.canUndo();
    },
    canRedo() {
      return undoHandler ? undoHandler.canRedo() : history.canRedo();
    },
    setAuthor(name) {
      options.author = name;
    },
    blockSnapshot() {
      assignBlockIds(doc);
      return [...blockSnapshot(doc)].map(([id, html]) => ({ id, html }));
    },
    applyRemoteBlocks(changes) {
      applyRemoteBlocks(changes);
    },
    setUndoHandler(handler) {
      undoHandler = handler;
    },
    setPrintHandler(handler) {
      printHandler = handler;
    },
    setReadingMode,
    setReadOnly(on) {
      readOnly.set(on);
    },
    isReadOnly() {
      return readOnly.on() || readFailed;
    },
    closeTopmost() {
      return closeTopmost(wrap);
    },
    readProblem() {
      return readProblem;
    },
    getText() {
      return plainText(doc);
    },
    focus() {
      if (!readFailed) doc.focus({ preventScroll: true });
    },
    saveLosses() {
      return readFailed ? [] : wordLosses(adapter);
    },
    printClone() {
      return printClone();
    },
    setPeerCarets(carets) {
      peerCarets.set(carets as PeerCaret[]);
    },
    setSelectionReporter(handler) {
      selectionReporter = handler;
      if (handler) handler(caretPosition()); // visible now, not once they next move
    },
    docExtras() {
      return docExtraList();
    },
    setDocExtrasReporter(handler) {
      extrasReporter = handler;
      lastExtrasSig = handler ? JSON.stringify(docExtraList()) : null;
    },
    applyRemoteDocExtras(extras) {
      applyingRemoteExtras = true;
      try {
        const bands = new Map(bandEntries().map((b) => [b.path, b.el]));
        const commentEntries = extras
          .filter((e) => e.kind.startsWith("comment:"))
          .map((e) => ({ kind: e.kind.slice("comment:".length), key: e.id, value: e.value }));
        if (commentEntries.length) mergeEdits(commentEntries);
        for (const extra of extras) {
          if (extra.kind === "band") {
            const el = bands.get(extra.id);
            // A band this document does not have is left alone: creating one would give
            // the page a header nobody asked this side for.
            if (el && el.innerHTML !== extra.value) el.innerHTML = extra.value;
          } else if (extra.kind === "note") {
            const nb = noteBands.get(extra.id);
            if (!nb) continue;
            try {
              const note = JSON.parse(extra.value) as { html: string };
              if (nb.el.innerHTML !== note.html) nb.el.innerHTML = note.html;
            } catch {
              /* unreadable; leave the note as it is */
            }
          } else if (extra.kind === "geometry") {
            try {
              Object.assign(geometry, JSON.parse(extra.value) as object);
              geometryDirty = true;
            } catch {
              /* unreadable; keep the page as it is */
            }
          } else if (extra.kind === "styles") {
            try {
              const list = JSON.parse(extra.value) as typeof newStyles;
              newStyles.length = 0;
              newStyles.push(...list);
            } catch {
              /* unreadable; keep the styles as they are */
            }
          }
        }
        dirty = true;
        options.onChange?.();
        reportDocExtras();
        reflow();
      } finally {
        applyingRemoteExtras = false;
      }
    },
    setBlockReporter(handler) {
      blockReporter = handler;
      // The baseline is what the document looks like now. Subscribing is not an edit, and
      // the first report after it must describe one.
      lastBlocks = handler ? blockSnapshot(doc) : null;
    },
    destroy() {
      destroyed = true;
      cancelAnimationFrame(firstFrame);
      window.clearTimeout(previewTimer);
      document.removeEventListener("selectionchange", onSelectionChange);
      peerCarets.teardown();
      for (const u of fontUrls) URL.revokeObjectURL(u);
      window.clearTimeout(reflowTimer);
      repositionObserver.disconnect();
      bodyWatch?.disconnect();
      window.clearTimeout(settleTimer);
      history.teardown();
      teardownToolbar();
      tableEdit?.teardown();
      imageLayout?.teardown();
      shapeEdit?.teardown();
      chartEdit?.teardown();
      formFields.teardown();
      fieldBar.teardown();
      noteBar.teardown();
      outline.teardown();
      findReplace.teardown();
      readOnly.teardown();
      assist?.teardown();
      teardownPageView();
      zoomFold.dispose();
      hfBar?.teardown();
      wrap.remove();
    },
  };
  // A host reading or changing the document before the rest of a split body arrived gets it first.
  const BODY_METHODS = ["getBytes", "getText", "undo", "redo", "blockSnapshot", "applyRemoteBlocks", "setBlockReporter", "saveLosses", "printClone", "applyRemoteDocExtras"] as const;
  for (const key of BODY_METHODS) {
    const fn = api[key];
    if (typeof fn === "function") (api as unknown as Record<string, unknown>)[key] = (...args: unknown[]) => {
      appendRest();
      return (fn as (...a: unknown[]) => unknown).apply(api, args);
    };
  }
  return api;
}
