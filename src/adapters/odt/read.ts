// odt READ: parse an .odt archive into editable HTML, header/footer and comments. Pure
// XML -> HTML; the write half lives in ./write.
import { croppedUrl, pictureLookAttrs, withStyle } from "../../core/picture-look";
import { strFromU8, unzipSync } from "fflate";
import { bytesToBase64, imageLayoutAttrs, placeholderPictureUrl } from "../../core/util";
import { metafileToSvgUrl } from "../docx/metafile";
import { t } from "../../core/i18n";
import { columnBreakHtml } from "../../core/page";
import type { CommentThread, PageBorder, PageGeometry } from "../../core/types";
import { defaultLevel, type LevelSpec, type LvlFmt } from "../../core/liststyle";
import { collectShapeStyles, isShapeTag, shapeHtml, type ShapeCtx } from "./shapes";
import { inlineBlocks } from "../docx/shapes";
import { fieldHtml } from "../../core/feature/form-fields";
import { ODF_ALIGN, escapeHtml, escapeAttr, inlinePass, blockPass, passthroughAttr, serializePassthrough, FMT0, IMG_MIME, odtTableRows } from "./shared";
import type { Fmt, PFmt } from "./shared";
import { collectGraphicStyles, readOdtLayout } from "./image-layout";
import { clipCrop } from "./crop";
import { odtChartSvgUrl, readOdtChart } from "./chart";
import { chartXmlIn, objectDir } from "./chart-hooks";
import type { GraphicStyleInfo } from "./image-layout";
import { EA_ATTR, asianFont, asianSizePt, collectFontFaces, eaFontCss, leadingScript, odtBaseCss, readOdtDefaults, splitScripts, textPropsCss, westernFont } from "./fonts";
import type { FontFaces } from "./fonts";


const hex6 = (v: string | null | undefined): string | undefined => {
  if (!v || v === "transparent") return undefined;
  const m = /^#?([0-9a-fA-F]{6})$/.exec(v.trim());
  return m ? m[1]!.toUpperCase() : undefined;
};
const sizePt = (v: string | null | undefined): number | undefined => {
  if (!v) return undefined;
  const m = /^([\d.]+)pt$/.exec(v.trim());
  return m ? Math.round(parseFloat(m[1]!) * 10) / 10 : undefined;
};

const PX_PER = { cm: 96 / 2.54, mm: 96 / 25.4, in: 96, pt: 96 / 72, px: 1 };
/** ODF length (e.g. "5.2cm", "48pt") to CSS px. */
function lenToPx(v: string | null | undefined): number | undefined {
  if (!v) return undefined;
  const m = /^([\d.]+)(cm|mm|in|pt|px)$/.exec(v.trim());
  return m ? parseFloat(m[1]!) * PX_PER[m[2] as keyof typeof PX_PER] : undefined;
}
/** A signed ODF length (a first-line indent may be negative) to CSS px. */
const signedPx = (v: string | null | undefined): number | undefined => {
  const t = (v ?? "").trim();
  const px = lenToPx(t.replace(/^-/, ""));
  return px === undefined ? undefined : t.startsWith("-") ? -px : px;
};

/** Display-only text effects as CSS: letter spacing, shadow, outline, relief; double underline
    is reported apart since it goes on the <u>. The style stash keeps them on save. */
function textFx(tp: Element | undefined | null): { css: string[]; double: boolean } {
  const css: string[] = [];
  if (!tp) return { css, double: false };
  const ls = tp.getAttribute("fo:letter-spacing");
  const lsPx = ls && ls !== "normal" ? signedPx(ls) : undefined;
  if (lsPx) css.push(`letter-spacing:${Math.round(lsPx * 10) / 10}px`);
  const sh = (tp.getAttribute("fo:text-shadow") ?? "").trim();
  // Offsets alone get a soft grey, as LibreOffice draws them.
  if (sh && sh !== "none") css.push(`text-shadow:${sh.split(/\s+/).every((p) => /^-?[\d.]+[a-z]*$/i.test(p)) ? `${sh} rgba(0,0,0,.35)` : sh}`);
  if (tp.getAttribute("style:text-outline") === "true") css.push("-webkit-text-stroke:0.6px currentColor", "-webkit-text-fill-color:transparent");
  const relief = tp.getAttribute("style:font-relief");
  if (relief === "embossed") css.push("text-shadow:-1px -1px 0 rgba(255,255,255,.8),1px 1px 0 rgba(0,0,0,.35)");
  else if (relief === "engraved") css.push("text-shadow:1px 1px 0 rgba(255,255,255,.8),-1px -1px 0 rgba(0,0,0,.35)");
  const double = tp.getAttribute("style:text-underline-type") === "double" || tp.getAttribute("style:text-underline-style") === "double";
  return { css, double };
}

/** Paragraph properties beyond the basic model, as CSS: first-line indent, right indent, exact /
    at-least / leading line spacing and direction (start/end alignment follows the direction). */
function paraExtraCss(pp: Element | undefined | null): { css: string[]; align?: string; rtl?: boolean } {
  const css: string[] = [];
  if (!pp) return { css };
  const wm = pp.getAttribute("style:writing-mode") ?? "";
  const rtl = wm.startsWith("rl") ? true : undefined;
  if (rtl) css.push("direction:rtl");
  const ti = signedPx(pp.getAttribute("fo:text-indent"));
  if (ti) css.push(`text-indent:${Math.round(ti)}px`);
  const mr = lenToPx(pp.getAttribute("fo:margin-right"));
  if (mr && mr > 0) css.push(`margin-right:${Math.round(mr)}px`);
  const lh = pp.getAttribute("fo:line-height");
  const exact = lh && !lh.endsWith("%") ? lenToPx(lh) : undefined;
  const least = lenToPx(pp.getAttribute("style:line-height-at-least"));
  const gap = lenToPx(pp.getAttribute("style:line-spacing"));
  // At least / leading have no CSS equal: shown near enough, kept on save by the style stash.
  if (exact) css.push(`line-height:${Math.round(exact * 10) / 10}px`);
  else if (least) css.push(`line-height:max(1.15em, ${Math.round(least)}px)`);
  else if (gap) css.push(`line-height:calc(1.15em + ${Math.round(gap)}px)`);
  const raw = pp.getAttribute("fo:text-align") ?? "";
  const align = rtl && (raw === "start" || raw === "end") ? (raw === "start" ? "right" : "left") : undefined;
  return { css, align, rtl };
}

/** Read a uniform page border from a page-layout-properties' fo:border (or fo:border-top). */
function parseOdtPageBorder(props: Element, toPx: (v: string | null) => number | undefined): PageBorder | undefined {
  const v = (props.getAttribute("fo:border") ?? props.getAttribute("fo:border-top") ?? "").trim();
  if (!v || /(^|\s)none(\s|$)/.test(v)) return undefined;
  const wm = /^([\d.]+(?:cm|mm|in|pt|px))/.exec(v);
  const style = /\b(double|dashed|dotted)\b/.exec(v)?.[1] ?? "solid";
  const color = /#([0-9a-fA-F]{6})/.exec(v)?.[1]?.toUpperCase() ?? "000000";
  return { style, widthPx: Math.max(1, Math.round((wm && toPx(wm[1]!)) || 1)), color };
}

/** Page-number format from style:num-format on a page-layout-properties, mapped to our token. */
const ODT_NUMFMT_READ: Record<string, string> = { "1": "decimal", i: "lowerRoman", I: "upperRoman", a: "lowerLetter", A: "upperLetter" };
function odtNumFormat(props: Element): string | undefined {
  return ODT_NUMFMT_READ[props.getAttribute("style:num-format") ?? ""];
}

/** Read context: the archive (for image data), the resolved style maps, and comment state. */
interface ChangeInfo {
  type: "insertion" | "deletion" | "format";
  author: string;
  date: string;
  deleted: string; // for deletions: the removed text
}
interface CellBorders {
  t: string | null;
  r: string | null;
  b: string | null;
  l: string | null;
  bg?: string | null; // fo:background-color, shown on the cell
  va?: string | null; // style:vertical-align
}

interface RCtx {
  files: Record<string, Uint8Array>;
  styles: Map<string, Fmt>;
  paras: Map<string, PFmt>;
  cellStyles: Map<string, CellBorders>;
  listSpecs?: Map<string, (LevelSpec | null)[]>;
  tableMargins: Map<string, { ml?: number; align?: string; width?: string }>; // table style-name -> left indent (px), alignment
  listStyles: Map<string, boolean[]>; // list style-name -> per-level ordered flag
  namedStyles: Set<string>; // ids of named paragraph styles (from styles.xml)
  autoParent: Map<string, string>; // automatic paragraph style-name -> its parent style-name
  namedCharStyles: Set<string>; // ids of named character styles (from styles.xml)
  textAutoParent: Map<string, string>; // automatic text style-name -> its parent style-name
  threads: CommentThread[]; // comments collected while rendering, for the panel
  rangedNames: Set<string>; // annotation names that have a matching annotation-end
  openComment: Set<string>; // comment ranges currently open (reopened per paragraph)
  changes: Map<string, ChangeInfo>; // tracked-change id -> metadata
  openIns: Set<string>; // insertion ranges currently open (reopened per paragraph)
  openFmt?: Set<string>; // format-change ranges currently open (reopened per paragraph)
  handBack?: { close: [RangeKind, string][]; reopen: [RangeKind, string][] }; // ranges a nested element leaves to its parent
  graphicStyles: Map<string, GraphicStyleInfo>; // graphic style-name -> wrap properties
  hoist?: string[]; // block text boxes met in the paragraph being read, to place before it
  paraBreaks: Map<string, ParaBreak>; // paragraph style-name -> section break (the odt sectPr equivalent)
  listStarts: Map<string, number>; // list style-name -> level-1 start number
  listRun: { last: number }; // running end-count of the last level-1 ordered list (for continue-numbering)
  tabStops: Map<string, TabStop[]>; // paragraph style-name -> custom tab stops (px)
  textStash: Map<string, string>; // text style-name -> style XML, when it has unmodeled properties
  paraStash: Map<string, string>; // paragraph style-name -> style XML, when it has unmodeled properties
  masterGeoms: Map<string, string>; // master-page name -> JSON page geometry (for per-section rendering)
  masterBands?: Map<string, { header: string; footer: string; headerLeft?: string; footerLeft?: string; headerFirst?: string; footerFirst?: string }>; // master-page name -> its header/footer HTML (left = even, first = first page)
  notes?: { id: string; kind: "footnote" | "endnote"; html: string }[]; // footnote/endnote bodies, collected inline
  paraText: Map<string, string[]>; // paragraph style-name -> its run font/size CSS (incl. East Asian)
  eaSplit: boolean; // the document sets East Asian fonts/sizes: wrap East Asian text runs
  script: { script: "a" | "l" }; // running script of the current paragraph (weak chars follow it)
  shapes: ShapeCtx; // graphic styles and markers for drawing shapes
  controls?: Map<string, Element>; // form controls (office:forms) by id, for draw:control
  dataStyles?: Map<string, string>; // date/time data style name -> Word date pattern
  autoParas?: Set<string>; // automatic paragraph style names (not usable as a parent)
  textFx?: Map<string, { css: string[]; double: boolean }>; // text style-name -> display-only effects
  hyph?: (styleName: string) => string | null; // a paragraph style's hyphenation language, when it hyphenates
}

/** Date and time data styles as Word patterns (dd/MM/yyyy, HH:mm), by style name. */
function collectDataStyles(docs: (Document | undefined)[]): Map<string, string> {
  const out = new Map<string, string>();
  for (const d of docs) {
    if (!d) continue;
    for (const tag of ["number:date-style", "number:time-style"]) {
      for (const st of Array.from(d.getElementsByTagName(tag))) {
        const name = st.getAttribute("style:name");
        if (!name || out.has(name)) continue;
        const twelve = st.getElementsByTagName("number:am-pm").length > 0;
        let pat = "";
        for (const c of Array.from(st.children)) {
          const long = c.getAttribute("number:style") === "long";
          const textual = c.getAttribute("number:textual") === "true";
          switch (c.tagName) {
            case "number:day": pat += long ? "dd" : "d"; break;
            case "number:month": pat += textual ? (long ? "MMMM" : "MMM") : long ? "MM" : "M"; break;
            case "number:year": pat += long ? "yyyy" : "yy"; break;
            case "number:day-of-week": pat += long ? "dddd" : "ddd"; break;
            case "number:hours": pat += twelve ? (long ? "hh" : "h") : long ? "HH" : "H"; break;
            case "number:minutes": pat += long ? "mm" : "m"; break;
            case "number:seconds": pat += long ? "ss" : "s"; break;
            case "number:am-pm": pat += "AM/PM"; break;
            case "number:text": { const v = c.textContent ?? ""; pat += /[A-Za-z']/.test(v) ? `'${v.replace(/'/g, "")}'` : v; break; }
          }
        }
        if (pat) out.set(name, pat);
      }
    }
  }
  return out;
}
const NUM_SW: Record<string, string> = { i: "\\* roman", I: "\\* ROMAN", a: "\\* alphabetic", A: "\\* ALPHABETIC" };
/** An ODF field's format as a Word switch: a page number's num-format, a date's data style. */
function odfFieldFmt(el: Element, ctx: RCtx): string | null {
  const nf = el.getAttribute("style:num-format");
  if (nf && NUM_SW[nf]) return NUM_SW[nf]!;
  const ds = el.getAttribute("style:data-style-name");
  const pat = ds ? ctx.dataStyles?.get(ds) : undefined;
  return pat ? `\\@ "${pat}"` : null;
}

/** Page geometry (compact JSON) from a style:page-layout-properties element, for per-section
    rendering. Mirrors the docx secGeomJson shape. */
function geomFromLayoutProps(props: Element, lenToPx: (v: string | null) => number | undefined): string | undefined {
  const w = lenToPx(props.getAttribute("fo:page-width"));
  const h = lenToPx(props.getAttribute("fo:page-height"));
  if (!w || !h) return undefined;
  const m = (a: string) => Math.round(Math.max(0, lenToPx(props.getAttribute(`fo:margin-${a}`)) ?? 96));
  const colsEl = props.getElementsByTagName("style:columns")[0];
  const numCols = Number(colsEl?.getAttribute("fo:column-count"));
  const cols = Number.isFinite(numCols) && numCols > 1 ? numCols : undefined;
  const gap = colsEl?.getElementsByTagName("style:column-sep")[0]?.getAttribute("style:width");
  const wm = props.getAttribute("style:writing-mode") ?? "";
  const x = odtColumnsAndUsage(props, lenToPx, w - m("left") - m("right"));
  return JSON.stringify({ w: Math.round(w), h: Math.round(h), mt: m("top"), mr: m("right"), mb: m("bottom"), ml: m("left"), cols, colGap: cols ? Math.round(x.gap ?? lenToPx(gap) ?? 36) : undefined, vertical: wm.startsWith("tb") || undefined, rtl: wm.startsWith("rl") || undefined, pageBorder: parseOdtPageBorder(props, lenToPx), pageNumFormat: odtNumFormat(props), start: x.start, colSep: x.colSep, colWidths: x.colWidths, colSpaces: x.colSpaces });
}

/** A page layout's column gap, separator line and unequal widths, and what its page-usage says:
    "right" / "left" start the section on an odd / even page, "mirrored" mirrors the margins. */
function odtColumnsAndUsage(props: Element, lenToPx: (v: string | null) => number | undefined, contentW: number): { gap?: number; colSep?: true; colWidths?: number[]; colSpaces?: number[]; start?: "oddPage" | "evenPage"; mirror?: true } {
  const out: ReturnType<typeof odtColumnsAndUsage> = {};
  const usage = props.parentElement?.getAttribute("style:page-usage");
  if (usage === "right") out.start = "oddPage";
  else if (usage === "left") out.start = "evenPage";
  else if (usage === "mirrored") out.mirror = true;
  const colsEl = props.getElementsByTagName("style:columns")[0];
  const n = Number(colsEl?.getAttribute("fo:column-count"));
  if (!colsEl || !(n > 1)) return out;
  const g = lenToPx(colsEl.getAttribute("fo:column-gap"));
  if (g != null) out.gap = g;
  const sep = colsEl.getElementsByTagName("style:column-sep")[0];
  if (sep && (sep.getAttribute("style:style") ?? "solid") !== "none" && (lenToPx(sep.getAttribute("style:width")) ?? 1) > 0) out.colSep = true;
  const cs = Array.from(colsEl.getElementsByTagName("style:column"));
  const rel = cs.map((c) => parseFloat(c.getAttribute("style:rel-width") ?? ""));
  if (cs.length === n && rel.every((r) => r > 0) && new Set(rel).size > 1) {
    const sum = rel.reduce((a, b) => a + b, 0);
    const ind = (c: Element, a: string) => lenToPx(c.getAttribute(a)) ?? 0;
    out.colWidths = cs.map((c, i) => Math.round((rel[i]! / sum) * contentW - ind(c, "fo:start-indent") - ind(c, "fo:end-indent")));
    out.colSpaces = cs.slice(0, -1).map((c, i) => Math.round(ind(c, "fo:end-indent") + ind(cs[i + 1]!, "fo:start-indent")));
  }
  return out;
}

/** Map master-page name -> its page-layout geometry (JSON), so a section that switches master
    page renders at that page's size/orientation/margins/columns. */
function collectMasterGeoms(stylesXml: Uint8Array | undefined, lenToPx: (v: string | null) => number | undefined): Map<string, string> {
  const map = new Map<string, string>();
  if (!stylesXml) return map;
  const doc = new DOMParser().parseFromString(strFromU8(stylesXml), "application/xml");
  const layouts = new Map<string, Element>();
  for (const pl of Array.from(doc.getElementsByTagName("style:page-layout"))) {
    const name = pl.getAttribute("style:name");
    const props = pl.getElementsByTagName("style:page-layout-properties")[0];
    if (name && props) layouts.set(name, props);
  }
  for (const mp of Array.from(doc.getElementsByTagName("style:master-page"))) {
    const mname = mp.getAttribute("style:name");
    const props = layouts.get(mp.getAttribute("style:page-layout-name") ?? "");
    const g = props ? geomFromLayoutProps(props, lenToPx) : undefined;
    if (mname && g) map.set(mname, g);
  }
  return map;
}

/** A paragraph's custom tab stops, shared (as JSON) with the editor and the docx adapter. */
interface TabStop {
  pos: number; // px
  val: string; // left | center | right | decimal
  leader?: string; // "dot" for a dotted leader
}
const ODT_TAB_TYPE: Record<string, string> = { left: "left", center: "center", right: "right", char: "decimal" };

/** Index paragraph-family styles' tab stops (style:tab-stops), in px. */
function collectTabStops(doc: Document, lenToPx: (v: string | null) => number | undefined): Map<string, TabStop[]> {
  const map = new Map<string, TabStop[]>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:family") !== "paragraph") continue;
    const name = st.getAttribute("style:name");
    const tabs = st.getElementsByTagName("style:tab-stops")[0];
    if (!name || !tabs) continue;
    const stops = Array.from(tabs.getElementsByTagName("style:tab-stop"))
      .map((tb) => ({
        pos: Math.round(lenToPx(tb.getAttribute("style:position")) ?? 0),
        val: ODT_TAB_TYPE[tb.getAttribute("style:type") ?? "left"] ?? "left",
        leader: tb.getAttribute("style:leader-style") && tb.getAttribute("style:leader-style") !== "none" ? "dot" : undefined,
      }))
      .filter((s) => s.pos > 0);
    if (stops.length) map.set(name, stops);
  }
  return map;
}

/** A paragraph style's section break: a page break before/after and/or a new page master. */
interface ParaBreak {
  before?: string; // fo:break-before
  after?: string; // fo:break-after
  master?: string; // style:master-page-name (a new page sequence, i.e. a section)
}

/** Index paragraph-family styles whose break / master-page makes them a section boundary. */
function collectParaBreaks(doc: Document): Map<string, ParaBreak> {
  const map = new Map<string, ParaBreak>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:family") !== "paragraph") continue;
    const name = st.getAttribute("style:name");
    if (!name) continue;
    const pp = st.getElementsByTagName("style:paragraph-properties")[0];
    const before = pp?.getAttribute("fo:break-before") ?? undefined;
    const after = pp?.getAttribute("fo:break-after") ?? undefined;
    const master = st.getAttribute("style:master-page-name") ?? undefined;
    if (before || after || master) map.set(name, { before, after, master });
  }
  return map;
}

/** Parse text:tracked-changes into a map of change id -> metadata. */
function readChanges(body: Element): Map<string, ChangeInfo> {
  const map = new Map<string, ChangeInfo>();
  const tc = body.getElementsByTagName("text:tracked-changes")[0];
  if (!tc) return map;
  for (const region of Array.from(tc.getElementsByTagName("text:changed-region"))) {
    const id = region.getAttribute("text:id") ?? region.getAttribute("xml:id") ?? "";
    if (!id) continue;
    const ins = region.getElementsByTagName("text:insertion")[0];
    const del = region.getElementsByTagName("text:deletion")[0];
    const fmt = region.getElementsByTagName("text:format-change")[0];
    const info = (ins ?? del ?? fmt)?.getElementsByTagName("office:change-info")[0];
    const author = info?.getElementsByTagName("dc:creator")[0]?.textContent ?? "";
    const date = info?.getElementsByTagName("dc:date")[0]?.textContent ?? "";
    if (ins) map.set(id, { type: "insertion", author, date, deleted: "" });
    else if (del) {
      const deleted = Array.from(del.getElementsByTagName("text:p")).map((p) => p.textContent ?? "").join("\n");
      map.set(id, { type: "deletion", author, date, deleted });
    } else if (fmt) map.set(id, { type: "format", author, date, deleted: "" });
  }
  return map;
}
/** A tracked formatting change as the engine's change span; ODF keeps no previous formatting. */
const fmtChangeOpen = (c: ChangeInfo | undefined): string => {
  const who = c?.author ? `${c.author}${c.date ? " – " + c.date.slice(0, 10) : ""}` : "";
  return `<span class="docx-rpr-change" data-old="{}" data-rev-author="${escapeAttr(c?.author ?? "")}" data-rev-date="${escapeAttr(c?.date ?? "")}" title="${escapeAttr(who)}">`;
};
const revAttrs = (c: ChangeInfo | undefined): string =>
  ` data-author="${escapeAttr(c?.author ?? "")}" data-date="${escapeAttr(c?.date ?? "")}"`;

/** Read a comment's author/date/text from an office:annotation element. */
function readAnnotation(an: Element): { author: string; date: string; text: string; resolved: boolean } {
  const author = an.getElementsByTagName("dc:creator")[0]?.textContent ?? "";
  const date = an.getElementsByTagName("dc:date")[0]?.textContent ?? "";
  const text = Array.from(an.getElementsByTagName("text:p"))
    .map((p) => p.textContent ?? "")
    .join("\n")
    .trim();
  const resolved = an.getAttribute("loext:resolved") === "true" || an.getAttribute("officeooo:resolved") === "true";
  return { author, date, text, resolved };
}

/** The clickable reference marker for a comment, carrying its metadata for save + panel. */
function commentRef(name: string, m: { author: string; date: string; text: string; resolved: boolean }, an?: Element): string {
  const meta = m.author ? `${m.author}${m.date ? " – " + m.date.slice(0, 10) : ""}` : "";
  // The body as read (lists, styled paragraphs), written back while its text is unchanged.
  const keep = an && Array.from(an.children).some((c) => (c.tagName === "text:p" ? c.attributes.length > 0 || c.children.length > 0 : !/^(dc|meta):/.test(c.tagName))) ? ` data-odt-annot="${escapeAttr(serializePassthrough(an))}"` : "";
  return (
    `<span class="docx-comment-ref" contenteditable="false"${keep} data-comment-id="${escapeAttr(name)}" data-comment-paraid="${escapeAttr(name)}"` +
    ` data-comment-author="${escapeAttr(m.author)}" data-comment-date="${escapeAttr(m.date)}" data-comment-text="${escapeAttr(m.text)}"` +
    `${m.resolved ? ' data-comment-resolved="1"' : ""} data-comment-meta="${escapeAttr(meta)}"` +
    ` title="${escapeAttr(meta ? meta + ": " + m.text : m.text)}">\u{1F4AC}</span>`
  );
}

// Bookmark markers. ODF pairs start/end by name, so the name doubles as the engine's pairing id.
function bmStartHtml(name: string): string {
  return `<a class="docx-bookmark" data-rdoc-bm="${escapeAttr(name)}" data-rdoc-bm-id="${escapeAttr(name)}" contenteditable="false"></a>`;
}
function bmEndHtml(name: string): string {
  return `<a class="docx-bookmark-end" data-rdoc-bm-id="${escapeAttr(name)}" data-rdoc-bm-end="${escapeAttr(name)}" contenteditable="false"></a>`;
}
// A caption auto-number (text:sequence) -> a seq field the engine renumbers; data-seq keeps the
// sequence name verbatim so it groups and round-trips.
function seqFieldHtml(name: string, cached: string): string {
  return `<span class="docx-field docx-field-seq" data-field="seq" data-seq="${escapeAttr(name)}" contenteditable="false">${escapeHtml(cached)}</span>`;
}
// A live document field (PAGE / NUMPAGES / DATE / TIME / AUTHOR / FILENAME); the same span the
// engine recomputes and the odt writer serializes back to the matching ODF field element.
function infoFieldHtml(kind: string, cached: string, display?: string | null, fmt?: string | null, dataStyle?: string | null): string {
  // A file-name field chooses what it shows (name, name-and-extension, path, full); carrying
  // it means the writer can put back what the document asked for instead of guessing.
  const d = display ? ` data-field-display="${escapeAttr(display)}"` : "";
  const f = fmt ? ` data-field-fmt="${escapeAttr(fmt)}"` : "";
  const ds = fmt && dataStyle ? ` data-odt-ds="${escapeAttr(dataStyle)}" data-odt-ds-fmt="${escapeAttr(fmt)}"` : "";
  return `<span class="docx-field" data-field="${kind}"${d}${f}${ds} contenteditable="false">${escapeHtml(cached)}</span>`;
}

/** A draw:frame holding a draw:image -> an <img> with a data URL; otherwise passthrough. The
 *  frame is stashed (data-odt-xml) so its layout + the draw:image href survive a save, and its
 *  wrap/anchor surfaces as data-rdoc-* so the image toolbar can edit it. */
function imageHtml(frame: Element, ctx: RCtx): string {
  const imgEl = frame.getElementsByTagName("draw:image")[0];
  const rawHref = imgEl?.getAttribute("xlink:href") ?? "";
  const href = rawHref.replace(/^\.\//, "");
  const bytes = href ? ctx.files[href] : undefined;
  const obj = frame.getElementsByTagName("draw:object")[0] ?? frame.getElementsByTagName("draw:object-ole")[0];
  const w = lenToPx(frame.getAttribute("svg:width"));
  const h = lenToPx(frame.getAttribute("svg:height"));
  const dims = (w ? ` width="${Math.round(w)}"` : "") + (h ? ` height="${Math.round(h)}"` : "");
  // A turned picture: draw:transform="rotate (a) translate (x y)" in place of svg:x / svg:y.
  const tm = /rotate\s*\(\s*(-?[\d.e+-]+)\s*\)\s*translate\s*\(\s*(\S+)\s+([^)\s]+)\s*\)/.exec(frame.getAttribute("draw:transform") ?? "");
  const a = tm ? Number(tm[1]) : 0;
  const rot = tm && Number.isFinite(a) ? Math.round(((((-a * 180) / Math.PI) % 360) + 360) % 360 * 100) / 100 : 0;
  const layout = readOdtLayout(frame, ctx.graphicStyles, lenToPx);
  if (tm && layout && w && h) {
    // Its unturned box: the turned corner's offset less the corner's turn about the centre.
    const c = Math.cos(-a), sn = Math.sin(-a), tx = lenToPx(tm[2]!) ?? 0, ty = lenToPx(tm[3]!) ?? 0;
    layout.x = Math.round(tx + (w / 2) * c - (h / 2) * sn - w / 2);
    layout.y = Math.round(ty + (w / 2) * sn + (h / 2) * c - h / 2);
  }
  const lay = imageLayoutAttrs(layout);
  const alt = frame.getElementsByTagName("svg:desc")[0]?.textContent ?? frame.getElementsByTagName("svg:title")[0]?.textContent ?? "";
  // An embedded object: its replacement picture (or a labelled box) for the bar to size and wrap.
  if (obj && w && h) {
    // A chart: editable, drawn from its data when its replacement cannot be shown.
    const chartXml = obj.tagName === "draw:object" ? chartXmlIn(ctx.files, objectDir(obj.getAttribute("xlink:href"))) : undefined;
    const chart = chartXml ? readOdtChart(chartXml) : undefined;
    const src = (bytes && previewUrl(bytes)) || (chart && odtChartSvgUrl(chart, w, h)) || placeholderPictureUrl(t("embeddedObject"), w, h);
    return `<img${chart ? ' class="docx-chart"' : ""} src="${escapeAttr(src)}" alt="${escapeAttr(alt)}" data-rdoc-ole="" contenteditable="false"${passthroughAttr(frame)}${dims}${lay}>`;
  }
  // A linked picture: a labelled box standing for the file, which only the link names.
  if (!bytes && imgEl && w && h && /^(?:[a-z][\w+.-]*:|\.\.\/|\/)/i.test(rawHref) && !imgEl.getElementsByTagName("office:binary-data").length) {
    const last = rawHref.split(/[\\/]/).pop() || rawHref;
    let name = last;
    try { name = decodeURIComponent(last); } catch { /* shown as written */ }
    return `<img src="${escapeAttr(placeholderPictureUrl(name, w, h))}" alt="${escapeAttr(alt)}" contenteditable="false"${passthroughAttr(frame)} data-rdoc-link="${escapeAttr(rawHref)}" data-rdoc-nodata="1"${dims}${lay}>`;
  }
  if (!bytes) return inlinePass(frame); // can't resolve (object without a size, unknown): keep verbatim
  const ext = (href.split(".").pop() ?? "png").toLowerCase();
  const mime = IMG_MIME[ext] ?? "image/png";
  // A cropped picture shows only its kept part, stretched to the frame as LibreOffice does.
  const gstyle = ctx.graphicStyles.get(frame.getAttribute("draw:style-name") ?? "");
  const crop = clipCrop(gstyle?.clip, bytes, lenToPx);
  const dataUrl = `data:${mime};base64,${bytesToBase64(bytes)}`;
  const src = crop ? croppedUrl(dataUrl, crop, w, h) : dataUrl;
  const cropAttr = crop ? ` data-rdoc-crop="${crop.join(",")}"` : "";
  // Mirroring and a plain solid border, as the picture bar edits them.
  const mir = (gstyle?.mirror ?? "").split(/\s+/);
  const flip = (mir.includes("horizontal") ? "h" : "") + (mir.includes("vertical") ? "v" : "");
  const bm = /^([\d.]+)(pt|cm|mm|in|px)\s+solid\s+(#[0-9a-f]{6})$/i.exec((gstyle?.border ?? "").trim());
  const bpx = bm ? lenToPx(`${bm[1]}${bm[2]}`) : undefined;
  const pl = pictureLookAttrs(rot, flip, bm && bpx ? { pt: Math.round(bpx * 75) / 100, color: bm[3]!.toLowerCase() } : null);
  return `<img src="${escapeAttr(src)}" alt="${escapeAttr(alt)}" contenteditable="false"${passthroughAttr(frame)}${dims}${withStyle(lay, pl.css)}${pl.attrs}${cropAttr}>`;
}

/** An object's replacement picture as a URL the browser can show, or null (e.g. a StarView metafile). */
function previewUrl(b: Uint8Array): string | null {
  const at = (o: number, ...v: number[]) => v.every((x, i) => b[o + i] === x);
  const mime = at(0, 0x89, 0x50, 0x4e, 0x47) ? "image/png" : at(0, 0xff, 0xd8) ? "image/jpeg" : at(0, 0x47, 0x49, 0x46) ? "image/gif" : at(0, 0x42, 0x4d) ? "image/bmp" : "";
  if (mime) return `data:${mime};base64,${bytesToBase64(b)}`;
  const wmf = at(0, 0xd7, 0xcd, 0xc6, 0x9a) || at(0, 0x01, 0x00, 0x09, 0x00) || at(0, 0x02, 0x00, 0x09, 0x00);
  const emf = at(0, 0x01, 0, 0, 0) && at(40, 0x20, 0x45, 0x4d, 0x46);
  return wmf || emf ? metafileToSvgUrl(b) ?? null : null;
}

/** A draw:frame holding a draw:text-box -> an editable text box (a block one for tables or the page). */
function textBoxHtml(frame: Element, ctx: RCtx, level: "inline" | "block" = "inline"): string | null {
  const kids = Array.from(frame.children).filter((c) => c.tagName !== "svg:title" && c.tagName !== "svg:desc");
  const tb = kids[0];
  if (kids.length !== 1 || tb?.tagName !== "draw:text-box") return null;
  const blocks = Array.from(tb.children);
  const simple = blocks.every((c) => c.tagName === "text:p" || c.tagName === "text:h");
  if (!blocks.every((c) => /^(text:p|text:h|text:list|table:table)$/.test(c.tagName))) return null;
  // Pictures and formulas inside are edited as in the body; a nested box or drawing is not.
  const nested = Array.from(tb.getElementsByTagName("*")).some((c) => c.tagName === "draw:text-box" || isShapeTag(c.tagName));
  if (nested) return null;
  const anchor = frame.getAttribute("text:anchor-type") ?? "paragraph";
  const page = anchor === "page";
  const block = level === "block" || page || !simple;
  if (block && (anchor === "as-char" || anchor === "char" && !simple || (level === "inline" && !ctx.hoist))) return null;
  const w = lenToPx(frame.getAttribute("svg:width")) ?? 192;
  const h = lenToPx(frame.getAttribute("svg:height")) ?? lenToPx(tb.getAttribute("fo:min-height")) ?? 48;
  const gs = ctx.graphicStyles.get(frame.getAttribute("draw:style-name") ?? "");
  const css = [`width:${Math.round(w)}px`, `height:${Math.round(h)}px`];
  const border = parseOdtBorder(gs?.border);
  css.push(border ? `border:${border}` : "border:none");
  // A fill with draw:opacity below 100% shows through.
  const op = gs?.opacity && /%$/.test(gs.opacity) ? Math.max(0, Math.min(100, parseFloat(gs.opacity))) / 100 : 1;
  const bgHex = gs?.bg && /^#[0-9a-f]{6}$/i.test(gs.bg) ? gs.bg : undefined;
  if (gs?.bg && gs.bg !== "transparent") css.push(`background-color:${bgHex && op < 1 ? `rgba(${[1, 3, 5].map((i) => parseInt(bgHex.slice(i, i + 2), 16)).join(", ")}, ${op})` : gs.bg}`);
  const p0 = lenToPx(gs?.padding) ?? 0;
  const pad = [0, 1, 2, 3].map((i) => `${Math.round(lenToPx(gs?.pads?.[i]) ?? p0)}px`).join(" ");
  const jc = gs?.valign === "middle" ? ";justify-content:center" : gs?.valign === "bottom" ? ";justify-content:flex-end" : "";
  // Real blocks in a block box; spans that keep the surrounding paragraph whole otherwise.
  const saved = ctx.hoist;
  ctx.hoist = undefined;
  const inner = blocks.map((c) => blockToHtml(c, ctx)).join("");
  ctx.hoist = saved;
  const body = block ? inner || "<p><br></p>" : inlineBlocks(inner) || '<span class="docx-tb-p"><br></span>';
  const lay = readOdtLayout(frame, ctx.graphicStyles, lenToPx);
  let wrap = lay?.wrap ?? "inline";
  // On the page, text cannot flow around it in the editor: it floats over (or under) the text.
  if (page && wrap !== "behind") wrap = "front";
  let attrs = "";
  if (wrap !== "inline") {
    attrs = ` data-shape-wrap="${wrap}" data-shape-align="${lay?.align ?? "left"}"`;
    if (wrap === "behind" || wrap === "front") {
      // Offsets from the page, its text area or the paragraph, as the style says.
      const ref = (v: string | undefined, def: "page" | "para") => (!v ? def : v === "page-content" ? "margin" : /^page/.test(v) ? "page" : page ? "page" : "para");
      const relh = ref(gs?.hrel, page ? "page" : "para"), relv = ref(gs?.vrel, page ? "page" : "para");
      const hpos = gs?.hpos ?? "", x = Math.round(lay?.x ?? 0), y = Math.round(lay?.y ?? 0);
      // Aligned across its reference rather than offset: placed by that alignment.
      const alignh = /^(left|center|right)$/.test(hpos) ? hpos : "";
      attrs += ` data-shape-relh="${relh}" data-shape-relv="${relv}"${alignh ? ` data-shape-alignh="${alignh}"` : ` data-shape-x="${x}"`} data-shape-y="${y}" style="${alignh ? "" : `left:${x}px;`}top:${y}px"`;
    }
  }
  if (page) attrs += ` data-shape-page="${Number(frame.getAttribute("text:anchor-page-number")) || 1}"`;
  // What was read, so the writer rewrites only what the user then changed.
  const base = { w: Math.round(w), h: Math.round(h), border: border ?? "none", bg: gs?.bg && gs.bg !== "transparent" ? gs.bg : "", pad, wrap, align: lay?.align ?? "left", hrel: gs?.hrel, vrel: gs?.vrel, alpha: op, valign: gs?.valign ?? "" };
  attrs += ` data-odt-base="${escapeAttr(JSON.stringify(base))}"`;
  if (block) {
    return `<div class="docx-shape" contenteditable="false" data-odt-textbox data-odt-block${passthroughAttr(frame)}${attrs}><div class="docx-shape-box" style="${css.join(";")}"><div class="docx-shape-body" contenteditable="true" style="padding:${pad}${jc}">${body}</div></div></div>`;
  }
  return `<span class="docx-shape" contenteditable="false" data-odt-textbox${passthroughAttr(frame)}${attrs}><span class="docx-shape-box" style="${css.join(";")}"><span class="docx-shape-body" contenteditable="true" style="padding:${pad}${jc}">${body}</span></span></span>`;
}

/** A draw:frame holding a draw:object that resolves to an embedded formula -> an equation span
 *  carrying the MathML (the browser renders it natively). The whole frame is stashed (data-odt-xml)
 *  so an untouched equation re-emits verbatim and its Object sub-document survives the save. Returns
 *  null when the frame is not a formula, so the caller can fall back to image handling. */
function frameMathHtml(frame: Element, ctx: RCtx): string | null {
  const obj = frame.getElementsByTagName("draw:object")[0];
  const href = (obj?.getAttribute("xlink:href") ?? "").replace(/^\.\//, "");
  if (!href) return null;
  const path = href.endsWith(".xml") ? href : `${href}/content.xml`;
  const bytes = ctx.files[path];
  if (!bytes) return null;
  const mdoc = new DOMParser().parseFromString(strFromU8(bytes), "application/xml");
  const root = mdoc.documentElement;
  if (!root || root.localName !== "math") return null;
  const mathml = new XMLSerializer().serializeToString(root);
  return `<span class="docx-eq" data-rdoc-eq contenteditable="false"${passthroughAttr(frame)}>${mathml}</span>`;
}

// Which style properties the editor models (rebuilt from the DOM on save). Styles
// holding anything else are stashed on the emitted HTML so the writer can merge
// them back instead of silently dropping them document-wide.
const MODELED_ODT_TP = new Set([
  "fo:font-weight", "style:font-weight-asian", "style:font-weight-complex",
  "fo:font-style", "style:font-style-asian", "style:font-style-complex",
  "style:text-underline-style", "style:text-underline-width", "style:text-underline-color",
  "style:text-line-through-style", "style:text-line-through-type",
  "style:text-position", "fo:color", "fo:background-color",
  "fo:font-family", "style:font-name",
  "fo:font-size", "style:font-size-asian", "style:font-size-complex",
  "fo:text-transform", "fo:font-variant",
]);
const MODELED_ODT_PP = new Set([
  "fo:text-align", "fo:margin-left", "fo:line-height", "fo:margin-top", "fo:margin-bottom", "fo:text-indent", "fo:margin-right",
  "fo:background-color", "fo:border", "fo:border-top", "fo:border-right", "fo:border-bottom", "fo:border-left",
  "fo:break-before", "fo:break-after",
]);
/** Map style-name -> the style's XML, for styles carrying properties the editor does not model. */
function collectStyleStashes(doc: Document, family: "text" | "paragraph"): Map<string, string> {
  const out = new Map<string, string>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:family") !== family) continue;
    const name = st.getAttribute("style:name");
    if (!name) continue;
    let unmodeled = false;
    for (const child of Array.from(st.children)) {
      if (family === "text" && child.tagName === "style:text-properties") {
        for (const a of Array.from(child.attributes)) if (!MODELED_ODT_TP.has(a.name)) { unmodeled = true; break; }
        // Non-solid underline/strike flavours are beyond what the editor rebuilds.
        const u = child.getAttribute("style:text-underline-style");
        if (u && u !== "none" && u !== "solid") unmodeled = true;
        const lt = child.getAttribute("style:text-line-through-style");
        if (lt && lt !== "none" && lt !== "solid") unmodeled = true;
      } else if (family === "paragraph" && child.tagName === "style:paragraph-properties") {
        for (const a of Array.from(child.attributes)) if (!MODELED_ODT_PP.has(a.name)) { unmodeled = true; break; }
        if (!unmodeled) for (const gc of Array.from(child.children)) if (gc.tagName !== "style:tab-stops") { unmodeled = true; break; }
      } else {
        unmodeled = true; // e.g. text-properties on a paragraph style (its default run font)
      }
      if (unmodeled) break;
    }
    if (unmodeled) out.set(name, serializePassthrough(st));
  }
  return out;
}

/** Map text:style-name -> run formatting, read from the automatic/text styles. */
function collectTextStyles(doc: Document, faces: FontFaces): Map<string, Fmt> {
  const map = new Map<string, Fmt>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:family") !== "text") continue;
    const name = st.getAttribute("style:name");
    if (!name) continue;
    const tp = st.getElementsByTagName("style:text-properties")[0];
    map.set(name, {
      b: tp?.getAttribute("fo:font-weight") === "bold",
      i: tp?.getAttribute("fo:font-style") === "italic",
      u: !!tp && tp.getAttribute("style:text-underline-style") != null && tp.getAttribute("style:text-underline-style") !== "none",
      strike: !!tp && tp.getAttribute("style:text-line-through-style") != null && tp.getAttribute("style:text-line-through-style") !== "none",
      caps: tp?.getAttribute("fo:text-transform") === "uppercase" || undefined,
      smallCaps: tp?.getAttribute("fo:font-variant") === "small-caps" || undefined,
      vertAlign: ((p) => {
        const v = (p ?? "").trim().split(/\s+/)[0] ?? "";
        if (v === "super") return "super";
        if (v === "sub") return "sub";
        const pct = parseFloat(v); // positive % = super, negative = sub
        return Number.isFinite(pct) && pct !== 0 ? (pct > 0 ? "super" : "sub") : undefined;
      })(tp?.getAttribute("style:text-position")),
      color: hex6(tp?.getAttribute("fo:color")),
      bg: hex6(tp?.getAttribute("fo:background-color")),
      font: westernFont(tp, faces),
      sizePt: sizePt(tp?.getAttribute("fo:font-size")),
      eaFont: asianFont(tp, faces),
      eaSizePt: asianSizePt(tp),
    });
  }
  return map;
}

/** Map paragraph style-name -> the CSS of its own style:text-properties (font, size, weight,
    colour, East Asian font/size), so a paragraph renders in its style's run formatting. */
function collectParaTextCss(doc: Document, faces: FontFaces): Map<string, string[]> {
  const map = new Map<string, string[]>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:family") !== "paragraph") continue;
    const name = st.getAttribute("style:name");
    const tp = Array.from(st.children).find((c) => c.tagName === "style:text-properties");
    const css = [...textPropsCss(tp, faces), ...textFx(tp).css];
    if (name && css.length) map.set(name, css);
  }
  return map;
}

/** Text style-name -> its display-only effects, for the styles that have any. */
function collectTextFx(doc: Document): Map<string, { css: string[]; double: boolean }> {
  const map = new Map<string, { css: string[]; double: boolean }>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:family") !== "text") continue;
    const fx = textFx(st.getElementsByTagName("style:text-properties")[0]);
    if (fx.css.length || fx.double) map.set(st.getAttribute("style:name") ?? "", fx);
  }
  return map;
}

/** Whether a paragraph style hyphenates (fo:hyphenate through its parents and the default style),
    and in which language: Chrome hyphenates only text that carries a lang. */
function hyphenation(docs: (Document | undefined)[]): (styleName: string) => string | null {
  type Own = { parent?: string; hyph?: boolean; lang?: string };
  const own = new Map<string, Own>();
  let def: Own = {};
  const read = (st: Element): Own => {
    const tp = Array.from(st.children).find((c) => c.tagName === "style:text-properties");
    const h = tp?.getAttribute("fo:hyphenate");
    const l = tp?.getAttribute("fo:language");
    const c = tp?.getAttribute("fo:country");
    return { parent: st.getAttribute("style:parent-style-name") ?? undefined, hyph: h ? h === "true" : undefined, lang: l && l !== "none" ? (c && c !== "none" ? `${l}-${c}` : l) : undefined };
  };
  for (const d of docs) {
    if (!d) continue;
    for (const st of Array.from(d.getElementsByTagName("style:style"))) if (st.getAttribute("style:family") === "paragraph") own.set(st.getAttribute("style:name") ?? "", read(st));
    const ds = Array.from(d.getElementsByTagName("style:default-style")).find((x) => x.getAttribute("style:family") === "paragraph");
    if (ds) def = read(ds);
  }
  if (!def.hyph && ![...own.values()].some((o) => o.hyph)) return () => null;
  const memo = new Map<string, string | null>();
  return (name) => {
    if (memo.has(name)) return memo.get(name)!;
    let hyph: boolean | undefined, lang: string | undefined;
    const seen = new Set<string>();
    for (let n: string | undefined = name; n && !seen.has(n); n = own.get(n)?.parent) {
      seen.add(n);
      const o = own.get(n);
      hyph ??= o?.hyph;
      lang ??= o?.lang;
    }
    hyph ??= def.hyph;
    lang ??= def.lang;
    const out = hyph ? lang ?? "en" : null;
    memo.set(name, out);
    return out;
  };
}

/** True when any style sets an East Asian font or size, so East Asian runs need their own span. */
const hasAsianProps = (...xml: (Uint8Array | undefined)[]): boolean =>
  xml.some((x) => !!x && /style:(font-name|font-family|font-size)-asian=/.test(strFromU8(x)));

/** Map paragraph style-name -> alignment, read from the paragraph styles. */
function collectParaStyles(doc: Document): Map<string, PFmt> {
  const map = new Map<string, PFmt>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:family") !== "paragraph") continue;
    const name = st.getAttribute("style:name");
    if (!name) continue;
    const pp = st.getElementsByTagName("style:paragraph-properties")[0];
    const more = paraExtraCss(pp);
    const align = more.align ?? ODF_ALIGN[pp?.getAttribute("fo:text-align") ?? ""];
    const extra = more.css.length ? more.css.join(";") : undefined;
    const indentRaw = lenToPx(pp?.getAttribute("fo:margin-left"));
    const indentPx = indentRaw && indentRaw > 0 ? Math.round(indentRaw) : undefined;
    const lh = pp?.getAttribute("fo:line-height");
    const lineHeight = lh && lh.endsWith("%") ? Math.round((parseFloat(lh) / 100) * 100) / 100 : undefined;
    const mt = pp?.getAttribute("fo:margin-top");
    const mb = pp?.getAttribute("fo:margin-bottom");
    const spaceBeforePx = mt != null ? Math.round(lenToPx(mt) ?? 0) : undefined;
    const spaceAfterPx = mb != null ? Math.round(lenToPx(mb) ?? 0) : undefined;
    const pbg = pp?.getAttribute("fo:background-color");
    const shading = pbg && /^#[0-9a-f]{6}$/i.test(pbg) ? pbg.toLowerCase() : undefined;
    const allB = parseOdtBorder(pp?.getAttribute("fo:border"));
    const bparts: string[] = [];
    for (const side of ["top", "right", "bottom", "left"] as const) {
      const c = parseOdtBorder(pp?.getAttribute(`fo:border-${side}`)) ?? allB;
      if (c) bparts.push(`border-${side}:${c}`);
    }
    if (bparts.length) bparts.push("padding:2px 6px");
    const border = bparts.length ? bparts.join(";") : undefined;
    if (align || indentPx || lineHeight || spaceBeforePx !== undefined || spaceAfterPx !== undefined || shading || border || extra)
      map.set(name, { align, indentPx, lineHeight, spaceBeforePx, spaceAfterPx, shading, border, extra });
  }
  return map;
}

const ODT_BORDER_STYLE: Record<string, string> = {
  solid: "solid", dashed: "dashed", dotted: "dotted", double: "double",
  groove: "solid", ridge: "solid", inset: "solid", outset: "solid", fine: "solid",
};
// An fo:border value ("0.5pt solid #000000") -> the editor's "<w>px <style> <#color>", or null.
function parseOdtBorder(v: string | null | undefined): string | null {
  if (!v) return null;
  const s = v.trim();
  if (!s || /^(none|hidden)$/i.test(s)) return null;
  let style = "solid";
  let color = "#000000";
  let w = 1;
  for (const p of s.split(/\s+/)) {
    const lp = p.toLowerCase();
    if (ODT_BORDER_STYLE[lp]) style = ODT_BORDER_STYLE[lp]!;
    else if (/^#[0-9a-f]{3,8}$/i.test(p)) color = p;
    else {
      const px = lenToPx(p);
      if (px) w = Math.max(1, Math.round(px));
    }
  }
  return `${w}px ${style} ${color}`;
}

/** Map table-cell style-name -> its four border specs, resolving fo:border (shorthand),
    per-side fo:border-* and the style:parent-style-name chain. */
function collectCellStyles(doc: Document): Map<string, CellBorders> {
  const raw = new Map<string, { own: CellBorders; parent?: string }>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:family") !== "table-cell") continue;
    const name = st.getAttribute("style:name");
    if (!name) continue;
    const cp = st.getElementsByTagName("style:table-cell-properties")[0];
    const all = cp?.getAttribute("fo:border") ?? undefined;
    const side = (a: string): string | null => parseOdtBorder(cp?.getAttribute(a) ?? all);
    const bg = cp?.getAttribute("fo:background-color");
    raw.set(name, {
      own: { t: side("fo:border-top"), r: side("fo:border-right"), b: side("fo:border-bottom"), l: side("fo:border-left"), bg: bg && /^#[0-9a-f]{6}$/i.test(bg) ? bg.toLowerCase() : bg === "transparent" ? "transparent" : null, va: cp?.getAttribute("style:vertical-align") || null },
      parent: st.getAttribute("style:parent-style-name") ?? undefined,
    });
  }
  const empty: CellBorders = { t: null, r: null, b: null, l: null };
  const resolve = (name: string, seen: Set<string>): CellBorders => {
    const e = raw.get(name);
    if (!e || seen.has(name)) return empty;
    seen.add(name);
    const base = e.parent ? resolve(e.parent, seen) : empty;
    return { t: e.own.t ?? base.t, r: e.own.r ?? base.r, b: e.own.b ?? base.b, l: e.own.l ?? base.l, bg: e.own.bg ?? base.bg, va: e.own.va ?? base.va };
  };
  const map = new Map<string, CellBorders>();
  for (const name of raw.keys()) map.set(name, resolve(name, new Set()));
  return map;
}

/** Map list-style-name -> per-level ordered flag (index = level-1): number style = ordered,
    bullet style = unordered. Lets the reader emit <ol> vs <ul> at each nesting depth. */
function collectListStyles(doc: Document): Map<string, boolean[]> {
  const map = new Map<string, boolean[]>();
  for (const ls of Array.from(doc.getElementsByTagName("text:list-style"))) {
    const name = ls.getAttribute("style:name");
    if (!name) continue;
    const levels: boolean[] = [];
    for (const lvl of Array.from(ls.children)) {
      const n = Number(lvl.getAttribute("text:level")) || levels.length + 1;
      levels[n - 1] = lvl.tagName === "text:list-level-style-number";
    }
    map.set(name, levels);
  }
  return map;
}

const ODF_FMT: Record<string, LvlFmt> = { "1": "decimal", a: "lowerLetter", A: "upperLetter", i: "lowerRoman", I: "upperRoman" };
const PLAIN_BULLETS = new Set(["•", "◦", "▪", "–", "➢", "✓", "○", "■", "●", "-", "*", "‣", "◆", "→"]);
/** Map list-style-name -> each level's format and label in Word's lvlText form, where the
    editor can show it (a number format it knows, a bullet glyph any font has). */
function collectListSpecs(doc: Document): Map<string, (LevelSpec | null)[]> {
  const map = new Map<string, (LevelSpec | null)[]>();
  for (const ls of Array.from(doc.getElementsByTagName("text:list-style"))) {
    const name = ls.getAttribute("style:name");
    if (!name) continue;
    const levels: (LevelSpec | null)[] = [];
    for (const lvl of Array.from(ls.children)) {
      const n = Number(lvl.getAttribute("text:level")) || levels.length + 1;
      let spec: LevelSpec | null = null;
      if (lvl.tagName === "text:list-level-style-number") {
        const fmt = ODF_FMT[lvl.getAttribute("style:num-format") ?? ""];
        const shown = Math.max(1, Math.min(n, Number(lvl.getAttribute("text:display-levels")) || 1));
        const marks = Array.from({ length: shown }, (_, k) => `%${n - shown + k + 1}`).join(".");
        // No prefix nor suffix: taken as unstated (minimal writers), so the usual label shows.
        const bare = !lvl.hasAttribute("style:num-prefix") && !lvl.hasAttribute("style:num-suffix");
        if (fmt && !bare) spec = { fmt, text: `${lvl.getAttribute("style:num-prefix") ?? ""}${marks}${lvl.getAttribute("style:num-suffix") ?? ""}` };
      } else if (lvl.tagName === "text:list-level-style-bullet") {
        const ch = lvl.getAttribute("text:bullet-char") ?? "";
        if (PLAIN_BULLETS.has(ch)) spec = { fmt: "bullet", text: ch };
      }
      levels[n - 1] = spec;
    }
    map.set(name, levels);
  }
  return map;
}

/** Map list-style-name -> its level-1 start-value (when > 1), so a list that begins at N
    round-trips as <ol start="N">. */
function collectListStarts(doc: Document): Map<string, number> {
  const map = new Map<string, number>();
  for (const ls of Array.from(doc.getElementsByTagName("text:list-style"))) {
    const name = ls.getAttribute("style:name");
    if (!name) continue;
    const lvl1 = Array.from(ls.children).find((l) => l.tagName === "text:list-level-style-number" && (l.getAttribute("text:level") ?? "1") === "1");
    const s = Number(lvl1?.getAttribute("text:start-value"));
    if (Number.isFinite(s) && s > 1) map.set(name, s);
  }
  return map;
}

const cssAttrValue = (v: string): string => v.replace(/[\\"]/g, "\\$&");

/** Read named paragraph and character styles from styles.xml into picker lists, the CSS giving
    each its appearance (data-rdoc-style / data-rdoc-cstyle), and the named-id sets, resolving
    style:parent-style-name. Character (family "text") styles contribute run properties only. */
function readOdtStyles(stylesXml: Uint8Array | undefined, faces: FontFaces = new Map()): {
  paragraphStyles: { id: string; name: string }[];
  characterStyles: { id: string; name: string }[];
  styleDefs: { id: string; kind: "paragraph" | "character"; css: Record<string, string> }[];
  css: string;
  noteCss: string;
  namedPara: Set<string>;
  namedChar: Set<string>;
} {
  const namedPara = new Set<string>();
  const namedChar = new Set<string>();
  if (!stylesXml) return { paragraphStyles: [], characterStyles: [], styleDefs: [], css: "", noteCss: "", namedPara, namedChar };
  const doc = new DOMParser().parseFromString(strFromU8(stylesXml), "application/xml");
  const mapFor = (family: string): Map<string, Element> => {
    const m = new Map<string, Element>();
    for (const s of Array.from(doc.getElementsByTagName("style:style"))) {
      if (s.getAttribute("style:family") !== family) continue;
      const id = s.getAttribute("style:name");
      if (id) m.set(id, s);
    }
    return m;
  };
  // `own` = only this style's direct properties (for the edit dialog, so saving does not flatten
  // inherited props in); otherwise the effective CSS, walking style:parent-style-name.
  const cssFor = (byId: Map<string, Element>, id: string, withPara: boolean, seen: Set<string>, own = false): Record<string, string> => {
    const s = byId.get(id);
    if (!s || seen.has(id)) return {};
    seen.add(id);
    const parent = s.getAttribute("style:parent-style-name");
    const out: Record<string, string> = !own && parent ? cssFor(byId, parent, withPara, seen, false) : {};
    const tp = s.getElementsByTagName("style:text-properties")[0];
    if (withPara) {
      const pp = s.getElementsByTagName("style:paragraph-properties")[0];
      const more = paraExtraCss(pp);
      const align = more.align ?? ODF_ALIGN[pp?.getAttribute("fo:text-align") ?? ""];
      if (align && (align !== "left" || more.rtl)) out["text-align"] = align;
      for (const d of more.css) {
        const i = d.indexOf(":");
        out[d.slice(0, i)] = d.slice(i + 1);
      }
      const ml = lenToPx(pp?.getAttribute("fo:margin-left"));
      if (ml && ml > 0) out["margin-left"] = `${Math.round(ml)}px`;
      const mt = pp?.getAttribute("fo:margin-top");
      const mb = pp?.getAttribute("fo:margin-bottom");
      if (mt != null) out["margin-top"] = `${Math.round(lenToPx(mt) ?? 0)}px`;
      if (mb != null) out["margin-bottom"] = `${Math.round(lenToPx(mb) ?? 0)}px`;
      const lh = pp?.getAttribute("fo:line-height");
      if (lh && lh.endsWith("%")) out["line-height"] = String(Math.round((parseFloat(lh) / 100) * 100) / 100);
      const pbg = pp?.getAttribute("fo:background-color");
      if (pbg && /^#[0-9a-f]{6}$/i.test(pbg)) out["background-color"] = pbg;
      const allB = parseOdtBorder(pp?.getAttribute("fo:border"));
      let anyB = false;
      for (const side of ["top", "right", "bottom", "left"] as const) {
        const bc = parseOdtBorder(pp?.getAttribute(`fo:border-${side}`)) ?? allB;
        if (bc) { out[`border-${side}`] = bc; anyB = true; }
      }
      if (anyB) out["padding"] = "2px 6px";
      const tabsEl = pp?.getElementsByTagName("style:tab-stops")[0];
      if (tabsEl) {
        const stops = Array.from(tabsEl.getElementsByTagName("style:tab-stop"))
          .map((tb) => ({ pos: Math.round(lenToPx(tb.getAttribute("style:position")) ?? 0), val: ODT_TAB_TYPE[tb.getAttribute("style:type") ?? "left"] ?? "left", leader: tb.getAttribute("style:leader-style") && tb.getAttribute("style:leader-style") !== "none" ? "dot" : undefined }))
          .filter((s) => s.pos > 0);
        if (stops.length) out["--rdoc-tabstops"] = JSON.stringify(stops);
      }
    }
    const bg = tp?.getAttribute("fo:background-color");
    if (bg && /^#[0-9a-f]{6}$/i.test(bg)) out["background-color"] = bg;
    const fw = tp?.getAttribute("fo:font-weight");
    if (fw) out["font-weight"] = /bold|[6-9]00/.test(fw) ? "bold" : "normal";
    const fs = tp?.getAttribute("fo:font-style");
    if (fs) out["font-style"] = fs === "italic" ? "italic" : "normal";
    const deco: string[] = [];
    if ((tp?.getAttribute("style:text-underline-style") ?? "none") !== "none") deco.push("underline");
    if ((tp?.getAttribute("style:text-line-through-style") ?? "none") !== "none") deco.push("line-through");
    if (deco.length) out["text-decoration"] = deco.join(" ");
    const color = tp?.getAttribute("fo:color");
    if (color && /^#[0-9a-f]{6}$/i.test(color)) out["color"] = color;
    const sz = tp?.getAttribute("fo:font-size");
    if (sz && sz.endsWith("pt")) out["font-size"] = sz;
    const font = westernFont(tp, faces);
    if (font) out["font-family"] = `'${font.replace(/'/g, "")}'`;
    if (!own) {
      // Display-only effects (letter spacing, shadow, outline, relief): not editable style props.
      for (const d of textFx(tp).css) out[d.slice(0, d.indexOf(":"))] = d.slice(d.indexOf(":") + 1);
      if (tp?.getAttribute("fo:hyphenate") === "true") out["hyphens"] = "auto";
      // East Asian font/size, read by the East Asian script spans (not an editable style prop).
      const ef = asianFont(tp, faces);
      if (ef) out["--rdoc-ea-font"] = eaFontCss(ef);
      const es = asianSizePt(tp);
      if (es) out["--rdoc-ea-size"] = `${es}pt`;
    }
    return out;
  };
  let css = "";
  const styleDefs: { id: string; kind: "paragraph" | "character"; css: Record<string, string> }[] = [];
  const collect = (family: string, kind: "paragraph" | "character", attr: string, named: Set<string>, skip: (id: string, s: Element) => boolean): { id: string; name: string }[] => {
    const byId = mapFor(family);
    const list: { id: string; name: string }[] = [];
    for (const [id, s] of byId) {
      if (skip(id, s)) continue;
      named.add(id);
      const name = (s.getAttribute("style:display-name") || id).replace(/_20_/g, " ");
      list.push({ id, name });
      styleDefs.push({ id, kind, css: cssFor(byId, id, kind === "paragraph", new Set(), true) }); // own props, for editing
      const decls = cssFor(byId, id, kind === "paragraph", new Set()); // resolved, for the rendered appearance
      const body = Object.entries(decls).map(([k, v]) => `${k}:${v}`).join(";");
      if (body) css += `.docxedit-doc [${attr}="${cssAttrValue(id)}"]{${body}}\n`;
    }
    list.sort((a, b) => a.name.localeCompare(b.name));
    return list;
  };
  const paragraphStyles = collect("paragraph", "paragraph", "data-rdoc-style", namedPara, (id, s) => /^heading(_20_)?[1-9]$/i.test(id) || id === "Standard" || s.getAttribute("style:class") === "extra");
  const characterStyles = collect("text", "character", "data-rdoc-cstyle", namedChar, () => false);
  // The footnote/endnote body style's inheritable text props, for the note area. ODF names the
  // paragraph style "Footnote" (class "extra", so it is skipped from the picker above); fall back
  // to "Endnote".
  let noteCss = "";
  {
    const paraMap = mapFor("paragraph");
    const noteId = ["Footnote", "Endnote"].find((id) => paraMap.has(id)) ?? null;
    if (noteId) {
      const d = cssFor(paraMap, noteId, true, new Set());
      noteCss = (["font-family", "font-size", "line-height", "color"] as const).filter((k) => d[k]).map((k) => `${k}:${d[k]}`).join(";");
    }
  }
  return { paragraphStyles, characterStyles, styleDefs, css, noteCss, namedPara, namedChar };
}

/** Map an automatic style-name -> its parent style-name (from content.xml), for the given
    family, so a block/run that uses an automatic style derived from a named one still shows it. */
/** Names of the automatic styles of a family (office:automatic-styles). */
function collectAutoNames(doc: Document, family: string): Set<string> {
  const out = new Set<string>();
  for (const auto of Array.from(doc.getElementsByTagName("office:automatic-styles")))
    for (const s of Array.from(auto.children)) if (s.getAttribute("style:family") === family) out.add(s.getAttribute("style:name") ?? "");
  return out;
}

// Parents of automatic styles only (styles.xml also holds named styles with parents).
const autoOnly = (m: Map<string, string>, auto: Set<string>): Map<string, string> => new Map(Array.from(m).filter(([k]) => auto.has(k)));

function collectAutoParents(doc: Document, family: string): Map<string, string> {
  const map = new Map<string, string>();
  for (const s of Array.from(doc.getElementsByTagName("style:style"))) {
    if (s.getAttribute("style:family") !== family) continue;
    const id = s.getAttribute("style:name");
    const parent = s.getAttribute("style:parent-style-name");
    if (id && parent) map.set(id, parent);
  }
  return map;
}

/** Map table style-name -> left indent (px, fo:margin-left) and alignment (table:align). */
function collectTableMargins(doc: Document): Map<string, { ml?: number; align?: string; width?: string }> {
  const map = new Map<string, { ml?: number; align?: string; width?: string }>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:family") !== "table") continue;
    const name = st.getAttribute("style:name");
    if (!name) continue;
    const tp = st.getElementsByTagName("style:table-properties")[0];
    const ml = lenToPx(tp?.getAttribute("fo:margin-left"));
    const a = tp?.getAttribute("table:align");
    const align = a === "center" ? "center" : a === "right" ? "right" : undefined;
    // A width shows only on a table that does not fill the margins.
    const rel = tp?.getAttribute("style:rel-width"), w = lenToPx(tp?.getAttribute("style:width"));
    const width = a && a !== "margins" ? (rel && /%$/.test(rel) ? rel : w && w > 0 ? `${Math.round(w)}px` : undefined) : undefined;
    if ((ml && ml > 0) || align || width) map.set(name, { ml: ml && ml > 0 && !align ? Math.round(ml) : undefined, align, width });
  }
  return map;
}

const wrapFmt = (inner: string, f: Fmt): string => {
  let s = inner;
  const css: string[] = [];
  if (f.color) css.push(`color:#${f.color}`);
  if (f.bg) css.push(`background-color:#${f.bg}`);
  if (f.font) css.push(`font-family:'${f.font.replace(/'/g, "")}'`);
  if (f.sizePt) css.push(`font-size:${f.sizePt}pt`);
  if (f.eaFont) css.push(`--rdoc-ea-font:${eaFontCss(f.eaFont)}`);
  if (f.eaSizePt) css.push(`--rdoc-ea-size:${f.eaSizePt}pt`);
  if (f.caps) css.push("text-transform:uppercase");
  if (f.smallCaps) css.push("font-variant:small-caps");
  if (css.length) s = `<span style="${css.join(";")}">${s}</span>`;
  if (f.vertAlign === "super") s = `<sup>${s}</sup>`;
  else if (f.vertAlign === "sub") s = `<sub>${s}</sub>`;
  if (f.strike) s = `<s>${s}</s>`;
  if (f.u) s = `<u>${s}</u>`;
  if (f.i) s = `<em>${s}</em>`;
  if (f.b) s = `<strong>${s}</strong>`;
  return s;
};

// --- form fields ---------------------------------------------------------------------------
// Form controls (office:forms, placed in the text by draw:control) and the text fields
// text:drop-down / text:text-input read as the editor's form fields.
const FORM = "urn:oasis:names:tc:opendocument:xmlns:form:1.0";
function formControls(body: Element): Map<string, Element> {
  const out = new Map<string, Element>();
  for (const forms of Array.from(body.children).filter((c) => c.tagName === "office:forms"))
    for (const c of Array.from(forms.getElementsByTagName("*"))) {
      if (c.namespaceURI !== FORM) continue;
      const id = c.getAttribute("form:id") ?? c.getAttribute("xml:id");
      if (id) out.set(id, c);
    }
  return out;
}

function controlHtml(dc: Element, ctx: RCtx): string | null {
  const id = dc.getAttribute("draw:control") ?? "";
  const c = ctx.controls?.get(id);
  if (!c) return null;
  const extra = ` data-odt-control="${escapeAttr(id)}" data-odt-draw="${escapeAttr(serializePassthrough(dc))}"`;
  const name = c.getAttribute("form:name") ?? "";
  const opts = (tag: string) => Array.from(c.children).filter((o) => o.tagName === tag);
  switch (c.localName) {
    case "checkbox": {
      const def = c.getAttribute("form:state") === "checked";
      const cur = c.getAttribute("form:current-state");
      return fieldHtml({ kind: "checkbox", name, checked: cur ? cur === "checked" : def, def: def ? "1" : "" }, extra);
    }
    case "listbox": {
      const o = opts("form:option");
      const options = o.map((e) => e.getAttribute("form:label") ?? e.getAttribute("form:value") ?? "");
      const sel = o.findIndex((e) => e.getAttribute("form:current-selected") === "true");
      const dflt = o.findIndex((e) => e.getAttribute("form:selected") === "true");
      return fieldHtml({ kind: "dropdown", name, options, value: options[sel >= 0 ? sel : dflt >= 0 ? dflt : 0] ?? "" }, extra);
    }
    case "combobox": {
      const options = opts("form:item").map((e) => e.getAttribute("form:label") ?? "");
      return fieldHtml({ kind: "combo", name, options, value: c.getAttribute("form:current-value") ?? c.getAttribute("form:value") ?? "" }, extra);
    }
    case "date": {
      const iso = (c.getAttribute("form:current-value") ?? c.getAttribute("form:value") ?? "").slice(0, 10);
      return fieldHtml({ kind: "date", name, date: iso, value: iso, format: "yyyy-MM-dd" }, extra);
    }
    case "text":
    case "formatted-text":
      return fieldHtml({ kind: "text", name }, extra, escapeHtml(c.getAttribute("form:current-value") ?? c.getAttribute("form:value") ?? ""));
  }
  return null;
}

function textFieldHtml(el: Element): string {
  const extra = ` data-odt-field="${el.localName}" data-odt-field-xml="${escapeAttr(serializePassthrough(el))}"`;
  if (el.localName === "text-input") return fieldHtml({ kind: "text", name: el.getAttribute("text:description") ?? "" }, extra, escapeHtml(el.textContent ?? ""));
  const labels = Array.from(el.children).filter((c) => c.tagName === "text:label");
  const options = labels.map((l) => l.getAttribute("text:value") ?? "");
  // Its shown text follows the labels; else the selected label.
  const shown = Array.from(el.childNodes).filter((n) => n.nodeType === 3).map((n) => n.textContent).join("");
  const sel = labels.find((l) => l.getAttribute("text:current-selected") === "true")?.getAttribute("text:value");
  return fieldHtml({ kind: "dropdown", name: el.getAttribute("text:name") ?? "", options, value: shown || sel || options[0] || "" }, extra);
}

// Ranges (insertions, comments, format changes) open across elements. A paragraph reopens the
// ones still open; a nested element closes what it opened and hands it back to its parent.
type RangeKind = "ins" | "comment" | "fmt";
const rangeSet = (ctx: RCtx, k: RangeKind): Set<string> => (k === "ins" ? ctx.openIns : k === "comment" ? ctx.openComment : (ctx.openFmt ??= new Set()));
const rangeOpen = (ctx: RCtx, k: RangeKind, id: string): string =>
  k === "ins" ? `<ins class="docx-ins"${revAttrs(ctx.changes.get(id))}>` : k === "comment" ? `<span class="docx-comment" data-comment-id="${escapeAttr(id)}">` : fmtChangeOpen(ctx.changes.get(id));
const rangeClose = (k: RangeKind): string => (k === "ins" ? "</ins>" : "</span>");

/** The inline content of a nested element, then the ranges it left to its parent to close or reopen. */
function nestedInline(el: Element, ctx: RCtx, mine: [RangeKind, string][], wrap: (inner: string) => string): string {
  const saved = ctx.handBack;
  ctx.handBack = { close: [], reopen: [] };
  const inner = inlineToHtml(el, ctx, false);
  const back = ctx.handBack;
  ctx.handBack = saved;
  let html = wrap(inner);
  for (const [k, id] of back.close) {
    const i = mine.findIndex(([mk, mid]) => mk === k && mid === id);
    if (i >= 0) { mine.splice(i, 1); html += rangeClose(k); }
    else ctx.handBack?.close.push([k, id]);
  }
  for (const [k, id] of back.reopen) { html += rangeOpen(ctx, k, id); mine.push([k, id]); }
  return html;
}

function inlineToHtml(el: Element, ctx: RCtx, top = true): string {
  let html = "";
  const mine: [RangeKind, string][] = [];
  if (top) {
    for (const k of ["ins", "comment", "fmt"] as const) for (const id of rangeSet(ctx, k)) { html += rangeOpen(ctx, k, id); mine.push([k, id]); }
  }
  const openRange = (k: RangeKind, id: string): void => { rangeSet(ctx, k).add(id); mine.push([k, id]); html += rangeOpen(ctx, k, id); };
  const closeRange = (k: RangeKind, id: string): void => {
    if (!rangeSet(ctx, k).delete(id)) return;
    const i = mine.findIndex(([mk, mid]) => mk === k && mid === id);
    if (i >= 0) { mine.splice(i, 1); html += rangeClose(k); }
    else ctx.handBack?.close.push([k, id]); // opened by an enclosing element: it closes it
  };
  for (const node of Array.from(el.childNodes)) {
    if (node.nodeType === 3) {
      const txt = node.textContent ?? "";
      if (!ctx.eaSplit) html += escapeHtml(txt);
      else for (const seg of splitScripts(txt, ctx.script)) html += seg.ea ? `<span ${EA_ATTR}="ea">${escapeHtml(seg.text)}</span>` : escapeHtml(seg.text);
      continue;
    }
    if (node.nodeType !== 1) continue;
    const child = node as Element;
    switch (child.tagName) {
      case "text:span": {
        const sn = child.getAttribute("text:style-name") ?? "";
        const f = ctx.styles.get(sn) ?? FMT0;
        html += nestedInline(child, ctx, mine, (raw) => {
          let inner = wrapFmt(raw, f);
          // Unmodeled style content (letter spacing, asian fonts, ...) rides along for merge-back.
          const rstash = ctx.textStash.get(sn);
          const fx = ctx.textFx?.get(sn);
          if (fx?.double && f.u) inner = inner.replace(/^((?:<(?:strong|em)>)*)<u>/, '$1<u style="text-decoration-style:double">');
          const fxCss = fx?.css.length ? ` style="${escapeAttr(fx.css.join(";"))}"` : "";
          if (rstash && inner) inner = `<span data-odt-rpr="${escapeAttr(rstash)}"${fxCss}>${inner}</span>`;
          // A named character style behind the span (direct, or the parent of an automatic style).
          const eff = ctx.namedCharStyles.has(sn) ? sn : ctx.namedCharStyles.has(ctx.textAutoParent.get(sn) ?? "") ? ctx.textAutoParent.get(sn)! : "";
          if (eff) inner = `<span data-rdoc-cstyle="${escapeAttr(eff)}">${inner}</span>`;
          return inner;
        });
        break;
      }
      case "text:a": {
        const href = child.getAttribute("xlink:href") ?? "";
        html += nestedInline(child, ctx, mine, (inner) => `<a href="${escapeHtml(href)}">${inner}</a>`);
        break;
      }
      case "draw:frame": {
        const box = textBoxHtml(child, ctx);
        if (box?.startsWith("<div")) ctx.hoist!.push(box);
        else html += box ?? frameMathHtml(child, ctx) ?? imageHtml(child, ctx);
        break;
      }
      case "office:annotation": {
        const name = child.getAttribute("office:name") ?? `c${ctx.threads.length}`;
        const m = readAnnotation(child);
        ctx.threads.push({ id: name, author: m.author, date: m.date, text: m.text, reactions: [], paraId: name, replies: [], resolved: m.resolved });
        html += commentRef(name, m, child);
        if (ctx.rangedNames.has(name)) openRange("comment", name);
        break;
      }
      case "office:annotation-end":
        closeRange("comment", child.getAttribute("office:name") ?? "");
        break;
      case "text:change-start": {
        const id = child.getAttribute("text:change-id") ?? "";
        const type = ctx.changes.get(id)?.type;
        if (type === "insertion") openRange("ins", id);
        else if (type === "format") openRange("fmt", id);
        break;
      }
      case "text:change-end": {
        const id = child.getAttribute("text:change-id") ?? "";
        closeRange("ins", id);
        closeRange("fmt", id);
        break;
      }
      case "text:change": {
        // a deletion point: show the removed text struck through, from the changed-region
        const id = child.getAttribute("text:change-id") ?? "";
        const c = ctx.changes.get(id);
        if (c?.type === "deletion") html += `<del class="docx-del"${revAttrs(c)}>${escapeHtml(c.deleted)}</del>`;
        break;
      }
      case "text:line-break":
        html += "<br>";
        break;
      case "text:tab":
        html += `<span class="docx-tab" data-docx-tab="1" contenteditable="false">\t</span>`;
        break;
      case "text:s": {
        const n = parseInt(child.getAttribute("text:c") ?? "1", 10) || 1;
        html += n > 1 ? " ".repeat(n) : " ";
        break;
      }
      case "text:note": {
        // Inline footnote / endnote -> an inline reference + a collected note body (engine renumbers).
        const kind = child.getAttribute("text:note-class") === "endnote" ? "endnote" : "footnote";
        const id = child.getAttribute("text:id") || `rdoc-note-${(ctx.notes?.length ?? 0) + 1}`;
        const body = Array.from(child.children).find((c) => c.tagName === "text:note-body");
        let bodyHtml = "";
        if (body) for (const b of Array.from(body.children)) bodyHtml += blockToHtml(b, ctx);
        ctx.notes?.push({ id, kind, html: bodyHtml || "<p><br></p>" });
        // The stored citation mark. The engine renumbers for display, so the reference is
        // rendered empty; carrying the original lets the writer put it back when nothing
        // renumbered it, instead of saving a note with no mark at all.
        const cite = Array.from(child.children).find((c) => c.tagName === "text:note-citation");
        const citeAttr = cite?.textContent ? ` data-fn-cite="${escapeAttr(cite.textContent)}"` : "";
        html += `<sup class="docx-fnref" data-fn-id="${escapeAttr(id)}" data-fn-kind="${kind}"${citeAttr} contenteditable="false"></sup>`;
        break;
      }
      case "text:ruby": {
        // Furigana: text:ruby-base + text:ruby-text -> an HTML <ruby>base<rt>reading</rt></ruby>.
        const baseEl = Array.from(child.children).find((c) => c.tagName === "text:ruby-base");
        const textEl = Array.from(child.children).find((c) => c.tagName === "text:ruby-text");
        const baseHtml = baseEl ? nestedInline(baseEl, ctx, [], (x) => x) : "";
        const rtHtml = textEl ? escapeHtml(textEl.textContent ?? "") : "";
        html += `<ruby>${baseHtml || "&#8203;"}<rt>${rtHtml}</rt></ruby>`;
        break;
      }
      case "text:bookmark": {
        // A point bookmark -> an empty start/end pair, so the model stays uniform with ranges.
        const name = child.getAttribute("text:name") ?? "";
        if (name) html += bmStartHtml(name) + bmEndHtml(name);
        break;
      }
      case "text:bookmark-start": {
        // ODF pairs start/end by name; reuse the name as the engine's pairing id.
        const name = child.getAttribute("text:name") ?? "";
        if (name) html += bmStartHtml(name);
        break;
      }
      case "text:bookmark-end": {
        const name = child.getAttribute("text:name") ?? "";
        if (name) html += bmEndHtml(name);
        break;
      }
      case "text:bookmark-ref": {
        // A cross-reference to a bookmark; the engine recomputes the text, this cached value shows first.
        const name = child.getAttribute("text:ref-name") ?? "";
        const rf = child.getAttribute("text:reference-format");
        const fmt = rf === "page" ? "page" : rf === "direction" ? "direction" : "text";
        html += `<a class="docx-xref" data-rdoc-xref="${escapeAttr(name)}" data-rdoc-xref-fmt="${fmt}" contenteditable="false">${escapeHtml(child.textContent ?? "")}</a>`;
        break;
      }
      case "draw:control":
        html += controlHtml(child, ctx) ?? inlinePass(child);
        break;
      case "text:drop-down":
      case "text:text-input":
        html += textFieldHtml(child);
        break;
      case "text:sequence":
        html += seqFieldHtml(child.getAttribute("text:name") ?? "Figure", child.textContent ?? "");
        break;
      // Document fields the engine keeps live: page-number / page-count are recomputed per page
      // (so a footer page number is right on every page); date / time / author / file-name keep
      // their cached snapshot and round-trip as real fields instead of degrading to passthrough.
      case "text:page-number":
        html += infoFieldHtml("PAGE", child.textContent ?? "", null, odfFieldFmt(child, ctx));
        break;
      case "text:page-count":
        html += infoFieldHtml("NUMPAGES", child.textContent ?? "", null, odfFieldFmt(child, ctx));
        break;
      case "text:date":
        html += infoFieldHtml("DATE", child.textContent ?? "", null, odfFieldFmt(child, ctx), child.getAttribute("style:data-style-name"));
        break;
      case "text:time":
        html += infoFieldHtml("TIME", child.textContent ?? "", null, odfFieldFmt(child, ctx), child.getAttribute("style:data-style-name"));
        break;
      case "text:author-name":
        html += infoFieldHtml("AUTHOR", child.textContent ?? "");
        break;
      case "text:file-name":
        html += infoFieldHtml("FILENAME", child.textContent ?? "", child.getAttribute("text:display"));
        break;
      default:
        // A drawing shape is drawn over the text where the file puts it (and kept verbatim).
        if (isShapeTag(child.tagName)) {
          html += shapeHtml(child, ctx.shapes, "inline") ?? inlinePass(child);
          break;
        }
        // Unmodelled inline content (bookmarks, notes, change marks, ...) preserved verbatim.
        html += inlinePass(child);
    }
  }
  // Still open: closed here, reopened by the next paragraph (top) or by the parent element.
  for (const [k, id] of mine.reverse()) {
    html += rangeClose(k);
    if (!top) ctx.handBack?.reopen.unshift([k, id]);
  }
  return html;
}

function listToHtml(el: Element, ctx: RCtx, level = 1, styleName = ""): string {
  // A nested text:list usually omits the style-name; inherit the outer one to resolve the level.
  const own = el.getAttribute("text:style-name");
  const style = own || styleName;
  const ordered = ctx.listStyles.get(style)?.[level - 1] ?? false;
  const isItem = (c: Element) => c.tagName === "text:list-item";
  // A top-level ordered list starts at its style's start-value, or continues the previous list
  // when text:continue-numbering / continue-list is set (the odt equivalent of restart/continue).
  let startAttr = "";
  if (level === 1 && ordered) {
    const cont = el.getAttribute("text:continue-numbering") === "true" || el.hasAttribute("text:continue-list");
    const explicit = ctx.listStarts.get(style) ?? 1;
    const start = cont ? ctx.listRun.last + 1 : explicit;
    const count = Array.from(el.children).filter(isItem).length;
    ctx.listRun.last = start - 1 + count;
    if (start > 1) startAttr = ` start="${start}"`;
  }
  let items = "";
  for (const li of Array.from(el.children)) {
    const header = li.tagName === "text:list-header";
    if (!isItem(li) && !header) continue;
    const kids = Array.from(li.children);
    const blocks = kids.filter((c) => c.tagName !== "text:list");
    // One plain paragraph stays inline in the item; anything more is written as blocks.
    const inline = blocks.length === 0 || (blocks.length === 1 && blocks[0]!.tagName === "text:p");
    let inner = "";
    let pstyle = "";
    for (const block of kids) {
      if (block.tagName === "text:list") inner += listToHtml(block, ctx, level + 1, style);
      else if (inline) {
        ctx.script.script = leadingScript(block.textContent ?? "");
        pstyle = block.getAttribute("text:style-name") ?? "";
        const [html, boxes] = withHoist(ctx, () => inlineToHtml(block, ctx));
        inner += boxes + html;
      } else inner += blockToHtml(block, ctx);
    }
    let attrs = pstyle ? ` data-odt-pstyle="${escapeAttr(pstyle)}"` : "";
    if (!inline) attrs += " data-odt-blocks";
    if (header) attrs +=  ' data-odt-header style="list-style-type:none;counter-increment:list-item 0"';
    items += `<li${attrs}>${inner || "<br>"}</li>`;
  }
  const tag = ordered ? "ol" : "ul";
  // The level's format and label, when not the usual one, shown and saved as an editor list style.
  const spec = ctx.listSpecs?.get(style)?.[level - 1];
  const plain = spec && defaultLevel(ordered, level - 1);
  const specAttr = spec && (spec.fmt === "bullet") === !ordered && !(plain!.fmt === spec.fmt && plain!.text === spec.text) ? ` data-rdoc-lfmt="${spec.fmt}" data-rdoc-ltext="${escapeAttr(spec.text)}"` : "";
  // The list style as read, reused on save while the list's kind and label are unchanged.
  let keep = ` data-odt-lsig="${escapeAttr(specAttr ? `${tag}|${spec!.fmt}|${spec!.text}` : `${tag}||`)}"`;
  if (own) keep += ` data-odt-list="${escapeAttr(own)}"`;
  const extra = Array.from(el.attributes).filter((a) => a.name !== "text:style-name").map((a) => [a.name, a.value]);
  if (level === 1 && extra.length) keep += ` data-odt-lattrs="${escapeAttr(JSON.stringify(extra))}"`;
  return `<${tag}${startAttr}${specAttr}${keep}>${items}</${tag}>`;
}

/** Render a table:table to an editable HTML table (cells editable, structure locked and
    preserved as passthrough), mirroring the docx adapter so the engine treats both alike. */
// A table-row style's min-row-height / row-height in px, per document.
const ROW_H = new WeakMap<Document, Map<string, number>>();
function rowHeightPx(tr: Element): number | undefined {
  const name = tr.getAttribute("table:style-name");
  if (!name) return undefined;
  const doc = tr.ownerDocument;
  let m = ROW_H.get(doc);
  if (!m) {
    m = new Map();
    for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
      if (st.getAttribute("style:family") !== "table-row") continue;
      const rp = st.getElementsByTagName("style:table-row-properties")[0];
      const px = lenToPx(rp?.getAttribute("style:min-row-height") ?? rp?.getAttribute("style:row-height"));
      if (px && px > 0) m.set(st.getAttribute("style:name") ?? "", Math.round(px));
    }
    ROW_H.set(doc, m);
  }
  return m.get(name);
}

function odtTableHtml(el: Element, ctx: RCtx): string {
  let rows = "";
  let thead = "";
  for (const tr of odtTableRows(el)) {
    let cells = "";
    const rh = rowHeightPx(tr);
    const trAttr = rh ? ` style="height:${rh}px"` : "";
    for (const tc of Array.from(tr.children)) {
      if (tc.tagName !== "table:table-cell") continue; // skip table:covered-table-cell (covered by a span)
      const span = Number(tc.getAttribute("table:number-columns-spanned")) || 1;
      const rspan = Number(tc.getAttribute("table:number-rows-spanned")) || 1;
      let inner = "";
      for (const child of Array.from(tc.children)) inner += blockToHtml(child, ctx);
      const cs = span > 1 ? ` colspan="${span}"` : "";
      const rs = rspan > 1 ? ` rowspan="${rspan}"` : "";
      const cstyle = tc.getAttribute("table:style-name"); // preserve cell style (borders/bg/padding)
      const cellStyle = cstyle ? ` data-odt-cellstyle="${escapeAttr(cstyle)}"` : "";
      // Resolve the cell style's borders into the editor's per-side model so they show on load.
      const cb = cstyle ? ctx.cellStyles.get(cstyle) : undefined;
      const bAttr = (k: string, spec: string | null | undefined): string => (spec ? ` data-rdoc-b${k}="${spec}"` : "");
      const borders = cb ? bAttr("t", cb.t) + bAttr("r", cb.r) + bAttr("b", cb.b) + bAttr("l", cb.l) : "";
      const css: string[] = [];
      if (cb?.bg && cb.bg !== "transparent") css.push(`background-color:${cb.bg}`);
      if (cb?.va === "middle" || cb?.va === "bottom") css.push(`vertical-align:${cb.va}`);
      const look = css.length ? ` style="${css.join(";")}"` : "";
      cells += `<td${cs}${rs}${cellStyle}${look}${borders}><div class="docx-cell" contenteditable="true">${inner || "<br>"}</div></td>`;
    }
    // Rows of table:table-header-rows repeat on each page: the <thead>.
    if (!rows && tr.parentElement?.tagName === "table:table-header-rows") thead += `<tr${trAttr}>${cells}</tr>`;
    else rows += `<tr${trAttr}>${cells}</tr>`;
  }
  if (thead) rows = `<thead>${thead}</thead><tbody>${rows}</tbody>`;
  // Preserve the table style-name and the column declarations so a structural edit keeps styling.
  const tstyle = el.getAttribute("table:style-name");
  const tableStyle = tstyle ? ` data-odt-tablestyle="${escapeAttr(tstyle)}"` : "";
  const tm = tstyle ? ctx.tableMargins.get(tstyle) : undefined; // table left indent -> margin-left
  const tcss = [tm?.ml ? `margin-left:${tm.ml}px` : "", tm?.width ? `width:${tm.width}` : ""].filter(Boolean).join(";");
  const indStyle = (tcss ? ` style="${tcss}"` : "") + (tm?.align ? ` data-rdoc-talign="${tm.align}"` : "");
  const cols = Array.from(el.children)
    .filter((c) => c.tagName === "table:table-column")
    .map((c) => ({ s: c.getAttribute("table:style-name") ?? "", r: c.getAttribute("table:number-columns-repeated") ?? "1" }));
  const colsAttr = cols.length ? ` data-odt-cols="${escapeAttr(JSON.stringify(cols))}"` : "";
  return `<table class="docx-table" contenteditable="false"${passthroughAttr(el)}${indStyle}${tableStyle}${colsAttr}>${rows}</table>`;
}

/** Run `f` collecting the block text boxes it meets; returns its HTML and theirs. */
function withHoist(ctx: RCtx, f: () => string): [string, string] {
  const saved = ctx.hoist;
  ctx.hoist = [];
  const html = f();
  const boxes = ctx.hoist.join("");
  ctx.hoist = saved;
  return [html, boxes];
}

/** A text:h at its real outline level: h1-h6, levels 7-10 as h6 with data-rdoc-level. Its own
    style (and level) ride along so a save keeps a custom heading style. */
function headingHtml(el: Element, ctx: RCtx, attrs: string): string {
  const lvl = Math.min(10, Math.max(1, parseInt(el.getAttribute("text:outline-level") ?? "1", 10) || 1));
  const tag = `h${Math.min(6, lvl)}`;
  const sn = el.getAttribute("text:style-name") ?? "";
  // An automatic style stands for its parent; one without a parent names no style.
  const named = ctx.autoParent.get(sn) ?? (ctx.autoParas?.has(sn) ? "" : sn);
  let extra = lvl > 6 ? ` data-rdoc-level="${lvl}"` : "";
  if (named) extra += ` data-odt-hstyle="${escapeAttr(named)}" data-odt-hlevel="${lvl}"`;
  const [inner, boxes] = withHoist(ctx, () => inlineToHtml(el, ctx));
  return `${boxes}<${tag}${attrs}${extra}>${inner || "<br>"}</${tag}>`;
}

function blockToHtml(el: Element, ctx: RCtx): string {
  const alignAttr = (): string => {
    const pf = ctx.paras.get(el.getAttribute("text:style-name") ?? "");
    // The paragraph style's own run font/size (the writer ignores these; the style stash keeps them).
    const css: string[] = [...(ctx.paraText.get(el.getAttribute("text:style-name") ?? "") ?? [])];
    // Hyphenation needs the text's language; shown only, the styles keep it.
    const lang = ctx.hyph?.(el.getAttribute("text:style-name") ?? "Standard");
    if (lang) css.push("hyphens:auto");
    const langAttr = lang ? ` lang="${escapeAttr(lang)}"` : "";
    if (!pf) return (css.length ? ` style="${escapeAttr(css.join(";"))}"` : "") + langAttr;
    if (pf.align && (pf.align !== "left" || pf.extra?.includes("direction:rtl"))) css.push(`text-align:${pf.align}`);
    if (pf.indentPx) css.push(`margin-left:${pf.indentPx}px`);
    if (pf.lineHeight) css.push(`line-height:${pf.lineHeight}`);
    if (pf.spaceBeforePx !== undefined) css.push(`margin-top:${pf.spaceBeforePx}px`);
    if (pf.spaceAfterPx !== undefined) css.push(`margin-bottom:${pf.spaceAfterPx}px`);
    if (pf.shading) css.push(`background-color:${pf.shading}`);
    if (pf.border) css.push(pf.border);
    if (pf.extra) css.push(pf.extra);
    return (css.length ? ` style="${escapeAttr(css.join(";"))}"` : "") + langAttr;
  };
  // The named paragraph style behind this block: a direct reference, or the parent of an
  // automatic style. Recorded as data-rdoc-style so it round-trips and drives the style CSS.
  const namedAttr = (): string => {
    const sn = el.getAttribute("text:style-name") ?? "";
    const eff = ctx.namedStyles.has(sn) ? sn : ctx.namedStyles.has(ctx.autoParent.get(sn) ?? "") ? ctx.autoParent.get(sn)! : "";
    if (eff) return ` data-rdoc-style="${escapeAttr(eff)}"`;
    // A style kept out of the picker (headings, "extra" class): carried for the writer only.
    const hidden = ctx.autoParent.get(sn) ?? (ctx.autoParas?.has(sn) ? "" : sn);
    return hidden ? ` data-odt-pstyle="${escapeAttr(hidden)}"` : "";
  };
  // A section break: fo:break-before/after or a new page master on this paragraph's style (the
  // odt equivalent of a docx w:sectPr). Stash the break carried by the paragraph's *own*
  // (automatic) style so an edit re-emits it; a break on a named style rides data-rdoc-style.
  const sn = el.getAttribute("text:style-name") ?? "";
  const own = ctx.paraBreaks.get(sn) ?? {};
  const par = ctx.paraBreaks.get(ctx.autoParent.get(sn) ?? "") ?? {};
  const beforePage = own.before === "page" || !!own.master || par.before === "page" || !!par.master;
  const afterPage = own.after === "page" || par.after === "page";
  let breakAttr = "";
  if (own.before === "page") breakAttr += ` data-odt-break-before="page"`;
  if (own.after === "page") breakAttr += ` data-odt-break-after="page"`;
  if (own.master) breakAttr += ` data-odt-masterpage="${escapeAttr(own.master)}"`;
  // A new page master begins a section: surface its geometry so the section renders at that size.
  const secGeom = own.master ? ctx.masterGeoms.get(own.master) : undefined;
  if (secGeom) breakAttr += ` data-rdoc-secstart="${escapeAttr(secGeom)}"`;
  // Distinct per-section header/footer: key into sectionBands when this section's master has one.
  const mBands = own.master ? ctx.masterBands?.get(own.master) : undefined;
  if (mBands?.header) breakAttr += ` data-rdoc-secheaderkey="oh:${escapeAttr(own.master!)}"`;
  if (mBands?.footer) breakAttr += ` data-rdoc-secfooterkey="of:${escapeAttr(own.master!)}"`;
  const odtPageBreak = `<span class="docx-pagebreak docx-pagebreak-auto" contenteditable="false" data-docx-pagebreak="auto" data-label="${escapeAttr(t("pageBreak"))}"></span>`;
  const before = beforePage ? odtPageBreak : "";
  const after = afterPage ? odtPageBreak : "";
  // Custom tab stops from the paragraph's own or parent style, preserved as data-rdoc-tabstops.
  const stops = ctx.tabStops.get(sn) ?? ctx.tabStops.get(ctx.autoParent.get(sn) ?? "");
  const tabAttr = stops && stops.length ? ` data-rdoc-tabstops="${escapeAttr(JSON.stringify(stops))}"` : "";
  // Unmodeled paragraph-style content (first-line indent, keep-with-next, default run font, ...).
  const pstash = ctx.paraStash.get(sn);
  const pprAttr = pstash ? ` data-odt-ppr="${escapeAttr(pstash)}"` : "";
  switch (el.tagName) {
    case "text:h": {
      ctx.script.script = leadingScript(el.textContent ?? "");
      return `${before}${headingHtml(el, ctx, alignAttr() + breakAttr + tabAttr + pprAttr)}${after}`;
    }
    case "text:list":
      return listToHtml(el, ctx);
    case "table:table":
      return odtTableHtml(el, ctx);
    case "text:p": {
      ctx.script.script = leadingScript(el.textContent ?? "");
      const [inner, boxes] = withHoist(ctx, () => inlineToHtml(el, ctx));
      // A paragraph carrying a caption sequence field is a figure/table/equation caption (type from the seq name).
      const capKind = /data-seq="[^"]*[Tt]able/.test(inner) ? "table" : /data-seq="[^"]*[Ee]quation/.test(inner) ? "equation" : "figure";
      const capAttr = inner.includes('data-field="seq"') ? ` data-rdoc-caption="${capKind}"` : "";
      // A column break on the paragraph's own style shows (and saves) as a marker in its text.
      const cbB = own.before === "column" ? columnBreakHtml() : "", cbA = own.after === "column" ? columnBreakHtml() : "";
      return `${before}${boxes}<p${alignAttr()}${namedAttr()}${breakAttr}${tabAttr}${pprAttr}${capAttr}>${cbB}${inner || (cbB || cbA ? "" : "<br>")}${cbA}</p>${after}`;
    }
    case "draw:frame":
      // A text box anchored to the page sits in the body itself, placed from the page.
      return textBoxHtml(el, ctx, "block") ?? blockPass(el);
    case "text:section":
      return sectionHtml(el, ctx);
    case "text:table-of-content":
    case "text:alphabetical-index":
    case "text:illustration-index":
    case "text:table-index":
    case "text:object-index":
    case "text:user-index":
    case "text:bibliography":
      return indexHtml(el, ctx);
    default:
      // A page-anchored shape sits in the body itself: drawn from the page's corner.
      if (isShapeTag(el.tagName)) return shapeHtml(el, ctx.shapes, "block") ?? blockPass(el);
      // Tables, tracked-changes, sequence-decls, sections, ... preserved verbatim.
      return blockPass(el);
  }
}

// Sections and indexes stay flat in the body so pages break inside them: an empty marker opens
// and closes each one, and the writer nests the blocks between them back into the element.
let wrapSeq = 0;
// Section bounds as a faint line and index bodies on a faint ground, on screen only (as LibreOffice).
const WRAP_CSS = "@media screen{.docxedit-doc .rdoc-odt-wrap{height:0;margin:0;padding:0;border-top:1px dotted rgba(128,128,128,.45)}.docxedit-doc [data-odt-inidx]{background-color:rgba(128,128,128,.08)}}@media print{.docxedit-doc .rdoc-odt-wrap{display:none}}\n";
const wrapOpen = (kind: string, id: string, xml: string, label: string): string =>
  `<div class="rdoc-odt-wrap" contenteditable="false" data-odt-wrap="${kind}" data-odt-wrap-open="${escapeAttr(id)}" data-odt-wrap-xml="${escapeAttr(xml)}" title="${escapeAttr(label)}"></div>`;
const wrapClose = (kind: string, id: string): string => `<div class="rdoc-odt-wrap" contenteditable="false" data-odt-wrap="${kind}" data-odt-wrap-close="${escapeAttr(id)}"></div>`;

/** A text:section: its blocks, editable, between markers carrying the section element. */
function sectionHtml(el: Element, ctx: RCtx): string {
  const shell = el.cloneNode(false) as Element;
  let inner = "";
  for (const c of Array.from(el.children)) {
    if (c.tagName === "text:section-source" || c.tagName === "office:dde-source") shell.appendChild(c.cloneNode(true));
    else inner += blockToHtml(c, ctx);
  }
  const id = `s${++wrapSeq}`;
  return wrapOpen("section", id, serializePassthrough(shell), el.getAttribute("text:name") ?? "") + inner + wrapClose("section", id);
}

/** An index (table of contents, bibliography, ...): its body shown as read-only paragraphs, the
    element kept whole for the save (LibreOffice regenerates the body on update). */
function indexHtml(el: Element, ctx: RCtx): string {
  const body = Array.from(el.children).find((c) => c.tagName === "text:index-body");
  if (!body) return blockPass(el);
  let inner = "";
  for (const c of Array.from(body.children)) {
    if (c.tagName === "text:index-title") for (const t of Array.from(c.children)) inner += blockToHtml(t, ctx);
    else inner += blockToHtml(c, ctx);
  }
  const tpl = document.createElement("template");
  tpl.innerHTML = inner;
  for (const k of Array.from(tpl.content.children)) {
    k.setAttribute("contenteditable", "false");
    k.setAttribute("data-odt-inidx", "");
  }
  const id = `i${++wrapSeq}`;
  return wrapOpen("index", id, serializePassthrough(el), el.getAttribute("text:name") ?? "") + tpl.innerHTML + wrapClose("index", id);
}

/** Header/footer HTML, read from the master page in styles.xml. */
/** Header/footer HTML per master page (the default master plus any a section switches to). */
function collectMasterBands(files: Record<string, Uint8Array>): Map<string, { header: string; footer: string; headerLeft?: string; footerLeft?: string; headerFirst?: string; footerFirst?: string }> {
  const out = new Map<string, { header: string; footer: string; headerLeft?: string; footerLeft?: string; headerFirst?: string; footerFirst?: string }>();
  const raw = files["styles.xml"];
  if (!raw) return out;
  const doc = new DOMParser().parseFromString(strFromU8(raw), "application/xml");
  const faces = collectFontFaces(doc);
  const ctx: RCtx = { files, styles: collectTextStyles(doc, faces), paras: collectParaStyles(doc), cellStyles: collectCellStyles(doc), tableMargins: collectTableMargins(doc), listStyles: collectListStyles(doc), listSpecs: collectListSpecs(doc), namedStyles: new Set(), autoParent: autoOnly(collectAutoParents(doc, "paragraph"), collectAutoNames(doc, "paragraph")), namedCharStyles: new Set(), textAutoParent: new Map(), threads: [], rangedNames: new Set(), openComment: new Set(), changes: new Map(), openIns: new Set(), graphicStyles: collectGraphicStyles(doc, lenToPx), paraBreaks: collectParaBreaks(doc), listStarts: collectListStarts(doc), listRun: { last: 0 }, tabStops: collectTabStops(doc, lenToPx), textStash: collectStyleStashes(doc, "text"), paraStash: collectStyleStashes(doc, "paragraph"), masterGeoms: collectMasterGeoms(files["styles.xml"], lenToPx), paraText: collectParaTextCss(doc, faces), eaSplit: hasAsianProps(raw), script: { script: "l" }, shapes: collectShapeStyles([doc], lenToPx), dataStyles: collectDataStyles([doc]), autoParas: collectAutoNames(doc, "paragraph"), textFx: collectTextFx(doc), hyph: hyphenation([doc]) };
  const render = (master: Element, tag: string): string => {
    const el = master.getElementsByTagName(tag)[0];
    if (!el) return "";
    let html = "";
    for (const block of Array.from(el.children)) html += blockToHtml(block, ctx);
    return html;
  };
  for (const master of Array.from(doc.getElementsByTagName("style:master-page"))) {
    const name = master.getAttribute("style:name");
    // style:header-left / style:footer-left hold the even (left) page variant; style:header-first /
    // style:footer-first (ODF 1.3) hold the first-page variant; absent = same as the default. Each
    // only renders its variant when non-empty.
    if (name) out.set(name, { header: render(master, "style:header"), footer: render(master, "style:footer"), headerLeft: render(master, "style:header-left") || undefined, footerLeft: render(master, "style:footer-left") || undefined, headerFirst: render(master, "style:header-first") || undefined, footerFirst: render(master, "style:footer-first") || undefined });
  }
  return out;
}
function readHeaderFooter(files: Record<string, Uint8Array>): { header: string; footer: string } {
  const raw = files["styles.xml"];
  if (!raw) return { header: "", footer: "" };
  const doc = new DOMParser().parseFromString(strFromU8(raw), "application/xml");
  const first = doc.getElementsByTagName("style:master-page")[0]; // the body's master is the default
  const name = first?.getAttribute("style:name");
  return (name && collectMasterBands(files).get(name)) || { header: "", footer: "" };
}

/** Parse an .odt into the editable body HTML, the comment threads, and header/footer. */
/** Page size + margins from the first page-layout in styles.xml, in px. Landscape is
    already reflected because fo:page-width/height are written swapped. */
function parsePageGeometry(files: Record<string, Uint8Array>): PageGeometry | undefined {
  const raw = files["styles.xml"];
  if (!raw) return undefined;
  const doc = new DOMParser().parseFromString(strFromU8(raw), "application/xml");
  const props = doc.getElementsByTagName("style:page-layout-properties")[0];
  if (!props) return undefined;
  const w = lenToPx(props.getAttribute("fo:page-width"));
  const h = lenToPx(props.getAttribute("fo:page-height"));
  if (!w || !h) return undefined; // no usable size; the engine applies its default
  const m = (a: string) => Math.round(Math.max(0, lenToPx(props.getAttribute(`fo:margin-${a}`)) ?? 96));
  const wm = props.getAttribute("style:writing-mode") ?? "";
  const vertical = wm.startsWith("tb"); // tb-rl / tb
  const rtl = wm.startsWith("rl"); // rl-tb (horizontal right-to-left)
  // Columns: style:columns @fo:column-count on the page layout, with the gap from a column-sep
  // or the first column's margins.
  const colsEl = props.getElementsByTagName("style:columns")[0];
  const numCols = Number(colsEl?.getAttribute("fo:column-count"));
  const columns = Number.isFinite(numCols) && numCols > 1 ? numCols : undefined;
  const gapAttr = colsEl?.getElementsByTagName("style:column-sep")[0]?.getAttribute("style:width");
  const pageBorder = parseOdtPageBorder(props, lenToPx);
  // Line numbering: document-level text:linenumbering-configuration in office:styles.
  const lnc = doc.getElementsByTagName("text:linenumbering-configuration")[0];
  const lineNumbers = lnc && lnc.getAttribute("text:number-lines") !== "false" ? true : undefined;
  const lnInc = Number(lnc?.getAttribute("text:increment"));
  const lineNumberInterval = lineNumbers && Number.isFinite(lnInc) && lnInc > 1 ? lnInc : undefined;
  const lineNumberRestart = lineNumbers ? (lnc!.getAttribute("text:restart-on-page-change") === "true" ? "newPage" as const : "continuous" as const) : undefined;
  const x = odtColumnsAndUsage(props, lenToPx, w - m("left") - m("right"));
  const bg = props.getAttribute("fo:background-color") ?? "";
  return { widthPx: Math.round(w), heightPx: Math.round(h), margin: { top: m("top"), right: m("right"), bottom: m("bottom"), left: m("left") }, vertical, rtl, columns, columnGapPx: columns ? Math.round(x.gap ?? lenToPx(gapAttr) ?? 36) : undefined, pageBorder, pageNumFormat: odtNumFormat(props), lineNumbers, lineNumberInterval, lineNumberRestart, colSep: x.colSep, colWidths: x.colWidths, colSpaces: x.colSpaces, mirrorMargins: x.mirror, pageColor: /^#[0-9a-f]{6}$/i.test(bg) ? bg.slice(1).toUpperCase() : undefined };
}

/** Footnote / endnote number formats from text:notes-configuration in styles.xml. */
function readNoteFormats(files: Record<string, Uint8Array>): { footnote?: string; endnote?: string } | undefined {
  const raw = files["styles.xml"];
  if (!raw) return undefined;
  const doc = new DOMParser().parseFromString(strFromU8(raw), "application/xml");
  const out: { footnote?: string; endnote?: string } = {};
  for (const c of Array.from(doc.getElementsByTagName("text:notes-configuration"))) {
    const k = c.getAttribute("text:note-class") === "endnote" ? "endnote" : "footnote";
    const f = ODT_NUMFMT_READ[c.getAttribute("style:num-format") ?? ""];
    if (f && f !== "decimal") out[k] = f;
  }
  return out.footnote || out.endnote ? out : undefined;
}

export function odtToParts(bytes: Uint8Array, preunzipped?: Record<string, Uint8Array>): { body: string; comments: CommentThread[]; header: string; footer: string; headerEven?: { html: string; path?: string }; footerEven?: { html: string; path?: string }; headerFirst?: { html: string; path?: string }; footerFirst?: { html: string; path?: string }; sectionBands?: Record<string, { html: string; path: string }>; notes?: { id: string; kind: "footnote" | "endnote"; html: string }[]; noteFormats?: { footnote?: string; endnote?: string }; page?: PageGeometry; paragraphStyles?: { id: string; name: string }[]; characterStyles?: { id: string; name: string }[]; styleDefs?: { id: string; kind: "paragraph" | "character"; css: Record<string, string> }[]; styleCss?: string; noteCss?: string; defaultFont?: string; defaultFontEastAsia?: string; defaultSizeHalfPt?: number; hyphenate?: boolean; lang?: string; fontFaces?: FontFaces } {
  const files = preunzipped ?? unzipSync(bytes);
  const { header, footer } = readHeaderFooter(files);
  // Per-master header/footer HTML, so a section that switches master shows its own. Keyed for the
  // engine as oh:/of:<master>; the write-back path is header@/footer@<master>.
  const masterBands = collectMasterBands(files);
  const sectionBands: Record<string, { html: string; path: string }> = {};
  for (const [name, b] of masterBands) {
    if (b.header) sectionBands[`oh:${name}`] = { html: b.header, path: `header@${name}` };
    if (b.footer) sectionBands[`of:${name}`] = { html: b.footer, path: `footer@${name}` };
  }
  const page = parsePageGeometry(files);
  // Even-page (left) header/footer variant from the body's default master (its first entry).
  const defName = [...masterBands.keys()][0];
  const defBand = defName ? masterBands.get(defName) : undefined;
  const headerEven = defBand?.headerLeft ? { html: defBand.headerLeft, path: `header-left@${defName}` } : undefined;
  const footerEven = defBand?.footerLeft ? { html: defBand.footerLeft, path: `footer-left@${defName}` } : undefined;
  const headerFirst = defBand?.headerFirst ? { html: defBand.headerFirst, path: `header-first@${defName}` } : undefined;
  const footerFirst = defBand?.footerFirst ? { html: defBand.footerFirst, path: `footer-first@${defName}` } : undefined;
  if (page && (headerEven || footerEven)) page.evenOdd = true;
  if (page && (headerFirst || footerFirst)) page.titlePage = true;
  const content = files["content.xml"];
  const doc = content ? new DOMParser().parseFromString(strFromU8(content), "application/xml") : undefined;
  const stylesDoc = files["styles.xml"] ? new DOMParser().parseFromString(strFromU8(files["styles.xml"]), "application/xml") : undefined;
  const fontFaces = collectFontFaces(stylesDoc, doc);
  const defs = readOdtDefaults(files["styles.xml"], fontFaces);
  const fontDefaults = { defaultFont: defs.font, defaultFontEastAsia: defs.eaFont, defaultSizeHalfPt: defs.sizePt ? Math.round(defs.sizePt * 2) : undefined, hyphenate: defs.hyphenate, lang: defs.lang, fontFaces };
  const ps = readOdtStyles(files["styles.xml"], fontFaces);
  const styleCss = odtBaseCss(defs) + ps.css + WRAP_CSS;
  if (!content || !doc) return { body: "", comments: [], header, footer, page, styleCss, ...fontDefaults };
  const body = doc.getElementsByTagName("office:text")[0];
  if (!body) return { body: "", comments: [], header, footer, page, styleCss, ...fontDefaults };
  const rangedNames = new Set(
    Array.from(doc.getElementsByTagName("office:annotation-end"))
      .map((e) => e.getAttribute("office:name"))
      .filter((n): n is string => !!n),
  );
  // Graphic styles (for image wrap) and paragraph breaks (for sections) can live in content.xml's
  // automatic styles or styles.xml; merge both, preferring content.xml.
  const graphicStyles = collectGraphicStyles(doc, lenToPx);
  const paraBreaks = collectParaBreaks(doc);
  const listStarts = collectListStarts(doc);
  const tabStops = collectTabStops(doc, lenToPx);
  const stylesRaw = files["styles.xml"];
  if (stylesRaw) {
    const sdoc = new DOMParser().parseFromString(strFromU8(stylesRaw), "application/xml");
    for (const [k, v] of collectGraphicStyles(sdoc, lenToPx)) if (!graphicStyles.has(k)) graphicStyles.set(k, v);
    for (const [k, v] of collectParaBreaks(sdoc)) if (!paraBreaks.has(k)) paraBreaks.set(k, v);
    for (const [k, v] of collectListStarts(sdoc)) if (!listStarts.has(k)) listStarts.set(k, v);
    for (const [k, v] of collectTabStops(sdoc, lenToPx)) if (!tabStops.has(k)) tabStops.set(k, v);
  }
  const ctx: RCtx = { files, styles: collectTextStyles(doc, fontFaces), paras: collectParaStyles(doc), cellStyles: collectCellStyles(doc), tableMargins: collectTableMargins(doc), listStyles: collectListStyles(doc), listSpecs: collectListSpecs(doc), namedStyles: ps.namedPara, autoParent: collectAutoParents(doc, "paragraph"), namedCharStyles: ps.namedChar, textAutoParent: collectAutoParents(doc, "text"), threads: [], rangedNames, openComment: new Set(), changes: readChanges(body), openIns: new Set(), graphicStyles, paraBreaks, listStarts, listRun: { last: 0 }, tabStops, textStash: collectStyleStashes(doc, "text"), paraStash: collectStyleStashes(doc, "paragraph"), masterGeoms: collectMasterGeoms(files["styles.xml"], lenToPx), masterBands, notes: [], paraText: collectParaTextCss(doc, fontFaces), eaSplit: hasAsianProps(files["styles.xml"], content), script: { script: "l" }, shapes: collectShapeStyles([doc, stylesDoc], lenToPx), dataStyles: collectDataStyles([doc, stylesDoc]), autoParas: collectAutoNames(doc, "paragraph"), textFx: collectTextFx(doc), hyph: hyphenation([stylesDoc, doc]) };
  ctx.controls = formControls(body);
  let html = "";
  for (const block of Array.from(body.children)) {
    if (block.tagName === "text:tracked-changes") continue; // metadata, parsed into ctx.changes
    if (block.tagName === "office:forms") continue; // read through draw:control; the writer keeps it
    html += blockToHtml(block, ctx);
  }
  return { body: html || "<p><br></p>", comments: ctx.threads, header, footer, headerEven, footerEven, headerFirst, footerFirst, sectionBands, notes: ctx.notes, noteFormats: ctx.notes?.length ? readNoteFormats(files) : undefined, page, paragraphStyles: ps.paragraphStyles, characterStyles: ps.characterStyles, styleDefs: ps.styleDefs, styleCss, noteCss: ps.noteCss, ...fontDefaults };
}

/** Convert an .odt's body to HTML. Returns "" if there is no editable text body. */
export function odtToHtml(bytes: Uint8Array): string {
  return odtToParts(bytes).body;
}


/** The drawing styles and geometry a shape is drawn with, for redrawing an edited shape. */
export function odtShapeContext(files: Record<string, Uint8Array>): ShapeCtx {
  const parse = (k: string) => (files[k] ? new DOMParser().parseFromString(strFromU8(files[k]!), "application/xml") : undefined);
  return collectShapeStyles([parse("content.xml"), parse("styles.xml")], lenToPx);
}
