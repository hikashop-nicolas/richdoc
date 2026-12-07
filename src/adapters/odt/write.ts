// odt WRITE: rebuild an .odt archive from edited HTML, preserving every untouched part.
// Pure HTML -> XML (body, styles, header/footer, comments, tracked changes, page margins);
// the read half lives in ./read.
import { parseCrop, parsePictureBorder, uncroppedUrl } from "../../core/picture-look";
import { clipCrop, cropClip } from "./crop";
import { tocEdited, tocOptions } from "../../core/toc";
import { fieldOf, textOf, type FieldInfo } from "../../core/feature/form-fields";
import { ARROW_MARKER, DASHES, applyGeometry, editOf, editedGraphicStyle, editedTextStyle, hasLook, type OdtShapeEdit } from "./shape-edit";
import { isShapeTag } from "./shapes";
import { strFromU8, strToU8, unzipSync, zipSync, type AsyncZippable } from "fflate";
import { zipAsync } from "../../core/zip";
import { serializeXml } from "../../core/xml-ns";
import { firstFontFamily, fontSizeToHalfPt, toHex6, imageLayoutFromEl, blockBorders, parseCssBorder } from "../../core/util";
import { datePatternOf, numFmtOf } from "../../core/fieldfmt";
import type { BlockBorderSide } from "../../core/util";
import type { FloatRef, ImageLayout, NewStyle, Note, PageBorder, PageGeometry } from "../../core/types";
import { NS, fmtKey, FMT0, ODF_ALIGN, importPassthrough, IMG_MIME, equivalentStyleName, odtTableRows } from "./shared";
import type { Fmt } from "./shared";
import { isStyledTree, treeLevels, type LevelSpec } from "../../core/liststyle";
import { applyFrameLayout, graphicStyleFor } from "./image-layout";
import { CHART_MEDIA, sizeOdtChart } from "./chart";
import { chartXmlIn, objectDir, objectDirOf } from "./chart-hooks";
import { blocksFromBody } from "../docx/shapes";

// An ODF length in px (96 dpi).
const PX_PER: Record<string, number> = { cm: 96 / 2.54, mm: 96 / 25.4, in: 96, pt: 4 / 3, pc: 16, px: 1 };
const lenToPx = (v: string | null): number | undefined => { const m = /^(-?[\d.]+)(cm|mm|in|pt|pc|px)$/.exec((v ?? "").trim()); return m ? Number(m[1]) * PX_PER[m[2]!]! : undefined; };
const pxToCm = (px: number): string => `${Math.round((px / (96 / 2.54)) * 1000) / 1000}cm`;

/** Parse the data-rdoc-tabstops JSON into a tab-stop list, or undefined. */
const parseTabStops = (s: string | null): { pos: number; val?: string; leader?: string }[] | undefined => {
  if (!s) return undefined;
  try {
    const a = JSON.parse(s);
    return Array.isArray(a) && a.length ? a : undefined;
  } catch {
    return undefined;
  }
};

/** Ensure <office:automatic-styles> exists, returning it. The new node is placed before
   `beforeTag` (office:body in content.xml, office:master-styles in styles.xml). */
function ensureAutoStyles(doc: Document, beforeTag = "office:body"): Element {
  let auto = doc.getElementsByTagName("office:automatic-styles")[0];
  if (auto) return auto;
  auto = doc.createElementNS(NS.office, "office:automatic-styles");
  const before = doc.getElementsByTagName(beforeTag)[0];
  doc.documentElement.insertBefore(auto, before ?? null);
  return auto;
}

// Modeled style:text-properties attributes, stripped from a stashed style before
// the DOM-derived formatting is applied (so removals stick); everything else in the
// stash survives. Underline/strike attrs are handled separately to keep flavours.
const MODELED_TP_W = ["fo:font-weight", "style:font-weight-asian", "style:font-weight-complex", "fo:font-style", "style:font-style-asian", "style:font-style-complex", "style:text-position", "fo:color", "fo:background-color", "fo:font-family", "style:font-name", "fo:font-size", "style:font-size-asian", "style:font-size-complex", "fo:text-transform", "fo:font-variant"];
const UNDERLINE_TP = ["style:text-underline-style", "style:text-underline-width", "style:text-underline-color", "style:text-underline-type", "style:text-underline-mode"];
const STRIKE_TP = ["style:text-line-through-style", "style:text-line-through-type", "style:text-line-through-mode"];

/** Create (once) a text style for a run-formatting combo and return its name. When the
    original style carried unmodeled properties (stashXml), they are merged back. */
function styleFor(doc: Document, auto: Element, created: Map<string, string>, f: Fmt, stashXml?: string | null): string | null {
  const key = fmtKey(f);
  if (!key && !stashXml) return null;
  const parent = f.cStyle; // direct formatting layered over a named character style
  const ckey = `${key}|${parent ?? ""}|${stashXml ?? ""}`;
  const existing = created.get(ckey);
  if (existing) return existing;
  const name = `OT_t${created.size}`;
  let st: Element | null = null;
  let tp: Element | null = null;
  let keptU = false;
  let keptStrike = false;
  if (stashXml) {
    const base = importPassthrough(doc, stashXml);
    if (base && base.tagName === "style:style") {
      st = base;
      tp = st.getElementsByTagName("style:text-properties")[0] ?? null;
      if (tp) {
        for (const a of MODELED_TP_W) tp.removeAttribute(a);
        // Underline/strike still on: keep the original flavour attributes.
        if (f.u && !f.uStyle && tp.getAttribute("style:text-underline-style")) keptU = true;
        else for (const a of UNDERLINE_TP) tp.removeAttribute(a);
        if (f.strike && !f.dstrike && tp.getAttribute("style:text-line-through-style")) keptStrike = true;
        else for (const a of STRIKE_TP) tp.removeAttribute(a);
      }
    }
  }
  if (!st) st = doc.createElementNS(NS.style, "style:style");
  st.setAttributeNS(NS.style, "style:name", name);
  st.setAttributeNS(NS.style, "style:family", "text");
  if (parent) st.setAttributeNS(NS.style, "style:parent-style-name", parent);
  else st.removeAttribute("style:parent-style-name");
  if (!tp) {
    tp = doc.createElementNS(NS.style, "style:text-properties");
    st.appendChild(tp);
  }
  // Bold/italic apply to every script, as LibreOffice's own buttons do; with only the fo:*
  // attribute, East Asian text in the run lost its bold on save.
  if (f.b) {
    tp.setAttributeNS(NS.fo, "fo:font-weight", "bold");
    tp.setAttributeNS(NS.style, "style:font-weight-asian", "bold");
    tp.setAttributeNS(NS.style, "style:font-weight-complex", "bold");
  }
  if (f.i) {
    tp.setAttributeNS(NS.fo, "fo:font-style", "italic");
    tp.setAttributeNS(NS.style, "style:font-style-asian", "italic");
    tp.setAttributeNS(NS.style, "style:font-style-complex", "italic");
  }
  if (f.u && !keptU) {
    const u = f.uStyle ?? "";
    tp.setAttributeNS(NS.style, "style:text-underline-style", u === "dotted" ? "dotted" : u === "dashed" ? "dash" : u === "wavy" ? "wave" : "solid");
    tp.setAttributeNS(NS.style, "style:text-underline-width", u === "thick" ? "bold" : "auto");
    tp.setAttributeNS(NS.style, "style:text-underline-color", "font-color");
    if (u === "double") tp.setAttributeNS(NS.style, "style:text-underline-type", "double");
  }
  if ((f.strike || f.dstrike) && !keptStrike) {
    tp.setAttributeNS(NS.style, "style:text-line-through-style", "solid");
    tp.setAttributeNS(NS.style, "style:text-line-through-type", f.dstrike ? "double" : "single");
  }
  if (f.hidden) tp.setAttributeNS(NS.text, "text:display", "none");
  if (f.spacing) tp.setAttributeNS(NS.fo, "fo:letter-spacing", f.spacing);
  if (f.vertAlign) tp.setAttributeNS(NS.style, "style:text-position", f.vertAlign === "super" ? "super 58%" : "sub 58%");
  if (f.caps) tp.setAttributeNS(NS.fo, "fo:text-transform", "uppercase");
  if (f.smallCaps) tp.setAttributeNS(NS.fo, "fo:font-variant", "small-caps");
  if (f.color) tp.setAttributeNS(NS.fo, "fo:color", `#${f.color}`);
  if (f.bg) tp.setAttributeNS(NS.fo, "fo:background-color", `#${f.bg}`);
  if (f.font) {
    tp.setAttributeNS(NS.fo, "fo:font-family", f.font);
    tp.setAttributeNS(NS.style, "style:font-name", f.font);
  }
  if (f.sizePt) {
    tp.setAttributeNS(NS.fo, "fo:font-size", `${f.sizePt}pt`);
    if (stashXml) {
      tp.setAttributeNS(NS.style, "style:font-size-asian", `${f.eaSizePt ?? f.sizePt}pt`);
      tp.setAttributeNS(NS.style, "style:font-size-complex", `${f.sizePt}pt`);
    }
  }
  // The East Asian size, kept apart from the Western one (East Asian text renders at it).
  if (f.eaSizePt) tp.setAttributeNS(NS.style, "style:font-size-asian", `${f.eaSizePt}pt`);
  const reused = equivalentStyleName(auto, st);
  if (reused) {
    created.set(ckey, reused);
    return reused;
  }
  auto.appendChild(st);
  created.set(ckey, name);
  return name;
}

// Build a style:tab-stops element from a tab-stops array (px positions), or null if empty.
function buildOdtTabStops(doc: Document, stops: { pos: number; val?: string; leader?: string }[] | undefined): Element | null {
  if (!stops || !stops.length) return null;
  const ts = doc.createElementNS(NS.style, "style:tab-stops");
  const ODT_TYPE: Record<string, string> = { left: "left", center: "center", right: "right", decimal: "char" };
  for (const s of stops) {
    const tb = doc.createElementNS(NS.style, "style:tab-stop");
    tb.setAttributeNS(NS.style, "style:position", pxToCm(s.pos || 0));
    const type = ODT_TYPE[s.val || "left"] ?? "left";
    if (type !== "left") tb.setAttributeNS(NS.style, "style:type", type);
    if (type === "char") tb.setAttributeNS(NS.style, "style:char", ".");
    if (s.leader) {
      tb.setAttributeNS(NS.style, "style:leader-style", "dotted");
      tb.setAttributeNS(NS.style, "style:leader-text", ".");
    }
    ts.appendChild(tb);
  }
  return ts;
}

/** Create (once) a paragraph style for an alignment and return its name. The breakBefore /
    breakAfter / masterPage fields carry a section break (a new page, optionally with a
    different page master) so editing a paragraph does not drop it. */
// Modeled style:paragraph-properties attributes (rebuilt from the DOM on save).
const MODELED_PP_W = ["fo:text-align", "fo:margin-left", "fo:line-height", "fo:margin-top", "fo:margin-bottom", "fo:break-before", "fo:break-after", "fo:background-color", "fo:border", "fo:border-top", "fo:border-right", "fo:border-bottom", "fo:border-left", "fo:text-indent", "fo:margin-right"];

// Attributes the paragraph popover owns once it has edited a paragraph.
const PEDIT_PP_W = ["fo:text-indent", "fo:margin-right", "style:line-height-at-least", "fo:keep-with-next", "fo:keep-together", "fo:widows", "fo:orphans"];
/** The paragraph popover's properties (exact indents, pt or at-least line height, keep and widow
    flags, page break before) as ODF paragraph-properties attributes. */
function popoverParaAttrs(el: HTMLElement): Record<string, string> | null {
  const out: Record<string, string> = {};
  if (el.hasAttribute("data-rdoc-pedit")) { // exact cm, paraStyleFor rounds to whole px
    const first = parseFloat(el.style.textIndent) || 0;
    if (first) out["fo:text-indent"] = pxToCm(first);
    const right = parseFloat(el.style.marginRight) || 0;
    if (right > 0) out["fo:margin-right"] = pxToCm(right);
  }
  const lh = el.style.lineHeight;
  if (/(pt|px)$/.test(lh)) {
    const px = parseFloat(lh) * (lh.endsWith("pt") ? 4 / 3 : 1);
    out[el.getAttribute("data-rdoc-line-rule") === "atLeast" ? "style:line-height-at-least" : "fo:line-height"] = pxToCm(px);
  }
  const flag = (a: string): string | null => el.getAttribute(a);
  if (flag("data-rdoc-keepnext") === "1") out["fo:keep-with-next"] = "always";
  if (flag("data-rdoc-keeplines") === "1") out["fo:keep-together"] = "always";
  const widow = flag("data-rdoc-widow");
  if (widow) { out["fo:widows"] = widow === "1" ? "2" : "0"; out["fo:orphans"] = widow === "1" ? "2" : "0"; }
  if (flag("data-rdoc-pbb") === "1") out["fo:break-before"] = "page";
  return Object.keys(out).length || el.hasAttribute("data-rdoc-pedit") ? out : null;
}

function paraStyleFor(doc: Document, auto: Element, created: Map<string, string>, p: { align?: string; indentPx?: number; lineHeight?: number; lineExactPx?: number; textIndentPx?: number; rightPx?: number; rtl?: boolean; spaceBeforePx?: number; spaceAfterPx?: number; parent?: string; breakBefore?: string; breakAfter?: string; masterPage?: string; tabStops?: { pos: number; val?: string; leader?: string }[]; shading?: string; borders?: BlockBorderSide[]; stashXml?: string | null; extra?: Record<string, string> | null }): string | null {
  const a = p.align ? ODF_ALIGN[p.align] : undefined;
  // Right to left, start is the right edge: left is written as such, and so is right.
  const rtl = !!p.rtl;
  const align = a && (a !== "left" || rtl) ? a : undefined;
  const indentPx = p.indentPx && p.indentPx > 0 ? Math.round(p.indentPx) : undefined;
  const lineHeight = p.lineHeight && p.lineHeight > 0 ? p.lineHeight : undefined;
  const lineExact = p.lineExactPx && p.lineExactPx > 0 ? Math.round(p.lineExactPx * 10) / 10 : undefined;
  const textIndent = p.textIndentPx ? Math.round(p.textIndentPx) : undefined;
  const right = p.rightPx && p.rightPx > 0 ? Math.round(p.rightPx) : undefined;
  const before = p.spaceBeforePx; // may be 0 (explicit "no space"); undefined = not set
  const after = p.spaceAfterPx;
  const { breakBefore, breakAfter, masterPage, stashXml } = p;
  const tabStops = p.tabStops && p.tabStops.length ? p.tabStops : undefined;
  const shading = p.shading || undefined; // 6-hex (no #) paragraph shading
  const borders = p.borders && p.borders.length ? p.borders : undefined;
  const extra = p.extra ?? undefined; // paragraph popover attributes ({} = edited, all off)
  // With no direct formatting and no section break / tabs / stash, reference the named style.
  if (!align && !indentPx && !lineHeight && !lineExact && !textIndent && !right && !rtl && before === undefined && after === undefined && !breakBefore && !breakAfter && !masterPage && !tabStops && !shading && !borders && !stashXml && !(extra && Object.keys(extra).length)) return null;
  const key = `p_${align ?? ""}_${indentPx ?? ""}_${lineHeight ?? ""}_${lineExact ?? ""}_${textIndent ?? ""}_${right ?? ""}_${rtl ? "r" : ""}_${before ?? ""}_${after ?? ""}_${p.parent ?? ""}_${breakBefore ?? ""}_${breakAfter ?? ""}_${masterPage ?? ""}_${tabStops ? JSON.stringify(tabStops) : ""}_${shading ?? ""}_${borders ? borders.map((b) => `${b.side}${b.px}${b.style}${b.hex}`).join(",") : ""}_${stashXml ?? ""}_${extra ? JSON.stringify(extra) : ""}`;
  const existing = created.get(key);
  if (existing) return existing;
  const name = `OT_p${created.size}`;
  let st: Element | null = null;
  let pp: Element | null = null;
  if (stashXml) {
    // The original automatic style: keep its unmodeled content (first-line indent,
    // keep-with-next, default run text-properties, ...), let the DOM win on the rest.
    const base = importPassthrough(doc, stashXml);
    if (base && base.tagName === "style:style") {
      st = base;
      st.removeAttribute("style:master-page-name");
      pp = st.getElementsByTagName("style:paragraph-properties")[0] ?? null;
      if (pp) {
        for (const attr of MODELED_PP_W) pp.removeAttribute(attr);
        if (extra) for (const attr of PEDIT_PP_W) pp.removeAttribute(attr); // set in the paragraph popover
        if (tabStops) for (const ts0 of Array.from(pp.getElementsByTagName("style:tab-stops"))) ts0.remove();
      }
    }
  }
  if (!st) st = doc.createElementNS(NS.style, "style:style");
  st.setAttributeNS(NS.style, "style:name", name);
  st.setAttributeNS(NS.style, "style:family", "paragraph");
  if (p.parent) st.setAttributeNS(NS.style, "style:parent-style-name", p.parent); // direct formatting over a named style
  else st.removeAttribute("style:parent-style-name");
  if (masterPage) st.setAttributeNS(NS.style, "style:master-page-name", masterPage); // a section break to a new page master
  if (!pp) {
    pp = doc.createElementNS(NS.style, "style:paragraph-properties");
    st.insertBefore(pp, st.firstChild);
  }
  if (align) pp.setAttributeNS(NS.fo, "fo:text-align", rtl && (align === "left" || align === "right") ? (align === "left" ? "end" : "start") : align === "right" ? "end" : align === "center" ? "center" : "justify");
  if (rtl) pp.setAttributeNS(NS.style, "style:writing-mode", "rl-tb");
  else if (/^rl/.test(pp.getAttribute("style:writing-mode") ?? "")) pp.removeAttribute("style:writing-mode");
  if (indentPx) pp.setAttributeNS(NS.fo, "fo:margin-left", `${Math.round((indentPx / (96 / 2.54)) * 1000) / 1000}cm`);
  if (right) pp.setAttributeNS(NS.fo, "fo:margin-right", pxToCm(right));
  if (textIndent) pp.setAttributeNS(NS.fo, "fo:text-indent", textIndent < 0 ? `-${pxToCm(-textIndent)}` : pxToCm(textIndent));
  if (lineHeight || lineExact) for (const k of ["line-height-at-least", "line-spacing"]) pp.removeAttributeNS(NS.style, k);
  if (lineHeight) pp.setAttributeNS(NS.fo, "fo:line-height", `${Math.round(lineHeight * 100)}%`);
  else if (lineExact) pp.setAttributeNS(NS.fo, "fo:line-height", pxToCm(lineExact));
  if (before !== undefined) pp.setAttributeNS(NS.fo, "fo:margin-top", pxToCm(before));
  if (after !== undefined) pp.setAttributeNS(NS.fo, "fo:margin-bottom", pxToCm(after));
  if (breakBefore) pp.setAttributeNS(NS.fo, "fo:break-before", breakBefore);
  if (breakAfter) pp.setAttributeNS(NS.fo, "fo:break-after", breakAfter);
  if (shading) pp.setAttributeNS(NS.fo, "fo:background-color", `#${shading}`);
  for (const b of borders ?? []) pp.setAttributeNS(NS.fo, `fo:border-${b.side}`, `${pxToCm(b.px)} ${b.style} #${b.hex.toLowerCase()}`);
  for (const [k, v] of Object.entries(extra ?? {})) if (v) pp.setAttributeNS(k.startsWith("style:") ? NS.style : NS.fo, k, v);
  const ts = buildOdtTabStops(doc, tabStops);
  if (ts) pp.appendChild(ts);
  const reused = equivalentStyleName(auto, st);
  if (reused) {
    created.set(key, reused);
    return reused;
  }
  auto.appendChild(st);
  created.set(key, name);
  return name;
}

interface RefMeta {
  author: string;
  date: string;
  text: string;
  resolved: boolean;
  paraId: string;
  annot?: string; // the annotation as read, reused while its text is unchanged
  orig?: string; // its text as read
}
interface OdfCtx {
  doc: Document;
  auto: Element;
  created: Map<string, string>;
  files: Record<string, Uint8Array>; // the archive, so embedded images can be added
  pics: { path: string; mime: string }[]; // images added this run, for the manifest
  objs: { dir: string; media?: string; copyOf?: string }[]; // embedded objects added this run, for the manifest
  objRefs?: Map<string, number>; // object dir -> frames showing it, so an edit to a shared chart copies it
  dropped?: string[]; // replacement pictures of edited charts, removed when nothing else uses them
  refMeta: Map<string, RefMeta>; // comment id -> metadata, gathered from the body refs
  rangedIds: Set<string>; // comment ids that wrap a text range (vs a point comment)
  done: Map<string, boolean>; // resolve state keyed by comment paraId
  changes: { id: string; type: "insertion" | "deletion" | "format"; author: string; date: string; deleted?: string }[]; // tracked changes to emit
  notesById?: Map<string, Note>; // footnote/endnote bodies, to rebuild inline text:note from refs
  forms?: Element | null; // office:forms as read (form controls), made when a new control needs it
  styleUses?: Map<string, number>; // graphic style-name -> how many frames use it (file and editor)
  hoisted?: Element[]; // frames of block text boxes, seated in the paragraph after them at the end
}

/** A page number or count in the "\\*" format of a field, as style:num-format. */
function setNumFormat(e: Element, fmt: string | null): void {
  const nf = numFmtOf(fmt);
  const v = nf === "lowerRoman" ? "i" : nf === "upperRoman" ? "I" : nf === "lowerLetter" ? "a" : nf === "upperLetter" ? "A" : nf === "decimal" ? "1" : null;
  if (v) e.setAttributeNS(NS.style, "style:num-format", v);
}

/** A date or time data style for a Word pattern in the automatic styles; returns its name. */
function dataStyle(ctx: OdfCtx, pattern: string, time: boolean): string {
  const key = `data:${time ? "t" : "d"}:${pattern}`;
  const had = ctx.created.get(key);
  if (had) return had;
  const N = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
  const taken = new Set(Array.from(ctx.auto.children).map((c) => c.getAttribute("style:name")));
  let i = 1;
  while (taken.has(`N_rdoc${i}`)) i++;
  const name = `N_rdoc${i}`;
  const st = ctx.doc.createElementNS(N, time ? "number:time-style" : "number:date-style");
  st.setAttributeNS(NS.style, "style:name", name);
  const part = (tag: string, long?: boolean, textual?: boolean) => {
    const c = ctx.doc.createElementNS(N, `number:${tag}`);
    if (long) c.setAttributeNS(N, "number:style", "long");
    if (textual) c.setAttributeNS(N, "number:textual", "true");
    st.appendChild(c);
  };
  const text = (v: string) => {
    const last = st.lastElementChild;
    if (last?.localName === "text") last.textContent += v;
    else { const c = ctx.doc.createElementNS(N, "number:text"); c.textContent = v; st.appendChild(c); }
  };
  let rest = pattern;
  const re = /^('[^']*'|yyyy|yy|MMMM|MMM|MM|M|dddd|ddd|dd|d|HH|H|hh|h|mm|m|ss|s|AM\/PM|am\/pm)/;
  while (rest) {
    const m = re.exec(rest);
    if (!m) { text(rest[0]!); rest = rest.slice(1); continue; }
    const tok = m[1]!;
    rest = rest.slice(tok.length);
    if (tok.startsWith("'")) text(tok.slice(1, -1));
    else if (/^y/.test(tok)) part("year", tok === "yyyy");
    else if (/^M/.test(tok)) part("month", tok.length === 2 || tok.length === 4, tok.length >= 3);
    else if (tok === "dddd" || tok === "ddd") part("day-of-week", tok === "dddd");
    else if (/^d/.test(tok)) part("day", tok === "dd");
    else if (/^[Hh]/.test(tok)) part("hours", tok.length === 2);
    else if (/^m/.test(tok) && !/\//.test(tok)) part("minutes", tok === "mm");
    else if (/^s/.test(tok)) part("seconds", tok === "ss");
    else part("am-pm");
  }
  ctx.auto.appendChild(st);
  ctx.created.set(key, name);
  return name;
}

// --- form fields ---------------------------------------------------------------------------
const FORM = "urn:oasis:names:tc:opendocument:xmlns:form:1.0";
const IMPL: Record<string, string> = { checkbox: "CheckBox", listbox: "ListBox", combobox: "ComboBox", date: "DateField", text: "TextField" };

/** A form field: its draw:control (its control in office:forms filled in), or the text field
 *  text:drop-down / text:text-input. Insert makes controls for checkboxes, combo boxes and dates. */
function formFieldOdf(el: HTMLElement, ctx: OdfCtx): Element | null {
  const info = fieldOf(el);
  const props = /\bprops\b/.test(el.getAttribute("data-field-dirty") ?? "") || el.hasAttribute("data-field-new");
  const d = ctx.doc;
  const ctl = el.getAttribute("data-odt-control");
  if (ctl) {
    const c = ctx.forms ? Array.from(ctx.forms.getElementsByTagName("*")).find((e) => (e.getAttribute("form:id") ?? e.getAttribute("xml:id")) === ctl) : undefined;
    if (c) fillControl(c, info, el, props);
    const draw = el.getAttribute("data-odt-draw");
    return draw ? importPassthrough(d, draw) : null;
  }
  const field = el.getAttribute("data-odt-field") ?? (info.kind === "text" ? "text-input" : info.kind === "dropdown" ? "drop-down" : "");
  if (field) {
    const stash = el.getAttribute("data-odt-field-xml");
    const out = (stash ? importPassthrough(d, stash) : null) ?? d.createElementNS(NS.text, `text:${field}`);
    while (out.firstChild) out.removeChild(out.firstChild);
    if (field === "text-input") {
      if (props || !stash) out.setAttributeNS(NS.text, "text:description", info.name);
      out.appendChild(d.createTextNode(textOf(el)));
      return out;
    }
    if (props || !stash) out.setAttributeNS(NS.text, "text:name", info.name);
    for (const o of info.options) {
      const l = d.createElementNS(NS.text, "text:label");
      l.setAttributeNS(NS.text, "text:value", o);
      if (o === info.value) l.setAttributeNS(NS.text, "text:current-selected", "true");
      out.appendChild(l);
    }
    out.appendChild(d.createTextNode(info.value));
    return out;
  }
  // A new control, in the document's form (made if it has none).
  const local = info.kind === "checkbox" ? "checkbox" : info.kind === "date" ? "date" : "combobox";
  if (!ctx.forms) {
    ctx.forms = d.createElementNS(NS.office, "office:forms");
    ctx.forms.setAttributeNS(FORM, "form:automatic-focus", "false");
    ctx.forms.setAttributeNS(FORM, "form:apply-design-mode", "false");
  }
  let form = Array.from(ctx.forms.children).find((c) => c.localName === "form" && c.namespaceURI === FORM);
  if (!form) {
    form = d.createElementNS(FORM, "form:form");
    form.setAttributeNS(FORM, "form:name", "Form");
    form.setAttributeNS(FORM, "form:control-implementation", "ooo:com.sun.star.form.component.Form");
    ctx.forms.appendChild(form);
  }
  const taken = new Set(Array.from(ctx.forms.getElementsByTagName("*")).map((e) => e.getAttribute("form:id")));
  let n = 1;
  while (taken.has(`control${n}`)) n++;
  const id = `control${n}`;
  const c = d.createElementNS(FORM, `form:${local}`);
  c.setAttributeNS(FORM, "form:name", info.name);
  c.setAttributeNS(FORM, "form:control-implementation", `ooo:com.sun.star.form.component.${IMPL[local]}`);
  c.setAttributeNS(FORM, "form:id", id);
  if (local === "combobox" || local === "date") c.setAttributeNS(FORM, "form:dropdown", "true");
  form.appendChild(c);
  fillControl(c, info, el, true);
  const dc = d.createElementNS(NS.draw, "draw:control");
  dc.setAttributeNS(NS.text, "text:anchor-type", "as-char");
  const [w, h] = local === "checkbox" ? ["0.45cm", "0.45cm"] : local === "date" ? ["3cm", "0.6cm"] : ["4cm", "0.6cm"];
  dc.setAttributeNS(NS.svg, "svg:width", w);
  dc.setAttributeNS(NS.svg, "svg:height", h);
  dc.setAttributeNS(NS.draw, "draw:control", id);
  return dc;
}

/** Write a field's state (and, when its properties changed, its name and entries) on its control. */
function fillControl(c: Element, info: FieldInfo, el: HTMLElement, props: boolean): void {
  const d = c.ownerDocument;
  if (props) c.setAttributeNS(FORM, "form:name", info.name);
  const items = (tag: string, make: (o: string) => Element) => {
    for (const e of Array.from(c.children)) if (e.tagName === tag) e.remove();
    for (const o of info.options) c.appendChild(make(o));
  };
  switch (c.localName) {
    case "checkbox":
      c.setAttributeNS(FORM, "form:current-state", info.checked ? "checked" : "unchecked");
      if (props) c.setAttributeNS(FORM, "form:state", info.def === "1" ? "checked" : "unchecked");
      break;
    case "listbox":
      if (props) items("form:option", (o) => { const e = d.createElementNS(FORM, "form:option"); e.setAttributeNS(FORM, "form:label", o); e.setAttributeNS(FORM, "form:value", o); return e; });
      for (const o of Array.from(c.children)) {
        if (o.tagName !== "form:option") continue;
        if ((o.getAttribute("form:label") ?? o.getAttribute("form:value")) === info.value) o.setAttributeNS(FORM, "form:current-selected", "true");
        else o.removeAttribute("form:current-selected");
      }
      break;
    case "combobox":
      if (props) items("form:item", (o) => { const e = d.createElementNS(FORM, "form:item"); e.setAttributeNS(FORM, "form:label", o); return e; });
      c.setAttributeNS(FORM, "form:current-value", info.value);
      break;
    case "date":
      if (info.date) c.setAttributeNS(FORM, "form:current-value", info.date);
      break;
    case "text":
    case "formatted-text":
      c.setAttributeNS(FORM, "form:current-value", textOf(el));
      break;
  }
}

/** Build an office:annotation element for a comment id from its gathered metadata. */
function makeAnnotation(ctx: OdfCtx, id: string): Element {
  const m = ctx.refMeta.get(id);
  const resolvedNow = (m && ctx.done.get(m.paraId)) ?? m?.resolved ?? false;
  const kept = m?.annot && m.text === m.orig ? importPassthrough(ctx.doc, m.annot) : null;
  if (kept) {
    kept.setAttributeNS(NS.office, "office:name", id);
    if (resolvedNow) kept.setAttributeNS(NS.loext, "loext:resolved", "true");
    else kept.removeAttribute("loext:resolved");
    return kept;
  }
  const an = ctx.doc.createElementNS(NS.office, "office:annotation");
  an.setAttributeNS(NS.office, "office:name", id);
  const resolved = (m && ctx.done.get(m.paraId)) ?? m?.resolved ?? false;
  if (resolved) an.setAttributeNS(NS.loext, "loext:resolved", "true");
  if (m?.author) {
    const cr = ctx.doc.createElementNS(NS.dc, "dc:creator");
    cr.textContent = m.author;
    an.appendChild(cr);
  }
  if (m?.date) {
    const dt = ctx.doc.createElementNS(NS.dc, "dc:date");
    dt.textContent = m.date;
    an.appendChild(dt);
  }
  for (const line of (m?.text ?? "").split("\n")) {
    const p = ctx.doc.createElementNS(NS.text, "text:p");
    if (line) p.textContent = line;
    an.appendChild(p);
  }
  return an;
}

/** Set (or clear) a draw:frame's alt text via its svg:desc child. */
function setFrameAlt(doc: Document, frame: Element, alt: string): void {
  for (const tag of ["svg:desc", "svg:title"]) {
    const old = frame.getElementsByTagName(tag)[0];
    if (old) old.remove();
  }
  if (alt) {
    const desc = doc.createElementNS(NS.svg, "svg:desc");
    desc.textContent = alt;
    frame.appendChild(desc);
  }
}

/** A drawing the shape bar changed: its original element with the new size, place and look (a
 *  new automatic graphic style, so other shapes sharing the old one keep theirs). */
function editedShapeNode(el: HTMLElement, stash: string, ctx: OdfCtx): Element | null {
  const node = importPassthrough(ctx.doc, stash);
  if (!node) return null;
  const e = editOf(el);
  applyGeometry(node, e);
  const taken = (n: string) => Array.from(ctx.auto.children).some((c) => c.getAttribute("style:name") === n);
  const made = new Map<string, string | undefined>(); // members sharing a style share its edited copy
  const restyle = (n: Element, edit: OdtShapeEdit) => {
    if (!hasLook(edit)) return;
    for (const [attr, make] of [["draw:style-name", editedGraphicStyle], ["draw:text-style-name", editedTextStyle]] as const) {
      const base = n.getAttribute(attr) ?? "";
      if (attr === "draw:text-style-name" && !base) continue;
      const key = `${attr}|${base}`;
      if (!made.has(key)) made.set(key, make(ctx.auto, base, edit, taken));
      const name = made.get(key);
      if (name) n.setAttributeNS(NS.draw, attr, name);
    }
  };
  if (node.tagName === "draw:g") {
    // The group wraps as a whole; its members take the new look.
    const { fill, line, lineW, ...rest } = e;
    restyle(node, rest);
    made.clear();
    const look: OdtShapeEdit = {};
    if ("fill" in e) look.fill = fill;
    if ("line" in e || "lineW" in e) { look.line = line; look.lineW = lineW; }
    for (const m of Array.from(node.getElementsByTagName("*"))) if (m.namespaceURI === NS.draw && m.tagName !== "draw:g" && isShapeTag(m.tagName)) restyle(m, look);
  } else restyle(node, e);
  return node;
}

/** A linked picture as the editor left it: a new target (relinked), or its picture stored (embedded). */
function relinkImage(image: Element, img: HTMLElement, ctx: OdfCtx): void {
  const href = image.getAttribute("xlink:href") ?? "";
  if (!/^(?:[a-z][\w+.-]*:|\.\.\/|\/)/i.test(href)) return;
  const link = img.getAttribute("data-rdoc-link");
  if (link !== null) { if (link !== href) image.setAttributeNS(NS.xlink, "xlink:href", link); return; }
  const m = img.hasAttribute("data-rdoc-nodata") ? null : /^data:([^;]+);base64,(.+)$/.exec(uncroppedUrl(img.getAttribute("src") ?? ""));
  if (!m) return; // nothing to store: the link stays
  const mime = m[1]!;
  const ext = Object.entries(IMG_MIME).find(([, v]) => v === mime)?.[0] ?? (mime.split("/")[1] || "png");
  let n = ctx.pics.length;
  while (ctx.files[`Pictures/ot_img${n}.${ext}`]) n++;
  const path = `Pictures/ot_img${n}.${ext}`;
  ctx.files[path] = Uint8Array.from(atob(m[2]!), (c) => c.charCodeAt(0));
  ctx.pics.push({ path, mime });
  image.setAttributeNS(NS.xlink, "xlink:href", path);
  image.setAttributeNS(NS.xlink, "xlink:show", "embed");
}

/** Serialize an edited <img> back to a draw:frame. A preserved image (data-odt-xml carrying its
 *  original frame) is rebuilt around its own draw:image so the picture part is reused, picking up
 *  the editor's current size + wrap; a brand-new image embeds fresh bytes. */
function buildImageFrame(img: HTMLElement, ctx: OdfCtx): Element | null {
  const layout = imageLayoutFromEl(img);
  const wPx = parseFloat(img.getAttribute("width") ?? "") || undefined;
  const hPx = parseFloat(img.getAttribute("height") ?? "") || undefined;
  const alt = img.getAttribute("alt") || "";
  const stash = img.getAttribute("data-odt-xml");
  if (stash) {
    const frame = importPassthrough(ctx.doc, stash);
    const image = frame?.getElementsByTagName("draw:image")[0];
    if (frame && (image || frame.getElementsByTagName("draw:object")[0] || frame.getElementsByTagName("draw:object-ole")[0])) {
      if (wPx) frame.setAttributeNS(NS.svg, "svg:width", pxToCm(wPx));
      if (hPx) frame.setAttributeNS(NS.svg, "svg:height", pxToCm(hPx));
      setFrameAlt(ctx.doc, frame, alt);
      applyFrameLayout(ctx.doc, frame, layout, ctx.auto, ctx.created);
      if (img.hasAttribute("data-chart-dirty") && writeEditedChart(frame, img, ctx)) return frame;
      if (image) relinkImage(image, img, ctx);
      if (image) applyPictureLookOdt(frame, img, ctx);
      return frame;
    }
    return frame; // not a resolvable image frame: re-emit verbatim
  }
  if (img.hasAttribute("data-chart-new")) return newChartFrame(img, ctx, wPx, hPx, alt, layout);
  const m = /^data:([^;]+);base64,(.+)$/.exec(uncroppedUrl(img.getAttribute("src") ?? ""));
  if (!m) return null; // not an embeddable image (e.g. an external URL): drop it
  const mime = m[1]!;
  const bin = atob(m[2]!);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  const ext = Object.entries(IMG_MIME).find(([, v]) => v === mime)?.[0] ?? (mime.split("/")[1] || "png");
  const idx = ctx.pics.length;
  const path = `Pictures/ot_img${idx}.${ext}`;
  ctx.files[path] = bytes;
  ctx.pics.push({ path, mime });

  const frame = ctx.doc.createElementNS(NS.draw, "draw:frame");
  frame.setAttributeNS(NS.draw, "draw:name", `Image${idx + 1}`);
  if (wPx) frame.setAttributeNS(NS.svg, "svg:width", pxToCm(wPx));
  if (hPx) frame.setAttributeNS(NS.svg, "svg:height", pxToCm(hPx));
  const image = ctx.doc.createElementNS(NS.draw, "draw:image");
  image.setAttributeNS(NS.xlink, "xlink:href", path);
  image.setAttributeNS(NS.xlink, "xlink:type", "simple");
  image.setAttributeNS(NS.xlink, "xlink:show", "embed");
  image.setAttributeNS(NS.xlink, "xlink:actuate", "onLoad");
  frame.appendChild(image);
  setFrameAlt(ctx.doc, frame, alt);
  applyFrameLayout(ctx.doc, frame, layout, ctx.auto, ctx.created); // sets as-char when inline
  applyPictureLookOdt(frame, img, ctx);
  return frame;
}

/** The mirror, border, crop and rotation set in the editor, on the frame and its graphic style
    (left alone when the editor never set them). */
function applyPictureLookOdt(frame: Element, img: HTMLElement, ctx: OdfCtx): void {
  const flip = img.getAttribute("data-rdoc-flip"), border = img.getAttribute("data-rdoc-border"), crop = img.getAttribute("data-rdoc-crop");
  const patch: Record<string, string | null> = {};
  if (flip !== null) patch["style:mirror"] = flip === "hv" ? "horizontal vertical" : flip === "h" ? "horizontal" : flip === "v" ? "vertical" : null;
  if (border !== null) {
    const b = parsePictureBorder(border);
    patch["fo:border"] = b ? `${b.pt}pt solid ${b.color}` : null;
  }
  if (crop !== null) {
    const c = parseCrop(crop), m = /^data:[^;]+;base64,(.+)$/.exec(uncroppedUrl(img.getAttribute("src") ?? ""));
    const bytes = m ? Uint8Array.from(atob(m[1]!), (ch) => ch.charCodeAt(0)) : undefined;
    // A crop as the file had it keeps the file's own fo:clip.
    const st = Array.from(ctx.auto.children).find((e) => e.getAttribute("style:family") === "graphic" && e.getAttribute("style:name") === frame.getAttribute("draw:style-name"));
    const had = clipCrop(Array.from(st?.children ?? []).find((e) => e.tagName === "style:graphic-properties")?.getAttribute("fo:clip") ?? undefined, bytes, lenToPx);
    const same = !!had && !!c && had.every((v, i) => Math.abs(v - c[i]!) < 0.05);
    if (!same) patch["fo:clip"] = c && bytes ? cropClip(c, bytes) : null;
  }
  applyRotationOdt(frame, img);
  if (!Object.keys(patch).length) return;
  const name = frame.getAttribute("draw:style-name");
  if (name) { frame.setAttributeNS(NS.draw, "draw:style-name", derivedGraphicStyle(name, patch, false, ctx)); return; }
  // A picture with no style of its own: a fresh automatic one (not on the bordered Frame style).
  if (Object.values(patch).every((v) => v === null)) return;
  const st = ctx.doc.createElementNS(NS.style, "style:style");
  st.setAttributeNS(NS.style, "style:family", "graphic");
  const gp = st.appendChild(ctx.doc.createElementNS(NS.style, "style:graphic-properties"));
  for (const [k, v] of Object.entries(patch)) if (v !== null) gp.setAttributeNS(NS[k.split(":")[0] as keyof typeof NS], k, v);
  const taken = new Set(Array.from(ctx.auto.children).map((c) => c.getAttribute("style:name")));
  let fresh = `OT_pic${++derivedSeq}`;
  while (taken.has(fresh)) fresh = `OT_pic${++derivedSeq}`;
  st.setAttributeNS(NS.style, "style:name", fresh);
  ctx.auto.appendChild(st);
  frame.setAttributeNS(NS.draw, "draw:style-name", fresh);
}

/** A picture turned in the editor as the frame's draw:transform (rotate, then the turned box's
 *  corner), in place of svg:x / svg:y; one in line sits on its line as LibreOffice places it. */
function applyRotationOdt(frame: Element, img: HTMLElement): void {
  const v = img.getAttribute("data-rdoc-rot");
  if (v === null) return;
  const deg = (((Number(v) || 0) % 360) + 360) % 360;
  if (!deg) { frame.removeAttributeNS(NS.draw, "transform"); return; }
  const w = parseFloat(img.getAttribute("width") ?? "") || 0, h = parseFloat(img.getAttribute("height") ?? "") || 0;
  const a = (deg * Math.PI) / 180, c = Math.cos(a), s = Math.sin(a);
  const turn = (x: number, y: number): [number, number] => [x * c - y * s, x * s + y * c];
  const [cx, cy] = turn(w / 2, h / 2);
  let tx: number, ty: number;
  if (frame.getAttribute("text:anchor-type") === "as-char") {
    tx = -Math.min(0, turn(w, 0)[0], turn(0, h)[0], turn(w, h)[0]);
    ty = h / 2 - cy;
  } else {
    const x = parseFloat(img.getAttribute("data-rdoc-x") ?? "") || 0, y = parseFloat(img.getAttribute("data-rdoc-y") ?? "") || 0;
    const free = /^(behind|front)$/.test(img.getAttribute("data-rdoc-wrap") ?? "");
    tx = (free ? x : 0) + w / 2 - cx;
    ty = (free ? y : 0) + h / 2 - cy;
  }
  frame.removeAttributeNS(NS.svg, "x");
  frame.removeAttributeNS(NS.svg, "y");
  const r = (n: number) => Math.round(n * 1e6) / 1e6;
  frame.setAttributeNS(NS.draw, "draw:transform", `rotate (${r(-a)}) translate (${pxToCm(tx)} ${pxToCm(ty)})`);
}

/** An edited chart: its object's content.xml rewritten, its stale replacement picture let go
 *  (LibreOffice draws a chart from its data when the picture is missing). */
function writeEditedChart(frame: Element, img: HTMLElement, ctx: OdfCtx): boolean {
  const obj = frame.getElementsByTagName("draw:object")[0];
  const dir = objectDir(obj?.getAttribute("xlink:href"));
  const xml = img.getAttribute("data-odt-chart-xml");
  if (!obj || !dir || !xml || !chartXmlIn(ctx.files, dir)) return false;
  const refs = ctx.objRefs?.get(dir) ?? 0;
  if (refs > 1) {
    // Another frame shows the same object: this one gets its own copy.
    ctx.objRefs!.set(dir, refs - 1);
    const copy = freeObjectDir(ctx.files, "Chart_rdoc");
    for (const k of Object.keys(ctx.files)) if (k.startsWith(`${dir}/`)) ctx.files[copy + k.slice(dir.length)] = ctx.files[k]!;
    ctx.objs.push({ dir: copy, media: CHART_MEDIA, copyOf: dir });
    obj.setAttributeNS(NS.xlink, "xlink:href", `./${copy}`);
    return writeChartAt(frame, copy, xml, ctx);
  }
  return writeChartAt(frame, dir, xml, ctx);
}

/** A package directory name `base` + the first unused number. */
function freeObjectDir(files: Record<string, Uint8Array>, base: string): string {
  let n = 1;
  while (Object.keys(files).some((k) => k.startsWith(`${base}${n}/`))) n++;
  return `${base}${n}`;
}

function writeChartAt(frame: Element, dir: string, xml: string, ctx: OdfCtx): boolean {
  ctx.files[`${dir}/content.xml`] = strToU8(sizeOdtChart(xml, frame.getAttribute("svg:width") ?? "", frame.getAttribute("svg:height") ?? ""));
  for (const image of Array.from(frame.getElementsByTagName("draw:image"))) {
    const path = (image.getAttribute("xlink:href") ?? "").replace(/^\.\//, "");
    if (path && !/^[a-z][\w+.-]*:|^\.\.|^\//i.test(path)) (ctx.dropped ??= []).push(path);
    image.remove();
  }
  return true;
}

/** A chart inserted in the editor: a new chart object and the frame showing it. */
function newChartFrame(img: HTMLElement, ctx: OdfCtx, wPx: number | undefined, hPx: number | undefined, alt: string, layout: ImageLayout | null): Element | null {
  const xml = img.getAttribute("data-odt-chart-xml");
  if (!xml) return null;
  const dir = freeObjectDir(ctx.files, "Chart_rdoc");
  const n = dir.slice("Chart_rdoc".length);
  const w = pxToCm(wPx ?? 576), h = pxToCm(hPx ?? 336);
  ctx.files[`${dir}/content.xml`] = strToU8(sizeOdtChart(xml, w, h));
  ctx.objs.push({ dir, media: CHART_MEDIA });
  const frame = ctx.doc.createElementNS(NS.draw, "draw:frame");
  frame.setAttributeNS(NS.draw, "draw:name", `Chart${n}`);
  frame.setAttributeNS(NS.svg, "svg:width", w);
  frame.setAttributeNS(NS.svg, "svg:height", h);
  const obj = ctx.doc.createElementNS(NS.draw, "draw:object");
  obj.setAttributeNS(NS.xlink, "xlink:href", `./${dir}`);
  obj.setAttributeNS(NS.xlink, "xlink:type", "simple");
  obj.setAttributeNS(NS.xlink, "xlink:show", "embed");
  obj.setAttributeNS(NS.xlink, "xlink:actuate", "onLoad");
  frame.appendChild(obj);
  setFrameAlt(ctx.doc, frame, alt);
  applyFrameLayout(ctx.doc, frame, layout, ctx.auto, ctx.created);
  return frame;
}

/** Drop replacement pictures nothing refers to any more, with their manifest entries. */
function dropUnused(files: Record<string, Uint8Array>, dropped: string[], texts: string[]): void {
  const gone = dropped.filter((p, i) => dropped.indexOf(p) === i && files[p] && !texts.some((t) => t.includes(`"./${escXmlAttr(p)}"`) || t.includes(`"${escXmlAttr(p)}"`)));
  if (!gone.length) return;
  for (const p of gone) delete files[p];
  const mf = files["META-INF/manifest.xml"];
  if (!mf) return;
  const doc = new DOMParser().parseFromString(strFromU8(mf), "application/xml");
  for (const e of Array.from(doc.getElementsByTagName("manifest:file-entry"))) if (gone.includes(e.getAttribute("manifest:full-path") ?? "")) e.remove();
  files["META-INF/manifest.xml"] = strToU8(serializeXml(doc));
}
const escXmlAttr = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");

/** Register newly embedded images in META-INF/manifest.xml. */
function addManifestEntries(files: Record<string, Uint8Array>, pics: { path: string; mime: string }[]): void {
  if (!pics.length || !files["META-INF/manifest.xml"]) return;
  const doc = new DOMParser().parseFromString(strFromU8(files["META-INF/manifest.xml"]), "application/xml");
  const root = doc.getElementsByTagName("manifest:manifest")[0] ?? doc.documentElement;
  if (!root) return;
  const have = new Set(Array.from(doc.getElementsByTagName("manifest:file-entry")).map((e) => e.getAttribute("manifest:full-path")));
  for (const p of pics) {
    if (have.has(p.path)) continue;
    const e = doc.createElementNS(NS.manifest, "manifest:file-entry");
    e.setAttributeNS(NS.manifest, "manifest:full-path", p.path);
    e.setAttributeNS(NS.manifest, "manifest:media-type", p.mime);
    root.appendChild(e);
  }
  files["META-INF/manifest.xml"] = strToU8(serializeXml(doc));
}

/** Register newly embedded objects (the directory + its content.xml) in the manifest. */
function addObjectManifestEntries(files: Record<string, Uint8Array>, objs: { dir: string; media?: string; copyOf?: string }[]): void {
  if (!objs.length || !files["META-INF/manifest.xml"]) return;
  const doc = new DOMParser().parseFromString(strFromU8(files["META-INF/manifest.xml"]), "application/xml");
  const root = doc.getElementsByTagName("manifest:manifest")[0] ?? doc.documentElement;
  if (!root) return;
  const have = new Set(Array.from(doc.getElementsByTagName("manifest:file-entry")).map((e) => e.getAttribute("manifest:full-path")));
  const add = (full: string, media: string): void => {
    if (have.has(full)) return;
    const e = doc.createElementNS(NS.manifest, "manifest:file-entry");
    e.setAttributeNS(NS.manifest, "manifest:full-path", full);
    e.setAttributeNS(NS.manifest, "manifest:media-type", media);
    root.appendChild(e);
  };
  const entries = Array.from(doc.getElementsByTagName("manifest:file-entry"));
  for (const o of objs) {
    add(`${o.dir}/`, o.media ?? "application/vnd.oasis.opendocument.formula");
    add(`${o.dir}/content.xml`, "text/xml");
    // A copied object lists every file its original does.
    if (o.copyOf) for (const e of entries) {
      const full = e.getAttribute("manifest:full-path") ?? "";
      if (full.startsWith(`${o.copyOf}/`) && files[`${o.dir}${full.slice(o.copyOf.length)}`]) add(`${o.dir}${full.slice(o.copyOf.length)}`, e.getAttribute("manifest:media-type") ?? "");
    }
  }
  files["META-INF/manifest.xml"] = strToU8(serializeXml(doc));
}

/** Serialize an equation span back to a draw:frame. An untouched imported equation (data-odt-xml
 *  carrying its original frame) is re-emitted verbatim, reusing the Object sub-document already in
 *  the archive; a new or edited one writes a fresh formula sub-document and references it. */
let textBoxSeq = 0;
// The parent style that makes a frame a text frame for readers (LibreOffice reads a frame
// without it as a drawing, dropping its border and fill).
const FRAME_STYLE = "Frame";

/** The opacity of an rgba() colour (1 for any other). */
const alphaOfCss = (c: string): number => { const m = /rgba\([^)]*,\s*([\d.]+)\s*\)/.exec(c); return m ? Number(m[1]) : 1; };
/** Where a text box's text sits down its box. */
const valignOf = (body: HTMLElement | null): "top" | "middle" | "bottom" => (body?.style.justifyContent === "center" ? "middle" : body?.style.justifyContent === "flex-end" ? "bottom" : "top");

/** A text box's look as graphic properties: its box's outline and fill, its body's insets. */
function textBoxLook(box: HTMLElement, body: HTMLElement | null): Record<string, string> {
  const out: Record<string, string> = {};
  const bw = parseFloat(box.style.borderTopWidth || "0");
  const lined = !!box.style.borderTopStyle && box.style.borderTopStyle !== "none" && bw > 0;
  const dash = /^(dashed|dotted)$/.test(box.style.borderTopStyle) ? box.style.borderTopStyle : "solid";
  out["fo:border"] = lined ? `${Math.round(bw * 0.75 * 100) / 100}pt ${dash} #${(toHex6(box.style.borderTopColor) ?? "000000").toLowerCase()}` : "none";
  const bg = toHex6(box.style.backgroundColor);
  out["fo:background-color"] = bg ? `#${bg.toLowerCase()}` : "transparent";
  out["draw:fill"] = bg ? "solid" : "none";
  if (bg) out["draw:fill-color"] = `#${bg.toLowerCase()}`;
  const a = alphaOfCss(box.style.backgroundColor);
  if (bg && a < 1) out["draw:opacity"] = `${Math.round(a * 100)}%`;
  const v = valignOf(body);
  if (v !== "top") out["draw:textarea-vertical-align"] = v;
  if (body) {
    for (const side of ["top", "right", "bottom", "left"] as const) {
      const v = parseFloat(body.style.getPropertyValue(`padding-${side}`));
      if (Number.isFinite(v)) out[`fo:padding-${side}`] = pxToCm(v);
    }
  }
  return out;
}

/** A text box: a draw:frame holding a draw:text-box. One read is written back as read, with
 *  only what was edited (its text, size, look or wrap) rebuilt. */
function buildTextBoxFrame(el: HTMLElement, ctx: OdfCtx): Element | null {
  const stash = el.getAttribute("data-odt-xml");
  const frame = stash ? importPassthrough(ctx.doc, stash) : ctx.doc.createElementNS(NS.draw, "draw:frame");
  if (!frame) return null;
  const dirty = (el.getAttribute("data-shape-dirty") ?? "").split(/\s+/).filter(Boolean);
  if (stash && !dirty.length) return frame;
  const all = !stash;
  const has = (k: string) => all || dirty.includes(k);
  let tb = Array.from(frame.children).find((c) => c.localName === "text-box" && c.namespaceURI === NS.draw);
  if (!tb) {
    tb = ctx.doc.createElementNS(NS.draw, "draw:text-box");
    frame.appendChild(tb);
  }
  if (!stash) frame.setAttributeNS(NS.draw, "draw:name", `Text Box ${++textBoxSeq}`);
  const box = el.querySelector<HTMLElement>(":scope > .docx-shape-box");
  const body = box?.querySelector<HTMLElement>(":scope > .docx-shape-body") ?? null;
  if (has("text") && body) {
    while (tb.firstChild) tb.removeChild(tb.firstChild);
    for (const n of Array.from(blocksFromBody(body).childNodes)) {
      const b = htmlBlockToOdf(n, ctx);
      if (b) tb.appendChild(b);
    }
    if (!tb.firstChild) tb.appendChild(ctx.doc.createElementNS(NS.text, "text:p"));
  }
  if (!box) return frame;
  if (has("z") && el.hasAttribute("data-shape-z")) frame.setAttributeNS(NS.draw, "draw:z-index", String(Number(el.getAttribute("data-shape-z")) || 0));
  const base = stash ? readBase(el) : null;
  if (base) {
    editReadTextBox(el, frame, tb, box, body, base, has, ctx);
    return frame;
  }
  if (has("look")) {
    const w = parseFloat(box.style.width), h = parseFloat(box.style.height);
    if (w > 0) frame.setAttributeNS(NS.svg, "svg:width", pxToCm(w));
    if (h > 0) {
      // A text box grows with its text: its height is a minimum.
      if (frame.hasAttributeNS(NS.svg, "height")) frame.setAttributeNS(NS.svg, "svg:height", pxToCm(h));
      else tb.setAttributeNS(NS.fo, "fo:min-height", pxToCm(h));
    }
  }
  if (has("look") || has("wrap") || has("pos")) {
    const wrap = el.getAttribute("data-shape-wrap");
    const num = (a: string) => Number(el.getAttribute(`data-shape-${a}`)) || 0;
    const rel = (a: string) => (el.getAttribute(`data-shape-${a}`) ?? undefined) as FloatRef | undefined;
    const layout: ImageLayout | null = wrap && wrap !== "inline"
      ? { wrap: wrap as ImageLayout["wrap"], align: (el.getAttribute("data-shape-align") ?? "left") as ImageLayout["align"], x: num("x"), y: num("y"), relh: rel("relh"), relv: rel("relv") }
      : null;
    const floats = layout?.wrap === "behind" || layout?.wrap === "front";
    frame.setAttributeNS(NS.text, "text:anchor-type", layout ? "paragraph" : "as-char");
    frame.setAttributeNS(NS.draw, "draw:style-name", graphicStyleFor(ctx.doc, ctx.auto, ctx.created, layout, textBoxLook(box, body), FRAME_STYLE));
    if (floats) {
      frame.setAttributeNS(NS.svg, "svg:x", pxToCm(layout!.x));
      frame.setAttributeNS(NS.svg, "svg:y", pxToCm(layout!.y));
    } else {
      frame.removeAttributeNS(NS.svg, "x");
      frame.removeAttributeNS(NS.svg, "y");
    }
  }
  return frame;
}

/** What the reader saw of a text box (data-odt-base), to tell what the user changed. */
interface TextBoxBase { w: number; h: number; border: string; bg: string; pad: string; wrap: string; align: string; hrel?: string; vrel?: string; alpha?: number; valign?: string }
function readBase(el: HTMLElement): TextBoxBase | null {
  try {
    const b = JSON.parse(el.getAttribute("data-odt-base") ?? "null") as TextBoxBase | null;
    return b && typeof b.wrap === "string" ? b : null;
  } catch {
    return null;
  }
}

const RUN_THROUGH = (w: string) => w === "behind" || w === "front";
const WRAP_VAL: Record<string, string> = { square: "parallel", tight: "dynamic", topbottom: "none", behind: "run-through", front: "run-through" };
/** An editor reference as a style:*-rel, keeping the file's own value when it means the same. */
function relName(r: string | null, orig: string | undefined): string {
  const want = r === "page" ? "page" : r === "margin" ? "margin" : "para";
  const fam = !orig ? null : orig === "page-content" ? "margin" : /^page/.test(orig) ? "page" : "para";
  if (orig && fam === want) return orig;
  return want === "page" ? "page" : want === "margin" ? "page-content" : "paragraph";
}

/** A read text box edited: only what changed is written, on a style derived from its own. */
function editReadTextBox(el: HTMLElement, frame: Element, tb: Element, box: HTMLElement, body: HTMLElement | null, base: TextBoxBase, has: (k: string) => boolean, ctx: OdfCtx): void {
  const patch: Record<string, string | null> = {};
  let dropImage = false;
  if (has("look")) {
    const was = el.ownerDocument.createElement("span").style;
    was.cssText = `border:${base.border};background-color:${base.bg || "transparent"};padding:${base.pad}`;
    const w = Math.round(parseFloat(box.style.width)), h = Math.round(parseFloat(box.style.height));
    if (w > 0 && w !== base.w) frame.setAttributeNS(NS.svg, "svg:width", pxToCm(w));
    if (h > 0 && h !== base.h) {
      // A text box grows with its text: its height is a minimum.
      if (frame.hasAttributeNS(NS.svg, "height")) frame.setAttributeNS(NS.svg, "svg:height", pxToCm(h));
      else tb.setAttributeNS(NS.fo, "fo:min-height", pxToCm(h));
    }
    const look = textBoxLook(box, body);
    const bs = box.style;
    const lined = (st: CSSStyleDeclaration) => !!st.borderTopStyle && st.borderTopStyle !== "none" && parseFloat(st.borderTopWidth || "0") > 0;
    const sameBorder = lined(bs) === lined(was) && (!lined(bs) || (bs.borderTopWidth === was.borderTopWidth && bs.borderTopStyle === was.borderTopStyle && toHex6(bs.borderTopColor) === toHex6(was.borderTopColor)));
    if (!sameBorder) {
      patch["fo:border"] = look["fo:border"]!;
      for (const side of ["top", "right", "bottom", "left"]) patch[`fo:border-${side}`] = null;
    }
    if ((toHex6(bs.backgroundColor) ?? "") !== (toHex6(was.backgroundColor) ?? "")) {
      patch["fo:background-color"] = look["fo:background-color"]!;
      patch["draw:fill"] = look["draw:fill"]!;
      patch["draw:fill-color"] = look["draw:fill-color"] ?? null;
      dropImage = true; // a colour picked replaces a picture fill
    }
    if (Math.abs(alphaOfCss(bs.backgroundColor) - (base.alpha ?? 1)) > 0.004) patch["draw:opacity"] = look["draw:opacity"] ?? null;
    if (valignOf(body) !== (base.valign || "top")) patch["draw:textarea-vertical-align"] = valignOf(body);
    if (body && ["top", "right", "bottom", "left"].some((k) => Math.round(parseFloat(body.style.getPropertyValue(`padding-${k}`)) || 0) !== Math.round(parseFloat(was.getPropertyValue(`padding-${k}`)) || 0))) {
      patch["fo:padding"] = null;
      for (const k of ["top", "right", "bottom", "left"]) patch[`fo:padding-${k}`] = look[`fo:padding-${k}`] ?? "0cm";
    }
  }
  if (has("wrap") || has("pos")) {
    const now = el.getAttribute("data-shape-wrap") || "inline", was = base.wrap;
    const align = el.getAttribute("data-shape-align") || "left";
    const attr = (a: string) => el.getAttribute(`data-shape-${a}`);
    if (now === "inline") {
      if (was !== "inline") {
        frame.setAttributeNS(NS.text, "text:anchor-type", "as-char");
        for (const k of ["style:wrap", "style:run-through", "style:horizontal-pos", "style:horizontal-rel"]) patch[k] = null;
        patch["style:vertical-pos"] = "top";
        patch["style:vertical-rel"] = "baseline";
        frame.removeAttributeNS(NS.svg, "x");
        frame.removeAttributeNS(NS.svg, "y");
      }
    } else {
      if (was === "inline") frame.setAttributeNS(NS.text, "text:anchor-type", "paragraph");
      if (now !== was) {
        patch["style:wrap"] = WRAP_VAL[now] ?? "parallel";
        patch["style:run-through"] = RUN_THROUGH(now) ? (now === "behind" ? "background" : "foreground") : null;
      }
      if (RUN_THROUGH(now)) {
        // Moved (or newly floating): written from the editor's offsets, in the file's own references.
        if (has("pos") || !RUN_THROUGH(was)) {
          const alignh = attr("alignh");
          patch["style:horizontal-pos"] = alignh || "from-left";
          patch["style:horizontal-rel"] = relName(attr("relh"), base.hrel);
          patch["style:vertical-pos"] = "from-top";
          patch["style:vertical-rel"] = relName(attr("relv"), base.vrel);
          if (alignh) frame.removeAttributeNS(NS.svg, "x");
          else frame.setAttributeNS(NS.svg, "svg:x", pxToCm(Number(attr("x")) || 0));
          frame.setAttributeNS(NS.svg, "svg:y", pxToCm(Number(attr("y")) || 0));
        }
      } else if (align !== base.align || RUN_THROUGH(was) || was === "inline") {
        // Beside the text: placed by its alignment in its paragraph.
        patch["style:horizontal-pos"] = align;
        frame.removeAttributeNS(NS.svg, "x");
        if (RUN_THROUGH(was) || was === "inline") {
          patch["style:horizontal-rel"] = relName("para", base.hrel);
          patch["style:vertical-pos"] = "top";
          patch["style:vertical-rel"] = relName("para", base.vrel);
          frame.removeAttributeNS(NS.svg, "y");
        }
      }
    }
  }
  if (Object.keys(patch).length || dropImage) frame.setAttributeNS(NS.draw, "draw:style-name", derivedGraphicStyle(frame.getAttribute("draw:style-name") ?? "", patch, dropImage, ctx));
}

let derivedSeq = 0;
/** `name` with `patch` applied (null removes): in place when only one frame uses it, else a copy. */
function derivedGraphicStyle(name: string, patch: Record<string, string | null>, dropImage: boolean, ctx: OdfCtx): string {
  const old = name ? Array.from(ctx.auto.children).find((c) => c.tagName === "style:style" && c.getAttribute("style:name") === name && c.getAttribute("style:family") === "graphic") : undefined;
  const inPlace = !!old && (ctx.styleUses?.get(name) ?? 2) <= 1;
  let st: Element;
  if (old) st = inPlace ? old : (old.cloneNode(true) as Element);
  else {
    // A common (named) style, or none: an automatic style on top of it.
    st = ctx.doc.createElementNS(NS.style, "style:style");
    st.setAttributeNS(NS.style, "style:family", "graphic");
    st.setAttributeNS(NS.style, "style:parent-style-name", name || FRAME_STYLE);
  }
  let gp = Array.from(st.children).find((c) => c.tagName === "style:graphic-properties");
  if (!gp) {
    gp = ctx.doc.createElementNS(NS.style, "style:graphic-properties");
    st.insertBefore(gp, st.firstChild);
  }
  for (const [k, v] of Object.entries(patch)) {
    const [pre, local] = k.split(":") as [keyof typeof NS, string];
    if (v === null) gp.removeAttributeNS(NS[pre], local!);
    else gp.setAttributeNS(NS[pre], k, v);
  }
  if (dropImage) {
    for (const c of Array.from(gp.children)) if (c.tagName === "style:background-image") c.remove();
    for (const k of ["fill-image-name", "fill-gradient-name", "fill-hatch-name"]) gp.removeAttributeNS(NS.draw, k);
  }
  if (inPlace) return name;
  const taken = new Set(Array.from(ctx.auto.children).map((c) => c.getAttribute("style:name")));
  let fresh = `OT_tb${++derivedSeq}`;
  while (taken.has(fresh)) fresh = `OT_tb${++derivedSeq}`;
  st.setAttributeNS(NS.style, "style:name", fresh);
  const same = equivalentStyleName(ctx.auto, st);
  if (same) return same;
  ctx.auto.appendChild(st);
  return fresh;
}

function buildEquationFrame(span: HTMLElement, ctx: OdfCtx): Element | null {
  const stash = span.getAttribute("data-odt-xml");
  if (stash) {
    const frame = importPassthrough(ctx.doc, stash);
    if (frame) return frame;
  }
  const math = span.querySelector("math");
  if (!math) return null;
  const clone = math.cloneNode(true) as Element;
  if (clone.namespaceURI !== NS.math) clone.setAttribute("xmlns", NS.math); // ensure the MathML namespace is declared
  const dir = `Formula_rdoc${ctx.objs.length}`;
  ctx.files[`${dir}/content.xml`] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>\n${serializeXml(clone)}`);
  ctx.objs.push({ dir });
  const frame = ctx.doc.createElementNS(NS.draw, "draw:frame");
  frame.setAttributeNS(NS.draw, "draw:name", `Formula${ctx.objs.length}`);
  frame.setAttributeNS(NS.text, "text:anchor-type", "as-char");
  const obj = ctx.doc.createElementNS(NS.draw, "draw:object");
  obj.setAttributeNS(NS.xlink, "xlink:href", `./${dir}`);
  obj.setAttributeNS(NS.xlink, "xlink:type", "simple");
  obj.setAttributeNS(NS.xlink, "xlink:show", "embed");
  obj.setAttributeNS(NS.xlink, "xlink:actuate", "onLoad");
  frame.appendChild(obj);
  return frame;
}

const ptValue = (v: string): number | undefined => {
  const m = /^\s*([\d.]+)pt\s*$/.exec(v);
  return m ? parseFloat(m[1]!) : undefined;
};

/** Append the inline content of an HTML node to an ODF block element. */
function htmlInlineToOdf(node: Node, parent: Element, f: Fmt, ctx: OdfCtx, rprStash: string | null = null): void {
  for (const child of Array.from(node.childNodes)) {
    if (child.nodeType === 3) {
      const txt = child.textContent ?? "";
      if (!txt) continue;
      // Direct formatting -> an automatic style (parented to the named char style if any);
      // a bare named char style -> referenced directly; nothing -> a plain text node.
      const auto = fmtKey(f) || rprStash ? styleFor(ctx.doc, ctx.auto, ctx.created, f, rprStash) : null;
      const styleName = auto ?? f.cStyle ?? null;
      if (!styleName) {
        parent.appendChild(ctx.doc.createTextNode(txt));
      } else {
        const span = ctx.doc.createElementNS(NS.text, "text:span");
        span.setAttributeNS(NS.text, "text:style-name", styleName);
        span.appendChild(ctx.doc.createTextNode(txt));
        parent.appendChild(span);
      }
      continue;
    }
    if (child.nodeType !== 1) continue;
    const el = child as HTMLElement;
    const tag = el.tagName.toLowerCase();
    // The innermost stash of unmodeled style content wins (see the reader's span wrap).
    const stash4 = el.getAttribute("data-odt-rpr") ?? rprStash;
    if (tag === "ul" || tag === "ol" || tag === "li") continue; // nested lists handled by htmlListToOdf, not inline
    // An image (new or preserved) is rebuilt so size + wrap edits round-trip; this must run
    // before the generic passthrough below, which would otherwise re-emit the frame verbatim.
    if (tag === "img") {
      const frame = buildImageFrame(el, ctx);
      if (frame) parent.appendChild(frame);
      continue;
    }
    // An equation -> a draw:frame wrapping an embedded formula object; must run before the generic
    // passthrough so an edited equation rebuilds its MathML instead of re-emitting the old frame.
    if (tag === "span" && el.classList.contains("docx-eq")) {
      const frame = buildEquationFrame(el, ctx);
      if (frame) parent.appendChild(frame);
      continue;
    }
    if ((tag === "span" || tag === "div") && el.classList.contains("docx-shape") && (el.getAttribute("data-shape-new") === "textbox" || el.hasAttribute("data-odt-textbox"))) {
      const frame = buildTextBoxFrame(el, ctx);
      if (frame) parent.appendChild(frame);
      continue;
    }
    if (tag === "span" && el.classList.contains("rdoc-field")) {
      const n = formFieldOdf(el, ctx);
      if (n) parent.appendChild(n);
      continue;
    }
    const stash = el.getAttribute("data-odt-xml");
    if (stash) {
      const node2 = el.hasAttribute("data-shape-edit") ? editedShapeNode(el, stash, ctx) : importPassthrough(ctx.doc, stash);
      if (node2) parent.appendChild(node2);
      continue;
    }
    if (el.getAttribute("data-docx-tab")) {
      parent.appendChild(ctx.doc.createElementNS(NS.text, "text:tab"));
      continue;
    }
    // A page break typed in the text: the paragraph is split there (applyPageBreaks).
    if (el.hasAttribute("data-docx-pagebreak") || el.hasAttribute("data-rdoc-colbreak")) {
      if (el.getAttribute("data-docx-pagebreak") === "manual") parent.appendChild(ctx.doc.createElementNS(TMP_NS, "rdoc:pagebreak"));
      else if (el.hasAttribute("data-rdoc-colbreak")) parent.appendChild(colBreakMark(ctx));
      continue;
    }
    if (tag === "br") {
      parent.appendChild(ctx.doc.createElementNS(NS.text, "text:line-break"));
      continue;
    }
    if (tag === "sup" && el.classList.contains("docx-fnref")) {
      // Footnote / endnote reference -> an inline text:note (citation + body from the note store).
      const id = el.getAttribute("data-fn-id") || "";
      const kind = el.getAttribute("data-fn-kind") === "endnote" ? "endnote" : "footnote";
      const note = ctx.doc.createElementNS(NS.text, "text:note");
      note.setAttributeNS(NS.text, "text:note-class", kind);
      note.setAttributeNS(NS.text, "text:id", id);
      const cite = ctx.doc.createElementNS(NS.text, "text:note-citation");
      // The rendered mark when the engine has renumbered, else the one the file came with.
      cite.appendChild(ctx.doc.createTextNode(el.textContent || el.getAttribute("data-fn-cite") || ""));
      const body = ctx.doc.createElementNS(NS.text, "text:note-body");
      const noteHtml = ctx.notesById?.get(id)?.html || "<p><br></p>";
      const htmlDoc = new DOMParser().parseFromString(noteHtml, "text/html");
      for (const node of Array.from(htmlDoc.body.childNodes)) {
        const b = htmlBlockToOdf(node, ctx);
        if (b) body.appendChild(b);
      }
      if (!body.firstChild) body.appendChild(ctx.doc.createElementNS(NS.text, "text:p"));
      note.append(cite, body);
      parent.appendChild(note);
      continue;
    }
    if (tag === "ruby") {
      // Furigana: <ruby>base<rt>reading</rt></ruby> -> text:ruby (ruby-base + ruby-text).
      const ruby = ctx.doc.createElementNS(NS.text, "text:ruby");
      const rtEl = Array.from(el.children).find((c) => c.tagName.toLowerCase() === "rt") as HTMLElement | undefined;
      const baseEl = ctx.doc.createElementNS(NS.text, "text:ruby-base");
      const baseClone = el.cloneNode(true) as HTMLElement;
      for (const r of Array.from(baseClone.children)) if (r.tagName.toLowerCase() === "rt") r.remove();
      htmlInlineToOdf(baseClone, baseEl, f, ctx, stash4);
      const textEl = ctx.doc.createElementNS(NS.text, "text:ruby-text");
      textEl.appendChild(ctx.doc.createTextNode(rtEl?.textContent ?? ""));
      ruby.append(baseEl, textEl);
      parent.appendChild(ruby);
      continue;
    }
    if (el.classList.contains("docx-field")) {
      const k = el.getAttribute("data-field");
      const fmt = el.getAttribute("data-field-fmt");
      if (k === "PAGE") {
        const e = ctx.doc.createElementNS(NS.text, "text:page-number");
        e.setAttributeNS(NS.text, "text:select-page", "current");
        setNumFormat(e, fmt);
        e.appendChild(ctx.doc.createTextNode(el.textContent || "1"));
        parent.appendChild(e);
      } else if (k === "NUMPAGES") {
        const e = ctx.doc.createElementNS(NS.text, "text:page-count");
        setNumFormat(e, fmt);
        e.appendChild(ctx.doc.createTextNode(el.textContent || "1"));
        parent.appendChild(e);
      } else if (k === "seq") {
        // A caption number: an auto-incrementing text:sequence keyed by its name.
        const name = el.getAttribute("data-seq") || "Figure";
        const e = ctx.doc.createElementNS(NS.text, "text:sequence");
        e.setAttributeNS(NS.text, "text:name", name);
        e.setAttributeNS(NS.text, "text:formula", `ooow:${name}+1`);
        e.setAttributeNS(NS.style, "style:num-format", "1");
        e.appendChild(ctx.doc.createTextNode(el.textContent || "1"));
        parent.appendChild(e);
      } else if (k === "DATE" || k === "TIME" || k === "AUTHOR" || k === "FILENAME") {
        // Information fields: the cached snapshot is the element's text content.
        const tag = k === "DATE" ? "text:date" : k === "TIME" ? "text:time" : k === "AUTHOR" ? "text:author-name" : "text:file-name";
        const e = ctx.doc.createElementNS(NS.text, tag);
        // What the document asked for; a field inserted in-editor carries nothing and gets
        // the full name, which is what the insert action means.
        if (k === "FILENAME") e.setAttributeNS(NS.text, "text:display", el.getAttribute("data-field-display") || "name-and-extension");
        const pat = datePatternOf(fmt);
        // The document's own data style when the format is the one read with it.
        const own = el.getAttribute("data-odt-ds");
        if (pat && (k === "DATE" || k === "TIME")) e.setAttributeNS(NS.style, "style:data-style-name", own && el.getAttribute("data-odt-ds-fmt") === fmt ? own : dataStyle(ctx, pat, k === "TIME"));
        e.appendChild(ctx.doc.createTextNode(el.textContent || ""));
        parent.appendChild(e);
      } else if (el.textContent) {
        parent.appendChild(ctx.doc.createTextNode(el.textContent)); // other fields keep their cached text
      }
      continue;
    }
    if (el.classList.contains("docx-comment")) {
      // commented range: annotation at the start, the text, then annotation-end
      const id = el.getAttribute("data-comment-id") ?? "";
      parent.appendChild(makeAnnotation(ctx, id));
      htmlInlineToOdf(el, parent, f, ctx, stash4);
      const end = ctx.doc.createElementNS(NS.office, "office:annotation-end");
      end.setAttributeNS(NS.office, "office:name", id);
      parent.appendChild(end);
      continue;
    }
    if (el.classList.contains("docx-comment-ref")) {
      // metadata carrier: emit a point annotation only if it has no wrapped range
      const id = el.getAttribute("data-comment-id") ?? "";
      if (!ctx.rangedIds.has(id)) parent.appendChild(makeAnnotation(ctx, id));
      continue;
    }
    if (el.classList.contains("docx-ins")) {
      // tracked insertion: change-start ... text ... change-end, region built later
      const id = `ct${ctx.changes.length + 1}`;
      ctx.changes.push({ id, type: "insertion", author: el.getAttribute("data-author") ?? "", date: el.getAttribute("data-date") ?? "" });
      const start = ctx.doc.createElementNS(NS.text, "text:change-start");
      start.setAttributeNS(NS.text, "text:change-id", id);
      parent.appendChild(start);
      htmlInlineToOdf(el, parent, f, ctx, stash4);
      const end = ctx.doc.createElementNS(NS.text, "text:change-end");
      end.setAttributeNS(NS.text, "text:change-id", id);
      parent.appendChild(end);
      continue;
    }
    if (el.classList.contains("docx-rpr-change")) {
      // tracked formatting change: a change-start/end range over its text, a format-change region
      const id = `ct${ctx.changes.length + 1}`;
      ctx.changes.push({ id, type: "format", author: el.getAttribute("data-rev-author") ?? "", date: el.getAttribute("data-rev-date") ?? "" });
      const start = ctx.doc.createElementNS(NS.text, "text:change-start");
      start.setAttributeNS(NS.text, "text:change-id", id);
      parent.appendChild(start);
      htmlInlineToOdf(el, parent, f, ctx, stash4);
      const end = ctx.doc.createElementNS(NS.text, "text:change-end");
      end.setAttributeNS(NS.text, "text:change-id", id);
      parent.appendChild(end);
      continue;
    }
    if (el.classList.contains("docx-del")) {
      // tracked deletion: a point marker in the body; the removed text lives in the region
      const id = `ct${ctx.changes.length + 1}`;
      ctx.changes.push({ id, type: "deletion", author: el.getAttribute("data-author") ?? "", date: el.getAttribute("data-date") ?? "", deleted: el.textContent ?? "" });
      const mark = ctx.doc.createElementNS(NS.text, "text:change");
      mark.setAttributeNS(NS.text, "text:change-id", id);
      parent.appendChild(mark);
      continue;
    }
    if (el.classList.contains("docx-cmark")) continue; // empty new-comment marker: nothing to emit
    if (el.classList.contains("docx-bookmark")) {
      const name = el.getAttribute("data-rdoc-bm") ?? "";
      if (name) { const b = ctx.doc.createElementNS(NS.text, "text:bookmark-start"); b.setAttributeNS(NS.text, "text:name", name); parent.appendChild(b); }
      continue;
    }
    if (el.classList.contains("docx-bookmark-end")) {
      const name = el.getAttribute("data-rdoc-bm-end") ?? "";
      if (name) { const b = ctx.doc.createElementNS(NS.text, "text:bookmark-end"); b.setAttributeNS(NS.text, "text:name", name); parent.appendChild(b); }
      continue;
    }
    if (el.classList.contains("docx-xref")) {
      // A cross-reference to a bookmark: text:bookmark-ref with the recomputed text as fallback content.
      const name = el.getAttribute("data-rdoc-xref") ?? "";
      const xfmt = el.getAttribute("data-rdoc-xref-fmt");
      const ref = ctx.doc.createElementNS(NS.text, "text:bookmark-ref");
      ref.setAttributeNS(NS.text, "text:reference-format", xfmt === "page" ? "page" : xfmt === "direction" ? "direction" : "text");
      ref.setAttributeNS(NS.text, "text:ref-name", name);
      ref.appendChild(ctx.doc.createTextNode(el.textContent || ""));
      parent.appendChild(ref);
      continue;
    }
    if (tag === "a") {
      const a = ctx.doc.createElementNS(NS.text, "text:a");
      // ODF requires xlink:type on text:a; without it the element does not match the
      // schema's anchor pattern at all and the whole paragraph fails to validate.
      a.setAttributeNS(NS.xlink, "xlink:type", "simple");
      a.setAttributeNS(NS.xlink, "xlink:href", el.getAttribute("href") ?? "");
      htmlInlineToOdf(el, a, f, ctx, stash4);
      parent.appendChild(a);
      continue;
    }
    const hp = fontSizeToHalfPt(el.style.fontSize);
    const next: Fmt = {
      b: f.b || tag === "strong" || tag === "b" || /(^|;)\s*font-weight\s*:\s*(bold|[6-9]00)/.test(el.style.cssText),
      i: f.i || tag === "em" || tag === "i" || el.style.fontStyle === "italic",
      u: f.u || tag === "u" || /underline/.test(el.style.textDecoration || el.style.textDecorationLine || ""),
      strike: f.strike || tag === "s" || tag === "strike" || tag === "del" || /line-through/.test(el.style.textDecoration || el.style.textDecorationLine || ""),
      vertAlign: f.vertAlign ?? (tag === "sup" || /vertical-align:\s*super/.test(el.style.cssText) ? "super" : tag === "sub" || /vertical-align:\s*sub/.test(el.style.cssText) ? "sub" : undefined),
      color: toHex6(el.style.color) ?? f.color,
      bg: toHex6(el.style.backgroundColor) ?? f.bg,
      font: firstFontFamily(el.style.fontFamily) ?? f.font,
      sizePt: hp ? hp / 2 : f.sizePt,
      eaSizePt: ptValue(el.style.getPropertyValue("--rdoc-ea-size")) ?? f.eaSizePt,
      cStyle: el.getAttribute("data-rdoc-cstyle") || f.cStyle,
      caps: el.style.getPropertyValue("text-transform") ? el.style.getPropertyValue("text-transform").includes("uppercase") : f.caps,
      smallCaps: el.style.getPropertyValue("font-variant") ? el.style.getPropertyValue("font-variant").includes("small-caps") : f.smallCaps,
      dstrike: el.classList.contains("docx-dstrike") || f.dstrike,
      hidden: el.classList.contains("docx-hidden") || f.hidden,
      // pt comes from More text options; the reader shows the stashed value in px, display only.
      spacing: el.style.letterSpacing.endsWith("pt") ? el.style.letterSpacing : f.spacing,
      uStyle: el.getAttribute("data-rdoc-u") ?? f.uStyle,
    };
    htmlInlineToOdf(el, parent, next, ctx, stash4);
  }
}

const ODF_NUM: Record<string, string> = { decimal: "1", lowerLetter: "a", upperLetter: "A", lowerRoman: "i", upperRoman: "I" };
let odtStyledListSeq = 0;
/** A list style from a styled list's levels: a number level shows its prefix, the counters of
    the levels its label names (text:display-levels) and its suffix; a bullet level its glyph. */
function styledListStyle(ctx: OdfCtx, levels: LevelSpec[], start: number): string {
  const ls = ctx.doc.createElementNS(NS.text, "text:list-style");
  const name = `OT_LS${++odtStyledListSeq}`;
  ls.setAttributeNS(NS.style, "style:name", name);
  for (let l = 1; l <= 10; l++) {
    const spec = levels[Math.min(l - 1, levels.length - 1)]!;
    const bullet = spec.fmt === "bullet";
    const lvl = ctx.doc.createElementNS(NS.text, bullet ? "text:list-level-style-bullet" : "text:list-level-style-number");
    lvl.setAttributeNS(NS.text, "text:level", String(l));
    if (bullet) lvl.setAttributeNS(NS.text, "text:bullet-char", spec.text || "•");
    else {
      const marks = [...spec.text.matchAll(/%[1-9]/g)];
      const first = marks[0]?.index ?? 0;
      const last = marks.length ? marks[marks.length - 1]!.index! + 2 : 0;
      lvl.setAttributeNS(NS.style, "style:num-format", ODF_NUM[spec.fmt] ?? "1");
      if (spec.text.slice(0, first)) lvl.setAttributeNS(NS.style, "style:num-prefix", spec.text.slice(0, first));
      if (spec.text.slice(last)) lvl.setAttributeNS(NS.style, "style:num-suffix", spec.text.slice(last));
      if (marks.length > 1) lvl.setAttributeNS(NS.text, "text:display-levels", String(marks.length));
      if (l === 1 && start > 1) lvl.setAttributeNS(NS.text, "text:start-value", String(start));
    }
    const lp = ctx.doc.createElementNS(NS.style, "style:list-level-properties");
    lp.setAttributeNS(NS.text, "text:list-level-position-and-space-mode", "label-alignment");
    const la = ctx.doc.createElementNS(NS.style, "style:list-level-label-alignment");
    la.setAttributeNS(NS.text, "text:label-followed-by", "listtab");
    la.setAttributeNS(NS.fo, "fo:margin-left", `${l * 0.635}cm`);
    la.setAttributeNS(NS.fo, "fo:text-indent", "-0.635cm");
    lp.appendChild(la);
    lvl.appendChild(lp);
    ls.appendChild(lvl);
  }
  const reused = equivalentStyleName(ctx.auto, ls);
  if (reused) return reused;
  ctx.auto.appendChild(ls);
  return name;
}

/** A 10-level list style, all-number or all-bullet, cached on the context. Each text:list
    element carries the style matching its own tag, so nesting ol/ul in any order round-trips. */
function listStyleFor(ctx: OdfCtx, ordered: boolean, start = 1): string {
  const key = ordered ? `list:ordered:${start}` : "list:bullet";
  const cached = ctx.created.get(key);
  if (cached) return cached;
  const name = `OT_L${ordered ? "O" : "B"}${start > 1 ? start : ""}`;
  const ls = ctx.doc.createElementNS(NS.text, "text:list-style");
  ls.setAttributeNS(NS.style, "style:name", name);
  for (let l = 1; l <= 10; l++) {
    const lvl = ctx.doc.createElementNS(NS.text, ordered ? "text:list-level-style-number" : "text:list-level-style-bullet");
    lvl.setAttributeNS(NS.text, "text:level", String(l));
    if (ordered) {
      lvl.setAttributeNS(NS.style, "style:num-format", "1");
      lvl.setAttributeNS(NS.style, "style:num-suffix", ".");
      if (l === 1 && start > 1) lvl.setAttributeNS(NS.text, "text:start-value", String(start)); // restart/continue at N
    } else {
      lvl.setAttributeNS(NS.text, "text:bullet-char", ["•", "◦", "▪"][(l - 1) % 3]);
    }
    const lp = ctx.doc.createElementNS(NS.style, "style:list-level-properties");
    lp.setAttributeNS(NS.text, "text:list-level-position-and-space-mode", "label-alignment");
    const la = ctx.doc.createElementNS(NS.style, "style:list-level-label-alignment");
    la.setAttributeNS(NS.text, "text:label-followed-by", "listtab");
    la.setAttributeNS(NS.fo, "fo:margin-left", `${l * 0.635}cm`);
    la.setAttributeNS(NS.fo, "fo:text-indent", "-0.635cm");
    lp.appendChild(la);
    lvl.appendChild(lp);
    ls.appendChild(lvl);
  }
  const reused = equivalentStyleName(ctx.auto, ls);
  if (reused) {
    ctx.created.set(key, reused);
    return reused;
  }
  ctx.auto.appendChild(ls);
  ctx.created.set(key, name);
  return name;
}

/** The list's kind and label now, in the form the reader recorded (data-odt-lsig). */
const listSigOf = (el: Element): string => {
  const fmt = el.getAttribute("data-rdoc-lfmt");
  return `${el.tagName.toLowerCase()}|${fmt ? `${fmt}|${el.getAttribute("data-rdoc-ltext") ?? ""}` : "|"}`;
};
/** True when a read list and all its sublists still have the kind and label they were read with. */
function untouchedListTree(el: Element): boolean {
  if (!el.hasAttribute("data-odt-lsig")) return false;
  const lists = [el, ...Array.from(el.querySelectorAll("ul, ol"))];
  return lists.every((l) => l.getAttribute("data-odt-lsig") === listSigOf(l));
}
const BLOCK_TAGS = /^(p|h[1-6]|div|table|ul|ol|blockquote|pre)$/;

function htmlListToOdf(el: HTMLElement, ctx: OdfCtx, styled?: string, keep?: boolean): Element {
  const ordered = el.tagName.toLowerCase() === "ol";
  const start = ordered ? Math.max(1, parseInt(el.getAttribute("start") || "1", 10) || 1) : 1;
  const list = ctx.doc.createElementNS(NS.text, "text:list");
  const top = keep === undefined;
  // A read list unchanged in kind and label keeps its own list style (indents, labels, fonts).
  if (top) keep = untouchedListTree(el);
  const own = keep ? el.getAttribute("data-odt-list") : null;
  if (keep) {
    if (own) list.setAttributeNS(NS.text, "text:style-name", own);
    else if (top) list.setAttributeNS(NS.text, "text:style-name", listStyleFor(ctx, ordered, start));
    try {
      for (const [k, v] of JSON.parse(el.getAttribute("data-odt-lattrs") ?? "[]") as [string, string][]) {
        const ns = k.startsWith("xml:") ? "http://www.w3.org/XML/1998/namespace" : NS.text;
        if (k.startsWith("text:") || k.startsWith("xml:")) list.setAttributeNS(ns, k, v);
      }
    } catch {
      /* no attributes kept */
    }
  } else {
    // A list styled in the editor: one list style from its levels, for the list and its sublists.
    if (styled === undefined && isStyledTree(el)) styled = styledListStyle(ctx, treeLevels(el), start);
    list.setAttributeNS(NS.text, "text:style-name", styled ?? listStyleFor(ctx, ordered, start));
  }
  for (const li of Array.from(el.children)) {
    if (li.tagName.toLowerCase() !== "li") continue;
    const item = ctx.doc.createElementNS(NS.text, li.hasAttribute("data-odt-header") ? "text:list-header" : "text:list-item");
    const pstyle = li.getAttribute("data-odt-pstyle");
    // Inline content runs become one paragraph each; blocks and sublists keep their order.
    let run: Node[] = [];
    const flush = (force = false): void => {
      const has = run.some((n) => n.nodeType === 1 || (n.textContent ?? "").trim());
      if (has || force) {
        const holder = li.ownerDocument.createElement("p");
        for (const n of run) holder.appendChild(n.cloneNode(true));
        dropPlaceholderBr(holder);
        const p = ctx.doc.createElementNS(NS.text, "text:p");
        if (pstyle) p.setAttributeNS(NS.text, "text:style-name", pstyle);
        htmlInlineToOdf(holder, p, FMT0, ctx);
        item.appendChild(p);
      }
      run = [];
    };
    for (const n of Array.from(li.childNodes)) {
      const tag = n.nodeType === 1 ? (n as Element).tagName.toLowerCase() : "";
      if (tag && (n as Element).hasAttribute("data-docx-pagebreak")) continue; // shown only; the break rides the style
      if (tag === "ul" || tag === "ol") {
        flush();
        item.appendChild(htmlListToOdf(n as HTMLElement, ctx, styled, keep));
      } else if (BLOCK_TAGS.test(tag) && !(n as Element).classList.contains("docx-shape")) {
        flush();
        const b = htmlBlockToOdf(n, ctx);
        if (b) item.appendChild(b);
      } else run.push(n);
    }
    // An item holding only a sublist stays so (a skipped level); an empty one keeps a paragraph.
    flush(!item.firstChild);
    list.appendChild(item);
  }
  return list;
}

/** Rebuild a table:table from its preserved skeleton, replacing each (non-covered) cell's
    content with the edited content from the matching .docx-cell; structure/spans preserved. */
function rebuildOdtTable(tableEl: HTMLElement, stash: string, ctx: OdfCtx): Element | null {
  const tbl = importPassthrough(ctx.doc, stash);
  if (!tbl || tbl.tagName !== "table:table") return tbl;
  // Only this table's own cells: a nested table's cells belong to its own rebuild.
  const cells = Array.from(tableEl.querySelectorAll(".docx-cell")).filter((c) => c.closest(".docx-table") === tableEl);
  let i = 0;
  for (const tr of odtTableRows(tbl)) {
    for (const tc of Array.from(tr.children)) {
      if (tc.tagName !== "table:table-cell") continue; // covered cells stay as-is
      const cellEl = cells[i++];
      if (!cellEl) continue;
      while (tc.firstChild) tc.removeChild(tc.firstChild);
      for (const node of Array.from(cellEl.childNodes)) {
        const b = htmlBlockToOdf(node, ctx);
        if (b) tc.appendChild(b);
      }
      if (!tc.firstChild) tc.appendChild(ctx.doc.createElementNS(NS.text, "text:p"));
    }
  }
  return tbl;
}

let odtTableSeq = 0;
let odtCellBorderSeq = 0;
let odtColSeq = 0;
let odtRowSeq = 0;
let odtTableIndentSeq = 0;
let odtTocSeq = 0;

/** A table of contents as text:table-of-content carrying the cached entries; ODF apps update it. */
function buildOdtToc(el: HTMLElement, ctx: OdfCtx): Element {
  const toc = ctx.doc.createElementNS(NS.text, "text:table-of-content");
  toc.setAttributeNS(NS.text, "text:name", `TOC${++odtTocSeq}`);
  const source = ctx.doc.createElementNS(NS.text, "text:table-of-content-source");
  const o = tocOptions(el);
  source.setAttributeNS(NS.text, "text:outline-level", String(o.levels));
  // An entry per level: its text, then the leader tab and page number, linked when asked.
  if (tocEdited(el)) {
    for (let l = 1; l <= o.levels; l++) {
      const tpl = ctx.doc.createElementNS(NS.text, "text:table-of-content-entry-template");
      tpl.setAttributeNS(NS.text, "text:outline-level", String(l));
      tpl.setAttributeNS(NS.text, "text:style-name", `Contents_20_${l}`);
      const add = (tag: string) => tpl.appendChild(ctx.doc.createElementNS(NS.text, tag));
      if (o.links) add("text:index-entry-link-start");
      add("text:index-entry-chapter");
      add("text:index-entry-text");
      if (o.pages) {
        const tab = add("text:index-entry-tab-stop");
        tab.setAttributeNS(NS.style, "style:type", "right");
        tab.setAttributeNS(NS.style, "style:leader-char", o.leader === "none" ? " " : ".");
        add("text:index-entry-page-number");
      }
      if (o.links) add("text:index-entry-link-end");
      source.appendChild(tpl);
    }
  }
  toc.appendChild(source);
  const idx = ctx.doc.createElementNS(NS.text, "text:index-body");
  const title = el.querySelector(".docx-field-toc-title")?.textContent;
  if (title) {
    const tp = ctx.doc.createElementNS(NS.text, "text:p");
    tp.appendChild(ctx.doc.createTextNode(title));
    idx.appendChild(tp);
  }
  for (const row of Array.from(el.querySelectorAll(".docx-field-toc-row"))) {
    const p = ctx.doc.createElementNS(NS.text, "text:p");
    p.appendChild(ctx.doc.createTextNode(row.querySelector(".docx-field-toc-text")?.textContent ?? ""));
    const page = row.querySelector(".docx-field-toc-page")?.textContent ?? "";
    if (page) {
      p.appendChild(ctx.doc.createElementNS(NS.text, "text:tab"));
      p.appendChild(ctx.doc.createTextNode(page));
    }
    idx.appendChild(p);
  }
  toc.appendChild(idx);
  return toc;
}

function findTableStyle(ctx: OdfCtx, name: string): Element | undefined {
  for (const st of Array.from(ctx.doc.getElementsByTagName("style:style")))
    if (st.getAttribute("style:name") === name && st.getAttribute("style:family") === "table") return st;
  return undefined;
}
/** A table style carrying a left indent (fo:margin-left), cloning the preserved table style so
    its other properties (width, borders) survive. Cached per (base style + indent). */
function tableIndentStyleFor(ctx: OdfCtx, px: number, baseName: string | null): string {
  const key = `tind:${baseName ?? ""}|${Math.round(px)}`;
  const cached = ctx.created.get(key);
  if (cached) return cached;
  const name = `OTtbl${++odtTableIndentSeq}`;
  const base = baseName ? findTableStyle(ctx, baseName) : undefined;
  let st: Element;
  let props: Element;
  if (base) {
    st = base.cloneNode(true) as Element;
    st.setAttributeNS(NS.style, "style:name", name);
    props = st.getElementsByTagName("style:table-properties")[0] ?? st.appendChild(ctx.doc.createElementNS(NS.style, "style:table-properties"));
  } else {
    st = ctx.doc.createElementNS(NS.style, "style:style");
    st.setAttributeNS(NS.style, "style:name", name);
    st.setAttributeNS(NS.style, "style:family", "table");
    props = st.appendChild(ctx.doc.createElementNS(NS.style, "style:table-properties"));
  }
  props.setAttributeNS(NS.fo, "fo:margin-left", pxToCm(px));
  props.setAttributeNS(NS.table, "table:align", "left");
  ctx.auto.appendChild(st);
  ctx.created.set(key, name);
  return name;
}

/** A table style for the width, alignment and indent set in the table properties popover,
    cloned from the preserved table style. A percentage keeps the laid-out width beside it. */
function tablePropsStyleFor(ctx: OdfCtx, el: HTMLElement, baseName: string | null): string {
  const css = el.style.width, align = el.getAttribute("data-rdoc-talign") || "left";
  const ind = parseFloat(el.style.marginLeft) || 0, laid = Number(el.getAttribute("data-rdoc-tprops")) || 0;
  const key = `tprops:${baseName ?? ""}|${css}|${align}|${Math.round(ind)}|${laid}`;
  const cached = ctx.created.get(key);
  if (cached) return cached;
  const name = `OTtbl${++odtTableIndentSeq}`;
  const base = baseName ? findTableStyle(ctx, baseName) : undefined;
  const st = base ? (base.cloneNode(true) as Element) : ctx.doc.createElementNS(NS.style, "style:style");
  st.setAttributeNS(NS.style, "style:name", name);
  st.setAttributeNS(NS.style, "style:family", "table");
  const props = st.getElementsByTagName("style:table-properties")[0] ?? st.appendChild(ctx.doc.createElementNS(NS.style, "style:table-properties"));
  for (const a of ["style:width", "style:rel-width", "fo:margin-left", "fo:margin-right", "table:align"]) props.removeAttribute(a);
  const pct = css.endsWith("%") ? parseFloat(css) : 0;
  const px = pct ? laid : parseFloat(css) || (align !== "left" ? laid : 0);
  if (px > 0) props.setAttributeNS(NS.style, "style:width", pxToCm(px));
  if (pct) props.setAttributeNS(NS.style, "style:rel-width", `${Math.round(pct)}%`);
  // Without a width a table fills the margins; with one it sits left, centred or right.
  props.setAttributeNS(NS.table, "table:align", px > 0 || align !== "left" ? align : ind > 0 ? "left" : "margins");
  if (ind > 0 && align === "left") props.setAttributeNS(NS.fo, "fo:margin-left", pxToCm(ind));
  ctx.auto.appendChild(st);
  ctx.created.set(key, name);
  return name;
}

/** A table-column automatic style carrying a resized column width (px). Cached per width. */
function colStyleFor(ctx: OdfCtx, px: number): string {
  const key = `colw:${px}`;
  const cached = ctx.created.get(key);
  if (cached) return cached;
  const name = `OTcol${++odtColSeq}`;
  const st = ctx.doc.createElementNS(NS.style, "style:style");
  st.setAttributeNS(NS.style, "style:name", name);
  st.setAttributeNS(NS.style, "style:family", "table-column");
  const props = ctx.doc.createElementNS(NS.style, "style:table-column-properties");
  props.setAttributeNS(NS.style, "style:column-width", pxToCm(px));
  st.appendChild(props);
  ctx.auto.appendChild(st);
  ctx.created.set(key, name);
  return name;
}
/** A table-row automatic style carrying a resized row height (px). Cached per height. */
function rowStyleFor(ctx: OdfCtx, px: number): string {
  const key = `rowh:${px}`;
  const cached = ctx.created.get(key);
  if (cached) return cached;
  const name = `OTrow${++odtRowSeq}`;
  const st = ctx.doc.createElementNS(NS.style, "style:style");
  st.setAttributeNS(NS.style, "style:name", name);
  st.setAttributeNS(NS.style, "style:family", "table-row");
  const props = ctx.doc.createElementNS(NS.style, "style:table-row-properties");
  props.setAttributeNS(NS.style, "style:min-row-height", pxToCm(px));
  st.appendChild(props);
  ctx.auto.appendChild(st);
  ctx.created.set(key, name);
  return name;
}

// fo:border accepts the CSS-style keywords directly (solid/dashed/dotted/double).
function odtBorderValue(td: HTMLTableCellElement, side: string): string {
  const v = td.getAttribute(`data-rdoc-b${side}`);
  if (!v) return "none";
  const m = v.match(/^([\d.]+)px\s+(\w+)\s+(#[0-9a-fA-F]{3,8})/i);
  if (!m) return "0.018cm solid #000000";
  return `${pxToCm(parseFloat(m[1]!))} ${m[2]!.toLowerCase()} ${m[3]}`;
}
function findCellStyle(ctx: OdfCtx, name: string): Element | undefined {
  for (const st of Array.from(ctx.doc.getElementsByTagName("style:style")))
    if (st.getAttribute("style:name") === name && st.getAttribute("style:family") === "table-cell") return st;
  return undefined;
}
/** A table-cell automatic style carrying the cell's edited borders, shading and vertical
    alignment. The preserved cell style (if any) is cloned so its other properties survive.
    Cached per (base style + edits). */
function cellStyleFor(ctx: OdfCtx, td: HTMLTableCellElement): string | null {
  const bordered = td.classList.contains("rdoc-bordered");
  const shd = td.getAttribute("data-rdoc-shd");
  const va = td.getAttribute("data-rdoc-valign");
  if (!bordered && !shd && !va) return null;
  const sides = [["t", "border-top"], ["r", "border-right"], ["b", "border-bottom"], ["l", "border-left"]] as const;
  const spec = bordered ? sides.map(([s]) => odtBorderValue(td, s)) : [];
  const bg = shd ? (/^#[0-9a-f]{6}$/i.test(shd) ? shd.toLowerCase() : "transparent") : "";
  const baseName = td.getAttribute("data-odt-cellstyle") ?? "";
  const key = "cellb:" + baseName + "|" + spec.join("|") + "|" + bg + "|" + (va ?? "");
  const cached = ctx.created.get(key);
  if (cached) return cached;
  const name = `OTc${++odtCellBorderSeq}`;
  const base = baseName ? findCellStyle(ctx, baseName) : undefined;
  let st: Element;
  let props: Element;
  if (base) {
    st = base.cloneNode(true) as Element;
    st.setAttributeNS(NS.style, "style:name", name);
    props = st.getElementsByTagName("style:table-cell-properties")[0] ?? st.appendChild(ctx.doc.createElementNS(NS.style, "style:table-cell-properties"));
    if (bordered) for (const a of ["border", "border-top", "border-right", "border-bottom", "border-left"]) props.removeAttributeNS(NS.fo, a);
  } else {
    st = ctx.doc.createElementNS(NS.style, "style:style");
    st.setAttributeNS(NS.style, "style:name", name);
    st.setAttributeNS(NS.style, "style:family", "table-cell");
    props = st.appendChild(ctx.doc.createElementNS(NS.style, "style:table-cell-properties"));
  }
  if (bordered) sides.forEach(([, attr], i) => props.setAttributeNS(NS.fo, `fo:${attr}`, spec[i]!));
  if (bg) {
    props.setAttributeNS(NS.fo, "fo:background-color", bg);
    for (const im of Array.from(props.getElementsByTagName("style:background-image"))) props.removeChild(im);
  }
  if (va) props.setAttributeNS(NS.style, "style:vertical-align", va === "middle" || va === "bottom" ? va : "top");
  ctx.auto.appendChild(st);
  ctx.created.set(key, name);
  return name;
}
/** Build a fresh table:table from a table inserted in the editor (no skeleton): one column
    declaration per column, one cell per <td> with its edited content. No spans. */
function buildNewOdtTable(tableEl: HTMLElement, ctx: OdfCtx): Element {
  const rows = Array.from((tableEl as HTMLTableElement).rows);
  const gridCols = Math.max(1, ...rows.map((tr) => Array.from(tr.cells).reduce((s, td) => s + ((td as HTMLTableCellElement).colSpan || 1), 0)));
  const tbl = ctx.doc.createElementNS(NS.table, "table:table");
  tbl.setAttributeNS(NS.table, "table:name", `Table${++odtTableSeq}`);
  const tstyle = tableEl.getAttribute("data-odt-tablestyle");
  // Table indent (dragging the outer-left edge) -> a table style with fo:margin-left.
  const indentPx = parseFloat((tableEl as HTMLElement).style.marginLeft) || 0;
  const styleName = tableEl.hasAttribute("data-rdoc-tprops") ? tablePropsStyleFor(ctx, tableEl as HTMLElement, tstyle)
    : indentPx > 0 ? tableIndentStyleFor(ctx, indentPx, tstyle) : tstyle;
  if (styleName) tbl.setAttributeNS(NS.table, "table:style-name", styleName);
  // Resized column widths from a <colgroup> (px) take precedence over the preserved columns.
  const cgEl = tableEl.querySelector(":scope > colgroup");
  const colWidths: number[] = cgEl ? Array.from(cgEl.children).map((c) => parseFloat((c as HTMLElement).style.width) || 0) : [];
  // Column declarations: reuse the preserved ones when the count still matches, else default.
  let cols: { s: string; r: string }[] = [];
  try {
    cols = JSON.parse(tableEl.getAttribute("data-odt-cols") ?? "[]");
  } catch {
    cols = [];
  }
  const colTotal = cols.reduce((s, c) => s + (Number(c.r) || 1), 0);
  if (colWidths.length === gridCols && colWidths.every((w) => w > 0)) {
    for (const wpx of colWidths) {
      const col = ctx.doc.createElementNS(NS.table, "table:table-column");
      col.setAttributeNS(NS.table, "table:style-name", colStyleFor(ctx, wpx));
      tbl.appendChild(col);
    }
  } else if (cols.length && colTotal === gridCols) {
    for (const c of cols) {
      const col = ctx.doc.createElementNS(NS.table, "table:table-column");
      if (c.s) col.setAttributeNS(NS.table, "table:style-name", c.s);
      if (Number(c.r) > 1) col.setAttributeNS(NS.table, "table:number-columns-repeated", String(c.r));
      tbl.appendChild(col);
    }
  } else {
    const col = ctx.doc.createElementNS(NS.table, "table:table-column");
    col.setAttributeNS(NS.table, "table:number-columns-repeated", String(gridCols));
    tbl.appendChild(col);
  }
  // Walk the grid so a vertical merge writes number-rows-spanned + covered cells below.
  const covered = (): Element => ctx.doc.createElementNS(NS.table, "table:covered-table-cell");
  const occupied: ({ rows: number; span: number } | null)[] = [];
  let headRows: Element | null = null; // the <thead> rows repeat on each page
  for (const tr of rows) {
    const wtr = ctx.doc.createElementNS(NS.table, "table:table-row");
    const rh = parseFloat((tr as HTMLElement).style.height);
    if (rh > 0) wtr.setAttributeNS(NS.table, "table:style-name", rowStyleFor(ctx, rh));
    const domCells = Array.from(tr.cells);
    let di = 0;
    let col = 0;
    while (col < gridCols) {
      const occ = occupied[col];
      if (occ && occ.rows > 0) {
        for (let k = 0; k < occ.span; k++) wtr.appendChild(covered());
        occ.rows--;
        col += occ.span;
        continue;
      }
      const td = domCells[di++] as HTMLTableCellElement | undefined;
      if (!td) break;
      const cs = td.colSpan || 1;
      const rs = td.rowSpan || 1;
      const tc = ctx.doc.createElementNS(NS.table, "table:table-cell");
      const bstyle = cellStyleFor(ctx, td);
      const cstyle = bstyle ?? td.getAttribute("data-odt-cellstyle");
      if (cstyle) tc.setAttributeNS(NS.table, "table:style-name", cstyle);
      if (cs > 1) tc.setAttributeNS(NS.table, "table:number-columns-spanned", String(cs));
      if (rs > 1) tc.setAttributeNS(NS.table, "table:number-rows-spanned", String(rs));
      const cell = (td.querySelector(".docx-cell") as HTMLElement) ?? td;
      for (const node of Array.from(cell.childNodes)) {
        const b = htmlBlockToOdf(node, ctx);
        if (b) tc.appendChild(b);
      }
      if (!tc.firstChild) tc.appendChild(ctx.doc.createElementNS(NS.text, "text:p"));
      wtr.appendChild(tc);
      for (let k = 1; k < cs; k++) wtr.appendChild(covered()); // same-row covered (colspan)
      if (rs > 1) occupied[col] = { rows: rs - 1, span: cs };
      col += cs;
    }
    if (tr.parentElement?.tagName === "THEAD") {
      headRows ??= tbl.appendChild(ctx.doc.createElementNS(NS.table, "table:table-header-rows"));
      headRows.appendChild(wtr);
    } else tbl.appendChild(wtr);
  }
  return tbl;
}

/** Remove a block's trailing <br>: the editor's placeholder that keeps a line open, not a real
    line break (saved as text:line-break it made every empty paragraph two lines tall). */
function dropPlaceholderBr(el: Element): void {
  let n: Node | null = el.lastChild;
  while (n) {
    if (n.nodeType === 3 && !(n.textContent ?? "")) { n = n.previousSibling; continue; }
    if (n.nodeType !== 1) return;
    const e = n as Element;
    if (e.tagName.toLowerCase() === "br") { e.remove(); return; }
    if (e.hasAttribute("data-odt-xml") || !e.lastChild) return;
    n = e.lastChild;
  }
}

// Section and index markers become placeholders, nested back into their element by nestWraps.
const TMP_NS = "urn:richdoc:odt-tmp";
function htmlBlockToOdf(node: Node, ctx: OdfCtx): Element | null {
  if (node.nodeType === 1) {
    const el = node as HTMLElement;
    const open = el.getAttribute("data-odt-wrap-open"), close = el.getAttribute("data-odt-wrap-close");
    if (open !== null || close !== null) {
      const m = ctx.doc.createElementNS(TMP_NS, open !== null ? "rdoc:open" : "rdoc:close");
      m.setAttribute("id", open ?? close ?? "");
      m.setAttribute("kind", el.getAttribute("data-odt-wrap") ?? "");
      if (open !== null) m.setAttribute("xml", el.getAttribute("data-odt-wrap-xml") ?? "");
      return m;
    }
    const b = blockToOdf(el, ctx);
    if (b && el.hasAttribute("data-odt-inidx")) b.setAttributeNS(TMP_NS, "rdoc:inidx", "1");
    return b;
  }
  return blockToOdf(node, ctx);
}

/** Nest the blocks between each open/close placeholder pair into its section, or put the kept
    index in place of its shown body. A lost close ends at its container's end; a lost open
    leaves the blocks where they are. */
function nestWraps(root: Element): void {
  const isTmp = (e: Element | null, local: string) => !!e && e.namespaceURI === TMP_NS && e.localName === local;
  const names = new Set<string>();
  const walk = (parent: Element): void => {
    for (let c = parent.firstElementChild; c; ) {
      const next = c.nextElementSibling;
      if (isTmp(c, "close")) c.remove();
      else if (isTmp(c, "open")) {
        const id = c.getAttribute("id"), kind = c.getAttribute("kind");
        const made = importPassthrough(root.ownerDocument, c.getAttribute("xml") ?? "");
        const name = made?.getAttribute("text:name") ?? "";
        const dup = !!name && names.has(name);
        if (name) names.add(name);
        // The blocks up to the matching close.
        const inside: Element[] = [];
        let end = next;
        while (end && !(isTmp(end, "close") && end.getAttribute("id") === id)) {
          inside.push(end);
          end = end.nextElementSibling;
        }
        const after = end ? end.nextElementSibling : null;
        end?.remove();
        if (made && !dup && kind === "index") {
          for (const b of inside) if (b.hasAttributeNS(TMP_NS, "inidx")) b.remove();
          parent.insertBefore(made, c);
          // Anything typed beside the index stays after it.
          for (const b of inside) if (b.parentNode) parent.insertBefore(b, c);
        } else if (made && !dup) {
          parent.insertBefore(made, c);
          for (const b of inside) made.appendChild(b);
          walk(made);
        }
        c.remove();
        c = made && !dup ? after : next;
        continue;
      } else walk(c);
      c = next;
    }
  };
  walk(root);
  for (const e of Array.from(root.getElementsByTagName("*"))) e.removeAttributeNS(TMP_NS, "inidx");
}

/** A placeholder for a column break: split like a page break, onto a column-break style. */
function colBreakMark(ctx: OdfCtx): Element {
  const m = ctx.doc.createElementNS(TMP_NS, "rdoc:pagebreak");
  m.setAttribute("kind", "column");
  return m;
}

/** A paragraph style like `name` (automatic: a copy; named: a child) that starts a new page or column. */
function breakStyleFor(ctx: OdfCtx, name: string, kind: "page" | "column" = "page"): string {
  const key = `${kind === "page" ? "pb" : "cb"}:${name}`;
  const had = ctx.created.get(key);
  if (had) return had;
  const auto = name ? Array.from(ctx.auto.children).find((c) => c.getAttribute("style:family") === "paragraph" && c.getAttribute("style:name") === name) : undefined;
  const st = auto ? (auto.cloneNode(true) as Element) : ctx.doc.createElementNS(NS.style, "style:style");
  st.setAttributeNS(NS.style, "style:family", "paragraph");
  if (!auto && name) st.setAttributeNS(NS.style, "style:parent-style-name", name);
  st.removeAttribute("style:master-page-name");
  let pp = Array.from(st.children).find((c) => c.tagName === "style:paragraph-properties");
  if (!pp) {
    pp = ctx.doc.createElementNS(NS.style, "style:paragraph-properties");
    st.insertBefore(pp, st.firstChild);
  }
  pp.setAttributeNS(NS.fo, "fo:break-before", kind);
  const taken = new Set(Array.from(ctx.auto.children).map((c) => c.getAttribute("style:name")));
  let n = 1;
  while (taken.has(`OT_pb${n}`)) n++;
  st.setAttributeNS(NS.style, "style:name", `OT_pb${n}`);
  const out = equivalentStyleName(ctx.auto, st) ?? (ctx.auto.appendChild(st), `OT_pb${n}`);
  ctx.created.set(key, out);
  return out;
}

/** Turn page break placeholders into ODF: a paragraph split where the break was typed, the part
    after it on a style with fo:break-before="page"; one between blocks breaks before the next. */
function applyPageBreaks(root: Element, ctx: OdfCtx): void {
  const isPara = (e: Element | null) => !!e && e.namespaceURI === NS.text && (e.localName === "p" || e.localName === "h");
  const marks = Array.from(root.getElementsByTagNameNS(TMP_NS, "pagebreak"));
  const kindOf = (m: Element): "page" | "column" => (m.getAttribute("kind") === "column" ? "column" : "page");
  for (const m of marks) {
    let p: Element | null = m.parentElement;
    while (p && !isPara(p) && p !== root) p = p.parentElement;
    if (!p || p === root || !isPara(p)) {
      // Between blocks: the next paragraph starts the page (a new empty one when none follows).
      let next = m.nextElementSibling;
      if (!isPara(next)) {
        next = ctx.doc.createElementNS(NS.text, "text:p");
        m.parentNode!.insertBefore(next, m.nextSibling);
      }
      next!.setAttributeNS(NS.text, "text:style-name", breakStyleFor(ctx, next!.getAttribute("text:style-name") ?? "", kindOf(m)));
      m.remove();
      continue;
    }
    // Split p at m, cloning the inline elements on the path for the part after it.
    const path: Element[] = [];
    for (let a = m.parentElement; a && a !== p; a = a.parentElement) path.unshift(a);
    const containers = [p, ...path];
    const clones = containers.map((c) => c.cloneNode(false) as Element);
    for (let i = 1; i < clones.length; i++) clones[i - 1]!.appendChild(clones[i]!);
    for (let i = containers.length - 1; i >= 0; i--) {
      const ref: Node = i === containers.length - 1 ? m : containers[i + 1]!;
      while (ref.nextSibling) clones[i]!.appendChild(ref.nextSibling);
    }
    m.remove();
    const right = clones[0]!;
    right.removeAttribute("xml:id");
    right.removeAttribute("text:id");
    for (const c of clones.slice(1).reverse()) if (!c.firstChild) c.remove();
    const blank = (e: Element) => !(e.textContent ?? "").length && Array.from(e.getElementsByTagName("*")).every((x) => x.localName === "span");
    const style = p.getAttribute("text:style-name") ?? "";
    if (blank(p)) {
      // Nothing before the break: this paragraph itself starts the page.
      p.replaceChildren(...Array.from(right.childNodes));
      p.setAttributeNS(NS.text, "text:style-name", breakStyleFor(ctx, style, kindOf(m)));
      continue;
    }
    right.setAttributeNS(NS.text, "text:style-name", breakStyleFor(ctx, style, kindOf(m)));
    p.parentNode!.insertBefore(right, p.nextSibling);
  }
}

function blockToOdf(node: Node, ctx: OdfCtx): Element | null {
  if (node.nodeType === 3) {
    if (!(node.textContent ?? "").trim()) return null;
    const p = ctx.doc.createElementNS(NS.text, "text:p");
    p.appendChild(ctx.doc.createTextNode(node.textContent ?? ""));
    return p;
  }
  if (node.nodeType !== 1) return null;
  const el = node as HTMLElement;
  const tag = el.tagName.toLowerCase();
  if (el.classList.contains("docx-table")) {
    const skel = el.getAttribute("data-odt-xml");
    return skel ? rebuildOdtTable(el, skel, ctx) : buildNewOdtTable(el, ctx);
  }
  if (el.classList.contains("docx-field-toc")) return buildOdtToc(el, ctx);
  // A block text box: its frame, seated in the paragraph after it (or left in the body when on the page).
  if (tag === "div" && el.classList.contains("docx-shape") && el.hasAttribute("data-odt-textbox")) {
    const frame = buildTextBoxFrame(el, ctx);
    if (frame) (ctx.hoisted ??= []).push(frame);
    return frame;
  }
  // A section-break page boundary is display-only; the real break rides the paragraph's style.
  if (el.getAttribute("data-docx-pagebreak") === "manual") return ctx.doc.createElementNS(TMP_NS, "rdoc:pagebreak");
  if (el.hasAttribute("data-rdoc-colbreak")) return colBreakMark(ctx);
  if (el.getAttribute("data-docx-pagebreak")) return null;
  const stash = el.getAttribute("data-odt-xml");
  if (stash) return el.hasAttribute("data-shape-edit") ? editedShapeNode(el, stash, ctx) : importPassthrough(ctx.doc, stash);
  if (tag === "ul" || tag === "ol") return htmlListToOdf(el, ctx);
  const applyAlign = (block: Element, hlevel?: number): void => {
    // A named paragraph style; a heading keeps its own style while its level is unchanged.
    const hstyle = hlevel && Number(el.getAttribute("data-odt-hlevel")) === hlevel ? el.getAttribute("data-odt-hstyle") : null;
    const base = el.getAttribute("data-rdoc-style") || hstyle || (hlevel ? null : el.getAttribute("data-odt-pstyle")) || undefined;
    const name = paraStyleFor(ctx.doc, ctx.auto, ctx.created, {
      align: el.style.textAlign || undefined,
      indentPx: parseFloat(el.style.marginLeft) || undefined,
      // A line height in px is exact; max()/calc() are at-least/leading, kept by the stash.
      lineHeight: /^[\d.]+$/.test(el.style.lineHeight) ? parseFloat(el.style.lineHeight) : undefined,
      lineExactPx: /^[\d.]+px$/.test(el.style.lineHeight) ? parseFloat(el.style.lineHeight) : undefined,
      textIndentPx: parseFloat(el.style.textIndent) || undefined,
      rightPx: parseFloat(el.style.marginRight) || undefined,
      rtl: el.style.direction === "rtl",
      spaceBeforePx: el.style.marginTop !== "" ? parseFloat(el.style.marginTop) || 0 : undefined,
      spaceAfterPx: el.style.marginBottom !== "" ? parseFloat(el.style.marginBottom) || 0 : undefined,
      parent: base,
      breakBefore: el.getAttribute("data-odt-break-before") || undefined,
      breakAfter: el.getAttribute("data-odt-break-after") || undefined,
      masterPage: el.getAttribute("data-odt-masterpage") || undefined,
      tabStops: parseTabStops(el.getAttribute("data-rdoc-tabstops")),
      shading: toHex6(el.style.backgroundColor) || undefined,
      borders: blockBorders(el),
      stashXml: el.getAttribute("data-odt-ppr"),
      extra: popoverParaAttrs(el),
    });
    // direct formatting -> an automatic style (parented to the named one); otherwise the named style itself
    if (name) block.setAttributeNS(NS.text, "text:style-name", name);
    else if (base) block.setAttributeNS(NS.text, "text:style-name", base);
  };
  const m = /^h([1-6])$/.exec(tag);
  if (m) {
    const h = ctx.doc.createElementNS(NS.text, "text:h");
    // h6 stands for levels 6-10 (data-rdoc-level), the levels ODF allows.
    const deep = m[1] === "6" ? Number(el.getAttribute("data-rdoc-level")) : 0;
    const level = deep >= 6 && deep <= 10 ? deep : Number(m[1]);
    h.setAttributeNS(NS.text, "text:outline-level", String(level));
    applyAlign(h, level);
    dropPlaceholderBr(el);
    htmlInlineToOdf(el, h, FMT0, ctx);
    return h;
  }
  dropPlaceholderBr(el);
  // p, div, and anything else become a paragraph
  const p = ctx.doc.createElementNS(NS.text, "text:p");
  applyAlign(p);
  htmlInlineToOdf(el, p, FMT0, ctx);
  return p;
}

/** Return the document's master page, creating a minimal "Standard" one (with a page
    layout to reference) if the file has none, so a header/footer can be added from
    scratch. Most ODF files already have one; this covers the rare file that does not. */
function ensureMasterPage(doc: Document): Element | null {
  const existing = doc.getElementsByTagName("style:master-page")[0];
  if (existing) return existing;
  const root = doc.documentElement;
  if (!root) return null;
  let pl = doc.getElementsByTagName("style:page-layout")[0];
  let plName = pl?.getAttribute("style:name") ?? null;
  if (!plName) {
    pl = doc.createElementNS(NS.style, "style:page-layout");
    plName = "pm-rdoc";
    pl.setAttributeNS(NS.style, "style:name", plName);
    pl.appendChild(doc.createElementNS(NS.style, "style:page-layout-properties"));
    ensureAutoStyles(doc, "office:master-styles").appendChild(pl);
  }
  let ms = doc.getElementsByTagName("office:master-styles")[0];
  if (!ms) {
    ms = doc.createElementNS(NS.office, "office:master-styles");
    root.appendChild(ms);
  }
  const master = doc.createElementNS(NS.style, "style:master-page");
  master.setAttributeNS(NS.style, "style:name", "Standard");
  master.setAttributeNS(NS.style, "style:page-layout-name", plName);
  ms.appendChild(master);
  return master;
}

/** Write edited header/footer HTML back into the master pages in styles.xml. A part path is
    "header"/"footer" for the default master, or "header@<master>"/"footer@<master>" for a
    distinct per-section master. */
function applyHeaderFooter(files: Record<string, Uint8Array>, parts: { path: string; html: string }[], dropped: string[] = []): void {
  // "header"/"footer" (default), "header@M"/"footer@M" (per-section master), "header-left@M" /
  // "header-first@M" (even / first-page variants, ODF style:header-left / style:header-first), and
  // the "header:even" / "header:first" sentinels from a freshly-toggled variant.
  const hf = parts.filter((p) => /^(header|footer)(-left|-first)?(@|$)/.test(p.path) || /^(header|footer):(even|first)$/.test(p.path));
  if (!hf.length || !files["styles.xml"]) return;
  const doc = new DOMParser().parseFromString(strFromU8(files["styles.xml"]), "application/xml");
  const defaultMaster = ensureMasterPage(doc);
  const byName = (name: string): Element | null =>
    Array.from(doc.getElementsByTagName("style:master-page")).find((m) => m.getAttribute("style:name") === name) ?? null;
  const ctx: OdfCtx = {
    doc,
    auto: ensureAutoStyles(doc, "office:master-styles"),
    created: new Map(),
    files,
    pics: [],
    objs: [],
    dropped,
    refMeta: new Map(),
    rangedIds: new Set(),
    done: new Map(),
    changes: [],
  };
  for (const p of hf) {
    const sentinel = /^(header|footer):(even|first)$/.exec(p.path);
    let role: string, slot: string, master: Element | null;
    if (sentinel) { role = sentinel[1]!; slot = sentinel[2] === "even" ? "-left" : "-first"; master = defaultMaster; }
    else {
      const m = /^(header|footer)(-left|-first)?(?:@(.+))?$/.exec(p.path);
      if (!m) continue;
      role = m[1]!; slot = m[2] ?? ""; master = m[3] ? byName(m[3]) : defaultMaster;
    }
    if (!master) continue;
    const tag = (role === "header" ? "style:header" : "style:footer") + slot;
    let el = master.getElementsByTagName(tag)[0];
    if (!el) {
      el = doc.createElementNS(NS.style, tag);
      master.appendChild(el);
    }
    while (el.firstChild) el.removeChild(el.firstChild);
    const htmlDoc = new DOMParser().parseFromString(p.html || "<p><br></p>", "text/html");
    for (const node of Array.from(htmlDoc.body.childNodes)) {
      const block = htmlBlockToOdf(node, ctx);
      if (block) el.appendChild(block);
    }
    seatHoisted(ctx);
    nestWraps(el);
    applyPageBreaks(el, ctx);
    if (!el.firstChild) el.appendChild(doc.createElementNS(NS.text, "text:p"));
  }
  addManifestEntries(files, ctx.pics);
  addObjectManifestEntries(files, ctx.objs);
  files["styles.xml"] = strToU8(serializeXml(doc));
}

/** Build the <text:tracked-changes> region from the changes collected while serializing. */
function buildTrackedChanges(ctx: OdfCtx): Element | null {
  if (!ctx.changes.length) return null;
  const tc = ctx.doc.createElementNS(NS.text, "text:tracked-changes");
  for (const ch of ctx.changes) {
    const region = ctx.doc.createElementNS(NS.text, "text:changed-region");
    region.setAttributeNS(NS.text, "text:id", ch.id);
    const kind = ctx.doc.createElementNS(NS.text, ch.type === "insertion" ? "text:insertion" : ch.type === "format" ? "text:format-change" : "text:deletion");
    const info = ctx.doc.createElementNS(NS.office, "office:change-info");
    if (ch.author) {
      const cr = ctx.doc.createElementNS(NS.dc, "dc:creator");
      cr.textContent = ch.author;
      info.appendChild(cr);
    }
    if (ch.date) {
      const dt = ctx.doc.createElementNS(NS.dc, "dc:date");
      dt.textContent = ch.date;
      info.appendChild(dt);
    }
    kind.appendChild(info);
    if (ch.type === "deletion") {
      for (const line of (ch.deleted ?? "").split("\n")) {
        const p = ctx.doc.createElementNS(NS.text, "text:p");
        if (line) p.textContent = line;
        kind.appendChild(p);
      }
    }
    region.appendChild(kind);
    tc.appendChild(region);
  }
  return tc;
}

/** Page-layout options beyond size, margins and columns. */
type OdtPageExtras = { start?: string; colSep?: boolean; colWidths?: number[]; colSpaces?: number[]; pageColor?: string; mirror?: boolean };

/** Set a page-layout-properties element's size, orientation, margins and columns (px -> cm), in
    place. Shared by the document Page setup and per-section master pages. */
const ODT_NUMFMT_WRITE: Record<string, string> = { decimal: "1", lowerRoman: "i", upperRoman: "I", lowerLetter: "a", upperLetter: "A" };
function setPageLayoutGeom(doc: Document, props: Element, g: { w: number; h: number; mt: number; mr: number; mb: number; ml: number; cols?: number; colGap?: number; vertical?: boolean; rtl?: boolean; pageBorder?: PageBorder; pageNumFormat?: string } & OdtPageExtras): void {
  // Size + orientation (page-width/height are stored already swapped for landscape).
  props.setAttributeNS(NS.fo, "fo:page-width", pxToCm(g.w));
  props.setAttributeNS(NS.fo, "fo:page-height", pxToCm(g.h));
  props.setAttributeNS(NS.style, "style:print-orientation", g.w > g.h ? "landscape" : "portrait");
  // Writing direction: tategaki (tb-rl) / horizontal RTL (rl-tb) / default (lr-tb).
  props.setAttributeNS(NS.style, "style:writing-mode", g.vertical ? "tb-rl" : g.rtl ? "rl-tb" : "lr-tb");
  // Margins.
  props.setAttributeNS(NS.fo, "fo:margin-top", pxToCm(g.mt));
  props.setAttributeNS(NS.fo, "fo:margin-right", pxToCm(g.mr));
  props.setAttributeNS(NS.fo, "fo:margin-bottom", pxToCm(g.mb));
  props.setAttributeNS(NS.fo, "fo:margin-left", pxToCm(g.ml));
  // Columns: count + gap, or one style:column per column (unequal widths), and a separator line.
  const n = g.cols && g.cols > 1 ? g.cols : 1;
  for (const old of Array.from(props.getElementsByTagName("style:columns"))) old.parentNode!.removeChild(old);
  if (n > 1) {
    const colsEl = doc.createElementNS(NS.style, "style:columns");
    colsEl.setAttributeNS(NS.fo, "fo:column-count", String(n));
    colsEl.setAttributeNS(NS.fo, "fo:column-gap", pxToCm(g.colGap ?? 36));
    if (g.colSep) {
      const sep = doc.createElementNS(NS.style, "style:column-sep");
      sep.setAttributeNS(NS.style, "style:style", "solid");
      sep.setAttributeNS(NS.style, "style:width", "0.018cm");
      sep.setAttributeNS(NS.style, "style:color", "#000000");
      sep.setAttributeNS(NS.style, "style:height", "100%");
      colsEl.appendChild(sep);
    }
    if (g.colWidths?.length === n) {
      // rel-width counts a column's own start / end indents: half the gap on each side.
      const gap = (i: number) => (i < 0 || i >= n - 1 ? 0 : g.colSpaces?.[i] ?? g.colGap ?? 36);
      g.colWidths.forEach((w, i) => {
        const c = doc.createElementNS(NS.style, "style:column");
        c.setAttributeNS(NS.style, "style:rel-width", `${Math.round((w + gap(i - 1) / 2 + gap(i) / 2) * 15)}*`);
        c.setAttributeNS(NS.fo, "fo:start-indent", pxToCm(gap(i - 1) / 2));
        c.setAttributeNS(NS.fo, "fo:end-indent", pxToCm(gap(i) / 2));
        colsEl.appendChild(c);
      });
    }
    props.appendChild(colsEl);
  }
  // Page colour, and which pages the layout serves: an odd / even section start, or mirrored margins.
  if ("pageColor" in g) {
    props.removeAttributeNS(NS.fo, "background-color");
    if (g.pageColor) props.setAttributeNS(NS.fo, "fo:background-color", `#${g.pageColor.toLowerCase()}`);
  }
  const pl = props.parentElement;
  if (pl?.localName === "page-layout") {
    const mirror = "mirror" in g ? g.mirror : pl.getAttribute("style:page-usage") === "mirrored";
    const usage = g.start === "oddPage" ? "right" : g.start === "evenPage" ? "left" : mirror ? "mirrored" : "";
    if (usage) pl.setAttributeNS(NS.style, "style:page-usage", usage);
    else pl.removeAttributeNS(NS.style, "page-usage");
  }
  // Page border: a uniform fo:border on the page layout; clear any per-side variants too.
  for (const a of ["fo:border", "fo:border-top", "fo:border-right", "fo:border-bottom", "fo:border-left"]) props.removeAttributeNS(NS.fo, a.slice(3));
  if (g.pageBorder) {
    const pb = g.pageBorder;
    props.setAttributeNS(NS.fo, "fo:border", `${pxToCm(pb.widthPx)} ${pb.style} #${pb.color.toLowerCase()}`);
  }
  // Page-number format: style:num-format on the page layout (odt has no page-layout start number).
  props.removeAttributeNS(NS.style, "num-format");
  if (g.pageNumFormat && ODT_NUMFMT_WRITE[g.pageNumFormat]) props.setAttributeNS(NS.style, "style:num-format", ODT_NUMFMT_WRITE[g.pageNumFormat]!);
}

/** Remove a section master's style:header/style:footer when its section has linked back to the
    default (no data-rdoc-sec*key on the boundary paragraph), so a relink sticks on reopen. */
function reconcileSectionBands(files: Record<string, Uint8Array>, htmlDoc: Document): void {
  const secs = Array.from(htmlDoc.querySelectorAll("[data-odt-masterpage]"));
  if (!secs.length || !files["styles.xml"]) return;
  const doc = new DOMParser().parseFromString(strFromU8(files["styles.xml"]), "application/xml");
  const byName = (name: string | null): Element | null =>
    name ? (Array.from(doc.getElementsByTagName("style:master-page")).find((m) => m.getAttribute("style:name") === name) ?? null) : null;
  let touched = false;
  const drop = (master: Element, tag: string) => { const e = master.getElementsByTagName(tag)[0]; if (e) { e.parentNode!.removeChild(e); touched = true; } };
  for (const el of secs) {
    const master = byName(el.getAttribute("data-odt-masterpage"));
    if (!master) continue;
    if (!el.getAttribute("data-rdoc-secheaderkey")) drop(master, "style:header");
    if (!el.getAttribute("data-rdoc-secfooterkey")) drop(master, "style:footer");
  }
  if (touched) files["styles.xml"] = strToU8(serializeXml(doc));
}

/** Update the first page-layout in styles.xml from the edited document geometry. */
function applyPageMargins(files: Record<string, Uint8Array>, geometry: PageGeometry): void {
  if (!files["styles.xml"]) return;
  const doc = new DOMParser().parseFromString(strFromU8(files["styles.xml"]), "application/xml");
  const pl = doc.getElementsByTagName("style:page-layout")[0];
  if (!pl) return;
  let props = pl.getElementsByTagName("style:page-layout-properties")[0];
  if (!props) {
    props = doc.createElementNS(NS.style, "style:page-layout-properties");
    pl.insertBefore(props, pl.firstChild);
  }
  setPageLayoutGeom(doc, props, { w: geometry.widthPx, h: geometry.heightPx, mt: geometry.margin.top, mr: geometry.margin.right, mb: geometry.margin.bottom, ml: geometry.margin.left, cols: geometry.columns, colGap: geometry.columnGapPx, vertical: geometry.vertical, rtl: geometry.rtl, pageBorder: geometry.pageBorder, pageNumFormat: geometry.pageNumFormat, start: geometry.start, colSep: geometry.colSep, colWidths: geometry.colWidths, colSpaces: geometry.colSpaces, pageColor: geometry.pageColor, mirror: geometry.mirrorMargins });
  // The other page layouts (section masters) share the page colour and mirrored margins.
  for (const other of Array.from(doc.getElementsByTagName("style:page-layout")).slice(1)) {
    const op = other.getElementsByTagName("style:page-layout-properties")[0];
    if (!op) continue;
    op.removeAttributeNS(NS.fo, "background-color");
    if (geometry.pageColor) op.setAttributeNS(NS.fo, "fo:background-color", `#${geometry.pageColor.toLowerCase()}`);
    const u = other.getAttribute("style:page-usage");
    if (geometry.mirrorMargins && !u) other.setAttributeNS(NS.style, "style:page-usage", "mirrored");
    else if (!geometry.mirrorMargins && u === "mirrored") other.removeAttributeNS(NS.style, "page-usage");
  }
  // Note number formats: text:notes-configuration in office:styles, one per note class.
  for (const kind of ["footnote", "endnote"] as const) {
    const fmt = geometry.noteFmt?.[kind];
    const cur = Array.from(doc.getElementsByTagName("text:notes-configuration")).find((e) => e.getAttribute("text:note-class") === kind);
    if (!fmt) continue; // unset keeps what the file had
    let conf = cur;
    if (!conf) {
      let os = doc.getElementsByTagName("office:styles")[0];
      if (!os) { os = doc.createElementNS(NS.office, "office:styles"); doc.documentElement!.appendChild(os); }
      conf = doc.createElementNS(NS.text, "text:notes-configuration");
      conf.setAttributeNS(NS.text, "text:note-class", kind);
      os.appendChild(conf);
    }
    conf.setAttributeNS(NS.style, "style:num-format", ODT_NUMFMT_WRITE[fmt] ?? "1");
  }
  // Line numbering: a document-level text:linenumbering-configuration in office:styles (odt has no
  // per-section / start; only on/off, interval and restart-each-page round-trip).
  for (const e of Array.from(doc.getElementsByTagName("text:linenumbering-configuration"))) e.parentNode!.removeChild(e);
  if (geometry.lineNumbers) {
    let officeStyles = doc.getElementsByTagName("office:styles")[0];
    if (!officeStyles) { officeStyles = doc.createElementNS(NS.office, "office:styles"); doc.documentElement!.appendChild(officeStyles); }
    const lnc = doc.createElementNS(NS.text, "text:linenumbering-configuration");
    lnc.setAttributeNS(NS.text, "text:number-lines", "true");
    lnc.setAttributeNS(NS.text, "text:count-empty-lines", "true");
    lnc.setAttributeNS(NS.text, "text:increment", String(Math.max(1, Math.round(geometry.lineNumberInterval ?? 1))));
    lnc.setAttributeNS(NS.text, "text:restart-on-page-change", geometry.lineNumberRestart === "newPage" ? "true" : "false");
    officeStyles.appendChild(lnc);
  }
  files["styles.xml"] = strToU8(serializeXml(doc));
}

/** Ensure each in-document section (a paragraph carrying data-rdoc-secstart + a master-page name)
    has a master-page + page-layout in styles.xml with that geometry, creating them for inserted
    sections and updating them for edited ones. The paragraph's text:style-name already references
    the master via style:master-page-name (set in htmlBlockToOdf). */
function applySectionMasters(files: Record<string, Uint8Array>, htmlDoc: Document, docPage?: PageGeometry): void {
  const secs = Array.from(htmlDoc.querySelectorAll("[data-rdoc-secstart][data-odt-masterpage]"));
  if (!secs.length || !files["styles.xml"]) return;
  const doc = new DOMParser().parseFromString(strFromU8(files["styles.xml"]), "application/xml");
  const root = doc.documentElement;
  if (!root) return;
  const layouts = ensureAutoStyles(doc); // style:page-layout lives in office:automatic-styles
  let masters = doc.getElementsByTagName("office:master-styles")[0]; // style:master-page lives here
  if (!masters) { masters = doc.createElementNS(NS.office, "office:master-styles"); root.appendChild(masters); }
  let touched = false;
  for (const el of secs) {
    const name = el.getAttribute("data-odt-masterpage")!;
    let g: { w: number; h: number; mt: number; mr: number; mb: number; ml: number; cols?: number; colGap?: number; vertical?: boolean; rtl?: boolean; pageBorder?: PageBorder; pageNumFormat?: string } & OdtPageExtras;
    try { g = JSON.parse(el.getAttribute("data-rdoc-secstart")!); } catch { continue; }
    if (docPage) { g.pageColor = docPage.pageColor; g.mirror = docPage.mirrorMargins; }
    let master = Array.from(doc.getElementsByTagName("style:master-page")).find((m) => m.getAttribute("style:name") === name);
    // Leave an untouched section's existing master byte-for-byte; only act on edited / inserted ones.
    if (master && el.getAttribute("data-rdoc-secedited") !== "1") continue;
    touched = true;
    let plName = master?.getAttribute("style:page-layout-name") ?? `${name}-pl`;
    let pl = Array.from(doc.getElementsByTagName("style:page-layout")).find((p) => p.getAttribute("style:name") === plName);
    if (!pl) {
      pl = doc.createElementNS(NS.style, "style:page-layout");
      pl.setAttributeNS(NS.style, "style:name", plName);
      layouts.appendChild(pl);
    }
    let props = pl.getElementsByTagName("style:page-layout-properties")[0];
    if (!props) { props = doc.createElementNS(NS.style, "style:page-layout-properties"); pl.insertBefore(props, pl.firstChild); }
    setPageLayoutGeom(doc, props, g);
    if (!master) {
      master = doc.createElementNS(NS.style, "style:master-page");
      master.setAttributeNS(NS.style, "style:name", name);
      master.setAttributeNS(NS.style, "style:page-layout-name", plName);
      masters.appendChild(master);
    }
  }
  if (touched) files["styles.xml"] = strToU8(serializeXml(doc));
}

/** Rebuild an .odt from edited HTML, preserving every other part of the archive. */
/** Add user-authored styles to styles.xml's office:styles, translating the CSS-like props to a
    style:style (paragraph or text family). */
function addOdtStyles(files: Record<string, Uint8Array>, styles: NewStyle[]): void {
  const key = "styles.xml";
  const doc = files[key]
    ? new DOMParser().parseFromString(strFromU8(files[key]!), "application/xml")
    : new DOMParser().parseFromString(`<office:document-styles xmlns:office="${NS.office}" xmlns:style="${NS.style}" xmlns:fo="${NS.fo}" xmlns:text="${NS.text}"><office:styles/></office:document-styles>`, "application/xml");
  let officeStyles = doc.getElementsByTagName("office:styles")[0];
  if (!officeStyles) {
    officeStyles = doc.createElementNS(NS.office, "office:styles");
    doc.documentElement!.appendChild(officeStyles);
  }
  // Existing named styles by id, so editing replaces a style's properties in place.
  const existingById = new Map<string, Element>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    const id = st.getAttribute("style:name");
    if (id) existingById.set(id, st);
  }
  // ODF keeps style properties as attributes on these elements, so on edit only the dialog's
  // own attributes are re-derived; the long tail (fo:keep-with-next, text-indent, ...) is kept.
  const directChild = (parent: Element, tag: string): Element | undefined => Array.from(parent.children).find((c) => c.tagName === tag);
  const PARA_FO = ["text-align", "margin-left", "margin-top", "margin-bottom", "line-height", "background-color", "border-top", "border-right", "border-bottom", "border-left"];
  const RUN_FO = ["font-weight", "font-style", "color", "font-size", "background-color", "font-family"];
  const RUN_STYLE = ["text-underline-style", "text-underline-width", "text-underline-color", "text-line-through-style", "text-line-through-type", "font-name"];
  for (const s of styles) {
    const c = s.css;
    const prev = existingById.get(s.id);
    const st = prev ?? doc.createElementNS(NS.style, "style:style");
    if (!prev) {
      st.setAttributeNS(NS.style, "style:name", s.id);
      st.setAttributeNS(NS.style, "style:display-name", s.name);
      st.setAttributeNS(NS.style, "style:family", s.kind === "paragraph" ? "paragraph" : "text");
    }
    else if (st.hasAttribute("style:display-name") || s.name !== s.id) st.setAttributeNS(NS.style, "style:display-name", s.name); // renamed
    if (s.kind === "paragraph") {
      for (const [attr, v] of [["style:parent-style-name", s.basedOn], ["style:next-style-name", s.next]] as const) {
        if (v === undefined) continue;
        if (v && v !== s.id) st.setAttributeNS(NS.style, attr, v);
        else st.removeAttributeNS(NS.style, attr.slice(6)); // "" = the default style
      }
    }
    if (s.kind === "paragraph") {
      const a = ODF_ALIGN[c["text-align"] ?? ""];
      const align = a && a !== "left" ? (a === "right" ? "end" : a === "center" ? "center" : "justify") : undefined;
      const pBorders = (["top", "right", "bottom", "left"] as const).map((side) => ({ side, b: parseCssBorder(c[`border-${side}`]) })).filter((x) => x.b);
      const hasPara = !!(align || c["margin-left"] || c["margin-top"] || c["margin-bottom"] || c["line-height"] || c["background-color"] || pBorders.length || c["--rdoc-tabstops"]);
      let pp = directChild(st, "style:paragraph-properties");
      if (pp || hasPara) {
        if (!pp) { pp = doc.createElementNS(NS.style, "style:paragraph-properties"); st.insertBefore(pp, st.firstChild); }
        for (const attr of PARA_FO) pp.removeAttributeNS(NS.fo, attr); // re-derive only the modeled attrs
        if (align) pp.setAttributeNS(NS.fo, "fo:text-align", align);
        if (c["margin-left"]) pp.setAttributeNS(NS.fo, "fo:margin-left", pxToCm(parseFloat(c["margin-left"])));
        if (c["margin-top"]) pp.setAttributeNS(NS.fo, "fo:margin-top", pxToCm(parseFloat(c["margin-top"])));
        if (c["margin-bottom"]) pp.setAttributeNS(NS.fo, "fo:margin-bottom", pxToCm(parseFloat(c["margin-bottom"])));
        const lh = c["line-height"] ?? "";
        if (/^[\d.]+$/.test(lh)) pp.setAttributeNS(NS.fo, "fo:line-height", `${Math.round(parseFloat(lh) * 100)}%`);
        else if (/^[\d.]+px$/.test(lh)) pp.setAttributeNS(NS.fo, "fo:line-height", pxToCm(parseFloat(lh)));
        if (c["background-color"]) pp.setAttributeNS(NS.fo, "fo:background-color", c["background-color"]);
        for (const { side, b } of pBorders) pp.setAttributeNS(NS.fo, `fo:border-${side}`, `${pxToCm(b!.px)} ${b!.style} #${b!.hex.toLowerCase()}`);
        // Tab stops as part of the style: re-derive style:tab-stops from the css JSON.
        for (const ch of Array.from(pp.children)) if (ch.tagName === "style:tab-stops") pp.removeChild(ch);
        let styleStops: { pos: number; val?: string; leader?: string }[] | undefined;
        try { const j = JSON.parse(c["--rdoc-tabstops"] ?? "[]"); if (Array.isArray(j) && j.length) styleStops = j; } catch { /* skip */ }
        const tsEl = buildOdtTabStops(doc, styleStops);
        if (tsEl) pp.appendChild(tsEl);
        if (!pp.attributes.length && !pp.children.length) st.removeChild(pp);
      }
    }
    {
      let tp = directChild(st, "style:text-properties");
      if (!tp) { tp = doc.createElementNS(NS.style, "style:text-properties"); st.appendChild(tp); }
      for (const attr of RUN_FO) tp.removeAttributeNS(NS.fo, attr);
      for (const attr of RUN_STYLE) tp.removeAttributeNS(NS.style, attr);
      if (/bold|[6-9]00/.test(c["font-weight"] ?? "")) tp.setAttributeNS(NS.fo, "fo:font-weight", "bold");
      if (c["font-style"] === "italic") tp.setAttributeNS(NS.fo, "fo:font-style", "italic");
      if (/underline/.test(c["text-decoration"] ?? "")) {
        tp.setAttributeNS(NS.style, "style:text-underline-style", "solid");
        tp.setAttributeNS(NS.style, "style:text-underline-width", "auto");
        tp.setAttributeNS(NS.style, "style:text-underline-color", "font-color");
      }
      if (/line-through/.test(c["text-decoration"] ?? "")) {
        tp.setAttributeNS(NS.style, "style:text-line-through-style", "solid");
        tp.setAttributeNS(NS.style, "style:text-line-through-type", "single");
      }
      if (c["color"]) tp.setAttributeNS(NS.fo, "fo:color", c["color"]);
      if (c["font-size"]) tp.setAttributeNS(NS.fo, "fo:font-size", c["font-size"]);
      if (s.kind === "character" && c["background-color"]) tp.setAttributeNS(NS.fo, "fo:background-color", c["background-color"]);
      const font = (c["font-family"] ?? "").replace(/['"]/g, "").split(",")[0]?.trim();
      if (font) {
        tp.setAttributeNS(NS.fo, "fo:font-family", font);
        tp.setAttributeNS(NS.style, "style:font-name", font);
      }
      if (!tp.attributes.length) st.removeChild(tp);
    }
    if (!prev) officeStyles.appendChild(st);
  }
  files[key] = strToU8(serializeXml(doc));
}

type OdtOpts = { done?: Map<string, boolean>; parts?: { path: string; html: string }[]; page?: PageGeometry; newStyles?: NewStyle[]; notes?: Note[]; edited?: { id: string; text: string }[] };

// Rebuild the .odt part map (content.xml rewritten, styles/manifest patched, every other
// entry kept byte-for-byte) and return it zip-ready with the mimetype stored first. The
// caller compresses it sync or on a worker; htmlToOdt and htmlToOdtAsync share this.
function buildOdtFiles(html: string, original: Uint8Array, opts?: OdtOpts): Record<string, Uint8Array | [Uint8Array, { level: 0 }]> {
  const files = unzipSync(original);
  const content = files["content.xml"];
  if (!content) throw new Error("not an .odt: content.xml missing");
  const doc = new DOMParser().parseFromString(strFromU8(content), "application/xml");
  const body = doc.getElementsByTagName("office:text")[0];
  if (!body) throw new Error("not an .odt: office:text missing");

  const forms = Array.from(body.children).find((c) => c.tagName === "office:forms") ?? null;
  const styleUses = graphicStyleUses(body);
  while (body.firstChild) body.removeChild(body.firstChild);
  const htmlDoc = new DOMParser().parseFromString(html || "<p><br></p>", "text/html");
  // Frames the editor carries count too (a pasted copy shares its original's style).
  const carried = new Map<string, number>();
  for (const el of Array.from(htmlDoc.querySelectorAll("[data-odt-xml]"))) {
    for (const m of (el.getAttribute("data-odt-xml") ?? "").matchAll(/draw:style-name="([^"]*)"/g)) carried.set(m[1]!, (carried.get(m[1]!) ?? 0) + 1);
  }
  for (const [k, n] of carried) styleUses.set(k, Math.max(styleUses.get(k) ?? 0, n));
  // Frames showing each embedded object: the body's as the editor holds them, plus header/footer ones.
  const objRefs = new Map<string, number>();
  const countObj = (dir: string | undefined) => { if (dir) objRefs.set(dir, (objRefs.get(dir) ?? 0) + 1); };
  for (const el of Array.from(htmlDoc.querySelectorAll("[data-odt-xml]"))) countObj(objectDirOf(el.getAttribute("data-odt-xml")));
  for (const m of (files["styles.xml"] ? strFromU8(files["styles.xml"]) : "").matchAll(/<draw:object\b[^>]*?\sxlink:href="([^"]*)"/g)) countObj(objectDir(m[1]!.replace(/&amp;/g, "&")));
  // Gather comment metadata + which ids wrap a range, before serializing.
  const refMeta = new Map<string, RefMeta>();
  for (const ref of Array.from(htmlDoc.querySelectorAll(".docx-comment-ref"))) {
    const id = ref.getAttribute("data-comment-id") ?? "";
    if (!id) continue;
    refMeta.set(id, {
      author: ref.getAttribute("data-comment-author") ?? "",
      date: ref.getAttribute("data-comment-date") ?? "",
      text: ref.getAttribute("data-comment-text") ?? "",
      resolved: ref.getAttribute("data-comment-resolved") === "1",
      paraId: ref.getAttribute("data-comment-paraid") ?? id,
      annot: ref.getAttribute("data-odt-annot") ?? undefined,
      orig: ref.getAttribute("data-comment-text") ?? "",
    });
  }
  const rangedIds = new Set(
    Array.from(htmlDoc.querySelectorAll(".docx-comment[data-comment-id]")).map((s) => s.getAttribute("data-comment-id") ?? ""),
  );
  // Body text edited in the comments panel overrides the gathered metadata.
  for (const e of opts?.edited ?? []) {
    const m = refMeta.get(e.id);
    if (m) m.text = e.text;
  }
  const ctx: OdfCtx = { doc, auto: ensureAutoStyles(doc), created: new Map(), files, pics: [], objs: [], objRefs, refMeta, rangedIds, done: opts?.done ?? new Map(), changes: [], notesById: new Map((opts?.notes ?? []).map((n) => [n.id, n])), forms, styleUses };
  for (const node of Array.from(htmlDoc.body.childNodes)) {
    const block = htmlBlockToOdf(node, ctx);
    if (block) body.appendChild(block);
  }
  seatHoisted(ctx);
  nestWraps(body);
  applyPageBreaks(body, ctx);
  if (!body.firstChild) body.appendChild(doc.createElementNS(NS.text, "text:p"));
  const tc = buildTrackedChanges(ctx); // tracked-changes region goes first in office:text
  if (tc) body.insertBefore(tc, body.firstChild);
  // The form controls, as read and as filled in, before everything else.
  for (const old of Array.from(body.children)) if (old.tagName === "office:forms") old.remove();
  if (ctx.forms) body.insertBefore(ctx.forms, body.firstChild);
  ensureArrowMarker(files, ctx.auto); // new lines' arrowheads -> styles.xml
  ensureDashes(files, ctx.auto); // the shape options' dashes -> styles.xml
  ensureFrameStyle(files, ctx.auto); // new text boxes' parent style -> styles.xml
  addManifestEntries(files, ctx.pics); // register any images embedded above
  addObjectManifestEntries(files, ctx.objs); // register any formula objects embedded above
  ctx.dropped ??= [];
  if (opts?.parts) applyHeaderFooter(files, opts.parts, ctx.dropped); // header/footer -> styles.xml
  reconcileSectionBands(files, htmlDoc); // drop a relinked section master's header/footer
  if (opts?.page) applyPageMargins(files, opts.page); // margins -> styles.xml page-layout
  applySectionMasters(files, htmlDoc, opts?.page); // per-section page setup -> styles.xml master pages
  if (opts?.newStyles?.length) addOdtStyles(files, opts.newStyles); // authored styles -> styles.xml

  const out = serializeXml(doc);
  if (ctx.dropped.length) dropUnused(files, ctx.dropped, [out, files["styles.xml"] ? strFromU8(files["styles.xml"]) : ""]);
  // Re-zip. ODF requires the "mimetype" entry first and stored (uncompressed).
  const repacked: Record<string, Uint8Array | [Uint8Array, { level: 0 }]> = {};
  if (files["mimetype"]) repacked["mimetype"] = [files["mimetype"], { level: 0 }];
  for (const [name, data] of Object.entries(files)) {
    if (name === "mimetype") continue;
    repacked[name] = name === "content.xml" ? strToU8(out) : data;
  }
  return repacked;
}

/** How many elements use each graphic style (draw:style-name) under `root`. */
function graphicStyleUses(root: Element): Map<string, number> {
  const uses = new Map<string, number>();
  for (const e of Array.from(root.getElementsByTagName("*"))) {
    const n = e.getAttribute("draw:style-name");
    if (n) uses.set(n, (uses.get(n) ?? 0) + 1);
  }
  return uses;
}

/** Seat block text box frames in the paragraph after them; one on the page stays in the body. */
function seatHoisted(ctx: OdfCtx): void {
  const isPara = (e: Element | null) => !!e && e.namespaceURI === NS.text && (e.localName === "p" || e.localName === "h");
  for (const frame of (ctx.hoisted ?? []).slice().reverse()) {
    const parent = frame.parentElement;
    if (!parent || isPara(parent)) continue;
    if (frame.getAttribute("text:anchor-type") === "page" && parent.localName === "text" && parent.namespaceURI === NS.office) continue;
    let next = frame.nextElementSibling;
    while (next && !isPara(next) && next.namespaceURI === NS.draw && next.localName === "frame") next = next.nextElementSibling;
    let prev = frame.previousElementSibling;
    while (prev && !isPara(prev) && prev.namespaceURI === NS.draw && prev.localName === "frame") prev = prev.previousElementSibling;
    if (isPara(next)) next!.insertBefore(frame, next!.firstChild);
    else if (isPara(prev)) prev!.appendChild(frame);
    else {
      const p = ctx.doc.createElementNS(NS.text, "text:p");
      parent.insertBefore(p, frame);
      p.appendChild(frame);
    }
  }
  ctx.hoisted = [];
}

/** Lines drawn in the editor end with LibreOffice's "Arrow" marker: define it in styles.xml
 *  when a style uses it and the document has none. */
function ensureArrowMarker(files: Record<string, Uint8Array>, auto: Element): void {
  const used = Array.from(auto.getElementsByTagName("style:graphic-properties")).some((p) => p.getAttribute("draw:marker-end") === ARROW_MARKER.name || p.getAttribute("draw:marker-start") === ARROW_MARKER.name);
  if (!used || !files["styles.xml"]) return;
  const doc = new DOMParser().parseFromString(strFromU8(files["styles.xml"]), "application/xml");
  if (Array.from(doc.getElementsByTagName("draw:marker")).some((m) => m.getAttribute("draw:name") === ARROW_MARKER.name)) return;
  const styles = doc.getElementsByTagName("office:styles")[0];
  if (!styles) return;
  for (const [pre, uri] of [["draw", NS.draw], ["svg", NS.svg]] as const) {
    if (!doc.documentElement.hasAttribute(`xmlns:${pre}`)) doc.documentElement.setAttributeNS("http://www.w3.org/2000/xmlns/", `xmlns:${pre}`, uri);
  }
  const m = doc.createElementNS(NS.draw, "draw:marker");
  m.setAttributeNS(NS.draw, "draw:name", ARROW_MARKER.name);
  m.setAttributeNS(NS.svg, "svg:viewBox", ARROW_MARKER.vb);
  m.setAttributeNS(NS.svg, "svg:d", ARROW_MARKER.d);
  styles.insertBefore(m, styles.firstChild);
  files["styles.xml"] = strToU8(serializeXml(doc));
}

/** The dash styles the shape options set (draw:stroke-dash), defined in styles.xml when used. */
function ensureDashes(files: Record<string, Uint8Array>, auto: Element): void {
  const used = new Set(Array.from(auto.getElementsByTagName("style:graphic-properties")).map((p) => p.getAttribute("draw:stroke-dash")));
  const want = Object.values(DASHES).filter((d) => used.has(d.name));
  if (!want.length || !files["styles.xml"]) return;
  const doc = new DOMParser().parseFromString(strFromU8(files["styles.xml"]), "application/xml");
  const styles = doc.getElementsByTagName("office:styles")[0];
  if (!styles) return;
  if (!doc.documentElement.hasAttribute("xmlns:draw")) doc.documentElement.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:draw", NS.draw);
  const have = new Set(Array.from(doc.getElementsByTagName("draw:stroke-dash")).map((d) => d.getAttribute("draw:name")));
  for (const d of want) {
    if (have.has(d.name)) continue;
    const el = doc.createElementNS(NS.draw, "draw:stroke-dash");
    el.setAttributeNS(NS.draw, "draw:name", d.name);
    for (const [k, v] of Object.entries(d.attrs)) el.setAttributeNS(NS.draw, k, v);
    styles.insertBefore(el, styles.firstChild);
  }
  files["styles.xml"] = strToU8(serializeXml(doc));
}

/** The named "Frame" graphic style new text boxes derive from, added when missing. */
function ensureFrameStyle(files: Record<string, Uint8Array>, auto: Element): void {
  const used = Array.from(auto.getElementsByTagName("style:style")).some((st) => st.getAttribute("style:parent-style-name") === FRAME_STYLE && st.getAttribute("style:family") === "graphic");
  if (!used || !files["styles.xml"]) return;
  const doc = new DOMParser().parseFromString(strFromU8(files["styles.xml"]), "application/xml");
  const root = doc.documentElement;
  if (!root || root.getElementsByTagName("parsererror").length) return;
  let styles = doc.getElementsByTagName("office:styles")[0];
  if (styles && Array.from(styles.getElementsByTagName("style:style")).some((st) => st.getAttribute("style:name") === FRAME_STYLE && st.getAttribute("style:family") === "graphic")) return;
  if (!styles) {
    // office:styles comes after font face declarations and before the automatic styles.
    styles = doc.createElementNS(NS.office, "office:styles");
    const after = Array.from(root.children).find((c) => c.tagName !== "office:font-face-decls");
    root.insertBefore(styles, after ?? null);
  }
  const st = doc.createElementNS(NS.style, "style:style");
  st.setAttributeNS(NS.style, "style:name", FRAME_STYLE);
  st.setAttributeNS(NS.style, "style:family", "graphic");
  const gp = doc.createElementNS(NS.style, "style:graphic-properties");
  gp.setAttributeNS(NS.text, "text:anchor-type", "paragraph");
  gp.setAttributeNS(NS.style, "style:wrap", "parallel");
  gp.setAttributeNS(NS.style, "style:vertical-pos", "top");
  gp.setAttributeNS(NS.style, "style:vertical-rel", "paragraph-content");
  gp.setAttributeNS(NS.style, "style:horizontal-pos", "center");
  gp.setAttributeNS(NS.style, "style:horizontal-rel", "paragraph-content");
  st.appendChild(gp);
  styles.appendChild(st);
  files["styles.xml"] = strToU8(serializeXml(doc));
}

export function htmlToOdt(html: string, original: Uint8Array, opts?: OdtOpts): Uint8Array {
  return zipSync(buildOdtFiles(html, original, opts) as Record<string, Uint8Array>);
}

// Same output as htmlToOdt, but the zip runs off the main thread (used by getBytes on save).
export function htmlToOdtAsync(html: string, original: Uint8Array, opts?: OdtOpts): Promise<Uint8Array> {
  return zipAsync(buildOdtFiles(html, original, opts) as AsyncZippable);
}

