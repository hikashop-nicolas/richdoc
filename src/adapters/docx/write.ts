// docx WRITE: rebuild a .docx archive from edited HTML, preserving every untouched part.
// Pure HTML -> XML (body, header/footer, comments, reactions, replies, page margins); the
// read half lives in ./read.
import { parseCrop, parsePictureBorder, uncroppedUrl } from "../../core/picture-look";
import { tocEdited, tocInstr, tocOptions } from "../../core/toc";
import { galleryPreset, setAvLst, shapeAdjust } from "./shape-hooks";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { zipAsync } from "../../core/zip";
import { serializeXml } from "../../core/xml-ns";
import { isStyledTree, treeLevels, type LevelSpec, type LvlFmt } from "../../core/liststyle";
import { toHex6, fontSizeToHalfPt, firstFontFamily, imageLayoutFromEl, blockBorders, parseCssBorder } from "../../core/util";
import type { DocDefaultsEdit, ImageLayout, NewStyle, Note, PageBorder, PageGeometry } from "../../core/types";
import { readDocDefaults, readThemeFonts, rFontsLatin } from "./fonts";
import type { ThemeFonts } from "./fonts";
import { W, R, PKG, REL_HYPERLINK, NS_DECLS, FMT0, HL_BY_HEX, JC_BY_ALIGN, MAX_TABLE_DEPTH, LIST_PAD_PX, cutDeepTables } from "./shared";
import type { Fmt } from "./shared";
import { EMU_PER_PX, makeContainer, vmlLayoutKey, wrapElement, writeVmlLayout } from "./image-layout";
import { mathmlToOmml } from "./omml";
import { blocksFromBody } from "./shapes";
import { BOX_OFF, BOX_ON, EMPTY_TEXT, fieldOf, textOf } from "../../core/feature/form-fields";
import { updateWorkbook } from "./chart-data";
import { CHART_CT } from "./chart-spec";
import { ensureTheme } from "./default-theme";
import { BUILTIN_STYLES, builtinStyleXml } from "./builtin-styles";

// ---------------------------------------------------------------------------
// HTML -> .docx
// ---------------------------------------------------------------------------

interface DocxCtx {
  doc: Document;
  rels: Document | null;
  relsAdded: boolean;
  nextRid: number;
  nextRevId: number; // next w:ins/w:del revision id
  listIds: { bullet: string; ordered: string } | null; // resolved/created list numbering ids (lazy)
  orderedBaseUsed?: boolean; // the base ordered numId has been claimed by the first plain list
  files: Record<string, Uint8Array>; // the archive, so new media/content-types can be added
  sectionBandHtml?: Map<string, string>; // section header/footer key -> HTML, for minting new parts
  headingIds?: Map<number, string>; // heading level -> the package's style id for it (lazy)
}

/** The style id for heading level n: HeadingN, else the style named "heading n" (a localised
    Word file's Berschrift1, Titre1, ...), else HeadingN anyway. */
function headingStyleId(ctx: DocxCtx, n: number): string {
  if (!ctx.headingIds) {
    ctx.headingIds = new Map();
    const xml = ctx.files["word/styles.xml"];
    const doc = xml ? new DOMParser().parseFromString(strFromU8(xml), "application/xml") : null;
    const ids = new Set<string>();
    for (const st of Array.from(doc?.getElementsByTagName("w:style") ?? [])) {
      const id = st.getAttribute("w:styleId") ?? "";
      ids.add(id);
      const m = /^heading\s*([1-9])$/i.exec(Array.from(st.children).find((c) => c.tagName === "w:name")?.getAttribute("w:val") ?? "");
      if (m && id && !ctx.headingIds.has(Number(m[1]))) ctx.headingIds.set(Number(m[1]), id);
    }
    for (let l = 1; l <= 9; l++) if (ids.has(`Heading${l}`)) ctx.headingIds.set(l, `Heading${l}`);
  }
  return ctx.headingIds.get(n) ?? `Heading${n}`;
}

function addHyperlinkRel(ctx: DocxCtx, target: string): string | null {
  if (!ctx.rels) return null;
  // Reuse an existing relationship for the same target. The reader turns w:hyperlink into
  // a plain anchor, so minting unconditionally added a duplicate rel on every save and a
  // document saved N times ended up carrying N identical relationships. Word writes one
  // relationship shared by every link to the same target, which is what this matches.
  for (const rel of Array.from(ctx.rels.documentElement.children)) {
    if (
      rel.getAttribute("Type") === REL_HYPERLINK &&
      rel.getAttribute("Target") === target &&
      rel.getAttribute("TargetMode") === "External"
    ) {
      const existing = rel.getAttribute("Id");
      if (existing) return existing;
    }
  }
  const id = `rId${ctx.nextRid++}`;
  const rel = ctx.rels.createElementNS(PKG, "Relationship");
  rel.setAttribute("Id", id);
  rel.setAttribute("Type", REL_HYPERLINK);
  rel.setAttribute("Target", target);
  rel.setAttribute("TargetMode", "External");
  ctx.rels.documentElement.appendChild(rel);
  ctx.relsAdded = true;
  return id;
}

const DATA_URL_EXT: Record<string, string> = {
  "image/png": "png", "image/jpeg": "jpg", "image/gif": "gif", "image/bmp": "bmp", "image/webp": "webp",
};
const A_NS = NS_DECLS["xmlns:a"]!;
const WP_NS = NS_DECLS["xmlns:wp"]!;
const PIC_NS = NS_DECLS["xmlns:pic"]!;

/** Ensure [Content_Types].xml declares a default for the extension. */
function ensureContentType(files: Record<string, Uint8Array>, ext: string, mime: string): void {
  const key = "[Content_Types].xml";
  const xml = files[key];
  if (!xml) return;
  const doc = new DOMParser().parseFromString(strFromU8(xml), "application/xml");
  const has = Array.from(doc.getElementsByTagName("Default")).some((d) => (d.getAttribute("Extension") ?? "").toLowerCase() === ext);
  if (has) return;
  const def = doc.createElementNS(doc.documentElement!.namespaceURI, "Default");
  def.setAttribute("Extension", ext);
  def.setAttribute("ContentType", mime);
  doc.documentElement!.insertBefore(def, doc.documentElement!.firstChild);
  files[key] = strToU8(serializeXml(doc));
}

const relById = (ctx: DocxCtx, id: string): Element | undefined =>
  ctx.rels ? Array.from(ctx.rels.getElementsByTagName("Relationship")).find((r) => r.getAttribute("Id") === id) : undefined;

/** A data: URL picture as a new media part and its relationship; returns the relationship id. */
function addImageMedia(ctx: DocxCtx, src: string): string | null {
  if (!ctx.rels) return null;
  const m = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(src);
  if (!m) return null;
  const mime = m[1]!;
  const ext = DATA_URL_EXT[mime];
  if (!ext || !m[2]) return null;
  let bin: string;
  try {
    bin = atob(m[3]!);
  } catch {
    return null;
  }
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  // unique media name
  let n = 1;
  while (ctx.files[`word/media/omni-image${n}.${ext}`]) n++;
  const name = `media/omni-image${n}.${ext}`;
  ctx.files[`word/${name}`] = bytes;
  ensureContentType(ctx.files, ext, mime);
  const rid = `rId${ctx.nextRid++}`;
  const rel = ctx.rels.createElementNS(PKG, "Relationship");
  rel.setAttribute("Id", rid);
  rel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
  rel.setAttribute("Target", name);
  ctx.rels.documentElement.appendChild(rel);
  ctx.relsAdded = true;
  return rid;
}

/** Embed a data: URL image as a new media part + relationship; return a w:drawing run.
 *  `layout` null = inline; otherwise the run is anchored (floating) with the given wrap. */
function buildImageDrawing(ctx: DocxCtx, src: string, widthPx: number, heightPx: number, layout: ImageLayout | null, alt: string): Element | null {
  const rid = addImageMedia(ctx, src);
  if (!rid) return null;
  const name = relById(ctx, rid)?.getAttribute("Target") ?? "image";
  const cx = Math.max(1, Math.round((widthPx || 200) * EMU_PER_PX));
  const cy = Math.max(1, Math.round((heightPx || 200) * EMU_PER_PX));
  const ce = (ns: string, name: string) => ctx.doc.createElementNS(ns, name);
  const docPr = ce(WP_NS, "wp:docPr");
  docPr.setAttribute("id", String(ctx.nextRid));
  docPr.setAttribute("name", `Image ${ctx.nextRid}`);
  if (alt) docPr.setAttribute("descr", alt);
  const graphic = ce(A_NS, "a:graphic");
  const gData = ce(A_NS, "a:graphicData");
  gData.setAttribute("uri", PIC_NS);
  const pic = ce(PIC_NS, "pic:pic");
  const nvPicPr = ce(PIC_NS, "pic:nvPicPr");
  const cNvPr = ce(PIC_NS, "pic:cNvPr");
  cNvPr.setAttribute("id", "0");
  cNvPr.setAttribute("name", name);
  nvPicPr.append(cNvPr, ce(PIC_NS, "pic:cNvPicPr"));
  const blipFill = ce(PIC_NS, "pic:blipFill");
  const blip = ce(A_NS, "a:blip");
  blip.setAttributeNS(R, "r:embed", rid);
  const stretch = ce(A_NS, "a:stretch");
  stretch.appendChild(ce(A_NS, "a:fillRect"));
  blipFill.append(blip, stretch);
  const spPr = ce(PIC_NS, "pic:spPr");
  const xfrm = ce(A_NS, "a:xfrm");
  const off = ce(A_NS, "a:off");
  off.setAttribute("x", "0");
  off.setAttribute("y", "0");
  const ext2 = ce(A_NS, "a:ext");
  ext2.setAttribute("cx", String(cx));
  ext2.setAttribute("cy", String(cy));
  xfrm.append(off, ext2);
  const geom = ce(A_NS, "a:prstGeom");
  geom.setAttribute("prst", "rect");
  geom.appendChild(ce(A_NS, "a:avLst"));
  spPr.append(xfrm, geom);
  pic.append(nvPicPr, blipFill, spPr);
  gData.appendChild(pic);
  graphic.appendChild(gData);
  const r = ce(W, "w:r");
  const drawing = ce(W, "w:drawing");
  drawing.appendChild(makeContainer(ctx.doc, graphic, docPr, cx, cy, layout));
  r.appendChild(drawing);
  return r;
}

/** A VML picture or embedded object resized in the editor: its v:shape's width and height in pt. */
function resizeVml(run: Element, img: HTMLElement): void {
  const w = Number(img.getAttribute("width")) || 0, h = Number(img.getAttribute("height")) || 0;
  if (!w || !h || `${w},${h}` === img.getAttribute("data-rdoc-size")) return;
  const shape = run.getElementsByTagName("v:shape")[0];
  if (!shape) return;
  const pt = (px: number) => `${Math.round(px * 0.75 * 100) / 100}pt`;
  const rest = (shape.getAttribute("style") ?? "").split(";").map((d) => d.trim()).filter((d) => d && !/^(width|height)\s*:/i.test(d));
  shape.setAttribute("style", [`width:${pt(w)}`, `height:${pt(h)}`, ...rest].join(";"));
}

/** A new external image relationship to a linked picture's file; returns its id. */
function addLinkRel(ctx: DocxCtx, target: string): string {
  const rid = `rId${ctx.nextRid++}`;
  const rel = ctx.rels!.createElementNS(PKG, "Relationship");
  rel.setAttribute("Id", rid);
  rel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
  rel.setAttribute("Target", target);
  rel.setAttribute("TargetMode", "External");
  ctx.rels!.documentElement.appendChild(rel);
  ctx.relsAdded = true;
  return rid;
}

/** A VML picture's link as the editor left it: its o:href or external r:id retargeted, or embedded. */
function relinkVml(ctx: DocxCtx, run: Element, img: HTMLElement): void {
  const data = run.getElementsByTagName("v:imagedata")[0];
  if (!data || !ctx.rels) return;
  const href = data.getAttribute("o:href"), rid = data.getAttribute("r:id");
  const rel = rid ? relById(ctx, rid) : undefined;
  const external = rel?.getAttribute("TargetMode") === "External";
  if (href === null && !external) return;
  const link = img.getAttribute("data-rdoc-link");
  if (link !== null) {
    if (link === (href ?? rel!.getAttribute("Target"))) return;
    if (href !== null) data.setAttributeNS(NS_DECLS["xmlns:o"]!, "o:href", link);
    else data.setAttributeNS(R, "r:id", addLinkRel(ctx, link));
    return;
  }
  // Embedded: the copy stored beside the link, else the picture shown.
  if (external || !rid) {
    const nid = img.hasAttribute("data-rdoc-nodata") ? null : addImageMedia(ctx, uncroppedUrl(img.getAttribute("src") ?? ""));
    if (!nid) return; // nothing to embed: the link stays
    data.setAttributeNS(R, "r:id", nid);
  }
  data.removeAttribute("o:href");
}

/** An embedded object's v:shape positioned again when its wrap or place changed from what was read. */
function layoutVml(run: Element, img: HTMLElement): void {
  const read = img.getAttribute("data-rdoc-vmllay");
  const shape = run.getElementsByTagName("v:shape")[0];
  if (read === null || !shape) return;
  const layout = imageLayoutFromEl(img);
  if (vmlLayoutKey(layout) !== read) writeVmlLayout(shape, layout);
}

/** A linked picture's link as the editor left it: a new target (relinked), or none (embedded). */
function relinkBlip(ctx: DocxCtx, graphic: Element, img: HTMLElement): void {
  const blip = graphic.getElementsByTagName("a:blip")[0];
  const had = blip?.getAttribute("r:link");
  if (!blip || !had || !ctx.rels) return;
  const link = img.getAttribute("data-rdoc-link");
  if (link !== null) {
    if (relById(ctx, had)?.getAttribute("Target") === link) return;
    blip.setAttributeNS(R, "r:link", addLinkRel(ctx, link));
    return;
  }
  // Embedded: the copy the file stored beside the link, else the picture shown.
  const emb = blip.getAttribute("r:embed");
  const stored = emb ? relById(ctx, emb) : undefined;
  if (!stored || stored.getAttribute("TargetMode") === "External") {
    const rid = addImageMedia(ctx, uncroppedUrl(img.getAttribute("src") ?? ""));
    if (!rid) return; // nothing to embed: the link stays
    blip.setAttributeNS(R, "r:embed", rid);
  }
  blip.removeAttribute("r:link");
}

/** Serialize an edited <img> back to a run. A preserved image (data-docx-xml carrying its
 *  original drawing) is rebuilt around its own a:graphic so the blip relationship survives,
 *  picking up the editor's current size + wrap; a brand-new image embeds fresh media. Returns
 *  null when there is nothing to emit (caller falls back to verbatim passthrough). */
function buildImageRun(ctx: DocxCtx, img: HTMLElement): Element | null {
  const layout = imageLayoutFromEl(img);
  const w = Number(img.getAttribute("width")) || (img as HTMLImageElement).naturalWidth || 0;
  const h = Number(img.getAttribute("height")) || (img as HTMLImageElement).naturalHeight || 0;
  const alt = img.getAttribute("alt") || "";
  const stash = img.getAttribute("data-docx-xml");
  if (stash) {
    const run = importPassthrough(ctx, stash);
    const drawing = run?.getElementsByTagName("w:drawing")[0];
    const graphic = drawing?.getElementsByTagName("a:graphic")[0];
    // Only DrawingML images are rebuilt; VML (w:pict) / OLE keep their original markup.
    if (run && drawing && graphic) {
      let docPr = drawing.getElementsByTagName("wp:docPr")[0];
      if (!docPr) {
        docPr = ctx.doc.createElementNS(WP_NS, "wp:docPr");
        docPr.setAttribute("id", String(ctx.nextRid++));
        docPr.setAttribute("name", "Image");
      }
      if (alt) docPr.setAttribute("descr", alt); else docPr.removeAttribute("descr");
      const old = drawing.getElementsByTagName("wp:extent")[0];
      const cx = w ? Math.max(1, Math.round(w * EMU_PER_PX)) : Number(old?.getAttribute("cx")) || 1;
      const cy = h ? Math.max(1, Math.round(h * EMU_PER_PX)) : Number(old?.getAttribute("cy")) || 1;
      const container = drawing.firstElementChild; // wp:inline or wp:anchor
      drawing.replaceChild(makeContainer(ctx.doc, graphic, docPr, cx, cy, layout), container!);
      relinkBlip(ctx, graphic, img);
      applyPicLook(ctx, graphic, img);
      applyPicCrop(ctx, graphic, img);
      return run;
    }
    if (run) { resizeVml(run, img); layoutVml(run, img); relinkVml(ctx, run, img); }
    return run; // non-DrawingML (VML, an embedded object): as read, sized, placed and relinked again
  }
  const src = uncroppedUrl(img.getAttribute("src") ?? "");
  const run = src.startsWith("data:") ? buildImageDrawing(ctx, src, w, h, layout, alt) : null;
  if (run) { applyPicLook(ctx, run, img); applyPicCrop(ctx, run, img); }
  return run;
}

/** The crop set in the editor as the picture's a:srcRect (thousandths of a percent per side);
    a picture the editor never cropped keeps the file's. */
function applyPicCrop(ctx: DocxCtx, root: Element, img: HTMLElement): void {
  const v = img.getAttribute("data-rdoc-crop");
  const fill = root.getElementsByTagName("pic:blipFill")[0];
  if (v === null || !fill) return;
  for (const c of Array.from(fill.children)) if (c.localName === "srcRect") fill.removeChild(c);
  const crop = parseCrop(v);
  if (!crop || crop.every((n) => !Math.round(n * 1000))) return;
  const rect = ctx.doc.createElementNS(A_NS, "a:srcRect");
  (["l", "t", "r", "b"] as const).forEach((k, i) => { const n = Math.round(crop[i]! * 1000); if (n) rect.setAttribute(k, String(n)); });
  // a:srcRect sits after the a:blip, before a:tile or a:stretch.
  const blip = Array.from(fill.children).find((c) => c.localName === "blip");
  fill.insertBefore(rect, blip ? blip.nextSibling : fill.firstChild);
}

/** The rotation, flip and line set in the editor, on the picture's pic:spPr; values the editor
    never set (no attribute) stay as the file had them. */
function applyPicLook(ctx: DocxCtx, root: Element, img: HTMLElement): void {
  const spPr = root.getElementsByTagName("pic:spPr")[0];
  if (!spPr) return;
  const rot = img.getAttribute("data-rdoc-rot"), flip = img.getAttribute("data-rdoc-flip"), border = img.getAttribute("data-rdoc-border");
  if (rot !== null || flip !== null) {
    let xfrm = Array.from(spPr.children).find((c) => c.localName === "xfrm");
    if (!xfrm) { xfrm = ctx.doc.createElementNS(A_NS, "a:xfrm"); spPr.insertBefore(xfrm, spPr.firstChild); }
    if (rot !== null) {
      const r = Math.round((((Number(rot) || 0) % 360) + 360) % 360 * 60000);
      if (r) xfrm.setAttribute("rot", String(r)); else xfrm.removeAttribute("rot");
    }
    if (flip !== null) {
      if (flip.includes("h")) xfrm.setAttribute("flipH", "1"); else xfrm.removeAttribute("flipH");
      if (flip.includes("v")) xfrm.setAttribute("flipV", "1"); else xfrm.removeAttribute("flipV");
    }
  }
  if (border !== null) {
    for (const c of Array.from(spPr.children)) if (c.localName === "ln") spPr.removeChild(c);
    const b = parsePictureBorder(border);
    if (b) {
      const ln = ctx.doc.createElementNS(A_NS, "a:ln");
      ln.setAttribute("w", String(Math.round(b.pt * 12700)));
      const fill = ctx.doc.createElementNS(A_NS, "a:solidFill");
      const clr = ctx.doc.createElementNS(A_NS, "a:srgbClr");
      clr.setAttribute("val", b.color.slice(1).toUpperCase());
      fill.appendChild(clr);
      ln.appendChild(fill);
      // a:ln comes after the geometry and fill, before effects and extensions.
      const next = Array.from(spPr.children).find((c) => ["effectLst", "effectDag", "scene3d", "sp3d", "extLst"].includes(c.localName));
      spPr.insertBefore(ln, next ?? null);
    }
  }
}

/** A caps setting from an element's own style: on, explicitly off, else inherited. */
function capsOf(el: HTMLElement, prop: string, on: string, inherited?: boolean): boolean | undefined {
  const v = el.style.getPropertyValue(prop);
  return v ? v.includes(on) : inherited;
}

const fmtHasProps = (f: Fmt): boolean => !!(f.b || f.i || f.u || f.strike || f.caps !== undefined || f.smallCaps !== undefined || f.vertAlign || f.color || f.highlight || f.shading || f.sizeHalfPt || f.font || f.cStyle || f.dstrike || f.hidden || f.spacingTw);
// Underline flavours the text options popover sets (data-rdoc-u) -> w:u values.
const U_VAL: Record<string, string> = { single: "single", double: "double", dotted: "dotted", dashed: "dash", wavy: "wave", thick: "thick" };
/** CSS letter-spacing -> twips (0 for normal / none). */
const letterSpacingTw = (v: string): number | undefined => {
  if (!v) return undefined;
  const n = parseFloat(v);
  return Number.isFinite(n) ? Math.round(n * (v.endsWith("px") ? 15 : 20)) : 0;
};

/** Append the property elements for a Fmt to a w:rPr, in OOXML schema order. */
function fillRPr(ctx: DocxCtx, rPr: Element, f: Fmt): void {
  const flag = (tag: string) => rPr.appendChild(ctx.doc.createElementNS(W, tag));
  const valEl = (tag: string, val: string) => {
    const el = ctx.doc.createElementNS(W, tag);
    el.setAttributeNS(W, "w:val", val);
    rPr.appendChild(el);
  };
  if (f.cStyle) valEl("w:rStyle", f.cStyle); // first in rPr schema order
  if (f.font) {
    const rf = ctx.doc.createElementNS(W, "w:rFonts");
    rf.setAttributeNS(W, "w:ascii", f.font);
    rf.setAttributeNS(W, "w:hAnsi", f.font);
    rPr.appendChild(rf);
  }
  if (f.b) flag("w:b");
  if (f.i) flag("w:i");
  if (f.caps !== undefined) (f.caps ? flag("w:caps") : valEl("w:caps", "0"));
  if (f.smallCaps !== undefined) (f.smallCaps ? flag("w:smallCaps") : valEl("w:smallCaps", "0"));
  if (f.strike) flag("w:strike");
  if (f.color) valEl("w:color", f.color);
  if (f.sizeHalfPt) {
    valEl("w:sz", String(f.sizeHalfPt));
    valEl("w:szCs", String(f.sizeHalfPt));
  }
  if (f.highlight) valEl("w:highlight", f.highlight);
  if (f.shading) {
    const shd = ctx.doc.createElementNS(W, "w:shd");
    shd.setAttributeNS(W, "w:val", "clear");
    shd.setAttributeNS(W, "w:color", "auto");
    shd.setAttributeNS(W, "w:fill", f.shading);
    rPr.appendChild(shd);
  }
  if (f.u) valEl("w:u", "single");
  if (f.vertAlign) valEl("w:vertAlign", f.vertAlign === "super" ? "superscript" : "subscript");
}

interface RprChange {
  old: Fmt;
  author: string;
  date: string;
}

// OOXML property elements follow a strict schema order; merged (stashed + modeled)
// properties are inserted at their schema position.
const RPR_ORDER = ["w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath", "w:rPrChange"];
const PPR_ORDER = ["w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr", "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange"];
function insertInOrder(parent: Element, el: Element, order: string[]): void {
  const idx = order.indexOf(el.tagName);
  if (idx >= 0) {
    for (const c of Array.from(parent.children)) {
      const ci = order.indexOf(c.tagName);
      if (ci > idx) {
        parent.insertBefore(el, c);
        return;
      }
    }
  }
  parent.appendChild(el);
}

const themeCache = new WeakMap<Record<string, Uint8Array>, ThemeFonts>();
const themeOf = (files: Record<string, Uint8Array>): ThemeFonts => {
  let t = themeCache.get(files);
  if (!t) themeCache.set(files, (t = readThemeFonts(files)));
  return t;
};

/** Build a run's w:rPr: the stashed original properties (minus the modeled ones, which
    the DOM owns) merged with the modeled Fmt, in schema order. Null when empty. */
function buildRPr(ctx: DocxCtx, f: Fmt, change?: RprChange, stashXml?: string | null): Element | null {
  let rPr: Element | null = null;
  let keptU = false;
  if (stashXml) {
    const base = importPassthrough(ctx, stashXml);
    if (base && base.tagName === "w:rPr") {
      for (const c of Array.from(base.children)) {
        const tag = c.tagName;
        if (MODELED_RPR_W.has(tag)) {
          base.removeChild(c);
        } else if (tag === "w:u") {
          // Underline still on: keep the original element so its flavour/colour survive.
          if (f.u && !f.uStyle) keptU = true;
          else base.removeChild(c);
        } else if (tag === "w:rFonts" && f.font) {
          // ascii/hAnsi are re-set from the DOM below; keep eastAsia/cs attrs. A Latin theme
          // reference outranks ascii in Word, so it goes when the user picked another font.
          if (rFontsLatin(c, themeOf(ctx.files)) !== f.font) {
            c.removeAttribute("w:asciiTheme");
            c.removeAttribute("w:hAnsiTheme");
          }
          c.removeAttribute("w:ascii");
          c.removeAttribute("w:hAnsi");
          if (!c.attributes.length) base.removeChild(c);
        }
      }
      if (base.children.length) rPr = base;
    }
  }
  if (!fmtHasProps(f) && !change && !rPr) return null;
  if (!rPr) rPr = ctx.doc.createElementNS(W, "w:rPr");
  const out = rPr;
  const valEl = (tag: string, val: string) => {
    const el = ctx.doc.createElementNS(W, tag);
    el.setAttributeNS(W, "w:val", val);
    insertInOrder(out, el, RPR_ORDER);
  };
  const flag = (tag: string) => insertInOrder(out, ctx.doc.createElementNS(W, tag), RPR_ORDER);
  if (f.cStyle) valEl("w:rStyle", f.cStyle);
  if (f.font) {
    let rf = Array.from(out.children).find((c) => c.tagName === "w:rFonts");
    if (!rf) {
      rf = ctx.doc.createElementNS(W, "w:rFonts");
      insertInOrder(out, rf, RPR_ORDER);
    }
    rf.setAttributeNS(W, "w:ascii", f.font);
    rf.setAttributeNS(W, "w:hAnsi", f.font);
  }
  if (f.b) flag("w:b");
  if (f.i) flag("w:i");
  if (f.caps !== undefined) (f.caps ? flag("w:caps") : valEl("w:caps", "0"));
  if (f.smallCaps !== undefined) (f.smallCaps ? flag("w:smallCaps") : valEl("w:smallCaps", "0"));
  if (f.strike) flag("w:strike");
  if (f.dstrike) flag("w:dstrike");
  if (f.hidden) flag("w:vanish");
  if (f.color) valEl("w:color", f.color);
  if (f.spacingTw) valEl("w:spacing", String(f.spacingTw));
  if (f.sizeHalfPt) {
    valEl("w:sz", String(f.sizeHalfPt));
    valEl("w:szCs", String(f.sizeHalfPt));
  }
  if (f.highlight) valEl("w:highlight", f.highlight);
  if (f.shading) {
    const shd = ctx.doc.createElementNS(W, "w:shd");
    shd.setAttributeNS(W, "w:val", "clear");
    shd.setAttributeNS(W, "w:color", "auto");
    shd.setAttributeNS(W, "w:fill", f.shading);
    insertInOrder(out, shd, RPR_ORDER);
  }
  if (f.u && !keptU) valEl("w:u", U_VAL[f.uStyle ?? ""] ?? "single");
  if (f.vertAlign) valEl("w:vertAlign", f.vertAlign === "super" ? "superscript" : "subscript");
  if (change) {
    // A tracked formatting change: record the previous properties in w:rPrChange.
    const ch = ctx.doc.createElementNS(W, "w:rPrChange");
    ch.setAttributeNS(W, "w:id", String(ctx.nextRevId++));
    ch.setAttributeNS(W, "w:author", change.author || "Author");
    if (change.date) ch.setAttributeNS(W, "w:date", change.date);
    const oldRPr = ctx.doc.createElementNS(W, "w:rPr");
    fillRPr(ctx, oldRPr, change.old);
    ch.appendChild(oldRPr);
    insertInOrder(out, ch, RPR_ORDER);
  }
  return out;
}
// Modeled rPr children (owned by the DOM state and rebuilt on save); w:u and w:rFonts
// get attribute-level treatment in buildRPr instead.
const MODELED_RPR_W = new Set(["w:rStyle", "w:b", "w:i", "w:caps", "w:smallCaps", "w:strike", "w:dstrike", "w:vanish", "w:spacing", "w:vertAlign", "w:color", "w:sz", "w:szCs", "w:highlight", "w:shd", "w:rPrChange"]);

function makeRun(ctx: DocxCtx, text: string, f: Fmt, del = false, change?: RprChange, rprStash?: string | null): Element {
  const r = ctx.doc.createElementNS(W, "w:r");
  const rPr = buildRPr(ctx, f, change, rprStash);
  if (rPr) r.appendChild(rPr);
  // Non-breaking and optional hyphens are run elements of their own, not characters.
  for (const part of text.split(/([\u2011\u00AD])/)) {
    if (!part) continue;
    if (part === "\u2011" || part === "\u00AD") { r.appendChild(ctx.doc.createElementNS(W, part === "\u2011" ? "w:noBreakHyphen" : "w:softHyphen")); continue; }
    const t = ctx.doc.createElementNS(W, del ? "w:delText" : "w:t");
    t.setAttribute("xml:space", "preserve");
    t.textContent = part;
    r.appendChild(t);
  }
  return r;
}

const REV_PARENTS = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo"]);
/** A field holding `result`: a w:fldSimple, or inside a tracked change (where fldSimple is not
    allowed) the complex begin / instruction / separate / result / end runs. */
function appendField(ctx: DocxCtx, parent: Element, instr: string, result: Element): void {
  if (!REV_PARENTS.has(parent.tagName)) {
    const fld = ctx.doc.createElementNS(W, "w:fldSimple");
    fld.setAttributeNS(W, "w:instr", instr);
    fld.appendChild(result);
    parent.appendChild(fld);
    return;
  }
  const del = parent.tagName === "w:del" || parent.tagName === "w:moveFrom";
  const rPr = Array.from(result.children).find((c) => c.tagName === "w:rPr");
  const run = (child: Element): Element => {
    const r = ctx.doc.createElementNS(W, "w:r");
    if (rPr) r.appendChild(rPr.cloneNode(true));
    r.appendChild(child);
    return r;
  };
  const fc = (type: string) => { const e = ctx.doc.createElementNS(W, "w:fldChar"); e.setAttributeNS(W, "w:fldCharType", type); return run(e); };
  const it = ctx.doc.createElementNS(W, del ? "w:delInstrText" : "w:instrText");
  it.setAttribute("xml:space", "preserve");
  it.textContent = instr;
  parent.append(fc("begin"), run(it), fc("separate"), result, fc("end"));
}

/** A run holding a manual page break (w:br w:type="page"). */
function pageBreakRun(ctx: DocxCtx, type = "page"): Element {
  const r = ctx.doc.createElementNS(W, "w:r");
  const br = ctx.doc.createElementNS(W, "w:br");
  br.setAttributeNS(W, "w:type", type);
  r.appendChild(br);
  return r;
}

/** Re-parse a passthrough fragment (stored in data-docx-xml) into the output document. */
// w:tblPr children in schema order, for putting a property in its place.
const TBLPR_ORDER = ["w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual", "w:tblStyleRowBandSize", "w:tblStyleColBandSize", "w:tblW", "w:jc", "w:tblCellSpacing", "w:tblInd", "w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription", "w:tblPrChange"];
/** Replace (or add, in schema order) one child of a w:tblPr. */
function setTblPr(_ctx: DocxCtx, tblPr: Element, el: Element): void {
  for (const old of Array.from(tblPr.children)) if (old.tagName === el.tagName) tblPr.removeChild(old);
  const at = TBLPR_ORDER.indexOf(el.tagName);
  const next = Array.from(tblPr.children).find((c) => TBLPR_ORDER.indexOf(c.tagName) > at);
  tblPr.insertBefore(el, next ?? null);
}

function importPassthrough(ctx: DocxCtx, xml: string): Element | null {
  try {
    const frag = new DOMParser().parseFromString(xml, "application/xml");
    if (frag.getElementsByTagName("parsererror").length || !frag.documentElement) return null;
    return ctx.doc.importNode(frag.documentElement, true) as Element;
  } catch {
    return null;
  }
}

const NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const NS_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const NS_WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const PX_EMU = 9525;
let shapeIds = 0;

/** The shape box's look as set in the editor: size, fill, outline, geometry. */
function shapeLookOf(box: HTMLElement | null) {
  const st = box?.style;
  const w = parseFloat(st?.width ?? ""), h = parseFloat(st?.height ?? "");
  const lineW = parseFloat(st?.borderTopWidth ?? "");
  const lineStyle = st?.borderTopStyle ?? "";
  return {
    w: w > 0 ? Math.round(w * PX_EMU) : undefined,
    h: h > 0 ? Math.round(h * PX_EMU) : undefined,
    fill: toHex6(st?.backgroundColor ?? ""),
    line: lineStyle && lineStyle !== "none" && lineW > 0 ? { w: Math.round(lineW * PX_EMU), hex: toHex6(st?.borderTopColor ?? "") ?? "000000" } : undefined,
    prst: st?.borderRadius === "50%" ? "ellipse" : st?.borderRadius ? "roundRect" : "rect",
  };
}

/** Write a solid fill / outline into a wps:spPr, replacing what was there. */
function setShapePaint(spPr: Element, look: ReturnType<typeof shapeLookOf>): void {
  const doc = spPr.ownerDocument;
  const a = (tag: string) => doc.createElementNS(NS_A, tag);
  const solid = (hex: string) => { const f = a("a:solidFill"); const c = a("a:srgbClr"); c.setAttribute("val", hex); f.appendChild(c); return f; };
  // Line ends, dash and joins survive a recolour; only the line's fill and width are rewritten.
  const oldLn = Array.from(spPr.children).find((c) => c.tagName === "a:ln");
  const keep = oldLn ? Array.from(oldLn.children).filter((c) => !/^a:(noFill|solidFill|gradFill|pattFill)$/.test(c.tagName)) : [];
  for (const c of Array.from(spPr.children)) if (/^a:(noFill|solidFill|gradFill|blipFill|pattFill|grpFill|ln)$/.test(c.tagName)) c.remove();
  // Schema order in spPr: xfrm, geometry, fill, ln, effects...
  const after = Array.from(spPr.children).find((c) => !/^a:(xfrm|prstGeom|custGeom)$/.test(c.tagName)) ?? null;
  spPr.insertBefore(look.fill ? solid(look.fill) : a("a:noFill"), after);
  const ln = a("a:ln");
  if (look.line) { ln.setAttribute("w", String(look.line.w)); ln.appendChild(solid(look.line.hex)); }
  else ln.appendChild(a("a:noFill"));
  for (const c of keep) ln.appendChild(c);
  spPr.insertBefore(ln, after);
}

/** A shape's rotation, fill transparency, dashes, text insets and vertical anchor, from its
 *  box's and text body's CSS, onto its wps:spPr and wps:bodyPr. */
function applyShapeExtras(spPr: Element, bodyPr: Element | undefined, el: HTMLElement): void {
  const box = el.querySelector<HTMLElement>(":scope > .docx-shape-box");
  if (!box) return;
  const doc = spPr.ownerDocument;
  const kidOf = (p: Element | undefined, name: string) => Array.from(p?.children ?? []).find((c) => c.localName === name);
  const deg = Number(/rotate\(\s*(-?[\d.]+)deg/.exec(box.style.transform)?.[1]) || 0;
  const xfrm = kidOf(spPr, "xfrm");
  const rot = Math.round(((deg % 360) + 360) % 360 * 60000);
  if (xfrm) { if (rot) xfrm.setAttribute("rot", String(rot)); else xfrm.removeAttribute("rot"); }
  const clr = kidOf(kidOf(spPr, "solidFill"), "srgbClr");
  const a = /rgba\([^)]*,\s*([\d.]+)\s*\)/.exec(box.style.backgroundColor)?.[1];
  if (clr) {
    for (const c of Array.from(clr.children)) if (c.localName === "alpha") c.remove();
    if (a !== undefined && Number(a) < 1) { const al = doc.createElementNS(NS_A, "a:alpha"); al.setAttribute("val", String(Math.round(Number(a) * 100000))); clr.appendChild(al); }
  }
  const ln = kidOf(spPr, "ln");
  if (ln) {
    for (const c of Array.from(ln.children)) if (c.localName === "prstDash" || c.localName === "custDash") c.remove();
    const st = box.style.borderTopStyle;
    if (st === "dashed" || st === "dotted") {
      const d = doc.createElementNS(NS_A, "a:prstDash");
      d.setAttribute("val", st === "dashed" ? "dash" : "sysDot");
      const after = Array.from(ln.children).find((c) => !/^(noFill|solidFill|gradFill|pattFill)$/.test(c.localName)) ?? null;
      ln.insertBefore(d, after);
    }
  }
  const body = box.querySelector<HTMLElement>(":scope > .docx-shape-body");
  if (bodyPr && body) {
    const pad = [body.style.paddingTop, body.style.paddingRight, body.style.paddingBottom, body.style.paddingLeft].map((v) => parseFloat(v));
    ["tIns", "rIns", "bIns", "lIns"].forEach((k, i) => { if (Number.isFinite(pad[i]!)) bodyPr.setAttribute(k, String(Math.round((pad[i]! * PX_EMU) / 360) * 360)); }); // on a 0.01 mm grid
    const jc = body.style.justifyContent;
    bodyPr.setAttribute("anchor", jc === "center" ? "ctr" : jc === "flex-end" ? "b" : "t");
  }
}

/** Rebuild a w:txbxContent from an edited text box body. */
function fillTxbx(ctx: DocxCtx, txbx: Element, body: Element): void {
  while (txbx.firstChild) txbx.removeChild(txbx.firstChild);
  for (const n of Array.from(blocksFromBody(body).childNodes)) appendBlock(ctx, txbx, n);
  if (!Array.from(txbx.children).some((c) => c.tagName === "w:p" || c.tagName === "w:tbl")) txbx.appendChild(ctx.doc.createElementNS(W, "w:p"));
}

/** The w:r for a shape span: the preserved run, untouched unless edited; or a new shape. */
function shapeRun(ctx: DocxCtx, el: HTMLElement): Element | null {
  const stash = el.getAttribute("data-docx-xml");
  const bodies = Array.from(el.querySelectorAll(".docx-shape-body"));
  if (!stash) return newShapeRun(ctx, el, bodies[0]);
  const run = importPassthrough(ctx, stash);
  const edit = el.getAttribute("data-shape-dirty");
  if (!run || !edit) return run;
  // The DrawingML choice is what Word reads; the VML fallback would go stale, so it is dropped.
  for (const fb of Array.from(run.getElementsByTagNameNS(NS_MC, "Fallback"))) fb.remove();
  if (el.hasAttribute("data-shape-retyped") && /look/.test(edit)) retypeRun(run, el, bodies[0]);
  const txbxs = Array.from(run.getElementsByTagNameNS(W, "txbxContent"));
  bodies.forEach((b, i) => { if (txbxs[i]) fillTxbx(ctx, txbxs[i]!, b); });
  if (/wrap/.test(edit)) relayoutShape(run, el);
  else if (/pos/.test(edit)) {
    // A dragged floating shape: its offsets become wp:posOffset from the same reference (page,
    // column, paragraph ...); an aligned axis turns into an offset.
    const anchor = run.getElementsByTagNameNS(NS_WP, "anchor")[0];
    for (const [tag, px] of [["positionH", shapeOffset(el, "x")], ["positionV", shapeOffset(el, "y")]] as const) {
      const pos = anchor?.getElementsByTagNameNS(NS_WP, tag)[0];
      if (!pos || !Number.isFinite(px)) continue;
      for (const c of Array.from(pos.children)) if (c.localName === "align" || c.localName === "posOffset") c.remove();
      const off = pos.ownerDocument.createElementNS(NS_WP, "wp:posOffset");
      off.textContent = String(Math.round(px * PX_EMU));
      pos.appendChild(off);
    }
  }
  if (/adj/.test(edit)) {
    // Moved handles: the shape's adjust values.
    const sps = Array.from(run.getElementsByTagNameNS(NS_WPS, "wsp"));
    sps.forEach((sp, k) => {
      const adj = sps.length === 1 ? shapeAdjust(el) : shapeAdjust(el, k); // a group's members by number
      const spPr = Array.from(sp.children).find((c) => c.localName === "spPr");
      if (adj && spPr) setAvLst(spPr, adj);
    });
  }
  if (/z/.test(edit)) {
    const z = Number(el.getAttribute("data-shape-z"));
    const anchor = run.getElementsByTagNameNS(NS_WP, "anchor")[0];
    if (anchor && z > 0) anchor.setAttribute("relativeHeight", String(Math.round(z)));
  }
  if (/look/.test(edit)) {
    const look = shapeLookOf(el.querySelector(":scope > .docx-shape-box"));
    const ext = run.getElementsByTagNameNS(NS_WP, "extent")[0];
    if (ext && look.w && look.h) { ext.setAttribute("cx", String(look.w)); ext.setAttribute("cy", String(look.h)); }
    const sps = run.getElementsByTagNameNS(NS_WPS, "wsp");
    if (sps.length === 1) {
      const spPr = Array.from(sps[0]!.children).find((c) => c.localName === "spPr");
      const aExt = spPr?.getElementsByTagNameNS(NS_A, "xfrm")[0]?.getElementsByTagNameNS(NS_A, "ext")[0];
      if (aExt && look.w && look.h) { aExt.setAttribute("cx", String(look.w)); aExt.setAttribute("cy", String(look.h)); }
      if (spPr) setShapePaint(spPr, look);
      if (spPr) applyShapeExtras(spPr, Array.from(sps[0]!.children).find((c) => c.localName === "bodyPr"), el);
    } else if (sps.length > 1) {
      // A group: its new size goes on the group (its members keep their child coordinates, which
      // Word stretches to it); each member box carries its own look, in the members' order.
      const gExt = run.getElementsByTagNameNS(NS_WPG, "grpSpPr")[0]?.getElementsByTagNameNS(NS_A, "xfrm")[0];
      const aExt = gExt && Array.from(gExt.children).find((c) => c.localName === "ext");
      if (aExt && look.w && look.h) { aExt.setAttribute("cx", String(look.w)); aExt.setAttribute("cy", String(look.h)); }
      const outer = el.querySelector<HTMLElement>(":scope > .docx-shape-box");
      const boxes = outer ? Array.from(outer.querySelectorAll<HTMLElement>(".docx-shape-box")).filter((m) => !m.querySelector(":scope > .docx-shape-box, :scope > img")) : [];
      if (boxes.length === sps.length) {
        Array.from(sps).forEach((sp, i) => {
          const spPr = Array.from(sp.children).find((c) => c.localName === "spPr");
          if (spPr) setShapePaint(spPr, { ...shapeLookOf(boxes[i]!), w: undefined, h: undefined });
        });
      }
    }
  }
  return run;
}

/** A shape given another type: its preset geometry, line ends and text box flag rewritten (a
 *  text box made from a line gains its wps:txbx). */
function retypeRun(run: Element, el: HTMLElement, body: Element | undefined): void {
  const sps = run.getElementsByTagNameNS(NS_WPS, "wsp");
  const sp = sps.length === 1 ? sps[0]! : null;
  const spPr = sp && Array.from(sp.children).find((c) => c.localName === "spPr");
  if (!sp || !spPr) return;
  const doc = sp.ownerDocument;
  const gid = el.getAttribute("data-shape-prst");
  for (const c of Array.from(spPr.children)) if (c.localName === "prstGeom" || c.localName === "custGeom") c.remove();
  const geom = doc.createElementNS(NS_A, "a:prstGeom");
  geom.setAttribute("prst", gid ? galleryPreset(gid).prst : "rect");
  geom.appendChild(doc.createElementNS(NS_A, "a:avLst"));
  const xfrm = Array.from(spPr.children).find((c) => c.localName === "xfrm");
  spPr.insertBefore(geom, xfrm ? xfrm.nextSibling : spPr.firstChild);
  const nv = Array.from(sp.children).find((c) => c.localName === "cNvSpPr");
  if (nv && !gid) nv.setAttribute("txBox", "1"); else nv?.removeAttribute("txBox");
  // Its line ends are the new type's (data-shape-head / -tail: "type width length").
  let ln = Array.from(spPr.children).find((c) => c.localName === "ln");
  for (const c of Array.from(ln?.children ?? [])) if (c.localName === "headEnd" || c.localName === "tailEnd") c.remove();
  const ends = gid ? galleryPreset(gid).ends : undefined, own = el.hasAttribute("data-shape-head") || el.hasAttribute("data-shape-tail");
  for (const [attr, tag] of [["data-shape-head", "a:headEnd"], ["data-shape-tail", "a:tailEnd"]] as const) {
    const dflt = !own && (tag === "a:tailEnd" ? !!ends : ends === "both") ? "triangle" : null;
    const v = (el.getAttribute(attr) ?? dflt)?.split(" ");
    if (!v) continue;
    if (!ln) { ln = doc.createElementNS(NS_A, "a:ln"); spPr.appendChild(ln); }
    const e = doc.createElementNS(NS_A, tag);
    e.setAttribute("type", v[0]!);
    e.setAttribute("w", v[1] ?? "med");
    e.setAttribute("len", v[2] ?? "med");
    ln.appendChild(e);
  }
  if (body && !Array.from(sp.children).some((c) => c.localName === "txbx")) {
    const txbx = doc.createElementNS(NS_WPS, "wps:txbx");
    txbx.appendChild(doc.createElementNS(W, "w:txbxContent"));
    sp.insertBefore(txbx, Array.from(sp.children).find((c) => c.localName === "bodyPr") ?? null);
  }
}

/** A floating shape's offset along an axis (px from its reference), as the editor keeps it. */
function shapeOffset(el: HTMLElement, axis: "x" | "y"): number {
  const v = parseFloat(el.getAttribute(`data-shape-${axis}`) ?? "");
  return Number.isFinite(v) ? v : parseFloat(axis === "x" ? el.style.left : el.style.top);
}

/** Put a shape's wp:inline / wp:anchor in line with the text, or floating as the editor has it:
 *  wrapped beside the text (aligned across, at its paragraph's top), or behind / in front of
 *  the text at its offsets. The drawing itself, its id and extensions are kept. */
function relayoutShape(run: Element, el: HTMLElement): void {
  const old = run.getElementsByTagNameNS(NS_WP, "anchor")[0] ?? run.getElementsByTagNameNS(NS_WP, "inline")[0];
  if (!old) return;
  const doc = old.ownerDocument;
  const kid = (n: string) => Array.from(old.children).find((c) => c.namespaceURI === NS_WP && c.localName === n);
  const extent = kid("extent"), docPr = kid("docPr"), graphic = Array.from(old.children).find((c) => c.localName === "graphic");
  if (!extent || !docPr || !graphic) return;
  const effect = kid("effectExtent"), frame = kid("cNvGraphicFramePr");
  const extra = Array.from(old.children).filter((c) => c.namespaceURI !== NS_WP && c.localName !== "graphic"); // wp14:sizeRelH ...
  const wrap = (el.getAttribute("data-shape-wrap") ?? "inline") as ImageLayout["wrap"] | "inline";
  const wp = (n: string) => doc.createElementNS(NS_WP, `wp:${n}`);
  let out: Element;
  if (wrap === "inline") {
    out = wp("inline");
    for (const a of ["distT", "distB", "distL", "distR"]) out.setAttribute(a, "0");
    out.append(extent, ...(effect ? [effect] : []), docPr, ...(frame ? [frame] : []), graphic);
  } else {
    out = wp("anchor");
    const was = old.localName === "anchor" ? old : null;
    const floats = wrap === "behind" || wrap === "front";
    const attrs: Record<string, string> = {
      distT: was?.getAttribute("distT") ?? "0", distB: was?.getAttribute("distB") ?? "0",
      distL: was?.getAttribute("distL") ?? "114300", distR: was?.getAttribute("distR") ?? "114300",
      simplePos: "0", relativeHeight: String(Math.round(Number(el.getAttribute("data-shape-z")) || Number(was?.getAttribute("relativeHeight")) || 251659264)),
      behindDoc: wrap === "behind" ? "1" : "0", locked: "0", layoutInCell: "1", allowOverlap: "1",
    };
    for (const [k, v] of Object.entries(attrs)) out.setAttribute(k, v);
    const simple = wp("simplePos");
    simple.setAttribute("x", "0");
    simple.setAttribute("y", "0");
    const position = (tag: "positionH" | "positionV", from: string, align: string | null, px: number) => {
      const p = wp(tag);
      p.setAttribute("relativeFrom", from);
      const c = wp(align ? "align" : "posOffset");
      c.textContent = align ?? String(Math.round((Number.isFinite(px) ? px : 0) * PX_EMU));
      p.appendChild(c);
      return p;
    };
    let posH: Element, posV: Element;
    if (floats) {
      const alignH = el.getAttribute("data-shape-alignh");
      posH = position("positionH", el.getAttribute("data-shape-relh") === "page" ? "page" : "column", el.hasAttribute("data-shape-x") ? null : alignH, shapeOffset(el, "x"));
      const relv = el.getAttribute("data-shape-relv");
      posV = position("positionV", relv === "page" ? "page" : relv === "margin" ? "margin" : "paragraph", null, shapeOffset(el, "y"));
    } else {
      posH = position("positionH", "column", el.getAttribute("data-shape-align") ?? "left", 0);
      posV = position("positionV", "paragraph", null, 0);
    }
    const eff = effect ?? wp("effectExtent");
    if (!effect) for (const a of ["l", "t", "r", "b"]) eff.setAttribute(a, "0");
    out.append(simple, posH, posV, extent, eff, wrapElement(doc, wrap), docPr, ...(frame ? [frame] : []), graphic, ...extra);
  }
  old.replaceWith(out);
}

const REL_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";

/** Resolve a target relative to a part (e.g. "../embeddings/x.xlsx" from "word/charts/chart1.xml"). */
function resolvePart(from: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = from.split("/").slice(0, -1);
  for (const seg of target.split("/")) {
    if (seg === "..") parts.pop();
    else if (seg && seg !== ".") parts.push(seg);
  }
  return parts.join("/");
}

/** A chart's w:r: the preserved run, writing its part (and embedded workbook) when edited;
    or, for a chart inserted in the editor, a new chart part, its relationship and the run. */
function chartRun(ctx: DocxCtx, el: HTMLElement): Element | null {
  const xml = el.getAttribute("data-chart-xml") ?? "";
  const stash = el.getAttribute("data-docx-xml");
  if (stash) {
    const part = el.getAttribute("data-chart-part");
    if (part && el.getAttribute("data-chart-dirty") && xml) {
      ctx.files[part] = strToU8(xml);
      const dataJson = el.getAttribute("data-chart-data");
      const relsKey = part.replace(/([^/]+)$/, "_rels/$1.rels");
      const relsXml = ctx.files[relsKey];
      const extId = /<c:externalData\b[^>]*\br:id="([^"]+)"/.exec(xml)?.[1];
      if (dataJson && relsXml && extId) {
        const rel = Array.from(new DOMParser().parseFromString(strFromU8(relsXml), "application/xml").getElementsByTagName("Relationship")).find((r) => r.getAttribute("Id") === extId);
        const tgt = rel?.getAttribute("Target");
        const emb = tgt && rel?.getAttribute("TargetMode") !== "External" ? resolvePart(part, tgt) : undefined;
        if (emb && ctx.files[emb]) {
          try { ctx.files[emb] = updateWorkbook(ctx.files[emb]!, xml, JSON.parse(dataJson)); } catch { /* keep the workbook as it was */ }
        }
      }
    }
    return importPassthrough(ctx, stash);
  }
  if (!xml || !ctx.rels) return null;
  let n = 1;
  while (ctx.files[`word/charts/chart${n}.xml`]) n++;
  const key = `word/charts/chart${n}.xml`;
  ctx.files[key] = strToU8(xml);
  ensureOverride(ctx.files, `/${key}`, CHART_CT);
  const rid = `rId${ctx.nextRid++}`;
  const rel = ctx.rels.createElementNS(PKG, "Relationship");
  rel.setAttribute("Id", rid);
  rel.setAttribute("Type", REL_CHART);
  rel.setAttribute("Target", `charts/chart${n}.xml`);
  ctx.rels.documentElement.appendChild(rel);
  ctx.relsAdded = true;
  const img = el.querySelector("img");
  const cx = Math.round((parseFloat(img?.style.width ?? "") || 576) * PX_EMU), cy = Math.round((parseFloat(img?.style.height ?? "") || 336) * PX_EMU);
  const id = 30000 + ++shapeIds;
  return importPassthrough(ctx,
    `<w:r xmlns:w="${W}"><w:drawing><wp:inline xmlns:wp="${NS_WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="Chart ${id}"/><wp:cNvGraphicFramePr/>` +
    `<a:graphic xmlns:a="${NS_A}"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${R}" r:id="${rid}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`);
}

/** A shape inserted in the editor: an inline wps shape (a text box when it has text). */
function newShapeRun(ctx: DocxCtx, el: HTMLElement, body: Element | undefined): Element | null {
  const look = shapeLookOf(el.querySelector(":scope > .docx-shape-box"));
  const cx = look.w ?? 1828800, cy = look.h ?? 914400;
  const id = 30000 + ++shapeIds;
  const isBox = el.getAttribute("data-shape-new") === "textbox";
  // A ready-made shape from the gallery: its preset; a line gets its arrowheads and no text.
  const gid = el.getAttribute("data-shape-prst");
  const preset = gid ? galleryPreset(gid) : undefined;
  const prst = preset?.prst ?? look.prst;
  const isLine = !!preset && !body;
  const xml =
    `<w:r xmlns:w="${W}"><mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:wps="${NS_WPS}" Requires="wps"><w:drawing>` +
    `<wp:inline xmlns:wp="${NS_WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${isBox ? "Text Box" : "Shape"} ${id}"/><wp:cNvGraphicFramePr/>` +
    `<a:graphic xmlns:a="${NS_A}"><a:graphicData uri="${NS_WPS}"><wps:wsp><wps:cNvSpPr${isBox ? ' txBox="1"' : ""}/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom></wps:spPr>` +
    `${isLine ? "" : "<wps:txbx><w:txbxContent/></wps:txbx>"}<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="${isBox ? "t" : "ctr"}" anchorCtr="0"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:inline>` +
    `</w:drawing></mc:Choice></mc:AlternateContent></w:r>`;
  const run = importPassthrough(ctx, xml);
  if (!run) return null;
  const spPr = run.getElementsByTagNameNS(NS_WPS, "spPr")[0];
  if (spPr) setShapePaint(spPr, look);
  if (spPr) applyShapeExtras(spPr, run.getElementsByTagNameNS(NS_WPS, "bodyPr")[0], el);
  const adj = shapeAdjust(el);
  if (spPr && adj) setAvLst(spPr, adj);
  const ln = spPr?.getElementsByTagNameNS(NS_A, "ln")[0];
  if (ln && preset?.ends) {
    for (const end of preset.ends === "both" ? ["headEnd", "tailEnd"] : ["tailEnd"]) {
      const e = ln.ownerDocument.createElementNS(NS_A, `a:${end}`);
      e.setAttribute("type", "triangle");
      ln.appendChild(e);
    }
  }
  const txbx = run.getElementsByTagNameNS(W, "txbxContent")[0];
  if (txbx && body) fillTxbx(ctx, txbx, body);
  if (el.hasAttribute("data-shape-wrap")) relayoutShape(run, el);
  return run;
}

// --- form fields ---------------------------------------------------------------------------
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
let sdtIds = 0;

/** A form field: a legacy field as read (begin with its w:ffData, instruction, result, end), or
 *  a content control (read, or new: Insert makes content controls). */
function formFieldNodes(ctx: DocxCtx, el: HTMLElement, f: Fmt): Element[] {
  const info = fieldOf(el);
  const rpr = el.getAttribute("data-docx-rpr");
  const props = /\bprops\b/.test(el.getAttribute("data-field-dirty") ?? "") || el.hasAttribute("data-field-new");
  const shown = info.kind === "checkbox" ? (info.checked ? BOX_ON : BOX_OFF) : info.kind === "text" ? textOf(el) : info.value;
  const d = ctx.doc;
  const w = (tag: string, val?: string) => { const e = d.createElementNS(W, `w:${tag}`); if (val !== undefined) e.setAttributeNS(W, "w:val", val); return e; };
  const child = (parent: Element, name: string, ns = W) => Array.from(parent.children).find((c) => c.localName === name && c.namespaceURI === ns);
  const ffXml = el.getAttribute("data-docx-ff");
  const ff = ffXml ? importPassthrough(ctx, ffXml) : null;
  if (ff) {
    const run = (inner: Element) => { const r = d.createElementNS(W, "w:r"); const p = buildRPr(ctx, f, undefined, rpr); if (p) r.appendChild(p); r.appendChild(inner); return r; };
    const fc = (type: string) => { const e = w("fldChar"); e.setAttributeNS(W, "w:fldCharType", type); return e; };
    if (el.hasAttribute("data-field-dirty")) {
      const set = (parent: Element, name: string, val: string) => { let e = child(parent, name); if (!e) { e = w(name); parent.appendChild(e); } e.setAttributeNS(W, "w:val", val); };
      if (props) set(ff, "name", info.name);
      const cb = child(ff, "checkBox"), dd = child(ff, "ddList"), ti = child(ff, "textInput");
      if (cb) { set(cb, "checked", info.checked ? "1" : "0"); if (props) set(cb, "default", info.def === "1" ? "1" : "0"); }
      if (dd) {
        if (props) { for (const e of Array.from(dd.children)) if (e.localName === "listEntry") e.remove(); for (const o of info.options) dd.appendChild(w("listEntry", o)); }
        const at = info.options.indexOf(info.value);
        let res = child(dd, "result");
        if (!res) { res = w("result"); dd.insertBefore(res, dd.firstChild); }
        res.setAttributeNS(W, "w:val", String(Math.max(0, at)));
      }
      if (ti && props) { if (info.kind === "date") set(ti, "format", info.format); else set(ti, "default", info.def); }
    }
    const begin = fc("begin");
    begin.appendChild(ff);
    const instr = w("instrText");
    instr.setAttribute("xml:space", "preserve");
    instr.textContent = ` FORM${info.kind === "checkbox" ? "CHECKBOX" : info.kind === "dropdown" || info.kind === "combo" ? "DROPDOWN" : "TEXT"} `;
    const out = [run(begin), run(instr)];
    if (info.kind !== "checkbox") out.push(run(fc("separate")), makeRun(ctx, shown || EMPTY_TEXT, f, false, undefined, rpr));
    out.push(run(fc("end")));
    return out;
  }
  // A content control.
  const sdtXml = el.getAttribute("data-docx-sdt");
  const pr = (sdtXml ? importPassthrough(ctx, sdtXml) : null) ?? d.createElementNS(W, "w:sdtPr");
  const setVal = (name: string, val: string) => {
    let e = child(pr, name);
    if (!val) { e?.remove(); return; }
    if (!e) { e = w(name); pr.insertBefore(e, pr.firstChild); }
    e.setAttributeNS(W, "w:val", val);
  };
  if (props) { setVal("tag", info.name); setVal("alias", info.name); }
  if (!child(pr, "id")) pr.appendChild(w("id", String(0x5d000000 + ++sdtIds)));
  // Typed over its placeholder text, it no longer shows the placeholder.
  const plc = el.getAttribute("data-docx-plc");
  if (plc !== null && shown !== plc) child(pr, "showingPlcHdr")?.remove();
  const typeEl = (name: string, ns = W) => {
    let e = child(pr, name, ns);
    if (!e) { e = d.createElementNS(ns, `${ns === W14 ? "w14" : "w"}:${name}`); pr.appendChild(e); }
    return e;
  };
  if (info.kind === "checkbox") {
    const cb = typeEl("checkbox", W14);
    let c = child(cb, "checked", W14);
    if (!c) { c = d.createElementNS(W14, "w14:checked"); cb.insertBefore(c, cb.firstChild); }
    c.setAttributeNS(W14, "w14:val", info.checked ? "1" : "0");
    for (const [name, code] of [["checkedState", "2612"], ["uncheckedState", "2610"]] as const) {
      if (child(cb, name, W14)) continue;
      const st = d.createElementNS(W14, `w14:${name}`);
      st.setAttributeNS(W14, "w14:val", code);
      st.setAttributeNS(W14, "w14:font", "MS Gothic");
      cb.appendChild(st);
    }
  } else if (info.kind === "dropdown" || info.kind === "combo") {
    const list = typeEl(info.kind === "dropdown" ? "dropDownList" : "comboBox");
    if (props) {
      for (const e of Array.from(list.children)) if (e.localName === "listItem") e.remove();
      for (const o of info.options) { const li = w("listItem"); li.setAttributeNS(W, "w:displayText", o); li.setAttributeNS(W, "w:value", o); list.appendChild(li); }
    }
  } else if (info.kind === "date") {
    const date = typeEl("date");
    if (info.date) date.setAttributeNS(W, "w:fullDate", `${info.date}T00:00:00Z`);
    if (props || !child(date, "dateFormat")) {
      let fmt = child(date, "dateFormat");
      if (!fmt) { fmt = w("dateFormat"); date.insertBefore(fmt, date.firstChild); }
      fmt.setAttributeNS(W, "w:val", info.format || "dd/MM/yyyy");
    }
  } else typeEl("text");
  const sdt = d.createElementNS(W, "w:sdt");
  const content = d.createElementNS(W, "w:sdtContent");
  const r = makeRun(ctx, shown || (info.kind === "text" ? "" : EMPTY_TEXT), f, false, undefined, rpr);
  if (info.kind === "checkbox" && !rpr) {
    // A new box glyph in the font Word draws it with.
    let rPr = child(r, "rPr");
    if (!rPr) { rPr = w("rPr"); r.insertBefore(rPr, r.firstChild); }
    const fonts = w("rFonts");
    for (const a of ["ascii", "hAnsi", "eastAsia"]) fonts.setAttributeNS(W, `w:${a}`, "MS Gothic");
    rPr.insertBefore(fonts, rPr.firstChild);
  }
  content.appendChild(r);
  sdt.append(pr, content);
  return [sdt];
}

function appendInline(ctx: DocxCtx, node: Node, parent: Element, f: Fmt, del = false, change?: RprChange, rprStash: string | null = null): void {
  for (const child of Array.from(node.childNodes)) {
    if (child.nodeType === 3) {
      const txt = child.textContent ?? "";
      if (txt) parent.appendChild(makeRun(ctx, txt, f, del, change, rprStash));
      continue;
    }
    if (child.nodeType !== 1) continue;
    const el = child as HTMLElement;
    const tag = el.tagName.toLowerCase();
    // The innermost stash of unmodeled run properties wins (see runToHtml).
    const stash4 = el.getAttribute("data-docx-rpr") ?? rprStash;
    if (tag === "ul" || tag === "ol" || tag === "li") continue; // nested lists are emitted as block paragraphs, not inline
    // A field (page number / count / caption sequence): a w:fldSimple whose cached result is shown.
    if (el.classList.contains("docx-field")) {
      const k = el.getAttribute("data-field") || "PAGE";
      const fmt = el.getAttribute("data-field-fmt");
      const asRead = el.getAttribute("data-field-instr"); // a legacy field keeps its instruction
      const instr = asRead ? ` ${asRead} ` : k === "seq" ? ` SEQ ${el.getAttribute("data-seq") || "Figure"} \\* ARABIC ` : ` ${k} ${fmt ? `${fmt} ` : ""}`;
      appendField(ctx, parent, instr, makeRun(ctx, el.textContent || "", f, del, change, stash4));
      continue;
    }
    // A chart: its run as read (its part rewritten when edited), or a new chart part.
    if (tag === "span" && el.classList.contains("docx-chart")) {
      const run = chartRun(ctx, el);
      if (run) parent.appendChild(run);
      continue;
    }
    // A shape / text box: its run as read (or a new one), with the user's edits applied.
    if (tag === "span" && el.classList.contains("docx-shape")) {
      const run = shapeRun(ctx, el);
      if (run) parent.appendChild(run);
      continue;
    }
    // Tracked formatting change: record the previous run properties via rPrChange.
    if (tag === "span" && el.classList.contains("docx-rpr-change")) {
      let old: Fmt = FMT0;
      try {
        old = { ...FMT0, ...(JSON.parse(el.getAttribute("data-old") || "{}") as Partial<Fmt>) };
      } catch {
        /* keep default */
      }
      appendInline(ctx, el, parent, f, del, { old, author: el.getAttribute("data-rev-author") || "Author", date: el.getAttribute("data-rev-date") || "" }, stash4);
      continue;
    }
    // Tracked changes: <ins>/<del> -> w:ins/w:del (del runs use w:delText).
    if ((tag === "ins" || tag === "del") && el.classList.contains(`docx-${tag}`)) {
      const move = el.getAttribute("data-docx-move"); // a moved range keeps its move markup
      const w = ctx.doc.createElementNS(W, move === "moveFrom" || move === "moveTo" ? `w:${move}` : tag === "del" ? "w:del" : "w:ins");
      w.setAttributeNS(W, "w:id", String(ctx.nextRevId++));
      w.setAttributeNS(W, "w:author", el.getAttribute("data-author") || "Author");
      const d = el.getAttribute("data-date");
      if (d) w.setAttributeNS(W, "w:date", d);
      appendInline(ctx, el, w, f, del || tag === "del", change, stash4);
      parent.appendChild(w);
      continue;
    }
    // An image (new or preserved) is rebuilt so size + wrap edits round-trip; this must run
    // before the generic passthrough below, which would otherwise re-emit the stash verbatim.
    if (tag === "img") {
      const run = buildImageRun(ctx, el);
      if (run) parent.appendChild(run);
      continue;
    }
    if (tag === "span" && el.classList.contains("docx-eq")) {
      // An equation: original OMML verbatim if unedited (data-docx-xml), else converted from its MathML.
      const stash0 = el.getAttribute("data-docx-xml");
      const math = el.querySelector("math");
      const xml = stash0 ?? (math ? mathmlToOmml(math) : null);
      // An equation on its own line goes in an m:oMathPara.
      const display = math?.getAttribute("display") === "block";
      const node = xml ? importPassthrough(ctx, display ? `<m:oMathPara xmlns:m="${NS_M}">${xml}</m:oMathPara>` : xml) : null;
      if (node) parent.appendChild(node);
      continue;
    }
    if (tag === "span" && el.classList.contains("rdoc-field")) {
      for (const n of formFieldNodes(ctx, el, f)) parent.appendChild(n);
      continue;
    }
    const stash = el.getAttribute("data-docx-xml");
    if (stash) {
      const node2 = importPassthrough(ctx, stash);
      if (node2) parent.appendChild(node2);
      continue;
    }
    if (el.hasAttribute("data-rdoc-colbreak")) { parent.appendChild(pageBreakRun(ctx, "column")); continue; }
    const pb = el.getAttribute("data-docx-pagebreak");
    if (pb) {
      if (pb !== "auto") parent.appendChild(pageBreakRun(ctx));
      continue; // auto markers are display-only; Word recreates them
    }
    // A wrapper (smart tag, custom XML, content control) refilled with its edited content.
    const wrap = tag === "span" ? el.getAttribute("data-docx-wrap") : null;
    const shell = wrap ? importPassthrough(ctx, wrap) : null;
    if (shell) {
      let target = shell;
      if (shell.tagName === "w:sdt") { target = ctx.doc.createElementNS(W, "w:sdtContent"); shell.appendChild(target); }
      appendInline(ctx, el, target, f, del, change, stash4);
      parent.appendChild(shell);
      continue;
    }
    if (el.getAttribute("data-docx-tab")) {
      const r = ctx.doc.createElementNS(W, "w:r");
      const ptab = el.getAttribute("data-docx-ptab"); // an alignment tab (header/footer) as read
      r.appendChild((ptab && importPassthrough(ctx, ptab)) || ctx.doc.createElementNS(W, "w:tab"));
      parent.appendChild(r);
      continue;
    }
    if (tag === "br") {
      const r = ctx.doc.createElementNS(W, "w:r");
      r.appendChild(ctx.doc.createElementNS(W, "w:br"));
      parent.appendChild(r);
      continue;
    }
    if (tag === "sup" && el.classList.contains("docx-fnref")) {
      // Footnote / endnote reference -> a w:footnoteReference / w:endnoteReference run.
      const kind = el.getAttribute("data-fn-kind") === "endnote" ? "endnote" : "footnote";
      const run = ctx.doc.createElementNS(W, "w:r");
      const rPr = ctx.doc.createElementNS(W, "w:rPr");
      const rs = ctx.doc.createElementNS(W, "w:rStyle"); // Word's reference style; defined on save if missing
      rs.setAttributeNS(W, "w:val", kind === "endnote" ? "EndnoteReference" : "FootnoteReference");
      rPr.appendChild(rs);
      const va = ctx.doc.createElementNS(W, "w:vertAlign");
      va.setAttributeNS(W, "w:val", "superscript");
      rPr.appendChild(va);
      run.appendChild(rPr);
      const ref = ctx.doc.createElementNS(W, kind === "endnote" ? "w:endnoteReference" : "w:footnoteReference");
      ref.setAttributeNS(W, "w:id", el.getAttribute("data-fn-id") || "0");
      run.appendChild(ref);
      parent.appendChild(run);
      continue;
    }
    if (tag === "ruby") {
      // Furigana: <ruby>base<rt>reading</rt></ruby> -> a w:r holding a w:ruby (rubyPr, w:rt,
      // w:rubyBase). w:ruby is run content, so a bare one under the w:p makes Word repair the file.
      const ruby = ctx.doc.createElementNS(W, "w:ruby");
      const prStash = el.getAttribute("data-docx-rubypr");
      const pr = prStash ? importPassthrough(ctx, prStash) : null;
      ruby.appendChild(pr && pr.tagName === "w:rubyPr" ? pr : ctx.doc.createElementNS(W, "w:rubyPr"));
      const rtEl = Array.from(el.children).find((c) => c.tagName.toLowerCase() === "rt") as HTMLElement | undefined;
      const rt = ctx.doc.createElementNS(W, "w:rt");
      if (rtEl) appendInline(ctx, rtEl, rt, f, del, change, stash4);
      const base = ctx.doc.createElementNS(W, "w:rubyBase");
      const baseClone = el.cloneNode(true) as HTMLElement;
      for (const r of Array.from(baseClone.children)) if (r.tagName.toLowerCase() === "rt") r.remove();
      appendInline(ctx, baseClone, base, f, del, change, stash4);
      ruby.append(rt, base);
      const rubyRun = ctx.doc.createElementNS(W, "w:r");
      rubyRun.appendChild(ruby);
      parent.appendChild(rubyRun);
      continue;
    }
    if (tag === "a" && el.classList.contains("docx-bookmark")) {
      const start = ctx.doc.createElementNS(W, "w:bookmarkStart");
      start.setAttributeNS(W, "w:id", el.getAttribute("data-rdoc-bm-id") || String(ctx.nextRevId++));
      start.setAttributeNS(W, "w:name", el.getAttribute("data-rdoc-bm") || "");
      parent.appendChild(start);
      continue;
    }
    if (tag === "a" && el.classList.contains("docx-bookmark-end")) {
      const end = ctx.doc.createElementNS(W, "w:bookmarkEnd");
      end.setAttributeNS(W, "w:id", el.getAttribute("data-rdoc-bm-id") || "0");
      parent.appendChild(end);
      continue;
    }
    if (el.classList.contains("docx-xref")) {
      // Cross-reference -> a REF / PAGEREF simple field; \p adds the above/below relative position.
      const xfmt = el.getAttribute("data-rdoc-xref-fmt");
      const kind = xfmt === "page" ? "PAGEREF" : "REF";
      const sw = xfmt === "direction" ? "\\p " : "";
      appendField(ctx, parent, ` ${kind} ${el.getAttribute("data-rdoc-xref") || ""} ${sw}\\h `, makeRun(ctx, el.textContent ?? "", FMT0, del));
      continue;
    }
    if (tag === "a") {
      const href = el.getAttribute("href") ?? "";
      if (href.startsWith("#")) {
        // An internal link to a bookmark: w:hyperlink w:anchor (no relationship).
        const link = ctx.doc.createElementNS(W, "w:hyperlink");
        link.setAttributeNS(W, "w:anchor", href.slice(1));
        appendInline(ctx, el, link, f, del, change, stash4);
        parent.appendChild(link);
        continue;
      }
      const id = addHyperlinkRel(ctx, href);
      if (id) {
        const link = ctx.doc.createElementNS(W, "w:hyperlink");
        link.setAttributeNS(R, "r:id", id);
        appendInline(ctx, el, link, f, del, change, stash4);
        parent.appendChild(link);
      } else {
        appendInline(ctx, el, parent, f, del, change, stash4);
      }
      continue;
    }
    const deco = `${el.style.textDecoration || ""} ${el.style.textDecorationLine || ""}`;
    const bgHex = toHex6(el.style.backgroundColor);
    // A background colour maps to a named highlight when it matches one exactly, else to
    // arbitrary run shading (w:shd) so any colour from the picker round-trips.
    let highlight = f.highlight;
    let shading = f.shading;
    if (bgHex) {
      const name = HL_BY_HEX.get(bgHex);
      highlight = name;
      shading = name ? undefined : bgHex;
    }
    const next: Fmt = {
      b: f.b || tag === "strong" || tag === "b" || /(^|;)\s*font-weight\s*:\s*(bold|[6-9]00)/.test(el.style.cssText),
      i: f.i || tag === "em" || tag === "i" || el.style.fontStyle === "italic",
      u: f.u || tag === "u" || /underline/.test(deco),
      strike: f.strike || tag === "s" || tag === "strike" || tag === "del" || /line-through/.test(deco),
      caps: capsOf(el, "text-transform", "uppercase", f.caps),
      smallCaps: capsOf(el, "font-variant", "small-caps", f.smallCaps),
      vertAlign: f.vertAlign ?? (tag === "sup" || /vertical-align:\s*super/.test(el.style.cssText) ? "super" : tag === "sub" || /vertical-align:\s*sub/.test(el.style.cssText) ? "sub" : undefined),
      color: toHex6(el.style.color) ?? f.color,
      highlight,
      shading,
      sizeHalfPt: fontSizeToHalfPt(el.style.fontSize) ?? f.sizeHalfPt,
      font: firstFontFamily(el.style.fontFamily) ?? f.font,
      cStyle: el.getAttribute("data-rdoc-cstyle") || f.cStyle,
      dstrike: el.classList.contains("docx-dstrike") || (f.dstrike && el.getAttribute("data-rdoc-dstrike") !== "0"),
      hidden: el.classList.contains("docx-hidden") || f.hidden,
      spacingTw: letterSpacingTw(el.style.letterSpacing) ?? f.spacingTw,
      uStyle: el.getAttribute("data-rdoc-u") ?? f.uStyle,
    };
    appendInline(ctx, el, parent, next, del, change, stash4);
  }
}

// Build a w:tabs from a tab-stops JSON ("[{pos,val,leader}]", px positions), or null if empty.
function wTabsEl(doc: Document, tabStops: string | null): Element | null {
  if (!tabStops) return null;
  try {
    const stops = JSON.parse(tabStops) as { pos: number; val?: string; leader?: string }[];
    if (!Array.isArray(stops) || !stops.length) return null;
    const tabs = doc.createElementNS(W, "w:tabs");
    for (const s of stops) {
      const tb = doc.createElementNS(W, "w:tab");
      tb.setAttributeNS(W, "w:val", s.val || "left");
      tb.setAttributeNS(W, "w:pos", String(Math.round((s.pos || 0) * 15)));
      if (s.leader) tb.setAttributeNS(W, "w:leader", s.leader);
      tabs.appendChild(tb);
    }
    return tabs;
  } catch {
    return null;
  }
}
function makeParagraph(ctx: DocxCtx, src: HTMLElement, opts: { heading?: number; listLevel?: number; listNumId?: string; indentPx?: number }): Element {
  const p = ctx.doc.createElementNS(W, "w:p");
  const rtl = (src.getAttribute("dir") || "").toLowerCase() === "rtl";
  // In a right-to-left paragraph Word's left / right mean start / end.
  const jc = rtl ? ({ left: "right", right: "left" } as Record<string, string>)[src.style.textAlign] ?? JC_BY_ALIGN[src.style.textAlign || ""] : JC_BY_ALIGN[src.style.textAlign || ""];
  const indentPx = opts.indentPx ?? (parseFloat(src.style.marginLeft) || 0);
  const rightPx = parseFloat(src.style.marginRight) || 0;
  const firstPx = parseFloat(src.style.textIndent) || 0; // > 0 first line, < 0 hanging
  // A unitless line-height is a multiple; pt / px is an exact (or at-least) height.
  const lhRaw = src.style.lineHeight;
  const lhFixed = /(pt|px)$/.test(lhRaw) ? Math.round(parseFloat(lhRaw) * (lhRaw.endsWith("pt") ? 20 : 15)) : 0;
  const lineHeight = lhFixed ? 0 : parseFloat(lhRaw) || 0;
  const lineRule = src.getAttribute("data-rdoc-line-rule") === "atLeast" ? "atLeast" : "exact";
  // Paragraph popover flags ("1" on, "0" off); data-rdoc-pedit says the DOM owns them over the stash.
  const pEdited = src.hasAttribute("data-rdoc-pedit");
  const flags: [string, string | null][] = [["w:keepNext", src.getAttribute("data-rdoc-keepnext")], ["w:keepLines", src.getAttribute("data-rdoc-keeplines")], ["w:widowControl", src.getAttribute("data-rdoc-widow")]];
  // Space before/after: only when set inline (margin-top/bottom present), so 0 round-trips too.
  const hasBefore = src.style.marginTop !== "";
  const hasAfter = src.style.marginBottom !== "";
  const beforePx = parseFloat(src.style.marginTop) || 0;
  const afterPx = parseFloat(src.style.marginBottom) || 0;
  const revPara = src.getAttribute("data-rev-para"); // "ins" | "del" paragraph-mark revision
  // A non-heading named style; a caption paragraph defaults to the built-in "Caption" style.
  const namedStyle = !opts.heading ? src.getAttribute("data-rdoc-style") || (src.hasAttribute("data-rdoc-caption") ? "Caption" : null) : null;
  const sectXml = src.getAttribute("data-docx-sectpr"); // a mid-document section break to re-emit
  const secGeom = src.getAttribute("data-rdoc-secbreak"); // this section's geometry (JSON), for rendering
  // Regenerate the sectPr from the JSON only when the section was edited / inserted; an untouched
  // section passes its original sectPr through byte-for-byte.
  const regenSect = !!secGeom && (src.getAttribute("data-rdoc-secedited") === "1" || !sectXml);
  const tabStops = src.getAttribute("data-rdoc-tabstops"); // custom tab stops (JSON), schema-ordered before spacing
  const shadeHex = toHex6(src.style.backgroundColor); // paragraph shading -> w:shd
  const borders = blockBorders(src); // paragraph borders -> w:pBdr
  const pprStash = src.getAttribute("data-docx-ppr"); // unmodeled original pPr content to merge back
  const pbb = keepsPageBreakBefore(src) || src.getAttribute("data-rdoc-pbb") === "1"; // "1": set in the Paragraph popover
  // A heading still at its level as read keeps its own style (a localised one, or none when its
  // outline level made it a heading); otherwise HeadingN.
  const hKept = !!opts.heading && src.getAttribute("data-docx-hlevel") === String(opts.heading) && src.hasAttribute("data-docx-hstyle");
  const headingStyle = opts.heading ? (hKept ? src.getAttribute("data-docx-hstyle") || "" : headingStyleId(ctx, opts.heading)) : "";
  if (pbb || opts.heading || namedStyle || opts.listNumId || jc || revPara || sectXml || regenSect || tabStops || shadeHex || borders.length || indentPx > 0 || rightPx > 0 || firstPx || rtl || lineHeight > 0 || lhFixed || hasBefore || hasAfter || pprStash || flags.some(([, v]) => v)) {
    const pPr = ctx.doc.createElementNS(W, "w:pPr");
    if (headingStyle || namedStyle) {
      const st = ctx.doc.createElementNS(W, "w:pStyle");
      st.setAttributeNS(W, "w:val", headingStyle || namedStyle!);
      pPr.appendChild(st);
    }
    // An item numbered by its paragraph style, still at the style's list and level: the style
    // carries the numbering, so no direct w:numPr is added.
    const fromStyle = !!namedStyle && src.getAttribute("data-docx-stylenum") === `${opts.listNumId}:${opts.listLevel ?? 0}`;
    if (opts.listNumId && !fromStyle) {
      const numPr = ctx.doc.createElementNS(W, "w:numPr");
      const ilvl = ctx.doc.createElementNS(W, "w:ilvl");
      ilvl.setAttributeNS(W, "w:val", String(opts.listLevel ?? 0));
      const numId = ctx.doc.createElementNS(W, "w:numId");
      numId.setAttributeNS(W, "w:val", opts.listNumId);
      numPr.append(ilvl, numId);
      pPr.appendChild(numPr);
    }
    // w:pBdr then w:shd sit after numPr and before tabs/spacing in the pPr schema order.
    if (borders.length) {
      const pBdr = ctx.doc.createElementNS(W, "w:pBdr");
      for (const b of borders) {
        const e = ctx.doc.createElementNS(W, `w:${b.side}`);
        e.setAttributeNS(W, "w:val", DOCX_BORDER_VAL[b.style] ?? "single");
        e.setAttributeNS(W, "w:sz", String(Math.max(2, Math.round(b.px * 6)))); // px -> eighths of a point
        e.setAttributeNS(W, "w:space", "1");
        e.setAttributeNS(W, "w:color", b.hex);
        pBdr.appendChild(e);
      }
      pPr.appendChild(pBdr);
    }
    if (shadeHex) {
      const shd = ctx.doc.createElementNS(W, "w:shd");
      shd.setAttributeNS(W, "w:val", "clear");
      shd.setAttributeNS(W, "w:color", "auto");
      shd.setAttributeNS(W, "w:fill", shadeHex);
      pPr.appendChild(shd);
    }
    const tabsEl = wTabsEl(ctx.doc, tabStops);
    if (tabsEl) pPr.appendChild(tabsEl);
    if (rtl) pPr.appendChild(ctx.doc.createElementNS(W, "w:bidi"));
    // schema order: w:spacing and w:ind come before w:jc; line + before/after share one element
    if (lineHeight > 0 || lhFixed || hasBefore || hasAfter) {
      const sp = ctx.doc.createElementNS(W, "w:spacing");
      if (hasBefore) sp.setAttributeNS(W, "w:before", String(Math.round(beforePx * 15)));
      if (hasAfter) sp.setAttributeNS(W, "w:after", String(Math.round(afterPx * 15)));
      if (lineHeight > 0 || lhFixed) {
        sp.setAttributeNS(W, "w:line", String(lhFixed || Math.round(lineHeight * 240)));
        sp.setAttributeNS(W, "w:lineRule", lhFixed ? lineRule : "auto");
      }
      pPr.appendChild(sp);
    }
    if (indentPx > 0 || rightPx > 0 || firstPx) {
      const ind = ctx.doc.createElementNS(W, "w:ind");
      if (indentPx > 0) ind.setAttributeNS(W, "w:left", String(Math.round(indentPx * 15)));
      if (rightPx > 0) ind.setAttributeNS(W, "w:right", String(Math.round(rightPx * 15)));
      if (firstPx) ind.setAttributeNS(W, firstPx > 0 ? "w:firstLine" : "w:hanging", String(Math.round(Math.abs(firstPx) * 15)));
      pPr.appendChild(ind);
    }
    if (jc) {
      const j = ctx.doc.createElementNS(W, "w:jc");
      j.setAttributeNS(W, "w:val", jc);
      pPr.appendChild(j);
    }
    if (revPara === "ins" || revPara === "del") {
      const rPr = ctx.doc.createElementNS(W, "w:rPr");
      const rev = ctx.doc.createElementNS(W, revPara === "del" ? "w:del" : "w:ins");
      rev.setAttributeNS(W, "w:id", String(ctx.nextRevId++));
      rev.setAttributeNS(W, "w:author", src.getAttribute("data-rev-author") || "Author");
      const d = src.getAttribute("data-rev-date");
      if (d) rev.setAttributeNS(W, "w:date", d);
      rPr.appendChild(rev);
      pPr.appendChild(rPr);
    }
    // The section break is the last child of w:pPr (schema order: after rPr). When the section's
    // geometry was edited / inserted in-editor, regenerate the sectPr from it (merging onto the
    // preserved original); otherwise re-emit the stashed original untouched.
    if (regenSect) {
      const sect = buildSectPr(ctx, secGeom!, sectXml, src.getAttribute("data-rdoc-secheaderkey"), src.getAttribute("data-rdoc-secfooterkey"));
      if (sect) pPr.appendChild(sect);
    } else if (sectXml) {
      const sect = importPassthrough(ctx, sectXml);
      if (sect) pPr.appendChild(sect);
    }
    for (const [tag, v] of flags) {
      if (v !== "1" && !(v === "0" && tag === "w:widowControl")) continue; // widow control is on by default
      const e = ctx.doc.createElementNS(W, tag);
      if (v === "0") e.setAttributeNS(W, "w:val", "0");
      insertInOrder(pPr, e, PPR_ORDER);
    }
    if (pprStash) mergePPr(ctx, pPr, pprStash, { edited: pEdited, list: !!opts.listNumId, outline: !src.hasAttribute("data-docx-hlevel") || src.getAttribute("data-docx-hlevel") === String(opts.heading ?? 0) });
    if (pbb) insertInOrder(pPr, ctx.doc.createElementNS(W, "w:pageBreakBefore"), PPR_ORDER);
    p.appendChild(pPr);
  }
  dropPlaceholderBr(src);
  appendInline(ctx, src, p, FMT0);
  return p;
}

const INLINE_TAGS = new Set(["span", "b", "strong", "i", "em", "u", "s", "strike", "a", "font", "sub", "sup", "mark", "small", "big", "code"]);

/** Remove a block's trailing <br>: the editor's placeholder that keeps an empty line open. Saved as
    w:br it made every empty paragraph two lines tall (the odt writer has the same guard). */
function dropPlaceholderBr(el: Element): void {
  let n: Node | null = el.lastChild;
  while (n) {
    if (n.nodeType === 3 && !(n.textContent ?? "")) { n = n.previousSibling; continue; }
    if (n.nodeType !== 1) return;
    const e = n as Element;
    const tag = e.tagName.toLowerCase();
    if (tag === "br") { e.remove(); return; }
    if (!INLINE_TAGS.has(tag) || e.hasAttribute("data-docx-xml") || e.getAttribute("contenteditable") === "false" || !e.lastChild) return;
    n = e.lastChild;
  }
}

// Modeled pPr children (owned by the DOM state and rebuilt in makeParagraph);
// w:spacing and w:ind get attribute-level treatment in mergePPr instead.
const MODELED_PPR_W = new Set(["w:pStyle", "w:numPr", "w:pBdr", "w:shd", "w:tabs", "w:jc", "w:rPr", "w:sectPr", "w:pageBreakBefore"]);
const PEDIT_PPR_W = new Set(["w:keepNext", "w:keepLines", "w:widowControl"]);

/** Merge the stashed original pPr's unmodeled content into the freshly built pPr, at
    schema position. For w:spacing/w:ind only the unmodeled attributes are carried over
    (exact/atLeast line rules, first-line and hanging indents, ...); the DOM wins on the
    modeled ones so removals stick. */
function mergePPr(ctx: DocxCtx, pPr: Element, stashXml: string, keep: { edited?: boolean; list?: boolean; outline?: boolean } = {}): void {
  const base = importPassthrough(ctx, stashXml);
  if (!base || base.tagName !== "w:pPr") return;
  for (const c of Array.from(base.children)) {
    const tag = c.tagName;
    if (tag === "w:rPr") {
      // The paragraph mark's look (hidden style separators, spacer sizes), beside a revision mark.
      const marks = Array.from(c.children).filter((k) => k.tagName !== "w:ins" && k.tagName !== "w:del");
      if (!marks.length) continue;
      let rPr = Array.from(pPr.children).find((x) => x.tagName === "w:rPr");
      if (!rPr) { rPr = ctx.doc.createElementNS(W, "w:rPr"); insertInOrder(pPr, rPr, PPR_ORDER); }
      for (const k of marks) insertInOrder(rPr, k, RPR_ORDER);
      continue;
    }
    // An explicit left alignment the editor shows as the default: kept unless the DOM sets one.
    if (tag === "w:jc" && /^(left|start)$/.test(c.getAttribute("w:val") ?? "") && !Array.from(pPr.children).some((x) => x.tagName === "w:jc")) { insertInOrder(pPr, c, PPR_ORDER); continue; }
    if (tag === "w:tabs") {
      // Cleared and zero-position stops beside the DOM's own, in position order.
      const keep = Array.from(c.children).filter((t) => t.getAttribute("w:val") === "clear" || !(Number(t.getAttribute("w:pos")) > 0));
      if (!keep.length) continue;
      let tabs = Array.from(pPr.children).find((x) => x.tagName === "w:tabs");
      if (!tabs) { tabs = ctx.doc.createElementNS(W, "w:tabs"); insertInOrder(pPr, tabs, PPR_ORDER); }
      const all = [...Array.from(tabs.children), ...keep].sort((a, b) => Number(a.getAttribute("w:pos")) - Number(b.getAttribute("w:pos")));
      for (const t of all) tabs.appendChild(t);
      continue;
    }
    if (MODELED_PPR_W.has(tag)) continue;
    // Direction is the DOM's dir attribute; only an explicit "off" over a style's is kept.
    if (tag === "w:bidi" && !/^(0|false|off)$/i.test(c.getAttribute("w:val") ?? "1")) continue;
    // A heading's outline level goes when the block is no longer that heading.
    if (tag === "w:outlineLvl" && keep.outline === false) continue;
    if (keep.edited) {
      // Set in the paragraph popover: the DOM owns indents, line rule and the flow flags.
      if (PEDIT_PPR_W.has(tag)) continue;
      for (const a of tag === "w:ind" ? ["w:right", "w:end", "w:firstLine", "w:hanging", "w:firstLineChars", "w:hangingChars", "w:rightChars", "w:endChars"] : tag === "w:spacing" ? ["w:line", "w:lineRule"] : []) c.removeAttribute(a);
    }
    if (tag === "w:spacing" || tag === "w:ind") {
      const built = Array.from(pPr.children).find((x) => x.tagName === tag);
      // A modeled value the DOM still shows as read keeps its exact twips (px rounding drift);
      // a zero or negative indent the DOM cannot show is kept while the DOM sets none.
      const modeled = tag === "w:spacing" ? ["w:before", "w:after", "w:line"] : ["w:left", "w:start", "w:right", "w:end", ...(keep.list ? [] : ["w:firstLine", "w:hanging"])];
      for (const a of modeled) {
        const orig = c.getAttribute(a);
        if (orig === null) continue;
        if (a === "w:line" && !(Number(orig) > 0)) continue; // a zero line the DOM cannot show
        const name = a === "w:start" ? "w:left" : a === "w:end" ? "w:right" : a;
        const now = built?.getAttribute(name);
        if (now != null && Math.abs(Number(now) - Number(orig)) <= 7) built!.setAttributeNS(W, name, orig);
        else if (now == null && tag === "w:ind" && Number(orig) <= 0 && !built?.getAttribute(name) && !(name === "w:firstLine" && built?.getAttribute("w:hanging")) && !(name === "w:hanging" && built?.getAttribute("w:firstLine"))) continue; // keep it
        c.removeAttribute(a);
      }
      if (tag === "w:spacing" && !c.hasAttribute("w:line")) c.removeAttribute("w:lineRule");
      if (!c.attributes.length) continue;
      let target = Array.from(pPr.children).find((x) => x.tagName === tag);
      if (!target) {
        target = ctx.doc.createElementNS(W, tag);
        insertInOrder(pPr, target, PPR_ORDER);
      }
      for (const a of Array.from(c.attributes)) {
        if (!target.hasAttribute(a.name)) target.setAttributeNS(a.namespaceURI, a.name, a.value);
      }
      continue;
    }
    insertInOrder(pPr, c, PPR_ORDER); // keepNext, widowControl, outlineLvl, bidi, ...
  }
}

/** Rebuild a w:tbl from its preserved skeleton, replacing each (non-vMerge-continue) cell's
    blocks with the edited content from the matching .docx-cell. Structure, properties and
    spans are kept from the skeleton; only cell content changes. */
function rebuildTable(ctx: DocxCtx, tableEl: HTMLElement, stash: string): Element | null {
  const tbl = importPassthrough(ctx, stash);
  if (!tbl || tbl.tagName !== "w:tbl") return tbl;
  // Only this table's own cells: a nested table's cells belong to its own rebuild.
  const cells = Array.from(tableEl.querySelectorAll(".docx-cell")).filter((c) => c.closest(".docx-table") === tableEl);
  let i = 0;
  for (const tr of Array.from(tbl.children)) {
    if (tr.tagName !== "w:tr") continue;
    for (const tc of Array.from(tr.children)) {
      if (tc.tagName !== "w:tc") continue;
      const tcPr = tc.getElementsByTagName("w:tcPr")[0];
      const vm = tcPr?.getElementsByTagName("w:vMerge")[0];
      if (vm && (vm.getAttribute("w:val") ?? "continue") === "continue") continue; // continuation cell, untouched
      const cellEl = cells[i++];
      if (!cellEl) continue;
      for (const ch of Array.from(tc.children)) if (ch.tagName !== "w:tcPr") tc.removeChild(ch);
      for (const node of Array.from(cellEl.childNodes)) appendBlock(ctx, tc, node);
      if (!Array.from(tc.children).some((ch) => ch.tagName === "w:p" || ch.tagName === "w:tbl")) {
        tc.appendChild(ctx.doc.createElementNS(W, "w:p")); // a cell needs at least one block
      }
    }
  }
  return tbl;
}

const colSpanOf = (td: HTMLTableCellElement): number => td.colSpan || 1;

const DOCX_BORDER_VAL: Record<string, string> = { solid: "single", dashed: "dashed", dotted: "dotted", double: "double" };

/** The spec of an edited cell side, read from data-rdoc-b<side> = "<w>px <style> <#color>". */
function sideSpec(td: HTMLTableCellElement, side: string): { w: number; style: string; color: string } | null {
  const v = td.getAttribute(`data-rdoc-b${side}`);
  if (!v) return null;
  const m = v.match(/^([\d.]+)px\s+(\w+)\s+(#[0-9a-fA-F]{3,8})/i);
  return m ? { w: parseFloat(m[1]!), style: m[2]!.toLowerCase(), color: m[3]! } : { w: 1, style: "solid", color: "#000000" };
}

/** Write per-cell borders (w:tcBorders) from the picker state. On sides carry their style,
    width (px -> eighths of a point) and colour; off sides become w:nil so they override the
    table grid. */
function applyCellBorders(ctx: DocxCtx, tcPr: Element, td: HTMLTableCellElement): void {
  if (!td.classList.contains("rdoc-bordered")) return;
  const old = tcPr.getElementsByTagName("w:tcBorders")[0];
  if (old) old.parentNode?.removeChild(old);
  const tb = ctx.doc.createElementNS(W, "w:tcBorders");
  for (const [side, tag] of [["t", "w:top"], ["l", "w:left"], ["b", "w:bottom"], ["r", "w:right"]] as const) {
    const b = ctx.doc.createElementNS(W, tag);
    const spec = sideSpec(td, side);
    if (spec) {
      b.setAttributeNS(W, "w:val", DOCX_BORDER_VAL[spec.style] ?? "single");
      b.setAttributeNS(W, "w:sz", String(Math.max(2, Math.round(spec.w * 6)))); // px -> 1/8 pt
      b.setAttributeNS(W, "w:space", "0");
      b.setAttributeNS(W, "w:color", spec.color.replace("#", ""));
    } else {
      b.setAttributeNS(W, "w:val", "nil");
    }
    tb.appendChild(b);
  }
  insertInOrder(tcPr, tb, TCPR_ORDER);
}

const TCPR_ORDER = ["w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge", "w:tcBorders", "w:shd", "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark", "w:headers", "w:cellIns", "w:cellDel", "w:cellMerge", "w:tcPrChange"];

/** A cell's shading and vertical alignment set from the table bar (data-rdoc-shd / -valign). */
function applyCellLook(ctx: DocxCtx, tcPr: Element, td: HTMLTableCellElement): void {
  const set = (tag: string, attrs: Record<string, string>): void => {
    for (const o of Array.from(tcPr.getElementsByTagName(tag))) o.parentNode?.removeChild(o);
    const el = ctx.doc.createElementNS(W, tag);
    for (const [k, v] of Object.entries(attrs)) el.setAttributeNS(W, k, v);
    insertInOrder(tcPr, el, TCPR_ORDER);
  };
  const shd = td.getAttribute("data-rdoc-shd");
  if (shd) set("w:shd", { "w:val": "clear", "w:color": "auto", "w:fill": /^#[0-9a-f]{6}$/i.test(shd) ? shd.slice(1).toUpperCase() : "auto" });
  const va = td.getAttribute("data-rdoc-valign");
  if (va) set("w:vAlign", { "w:val": va === "middle" ? "center" : va === "bottom" ? "bottom" : "top" });
}

/** Build a w:tbl from a table in the DOM (a newly inserted or a structurally-edited one).
    Preserved tblPr/tblGrid/tcPr (data-attributes from the read) are reused so styling
    survives a structural edit; missing ones get sensible defaults. colspan -> w:gridSpan. */
function buildNewTable(ctx: DocxCtx, tableEl: HTMLElement): Element {
  const rows = Array.from((tableEl as HTMLTableElement).rows);
  const gridCols = Math.max(1, ...rows.map((tr) => Array.from(tr.cells).reduce((s, td) => s + colSpanOf(td), 0)));
  const colW = Math.round(9000 / gridCols);
  const importEl = (xml: string | null, tag: string): Element | null => {
    if (!xml) return null;
    const el = importPassthrough(ctx, xml);
    return el && el.tagName === tag ? el : null;
  };
  const tbl = ctx.doc.createElementNS(W, "w:tbl");

  let tblPr = importEl(tableEl.getAttribute("data-docx-tblpr"), "w:tblPr");
  if (!tblPr) {
    tblPr = ctx.doc.createElementNS(W, "w:tblPr");
    const tblW = ctx.doc.createElementNS(W, "w:tblW");
    tblW.setAttributeNS(W, "w:w", "0");
    tblW.setAttributeNS(W, "w:type", "auto");
    tblPr.appendChild(tblW);
    const borders = ctx.doc.createElementNS(W, "w:tblBorders");
    for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
      const b = ctx.doc.createElementNS(W, `w:${side}`);
      b.setAttributeNS(W, "w:val", "single");
      b.setAttributeNS(W, "w:sz", "4");
      b.setAttributeNS(W, "w:space", "0");
      b.setAttributeNS(W, "w:color", "auto");
      borders.appendChild(b);
    }
    tblPr.appendChild(borders);
  }
  tbl.appendChild(tblPr);

  // Table indent (dragging the table's outer-left edge) -> w:tblInd.
  // A floating table's margins are its distance from the text, not an indent.
  const indentPx = tableEl.hasAttribute("data-rdoc-float") ? 0 : parseFloat((tableEl as HTMLElement).style.marginLeft) || 0;
  const oldInd = tblPr.getElementsByTagName("w:tblInd")[0];
  if (oldInd) oldInd.parentNode?.removeChild(oldInd);
  if (indentPx > 0) {
    const ind = ctx.doc.createElementNS(W, "w:tblInd");
    ind.setAttributeNS(W, "w:w", String(Math.round(indentPx * 15)));
    ind.setAttributeNS(W, "w:type", "dxa");
    tblPr.appendChild(ind);
  }

  // Width and alignment set in the table properties popover.
  if (tableEl.hasAttribute("data-rdoc-tprops")) {
    const css = (tableEl as HTMLElement).style.width;
    const w = ctx.doc.createElementNS(W, "w:tblW");
    if (css.endsWith("%")) { w.setAttributeNS(W, "w:w", String(Math.round(parseFloat(css) * 50))); w.setAttributeNS(W, "w:type", "pct"); }
    else if (parseFloat(css) > 0) { w.setAttributeNS(W, "w:w", String(Math.round(parseFloat(css) * 15))); w.setAttributeNS(W, "w:type", "dxa"); }
    else { w.setAttributeNS(W, "w:w", "0"); w.setAttributeNS(W, "w:type", "auto"); }
    setTblPr(ctx, tblPr, w);
    const al = tableEl.getAttribute("data-rdoc-talign");
    const jc = ctx.doc.createElementNS(W, "w:jc");
    jc.setAttributeNS(W, "w:val", al === "center" ? "center" : "right");
    if (al === "center" || al === "right") setTblPr(ctx, tblPr, jc);
    else for (const old of Array.from(tblPr.getElementsByTagName("w:jc"))) old.parentNode?.removeChild(old);
  }

  // Column widths from a <colgroup> (px) take precedence: it only exists once a column was
  // dragged to resize, so untouched tables keep their preserved grid.
  const cgEl = tableEl.querySelector(":scope > colgroup");
  const colWidths: number[] = cgEl ? Array.from(cgEl.children).map((c) => parseFloat((c as HTMLElement).style.width) || 0) : [];
  const useCols = colWidths.length === gridCols && colWidths.every((w) => w > 0);
  if (useCols) {
    // Pin the table width to the column sum and use fixed layout so Word honours the widths.
    const sum = colWidths.reduce((a, b) => a + b, 0);
    const oldW = tblPr.getElementsByTagName("w:tblW")[0];
    if (oldW) oldW.parentNode?.removeChild(oldW);
    const tblW = ctx.doc.createElementNS(W, "w:tblW");
    tblW.setAttributeNS(W, "w:w", String(Math.round(sum * 15)));
    tblW.setAttributeNS(W, "w:type", "dxa");
    tblPr.insertBefore(tblW, tblPr.firstChild);
    let lay = tblPr.getElementsByTagName("w:tblLayout")[0];
    if (!lay) {
      lay = ctx.doc.createElementNS(W, "w:tblLayout");
      tblPr.appendChild(lay);
    }
    lay.setAttributeNS(W, "w:type", "fixed");
  }

  let grid = importEl(tableEl.getAttribute("data-docx-tblgrid"), "w:tblGrid");
  if (useCols) {
    grid = ctx.doc.createElementNS(W, "w:tblGrid");
    for (const wpx of colWidths) {
      const gc = ctx.doc.createElementNS(W, "w:gridCol");
      gc.setAttributeNS(W, "w:w", String(Math.round(wpx * 15))); // px -> twips (96dpi)
      grid.appendChild(gc);
    }
  } else if (!grid || grid.getElementsByTagName("w:gridCol").length !== gridCols) {
    grid = ctx.doc.createElementNS(W, "w:tblGrid");
    for (let i = 0; i < gridCols; i++) {
      const gc = ctx.doc.createElementNS(W, "w:gridCol");
      gc.setAttributeNS(W, "w:w", String(colW));
      grid.appendChild(gc);
    }
  }
  tbl.appendChild(grid);

  // Walk the DOM grid, tracking columns covered by a rowspan from above so a vertical merge
  // is written as w:vMerge restart + continue cells in the rows below.
  const setSpan = (tcPr: Element, tag: string, val?: string): void => {
    const old = tcPr.getElementsByTagName(tag)[0];
    if (old) old.parentNode?.removeChild(old);
    const el = ctx.doc.createElementNS(W, tag);
    if (val !== undefined) el.setAttributeNS(W, "w:val", val);
    insertInOrder(tcPr, el, TCPR_ORDER);
  };
  const occupied: ({ rows: number; span: number } | null)[] = [];
  for (const tr of rows) {
    const wtr = ctx.doc.createElementNS(W, "w:tr");
    const domCells = Array.from(tr.cells);
    let di = 0;
    let col = 0;
    while (col < gridCols) {
      const occ = occupied[col];
      if (occ && occ.rows > 0) {
        // covered by a rowspan started above -> a vMerge continuation cell
        const tc = ctx.doc.createElementNS(W, "w:tc");
        const tcPr = ctx.doc.createElementNS(W, "w:tcPr");
        if (occ.span > 1) setSpan(tcPr, "w:gridSpan", String(occ.span));
        setSpan(tcPr, "w:vMerge");
        tc.appendChild(tcPr);
        tc.appendChild(ctx.doc.createElementNS(W, "w:p"));
        wtr.appendChild(tc);
        occ.rows--;
        col += occ.span;
        continue;
      }
      const td = domCells[di++];
      if (!td) break;
      const colspan = colSpanOf(td);
      const rowspan = (td as HTMLTableCellElement).rowSpan || 1;
      const tc = ctx.doc.createElementNS(W, "w:tc");
      let tcPr = importEl(td.getAttribute("data-docx-tcpr"), "w:tcPr");
      if (!tcPr) {
        tcPr = ctx.doc.createElementNS(W, "w:tcPr");
        const tcW = ctx.doc.createElementNS(W, "w:tcW");
        tcW.setAttributeNS(W, "w:w", String(colW * colspan));
        tcW.setAttributeNS(W, "w:type", "dxa");
        tcPr.appendChild(tcW);
      }
      if (useCols) {
        const oldW = tcPr.getElementsByTagName("w:tcW")[0];
        if (oldW) oldW.parentNode?.removeChild(oldW);
        const tcW = ctx.doc.createElementNS(W, "w:tcW");
        const wsum = colWidths.slice(col, col + colspan).reduce((a, b) => a + b, 0);
        tcW.setAttributeNS(W, "w:w", String(Math.round(wsum * 15)));
        tcW.setAttributeNS(W, "w:type", "dxa");
        insertInOrder(tcPr, tcW, TCPR_ORDER);
      }
      // remove any preserved span markers, then set from the current DOM (gridSpan before vMerge)
      for (const t of ["w:gridSpan", "w:vMerge"]) {
        const old = tcPr.getElementsByTagName(t)[0];
        if (old) old.parentNode?.removeChild(old);
      }
      if (rowspan > 1) setSpan(tcPr, "w:vMerge", "restart");
      if (colspan > 1) setSpan(tcPr, "w:gridSpan", String(colspan));
      applyCellBorders(ctx, tcPr, td);
      applyCellLook(ctx, tcPr, td);
      tc.appendChild(tcPr);
      const cell = (td.querySelector(".docx-cell") as HTMLElement) ?? td;
      for (const node of Array.from(cell.childNodes)) appendBlock(ctx, tc, node);
      if (!Array.from(tc.children).some((ch) => ch.tagName === "w:p" || ch.tagName === "w:tbl")) {
        tc.appendChild(ctx.doc.createElementNS(W, "w:p"));
      }
      wtr.appendChild(tc);
      if (rowspan > 1) occupied[col] = { rows: rowspan - 1, span: colspan };
      col += colspan;
    }
    // The row's own properties are kept; its height and header flag come from the DOM.
    const trPr = importEl(tr.getAttribute("data-docx-trpr"), "w:trPr") ?? ctx.doc.createElementNS(W, "w:trPr");
    const rh = parseFloat((tr as HTMLElement).style.height);
    const oldH = Array.from(trPr.children).find((c) => c.tagName === "w:trHeight");
    // A height still as read keeps its twips and rule (exact stays exact).
    if (rh > 0 && !(oldH && Math.abs(Number(oldH.getAttribute("w:val")) / 15 - rh) < 1)) {
      for (const o of Array.from(trPr.getElementsByTagName("w:trHeight"))) o.parentNode?.removeChild(o);
      const th = ctx.doc.createElementNS(W, "w:trHeight");
      th.setAttributeNS(W, "w:val", String(Math.round(rh * 15))); // px -> twips
      th.setAttributeNS(W, "w:hRule", "atLeast");
      trPr.appendChild(th);
    } else if (!(rh > 0) && oldH) oldH.parentNode?.removeChild(oldH); // set back to automatic
    for (const o of Array.from(trPr.getElementsByTagName("w:tblHeader"))) o.parentNode?.removeChild(o);
    if (tr.parentElement?.tagName === "THEAD") trPr.appendChild(ctx.doc.createElementNS(W, "w:tblHeader"));
    if (trPr.children.length) wtr.insertBefore(trPr, wtr.firstChild); // w:trPr must precede the cells
    tbl.appendChild(wtr);
  }
  return tbl;
}

/** An <ol>'s requested first number (the `start` attribute), or 1. */
const listStartOf = (listEl: Element): number => {
  const n = parseInt(listEl.getAttribute("start") || "1", 10);
  return Number.isFinite(n) && n > 1 ? n : 1;
};

/** A numId for an ordered list that restarts at `start`. The first plain (start 1) list reuses
    the base ordered numId; every other ordered list gets its own w:num (with a startOverride
    when start > 1) so separate lists number independently instead of sharing one sequence. */
function newOrderedNumId(ctx: DocxCtx, start: number): string {
  const ids = ensureListNumbering(ctx);
  if (start <= 1 && !ctx.orderedBaseUsed) {
    ctx.orderedBaseUsed = true;
    return ids.ordered;
  }
  const numDoc = new DOMParser().parseFromString(strFromU8(ctx.files["word/numbering.xml"]!), "application/xml");
  const numIdOf = (n: Element) => n.getAttributeNS(W, "numId") ?? n.getAttribute("w:numId");
  const nums = Array.from(numDoc.getElementsByTagName("w:num"));
  const abs = nums.find((n) => numIdOf(n) === ids.ordered)?.getElementsByTagName("w:abstractNumId")[0]?.getAttribute("w:val") ?? "0";
  const next = Math.max(0, ...nums.map((n) => Number(numIdOf(n))).filter((n) => Number.isFinite(n))) + 1;
  const override = start > 1 ? `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="${start}"/></w:lvlOverride>` : "";
  const frag = new DOMParser().parseFromString(`<w:num xmlns:w="${W}" w:numId="${next}"><w:abstractNumId w:val="${abs}"/>${override}</w:num>`, "application/xml").documentElement!;
  numDoc.documentElement!.appendChild(numDoc.importNode(frag, true));
  ctx.files["word/numbering.xml"] = strToU8(serializeXml(numDoc));
  return String(next);
}

/** Flatten a (possibly nested) <ul>/<ol> into list paragraphs, carrying the nesting depth as
    w:ilvl and a numId per ordered list (so separate lists restart); recurses into nested lists.
    A nested ordered list under an ordered ancestor reuses its numId (one sequence across levels).
    An item's margin-left counts from where its nesting puts it and Word's indent from the page
    margin, so the nesting is added back. `parentLeft` is where the parent item's text starts. */
function appendList(ctx: DocxCtx, body: Element, listEl: Element, depth: number, orderedNumId: string | null, forced?: string, parentLeft = 0): void {
  const ordered = listEl.tagName.toLowerCase() === "ol";
  const natural = parentLeft + LIST_PAD_PX;
  // Items that came from the file carry their original numId (data-docx-numid) and keep
  // it, so the file's numbering definitions (roman, custom bullets, multilevel labels)
  // survive a save. A generic definition is minted lazily, only for items without one.
  let defaultId: string | null = ordered ? orderedNumId : null;
  let lastId: string | null = null;
  for (const li of Array.from(listEl.children)) {
    const tag = li.tagName.toLowerCase();
    // A list that starts below level 0 (or skips a level) nests a list straight inside a list.
    if (tag === "ul" || tag === "ol") { appendList(ctx, body, li, depth + 1, ordered ? lastId ?? defaultId : null, forced, natural); continue; }
    if (tag !== "li") continue;
    let numId = forced ?? (li as HTMLElement).getAttribute("data-docx-numid");
    if (!numId) {
      if (!defaultId) defaultId = ordered ? newOrderedNumId(ctx, listStartOf(listEl)) : ensureListNumbering(ctx).bullet;
      numId = defaultId;
    }
    lastId = numId;
    const ml = (li as HTMLElement).style.marginLeft;
    const left = ml !== "" ? natural + (parseFloat(ml) || 0) : natural;
    const para = makeParagraph(ctx, li as HTMLElement, { listLevel: Math.min(8, depth), listNumId: numId, indentPx: ml !== "" ? Math.max(0, left) : 0 });
    const wrap = li.getAttribute("data-docx-bsdt"); // an item inside a content control
    if (wrap) para.setAttribute(BSDT, wrap);
    body.appendChild(para);
    for (const child of Array.from(li.children)) {
      const ct = child.tagName.toLowerCase();
      if (ct === "ul" || ct === "ol") appendList(ctx, body, child, depth + 1, ordered ? lastId : null, forced, left);
    }
  }
}

// The block before / after, past the editor's page spacers.
const isSpacer = (e: Element) => e.classList.contains("docxedit-pagespacer");
function nextBlock(el: Element): Element | null { let n = el.nextElementSibling; while (n && isSpacer(n)) n = n.nextElementSibling; return n; }
function prevBlock(el: Element): Element | null { let n = el.previousElementSibling; while (n && isSpacer(n)) n = n.previousElementSibling; return n; }
/** A paragraph read with w:pageBreakBefore that still follows its marker (or is a list item). */
function keepsPageBreakBefore(src: HTMLElement): boolean {
  if (!src.hasAttribute("data-rdoc-pbb")) return false;
  const prev = prevBlock(src);
  return src.tagName === "LI" || (!!prev && prev.hasAttribute("data-rdoc-pbb") && prev.hasAttribute("data-docx-pagebreak"));
}

const BSDT = "rdoc-bsdt"; // a temporary mark on written blocks that sat in a content control

function appendBlock(ctx: DocxCtx, body: Element, node: Node): void {
  const wrap = node.nodeType === 1 ? (node as Element).getAttribute("data-docx-bsdt") : null;
  const before = body.lastChild;
  appendBlockInner(ctx, body, node);
  if (!wrap) return;
  for (let n = before ? before.nextSibling : body.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && !(n as Element).hasAttribute(BSDT)) (n as Element).setAttribute(BSDT, wrap);
}

/** Put the blocks marked by appendBlock back in their content controls (or custom XML): each run
    of adjacent siblings sharing a shell goes into one copy of it, nested shells inside. */
function wrapContentControls(ctx: DocxCtx, root: Element): void {
  const marked = Array.from(root.getElementsByTagName("*")).filter((e) => e.hasAttribute(BSDT));
  const stacks = new Map<Element, string[]>();
  for (const e of marked) {
    try { stacks.set(e, JSON.parse(e.getAttribute(BSDT)!) as string[]); } catch { /* malformed: left unwrapped */ }
    e.removeAttribute(BSDT);
  }
  const wrapRun = (els: Element[], level: number): void => {
    let i = 0;
    while (i < els.length) {
      const key = stacks.get(els[i]!)?.[level];
      let j = i + 1;
      if (key !== undefined) while (j < els.length && stacks.get(els[j]!)?.[level] === key && els[j - 1]!.nextElementSibling === els[j]) j++;
      const shell = key !== undefined ? importPassthrough(ctx, key) : null;
      if (shell) {
        const group = els.slice(i, j);
        let target = shell;
        if (shell.tagName === "w:sdt") { target = ctx.doc.createElementNS(W, "w:sdtContent"); shell.appendChild(target); }
        group[0]!.parentNode!.insertBefore(shell, group[0]!);
        for (const g of group) target.appendChild(g);
        wrapRun(group, level + 1);
      }
      i = j;
    }
  };
  const parents = new Set(Array.from(stacks.keys()).map((e) => e.parentNode));
  for (const parent of parents) wrapRun(Array.from((parent as Element).children).filter((c) => stacks.has(c)), 0);
}

function appendBlockInner(ctx: DocxCtx, body: Element, node: Node): void {
  if (node.nodeType === 3) {
    if (!(node.textContent ?? "").trim()) return;
    const p = ctx.doc.createElementNS(W, "w:p");
    p.appendChild(makeRun(ctx, node.textContent ?? "", FMT0));
    body.appendChild(p);
    return;
  }
  if (node.nodeType !== 1) return;
  const el = node as HTMLElement;
  const tag = el.tagName.toLowerCase();
  if (el.classList.contains("docx-table")) {
    // Editable table: rebuild from the preserved skeleton if it came from the file, or
    // build a fresh w:tbl from the DOM if it was inserted in the editor.
    const stash = el.getAttribute("data-docx-xml");
    const t = stash ? rebuildTable(ctx, el, stash) : buildNewTable(ctx, el);
    if (t) body.appendChild(t);
    return;
  }
  if (el.classList.contains("docx-field-toc")) {
    appendTOC(ctx, body, el);
    return;
  }
  const raw = el.getAttribute("data-docx-raw");
  if (raw !== null) {
    // An over-deep table kept as text: a marker now, spliced back in after the last serialize.
    body.appendChild(ctx.doc.createComment(`rdoc-raw:${rawBlocks.push(raw) - 1}`));
    return;
  }
  const stash = el.getAttribute("data-docx-xml");
  if (stash) {
    // A passthrough block (a preserved element we do not model): re-emit it verbatim.
    const node2 = importPassthrough(ctx, stash);
    if (node2) body.appendChild(node2);
    return;
  }
  if (el.hasAttribute("data-rdoc-colbreak")) {
    const p = ctx.doc.createElementNS(W, "w:p");
    p.appendChild(pageBreakRun(ctx, "column"));
    body.appendChild(p);
    return;
  }
  const pb = el.getAttribute("data-docx-pagebreak");
  if (pb) {
    if (el.hasAttribute("data-rdoc-pbb") && nextBlock(el)?.hasAttribute("data-rdoc-pbb")) return; // the paragraph's own pageBreakBefore
    if (pb !== "auto") {
      const p = ctx.doc.createElementNS(W, "w:p");
      p.appendChild(pageBreakRun(ctx));
      body.appendChild(p);
    }
    return;
  }
  if (tag === "ul" || tag === "ol") {
    // A list styled in the editor gets its own numbering definition, shared by its levels.
    appendList(ctx, body, el, 0, null, isStyledTree(el) ? styledNumId(ctx, treeLevels(el), listStartOf(el)) : undefined);
    return;
  }
  const hm = /^h([1-6])$/.exec(tag);
  // h6 stands for levels 6-9 (data-rdoc-level), the levels Word has.
  const deep = hm?.[1] === "6" ? Number(el.getAttribute("data-rdoc-level")) : 0;
  body.appendChild(makeParagraph(ctx, el, hm ? { heading: deep >= 6 && deep <= 9 ? deep : Number(hm[1]) } : {}));
}

/** Emit a table of contents as a complex TOC field: the begin/instr/separate lead the first
    entry paragraph, the cached entries follow, and the end closes the last. Word can update it. */
function appendTOC(ctx: DocxCtx, body: Element, el: HTMLElement): void {
  const fldChar = (type: string): Element => {
    const r = ctx.doc.createElementNS(W, "w:r");
    const fc = ctx.doc.createElementNS(W, "w:fldChar");
    fc.setAttributeNS(W, "w:fldCharType", type);
    r.appendChild(fc);
    return r;
  };
  const instr = (): Element => {
    const r = ctx.doc.createElementNS(W, "w:r");
    const it = ctx.doc.createElementNS(W, "w:instrText");
    it.setAttribute("xml:space", "preserve");
    it.textContent = tocInstr(el);
    r.appendChild(it);
    return r;
  };
  const rows = Array.from(el.querySelectorAll<HTMLElement>(".docx-field-toc-row"));
  if (!rows.length) {
    const p = ctx.doc.createElementNS(W, "w:p");
    p.append(fldChar("begin"), instr(), fldChar("separate"), fldChar("end"));
    body.appendChild(p);
    return;
  }
  rows.forEach((row, i) => {
    const p = ctx.doc.createElementNS(W, "w:p");
    const lvl = /toc-h([1-9])/.exec(row.className)?.[1] ?? "1";
    const pPr = ctx.doc.createElementNS(W, "w:pPr");
    const st = ctx.doc.createElementNS(W, "w:pStyle");
    st.setAttributeNS(W, "w:val", `TOC${lvl}`);
    pPr.appendChild(st);
    p.appendChild(pPr);
    if (i === 0) p.append(fldChar("begin"), instr(), fldChar("separate"));
    p.appendChild(makeRun(ctx, row.querySelector(".docx-field-toc-text")?.textContent ?? "", FMT0));
    const page = row.querySelector(".docx-field-toc-page")?.textContent ?? "";
    if (page) {
      // A leader chosen in the editor: a tab to the right margin with that leader (w:ptab).
      const tab = ctx.doc.createElementNS(W, "w:r");
      const leader = tocEdited(el) ? tocOptions(el).leader : null;
      const tabEl = ctx.doc.createElementNS(W, leader ? "w:ptab" : "w:tab");
      if (leader) { tabEl.setAttributeNS(W, "w:relativeTo", "margin"); tabEl.setAttributeNS(W, "w:alignment", "right"); tabEl.setAttributeNS(W, "w:leader", leader); }
      tab.appendChild(tabEl);
      p.append(tab, makeRun(ctx, page, FMT0));
    }
    if (i === rows.length - 1) p.appendChild(fldChar("end"));
    body.appendChild(p);
  });
}

// A 9-level abstractNum: bullets (•/◦/▪) or numbers (decimal/letter/roman), 0.5in indent steps.
function abstractNumXml(absId: number, bullet: boolean): string {
  let lvls = "";
  for (let l = 0; l < 9; l++) {
    const left = 720 * (l + 1);
    const fmt = bullet ? "bullet" : ["decimal", "lowerLetter", "lowerRoman"][l % 3];
    const text = bullet ? ["•", "◦", "▪"][l % 3] : `%${l + 1}.`;
    lvls += `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr></w:lvl>`;
  }
  return `<w:abstractNum w:abstractNumId="${absId}">${lvls}</w:abstractNum>`;
}

const DOCX_FMT: Record<LvlFmt, string> = { bullet: "bullet", decimal: "decimal", lowerLetter: "lowerLetter", upperLetter: "upperLetter", lowerRoman: "lowerRoman", upperRoman: "upperRoman" };

/** A numId for a list styled in the editor: a new abstractNum from its nine levels, and a
    w:num on it (restarting at `start` when above 1). */
function styledNumId(ctx: DocxCtx, levels: LevelSpec[], start: number): string {
  ensureListNumbering(ctx); // the numbering part exists from here on
  const numDoc = new DOMParser().parseFromString(strFromU8(ctx.files["word/numbering.xml"]!), "application/xml");
  const ids = (tag: string, attr: string) => Array.from(numDoc.getElementsByTagName(tag)).map((e) => Number(e.getAttribute(attr))).filter((n) => Number.isFinite(n));
  const absId = Math.max(-1, ...ids("w:abstractNum", "w:abstractNumId")) + 1;
  const numId = String(Math.max(0, ...ids("w:num", "w:numId")) + 1);
  const esc = (v: string) => v.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
  const lvls = levels.map((l, i) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${DOCX_FMT[l.fmt]}"/><w:lvlText w:val="${esc(l.text)}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`).join("");
  const override = start > 1 ? `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="${start}"/></w:lvlOverride>` : "";
  const frag = (xml: string) => numDoc.importNode(new DOMParser().parseFromString(`<r xmlns:w="${W}">${xml}</r>`, "application/xml").documentElement!.firstElementChild!, true);
  const root = numDoc.documentElement!;
  root.insertBefore(frag(`<w:abstractNum w:abstractNumId="${absId}"><w:multiLevelType w:val="multilevel"/>${lvls}</w:abstractNum>`), numDoc.getElementsByTagName("w:num")[0] ?? null);
  root.appendChild(frag(`<w:num w:numId="${numId}"><w:abstractNumId w:val="${absId}"/>${override}</w:num>`));
  ctx.files["word/numbering.xml"] = strToU8(serializeXml(numDoc));
  return numId;
}

/** Register word/numbering.xml in [Content_Types].xml and document.xml.rels (when newly created). */
function registerNumberingPart(files: Record<string, Uint8Array>): void {
  const ct = files["[Content_Types].xml"];
  if (ct) {
    const d = new DOMParser().parseFromString(strFromU8(ct), "application/xml");
    if (!Array.from(d.getElementsByTagName("Override")).some((o) => o.getAttribute("PartName") === "/word/numbering.xml")) {
      const ov = d.createElementNS(d.documentElement!.namespaceURI, "Override");
      ov.setAttribute("PartName", "/word/numbering.xml");
      ov.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml");
      d.documentElement!.appendChild(ov);
      files["[Content_Types].xml"] = strToU8(serializeXml(d));
    }
  }
  const key = "word/_rels/document.xml.rels";
  const d = files[key]
    ? new DOMParser().parseFromString(strFromU8(files[key]!), "application/xml")
    : new DOMParser().parseFromString(`<Relationships xmlns="${PKG}"></Relationships>`, "application/xml");
  if (!Array.from(d.getElementsByTagName("Relationship")).some((r) => (r.getAttribute("Type") ?? "").endsWith("/numbering"))) {
    let max = 0;
    for (const r of Array.from(d.getElementsByTagName("Relationship"))) {
      const m = /^rId(\d+)$/.exec(r.getAttribute("Id") ?? "");
      if (m) max = Math.max(max, Number(m[1]));
    }
    const rel = d.createElementNS(PKG, "Relationship");
    rel.setAttribute("Id", `rId${max + 1}`);
    rel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering");
    rel.setAttribute("Target", "numbering.xml");
    d.documentElement!.appendChild(rel);
    files[key] = strToU8(serializeXml(d));
  }
}

/** Resolve a bullet and an ordered numId, reusing existing ones or adding them to (or creating)
    word/numbering.xml. Cached on the context so it runs once per save. */
function ensureListNumbering(ctx: DocxCtx): { bullet: string; ordered: string } {
  if (ctx.listIds) return ctx.listIds;
  const files = ctx.files;
  const existing = files["word/numbering.xml"];
  let numDoc = existing ? new DOMParser().parseFromString(strFromU8(existing), "application/xml") : null;
  let bullet: string | undefined;
  let ordered: string | undefined;
  if (numDoc) {
    const absFmt = new Map<string, string>();
    for (const an of Array.from(numDoc.getElementsByTagName("w:abstractNum"))) {
      const id = an.getAttributeNS(W, "abstractNumId") ?? an.getAttribute("w:abstractNumId");
      if (id) absFmt.set(id, an.getElementsByTagName("w:numFmt")[0]?.getAttribute("w:val") ?? "");
    }
    for (const num of Array.from(numDoc.getElementsByTagName("w:num"))) {
      const id = num.getAttributeNS(W, "numId") ?? num.getAttribute("w:numId");
      const fmt = absFmt.get(num.getElementsByTagName("w:abstractNumId")[0]?.getAttribute("w:val") ?? "");
      if (!id) continue;
      if (fmt === "bullet") bullet ??= id;
      else if (fmt && fmt !== "none") ordered ??= id;
    }
  }
  if (bullet && ordered) return (ctx.listIds = { bullet, ordered });
  // Create what is missing (and the part itself if absent).
  const created = !numDoc;
  if (!numDoc) numDoc = new DOMParser().parseFromString(`<w:numbering xmlns:w="${W}"></w:numbering>`, "application/xml");
  const root = numDoc.documentElement!;
  const ids = (tag: string, attr: string) => Array.from(numDoc!.getElementsByTagName(tag)).map((e) => Number(e.getAttribute(attr))).filter((n) => Number.isFinite(n));
  let nextAbs = Math.max(-1, ...ids("w:abstractNum", "w:abstractNumId")) + 1;
  let nextNum = Math.max(0, ...ids("w:num", "w:numId")) + 1;
  const importFrag = (xml: string): Element => numDoc!.importNode(new DOMParser().parseFromString(`<r xmlns:w="${W}">${xml}</r>`, "application/xml").documentElement!.firstElementChild!, true) as Element;
  const addList = (isBullet: boolean): string => {
    const absId = nextAbs++;
    const numId = String(nextNum++);
    root.insertBefore(importFrag(abstractNumXml(absId, isBullet)), numDoc!.getElementsByTagName("w:num")[0] ?? null);
    root.appendChild(importFrag(`<w:num w:numId="${numId}"><w:abstractNumId w:val="${absId}"/></w:num>`));
    return numId;
  };
  if (!bullet) bullet = addList(true);
  if (!ordered) ordered = addList(false);
  files["word/numbering.xml"] = strToU8(serializeXml(numDoc));
  if (created) registerNumberingPart(files);
  return (ctx.listIds = { bullet, ordered });
}

const relsPathFor = (partPath: string): string => {
  const slash = partPath.lastIndexOf("/");
  return `${partPath.slice(0, slash + 1)}_rels/${partPath.slice(slash + 1)}.rels`;
};

/** Rewrite the normal notes in word/footnotes.xml / endnotes.xml from the edited bodies, keeping
    the separator / continuation-separator notes (id <= 0 or a w:type). Updates an existing part
    only (creating one from scratch is for the insert-authoring step). */
const CT_FOOTNOTES = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";
const CT_ENDNOTES = "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml";
const REL_FOOTNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes";
const REL_ENDNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes";

/** Add a relationship from document.xml to a target part (idempotent by target). */
function addDocRel(files: Record<string, Uint8Array>, type: string, target: string): void {
  const key = "word/_rels/document.xml.rels";
  const doc = files[key]
    ? new DOMParser().parseFromString(strFromU8(files[key]!), "application/xml")
    : new DOMParser().parseFromString(`<Relationships xmlns="${PKG}"></Relationships>`, "application/xml");
  if (Array.from(doc.getElementsByTagName("Relationship")).some((r) => r.getAttribute("Target") === target)) return;
  let max = 0;
  for (const r of Array.from(doc.getElementsByTagName("Relationship"))) {
    const m = /^rId(\d+)$/.exec(r.getAttribute("Id") ?? "");
    if (m) max = Math.max(max, Number(m[1]));
  }
  const rel = doc.createElementNS(PKG, "Relationship");
  rel.setAttribute("Id", `rId${max + 1}`);
  rel.setAttribute("Type", type);
  rel.setAttribute("Target", target);
  doc.documentElement!.appendChild(rel);
  files[key] = strToU8(serializeXml(doc));
}

/** A note without its own number mark (one authored here) gets Word's: a w:footnoteRef /
    w:endnoteRef run leading the first paragraph, which takes the note text style. */
function addNoteMark(doc: Document, note: Element, kind: "footnote" | "endnote"): void {
  const mark = kind === "endnote" ? "w:endnoteRef" : "w:footnoteRef";
  if (note.getElementsByTagName(mark).length) return;
  const p = Array.from(note.children).find((c) => c.tagName === "w:p");
  if (!p) return;
  const el = (tag: string, val?: string) => {
    const e = doc.createElementNS(W, tag);
    if (val) e.setAttributeNS(W, "w:val", val);
    return e;
  };
  let pPr = Array.from(p.children).find((c) => c.tagName === "w:pPr");
  if (!pPr) p.insertBefore((pPr = el("w:pPr")), p.firstChild);
  if (!Array.from(pPr.children).some((c) => c.tagName === "w:pStyle")) pPr.insertBefore(el("w:pStyle", kind === "endnote" ? "EndnoteText" : "FootnoteText"), pPr.firstChild);
  const run = el("w:r");
  const rPr = el("w:rPr");
  rPr.appendChild(el("w:rStyle", kind === "endnote" ? "EndnoteReference" : "FootnoteReference"));
  run.append(rPr, el(mark));
  p.insertBefore(run, pPr.nextSibling);
  // Word puts a space between the mark and the text.
  const sp = el("w:r");
  const t = el("w:t");
  t.setAttribute("xml:space", "preserve");
  t.textContent = " ";
  sp.appendChild(t);
  p.insertBefore(sp, run.nextSibling);
}

function rebuildNotes(files: Record<string, Uint8Array>, part: "footnotes" | "endnotes", kind: "footnote" | "endnote", notes: Note[]): void {
  const key = `word/${part}.xml`;
  if (!files[key]) {
    if (!notes.some((n) => n.kind === kind)) return; // nothing of this kind to write
    // Mint the part with the standard separator notes, register it, and relate it from the body.
    const root = part === "footnotes" ? "w:footnotes" : "w:endnotes";
    const tag = part === "footnotes" ? "w:footnote" : "w:endnote";
    const seps = `<${tag} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></${tag}><${tag} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></${tag}>`;
    files[key] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><${root} xmlns:w="${W}">${seps}</${root}>`);
    ensureOverride(files, `/${key}`, part === "footnotes" ? CT_FOOTNOTES : CT_ENDNOTES);
    addDocRel(files, part === "footnotes" ? REL_FOOTNOTES : REL_ENDNOTES, `${part}.xml`);
  }
  const doc = new DOMParser().parseFromString(strFromU8(files[key]!), "application/xml");
  const root = doc.documentElement;
  if (!root) return;
  const tag = part === "footnotes" ? "w:footnote" : "w:endnote";
  const kept = Array.from(root.getElementsByTagName(tag)).filter((n) => n.getAttribute("w:type") || Number(n.getAttribute("w:id")) <= 0);
  while (root.firstChild) root.removeChild(root.firstChild);
  for (const k of kept) root.appendChild(k);
  const relsKey = `word/_rels/${part}.xml.rels`;
  const rels = files[relsKey] ? new DOMParser().parseFromString(strFromU8(files[relsKey]!), "application/xml") : null;
  for (const n of notes.filter((x) => x.kind === kind)) {
    const note = doc.createElementNS(W, tag);
    note.setAttributeNS(W, "w:id", n.id);
    const ctx: DocxCtx = { doc, rels, relsAdded: false, nextRid: 1, nextRevId: 1, listIds: null, files };
    const htmlDoc = new DOMParser().parseFromString(n.html || "<p><br></p>", "text/html");
    for (const node of Array.from(htmlDoc.body.childNodes)) appendBlock(ctx, note, node);
    wrapContentControls(ctx, note);
    if (!note.firstChild) note.appendChild(doc.createElementNS(W, "w:p"));
    addNoteMark(doc, note, kind);
    root.appendChild(note);
  }
  files[key] = strToU8(serializeXml(doc));
}

/** Rebuild one part (document.xml or a header/footer) in-place from its edited HTML. For the body,
    bandHtml lets buildSectPr mint per-section header/footer parts. */
const REV_TAGS = ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange", "w:pPrChange", "w:sectPrChange", "w:tblPrChange", "w:trPrChange", "w:tcPrChange", "w:cellIns", "w:cellDel", "w:numberingChange"];

/** Give a revision whose id an earlier one already took the next free id. New runs are numbered
    from 1, so they could collide with the original ids of revisions kept verbatim (paragraph
    marks, formatting changes). Same input, same ids: repeated saves stay a fixed point. */
function dedupeRevisionIds(doc: Document): void {
  const all = Array.from(doc.getElementsByTagName("*")).filter((e) => REV_TAGS.includes(e.tagName) && e.hasAttribute("w:id"));
  let next = Math.max(0, ...all.map((e) => Number(e.getAttribute("w:id")) || 0)) + 1;
  const used = new Set<string>();
  for (const e of all) {
    const id = e.getAttribute("w:id")!;
    if (used.has(id)) e.setAttributeNS(W, "w:id", String(next++));
    else used.add(id);
  }
}

function rebuildPart(files: Record<string, Uint8Array>, partPath: string, html: string, bandHtml?: Map<string, string>): void {
  const xml = files[partPath];
  if (!xml) return;
  // Over-deep tables are cut first (the browser refuses very deep XML); the body comes from the HTML.
  const doc = new DOMParser().parseFromString(cutDeepTables(strFromU8(xml), MAX_TABLE_DEPTH).xml, "application/xml");
  const isBody = /document\.xml$/.test(partPath);
  const container = isBody ? doc.getElementsByTagName("w:body")[0] : doc.documentElement;
  if (!container) {
    if (isBody) throw new Error("not a .docx: w:body missing");
    return;
  }
  // For the body, keep the trailing section properties (page setup).
  const last = container.lastElementChild;
  const sectPr = isBody && last && last.tagName === "w:sectPr" ? last : null;
  while (container.firstChild) container.removeChild(container.firstChild);

  const relsPath = relsPathFor(partPath);
  const relsXml = files[relsPath];
  // Revision ids must be unique; continue past the highest already in the part.
  let maxRev = 0;
  for (const r of [...Array.from(doc.getElementsByTagName("w:ins")), ...Array.from(doc.getElementsByTagName("w:del"))]) {
    const n = Number(r.getAttribute("w:id"));
    if (Number.isFinite(n)) maxRev = Math.max(maxRev, n);
  }
  const ctx: DocxCtx = {
    doc,
    rels: relsXml ? new DOMParser().parseFromString(strFromU8(relsXml), "application/xml") : null,
    relsAdded: false,
    nextRid: 1,
    nextRevId: maxRev + 1,
    listIds: null,
    files,
    sectionBandHtml: bandHtml,
  };
  if (ctx.rels) {
    let max = 0;
    for (const r of Array.from(ctx.rels.getElementsByTagName("Relationship"))) {
      const m = /^rId(\d+)$/.exec(r.getAttribute("Id") ?? "");
      if (m) max = Math.max(max, Number(m[1]));
    }
    ctx.nextRid = max + 1;
  }

  const htmlDoc = new DOMParser().parseFromString(html || "<p><br></p>", "text/html");
  for (const node of Array.from(htmlDoc.body.childNodes)) appendBlock(ctx, container, node);
  wrapContentControls(ctx, container);
  if (!container.firstChild) container.appendChild(doc.createElementNS(W, "w:p"));
  if (sectPr) container.appendChild(sectPr);
  dedupeRevisionIds(doc);

  files[partPath] = strToU8(serializeXml(doc));
  if (ctx.relsAdded && ctx.rels) {
    files[relsPath] = strToU8(serializeXml(ctx.rels));
  }
}

const CT_HEADER = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
const CT_FOOTER = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
const REL_HEADER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
const REL_FOOTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";

/** Add an Override for one part to [Content_Types].xml (idempotent). */
function ensureOverride(files: Record<string, Uint8Array>, partName: string, mime: string): void {
  const key = "[Content_Types].xml";
  const xml = files[key];
  if (!xml) return;
  const doc = new DOMParser().parseFromString(strFromU8(xml), "application/xml");
  const has = Array.from(doc.getElementsByTagName("Override")).some((o) => o.getAttribute("PartName") === partName);
  if (has) return;
  const ov = doc.createElementNS(doc.documentElement!.namespaceURI, "Override");
  ov.setAttribute("PartName", partName);
  ov.setAttribute("ContentType", mime);
  doc.documentElement!.appendChild(ov);
  files[key] = strToU8(serializeXml(doc));
}

/** Mint a new word/<kind>N.xml from edited HTML, register its relationship + content-type, and
    return the document relationship id (no section reference is added; callers wire that). */
function mintPartFile(files: Record<string, Uint8Array>, kind: "header" | "footer", html: string): string {
  const isHeader = kind === "header";
  let n = 1;
  while (files[`word/${kind}${n}.xml`]) n++;
  const partPath = `word/${kind}${n}.xml`;
  const decls = Object.entries(NS_DECLS).map(([k, v]) => `${k}="${v}"`).join(" ");
  const partDoc = new DOMParser().parseFromString(`<${isHeader ? "w:hdr" : "w:ftr"} ${decls}></${isHeader ? "w:hdr" : "w:ftr"}>`, "application/xml");
  const container = partDoc.documentElement!;
  const relsDoc = new DOMParser().parseFromString(`<Relationships xmlns="${PKG}"></Relationships>`, "application/xml");
  const ctx: DocxCtx = { doc: partDoc, rels: relsDoc, relsAdded: false, nextRid: 1, nextRevId: 1, listIds: null, files };
  const htmlDoc = new DOMParser().parseFromString(html || "<p><br></p>", "text/html");
  for (const node of Array.from(htmlDoc.body.childNodes)) appendBlock(ctx, container, node);
  wrapContentControls(ctx, container);
  if (!container.firstChild) container.appendChild(partDoc.createElementNS(W, "w:p"));
  files[partPath] = strToU8(serializeXml(partDoc));
  if (ctx.relsAdded) files[`word/_rels/${kind}${n}.xml.rels`] = strToU8(serializeXml(relsDoc));
  ensureOverride(files, `/${partPath}`, isHeader ? CT_HEADER : CT_FOOTER);

  const relsPath = "word/_rels/document.xml.rels";
  const dRels = files[relsPath]
    ? new DOMParser().parseFromString(strFromU8(files[relsPath]!), "application/xml")
    : new DOMParser().parseFromString(`<Relationships xmlns="${PKG}"></Relationships>`, "application/xml");
  let maxR = 0;
  for (const r of Array.from(dRels.getElementsByTagName("Relationship"))) {
    const m = /^rId(\d+)$/.exec(r.getAttribute("Id") ?? "");
    if (m) maxR = Math.max(maxR, Number(m[1]));
  }
  const rid = `rId${maxR + 1}`;
  const rel = dRels.createElementNS(PKG, "Relationship");
  rel.setAttribute("Id", rid);
  rel.setAttribute("Type", isHeader ? REL_HEADER : REL_FOOTER);
  rel.setAttribute("Target", `${kind}${n}.xml`);
  dRels.documentElement!.appendChild(rel);
  files[relsPath] = strToU8(serializeXml(dRels));
  return rid;
}

/** Create a new default header/footer part and reference it from the body section. */
function createHeaderFooterPart(files: Record<string, Uint8Array>, kind: "header" | "footer", html: string): void {
  if (!files["word/document.xml"]) return;
  const rid = mintPartFile(files, kind, html);
  const bodyDoc = new DOMParser().parseFromString(strFromU8(files["word/document.xml"]!), "application/xml");
  const sectPr = Array.from(bodyDoc.getElementsByTagName("w:sectPr")).pop();
  if (sectPr) {
    const ref = bodyDoc.createElementNS(W, kind === "header" ? "w:headerReference" : "w:footerReference");
    ref.setAttributeNS(W, "w:type", "default");
    ref.setAttributeNS(R, "r:id", rid);
    sectPr.insertBefore(ref, sectPr.firstChild);
    files["word/document.xml"] = strToU8(serializeXml(bodyDoc));
  }
}

/** Apply the document-level header/footer variants + their on/off flags to the trailing section
    and settings.xml. `variants` holds the edited HTML for any UI-created (sentinel) variant part. */
function applyHFVariants(files: Record<string, Uint8Array>, geometry: PageGeometry, variants: Map<string, string>): void {
  if (!files["word/document.xml"]) return;
  const flagOf = (v: "first" | "even") => (v === "first" ? !!geometry.titlePage : !!geometry.evenOdd);
  // Mint any sentinel variant parts first (each adds a document relationship); collect their rids.
  const minted = new Map<string, string>(); // `${role}:${variant}` -> rId
  for (const variant of ["first", "even"] as const) {
    if (!flagOf(variant)) continue;
    for (const role of ["header", "footer"] as const) {
      const html = variants.get(`${role}:${variant}`);
      if (html != null) minted.set(`${role}:${variant}`, mintPartFile(files, role, html));
    }
  }
  const doc = new DOMParser().parseFromString(strFromU8(files["word/document.xml"]!), "application/xml");
  const sectPr = Array.from(doc.getElementsByTagName("w:sectPr")).pop();
  if (!sectPr) return;
  // Different first page: the w:titlePg flag in the trailing sectPr.
  const tp = sectPr.getElementsByTagName("w:titlePg")[0];
  if (geometry.titlePage && !tp) sectPr.appendChild(doc.createElementNS(W, "w:titlePg"));
  else if (!geometry.titlePage && tp) tp.remove();
  for (const variant of ["first", "even"] as const) {
    for (const role of ["header", "footer"] as const) {
      const refTag = role === "header" ? "w:headerReference" : "w:footerReference";
      const existing = Array.from(sectPr.getElementsByTagName(refTag)).filter((r) => r.getAttribute("w:type") === variant);
      const rid = minted.get(`${role}:${variant}`);
      if (rid) { for (const e of existing) e.remove(); const ref = doc.createElementNS(W, refTag); ref.setAttributeNS(W, "w:type", variant); ref.setAttributeNS(R, "r:id", rid); sectPr.insertBefore(ref, sectPr.firstChild); }
      else if (!flagOf(variant)) for (const e of existing) e.remove(); // flag off: drop the typed reference (part orphaned, harmless)
      // flag on without a minted part: an existing typed reference rides along untouched.
    }
  }
  files["word/document.xml"] = strToU8(serializeXml(doc));
  setEvenAndOddHeaders(files, !!geometry.evenOdd);
}

/** Set or clear the document-level w:evenAndOddHeaders flag in word/settings.xml (minting the part,
    its content-type and the document relationship when it is turned on and the part is absent). */
function setEvenAndOddHeaders(files: Record<string, Uint8Array>, on: boolean): void {
  const key = "word/settings.xml";
  if (!files[key]) {
    if (!on) return;
    files[key] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W}"><w:evenAndOddHeaders/></w:settings>`);
    ensureOverride(files, "/word/settings.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml");
    const relsPath = "word/_rels/document.xml.rels";
    const dRels = files[relsPath]
      ? new DOMParser().parseFromString(strFromU8(files[relsPath]!), "application/xml")
      : new DOMParser().parseFromString(`<Relationships xmlns="${PKG}"></Relationships>`, "application/xml");
    if (!Array.from(dRels.getElementsByTagName("Relationship")).some((r) => r.getAttribute("Target") === "settings.xml")) {
      let maxR = 0;
      for (const r of Array.from(dRels.getElementsByTagName("Relationship"))) { const m = /^rId(\d+)$/.exec(r.getAttribute("Id") ?? ""); if (m) maxR = Math.max(maxR, Number(m[1])); }
      const rel = dRels.createElementNS(PKG, "Relationship");
      rel.setAttribute("Id", `rId${maxR + 1}`);
      rel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings");
      rel.setAttribute("Target", "settings.xml");
      dRels.documentElement!.appendChild(rel);
      files[relsPath] = strToU8(serializeXml(dRels));
    }
    return;
  }
  const doc = new DOMParser().parseFromString(strFromU8(files[key]!), "application/xml");
  const root = doc.documentElement;
  if (!root) return;
  const cur = root.getElementsByTagName("w:evenAndOddHeaders")[0];
  if (on && !cur) insertSetting(root, doc.createElementNS(W, "w:evenAndOddHeaders"));
  else if (!on && cur) cur.remove();
  files[key] = strToU8(serializeXml(doc));
}

const REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const CT_COMMENTS = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";

/** Ensure comments.xml is declared in [Content_Types].xml and related from document.xml. */
function ensureCommentsRegistered(files: Record<string, Uint8Array>): void {
  const ctKey = "[Content_Types].xml";
  if (files[ctKey]) {
    const doc = new DOMParser().parseFromString(strFromU8(files[ctKey]), "application/xml");
    const has = Array.from(doc.getElementsByTagName("Override")).some((o) => o.getAttribute("PartName") === "/word/comments.xml");
    if (!has) {
      const ov = doc.createElementNS(doc.documentElement!.namespaceURI, "Override");
      ov.setAttribute("PartName", "/word/comments.xml");
      ov.setAttribute("ContentType", CT_COMMENTS);
      doc.documentElement!.appendChild(ov);
      files[ctKey] = strToU8(serializeXml(doc));
    }
  }
  const relsKey = "word/_rels/document.xml.rels";
  if (files[relsKey]) {
    const doc = new DOMParser().parseFromString(strFromU8(files[relsKey]), "application/xml");
    const has = Array.from(doc.getElementsByTagName("Relationship")).some((r) => r.getAttribute("Type") === REL_COMMENTS);
    if (!has) {
      let max = 0;
      for (const r of Array.from(doc.getElementsByTagName("Relationship"))) {
        const m = /^rId(\d+)$/.exec(r.getAttribute("Id") ?? "");
        if (m) max = Math.max(max, Number(m[1]));
      }
      const rel = doc.createElementNS(PKG, "Relationship");
      rel.setAttribute("Id", `rId${max + 1}`);
      rel.setAttribute("Type", REL_COMMENTS);
      rel.setAttribute("Target", "comments.xml");
      doc.documentElement!.appendChild(rel);
      files[relsKey] = strToU8(serializeXml(doc));
    }
  }
}

/** Append any newly-added comments (markers carry the text) to word/comments.xml. */
function applyNewComments(files: Record<string, Uint8Array>, html: string): void {
  const dom = new DOMParser().parseFromString(html || "<p></p>", "text/html");
  const fresh = Array.from(dom.querySelectorAll("[data-comment-new]"));
  if (!fresh.length) return;
  ensureCommentsRegistered(files);
  const existing = files["word/comments.xml"];
  const doc = existing
    ? new DOMParser().parseFromString(strFromU8(existing), "application/xml")
    : new DOMParser().parseFromString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W}"></w:comments>`, "application/xml");
  const root = doc.getElementsByTagName("w:comments")[0] ?? doc.documentElement!;
  for (const n of fresh) {
    const c = doc.createElementNS(W, "w:comment");
    c.setAttributeNS(W, "w:id", n.getAttribute("data-comment-id") ?? "0");
    c.setAttributeNS(W, "w:author", n.getAttribute("data-comment-author") || "Author");
    const date = n.getAttribute("data-comment-date");
    if (date) c.setAttributeNS(W, "w:date", date);
    const p = doc.createElementNS(W, "w:p");
    const paraId = n.getAttribute("data-comment-paraid");
    if (paraId) p.setAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml", "w14:paraId", paraId);
    const r = doc.createElementNS(W, "w:r");
    const t = doc.createElementNS(W, "w:t");
    t.setAttribute("xml:space", "preserve");
    t.textContent = n.getAttribute("data-comment-text") ?? "";
    r.appendChild(t);
    p.appendChild(r);
    c.appendChild(p);
    root.appendChild(c);
  }
  files["word/comments.xml"] = strToU8(serializeXml(doc));
}

export interface ReactionEdit {
  commentId: string;
  emoji: string;
  person: string;
  date: string;
}

/** Append emoji reactions to existing comments (in the Google-Docs plain-text form). */
function applyReactions(files: Record<string, Uint8Array>, reactions: ReactionEdit[]): void {
  if (!reactions.length || !files["word/comments.xml"]) return;
  const doc = new DOMParser().parseFromString(strFromU8(files["word/comments.xml"]), "application/xml");
  const byId = new Map<string, Element>();
  for (const c of Array.from(doc.getElementsByTagName("w:comment"))) {
    const id = c.getAttribute("w:id");
    if (id) byId.set(id, c);
  }
  for (const re of reactions) {
    const c = byId.get(re.commentId);
    if (!c) continue;
    const p = doc.createElementNS(W, "w:p");
    const r = doc.createElementNS(W, "w:r");
    const tx = doc.createElementNS(W, "w:t");
    tx.setAttribute("xml:space", "preserve");
    tx.textContent = `${re.person} a réagi avec ${re.emoji} à ${re.date}`;
    r.appendChild(tx);
    p.appendChild(r);
    c.appendChild(p);
  }
  files["word/comments.xml"] = strToU8(serializeXml(doc));
}

const W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
const REL_COMMENTS_EXT = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
const CT_COMMENTS_EXT = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml";

export interface ReplyEdit {
  id: string;
  paraId: string;
  parentParaId: string;
  author: string;
  date: string;
  text: string;
}

/** Get (or create + register) the commentsExtended.xml document. */
function getCommentsExtDoc(files: Record<string, Uint8Array>): Document {
  const existing = files["word/commentsExtended.xml"];
  if (existing) return new DOMParser().parseFromString(strFromU8(existing), "application/xml");
  const ct = files["[Content_Types].xml"];
  if (ct) {
    const d = new DOMParser().parseFromString(strFromU8(ct), "application/xml");
    if (!Array.from(d.getElementsByTagName("Override")).some((o) => o.getAttribute("PartName") === "/word/commentsExtended.xml")) {
      const ov = d.createElementNS(d.documentElement!.namespaceURI, "Override");
      ov.setAttribute("PartName", "/word/commentsExtended.xml");
      ov.setAttribute("ContentType", CT_COMMENTS_EXT);
      d.documentElement!.appendChild(ov);
      files["[Content_Types].xml"] = strToU8(serializeXml(d));
    }
  }
  const relsKey = "word/_rels/document.xml.rels";
  if (files[relsKey]) {
    const d = new DOMParser().parseFromString(strFromU8(files[relsKey]), "application/xml");
    if (!Array.from(d.getElementsByTagName("Relationship")).some((r) => r.getAttribute("Type") === REL_COMMENTS_EXT)) {
      let max = 0;
      for (const r of Array.from(d.getElementsByTagName("Relationship"))) {
        const m = /^rId(\d+)$/.exec(r.getAttribute("Id") ?? "");
        if (m) max = Math.max(max, Number(m[1]));
      }
      const rel = d.createElementNS(PKG, "Relationship");
      rel.setAttribute("Id", `rId${max + 1}`);
      rel.setAttribute("Type", REL_COMMENTS_EXT);
      rel.setAttribute("Target", "commentsExtended.xml");
      d.documentElement!.appendChild(rel);
      files[relsKey] = strToU8(serializeXml(d));
    }
  }
  return new DOMParser().parseFromString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx xmlns:w15="${W15}"></w15:commentsEx>`, "application/xml");
}

/** Add reply comments to comments.xml and thread them in commentsExtended.xml. */
function applyReplies(files: Record<string, Uint8Array>, replies: ReplyEdit[]): void {
  if (!replies.length) return;
  ensureCommentsRegistered(files);
  const cdoc = files["word/comments.xml"]
    ? new DOMParser().parseFromString(strFromU8(files["word/comments.xml"]), "application/xml")
    : new DOMParser().parseFromString(`<?xml version="1.0"?><w:comments xmlns:w="${W}"></w:comments>`, "application/xml");
  const croot = cdoc.getElementsByTagName("w:comments")[0] ?? cdoc.documentElement!;
  const edoc = getCommentsExtDoc(files);
  const eroot = edoc.getElementsByTagName("w15:commentsEx")[0] ?? edoc.documentElement!;
  for (const re of replies) {
    const c = cdoc.createElementNS(W, "w:comment");
    c.setAttributeNS(W, "w:id", re.id);
    c.setAttributeNS(W, "w:author", re.author);
    if (re.date) c.setAttributeNS(W, "w:date", re.date);
    const p = cdoc.createElementNS(W, "w:p");
    p.setAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml", "w14:paraId", re.paraId);
    const r = cdoc.createElementNS(W, "w:r");
    const tx = cdoc.createElementNS(W, "w:t");
    tx.setAttribute("xml:space", "preserve");
    tx.textContent = re.text;
    r.appendChild(tx);
    p.appendChild(r);
    c.appendChild(p);
    croot.appendChild(c);
    const ex = edoc.createElementNS(W15, "w15:commentEx");
    ex.setAttributeNS(W15, "w15:paraId", re.paraId);
    if (re.parentParaId) ex.setAttributeNS(W15, "w15:paraIdParent", re.parentParaId);
    ex.setAttributeNS(W15, "w15:done", "0");
    eroot.appendChild(ex);
  }
  files["word/comments.xml"] = strToU8(serializeXml(cdoc));
  files["word/commentsExtended.xml"] = strToU8(serializeXml(edoc));
}

/** Set w15:done for resolved threads in commentsExtended.xml. */
function applyDone(files: Record<string, Uint8Array>, done: Map<string, boolean>): void {
  if (!done.size) return;
  const edoc = getCommentsExtDoc(files);
  const eroot = edoc.getElementsByTagName("w15:commentsEx")[0] ?? edoc.documentElement!;
  const byPara = new Map<string, Element>();
  for (const ex of Array.from(edoc.getElementsByTagName("w15:commentEx"))) {
    const pid = ex.getAttribute("w15:paraId");
    if (pid) byPara.set(pid, ex);
  }
  for (const [paraId, value] of done) {
    if (!paraId) continue;
    let ex = byPara.get(paraId);
    if (!ex) {
      ex = edoc.createElementNS(W15, "w15:commentEx");
      ex.setAttributeNS(W15, "w15:paraId", paraId);
      eroot.appendChild(ex);
    }
    ex.setAttributeNS(W15, "w15:done", value ? "1" : "0");
  }
  files["word/commentsExtended.xml"] = strToU8(serializeXml(edoc));
}

/** Remove deleted comments from comments.xml and commentsExtended.xml. */
/** Rewrite an existing comment's body text in place. The first paragraph keeps its
    attributes (notably w14:paraId, which threading and resolved-state reference);
    extra paragraphs are dropped and the new text becomes plain runs, one per line. */
function applyEditedComments(files: Record<string, Uint8Array>, edited: { id: string; text: string }[]): void {
  if (!edited.length || !files["word/comments.xml"]) return;
  const cdoc = new DOMParser().parseFromString(strFromU8(files["word/comments.xml"]), "application/xml");
  const byId = new Map(edited.map((e) => [e.id, e.text]));
  for (const c of Array.from(cdoc.getElementsByTagName("w:comment"))) {
    const text = byId.get(c.getAttribute("w:id") ?? "");
    if (text == null) continue;
    const paras = Array.from(c.getElementsByTagName("w:p"));
    const first = paras[0];
    for (const p of paras.slice(1)) p.parentNode?.removeChild(p);
    const lines = text.split("\n");
    const fillPara = (p: Element, line: string) => {
      for (const child of Array.from(p.children)) if (child.tagName !== "w:pPr") p.removeChild(child);
      const r = cdoc.createElementNS(W, "w:r");
      const t = cdoc.createElementNS(W, "w:t");
      t.setAttribute("xml:space", "preserve");
      t.textContent = line;
      r.appendChild(t);
      p.appendChild(r);
    };
    if (first) fillPara(first, lines[0] ?? "");
    for (const line of lines.slice(1)) {
      const p = cdoc.createElementNS(W, "w:p");
      fillPara(p, line);
      c.appendChild(p);
    }
  }
  files["word/comments.xml"] = strToU8(serializeXml(cdoc));
}

function applyDeletedComments(files: Record<string, Uint8Array>, ids: string[]): void {
  if (!ids.length || !files["word/comments.xml"]) return;
  const cdoc = new DOMParser().parseFromString(strFromU8(files["word/comments.xml"]), "application/xml");
  const idSet = new Set(ids);
  const goneParaIds = new Set<string>();
  for (const c of Array.from(cdoc.getElementsByTagName("w:comment"))) {
    if (idSet.has(c.getAttribute("w:id") ?? "")) {
      for (const p of Array.from(c.getElementsByTagName("w:p"))) {
        const pid = p.getAttribute("w14:paraId");
        if (pid) goneParaIds.add(pid);
      }
      c.parentNode?.removeChild(c);
    }
  }
  files["word/comments.xml"] = strToU8(serializeXml(cdoc));
  const ext = files["word/commentsExtended.xml"];
  if (ext && goneParaIds.size) {
    const edoc = new DOMParser().parseFromString(strFromU8(ext), "application/xml");
    for (const ex of Array.from(edoc.getElementsByTagName("w15:commentEx"))) {
      if (goneParaIds.has(ex.getAttribute("w15:paraId") ?? "")) ex.parentNode?.removeChild(ex);
    }
    files["word/commentsExtended.xml"] = strToU8(serializeXml(edoc));
  }
}

/**
 * Rebuild a .docx from edited HTML, preserving every other part of the archive. Pass
 * `parts` to also write back edited header/footer parts, and `opts` for comment edits.
 */
/** Set a w:sectPr's page size, orientation, margins and columns (px -> twips), in place. Used for
    both the body-level section (Page setup) and an in-paragraph section break (per-section setup). */
function setSectPrGeom(doc: Document, sectPr: Element, g: { w: number; h: number; mt: number; mr: number; mb: number; ml: number; cols?: number; colGap?: number; vertical?: boolean; rtl?: boolean; pageBorder?: PageBorder; pageNumStart?: number; pageNumFormat?: string; lineNumbers?: boolean; lineNumberInterval?: number; lineNumberRestart?: string; lineNumberStart?: number; pageVAlign?: string } & SecExtras): void {
  const tw = (px: number): string => String(Math.round(px * 15));
  // CT_SectPr is a sequence, so a new child has to go in its schema position. Appending
  // instead put w:cols after w:docGrid and friends, which no document validates with.
  const child = (tag: string): Element => {
    let e = sectPr.getElementsByTagName(tag)[0];
    if (!e) { e = doc.createElementNS(W, tag); insertOrdered(e); }
    return e;
  };
  // Insert a new child in its CT_SectPr schema position (header/footer refs always lead).
  const insertOrdered = (el: Element): void => {
    const rank = SECTPR_ORDER.indexOf(el.tagName);
    for (const c of Array.from(sectPr.children)) {
      if (c.tagName === "w:headerReference" || c.tagName === "w:footerReference") continue;
      if (SECTPR_ORDER.indexOf(c.tagName) > rank) { sectPr.insertBefore(el, c); return; }
    }
    sectPr.appendChild(el);
  };
  const dropTag = (tag: string) => { for (const e of Array.from(sectPr.getElementsByTagName(tag))) e.parentNode!.removeChild(e); };
  // Page size + orientation (Word marks landscape explicitly when width > height).
  const pgSz = child("w:pgSz");
  pgSz.setAttributeNS(W, "w:w", tw(g.w));
  pgSz.setAttributeNS(W, "w:h", tw(g.h));
  if (g.w > g.h) pgSz.setAttributeNS(W, "w:orient", "landscape");
  else { pgSz.removeAttributeNS(W, "orient"); pgSz.removeAttribute("w:orient"); }
  // Margins.
  const pgMar = child("w:pgMar");
  pgMar.setAttributeNS(W, "w:top", tw(g.mt));
  pgMar.setAttributeNS(W, "w:right", tw(g.mr));
  pgMar.setAttributeNS(W, "w:bottom", tw(g.mb));
  pgMar.setAttributeNS(W, "w:left", tw(g.ml));
  // Header / footer distance and gutter (the schema requires header, footer and gutter on w:pgMar).
  pgMar.setAttributeNS(W, "w:header", tw(g.hdrDist ?? Number(pgMar.getAttribute("w:header") ?? 720) / 15));
  pgMar.setAttributeNS(W, "w:footer", tw(g.ftrDist ?? Number(pgMar.getAttribute("w:footer") ?? 720) / 15));
  pgMar.setAttributeNS(W, "w:gutter", tw(g.gutter ?? 0));
  // How the section starts (absent = a new page).
  dropTag("w:type");
  if (g.start && g.start !== "nextPage") child("w:type").setAttributeNS(W, "w:val", g.start);
  // Columns: count + gap, or unequal widths (w:col per column), and the separator line.
  const n = g.cols && g.cols > 1 ? g.cols : 1;
  const cols = child("w:cols");
  for (const c of Array.from(cols.getElementsByTagName("w:col"))) cols.removeChild(c);
  for (const a of ["w:num", "w:space", "w:equalWidth", "w:sep"]) { cols.removeAttribute(a); cols.removeAttributeNS(W, a.slice(2)); }
  cols.setAttributeNS(W, "w:num", String(n));
  if (n > 1 && g.colSep) cols.setAttributeNS(W, "w:sep", "1");
  if (n > 1 && g.colWidths?.length === n) {
    cols.setAttributeNS(W, "w:equalWidth", "0");
    g.colWidths.forEach((w, i) => {
      const c = doc.createElementNS(W, "w:col");
      c.setAttributeNS(W, "w:w", tw(w));
      if (i < n - 1) c.setAttributeNS(W, "w:space", tw(g.colSpaces?.[i] ?? g.colGap ?? 36));
      cols.appendChild(c);
    });
  } else {
    cols.setAttributeNS(W, "w:space", tw(g.colGap ?? 36));
    if (n > 1) cols.setAttributeNS(W, "w:equalWidth", "1");
  }
  // Page border (w:pgBorders): one uniform box on all four sides, inset from the page edge; remove
  // when cleared. px -> eighths of a point for w:sz; w:space is the edge offset in points (0..31).
  dropTag("w:pgBorders");
  if (g.pageBorder) {
    const pb = g.pageBorder;
    const pgBorders = doc.createElementNS(W, "w:pgBorders");
    pgBorders.setAttributeNS(W, "w:offsetFrom", "page");
    const sz = String(Math.max(2, Math.round(pb.widthPx * 6)));
    const space = String(Math.min(31, Math.max(0, Math.round(pb.spacePt ?? 24))));
    for (const side of ["top", "left", "bottom", "right"]) {
      const e = doc.createElementNS(W, `w:${side}`);
      e.setAttributeNS(W, "w:val", DOCX_BORDER_VAL[pb.style] ?? "single");
      e.setAttributeNS(W, "w:sz", sz);
      e.setAttributeNS(W, "w:space", space);
      e.setAttributeNS(W, "w:color", pb.color);
      pgBorders.appendChild(e);
    }
    insertOrdered(pgBorders);
  }
  // Page numbering (w:pgNumType): restart start and/or format; remove when neither is set.
  dropTag("w:pgNumType");
  if (g.pageNumStart != null || g.pageNumFormat) {
    const pn = doc.createElementNS(W, "w:pgNumType");
    if (g.pageNumStart != null) pn.setAttributeNS(W, "w:start", String(g.pageNumStart));
    if (g.pageNumFormat) pn.setAttributeNS(W, "w:fmt", g.pageNumFormat);
    insertOrdered(pn);
  }
  // Line numbering (w:lnNumType): countBy interval, restart mode, optional start; remove when off.
  dropTag("w:lnNumType");
  if (g.lineNumbers) {
    const ln = doc.createElementNS(W, "w:lnNumType");
    ln.setAttributeNS(W, "w:countBy", String(Math.max(1, Math.round(g.lineNumberInterval ?? 1))));
    ln.setAttributeNS(W, "w:restart", g.lineNumberRestart ?? "continuous");
    if (g.lineNumberStart != null) ln.setAttributeNS(W, "w:start", String(g.lineNumberStart));
    insertOrdered(ln);
  }
  // Page vertical alignment (w:vAlign): centre / both / bottom; remove for top (the default).
  dropTag("w:vAlign");
  if (g.pageVAlign && g.pageVAlign !== "top") {
    const va = doc.createElementNS(W, "w:vAlign");
    va.setAttributeNS(W, "w:val", g.pageVAlign);
    insertOrdered(va);
  }
  // Writing direction: vertical tategaki (w:textDirection tbRl) / horizontal RTL (w:bidi).
  dropTag("w:textDirection");
  dropTag("w:bidi");
  if (g.vertical) child("w:textDirection").setAttributeNS(W, "w:val", "tbRl");
  else if (g.rtl) child("w:bidi");
}

/** The section options beyond size, margins and columns, shared with the engine's SecGeom. */
type SecExtras = { start?: string; colSep?: boolean; colWidths?: number[]; colSpaces?: number[]; gutter?: number; hdrDist?: number; ftrDist?: number };

/** CT_SectPr child order (after the leading header/footer references), for schema-correct insertion. */
const SECTPR_ORDER = ["w:footnotePr", "w:endnotePr", "w:type", "w:pgSz", "w:pgMar", "w:paperSrc", "w:pgBorders", "w:lnNumType", "w:pgNumType", "w:cols", "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange"];

/** Mint a fresh header/footer part (word/<kind>N.xml) from HTML + a content-type override + a
    relationship in document.xml.rels (via ctx), returning the new relationship id. */
function mintHFPart(ctx: DocxCtx, kind: "header" | "footer", html: string): string | null {
  const isHeader = kind === "header";
  let n = 1;
  while (ctx.files[`word/${kind}${n}.xml`]) n++;
  const partPath = `word/${kind}${n}.xml`;
  const decls = Object.entries(NS_DECLS).map(([k, v]) => `${k}="${v}"`).join(" ");
  const partDoc = new DOMParser().parseFromString(`<${isHeader ? "w:hdr" : "w:ftr"} ${decls}></${isHeader ? "w:hdr" : "w:ftr"}>`, "application/xml");
  const container = partDoc.documentElement!;
  const relsDoc = new DOMParser().parseFromString(`<Relationships xmlns="${PKG}"></Relationships>`, "application/xml");
  const pctx: DocxCtx = { doc: partDoc, rels: relsDoc, relsAdded: false, nextRid: 1, nextRevId: 1, listIds: null, files: ctx.files };
  const htmlDoc = new DOMParser().parseFromString(html || "<p><br></p>", "text/html");
  for (const node of Array.from(htmlDoc.body.childNodes)) appendBlock(pctx, container, node);
  wrapContentControls(pctx, container);
  if (!container.firstChild) container.appendChild(partDoc.createElementNS(W, "w:p"));
  ctx.files[partPath] = strToU8(serializeXml(partDoc));
  if (pctx.relsAdded) ctx.files[`word/_rels/${kind}${n}.xml.rels`] = strToU8(serializeXml(relsDoc));
  ensureOverride(ctx.files, `/${partPath}`, isHeader ? CT_HEADER : CT_FOOTER);
  if (!ctx.rels) return null;
  const rid = `rId${ctx.nextRid++}`;
  const rel = ctx.rels.createElementNS(PKG, "Relationship");
  rel.setAttribute("Id", rid);
  rel.setAttribute("Type", isHeader ? REL_HEADER : REL_FOOTER);
  rel.setAttribute("Target", `${kind}${n}.xml`);
  ctx.rels.documentElement!.appendChild(rel);
  ctx.relsAdded = true;
  return rid;
}

/** Reconcile a section's default header/footer reference with its link state: a "new..." key mints
    a part and points at it; an existing key leaves the (stashed) ref in place; no key removes the
    default ref so the section links to the previous one. */
function applyHFRef(ctx: DocxCtx, sectPr: Element, role: "header" | "footer", key: string | null): void {
  const refTag = role === "header" ? "w:headerReference" : "w:footerReference";
  const removeDefault = () => {
    for (const r of Array.from(sectPr.getElementsByTagName(refTag))) {
      const ty = r.getAttributeNS(W, "type") ?? r.getAttribute("w:type") ?? "default";
      if (ty === "default") r.parentNode!.removeChild(r);
    }
  };
  if (!key) { removeDefault(); return; }
  if (!key.startsWith("new")) return; // existing part: its ref rides along on the stashed sectPr
  const rid = mintHFPart(ctx, role, ctx.sectionBandHtml?.get(key) ?? "<p><br></p>");
  if (!rid) return;
  removeDefault();
  const ref = ctx.doc.createElementNS(W, refTag);
  ref.setAttributeNS(W, "w:type", "default");
  ref.setAttributeNS(R, "r:id", rid);
  sectPr.insertBefore(ref, sectPr.firstChild);
}

/** Build a w:sectPr for an in-paragraph section break from the edited geometry JSON
    (data-rdoc-secbreak), merging onto the preserved original sectPr when there is one (so header
    refs, page borders, etc. survive) or a fresh next-page break otherwise. headerKey/footerKey
    carry the section's header/footer link state. */
function buildSectPr(ctx: DocxCtx, geomJson: string, stashedXml: string | null, headerKey: string | null, footerKey: string | null): Element | null {
  let g: { w: number; h: number; mt: number; mr: number; mb: number; ml: number; cols?: number; colGap?: number; vertical?: boolean; rtl?: boolean; pageBorder?: PageBorder; pageNumStart?: number; pageNumFormat?: string; lineNumbers?: boolean; lineNumberInterval?: number; lineNumberRestart?: string; lineNumberStart?: number; pageVAlign?: string } & SecExtras;
  try { g = JSON.parse(geomJson); } catch { return null; }
  let sectPr = stashedXml ? importPassthrough(ctx, stashedXml) : null;
  if (!sectPr || sectPr.tagName !== "w:sectPr") {
    sectPr = ctx.doc.createElementNS(W, "w:sectPr");
    const type = ctx.doc.createElementNS(W, "w:type");
    type.setAttributeNS(W, "w:val", "nextPage");
    sectPr.appendChild(type);
  }
  setSectPrGeom(ctx.doc, sectPr, g);
  applyHFRef(ctx, sectPr, "header", headerKey);
  applyHFRef(ctx, sectPr, "footer", footerKey);
  return sectPr;
}

/** Update the body section's page geometry (size, orientation, margins, columns) from the edited
    geometry. px -> twips. Only the trailing (body-level) sectPr is touched; in-paragraph section
    breaks are regenerated from their own data-rdoc-secbreak in makeParagraph. */
function applyPageMargins(files: Record<string, Uint8Array>, geometry: PageGeometry): void {
  const raw = files["word/document.xml"];
  if (!raw) return;
  const doc = new DOMParser().parseFromString(strFromU8(raw), "application/xml");
  const sectPr = Array.from(doc.getElementsByTagName("w:sectPr")).pop();
  if (!sectPr) return;
  setSectPrGeom(doc, sectPr, { w: geometry.widthPx, h: geometry.heightPx, mt: geometry.margin.top, mr: geometry.margin.right, mb: geometry.margin.bottom, ml: geometry.margin.left, cols: geometry.columns, colGap: geometry.columnGapPx, vertical: geometry.vertical, rtl: geometry.rtl, pageBorder: geometry.pageBorder, pageNumStart: geometry.pageNumStart, pageNumFormat: geometry.pageNumFormat, lineNumbers: geometry.lineNumbers, lineNumberInterval: geometry.lineNumberInterval, lineNumberRestart: geometry.lineNumberRestart, lineNumberStart: geometry.lineNumberStart, pageVAlign: geometry.pageVAlign, start: geometry.start, colSep: geometry.colSep, colWidths: geometry.colWidths, colSpaces: geometry.colSpaces, gutter: geometry.gutter, hdrDist: geometry.headerFromPx, ftrDist: geometry.footerFromPx });
  // Note number formats live on the section (and in settings.xml, below).
  for (const [tag, fmt] of [["w:footnotePr", geometry.noteFmt?.footnote], ["w:endnotePr", geometry.noteFmt?.endnote]] as const) setNoteFmt(doc, sectPr, tag, fmt, true);
  // The page colour: w:background, the first child of w:document.
  const root = doc.documentElement!;
  for (const b of Array.from(root.children).filter((c) => c.tagName === "w:background")) root.removeChild(b);
  if (geometry.pageColor) {
    const b = doc.createElementNS(W, "w:background");
    b.setAttributeNS(W, "w:color", geometry.pageColor);
    root.insertBefore(b, root.firstChild);
  }
  files["word/document.xml"] = strToU8(serializeXml(doc));
  applySettings(files, geometry);
}

/** Set (or clear) a note properties element's w:numFmt; `section` = a CT_FtnProps in a sectPr. */
function setNoteFmt(doc: Document, parent: Element, tag: string, fmt: string | undefined, section: boolean): void {
  let pr = Array.from(parent.children).find((c) => c.tagName === tag);
  const cur = pr ? Array.from(pr.children).find((c) => c.tagName === "w:numFmt") : undefined;
  if (!fmt) return; // unset keeps what the file had
  if (!pr) {
    pr = doc.createElementNS(W, tag);
    if (section) {
      // CT_SectPr: footnotePr, endnotePr come right after the header/footer references.
      const after = Array.from(parent.children).filter((c) => /^w:(headerReference|footerReference|footnotePr)$/.test(c.tagName)).pop();
      parent.insertBefore(pr, after ? after.nextSibling : parent.firstChild);
    } else insertSetting(parent, pr);
  }
  const nf = cur ?? doc.createElementNS(W, "w:numFmt");
  nf.setAttributeNS(W, "w:val", fmt);
  if (!cur) {
    const pos = Array.from(pr.children).find((c) => c.tagName === "w:pos");
    pr.insertBefore(nf, pos ? pos.nextSibling : pr.firstChild);
  }
}

/** CT_Settings children this writer may add, in schema order. */
const SETTINGS_ORDER = ["w:writeProtection", "w:view", "w:zoom", "w:removePersonalInformation", "w:removeDateAndTime", "w:doNotDisplayPageBoundaries", "w:displayBackgroundShape", "w:printPostScriptOverText", "w:printFractionalCharacterWidth", "w:printFormsData", "w:embedTrueTypeFonts", "w:embedSystemFonts", "w:saveSubsetFonts", "w:saveFormsData", "w:mirrorMargins", "w:alignBordersAndEdges", "w:bordersDoNotSurroundHeader", "w:bordersDoNotSurroundFooter", "w:gutterAtTop", "w:hideSpellingErrors", "w:hideGrammaticalErrors", "w:activeWritingStyle", "w:proofState", "w:formsDesign", "w:attachedTemplate", "w:linkStyles", "w:stylePaneFormatFilter", "w:stylePaneSortMethod", "w:documentType", "w:mailMerge", "w:revisionView", "w:trackRevisions", "w:doNotTrackMoves", "w:doNotTrackFormatting", "w:documentProtection", "w:autoFormatOverride", "w:styleLockTheme", "w:styleLockQFSet", "w:defaultTabStop", "w:autoHyphenation", "w:consecutiveHyphenLimit", "w:hyphenationZone", "w:doNotHyphenateCaps", "w:showEnvelope", "w:summaryLength", "w:clickAndTypeStyle", "w:defaultTableStyle", "w:evenAndOddHeaders", "w:bookFoldRevPrinting", "w:bookFoldPrinting", "w:bookFoldPrintingSheets", "w:drawingGridHorizontalSpacing", "w:drawingGridVerticalSpacing", "w:displayHorizontalDrawingGridEvery", "w:displayVerticalDrawingGridEvery", "w:doNotUseMarginsForDrawingGridOrigin", "w:drawingGridHorizontalOrigin", "w:drawingGridVerticalOrigin", "w:doNotShadeFormData", "w:noPunctuationKerning", "w:characterSpacingControl", "w:printTwoOnOne", "w:strictFirstAndLastChars", "w:noLineBreaksAfter", "w:noLineBreaksBefore", "w:savePreviewPicture", "w:doNotValidateAgainstSchema", "w:saveInvalidXml", "w:ignoreMixedContent", "w:alwaysShowPlaceholderText", "w:doNotDemarcateInvalidXml", "w:saveXmlDataOnly", "w:useXSLTWhenSaving", "w:saveThroughXslt", "w:showXMLTags", "w:alwaysMergeEmptyNamespace", "w:updateFields", "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat"];
function insertSetting(root: Element, el: Element): void {
  const rank = SETTINGS_ORDER.indexOf(el.tagName);
  // Settings this list does not name all follow w:compat in the schema.
  for (const c of Array.from(root.children)) {
    const r = SETTINGS_ORDER.indexOf(c.tagName);
    if (r > rank || r < 0) { root.insertBefore(el, c); return; }
  }
  root.appendChild(el);
}

/** Document-level page options in word/settings.xml: background display, mirror margins, note formats. */
function applySettings(files: Record<string, Uint8Array>, geometry: PageGeometry): void {
  const want = !!geometry.pageColor || !!geometry.mirrorMargins || !!geometry.noteFmt?.footnote || !!geometry.noteFmt?.endnote;
  if (!files["word/settings.xml"]) { if (!want) return; setEvenAndOddHeaders(files, true); setEvenAndOddHeaders(files, !!geometry.evenOdd); }
  const doc = new DOMParser().parseFromString(strFromU8(files["word/settings.xml"]!), "application/xml");
  const root = doc.documentElement;
  if (!root) return;
  const flag = (tag: string, on: boolean) => {
    const cur = Array.from(root.children).filter((c) => c.tagName === tag);
    if (!on) { for (const c of cur) root.removeChild(c); return; }
    if (!cur.length) insertSetting(root, doc.createElementNS(W, tag));
  };
  flag("w:displayBackgroundShape", !!geometry.pageColor);
  flag("w:mirrorMargins", !!geometry.mirrorMargins);
  setNoteFmt(doc, root, "w:footnotePr", geometry.noteFmt?.footnote, false);
  setNoteFmt(doc, root, "w:endnotePr", geometry.noteFmt?.endnote, false);
  files["word/settings.xml"] = strToU8(serializeXml(doc));
}

/** Add user-authored styles to word/styles.xml (creating + registering the part if absent),
    translating the CSS-like props back to a w:style's pPr/rPr. */
function addNewStyles(files: Record<string, Uint8Array>, styles: NewStyle[]): void {
  const key = "word/styles.xml";
  const created = !files[key];
  const doc = files[key]
    ? new DOMParser().parseFromString(strFromU8(files[key]!), "application/xml")
    : new DOMParser().parseFromString(`<w:styles xmlns:w="${W}"></w:styles>`, "application/xml");
  const root = doc.documentElement!;
  const el = (tag: string): Element => doc.createElementNS(W, tag);
  const valEl = (parent: Element, tag: string, val: string) => {
    const e = el(tag);
    e.setAttributeNS(W, "w:val", val);
    parent.appendChild(e);
  };
  const shd = (parent: Element, fill: string) => {
    const e = el("w:shd");
    e.setAttributeNS(W, "w:val", "clear");
    e.setAttributeNS(W, "w:color", "auto");
    e.setAttributeNS(W, "w:fill", fill);
    parent.appendChild(e);
  };
  // Find an existing w:style by id so editing replaces its formatting (keeping name/basedOn).
  const existingById = new Map<string, Element>();
  for (const st of Array.from(doc.getElementsByTagName("w:style"))) {
    const id = st.getAttributeNS(W, "styleId") ?? st.getAttribute("w:styleId");
    if (id) existingById.set(id, st);
  }
  // The style properties the dialog owns; on edit only these are re-derived, so the long tail
  // (tabs, keepNext, outline level, small caps, ...) the dialog does not model is preserved.
  const PPR_MODELED = new Set(["w:spacing", "w:ind", "w:jc", "w:shd", "w:pBdr", "w:tabs", "w:bidi"]);
  const SIDES = ["top", "right", "bottom", "left"] as const;
  const RPR_MODELED = new Set(["w:rFonts", "w:b", "w:i", "w:u", "w:strike", "w:color", "w:sz", "w:shd"]);
  const directChild = (parent: Element, tag: string): Element | undefined => Array.from(parent.children).find((c) => c.tagName === tag);
  const defaultParaId = Array.from(doc.getElementsByTagName("w:style")).find((st) => (st.getAttributeNS(W, "type") ?? st.getAttribute("w:type")) === "paragraph" && /^(1|true|on)$/.test(st.getAttributeNS(W, "default") ?? st.getAttribute("w:default") ?? ""))?.getAttributeNS(W, "styleId") ?? (existingById.has("Normal") ? "Normal" : "");
  for (const s of styles) {
    const c = s.css;
    const prev = existingById.get(s.id);
    const st = prev ?? el("w:style");
    if (!prev) {
      st.setAttributeNS(W, "w:type", s.kind === "paragraph" ? "paragraph" : "character");
      st.setAttributeNS(W, "w:styleId", s.id);
      valEl(st, "w:name", s.name);
    }
    else directChild(st, "w:name")?.setAttributeNS(W, "w:val", s.name); // renamed
    // Based on / next style, right after w:name in schema order; "" = the default paragraph style.
    for (const [tag, v] of [["w:basedOn", s.basedOn], ["w:next", s.next]] as const) {
      if (v === undefined || s.kind !== "paragraph") continue;
      const old = directChild(st, tag);
      if (old) st.removeChild(old);
      const id = v || defaultParaId;
      if (!id || id === s.id && tag === "w:basedOn") continue;
      const e = el(tag);
      e.setAttributeNS(W, "w:val", id);
      const after = tag === "w:next" ? directChild(st, "w:basedOn") ?? directChild(st, "w:aliases") ?? directChild(st, "w:name") : directChild(st, "w:aliases") ?? directChild(st, "w:name");
      st.insertBefore(e, after ? after.nextSibling : st.firstChild);
    }
    if (s.kind === "paragraph") {
      const hasBorder = SIDES.some((s) => parseCssBorder(c[`border-${s}`]));
      const styleTabs = wTabsEl(doc, c["--rdoc-tabstops"] ?? null);
      const hasPara = !!(c["margin-top"] || c["margin-bottom"] || c["line-height"] || c["margin-left"] || c["margin-right"] || c["text-indent"] || c["direction"] || JC_BY_ALIGN[c["text-align"] ?? ""] || /^[0-9a-f]{6}$/i.test((c["background-color"] ?? "").replace(/^#/, "")) || hasBorder || styleTabs);
      let pPr = directChild(st, "w:pPr");
      if (pPr || hasPara) {
        if (!pPr) { pPr = el("w:pPr"); st.insertBefore(pPr, st.firstChild); }
        for (const ch of Array.from(pPr.children)) if (PPR_MODELED.has(ch.tagName)) pPr.removeChild(ch); // re-derive only the modeled props
        if (c["direction"] === "rtl") pPr.appendChild(el("w:bidi"));
        const lh = (c["line-height"] ?? "").trim();
        if (c["margin-top"] || c["margin-bottom"] || lh) {
          const sp = el("w:spacing");
          if (c["margin-top"]) sp.setAttributeNS(W, "w:before", String(Math.round(parseFloat(c["margin-top"]) * 15)));
          if (c["margin-bottom"]) sp.setAttributeNS(W, "w:after", String(Math.round(parseFloat(c["margin-bottom"]) * 15)));
          if (/^[\d.]+px$/.test(lh)) {
            // An exact or at-least line height (--rdoc-line-rule) in px.
            sp.setAttributeNS(W, "w:line", String(Math.round(parseFloat(lh) * 15)));
            sp.setAttributeNS(W, "w:lineRule", c["--rdoc-line-rule"] === "atLeast" ? "atLeast" : "exact");
          } else if (parseFloat(lh) > 0) {
            sp.setAttributeNS(W, "w:line", String(Math.round(parseFloat(lh) * 240)));
            sp.setAttributeNS(W, "w:lineRule", "auto");
          }
          pPr.appendChild(sp);
        }
        const ti = parseFloat(c["text-indent"] ?? "") || 0;
        if (c["margin-left"] || c["margin-right"] || ti) {
          const ind = el("w:ind");
          if (c["margin-left"]) ind.setAttributeNS(W, "w:left", String(Math.round(parseFloat(c["margin-left"]) * 15)));
          if (c["margin-right"]) ind.setAttributeNS(W, "w:right", String(Math.round(parseFloat(c["margin-right"]) * 15)));
          if (ti > 0) ind.setAttributeNS(W, "w:firstLine", String(Math.round(ti * 15)));
          else if (ti < 0) ind.setAttributeNS(W, "w:hanging", String(Math.round(-ti * 15)));
          pPr.appendChild(ind);
        }
        const jc = JC_BY_ALIGN[c["text-align"] ?? ""];
        if (jc) valEl(pPr, "w:jc", jc);
        // paragraph borders (w:pBdr) come before w:shd in the pPr schema
        let pBdr: Element | undefined;
        for (const side of SIDES) {
          const b = parseCssBorder(c[`border-${side}`]);
          if (!b) continue;
          if (!pBdr) { pBdr = el("w:pBdr"); pPr.appendChild(pBdr); }
          const e = el(`w:${side}`);
          e.setAttributeNS(W, "w:val", DOCX_BORDER_VAL[b.style] ?? "single");
          e.setAttributeNS(W, "w:sz", String(Math.max(2, Math.round(b.px * 6))));
          e.setAttributeNS(W, "w:space", "1");
          e.setAttributeNS(W, "w:color", b.hex);
          pBdr.appendChild(e);
        }
        const pbg = (c["background-color"] ?? "").replace(/^#/, "");
        if (/^[0-9a-f]{6}$/i.test(pbg)) shd(pPr, pbg); // paragraph shading
        if (styleTabs) pPr.appendChild(styleTabs); // tab stops as part of the style
        // Schema order (Word refuses a pPr out of order); unknown children keep their place at the end.
        const rank = (e: Element) => { const i = PPR_ORDER.indexOf(e.tagName); return i < 0 ? PPR_ORDER.length : i; };
        for (const ch of Array.from(pPr.children).sort((x, y) => rank(x) - rank(y))) pPr.appendChild(ch);
        if (!pPr.childNodes.length) st.removeChild(pPr); // edited down to nothing
      }
    }
    {
      let rPr = directChild(st, "w:rPr");
      if (!rPr) { rPr = el("w:rPr"); st.appendChild(rPr); }
      for (const ch of Array.from(rPr.children)) if (RPR_MODELED.has(ch.tagName)) rPr.removeChild(ch); // re-derive only the modeled props
      const font = (c["font-family"] ?? "").replace(/['"]/g, "").split(",")[0]?.trim();
      if (font) {
        const rf = el("w:rFonts");
        rf.setAttributeNS(W, "w:ascii", font);
        rf.setAttributeNS(W, "w:hAnsi", font);
        rPr.appendChild(rf);
      }
      if (/bold|[6-9]00/.test(c["font-weight"] ?? "")) rPr.appendChild(el("w:b"));
      if (c["font-style"] === "italic") rPr.appendChild(el("w:i"));
      if (/underline/.test(c["text-decoration"] ?? "")) valEl(rPr, "w:u", "single");
      if (/line-through/.test(c["text-decoration"] ?? "")) rPr.appendChild(el("w:strike"));
      const color = (c["color"] ?? "").replace(/^#/, "");
      if (/^[0-9a-f]{6}$/i.test(color)) valEl(rPr, "w:color", color);
      if (c["font-size"]) valEl(rPr, "w:sz", String(Math.round(parseFloat(c["font-size"]) * 2)));
      if (s.kind === "character") {
        const cbg = (c["background-color"] ?? "").replace(/^#/, "");
        if (/^[0-9a-f]{6}$/i.test(cbg)) shd(rPr, cbg); // run shading (text background)
      }
      if (!rPr.childNodes.length) st.removeChild(rPr);
    }
    if (!prev) root.appendChild(st);
  }
  files[key] = strToU8(serializeXml(doc));
  if (created) registerStylesPart(files);
}

/** Declare word/styles.xml in [Content_Types].xml and the document rels (when newly created). */
function registerStylesPart(files: Record<string, Uint8Array>): void {
  const ct = files["[Content_Types].xml"];
  if (ct) {
    const d = new DOMParser().parseFromString(strFromU8(ct), "application/xml");
    if (!Array.from(d.getElementsByTagName("Override")).some((o) => o.getAttribute("PartName") === "/word/styles.xml")) {
      const ov = d.createElementNS(d.documentElement!.namespaceURI, "Override");
      ov.setAttribute("PartName", "/word/styles.xml");
      ov.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml");
      d.documentElement!.appendChild(ov);
      files["[Content_Types].xml"] = strToU8(serializeXml(d));
    }
  }
  const key = "word/_rels/document.xml.rels";
  const d = files[key]
    ? new DOMParser().parseFromString(strFromU8(files[key]!), "application/xml")
    : new DOMParser().parseFromString(`<Relationships xmlns="${PKG}"></Relationships>`, "application/xml");
  if (!Array.from(d.getElementsByTagName("Relationship")).some((r) => (r.getAttribute("Type") ?? "").endsWith("/styles"))) {
    let max = 0;
    for (const r of Array.from(d.getElementsByTagName("Relationship"))) {
      const m = /^rId(\d+)$/.exec(r.getAttribute("Id") ?? "");
      if (m) max = Math.max(max, Number(m[1]));
    }
    const rel = d.createElementNS(PKG, "Relationship");
    rel.setAttribute("Id", `rId${max + 1}`);
    rel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles");
    rel.setAttribute("Target", "styles.xml");
    d.documentElement!.appendChild(rel);
    files[key] = strToU8(serializeXml(d));
  }
}

type DocxOpts = { reactions?: ReactionEdit[]; replies?: ReplyEdit[]; done?: Map<string, boolean>; deletedComments?: string[]; edited?: { id: string; text: string }[]; pageGeometry?: PageGeometry; newStyles?: NewStyle[]; notes?: Note[]; docDefaults?: DocDefaultsEdit };

/** Store the editor's page-wide font/size as styles.xml docDefaults when they differ from what
    the file already resolves to (a new document has none), creating the part if absent. */
function applyDocDefaults(files: Record<string, Uint8Array>, want: DocDefaultsEdit): void {
  const have = readDocDefaults(files);
  const font = want.font && want.font !== have.font ? want.font : undefined;
  const size = want.sizeHalfPt && want.sizeHalfPt !== have.sizeHalfPt ? want.sizeHalfPt : undefined;
  if (!font && !size) return;
  const key = "word/styles.xml";
  const created = !files[key];
  const doc = new DOMParser().parseFromString(created ? `<w:styles xmlns:w="${W}"></w:styles>` : strFromU8(files[key]!), "application/xml");
  const root = doc.documentElement!;
  const kid = (parent: Element, tag: string, first = false): Element => {
    let e = Array.from(parent.children).find((c) => c.tagName === tag);
    if (!e) {
      e = doc.createElementNS(W, tag);
      if (first) parent.insertBefore(e, parent.firstChild);
      else parent.appendChild(e);
    }
    return e;
  };
  const rPr = kid(kid(kid(root, "w:docDefaults", true), "w:rPrDefault", true), "w:rPr");
  // The default paragraph style overrides docDefaults, so a value it sets is changed there.
  const normal = Array.from(root.children).find((c) => c.tagName === "w:style" && (c.getAttribute("w:type") ?? "paragraph") === "paragraph" && /^(1|true)$/.test(c.getAttribute("w:default") ?? ""));
  const nRPr = normal ? Array.from(normal.children).find((c) => c.tagName === "w:rPr") : undefined;
  if (font) {
    const nrf = nRPr && Array.from(nRPr.children).find((c) => c.tagName === "w:rFonts");
    const rf = nrf && (nrf.getAttribute("w:ascii") || nrf.getAttribute("w:asciiTheme")) ? nrf : kid(rPr, "w:rFonts", true);
    for (const a of ["w:asciiTheme", "w:hAnsiTheme"]) rf.removeAttribute(a);
    rf.setAttributeNS(W, "w:ascii", font);
    rf.setAttributeNS(W, "w:hAnsi", font);
    if (!rf.getAttribute("w:cs") && !rf.getAttribute("w:cstheme")) rf.setAttributeNS(W, "w:cs", font);
  }
  if (size) {
    const target = nRPr && Array.from(nRPr.children).some((c) => c.tagName === "w:sz") ? nRPr : rPr;
    for (const tag of ["w:sz", "w:szCs"]) {
      let e = Array.from(target.children).find((c) => c.tagName === tag);
      if (!e) insertInOrder(target, (e = doc.createElementNS(W, tag)), RPR_ORDER);
      e.setAttributeNS(W, "w:val", String(size));
    }
  }
  files[key] = strToU8(serializeXml(doc));
  if (created) registerStylesPart(files);
}

const REL_SETTINGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
const CT_SETTINGS = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";

/** Give a settings.xml this save minted Word's defaults (tab stop, compatibility mode), and list
    the separator notes in footnotePr / endnotePr as Word does (ECMA-376 17.11.11, 17.11.4). */
function ensureSettingsDefaults(files: Record<string, Uint8Array>, hadSettings: boolean): void {
  const key = "word/settings.xml";
  const seps = (part: string) => {
    const xml = files[`word/${part}.xml`];
    if (!xml) return [];
    const doc = new DOMParser().parseFromString(strFromU8(xml), "application/xml");
    return Array.from(doc.documentElement?.children ?? []).filter((n) => /^(separator|continuationSeparator|continuationNotice)$/.test(n.getAttribute("w:type") ?? "")).map((n) => n.getAttribute("w:id") ?? "").filter(Boolean);
  };
  const fn = seps("footnotes"), en = seps("endnotes");
  if (hadSettings && !fn.length && !en.length) return;
  if (!files[key]) {
    files[key] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W}"></w:settings>`);
    ensureOverride(files, "/word/settings.xml", CT_SETTINGS);
    addDocRel(files, REL_SETTINGS, "settings.xml");
  }
  const doc = new DOMParser().parseFromString(strFromU8(files[key]!), "application/xml");
  const root = doc.documentElement;
  if (!root) return;
  const child = (parent: Element, tag: string) => Array.from(parent.children).find((c) => c.tagName === tag);
  const add = (tag: string, val?: string) => {
    if (child(root, tag)) return;
    const e = doc.createElementNS(W, tag);
    if (val) e.setAttributeNS(W, "w:val", val);
    insertSetting(root, e);
  };
  if (!hadSettings) {
    add("w:defaultTabStop", "720");
    add("w:characterSpacingControl", "doNotCompress");
    if (!child(root, "w:compat")) {
      const compat = doc.createElementNS(W, "w:compat");
      const cs = doc.createElementNS(W, "w:compatSetting");
      cs.setAttributeNS(W, "w:name", "compatibilityMode");
      cs.setAttributeNS(W, "w:uri", "http://schemas.microsoft.com/office/word");
      cs.setAttributeNS(W, "w:val", "15");
      compat.appendChild(cs);
      insertSetting(root, compat);
    }
  }
  for (const [tag, ref, ids] of [["w:footnotePr", "w:footnote", fn], ["w:endnotePr", "w:endnote", en]] as const) {
    if (!ids.length) continue;
    let pr = child(root, tag);
    if (!pr) insertSetting(root, (pr = doc.createElementNS(W, tag)));
    const have = new Set(Array.from(pr.children).filter((c) => c.tagName === ref).map((c) => c.getAttribute("w:id")));
    for (const id of ids) {
      if (have.has(id)) continue;
      const e = doc.createElementNS(W, ref);
      e.setAttributeNS(W, "w:id", id);
      pr.appendChild(e); // CT_FtnDocProps: the separator refs come last
    }
  }
  files[key] = strToU8(serializeXml(doc));
}

/** Define every style the saved parts use but styles.xml lacks (minting the part with Word's
    base styles when absent): Word shows an undefined pStyle as plain Normal text. */
function ensureStyleDefinitions(files: Record<string, Uint8Array>): void {
  const used = new Map<string, "paragraph" | "character" | "table">();
  const TYPE = { pStyle: "paragraph", rStyle: "character", tblStyle: "table" } as const;
  for (const [path, bytes] of Object.entries(files)) {
    if (!/^word\/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$/.test(path)) continue;
    for (const m of strFromU8(bytes).matchAll(/<w:(pStyle|rStyle|tblStyle)\b[^>]*?\bw:val="([^"]+)"/g)) if (!used.has(m[2]!)) used.set(m[2]!, TYPE[m[1] as keyof typeof TYPE]);
  }
  const key = "word/styles.xml";
  const created = !files[key];
  if (!created && !used.size) return;
  const doc = new DOMParser().parseFromString(created ? `<w:styles xmlns:w="${W}"></w:styles>` : strFromU8(files[key]!), "application/xml");
  const root = doc.documentElement;
  if (!root || root.tagName !== "w:styles") return;
  const ids = new Set<string>(), names = new Set<string>();
  let normalId = "";
  for (const st of Array.from(root.children).filter((c) => c.tagName === "w:style")) {
    const id = st.getAttribute("w:styleId") ?? "";
    ids.add(id);
    names.add((Array.from(st.children).find((c) => c.tagName === "w:name")?.getAttribute("w:val") ?? "").toLowerCase());
    if (!normalId && (st.getAttribute("w:type") ?? "paragraph") === "paragraph" && /^(1|true|on)$/.test(st.getAttribute("w:default") ?? "")) normalId = id;
  }
  const want: { id: string; isDefault?: boolean }[] = [];
  if (created) {
    if (!Array.from(root.children).some((c) => c.tagName === "w:docDefaults")) root.insertBefore(new DOMParser().parseFromString(`<w:docDefaults xmlns:w="${W}"><w:rPrDefault><w:rPr/></w:rPrDefault><w:pPrDefault/></w:docDefaults>`, "application/xml").documentElement!, root.firstChild);
    for (const id of ["Normal", "DefaultParagraphFont", "TableNormal", "NoList"]) want.push({ id, isDefault: true });
    normalId = "Normal";
  } else if (!normalId && ids.has("Normal")) normalId = "Normal";
  if (!normalId && used.size) { want.push({ id: "Normal", isDefault: true }); normalId = "Normal"; }
  // A built-in's basedOn (TOC Heading on Heading 1, Table Grid on Normal Table) is defined too.
  const queue = [...used.keys()];
  for (let i = 0; i < queue.length; i++) {
    const id = queue[i]!;
    if (ids.has(id) || want.some((w) => w.id === id)) continue;
    want.push({ id });
    const base = /<w:basedOn w:val="([^"]+)"/.exec(BUILTIN_STYLES[id]?.body ?? "")?.[1];
    if (base && base !== "Normal") queue.push(base);
    if (BUILTIN_STYLES[id]?.type === "character" && !ids.has("DefaultParagraphFont")) queue.push("DefaultParagraphFont");
  }
  for (const { id, isDefault } of want) {
    if (ids.has(id)) continue;
    const b = BUILTIN_STYLES[id];
    // An unknown id gets a bare definition under its own name; a taken name is left alone.
    const name = (b?.name ?? id).toLowerCase();
    if (names.has(name)) continue;
    const type = b?.type ?? used.get(id) ?? "paragraph";
    const xml = builtinStyleXml(id, normalId, isDefault) ?? `<w:style w:type="${type}" w:customStyle="1" w:styleId="${escapeXmlAttr(id)}"><w:name w:val="${escapeXmlAttr(id)}"/>${type === "paragraph" && normalId ? `<w:basedOn w:val="${normalId}"/>` : ""}<w:qFormat/></w:style>`;
    root.appendChild(doc.importNode(new DOMParser().parseFromString(xml.replace("<w:style ", `<w:style xmlns:w="${W}" `), "application/xml").documentElement!, true));
    ids.add(id);
    names.add(name);
  }
  if (!created && !want.length) return;
  files[key] = strToU8(serializeXml(doc));
  if (created) registerStylesPart(files);
}
const escapeXmlAttr = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

// Rebuild the .docx part map from the edited HTML, editing only the parts that changed and
// keeping every other entry byte-for-byte. The caller compresses the result (sync or on a
// worker). Splitting this from the zip lets htmlToDocx and htmlToDocxAsync share it.
function buildDocxFiles(html: string, original: Uint8Array, parts?: { path: string; html: string }[], opts?: DocxOpts): Record<string, Uint8Array> {
  const files = unzipSync(original);
  const hadSettings = !!files["word/settings.xml"];
  rawBlocks = [];
  // Per-section header/footer HTML by key, so buildSectPr can mint a new part for an unlinked
  // section while rebuilding the body.
  const bandHtml = new Map<string, string>();
  for (const p of parts ?? []) bandHtml.set(p.path, p.html);
  rebuildPart(files, "word/document.xml", html, bandHtml);
  // A new chart takes its colours from the theme: give a theme-less package Word's default one.
  if (html.includes("data-chart-new")) ensureTheme(files);
  if (opts?.newStyles?.length) addNewStyles(files, opts.newStyles);
  if (opts?.docDefaults) applyDocDefaults(files, opts.docDefaults);
  // First/even variant parts created in-editor arrive as "header:first" / "footer:even" sentinels;
  // hold them out of the generic loop and mint them with their typed reference in applyHFVariants.
  const hfVariants = new Map<string, string>();
  for (const p of parts ?? []) {
    if (/^new(header|footer):/.test(p.path)) continue; // an unlinked section's part: minted in buildSectPr
    if (/^(header|footer):(first|even)$/.test(p.path)) { hfVariants.set(p.path, p.html); continue; }
    // "header" / "footer" are sentinels for a band created in-editor (no existing part).
    if (p.path === "header" || p.path === "footer") createHeaderFooterPart(files, p.path, p.html);
    else rebuildPart(files, p.path, p.html);
  }
  if (opts?.notes) { rebuildNotes(files, "footnotes", "footnote", opts.notes); rebuildNotes(files, "endnotes", "endnote", opts.notes); }
  applyNewComments(files, html);
  applyEditedComments(files, opts?.edited ?? []);
  applyReactions(files, opts?.reactions ?? []);
  applyReplies(files, opts?.replies ?? []);
  applyDone(files, opts?.done ?? new Map());
  applyDeletedComments(files, opts?.deletedComments ?? []);
  if (opts?.pageGeometry) { applyPageMargins(files, opts.pageGeometry); applyHFVariants(files, opts.pageGeometry, hfVariants); }
  if (rawBlocks.length && files["word/document.xml"]) {
    const raws = rawBlocks;
    files["word/document.xml"] = strToU8(strFromU8(files["word/document.xml"]).replace(/<!--rdoc-raw:(\d+)-->/g, (m, i: string) => raws[Number(i)] ?? m));
  }
  rawBlocks = [];
  ensureSettingsDefaults(files, hadSettings);
  ensureStyleDefinitions(files);
  return files;
}
// Over-deep tables of the body being written, kept as text (see cutDeepTables).
let rawBlocks: string[] = [];

export function htmlToDocx(html: string, original: Uint8Array, parts?: { path: string; html: string }[], opts?: DocxOpts): Uint8Array {
  return zipSync(buildDocxFiles(html, original, parts, opts));
}

// Same output as htmlToDocx, but the zip runs off the main thread (used by getBytes on save).
export function htmlToDocxAsync(html: string, original: Uint8Array, parts?: { path: string; html: string }[], opts?: DocxOpts): Promise<Uint8Array> {
  return zipAsync(buildDocxFiles(html, original, parts, opts));
}

