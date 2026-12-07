// A carried .doc shape or text box (its FSPA + OfficeArt container, [MS-ODRAW]) as the editor's
// shape markup (.docx-shape), so the shape bar edits it as it edits a .docx shape. The source
// bytes ride along (data-doc-shape); the writer keeps them while the shape is untouched.
import { bytesToBase64 } from "../../core/util";
import { geomSvg, type Look } from "../docx/shapes";
import { HEADS, HEAD_SIZE, SPT, bool, color, readShape } from "./shapes";
import { docAdjust } from "./shape-adjust";

/** MSOSPT of a text box with no outline of its own: drawn as a plain box. */
export const SPT_TEXTBOX = 202;
const LINE_RE = /^(line|straightConnector1|bentConnector\d|curvedConnector\d|arc)$/;
const r2 = (n: number) => Math.round(n * 100) / 100;

/** The FSPA + shape container of a carried drawing, split; null when it is not one shape. */
export function splitRaw(raw: Uint8Array): { fspa: DataView; c: Uint8Array } | null {
  if (raw.length < 26 + 8) return null;
  const dv = new DataView(raw.buffer, raw.byteOffset, raw.byteLength);
  if (dv.getUint16(26 + 2, true) !== 0xf004) return null;
  const end = 26 + 8 + dv.getUint32(26 + 4, true);
  if (end > raw.length) return null;
  return { fspa: new DataView(raw.buffer, raw.byteOffset, 26), c: raw.subarray(26, end) };
}

// A minimal stand-in for the spPr element geomSvg reads: tag names, attributes, children.
type El = { tagName: string; children: El[]; getAttribute(n: string): string | null };
const el = (tagName: string, attrs: Record<string, string> = {}, children: El[] = []): El => ({ tagName, children, getAttribute: (n) => attrs[n] ?? null });

/** An arrowhead as "type width length" (data-shape-head / -tail), or "" for none. */
const headAttr = (t: number | undefined, w: number | undefined, l: number | undefined): string =>
  t && HEADS[t] ? `${HEADS[t]} ${HEAD_SIZE[w ?? 1] ?? "med"} ${HEAD_SIZE[l ?? 1] ?? "med"}` : "";

/** An spPr for a preset with its line ends, flips and adjust values, as the outline drawing reads it. */
export function presetSpPr(prst: string, head: string, tail: string, flipH: boolean, flipV: boolean, adj: Record<string, string> = {}): El {
  const end = (tag: string, v: string) => { const [type, w, len] = v.split(" "); return el(tag, { type: type!, w: w ?? "med", len: len ?? "med" }); };
  const ln = el("a:ln", {}, [...(head ? [end("a:headEnd", head)] : []), ...(tail ? [end("a:tailEnd", tail)] : [])]);
  const gds = Object.entries(adj).map(([name, fmla]) => el("a:gd", { name, fmla }));
  const kids = [el("a:prstGeom", { prst }, [el("a:avLst", {}, gds)]), ln];
  if (flipH || flipV) kids.unshift(el("a:xfrm", { ...(flipH ? { flipH: "1" } : {}), ...(flipV ? { flipV: "1" } : {}) }));
  return el("wps:spPr", {}, kids);
}

// Text box block HTML as spans inside the shape (the shape sits in a paragraph): the class a
// block had rides as data-tb-class, as the .docx reader does it.
const BLOCK_RE = /<(\/?)(p|h[1-6]|ul|ol|li|table|thead|tbody|tr|td|th|div|figure|blockquote|pre)\b([^>]*)>/gi;
export function inlineBlocks(html: string): string {
  return html.replace(BLOCK_RE, (_m, close: string, tag: string, attrs: string) =>
    close ? "</span>" : `<span class="docx-tb-${tag.toLowerCase()}"${attrs.replace(/\sclass="/, ' data-tb-class="')}>`);
}

export interface DocShapeOpts {
  /** The text box story's block HTML, when the shape holds text. */
  text?: string;
  /** Laid out in line with the text (in a SHAPE field's result). */
  inline?: boolean;
  /** Its place in the drawing order (later on top). */
  z: number;
  /** The text column's width in px, to tell a wrapped shape's alignment from its offset. */
  colW?: number;
  /** The left margin in px, to bring a page-relative offset into the column. */
  marginL?: number;
}

/** The shape markup of a carried single shape, or null when it is not one the editor can edit
 *  (a group, a picture, a custom outline). */
export function docShapeHtml(raw: Uint8Array, o: DocShapeOpts): string | null {
  const parts = splitRaw(raw);
  if (!parts) return null;
  const s = readShape(parts.c);
  if (!s) return null;
  const isBox = s.spt === SPT_TEXTBOX;
  const prst = isBox ? undefined : SPT[s.spt];
  if (!isBox && !prst) return null;
  if (s.props.has(0x0104) || s.props.has(0x0186)) return null; // a picture or picture fill
  const { fspa } = parts;
  const xl = fspa.getInt32(4, true), yt = fspa.getInt32(8, true), xr = fspa.getInt32(12, true), yb = fspa.getInt32(16, true);
  const rot = ((s.props.get(0x0004) ?? 0) | 0) / 65536;
  // Turned by 45 to 135 degrees (or 225 to 315), Word stores the anchor turned a quarter.
  const turn = ((rot % 360) + 360) % 360, quarter = (turn >= 45 && turn < 135) || (turn >= 225 && turn < 315);
  const rw = Math.max(0, (xr - xl) / 15), rh = Math.max(0, (yb - yt) / 15);
  const w = r2(quarter ? rh : rw), h = r2(quarter ? rw : rh);
  const left = quarter ? xl / 15 + (rw - rh) / 2 : xl / 15, top = quarter ? yt / 15 + (rh - rw) / 2 : yt / 15;
  const isLine = !!prst && LINE_RE.test(prst);

  const look: Look = {};
  if (!isLine && bool(s, 0x1bf, 4, true)) look.fill = color(s.props.get(0x181), "#ffffff")?.slice(1);
  if (bool(s, 0x1ff, 3, true)) {
    look.line = color(s.props.get(0x1c0), "#000000")?.slice(1);
    look.lineW = r2(Math.max(0.5, (s.props.get(0x1cb) ?? 9525) / 9525));
  }
  const head = headAttr(s.props.get(0x1d0), s.props.get(0x1d2), s.props.get(0x1d3));
  const tail = headAttr(s.props.get(0x1d1), s.props.get(0x1d4), s.props.get(0x1d5));
  // Its adjust values as the preset's guides, so it draws as Word draws it and gets its handles.
  const adj = isBox ? undefined : docAdjust(s.spt, s.props, w, h);
  const geom = prst ? geomSvg(presetSpPr(prst, head, tail, s.flipH, s.flipV, adj) as unknown as Element, w, h, look) : undefined;
  if (!geom && (prst === "ellipse" || prst === "flowChartConnector")) look.radius = "50%";
  else if (!geom && (prst === "roundRect" || prst === "flowChartAlternateProcess")) look.radius = "16.7%";

  // Fill transparency (fillOpacity, 16.16) and dashes (lineDashing: 2 and 5 are dots).
  const op = s.props.get(0x182);
  if (look.fill && op !== undefined && op < 0x10000) look.alpha = Math.round((op / 65536) * 100) / 100;
  const dashing = s.props.get(0x1ce) ?? 0;
  if (dashing) look.dash = dashing === 2 || dashing === 5 ? "dotted" : "dashed";
  const css = [`width:${w}px`, `height:${h}px`];
  if (look.fill) css.push(look.alpha !== undefined ? `background-color:rgba(${[0, 2, 4].map((i) => parseInt(look.fill!.slice(i, i + 2), 16)).join(", ")}, ${look.alpha})` : `background-color:#${look.fill}`);
  if (look.line) css.push(`border:${look.lineW}px ${look.dash ?? "solid"} #${look.line}`);
  if (look.radius) css.push(`border-radius:${look.radius}`);
  if (rot) css.push(`transform:rotate(${r2(rot)}deg)`, `--rdoc-rot:${r2(rot)}deg`);

  let body = "";
  // A shape read without text still gets an (empty) body, so text can be typed into it.
  if (o.text !== undefined || !isLine) {
    // Insets (EMU; Word's defaults 0.1" across, 0.05" down) and the text's vertical anchor.
    const ins = (id: number, d: number) => r2((s.props.get(id) ?? d) / 9525);
    const bcss = [`padding:${ins(0x82, 45720)}px ${ins(0x83, 91440)}px ${ins(0x84, 45720)}px ${ins(0x81, 91440)}px`];
    const anchor = s.props.get(0x87) ?? 0;
    if (anchor === 1 || anchor === 4 || anchor === 6 || anchor === 8) bcss.push("justify-content:center");
    else if (anchor === 2 || anchor === 5 || anchor === 7 || anchor === 9) bcss.push("justify-content:flex-end");
    body = `<span class="docx-shape-body" contenteditable="true" style="${bcss.join(";")}">${inlineBlocks(o.text ?? "") || `<span class="docx-tb-p"${isBox ? "" : ' style="text-align:center"'}><br></span>`}</span>`;
  }

  const attrs: string[] = [`data-doc-shape="${bytesToBase64(raw)}"`];
  if (prst) attrs.push(`data-shape-prst="${prst}"`);
  if (adj) attrs.push(`data-shape-adj="${JSON.stringify(adj).replace(/"/g, "&quot;")}"`);
  if (head) attrs.push(`data-shape-head="${head}"`);
  if (tail) attrs.push(`data-shape-tail="${tail}"`);
  if (s.flipH || s.flipV) attrs.push(`data-shape-flip="${s.flipH ? "h" : ""}${s.flipV ? "v" : ""}"`);
  attrs.push(...placeAttrs(fspa, s.props, w, left, top, o));
  return `<span class="docx-shape" contenteditable="false" ${attrs.join(" ")}><span class="docx-shape-box"${geom ? " data-geom" : ""} style="${css.join(";")}">${geom ?? ""}${body}</span></span>`;
}

/** A drawing the editor cannot paint (a group, a picture shape, a custom outline) as shape
 *  markup all the same, drawn by `svg`: it moves, sizes, wraps and deletes like a shape. */
export function docArtHtml(raw: Uint8Array, svg: string, o: DocShapeOpts): string | null {
  if (raw.length < 26 + 8) return null;
  const fspa = new DataView(raw.buffer, raw.byteOffset, 26);
  const xl = fspa.getInt32(4, true), yt = fspa.getInt32(8, true);
  const w = r2(Math.max(1, (fspa.getInt32(12, true) - xl) / 15)), h = r2(Math.max(1, (fspa.getInt32(16, true) - yt) / 15));
  const art = svg.replace(/^<svg\b([^>]*?) style="[^"]*"/, "<svg$1");
  const attrs = [`data-doc-shape="${bytesToBase64(raw)}"`, 'data-doc-art="1"', ...placeAttrs(fspa, new Map(), w, xl / 15, yt / 15, o)];
  return `<span class="docx-shape" contenteditable="false" ${attrs.join(" ")}><span class="docx-shape-box" style="width:${w}px;height:${h}px"><span class="rdoc-shape-art">${art}</span></span></span>`;
}

/** Where a shape sits: in line, or wrapped (aligned across the column), or floating from
 *  its references (posrelh / posrelv when set, else the FSPA's bx / by). */
function placeAttrs(fspa: DataView, props: Map<number, number>, w: number, left: number, top: number, o: DocShapeOpts): string[] {
  const fl = fspa.getUint16(20, true);
  const attrs: string[] = [];
  if (o.inline) attrs.push('data-doc-inline="1"');
  else {
    // FSPA wr: 1 no text beside, 3 no wrap (in front of or behind the text), 4 / 5 tight, else square.
    const wr = (fl >> 5) & 0xf;
    const wrap = wr === 1 ? "topbottom" : wr === 3 ? ((fl & 0x4000) !== 0 ? "behind" : "front") : wr === 4 || wr === 5 ? "tight" : "square";
    const x = r2(left), y = r2(top);
    const bx = props.get(0x390) ?? (fl >> 1) & 3, by = props.get(0x392) ?? (fl >> 3) & 3;
    let align = "left";
    if (wrap !== "behind" && wrap !== "front" && o.colW) {
      const mid = (x - (bx === 1 ? o.marginL ?? 0 : 0) + w / 2) / o.colW;
      align = mid > 0.66 ? "right" : mid > 0.34 ? "center" : "left";
    }
    attrs.push(`data-shape-wrap="${wrap}"`, `data-shape-align="${align}"`, `data-shape-z="${o.z}"`);
    if (wrap === "behind" || wrap === "front") {
      // References: posrelh / posrelv when set, else the FSPA's bx / by (0 margin, 1 page, 2 column or paragraph).
      const relv = by === 1 ? "page" : by === 0 ? "margin" : "para";
      attrs.push(`data-shape-relh="${bx === 1 ? "page" : "margin"}"`, `data-shape-relv="${relv}"`, `data-shape-x="${x}"`, `data-shape-y="${y}"`, `style="left:${x}px;top:${y}px"`);
    }
  }
  return attrs;
}
