// Floating-image layout for docx: the bridge between a wp:drawing's wrap/position and the
// format-agnostic ImageLayout the editor records on an <img>. The reader calls readLayout to
// set the data attrs; the writer calls makeContainer to build the right wp:inline or wp:anchor
// around the picture's a:graphic. The shared ImageLayout type / data-attr reader live in core.
import { NS_DECLS } from "./shared";
import type { FloatRef, ImageLayout, ImageWrap } from "../../core/types";

const WP_NS = NS_DECLS["xmlns:wp"]!;

export const EMU_PER_PX = 9525;
const pxToEmu = (px: number): number => Math.round(px * EMU_PER_PX);
const emuToPx = (v: string | null | undefined): number => {
  const n = v ? Number(v) : NaN;
  return Number.isFinite(n) ? Math.round(n / EMU_PER_PX) : 0;
};

/** Read a drawing-bearing run's floating layout, or null when it is inline (no wp:anchor). */
export function readLayout(run: Element): ImageLayout | null {
  const anchor = run.getElementsByTagName("wp:anchor")[0];
  if (!anchor) return null;
  const behind = anchor.getAttribute("behindDoc") === "1";
  let wrap: ImageWrap;
  if (run.getElementsByTagName("wp:wrapTopAndBottom")[0]) wrap = "topbottom";
  else if (run.getElementsByTagName("wp:wrapSquare")[0]) wrap = "square";
  else if (run.getElementsByTagName("wp:wrapTight")[0] || run.getElementsByTagName("wp:wrapThrough")[0]) wrap = "tight";
  else wrap = behind ? "behind" : "front"; // wp:wrapNone (or none declared)
  const posH = anchor.getElementsByTagName("wp:positionH")[0];
  const posV = anchor.getElementsByTagName("wp:positionV")[0];
  const alignH = posH?.getElementsByTagName("wp:align")[0]?.textContent?.trim();
  const align = alignH === "right" || alignH === "center" ? alignH : "left";
  const x = emuToPx(posH?.getElementsByTagName("wp:posOffset")[0]?.textContent);
  const y = emuToPx(posV?.getElementsByTagName("wp:posOffset")[0]?.textContent);
  const hasDist = ["distT", "distR", "distB", "distL"].some((a) => anchor.hasAttribute(a));
  const dist = hasDist
    ? { t: emuToPx(anchor.getAttribute("distT")), r: emuToPx(anchor.getAttribute("distR")), b: emuToPx(anchor.getAttribute("distB")), l: emuToPx(anchor.getAttribute("distL")) }
    : undefined;
  // A wrapped image axis positioned by posOffset (not wp:align) keeps that exact offset on save;
  // each axis is independent (a square image is commonly aligned in H but offset in V).
  const wrapped = wrap !== "behind" && wrap !== "front";
  const absX = wrapped && !!posH?.getElementsByTagName("wp:posOffset")[0] && !posH.getElementsByTagName("wp:align")[0] ? true : undefined;
  const absY = wrapped && !!posV?.getElementsByTagName("wp:posOffset")[0] && !posV.getElementsByTagName("wp:align")[0] ? true : undefined;
  const z = Number(anchor.getAttribute("relativeHeight")) || undefined;
  const from = (p: Element | undefined) => p?.getAttribute("relativeFrom") ?? "";
  const relh: FloatRef = /^(page|leftMargin|outsideMargin|insideMargin)$/.test(from(posH)) ? "page" : "margin";
  const relv: FloatRef = /^(paragraph|line)$/.test(from(posV)) ? "para" : /^(page|topMargin)$/.test(from(posV)) ? "page" : "margin";
  return { wrap, align, x, y, dist, absX, absY, z, ...(wrapped ? {} : { relh, relv }) };
}

const el = (doc: Document, name: string): Element => doc.createElementNS(WP_NS, name);

/** Build the wp:positionH / wp:positionV pair for an anchor. */
function position(doc: Document, tag: "wp:positionH" | "wp:positionV", relativeFrom: string, align: string | null, offsetPx: number): Element {
  const p = el(doc, tag);
  p.setAttribute("relativeFrom", relativeFrom);
  if (align) {
    const a = el(doc, "wp:align");
    a.textContent = align;
    p.appendChild(a);
  } else {
    const o = el(doc, "wp:posOffset");
    o.textContent = String(pxToEmu(offsetPx));
    p.appendChild(o);
  }
  return p;
}

/** Build the wrap element (square / tight / top-and-bottom / none) for a wrap mode. */
export function wrapElement(doc: Document, wrap: ImageWrap): Element {
  if (wrap === "topbottom") return el(doc, "wp:wrapTopAndBottom");
  if (wrap === "behind" || wrap === "front") return el(doc, "wp:wrapNone");
  if (wrap === "tight") {
    const w = el(doc, "wp:wrapTight");
    w.setAttribute("wrapText", "bothSides");
    const poly = el(doc, "wp:wrapPolygon");
    poly.setAttribute("edited", "0");
    const pt = (tag: string, x: number, y: number): Element => {
      const p = el(doc, tag);
      p.setAttribute("x", String(x));
      p.setAttribute("y", String(y));
      return p;
    };
    poly.append(pt("wp:start", 0, 0), pt("wp:lineTo", 0, 21600), pt("wp:lineTo", 21600, 21600), pt("wp:lineTo", 21600, 0), pt("wp:lineTo", 0, 0));
    w.appendChild(poly);
    return w;
  }
  const w = el(doc, "wp:wrapSquare");
  w.setAttribute("wrapText", "bothSides");
  return w;
}

/** Build a wp:inline or wp:anchor wrapping the picture's a:graphic + wp:docPr at the given
 *  size and layout. The graphic and docPr come from the caller (fresh, or lifted from a
 *  preserved drawing so the blip relationship and name survive). */
export function makeContainer(
  doc: Document,
  graphic: Element,
  docPr: Element,
  cx: number,
  cy: number,
  layout: ImageLayout | null,
): Element {
  const extent = el(doc, "wp:extent");
  extent.setAttribute("cx", String(cx));
  extent.setAttribute("cy", String(cy));
  if (!layout) {
    const inline = el(doc, "wp:inline");
    inline.append(extent, docPr, graphic);
    return inline;
  }
  const anchor = el(doc, "wp:anchor");
  const d = layout.dist;
  const dist = { distT: String(d ? pxToEmu(d.t) : 0), distB: String(d ? pxToEmu(d.b) : 0), distL: String(d ? pxToEmu(d.l) : 114300), distR: String(d ? pxToEmu(d.r) : 114300) };
  for (const [k, v] of Object.entries({ ...dist, simplePos: "0", relativeHeight: String(layout.z ?? 251658240), behindDoc: layout.wrap === "behind" ? "1" : "0", locked: "0", layoutInCell: "1", allowOverlap: "1" })) anchor.setAttribute(k, v);
  const simple = el(doc, "wp:simplePos");
  simple.setAttribute("x", "0");
  simple.setAttribute("y", "0");
  // behind/front are always offset-positioned; a wrapped image is offset per axis when read as
  // absX / absY (positioned by posOffset rather than alignment), else H uses align and V is "top".
  const float = layout.wrap !== "behind" && layout.wrap !== "front";
  const offH = !float || layout.absX;
  const offV = !float || layout.absY;
  // Offsets keep their references (the page, its margins or the paragraph).
  const posH = position(doc, "wp:positionH", !float && layout.relh === "page" ? "page" : "column", offH ? null : layout.align, layout.x);
  const posV = position(doc, "wp:positionV", !float && layout.relv === "page" ? "page" : !float && layout.relv === "margin" ? "margin" : "paragraph", offV ? null : "top", layout.y);
  anchor.append(simple, posH, posV, extent, wrapElement(doc, layout.wrap), docPr, graphic);
  return anchor;
}

// --- VML (an embedded object's v:shape) ---------------------------------------------------------

const VML_POS = /^(position|margin-left|margin-top|left|top|mso-position-horizontal|mso-position-horizontal-relative|mso-position-vertical|mso-position-vertical-relative|z-index)$/i;
const W10_NS = NS_DECLS["xmlns:w10"]!;

const styleMap = (style: string): Map<string, string> => {
  const m = new Map<string, string>();
  for (const d of style.split(";")) {
    const i = d.indexOf(":");
    if (i > 0) m.set(d.slice(0, i).trim().toLowerCase(), d.slice(i + 1).trim());
  }
  return m;
};
const vmlPx = (v: string | undefined): number => {
  const m = /^(-?[\d.]+)(pt|px|in|cm|mm)?$/.exec(v ?? "");
  if (!m) return 0;
  const n = Number(m[1]);
  return Math.round(m[2] === "pt" ? (n * 4) / 3 : m[2] === "in" ? n * 96 : m[2] === "cm" ? (n * 96) / 2.54 : m[2] === "mm" ? (n * 96) / 25.4 : n);
};
const pt = (px: number): string => `${Math.round(px * 0.75 * 100) / 100}pt`;

/** A v:shape's floating layout (position:absolute and its w10:wrap), or null when it is in line. */
export function readVmlLayout(shape: Element): ImageLayout | null {
  const st = styleMap(shape.getAttribute("style") ?? "");
  if (st.get("position") !== "absolute") return null;
  const type = shape.getElementsByTagName("w10:wrap")[0]?.getAttribute("type") ?? "none";
  const zi = Number(st.get("z-index")) || 0;
  const wrap: ImageWrap = type === "square" ? "square" : type === "tight" || type === "through" ? "tight" : type === "topAndBottom" ? "topbottom" : zi < 0 ? "behind" : "front";
  const h = st.get("mso-position-horizontal");
  const align = h === "right" || h === "center" ? h : "left";
  const x = vmlPx(st.get("margin-left") ?? st.get("left")), y = vmlPx(st.get("margin-top") ?? st.get("top"));
  const z = Math.abs(zi) || undefined;
  if (wrap === "behind" || wrap === "front") {
    const hr = st.get("mso-position-horizontal-relative") ?? "", vr = st.get("mso-position-vertical-relative") ?? "";
    const relh: FloatRef = /^(page|left-margin-area|inner-margin-area|outer-margin-area)$/.test(hr) ? "page" : "margin";
    const relv: FloatRef = /^(page|top-margin-area)$/.test(vr) ? "page" : vr === "margin" ? "margin" : "para";
    return { wrap, align: "left", x, y, z, relh, relv };
  }
  const absX = !h || h === "absolute" ? true : undefined;
  const v = st.get("mso-position-vertical");
  const absY = (!v || v === "absolute") && y ? true : undefined;
  return { wrap, align, x: absX ? x : 0, y: absY ? y : 0, absX, absY, z };
}

/** What the editor can change of a layout, to tell whether a v:shape still matches what was read. */
export function vmlLayoutKey(l: ImageLayout | null): string {
  if (!l) return "inline";
  const free = l.wrap === "behind" || l.wrap === "front";
  return [l.wrap, free ? "" : l.align, free || l.absX ? l.x : "", free || l.absY ? l.y : "", free ? l.relh ?? "" : "", free ? l.relv ?? "" : "", l.z ?? ""].join("|");
}

/** Position a v:shape as the layout says: in line, wrapped (aligned or offset) or behind / in front. */
export function writeVmlLayout(shape: Element, l: ImageLayout | null): void {
  const rest = (shape.getAttribute("style") ?? "").split(";").map((d) => d.trim()).filter((d) => d && !VML_POS.test(d.split(":")[0]!.trim()));
  for (const w of Array.from(shape.getElementsByTagName("w10:wrap"))) w.remove();
  if (!l) { shape.setAttribute("style", rest.join(";")); return; }
  const free = l.wrap === "behind" || l.wrap === "front";
  const pos = ["position:absolute"];
  if (free) {
    pos.push(`margin-left:${pt(l.x)}`, `margin-top:${pt(l.y)}`, `mso-position-horizontal-relative:${l.relh === "page" ? "page" : "text"}`, `mso-position-vertical-relative:${l.relv === "page" ? "page" : l.relv === "margin" ? "margin" : "text"}`);
    const z = l.z ?? 251658240;
    pos.push(`z-index:${l.wrap === "behind" ? -z : z}`);
  } else {
    pos.push(...(l.absX ? [`margin-left:${pt(l.x)}`] : [`mso-position-horizontal:${l.align}`]), "mso-position-horizontal-relative:text");
    pos.push(`margin-top:${pt(l.absY ? l.y : 0)}`, "mso-position-vertical-relative:text");
    if (l.z) pos.push(`z-index:${l.z}`);
  }
  // the size first, as read; then the position
  const size = rest.filter((d) => /^(width|height)\s*:/i.test(d)), other = rest.filter((d) => !/^(width|height)\s*:/i.test(d));
  shape.setAttribute("style", [...pos, ...size, ...other].join(";"));
  const wrap = shape.ownerDocument.createElementNS(W10_NS, "w10:wrap");
  wrap.setAttribute("type", l.wrap === "topbottom" ? "topAndBottom" : free ? "none" : l.wrap);
  shape.appendChild(wrap);
}
