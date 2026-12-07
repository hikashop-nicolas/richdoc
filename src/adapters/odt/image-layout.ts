// Floating-image layout for odt: the bridge between a draw:frame's anchor + wrap (carried on a
// graphic style) and the format-agnostic ImageLayout the editor records on an <img>. The reader
// calls readOdtLayout to set the data attrs; the writer calls applyFrameLayout to anchor a frame
// and reference the matching graphic style. The shared ImageLayout type lives in core.
import { NS, equivalentStyleName } from "./shared";
import type { FloatRef, ImageLayout, ImageWrap } from "../../core/types";

const pxToCm = (px: number): string => `${Math.round((px / (96 / 2.54)) * 1000) / 1000}cm`;

/** A graphic style's wrap-relevant properties, resolved from style:graphic-properties. */
export interface GraphicStyleInfo {
  wrap?: string; // style:wrap
  runThrough?: string; // style:run-through (background = behind, foreground = in front)
  hpos?: string; // style:horizontal-pos
  vpos?: string; // style:vertical-pos
  hrel?: string; // style:horizontal-rel
  vrel?: string; // style:vertical-rel
  dist?: { t: number; r: number; b: number; l: number }; // fo:margin-* (wrap padding, px)
  border?: string; // fo:border (or fo:border-top), as written
  bg?: string; // fo:background-color, else draw:fill-color of a solid draw:fill
  padding?: string; // fo:padding
  pads?: [string?, string?, string?, string?]; // fo:padding-top/-right/-bottom/-left, as written
  clip?: string; // fo:clip, the picture's crop
  mirror?: string; // style:mirror
  opacity?: string; // draw:opacity, the fill's
  valign?: string; // draw:textarea-vertical-align
}

// A picture's own adjustments on its graphic style, which have nothing to do with wrapping.
const PICTURE_PROPS = ["fo:clip", "style:mirror", "fo:border", "draw:luminance", "draw:contrast", "draw:gamma", "draw:red", "draw:green", "draw:blue", "draw:color-mode", "draw:color-inversion", "draw:image-opacity"];

/** Index every graphic-family style in a document by name -> its wrap properties. */
export function collectGraphicStyles(doc: Document, lenToPx: (v: string | null) => number | undefined): Map<string, GraphicStyleInfo> {
  const map = new Map<string, GraphicStyleInfo>();
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:family") !== "graphic") continue;
    const name = st.getAttribute("style:name");
    if (!name) continue;
    const gp = st.getElementsByTagName("style:graphic-properties")[0];
    const hasMargin = gp && ["fo:margin-top", "fo:margin-right", "fo:margin-bottom", "fo:margin-left"].some((a) => gp.hasAttribute(a));
    map.set(name, {
      wrap: gp?.getAttribute("style:wrap") ?? undefined,
      runThrough: gp?.getAttribute("style:run-through") ?? undefined,
      hpos: gp?.getAttribute("style:horizontal-pos") ?? undefined,
      vpos: gp?.getAttribute("style:vertical-pos") ?? undefined,
      hrel: gp?.getAttribute("style:horizontal-rel") ?? undefined,
      vrel: gp?.getAttribute("style:vertical-rel") ?? undefined,
      dist: hasMargin
        ? { t: Math.round(lenToPx(gp!.getAttribute("fo:margin-top")) ?? 0), r: Math.round(lenToPx(gp!.getAttribute("fo:margin-right")) ?? 0), b: Math.round(lenToPx(gp!.getAttribute("fo:margin-bottom")) ?? 0), l: Math.round(lenToPx(gp!.getAttribute("fo:margin-left")) ?? 0) }
        : undefined,
      border: gp?.getAttribute("fo:border") ?? gp?.getAttribute("fo:border-top") ?? undefined,
      bg: gp?.getAttribute("fo:background-color") ?? (gp?.getAttribute("draw:fill") === "solid" ? gp.getAttribute("draw:fill-color") ?? undefined : undefined),
      padding: gp?.getAttribute("fo:padding") ?? undefined,
      pads: gp && ["top", "right", "bottom", "left"].some((k) => gp.hasAttribute(`fo:padding-${k}`))
        ? (["top", "right", "bottom", "left"].map((k) => gp.getAttribute(`fo:padding-${k}`) ?? undefined) as [string?, string?, string?, string?])
        : undefined,
      clip: gp?.getAttribute("fo:clip") ?? undefined,
      mirror: gp?.getAttribute("style:mirror") ?? undefined,
      opacity: gp?.getAttribute("draw:opacity") ?? undefined,
      valign: gp?.getAttribute("draw:textarea-vertical-align") ?? undefined,
    });
  }
  return map;
}

/** Read a draw:frame's floating layout, or null when it is inline (anchored as-char). */
export function readOdtLayout(frame: Element, gmap: Map<string, GraphicStyleInfo>, lenToPx: (v: string | null) => number | undefined): ImageLayout | null {
  const anchor = frame.getAttribute("text:anchor-type");
  if (!anchor || anchor === "as-char") return null; // inline
  const gs = gmap.get(frame.getAttribute("draw:style-name") ?? "");
  let wrap: ImageWrap;
  if (gs?.wrap === "none") wrap = "topbottom";
  else if (gs?.wrap === "run-through") wrap = gs.runThrough === "background" ? "behind" : "front";
  else if (gs?.wrap === "dynamic") wrap = "tight";
  else wrap = "square";
  const hpos = gs?.hpos ?? "";
  const align = hpos === "right" || hpos === "center" ? hpos : "left";
  const x = lenToPx(frame.getAttribute("svg:x")) ?? 0;
  const y = lenToPx(frame.getAttribute("svg:y")) ?? 0;
  // A wrapped frame positioned from an edge (style:horizontal/vertical-pos="from-*") keeps its
  // offset per axis (the svg:x / svg:y values).
  const wrapped = wrap !== "behind" && wrap !== "front";
  const absX = wrapped && /^from-/.test(hpos) ? true : undefined;
  const absY = wrapped && /^from-/.test(gs?.vpos ?? "") ? true : undefined;
  const z = Number(frame.getAttribute("draw:z-index")) || undefined;
  // What behind / in front offsets are from: the page, its text area (margins) or the paragraph.
  const ref = (v: string | undefined): FloatRef => (!v || !/^page/.test(v) ? "para" : v === "page-content" ? "margin" : "page");
  const rels = wrapped ? {} : { relh: ref(gs?.hrel), relv: ref(gs?.vrel) };
  return { wrap, align, x, y, dist: gs?.dist, absX, absY, z, ...rels };
}

/** Create (once) an automatic graphic style for a wrap mode + alignment (none: in line) and
 *  `extra` graphic properties (qualified names), under style `parent`; return its name. */
export function graphicStyleFor(doc: Document, auto: Element, created: Map<string, string>, layout: ImageLayout | null, extra?: Record<string, string>, parent?: string): string {
  const runThrough = layout?.wrap === "behind" || layout?.wrap === "front"; // text flows over/under
  const offH = runThrough || !!layout?.absX; // H placed by svg:x offset rather than alignment
  const offV = runThrough || !!layout?.absY; // V placed by svg:y offset rather than "top"
  const d = layout?.dist;
  const rel = (r: FloatRef | undefined) => (!runThrough || !r || r === "para" ? "paragraph" : r === "margin" ? "page-content" : "page");
  const hrel = rel(layout?.relh), vrel = rel(layout?.relv);
  const key = `g_${layout ? `${layout.wrap}_${offH ? "ax" : layout.align}_${offV ? "ay" : "top"}_${d ? `${d.t},${d.r},${d.b},${d.l}` : ""}_${hrel}_${vrel}` : "inline"}${extra ? JSON.stringify(extra) : ""}${parent ? `^${parent}` : ""}`;
  const existing = created.get(key);
  if (existing) return existing;
  const name = `OT_fr${created.size}`;
  const st = doc.createElementNS(NS.style, "style:style");
  st.setAttributeNS(NS.style, "style:name", name);
  st.setAttributeNS(NS.style, "style:family", "graphic");
  if (parent) st.setAttributeNS(NS.style, "style:parent-style-name", parent);
  const gp = doc.createElementNS(NS.style, "style:graphic-properties");
  for (const [k, v] of Object.entries(extra ?? {})) gp.setAttributeNS(NS[k.split(":")[0] as keyof typeof NS] ?? NS.style, k, v);
  if (layout) {
    // The wrap value follows the wrap mode (an offset-placed square is still parallel wrap).
    const wrapVal = layout.wrap === "topbottom" ? "none" : layout.wrap === "tight" ? "dynamic" : runThrough ? "run-through" : "parallel";
    gp.setAttributeNS(NS.style, "style:wrap", wrapVal);
    if (runThrough) gp.setAttributeNS(NS.style, "style:run-through", layout.wrap === "behind" ? "background" : "foreground");
    gp.setAttributeNS(NS.style, "style:horizontal-pos", offH ? "from-left" : layout.align);
    gp.setAttributeNS(NS.style, "style:horizontal-rel", hrel);
    gp.setAttributeNS(NS.style, "style:vertical-pos", offV ? "from-top" : "top");
    gp.setAttributeNS(NS.style, "style:vertical-rel", vrel);
    if (d) {
      gp.setAttributeNS(NS.fo, "fo:margin-top", pxToCm(d.t));
      gp.setAttributeNS(NS.fo, "fo:margin-right", pxToCm(d.r));
      gp.setAttributeNS(NS.fo, "fo:margin-bottom", pxToCm(d.b));
      gp.setAttributeNS(NS.fo, "fo:margin-left", pxToCm(d.l));
    }
  }
  st.appendChild(gp);
  const reused = equivalentStyleName(auto, st);
  if (reused) {
    created.set(key, reused);
    return reused;
  }
  auto.appendChild(st);
  created.set(key, name);
  return name;
}

/** Anchor a draw:frame for the given layout (inline = as-char), referencing the graphic style
 *  and, for behind/front, setting the svg:x / svg:y absolute offset. */
export function applyFrameLayout(doc: Document, frame: Element, layout: ImageLayout | null, auto: Element, created: Map<string, string>): void {
  if (!layout) {
    // An image that was already inline keeps its own graphic style: it carries the picture
    // adjustments (opacity, contrast, mirror, clip, colour mode), which have nothing to do
    // with wrapping and were being thrown away on every save. A frame arriving here from a
    // positioned layout does lose its style, because that style is what positioned it.
    const wasInline = (frame.getAttribute("text:anchor-type") ?? "") === "as-char";
    frame.setAttributeNS(NS.text, "text:anchor-type", "as-char");
    if (!wasInline) frame.removeAttributeNS(NS.draw, "style-name");
    frame.removeAttributeNS(NS.svg, "x");
    frame.removeAttributeNS(NS.svg, "y");
    return;
  }
  frame.setAttributeNS(NS.text, "text:anchor-type", "paragraph");
  // The new wrap style keeps the picture's crop and adjustments from the style it replaces.
  const old = Array.from(auto.children).find((c) => c.getAttribute("style:family") === "graphic" && c.getAttribute("style:name") === frame.getAttribute("draw:style-name"));
  const gp = old ? Array.from(old.children).find((c) => c.tagName === "style:graphic-properties") : undefined;
  const keep: Record<string, string> = {};
  for (const k of PICTURE_PROPS) { const v = gp?.getAttribute(k); if (v) keep[k] = v; }
  frame.setAttributeNS(NS.draw, "draw:style-name", graphicStyleFor(doc, auto, created, layout, Object.keys(keep).length ? keep : undefined));
  const runThrough = layout.wrap === "behind" || layout.wrap === "front";
  if (runThrough || layout.absX) frame.setAttributeNS(NS.svg, "svg:x", pxToCm(layout.x)); else frame.removeAttributeNS(NS.svg, "x");
  if (runThrough || layout.absY) frame.setAttributeNS(NS.svg, "svg:y", pxToCm(layout.y)); else frame.removeAttributeNS(NS.svg, "y");
  if (layout.z !== undefined) frame.setAttributeNS(NS.draw, "draw:z-index", String(layout.z));
}
