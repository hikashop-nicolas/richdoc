// Drawing a plain .doc shape (Office Art, [MS-ODRAW]) read-only: its shape type mapped to the
// DrawingML preset of the same outline, painted with its fill and line, placed from its FSPA.
import { presetGeometry } from "../docx/drawingml-geom";
import { lineEnd } from "../docx/shapes";
import { SPT_TRAPEZOID, docAdjust } from "./shape-adjust";

// MSOSPT shape types and the DrawingML preset that draws the same outline.
export const SPT: Record<number, string> = {
  1: "rect", 2: "roundRect", 3: "ellipse", 4: "diamond", 5: "triangle", 6: "rtTriangle", 7: "parallelogram",
  8: "trapezoid", 9: "hexagon", 10: "octagon", 11: "plus", 12: "star5", 13: "rightArrow", 14: "rightArrow",
  15: "homePlate", 16: "cube", 19: "arc", 20: "line", 21: "plaque", 22: "can", 23: "donut",
  32: "line", 33: "bentConnector2", 34: "bentConnector3", 35: "bentConnector4", 36: "bentConnector5",
  37: "curvedConnector2", 38: "curvedConnector3", 39: "curvedConnector4", 40: "curvedConnector5",
  55: "chevron", 56: "pentagon", 64: "wave", 65: "foldedCorner", 66: "leftArrow", 67: "downArrow", 68: "upArrow",
  69: "leftRightArrow", 70: "upDownArrow", 71: "irregularSeal1", 72: "irregularSeal2", 73: "lightningBolt", 74: "heart",
  76: "quadArrow", 96: "smileyFace", 109: "flowChartProcess", 110: "flowChartDecision", 111: "flowChartInputOutput",
  112: "flowChartPredefinedProcess", 113: "flowChartInternalStorage", 114: "flowChartDocument", 115: "flowChartMultidocument",
  116: "flowChartTerminator", 117: "flowChartPreparation", 118: "flowChartManualInput", 119: "flowChartManualOperation",
  120: "flowChartConnector", 121: "flowChartPunchedCard", 122: "flowChartPunchedTape", 123: "flowChartSummingJunction",
  124: "flowChartOr", 125: "flowChartCollate", 126: "flowChartSort", 127: "flowChartExtract", 128: "flowChartMerge",
  129: "flowChartOfflineStorage", 130: "flowChartOnlineStorage", 131: "flowChartMagneticTape", 132: "flowChartMagneticDisk",
  133: "flowChartMagneticDrum", 134: "flowChartDisplay", 135: "flowChartDelay", 183: "sun", 184: "moon", 187: "star4", 188: "doubleWave",
  53: "ribbon", 54: "ribbon2", 57: "noSmoking", 58: "star8", 59: "star16", 60: "star32", 61: "wedgeRectCallout",
  62: "wedgeRoundRectCallout", 63: "wedgeEllipseCallout", 77: "leftArrowCallout", 78: "rightArrowCallout", 79: "upArrowCallout",
  80: "downArrowCallout", 81: "leftRightArrowCallout", 83: "quadArrowCallout", 84: "bevel", 85: "leftBracket",
  86: "rightBracket", 87: "leftBrace", 88: "rightBrace", 89: "leftUpArrow", 90: "bentUpArrow", 91: "bentArrow", 92: "star24",
  93: "stripedRightArrow", 94: "notchedRightArrow", 95: "blockArc", 97: "verticalScroll", 98: "horizontalScroll",
  99: "circularArrow", 101: "uturnArrow", 102: "curvedRightArrow", 103: "curvedLeftArrow", 104: "curvedUpArrow",
  105: "curvedDownArrow", 106: "cloudCallout", 107: "ellipseRibbon", 108: "ellipseRibbon2", 176: "flowChartAlternateProcess",
  177: "flowChartOffpageConnector", 182: "leftRightUpArrow", 185: "bracketPair", 186: "bracePair",
};
export const HEADS = ["", "triangle", "stealth", "diamond", "oval", "arrow"];
export const HEAD_SIZE = ["sm", "med", "lg"];

/** What a shape container says about its look, from its OPT tables (primary then tertiary). */
export interface ShapeProps {
  spt: number;
  flipH: boolean;
  flipV: boolean;
  props: Map<number, number>;
  bools: Map<number, number>; // boolean property -> effective bits (only those whose use-bit is set)
}

export function readShape(c: Uint8Array): ShapeProps | null {
  const dv = new DataView(c.buffer, c.byteOffset, c.byteLength);
  const out: ShapeProps = { spt: -1, flipH: false, flipV: false, props: new Map(), bools: new Map() };
  for (let q = 8; q + 8 <= c.length;) {
    const vi = dv.getUint16(q, true), type = dv.getUint16(q + 2, true), len = dv.getUint32(q + 4, true);
    if (q + 8 + len > c.length) break;
    if (type === 0xf00a && len >= 8) {
      out.spt = vi >> 4;
      const fl = dv.getUint32(q + 12, true);
      out.flipH = (fl & 0x40) !== 0;
      out.flipV = (fl & 0x80) !== 0;
    } else if (type === 0xf00b || type === 0xf122) {
      const n = vi >> 4;
      for (let k = 0; k < n && q + 8 + k * 6 + 6 <= c.length; k++) {
        const pid = dv.getUint16(q + 8 + k * 6, true);
        if (pid & 0x8000) continue; // complex: its value is a byte count
        const id = pid & 0x3fff, val = dv.getUint32(q + 10 + k * 6, true);
        if ((id & 0x3f) === 0x3f) {
          // A boolean group: the high 16 bits say which of the low 16 bits are set here.
          const use = val >>> 16, prev = out.bools.get(id) ?? 0;
          out.bools.set(id, (prev & ~use) | (val & use) | (use << 16));
        } else out.props.set(id, val);
      }
    }
    q += 8 + len;
  }
  if (out.spt === SPT_TRAPEZOID) out.flipV = !out.flipV; // drawn by DrawingML's, upside down
  return out.spt >= 0 ? out : null;
}

// A boolean property's value, or `def` when the shape does not set it. `bit` is its value bit.
export const bool = (s: ShapeProps, id: number, bit: number, def: boolean): boolean => {
  const v = s.bools.get(id);
  return v !== undefined && (v >>> 16) & (1 << bit) ? (v & (1 << bit)) !== 0 : def;
};

// An OfficeArtCOLORREF as #rrggbb; undefined for a scheme / system colour we cannot resolve.
export function color(v: number | undefined, def: string): string | undefined {
  if (v === undefined) return def;
  if ((v >>> 24) & 0x18) return def;
  return "#" + [v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff].map((x) => x.toString(16).padStart(2, "0")).join("");
}

const r2 = (n: number) => String(Math.round(n * 100) / 100);

// One shape's paths in its own px box (w x h), from its type, fill, line and arrowheads.
function shapeBody(s: ShapeProps, w: number, h: number): string {
  const prst = SPT[s.spt];
  if (!prst) return "";
  const isLine = prst === "line" || prst.includes("Connector") || prst === "arc";
  const filled = !isLine && bool(s, 0x1bf, 4, true);
  const fill = filled ? color(s.props.get(0x181), "#ffffff") : undefined;
  const lined = bool(s, 0x1ff, 3, true);
  const line = lined ? color(s.props.get(0x1c0), "#000000") : undefined;
  const lw = Math.max(0.5, (s.props.get(0x1cb) ?? 9525) / 9525);
  const pw = isLine ? w : Math.max(w, 1), ph = isLine ? h : Math.max(h, 1);
  const paths = presetGeometry(prst, pw, ph, docAdjust(s.spt, s.props, pw, ph)) ?? [];
  let body = "";
  const dash = (s.props.get(0x1ce) ?? 0) ? ` stroke-dasharray="${r2(lw * 3)} ${r2(lw * 2)}"` : "";
  for (const g of paths) {
    const f = g.fill === "none" || !fill ? "none" : fill;
    const st = g.stroke && line ? ` stroke="${line}" stroke-width="${r2(lw)}"${dash}` : ' stroke="none"';
    body += `<path d="${g.d}" fill="${f}"${st}/>`;
  }
  // Arrowheads on the first open stroked path: start (0x1d0) and end (0x1d1) with their sizes.
  const open = paths.find((g) => g.stroke && !g.closed && g.start && g.end);
  if (open && line) {
    const head = (t: number, wi: number, li: number) => ({ getAttribute: (n: string) => (n === "type" ? HEADS[t] ?? null : n === "w" ? HEAD_SIZE[wi] ?? "med" : HEAD_SIZE[li] ?? "med") }) as unknown as Element;
    const p = s.props;
    const heads = lineEnd(head(p.get(0x1d0) ?? 0, p.get(0x1d2) ?? 1, p.get(0x1d3) ?? 1), open.start![1], open.start![0], lw)
      + lineEnd(head(p.get(0x1d1) ?? 0, p.get(0x1d4) ?? 1, p.get(0x1d5) ?? 1), open.end![0], open.end![1], lw);
    body += heads.replace(/data-head="(\w+)"/g, (_m, k: string) => (k === "open" ? `fill="none" stroke="${line}" stroke-width="${r2(lw)}"` : `fill="${line}" stroke="none"`));
  }
  if (!body) return "";
  const flip = s.flipH || s.flipV ? ` transform="translate(${s.flipH ? r2(w) : 0},${s.flipV ? r2(h) : 0}) scale(${s.flipH ? -1 : 1},${s.flipV ? -1 : 1})"` : "";
  return flip ? `<g${flip}>${body}</g>` : body;
}

type Rect = [number, number, number, number]; // left, top, right, bottom
const rect16 = (c: Uint8Array, o: number): Rect => { const d = new DataView(c.buffer, c.byteOffset + o, 16); return [d.getInt32(0, true), d.getInt32(4, true), d.getInt32(8, true), d.getInt32(12, true)]; };

// The records directly inside a container, as [type, start, end] (start = after the header).
function kids(c: Uint8Array): [number, number, number][] {
  const dv = new DataView(c.buffer, c.byteOffset, c.byteLength);
  const out: [number, number, number][] = [];
  for (let q = 8; q + 8 <= c.length;) {
    const type = dv.getUint16(q + 2, true), len = dv.getUint32(q + 4, true);
    if (q + 8 + len > c.length) break;
    out.push([type, q, q + 8 + len]);
    q += 8 + len;
  }
  return out;
}

// A group's children drawn into the px box `box`: each child's anchor (in the group's own
// coordinates, from its FSPGR) is mapped there; nested groups recurse.
function groupBody(g: Uint8Array, box: Rect, depth = 0): string {
  const ks = kids(g);
  if (!ks.length || depth > 8) return "";
  const head = g.subarray(ks[0]![1], ks[0]![2]);
  const spgr = kids(head).find((k) => k[0] === 0xf009);
  if (!spgr) return "";
  const [gl, gt, gr, gb] = rect16(head, spgr[1] + 8);
  const sx = (box[2] - box[0]) / (gr - gl || 1), sy = (box[3] - box[1]) / (gb - gt || 1);
  const map = (r: Rect): Rect => [box[0] + (r[0] - gl) * sx, box[1] + (r[1] - gt) * sy, box[0] + (r[2] - gl) * sx, box[1] + (r[3] - gt) * sy];
  const anchorOf = (c: Uint8Array): Rect | null => { const a = kids(c).find((k) => k[0] === 0xf00f); return a ? rect16(c, a[1] + 8) : null; };
  let body = "";
  for (const [type, st, en] of ks.slice(1)) {
    const c = g.subarray(st, en);
    if (type === 0xf003) {
      const first = kids(c)[0];
      const a = first ? anchorOf(c.subarray(first[1], first[2])) : null;
      if (a) body += groupBody(c, map(a), depth + 1);
    } else if (type === 0xf004) {
      const a = anchorOf(c), s = readShape(c);
      if (!a || !s) continue;
      const [l, t, r, b] = map(a);
      const inner = shapeBody(s, Math.abs(r - l), Math.abs(b - t));
      if (inner) body += `<g transform="translate(${r2(Math.min(l, r))},${r2(Math.min(t, b))})">${inner}</g>`;
    }
  }
  return body;
}

/** Where a shape's FSPA offsets are measured from, to bring them to the anchor paragraph. */
export interface ShapePlace { marginLeft: number; marginTop: number }

/** A carried shape or group (its FSPA + OfficeArt container) as an absolutely placed SVG, or null
 *  when nothing in it is drawable. Offsets go from the anchor paragraph: a page-relative one is
 *  brought to it through the page margins (exact when the paragraph starts its page). The SVG is
 *  laid out at the paragraph's top and moved by a transform, so a column never splits or pushes it. */
export function docShapeSvg(raw: Uint8Array, place: ShapePlace = { marginLeft: 0, marginTop: 0 }): string | null {
  if (raw.length < 26 + 8) return null;
  const fdv = new DataView(raw.buffer, raw.byteOffset, 26);
  const xl = fdv.getInt32(4, true), yt = fdv.getInt32(8, true), xr = fdv.getInt32(12, true), yb = fdv.getInt32(16, true);
  const fl = fdv.getUint16(20, true);
  const below = (fl & 0x4000) !== 0; // fBelowText
  const c = raw.subarray(26);
  const isGroup = new DataView(c.buffer, c.byteOffset, 4).getUint16(2, true) === 0xf003;
  const w = Math.max(0, (xr - xl) / 15), h = Math.max(0, (yb - yt) / 15);
  const W = Math.max(w, 1), H = Math.max(h, 1);
  let s: ShapeProps | null;
  let body: string;
  if (isGroup) {
    const first = kids(c)[0];
    s = first ? readShape(c.subarray(first[1], first[2])) : null;
    body = groupBody(c, [0, 0, W, H]);
  } else {
    s = readShape(c);
    body = s ? shapeBody(s, w, h) : "";
  }
  if (!body) return null;
  // Horizontal / vertical reference: the shape's posrelh / posrelv when set, else the FSPA's bx / by.
  const relH = s?.props.get(0x390) ?? [0, 1, 2][(fl >> 1) & 3] ?? 2;
  const relV = s?.props.get(0x392) ?? [0, 1, 2][(fl >> 3) & 3] ?? 2;
  const x = xl / 15 - (relH === 1 ? place.marginLeft : 0);
  const y = yt / 15 - (relV === 1 ? place.marginTop : 0);
  const rot = (s?.props.get(0x0004) ?? 0) | 0; // 16.16 fixed-point degrees
  const style = `left:0;top:0;width:${r2(W)}px;height:${r2(H)}px;transform:translate(${r2(x)}px,${r2(y)}px)${rot ? ` rotate(${r2(rot / 65536)}deg)` : ""}${below ? ";z-index:-1" : ""}`;
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${r2(W)} ${r2(H)}" preserveAspectRatio="none" overflow="visible" aria-hidden="true" style="${style}">${body}</svg>`;
}
