// Drawing a plain .doc shape (Office Art, [MS-ODRAW]) read-only: its shape type mapped to the
// DrawingML preset of the same outline, painted with its fill and line, placed from its FSPA.
import { presetGeometry } from "../docx/drawingml-geom";
import { lineEnd } from "../docx/shapes";

// MSOSPT shape types and the DrawingML preset that draws the same outline.
const SPT: Record<number, string> = {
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
};
const HEADS = ["", "triangle", "stealth", "diamond", "oval", "arrow"];
const HEAD_SIZE = ["sm", "med", "lg"];

/** What a shape container says about its look, from its OPT tables (primary then tertiary). */
interface ShapeProps {
  spt: number;
  flipH: boolean;
  flipV: boolean;
  props: Map<number, number>;
  bools: Map<number, number>; // boolean property -> effective bits (only those whose use-bit is set)
}

function readShape(c: Uint8Array): ShapeProps | null {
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
  return out.spt >= 0 ? out : null;
}

// A boolean property's value, or `def` when the shape does not set it. `bit` is its value bit.
const bool = (s: ShapeProps, id: number, bit: number, def: boolean): boolean => {
  const v = s.bools.get(id);
  return v !== undefined && (v >>> 16) & (1 << bit) ? (v & (1 << bit)) !== 0 : def;
};

// An OfficeArtCOLORREF as #rrggbb; undefined for a scheme / system colour we cannot resolve.
function color(v: number | undefined, def: string): string | undefined {
  if (v === undefined) return def;
  if ((v >>> 24) & 0x18) return def;
  return "#" + [v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff].map((x) => x.toString(16).padStart(2, "0")).join("");
}

const r2 = (n: number) => String(Math.round(n * 100) / 100);

/** A carried shape (its FSPA + OfficeArt container) as an absolutely placed SVG, or null when its
 *  type is not one we draw. Offsets are px from the anchor paragraph, like floating pictures; the
 *  SVG itself is positioned (a replaced element is not split across columns, a span would be). */
export function docShapeSvg(raw: Uint8Array): string | null {
  if (raw.length < 26 + 8) return null;
  const fdv = new DataView(raw.buffer, raw.byteOffset, 26);
  const xl = fdv.getInt32(4, true), yt = fdv.getInt32(8, true), xr = fdv.getInt32(12, true), yb = fdv.getInt32(16, true);
  const below = (fdv.getUint16(20, true) & 0x4000) !== 0; // fBelowText
  const s = readShape(raw.subarray(26));
  if (!s) return null;
  const prst = SPT[s.spt];
  if (!prst) return null;
  const w = Math.max(0, (xr - xl) / 15), h = Math.max(0, (yb - yt) / 15);
  const isLine = prst === "line" || prst.includes("Connector") || prst === "arc";
  const filled = !isLine && bool(s, 0x1bf, 4, true);
  const fill = filled ? color(s.props.get(0x181), "#ffffff") : undefined;
  const lined = bool(s, 0x1ff, 3, true);
  const line = lined ? color(s.props.get(0x1c0), "#000000") : undefined;
  const lw = Math.max(0.5, (s.props.get(0x1cb) ?? 9525) / 9525);
  const paths = presetGeometry(prst, Math.max(w, 1), Math.max(h, 1)) ?? [];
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
  if (!body) return null;
  const flip = s.flipH || s.flipV ? ` transform="translate(${s.flipH ? r2(w) : 0},${s.flipV ? r2(h) : 0}) scale(${s.flipH ? -1 : 1},${s.flipV ? -1 : 1})"` : "";
  const rot = (s.props.get(0x0004) ?? 0) | 0; // 16.16 fixed-point degrees
  const style = `left:${r2(xl / 15)}px;top:${r2(yt / 15)}px;width:${r2(Math.max(w, 1))}px;height:${r2(Math.max(h, 1))}px${rot ? `;transform:rotate(${r2(rot / 65536)}deg)` : ""}${below ? ";z-index:-1" : ""}`;
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${r2(Math.max(w, 1))} ${r2(Math.max(h, 1))}" preserveAspectRatio="none" overflow="visible" aria-hidden="true" style="${style}"><g${flip}>${body}</g></svg>`;
}
