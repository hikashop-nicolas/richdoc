// An edited or new shape (the editor's .docx-shape markup) as .doc drawing records, [MS-ODRAW]:
// its FSPA (26 bytes: spid, rect in twips, flags, cTxbx) then its shape container (FSP + property
// tables + client records). Properties the editor does not model are kept from the source shape.
import { SPT, readShape } from "./shapes";
import { SPT_TEXTBOX, splitRaw } from "./shape-html";
import { SPT_TRAPEZOID, msoAdjust } from "./shape-adjust";

/** DrawingML preset -> MSOSPT: the first type that draws it, plus the gallery's connectors. */
export const PRESET_SPT: Record<string, number> = (() => {
  const out: Record<string, number> = { straightConnector1: 32, bentConnector3: 34, curvedConnector3: 38 };
  for (const [k, v] of Object.entries(SPT)) if (!(v in out)) out[v] = Number(k);
  return out;
})();

const HEAD_TYPES = ["", "triangle", "stealth", "diamond", "oval", "arrow"];
const HEAD_SIZES = ["sm", "med", "lg"];

export interface ShapeWriteCtx {
  /** The text column's width in px, to place a wrapped shape by its alignment. */
  colW: number;
}

const px = (v: string | null | undefined): number => parseFloat(v ?? "") || 0;
const tw = (n: number) => Math.round(n * 15);
const emu = (n: number) => Math.round(n * 9525);
/** #rrggbb or rgb() as an OfficeArtCOLORREF (0x00bbggrr); undefined when it is not a colour. */
function colorRef(c: string): number | undefined {
  const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c);
  if (m) return (Number(m[1]) | (Number(m[2]) << 8) | (Number(m[3]) << 16)) >>> 0;
  const h = /^#?([0-9a-f]{6})$/i.exec(c.trim());
  if (!h) return undefined;
  const n = parseInt(h[1]!, 16);
  return ((n >> 16) | (n & 0xff00) | ((n & 0xff) << 16)) >>> 0;
}

// A property table entry; complex ones carry their extra bytes.
interface Prop { id: number; val: number; flags: number; extra?: Uint8Array }
interface Rec { type: number; verInst: number; body: Uint8Array }

function records(c: Uint8Array): Rec[] {
  const dv = new DataView(c.buffer, c.byteOffset, c.byteLength);
  const out: Rec[] = [];
  for (let q = 8; q + 8 <= c.length;) {
    const len = dv.getUint32(q + 4, true);
    if (q + 8 + len > c.length) break;
    out.push({ verInst: dv.getUint16(q, true), type: dv.getUint16(q + 2, true), body: c.subarray(q + 8, q + 8 + len) });
    q += 8 + len;
  }
  return out;
}

function readProps(r: Rec): Prop[] {
  const n = r.verInst >> 4;
  const dv = new DataView(r.body.buffer, r.body.byteOffset, r.body.byteLength);
  const out: Prop[] = [];
  let extra = n * 6;
  for (let k = 0; k < n && k * 6 + 6 <= r.body.length; k++) {
    const pid = dv.getUint16(k * 6, true), val = dv.getUint32(k * 6 + 2, true);
    const p: Prop = { id: pid & 0x3fff, flags: pid & 0xc000, val };
    if (pid & 0x8000) { p.extra = r.body.slice(extra, extra + val); extra += val; }
    out.push(p);
  }
  return out;
}

function header(verInst: number, type: number, len: number): Uint8Array {
  const b = new Uint8Array(8);
  const dv = new DataView(b.buffer);
  dv.setUint16(0, verInst, true); dv.setUint16(2, type, true); dv.setUint32(4, len, true);
  return b;
}
const cat = (parts: Uint8Array[]): Uint8Array => {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let o = 0;
  for (const p of parts) { out.set(p, o); o += p.length; }
  return out;
};
const rec = (ver: number, inst: number, type: number, body: Uint8Array) => cat([header((inst << 4) | ver, type, body.length), body]);

function optRec(type: number, props: Prop[]): Uint8Array {
  const sorted = [...props].sort((a, b) => a.id - b.id);
  const head = new Uint8Array(sorted.length * 6);
  const dv = new DataView(head.buffer);
  sorted.forEach((p, k) => { dv.setUint16(k * 6, p.id | p.flags, true); dv.setUint32(k * 6 + 2, p.extra ? p.extra.length : p.val >>> 0, true); });
  return rec(3, sorted.length, type, cat([head, ...sorted.filter((p) => p.extra).map((p) => p.extra!)]));
}

const u32 = (v: number) => { const b = new Uint8Array(4); new DataView(b.buffer).setUint32(0, v >>> 0, true); return b; };

/** The shape's rotation in degrees, from its box's transform. */
const turnOf = (box: HTMLElement) => Number(/rotate\(\s*(-?[\d.]+)deg\s*\)/.exec(box.style.transform)?.[1] ?? 0);

/** The FSPA (rect in twips and flags; spid left for the writer) of a shape placed as the editor
 *  has it. One not moved nor rewrapped keeps the source's place (only its size follows), as
 *  does one in line with the text; a quarter-turned one keeps its anchor turned, as Word does. */
function placeFspa(el: HTMLElement, ctx: ShapeWriteCtx, src: DataView | null, w: number, h: number, quarter: boolean): { fspa: Uint8Array; keepPlace: boolean; bx: number; by: number } {
  const wrap = el.getAttribute("data-shape-wrap");
  const floating = wrap === "behind" || wrap === "front";
  const inline = !wrap;
  // A shape not moved and not rewrapped keeps its anchor as it was (only its size follows);
  // so does one laid out in line (a SHAPE field).
  const keepPlace = !!src && (inline || !/\b(pos|wrap)\b/.test(el.getAttribute("data-shape-dirty") ?? "")) && !el.hasAttribute("data-shape-new");
  let x: number, y: number, bx: number, by: number;
  if (keepPlace) {
    x = src!.getInt32(4, true) / 15; y = src!.getInt32(8, true) / 15;
    bx = (src!.getUint16(20, true) >> 1) & 3; by = (src!.getUint16(20, true) >> 3) & 3;
  } else if (floating) {
    x = px(el.getAttribute("data-shape-x")); y = px(el.getAttribute("data-shape-y"));
    const relh = el.getAttribute("data-shape-relh"), relv = el.getAttribute("data-shape-relv");
    bx = relh === "page" ? 1 : 0;
    by = relv === "page" ? 1 : relv === "margin" ? 0 : 2;
  } else {
    // Wrapped: at the top of its paragraph, aligned across the column.
    const a = el.getAttribute("data-shape-align");
    x = a === "right" ? ctx.colW - w : a === "center" ? (ctx.colW - w) / 2 : 0;
    y = 0; bx = 2; by = 2;
  }
  let [l, t, r, b] = [tw(x), tw(y), tw(x + w), tw(y + h)];
  if (keepPlace && quarter) {
    // Kept about its centre: its stored anchor is already turned.
    const f = src!, cx = (f.getInt32(4, true) + f.getInt32(12, true)) / 2, cy = (f.getInt32(8, true) + f.getInt32(16, true)) / 2;
    [l, t, r, b] = [Math.round(cx - tw(h) / 2), Math.round(cy - tw(w) / 2), Math.round(cx + tw(h) / 2), Math.round(cy + tw(w) / 2)];
  } else if (quarter) { const cx = (l + r) / 2, cy = (t + b) / 2, hw = (b - t) / 2, hh = (r - l) / 2; [l, t, r, b] = [Math.round(cx - hw), Math.round(cy - hh), Math.round(cx + hw), Math.round(cy + hh)]; }
  const wr = floating ? 3 : wrap === "topbottom" ? 1 : wrap === "tight" ? 4 : wrap === "square" ? 2 : 1;
  const oldFl = src ? src.getUint16(20, true) : 0;
  const fl = (keepPlace ? oldFl : (oldFl & 0x1) | (bx << 1) | (by << 3) | (wr << 5) | (wrap === "behind" ? 0x4000 : 0)) & 0xffff;
  const fspa = new Uint8Array(26);
  const fdv = new DataView(fspa.buffer);
  fdv.setInt32(4, l, true); fdv.setInt32(8, t, true); fdv.setInt32(12, r, true); fdv.setInt32(16, b, true);
  fdv.setUint16(20, fl, true);
  if (src) fspa.set(new Uint8Array(src.buffer, src.byteOffset + 22, 4), 22); // cTxbx, as stored
  return { fspa, keepPlace, bx, by };
}

/** A drawing the editor only places (a group, a picture shape): its records as stored under a
 *  new anchor. Its parts are laid out in the group's own frame, so they scale with it. */
export function placeArtRaw(el: HTMLElement, ctx: ShapeWriteCtx, raw: Uint8Array): Uint8Array | null {
  const box = el.querySelector<HTMLElement>(":scope > .docx-shape-box");
  if (!box || raw.length < 26) return null;
  const w = px(box.style.width) || box.offsetWidth, h = px(box.style.height) || box.offsetHeight;
  const { fspa } = placeFspa(el, ctx, new DataView(raw.buffer, raw.byteOffset, 26), w, h, false);
  const out = raw.slice();
  out.set(fspa.subarray(4), 4);
  return out;
}

/** FSPA + shape container for an edited or new shape, or null when it cannot be written. */
export function buildShapeRaw(el: HTMLElement, ctx: ShapeWriteCtx, hasText: boolean): Uint8Array | null {
  const box = el.querySelector<HTMLElement>(":scope > .docx-shape-box");
  if (!box) return null;
  const src = el.getAttribute("data-doc-shape");
  const srcBytes = src ? Uint8Array.from(atob(src), (ch) => ch.charCodeAt(0)) : undefined;
  const parts = srcBytes ? splitRaw(srcBytes) : null;
  const orig = parts ? readShape(parts.c) : null;
  const prst = el.getAttribute("data-shape-prst");
  const spt = prst ? PRESET_SPT[prst] : SPT_TEXTBOX;
  if (spt === undefined) return null;
  const retyped = !!orig && orig.spt !== spt;

  // Size and place, in twips. A shape turned by 45 to 135 degrees (or 225 to 315) keeps its
  // anchor turned a quarter, as Word stores it.
  const w = px(box.style.width) || box.offsetWidth, h = px(box.style.height) || box.offsetHeight;
  const rot = ((turnOf(box) % 360) + 360) % 360;
  const quarter = (rot >= 45 && rot < 135) || (rot >= 225 && rot < 315);
  const { fspa, keepPlace, bx, by } = placeFspa(el, ctx, parts?.fspa ?? null, w, h, quarter);

  // The source's records and properties, then what the editor models over them.
  const old = parts ? records(parts.c) : [];
  const fspOld = old.find((q) => q.type === 0xf00a);
  const primary = new Map<number, Prop>(), tertiary = new Map<number, Prop>();
  for (const q of old) if (q.type === 0xf00b || q.type === 0xf122) for (const p of readProps(q)) (q.type === 0xf00b ? primary : tertiary).set(p.id, p);
  const setP = (id: number, val: number, table = primary) => { (primary.has(id) ? primary : tertiary.has(id) ? tertiary : table).set(id, { id, val: val >>> 0, flags: 0 }); };
  const drop = (id: number) => { primary.delete(id); tertiary.delete(id); };
  const boolP = (id: number, bit: number, on: boolean) => {
    const cur = (primary.get(id) ?? tertiary.get(id))?.val ?? 0;
    const use = 1 << (bit + 16), v = 1 << bit;
    setP(id, (cur & ~(use | v)) | use | (on ? v : 0));
  };
  if (retyped) for (let id = 0x140; id <= 0x17f; id++) drop(id); // the old outline's geometry and adjustments
  // Adjust values: the handles' guides (data-shape-adj) as the type's own; unchanged ones stay as stored.
  if (prst) {
    let adj: Record<string, string> | undefined;
    try { adj = JSON.parse(el.getAttribute("data-shape-adj") || "null") ?? undefined; } catch { /* none */ }
    const cur = new Map<number, number>([...primary, ...tertiary].map(([id, p]) => [id, p.val]));
    for (const [id, v] of msoAdjust(spt, prst, adj, cur, w, h)) if (v !== undefined) setP(id, v);
  }

  if (rot) setP(0x0004, Math.round(rot * 65536)); else drop(0x0004);
  // Fill and outline, from the box's CSS (what the shape bar edits).
  const bg = box.style.backgroundColor;
  const fill = bg && bg !== "transparent" ? colorRef(bg) : undefined;
  boolP(0x1bf, 4, fill !== undefined);
  if (fill !== undefined) setP(0x181, fill);
  // Its transparency (fillOpacity, 16.16) from an rgba() fill.
  const alpha = /rgba\([^)]*,\s*([\d.]+)\s*\)/.exec(bg)?.[1];
  if (fill !== undefined && alpha !== undefined && Number(alpha) < 1) setP(0x182, Math.round(Number(alpha) * 65536)); else drop(0x182);
  const bw = box.style.borderTopStyle && box.style.borderTopStyle !== "none" ? px(box.style.borderTopWidth) : 0;
  const line = bw ? colorRef(box.style.borderTopColor || "#000000") ?? 0 : undefined;
  boolP(0x1ff, 3, line !== undefined);
  if (line !== undefined) { setP(0x1c0, line); setP(0x1cb, emu(bw)); }
  // Dashes: dashGEL for dashed, dotSys for dotted, as Word's own dash and square dot.
  const st = box.style.borderTopStyle;
  if (line !== undefined && (st === "dashed" || st === "dotted")) setP(0x1ce, st === "dashed" ? 6 : 2); else if (line !== undefined) drop(0x1ce);
  // Line ends ("type width length").
  const ends = (attr: string, t: number, sw: number, sl: number) => {
    const v = el.getAttribute(attr)?.split(" ");
    const k = v ? HEAD_TYPES.indexOf(v[0]!) : -1;
    if (k > 0) { setP(t, k); setP(sw, Math.max(0, HEAD_SIZES.indexOf(v![1] ?? "med"))); setP(sl, Math.max(0, HEAD_SIZES.indexOf(v![2] ?? "med"))); }
    else { drop(t); drop(sw); drop(sl); }
  };
  ends("data-shape-head", 0x1d0, 0x1d2, 0x1d3);
  ends("data-shape-tail", 0x1d1, 0x1d4, 0x1d5);
  // Text: its story (patched to the real id on save), insets and vertical anchor.
  const body = box.querySelector<HTMLElement>(":scope > .docx-shape-body");
  if (hasText && body) {
    if (!primary.has(0x0080) && !tertiary.has(0x0080)) setP(0x0080, 0x00010000);
    const pad = body.style.padding ? body.style : null;
    if (pad) { setP(0x81, emu(px(pad.paddingLeft))); setP(0x82, emu(px(pad.paddingTop))); setP(0x83, emu(px(pad.paddingRight))); setP(0x84, emu(px(pad.paddingBottom))); }
    const jc = body.style.justifyContent;
    setP(0x87, jc === "center" ? 1 : jc === "flex-end" ? 2 : 0);
  } else drop(0x0080);
  // Placed from: posrelh / posrelv (0 margin, 1 page, 2 column or paragraph).
  if (!keepPlace) { setP(0x038f, 0, tertiary); setP(0x0390, bx, tertiary); setP(0x0391, 0, tertiary); setP(0x0392, by, tertiary); }

  // FSP: the type, flips and that it has an anchor.
  const flip = el.getAttribute("data-shape-flip") ?? "";
  const oldFlags = fspOld && fspOld.body.length >= 8 ? new DataView(fspOld.body.buffer, fspOld.body.byteOffset).getUint32(4, true) : 0xa00;
  const flipV = flip.includes("v") !== (spt === SPT_TRAPEZOID); // Word's trapezoid is DrawingML's upside down
  const flags = ((oldFlags & ~0xc0) | 0xa00 | (flip.includes("h") ? 0x40 : 0) | (flipV ? 0x80 : 0)) >>> 0;
  const fsp = rec(2, spt, 0xf00a, cat([u32(0), u32(flags)]));
  const kept = old.filter((q) => ![0xf00a, 0xf00b, 0xf122, 0xf00d].includes(q.type)).map((q) => cat([header(q.verInst, q.type, q.body.length), q.body]));
  // A new shape gets the client records Word writes; an edited one keeps the source's set.
  const fresh = !parts || el.hasAttribute("data-shape-new");
  if (fresh) kept.unshift(rec(0, 0, 0xf010, u32(0x80000000)));
  // Text newly given to a shape gets Word's text box record too.
  const hadText = old.some((q) => q.type === 0xf00d), newText = !orig?.props.has(0x0080);
  const textRec = hasText && body && (fresh || hadText || newText) ? rec(0, 0, 0xf00d, u32(0x00010000)) : new Uint8Array(0);
  const inner = cat([fsp, optRec(0xf00b, [...primary.values()]), ...(tertiary.size ? [optRec(0xf122, [...tertiary.values()])] : []), ...kept, textRec]);
  return cat([fspa, rec(0xf, 0, 0xf004, inner)]);
}
