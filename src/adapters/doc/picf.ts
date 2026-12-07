// A .doc picture's link: pibName and pibFlags in the PICF's shape container property tables.

const PIB_NAME = 0x0105;
const PIB_FLAGS = 0x0106;
const LINK_TO_FILE = 0x08;

interface Opt { at: number; len: number; props: { opid: number; v: number; data?: Uint8Array }[] }

/** The shape container's property tables (FOPT 0xF00B, tertiary 0xF122), with complex data split out. */
function readOpts(raw: Uint8Array): { sp: number; spEnd: number; opts: Opt[]; hasBlip: boolean } | null {
  if (raw.length < 76) return null;
  const dv = new DataView(raw.buffer, raw.byteOffset, raw.byteLength);
  const mm = dv.getUint16(6, true);
  let q = 68;
  if (mm === 0x66) q += 1 + raw[q]!;
  else if (mm !== 0x64) return null;
  if (q + 8 > raw.length || dv.getUint16(q + 2, true) !== 0xf004) return null;
  const spEnd = Math.min(raw.length, q + 8 + dv.getUint32(q + 4, true));
  const opts: Opt[] = [];
  for (let o = q + 8; o + 8 <= spEnd;) {
    const type = dv.getUint16(o + 2, true), len = dv.getUint32(o + 4, true);
    if (type === 0xf00b || type === 0xf122) {
      const n = dv.getUint16(o, true) >> 4;
      const props: Opt["props"] = [];
      let cx = o + 8 + n * 6;
      const end = Math.min(spEnd, o + 8 + len);
      for (let k = 0; k < n && o + 14 + k * 6 <= end; k++) {
        const opid = dv.getUint16(o + 8 + k * 6, true), v = dv.getUint32(o + 10 + k * 6, true);
        if (opid & 0x8000) { props.push({ opid, v, data: raw.slice(cx, cx + v) }); cx += v; } else props.push({ opid, v });
      }
      opts.push({ at: o, len: 8 + len, props });
    }
    o += 8 + len;
  }
  const hasBlip = spEnd + 8 <= raw.length && dv.getUint16(spEnd + 2, true) === 0xf007;
  return { sp: q, spEnd, opts, hasBlip };
}

const nameOf = (d: Uint8Array): string => {
  let s = "";
  for (let i = 0; i + 1 < d.length; i += 2) { const c = d[i]! | (d[i + 1]! << 8); if (!c) break; s += String.fromCharCode(c); }
  return s;
};

/** The file a picture is linked to, or null: a name marked as a link, or a name with no picture stored. */
export function picfLink(raw: Uint8Array): string | null {
  const r = readOpts(raw);
  if (!r) return null;
  const all = r.opts.flatMap((o) => o.props);
  const name = all.find((p) => (p.opid & 0x3fff) === PIB_NAME && p.data);
  const flags = all.find((p) => (p.opid & 0x3fff) === PIB_FLAGS)?.v ?? 0;
  return name && (flags & LINK_TO_FILE || !r.hasBlip) ? nameOf(name.data!) : null;
}

/** The PICF linked to another file (name), or no longer linked (null, the stored picture kept). */
export function setPicfLink(raw: Uint8Array, name: string | null): Uint8Array {
  const r = readOpts(raw);
  if (!r) return raw;
  // The table holding the link, else the first one, else a new one at the container's end.
  const opt = r.opts.find((o) => o.props.some((p) => (p.opid & 0x3fff) === PIB_NAME || (p.opid & 0x3fff) === PIB_FLAGS)) ?? r.opts[0] ?? (name === null ? undefined : { at: r.spEnd, len: 0, props: [] });
  if (!opt) return raw;
  const props = opt.props.filter((p) => (p.opid & 0x3fff) !== PIB_NAME && (p.opid & 0x3fff) !== PIB_FLAGS);
  if (name !== null) {
    const data = new Uint8Array((name.length + 1) * 2);
    for (let i = 0; i < name.length; i++) { const c = name.charCodeAt(i); data[i * 2] = c & 0xff; data[i * 2 + 1] = c >> 8; }
    const old = opt.props.find((p) => (p.opid & 0x3fff) === PIB_FLAGS)?.v;
    props.push({ opid: 0xc000 | PIB_NAME, v: data.length, data }, { opid: PIB_FLAGS, v: (old ?? 0x0a) | LINK_TO_FILE });
    props.sort((a, b) => (a.opid & 0x3fff) - (b.opid & 0x3fff));
  }
  return writeOpt(raw, r, opt, props);
}

/** The PICF with one property table rewritten to `props`, the lengths above it following. */
function writeOpt(raw: Uint8Array, r: NonNullable<ReturnType<typeof readOpts>>, opt: Opt, props: Opt["props"]): Uint8Array {
  const body = props.reduce((n, p) => n + 6 + (p.data?.length ?? 0), 0);
  const rec = new Uint8Array(8 + body);
  const rv = new DataView(rec.buffer);
  const src = new DataView(raw.buffer, raw.byteOffset, raw.byteLength);
  rv.setUint16(0, (props.length << 4) | (opt.len ? src.getUint16(opt.at, true) & 0xf : 3), true);
  rv.setUint16(2, opt.len ? src.getUint16(opt.at + 2, true) : 0xf00b, true);
  rv.setUint32(4, body, true);
  let cx = 8 + props.length * 6;
  props.forEach((p, k) => {
    rv.setUint16(8 + k * 6, p.opid, true);
    rv.setUint32(10 + k * 6, p.v, true);
    if (p.data) { rec.set(p.data, cx); cx += p.data.length; }
  });
  const delta = rec.length - opt.len;
  const out = new Uint8Array(raw.length + delta);
  out.set(raw.subarray(0, opt.at));
  out.set(rec, opt.at);
  out.set(raw.subarray(opt.at + opt.len), opt.at + rec.length);
  const dv = new DataView(out.buffer);
  dv.setUint32(0, dv.getUint32(0, true) + delta, true); // lcb
  dv.setUint32(r.sp + 4, dv.getUint32(r.sp + 4, true) + delta, true); // the shape container
  return out;
}

// [MS-ODRAW] picture properties: rotation, crops (16.16 fractions), line colour, width and fLine.
const ROTATION = 0x0004, CROP_T = 0x0100, CROP_B = 0x0101, CROP_L = 0x0102, CROP_R = 0x0103;
const LINE_COLOR = 0x01c0, LINE_WIDTH = 0x01cb, LINE_BOOLS = 0x01ff;

/** What a picture shape shows of its look, from its property values and FSP flags. */
export interface PicLook { crop: [number, number, number, number] | null; rot: number; flip: string; line: { pt: number; color: string } | null }

/** A shape's look from its simple properties (id -> value) and FSP flags. */
export function lookOfProps(props: Map<number, number>, fspFlags: number): PicLook {
  const fx = (id: number) => (props.get(id) ?? 0) | 0;
  const pct = (id: number) => Math.round((fx(id) / 65536) * 10000) / 100;
  const crop: PicLook["crop"] = [pct(CROP_L), pct(CROP_T), pct(CROP_R), pct(CROP_B)];
  const cut = crop.some((v) => v) && 100 - crop[0] - crop[2] > 0 && 100 - crop[1] - crop[3] > 0;
  const rot = Math.round(((((fx(ROTATION) / 65536) % 360) + 360) % 360) * 100) / 100;
  const flip = (fspFlags & 0x40 ? "h" : "") + (fspFlags & 0x80 ? "v" : "");
  // A line only when fLine is set with its use bit (a picture has none by default).
  const lb = props.get(LINE_BOOLS) ?? 0;
  const c = props.get(LINE_COLOR) ?? 0;
  const lined = (lb & 0x80008) === 0x80008 && !((c >>> 24) & 0xff);
  const hex = "#" + [c & 0xff, (c >> 8) & 0xff, (c >> 16) & 0xff].map((x) => x.toString(16).padStart(2, "0")).join("");
  const line = lined ? { pt: Math.round(((props.get(LINE_WIDTH) ?? 9525) / 12700) * 100) / 100, color: hex } : null;
  return { crop: cut ? crop : null, rot, flip, line };
}

/** A PICF's own picture look: its shape's crop, rotation, flips and line. */
export function picfLook(raw: Uint8Array): PicLook | null {
  const r = readOpts(raw);
  if (!r) return null;
  const props = new Map<number, number>();
  for (const p of r.opts.flatMap((o) => o.props)) if (!(p.opid & 0x8000)) props.set(p.opid & 0x3fff, p.v);
  const fsp = fspAt(raw, r);
  return lookOfProps(props, fsp < 0 ? 0 : new DataView(raw.buffer, raw.byteOffset).getUint32(fsp + 12, true));
}

/** The FSP record's offset in a PICF's shape container, or -1. */
function fspAt(raw: Uint8Array, r: NonNullable<ReturnType<typeof readOpts>>): number {
  const dv = new DataView(raw.buffer, raw.byteOffset, raw.byteLength);
  for (let o = r.sp + 8; o + 16 <= r.spEnd; o += 8 + dv.getUint32(o + 4, true)) if (dv.getUint16(o + 2, true) === 0xf00a) return o;
  return -1;
}

/** The look a picture shape is to take: each part given replaces the stored one (null drops it). */
export interface LookPatch { crop?: [number, number, number, number] | null; rot?: number | null; flip?: string | null; line?: { pt: number; color: string } | null }

/** The property values a look patch sets (null: the property goes). */
export function lookProps(look: LookPatch): Map<number, number | null> {
  const out = new Map<number, number | null>();
  if (look.crop !== undefined) {
    const c = look.crop ?? [0, 0, 0, 0];
    [CROP_L, CROP_T, CROP_R, CROP_B].forEach((id, i) => { const v = Math.round((c[i]! / 100) * 65536); out.set(id, v ? v >>> 0 : null); });
  }
  if (look.rot !== undefined) { const d = ((((look.rot ?? 0) % 360) + 360) % 360); out.set(ROTATION, d ? Math.round(d * 65536) >>> 0 : null); }
  if (look.line !== undefined) {
    const l = look.line;
    if (l) {
      const n = parseInt(l.color.slice(1), 16);
      out.set(LINE_COLOR, ((n >> 16) | (n & 0xff00) | ((n & 0xff) << 16)) >>> 0);
      out.set(LINE_WIDTH, Math.round(l.pt * 12700));
    } else { out.set(LINE_COLOR, null); out.set(LINE_WIDTH, null); }
    out.set(LINE_BOOLS, l ? 0x00080008 : 0x00080000); // fLine with its use bit
  }
  return out;
}

/** The PICF with its shape's look set as the patch says; what it does not name stays as stored. */
export function setPicfLook(raw: Uint8Array, look: LookPatch): Uint8Array {
  let r = readOpts(raw);
  if (!r) return raw;
  let out = raw;
  const set = lookProps(look);
  if (set.size) {
    const opt = r.opts.find((o) => o.at && o.props.length) ?? r.opts[0] ?? { at: r.spEnd, len: 0, props: [] };
    const ids = new Set(set.keys());
    // The values go in the table holding them; one held elsewhere moves to this one.
    for (const o of r.opts) if (o !== opt && o.props.some((p) => ids.has(p.opid & 0x3fff))) {
      out = writeOpt(out, r, o, o.props.filter((p) => !ids.has(p.opid & 0x3fff)));
      r = readOpts(out)!;
      return setPicfLook(out, look);
    }
    const props = opt.props.filter((p) => !ids.has(p.opid & 0x3fff));
    for (const [id, v] of set) if (v !== null) props.push({ opid: id, v });
    props.sort((a, b) => (a.opid & 0x3fff) - (b.opid & 0x3fff));
    out = writeOpt(out, r, opt, props);
    r = readOpts(out)!;
  }
  if (look.flip !== undefined) {
    const at = fspAt(out, r);
    if (at >= 0) {
      if (out === raw) out = raw.slice();
      const dv = new DataView(out.buffer, out.byteOffset, out.byteLength);
      const f = look.flip ?? "";
      dv.setUint32(at + 12, ((dv.getUint32(at + 12, true) & ~0xc0) | (f.includes("h") ? 0x40 : 0) | (f.includes("v") ? 0x80 : 0)) >>> 0, true);
    }
  }
  return out;
}

/** The blip record a PICF stores after its shape container (header included), or null. */
export function picfBlip(raw: Uint8Array): Uint8Array | null {
  const r = readOpts(raw);
  if (!r?.hasBlip) return null;
  const dv = new DataView(raw.buffer, raw.byteOffset, raw.byteLength);
  const bseEnd = Math.min(raw.length, r.spEnd + 8 + dv.getUint32(r.spEnd + 4, true));
  const b = r.spEnd + 8 + 36 + (raw[r.spEnd + 8 + 33] ?? 0);
  if (b + 8 > bseEnd) return null;
  const type = dv.getUint16(b + 2, true);
  if (type < 0xf018 || type > 0xf117) return null;
  return raw.slice(b, Math.min(bseEnd, b + 8 + dv.getUint32(b + 4, true)));
}

/** A linked picture's pibFlags: file or URL, linked, and not saved when no copy is kept. */
export function linkFlags(name: string, stored: boolean): number {
  const url = /^[a-z][\w+.-]*:\/\//i.test(name) && !/^file:/i.test(name);
  return (url ? 0x02 : 0x01) | LINK_TO_FILE | (stored ? 0 : 0x04);
}
