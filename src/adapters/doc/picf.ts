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
