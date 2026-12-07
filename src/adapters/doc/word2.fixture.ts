// Synthetic Word for Windows 2.0 files (no compound file, the FIB at byte 0), for tests.

export interface Word2Style { stc: number; name?: string; chp?: number[]; pap?: number[]; base?: number }
export interface Word2Opts {
  text: string; // Latin-1, paragraphs ending in CR LF; main text, then footnotes, then headers
  ccpText: number;
  ccpFtn?: number;
  ccpHdd?: number;
  ident?: number; // wIdent: 0xa5db (Word 2), 0xa59b (Word 1)
  nFib?: number;
  chps?: { len: number; chp: number[] }[]; // CHP prefixes, one per run; the rest of the text is plain
  paps?: { len: number; stc?: number; grpprl?: number[] }[];
  styles?: Word2Style[];
  fonts?: { name: string; chs?: number; ffid?: number }[];
  sepx?: number[]; // Word 2 section sprms
  hdd?: number[];
  ftnRef?: number[]; // footnote reference CPs (then the closing CP), with a 2-byte FRD each
  ftnTxt?: number[];
  raw?: [number, number[]][];
}

const u32 = (v: number) => [v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff, v >>> 24];
const u16 = (v: number) => [v & 0xff, (v >> 8) & 0xff];

export function word2Doc(o: Word2Opts): Uint8Array {
  const out = new Uint8Array(16384);
  const dv = new DataView(out.buffer);
  const fcMin = 0x180;
  const text = Array.from(o.text, (c) => c.charCodeAt(0) & 0xff);
  const fcMac = fcMin + text.length;
  dv.setUint16(0, o.ident ?? 0xa5db, true);
  dv.setUint16(2, o.nFib ?? 45, true);
  dv.setUint16(6, 0x409, true);
  dv.setUint16(12, o.nFib ?? 45, true);
  dv.setUint32(0x18, fcMin, true);
  dv.setUint32(0x1c, fcMac, true);
  dv.setInt32(0x34, o.ccpText, true);
  dv.setInt32(0x38, o.ccpFtn ?? 0, true);
  dv.setInt32(0x3c, o.ccpHdd ?? 0, true);
  out.set(text, fcMin);
  // the section's SEPX right after the text: a one-byte count, then the sprms
  const fcSepx = fcMac;
  const sepx = o.sepx ?? [139, ...u16(12240), 140, ...u16(15840)];
  out.set([sepx.length, ...sepx], fcSepx);
  // one CHPX page and one PAPX page
  const pnChp = Math.ceil((fcSepx + 1 + sepx.length) / 512), pnPap = pnChp + 1;
  const page = (pn: number, runs: { len: number; bytes: number[] | null }[]) => {
    const base = pn * 512;
    let fc = fcMin, top = 511;
    runs.forEach((r, k) => {
      dv.setUint32(base + k * 4, fc, true);
      fc += r.len;
      if (!r.bytes) return;
      top -= r.bytes.length;
      top &= ~1;
      out.set(r.bytes, base + top);
      out[base + (runs.length + 1) * 4 + k] = top / 2;
    });
    dv.setUint32(base + runs.length * 4, fc, true);
    out[base + 511] = runs.length;
  };
  const fill = <T>(runs: { len: number; v: T }[]) => {
    const used = runs.reduce((a, r) => a + r.len, 0);
    return used < text.length ? [...runs, { len: text.length - used, v: null as T | null }] : runs;
  };
  page(pnChp, fill((o.chps ?? []).map((r) => ({ len: r.len, v: r.chp }))).map((r) => ({ len: r.len, bytes: r.v ? [r.v.length, ...r.v] : null })));
  page(pnPap, fill((o.paps ?? []).map((r) => ({ len: r.len, v: r }))).map((r) => {
    if (!r.v) return { len: r.len, bytes: null };
    const body = [r.v.stc ?? 0, 0, 0, 0, 0, 0, 0, ...(r.v.grpprl ?? [])];
    if (body.length & 1) body.push(0);
    return { len: r.len, bytes: [body.length / 2, ...body] };
  }));
  dv.setUint16(0x13e, pnChp, true);
  dv.setUint16(0x140, pnPap, true);
  dv.setUint16(0x142, 1, true);
  dv.setUint16(0x144, 1, true);
  // the tables after the FKPs
  let at = (pnPap + 1) * 512;
  const pair = (index: number, bytes: number[]) => {
    dv.setUint32(0x58 + index * 6, at, true);
    dv.setUint16(0x58 + index * 6 + 4, bytes.length, true);
    out.set(bytes, at);
    at += bytes.length + (bytes.length & 1);
  };
  // STSH: cstcStd, then names, CHPs and PAPs (one 0xff byte = none) and the base/next pairs
  const styles = o.styles ?? [{ stc: 0, chp: [0, 0, 0x46, 0, 0, 0, 20, 0, 0, 0, 0, 0, 9, 4], pap: [0, 0, 0, 0, 0, 0, 0] }];
  const cstcStd = 14;
  const slots = Math.max(...styles.map((s) => (s.stc + cstcStd) & 0xff)) + 1;
  const at2 = (k: number) => styles.find((s) => ((s.stc + cstcStd) & 0xff) === k);
  const sttb = (get: (s: Word2Style) => number[] | undefined) => {
    const body: number[] = [];
    for (let k = 0; k < slots; k++) { const v = at2(k) && get(at2(k)!); body.push(...(v ? [v.length, ...v] : [0xff])); }
    return [...u16(body.length + 2), ...body];
  };
  const stsh = [...u16(cstcStd), ...sttb((s) => (s.name !== undefined ? Array.from(s.name, (c) => c.charCodeAt(0)) : s.stc === 0 || at2((s.stc + cstcStd) & 0xff) ? [] : undefined)),
    ...sttb((s) => s.chp), ...sttb((s) => s.pap)];
  const plestcp: number[] = [];
  for (let k = 0; k < slots; k++) { const s = at2(k); plestcp.push(s ? s.stc : 0xff, s ? s.base ?? 0 : 0xff); }
  stsh.push(...u16(slots), ...plestcp);
  pair(0, stsh);
  pair(1, stsh);
  if (o.ftnRef) pair(2, [...o.ftnRef.flatMap(u32), ...o.ftnRef.slice(1).flatMap(() => [1, 0])]);
  if (o.ftnTxt) pair(3, o.ftnTxt.flatMap(u32));
  pair(6, [...u32(0), ...u32(o.ccpText + 1), 0, 0, ...u32(fcSepx)]);
  if (o.hdd) pair(11, o.hdd.flatMap(u32));
  pair(12, [...u32(fcMin), ...u32(fcMac), ...u16(pnChp)]);
  pair(13, [...u32(fcMin), ...u32(fcMac), ...u16(pnPap)]);
  const ffns = (o.fonts ?? [{ name: "Times New Roman" }, { name: "Symbol", chs: 2 }, { name: "Arial", ffid: 0x26 }]).flatMap((f) => {
    const name = Array.from(f.name, (c) => c.charCodeAt(0));
    return [name.length + 3, f.ffid ?? 0x16, f.chs ?? 0, ...name, 0];
  });
  pair(15, [...u16(ffns.length + 2), ...ffns]);
  dv.setUint32(0x20, at, true); // cbMac
  for (const [off, bytes] of o.raw ?? []) out.set(bytes, off);
  return out.slice(0, at);
}
