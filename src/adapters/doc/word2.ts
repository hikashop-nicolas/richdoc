import { decode8, findSprm6 } from "./ww6";

// Word for Windows 1.x / 2.0 files. No compound file: the FIB sits at byte 0 and the tables follow
// the text in the same stream. The FIB keeps the Word 97 fc order up to fcAutosaveSource, as
// (fc u32, cb u16) pairs from 0x58. Paragraph sprms are numbered as in Word 6, section sprms 25
// below theirs; a run's CHPX is a prefix of its CHP rather than sprms; styles are keyed by stc.
// No public specification of these structures is known: the layout here was checked against real
// Word 2 files and LibreOffice's reading of synthetic ones.

/** A Word 1.x / 2.0 fc/cb pair by its Word 97 index, or none. */
export function ww2Fc(wd: Uint8Array, index: number): { fc: number; lcb: number } {
  const at = 0x58 + index * 6;
  const fcMin = wd[0x18]! | (wd[0x19]! << 8) | (wd[0x1a]! << 16);
  if (index > 35 || at + 6 > Math.min(wd.length, fcMin)) return { fc: 0, lcb: 0 };
  const fc = (wd[at]! | (wd[at + 1]! << 8) | (wd[at + 2]! << 16) | (wd[at + 3]! << 24)) >>> 0;
  const lcb = wd[at + 4]! | (wd[at + 5]! << 8);
  return fc && fc + lcb <= wd.length ? { fc, lcb } : { fc: 0, lcb: 0 };
}

/** The font table: a u16 size (often left 0), then FFNs (cbFfnM1, ffid, chs, 8-bit name). With no
 *  size, it runs to the next table. */
export function ww2Fonts(wd: Uint8Array, fc: number, lcb: number, encoding: string): string[] {
  if (!fc || fc + 2 > wd.length) return [];
  let end = fc + Math.max(lcb, wd[fc]! | (wd[fc + 1]! << 8));
  if (end <= fc + 2) {
    end = wd.length;
    for (let k = 0; k <= 35; k++) { const p = ww2Fc(wd, k); if (p.fc > fc && p.fc < end) end = p.fc; }
  }
  end = Math.min(end, wd.length, fc + 0x2000);
  const names: string[] = [];
  for (let at = fc + 2; at + 3 < end;) {
    const cb = wd[at]! + 1;
    if (cb < 4 || at + cb > end) break;
    const name = wd.subarray(at + 3, at + cb);
    const z = name.indexOf(0);
    names.push(decode8(z >= 0 ? name.subarray(0, z) : name, encoding));
    at += cb;
  }
  return names;
}

/** A CHP prefix (the bytes a CHPX or a style keeps) as Word 6 sprms. */
export function chp2to6(c: Uint8Array): Uint8Array {
  const out: number[] = [];
  const f0 = c[0] ?? 0, f1 = c[1] ?? 0;
  // fBold, fItalic, fOutline, fSmallCaps, fCaps, fVanish; fStrike and fShadow in the second byte
  for (const [bit, op] of [[0x01, 85], [0x02, 86], [0x08, 88], [0x20, 90], [0x40, 91], [0x80, 92]] as const) if (f0 & bit) out.push(op, 1);
  if (f1 & 0x04) out.push(87, 1);
  if (f1 & 0x10) out.push(89, 1);
  if (c.length >= 6) out.push(93, c[4]!, c[5]!); // ftc
  if (c.length >= 7 && c[6]) out.push(99, c[6]!, 0); // hps
  if (c.length >= 8 && c[7]) out.push(104, (c[7]! << 24 >> 24) > 0 ? 1 : 2); // hpsPos as super/subscript
  if (c.length >= 10) {
    if (c[9]! & 0x1f) out.push(98, c[9]! & 0x1f); // ico
    if (c[9]! >> 5) out.push(94, c[9]! >> 5); // kul
  }
  if (f1 & 0x02) {
    out.push(117, 1); // fSpec
    if (c.length >= 18) out.push(68, 4, c[14]!, c[15]!, c[16]!, c[17]!); // fcPic
  }
  return Uint8Array.from(out);
}

// Word 2 sprm sizes where they differ from Word 6: dyaLine is a plain twips value
const LINE6 = 20;

/** A Word 2 grpprl as Word 6 sprms: paragraph sprms as they are, section and table sprms moved up
 *  by 25, dyaLine widened to an LSPD. Character sprms (unknown sizes) end the walk. */
export function grpprl2to6(g: Uint8Array, size6: (op: number) => number | undefined): Uint8Array {
  const out: number[] = [];
  for (let i = 0; i < g.length;) {
    const op = g[i++]!;
    if (op === LINE6) {
      if (i + 2 > g.length) break;
      out.push(LINE6, g[i]!, g[i + 1]!, 0, 0);
      i += 2;
      continue;
    }
    const op6 = op <= 60 ? op : op >= 106 && op <= 175 ? op + 25 : -1;
    const size = op6 < 0 ? undefined : size6(op6);
    if (size === undefined) break;
    let len = size, head = 0;
    if (size === -1) { len = g[i] ?? 0; head = 1; }
    else if (size === -2) { len = Math.max(0, (g[i] ?? 0) + ((g[i + 1] ?? 0) << 8) - 1); head = 2; }
    if (i + head + len > g.length) break;
    out.push(op6, ...g.subarray(i, i + head + len));
    i += head + len;
  }
  return Uint8Array.from(out);
}

/** One Word 2 style: its stc, name, CHP prefix, PAP grpprl (Word 2 sprms) and base stc. */
export interface Ww2Style { stc: number; name: string; chp?: Uint8Array; grpprl?: Uint8Array; base?: number }

// Built-in style names by stc, for the slots whose name is empty.
const STD_NAMES: Record<number, string> = { 255: "Normal Indent", 243: "header", 242: "footer" };
for (let k = 1; k <= 9; k++) STD_NAMES[255 - k] = `heading ${k}`;

/** The heading level (1..9) of a built-in heading stc. */
export const ww2HeadingLevel = (stc: number): number | undefined => (stc >= 246 && stc <= 254 ? 255 - stc : undefined);

/** The style sheet: cstcStd, then string tables of names, CHPs and PAPs (one slot per style,
 *  0xff for none) and the next/base pairs. Slot k is stc (k - cstcStd) & 0xff. */
export function ww2Styles(wd: Uint8Array, fc: number, lcb: number, encoding: string): Map<number, Ww2Style> {
  const out = new Map<number, Ww2Style>();
  if (lcb < 8 || fc + lcb > wd.length) return out;
  const end = fc + lcb;
  const u16 = (o: number) => wd[o]! | (wd[o + 1]! << 8);
  const cstcStd = u16(fc);
  let at = fc + 2;
  const sttb = (): (Uint8Array | null)[] => {
    const list: (Uint8Array | null)[] = [];
    if (at + 2 > end) return list;
    const e = Math.min(end, at + u16(at));
    for (let p = at + 2; p < e;) {
      const n = wd[p]!;
      if (n === 0xff) { list.push(null); p++; continue; }
      list.push(wd.subarray(p + 1, Math.min(e, p + 1 + n)));
      p += 1 + n;
    }
    at = e;
    return list;
  };
  const names = sttb(), chps = sttb(), paps = sttb();
  const bases: number[] = [];
  if (at + 2 <= end) for (let k = 0, n = u16(at); k < n && at + 4 + k * 2 <= end; k++) bases.push(wd[at + 3 + k * 2]!);
  for (let k = 0; k < Math.max(names.length, chps.length, paps.length); k++) {
    const stc = (k - cstcStd) & 0xff;
    const nm = names[k], chp = chps[k], pap = paps[k];
    if (nm === null && !chp && !pap) continue;
    const own = nm?.length ? decode8(nm, encoding) : "";
    if (/[\x00-\x1f]/.test(own)) continue; // a damaged slot
    const name = own || (stc === 0 ? "Normal" : STD_NAMES[stc] ?? "");
    out.set(stc, { stc, name, chp: chp ?? undefined, grpprl: pap && pap.length > 7 ? pap.subarray(7) : undefined, base: bases[k] !== undefined && bases[k] !== 0xff && bases[k] !== stc ? bases[k] : undefined });
  }
  return out;
}

/** The SEPX of each section: Word 2 SEDs are 6 bytes (fn, fcSepx) and a SEPX has a one-byte count. */
export function ww2Sections(wd: Uint8Array, sed: { fc: number; lcb: number }): { endCp: number; grpprl?: Uint8Array }[] {
  if (sed.lcb < 14) return [];
  const u32 = (o: number) => (wd[o]! | (wd[o + 1]! << 8) | (wd[o + 2]! << 16) | (wd[o + 3]! << 24)) >>> 0;
  const n = Math.floor((sed.lcb - 4) / 10);
  const out: { endCp: number; grpprl?: Uint8Array }[] = [];
  for (let k = 0; k < n; k++) {
    const fcSepx = u32(sed.fc + (n + 1) * 4 + k * 6 + 2);
    const ok = fcSepx !== 0xffffffff && fcSepx < wd.length;
    out.push({ endCp: u32(sed.fc + (k + 1) * 4), grpprl: ok ? wd.subarray(fcSepx + 1, Math.min(wd.length, fcSepx + 1 + wd[fcSepx]!)) : undefined });
  }
  return out;
}

/** Word 2 header/footer stories in the Word 97 slot layout: no note separators, each section's
 *  stories as its grpfIhdt bits (sprm 128) name them; a trailing story closes the table. */
export function ww2HddSlots(wd: Uint8Array, hdd: { fc: number; lcb: number }, sed: { fc: number; lcb: number }, size6: (op: number) => number | undefined): [number, number][] | undefined {
  if (hdd.lcb < 8) return undefined;
  const u32 = (o: number) => (wd[o]! | (wd[o + 1]! << 8) | (wd[o + 2]! << 16) | (wd[o + 3]! << 24)) >>> 0;
  const cps: number[] = [];
  for (let k = 0; k < hdd.lcb / 4; k++) cps.push(u32(hdd.fc + k * 4));
  const masks = ww2Sections(wd, sed).map((s) => (s.grpprl ? findSprm6(grpprl2to6(s.grpprl, size6), 153)?.[0] ?? 0 : 0) & 0x3f);
  let next = 0;
  const out: [number, number][] = [];
  for (let s = 0; s < 6; s++) out.push([0, 0]);
  for (const m of masks.length ? masks : [0]) {
    for (let b = 0; b < 6; b++) {
      if ((m >> b) & 1 && next + 1 < cps.length) { out.push([cps[next]!, cps[next + 1]!]); next++; }
      else out.push([0, 0]);
    }
  }
  return out;
}
