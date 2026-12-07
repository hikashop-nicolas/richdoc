import { geomSvg, type Look } from "../docx/shapes";
import type { DocLfo, DocList, DocListLevel, DocLists } from "./lists";
import { inlineBlocks, presetSpPr } from "./shape-html";

// Word 6.0 / Word 95 (nFib 101..105) files. Their FIB keeps the Word 97 fc/lcb order up to
// grpXstAtnOwners/sttbfAtnBkmk but at fixed offsets, the "table" lives in the WordDocument
// stream, text is 8-bit in the document code page (or 16-bit when fExtChar is set), strings are
// 8-bit Pascal strings and sprms have a one-byte opcode. This module reads those structures and
// translates sprms to their Word 97 form so the rest of the reader stays format-agnostic.

/** The Word 6 specifics the reader needs beside the shared Fib fields. */
export interface Ww6Info {
  extChar: boolean; // fExtChar: text is 16-bit
  word2?: boolean; // Word 1.x / 2.0: 6-byte FIB pairs, CHP-prefix CHPXs, stc-keyed styles
  encoding: string; // TextDecoder label for 8-bit text and strings
  complex: boolean;
  fcMin: number;
  fcMac: number;
  pnChpFirst: number;
  cpnBteChp: number;
  pnPapFirst: number;
  cpnBtePap: number;
  num?: Ww6Numbering; // autonumbered paragraphs met while reading
}

/** True for a Word 6 / Word 95 FIB. */
export const isWw6Fib = (wd: Uint8Array): boolean => {
  if (wd.length < 0x192) return false;
  const nFib = wd[2]! | (wd[3]! << 8);
  return nFib >= 101 && nFib <= 105;
};

// The FIB's lid picks the code page of 8-bit text.
const LID_CP: [number[], string][] = [
  [[0x405, 0x415, 0x40e, 0x41a, 0x41b, 0x424, 0x418, 0x41c, 0x81a], "windows-1250"],
  [[0x419, 0x422, 0x423, 0x402, 0x42f, 0xc1a], "windows-1251"],
  [[0x408], "windows-1253"],
  [[0x41f, 0x42c], "windows-1254"],
  [[0x40d], "windows-1255"],
  [[0x401, 0x801, 0xc01, 0x429, 0x420], "windows-1256"],
  [[0x425, 0x426, 0x427], "windows-1257"],
  [[0x42a], "windows-1258"],
  [[0x41e], "windows-874"],
  [[0x411], "shift_jis"],
  [[0x804, 0x1004], "gbk"],
  [[0x404, 0xc04], "big5"],
  [[0x412], "euc-kr"],
];
// A font's character set (FFN chs) as a code page.
const CHS_CP: Record<number, string> = {
  77: "macintosh", 128: "shift_jis", 129: "euc-kr", 130: "euc-kr", 134: "gbk", 136: "big5", 161: "windows-1253",
  162: "windows-1254", 163: "windows-1258", 177: "windows-1255", 178: "windows-1256", 186: "windows-1257",
  204: "windows-1251", 222: "windows-874", 238: "windows-1250",
};
const DBCS = new Set(["shift_jis", "euc-kr", "gbk", "big5"]);

/** The first double-byte code page among the fonts' character sets, if any. */
export function ww6DbcsEncoding(buf: Uint8Array, fc: number, lcb: number): string | undefined {
  if (lcb < 2 || fc + lcb > buf.length) return undefined;
  const end = fc + Math.min(lcb, buf[fc]! | (buf[fc + 1]! << 8));
  for (let at = fc + 2; at + 5 < end; at += buf[at]! + 1) {
    const enc = CHS_CP[buf[at + 4]!];
    if (enc && DBCS.has(enc)) return enc;
  }
  return undefined;
}

export function ww6Encoding(lid: number, chse: number): string {
  if (chse === 256) return "macintosh";
  for (const [lids, enc] of LID_CP) if (lids.includes(lid)) return enc;
  return "windows-1252";
}

const decoders = new Map<string, TextDecoder>();
/** Decode 8-bit bytes in a code page; an unknown label falls back to Windows-1252. */
export function decode8(bytes: Uint8Array, encoding: string): string {
  let d = decoders.get(encoding);
  if (!d) {
    try { d = new TextDecoder(encoding); } catch { d = new TextDecoder("windows-1252"); }
    decoders.set(encoding, d);
  }
  return d.decode(bytes);
}

/** Word 6 16-bit text (fExtChar): each unit is one byte below 0x100, else a lead/trail byte pair. */
export function decode16(wd: Uint8Array, fc: number, count: number, encoding: string): string {
  let units = units16.get(encoding);
  if (!units) units16.set(encoding, (units = new Map()));
  let out = "";
  for (let k = 0; k < count; k++) {
    const v = wd[fc + k * 2]! | (wd[fc + k * 2 + 1]! << 8);
    let ch = units.get(v);
    if (ch === undefined) {
      const s = decode8(Uint8Array.from(v < 0x100 ? [v] : [v >> 8, v & 0xff]), encoding);
      ch = s.length === 1 ? s : "\ufffd"; // one character per CP, whatever the bytes
      units.set(v, ch);
    }
    out += ch;
  }
  return out;
}
const units16 = new Map<string, Map<number, string>>();

/** A Word 6 string table: total byte size (u16), then 1-byte-length strings. */
export function parseSttb6(buf: Uint8Array, fc: number, lcb: number, encoding: string): string[] {
  const out: string[] = [];
  if (lcb < 2 || fc + lcb > buf.length) return out;
  const end = fc + Math.min(lcb, buf[fc]! | (buf[fc + 1]! << 8));
  for (let at = fc + 2; at < end;) {
    const n = buf[at]!;
    out.push(decode8(buf.subarray(at + 1, Math.min(end, at + 1 + n)), encoding));
    at += 1 + n;
  }
  return out;
}

/** The Word 6 font table: total size (u16), then FFNs (cbFfnM1, 5 fixed bytes, 8-bit name). */
export function parseFontTable6(buf: Uint8Array, fc: number, lcb: number, encoding: string): string[] {
  const names: string[] = [];
  if (lcb < 2 || fc + lcb > buf.length) return names;
  const end = fc + Math.min(lcb, buf[fc]! | (buf[fc + 1]! << 8));
  for (let at = fc + 2; at < end;) {
    const cb = buf[at]! + 1;
    const name = buf.subarray(at + 6, Math.min(end, at + cb));
    const z = name.indexOf(0);
    names.push(decode8(z >= 0 ? name.subarray(0, z) : name, CHS_CP[buf[at + 4]!] ?? encoding));
    at += cb;
  }
  return names;
}

// Operand size of each Word 6 sprm: a number of bytes, V = a one-byte size first, W = a two-byte
// size first (the table definitions). Unlisted opcodes end the walk: their size is unknown.
const V = -1, W = -2;
const SIZE6: Record<number, number> = {
  0: 0, 2: 2, 3: V, 4: 1, 5: 1, 6: 1, 7: 1, 8: 1, 9: 1, 10: 1, 11: 1, 12: V, 13: 1, 14: 1, 15: V,
  16: 2, 17: 2, 18: 2, 19: 2, 20: 4, 21: 2, 22: 2, 23: V, 24: 1, 25: 1, 26: 2, 27: 2, 28: 2, 29: 1,
  30: 2, 31: 2, 32: 2, 33: 2, 34: 2, 35: 2, 36: 2, 37: 1, 38: 2, 39: 2, 40: 2, 41: 2, 42: 2, 43: 2,
  44: 1, 45: 2, 46: 2, 47: 2, 48: 2, 49: 2, 50: 1, 51: 1, 52: V, 53: 1, 54: 1, 55: 1, 56: 1, 57: 1,
  58: 1, 59: 2, 60: 2, 61: 1,
  65: 1, 66: 1, 67: 1, 68: V, 69: 2, 70: 4, 71: 1, 72: 2, 73: 3, 74: V, 75: 1,
  80: 2, 81: V, 82: 0, 83: 0, 85: 1, 86: 1, 87: 1, 88: 1, 89: 1, 90: 1, 91: 1, 92: 1, 93: 2, 94: 1,
  95: 3, 96: 2, 97: 2, 98: 1, 99: 2, 100: 1, 101: 2, 102: 1, 103: V, 104: 1, 105: V, 106: V,
  107: 2, 108: V, 109: 2, 110: 2, 117: 1, 118: 1, 119: 1, 120: V, 121: 2, 122: 2, 123: 2, 124: 2,
  131: 1, 132: 1, 133: V, 136: 3, 137: 3, 138: 1, 139: 1, 140: 2, 141: 2, 142: 1, 143: 1, 144: 2,
  145: 2, 146: 1, 147: 1, 148: 2, 149: 2, 150: 1, 151: 1, 152: 1, 153: 1, 154: 2, 155: 2, 156: 2,
  157: 2, 158: 1, 159: 1, 160: 2, 161: 2, 162: 1, 163: 1, 164: 2, 165: 2, 166: 2, 167: 2, 168: 2,
  169: 2, 170: 2, 171: 2,
  182: 2, 183: 2, 184: 2, 185: 1, 186: 1, 187: 12, 188: W, 189: 2, 190: W, 191: V, 192: 4, 193: 5,
  194: 4, 195: 2, 196: 4, 197: 2, 198: 2, 199: 5, 200: 4,
};

/** A Word 6 sprm's operand size: bytes, -1 (one-byte size first), -2 (two-byte size first) or undefined. */
export const sprmSize6 = (op: number): number | undefined => SIZE6[op];

// Word 6 opcode -> the Word 97 sprm with the same operand.
const SAME: Record<number, number> = {
  5: 0x2403, 7: 0x2405, 8: 0x2406, 9: 0x2407, 16: 0x840e, 17: 0x840f, 19: 0x8411, 20: 0x6412,
  21: 0xa413, 22: 0xa414, 24: 0x2416, 25: 0x2417, 26: 0x8418, 27: 0x8419, 28: 0x841a, 29: 0x261b,
  37: 0x2423, 45: 0x442b, 47: 0x442d, 48: 0x842e, 49: 0x842f, 51: 0x2431,
  65: 0x0800, 66: 0x0801, 67: 0x0802, 69: 0x4804, 70: 0x6805, 71: 0x0806, 75: 0x080a,
  85: 0x0835, 86: 0x0836, 87: 0x0837, 88: 0x0838, 89: 0x0839, 90: 0x083a, 91: 0x083b, 92: 0x083c,
  93: 0x4a4f, 94: 0x2a3e, 97: 0x486d, 99: 0x4a43, 101: 0x4845, 104: 0x2a48, 117: 0x0855, 118: 0x0856,
  142: 0x3009, 143: 0x300a, 144: 0x500b, 145: 0x900c, 156: 0xb017, 157: 0xb018, 162: 0x301d,
  164: 0xb01f, 165: 0xb020, 166: 0xb021, 167: 0xb022, 168: 0x9023, 169: 0x9024, 170: 0xb025,
  182: 0x5400, 183: 0x9601, 184: 0x9602, 185: 0x3403, 186: 0x3404, 189: 0x9407,
};

const ICO_RGB = [
  [0, 0, 0], [0, 0, 0], [0, 0, 255], [0, 255, 255], [0, 255, 0], [255, 0, 255], [255, 0, 0], [255, 255, 0],
  [255, 255, 255], [0, 0, 128], [0, 128, 128], [0, 128, 0], [128, 0, 128], [128, 0, 0], [128, 128, 0],
  [128, 128, 128], [192, 192, 192],
];

// A Word 6 two-byte BRC as a Word 97 BRC80 (width in eighths of a point, type, ico, space).
function brc80(w: number): number[] {
  const width = w & 7, type = (w >> 3) & 3, ico = (w >> 6) & 31, space = (w >> 11) & 31;
  if (!width && !type) return [0, 0, 0, 0];
  if (width === 6) return [6, 6, ico, space]; // dotted
  if (width === 7) return [6, 7, ico, space]; // dashed
  return [Math.max(1, width) * 6, type || 1, ico, space];
}

// sprmTDefTable: Word 6 TCs are 10 bytes (rgf + four 2-byte BRCs); Word 97 wants 20.
function tdef97(v: Uint8Array): number[] {
  const n = v[0] ?? 0;
  const head = 1 + (n + 1) * 2;
  const out = [...v.subarray(0, Math.min(v.length, head))];
  for (let k = 0, o = head; k < n && o + 2 <= v.length; k++, o += 10) {
    out.push(v[o]!, v[o + 1]!, 0, 0);
    for (let s = 0; s < 4; s++) {
      const at = o + 2 + s * 2;
      out.push(...brc80(at + 2 <= v.length ? v[at]! | (v[at + 1]! << 8) : 0));
    }
  }
  return out;
}

/** Word 6 autonumbering met while reading paragraphs: each distinct ANLD + level gets a
 *  provisional list id, which ww6ListTables turns into real lists once the text is read. */
export interface Ww6Numbering { keys: Map<string, number>; entries: { anld: Uint8Array; lvl: number }[]; olst?: Uint8Array }

/** The first section's outline numbering (sprmSOlstAnm): an OLST, nine ANLVs then the shared text. */
export function ww6Olst(wd: Uint8Array): Uint8Array | undefined {
  const sed = ww6Fc(wd, 6);
  if (sed.lcb < 16) return undefined;
  const n = Math.floor((sed.lcb - 4) / 16);
  for (let k = 0; k < n; k++) {
    const at = sed.fc + (n + 1) * 4 + k * 12 + 2;
    const fcSepx = (wd[at]! | (wd[at + 1]! << 8) | (wd[at + 2]! << 16) | (wd[at + 3]! << 24)) >>> 0;
    if (fcSepx === 0xffffffff || fcSepx + 2 > wd.length) continue;
    const o = findSprm6(wd.subarray(fcSepx + 2, Math.min(wd.length, fcSepx + 2 + (wd[fcSepx]! | (wd[fcSepx + 1]! << 8)))), 133);
    if (o && o.length >= 148) return o;
  }
  return undefined;
}

// Outline level `lvl` (0-based) of an OLST as a Word 6 ANLD: its ANLV, then its text. Each level's
// text follows the previous levels' in the shared array (cxchTextAfter is a level's text length).
function olstAnld(olst: Uint8Array, lvl: number): Uint8Array {
  const anld = new Uint8Array(52);
  anld.set(olst.subarray(lvl * 16, lvl * 16 + 16));
  let off = 0;
  for (let k = 0; k < lvl; k++) off += olst[k * 16 + 2] ?? 0;
  const chars = olst.subarray(148);
  if (off + (anld[2] ?? 0) > chars.length) off = 0;
  anld.set(chars.subarray(off, off + 32), 20);
  return anld;
}

/** Translate a Word 6 grpprl to the Word 97 sprms the reader decodes; the rest is dropped.
 *  With `num`, a paragraph's autonumber (sprmPAnld, sprmPNLvlAnm) becomes a provisional list. */
export function grpprl6to8(g: Uint8Array, num?: Ww6Numbering): Uint8Array {
  const out: number[] = [];
  let anld: Uint8Array | undefined, nLvl = -1;
  const op16 = (op: number, v: ArrayLike<number>) => { out.push(op & 0xff, op >> 8); for (let k = 0; k < v.length; k++) out.push(v[k]!); };
  for (let i = 0; i < g.length;) {
    const op = g[i++]!;
    const size = SIZE6[op];
    if (size === undefined) break;
    let len = size;
    if (size === V) len = g[i++] ?? 0;
    else if (size === W) { len = Math.max(0, (g[i] ?? 0) + ((g[i + 1] ?? 0) << 8) - 1); i += 2; }
    if (i + len > g.length) break;
    const v = g.subarray(i, i + len);
    i += len;
    const same = SAME[op];
    if (same !== undefined) op16(same, v);
    else if (op === 15) op16(0xc60d, [len, ...v]); // sprmPChgTabsPapx
    else if (op === 98) { if (v[0]) op16(0x6870, [...(ICO_RGB[v[0]!] ?? [0, 0, 0]), 0]); } // sprmCIco as sprmCCv; 0 = auto
    else if (op === 68 && len >= 4) op16(0x6a03, v.subarray(0, 4)); // sprmCPicLocation
    else if (op >= 38 && op <= 41) op16(0x6424 + op - 38, brc80(v[0]! | (v[1]! << 8)));
    else if (op === 190) { const t = tdef97(v); op16(0xd608, [(t.length + 1) & 0xff, (t.length + 1) >> 8, ...t]); }
    else if (op === 12) anld = v; // sprmPAnld
    else if (op === 13) nLvl = v[0] ?? -1; // sprmPNLvlAnm: 1..9 outline level, 10 numbered, 11 bulleted
  }
  // an outline level with no ANLD of its own numbers as the section's outline list says
  if (num && !anld && nLvl >= 1 && nLvl <= 9 && num.olst) anld = olstAnld(num.olst, nLvl - 1);
  if (num && nLvl === 0) op16(0x460b, [0, 0]); // numbering turned off over a numbered style
  if (num && anld && anld.length >= 20 && nLvl >= 1 && nLvl <= 11) {
    const key = `${nLvl}:${Array.from(anld).join(",")}`;
    let id = num.keys.get(key);
    if (id === undefined) { num.entries.push({ anld: anld.slice(), lvl: nLvl }); num.keys.set(key, (id = num.entries.length)); }
    op16(0x460b, [id & 0xff, id >> 8]); // sprmPIlfo
    op16(0x260a, [nLvl <= 9 ? nLvl - 1 : 0]); // sprmPIlvl
  }
  return Uint8Array.from(out);
}

// Symbol-font bullet bytes as the glyph a browser shows.
const BULLET6: Record<number, string> = { 0xb7: "\u2022", 0xa7: "\u25aa", 0xa8: "\u25c6", 0x6f: "o", 0x6e: "\u25a0", 0x71: "\u274f", 0x76: "\u2756", 0xd8: "\u27a2", 0xfc: "\u2713", 0x2d: "-", 0x3e: ">" };

/** One ANLD (Word 6: 20 bytes, then 32 8-bit chars of text before and after the number) as a list level. */
function anldLevel(anld: Uint8Array, lvl: number, bullet: boolean, encoding: string, prev: boolean): DocListLevel {
  const before = Math.min(32, anld[1] ?? 0), after = Math.max(before, Math.min(32, anld[2] ?? 0));
  const chars = anld.subarray(20, 52);
  const nfc = anld[0] ?? 0;
  const start = (anld[10] ?? 0) | ((anld[11] ?? 0) << 8);
  let text = "";
  const nums: number[] = [];
  if (bullet || nfc === 23) {
    const b = chars.subarray(0, Math.max(1, after));
    text = Array.from(b, (c) => BULLET6[c] ?? (c >= 0x80 || c < 0x20 ? "\u2022" : String.fromCharCode(c))).join("").trim() || "\u2022";
  } else {
    text = decode8(chars.subarray(0, before), encoding);
    // fPrev: the higher outline levels' numbers come first ("1.2.")
    for (let k = prev ? 0 : lvl; k <= lvl; k++) { nums.push(text.length + 1); text += String.fromCharCode(k) + (k < lvl ? "." : ""); }
    text += decode8(chars.subarray(before, after), encoding);
  }
  return { start: start || 1, nfc: bullet ? 23 : nfc, legal: false, noRestart: false, restartLim: 0, nums, follow: 0, text, raw: new Uint8Array(0), fonts: [] };
}

/** Word 6 autonumbered paragraphs as real lists. Numbered and bulleted paragraphs (levels 10, 11)
 *  form a list per unbroken run; outline levels 1..9 share one nine-level list. Each paragraph's
 *  provisional id is replaced by its list's ilfo. */
export function ww6ListTables(num: Ww6Numbering, text: string, paraAt: (cp: number) => { ilfo?: number; ilvl?: number } | undefined, encoding: string): DocLists | null {
  if (!num.entries.length) return null;
  const lists: DocList[] = [], lfos: DocLfo[] = [];
  const add = (levels: DocListLevel[]): number => {
    const lsid = 0x6000 + lists.length;
    lists.push({ lsid, raw: new Uint8Array(28), levels });
    lfos.push({ lsid, raw: new Uint8Array(16), data: new Uint8Array(0), starts: new Map(), formats: new Map(), dataLevels: [] });
    return lfos.length;
  };
  const done = new Set<object>();
  let outline = 0, outlineLevels: DocListLevel[] = [];
  let runIlfo = 0, runId = 0;
  for (let cp = 0; cp < text.length;) {
    const end = text.slice(cp).search(/[\r\x07]/);
    const next = end < 0 ? text.length : cp + end + 1;
    const pp = paraAt(cp);
    if (pp && done.has(pp)) { cp = next; continue; } // already mapped (one run over several paragraphs)
    if (pp) done.add(pp);
    const id = pp?.ilfo ?? 0;
    const e = id > 0 ? num.entries[id - 1] : undefined;
    if (!e) { if (text.slice(cp, next - 1).trim()) runId = 0; cp = next; continue; } // an empty paragraph keeps the run
    if (e.lvl <= 9) {
      if (!outline) { outlineLevels = Array.from({ length: 9 }, (_, k) => anldLevel(new Uint8Array(52), k, false, encoding, false)); outline = add(outlineLevels); }
      outlineLevels[e.lvl - 1] = anldLevel(e.anld, e.lvl - 1, false, encoding, ((e.anld[3] ?? 0) & 4) !== 0);
      pp!.ilfo = outline;
    } else {
      if (runId !== id) { runIlfo = add([anldLevel(e.anld, 0, e.lvl === 11, encoding, false)]); runId = id; }
      pp!.ilfo = runIlfo;
    }
    cp = next;
  }
  return { lists, lfos };
}

/** A Word 6 bin table: (n+1) FCs then n two-byte page numbers, completed by consecutive pages. */
export function bteePages6(buf: Uint8Array, fc: number, lcb: number, cpn: number): number[] {
  const pns: number[] = [];
  if (lcb >= 10 && fc + lcb <= buf.length) {
    const n = Math.floor((lcb - 4) / 6);
    const base = fc + (n + 1) * 4;
    for (let k = 0; k < n; k++) pns.push(buf[base + k * 2]! | (buf[base + k * 2 + 1]! << 8));
  }
  // A fast-saved file lists only the first pages; the rest follow the last one listed.
  while (pns.length && pns.length < cpn && pns.length < 4096) pns.push(pns[pns.length - 1]! + 1);
  return pns;
}

/** The operand of the first `op` in a Word 6 grpprl, or undefined. */
export function findSprm6(g: Uint8Array, op: number): Uint8Array | undefined {
  for (let i = 0; i < g.length;) {
    const o = g[i++]!;
    const size = SIZE6[o];
    if (size === undefined) return undefined;
    let len = size;
    if (size === V) len = g[i++] ?? 0;
    else if (size === W) { len = Math.max(0, (g[i] ?? 0) + ((g[i + 1] ?? 0) << 8) - 1); i += 2; }
    if (o === op) return g.subarray(i, i + len);
    i += len;
  }
  return undefined;
}

// Word 6 lists only the header/footer stories that exist: the note separators first, then per
// section the ones its sprmSGprfIhdt bits name (even/odd header, even/odd footer, first header,
// first footer). Spread them over the Word 97 layout: 6 separator slots, then 6 per section.
export function ww6HddSlots(wd: Uint8Array, hdd: { fc: number; lcb: number }, sed: { fc: number; lcb: number }): [number, number][] | undefined {
  if (hdd.lcb < 8) return undefined;
  const u32 = (o: number) => (wd[o]! | (wd[o + 1]! << 8) | (wd[o + 2]! << 16) | (wd[o + 3]! << 24)) >>> 0;
  const cps: number[] = [];
  for (let k = 0; k < hdd.lcb / 4; k++) cps.push(u32(hdd.fc + k * 4));
  const stories = cps.length - 1;
  const masks: number[] = [];
  const nSed = sed.lcb >= 16 ? Math.floor((sed.lcb - 4) / 16) : 0;
  for (let k = 0; k < nSed; k++) {
    const fcSepx = u32(sed.fc + (nSed + 1) * 4 + k * 12 + 2);
    let m = 0;
    if (fcSepx !== 0xffffffff && fcSepx + 2 <= wd.length) {
      const g = wd.subarray(fcSepx + 2, fcSepx + 2 + (wd[fcSepx]! | (wd[fcSepx + 1]! << 8)));
      m = findSprm6(g, 153)?.[0] ?? 0;
    }
    masks.push(m & 0x3f);
  }
  const bits = (m: number) => { let n = 0; for (; m; m &= m - 1) n++; return n; };
  let next = Math.max(0, stories - masks.reduce((a, m) => a + bits(m), 0)); // separators come first
  const out: [number, number][] = [];
  const empty = () => out.push([0, 0]);
  const take = () => { if (next < stories) { out.push([cps[next]!, cps[next + 1]!]); next++; } else empty(); };
  for (let s = 0; s < 6; s++) empty(); // separators: not shown
  for (const m of masks.length ? masks : [0]) for (let b = 0; b < 6; b++) (m >> b) & 1 ? take() : empty();
  return out;
}

/** Each font's character set (FFN chs), by font index. */
export function fontCharsets6(buf: Uint8Array, fc: number, lcb: number): number[] {
  const out: number[] = [];
  if (lcb < 2 || fc + lcb > buf.length) return out;
  const end = fc + Math.min(lcb, buf[fc]! | (buf[fc + 1]! << 8));
  for (let at = fc + 2; at + 5 < end; at += buf[at]! + 1) out.push(buf[at + 4]!);
  return out;
}

/** The code page most of the text's runs ask for through their font, else `fallback`. */
export function ww6TextEncoding(runs: { fcStart: number; fcEnd: number; props: { ftc?: number } }[], defFtc: number | undefined, chs: number[], fallback: string): string {
  const weight = new Map<number, number>();
  for (const r of runs) {
    const c = chs[r.props.ftc ?? defFtc ?? 0];
    if (c === undefined || c === 2 || c === 255) continue; // symbol and OEM fonts say nothing
    weight.set(c, (weight.get(c) ?? 0) + Math.max(0, r.fcEnd - r.fcStart));
  }
  let best = -1, most = 0;
  for (const [c, w] of weight) if (w > most) { best = c; most = w; }
  return (best > 0 && CHS_CP[best]) || fallback;
}

/** A Word 6 fc/lcb pair by its Word 97 index: pairs from 38 on sit after the FKP page counts,
 *  at 0x192 (Word 97's unused 38 and 39 are Word 6's drawing object tables). */
export function ww6Fc(wd: Uint8Array, index: number): { fc: number; lcb: number } {
  const at = index < 38 ? 0x58 + index * 8 : 0x192 + (index - 38) * 8;
  const u32 = (o: number) => (wd[o]! | (wd[o + 1]! << 8) | (wd[o + 2]! << 16) | (wd[o + 3]! << 24)) >>> 0;
  if (at + 8 > wd.length || at + 8 > u32(0x18)) return { fc: 0, lcb: 0 }; // the FIB ends where the text starts (fcMin)
  const fc = u32(at), lcb = u32(at + 4);
  return lcb && fc + lcb <= wd.length ? { fc, lcb } : { fc: 0, lcb: 0 };
}

/** Back-to-back 8-bit Pascal strings (Word 6 comment authors). */
export function parsePascalGroup(buf: Uint8Array, fc: number, lcb: number, encoding: string): string[] {
  const out: string[] = [];
  for (let at = fc, end = Math.min(buf.length, fc + lcb); at < end;) {
    const n = buf[at]!;
    out.push(decode8(buf.subarray(at + 1, Math.min(end, at + 1 + n)), encoding));
    at += 1 + n;
  }
  return out;
}

/** Word 6 comments: reference CPs, text spans and each one's author. The ATRD keeps 8-bit
 *  initials (a count and 9 bytes), then ibst; its size is told from the table's length. */
export function ww6Comments(wd: Uint8Array, ref: { fc: number; lcb: number }, txt: { fc: number; lcb: number }, encoding: string): { refCps: number[]; txtCps: number[]; authors: string[] } | null {
  if (ref.lcb < 8 || txt.lcb < 8) return null;
  const u32 = (o: number) => (wd[o]! | (wd[o + 1]! << 8) | (wd[o + 2]! << 16) | (wd[o + 3]! << 24)) >>> 0;
  const nTxt = txt.lcb / 4 - 2; // spans, then a closing CP and a trailing one
  const cb = [20, 18, 28, 30].find((c) => (ref.lcb - 4) % (4 + c) === 0 && (ref.lcb - 4) / (4 + c) === nTxt)
    ?? [20, 18, 28, 30].find((c) => (ref.lcb - 4) % (4 + c) === 0);
  if (cb === undefined) return null;
  const n = (ref.lcb - 4) / (4 + cb);
  const refCps: number[] = [], txtCps: number[] = [];
  for (let k = 0; k <= n; k++) refCps.push(u32(ref.fc + k * 4));
  for (let k = 0; k < txt.lcb / 4; k++) txtCps.push(u32(txt.fc + k * 4));
  const owners = (() => { const o = ww6Fc(wd, 36); return parsePascalGroup(wd, o.fc, o.lcb, encoding); })();
  const authors: string[] = [];
  for (let k = 0; k < n; k++) {
    const at = ref.fc + (n + 1) * 4 + k * cb;
    const ibst = wd[at + 10]! | (wd[at + 11]! << 8);
    const initials = decode8(wd.subarray(at + 1, at + 1 + Math.min(9, wd[at]!)), encoding);
    authors.push(owners[ibst] || initials || "Author");
  }
  return { refCps, txtCps, authors };
}

/** Word 6 revision authors (sttbfRMark, an 8-bit string table). */
export function ww6RevisionAuthors(wd: Uint8Array, encoding: string): string[] {
  const o = ww6Fc(wd, 51);
  return parseSttb6(wd, o.fc, o.lcb, encoding);
}

// ---------------------------------------------------------------------------
// Word 6 drawing objects: plcfdoaMom gives each drawing's anchor CP and an FDOA (fc of its DO in
// WordDocument, count of its text boxes). A DO is a 10-byte header (dok, cb, bx/by, dhgt, flags)
// and primitives, each a DPHEAD (dpk, cb, xa, ya, dxa, dya in twips) and its own fields.
// ---------------------------------------------------------------------------

/** One drawn primitive, placed in twips from the drawing's reference point. */
interface Prim {
  kind: "line" | "rect" | "roundRect" | "ellipse" | "arc" | "box";
  x: number; y: number; w: number; h: number;
  line?: string; lineW?: number; fill?: string;
  flipH?: boolean; flipV?: boolean;
  story?: number; // a text box: its story in the text box subdocument
}

/** The primitives of one DO; text boxes take the next stories. */
export function readDo6(wd: Uint8Array, fc: number, nextStory: () => number): { prims: Prim[]; bx: number; by: number } | null {
  const u16 = (o: number) => wd[o]! | (wd[o + 1]! << 8);
  const s16 = (o: number) => (u16(o) << 16) >> 16;
  if (fc + 10 > wd.length) return null;
  const cb = u16(fc + 2), end = Math.min(wd.length, fc + cb);
  if (cb < 22) return null;
  const rgb = (o: number) => "#" + [wd[o]!, wd[o + 1]!, wd[o + 2]!].map((b) => b.toString(16).padStart(2, "0")).join("");
  // LINE (lnpc, lnpw, lnps 5 = none) and FILL (dlpcFg, dlpcBg, flpp 0 = none)
  const linePr = (o: number) => (u16(o + 6) === 5 ? {} : { line: rgb(o), lineW: Math.max(0.5, u16(o + 4) / 15) });
  const fillPr = (o: number) => (u16(o + 8) === 0 ? {} : { fill: rgb(o) });
  const prims: Prim[] = [];
  const origin: [number, number][] = [[0, 0]];
  for (let at = fc + 10; at + 12 <= end;) {
    const dpk = wd[at]!, len = u16(at + 2);
    if (len < 12 || at + len > end) break;
    const [ox, oy] = origin[origin.length - 1]!;
    const x = ox + s16(at + 4), y = oy + s16(at + 6), w = s16(at + 8), h = s16(at + 10);
    const d = at + 12;
    if (dpk === 0) { origin.push([x, y]); at += 14; continue; } // a group (its cb spans its children, which are placed from it)
    if (dpk === 8) { if (origin.length > 1) origin.pop(); at += len; continue; }
    const base = { x, y, w: Math.max(0, w), h: Math.max(0, h) };
    if (dpk === 1 && len >= 38) { // xaStart, yaStart, xaEnd, yaEnd, then LINE
      const x1 = s16(d), y1 = s16(d + 2), x2 = s16(d + 4), y2 = s16(d + 6);
      prims.push({ kind: "line", x: x + Math.min(x1, x2), y: y + Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), flipH: x2 < x1, flipV: y2 < y1, ...linePr(d + 8) });
    } else if (dpk === 2 && len >= 40) prims.push({ kind: "box", ...base, ...linePr(d), ...fillPr(d + 8), story: nextStory() });
    else if (dpk === 3 && len >= 38) prims.push({ kind: (u16(d + 24) & 1) ? "roundRect" : "rect", ...base, ...linePr(d), ...fillPr(d + 8) });
    else if (dpk === 4 && len >= 38) prims.push({ kind: "arc", ...base, ...linePr(d), flipH: !!wd[d + 24], flipV: !wd[d + 25] });
    else if (dpk === 5 && len >= 36) prims.push({ kind: "ellipse", ...base, ...linePr(d), ...fillPr(d + 8) });
    else if (dpk === 6 && len >= 50) polyline(d, x, y);
    else if (dpk === 7 && len >= 12 + 8 + 40) { // a callout: its text box, then its leader polyline
      const tb = d + 8;
      prims.push({ kind: "box", x: ox + s16(tb + 4), y: oy + s16(tb + 6), w: Math.max(0, s16(tb + 8)), h: Math.max(0, s16(tb + 10)), ...linePr(tb + 12), ...fillPr(tb + 20), story: nextStory() });
      const pl = tb + 40;
      if (pl + 12 + 38 <= at + len) polyline(pl + 12, ox + s16(pl + 4), oy + s16(pl + 6));
    }
    at += len;
  }
  return { prims, bx: wd[fc + 4]! & 3, by: wd[fc + 5]! & 3 };

  // LINE, FILL, eppsStart/End, SHADOW, xa/yaFirst, xa/yaEnd, then fPolygon + cpt and the points:
  // drawn as its segments.
  function polyline(d: number, x: number, y: number): void {
    const lp = linePr(d);
    const n = u16(d + 36) & 0x7fff, closed = (u16(d + 36) & 0x8000) !== 0;
    const pts: [number, number][] = [];
    for (let k = 0; k < n && d + 38 + k * 4 + 4 <= wd.length; k++) pts.push([s16(d + 38 + k * 4), s16(d + 40 + k * 4)]);
    if (closed && pts.length > 2) pts.push(pts[0]!);
    for (let k = 1; k < pts.length; k++) {
      const [x1, y1] = pts[k - 1]!, [x2, y2] = pts[k]!;
      prims.push({ kind: "line", x: x + Math.min(x1, x2), y: y + Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), flipH: x2 < x1, flipV: y2 < y1, ...lp });
    }
  }
}

/** A primitive as the editor's shape markup (a new shape to the writer), floating in front of the text. */
function primHtml(p: Prim, z: number, relh: string, relv: string, text?: string): string {
  const r2 = (n: number) => Math.round(n * 100) / 100;
  const w = r2(p.w / 15), h = r2(p.h / 15), x = r2(p.x / 15), y = r2(p.y / 15);
  const prst = p.kind === "box" ? undefined : p.kind;
  const look: Look = { fill: p.kind === "line" || p.kind === "arc" ? undefined : p.fill?.slice(1), line: p.line?.slice(1), lineW: p.line ? r2(p.lineW ?? 1) : undefined };
  const flip = (p.flipH ? "h" : "") + (p.flipV ? "v" : "");
  const geom = prst ? geomSvg(presetSpPr(prst, "", "", !!p.flipH, !!p.flipV) as unknown as Element, w, h, look) : undefined;
  if (!geom && prst === "ellipse") look.radius = "50%";
  else if (!geom && prst === "roundRect") look.radius = "16.7%";
  const css = [`width:${w}px`, `height:${h}px`];
  if (look.fill) css.push(`background-color:#${look.fill}`);
  if (look.line) css.push(`border:${look.lineW}px solid #${look.line}`);
  if (look.radius) css.push(`border-radius:${look.radius}`);
  const body = p.kind === "line" || p.kind === "arc" ? ""
    : `<span class="docx-shape-body" contenteditable="true" style="padding:3px 6px 3px 6px">${inlineBlocks(text ?? "") || `<span class="docx-tb-p"${prst ? ' style="text-align:center"' : ""}><br></span>`}</span>`;
  const attrs = [...(prst ? [`data-shape-prst="${prst}"`] : []), ...(flip ? [`data-shape-flip="${flip}"`] : []),
    'data-shape-wrap="front"', 'data-shape-align="left"', `data-shape-z="${z}"`, `data-shape-relh="${relh}"`, `data-shape-relv="${relv}"`,
    `data-shape-x="${x}"`, `data-shape-y="${y}"`, `style="left:${x}px;top:${y}px"`];
  return `<span class="docx-shape" contenteditable="false" ${attrs.join(" ")}><span class="docx-shape-box"${geom ? " data-geom" : ""} style="${css.join(";")}">${geom ?? ""}${body}</span></span>`;
}

/** Word 6 drawings as shape markup by anchor CP: the main text's (plcfdoaMom, 38) or the header
 *  document's (plcfdoaHdr, 39). `story(k)` renders text box story k (block HTML). */
export function ww6Drawings(wd: Uint8Array, story: (k: number) => string | undefined, plc = 38): Map<number, string> {
  const out = new Map<number, string>();
  const doa = ww6Fc(wd, plc);
  if (doa.lcb < 14 || (doa.lcb - 4) % 10 !== 0) return out;
  const u32 = (o: number) => (wd[o]! | (wd[o + 1]! << 8) | (wd[o + 2]! << 16) | (wd[o + 3]! << 24)) >>> 0;
  const n = (doa.lcb - 4) / 10;
  let nextStory = 0, z = 0;
  for (let k = 0; k < n; k++) {
    const cp = u32(doa.fc + k * 4);
    const fdoa = doa.fc + (n + 1) * 4 + k * 6;
    let d: ReturnType<typeof readDo6> = null;
    try { d = readDo6(wd, u32(fdoa), () => nextStory++); } catch { d = null; }
    if (!d) continue;
    // bx 0 margin, 1 page, 2 column; by 0 margin, 1 page, 2 paragraph
    const relh = d.bx === 1 ? "page" : "margin", relv = d.by === 1 ? "page" : d.by === 0 ? "margin" : "para";
    const html = d.prims.map((p) => primHtml(p, ++z, relh, relv, p.story !== undefined ? story(p.story) : undefined)).join("");
    if (html) out.set(cp, (out.get(cp) ?? "") + html);
  }
  return out;
}

/** The Word 6 text box stories' CP ranges (relative to the subdocument): PlcftxbxTxt has no data
 *  per entry, and its last entry is a closing one. */
export function ww6BoxStories(wd: Uint8Array, index = 56): [number, number][] {
  const plc = ww6Fc(wd, index); // 56 main text boxes, 58 header ones
  const u32 = (o: number) => (wd[o]! | (wd[o + 1]! << 8) | (wd[o + 2]! << 16) | (wd[o + 3]! << 24)) >>> 0;
  const cps: number[] = [];
  for (let k = 0; k < plc.lcb / 4; k++) cps.push(u32(plc.fc + k * 4));
  const out: [number, number][] = [];
  for (let k = 0; k + 2 < cps.length; k++) out.push([cps[k]!, cps[k + 1]!]);
  return out;
}
