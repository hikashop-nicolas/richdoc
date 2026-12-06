// List definitions of a .doc (PlfLst + PlfLfo), read in full so the reader can show each
// paragraph's real number and the writer can carry the source definitions back unchanged.

export interface DocListLevel {
  start: number; // iStartAt
  nfc: number; // number format (0 arabic, 1/2 roman, 3/4 letter, 23 bullet, 255 none, ...)
  legal: boolean; // fLegal: every placeholder shows in arabic
  noRestart: boolean; // fNoRestart: ilvlRestartLim decides when the level restarts
  restartLim: number; // ilvlRestartLim
  nums: number[]; // rgbxchNums: 1-based placeholder positions in the number text, 0 ends
  follow: number; // ixchFollow: 0 tab, 1 space, 2 nothing
  text: string; // number text; a char below 9 is a placeholder for that level
  raw: Uint8Array; // the whole LVL as stored
  fonts: { at: number; ftc: number }[]; // ftc operands inside raw (for remapping)
}

export interface DocList {
  lsid: number;
  raw: Uint8Array; // the 28-byte LSTF
  levels: DocListLevel[]; // 1 for a simple list, else 9
}

export interface DocLfo {
  lsid: number;
  raw: Uint8Array; // the 16-byte LFO
  data: Uint8Array; // its LFOData (cp + LFOLVLs)
  starts: Map<number, number>; // level -> start override (fStartAt)
  formats: Map<number, DocListLevel>; // level -> replacement LVL (fFormatting)
  dataLevels: { at: number; level: DocListLevel }[]; // LVLs inside data, for remapping
}

export interface DocLists {
  lists: DocList[];
  lfos: DocLfo[];
}

const FTC_SPRMS = new Set([0x4a4f, 0x4a50, 0x4a51, 0x4a5e]); // sprmCRgFtc0/1/2, sprmCFtcBi

/** Operand offsets of every font sprm in a CHPX grpprl. */
function fontOperands(g: Uint8Array, base: number): { at: number; ftc: number }[] {
  const out: { at: number; ftc: number }[] = [];
  let i = 0;
  while (i + 2 <= g.length) {
    const op = g[i]! | (g[i + 1]! << 8);
    i += 2;
    const spra = (op >> 13) & 7;
    const len = spra === 6 ? g[i++]! : [1, 1, 2, 4, 2, 2, 0, 3][spra]!;
    if (FTC_SPRMS.has(op) && i + 2 <= g.length) out.push({ at: base + i, ftc: g[i]! | (g[i + 1]! << 8) });
    i += len;
  }
  return out;
}

/** One LVL at `at`; returns it and the offset just past it. */
function readLvl(t: Uint8Array, dv: DataView, at: number): { level: DocListLevel; end: number } {
  const flags = t[at + 5]!;
  const nums: number[] = [];
  for (let k = 0; k < 9; k++) nums.push(t[at + 6 + k]!);
  const cbChpx = t[at + 24]!;
  const cbPapx = t[at + 25]!;
  const chpxAt = at + 28 + cbPapx;
  let p = chpxAt + cbChpx;
  const cch = dv.getUint16(p, true);
  let text = "";
  for (let k = 0; k < cch; k++) text += String.fromCharCode(dv.getUint16(p + 2 + k * 2, true));
  p += 2 + cch * 2;
  const raw = t.slice(at, p);
  return {
    level: {
      start: dv.getInt32(at, true),
      nfc: t[at + 4]!,
      legal: (flags & 0x04) !== 0,
      noRestart: (flags & 0x08) !== 0,
      restartLim: t[at + 26]!,
      nums,
      follow: t[at + 15]!,
      text,
      raw,
      fonts: fontOperands(t.subarray(chpxAt, chpxAt + cbChpx), chpxAt - at),
    },
    end: p,
  };
}

/** Parse PlfLst and PlfLfo from the table stream; null when absent or unreadable. */
export function parseDocLists(t: Uint8Array, lst: { fc: number; lcb: number }, lfo: { fc: number; lcb: number }): DocLists | null {
  if (!lst.lcb || !lfo.lcb) return null;
  try {
    const dv = new DataView(t.buffer, t.byteOffset, t.byteLength);
    const cLst = dv.getInt16(lst.fc, true);
    if (cLst <= 0) return null;
    const lists: DocList[] = [];
    for (let i = 0; i < cLst; i++) {
      const at = lst.fc + 2 + i * 28;
      lists.push({ lsid: dv.getInt32(at, true), raw: t.slice(at, at + 28), levels: [] });
    }
    let at = lst.fc + 2 + cLst * 28;
    for (const l of lists) {
      const simple = (l.raw[26]! & 0x01) !== 0;
      for (let k = 0; k < (simple ? 1 : 9); k++) {
        const r = readLvl(t, dv, at);
        l.levels.push(r.level);
        at = r.end;
      }
    }
    const lfoMac = dv.getInt32(lfo.fc, true);
    if (lfoMac < 0 || lfoMac > 0x7ffe) return null;
    const lfos: DocLfo[] = [];
    for (let i = 0; i < lfoMac; i++) {
      const o = lfo.fc + 4 + i * 16;
      lfos.push({ lsid: dv.getInt32(o, true), raw: t.slice(o, o + 16), data: new Uint8Array(0), starts: new Map(), formats: new Map(), dataLevels: [] });
    }
    // LFOData follows the LFO array: cp, then clfolvl LFOLVLs, each optionally with a LVL.
    let d = lfo.fc + 4 + lfoMac * 16;
    for (const f of lfos) {
      const begin = d;
      const clfolvl = f.raw[12]!;
      d += 4;
      for (let k = 0; k < clfolvl; k++) {
        const startAt = dv.getInt32(d, true);
        const fl = dv.getUint32(d + 4, true);
        const ilvl = fl & 0x0f;
        d += 8;
        if (fl & 0x10) f.starts.set(ilvl, startAt);
        if (fl & 0x20) {
          const r = readLvl(t, dv, d);
          f.formats.set(ilvl, r.level);
          f.dataLevels.push({ at: d - begin, level: r.level });
          d = r.end;
        }
      }
      f.data = t.slice(begin, d);
    }
    return { lists, lfos };
  } catch {
    return null; // a table we cannot make sense of is not worth failing the whole read for
  }
}

const ROMAN: [number, string][] = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
const roman = (n: number): string => { let s = ""; for (const [v, r] of ROMAN) while (n >= v) { s += r; n -= v; } return s; };
const letters = (n: number): string => { const c = String.fromCharCode(97 + ((n - 1) % 26)); return c.repeat(Math.floor((n - 1) / 26) + 1); };
const CJK_DIGITS = "〇一二三四五六七八九";
const cjkCount = (n: number): string => {
  if (n <= 0) return String(n);
  if (n < 10) return CJK_DIGITS[n]!;
  if (n < 100) { const t = Math.floor(n / 10), u = n % 10; return (t > 1 ? CJK_DIGITS[t] : "") + "十" + (u ? CJK_DIGITS[u] : ""); }
  return String(n).split("").map((c) => CJK_DIGITS[+c]).join("");
};
const fullWidth = (s: string): string => s.replace(/[0-9]/g, (c) => String.fromCharCode(c.charCodeAt(0) + 0xfee0));
const cycle = (set: string, n: number): string => set[(n - 1) % set.length] ?? String(n);
const AIUEO = "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン";
const IROHA = "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス";

/** A counter value in a Word number format. */
export function formatNumber(n: number, nfc: number): string {
  switch (nfc) {
    case 1: return roman(n).toUpperCase();
    case 2: return roman(n);
    case 3: return letters(n).toUpperCase();
    case 4: return letters(n);
    case 5: { const s = n % 100 >= 11 && n % 100 <= 13 ? "th" : (["th", "st", "nd", "rd"][n % 10] ?? "th"); return `${n}${s}`; }
    case 10: return String(n).split("").map((c) => CJK_DIGITS[+c]).join("");
    case 11: case 37: case 33: case 39: case 35: return cjkCount(n);
    case 12: return cycle(AIUEO, n);
    case 13: return cycle(IROHA, n);
    case 14: case 19: return fullWidth(String(n));
    case 18: return n >= 1 && n <= 20 ? String.fromCharCode(0x245f + n) : String(n);
    case 22: return n < 10 ? `0${n}` : String(n);
    case 30: return cycle("甲乙丙丁戊己庚辛壬癸", n);
    case 31: return cycle("子丑寅卯辰巳午未申酉戌亥", n);
    case 23: case 255: return "";
    default: return String(n);
  }
}

// Symbol / Wingdings private-use bullets, as the Unicode glyph a browser can show.
const PUA_BULLETS: Record<number, string> = { 0xf0b7: "•", 0xf0a7: "▪", 0xf06f: "o", 0xf0d8: "➢", 0xf0fc: "✓", 0xf076: "❖", 0xf0a8: "◆", 0xf06e: "■", 0xf0e0: "➔", 0xf0b2: "◇", 0xf0de: "➞" };

export interface ListLabel {
  text: string; // the marker as Word would show it ("2.3.1", "a)", "•")
  ordered: boolean;
  follow: number;
}

/** Word's running numbers over a document, one paragraph at a time. */
export class ListNumberer {
  private counters = new Map<number, (number | undefined)[]>(); // lsid -> per-level counter
  private seenLfo = new Set<number>();
  constructor(private readonly lists: DocLists) {}

  private level(ilfo: number, ilvl: number): { list: DocList; lvl: DocListLevel; lfo: DocLfo } | null {
    const lfo = this.lists.lfos[ilfo - 1];
    if (!lfo) return null;
    const list = this.lists.lists.find((l) => l.lsid === lfo.lsid);
    if (!list) return null;
    const lvl = lfo.formats.get(ilvl) ?? list.levels[Math.min(ilvl, list.levels.length - 1)];
    return lvl ? { list, lvl, lfo } : null;
  }

  /** The next label for a paragraph of list `ilfo` at level `ilvl`, or null if not a list. */
  next(ilfo: number, ilvl: number): ListLabel | null {
    const hit = this.level(ilfo, ilvl);
    if (!hit) return null;
    const { list, lvl, lfo } = hit;
    const c = this.counters.get(list.lsid) ?? this.counters.set(list.lsid, []).get(list.lsid)!;
    const startOf = (k: number): number => lfo.starts.get(k) ?? (lfo.formats.get(k) ?? list.levels[Math.min(k, list.levels.length - 1)])?.start ?? 1;
    if (!this.seenLfo.has(ilfo)) {
      this.seenLfo.add(ilfo);
      for (const k of lfo.starts.keys()) c[k] = undefined; // a start override restarts the level
    }
    c[ilvl] = c[ilvl] == null ? startOf(ilvl) : c[ilvl]! + 1;
    for (let k = ilvl + 1; k < 9; k++) {
      const deeper = list.levels[Math.min(k, list.levels.length - 1)];
      // A level restarts after any higher level, unless fNoRestart limits it to some of them.
      if (!deeper?.noRestart || ilvl < deeper.restartLim) c[k] = undefined;
    }
    let text = "";
    const placeholders = new Set(lvl.nums.filter((n) => n > 0).map((n) => n - 1));
    for (let i = 0; i < lvl.text.length; i++) {
      const code = lvl.text.charCodeAt(i);
      if (placeholders.has(i) && code < 9) {
        const ref = list.levels[Math.min(code, list.levels.length - 1)];
        const v = c[code] ?? startOf(code);
        const nfc = code === ilvl ? lvl.nfc : ref?.nfc ?? 0;
        text += formatNumber(v, lvl.legal ? 0 : nfc);
      } else text += PUA_BULLETS[code] ?? lvl.text[i];
    }
    return { text, ordered: lvl.nfc !== 23 && lvl.nfc !== 255, follow: lvl.follow };
  }
}
