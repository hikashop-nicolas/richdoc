// Legacy form fields (FORMTEXT / FORMCHECKBOX / FORMDROPDOWN): their state lives in the Data
// stream as a NilPICFAndBinData (lcb, cbHeader, 62 ignored bytes) whose payload is an FFData
// ([MS-DOC] 2.9.75): version, bits, cch, hps, then name, default text, default state, format,
// help, status and macro strings, and a dropdown's entries.

export interface FFData {
  /** 0 text, 1 checkbox, 2 dropdown. */
  type: number;
  /** The state: a checkbox's (0 / 1), a dropdown's entry; 25 means the default applies. */
  res: number;
  /** The other bits (help / status ownership, protection, size, text type, recalc, list box). */
  bits: number;
  cch: number;
  hps: number;
  name: string;
  textDef: string;
  def: number;
  format: string;
  help: string;
  status: string;
  entry: string;
  exit: string;
  entries: string[];
}

export interface FormField {
  kind: "dropdown" | "checkbox" | "text";
  display: string; // what Word shows: the chosen entry, or a box glyph
  raw: Uint8Array; // the whole NilPICFAndBinData, carried back unchanged on save
  ff: FFData;
}

/** A text field's type (iTypeTxt): 2 a date. */
export const textType = (ff: FFData) => (ff.bits >> 11) & 7;

export function parseFFData(data: Uint8Array, off: number): FFData | null {
  if (off + 78 > data.length) return null;
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const lcb = dv.getUint32(off, true);
  if (lcb < 78 || off + lcb > data.length || dv.getUint16(off + 4, true) !== 0x44) return null;
  let p = off + 68;
  const bits = dv.getUint16(p + 4, true);
  const type = bits & 3;
  const ff: FFData = { type, res: (bits >> 2) & 0x1f, bits, cch: dv.getUint16(p + 6, true), hps: dv.getUint16(p + 8, true), name: "", textDef: "", def: 0, format: "", help: "", status: "", entry: "", exit: "", entries: [] };
  p += 10;
  const xstz = (): string => {
    const n = dv.getUint16(p, true);
    let s = "";
    for (let i = 0; i < n; i++) s += String.fromCharCode(dv.getUint16(p + 2 + i * 2, true));
    p += 2 + n * 2 + 2;
    return s;
  };
  try {
    ff.name = xstz();
    if (type === 0) ff.textDef = xstz();
    if (type === 1 || type === 2) { ff.def = dv.getUint16(p, true); p += 2; }
    ff.format = xstz(); ff.help = xstz(); ff.status = xstz(); ff.entry = xstz(); ff.exit = xstz();
    if (type === 2 && p + 6 <= off + lcb && dv.getUint16(p, true) === 0xffff) {
      const n = dv.getUint16(p + 2, true);
      p += 6;
      for (let i = 0; i < n; i++) {
        const cch = dv.getUint16(p, true);
        let s = "";
        for (let k = 0; k < cch; k++) s += String.fromCharCode(dv.getUint16(p + 2 + k * 2, true));
        ff.entries.push(s);
        p += 2 + cch * 2;
      }
    }
    return ff;
  } catch {
    return null;
  }
}

export function parseFormField(data: Uint8Array | undefined, off: number): FormField | null {
  if (!data) return null;
  const ff = parseFFData(data, off);
  if (!ff) return null;
  const raw = data.slice(off, off + new DataView(data.buffer, data.byteOffset).getUint32(off, true));
  const pick = ff.res === 25 ? ff.def : ff.res;
  if (ff.type === 1) return { kind: "checkbox", display: pick ? "☒" : "☐", raw, ff };
  if (ff.type !== 2) return { kind: "text", display: "", raw, ff };
  return { kind: "dropdown", display: ff.entries[pick] ?? ff.entries[0] ?? "", raw, ff };
}

/** A checkbox's or dropdown's current state (the default when its state is "default"). */
export const ffState = (ff: FFData) => (ff.res === 25 ? ff.def : ff.res);

/** An FFData written out as a NilPICFAndBinData. */
export function buildFFData(ff: FFData): Uint8Array {
  const out: number[] = [];
  const u16 = (v: number) => out.push(v & 0xff, (v >> 8) & 0xff);
  const xstz = (s: string) => { u16(s.length); for (const c of s) u16(c.charCodeAt(0)); u16(0); };
  out.push(0xff, 0xff, 0xff, 0xff);
  u16((ff.bits & ~0x7f) | (ff.type & 3) | ((ff.res & 0x1f) << 2) | (ff.type === 2 ? 0x8000 : 0));
  u16(ff.cch);
  u16(ff.hps);
  xstz(ff.name);
  if (ff.type === 0) xstz(ff.textDef);
  if (ff.type === 1 || ff.type === 2) u16(ff.def);
  xstz(ff.format); xstz(ff.help); xstz(ff.status); xstz(ff.entry); xstz(ff.exit);
  if (ff.type === 2) {
    u16(0xffff); u16(ff.entries.length); u16(0);
    for (const e of ff.entries) { u16(e.length); for (const c of e) u16(c.charCodeAt(0)); }
  }
  const total = 68 + out.length;
  const head = new Uint8Array(68);
  new DataView(head.buffer).setUint32(0, total, true);
  head[4] = 0x44;
  const all = new Uint8Array(total);
  all.set(head);
  all.set(out, 68);
  return all;
}

/** A fresh FFData of a type. */
export function newFFData(type: number): FFData {
  return { type, res: type === 0 ? 0 : 25, bits: 0, cch: 0, hps: type === 1 ? 20 : 0, name: "", textDef: "", def: 0, format: "", help: "", status: "", entry: "", exit: "", entries: [] };
}
