// MathML -> the MTEF tree of mtef.ts -> an MTEF v3 "Equation Native" stream and its Equation 3.0 storage; never fails.
import type { CfbInput, CfbStorage } from "./cfb";
import { BIGOPS, REC, SEL, TF, type MtefChar, type MtefLine, type MtefObj, type MtefTmpl } from "./mtef";

const kids = (el: Element): Element[] => Array.from(el.children);
const text = (el: Element | undefined): string => (el?.textContent ?? "").replace(/[⁡-⁤​]/g, "");
const ch = (tf: number, c: string): MtefChar => ({ t: "char", tf, code: c.charCodeAt(0), emb: [] });
const line = (items: MtefObj[]): MtefLine => ({ t: "line", items });
const tmpl = (sel: number, vari: number, subs: MtefTmpl["subs"], opt = 0): MtefTmpl => ({ t: "tmpl", sel, vari, opt, subs });

const FUNCS = new Set(["lim", "max", "min", "sup", "inf", "limsup", "liminf", "lim sup", "lim inf"]);
const BIG: Record<string, { sum: number; int: number }> = {
  "∑": { sum: 29, int: 30 }, "∏": { sum: 31, int: 32 }, "∐": { sum: 33, int: 34 },
  "⋃": { sum: 35, int: 36 }, "⋂": { sum: 37, int: 38 },
};
const INTS = new Set(["∫", "∬", "∭", "∮", "∯", "∰"]);
const ACCENTS: Record<string, number> = {
  "˙": 2, ".": 2, "̇": 2, "¨": 3, "̈": 3, "⃛": 4, "~": 8, "˜": 8, "̃": 8, "^": 9, "ˆ": 9, "̂": 9,
  "→": 11, "⃗": 11, "←": 12, "↔": 13, "⇀": 14, "↼": 15, "‾": 17, "¯": 17, "ˉ": 17, "̄": 17,
  "⌢": 19, "⌒": 19, "⌣": 20,
};
const PRIMES: Record<string, number> = { "′": 5, "'": 5, "″": 6, "‴": 18 };
const BARS = new Set(["‾", "¯", "ˉ", "̄", "_", "―", "−"]);
const ARROWS: Record<string, number> = { "←": 0, "→": 1, "↔": 2 };
const FENCE_SEL: Record<string, number> = { "⟨": 0, "〈": 0, "(": 1, "{": 2, "[": 3, "|": 4, "‖": 5, "⌊": 6, "⌈": 7 };
const CLOSE_SEL: Record<string, number> = { "⟩": 0, "〉": 0, ")": 1, "}": 2, "]": 3, "|": 4, "‖": 5, "⌋": 6, "⌉": 7 };

// A Mathematical Alphanumeric Symbol (U+1D400..) as its plain letter or digit and whether it is bold.
function plainAlnum(cp: number): { c: string; bold: boolean } | null {
  if (cp >= 0x1d7ce && cp <= 0x1d7ff) return { c: String.fromCharCode(0x30 + ((cp - 0x1d7ce) % 10)), bold: cp < 0x1d7d8 };
  if (cp < 0x1d400 || cp > 0x1d6a3) return null;
  const k = (cp - 0x1d400) % 52;
  return { c: String.fromCharCode(k < 26 ? 0x41 + k : 0x61 + k - 26), bold: cp < 0x1d434 || (cp >= 0x1d468 && cp < 0x1d49c) };
}

// Characters of a token, with the typeface its role gives each.
function tokenChars(el: Element): MtefChar[] {
  const name = el.localName;
  const s = text(el);
  const out: MtefChar[] = [];
  const mv = el.getAttribute("mathvariant") ?? "";
  const cps = Array.from(s);
  const multi = cps.length > 1;
  for (const c of cps) {
    const cp = c.codePointAt(0)!;
    const alnum = plainAlnum(cp);
    const base = alnum ? alnum.c : c;
    if (base.length !== 1) continue; // outside the 16-bit range MTEF v3 stores
    let tf: number;
    if (name === "mtext" || name === "ms") tf = TF.TEXT;
    else if (name === "mn") tf = TF.NUMBER;
    else if (name === "mo") tf = multi && /\p{L}/u.test(base) ? TF.FUNCTION : TF.SYMBOL;
    else if (alnum?.bold || /bold/.test(mv)) tf = TF.VECTOR;
    else if (/[α-ωϑϕϖϵ]/.test(base)) tf = TF.LCGREEK;
    else if (/[Α-Ω]/.test(base)) tf = TF.UCGREEK;
    else if (/[0-9]/.test(base)) tf = TF.NUMBER;
    else if (!/\p{L}/u.test(base)) tf = TF.SYMBOL;
    else tf = multi || mv === "normal" ? TF.FUNCTION : TF.VARIABLE;
    out.push(ch(tf, base));
  }
  if (name === "ms") return [ch(TF.TEXT, '"'), ...out, ch(TF.TEXT, '"')];
  return out;
}

const isToken = (el: Element | undefined): boolean => !!el && ["mi", "mn", "mo", "mtext", "ms"].includes(el.localName);
// The one token a single-element wrapper (mrow / mstyle) holds, else the element itself.
function unwrap(el: Element | undefined): Element | undefined {
  let e = el;
  while (e && (e.localName === "mrow" || e.localName === "mstyle") && e.children.length === 1) e = e.children[0];
  return e;
}
const singleChar = (el: Element | undefined): boolean => isToken(el) && Array.from(text(el)).length === 1;
const isFenceMo = (el: Element | undefined, form: string): boolean =>
  !!el && el.localName === "mo" && el.getAttribute("stretchy") !== "false" && (el.getAttribute("fence") === "true" || el.getAttribute("stretchy") === "true") && (el.getAttribute("form") ?? form) === form;

class Builder {
  // Objects of one line from a list of MathML siblings.
  seq(els: Element[]): MtefObj[] {
    const out: MtefObj[] = [];
    for (let i = 0; i < els.length; i++) {
      const el = els[i];
      const big = this.bigop(el);
      if (big) { out.push(big(this.seq(els.slice(i + 1)))); break; } // the rest is its main slot
      this.node(el, out);
    }
    return out;
  }

  slot(el: Element | undefined): MtefLine | null {
    if (!el) return null;
    const items: MtefObj[] = [];
    this.node(el, items);
    return items.length ? line(items) : null;
  }

  // A large operator with limits (∑ ∫ ...), as a function of its main slot; null when not one.
  bigop(el: Element): ((main: MtefObj[]) => MtefTmpl) | null {
    const n = el.localName;
    const scripted = ["msub", "msup", "msubsup", "munder", "mover", "munderover"].includes(n);
    const base = unwrap(scripted ? el.children[0] : el);
    if (!base || base.localName !== "mo") return null;
    const op = text(base).trim();
    if (!BIG[op] && !INTS.has(op)) return null;
    const k = kids(el);
    const lower = scripted && (n === "msub" || n === "msubsup" || n === "munder" || n === "munderover") ? k[1] : undefined;
    const upper = scripted ? (n === "msup" || n === "mover" ? k[1] : n === "msubsup" || n === "munderover" ? k[2] : undefined) : undefined;
    const sum = n.startsWith("mu") || n === "mover";
    const lo = this.slot(lower), up = this.slot(upper);
    let sel: number, vari: number;
    const generic = (): void => { sel = sum ? 43 : 42; vari = lo && up ? 2 : lo ? 1 : 0; };
    if (BIG[op]) {
      sel = sum || (!lo && !up) ? BIG[op].sum : BIG[op].int;
      if (!lo && !up) vari = 2;
      else if (lo && up) vari = 1;
      else if (lo) vari = 0;
      else generic();
    } else if (op === "∫") {
      if (sum) { sel = 24; vari = lo && up ? 0 : lo ? 1 : -1; if (vari < 0) generic(); }
      else { sel = 21; vari = lo && up ? 2 : lo ? 1 : up ? -1 : 0; if (vari < 0) generic(); }
    } else if (op === "∮" && !up) { sel = 21; vari = lo ? 4 : 3; }
    else if ((op === "∬" || op === "∭") && !up) { sel = op === "∬" ? 22 : 23; vari = lo ? 1 : 0; }
    else generic();
    // Every limit position is written, empty ones as null slots, then the operator character.
    return (main) => tmpl(sel!, vari!, [line(main), lo, up, { ...ch(TF.SYMBOL, op) }], sel! <= 26 ? 1 : 0);
  }

  node(el: Element, out: MtefObj[]): void {
    const n = el.localName;
    const k = kids(el);
    switch (n) {
      case "mi": case "mn": case "mo": case "mtext": case "ms":
        out.push(...tokenChars(el));
        return;
      case "mspace": case "annotation": case "annotation-xml": case "mphantom": case "none": case "mprescripts":
        return;
      case "semantics":
        if (k[0]) this.node(k[0], out);
        return;
      case "mfrac":
        out.push(tmpl(el.getAttribute("bevelled") === "true" ? SEL.SLFRACT : SEL.FRACT, 0, [this.slot(k[0]), this.slot(k[1])]));
        return;
      case "msqrt":
        out.push(tmpl(SEL.ROOT, 0, [line(this.seq(k)), null]));
        return;
      case "mroot":
        out.push(tmpl(SEL.ROOT, 1, [this.slot(k[0]), this.slot(k[1])]));
        return;
      case "msub": case "msup": case "msubsup":
        this.scripts(el, out);
        return;
      case "munder": case "mover": case "munderover":
        this.underOver(el, out);
        return;
      case "menclose": {
        const no = el.getAttribute("notation") ?? "";
        const body = k.length === 1 ? k[0] : el;
        const inner = k.length === 1 ? unwrap(k[0]) : undefined;
        if (no === "longdiv") { out.push(tmpl(SEL.LDIV, 0, [this.longdivSlot(el)])); return; }
        if (/\btop\b/.test(no) || /\bbottom\b/.test(no) || no === "underline" || no === "overline") {
          const sel = /\btop\b|overline/.test(no) ? SEL.OBAR : SEL.UBAR;
          const dbl = inner?.localName === "menclose" && inner.getAttribute("notation") === no;
          const content = dbl ? this.slot(inner!.children.length === 1 ? inner!.children[0] : inner) : k.length === 1 ? this.slot(body) : line(this.seq(k));
          out.push(tmpl(sel, dbl ? 1 : 0, [content]));
          return;
        }
        out.push(...this.seq(k));
        return;
      }
      case "mtable":
        out.push(this.table(el));
        return;
      case "mfenced": {
        const open = el.getAttribute("open") ?? "(", close = el.getAttribute("close") ?? ")";
        const seps = (el.getAttribute("separators") ?? ",").trim();
        const items: MtefObj[] = [];
        k.forEach((c, i) => { if (i && seps) items.push(ch(TF.SYMBOL, seps[Math.min(i - 1, seps.length - 1)])); this.node(c, items); });
        out.push(this.fenced(open, close, items));
        return;
      }
      case "mmultiscripts":
        this.multiscripts(el, out);
        return;
      case "mrow": {
        // A stretchy fence pair around the row's middle: a ParBox template.
        if (k.length >= 2 && isFenceMo(k[0], "prefix") && isFenceMo(k[k.length - 1], "postfix")) {
          out.push(this.fenced(text(k[0]).trim(), text(k[k.length - 1]).trim(), this.seq(k.slice(1, -1))));
          return;
        }
        out.push(...this.seq(k));
        return;
      }
      default:
        out.push(...this.seq(k)); // math, mstyle, mpadded, merror and anything unknown: its content
    }
  }

  fenced(open: string, close: string, items: MtefObj[]): MtefObj {
    const ls = FENCE_SEL[open], rs = CLOSE_SEL[close];
    if (open && close) {
      const sel = ls ?? rs ?? 1;
      return tmpl(sel, 0, [line(items), ch(22, open), ch(22, close)], 0);
    }
    if (open) return tmpl(ls ?? 1, 1, [line(items), ch(22, open)]);
    if (close) return tmpl(rs ?? 1, 2, [line(items), ch(22, close)]);
    return tmpl(1, 0, [line(items), ch(22, "("), ch(22, ")")]); // both sides empty: plain grouping
  }

  // The dividend of a long division sign (temml adds an empty mrow after it).
  longdivSlot(menclose: Element): MtefLine | null {
    const k = kids(menclose).filter((c) => !(c.localName === "mrow" && !c.children.length && !text(c).trim()));
    return k.length === 1 ? this.slot(k[0]) : k.length ? line(this.seq(k)) : null;
  }

  // A long division with its quotient over it (mover, or msup as temml writes \overset), or null.
  longdivOver(base: Element | undefined, over: Element | undefined): MtefTmpl | null {
    if (base?.localName !== "menclose" || base.getAttribute("notation") !== "longdiv" || !over) return null;
    return tmpl(SEL.LDIV, 1, [this.longdivSlot(base), this.slot(over)]);
  }

  scripts(el: Element, out: MtefObj[]): void {
    const n = el.localName;
    const k = kids(el);
    const base = unwrap(k[0]);
    const ld = n === "msup" ? this.longdivOver(base, k[1]) : null;
    if (ld) { out.push(ld); return; }
    // A limit-style name (lim, max ...) with a subscript: the LIM template.
    if (base && (base.localName === "mi" || base.localName === "mo") && FUNCS.has(text(base).trim()) && n === "msub") {
      out.push(tmpl(SEL.LIM, 1, [line(tokenChars(base).map((c) => ({ ...c, tf: TF.FUNCTION }))), this.slot(k[1]), null]));
      return;
    }
    const sub = n === "msup" ? undefined : k[1];
    const sup = n === "msup" ? k[1] : n === "msubsup" ? k[2] : undefined;
    // A prime on a single character: an embellishment of that character.
    const supTok = unwrap(sup);
    if (!sub && supTok && supTok.localName === "mo" && PRIMES[text(supTok).trim()] && singleChar(base)) {
      const chars = tokenChars(base!);
      if (chars.length === 1) { chars[0].emb.push(PRIMES[text(supTok).trim()]); out.push(chars[0]); return; }
    }
    if (k[0]) this.node(k[0], out);
    const s = this.slot(sub), p = this.slot(sup);
    out.push(tmpl(SEL.SCRIPT, s && p ? 2 : s ? 1 : 0, [s, p]));
  }

  underOver(el: Element, out: MtefObj[]): void {
    const n = el.localName;
    const k = kids(el);
    const base = unwrap(k[0]);
    const under = n === "mover" ? undefined : k[1];
    const over = n === "munder" ? undefined : n === "mover" ? k[1] : k[2];
    const ld = n === "mover" ? this.longdivOver(base, over) : null;
    if (ld) { out.push(ld); return; }
    const overTok = unwrap(over), underTok = unwrap(under);
    const overMark = overTok?.localName === "mo" ? text(overTok).trim() : "";
    const underMark = underTok?.localName === "mo" ? text(underTok).trim() : "";
    // Horizontal braces, with or without a label: mover(mover(body, ⏞), label).
    const brace = (e: Element | undefined, mark: string): Element | null => {
      const ek = e ? kids(e) : [];
      return e && (e.localName === "mover" || e.localName === "munder") && ek.length === 2 && unwrap(ek[1])?.localName === "mo" && text(ek[1]).trim() === mark ? ek[0] : null;
    };
    for (const [mark, sel, tag] of [["⏞", SEL.HBRACE_UP, "mover"], ["⏟", SEL.HBRACE_LO, "munder"]] as const) {
      if (n !== tag) continue;
      if ((tag === "mover" ? overMark : underMark) === mark) { out.push(tmpl(sel, 0, [this.slot(k[0]), null, ch(TF.SYMBOL, mark)])); return; }
      const body = brace(k[0], mark);
      if (body) { out.push(tmpl(sel, 0, [this.slot(body), this.slot(k[1]), ch(TF.SYMBOL, mark)])); return; }
    }
    // An arrow carrying text over or under it.
    if (base?.localName === "mo" && ARROWS[text(base).trim()] !== undefined && n !== "munderover") {
      const a = text(base).trim();
      out.push(tmpl([SEL.LARROW, SEL.RARROW, SEL.BARROW][ARROWS[a]], n === "munder" ? 1 : 0, [this.slot(n === "munder" ? under : over), ch(TF.SYMBOL, a)]));
      return;
    }
    // A limit-style name (lim, max ...).
    if (base && (base.localName === "mi" || base.localName === "mo") && FUNCS.has(text(base).trim())) {
      const lo = this.slot(under), up = this.slot(over);
      out.push(tmpl(SEL.LIM, lo && up ? 2 : lo ? 1 : 0, [line(tokenChars(base).map((c) => ({ ...c, tf: TF.FUNCTION }))), lo, up]));
      return;
    }
    if (n === "mover" && overMark) {
      // An accent on one character: its embellishment.
      if (ACCENTS[overMark] !== undefined && singleChar(base)) {
        const chars = tokenChars(base!);
        if (chars.length === 1) { chars[0].emb.push(ACCENTS[overMark]); out.push(chars[0]); return; }
      }
      if (BARS.has(overMark)) { out.push(tmpl(SEL.OBAR, 0, [this.slot(k[0])])); return; }
      if (ARROWS[overMark] !== undefined) { out.push(tmpl(SEL.OARROW, ARROWS[overMark], [this.slot(k[0])])); return; }
      if (overMark === "⌒" || overMark === "⌢") { out.push(tmpl(SEL.OARC, 0, [this.slot(k[0])])); return; }
      if (ACCENTS[overMark] !== undefined) {
        // A wide accent MTEF has no template for: it marks the last character.
        const items: MtefObj[] = [];
        if (k[0]) this.node(k[0], items);
        const last = items[items.length - 1];
        if (last?.t === "char") last.emb.push(ACCENTS[overMark]);
        out.push(...items);
        return;
      }
    }
    if (n === "munder" && underMark) {
      if (BARS.has(underMark)) { out.push(tmpl(SEL.UBAR, 0, [this.slot(k[0])])); return; }
      if (ARROWS[underMark] !== undefined) { out.push(tmpl(SEL.UARROW, ARROWS[underMark], [this.slot(k[0])])); return; }
    }
    // Anything else over / under a base: the LIM template, a general under/over layout.
    const lo = this.slot(under), up = this.slot(over);
    if (!lo && !up) { if (k[0]) this.node(k[0], out); return; } // only spacing over it
    out.push(tmpl(SEL.LIM, lo && up ? 2 : lo ? 1 : 0, [this.slot(k[0]), lo, up]));
  }

  multiscripts(el: Element, out: MtefObj[]): void {
    const k = kids(el);
    const at = k.findIndex((c) => c.localName === "mprescripts");
    const post = (at < 0 ? k.slice(1) : k.slice(1, at));
    const pre = at < 0 ? [] : k.slice(at + 1);
    const pair = (sel: number, sub?: Element, sup?: Element): MtefTmpl | null => {
      const s = sub && sub.localName !== "none" ? this.slot(sub) : null;
      const p = sup && sup.localName !== "none" ? this.slot(sup) : null;
      return s || p ? tmpl(sel, s && p ? 2 : s ? 1 : 0, [s, p]) : null;
    };
    const lead = pair(SEL.LSCRIPT, pre[0], pre[1]);
    if (lead) out.push(lead);
    if (k[0]) this.node(k[0], out);
    for (let i = 0; i + 1 < post.length + 1; i += 2) { const t = pair(SEL.SCRIPT, post[i], post[i + 1]); if (t) out.push(t); }
  }

  table(el: Element): MtefObj {
    const rows = kids(el).filter((r) => r.localName === "mtr" || r.localName === "mlabeledtr");
    const cellsOf = (r: Element): Element[] => kids(r).filter((c) => c.localName === "mtd").slice(r.localName === "mlabeledtr" ? 1 : 0);
    const cols = Math.max(1, ...rows.map((r) => cellsOf(r).length));
    const cell = (c: Element | undefined): MtefLine | null => (c ? (c.children.length ? line(this.seq(kids(c))) : null) : null);
    const align = (el.getAttribute("columnalign") ?? "").trim().split(/\s+/)[0];
    if (cols === 1) return { t: "pile", halign: align === "left" ? 1 : align === "right" ? 3 : 2, valign: 1, lines: rows.map((r) => cell(cellsOf(r)[0])) };
    const part = (v: string): number => (v === "solid" ? 1 : v === "dashed" ? 2 : v === "dotted" ? 3 : 0);
    const lines = (attr: string | null, n: number): number[] => {
      const v = (attr ?? "").trim().split(/\s+/).filter(Boolean);
      return Array.from({ length: n - 1 }, (_, i) => part(v[Math.min(i, v.length - 1)] ?? "none"));
    };
    const frame = part(el.getAttribute("frame") ?? "none");
    const rowParts = [frame, ...lines(el.getAttribute("rowlines"), rows.length), frame];
    const colParts = [frame, ...lines(el.getAttribute("columnlines"), cols), frame];
    const cells: (MtefLine | null)[] = [];
    for (const r of rows) { const cs = cellsOf(r); for (let c = 0; c < cols; c++) cells.push(cell(cs[c])); }
    return { t: "matrix", valign: 1, hjust: 2, vjust: 1, rows: rows.length, cols, rowParts, colParts, cells };
  }
}

/** The MTEF objects of a MathML <math> element. */
export function mathmlToMtefModel(math: Element): MtefObj[] {
  const b = new Builder();
  const k = kids(math);
  const only = k.length === 1 ? unwrap(k[0].localName === "semantics" ? k[0].children[0] : k[0]) : undefined;
  if (only?.localName === "mtable") return [b.table(only)];
  return b.seq(k);
}

// Byte writer for the record stream.
class Out {
  b: number[] = [];
  u8(v: number): void { this.b.push(v & 0xff); }
  u16(v: number): void { this.u8(v); this.u8(v >> 8); }
}

/** Serialize MTEF objects as an MTEF v3 stream, with Equation Editor's sizes (full, sub, sym). */
export function writeMtef(objs: MtefObj[]): Uint8Array {
  const o = new Out();
  [3, 1, 1, 3, 0].forEach((v) => o.u8(v)); // MTEF v3, Windows, Equation Editor, 3.0
  let cur = -1;
  const size = (s: number): void => { if (s !== cur) { o.u8(REC.FULL + s); cur = s; } };
  const down = (s: number): number => Math.min(s + 1, 2); // FULL -> SUB -> SUB2
  const char = (c: MtefChar): void => {
    o.u8(REC.CHAR | ((c.emb.length ? 0x2 : 0) | (c.auto ? 0x1 : 0)) << 4);
    o.u8(c.tf + 128);
    o.u16(c.code);
    if (c.emb.length) { for (const e of c.emb) { o.u8(REC.EMBELL); o.u8(e); o.u8(REC.END); } o.u8(REC.END); }
  };
  const lineRec = (l: MtefLine | null, s: number): void => {
    size(s);
    if (!l) { o.u8(REC.LINE | 0x10); return; } // a null slot
    o.u8(REC.LINE);
    items(l.items, s);
    o.u8(REC.END);
  };
  const items = (list: MtefObj[], s: number): void => {
    for (const it of list) {
      size(s);
      if (it.t === "char") char(it);
      else if (it.t === "tmpl") tmplRec(it, s);
      else if (it.t === "pile") {
        o.u8(REC.PILE); o.u8(it.halign); o.u8(it.valign);
        for (const l of it.lines) lineRec(l, s);
        o.u8(REC.END);
      } else {
        o.u8(REC.MATRIX); [it.valign, it.hjust, it.vjust, it.rows, it.cols].forEach((v) => o.u8(v));
        for (const parts of [it.rowParts, it.colParts]) {
          const bytes = new Array(Math.ceil((parts.length * 2) / 8)).fill(0);
          parts.forEach((p, i) => { bytes[i >> 2] |= (p & 3) << ((i & 3) * 2); });
          bytes.forEach((v) => o.u8(v));
        }
        for (const c of it.cells) lineRec(c, s);
        o.u8(REC.END);
      }
    }
  };
  const tmplRec = (t: MtefTmpl, s: number): void => {
    o.u8(REC.TMPL); o.u8(t.sel); o.u8(t.vari); o.u8(t.opt);
    const big = !!BIGOPS[t.sel];
    let slot = 0;
    for (const sub of t.subs) {
      if (sub && sub.t === "char") { size(big ? (s ? REC.SUBSYM - REC.FULL : REC.SYM - REC.FULL) : s); char(sub); continue; }
      // Which slots are small: scripts, limits, a root's index, an under/over label.
      const small = t.sel === SEL.SCRIPT || t.sel === SEL.LSCRIPT || ((big || t.sel === SEL.LIM) && slot > 0) || (t.sel === SEL.ROOT && slot === 1) || ((t.sel === SEL.HBRACE_UP || t.sel === SEL.HBRACE_LO) && slot === 1) || (t.sel >= SEL.LARROW && t.sel <= SEL.BARROW);
      lineRec(sub, small ? down(s) : s);
      slot++;
    }
    o.u8(REC.END);
    size(s);
  };
  size(0);
  if (objs.length === 1 && objs[0].t === "pile") items(objs, 0);
  else lineRec(line(objs), 0);
  o.u8(REC.END);
  return Uint8Array.from(o.b);
}

/** An "Equation Native" stream: the 28-byte EQNOLEFILEHDR, then the MTEF data. */
export function equationNative(mtef: Uint8Array): Uint8Array {
  const out = new Uint8Array(28 + mtef.length);
  const dv = new DataView(out.buffer);
  dv.setUint16(0, 28, true); // cbHdr
  dv.setUint32(2, 0x00020000, true); // version
  dv.setUint16(6, 0xc1c6, true); // clipboard format of the data
  dv.setUint32(8, mtef.length, true); // cbObject
  out.set(mtef, 28);
  return out;
}

/** The MathML equation as an "Equation Native" stream. */
export function mathmlToEquationNative(math: Element): Uint8Array {
  return equationNative(writeMtef(mathmlToMtefModel(math)));
}

// Equation.3's class id {0002CE02-0000-0000-C000-000000000046}, as stored (GUID byte order).
export const EQUATION3_CLSID = Uint8Array.from([0x02, 0xce, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0xc0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46]);

// The \x01CompObj stream: the class id, user type, clipboard format name and ProgID.
function compObj(): Uint8Array {
  const parts: number[] = [0x01, 0x00, 0xfe, 0xff, 0x03, 0x0a, 0x00, 0x00, 0xff, 0xff, 0xff, 0xff, ...EQUATION3_CLSID];
  const str = (s: string): void => { const n = s.length + 1; parts.push(n & 0xff, n >> 8, 0, 0, ...Array.from(s, (c) => c.charCodeAt(0)), 0); };
  str("Microsoft Equation 3.0");
  str("DS Equation");
  str("Equation.3");
  parts.push(0xf4, 0x39, 0xb2, 0x71, ...new Array(12).fill(0)); // Unicode marker, no Unicode strings
  return Uint8Array.from(parts);
}

/** A new Equation 3.0 storage (ObjectPool/_id) for `native`, or `base` with only Equation Native swapped. */
export function equationStorage(id: number, native: Uint8Array, base?: CfbStorage | null): CfbStorage {
  if (base) {
    const children = base.children.map((c) => ("children" in c || c.name !== "Equation Native" ? c : { name: c.name, data: native }));
    return { ...base, children };
  }
  const streams: CfbInput[] = [
    { name: "\x01Ole", data: Uint8Array.from([1, 0, 0, 2, ...new Array(16).fill(0)]) },
    { name: "\x01CompObj", data: compObj() },
    { name: "\x03ObjInfo", data: Uint8Array.from([0, 0, 3, 0]) },
    { name: "Equation Native", data: native },
  ];
  return { name: `_${id}`, clsid: EQUATION3_CLSID, children: streams };
}

