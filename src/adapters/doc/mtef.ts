// Decode an MS Equation 3.0 object (the "Equation Native" OLE stream of a binary .doc) into
// presentation MathML. The format is MTEF v3 (MathType Equation Format) as published by Design
// Science: a 28-byte OLE header, a 5-byte MTEF header, then a record stream. The records are first
// read into a small tree (MtefLine / MtefObj below), which the MTEF writer (mtef-write.ts) also
// builds, so whatever is read here can be written back. To honour "never emit wrong math",
// anything outside the understood subset (an unknown record or template, a private-use character
// whose meaning is font specific) aborts the whole parse and returns null, so the reader shows the
// object's own preview instead of a fabricated formula.

// Record types (low nibble of the tag byte); the high nibble carries option flags.
export const REC = { END: 0, LINE: 1, CHAR: 2, TMPL: 3, PILE: 4, MATRIX: 5, EMBELL: 6, RULER: 7, FONT: 8, SIZE: 9, FULL: 10, SUB: 11, SUB2: 12, SYM: 13, SUBSYM: 14 } as const;
const XF_LMOVE = 0x8; // a nudge follows the tag
const XF_NULL = 0x1; // LINE: an empty slot, no object list
const XF_AUTO = 0x1; // CHAR: part of an auto-recognised function name
const XF_EMBELL = 0x2; // CHAR: an embellishment list follows
const XF_LSPACE = 0x4; // LINE: a line-spacing value follows
const XF_RULER = 0x2; // LINE / PILE: a RULER record follows

// Typefaces (stored in CHAR records as value + 128).
export const TF = { TEXT: 1, FUNCTION: 2, VARIABLE: 3, LCGREEK: 4, UCGREEK: 5, SYMBOL: 6, VECTOR: 7, NUMBER: 8 } as const;

// Template selectors.
export const SEL = {
  ANGLE: 0, PAREN: 1, BRACE: 2, BRACK: 3, BAR: 4, DBAR: 5, FLOOR: 6, CEILING: 7,
  ROOT: 13, FRACT: 14, SCRIPT: 15, UBAR: 16, OBAR: 17, LARROW: 18, RARROW: 19, BARROW: 20,
  HBRACE_UP: 27, HBRACE_LO: 28, LIM: 39, LDIV: 40, SLFRACT: 41, INTOP: 42, SUMOP: 43, LSCRIPT: 44,
  DIRAC: 45, UARROW: 46, OARROW: 47, OARC: 48,
} as const;

export interface MtefChar { t: "char"; tf: number; code: number; emb: number[]; auto?: boolean }
export interface MtefLine { t: "line"; items: MtefObj[] }
// A template's subobjects in stream order: slots (a LINE, or null for an empty one) and characters.
export interface MtefTmpl { t: "tmpl"; sel: number; vari: number; opt: number; subs: (MtefLine | null | MtefChar)[] }
export interface MtefPile { t: "pile"; halign: number; valign: number; lines: (MtefLine | null)[] }
export interface MtefMatrix { t: "matrix"; valign: number; hjust: number; vjust: number; rows: number; cols: number; rowParts: number[]; colParts: number[]; cells: (MtefLine | null)[] }
export type MtefObj = MtefChar | MtefTmpl | MtefPile | MtefMatrix;

// Fence characters a ParBox template draws when it stores none: [left, right] by selector.
export const FENCES: Record<number, [string, string]> = {
  0: ["⟨", "⟩"], 1: ["(", ")"], 2: ["{", "}"], 3: ["[", "]"], 4: ["|", "|"], 5: ["‖", "‖"],
  6: ["⌊", "⌋"], 7: ["⌈", "⌉"], 8: ["[", "["], 9: ["]", "]"], 10: ["]", "["], 11: ["[", ")"], 12: ["(", "]"],
};

// Large operators: selector -> [operator, limits under/over (sum) or beside (int), per variation [lower, upper, operator override]].
type OpVar = [boolean, boolean, string?];
export const BIGOPS: Record<number, { op: string; sum: boolean; vars: Record<number, OpVar> }> = {
  21: { op: "∫", sum: false, vars: { 0: [false, false], 1: [true, false], 2: [true, true], 3: [false, false, "∮"], 4: [true, false, "∮"] } },
  22: { op: "∬", sum: false, vars: { 0: [false, false], 1: [true, false], 2: [false, false, "∯"], 3: [true, false, "∯"] } },
  23: { op: "∭", sum: false, vars: { 0: [false, false], 1: [true, false], 2: [false, false, "∰"], 3: [true, false, "∰"] } },
  24: { op: "∫", sum: true, vars: { 0: [true, true], 1: [true, false], 2: [true, false, "∮"] } },
  25: { op: "∬", sum: true, vars: { 0: [true, false, "∯"], 1: [true, false] } },
  26: { op: "∭", sum: true, vars: { 0: [true, false, "∰"], 1: [true, false] } },
  29: { op: "∑", sum: true, vars: { 0: [true, false], 1: [true, true], 2: [false, false] } },
  30: { op: "∑", sum: false, vars: { 0: [true, false], 1: [true, true] } },
  31: { op: "∏", sum: true, vars: { 0: [true, false], 1: [true, true], 2: [false, false] } },
  32: { op: "∏", sum: false, vars: { 0: [true, false], 1: [true, true] } },
  33: { op: "∐", sum: true, vars: { 0: [true, false], 1: [true, true], 2: [false, false] } },
  34: { op: "∐", sum: false, vars: { 0: [true, false], 1: [true, true] } },
  35: { op: "⋃", sum: true, vars: { 0: [true, false], 1: [true, true], 2: [false, false] } },
  36: { op: "⋃", sum: false, vars: { 0: [true, false], 1: [true, true] } },
  37: { op: "⋂", sum: true, vars: { 0: [true, false], 1: [true, true], 2: [false, false] } },
  38: { op: "⋂", sum: false, vars: { 0: [true, false], 1: [true, true] } },
  42: { op: "∫", sum: false, vars: { 0: [false, true], 1: [true, false], 2: [true, true] } },
  43: { op: "∑", sum: true, vars: { 0: [false, true], 1: [true, false], 2: [true, true] } },
};

// Embellishments: code -> the mark drawn over the character (or a prime / strike, see below).
export const EMBELL_OVER: Record<number, string> = {
  2: "˙", 3: "¨", 4: "⃛", 8: "˜", 9: "ˆ", 11: "→", 12: "←", 13: "↔",
  14: "⇀", 15: "↼", 17: "‾", 19: "⌢", 20: "⌣",
};
export const EMBELL_PRIME: Record<number, string> = { 5: "′", 6: "″", 18: "‴" };
const EMB_BACKPRIME = 7, EMB_SLASH = 10, EMB_MIDBAR = 16;

/** The MTEF record stream of an "Equation Native" stream (its OLE header skipped), or null. */
export function mtefBytes(eq: Uint8Array): Uint8Array | null {
  if (eq.length < 33) return null;
  const cbHdr = eq[0] | (eq[1] << 8); // EQNOLEFILEHDR.cbHdr (28)
  if (cbHdr < 28 || cbHdr + 5 > eq.length) return null;
  return eq.subarray(cbHdr);
}

/** Parse an MTEF v3 stream (header included) into its top-level objects, or null. */
export function parseMtef(m: Uint8Array): MtefObj[] | null {
  if (m.length < 6 || m[0] !== 3) return null; // only MTEF v3 (Equation Editor 3.0)
  let pos = 5; // version, platform, product, product version, subversion
  const fail = new Error("mtef");
  const u8 = (): number => { if (pos >= m.length) throw fail; return m[pos++]; };
  const u16 = (): number => u8() | (u8() << 8);
  const nudge = (tag: number): void => { if (tag & (XF_LMOVE << 4)) { const dx = u8(), dy = u8(); if (dx === 128 && dy === 128) pos += 4; } };
  const ruler = (): void => { if ((u8() & 0x0f) !== REC.RULER) throw fail; const n = u8(); pos += n * 3; };
  const size = (type: number): void => {
    if (type !== REC.SIZE) return; // FULL..SUBSYM carry nothing
    const b = u8();
    if (b === 101) pos += 2; else if (b === 100) pos += 3; else pos += 1;
  };
  const font = (): void => { pos += 2; while (u8() !== 0) { /* name */ } };
  const line = (tag: number): MtefLine | null => {
    nudge(tag);
    const fl = tag >> 4;
    if (fl & XF_LSPACE) pos += 2;
    if (fl & XF_RULER) ruler();
    if (fl & XF_NULL) return null;
    return { t: "line", items: list() };
  };
  const char = (tag: number): MtefChar => {
    nudge(tag);
    const tf = u8() - 128, code = u16(), emb: number[] = [];
    if ((tag >> 4) & XF_EMBELL) {
      // Each EMBELL record is closed by an END (as LibreOffice writes and reads it), the list by another.
      for (;;) {
        const et = u8();
        if ((et & 0x0f) === REC.END) break;
        if ((et & 0x0f) !== REC.EMBELL) throw fail;
        nudge(et);
        emb.push(u8());
        if (m[pos] !== REC.END) continue;
        pos++;
        if (pos < m.length && m[pos] !== REC.END && (m[pos] & 0x0f) !== REC.EMBELL) break; // that END closed the list
      }
    }
    const c: MtefChar = { t: "char", tf, code, emb };
    if ((tag >> 4) & XF_AUTO) c.auto = true;
    return c;
  };
  // Records up to an END (consumed) or the stream's end; nested lines are flattened into the list.
  const list = (top = false): MtefObj[] => {
    const out: MtefObj[] = [];
    while (pos < m.length) {
      const tag = u8(), type = tag & 0x0f;
      if (type === REC.END) return out;
      if (type >= REC.SIZE && type <= REC.SUBSYM) { size(type); continue; }
      if (type === REC.FONT) { font(); continue; }
      if (type === REC.LINE) { const l = line(tag); if (l) out.push(...l.items); continue; }
      if (type === REC.CHAR) { out.push(char(tag)); continue; }
      if (type === REC.TMPL) { out.push(tmpl(tag)); continue; }
      if (type === REC.PILE) { out.push(pile(tag)); continue; }
      if (type === REC.MATRIX) { out.push(matrix(tag)); continue; }
      throw fail; // EMBELL / RULER out of place, or an unknown record
    }
    if (!top) throw fail; // ran off the end inside a structure
    return out;
  };
  const slots = (): (MtefLine | null | MtefChar)[] => {
    const out: (MtefLine | null | MtefChar)[] = [];
    for (;;) {
      const tag = u8(), type = tag & 0x0f;
      if (type === REC.END) return out;
      if (type >= REC.SIZE && type <= REC.SUBSYM) { size(type); continue; }
      if (type === REC.FONT) { font(); continue; }
      if (type === REC.LINE) { out.push(line(tag)); continue; }
      if (type === REC.CHAR) { out.push(char(tag)); continue; }
      throw fail;
    }
  };
  const tmpl = (tag: number): MtefTmpl => {
    nudge(tag);
    const sel = u8(), vari = u8(), opt = u8();
    return { t: "tmpl", sel, vari, opt, subs: slots() };
  };
  const lines = (): (MtefLine | null)[] => {
    const out: (MtefLine | null)[] = [];
    for (;;) {
      const tag = u8(), type = tag & 0x0f;
      if (type === REC.END) return out;
      if (type >= REC.SIZE && type <= REC.SUBSYM) { size(type); continue; }
      if (type !== REC.LINE) throw fail;
      out.push(line(tag));
    }
  };
  const pile = (tag: number): MtefPile => {
    nudge(tag);
    const halign = u8(), valign = u8();
    if ((tag >> 4) & XF_RULER) ruler();
    return { t: "pile", halign, valign, lines: lines() };
  };
  const matrix = (tag: number): MtefMatrix => {
    nudge(tag);
    const valign = u8(), hjust = u8(), vjust = u8(), rows = u8(), cols = u8();
    const parts = (n: number): number[] => {
      const bytes = Array.from({ length: Math.ceil(((n + 1) * 2) / 8) }, u8);
      return Array.from({ length: n + 1 }, (_, i) => (bytes[i >> 2] >> ((i & 3) * 2)) & 3);
    };
    const rowParts = parts(rows), colParts = parts(cols);
    const cells = lines();
    if (cells.length !== rows * cols) throw fail;
    return { t: "matrix", valign, hjust, vjust, rows, cols, rowParts, colParts, cells };
  };
  try {
    return list(true);
  } catch {
    return null;
  }
}

/** Decode the "Equation Native" stream to a MathML string, or null if it is not a parseable
    MTEF v3 equation within the understood subset. */
export function mtefToMathml(eq: Uint8Array): string | null {
  const m = mtefBytes(eq);
  const objs = m && parseMtef(m);
  return objs ? mtefModelToMathml(objs) : null;
}

/** Render parsed MTEF objects as a MathML string, or null when they hold something not understood. */
export function mtefModelToMathml(objs: MtefObj[]): string | null {
  try {
    const inner = renderList(objs);
    return `<math xmlns="http://www.w3.org/1998/Math/MathML">${inner.length === 1 && inner[0].startsWith("<mrow>") ? inner[0] : `<mrow>${inner.join("")}</mrow>`}</math>`;
  } catch {
    return null;
  }
}

const esc = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const FUNCS = new Set(["sin", "cos", "tan", "cot", "sec", "csc", "sinh", "cosh", "tanh", "coth", "arcsin", "arccos", "arctan", "log", "ln", "lg", "exp", "lim", "max", "min", "sup", "inf", "det", "dim", "gcd", "deg", "arg", "ker", "hom", "mod", "Pr"]);
// Symbols MathML treats as identifiers rather than operators.
const ORD = new Set(["∞", "∂", "∇", "ℏ", "∅", "ℵ", "ℜ", "ℑ", "℘", "ℓ"]);
const isLetter = (c: string): boolean => /\p{L}/u.test(c);
const isDigit = (c: string): boolean => /[0-9]/.test(c);
const bad = (): never => { throw new Error("mtef"); };

// A character of an MTEF CHAR record, refusing private-use codes (font-specific glyphs).
function charText(c: MtefChar): string {
  if (c.code < 0x20 || (c.code >= 0xd800 && c.code <= 0xdfff) || (c.code >= 0xe000 && c.code <= 0xf8ff)) bad();
  return String.fromCharCode(c.code);
}

// The token kind a character makes: mn digits, mi identifiers, mo operators, mtext text.
function tokenKind(c: MtefChar, s: string): "mi" | "mn" | "mo" | "mtext" | "mif" | "mib" {
  switch (c.tf) {
    case TF.NUMBER: return "mn";
    case TF.FUNCTION: return "mif";
    case TF.TEXT: return isDigit(s) || s === "." ? "mn" : "mtext";
    case TF.LCGREEK: case TF.UCGREEK: return "mi";
    case TF.VECTOR: return "mib";
    case TF.SYMBOL: return isLetter(s) || ORD.has(s) ? "mi" : "mo";
    default: return isDigit(s) ? "mn" : isLetter(s) || ORD.has(s) ? "mi" : "mo";
  }
}

// One token from a run of characters of the same kind.
function token(kind: string, text: string): string {
  const t = esc(text);
  if (kind === "mn") return `<mn>${t}</mn>`;
  if (kind === "mo") return `<mo>${t}</mo>`;
  if (kind === "mib") return `<mi mathvariant="bold">${t}</mi>`;
  if (kind === "mif") return text.length === 1 ? `<mi mathvariant="normal">${t}</mi>` : `<mi>${t}</mi>`;
  if (kind === "mtext") {
    if (FUNCS.has(text)) return `<mi>${t}</mi>`;
    if (text.length === 1 && isLetter(text)) return `<mi mathvariant="normal">${t}</mi>`;
    if (text.length === 1 && !isLetter(text) && text !== " ") return `<mo>${t}</mo>`;
    return `<mtext>${t}</mtext>`;
  }
  return `<mi>${t}</mi>`;
}

// An embellished character: the mark over it, a prime after it, or a strike through it.
function embellish(tok: string, emb: number[]): string {
  let out = tok;
  for (const e of emb) {
    if (EMBELL_OVER[e]) out = `<mover accent="true">${out}<mo>${EMBELL_OVER[e]}</mo></mover>`;
    else if (EMBELL_PRIME[e]) out = `<msup>${out}<mo>${EMBELL_PRIME[e]}</mo></msup>`;
    else if (e === EMB_BACKPRIME) out = `<mrow><mo>‵</mo>${out}</mrow>`;
    else if (e === EMB_SLASH) out = `<menclose notation="updiagonalstrike">${out}</menclose>`;
    else if (e === EMB_MIDBAR) out = `<menclose notation="horizontalstrike">${out}</menclose>`;
    else bad();
  }
  return out;
}

const wrap = (nodes: string[]): string => (nodes.length === 1 ? nodes[0] : `<mrow>${nodes.join("")}</mrow>`);
const slotOf = (l: MtefLine | null | undefined): string => (l && l.items.length ? wrap(renderList(l.items)) : "<mrow></mrow>");
const hasItems = (l: MtefLine | null | undefined): boolean => !!l && l.items.length > 0;

// A line's objects as MathML nodes: characters grouped into tokens, a script attached to the node
// before it, a large operator followed by its main slot.
function renderList(objs: MtefObj[]): string[] {
  const out: string[] = [];
  let run: { kind: string; text: string } | null = null;
  const flush = (): void => { if (run) { out.push(token(run.kind, run.text)); run = null; } };
  for (let i = 0; i < objs.length; i++) {
    const o = objs[i];
    if (o.t === "char") {
      const s = charText(o);
      const kind = tokenKind(o, s);
      if (o.emb.length) { flush(); out.push(embellish(token(kind, s), o.emb)); continue; }
      // Runs: digits (with a decimal point) into one mn, function / text letters into one name.
      const joins = run && run.kind === kind && (kind === "mn" || kind === "mif" || kind === "mtext");
      if (joins) run!.text += s;
      else { flush(); run = { kind, text: s }; }
      continue;
    }
    flush();
    if (o.t === "pile") { out.push(`<mtable${PILE_ALIGN[o.halign] ? ` columnalign="${PILE_ALIGN[o.halign]}"` : ""}>${o.lines.map((l) => `<mtr><mtd>${slotOf(l)}</mtd></mtr>`).join("")}</mtable>`); continue; }
    if (o.t === "matrix") { out.push(renderMatrix(o)); continue; }
    if (o.sel === SEL.SCRIPT) {
      const base = out.pop() ?? "<mrow></mrow>";
      out.push(scripts(base, o));
      continue;
    }
    if (o.sel === SEL.LSCRIPT) {
      // Leading scripts apply to the object after them.
      const next = objs[i + 1];
      const base = next ? renderList([next]) : [];
      if (next) i++;
      const [sub, sup] = lineSubs(o);
      out.push(`<mmultiscripts>${wrap(base.length ? base : ["<mrow></mrow>"])}<mprescripts></mprescripts>${hasItems(sub) ? slotOf(sub) : "<none></none>"}${hasItems(sup) ? slotOf(sup) : "<none></none>"}</mmultiscripts>`);
      continue;
    }
    out.push(...renderTmpl(o));
  }
  flush();
  return out;
}

const PILE_ALIGN: Record<number, string> = { 1: "left", 3: "right" };
const PART = ["none", "solid", "dashed", "dotted"];

function renderMatrix(o: MtefMatrix): string {
  const rows: string[] = [];
  for (let r = 0; r < o.rows; r++) rows.push(`<mtr>${o.cells.slice(r * o.cols, r * o.cols + o.cols).map((c) => `<mtd>${slotOf(c)}</mtd>`).join("")}</mtr>`);
  const attrs: string[] = [];
  const inner = (parts: number[]): string | null => {
    const mid = parts.slice(1, -1);
    return mid.some((p) => p) ? mid.map((p) => PART[p]).join(" ") : null;
  };
  const rl = inner(o.rowParts), cl = inner(o.colParts);
  if (rl) attrs.push(`rowlines="${rl}"`);
  if (cl) attrs.push(`columnlines="${cl}"`);
  const outer = [o.rowParts[0], o.rowParts[o.rows], o.colParts[0], o.colParts[o.cols]];
  if (outer.every((p) => p && p === outer[0])) attrs.push(`frame="${PART[outer[0]]}"`);
  return `<mtable${attrs.length ? " " + attrs.join(" ") : ""}>${rows.join("")}</mtable>`;
}

// A template's slots and characters, apart.
const lineSubs = (o: MtefTmpl): (MtefLine | null)[] => o.subs.filter((s): s is MtefLine | null => !s || s.t === "line");
const charSubs = (o: MtefTmpl): string[] => o.subs.filter((s): s is MtefChar => !!s && s.t === "char").map(charText);

function scripts(base: string, o: MtefTmpl): string {
  const [sub, sup] = lineSubs(o);
  if (hasItems(sub) && hasItems(sup)) return `<msubsup>${base}${slotOf(sub)}${slotOf(sup)}</msubsup>`;
  if (hasItems(sup)) return `<msup>${base}${slotOf(sup)}</msup>`;
  if (hasItems(sub)) return `<msub>${base}${slotOf(sub)}</msub>`;
  return base;
}

const fence = (c: string, form: "prefix" | "postfix"): string => `<mo fence="true" form="${form}" stretchy="true">${esc(c)}</mo>`;

// The most slots each template class holds; more means a layout not understood.
const MAX_SLOTS = (sel: number): number => (sel <= 12 || sel === SEL.UBAR || sel === SEL.OBAR || (sel >= SEL.LARROW && sel <= SEL.BARROW) || sel === SEL.UARROW || sel === SEL.OARROW || sel === SEL.OARC ? 1 : BIGOPS[sel] || sel === SEL.LIM ? 3 : 2);

function renderTmpl(o: MtefTmpl): string[] {
  const ls = lineSubs(o), chars = charSubs(o);
  const sel = o.sel;
  if (ls.length > MAX_SLOTS(sel)) bad();
  if (sel <= 12) {
    // A fence pair around the main slot; the stored characters win over the selector's default.
    const def = FENCES[sel];
    const left = o.vari === 2 ? "" : chars[0] ?? def[0];
    const right = o.vari === 1 ? "" : (o.vari === 2 ? chars[0] : chars[1]) ?? def[1];
    const body = ls[0] && ls[0].items.length ? renderList(ls[0].items) : [];
    return [`<mrow>${fence(left, "prefix")}${body.join("")}${fence(right, "postfix")}</mrow>`];
  }
  if (sel === SEL.ROOT) {
    return [o.vari === 1 && hasItems(ls[1]) ? `<mroot>${slotOf(ls[0])}${slotOf(ls[1])}</mroot>` : `<msqrt>${ls[0] && ls[0].items.length ? renderList(ls[0].items).join("") : ""}</msqrt>`];
  }
  if (sel === SEL.FRACT) return [`<mfrac>${slotOf(ls[0])}${slotOf(ls[1])}</mfrac>`];
  if (sel === SEL.SLFRACT) return [`<mfrac bevelled="true">${slotOf(ls[0])}${slotOf(ls[1])}</mfrac>`];
  if (sel === SEL.UBAR || sel === SEL.OBAR) {
    const n = sel === SEL.UBAR ? "bottom" : "top";
    const one = `<menclose notation="${n}">${slotOf(ls[0])}</menclose>`;
    return [o.vari === 1 ? `<menclose notation="${n}">${one}</menclose>` : one];
  }
  if (sel === SEL.LARROW || sel === SEL.RARROW || sel === SEL.BARROW) {
    const arrow = chars[0] ?? (sel === SEL.LARROW ? "←" : sel === SEL.RARROW ? "→" : "↔");
    const tag = o.vari === 1 ? "munder" : "mover";
    return [`<${tag}><mo stretchy="true">${esc(arrow)}</mo>${slotOf(ls[0])}</${tag}>`];
  }
  if (sel === SEL.UARROW || sel === SEL.OARROW) {
    const arrow = ["←", "→", "↔"][o.vari] ?? bad();
    const tag = sel === SEL.UARROW ? "munder" : "mover";
    return [`<${tag}>${slotOf(ls[0])}<mo stretchy="true">${arrow}</mo></${tag}>`];
  }
  if (sel === SEL.OARC) return [`<mover>${slotOf(ls[0])}<mo stretchy="true">⌒</mo></mover>`];
  if (sel === SEL.HBRACE_UP || sel === SEL.HBRACE_LO) {
    const up = sel === SEL.HBRACE_UP, tag = up ? "mover" : "munder";
    const inner = `<${tag}>${slotOf(ls[0])}<mo stretchy="true">${up ? "⏞" : "⏟"}</mo></${tag}>`;
    return [hasItems(ls[1]) ? `<${tag}>${inner}${slotOf(ls[1])}</${tag}>` : inner];
  }
  if (sel === SEL.LIM) {
    // main slot (the operator name), lower, upper
    const name = slotOf(ls[0]);
    const lo = o.vari !== 0 && hasItems(ls[1]), up = o.vari !== 1 && hasItems(ls[2]);
    if (lo && up) return [`<munderover>${name}${slotOf(ls[1])}${slotOf(ls[2])}</munderover>`];
    if (lo) return [`<munder>${name}${slotOf(ls[1])}</munder>`];
    if (up) return [`<mover>${name}${slotOf(ls[2])}</mover>`];
    return [name];
  }
  if (sel === SEL.DIRAC) {
    const l = o.vari === 2 ? "" : slotOf(ls[0]);
    const r = o.vari === 1 ? "" : slotOf(o.vari === 2 ? ls[0] : ls[1]);
    return [`<mrow><mo>⟨</mo>${l}<mo>|</mo>${r}<mo>⟩</mo></mrow>`];
  }
  const big = BIGOPS[sel];
  if (big) {
    // main slot (what the operator applies to), lower limit, upper limit, operator character
    const v = big.vars[o.vari] ?? bad();
    const op = `<mo movablelimits="false">${esc(chars[0] ?? v[2] ?? big.op)}</mo>`;
    const lo = v[0] && hasItems(ls[1]), up = v[1] && hasItems(ls[2]);
    const [t2, t1u, t1l] = big.sum ? ["munderover", "mover", "munder"] : ["msubsup", "msup", "msub"];
    const head = lo && up ? `<${t2}>${op}${slotOf(ls[1])}${slotOf(ls[2])}</${t2}>` : up ? `<${t1u}>${op}${slotOf(ls[2])}</${t1u}>` : lo ? `<${t1l}>${op}${slotOf(ls[1])}</${t1l}>` : op;
    return [head, ...(ls[0] && ls[0].items.length ? renderList(ls[0].items) : [])];
  }
  return bad(); // long division and anything unknown
}
