// Equation 3.0 preview: the MTEF tree laid out and drawn as EMF (Unicode text, unlike 8-bit WMF); metrics approximate.
import { BIGOPS, EMBELL_OVER, EMBELL_PRIME, FENCES, SEL, TF, type MtefChar, type MtefLine, type MtefObj, type MtefTmpl } from "./mtef";

const EM = 240; // 12pt in twips, Equation Editor's full size
const SCALE = [1, 0.58, 0.42]; // full, sub, sub-sub
const FACE = "Times New Roman";

type Text = { k: "text"; x: number; y: number; s: string; size: number; italic: boolean; bold: boolean };
type Path = { k: "path"; pts: [number, number][] };
type Op = Text | Path;
// A laid-out box: width, ascent above the baseline, descent below; ops relative to (left, baseline).
interface Box { w: number; a: number; d: number; ops: Op[] }

const empty = (em: number): Box => ({ w: 0, a: em * 0.7, d: em * 0.22, ops: [] });
const shift = (ops: Op[], dx: number, dy: number): Op[] =>
  ops.map((o) => (o.k === "text" ? { ...o, x: o.x + dx, y: o.y + dy } : { k: "path", pts: o.pts.map(([x, y]) => [x + dx, y + dy] as [number, number]) }));

// Times New Roman advance widths in thousandths of an em (regular, then italic), for ASC250, 333, 420, 500, 500, 833, 778, 214, 333, 333, 500, 675, 250, 333, 250, 278, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 675, 675, 675, 500, 920, 611, 611, 667, 722, 611, 611, 722, 722, 333, 444, 667, 556, 833, 667, 722, 611, 722, 611, 500, 556, 722, 611, 833, 611, 556, 556, 389, 278, 389, 422, 500, 333, 500, 500, 444, 500, 444, 278, 500, 500, 278, 278, 444, 278, 722, 500, 500, 500, 500, 389, 389, 278, 500, 444, 667, 444, 444, 389, 400, 275, 400, 541, 525, 498, 394, 465, 394, 405, 496, 491, 278, 480, 433, 502, 444, 428, 500, 501, 480, 493, 358, 459, 553, 440, 621, 706, 569, 587, 722, 604, 639, 722, 594, 761, 703, 723 and Greek.
const ADV_CHARS = " !\"#$%&'()*+,-./0123456789:;<=>?@ABCDEFGHIJKLMNOPQRSTUVWXYZ[\\]^_`abcdefghijklmnopqrstuvwxyz{|}~αβγδεζηθικλμνξοπρστυφχψωΓΔΘΛΞΠΣΦΨΩ";
const ADV_R = [250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444, 921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722, 556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500, 333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500, 500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541, 524, 509, 442, 471, 420, 414, 523, 479, 269, 504, 485, 536, 452, 446, 500, 505, 499, 539, 402, 495, 577, 444, 626, 658, 578, 643, 722, 725, 643, 722, 582, 731, 738, 743];
const ADV_I = [250, 333, 420, 500, 500, 833, 778, 214, 333, 333, 500, 675, 250, 333, 250, 278, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 675, 675, 675, 500, 920, 611, 611, 667, 722, 611, 611, 722, 722, 333, 444, 667, 556, 833, 667, 722, 611, 722, 611, 500, 556, 722, 611, 833, 611, 556, 556, 389, 278, 389, 422, 500, 333, 500, 500, 444, 500, 444, 278, 500, 500, 278, 278, 444, 278, 722, 500, 500, 500, 500, 389, 389, 278, 500, 444, 667, 444, 444, 389, 400, 275, 400, 541, 525, 498, 394, 465, 394, 405, 496, 491, 278, 480, 433, 502, 444, 428, 500, 501, 480, 493, 358, 459, 553, 440, 621, 706, 569, 587, 722, 604, 639, 722, 594, 761, 703, 723];
// Advance of a character, as a fraction of the em.
function adv(c: string, italic = false): number {
  const k = ADV_CHARS.indexOf(c);
  if (k >= 0) return (italic ? ADV_I : ADV_R)[k]! / 1000;
  if (/[…∞]/.test(c)) return 1;
  if (/[−±∓×÷=≠≤≥≈≡∼≅∝→←↔⇒⇔∈∉⊂⊆∪∩]/.test(c)) return 0.564;
  if (c === "\u2009" || c === "\u00a0") return 0.25;
  return 0.6;
}
// Operators that get space on both sides.
const SPACED = /[+\-=<>±∓×÷−≤≥≠≈≡→←↔⇒⇔∈∉⊂⊆∪∩∝∼≅⋅]/;

class Layout {
  lvl(l: number): number { return EM * SCALE[Math.min(l, 2)]; }

  char(c: MtefChar, l: number): Box {
    const em = this.lvl(l);
    const s = String.fromCharCode(c.code);
    const italic = c.tf === TF.VARIABLE || (c.tf !== TF.TEXT && c.tf !== TF.FUNCTION && c.tf !== TF.NUMBER && c.tf !== TF.SYMBOL && /[a-zA-Z]/.test(s));
    const pad = c.tf === TF.SYMBOL && SPACED.test(s) ? em * 0.18 : 0;
    const w = adv(s, italic) * em;
    const box: Box = { w: w + pad * 2, a: em * 0.7, d: em * 0.22, ops: [{ k: "text", x: pad, y: 0, s, size: em, italic, bold: c.tf === TF.VECTOR }] };
    for (const e of c.emb) this.embellish(box, e, em, pad, w);
    return box;
  }

  embellish(box: Box, e: number, em: number, x0: number, w: number): void {
    const top = -box.a - em * 0.08;
    const cx = x0 + w / 2;
    const path = (pts: [number, number][]): void => { box.ops.push({ k: "path", pts }); };
    if (EMBELL_PRIME[e]) {
      box.ops.push({ k: "text", x: box.w, y: -em * 0.35, s: EMBELL_PRIME[e], size: em * 0.7, italic: false, bold: false });
      box.w += em * 0.25 * (e === 18 ? 3 : e === 6 ? 2 : 1);
      return;
    }
    const mark = EMBELL_OVER[e];
    if (e === 10) { path([[x0, box.d], [x0 + w, -box.a]]); return; } // slash through
    if (e === 16) { path([[x0, -em * 0.25], [x0 + w, -em * 0.25]]); return; } // mid-height bar
    if (!mark) return;
    const h = em * 0.12;
    if (mark === "ˆ") path([[cx - w * 0.35, top], [cx, top - h], [cx + w * 0.35, top]]);
    else if (mark === "˜") path([[cx - w * 0.4, top], [cx - w * 0.15, top - h], [cx + w * 0.15, top], [cx + w * 0.4, top - h]]);
    else if (mark === "‾") path([[x0, top], [x0 + w, top]]);
    else if (mark === "⌢") path([[cx - w * 0.4, top], [cx - w * 0.2, top - h], [cx + w * 0.2, top - h], [cx + w * 0.4, top]]);
    else if (mark === "⌣") path([[cx - w * 0.4, top - h], [cx - w * 0.2, top], [cx + w * 0.2, top], [cx + w * 0.4, top - h]]);
    else if (/[˙¨⃛]/.test(mark)) {
      const n = mark === "˙" ? 1 : mark === "¨" ? 2 : 3;
      for (let i = 0; i < n; i++) { const x = cx + (i - (n - 1) / 2) * em * 0.16; path([[x, top - h / 2], [x + 1, top - h / 2]]); }
    } else {
      // arrows (left, right, both, harpoons)
      const l = cx - w * 0.45, r = cx + w * 0.45, y = top - h / 2;
      path([[l, y], [r, y]]);
      if (/[→↔⇀]/.test(mark)) path([[r - h, y - h * 0.7], [r, y], ...(mark === "⇀" ? [] : [[r - h, y + h * 0.7]] as [number, number][])]);
      if (/[←↔↼]/.test(mark)) path([[l + h, y - h * 0.7], [l, y], ...(mark === "↼" ? [] : [[l + h, y + h * 0.7]] as [number, number][])]);
    }
    box.a += h * 1.5;
  }

  // Boxes side by side on one baseline; a script template attaches to the box before it.
  row(items: MtefObj[], l: number): Box {
    const em = this.lvl(l);
    const out: Box = { w: 0, a: 0, d: 0, ops: [] };
    let prev: Box | null = null;
    const put = (b: Box): void => {
      out.ops.push(...shift(b.ops, out.w, 0));
      out.w += b.w;
      out.a = Math.max(out.a, b.a);
      out.d = Math.max(out.d, b.d);
      prev = b;
    };
    let fn = false; // the previous object ends a function name
    for (const it of items) {
      if (it.t === "tmpl" && it.sel === SEL.SCRIPT) { put(this.scripts(it, l, prev ?? empty(em))); continue; }
      const isFn = it.t === "char" && it.tf === TF.FUNCTION;
      if (fn && !isFn) out.w += em * 0.17; // a thin space after "sin", "log" ...
      fn = isFn;
      put(this.obj(it, l));
    }
    if (!items.length) { out.a = em * 0.7; out.d = em * 0.22; }
    return out;
  }

  slot(s: MtefLine | null | undefined, l: number): Box | null {
    return s && s.items.length ? this.row(s.items, l) : null;
  }

  obj(o: MtefObj, l: number): Box {
    if (o.t === "char") return this.char(o, l);
    if (o.t === "pile") return this.grid(o.lines.map((x) => [x]), l, o.halign);
    if (o.t === "matrix") {
      const rows: (MtefLine | null)[][] = [];
      for (let r = 0; r < o.rows; r++) rows.push(o.cells.slice(r * o.cols, r * o.cols + o.cols));
      return this.grid(rows, l, 2);
    }
    return this.tmpl(o, l);
  }

  grid(rows: (MtefLine | null)[][], l: number, halign: number): Box {
    const em = this.lvl(l);
    const cells = rows.map((r) => r.map((c) => this.slot(c, l) ?? empty(em)));
    const cols = Math.max(...cells.map((r) => r.length));
    const colW = Array.from({ length: cols }, (_, c) => Math.max(...cells.map((r) => r[c]?.w ?? 0)));
    const gapX = em * 0.8, gapY = em * 0.25;
    const out: Box = { w: colW.reduce((s, w) => s + w, 0) + gapX * (cols - 1), a: 0, d: 0, ops: [] };
    let y = 0; // top of the current row, from the grid's top
    for (const r of cells) {
      const a = Math.max(...r.map((b) => b.a)), d = Math.max(...r.map((b) => b.d));
      let x = 0;
      r.forEach((b, c) => {
        const free = colW[c] - b.w;
        const dx = halign === 1 ? 0 : halign === 3 ? free : free / 2;
        out.ops.push(...shift(b.ops, x + dx, y + a));
        x += colW[c] + gapX;
      });
      y += a + d + gapY;
    }
    const h = y - gapY;
    const axis = em * 0.27; // centred on the math axis
    out.ops = shift(out.ops, 0, -h / 2 - axis);
    out.a = h / 2 + axis;
    out.d = h / 2 - axis;
    return out;
  }

  scripts(t: MtefTmpl, l: number, base: Box): Box {
    const em = this.lvl(l);
    const [sub, sup] = t.subs.filter((s): s is MtefLine | null => !s || s.t === "line");
    const b = this.slot(sub, l + 1), p = this.slot(sup, l + 1);
    const out: Box = { w: Math.max(b?.w ?? 0, p?.w ?? 0) + em * 0.05, a: base.a, d: base.d, ops: [] };
    if (p) {
      const y = -Math.max(base.a * 0.55, em * 0.38);
      out.ops.push(...shift(p.ops, em * 0.03, y));
      out.a = Math.max(out.a, p.a - y);
    }
    if (b) {
      const y = Math.max(em * 0.2, base.d * 0.6 + b.a * 0.4);
      out.ops.push(...shift(b.ops, em * 0.03, y));
      out.d = Math.max(out.d, b.d + y);
    }
    return out;
  }

  // A stack of boxes centred on each other: top to bottom, `base` sitting on the baseline.
  stack(parts: (Box | null)[], baseIdx: number, gap: number): Box {
    const w = Math.max(...parts.map((p) => p?.w ?? 0));
    const out: Box = { w, a: 0, d: 0, ops: [] };
    const base = parts[baseIdx]!;
    out.ops.push(...shift(base.ops, (w - base.w) / 2, 0));
    let top = -base.a, bottom = base.d;
    for (let i = baseIdx - 1; i >= 0; i--) { const p = parts[i]; if (!p) continue; const y = top - gap - p.d; out.ops.push(...shift(p.ops, (w - p.w) / 2, y)); top = y - p.a; }
    for (let i = baseIdx + 1; i < parts.length; i++) { const p = parts[i]; if (!p) continue; const y = bottom + gap + p.a; out.ops.push(...shift(p.ops, (w - p.w) / 2, y)); bottom = y + p.d; }
    out.a = -top;
    out.d = bottom;
    return out;
  }

  rule(w: number, y: number): Op { return { k: "path", pts: [[0, y], [w, y]] }; }

  fence(c: string, top: number, bottom: number, em: number, right: boolean): Box {
    const fw = c ? em * 0.32 : 0;
    const H = bottom - top, mid = (top + bottom) / 2;
    const P = (x: number, y: number): [number, number] => [right ? fw - x : x, y];
    let pts: [number, number][][] = [];
    if (c === "(" || c === ")") pts = [Array.from({ length: 9 }, (_, i) => P(fw * (0.85 - 0.6 * Math.sin((Math.PI * i) / 8)), top + (H * i) / 8))];
    else if (c === "[" || c === "]") pts = [[P(fw * 0.8, top), P(fw * 0.3, top), P(fw * 0.3, bottom), P(fw * 0.8, bottom)]];
    else if (c === "{" || c === "}") pts = [[P(fw * 0.85, top), P(fw * 0.5, top + H * 0.08), P(fw * 0.5, mid - H * 0.08), P(fw * 0.15, mid), P(fw * 0.5, mid + H * 0.08), P(fw * 0.5, bottom - H * 0.08), P(fw * 0.85, bottom)]];
    else if (c === "|") pts = [[[fw / 2, top], [fw / 2, bottom]]];
    else if (c === "‖") pts = [[[fw * 0.3, top], [fw * 0.3, bottom]], [[fw * 0.7, top], [fw * 0.7, bottom]]];
    else if (c === "⟨" || c === "⟩") pts = [[P(fw * 0.8, top), P(fw * 0.2, mid), P(fw * 0.8, bottom)]];
    else if (c === "⌊" || c === "⌋") pts = [[P(fw * 0.3, top), P(fw * 0.3, bottom), P(fw * 0.8, bottom)]];
    else if (c === "⌈" || c === "⌉") pts = [[P(fw * 0.8, top), P(fw * 0.3, top), P(fw * 0.3, bottom)]];
    else if (c) return { w: adv(c) * em, a: -top, d: bottom, ops: [{ k: "text", x: 0, y: 0, s: c, size: em, italic: false, bold: false }] };
    return { w: fw, a: -top, d: bottom, ops: pts.map((p) => ({ k: "path", pts: p })) };
  }

  tmpl(t: MtefTmpl, l: number): Box {
    const em = this.lvl(l);
    const ls = t.subs.filter((s): s is MtefLine | null => !s || s.t === "line");
    const chars = t.subs.filter((s): s is MtefChar => !!s && s.t === "char").map((c) => String.fromCharCode(c.code));
    const sel = t.sel;
    if (sel <= 12) {
      const body = this.slot(ls[0], l) ?? empty(em);
      const def = FENCES[sel] ?? ["(", ")"];
      const lc = t.vari === 2 ? "" : chars[0] ?? def[0];
      const rc = t.vari === 1 ? "" : (t.vari === 2 ? chars[0] : chars[1]) ?? def[1];
      const top = -Math.max(body.a, em * 0.7) - em * 0.05, bottom = Math.max(body.d, em * 0.22) + em * 0.05;
      return this.hcat([this.fence(lc, top, bottom, em, false), body, this.fence(rc, top, bottom, em, true)]);
    }
    if (sel === SEL.FRACT || sel === SEL.SLFRACT) {
      const sub = t.vari === 1 ? l + 1 : l;
      const n = this.slot(ls[0], sub) ?? empty(em), d = this.slot(ls[1], sub) ?? empty(em);
      if (sel === SEL.SLFRACT) return this.hcat([n, this.char({ t: "char", tf: TF.TEXT, code: 0x2f, emb: [] }, l), d]);
      const axis = em * 0.27, gap = em * 0.12, w = Math.max(n.w, d.w) + em * 0.2;
      const out: Box = { w, a: axis + gap + n.d + n.a, d: -axis + gap + d.a + d.d, ops: [] };
      out.ops.push(...shift(n.ops, (w - n.w) / 2, -axis - gap - n.d));
      out.ops.push(...shift(d.ops, (w - d.w) / 2, -axis + gap + d.a));
      out.ops.push(this.rule(w, -axis));
      return this.pad(out, em * 0.05);
    }
    if (sel === SEL.ROOT) {
      const r = this.slot(ls[0], l) ?? empty(em);
      const idx = t.vari === 1 ? this.slot(ls[1], l + 1) : null;
      const gap = em * 0.12, top = -r.a - gap, bottom = r.d, sw = em * 0.55;
      const lead = idx ? Math.max(0, idx.w - sw * 0.35) : 0;
      const tickY = bottom - (bottom - top) * 0.45;
      const out: Box = { w: lead + sw + r.w + em * 0.1, a: -top + em * 0.03, d: bottom, ops: [] };
      out.ops.push({ k: "path", pts: [[lead, tickY], [lead + sw * 0.2, tickY - em * 0.06], [lead + sw * 0.5, bottom], [lead + sw, top], [out.w, top]] });
      out.ops.push(...shift(r.ops, lead + sw + em * 0.05, 0));
      if (idx) {
        const y = tickY - em * 0.08 - idx.d;
        out.ops.push(...shift(idx.ops, 0, y));
        out.a = Math.max(out.a, idx.a - y);
      }
      return out;
    }
    if (sel === SEL.UBAR || sel === SEL.OBAR) {
      const b = this.slot(ls[0], l) ?? empty(em);
      const n = t.vari === 1 ? 2 : 1;
      const out: Box = { ...b, ops: [...b.ops] };
      for (let i = 0; i < n; i++) {
        if (sel === SEL.OBAR) { const y = -b.a - em * (0.08 + i * 0.1); out.ops.push(this.rule(b.w, y)); out.a = -y + em * 0.04; }
        else { const y = b.d + em * (0.08 + i * 0.1); out.ops.push(this.rule(b.w, y)); out.d = y + em * 0.04; }
      }
      return out;
    }
    if ((sel >= SEL.LARROW && sel <= SEL.BARROW) || sel === SEL.UARROW || sel === SEL.OARROW) {
      const arrowBox = sel <= SEL.BARROW;
      const b = this.slot(ls[0], arrowBox ? l + 1 : l) ?? empty(em);
      const kind = arrowBox ? sel - SEL.LARROW : t.vari; // 0 left, 1 right, 2 both
      const w = Math.max(b.w, em) + em * 0.2;
      const h = em * 0.12;
      const arrow: Box = { w, a: h, d: h, ops: [this.rule(w, 0)] };
      if (kind !== 0) arrow.ops.push({ k: "path", pts: [[w - h * 1.4, -h], [w, 0], [w - h * 1.4, h]] });
      if (kind !== 1) arrow.ops.push({ k: "path", pts: [[h * 1.4, -h], [0, 0], [h * 1.4, h]] });
      if (arrowBox) {
        const axisArrow = { ...arrow, ops: shift(arrow.ops, 0, -em * 0.27), a: em * 0.27 + h, d: 0 };
        return t.vari === 1 ? this.stack([axisArrow, b], 0, em * 0.05) : this.stack([b, axisArrow], 1, em * 0.05);
      }
      return sel === SEL.OARROW ? this.stack([arrow, b], 1, em * 0.05) : this.stack([b, arrow], 0, em * 0.05);
    }
    if (sel === SEL.OARC) {
      const b = this.slot(ls[0], l) ?? empty(em), h = em * 0.12;
      return this.stack([{ w: b.w, a: h, d: 0, ops: [{ k: "path", pts: [[0, 0], [b.w * 0.2, -h], [b.w * 0.8, -h], [b.w, 0]] }] }, b], 1, em * 0.05);
    }
    if (sel === SEL.HBRACE_UP || sel === SEL.HBRACE_LO) {
      const b = this.slot(ls[0], l) ?? empty(em), label = this.slot(ls[1], l + 1), h = em * 0.15, w = b.w;
      const up = sel === SEL.HBRACE_UP, s = up ? -1 : 1;
      const brace: Box = { w, a: up ? h : 0, d: up ? 0 : h, ops: [{ k: "path", pts: [[0, 0], [w * 0.05, (s * h) / 2], [w * 0.45, (s * h) / 2], [w * 0.5, s * h], [w * 0.55, (s * h) / 2], [w * 0.95, (s * h) / 2], [w, 0]] }] };
      return up ? this.stack([label, brace, b], 2, em * 0.05) : this.stack([b, brace, label], 0, em * 0.05);
    }
    if (sel === SEL.LIM) {
      const name = this.slot(ls[0], l) ?? empty(em);
      return this.stack([t.vari !== 1 ? this.slot(ls[2], l + 1) : null, name, t.vari !== 0 ? this.slot(ls[1], l + 1) : null], 1, em * 0.04);
    }
    if (sel === SEL.LSCRIPT) return this.scripts(t, l, empty(em));
    if (sel === SEL.LDIV) {
      // a ")" curve then a bar over the dividend; the quotient (variation 1) above the bar
      const b = this.slot(ls[0], l) ?? empty(em), gap = em * 0.1, cw = em * 0.3;
      const top = -b.a - gap, bottom = b.d + em * 0.04;
      const sign: Box = { w: cw + b.w + em * 0.08, a: -top + em * 0.04, d: bottom, ops: [...shift(b.ops, cw + em * 0.04, 0)] };
      sign.ops.push({ k: "path", pts: [...Array.from({ length: 7 }, (_, i) => [cw * 0.2 + cw * 0.5 * Math.sin((Math.PI * i) / 6), top + ((bottom - top) * i) / 6] as [number, number])] });
      sign.ops.push({ k: "path", pts: [[cw * 0.2, top], [sign.w, top]] });
      const q = t.vari === 1 ? this.slot(ls[1], l) : null;
      if (!q) return sign;
      const y = top - em * 0.08 - q.d;
      return { ...sign, a: Math.max(sign.a, q.a - y), ops: [...sign.ops, ...shift(q.ops, sign.w - q.w - em * 0.04, y)] };
    }
    if (sel === SEL.DIRAC) {
      const cs = (s: string): Box => this.char({ t: "char", tf: TF.SYMBOL, code: s.charCodeAt(0), emb: [] }, l);
      const parts: Box[] = [cs("⟨")];
      if (t.vari !== 2) parts.push(this.slot(ls[0], l) ?? empty(em));
      parts.push(cs("|"));
      if (t.vari !== 1) parts.push(this.slot(t.vari === 2 ? ls[0] : ls[1], l) ?? empty(em));
      parts.push(cs("⟩"));
      return this.hcat(parts);
    }
    const big = BIGOPS[sel];
    if (big) {
      const v = big.vars[t.vari] ?? [false, false];
      const opc = chars[0] ?? v[2] ?? big.op;
      const size = em * (big.sum ? 1.4 : 1.5);
      const isInt = /[∫-∳]/.test(opc);
      const opBox: Box = { w: size * (isInt ? 0.45 : 0.8), a: size * 0.72 - em * 0.15, d: size * 0.28 + em * 0.15, ops: [{ k: "text", x: 0, y: em * 0.15, s: opc, size, italic: false, bold: false }] };
      const lo = v[0] ? this.slot(ls[1], l + 1) : null, up = v[1] ? this.slot(ls[2], l + 1) : null;
      let head: Box;
      if (big.sum) head = this.stack([up, opBox, lo], 1, em * 0.06);
      else {
        head = { ...opBox, ops: [...opBox.ops] };
        const x = opBox.w + em * 0.05;
        let w = opBox.w;
        if (up) { const y = -opBox.a + up.a * 0.6; head.ops.push(...shift(up.ops, x, y)); w = Math.max(w, x + up.w); head.a = Math.max(head.a, up.a - y); }
        if (lo) { const y = opBox.d - lo.d * 0.4; head.ops.push(...shift(lo.ops, x, y)); w = Math.max(w, x + lo.w); head.d = Math.max(head.d, y + lo.d); }
        head.w = w;
      }
      const main = this.slot(ls[0], l);
      return this.hcat(main ? [this.pad(head, em * 0.08), main] : [this.pad(head, em * 0.08)]);
    }
    return this.row(ls.flatMap((s) => s?.items ?? []), l); // anything else: its slots in a row
  }

  hcat(parts: Box[]): Box {
    const out: Box = { w: 0, a: 0, d: 0, ops: [] };
    for (const p of parts) { out.ops.push(...shift(p.ops, out.w, 0)); out.w += p.w; out.a = Math.max(out.a, p.a); out.d = Math.max(out.d, p.d); }
    return out;
  }

  pad(b: Box, x: number): Box { return { ...b, w: b.w + x * 2, ops: shift(b.ops, x, 0) }; }
}

// EMF writer (one twip per device unit)

class Emf {
  recs: Uint8Array[] = [];
  handles = 1;
  rec(type: number, body: (dv: DataView) => void, size: number): void {
    const b = new Uint8Array(size);
    const dv = new DataView(b.buffer);
    dv.setUint32(0, type, true);
    dv.setUint32(4, size, true);
    body(dv);
    this.recs.push(b);
  }
}

const fontKey = (t: Text): string => `${Math.round(t.size)}|${t.italic}|${t.bold}`;

function emf(ops: Op[], w: number, h: number): Uint8Array {
  const e = new Emf();
  const W = Math.max(1, Math.ceil(w)), H = Math.max(1, Math.ceil(h));
  e.rec(18, (dv) => dv.setUint32(8, 1, true), 12); // SETBKMODE transparent
  e.rec(22, (dv) => dv.setUint32(8, 24, true), 12); // SETTEXTALIGN baseline
  e.rec(24, (dv) => dv.setUint32(8, 0, true), 12); // SETTEXTCOLOR black
  const pen = e.handles++;
  e.rec(38, (dv) => { dv.setUint32(8, pen, true); dv.setUint32(12, 0, true); dv.setInt32(16, Math.round(EM * 0.045), true); dv.setUint32(24, 0, true); }, 28); // CREATEPEN
  e.rec(37, (dv) => dv.setUint32(8, pen, true), 12);
  const fonts = new Map<string, number>();
  let cur = "";
  for (const o of ops) {
    if (o.k === "path") {
      const n = o.pts.length;
      e.rec(4, (dv) => {
        const xs = o.pts.map((p) => Math.round(p[0])), ys = o.pts.map((p) => Math.round(p[1]));
        dv.setInt32(8, Math.min(...xs), true); dv.setInt32(12, Math.min(...ys), true); dv.setInt32(16, Math.max(...xs), true); dv.setInt32(20, Math.max(...ys), true);
        dv.setUint32(24, n, true);
        o.pts.forEach((_, i) => { dv.setInt32(28 + i * 8, xs[i], true); dv.setInt32(32 + i * 8, ys[i], true); });
      }, 28 + n * 8); // POLYLINE
      continue;
    }
    const key = fontKey(o);
    if (!fonts.has(key)) {
      const h = e.handles++;
      fonts.set(key, h);
      e.rec(82, (dv) => {
        dv.setUint32(8, h, true);
        dv.setInt32(12, -Math.round(o.size), true); // character height
        dv.setInt32(28, o.bold ? 700 : 400, true);
        dv.setUint8(32, o.italic ? 1 : 0);
        dv.setUint8(35, 1); // DEFAULT_CHARSET
        for (let i = 0; i < FACE.length; i++) dv.setUint16(40 + i * 2, FACE.charCodeAt(i), true);
      }, 104); // EXTCREATEFONTINDIRECTW
    }
    if (key !== cur) { const h = fonts.get(key)!; e.rec(37, (dv) => dv.setUint32(8, h, true), 12); cur = key; }
    const s = o.s;
    const strBytes = Math.ceil((s.length * 2) / 4) * 4;
    const size = 76 + strBytes + s.length * 4;
    e.rec(84, (dv) => {
      const x = Math.round(o.x), y = Math.round(o.y), wd = Math.round(adv(s) * o.size);
      dv.setInt32(8, x, true); dv.setInt32(12, Math.round(y - o.size), true); dv.setInt32(16, x + wd, true); dv.setInt32(20, Math.round(y + o.size * 0.3), true);
      dv.setUint32(24, 1, true); // GM_COMPATIBLE
      dv.setFloat32(28, 1, true); dv.setFloat32(32, 1, true);
      dv.setInt32(36, x, true); dv.setInt32(40, y, true);
      dv.setUint32(44, s.length, true);
      dv.setUint32(48, 76, true); // offString
      dv.setUint32(52, 0, true); // options
      dv.setUint32(72, 76 + strBytes, true); // offDx
      for (let i = 0; i < s.length; i++) dv.setUint16(76 + i * 2, s.charCodeAt(i), true);
      for (let i = 0; i < s.length; i++) dv.setUint32(76 + strBytes + i * 4, Math.round(adv(s[i]) * o.size), true);
    }, size); // EXTTEXTOUTW
  }
  e.rec(37, (dv) => dv.setUint32(8, 0x80000007, true), 12); // stock pen and font selected before ours are deleted
  e.rec(37, (dv) => dv.setUint32(8, 0x8000000d, true), 12);
  for (let h = 1; h < e.handles; h++) e.rec(40, (dv) => dv.setUint32(8, h, true), 12); // DELETEOBJECT
  e.rec(14, (dv) => { dv.setUint32(8, 0, true); dv.setUint32(12, 16, true); dv.setUint32(16, 20, true); }, 20); // EOF
  // Header: a 1440-dpi reference device, so one logical unit is one twip.
  const total = 108 + e.recs.reduce((s, r) => s + r.length, 0);
  const head = new Uint8Array(108);
  const dv = new DataView(head.buffer);
  dv.setUint32(0, 1, true); dv.setUint32(4, 108, true);
  dv.setInt32(8, 0, true); dv.setInt32(12, 0, true); dv.setInt32(16, W - 1, true); dv.setInt32(20, H - 1, true); // rclBounds
  const hmm = (tw: number): number => Math.round((tw * 2540) / 1440); // twips -> 0.01 mm
  dv.setInt32(24, 0, true); dv.setInt32(28, 0, true); dv.setInt32(32, hmm(W) - 1, true); dv.setInt32(36, hmm(H) - 1, true); // rclFrame
  dv.setUint32(40, 0x464d4520, true); // " EMF"
  dv.setUint32(44, 0x10000, true);
  dv.setUint32(48, total, true);
  dv.setUint32(52, e.recs.length + 1, true);
  dv.setUint16(56, e.handles, true);
  dv.setInt32(72, 11906, true); dv.setInt32(76, 16838, true); // szlDevice: A4 at 1440 dpi
  dv.setInt32(80, 210, true); dv.setInt32(84, 297, true); // szlMillimeters
  dv.setInt32(100, 210000, true); dv.setInt32(104, 297000, true); // szlMicrometers
  const out = new Uint8Array(total);
  out.set(head, 0);
  let at = 108;
  for (const r of e.recs) { out.set(r, at); at += r.length; }
  return out;
}

/** The preview of an equation: an EMF drawing and its size in twips (and the baseline from its top). */
export function equationPreview(objs: MtefObj[]): { emf: Uint8Array; wTw: number; hTw: number; baseTw: number } {
  const lay = new Layout();
  const box = objs.length === 1 && objs[0].t !== "char" && objs[0].t !== "tmpl" ? lay.obj(objs[0], 0) : lay.row(objs, 0);
  const pad = EM * 0.06;
  const w = box.w + pad * 2, h = box.a + box.d + pad * 2;
  const ops = shift(box.ops, pad, box.a + pad);
  return { emf: emf(ops, w, h), wTw: Math.ceil(w), hTw: Math.ceil(h), baseTw: Math.round(box.a + pad) };
}
