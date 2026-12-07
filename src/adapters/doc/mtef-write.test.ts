import temml from "temml";
import { describe, expect, it } from "vitest";
import { mtefBytes, mtefToMathml, parseMtef, mtefModelToMathml } from "./mtef";
import { EQUATION3_CLSID, equationNative, equationStorage, mathmlToEquationNative, mathmlToMtefModel, writeMtef } from "./mtef-write";

const math = (latex: string): Element => {
  const html = temml.renderToString(latex, { xml: true, throwOnError: false });
  return new DOMParser().parseFromString(html, "text/html").querySelector("math")!;
};
const parse = (ml: string): Element => new DOMParser().parseFromString(ml, "text/html").querySelector("math")!;
const records = (latex: string): number[] => Array.from(writeMtef(mathmlToMtefModel(math(latex))).subarray(5));
const CH = (tf: number, code: number) => [0x02, 0x80 + tf, code & 0xff, code >> 8];

describe("mathml -> mtef", () => {
  it("writes a superscript as a script template after its base, in sub size", () => {
    // FULL, LINE, x, TMPL(script, sup), SUB, null sub slot, LINE(2), END, END tmpl, FULL, +, 1, END line, END
    expect(records("x^2+1")).toEqual([0x0a, 0x01, ...CH(3, 0x78), 0x03, 0x0f, 0x00, 0x00, 0x0b, 0x11, 0x01, ...CH(8, 0x32), 0x00, 0x00, 0x0a, ...CH(6, 0x2b), ...CH(8, 0x31), 0x00, 0x00]);
  });
  it("writes a fraction and a square root", () => {
    expect(records("\\frac{a}{b}")).toEqual([0x0a, 0x01, 0x03, 0x0e, 0x00, 0x00, 0x01, ...CH(3, 0x61), 0x00, 0x01, ...CH(3, 0x62), 0x00, 0x00, 0x00, 0x00]);
    expect(records("\\sqrt{x}")).toEqual([0x0a, 0x01, 0x03, 0x0d, 0x00, 0x00, 0x01, ...CH(3, 0x78), 0x00, 0x0b, 0x11, 0x00, 0x0a, 0x00, 0x00]);
  });
  it("writes a sum as main slot, lower, upper and the operator character", () => {
    const r = records("\\sum_{i=1}^{n} i");
    expect(r.slice(0, 6)).toEqual([0x0a, 0x01, 0x03, 0x1e, 0x01, 0x00]); // summation with limits beside, both
    expect(r.slice(6, 12)).toEqual([0x01, ...CH(3, 0x69), 0x00]); // the main slot holds what follows
    expect(r.slice(-9)).toEqual([0x0d, ...CH(6, 0x2211), 0x00, 0x0a, 0x00, 0x00]);
  });
  it("writes stretchy fences as a fence template with its characters", () => {
    expect(records("\\left[a\\right)")).toEqual([0x0a, 0x01, 0x03, 0x03, 0x00, 0x00, 0x01, ...CH(3, 0x61), 0x00, ...CH(22, 0x5b), ...CH(22, 0x29), 0x00, 0x00, 0x00]);
  });
  it("writes an accent as an embellishment, each closed by an END", () => {
    expect(records("\\hat{x}")).toEqual([0x0a, 0x01, 0x22, 0x83, 0x78, 0x00, 0x06, 0x09, 0x00, 0x00, 0x00, 0x00]);
  });
  it("gives each character the typeface of its role", () => {
    const r = records("\\alpha \\sin \\Gamma \\text{a} \\mathbf{v}");
    const tfs = [] as number[];
    for (let i = 2; i < r.length; i++) if (r[i] === 0x02) { tfs.push(r[i + 1] - 0x80); i += 3; }
    expect(tfs).toEqual([4, 2, 2, 2, 5, 1, 7]);
  });
  it("writes a two-column table as a matrix and a one-column table as a pile", () => {
    expect(records("\\begin{matrix}a&b\\\\c&d\\end{matrix}").slice(2, 10)).toEqual([0x05, 0x01, 0x02, 0x01, 0x02, 0x02, 0x00, 0x00]);
    expect(records("\\begin{matrix}a\\\\b\\end{matrix}").slice(0, 4)).toEqual([0x0a, 0x04, 0x02, 0x01]);
  });

  const LATEX = [
    "x^2+1", "x_i^2", "\\frac{a+b}{c-d}", "\\sqrt[3]{x}", "\\sum_{i=1}^n i^2", "\\prod_{k} a_k", "\\int_0^1 f(x)\\,dx",
    "\\oint_C F", "\\left(a+b\\right)^2", "\\left|x\\right|", "\\alpha\\le\\beta\\ne\\Gamma", "\\sin x+\\cos y", "\\hat{x}+\\bar{y}+\\vec{v}",
    "\\begin{pmatrix}a&b\\\\c&d\\end{pmatrix}", "\\lim_{x\\to 0}\\frac{\\sin x}{x}", "\\text{if } x>0", "\\overline{ab}", "\\underbrace{a+b}_{n}",
    "\\overbrace{x+y}^{k}", "f'(x)", "\\mathbf{v}\\cdot\\mathbf{w}", "12.5\\times 10^{-3}", "\\infty", "\\xrightarrow{f}", "\\overrightarrow{AB}",
    "\\longdiv{144}", "\\overset{12}{\\longdiv{144}}",
  ];
  it("reads back everything it writes, and writes that again unchanged", () => {
    for (const l of LATEX) {
      const bytes = writeMtef(mathmlToMtefModel(math(l)));
      const objs = parseMtef(bytes);
      expect(objs, l).not.toBeNull();
      const ml = mtefModelToMathml(objs!);
      expect(ml, l).not.toBeNull();
      expect(Array.from(writeMtef(mathmlToMtefModel(parse(ml!)))), l).toEqual(Array.from(bytes));
    }
  });
});

describe("long division", () => {
  it("writes and reads the long division template, with its quotient", async () => {
    const { mathmlToLatex } = await import("../../core/feature/mathml-latex");
    expect(records("\\longdiv{144}").slice(0, 5)).toEqual([0x0a, 0x01, 0x03, 0x28, 0x00]); // LDIV, no quotient
    const withQ = writeMtef(mathmlToMtefModel(math("\\overset{12}{\\longdiv{144}}")));
    expect(Array.from(withQ.subarray(5, 10))).toEqual([0x0a, 0x01, 0x03, 0x28, 0x01]);
    const ml = mtefModelToMathml(parseMtef(withQ)!)!;
    expect(ml).toContain('<mover><menclose notation="longdiv"><mn>144</mn></menclose><mn>12</mn></mover>');
    expect(mathmlToLatex(parse(ml))).toBe("\\overset{12}{\\longdiv{144}}");
  });
});

describe("equation object", () => {
  it("wraps the MTEF in the 28-byte Equation Native header", () => {
    const native = mathmlToEquationNative(math("x"));
    const dv = new DataView(native.buffer);
    expect(dv.getUint16(0, true)).toBe(28);
    expect(dv.getUint32(2, true)).toBe(0x00020000);
    expect(dv.getUint32(8, true)).toBe(native.length - 28);
    expect(native[28]).toBe(3); // MTEF v3
    expect(mtefToMathml(native)).toContain("<mi>x</mi>");
    expect(mtefBytes(equationNative(Uint8Array.from([3, 1, 1, 3, 0, 0x0a, 0x00])))?.[0]).toBe(3);
  });
  it("builds an Equation.3 storage, or swaps the stream of an existing one keeping the rest", () => {
    const native = mathmlToEquationNative(math("y"));
    const st = equationStorage(7, native);
    expect(st.name).toBe("_7");
    expect(Array.from(st.clsid!)).toEqual(Array.from(EQUATION3_CLSID));
    const names = st.children.map((c) => c.name);
    expect(names).toEqual(["\x01Ole", "\x01CompObj", "\x03ObjInfo", "Equation Native"]);
    const comp = st.children[1] as { data: Uint8Array };
    expect(new TextDecoder("latin1").decode(comp.data)).toContain("Equation.3");
    const other = { name: "\x01Ole10Native", data: Uint8Array.of(9) };
    const kept = equationStorage(7, native, { name: "_7", clsid: EQUATION3_CLSID, children: [other, { name: "Equation Native", data: Uint8Array.of(1) }] });
    expect(kept.children[0]).toBe(other);
    expect((kept.children[1] as { data: Uint8Array }).data).toBe(native);
  });
});
