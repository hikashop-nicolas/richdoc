import temml from "temml";
import { describe, expect, it } from "vitest";
import { parseMetafile } from "../docx/metafile";
import { equationPreview } from "./eq-preview";
import { mathmlToMtefModel } from "./mtef-write";

const preview = (latex: string) => {
  const html = temml.renderToString(latex, { xml: true, throwOnError: false });
  return equationPreview(mathmlToMtefModel(new DOMParser().parseFromString(html, "text/html").querySelector("math")!));
};
const texts = (emf: Uint8Array) => parseMetafile(emf)!.items.flatMap((i) => (i.k === "text" ? [i.t.text] : []));
const paths = (emf: Uint8Array) => parseMetafile(emf)!.items.filter((i) => i.k === "path").length;

describe("equation preview", () => {
  it("draws the characters as Unicode text in an EMF sized in twips", () => {
    const p = preview("\\alpha+x^2");
    expect(String.fromCharCode(...p.emf.subarray(40, 44))).toBe(" EMF");
    expect(texts(p.emf)).toEqual(["α", "+", "x", "2"]);
    expect(p.wTw).toBeGreaterThan(300);
    expect(p.hTw).toBeGreaterThan(200);
    const pic = parseMetafile(p.emf)!;
    expect(Math.round(pic.width)).toBeGreaterThan(0);
  });
  it("draws rules and fences as lines", () => {
    expect(paths(preview("\\frac{a}{b}").emf)).toBe(1);
    expect(paths(preview("\\sqrt{x}").emf)).toBe(1);
    expect(paths(preview("\\left(x\\right)").emf)).toBe(2);
    expect(paths(preview("x").emf)).toBe(0);
  });
  it("stacks a fraction: taller than a line, the numerator above the denominator", () => {
    const line = preview("a"), frac = preview("\\frac{a}{b}");
    expect(frac.hTw).toBeGreaterThan(line.hTw * 1.6);
    const items = parseMetafile(frac.emf)!.items.filter((i) => i.k === "text");
    const y = (s: string) => items.find((i) => i.k === "text" && i.t.text === s)!;
    expect(y("a").k === "text" && y("b").k === "text" && y("a").t.origin[1] < y("b").t.origin[1]).toBe(true);
  });
  it("sizes text with Times New Roman's advance widths", () => {
    // 12pt: "m" is 0.778 em, "i" 0.278 em (italic "m" 0.722, "i" 0.278); plus the 0.06 em padding each side
    expect(preview("\\text{m}").wTw - preview("\\text{i}").wTw).toBeCloseTo((0.778 - 0.278) * 240, -1);
    expect(preview("m").wTw - preview("i").wTw).toBeCloseTo((0.722 - 0.278) * 240, -1);
  });
  it("draws a long division sign over its dividend, the quotient above it", () => {
    const plain = preview("\\longdiv{144}"), withQ = preview("\\overset{12}{\\longdiv{144}}");
    expect(texts(plain.emf)).toEqual(["1", "4", "4"]);
    expect(paths(plain.emf)).toBe(2);
    expect(texts(withQ.emf)).toEqual(["1", "4", "4", "1", "2"]);
    expect(withQ.hTw).toBeGreaterThan(plain.hTw * 1.6);
  });
});
