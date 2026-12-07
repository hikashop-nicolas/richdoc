import { describe, expect, it } from "vitest";
import { ADJ_PROP, ADJ_RULES, docAdjust, msoAdjust } from "./shape-adjust";
import { SPT, readShape, docShapeSvg } from "./shapes";
import { splitRaw } from "./shape-html";
import { docToParts } from "./read";
import { htmlToDoc } from "./write";
import { docShapeHooks } from "./shape-hooks";

const props = (vals: Record<number, number>) => new Map(Object.entries(vals).map(([i, v]) => [ADJ_PROP + Number(i), v >>> 0]));

describe("doc shape adjust values", () => {
  it("reads a rounded rectangle's corner, a share of the shorter side in both", () => {
    expect(docAdjust(2, props({ 0: 5400 }), 200, 100)).toEqual({ adj: "val 25000" });
    expect(docAdjust(2, new Map(), 200, 100)).toEqual({ adj: "val 16667" }); // the type's default
  });

  it("reads an arrow's head against its width and its shaft against its height", () => {
    // Head from 16200 of 21600 across a 200 x 100 box: 50 px long, half the shorter side.
    expect(docAdjust(13, new Map(), 200, 100)).toEqual({ adj1: "val 50000", adj2: "val 50000" });
    expect(docAdjust(13, props({ 0: 10800, 1: 8100 }), 200, 100)).toEqual({ adj1: "val 25000", adj2: "val 100000" });
  });

  it("reads a callout's tail tip, signed, from the centre", () => {
    expect(docAdjust(61, props({ 0: -5400, 1: 10800 }), 100, 100)).toEqual({ adj1: "val -75000", adj2: "val 0" });
  });

  it("gives back the stored values of a shape whose guides are unchanged", () => {
    for (const [spt, rule] of Object.entries(ADJ_RULES)) {
      const p = props(Object.fromEntries(rule.def.map((d, i) => [i, d + 700])));
      for (const [w, h] of [[120, 80], [60, 150]] as const) {
        const adj = docAdjust(Number(spt), p, w, h)!;
        const out = msoAdjust(Number(spt), SPT[Number(spt)]!, adj, p, w, h);
        expect(out.length, `spt ${spt}`).toBe(Object.keys(rule.terms).length);
        for (const [id, v] of out) expect(v, `spt ${spt}`).toBe(p.get(id));
        // Unset values stay unset.
        expect(msoAdjust(Number(spt), SPT[Number(spt)]!, docAdjust(Number(spt), new Map(), w, h), new Map(), w, h).every(([, v]) => v === undefined), `spt ${spt}`).toBe(true);
      }
    }
  });

  it("turns moved guides back into the type's own values", () => {
    for (const [spt, rule] of Object.entries(ADJ_RULES)) {
      const want = rule.def.map((d) => d + 900);
      const adj = docAdjust(Number(spt), props(Object.fromEntries(want.map((v, i) => [i, v]))), 150, 90)!;
      for (const [id, v] of msoAdjust(Number(spt), SPT[Number(spt)]!, adj, new Map(), 150, 90)) expect(Math.abs(((v ?? 0) | 0) - want[id - ADJ_PROP]!), `spt ${spt}`).toBeLessThanOrEqual(2);
    }
  });
});

describe("doc shape adjust handles", () => {
  const shape = (prst: string, adj?: Record<string, string>, w = 200) =>
    `<p>A.<span class="docx-shape" contenteditable="false" data-shape-new="1" data-shape-prst="${prst}"${adj ? ` data-shape-adj="${JSON.stringify(adj).replace(/"/g, "&quot;")}"` : ""} data-shape-wrap="front" data-shape-relh="margin" data-shape-relv="para" data-shape-x="10" data-shape-y="10" data-shape-z="1"><span class="docx-shape-box" data-geom style="width:${w}px;height:100px;border:1px solid #000000"></span></span></p>`;
  const roundTrip = (html: string) => {
    const d = document.createElement("div");
    d.innerHTML = docToParts(htmlToDoc(html)).body;
    return d.querySelector<HTMLElement>(".docx-shape")!;
  };
  const adjProps = (s: HTMLElement) => {
    const r = readShape(splitRaw(Uint8Array.from(atob(s.getAttribute("data-doc-shape")!), (c) => c.charCodeAt(0)))!.c)!;
    return [0, 1].map((i) => r.props.get(ADJ_PROP + i));
  };

  it("stores edited guides as adjust values and reads them back as the same guides", () => {
    const s = roundTrip(shape("rightArrow", { adj1: "val 30000", adj2: "val 80000" }));
    expect(adjProps(s)).toEqual([21600 - 8640, 7560]); // head base 80 px from the right of 200, shaft 30 of 100 tall
    expect(JSON.parse(s.getAttribute("data-shape-adj")!)).toEqual({ adj1: "val 30000", adj2: "val 80000" });
  });

  it("stores a new shape's guides, so Word draws the outline the editor showed", () => {
    // DrawingML's head is half the shorter side; Word's own default would be a quarter of the width.
    expect(adjProps(roundTrip(shape("rightArrow", undefined, 100)))).toEqual([10800, undefined]);
    // On a 2:1 box both agree, so nothing is stored.
    expect(adjProps(roundTrip(shape("rightArrow")))).toEqual([undefined, undefined]);
  });

  it("draws a read shape from its adjust values and gives it handles", () => {
    const s = roundTrip(shape("rightArrow", { adj1: "val 30000", adj2: "val 80000" }));
    expect(s.querySelector("svg.rdoc-shape-geom path")!.getAttribute("d")).toContain("L120,35");
    const hs = docShapeHooks.handles!(s)!.points;
    expect(hs).toEqual([{ x: 0, y: 35 }, { x: 120, y: 0 }]);
    docShapeHooks.moveHandle!(s, 1, 150, 0);
    expect(JSON.parse(s.getAttribute("data-shape-adj")!).adj2).toBe("val 50000");
  });

  it("gives no handles to a type whose adjust values a .doc cannot store", () => {
    expect(docShapeHooks.handles!(roundTrip(shape("star5")))).toBeUndefined();
  });

  it("stores a trapezoid flipped, as Word's is DrawingML's upside down, and reads it back upright", () => {
    const s = roundTrip(shape("trapezoid"));
    const raw = Uint8Array.from(atob(s.getAttribute("data-doc-shape")!), (c) => c.charCodeAt(0));
    const c = splitRaw(raw)!.c, dv = new DataView(c.buffer, c.byteOffset, c.byteLength);
    expect(dv.getUint32(8 + 8 + 4, true) & 0x80).toBe(0x80); // the FSP's fFlipV
    expect(s.getAttribute("data-shape-flip")).toBeNull();
  });

  it("reads a ring's width from both sides of a wide box, as Word stretches it", () => {
    expect(docAdjust(23, new Map(), 200, 80)).toEqual({ adj: "val 43750" });
  });

  it("draws a grouped or carried shape with its adjust values", () => {
    const s = roundTrip(shape("rightArrow", { adj1: "val 30000", adj2: "val 80000" }));
    const raw = Uint8Array.from(atob(s.getAttribute("data-doc-shape")!), (c) => c.charCodeAt(0));
    expect(docShapeSvg(raw)).toContain("L120,35");
  });
});
