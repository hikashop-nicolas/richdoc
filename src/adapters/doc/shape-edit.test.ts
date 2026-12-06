import { gunzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { docToParts } from "./read";
import { htmlToDoc } from "./write";
import { DRAWN_SHAPES_DOC_GZ_B64 } from "./objects.fixture";
import { TEXTBOX_DOC_GZ_B64 } from "./textbox.fixture";
import { readShape } from "./shapes";
import { splitRaw } from "./shape-html";

const gunzip = (b64: string) => gunzipSync(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
const bytes = gunzip(DRAWN_SHAPES_DOC_GZ_B64);

/** Reads a .doc, lets the test edit its body's DOM, saves it and reads it back. */
function edit(src: Uint8Array, change: (doc: HTMLElement) => void): { before: HTMLElement; after: HTMLElement } {
  const p = docToParts(src);
  const before = document.createElement("div");
  before.innerHTML = p.body;
  const doc = before.cloneNode(true) as HTMLElement;
  change(doc);
  const out = htmlToDoc(doc.innerHTML, p.page, p.notes, [], { header: p.header, footer: p.footer, ...(p.hfExtra ?? {}) }, { source: src });
  const after = document.createElement("div");
  after.innerHTML = docToParts(out).body;
  return { before, after };
}
const shapesOf = (d: HTMLElement) => [...d.querySelectorAll<HTMLElement>(".docx-shape")];
const boxOf = (s: HTMLElement) => s.querySelector<HTMLElement>(":scope > .docx-shape-box")!;
const rawOf = (s: HTMLElement) => Uint8Array.from(atob(s.getAttribute("data-doc-shape")!), (c) => c.charCodeAt(0));
const sptOf = (s: HTMLElement) => readShape(splitRaw(rawOf(s))!.c)!.spt;
const noIds = (b: Uint8Array) => { const c = b.slice(); c.fill(0, 0, 4); c.fill(0, 42, 46); return Array.from(c).join(); };

describe("doc shape editing", () => {
  it("writes a new fill, outline and size, leaving the other shape byte for byte", () => {
    const { before, after } = edit(bytes, (d) => {
      const [rect] = shapesOf(d);
      const box = boxOf(rect!);
      box.style.backgroundColor = "#00ff00";
      box.style.border = "3px solid #123456";
      box.style.width = "200px";
      rect!.setAttribute("data-shape-dirty", "look");
    });
    const [rect, line] = shapesOf(after);
    const st = boxOf(rect!).style;
    expect([st.width, st.height, st.backgroundColor, st.borderTopWidth]).toEqual(["200px", "75.53px", "rgb(0, 255, 0)", "3px"]);
    expect(st.borderTopColor).toBe("rgb(18, 52, 86)");
    expect(rect!.getAttribute("data-shape-wrap")).toBe("topbottom");
    expect(noIds(rawOf(line!))).toBe(noIds(rawOf(shapesOf(before)[1]!)));
  });

  it("writes a shape moved in front of the text at a page offset", () => {
    const { after } = edit(bytes, (d) => {
      const rect = shapesOf(d)[0]!;
      Object.entries({ "data-shape-wrap": "front", "data-shape-relh": "page", "data-shape-relv": "page", "data-shape-x": "100", "data-shape-y": "200", "data-shape-dirty": "pos wrap" }).forEach(([k, v]) => rect.setAttribute(k, v));
    });
    const rect = shapesOf(after)[0]!;
    expect(["wrap", "relh", "relv", "x", "y"].map((k) => rect.getAttribute(`data-shape-${k}`))).toEqual(["front", "page", "page", "100", "200"]);
  });

  it("writes a wrapped shape aligned right across the column", () => {
    const { after } = edit(bytes, (d) => {
      const rect = shapesOf(d)[0]!;
      rect.setAttribute("data-shape-wrap", "square");
      rect.setAttribute("data-shape-align", "right");
      rect.setAttribute("data-shape-dirty", "wrap");
    });
    const rect = shapesOf(after)[0]!;
    expect([rect.getAttribute("data-shape-wrap"), rect.getAttribute("data-shape-align")]).toEqual(["square", "right"]);
  });

  it("keeps a turned shape's size, storing its anchor turned a quarter", () => {
    const { after } = edit(bytes, (d) => {
      const rect = shapesOf(d)[0]!;
      boxOf(rect).style.transform = "rotate(90deg)";
      rect.setAttribute("data-shape-dirty", "look");
    });
    const rect = shapesOf(after)[0]!;
    const st = boxOf(rect).style;
    expect([st.width, st.height, st.transform]).toEqual(["113.33px", "75.53px", "rotate(90deg)"]);
    const f = splitRaw(rawOf(rect))!.fspa;
    expect(f.getInt32(12, true) - f.getInt32(4, true)).toBe(1133); // the anchor is as wide as the shape is tall
  });

  it("changes a shape's type", () => {
    const { after } = edit(bytes, (d) => {
      const rect = shapesOf(d)[0]!;
      rect.setAttribute("data-shape-prst", "ellipse");
      rect.setAttribute("data-shape-dirty", "look");
    });
    const rect = shapesOf(after)[0]!;
    expect(rect.getAttribute("data-shape-prst")).toBe("ellipse");
    expect(sptOf(rect)).toBe(3);
  });

  it("follows a new drawing order, the line now under the rectangle", () => {
    const { before, after } = edit(bytes, (d) => {
      const [rect, line] = shapesOf(d);
      rect!.setAttribute("data-shape-z", "5");
      line!.setAttribute("data-shape-z", "1");
      rect!.setAttribute("data-shape-dirty", "z");
    });
    expect(shapesOf(before).map((s) => s.getAttribute("data-shape-z"))).toEqual(["1", "2"]);
    expect(shapesOf(after).map((s) => s.getAttribute("data-shape-z"))).toEqual(["2", "1"]);
  });

  it("drops a deleted shape from the drawing", () => {
    const { after } = edit(bytes, (d) => shapesOf(d)[0]!.remove());
    expect(shapesOf(after).map((s) => s.getAttribute("data-shape-prst"))).toEqual(["line"]);
    expect(after.textContent).toContain("Rectangle here.");
  });

  it("writes the edited text of a text box", () => {
    const { after } = edit(gunzip(TEXTBOX_DOC_GZ_B64), (d) => {
      const s = shapesOf(d).find((x) => x.querySelector(".docx-shape-body"))!;
      s.querySelector(".docx-tb-p")!.textContent = "Edited box text";
      boxOf(s).style.backgroundColor = "#ffff00";
      s.setAttribute("data-shape-dirty", "text look");
    });
    const s = shapesOf(after).find((x) => boxOf(x).style.backgroundColor === "rgb(255, 255, 0)")!;
    expect(s.querySelector(".docx-shape-body")!.textContent).toContain("Edited box text");
  });
});

describe("doc shape insertion", () => {
  const plain = () => {
    const before = document.createElement("div");
    before.innerHTML = "<p>Start.</p>";
    return before;
  };
  const write = (html: string) => {
    const after = document.createElement("div");
    after.innerHTML = docToParts(htmlToDoc(html)).body;
    return after;
  };

  it("writes a new text box with its text, wrapped right", () => {
    const d = plain();
    d.innerHTML = '<p>Before box.<span class="docx-shape" contenteditable="false" data-shape-new="1" data-shape-wrap="square" data-shape-align="right" data-shape-z="1"><span class="docx-shape-box" style="width:150px;height:60px;background-color:#ffffff;border:1px solid #000000"><span class="docx-shape-body" contenteditable="true" style="padding:4.8px 9.6px 4.8px 9.6px"><span class="docx-tb-p">New box text</span></span></span></span></p><p>After.</p>';
    const after = write(d.innerHTML);
    const [s] = shapesOf(after);
    expect(s).toBeTruthy();
    expect(s!.querySelector(".docx-shape-body")!.textContent).toBe("New box text");
    expect([s!.getAttribute("data-shape-wrap"), s!.getAttribute("data-shape-align")]).toEqual(["square", "right"]);
    expect([boxOf(s!).style.width, boxOf(s!).style.height]).toEqual(["150px", "60px"]);
    expect(after.textContent).toContain("Before box.");
  });

  it("writes a new shape placed in front of the text", () => {
    const d = plain();
    d.innerHTML = '<p>Anchor.<span class="docx-shape" contenteditable="false" data-shape-new="1" data-shape-prst="ellipse" data-shape-wrap="front" data-shape-relh="margin" data-shape-relv="para" data-shape-x="40" data-shape-y="10" data-shape-z="1" style="left:40px;top:10px"><span class="docx-shape-box" data-geom style="width:90px;height:50px;background-color:#4472c4;border:1px solid #2f528f"><svg class="rdoc-shape-geom"></svg></span></span></p>';
    const [s] = shapesOf(write(d.innerHTML));
    expect(s).toBeTruthy();
    expect(sptOf(s!)).toBe(3);
    expect(["prst", "wrap", "relh", "relv", "x", "y"].map((k) => s!.getAttribute(`data-shape-${k}`))).toEqual(["ellipse", "front", "margin", "para", "40", "10"]);
    expect(boxOf(s!).style.borderRadius).toBe("50%");
  });
});

describe("doc header shapes", () => {
  it("writes a new shape in the header and reads it back as an editable shape", () => {
    const shape = '<span class="docx-shape" contenteditable="false" data-shape-new="rect" data-shape-prst="rect" data-shape-wrap="square" data-shape-align="left" data-shape-z="1"><span class="docx-shape-box" style="width:60px;height:30px;background-color:#ff0000;border:1px solid #000000"></span></span>';
    const p = docToParts(htmlToDoc("<p>Body.</p>", undefined, undefined, [], { header: `<p>Head.${shape}</p>`, footer: "" }));
    const d = document.createElement("div");
    d.innerHTML = p.header!;
    const [s] = shapesOf(d);
    expect(s).toBeTruthy();
    expect([boxOf(s!).style.width, boxOf(s!).style.backgroundColor]).toEqual(["60px", "rgb(255, 0, 0)"]);
    expect(d.textContent).toContain("Head.");
  });
});

describe("doc shape hooks", () => {
  it("stores a new gallery arrow as a connector with its arrowhead, and saves it", async () => {
    const { docShapeHooks } = await import("./shape-hooks");
    const s = docShapeHooks.create!("arrowLine")!;
    expect([s.getAttribute("data-shape-prst"), s.getAttribute("data-shape-tail")]).toEqual(["straightConnector1", "triangle med med"]);
    s.setAttribute("data-shape-wrap", "front");
    s.setAttribute("data-shape-x", "10");
    s.setAttribute("data-shape-y", "10");
    const after = document.createElement("div");
    after.innerHTML = docToParts(htmlToDoc(`<p>Arrow.${s.outerHTML}</p>`)).body;
    const [back] = shapesOf(after);
    expect(back).toBeTruthy();
    expect(sptOf(back!)).toBe(32);
    expect(back!.getAttribute("data-shape-tail")).toBe("triangle med med");
  });

  it("turns a read rectangle into a star drawn from its outline, keeping its size and fill", async () => {
    const { docShapeHooks } = await import("./shape-hooks");
    const d = document.createElement("div");
    d.innerHTML = docToParts(bytes).body;
    const rect = shapesOf(d)[0]!;
    docShapeHooks.retype!(rect, "star5");
    const box = boxOf(rect);
    expect(rect.getAttribute("data-shape-prst")).toBe("star5");
    expect(box.hasAttribute("data-geom")).toBe(true);
    expect(box.querySelector("svg.rdoc-shape-geom path")?.getAttribute("fill")).toBe("rgb(255, 0, 0)");
    expect(box.style.width).toBe("113.33px");
    docShapeHooks.retype!(rect, "ellipse");
    expect([box.hasAttribute("data-geom"), box.style.borderRadius, !!box.querySelector("svg")]).toEqual([false, "50%", false]);
  });

  it("offers only the gallery shapes a .doc can store", async () => {
    const { docShapeHooks } = await import("./shape-hooks");
    const ids = docShapeHooks.gallery!().flatMap((g) => g.items.map((i) => i.id));
    expect(ids).toContain("arrowLine");
    expect(ids).toContain("star5");
    expect(ids.length).toBeGreaterThan(100);
  });
});

describe("doc shape client records", () => {
  // The container's record types after the FSP and property tables.
  const recTypes = (s: HTMLElement) => {
    const { c } = splitRaw(rawOf(s))!;
    const dv = new DataView(c.buffer, c.byteOffset, c.byteLength);
    const out: number[] = [];
    for (let q = 8; q + 8 <= c.length; q += 8 + dv.getUint32(q + 4, true)) out.push(dv.getUint16(q + 2, true));
    return out;
  };

  it("keeps the source's set of client records on an edited text box (LibreOffice then reads it as the same kind of box)", async () => {
    const { readFileSync } = await import("node:fs");
    const src = new Uint8Array(readFileSync("test-corpus/shapes.doc"));
    const box = (d: HTMLElement) => shapesOf(d).find((s) => s.querySelector(".docx-shape-body"))!;
    const { before, after } = edit(src, (d) => box(d).setAttribute("data-shape-dirty", "look"));
    expect(recTypes(box(before))).not.toContain(0xf00d);
    expect(recTypes(box(after))).toEqual(recTypes(box(before)));
  });

  it("gives a new text box an anchor and a text box record, as Word writes them", () => {
    const html = '<p>A.<span class="docx-shape" data-shape-new="textbox" data-shape-wrap="square" data-shape-align="left"><span class="docx-shape-box" style="width:100px;height:40px"><span class="docx-shape-body"><span class="docx-tb-p">T</span></span></span></span></p>';
    const d = document.createElement("div");
    d.innerHTML = docToParts(htmlToDoc(html)).body;
    expect(recTypes(shapesOf(d)[0]!)).toEqual(expect.arrayContaining([0xf010, 0xf00d]));
  });
});

describe("doc shape text", () => {
  it("gives a read shape without text an empty body that saves no text box while it stays empty", () => {
    const { before, after } = edit(bytes, () => {});
    const rect = shapesOf(before)[0]!;
    expect(rect.querySelector(".docx-shape-body")?.textContent).toBe("");
    expect(noIds(rawOf(shapesOf(after)[0]!))).toBe(noIds(rawOf(rect)));
    expect(shapesOf(before)[1]!.querySelector(".docx-shape-body")).toBeNull(); // a line takes no text
  });

  it("writes text typed into a shape that had none, keeping its type", () => {
    const { after } = edit(bytes, (d) => {
      const rect = shapesOf(d)[0]!;
      rect.querySelector(".docx-tb-p")!.textContent = "Typed in";
      rect.setAttribute("data-shape-dirty", "text");
    });
    const rect = shapesOf(after)[0]!;
    expect(rect.getAttribute("data-shape-prst")).toBe("rect");
    expect(rect.querySelector(".docx-shape-body")!.textContent).toBe("Typed in");
    expect(after.textContent).toContain("Rectangle here.");
  });
});

describe("doc text box and shape", () => {
  it("turns a shape into a text box and a text box into a shape, and saves each", async () => {
    const { docShapeHooks } = await import("./shape-hooks");
    const { after } = edit(bytes, (d) => {
      const [rect, line] = shapesOf(d);
      docShapeHooks.retype!(rect!, "textbox");
      rect!.querySelector(".docx-tb-p")!.textContent = "Now a box";
      rect!.setAttribute("data-shape-dirty", "look text");
      docShapeHooks.retype!(line!, "textbox"); // a line made a text box gets a body
      line!.querySelector(".docx-tb-p")!.textContent = "Was a line";
      line!.setAttribute("data-shape-dirty", "look text");
    });
    const [box, box2] = shapesOf(after);
    expect([sptOf(box!), box!.hasAttribute("data-shape-prst"), box!.querySelector(".docx-shape-body")!.textContent]).toEqual([202, false, "Now a box"]);
    expect([sptOf(box2!), box2!.querySelector(".docx-shape-body")!.textContent]).toEqual([202, "Was a line"]);
    expect(boxOf(box!).style.backgroundColor).toBe("rgb(255, 0, 0)");

    const { after: back } = edit(gunzip(TEXTBOX_DOC_GZ_B64), (d) => {
      const s = shapesOf(d).find((x) => x.querySelector(".docx-shape-body"))!;
      docShapeHooks.retype!(s, "ellipse");
      s.setAttribute("data-shape-dirty", "look");
    });
    const e = shapesOf(back).find((x) => x.getAttribute("data-shape-prst") === "ellipse")!;
    expect(sptOf(e)).toBe(3);
    expect(e.querySelector(".docx-shape-body")!.textContent!.length).toBeGreaterThan(0);
  });
});

describe("doc groups", () => {
  it("moves and sizes a group by its anchor, its members as stored", async () => {
    const { GROUP_SHAPES_DOC_GZ_B64 } = await import("./objects.fixture");
    const src = gunzip(GROUP_SHAPES_DOC_GZ_B64);
    const groupOf = (d: HTMLElement) => d.querySelector<HTMLElement>(".docx-shape[data-doc-art]")!;
    const { before, after } = edit(src, (d) => {
      const g = groupOf(d);
      boxOf(g).style.width = "300px";
      boxOf(g).style.height = "100px";
      Object.entries({ "data-shape-wrap": "front", "data-shape-relh": "page", "data-shape-relv": "page", "data-shape-x": "120", "data-shape-y": "240", "data-shape-dirty": "look pos wrap" }).forEach(([k, v]) => g.setAttribute(k, v));
    });
    const g0 = groupOf(before), g1 = groupOf(after);
    expect(rawOf(g1).subarray(26 + 8).length).toBe(rawOf(g0).subarray(26 + 8).length);
    expect([boxOf(g1).style.width, boxOf(g1).style.height]).toEqual(["300px", "100px"]);
    expect(["wrap", "relh", "x", "y"].map((k) => g1.getAttribute(`data-shape-${k}`))).toEqual(["front", "page", "120", "240"]);
    expect(g1.querySelector(".rdoc-shape-art svg")).not.toBeNull();
  });

  it("drops a deleted group", async () => {
    const { GROUP_SHAPES_DOC_GZ_B64 } = await import("./objects.fixture");
    const { after } = edit(gunzip(GROUP_SHAPES_DOC_GZ_B64), (d) => d.querySelector(".docx-shape[data-doc-art]")!.remove());
    expect(after.querySelector("[data-doc-art]")).toBeNull();
    expect(after.textContent).toContain("Group here.");
  });
});
