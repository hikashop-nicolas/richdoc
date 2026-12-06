import { describe, expect, it } from "vitest";
import { docToHtml } from "./read";
import { htmlToDoc } from "./write";
import { parseFrame } from "./frames";

const s16 = (op: number, v: number) => [op & 0xff, op >> 8, v & 0xff, (v >> 8) & 0xff];
// Page-relative down, margin-relative across, 96 px x 48 px in, 192 px wide, text around.
const FRAME = Uint8Array.from([0x1b, 0x26, 0x50, ...s16(0x8418, 1441), ...s16(0x8419, 721), ...s16(0x841a, 2880), 0x23, 0x24, 2]);
const fr = btoa(String.fromCharCode(...FRAME));
const doc = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, "text/html").body;
const framesOf = (html: string) => [...html.matchAll(/data-doc-frame="([^"]+)"/g)].map((m) => parseFrame(Uint8Array.from(atob(m[1]!), (c) => c.charCodeAt(0))));

describe("doc frames", () => {
  it("reads paragraphs in a fixed-width frame as one box shape", () => {
    const html = docToHtml(htmlToDoc(`<p>before</p><p data-doc-frame="${fr}">one</p><p data-doc-frame="${fr}">two</p><p>after</p>`));
    const shape = doc(html).querySelector(".docx-shape[data-doc-frame]")!;
    expect(shape).toBeTruthy();
    expect(shape.getAttribute("data-shape-wrap")).toBe("square");
    expect(shape.querySelector<HTMLElement>(".docx-shape-box")!.style.width).toBe("192px");
    expect(Array.from(shape.querySelectorAll(".docx-tb-p")).map((p) => p.textContent)).toEqual(["one", "two"]);
    expect(html.match(/data-doc-frame=/g)!.length).toBe(1);
  });

  it("writes an untouched frame back as stored, on each paragraph", () => {
    const once = docToHtml(htmlToDoc(`<p data-doc-frame="${fr}">one</p><p data-doc-frame="${fr}">two</p><p>after</p>`));
    const twice = docToHtml(htmlToDoc(once));
    expect(doc(twice).querySelector(".docx-shape")!.getAttribute("data-doc-frame")).toBe(fr);
    expect(doc(twice).querySelectorAll(".docx-tb-p").length).toBe(2);
  });

  it("writes a moved and sized frame at its new place and size", () => {
    const body = doc(docToHtml(htmlToDoc(`<p data-doc-frame="${fr}">one</p><p>after</p>`)));
    const shape = body.querySelector<HTMLElement>(".docx-shape")!;
    shape.setAttribute("data-shape-wrap", "front");
    shape.setAttribute("data-shape-relh", "page");
    shape.setAttribute("data-shape-relv", "page");
    shape.setAttribute("data-shape-x", "200");
    shape.setAttribute("data-shape-y", "300");
    shape.setAttribute("data-shape-dirty", "pos look wrap");
    const box = shape.querySelector<HTMLElement>(".docx-shape-box")!;
    box.style.width = "100px";
    box.style.height = "50px";
    const f = framesOf(docToHtml(htmlToDoc(body.innerHTML)))[0]!;
    expect(f).toMatchObject({ pcHorz: 2, pcVert: 1, dxa: 3001, dya: 4501, w: 1500, h: 750, minH: false, wr: 3 });
  });

  it("keeps text typed beside a frame, in its anchor paragraph", () => {
    const body = doc(docToHtml(htmlToDoc(`<p data-doc-frame="${fr}">one</p><p>after</p>`)));
    body.querySelector(".docx-shape")!.parentElement!.append("beside");
    const html = docToHtml(htmlToDoc(body.innerHTML));
    expect(html).toContain("beside");
    expect(doc(html).querySelector(".docx-shape")!.textContent).toBe("one");
  });

  it("leaves an auto-width frame as framed paragraphs", () => {
    const auto = btoa(String.fromCharCode(0x1b, 0x26, 0x20, ...s16(0x8418, 21), ...s16(0x8419, 11)));
    const html = docToHtml(htmlToDoc(`<p data-doc-frame="${auto}">framed</p><p>after</p>`));
    expect(html).toContain(`<p data-doc-frame="${auto}">framed</p>`);
  });
});
