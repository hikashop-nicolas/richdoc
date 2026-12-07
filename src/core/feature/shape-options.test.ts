import { beforeAll, describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createDocxAdapter, createDocxEditor } from "../../adapters/docx/index";
import { createOdtEditor } from "../../adapters/odt/index";
import { createDocAdapter, createDocEditor, htmlToDoc } from "../../adapters/doc/index";
import type { RichDoc } from "../types";

beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  const zero = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zero;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const DOCX = zipSync({
  "[Content_Types].xml": strToU8('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>Body text</w:t></w:r></w:p></w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
});
const ODT_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"';
const ODT = zipSync({
  mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${ODT_NS}><office:body><office:text><text:p>Body text</text:p></office:text></office:body></office:document-content>`),
});

function mount(open: (h: HTMLElement) => { getBytes(): Promise<Uint8Array>; destroy(): void }) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = open(host);
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  const p = doc.querySelector("p")!;
  const r = document.createRange();
  r.setStart(p.firstChild!, 4);
  r.collapse(true);
  getSelection()!.removeAllRanges();
  getSelection()!.addRange(r);
  document.dispatchEvent(new Event("selectionchange"));
  Array.from(host.querySelectorAll<HTMLButtonElement>(".docxedit-insert-menu button")).find((b) => b.getAttribute("aria-label") === "Text box")!.click();
  const shape = doc.querySelector<HTMLElement>(".docx-shape")!;
  shape.dispatchEvent(new MouseEvent("mousedown", { bubbles: true }));
  const bar = host.querySelector<HTMLElement>(".docxedit-shapebar:not(.rdoc-linkbar)")!;
  const optsBtn = Array.from(bar.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === "Shape options")!;
  return { host, ed, doc, shape, optsBtn, done: () => { ed.destroy(); host.remove(); } };
}

describe("shape options", () => {
  it("docx: rotation, dashes, transparency and text options are saved", { timeout: 30000 }, async () => {
    const m = mount((h) => createDocxEditor(h, DOCX));
    expect(m.optsBtn.hidden).toBe(false);
    m.optsBtn.click();
    const panel = m.host.querySelector<HTMLElement>(".rdoc-shape-opts")!;
    const field = (label: string) => Array.from(panel.querySelectorAll("label")).find((l) => l.querySelector(".rdoc-pop-label")!.textContent === label)!.querySelector<HTMLInputElement & HTMLSelectElement>("input, select")!;
    const set = (label: string, v: string, ev = "change") => { const f = field(label); f.value = v; f.dispatchEvent(new Event(ev)); };
    set("Rotation", "30");
    set("Outline style", "dashed");
    set("Fill transparency", "50", "input");
    set("Text margin left and right", "0.5");
    Array.from(panel.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === "Align middle")!.click();
    const xml = strFromU8(unzipSync(await m.ed.getBytes())["word/document.xml"]!);
    expect(xml).toMatch(/<a:xfrm[^>]*rot="1800000"/);
    expect(xml).toContain('<a:prstDash val="dash"/>');
    expect(xml).toMatch(/<a:alpha val="50000"\/>/);
    expect(xml).toMatch(/<wps:bodyPr[^>]*lIns="180000"[^>]*rIns="180000"/);
    expect(xml).toMatch(/<wps:bodyPr[^>]*anchor="ctr"/);
    const back = new DOMParser().parseFromString((createDocxAdapter(await m.ed.getBytes()).read() as RichDoc).body, "text/html");
    const box = back.querySelector<HTMLElement>(".docx-shape-box")!;
    expect(box.style.transform).toContain("rotate(30deg)");
    expect(box.style.borderTopStyle || box.style.borderStyle).toBe("dashed");
    expect(box.style.backgroundColor).toMatch(/rgba\(.*0\.5\)/);
    m.done();
  });

  it("doc: rotation, dashes, transparency, text options and position are saved", { timeout: 30000 }, async () => {
    const m = mount((h) => createDocEditor(h, htmlToDoc("<p>Body text</p>")));
    expect(m.optsBtn.hidden).toBe(false);
    m.optsBtn.click();
    const panel = m.host.querySelector<HTMLElement>(".rdoc-shape-opts")!;
    const field = (label: string) => Array.from(panel.querySelectorAll("label")).find((l) => l.querySelector(".rdoc-pop-label")!.textContent === label)!.querySelector<HTMLInputElement & HTMLSelectElement>("input, select")!;
    const set = (label: string, v: string, ev = "change") => { const f = field(label); f.value = v; f.dispatchEvent(new Event(ev)); };
    set("Rotation", "30");
    set("Outline style", "dotted");
    set("Fill transparency", "40", "input");
    set("Text margin left and right", "0.5");
    Array.from(panel.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === "Align bottom")!.click();
    // In front of the text, then placed by number.
    Array.from(m.host.querySelectorAll<HTMLButtonElement>(".docxedit-shapebar button")).find((b) => b.getAttribute("aria-label") === "Layout")?.click();
    Array.from(m.host.querySelectorAll<HTMLButtonElement>(".rdoc-pop button")).find((b) => b.getAttribute("aria-label") === "In front of text")!.click();
    m.optsBtn.click();
    set("Across from its reference", "2");
    set("Down from its reference", "1");
    const back = new DOMParser().parseFromString((createDocAdapter(await m.ed.getBytes()).read() as RichDoc).body, "text/html");
    const shape = back.querySelector<HTMLElement>(".docx-shape")!;
    const box = back.querySelector<HTMLElement>(".docx-shape-box")!;
    const body = box.querySelector<HTMLElement>(".docx-shape-body")!;
    expect(box.style.transform).toContain("rotate(30deg)");
    expect(box.style.borderTopStyle || box.style.borderStyle).toBe("dotted");
    expect(box.style.backgroundColor).toMatch(/rgba\(.*0\.6\)/);
    expect(Math.round(parseFloat(body.style.paddingLeft))).toBe(19);
    expect(body.style.justifyContent).toBe("flex-end");
    expect(shape.getAttribute("data-shape-wrap")).toBe("front");
    expect(Math.round(Number(shape.getAttribute("data-shape-x")))).toBe(76);
    expect(Math.round(Number(shape.getAttribute("data-shape-y")))).toBe(38);
    m.done();
  });

  it("inserts a text box after an equation the caret sits in, not inside it", () => {
    const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
    const d = zipSync({ ...unzipSync(DOCX), "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W} ${M}><w:body><w:p><w:r><w:t>Body text</w:t></w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p></w:body></w:document>`) });
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createDocxEditor(host, d);
    const eq = host.querySelector<HTMLElement>(".docx-eq")!;
    const leaf = Array.from(eq.querySelectorAll("*")).find((e) => e.textContent === "x" && !e.children.length)!;
    const r = document.createRange();
    r.setStart(leaf.firstChild!, 1);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    Array.from(host.querySelectorAll<HTMLButtonElement>(".docxedit-insert-menu button")).find((b) => b.getAttribute("aria-label") === "Text box")!.click();
    const shape = host.querySelector<HTMLElement>(".docx-shape")!;
    expect(shape.closest(".docx-eq")).toBeNull();
    expect(eq.nextElementSibling).toBe(shape);
    ed.destroy();
    host.remove();
  });

  it("is not offered by odt", () => {
    const m = mount((h) => createOdtEditor(h, ODT));
    expect(m.optsBtn.hidden).toBe(true);
    m.done();
  });
});
