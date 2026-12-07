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

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const docx = (body: string) => zipSync({
  "[Content_Types].xml": strToU8('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`),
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
  const dialog = host.querySelector<HTMLElement>(".docxedit-eq")!;
  const input = dialog.querySelector<HTMLTextAreaElement>(".docxedit-eq-input")!;
  const apply = dialog.querySelector<HTMLButtonElement>(".docxedit-dialog-primary")!;
  const display = dialog.querySelector<HTMLInputElement>(".docxedit-eq-display input")!;
  const pal = (label: string) => Array.from(dialog.querySelectorAll<HTMLButtonElement>(".docxedit-eq-pal")).find((b) => b.getAttribute("aria-label") === label)!;
  const caretIn = (p: HTMLElement, at: number) => {
    const r = document.createRange();
    r.setStart(p.firstChild!, at);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
  };
  const insertEq = () => {
    host.querySelector<HTMLButtonElement>(".docxedit-tb-insert")!.click();
    Array.from(host.querySelectorAll<HTMLButtonElement>(".docxedit-insert-menu button")).find((b) => b.getAttribute("aria-label") === "Equation")!.click();
  };
  const settle = async (done: () => boolean) => { for (let i = 0; i < 100 && !done(); i++) await new Promise((r) => setTimeout(r, 20)); };
  return { host, ed, doc, dialog, input, apply, display, pal, caretIn, insertEq, settle, done: () => { ed.destroy(); host.remove(); } };
}

describe("equation dialog", () => {
  it("builds LaTeX from the palette around the selected text", () => {
    const m = mount((h) => createDocxEditor(h, docx("<w:p><w:r><w:t>Body text</w:t></w:r></w:p>")));
    m.caretIn(m.doc.querySelector("p")!, 4);
    m.insertEq();
    expect(m.dialog.querySelector(".docxedit-dialog-title")!.textContent).toBe("Insert equation");
    expect(m.apply.textContent).toBe("Insert");
    m.input.value = "x+1";
    m.input.setSelectionRange(0, 3);
    m.pal("Fraction").click();
    expect(m.input.value).toBe("\\frac{x+1}{}");
    expect(m.input.selectionStart).toBe(m.input.value.length);
    m.input.setSelectionRange(m.input.value.length - 1, m.input.value.length - 1);
    m.pal("π \\pi").click();
    expect(m.input.value).toBe("\\frac{x+1}{\\pi }");
    m.done();
  });

  it("docx: edits say Edit, and an equation on its own line is saved in an oMathPara", async () => {
    const body = '<w:p><w:r><w:t>Before</w:t></w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p><w:p><m:oMathPara><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></m:oMathPara></w:p>';
    const m = mount((h) => createDocxEditor(h, docx(body)));
    const [inline, block] = Array.from(m.doc.querySelectorAll<HTMLElement>(".docx-eq"));
    expect(block!.querySelector("math")!.getAttribute("display")).toBe("block");
    // Untouched, the display equation keeps its oMathPara.
    let xml = strFromU8(unzipSync(await m.ed.getBytes())["word/document.xml"]!);
    expect(xml.match(/<m:oMathPara/g)?.length).toBe(1);
    inline!.click();
    expect(m.dialog.querySelector(".docxedit-dialog-title")!.textContent).toBe("Edit equation");
    expect(m.apply.textContent).toBe("Apply");
    expect(m.display.checked).toBe(false);
    m.display.checked = true;
    m.apply.click();
    expect(inline!.querySelector("math")!.getAttribute("display")).toBe("block");
    xml = strFromU8(unzipSync(await m.ed.getBytes())["word/document.xml"]!);
    expect(xml.match(/<m:oMathPara/g)?.length).toBe(2);
    expect((createDocxAdapter(await m.ed.getBytes()).read() as RichDoc).body.match(/display="block"/g)?.length).toBe(2);
    m.done();
  });

  it("odt and .doc offer the display choice and keep it", async () => {
    const m = mount((h) => createOdtEditor(h, ODT));
    expect((m.display.parentElement as HTMLElement).hidden).toBe(false);
    m.caretIn(m.doc.querySelector("p")!, 4);
    m.insertEq();
    m.input.value = "a^2";
    m.display.checked = true;
    m.apply.click();
    await m.settle(() => !!m.doc.querySelector(".docx-eq"));
    const files = unzipSync(await m.ed.getBytes());
    const formula = Object.keys(files).find((k) => /Formula.*content\.xml$/.test(k))!;
    expect(strFromU8(files[formula]!)).toContain('display="block"');
    m.done();
    // .doc: the equation goes in its own centred paragraph, read back as a display one.
    const d = mount((h) => createDocEditor(h, htmlToDoc("<p>Body text</p>")));
    expect((d.display.parentElement as HTMLElement).hidden).toBe(false);
    d.caretIn(d.doc.querySelector("p")!, 4);
    d.insertEq();
    d.input.value = "a^2";
    d.display.checked = true;
    d.apply.click();
    await d.settle(() => !!d.doc.querySelector(".docx-eq"));
    const body = (createDocAdapter(await d.ed.getBytes()).read() as RichDoc).body;
    expect(body.match(/display="block"/g)?.length).toBe(1);
    expect(body).toMatch(/<p style="text-align:center"><span class="doc-ole"/);
    d.done();
  });

  it("edits an equation in a footnote", async () => {
    const m = mount((h) => createDocxEditor(h, docx("<w:p><w:r><w:t>Body text</w:t></w:r></w:p>")));
    m.caretIn(m.doc.querySelector("p")!, 4);
    Array.from(m.host.querySelectorAll<HTMLButtonElement>(".docxedit-insert-menu button")).find((b) => b.getAttribute("aria-label") === "Footnote")!.click();
    m.host.querySelector<HTMLTextAreaElement>(".docxedit-noteinsert textarea")!.value = "Note";
    Array.from(m.host.querySelectorAll<HTMLButtonElement>(".docxedit-noteinsert button")).find((b) => b.textContent === "Insert")!.click();
    await new Promise((r) => setTimeout(r, 50));
    const note = m.host.querySelector<HTMLElement>(".docxedit-note")!;
    expect(note).not.toBeNull();
    const p = note.querySelector("p") ?? note;
    p.insertAdjacentHTML("beforeend", '<span class="docx-eq" data-rdoc-eq="" data-latex="z" contenteditable="false"><math><mi>z</mi></math></span>');
    note.dispatchEvent(new Event("input", { bubbles: true }));
    note.querySelector<HTMLElement>(".docx-eq")!.click();
    expect(m.dialog.closest<HTMLElement>(".docxedit-dialog-overlay")!.hidden).toBe(false);
    m.input.value = "w";
    m.apply.click();
    await m.settle(() => note.querySelector(".docx-eq")?.getAttribute("data-latex") === "w");
    await new Promise((r) => setTimeout(r, 50));
    const xml = strFromU8(unzipSync(await m.ed.getBytes())["word/footnotes.xml"]!);
    expect(xml).toMatch(/Note<\/w:t><\/w:r><m:oMath>.*>w<\/m:t>/);
    m.done();
  });
});
