import { beforeAll, describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { createDocxAdapter, createDocxEditor } from "../../adapters/docx/index";
import { createOdtAdapter, createOdtEditor } from "../../adapters/odt/index";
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
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>one two three</w:t></w:r></w:p></w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
});
const ODT_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"';
const ODT = zipSync({
  mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${ODT_NS}><office:body><office:text><text:p>one two three</text:p></office:text></office:body></office:document-content>`),
});
const FORMATS = [
  { name: "docx", open: (h: HTMLElement, b: Uint8Array) => createDocxEditor(h, b), read: (b: Uint8Array) => createDocxAdapter(b).read() as RichDoc, base: DOCX },
  { name: "odt", open: (h: HTMLElement, b: Uint8Array) => createOdtEditor(h, b), read: (b: Uint8Array) => createOdtAdapter(b).read() as RichDoc, base: ODT },
  { name: "doc", open: (h: HTMLElement, b: Uint8Array) => createDocEditor(h, b), read: (b: Uint8Array) => createDocAdapter(b).read() as RichDoc, base: htmlToDoc("<p>one two three</p>") },
] as const;

function mount(f: (typeof FORMATS)[number], bytes: Uint8Array) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = f.open(host, bytes);
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  const select = (word: string) => {
    const walker = document.createTreeWalker(doc, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const i = n.textContent!.indexOf(word);
      if (i < 0) continue;
      const r = document.createRange();
      r.setStart(n, i);
      r.setEnd(n, i + word.length);
      getSelection()!.removeAllRanges();
      getSelection()!.addRange(r);
      return;
    }
    throw new Error(`no ${word}`);
  };
  const btn = (label: string) => host.querySelector<HTMLButtonElement>(`.docxedit-toolbar button[aria-label="${label}"]`)!;
  const styleOf = (html: string, word: string) => {
    const d = new DOMParser().parseFromString(html, "text/html");
    const walker = d.createTreeWalker(d.body, NodeFilter.SHOW_TEXT);
    let css = "";
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      if (!n.textContent!.includes(word)) continue;
      for (let e = n.parentElement; e && e !== d.body; e = e.parentElement) css += `${e.getAttribute("style") ?? ""};`;
      return css;
    }
    return css;
  };
  const saved = async () => f.read(await ed.getBytes()).body;
  return { host, ed, doc, select, btn, styleOf, saved, done: () => { ed.destroy(); host.remove(); } };
}

/** A file of the format holding this body, saved by the editor. */
async function fileWith(f: (typeof FORMATS)[number], body: string) {
  const h = document.createElement("div");
  document.body.appendChild(h);
  const e = f.open(h, f.base);
  const d = h.querySelector(".docxedit-doc") as HTMLElement;
  d.innerHTML = body;
  d.dispatchEvent(new Event("input", { bubbles: true }));
  const b = await e.getBytes();
  e.destroy();
  h.remove();
  return b;
}

describe("small caps, all caps and clear formatting", { timeout: 30000 }, () => {
  for (const f of FORMATS) {
    it(`applies small caps and all caps, saved in ${f.name}`, async () => {
      const m = mount(f, f.base);
      m.select("one");
      m.btn("Small caps").click();
      m.select("three");
      m.btn("All caps").click();
      const body = await m.saved();
      expect(m.styleOf(body, "one")).toMatch(/font-variant:\s*small-caps/);
      expect(m.styleOf(body, "three")).toMatch(/text-transform:\s*uppercase/);
      expect(m.styleOf(body, "two")).not.toMatch(/small-caps|uppercase/);
      m.done();

      // Reopened, small caps turn off again and stay off.
      const again = mount(f, await fileWith(f, body));
      again.select("one");
      again.btn("Small caps").click();
      expect(again.styleOf(await again.saved(), "one")).not.toMatch(/small-caps/);
      again.done();
    });
  }

  it("has a clear formatting button in the toolbar", () => {
    const m = mount(FORMATS[0], FORMATS[0].base);
    const calls: string[] = [];
    const d = document as unknown as { execCommand?: (c: string) => boolean };
    const orig = d.execCommand;
    d.execCommand = (c: string) => { calls.push(c); return true; };
    m.select("two");
    try { m.btn("Clear formatting").click(); } finally { d.execCommand = orig; }
    expect(calls).toContain("removeFormat");
    m.done();
  });
});
