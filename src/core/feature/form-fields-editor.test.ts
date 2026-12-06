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
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>Body text</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
});
const ODT_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"';
const ODT = zipSync({
  mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${ODT_NS}><office:body><office:text><text:p>Body text</text:p></office:text></office:body></office:document-content>`),
  "styles.xml": strToU8(`<?xml version="1.0"?><office:document-styles ${ODT_NS}><office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2cm" fo:margin-right="2cm"/></style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1"/></office:master-styles></office:document-styles>`),
});
const DOC = htmlToDoc("<p>Body text</p>");

const FORMATS = [
  { name: "docx", open: (h: HTMLElement) => createDocxEditor(h, DOCX), read: (b: Uint8Array) => createDocxAdapter(b).read() as RichDoc },
  { name: "odt", open: (h: HTMLElement) => createOdtEditor(h, ODT), read: (b: Uint8Array) => createOdtAdapter(b).read() as RichDoc },
  { name: "doc", open: (h: HTMLElement) => createDocEditor(h, DOC), read: (b: Uint8Array) => createDocAdapter(b).read() as RichDoc },
] as const;

function mount(f: (typeof FORMATS)[number]) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = f.open(host);
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  const caretInBody = () => {
    const p = doc.querySelector("p")!;
    const r = document.createRange();
    r.setStart(p.firstChild!, 4);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    document.dispatchEvent(new Event("selectionchange"));
  };
  const insertBtn = host.querySelector<HTMLButtonElement>('.docxedit-toolbar button[aria-haspopup="dialog"].docxedit-tb-insert')!;
  const menu = host.querySelector<HTMLElement>(".docxedit-insert-menu")!;
  const entry = (label: string) => Array.from(menu.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === label);
  const hfBar = host.querySelector<HTMLElement>(".docxedit-hfbar")!;
  const barBtn = (label: string) => Array.from(hfBar.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === label)!;
  const clone = (kind: "header" | "footer") => host.querySelector<HTMLElement>(`.docxedit-hf-clone.docxedit-${kind}`);
  const type = (el: HTMLElement, text: string) => {
    el.querySelector("p")!.textContent = text;
    el.dispatchEvent(new Event("input", { bubbles: true }));
  };
  const saved = async () => f.read(await ed.getBytes());
  const done = () => { ed.destroy(); host.remove(); };
  return { host, ed, doc, caretInBody, insertBtn, menu, entry, hfBar, barBtn, clone, type, saved, done };
}

describe("Insert > Forms", () => {
  for (const f of FORMATS) {
    it(`inserts a checkbox that is ticked in place and saves ticked in ${f.name}`, async () => {
      const m = mount(f);
      m.caretInBody();
      const kinds = ["Checkbox", "Dropdown list", "Combo box", "Text field", "Date picker"].filter((l) => m.entry(l));
      expect(kinds).toEqual(f.name === "doc" ? ["Checkbox", "Dropdown list", "Text field", "Date picker"] : ["Checkbox", "Dropdown list", "Combo box", "Text field", "Date picker"]);
      m.entry("Checkbox")!.click();
      const box = m.doc.querySelector<HTMLElement>('.rdoc-field[data-field="checkbox"]')!;
      expect(box).toBeTruthy();
      box.click();
      expect(box.getAttribute("aria-checked")).toBe("true");
      const out = new DOMParser().parseFromString((await m.saved()).body, "text/html");
      const back = out.querySelector('.rdoc-field[data-field="checkbox"]');
      expect(back?.getAttribute("data-field-checked")).toBe("1");
      expect(out.body.textContent).toContain("Body");
      m.done();
    });
  }
});
