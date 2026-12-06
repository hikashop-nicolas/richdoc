import { beforeAll, describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { createDocxAdapter, createDocxEditor } from "../../adapters/docx/index";
import { createOdtAdapter, createOdtEditor } from "../../adapters/odt/index";
import { createDocAdapter, createDocEditor, htmlToDoc } from "../../adapters/doc/index";
import type { RichDoc } from "../types";
import { readFileSync } from "node:fs";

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
const text = (html: string | undefined) => new DOMParser().parseFromString(html ?? "", "text/html").body.textContent ?? "";

describe("Insert menu", () => {
  for (const f of FORMATS) {
    it(`is a labelled, sectioned menu that opens and closes by keyboard in ${f.name}`, () => {
      const m = mount(f);
      expect(m.insertBtn.getAttribute("aria-label")).toBe("Insert");
      m.insertBtn.click();
      expect(m.menu.hidden).toBe(false);
      expect(m.insertBtn.getAttribute("aria-expanded")).toBe("true");
      const groups = Array.from(m.menu.querySelectorAll('[role="group"]')).map((g) => g.getAttribute("aria-label"));
      expect(groups).toEqual(["Text", "Media", "Structure", "Forms", "Fields"]);
      for (const label of ["Header", "Footer", "Horizontal line", "Section break", "Table of contents", "Footnote", "Endnote", "Comment", "Page number"]) expect(m.entry(label), label).toBeTruthy();
      expect(!!m.entry("Page break")).toBe(f.name !== "odt");
      expect(!!m.entry("Equation")).toBe(f.name !== "doc");
      m.menu.querySelector("button")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      expect(m.menu.hidden).toBe(true);
      m.done();
    });

    it(`inserts a horizontal line that saves in ${f.name}`, async () => {
      const m = mount(f);
      m.caretInBody();
      m.entry("Horizontal line")!.click();
      const out = new DOMParser().parseFromString((await m.saved()).body, "text/html");
      const hr = Array.from(out.querySelectorAll("p")).find((p) => (p as HTMLElement).style.borderBottomStyle === "solid");
      expect(hr, "a paragraph with a bottom border").toBeTruthy();
      expect(out.body.textContent).toContain("Body text");
      m.done();
    });

    it(`adds a header and a footer from the menu, saved in ${f.name}`, async () => {
      const m = mount(f);
      m.caretInBody();
      m.entry("Header")!.click();
      const h = m.clone("header")!;
      expect(h).toBeTruthy();
      expect(document.activeElement).toBe(h);
      m.type(h, "Running head");
      m.caretInBody();
      m.entry("Footer")!.click();
      m.type(m.clone("footer")!, "Foot line");
      const back = await m.saved();
      expect(text(back.header)).toContain("Running head");
      expect(text(back.footer)).toContain("Foot line");
      m.done();
    });
  }
});

describe("Insert menu on a phone", () => {
  it("wraps long labels instead of cutting them on coarse pointers", () => {
    const css = readFileSync("src/adapters/docx/docxedit.css", "utf8");
    const coarse = css.match(/@media \(pointer: coarse\) \{[^\n]*\.docxedit-insert-item \{[^}]*\}/g)?.join("") ?? "";
    expect(coarse).toMatch(/white-space: normal/);
  });
});

describe("Insert menu in the overflow panel", () => {
  it("closes the panel after an entry that opens nothing below it", () => {
    const m = mount(FORMATS[0]);
    const ov = m.host.querySelector<HTMLElement>(".docxedit-tb-overflow")!;
    ov.appendChild(m.insertBtn);
    ov.hidden = false;
    m.caretInBody();
    m.insertBtn.click();
    m.entry("Shape")!.click();
    expect(ov.hidden, "kept open for the shape panel").toBe(false);
    m.caretInBody();
    m.insertBtn.click();
    m.entry("Horizontal line")!.click();
    expect(ov.hidden).toBe(true);
    m.done();
  });
});

describe("header/footer bar position", () => {
  it("is placed in wrap coordinates, so it is positioned in the wrap and not the viewport", () => {
    const css = readFileSync("src/adapters/docx/docxedit.css", "utf8");
    expect(css).toMatch(/\.docxedit-hfbar \{[^}]*position: absolute/);
  });
});

describe("Insert menu shapes", () => {
  for (const f of FORMATS) {
    it(`inserts a text box and a shape that save in ${f.name}`, async () => {
      const m = mount(f);
      // The odt adapter keeps text boxes as they are but cannot make one.
      const boxes = f.name === "odt" ? 0 : 1;
      expect(!!m.entry("Text box")).toBe(boxes === 1);
      m.caretInBody();
      if (boxes) {
        m.entry("Text box")!.click();
        const box = m.doc.querySelector<HTMLElement>(".docx-shape .docx-shape-body");
        expect(box, "a text box in the body").toBeTruthy();
        box!.textContent = "Boxed";
        box!.dispatchEvent(new Event("input", { bubbles: true }));
        m.caretInBody();
      }
      m.entry("Shape")!.click();
      const panel = m.host.querySelector<HTMLElement>(".docxedit-shape-gallery, .docxedit-menu:not(.docxedit-insert-menu):not([hidden])")!;
      expect(panel.hidden).toBe(false);
      expect(Array.from(panel.querySelectorAll("button")).some((b) => /text box/i.test(b.getAttribute("aria-label") ?? b.textContent ?? ""))).toBe(false);
      panel.querySelector<HTMLButtonElement>("button")!.click();
      const shapes = ".docx-shape, .odt-shape";
      expect(m.doc.querySelectorAll(shapes).length).toBe(boxes + 1);
      const out = new DOMParser().parseFromString((await m.saved()).body, "text/html");
      expect(out.querySelectorAll(shapes).length).toBe(boxes + 1);
      if (boxes) expect(out.body.textContent).toContain("Boxed");
      m.done();
    });
  }
});

describe("header/footer bar", () => {
  for (const f of FORMATS) {
    it(`shows while editing a header, inserts page numbers and closes in ${f.name}`, async () => {
      const m = mount(f);
      m.caretInBody();
      m.entry("Header")!.click();
      const h = m.clone("header")!;
      expect(m.hfBar.hidden).toBe(false);
      expect(m.hfBar.getAttribute("role")).toBe("toolbar");
      for (const b of Array.from(m.hfBar.querySelectorAll("button"))) expect(b.getAttribute("aria-label")).toBeTruthy();
      m.barBtn("Insert page X of Y").click();
      expect(h.querySelectorAll(".docx-field").length).toBe(2);
      const back = await m.saved();
      const fields = Array.from(new DOMParser().parseFromString(back.header ?? "", "text/html").querySelectorAll("[data-field]")).map((e) => e.getAttribute("data-field"));
      expect(fields).toEqual(["PAGE", "NUMPAGES"]);
      m.barBtn("Close header and footer").click();
      expect(m.hfBar.hidden).toBe(true);
      expect(document.activeElement?.closest(".docxedit-hf-clone")).toBeFalsy();
      m.done();
    });

    it(`turns on a different first page and odd/even pages, saved in ${f.name}`, async () => {
      const m = mount(f);
      m.caretInBody();
      m.entry("Header")!.click();
      m.type(m.clone("header")!, "Default head");
      m.barBtn("Different first page").click();
      expect(m.barBtn("Different first page").getAttribute("aria-pressed")).toBe("true");
      m.barBtn("Different odd & even pages").click();
      const back = await m.saved();
      expect(back.page?.titlePage).toBe(true);
      expect(back.page?.evenOdd).toBe(true);
      expect(text(back.header)).toContain("Default head");
      m.done();
    });

    it(`removes a header in ${f.name}`, async () => {
      const m = mount(f);
      m.caretInBody();
      m.entry("Header")!.click();
      m.type(m.clone("header")!, "Old head");
      // Save once so the header is part of the file, then reopen and remove it.
      const bytes = await m.ed.getBytes();
      m.done();
      const host = document.createElement("div");
      document.body.appendChild(host);
      const ed = f.name === "docx" ? createDocxEditor(host, bytes) : f.name === "odt" ? createOdtEditor(host, bytes) : createDocEditor(host, bytes);
      const h = host.querySelector<HTMLElement>(".docxedit-hf-clone.docxedit-header")!;
      expect(h.textContent).toContain("Old head");
      h.focus();
      const bar = host.querySelector<HTMLElement>(".docxedit-hfbar")!;
      expect(bar.hidden).toBe(false);
      Array.from(bar.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === "Remove header")!.click();
      expect(host.querySelector(".docxedit-hf-clone.docxedit-header")).toBeNull();
      const outB = await ed.getBytes();
      const back = f.read(outB);
      expect(text(back.header).trim()).toBe("");
      ed.destroy();
      host.remove();
    });
  }
});
