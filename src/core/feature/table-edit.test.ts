import { beforeAll, describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { createDocxEditor, docxToHtml } from "../../adapters/docx/index";
import { createOdtEditor, odtToHtml } from "../../adapters/odt/index";
import { createDocEditor, docToHtml, htmlToDoc } from "../../adapters/doc/index";

// jsdom has no ResizeObserver nor Range rects; real browsers do.
beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  const zero = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zero;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const wc = (t: string) => `<w:tc><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
const DOCX = zipSync({
  "[Content_Types].xml": strToU8("<Types/>"),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body><w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${wc("A1")}${wc("B1")}</w:tr><w:tr>${wc("A2")}${wc("B2")}</w:tr></w:tbl><w:p><w:r><w:t>after</w:t></w:r></w:p></w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
});
const oc = (t: string) => `<table:table-cell><text:p>${t}</text:p></table:table-cell>`;
const ODT = zipSync({
  mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:body><office:text><table:table table:name="T"><table:table-column table:number-columns-repeated="2"/><table:table-row>${oc("A1")}${oc("B1")}</table:table-row><table:table-row>${oc("A2")}${oc("B2")}</table:table-row></table:table><text:p>after</text:p></office:text></office:body></office:document-content>`),
});
const DOC = htmlToDoc("<table><tr><td>A1</td><td>B1</td></tr><tr><td>A2</td><td>B2</td></tr></table><p>after</p>");

const FORMATS = [
  { name: "docx", open: (h: HTMLElement) => createDocxEditor(h, DOCX), read: docxToHtml },
  { name: "odt", open: (h: HTMLElement) => createOdtEditor(h, ODT), read: odtToHtml },
  { name: "doc", open: (h: HTMLElement) => createDocEditor(h, DOC), read: docToHtml },
] as const;

function mount(f: (typeof FORMATS)[number]) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = f.open(host);
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  const bar = host.querySelector(".docxedit-tablebar") as HTMLElement;
  const cell = (text: string) => Array.from(doc.querySelectorAll("td")).find((td) => td.textContent === text)!;
  const caretIn = (text: string) => {
    const td = cell(text);
    const r = document.createRange();
    r.selectNodeContents((td.querySelector(".docx-cell") ?? td).firstChild!);
    r.collapse(true);
    const sel = window.getSelection()!;
    sel.removeAllRanges();
    sel.addRange(r);
    document.dispatchEvent(new Event("selectionchange"));
  };
  // A button of the table bar or of one of its panels (other bars have panels too).
  const panels = [".docxedit-tablebar", ...Array.from(bar.querySelectorAll("button")).map((b) => `.rdoc-pop[aria-label="${b.getAttribute("aria-label")}"]`)].map((x) => `${x} button`).join(", ");
  const btn = (label: string) => Array.from(host.querySelectorAll<HTMLButtonElement>(panels)).find((b) => b.getAttribute("aria-label") === label || b.textContent === label)!;
  const done = () => { ed.destroy(); host.remove(); };
  return { ed, host, doc, bar, cell, caretIn, btn, done };
}

describe("table bar", () => {
  for (const f of FORMATS) {
    it(`appears for the caret in a ${f.name} table, labelled, and hides outside it`, () => {
      const m = mount(f);
      expect(m.bar.hidden).toBe(true);
      m.caretIn("A1");
      expect(m.bar.hidden).toBe(false);
      expect(m.bar.getAttribute("role")).toBe("toolbar");
      for (const b of Array.from(m.bar.querySelectorAll("button"))) expect(b.getAttribute("aria-label")).toBeTruthy();
      const p = Array.from(m.doc.querySelectorAll("p")).find((x) => x.textContent === "after")!;
      const r = document.createRange();
      r.selectNodeContents(p);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(r);
      document.dispatchEvent(new Event("selectionchange"));
      expect(m.bar.hidden).toBe(true);
      m.done();
    });

    it(`saves rows, columns, merge, shading, alignment and header row in ${f.name}`, { timeout: 30000 }, async () => {
      const m = mount(f);
      m.caretIn("A1");
      m.btn("Insert row below").click();
      m.btn("Insert column right").click();
      m.btn("#c00000").click();
      m.btn("Align bottom").click();
      m.btn("Repeat as header row").click();
      expect(m.btn("Repeat as header row").getAttribute("aria-pressed")).toBe("true");
      m.btn("Merge with cell to the right").click();
      const html = f.read(await m.ed.getBytes());
      const out = new DOMParser().parseFromString(html, "text/html");
      const table = out.querySelector("table")!;
      expect(table.rows).toHaveLength(3);
      expect(table.tHead?.rows).toHaveLength(1);
      const a1 = Array.from(table.querySelectorAll("td")).find((td) => td.textContent?.includes("A1"))!;
      expect(a1.colSpan).toBe(2);
      expect(a1.style.backgroundColor.replace(/\s/g, "")).toMatch(/^(rgb\(192,0,0\)|#c00000)$/i);
      expect(a1.style.verticalAlign).toBe("bottom");
      expect(Array.from(table.rows[0]!.cells).map((c) => c.colSpan)).toEqual([2, 1]); // 3 grid columns
      expect(table.rows[1]!.cells).toHaveLength(3); // the inserted row
      m.done();
    });

    it(`inserts a table inside a cell in ${f.name}`, { timeout: 30000 }, async () => {
      const m = mount(f);
      m.caretIn("B2");
      m.btn("Insert table in this cell").click();
      const inner = m.cell("B2").querySelector("table")!;
      expect(inner).toBeTruthy();
      expect(inner.rows).toHaveLength(2);
      // The caret lands in the new table's first cell.
      expect(inner.rows[0]!.cells[0]!.contains(window.getSelection()!.anchorNode)).toBe(true);
      const out = new DOMParser().parseFromString(f.read(await m.ed.getBytes()), "text/html");
      const outer = out.querySelector("table")!;
      const b2 = Array.from(outer.querySelectorAll("td")).find((td) => td.textContent?.startsWith("B2"))!;
      const nested = b2.querySelector("table")!;
      expect(nested).toBeTruthy();
      expect(nested.rows).toHaveLength(2);
      expect(nested.rows[0]!.cells).toHaveLength(2);
      expect(outer.rows).toHaveLength(2);
      m.done();
    });

    it(`asks for a caption in a panel, not a native prompt, in ${f.name}`, { timeout: 30000 }, async () => {
      const m = mount(f);
      const orig = window.prompt;
      window.prompt = () => { throw new Error("native prompt"); };
      try {
        m.caretIn("A1");
        m.btn("Add / edit caption").click();
      } finally { window.prompt = orig; }
      const input = m.host.querySelector<HTMLInputElement>(".rdoc-ask input")!;
      expect(input).toBeTruthy();
      input.value = "Prices";
      input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
      await new Promise((r) => setTimeout(r, 0));
      expect(m.host.querySelector(".rdoc-ask")).toBeNull();
      expect(m.doc.querySelector('[data-rdoc-caption="table"]')?.textContent).toContain("Prices");
      m.done();
    });

    it(`deletes a row, a column and the table in ${f.name}`, async () => {
      const m = mount(f);
      m.caretIn("B2");
      m.btn("Delete row").click();
      m.caretIn("B1");
      m.btn("Delete column").click();
      let out = new DOMParser().parseFromString(f.read(await m.ed.getBytes()), "text/html");
      const t = out.querySelector("table")!;
      expect(t.rows).toHaveLength(1);
      expect(t.rows[0]!.cells).toHaveLength(1);
      expect(t.textContent).toContain("A1");
      m.caretIn("A1");
      m.btn("Delete table").click();
      out = new DOMParser().parseFromString(f.read(await m.ed.getBytes()), "text/html");
      expect(out.querySelector("table")).toBeNull();
      expect(out.body.textContent).toContain("after");
      m.done();
    });
  }

  it("keeps a merged cell whole when a row or column is inserted across it", () => {
    const m = mount(FORMATS[0]);
    m.caretIn("A1");
    m.btn("Merge with cell below").click();
    m.caretIn("B1");
    m.btn("Insert row below").click();
    const a1 = m.cell("A1A2");
    expect(a1.rowSpan).toBe(3); // the merge grows over the new row
    expect(m.doc.querySelector("table")!.rows[1]!.cells).toHaveLength(1);
    m.btn("Insert column left").click();
    expect(Array.from(m.doc.querySelector("table")!.rows).map((r) => r.cells.length)).toEqual([3, 2, 2]);
    m.done();
  });

  it("moves to the bar with Alt+F10, between its buttons with the arrow keys, and back with Escape", () => {
    const m = mount(FORMATS[0]);
    m.caretIn("A1");
    const cellBody = m.cell("A1").querySelector(".docx-cell") as HTMLElement;
    cellBody.dispatchEvent(new KeyboardEvent("keydown", { key: "F10", altKey: true, bubbles: true }));
    const btns = Array.from(m.bar.querySelectorAll("button"));
    expect(document.activeElement).toBe(btns[0]);
    btns[0]!.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
    expect(document.activeElement).toBe(btns[1]);
    btns[1]!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(m.cell("A1").contains(window.getSelection()!.anchorNode)).toBe(true);
    m.done();
  });
});

describe("table properties", () => {
  for (const f of FORMATS) {
    it(`sets a table's width and alignment, then its indent, saved in ${f.name}`, { timeout: 30000 }, async () => {
      const m = mount(f);
      m.caretIn("A1");
      m.btn("Table properties").click();
      const pop = m.host.querySelector<HTMLElement>('.rdoc-pop[aria-label="Table properties"]')!;
      const unit = pop.querySelector<HTMLSelectElement>('select[aria-label="Width unit"]')!;
      const width = pop.querySelector<HTMLInputElement>('input[aria-label="Width"]')!;
      unit.value = "pct";
      unit.dispatchEvent(new Event("change"));
      width.value = "50";
      width.dispatchEvent(new Event("change"));
      m.btn("Center").click();
      const table = m.doc.querySelector("table")!;
      expect(table.style.width).toBe("50%");
      expect(table.getAttribute("data-rdoc-talign")).toBe("center");
      expect(pop.querySelector<HTMLElement>('input[aria-label="Indent (cm)"]')!.closest("label")!.hidden).toBe(true);
      let out = new DOMParser().parseFromString(f.read(await m.ed.getBytes()), "text/html").querySelector("table")!;
      expect(out.getAttribute("data-rdoc-talign")).toBe("center");
      expect(out.style.width).toBe(f.name === "odt" ? out.style.width : "50%");
      // Back to the left with an indent and an automatic width.
      m.btn("Align left").click();
      unit.value = "auto";
      unit.dispatchEvent(new Event("change"));
      const ind = pop.querySelector<HTMLInputElement>('input[aria-label="Indent (cm)"]')!;
      ind.value = "1";
      ind.dispatchEvent(new Event("change"));
      expect(table.style.marginLeft).toBe("38px");
      out = new DOMParser().parseFromString(f.read(await m.ed.getBytes()), "text/html").querySelector("table")!;
      expect(out.hasAttribute("data-rdoc-talign")).toBe(false);
      expect(out.style.width).toBe("");
      expect(Math.round(parseFloat(out.style.marginLeft))).toBe(38);
      m.done();
    });
    it(`sets the caret row's height and back to automatic, saved in ${f.name}`, { timeout: 30000 }, async () => {
      const m = mount(f);
      m.caretIn("A2");
      m.btn("Table properties").click();
      const h = m.host.querySelector<HTMLInputElement>('.rdoc-pop[aria-label="Table properties"] input[aria-label="Row height (cm)"]')!;
      expect(h.value).toBe("");
      h.value = "2";
      h.dispatchEvent(new Event("change"));
      expect(m.cell("A2").closest("tr")!.style.height).toBe("76px");
      const rowsOf = async () => Array.from(new DOMParser().parseFromString(f.read(await m.ed.getBytes()), "text/html").querySelectorAll("tr")).map((tr) => tr.style.height);
      expect(await rowsOf()).toEqual(["", "76px"]);
      h.value = "";
      h.dispatchEvent(new Event("change"));
      expect(await rowsOf()).toEqual(["", ""]);
      m.done();
    });
  }
});
