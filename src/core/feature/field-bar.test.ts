import { beforeAll, describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createDocxAdapter, createDocxEditor } from "../../adapters/docx/index";
import { createOdtAdapter, createOdtEditor } from "../../adapters/odt/index";
import { createDocAdapter, createDocEditor, htmlToDoc } from "../../adapters/doc/index";
import type { RichDoc } from "../types";
import { applyCase, fileNameValue, formatDateTime, datePatternOf, numFmtOf } from "../fieldfmt";
import { withFormat } from "./field-bar";

beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  const zero = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zero;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const NOW = "2026-03-05T14:07:09";
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const docx = (body: string) => zipSync({
  "[Content_Types].xml": strToU8('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
});
const ODT_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"';
const odt = (body: string, auto = "") => zipSync({
  mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${ODT_NS}><office:automatic-styles>${auto}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`),
});

const FORMATS = [
  { name: "docx", bytes: docx("<w:p><w:r><w:t>Body text</w:t></w:r></w:p>"), open: createDocxEditor, read: (b: Uint8Array) => createDocxAdapter(b).read() as RichDoc },
  { name: "odt", bytes: odt("<text:p>Body text</text:p>"), open: createOdtEditor, read: (b: Uint8Array) => createOdtAdapter(b).read() as RichDoc },
  { name: "doc", bytes: htmlToDoc("<p>Body text</p>"), open: createDocEditor, read: (b: Uint8Array) => createDocAdapter(b).read() as RichDoc },
] as const;

function mount(f: (typeof FORMATS)[number]) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = f.open(host, f.bytes, { now: NOW, author: "Ann", fileName: "report.docx" });
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  const caretInBody = () => {
    const p = doc.querySelector("p")!;
    const r = document.createRange();
    r.setStart(p.firstChild!, 4);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
  };
  const menu = host.querySelector<HTMLElement>(".docxedit-insert-menu")!;
  const insert = (label: string) => Array.from(menu.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === label)!.click();
  const bar = host.querySelector<HTMLElement>(".rdoc-docfieldbar")!;
  const barBtn = (label: string) => Array.from(bar.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === label)!;
  const fmtItem = (text: string) => Array.from(host.querySelectorAll<HTMLButtonElement>('.rdoc-pop[aria-label="Field format"] button')).find((b) => b.textContent === text)!;
  const field = (k: string) => doc.querySelector<HTMLElement>(`.docx-field[data-field="${k}"]`)!;
  const done = () => { ed.destroy(); host.remove(); };
  return { ed, host, doc, caretInBody, insert, bar, barBtn, fmtItem, field, done };
}

describe("field format helpers", () => {
  it("formats dates and times in Word patterns", () => {
    const d = new Date(NOW);
    expect(formatDateTime(d, "dd/MM/yyyy")).toBe("05/03/2026");
    expect(formatDateTime(d, "dddd d MMMM yyyy")).toBe("Thursday 5 March 2026");
    expect(formatDateTime(d, "h:mm am/pm")).toBe("2:07 pm");
    expect(formatDateTime(d, "HH:mm:ss")).toBe("14:07:09");
    expect(formatDateTime(d, "'Week of' d")).toBe("Week of 5");
  });
  it("reads and replaces switches", () => {
    expect(datePatternOf('\\@ "d MMMM yyyy" \\* MERGEFORMAT')).toBe("d MMMM yyyy");
    expect(numFmtOf("\\* roman")).toBe("lowerRoman");
    expect(withFormat('\\@ "dd/MM/yyyy" \\* MERGEFORMAT', '\\@ "yyyy-MM-dd"')).toBe('\\@ "yyyy-MM-dd" \\* MERGEFORMAT');
    expect(withFormat("\\* ROMAN", "")).toBe("");
  });
  it("applies case and path switches to a text result", () => {
    expect(applyCase("ann smith", "\\* Upper")).toBe("ANN SMITH");
    expect(applyCase("ann smith", "\\* Caps \\* MERGEFORMAT")).toBe("Ann Smith");
    expect(applyCase("ann smith", "\\* FirstCap")).toBe("Ann smith");
    expect(applyCase("Ann", "\\* MERGEFORMAT")).toBe("Ann");
    expect(fileNameValue("report.doc", "", "C:\\docs\\old.doc")).toBe("report.doc");
    expect(fileNameValue("report.doc", "\\p", "C:\\docs\\old.doc")).toBe("C:\\docs\\report.doc");
    expect(fileNameValue("/home/a/report.doc", "", "old.doc")).toBe("report.doc");
  });
});

describe("info fields of a .doc", () => {
  const src = htmlToDoc('<p>A <span class="docx-field" data-field="DATE" data-field-fmt="\\@ &quot;dd/MM/yyyy&quot; \\* MERGEFORMAT" contenteditable="false">19/11/2010</span>'
    + ' B <span class="docx-field" data-field="EDITTIME" data-field-fmt="\\* MERGEFORMAT" contenteditable="false">2</span>'
    + ' C <span class="docx-field" data-field="FILENAME" data-field-fmt="\\p \\* Upper" contenteditable="false">C:\\DOCS\\OLD.DOC</span></p>');
  it("keeps each cached result and its switches when nobody updates it", { timeout: 30000 }, async () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createDocEditor(host, src, { now: NOW, fileName: "report.doc" });
    const body = (createDocAdapter(await ed.getBytes()).read() as RichDoc).body;
    expect(body).toMatch(/data-field="DATE" data-field-fmt="\\@ &quot;dd\/MM\/yyyy&quot; \\\* MERGEFORMAT"[^>]*>19\/11\/2010</);
    expect(body).toMatch(/data-field="EDITTIME" data-field-fmt="\\\* MERGEFORMAT"[^>]*>2</);
    expect(body).toMatch(/data-field="FILENAME" data-field-fmt="\\p \\\* Upper"[^>]*>C:\\DOCS\\OLD.DOC</);
    ed.destroy();
    host.remove();
  });
  it("honours the switches when updated", { timeout: 30000 }, () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createDocEditor(host, src, { now: NOW, fileName: "report.doc" });
    const doc = host.querySelector(".docxedit-doc") as HTMLElement;
    const bar = host.querySelector<HTMLElement>(".rdoc-docfieldbar")!;
    const update = (k: string) => {
      doc.querySelector<HTMLElement>(`.docx-field[data-field="${k}"]`)!.click();
      Array.from(bar.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === "Update field")!.click();
      return doc.querySelector<HTMLElement>(`.docx-field[data-field="${k}"]`)!.textContent;
    };
    expect(update("DATE")).toBe("05/03/2026");
    expect(update("FILENAME")).toBe("C:\\DOCS\\REPORT.DOC");
    ed.destroy();
    host.remove();
  });
});

describe.each(FORMATS)("field bar ($name)", (f) => {
  it("changes a date's format and keeps it on save", { timeout: 30000 }, async () => {
    const m = mount(f);
    m.caretInBody();
    m.insert("Date");
    const date = m.field("DATE");
    date.click();
    expect(m.bar.hidden).toBe(false);
    expect(m.barBtn("Update field").hidden).toBe(false);
    m.barBtn("Field format").click();
    m.fmtItem("2026-03-05").click();
    expect(date.getAttribute("data-field-fmt")).toBe('\\@ "yyyy-MM-dd"');
    expect(date.textContent).toBe("2026-03-05");
    const back = f.read(await m.ed.getBytes());
    expect(back.body).toMatch(/data-field="DATE"[^>]*data-field-fmt="\\@ &quot;yyyy-MM-dd&quot;"|data-field-fmt="\\@ &quot;yyyy-MM-dd&quot;"[^>]*data-field="DATE"/);
    m.done();
  });

  it("formats a page number in roman numerals and keeps it on save", { timeout: 30000 }, async () => {
    const m = mount(f);
    m.caretInBody();
    m.insert("Page number");
    const page = m.field("PAGE");
    page.click();
    expect(m.barBtn("Update field").hidden).toBe(true);
    m.barBtn("Field format").click();
    m.fmtItem("i, ii, iii").click();
    expect(numFmtOf(page.getAttribute("data-field-fmt"))).toBe("lowerRoman");
    const back = f.read(await m.ed.getBytes());
    const tmp = document.createElement("div");
    tmp.innerHTML = back.body;
    expect(numFmtOf(tmp.querySelector('.docx-field[data-field="PAGE"]')!.getAttribute("data-field-fmt"))).toBe("lowerRoman");
    m.done();
  });

  it("updates, turns into text and deletes fields", { timeout: 30000 }, async () => {
    const m = mount(f);
    m.caretInBody();
    m.insert("Author");
    const author = m.field("AUTHOR");
    author.textContent = "Old";
    author.click();
    m.barBtn("Update field").click();
    expect(author.textContent).toBe("Ann");
    m.barBtn("Convert to text").click();
    expect(m.doc.querySelector('.docx-field[data-field="AUTHOR"]')).toBeNull();
    expect(m.doc.textContent).toContain("Ann");
    expect(m.bar.hidden).toBe(true);
    m.caretInBody();
    m.insert("Time");
    m.field("TIME").click();
    m.barBtn("Delete field").click();
    expect(m.doc.querySelector(".docx-field")).toBeNull();
    const back = f.read(await m.ed.getBytes());
    expect(back.body).not.toContain("docx-field");
    expect(back.body).toContain("Ann");
    m.done();
  });
});

describe("a field kept as read", () => {
  it("offers only convert and delete, and names its code", { timeout: 30000 }, () => {
    const m = mount(FORMATS[0]);
    m.doc.querySelector("p")!.insertAdjacentHTML("beforeend", ' <span class="docx-field" data-field="MERGEFIELD" data-field-instr="MERGEFIELD Name" contenteditable="false">Ann</span> <span class="docx-field" data-field="DATE" data-field-instr="DATE \\@ &quot;yyyy&quot;" contenteditable="false">2020</span>');
    m.field("MERGEFIELD").click();
    expect(m.bar.hidden).toBe(false);
    expect(m.barBtn("Update field").hidden).toBe(true);
    expect(m.barBtn("Field format").hidden).toBe(true);
    expect(m.barBtn("Convert to text").hidden).toBe(false);
    expect(m.bar.querySelector<HTMLElement>(".rdoc-docfield-code")!.textContent).toBe("MERGEFIELD");
    // A date saved with its own instruction updates, but its format comes from that instruction.
    m.field("DATE").click();
    expect(m.barBtn("Update field").hidden).toBe(false);
    expect(m.barBtn("Field format").hidden).toBe(true);
    expect(m.bar.querySelector<HTMLElement>(".rdoc-docfield-code")!.hidden).toBe(true);
    m.barBtn("Update field").click();
    expect(m.field("DATE").textContent).toBe("2026");
    m.done();
  });
});

describe("field formats read from files", () => {
  it("docx: a date switch is kept through a save", async () => {
    const bytes = docx('<w:p><w:fldSimple w:instr=" DATE \\@ &quot;d MMMM yyyy&quot; "><w:r><w:t>5 March 2026</w:t></w:r></w:fldSimple></w:p>');
    const html = (createDocxAdapter(bytes).read() as RichDoc).body;
    expect(html).toContain('data-field-fmt="\\@ &quot;d MMMM yyyy&quot;"');
    const host = document.createElement("div");
    const ed = createDocxEditor(host, bytes);
    const xml = strFromU8(unzipSync(await ed.getBytes())["word/document.xml"]!);
    expect(xml).toContain('w:instr=" DATE \\@ &quot;d MMMM yyyy&quot; "');
    ed.destroy();
  });

  it("odt: a page number format and a date data style are read and written", async () => {
    const auto = '<number:date-style style:name="N1"><number:day number:style="long"/><number:text>.</number:text><number:month number:style="long"/><number:text>.</number:text><number:year number:style="long"/></number:date-style>';
    const bytes = odt('<text:p><text:page-number style:num-format="I" text:select-page="current">I</text:page-number> <text:date style:data-style-name="N1">05.03.2026</text:date></text:p>', auto);
    const html = (createOdtAdapter(bytes).read() as RichDoc).body;
    expect(html).toContain('data-field-fmt="\\* ROMAN"');
    expect(html).toContain('data-field-fmt="\\@ &quot;dd.MM.yyyy&quot;"');
    const host = document.createElement("div");
    const ed = createOdtEditor(host, bytes);
    const out = await ed.getBytes();
    const xml = strFromU8(unzipSync(out)["content.xml"]!);
    expect(xml).toMatch(/<text:page-number[^>]*style:num-format="I"/);
    expect(xml).toMatch(/<text:date[^>]*style:data-style-name="N1"/);
    expect(xml).toContain("number:date-style");
    // Read back: the same pattern.
    expect((createOdtAdapter(out).read() as RichDoc).body).toContain('data-field-fmt="\\@ &quot;dd.MM.yyyy&quot;"');
    ed.destroy();
  });
});

describe("table of figures", () => {
  it("lists the caption paragraphs of its label and keeps its switches on save", async () => {
    const cap = (n: string) => `<span class="docx-field docx-field-seq" data-field="seq" data-seq="Figure" contenteditable="false">1</span>: ${n}`;
    const body = `<h1>Intro</h1><div class="docx-field-toc" data-field-instr="TOC \\h \\z \\c &quot;Figure&quot;"></div><p>Figure ${cap("A chart")}</p><p>Figure ${cap("A map")}</p>`;
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createDocEditor(host, htmlToDoc(body), {});
    for (let i = 0; i < 50 && !host.querySelector(".docx-field-toc-row"); i++) await new Promise((r) => setTimeout(r, 20));
    const rows = Array.from(host.querySelectorAll(".docx-field-toc-text")).map((r) => r.textContent);
    expect(rows).toEqual(["Figure 1: A chart", "Figure 2: A map"]);
    expect(host.querySelector(".docx-field-toc-title")).toBeNull();
    const text = new TextDecoder("utf-16le").decode(await ed.getBytes());
    expect(text).toContain(' TOC \\h \\z \\c "Figure" ');
    ed.destroy();
    host.remove();
  });
});

describe.each(FORMATS)("table of contents options ($name)", (f) => {
  it("lists the chosen levels without page numbers, and keeps the options on save", { timeout: 30000 }, async () => {
    const m = mount(f);
    const p = m.doc.querySelector("p")!;
    p.insertAdjacentHTML("afterend", "<h1>One</h1><p>a</p><h2>Two</h2><p>b</p>");
    m.caretInBody();
    m.insert("Table of contents");
    await new Promise((r) => setTimeout(r, 60));
    const toc = m.doc.querySelector<HTMLElement>(".docx-field-toc")!;
    toc.click();
    expect(m.barBtn("Table of contents options").hidden).toBe(false);
    m.barBtn("Table of contents options").click();
    const pop = m.host.querySelector<HTMLElement>('.rdoc-pop[aria-label="Table of contents options"]')!;
    const [levels] = Array.from(pop.querySelectorAll("select"));
    const [pages, links] = Array.from(pop.querySelectorAll<HTMLInputElement>('input[type="checkbox"]'));
    expect(levels!.value).toBe("3");
    expect(pages!.checked).toBe(true);
    levels!.value = "1";
    levels!.dispatchEvent(new Event("change"));
    pages!.checked = false;
    pages!.dispatchEvent(new Event("change"));
    links!.checked = false;
    links!.dispatchEvent(new Event("change"));
    await new Promise((r) => setTimeout(r, 400));
    expect(Array.from(toc.querySelectorAll(".docx-field-toc-text")).map((e) => e.textContent)).toEqual(["One"]);
    expect(toc.querySelector(".docx-field-toc-page")!.textContent).toBe("");
    const bytes = await m.ed.getBytes();
    if (f.name === "odt") {
      const xml = strFromU8(unzipSync(bytes)["content.xml"]!);
      expect(xml).toContain('text:outline-level="1"');
      expect(xml).not.toContain("index-entry-page-number");
      expect(xml).not.toContain("index-entry-link-start");
    } else if (f.name === "docx") {
      const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
      expect(xml).toContain('TOC \\o "1-1" \\z \\u \\n');
    } else {
      const text = new TextDecoder("latin1").decode(bytes) + new TextDecoder("utf-16le").decode(bytes) + new TextDecoder("utf-16le").decode(bytes.subarray(1));
      expect(text).toContain('TOC \\o "1-1" \\z \\u \\n');
    }
    m.done();
  });
});

describe("update all fields", () => {
  it("F9 and Insert > Fields refresh dates and times", { timeout: 30000 }, () => {
    const m = mount(FORMATS[0]);
    m.caretInBody();
    m.insert("Date");
    const date = m.field("DATE");
    date.textContent = "old";
    m.doc.dispatchEvent(new KeyboardEvent("keydown", { key: "F9", bubbles: true }));
    expect(date.textContent).not.toBe("old");
    date.textContent = "old";
    m.insert("Update all fields (F9)");
    expect(date.textContent).not.toBe("old");
    m.done();
  });
});
