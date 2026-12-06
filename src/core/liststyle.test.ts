import { beforeAll, describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { LIST_PRESETS, applyListPreset, labelStyledLists, levelLabel, presetById, treeLevels } from "./liststyle";
import { createDocxEditor, docxToHtml, htmlToDocx } from "../adapters/docx/index";
import { createOdtEditor, htmlToOdt, odtToHtml } from "../adapters/odt/index";
import { createDocEditor, docToHtml, htmlToDoc } from "../adapters/doc/index";

beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  const zero = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zero;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const DOCX = zipSync({
  "[Content_Types].xml": strToU8("<Types/>"),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
});
const ODT_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"';
const odt = (body: string) => zipSync({
  mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${ODT_NS}><office:body><office:text>${body}</office:text></office:body></office:document-content>`),
});
const ODT = odt("<text:p>x</text:p>");

/** A styled tree: legal numbering 1. / 1.1. / 1.1.1., plus a list of roman numbers from V. */
const parse = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, "text/html").body;
function styledHtml(): string {
  const body = parse(`<ol><li>L1<ol><li>L2<ol><li>L3</li></ol></li></ol></li></ol><p>mid</p><ol start="5"><li>R5</li><li>R6</li></ol>`);
  const [legal, roman] = Array.from(body.querySelectorAll<HTMLElement>(":scope > ol"));
  applyListPreset(legal!.querySelector("ol ol") as HTMLElement, presetById("multi-legal")!);
  applyListPreset(roman!, { id: "t", kind: "number", label: "", levels: Array(9).fill({ fmt: "upperRoman", text: "(%1)" }) });
  return body.innerHTML;
}

describe("list styles", () => {
  it("a multilevel preset styles the whole tree; a single one only the caret's list", () => {
    const body = parse("<ul><li>a<ul><li>b</li></ul></li></ul>");
    const inner = body.querySelector("ul ul") as HTMLElement;
    const mine = applyListPreset(inner, presetById("multi-outline")!);
    const top = body.firstElementChild!;
    expect(top.tagName).toBe("OL");
    expect(top.getAttribute("data-rdoc-lmulti")).toBe("multi-outline");
    expect(mine.getAttribute("data-rdoc-lfmt")).toBe("upperLetter");
    expect(treeLevels(top).slice(0, 3).map((l) => l.text)).toEqual(["%1.", "%2.", "%3."]);
    applyListPreset(mine, presetById("check")!);
    expect(body.querySelector("ol > li > ul")?.getAttribute("data-rdoc-ltext")).toBe("✓");
    expect(top.getAttribute("data-rdoc-lfmt")).toBe("upperRoman");
  });

  it("labels items from the chosen level texts", () => {
    const levels = presetById("multi-legal")!.levels;
    expect(levelLabel(levels, 2, [3, 1, 2])).toBe("3.1.2.");
    expect(levelLabel(presetById("multi-outline")!.levels, 4, [1, 1, 1, 1, 4])).toBe("(iv)");
    const body = parse(styledHtml());
    document.body.appendChild(body.cloneNode(true));
    const host = document.body.lastElementChild as HTMLElement;
    labelStyledLists(host);
    const marks = Array.from(host.querySelectorAll("li")).map((li) => (li as HTMLElement).style.listStyleType);
    expect(marks).toEqual(['"1. "', '"1.1. "', '"1.1.1. "', '"(V) "', '"(VI) "']);
    host.remove();
  });

  it("saves a styled tree as its own numbering in docx", () => {
    const files = unzipSync(htmlToDocx(styledHtml(), DOCX));
    const num = strFromU8(files["word/numbering.xml"]!);
    expect(num).toContain('<w:lvlText w:val="%1.%2.%3."/>');
    expect(num).toContain('<w:numFmt w:val="upperRoman"/><w:lvlText w:val="(%1)"/>');
    expect(num).toMatch(/<w:startOverride w:val="5"\/>/);
  });

  it("saves a styled tree as a list style in odt and reads it back as one", () => {
    const out = htmlToOdt(styledHtml(), ODT);
    const content = strFromU8(unzipSync(out)["content.xml"]!);
    expect(content).toMatch(/style:num-prefix="\(" style:num-suffix="\)"|style:num-suffix="\)"[^>]*style:num-prefix="\("/);
    expect(content).toMatch(/text:display-levels="3"/);
    const back = parse(odtToHtml(out));
    expect(Array.from(back.querySelectorAll("ol")).map((l) => l.getAttribute("data-rdoc-ltext"))).toEqual([null, "%1.%2.", "%1.%2.%3.", "(%1)"]); // the usual "1." stays plain
  });

  it("saves a styled tree as its own list in .doc, with every level its own paragraph", () => {
    const back = parse(docToHtml(htmlToDoc(styledHtml())));
    const items = Array.from(back.querySelectorAll("li"));
    expect(items.map((li) => li.textContent)).toEqual(["L1", "L2", "L3", "R5", "R6"]);
    expect(items.map((li) => li.getAttribute("data-doc-ilvl"))).toEqual(["0", "1", "2", "0", "0"]);
    expect(items.map((li) => li.style.listStyleType)).toEqual(["'1. '", "'1.1. '", "'1.1.1. '", "'(V) '", "'(VI) '"].map((s) => s.replace(/'/g, '"')));
  });
});

const FORMATS = [
  { name: "docx", open: (h: HTMLElement) => createDocxEditor(h, DOCX), read: docxToHtml },
  { name: "odt", open: (h: HTMLElement) => createOdtEditor(h, ODT), read: odtToHtml },
  { name: "doc", open: (h: HTMLElement) => createDocEditor(h, htmlToDoc("<p>x</p>")), read: docToHtml },
] as const;

function mount(f: (typeof FORMATS)[number]) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = f.open(host);
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  // jsdom has no execCommand lists: start from a list put in place.
  const p = doc.querySelector("p")!;
  const ol = document.createElement("ol");
  ol.innerHTML = "<li>one</li><li>two</li><li>three</li>";
  p.replaceWith(ol);
  const caretAt = (text: string, offset = 0) => {
    const li = Array.from(doc.querySelectorAll("li")).find((x) => x.firstChild?.textContent === text)!;
    const r = document.createRange();
    r.setStart(li.firstChild!, offset);
    r.collapse(true);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(r);
    document.dispatchEvent(new Event("selectionchange"));
    return li;
  };
  const done = () => { ed.destroy(); host.remove(); };
  return { ed, host, doc, caretAt, done };
}

describe("list menu and Tab", { timeout: 20000 }, () => {
  for (const f of FORMATS) {
    it(`picks a style from the list menu and saves it in ${f.name}`, async () => {
      const m = mount(f);
      m.caretAt("two");
      const btn = m.host.querySelector<HTMLButtonElement>('button[aria-haspopup="dialog"][aria-label="List styles and numbering"]')!;
      btn.click();
      const menu = m.host.querySelector<HTMLElement>('[role="dialog"][aria-label="List styles and numbering"]')!;
      expect(menu.hidden).toBe(false);
      expect(btn.getAttribute("aria-expanded")).toBe("true");
      for (const b of Array.from(menu.querySelectorAll("button"))) expect(b.getAttribute("aria-label") || b.textContent).toBeTruthy();
      Array.from(menu.querySelectorAll("button")).find((b) => b.getAttribute("aria-label") === "Numbers: A.")!.click();
      expect(menu.hidden).toBe(true);
      const out = parse(f.read(await m.ed.getBytes()));
      const items = Array.from(out.querySelectorAll("li"));
      expect(items.map((li) => li.textContent)).toEqual(["one", "two", "three"]);
      const shown = items.map((li) => li.style.listStyleType.replace(/["']/g, "").trim() || li.getAttribute("data-rdoc-ltext"));
      if (f.name === "odt") expect(out.querySelector("ol")!.getAttribute("data-rdoc-lfmt")).toBe("upperLetter");
      else if (f.name === "doc") expect(shown).toEqual(["A.", "B.", "C."]);
      else expect(strFromU8(unzipSync(await m.ed.getBytes())["word/numbering.xml"]!)).toContain('<w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1."/>');
      m.done();
    });

    it(`demotes with Tab and promotes with Shift+Tab at the start of an item in ${f.name}`, async () => {
      const m = mount(f);
      const li = m.caretAt("two");
      li.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true, cancelable: true }));
      expect(li.parentElement!.closest("li")?.firstChild?.textContent).toBe("one");
      let out = parse(f.read(await m.ed.getBytes()));
      // A .doc reads back flat, its level on each item.
      const nested = (o: HTMLElement) => f.name === "doc" ? Array.from(o.querySelectorAll("li")).filter((x) => x.getAttribute("data-doc-ilvl") === "1").map((x) => x.textContent) : Array.from(o.querySelectorAll("li li")).map((x) => x.textContent);
      expect(nested(out)).toEqual(["two"]);
      m.caretAt("two");
      li.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", shiftKey: true, bubbles: true, cancelable: true }));
      expect(li.parentElement!.closest("li")).toBeNull();
      out = parse(f.read(await m.ed.getBytes()));
      expect(nested(out)).toEqual([]);
      // Not at the start: Tab is a tab, the item stays.
      const three = m.caretAt("three", 2);
      three.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true, cancelable: true }));
      expect(three.parentElement!.closest("li")).toBeNull();
      m.done();
    });
  }

  it("offers every preset in the menu", () => {
    const m = mount(FORMATS[0]);
    const swatches = m.host.querySelectorAll(".docxedit-list-swatch");
    expect(swatches.length).toBe(LIST_PRESETS.length);
    m.done();
  });
});
