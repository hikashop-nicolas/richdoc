import { beforeAll, describe, expect, it, vi } from "vitest";

vi.setConfig({ testTimeout: 30000 }); // mounts are slow when the suite runs in parallel
import { strToU8, zipSync } from "fflate";
import { createDocxEditor } from "../../../adapters/docx/index";
import { createOdtEditor } from "../../../adapters/odt/index";

beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  const zero = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zero;
  const d = document as unknown as { execCommand?: unknown };
  d.execCommand ??= () => false; // jsdom has none
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const docx = (body: string) => zipSync({
  "[Content_Types].xml": strToU8('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
});
const PARA = "<w:p><w:r><w:t>one two three</w:t></w:r></w:p>";

const ODT_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"';
const ODT = zipSync({
  mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${ODT_NS}><office:body><office:text><text:p>one two three</text:p></office:text></office:body></office:document-content>`),
});

export function mount(body = PARA, odt = false) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = odt ? createOdtEditor(host, ODT) : createDocxEditor(host, docx(body));
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  const select = (word: string, collapse = false) => {
    const walker = document.createTreeWalker(doc, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const i = n.textContent!.indexOf(word);
      if (i < 0) continue;
      const r = document.createRange();
      r.setStart(n, i);
      r.setEnd(n, collapse ? i : i + word.length);
      getSelection()!.removeAllRanges();
      getSelection()!.addRange(r);
      return;
    }
    throw new Error(`no ${word}`);
  };
  const btn = (label: string) => host.querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
  const key = (k: string, o: KeyboardEventInit = {}) => {
    const n = getSelection()!.anchorNode!;
    const el = (n.nodeType === 3 ? n.parentElement : n) as HTMLElement;
    const e = new KeyboardEvent("keydown", { key: k, bubbles: true, cancelable: true, ...o });
    el.dispatchEvent(e);
    return e.defaultPrevented;
  };
  return { host, ed, doc, select, btn, key, done: () => { ed.destroy(); host.remove(); } };
}

describe("clear formatting", () => {
  it("keeps links and puts the paragraph back to Normal", () => {
    const m = mount();
    const p = m.doc.querySelector("p")!;
    p.innerHTML = 'one <a href="https://example.com/">two</a> <span data-rdoc-cstyle="Strong">three</span>';
    p.setAttribute("data-rdoc-style", "Quote");
    p.style.textAlign = "center";
    p.style.marginLeft = "48px";
    m.select("two");
    const r = getSelection()!.getRangeAt(0);
    r.setStart(p, 0);
    r.setEnd(p, p.childNodes.length);
    m.btn("Clear formatting").click();
    expect(m.doc.querySelector("a")?.textContent).toBe("two");
    expect(p.hasAttribute("data-rdoc-style")).toBe(false);
    expect(p.getAttribute("style") ?? "").toBe("");
    expect(m.doc.querySelector("[data-rdoc-cstyle]")).toBeNull();
    m.done();
  });
});

describe("paragraph styles", () => {
  const styleSel = (m: ReturnType<typeof mount>) => m.host.querySelector<HTMLSelectElement>('select[aria-label="Paragraph style"]')!;
  const pick = (sel: HTMLSelectElement, v: string) => { sel.value = v; sel.dispatchEvent(new Event("change")); };

  it("offers Heading 4-6, Title, Subtitle and Quote", () => {
    const m = mount();
    const vals = Array.from(styleSel(m).options).map((o) => o.value);
    for (const v of ["H4", "H5", "H6", "b:Title", "b:Subtitle", "b:Quote"]) expect(vals).toContain(v);
    m.done();
  });

  it("applies a built-in Title as a saved named style, with Normal after it", async () => {
    const m = mount();
    m.select("two", true);
    pick(styleSel(m), "b:Title");
    const p = m.doc.querySelector("p")!;
    expect(p.getAttribute("data-rdoc-style")).toBe("Title");
    const { unzipSync, strFromU8 } = await import("fflate");
    const files = unzipSync(await m.ed.getBytes());
    const styles = strFromU8(files["word/styles.xml"]!);
    expect(styles).toMatch(/w:styleId="Title"/);
    expect(styles).toMatch(/<w:name w:val="Title"\/>/);
    expect(strFromU8(files["word/document.xml"]!)).toMatch(/<w:pStyle w:val="Title"\/>/);
    // Title shows once: now under the document styles.
    expect(Array.from(styleSel(m).options).find((o) => o.value === "b:Title")!.hidden).toBe(true);
    m.done();
  });

  it("updates a style to match the paragraph and can rename it", async () => {
    const m = mount();
    m.select("two", true);
    pick(styleSel(m), "b:Quote");
    const p = m.doc.querySelector("p")!;
    p.style.textAlign = "center";
    m.select("two", true);
    pick(styleSel(m), "__updatepara__");
    expect(p.style.textAlign).toBe("");
    m.select("two", true);
    pick(styleSel(m), "__editpara__");
    const name = m.host.querySelector<HTMLInputElement>('input[aria-label="Style name"]')!;
    expect(name.disabled).toBe(false);
    name.value = "Pull quote";
    name.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    const { unzipSync, strFromU8 } = await import("fflate");
    const styles = strFromU8(unzipSync(await m.ed.getBytes())["word/styles.xml"]!);
    expect(styles).toMatch(/<w:name w:val="Pull quote"\/>/);
    expect(styles).toMatch(/w:styleId="Quote"[\s\S]*<w:jc w:val="center"\/>/);
    m.done();
  });
});

describe("paragraph popover", () => {
  const openPop = (m: ReturnType<typeof mount>) => {
    m.select("two", true);
    m.btn("Line spacing").click();
    const item = Array.from(m.host.querySelectorAll<HTMLButtonElement>(".docxedit-menu-item")).find((b) => b.textContent === "Paragraph…")!;
    item.click();
    const pop = m.host.querySelector<HTMLElement>(".docxedit-para-pop")!;
    expect(pop.hidden).toBe(false);
    const field = (label: string) => Array.from(pop.querySelectorAll("label")).find((l) => l.textContent!.startsWith(label))!.querySelector<HTMLInputElement & HTMLSelectElement>("input, select")!;
    return { pop, field };
  };
  const set = (el: HTMLInputElement | HTMLSelectElement, v: string | boolean) => {
    if (typeof v === "boolean") (el as HTMLInputElement).checked = v; else el.value = v;
    el.dispatchEvent(new Event("change"));
  };

  it("saves hanging and right indents, exact line height and the flow flags (docx)", async () => {
    const m = mount();
    const { pop, field } = openPop(m);
    set(field("Left (cm)"), "2");
    set(field("Right (cm)"), "1");
    set(field("Special"), "hanging");
    set(field("By (cm)"), "0.5");
    set(field("Before (pt)"), "6");
    set(field("Line spacing"), "exact");
    set(field("At"), "18");
    set(field("Keep with next"), true);
    set(field("Widow and orphan control"), false);
    set(field("Page break before"), true);
    Array.from(pop.querySelectorAll("button")).find((b) => b.textContent === "Apply")!.click();
    expect(pop.hidden).toBe(true);
    const p = m.doc.querySelector("p")!;
    expect(p.style.textIndent).toMatch(/^-/);
    const { unzipSync, strFromU8 } = await import("fflate");
    const xml = strFromU8(unzipSync(await m.ed.getBytes())["word/document.xml"]!);
    expect(xml).toMatch(/<w:keepNext\/>/);
    expect(xml).toMatch(/<w:pageBreakBefore\/>/);
    expect(xml).toMatch(/<w:widowControl w:val="0"\/>/);
    expect(xml).toMatch(/<w:spacing w:before="120" w:line="360" w:lineRule="exact"\/>/);
    expect(xml).toMatch(/<w:ind w:left="1134" w:right="567" w:hanging="28[34]"\/>/);
    m.done();
  });

  it("saves first line, at-least line height and keep flags (odt)", async () => {
    const m = mount(PARA, true);
    const { pop, field } = openPop(m);
    set(field("Special"), "first");
    set(field("By (cm)"), "1");
    set(field("Line spacing"), "atLeast");
    set(field("At"), "15");
    set(field("Keep lines together"), true);
    Array.from(pop.querySelectorAll("button")).find((b) => b.textContent === "Apply")!.click();
    const { unzipSync, strFromU8 } = await import("fflate");
    const xml = strFromU8(unzipSync(await m.ed.getBytes())["content.xml"]!);
    expect(xml).toMatch(/fo:text-indent="1cm"/);
    expect(xml).toMatch(/style:line-height-at-least="0\.529cm"/);
    expect(xml).toMatch(/fo:keep-together="always"/);
    m.done();
  });

  it("reopens with the paragraph's values", () => {
    const m = mount();
    const p = m.doc.querySelector("p")!;
    p.style.textIndent = "48px";
    p.style.lineHeight = "1.3";
    const { field } = openPop(m);
    expect(field("Special").value).toBe("first");
    expect(field("By (cm)").value).toBe("1.27");
    expect(field("Line spacing").value).toBe("multiple");
    expect(field("At").value).toBe("1.3");
    m.done();
  });
});

describe("text options", () => {
  it("changes case on the selection", () => {
    const m = mount();
    m.select("two three");
    m.btn("More text options").click();
    const pop = m.host.querySelector<HTMLElement>(".docxedit-text-pop")!;
    expect(pop.hidden).toBe(false);
    Array.from(pop.querySelectorAll("button")).find((b) => b.textContent === "Capitalize Each Word")!.click();
    expect(m.doc.querySelector("p")!.textContent).toBe("one Two Three");
    m.done();
  });

  it("saves underline style, double strike, hidden and spacing (docx and odt)", async () => {
    const { unzipSync, strFromU8 } = await import("fflate");
    for (const odt of [false, true]) {
      const m = mount(PARA, odt);
      m.select("two");
      m.btn("More text options").click();
      const pop = m.host.querySelector<HTMLElement>(".docxedit-text-pop")!;
      const field = (label: string) => Array.from(pop.querySelectorAll("label")).find((l) => l.textContent!.startsWith(label))!.querySelector<HTMLInputElement & HTMLSelectElement>("input, select")!;
      field("Underline").value = "double";
      field("Spacing (pt)").value = "2";
      field("Double strikethrough").checked = true;
      Array.from(pop.querySelectorAll("button")).find((b) => b.textContent === "Apply")!.click();
      m.select("three");
      m.btn("More text options").click();
      field("Hidden").checked = true;
      Array.from(pop.querySelectorAll("button")).find((b) => b.textContent === "Apply")!.click();
      const files = unzipSync(await m.ed.getBytes());
      if (!odt) {
        const xml = strFromU8(files["word/document.xml"]!);
        expect(xml).toMatch(/<w:dstrike\/>[\s\S]*<w:spacing w:val="40"\/>[\s\S]*<w:u w:val="double"\/>[\s\S]*two/);
        expect(xml).toMatch(/<w:vanish\/>[\s\S]*three/);
      } else {
        const xml = strFromU8(files["content.xml"]!);
        expect(xml).toMatch(/style:text-underline-type="double"/);
        expect(xml).toMatch(/style:text-line-through-type="double"/);
        expect(xml).toMatch(/fo:letter-spacing="2pt"/);
        expect(xml).toMatch(/text:display="none"/);
      }
      m.done();
    }
  });

  it("takes a typed font size such as 10.5", () => {
    const m = mount();
    m.select("two");
    const size = m.host.querySelector<HTMLInputElement>('input[aria-label="Size"]')!;
    size.dispatchEvent(new Event("focus"));
    size.value = "10.5";
    size.dispatchEvent(new Event("change"));
    expect(m.doc.querySelector<HTMLElement>("span[style*='font-size']")!.style.fontSize).toBe("10.5pt");
    m.done();
  });

  it("gives a size chosen with only a caret to what is typed next", () => {
    const m = mount();
    const d = document as unknown as { execCommand: (c: string, u?: boolean, v?: string) => boolean };
    const orig = d.execCommand, calls: string[] = [];
    d.execCommand = (c, _u, v) => { calls.push(`${c}:${v}`); return true; };
    try {
      m.select("two");
      getSelection()!.collapseToEnd();
      const size = m.host.querySelector<HTMLInputElement>('input[aria-label="Size"]')!;
      size.dispatchEvent(new Event("focus"));
      size.value = "24";
      size.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
      size.dispatchEvent(new Event("change")); // the box reports it again when left
      expect(calls.filter((c) => c.startsWith("fontSize"))).toEqual(["fontSize:7"]);
      expect(size.value).toBe("24");
      // What the browser then makes of the typing.
      const span = document.createElement("span");
      span.setAttribute("style", "font-size: xxx-large");
      span.textContent = "new";
      getSelection()!.getRangeAt(0).insertNode(span);
      m.doc.dispatchEvent(new Event("input", { bubbles: true }));
      expect(span.style.fontSize).toBe("24pt");
    } finally {
      d.execCommand = orig;
      m.done();
    }
  });

  it("applies a size picked from the list, the same one twice too", () => {
    const m = mount();
    const list = m.host.querySelector<HTMLSelectElement>('select[aria-label="Size"]')!;
    expect(list.previousElementSibling).toBe(m.host.querySelector('input[aria-label="Size"]')); // beside its box
    for (const word of ["one", "two"]) {
      m.select(word);
      list.dispatchEvent(new Event("focus"));
      list.value = "24";
      list.dispatchEvent(new Event("change"));
    }
    expect(Array.from(m.doc.querySelectorAll<HTMLElement>("span[style*='font-size']"), (e) => [e.textContent, e.style.fontSize])).toEqual([["one", "24pt"], ["two", "24pt"]]);
    expect(m.host.querySelector<HTMLInputElement>('input[aria-label="Size"]')!.value).toBe("24");
    m.done();
  });
});

describe("Word shortcuts", () => {
  it("binds line spacing, Normal, headings 4-6, sub/superscript, case, repeat and save", () => {
    let saved = 0;
    const host = document.createElement("div");
    document.body.appendChild(host);
    const calls: string[] = [];
    const d = document as unknown as { execCommand: (c: string, u?: boolean, v?: string) => boolean };
    const orig = d.execCommand;
    d.execCommand = (c: string, _u?: boolean, v?: string) => { calls.push(v ? `${c}:${v}` : c); return true; };
    const ed = createDocxEditor(host, docx(PARA), { onSave: () => saved++ });
    try {
      const doc = host.querySelector(".docxedit-doc") as HTMLElement;
      const p = doc.querySelector("p")!;
      const sel = (a: number, b: number) => { const r = document.createRange(); r.setStart(p.firstChild!, a); r.setEnd(p.firstChild!, b); getSelection()!.removeAllRanges(); getSelection()!.addRange(r); };
      const key = (k: string, o: KeyboardEventInit = {}) => { const e = new KeyboardEvent("keydown", { key: k, bubbles: true, cancelable: true, ...o }); p.dispatchEvent(e); return e.defaultPrevented; };
      sel(0, 3);
      expect(key("5", { ctrlKey: true })).toBe(true);
      expect(p.style.lineHeight).toBe("1.5");
      expect(key("2", { ctrlKey: true })).toBe(true);
      expect(p.style.lineHeight).toBe("2");
      calls.length = 0;
      key("4", { ctrlKey: true, altKey: true });
      key("=", { ctrlKey: true });
      key("+", { ctrlKey: true, shiftKey: true });
      key("N", { ctrlKey: true, shiftKey: true });
      expect(calls).toEqual(["formatBlock:H4", "subscript", "superscript", "formatBlock:P"]);
      calls.length = 0;
      key("F4");
      expect(calls).toEqual(["formatBlock:P"]); // repeat the last command
      sel(4, 7);
      key("F3", { shiftKey: true });
      expect(p.textContent).toBe("one TWO three");
      expect(key("s", { ctrlKey: true })).toBe(true);
      expect(saved).toBe(1);
      key(" ", { ctrlKey: true });
      expect(calls).toContain("removeFormat");
    } finally {
      d.execCommand = orig;
      ed.destroy();
      host.remove();
    }
  });
});

describe("lists", () => {
  const LIST = '<ul><li style="margin-left:38px">a</li><li style="margin-left:38px">b<ul><li style="margin-left:57px">b1</li></ul></li><li style="margin-left:38px">c</li><li style="margin-left:38px">d</li></ul>';
  const withList = () => {
    const m = mount();
    m.doc.innerHTML = LIST;
    return m;
  };
  it("Tab lines a demoted item up with the existing level-2 items", () => {
    const m = withList();
    m.select("c", true);
    m.key("Tab");
    const c = Array.from(m.doc.querySelectorAll("li")).find((l) => l.firstChild?.textContent === "c")!;
    expect(c.parentElement!.parentElement!.tagName).toBe("LI");
    expect(c.style.marginLeft).toBe("57px");
    m.done();
  });
  it("Enter on an empty nested item promotes it one level", () => {
    const m = withList();
    const b1 = Array.from(m.doc.querySelectorAll("li")).find((l) => l.textContent === "b1")!;
    b1.innerHTML = "<br>";
    const r = document.createRange();
    r.setStart(b1, 0);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    const e = new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true });
    b1.dispatchEvent(e);
    expect(e.defaultPrevented).toBe(true);
    expect(b1.parentElement).toBe(m.doc.querySelector("ul"));
    expect(b1.style.marginLeft).toBe("38px");
    m.done();
  });
  it("defines a custom bullet from the list menu", () => {
    const m = withList();
    m.select("a", true);
    m.btn("List styles and numbering").click();
    const text = m.host.querySelector<HTMLInputElement>('input[aria-label="Symbol or label (%1 = number)"]')!;
    text.value = "→";
    text.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(m.doc.querySelector("ul")!.getAttribute("data-rdoc-ltext")).toBe("→");
    m.done();
  });
});

describe("table picker", () => {
  const openPicker = (m: ReturnType<typeof mount>) => {
    m.select("two", true);
    m.btn("Insert").dispatchEvent(new MouseEvent("mousedown", { bubbles: true }));
    m.btn("Insert").click();
    Array.from(m.host.querySelectorAll<HTMLButtonElement>(".docxedit-insert-item")).find((b) => b.textContent === "Table")!.click();
    return m.host.querySelector<HTMLElement>(".docxedit-table-picker")!;
  };
  it("inserts any size from the fields, and by keyboard", () => {
    const m = mount();
    const picker = openPicker(m);
    expect(picker.hidden).toBe(false);
    const field = (l: string) => Array.from(picker.querySelectorAll("label")).find((x) => x.textContent!.startsWith(l))!.querySelector("input")!;
    field("Columns").value = "12";
    field("Rows").value = "3";
    Array.from(picker.querySelectorAll("button")).find((b) => b.textContent === "Insert")!.click();
    let table = m.doc.querySelector("table")!;
    expect(table.rows.length).toBe(3);
    expect(table.rows[0]!.cells.length).toBe(12);
    table.remove();
    const p2 = openPicker(m);
    const grid = p2.querySelector<HTMLElement>(".docxedit-table-grid")!;
    for (const k of ["ArrowRight", "ArrowRight", "ArrowDown", "Enter"]) grid.dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true }));
    table = m.doc.querySelector("table")!;
    expect(table.rows.length).toBe(2);
    expect(table.rows[0]!.cells.length).toBe(3);
    m.done();
  });
  it("nests the table when the caret is in a cell", () => {
    const m = mount();
    const p = openPicker(m);
    Array.from(p.querySelectorAll("button")).find((b) => b.textContent === "Insert")!.click();
    const cell = m.doc.querySelector<HTMLElement>(".docx-cell")!;
    const r = document.createRange();
    r.setStart(cell, 0);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    m.btn("Insert").dispatchEvent(new MouseEvent("mousedown", { bubbles: true }));
    m.btn("Insert").click();
    Array.from(m.host.querySelectorAll<HTMLButtonElement>(".docxedit-insert-item")).find((b) => b.textContent === "Table")!.click();
    Array.from(p.querySelectorAll("button")).find((b) => b.textContent === "Insert")!.click();
    expect(cell.querySelector("table")).toBeTruthy();
    m.done();
  });
});

describe("misc tools", () => {
  it("inserts a tab from the Insert menu, at the caret and at the start of a list item", () => {
    const m = mount();
    const insertTab = (text: string) => {
      m.select(text, true);
      getSelection()!.getRangeAt(0).collapse(true);
      m.btn("Insert").dispatchEvent(new MouseEvent("mousedown", { bubbles: true }));
      m.btn("Insert").click();
      Array.from(m.host.querySelectorAll<HTMLButtonElement>(".docxedit-insert-item")).find((b) => b.textContent === "Tab")!.click();
    };
    const p = m.doc.querySelector("p")!;
    p.innerHTML = "before after";
    insertTab("after");
    expect(p.textContent).toBe("before \tafter");
    expect(p.querySelector("[data-docx-tab]")).toBeTruthy();
    p.insertAdjacentHTML("afterend", "<ul><li>first</li><li>entry</li></ul>");
    insertTab("entry");
    const li = m.doc.querySelectorAll("li")[1]!;
    expect(li.textContent).toBe("\tentry");
    expect(li.parentElement!.parentElement!.tagName).not.toBe("LI"); // the Tab key would have demoted it
    m.done();
  });
  it("format painter copies the caret's formatting onto the next selection", () => {
    const m = mount();
    const p = m.doc.querySelector("p")!;
    p.innerHTML = 'one <span style="color: rgb(255, 0, 0); font-style: italic">two</span> three';
    m.select("two", true);
    const r = getSelection()!.getRangeAt(0);
    r.setStart(p.querySelector("span")!.firstChild!, 1);
    r.collapse(true);
    const painter = m.btn("Format painter (double click to keep it on)");
    painter.click();
    expect(painter.getAttribute("aria-pressed")).toBe("true");
    m.select("three");
    p.dispatchEvent(new Event("pointerup", { bubbles: true }));
    return new Promise<void>((done) => setTimeout(() => {
      const span = Array.from(m.doc.querySelectorAll<HTMLElement>("span")).find((s) => s.textContent === "three")!;
      expect(span.style.color).toBe("rgb(255, 0, 0)");
      expect(span.style.fontStyle).toBe("italic");
      expect(painter.getAttribute("aria-pressed")).toBe("false");
      m.done();
      done();
    }, 10));
  });

  it("has a clipboard menu and a Delete on the form field bar", () => {
    const m = mount();
    m.btn("Cut, copy and paste").click();
    const labels = Array.from(m.host.querySelectorAll('[role="menu"][aria-label="Cut, copy and paste"] button')).map((b) => b.textContent);
    expect(labels).toEqual(["Cut", "Copy", "Paste", "Paste as plain text"]);
    expect(m.host.querySelector('.rdoc-fieldbar button[aria-label="Delete field"]')).toBeTruthy();
    m.done();
  });

  it("does not show underline as on inside a tracked insertion", () => {
    const m = mount();
    const p = m.doc.querySelector("p")!;
    p.innerHTML = 'one <span class="docx-ins">two</span> three';
    const d = document as unknown as { queryCommandState?: (c: string) => boolean };
    const orig = d.queryCommandState;
    d.queryCommandState = (c: string) => c === "underline";
    try {
      m.select("two", true);
      document.dispatchEvent(new Event("selectionchange"));
      return new Promise<void>((done) => setTimeout(() => {
        expect(m.btn("Underline (Ctrl+U)").classList.contains("is-on")).toBe(false);
        d.queryCommandState = orig;
        m.done();
        done();
      }, 40));
    } catch (e) { d.queryCommandState = orig; throw e; }
  });
});

describe("phone layout", () => {
  it("folds the style pickers behind a Styles button and hides contextual bars under toolbar menus", async () => {
    const m = mount();
    const btn = m.host.querySelector<HTMLButtonElement>(".rdoc-styles-btn")!;
    const pickers = m.host.querySelector<HTMLElement>(".rdoc-style-pickers")!;
    expect(pickers.querySelectorAll("select").length).toBe(2);
    btn.click();
    expect(pickers.classList.contains("is-open")).toBe(true);
    expect(btn.getAttribute("aria-expanded")).toBe("true");
    document.body.click();
    expect(pickers.classList.contains("is-open")).toBe(false);
    const wrap = m.host.querySelector<HTMLElement>(".docxedit-wrap") ?? m.host.firstElementChild as HTMLElement;
    m.btn("Line spacing").click();
    await new Promise((r) => setTimeout(r, 0));
    expect(m.host.querySelector(".rdoc-tbmenu-open")).toBeTruthy();
    expect(wrap).toBeTruthy();
    m.done();
  });
});

describe("toolbar keyboard", () => {
  it("is one Tab stop with arrow keys, reached by Alt+F10 and left by Escape", async () => {
    const m = mount();
    await new Promise((r) => setTimeout(r, 0)); // the editor adds print / find / assist after the toolbar
    const tb = m.host.querySelector<HTMLElement>(".docxedit-toolbar")!;
    const stops = Array.from(tb.querySelectorAll<HTMLElement>("button, select, input")).filter((e) => e.tabIndex === 0);
    expect(stops.length).toBe(1);
    m.select("two", true);
    m.key("F10", { altKey: true });
    const first = document.activeElement as HTMLElement;
    expect(tb.contains(first)).toBe(true);
    first.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true, cancelable: true }));
    expect(document.activeElement).not.toBe(first);
    expect((document.activeElement as HTMLElement).tabIndex).toBe(0);
    (document.activeElement as HTMLElement).dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
    expect(m.doc.contains(getSelection()!.anchorNode)).toBe(true);
    m.done();
  });
  it("labels the colour split buttons and closes the comment dialog with Escape", () => {
    const m = mount();
    expect(m.host.querySelector('button[aria-label="None"]')).toBeNull();
    // Removing a highlight or shading is the "No colour" entry of its menu, not a button of its own.
    expect(m.btn("Remove highlight")).toBeNull();
    expect(m.btn("Remove paragraph shading")).toBeNull();
    for (const name of ["Text colour", "Highlight", "Paragraph shading"]) {
      expect(m.btn(name)).toBeTruthy();
      expect(m.btn(`${name}: choose colour`)?.getAttribute("aria-haspopup")).toBe("dialog");
    }
    const overlay = Array.from(m.host.querySelectorAll<HTMLElement>(".docxedit-dialog-overlay")).find((o) => o.querySelector(".docxedit-dialog-title")?.textContent === "Add comment")!;
    overlay.hidden = false;
    overlay.querySelector("textarea")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
    expect(overlay.hidden).toBe(true);
    m.done();
  });
});
