import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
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
afterEach(() => vi.restoreAllMocks());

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
const FORMATS = [
  { name: "docx", open: (h: HTMLElement) => createDocxEditor(h, DOCX), read: (b: Uint8Array) => createDocxAdapter(b).read() as RichDoc },
  { name: "odt", open: (h: HTMLElement) => createOdtEditor(h, ODT), read: (b: Uint8Array) => createOdtAdapter(b).read() as RichDoc },
  { name: "doc", open: (h: HTMLElement) => createDocEditor(h, htmlToDoc("<p>Body text</p>")), read: (b: Uint8Array) => createDocAdapter(b).read() as RichDoc },
] as const;

function mount(f: (typeof FORMATS)[number]) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = f.open(host);
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  doc.innerHTML = '<p>See <a href="https://example.com/">the site</a> here.</p><p><a class="docx-bookmark" data-rdoc-bm="Spot" data-rdoc-bm-id="1" contenteditable="false"></a><a class="docx-bookmark-end" data-rdoc-bm-end="Spot" data-rdoc-bm-id="1" contenteditable="false"></a>Target <a href="#Spot">back</a></p>';
  doc.dispatchEvent(new Event("input", { bubbles: true }));
  const caretIn = (a: HTMLElement) => {
    const r = document.createRange();
    r.setStart(a.firstChild!, 2);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    document.dispatchEvent(new Event("selectionchange"));
  };
  const bar = host.querySelector<HTMLElement>(".rdoc-linkbar")!;
  const barBtn = (label: string) => Array.from(bar.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === label)!;
  const dialog = host.querySelector<HTMLElement>(".docxedit-link")!;
  const dlgBtn = (text: string) => Array.from(dialog.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.textContent === text)!;
  const done = () => { ed.destroy(); host.remove(); };
  return { ed, host, doc, caretIn, bar, barBtn, dialog, dlgBtn, done };
}

describe.each(FORMATS)("link bar ($name)", (f) => {
  it("opens, edits and removes a link, kept on save", { timeout: 30000 }, async () => {
    const m = mount(f);
    const web = m.doc.querySelector<HTMLAnchorElement>('a[href^="https"]')!;
    m.caretIn(web);
    expect(m.bar.hidden).toBe(false);
    expect(m.bar.querySelector(".rdoc-bar-label")!.textContent).toBe("https://example.com/");
    const open = vi.spyOn(window, "open").mockImplementation(() => null);
    m.barBtn("Open link").click();
    expect(open).toHaveBeenCalledWith("https://example.com/", "_blank", "noopener,noreferrer");
    // Edit in place: the text stays, the address changes.
    m.caretIn(web);
    m.barBtn("Edit link").click();
    expect(m.dialog.querySelector(".docxedit-dialog-title")!.textContent).toBe("Edit link");
    const url = m.dialog.querySelector<HTMLInputElement>('input[type="text"]')!;
    expect(url.value).toBe("https://example.com/");
    url.value = "https://example.org/x";
    m.dlgBtn("Apply").click();
    expect(web.getAttribute("href")).toBe("https://example.org/x");
    expect(web.textContent).toBe("the site");
    let back = new DOMParser().parseFromString(f.read(await m.ed.getBytes()).body, "text/html");
    expect(back.querySelector('a[href="https://example.org/x"]')?.textContent).toBe("the site");
    // Remove: the text stays, the link goes.
    m.caretIn(web);
    m.barBtn("Remove link").click();
    expect(m.doc.querySelector('a[href^="https"]')).toBeNull();
    expect(m.doc.textContent).toContain("See the site here.");
    back = new DOMParser().parseFromString(f.read(await m.ed.getBytes()).body, "text/html");
    expect(back.querySelector('a[href^="https"]')).toBeNull();
    m.done();
  });

  it("goes to an internal link's bookmark and renames or deletes the bookmark", { timeout: 30000 }, async () => {
    const m = mount(f);
    const inner = m.doc.querySelector<HTMLAnchorElement>('a[href="#Spot"]')!;
    const bm = m.doc.querySelector<HTMLElement>(".docx-bookmark")!;
    bm.scrollIntoView = vi.fn();
    m.caretIn(inner);
    m.barBtn("Go to").click();
    expect(bm.scrollIntoView).toHaveBeenCalled();
    expect(getSelection()!.getRangeAt(0).startContainer).toBe(bm.parentNode);
    // The link dialog lists the bookmark; renaming it carries the link along.
    m.caretIn(inner);
    m.barBtn("Edit link").click();
    const sel = m.dialog.querySelector("select")!;
    expect(sel.selectedOptions[0]!.textContent).toBe("Spot");
    m.dlgBtn("Rename").click();
    await Promise.resolve();
    const ask = m.host.querySelector<HTMLElement>(".rdoc-ask")!;
    ask.querySelector("input")!.value = "Place";
    Array.from(ask.querySelectorAll("button")).find((b) => b.textContent === "Apply")!.click();
    await new Promise((r) => setTimeout(r, 0));
    expect(bm.getAttribute("data-rdoc-bm")).toBe("Place");
    expect(m.doc.querySelector(".docx-bookmark-end")!.getAttribute("data-rdoc-bm-end")).toBe("Place");
    expect(inner.getAttribute("href")).toBe("#Place");
    const back = new DOMParser().parseFromString(f.read(await m.ed.getBytes()).body, "text/html");
    expect(back.querySelector('[data-rdoc-bm="Place"]')).not.toBeNull();
    m.dlgBtn("Delete bookmark").click();
    expect(m.doc.querySelector(".docx-bookmark, .docx-bookmark-end")).toBeNull();
    m.done();
  });
});
