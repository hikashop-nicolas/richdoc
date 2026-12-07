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

const tick = () => new Promise((r) => setTimeout(r, 0));

async function mount(f: (typeof FORMATS)[number]) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = f.open(host);
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  const p = doc.querySelector("p")!;
  const r = document.createRange();
  r.setStart(p.firstChild!, 4);
  r.collapse(true);
  getSelection()!.removeAllRanges();
  getSelection()!.addRange(r);
  const menu = host.querySelector<HTMLElement>(".docxedit-insert-menu")!;
  Array.from(menu.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === "Footnote")!.click();
  host.querySelector<HTMLTextAreaElement>(".docxedit-noteinsert textarea")!.value = "The note";
  Array.from(host.querySelectorAll<HTMLButtonElement>(".docxedit-noteinsert button")).find((b) => b.textContent === "Insert")!.click();
  await tick();
  const bar = host.querySelector<HTMLElement>(".rdoc-notebar")!;
  const btn = (label: string) => Array.from(bar.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === label)!;
  const ref = () => doc.querySelector<HTMLElement>(".docx-fnref");
  const done = () => { ed.destroy(); host.remove(); };
  return { ed, host, doc, bar, btn, ref, done };
}

describe.each(FORMATS)("note bar ($name)", (f) => {
  it("goes to the note and back, from the reference and the note", { timeout: 30000 }, async () => {
    const m = await mount(f);
    // The caret is in the new note: the bar offers the way back.
    document.dispatchEvent(new Event("selectionchange"));
    expect(m.bar.hidden).toBe(false);
    expect(m.btn("Back to reference").hidden).toBe(false);
    m.btn("Back to reference").click();
    const sel = getSelection()!;
    expect(m.doc.contains(sel.anchorNode)).toBe(true);
    m.ref()!.click();
    expect(m.btn("Go to note").hidden).toBe(false);
    m.btn("Go to note").click();
    expect(sel.anchorNode && (sel.anchorNode.nodeType === 1 ? sel.anchorNode as Element : sel.anchorNode.parentElement)!.closest(".docxedit-note")?.textContent).toBe("The note");
    m.done();
  });

  it("converts a footnote to an endnote and keeps it on save", { timeout: 30000 }, async () => {
    const m = await mount(f);
    m.ref()!.click();
    expect(m.btn("Convert to endnote")).toBeTruthy();
    m.btn("Convert to endnote").click();
    expect(m.ref()!.getAttribute("data-fn-kind")).toBe("endnote");
    expect(m.btn("Convert to footnote")).toBeTruthy();
    const back = f.read(await m.ed.getBytes());
    expect(back.body).toContain('data-fn-kind="endnote"');
    expect(back.body).not.toContain('data-fn-kind="footnote"');
    expect((back.notes ?? []).map((n) => [n.kind, n.html.replace(/<[^>]+>/g, "").trim()])).toEqual([["endnote", "The note"]]);
    m.done();
  });

  it("stays on a note converted from inside it, and through a relayout", { timeout: 30000 }, async () => {
    const m = await mount(f);
    document.dispatchEvent(new Event("selectionchange"));
    m.btn("Convert to endnote").click();
    document.dispatchEvent(new Event("selectionchange"));
    expect(m.bar.hidden).toBe(false);
    expect(m.btn("Back to reference").hidden).toBe(false);
    // The pages take the note out for a moment while they lay out again.
    const note = m.host.querySelector<HTMLElement>(".docxedit-note")!;
    const parent = note.parentNode!, next = note.nextSibling;
    note.remove();
    m.host.querySelector(".docxedit-wrap, .docxedit")?.dispatchEvent(new Event("scroll"));
    m.bar.parentElement!.dispatchEvent(new Event("scroll"));
    expect(m.bar.hidden).toBe(false);
    parent.insertBefore(note, next);
    m.done();
  });

  it("deletes a note from its reference", { timeout: 30000 }, async () => {
    const m = await mount(f);
    m.ref()!.click();
    m.btn("Delete note").click();
    expect(m.ref()).toBeNull();
    expect(m.bar.hidden).toBe(true);
    const back = f.read(await m.ed.getBytes());
    expect(back.body).not.toContain("docx-fnref");
    expect(back.notes ?? []).toEqual([]);
    m.done();
  });
});
