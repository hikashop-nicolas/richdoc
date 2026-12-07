import { beforeAll, describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { createDocxEditor } from "../../../adapters/docx/index";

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

export function mount(body = PARA) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = createDocxEditor(host, docx(body));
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
