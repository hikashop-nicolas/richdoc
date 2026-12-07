import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createDocxEditor } from "../../../adapters/docx/index";

const rect = (top: number, bottom: number) => ({ x: 100, y: top, top, bottom, left: 100, right: 160, width: 60, height: bottom - top, toJSON() {} }) as DOMRect;
let selRect = rect(100, 120);
beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  Range.prototype.getBoundingClientRect = () => selRect;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});
const realMM = window.matchMedia;
afterEach(() => { window.matchMedia = realMM; vi.useRealTimers(); });

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const DOCX = zipSync({
  "[Content_Types].xml": strToU8("<Types/>"),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>hello world</w:t></w:r></w:p></w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
});

function mount(coarse: boolean) {
  window.matchMedia = ((q: string) => ({ matches: coarse && q.includes("coarse"), media: q, addEventListener() {}, removeEventListener() {} })) as unknown as typeof window.matchMedia;
  vi.useFakeTimers();
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = createDocxEditor(host, DOCX);
  const bar = host.querySelector<HTMLElement>(".docxedit-touchbar")!;
  const select = () => {
    const tn = host.querySelector(".docxedit-doc p")!.firstChild!;
    const r = document.createRange();
    r.setStart(tn, 0);
    r.setEnd(tn, 5);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    document.dispatchEvent(new Event("selectionchange"));
    vi.advanceTimersByTime(300);
  };
  const btn = (label: string) => bar.querySelector<HTMLButtonElement>(`button[title="${label}"]`)!;
  return { host, ed, bar, select, btn, done: () => { ed.destroy(); host.remove(); } };
}

describe("touch selection bar", () => {
  it("appears below a selection on touch, clear of the handles, labelled and keyboard reachable", { timeout: 20000 }, () => {
    const m = mount(true);
    selRect = rect(100, 120);
    m.select();
    expect(m.bar.hidden).toBe(false);
    expect(m.bar.getAttribute("role")).toBe("toolbar");
    for (const b of Array.from(m.bar.querySelectorAll("button"))) expect(b.getAttribute("aria-label")).toBeTruthy();
    expect(parseFloat(m.bar.style.top)).toBeGreaterThanOrEqual(120 + 30); // below the handles
    // Near the bottom of the view: above the selection, over the OS callout.
    selRect = rect(window.innerHeight - 30, window.innerHeight - 10);
    m.select();
    expect(parseFloat(m.bar.style.top)).toBeLessThanOrEqual(window.innerHeight - 30 - 56 - 1);
    // Collapsing the selection hides it.
    getSelection()!.collapseToStart();
    document.dispatchEvent(new Event("selectionchange"));
    expect(m.bar.hidden).toBe(true);
    m.done();
  });

  it("stays away with a mouse", () => {
    const m = mount(false);
    m.select();
    expect(m.bar.hidden).toBe(true);
    m.done();
  });

  it("bolds the selection and the change saves", async () => {
    const m = mount(true);
    selRect = rect(100, 120);
    m.select();
    const calls: string[] = [];
    const ex = document.execCommand;
    document.execCommand = ((cmd: string) => {
      calls.push(cmd);
      if (cmd === "bold") {
        const r = getSelection()!.getRangeAt(0);
        const b = document.createElement("b");
        r.surroundContents(b);
      }
      return true;
    }) as typeof document.execCommand;
    try {
      m.btn("Bold").click();
      m.btn("Clear formatting").click();
    } finally { document.execCommand = ex; }
    expect(calls).toEqual(["bold", "removeFormat"]); // clearing keeps links
    vi.useRealTimers();
    const xml = strFromU8(unzipSync(await m.ed.getBytes())["word/document.xml"]!);
    expect(xml).toMatch(/<w:b\/>[\s\S]*hello/);
    m.done();
  });

  it("More opens the formatting controls and they stay open", () => {
    const m = mount(true);
    selRect = rect(100, 120);
    m.select();
    m.btn("More formatting").click(); // the same click then bubbles to the document
    vi.advanceTimersByTime(10);
    const group = m.host.querySelector<HTMLElement>(".docxedit-tb-groupmenu")!;
    const open = !group.hidden || m.host.querySelector<HTMLElement>(".docxedit-tb-slot .docxedit-tb-bold") !== null;
    expect(open).toBe(true);
    if (!group.hidden) expect(group.querySelector(".docxedit-tb-bold")).toBeTruthy();
    m.done();
  });
});
