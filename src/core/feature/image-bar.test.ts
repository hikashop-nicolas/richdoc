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

// 8x8 and 4x2 PNGs
const PNG8 = "iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAFElEQVR42mP8z8BQz0AEYBxVSF+FAP5FDvcfRYWgAAAAAElFTkSuQmCC";
const PNG42 = "iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAAASFvFNAAAAEklEQVR42mP4z8DwHwoZcDEA6w0P8WjXv3EAAAAASUVORK5CYII=";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const DOCX = zipSync({
  "[Content_Types].xml": strToU8('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>Body text</w:t></w:r></w:p></w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
});
const ODT_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const ODT = zipSync({
  mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${ODT_NS}><office:body><office:text><text:p>Body text</text:p></office:text></office:body></office:document-content>`),
});
const FORMATS = [
  { name: "docx", open: (h: HTMLElement, b: Uint8Array) => createDocxEditor(h, b), read: (b: Uint8Array) => createDocxAdapter(b).read() as RichDoc, base: DOCX },
  { name: "odt", open: (h: HTMLElement, b: Uint8Array) => createOdtEditor(h, b), read: (b: Uint8Array) => createOdtAdapter(b).read() as RichDoc, base: ODT },
  { name: "doc", open: (h: HTMLElement, b: Uint8Array) => createDocEditor(h, b), read: (b: Uint8Array) => createDocAdapter(b).read() as RichDoc, base: htmlToDoc("<p>Body text</p>") },
] as const;

/** A file of the format holding one picture, saved by the editor itself. */
async function withPicture(f: (typeof FORMATS)[number], wrap = "") {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = f.open(host, f.base);
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  doc.querySelector("p")!.insertAdjacentHTML("beforeend", `<img src="data:image/png;base64,${PNG8}" width="80" height="80"${wrap}>`);
  doc.dispatchEvent(new Event("input", { bubbles: true }));
  const bytes = await ed.getBytes();
  ed.destroy();
  host.remove();
  return bytes;
}

function mount(f: (typeof FORMATS)[number], bytes: Uint8Array) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = f.open(host, bytes);
  const img = host.querySelector<HTMLImageElement>(".docxedit-doc img")!;
  img.dispatchEvent(new MouseEvent("click", { bubbles: true }));
  const bar = host.querySelector<HTMLElement>(".docxedit-imgbar:not(.docxedit-tablebar):not(.docxedit-shapebar):not(.docxedit-touchbar):not(.docxedit-hfbar)")!;
  const btn = (label: string) => Array.from(bar.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === label)!;
  const savedImg = async () => new DOMParser().parseFromString(f.read(await ed.getBytes()).body, "text/html").querySelector("img")!;
  return { host, ed, img, bar, btn, savedImg, done: () => { ed.destroy(); host.remove(); } };
}

describe("image bar: replace picture and reset size", { timeout: 30000 }, () => {
  for (const f of FORMATS) {
    for (const wrap of ["", ' data-rdoc-wrap="square" data-rdoc-align="right"']) {
      it(`replaces a ${wrap ? "wrapped" : "in-line"} picture from the file, saved in ${f.name}`, async () => {
        const m = mount(f, await withPicture(f, wrap));
        expect(m.bar.hidden).toBe(false);
        const file = new File([Uint8Array.from(atob(PNG42), (c) => c.charCodeAt(0))], "new.png", { type: "image/png" });
        const click = HTMLInputElement.prototype.click;
        HTMLInputElement.prototype.click = function (this: HTMLInputElement) {
          Object.defineProperty(this, "files", { value: [file] });
          this.dispatchEvent(new Event("change"));
        };
        try { m.btn("Replace picture").click(); } finally { HTMLInputElement.prototype.click = click; }
        await new Promise((r) => setTimeout(r, 20));
        expect(m.img.getAttribute("src")).toContain(PNG42.slice(0, 40));
        expect(m.img.getAttribute("width")).toBe("80"); // the width kept, the height from the new picture
        expect(m.img.getAttribute("height")).toBe("40");
        const out = await m.savedImg();
        expect(out.getAttribute("src")).toContain(PNG42.slice(0, 40));
        expect(Math.round(parseFloat(out.getAttribute("width") ?? out.style.width))).toBe(80);
        expect(Math.round(parseFloat(out.getAttribute("height") ?? out.style.height))).toBe(40);
        if (wrap) expect(out.getAttribute("data-rdoc-wrap")).toBe("square");
        m.done();
      });
    }

    it(`resets a resized picture to its own size, saved in ${f.name}`, async () => {
      const m = mount(f, await withPicture(f));
      m.btn("Reset size").click();
      expect(m.img.getAttribute("width")).toBe("8");
      expect(m.img.getAttribute("height")).toBe("8");
      const out = await m.savedImg();
      expect(Math.round(parseFloat(out.getAttribute("width") ?? out.style.width))).toBe(8);
      m.done();
    });
  }
});

describe("image bar position", { timeout: 30000 }, () => {
  it("stays inside the editor on a narrow screen and wraps there", async () => {
    const f = FORMATS[0];
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = f.open(host, await withPicture(f));
    const wrap = host.querySelector<HTMLElement>(".docxedit-wrap") ?? host;
    const img = host.querySelector<HTMLImageElement>(".docxedit-doc img")!;
    const rect = (l: number, t: number, w: number, h: number) => () => ({ left: l, top: t, right: l + w, bottom: t + h, width: w, height: h, x: l, y: t, toJSON() {} }) as DOMRect;
    for (const el of [wrap, ...Array.from(host.querySelectorAll<HTMLElement>(".docxedit-wrap"))]) el.getBoundingClientRect = rect(0, 0, 300, 800);
    img.getBoundingClientRect = rect(280, 300, 80, 80);
    img.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    const bar = host.querySelector<HTMLElement>(".docxedit-imgbar:not(.docxedit-tablebar):not(.docxedit-shapebar):not(.docxedit-touchbar):not(.docxedit-hfbar)")!;
    expect(bar.hidden).toBe(false);
    expect(parseFloat(bar.style.left)).toBeLessThanOrEqual(300 - 8 - 220);
    expect(parseFloat(bar.style.maxWidth)).toBe(284);
    ed.destroy();
    host.remove();
  });
});

describe("image bar from the keyboard", { timeout: 30000 }, () => {
  it("selects a picture with Shift+arrow, reaches the bar with Alt+F10 and says what is on", async () => {
    const f = FORMATS[0];
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = f.open(host, await withPicture(f, ' data-rdoc-wrap="square" data-rdoc-align="left"'));
    const doc = host.querySelector<HTMLElement>(".docxedit-doc")!;
    const img = doc.querySelector<HTMLImageElement>("img")!;
    const text = img.previousSibling as Text;
    doc.focus();
    const r = document.createRange();
    r.setStart(text, text.length);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    doc.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", shiftKey: true, bubbles: true }));
    expect(img.classList.contains("sel")).toBe(true);
    const bar = host.querySelector<HTMLElement>('.docxedit-imgbar[aria-label="Picture (Alt+F10)"]')!;
    expect(bar.getAttribute("role")).toBe("toolbar");
    expect(bar.hidden).toBe(false);
    const square = bar.querySelector<HTMLButtonElement>('button[aria-label="Square"]') ?? Array.from(bar.querySelectorAll("button")).find((b) => b.classList.contains("is-on"))!;
    expect(square.getAttribute("aria-pressed")).toBe("true");
    doc.dispatchEvent(new KeyboardEvent("keydown", { key: "F10", altKey: true, bubbles: true }));
    expect(bar.contains(document.activeElement)).toBe(true);
    let back = false;
    doc.focus = () => { back = true; }; // a div is not focusable in jsdom
    (document.activeElement as HTMLElement).dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(back).toBe(true);
    doc.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(img.classList.contains("sel")).toBe(false);
    ed.destroy();
    host.remove();
  });
});

describe("picture rotation, flip and border", { timeout: 30000 }, () => {
  for (const f of FORMATS) {
    it(`turns, flips and frames a picture, saved in ${f.name}`, async () => {
      const m = mount(f, await withPicture(f));
      const rot = m.btn("Rotate or flip"), border = m.btn("Picture border");
      expect(rot.hidden).toBe(false);
      rot.click();
      const panelBtn = (label: string) => m.host.querySelector<HTMLButtonElement>(`.rdoc-pop button[aria-label="${label}"]`)!;
      // A .doc turns only a picture out of line (Word keeps one in line upright).
      expect(panelBtn("Rotate right 90°").hidden).toBe(f.name === "doc");
      if (f.name !== "doc") panelBtn("Rotate right 90°").click();
      panelBtn("Flip horizontally").click();
      border.click();
      const pop = m.host.querySelector<HTMLElement>('.rdoc-pop[aria-label="Picture border"]')!;
      const w = pop.querySelector<HTMLSelectElement>("select")!;
      w.value = "2.25";
      w.dispatchEvent(new Event("change"));
      const other = pop.querySelector<HTMLInputElement>('input[type="color"]')!;
      other.value = "#ff0000";
      other.dispatchEvent(new Event("input"));
      expect(m.img.getAttribute("data-rdoc-border")).toBe("2.25pt #ff0000");
      expect(m.img.style.transform).toContain("scale(-1, 1)");
      const out = await m.savedImg();
      expect(out.getAttribute("data-rdoc-flip")).toBe("h");
      expect(out.getAttribute("data-rdoc-border")).toBe("2.25pt #ff0000");
      if (f.name !== "doc") expect(out.getAttribute("data-rdoc-rot")).toBe("90");
      // Taken off again: the border goes, the flip is undone.
      pop.querySelector<HTMLButtonElement>('button[aria-label="No border"]')!.click();
      panelBtn("Flip horizontally").click();
      const back = await m.savedImg();
      expect(back.hasAttribute("data-rdoc-border")).toBe(false);
      expect(back.hasAttribute("data-rdoc-flip")).toBe(false);
      m.done();
    });
  }
});

describe("picture crop", { timeout: 30000 }, () => {
  for (const f of FORMATS) for (const wrap of ["", ' data-rdoc-wrap="front" data-rdoc-align="left" data-rdoc-x="30" data-rdoc-y="20" data-rdoc-relh="margin" data-rdoc-relv="para"']) {
    it(`crops a${wrap ? " floating" : "n in-line"} picture from the Crop panel, saved in ${f.name}`, async () => {
      const m = mount(f, await withPicture(f, wrap));
      const crop = m.btn("Crop");
      expect(crop.hidden).toBe(false);
      crop.click();
      const pop = m.host.querySelector<HTMLElement>('.rdoc-pop[aria-label="Crop"]')!;
      const input = (label: string) => pop.querySelector<HTMLInputElement>(`input[aria-label="${label}"]`)!;
      input("Left").value = "25";
      input("Left").dispatchEvent(new Event("change"));
      input("Bottom").value = "50";
      input("Bottom").dispatchEvent(new Event("change"));
      expect(m.img.getAttribute("data-rdoc-crop")).toBe("25,0,0,50");
      // The kept part at the same scale: 80 px wide less a quarter, 80 px high less half.
      expect(m.img.getAttribute("width")).toBe("60");
      expect(m.img.getAttribute("height")).toBe("40");
      expect(m.img.getAttribute("src")).toMatch(/^data:image\/svg\+xml/);
      const out = await m.savedImg();
      expect(out.getAttribute("data-rdoc-crop")).toBe("25,0,0,50");
      expect(Math.round(parseFloat(out.getAttribute("width") ?? out.style.width))).toBe(60);
      expect(Math.round(parseFloat(out.getAttribute("height") ?? out.style.height))).toBe(40);
      // Cropped twice over: the saved file's picture is the whole one, so it reopens and recrops.
      const again = mount(f, await m.ed.getBytes());
      again.btn("Crop").click();
      const pop2 = again.host.querySelector<HTMLElement>('.rdoc-pop[aria-label="Crop"]')!;
      expect(pop2.querySelector<HTMLInputElement>('input[aria-label="Left"]')!.value).toBe("25");
      pop2.querySelector<HTMLButtonElement>("button.docxedit-menu-item")!.click();
      expect(again.img.getAttribute("width")).toBe("80");
      expect(again.img.getAttribute("src")).toContain(PNG8.slice(0, 40));
      const whole = await again.savedImg();
      expect(whole.hasAttribute("data-rdoc-crop")).toBe(false);
      expect(Math.round(parseFloat(whole.getAttribute("width") ?? whole.style.width))).toBe(80);
      again.done();
      m.done();
    });
  }
});

describe("picture rotation by a quarter, floating", { timeout: 30000 }, () => {
  for (const f of FORMATS) {
    it(`keeps a turned floating picture in place, saved in ${f.name}`, async () => {
      const m = mount(f, await withPicture(f, ' data-rdoc-wrap="front" data-rdoc-align="left" data-rdoc-x="30" data-rdoc-y="20" data-rdoc-relh="margin" data-rdoc-relv="para"'));
      m.img.setAttribute("width", "80");
      m.img.setAttribute("height", "40");
      m.btn("Rotate or flip").click();
      m.host.querySelector<HTMLButtonElement>('.rdoc-pop button[aria-label="Rotate right 90°"]')!.click();
      const out = await m.savedImg();
      expect(out.getAttribute("data-rdoc-rot")).toBe("90");
      expect(Math.round(parseFloat(out.getAttribute("width") ?? out.style.width))).toBe(80);
      expect(Math.round(parseFloat(out.getAttribute("height") ?? out.style.height))).toBe(40);
      expect(Math.abs(Number(out.getAttribute("data-rdoc-x")) - 30)).toBeLessThanOrEqual(1);
      expect(Math.abs(Number(out.getAttribute("data-rdoc-y")) - 20)).toBeLessThanOrEqual(1);
      // Saved again untouched, it stays where it is.
      const again = mount(f, await m.ed.getBytes());
      again.img.setAttribute("data-rdoc-border", "1pt #000000");
      const back = await again.savedImg();
      expect(Math.abs(Number(back.getAttribute("data-rdoc-x")) - 30)).toBeLessThanOrEqual(1);
      expect(Math.abs(Number(back.getAttribute("data-rdoc-y")) - 20)).toBeLessThanOrEqual(1);
      again.done();
      m.done();
    });
  }
});
