import { gunzipSync } from "fflate";
import { beforeAll, describe, expect, it } from "vitest";
import { readCfbStorage } from "./cfb";
import { createDocEditor, htmlToDoc } from "./index";
import { docToParts } from "./read";
import { EQUATION_DOC_GZ_B64 } from "./textbox.fixture";

beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  const zero = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zero;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const EQ_DOC = gunzipSync(Uint8Array.from(atob(EQUATION_DOC_GZ_B64), (c) => c.charCodeAt(0)));
const pool = (bytes: Uint8Array) => readCfbStorage(bytes, ["ObjectPool"])?.children ?? [];
const native = (bytes: Uint8Array, id: string) => {
  const st = readCfbStorage(bytes, ["ObjectPool", `_${id}`]);
  return (st?.children.find((c) => c.name === "Equation Native") as { data: Uint8Array } | undefined)?.data;
};

function mount(bytes: Uint8Array) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = createDocEditor(host, bytes);
  const doc = host.querySelector(".docxedit-doc") as HTMLElement;
  const input = host.querySelector<HTMLTextAreaElement>(".docxedit-eq-input")!;
  const apply = host.querySelector<HTMLButtonElement>(".docxedit-eq .docxedit-dialog-primary")!;
  // The dialog renders through a lazily loaded temml: wait until the change lands.
  const settle = async (done: () => boolean) => { for (let i = 0; i < 100 && !done(); i++) await new Promise((r) => setTimeout(r, 20)); };
  return { host, ed, doc, input, apply, settle, done: () => { ed.destroy(); host.remove(); } };
}

describe("doc equations in the editor", () => {
  it("offers Insert > Equation and saves the new equation as an Equation 3.0 object", async () => {
    const m = mount(htmlToDoc("<p>Body text</p>"));
    const p = m.doc.querySelector("p")!;
    const r = document.createRange();
    r.setStart(p.firstChild!, 4);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    m.host.querySelector<HTMLButtonElement>(".docxedit-tb-insert")!.click();
    const entry = Array.from(m.host.querySelectorAll<HTMLButtonElement>(".docxedit-insert-menu button")).find((b) => b.getAttribute("aria-label") === "Equation");
    expect(entry).toBeTruthy();
    entry!.click();
    m.input.value = "\\frac{a}{b}";
    m.apply.click();
    await m.settle(() => !!m.doc.querySelector(".docx-eq"));
    const out = await m.ed.getBytes();
    const objs = pool(out);
    expect(objs).toHaveLength(1);
    const back = docToParts(out).body;
    expect(back).toMatch(/data-doc-ole-instr=" EMBED Equation\.3 {2}"/);
    expect(back).toContain("<mfrac><mi>a</mi><mi>b</mi></mfrac>");
    m.done();
  });

  it("rewrites an equation edited in the dialog in its own object", async () => {
    const m = mount(EQ_DOC);
    const id = /data-doc-ole="(\d+)"/.exec(docToParts(EQ_DOC).body)![1];
    m.doc.querySelector<HTMLElement>(".docx-eq")!.click();
    expect(m.input.value).toBe("x^{2}+1");
    m.input.value = "y_{k}";
    m.apply.click();
    await m.settle(() => m.doc.querySelector(".docx-eq")?.getAttribute("data-latex") === "y_{k}");
    const out = await m.ed.getBytes();
    expect(docToParts(out).body).toContain("<msub><mi>y</mi><mi>k</mi></msub>");
    expect(native(out, id)).not.toEqual(native(EQ_DOC, id));
    m.done();
  });

  it("leaves an equation applied unchanged byte for byte", async () => {
    const m = mount(EQ_DOC);
    const id = /data-doc-ole="(\d+)"/.exec(docToParts(EQ_DOC).body)![1];
    m.doc.querySelector<HTMLElement>(".docx-eq")!.click();
    m.apply.click();
    await new Promise((r) => setTimeout(r, 100));
    expect(m.doc.querySelector(".docx-eq")!.hasAttribute("data-latex")).toBe(false);
    const out = await m.ed.getBytes();
    expect(native(out, id)).toEqual(native(EQ_DOC, id));
    m.done();
  });
});
