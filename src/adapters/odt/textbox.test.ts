import { beforeAll, describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createOdtAdapter, createOdtEditor, htmlToOdt, odtToHtml } from "./index";
import { odtShapeHooks } from "./shape-hooks";
import type { RichDoc } from "../../core/types";

beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  const zero = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zero;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"';
const odt = (auto: string, body: string) => zipSync({
  mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${NS}><office:automatic-styles>${auto}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`),
  "styles.xml": strToU8(`<?xml version="1.0"?><office:document-styles ${NS}><office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2cm" fo:margin-right="2cm"/></style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1"/></office:master-styles></office:document-styles>`),
});
const FRAME = '<draw:frame draw:style-name="fr1" draw:name="Box" text:anchor-type="paragraph" svg:width="4cm"><draw:text-box fo:min-height="1cm"><text:p>Inside</text:p></draw:text-box></draw:frame>';
const READ = odt('<style:style style:name="fr1" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="right" style:horizontal-rel="paragraph" style:vertical-pos="top" style:vertical-rel="paragraph" fo:border="0.06pt solid #ff0000" fo:background-color="#ffff00" fo:padding="0.1cm"/></style:style>', `<text:p>Before ${FRAME}after</text:p>`);
const B = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, "text/html").body;
const contentOf = (bytes: Uint8Array) => strFromU8(unzipSync(bytes)["content.xml"]!);

describe("odt text boxes", () => {
  it("offers text boxes in the shape hooks", () => {
    const hooks = odtShapeHooks(() => unzipSync(READ));
    expect(hooks.textBox).toBe(true);
    const el = hooks.create!("textbox")!;
    expect(el.classList.contains("docx-shape")).toBe(true);
    expect(el.getAttribute("data-shape-new")).toBe("textbox");
    expect(el.querySelector(".docx-shape-box > .docx-shape-body .docx-tb-p")).toBeTruthy();
  });

  it("writes a new text box as a draw:frame with a draw:text-box that reads back editable", () => {
    const html = '<p>A <span class="docx-shape" data-shape-new="textbox" data-shape-wrap="square" data-shape-align="left"><span class="docx-shape-box" style="width:192px;height:96px;background-color:#ffffff;border:1px solid #000000"><span class="docx-shape-body" style="padding:5px 10px"><span class="docx-tb-p">Hello <b>box</b></span><span class="docx-tb-p">Line two</span></span></span></span> z</p>';
    const out = htmlToOdt(html, odt("", "<text:p>x</text:p>"));
    const xml = contentOf(out);
    expect(xml).toMatch(/<draw:frame [^>]*text:anchor-type="paragraph"[^>]*svg:width="5.08cm"[^>]*>|<draw:frame [^>]*svg:width="5.08cm"[^>]*text:anchor-type="paragraph"/);
    expect(xml).toMatch(/<draw:text-box fo:min-height="2.54cm"><text:p[^>]*>Hello <text:span[^>]*>box<\/text:span><\/text:p><text:p[^>]*>Line two<\/text:p><\/draw:text-box>/);
    expect(xml).toMatch(/<style:graphic-properties [^>]*fo:border="0.75pt solid #000000"/);
    expect(xml).toMatch(/style:wrap="parallel"/);
    // A text frame for readers: its style derives from a "Frame" style, added to styles.xml.
    expect(xml).toMatch(/<style:style [^>]*style:parent-style-name="Frame"/);
    expect(strFromU8(unzipSync(out)["styles.xml"]!)).toMatch(/<style:style style:name="Frame" style:family="graphic">/);
    const back = B(odtToHtml(out)).querySelector<HTMLElement>(".docx-shape[data-odt-textbox]")!;
    expect(back).toBeTruthy();
    expect(back.getAttribute("data-shape-wrap")).toBe("square");
    expect([...back.querySelectorAll(".docx-tb-p")].map((p) => p.textContent)).toEqual(["Hello box", "Line two"]);
    expect(back.querySelector<HTMLElement>(".docx-shape-box")!.style.width).toBe("192px");
  });

  it("reads a text box with its look and wrap, keeps it as read, and rewrites only edited text", () => {
    const body = B(odtToHtml(READ));
    const s = body.querySelector<HTMLElement>(".docx-shape[data-odt-textbox]")!;
    expect(s.getAttribute("data-shape-align")).toBe("right");
    const box = s.querySelector<HTMLElement>(".docx-shape-box")!;
    expect(box.style.backgroundColor).toBe("rgb(255, 255, 0)");
    expect(box.style.borderTopColor).toBe("rgb(255, 0, 0)");
    expect(s.querySelector(".docx-tb-p")!.textContent).toBe("Inside");
    const kept = contentOf(htmlToOdt(body.innerHTML, READ));
    expect(kept).toContain('<draw:frame draw:style-name="fr1" draw:name="Box" text:anchor-type="paragraph" svg:width="4cm"');
    expect(kept).toContain('<draw:text-box fo:min-height="1cm"><text:p>Inside</text:p></draw:text-box>');
    s.querySelector(".docx-tb-p")!.textContent = "Changed";
    s.setAttribute("data-shape-dirty", "text");
    const xml = contentOf(htmlToOdt(body.innerHTML, READ));
    expect(xml).toContain('draw:style-name="fr1" draw:name="Box"');
    expect(xml).toMatch(/<draw:text-box fo:min-height="1cm"><text:p[^>]*>Changed<\/text:p><\/draw:text-box>/);
  });

  it("inserts a text box from the Insert menu and saves its text", async () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createOdtEditor(host, odt("", "<text:p>Body text</text:p>"));
    const doc = host.querySelector<HTMLElement>(".docxedit-doc")!;
    const p = doc.querySelector("p")!;
    const r = document.createRange();
    r.setStart(p.firstChild!, 4);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    document.dispatchEvent(new Event("selectionchange"));
    const menu = host.querySelector<HTMLElement>(".docxedit-insert-menu")!;
    const entry = [...menu.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.getAttribute("aria-label") === "Text box");
    expect(entry).toBeTruthy();
    entry!.click();
    const s = doc.querySelector<HTMLElement>(".docx-shape[data-shape-new='textbox']")!;
    expect(s).toBeTruthy();
    s.querySelector(".docx-tb-p")!.textContent = "Typed in the box";
    const out = await ed.getBytes();
    const back = B((createOdtAdapter(out).read() as RichDoc).body);
    expect(back.querySelector(".docx-shape[data-odt-textbox] .docx-tb-p")?.textContent).toBe("Typed in the box");
    ed.destroy();
    host.remove();
  });
});
