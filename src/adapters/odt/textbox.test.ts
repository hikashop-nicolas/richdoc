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

// Fixtures for the limits closed after the first cut: derived styles, paragraph-relative
// placement, pictures and tables inside a box, boxes anchored to the page.
const NS2 = `${NS} xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"`;
const PNG = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=="), (c) => c.charCodeAt(0));
const odt2 = (auto: string, body: string) => zipSync({
  mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${NS2}><office:automatic-styles>${auto}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`),
  "styles.xml": strToU8(`<?xml version="1.0"?><office:document-styles ${NS2}><office:styles><style:style style:name="Frame" style:family="graphic"/></office:styles><office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2cm" fo:margin-right="2cm"/></style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1"/></office:master-styles></office:document-styles>`),
  "Pictures/dot.png": PNG,
});
// A rich style: shadow, protection, per-side padding and a background image the editor never shows.
const RICH = '<style:style style:name="fr1" style:family="graphic" style:parent-style-name="Frame"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="right" style:horizontal-rel="paragraph-content" style:vertical-pos="from-top" style:vertical-rel="paragraph" fo:border="0.06pt solid #ff0000" fo:background-color="#ffff00" draw:fill="solid" draw:fill-color="#ffff00" fo:padding-left="0.3cm" fo:padding-right="0.1cm" fo:padding-top="0.1cm" fo:padding-bottom="0.1cm" style:shadow="#808080 0.18cm 0.18cm" style:protect="size"/></style:style>';
const box = (name: string, style = "fr1", extra = "") => `<draw:frame draw:style-name="${style}" draw:name="${name}" text:anchor-type="paragraph" svg:y="0.5cm" svg:width="4cm"${extra}><draw:text-box fo:min-height="1cm"><text:p>In ${name}</text:p></draw:text-box></draw:frame>`;
const styleOf = (xml: string, name: string) => new RegExp(`<style:style style:name="${name}"[^>]*>.*?</style:style>`).exec(xml)?.[0] ?? "";
const frameOf = (xml: string, name: string) => new RegExp(`<draw:frame [^>]*draw:name="${name}"[^>]*>`).exec(xml)?.[0] ?? "";
const styleNameOf = (xml: string, name: string) => /draw:style-name="([^"]+)"/.exec(frameOf(xml, name))?.[1] ?? "";
const shapes = (body: HTMLElement) => [...body.querySelectorAll<HTMLElement>(".docx-shape[data-odt-textbox]")];

describe("odt text boxes: derived styles", () => {
  it("edits the style in place, keeping what the editor does not show, when only this box uses it", () => {
    const bytes = odt2(RICH, `<text:p>${box("A")}text</text:p>`);
    const body = B(odtToHtml(bytes));
    const s = shapes(body)[0]!;
    // Per-side padding is read as such.
    expect(s.querySelector<HTMLElement>(".docx-shape-body")!.style.paddingLeft).toBe("11px");
    s.querySelector<HTMLElement>(".docx-shape-box")!.style.backgroundColor = "#00ff00";
    s.setAttribute("data-shape-dirty", "look");
    const xml = contentOf(htmlToOdt(body.innerHTML, bytes));
    expect(styleNameOf(xml, "A")).toBe("fr1");
    const st = styleOf(xml, "fr1");
    expect(st).toContain('fo:background-color="#00ff00"');
    expect(st).toContain('draw:fill-color="#00ff00"');
    for (const kept of ['style:shadow="#808080 0.18cm 0.18cm"', 'style:protect="size"', 'fo:padding-left="0.3cm"', 'fo:border="0.06pt solid #ff0000"', 'style:horizontal-rel="paragraph-content"', 'style:vertical-pos="from-top"', 'style:parent-style-name="Frame"']) expect(st).toContain(kept);
    // Its place is untouched.
    expect(frameOf(xml, "A")).toContain('svg:y="0.5cm"');
  });

  it("derives a copy when other boxes share the style, and leaves theirs alone", () => {
    const bytes = odt2(RICH, `<text:p>${box("A")}${box("B")}text</text:p>`);
    const body = B(odtToHtml(bytes));
    const a = shapes(body)[0]!;
    a.querySelector<HTMLElement>(".docx-shape-box")!.style.border = "2px solid #0000ff";
    a.setAttribute("data-shape-dirty", "look");
    const xml = contentOf(htmlToOdt(body.innerHTML, bytes));
    expect(styleNameOf(xml, "B")).toBe("fr1");
    expect(styleOf(xml, "fr1")).toContain('fo:border="0.06pt solid #ff0000"');
    const derived = styleNameOf(xml, "A");
    expect(derived).not.toBe("fr1");
    const st = styleOf(xml, derived);
    expect(st).toContain('fo:border="1.5pt solid #0000ff"');
    for (const kept of ['style:shadow="#808080 0.18cm 0.18cm"', 'style:protect="size"', 'fo:padding-left="0.3cm"', 'fo:background-color="#ffff00"', 'style:parent-style-name="Frame"']) expect(st).toContain(kept);
  });

  it("changes only the alignment when the box is aligned elsewhere, keeping its relation", () => {
    const bytes = odt2(RICH, `<text:p>${box("A")}text</text:p>`);
    const body = B(odtToHtml(bytes));
    const s = shapes(body)[0]!;
    expect(s.getAttribute("data-shape-align")).toBe("right");
    s.setAttribute("data-shape-align", "left");
    s.setAttribute("data-shape-dirty", "wrap");
    const xml = contentOf(htmlToOdt(body.innerHTML, bytes));
    const st = styleOf(xml, styleNameOf(xml, "A"));
    expect(st).toContain('style:horizontal-pos="left"');
    expect(st).toContain('style:horizontal-rel="paragraph-content"');
    expect(st).toContain('style:shadow="#808080 0.18cm 0.18cm"');
    expect(st).toContain('style:wrap="parallel"');
    expect(frameOf(xml, "A")).toContain('svg:y="0.5cm"');
  });

  it("a fill picked replaces a picture fill", () => {
    const pic = RICH.replace("/></style:style>", '><style:background-image xlink:href="Pictures/dot.png"/></style:graphic-properties></style:style>').replace(' style:protect="size"/>', ' style:protect="size">');
    const bytes = odt2(pic, `<text:p>${box("A")}text</text:p>`);
    const body = B(odtToHtml(bytes));
    const s = shapes(body)[0]!;
    s.querySelector<HTMLElement>(".docx-shape-box")!.style.backgroundColor = "#00ff00";
    s.setAttribute("data-shape-dirty", "look");
    const st = styleOf(contentOf(htmlToOdt(body.innerHTML, bytes)), "fr1");
    expect(st).not.toContain("background-image");
    expect(st).toContain('style:shadow="#808080 0.18cm 0.18cm"');
  });
});

describe("odt text boxes: placement", () => {
  const FLOAT = '<style:style style:name="fr2" style:family="graphic" style:parent-style-name="Frame"><style:graphic-properties style:wrap="run-through" style:run-through="foreground" style:horizontal-pos="from-left" style:horizontal-rel="paragraph" style:vertical-pos="from-top" style:vertical-rel="paragraph-content" fo:border="none" style:shadow="#808080 0.1cm 0.1cm"/></style:style>';
  const FL = (b: string) => odt2(FLOAT, `<text:p>${b}text</text:p>`);
  const fbox = '<draw:frame draw:style-name="fr2" draw:name="F" text:anchor-type="paragraph" svg:x="3cm" svg:y="1cm" svg:width="4cm"><draw:text-box fo:min-height="1cm"><text:p>Float</text:p></draw:text-box></draw:frame>';

  it("reads a box placed from its paragraph as such and keeps its place when only its look changes", () => {
    const bytes = FL(fbox);
    const body = B(odtToHtml(bytes));
    const s = shapes(body)[0]!;
    expect(s.getAttribute("data-shape-relh")).toBe("para");
    expect(s.getAttribute("data-shape-relv")).toBe("para");
    s.querySelector<HTMLElement>(".docx-shape-box")!.style.backgroundColor = "#00ff00";
    s.setAttribute("data-shape-dirty", "look");
    const xml = contentOf(htmlToOdt(body.innerHTML, bytes));
    expect(frameOf(xml, "F")).toContain('svg:x="3cm"');
    expect(frameOf(xml, "F")).toContain('svg:y="1cm"');
    const st = styleOf(xml, styleNameOf(xml, "F"));
    expect(st).toContain('style:horizontal-rel="paragraph"');
    expect(st).toContain('style:vertical-rel="paragraph-content"');
  });

  it("writes a moved box from its paragraph, in the file's own relation", () => {
    const bytes = FL(fbox);
    const body = B(odtToHtml(bytes));
    const s = shapes(body)[0]!;
    s.setAttribute("data-shape-x", "151");
    s.setAttribute("data-shape-y", "76");
    s.setAttribute("data-shape-dirty", "pos");
    const xml = contentOf(htmlToOdt(body.innerHTML, bytes));
    expect(frameOf(xml, "F")).toContain('svg:x="3.995cm"');
    expect(frameOf(xml, "F")).toContain('svg:y="2.011cm"');
    const st = styleOf(xml, styleNameOf(xml, "F"));
    expect(st).toContain('style:horizontal-rel="paragraph"');
    expect(st).toContain('style:vertical-rel="paragraph-content"');
    expect(st).toContain('style:shadow="#808080 0.1cm 0.1cm"');
  });

  it("writes a box moved to the page's text area from that area", () => {
    const bytes = FL(fbox);
    const body = B(odtToHtml(bytes));
    const s = shapes(body)[0]!;
    s.setAttribute("data-shape-relh", "margin");
    s.setAttribute("data-shape-relv", "page");
    s.setAttribute("data-shape-dirty", "pos");
    const st = styleOf(contentOf(htmlToOdt(body.innerHTML, bytes)), "fr2");
    expect(st).toContain('style:horizontal-rel="page-content"');
    expect(st).toContain('style:vertical-rel="page"');
  });
});

describe("odt text boxes: pictures, tables and the page", () => {
  const PICBOX = '<draw:frame draw:style-name="fr1" draw:name="P" text:anchor-type="paragraph" svg:width="4cm"><draw:text-box><text:p>Pic <draw:frame draw:name="Img" text:anchor-type="as-char" svg:width="1cm" svg:height="1cm"><draw:image xlink:href="Pictures/dot.png"/></draw:frame> end</text:p></draw:text-box></draw:frame>';
  const CELL = (t: string) => `<table:table-cell><text:p>${t}</text:p></table:table-cell>`;
  const TBLBOX = `<draw:frame draw:style-name="fr1" draw:name="T" text:anchor-type="paragraph" svg:width="6cm"><draw:text-box><text:p>Head</text:p><table:table table:name="Inner"><table:table-column table:number-columns-repeated="2"/><table:table-row>${CELL("A1")}${CELL("B1")}</table:table-row></table:table></draw:text-box></draw:frame>`;
  const PAGEBOX = '<draw:frame draw:style-name="fr3" draw:name="G" text:anchor-type="page" text:anchor-page-number="1" svg:x="2cm" svg:y="5cm" svg:width="5cm"><draw:text-box fo:min-height="2cm"><text:p>On the page</text:p></draw:text-box></draw:frame>';
  const PAGESTYLE = '<style:style style:name="fr3" style:family="graphic" style:parent-style-name="Frame"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="from-left" style:horizontal-rel="page" style:vertical-pos="from-top" style:vertical-rel="page" fo:border="0.06pt solid #000000" fo:background-color="#ccffcc" style:shadow="#808080 0.1cm 0.1cm"/></style:style>';

  it("shows a picture inside a box and keeps it when the box's text is edited", () => {
    const bytes = odt2(RICH, `<text:p>${PICBOX}text</text:p>`);
    const body = B(odtToHtml(bytes));
    const s = shapes(body)[0]!;
    const img = s.querySelector(".docx-shape-body img")!;
    expect(img.getAttribute("src")).toMatch(/^data:image\/png/);
    s.querySelector(".docx-tb-p")!.lastChild!.textContent = " changed";
    s.setAttribute("data-shape-dirty", "text");
    const xml = contentOf(htmlToOdt(body.innerHTML, bytes));
    expect(xml).toMatch(/<draw:frame [^>]*draw:name="P"[^>]*><draw:text-box><text:p[^>]*>Pic <draw:frame [^>]*draw:name="Img"[^>]*><draw:image xlink:href="Pictures\/dot.png"\/><\/draw:frame> changed<\/text:p><\/draw:text-box>/);
  });

  it("shows a box holding a table as a block with a real table, before its paragraph, and writes it back into it", () => {
    const bytes = odt2(RICH, `<text:p>before</text:p><text:p>${TBLBOX}anchor</text:p>`);
    const body = B(odtToHtml(bytes));
    const s = shapes(body)[0]!;
    expect(s.tagName).toBe("DIV");
    expect(s.parentElement).toBe(body);
    expect(s.nextElementSibling!.textContent).toBe("anchor");
    expect(s.querySelector(".docx-shape-body > table.docx-table td")).toBeTruthy();
    expect(s.querySelector(".docx-shape-body > p")!.textContent).toBe("Head");
    // Untouched: verbatim, in its paragraph.
    let xml = contentOf(htmlToOdt(body.innerHTML, bytes));
    expect(xml).toMatch(/<text:p[^>]*><draw:frame draw:style-name="fr1" draw:name="T"[^>]*>.*<\/draw:frame>anchor<\/text:p>/);
    // Edited: the cell's text is written, the frame still leads its paragraph.
    const cell = [...s.querySelectorAll("td")].find((td) => td.textContent === "B1")!;
    (cell.querySelector(".docx-cell") ?? cell).querySelector("p")!.textContent = "B1 edited";
    s.setAttribute("data-shape-dirty", "text");
    xml = contentOf(htmlToOdt(body.innerHTML, bytes));
    expect(xml).toMatch(/<text:p[^>]*><draw:frame [^>]*draw:name="T"[^>]*><draw:text-box><text:p[^>]*>Head<\/text:p><table:table [^>]*>.*B1 edited.*<\/table:table><\/draw:text-box><\/draw:frame>anchor<\/text:p>/);
    expect(odtToHtml(htmlToOdt(body.innerHTML, bytes))).toContain("B1 edited");
  });

  it("keeps a box on the page in the body, anchored to its page, and keeps its place when its look changes", () => {
    const bytes = odt2(PAGESTYLE, `${PAGEBOX}<text:p>Body</text:p>`);
    const body = B(odtToHtml(bytes));
    const s = shapes(body)[0]!;
    expect(s.tagName).toBe("DIV");
    expect(s.getAttribute("data-shape-page")).toBe("1");
    expect(s.getAttribute("data-shape-wrap")).toBe("front");
    expect(s.getAttribute("data-shape-relh")).toBe("page");
    expect(s.getAttribute("data-shape-x")).toBe("76");
    expect(odtShapeHooks(() => ({})).wraps!(s)).toEqual(["behind", "front"]);
    let xml = contentOf(htmlToOdt(body.innerHTML, bytes));
    expect(xml).toMatch(/<office:text><draw:frame draw:style-name="fr3" draw:name="G" text:anchor-type="page" text:anchor-page-number="1" svg:x="2cm" svg:y="5cm" svg:width="5cm"[^>]*><draw:text-box fo:min-height="2cm"><text:p>On the page<\/text:p><\/draw:text-box><\/draw:frame><text:p/);
    s.querySelector<HTMLElement>(".docx-shape-box")!.style.backgroundColor = "#ff00ff";
    s.querySelector(".docx-shape-body p")!.textContent = "Edited on the page";
    s.setAttribute("data-shape-dirty", "look text");
    xml = contentOf(htmlToOdt(body.innerHTML, bytes));
    const f = frameOf(xml, "G");
    expect(xml).toMatch(/<office:text><draw:frame [^>]*draw:name="G"/);
    for (const kept of ['text:anchor-type="page"', 'text:anchor-page-number="1"', 'svg:x="2cm"', 'svg:y="5cm"']) expect(f).toContain(kept);
    const st = styleOf(xml, styleNameOf(xml, "G"));
    for (const kept of ['style:wrap="parallel"', 'style:horizontal-rel="page"', 'fo:background-color="#ff00ff"', 'style:shadow="#808080 0.1cm 0.1cm"']) expect(st).toContain(kept);
    expect(xml).toContain("Edited on the page");
  });

  it("edits a table inside a box with the table bar, and saves it", async () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createOdtEditor(host, odt2(RICH, `<text:p>${TBLBOX}anchor</text:p>`));
    const doc = host.querySelector<HTMLElement>(".docxedit-doc")!;
    const bar = host.querySelector<HTMLElement>(".docxedit-tablebar")!;
    const td = [...doc.querySelectorAll("td")].find((c) => c.textContent === "A1")!;
    const r = document.createRange();
    r.selectNodeContents((td.querySelector(".docx-cell") ?? td).querySelector("p")!.firstChild!);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    document.dispatchEvent(new Event("selectionchange"));
    expect(bar.hidden).toBe(false);
    const panels = [".docxedit-tablebar", ...[...bar.querySelectorAll("button")].map((b) => `.rdoc-pop[aria-label="${b.getAttribute("aria-label")}"]`)].map((x) => `${x} button`).join(", ");
    [...host.querySelectorAll<HTMLButtonElement>(panels)].find((b) => b.getAttribute("aria-label") === "Insert row below" || b.textContent === "Insert row below")!.click();
    expect(doc.querySelector(".docx-shape[data-odt-textbox]")!.getAttribute("data-shape-dirty")).toContain("text");
    const xml = contentOf(await ed.getBytes());
    expect(xml.match(/<table:table-row/g)).toHaveLength(2);
    expect(xml).toMatch(/<text:p[^>]*><draw:frame [^>]*draw:name="T"/);
    ed.destroy();
    host.remove();
  });
});
