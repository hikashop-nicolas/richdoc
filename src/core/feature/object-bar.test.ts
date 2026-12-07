import { beforeAll, describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createDocxEditor } from "../../adapters/docx/index";
import { createOdtEditor } from "../../adapters/odt/index";
import { createDocEditor, htmlToDoc } from "../../adapters/doc/index";
import { docToParts } from "../../adapters/doc/read";
import { readCfb, readCfbStorage, writeCfb } from "../../adapters/doc/cfb";

beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  const zero = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zero;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const PNG8 = "iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAFElEQVR42mP8z8BQz0AEYBxVSF+FAP5FDvcfRYWgAAAAAElFTkSuQmCC";
const bin = (b64: string) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
const OLE_DATA = Uint8Array.from({ length: 300 }, (_, i) => (i * 7) & 0xff);

// --- fixtures -------------------------------------------------------------------------------------
const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
function docx(runs: string, rels: string, extra: Record<string, Uint8Array> = {}) {
  return zipSync({
    "[Content_Types].xml": strToU8('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
    "_rels/.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
    "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W_NS}><w:body><w:p><w:r><w:t>Before </w:t></w:r>${runs}<w:r><w:t> after</w:t></w:r></w:p></w:body></w:document>`),
    "word/_rels/document.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`),
    ...extra,
  });
}
const DOCX_OLE = docx(
  '<w:r><w:object w:dxaOrig="1440" w:dyaOrig="720"><v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:72pt;height:36pt" o:ole=""><v:imagedata r:id="rId5" o:title=""/></v:shape><o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1" r:id="rId6"/></w:object></w:r>',
  `<Relationship Id="rId5" Type="${REL}/image" Target="media/image1.png"/><Relationship Id="rId6" Type="${REL}/oleObject" Target="embeddings/oleObject1.bin"/>`,
  { "word/media/image1.png": bin(PNG8), "word/embeddings/oleObject1.bin": OLE_DATA },
);
const ODT_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const XL = 'xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"';
function odt(frame: string, extra: Record<string, Uint8Array> = {}) {
  return zipSync({
    mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
    "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${ODT_NS}><office:body><office:text><text:p>Before ${frame} after</text:p></office:text></office:body></office:document-content>`),
    "META-INF/manifest.xml": strToU8('<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/></manifest:manifest>'),
    ...extra,
  });
}
const OBJ_CONTENT = strToU8(`<?xml version="1.0"?><office:document-content ${ODT_NS}><office:body><office:spreadsheet/></office:body></office:document-content>`);
const ODT_OLE = odt(
  `<draw:frame draw:name="Object1" svg:width="2.54cm" svg:height="1.27cm" text:anchor-type="as-char"><draw:object xlink:href="./Object 1" ${XL}/><draw:image xlink:href="./ObjectReplacements/Object 1" ${XL}/></draw:frame>`,
  { "Object 1/content.xml": OBJ_CONTENT, "ObjectReplacements/Object 1": bin(PNG8) },
);
/** A PNG picture's PICF as the .doc writer stores it. */
function pngPicf(): string {
  const body = docToParts(htmlToDoc(`<p><img src="data:image/png;base64,${PNG8}" width="80" height="40"></p>`)).body;
  return /data-doc-pic="([^"]+)"/.exec(body)![1]!;
}
/** A .doc holding one embedded object (ObjectPool/_42: an "\x01Ole" and a CONTENTS stream). */
function docWithObject(): Uint8Array {
  const base = htmlToDoc("<p>x</p>");
  const streams = [...readCfb(base)].map(([name, data]) => ({ name, data }));
  const source = writeCfb(streams, [{ name: "ObjectPool", children: [{ name: "_42", children: [{ name: "\x01Ole", data: Uint8Array.from([1, 0, 0, 2]) }, { name: "CONTENTS", data: OLE_DATA }] }] }]);
  const html = `<p>Before <img class="doc-ole" data-doc-ole="42" data-doc-ole-instr=" EMBED Package " data-doc-pic="${pngPicf()}" data-rdoc-ole="Package" data-doc-size="80,40" width="80" height="40"> after</p>`;
  return htmlToDoc(html, undefined, undefined, undefined, undefined, { source });
}

// --- harness ----------------------------------------------------------------------------------
type Open = (h: HTMLElement, b: Uint8Array) => { getBytes(): Promise<Uint8Array>; destroy(): void };
function mount(open: Open, bytes: Uint8Array) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = open(host, bytes);
  const img = host.querySelector<HTMLImageElement>(".docxedit-doc img")!;
  img.dispatchEvent(new MouseEvent("click", { bubbles: true }));
  const bar = host.querySelector<HTMLElement>(".docxedit-imgbar:not(.docxedit-tablebar):not(.docxedit-shapebar):not(.docxedit-touchbar):not(.docxedit-hfbar)")!;
  const btn = (label: string) => Array.from(bar.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.getAttribute("aria-label") === label)!;
  const handle = host.querySelector<HTMLElement>(".docxedit-img-handle")!;
  const drag = (dx: number, dy: number, shiftKey = false) => {
    handle.dispatchEvent(new MouseEvent("pointerdown", { bubbles: true, clientX: 100, clientY: 100 }));
    document.dispatchEvent(new MouseEvent("pointermove", { bubbles: true, clientX: 100 + dx, clientY: 100 + dy, shiftKey }));
    document.dispatchEvent(new MouseEvent("pointerup", { bubbles: true }));
  };
  return { host, ed, img, bar, btn, drag, done: () => { ed.destroy(); host.remove(); } };
}
const shown = (b: HTMLElement | undefined) => !!b && !b.hidden;
const docXml = (bytes: Uint8Array, part = "word/document.xml") => strFromU8(unzipSync(bytes)[part]!);

// --- embedded objects -------------------------------------------------------------------------
describe("embedded object bar", { timeout: 30000 }, () => {
  it("offers size and delete for a .docx object, not picture-only tools", () => {
    const m = mount(createDocxEditor, DOCX_OLE);
    expect(m.img.getAttribute("data-rdoc-ole")).toBe("Excel.Sheet.12");
    expect(m.bar.hidden).toBe(false);
    expect(shown(m.btn("Object size"))).toBe(true);
    expect(shown(m.btn("Replace picture"))).toBe(false);
    expect(shown(m.btn("Image options"))).toBe(false);
    expect(shown(m.btn("Wrap text"))).toBe(false); // a VML object stays in line
    m.done();
  });

  it("resizes a .docx object with the corner, keeping its proportions and its data", async () => {
    const m = mount(createDocxEditor, DOCX_OLE);
    m.drag(48, 5);
    expect([m.img.getAttribute("width"), m.img.getAttribute("height")]).toEqual(["144", "72"]);
    m.host.querySelector(".docxedit-doc")!.dispatchEvent(new MouseEvent("click", { bubbles: true })); // the click ending the pull
    expect(m.bar.hidden).toBe(false);
    const out = await m.ed.getBytes();
    const xml = docXml(out);
    expect(xml).toMatch(/<v:shape [^>]*style="width:108pt;height:54pt"/);
    expect(xml).toContain('ProgID="Excel.Sheet.12"');
    const files = unzipSync(out);
    expect(files["word/embeddings/oleObject1.bin"]).toEqual(OLE_DATA);
    expect(files["word/media/image1.png"]).toEqual(bin(PNG8));
    m.done();
  });

  it("frees the proportions with Shift and from the size panel's lock", async () => {
    const m = mount(createDocxEditor, DOCX_OLE);
    m.drag(48, 2, true);
    expect([m.img.getAttribute("width"), m.img.getAttribute("height")]).toEqual(["144", "50"]);
    m.btn("Object size").click();
    const pop = m.host.querySelector<HTMLElement>('.rdoc-pop[aria-label="Object size"]')!;
    const [w, h] = Array.from(pop.querySelectorAll<HTMLInputElement>("input"));
    w!.value = "2.54";
    w!.dispatchEvent(new Event("change"));
    expect(m.img.getAttribute("width")).toBe("96");
    expect(m.img.getAttribute("height")).toBe("33"); // the ratio kept
    pop.querySelector<HTMLButtonElement>('[aria-label="Keep proportions"]')!.click();
    h!.value = "2.54";
    h!.dispatchEvent(new Event("change"));
    expect([m.img.getAttribute("width"), m.img.getAttribute("height")]).toEqual(["96", "96"]);
    expect(docXml(await m.ed.getBytes())).toMatch(/style="width:72pt;height:72pt"/);
    m.done();
  });

  it("deletes a .docx object from its delete button", async () => {
    const m = mount(createDocxEditor, DOCX_OLE);
    m.host.querySelector<HTMLButtonElement>(".docxedit-img-del")!.click();
    expect(m.host.querySelector(".docxedit-doc img")).toBeNull();
    expect(docXml(await m.ed.getBytes())).not.toContain("w:object");
    m.done();
  });

  it("resizes and wraps an .odt object, keeping the object and its replacement picture", async () => {
    const m = mount(createOdtEditor, ODT_OLE);
    expect(m.img.hasAttribute("data-rdoc-ole")).toBe(true);
    expect(shown(m.btn("Object size"))).toBe(true);
    expect(shown(m.btn("Wrap text"))).toBe(true);
    m.drag(96, 0);
    m.btn("Wrap text").click();
    const out = await m.ed.getBytes();
    const xml = docXml(out, "content.xml");
    expect(xml).toMatch(/<draw:frame [^>]*svg:width="5\.08cm"[^>]*svg:height="2\.54cm"/);
    expect(xml).toContain('xlink:href="./Object 1"');
    expect(xml).toContain('xlink:href="./ObjectReplacements/Object 1"');
    const files = unzipSync(out);
    expect(strFromU8(files["Object 1/content.xml"]!)).toBe(strFromU8(OBJ_CONTENT));
    expect(files["ObjectReplacements/Object 1"]).toEqual(bin(PNG8));
    const again = mount(createOdtEditor, out);
    expect(again.img.getAttribute("data-rdoc-wrap")).toBe("square");
    expect(again.img.hasAttribute("data-rdoc-ole")).toBe(true);
    again.done();
    m.done();
  });

  it("resizes a .doc object, its storage and preview kept", async () => {
    const bytes = docWithObject();
    expect(docToParts(bytes).body).toMatch(/<img class="doc-ole"[^>]*data-rdoc-ole="Package"/);
    const m = mount(createDocEditor, bytes);
    expect(shown(m.btn("Object size"))).toBe(true);
    expect(shown(m.btn("Wrap text"))).toBe(false);
    const src = m.img.getAttribute("src");
    m.drag(40, 0);
    expect([m.img.getAttribute("width"), m.img.getAttribute("height")]).toEqual(["120", "60"]);
    const out = await m.ed.getBytes();
    const back = docToParts(out).body;
    expect(back).toMatch(/<img class="doc-ole"[^>]*data-doc-size="120,60"/);
    expect(back).toContain(`src="${src}"`);
    const st = readCfbStorage(out, ["ObjectPool", "_42"])!;
    expect((st.children.find((c) => c.name === "CONTENTS") as { data: Uint8Array }).data).toEqual(OLE_DATA);
    m.done();
  });
});
