import { beforeAll, describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createDocxEditor } from "../../adapters/docx/index";
import { createOdtEditor } from "../../adapters/odt/index";
import { createDocEditor, htmlToDoc } from "../../adapters/doc/index";
import { docToParts } from "../../adapters/doc/read";
import { readCfb, readCfbStorage, writeCfb } from "../../adapters/doc/cfb";
import { picfLink, setPicfLink } from "../../adapters/doc/picf";

beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  const zero = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zero;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const PNG8 = "iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAFElEQVR42mP8z8BQz0AEYBxVSF+FAP5FDvcfRYWgAAAAAElFTkSuQmCC";
const PNG42 = "iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAAASFvFNAAAAEklEQVR42mP4z8DwHwoZcDEA6w0P8WjXv3EAAAAASUVORK5CYII=";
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
const OLE_SHAPE = (style: string, inner = "") =>
  `<w:r><w:object w:dxaOrig="1440" w:dyaOrig="720"><v:shape id="_x0000_i1025" type="#_x0000_t75" style="${style}" o:ole=""><v:imagedata r:id="rId5" o:title=""/>${inner}</v:shape><o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1" r:id="rId6"/></w:object></w:r>`;
const OLE_RELS = `<Relationship Id="rId5" Type="${REL}/image" Target="media/image1.png"/><Relationship Id="rId6" Type="${REL}/oleObject" Target="embeddings/oleObject1.bin"/>`;
const FLOAT_STYLE = "position:absolute;margin-left:184.25pt;margin-top:0pt;width:72pt;height:36pt;mso-position-horizontal-relative:text;mso-position-vertical-relative:text";
const DOCX_OLE_FLOAT = docx(OLE_SHAPE(FLOAT_STYLE, '<w10:wrap type="square"/>').replace("<w:object", '<w:object xmlns:w10="urn:schemas-microsoft-com:office:word"'), OLE_RELS, { "word/media/image1.png": bin(PNG8), "word/embeddings/oleObject1.bin": OLE_DATA });
const vmlPict = (imagedata: string) => `<w:r><w:pict><v:shape id="_x0000_i1026" type="#_x0000_t75" style="width:60pt;height:30pt">${imagedata}</v:shape></w:pict></w:r>`;
const DOCX_VML_EXT = docx(vmlPict('<v:imagedata r:id="rId7" o:title=""/>'), `<Relationship Id="rId7" Type="${REL}/image" Target="file:///C:/pics/logo.png" TargetMode="External"/>`);
const DOCX_VML_HREF = docx(vmlPict('<v:imagedata r:id="rId5" o:href="file:///C:/pics/logo.png" o:title=""/>'), `<Relationship Id="rId5" Type="${REL}/image" Target="media/image1.png"/>`, { "word/media/image1.png": bin(PNG8) });
const drawing = (blip: string) =>
  `<w:r><w:drawing><wp:inline><wp:extent cx="762000" cy="381000"/><wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="762000" cy="381000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const LINK_REL = `<Relationship Id="rId7" Type="${REL}/image" Target="file:///C:/pics/logo.png" TargetMode="External"/>`;
const DOCX_LINK = docx(drawing('<a:blip r:link="rId7"/>'), LINK_REL);
const DOCX_LINK_STORED = docx(drawing('<a:blip r:embed="rId5" r:link="rId7"/>'), `${LINK_REL}<Relationship Id="rId5" Type="${REL}/image" Target="media/image1.png"/>`, { "word/media/image1.png": bin(PNG8) });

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
const ODT_LINK = odt(`<draw:frame draw:name="Image1" svg:width="2cm" svg:height="1cm" text:anchor-type="as-char"><draw:image xlink:href="../pics/logo.png" ${XL}/></draw:frame>`);

/** A PNG picture's PICF as the .doc writer stores it. */
function pngPicf(): string {
  const body = docToParts(htmlToDoc(`<p><img src="data:image/png;base64,${PNG8}" width="80" height="40"></p>`)).body;
  return /data-doc-pic="([^"]+)"/.exec(body)![1]!;
}
const b64 = (u: Uint8Array) => btoa(String.fromCharCode(...u));
/** A PICF with an empty shape container: no picture stored, only room for a link. */
function barePicf(): Uint8Array {
  const bare = new Uint8Array(76);
  const dv = new DataView(bare.buffer);
  dv.setUint32(0, 76, true); dv.setUint16(4, 68, true); dv.setUint16(6, 0x64, true);
  dv.setInt16(28, 1200, true); dv.setInt16(30, 600, true); dv.setUint16(32, 1000, true); dv.setUint16(34, 1000, true);
  dv.setUint16(68, 0xf, true); dv.setUint16(70, 0xf004, true);
  return bare;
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
  const answer = async (text: string) => {
    await new Promise((r) => setTimeout(r, 0));
    const input = host.querySelector<HTMLInputElement>(".rdoc-ask input")!;
    input.value = text;
    host.querySelector<HTMLButtonElement>(".rdoc-ask .docxedit-dialog-primary")!.click();
    await new Promise((r) => setTimeout(r, 0));
  };
  return { host, ed, img, bar, btn, drag, answer, done: () => { ed.destroy(); host.remove(); } };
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
    expect(shown(m.btn("Wrap text"))).toBe(true); // its v:shape can float
    m.done();
  });

  it("wraps a .docx object as a floating VML shape a reopened file keeps", async () => {
    const m = mount(createDocxEditor, DOCX_OLE);
    m.btn("Wrap text").click();
    m.btn("Center").click();
    const out = await m.ed.getBytes();
    const xml = docXml(out);
    expect(xml).toMatch(/<v:shape [^>]*style="position:absolute;mso-position-horizontal:center;mso-position-horizontal-relative:text;margin-top:0pt;mso-position-vertical-relative:text;width:72pt;height:36pt"/);
    expect(xml).toMatch(/<w10:wrap [^>]*type="square"/);
    expect(unzipSync(out)["word/embeddings/oleObject1.bin"]).toEqual(OLE_DATA);
    const again = mount(createDocxEditor, out);
    expect([again.img.getAttribute("data-rdoc-wrap"), again.img.getAttribute("data-rdoc-align")]).toEqual(["square", "center"]);
    expect(again.img.getAttribute("data-rdoc-ole")).toBe("Excel.Sheet.12");
    again.btn("In line with text").click();
    const back = docXml(await again.ed.getBytes());
    expect(back).toMatch(/<v:shape [^>]*style="width:72pt;height:36pt"/);
    expect(back).not.toContain("w10:wrap");
    again.done();
    m.done();
  });

  it("puts a .docx object behind the text at its place, and keeps an untouched one as read", async () => {
    const m = mount(createDocxEditor, DOCX_OLE);
    m.btn("Behind text").click();
    const xml = docXml(await m.ed.getBytes());
    expect(xml).toMatch(/<v:shape [^>]*style="position:absolute;margin-left:[-\d.]+pt;margin-top:[-\d.]+pt;mso-position-horizontal-relative:text;mso-position-vertical-relative:text;z-index:-\d+;width:72pt;height:36pt"/);
    m.done();
    const f = mount(createDocxEditor, DOCX_OLE_FLOAT);
    expect(f.img.getAttribute("data-rdoc-wrap")).toBe("square");
    expect([f.img.getAttribute("data-rdoc-absx"), f.img.getAttribute("data-rdoc-x")]).toEqual(["1", "246"]);
    const kept = docXml(await f.ed.getBytes());
    expect(kept).toContain(`style="${FLOAT_STYLE}"`);
    expect(kept).toMatch(/<w10:wrap [^>]*type="square"/);
    f.done();
  });

  it("floats a plain VML picture as read, behind or tight, and wraps it again from the bar", async () => {
    const W10 = 'xmlns:w10="urn:schemas-microsoft-com:office:word"';
    const pict = (style: string, inner: string, attrs = "") => docx(`<w:r><w:pict ${W10}><v:shape id="_x0000_s1026" type="#_x0000_t75" style="${style}"${attrs}><v:imagedata r:id="rId5" o:title=""/>${inner}</v:shape></w:pict></w:r>`, `<Relationship Id="rId5" Type="${REL}/image" Target="media/image1.png"/>`, { "word/media/image1.png": bin(PNG8) });
    const behind = mount(createDocxEditor, pict("position:absolute;margin-left:20pt;margin-top:10pt;width:60pt;height:30pt;z-index:-251;mso-position-horizontal-relative:text;mso-position-vertical-relative:text", '<w10:wrap type="none"/>'));
    expect(behind.img.getAttribute("data-rdoc-wrap")).toBe("behind");
    expect(behind.img.hasAttribute("data-rdoc-inline-only")).toBe(false);
    expect(docXml(await behind.ed.getBytes())).toContain("z-index:-251");
    behind.btn("In front of text").click();
    expect(docXml(await behind.ed.getBytes())).toMatch(/<v:shape [^>]*style="position:absolute;[^"]*z-index:\d+;width:60pt;height:30pt"/);
    behind.done();
    const tight = mount(createDocxEditor, pict("position:absolute;margin-left:20pt;margin-top:10pt;width:60pt;height:30pt;mso-position-horizontal-relative:text;mso-position-vertical-relative:text", '<w10:wrap type="tight"/>', ' wrapcoords="0 0 21600 0 21600 21600 0 21600 0 0"'));
    expect(tight.img.getAttribute("data-rdoc-wrap")).toBe("tight");
    const kept = docXml(await tight.ed.getBytes());
    expect(kept).toMatch(/<w10:wrap [^>]*type="tight"/);
    expect(kept).toContain('wrapcoords="0 0 21600 0 21600 21600 0 21600 0 0"');
    tight.done();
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
    expect(shown(m.btn("Wrap text"))).toBe(true);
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

describe("floating .doc object", { timeout: 30000 }, () => {
  it("floats a .doc object as a shape naming its storage, and puts it back in line", async () => {
    const m = mount(createDocEditor, docWithObject());
    m.btn("Wrap text").click();
    m.btn("Align right").click();
    const out = await m.ed.getBytes();
    const body = docToParts(out).body;
    expect(body).toMatch(/<img src="data:image\/png;base64,[^"]+"[^>]*data-rdoc-wrap="square" data-rdoc-align="right"[^>]*data-doc-blip="[^"]+" class="doc-ole" data-doc-ole="42" data-doc-ole-instr=" EMBED Package "/);
    const st = readCfbStorage(out, ["ObjectPool", "_42"])!;
    expect((st.children.find((c) => c.name === "CONTENTS") as { data: Uint8Array }).data).toEqual(OLE_DATA);
    const again = mount(createDocEditor, out);
    expect(again.img.hasAttribute("data-rdoc-ole")).toBe(true);
    expect(shown(again.btn("Object size"))).toBe(true);
    again.btn("In line with text").click();
    const back = await again.ed.getBytes();
    expect(docToParts(back).body).toMatch(/<img class="doc-ole" data-doc-ole="42"[^>]*data-doc-pic="[^"]+"/);
    expect(readCfbStorage(back, ["ObjectPool", "_42"])).not.toBeNull();
    again.done();
    m.done();
  });
});

// --- linked pictures --------------------------------------------------------------------------
describe("linked picture bar", { timeout: 30000 }, () => {
  it("offers Change link and Replace, not Embed, for a .docx link with no stored copy", async () => {
    const m = mount(createDocxEditor, DOCX_LINK);
    expect(m.img.getAttribute("data-rdoc-link")).toBe("file:///C:/pics/logo.png");
    expect(shown(m.btn("Embed picture"))).toBe(false);
    expect(shown(m.btn("Change picture link"))).toBe(true);
    expect(shown(m.btn("Replace picture"))).toBe(true);
    m.btn("Change picture link").click();
    await m.answer("https://example.com/new.png");
    const out = await m.ed.getBytes();
    const rels = docXml(out, "word/_rels/document.xml.rels");
    const id = /r:link="([^"]+)"/.exec(docXml(out))![1];
    expect(rels).toMatch(new RegExp(`Id="${id}"[^>]*Target="https://example.com/new.png"[^>]*TargetMode="External"`));
    m.done();
  });

  it("embeds a .docx link from the copy stored with it", async () => {
    const m = mount(createDocxEditor, DOCX_LINK_STORED);
    expect(m.img.getAttribute("src")).toContain(PNG8.slice(0, 30));
    expect(shown(m.btn("Embed picture"))).toBe(true);
    m.btn("Embed picture").click();
    expect(m.img.hasAttribute("data-rdoc-link")).toBe(false);
    const xml = docXml(await m.ed.getBytes());
    expect(xml).toContain('r:embed="rId5"');
    expect(xml).not.toContain("r:link");
    m.done();
  });

  it("embeds a .docx link replaced from a file", async () => {
    const m = mount(createDocxEditor, DOCX_LINK);
    const file = new File([bin(PNG42)], "new.png", { type: "image/png" });
    const click = HTMLInputElement.prototype.click;
    HTMLInputElement.prototype.click = function (this: HTMLInputElement) {
      if (this.type !== "file") return click.call(this);
      Object.defineProperty(this, "files", { value: [file] });
      this.dispatchEvent(new Event("change"));
    };
    try { m.btn("Replace picture").click(); } finally { HTMLInputElement.prototype.click = click; }
    await new Promise((r) => setTimeout(r, 20));
    const xml = docXml(await m.ed.getBytes());
    expect(xml).toMatch(/r:embed="/);
    expect(xml).not.toContain("r:link");
    m.done();
  });

  it("relinks an .odt picture and embeds one replaced from a file", async () => {
    const m = mount(createOdtEditor, ODT_LINK);
    expect(m.img.getAttribute("data-rdoc-link")).toBe("../pics/logo.png");
    expect(shown(m.btn("Embed picture"))).toBe(false);
    m.btn("Change picture link").click();
    await m.answer("../pics/other.png");
    expect(docXml(await m.ed.getBytes(), "content.xml")).toContain('xlink:href="../pics/other.png"');
    const file = new File([bin(PNG42)], "new.png", { type: "image/png" });
    const click = HTMLInputElement.prototype.click;
    HTMLInputElement.prototype.click = function (this: HTMLInputElement) {
      if (this.type !== "file") return click.call(this);
      Object.defineProperty(this, "files", { value: [file] });
      this.dispatchEvent(new Event("change"));
    };
    try { m.btn("Replace picture").click(); } finally { HTMLInputElement.prototype.click = click; }
    await new Promise((r) => setTimeout(r, 20));
    const out = await m.ed.getBytes();
    const href = /<draw:image [^>]*xlink:href="([^"]+)"/.exec(docXml(out, "content.xml"))![1]!;
    expect(href).toMatch(/^Pictures\//);
    expect(unzipSync(out)[href]).toEqual(bin(PNG42));
    m.done();
  });

  it("relinks a VML picture linked by an external relationship", async () => {
    const m = mount(createDocxEditor, DOCX_VML_EXT);
    expect(m.img.getAttribute("data-rdoc-link")).toBe("file:///C:/pics/logo.png");
    expect(shown(m.btn("Embed picture"))).toBe(false);
    expect(shown(m.btn("Change picture link"))).toBe(true);
    m.btn("Change picture link").click();
    await m.answer("https://example.com/new.png");
    const out = await m.ed.getBytes();
    const id = /<v:imagedata [^>]*r:id="([^"]+)"/.exec(docXml(out))![1];
    expect(docXml(out, "word/_rels/document.xml.rels")).toMatch(new RegExp(`Id="${id}"[^>]*Target="https://example.com/new.png"[^>]*TargetMode="External"`));
    expect(docXml(out)).toMatch(/<v:shape [^>]*style="width:60pt;height:30pt"/);
    m.done();
  });

  it("relinks and embeds a VML picture linked by o:href beside its stored copy", async () => {
    const m = mount(createDocxEditor, DOCX_VML_HREF);
    expect(m.img.getAttribute("data-rdoc-link")).toBe("file:///C:/pics/logo.png");
    expect(m.img.getAttribute("src")).toContain(PNG8.slice(0, 30));
    m.btn("Change picture link").click();
    await m.answer("file:///D:/art/new.png");
    expect(docXml(await m.ed.getBytes())).toMatch(/<v:imagedata [^>]*o:href="file:\/\/\/D:\/art\/new.png"/);
    m.btn("Embed picture").click();
    const xml = docXml(await m.ed.getBytes());
    expect(xml).toMatch(/<v:imagedata [^>]*r:id="rId5"/);
    expect(xml).not.toContain("o:href");
    m.done();
  });

  it("relinks a .doc picture with no stored copy", async () => {
    const raw = setPicfLink(barePicf(), "C:\\pics\\logo.gif");
    expect(picfLink(raw)).toBe("C:\\pics\\logo.gif");
    const bytes = htmlToDoc(`<p>a<img src="x" data-doc-pic="${b64(raw)}" data-rdoc-link="C:\\pics\\logo.gif" data-rdoc-nodata="1">b</p>`);
    const m = mount(createDocEditor, bytes);
    expect(m.img.getAttribute("data-rdoc-link")).toBe("C:\\pics\\logo.gif");
    expect(shown(m.btn("Embed picture"))).toBe(false);
    m.btn("Change picture link").click();
    await m.answer("D:\\art\\new.gif");
    expect(docToParts(await m.ed.getBytes()).body).toContain('data-rdoc-link="D:\\art\\new.gif"');
    m.done();
  });

  it("embeds a .doc picture linked with a stored copy, which can then float", async () => {
    const raw = setPicfLink(bin(pngPicf()), "C:\\pics\\logo.png");
    const bytes = htmlToDoc(`<p>a<img src="data:image/png;base64,${PNG8}" data-doc-pic="${b64(raw)}" data-doc-size="80,40" data-rdoc-link="C:\\pics\\logo.png" width="80" height="40">b</p>`);
    const m = mount(createDocEditor, bytes);
    expect(m.img.getAttribute("data-rdoc-link")).toBe("C:\\pics\\logo.png");
    m.btn("Embed picture").click();
    expect(shown(m.btn("Wrap text"))).toBe(true);
    const back = docToParts(await m.ed.getBytes()).body;
    expect(back).not.toContain("data-rdoc-link");
    expect(back).toContain(`<img src="data:image/png;base64,${PNG8}`);
    m.done();
  });

  it("floats a linked .doc picture, with or without a stored copy, and keeps the link", async () => {
    const raw = setPicfLink(bin(pngPicf()), "C:\\pics\\logo.png");
    const stored = htmlToDoc(`<p>a<img src="data:image/png;base64,${PNG8}" data-doc-pic="${b64(raw)}" data-doc-size="80,40" data-rdoc-link="C:\\pics\\logo.png" width="80" height="40">b</p>`);
    const m = mount(createDocEditor, stored);
    expect(shown(m.btn("Wrap text"))).toBe(true);
    m.btn("Wrap text").click();
    const body = docToParts(await m.ed.getBytes()).body;
    expect(body).toMatch(new RegExp(`<img src="data:image/png;base64,${PNG8.replace(/[+/]/g, "\\$&")}"[^>]*data-rdoc-wrap="square"[^>]*data-rdoc-link="C:\\\\pics\\\\logo.png"`));
    expect(body).not.toContain("data-rdoc-nodata");
    m.done();

    const nodata = htmlToDoc(`<p>a<img src="x" data-doc-pic="${b64(setPicfLink(barePicf(), "C:\\pics\\logo.gif"))}" data-rdoc-link="C:\\pics\\logo.gif" data-rdoc-nodata="1">b</p>`);
    const n = mount(createDocEditor, nodata);
    n.btn("Behind text").click();
    const out = await n.ed.getBytes();
    expect(docToParts(out).body).toMatch(/<img src="data:image\/svg\+xml[^"]*logo\.gif[^"]*"[^>]*data-rdoc-wrap="behind"[^>]*data-rdoc-link="C:\\pics\\logo.gif" data-rdoc-nodata="1"/);
    const again = mount(createDocEditor, out);
    expect(shown(again.btn("Change picture link"))).toBe(true);
    again.btn("In line with text").click();
    const back = docToParts(await again.ed.getBytes()).body;
    expect(back).toMatch(/<img [^>]*data-doc-pic="[^"]+"[^>]*data-rdoc-link="C:\\pics\\logo.gif" data-rdoc-nodata="1"/);
    expect(back).not.toContain("data-rdoc-wrap");
    again.done();
    n.done();
  });
});
