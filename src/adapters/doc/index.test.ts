import { gunzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import type { Note } from "../../core/types";
import { isCfb, readCfb, writeCfb } from "./cfb";
import { FC, parseFib, parsePieceTable, readPieceText } from "./fib";
import { docDefaultLang, docHeadingStyles, docToHtml, docToParts, parseSepx } from "./read";
import { EQUATION_DOC_GZ_B64, HEADER_TEXTBOX_DOC_GZ_B64, SHAPE_DOC_GZ_B64, STYLE_ALIGN_DOC_GZ_B64, TEXTBOX_DOC_GZ_B64 } from "./textbox.fixture";
import { htmlToDoc } from "./write";
import { createDocAdapter } from "./index";

// The text boxes and shapes of some HTML: their source bytes, their text, whether laid out inline,
// and the paragraph text around them.
const boxes = (html: string) => Array.from(new DOMParser().parseFromString(html, "text/html").querySelectorAll<HTMLElement>(".docx-shape, div.docx-textbox")).map((b) => ({
  raw: b.getAttribute("data-doc-shape") ?? undefined,
  text: (b.querySelector(".docx-shape-body") ?? b).textContent ?? "",
  inline: b.getAttribute("data-doc-inline") === "1",
  para: (() => { const p = b.parentElement?.closest("p")?.cloneNode(true) as HTMLElement | undefined; p?.querySelectorAll(".docx-shape").forEach((x) => x.remove()); return p?.textContent ?? ""; })(),
}));

describe("cfb", () => {
  it("round-trips stream content (padded to regular sectors)", () => {
    // The writer keeps streams in regular sectors (padded to >= the 4096 mini cutoff), so
    // content is preserved as a prefix; readers use the FIB's fc/lcb, not the padded size.
    const streams = [
      { name: "WordDocument", data: new Uint8Array([1, 2, 3, 4, 5]) },
      { name: "1Table", data: new Uint8Array(300).fill(7) },
    ];
    const built = writeCfb(streams);
    expect(isCfb(built)).toBe(true);
    const back = readCfb(built);
    expect(Array.from(back.get("WordDocument")!.subarray(0, 5))).toEqual([1, 2, 3, 4, 5]);
    expect(back.get("1Table")!.subarray(0, 300).every((b) => b === 7)).toBe(true);
  });

  it("prefers a top-level stream over a same-named one nested in a storage", () => {
    // Real .doc files (e.g. one with an embedded OLE object under an ObjectPool) carry a second
    // "WordDocument" inside the nested object. A flat directory scan can pick the wrong one; the
    // reader must resolve names via the directory tree so the top-level stream wins.
    const SEC = 512;
    const ENDOFCHAIN = 0xfffffffe, FREESECT = 0xffffffff, FATSECT = 0xfffffffd, NOSTREAM = 0xffffffff;
    // Sectors: 0=FAT, 1=directory, 2..11=top WordDocument (>=4096 -> regular), 12..21=nested.
    const buf = new Uint8Array(SEC * 23);
    const dv = new DataView(buf.buffer);
    buf.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0); // CFB magic
    dv.setUint16(30, 9, true); // sector shift -> 512
    dv.setUint16(32, 6, true); // mini shift -> 64
    dv.setUint32(44, 1, true); // one FAT sector
    dv.setUint32(48, 1, true); // first directory sector
    dv.setUint32(56, 4096, true); // mini cutoff
    dv.setUint32(60, ENDOFCHAIN, true); // first mini FAT
    dv.setUint32(68, ENDOFCHAIN, true); // first DIFAT sector
    for (let i = 0; i < 109; i++) dv.setUint32(76 + i * 4, FREESECT, true);
    dv.setUint32(76, 0, true); // DIFAT[0] -> FAT is in sector 0
    const secOff = (s: number) => (s + 1) * SEC;
    const fat = (s: number, v: number) => dv.setUint32(secOff(0) + s * 4, v, true);
    for (let s = 0; s < 128; s++) fat(s, FREESECT);
    fat(0, FATSECT); fat(1, ENDOFCHAIN);
    for (let s = 2; s <= 10; s++) fat(s, s + 1); fat(11, ENDOFCHAIN); // top chain 2..11
    for (let s = 12; s <= 20; s++) fat(s, s + 1); fat(21, ENDOFCHAIN); // nested chain 12..21
    const entry = (i: number, name: string, type: number, left: number, right: number, child: number, start: number, size: number) => {
      const b = secOff(1) + i * 128;
      for (let j = 0; j < name.length; j++) dv.setUint16(b + j * 2, name.charCodeAt(j), true);
      dv.setUint16(b + 64, (name.length + 1) * 2, true); // name length incl. terminator
      buf[b + 66] = type;
      dv.setUint32(b + 68, left, true);
      dv.setUint32(b + 72, right, true);
      dv.setUint32(b + 76, child, true);
      dv.setUint32(b + 116, start, true);
      dv.setUint32(b + 120, size, true);
    };
    // Root -> child "OP" (storage). OP's right sibling is the top-level WordDocument; OP's child
    // is the nested WordDocument. So both are reachable, at different depths.
    entry(0, "Root Entry", 5, NOSTREAM, NOSTREAM, 1, ENDOFCHAIN, 0);
    entry(1, "OP", 1, NOSTREAM, 2, 3, 0, 0);
    entry(2, "WordDocument", 2, NOSTREAM, NOSTREAM, NOSTREAM, 2, 5000); // top-level
    entry(3, "WordDocument", 2, NOSTREAM, NOSTREAM, NOSTREAM, 12, 5000); // nested in OP
    buf.set([0x54, 0x4f, 0x50, 0x21], secOff(2)); // "TOP!" at start of top data
    buf.set([0x4e, 0x45, 0x53, 0x54], secOff(12)); // "NEST" at start of nested data
    const streams = readCfb(buf);
    expect(Array.from(streams.get("WordDocument")!.subarray(0, 4))).toEqual([0x54, 0x4f, 0x50, 0x21]);
  });
});

describe("doc write -> read round trip", () => {
  it("preserves text and paragraphs", () => {
    const doc = htmlToDoc("<p>First para.</p><p>Second para.</p>");
    expect(isCfb(doc)).toBe(true);
    const html = docToHtml(doc);
    expect(html).toContain("First para.");
    expect(html).toContain("Second para.");
    expect((html.match(/<p/g) || []).length).toBe(2);
  });

  it("preserves bold / italic / underline", () => {
    const html = docToHtml(htmlToDoc("<p>a <b>bold</b> <i>it</i> <u>un</u> z</p>"));
    expect(html).toMatch(/font-weight:bold[^<]*>bold/);
    expect(html).toMatch(/font-style:italic[^<]*>it/);
    expect(html).toMatch(/text-decoration:underline[^<]*>un/);
  });

  it("preserves alignment, size and colour", () => {
    const html = docToHtml(
      htmlToDoc('<p style="text-align:center">mid</p><p><span style="font-size:20pt;color:#cc0000">big red</span></p>'),
    );
    expect(html).toContain("text-align:center");
    expect(html).toContain("font-size:20pt");
    expect(html).toContain("color:#cc0000");
  });

  it("preserves font family and highlight", () => {
    const html = docToHtml(
      htmlToDoc('<p><span style="font-family:Arial">a</span> <span style="background-color:#ffff00">b</span></p>'),
    );
    expect(html).toMatch(/font-family:Arial/);
    expect(html).toContain("background-color:#ffff00");
  });

  it("preserves hyperlinks as HYPERLINK fields", () => {
    const html = docToHtml(htmlToDoc('<p>see <a href="https://ex.com/p">here</a> ok</p>'));
    expect(html).toMatch(/<a href="https:\/\/ex\.com\/p">/);
    expect(html).toContain("here");
    expect(html).toContain("ok");
  });

  it("preserves headings as h1-h6", () => {
    const html = docToHtml(htmlToDoc("<h1>Title</h1><h2>Sub</h2><p>Body.</p>"));
    expect(html).toMatch(/<h1>Title<\/h1>/);
    expect(html).toMatch(/<h2>Sub<\/h2>/);
    expect(html).toContain("<p>Body.</p>");
  });

  it("preserves bullet and numbered lists", () => {
    const html = docToHtml(htmlToDoc("<ul><li>a</li><li>b</li></ul><ol><li>x</li><li>y</li></ol>"));
    expect(html).toMatch(/<ul><li[^>]*>a<\/li><li[^>]*>b<\/li><\/ul>/);
    expect(html).toMatch(/<ol><li[^>]*>x<\/li><li[^>]*>y<\/li><\/ol>/);
  });

  it("preserves tables", () => {
    const html = docToHtml(htmlToDoc("<p>x</p><table><tr><td>A1</td><td>B1</td></tr><tr><td>A2</td><td>B2</td></tr></table><p>y</p>"));
    expect(html).toMatch(/<table[^>]*><tr><td[^>]*>A1<\/td><td[^>]*>B1<\/td><\/tr>/);
    expect(html).toContain("A2");
    expect(html).toContain("B2");
  });

  it("ends a document that ends in a table with a paragraph outside it", () => {
    // Word and LibreOffice need the last paragraph mark outside any table, or the table is dropped.
    const s = readCfb(htmlToDoc("<table><tr><td>A</td><td>B</td></tr></table>"));
    const wd = s.get("WordDocument")!;
    const fib = parseFib(wd);
    const text = readPieceText(wd, parsePieceTable(s.get(fib.tableStream)!, fib.fc(FC.clx).fc, fib.fc(FC.clx).lcb));
    expect(text).toMatch(/\x07\x07\r$/);
  });

  it("saves a table row too wide for one property page (sprmPHugePapx)", () => {
    const cells = Array.from({ length: 30 }, (_, i) => `<td style="background-color:#00ff00">c${i}</td>`).join("");
    const html = docToHtml(htmlToDoc(`<table><tr>${cells}</tr><tr>${cells}</tr></table><p>after</p>`));
    const row = /<tr>(.*?)<\/tr>/.exec(html)![1]!;
    expect(row.match(/<td/g)!.length).toBe(30);
    expect(row).toContain("background-color:#00ff00");
    expect(html).toContain("after");
  });

  it("keeps the page size and orientation when saving with the geometry untouched", () => {
    const landscape = { widthPx: 1123, heightPx: 794, margin: { top: 96, right: 96, bottom: 96, left: 96 } };
    const adapter = createDocAdapter(htmlToDoc("<p>wide</p>", landscape));
    const doc = adapter.read();
    const edits = { reactions: [], replies: [], done: new Map(), deletedComments: [], edited: [] };
    const page = docToParts(adapter.write(doc.body.replace("wide", "wide!"), [], edits, undefined, undefined, doc.notes)).page!;
    expect(page.widthPx).toBeGreaterThan(page.heightPx);
    expect(Math.round(page.widthPx)).toBe(1123);
  });

  it("writes line breaks but not the <br> that only holds a block open", () => {
    const s = readCfb(htmlToDoc("<p>a<br>b</p><p>c<br></p><p>d<br><br></p>"));
    const wd = s.get("WordDocument")!;
    const fib = parseFib(wd);
    const text = readPieceText(wd, parsePieceTable(s.get(fib.tableStream)!, fib.fc(FC.clx).fc, fib.fc(FC.clx).lcb));
    expect(text.slice(0, fib.ccpText)).toBe("a\x0bb\rc\rd\x0b\r");
    expect(docToHtml(htmlToDoc("<p>d<br><br></p>"))).toContain("d<br><br>");
  });

  it("keeps a cell's paragraphs apart, and its list items", () => {
    const html = docToHtml(htmlToDoc("<table><tr><td><p>one</p><p>two</p></td><td><ol><li>a</li><li>b</li></ol></td><td>x</td></tr></table>"));
    const row = /<tr>(.*?)<\/tr>/.exec(html)![1]!;
    expect(row.match(/<td/g)!.length).toBe(3);
    expect(row).toMatch(/<td[^>]*><p>one<\/p><p>two<\/p><\/td>/);
    expect(row).toMatch(/<p data-doc-ilfo="\d+" data-doc-ilvl="0"[^>]*><span class="doc-numlabel"[^>]*>1\. <\/span>a<\/p><p [^>]*><span [^>]*>2\. <\/span>b<\/p>/);
  });

  it("declares its FIB the way Word for the web accepts: nFib 0x0101, 136 pairs, no cswNew", () => {
    const w = readCfb(htmlToDoc("<p>x</p>")).get("WordDocument")!;
    const dv = new DataView(w.buffer, w.byteOffset, w.byteLength);
    const csw = dv.getUint16(32, true);
    const cslw = dv.getUint16(34 + csw * 2, true);
    const rg = 34 + csw * 2 + 2 + cslw * 4;
    expect(dv.getUint16(2, true)).toBe(0x0101);
    expect(dv.getUint16(rg, true)).toBe(136);
    expect(dv.getUint16(rg + 2 + 136 * 8, true)).toBe(0); // cswNew
  });

  it("writes a Dop, keeping the edited file's note numbering", () => {
    const dopOf = (b: Uint8Array) => {
      const s = readCfb(b);
      const fib = parseFib(s.get("WordDocument")!);
      const { fc, lcb } = fib.fc(FC.dop);
      return s.get(fib.tableStream)!.slice(fc, fc + lcb);
    };
    const fresh = dopOf(htmlToDoc("<p>x</p>"));
    expect(fresh.length).toBe(610);
    expect(fresh[52]).toBe(0x04); // endnotes start at 1
    // An edited file whose footnotes are numbered with roman numerals keeps that setting.
    const s = readCfb(htmlToDoc("<p>x</p>"));
    const fib = parseFib(s.get("WordDocument")!);
    const table = s.get(fib.tableStream)!.slice();
    table[fib.fc(FC.dop).fc + 54] = 0x08; // nfcFtnRef = lower roman
    const src = writeCfb([...s].map(([name, data]) => ({ name, data: name === fib.tableStream ? table : data })));
    expect(dopOf(htmlToDoc("<p>y</p>", undefined, undefined, undefined, undefined, { source: src }))[54]).toBe(0x08);
  });

  it("keeps capitals and small capitals", () => {
    const html = docToHtml(htmlToDoc('<p><span style="text-transform:uppercase">loud</span> <span style="font-variant:small-caps">quiet</span></p>'));
    expect(html).toMatch(/<span style="[^"]*text-transform:uppercase[^"]*">loud<\/span>/);
    expect(html).toMatch(/<span style="[^"]*font-variant:small-caps[^"]*">quiet<\/span>/);
  });

  it("keeps the even-page and first-page headers and footers, and a footer of only a number", () => {
    const hf = { header: "<p>odd head</p>", footer: "<p>7</p>", evenHeader: "<p>even head</p>", firstFooter: "<p>first foot</p>", titlePage: true };
    const parts = docToParts(htmlToDoc("<p>body</p>", undefined, undefined, undefined, hf));
    expect(parts.header).toContain("odd head");
    expect(parts.footer).toContain("7");
    expect(parts.hfExtra?.evenHeader).toContain("even head");
    expect(parts.hfExtra?.firstFooter).toContain("first foot");
    expect(parts.hfExtra?.titlePage).toBe(true);
  });

  it("keeps a table in the header", () => {
    const parts = docToParts(htmlToDoc("<p>body</p>", undefined, undefined, undefined, { header: "<table><tr><td>Left</td><td>Right</td></tr></table>" }));
    expect(parts.header).toMatch(/<td[^>]*>Left<\/td><td[^>]*>Right<\/td>/);
  });

  it("keeps the paragraphs of a text box apart", () => {
    const html = docToHtml(htmlToDoc('<p>x</p><div class="docx-textbox"><p>one</p><p>two</p></div>'));
    expect(html).toMatch(/<p>one<\/p><p>two<\/p>/);
  });

  it("keeps a title that shares the table of contents' first paragraph, on its page", () => {
    const toc = '<div class="docx-field-toc"><div class="docx-field-toc-row toc-h1"><span class="docx-field-toc-text">Alpha</span><span class="docx-field-toc-page">2</span></div></div>';
    const s = readCfb(htmlToDoc(`<p>MYTITLE</p>${toc}<h1>Alpha</h1>`));
    // Turn the title's paragraph mark into a page break, so the TOC field starts in its paragraph.
    const wd = s.get("WordDocument")!.slice();
    const at = new TextDecoder("utf-16le").decode(wd).indexOf("MYTITLE\r") * 2 + 14;
    wd[at] = 0x0c;
    const html = docToHtml(writeCfb([...s].map(([name, data]) => ({ name, data: name === "WordDocument" ? wd : data }))));
    // Word keeps the entries on the title's page: the break right before the field adds none.
    expect(html).toMatch(/<p>MYTITLE<\/p><div class="docx-field-toc"/);
  });

  it("ends a table of contents at its own field end, past its entries' nested fields", () => {
    const toc = '<div class="docx-field-toc"><div class="docx-field-toc-row toc-h1"><span class="docx-field-toc-text">Alpha</span><span class="docx-field-toc-page">2</span></div></div>';
    const s = readCfb(htmlToDoc(`${toc}<p><a href="http://example.com/">Stale</a> 3</p><p>Z</p><p>After.</p><h1>Alpha</h1>`));
    // Move the TOC's end past a hyperlink entry, as Word nests HYPERLINK/PAGEREF in each entry.
    const wd = s.get("WordDocument")!.slice();
    const text = new TextDecoder("utf-16le").decode(wd);
    const tocEnd = text.indexOf("\x15", text.indexOf("\x13 TOC"));
    expect(text.slice(tocEnd - 2, tocEnd)).toBe("\t2");
    wd[tocEnd * 2] = 0x20;
    wd[text.indexOf("Z\r") * 2] = 0x15;
    const html = docToHtml(writeCfb([...s].map(([name, data]) => ({ name, data: name === "WordDocument" ? wd : data }))));
    expect(html).not.toContain("Stale");
    expect(html).toMatch(/<div class="docx-field-toc"[^>]*><\/div><p>After\.<\/p>/);
  });

  it("keeps a legacy dropdown form field and its chosen entry", () => {
    // NilPICFAndBinData { lcb, cbHeader 0x44, 62 bytes } + FFData for a dropdown on entry 1.
    const u16 = (n: number) => [n & 0xff, n >> 8];
    const xstz = (t: string) => [...u16(t.length), ...[...t].flatMap((c) => u16(c.charCodeAt(0))), 0, 0];
    const ff = [0xff, 0xff, 0xff, 0xff, ...u16(2 | (1 << 2)), 0, 0, 0, 0, ...xstz("Drop"), ...u16(0), ...[0, 0, 0, 0, 0].flatMap(() => xstz("")),
      0xff, 0xff, ...u16(2), 0, 0, ...["fifi", "riri"].flatMap((t) => [...u16(t.length), ...[...t].flatMap((c) => u16(c.charCodeAt(0)))])];
    const total = 68 + ff.length;
    const raw = new Uint8Array([total & 0xff, total >> 8, 0, 0, 0x44, 0, ...new Array(62).fill(0), ...ff]);
    const span = `<span class="doc-formfield" data-ff-kind="FORMDROPDOWN" data-ff="${btoa(String.fromCharCode(...raw))}" contenteditable="false">riri</span>`;
    const html = docToHtml(htmlToDoc(`<p>Duck: ${span}</p>`));
    // Read back as a form field the editor fills in; older markup still saves.
    expect(html).toMatch(/<span class="rdoc-field" contenteditable="false" data-field="dropdown" data-field-name="Drop" data-field-options="\[&quot;fifi&quot;,&quot;riri&quot;\]" data-field-value="riri" data-ff="[^"]+">riri<\/span>/);
  });

  it("preserves table cell shading (sprmTDefTableShd)", () => {
    const html = docToHtml(htmlToDoc('<table><tr><td style="background-color:#800000">H</td><td style="background-color:#800000">I</td></tr><tr><td>a</td><td>b</td></tr></table>'));
    // header cells keep the fill; the data row stays unshaded
    expect(html).toMatch(/<td[^>]*background-color:#800000[^>]*>H<\/td>/);
    expect(html).toMatch(/<td[^>]*background-color:#800000[^>]*>I<\/td>/);
    expect(html).not.toMatch(/<td[^>]*background-color[^>]*>a<\/td>/);
  });

  it("preserves paragraph spacing (space before / after)", () => {
    const html = docToHtml(htmlToDoc('<p style="margin-top:24px;margin-bottom:12px">s</p>'));
    expect(html).toContain("margin-top:24px");
    expect(html).toContain("margin-bottom:12px");
  });

  it("preserves a floating picture (FSPA anchor + OfficeArt drawing)", () => {
    const png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAFElEQVR42mP8z8BQz0AEYBxVSF+FAP5FDvcfRYWgAAAAAElFTkSuQmCC";
    const html = docToHtml(htmlToDoc(`<p>C<img src="${png}" data-rdoc-wrap="topbottom" data-rdoc-align="center" style="width:120px;height:100px"></p>`));
    const m = html.match(/<img [^>]*data-rdoc-wrap[^>]*>/);
    expect(m).not.toBeNull();
    expect(m![0]).toContain("data:image/png"); // the blip round-trips through the delay stream
    expect(m![0]).toMatch(/width="120"/);
    expect(m![0]).toMatch(/data-rdoc-wrap="topbottom" data-rdoc-align="center"/); // the wrap survives via the FSPA flags
  });

  it("preserves a floating picture in a header", () => {
    const png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAFElEQVR42mP8z8BQz0AEYBxVSF+FAP5FDvcfRYWgAAAAAElFTkSuQmCC";
    const header = `<p>H<img src="${png}" width="90" height="20" data-rdoc-wrap="behind" data-rdoc-x="30" data-rdoc-y="10" data-rdoc-relv="para" style="left:30px;top:10px"></p>`;
    const parts = docToParts(htmlToDoc("<p>body</p>", undefined, undefined, undefined, { header }));
    const m = parts.header.match(/<img [^>]*data-rdoc-wrap[^>]*>/);
    expect(m?.[0]).toMatch(/data:image\/png.*width="90" height="20" data-rdoc-wrap="behind".*left:30px;top:10px/);
    expect(parts.body).not.toContain("data-rdoc-wrap");
  });

  it("reads a header text box back as a floating shape with its text", () => {
    const box = '<span class="docx-shape" contenteditable="false" data-shape-wrap="front" data-shape-align="left" data-shape-z="1" data-shape-relh="margin" data-shape-relv="para" data-shape-x="40" data-shape-y="5" style="left:40px;top:5px"><span class="docx-shape-box" style="width:100px;height:30px;border:1px solid #0000ff"><span class="docx-shape-body" contenteditable="true"><span class="docx-tb-p">Boxed</span></span></span></span>';
    const once = docToParts(htmlToDoc("<p>body</p>", undefined, undefined, undefined, { header: `<p>Head${box}</p>` }));
    const shapeOf = (h: string) => new DOMParser().parseFromString(h, "text/html").querySelector(".docx-shape");
    expect(once.header).not.toContain("docx-textbox");
    expect(shapeOf(once.header)?.textContent).toBe("Boxed");
    expect(shapeOf(once.header)?.getAttribute("data-shape-wrap")).toBe("front");
    const twice = docToParts(htmlToDoc("<p>body</p>", undefined, undefined, undefined, { header: once.header }));
    expect(shapeOf(twice.header)?.textContent).toBe("Boxed");
  });

  it("carries a floating picture it cannot draw back on save, with its blip", () => {
    const png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAFElEQVR42mP8z8BQz0AEYBxVSF+FAP5FDvcfRYWgAAAAAElFTkSuQmCC";
    const s = readCfb(htmlToDoc(`<p>C<img src="${png}" data-rdoc-wrap="topbottom" style="width:120px;height:100px"></p>`));
    const wd = s.get("WordDocument")!.slice();
    const fib = parseFib(wd);
    const table = s.get(fib.tableStream)!.slice();
    // Turn the picture into a metafile the reader cannot show: EMF blip type, no PNG signature.
    const find = (b: Uint8Array, sig: number[]) => b.findIndex((_, i) => sig.every((v, k) => b[i + k] === v));
    const bl = find(wd, [0x1e, 0xf0]);
    wd[bl] = 0x1a;
    wd.set([0x58, 0x58, 0x58, 0x58], find(wd, [0x89, 0x50, 0x4e, 0x47]));
    const bse = find(table, [0x07, 0xf0]) + 6;
    table[bse] = table[bse + 1] = 2;
    const src = writeCfb([...s].map(([name, data]) => ({ name, data: name === "WordDocument" ? wd : name === fib.tableStream ? table : data })));
    const body = docToParts(src).body;
    expect(body).not.toContain("data-rdoc-wrap");
    const blipOf = (h: string) => {
      const raw = Uint8Array.from(atob(/data-doc-shape="([^"]+)"/.exec(h)![1]!), (c) => c.charCodeAt(0));
      const dv = new DataView(raw.buffer);
      const at = 26 + 8 + dv.getUint32(26 + 4, true);
      return { type: dv.getUint16(at + 2, true), bytes: raw.slice(at) };
    };
    const first = blipOf(body);
    expect(first.type).toBe(0xf01a);
    // Saved again, the shape still shows that blip.
    const again = blipOf(docToParts(htmlToDoc(body)).body);
    expect(again.type).toBe(0xf01a);
    expect(again.bytes).toEqual(first.bytes);
  });

  it("keeps a footer that holds only a page number field", () => {
    const footer = '<p><span class="docx-field" data-field="PAGE" contenteditable="false"></span></p>';
    const parts = docToParts(htmlToDoc("<p>body</p>", undefined, undefined, undefined, { footer }));
    expect(parts.footer).toContain('data-field="PAGE"');
  });

  it("draws a horizontal-rule picture as a rule and labels a linked picture", () => {
    // A PICF (68-byte header) whose shape container holds one property table.
    const picf = (mm: number, props: [number, number][], complex: Uint8Array = new Uint8Array(0)) => {
      const opt = new Uint8Array(8 + props.length * 6 + complex.length);
      const od = new DataView(opt.buffer);
      od.setUint16(0, (props.length << 4) | 3, true); od.setUint16(2, 0xf00b, true); od.setUint32(4, opt.length - 8, true);
      props.forEach(([id, v], k) => { od.setUint16(8 + k * 6, id, true); od.setUint32(10 + k * 6, v, true); });
      opt.set(complex, 8 + props.length * 6);
      const name = mm === 0x66 ? 1 : 0;
      const out = new Uint8Array(68 + name + 8 + opt.length);
      const dv = new DataView(out.buffer);
      dv.setUint32(0, out.length, true); dv.setUint16(4, 68, true); dv.setUint16(6, mm, true);
      dv.setInt16(28, 4500, true); dv.setInt16(30, 45, true); dv.setUint16(32, 1000, true); dv.setUint16(34, 1000, true);
      dv.setUint16(68 + name, 0xf, true); dv.setUint16(70 + name, 0xf004, true); dv.setUint32(72 + name, opt.length, true);
      out.set(opt, 76 + name);
      return btoa(String.fromCharCode(...out));
    };
    const pic = (raw: string) => `<p>a<span class="doc-pic" data-doc-pic="${raw}" contenteditable="false"></span>b</p>`;
    const hr = docToHtml(htmlToDoc(pic(picf(0x64, [[0x0181, 0x99a8ac], [0x03bf, 0x28002800]]))));
    expect(hr).toMatch(/<span class="doc-pic"[^>]*data-doc-hr="1"[^>]*width:300px/);
    const file = "C:\\pics\\logo.gif";
    const utf16 = new Uint8Array((file.length + 1) * 2);
    for (let i = 0; i < file.length; i++) utf16[i * 2] = file.charCodeAt(i);
    const linked = docToHtml(htmlToDoc(pic(picf(0x66, [[0xc105, utf16.length], [0x0106, 0x0d]], utf16))));
    // a picture the bar can relink or replace: a box naming the file stands in for it
    expect(linked).toMatch(/<img src="data:image\/svg\+xml[^"]*logo\.gif[^"]*" data-doc-pic="[^"]+"[^>]*data-rdoc-link="C:\\pics\\logo.gif" data-rdoc-nodata="1"/);
  });

  it("keeps the source's heading style sizes on save", () => {
    const s = readCfb(htmlToDoc("<h1>Title</h1><p>x</p>"));
    const fib = parseFib(s.get("WordDocument")!);
    const table = s.get(fib.tableStream)!.slice();
    // The source's Heading 1 is 16pt (sprmCHps 32) instead of our default 24pt.
    const stsh = fib.fc(FC.stshf);
    const at = table.findIndex((_, i) => i >= stsh.fc && [0x43, 0x4a, 48, 0].every((v, k) => table[i + k] === v));
    table[at + 2] = 32;
    const src = writeCfb([...s].map(([name, data]) => ({ name, data: name === fib.tableStream ? table : data })));
    expect(docHeadingStyles(src).get(1)?.sizeHalf).toBe(32);
    const saved = htmlToDoc("<h1>Title</h1><p>x</p>", undefined, undefined, undefined, undefined, { source: src });
    expect(docHeadingStyles(saved).get(1)?.sizeHalf).toBe(32);
    expect(docToHtml(saved)).not.toContain("font-size:24pt");
  });

  it("keeps the source's Normal size and font, and gives a heading naming none Normal's", () => {
    // A source whose Normal is 11 pt Arial (ftc 2), with Heading 1's own size removed.
    const s = readCfb(htmlToDoc("<h1>Title</h1><p>x</p>"));
    const fib = parseFib(s.get("WordDocument")!);
    const table = s.get(fib.tableStream)!.slice();
    const stsh = fib.fc(FC.stshf);
    const find = (seq: number[]) => table.findIndex((_, i) => i >= stsh.fc && i < stsh.fc + stsh.lcb && seq.every((v, k) => table[i + k] === v));
    table[find([0x43, 0x4a, 24, 0]) + 2] = 22;
    for (const op of [0x4f, 0x50, 0x51]) table[find([op, 0x4a, 3, 0]) + 2] = 2;
    const h = find([0x43, 0x4a, 48, 0]);
    table[h] = 0x00; table[h + 1] = 0x00; // sprm 0 with a 1-byte operand, then a harmless pad byte
    table[h + 2] = 0; table[h + 3] = 0;
    const src = writeCfb([...s].map(([name, data]) => ({ name, data: name === fib.tableStream ? table : data })));
    const saved = htmlToDoc("<h1>Title</h1><p>x</p>", undefined, undefined, undefined, undefined, { source: src });
    const out = readCfb(saved), ofib = parseFib(out.get("WordDocument")!), ot = out.get(ofib.tableStream)!, os = ofib.fc(FC.stshf);
    const at = ot.findIndex((_, i) => i >= os.fc && ot[i] === 0x43 && ot[i + 1] === 0x4a); // Normal is the first style
    expect(ot[at + 2]).toBe(22);
    expect(docHeadingStyles(saved).get(1)?.sizeHalf).toBe(22);
    expect(docHeadingStyles(saved).get(1)?.font).toBe("Arial");
    // a new document keeps 12 pt
    const fresh = readCfb(htmlToDoc("<p>x</p>")), ff = parseFib(fresh.get("WordDocument")!), ft = fresh.get(ff.tableStream)!, fs = ff.fc(FC.stshf);
    expect(ft[ft.findIndex((_, i) => i >= fs.fc && ft[i] === 0x43 && ft[i + 1] === 0x4a) + 2]).toBe(24);
  });

  it("writes a large document across multiple FKP pages", () => {
    // A single 512-byte FKP page holds only a few dozen runs; this many paragraphs forces the
    // writer to split CHPX/PAPX across pages and the PlcfBte to map each FC range to its page.
    const n = 400;
    const src = Array.from({ length: n }, (_, i) => `<p>Paragraph number ${i} with some <b>bold</b> text.</p>`).join("");
    const html = docToHtml(htmlToDoc(src));
    const paras = html.match(/<p>/g) || [];
    expect(paras.length).toBe(n);
    expect(html).toContain("Paragraph number 0 ");
    expect(html).toContain(`Paragraph number ${n - 1} `);
    expect(html).toMatch(/font-weight:bold">bold</); // formatting survives on a late page
  });

  it("preserves manual page breaks", () => {
    const html = docToHtml(htmlToDoc('<p>a<span data-docx-pagebreak="manual"></span>b</p>'));
    expect(html).toContain('data-docx-pagebreak="manual"');
  });

  it("preserves page geometry, columns and vertical (tategaki)", () => {
    const page = { widthPx: 900, heightPx: 1200, margin: { top: 80, right: 70, bottom: 80, left: 70 }, vertical: true, columns: 2, columnGapPx: 40 };
    const bytes = htmlToDoc("<p>x</p>", page as unknown as Parameters<typeof htmlToDoc>[1]);
    const pg = docToParts(bytes).page!;
    expect(pg.widthPx).toBe(900);
    expect(pg.heightPx).toBe(1200);
    expect(pg.margin.left).toBe(70);
    expect(pg.columns).toBe(2);
    expect(pg.vertical).toBe(true);
  });

  it("preserves footnotes and endnotes as note subdocuments", () => {
    const body =
      '<p>Intro<sup class="docx-fnref" data-fn-id="fn1" data-fn-kind="footnote"></sup> and' +
      '<sup class="docx-fnref" data-fn-id="fn2" data-fn-kind="footnote"></sup> then an' +
      '<sup class="docx-fnref" data-fn-id="en1" data-fn-kind="endnote"></sup> end.</p>';
    const notes: Note[] = [
      { id: "fn1", kind: "footnote", html: "<p>First note.</p>" },
      { id: "fn2", kind: "footnote", html: "<p>Second note.</p>" },
      { id: "en1", kind: "endnote", html: "<p>End note.</p>" },
    ];
    const parts = docToParts(htmlToDoc(body, undefined, notes));
    // Three inline references survive, tagged by kind.
    expect((parts.body.match(/docx-fnref/g) || []).length).toBe(3);
    expect(parts.body).toContain('data-fn-kind="endnote"');
    // Note bodies come back in reference order, footnotes before endnotes.
    expect(parts.notes?.map((n) => n.kind)).toEqual(["footnote", "footnote", "endnote"]);
    expect(parts.notes?.map((n) => n.html.replace(/<[^>]+>/g, ""))).toEqual(["First note.", "Second note.", "End note."]);
  });

  it("writes a field table for fields inside notes", () => {
    const body = '<p>x<sup class="docx-fnref" data-fn-id="fn1" data-fn-kind="footnote"></sup><sup class="docx-fnref" data-fn-id="en1" data-fn-kind="endnote"></sup></p>';
    const field = '<span class="docx-field" data-field="AUTHOR" contenteditable="false">Ann</span>';
    const notes: Note[] = [
      { id: "fn1", kind: "footnote", html: `<p>By ${field}</p>` },
      { id: "en1", kind: "endnote", html: `<p>End ${field}</p>` },
    ];
    const s = readCfb(htmlToDoc(body, undefined, notes));
    const fib = parseFib(s.get("WordDocument")!);
    // begin, separator and end of one field each, plus the terminating CP: 3 * 4 + 4 + 3 * 2 bytes
    expect(fib.fc(FC.plcffldFtn).lcb).toBe(22);
    expect(fib.fc(FC.plcffldEdn).lcb).toBe(22);
  });

  it("keeps a list given through the paragraph style in a style", () => {
    const src = htmlToDoc("<ol><li>a</li><li>b</li></ol>");
    const body = '<h1 data-doc-ilfo="1" data-doc-ilvl="0" data-doc-lstyle="1">T</h1><p data-doc-ilfo="1" data-doc-ilvl="2" data-doc-lstyle="1">x</p>'
      + '<table><tr><td><p data-doc-ilfo="1" data-doc-ilvl="8" data-doc-lstyle="1" data-doc-hstyle="9">c</p></td></tr></table>';
    const html = docToHtml(htmlToDoc(body, undefined, undefined, undefined, undefined, { source: src }));
    expect(html).toMatch(/<h1[^>]*data-doc-lstyle="1"[^>]*>.*T<\/h1>/);
    expect(html).toMatch(/<li[^>]*data-doc-ilvl="2" data-doc-lstyle="1"[^>]*>x<\/li>/);
    expect(html).toMatch(/<td[^>]*><p[^>]*data-doc-ilvl="8" data-doc-lstyle="1" data-doc-hstyle="9"[^>]*>.*c<\/p>/);
  });

  it("numbers list items inside a footnote", () => {
    const body = '<p>x<sup class="docx-fnref" data-fn-id="fn1" data-fn-kind="footnote"></sup></p>';
    const notes: Note[] = [{ id: "fn1", kind: "footnote", html: '<p data-doc-ilfo="2" data-doc-ilvl="0">first</p><p data-doc-ilfo="2" data-doc-ilvl="0">second</p>' }];
    const html = docToParts(htmlToDoc(body, undefined, notes)).notes![0]!.html;
    expect(html).toMatch(/<span class="doc-numlabel"[^>]*>1\. <\/span>first/);
    expect(html).toMatch(/<span class="doc-numlabel"[^>]*>2\. <\/span>second/);
  });

  it("keeps run formatting inside a footnote body", () => {
    const body = '<p>x<sup class="docx-fnref" data-fn-id="fn1" data-fn-kind="footnote"></sup></p>';
    const notes: Note[] = [{ id: "fn1", kind: "footnote", html: "<p>plain <b>bold</b> tail</p>" }];
    const parts = docToParts(htmlToDoc(body, undefined, notes));
    expect(parts.notes?.[0]?.html).toMatch(/font-weight:bold[^<]*>bold/);
  });

  it("preserves comments (author + body) as an annotation subdocument", () => {
    const body =
      '<p>Alpha <span class="docx-comment-ref" data-comment-id="dc1"></span>beta ' +
      '<span class="docx-comment-ref" data-comment-id="dc2"></span>gamma.</p>';
    const comments = [
      { id: "dc1", author: "Alice Smith", text: "First remark." },
      { id: "dc2", author: "Bob Jones", text: "Second remark." },
    ];
    const parts = docToParts(htmlToDoc(body, undefined, undefined, comments));
    expect((parts.body.match(/docx-comment-ref/g) || []).length).toBe(2);
    expect(parts.comments?.map((c) => c.author)).toEqual(["Alice Smith", "Bob Jones"]);
    expect(parts.comments?.map((c) => c.text)).toEqual(["First remark.", "Second remark."]);
  });

  it("keeps footnotes and comments together in the right subdocument order", () => {
    const body =
      '<p>x<sup class="docx-fnref" data-fn-id="fn1" data-fn-kind="footnote"></sup>' +
      '<span class="docx-comment-ref" data-comment-id="dc1"></span>' +
      'y<sup class="docx-fnref" data-fn-id="en1" data-fn-kind="endnote"></sup>z</p>';
    const notes: Note[] = [
      { id: "fn1", kind: "footnote", html: "<p>a note</p>" },
      { id: "en1", kind: "endnote", html: "<p>an endnote</p>" },
    ];
    const comments = [{ id: "dc1", author: "Al", text: "a comment" }];
    const parts = docToParts(htmlToDoc(body, undefined, notes, comments));
    expect(parts.notes?.map((n) => `${n.kind}:${n.html.replace(/<[^>]+>/g, "")}`)).toEqual(["footnote:a note", "endnote:an endnote"]);
    expect(parts.comments?.[0]?.text).toBe("a comment");
    expect((parts.body.match(/docx-fnref/g) || []).length).toBe(2);
    expect((parts.body.match(/docx-comment-ref/g) || []).length).toBe(1);
  });

  it("preserves a header and footer (header/footer subdocument)", () => {
    const bytes = htmlToDoc("<p>Body.</p>", undefined, undefined, undefined, { header: "<p>My header</p>", footer: "<p>My footer</p>" });
    const parts = docToParts(bytes);
    expect(parts.header).toBe("<p>My header</p>");
    expect(parts.footer).toBe("<p>My footer</p>");
    expect(parts.body).toContain("Body.");
  });

  it("supports a footer without a header", () => {
    const parts = docToParts(htmlToDoc("<p>x</p>", undefined, undefined, undefined, { footer: "<p>just a footer</p>" }));
    expect(parts.header).toBeUndefined();
    expect(parts.footer).toBe("<p>just a footer</p>");
  });

  it("does not emit spurious images for a doc without pictures", () => {
    // Picture chars (0x01) only become <img> when a CHPX points at a Data-stream blip; a plain
    // doc has neither, so no image should ever appear.
    expect(docToHtml(htmlToDoc("<p>no image here</p>"))).not.toContain("<img");
  });

  it("round-trips an embedded PNG image (Data stream blip)", () => {
    // A 1x1 PNG as a data URL, written into the Data stream and read back as an <img>.
    const png =
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+M8AAAMBAQDJ/pLvAAAAAElFTkSuQmCC";
    const body = `<p>x</p><p><img src="data:image/png;base64,${png}" style="width:16px;height:16px"></p>`;
    const html = docToHtml(htmlToDoc(body));
    expect(html).toMatch(/<img src="data:image\/png;base64,iVBORw0KGgo/);
  });

  it("round-trips PAGE / NUMPAGES fields", () => {
    const body = '<p>Page <span class="docx-field" data-field="PAGE">1</span> of <span class="docx-field" data-field="NUMPAGES">1</span></p>';
    const html = docToHtml(htmlToDoc(body));
    expect(html).toMatch(/data-field="PAGE"/);
    expect(html).toMatch(/data-field="NUMPAGES"/);
  });

  it("round-trips DATE / TIME / AUTHOR / FILENAME info fields, keeping the cached value", () => {
    const body =
      '<p>Built <span class="docx-field" data-field="DATE" contenteditable="false">2026-01-02</span>' +
      ' at <span class="docx-field" data-field="TIME" contenteditable="false">09:30</span>' +
      ' by <span class="docx-field" data-field="AUTHOR" contenteditable="false">Jane</span>' +
      ' in <span class="docx-field" data-field="FILENAME" contenteditable="false">report.doc</span></p>';
    const html = docToHtml(htmlToDoc(body));
    expect(html).toContain('data-field="DATE"');
    expect(html).toContain('data-field="TIME"');
    expect(html).toContain('data-field="AUTHOR"');
    expect(html).toContain('data-field="FILENAME"');
    // The cached snapshot is preserved inside each span (info fields are not recomputed).
    expect(html).toMatch(/data-field="DATE"[^>]*>2026-01-02</);
    expect(html).toMatch(/data-field="AUTHOR"[^>]*>Jane</);
    expect(html).toMatch(/data-field="FILENAME"[^>]*>report\.doc</);
  });

  it("round-trips ruby (furigana) as an EQ field", () => {
    const html = docToHtml(htmlToDoc("<p>x<ruby>漢字<rt>かんじ</rt></ruby>y</p>"));
    expect(html).toMatch(/<ruby>漢字<rt>かんじ<\/rt><\/ruby>/);
  });

  it("round-trips tracked insertions and deletions", () => {
    const body = '<p>a <ins class="docx-ins" data-author="Al" data-date="2026-07-11">new</ins> b <del class="docx-del" data-author="Bo" data-date="2026-06-01">old</del> c</p>';
    const html = docToHtml(htmlToDoc(body));
    expect(html).toMatch(/<ins class="docx-ins"[^>]*data-author="Al"[^>]*>new<\/ins>/);
    // Deletion author must survive independently of the insertion (distinct rmark sprms).
    expect(html).toMatch(/<del class="docx-del"[^>]*data-author="Bo"[^>]*>old<\/del>/);
  });

  it("round-trips a multi-section document (per-section geometry)", () => {
    const sec1 = JSON.stringify({ w: 794, h: 1123, mt: 76, mr: 76, mb: 76, ml: 76 }).replace(/"/g, "&quot;");
    const body = `<p data-rdoc-secbreak="${sec1}">portrait</p><p>landscape</p>`;
    const page = { widthPx: 1123, heightPx: 794, margin: { top: 76, right: 76, bottom: 76, left: 76 } };
    const parts = docToParts(htmlToDoc(body, page as unknown as Parameters<typeof htmlToDoc>[1]));
    expect(parts.page?.widthPx).toBe(1123); // last section = landscape
    expect(parts.body).toMatch(/data-rdoc-secbreak="[^"]*&quot;w&quot;:794/); // first section = portrait
  });

  it("keeps a page-geometry section ahead of a two-column one out of its columns", () => {
    const g = (o: object) => JSON.stringify({ w: 816, h: 1056, mt: 96, mr: 96, mb: 96, ml: 96, ...o }).replace(/"/g, "&quot;");
    const body = `<p data-rdoc-secbreak="${g({})}">single</p><p data-rdoc-secbreak="${g({ cols: 2, colGap: 48 })}">two</p><p>single again</p>`;
    const page = { widthPx: 816, heightPx: 1056, margin: { top: 96, right: 96, bottom: 96, left: 96 } };
    const html = docToParts(htmlToDoc(body, page as unknown as Parameters<typeof htmlToDoc>[1])).body;
    // The first section matches the page but still ends before the columns start.
    expect(html).toMatch(/<p[^>]*data-rdoc-secbreak="[^"]*&quot;ml&quot;:96}"[^>]*>single<\/p>/);
    expect(html).toMatch(/<p[^>]*data-rdoc-secbreak="[^"]*&quot;cols&quot;:2[^"]*"[^>]*>two<\/p>/);
  });

  it("saves a text box read with its shape as a positioned text box", () => {
    const bytes = gunzipSync(Uint8Array.from(atob(TEXTBOX_DOC_GZ_B64), (c) => c.charCodeAt(0)));
    const parts = docToParts(bytes);
    const out = htmlToDoc(parts.body, parts.page);
    const shapes = (h: string) => boxes(h).map((b) => [atob(b.raw!).slice(4, 22), b.text]);
    expect(shapes(parts.body).length).toBe(2);
    expect(parts.body).toMatch(/<span class="docx-shape" contenteditable="false" data-doc-shape="[^"]+"/);
    // Same anchors, same rectangles, same text: the boxes are real text boxes again.
    expect(shapes(docToParts(out).body)).toEqual(shapes(parts.body));
    expect(parseFib(readCfb(out).get("WordDocument")!).ccpTxbx).toBeGreaterThan(0);
  });

  it("keeps text boxes anchored in a cell, inline in a SHAPE field, or grouped", () => {
    const bytes = gunzipSync(Uint8Array.from(atob(TEXTBOX_DOC_GZ_B64), (c) => c.charCodeAt(0)));
    const raws = [...docToParts(bytes).body.matchAll(/data-doc-shape="([^"]+)"/g)].map((m) => Uint8Array.from(atob(m[1]!), (c) => c.charCodeAt(0)));
    const b64 = (u: Uint8Array) => btoa(String.fromCharCode(...u));
    const box = (raw: Uint8Array, text: string, extra = "") => `<div class="docx-textbox"${extra} data-doc-shape="${b64(raw)}"><p>${text}</p></div>`;
    const shapeTexts = (h: string) => boxes(h).map((b) => [!!b.raw, b.inline, b.text]);
    // In a cell: the box stays in the cell with its shape, at the end of the paragraph before it.
    const cell = docToHtml(htmlToDoc(`<table><tr><td><p>a</p>${box(raws[0]!, "IN CELL")}</td></tr></table><p>z</p>`));
    expect(cell).toMatch(/<td[^>]*>a<span class="docx-shape"[^>]*data-doc-shape="[^"]+"/);
    expect(boxes(cell).map((b) => b.text)).toEqual(["IN CELL"]);
    // Laid out inline: still inline after a save.
    expect(shapeTexts(docToHtml(htmlToDoc(`<p>x</p>${box(raws[0]!, "INLINE", ' data-doc-inline="1"')}`)))).toEqual([[true, true, "INLINE"]]);
    // A group of two boxes: one drawing (a group container) with both stories.
    const rec = (verInst: number, type: number, body: Uint8Array) => { const h = new Uint8Array(8 + body.length); const dv = new DataView(h.buffer); dv.setUint16(0, verInst, true); dv.setUint16(2, type, true); dv.setUint32(4, body.length, true); h.set(body, 8); return h; };
    const cat = (...a: Uint8Array[]) => { const o = new Uint8Array(a.reduce((n, x) => n + x.length, 0)); let p = 0; for (const x of a) { o.set(x, p); p += x.length; } return o; };
    const fsp = new Uint8Array(8); new DataView(fsp.buffer).setUint32(0, 1030, true); new DataView(fsp.buffer).setUint32(4, 0x201, true);
    const head = rec(0xf, 0xf004, cat(rec(1, 0xf009, new Uint8Array(16)), rec(2, 0xf00a, fsp)));
    const group = cat(raws[0]!.slice(0, 26), rec(0xf, 0xf003, cat(head, raws[0]!.slice(26), raws[1]!.slice(26))));
    const g = docToHtml(htmlToDoc(`<p>x</p><div class="docx-textbox" data-doc-group="2" data-doc-shape="${b64(group)}"><p>ONE</p></div><div class="docx-textbox"><p>TWO</p></div>`));
    expect(g).toMatch(/<div class="docx-textbox" data-doc-group="2" data-doc-shape="[^"]+"><p>ONE<\/p><\/div><div class="docx-textbox"><p>TWO<\/p><\/div>/);
  });

  it("shows an inline text box once, not again as its SHAPE field's fallback picture", () => {
    const bytes = gunzipSync(Uint8Array.from(atob(TEXTBOX_DOC_GZ_B64), (c) => c.charCodeAt(0)));
    const raw = /data-doc-shape="([^"]+)"/.exec(docToParts(bytes).body)![1];
    const png = "iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAFElEQVR42mP8z8BQz0AEYBxVSF+FAP5FDvcfRYWgAAAAAElFTkSuQmCC";
    const html = `<p>x<img src="data:image/png;base64,${png}" style="width:16px;height:16px"></p><div class="docx-textbox" data-doc-inline="1" data-doc-shape="${raw}"><p>BOX</p></div>`;
    const s = readCfb(htmlToDoc(html));
    const wd = s.get("WordDocument")!.slice();
    const fib = parseFib(wd);
    const table = s.get(fib.tableStream)!.slice();
    // Move the picture character to the end of the SHAPE field result, its run and the anchor with it.
    const spa = fib.fc(FC.plcfspaMom);
    const sdv = new DataView(table.buffer, spa.fc, spa.lcb);
    sdv.setUint32(0, sdv.getUint32(0, true) - 1, true);
    const t = new TextDecoder("utf-16le").decode(wd);
    const fcB = t.indexOf("x\x01\x13") * 2 + 2, fcG = t.indexOf("\x08\x15", fcB / 2) * 2 + 2;
    wd.copyWithin(fcB, fcB + 2, fcG); wd[fcG - 2] = 0x01; wd[fcG - 1] = 0;
    const { fc, lcb } = fib.fc(FC.plcfBteChpx);
    const n = (lcb - 4) / 8, bt = new DataView(table.buffer, table.byteOffset + fc, lcb);
    for (let k = 0; k < n; k++) {
      const p = bt.getUint32((n + 1) * 4 + k * 4, true) * 512, dv = new DataView(wd.buffer, p, 512), crun = wd[p + 511]!;
      const runs = [...Array(crun).keys()];
      const at = runs.find((r) => dv.getUint32(r * 4, true) === fcB);
      if (at === undefined) continue;
      const end = runs.find((r) => dv.getUint32(r * 4, true) === fcG)!;
      const rgb = (r: number) => p + (crun + 1) * 4 + r;
      const first = wd[rgb(at)]!;
      for (let r = at; r < end - 1; r++) wd[rgb(r)] = wd[rgb(r + 1)]!;
      wd[rgb(end - 1)] = first;
      for (let r = at + 1; r < end; r++) dv.setUint32(r * 4, dv.getUint32(r * 4, true) - 2, true);
      dv.setUint32(at * 4, fcB, true);
    }
    const out = writeCfb([...s].map(([name, data]) => ({ name, data: name === "WordDocument" ? wd : name === fib.tableStream ? table : data })));
    const read = docToParts(out).body;
    expect(boxes(read).map((b) => [b.inline, b.text])).toEqual([[true, "BOX"]]);
    expect(read).not.toContain("<img");
  });

  it("keeps floating tables, in the body and inside a cell, and framed header paragraphs", () => {
    const tp = btoa(String.fromCharCode(0x0d, 0x36, 0x60, 0x0e, 0x94, 0xb4, 0x00));
    const fr = btoa(String.fromCharCode(0x1b, 0x26, 0x20, 0x18, 0x84, 0x15, 0x00));
    const esc = (v: string) => v.replace(/[+/=]/g, "\\$&");
    const parts = docToParts(htmlToDoc(`<table data-doc-tpos="${tp}"><tr><td><p>a</p><table data-doc-tpos="${tp}"><tr><td>in</td></tr></table></td></tr></table><p>z</p>`, undefined, undefined, undefined, { header: `<p data-doc-frame="${fr}">framed header</p>` }));
    expect(parts.body.match(new RegExp(`<table [^>]*data-doc-tpos="${esc(tp)}"`, "g"))?.length).toBe(2);
    expect(parts.header).toContain(`<p data-doc-frame="${fr}">framed header</p>`);
  });

  it("keeps paragraphs and tables placed in a positioned frame", () => {
    const fr = btoa(String.fromCharCode(0x1b, 0x26, 0x20, 0x18, 0x84, 0x15, 0x00, 0x19, 0x84, 0x0b, 0x00));
    const html = docToHtml(htmlToDoc(`<p data-doc-frame="${fr}">framed</p><table data-doc-frame="${fr}"><tr><td>A1</td></tr></table><p>after</p>`));
    expect(html).toContain(`<p data-doc-frame="${fr}">framed</p>`);
    expect(html).toMatch(new RegExp(`<table [^>]*data-doc-frame="${fr.replace(/[+/=]/g, "\\$&")}"`));
  });

  it("carries a plain floating shape back on save with its anchor and position", () => {
    const bytes = gunzipSync(Uint8Array.from(atob(SHAPE_DOC_GZ_B64), (c) => c.charCodeAt(0)));
    const shapeOf = (html: string) => /data-doc-shape="([^"]+)"/.exec(html)?.[1];
    const body = docToParts(bytes).body;
    const raw = shapeOf(body);
    expect(raw).toBeTruthy();
    const again = docToParts(htmlToDoc(body)).body;
    expect(again).toMatch(/^<p[^>]*><span class="docx-shape"[^>]*>.*<\/span>Shape anchor\.<\/p>/);
    // The FSPA rectangle and wrap flags (bytes 4..22) come back as stored.
    const rect = (b64: string) => atob(b64).slice(4, 22);
    expect(rect(shapeOf(again)!)).toBe(rect(raw!));
  });

  it("leaves a drawing to its picture when a SHAPE field result holds both", () => {
    const bytes = gunzipSync(Uint8Array.from(atob(SHAPE_DOC_GZ_B64), (c) => c.charCodeAt(0)));
    const raw = /data-doc-shape="([^"]+)"/.exec(docToParts(bytes).body)![1];
    const span = `<span class="doc-shape" data-doc-shape="${raw}" contenteditable="false"></span>`;
    const s = readCfb(htmlToDoc(`<p>xxxxxxxxxxxx${span}yy</p>`));
    // Rewrite the text around the anchor into a SHAPE field whose result is the drawing then a picture.
    const wd = s.get("WordDocument")!.slice();
    const text = new TextDecoder("utf-16le").decode(wd);
    const put = (at: number, str: string) => { for (let i = 0; i < str.length; i++) { wd[(at + i) * 2] = str.charCodeAt(i); wd[(at + i) * 2 + 1] = 0; } };
    put(text.indexOf("xxxxxxxxxxxx"), "\x13 SHAPE    \x14");
    put(text.indexOf("yy"), "\x01\x15");
    const body = docToParts(writeCfb([...s].map(([name, data]) => ({ name, data: name === "WordDocument" ? wd : data })))).body;
    expect(body).not.toContain("doc-shape");
    // Outside such a field the drawing is still kept.
    expect(docToParts(htmlToDoc(`<p>xxxxxxxxxxxx${span}yy</p>`)).body).toContain("doc-shape");
  });

  it("breaks once before a page-break-before paragraph that opens on a manual break", () => {
    const pbb = btoa(String.fromCharCode(0x07, 0x24, 0x01)); // sprmPFPageBreakBefore, through the carried sprms
    const brk = '<span class="docx-pagebreak" contenteditable="false" data-docx-pagebreak="manual"></span>';
    const html = docToHtml(htmlToDoc(`<p>a</p><p data-doc-frame="${pbb}">${brk}b</p><p data-doc-frame="${pbb}">c</p>`));
    expect(html.match(/class="docx-pagebreak"/g)!.length).toBe(2);
  });

  it("keeps a table nested inside a cell", () => {
    const html = docToHtml(htmlToDoc('<table><tr><td>A</td><td><p>before</p><table><tr><td>N1</td><td>N2</td></tr><tr><td>N3</td><td>N4</td></tr></table></td></tr><tr><td>C</td><td>D</td></tr></table><p>after</p>'));
    const plain = html.replace(/ style="[^"]*"/g, "");
    expect(plain).toContain("<td><p>before</p><table><tr><td>N1</td><td>N2</td></tr><tr><td>N3</td><td>N4</td></tr></table><p><br></p></td>");
    expect(plain).toContain("<tr><td>C</td><td>D</td></tr></table><p>after</p>");
  });

  it("reads a text box anchored in the header and keeps it on save", () => {
    const bytes = gunzipSync(Uint8Array.from(atob(HEADER_TEXTBOX_DOC_GZ_B64), (c) => c.charCodeAt(0)));
    const parts = docToParts(bytes);
    // a floating shape in its anchor paragraph, its text editable inside
    expect(parts.header).toMatch(/<span class="docx-shape"[^>]*data-doc-shape="[^"]+"[^>]*>.*Header box GAMMA\./);
    expect(parts.header).not.toContain("docx-textbox");
    const out = htmlToDoc(parts.body, parts.page, undefined, undefined, { header: parts.header, footer: parts.footer });
    const again = docToParts(out);
    expect(again.header).toContain("Header box GAMMA.");
    // Still a positioned text box of the header, with the source rectangle.
    const rect = (h?: string) => atob(/data-doc-shape="([^"]+)"/.exec(h ?? "")?.[1] ?? "").slice(4, 22);
    expect(rect(parts.header)).not.toBe("");
    expect(rect(again.header)).toBe(rect(parts.header));
    expect(parseFib(readCfb(out).get("WordDocument")!).ccpHdrTxbx).toBeGreaterThan(0);
  });

  it("keeps a document-information field inside a text box live", () => {
    const html = docToHtml(htmlToDoc('<p>x</p><div class="docx-textbox"><p>Edited: <span class="docx-field" data-field="EDITTIME" contenteditable="false">2</span></p></div>'));
    expect(html).toMatch(/<span class="docx-field" data-field="EDITTIME"[^>]*>2<\/span>/);
  });

  it("reads text boxes and places them after their anchor paragraph", () => {
    const bytes = gunzipSync(Uint8Array.from(atob(TEXTBOX_DOC_GZ_B64), (c) => c.charCodeAt(0)));
    const html = docToParts(bytes).body;
    // Each box is a shape in its anchor paragraph, in document order, its text editable inside.
    expect(boxes(html).map((b) => [b.para, b.text])).toEqual([["Anchor one.", "Box ALPHA content."], ["Anchor two.", "Box BETA content."]]);
    // Body text around the boxes is preserved in order.
    expect(html).toMatch(/First body line\..*Middle body line\..*Last body line\./);
  });

  it("gives table of contents entries a dotted right tab for their page numbers", () => {
    const toc = '<div class="docx-field-toc"><div class="docx-field-toc-row toc-h1"><span class="docx-field-toc-text">Alpha</span><span class="docx-field-toc-page">2</span></div></div><h1>Alpha</h1>';
    const has = (b: Uint8Array, tw: number) => {
      const wd = readCfb(b).get("WordDocument")!;
      const want = [0x0d, 0xc6, 5, 0, 1, tw & 0xff, tw >> 8, 0x0a]; // sprmPChgTabsPapx: one right tab, dot leader
      return wd.some((_, i) => want.every((v, k) => wd[i + k] === v));
    };
    expect(has(htmlToDoc(toc), 8640)).toBe(true);
    const page = { widthPx: 816, heightPx: 1056, margin: { top: 96, right: 96, bottom: 96, left: 96 } };
    expect(has(htmlToDoc(toc, page), 9360)).toBe(true);
  });

  it("keeps a named paragraph style through a save", async () => {
    const src = gunzipSync(Uint8Array.from(atob(STYLE_ALIGN_DOC_GZ_B64), (c) => c.charCodeAt(0)));
    const a = createDocAdapter(src);
    const doc = a.read();
    expect(doc.paragraphStyles?.map((x) => x.name)).toContain("CenterMe");
    expect(doc.styleCss).toContain('[data-rdoc-style="CenterMe"]{text-align:center}');
    const noEdits = { reactions: [], replies: [], done: new Map<string, boolean>(), deletedComments: [], edited: [] };
    const out = await a.write(doc.body.replace("<p>Plain.</p>", '<p data-rdoc-style="CenterMe">Plain.</p>'), [], noEdits, doc.page, [], doc.notes);
    const body = docToParts(out).body;
    expect(body).toMatch(/<p style="text-align:center" data-rdoc-style="CenterMe">Plain\.<\/p>/);
    expect(body).toMatch(/data-rdoc-style="CenterMe"[^>]*>Styled centre/);
  });

  it("takes a paragraph's alignment from its style", () => {
    const s = readCfb(gunzipSync(Uint8Array.from(atob(STYLE_ALIGN_DOC_GZ_B64), (c) => c.charCodeAt(0))));
    // LibreOffice repeats the style's centring on the paragraph: turn those sprms into sprmPFKeep.
    const wd = s.get("WordDocument")!.slice();
    const at = wd.findIndex((_, i) => [0x03, 0x24, 0x01, 0x61, 0x24, 0x01].every((v, k) => wd[i + k] === v));
    expect(at).toBeGreaterThan(0);
    wd[at] = wd[at + 3] = 0x05;
    const bytes = writeCfb([...s].map(([name, data]) => ({ name, data: name === "WordDocument" ? wd : data })));
    expect(docToHtml(bytes)).toMatch(/<p style="text-align:center" data-rdoc-style="CenterMe" data-rdoc-keeplines>Styled centre\.<\/p>/);
  });

  it("round-trips a table of contents as a TOC field", () => {
    const body =
      '<h1>Alpha</h1><p>a</p><h2>Beta</h2><p>b</p>' +
      '<div class="docx-field-toc"><div class="docx-field-toc-title">Contents</div>' +
      '<div class="docx-field-toc-row toc-h1"><span class="docx-field-toc-text">Alpha</span><span class="docx-field-toc-page">1</span></div>' +
      '<div class="docx-field-toc-row toc-h2"><span class="docx-field-toc-text">Beta</span><span class="docx-field-toc-page">1</span></div></div>' +
      '<p>After.</p>';
    const html = docToParts(htmlToDoc(body)).body;
    // The TOC becomes an empty div the engine repopulates from the headings; entries/para marks
    // of the cached field result are dropped, and the surrounding content is preserved in order.
    expect(html).toContain('<div class="docx-field-toc" data-field-instr="TOC \\o &quot;1-3&quot; \\h \\z \\u"></div>');
    expect(html).not.toContain("docx-field-toc-row");
    expect(html).toMatch(/<h1>Alpha<\/h1>.*<h2>Beta<\/h2>.*<div class="docx-field-toc"[^>]*><\/div><p>After\.<\/p>/);
  });

  it("keeps a table of figures' switches and its caption numbers", () => {
    const body =
      '<p>Figure <span class="docx-field docx-field-seq" data-field="seq" data-seq="Figure" contenteditable="false">1</span>: A chart</p>' +
      '<div class="docx-field-toc" data-field-instr="TOC \\h \\z \\c &quot;Figure&quot;"></div><p>After.</p>';
    const html = docToParts(htmlToDoc(body)).body;
    expect(html).toContain('data-field="seq" data-seq="Figure" contenteditable="false">1</span>: A chart');
    expect(html).toContain('data-field-instr="TOC \\h \\z \\c &quot;Figure&quot;"');
    const text = new TextDecoder("utf-16le").decode(readCfb(htmlToDoc(body)).get("WordDocument")!);
    expect(text).toContain("\x13 SEQ Figure \\* ARABIC \x141\x15");
  });

  it("reads an MS Equation object as a MathML equation span", () => {
    const bytes = gunzipSync(Uint8Array.from(atob(EQUATION_DOC_GZ_B64), (c) => c.charCodeAt(0)));
    const html = docToParts(bytes).body;
    expect(html).toContain('<span class="docx-eq" data-rdoc-eq');
    expect(html).toContain("<msup><mi>x</mi><mn>2</mn></msup>"); // x squared
    expect(html).toMatch(/The formula is .*<\/span> here\./); // placed inline at its field
    // Without its source file the object cannot be carried: only its preview picture is kept.
    expect(docToHtml(htmlToDoc(html))).toContain('class="doc-pic"');
  });

  it("puts a display equation in its own centred paragraph and reads it back as one", () => {
    const eq = (d: string) => `<span class="docx-eq" data-rdoc-eq contenteditable="false"><math display="${d}"><msup><mi>x</mi><mn>2</mn></msup></math></span>`;
    const back = new DOMParser().parseFromString(docToHtml(htmlToDoc(`<p>Before ${eq("block")} after ${eq("inline")} end.</p><p>z</p>`)), "text/html");
    const ps = Array.from(back.querySelectorAll("p"));
    expect(ps.map((p) => p.textContent!.replace(/\s+/g, " ").trim().slice(0, 7))).toEqual(["Before", "x2", "after x", "z"]);
    expect(ps[1]!.style.textAlign).toBe("center");
    expect(ps[1]!.querySelector("math")!.getAttribute("display")).toBe("block");
    expect(ps[2]!.querySelector("math")!.getAttribute("display")).not.toBe("block");
    // Saved again untouched, it stays a display equation.
    const first = htmlToDoc(`<p>Before ${eq("block")} after ${eq("inline")} end.</p><p>z</p>`);
    const ad = createDocAdapter(first);
    const again = new DOMParser().parseFromString(docToHtml(ad.write(ad.read().body, [], { edited: [], deletedComments: [] } as never, undefined as never) as Uint8Array), "text/html");
    expect(again.querySelectorAll('math[display="block"]').length).toBe(1);
    expect(again.querySelectorAll("p").length).toBe(4);
  });

  it("resolves section margins: negative bottom -> footer distance, gutter kept apart", () => {
    // A SEPX matching a real Word doc (MULTINAT): left 2592tw, bottom -1440tw (negative -> use the
    // 720tw footer distance), plus a 245tw binding gutter added to the left. Twips / 15 = px.
    const sprm = (op: number, val: number) => [op & 0xff, (op >> 8) & 0xff, val & 0xff, (val >> 8) & 0xff];
    const body = [
      ...sprm(0xb01f, 12240), // page width 8.5in
      ...sprm(0xb020, 15840), // page height 11in
      ...sprm(0xb021, 2592), // left margin (before gutter)
      ...sprm(0xb022, 1080), // right margin
      ...sprm(0x9023, 1440), // top margin (positive -> used directly)
      ...sprm(0x9024, -1440 & 0xffff), // bottom margin negative -> footer distance
      ...sprm(0xb025, 245), // gutter
      ...sprm(0xb018, 720), // footer distance from bottom
    ];
    const wd = Uint8Array.from([body.length & 0xff, (body.length >> 8) & 0xff, ...body]);
    const geom = parseSepx(wd, 0)!;
    expect(geom.margin.left).toBe(Math.round(2592 / 15)); // 173, the gutter kept apart
    expect(geom.gutter).toBe(Math.round(245 / 15));
    expect(geom.margin.right).toBe(72);
    expect(geom.margin.top).toBe(96);
    expect(geom.margin.bottom).toBe(48); // footer distance, not the raw -96
  });

  it("is idempotent across a second round trip", () => {
    const once = docToHtml(htmlToDoc('<p><b>x</b> y <i>z</i> <a href="http://a.b/c">L</a></p>'));
    const twice = docToHtml(htmlToDoc(once));
    expect(twice).toBe(once);
  });
});

describe("table bar properties", () => {
  it("round-trips header rows, shading and vertical alignment, and leaves other cells top-aligned", () => {
    const html = docToHtml(htmlToDoc('<table><thead><tr><td>H</td><td>H2</td></tr></thead><tbody><tr><td style="background-color:#ff0000;vertical-align:bottom">A</td><td>B</td></tr></tbody></table><p>z</p>'));
    expect(html).toMatch(/<thead><tr><td[^>]*>H<\/td>/);
    expect(html).toMatch(/<td style="[^"]*background-color:#ff0000;vertical-align:bottom">A<\/td>/);
    expect(html).not.toContain("vertical-align:middle");
    const mid = docToHtml(htmlToDoc('<table><tr><td style="vertical-align:middle">M</td></tr></table>'));
    expect(mid).toMatch(/vertical-align:middle">M</);
  });

  it("gives every column its width from the cell boundaries", () => {
    const html = docToHtml(htmlToDoc('<table><colgroup><col style="width:60px"><col style="width:400px"></colgroup><tr><td>a</td><td>long text</td></tr><tr><td colspan="2">wide</td></tr></table><p>z</p>'));
    expect(html).toMatch(/<table style="[^"]*width:460px"/);
    expect(html).toMatch(/width:60px[^>]*>a</);
    expect(html).toMatch(/colspan="2" style="[^"]*width:460px/);
  });

  it("round-trips merged cells and the source's column edges", () => {
    const src = '<table data-doc-grid="0,2000,5000"><tr><td colspan="2">A</td></tr><tr><td rowspan="2">B</td><td>C</td></tr><tr><td>D</td></tr></table><p>z</p>';
    const html = docToHtml(htmlToDoc(src));
    expect(html).toContain('data-doc-grid="0,2000,5000"');
    expect(html).toMatch(/<tr><td colspan="2"[^>]*>A<\/td><\/tr>/);
    expect(html).toMatch(/<tr><td rowspan="2"[^>]*>B<\/td><td[^>]*>C<\/td><\/tr><tr><td[^>]*>D<\/td><\/tr>/);
  });

  it("round-trips a table's width, alignment and indent (table properties)", () => {
    const at = (h: string) => new DOMParser().parseFromString(docToHtml(htmlToDoc(h)), "text/html").querySelector("table")!;
    let t = at('<table data-rdoc-tprops="" data-rdoc-talign="right" style="width:300px"><tr><td>a</td><td>b</td></tr></table><p>z</p>');
    expect(t.getAttribute("data-rdoc-talign")).toBe("right");
    expect(t.style.width).toBe("300px");
    expect(t.getAttribute("data-doc-grid")).toBe("0,2250,4500");
    t = at('<table data-rdoc-tprops="" style="width:40%;margin-left:30px"><tr><td>a</td></tr></table><p>z</p>');
    expect(t.style.width).toBe("40%");
    expect(t.style.marginLeft).toBe("30px");
    expect(t.getAttribute("data-doc-grid")).toBe("450,3906");
    // Saved again unchanged, it stays put.
    const again = at(t.outerHTML + "<p>z</p>");
    expect([again.style.width, again.style.marginLeft, again.getAttribute("data-doc-grid")]).toEqual(["40%", "30px", "450,3906"]);
    expect(at("<table><tr><td>a</td></tr></table><p>z</p>").hasAttribute("data-rdoc-tprops")).toBe(false);
    // Row heights: an exact one stays exact while unchanged, a changed one is at least that.
    const rows = (h: string) => Array.from(at(h).querySelectorAll("tr")).map((tr) => [tr.style.height, tr.getAttribute("data-doc-rowh")]);
    expect(rows('<table><tr style="height:40px" data-doc-rowh="-600"><td>a</td></tr><tr style="height:50px" data-doc-rowh="-600"><td>b</td></tr></table><p>z</p>'))
      .toEqual([["40px", "-600"], ["50px", "750"]]);
  });

  it("saves each paragraph of an editor table cell as its own paragraph", () => {
    const html = docToHtml(htmlToDoc('<table class="docx-table"><tr><td><div class="docx-cell"><p>one</p><p>two</p></div></td></tr></table><p>z</p>'));
    expect(html).toMatch(/<td[^>]*><p>one<\/p><p>two<\/p><\/td>/);
  });
});

describe("nested lists", () => {
  const parse = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, "text/html").body;
  it("writes .doc lists nested deeper than two levels, numbered and bulleted", () => {
    const back = parse(docToHtml(htmlToDoc("<ol><li>one<ol><li>two<ol><li>three<ol><li>four</li></ol></li></ol></li></ol></li><li>five</li></ol><ul><li>b1<ul><li>b2<ul><li>b3</li></ul></li></ul></li></ul>")));
    const items = Array.from(back.querySelectorAll("li"));
    expect(items.map((li) => li.textContent)).toEqual(["one", "two", "three", "four", "five", "b1", "b2", "b3"]);
    expect(items.map((li) => li.getAttribute("data-doc-ilvl"))).toEqual(["0", "1", "2", "3", "0", "0", "1", "2"]);
    expect(items.map((li) => li.style.listStyleType.replace(/["']/g, "").trim())).toEqual(["1.", "a.", "i.", "1.", "2.", "•", "◦", "▪"]);
  });
});

describe("paragraph borders and page variants", () => {
  it("saves paragraph borders, a trailing bordered paragraph included", () => {
    const html = docToHtml(htmlToDoc('<p>a</p><p style="border-top:2px dashed #0000ff;border-left:1px double #000000">b</p><p style="border-bottom:1px solid #c00000"><br></p><p><br></p>'));
    expect(html).toContain('style="border-top:2px dashed #0000ff;border-left:1px double #000000"');
    expect(html).toContain('<p style="border-bottom:1px solid #c00000"><br></p>');
  });

  it("saves a different first page and odd/even pages", () => {
    const ad = createDocAdapter(htmlToDoc("<p>x</p>"));
    const parts = ad.read();
    const out = createDocAdapter(ad.write("<p>x</p>", [{ path: "header", html: "<p>H</p>" }, { path: "header:first", html: "<p>F</p>" }, { path: "header:even", html: "<p>E</p>" }], { edited: [], deletedComments: [] } as never, { ...(parts.page ?? { widthPx: 816, heightPx: 1056, margin: { top: 96, right: 96, bottom: 96, left: 96 } }), titlePage: true, evenOdd: true }) as Uint8Array).read();
    expect(out.page?.titlePage).toBe(true);
    expect(out.page?.evenOdd).toBe(true);
    expect(out.headerFirst?.html).toContain("F");
    expect(out.headerEven?.html).toContain("E");
    expect(out.header).toContain("H");
  });
});

describe("picture layout and size", () => {
  const png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAFElEQVR42mP8z8BQz0AEYBxVSF+FAP5FDvcfRYWgAAAAAElFTkSuQmCC";
  const imgOf = (html: string) => {
    const el = new DOMParser().parseFromString(html, "text/html").querySelector("img")!;
    return el;
  };
  const cases: [string, string, string][] = [
    ["square", "left", ""], ["square", "right", ""], ["square", "center", ""], ["tight", "right", ""], ["topbottom", "center", ""],
    ["behind", "left", ' data-rdoc-x="40" data-rdoc-y="12" data-rdoc-relv="para"'], ["front", "left", ' data-rdoc-x="25" data-rdoc-y="30" data-rdoc-relh="page" data-rdoc-relv="page"'],
  ];
  for (const [wrap, align, pos] of cases) {
    it(`saves a ${wrap} ${align} picture`, () => {
      const html = `<p>Some text around a picture.<img src="${png}" data-rdoc-wrap="${wrap}" data-rdoc-align="${align}"${pos} width="96" height="72"></p>`;
      const img = imgOf(docToHtml(htmlToDoc(html)));
      expect(img.getAttribute("data-rdoc-wrap")).toBe(wrap);
      expect(img.getAttribute("data-rdoc-align")).toBe(align);
      expect(img.getAttribute("width")).toBe("96");
      expect(img.getAttribute("height")).toBe("72");
      if (pos) {
        const src = imgOf(html);
        for (const a of ["data-rdoc-x", "data-rdoc-y", "data-rdoc-relv"]) expect(img.getAttribute(a), a).toBe(src.getAttribute(a));
        expect(img.getAttribute("data-rdoc-relh")).toBe(src.getAttribute("data-rdoc-relh") ?? "margin");
      }
    });
  }

  it("keeps an untouched picture's anchor while it is resized, and moves it when its layout changes", () => {
    const first = docToHtml(htmlToDoc(`<p>Text.<img src="${png}" data-rdoc-wrap="square" data-rdoc-align="left" width="96" height="72"></p>`));
    // Pretend the file stored it at an offset the layout does not express.
    const read = first.replace(/data-doc-anchor="0,0,/, 'data-doc-anchor="301,47,');
    const resized = read.replace('width="96" height="72"', 'width="48" height="36"');
    const again = imgOf(docToHtml(htmlToDoc(resized)));
    expect(again.getAttribute("data-doc-anchor")).toMatch(/^301,47,/);
    expect(again.getAttribute("width")).toBe("48");
    const moved = imgOf(docToHtml(htmlToDoc(resized.replace('data-rdoc-align="left"', 'data-rdoc-align="right"'))));
    expect(moved.getAttribute("data-rdoc-align")).toBe("right");
    expect(moved.getAttribute("data-doc-anchor")).not.toMatch(/^301,47,/);
  });

  it("turns an in-line picture into a wrapped one and back", () => {
    const wrapped = imgOf(docToHtml(htmlToDoc(`<p>Text.<img src="${png}" data-rdoc-wrap="square" data-rdoc-align="right" width="40" height="40"></p>`)));
    expect(wrapped.getAttribute("data-rdoc-wrap")).toBe("square");
    wrapped.removeAttribute("data-rdoc-wrap");
    const inline = imgOf(docToHtml(htmlToDoc(`<p>Text.${wrapped.outerHTML}</p>`)));
    expect(inline.hasAttribute("data-rdoc-wrap")).toBe(false);
    expect(inline.getAttribute("width")).toBe("40");
  });

  it("saves a resized source picture by scaling its PICF, the picture kept as stored", () => {
    const read = docToHtml(htmlToDoc(`<p>A<img src="${png}" width="80" height="60">B</p>`));
    const img = imgOf(read);
    expect(img.getAttribute("data-doc-size")).toBe("80,60");
    expect(img.getAttribute("width")).toBe("80");
    const raw0 = img.getAttribute("data-doc-pic")!;
    // untouched: the same PICF
    expect(imgOf(docToHtml(htmlToDoc(read))).getAttribute("data-doc-pic")).toBe(raw0);
    const after = imgOf(docToHtml(htmlToDoc(read.replace('width="80" height="60"', 'width="160" height="30"'))));
    expect(after.getAttribute("width")).toBe("160");
    expect(after.getAttribute("height")).toBe("30");
    const a = Uint8Array.from(atob(raw0), (c) => c.charCodeAt(0)), b = Uint8Array.from(atob(after.getAttribute("data-doc-pic")!), (c) => c.charCodeAt(0));
    expect(b.length).toBe(a.length);
    expect(Array.from(b.subarray(68))).toEqual(Array.from(a.subarray(68))); // the picture itself
  });
});

describe("document properties and language kept from the source", () => {
  // A source .doc of ours, with its Normal style's language and its SummaryInformation changed.
  const source = (lid: number, marker: number[]) => {
    const s = readCfb(htmlToDoc('<p>Date: <span class="docx-field" data-field="DATE" contenteditable="false">19/11/2010</span></p>'));
    const table = s.get("1Table")!.slice();
    const at = table.findIndex((_, i) => table[i] === 0x6d && table[i + 1] === 0x48); // sprmCRgLid0_80
    table[at + 2] = lid & 0xff;
    table[at + 3] = lid >> 8;
    const si = s.get("\x05SummaryInformation")!.slice();
    si.set(marker, 4000);
    return writeCfb([
      { name: "WordDocument", data: s.get("WordDocument")! },
      { name: "1Table", data: table },
      { name: "\x05SummaryInformation", data: si },
      { name: "\x05DocumentSummaryInformation", data: s.get("\x05DocumentSummaryInformation")! },
    ]);
  };

  it("keeps the source's SummaryInformation (dates, editing time) on a resave", () => {
    const src = source(0x0409, [0x52, 0x44, 0x4f, 0x43]);
    const out = htmlToDoc(docToParts(src).body, undefined, [], [], undefined, { source: src });
    expect(Array.from(readCfb(out).get("\x05SummaryInformation")!.subarray(4000, 4004))).toEqual([0x52, 0x44, 0x4f, 0x43]);
  });

  it("keeps the source's default language, which a reader formats recomputed dates by", () => {
    const src = source(0x0809, []);
    expect(docDefaultLang(src)).toBe(0x0809);
    const out = htmlToDoc(docToParts(src).body, undefined, [], [], undefined, { source: src });
    expect(docDefaultLang(out)).toBe(0x0809);
    expect(docDefaultLang(htmlToDoc("<p>x</p>"))).toBe(0x0409);
  });
});
