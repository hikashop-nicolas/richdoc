// Sections and page setup (audit U17): break types, column options, gutter, mirror margins,
// header/footer distance, page colour and note number formats, through docx, odt and .doc.
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { docxToParts, htmlToDocx } from "../adapters/docx/index";
import { htmlToOdt, odtToParts } from "../adapters/odt/index";
import { docToParts, htmlToDoc } from "../adapters/doc/index";
import { readCfb } from "../adapters/doc/cfb";
import { FC, parseFib } from "../adapters/doc/fib";
import type { PageGeometry } from "./types";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const docx = (body: string, settings?: string) =>
  zipSync({
    "[Content_Types].xml": strToU8("<Types/>"),
    "_rels/.rels": strToU8("<Relationships/>"),
    "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`),
    "word/_rels/document.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`),
    ...(settings ? { "word/settings.xml": strToU8(`<?xml version="1.0"?><w:settings ${W}>${settings}</w:settings>`) } : {}),
  });
const A4 = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="567" w:footer="850" w:gutter="567"/>';
const secJson = (html: string): Record<string, unknown> => JSON.parse(new DOMParser().parseFromString(html, "text/html").querySelector("[data-rdoc-secbreak]")!.getAttribute("data-rdoc-secbreak")!);
const G: PageGeometry = { widthPx: 794, heightPx: 1123, margin: { top: 96, right: 96, bottom: 96, left: 96 } };

describe("docx sections and page setup", () => {
  it("reads break types, column options, gutter and header distance", () => {
    const sec = `<w:sectPr><w:type w:val="continuous"/>${A4}<w:cols w:num="2" w:space="720" w:sep="1"/></w:sectPr>`;
    const body = `<w:p><w:pPr>${sec}</w:pPr><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p>` +
      `<w:sectPr><w:type w:val="oddPage"/>${A4}<w:cols w:num="2" w:equalWidth="0"><w:col w:w="3000" w:space="600"/><w:col w:w="6000"/></w:cols></w:sectPr>`;
    const p = docxToParts(docx(body, '<w:mirrorMargins/><w:footnotePr><w:numFmt w:val="lowerRoman"/></w:footnotePr>'));
    const s = secJson(p.body);
    expect(s.start).toBe("continuous");
    expect(s.colSep).toBe(true);
    expect(s.colGap).toBe(48);
    expect(s.gutter).toBe(38); // 567tw
    expect(s.hdrDist).toBeCloseTo(37.8);
    expect(s.ftrDist).toBeCloseTo(56.67);
    expect(p.page?.start).toBe("oddPage");
    expect(p.page?.colWidths).toEqual([200, 400]);
    expect(p.page?.colSpaces).toEqual([40]);
    expect(p.page?.mirrorMargins).toBe(true);
    expect(p.noteFormats?.footnote).toBe("lowerRoman");
  });

  it("writes them back, with the column break and page colour", () => {
    const html = `<p data-rdoc-secbreak='${JSON.stringify({ w: 794, h: 1123, mt: 96, mr: 96, mb: 96, ml: 96, start: "evenPage", cols: 2, colGap: 48, colSep: true, gutter: 24, hdrDist: 30, ftrDist: 40 })}' data-rdoc-secedited="1">A<span class="docx-colbreak" data-rdoc-colbreak="1"></span>B</p><p>C</p>`;
    const page: PageGeometry = { ...G, start: "continuous", columns: 3, colWidths: [100, 200, 250], colSpaces: [24, 24], columnGapPx: 24, mirrorMargins: true, pageColor: "FFF2CC", noteFmt: { footnote: "upperLetter", endnote: "lowerRoman" } };
    const files = unzipSync(htmlToDocx(html, docx(`<w:p/><w:sectPr>${A4}</w:sectPr>`), undefined, { pageGeometry: page }));
    const xml = strFromU8(files["word/document.xml"]!);
    expect(xml).toContain('<w:br w:type="column"/>');
    expect(xml).toMatch(/<w:type w:val="evenPage"\/>/);
    expect(xml).toMatch(/w:cols w:num="2"[^>]*w:sep="1"/);
    expect(xml).toMatch(/w:gutter="360"/);
    expect(xml).toMatch(/w:header="450" w:footer="600"/);
    expect(xml).toMatch(/<w:type w:val="continuous"\/>/);
    expect(xml).toMatch(/w:equalWidth="0"><w:col w:w="1500" w:space="360"\/><w:col w:w="3000" w:space="360"\/><w:col w:w="3750"\/>/);
    expect(xml).toMatch(/<w:document[^>]*><w:background w:color="FFF2CC"\/>/);
    expect(xml).toMatch(/<w:footnotePr><w:numFmt w:val="upperLetter"\/><\/w:footnotePr><w:endnotePr><w:numFmt w:val="lowerRoman"\/>/);
    const settings = strFromU8(files["word/settings.xml"]!);
    expect(settings).toMatch(/<w:displayBackgroundShape\/>.*<w:mirrorMargins\/>.*<w:footnotePr>/);
    // and read back
    const back = docxToParts(zipSync(files));
    expect(back.body).toContain("data-rdoc-colbreak");
    expect(back.page?.pageColor).toBe("FFF2CC");
    expect(back.page?.colWidths).toEqual([100, 200, 250]);
  });
});

describe("odt sections and page setup", () => {
  const styles = (extra = "") =>
    '<?xml version="1.0"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">' +
    `<office:styles>${extra}</office:styles><office:automatic-styles><style:page-layout style:name="pm1" style:page-usage="mirrored"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin-top="2cm" fo:margin-right="2cm" fo:margin-bottom="2cm" fo:margin-left="2cm" fo:background-color="#ffeedd">` +
    '<style:columns fo:column-count="2" fo:column-gap="1cm"><style:column-sep style:style="solid" style:width="0.02cm"/></style:columns></style:page-layout-properties></style:page-layout></office:automatic-styles>' +
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1"/></office:master-styles></office:document-styles>';
  const content = (body: string, auto = "") =>
    '<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">' +
    `<office:automatic-styles>${auto}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`;
  const odt = (body: string, auto = "", extra = "") =>
    zipSync({ mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }], "content.xml": strToU8(content(body, auto)), "styles.xml": strToU8(styles(extra)), "META-INF/manifest.xml": strToU8("<m/>") });

  it("reads page colour, mirrored margins, column line, note format and column breaks", () => {
    const auto = '<style:style style:name="P1" style:family="paragraph"><style:paragraph-properties fo:break-before="column"/></style:style>';
    const p = odtToParts(odt('<text:p>A</text:p><text:p text:style-name="P1">B<text:note text:note-class="footnote"><text:note-body><text:p>n</text:p></text:note-body></text:note></text:p>', auto, '<text:notes-configuration text:note-class="footnote" style:num-format="a"/>'));
    expect(p.page?.pageColor).toBe("FFEEDD");
    expect(p.page?.mirrorMargins).toBe(true);
    expect(p.page?.colSep).toBe(true);
    expect(p.page?.columnGapPx).toBe(38);
    expect(p.noteFormats?.footnote).toBe("lowerLetter");
    expect(p.body).toMatch(/<p[^>]*><span class="docx-colbreak"[^>]*><\/span>B/);
  });

  it("writes odd / even starts as page usage, and the column break as a paragraph break", () => {
    const html = `<p>A</p><p data-rdoc-secstart='${JSON.stringify({ w: 794, h: 1123, mt: 96, mr: 96, mb: 96, ml: 96, start: "oddPage" })}' data-odt-masterpage="rdoc-sec-1" data-odt-break-before="page" data-rdoc-secedited="1">B<span class="docx-colbreak" data-rdoc-colbreak="1"></span>C</p>`;
    const page: PageGeometry = { ...G, columns: 2, columnGapPx: 48, colSep: false, pageColor: "112233", mirrorMargins: false, noteFmt: { endnote: "upperRoman" } };
    const files = unzipSync(htmlToOdt(html, odt("<text:p>x</text:p>"), { page }));
    const st = strFromU8(files["styles.xml"]!);
    expect(st).toMatch(/style:name="rdoc-sec-1-pl" style:page-usage="right"/);
    expect(st).not.toContain('style:page-usage="mirrored"');
    expect(st).toContain('fo:background-color="#112233"');
    expect(st).not.toContain("style:column-sep");
    expect(st).toMatch(/text:notes-configuration text:note-class="endnote" style:num-format="I"/);
    const ct = strFromU8(files["content.xml"]!);
    expect(ct).toContain('fo:break-before="column"');
    expect(ct).toMatch(/>B<\/text:p><text:p[^>]*>C</);
  });
});

describe(".doc sections and page setup ([MS-DOC] section sprms)", () => {
  // Every section's grpprl, as [opcode, operand bytes] pairs.
  const sepxs = (bytes: Uint8Array): [number, number[]][][] => {
    const s = readCfb(bytes), wd = s.get("WordDocument")!, fib = parseFib(wd), tbl = s.get(fib.tableStream)!;
    const sed = fib.fc(FC.plcfSed), n = (sed.lcb - 4) / 16, dv = new DataView(tbl.buffer, tbl.byteOffset);
    return Array.from({ length: n }, (_, k) => {
      const fc = dv.getUint32(sed.fc + 4 * (n + 1) + 12 * k + 2, true), cb = wd[fc]! | (wd[fc + 1]! << 8), g = wd.subarray(fc + 2, fc + 2 + cb);
      const out: [number, number[]][] = [];
      for (let i = 0; i < g.length;) { const op = g[i]! | (g[i + 1]! << 8), len = [1, 1, 2, 4, 2, 2, 0, 3][(op >> 13) & 7]!; out.push([op, Array.from(g.subarray(i + 2, i + 2 + len))]); i += 2 + len; }
      return out;
    });
  };
  const sec = { w: 794, h: 1123, mt: 96, mr: 96, mb: 96, ml: 96, start: "continuous", cols: 2, colGap: 48, colSep: true, gutter: 24, hdrDist: 30, ftrDist: 40 };
  const page: PageGeometry = { ...G, start: "oddPage", columns: 2, columnGapPx: 24, colWidths: [200, 350], colSpaces: [24], mirrorMargins: true, noteFmt: { footnote: "lowerRoman", endnote: "upperLetter" }, rtl: true };
  const bytes = htmlToDoc(`<p data-rdoc-secbreak='${JSON.stringify(sec)}'>A<span class="docx-colbreak" data-rdoc-colbreak="1"></span>B</p><p>C</p>`, page);

  it("writes each option with its [MS-DOC] sprm, in sprm index order", () => {
    const [s0, s1] = sepxs(bytes);
    const op = (s: [number, number[]][], o: number) => s.find(([x]) => x === o)?.[1];
    expect(op(s0!, 0x3009)).toEqual([0]); // sprmSBkc continuous
    expect(op(s0!, 0x3019)).toEqual([1]); // sprmSLBetween
    expect(op(s0!, 0x3005)).toEqual([1]); // sprmSFEvenlySpaced
    expect(op(s0!, 0xb025)).toEqual([104, 1]); // sprmSDzaGutter 360tw
    expect(op(s0!, 0xb017)).toEqual([194, 1]); // sprmSDyaHdrTop 450tw
    expect(op(s0!, 0xb018)).toEqual([88, 2]); // sprmSDyaHdrBottom 600tw
    expect(op(s1!, 0x3009)).toEqual([4]); // odd page
    expect(op(s1!, 0x3005)).toEqual([0]);
    expect(s1!.filter(([x]) => x === 0xf203).map(([, v]) => v)).toEqual([[0, 0xb8, 0x0b], [1, 0x82, 0x14]]); // iCol, 3000 / 5250tw
    expect(op(s1!, 0xf204)).toEqual([0, 0x68, 0x01]); // 360tw after column 0
    expect(op(s1!, 0x5040)).toEqual([2, 0]); // sprmSNfcFtnRef lower roman
    expect(op(s1!, 0x5042)).toEqual([3, 0]); // sprmSNfcEdnRef upper letter
    expect(op(s1!, 0x3228)).toEqual([1]); // sprmSFBiDi
    for (const s of [s0!, s1!]) { const idx = s.map(([x]) => x & 0x1ff); expect(idx).toEqual([...idx].sort((a, b) => a - b)); }
  });

  it("reads them back, with the column break and mirrored margins", () => {
    const p = docToParts(bytes);
    const s = secJson(p.body);
    expect(s).toMatchObject({ start: "continuous", colSep: true, gutter: 24, hdrDist: 30, ftrDist: 40 });
    expect(p.page).toMatchObject({ start: "oddPage", colWidths: [200, 350], colSpaces: [24], mirrorMargins: true, rtl: true });
    expect(p.body).toContain("data-rdoc-colbreak");
  });
});
