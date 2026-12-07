import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { docxToParts, htmlToDocx } from "./index";

// Paragraph, table, picture and page display properties (indents, line rules, headings, ...).
const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`;
function docx(body: string, styles?: string, extra: Record<string, string> = {}): Uint8Array {
  return zipSync({
    "[Content_Types].xml": strToU8("<Types/>"),
    "_rels/.rels": strToU8("<Relationships/>"),
    "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${NS}><w:body>${body}</w:body></w:document>`),
    "word/_rels/document.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`),
    ...(styles ? { "word/styles.xml": strToU8(`<?xml version="1.0"?><w:styles ${NS}>${styles}</w:styles>`) } : {}),
    ...Object.fromEntries(Object.entries(extra).map(([k, v]) => [k, strToU8(v)])),
  });
}
const saved = (d: Uint8Array, html = docxToParts(d).body): string => strFromU8(unzipSync(htmlToDocx(html, d))["word/document.xml"]!);
const para = (pPr: string, text = "x") => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

describe("docx deeply nested tables", () => {
  it("opens a 40-level nesting, shows the deepest levels read-only and saves every level", () => {
    const n = 40;
    let body = "";
    for (let i = 0; i < n; i++) body += `<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>L${i}</w:t></w:r></w:p>`;
    for (let i = 0; i < n; i++) body += "</w:tc></w:tr></w:tbl>";
    const d = docx(body + "<w:p/>");
    const html = docxToParts(d).body;
    expect(html).toContain('class="docx-pass-block"');
    expect(html).toContain("L39");
    const xml = saved(d, html);
    expect(xml.match(/<w:tbl[ >]/g)?.length).toBe(n);
    expect(xml).toContain("<w:t>L39</w:t>");
  });
});

describe("docx paragraph indents and line rules", () => {
  it("shows first-line, hanging and right indents and exact / at-least spacing", () => {
    const d = docx(
      para('<w:ind w:left="720" w:firstLine="360"/>', "a") +
      para('<w:ind w:left="1440" w:right="720" w:hanging="720"/>', "b") +
      para('<w:spacing w:line="360" w:lineRule="exact"/>', "c") +
      para('<w:spacing w:line="480" w:lineRule="atLeast"/>', "d"),
    );
    const { body } = docxToParts(d);
    expect(body).toContain('style="margin-left:48px;text-indent:24px"');
    expect(body).toContain('style="margin-left:96px;margin-right:48px;text-indent:-48px"');
    expect(body).toContain('style="line-height:24px"');
    expect(body).toMatch(/style="line-height:32px" data-rdoc-line-rule="atLeast"/);
    expect(body).not.toContain("data-docx-ppr"); // all modeled now
    const xml = saved(d);
    expect(xml).toContain('<w:ind w:left="720" w:firstLine="360"/>');
    expect(xml).toContain('<w:ind w:left="1440" w:right="720" w:hanging="720"/>');
    expect(xml).toContain('<w:spacing w:line="360" w:lineRule="exact"/>');
    expect(xml).toContain('<w:spacing w:line="480" w:lineRule="atLeast"/>');
  });

  it("drops an indent and a line rule removed in the editor", () => {
    const d = docx(para('<w:keepNext/><w:spacing w:line="360" w:lineRule="exact"/><w:ind w:firstLine="360"/>'));
    const html = docxToParts(d).body.replace(/ style="[^"]*"/, "");
    const xml = saved(d, html);
    expect(xml).not.toContain("w:firstLine");
    expect(xml).not.toContain("w:lineRule");
    expect(xml).toContain("<w:keepNext/>");
  });

  it("leaves a list item's hanging indent to its marker and keeps it on save", () => {
    const num = `<?xml version="1.0"?><w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    const d = docx(para('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720" w:hanging="360"/>'), undefined, { "word/numbering.xml": num });
    expect(docxToParts(d).body).not.toContain("text-indent");
    expect(saved(d)).toContain('w:hanging="360"');
  });

  it("reads the paragraph's own properties, not a tracked change's old ones", () => {
    const d = docx(para('<w:pPrChange w:id="1" w:author="Ann"><w:pPr><w:jc w:val="center"/><w:ind w:left="2880"/><w:spacing w:line="600" w:lineRule="exact"/></w:pPr></w:pPrChange>'));
    const { body } = docxToParts(d);
    expect(body).not.toContain("text-align:center");
    expect(body).not.toContain("margin-left");
    expect(body).not.toContain("line-height");
    expect(body).toContain('data-rev-ppr="Ann"');
    expect(saved(d)).toContain('w:author="Ann"');
  });

  it("gives style CSS first-line, right and exact / at-least line values", () => {
    const st = `<w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Body"/><w:pPr><w:ind w:right="300" w:firstLine="567"/><w:spacing w:line="300" w:lineRule="atLeast"/></w:pPr></w:style>`;
    const { styleCss } = docxToParts(docx(para('<w:pStyle w:val="Body"/>'), st));
    expect(styleCss).toContain('[data-rdoc-style="Body"]{margin-right:20px;text-indent:38px;line-height:20px;--rdoc-line-rule:atLeast}');
    expect(styleCss).toContain('[data-rdoc-style="Body"]:not([style*="line-height"]) *{line-height:normal}');
  });
});

describe("docx headings by style name and outline level", () => {
  const styles = `<w:style w:type="paragraph" w:styleId="berschrift1"><w:name w:val="heading 1"/><w:rPr><w:sz w:val="40"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading8"><w:name w:val="heading 8"/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Kapitel"><w:name w:val="Kapitel"/><w:basedOn w:val="Outline2"/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Outline2"><w:name w:val="Outline2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>`;
  it("renders localised, outline-level and deep headings as headings and saves them as read", () => {
    const d = docx(para('<w:pStyle w:val="berschrift1"/>', "A") + para('<w:pStyle w:val="Kapitel"/>', "B") + para('<w:outlineLvl w:val="2"/>', "C") + para('<w:pStyle w:val="Heading8"/>', "D"), styles);
    const { body, styleCss } = docxToParts(d);
    expect(body).toMatch(/<h1[^>]*data-docx-hstyle="berschrift1"[^>]*>A<\/h1>/);
    expect(body).toMatch(/<h2[^>]*data-docx-hstyle="Kapitel"[^>]*>B<\/h2>/);
    expect(body).toMatch(/<h3[^>]*data-docx-hstyle=""[^>]*>C<\/h3>/);
    expect(body).toMatch(/<h6[^>]*data-rdoc-level="8"[^>]*>D<\/h6>/);
    expect(styleCss).toContain('.docxedit-doc h1[data-docx-hstyle="berschrift1"]{font-size:20pt}');
    const xml = saved(d);
    expect(xml).toContain('<w:pStyle w:val="berschrift1"/>');
    expect(xml).toContain('<w:pStyle w:val="Kapitel"/>');
    expect(xml).toMatch(/<w:p><w:pPr><w:outlineLvl w:val="2"\/><\/w:pPr><w:r><w:t[^>]*>C/);
    expect(xml).toContain('<w:pStyle w:val="Heading8"/>');
  });
  it("uses the localised style for a heading changed in the editor, and drops a stale outline level", () => {
    const d = docx(para('<w:outlineLvl w:val="0"/>', "C"), styles);
    const html = docxToParts(d).body.replace(/<h1/, "<h1 data-x").replace(/^<h1([^>]*)>C<\/h1>$/, "<p$1>C</p>");
    expect(saved(d, html)).not.toContain("w:outlineLvl");
    const xml = saved(d, "<h1>New</h1>");
    expect(xml).toContain('<w:pStyle w:val="berschrift1"/>');
  });
});

describe("docx paragraph direction", () => {
  it("shows a w:bidi paragraph right to left with Word's start / end alignment and saves it", () => {
    const d = docx(para("<w:bidi/>", "a") + para('<w:bidi/><w:jc w:val="right"/>', "b"));
    const { body } = docxToParts(d);
    expect(body).toMatch(/<p dir="rtl"[^>]*>a<\/p>/);
    expect(body).toMatch(/<p style="text-align:left" dir="rtl"[^>]*>b<\/p>/);
    const xml = saved(d);
    expect(xml).toContain("<w:p><w:pPr><w:bidi/></w:pPr>");
    expect(xml).toContain('<w:bidi/><w:jc w:val="right"/>');
  });
});

describe("docx table display properties", () => {
  const tc = (tcPr: string, t = "x") => `<w:tc><w:tcPr>${tcPr}</w:tcPr><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
  it("floats a positioned table and shows alignment, row heights, cell margins, direction and no-wrap", () => {
    const tbl = (tblPr: string, rows: string) => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid>${rows}</w:tbl>`;
    const d = docx(
      tbl('<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpY="1135"/>', `<w:tr><w:trPr><w:trHeight w:val="1812"/></w:trPr>${tc("")}</w:tr>`) +
      tbl('<w:jc w:val="center"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>', `<w:tr><w:trPr><w:trHeight w:val="300" w:hRule="exact"/><w:ins w:id="1" w:author="Ann"/></w:trPr>${tc('<w:tcMar><w:top w:w="150" w:type="dxa"/></w:tcMar><w:textDirection w:val="btLr"/><w:noWrap/>')}</w:tr>`) +
      "<w:p/>",
    );
    const { body } = docxToParts(d);
    expect(body).toMatch(/<table class="docx-table" contenteditable="false" data-rdoc-float="left"[^>]*style="margin:76px 0 0px 0px"/);
    expect(body).toContain('<tr style="height:121px"');
    expect(body).toMatch(/style="margin-left:auto;margin-right:auto"/);
    expect(body).toContain('<tr style="height:20px" class="docx-row-ins"');
    expect(body).toContain('style="width:100px;white-space:nowrap"');
    expect(body).toContain('style="padding:10px 0px 0px 0px;writing-mode:vertical-rl;transform:rotate(180deg);height:20px;max-height:20px;overflow:hidden"');
    const xml = saved(d);
    expect(xml).toContain('w:tblpY="1135"');
    expect(xml).toContain('<w:trHeight w:val="300" w:hRule="exact"/>');
  });
});

describe("docx picture cropping", () => {
  it("shows only the kept part of a cropped picture and saves the crop", () => {
    const png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
    const A = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
    const run = `<w:p><w:r><w:drawing><wp:inline ${A}><wp:extent cx="952500" cy="476250"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId9"/><a:srcRect l="10000" t="20000" r="30000"/><a:stretch/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    const files = unzipSync(docx(run));
    files["word/_rels/document.xml.rels"] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/></Relationships>`);
    files["word/media/p.png"] = Uint8Array.from(atob(png), (c) => c.charCodeAt(0));
    const d = zipSync(files);
    const { body } = docxToParts(d);
    expect(body).toContain('data-rdoc-crop="10,20,30,0"');
    expect(decodeURIComponent(body.match(/src="data:image\/svg\+xml;charset=utf-8,([^"]+)"/)![1]!)).toContain('viewBox="10 20 60 80"');
    expect(saved(d)).toContain('<a:srcRect l="10000" t="20000" r="30000"/>');
  });
});

describe("docx page-level looks", () => {
  it("shows the page colour on the page cards", () => {
    const d = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "word/document.xml": strToU8(`<w:document ${NS}><w:background w:color="FFF2CC"/><w:body>${para("", "a")}</w:body></w:document>`),
      "word/_rels/document.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`),
    });
    expect(docxToParts(d).styleCss).toContain(".docxedit-pagecard.docxedit-pagecard{background-color:#FFF2CC}");
  });

  it("shows a page break before from the paragraph's style, without adding one on save", () => {
    const st = `<w:style w:type="paragraph" w:styleId="Chapter"><w:name w:val="Chapter"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style>`;
    const d = docx(para("", "a") + para('<w:pStyle w:val="Chapter"/>', "b"), st);
    const { body } = docxToParts(d);
    expect(body).toMatch(/a<\/p><span[^>]*data-docx-pagebreak="auto"/);
    expect(saved(d)).not.toContain("<w:br w:type=\"page\"/>");
  });
});

describe("docx edited styles keep the new paragraph properties", () => {
  it("writes first-line, right, exact / at-least line and direction into a style, in schema order", () => {
    const st = `<w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Body"/><w:pPr><w:keepNext/><w:spacing w:line="300" w:lineRule="atLeast"/><w:ind w:right="300" w:firstLine="567"/></w:pPr></w:style>`;
    const d = docx(para('<w:pStyle w:val="Body"/>'), st);
    const parts = docxToParts(d);
    const css = parts.styleDefs!.find((s) => s.id === "Body")!.css;
    expect(css).toMatchObject({ "text-indent": "38px", "margin-right": "20px", "line-height": "20px", "--rdoc-line-rule": "atLeast" });
    const out = unzipSync(htmlToDocx(parts.body, d, undefined, { newStyles: [{ id: "Body", name: "Body", kind: "paragraph", css: { ...css, direction: "rtl" } }] }));
    expect(strFromU8(out["word/styles.xml"]!)).toContain('<w:pPr><w:keepNext/><w:bidi/><w:spacing w:line="300" w:lineRule="atLeast"/><w:ind w:right="300" w:firstLine="570"/></w:pPr>');
  });
});

describe("docx pagination inputs", () => {
  it("floats a positioned table inside a cell so text beside it wraps", () => {
    const inner = '<w:tbl><w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpY="15"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>in</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const d = docx(`<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:tblpY="15"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${inner}<w:p/></w:tc></w:tr></w:tbl><w:p/>`);
    const { body } = docxToParts(d);
    expect(body).toMatch(/data-rdoc-float="left"[^>]*style="margin:1px 0 0px 0px"/);
    expect(body).toMatch(/data-rdoc-float="left"[^>]*style="float:left;margin:1px 12px 0px 0px"/);
  });
  it("reads the header and footer distances from the page margins", () => {
    const d = docx('<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="2160" w:left="1440" w:header="720" w:footer="1800"/></w:sectPr>');
    const { page } = docxToParts(d);
    expect(page).toMatchObject({ headerFromPx: 48, footerFromPx: 120, margin: { top: 96, bottom: 144 } });
  });
});
