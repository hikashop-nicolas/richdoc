import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { docxToHtml, htmlToDocx } from "./index";

// Regressions found by round-tripping a public corpus of real .docx files (an edit, then a save).

const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const docx = (body: string): Uint8Array =>
  zipSync({
    "[Content_Types].xml": strToU8("<Types/>"),
    "_rels/.rels": strToU8("<Relationships/>"),
    "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W_NS}><w:body>${body}<w:sectPr/></w:body></w:document>`),
    "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
  });
const p = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
const saved = (src: Uint8Array, edit = (h: string) => h.replace("Start", "Start!")) =>
  strFromU8(unzipSync(htmlToDocx(edit(docxToHtml(src)), src))["word/document.xml"]);
const texts = (xml: string) => Array.from(xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g), (m) => m[1]);

describe("corpus regressions", () => {
  it("keeps each cell of a table that holds nested tables in its own cell", () => {
    const inner = (t: string) => `<w:tbl><w:tr><w:tc>${p(t)}</w:tc></w:tr></w:tbl>`;
    const body = p("Start") + `<w:tbl><w:tr><w:tc>${inner("Inner L")}${p("Outer L")}</w:tc><w:tc>${inner("Inner R")}${p("Outer R")}</w:tc></w:tr></w:tbl>`;
    expect(texts(saved(docx(body)))).toEqual(["Start!", "Inner L", "Outer L", "Inner R", "Outer R"]);
  });

  it("does not turn an empty paragraph into a line break", () => {
    const xml = saved(docx(p("Start") + "<w:p/>" + p("End")));
    expect(xml).not.toContain("<w:br");
    expect((xml.match(/<w:p[ >/]/g) ?? []).length).toBe(3);
  });

  it("keeps a real trailing line break", () => {
    const xml = saved(docx(p("Start") + "<w:p><w:r><w:t>Line</w:t><w:br/></w:r></w:p>"));
    expect((xml.match(/<w:br\/>/g) ?? []).length).toBe(1);
  });

  it("keeps a deletion nested inside an insertion deleted", () => {
    const rev = (tag: string, who: string) => `w:id="${who.length}" w:author="${who}" w:date="2025-01-01T00:00:00Z"`;
    const body =
      p("Start") +
      `<w:p><w:ins ${rev("ins", "Alice")}><w:r><w:t>AAA</w:t></w:r><w:del ${rev("del", "Bob")}><w:r><w:delText>BBB</w:delText></w:r></w:del><w:r><w:t>CCC</w:t></w:r></w:ins></w:p>`;
    const html = docxToHtml(docx(body));
    expect(html).toMatch(/<ins[^>]*>AAA<del[^>]*>BBB<\/del>CCC<\/ins>/);
    const xml = saved(docx(body));
    expect(xml).toMatch(/<w:ins [^>]*><w:r><w:t[^>]*>AAA<\/w:t><\/w:r><w:del [^>]*w:author="Bob"[^>]*><w:r>(?:<w:rPr\/>)?<w:delText[^>]*>BBB<\/w:delText>/);
    expect(texts(xml)).not.toContain("BBB");
  });

  it("keeps revision ids unique next to a block kept verbatim", () => {
    const d = 'w:author="A" w:date="2025-01-01T00:00:00Z"';
    const kept = `<w:sdt><w:sdtContent><w:p><w:pPr><w:rPr><w:del w:id="1" ${d}/></w:rPr></w:pPr><w:r><w:t>Kept</w:t></w:r></w:p></w:sdtContent></w:sdt>`;
    const body = kept + p("Start") + `<w:p><w:ins w:id="2" ${d}><w:r><w:t>new</w:t></w:r></w:ins></w:p>`;
    const ids = Array.from(saved(docx(body)).matchAll(/<w:(?:ins|del) [^>]*w:id="(\d+)"/g), (m) => m[1]);
    expect(ids.length).toBe(2);
    expect(new Set(ids).size).toBe(2);
  });

  it("keeps list items that start below level 0, and a numbered heading's style", () => {
    const item = (lvl: number, t: string, style = "") =>
      `<w:p><w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ""}<w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;
    const xml = saved(docx(p("Start") + item(1, "Chapter", "Heading1") + p("Body") + item(2, "Deep")));
    expect(texts(xml)).toEqual(["Start!", "Chapter", "Body", "Deep"]);
    expect(xml).toMatch(/<w:pStyle w:val="Heading1"\/><w:numPr><w:ilvl w:val="1"\/>/);
  });

  it("never shows field instructions in text kept verbatim", () => {
    const fc = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`;
    const it_ = (t: string) => `<w:r><w:instrText> ${t} </w:instrText></w:r>`;
    // An unknown field with a nested field in its instruction (IF { MERGEFIELD x } = ...).
    const body = `<w:p>${fc("begin")}${it_("IF")}${fc("begin")}${it_("MERGEFIELD x")}${fc("separate")}<w:r><w:t>nested</w:t></w:r>${fc("end")}${it_('= "a" "yes" "no"')}${fc("separate")}<w:r><w:t>yes</w:t></w:r>${fc("end")}</w:p>`;
    const d = document.createElement("div");
    d.innerHTML = docxToHtml(docx(body));
    expect(d.textContent).toBe("yes");
  });

  it("shows an inline text box once, without the fields inside it", () => {
    const tb = `<w:txbxContent><w:p><w:r><w:t xml:space="preserve">Fig </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>SEQ Fig \\* ARABIC</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:txbxContent>`;
    const ns = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"';
    const run = `<w:r ${ns}><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="T"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx>${tb}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>${tb}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`;
    const d = document.createElement("div");
    d.innerHTML = docxToHtml(docx(p("Start") + `<w:p>${run}</w:p>`));
    expect(d.textContent).toBe("StartFig 3");
    expect(d.querySelector(".docx-shape")).not.toBeNull();
  });

  it("reads hyphen, carriage return and alignment-tab run children as text", () => {
    const body = p("Start") + '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>e</w:t><w:noBreakHyphen/><w:t>mail co</w:t><w:softHyphen/><w:t>op</w:t><w:cr/><w:t>x</w:t><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/><w:t>y</w:t></w:r></w:p>';
    const html = docxToHtml(docx(body));
    expect(html).not.toContain("docx-pass");
    expect(html).toContain("<strong>e\u2011mail co\u00ADop<br>x");
    const xml = saved(docx(body));
    expect(xml).toMatch(/<w:t[^>]*>e<\/w:t><w:noBreakHyphen\/><w:t[^>]*>mail co<\/w:t><w:softHyphen\/>/);
    expect(xml).toContain('<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"');
  });

  it("reads smart tags, custom XML and content controls as editable text and keeps them", () => {
    const body =
      p("Start") +
      '<w:p><w:smartTag w:uri="urn:x" w:element="place"><w:smartTagPr><w:attr w:name="n" w:val="v"/></w:smartTagPr><w:r><w:rPr><w:i/></w:rPr><w:t>Paris</w:t></w:r></w:smartTag>' +
      '<w:customXml w:element="who"><w:r><w:t> Ann</w:t></w:r></w:customXml>' +
      '<w:sdt><w:sdtPr><w:alias w:val="Note"/><w:id w:val="7"/></w:sdtPr><w:sdtContent><w:r><w:t> here</w:t></w:r></w:sdtContent></w:sdt></w:p>';
    const html = docxToHtml(docx(body));
    expect(html).not.toContain("docx-pass");
    expect(html).toContain("<em>Paris</em>");
    const xml = saved(docx(body), (h) => h.replace("Start", "Start!").replace("Ann", "Anna"));
    expect(xml).toMatch(/<w:smartTag w:uri="urn:x" w:element="place"[^>]*><w:smartTagPr>.*<\/w:smartTagPr><w:r><w:rPr><w:i\/><\/w:rPr><w:t[^>]*>Paris</);
    expect(xml).toMatch(/<w:customXml w:element="who"[^>]*><w:r><w:t[^>]*> Anna<\/w:t><\/w:r><\/w:customXml>/);
    expect(xml).toMatch(/<w:sdt[^>]*><w:sdtPr><w:alias w:val="Note"\/><w:id w:val="7"\/><\/w:sdtPr><w:sdtContent><w:r><w:t[^>]*> here</);
  });

  it("keeps a move as a move", () => {
    const d = 'w:author="A" w:date="2025-01-01T00:00:00Z"';
    const body = p("Start") + `<w:p><w:moveFrom w:id="1" ${d}><w:r><w:delText>gone</w:delText></w:r></w:moveFrom><w:moveTo w:id="2" ${d}><w:r><w:t>moved</w:t></w:r></w:moveTo></w:p>`;
    expect(docxToHtml(docx(body))).toMatch(/<del class="docx-del" data-docx-move="moveFrom"[^>]*>gone<\/del><ins class="docx-ins" data-docx-move="moveTo"[^>]*>moved<\/ins>/);
    const xml = saved(docx(body));
    expect(xml).toMatch(/<w:moveFrom [^>]*><w:r>(?:<w:rPr\/>)?<w:delText[^>]*>gone<\/w:delText><\/w:r><\/w:moveFrom><w:moveTo [^>]*><w:r>(?:<w:rPr\/>)?<w:t[^>]*>moved/);
  });

  it("keeps fields inside links and tracked insertions", () => {
    const fc = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`;
    const pageref = `${fc("begin")}<w:r><w:instrText> PAGEREF _Toc1 \\h </w:instrText></w:r>${fc("separate")}<w:r><w:t>4</w:t></w:r>${fc("end")}`;
    const d = 'w:id="9" w:author="A" w:date="2025-01-01T00:00:00Z"';
    const body = p("Start") + `<w:p><w:hyperlink w:anchor="_Toc1"><w:r><w:t>Intro</w:t></w:r>${pageref}</w:hyperlink></w:p><w:p><w:ins ${d}><w:r><w:t>See </w:t></w:r>${pageref}</w:ins></w:p>`;
    const html = docxToHtml(docx(body));
    expect(html).toMatch(/<a href="#_Toc1">Intro<span class="docx-xref" data-rdoc-xref="_Toc1" data-rdoc-xref-fmt="page"[^>]*>4<\/span><\/a>/);
    const xml = saved(docx(body));
    expect(xml).toMatch(/<w:hyperlink w:anchor="_Toc1">.*<w:fldSimple w:instr=" PAGEREF _Toc1 \\h ">.*<\/w:hyperlink>/);
    // fldSimple is not allowed in w:ins: the field is written as complex runs there.
    expect(xml).toMatch(/<w:ins [^>]*>.*<w:fldChar w:fldCharType="begin"\/>.*<w:instrText[^>]*> PAGEREF _Toc1 \\h <\/w:instrText>.*<w:fldChar w:fldCharType="end"\/><\/w:r><\/w:ins>/);
  });

  it("reads block content controls as ordinary blocks and wraps them again on save", () => {
    const sdt = (id: string, inner: string) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr><w:sdtEndPr/><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
    const tbl = `<w:tbl><w:tr><w:tc>${p("Cell")}</w:tc></w:tr></w:tbl>`;
    const item = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>`;
    const body = sdt("1", p("Title") + p("Start") + tbl + sdt("2", p("Inner")) + item) + p("After");
    const html = docxToHtml(docx(body));
    expect(html).not.toContain("docx-pass-block");
    expect(html).toMatch(/<p data-docx-bsdt="[^"]+">Title<\/p>/);
    const xml = saved(docx(body));
    expect(texts(xml)).toEqual(["Title", "Start!", "Cell", "Inner", "Item", "After"]);
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    const outer = doc.getElementsByTagName("w:body")[0]!.children[0]!;
    expect(outer.tagName).toBe("w:sdt");
    expect(Array.from(outer.children).map((c) => c.tagName)).toEqual(["w:sdtPr", "w:sdtEndPr", "w:sdtContent"]);
    const content = outer.children[2]!;
    expect(Array.from(content.children).map((c) => c.tagName)).toEqual(["w:p", "w:p", "w:tbl", "w:sdt", "w:p"]);
    expect(content.children[3]!.getElementsByTagName("w:id")[0]!.getAttribute("w:val")).toBe("2");
    expect(xml).not.toContain("rdoc-bsdt");
    expect(doc.getElementsByTagName("w:body")[0]!.children[1]!.tagName).toBe("w:p");
  });

  it("reads a table of contents as a live TOC block and keeps its switches", () => {
    const fc = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`;
    const instr = (t: string) => `<w:r><w:instrText xml:space="preserve"> ${t} </w:instrText></w:r>`;
    const entry = (style: string, text: string, page: string, lead = "", tail = "") =>
      `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${lead}<w:hyperlink w:anchor="_Toc${page}"><w:r><w:t>${text}</w:t></w:r><w:r><w:tab/></w:r>${fc("begin")}${instr(`PAGEREF _Toc${page} \\h`)}${fc("separate")}<w:r><w:t>${page}</w:t></w:r>${fc("end")}</w:hyperlink>${tail}</w:p>`;
    const toc =
      entry("TOC1", "Intro", "2", fc("begin") + instr('TOC \\o "1-5" \\h \\z \\u') + fc("separate")) + entry("TOC2", "Details", "3") + `<w:p>${fc("end")}</w:p>`;
    const body = `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr><w:sdtContent>${p("Contents")}${toc}</w:sdtContent></w:sdt>` + p("Start");
    const html = docxToHtml(docx(body));
    const d = document.createElement("div");
    d.innerHTML = html;
    const block = d.querySelector(".docx-field-toc")!;
    expect(block.getAttribute("data-field-instr")).toBe('TOC \\o "1-5" \\h \\z \\u');
    expect(Array.from(block.querySelectorAll(".docx-field-toc-row"), (r) => `${r.className}|${r.textContent}`)).toEqual(["docx-field-toc-row toc-h1|Intro2", "docx-field-toc-row toc-h2|Details3"]);
    expect(d.textContent).not.toMatch(/TOC|PAGEREF/);
    const xml = saved(docx(body));
    expect(xml).toContain('<w:instrText xml:space="preserve"> TOC \\o "1-5" \\h \\z \\u </w:instrText>');
    expect(texts(xml)).toEqual(["Contents", "Intro", "2", "Details", "3", "Start!"]);
    expect(xml).toMatch(/^.*<w:body><w:sdt[^>]*><w:sdtPr>.*<\/w:sdtContent><\/w:sdt><w:p>/);
  });

  it("leaves a table of contents with text after its end as it was", () => {
    const fc = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`;
    const body = `<w:p>${fc("begin")}<w:r><w:instrText> TOC </w:instrText></w:r>${fc("separate")}<w:r><w:t>Entry</w:t></w:r>${fc("end")}<w:r><w:t> tail</w:t></w:r></w:p>`;
    const html = docxToHtml(docx(body));
    expect(html).not.toContain("docx-field-toc");
    const d = document.createElement("div");
    d.innerHTML = html;
    expect(d.textContent).toBe("Entry tail");
  });

  it("keeps a paragraph's page break before as a paragraph property", () => {
    const pbb = (t: string, style = "") => `<w:p><w:pPr>${style}<w:pageBreakBefore/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;
    const body = p("Start") + pbb("Chapter", '<w:pStyle w:val="Heading1"/>') + pbb("Plain");
    const html = docxToHtml(docx(body));
    expect(html).toContain('data-docx-pagebreak="manual"');
    const xml = saved(docx(body));
    expect(xml).not.toContain("<w:br");
    expect(xml).toContain('<w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore/></w:pPr>');
    expect((xml.match(/<w:pageBreakBefore\/>/g) ?? []).length).toBe(2);
    // The break removed in the editor: the property goes with it.
    const xml2 = saved(docx(body), (h) => h.replace(/<span data-rdoc-pbb [^>]*><\/span>(<p)/, "$1"));
    expect((xml2.match(/<w:pageBreakBefore\/>/g) ?? []).length).toBe(1);
  });

  it("keeps paragraph properties the editor cannot show through an edit", () => {
    const para = (ppr: string, t: string) => `<w:p><w:pPr>${ppr}</w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;
    const body =
      p("Start") +
      para('<w:pStyle w:val="Heading2"/><w:rPr><w:vanish/><w:specVanish/></w:rPr>', "Run-in") +
      para('<w:pStyle w:val="Centered"/><w:jc w:val="left"/>', "Left") +
      para('<w:pStyle w:val="ListParagraph"/><w:ind w:left="0"/>', "Flush") +
      para('<w:tabs><w:tab w:val="clear" w:pos="720"/><w:tab w:val="left" w:pos="0"/><w:tab w:val="right" w:pos="9000"/></w:tabs><w:spacing w:before="0" w:after="0"/><w:ind w:hanging="283" w:start="709"/>', "Tabs");
    const xml = saved(docx(body));
    expect(xml).toContain('<w:pStyle w:val="Heading2"/><w:rPr><w:vanish/><w:specVanish/></w:rPr>');
    expect(xml).toContain('<w:pStyle w:val="Centered"/><w:jc w:val="left"/>');
    expect(xml).toContain('<w:pStyle w:val="ListParagraph"/><w:ind w:left="0"/>');
    expect(xml).toMatch(/<w:tabs><w:tab w:val="left" w:pos="0"[^>]*\/><w:tab w:val="clear" w:pos="720"[^>]*\/><w:tab w:val="right" w:pos="9000"\/><\/w:tabs>/);
    expect(xml).toMatch(/<w:ind w:left="709" w:hanging="283"\/>/);
  });

  it("does not number a paragraph from the old numbering of a tracked property change", () => {
    const body = p("Start") + '<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:pPrChange w:id="1" w:author="a"><w:pPr><w:pStyle w:val="ListBullet"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Changed</w:t></w:r></w:p>';
    expect(docxToHtml(docx(body))).toMatch(/<h1[^>]*>Changed<\/h1>/);
    const xml = saved(docx(body));
    expect((xml.match(/<w:numPr>/g) ?? []).length).toBe(1);
  });

  it("reads hyperlink fields as links and legacy fields with their cached result", () => {
    const fc = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`;
    const field = (instr: string, result: string) => `${fc("begin")}<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>${fc("separate")}${result}${fc("end")}`;
    const body =
      p("Start") +
      `<w:p>${field('HYPERLINK "https://example.com/" \\o "tip"', '<w:r><w:rPr><w:b/></w:rPr><w:t>site</w:t></w:r>')}</w:p>` +
      `<w:p>${field('HYPERLINK \\l "_Ref1"', "<w:r><w:t>there</w:t></w:r>")}</w:p>` +
      `<w:p>${field("MERGEFIELD Name \\* MERGEFORMAT", '<w:r><w:rPr><w:i/></w:rPr><w:t>«Name»</w:t></w:r>')}<w:fldSimple w:instr=" DOCPROPERTY Company "><w:r><w:t>ACME</w:t></w:r></w:fldSimple></w:p>`;
    const html = docxToHtml(docx(body));
    expect(html).toContain('<a href="https://example.com/"><strong>site</strong></a>');
    expect(html).toContain('<a href="#_Ref1">there</a>');
    expect(html).toMatch(/<em><span class="docx-field" data-field="MERGEFIELD" data-field-instr="MERGEFIELD Name \\\* MERGEFORMAT"[^>]*>«Name»<\/span><\/em>/);
    expect(html).toMatch(/data-field="DOCPROPERTY"[^>]*>ACME</);
    const xml = saved(docx(body));
    expect(xml).toMatch(/<w:hyperlink r:id="rId\d+"><w:r><w:rPr><w:b\/><\/w:rPr><w:t[^>]*>site<\/w:t><\/w:r><\/w:hyperlink>/);
    expect(xml).toContain('<w:hyperlink w:anchor="_Ref1">');
    expect(xml).toMatch(/<w:fldSimple w:instr=" MERGEFIELD Name \\\* MERGEFORMAT "><w:r><w:rPr><w:i\/><\/w:rPr><w:t[^>]*>«Name»/);
    expect(xml).toContain('<w:fldSimple w:instr=" DOCPROPERTY Company ">');
  });

  it("keeps a level-only numbering override on the paragraph style's list", () => {
    const styles = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Restart"><w:pPr><w:numPr><w:numId w:val="4"/></w:numPr></w:pPr></w:style></w:styles>';
    const files = unzipSync(docx(p("Start") + '<w:p><w:pPr><w:pStyle w:val="Restart"/><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr><w:r><w:t>own level</w:t></w:r></w:p>'));
    files["word/styles.xml"] = strToU8(styles);
    const xml = saved(zipSync(files));
    expect(xml).toMatch(/<w:numPr><w:ilvl w:val="1"\/><w:numId w:val="4"\/><\/w:numPr>/);
  });
});
