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
});
