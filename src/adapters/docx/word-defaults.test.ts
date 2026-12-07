// A saved package carries what Word needs: styles the body uses, settings defaults, separator
// refs for note numbering and the note number marks (round 12 Word for the web checks).
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { docxToParts, htmlToDocx } from "./index";

const WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const CT = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
const RELS = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
const pkg = (body: string, extra: Record<string, string> = {}) =>
  zipSync({
    "[Content_Types].xml": strToU8(CT),
    "_rels/.rels": strToU8(RELS),
    "word/document.xml": strToU8(`<w:document xmlns:w="${WNS}"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`),
    "word/_rels/document.xml.rels": strToU8(RELS),
    ...Object.fromEntries(Object.entries(extra).map(([k, v]) => [k, strToU8(v)])),
  });
const parse = (b: Uint8Array) => new DOMParser().parseFromString(strFromU8(b), "application/xml");
const styleIds = (files: Record<string, Uint8Array>) => Array.from(parse(files["word/styles.xml"]!).getElementsByTagName("w:style")).map((s) => s.getAttribute("w:styleId"));

describe("docx save adds the parts Word needs", () => {
  it("mints styles.xml with the heading style a style-less source uses", () => {
    const src = pkg(`<w:p><w:r><w:t>x</w:t></w:r></w:p>`);
    const files = unzipSync(htmlToDocx(`<h1>Title</h1><p>Body</p>`, src));
    expect(strFromU8(files["word/document.xml"]!)).toContain('<w:pStyle w:val="Heading1"/>');
    const ids = styleIds(files);
    expect(ids).toEqual(expect.arrayContaining(["Normal", "DefaultParagraphFont", "TableNormal", "NoList", "Heading1"]));
    const h1 = Array.from(parse(files["word/styles.xml"]!).getElementsByTagName("w:style")).find((s) => s.getAttribute("w:styleId") === "Heading1")!;
    expect(h1.getElementsByTagName("w:name")[0]!.getAttribute("w:val")).toBe("heading 1");
    expect(h1.getElementsByTagName("w:b").length).toBe(1);
    expect(h1.getElementsByTagName("w:outlineLvl")[0]!.getAttribute("w:val")).toBe("0");
    expect(strFromU8(files["[Content_Types].xml"]!)).toContain('PartName="/word/styles.xml"');
    expect(strFromU8(files["word/_rels/document.xml.rels"]!)).toMatch(/relationships\/styles" Target="styles.xml"/);
    // Read back, the heading is still a heading.
    expect(docxToParts(zipSync(files)).body).toMatch(/<h1[^>]*>Title<\/h1>/);
  });

  it("adds only the missing definitions to an existing styles.xml", () => {
    const styles = `<w:styles xmlns:w="${WNS}"><w:style w:type="paragraph" w:default="1" w:styleId="Standard"><w:name w:val="Normal"/><w:rPr><w:sz w:val="30"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:color w:val="FF0000"/></w:rPr></w:style></w:styles>`;
    const src = pkg(`<w:p/>`, { "word/styles.xml": styles });
    const files = unzipSync(htmlToDocx(`<h1>A</h1><h2>B</h2><p>C</p>`, src));
    const doc = parse(files["word/styles.xml"]!);
    const all = Array.from(doc.getElementsByTagName("w:style"));
    expect(all.filter((s) => s.getAttribute("w:styleId") === "Heading1")).toHaveLength(1);
    expect(all.find((s) => s.getAttribute("w:styleId") === "Heading1")!.getElementsByTagName("w:color")[0]!.getAttribute("w:val")).toBe("FF0000");
    const h2 = all.find((s) => s.getAttribute("w:styleId") === "Heading2")!;
    expect(h2.getElementsByTagName("w:basedOn")[0]!.getAttribute("w:val")).toBe("Standard");
    expect(all.some((s) => s.getAttribute("w:styleId") === "Normal")).toBe(false);
  });

  it("leaves a package with styles and settings untouched when nothing is missing", () => {
    const styles = `<w:styles xmlns:w="${WNS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;
    const settings = `<w:settings xmlns:w="${WNS}"><w:zoom w:percent="90"/></w:settings>`;
    const src = pkg(`<w:p/>`, { "word/styles.xml": styles, "word/settings.xml": settings });
    const files = unzipSync(htmlToDocx(`<p>C</p>`, src));
    expect(strFromU8(files["word/styles.xml"]!)).toBe(styles);
    expect(strFromU8(files["word/settings.xml"]!)).toBe(settings);
  });

  it("mints settings.xml with Word's defaults and the footnote separator refs", () => {
    const footnotes = `<w:footnotes xmlns:w="${WNS}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:t>Old</w:t></w:r></w:p></w:footnote></w:footnotes>`;
    const src = pkg(`<w:p><w:r><w:t>x</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`, { "word/footnotes.xml": footnotes });
    const html = `<p>Note here<sup class="docx-fnref" data-fn-id="1" data-fn-kind="footnote"></sup>.</p>`;
    const page = { widthPx: 794, heightPx: 1123, margin: { top: 96, right: 96, bottom: 96, left: 96 }, noteFmt: { footnote: "lowerRoman" } };
    const files = unzipSync(htmlToDocx(html, src, undefined, { pageGeometry: page, notes: [{ id: "1", kind: "footnote", html: "<p>A footnote numbered i.</p>" }] }));
    const settings = strFromU8(files["word/settings.xml"]!);
    expect(settings).toMatch(/<w:defaultTabStop w:val="720"\/>.*<w:characterSpacingControl w:val="doNotCompress"\/>.*<w:footnotePr><w:numFmt w:val="lowerRoman"\/><w:footnote w:id="-1"\/><w:footnote w:id="0"\/><\/w:footnotePr><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http:\/\/schemas.microsoft.com\/office\/word" w:val="15"\/><\/w:compat>/);
    expect(strFromU8(files["[Content_Types].xml"]!)).toContain('PartName="/word/settings.xml"');
    expect(strFromU8(files["word/_rels/document.xml.rels"]!)).toContain('Target="settings.xml"');
    // The reference uses Word's style, and the note body leads with its number mark.
    const body = strFromU8(files["word/document.xml"]!);
    expect(body).toMatch(/<w:rStyle w:val="FootnoteReference"\/><w:vertAlign w:val="superscript"\/><\/w:rPr><w:footnoteReference w:id="1"\/>/);
    const fn = strFromU8(files["word/footnotes.xml"]!);
    expect(fn).toMatch(/<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"\/><\/w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteRef\/><\/w:r><w:r><w:t xml:space="preserve"> <\/w:t><\/w:r><w:r><w:t[^>]*>A footnote numbered i.<\/w:t>/);
    expect(styleIds(files)).toEqual(expect.arrayContaining(["FootnoteText", "FootnoteReference"]));
  });

  it("keeps one number mark over repeated saves", () => {
    const footnotes = `<w:footnotes xmlns:w="${WNS}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:t>N</w:t></w:r></w:p></w:footnote></w:footnotes>`;
    let bytes = pkg(`<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`, { "word/footnotes.xml": footnotes });
    for (let i = 0; i < 2; i++) {
      const p = docxToParts(bytes);
      bytes = htmlToDocx(p.body, bytes, undefined, { notes: p.notes!.map((n) => ({ id: n.id, kind: n.kind, html: n.html })) });
    }
    const files = unzipSync(bytes);
    expect(strFromU8(files["word/footnotes.xml"]!).match(/<w:footnoteRef\/>/g)).toHaveLength(1);
    expect(strFromU8(files["word/settings.xml"]!).match(/<w:footnote w:id="-1"\/>/g)).toHaveLength(1);
  });
});
