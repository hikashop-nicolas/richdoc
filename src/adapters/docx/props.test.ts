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
