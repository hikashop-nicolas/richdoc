import { describe, expect, it } from "vitest";
import { docToHtml, docToParts } from "./read";
import { htmlToDoc } from "./write";

// Character and paragraph properties through a write and a read.
const rt = (html: string) => docToHtml(htmlToDoc(html));

describe(".doc character properties", () => {
  it("keeps superscript and subscript", () => {
    const html = rt("<p>H<sub>2</sub>O and mc<sup>2</sup></p>");
    expect(html).toMatch(/H<sub>2<\/sub>O/);
    expect(html).toMatch(/mc<sup>2<\/sup>/);
  });
  it("keeps hidden text and double strikethrough", () => {
    const html = rt('<p>a <span class="docx-hidden">secret</span> <span class="docx-dstrike">gone</span></p>');
    expect(html).toMatch(/<span class="docx-hidden">secret<\/span>/);
    expect(html).toMatch(/<span class="docx-dstrike">gone<\/span>/);
  });
  it("keeps underline kinds, character spacing and shading", () => {
    const html = rt('<p><span style="text-decoration:underline;text-decoration-style:double">dbl</span> <span style="text-decoration:underline;text-decoration-style:wavy">wave</span> <span style="letter-spacing:2pt">wide</span> <span style="background-color:#ccddee">shaded</span> <span style="background-color:#ffff00">hi</span></p>');
    expect(html).toMatch(/text-decoration-style:double">dbl/);
    expect(html).toMatch(/text-decoration-style:wavy">wave/);
    expect(html).toMatch(/letter-spacing:2pt">wide/);
    expect(html).toMatch(/background-color:#ccddee">shaded/);
    expect(html).toMatch(/background-color:#ffff00">hi/);
  });
});

describe(".doc paragraph properties", () => {
  it("keeps first-line, left and right indents and line spacing", () => {
    const html = rt('<p style="margin-left:48px;text-indent:-24px;margin-right:32px;line-height:2">a</p><p style="line-height:20px">b</p><p style="line-height:18px" data-rdoc-line-rule="atLeast">c</p>');
    expect(html).toMatch(/<p style="margin-left:48px;text-indent:-24px;margin-right:32px;line-height:2">a/);
    expect(html).toMatch(/<p style="line-height:20px">b/);
    expect(html).toMatch(/<p style="line-height:18px" data-rdoc-line-rule="atLeast">c/);
  });
  it("keeps shading, tab stops, keep options and direction", () => {
    const tabs = JSON.stringify([{ pos: 96, val: "center" }, { pos: 480, val: "right", leader: "dot" }]).replace(/"/g, "&quot;");
    const html = rt(`<p style="background-color:#ddeeff" data-rdoc-tabstops="${tabs}" data-rdoc-keepnext data-rdoc-keeplines data-doc-widow="0">a\tb\tc</p><p dir="rtl">שלום</p><p dir="rtl" style="text-align:left">end</p>`);
    expect(html).toContain('style="background-color:#ddeeff"');
    expect(html).toContain(`data-rdoc-tabstops="${tabs}"`);
    expect(html).toMatch(/data-rdoc-keepnext data-rdoc-keeplines data-doc-widow="0"/);
    expect(html).toMatch(/<p dir="rtl">שלום/);
    expect(html).toMatch(/<p style="text-align:left" dir="rtl">end/);
  });
});

describe(".doc per-section headers", () => {
  it("keeps an earlier section's own header and footer", () => {
    const geom = JSON.stringify({ w: 816, h: 1056, mt: 96, mr: 96, mb: 96, ml: 96 }).replace(/"/g, "&quot;");
    const body = `<p>One.</p><p data-rdoc-secbreak="${geom}" data-rdoc-secheaderkey="header@0" data-rdoc-secfooterkey="footer@0">End of one.</p><p>Two.</p>`;
    const bytes = htmlToDoc(body, undefined, undefined, undefined, { header: "<p>Main header</p>", footer: "<p>Main footer</p>", bands: { "header@0": "<p>First header</p>", "footer@0": "<p>First footer</p>" } });
    const parts = docToParts(bytes);
    expect(parts.header).toContain("Main header");
    expect(parts.footer).toContain("Main footer");
    expect(parts.body).toMatch(/data-rdoc-secheaderkey="header@0" data-rdoc-secfooterkey="footer@0">End of one/);
    expect(parts.sectionBands?.["header@0"]?.html).toContain("First header");
    expect(parts.sectionBands?.["footer@0"]?.html).toContain("First footer");
  });
  it("writes a single header once when the sections share it", () => {
    const geom = JSON.stringify({ w: 816, h: 1056, mt: 96, mr: 96, mb: 96, ml: 96 }).replace(/"/g, "&quot;");
    const parts = docToParts(htmlToDoc(`<p data-rdoc-secbreak="${geom}">a</p><p>b</p>`, undefined, undefined, undefined, { header: "<p>Same</p>" }));
    expect(parts.header).toContain("Same");
    expect(parts.sectionBands).toBeUndefined();
  });
});

describe(".doc comment dates", () => {
  it("writes and reads each comment's date", () => {
    const body = '<p>Text<span class="docx-comment-ref" data-comment-id="c1">x</span></p>';
    const parts = docToParts(htmlToDoc(body, undefined, undefined, [{ id: "c1", author: "Ann", text: "Note", date: "2024-03-05T14:30:00Z" }]));
    expect(parts.comments?.[0]?.date).toBe("2024-03-05T14:30:00Z");
  });
});

describe(".doc note number formats", () => {
  it("reads the Dop's endnote format and keeps it on save", async () => {
    const { readCfb, writeCfb } = await import("./cfb");
    const { parseFib, FC } = await import("./fib");
    const src = htmlToDoc('<p>See<sup class="docx-fnref" data-fn-id="e1" data-fn-kind="endnote"></sup></p>', undefined, [{ id: "e1", kind: "endnote", html: "<p>Note</p>" }]);
    const cfb = readCfb(src);
    const wd = cfb.get("WordDocument")!, fib = parseFib(wd), table = cfb.get(fib.tableStream)!.slice();
    const { fc } = fib.fc(FC.dop);
    table[fc + 0x36] = (table[fc + 0x36]! & 0x3f) | (2 << 6); // nfcEdnRef: lower roman
    table[fc + 0x37] &= ~0x03;
    const doc = writeCfb([...cfb].map(([name, data]) => ({ name, data: name === fib.tableStream ? table : data })));
    const parts = docToParts(doc);
    expect(parts.noteFormats).toEqual({ footnote: "decimal", endnote: "lowerRoman" });
    expect(docToParts(htmlToDoc(parts.body, undefined, parts.notes, undefined, undefined, { source: doc })).noteFormats?.endnote).toBe("lowerRoman");
  });
});
