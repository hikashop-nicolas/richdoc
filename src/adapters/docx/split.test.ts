import { describe, expect, it } from "vitest";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { strToU8, zipSync } from "fflate";
import { docxToParts } from "./read";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const docx = (body: string): Uint8Array =>
  zipSync({
    "[Content_Types].xml": strToU8("<Types/>"),
    "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`),
    "word/_rels/document.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`),
  });
const para = (text: string, num?: string): string =>
  `<w:p>${num ? `<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${num}"/></w:numPr></w:pPr>` : ""}<w:r><w:t>${text}</w:t></w:r></w:p>`;

/** The body rendered whole, and the same body rendered as a first part plus its rest. */
function both(bytes: Uint8Array, firstChars: number): { whole: string; joined: string; split: boolean; sameComments: boolean } {
  const all = docxToParts(bytes, undefined, { split: false });
  const parts = docxToParts(bytes, undefined, { split: { minBlocks: 1, firstChars } });
  const sameComments = JSON.stringify(parts.comments) === JSON.stringify(all.comments);
  return { whole: all.body, joined: parts.body + (parts.bodyRest?.() ?? ""), split: !!parts.bodyRest, sameComments };
}

describe("split docx body", () => {
  it("renders a long body's first blocks, then the same rest a whole render gives", () => {
    const body = Array.from({ length: 600 }, (_, i) => (i % 7 < 3 ? para(`item ${i}`, "1") : para(`paragraph ${i} ${"word ".repeat(60)}`))).join("");
    const bytes = docx(body);
    const parts = docxToParts(bytes);
    expect(parts.bodyRest).toBeTypeOf("function");
    expect(parts.body.length).toBeLessThan(docxToParts(bytes, undefined, { split: false }).body.length / 2);
    for (const cut of [1, 300, 5000]) {
      const r = both(bytes, cut);
      expect(r.split).toBe(true);
      expect(r.joined).toBe(r.whole);
    }
  });

  it("never cuts inside a list", () => {
    const bytes = docx(para("intro") + Array.from({ length: 30 }, (_, i) => para(`item ${i}`, "1")).join("") + para("outro"));
    const parts = docxToParts(bytes, undefined, { split: { minBlocks: 1, firstChars: 10 } });
    const first = parts.body.match(/<li/g)?.length ?? 0;
    expect([0, 30]).toContain(first);
    expect(first + (parts.bodyRest?.().match(/<li/g)?.length ?? 0)).toBe(30);
  });

  it("keeps a short body, or one with sections, whole", () => {
    expect(docxToParts(docx(para("a") + para("b"))).bodyRest).toBeUndefined();
    const sections = Array.from({ length: 150 }, (_, i) => (i === 70 ? `<w:p><w:pPr><w:sectPr/></w:pPr></w:p>` : para(`p ${i}`))).join("");
    expect(docxToParts(docx(sections)).bodyRest).toBeUndefined();
  });

  const dirs = ["../../../test-corpus", "../../../demo/samples"].map((d) => join(__dirname, d)).filter((d) => existsSync(d));
  const files = dirs.flatMap((d) => readdirSync(d).filter((f) => f.endsWith(".docx")).map((f) => join(d, f)));
  it.each(files)("renders %s the same whole and split", (file) => {
    const bytes = new Uint8Array(readFileSync(file));
    for (const cut of [1, 400, 4000]) {
      const r = both(bytes, cut);
      expect(r.joined).toBe(r.whole);
      expect(r.sameComments).toBe(true);
    }
  });
});
