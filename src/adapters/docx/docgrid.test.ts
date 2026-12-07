import { describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { docxToParts } from "./index";

const docx = (grid: string) => zipSync({
  "[Content_Types].xml": strToU8("<Types/>"),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>本文</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/>${grid}</w:sectPr></w:body></w:document>`),
});

describe("docx line grid", () => {
  it("reads the line pitch of a lines grid", () => {
    expect(docxToParts(docx('<w:docGrid w:type="lines" w:linePitch="360"/>')).page?.linePitchPx).toBe(24);
    expect(docxToParts(docx('<w:docGrid w:type="linesAndChars" w:linePitch="292" w:charSpace="-3426"/>')).page?.linePitchPx).toBeCloseTo(19.47, 1);
  });
  it("ignores a grid without line snapping", () => {
    expect(docxToParts(docx('<w:docGrid w:linePitch="360"/>')).page?.linePitchPx).toBeUndefined();
  });
});
