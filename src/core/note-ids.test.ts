import { beforeAll, describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createDocxEditor } from "../adapters/docx/index";

// jsdom stubs, as in editor.mount.test.ts.
beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  const zeroRect = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zeroRect;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const notes = (kind: string, text: string) =>
  `<?xml version="1.0"?><w:${kind}s ${W}><w:${kind} w:type="separator" w:id="-1"><w:p/></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p/></w:${kind}>` +
  `<w:${kind} w:id="1"><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:${kind}></w:${kind}s>`;

// Footnote and endnote ids are separate sequences: a document with both usually has a footnote 1
// and an endnote 1. The editor kept one note per id, so a save dropped the footnote body while
// the body still referenced it, a file Word reports as unreadable.
describe("footnote and endnote with the same id", () => {
  it("saves both bodies", async () => {
    const bytes = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "word/document.xml": strToU8(
        `<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>Text</w:t></w:r>` +
          `<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p><w:sectPr/></w:body></w:document>`,
      ),
      "word/_rels/document.xml.rels": strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rId2" Type="${REL}/endnotes" Target="endnotes.xml"/></Relationships>`,
      ),
      "word/footnotes.xml": strToU8(notes("footnote", "Foot body")),
      "word/endnotes.xml": strToU8(notes("endnote", "End body")),
    });
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createDocxEditor(host, bytes);
    const doc = host.querySelector(".docxedit-doc") as HTMLElement;
    doc.querySelector("p")!.append(" edited");
    doc.dispatchEvent(new Event("input", { bubbles: true }));
    const files = unzipSync(await ed.getBytes());
    ed.destroy();
    expect(strFromU8(files["word/document.xml"])).toContain("edited");
    expect(strFromU8(files["word/footnotes.xml"])).toMatch(/<w:footnote [^>]*w:id="1"[^>]*>.*Foot body/);
    expect(strFromU8(files["word/endnotes.xml"])).toMatch(/<w:endnote [^>]*w:id="1"[^>]*>.*End body/);
  });
});
