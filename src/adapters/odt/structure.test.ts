// odt structure: heading levels, lists, sections and indexes, read and written back.
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { htmlToOdt, odtToHtml } from "./index";

const HEAD = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" office:version="1.3">`;

export function odt(body: string, auto = "", styles = "<x/>"): Uint8Array {
  const content = `${HEAD}<office:automatic-styles>${auto}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`;
  return zipSync({
    mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
    "content.xml": strToU8(content),
    "styles.xml": strToU8(styles),
    "META-INF/manifest.xml": strToU8("<m/>"),
  });
}
export const save = (html: string, src: Uint8Array): string => strFromU8(unzipSync(htmlToOdt(html, src))["content.xml"]!);

describe("odt heading levels", () => {
  const src = odt(
    '<text:h text:style-name="Heading_20_4" text:outline-level="4">Four</text:h>' +
      '<text:h text:style-name="Heading_20_7" text:outline-level="7">Seven</text:h>' +
      '<text:h text:style-name="P1" text:outline-level="2">Two</text:h>',
    '<style:style style:name="P1" style:family="paragraph" style:parent-style-name="Heading_20_2"><style:paragraph-properties fo:text-align="center"/></style:style>',
  );

  it("reads every outline level, 7-10 as h6 with their level", () => {
    const html = odtToHtml(src);
    expect(html).toMatch(/<h4[^>]*>Four<\/h4>/);
    expect(html).toMatch(/<h6[^>]*data-rdoc-level="7"[^>]*>Seven<\/h6>/);
    expect(html).toMatch(/<h2[^>]*>Two<\/h2>/);
  });

  it("saves the levels and heading styles after an edit", () => {
    const xml = save(odtToHtml(src).replace(">Four<", ">Four edited<"), src);
    expect(xml).toContain('<text:h text:outline-level="4" text:style-name="Heading_20_4">Four edited</text:h>');
    expect(xml).toContain('<text:h text:outline-level="7" text:style-name="Heading_20_7">Seven</text:h>');
    // Direct formatting over the heading style: an automatic style parented to it.
    expect(xml).toMatch(/<text:h text:outline-level="2" text:style-name="(OT_p\d+|P1)">Two<\/text:h>/);
    expect(xml).toMatch(/style:parent-style-name="Heading_20_2"/);
  });

  it("drops the old heading style when the level changes", () => {
    const html = odtToHtml(src).replace(/<h4([^>]*)>Four<\/h4>/, "<h3$1>Four</h3>");
    const xml = save(html, src);
    expect(xml).toContain('<text:h text:outline-level="3">Four</text:h>');
  });
});
