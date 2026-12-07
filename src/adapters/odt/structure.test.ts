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

describe("odt lists", () => {
  const src = odt(
    '<text:list text:style-name="L1" xml:id="list1">' +
      '<text:list-header><text:p text:style-name="P2">Header</text:p></text:list-header>' +
      '<text:list-item><text:p text:style-name="P2">One</text:p><text:p text:style-name="P2">One more</text:p></text:list-item>' +
      '<text:list-item><text:h text:outline-level="2">Heading item</text:h></text:list-item>' +
      '<text:list-item><text:p text:style-name="P2">Two</text:p><text:list><text:list-item><text:p>Sub</text:p></text:list-item></text:list></text:list-item>' +
      "</text:list>",
    '<text:list-style style:name="L1"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/><text:list-level-style-bullet text:level="2" text:bullet-char="•"/></text:list-style>' +
      '<style:style style:name="P2" style:family="paragraph" style:parent-style-name="List_20_Body"/>',
  );

  it("reads headers, multi-paragraph items and headings in items", () => {
    const html = odtToHtml(src);
    expect(html).toMatch(/<li data-odt-pstyle="P2" data-odt-header[^>]*>Header<\/li>/);
    expect(html).toMatch(/<li data-odt-blocks><p[^>]*>One<\/p><p[^>]*>One more<\/p><\/li>/);
    expect(html).toMatch(/<li data-odt-blocks><h2[^>]*>Heading item<\/h2><\/li>/);
  });

  it("saves the list as read after an edit elsewhere in it", () => {
    const xml = save(odtToHtml(src).replace(">Two<", ">Two edited<"), src);
    expect(xml).toContain('<text:list text:style-name="L1" xml:id="list1">');
    expect(xml).toContain('<text:list-header><text:p text:style-name="P2">Header</text:p></text:list-header>');
    expect(xml).toMatch(/<text:list-item><text:p text:style-name="[^"]+">One<\/text:p><text:p text:style-name="[^"]+">One more<\/text:p><\/text:list-item>/);
    expect(xml).toContain('<text:list-item><text:h text:outline-level="2">Heading item</text:h></text:list-item>');
    // The sublist inherits the list style, as read.
    expect(xml).toContain('<text:p text:style-name="P2">Two edited</text:p><text:list><text:list-item><text:p>Sub</text:p>');
  });

  it("uses a new list style once the list kind changes", () => {
    const html = odtToHtml(src).replace(/<ol([^>]*)>/, "<ul$1>").replace(/<\/ol>(?![\s\S]*<\/ol>)/, "</ul>");
    const xml = save(html, src);
    expect(xml).not.toContain('text:style-name="L1"');
    expect(xml).toMatch(/<office:text><text:list text:style-name="OT_L/);
  });

  it("writes an item opening on a sublist without an empty paragraph", () => {
    const xml = save("<ul><li><ul><li>deep</li></ul></li></ul>", src);
    expect(xml).toMatch(/<text:list-item><text:list[^>]*><text:list-item><text:p>deep<\/text:p>/);
  });
});

describe("odt comments", () => {
  const src = odt(
    '<text:p>Text<office:annotation office:name="c1"><dc:creator>Ann</dc:creator><text:list text:style-name="L9"><text:list-item><text:p>point</text:p></text:list-item></text:list><text:p text:style-name="P3">end</text:p></office:annotation> here</text:p>',
  );

  it("keeps a comment's lists while its text is unchanged", () => {
    const html = odtToHtml(src);
    const xml = save(html.replace(" here", " there"), src);
    expect(xml).toContain('<text:list text:style-name="L9"><text:list-item><text:p>point</text:p></text:list-item></text:list><text:p text:style-name="P3">end</text:p>');
  });

  it("writes an edited comment from its new text", () => {
    const html = odtToHtml(src);
    const out = htmlToOdt(html, src, { edited: [{ id: "c1", text: "new words" }] });
    const xml = strFromU8(unzipSync(out)["content.xml"]!);
    expect(xml).not.toContain("L9");
    expect(xml).toContain("<text:p>new words</text:p>");
  });
});

describe("odt sections and indexes", () => {
  const src = odt(
    "<text:p>Before</text:p>" +
      '<text:table-of-content text:name="TOC1"><text:table-of-content-source text:outline-level="10"/><text:index-body><text:index-title text:name="T"><text:p>Contents</text:p></text:index-title><text:p>Intro<text:tab/>1</text:p><text:p>Body<text:tab/>2</text:p></text:index-body></text:table-of-content>' +
      '<text:section text:name="Sect1" text:style-name="Sect1"><text:p>In one</text:p><text:section text:name="Inner"><text:p>In two</text:p></text:section><text:p>Back in one</text:p></text:section>' +
      "<text:p>After</text:p>",
  );

  it("shows an index as read-only paragraphs and a section's blocks as editable", () => {
    const html = odtToHtml(src);
    expect(html).toMatch(/<p[^>]*contenteditable="false"[^>]*data-odt-inidx=""[^>]*>Intro<span class="docx-tab"/);
    expect(html).toMatch(/data-odt-wrap="section" data-odt-wrap-open="[^"]+"[^>]*><\/div><p>In one<\/p>/);
    expect(html).not.toContain("docx-pass-block");
  });

  it("saves the section with its edited blocks and the index as read", () => {
    const xml = save(odtToHtml(src).replace(">In two<", ">In two edited<").replace(">Intro<", ">Changed<"), src);
    expect(xml).toMatch(/<text:p>Before<\/text:p><text:table-of-content text:name="TOC1"[^>]*>.*Intro<text:tab\/>1.*<\/text:table-of-content><text:section text:name="Sect1" text:style-name="Sect1"[^>]*><text:p>In one<\/text:p><text:section text:name="Inner"[^>]*><text:p>In two edited<\/text:p><\/text:section><text:p>Back in one<\/text:p><\/text:section><text:p>After<\/text:p>/);
    expect(xml).not.toContain("Changed");
    expect(xml).not.toContain("richdoc");
  });

  it("keeps the blocks when a section's markers are deleted", () => {
    const html = odtToHtml(src).replace(/<div class="rdoc-odt-wrap"[^>]*data-odt-wrap-open="s\d+"[^>]*><\/div>(?=<p>In one)/, "");
    const xml = save(html, src);
    expect(xml).not.toContain('text:name="Sect1"');
    expect(xml).toMatch(/<text:p>In one<\/text:p><text:section text:name="Inner"/);
  });
});

describe("odt paragraph indents, spacing and direction", () => {
  const auto =
    '<style:style style:name="P1" style:family="paragraph"><style:paragraph-properties fo:text-indent="-0.5cm" fo:margin-left="1cm" fo:margin-right="2cm" fo:line-height="0.6cm"/></style:style>' +
    '<style:style style:name="P2" style:family="paragraph"><style:paragraph-properties style:line-height-at-least="0.8cm" fo:keep-with-next="always"/></style:style>' +
    '<style:style style:name="P3" style:family="paragraph"><style:paragraph-properties fo:text-align="end" style:writing-mode="rl-tb"/></style:style>';
  const src = odt('<text:p text:style-name="P1">Hanging</text:p><text:p text:style-name="P2">AtLeast</text:p><text:p text:style-name="P3">مرحبا</text:p>', auto);

  it("shows first-line and right indents, exact and at-least line height, and direction", () => {
    const html = odtToHtml(src);
    expect(html).toMatch(/<p style="[^"]*text-indent:-19px[^"]*margin-right:76px[^"]*line-height:22\.7px[^"]*"[^>]*>Hanging/);
    expect(html).toMatch(/line-height:max\(1\.15em, 30px\)[^>]*>AtLeast/);
    // End, right to left, is the left edge.
    expect(html).toMatch(/<p style="text-align:left;direction:rtl"[^>]*>مرحبا/);
  });

  it("writes them back after an edit", () => {
    const xml = save(odtToHtml(src).replace(">Hanging<", ">Hanging edited<"), src);
    const st = (n: string) => xml.match(new RegExp(`<style:style style:name="${n}"[^]*?</style:style>`))?.[0] ?? "";
    const p1 = st(xml.match(/text:style-name="([^"]+)">Hanging edited/)![1]!);
    expect(p1).toContain('fo:text-indent="-0.503cm"');
    expect(p1).toContain('fo:margin-right="2.011cm"');
    expect(p1).toContain('fo:line-height="0.601cm"');
    const p2 = st(xml.match(/text:style-name="([^"]+)">AtLeast/)![1]!);
    expect(p2).toContain('style:line-height-at-least="0.8cm"');
    expect(p2).not.toContain("fo:line-height");
    const p3 = st(xml.match(/text:style-name="([^"]+)">مرحبا/)![1]!);
    expect(p3).toContain('fo:text-align="end"');
    expect(p3).toContain('style:writing-mode="rl-tb"');
  });
});

describe("odt picture crop", () => {
  const PNG = "iVBORw0KGgoAAAANSUhEUgAAAGQAAAAyCAIAAAAlV+npAAAAmElEQVR4nO3OUQkAIABEsetfWiv4Nx4IC7Cd7XvkByF+EOIHIX4Q4gchfhDiByF+EOIHIX4Q4gchfhDiByF+EOIHIX4Q4gchfhDiByF+EOIHIX4Q4gchfhDiByF+EOIHIX4Q4gchfhDiByF+EOIHIX4Q4gchfhDiByF+EOIHIX4Q4gchfhDiByF+EOIHIX4Q4gchfhDiByEXv7d1ljdSb+AAAAAASUVORK5CYII=";
  const src = (() => {
    const base = unzipSync(
      odt(
        '<text:p>A<draw:frame draw:style-name="fr1" text:anchor-type="paragraph" svg:width="2cm" svg:height="1cm"><draw:image xlink:href="Pictures/p.png"/></draw:frame></text:p>',
        '<style:style style:name="fr1" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="left" fo:clip="rect(0.13229cm, 0.26458cm, 0cm, 0.52917cm)" draw:luminance="10%"/></style:style>',
      ),
    );
    base["Pictures/p.png"] = Uint8Array.from(atob(PNG), (c) => c.charCodeAt(0));
    return zipSync(base);
  })();

  it("shows only the kept part of a cropped picture", () => {
    const html = odtToHtml(src);
    expect(html).toContain('data-rdoc-crop="20,10,10,0"');
    expect(html).toMatch(/src="data:image\/svg\+xml[^"]*viewBox%3D%2220%2010%2070%2090%22/);
  });

  it("keeps the crop and adjustments when a floating picture is saved", () => {
    const xml = save(odtToHtml(src).replace(">A<", ">A edited<"), src);
    const name = xml.match(/<draw:frame draw:style-name="([^"]+)"/)?.[1] ?? "";
    const st = xml.match(new RegExp(`<style:style style:name="${name}"[^]*?</style:style>`))?.[0] ?? "";
    expect(st).toContain('fo:clip="rect(0.13229cm, 0.26458cm, 0cm, 0.52917cm)"');
    expect(st).toContain('draw:luminance="10%"');
  });
});

describe("odt text effects", () => {
  const auto =
    '<style:style style:name="T1" style:family="text"><style:text-properties fo:letter-spacing="0.1cm" style:text-underline-style="solid" style:text-underline-type="double" fo:text-shadow="1pt 1pt"/></style:style>' +
    '<style:style style:name="P1" style:family="paragraph"><style:text-properties fo:hyphenate="true" fo:language="de" fo:country="DE"/></style:style>';
  const src = odt('<text:p text:style-name="P1">Silbentrennung <text:span text:style-name="T1">gesperrt</text:span></text:p>', auto);

  it("shows letter spacing, double underline, shadow and hyphenation", () => {
    const html = odtToHtml(src);
    expect(html).toMatch(/<p style="[^"]*hyphens:auto[^"]*" lang="de-DE"/);
    expect(html).toMatch(/<span data-odt-rpr="[^"]*" style="letter-spacing:3\.8px;text-shadow:1pt 1pt rgba\(0,0,0,\.35\)"><u style="text-decoration-style:double">gesperrt<\/u><\/span>/);
  });

  it("keeps them on save", () => {
    const xml = save(odtToHtml(src).replace("Silbentrennung", "Trennung"), src);
    const name = xml.match(/<text:span text:style-name="([^"]+)">gesperrt/)?.[1] ?? "";
    const st = xml.match(new RegExp(`<style:style style:name="${name}"[^]*?</style:style>`))?.[0] ?? "";
    expect(st).toContain('fo:letter-spacing="0.1cm"');
    expect(st).toContain('style:text-underline-type="double"');
    expect(st).toContain('fo:text-shadow="1pt 1pt"');
  });
});

describe("odt page breaks", () => {
  const src = odt('<text:p text:style-name="P1">One two</text:p>', '<style:style style:name="P1" style:family="paragraph" style:parent-style-name="Text_20_body"><style:paragraph-properties fo:text-align="center"/></style:style>');
  const pb = '<span class="docx-pagebreak" contenteditable="false" data-docx-pagebreak="manual"></span>';

  it("splits the paragraph where a break was inserted", () => {
    const html = odtToHtml(src).replace("One two", `One <strong>bold${pb}rest</strong> two`);
    const xml = save(html, src);
    expect(xml).toMatch(/<text:p text:style-name="([^"]+)">One <text:span text:style-name="(\w+)">bold<\/text:span><\/text:p><text:p text:style-name="(OT_pb\d+)"><text:span text:style-name="\2">rest<\/text:span> two<\/text:p>/);
    const name = xml.match(/text:style-name="(OT_pb\d+)"/)![1]!;
    const st = xml.match(new RegExp(`<style:style style:name="${name}"[^]*?</style:style>`))![0];
    expect(st).toContain('fo:break-before="page"');
    expect(st).toContain('style:parent-style-name="Text_20_body"');
    expect(st).toContain('fo:text-align="center"');
  });

  it("breaks before a paragraph when the break opens it, and before the next block between blocks", () => {
    const xml = save(`<p>${pb}Top</p>${pb}<p>Next</p>`, src);
    expect(xml).toMatch(/<text:p text:style-name="OT_pb\d+">Top<\/text:p><text:p text:style-name="OT_pb\d+">Next<\/text:p>/);
    expect(xml).not.toContain("richdoc");
  });
});

describe("odt tracked formatting changes", () => {
  const src = odt(
    '<text:tracked-changes><text:changed-region text:id="ct1"><text:format-change><office:change-info><dc:creator>Ann</dc:creator><dc:date>2026-01-02T10:00:00</dc:date></office:change-info></text:format-change></text:changed-region></text:tracked-changes>' +
      '<text:p>Plain <text:change-start text:change-id="ct1"/><text:span text:style-name="T1">bold</text:span><text:change-end text:change-id="ct1"/> after</text:p>',
    '<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>',
  );

  it("reads a format change as a tracked formatting change", () => {
    expect(odtToHtml(src)).toMatch(/<span class="docx-rpr-change" data-old="\{\}" data-rev-author="Ann" data-rev-date="2026-01-02T10:00:00"[^>]*><strong>bold<\/strong><\/span>/);
  });

  it("writes it back as a format-change region", () => {
    const xml = save(odtToHtml(src).replace("Plain", "Plainer"), src);
    expect(xml).toMatch(/<text:changed-region text:id="ct1"><text:format-change><office:change-info><dc:creator>Ann<\/dc:creator><dc:date>2026-01-02T10:00:00<\/dc:date><\/office:change-info><\/text:format-change><\/text:changed-region>/);
    expect(xml).toMatch(/<text:change-start text:change-id="ct1"\/><text:span text:style-name="[^"]+">bold<\/text:span><text:change-end text:change-id="ct1"\/>/);
  });
});

describe("odt ranges across styled spans", () => {
  const src = odt(
    '<text:p>A<office:annotation office:name="c1"><dc:creator>Ann</dc:creator><text:p>note</text:p></office:annotation>b <text:span text:style-name="T1">bold<office:annotation-end office:name="c1"/> more</text:span> end</text:p>',
    '<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>',
  );

  it("opens a comment range once, closing it after the span it ends in", () => {
    const html = odtToHtml(src);
    expect(html.match(/class="docx-comment"/g)?.length).toBe(1);
    const xml = save(html, src);
    expect(xml.match(/<office:annotation /g)?.length).toBe(1);
    expect(xml.match(/<office:annotation-end /g)?.length).toBe(1);
    expect(xml).toMatch(/>bold more<\/text:span><office:annotation-end office:name="c1"\/> end/);
  });
});
