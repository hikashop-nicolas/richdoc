import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { htmlToDocx } from "../adapters/docx/index";
import { htmlToOdt } from "../adapters/odt/index";
import { serializeXml } from "./xml-ns";

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
const HTML = `<p>a <a href="http://x">link</a> <img src="${PNG}" width="10" height="10"></p><table><tr><td>c</td></tr></table><p><b>bold</b> <span style="color:#ff0000">red</span></p>`;

describe("namespace declarations in written parts", () => {
  it("declares a new node's prefix on the root instead of generating one", () => {
    const doc = new DOMParser().parseFromString('<a:r xmlns:a="urn:a"><a:k/></a:r>', "application/xml");
    const k = doc.documentElement.firstElementChild!;
    k.setAttributeNS("urn:b", "b:v", "1");
    k.appendChild(doc.createElementNS("urn:c", "c:x"));
    const out = serializeXml(doc);
    expect(out).toBe('<a:r xmlns:a="urn:a" xmlns:b="urn:b" xmlns:c="urn:c"><a:k b:v="1"><c:x/></a:k></a:r>');
  });

  it("writes docx without ns1-style prefixes when the source root lacks declarations", () => {
    const d = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"), "_rels/.rels": strToU8("<Relationships/>"),
      "word/document.xml": strToU8('<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/><w:sectPr/></w:body></w:document>'),
      "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'),
    });
    const xml = strFromU8(unzipSync(htmlToDocx(HTML, d))["word/document.xml"]!);
    expect(xml).not.toMatch(/\bns\d+:/);
    expect(xml).toMatch(/<w:document [^>]*xmlns:r="http:\/\/schemas.openxmlformats.org\/officeDocument\/2006\/relationships"/);
    expect(xml).toMatch(/r:embed="/);
  });

  it("writes odt without ns1-style prefixes when the source root lacks declarations", () => {
    const o = zipSync({
      mimetype: strToU8("application/vnd.oasis.opendocument.text"),
      "content.xml": strToU8('<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text><text:p>x</text:p></office:text></office:body></office:document-content>'),
      "styles.xml": strToU8("<x/>"),
    });
    const xml = strFromU8(unzipSync(htmlToOdt(HTML, o))["content.xml"]!);
    expect(xml).not.toMatch(/\bns\d+:/);
    expect(xml).toMatch(/<office:document-content [^>]*xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"/);
    expect(xml).toMatch(/xlink:href="http:\/\/x"/);
  });
});
