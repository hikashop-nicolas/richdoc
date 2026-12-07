import { describe, expect, it } from "vitest";
import { strToU8 } from "fflate";
import { readAutoHyphenation, readDocDefaults } from "./docx/fonts";
import { readOdtDefaults, textPropsCss } from "./odt/fonts";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

describe("automatic hyphenation", () => {
  it("reads w:autoHyphenation and the docx default language", () => {
    expect(readAutoHyphenation({ "word/settings.xml": strToU8(`<w:settings ${W}><w:autoHyphenation/></w:settings>`) })).toBe(true);
    expect(readAutoHyphenation({ "word/settings.xml": strToU8(`<w:settings ${W}><w:autoHyphenation w:val="0"/></w:settings>`) })).toBe(false);
    expect(readAutoHyphenation({})).toBe(false);
    const styles = `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="de-DE"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`;
    expect(readDocDefaults({ "word/styles.xml": strToU8(styles) }).lang).toBe("de-DE");
    expect(readDocDefaults({ "word/styles.xml": strToU8(styles) }).sizeHalfPt).toBe(20); // no w:sz: 10 pt
  });

  it("reads fo:hyphenate and fo:language from the odt default style", () => {
    const xml = `<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:styles><style:default-style style:family="paragraph"><style:text-properties fo:hyphenate="true" fo:language="fr" fo:country="FR"/></style:default-style></office:styles></office:document-styles>`;
    const d = readOdtDefaults(strToU8(xml), new Map() as never);
    expect(d.hyphenate).toBe(true);
    expect(d.lang).toBe("fr-FR");
    const tp = new DOMParser().parseFromString(xml, "application/xml").getElementsByTagName("style:text-properties")[0]!;
    expect(textPropsCss(tp, new Map() as never)).toContain("hyphens:auto");
  });
});
