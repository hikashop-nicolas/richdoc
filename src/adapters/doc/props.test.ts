import { describe, expect, it } from "vitest";
import { docToHtml } from "./read";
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
