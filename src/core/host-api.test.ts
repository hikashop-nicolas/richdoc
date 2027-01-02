import { beforeAll, describe, expect, it, vi } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createEditor, inspectDocument, sniffFormat, fodtToOdt, odtToFodt } from "../index";
import { writeCfb } from "../adapters/doc/cfb";
import { docSaveLosses } from "../adapters/doc";
import { createDocxEditor, docxToParts } from "../adapters/docx";

// The host-facing API: what a file is, why it cannot open, read-only, Back, text, save losses.

vi.setConfig({ testTimeout: 30000 }); // the first mount loads the whole engine

beforeAll(() => {
  const g = globalThis as unknown as Record<string, unknown>;
  if (!g.ResizeObserver) g.ResizeObserver = class { observe() {} unobserve() {} disconnect() {} };
  if (!g.CSS) g.CSS = { escape: (v: string) => String(v).replace(/["\\]/g, "\\$&") };
  const zeroRect = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zeroRect;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const docx = (body: string, extra: Record<string, Uint8Array> = {}): Uint8Array => zipSync({
  "[Content_Types].xml": strToU8(`<Types><Override ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`),
  ...extra,
});
const para = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
const latin1 = (s: string): Uint8Array => Uint8Array.from(s, (c) => c.charCodeAt(0));
const mountAt = (): HTMLElement => document.body.appendChild(document.createElement("div"));
// A minimal Word 97 WordDocument stream: magic, then fEncrypted in byte 11 when asked.
const wordDoc = (encrypted: boolean): Uint8Array => {
  const wd = new Uint8Array(1024);
  wd[0] = 0xec; wd[1] = 0xa5; wd[2] = 0xc1;
  if (encrypted) wd[11] = 1;
  return wd;
};

const FODT = `<?xml version="1.0" encoding="UTF-8"?>
<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
 <office:meta/>
 <office:styles><style:style style:name="Standard" style:family="paragraph"/></office:styles>
 <office:automatic-styles>
  <style:style style:name="P1" style:family="paragraph"><style:text-properties fo:font-weight="bold"/></style:style>
  <style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm"/></style:page-layout>
 </office:automatic-styles>
 <office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1"/></office:master-styles>
 <office:body><office:text>
  <text:p text:style-name="P1">Flat heading</text:p>
  <text:p>Body text <draw:frame draw:name="i1" svg:width="1cm" svg:height="1cm"><draw:image><office:binary-data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==</office:binary-data></draw:image></draw:frame></text:p>
 </office:text></office:body>
</office:document>`;

describe("inspectDocument", () => {
  it("tells the three formats apart, flat ODF included", () => {
    expect(inspectDocument(docx(para("x")))).toEqual({ format: "docx" });
    expect(inspectDocument(writeCfb([{ name: "WordDocument", data: wordDoc(false) }]))).toEqual({ format: "doc" });
    expect(inspectDocument(strToU8(FODT))).toEqual({ format: "odt", flat: true });
    expect(sniffFormat(strToU8(FODT))).toBe("odt");
  });

  it("says when a file is password-protected", () => {
    const ooxml = writeCfb([{ name: "EncryptionInfo", data: new Uint8Array(64) }, { name: "EncryptedPackage", data: new Uint8Array(64) }]);
    expect(inspectDocument(ooxml).problem).toEqual({ kind: "encrypted" });
    expect(inspectDocument(writeCfb([{ name: "WordDocument", data: wordDoc(true) }])).problem).toEqual({ kind: "encrypted" });
    const odt = zipSync({ mimetype: strToU8("application/vnd.oasis.opendocument.text"), "META-INF/manifest.xml": strToU8('<manifest:manifest><manifest:file-entry manifest:full-path="content.xml"><manifest:encryption-data/></manifest:file-entry></manifest:manifest>'), "content.xml": new Uint8Array(10) });
    expect(inspectDocument(odt)).toEqual({ format: "odt", problem: { kind: "encrypted" } });
  });

  it("names other formats carried under a document name", () => {
    expect(inspectDocument(strToU8('<?xml version="1.0"?><?mso-application progid="Word.Document"?><w:wordDocument/>')).problem).toEqual({ kind: "unsupported", format: "Word 2003 XML (WordprocessingML)" });
    expect(inspectDocument(latin1("\xffWPC\x10\x00")).problem?.format).toBe("WordPerfect");
    expect(inspectDocument(strToU8("{\\rtf1 hello}")).problem?.format).toBe("RTF");
    expect(inspectDocument(zipSync({ mimetype: strToU8("application/vnd.oasis.opendocument.spreadsheet") })).problem?.format).toBe("OpenDocument spreadsheet");
  });
});

describe("read failures", () => {
  it("shows the password message for an encrypted .docx", () => {
    const host = mountAt();
    const ed = createEditor(host, writeCfb([{ name: "EncryptionInfo", data: new Uint8Array(64) }, { name: "EncryptedPackage", data: new Uint8Array(64) }]));
    expect(ed.readProblem()).toEqual({ kind: "encrypted" });
    expect(host.querySelector(".docxedit-read-error")?.textContent).toMatch(/password-protected/);
    ed.destroy();
  });

  it("names WordPerfect in the banner", () => {
    const host = mountAt();
    const ed = createEditor(host, latin1("\xffWPC\x10\x00\x00\x00"));
    expect(host.querySelector(".docxedit-read-error")?.textContent).toMatch(/WordPerfect/);
    expect(ed.isReadOnly()).toBe(true);
    ed.destroy();
  });
});

describe("editor host API", () => {
  it("goes read-only and back", () => {
    const host = mountAt();
    const ed = createDocxEditor(host, docx(para("One") + para("Two")), { paginated: false });
    const body = host.querySelector(".docxedit-doc") as HTMLElement;
    body.setAttribute("contenteditable", "true"); // jsdom does not reflect the contentEditable property
    ed.setReadOnly(true);
    expect(ed.isReadOnly()).toBe(true);
    expect(body.getAttribute("contenteditable")).toBe("false");
    const ev = new InputEvent("beforeinput", { bubbles: true, cancelable: true, inputType: "insertText", data: "x" });
    body.firstElementChild!.dispatchEvent(ev);
    expect(ev.defaultPrevented).toBe(true);
    expect(host.querySelector(".docxedit-wrap")!.classList.contains("docxedit-readonly")).toBe(true);
    ed.setReadOnly(false);
    expect(body.getAttribute("contenteditable")).toBe("true");
    ed.destroy();
  });

  it("opens read-only from the option", () => {
    const host = mountAt();
    const ed = createDocxEditor(host, docx(para("One")), { paginated: false, readOnly: true });
    expect(ed.isReadOnly()).toBe(true);
    expect(host.querySelector(".docxedit-wrap")!.classList.contains("docxedit-readonly")).toBe(true);
    ed.destroy();
  });

  it("closes the topmost popover, then reports nothing left", () => {
    const host = mountAt();
    const ed = createDocxEditor(host, docx(para("One")), { paginated: false });
    expect(ed.closeTopmost()).toBe(false);
    // The first toolbar button that opens a popover in this environment.
    const open = () => [...host.querySelectorAll<HTMLElement>(".rdoc-pop, .docxedit-menu, [role='dialog']")].find((p) => !p.hidden && !p.closest("[hidden]"));
    let pop: HTMLElement | undefined;
    for (const btn of host.querySelectorAll<HTMLButtonElement>('.docxedit-toolbar [aria-haspopup="dialog"]')) {
      btn.dispatchEvent(new MouseEvent("click", { bubbles: true }));
      if ((pop = open())) break;
    }
    expect(pop).toBeTruthy();
    expect(ed.closeTopmost()).toBe(true);
    expect(pop!.hidden || !!pop!.closest("[hidden]") || !pop!.isConnected).toBe(true);
    ed.destroy();
  });

  it("gives the text, one paragraph per line", () => {
    const host = mountAt();
    const ed = createDocxEditor(host, docx(para("One") + para("Two")), { paginated: false });
    expect(ed.getText()).toBe("One\nTwo");
    ed.destroy();
  });
});

describe("save losses", () => {
  it("lists the macros and unknown storages a .doc save drops", () => {
    const doc = writeCfb([{ name: "WordDocument", data: wordDoc(false) }, { name: "1Table", data: new Uint8Array(8) }], [
      { name: "Macros", children: [{ name: "PROJECT", data: new Uint8Array(4) }] },
      { name: "MsoDataStore", children: [] },
      { name: "Custom", children: [] },
    ]);
    expect(docSaveLosses(doc).map((l) => l.code)).toEqual(["macros", "customData", "storage"]);
    expect(docSaveLosses(writeCfb([{ name: "WordDocument", data: wordDoc(false) }]))).toEqual([]);
  });

  it("warns that a signed .docx loses its signature, in words", () => {
    const host = mountAt();
    const ed = createDocxEditor(host, docx(para("One"), { "_xmlsignatures/sig1.xml": strToU8("<Signature/>") }), { paginated: false });
    const losses = ed.saveLosses();
    expect(losses.map((l) => l.code)).toEqual(["signature"]);
    expect(losses[0]!.message).toMatch(/signature/i);
    ed.destroy();
    const plain = createDocxEditor(mountAt(), docx(para("One")), { paginated: false });
    expect(plain.saveLosses()).toEqual([]);
    plain.destroy();
  });
});

describe("flat OpenDocument (.fodt)", () => {
  it("splits into .odt parts with the picture as a file, and joins back", () => {
    const files = unzipSync(fodtToOdt(strToU8(FODT)));
    expect(strFromU8(files["mimetype"]!)).toBe("application/vnd.oasis.opendocument.text");
    const pic = Object.keys(files).find((n) => n.startsWith("Pictures/"));
    expect(pic).toMatch(/\.png$/);
    expect(strFromU8(files["content.xml"]!)).toContain(`xlink:href="${pic}"`);
    expect(strFromU8(files["styles.xml"]!)).toContain("pm1");
    const flat = strFromU8(odtToFodt(files));
    expect(flat).toContain("<office:binary-data>iVBOR");
    expect(flat).toContain("Flat heading");
    expect(flat).toContain('office:mimetype="application/vnd.oasis.opendocument.text"');
  });

  it("renames styles.xml automatic styles that clash with content.xml's", () => {
    const files = unzipSync(fodtToOdt(strToU8(FODT)));
    const flat = strFromU8(odtToFodt(files));
    // P1 is in both halves after the split; joined, it is defined once under each name.
    expect((flat.match(/style:name="P1"/g) ?? []).length).toBe(1);
    expect(flat).toContain('style:name="MP1"');
  });

  it("opens in the editor and saves back flat", async () => {
    const host = mountAt();
    const ed = createEditor(host, strToU8(FODT), { paginated: false });
    expect(ed.readProblem()).toBeNull();
    expect(ed.getText()).toContain("Flat heading");
    const body = host.querySelector(".docxedit-doc") as HTMLElement;
    body.firstElementChild!.textContent = "Edited heading";
    body.dispatchEvent(new Event("input", { bubbles: true }));
    const out = strFromU8(await ed.getBytes());
    expect(out.startsWith("<?xml")).toBe(true);
    expect(out).toContain("Edited heading");
    expect(out).toContain("<office:binary-data>");
    ed.destroy();
    const again = createEditor(mountAt(), strToU8(out), { paginated: false });
    expect(again.getText()).toContain("Edited heading");
    again.destroy();
  });
});

describe("deeply nested tables", () => {
  it("keeps tables past the depth limit as preserved blocks, quickly", () => {
    let inner = para("deep");
    for (let i = 0; i < 300; i++) inner = `<w:tbl><w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl><w:p/>`;
    const t0 = Date.now();
    const parts = docxToParts(docx(inner));
    expect(Date.now() - t0).toBeLessThan(20000);
    expect(parts.body).toContain("docx-pass-block");
    expect(parts.body).toContain("deep");
  }, 60000);
});

describe("printClone", () => {
  it("hands over full-size pages with their page rule, whatever the zoom", () => {
    const box = mountAt();
    const ed = createEditor(box, docx(para("hello")));
    const live = box.querySelector<HTMLElement>(".docxedit-page")!;
    live.style.transform = "scale(0.5)";
    const clone = ed.printClone();
    expect(clone.style.transform).toBe("");
    expect(clone.querySelector("[contenteditable]")).toBeNull();
    expect(clone.querySelector("style")?.textContent).toMatch(/^@page\{/);
    expect(live.querySelector("style")).toBeNull();
    expect(clone.classList.contains("is-printing")).toBe(true); // the marks for editing stay off paper
    expect(live.classList.contains("is-printing")).toBe(false);
    ed.destroy();
  });
});
