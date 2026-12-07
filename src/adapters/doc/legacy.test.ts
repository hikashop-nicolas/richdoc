import { describe, expect, it } from "vitest";
import { readCfb, writeCfb } from "./cfb";
import { FC } from "./fib";
import { docToHtml, docToParts } from "./read";
import { htmlToDoc } from "./write";
import { isWordBinary } from "./index";

// Synthetic Word 6 / Word 95 WordDocument streams: FIB, text, one CHPX and one PAPX FKP page,
// a font table, a section and optionally a piece table and a header story.
interface Ww6Opts {
  text: number[]; // the stored text: bytes, or 16-bit units with extChar
  extChar?: boolean;
  lid?: number;
  ccpText: number;
  ccpHdd?: number;
  hdd?: number[]; // header story CPs
  grpfIhdt?: number; // sprmSGprfIhdt of the one section
  chpx?: number[]; // Word 6 sprms of the one character run
  papx?: number[]; // Word 6 sprms of the one paragraph run
  fonts?: { name: string; chs: number }[];
  pieces?: { cp: number; fc: number }[]; // a complex file: piece starts, then the end CP
  paras?: { len: number; papx: number[] }[]; // several paragraph runs instead of one
  ccps?: Record<number, number>; // more FIB counts by offset (0x44 ccpAtn, 0x48 ccpEdn, 0x4c ccpTxbx)
  extra?: [number, number[]][]; // more tables by their Word 97 FIB index
  raw?: [number, number[]][]; // bytes at fixed offsets
}
function ww6Doc(o: Ww6Opts): Uint8Array {
  const wd = new Uint8Array(4096);
  const dv = new DataView(wd.buffer);
  const step = o.extChar ? 2 : 1;
  const fcMin = 0x300, fcMac = fcMin + o.text.length * step;
  dv.setUint16(0, 0xa5dc, true);
  dv.setUint16(2, 101, true); // nFib: Word 6
  dv.setUint16(6, o.lid ?? 0x409, true);
  dv.setUint16(10, (o.extChar ? 0x1000 : 0) | (o.pieces ? 0x4 : 0), true);
  dv.setUint32(0x18, fcMin, true);
  dv.setUint32(0x1c, fcMac, true);
  dv.setInt32(0x34, o.ccpText, true);
  dv.setInt32(0x3c, o.ccpHdd ?? 0, true);
  o.text.forEach((v, k) => (o.extChar ? dv.setUint16(fcMin + k * 2, v, true) : (wd[fcMin + k] = v)));
  // CHPX FKP (page 2) and PAPX FKP (page 3), one run over the whole text each
  const chp = 1024, pap = 1536;
  dv.setUint32(chp, fcMin, true); dv.setUint32(chp + 4, fcMac, true);
  const chpx = o.chpx ?? [];
  wd[chp + 8] = 496 / 2; wd[chp + 496] = chpx.length; wd.set(chpx, chp + 497); wd[chp + 511] = 1;
  const runs = o.paras ?? [{ len: o.text.length, papx: o.papx ?? [] }];
  let fc = fcMin, top = 496;
  runs.forEach((r, k) => {
    dv.setUint32(pap + k * 4, fc, true);
    fc += r.len * step;
    const cw = Math.ceil((2 + r.papx.length) / 2);
    top -= 2 + cw * 2;
    top &= ~1;
    wd[pap + (runs.length + 1) * 4 + k * 7] = top / 2; wd[pap + top] = cw; wd.set(r.papx, pap + top + 3);
  });
  dv.setUint32(pap + runs.length * 4, fc, true); wd[pap + 511] = runs.length;
  dv.setUint16(0x18a, 2, true); dv.setUint16(0x18c, 3, true); // pnChpFirst, pnPapFirst
  dv.setUint16(0x18e, 1, true); dv.setUint16(0x190, 1, true); // cpnBteChp, cpnBtePap
  // Tables from 2048: the two bin tables, the font table, the section table and SEPX.
  let at = 2048;
  for (const [off, v] of Object.entries(o.ccps ?? {})) dv.setInt32(Number(off), v, true);
  const pair = (index: number, bytes: number[]) => {
    const fib = index < 38 ? 0x58 + index * 8 : 0x192 + (index - 38) * 8;
    dv.setUint32(fib, at, true); dv.setUint32(fib + 4, bytes.length, true);
    wd.set(bytes, at); at += bytes.length + (bytes.length & 1);
  };
  const u32 = (v: number) => [v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff, v >>> 24];
  pair(FC.plcfBteChpx, [...u32(fcMin), ...u32(fcMac), 2, 0]);
  pair(FC.plcfBtePapx, [...u32(fcMin), ...u32(fcMac), 3, 0]);
  const ffns = (o.fonts ?? [{ name: "Times New Roman", chs: 0 }]).flatMap((f) => {
    const name = [...f.name].map((c) => c.charCodeAt(0));
    return [5 + name.length, 0, 0x90, 1, f.chs, 0, ...name, 0];
  });
  pair(FC.sttbfffn, [(ffns.length + 2) & 0xff, (ffns.length + 2) >> 8, ...ffns]);
  const sepx = [164, 0x82, 0x2e, 165, 0xc6, 0x41, 153, o.grpfIhdt ?? 0]; // A4: 11906 x 16838 twips
  const fcSepx = 3584;
  wd.set([sepx.length, 0, ...sepx], fcSepx);
  pair(FC.plcfSed, [...u32(0), ...u32(o.ccpText), 0, 0, ...u32(fcSepx), 0, 0, 0, 0, 0, 0]);
  if (o.hdd) pair(FC.plcfHdd, o.hdd.flatMap(u32));
  if (o.pieces) {
    const n = o.pieces.length - 1;
    const plc = [...o.pieces.flatMap((p) => u32(p.cp)), ...o.pieces.slice(0, n).flatMap((p) => [0, 0, ...u32(p.fc), 0, 0])];
    pair(FC.clx, [2, ...u32(plc.length), ...plc]);
  }
  for (const [index, bytes] of o.extra ?? []) pair(index, bytes);
  for (const [off, bytes] of o.raw ?? []) wd.set(bytes, off);
  return writeCfb([{ name: "WordDocument", data: wd }]);
}

const ascii = (s: string) => [...s].map((c) => c.charCodeAt(0));

describe("Word 6 / Word 95 files", () => {
  it("reads the text, character and paragraph formatting and the page", () => {
    // sprmCFBold (85) and sprmCHps (99) 28 half-points; sprmPJc (5) centred
    const parts = docToParts(ww6Doc({ text: ascii("Hello Word 6\r"), ccpText: 13, chpx: [85, 1, 99, 28, 0], papx: [5, 1] }));
    expect(parts.body).toContain("Hello Word 6");
    expect(parts.body).toMatch(/font-weight:bold;font-size:14pt/);
    expect(parts.body).toContain("text-align:center");
    expect(parts.page?.widthPx).toBe(794); // A4 from sprmSXaPage
  });

  it("decodes 8-bit text in the code page of the FIB language", () => {
    // lid 0x419 (Russian): 0xCF 0xF0 0xE8 is "При" in Windows-1251
    expect(docToHtml(ww6Doc({ text: [0xcf, 0xf0, 0xe8, 0x0d], lid: 0x419, ccpText: 4 }))).toContain("При");
  });

  it("decodes 8-bit text in the code page its fonts name", () => {
    // a Czech document saved with an English lid: its font is Central European (chs 238)
    const doc = ww6Doc({ text: [0xc8, 0x65, 0x73, 0x6b, 0xe9, 0x0d], ccpText: 6, chpx: [93, 0, 0], fonts: [{ name: "Times New Roman CE", chs: 238 }] });
    expect(docToHtml(doc)).toContain("České");
  });

  it("reads 16-bit text as double-byte codes in the fonts' character set", () => {
    // fExtChar with a Shift-JIS font: 0x8AC7 0x979D is the word for "management"
    const doc = ww6Doc({ text: [0x8ac7, 0x979d, 0x0d], extChar: true, ccpText: 3, fonts: [{ name: "Mincho", chs: 128 }] });
    expect(docToHtml(doc)).toContain("管理");
  });

  it("follows the piece table of a fast-saved file", () => {
    // the stored bytes say "World Hello \r"; the pieces put "Hello " first
    const doc = ww6Doc({ text: ascii("World Hello \r"), ccpText: 12, pieces: [{ cp: 0, fc: 0x306 }, { cp: 6, fc: 0x300 }, { cp: 11, fc: 0x30c }, { cp: 12, fc: 0 }] });
    expect(docToHtml(doc)).toContain("Hello World");
  });

  it("places a header story by the section's sprmSGprfIhdt bits", () => {
    // one story, the odd-page header (bit 1); no note separators before it
    const parts = docToParts(ww6Doc({ text: ascii("Body\rHead\r\r"), ccpText: 5, ccpHdd: 6, hdd: [0, 5], grpfIhdt: 0x02 }));
    expect(parts.header).toContain("Head");
    expect(parts.body).not.toContain("Head");
  });
});

const u32le = (v: number) => [v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff, v >>> 24];
const pascal = (s: string) => [s.length, ...ascii(s)];
// A Word 6 ANLD: nfc, chars before / before + after the number, start, then 32 chars of text.
const anld6 = (nfc: number, before: string, after: string) => {
  const a = new Array(52).fill(0);
  a[0] = nfc; a[1] = before.length; a[2] = before.length + after.length; a[10] = 1;
  ascii(before + after).forEach((c, k) => (a[20 + k] = c));
  return [12, 52, ...a];
};

describe("Word 6 comments, lists and revisions", () => {
  it("reads a comment with its author", () => {
    const main = "Body\x05\r", atn = "\x05Nice work\r\r";
    const atrd = [2, ...ascii("AL"), 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0xff, 0xff, 0xff, 0xff]; // initials, ibst 0, -1 tag
    const parts = docToParts(ww6Doc({
      text: ascii(main + atn), ccpText: main.length, ccps: { 0x44: atn.length },
      extra: [[FC.plcfandRef, [...u32le(4), ...u32le(6), ...atrd]], [FC.plcfandTxt, [...u32le(0), ...u32le(11), ...u32le(12)]], [FC.grpXstAtnOwners, pascal("Alice Lee")]],
    }));
    expect(parts.comments).toHaveLength(1);
    expect(parts.comments![0]).toMatchObject({ author: "Alice Lee", text: "Nice work" });
    expect(parts.body).toContain("docx-comment-ref");
  });

  it("numbers autonumbered paragraphs and restarts a broken run", () => {
    const num = [13, 10, ...anld6(0, "", ".")], bul = [13, 11, ...anld6(23, "\xb7", "")];
    const src = ww6Doc({
      text: ascii("One\rTwo\rPlain\rThree\rDot\r"), ccpText: 24,
      paras: [{ len: 4, papx: num }, { len: 4, papx: num }, { len: 6, papx: [] }, { len: 6, papx: num }, { len: 4, papx: bul }],
    });
    const parts = docToParts(src);
    const doc = new DOMParser().parseFromString(parts.body, "text/html");
    const labels = Array.from(doc.querySelectorAll("li, p"), (e) => `${(e as HTMLElement).style.listStyleType.replace(/['"]/g, "")}${e.textContent}`);
    expect(labels).toEqual(["1. One", "2. Two", "Plain", "1. Three", "\u2022 Dot"]);
    expect(doc.querySelectorAll("ol").length).toBe(2);
    expect(doc.querySelectorAll("ul").length).toBe(1);
    // Saved as Word 97, each run keeps its own numbering.
    const back = new DOMParser().parseFromString(docToHtml(htmlToDoc(parts.body, undefined, undefined, undefined, undefined, { source: src })), "text/html");
    expect(Array.from(back.querySelectorAll("li"), (e) => `${(e as HTMLElement).style.listStyleType.replace(/['"]/g, "")}${e.textContent}`)).toEqual(["1. One", "2. Two", "1. Three", "\u2022 Dot"]);
  });

  it("names the author of a tracked insertion", () => {
    const parts = docToParts(ww6Doc({
      text: ascii("Added\r"), ccpText: 6, chpx: [66, 1, 69, 1, 0],
      extra: [[FC.sttbfRMark, [16, 0, ...pascal("Unknown"), ...pascal("Bob"), 0, 0]]],
    }));
    expect(parts.body).toMatch(/<ins [^>]*data-author="Bob"/);
  });

  it("reads endnotes", () => {
    const main = "See\x02\r", edn = "\x02An endnote\r\r";
    const parts = docToParts(ww6Doc({
      text: ascii(main + edn), ccpText: main.length, ccps: { 0x48: edn.length },
      extra: [[FC.plcfendRef, [...u32le(3), ...u32le(5), 1, 0]], [FC.plcfendTxt, [...u32le(0), ...u32le(13), ...u32le(14)]]],
    }));
    expect(parts.notes?.map((n) => [n.kind, n.html.replace(/<[^>]+>/g, "")])).toEqual([["endnote", "An endnote"]]);
  });
});

describe("Word 6 drawing objects", () => {
  const i16 = (v: number) => [v & 0xff, (v >> 8) & 0xff];
  const head = (dpk: number, cb: number, x: number, y: number, w: number, h: number) => [dpk, 0, ...i16(cb), ...i16(x), ...i16(y), ...i16(w), ...i16(h)];
  const LINE = [0, 0, 0xff, 0, 20, 0, 0, 0]; // blue, 1pt, solid
  const FILL = [0xff, 0xff, 0, 0, 0xff, 0xff, 0, 0, 1, 0]; // yellow, solid
  const SHADOW = [0, 0, 0, 0, 0, 0];
  const prims = [
    ...head(2, 40, 0, 0, 2880, 720), ...LINE, ...FILL, ...SHADOW, 0, 0, 0, 0, // a text box
    ...head(1, 38, 3000, 0, 1500, 600), 0, 0, ...i16(600), ...i16(1500), 0, 0, ...LINE, 0, 0, 0, 0, ...SHADOW, // a line going up
    ...head(5, 36, 0, 900, 1500, 750), ...LINE, ...FILL, ...SHADOW, // an ellipse
  ];
  const DO = [0, 0, ...i16(10 + prims.length), 2, 2, 0, 0x20, 0, 0, ...prims];
  const main = "Anchor\r", box = "Boxed text\r\r";
  const doc = () => ww6Doc({
    text: ascii(main + box), ccpText: main.length, ccps: { 0x4c: box.length },
    extra: [[38, [...u32le(0), ...u32le(7), ...u32le(3000), 1, 0]], [FC.plcftxbxTxt, [...u32le(0), ...u32le(11), ...u32le(12)]]],
    raw: [[3000, DO]],
  });

  it("shows them as shapes the editor edits, a text box with its text", () => {
    const html = docToParts(doc()).body;
    const d = new DOMParser().parseFromString(html, "text/html");
    const shapes = Array.from(d.querySelectorAll(".docx-shape"));
    expect(shapes.map((s) => s.getAttribute("data-shape-prst"))).toEqual([null, "line", "ellipse"]);
    expect(shapes[0]!.textContent).toBe("Boxed text");
    const box = shapes[0]!.querySelector<HTMLElement>(".docx-shape-box")!;
    expect(box.style.width).toBe("192px");
    expect(box.style.backgroundColor).toBe("rgb(255, 255, 0)");
    expect(shapes[1]!.getAttribute("data-shape-flip")).toBe("v");
    expect(shapes[1]!.getAttribute("data-shape-x")).toBe("200");
    expect(shapes[2]!.getAttribute("data-shape-y")).toBe("60");
  });

  it("saves them as Word 97 drawings", () => {
    const back = new DOMParser().parseFromString(docToHtml(htmlToDoc(docToParts(doc()).body)), "text/html");
    const shapes = Array.from(back.querySelectorAll(".docx-shape"));
    expect(shapes).toHaveLength(3);
    expect(back.body.textContent).toContain("Boxed text");
  });
});

describe("Word 1.x / 2.0 files", () => {
  it("opens one as text, a paragraph per CR LF", () => {
    const b = new Uint8Array(0x200);
    const dv = new DataView(b.buffer);
    const text = ascii("Line one\r\nLine two\r\n");
    dv.setUint16(0, 0xa5db, true);
    dv.setUint16(2, 45, true); // nFib: Word 2
    dv.setUint32(0x18, 0x180, true);
    dv.setUint32(0x1c, 0x180 + text.length, true);
    dv.setInt32(0x34, text.length, true);
    b.set(text, 0x180);
    expect(isWordBinary(b)).toBe(true);
    const ps = Array.from(new DOMParser().parseFromString(docToHtml(b), "text/html").querySelectorAll("p"), (p) => p.textContent);
    expect(ps).toEqual(["Line one", "Line two"]);
  });
});

// A small Word 97 file from the writer, with a hook to damage its streams.
function word97(damage: (wd: Uint8Array, table: Uint8Array) => void): Uint8Array {
  const cfb = readCfb(htmlToDoc("<p>Kept <b>text</b></p><p>Second paragraph</p>"));
  const wd = cfb.get("WordDocument")!.slice(), table = cfb.get("1Table")!.slice();
  damage(wd, table);
  return writeCfb([...cfb].map(([name, data]) => ({ name, data: name === "WordDocument" ? wd : name === "1Table" ? table : data })));
}
const fibPair = (wd: Uint8Array, index: number) => {
  const dv = new DataView(wd.buffer, wd.byteOffset);
  const csw = dv.getUint16(32, true), cslw = dv.getUint16(34 + csw * 2, true);
  return 34 + csw * 2 + 2 + cslw * 4 + 2 + index * 8;
};

describe("damaged files", () => {
  it("opens despite table pointers past the end of the table stream", () => {
    const doc = word97((wd) => {
      const dv = new DataView(wd.buffer, wd.byteOffset);
      for (const i of [FC.sttbfffn, FC.stshf, FC.plcfSed]) dv.setUint32(fibPair(wd, i) + 4, 0x53485244, true);
    });
    expect(docToHtml(doc)).toContain("Second paragraph");
  });

  it("opens despite an FKP page with an impossible run count", () => {
    const doc = word97((wd, table) => {
      const dv = new DataView(wd.buffer, wd.byteOffset);
      const { fc, lcb } = { fc: dv.getUint32(fibPair(wd, FC.plcfBteChpx), true), lcb: dv.getUint32(fibPair(wd, FC.plcfBteChpx) + 4, true) };
      const pn = new DataView(table.buffer, table.byteOffset).getUint32(fc + lcb - 4, true);
      wd[pn * 512 + 511] = 255;
    });
    expect(docToHtml(doc)).toContain("Kept text");
  });

  it("opens a compound file whose FAT names sectors past its end", () => {
    const doc = htmlToDoc("<p>Still here</p>");
    const dv = new DataView(doc.buffer, doc.byteOffset);
    const n = dv.getUint32(44, true);
    dv.setUint32(76 + n * 4, 100000, true); // one more FAT sector, far past the end
    dv.setUint32(44, n + 1, true);
    expect(docToHtml(doc)).toContain("Still here");
  });
});

describe("files that cannot be opened", () => {
  it("says a password-protected file is encrypted", () => {
    expect(() => docToHtml(word97((wd) => { wd[11] |= 1; }))).toThrow(/password-protected \(encrypted\)/);
    expect(() => docToHtml(word97((wd) => { wd[11] |= 0x81; }))).toThrow(/XOR-obfuscated/);
  });

  it("names a Word 2003 XML file saved as .doc", () => {
    const xml = new TextEncoder().encode('<?xml version="1.0"?><?mso-application progid="Word.Document"?><w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml"/>');
    expect(() => docToHtml(xml)).toThrow(/Word 2003 XML document/);
  });

  it("says random bytes are no Word document", () => {
    expect(() => docToHtml(new Uint8Array(2048).fill(0x9a))).toThrow(/not a Word \.doc document/);
  });

  it("says a Word 97 FIB without its table stream is damaged", () => {
    const cfb = readCfb(htmlToDoc("<p>x</p>"));
    expect(() => docToHtml(writeCfb([{ name: "WordDocument", data: cfb.get("WordDocument")! }]))).toThrow(/table stream is missing/);
  });
});
