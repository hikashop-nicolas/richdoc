import { describe, expect, it } from "vitest";
import { readCfb, writeCfb } from "./cfb";
import { FC, parseFib } from "./fib";
import { parseDocLists } from "./lists";
import { docHeadingStyles, docToHtml, docToParts } from "./read";
import { htmlToDoc } from "./write";
import { isWordBinary } from "./index";
import { word2Doc } from "./word2.fixture";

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
  paras?: { len: number; papx: number[]; istd?: number }[]; // several paragraph runs instead of one
  ccps?: Record<number, number>; // more FIB counts by offset (0x44 ccpAtn, 0x48 ccpEdn, 0x4c ccpTxbx)
  extra?: [number, number[]][]; // more tables by their Word 97 FIB index
  raw?: [number, number[]][]; // bytes at fixed offsets
  sepx?: number[]; // more Word 6 section sprms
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
    wd[pap + (runs.length + 1) * 4 + k * 7] = top / 2; wd[pap + top] = cw; wd[pap + top + 1] = r.istd ?? 0; wd.set(r.papx, pap + top + 3);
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
  const sepx = [164, 0x82, 0x2e, 165, 0xc6, 0x41, 153, o.grpfIhdt ?? 0, ...(o.sepx ?? [])]; // A4: 11906 x 16838 twips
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

  it("numbers headings from their style's outline level and the section's OLST", () => {
    // Normal, then "heading 1" whose UPX says sprmPNLvlAnm 1; the section's level 1 is "1."
    const std = (sti: number, base: number, name: string, papx: number[]) => {
      const head = [sti, 0, 1 | (base << 4) & 0xff, base >> 4, 2, 0, 0, 0, 0, 0, name.length, ...ascii(name), 0];
      if (head.length & 1) head.push(0);
      const body = [...head, papx.length, 0, ...papx, ...(papx.length & 1 ? [0] : []), 0, 0];
      return [body.length & 0xff, body.length >> 8, ...body];
    };
    const stsh = [4, 0, 2, 0, 10, 0, ...std(0, 0xfff, "Normal", [0, 0]), ...std(1, 0, "heading 1", [1, 0, 13, 1])];
    const olst = new Array(212).fill(0);
    olst[2] = 1; olst[10] = 1; olst[148] = 0x2e; // level 1: arabic, then "."
    const text = "Intro\rBody\rNext\rOff\r";
    const doc = ww6Doc({
      text: ascii(text), ccpText: text.length, sepx: [133, 212, ...olst], extra: [[FC.stshf, stsh]],
      paras: [{ len: 6, papx: [], istd: 1 }, { len: 5, papx: [] }, { len: 5, papx: [], istd: 1 }, { len: 4, papx: [13, 0], istd: 1 }],
    });
    const d = new DOMParser().parseFromString(docToParts(doc).body, "text/html");
    const labels = Array.from(d.body.querySelectorAll("li, p, h1"), (e) => `${(e as HTMLElement).style.listStyleType.replace(/['"]/g, "")}${e.textContent}`);
    expect(labels).toEqual(["1. Intro", "Body", "2. Next", "Off"]);
    // Saved as Word 97, the headings keep their numbers.
    const back = new DOMParser().parseFromString(docToHtml(htmlToDoc(docToParts(doc).body, undefined, undefined, undefined, undefined, { source: doc })), "text/html");
    expect(Array.from(back.body.querySelectorAll("li, p, h1"), (e) => `${(e as HTMLElement).style.listStyleType.replace(/['"]/g, "")}${e.textContent}`)).toEqual(labels);
  });

  it("reads the note number format from the Dop", () => {
    const main = "See\x02\r", edn = "\x02An endnote\r\r";
    const dop = new Array(84).fill(0);
    dop[0x36] = 0x80; dop[0x37] = 0; // nfcEdnRef 2: lower roman
    const parts = docToParts(ww6Doc({
      text: ascii(main + edn), ccpText: main.length, ccps: { 0x48: edn.length },
      extra: [[FC.plcfendRef, [...u32le(3), ...u32le(5), 1, 0]], [FC.plcfendTxt, [...u32le(0), ...u32le(13), ...u32le(14)]], [FC.dop, dop]],
    }));
    expect(parts.noteFormats).toEqual({ footnote: "decimal", endnote: "lowerRoman" });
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

  it("shows a header's drawings in the header", () => {
    const body = "Body\r", head = "Head\r\r", box = "Boxed text\r\r";
    const parts = docToParts(ww6Doc({
      text: ascii(body + head + box), ccpText: body.length, ccpHdd: head.length, ccps: { 0x50: box.length }, hdd: [0, 5], grpfIhdt: 0x02,
      extra: [[39, [...u32le(0), ...u32le(6), ...u32le(3000), 1, 0]], [58, [...u32le(0), ...u32le(11), ...u32le(12)]]],
      raw: [[3000, DO]],
    }));
    const h = new DOMParser().parseFromString(parts.header ?? "", "text/html");
    expect(Array.from(h.querySelectorAll(".docx-shape"), (s) => s.getAttribute("data-shape-prst"))).toEqual([null, "line", "ellipse"]);
    expect(h.querySelector(".docx-shape")!.textContent).toBe("Boxed text");
    expect(h.body.textContent).toContain("Head");
    expect(parts.body).not.toContain("Boxed text");
  });

  it("saves them as Word 97 drawings", () => {
    const back = new DOMParser().parseFromString(docToHtml(htmlToDoc(docToParts(doc()).body)), "text/html");
    const shapes = Array.from(back.querySelectorAll(".docx-shape"));
    expect(shapes).toHaveLength(3);
    expect(back.body.textContent).toContain("Boxed text");
  });
});

describe("Word 1.x / 2.0 files", () => {
  const u16 = (v: number) => [v & 0xff, (v >> 8) & 0xff];
  const NORMAL = { stc: 0, chp: [0, 0, 0x46, 0, 0, 0, 20, 0, 0, 0, 0, 0, 9, 4], pap: [0, 0, 0, 0, 0, 0, 0] };
  const paras = (html: string) => Array.from(new DOMParser().parseFromString(html, "text/html").body.children) as HTMLElement[];

  it("opens one as text, a paragraph per CR LF", () => {
    const b = word2Doc({ text: "Line one\r\nLine two\r\n", ccpText: 20 });
    expect(isWordBinary(b)).toBe(true);
    expect(paras(docToHtml(b)).map((p) => p.textContent)).toEqual(["Line one", "Line two"]);
  });

  it("reads character formatting from each run's CHP", () => {
    // bold italic 12pt; red double underline (ico 6, kul 3); caps; strike; Arial
    const t = "Big red CAPS gone face\r\n";
    const parts = docToParts(word2Doc({ text: t, ccpText: t.length, styles: [NORMAL], chps: [
      { len: 3, chp: [3, 0, 6, 0, 0, 0, 24, 0] }, { len: 1, chp: [] }, { len: 3, chp: [0, 0, 0x0f, 0, 0, 0, 20, 0, 0, 0x66] }, { len: 1, chp: [] },
      { len: 4, chp: [0x40, 0] }, { len: 1, chp: [] }, { len: 4, chp: [0, 4] }, { len: 1, chp: [] }, { len: 4, chp: [0, 0, 2, 0, 2, 0, 20, 0] },
    ] }));
    const spans = Array.from(new DOMParser().parseFromString(parts.body, "text/html").querySelectorAll("span"));
    const at = (s: string) => spans.find((x) => x.textContent === s)!.getAttribute("style")!;
    expect(at("Big")).toMatch(/font-weight:bold;font-style:italic;font-size:12pt/);
    expect(at("red")).toMatch(/color:#ff0000/);
    expect(at("red")).toMatch(/underline/);
    expect(at("CAPS")).toMatch(/text-transform:uppercase/);
    expect(at("gone")).toMatch(/line-through/);
    expect(at("face")).toMatch(/Arial/);
    expect(parts.body).not.toMatch(/Times New Roman|font-size:10pt/); // what only repeats Normal
  });

  it("reads paragraph sprms, numbered as in Word 6", () => {
    // jc centre, dxaLeft 720, dyaBefore 240, keep together; a tab stop
    const t = "Centred\r\nTabbed\r\n";
    const parts = docToParts(word2Doc({ text: t, ccpText: t.length, paps: [
      { len: 9, grpprl: [5, 1, 17, ...u16(720), 21, ...u16(240), 7, 1] }, { len: 8, grpprl: [15, 5, 0, 1, ...u16(1440), 0] },
    ] }));
    const [a, b] = paras(parts.body);
    expect(a!.style.textAlign).toBe("center");
    expect(a!.style.marginLeft).toBe("48px");
    expect(a!.style.marginTop).toBe("16px");
    expect(a!.hasAttribute("data-rdoc-keeplines")).toBe(true);
    expect(b!.getAttribute("data-rdoc-tabstops")).toContain('"pos":96');
  });

  it("reads the page from section sprms 25 below Word 6's", () => {
    const parts = docToParts(word2Doc({ text: "x\r\n", ccpText: 3, sepx: [139, ...u16(11906), 140, ...u16(16838), 141, ...u16(1440), 142, ...u16(720), 143, ...u16(1440), 144, ...u16(1440)] }));
    expect(parts.page).toMatchObject({ widthPx: 794, heightPx: 1123, margin: { left: 96, right: 48 } });
  });

  it("reads styles by stc: built-in headings and named styles", () => {
    const t = "Title\r\nStyled\r\nPlain\r\n";
    const parts = docToParts(word2Doc({ text: t, ccpText: t.length, paps: [{ len: 7, stc: 254 }, { len: 8, stc: 30 }],
      styles: [NORMAL, { stc: 254, chp: [1, 0, 0x46, 0, 2, 0, 32, 0], pap: [254] }, { stc: 30, name: "Quote", chp: [2, 0, 0x46, 0, 0, 0, 20, 0], pap: [30, 0, 0, 0, 0, 0, 0, 5, 2] }] }));
    const [h, q, p] = paras(parts.body);
    expect(h!.tagName).toBe("H1");
    expect(q!.getAttribute("data-rdoc-style")).toBe("Quote");
    expect(parts.paragraphStyles?.map((s) => s.name)).toContain("Quote");
    expect(parts.styleCss).toMatch(/Quote.*font-style:italic.*text-align:right/);
    expect(p!.tagName).toBe("P");
  });

  it("reads headers, footers and footnotes", () => {
    const main = "Body\x02 text\r\n", ftn = "\x02 The note\r\n", hdr = "Head text\r\nFoot text\r\n";
    const parts = docToParts(word2Doc({
      text: main + ftn + hdr + "\r\n", ccpText: main.length, ccpFtn: ftn.length, ccpHdd: hdr.length,
      ftnRef: [4, main.length + 1], ftnTxt: [0, ftn.length, ftn.length + 2], chps: [{ len: 4, chp: [] }, { len: 1, chp: [0, 2] }],
      hdd: [0, 11, 21, 23], sepx: [128, 0x0a, 139, ...u16(12240), 140, ...u16(15840)],
    }));
    expect(parts.header).toContain("Head text");
    expect(parts.footer).toContain("Foot text");
    expect(parts.notes?.map((n) => n.html.replace(/<[^>]+>/g, "").trim())).toEqual(["The note"]);
    expect(parts.body).not.toContain("Head text");
  });

  it("reads a Word 1.x file the same way", () => {
    const t = "Old bold\r\n";
    const parts = docToParts(word2Doc({ ident: 0xa59b, nFib: 33, text: t, ccpText: t.length, chps: [{ len: 4, chp: [] }, { len: 4, chp: [1, 0] }] }));
    expect(parts.body).toMatch(/<span style="font-weight:bold">bold<\/span>/);
  });

  it("saves as Word 97 with its formatting, styles and notes", () => {
    const main = "Bold\x02\r\nTitle\r\n", ftn = "\x02 Note\r\n";
    const src = word2Doc({ text: main + ftn + "\r\n", ccpText: main.length, ccpFtn: ftn.length, ftnRef: [4, main.length + 1], ftnTxt: [0, ftn.length, ftn.length + 2],
      chps: [{ len: 4, chp: [1, 0] }, { len: 1, chp: [0, 2] }], paps: [{ len: 7 }, { len: 7, stc: 254 }], styles: [NORMAL, { stc: 254, chp: [1, 0, 0x46, 0, 0, 0, 32, 0], pap: [254] }] });
    const parts = docToParts(src);
    const back = docToParts(htmlToDoc(parts.body, parts.page, parts.notes, [], undefined, { source: src }));
    expect(back.body).toMatch(/<span style="font-weight:bold">Bold<\/span>/);
    expect(back.body).toMatch(/<h1[^>]*>Title<\/h1>/);
    expect(back.notes?.map((n) => n.html.replace(/<[^>]+>/g, "").trim())).toEqual(["Note"]);
  });
});

// A saved file's table stream and FIB.
const saved97 = (doc: Uint8Array) => {
  const cfb = readCfb(doc);
  const fib = parseFib(cfb.get("WordDocument")!);
  return { fib, table: cfb.get(fib.tableStream)! };
};
// The Normal style's sprmCHps (the first in the style sheet: Normal is its first style).
const normalHps = (doc: Uint8Array): number => {
  const { fib, table } = saved97(doc);
  const { fc, lcb } = fib.fc(FC.stshf);
  for (let i = fc; i + 3 < fc + lcb; i++) if (table[i] === 0x43 && table[i + 1] === 0x4a) return table[i + 2]! | (table[i + 3]! << 8);
  return 0;
};

describe("older files saved for Word", () => {
  it("keeps a Word 2 file's Normal and heading sizes", () => {
    const main = "Text\r\nTitle\r\n";
    const src = word2Doc({ text: main, ccpText: main.length, paps: [{ len: 6 }, { len: 7, stc: 254 }],
      styles: [{ stc: 0, chp: [0, 0, 0x46, 0, 0, 0, 20, 0], pap: [0, 0, 0, 0, 0, 0, 0] }, { stc: 254, chp: [1, 0, 0x46, 0, 0, 0, 32, 0], pap: [254] }] });
    const parts = docToParts(src);
    const out = htmlToDoc(parts.body, parts.page, parts.notes, [], undefined, { source: src });
    expect(normalHps(out)).toBe(20);
    expect(docHeadingStyles(out).get(1)?.sizeHalf).toBe(32);
    expect(normalHps(htmlToDoc(parts.body))).toBe(24); // a new file keeps 12 pt
  });

  it("gives a Word 6 heading that names no size Normal's 10 pt", () => {
    const std = (sti: number, base: number, name: string) => {
      const head = [sti, 0, 1 | (base << 4) & 0xff, base >> 4, 2, 0, 0, 0, 0, 0, name.length, ...ascii(name), 0];
      if (head.length & 1) head.push(0);
      const body = [...head, 2, 0, sti, 0, 0, 0];
      return [body.length & 0xff, body.length >> 8, ...body];
    };
    const stsh = [4, 0, 2, 0, 10, 0, ...std(0, 0xfff, "Normal"), ...std(1, 0, "heading 1")];
    const text = "Head\rBody\r";
    const src = ww6Doc({ text: ascii(text), ccpText: text.length, extra: [[FC.stshf, stsh]], paras: [{ len: 5, papx: [], istd: 1 }, { len: 5, papx: [] }] });
    const out = htmlToDoc(docToParts(src).body, undefined, undefined, undefined, undefined, { source: src });
    expect(normalHps(out)).toBe(20);
    expect(docHeadingStyles(out).get(1)?.sizeHalf).toBe(20);
  });

  it("writes Word's default tab stop and note numbers for a Dop that has none", () => {
    const text = "Tab\there\r";
    const src = ww6Doc({ text: ascii(text), ccpText: text.length, extra: [[FC.dop, new Array(84).fill(0)]] });
    const { fib, table } = saved97(htmlToDoc(docToParts(src).body, undefined, undefined, undefined, undefined, { source: src }));
    const dop = table.subarray(fib.fc(FC.dop).fc);
    expect(dop[10]! | (dop[11]! << 8)).toBe(720); // dxaTab
    expect((dop[2]! | (dop[3]! << 8)) >> 2).toBe(1); // nFtn
    expect((dop[52]! | (dop[53]! << 8)) >> 2).toBe(1); // nEdn
  });

  it("gives a heading's number a hanging indent it fits in", () => {
    const html = '<h1 data-doc-ilfo="1" data-doc-ilvl="0">One</h1><p>Text</p><ol><li>Item</li></ol>';
    const { fib, table } = saved97(htmlToDoc(html));
    const lists = parseDocLists(table, fib.fc(FC.plfLst), fib.fc(FC.plfLfo))!;
    // sprmPDxaLeft1 in each list's first level: the hanging indent, negative
    const hang = lists.lists.map((l) => {
      const r = l.levels[0]!.raw;
      for (let i = 28; i + 3 < r.length; i++) if (r[i] === 0x60 && r[i + 1] === 0x84) return 0x10000 - (r[i + 2]! | (r[i + 3]! << 8));
      return 0;
    });
    expect(hang).toContain(720); // 24 pt heading: 1.5 em
    expect(hang.filter((h) => h === 360).length).toBeGreaterThan(0); // the 12 pt item keeps 360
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
