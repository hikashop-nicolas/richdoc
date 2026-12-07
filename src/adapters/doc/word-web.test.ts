import { describe, expect, it } from "vitest";
import { readCfb } from "./cfb";
import { FC, parseFib } from "./fib";
import { docToHtml } from "./read";
import { htmlToDoc } from "./write";

// Structures Word for the web checks before it opens a .doc ([MS-DOC], [MS-ODRAW]): a file
// that breaks one gets its generic error page, though desktop readers accept it.

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAFElEQVR42mP8z8BQz0AEYBxVSF+FAP5FDvcfRYWgAAAAAElFTkSuQmCC";

function open(bytes: Uint8Array) {
  const s = readCfb(bytes);
  const wd = s.get("WordDocument")!;
  const fib = parseFib(wd);
  const tbl = s.get(fib.tableStream)!;
  const at = (i: number) => { const p = fib.fc(i); return tbl.subarray(p.fc, p.fc + p.lcb); };
  return { fib, at };
}

// Every OfficeArt record in the drawing group, with its parent's type.
function records(dgg: Uint8Array): { type: number; ver: number; parent: number; body: Uint8Array }[] {
  const dv = new DataView(dgg.buffer, dgg.byteOffset, dgg.byteLength);
  const out: { type: number; ver: number; parent: number; body: Uint8Array }[] = [];
  const walk = (o: number, e: number, parent: number): void => {
    while (o + 8 <= e) {
      const ver = dv.getUint16(o, true) & 0xf, type = dv.getUint16(o + 2, true), len = dv.getUint32(o + 4, true);
      out.push({ type, ver, parent, body: dgg.subarray(o + 8, o + 8 + len) });
      if (ver === 0xf) walk(o + 8, o + 8 + len, type);
      o += 8 + len;
    }
  };
  // The Dgg container, then each drawing after its one-byte dgglbl.
  let o = 8 + dv.getUint32(4, true);
  walk(0, o, 0);
  while (o + 9 <= dgg.length) { const len = 8 + dv.getUint32(o + 5, true); walk(o + 1, o + 1 + len, 0); o += 1 + len; }
  return out;
}

const u32s = (b: Uint8Array) => Array.from({ length: b.length >> 2 }, (_, i) => new DataView(b.buffer, b.byteOffset).getUint32(i * 4, true));

describe("doc structures Word for the web requires", () => {
  it("writes the group patriarch's FSPGR as version 1 and each ClientAnchor as its FSPA index", () => {
    const shape = '<span class="docx-shape" contenteditable="false" data-shape-new="1" data-shape-prst="ellipse" data-shape-wrap="front" data-shape-relh="margin" data-shape-relv="para" data-shape-x="40" data-shape-y="10" data-shape-z="1"><span class="docx-shape-box" data-geom style="width:90px;height:50px;background-color:#4472c4;border:1px solid #2f528f"></span></span>';
    const doc = htmlToDoc(`<p>A<img src="${PNG}" data-rdoc-wrap="square" data-rdoc-align="left" style="width:40px;height:40px"></p><p>B${shape}</p><p>C<img src="${PNG}" data-rdoc-wrap="topbottom" style="width:40px;height:40px"></p>`);
    const { at } = open(doc);
    const recs = records(at(FC.dggInfo));
    const spgr = recs.filter((r) => r.type === 0xf009);
    expect(spgr.length).toBe(1);
    expect(spgr[0]!.ver).toBe(1);
    const anchors = recs.filter((r) => r.type === 0xf010).map((r) => u32s(r.body)[0]);
    expect(anchors.sort()).toEqual([0, 1, 2]);
    const fspa = at(FC.plcfspaMom);
    expect((fspa.length - 4) / 30).toBe(3); // three anchors for the three indices
  });

  it("types an inline picture's shape as a picture frame (0x4B)", () => {
    const data = readCfb(htmlToDoc(`<p>A <img src="${PNG}" style="width:40px;height:40px"> B</p>`)).get("Data")!;
    const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
    expect(dv.getUint16(68 + 2, true)).toBe(0xf004); // the shape container after the 68-byte PICF
    expect(dv.getUint16(76 + 2, true)).toBe(0xf00a); // its FSP
    expect(dv.getUint16(76, true)).toBe((0x4b << 4) | 2);
  });

  it("marks each commented range's ATNBE as an annotation bookmark tagged for its comment", () => {
    const body = '<p><span class="docx-comment" data-comment-id="a">one</span><span class="docx-comment-ref" data-comment-id="a"></span> and <span class="docx-comment" data-comment-id="b">two</span><span class="docx-comment-ref" data-comment-id="b"></span>.</p>';
    const doc = htmlToDoc(body, undefined, undefined, [{ id: "a", author: "Al", text: "x" }, { id: "b", author: "Bo", text: "y" }]);
    const { at } = open(doc);
    const sttb = at(FC.sttbfAtnBkmk);
    const dv = new DataView(sttb.buffer, sttb.byteOffset, sttb.byteLength);
    expect(dv.getUint16(0, true)).toBe(0xffff);
    const n = dv.getUint16(2, true);
    expect(n).toBe(2);
    expect(dv.getUint16(4, true)).toBe(10);
    // Each ATRD's lTagBkmk finds exactly one ATNBE with that lTag.
    const ref = at(FC.plcfandRef);
    const rdv = new DataView(ref.buffer, ref.byteOffset, ref.byteLength);
    const nRef = (ref.length - 4) / 34;
    const tags = Array.from({ length: nRef }, (_, i) => rdv.getInt32(4 * (nRef + 1) + i * 30 + 26, true));
    const lTags: number[] = [];
    for (let i = 0, o = 6; i < n; i++) {
      expect(dv.getUint16(o, true)).toBe(0); // no name
      expect(dv.getUint16(o + 2, true)).toBe(0x0100); // bmc
      lTags.push(dv.getUint32(o + 4, true));
      expect(dv.getInt32(o + 8, true)).toBe(-1); // lTagOld
      o += 12;
    }
    expect(new Set(lTags).size).toBe(n);
    expect(tags.sort()).toEqual(lTags.sort());
  });

  it("starts the revision author table with Unknown", () => {
    const doc = htmlToDoc('<p>a <ins class="docx-ins" data-author="Al" data-date="2026-07-11">new</ins> b</p>');
    const { at } = open(doc);
    const sttb = at(FC.sttbfRMark);
    const dv = new DataView(sttb.buffer, sttb.byteOffset, sttb.byteLength);
    const str = (o: number) => String.fromCharCode(...Array.from({ length: dv.getUint16(o, true) }, (_, i) => dv.getUint16(o + 2 + i * 2, true)));
    expect(dv.getUint16(2, true)).toBe(2);
    expect(str(6)).toBe("Unknown");
    expect(str(6 + 2 + 14)).toBe("Al");
  });

  it("ends the last header story at ccpHdd - 1", () => {
    const doc = htmlToDoc("<p>Body.</p>", undefined, undefined, undefined, { header: "<p>Head</p>", footer: "<p>Foot</p>" });
    const { fib, at } = open(doc);
    const cps = u32s(at(FC.plcfHdd));
    expect(cps.length).toBe(6 + 6 + 2);
    expect(cps[cps.length - 2]).toBe(fib.ccpHdd - 1);
    expect(cps.slice(0, -1).every((c) => c < fib.ccpHdd)).toBe(true);
  });

  it("closes the document with one paragraph mark past its last part, only when it has other parts", () => {
    const textLen = (bytes: Uint8Array) => { const { fib, at } = open(bytes); const clx = at(FC.clx); return { fib, end: new DataView(clx.buffer, clx.byteOffset).getUint32(5 + 4, true) }; };
    const plain = textLen(htmlToDoc("<p>Body.</p>"));
    expect(plain.end).toBe(plain.fib.ccpText);
    const { fib, end } = textLen(htmlToDoc("<p>Body.</p>", undefined, undefined, undefined, { header: "<p>Head</p>" }));
    expect(end).toBe(fib.ccpText + fib.ccpHdd + 1);
  });

  it("keeps sprmCFSpec off a paragraph mark that follows a comment or note reference", () => {
    const body = '<ul><li><span class="docx-comment" data-comment-id="a">Dot</span><span class="docx-comment-ref" data-comment-id="a"></span></li></ul>';
    const doc = htmlToDoc(body, undefined, undefined, [{ id: "a", author: "Al", text: "x" }]);
    const s = readCfb(doc);
    const wd = s.get("WordDocument")!;
    const { at } = open(doc);
    // Every CHPX run in the FKPs: its text and its grpprl.
    const bte = u32s(at(FC.plcfBteChpx)), n = (bte.length - 1) / 2;
    const runs: { text: string; grpprl: number[] }[] = [];
    for (const pn of bte.slice(n + 1)) {
      const f = wd.subarray(pn * 512, pn * 512 + 512), crun = f[511]!, fcs = u32s(f.subarray(0, 4 * (crun + 1)));
      for (let k = 0; k < crun; k++) {
        const bx = f[4 * (crun + 1) + k]!;
        const text = String.fromCharCode(...Array.from({ length: (fcs[k + 1]! - fcs[k]!) / 2 }, (_, i) => wd[fcs[k]! + 2 * i]!));
        runs.push({ text, grpprl: bx ? Array.from(f.subarray(bx * 2 + 1, bx * 2 + 1 + f[bx * 2]!)) : [] });
      }
    }
    const ref = runs.find((r) => r.text.startsWith("\x05"))!;
    expect(ref.text).toBe("\x05");
    expect(ref.grpprl.slice(0, 2)).toEqual([0x55, 0x08]);
    const mark = runs[runs.indexOf(ref) + 1]!;
    expect(mark.text).toBe("\r");
    expect(mark.grpprl.slice(0, 2)).not.toEqual([0x55, 0x08]);
  });

  it("gives the doc-end mark the last main paragraph's list, so a closing bullet keeps it", () => {
    const body = '<p>Plain</p><ul><li>One</li><li><span class="docx-comment" data-comment-id="a">Dot</span><span class="docx-comment-ref" data-comment-id="a"></span></li></ul>';
    const doc = htmlToDoc(body, undefined, undefined, [{ id: "a", author: "Al", text: "x" }]);
    const wd = readCfb(doc).get("WordDocument")!;
    const { at } = open(doc);
    // Each paragraph's grpprl, in text order.
    const bte = u32s(at(FC.plcfBtePapx)), n = (bte.length - 1) / 2;
    const papx: number[][] = [];
    for (const pn of bte.slice(n + 1)) {
      const f = wd.subarray(pn * 512, pn * 512 + 512), crun = f[511]!;
      for (let k = 0; k < crun; k++) {
        const a = f[4 * (crun + 1) + 13 * k]! * 2, cb = f[a]!;
        papx.push(Array.from(cb ? f.subarray(a + 3, a + 2 * cb) : f.subarray(a + 4, a + 2 + 2 * f[a + 1]!)));
      }
    }
    const lfo = (g: number[]) => { const i = g.findIndex((_, j) => g[j] === 0x0b && g[j + 1] === 0x46); return i < 0 ? 0 : g[i + 2]! | (g[i + 3]! << 8); };
    expect(lfo(papx[2]!)).toBeGreaterThan(0); // "Dot"
    expect(lfo(papx[papx.length - 1]!)).toBe(lfo(papx[2]!)); // the doc-end mark
    expect(docToHtml(doc).match(/<li\b/g)?.length).toBe(2);
  });

  it("crops an inline picture by its shape's crop properties, mx / my keeping its display size", () => {
    const html = `<p>A <img src="${PNG}" width="60" height="40" data-rdoc-crop="25,0,0,50" data-rdoc-flip="h" data-rdoc-border="1.5pt #ff0000"> B</p>`;
    const data = readCfb(htmlToDoc(html)).get("Data")!;
    const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
    // PICMID: the goal is the whole picture, the reserved crops stay 0, mx / my scale to the kept part.
    expect(dv.getInt16(28, true)).toBe(1200);
    expect(dv.getInt16(30, true)).toBe(1200);
    expect([36, 38, 40, 42].map((o) => dv.getInt16(o, true))).toEqual([0, 0, 0, 0]);
    expect(dv.getUint16(32, true)).toBe(750);
    expect(dv.getUint16(34, true)).toBe(500);
    // The FOPT: ids ascending, cropFromLeft and cropFromBottom as 16.16 fractions.
    const sp = 68, fopt = sp + 8 + 16;
    expect(dv.getUint16(fopt + 2, true)).toBe(0xf00b);
    const n = dv.getUint16(fopt, true) >> 4;
    const props = Array.from({ length: n }, (_, k) => [dv.getUint16(fopt + 8 + k * 6, true) & 0x3fff, dv.getUint32(fopt + 10 + k * 6, true)] as const);
    expect(props.map((p) => p[0])).toEqual([...props.map((p) => p[0])].sort((a, b) => a - b));
    const get = (id: number) => props.find((p) => p[0] === id)?.[1];
    expect(get(0x0102)).toBe(0x4000);
    expect(get(0x0101)).toBe(0x8000);
    expect(get(0x0100)).toBeUndefined();
    expect(get(0x01c0)).toBe(0x0000ff);
    expect(get(0x01cb)).toBe(19050);
    expect(dv.getUint32(sp + 8 + 12, true) & 0xc0).toBe(0x40); // fFlipH on the FSP
    // Read back: the same crop, size and look.
    const img = new DOMParser().parseFromString(docToHtml(htmlToDoc(html)), "text/html").querySelector("img")!;
    expect(img.getAttribute("data-rdoc-crop")).toBe("25,0,0,50");
    expect([img.getAttribute("width"), img.getAttribute("height")]).toEqual(["60", "40"]);
    expect(img.getAttribute("data-rdoc-flip")).toBe("h");
    expect(img.getAttribute("data-rdoc-border")).toBe("1.5pt #ff0000");
  });

  it("writes a floating picture's crop and rotation in its FOPT, the anchor turned a quarter", () => {
    const html = `<p>A<img src="${PNG}" width="80" height="40" data-rdoc-wrap="front" data-rdoc-x="30" data-rdoc-y="20" data-rdoc-relh="margin" data-rdoc-relv="para" data-rdoc-crop="0,10,0,10" data-rdoc-rot="90"></p>`;
    const doc = htmlToDoc(html);
    const { at } = open(doc);
    const sps = records(at(FC.dggInfo)).filter((r) => r.type === 0xf00b && r.parent === 0xf004);
    const body = sps[sps.length - 1]!.body;
    const dv = new DataView(body.buffer, body.byteOffset, body.byteLength);
    const ids = Array.from({ length: body.length / 6 | 0 }, (_, k) => k * 6 + 6 <= body.length ? dv.getUint16(k * 6, true) & 0x3fff : 0).filter((x, k, a) => k === 0 || x > a[k - 1]!);
    expect(ids).toContain(0x0004);
    expect(ids).toContain(0x0100);
    const fspa = at(FC.plcfspaMom);
    const f = new DataView(fspa.buffer, fspa.byteOffset + 8, 26);
    // 80 x 40 px at (30, 20), turned: 40 x 80 about the same centre.
    expect([f.getInt32(4, true), f.getInt32(8, true), f.getInt32(12, true), f.getInt32(16, true)]).toEqual([750, 0, 1350, 1200]);
    const img = new DOMParser().parseFromString(docToHtml(doc), "text/html").querySelector("img")!;
    expect(img.getAttribute("data-rdoc-rot")).toBe("90");
    expect(img.getAttribute("data-rdoc-crop")).toBe("0,10,0,10");
    expect([img.getAttribute("width"), img.getAttribute("height"), img.getAttribute("data-rdoc-x"), img.getAttribute("data-rdoc-y")]).toEqual(["80", "40", "30", "20"]);
  });

  it("writes paragraph alignment in sprmPJc too, which Word for the web reads", () => {
    const wd = readCfb(htmlToDoc('<p style="text-align:center">c</p><p style="text-align:right">r</p><p>l</p>')).get("WordDocument")!;
    const has = (bytes: number[]) => wd.some((_, i) => bytes.every((b, k) => wd[i + k] === b));
    expect(has([0x03, 0x24, 0x01, 0x61, 0x24, 0x01])).toBe(true); // sprmPJc80 then sprmPJc, centred
    expect(has([0x03, 0x24, 0x02, 0x61, 0x24, 0x02])).toBe(true);
    // A display equation's own paragraph is centred both ways.
    const eq = htmlToDoc('<p>a <span class="docx-eq" data-rdoc-eq><math display="block"><mi>x</mi></math></span> b</p>');
    const w2 = readCfb(eq).get("WordDocument")!;
    expect(w2.some((_, i) => [0x03, 0x24, 0x01, 0x61, 0x24, 0x01].every((b, k) => w2[i + k] === b))).toBe(true);
  });

  it("keeps every style's bchUpe equal to its cbStd, a resave's Normal included", () => {
    // A resave sets the Normal style's language (both lid sprms), growing its STD.
    const out = htmlToDoc("<p>x</p>", undefined, [], [], undefined, { source: htmlToDoc("<p>x</p>") });
    for (const doc of [htmlToDoc("<p>x</p>"), out]) {
      const { fib } = open(doc);
      const s = readCfb(doc), tbl = s.get(fib.tableStream)!, p = fib.fc(FC.stshf), st = tbl.subarray(p.fc, p.fc + p.lcb);
      const dv = new DataView(st.buffer, st.byteOffset, st.byteLength);
      const cstd = dv.getUint16(4, true);
      let i = 2 + dv.getUint16(0, true), seen = 0;
      for (let k = 0; k < cstd; k++) {
        const cb = dv.getUint16(i, true);
        if (cb) { expect(dv.getUint16(i + 2 + 6, true)).toBe(cb); seen++; }
        i += 2 + cb;
      }
      expect(seen).toBeGreaterThan(5);
    }
  });
});
