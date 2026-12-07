// The Word File Information Block (FIB) at the start of the WordDocument stream, and the
// piece table (Clx) that maps logical character positions to byte offsets. We parse only
// the fields the reader needs; the writer builds a matching FIB in write.ts.

import { ww2Fc } from "./word2";
import { decode16, decode8, isWw6Fib, ww6DbcsEncoding, ww6Encoding, ww6Fc, ww6Olst, type Ww6Info } from "./ww6";

// Indices into FibRgFcLcb97 (each entry is an fc/lcb pair of two uint32s).
export const FC = {
  stshf: 1,
  plcffndRef: 2, // footnote reference CPs (main doc)
  plcffndTxt: 3, // footnote text spans (footnote subdocument)
  plcfandRef: 4, // comment (annotation) reference CPs + ATRD (main doc)
  plcfandTxt: 5, // comment text spans (annotation subdocument)
  plcfSed: 6,
  plcfHdd: 11,
  plcfBteChpx: 12,
  plcfBtePapx: 13,
  sttbfffn: 15,
  plcffldMom: 16, // field boundaries in the main document (CPs + FLD per field char)
  plcffldHdr: 17, // the same for the header/footer subdocument
  plcffldFtn: 18, // ... the footnote subdocument
  plcffldAtn: 19, // ... the comment subdocument
  plcffldEdn: 48, // ... the endnote subdocument
  sttbfAtnBkmk: 37, // one entry per commented range
  plcfAtnBkf: 42, // where each commented range opens
  plcfAtnBkl: 43, // where each commented range closes
  sttbfBkmk: 21, // bookmark names
  plcfBkf: 22, // where each bookmark opens
  plcfBkl: 23, // where each bookmark closes
  plfLst: 73, // list definitions (LSTF + LVL per level)
  plfLfo: 74, // list overrides: what a paragraph's sprmPIlfo indexes
  sttbfRMark: 51, // revision (tracked-change) author names
  grpXstAtnOwners: 36, // comment author names (group of Xst), indexed by ATRD.ibst
  dop: 31, // document properties (Dop)
  clx: 33,
  plcfspaMom: 40, // FSPA shape anchors in the main document (floating drawings)
  plcfspaHdr: 41, // the same for the header/footer document
  dggInfo: 50, // OfficeArt drawing group (blip store + per-shape records) in the table stream
  plcfendRef: 46, // endnote reference CPs (main doc)
  plcfendTxt: 47, // endnote text spans (endnote subdocument)
  plcftxbxTxt: 56, // textbox story breaks (CPs + FTXBXS) for the textbox subdocument
  plcffldTxbx: 57, // field table of the textbox subdocument
  plcfHdrtxbxTxt: 58, // the same for the header textbox subdocument
  plcffldHdrTxbx: 59, // field table of the header textbox subdocument
  plcfTxbxBkd: 75, // textbox story break descriptors
  plcfTxbxHdrBkd: 76, // the same for header text boxes
  atrdExtra: 112, // FibRgFcLcb2002: an ATRDPost10 per comment (its date)
} as const;

export interface Fib {
  /** "0Table" or "1Table", per fWhichTblStm; Word 6 keeps its tables in WordDocument. */
  tableStream: "0Table" | "1Table" | "WordDocument";
  /** Set for a Word 6 / Word 95 file. */
  ww6?: Ww6Info;
  ccpText: number;
  /** Char counts of the appended subdocuments, in CP order after the main text. */
  ccpFtn: number; // footnote subdocument
  ccpHdd: number; // header/footer subdocument
  ccpAtn: number; // comment (annotation) subdocument
  ccpEdn: number; // endnote subdocument
  ccpTxbx: number; // textbox subdocument
  ccpHdrTxbx: number; // header textbox subdocument
  /** Offset of the fc/lcb blob within the WordDocument stream. */
  blobOffset: number;
  wd: Uint8Array;
  fc(index: number): { fc: number; lcb: number };
}

export function parseFib(wd: Uint8Array): Fib {
  if (wd.length < 64) throw new Error("This .doc is damaged: its WordDocument stream is truncated.");
  if (isWw6Fib(wd)) return parseFib6(wd);
  if (isWord2(wd)) return parseFib6(wd, true);
  const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  const flags1 = dv.getUint16(10, true);
  const tableStream = ((flags1 >> 9) & 1) === 1 ? "1Table" : "0Table";
  const csw = dv.getUint16(32, true);
  const rgLwOff = 34 + csw * 2 + 2; // fibRgW (csw words) then cslw (2 bytes)
  const cslw = dv.getUint16(34 + csw * 2, true);
  const lw = (i: number) => dv.getInt32(rgLwOff + i * 4, true);
  const ccpText = lw(3); // fibRgLw index 3
  const cbRgFcLcbOff = rgLwOff + cslw * 4;
  const blobOffset = cbRgFcLcbOff + 2; // after the cbRgFcLcb count
  const nPairs = blobOffset <= wd.length ? dv.getUint16(cbRgFcLcbOff, true) : 0;
  return {
    tableStream,
    ccpText,
    ccpFtn: lw(4),
    ccpHdd: lw(5),
    ccpAtn: lw(7),
    ccpEdn: lw(8),
    ccpTxbx: lw(9),
    ccpHdrTxbx: lw(10),
    blobOffset,
    wd,
    fc(index: number) {
      // A pair the FIB does not hold (a short or damaged FIB) reads as absent.
      if (index >= nPairs || blobOffset + index * 8 + 8 > wd.length) return { fc: 0, lcb: 0 };
      return {
        fc: dv.getUint32(blobOffset + index * 8, true),
        lcb: dv.getUint32(blobOffset + index * 8 + 4, true),
      };
    },
  };
}

// Word 6 fc/lcb pairs this reader can use as they are (same layout as Word 97).
const WW6_PAIRS = new Set([FC.stshf, FC.plcffndRef, FC.plcffndTxt, FC.plcfSed, FC.plcfHdd, FC.plcfBteChpx, FC.plcfBtePapx,
  FC.sttbfffn, FC.plcffldMom, FC.plcffldHdr, FC.plcffldFtn, FC.sttbfBkmk, FC.plcfBkf, FC.plcfBkl, FC.clx,
  FC.plcfandRef, FC.plcfandTxt, FC.plcffldAtn, FC.plcfendRef, FC.plcfendTxt, FC.plcffldEdn, FC.dop]);

/** A Word for Windows 1.x / 2.0 file (wIdent 0xA59B / 0xA5DB): no compound file, the FIB at byte 0. */
export function isWord2(b: Uint8Array): boolean {
  return b.length >= 0x80 && (b[0] === 0xdb || b[0] === 0x9b) && b[1] === 0xa5 && (b[2]! | (b[3]! << 8)) < 101;
}

// Word 2 fc/cb pairs read as Word 6's (the same index): the text tables and the style sheet.
const WW2_PAIRS = new Set([FC.stshf, FC.plcffndRef, FC.plcffndTxt, FC.plcfSed, FC.plcfHdd, FC.plcfBteChpx, FC.plcfBtePapx,
  FC.sttbfffn, FC.plcffldMom, FC.plcffldHdr, FC.plcffldFtn, FC.clx]);

/** A Word 6 / Word 95 FIB: fixed offsets, fc/lcb pairs from 0x58 in the Word 97 order. A Word 1.x /
    2.0 FIB (`word2`) has the same counts, 6-byte pairs and its FKP page fields at 0x13e. */
function parseFib6(wd: Uint8Array, word2 = false): Fib {
  const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  const u16 = (o: number) => (o + 2 <= wd.length ? dv.getUint16(o, true) : 0);
  const lw = (o: number) => dv.getInt32(o, true);
  const flags = u16(10);
  const fcMin = dv.getUint32(0x18, true);
  const w2 = (o: number) => (word2 && o + 2 <= fcMin ? u16(o) : 0); // a short Word 1 FIB lacks them
  const ww6: Ww6Info = {
    extChar: !word2 && ((flags >> 12) & 1) === 1,
    word2,
    // 16-bit text holds double-byte codes: their code page comes from the fonts' character sets
    encoding: (!word2 && ((flags >> 12) & 1) === 1 && ww6DbcsEncoding(wd, dv.getUint32(0x58 + FC.sttbfffn * 8, true), dv.getUint32(0x5c + FC.sttbfffn * 8, true))) || ww6Encoding(u16(6), word2 ? 0 : u16(0x14)),
    complex: ((flags >> 2) & 1) === 1,
    fcMin,
    fcMac: dv.getUint32(0x1c, true),
    pnChpFirst: word2 ? w2(0x13e) : u16(0x18a),
    cpnBteChp: word2 ? w2(0x142) : u16(0x18e),
    pnPapFirst: word2 ? w2(0x140) : u16(0x18c),
    cpnBtePap: word2 ? w2(0x144) : u16(0x190),
    num: { keys: new Map(), entries: [], olst: word2 ? undefined : ww6Olst(wd) },
  };
  return {
    tableStream: "WordDocument",
    ww6,
    ccpText: lw(0x34),
    ccpFtn: lw(0x38),
    ccpHdd: lw(0x3c),
    ccpAtn: lw(0x44),
    ccpEdn: lw(0x48),
    ccpTxbx: lw(0x4c),
    ccpHdrTxbx: lw(0x50),
    blobOffset: 0x58,
    wd,
    fc(index: number) {
      if (word2) return WW2_PAIRS.has(index as never) ? ww2Fc(wd, index) : { fc: 0, lcb: 0 };
      return !WW6_PAIRS.has(index as never) ? { fc: 0, lcb: 0 } : ww6Fc(wd, index);
    },
  };
}

/** Word 6 pieces: the Clx of a complex file, else one piece over [fcMin, fcMac). */
export function ww6Pieces(fib: Fib): Piece[] {
  const w = fib.ww6!;
  const step = w.extChar ? 2 : 1;
  const enc = w.encoding;
  const clx = fib.fc(FC.clx);
  if (w.complex && clx.lcb) {
    const pieces = parsePieceTable(fib.wd, clx.fc, clx.lcb, true);
    return pieces.map((p) => ({ ...p, unicode: w.extChar, enc }));
  }
  const end = Math.min(fib.wd.length, Math.max(w.fcMin, w.fcMac));
  const n = Math.floor((end - w.fcMin) / step);
  return n > 0 ? [{ cpStart: 0, cpEnd: n, fc: w.fcMin, unicode: w.extChar, enc }] : [];
}

/** One piece of the piece table: a run of characters at a byte offset in WordDocument. */
export interface Piece {
  cpStart: number;
  cpEnd: number;
  fc: number; // byte offset into WordDocument of this piece's text
  unicode: boolean; // true = 2-byte UTF-16LE, false = 1-byte Windows-1252
  enc?: string; // the code page of a Word 6 8-bit piece
}

/** Parse the Clx (piece table) from the table stream at fcClx/lcbClx. */
export function parsePieceTable(table: Uint8Array, fcClx: number, lcbClx: number, plainFc = false): Piece[] {
  if (fcClx + lcbClx > table.length || lcbClx < 5) return [];
  const clx = table.subarray(fcClx, fcClx + lcbClx);
  const dv = new DataView(clx.buffer, clx.byteOffset, clx.byteLength);
  let i = 0;
  // Skip any Prc entries (each: 0x01, cbGrpprl uint16, grpprl).
  while (i < clx.length && clx[i] === 0x01) {
    const cb = dv.getUint16(i + 1, true);
    i += 3 + cb;
  }
  // Some real-world files (e.g. a doc that is mostly an embedded OLE object with a couple of
  // text chars) carry a Clx we can't recognise a Pcdt in. Rather than fail the whole open,
  // return no pieces: the reader then treats the body as empty instead of throwing.
  if (clx[i] !== 0x02) return [];
  if (i + 5 > clx.length) return [];
  if (dv.getUint32(i + 1, true) < 16) return [];
  const lcbPlcPcd = Math.min(dv.getUint32(i + 1, true), clx.length - i - 5);
  i += 5;
  const plc = clx.subarray(i, i + lcbPlcPcd);
  const pdv = new DataView(plc.buffer, plc.byteOffset, plc.byteLength);
  const n = Math.max(0, Math.floor((lcbPlcPcd - 4) / 12)); // (n+1) CPs of 4 bytes + n PCDs of 8 bytes
  const cps: number[] = [];
  for (let k = 0; k <= n; k++) cps.push(pdv.getUint32(k * 4, true));
  const pcdBase = (n + 1) * 4;
  const pieces: Piece[] = [];
  for (let k = 0; k < n; k++) {
    const fcVal = pdv.getUint32(pcdBase + k * 8 + 2, true);
    const compressed = !plainFc && ((fcVal >>> 30) & 1) === 1; // Word 6 has no compression bit
    const fc = compressed ? (fcVal & 0x3fffffff) >>> 1 : fcVal & 0x3fffffff;
    pieces.push({ cpStart: cps[k], cpEnd: cps[k + 1], fc, unicode: !compressed });
  }
  return pieces;
}

/** Reconstruct the document's full text (one char per CP) from the pieces. */
export function readPieceText(wd: Uint8Array, pieces: Piece[]): string {
  let out = "";
  for (const p of pieces) {
    // A damaged piece pointing past the stream reads as the bytes there are.
    const count = Math.max(0, Math.min(p.cpEnd - p.cpStart, Math.floor((wd.length - p.fc) / (p.unicode ? 2 : 1))));
    if (p.enc && p.unicode) out += decode16(wd, p.fc, count, p.enc);
    else if (p.enc) {
      const s = decode8(wd.subarray(p.fc, p.fc + count), p.enc);
      out += s.length === count ? s : Array.from(wd.subarray(p.fc, p.fc + count), (b) => cp1252(b)).join("");
    } else if (p.unicode) {
      for (let k = 0; k < count; k++) {
        const off = p.fc + k * 2;
        out += String.fromCharCode(wd[off] | (wd[off + 1] << 8));
      }
    } else {
      for (let k = 0; k < count; k++) out += cp1252(wd[p.fc + k]);
    }
  }
  return out;
}

// Windows-1252 high range (0x80-0x9F) differs from Latin-1; map the common ones.
const CP1252_HIGH: Record<number, number> = {
  0x80: 0x20ac, 0x82: 0x201a, 0x83: 0x0192, 0x84: 0x201e, 0x85: 0x2026, 0x86: 0x2020,
  0x87: 0x2021, 0x88: 0x02c6, 0x89: 0x2030, 0x8a: 0x0160, 0x8b: 0x2039, 0x8c: 0x0152,
  0x8e: 0x017d, 0x91: 0x2018, 0x92: 0x2019, 0x93: 0x201c, 0x94: 0x201d, 0x95: 0x2022,
  0x96: 0x2013, 0x97: 0x2014, 0x98: 0x02dc, 0x99: 0x2122, 0x9a: 0x0161, 0x9b: 0x203a,
  0x9c: 0x0153, 0x9e: 0x017e, 0x9f: 0x0178,
};
function cp1252(b: number): string {
  return String.fromCharCode(b >= 0x80 && b <= 0x9f ? (CP1252_HIGH[b] ?? b) : b);
}
