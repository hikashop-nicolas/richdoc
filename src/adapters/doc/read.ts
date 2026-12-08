import { isCfb, readCfb, readCfbStorage, type CfbInput } from "./cfb";
import { isWord2, parseFib, parsePieceTable, readPieceText, ww6Pieces, FC, type Piece } from "./fib";
import { bteePages6, fontCharsets6, grpprl6to8, parseFontTable6, parseSttb6, sprmSize6, ww6BoxStories, ww6Comments, ww6Drawings, ww6HddSlots, ww6ListTables, ww6RevisionAuthors, ww6TextEncoding, type Ww6Info } from "./ww6";
import { chp2to6, grpprl2to6, ww2Fonts, ww2HddSlots, ww2HeadingLevel, ww2Sections, ww2Styles } from "./word2";
import { ListNumberer, parseDocLists, type DocLists, type ListLabel } from "./lists";
import { ffState, parseFormField, textType, type FormField } from "./formfield";
import { EMPTY_TEXT, fieldHtml } from "../../core/feature/form-fields";
import { mtefToMathml } from "./mtef";
import { docShapeSvg } from "./shapes";
import { bytesToBase64, placeholderPictureUrl } from "../../core/util";
import { t } from "../../core/i18n";
import { lookOfProps, picfLink, picfLook, type PicLook } from "./picf";
import { croppedUrl, pictureLookAttrs, withStyle } from "../../core/picture-look";
import { columnBreakHtml } from "../../core/page";
import { metafileBlipUrl } from "./metafile";
import { metafileToSvgUrl } from "../docx/metafile";
import { docArtHtml, docShapeHtml } from "./shape-html";
import { boxedFrame, frameHtml } from "./frames";
import type { CommentThread, Note, PageGeometry } from "../../core/types";

// A floating drawing anchored in the main text: a positioned image (logo, banner, page watermark).
// Offsets are px relative to its anchor paragraph (Word anchors these to the paragraph, not the
// page), so buildHtml places it inside that paragraph, absolutely positioned behind the text.
interface DocFloat {
  img: string; // data URL
  cp: number; // the anchor char position (a 0x08 drawn-object char) in the main text
  dx: number;
  dy: number;
  w: number;
  h: number;
  xl: number; // the FSPA's left / top in twips and its flags, kept so an untouched picture saves in place
  yt: number;
  fl: number;
  colW: number; // the text column's width in px, to tell its alignment
  ole?: number; // an embedded object: its ObjectPool id (pictureId) and ProgID
  prog?: string;
  instr?: string; // its EMBED field, from the text box story of its shape
  story?: number; // that story, which then is no text box
  spid?: number;
  link?: string; // a linked picture: the file it names, and whether no copy is stored
  nodata?: boolean;
  blip?: Uint8Array; // an object's or a link's blip record, which the writer carries as read
  look?: PicLook; // a picture's crop, rotation, flips and line
}

// Read half of the .doc adapter: bytes -> HTML in richdoc's vocabulary. It extracts the
// text (piece table) and the character/paragraph formatting (CHPX/PAPX formatted-disk
// pages), then emits paragraphs with inline runs the engine edits like docx/odt.

export interface DocParts {
  body: string;
  page?: PageGeometry;
  notes?: Note[];
  comments?: CommentThread[];
  header?: string;
  footer?: string;
  /** Per-section header / footer bands, keyed as the boundary paragraphs name them. */
  sectionBands?: Record<string, { html: string; path: string }>;
  /** Named paragraph styles, for the picker, with the CSS that gives each its look. */
  paragraphStyles?: { id: string; name: string }[];
  styleCss?: string;
  styleDefs?: { id: string; kind: "paragraph" | "character"; css: Record<string, string> }[];
  /** Footnote / endnote number formats, when not decimal. */
  noteFormats?: { footnote?: string; endnote?: string };
  /** Even-page and first-page stories, kept read-only for the writer to carry over. */
  hfExtra?: { evenHeader?: string; evenFooter?: string; firstHeader?: string; firstFooter?: string; titlePage?: boolean };
}

/** A footnote / endnote reference found in the main text, keyed by its character position. */
interface NoteRef {
  id: string;
  kind: "footnote" | "endnote";
}

interface CharProps {
  ftc?: number; // the font's index in the font table
  caps?: boolean; // sprmCFCaps: shown in capitals
  smallCaps?: boolean; // sprmCFSmallCaps
  b?: boolean;
  i?: boolean;
  u?: boolean;
  strike?: boolean;
  sizeHalf?: number;
  color?: string; // #rrggbb
  font?: string; // font family name
  highlight?: string; // background colour #rrggbb
  picOffset?: number; // sprmCPicLocation: byte offset of this run's picture in the Data stream
  ole?: boolean; // sprmCFOle2: picOffset names an ObjectPool storage (an embedded object)
  fData?: boolean; // sprmCFData: picOffset holds field data, not a picture
  rev?: "ins" | "del"; // a tracked insertion / deletion
  rmIbst?: number; // revision author index into SttbfRMark
  rmDate?: string; // revision date (YYYY-MM-DD)
  lid?: number; // sprmCRgLid0: the language of Western text
  lid80?: number; // sprmCRgLid0_80: the same, as older writers store it
  iss?: number; // sprmCIss: 1 superscript, 2 subscript
  vanish?: boolean; // sprmCFVanish: hidden text
  dstrike?: boolean; // sprmCFDStrike: double strikethrough
  kul?: number; // sprmCKul: the underline kind (1 single, 3 double, 4 dotted, 6 thick, 7 dash, 11 wave...)
  dxaSpace?: number; // sprmCDxaSpace: extra character spacing, in twips
  shd?: string; // sprmCShd / sprmCShd80: run shading #rrggbb
  istd?: number; // sprmCIstd: the run's character style
}

// Decode a Word DTTM (packed 32-bit date) to YYYY-MM-DD; empty if zero.
function decodeDttm(v: Uint8Array): string {
  const n = v[0]! | (v[1]! << 8) | (v[2]! << 16) | (v[3]! << 24);
  if (!n) return "";
  const dom = (n >>> 11) & 0x1f;
  const mon = (n >>> 16) & 0xf;
  const yr = ((n >>> 20) & 0x1ff) + 1900;
  if (!mon || !dom) return "";
  return `${yr}-${String(mon).padStart(2, "0")}-${String(dom).padStart(2, "0")}`;
}

// A DTTM at `at` as an ISO date and time ("" when zero or out of range).
function dttmIso(t: Uint8Array, at: number): string {
  if (at + 4 > t.length) return "";
  const n = (t[at]! | (t[at + 1]! << 8) | (t[at + 2]! << 16) | (t[at + 3]! << 24)) >>> 0;
  const mint = n & 0x3f, hr = (n >> 6) & 0x1f, dom = (n >> 11) & 0x1f, mon = (n >> 16) & 0xf, yr = ((n >> 20) & 0x1ff) + 1900;
  if (!n || !mon || !dom) return "";
  const p = (v: number) => String(v).padStart(2, "0");
  return `${yr}-${p(mon)}-${p(dom)}T${p(hr)}:${p(mint)}:00Z`;
}

// Word's 16-entry text-highlight palette (sprmCHighlight ico).
const HIGHLIGHT: Record<number, string> = {
  1: "#000000", 2: "#0000ff", 3: "#00ffff", 4: "#00ff00", 5: "#ff00ff", 6: "#ff0000",
  7: "#ffff00", 8: "#ffffff", 9: "#000080", 10: "#008080", 11: "#008000", 12: "#800080",
  13: "#800000", 14: "#808000", 15: "#808080", 16: "#c0c0c0",
};

// Parse the font table (Sttbfffn) into a name-by-index array. Each entry is an FFN whose
// name (UTF-16, null-terminated) sits at offset 40 after the 1-byte cbFfnM1.

/**
 * Bookmarks: their names (SttbfBkmk) and the character positions they open and close at
 * (PlcfBkf / PlcfBkl). Returns start and end markers keyed by CP.
 */
function parseBookmarks(
  table: Uint8Array,
  names: { fc: number; lcb: number },
  bkf: { fc: number; lcb: number },
  bkl: { fc: number; lcb: number },
  ww6?: Ww6Info,
): { starts: Map<number, string[]>; ends: Map<number, string[]> } {
  const starts = new Map<number, string[]>();
  const ends = new Map<number, string[]>();
  if (!names.lcb || !bkf.lcb || !bkl.lcb) return { starts, ends };
  try {
    const dv = new DataView(table.buffer, table.byteOffset, table.byteLength);
    // SttbfBkmk: an extended string table (0xffff marker, count, cbExtra, then cch + chars).
    let at = names.fc;
    const list: string[] = ww6 ? parseSttb6(table, names.fc, names.lcb, ww6.encoding) : [];
    if (!ww6 && dv.getUint16(at, true) !== 0xffff) return { starts, ends };
    const cData = ww6 ? 0 : dv.getUint16(at + 2, true);
    const cbExtra = ww6 ? 0 : dv.getUint16(at + 4, true);
    at += 6;
    for (let i = 0; i < cData; i++) {
      const cch = dv.getUint16(at, true);
      at += 2;
      let name = "";
      for (let k = 0; k < cch; k++) name += String.fromCharCode(dv.getUint16(at + k * 2, true));
      at += cch * 2 + cbExtra;
      list.push(name);
    }
    // PlcfBkf: one CP per bookmark plus a terminator, then a 4-byte BKF each whose first
    // field indexes PlcfBkl. PlcfBkl is CPs only, with no data elements at all.
    const n = Math.min(list.length, Math.max(0, Math.floor((bkf.lcb - 4) / 8)));
    const endCps: number[] = [];
    for (let i = 0; i < n; i++) endCps.push(dv.getInt32(bkl.fc + i * 4, true));
    for (let i = 0; i < n; i++) {
      const start = dv.getInt32(bkf.fc + i * 4, true);
      const ibkl = dv.getInt16(bkf.fc + (n + 1) * 4 + i * 4, true);
      const end = endCps[ibkl >= 0 && ibkl < endCps.length ? ibkl : i];
      const name = list[i]!;
      if (!starts.has(start)) starts.set(start, []);
      starts.get(start)!.push(name);
      if (end !== undefined) {
        if (!ends.has(end)) ends.set(end, []);
        ends.get(end)!.push(name);
      }
    }
  } catch {
    return { starts: new Map(), ends: new Map() };
  }
  return { starts, ends };
}

/**
 * The text each comment covers. A comment's ATRD names an entry in the annotation bookmark
 * tables (lTagBkmk, or -1 for a comment anchored at its mark alone); those tables give the
 * range. Ranges spanning a paragraph break are skipped rather than emitted unbalanced.
 */
function parseCommentRanges(
  table: Uint8Array,
  text: string,
  ref: { fc: number; lcb: number },
  bkf: { fc: number; lcb: number },
  bkl: { fc: number; lcb: number },
  ids: string[],
): { open: Map<number, string>; close: Map<number, string> } {
  const open = new Map<number, string>();
  const close = new Map<number, string>();
  if (!ref.lcb || !bkf.lcb || !bkl.lcb) return { open, close };
  try {
    const dv = new DataView(table.buffer, table.byteOffset, table.byteLength);
    const n = Math.max(0, Math.floor((bkf.lcb - 4) / 8));
    const starts: number[] = [];
    const ends: number[] = [];
    for (let i = 0; i < n; i++) {
      starts.push(dv.getInt32(bkf.fc + i * 4, true));
      ends.push(dv.getInt32(bkl.fc + i * 4, true));
    }
    // The ATRDs sit after the reference CPs, 30 bytes each; lTagBkmk is at offset 26.
    const cRef = ids.length;
    const atrdBase = ref.fc + (cRef + 1) * 4;
    for (let i = 0; i < cRef; i++) {
      const tag = dv.getInt32(atrdBase + i * 30 + 26, true);
      if (tag < 0 || tag >= n) continue;
      const [from, to] = [starts[tag]!, ends[tag]!];
      if (to <= from) continue;
      if (text.slice(from, to).includes("\r")) continue; // crosses a paragraph
      open.set(from, ids[i]!);
      close.set(to, ids[i]!);
    }
  } catch {
    return { open: new Map(), close: new Map() };
  }
  return { open, close };
}

function parseFontTable(table: Uint8Array, fc: number, lcb: number, ww6?: Ww6Info): string[] {
  if (ww6?.word2) return ww2Fonts(table, fc, lcb, ww6.encoding);
  if (ww6) return parseFontTable6(table, fc, lcb, ww6.encoding);
  const names: string[] = [];
  if (lcb < 6 || fc + lcb > table.length) return names;
  const dv = new DataView(table.buffer, table.byteOffset + fc, lcb);
  const cData = dv.getUint16(0, true); // font count
  let pos = 4; // cData(2) + cbExtra(2)
  for (let f = 0; f < cData && pos < lcb; f++) {
    const cb = table[fc + pos];
    const nameStart = fc + pos + 1 + 39; // after cbFfnM1 + fixed FFN fields
    let name = "";
    for (let j = nameStart; j + 1 < fc + pos + 1 + cb; j += 2) {
      const ch = table[j] | (table[j + 1] << 8);
      if (ch === 0) break;
      name += String.fromCharCode(ch);
    }
    names.push(name);
    pos += 1 + cb;
  }
  return names;
}
interface ParaProps {
  align?: number; // 0..3
  indentTwips?: number;
  istd?: number;
  headingLevel?: number; // 1..6 when the paragraph's style is a heading
  headingSti?: number; // 1..9: the heading style itself (7..9 show as level 6)
  styleChp?: CharProps; // character formatting inherited from the paragraph's named style
  inTable?: boolean; // sprmPFInTable
  ttp?: boolean; // sprmPFTtp (table-terminating / row-end paragraph)
  itap?: number; // sprmPItap: table nesting depth (2+ = a table inside a cell)
  innerCell?: boolean; // sprmPFInnerTableCell: ends a cell of a nested table
  innerTtp?: boolean; // sprmPFInnerTtp: ends a row of a nested table
  frame?: number[]; // the sprms that place the paragraph in a positioned frame, as stored
  tpos?: number[]; // the sprms that float a table, as stored
  listFromStyle?: boolean; // the list comes from the paragraph's style, not the paragraph
  tableHeader?: boolean; // sprmTFTableHeader: this row repeats as a header on each page
  ilfo?: number; // sprmPIlfo: list-format index (>0 = a list item)
  ilvl?: number; // sprmPIlvl: list nesting level (0-based)
  pageBreakBefore?: boolean; // sprmPFPageBreakBefore: start this paragraph on a new page
  spaceBeforeTw?: number; // sprmPDyaBefore: space above the paragraph (twips)
  borders?: Partial<Record<"top" | "left" | "bottom" | "right", string>>; // paragraph borders as CSS
  brcFull?: Set<string>; // sides set by the full-colour border sprm
  spaceAfterTw?: number; // sprmPDyaAfter: space below the paragraph (twips)
  cellShd?: (string | null)[]; // per-cell background colour (#rrggbb) from sprmTDefTableShd, on a ttp
  rowH?: number; // sprmTDyaRowHeight: twips, > 0 at least, < 0 exact
  tlook?: { jc?: number; fts?: number; w?: number; ind?: number }; // sprmTJc / sprmTTableWidth / sprmTWidthIndent
  tdef?: TDef; // sprmTDefTable: the row's cell boundaries and per-cell merge / vertical alignment
  firstLineTw?: number; // sprmPDxaLeft1: first-line indent (negative = hanging), twips
  rightTw?: number; // sprmPDxaRight: right indent, twips
  line?: { dya: number; mult: boolean }; // sprmPDyaLine: a multiple (240ths) or exact (<0) / at least (>0) twips
  shd?: string; // sprmPShd / sprmPShd80: paragraph shading #rrggbb
  keep?: boolean; // sprmPFKeep: keep the lines together
  keepNext?: boolean; // sprmPFKeepFollow: keep with the next paragraph
  widow?: boolean; // sprmPFWidowControl
  bidi?: boolean; // sprmPFBiDi: a right-to-left paragraph
  jcLogical?: boolean; // the alignment came from sprmPJc (start/end), not sprmPJc80
  tabAdd?: { pos: number; jc: number; tlc: number }[]; // sprmPChgTabsPapx: tab stops added (twips)
  tabDel?: number[]; // ...and removed
  styleName?: string; // the paragraph's named style (not Normal, not a heading)
}

/** Where each cell of a table sits on the grid of all its rows' boundaries: its column span,
    the rows a vertical merge spans, the cells a merge covers, and its vertical alignment. Null
    when a row's boundaries are unknown. */
export function tableLayout(counts: number[], defs: (TDef | undefined)[]): { grid: number[]; cells: { col: number; colspan: number; rowspan: number; covered?: boolean; va: number }[][] } | null {
  if (!counts.length || counts.some((n, r) => defs[r]?.bounds.length !== n + 1)) return null;
  const all = [...new Set(defs.flatMap((d) => d!.bounds))].sort((a, b) => a - b);
  const grid: number[] = [];
  for (const x of all) if (!grid.length || x - grid[grid.length - 1]! > 10) grid.push(x); // near-equal edges are one
  const col = (x: number): number => { let k = 0; while (k + 1 < grid.length && grid[k + 1]! - 10 <= x) k++; return k; };
  const open = new Map<number, { colspan: number; rowspan: number; va: number }>();
  const cells = counts.map((n, r) => Array.from({ length: n }, (_, i) => {
    const d = defs[r]!;
    const c0 = col(d.bounds[i]!), c1 = Math.max(c0 + 1, col(d.bounds[i + 1]!));
    const cell = { col: c0, colspan: c1 - c0, rowspan: 1, covered: false, va: d.va[i] ?? 0 };
    const top = open.get(c0);
    if (d.vm[i] === 1 && top && top.colspan === cell.colspan) { top.rowspan++; cell.covered = true; return cell; }
    if (d.vm[i] === 3) open.set(c0, cell); else open.delete(c0);
    return cell;
  }));
  return { grid, cells };
}

/** A row's sprmTDefTable: cell boundaries (twips) and, per cell, vertMerge and vertAlign. */
export interface TDef { bounds: number[]; vm: number[]; va: number[] }

// itcMac, rgdxaCenter (itcMac + 1 signed twips), then a TC80 (20 bytes) per cell: grfcotc's
// bits 5-6 are vertMerge (1 = continues the cell above, 3 = starts a merge), bits 7-8 vertAlign.
export function parseTDef(v: Uint8Array): TDef | undefined {
  const n = v[0] ?? 0;
  if (!n || v.length < 1 + (n + 1) * 2) return undefined;
  const dv = new DataView(v.buffer, v.byteOffset, v.byteLength);
  const bounds: number[] = [];
  for (let k = 0; k <= n; k++) bounds.push(dv.getInt16(1 + k * 2, true));
  const vm: number[] = [], va: number[] = [];
  for (let k = 0, o = 1 + (n + 1) * 2; k < n; k++, o += 20) {
    const g = o + 2 <= v.length ? dv.getUint16(o, true) : 0;
    vm.push((g >> 5) & 3);
    va.push((g >> 7) & 3);
  }
  return { bounds, vm, va };
}

// One COLORREF from a Shd: 4 bytes {red, green, blue, fAuto}. fAuto 0xFF means "automatic" (no
// explicit colour), returned as null.
function shdCv(v: Uint8Array, off: number): string | null {
  if (off + 4 > v.length || v[off + 3] === 0xff) return null;
  const h = (n: number) => n.toString(16).padStart(2, "0");
  return `#${h(v[off]!)}${h(v[off + 1]!)}${h(v[off + 2]!)}`;
}

// sprmTDefTableShd operand: an array of 10-byte Shd {cvFore(4), cvBack(4), ipat(2)}, one per cell.
// The visible fill is cvFore for a solid pattern (ipat 1) and cvBack for the clear/automatic
// pattern (ipat 0), matching how Word stores a flat cell background (e.g. a maroon header row).
function parseCellShd(v: Uint8Array): (string | null)[] {
  const out: (string | null)[] = [];
  for (let o = 0; o + 10 <= v.length; o += 10) {
    const ipat = v[o + 8]! | (v[o + 9]! << 8);
    out.push(ipat === 1 ? shdCv(v, o) : shdCv(v, o + 4));
  }
  return out;
}

function esc(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// Decode a CHPX grpprl (a run of sprms) into character properties.
function decodeCharSprms(g: Uint8Array, fonts: string[] = []): CharProps {
  const dv = new DataView(g.buffer, g.byteOffset, g.byteLength);
  const p: CharProps = {};
  let i = 0;
  while (i + 2 <= g.length) {
    const op = dv.getUint16(i, true);
    i += 2;
    const spra = (op >> 13) & 7;
    const len = spra === 6 ? g[i++] : [1, 1, 2, 4, 2, 2, 0, 3][spra];
    const v = g.subarray(i, i + len);
    i += len;
    switch (op) {
      case 0x0835:
        p.b = v[0] !== 0;
        break;
      case 0x0836:
        p.i = v[0] !== 0;
        break;
      case 0x0837:
        p.strike = v[0] !== 0;
        break;
      case 0x083b: // sprmCFCaps
        if (v[0] !== 0x80) p.caps = v[0] !== 0;
        break;
      case 0x083a: // sprmCFSmallCaps
        if (v[0] !== 0x80) p.smallCaps = v[0] !== 0;
        break;
      case 0x2a3e: // sprmCKul
        p.u = v[0] !== 0;
        p.kul = v[0];
        break;
      case 0x2a48: // sprmCIss
        p.iss = v[0];
        break;
      case 0x083c: // sprmCFVanish
        p.vanish = v[0] === 1 || v[0] === 0x81;
        break;
      case 0x2a53: // sprmCFDStrike
        p.dstrike = v[0] === 1 || v[0] === 0x81;
        break;
      case 0x8840: // sprmCDxaSpace
        p.dxaSpace = (v[0]! | (v[1]! << 8)) << 16 >> 16;
        break;
      case 0x4a30: // sprmCIstd
        p.istd = v[0]! | (v[1]! << 8);
        break;
      case 0x4866: { // sprmCShd80: icoFore(5) icoBack(5) ipat(6)
        const w = v[0]! | (v[1]! << 8), ipat = w >> 10, ico = ipat === 1 ? w & 0x1f : (w >> 5) & 0x1f;
        if (ico && ipat <= 1) p.shd = "#" + ICO_HEX[ico]; else if (ipat === 0) p.shd = undefined;
        break;
      }
      case 0xca71: { // sprmCShd: a Shd {cvFore, cvBack, ipat}
        const ipat = v[8]! | (v[9]! << 8);
        p.shd = (ipat === 1 ? shdCv(v, 0) : ipat === 0 ? shdCv(v, 4) : null) ?? undefined;
        break;
      }
      case 0x4a43:
        p.sizeHalf = v[0] | (v[1] << 8);
        break;
      case 0x4873: // sprmCRgLid0
        p.lid = v[0] | (v[1] << 8);
        break;
      case 0x486d: // sprmCRgLid0_80
        p.lid80 = v[0] | (v[1] << 8);
        break;
      case 0x4a4f: // sprmCRgFtc0: font index into the font table
        p.ftc = v[0] | (v[1] << 8);
        p.font = fonts[p.ftc] || undefined;
        break;
      case 0x2a0c: // sprmCHighlight: highlight palette index
        if (v[0] && HIGHLIGHT[v[0]]) p.highlight = HIGHLIGHT[v[0]];
        break;
      case 0x6870: // sprmCCv: RR GG BB shade
        p.color = "#" + [v[0], v[1], v[2]].map((x) => x.toString(16).padStart(2, "0")).join("");
        break;
      case 0x6a03: // sprmCPicLocation: offset into the Data stream of this picture char's PICF
        p.picOffset = v[0] | (v[1] << 8) | (v[2] << 16) | (v[3] << 24);
        break;
      case 0x080a: // sprmCFOle2
        p.ole = v[0] !== 0;
        break;
      case 0x0806: // sprmCFData
        p.fData = v[0] !== 0;
        break;
      case 0x0801: // sprmCFRMark: a tracked insertion
        if (v[0]) p.rev = "ins";
        break;
      case 0x0800: // sprmCFRMarkDel: a tracked deletion
        if (v[0]) p.rev = "del";
        break;
      case 0x4804: // sprmCIbstRMark: insertion author index into SttbfRMark
      case 0x4863: // sprmCIbstRMarkDel: deletion author index into SttbfRMark
        p.rmIbst = v[0] | (v[1] << 8);
        break;
      case 0x6805: // sprmCDttmRMark: insertion date
      case 0x6864: // sprmCDttmRMarkDel: deletion date
        p.rmDate = decodeDttm(v);
        break;
    }
  }
  return p;
}

// Positioned-frame sprms (anchor, position, size, wrap, distance from text), carried as stored.
const FRAME_SPRMS = new Set([0x261b, 0x8418, 0x8419, 0x841a, 0x442b, 0x2423, 0x842e, 0x842f, 0x2462]);
// A floating table's anchor, position and distance from text (on its row marks).
const TPOS_SPRMS = new Set([0x360d, 0x940e, 0x940f, 0x9410, 0x9411, 0x941e, 0x941f, 0x3465]);

// Paragraph border sprms come top, left, bottom, right; a border is CSS "<px>px <style> #rrggbb".
const BRC_SIDE = ["top", "left", "bottom", "right"] as const;
const BRC_STYLE: Record<number, string> = { 3: "double", 6: "dotted", 7: "dashed", 22: "dashed" };
const ICO_HEX = ["000000", "000000", "0000ff", "00ffff", "00ff00", "ff00ff", "ff0000", "ffff00", "ffffff", "000080", "008080", "008000", "800080", "800000", "808000", "808080", "c0c0c0"];
const brcPart = (w: number, type: number, hex: string): string => (type === 0 || type === 0xff || !w ? "none" : `${Math.max(1, Math.round(w / 6))}px ${BRC_STYLE[type] ?? "solid"} #${hex}`);
function brc80Css(v: Uint8Array): string {
  return brcPart(v[0] ?? 0, v[1] ?? 0, ICO_HEX[v[2] ?? 0] ?? "000000");
}
function brcCss(v: Uint8Array): string {
  const auto = v[3] === 0xff;
  const hex = auto ? "000000" : [v[0], v[1], v[2]].map((x) => (x ?? 0).toString(16).padStart(2, "0")).join("");
  return brcPart(v[4] ?? 0, v[5] ?? 0, hex);
}

function decodeParaSprms(g: Uint8Array): ParaProps {
  const dv = new DataView(g.buffer, g.byteOffset, g.byteLength);
  const p: ParaProps = {};
  if (g.length >= 2) p.istd = dv.getUint16(0, true);
  let i = 2;
  while (i + 2 <= g.length) {
    const op = dv.getUint16(i, true);
    i += 2;
    const spra = (op >> 13) & 7;
    // sprmTDefTable is the one variable-length sprm with a 2-byte operand size; every other
    // spra-6 sprm uses a 1-byte size. Reading it correctly keeps later sprms (e.g. the table
    // shading 0xd612) in alignment.
    //
    // Its size counts one byte more than the operand that follows: for a 3-column table the
    // operand is 1 + 8 + 60 = 69 bytes and the field reads 70. Consuming the full count put
    // the walk one byte out for the rest of the row, so every table sprm after this one, the
    // header-row flag and the cell shading included, was read from the wrong offset.
    let len: number;
    if (op === 0xd608) { len = dv.getUint16(i, true) - 1; i += 2; }
    else if (spra === 6) len = g[i++]!;
    else len = [1, 1, 2, 4, 2, 2, 0, 3][spra]!;
    const v = g.subarray(i, i + len);
    i += len;
    if (op === 0xd608) p.tdef = parseTDef(v);
    else if (op === 0x9407 && len >= 2) p.rowH = dv.getInt16(i - len, true);
    else if ((op === 0x548a || op === 0x5400) && len >= 2) p.tlook = { ...p.tlook, jc: v[0]! };
    else if (op === 0xf614 && len >= 3) p.tlook = { ...p.tlook, fts: v[0]!, w: v[1]! | (v[2]! << 8) };
    else if (op === 0xf661 && len >= 3 && v[0] === 3) p.tlook = { ...p.tlook, ind: dv.getInt16(i - len + 1, true) };
    if (FRAME_SPRMS.has(op)) p.frame = [...(p.frame ?? []), op & 0xff, op >> 8, ...v];
    if (TPOS_SPRMS.has(op)) p.tpos = [...(p.tpos ?? []), op & 0xff, op >> 8, ...v];
    if (op === 0x2403 || op === 0x2461) { p.align = v[0]; p.jcLogical = op === 0x2461; }
    else if (op === 0x840f || op === 0x845e) p.indentTwips = dv.getInt16(i - len, true);
    else if (op === 0x8411 || op === 0x8460) p.firstLineTw = dv.getInt16(i - len, true);
    else if (op === 0x840e || op === 0x845d) p.rightTw = dv.getInt16(i - len, true);
    else if (op === 0x6412 && len >= 4) p.line = { dya: dv.getInt16(i - len, true), mult: dv.getInt16(i - len + 2, true) === 1 };
    else if (op === 0x2405) p.keep = v[0] !== 0;
    else if (op === 0x2406) p.keepNext = v[0] !== 0;
    else if (op === 0x2431) p.widow = v[0] !== 0;
    else if (op === 0x2441) p.bidi = v[0] !== 0;
    else if (op === 0x442d) { // sprmPShd80: icoFore(5) icoBack(5) ipat(6)
      const w = v[0]! | (v[1]! << 8), ipat = w >> 10, ico = ipat === 1 ? w & 0x1f : (w >> 5) & 0x1f;
      p.shd = ico && ipat <= 1 ? "#" + ICO_HEX[ico] : undefined;
    }
    else if (op === 0xc64d && v.length >= 10) { const ipat = v[8]! | (v[9]! << 8); p.shd = (ipat === 1 ? shdCv(v, 0) : ipat === 0 ? shdCv(v, 4) : null) ?? undefined; }
    else if (op === 0xc60d || op === 0xc615) {
      // cTabsDel, rgdxaDel (and for sprmPChgTabs rgdxaClose), cTabsAdd, rgdxaAdd, rgtbdAdd
      let o = i - len;
      const nDel = g[o++] ?? 0;
      const del: number[] = [];
      for (let k = 0; k < nDel && o + 2 <= i; k++, o += 2) del.push(dv.getInt16(o, true));
      if (op === 0xc615) o += nDel * 2;
      const nAdd = g[o++] ?? 0;
      const add: { pos: number; jc: number; tlc: number }[] = [];
      for (let k = 0; k < nAdd && o + nAdd * 2 + k < i + 1 && o + k * 2 + 2 <= g.length; k++) {
        const tbd = g[o + nAdd * 2 + k] ?? 0;
        add.push({ pos: dv.getInt16(o + k * 2, true), jc: tbd & 7, tlc: (tbd >> 3) & 7 });
      }
      p.tabDel = [...(p.tabDel ?? []), ...del];
      p.tabAdd = [...(p.tabAdd ?? []).filter((t) => !del.includes(t.pos)), ...add];
    }
    else if (op === 0x2416) p.inTable = v[0] !== 0;
    else if (op === 0x2417) p.ttp = v[0] !== 0;
    else if (op === 0x6649) { p.itap = dv.getInt32(i - len, true); if (p.itap > 0) p.inTable = true; }
    else if (op === 0x244b) p.innerCell = v[0] !== 0;
    else if (op === 0x244c) p.innerTtp = v[0] !== 0;
    else if (op === 0x3404) p.tableHeader = v[0] !== 0; // sprmTFTableHeader: repeats on each page
    else if (op === 0x460b) p.ilfo = dv.getInt16(i - len, true); // sprmPIlfo: list index
    else if (op === 0x260a) p.ilvl = v[0]; // sprmPIlvl: list level
    else if (op === 0x2407) p.pageBreakBefore = v[0] !== 0; // sprmPFPageBreakBefore
    else if (op === 0xa413) p.spaceBeforeTw = dv.getUint16(i - len, true); // sprmPDyaBefore
    else if (op === 0xa414) p.spaceAfterTw = dv.getUint16(i - len, true); // sprmPDyaAfter
    // Paragraph borders: the full-colour form wins over the Word 97 palette form.
    else if (op >= 0x6424 && op <= 0x6427) { const side = BRC_SIDE[op - 0x6424]!; if (!p.borders?.[side] || !p.brcFull?.has(side)) (p.borders ??= {})[side] = brc80Css(v); }
    else if (op >= 0xc64e && op <= 0xc651 && v.length >= 8) { const side = BRC_SIDE[op - 0xc64e]!; (p.borders ??= {})[side] = brcCss(v); (p.brcFull ??= new Set()).add(side); }
    // sprmTDefTableShd (and its raw twin 0xd670): per-cell background shading on the row terminator.
    else if ((op === 0xd612 || op === 0xd670) && !p.cellShd) p.cellShd = parseCellShd(v);
  }
  return p;
}

// A property span over a byte range [fcStart, fcEnd).
interface Span<T> {
  fcStart: number;
  fcEnd: number;
  props: T;
}

// Walk the FKP pages referenced by a PlcfBte, decoding each run's grpprl.
// sprmPHugePapx: the paragraph's sprms live in the Data stream (a u16 size, then the sprms).
function expandHugePapx(g: Uint8Array, data?: Uint8Array): Uint8Array {
  if (g.length < 8 || g[2] !== 0x46 || g[3] !== 0x66 || !data) return g;
  const at = (g[4]! | (g[5]! << 8) | (g[6]! << 16) | (g[7]! << 24)) >>> 0;
  if (at + 2 > data.length) return g;
  const cb = data[at]! | (data[at + 1]! << 8);
  const out = new Uint8Array(2 + cb + g.length - 8);
  out.set(g.subarray(0, 2));
  out.set(data.subarray(at + 2, at + 2 + cb), 2);
  out.set(g.subarray(8), 2 + cb); // any sprms after the pointer still apply
  return out;
}

function readFkpSpans<T>(
  wd: Uint8Array,
  table: Uint8Array,
  fcPlc: number,
  lcbPlc: number,
  isPapx: boolean,
  decode: (g: Uint8Array) => T,
  data?: Uint8Array,
  ww6?: Ww6Info,
): Span<T>[] {
  if (lcbPlc < 8 || fcPlc + lcbPlc > table.length) return [];
  const decodeAll = decode;
  // A run whose sprms run off their page reads as unformatted rather than failing the page.
  decode = (g) => { try { return decodeAll(g); } catch { return decodeAll(new Uint8Array(0)); } };
  const plc = table.subarray(fcPlc, fcPlc + lcbPlc);
  const pdv = new DataView(plc.buffer, plc.byteOffset, plc.byteLength);
  const n = Math.floor((lcbPlc - 4) / 8);
  const pnBase = (n + 1) * 4;
  const pns: number[] = [];
  if (ww6) pns.push(...bteePages6(table, fcPlc, lcbPlc, isPapx ? ww6.cpnBtePap : ww6.cpnBteChp));
  else for (let k = 0; k < n; k++) pns.push(pdv.getUint32(pnBase + k * 4, true) & 0x3fffff);
  const bx = ww6?.word2 ? 1 : ww6 ? 7 : 13; // a Word 6 PAPX FKP keeps a 6-byte PHE per run, Word 97 a 12-byte one
  const spans: Span<T>[] = [];
  for (const pn of pns) {
    const before = spans.length;
    try { readPage(pn); } catch { spans.length = before; } // a damaged page costs only its own runs
  }
  return spans;
  function readPage(pn: number): void {
    const fkp = wd.subarray(pn * 512, pn * 512 + 512);
    if (fkp.length < 512) return;
    const fdv = new DataView(fkp.buffer, fkp.byteOffset, fkp.byteLength);
    const crun = fkp[511];
    if ((crun + 1) * 4 + crun * (isPapx ? bx : 1) > 511) return; // a damaged page
    const fcs: number[] = [];
    for (let r = 0; r <= crun; r++) fcs.push(fdv.getUint32(r * 4, true));
    const wordOffBase = 4 * (crun + 1);
    for (let r = 0; r < crun; r++) {
      let props: T;
      if (isPapx) {
        const bOff = fkp[wordOffBase + r * bx];
        if (bOff === 0) props = decode(new Uint8Array(0));
        else if (ww6?.word2) {
          // cw words: the stc, a 6-byte PHE, then Word 2 sprms
          const start = bOff * 2 + 1, end = Math.min(511, start + fkp[bOff * 2] * 2);
          props = decode(Uint8Array.from([fkp[start] ?? 0, 0, ...grpprl6to8(grpprl2to6(fkp.subarray(start + 7, end), sprmSize6))]));
        } else if (ww6) {
          // cw words: istd, then Word 6 sprms
          const start = bOff * 2 + 1, end = Math.min(511, start + fkp[bOff * 2] * 2);
          const g8 = grpprl6to8(fkp.subarray(start + 2, end), ww6.num);
          const g = new Uint8Array(2 + g8.length);
          g.set(fkp.subarray(start, start + 2));
          g.set(g8, 2);
          props = decode(g);
        } else {
          const cb = fkp[bOff * 2];
          const grpprlLen = cb === 0 ? fkp[bOff * 2 + 1] * 2 : cb * 2 - 1;
          const start = bOff * 2 + (cb === 0 ? 2 : 1);
          props = decode(expandHugePapx(fkp.subarray(start, start + grpprlLen), data)); // includes istd
        }
      } else {
        const off = fkp[wordOffBase + r];
        if (off === 0) props = decode(new Uint8Array(0));
        else {
          const cb = fkp[off * 2];
          const g = fkp.subarray(off * 2 + 1, off * 2 + 1 + cb);
          props = decode(ww6?.word2 ? grpprl6to8(chp2to6(g)) : ww6 ? grpprl6to8(g) : g);
        }
      }
      spans.push({ fcStart: fcs[r], fcEnd: fcs[r + 1], props });
    }
  }
}

/** Map a logical character position to its byte offset, using the piece table. */
function makeCpToFc(pieces: Piece[]): (cp: number) => number {
  return (cp: number): number => {
    for (const p of pieces) {
      if (cp >= p.cpStart && cp < p.cpEnd) return p.fc + (cp - p.cpStart) * (p.unicode ? 2 : 1);
    }
    const last = pieces[pieces.length - 1];
    return last ? last.fc + (cp - last.cpStart) * (last.unicode ? 2 : 1) : 0;
  };
}

// Whether a span list is in order without overlaps (so a binary search finds the same span).
const spanOrder = new WeakMap<Span<unknown>[], { n: number; ordered: boolean }>();
function lookup<T>(spans: Span<T>[], fc: number): T | undefined {
  let o = spanOrder.get(spans);
  if (!o || o.n !== spans.length) {
    let ordered = true;
    for (let k = 1; k < spans.length && ordered; k++) ordered = spans[k]!.fcStart >= spans[k - 1]!.fcEnd;
    spanOrder.set(spans, (o = { n: spans.length, ordered }));
  }
  if (!o.ordered) {
    for (const s of spans) if (fc >= s.fcStart && fc < s.fcEnd) return s.props;
    return undefined;
  }
  let lo = 0, hi = spans.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1, s = spans[mid]!;
    if (fc < s.fcStart) hi = mid - 1;
    else if (fc >= s.fcEnd) lo = mid + 1;
    else return s.props;
  }
  return undefined;
}

// A list given through the paragraph style; the heading style too when no h1..h6 tag says it.
function lstyleAttr(pp: ParaProps, inCell: boolean): string {
  if (!pp.listFromStyle) return "";
  const h = pp.headingSti && (inCell || pp.headingSti > 6) ? ` data-doc-hstyle="${pp.headingSti}"` : "";
  return ` data-doc-lstyle="1"${h}`;
}

// Map each style index (istd) to its heading sti 1..9, by reading each STD's sti (the
// low 12 bits of its first u16; sti 1..9 = Heading 1..9).
function parseStyleHeadings(table: Uint8Array, fc: number, lcb: number): Map<number, number> {
  const map = new Map<number, number>();
  if (lcb < 4 || fc + lcb > table.length) return map;
  const dv = new DataView(table.buffer, table.byteOffset + fc, lcb);
  const cbStshi = dv.getUint16(0, true);
  const cstd = dv.getUint16(2, true);
  let i = 2 + cbStshi;
  for (let istd = 0; istd < cstd && i + 2 <= lcb; istd++) {
    const cbStd = dv.getUint16(i, true);
    i += 2;
    if (cbStd === 0) continue;
    const sti = dv.getUint16(i, true) & 0xfff;
    if (sti >= 1 && sti <= 9) map.set(istd, sti);
    i += cbStd;
  }
  return map;
}

// Resolve each style index (istd) to the character formatting it defines (bold/size/font/...),
// following the istdBase chain so a style inherits from the one it is based on. This is what lets
// a paragraph in a named style (e.g. a bold "Title") render styled even when its runs carry no
// direct character formatting. Each STD holds a UpxChpx (a CHPX grpprl) after its STDF + name +
// UpxPapx; toggle sprms (bold value 0x81) read as on, which matches heading/title styles.
interface StyleProps { chp: CharProps; pap: ParaProps; name?: string; stk?: number; sti?: number; istdBase?: number }
function parseStyleChps(table: Uint8Array, fc: number, lcb: number, fonts: string[], ww6?: Ww6Info): Map<number, StyleProps> {
  const resolved = new Map<number, StyleProps>();
  if (lcb < 6 || fc + lcb > table.length) return resolved;
  // Word 6: an 8-bit Pascal name, and one-byte sprms in the UPXs
  const grpprl = (g: Uint8Array) => (ww6 ? grpprl6to8(g) : g);
  const dv = new DataView(table.buffer, table.byteOffset + fc, lcb);
  const cbStshi = dv.getUint16(0, true);
  const cstd = dv.getUint16(2, true);
  const cbBase = dv.getUint16(4, true); // cbSTDBaseInFile: the fixed STDF length
  const raw = new Map<number, { istdBase: number; chp: CharProps; pap: ParaProps; name: string; stk: number; sti: number }>();
  let i = 2 + cbStshi;
  for (let istd = 0; istd < cstd && i + 2 <= lcb; istd++) {
    const cbStd = dv.getUint16(i, true);
    i += 2;
    const std = i;
    i += cbStd;
    if (cbStd < cbBase + 2 || std + cbStd > lcb) continue;
    const sti = dv.getUint16(std, true) & 0xfff;
    const stk = dv.getUint16(std + 2, true) & 0xf; // 1 paragraph, 2 character
    const istdBase = dv.getUint16(std + 2, true) >> 4; // STDF: sgc(4) + istdBase(12) at offset 2
    let p = std + cbBase;
    if (p + 2 > std + cbStd) continue;
    let name = "";
    if (ww6) { const n = table[fc + p]!; for (let k = 0; k < n; k++) name += String.fromCharCode(table[fc + p + 1 + k]!); p += 1 + n + 1; }
    else { const n = dv.getUint16(p, true); for (let k = 0; k < n && p + 4 + k * 2 <= lcb; k++) name += String.fromCharCode(dv.getUint16(p + 2 + k * 2, true)); p += 2 + n * 2 + 2; } // cch UTF-16 units + a null terminator
    if (p % 2) p++;
    if (p + 2 > std + cbStd) continue;
    if (stk === 2) {
      // A character style holds one UPX: its CHPX.
      const cb = dv.getUint16(p, true);
      const chp = p + 2 + cb <= std + cbStd ? decodeCharSprms(grpprl(table.subarray(fc + p + 2, fc + p + 2 + cb)), fonts) : {};
      raw.set(istd, { istdBase, chp, pap: {}, name, stk, sti });
      continue;
    }
    // UpxPapx = istd (2) + a PAPX grpprl; decodeParaSprms reads exactly that shape (istd, then sprms).
    const cbUpxPapx = dv.getUint16(p, true);
    const upxPapx = table.subarray(fc + p + 2, fc + p + 2 + cbUpxPapx);
    // a Word 6 style's autonumbering (its ANLD, or an outline level of the section's OLST) is a list
    const pap = p + 2 + cbUpxPapx <= std + cbStd && cbUpxPapx >= 2 ? decodeParaSprms(ww6 ? Uint8Array.from([...upxPapx.subarray(0, 2), ...grpprl6to8(upxPapx.subarray(2), ww6.num)]) : upxPapx) : {};
    p += 2 + cbUpxPapx;
    if (cbUpxPapx % 2) p++;
    if (p + 2 > std + cbStd) { raw.set(istd, { istdBase, chp: {}, pap, name, stk, sti }); continue; }
    const cbUpxChpx = dv.getUint16(p, true);
    const chpxStart = p + 2;
    const chp = chpxStart + cbUpxChpx <= std + cbStd ? decodeCharSprms(grpprl(table.subarray(fc + chpxStart, fc + chpxStart + cbUpxChpx)), fonts) : {};
    raw.set(istd, { istdBase, chp, pap, name, stk, sti });
  }
  const resolve = (istd: number, seen: Set<number>): StyleProps => {
    if (resolved.has(istd)) return resolved.get(istd)!;
    const r = raw.get(istd);
    if (!r || seen.has(istd)) return { chp: {}, pap: {} };
    seen.add(istd);
    const base = r.istdBase !== 0xfff && r.istdBase !== istd ? resolve(r.istdBase, seen) : { chp: {}, pap: {} };
    const merged: StyleProps = { chp: { ...base.chp, ...r.chp }, pap: { ...base.pap, ...r.pap }, name: r.name, stk: r.stk, sti: r.sti, istdBase: r.istdBase };
    resolved.set(istd, merged);
    return merged;
  };
  for (const istd of raw.keys()) resolve(istd, new Set());
  return resolved;
}

// Word 2 styles by stc: the CHP prefix and PAP sprms of each, over its base; built-in headings fill `headings`.
function word2StyleProps(wd: Uint8Array, stsh: { fc: number; lcb: number }, fonts: string[], ww6: Ww6Info, headings: Map<number, number>): Map<number, StyleProps> {
  const raw = ww2Styles(wd, stsh.fc, stsh.lcb, ww6.encoding);
  const out = new Map<number, StyleProps>();
  const resolve = (stc: number, depth: number): StyleProps => {
    const done = out.get(stc);
    const st = raw.get(stc);
    if (done || !st || depth > 10) return done ?? { chp: {}, pap: {} };
    const base = st.base !== undefined ? resolve(st.base, depth + 1) : { chp: {}, pap: {} };
    const chp = st.chp ? decodeCharSprms(grpprl6to8(chp2to6(st.chp)), fonts) : {};
    const pap = st.grpprl ? decodeParaSprms(Uint8Array.from([stc, 0, ...grpprl6to8(grpprl2to6(st.grpprl, sprmSize6))])) : {};
    delete pap.istd;
    const r: StyleProps = { chp: { ...(st.chp ? {} : base.chp), ...chp }, pap: { ...base.pap, ...pap }, name: st.name, stk: 1, sti: ww2HeadingLevel(stc) ?? (stc === 0 ? 0 : 0xffe) };
    out.set(stc, r);
    return r;
  };
  for (const stc of raw.keys()) {
    resolve(stc, 0);
    const h = ww2HeadingLevel(stc);
    if (h) headings.set(stc, h);
  }
  return out;
}

// A named style's look as CSS: its character formatting (as a delta from Normal) and paragraph formatting.
function styleCssOf(chp: CharProps | undefined, pap: ParaProps): Record<string, string> {
  const out: Record<string, string> = {};
  if (chp?.b !== undefined) out["font-weight"] = chp.b ? "bold" : "normal";
  if (chp?.i !== undefined) out["font-style"] = chp.i ? "italic" : "normal";
  const deco = [chp?.u ? "underline" : "", chp?.strike ? "line-through" : ""].filter(Boolean).join(" ");
  if (deco) out["text-decoration"] = deco;
  if (chp?.sizeHalf) out["font-size"] = `${chp.sizeHalf / 2}pt`;
  if (chp?.color) out.color = chp.color;
  if (chp?.font) out["font-family"] = `'${chp.font.replace(/'/g, "")}'`;
  if (chp?.caps) out["text-transform"] = "uppercase";
  if (chp?.smallCaps) out["font-variant"] = "small-caps";
  const al = ["left", "center", "right", "justify"][pap.align ?? -1];
  if (al && al !== "left") out["text-align"] = al;
  const px = (tw: number) => `${Math.round(tw / 15)}px`;
  if (pap.indentTwips) out["margin-left"] = px(pap.indentTwips);
  if (pap.rightTw) out["margin-right"] = px(pap.rightTw);
  if (pap.firstLineTw) out["text-indent"] = px(pap.firstLineTw);
  if (pap.spaceBeforeTw) out["margin-top"] = px(pap.spaceBeforeTw);
  if (pap.spaceAfterTw) out["margin-bottom"] = px(pap.spaceAfterTw);
  if (pap.line?.dya) out["line-height"] = pap.line.mult ? String(Math.round((pap.line.dya / 240) * 100) / 100) : px(Math.abs(pap.line.dya));
  if (pap.shd) out["background-color"] = pap.shd;
  return out;
}

/** A source paragraph style the writer can write again: its sti, and its formatting as a delta from Normal. */
export interface DocParaStyle { sti: number; chp: CharProps; pap: ParaProps }

/** The source's named paragraph styles (not Normal, not headings), by name. */
export function docParaStyles(bytes: Uint8Array): Map<string, DocParaStyle> {
  const out = new Map<string, DocParaStyle>();
  try {
    const cfb = readCfb(bytes);
    const wd = cfb.get("WordDocument");
    if (!wd) return out;
    const fib = parseFib(wd);
    const table = cfb.get(fib.tableStream);
    if (!table || fib.ww6) return out;
    const sttb = fib.fc(FC.sttbfffn), stsh = fib.fc(FC.stshf);
    const styles = parseStyleChps(table, stsh.fc, stsh.lcb, parseFontTable(table, sttb.fc, sttb.lcb));
    const normal = styles.get(0)?.chp ?? {};
    for (const [istd, st] of styles) {
      if (istd === 0 || st.stk !== 1 || !st.name || (st.sti! >= 1 && st.sti! <= 9) || out.has(st.name)) continue;
      const chp: CharProps = {};
      for (const k of STYLE_CHP_KEYS) if (st.chp[k] !== undefined && st.chp[k] !== normal[k]) (chp as Record<string, unknown>)[k] = st.chp[k];
      out.set(st.name, { sti: st.sti!, chp, pap: st.pap });
    }
  } catch {
    // an unreadable stylesheet keeps no named styles
  }
  return out;
}
const STYLE_CHP_KEYS = ["b", "i", "u", "strike", "sizeHalf", "color", "font", "highlight", "caps", "smallCaps", "iss", "vanish", "dstrike", "kul", "dxaSpace", "shd"] as const;

// Parse one SEPX (section properties) at fcSepx into richdoc page geometry (undefined if it
// declares nothing recognisable). Exported for unit testing of the margin resolution.
// A SEPX's sprms (cb, then the grpprl), in Word 97 form.
function sepxSprms(wd: Uint8Array, fcSepx: number, ww6?: Ww6Info): Uint8Array | undefined {
  if (fcSepx === 0xffffffff || fcSepx + 2 > wd.length) return undefined;
  if (ww6?.word2) return grpprl6to8(grpprl2to6(wd.subarray(fcSepx + 1, fcSepx + 1 + wd[fcSepx]!), sprmSize6)); // a one-byte count
  const cb = wd[fcSepx]! | (wd[fcSepx + 1]! << 8);
  const g = wd.subarray(fcSepx + 2, fcSepx + 2 + cb);
  return ww6 ? grpprl6to8(g) : g;
}

// Footnote / endnote restart, start and number format sprms of a section.
const NOTE_SEPRMS = new Set([0x303c, 0x503f, 0x5040, 0x303e, 0x5041, 0x5042]); // [MS-DOC] 2.6.4
/** The source's first-section note numbering sprms (restart, start, format), as stored. */
export function docNoteSprms(bytes: Uint8Array): Uint8Array | undefined {
  try {
    const cfb = readCfb(bytes);
    const wd = cfb.get("WordDocument");
    if (!wd) return undefined;
    const fib = parseFib(wd);
    const table = cfb.get(fib.tableStream);
    const sed = fib.fc(FC.plcfSed);
    if (!table || fib.ww6 || sed.lcb < 16) return undefined;
    const n = Math.floor((sed.lcb - 4) / 16);
    const fcSepx = new DataView(table.buffer, table.byteOffset).getUint32(sed.fc + 4 * (n + 1) + 2, true);
    const g = sepxSprms(wd, fcSepx);
    if (!g) return undefined;
    const out: number[] = [];
    for (let i = 0; i + 2 <= g.length;) {
      const op = g[i]! | (g[i + 1]! << 8);
      const spra = (op >> 13) & 7;
      const len = spra === 6 ? g[i + 2]! + 1 : [1, 1, 2, 4, 2, 2, 0, 3][spra]!;
      if (NOTE_SEPRMS.has(op)) out.push(...g.subarray(i, i + 2 + len));
      i += 2 + len;
    }
    return out.length ? Uint8Array.from(out) : undefined;
  } catch {
    return undefined;
  }
}

export function parseSepx(wd: Uint8Array, fcSepx: number, ww6?: Ww6Info): PageGeometry | undefined {
  const g = sepxSprms(wd, fcSepx, ww6);
  if (!g) return undefined;
  const gdv = new DataView(g.buffer, g.byteOffset, g.byteLength);
  const px = (tw: number) => Math.round(tw / 15);
  const page: PageGeometry = { widthPx: 816, heightPx: 1056, margin: { top: 96, right: 96, bottom: 96, left: 96 } };
  let any = false;
  let i = 0;
  // Word stores the top/bottom margin as signed twips; a NEGATIVE value means the margin is
  // measured to the header/footer, so the effective body margin is the header/footer distance.
  // The binding gutter (dzaGutter) adds to the left margin. Collect these, resolve after the loop.
  let topTw = 1440, bottomTw = 1440, leftTw = 1440, gutterTw = 0, hdrTopTw = 720, ftrBottomTw = 720, evenly = true;
  const hdrSet = { top: false, bottom: false };
  const colW: number[] = [], colS: number[] = [];
  while (i + 2 <= g.length) {
    const op = gdv.getUint16(i, true);
    i += 2;
    const spra = (op >> 13) & 7;
    const len = spra === 6 ? g[i++] : [1, 1, 2, 4, 2, 2, 0, 3][spra];
    const start = i;
    i += len;
    const u16 = () => g[start] | (g[start + 1] << 8);
    if (op === 0xb01f) { page.widthPx = px(u16()); any = true; }
    else if (op === 0xb020) { page.heightPx = px(u16()); any = true; }
    else if (op === 0xb021) { leftTw = u16(); any = true; }
    else if (op === 0xb022) page.margin.right = px(u16());
    else if (op === 0x9023) topTw = gdv.getInt16(start, true);
    else if (op === 0x9024) bottomTw = gdv.getInt16(start, true);
    else if (op === 0xb025) gutterTw = u16(); // sprmSDzaGutter: binding space added to the left
    else if (op === 0xb017) { hdrTopTw = u16(); hdrSet.top = true; } // sprmSDyaHdrTop: header distance from the top edge
    else if (op === 0xb018) { ftrBottomTw = u16(); hdrSet.bottom = true; } // sprmSDyaHdrBottom: footer distance from the bottom
    else if (op === 0x500b) { page.columns = u16() + 1; any = true; }
    else if (op === 0x900c) page.columnGapPx = px(u16());
    else if (op === 0x5033 || op === 0x5453) { const v = u16(); if (v === 1 || v === 3 || v === 5) { page.vertical = true; any = true; } } // sprmSTextFlow (0x5453: older richdoc output)
    else if (op === 0x3228) { if (g[start] !== 0) { page.rtl = true; any = true; } } // sprmSFBiDi
    else if (op === 0x5228) { if (u16() !== 0) { page.rtl = true; any = true; } } // older richdoc output
    else if (op === 0x3009) { const b = g[start]!; if (b === 0 || b === 3 || b === 4) { page.start = b === 0 ? "continuous" : b === 3 ? "evenPage" : "oddPage"; any = true; } } // sprmSBkc
    else if (op === 0x3019) { if (g[start]) { page.colSep = true; any = true; } } // sprmSLBetween
    else if (op === 0x3005) evenly = g[start] !== 0; // sprmSFEvenlySpaced
    else if (op === 0xf203 || op === 0xf204) { // sprmSDxaColWidth / sprmSDxaColSpacing: iCol, dxa
      const k = g[start]!, v = g[start + 1]! | (g[start + 2]! << 8);
      if (k < 44) (op === 0xf203 ? colW : colS)[k] = px(v);
    }
  }
  page.margin.top = px(topTw < 0 ? hdrTopTw : topTw);
  page.margin.bottom = px(bottomTw < 0 ? ftrBottomTw : bottomTw);
  page.margin.left = px(leftTw);
  if (gutterTw > 0) page.gutter = px(gutterTw);
  if (hdrSet.top) page.headerFromPx = px(hdrTopTw);
  if (hdrSet.bottom) page.footerFromPx = px(ftrBottomTw);
  const n = page.columns ?? 1;
  if (!evenly && n > 1 && colW.length === n && colW.every((w) => w > 0)) {
    page.colWidths = colW;
    page.colSpaces = Array.from({ length: n - 1 }, (_, k) => colS[k] ?? page.columnGapPx ?? 36);
  }
  if (n < 2) delete page.colSep;
  return any ? page : undefined;
}

// Parse every section from the PlcfSed: its end CP and its geometry. A single-section document
// yields one entry; a multi-section one yields a geometry per section, in document order.
// sprmSFTitlePage in a SEPX: the section's first page uses the first-page header/footer.
function sepxTitlePage(wd: Uint8Array, fcSepx: number, ww6?: Ww6Info): boolean {
  const g = sepxSprms(wd, fcSepx, ww6);
  if (!g) return false;
  for (let i = 0; i + 2 <= g.length;) {
    const op = g[i]! | (g[i + 1]! << 8);
    i += 2;
    const spra = (op >> 13) & 7;
    const len = spra === 6 ? g[i++]! : [1, 1, 2, 4, 2, 2, 0, 3][spra]!;
    if (op === 0x300a) return g[i] !== 0;
    i += len;
  }
  return false;
}

function parseSections(wd: Uint8Array, table: Uint8Array, fcSed: number, lcbSed: number, ww6?: Ww6Info): { endCp: number; geom?: PageGeometry; titlePage?: boolean }[] {
  if (ww6?.word2) return ww2Sections(wd, { fc: fcSed, lcb: lcbSed }).map(({ endCp }, k) => {
    const fcSepx = new DataView(wd.buffer, wd.byteOffset).getUint32(fcSed + (Math.floor((lcbSed - 4) / 10) + 1) * 4 + k * 6 + 2, true);
    return { endCp, geom: parseSepx(wd, fcSepx, ww6), titlePage: sepxTitlePage(wd, fcSepx, ww6) };
  });
  if (lcbSed < 16 || fcSed + lcbSed > table.length) return [];
  const nSed = Math.floor((lcbSed - 4) / 16); // PLCF: 4*(n+1) CPs + 12*n Sed = 16n+4
  const sedBase = 4 * (nSed + 1);
  const sdv = new DataView(table.buffer, table.byteOffset + fcSed, lcbSed);
  const out: { endCp: number; geom?: PageGeometry; titlePage?: boolean }[] = [];
  for (let k = 0; k < nSed; k++) {
    const endCp = sdv.getUint32((k + 1) * 4, true);
    const fcSepx = sdv.getUint32(sedBase + k * 12 + 2, true); // Sed: fn(2) then fcSepx(4)
    out.push({ endCp, geom: parseSepx(wd, fcSepx, ww6), titlePage: sepxTitlePage(wd, fcSepx, ww6) });
  }
  return out;
}

// PageGeometry -> the engine's SecGeom JSON carried on a section-boundary paragraph.
function secGeomJson(g: PageGeometry): string {
  const s: Record<string, unknown> = { w: g.widthPx, h: g.heightPx, mt: g.margin.top, mr: g.margin.right, mb: g.margin.bottom, ml: g.margin.left };
  if (g.columns) { s.cols = g.columns; s.colGap = g.columnGapPx; }
  if (g.vertical) s.vertical = true;
  if (g.rtl) s.rtl = true;
  for (const k of ["start", "colSep", "colWidths", "colSpaces", "gutter"] as const) if (g[k] != null) s[k] = g[k];
  if (g.headerFromPx != null) s.hdrDist = g.headerFromPx;
  if (g.footerFromPx != null) s.ftrDist = g.footerFromPx;
  return JSON.stringify(s);
}

// Read a PLCF's CPs: (lcb-4)/(4+dataSize) elements, so n+1 CPs of 4 bytes each. Footnote/
// endnote ref PLCFs carry a 2-byte FRD per element; the text PLCFs carry none.
function readPlcfCps(table: Uint8Array, fc: number, lcb: number, dataSize: number): number[] {
  if (lcb < 8 || fc + lcb > table.length) return [];
  const dv = new DataView(table.buffer, table.byteOffset + fc, lcb);
  const n = Math.floor((lcb - 4) / (4 + dataSize));
  const cps: number[] = [];
  for (let k = 0; k <= n; k++) cps.push(dv.getUint32(k * 4, true));
  return cps;
}

// Render one note's subdocument text (a CP range in `full`) into note-body HTML: strip the
// leading auto-number ref char (0x02) and its tab, split on paragraph marks, and carry each
// character's run styling. Produces one <p> per paragraph, matching the editor's note bands.
function renderNoteBody(
  full: string,
  start: number,
  end: number,
  cpToFc: (cp: number) => number,
  charSpans: Span<CharProps>[],
  imageAt: (offset: number) => string | null = () => null,
  styleChpAt: (cp: number) => CharProps | undefined = () => undefined,
  paraAt: (cp: number) => ParaProps | undefined = () => undefined,
  listLabel: (ilfo: number, ilvl: number) => ListLabel | null = () => null,
  anchorHtml: (cp: number) => string = () => "",
  drawingAt?: (cp: number) => string, // a Word 6 drawing anchored at this CP
): string {
  const paras: string[] = [];
  // A table in the story (a header laid out in cells): rows of cells of paragraphs.
  let rows: string[][] = [];
  let cells: string[] = [];
  let cellParas: string[] = [];
  const flushTable = () => {
    if (!rows.length) return;
    paras.push(`<table style="border-collapse:collapse">${rows.map((r) => `<tr>${r.map((c) => `<td style="padding:2px 6px">${c || "<br>"}</td>`).join("")}</tr>`).join("")}</table>`);
    rows = [];
  };
  let runHtml = "";
  let curStyle: string | null = null;
  let curText = "";
  const flushRun = () => {
    if (!curText) return;
    const body = esc(curText).replace(/\n/g, "<br>");
    runHtml += wrapRun(curStyle, body);
    curText = "";
  };
  const flushPara = (cp = -1) => {
    flushRun();
    const pp = cp >= 0 ? paraAt(cp) : undefined;
    if (pp?.inTable) {
      const c = full.charCodeAt(cp);
      if (pp.ttp) { if (runHtml || cellParas.length) cells.push(cellParas.join("") + (cellParas.length ? `<p>${runHtml || "<br>"}</p>` : runHtml)); rows.push(cells); cells = []; }
      else if (c === PARA) cellParas.push(`<p>${runHtml || "<br>"}</p>`);
      else cells.push(cellParas.length ? cellParas.join("") + `<p>${runHtml || "<br>"}</p>` : runHtml);
      if (!(c === PARA && !pp.ttp)) cellParas = [];
    } else {
      flushTable();
      // A list paragraph in a note or text box: its marker inline, its list kept for the writer.
      const label = pp?.ilfo && pp.ilfo > 0 ? listLabel(pp.ilfo, pp.ilvl ?? 0) : null;
      const fa = pp?.frame ? ` data-doc-frame="${bytesToBase64(Uint8Array.from(pp.frame))}"` : "";
      if (label && pp?.ilfo) paras.push(`<p data-doc-ilfo="${pp.ilfo}" data-doc-ilvl="${pp.ilvl ?? 0}"${fa}><span class="doc-numlabel" contenteditable="false">${esc(label.text)}${label.follow === 2 ? "" : " "}</span>${runHtml}</p>`);
      else paras.push(`<p${fa}>${runHtml || "<br>"}</p>`);
    }
    runHtml = "";
    curStyle = null;
  };
  let leadStripped = false; // the leading 0x02 + optional tab is the auto-number, not body text
  let inFieldInstr = false; // between a field begin (0x13) and separator (0x14): hidden field code
  let instr = "";
  let suppressResult = false; // drop a live field's cached result (a docx-field span replaces it)
  let skipLeadField = false; // drop a framed page-number field that leads the story (out of flow)
  let swallowTab = false; // drop the tab right after that framed field
  let fieldClose = ""; // close tag for an open info-field span (DATE/TIME/AUTHOR/FILENAME)
  let pendingOle: PendingOle | null = null; // an embedded object field being read
  for (let cp = start; cp < end && cp < full.length; cp++) {
    const c = full.charCodeAt(cp);
    const drawn = drawingAt?.(cp);
    if (drawn) { flushRun(); runHtml += drawn; }
    if (!leadStripped) {
      if (c === 0x02) continue;
      if (c === 0x09) { leadStripped = true; continue; }
      leadStripped = true;
    }
    if (c === 0x08) {
      const carried = anchorHtml(cp); // a drawn shape kept as a marker
      if (carried) { flushRun(); runHtml += carried; continue; }
      // A drawn-frame anchor. When it leads a header/footer story, Word positions the framed content
      // (typically a page number) out of flow; if a field follows immediately, drop it so it does not
      // duplicate the inline running text (e.g. MULTINAT's footer page number showing twice).
      if (paras.length === 0 && !runHtml && !curText && full.charCodeAt(cp + 1) === 0x13) skipLeadField = true;
      continue;
    }
    // Field codes: drop the markers and hidden instruction. A PAGE / NUMPAGES field (common in a
    // running footer) becomes a live field span the engine fills; other fields keep their cached
    // result (so an EMBED field doesn't print "EMBED Word.Picture").
    if (c === 0x13) { inFieldInstr = true; instr = ""; suppressResult = false; continue; }
    if (c === 0x14) {
      inFieldInstr = false;
      const k = fieldKind(instr);
      const sep = lookup(charSpans, cpToFc(cp));
      if (sep?.ole && sep.picOffset !== undefined && /^\s*EMBED\b/i.test(instr) && !skipLeadField) {
        flushRun();
        pendingOle = { instr, id: sep.picOffset >>> 0, pics: [] };
        suppressResult = true;
      } else if (skipLeadField) suppressResult = true; // the framed lead field: drop its result outright
      else if (k === "PAGE" || k === "NUMPAGES") {
        flushRun();
        runHtml += `<span class="docx-field" data-field="${k}"${fmtAttr(instr)} contenteditable="false"></span>`;
        suppressResult = true;
      }
      else if (isInfoField(k)) {
        flushRun();
        // Carry the instruction's formatting switch. A bare " TIME " leaves the format to
        // the reader, and at least one major one then renders it as a date.
        const fmt = fieldSwitches(instr);
        const fa = fmt ? ` data-field-fmt="${esc(fmt).replace(/"/g, "&quot;")}"` : "";
        runHtml += `<span class="docx-field" data-field="${k}"${fa} contenteditable="false">`;
        fieldClose = "</span>";
      } // keep the cached snapshot inside the span
      continue;
    }
    if (c === 0x15 && pendingOle) { runHtml += oleHtml(pendingOle, oleCtx.math); pendingOle = null; suppressResult = false; continue; }
    if (c === 0x15) { flushRun(); runHtml += fieldClose; fieldClose = ""; suppressResult = false; if (skipLeadField) { skipLeadField = false; swallowTab = true; } continue; }
    if (inFieldInstr) { instr += full[cp]; continue; }
    if (pendingOle && (c === PARA || c === 0x07)) { runHtml += oleHtml(pendingOle, oleCtx.math); pendingOle = null; suppressResult = false; }
    if (pendingOle && c === 0x01) {
      const off = lookup(charSpans, cpToFc(cp))?.picOffset;
      const info = off !== undefined ? readPicf(oleCtx.data, off) : null;
      if (info) pendingOle.pics.push(info);
      continue;
    }
    if (suppressResult) continue;
    if (c === 0x01) {
      // A picture char (e.g. an embedded Word.Picture in this story): render its raster blip.
      const pp = lookup(charSpans, cpToFc(cp));
      const img = pp?.picOffset !== undefined && !pp.fData ? imageAt(pp.picOffset) : null;
      if (img) { flushRun(); runHtml += img; }
      continue;
    }
    if (c === PARA || (c === 0x07 && paraAt(cp)?.inTable)) { flushPara(cp); continue; }
    if (c === 0x07) { curText += "\t"; continue; } // a cell mark with no table info: keep cells apart
    if (c === 0x09) { if (swallowTab) { swallowTab = false; continue; } curText += "\t"; continue; }
    if (c === 0x0b) { curText += "\n"; continue; }
    if (c === 0x02 || c < 0x09) continue;
    // Merge the paragraph's named-style character formatting (base: e.g. the Footer style's font)
    // under the run's own props, so a footer/note run is not left with the bare serif default.
    const runChp = lookup(charSpans, cpToFc(cp));
    const sChp = styleChpAt(cp);
    const style = runStyle(sChp ? { ...sChp, ...runChp } : runChp) || null;
    if (style !== curStyle) { flushRun(); curStyle = style; }
    curText += full[cp];
  }
  if (curText || runHtml) flushPara();
  flushTable();
  while (paras.length > 1 && paras[paras.length - 1] === "<p><br></p>") paras.pop();
  return paras.join("") || "<p><br></p>";
}

// Parse one kind of note subdocument: match each reference CP in the main text to the note
// whose text span sits at the same ordinal in the text PLCF. Returns the notes plus a
// cp -> ref map so buildHtml can drop an inline reference marker at each ref position.
function parseNotes(
  full: string,
  fib: ReturnType<typeof parseFib>,
  table: Uint8Array,
  kind: "footnote" | "endnote",
  subStart: number,
  ccpSub: number,
  refIdx: number,
  txtIdx: number,
  cpToFc: (cp: number) => number,
  charSpans: Span<CharProps>[],
  refMap: Map<number, NoteRef>,
  imageAt: (offset: number) => string | null = () => null,
  paraAt: (cp: number) => ParaProps | undefined = () => undefined,
  listLabel: (ilfo: number, ilvl: number) => ListLabel | null = () => null,
): Note[] {
  if (ccpSub <= 0) return [];
  const ref = fib.fc(refIdx);
  const txt = fib.fc(txtIdx);
  const refCps = readPlcfCps(table, ref.fc, ref.lcb, 2); // n+1 CPs; last is a terminator
  const txtCps = readPlcfCps(table, txt.fc, txt.lcb, 0); // cNotes+2 CPs (spans + trailing mark)
  const cNotes = Math.max(0, Math.min(refCps.length - 1, txtCps.length - 2));
  const notes: Note[] = [];
  for (let i = 0; i < cNotes; i++) {
    const id = `${kind === "footnote" ? "fn" : "en"}${i + 1}`;
    refMap.set(refCps[i], { id, kind });
    notes.push({ id, kind, html: renderNoteBody(full, subStart + txtCps[i], subStart + txtCps[i + 1], cpToFc, charSpans, imageAt, undefined, paraAt, listLabel) });
  }
  return notes;
}

// Parse an (extended) Sttbf of double-byte strings, e.g. SttbfRMark revision author names.
function parseSttbStrings(table: Uint8Array, fc: number, lcb: number): string[] {
  if (lcb < 4) return [];
  const dv = new DataView(table.buffer, table.byteOffset + fc, lcb);
  const ext = dv.getUint16(0, true) === 0xffff;
  const cData = ext ? dv.getUint16(2, true) : dv.getUint16(0, true);
  const cbExtra = ext ? dv.getUint16(4, true) : dv.getUint16(2, true);
  let i = ext ? 6 : 4;
  const out: string[] = [];
  for (let k = 0; k < cData && i + 2 <= lcb; k++) {
    const cch = dv.getUint16(i, true);
    i += 2;
    let s = "";
    for (let j = 0; j < cch && i + 2 <= lcb; j++, i += 2) s += String.fromCharCode(dv.getUint16(i, true));
    i += cbExtra;
    out.push(s);
  }
  return out;
}

// Parse GrpXstAtnOwners: back-to-back Xst (cch u16 + UTF-16 chars) of comment author names.
function parseAtnOwners(table: Uint8Array, fc: number, lcb: number): string[] {
  const names: string[] = [];
  if (lcb < 2) return names;
  const dv = new DataView(table.buffer, table.byteOffset + fc, lcb);
  let i = 0;
  while (i + 2 <= lcb) {
    const cch = dv.getUint16(i, true);
    i += 2;
    let name = "";
    for (let j = 0; j < cch && i + 2 <= lcb; j++, i += 2) name += String.fromCharCode(dv.getUint16(i, true));
    names.push(name);
  }
  return names;
}

// Parse the comment (annotation) subdocument: PlcfandRef gives the 0x05 reference CPs in the
// main text plus a 30-byte ATRD each (ibst = author index); PlcfandTxt gives each comment's
// text span in the subdocument. Returns flat threads (Word 97 comments are unthreaded) plus a
// cp -> id map so buildHtml drops an inline reference marker at each anchor.
function parseComments(
  full: string,
  fib: ReturnType<typeof parseFib>,
  table: Uint8Array,
  subStart: number,
  cpToFc: (cp: number) => number,
  charSpans: Span<CharProps>[],
  refMap: Map<number, string>,
  /** Filled with each comment's id, in order, for the range tables. */
  idsOut: string[] = [],
): CommentThread[] {
  if (fib.ccpAtn <= 0) return [];
  const ref = fib.fc(FC.plcfandRef);
  const txt = fib.fc(FC.plcfandTxt);
  const w6 = fib.ww6 ? ww6Comments(table, ref, txt, fib.ww6.encoding) : null; // Word 6: 8-bit ATRDs
  const refCps = w6?.refCps ?? readPlcfCps(table, ref.fc, ref.lcb, 30);
  const txtCps = w6?.txtCps ?? readPlcfCps(table, txt.fc, txt.lcb, 0);
  const owners = parseAtnOwners(table, fib.fc(FC.grpXstAtnOwners).fc, fib.fc(FC.grpXstAtnOwners).lcb);
  const cAtn = Math.max(0, Math.min(refCps.length - 1, txtCps.length - 2));
  const atrdBase = ref.fc + refCps.length * 4;
  const extra = fib.fc(FC.atrdExtra); // Word 2002+: each comment's date
  const dv = new DataView(table.buffer, table.byteOffset, table.byteLength);
  const out: CommentThread[] = [];
  for (let i = 0; i < cAtn; i++) {
    const id = `dc${i + 1}`;
    idsOut.push(id);
    const ibst = w6 ? -1 : dv.getUint16(atrdBase + i * 30 + 20, true);
    refMap.set(refCps[i], id);
    const raw = renderNoteBody(full, subStart + txtCps[i], subStart + txtCps[i + 1], cpToFc, charSpans);
    const text = raw.replace(/<[^>]+>/g, "").trim(); // comment bodies are stored as plain text
    out.push({ id, author: w6?.authors[i] ?? owners[ibst] ?? "Author", date: extra.lcb >= (i + 1) * 18 ? dttmIso(table, extra.fc + i * 18) : "", text, reactions: [], paraId: id, replies: [], resolved: false });
  }
  return out;
}

// The header/footer subdocument (HDD) stores stories delimited by PlcfHdd: 6 footnote/endnote
// separator stories, then 6 per section [even header, odd header, even footer, odd footer,
// first header, first footer]. The primary header/footer are section 0's odd stories (index 7
// and 9). Returns their HTML (empty when the story is empty).
function parseHeaderFooter(
  full: string,
  fib: ReturnType<typeof parseFib>,
  table: Uint8Array,
  cpToFc: (cp: number) => number,
  charSpans: Span<CharProps>[],
  imageAt: (offset: number) => string | null = () => null,
  styleChpAt: (cp: number) => CharProps | undefined = () => undefined,
  paraAt: (cp: number) => ParaProps | undefined = () => undefined,
  hFloats: DocFloat[] = [],
  wd?: Uint8Array,
  slots?: [number, number][], // Word 6: each story's CP range, already in the Word 97 layout
  w6Draw?: Map<number, string>, // Word 6 header drawings as shape markup, by CP in the header document
): { header: string; footer: string; extra?: NonNullable<DocParts["hfExtra"]>; perSection?: { header: string; footer: string }[] } {
  const empty = { header: "", footer: "" };
  if (fib.ccpHdd <= 0) return empty;
  const hdd = fib.fc(FC.plcfHdd);
  if (!slots && hdd.lcb < 44) return empty; // need at least the 6 separators + section-0 header/footer
  const dv = new DataView(table.buffer, table.byteOffset + hdd.fc, hdd.lcb);
  const n = slots ? slots.length + 1 : Math.floor(hdd.lcb / 4);
  const cp = (k: number) => (k < n ? dv.getUint32(k * 4, true) : dv.getUint32((n - 1) * 4, true));
  const range = (i: number): [number, number] => (slots ? slots[i] ?? [0, 0] : [cp(i), cp(i + 1)]);
  const base = fib.ccpText + fib.ccpFtn;
  // Header text boxes pair positionally with the 0x08 anchors across the header subdocument.
  const hBoxes = parseBoxStories(full, fib, table, fib.ccpText + fib.ccpFtn + fib.ccpHdd + fib.ccpAtn + fib.ccpEdn + fib.ccpTxbx, fib.ccpHdrTxbx, FC.plcfHdrtxbxTxt, cpToFc, charSpans, imageAt, paraAt);
  // Drawings of the header part, keyed by CP within it: plain shapes ride as markers, text
  // boxes keep their shape so they save in place.
  const hShapes = parseShapes(table, fib, 1, wd);
  const usedH = new Set<number>(); // header boxes already placed as shapes
  const anchorsBefore = (end: number) => { let k = 0; for (let c = base; c < end; c++) if (full.charCodeAt(c) === 0x08) k++; return k; };
  const plainAt = (c: number) => {
    // a floating picture of the header part, as in the body
    const pics = hFloats.filter((f) => f.cp === c - base).map(floatImg).join("");
    const sh = hShapes.get(c - base);
    // a single text box: a shape with its text, floating where it was
    const n = sh?.txid ? (sh.txid >>> 16) - 1 : -1;
    if (sh?.raw && !pics && !sh.pics && sh.txids.length === 1 && hBoxes[n] != null && !usedH.has(n)) {
      const box = docShapeHtml(sh.raw, { z: sh.z ?? 1, colW: 624, text: hBoxes[n] });
      if (box) { usedH.add(n); return box; }
    }
    if (!sh?.raw || sh.txids.length || pics) return pics;
    // a single shape is edited as in the body; others ride as markers
    return (!sh.pics && docShapeHtml(sh.raw, { z: sh.z ?? 1, colW: 624 })) || `<span class="doc-shape" data-doc-shape="${bytesToBase64(sh.raw)}" contenteditable="false"></span>`;
  };
  const story = (i: number) => {
    const [ra, rb] = range(i);
    if (rb <= ra) return "";
    const a = base + ra, b = base + rb;
    usedH.clear(); // a story may be rendered more than once
    let h = renderNoteBody(full, a, b, cpToFc, charSpans, imageAt, styleChpAt, paraAt, undefined, plainAt, w6Draw?.size ? (c) => w6Draw.get(c - base) ?? "" : undefined);
    if (hBoxes.length) {
      let k = anchorsBefore(a);
      for (let c = a; c < b; c++) {
        if (full.charCodeAt(c) !== 0x08) continue;
        const sh = hShapes.get(c - base);
        if (!sh) { if (hBoxes[k]) h += `<div class="docx-textbox">${hBoxes[k]}</div>`; }
        else if (!sh.txids.some((t) => usedH.has((t >>> 16) - 1))) {
          const own = sh.txids.map((t) => (t >>> 16) - 1).filter((n) => hBoxes[n] != null);
          const whole = !!sh.raw && own.length === sh.txids.length;
          own.forEach((n, i) => {
            const attr = whole && i === 0 ? `${sh.txid ? "" : ` data-doc-group="${own.length}"`} data-doc-shape="${bytesToBase64(sh.raw!)}"` : "";
            h += `<div class="docx-textbox"${attr}>${hBoxes[n]}</div>`;
          });
        }
        k++;
      }
    }
    return h;
  };
  const clean = (h: string) => (h === "<p><br></p>" ? "" : h);
  // Each section has its own 6 stories after the 6 note separators: [evenHdr, oddHdr, evenFtr,
  // oddFtr, firstHdr, firstFtr]. The cover section's footer is often just a page number while a
  // later section carries the real running footer, so pick the section story with the most text.
  // Letters weigh most; a story of only digits (a bare page number) still beats an empty one.
  const letters = (h: string) => { const t = h.replace(/<[^>]+>/g, ""); return t.replace(/[^\p{L}]/gu, "").length * 1000 + t.replace(/\s/g, "").length + (h.match(/<img |class="doc-(?:pic|ole)"|class="docx-field"|data-doc-frame=/g)?.length ?? 0); };
  const sections = Math.max(1, Math.floor((n - 6) / 6));
  const pick = (slot: number): string => {
    let best = "";
    for (let s = 0; s < sections; s++) {
      const h = story(6 + s * 6 + slot);
      if (letters(h) > letters(best)) best = h;
    }
    return best;
  };
  const extra = { evenHeader: clean(pick(0)), evenFooter: clean(pick(2)), firstHeader: clean(pick(4)), firstFooter: clean(pick(5)) };
  const any = Object.values(extra).some(Boolean);
  // Each section's own header and footer; an empty story continues the previous section's.
  const perSection: { header: string; footer: string }[] = [];
  for (let sec = 0, h = "", f = ""; sec < sections; sec++) {
    const [ha, hb] = range(6 + sec * 6 + 1), [fa, fb] = range(6 + sec * 6 + 3);
    if (hb > ha) h = clean(story(6 + sec * 6 + 1));
    if (fb > fa) f = clean(story(6 + sec * 6 + 3));
    perSection.push({ header: h, footer: f });
  }
  const last = perSection[perSection.length - 1];
  // Several sections with headers of their own: the document's are the last section's.
  const own = perSection.length > 1 && perSection.some((x) => x.header !== last!.header || x.footer !== last!.footer);
  return own ? { header: last!.header, footer: last!.footer, extra: any ? extra : undefined, perSection } : { header: clean(pick(1)), footer: clean(pick(3)), extra: any ? extra : undefined };
}

// Parse the textbox subdocument: the story text of every drawn text box, sitting after the
// endnotes in CP order. PlcfTxbxTxt delimits each box (its FTXBXS-per-box CPs plus a trailing
// reserved sentinel, so real boxes = elements - 1). Returns each box's rendered HTML in the
// order Word stores them, which matches the order of the 0x08 drawn-object anchors in the main
// text; buildHtml pairs them positionally. Anchoring to the exact shape (via FSPA/SPID) is not
// modelled, so multiple boxes on one paragraph keep document order but not their float layout.
function parseTextboxes(
  full: string,
  fib: ReturnType<typeof parseFib>,
  table: Uint8Array,
  cpToFc: (cp: number) => number,
  charSpans: Span<CharProps>[],
  imageAt: (offset: number) => string | null = () => null,
  paraAt: (cp: number) => ParaProps | undefined = () => undefined,
  listLabel: (ilfo: number, ilvl: number) => ListLabel | null = () => null,
): string[] {
  const txbxStart = fib.ccpText + fib.ccpFtn + fib.ccpHdd + fib.ccpAtn + fib.ccpEdn;
  return parseBoxStories(full, fib, table, txbxStart, fib.ccpTxbx, FC.plcftxbxTxt, cpToFc, charSpans, imageAt, paraAt, listLabel);
}

function parseBoxStories(
  full: string,
  fib: ReturnType<typeof parseFib>,
  table: Uint8Array,
  start: number,
  ccp: number,
  plcIndex: number,
  cpToFc: (cp: number) => number,
  charSpans: Span<CharProps>[],
  imageAt: (offset: number) => string | null,
  paraAt: (cp: number) => ParaProps | undefined,
  listLabel: (ilfo: number, ilvl: number) => ListLabel | null = () => null,
): string[] {
  if (ccp <= 0) return [];
  const plc = fib.fc(plcIndex);
  const cps = readPlcfCps(table, plc.fc, plc.lcb, 22); // FTXBXS is 22 bytes per element
  const boxes: string[] = [];
  // Elements = cps.length - 1; the last element is the reserved sentinel, so drop it.
  for (let i = 0; i < cps.length - 2; i++) {
    const a = start + cps[i];
    const b = start + cps[i + 1];
    boxes.push(b > a ? renderNoteBody(full, a, b, cpToFc, charSpans, imageAt, undefined, paraAt, listLabel) : "");
  }
  return boxes;
}

// Raster image magic numbers we can surface as a browser <img> (Word metafiles, WMF/EMF, are
// not browser-renderable and are skipped).
const IMAGE_SIGS: { mime: string; sig: number[] }[] = [
  { mime: "image/png", sig: [0x89, 0x50, 0x4e, 0x47] },
  { mime: "image/jpeg", sig: [0xff, 0xd8, 0xff] },
  { mime: "image/gif", sig: [0x47, 0x49, 0x46, 0x38] },
  { mime: "image/bmp", sig: [0x42, 0x4d] },
];
function indexOfSig(buf: Uint8Array, sig: number[]): number {
  for (let i = 0; i + sig.length <= buf.length; i++) {
    let ok = true;
    for (let j = 0; j < sig.length; j++) if (buf[i + j] !== sig[j]) { ok = false; break; }
    if (ok) return i;
  }
  return -1;
}
// What a PICF (the Data-stream picture a 0x01 char points at) holds: its raw bytes, shown
// size in px, and the embedded blip, found through the inline OfficeArt shape that follows it.
interface PicInfo {
  raw: Uint8Array;
  w: number;
  h: number;
  blip?: { type: number; inst: number; data: Uint8Array };
  hr?: { color: string; shade: boolean }; // a horizontal-rule picture (fHorizRule)
}

// The shape container of a PICF: horizontal-rule flags, from its property tables.
function picShapeProps(data: Uint8Array, q: number, end: number, info: PicInfo): void {
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  if (q + 8 > end || dv.getUint16(q + 2, true) !== 0xf004) return;
  const cEnd = Math.min(end, q + 8 + dv.getUint32(q + 4, true));
  let fill: number | undefined, hrBits = 0;
  for (let o = q + 8; o + 8 <= cEnd;) {
    const type = dv.getUint16(o + 2, true), len = dv.getUint32(o + 4, true);
    if (type === 0xf00b || type === 0xf122) {
      const n = dv.getUint16(o, true) >> 4;
      let cx = o + 8 + n * 6; // complex values follow the table, in order
      for (let k = 0; k < n && o + 14 + k * 6 <= cEnd; k++) {
        const opid = dv.getUint16(o + 8 + k * 6, true), v = dv.getUint32(o + 10 + k * 6, true);
        const id = opid & 0x3fff;
        if (opid & 0x8000) {
          cx += v;
          continue;
        }
        if (id === 0x0181) fill = v;
        if (id === 0x03bf) hrBits = v;
      }
    }
    o += 8 + len;
  }
  // fHorizRule (bit 11) with its fUse bit (27); fNoshadeHR (bit 12) drops the etched look
  if ((hrBits & 0x08000800) === 0x08000800) {
    const c = fill ?? 0x808080;
    info.hr = { color: `#${[c & 0xff, (c >> 8) & 0xff, (c >> 16) & 0xff].map((x) => x.toString(16).padStart(2, "0")).join("")}`, shade: !(hrBits & 0x1000) };
  }
}
function readPicf(data: Uint8Array | undefined, offset: number): PicInfo | null {
  if (!data || offset < 0 || offset + 68 > data.length) return null;
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const lcb = dv.getUint32(offset, true);
  const cbHeader = dv.getUint16(offset + 4, true);
  if (lcb < 68 || cbHeader !== 68 || offset + lcb > data.length) return null;
  const end = offset + lcb;
  const mm = dv.getUint16(offset + 6, true);
  const g = (o: number) => dv.getInt16(offset + o, true);
  const mx = dv.getUint16(offset + 32, true) || 1000, my = dv.getUint16(offset + 34, true) || 1000;
  const w = Math.max(1, Math.round(((g(28) - g(36) - g(40)) * mx) / 1000 / 15));
  const h = Math.max(1, Math.round(((g(30) - g(38) - g(42)) * my) / 1000 / 15));
  const info: PicInfo = { raw: data.slice(offset, end), w, h };
  let q = offset + 68;
  if (mm === 0x66) q += 1 + data[q]!; // MM_SHAPEFILE: a picture name (cch + chars) first
  else if (mm !== 0x64) return info;
  picShapeProps(data, q, end, info);
  // The shape container, then its BSE records each holding the blip right after the FBSE.
  for (let n = 0; q + 8 <= end && n < 8; n++) {
    const type = dv.getUint16(q + 2, true), len = dv.getUint32(q + 4, true);
    if (type === 0xf007 && q + 8 + 36 <= end) {
      const b = q + 8 + 36 + data[q + 8 + 33]!;
      if (b + 8 <= end) {
        const bt = dv.getUint16(b + 2, true), inst = dv.getUint16(b, true) >> 4;
        const blen = Math.min(dv.getUint32(b + 4, true), end - b - 8);
        if (bt >= 0xf018 && bt <= 0xf117) info.blip = { type: bt, inst, data: data.subarray(b + 8, b + 8 + blen) };
      }
      break;
    }
    if (type < 0xf000) break;
    q += 8 + len;
  }
  return info;
}

// A DIB blip (no file header) as a .bmp data URL, so the browser can show it.
function dibToBmpUrl(dib: Uint8Array): string | null {
  if (dib.length < 40) return null;
  const dv = new DataView(dib.buffer, dib.byteOffset, dib.byteLength);
  const biSize = dv.getUint32(0, true);
  if (biSize < 12 || biSize > dib.length) return null;
  const bits = biSize === 12 ? dv.getUint16(10, true) : dv.getUint16(14, true);
  const comp = biSize >= 40 ? dv.getUint32(16, true) : 0;
  const used = biSize >= 40 ? dv.getUint32(32, true) : 0;
  const pal = (used || (bits <= 8 ? 1 << bits : 0)) * (biSize === 12 ? 3 : 4) + (biSize === 40 && comp === 3 ? 12 : 0);
  const out = new Uint8Array(14 + dib.length);
  const o = new DataView(out.buffer);
  out[0] = 0x42; out[1] = 0x4d;
  o.setUint32(2, out.length, true);
  o.setUint32(10, 14 + biSize + pal, true);
  out.set(dib, 14);
  return `data:image/bmp;base64,${bytesToBase64(out)}`;
}

// The HTML for a picture char. A PNG/JPEG shows as an <img>; anything else (a metafile, a
// linked or shape-only picture) as a sized placeholder. Both carry the PICF bytes so an
// untouched picture is written back as it was.
export function extractImageHtml(data: Uint8Array | undefined, offset: number): string | null {
  const info = readPicf(data, offset);
  if (!info) return legacyImageHtml(data, offset);
  const raw = bytesToBase64(info.raw);
  const url = picUrl(info);
  // A linked picture: shown from the copy stored with it, else as a box naming the file.
  const link = picfLink(info.raw);
  if (link !== null) {
    const shown = url ?? metafileUrl(info.blip);
    const src = shown ?? placeholderPictureUrl(link.split(/[\\/]/).pop() || link, info.w, info.h);
    return `<img src="${src}" data-doc-pic="${raw}" data-doc-size="${info.w},${info.h}" data-rdoc-link="${esc(link).replace(/"/g, "&quot;")}"${shown ? "" : ' data-rdoc-nodata="1"'} width="${info.w}" height="${info.h}">`;
  }
  // shown at the PICF's display size; data-doc-size tells the writer whether it was resized
  if (url) {
    const lk = lookHtml(url, picfLook(info.raw), info.w, info.h);
    return `<img src="${lk.src}" data-doc-pic="${raw}" data-doc-size="${info.w},${info.h}" width="${info.w}" height="${info.h}"${withStyle("", lk.css)}${lk.attrs}>`;
  }
  if (!info.blip && info.hr) {
    // drawn as a rule: etched (two-tone) unless set to a flat colour
    const line = info.hr.shade ? "border-top:1px solid #a0a0a0;border-bottom:1px solid #f4f4f4;background:#d8d8d8" : `background:${info.hr.color}`;
    const style = `display:inline-block;box-sizing:border-box;width:${info.w}px;height:${Math.max(2, info.h)}px;${line};vertical-align:middle`;
    return `<span class="doc-pic" data-doc-pic="${raw}" data-doc-hr="1" contenteditable="false" style="${style}"></span>`;
  }
  return picPlaceholder(raw, info.w, info.h, info.blip);
}

// A raster picture's data URL (PNG, JPEG, or a DIB as a .bmp), or null.
function picUrl(info: PicInfo): string | null {
  const t = info.blip?.type;
  if (t === 0xf01d || t === 0xf01e || t === undefined) {
    const region = t === undefined ? info.raw : info.blip!.data;
    for (const { mime, sig } of IMAGE_SIGS) {
      if (mime === "image/bmp") continue;
      const at = indexOfSig(region, sig);
      if (at >= 0) return `data:${mime};base64,${bytesToBase64(region.subarray(at))}`;
    }
  } else if (t === 0xf01f) {
    // DIB: one or two 16-byte uids (odd inst = two), a tag byte, then the bitmap.
    return dibToBmpUrl(info.blip!.data.subarray(info.blip!.inst & 1 ? 33 : 17));
  }
  return null;
}

// A metafile blip drawn as an SVG data URL, or null.
const metafileUrl = (blip: PicInfo["blip"]): string | null =>
  blip && (blip.type === 0xf01a || blip.type === 0xf01b) ? metafileBlipUrl(blip.type, blip.inst, blip.data) : null;

// A metafile blip drawn as SVG, as an <img> filling its box, or "" when it cannot be drawn.
function metafileImg(blip: PicInfo["blip"]): string {
  const url = metafileUrl(blip);
  return url ? `<img src="${url}" alt="" draggable="false" style="display:block;width:100%;height:100%">` : "";
}

// A picture the browser cannot draw: an empty box of the picture's size.
// A metafile picture shows its drawing inside the box; failing that, the box is dashed.
function picPlaceholder(raw: string, w: number, h: number, blip?: PicInfo["blip"]): string {
  const img = metafileImg(blip);
  const box = img ? "" : "border:1px dashed #9aa0a6;background:#f1f3f4;";
  const style = `display:inline-block;box-sizing:border-box;width:${w}px;height:${h}px;${box}vertical-align:bottom`;
  return `<span class="doc-pic" data-doc-pic="${raw}" contenteditable="false" style="${style}">${img}</span>`;
}

// The previous heuristic for a PICF without a readable header: the first raster magic in it.
function legacyImageHtml(data: Uint8Array | undefined, offset: number): string | null {
  if (!data || offset < 0 || offset + 4 > data.length) return null;
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const lcb = dv.getUint32(offset, true);
  const end = lcb >= 8 && offset + lcb <= data.length ? offset + lcb : data.length;
  const region = data.subarray(offset, end);
  for (const { mime, sig } of IMAGE_SIGS) {
    const at = indexOfSig(region, sig);
    if (at >= 0) return `<img src="data:${mime};base64,${bytesToBase64(region.subarray(at))}">`;
  }
  return legacyMetafileHtml(region);
}

// A Word 2 / Word 6 PICF whose picture is a Windows metafile (mm 7 or 8) after its header: drawn,
// and carried as a WMF blip so a save writes it as a Word 97 picture.
function legacyMetafileHtml(pic: Uint8Array): string | null {
  if (pic.length < 0x3a + 18) return null;
  const dv = new DataView(pic.buffer, pic.byteOffset, pic.byteLength);
  const cbHeader = dv.getUint16(4, true), mm = dv.getUint16(6, true);
  if ((mm !== 7 && mm !== 8) || cbHeader < 0x3a || cbHeader + 18 > pic.length) return null;
  const wmf = pic.subarray(cbHeader);
  if (dv.getUint16(cbHeader, true) > 2 || dv.getUint16(cbHeader + 2, true) !== 9) return null; // a METAHEADER
  const url = metafileToSvgUrl(wmf);
  if (!url) return null;
  const g = (o: number) => dv.getInt16(o, true);
  const mx = dv.getUint16(32, true) || 1000, my = dv.getUint16(34, true) || 1000;
  const w = Math.max(1, Math.round(((g(28) - g(36) - g(40)) * mx) / 1000 / 15));
  const h = Math.max(1, Math.round(((g(30) - g(38) - g(42)) * my) / 1000 / 15));
  // msofbtBlipWMF: uid, a 34-byte metafile header (uncompressed), then the metafile
  const rec = new Uint8Array(8 + 16 + 34 + wmf.length);
  const r = new DataView(rec.buffer);
  r.setUint16(0, 0x2160, true); r.setUint16(2, 0xf01b, true); r.setUint32(4, rec.length - 8, true);
  for (let k = 0; k < wmf.length; k++) rec[8 + (k % 16)] = (rec[8 + (k % 16)]! * 31 + wmf[k]!) & 0xff;
  r.setUint32(24, wmf.length, true);
  r.setInt32(36, w * 15, true); r.setInt32(40, h * 15, true); // rcBounds
  r.setInt32(44, w * 9525, true); r.setInt32(48, h * 9525, true); // ptSize in EMUs
  r.setUint32(52, wmf.length, true);
  rec[56] = 0xfe; rec[57] = 0xfe; // not compressed, no filter
  rec.set(wmf, 58);
  return `<img src="${url}" data-doc-blip="${bytesToBase64(rec)}" width="${w}" height="${h}">`;
}

// The OfficeArt blip store: each BSE record (0xF007) names an image whose bytes live in the delay
// stream (WordDocument) at foDelay. Returns a raster data URL per blip, indexed 1-based by pib
// (the order shapes reference them). Metafile blips (WMF/EMF) are skipped (not browser-raster).
function parseBlipStore(table: Uint8Array, wd: Uint8Array, recs: (Uint8Array | undefined)[] = []): (string | undefined)[] {
  const blips: (string | undefined)[] = [undefined]; // pib is 1-based; index 0 is unused
  recs.length = 0;
  recs.push(undefined);
  const tdv = new DataView(table.buffer, table.byteOffset, table.byteLength);
  const wdv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  for (let i = 0; i + 44 <= table.length; i++) {
    if (tdv.getUint16(i + 2, true) !== 0xf007) continue; // msofbtBSE
    if (tdv.getUint32(i + 4, true) < 36) continue;
    const btWin = table[i + 8];
    if (btWin < 2 || btWin > 8) continue; // blip type (EMF..TIFF); guards against false matches
    const size = tdv.getUint32(i + 8 + 20, true);
    const foDelay = tdv.getUint32(i + 8 + 28, true);
    let url: string | undefined;
    if (foDelay !== 0xffffffff && foDelay + 8 <= wd.length) {
      const brl = wdv.getUint32(foDelay + 4, true); // the blip record's own length bounds the data
      const end = Math.min(foDelay + 8 + (brl > 0 && brl < wd.length ? brl : size), wd.length);
      const region = wd.subarray(foDelay, end);
      for (const { mime, sig } of IMAGE_SIGS) {
        const at = indexOfSig(region, sig);
        if (at >= 0) { url = `data:${mime};base64,${bytesToBase64(region.subarray(at))}`; break; }
      }
      recs.push(wd.slice(foDelay, end));
    } else recs.push(undefined);
    blips.push(url);
  }
  return blips;
}

// Each shape id (spid) to its blip (pib, -1 for none), its object's storage (pictureId on an fOleShape) or linked file (pibName).
interface ShapePic { pib: number; ole?: number; link?: string; look?: PicLook }
function parseShapePibs(table: Uint8Array): Map<number, ShapePic> {
  const map = new Map<number, ShapePic>();
  const tdv = new DataView(table.buffer, table.byteOffset, table.byteLength);
  let lastSpid = -1, oleShape = false, fspFl = 0;
  for (let i = 0; i + 8 <= table.length; i++) {
    const rt = tdv.getUint16(i + 2, true);
    if (rt === 0xf00a && i + 16 <= table.length) { lastSpid = tdv.getUint32(i + 8, true); fspFl = tdv.getUint32(i + 12, true); oleShape = (fspFl & 0x10) !== 0; }
    else if (rt === 0xf00b) {
      const nProp = (tdv.getUint16(i, true) >> 4) & 0xfff;
      let p = i + 8, cx = i + 8 + nProp * 6;
      const sh: ShapePic = { pib: -1 };
      let flags = 0, name: string | undefined;
      const simple = new Map<number, number>();
      for (let q = 0; q < nProp && p + 6 <= table.length; q++) {
        const opid = tdv.getUint16(p, true), v = tdv.getUint32(p + 2, true), id = opid & 0x3fff;
        if (!(opid & 0x8000)) simple.set(id, v);
        if (id === 0x0104 && !(opid & 0x8000)) sh.pib = v;
        if (id === 0x010b) sh.ole = v;
        if (id === 0x0106) flags = v;
        if (opid & 0x8000) {
          if (id === 0x0105 && cx + v <= table.length) {
            name = "";
            for (let k = cx; k + 1 < cx + v; k += 2) { const c = tdv.getUint16(k, true); if (!c) break; name += String.fromCharCode(c); }
          }
          cx += v;
        }
        p += 6;
      }
      if (!oleShape) delete sh.ole;
      sh.look = lookOfProps(simple, fspFl);
      if (name !== undefined && (flags & 0x08 || sh.pib <= 0)) sh.link = name;
      if (lastSpid >= 0) { map.set(lastSpid, sh); lastSpid = -1; }
    }
  }
  return map;
}

// Parse the main document's floating drawings: each FSPA (26-byte shape anchor) gives a shape id and
// a page-relative rectangle in twips; resolving spid -> pib -> blip yields a positioned picture (a
// logo, banner or page watermark). Returns floats in px, on page 1 (cover-page graphics; anchoring to
// a specific later page is not modelled). Metafile and non-picture shapes are skipped.
function parseFloats(wd: Uint8Array, table: Uint8Array, fib: ReturnType<typeof parseFib>, part: 0 | 1 = 0, colW = 624, oleProg: (id: number) => string = () => ""): DocFloat[] {
  const spa = fib.fc(part ? FC.plcfspaHdr : FC.plcfspaMom);
  if (spa.lcb < 34 || (spa.lcb - 4) % 30 !== 0) return [];
  const recs: (Uint8Array | undefined)[] = [];
  const blips = parseBlipStore(table, wd, recs);
  const spidPib = parseShapePibs(table);
  if (blips.every((b) => !b) && ![...spidPib.values()].some((p) => p.ole !== undefined || p.link !== undefined)) return [];
  const dv = new DataView(table.buffer, table.byteOffset + spa.fc, spa.lcb);
  const n = (spa.lcb - 4) / 30; // FSPA is 26 bytes: lcb = 4*(n+1) + 26*n = 30n + 4
  const base = (n + 1) * 4;
  const px = (tw: number) => Math.round(tw / 15);
  const floats: DocFloat[] = [];
  for (let k = 0; k < n; k++) {
    const cp = dv.getUint32(k * 4, true); // the anchor CP (a 0x08 drawn-object char)
    const o = base + k * 26;
    const sh = spidPib.get(dv.getUint32(o, true));
    const pib = sh?.pib ?? -1;
    let img = pib > 0 ? blips[pib] : undefined;
    const xl = dv.getInt32(o + 4, true), yt = dv.getInt32(o + 8, true);
    const xr = dv.getInt32(o + 12, true), yb = dv.getInt32(o + 16, true);
    if (xr <= xl || yb <= yt) continue;
    let w = px(xr - xl), h = px(yb - yt), dx = px(xl), dy = px(yt);
    // Turned by 45 to 135 degrees (or 225 to 315), Word stores the anchor turned a quarter.
    const rot = sh?.look?.rot ?? 0;
    if ((rot >= 45 && rot < 135) || (rot >= 225 && rot < 315)) { dx += Math.round((w - h) / 2); dy += Math.round((h - w) / 2); [w, h] = [h, w]; }
    // An object or a linked picture: its preview drawn (a metafile too), else a box naming it.
    const more: Partial<DocFloat> = {};
    if (sh?.ole !== undefined || sh?.link !== undefined) {
      const rec = pib > 0 ? recs[pib] : undefined;
      if (rec) { more.blip = rec; img ??= blipRecUrl(rec) ?? undefined; }
      if (sh.ole !== undefined) { more.ole = sh.ole; more.prog = oleProg(sh.ole); }
      if (sh.link !== undefined) { more.link = sh.link; if (!img) more.nodata = true; }
      img ??= placeholderPictureUrl(sh.link?.split(/[\\/]/).pop() || more.prog || t("embeddedObject"), w, h);
    }
    if (!img) continue;
    if (sh?.look && sh.ole === undefined) more.look = sh.look;
    floats.push({ img, cp, dx, dy, w, h, xl, yt, fl: dv.getUint16(o + 20, true), colW, spid: dv.getUint32(o, true), ...more });
  }
  return floats;
}

// A carried picture shape whose blip is a metafile: drawn at its anchor rectangle, like a float.
function carriedPicSvg(raw: Uint8Array): string | null {
  const dv = new DataView(raw.buffer, raw.byteOffset, raw.byteLength);
  const at = 26 + 8 + dv.getUint32(26 + 4, true);
  if (at + 8 > raw.length) return null;
  const url = metafileBlipUrl(dv.getUint16(at + 2, true), dv.getUint16(at, true) >> 4, raw.subarray(at + 8, at + 8 + dv.getUint32(at + 4, true)));
  const x = dv.getInt32(4, true) / 15, y = dv.getInt32(8, true) / 15, w = (dv.getInt32(12, true) - dv.getInt32(4, true)) / 15, h = (dv.getInt32(16, true) - dv.getInt32(8, true)) / 15;
  if (!url || w <= 0 || h <= 0) return null;
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" preserveAspectRatio="none" aria-hidden="true" style="left:${x}px;top:${y}px;width:${w}px;height:${h}px"><image href="${url}" width="${w}" height="${h}" preserveAspectRatio="none"/></svg>`;
}

function catBytes(parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, x) => n + x.length, 0));
  let p = 0;
  for (const x of parts) { out.set(x, p); p += x.length; }
  return out;
}

/** A floating picture's layout from its FSPA flags: wr 1 no text beside, 3 no wrap (behind the
 *  text when fBelowText), 4 / 5 tight, else square; bx / by 0 margin, 1 page, 2 column or paragraph. */
export function floatLayout(fl: number, x: number, w: number, colW: number) {
  const wr = (fl >> 5) & 0xf;
  const wrap = wr === 1 ? "topbottom" : wr === 3 ? ((fl & 0x4000) !== 0 ? "behind" : "front") : wr === 4 || wr === 5 ? "tight" : "square";
  const mid = (x + w / 2) / (colW || 624);
  const align = wrap === "behind" || wrap === "front" ? "left" : mid > 0.66 ? "right" : mid > 0.34 ? "center" : "left";
  const bx = (fl >> 1) & 3, by = (fl >> 3) & 3;
  return { wrap, align, relh: bx === 1 ? "page" : "margin", relv: by === 1 ? "page" : by === 0 ? "margin" : "para" };
}

// A blip record (header included) as a URL the browser can show: a raster, or a metafile drawn as SVG.
function blipRecUrl(rec: Uint8Array): string | null {
  if (rec.length < 8) return null;
  const dv = new DataView(rec.buffer, rec.byteOffset, rec.byteLength);
  const type = dv.getUint16(2, true), inst = dv.getUint16(0, true) >> 4, data = rec.subarray(8, 8 + dv.getUint32(4, true));
  if (type === 0xf01a || type === 0xf01b) return metafileBlipUrl(type, inst, data);
  for (const { mime, sig } of IMAGE_SIGS) {
    const at = indexOfSig(data, sig);
    if (at >= 0) return `data:${mime};base64,${bytesToBase64(data.subarray(at))}`;
  }
  return null;
}

// A floating picture, in the layout vocabulary the image bar edits; data-doc-anchor keeps the
// stored anchor so a picture whose layout is untouched saves where it was.
function floatImg(f: DocFloat): string {
  const l = floatLayout(f.fl, f.dx, f.w, f.colW);
  const free = l.wrap === "behind" || l.wrap === "front";
  const pos = free ? ` data-rdoc-x="${f.dx}" data-rdoc-y="${f.dy}" data-rdoc-relh="${l.relh}" data-rdoc-relv="${l.relv}"` : "";
  const style = free ? ` style="left:${f.dx}px;top:${f.dy}px"` : "";
  const q = (v: string) => esc(v).replace(/"/g, "&quot;");
  let more = f.blip ? ` data-doc-blip="${bytesToBase64(f.blip)}"` : "";
  if (f.ole !== undefined) more += ` class="doc-ole" data-doc-ole="${f.ole}" data-doc-ole-instr="${q(f.instr ?? ` EMBED ${f.prog ?? ""} `)}" data-rdoc-ole="${q(f.prog ?? "")}" title="${q(f.prog ?? "")}" contenteditable="false"`;
  if (f.link !== undefined) more += ` data-rdoc-link="${q(f.link)}"${f.nodata ? ' data-rdoc-nodata="1"' : ""}`;
  const lk = lookHtml(f.img, f.look, f.w, f.h);
  const rot = f.look?.rot ?? 0;
  if ((rot >= 45 && rot < 135) || (rot >= 225 && rot < 315)) more += ' data-doc-turned="1"';
  return `<img src="${lk.src}" alt="" width="${f.w}" height="${f.h}" data-rdoc-wrap="${l.wrap}" data-rdoc-align="${l.align}"${pos} data-doc-anchor="${f.xl},${f.yt},${f.fl},${l.wrap},${l.align},${free ? `${f.dx},${f.dy}` : ","}"${more}${withStyle(style, lk.css)}${lk.attrs}>`;
}

/** A picture's src (cropped when its shape crops it) and its look's attributes and CSS. */
function lookHtml(url: string, look: PicLook | null | undefined, w: number, h: number): { src: string; attrs: string; css: string } {
  if (!look || !url.startsWith("data:image/")) return { src: url, attrs: "", css: "" };
  const pl = pictureLookAttrs(look.rot, look.flip, look.line);
  const src = look.crop ? croppedUrl(url, look.crop, w, h) : url;
  return { src, attrs: pl.attrs + (look.crop ? ` data-rdoc-crop="${look.crop.join(",")}"` : ""), css: pl.css };
}

// Drawn shapes carried back unchanged, by anchor CP: the FSPA (26 bytes) plus the shape's
// OfficeArt container. Plain shapes (lines, rectangles, arrows: no picture, no text) and text
// boxes (txid set: the box's story is 1-based txid >> 16). part 1 = the header drawing.
// Every anchored drawing gets an entry: raw only when carried; txids lists the stories of the
// text boxes it holds (one for a box, several for a group), so anchors never take a wrong story.
interface CarriedShape { raw?: Uint8Array; txid?: number; txids: number[]; pics?: boolean; /** Its place in the drawing (later on top). */ z?: number; /** A Word 6 drawing, as shape markup. */ html?: string }
function parseShapes(table: Uint8Array, fib: ReturnType<typeof parseFib>, part: 0 | 1 = 0, wd?: Uint8Array): Map<number, CarriedShape> {
  const out = new Map<number, CarriedShape>();
  const spa = fib.fc(part ? FC.plcfspaHdr : FC.plcfspaMom);
  const dgg = fib.fc(FC.dggInfo);
  if (spa.lcb < 34 || (spa.lcb - 4) % 30 !== 0 || !dgg.lcb || dgg.fc + dgg.lcb > table.length) return out;
  const dv = new DataView(table.buffer, table.byteOffset, table.byteLength);
  const rec = (o: number) => ({ ver: dv.getUint16(o, true) & 0xf, type: dv.getUint16(o + 2, true), len: dv.getUint32(o + 4, true) });
  const end = dgg.fc + dgg.lcb;
  const bySpid = new Map<number, CarriedShape>();
  let order = 0;
  const firstSpid = (o: number, e: number): number => {
    for (let q = o; q + 8 <= e;) {
      const r = rec(q);
      if (r.type === 0xf00a) return dv.getUint32(q + 8, true);
      if (r.ver === 0xf) { const v = firstSpid(q + 8, q + 8 + r.len); if (v >= 0) return v; }
      q += 8 + r.len;
    }
    return -1;
  };
  // The blip records of the drawing group's store, by pib (1-based), embedded or in the delay stream.
  const blipRecs: (Uint8Array | undefined)[] = [undefined];
  {
    let q = dgg.fc;
    const dggEnd = q + 8 <= end && rec(q).type === 0xf000 ? q + 8 + rec(q).len : q;
    for (q += 8; q + 8 <= Math.min(dggEnd, end); q += 8 + rec(q).len) {
      if (rec(q).type !== 0xf001) continue;
      const sEnd = q + 8 + rec(q).len;
      for (let b = q + 8; b + 8 <= sEnd; b += 8 + rec(b).len) {
        const r = rec(b);
        let blip: Uint8Array | undefined;
        if (r.type === 0xf007 && r.len >= 36) {
          const cbName = table[b + 8 + 33]!;
          const inner = b + 8 + 36 + cbName;
          const foDelay = dv.getUint32(b + 8 + 28, true);
          if (inner + 8 <= b + 8 + r.len) blip = table.slice(inner, Math.min(b + 8 + r.len, inner + 8 + rec(inner).len));
          else if (wd && foDelay !== 0xffffffff && foDelay + 8 <= wd.length) {
            const len = new DataView(wd.buffer, wd.byteOffset).getUint32(foDelay + 4, true);
            if (foDelay + 8 + len <= wd.length) blip = wd.slice(foDelay, foDelay + 8 + len);
          }
        }
        blipRecs.push(blip);
      }
    }
  }
  // What a container holds: null when it points at an embedded object or a picture we cannot
  // carry, else the txid of its text, if any (-1 = a textbox record of a group), and its pictures.
  const scan = (o: number, e: number, top: boolean): { txid: number; pibs: number[] } | null => {
    let txid = 0;
    const pibs: number[] = [];
    for (let q = o; q + 8 <= e;) {
      const r = rec(q);
      if (q + 8 + r.len > e) return null;
      if (r.type === 0xf00d) txid = top && r.len >= 4 ? dv.getUint32(q + 8, true) : -1;
      if (r.type === 0xf00b || r.type === 0xf122) {
        const n = (dv.getUint16(q, true) >> 4) & 0xfff;
        for (let k = 0; k < n; k++) {
          const opid = dv.getUint16(q + 8 + k * 6, true);
          const id = opid & 0x3fff;
          if (id === 0x0104 || id === 0x0186) {
            // a picture (or picture fill) from the store: carried with its blip
            const pib = dv.getUint32(q + 10 + k * 6, true);
            if (opid & 0x8000 || !blipRecs[pib]) return null;
            if (!pibs.includes(pib)) pibs.push(pib);
          }
          if (id === 0x0105 || id === 0x010c) return null;
          if (id === 0x0080) txid = top ? dv.getUint32(q + 10 + k * 6, true) : -1; // lTxid
        }
      }
      if (r.ver === 0xf) {
        const inner = scan(q + 8, q + 8 + r.len, false);
        if (!inner) return null;
        if (inner.txid) txid = -1;
        for (const p of inner.pibs) if (!pibs.includes(p)) pibs.push(p);
      }
      q += 8 + r.len;
    }
    return { txid, pibs };
  };
  // The story ids of every text box in a container, in order.
  const allTxids = (o: number, e: number): number[] => {
    const ids: number[] = [];
    for (let q = o; q + 8 <= e;) {
      const r = rec(q);
      if (q + 8 + r.len > e) break;
      if (r.type === 0xf00d && r.len >= 4) { const t = dv.getUint32(q + 8, true); if (!ids.includes(t)) ids.push(t); }
      else if (r.type === 0xf00b) {
        const n = (dv.getUint16(q, true) >> 4) & 0xfff;
        for (let k = 0; k < n; k++) if ((dv.getUint16(q + 8 + k * 6, true) & 0x3fff) === 0x0080) { const t = dv.getUint32(q + 10 + k * 6, true); if (t && !ids.includes(t)) ids.push(t); }
      } else if (r.ver === 0xf) for (const t of allTxids(q + 8, q + 8 + r.len)) if (!ids.includes(t)) ids.push(t);
      q += 8 + r.len;
    }
    return ids;
  };
  let o = dgg.fc;
  if (o + 8 > end || rec(o).type !== 0xf000) return out;
  o += 8 + rec(o).len;
  while (o + 8 <= end) {
    // Each drawing is a dgglbl byte (0 = main document, 1 = headers) then its Dg container; tolerate a bare one.
    const bare = rec(o).type === 0xf002;
    const lbl = bare ? 0 : table[o]!;
    const at = bare ? o : o + 1;
    const dg = rec(at);
    if (dg.type !== 0xf002) break;
    const dgEnd = at + 8 + dg.len;
    if (lbl === part) {
      for (let q = at + 8; q + 8 <= dgEnd; q += 8 + rec(q).len) {
        if (rec(q).type !== 0xf003) continue;
        const gEnd = q + 8 + rec(q).len;
        let first = true;
        for (let c = q + 8; c + 8 <= gEnd; c += 8 + rec(c).len) {
          const r = rec(c);
          if (first) { first = false; continue; } // the group patriarch
          if (r.type !== 0xf004 && r.type !== 0xf003) continue;
          const cEnd = c + 8 + r.len;
          if (cEnd > gEnd) continue;
          const info = scan(c + 8, cEnd, r.type === 0xf004);
          const spid = firstSpid(c + 8, cEnd);
          if (spid < 0) continue;
          const txids = allTxids(c + 8, cEnd).filter((t) => (t & 0xffff) === 0); // a linked box after the first shows no story
          // Carried: a plain shape, a text box that is the first of its chain, or a group (its
          // boxes then save as one drawing with several stories).
          const single = info && info.txid >= 0 && (info.txid & 0xffff) === 0;
          const group = info && info.txid < 0 && r.type === 0xf003 && (txids.length > 0 || info.pibs.length > 0);
          // the blips its pictures show follow the container, in order of first use
          const blips = info ? info.pibs.map((p) => blipRecs[p]!) : [];
          const body = single || group ? catBytes([table.slice(c, cEnd), ...blips]) : undefined;
          bySpid.set(spid, { ...(body ? { raw: body } : {}), ...(single && info!.txid ? { txid: info!.txid } : {}), ...(blips.length ? { pics: true } : {}), txids, z: ++order });
        }
      }
    }
    o = dgEnd;
  }
  const n = (spa.lcb - 4) / 30;
  for (let k = 0; k < n; k++) {
    const cp = dv.getUint32(spa.fc + k * 4, true);
    const f = spa.fc + (n + 1) * 4 + k * 26;
    const c = bySpid.get(dv.getUint32(f, true));
    if (!c) continue;
    if (!c.raw) { out.set(cp, { txids: c.txids }); continue; }
    const raw = new Uint8Array(26 + c.raw.length);
    raw.set(table.subarray(f, f + 26), 0);
    raw.set(c.raw, 26);
    out.set(cp, { raw, txid: c.txid, txids: c.txids, pics: c.pics, z: c.z });
  }
  return out;
}

/** A source document's list definitions and font names, for the writer to carry them over. */
export interface ListSource {
  lists: DocLists;
  fonts: string[];
}

/** The source document's Dop (document properties), as stored. */
export function docDop(bytes: Uint8Array): Uint8Array | undefined {
  try {
    const cfb = readCfb(bytes);
    const wd = cfb.get("WordDocument");
    if (!wd) return undefined;
    const fib = parseFib(wd);
    const { fc, lcb } = fib.fc(FC.dop);
    const t = cfb.get(fib.tableStream);
    // a Word 6 Dop shares only the DopBase fields with Word 97's
    const n = fib.ww6 ? Math.min(lcb, 84) : lcb;
    return t && lcb && fc + lcb <= t.length ? t.slice(fc, fc + n) : undefined;
  } catch {
    return undefined;
  }
}

// nfc as the engine's number format tokens (9 and up, symbols and others, show as 1, 2, 3).
const NFC_FMT = ["decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter"];
/** Footnote / endnote number formats: the first section's sprmSNfcFtnRef / sprmSNfcEdnRef, else
 *  the Dop's nfcFtnRef / nfcEdnRef (bits 2-5 and 6-9 of the word at 0x36). */
export function docNoteFormats(bytes: Uint8Array): { footnote?: string; endnote?: string } | undefined {
  const dop = docDop(bytes);
  const w = dop && dop.length >= 0x38 ? dop[0x36]! | (dop[0x37]! << 8) : 0;
  const out = { footnote: NFC_FMT[(w >> 2) & 15], endnote: NFC_FMT[(w >> 6) & 15] };
  const g = docNoteSprms(bytes);
  for (let i = 0; g && i + 4 <= g.length; i += 4) {
    const op = g[i]! | (g[i + 1]! << 8), v = g[i + 2]! | (g[i + 3]! << 8);
    if (op === 0x5040) out.footnote = NFC_FMT[v];
    else if (op === 0x5042) out.endnote = NFC_FMT[v]; // sprmSNfcEdnRef
    else if ((op >> 13) === 1) i--; // a one-byte operand
  }
  return out.footnote !== "decimal" || out.endnote !== "decimal" ? out : undefined;
}

export function docListSource(bytes: Uint8Array): ListSource | undefined {
  try {
    const cfb = readCfb(bytes);
    const wd = cfb.get("WordDocument");
    if (!wd) return undefined;
    const fib = parseFib(wd);
    const table = cfb.get(fib.tableStream);
    if (!table) return undefined;
    const lists = parseDocLists(table, fib.fc(FC.plfLst), fib.fc(FC.plfLfo));
    const sttb = fib.fc(FC.sttbfffn);
    return lists ? { lists, fonts: parseFontTable(table, sttb.fc, sttb.lcb, fib.ww6) } : undefined;
  } catch {
    return undefined;
  }
}

/** The source's styles: resolved character props by istd (stc in Word 2), heading levels, and the
 *  font a style naming none takes (STSHI rgftcStandardChpStsh, else the first font). */
function sourceStyles(bytes: Uint8Array): { chps: Map<number, StyleProps>; levels: Map<number, number>; stdFont?: string } | undefined {
  const w2 = isWord2(bytes);
  const cfb = w2 ? new Map([["WordDocument", bytes]]) : readCfb(bytes);
  const wd = cfb.get("WordDocument");
  if (!wd) return undefined;
  const fib = parseFib(wd);
  const table = w2 ? wd : cfb.get(fib.tableStream);
  if (!table) return undefined;
  const sttb = fib.fc(FC.sttbfffn), stsh = fib.fc(FC.stshf);
  const fonts = parseFontTable(table, sttb.fc, sttb.lcb, fib.ww6);
  const levels = new Map<number, number>();
  const chps = w2 && fib.ww6 ? word2StyleProps(wd, stsh, fonts, fib.ww6, levels) : parseStyleChps(table, stsh.fc, stsh.lcb, fonts, fib.ww6);
  const cbStshi = !w2 && stsh.lcb >= 16 ? table[stsh.fc]! | (table[stsh.fc + 1]! << 8) : 0;
  const ftc = cbStshi >= 14 ? table[stsh.fc + 14]! | (table[stsh.fc + 15]! << 8) : 0;
  return { chps, levels: w2 ? levels : parseStyleHeadings(table, stsh.fc, stsh.lcb), stdFont: fonts[ftc] ?? fonts[0] };
}

// A CHP sets 10 pt when no style names a size ([MS-DOC] Chp hps default 20)
const DEFAULT_HPS = 20;

/** The source's Heading 1..9 styles, by level: size (half-points), font, bold and italic as resolved.
 *  A heading naming no size or font has Normal's. */
export function docHeadingStyles(bytes: Uint8Array): Map<number, { sizeHalf?: number; font?: string; b?: boolean; i?: boolean }> {
  const out = new Map<number, { sizeHalf?: number; font?: string; b?: boolean; i?: boolean }>();
  try {
    const st = sourceStyles(bytes);
    if (!st) return out;
    const normal = st.chps.get(0)?.chp;
    for (const [istd, sti] of st.levels) {
      const c = st.chps.get(istd)?.chp;
      if (c && !out.has(sti)) out.set(sti, { sizeHalf: c.sizeHalf ?? normal?.sizeHalf ?? DEFAULT_HPS, font: c.font ?? normal?.font ?? st.stdFont, b: c.b, i: c.i });
    }
  } catch {
    // an unreadable source keeps the default heading styles
  }
  return out;
}

/** The source's Normal size and font, which the writer's Normal takes over. */
export function docSourceNormal(bytes: Uint8Array): { sizeHalf: number; font?: string } | undefined {
  try {
    const st = sourceStyles(bytes);
    if (!st) return undefined;
    const c = st.chps.get(0)?.chp;
    return { sizeHalf: c?.sizeHalf ?? DEFAULT_HPS, font: c?.font ?? st.stdFont };
  } catch {
    return undefined;
  }
}

/** The source's default language id: the language most of its text is in (runs that set none
    count as the Normal style's), so list numbers in words and ordinals come out in it. */
export function docDefaultLang(bytes: Uint8Array): number | undefined {
  try {
    const cfb = readCfb(bytes);
    const wd = cfb.get("WordDocument");
    if (!wd) return undefined;
    const fib = parseFib(wd);
    const table = cfb.get(fib.tableStream);
    if (!table) return undefined;
    const stsh = fib.fc(FC.stshf);
    const c = parseStyleChps(table, stsh.fc, stsh.lcb, []).get(0)?.chp;
    const normal = c?.lid ?? c?.lid80;
    const weight = new Map<number, number>();
    const plc = fib.fc(FC.plcfBteChpx);
    for (const sp of fib.ww6 ? [] : readFkpSpans(wd, table, plc.fc, plc.lcb, false, (g) => decodeCharSprms(g))) {
      const lid = sp.props.lid ?? sp.props.lid80 ?? normal;
      if (lid && lid !== 0x400) weight.set(lid, (weight.get(lid) ?? 0) + sp.fcEnd - sp.fcStart);
    }
    let lid = normal && normal !== 0x400 ? normal : undefined; // 0x400: no proofing, not a language
    for (const [k, w] of weight) if (w > (lid ? weight.get(lid) ?? 0 : 0)) lid = k;
    return lid;
  } catch {
    return undefined;
  }
}

// An embedded OLE object (an EMBED field whose separator is marked fOle2) being read: its
// instruction, ObjectPool id and preview PICFs.
interface PendingOle { instr: string; id: number; pics: PicInfo[] }

// An embedded object as a doc-ole span: an equation shows its MathML, anything else a labelled box.
function oleHtml(o: PendingOle, oleMath: (id: number) => string | null): string {
  const pic = o.pics[0];
  const prog = o.instr.trim().split(/\s+/)[1] ?? "";
  const attrs = `class="doc-ole" data-doc-ole="${o.id}" data-doc-ole-instr="${esc(o.instr).replace(/"/g, "&quot;")}"${pic ? ` data-doc-pic="${bytesToBase64(pic.raw)}"` : ""} contenteditable="false"`;
  const math = oleMath(o.id);
  if (math) return `<span ${attrs} data-doc-ole-eq="1" title="${esc(prog)}"><span class="docx-eq" data-rdoc-eq contenteditable="false">${math}</span></span>`;
  // Anything else: its preview as a picture the bar sizes, the object kept as read.
  const w = pic?.w ?? 96, h = pic?.h ?? 32;
  const src = (pic && (picUrl(pic) ?? metafileUrl(pic.blip))) || placeholderPictureUrl(prog || t("embeddedObject"), w, h);
  return `<img ${attrs} src="${src}" alt="" title="${esc(prog)}" data-rdoc-ole="${esc(prog)}"${pic?.blip ? "" : ' data-rdoc-inline-only="ole"'} data-doc-size="${w},${h}" width="${w}" height="${h}">`;
}

// The file being read, for the stories (notes, headers, text boxes) that meet an embedded object.
const oleCtx: { data?: Uint8Array; math: (id: number) => string | null } = { math: () => null };

export function docToParts(bytes: Uint8Array): DocParts {
  try {
    return readParts(bytes);
  } finally {
    oleCtx.data = undefined;
    oleCtx.math = () => null;
  }
}

// Why bytes that are no compound file cannot be read as a .doc, in words for the user.
function notCfbError(b: Uint8Array): Error {
  const head = new TextDecoder("latin1").decode(b.subarray(0, 512)).replace(/^(\ufeff|\u00ef\u00bb\u00bf)/, "").trimStart();
  if (head.startsWith("{\\rtf")) return new Error("This file is an RTF document saved with a .doc name, not a binary Word document.");
  if (head.startsWith("<")) return new Error(/w:wordDocument|schemas\.microsoft\.com\/office\/word\/2003/.test(head) || /<\?mso-application[^>]*Word/.test(head)
    ? "This file is a Word 2003 XML document (WordprocessingML) saved with a .doc name, not a binary Word document."
    : "This file is an HTML or XML document saved with a .doc name, not a binary Word document.");
  if (b[0] === 0x50 && b[1] === 0x4b) return new Error("This file is a .docx (zip) document saved with a .doc name; open it as .docx.");
  if (b[0] === 0xff && head.startsWith("\xffWPC")) return new Error("This file is a WordPerfect document, not a Word document.");
  return new Error("This file is not a Word .doc document: it has no compound-file header.");
}

function readParts(bytes: Uint8Array): DocParts {
  // Word 1.x / 2.0 files are no compound file: the whole file is the WordDocument stream.
  const cfb = isWord2(bytes) ? new Map([["WordDocument", bytes]]) : isCfb(bytes) ? readCfb(bytes) : null;
  if (!cfb) throw notCfbError(bytes);
  const wd = cfb.get("WordDocument");
  if (!wd) throw new Error("This compound file holds no WordDocument stream: it is not a Word document.");
  // fEncrypted: the text and tables are encrypted (or XOR-obfuscated) with a password
  if (((wd[11] ?? 0) & 1) === 1) throw new Error(`This .doc is password-protected (${(wd[11]! & 0x80) ? "XOR-obfuscated" : "encrypted"}): richdoc cannot open encrypted documents. Remove the password in Word and save again.`);
  const fib = parseFib(wd);
  const ww6 = fib.ww6;
  const table = ww6 ? wd : cfb.get(fib.tableStream) ?? cfb.get("1Table") ?? cfb.get("0Table");
  if (!table) throw new Error(`This .doc is damaged or not a Word 97-2003 document (its table stream is missing; version ${wd[2]! | (wd[3]! << 8)}).`);

  const clx = fib.fc(FC.clx);
  const pieces = ww6 ? ww6Pieces(fib) : parsePieceTable(table, clx.fc, clx.lcb);
  let full = readPieceText(wd, pieces);

  // A damaged optional structure costs only what it describes, never the whole open.
  const sttb = fib.fc(FC.sttbfffn);
  const fonts = soft(() => parseFontTable(table, sttb.fc, sttb.lcb, ww6), []);
  let docLists = soft(() => parseDocLists(table, fib.fc(FC.plfLst), fib.fc(FC.plfLfo)), null);
  const bookmarks = parseBookmarks(table, fib.fc(FC.sttbfBkmk), fib.fc(FC.plcfBkf), fib.fc(FC.plcfBkl), ww6);
  const chpxPlc = fib.fc(FC.plcfBteChpx);
  const papxPlc = fib.fc(FC.plcfBtePapx);
  // Word 6 has no Data stream: pictures sit in WordDocument.
  const dataStream = ww6 ? wd : cfb.get("Data");
  const charSpans = soft(() => readFkpSpans(wd, table, chpxPlc.fc, chpxPlc.lcb, false, (g) => decodeCharSprms(g, fonts), undefined, ww6), []);
  const paraSpans = soft(() => readFkpSpans(wd, table, papxPlc.fc, papxPlc.lcb, true, decodeParaSprms, dataStream, ww6), []);
  const stshFc = fib.fc(FC.stshf);
  const headings = soft(() => (ww6?.word2 ? new Map<number, number>() : parseStyleHeadings(table, stshFc.fc, stshFc.lcb)), new Map<number, number>());
  const styleChps = soft(() => (ww6?.word2 ? word2StyleProps(wd, stshFc, fonts, ww6, headings) : parseStyleChps(table, stshFc.fc, stshFc.lcb, fonts, ww6)), new Map<number, StyleProps>());
  if (ww6?.word2) {
    // a CHPX holds the whole CHP prefix: drop what only repeats the Normal style
    const n = styleChps.get(0)?.chp;
    for (const sp of charSpans) for (const k of ["ftc", "font", "sizeHalf"] as const) if (n && sp.props[k] === n[k]) delete sp.props[k];
    // CR LF ends a paragraph: the mark moves to the LF (the paragraph run's last CP) and the CR
    // becomes a character nothing shows, keeping every CP in place
    full = full.replace(/\r\n/g, "\x00\r");
  }
  if (ww6 && !ww6.extChar && !ww6.word2) {
    // 8-bit Word 6 text is in its fonts' code page more often than in the FIB language's
    const enc = ww6TextEncoding(charSpans, styleChps.get(0)?.chp.ftc, fontCharsets6(table, sttb.fc, sttb.lcb), ww6.encoding);
    if (enc !== ww6.encoding) { for (const p of pieces) p.enc = enc; full = readPieceText(wd, pieces); }
  }
  const ccp = fib.ccpText > 0 && fib.ccpText <= full.length ? fib.ccpText : full.length;
  // Word 1.x / 2.0 ends a paragraph with CR LF; nothing else indexes this text by CP
  const text = full.slice(0, ccp);
  // The default style (istd 0 = Normal) IS the document default, so only carry a style's DELTA
  // from it: a plain Normal paragraph then adds no formatting, while e.g. a bold Title style does.
  const defaultChp = styleChps.get(0)?.chp ?? {};
  const CHP_KEYS = STYLE_CHP_KEYS;
  const deltaChp = (chp: CharProps): CharProps | undefined => {
    const d: CharProps = {};
    let has = false;
    for (const k of CHP_KEYS) if (chp[k] !== undefined && chp[k] !== defaultChp[k]) { (d as Record<string, unknown>)[k] = chp[k]; has = true; }
    return has ? d : undefined;
  };
  // A run in a character style (Strong, Hyperlink...) takes the style's look under its own.
  for (const sp of charSpans) {
    const cs = sp.props.istd != null ? styleChps.get(sp.props.istd) : undefined;
    const d = cs?.stk === 2 ? deltaChp(cs.chp) : undefined;
    if (d) sp.props = { ...d, ...sp.props };
  }
  const normalWidow = styleChps.get(0)?.pap.widow;
  for (const sp of paraSpans) {
    if (sp.props.istd != null) {
      const hSti = headings.get(sp.props.istd);
      sp.props.headingSti = hSti;
      sp.props.headingLevel = hSti && Math.min(hSti, 6);
      const style = styleChps.get(sp.props.istd);
      if (style) {
        if (sp.props.istd !== 0 && !hSti && style.stk === 1 && style.name) sp.props.styleName = style.name;
        sp.props.styleChp = deltaChp(style.chp);
        // Inherit list membership / page-break / spacing from the style when the paragraph is silent.
        if (sp.props.ilfo == null && style.pap.ilfo) { sp.props.ilfo = style.pap.ilfo; sp.props.listFromStyle = true; }
        if (sp.props.ilvl == null) sp.props.ilvl = style.pap.ilvl;
        // the same list given again on the paragraph still reads as the style's
        else if (!sp.props.listFromStyle && style.pap.ilfo && sp.props.ilfo === style.pap.ilfo && sp.props.ilvl === (style.pap.ilvl ?? 0)) sp.props.listFromStyle = true;
        if (sp.props.pageBreakBefore == null) sp.props.pageBreakBefore = style.pap.pageBreakBefore;
        if (sp.props.spaceBeforeTw == null) sp.props.spaceBeforeTw = style.pap.spaceBeforeTw;
        if (sp.props.spaceAfterTw == null) sp.props.spaceAfterTw = style.pap.spaceAfterTw;
        if (sp.props.frame == null) sp.props.frame = style.pap.frame;
        if (sp.props.align == null) { sp.props.align = style.pap.align; sp.props.jcLogical = style.pap.jcLogical; }
        for (const k of ["indentTwips", "firstLineTw", "rightTw", "line", "shd", "keep", "keepNext", "widow", "bidi"] as const) if (sp.props[k] == null) (sp.props as Record<string, unknown>)[k] = style.pap[k];
        // the paragraph's tab changes apply over the style's stops
        if (style.pap.tabAdd?.length) sp.props.tabAdd = [...style.pap.tabAdd.filter((t) => !sp.props.tabDel?.includes(t.pos) && !sp.props.tabAdd?.some((a) => a.pos === t.pos)), ...(sp.props.tabAdd ?? [])];
      }
    }
  }
  // Widow control is shown only where it differs from the Normal style's.
  for (const sp of paraSpans) if (sp.props.widow === normalWidow || (sp.props.widow && normalWidow == null)) sp.props.widow = undefined;
  const cpToFc = makeCpToFc(pieces);
  if (ww6?.num) docLists = soft(() => ww6ListTables(ww6.num!, full, (cp) => lookup(paraSpans, cpToFc(cp)), ww6.encoding), null) ?? docLists;
  const imageAt = (offset: number) => extractImageHtml(dataStream, offset);
  // An embedded object's own equation (MTEF in its ObjectPool storage), as MathML.
  const oleMath = (id: number): string | null => {
    const st = cfb.has("Equation Native") ? readCfbStorage(bytes, ["ObjectPool", `_${id}`]) : null;
    const eq = st?.children.find((c): c is CfbInput => !("children" in c) && c.name === "Equation Native");
    return eq ? mtefToMathml(eq.data) : null;
  };
  // An embedded object's ProgID, from its CompObj stream (header, user type, clipboard format, then the ProgID).
  const oleProg = (id: number): string => {
    try {
      const st = readCfbStorage(bytes, ["ObjectPool", `_${id}`]);
      const c = st?.children.find((x): x is CfbInput => !("children" in x) && x.name === "\x01CompObj")?.data;
      if (!c) return "";
      const dv = new DataView(c.buffer, c.byteOffset, c.byteLength);
      let o = 28;
      const str = (): string => { const n = dv.getUint32(o, true); const v = String.fromCharCode(...c.subarray(o + 4, o + 4 + n)).replace(/\0.*$/s, ""); o += 4 + n; return v; };
      str();
      const m = dv.getUint32(o, true);
      if (m === 0xffffffff || m === 0xfffffffe) o += 8; else str();
      const prog = o + 4 <= c.length ? str() : "";
      return /^[\w.-]+$/.test(prog) ? prog : "";
    } catch { return ""; }
  };
  oleCtx.data = dataStream;
  oleCtx.math = oleMath;
  // A paragraph's named-style character formatting as a DELTA from the document default, by CP.
  // Header/footer and note bodies use it so their text picks up the style's own font/size/weight
  // (e.g. the Footer style's bold Arial) while a plain Normal paragraph stays unstyled. Same delta
  // buildHtml applies inline via paraSpans.styleChp.
  const styleChpAt = (cp: number): CharProps | undefined => {
    const istd = lookup(paraSpans, cpToFc(cp))?.istd;
    const chp = istd != null ? styleChps.get(istd)?.chp : undefined;
    return chp ? deltaChp(chp) : undefined;
  };

  const sedFc = fib.fc(FC.plcfSed);
  const sections = soft(() => parseSections(wd, table, sedFc.fc, sedFc.lcb, ww6), []);
  // The last section's geometry is the document page; earlier sections mark a break (with their
  // own geometry) on the paragraph holding their section-break char (at endCp - 1).
  const page = sections.length ? sections[sections.length - 1].geom : undefined;
  const pageJson = page ? secGeomJson(page) : "";
  const sectionBreaks = new Map<number, string>();
  for (let k = 0; k < sections.length - 1; k++) {
    const g = sections[k].geom;
    const next = sections[k + 1].geom;
    // Mark a break only where the geometry changes: an unmarked section joins the next one.
    if (g && secGeomJson(g) !== (next ? secGeomJson(next) : pageJson)) sectionBreaks.set(sections[k].endCp - 1, secGeomJson(g));
  }

  // Footnote / endnote subdocuments follow the main text in CP order: main, footnote,
  // header, comment, endnote. Their references are 0x02 chars in the main text.
  const refMap = new Map<number, NoteRef>();
  const cmtRefMap = new Map<number, string>();
  const ftnStart = ccp;
  const atnStart = ccp + fib.ccpFtn + fib.ccpHdd;
  const ednStart = ccp + fib.ccpFtn + fib.ccpHdd + fib.ccpAtn;
  // Notes and text boxes number their own list paragraphs, apart from the body.
  const paraAtCp = (cp: number) => lookup(paraSpans, cpToFc(cp));
  const subNumberer = docLists ? new ListNumberer(docLists) : null;
  const subLabel = (ilfo: number, ilvl: number) => subNumberer?.next(ilfo, ilvl) ?? null;
  const notes = soft(() => [
    ...parseNotes(full, fib, table, "footnote", ftnStart, fib.ccpFtn, FC.plcffndRef, FC.plcffndTxt, cpToFc, charSpans, refMap, imageAt, paraAtCp, subLabel),
    ...parseNotes(full, fib, table, "endnote", ednStart, fib.ccpEdn, FC.plcfendRef, FC.plcfendTxt, cpToFc, charSpans, refMap, imageAt, paraAtCp, subLabel),
  ], [], () => refMap.clear());
  const commentIds: string[] = [];
  const comments = soft(() => parseComments(full, fib, table, atnStart, cpToFc, charSpans, cmtRefMap, commentIds), [], () => { cmtRefMap.clear(); commentIds.length = 0; });
  const cmtRanges = soft(() => parseCommentRanges(table, text, fib.fc(FC.plcfandRef), fib.fc(FC.plcfAtnBkf), fib.fc(FC.plcfAtnBkl), commentIds), { open: new Map(), close: new Map() });
  // Word 6 drawings of the header document, their text boxes from the header text box subdocument
  const hDraw = ww6 && !ww6.word2 ? soft(() => {
    const boxes = ww6BoxStories(wd, 58), at = fib.ccpText + fib.ccpFtn + fib.ccpHdd + fib.ccpAtn + fib.ccpEdn + fib.ccpTxbx;
    const story = (k: number) => (boxes[k] ? renderNoteBody(full, at + boxes[k]![0], at + boxes[k]![1], cpToFc, charSpans, imageAt, undefined, paraAtCp) : undefined);
    return ww6Drawings(wd, story, 39);
  }, new Map<number, string>()) : undefined;
  const { header, footer, extra: hfExtra, perSection } = soft(() => parseHeaderFooter(full, fib, table, cpToFc, charSpans, imageAt, styleChpAt, (cp) => lookup(paraSpans, cpToFc(cp)), soft(() => parseFloats(wd, table, fib, 1, 624, oleProg), []), wd, ww6?.word2 ? ww2HddSlots(wd, fib.fc(FC.plcfHdd), fib.fc(FC.plcfSed), sprmSize6) : ww6 ? ww6HddSlots(wd, fib.fc(FC.plcfHdd), fib.fc(FC.plcfSed)) : undefined, hDraw), { header: "", footer: "", extra: undefined });
  const textboxes = soft(() => parseTextboxes(full, fib, table, cpToFc, charSpans, imageAt, paraAtCp, subLabel), [] as string[]);
  // A floating object's EMBED field sits in the text box story of its shape (FTXBXS lid = spid).
  const objectStory = (spid: number): { k: number; id: number; instr: string } | null => {
    const plc = fib.fc(FC.plcftxbxTxt);
    const cps = readPlcfCps(table, plc.fc, plc.lcb, 22);
    const n = cps.length - 1, base = fib.ccpText + fib.ccpFtn + fib.ccpHdd + fib.ccpAtn + fib.ccpEdn;
    const dv = new DataView(table.buffer, table.byteOffset, table.byteLength);
    for (let k = 0; k < n - 1; k++) {
      if (dv.getUint32(plc.fc + (n + 1) * 4 + k * 22 + 14, true) !== spid) continue;
      for (let cp = base + cps[k]!; cp < base + cps[k + 1]!; cp++) {
        if (full.charCodeAt(cp) !== 0x14) continue;
        const sep = lookup(charSpans, cpToFc(cp));
        const instr = full.slice(full.lastIndexOf("\x13", cp) + 1, cp);
        if (sep?.ole && sep.picOffset !== undefined && /^\s*EMBED\b/i.test(instr)) return { k, id: sep.picOffset >>> 0, instr };
      }
    }
    return null;
  };
  // An MS Equation 3.0 object stores its formula as MTEF in the "Equation Native" stream. We
  // can recover MathML for the common constructs; multiple equations can't be told apart from
  // the flat stream map, so only the first renders as math and the rest as a placeholder.
  const eqNative = cfb.get("Equation Native");
  const equationMathml = eqNative ? soft(() => mtefToMathml(eqNative), null) : null;
  const rmFc = fib.fc(FC.sttbfRMark);
  const rmAuthors = soft(() => (ww6?.word2 ? [] : ww6 ? ww6RevisionAuthors(wd, ww6.encoding) : parseSttbStrings(table, rmFc.fc, rmFc.lcb)), []);
  const floats = soft(() => parseFloats(wd, table, fib, 0, page ? page.widthPx - page.margin.left - page.margin.right : 624, oleProg), []);
  for (const f of floats) {
    const st = f.ole !== undefined && f.spid ? soft(() => objectStory(f.spid!), null) : null;
    if (st) Object.assign(f, { ole: st.id, instr: st.instr, story: st.k, prog: st.instr.trim().split(/\s+/)[1] || oleProg(st.id) });
  }
  const shapes = soft(() => parseShapes(table, fib, 0, wd), new Map<number, CarriedShape>());
  if (ww6 && !ww6.word2) {
    // Word 6 drawing objects, their text boxes rendered from the text box subdocument
    const boxes = ww6BoxStories(wd), txbxStart = fib.ccpText + fib.ccpFtn + fib.ccpHdd + fib.ccpAtn + fib.ccpEdn;
    const story = (k: number) => (boxes[k] ? renderNoteBody(full, txbxStart + boxes[k]![0], txbxStart + boxes[k]![1], cpToFc, charSpans, imageAt, undefined, paraAtCp, subLabel) : undefined);
    for (const [cp, html] of soft(() => ww6Drawings(wd, story), new Map<number, string>())) shapes.set(cp, { txids: [], html });
  }
  // Shapes are placed from their anchor paragraph; page-relative offsets go through its section's margins.
  const geomAt = (cp: number) => (sections.find((sec) => cp < sec.endCp) ?? sections[sections.length - 1])?.geom ?? page;
  const drawShape = (raw: Uint8Array, cp: number): string | null => {
    const g = geomAt(cp);
    return docShapeSvg(raw, { marginLeft: g?.margin.left ?? 0, marginTop: g?.margin.top ?? 0 });
  };
  // A shape the editor can edit, as shape markup (later shapes stack on top).
  // With `art`, a drawing the editor cannot paint, drawn by that svg (it still moves and sizes).
  const editShape = (raw: Uint8Array, cp: number, o: { text?: string; inline?: boolean; art?: string } = {}): string | null => {
    const g = geomAt(cp);
    const colW = g ? g.widthPx - g.margin.left - g.margin.right : 624; // no page: Letter with 1" margins, as written
    const opts = { ...o, z: shapes.get(cp)?.z ?? 1, colW, marginL: g?.margin.left };
    return o.art ? docArtHtml(raw, o.art, opts) : docShapeHtml(raw, opts);
  };
  const placeFrame = (bytes: Uint8Array, inner: string): string | null => {
    const f = boxedFrame(bytes);
    if (!f) return null;
    const g = geomAt(0);
    return frameHtml(bytes, inner, f, { colW: g ? g.widthPx - g.margin.left - g.margin.right : 624, z: 1 });
  };
  // The named paragraph styles, for the picker, and the CSS each is shown with.
  const paragraphStyles: { id: string; name: string }[] = [];
  const styleDefs: NonNullable<DocParts["styleDefs"]> = [];
  let styleCss = "";
  for (const [istd, st] of styleChps) {
    if (istd === 0 || st.stk !== 1 || !st.name || headings.has(istd) || paragraphStyles.some((x) => x.id === st.name)) continue;
    const css = styleCssOf(deltaChp(st.chp), st.pap);
    paragraphStyles.push({ id: st.name, name: st.name });
    styleDefs.push({ id: st.name, kind: "paragraph", css });
    const body = Object.entries(css).map(([k, v]) => `${k}:${v}`).join(";");
    if (body) styleCss += `.docxedit-doc [data-rdoc-style="${st.name.replace(/\\/g, "\\\\").replace(/"/g, '\\"')}"]{${body}}\n`;
  }
  paragraphStyles.sort((a, b) => a.name.localeCompare(b.name));
  // Sections whose header or footer differ from the last section's keep their own band, keyed
  // on their boundary paragraph (which then ends the section even when the page is unchanged).
  const sectionBands: Record<string, { html: string; path: string }> = {};
  const secAttrs = new Map<number, string>();
  if (perSection && sections.length > 1) {
    const last = perSection[perSection.length - 1]!;
    for (let k = 0; k < sections.length - 1 && k < perSection.length - 1; k++) {
      const own = perSection[k]!;
      let attr = "";
      for (const [band, html, base] of [["header", own.header, last.header], ["footer", own.footer, last.footer]] as const) {
        if (html === base) continue;
        const key = `${band}@${k}`;
        sectionBands[key] = { html: html || "<p><br></p>", path: key };
        attr += ` data-rdoc-sec${band}key="${key}"`;
      }
      if (!attr) continue;
      const cp = sections[k]!.endCp - 1;
      secAttrs.set(cp, attr);
      if (!sectionBreaks.has(cp)) sectionBreaks.set(cp, secGeomJson(sections[k]!.geom ?? page ?? { widthPx: 816, heightPx: 1056, margin: { top: 96, right: 96, bottom: 96, left: 96 } }));
    }
  }
  // Dop fMirrorMargins (byte 6, bit 5): margins mirror on facing pages.
  if (page && soft(() => ((docDop(bytes)?.[6] ?? 0) & 0x20) !== 0, false)) page.mirrorMargins = true;
  return {
    sectionBands: Object.keys(sectionBands).length ? sectionBands : undefined,
    paragraphStyles: paragraphStyles.length ? paragraphStyles : undefined,
    styleDefs: styleDefs.length ? styleDefs : undefined,
    styleCss: styleCss || undefined,
    body: buildHtml(text, cpToFc, charSpans, paraSpans, refMap, cmtRefMap, imageAt, rmAuthors, sectionBreaks, textboxes, { mathml: equationMathml, present: !!eqNative }, floats, docLists, bookmarks, cmtRanges, dataStream, shapes, oleMath, drawShape, editShape, placeFrame, secAttrs),
    page,
    notes: notes.length ? notes : undefined,
    noteFormats: notes.length ? soft(() => docNoteFormats(bytes), undefined) : undefined,
    comments: comments.length ? comments : undefined,
    header: header || undefined,
    footer: footer || undefined,
    hfExtra: hfExtra || sections[0]?.titlePage ? { ...(hfExtra ?? {}), titlePage: !!sections[0]?.titlePage } : undefined,
  };
}

// Run an optional sub-parser; a damaged structure yields `fallback` (after `reset`) instead of throwing.
function soft<T>(f: () => T, fallback: T, reset?: () => void): T {
  try {
    return f();
  } catch {
    reset?.();
    return fallback;
  }
}

export function docToHtml(bytes: Uint8Array): string {
  return docToParts(bytes).body;
}

const PARA = 0x0d;
const LINEBREAK = 0x0b;
const CELL = 0x07;
const SECTION = 0x0c;
const FIELD_BEGIN = 0x13;
const FIELD_SEP = 0x14;
const FIELD_END = 0x15;

// Word ruby (phonetic guide) is an EQ field: EQ \* ... \o\a?(\s\up N(reading),base). Pull the
// reading and base back out into an HTML <ruby>.
function rubyFromEq(instr: string): { base: string; reading: string } | null {
  if (!/\bEQ\b/.test(instr)) return null;
  const m = instr.match(/\\up\s*\d+\s*\(([^)]*)\)\s*,\s*([^)]*)\)/);
  return m ? { reading: m[1]!, base: m[2]! } : null;
}

/** The part of a field instruction after its name: the format switches, if any. */
/** A field's switches as a data-field-fmt attribute, or "". */
function fmtAttr(instr: string): string {
  const fmt = fieldSwitches(instr);
  return fmt ? ` data-field-fmt="${fmt.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;")}"` : "";
}
function fieldSwitches(instr: string): string {
  const rest = instr.trim().replace(/^\S+\s*/, "").trim();
  return rest.startsWith("\\") ? rest : "";
}

// The kind of a field from its instruction: a live field the engine fills (PAGE / NUMPAGES),
// a table of contents, or null (its result text is shown as-is).

// Document-information fields kept live with their cached snapshot, like DATE/TIME.
const INFO_FIELDS = ["DATE", "TIME", "AUTHOR", "FILENAME", "CREATEDATE", "SAVEDATE", "PRINTDATE", "EDITTIME", "REVNUM", "NUMWORDS", "NUMCHARS", "FILESIZE", "TITLE", "SUBJECT", "KEYWORDS", "COMMENTS", "LASTSAVEDBY"] as const;
type InfoField = (typeof INFO_FIELDS)[number];
function fieldKind(instr: string): "PAGE" | "NUMPAGES" | "TOC" | InfoField | null {
  const t = instr.trim().toUpperCase();
  for (const k of ["PAGE", "NUMPAGES", "TOC", ...INFO_FIELDS] as const)
    if (new RegExp(`^${k}(\\s|$|\\\\)`).test(t)) return k;
  return null;
}
// True for the information fields whose cached snapshot is kept inside a live docx-field span
// (matching the docx/odt readers), vs PAGE/NUMPAGES/TOC whose value the engine recomputes.
function isInfoField(k: string | null): k is InfoField {
  return (INFO_FIELDS as readonly string[]).includes(k ?? "");
}

// Underline kinds (sprmCKul) as a CSS decoration style; single, words and the rest stay solid.
const KUL_CSS: Record<number, string> = { 3: "double", 4: "dotted", 7: "dashed", 9: "dashed", 10: "dashed", 11: "wavy", 20: "dotted", 23: "dashed", 25: "dashed", 26: "dashed", 27: "wavy", 39: "dashed", 43: "wavy", 55: "dashed" };
const KUL_THICK = new Set([6, 20, 23, 25, 26, 27, 55]);
// A run's look as a key: its CSS, its classes, and a sup/sub wrapper (see wrapRun).
function runStyle(p: CharProps | undefined, isHeading = false): string {
  if (!p) return "";
  const s: string[] = [];
  if (p.b && !isHeading) s.push("font-weight:bold");
  if (p.i) s.push("font-style:italic");
  const deco = [p.u ? "underline" : "", p.strike && !p.dstrike ? "line-through" : ""].filter(Boolean).join(" ");
  if (deco) s.push(`text-decoration:${deco}`);
  if (p.u && p.kul && KUL_CSS[p.kul]) s.push(`text-decoration-style:${KUL_CSS[p.kul]}`);
  if (p.u && KUL_THICK.has(p.kul ?? 0)) s.push("text-decoration-thickness:2px");
  if (p.sizeHalf && !isHeading) s.push(`font-size:${p.sizeHalf / 2}pt`);
  if (p.color && p.color !== "#000000") s.push(`color:${p.color}`);
  if (p.font) s.push(`font-family:${/\s/.test(p.font) ? `'${p.font}'` : p.font}`);
  if (p.highlight) s.push(`background-color:${p.highlight}`);
  else if (p.shd) s.push(`background-color:${p.shd}`);
  if (p.caps) s.push("text-transform:uppercase");
  if (p.smallCaps) s.push("font-variant:small-caps");
  if (p.dxaSpace) s.push(`letter-spacing:${p.dxaSpace / 20}pt`);
  const cls = [p.dstrike ? "docx-dstrike" : "", p.vanish ? "docx-hidden" : ""].filter(Boolean).join(" ");
  const tag = p.iss === 1 ? "sup" : p.iss === 2 ? "sub" : "";
  return cls || tag ? `${s.join(";")}\u0000${cls}\u0000${tag}` : s.join(";");
}

// A run's text in its look: a styled span, inside <sup>/<sub> when raised or lowered.
function wrapRun(key: string | null, body: string): string {
  if (!key) return body;
  const [css, cls, tag] = key.split("\u0000");
  const inner = css || cls ? `<span${cls ? ` class="${cls}"` : ""}${css ? ` style="${css}"` : ""}>${body}</span>` : body;
  return tag ? `<${tag}>${inner}</${tag}>` : inner;
}

const TAB_JC = ["left", "center", "right", "decimal", "bar"];
const TAB_LEADER = [undefined, "dot", "hyphen", "underscore", "heavy", "middleDot"];
// A paragraph's indents, line spacing, shading, tab stops, keep options and direction.
function paraLook(pp: ParaProps | undefined): { css: string[]; attr: string } {
  const css: string[] = [];
  let attr = "";
  if (!pp) return { css, attr };
  if (pp.firstLineTw) css.push(`text-indent:${Math.round(pp.firstLineTw / 15)}px`);
  if (pp.rightTw && pp.rightTw > 0) css.push(`margin-right:${Math.round(pp.rightTw / 15)}px`);
  if (pp.line && pp.line.dya) {
    if (pp.line.mult) { if (pp.line.dya !== 240) css.push(`line-height:${Math.round((pp.line.dya / 240) * 100) / 100}`); }
    else {
      css.push(`line-height:${Math.round(Math.abs(pp.line.dya) / 15 * 100) / 100}px`);
      if (pp.line.dya > 0) attr += ' data-rdoc-line-rule="atLeast"';
    }
  }
  if (pp.shd) css.push(`background-color:${pp.shd}`);
  const tabs = (pp.tabAdd ?? []).filter((t) => t.pos > 0).sort((a, b) => a.pos - b.pos);
  if (tabs.length) {
    const json = JSON.stringify(tabs.map((t) => ({ pos: Math.round(t.pos / 15), val: TAB_JC[t.jc] ?? "left", ...(TAB_LEADER[t.tlc] ? { leader: TAB_LEADER[t.tlc] } : {}) })));
    attr += ` data-rdoc-tabstops="${json.replace(/"/g, "&quot;")}"`;
  }
  if (pp.keepNext) attr += " data-rdoc-keepnext";
  if (pp.keep) attr += " data-rdoc-keeplines";
  if (pp.widow === false) attr += ' data-doc-widow="0"'; // widow control is the usual default
  if (pp.bidi) attr += ' dir="rtl"';
  return { css, attr };
}

function buildHtml(
  text: string,
  cpToFc: (cp: number) => number,
  charSpans: Span<CharProps>[],
  paraSpans: Span<ParaProps>[],
  refMap: Map<number, NoteRef> = new Map(),
  cmtRefMap: Map<number, string> = new Map(),
  imageAt: (offset: number) => string | null = () => null,
  rmAuthors: string[] = [],
  sectionBreaks: Map<number, string> = new Map(),
  textboxes: string[] = [],
  equation: { mathml: string | null; present: boolean } = { mathml: null, present: false },
  floats: DocFloat[] = [],
  /** The document's list definitions, for each list paragraph's real marker. */
  docLists: DocLists | null = null,
  bookmarks: { starts: Map<number, string[]>; ends: Map<number, string[]> } = { starts: new Map(), ends: new Map() },
  cmtRanges: { open: Map<number, string>; close: Map<number, string> } = { open: new Map(), close: new Map() },
  dataStream?: Uint8Array,
  shapes: Map<number, CarriedShape> = new Map(),
  oleMath: (id: number) => string | null = () => null,
  drawShape: (raw: Uint8Array, cp: number) => string | null = (raw) => docShapeSvg(raw),
  editShape: (raw: Uint8Array, cp: number, o?: { text?: string; inline?: boolean; art?: string }) => string | null = () => null,
  placeFrame: (bytes: Uint8Array, inner: string) => string | null = () => null,
  secAttrs: Map<number, string> = new Map(), // a section boundary's band keys, as attributes
): string {
  let inShapeResult = false; // in a SHAPE field's result: its 0x01 fallback picture shows the drawing
  let shapeBoxShown = false; // ...unless the drawing was a text box, kept as one
  const blocks: Block[] = [];
  // An embedded OLE object (EMBED field whose separator is marked fOle2): its preview PICFs.
  let pendingOle: PendingOle | null = null;
  const emitOle = (o: PendingOle): string => oleHtml(o, oleMath);
  const numberer = docLists ? new ListNumberer(docLists) : null;
  // Floating drawings by their anchor CP; the first image already shown inline (a shape that is also
  // an inline/textbox picture) is skipped so it does not appear twice.
  const floatsByCp = new Map<number, DocFloat[]>();
  for (const f of floats) (floatsByCp.get(f.cp) ?? floatsByCp.set(f.cp, []).get(f.cp)!).push(f);
  const inlineImgs = new Set<string>(); // image srcs already shown inline (e.g. in a textbox)
  for (const tb of textboxes) for (const m of tb.matchAll(/<img [^>]*src="([^"]+)"/g)) inlineImgs.add(m[1]!);
  let paraHasFloat = false; // the current paragraph anchors a float (mark it position:relative)
  let textboxIdx = 0; // next textbox story to place (they follow the order of 0x08 anchors)
  let eqUsed = false; // the parsed equation has been placed (only one is recoverable)
  const emitEquation = (): string => {
    if (equation.mathml && !eqUsed) { eqUsed = true; return `<span class="docx-eq" data-rdoc-eq contenteditable="false">${equation.mathml}</span>`; }
    return `<span class="docx-eq-raw" contenteditable="false" title="Imported equation (not editable)">⟨equation⟩</span>`;
  };
  const pendingTextboxes: string[] = []; // boxes anchored in the current paragraph, emitted after it
  const usedBoxes = new Set<number>(floats.flatMap((f) => (f.story !== undefined ? [f.story] : []))); // a floating object's story is no text box
  // A box's div; one read with its shape carries the shape so the box saves where it was.
  const boxDiv = (k: number, raw?: Uint8Array, inline = false): string => {
    usedBoxes.add(k);
    return `<div class="docx-textbox"${raw ? ` data-doc-shape="${bytesToBase64(raw)}"` : ""}${raw && inline ? ' data-doc-inline="1"' : ""}>${textboxes[k]}</div>`;
  };
  // A drawing Word lays out inline sits in a SHAPE field's result.
  const inShapeField = (cp: number): boolean => {
    if (text.charCodeAt(cp - 1) !== 0x14) return false;
    const open = text.lastIndexOf("\x13", cp - 1);
    return open >= 0 && /^\s*SHAPE\b/i.test(text.slice(open + 1, cp - 1));
  };
  let runHtml = ""; // accumulated inline HTML of the current paragraph
  let curStyle: string | null = null;
  let curText = "";
  let inInstr = false; // between a field's begin (0x13) and separator (0x14)
  let instr = "";
  let anchorOpen = false; // an <a> from a HYPERLINK field is open
  let fieldClose = ""; // HTML to append at the field end (e.g. "</a>" or "</span>")
  let suppressResult = false; // skip the field result text (a live field span replaces it)
  let tocLead = "";
  let tocInstr = ""; // the TOC instruction, kept so \c / \t switches survive a save
  let instrPicCp = -1;
  // A legacy form field: shown and filled as a form field, with its data kept for the writer. A
  // text field's result is read as its typed text (ffText marks where it starts).
  let ffText = null as { ff: FormField; at: number } | null;
  const ffHtml = (f: FormField, resultHtml = ""): string => {
    const extra = `data-ff="${bytesToBase64(f.raw)}"`, ff = f.ff;
    if (f.kind === "checkbox") return fieldHtml({ kind: "checkbox", name: ff.name, checked: !!ffState(ff), def: ff.def ? "1" : "" }, extra);
    if (f.kind === "dropdown") return fieldHtml({ kind: "dropdown", name: ff.name, options: ff.entries, value: f.display }, extra);
    const plain = resultHtml.replace(/<[^>]+>/g, "").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");
    if (textType(ff) === 2) return fieldHtml({ kind: "date", name: ff.name, value: plain, format: ff.format }, extra);
    return fieldHtml({ kind: "text", name: ff.name, def: ff.textDef }, extra, resultHtml || EMPTY_TEXT);
  };
  const formField = (atSep = false): boolean => {
    const k = /^\s*(FORMDROPDOWN|FORMCHECKBOX|FORMTEXT)\b/i.exec(instr)?.[1]?.toUpperCase();
    if (!k || instrPicCp < 0) return false;
    const off = lookup(charSpans, cpToFc(instrPicCp))?.picOffset;
    const ff = off != null ? parseFormField(dataStream, off) : null;
    if (!ff) return false;
    if (ff.kind === "text" && atSep) { ffText = { ff, at: runHtml.length }; return true; }
    runHtml += ffHtml(ff);
    return true;
  };
  let pendingToc = false; // inside a TOC field's result (emit an empty toc div; engine rebuilds it)
  let tocNest = 0; // fields open inside a TOC's result (its entries' HYPERLINK/PAGEREF), skipped whole
  let pendingEmbed = false; // inside an EMBED field wrapping an equation OLE object
  let swallowNextPara = false; // drop the para mark that terminates the last TOC entry
  let pendingSecBreak = ""; // SecGeom JSON to attach to the next paragraph (a section boundary)
  let pendingSecAttr = ""; // ...and its own header / footer keys
  let curRev: { tag: "ins" | "del"; key: string } | null = null; // an open tracked-change wrapper
  const revAt = (cp: number): { tag: "ins" | "del"; key: string; open: string } | null => {
    const p = lookup(charSpans, cpToFc(cp));
    if (!p?.rev) return null;
    const author = rmAuthors[p.rmIbst ?? -1] ?? "";
    const date = p.rmDate ?? "";
    const title = author ? `${author}${date ? " – " + date : ""}` : "";
    return { tag: p.rev, key: `${p.rev}|${author}|${date}`, open: `<${p.rev} class="docx-${p.rev}" data-author="${esc(author)}" data-date="${esc(date)}" title="${esc(title)}">` };
  };
  const closeRev = (): void => { if (curRev) { flushRun(); runHtml += `</${curRev.tag}>`; curRev = null; } };
  const headingAt = (cp: number): number => lookup(paraSpans, cpToFc(cp))?.headingLevel ?? 0;
  let curHeading = headingAt(0);
  let tableRows: string[][] = [];
  let tableRowHdr: boolean[] = [];
  let tableRowShd: (string | null)[][] = []; // per-row, per-cell background colour (parallel to tableRows)
  let tableRowDef: (TDef | undefined)[] = []; // per-row cell boundaries and merges
  let tableRowH: (number | undefined)[] = []; // per-row height (sprmTDyaRowHeight)
  let rowCells: string[] = [];
  let cellParas: string[] = []; // finished paragraphs of the current cell
  // Tables nested in a cell: nest[k] is the open table at depth k + 2.
  const nest: { rows: string[][]; cells: string[]; paras: string[]; tpos?: number[] }[] = [];
  const closeNested = (depth: number): void => {
    while (nest.length > depth - 1) {
      const n = nest.pop()!;
      if (n.paras.length) n.cells.push(n.paras.join(""));
      if (n.cells.length) n.rows.push(n.cells);
      const td = (c: string) => `<td style="border:1px solid #999;padding:2px 6px">${c || "<br>"}</td>`;
      const tp = n.tpos ? ` data-doc-tpos="${bytesToBase64(Uint8Array.from(n.tpos))}"` : "";
      const html = `<table style="border-collapse:collapse"${tp}>${n.rows.map((r) => `<tr>${r.map(td).join("")}</tr>`).join("")}</table>`;
      (nest.length ? nest[nest.length - 1].paras : cellParas).push(html);
    }
  };
  let tableFrame: number[] | undefined; // a table placed in a positioned frame (its first row's)
  let tablePos: number[] | undefined; // a floating table's position (its first row's)
  let tableLk: ParaProps["tlook"]; // width, alignment and indent (its first row's)
  const flushTable = (): void => {
    if (!tableRows.length) return;
    const lay = tableLayout(tableRows.map((c) => c.length), tableRowDef);
    // Column widths from the rows' cell boundaries, never below a few px, so no column collapses.
    const colPx = lay && lay.grid.length > 1 ? lay.grid.slice(1).map((e, k) => Math.max(4, Math.round((e - lay.grid[k]!) / 15))) : null;
    const lk = !tablePos && !tableFrame ? tableLk : undefined;
    const pct = lk?.fts === 2 && lk.w ? Math.min(100, Math.round(lk.w / 5) / 10) : 0;
    const jc = lk?.jc === 1 ? "center" : lk?.jc === 2 ? "right" : "";
    const indPx = !jc && lk?.ind && lk.ind > 0 ? Math.round(lk.ind / 15) : 0;
    const tableW = (pct ? `;width:${pct}%` : lk?.fts === 1 && (jc || lk.ind) ? "" : colPx ? `;width:${colPx.reduce((a, b) => a + b, 0)}px` : ";width:100%")
      + (jc === "center" ? ";margin-left:auto;margin-right:auto" : jc === "right" ? ";margin-left:auto" : indPx ? `;margin-left:${indPx}px` : "");
    const lookAttr = jc || pct || indPx ? (jc ? ` data-rdoc-talign="${jc}"` : "") + ` data-rdoc-tprops=""` : "";
    const trOf = (r: number): string => { const h = tableRowH[r]; return h ? `<tr style="height:${Math.round(Math.abs(h) / 15)}px" data-doc-rowh="${h}">` : "<tr>"; };
    const row = (cells: string[], r: number): string => `${trOf(r)}${cells.map((c, i) => {
      const L = lay?.cells[r]![i];
      if (L?.covered) return "";
      const bg = tableRowShd[r]?.[i];
      const va = L?.va === 1 ? ";vertical-align:middle" : L?.va === 2 ? ";vertical-align:bottom" : "";
      const w = colPx && L ? colPx.slice(L.col, L.col + L.colspan).reduce((a, b) => a + b, 0) : 0;
      const style = `border:1px solid #999;padding:2px 6px${w ? `;width:${w}px` : ""}${bg ? `;background-color:${bg}` : ""}${va}`;
      const span = (L && L.colspan > 1 ? ` colspan="${L.colspan}"` : "") + (L && L.rowspan > 1 ? ` rowspan="${L.rowspan}"` : "");
      return `<td${span} style="${style}">${c || "<br>"}</td>`;
    }).join("")}</tr>`;
    // Leading rows flagged to repeat on each page become a <thead>, so the designation
    // survives instead of the table coming back as all-body rows.
    let head = 0;
    while (head < tableRows.length && tableRowHdr[head]) head++;
    const headRows = tableRows.slice(0, head).map(row).join("");
    const bodyRows = tableRows.slice(head).map((c, i) => row(c, i + head)).join("");
    blocks.push({
      tag: "table",
      attr: ` style="border-collapse:collapse${tableW}"` + (lay ? ` data-doc-grid="${lay.grid.join(",")}"` : "") + lookAttr + (tableFrame ? ` data-doc-frame="${bytesToBase64(Uint8Array.from(tableFrame))}"` : "") + (tablePos ? ` data-doc-tpos="${bytesToBase64(Uint8Array.from(tablePos))}"` : ""),
      inner: headRows ? `<thead>${headRows}</thead><tbody>${bodyRows}</tbody>` : bodyRows,
    });
    tableRows = [];
    tableRowShd = [];
    tableRowHdr = [];
    tableRowDef = [];
    tableRowH = [];
    tableFrame = undefined;
    tablePos = undefined;
    tableLk = undefined;
  };

  const flushRun = (): void => {
    if (!curText) return;
    const body = esc(curText).replace(/\n/g, "<br>");
    runHtml += wrapRun(curStyle, body);
    curText = "";
  };
  const flushPara = (cp: number): void => {
    flushRun();
    closeRev();
    const pp = lookup(paraSpans, cpToFc(cp));
    const styles: string[] = [];
    // sprmPJc names start / end: in a right-to-left paragraph that is right / left
    const al = pp?.bidi && pp.jcLogical && (pp.align === 0 || pp.align === 2) ? (pp.align === 2 ? -1 : 0) : pp?.align;
    if (al === -1) styles.push("text-align:left");
    else if (al === 1) styles.push("text-align:center");
    else if (al === 2) styles.push("text-align:right");
    else if (al === 3) styles.push("text-align:justify");
    if (pp?.indentTwips && pp.indentTwips > 0) styles.push(`margin-left:${Math.round(pp.indentTwips / 15)}px`);
    if (pp?.spaceBeforeTw) styles.push(`margin-top:${Math.round(pp.spaceBeforeTw / 15)}px`);
    for (const [side, css] of Object.entries(pp?.borders ?? {})) if (css && css !== "none") styles.push(`border-${side}:${css}`);
    if (pp?.spaceAfterTw) styles.push(`margin-bottom:${Math.round(pp.spaceAfterTw / 15)}px`);
    const more = paraLook(pp);
    styles.push(...more.css);
    if (pp?.inTable) {
      // A list paragraph in a cell shows its marker inline and keeps its list for the writer.
      const cellLabel = pp.ilfo && pp.ilfo > 0 && !pp.ttp ? numberer?.next(pp.ilfo, pp.ilvl ?? 0) : null;
      let pAttr = styles.filter((x) => x.startsWith("text-align")).map((x) => ` style="${x}"`).join("");
      if (cellLabel) {
        pAttr += ` data-doc-ilfo="${pp.ilfo}" data-doc-ilvl="${pp.ilvl ?? 0}"${lstyleAttr(pp, true)}${numAttr(cellLabel)}`;
        runHtml = `<span class="doc-numlabel" contenteditable="false">${esc(cellLabel.text)}${cellLabel.follow === 2 ? "" : " "}</span>${runHtml}`;
      }
      if (pp.frame && !tableFrame) tableFrame = pp.frame;
      if (pp.tpos && !tablePos && (pp.itap ?? 1) <= 1) tablePos = pp.tpos;
      const depth = Math.max(1, pp.itap ?? 1);
      closeNested(depth);
      if (depth > 1) {
        while (nest.length < depth - 1) nest.push({ rows: [], cells: [], paras: [] });
        const n = nest[depth - 2];
        if (pp.tpos && !n.tpos) n.tpos = pp.tpos;
        const pHtml = `<p${pAttr}>${runHtml || "<br>"}</p>`;
        if (pp.innerTtp) {
          if (runHtml || n.paras.length) n.cells.push(n.paras.join("") + (runHtml ? pHtml : ""));
          n.rows.push(n.cells);
          n.cells = [];
          n.paras = [];
        } else if (pp.innerCell) {
          n.cells.push(n.paras.length || pAttr ? n.paras.join("") + pHtml : runHtml);
          n.paras = [];
        } else n.paras.push(pHtml);
        runHtml = "";
        curStyle = null;
        curHeading = headingAt(cp + 1);
        return;
      }
      // A cell of several paragraphs (or a list one) holds a <p> per paragraph; a plain one stays inline.
      const cellHtml = (): string => {
        const html = cellParas.length || pAttr ? cellParas.join("") + `<p${pAttr}>${runHtml || "<br>"}</p>` : runHtml;
        cellParas = [];
        return html;
      };
      // Text boxes anchored here stay in the cell, right after their anchor paragraph.
      if (pendingTextboxes.length && !pp.ttp) {
        cellParas.push(`<p${pAttr}>${runHtml || "<br>"}</p>`, ...pendingTextboxes);
        pendingTextboxes.length = 0;
        runHtml = "";
        if (text.charCodeAt(cp) !== PARA) rowCells.push(cellParas.join("")), cellParas = [];
      } else if (!pp.ttp && text.charCodeAt(cp) === PARA) {
        cellParas.push(`<p${pAttr}>${runHtml || "<br>"}</p>`);
      } else if (pp.ttp) {
        // The row terminator: Word/LibreOffice put the last cell's content on the ttp
        // paragraph itself (no separate row mark), so add it before closing the row. Our
        // own writer emits an empty ttp paragraph, which contributes no extra cell.
        if (runHtml || cellParas.length) rowCells.push(cellHtml());
        tableRows.push(rowCells);
        tableRowHdr.push(!!pp.tableHeader);
        tableRowShd.push(pp.cellShd ?? []);
        tableRowDef.push(pp.tdef);
        tableRowH.push(pp.rowH);
        if (tableRows.length === 1 && (pp.itap ?? 1) <= 1) tableLk = pp.tlook;
        rowCells = [];
      } else {
        rowCells.push(cellHtml());
      }
      runHtml = "";
      curStyle = null;
      curHeading = headingAt(cp + 1);
      return;
    }
    flushTable();
    // A list paragraph (sprmPIlfo) keeps its list and level for the writer and shows the
    // marker Word computes from the document's own definitions.
    let list: Block["list"];
    let listAttr = "";
    const label = pp?.ilfo && pp.ilfo > 0 && !pp.inTable ? numberer?.next(pp.ilfo, pp.ilvl ?? 0) : null;
    if (label && pp?.ilfo) {
      const ilvl = pp.ilvl ?? 0;
      listAttr = ` data-doc-ilfo="${pp.ilfo}" data-doc-ilvl="${ilvl}"${lstyleAttr(pp, false)}${numAttr(label)}`;
      if (curHeading >= 1) runHtml = `<span class="doc-numlabel" contenteditable="false">${esc(label.text)}${label.follow === 2 ? "" : " "}</span>${runHtml}`;
      else {
        list = { ordered: label.ordered, label: label.text + (label.follow === 2 ? "" : " "), ilfo: pp.ilfo };
        if (ilvl && !pp.indentTwips) styles.push(`margin-left:${ilvl * 24}px`);
      }
    }
    // A paragraph flagged "page break before" starts a new page: an inline manual-break marker the
    // paginator honours (it breaks before a block that contains one).
    // Word breaks once when the paragraph's text already opens on a manual break.
    const brkSpan = '<span class="docx-pagebreak" contenteditable="false" data-docx-pagebreak="manual"></span>';
    if (pp?.pageBreakBefore && !runHtml.replace(/^<span class="doc-numlabel"[^>]*>[^<]*<\/span>/, "").startsWith(brkSpan)) runHtml = brkSpan + runHtml;
    const secAttr = pendingSecBreak ? ` data-rdoc-secbreak="${esc(pendingSecBreak).replace(/"/g, "&quot;")}"${pendingSecAttr}` : "";
    pendingSecBreak = "";
    pendingSecAttr = "";
    const cls = paraHasFloat ? ' class="docx-float-anchor"' : "";
    paraHasFloat = false;
    const frameAttr = pp?.frame ? ` data-doc-frame="${bytesToBase64(Uint8Array.from(pp.frame))}"` : "";
    if (list) { const k = styles.findIndex((x) => x.startsWith("text-indent")); if (k >= 0) styles.splice(k, 1); } // the list's marker hangs
    const named = pp?.styleName ? ` data-rdoc-style="${esc(pp.styleName).replace(/"/g, "&quot;")}"` : "";
    const attr = cls + (styles.length ? ` style="${styles.join(";")}"` : "") + named + more.attr + secAttr + listAttr + frameAttr;
    const tag = curHeading >= 1 && curHeading <= 6 ? `h${curHeading}` : "p";
    // An equation alone in a centred paragraph is a display equation.
    if (pp?.align === 1 && /^<span class="doc-ole"[^>]*data-doc-ole-eq="1"[^>]*><span class="docx-eq"[^>]*><math\b/.test(runHtml) && runHtml.split('class="doc-ole"').length === 2 && runHtml.endsWith("</math></span></span>")) {
      runHtml = runHtml.replace(/<math\b([^>]*)>/, (_m, a: string) => `<math${a.replace(/\sdisplay="[^"]*"/, "")} display="block">`);
    }
    // A trailing line break needs a second <br>: a browser does not show the last one.
    blocks.push({ tag, attr, inner: runHtml.endsWith("<br>") ? runHtml + "<br>" : runHtml || "<br>", list });
    // A text box anchored in this paragraph renders as a bordered block right after it (its
    // float position is not modelled; on save it degrades to a plain paragraph).
    for (const box of pendingTextboxes) blocks.push({ tag: "", attr: "", inner: box });
    pendingTextboxes.length = 0;
    runHtml = "";
    curStyle = null;
    curHeading = headingAt(cp + 1);
  };

  for (let cp = 0; cp < text.length; cp++) {
    // Bookmarks sit between characters rather than on one, so their markers go in before
    // the character at their position is dealt with.
    const bkOpen = bookmarks.starts.get(cp);
    const bkClose = bookmarks.ends.get(cp);
    if (bkClose) {
      flushRun();
      for (const name of bkClose)
        runHtml += `<a class="docx-bookmark-end" data-rdoc-bm-id="${esc(name)}" data-rdoc-bm-end="${esc(name)}" contenteditable="false"></a>`;
    }
    if (bkOpen) {
      flushRun();
      for (const name of bkOpen)
        runHtml += `<a class="docx-bookmark" data-rdoc-bm="${esc(name)}" data-rdoc-bm-id="${esc(name)}" contenteditable="false"></a>`;
    }
    // The text a comment covers, wrapped so the comment highlights it rather than collapsing
    // to its reference mark. Ranges crossing a paragraph are not emitted (see the parser).
    const cmtClose = cmtRanges.close.get(cp);
    if (cmtClose) { flushRun(); runHtml += "</span>"; }
    const cmtOpen = cmtRanges.open.get(cp);
    if (cmtOpen) { flushRun(); runHtml += `<span class="docx-comment" data-comment-id="${esc(cmtOpen)}">`; }
    const w6 = shapes.get(cp)?.html; // a Word 6 drawing, placed in the paragraph of its anchor
    if (w6) { flushRun(); runHtml += w6; paraHasFloat = true; }
    const c = text.charCodeAt(cp);
    if (pendingToc && !inInstr && (c === FIELD_BEGIN || tocNest)) {
      if (c === FIELD_BEGIN) tocNest++;
      else if (c === FIELD_END) tocNest--;
      continue;
    }
    if (c === FIELD_BEGIN) {
      flushRun();
      inInstr = true;
      instr = "";
      instrPicCp = -1;
      fieldClose = "";
      suppressResult = false;
      continue;
    }
    if (c === FIELD_SEP) {
      inInstr = false;
      const m = instr.match(/HYPERLINK\s+"([^"]+)"|HYPERLINK\s+(\S+)/i);
      const url = m && (m[1] || m[2]);
      const kind = fieldKind(instr);
      flushRun();
      inShapeResult = /^\s*SHAPE\b/i.test(instr);
      shapeBoxShown = false;
      const sepProps = lookup(charSpans, cpToFc(cp));
      if (sepProps?.ole && sepProps.picOffset !== undefined && /^\s*EMBED\b/i.test(instr)) {
        pendingOle = { instr, id: sepProps.picOffset >>> 0, pics: [] };
        suppressResult = true;
      } else if (formField(true)) {
        suppressResult = !ffText; // a checkbox's or dropdown's result is only placeholder spaces
      } else if (url) {
        runHtml += `<a href="${esc(url).replace(/"/g, "&quot;")}">`;
        anchorOpen = true;
      } else if (kind === "PAGE" || kind === "NUMPAGES") {
        // A live field the engine recomputes; drop the stale cached result.
        runHtml += `<span class="docx-field" data-field="${kind}"${fmtAttr(instr)} contenteditable="false">`;
        fieldClose = "</span>";
        suppressResult = true;
      } else if (isInfoField(kind)) {
        // An information field: keep the cached snapshot inside the span (not recomputed).
        runHtml += `<span class="docx-field" data-field="${kind}"${fmtAttr(instr)} contenteditable="false">`;
        fieldClose = "</span>";
      } else if (/^\s*SEQ\s+\S/i.test(instr)) {
        // A caption number: the engine renumbers each sequence; the cached number stays inside.
        const id = /^\s*SEQ\s+(\S+)/i.exec(instr)![1]!;
        runHtml += `<span class="docx-field docx-field-seq" data-field="seq" data-seq="${esc(id).replace(/"/g, "&quot;")}" contenteditable="false">`;
        fieldClose = "</span>";
      } else if (kind === "TOC") {
        // The engine's decorateFields rebuilds a TOC's rows live from the document's headings,
        // so we emit an empty toc div and drop the cached entries (and their para marks).
        suppressResult = true;
        pendingToc = true;
        tocInstr = instr.trim();
        flushRun();
        tocLead = runHtml; // text before the field in its paragraph (e.g. a "Contents" title)
      } else if (equation.present && /^\s*EMBED\b/i.test(instr)) {
        // An embedded OLE object; when the file carries an Equation Native stream we treat it as
        // the equation and replace the 0x01 placeholder char (suppressed) with recovered MathML.
        suppressResult = true;
        pendingEmbed = true;
      }
      continue;
    }
    if (c === FIELD_END) {
      inShapeResult = false;
      shapeBoxShown = false;
      if (pendingOle && !inInstr) {
        flushRun();
        runHtml += emitOle(pendingOle);
        pendingOle = null;
        suppressResult = false;
        continue;
      }
      if (pendingEmbed) {
        flushRun();
        runHtml += emitEquation();
        pendingEmbed = false;
        suppressResult = false;
        inInstr = false;
        continue;
      }
      if (pendingToc) {
        // Discard the (empty) first-TOC-paragraph accumulation and emit the toc div as its own
        // block; the last entry's own paragraph mark is swallowed so it adds no empty <p>.
        curText = ""; runHtml = ""; curStyle = null;
        // A title sharing the TOC's first paragraph keeps its own paragraph. Word lays the entries
        // out on the title's page, so a page break just before the field is dropped.
        const brk = '<span class="docx-pagebreak" contenteditable="false" data-docx-pagebreak="manual"></span>';
        const title = tocLead.split(brk).join("");
        if (title.replace(/<[^>]+>/g, "").trim()) blocks.push({ tag: "p", attr: "", inner: title });
        tocLead = "";
        const ia = tocInstr ? ` data-field-instr="${esc(tocInstr).replace(/"/g, "&quot;")}"` : "";
        blocks.push({ tag: "div", attr: ` class="docx-field-toc"${ia}`, inner: "" });
        pendingToc = false;
        suppressResult = false;
        inInstr = false;
        swallowNextPara = true;
        continue;
      }
      flushRun();
      if (ffText && !inInstr) {
        const inner = runHtml.slice(ffText.at);
        runHtml = runHtml.slice(0, ffText.at) + ffHtml(ffText.ff, inner);
        ffText = null;
      } else if (anchorOpen) { runHtml += "</a>"; anchorOpen = false; }
      else if (inInstr && formField()) { /* shown from its data */ }
      else if (inInstr) {
        // A field with no separator (e.g. ruby, stored as an EQ field with no result).
        const ruby = rubyFromEq(instr);
        if (ruby) runHtml += `<ruby>${esc(ruby.base)}<rt>${esc(ruby.reading)}</rt></ruby>`;
      }
      runHtml += fieldClose;
      fieldClose = "";
      suppressResult = false;
      inInstr = false;
      continue;
    }
    if (inInstr) {
      if (c === 0x01) instrPicCp = cp; // a form field's data anchor
      instr += text[cp];
      continue;
    }
    if (pendingOle && (c === PARA || c === CELL)) { // an unterminated object field: close it here
      flushRun();
      runHtml += emitOle(pendingOle);
      pendingOle = null;
      suppressResult = false;
    }
    if (pendingOle && c === 0x01) {
      const off = lookup(charSpans, cpToFc(cp))?.picOffset;
      const info = off !== undefined ? readPicf(dataStream, off) : null;
      if (info) pendingOle.pics.push(info);
      continue;
    }
    if (suppressResult) continue;
    if (c === PARA || c === CELL) {
      if (swallowNextPara) { swallowNextPara = false; curHeading = headingAt(cp + 1); continue; }
      flushPara(cp);
      continue;
    }
    if (c === SECTION) {
      const secGeom = sectionBreaks.get(cp);
      if (secGeom) {
        // A section break: it also ends the paragraph, which carries the section's geometry.
        pendingSecBreak = secGeom;
        pendingSecAttr = secAttrs.get(cp) ?? "";
        flushPara(cp);
      } else {
        // A plain manual page break: an inline marker richdoc renders in the pageless view.
        flushRun();
        runHtml += '<span class="docx-pagebreak" contenteditable="false" data-docx-pagebreak="manual"></span>';
      }
      continue;
    }
    if (c === LINEBREAK) {
      curText += "\n";
      continue;
    }
    if (c === 0x0e) { // a column break
      flushRun();
      runHtml += columnBreakHtml();
      continue;
    }
    if (c === 0x1e) {
      curText += "‑";
      continue;
    }
    if (c === 0x02) {
      // A footnote / endnote reference mark: emit the engine's inline reference (the visible
      // number is filled at render time). Non-note 0x02 chars are dropped.
      const r = refMap.get(cp);
      if (r) {
        flushRun();
        runHtml += `<sup class="docx-fnref" data-fn-id="${r.id}" data-fn-kind="${r.kind}" contenteditable="false"></sup>`;
      }
      continue;
    }
    if (c === 0x05) {
      // A comment (annotation) reference mark: emit the engine's inline comment reference.
      const cid = cmtRefMap.get(cp);
      if (cid) {
        flushRun();
        runHtml += `<span class="docx-comment-ref" data-comment-id="${cid}" contenteditable="false">\u{1F4AC}</span>`;
      }
      continue;
    }
    if (c === 0x01) {
      // A picture placeholder: its CHPX carries the Data-stream offset of the image.
      const pp = lookup(charSpans, cpToFc(cp));
      const off = pp?.fData || shapeBoxShown ? undefined : pp?.picOffset;
      if (off !== undefined) {
        const img = imageAt(off);
        if (img) { flushRun(); runHtml += img; }
      }
      continue;
    }
    if (c === 0x08) {
      // A drawn-object anchor. A floating picture anchored here (logo/banner/watermark) is placed
      // absolutely inside this paragraph, offset from it and drawn behind the text; the paragraph is
      // marked position:relative. A shape that is also shown inline (a textbox picture) is skipped.
      let injected = false;
      for (const f of floatsByCp.get(cp) ?? []) {
        if (f.story === undefined && inlineImgs.has(f.img)) continue; // already shown inline (its textbox) - don't double it
        flushRun();
        runHtml += floatImg(f);
        injected = true;
      }
      // A plain drawn shape: kept as an invisible marker that carries it back on save.
      // (in a SHAPE field's result the 0x01 fallback picture shows the drawing instead)
      const shape = shapes.get(cp);
      if (shape?.raw && !shape.txids.length && !injected && !inShapeResult) {
        flushRun();
        const editable = shape.pics ? null : editShape(shape.raw, cp);
        if (editable) { runHtml += editable; paraHasFloat = true; continue; }
        const drawn = drawShape(shape.raw, cp) ?? (shape.pics ? carriedPicSvg(shape.raw) : null); // drawn from its type, fill, line and position
        const art = drawn ? editShape(shape.raw, cp, { art: drawn }) : null;
        if (art) { runHtml += art; paraHasFloat = true; continue; }
        runHtml += `<span class="doc-shape" data-doc-shape="${bytesToBase64(shape.raw)}" contenteditable="false">${drawn ?? ""}</span>`;
        if (drawn) paraHasFloat = true;
        continue;
      }
      if (shape && !injected) {
        // The drawing names its stories: a carried box keeps its shape; a carried group puts its
        // shape on the first of its boxes, with how many follow.
        const stories = shape.txids.map((t) => (t >>> 16) - 1).filter((k) => k >= 0 && k < textboxes.length && !usedBoxes.has(k));
        const whole = !!shape.raw && stories.length === shape.txids.length;
        if (inShapeResult && stories.length) shapeBoxShown = true;
        // A single text box: a shape the editor moves, sizes and paints, in place in the text.
        const box = whole && shape.txid && stories.length === 1 && !shape.pics ? editShape(shape.raw!, cp, { text: textboxes[stories[0]!], inline: inShapeField(cp) }) : null;
        if (box) { usedBoxes.add(stories[0]!); flushRun(); runHtml += box; paraHasFloat = true; continue; }
        stories.forEach((k, i) => {
          const div = boxDiv(k, whole && i === 0 ? shape.raw : undefined, inShapeField(cp));
          pendingTextboxes.push(whole && i === 0 && !shape.txid ? div.replace('<div class="docx-textbox"', `<div class="docx-textbox" data-doc-group="${stories.length}"`) : div);
        });
        continue;
      }
      // No floating image placed here: pair the anchor with the next textbox story (placed after
      // this paragraph). A deduped float still falls through to its textbox, which shows the image.
      while (textboxIdx < textboxes.length && usedBoxes.has(textboxIdx)) textboxIdx++;
      if (!injected && textboxIdx < textboxes.length) pendingTextboxes.push(boxDiv(textboxIdx++));
      continue;
    }
    if (c === 0x1f || c === 0x00 || c === 0x03) continue;
    if (c === 0x09) {
      curText += "\t";
      continue;
    }
    // Open / close the tracked-change wrapper as the revision under the caret changes.
    const rev = revAt(cp);
    if ((rev?.key ?? "") !== (curRev?.key ?? "")) {
      flushRun();
      if (curRev) runHtml += `</${curRev.tag}>`;
      if (rev) { runHtml += rev.open; curRev = { tag: rev.tag, key: rev.key }; } else curRev = null;
    }
    // Merge the paragraph's named-style character formatting (base) under the run's own (override),
    // so a run inherits e.g. a bold Title style unless it sets those properties itself.
    const runChp = lookup(charSpans, cpToFc(cp));
    const styleChp = lookup(paraSpans, cpToFc(cp))?.styleChp;
    const style = runStyle(styleChp ? { ...styleChp, ...runChp } : runChp, curHeading > 0) || null;
    if (style !== curStyle) {
      flushRun();
      curStyle = style;
    }
    curText += text[cp];
  }
  if (curText || runHtml || pendingTextboxes.length) flushPara(text.length);
  flushTable();
  // Trailing empty paragraphs go, except a bordered one (a horizontal line).
  while (blocks.length > 1 && blocks[blocks.length - 1].inner === "<br>" && blocks[blocks.length - 1].tag === "p" && !/border-/.test(blocks[blocks.length - 1].attr))
    blocks.pop();
  // Any textbox whose anchor we could not place (e.g. anchored outside the main story) is
  // appended so its content is never silently dropped.
  for (; textboxIdx < textboxes.length; textboxIdx++)
    if (!usedBoxes.has(textboxIdx)) blocks.push({ tag: "", attr: "", inner: boxDiv(textboxIdx) });
  return blocksToHtml(boxFrames(blocks, placeFrame)) || "<p><br></p>";
}

// Detect the leading list marker textutil/our writer emits ("\t•\t" or "\tN.\t"),
// returning the list kind and the content with the marker stripped.
const BULLET_RE = /^\t?[•▪◦‣·]\t/;
const NUMBER_RE = /^\t?\d+[.)]\t/;
function listMarker(inner: string): { kind: "ul" | "ol"; rest: string } | null {
  // The marker is plain text at the very start (an unstyled run), so it precedes any span.
  const plain = inner.replace(/^(\t?)([•▪◦‣·]|\d+[.)])(\t)/, "");
  if (BULLET_RE.test(inner)) return { kind: "ul", rest: plain };
  if (NUMBER_RE.test(inner)) return { kind: "ol", rest: plain };
  return null;
}

// The label template the editor renumbers from, the follow space included.
function numAttr(label: ListLabel): string {
  if (!label.spec) return "";
  const t = label.follow === 2 ? label.spec.t : [...label.spec.t, " "];
  return ` data-rdoc-num="${JSON.stringify({ ...label.spec, t }).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;")}"`;
}

interface Block {
  tag: string;
  attr: string;
  inner: string;
  list?: { ordered: boolean; label: string; ilfo: number }; // a paragraph of a real .doc list
}

// The marker as a CSS string, so the editor shows "2.3.1" or "a)" without it entering the text.
const cssLabel = (s: string): string => `'${s.replace(/\\/g, "\\\\").replace(/'/g, "\\'").replace(/\t/g, " ").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;")}'`;

// Consecutive paragraphs in the same fixed-width frame become one frame shape.
const FRAME_RE = / data-doc-frame="([^"]+)"/;
function boxFrames(blocks: Block[], place: (bytes: Uint8Array, inner: string) => string | null): Block[] {
  const out: Block[] = [];
  const frameOf = (b: Block) => (/^(p|h[1-6])$/.test(b.tag) && !b.list ? FRAME_RE.exec(b.attr)?.[1] : undefined);
  for (let i = 0; i < blocks.length;) {
    const fr = frameOf(blocks[i]);
    let j = i + 1;
    if (fr) while (j < blocks.length && frameOf(blocks[j]) === fr) j++;
    const html = fr ? place(Uint8Array.from(atob(fr), (c) => c.charCodeAt(0)), blocks.slice(i, j).map((b) => `<${b.tag}${b.attr.replace(FRAME_RE, "")}>${b.inner}</${b.tag}>`).join("")) : null;
    if (html) { out.push({ tag: "p", attr: ' class="docx-float-anchor"', inner: html }); i = j; }
    else out.push(blocks[i++]);
  }
  return out;
}

function blocksToHtml(blocks: Block[]): string {
  const out: string[] = [];
  let i = 0;
  while (i < blocks.length) {
    if (blocks[i].list) {
      const tag = blocks[i].list!.ordered ? "ol" : "ul";
      const items: string[] = [];
      const ilfo = blocks[i].list!.ilfo;
      for (; i < blocks.length && blocks[i].list?.ilfo === ilfo; i++) {
        const b = blocks[i];
        const ls = `list-style-type:${b.list!.label.trim() ? cssLabel(b.list!.label) : "none"}`;
        const attr = /style="/.test(b.attr) ? b.attr.replace(/style="/, `style="${ls};`) : `${b.attr} style="${ls}"`;
        items.push(`<li${attr}>${b.inner}</li>`);
      }
      out.push(`<${tag}>${items.join("")}</${tag}>`);
      continue;
    }
    const m = blocks[i].tag === "p" ? listMarker(blocks[i].inner) : null;
    if (m) {
      const kind = m.kind;
      const items: string[] = [];
      while (i < blocks.length && blocks[i].tag === "p") {
        const mm = listMarker(blocks[i].inner);
        if (!mm || mm.kind !== kind) break;
        items.push(`<li>${mm.rest}</li>`);
        i++;
      }
      out.push(`<${kind}>${items.join("")}</${kind}>`);
    } else {
      const b = blocks[i];
      if (b.tag === "table") out.push(`<table${b.attr}>${b.inner}</table>`);
      else if (!b.tag) out.push(b.inner); // already-built markup (a text box)
      else out.push(`<${b.tag}${b.attr}>${b.inner}</${b.tag}>`);
      i++;
    }
  }
  return out.join("");
}
