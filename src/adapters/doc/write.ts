import { readCfb, readCfbStorage, writeCfb, type CfbStorage } from "./cfb";
import { tocInstr } from "../../core/toc";
import { FC } from "./fib";
import { docDefaultLang, docDop, docHeadingStyles, docSourceNormal, docListSource, docNoteSprms, docParaStyles, type DocParaStyle, type ListSource } from "./read";
import { B64, b64 } from "./templates";
import type { Note, PageGeometry } from "../../core/types";
import { blockBorders, imageSizePx, type BlockBorderSide } from "../../core/util";
import { blocksFromBody } from "../docx/shapes";
import { buildShapeRaw, placeArtRaw } from "./shape-records";
import { frameBytes } from "./frames";
import { buildFFData, newFFData, parseFFData } from "./formfield";
import { EMPTY_TEXT, fieldOf, textOf } from "../../core/feature/form-fields";
import { splitRaw } from "./shape-html";
import { linkFlags, lookProps, picfBlip, picfLink, setPicfLink, setPicfLook, type LookPatch } from "./picf";
import { parseCrop, parsePictureBorder, uncroppedUrl } from "../../core/picture-look";
import { readShape } from "./shapes";
import { equationStorage, mathmlToMtefModel, writeMtef, equationNative } from "./mtef-write";
import { equationPreview } from "./eq-preview";
import { zlibSync } from "fflate";
import { defaultLevel, isStyledTree, nfcOf, treeLevels, type LevelSpec } from "../../core/liststyle";

// A comment reduced to what the binary stores: an author name plus plain-text body.
export interface DocComment {
  id: string;
  author: string;
  text: string;
  date?: string; // ISO date (and time), written to the comment's ATRDPost10
}

// The subdocuments appended after the main text, in the CP order Word lays them out.
type SubKind = "footnote" | "comment" | "endnote";

// Write half of the .doc adapter: richdoc's edited HTML -> a from-scratch Word 97-2003
// binary. We reuse a known-good FIB and the content-independent stylesheet / font table /
// property-set streams captured from a real `textutil` file, and build the content-
// dependent structures ourselves: the text stream, the piece table (Clx), the CHPX/PAPX
// formatted-disk-page runs, their PlcfBte locators, and the section table. Validated by
// having macOS `textutil` (Apple's real Word engine) read the output back.

const TEXT_START = 1536; // fc where the FIB template ends and the text begins

interface Run {
  text: string;
  eqBlock?: boolean; // part of a display equation: written in its own centred paragraph
  b: boolean;
  i: boolean;
  u: boolean;
  strike: boolean;
  caps?: boolean; // sprmCFCaps
  smallCaps?: boolean; // sprmCFSmallCaps
  sizeHalf?: number; // font size in half-points
  color?: number; // packed RR | GG<<8 | BB<<16
  font?: string; // font family name
  highlight?: number; // highlight palette index (1..16)
  shd?: number; // run shading, packed like color (sprmCShd)
  iss?: number; // 1 superscript, 2 subscript (sprmCIss)
  vanish?: boolean; // hidden text (sprmCFVanish)
  dstrike?: boolean; // double strikethrough (sprmCFDStrike)
  kul?: number; // underline kind other than single (sprmCKul)
  dxaSpace?: number; // character spacing in twips (sprmCDxaSpace)
  special?: boolean; // sprmCFSpec: a special character (footnote/endnote ref auto-number)
  fnRef?: { id: string; kind: SubKind }; // an inline reference (note or comment) in the main text
  bookmark?: { name: string; end: boolean }; // a bookmark boundary; contributes no text
  cmtRange?: { id: string; end: boolean }; // where a commented range opens or closes
  image?: { bytes: Uint8Array; mime: string; wTwips: number; hTwips: number; look?: LookPatch }; // an inline picture
  shape?: Uint8Array; // a drawn shape carried from the source: its FSPA + OfficeArt container
  txbx?: Para[][]; // with shape: the stories of its text boxes (one, or a group's several)
  txids?: number[]; // those stories' ids in the written file ((index + 1) << 16)
  z?: number; // with shape: its place in the drawing order
  float?: FloatPic; // an anchored floating picture (0x08): FSPA rect and flags
  formData?: Uint8Array; // a form field's data (NilPICFAndBinData), written to the Data stream
  rawPic?: Uint8Array; // a source picture's PICF, written to the Data stream as it was
  oleId?: number; // on an EMBED field separator: the ObjectPool storage id of its object
  picLoc?: number; // sprmCPicLocation: this picture's offset in the Data stream (set during assembly)
  fldFlt?: number; // on a 0x13 field-begin char: the field type (PAGE=33, NUMPAGES=26, TOC=13, EQ=49, HYPERLINK=88)
  rev?: "ins" | "del"; // a tracked insertion / deletion
  rmAuthor?: string;
  rmDate?: string;
}
// Word field-type ids for the docx-field spans the editor emits. AUTHOR/FILENAME/DATE/TIME let
// Word/LibreOffice recognise the field type; PAGE/NUMPAGES are also recomputed by the engine.
const FIELD_TYPE: Record<string, number> = {
  PAGE: 33, NUMPAGES: 26, DATE: 31, TIME: 32, AUTHOR: 17, FILENAME: 29, TITLE: 15, SUBJECT: 16, KEYWORDS: 18, COMMENTS: 19,
  LASTSAVEDBY: 20, CREATEDATE: 21, SAVEDATE: 22, PRINTDATE: 23, REVNUM: 24, EDITTIME: 25, NUMWORDS: 27, NUMCHARS: 28, FILESIZE: 69,
};
interface Para {
  align: number; // 0 left, 1 center, 2 right, 3 justify
  runs: Run[];
  istd: number; // paragraph style index (0 = Normal, 1..6 = Heading 1..6)
  list?: { ordered: boolean; ilvl: number; ilfo?: number; def?: number; viaStyle?: boolean; hstyle?: number }; // sprmPIlfo / sprmPIlvl; ilfo set = the source's list; viaStyle = through the paragraph style
  indentTwips?: number; // left indent in twips
  spaceBeforeTw?: number; // space above the paragraph (twips) -> sprmPDyaBefore
  borders?: BlockBorderSide[]; // paragraph borders -> sprmPBrcTop80.. and sprmPBrcTop..
  spaceAfterTw?: number; // space below the paragraph (twips) -> sprmPDyaAfter
  endChar?: number; // paragraph terminator (0x0D normally, 0x07 for table cells/rows)
  // depth: nesting level (1 = top table); a nested cell/row ends on 0x0D with the inner flags.
  table?: { cell?: boolean; ttp?: boolean; cols?: number; shd?: (number | null)[]; header?: boolean; depth?: number; width?: number; tc?: TcLayout[]; look?: TableLook; rowH?: number };
  noteBoundary?: SubKind; // first para of a note/comment (or its subdoc's trailing mark)
  hddStory?: number; // first paragraph of header/footer story slot 0..5 (even/odd/first)
  boxStory?: { part: 0 | 1; k: number }; // first paragraph of text box story k (k = count: the closing mark); part 1 = headers
  frame?: Uint8Array; // positioned-frame sprms carried from the source
  tocTab?: boolean; // a TOC entry: right tab with dot leader at the text edge for its page number
  secBreak?: PageGeometry; // this paragraph ends a section with this geometry
  secBands?: { header?: string; footer?: string }; // ...and its own header / footer keys
  styleName?: string; // a named paragraph style of the source (data-rdoc-style)
  firstLineTw?: number; // first-line indent (negative = hanging) -> sprmPDxaLeft1
  rightTw?: number; // right indent -> sprmPDxaRight
  line?: { dya: number; mult: boolean }; // line spacing -> sprmPDyaLine
  shd?: string; // paragraph shading "rrggbb" -> sprmPShd80 + sprmPShd
  keep?: boolean; // keep lines together -> sprmPFKeep
  keepNext?: boolean; // keep with next -> sprmPFKeepFollow
  widowOff?: boolean; // widow control switched off -> sprmPFWidowControl 0
  bidi?: boolean; // right-to-left paragraph -> sprmPFBiDi
  bidiJc?: number; // its logical alignment (0 start, 1 centre, 2 end, 3 justify) -> sprmPJc
  tabs?: { pos: number; jc: number; tlc: number }[]; // custom tab stops (twips) -> sprmPChgTabsPapx
}

// The engine's SecGeom JSON (px) on a section-boundary paragraph -> a PageGeometry for buildSepx.
function secGeomToPage(json: string): PageGeometry | undefined {
  try {
    const s = JSON.parse(json) as Record<string, number | undefined>;
    if (s.w == null || s.h == null) return undefined;
    const g: PageGeometry = { widthPx: s.w, heightPx: s.h, margin: { top: s.mt ?? 96, right: s.mr ?? 96, bottom: s.mb ?? 96, left: s.ml ?? 96 } };
    if (s.cols) { g.columns = s.cols; g.columnGapPx = s.colGap; }
    if (s.vertical) g.vertical = true;
    if (s.rtl) g.rtl = true;
    const x = s as unknown as Partial<PageGeometry>;
    for (const k of ["start", "colSep", "colWidths", "colSpaces", "gutter"] as const) if (x[k] != null) (g as unknown as Record<string, unknown>)[k] = x[k];
    if (s.hdrDist != null) g.headerFromPx = s.hdrDist;
    if (s.ftrDist != null) g.footerFromPx = s.ftrDist;
    return g;
  } catch {
    return undefined;
  }
}

const HEADING_SIZE = [48, 36, 28, 24, 22, 20]; // h1..h6 in half-points

// ---------------------------------------------------------------------------
// HTML -> paragraph/run model
// ---------------------------------------------------------------------------

interface Fmt {
  b: boolean;
  i: boolean;
  u: boolean;
  strike: boolean;
  caps?: boolean;
  smallCaps?: boolean;
  sizeHalf?: number;
  color?: number;
  font?: string;
  highlight?: number;
  shd?: number;
  iss?: number;
  vanish?: boolean;
  dstrike?: boolean;
  kul?: number;
  dxaSpace?: number;
  rev?: "ins" | "del"; // a tracked insertion / deletion
  rmAuthor?: string;
  rmDate?: string;
}

// Word's 16-entry highlight palette (index -> #rrggbb), for nearest-colour matching.
const HIGHLIGHT_PALETTE: [number, number][] = [
  [1, 0x000000], [2, 0x0000ff], [3, 0x00ffff], [4, 0x00ff00], [5, 0xff00ff], [6, 0xff0000],
  [7, 0xffff00], [8, 0xffffff], [9, 0x000080], [10, 0x008080], [11, 0x008000], [12, 0x800080],
  [13, 0x800000], [14, 0x808000], [15, 0x808080], [16, 0xc0c0c0],
];
function nearestHighlight(rgb: number): number {
  const r = (rgb >> 16) & 0xff;
  const g = (rgb >> 8) & 0xff;
  const b = rgb & 0xff;
  let best = 7;
  let bestD = Infinity;
  for (const [idx, c] of HIGHLIGHT_PALETTE) {
    const d = ((c >> 16) & 0xff) - r;
    const d2 = ((c >> 8) & 0xff) - g;
    const d3 = (c & 0xff) - b;
    const dist = d * d + d2 * d2 + d3 * d3;
    if (dist < bestD) {
      bestD = dist;
      best = idx;
    }
  }
  return best;
}

function parseColor(v: string): number | undefined {
  const m = v.trim().match(/^#?([0-9a-f]{6})$/i);
  if (m) {
    const n = parseInt(m[1], 16);
    return ((n >> 16) & 0xff) | (n & 0xff00) | ((n & 0xff) << 16); // -> RR,GG,BB order below
  }
  const rgb = v.match(/rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)/i);
  if (rgb) return Number(rgb[1]) | (Number(rgb[2]) << 8) | (Number(rgb[3]) << 16);
  return undefined;
}

function applyInlineStyle(f: Fmt, el: Element): Fmt {
  const out = { ...f };
  const tag = el.tagName.toLowerCase();
  if (tag === "b" || tag === "strong") out.b = true;
  if (tag === "i" || tag === "em") out.i = true;
  if (tag === "u") out.u = true;
  if (tag === "s" || tag === "strike" || tag === "del") out.strike = true;
  const style = el.getAttribute("style") || "";
  const fw = /font-weight:\s*(bold|[6-9]00)/i.test(style);
  if (fw) out.b = true;
  if (/font-style:\s*italic/i.test(style)) out.i = true;
  if (/text-decoration:[^;]*underline/i.test(style)) out.u = true;
  if (/text-decoration:[^;]*line-through/i.test(style)) out.strike = true;
  const tt = style.match(/text-transform:\s*([\w-]+)/i), fv = style.match(/font-variant:\s*([\w-]+)/i);
  if (tt) out.caps = tt[1]!.toLowerCase() === "uppercase"; // "none" turns off an outer setting
  if (fv) out.smallCaps = fv[1]!.toLowerCase() === "small-caps";
  const size = style.match(/font-size:\s*([\d.]+)pt/i);
  if (size) out.sizeHalf = Math.round(parseFloat(size[1]) * 2);
  const col = style.match(/(?:^|[;\s])color:\s*([^;]+)/i);
  if (col) {
    const c = parseColor(col[1]);
    if (c !== undefined) out.color = c;
  }
  const fam = style.match(/font-family:\s*([^;]+)/i);
  if (fam) out.font = fam[1].trim().replace(/^['"]|['"]$/g, "").split(",")[0].trim();
  const bg = style.match(/(?:background-color|background):\s*([^;]+)/i);
  if (bg) {
    const c = parseColor(bg[1]);
    // A highlight colour stays a highlight; any other colour is run shading, kept exactly.
    if (c !== undefined) {
      const rgb = ((c & 0xff) << 16) | (c & 0xff00) | ((c >> 16) & 0xff);
      const hi = nearestHighlight(rgb);
      if (HIGHLIGHT_PALETTE.some(([i, v]) => i === hi && v === rgb)) { out.highlight = hi; out.shd = undefined; }
      else { out.shd = c; out.highlight = undefined; }
    }
  }
  if (tag === "mark") out.highlight = out.highlight ?? 7;
  if (tag === "sup") out.iss = 1;
  if (tag === "sub") out.iss = 2;
  const va = style.match(/vertical-align:\s*(super|sub|baseline)/i)?.[1]?.toLowerCase();
  if (va) out.iss = va === "super" ? 1 : va === "sub" ? 2 : 0;
  if (el.classList.contains("docx-dstrike")) out.dstrike = true;
  if (el.classList.contains("docx-hidden")) out.vanish = true;
  const ds = style.match(/text-decoration-style:\s*(\w+)/i)?.[1]?.toLowerCase();
  const thick = /text-decoration-thickness:\s*[2-9]/i.test(style);
  if (ds || thick) out.kul = ({ double: 3, dotted: thick ? 20 : 4, dashed: thick ? 23 : 7, wavy: thick ? 27 : 11 } as Record<string, number>)[ds ?? ""] ?? (thick ? 6 : 1);
  const ls = style.match(/letter-spacing:\s*(-?[\d.]+)(pt|px)/i);
  if (ls) out.dxaSpace = Math.round(parseFloat(ls[1]!) * (ls[2]!.toLowerCase() === "pt" ? 20 : 15));
  return out;
}

function mkRun(text: string, f: Fmt): Run {
  return { text, b: f.b, i: f.i, u: f.u, strike: f.strike, caps: f.caps, smallCaps: f.smallCaps, sizeHalf: f.sizeHalf, color: f.color, font: f.font, highlight: f.highlight, shd: f.shd, iss: f.iss, vanish: f.vanish, dstrike: f.dstrike, kul: f.kul, dxaSpace: f.dxaSpace, rev: f.rev, rmAuthor: f.rmAuthor, rmDate: f.rmDate };
}

// An <img> becomes a picture placeholder run (0x01, special) carrying the decoded image bytes
// and its display size in twips. Only embeddable raster blips (PNG/JPEG) are kept; anything
// else (an external URL, a metafile) is dropped, as the reader cannot round-trip it either.
function imageRun(el: HTMLImageElement, f: Fmt): Run | null {
  const dec = decodeDataUrl(uncroppedUrl(el.getAttribute("src") || ""));
  if (!dec) return null;
  const kind = BLIP_KINDS[dec.mime];
  if (!kind || dec.mime === "image/gif") return null; // GIF has no valid MS blip slot
  const [wPx, hPx] = imageSizePx(dec.bytes);
  const styleW = parseFloat((el.getAttribute("style")?.match(/width:\s*([\d.]+)px/) || [])[1] || "");
  const styleH = parseFloat((el.getAttribute("style")?.match(/height:\s*([\d.]+)px/) || [])[1] || "");
  const w = Number(el.getAttribute("width")) || styleW || wPx || 96;
  const h = Number(el.getAttribute("height")) || styleH || hPx || 96;
  return { ...mkRun("\x01", f), special: true, image: { bytes: dec.bytes, mime: dec.mime, wTwips: Math.round(w * 15), hTwips: Math.round(h * 15), look: pictureLookOf(el) } };
}

/** The look the editor set on a picture (crop, rotation, flips, border); unset parts are left out. */
function pictureLookOf(el: Element): LookPatch {
  const look: LookPatch = {};
  const crop = el.getAttribute("data-rdoc-crop"), rot = el.getAttribute("data-rdoc-rot"), flip = el.getAttribute("data-rdoc-flip"), border = el.getAttribute("data-rdoc-border");
  if (crop !== null) look.crop = parseCrop(crop);
  if (rot !== null) look.rot = Number(rot) || 0;
  if (flip !== null) look.flip = flip;
  if (border !== null) look.line = parsePictureBorder(border);
  return look;
}

/** A source PICF with the editor's look on its shape (a picture never touched keeps its own). */
function lookPicf(raw: Uint8Array, el: Element): Uint8Array {
  const look = pictureLookOf(el);
  return Object.keys(look).length ? setPicfLook(raw, look) : raw;
}

// A floating picture: its blip record and BSE type (none for a link with no stored copy), the
// object (ObjectPool id) or file it stands for, and its FSPA rectangle and flags.
interface FloatPic { blip: { rec: Uint8Array; bt: number } | null; ole?: number; link?: string; xTw: number; yTw: number; wTw: number; hTw: number; fl: number; look?: LookPatch }

// The picture a floating drawing shows: a PNG or JPEG as shown, else the blip read with it.
function floatBlip(el: HTMLElement): { rec: Uint8Array; bt: number } | null {
  const dec = decodeDataUrl(uncroppedUrl(el.getAttribute("src") || ""));
  const kind = dec && dec.mime !== "image/gif" ? BLIP_KINDS[dec.mime] : undefined;
  if (dec && kind) {
    const rec = new Buf();
    escherHeader(rec, kind.inst, 0, kind.type, 16 + 1 + dec.bytes.length);
    rec.bytes(blipUid(dec.bytes)); rec.u8(0xff); rec.bytes(dec.bytes);
    return { rec: rec.done(), bt: kind.bt };
  }
  const own = el.getAttribute("data-doc-blip"), pic = el.getAttribute("data-doc-pic");
  const rec = own ? b64Bytes(own) : pic ? picfBlip(b64Bytes(pic)) : null;
  const bt = rec && rec.length >= 8 ? BLIP_BT[new DataView(rec.buffer, rec.byteOffset).getUint16(2, true)] : undefined;
  return rec && bt ? { rec, bt } : null;
}

// A wrapped or floating <img data-rdoc-wrap> becomes an anchored drawn-object run (0x08, special)
// carrying the image and its FSPA rectangle and flags. A picture whose layout is as read keeps its
// stored anchor (only its size follows); otherwise it is placed as the layout says: a free one at
// its offset, a wrapped one at the top of its paragraph, across the column by its alignment.
// An embedded object or a linked picture floats the same way, its shape naming the object or file.
function floatRun(el: HTMLElement, f: Fmt): Run | null {
  const blip = floatBlip(el);
  const link = el.getAttribute("data-rdoc-link") ?? undefined;
  if (!blip && link === undefined) return null;
  const oleId = el.classList.contains("doc-ole") ? Number(el.getAttribute("data-doc-ole")) : NaN;
  const ole = Number.isFinite(oleId) && writeCtx.ole(oleId) ? oleId : undefined;
  if (ole !== undefined) writeCtx.used.add(ole);
  // The object's EMBED field goes in its shape's text box story, around its preview.
  let txbx: Para[][] | undefined;
  if (ole !== undefined) {
    const instr = el.getAttribute("data-doc-ole-instr") || "";
    const pic = el.getAttribute("data-doc-pic");
    const raw = pic ? b64Bytes(pic) : floatPicf(el);
    const runs: Run[] = [{ ...mkRun("\x13", f), special: true, fldFlt: 58 }, mkRun(/^\s*EMBED\b/i.test(instr) ? instr : " EMBED ", f), { ...mkRun("\x14", f), special: true, oleId: ole }];
    if (raw) runs.push({ ...mkRun("\x01", f), special: true, rawPic: raw });
    runs.push({ ...mkRun("\x15", f), special: true });
    txbx = [[{ align: 0, runs, istd: 0 }]];
  }
  const tw = (v: string | null) => Math.round((parseFloat(v || "") || 0) * 15);
  const st = el.style;
  const dec = decodeDataUrl(uncroppedUrl(el.getAttribute("src") || ""));
  const [wPx, hPx] = dec ? imageSizePx(dec.bytes) : [0, 0];
  const wTw = tw(el.getAttribute("width")) || tw(st.width) || Math.round((wPx || 96) * 15);
  const hTw = tw(el.getAttribute("height")) || tw(st.height) || Math.round((hPx || 96) * 15);
  const wrap = el.getAttribute("data-rdoc-wrap") || "square";
  const align = el.getAttribute("data-rdoc-align") || "left";
  const free = wrap === "behind" || wrap === "front";
  const pos = free ? `${el.getAttribute("data-rdoc-x") ?? ""},${el.getAttribute("data-rdoc-y") ?? ""}` : ",";
  const a = (el.getAttribute("data-doc-anchor") || "").split(",");
  let xTw: number, yTw: number, fl: number;
  if (a.length === 7 && a[3] === wrap && a[4] === align && `${a[5]},${a[6]}` === pos) {
    xTw = Number(a[0]) || 0; yTw = Number(a[1]) || 0; fl = Number(a[2]) & 0xffff;
  } else {
    let bx = 2, by = 2;
    if (free) {
      xTw = tw(el.getAttribute("data-rdoc-x") ?? st.left); yTw = tw(el.getAttribute("data-rdoc-y") ?? st.top);
      const relh = el.getAttribute("data-rdoc-relh"), relv = el.getAttribute("data-rdoc-relv");
      bx = relh === "page" ? 1 : 0;
      by = relv === "page" ? 1 : relv === "margin" ? 0 : 2;
    } else {
      const col = Math.round(writeCtx.colW * 15);
      xTw = align === "right" ? col - wTw : align === "center" ? Math.round((col - wTw) / 2) : 0;
      yTw = 0;
    }
    const wr = free ? 3 : wrap === "topbottom" ? 1 : wrap === "tight" ? 4 : 2;
    fl = (bx << 1) | (by << 3) | (wrap === "behind" ? 0x4000 : 0) | (wr << 5);
  }
  // Turned by 45 to 135 degrees (or 225 to 315): the anchor turned a quarter about its centre.
  const turn = ((((Number(el.getAttribute("data-rdoc-rot")) || 0) % 360) + 360) % 360);
  const quarter = (turn >= 45 && turn < 135) || (turn >= 225 && turn < 315);
  const wasQuarter = el.hasAttribute("data-doc-turned") && a.length === 7 && xTw === (Number(a[0]) || 0) && yTw === (Number(a[1]) || 0);
  if (quarter || wasQuarter) {
    const cx = xTw + (wasQuarter ? hTw : wTw) / 2, cy = yTw + (wasQuarter ? wTw : hTw) / 2;
    const [bw, bh] = quarter ? [hTw, wTw] : [wTw, hTw];
    xTw = Math.round(cx - bw / 2); yTw = Math.round(cy - bh / 2);
    if (quarter) return { ...mkRun("\x08", f), special: true, float: { blip, ole, link, xTw, yTw, wTw: bw, hTw: bh, fl, look: ole === undefined ? pictureLookOf(el) : undefined }, txbx };
  }
  return { ...mkRun("\x08", f), special: true, float: { blip, ole, link, xTw, yTw, wTw, hTw, fl, look: ole === undefined ? pictureLookOf(el) : undefined }, txbx };
}

/** A PICF for a picture read as a float and put in line: its blip, and the file it links to. */
function floatPicf(el: HTMLElement): Uint8Array | null {
  const own = el.getAttribute("data-doc-blip");
  const rec = own ? b64Bytes(own) : null;
  const bt = rec && rec.length >= 8 ? BLIP_BT[new DataView(rec.buffer, rec.byteOffset).getUint16(2, true)] : undefined;
  const link = el.getAttribute("data-rdoc-link");
  if (!(rec && bt) && link === null) return null;
  const [w, h] = imgDims(el);
  const raw = picfData(rec && bt ? { rec, bt } : null, Math.round((w || 96) * 15), Math.round((h || 96) * 15));
  return link === null ? raw : setPicfLink(raw, link);
}

/** An image's size in px: its width / height attributes (what the resize handle sets), else its style. */
function imgDims(el: HTMLElement): [number, number] {
  return [Number(el.getAttribute("width")) || parseFloat(el.style.width) || 0, Number(el.getAttribute("height")) || parseFloat(el.style.height) || 0];
}

/** A source picture's PICF scaled to a new display size in px (one side alone keeps the aspect):
 *  its blip is kept as stored. */
/** A linked picture's PICF as the editor left it: linked elsewhere, or embedded (its stored copy kept). */
function relinkPicf(raw: Uint8Array, el: Element): Uint8Array {
  const had = el.tagName === "IMG" ? picfLink(raw) : null; // the editor shows a linked picture as an <img>
  if (had === null) return raw;
  const link = el.getAttribute("data-rdoc-link");
  if (link === had) return raw;
  if (link === null && el.hasAttribute("data-rdoc-nodata")) return raw; // nothing stored to keep
  return setPicfLink(raw, link);
}

export function scalePicf(raw: Uint8Array, wPx: number, hPx: number): Uint8Array {
  if (raw.length < 68 || !(wPx > 0 || hPx > 0)) return raw;
  const out = raw.slice();
  const dv = new DataView(out.buffer);
  const g = (o: number) => dv.getInt16(o, true);
  const bw = g(28) - g(36) - g(40), bh = g(30) - g(38) - g(42);
  if (bw <= 0 || bh <= 0) return raw;
  const curW = (bw * (dv.getUint16(32, true) || 1000)) / 1000, curH = (bh * (dv.getUint16(34, true) || 1000)) / 1000;
  if (!(wPx > 0)) wPx = (hPx * curW) / curH;
  if (!(hPx > 0)) hPx = (wPx * curH) / curW;
  const clamp = (v: number) => Math.max(1, Math.min(65535, Math.round(v)));
  dv.setUint16(32, clamp((wPx * 15 * 1000) / bw), true);
  dv.setUint16(34, clamp((hPx * 15 * 1000) / bh), true);
  return out;
}

const BR_BLOCKS = new Set(["p", "h1", "h2", "h3", "h4", "h5", "h6", "li", "div", "blockquote", "pre", "td", "th", "body"]);
/** Whether nothing with content follows this <br> before the end of its block. */
function trailingBr(el: Element): boolean {
  for (let n: Element | null = el; n; n = n.parentElement) {
    for (let s = n.nextSibling; s; s = s.nextSibling) if (s.nodeType !== 3 || s.textContent) return false;
    if (BR_BLOCKS.has(n.parentElement?.tagName.toLowerCase() ?? "body")) return true;
  }
  return true;
}

function b64Bytes(s: string): Uint8Array {
  const bin = atob(s);
  return Uint8Array.from(bin, (ch) => ch.charCodeAt(0));
}

// The source file's embedded objects for the write in progress, and the ones the body still uses.
type HeadingStyle = { sizeHalf?: number; font?: string; b?: boolean; i?: boolean };
// headings: the source's Heading 1..9 styles, which heading runs and styles follow
// listDefs: one nine-level list per list tree that needs its own (numbered or styled).
// colW: the text column's width in px; storyDepth > 0 inside a story that holds no text boxes;
// reorder: a shape was brought forward or sent back, so the drawing follows the shapes' z.
const writeCtx: { ole: (id: number) => CfbStorage | null; used: Set<number>; eqs: Map<number, CfbStorage>; poolIds: Set<number>; headings: Map<number, HeadingStyle>; listDefs: ListDef[]; colW: number; storyDepth: number; reorder: boolean; paraStyles: Map<string, DocParaStyle> } = { ole: () => null, used: new Set(), eqs: new Map(), poolIds: new Set(), headings: new Map(), listDefs: [], colW: 624, storyDepth: 0, reorder: false, paraStyles: new Map() };

// A shape of the editor's (a carried .doc shape, or a new one): its anchor run, its text box
// story with it. Untouched, it keeps its source bytes; edited or new, its records are rebuilt.
function shapeRuns(el: HTMLElement, f: Fmt): Run[] {
  // A drawing the editor only places: as stored, under a new anchor once moved, sized or rewrapped.
  if (el.hasAttribute("data-doc-art")) {
    const raw = b64Bytes(el.getAttribute("data-doc-shape") ?? "");
    const dirty = el.getAttribute("data-shape-dirty") ?? "";
    const shape = /\b(look|pos|wrap)\b/.test(dirty) ? placeArtRaw(el, { colW: writeCtx.colW }, raw) : raw;
    if (/\bz\b/.test(dirty)) writeCtx.reorder = true;
    return shape && shape.length > 34 ? [{ ...mkRun("\x08", f), special: true, shape, z: Number(el.getAttribute("data-shape-z")) || undefined }] : [];
  }
  const body = el.querySelector<HTMLElement>(":scope > .docx-shape-box > .docx-shape-body");
  const dirty = el.getAttribute("data-shape-dirty") ?? "";
  const src = el.getAttribute("data-doc-shape");
  const srcRaw = src ? b64Bytes(src) : undefined;
  const parts = srcRaw ? splitRaw(srcRaw) : null;
  const srcText = !!parts && !!readShape(parts.c)?.props.has(0x0080);
  // An empty body on a shape that had no text (or a new drawn shape) stores no text box.
  const empty = !!body && !(body.textContent ?? "").trim() && !body.querySelector("img");
  const hasText = !!body && writeCtx.storyDepth === 0 && !(empty && (src ? !srcText : el.hasAttribute("data-shape-prst")));
  const keep = !!src && !el.hasAttribute("data-shape-new") && !/\b(look|pos|wrap|adj)\b/.test(dirty) && (!parts || hasText === srcText);
  const shape = keep ? srcRaw! : buildShapeRaw(el, { colW: writeCtx.colW }, hasText);
  if (!shape) return [];
  if (/\bz\b/.test(dirty)) writeCtx.reorder = true;
  let txbx: Para[][] | undefined;
  if (hasText) {
    const div = document.createElement("div");
    div.appendChild(blocksFromBody(body!));
    writeCtx.storyDepth++;
    try { txbx = [parseHtml(div.innerHTML)]; } finally { writeCtx.storyDepth--; }
  }
  const z = Number(el.getAttribute("data-shape-z")) || undefined;
  const anchor: Run = { ...mkRun("\x08", f), special: true, shape, txbx, z };
  // Laid out in line, as read: in a SHAPE field's result.
  if (el.hasAttribute("data-shape-wrap") || el.getAttribute("data-doc-inline") !== "1") return [anchor];
  return [{ ...mkRun("\x13", f), special: true, fldFlt: 95 }, mkRun(" SHAPE  \\* MERGEFORMAT ", f), { ...mkRun("\x14", f), special: true }, anchor, { ...mkRun("\x15", f), special: true }];
}

function collectRuns(node: Node, f: Fmt, runs: Run[]): void {
  for (const child of Array.from(node.childNodes)) {
    if (child.nodeType === 3) {
      const text = child.textContent ?? "";
      if (text) runs.push(mkRun(text, f));
    } else if (child.nodeType === 1) {
      const el = child as Element;
      const tag = el.tagName.toLowerCase();
      if (tag === "br") {
        // A line break inside the paragraph is Word's 0x0B; the last <br> of a block only holds it open.
        runs.push({ text: trailingBr(el) ? "" : "\x0b", b: f.b, i: f.i, u: f.u, strike: f.strike, sizeHalf: f.sizeHalf, color: f.color });
        continue;
      }
      if (el.hasAttribute("data-rdoc-colbreak")) {
        runs.push(mkRun("\x0e", f)); // 0x0E column break
        continue;
      }
      if (el.getAttribute("data-docx-pagebreak") || el.classList.contains("docx-pagebreak")) {
        runs.push(mkRun("\f", f)); // 0x0C page break
        continue;
      }
      if (tag === "sup" && el.classList.contains("docx-fnref")) {
        const kind = el.getAttribute("data-fn-kind") === "endnote" ? "endnote" : "footnote";
        const id = el.getAttribute("data-fn-id") || "";
        runs.push({ ...mkRun("\x02", f), special: true, fnRef: { id, kind }, iss: 1 }); // a note mark is raised
        continue;
      }
      if (el.classList.contains("docx-comment-ref")) {
        const id = el.getAttribute("data-comment-id") || "";
        runs.push({ ...mkRun("\x05", f), special: true, fnRef: { id, kind: "comment" } });
        continue; // the emoji glyph inside the ref is not part of the text
      }
      if (el.classList.contains("docx-bookmark") || el.classList.contains("docx-bookmark-end")) {
        // A bookmark boundary. It carries no text, so it is recorded as an empty run whose
        // position the assembler reads off as a character position.
        const end = el.classList.contains("docx-bookmark-end");
        const name = el.getAttribute(end ? "data-rdoc-bm-end" : "data-rdoc-bm") || el.getAttribute("data-rdoc-bm-id") || "";
        if (name) runs.push({ ...mkRun("", f), bookmark: { name, end } });
        continue;
      }
      if (el.classList.contains("docx-cmark")) continue; // docx comment markers carry no text
      if (el.classList.contains("rdoc-field")) {
        runs.push(...formFieldRuns(el as HTMLElement, f));
        continue;
      }
      if (el.classList.contains("doc-formfield")) {
        // A legacy dropdown / checkbox: the field again, its state from the source data.
        const kind = el.getAttribute("data-ff-kind") === "FORMCHECKBOX" ? "FORMCHECKBOX" : "FORMDROPDOWN";
        const bin = atob(el.getAttribute("data-ff") || "");
        const data = Uint8Array.from(bin, (ch) => ch.charCodeAt(0));
        runs.push({ ...mkRun("\x13", f), special: true, fldFlt: kind === "FORMCHECKBOX" ? 71 : 83 });
        runs.push(mkRun(` ${kind} `, f));
        runs.push({ ...mkRun("\x01", f), special: true, formData: data });
        runs.push({ ...mkRun("\x15", f), special: true });
        continue;
      }
      if (el.classList.contains("docx-shape")) {
        runs.push(...shapeRuns(el as HTMLElement, f));
        continue;
      }
      if (el.classList.contains("doc-shape")) {
        const bin = atob(el.getAttribute("data-doc-shape") || "");
        if (bin.length > 34) runs.push({ ...mkRun("\x08", f), special: true, shape: Uint8Array.from(bin, (ch) => ch.charCodeAt(0)) });
        continue;
      }
      if (el.classList.contains("doc-numlabel")) continue; // a heading's shown number comes from its list
      if (el.classList.contains("docx-eq-raw")) continue; // an unrecoverable imported equation: drop the marker
      if (el.classList.contains("docx-eq")) {
        // A new equation: a new Equation 3.0 object.
        const math = el.querySelector("math");
        if (math) runs.push(...blockEq(equationRuns(math, newPoolId(), " EMBED Equation.3  ", f), math));
        continue;
      }
      if (el.classList.contains("docx-comment")) {
        // A comment range wrapper: keep the text it spans, and record where the range opens
        // and closes so the comment highlights that text rather than collapsing to its mark.
        const id = el.getAttribute("data-comment-id") || "";
        if (id) runs.push({ ...mkRun("", f), cmtRange: { id, end: false } });
        collectRuns(el, f, runs);
        if (id) runs.push({ ...mkRun("", f), cmtRange: { id, end: true } });
        continue;
      }
      const rawAttr = el.getAttribute("data-doc-pic");
      if (el.classList.contains("doc-ole")) {
        // An embedded object: the EMBED field again around its preview, its storage copied over.
        const id = Number(el.getAttribute("data-doc-ole"));
        const instr = el.getAttribute("data-doc-ole-instr") || "";
        // Wrapped or floating: an anchored drawing whose shape names the object.
        if (tag === "img" && el.getAttribute("data-rdoc-wrap")) {
          const fr = floatRun(el as HTMLElement, f);
          if (fr) runs.push(fr);
          continue;
        }
        let raw = rawAttr ? b64Bytes(rawAttr) : floatPicf(el as HTMLElement);
        // Resized: its preview's PICF scaled, the object data untouched.
        const [ow, oh] = tag === "img" ? imgDims(el as HTMLElement) : [0, 0];
        if (raw && ow && oh && `${Math.round(ow)},${Math.round(oh)}` !== el.getAttribute("data-doc-size")) raw = scalePicf(raw, ow, oh);
        if (el.hasAttribute("data-doc-ole-eq")) {
          // An equation removed from its object: the object goes too.
          const eq = el.querySelector(".docx-eq");
          if (!eq) continue;
          // Re-edited: the same object with its Equation Native stream and preview written again.
          const math = eq.querySelector("math");
          if (eq.hasAttribute("data-latex") && math) { runs.push(...blockEq(equationRuns(math, id, /^\s*EMBED\b/i.test(instr) ? instr : " EMBED Equation.3  ", f), math)); continue; }
        }
        const from = runs.length;
        const eqMath = el.hasAttribute("data-doc-ole-eq") ? el.querySelector(".docx-eq math") : null;
        if (writeCtx.ole(id) && /^\s*EMBED\b/i.test(instr)) {
          writeCtx.used.add(id);
          runs.push({ ...mkRun("\x13", f), special: true, fldFlt: 58 });
          runs.push(mkRun(instr, f));
          runs.push({ ...mkRun("\x14", f), special: true, oleId: id });
          if (raw) runs.push({ ...mkRun("\x01", f), special: true, rawPic: raw });
          runs.push({ ...mkRun("\x15", f), special: true });
        } else if (raw) runs.push({ ...mkRun("\x01", f), special: true, rawPic: raw });
        if (eqMath) blockEq(runs.slice(from), eqMath);
        continue;
      }
      // A wrapped or floating picture: an anchored drawing.
      if (tag === "img" && el.getAttribute("data-rdoc-wrap")) {
        const fr = floatRun(el as HTMLElement, f);
        if (fr) runs.push(fr);
        continue;
      }
      // A floating picture read back as linked, or with a picture only its blip keeps, put in line.
      if (tag === "img" && !rawAttr && (el.hasAttribute("data-doc-blip") || el.hasAttribute("data-rdoc-link"))) {
        const raw = floatPicf(el as HTMLElement);
        if (raw) { runs.push({ ...mkRun("\x01", f), special: true, rawPic: lookPicf(raw, el) }); continue; }
      }
      // A source picture left as it was (a placeholder, or an <img> nobody resized): its PICF as read.
      const [iw, ih] = tag === "img" ? imgDims(el as HTMLElement) : [0, 0];
      const asRead = tag === "img" && (!(iw || ih) || `${Math.round(iw)},${Math.round(ih)}` === el.getAttribute("data-doc-size"));
      if (rawAttr && (el.classList.contains("doc-pic") || asRead)) {
        runs.push({ ...mkRun("\x01", f), special: true, rawPic: lookPicf(relinkPicf(b64Bytes(rawAttr), el), el) });
        continue;
      }
      // A source picture resized: its PICF scaled, so any blip (a metafile too) keeps as stored.
      if (rawAttr && tag === "img") {
        runs.push({ ...mkRun("\x01", f), special: true, rawPic: scalePicf(lookPicf(relinkPicf(b64Bytes(rawAttr), el), el), iw, ih) });
        continue;
      }
      if (el.classList.contains("doc-pic")) continue;
      if (tag === "img") {
        const img = imageRun(el as HTMLImageElement, f);
        if (img) runs.push(img);
        continue;
      }
      if (tag === "span" && el.classList.contains("docx-field")) {
        // A document field: 0x13 <instr> 0x14 <result> 0x15, field chars special. PAGE/NUMPAGES
        // are recomputed; DATE/TIME/AUTHOR/FILENAME keep their cached snapshot. fldFlt is the
        // Word field-type id so Word/LibreOffice recognise the field type without the instruction.
        const field = (el.getAttribute("data-field") || "").toUpperCase();
        if (field === "SEQ") { // a caption number (flt 12), cached number as the result
          runs.push({ ...mkRun("\x13", f), special: true, fldFlt: 12 });
          runs.push(mkRun(` SEQ ${el.getAttribute("data-seq") || "Figure"} \\* ARABIC `, f));
          runs.push({ ...mkRun("\x14", f), special: true });
          runs.push(mkRun(el.textContent || "1", f));
          runs.push({ ...mkRun("\x15", f), special: true });
          continue;
        }
        const flt = FIELD_TYPE[field];
        if (flt !== undefined) {
          const fallback = field === "PAGE" || field === "NUMPAGES" ? "1" : "";
          runs.push({ ...mkRun("\x13", f), special: true, fldFlt: flt });
          // The document's own switches when it had them, else a time format for TIME:
          // a bare " TIME " instruction leaves the format to the reader, which renders it
          // as a date.
          const fmt = el.getAttribute("data-field-fmt") || (field === "TIME" ? '\\@"HH:mm:ss"' : "");
          runs.push(mkRun(` ${field} ${fmt ? `${fmt} ` : ""}`, f));
          runs.push({ ...mkRun("\x14", f), special: true });
          runs.push(mkRun(el.textContent || fallback, f));
          runs.push({ ...mkRun("\x15", f), special: true });
          continue;
        }
      }
      if (tag === "ruby") {
        // Furigana: <ruby>base<rt>reading</rt></ruby> -> an EQ ruby field (no separator).
        const clone = el.cloneNode(true) as HTMLElement;
        const reading = clone.querySelector("rt")?.textContent ?? "";
        for (const x of Array.from(clone.querySelectorAll("rt, rp"))) x.remove();
        const base = clone.textContent ?? "";
        runs.push({ ...mkRun("\x13", f), special: true, fldFlt: 49 });
        runs.push(mkRun(` EQ \\* jc0 \\* "Font:MS Mincho" \\* hps10 \\o\\al(\\s\\up 9(${reading}),${base}) `, f));
        runs.push({ ...mkRun("\x15", f), special: true });
        continue;
      }
      if (tag === "ins" || tag === "del") {
        // A tracked change: mark every run inside as an insertion / deletion with its author.
        const author = el.getAttribute("data-author") || "";
        const date = (el.getAttribute("data-date") || "").slice(0, 10);
        collectRuns(el, { ...f, rev: tag, rmAuthor: author, rmDate: date }, runs);
        continue;
      }
      if (tag === "a" && el.getAttribute("href")) {
        const href = el.getAttribute("href") || "";
        runs.push({ ...mkRun("\x13", f), special: true, fldFlt: 88 });
        runs.push(mkRun(`HYPERLINK "${href.replace(/"/g, "%22")}" `, f));
        runs.push({ ...mkRun("\x14", f), special: true });
        collectRuns(el, { ...f, u: true, color: 0xee0000 }, runs);
        runs.push({ ...mkRun("\x15", f), special: true });
        continue;
      }
      collectRuns(el, applyInlineStyle(f, el), runs);
    }
  }
}

function blockAlign(el: Element): number {
  const style = el.getAttribute("style") || "";
  const m = style.match(/text-align:\s*(left|center|right|justify)/i);
  const a = (m?.[1] || el.getAttribute("align") || "").toLowerCase();
  return a === "center" ? 1 : a === "right" ? 2 : a === "justify" ? 3 : 0;
}

// A table of contents: the engine's <div class="docx-field-toc"> with cached entry rows becomes
// a real multi-paragraph TOC field. The begin/instruction/separator lead the first entry, the
// end closes the last, so Word treats it as an updatable field (flt 37); the cached text keeps
// it readable until updated. The row text/page are plain runs with a tab between them.
function emitToc(el: HTMLElement, paras: Para[]): void {
  const F: Fmt = { b: false, i: false, u: false, strike: false };
  const rows = Array.from(el.querySelectorAll<HTMLElement>(".docx-field-toc-row"));
  const begin: Run[] = [
    { ...mkRun("\x13", F), special: true, fldFlt: 13 }, // sprmCFSpec field-begin, flt = TOC (0x0D)
    mkRun(tocInstr(el), F),
    { ...mkRun("\x14", F), special: true },
  ];
  if (!rows.length) {
    paras.push({ align: 0, runs: [...begin, { ...mkRun("\x15", F), special: true }], istd: 0 });
    return;
  }
  rows.forEach((row, i) => {
    const level = Number(/toc-h([1-6])/.exec(row.className)?.[1] ?? "1");
    const runs: Run[] = i === 0 ? [...begin] : [];
    runs.push(mkRun(row.querySelector(".docx-field-toc-text")?.textContent ?? "", F));
    const page = row.querySelector(".docx-field-toc-page")?.textContent ?? "";
    if (page) runs.push(mkRun("\t", F), mkRun(page, F));
    if (i === rows.length - 1) runs.push({ ...mkRun("\x15", F), special: true });
    paras.push({ align: 0, runs, istd: 0, indentTwips: (level - 1) * 360, tocTab: page ? true : undefined });
  });
}

const CELL_BLOCKS = new Set(["p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "li", "blockquote", "pre"]);
/** A cell's paragraphs: one per block it holds, the last ending in the cell mark. */
function cellParas(cellEl: Element, depth = 1, width = 8640): Para[] {
  const td = cellEl.querySelector(":scope > .docx-cell") ?? cellEl; // an editor table's cell body
  const F: Fmt = { b: false, i: false, u: false, strike: false };
  const end = depth > 1 ? undefined : 0x07; // a nested cell ends on a paragraph mark
  const blocks: Element[] = [];
  const flat = (el: Element): boolean => {
    for (const n of Array.from(el.childNodes)) {
      if (n.nodeType === 3) { if (n.textContent?.trim()) return false; continue; }
      if (n.nodeType !== 1) continue;
      const t = (n as Element).tagName.toLowerCase();
      if (t === "ul" || t === "ol") { if (!flat(n as Element)) return false; }
      else if (CELL_BLOCKS.has(t) || t === "table") blocks.push(n as Element);
      else return false;
    }
    return true;
  };
  if (!flat(td) || !blocks.length) {
    const cr: Run[] = [];
    collectRuns(td, F, cr);
    return [{ align: 0, runs: cr, istd: 0, endChar: end, table: { cell: true, depth } }];
  }
  const out: Para[] = [];
  for (const b of blocks) {
    if (b.tagName === "TABLE") {
      const from = out.length;
      out.push(...tableParas(b, depth + 1, width - 216));
      const tp = b.getAttribute("data-doc-tpos");
      if (tp) for (let k = from; k < out.length; k++) if (out[k]!.table?.ttp && out[k]!.table!.depth === depth + 1) out[k]!.frame = Uint8Array.from(atob(tp), (ch) => ch.charCodeAt(0));
      continue;
    }
    if (groupTaken.has(b)) continue;
    const stories = b.tagName === "DIV" && b.classList.contains("docx-textbox") && b.getAttribute("data-doc-shape") ? txbxStories(b) : null;
    if (stories) {
      // A text box anchored in the cell: at the end of the paragraph before it.
      const prev = out[out.length - 1];
      const host = prev && prev.table?.depth === depth && !prev.table.ttp ? prev : (out.push({ align: 0, runs: [], istd: 0, table: { depth } }), out[out.length - 1]!);
      host.runs.push(...txbxAnchor(b, F, stories));
      continue;
    }
    const runs: Run[] = [];
    collectRuns(b, F, runs);
    const ilfo = Number(b.getAttribute("data-doc-ilfo")) || 0;
    const list = ilfo > 0 ? { ordered: true, ilvl: Math.min(8, Number(b.getAttribute("data-doc-ilvl")) || 0), ilfo, ...styleOf(b) }
      : b.tagName === "LI" ? { ordered: b.parentElement?.tagName === "OL", ilvl: 0 } : undefined;
    out.push({ align: blockAlign(b), runs, istd: 0, list, table: { depth } });
  }
  // The cell mark goes on the last paragraph; a cell ending in a nested table needs its own.
  const last = out[out.length - 1];
  if (!last || last.table?.depth !== depth) out.push({ align: 0, runs: [], istd: 0, table: { depth } });
  const fin = out[out.length - 1];
  fin.endChar = end;
  fin.table!.cell = true;
  return out;
}

/** One cell of a written row: its edges (twips), vertical merge (0, 1 = continues the cell
    above, 3 = starts a merge) and vertical alignment (0 top, 1 middle, 2 bottom). */
interface TcLayout { l: number; r: number; vm: number; va: number }

const rowCellsOf = (tr: Element): Element[] => Array.from(tr.children).filter((c) => /^t[dh]$/.test(c.tagName.toLowerCase()));
const tableRowsOf = (t: Element): Element[] => Array.from(t.querySelectorAll(":scope > tr, :scope > tbody > tr, :scope > thead > tr"));

/** A table's paragraphs, row by row. Cells sit on one grid: a colspan spans grid columns and
    a rowspan writes the cell as the start of a vertical merge and continuation cells below. */
function tableParas(table: Element, depth: number, width = 8640): Para[] {
  const rows = tableRowsOf(table);
  const span = (td: Element, a: string): number => Math.max(1, Number(td.getAttribute(a)) || 1);
  // Grid columns: where every cell starts, with rowspans from rows above taken into account.
  const taken: number[][] = rows.map(() => []);
  const place = rows.map((tr, r) => {
    let c = 0;
    return rowCellsOf(tr).map((td) => {
      while (taken[r]!.includes(c)) c++;
      const cs = span(td, "colspan"), rs = span(td, "rowspan");
      for (let dr = 1; dr < rs && r + dr < rows.length; dr++) for (let k = 0; k < cs; k++) taken[r + dr]!.push(c + k);
      const at = { col: c, cs, rs };
      c += cs;
      return at;
    });
  });
  const cols = Math.max(1, ...place.map((row, r) => Math.max(0, ...row.map((p) => p.col + p.cs), ...taken[r]!.map((k) => k + 1))));
  // Edges: the source's own grid when it still fits, else the width shared out evenly.
  const src = (table.getAttribute("data-doc-grid") ?? "").split(",").map(Number).filter((n) => Number.isFinite(n));
  const edges = src.length === cols + 1 && !table.querySelector(":scope > colgroup") ? src
    : colgroupEdges(table, cols) ?? Array.from({ length: cols + 1 }, (_, k) => Math.round((k * width) / cols));
  const look = tableLook(table, width);
  if (look) {
    // Width, alignment and indent from the table properties: the grid scaled to the width, moved by the indent.
    const span = edges[edges.length - 1]! - edges[0]!, x0 = edges[0]!;
    const to = look.fts === 3 ? look.w : look.fts === 2 ? Math.round((width * look.w) / 5000) : span;
    for (let k = 0; k < edges.length; k++) edges[k] = Math.round(look.ind + ((edges[k]! - x0) * to) / Math.max(1, span));
  }
  const out: Para[] = [];
  const open = new Map<number, { cs: number; left: number }>(); // grid column -> rows a merge still covers
  rows.forEach((tr, r) => {
    const cells = rowCellsOf(tr);
    const tc: TcLayout[] = [];
    const shd: (number | null)[] = [];
    const cont = (c: number): void => {
      const o = open.get(c)!;
      out.push({ align: 0, runs: [], istd: 0, endChar: depth > 1 ? undefined : 0x07, table: { cell: true, depth } });
      tc.push({ l: edges[c]!, r: edges[c + o.cs]!, vm: 1, va: 0 });
      shd.push(null);
      if (--o.left <= 0) open.delete(c);
    };
    let k = 0;
    for (let c = 0; c < cols;) {
      if (open.has(c)) { const cs = open.get(c)!.cs; cont(c); c += cs; continue; }
      const td = cells[k], p = place[r]![k];
      if (!td || !p) break;
      while (c < p.col) { if (open.has(c)) { const cs = open.get(c)!.cs; cont(c); c += cs; } else c++; }
      k++;
      out.push(...cellParas(td, depth, Math.max(1, edges[p.col + p.cs]! - edges[p.col]!)));
      const el = td as HTMLElement;
      const bg = el.style.backgroundColor || (td.getAttribute("style")?.match(/background(?:-color)?:\s*([^;]+)/i)?.[1] ?? "");
      shd.push(bg && !/transparent/i.test(bg) ? (parseColor(bg) ?? null) : null);
      const va = el.style.verticalAlign;
      tc.push({ l: edges[p.col]!, r: edges[p.col + p.cs]!, vm: p.rs > 1 ? 3 : 0, va: va === "middle" ? 1 : va === "bottom" ? 2 : 0 });
      if (p.rs > 1) open.set(p.col, { cs: p.cs, left: p.rs - 1 });
      c = p.col + p.cs;
    }
    const header = tr.parentElement?.tagName.toLowerCase() === "thead";
    // Row height: the source's (exact stays exact) while unchanged, else at least the set height.
    const hPx = parseFloat((tr as HTMLElement).style.height), srcH = Number(tr.getAttribute("data-doc-rowh")) || 0;
    const rowH = !(hPx > 0) ? undefined : srcH && Math.abs(Math.abs(srcH) / 15 - hPx) < 1 ? srcH : Math.min(31680, Math.round(hPx * 15));
    out.push({ align: 0, runs: [], istd: 0, endChar: depth > 1 ? undefined : 0x07, table: { ttp: true, cols: tc.length, shd: shd.some((c) => c != null) ? shd : undefined, header: header || undefined, depth, width, tc, look, rowH } });
  });
  return out;
}

/** A table's properties popover values: jc (0 left, 1 centre, 2 right), width (ftsWidth 1 auto, 2 fiftieths of a percent, 3 twips) and indent in twips. */
interface TableLook { jc: number; fts: number; w: number; ind: number }

function tableLook(table: Element, width: number): TableLook | undefined {
  if (!table.hasAttribute("data-rdoc-tprops") || table.closest("td,th") || table.hasAttribute("data-doc-tpos")) return undefined;
  const el = table as HTMLElement, css = el.style.width;
  const al = table.getAttribute("data-rdoc-talign");
  const jc = al === "center" ? 1 : al === "right" ? 2 : 0;
  const pct = css.endsWith("%") ? Math.min(100, parseFloat(css)) : 0, px = css.endsWith("px") ? parseFloat(css) : 0;
  const fts = pct > 0 ? 2 : px > 0 ? 3 : 1;
  const w = fts === 2 ? Math.round(pct * 50) : fts === 3 ? Math.min(31680, Math.round(px * 15)) : 0;
  const ind = jc === 0 ? Math.min(width, Math.round((parseFloat(el.style.marginLeft) || 0) * 15)) : 0;
  return { jc, fts, w, ind };
}

/** Grid edges from a resized table's <colgroup> (px widths), or null. */
function colgroupEdges(table: Element, cols: number): number[] | null {
  const cg = table.querySelector(":scope > colgroup");
  const w = cg ? Array.from(cg.children).map((c) => parseFloat((c as HTMLElement).style.width) || 0) : [];
  if (w.length !== cols || w.some((x) => x <= 0)) return null;
  const edges = [0];
  for (const x of w) edges.push(edges[edges.length - 1]! + Math.round(x * 15)); // px -> twips
  return edges;
}

/** A form field as a legacy field: begin, FORMTEXT / FORMCHECKBOX / FORMDROPDOWN, its FFData,
 *  and for a text field its typed text as the result. Its data is kept as read unless changed. */
function formFieldRuns(el: HTMLElement, f: Fmt): Run[] {
  const info = fieldOf(el);
  const type = info.kind === "checkbox" ? 1 : info.kind === "dropdown" || info.kind === "combo" ? 2 : 0;
  const src = el.getAttribute("data-ff");
  const raw = src ? Uint8Array.from(atob(src), (ch) => ch.charCodeAt(0)) : null;
  let ff = raw ? parseFFData(raw, 0) : null;
  if (ff && ff.type !== type) ff = null;
  let data: Uint8Array;
  if (raw && ff && !el.hasAttribute("data-field-dirty")) data = raw;
  else {
    ff ??= newFFData(type);
    ff.name = info.name;
    if (type === 1) { ff.res = info.checked ? 1 : 0; ff.def = info.def === "1" ? 1 : 0; }
    else if (type === 2) {
      ff.entries = info.options.slice(0, 25); // Word keeps 25 entries at most
      const at = ff.entries.indexOf(info.value);
      ff.res = at < 0 ? 0 : at;
    } else {
      ff.textDef = info.def;
      if (info.kind === "date") { ff.bits = (ff.bits & ~(7 << 11)) | (2 << 11); ff.format = info.format; }
    }
    data = buildFFData(ff);
  }
  const kind = type === 1 ? "FORMCHECKBOX" : type === 2 ? "FORMDROPDOWN" : "FORMTEXT";
  const out: Run[] = [
    { ...mkRun("\x13", f), special: true, fldFlt: type === 1 ? 71 : type === 2 ? 83 : 70 },
    mkRun(` ${kind} `, f),
    { ...mkRun("\x01", f), special: true, formData: data },
  ];
  if (type === 0) {
    const text = (info.kind === "date" ? info.value : textOf(el)) || EMPTY_TEXT;
    out.push({ ...mkRun("\x14", f), special: true }, mkRun(text, f));
  }
  out.push({ ...mkRun("\x15", f), special: true });
  return out;
}

const frameShape = (el: Element): HTMLElement | null =>
  /^(P|H[1-6])$/.test(el.tagName) ? el.querySelector<HTMLElement>(":scope > .docx-shape[data-doc-frame]") : null;

const TAB_JC: Record<string, number> = { left: 0, start: 0, center: 1, right: 2, end: 2, decimal: 3, bar: 4 };
const TAB_TLC: Record<string, number> = { dot: 1, hyphen: 2, underscore: 3, heavy: 4, middleDot: 5 };
// A block's first-line and right indents, line spacing, shading, tab stops, keep options and direction.
function paraProps(el: HTMLElement): Partial<Para> {
  const st = el.style, out: Partial<Para> = {};
  const tw = (v: string) => { const n = parseFloat(v); return Number.isFinite(n) && /px$|^0$/.test(v.trim()) ? Math.round(n * 15) : /pt$/.test(v.trim()) ? Math.round(n * 20) : undefined; };
  const ti = tw(st.textIndent);
  if (ti) out.firstLineTw = Math.max(-31680, Math.min(31680, ti));
  const mr = tw(st.marginRight);
  if (mr && mr > 0) out.rightTw = mr;
  const lh = st.lineHeight.trim();
  if (/^[\d.]+$/.test(lh) && parseFloat(lh) > 0) out.line = { dya: Math.round(parseFloat(lh) * 240), mult: true };
  else if (/^[\d.]+(px|pt)$/.test(lh)) { const v = tw(lh) ?? 0; if (v > 0) out.line = { dya: el.getAttribute("data-rdoc-line-rule") === "atLeast" ? v : -v, mult: false }; }
  else if (/^[\d.]+%$/.test(lh)) out.line = { dya: Math.round(parseFloat(lh) * 2.4), mult: true };
  const bg = st.backgroundColor ? parseColor(st.backgroundColor) : undefined;
  if (bg !== undefined) out.shd = [bg & 0xff, (bg >>> 8) & 0xff, (bg >>> 16) & 0xff].map((x) => x.toString(16).padStart(2, "0")).join("");
  if (el.hasAttribute("data-rdoc-keepnext")) out.keepNext = true;
  if (el.hasAttribute("data-rdoc-keeplines")) out.keep = true;
  if (el.getAttribute("data-doc-widow") === "0") out.widowOff = true;
  if ((el.getAttribute("dir") || "").toLowerCase() === "rtl") {
    out.bidi = true;
    const a = st.textAlign.toLowerCase();
    out.bidiJc = a === "left" || a === "end" ? 2 : a === "center" ? 1 : a === "justify" ? 3 : 0;
  }
  try {
    const stops = JSON.parse(el.getAttribute("data-rdoc-tabstops") || "[]") as { pos: number; val?: string; leader?: string }[];
    if (Array.isArray(stops) && stops.length) out.tabs = stops.filter((x) => x.pos > 0).map((x) => ({ pos: Math.round(x.pos * 15), jc: TAB_JC[x.val ?? "left"] ?? 0, tlc: TAB_TLC[x.leader ?? ""] ?? 0 }));
  } catch { /* malformed stops are dropped */ }
  return out;
}

function parseHtml(bodyHtml: string, txbx = false): Para[] {
  const doc = new DOMParser().parseFromString(`<body>${bodyHtml}</body>`, "text/html");
  const paras: Para[] = [];
  const blockTags = new Set(["p", "h1", "h2", "h3", "h4", "h5", "h6", "li", "div", "blockquote", "pre"]);
  type ListCtx = { ordered: boolean; depth: number; def?: number };
  const walk = (el: Element, list: ListCtx | null): void => {
    for (const child of Array.from(el.children)) {
      const tag = child.tagName.toLowerCase();
      if (child.classList.contains("docx-field-toc")) emitToc(child as HTMLElement, paras);
      else if (tag === "ul" || tag === "ol") {
        // A numbered or styled tree gets its own list, so it numbers from its own start.
        let def = list?.def;
        if (!list && (tag === "ol" || child.querySelector("ol") || isStyledTree(child))) {
          def = writeCtx.listDefs.push({ levels: treeLevels(child), start: Math.max(1, parseInt(child.getAttribute("start") || "1", 10) || 1) }) - 1;
        }
        walk(child, { ordered: tag === "ol", depth: list ? list.depth + 1 : 0, def });
      }
      else if (tag === "table" && (child.getAttribute("data-doc-frame") || child.getAttribute("data-doc-tpos"))) {
        // A table in a positioned frame: every paragraph of it carries the frame. A floating
        // table: its row marks carry the position.
        const from = paras.length;
        paras.push(...tableParas(child, 1));
        const bytes = (a: string) => { const v = child.getAttribute(a); return v ? Uint8Array.from(atob(v), (ch) => ch.charCodeAt(0)) : undefined; };
        const frame = bytes("data-doc-frame"), tpos = bytes("data-doc-tpos");
        for (let k = from; k < paras.length; k++) {
          const q = paras[k]!;
          if (frame) q.frame = frame;
          if (tpos && q.table?.ttp && (q.table.depth ?? 1) === 1) q.frame = q.frame ? Uint8Array.from([...q.frame, ...tpos]) : tpos;
        }
      }
      else if (tag === "table") paras.push(...tableParas(child, 1));
      else if (frameShape(child)) {
        // A frame shape: its paragraphs go back to the body, each carrying the frame.
        const sh = frameShape(child)!;
        const body = sh.querySelector(":scope > .docx-shape-box > .docx-shape-body");
        const from = paras.length;
        const div = child.ownerDocument.createElement("div");
        if (body) div.appendChild(blocksFromBody(body));
        walk(div, null);
        const frame = frameBytes(sh, writeCtx.colW);
        for (let k = from; k < paras.length; k++) paras[k]!.frame = frame;
        // Text typed beside the frame, in its anchor paragraph, stays a paragraph of its own.
        const rest = child.cloneNode(true) as Element;
        rest.querySelector(":scope > .docx-shape[data-doc-frame]")?.remove();
        if ((rest.textContent ?? "").trim() || rest.querySelector("img")) { div.replaceChildren(rest); walk(div, list); }
      }
      else if (txbx && groupTaken.has(child)) continue;
      else if (txbx && tag === "div" && child.classList.contains("docx-textbox") && child.getAttribute("data-doc-shape") && txbxStories(child)) {
        // A text box read with its shape: anchored at the end of the paragraph before it, its
        // paragraphs go to the text box story.
        const prev = paras[paras.length - 1];
        const host = prev && !prev.table && prev.endChar !== 0x0c ? prev : (paras.push({ align: 0, runs: [], istd: 0 }), paras[paras.length - 1]!);
        host.runs.push(...txbxAnchor(child, { b: false, i: false, u: false, strike: false }, txbxStories(child)!));
      }
      else if ((tag === "div" || tag === "blockquote") && Array.from(child.children).some((c) => blockTags.has(c.tagName.toLowerCase()) || /^(table|ul|ol)$/i.test(c.tagName))) {
        walk(child, list); // a container of paragraphs (e.g. a text box): keep them apart
      }
      else if (blockTags.has(tag)) {
        const hMatch = /^h([1-6])$/.exec(tag);
        const level = hMatch ? Number(hMatch[1]) : 0;
        const hs = level > 0 ? writeCtx.headings.get(level) : undefined;
        const base: Fmt = { b: hs ? !!hs.b : level > 0, i: !!hs?.i, u: false, strike: false };
        if (level > 0) base.sizeHalf = hs?.sizeHalf || HEADING_SIZE[level - 1];
        const runs: Run[] = [];
        // An item's own text only: its nested lists are paragraphs of their own, after it.
        const subs = tag === "li" ? Array.from(child.children).filter((c) => /^(UL|OL)$/.test(c.tagName)) : [];
        const marks = subs.map((sub) => { const m = doc.createComment(""); sub.replaceWith(m); return m; });
        collectRuns(child, base, runs);
        marks.forEach((m, k) => m.replaceWith(subs[k]!));
        // A list item is marked as one, not prefixed with a bullet character: the marker
        // comes from the list definition, which is what makes it a real list to a reader.
        // A paragraph read from a .doc list keeps that list and level (data-doc-ilfo / -ilvl).
        const srcIlfo = Number(child.getAttribute("data-doc-ilfo")) || 0;
        const srcIlvl = Math.min(8, Math.max(0, Number(child.getAttribute("data-doc-ilvl")) || 0));
        // def: the tree's own list, used when the source has no list table (a Word 6 file).
        const listInfo = srcIlfo > 0 ? { ordered: list?.ordered ?? true, ilvl: srcIlvl, ilfo: srcIlfo, def: list?.def, ...styleOf(child) }
          : tag === "li" && list ? { ordered: list.ordered, ilvl: Math.min(8, list.depth), def: list.def } : undefined;
        const indent = tag === "li" && !srcIlfo ? 360 * ((list?.depth ?? 0) + 1) : 0;
        // A section-boundary paragraph: its mark is a section break (0x0C) and it carries the
        // ending section's geometry.
        const secAttr = child.getAttribute("data-rdoc-secbreak");
        const secBreak = secAttr ? secGeomToPage(secAttr) : undefined;
        const px2tw = (v: string) => { const n = parseFloat(v); return n > 0 ? Math.round(n * 15) : undefined; };
        const st = (child as HTMLElement).style;
        const fr = child.getAttribute("data-doc-frame");
        const frame = fr ? Uint8Array.from(atob(fr), (ch) => ch.charCodeAt(0)) : undefined;
        const parts = runs.some((r) => r.eqBlock) ? splitBlockEqs(runs) : [{ runs, eq: false }];
        const whole: Para = { align: blockAlign(child), runs, istd: level, list: listInfo, indentTwips: indent || (tag !== "li" && !srcIlfo ? px2tw(st.marginLeft) : undefined), spaceBeforeTw: px2tw(st.marginTop), spaceAfterTw: px2tw(st.marginBottom), secBreak, endChar: secBreak ? 0x0c : undefined, frame, borders: blockBorders(child as HTMLElement), ...paraProps(child as HTMLElement), styleName: level ? undefined : child.getAttribute("data-rdoc-style") || undefined, secBands: secBreak ? { header: child.getAttribute("data-rdoc-secheaderkey") || undefined, footer: child.getAttribute("data-rdoc-secfooterkey") || undefined } : undefined };
        // Split around display equations: the list marker and space above go first, the break and space below last.
        if (parts.length === 1) paras.push(whole);
        else for (const [k, part] of parts.entries()) {
          const first = k === 0, last = k === parts.length - 1;
          paras.push({ ...whole, runs: part.runs, align: part.eq ? 1 : whole.align, list: first ? whole.list : undefined, spaceBeforeTw: first ? whole.spaceBeforeTw : undefined,
            spaceAfterTw: last ? whole.spaceAfterTw : undefined, secBreak: last ? whole.secBreak : undefined, endChar: last ? whole.endChar : undefined, secBands: last ? whole.secBands : undefined });
        }
        for (const sub of subs) walk(sub, { ordered: sub.tagName === "OL", depth: (list?.depth ?? -1) + 1, def: list?.def });
      }
    }
  };
  walk(doc.body, null);
  // Word needs a last paragraph outside any table; without it readers drop the table.
  if (paras.length === 0 || paras[paras.length - 1].table) paras.push({ align: 0, runs: [], istd: 0 });
  return paras;
}

// ---------------------------------------------------------------------------
// A growable byte buffer
// ---------------------------------------------------------------------------

class Buf {
  private a: number[] = [];
  u8(v: number): void {
    this.a.push(v & 0xff);
  }
  u16(v: number): void {
    this.a.push(v & 0xff, (v >>> 8) & 0xff);
  }
  u32(v: number): void {
    this.a.push(v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, (v >>> 24) & 0xff);
  }
  bytes(b: Uint8Array): void {
    for (const x of b) this.a.push(x);
  }
  get length(): number {
    return this.a.length;
  }
  done(): Uint8Array {
    return new Uint8Array(this.a);
  }
}

// Character sprms (grpprl) for a run's formatting. fontFtc resolves a font name to its
// index in the font table (or -1 to omit).
// Pack a "YYYY-MM-DD" date into a Word DTTM (0 when absent).
function encodeDttm(date?: string): number {
  const m = date?.match(/^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}))?/);
  if (!m) return 0;
  const yr = Math.max(0, Number(m[1]) - 1900) & 0x1ff;
  const mon = Number(m[2]) & 0xf;
  const dom = Number(m[3]) & 0x1f;
  const hr = Number(m[4] ?? 0) & 0x1f, mint = Number(m[5] ?? 0) & 0x3f;
  const wdy = new Date(Date.UTC(Number(m[1]), mon - 1, dom)).getUTCDay() & 7;
  return (mint | (hr << 6) | (dom << 11) | (mon << 16) | (yr << 20) | (wdy << 29)) >>> 0;
}

function chpxGrpprl(r: Run, fontFtc: (name: string) => number, rmIbst: (author: string) => number = () => 0): Uint8Array {
  const b = new Buf();
  if (r.special) {
    b.u16(0x0855); // sprmCFSpec
    b.u8(1);
  }
  if (r.rev) {
    // Insertions and deletions carry DISTINCT author/date sprms; reusing the insertion
    // pair for a deletion makes Word read the del back with the wrong (ins) author.
    const del = r.rev === "del";
    b.u16(del ? 0x0800 : 0x0801); // sprmCFRMarkDel / sprmCFRMark
    b.u8(1);
    b.u16(del ? 0x4863 : 0x4804); // sprmCIbstRMarkDel / sprmCIbstRMark: author index
    b.u16(rmIbst(r.rmAuthor ?? ""));
    b.u16(del ? 0x6864 : 0x6805); // sprmCDttmRMarkDel / sprmCDttmRMark: date
    b.u32(encodeDttm(r.rmDate));
  }
  if (r.oleId !== undefined) {
    b.u16(0x080a); // sprmCFOle2
    b.u8(1);
    b.u16(0x0856); // sprmCFObj
    b.u8(1);
    b.u16(0x6a03); // sprmCPicLocation: the object's ObjectPool storage id
    b.u32(r.oleId);
  }
  if (r.picLoc !== undefined) {
    b.u16(0x6a03); // sprmCPicLocation: this picture's byte offset in the Data stream
    b.u32(r.picLoc);
    if (r.formData) { b.u16(0x0806); b.u8(1); } // sprmCFData: the offset holds field data
  }
  if (r.b) {
    b.u16(0x0835);
    b.u8(1);
  }
  if (r.i) {
    b.u16(0x0836);
    b.u8(1);
  }
  if (r.u) {
    b.u16(0x2a3e); // sprmCKul
    b.u8(r.kul || 1);
  }
  if (r.dstrike) { b.u16(0x2a53); b.u8(1); } // sprmCFDStrike
  if (r.vanish) { b.u16(0x083c); b.u8(1); } // sprmCFVanish
  if (r.iss) { b.u16(0x2a48); b.u8(r.iss); } // sprmCIss
  if (r.dxaSpace) { b.u16(0x8840); b.u16(r.dxaSpace & 0xffff); } // sprmCDxaSpace
  if (r.shd !== undefined) {
    const hex = [r.shd & 0xff, (r.shd >>> 8) & 0xff, (r.shd >>> 16) & 0xff].map((x) => x.toString(16).padStart(2, "0")).join("");
    b.u16(0x4866); b.u16(nearestIco(hex) << 5); // sprmCShd80: the palette form, for older readers
    b.u16(0xca71); b.u8(10); // sprmCShd: cvFore auto, cvBack the colour, ipat clear
    b.u8(0); b.u8(0); b.u8(0); b.u8(0xff);
    b.u8(r.shd & 0xff); b.u8((r.shd >>> 8) & 0xff); b.u8((r.shd >>> 16) & 0xff); b.u8(0);
    b.u16(0);
  }
  if (r.strike) {
    b.u16(0x0837);
    b.u8(1);
  }
  if (r.smallCaps) { b.u16(0x083a); b.u8(1); }
  if (r.caps) { b.u16(0x083b); b.u8(1); }
  if (r.font) {
    const ftc = fontFtc(r.font);
    if (ftc >= 0) {
      b.u16(0x4a4f);
      b.u16(ftc);
      b.u16(0x4a51);
      b.u16(ftc);
    }
  }
  if (r.sizeHalf) {
    b.u16(0x4a43);
    b.u16(r.sizeHalf);
  }
  if (r.highlight) {
    b.u16(0x2a0c);
    b.u8(r.highlight);
  }
  if (r.color !== undefined) {
    b.u16(0x6870);
    b.u8(r.color & 0xff); // RR
    b.u8((r.color >>> 8) & 0xff); // GG
    b.u8((r.color >>> 16) & 0xff); // BB
    b.u8(0);
  }
  return b.done();
}

// Border sides in sprm order (top, left, bottom, right) and CSS styles as brcType.
const BRC_SIDES = ["top", "left", "bottom", "right"] as const;
const BRC_TYPES: Record<string, number> = { solid: 1, double: 3, dotted: 6, dashed: 7 };
/** Word's 16-colour palette (ico 1..16), for the Word 97 border form. */
export const ICO_COLORS = ["000000", "0000ff", "00ffff", "00ff00", "ff00ff", "ff0000", "ffff00", "ffffff", "000080", "008080", "008000", "800080", "800000", "808000", "808080", "c0c0c0"];
function nearestIco(hex: string): number {
  const rgb = (h: string) => [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16));
  const [r, g, b] = rgb(hex.toLowerCase());
  let best = 1, bestD = Infinity;
  ICO_COLORS.forEach((c, i) => { const [cr, cg, cb] = rgb(c); const d = (cr! - r!) ** 2 + (cg! - g!) ** 2 + (cb! - b!) ** 2; if (d < bestD) { bestD = d; best = i + 1; } });
  return best;
}

// Paragraph sprms. A grpprl lists its sprms in ascending opcode order, which is how Word
// and LibreOffice write them and what a reader applying them in order expects, so each one
// is collected with its opcode and the group is sorted before it is written out.
function papxGrpprl(p: Para, textTw = 8640): Uint8Array {
  const sprms: { op: number; write: (b: Buf) => void }[] = [];
  const add = (op: number, write: (b: Buf) => void): void => { sprms.push({ op, write }); };

  // A right-to-left paragraph names start / end (sprmPJc): right is its start, left its end.
  if (p.bidi) { if (p.bidiJc) add(0x2461, (b) => b.u8(p.bidiJc!)); }
  // Both alignment sprms, as Word writes them: Word for the web reads only sprmPJc.
  else if (p.align) { add(0x2403, (b) => b.u8(p.align)); add(0x2461, (b) => b.u8(p.align)); } // sprmPJc80, sprmPJc
  if (p.list && !p.list.viaStyle) {
    add(0x260a, (b) => b.u8(Math.min(p.list!.ilvl, LIST_LEVELS - 1))); // sprmPIlvl: which level
    add(0x460b, (b) => b.u16(p.list!.ilfo ?? (p.list!.ordered ? 2 : 1))); // sprmPIlfo: which list (1-based)
  }
  // Indents in both the Word 97 sprms and their newer twins: Word for the web reads only the latter.
  if (p.indentTwips) { add(0x840f, (b) => b.u16(p.indentTwips! & 0xffff)); add(0x845e, (b) => b.u16(p.indentTwips! & 0xffff)); } // sprmPDxaLeft80, sprmPDxaLeft
  if (p.rightTw) { add(0x840e, (b) => b.u16(p.rightTw! & 0xffff)); add(0x845d, (b) => b.u16(p.rightTw! & 0xffff)); } // sprmPDxaRight80, sprmPDxaRight
  if (p.firstLineTw) { add(0x8411, (b) => b.u16(p.firstLineTw! & 0xffff)); add(0x8460, (b) => b.u16(p.firstLineTw! & 0xffff)); } // sprmPDxaLeft180, sprmPDxaLeft1
  if (p.line) add(0x6412, (b) => { b.u16(p.line!.dya & 0xffff); b.u16(p.line!.mult ? 1 : 0); }); // sprmPDyaLine
  if (p.keep) add(0x2405, (b) => b.u8(1)); // sprmPFKeep
  if (p.keepNext) add(0x2406, (b) => b.u8(1)); // sprmPFKeepFollow
  if (p.widowOff) add(0x2431, (b) => b.u8(0)); // sprmPFWidowControl
  if (p.bidi) add(0x2441, (b) => b.u8(1)); // sprmPFBiDi
  if (p.shd) {
    const hex = p.shd;
    add(0x442d, (b) => b.u16(nearestIco(hex) << 5)); // sprmPShd80: the palette form
    add(0xc64d, (b) => { b.u8(10); b.u8(0); b.u8(0); b.u8(0); b.u8(0xff); b.u8(parseInt(hex.slice(0, 2), 16)); b.u8(parseInt(hex.slice(2, 4), 16)); b.u8(parseInt(hex.slice(4, 6), 16)); b.u8(0); b.u16(0); }); // sprmPShd
  }
  if (p.tabs?.length && !p.tocTab) {
    const t = p.tabs.slice(0, 64);
    add(0xc60d, (b) => { b.u8(2 + t.length * 3); b.u8(0); b.u8(t.length); for (const x of t) b.u16(x.pos); for (const x of t) b.u8((x.jc & 7) | ((x.tlc & 7) << 3)); }); // sprmPChgTabsPapx
  }
  if (p.spaceBeforeTw) add(0xa413, (b) => b.u16(p.spaceBeforeTw!)); // sprmPDyaBefore
  if (p.spaceAfterTw) add(0xa414, (b) => b.u16(p.spaceAfterTw!)); // sprmPDyaAfter
  // Paragraph borders: the Word 97 form (palette colour) for every reader, then the full colour.
  for (const bd of p.borders ?? []) {
    const k = BRC_SIDES.indexOf(bd.side);
    const w = Math.max(2, Math.min(255, Math.round(bd.px * 6))); // eighths of a point
    const type = BRC_TYPES[bd.style] ?? 1;
    add(0x6424 + k, (b) => { b.u8(w); b.u8(type); b.u8(nearestIco(bd.hex)); b.u8(1); });
    add(0xc64e + k, (b) => { b.u8(8); b.u8(parseInt(bd.hex.slice(0, 2), 16)); b.u8(parseInt(bd.hex.slice(2, 4), 16)); b.u8(parseInt(bd.hex.slice(4, 6), 16)); b.u8(0); b.u8(w); b.u8(type); b.u16(1); });
  }
  // sprmPChgTabsPapx: no deletions, one right-aligned tab (jc 2) with a dot leader (tlc 1)
  if (p.tocTab) add(0xc60d, (b) => { b.u8(5); b.u8(0); b.u8(1); b.u16(textTw); b.u8(2 | (1 << 3)); });
  const depth = p.table?.depth ?? 1;
  if (p.table) add(0x2416, (b) => b.u8(1)); // sprmPFInTable
  if (p.table) add(0x6649, (b) => b.u32(depth)); // sprmPItap: nesting depth
  if (p.table && depth > 1) {
    if (p.table.cell || p.table.ttp) add(0x244b, (b) => b.u8(1)); // sprmPFInnerTableCell
    if (p.table.ttp) add(0x244c, (b) => b.u8(1)); // sprmPFInnerTtp
  }
  if (p.table?.ttp) {
    if (depth === 1) add(0x2417, (b) => b.u8(1)); // sprmPFTtp
    if (p.table.header) add(0x3404, (b) => b.u8(1)); // sprmTFTableHeader: repeats each page
    const operand = buildTDef(p.table.tc ?? evenCells(p.table.cols || 1, p.table.width));
    add(0xd608, (b) => { // sprmTDefTable (2-byte length prefix)
      b.u16(operand.length + 1); // Word counts one more than the operand it writes
      b.bytes(operand);
    });
    const rh = p.table.rowH;
    if (rh) add(0x9407, (b) => b.u16(rh & 0xffff)); // sprmTDyaRowHeight: > 0 at least, < 0 exact
    const lk = p.table.look;
    if (lk) {
      add(0x5400, (b) => b.u16(lk.jc)); // sprmTJc90
      add(0x548a, (b) => b.u16(lk.jc)); // sprmTJc
      add(0xf614, (b) => { b.u8(lk.fts); b.u16(lk.w); }); // sprmTTableWidth: FtsWWidth_Table
      add(0xf661, (b) => { b.u8(3); b.u16(lk.ind); }); // sprmTWidthIndent: FtsWWidth_Indent
    }
    if (p.table.shd) {
      const shd = buildTableShd(p.table.shd, p.table.cols || 1);
      add(0xd612, (b) => { b.u8(shd.length); b.bytes(shd); }); // per-cell background
    }
  }

  const b = new Buf();
  for (const s of sprms.sort((x, y) => x.op - y.op)) {
    b.u16(s.op);
    s.write(b);
  }
  if (p.frame) b.bytes(p.frame); // the source's frame sprms, as stored
  return b.done();
}

// sprmTDefTableShd operand: a 10-byte Shd per cell {cvFore(4), cvBack(4), ipat(2)}. A shaded cell
// stores its fill in cvBack with the clear/automatic pattern (ipat 0); an unshaded cell is all
// automatic. COLORREF bytes are {red, green, blue, fAuto}; fAuto 0xFF marks "automatic" (no colour).
function buildTableShd(shd: (number | null)[], cols: number): Uint8Array {
  const b = new Buf();
  for (let i = 0; i < cols; i++) {
    const c = shd[i] ?? null;
    b.u8(0); b.u8(0); b.u8(0); b.u8(0xff); // cvFore = automatic
    if (c == null) { b.u8(0); b.u8(0); b.u8(0); b.u8(0xff); } // cvBack = automatic (no fill)
    else { b.u8(c & 0xff); b.u8((c >> 8) & 0xff); b.u8((c >> 16) & 0xff); b.u8(0); } // cvBack = colour
    b.u16(0); // ipat = automatic (clear): cvBack is the flat fill
  }
  return b.done();
}

const evenCells = (cols: number, total = 8640): TcLayout[] =>
  Array.from({ length: cols }, (_, i) => ({ l: Math.round((i * total) / cols), r: Math.round(((i + 1) * total) / cols), vm: 0, va: 0 }));

// sprmTDefTable operand: itcMac + rgdxaCenter (cell edges, twips) + a TC80 per cell
// (single-line borders). TCGRF: vertMerge in bits 5-6, vertAlign in bits 7-8, ftsWidth 3 (twips).
function buildTDef(cells: TcLayout[]): Uint8Array {
  const b = new Buf();
  const cols = cells.length;
  b.u8(cols); // itcMac
  for (let i = 0; i <= cols; i++) b.u16((i < cols ? cells[i]!.l : cells[cols - 1]!.r) & 0xffff); // rgdxaCenter
  for (let i = 0; i < cols; i++) {
    const c = cells[i]!;
    b.u16((3 << 9) | ((c.va & 3) << 7) | ((c.vm & 3) << 5)); // TC80 grfcotc
    b.u16(Math.max(0, c.r - c.l)); // wWidth
    for (let brc = 0; brc < 4; brc++) {
      b.u8(0x08); // dptLineWidth
      b.u8(0x01); // brcType single
      b.u8(0x01);
      b.u8(0x00);
    }
  }
  return b.done();
}

// Build a Sttbfffn (font table) from font names, with a name->ftc resolver.
// ---------------------------------------------------------------------------
// List tables. A .doc gets its bullets and numbers from a list definition, not from
// characters in the text: a paragraph carries sprmPIlfo (which list) and sprmPIlvl (which
// level), and the marker itself is described here. Two definitions are written, one
// bulleted and one numbered, each with the nine levels Word expects.
// ---------------------------------------------------------------------------

const LIST_LEVELS = 9; // the deepest nesting a paragraph's sprmPIlvl may name
const LSID_BULLET = 1;

/** A list written by us: its nine levels and the first number of its top level. */
interface ListDef { levels: LevelSpec[]; start: number; hang?: number } // hang: the hanging indent, 360 by default
/** Our two shared lists, bulleted and numbered, with the usual level cycles. */
const builtinDef = (ordered: boolean): ListDef => ({ levels: Array.from({ length: LIST_LEVELS }, (_, d) => defaultLevel(ordered, d)), start: 1 });

/** One LVL: its 28-byte LVLF, the level's indents, then the number text as an Xst. */
function buildLvl(def: ListDef, d: number): Uint8Array {
  const spec = def.levels[d]!;
  const bullet = spec.fmt === "bullet";
  // The number text: each %k becomes a placeholder character holding level k-1.
  let xst = "";
  const nums = new Uint8Array(LIST_LEVELS);
  let n = 0;
  if (bullet) xst = spec.text || "\u2022";
  else for (let k = 0; k < spec.text.length; k++) {
    const m = /^%([1-9])/.exec(spec.text.slice(k));
    if (m && Number(m[1]) <= d + 1) { xst += String.fromCharCode(Number(m[1]) - 1); if (n < LIST_LEVELS) nums[n++] = xst.length; k++; }
    else xst += spec.text[k];
  }
  const b = new Buf();
  b.u32(d === 0 ? def.start : 1); // iStartAt
  b.u8(nfcOf(spec.fmt));
  b.u8(0); // jc = left, no legal/no-restart flags
  // rgbxchNums: the 1-based offsets of the placeholders in the number text, in order.
  b.bytes(nums);
  b.u8(0); // ixchFollow: a tab after the number
  b.u32(0); // dxaIndentSav
  b.u32(0); // unused
  // The level's own indents, in the shape Word writes them: a left indent, a hanging
  // indent for the marker, and a tab stop at the text position.
  const hang = def.hang ?? 360;
  const left = 360 * d + hang;
  const papx = new Buf();
  papx.u16(0x845e); // sprmPDxaLeft
  papx.u16(left);
  papx.u16(0x8460); // sprmPDxaLeft1: hanging indent
  papx.u16(0x10000 - hang);
  papx.u16(0xc615); // sprmPChgTabsPapx
  papx.u8(5);
  papx.u8(0); // cTabsDel
  papx.u8(1); // cTabsAdd
  papx.u16(left);
  papx.u8(6);
  const papxBytes = papx.done();
  b.u8(0); // cbGrpprlChpx
  b.u8(papxBytes.length); // cbGrpprlPapx
  b.u8(0); // ilvlRestartLim
  b.u8(0); // grfhic
  b.bytes(papxBytes);
  b.u16(xst.length);
  for (const ch of xst) b.u16(ch.charCodeAt(0));
  return b.done();
}

/**
 * PlfLst: the list definitions, each a 28-byte LSTF, followed by every list's nine LVLs.
 *
 * The declared length covers only the count and the LSTF array; the levels sit immediately
 * after it, outside it. That is what Word and LibreOffice write, and a reader finds the
 * levels by walking on from the end of the declared region, so declaring the full length
 * sends it past them into whatever follows and every level falls back to a plain bullet.
 */
/** Copy of a source LVL with its font operands pointed at our font table. */
function remapLvl(raw: Uint8Array, fonts: { at: number; ftc: number }[], srcFonts: string[], ftc: (name: string) => number): Uint8Array {
  const out = raw.slice();
  for (const f of fonts) {
    const n = ftc(srcFonts[f.ftc] ?? "");
    const v = n >= 0 ? n : 0;
    out[f.at] = v & 0xff;
    out[f.at + 1] = v >> 8;
  }
  return out;
}

/** Our lists: the shared bulleted and numbered ones, then one per tree that needs its own. */
// With source lists, only the ones paragraphs use (ourUsed), so a re-save does not grow the table.
let ourUsed: number[] | undefined;
const ourDefs = (): ListDef[] => {
  const all = [builtinDef(false), builtinDef(true), ...writeCtx.listDefs];
  return ourUsed ? ourUsed.map((k) => all[k]!) : all;
};
/** An lsid for each of our lists that no source list uses. */
function defaultLsids(src: ListSource | undefined, count: number): number[] {
  const used = new Set(src?.lists.lists.map((l) => l.lsid) ?? []);
  const ids: number[] = [];
  for (let id = LSID_BULLET; ids.length < count; id++) if (!used.has(id)) ids.push(id);
  return ids;
}

function buildPlfLst(src: ListSource | undefined, ftc: (name: string) => number): { bytes: Uint8Array; declaredLen: number } {
  const b = new Buf();
  const srcLists = src?.lists.lists ?? [];
  const defs = ourDefs();
  b.u16(srcLists.length + defs.length); // cLst
  // Source lists first, unchanged but for their style links (our stylesheet is new).
  for (const l of srcLists) {
    const lstf = l.raw.slice();
    for (let i = 0; i < LIST_LEVELS; i++) { lstf[8 + i * 2] = 0xff; lstf[9 + i * 2] = 0x0f; }
    b.bytes(lstf);
  }
  for (const lsid of defaultLsids(src, defs.length)) {
    b.u32(lsid);
    b.u32(lsid); // tplc
    for (let i = 0; i < LIST_LEVELS; i++) b.u16(0x0fff); // rgistdPara: no style per level
    b.u8(0); // not fSimpleList: nine levels follow
    b.u8(0); // grfhic
  }
  const declaredLen = 2 + (srcLists.length + defs.length) * 28;
  for (const l of srcLists) for (const lv of l.levels) b.bytes(remapLvl(lv.raw, lv.fonts, src!.fonts, ftc));
  for (const def of defs) for (let d = 0; d < LIST_LEVELS; d++) b.bytes(buildLvl(def, d));
  return { bytes: b.done(), declaredLen };
}

/** PlfLfo: the list overrides a paragraph's sprmPIlfo actually points at (1-based). */
function buildPlfLfo(src: ListSource | undefined, ftc: (name: string) => number): Uint8Array {
  const b = new Buf();
  const srcLfos = src?.lists.lfos ?? [];
  const count = ourDefs().length;
  b.u32(srcLfos.length + count); // lfoMac
  for (const f of srcLfos) b.bytes(f.raw);
  for (const lsid of defaultLsids(src, count)) {
    b.u32(lsid);
    b.u32(0); // unused
    b.u32(0); // unused
    b.u8(0); // clfolvl: no level overrides
    b.u8(0); b.u8(0); b.u8(0); // unused
  }
  // An LFOData per override. Ours are empty of levels, but the four bytes still have to be
  // present: without them a reader's walk runs short and it falls back to plain bullets.
  for (const f of srcLfos) {
    const data = f.data.slice();
    for (const d of f.dataLevels) data.set(remapLvl(d.level.raw, d.level.fonts, src!.fonts, ftc), d.at);
    b.bytes(data);
  }
  for (let i = 0; i < count; i++) b.u32(0);
  return b.done();
}

// The Dop (document properties). An edited file keeps its own (note numbering, view, compat);
// a new one gets Word's defaults: notes start at 1, endnotes numbered i, ii, iii.
const DOP_LEN = 610; // Dop2003 size, as LibreOffice writes with nFib 0x0101 (Word for the web wants it)
function buildDop(src?: Uint8Array): Uint8Array {
  const d = new Uint8Array(DOP_LEN);
  if (src && src.length >= 84) {
    d.set(src.subarray(0, DOP_LEN));
    // a zero default tab or first note number (an older or damaged Dop) takes Word's default
    if (!(d[10]! | d[11]!)) { d[10] = 0xd0; d[11] = 0x02; }
    if (!((d[2]! | (d[3]! << 8)) >> 2)) d[2] = (d[2]! & 3) | 4;
    if (!((d[52]! | (d[53]! << 8)) >> 2)) d[52] = (d[52]! & 3) | 4;
    return d;
  }
  d[0] = 0x02; // fWidowControl
  d[2] = 0x04; // nFtn = 1
  d[10] = 0xd0; d[11] = 0x02; // dxaTab = 720
  d[52] = 0x04; // nEdn = 1
  d[54] = 0x80; // nfcEdnRef = lower roman
  return d;
}

function buildFontTable(names: string[]): { bytes: Uint8Array; ftc: (name: string) => number } {
  const lower = names.map((n) => n.toLowerCase());
  const b = new Buf();
  b.u16(names.length);
  b.u16(0);
  for (const name of names) {
    b.u8(39 + (name.length + 1) * 2);
    b.u8(0);
    b.u16(400);
    b.u8(0);
    b.u8(0);
    for (let i = 0; i < 34; i++) b.u8(0);
    for (const ch of name) b.u16(ch.charCodeAt(0));
    b.u16(0);
  }
  return { bytes: b.done(), ftc: (name: string) => lower.indexOf(name.toLowerCase()) };
}

// ---------------------------------------------------------------------------
// FKP builders (512-byte pages in the WordDocument stream)
// ---------------------------------------------------------------------------

interface CharRun {
  fcStart: number;
  fcEnd: number;
  grpprl: Uint8Array;
}
interface ParaRun {
  fcStart: number;
  fcEnd: number;
  grpprl: Uint8Array;
  istd: number;
}

// A single formatted-disk page plus the FC range it describes.
interface FkpPage { page: Uint8Array; fcStart: number; fcEnd: number }

// A CHPX/PAPX FKP is one 512-byte page: an FC array (n+1), a per-run offset table, and the grpprl
// blobs packed downward from the end. A page holds only as many runs as fit in 512 bytes, so a
// document is split across as many pages as it needs; the PlcfBte then maps FC ranges to pages.

// Does runs[from, to) fit in one CHPX FKP page? (FC array + 1-byte offsets + packed CHPX blobs.)
function chpxPageFits(runs: CharRun[], from: number, to: number): boolean {
  const n = to - from;
  const headerEnd = 4 * (n + 1) + n;
  let pos = 511;
  for (let i = to - 1; i >= from; i--) { pos -= 1 + runs[i].grpprl.length; if (pos % 2 !== 0) pos -= 1; }
  return pos >= headerEnd;
}

function buildChpxPage(runs: CharRun[], from: number, to: number): FkpPage {
  const page = new Uint8Array(512);
  const dv = new DataView(page.buffer);
  const n = to - from;
  for (let i = 0; i <= n; i++) dv.setUint32(i * 4, i < n ? runs[from + i].fcStart : runs[to - 1].fcEnd, true);
  const offArr = 4 * (n + 1);
  let pos = 511;
  for (let i = n - 1; i >= 0; i--) {
    const g = runs[from + i].grpprl;
    pos -= 1 + g.length;
    if (pos % 2 !== 0) pos -= 1; // CHPX must start at an even offset
    page[pos] = g.length;
    page.set(g, pos + 1);
    page[offArr + i] = pos / 2;
  }
  page[511] = n;
  return { page, fcStart: runs[from].fcStart, fcEnd: runs[to - 1].fcEnd };
}

function buildChpxFkps(runs: CharRun[]): FkpPage[] {
  if (!runs.length) return [buildChpxPage([{ fcStart: TEXT_START, fcEnd: TEXT_START + 2, grpprl: new Uint8Array(0) }], 0, 1)];
  const pages: FkpPage[] = [];
  let from = 0;
  while (from < runs.length) {
    let to = from + 1;
    while (to < runs.length && chpxPageFits(runs, from, to + 1)) to++;
    pages.push(buildChpxPage(runs, from, to));
    from = to;
  }
  return pages;
}

// The stored PAPX blob for one paragraph: istd (2) + sprms, padded to an odd length so PapxInFkp's
// cb encodes it as (len+1)/2.
function papxStored(p: ParaRun): Uint8Array {
  const grpprl = new Uint8Array(2 + p.grpprl.length);
  grpprl[0] = p.istd & 0xff;
  grpprl[1] = (p.istd >> 8) & 0xff;
  grpprl.set(p.grpprl, 2);
  return grpprl.length % 2 === 0 ? new Uint8Array([...grpprl, 0]) : grpprl;
}

// A paragraph's sprms too big for an FKP page (a wide table row) move to the Data stream,
// and the page keeps only sprmPHugePapx pointing at them.
const HUGE_PAPX = 480;
function hugePapx(grpprl: Uint8Array, data: Buf): Uint8Array {
  if (grpprl.length <= HUGE_PAPX) return grpprl;
  const at = data.length;
  data.u16(grpprl.length);
  data.bytes(grpprl);
  return new Uint8Array([0x46, 0x66, at & 0xff, (at >> 8) & 0xff, (at >> 16) & 0xff, at >>> 24]);
}

function papxPageFits(paras: ParaRun[], from: number, to: number): boolean {
  const n = to - from;
  const headerEnd = 4 * (n + 1) + 13 * n; // FC array + aBxPap (13 bytes each)
  let pos = 511;
  for (let i = to - 1; i >= from; i--) { pos -= 1 + papxStored(paras[i]).length; if (pos % 2 !== 0) pos -= 1; }
  return pos >= headerEnd;
}

function buildPapxPage(paras: ParaRun[], from: number, to: number): FkpPage {
  const page = new Uint8Array(512);
  const dv = new DataView(page.buffer);
  const n = to - from;
  for (let i = 0; i <= n; i++) dv.setUint32(i * 4, i < n ? paras[from + i].fcStart : paras[to - 1].fcEnd, true);
  const bxArr = 4 * (n + 1); // aBxPap: 13 bytes each
  let pos = 511;
  for (let i = n - 1; i >= 0; i--) {
    const stored = papxStored(paras[from + i]);
    const cb = (stored.length + 1) / 2;
    pos -= 1 + stored.length;
    if (pos % 2 !== 0) pos -= 1;
    page[pos] = cb;
    page.set(stored, pos + 1);
    page[bxArr + i * 13] = pos / 2;
  }
  page[511] = n;
  return { page, fcStart: paras[from].fcStart, fcEnd: paras[to - 1].fcEnd };
}

function buildPapxFkps(paras: ParaRun[]): FkpPage[] {
  if (!paras.length) return [buildPapxPage([{ fcStart: TEXT_START, fcEnd: TEXT_START + 2, grpprl: new Uint8Array(0), istd: 0 }], 0, 1)];
  const pages: FkpPage[] = [];
  let from = 0;
  while (from < paras.length) {
    let to = from + 1;
    while (to < paras.length && papxPageFits(paras, from, to + 1)) to++;
    pages.push(buildPapxPage(paras, from, to));
    from = to;
  }
  return pages;
}

// Build a paragraph "Heading N" STD (sti=N, based on Normal), carrying bold + the heading
// font size so it renders in Word even without direct formatting.
// A paragraph style (STD): sti, its own istd, a name, paragraph sprms and character sprms.
function buildParaStd(sti: number, istd: number, name: string, papx: Uint8Array, chpx: Uint8Array): Uint8Array {
  const b = new Buf();
  b.u16(sti); // sti, flags 0
  b.u16(0x0001); // stk = 1 (paragraph), istdBase = 0 (Normal)
  b.u16(0x0002 | ((sti === 0x0ffe ? istd : 0) << 4)); // cupx = 2, istdNext (a list style continues itself)
  b.u16(0); // bchUpe (patched below)
  b.u16(0); // grfstd
  b.u16(name.length);
  for (const ch of name) b.u16(ch.charCodeAt(0));
  b.u16(0); // null terminator
  // LPUpxPapx: istd, then the paragraph sprms, padded to even.
  b.u16(2 + papx.length);
  b.u16(istd);
  b.bytes(papx);
  if (papx.length % 2 !== 0) b.u8(0);
  b.u16(chpx.length);
  b.bytes(chpx);
  if (chpx.length % 2 !== 0) b.u8(0); // pad UPX to even
  const std = b.done();
  new DataView(std.buffer).setUint16(6, std.length, true); // bchUpe = cbStd (like Normal)
  return std;
}

// The sprms that put a style's paragraphs in a list at a level.
// How a list paragraph took its list: through its style, and which heading style (1..9) if named.
function styleOf(el: Element): { viaStyle?: boolean; hstyle?: number } {
  if (el.getAttribute("data-doc-lstyle") !== "1") return {};
  const h = Number(el.getAttribute("data-doc-hstyle"));
  return { viaStyle: true, hstyle: h >= 1 && h <= 9 ? h : undefined };
}

function listPapx(l: { ilfo: number; ilvl: number }): Uint8Array {
  const g = new Buf();
  g.u16(0x460b); g.u16(l.ilfo); // sprmPIlfo
  g.u16(0x260a); g.u8(l.ilvl); // sprmPIlvl
  return g.done();
}

// A heading style; src = the source's own Heading n (size, bold, italic), else our defaults.
function buildHeadingStd(n: number, list?: { ilfo: number; ilvl: number }, src?: { sizeHalf?: number; font?: string; b?: boolean; i?: boolean }, ftc: (name: string) => number = () => -1): Uint8Array {
  const chpx = new Buf();
  chpx.u16(0x0835); // sprmCFBold
  chpx.u8(src ? (src.b ? 1 : 0) : 1);
  if (src?.i) { chpx.u16(0x0836); chpx.u8(1); } // sprmCFItalic
  chpx.u16(0x4a43); // sprmCHps
  chpx.u16(src?.sizeHalf || HEADING_SIZE[Math.min(n, 6) - 1]);
  const f = src?.font ? ftc(src.font) : -1;
  if (f >= 0) for (const op of [0x4a4f, 0x4a50, 0x4a51]) { chpx.u16(op); chpx.u16(f); } // sprmCRgFtc0..2
  return buildParaStd(n, n, `heading ${n}`, list ? listPapx(list) : new Uint8Array(0), chpx.done());
}

/** Lists the source gave through paragraph styles: per heading level, and extra list styles. */
interface StyleLists { headings: Map<number, { ilfo: number; ilvl: number }>; extra: { ilfo: number; ilvl: number }[]; src?: Map<number, { sizeHalf?: number; font?: string; b?: boolean; i?: boolean }>; named?: { name: string; style: DocParaStyle }[] }
const TEMPLATE_CSTD = (() => { const t = b64(B64.STSH); return new DataView(t.buffer, t.byteOffset, t.byteLength).getUint16(2, true); })();

const hexPacked = (h: string) => { const n = parseInt(h.slice(1), 16); return ((n >> 16) & 0xff) | (n & 0xff00) | ((n & 0xff) << 16); };
// A source style's paragraph and character sprms, as the writer writes them for a paragraph and a run.
function styleParaPapx(st: DocParaStyle): Uint8Array {
  const p = st.pap;
  return papxGrpprl({ align: p.align ?? 0, runs: [], istd: 0, indentTwips: p.indentTwips, rightTw: p.rightTw, firstLineTw: p.firstLineTw, spaceBeforeTw: p.spaceBeforeTw, spaceAfterTw: p.spaceAfterTw, line: p.line, shd: p.shd?.slice(1), keep: p.keep, keepNext: p.keepNext, bidi: p.bidi, bidiJc: p.bidi && p.jcLogical ? p.align : undefined, tabs: p.tabAdd });
}
function styleParaChpx(st: DocParaStyle, ftc: (name: string) => number): Uint8Array {
  const c = st.chp;
  const hi = c.highlight ? HIGHLIGHT_PALETTE.find(([, v]) => v === parseInt(c.highlight!.slice(1), 16))?.[0] : undefined;
  return chpxGrpprl({ text: "", b: !!c.b, i: !!c.i, u: !!c.u, strike: !!c.strike, caps: c.caps, smallCaps: c.smallCaps, sizeHalf: c.sizeHalf, color: c.color ? hexPacked(c.color) : undefined, font: c.font, highlight: hi, shd: c.shd ? hexPacked(c.shd) : undefined, iss: c.iss, vanish: c.vanish, dstrike: c.dstrike, kul: c.kul, dxaSpace: c.dxaSpace }, ftc);
}

// Rebuild the stylesheet, filling the template's empty istd 1..6 slots with Heading 1..6, then
// one list style per list a source paragraph style carried (istd from TEMPLATE_CSTD up).
function buildStshWithHeadings(lists: StyleLists = { headings: new Map(), extra: [] }, lang?: number, ftc: (name: string) => number = () => -1, normal?: { sizeHalf: number; font?: string }): Uint8Array {
  const tpl = b64(B64.STSH);
  const dv = new DataView(tpl.buffer, tpl.byteOffset, tpl.byteLength);
  const cbStshi = dv.getUint16(0, true);
  const cstd = dv.getUint16(2, true); // STSHI.cstd
  const cbBase = dv.getUint16(4, true); // STSHI.cbSTDBaseInFile
  const stds: (Uint8Array | null)[] = [];
  let i = 2 + cbStshi;
  for (let istd = 0; istd < cstd; istd++) {
    const cbStd = dv.getUint16(i, true);
    i += 2;
    if (cbStd === 0) stds.push(null);
    else {
      stds.push(tpl.subarray(i, i + cbStd));
      i += cbStd;
    }
  }
  if (lang && stds[0]) stds[0] = withStyleLang(stds[0], cbBase, lang);
  if (normal && stds[0]) {
    // the source's Normal: its size, and its font when the font table has it
    const set = new Map([[0x4a43, [normal.sizeHalf & 0xff, normal.sizeHalf >> 8]]]);
    const f = normal.font ? ftc(normal.font) : -1;
    if (f >= 0) for (const op of [0x4a4f, 0x4a50, 0x4a51]) set.set(op, [f & 0xff, f >> 8]);
    stds[0] = withStyleChpx(stds[0], cbBase, set);
  }
  for (let n = 1; n <= 9; n++) if (n <= 6 || lists.headings.has(n)) stds[n] = buildHeadingStd(n, lists.headings.get(n), lists.src?.get(n), ftc);
  lists.extra.forEach((l, k) => stds.push(buildParaStd(0x0ffe, cstd + k, `List Style ${k + 1}`, listPapx(l), new Uint8Array(0))));
  // A source style keeps its built-in sti unless the template already has that one.
  const stis = new Set(stds.map((d) => (d ? new DataView(d.buffer, d.byteOffset, d.byteLength).getUint16(0, true) & 0xfff : -1)));
  for (const { name, style } of lists.named ?? []) {
    const sti = style.sti !== 0x0ffe && !stis.has(style.sti) ? style.sti : 0x0ffe;
    stis.add(sti);
    stds.push(buildParaStd(sti, stds.length, name, styleParaPapx(style), styleParaChpx(style, ftc)));
  }
  const out = new Buf();
  const head = tpl.slice(0, 2 + cbStshi);
  new DataView(head.buffer).setUint16(2, stds.length, true); // cstd
  out.bytes(head);
  for (const std of stds) {
    if (!std) out.u16(0);
    else {
      out.u16(std.length);
      out.bytes(std);
    }
  }
  return out.done();
}

// A paragraph style with its Western language set to lid: the language sprms of its UpxChpx
// rewritten, or sprmCRgLid0_80 and sprmCRgLid0 appended when it has none.
function withStyleLang(std: Uint8Array, cbBase: number, lid: number): Uint8Array {
  const v = [lid & 0xff, lid >> 8];
  return withStyleChpx(std, cbBase, new Map([[0x486d, v], [0x4873, v]]));
}

// A paragraph style with fixed-size character sprms set: operands rewritten where its UpxChpx
// has the sprm, the sprm appended where it has none.
function withStyleChpx(std: Uint8Array, cbBase: number, set: Map<number, number[]>): Uint8Array {
  const out = std.slice();
  const dv = new DataView(out.buffer);
  let p = cbBase;
  p += 2 + dv.getUint16(p, true) * 2 + 2; // style name: cch, UTF-16 units, null terminator
  if (p % 2) p++;
  const cbPapx = dv.getUint16(p, true);
  p += 2 + cbPapx + (cbPapx % 2);
  if (p + 2 > out.length) return std;
  const cbChpx = dv.getUint16(p, true), start = p + 2, end = start + cbChpx;
  if (end > out.length) return std;
  const found = new Set<number>();
  for (let i = start; i + 2 <= end;) {
    const op = dv.getUint16(i, true), spra = (op >> 13) & 7;
    const len = spra === 6 ? out[i + 2]! + 1 : [1, 1, 2, 4, 2, 2, 0, 3][spra]!;
    const v = set.get(op);
    if (v && v.length === len && i + 2 + len <= end) { out.set(v, i + 2); found.add(op); }
    i += 2 + len;
  }
  const add = [...set].filter(([op]) => !found.has(op)).flatMap(([op, v]) => [op & 0xff, op >> 8, ...v]);
  if (!add.length) return out;
  const grown = new Uint8Array(out.length + add.length);
  grown.set(out.subarray(0, end));
  grown.set(add, end);
  grown.set(out.subarray(end), end + add.length);
  new DataView(grown.buffer).setUint16(p, cbChpx + add.length, true);
  new DataView(grown.buffer).setUint16(6, grown.length, true); // bchUpe must stay equal to cbStd
  return grown;
}

// Build a section-properties exception (SEPX): cb + grpprl of section sprms ([MS-DOC] 2.6.4),
// from richdoc's page geometry (px). The sprms go in ascending sprm index order, as Word writes them.
const BKC: Record<string, number> = { continuous: 0, evenPage: 3, oddPage: 4 };
const NFC: Record<string, number> = { decimal: 0, upperRoman: 1, lowerRoman: 2, upperLetter: 3, lowerLetter: 4 };
function buildSepx(page: PageGeometry, titlePage = false, notes?: Uint8Array, noteFmt?: PageGeometry["noteFmt"]): Uint8Array {
  const tw = (px: number) => Math.max(0, Math.round(px * 15)); // px @96dpi -> twips
  const sprms: { op: number; bytes: number[] }[] = [];
  const u16 = (v: number) => [v & 0xff, (v >> 8) & 0xff];
  const add = (op: number, bytes: number[]) => { sprms.push({ op, bytes }); };
  // The source's note numbering (restart, start, format), less any format set here.
  const own = new Set<number>([...(noteFmt?.footnote ? [0x5040] : []), ...(noteFmt?.endnote ? [0x5042] : [])]);
  for (let i = 0; notes && i + 2 <= notes.length;) {
    const op = notes[i]! | (notes[i + 1]! << 8), spra = (op >> 13) & 7, len = [1, 1, 2, 4, 2, 2, 0, 3][spra]!;
    if (!own.has(op)) add(op, Array.from(notes.subarray(i + 2, i + 2 + len)));
    i += 2 + len;
  }
  if (noteFmt?.footnote) add(0x5040, u16(NFC[noteFmt.footnote] ?? 0)); // sprmSNfcFtnRef
  if (noteFmt?.endnote) add(0x5042, u16(NFC[noteFmt.endnote] ?? 0)); // sprmSNfcEdnRef
  const n = page.columns && page.columns > 1 ? page.columns : 1;
  const unequal = n > 1 && page.colWidths?.length === n;
  if (unequal) {
    page.colWidths!.forEach((w, i) => add(0xf203, [i, ...u16(Math.max(718, tw(w)))])); // sprmSDxaColWidth: iCol, width
    for (let i = 0; i < n - 1; i++) add(0xf204, [i, ...u16(tw(page.colSpaces?.[i] ?? page.columnGapPx ?? 36))]); // sprmSDxaColSpacing
  }
  if (n > 1) add(0x3005, [unequal ? 0 : 1]); // sprmSFEvenlySpaced
  if (page.start && BKC[page.start] != null) add(0x3009, [BKC[page.start]!]); // sprmSBkc
  if (titlePage) add(0x300a, [1]); // sprmSFTitlePage: the first page has its own header/footer
  if (n > 1) {
    add(0x500b, u16(n - 1)); // sprmSCcolumns (cCols - 1)
    add(0x900c, u16(tw(page.columnGapPx ?? 36))); // sprmSDxaColumns (spacing)
  }
  if (page.headerFromPx != null) add(0xb017, u16(tw(page.headerFromPx))); // sprmSDyaHdrTop
  if (page.footerFromPx != null) add(0xb018, u16(tw(page.footerFromPx))); // sprmSDyaHdrBottom
  if (n > 1 && page.colSep) add(0x3019, [1]); // sprmSLBetween
  add(0xb01f, u16(tw(page.widthPx))); // sprmSXaPage
  add(0xb020, u16(tw(page.heightPx))); // sprmSYaPage
  add(0xb021, u16(tw(page.margin.left))); // sprmSDxaLeft
  add(0xb022, u16(tw(page.margin.right))); // sprmSDxaRight
  add(0x9023, u16(tw(page.margin.top))); // sprmSDyaTop
  add(0x9024, u16(tw(page.margin.bottom))); // sprmSDyaBottom
  if (page.gutter) add(0xb025, u16(tw(page.gutter))); // sprmSDzaGutter
  if (page.rtl && !page.vertical) add(0x3228, [1]); // sprmSFBiDi
  if (page.vertical) add(0x5033, u16(1)); // sprmSTextFlow: msotxflTtoBA (tategaki)
  const g = new Buf();
  for (const sp of sprms.sort((a, b) => (a.op & 0x1ff) - (b.op & 0x1ff))) { g.u16(sp.op); for (const x of sp.bytes) g.u8(x); }
  const grpprl = g.done();
  const b = new Buf();
  b.u16(grpprl.length); // cb
  b.bytes(grpprl);
  return b.done();
}

// Build a note's subdocument paragraphs from its body HTML: the note text as paragraphs,
// with the first prefixed by the auto-number reference char (0x02, special) and a tab, and
// tagged as a note boundary so the assembler can record its text-span start.
function buildNoteParas(html: string, kind: "footnote" | "endnote"): Para[] {
  const sub = parseHtml(html || "<p><br></p>");
  if (!sub.length) sub.push({ align: 0, runs: [], istd: 0 });
  const noNo: Fmt = { b: false, i: false, u: false, strike: false };
  sub[0].runs = [{ ...mkRun("\x02", noNo), special: true }, mkRun("\t", noNo), ...sub[0].runs];
  sub[0].noteBoundary = kind;
  return sub;
}

// A comment's annotation-subdocument paragraph: the reference mark (0x05, special) then the
// plain comment text. One paragraph per comment (Word 97 comments are unthreaded plain text).
function buildCommentParas(text: string): Para[] {
  const noNo: Fmt = { b: false, i: false, u: false, strike: false };
  const runs: Run[] = [{ ...mkRun("\x05", noNo), special: true }];
  if (text) runs.push(mkRun(text, noNo));
  return [{ align: 0, runs, istd: 0, noteBoundary: "comment" }];
}

// The header/footer subdocument holds the primary header story then the primary footer story,
// each a content paragraph group plus a trailing empty paragraph (matching Word's layout). The
// footer story's first paragraph is flagged so the assembler can split ccpHdd into the two
// story lengths for PlcfHdd. Empty when there is neither a header nor a footer.
// Section 0's six stories in CP order: even header, odd (primary) header, even footer, odd
// footer, first-page header, first-page footer.
// Six stories per section; a later section writes only the header / footer that differ from the
// section before it (an empty story continues the previous one).
function buildHddParas(hf?: HeaderFooter, secKeys: ({ header?: string; footer?: string } | undefined)[] = []): Para[] {
  const trail = (): Para => ({ align: 0, runs: [], istd: 0 });
  const story = (html?: string): Para[] => (html && html.trim() ? [...parseHtml(html, true), trail()] : []);
  const n = secKeys.length + 1;
  const own = (s: number, band: "header" | "footer"): string | undefined => {
    const key = s < n - 1 ? secKeys[s]?.[band] : undefined;
    return key && hf?.bands?.[key] !== undefined ? hf.bands[key] : hf?.[band];
  };
  const out: Para[] = [];
  for (let s = 0; s < n; s++) {
    const h = own(s, "header"), f = own(s, "footer");
    const slots = s === 0 ? [hf?.evenHeader, h, hf?.evenFooter, f, hf?.firstHeader, hf?.firstFooter]
      : [undefined, h !== own(s - 1, "header") ? h || "<p><br></p>" : undefined, undefined, f !== own(s - 1, "footer") ? f || "<p><br></p>" : undefined, undefined, undefined];
    slots.forEach((html, k) => {
      const paras = story(html);
      if (paras[0]) paras[0].hddStory = s * 6 + k;
      out.push(...paras);
    });
  }
  return out;
}

// ---------------------------------------------------------------------------
// Inline pictures (Data stream: PICF + a self-contained OfficeArt blip)
// ---------------------------------------------------------------------------

// Blip kinds we can embed: [data-URL mime, BSE btWin32, blip record type, blip inst (one uid)].
const BLIP_KINDS: Record<string, { bt: number; type: number; inst: number }> = {
  "image/png": { bt: 6, type: 0xf01e, inst: 0x6e0 },
  "image/jpeg": { bt: 5, type: 0xf01d, inst: 0x46a },
  "image/gif": { bt: 6, type: 0xf01e, inst: 0x6e0 }, // GIF re-tagged as PNG-slot is not valid; handled by caller
};

// Decode a "data:mime;base64,..." URL into its bytes + mime; null if not a data URL.
function decodeDataUrl(src: string): { bytes: Uint8Array; mime: string } | null {
  const m = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(src);
  if (!m) return null;
  const mime = m[1] || "application/octet-stream";
  const body = m[3];
  if (m[2]) {
    const bin = atob(body);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return { bytes, mime };
  }
  return { bytes: new TextEncoder().encode(decodeURIComponent(body)), mime };
}


// An OfficeArt/Escher record header: (inst<<4 | ver) as u16, type as u16, length as u32.
function escherHeader(b: Buf, inst: number, ver: number, type: number, len: number): void {
  b.u16((inst << 4) | ver);
  b.u16(type);
  b.u32(len);
}

// An ObjectPool storage id no other object of the file uses.
function newPoolId(): number {
  let id = 1000001;
  while (writeCtx.poolIds.has(id)) id++;
  writeCtx.poolIds.add(id);
  return id;
}

// A display equation's runs, flagged to go in their own centred paragraph.
function blockEq(runs: Run[], math: Element): Run[] {
  if (math.getAttribute("display") === "block") for (const r of runs) r.eqBlock = true;
  return runs;
}

/** A paragraph's runs split around its display equations: the text before, each equation, the text after. */
function splitBlockEqs(runs: Run[]): { runs: Run[]; eq: boolean }[] {
  const out: { runs: Run[]; eq: boolean }[] = [];
  for (const r of runs) {
    const eq = !!r.eqBlock, last = out[out.length - 1];
    // A field begin starts a new equation, so two display equations in a row stay apart.
    if (last && last.eq === eq && !(eq && r.text === "\x13")) last.runs.push(r);
    else out.push({ runs: [r], eq });
  }
  return out;
}

// An equation as an EMBED field around its preview, its Equation 3.0 object (re)built from the MathML.
function equationRuns(math: Element, id: number, instr: string, f: Fmt): Run[] {
  const model = mathmlToMtefModel(math);
  writeCtx.eqs.set(id, equationStorage(id, equationNative(writeMtef(model)), writeCtx.ole(id)));
  writeCtx.used.add(id);
  const pv = equationPreview(model);
  return [
    { ...mkRun("\x13", f), special: true, fldFlt: 58 },
    mkRun(instr, f),
    { ...mkRun("\x14", f), special: true, oleId: id },
    { ...mkRun("\x01", f), special: true, rawPic: metafilePictureData(pv.emf, pv.wTw, pv.hTw) },
    { ...mkRun("\x15", f), special: true },
  ];
}

// An EMF picture's Data-stream blob: the metafile blip header (sizes, deflate), then the drawing.
function metafilePictureData(emf: Uint8Array, wTwips: number, hTwips: number): Uint8Array {
  const z = zlibSync(emf);
  const head = new Uint8Array(34);
  const dv = new DataView(head.buffer);
  dv.setUint32(0, emf.length, true); // cbSize
  dv.setInt32(12, wTwips, true); dv.setInt32(16, hTwips, true); // rcBounds
  dv.setInt32(20, wTwips * 635, true); dv.setInt32(24, hTwips * 635, true); // ptSize in EMUs
  dv.setUint32(28, z.length, true); // cbSave
  head[32] = 0; // deflate
  head[33] = 0xfe; // no filter
  const payload = new Uint8Array(34 + z.length);
  payload.set(head);
  payload.set(z, 34);
  return buildPictureData(emf, { bt: 2, type: 0xf01a, inst: 0x3d4 }, wTwips, hTwips, payload);
}

// Build one inline picture's Data-stream blob: a PICF header, an OfficeArt shape container that
// references blip #1, and a self-contained BSE holding the image. Mirrors the layout Word and
// LibreOffice emit (validated by reading it back), so no global drawing group is needed.
function buildPictureData(bytes: Uint8Array, blip: { bt: number; type: number; inst: number }, wTwips: number, hTwips: number, metafile?: Uint8Array): Uint8Array {
  // Blip record: header + rgbUid(16) + bTag(1) + the image bytes.
  const blipData = new Buf();
  if (metafile) {
    // A metafile blip: uid, then its header and (compressed) data; no tag byte.
    escherHeader(blipData, blip.inst, 0, blip.type, 16 + metafile.length);
    blipData.bytes(blipUid(bytes));
    blipData.bytes(metafile);
  } else {
    escherHeader(blipData, blip.inst, 0, blip.type, 16 + 1 + bytes.length);
    blipData.bytes(blipUid(bytes));
    blipData.u8(0xff); // bTag
    blipData.bytes(bytes);
  }
  return picfData({ rec: blipData.done(), bt: blip.bt, mac: metafile ? 4 : blip.bt }, wTwips, hTwips);
}

// The same blob around a ready blip record (or none: a linked picture with no stored copy).
function picfData(blip: { rec: Uint8Array; bt: number; mac?: number } | null, wTwips: number, hTwips: number): Uint8Array {
  const blipRec = blip?.rec ?? new Uint8Array(0);
  // BSE (blip store entry): 36-byte record data then the blip record.
  const bse = new Buf();
  if (blip) {
    escherHeader(bse, blip.bt, 2, 0xf007, 36 + blipRec.length);
    bse.u8(blip.bt); // btWin32
    bse.u8(blip.mac ?? blip.bt); // btMacOS (PICT for a metafile)
    bse.bytes(blipRec.slice(8, 24)); // rgbUid
    bse.u16(0xff); // tag
    bse.u32(blipRec.length); // size of the blip
    bse.u32(1); // cRef
    bse.u32(0); // foDelay
    bse.u8(0); // usage
    bse.u8(0); // cbName
    bse.u16(0); // unused
    bse.bytes(blipRec);
  }
  const bseRec = bse.done();

  // Shape container: Sp (picture frame) + OPT (pib -> blip #1 + fill defaults) + ClientAnchor.
  const opt = new Buf();
  escherHeader(opt, blip ? 11 : 10, 3, 0xf00b, blip ? 66 : 60);
  const prop = (id: number, val: number) => { opt.u16(id); opt.u32(val >>> 0); };
  prop(0x0081, 0); prop(0x0082, 0); prop(0x0083, 0); prop(0x0084, 0);
  if (blip) prop(0x4104, 1); // pib | fBid: blip is BSE #1
  prop(0x0106, 0); prop(0x013f, 0);
  prop(0x0181, 0x00ffffff); prop(0x0183, 0); prop(0x01bf, 0x00100010); prop(0x01ff, 0x00080000);
  const optRec = opt.done();

  const sp = new Buf();
  const spContentLen = 16 + optRec.length + 12; // Sp(8+8) + OPT + ClientAnchor(8+4)
  escherHeader(sp, 0, 0xf, 0xf004, spContentLen);
  escherHeader(sp, 0x4b, 2, 0xf00a, 8); // Sp: picture-frame shape type 0x4b
  sp.u32(0x401); // spid
  sp.u32(0x00000a00); // fHaveShapeType | fHaveAnchor
  sp.bytes(optRec);
  escherHeader(sp, 0, 0, 0xf010, 4); // ClientAnchor
  sp.u32(0x80000000);
  const spRec = sp.done();

  // PICF header (68 bytes): total length, cbHeader, mm = MM_SHAPEFILE, goal dimensions.
  const lcb = 68 + spRec.length + bseRec.length;
  const picf = new Uint8Array(68);
  const pv = new DataView(picf.buffer);
  pv.setUint32(0, lcb, true);
  pv.setUint16(4, 68, true); // cbHeader
  pv.setUint16(6, 100, true); // mm = MM_SHAPEFILE (OfficeArt)
  pv.setUint16(0x1c, Math.max(1, wTwips), true); // dxaGoal
  pv.setUint16(0x1e, Math.max(1, hTwips), true); // dyaGoal
  pv.setUint16(0x20, 1000, true); // mx (100%)
  pv.setUint16(0x22, 1000, true); // my (100%)

  const out = new Buf();
  out.bytes(picf);
  out.bytes(spRec);
  out.bytes(bseRec);
  return out.done();
}

// ---------------------------------------------------------------------------
// Floating pictures (anchored OfficeArt shapes)
//
// A floating picture is an FSPA anchor (in plcfspaMom, keyed by the CP of a 0x08 char in the main
// text) that points at a shape in the document's OfficeArt drawing group (fcDggInfo). The drawing
// group holds a blip store (one BSE per image, its bytes in the WordDocument delay area at foDelay)
// and one picture shape per float carrying the pib that selects its blip. The reader mirrors this:
// FSPA rect -> position, spid -> pib -> blip.
// ---------------------------------------------------------------------------

// Text box divs a group's first box took as its other stories (skipped when met).
const groupTaken = new WeakSet<Element>();
// The stories of a carried text box div: its own, plus for a group the boxes after it; null when
// a group lost some of its boxes (then they all stay inline).
function txbxStories(div: Element): Para[][] | null {
  const n = Number(div.getAttribute("data-doc-group")) || 1;
  const els = [div];
  for (let e = div.nextElementSibling; e && els.length < n; e = e.nextElementSibling) {
    if (!e.classList.contains("docx-textbox") || e.getAttribute("data-doc-shape")) break;
    els.push(e);
  }
  if (els.length < n) return null;
  for (const e of els.slice(1)) groupTaken.add(e);
  return els.map((e) => parseHtml(e.innerHTML));
}

// The runs anchoring a carried text box; an inline one sits in a SHAPE field's result.
function txbxAnchor(div: Element, f: Fmt, stories: Para[][]): Run[] {
  const shape = Uint8Array.from(atob(div.getAttribute("data-doc-shape")!), (ch) => ch.charCodeAt(0));
  const anchor: Run = { ...mkRun("\x08", f), special: true, shape, txbx: stories };
  if (div.getAttribute("data-doc-inline") !== "1") return [anchor];
  return [{ ...mkRun("\x13", f), special: true, fldFlt: 95 }, mkRun(" SHAPE  \\* MERGEFORMAT ", f), { ...mkRun("\x14", f), special: true }, anchor, { ...mkRun("\x15", f), special: true }];
}

interface FloatAnchor { cp: number; float?: NonNullable<Run["float"]>; shape?: Uint8Array; txids?: number[]; z?: number }

// Point a carried shape's text boxes at their stories, in order of first appearance (a linked
// box keeps its place in the chain); returns the shape id holding each new story id.
function patchTxids(c: Uint8Array, ids: number[]): Map<number, number> {
  const dv = new DataView(c.buffer, c.byteOffset, c.byteLength);
  const high = new Map<number, number>();
  const where = new Map<number, number>();
  let spid = 0;
  const map = (t: number): number => {
    if (!t) return t;
    if (!high.has(t >>> 16)) high.set(t >>> 16, ids[high.size] ?? 0);
    const n = (high.get(t >>> 16)! | (t & 0xffff)) >>> 0;
    if (!(t & 0xffff) && !where.has(n)) where.set(n, spid);
    return n;
  };
  const walk = (o: number, e: number): void => {
    while (o + 8 <= e) {
      const ver = dv.getUint16(o, true) & 0xf, type = dv.getUint16(o + 2, true), len = dv.getUint32(o + 4, true);
      if (type === 0xf00a && len >= 4) spid = dv.getUint32(o + 8, true);
      else if (type === 0xf00d && len >= 4) dv.setUint32(o + 8, map(dv.getUint32(o + 8, true)), true);
      else if (type === 0xf00b || type === 0xf122) {
        const n = (dv.getUint16(o, true) >> 4) & 0xfff;
        for (let k = 0; k < n && o + 14 + k * 6 <= e; k++) if ((dv.getUint16(o + 8 + k * 6, true) & 0x3fff) === 0x0080) dv.setUint32(o + 10 + k * 6, map(dv.getUint32(o + 10 + k * 6, true)), true);
      } else if (ver === 0xf) walk(o + 8, Math.min(e, o + 8 + len));
      o += 8 + len;
    }
  };
  walk(0, c.length);
  return where;
}

// A carried shape container with every shape id inside renumbered from `next`; returns the count.
function renumberSpids(c: Uint8Array, next: number): number {
  const dv = new DataView(c.buffer, c.byteOffset, c.byteLength);
  let n = 0;
  const walk = (o: number, e: number): void => {
    while (o + 8 <= e) {
      const ver = dv.getUint16(o, true) & 0xf, type = dv.getUint16(o + 2, true), len = dv.getUint32(o + 4, true);
      if (type === 0xf00a && o + 12 <= e) dv.setUint32(o + 8, next + n++, true);
      else if (ver === 0xf) walk(o + 8, Math.min(e, o + 8 + len));
      o += 8 + len;
    }
  };
  walk(0, c.length);
  return n;
}

// Point a top-level shape's ClientAnchor at its FSPA: [MS-DOC] makes it an index into PlcfSpa.
function setClientAnchor(c: Uint8Array, index: number): void {
  const dv = new DataView(c.buffer, c.byteOffset, c.byteLength);
  let o = 0;
  if (c.length >= 16 && dv.getUint16(2, true) === 0xf003) o = 8; // a group: its first shape holds the anchor
  if (o + 8 > c.length || dv.getUint16(o + 2, true) !== 0xf004) return;
  const end = Math.min(c.length, o + 8 + dv.getUint32(o + 4, true));
  for (let k = o + 8; k + 8 <= end; k += 8 + dv.getUint32(k + 4, true)) {
    if (dv.getUint16(k + 2, true) === 0xf010 && dv.getUint32(k + 4, true) === 4) dv.setUint32(k + 8, index, true);
  }
}

// Blip record type -> BSE blip type (EMF, WMF, PICT, JPEG, PNG, DIB, TIFF, CMYK JPEG).
const BLIP_BT: Record<number, number> = { 0xf01a: 2, 0xf01b: 3, 0xf01c: 4, 0xf01d: 5, 0xf01e: 6, 0xf01f: 7, 0xf029: 17, 0xf02a: 5 };

// The blip records a carried shape brings after its container.
function blipRecords(b: Uint8Array): Uint8Array[] {
  const out: Uint8Array[] = [];
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  for (let o = 0; o + 8 <= b.length;) {
    const end = o + 8 + dv.getUint32(o + 4, true);
    if (end > b.length) break;
    out.push(b.slice(o, end));
    o = end;
  }
  return out;
}

// Point a carried shape's pictures at their new blips: old pibs in order of first use map to pibs.
function patchPibs(c: Uint8Array, pibs: number[]): void {
  const dv = new DataView(c.buffer, c.byteOffset, c.byteLength);
  const seen: number[] = [];
  const walk = (o: number, e: number): void => {
    while (o + 8 <= e) {
      const ver = dv.getUint16(o, true) & 0xf, type = dv.getUint16(o + 2, true), len = dv.getUint32(o + 4, true);
      if (type === 0xf00b || type === 0xf122) {
        const n = (dv.getUint16(o, true) >> 4) & 0xfff;
        for (let k = 0; k < n && o + 14 + k * 6 <= e; k++) {
          const opid = dv.getUint16(o + 8 + k * 6, true);
          if ((opid & 0x3fff) !== 0x0104 && (opid & 0x3fff) !== 0x0186) continue;
          const old = dv.getUint32(o + 10 + k * 6, true);
          let i = seen.indexOf(old);
          if (i < 0) i = seen.push(old) - 1;
          if (pibs[i]) dv.setUint32(o + 10 + k * 6, pibs[i]!, true);
        }
      } else if (ver === 0xf) walk(o + 8, Math.min(e, o + 8 + len));
      o += 8 + len;
    }
  };
  walk(0, c.length);
}

// A 16-byte blip id derived from the image (Word uses an MD5; only used for de-dup, which we skip).
function blipUid(bytes: Uint8Array): Uint8Array {
  const uid = new Uint8Array(16);
  for (let i = 0; i < 16; i++) uid[i] = (bytes[(i * 37) % bytes.length] ?? i) & 0xff;
  return uid;
}

// An OfficeArt record = header + inner payload.
function escherRec(inst: number, ver: number, type: number, inner: Uint8Array): Uint8Array {
  const b = new Buf();
  escherHeader(b, inst, ver, type, inner.length);
  b.bytes(inner);
  return b.done();
}

// A shape's property table (FOPT): the pib property (0x4104) selects blip #pib; the rest are the
// fill/line defaults Word writes for a picture frame.
function buildFopt(pib: number, behind = false, more: { ole?: number; link?: string; look?: LookPatch } = {}): Uint8Array {
  let props: [number, number, Uint8Array?][] = [[0x0081, 0], [0x0082, 0], [0x0083, 0], [0x0084, 0], [0x013f, 0], [0x0181, 0x00ffffff], [0x0183, 0], [0x01bf, 0x00100010], [0x01ff, 0x00080000]];
  // The picture's crop, rotation and line, over the defaults.
  const look = more.look ? lookProps(more.look) : new Map<number, number | null>();
  props = props.filter(([id]) => !look.has(id));
  for (const [id, v] of look) if (v !== null) props.push([id, v]);
  if (pib) props.push([0x4104, pib]); // pib | fBid: blip index (1-based)
  if (more.link !== undefined) {
    // pibName (UTF-16, NUL-ended) and pibFlags: the file the picture is linked to
    const name = new Uint8Array((more.link.length + 1) * 2);
    for (let i = 0; i < more.link.length; i++) { const c = more.link.charCodeAt(i); name[i * 2] = c & 0xff; name[i * 2 + 1] = c >> 8; }
    props.push([0xc105, name.length, name], [0x0106, linkFlags(more.link, !!pib)]);
  } else props.push([0x0106, 0]);
  if (more.ole !== undefined) props.push([0x010b, more.ole]); // pictureId: the object's ObjectPool storage
  if (behind) props.push([0x03bf, 0x00200020]); // fBehindDocument, with its fUse bit
  props.sort((a, b) => (a[0] & 0x3fff) - (b[0] & 0x3fff));
  const b = new Buf();
  for (const [id, val] of props) { b.u16(id); b.u32(val >>> 0); }
  for (const [, , data] of props) if (data) b.bytes(data);
  return escherRec(props.length, 3, 0xf00b, b.done());
}

// Build the three structures a set of floats needs: the FSPA table (plcfspaMom), the OfficeArt
// drawing group (fcDggInfo), and the delay bytes appended to the WordDocument stream (holding each
// blip at its foDelay). spids start at 1024 (the group patriarch); float shapes are 1025, 1026, ...
interface BuiltFloats { fspa: Uint8Array; fspaHdr: Uint8Array; dgg: Uint8Array; delay: Uint8Array; txidSpid: Map<number, number>; txidSpidHdr: Map<number, number> }
function buildFloats(anchors: FloatAnchor[], ccpText: number, delayBase: number, hdrAnchors: FloatAnchor[] = [], ccpHdd = 0): BuiltFloats {
  // Blip records into the delay area, one BSE each (no de-dup): a picture float's, or the blips a
  // carried shape brings after its container. Returns the new pib.
  const delay = new Buf();
  const blips: { bt: number; uid: Uint8Array; blipRecLen: number; foDelay: number }[] = [];
  const addBlip = (recBytes: Uint8Array, bt: number): number => {
    const foDelay = delayBase + delay.length;
    delay.bytes(recBytes);
    blips.push({ bt, uid: recBytes.slice(8, 24), blipRecLen: recBytes.length, foDelay });
    return blips.length;
  };

  // One drawing per document part: the main text (dgid 1, spids from 1024) and the headers
  // (dgid 2, spids from 2048). Each takes a patriarch, then its shapes.
  const drawing = (dgid: number, list: FloatAnchor[], end: number) => {
    const base = dgid * 1024;
    const txidSpid = new Map<number, number>();
    let nextSpid = base + 1;
    const shapes = list.map((a, i) => {
      const spid = nextSpid;
      if (a.float) { for (const t of a.txids ?? []) txidSpid.set(t, spid); nextSpid++; return { idx: i, spid, pib: a.float.blip ? addBlip(a.float.blip.rec, a.float.blip.bt) : 0, behind: (a.float.fl & 0x4000) !== 0, float: a.float, body: null as Uint8Array | null }; }
      const cLen = 8 + new DataView(a.shape!.buffer, a.shape!.byteOffset + 26 + 4, 4).getUint32(0, true);
      const body = a.shape!.slice(26, 26 + cLen);
      const carried = blipRecords(a.shape!.subarray(26 + cLen));
      if (carried.length) patchPibs(body, carried.map((b) => addBlip(b, BLIP_BT[new DataView(b.buffer, b.byteOffset).getUint16(2, true)] ?? 0)));
      nextSpid += Math.max(1, renumberSpids(body, spid));
      if (a.txids?.length) for (const [t, sp] of patchTxids(body, a.txids)) txidSpid.set(t, sp);
      setClientAnchor(body, i);
      return { idx: i, spid, pib: 0, body };
    });
    // FSPA plcf: CP array (n anchors + terminator) then a 26-byte FSPA per float.
    const fspa = new Buf();
    for (const a of list) fspa.u32(a.cp);
    fspa.u32(end);
    list.forEach((a, i) => {
      fspa.u32(shapes[i]!.spid);
      if (a.shape) { fspa.bytes(a.shape.subarray(4, 22)); fspa.u32(0); return; } // source rect + flags
      const f = a.float!;
      fspa.u32(f.xTw); fspa.u32(f.yTw); fspa.u32(f.xTw + f.wTw); fspa.u32(f.yTw + f.hTw);
      fspa.u16(f.fl); // flags: bx, by, wr, fBelowText
      fspa.u32(0); // cTxbx
    });
    const csp = nextSpid - base;
    const fdg = new Buf();
    fdg.u32(csp); fdg.u32(nextSpid - 1); // csp, spidCur
    const spgr = new Buf();
    // The group patriarch shape (bounds 0, fGroup | fPatriarch).
    const grp = new Buf();
    grp.bytes(escherRec(0, 1, 0xf009, (() => { const g = new Buf(); g.u32(0); g.u32(0); g.u32(0); g.u32(0); return g.done(); })()));
    grp.bytes(escherRec(0, 2, 0xf00a, (() => { const g = new Buf(); g.u32(base); g.u32(0x5); return g.done(); })()));
    spgr.bytes(escherRec(0, 0xf, 0xf004, grp.done()));
    // One picture-frame shape per picture float; a carried shape goes in as stored. Restacked
    // shapes go in their z order (later on top); anchors stay in text order.
    const order = writeCtx.reorder ? list.map((a, i) => [a.z ?? 0, i] as const).sort((p, q) => p[0] - q[0] || p[1] - q[1]).map((p) => shapes[p[1]]!) : shapes;
    order.forEach((sh) => {
      if (sh.body) { spgr.bytes(sh.body); return; }
      const sp = new Buf();
      const fl = "float" in sh ? sh.float : undefined;
      const flip = fl?.look?.flip ?? "";
      const fspFl = (fl?.ole !== undefined ? 0xa10 : 0xa00) | (flip.includes("h") ? 0x40 : 0) | (flip.includes("v") ? 0x80 : 0);
      sp.bytes(escherRec(0x4b, 2, 0xf00a, (() => { const g = new Buf(); g.u32(sh.spid); g.u32(fspFl); return g.done(); })())); // FSP: picture frame, fHaveSpt | fHaveAnchor (| fOleShape), flips
      sp.bytes(buildFopt(sh.pib, "behind" in sh && !!sh.behind, { ole: fl?.ole, link: fl?.link, look: fl?.look }));
      sp.bytes(escherRec(0, 0, 0xf010, (() => { const g = new Buf(); g.u32(sh.idx); return g.done(); })())); // ClientAnchor: its FSPA's index
      spgr.bytes(escherRec(0, 0xf, 0xf004, sp.done()));
    });
    const dgInner = new Buf();
    dgInner.bytes(escherRec(dgid, 0, 0xf008, fdg.done()));
    dgInner.bytes(escherRec(0, 0xf, 0xf003, spgr.done()));
    return { fspa: fspa.done(), dg: escherRec(0, 0xf, 0xf002, dgInner.done()), txidSpid, csp, spidMax: nextSpid };
  };
  const main = drawing(1, anchors, ccpText);
  const hdr = hdrAnchors.length ? drawing(2, hdrAnchors, ccpHdd) : null;

  // OfficeArt drawing group: one id cluster per drawing.
  const fdgg = new Buf();
  fdgg.u32(hdr ? hdr.spidMax : main.spidMax); // spidMax
  fdgg.u32(hdr ? 3 : 2); // cidcl
  fdgg.u32(main.csp + (hdr?.csp ?? 0)); // cspSaved
  fdgg.u32(hdr ? 2 : 1); // cdgSaved
  fdgg.u32(1); fdgg.u32(main.spidMax - 1024); // rgidcl[0] = { dgid, cspidCur }
  if (hdr) { fdgg.u32(2); fdgg.u32(hdr.spidMax - 2048); }
  const fdggRec = escherRec(0, 0, 0xf006, fdgg.done());

  const bstore = new Buf();
  for (const bl of blips) {
    const bse = new Buf();
    bse.u8(bl.bt); bse.u8(bl.bt); // btWin32, btMacOS
    bse.bytes(bl.uid); bse.u16(0xff); // rgbUid, tag
    bse.u32(bl.blipRecLen); bse.u32(1); bse.u32(bl.foDelay); // size, cRef, foDelay
    bse.u8(0); bse.u8(0); bse.u8(0); bse.u8(0); // usage, cbName, unused1, unused2
    bstore.bytes(escherRec(bl.bt, 2, 0xf007, bse.done()));
  }
  const bstoreRec = blips.length ? escherRec(blips.length, 0xf, 0xf001, bstore.done()) : new Uint8Array(0);

  // The Dgg container holds the drawing-group data, blip store and split-menu-colours; each
  // drawing follows it as a sibling, after a dgglbl byte (0 = main text, 1 = headers).
  const splitMenu = (() => { const g = new Buf(); g.u32(0x0800000d); g.u32(0x0800000c); g.u32(0x08000017); g.u32(0x100000f7); return escherRec(4, 0, 0xf11e, g.done()); })();
  const dggInner = new Buf();
  dggInner.bytes(fdggRec); dggInner.bytes(bstoreRec); dggInner.bytes(splitMenu);
  const content = new Buf();
  content.bytes(escherRec(0, 0xf, 0xf000, dggInner.done())); // Dgg container
  content.u8(0);
  content.bytes(main.dg);
  if (hdr) { content.u8(1); content.bytes(hdr.dg); }

  return { fspa: main.fspa, fspaHdr: hdr?.fspa ?? new Uint8Array(0), dgg: content.done(), delay: delay.done(), txidSpid: main.txidSpid, txidSpidHdr: hdr?.txidSpid ?? new Map() };
}

// ---------------------------------------------------------------------------
// Assemble
// ---------------------------------------------------------------------------

export interface HeaderFooter {
  header?: string;
  footer?: string;
  /** The even-page and first-page stories, carried over from the source. */
  evenHeader?: string;
  evenFooter?: string;
  firstHeader?: string;
  firstFooter?: string;
  titlePage?: boolean; // sprmSFTitlePage: the first page uses the first-page stories
  /** Earlier sections' own header / footer, by the key their boundary paragraph carries. */
  bands?: Record<string, string>;
}

export interface DocWriteOptions {
  /** The file being edited: its list definitions and embedded objects are carried over where used. */
  source?: Uint8Array;
  /** Odd and even pages get their own header and footer (Dop fFacingPages). */
  facingPages?: boolean;
}

export function htmlToDoc(bodyHtml: string, page?: PageGeometry, notes?: Note[], comments?: DocComment[], hf?: HeaderFooter, opts: DocWriteOptions = {}): Uint8Array {
  const src = opts.source;
  const cache = new Map<number, CfbStorage | null>();
  writeCtx.ole = (id) => {
    if (!src || !Number.isFinite(id)) return null;
    if (!cache.has(id)) { try { cache.set(id, readCfbStorage(src, ["ObjectPool", `_${id}`])); } catch { cache.set(id, null); } }
    return cache.get(id)!;
  };
  writeCtx.used = new Set();
  writeCtx.eqs = new Map();
  writeCtx.poolIds = new Set();
  if (src) { try { for (const c of readCfbStorage(src, ["ObjectPool"])?.children ?? []) writeCtx.poolIds.add(Number(c.name.slice(1))); } catch { /* no pool */ } }
  writeCtx.headings = src ? docHeadingStyles(src) : new Map();
  writeCtx.paraStyles = src ? docParaStyles(src) : new Map();
  writeCtx.colW = page ? page.widthPx - page.margin.left - page.margin.right : 624;
  writeCtx.storyDepth = 0;
  writeCtx.reorder = false;
  writeCtx.listDefs = [];
  try {
    return writeDoc(bodyHtml, page, notes, comments, hf, opts);
  } finally {
    writeCtx.reorder = false;
    writeCtx.ole = () => null;
    writeCtx.used = new Set();
    writeCtx.eqs = new Map();
    writeCtx.poolIds = new Set();
    writeCtx.headings = new Map();
    writeCtx.paraStyles = new Map();
    writeCtx.listDefs = [];
  }
}

function writeDoc(bodyHtml: string, page?: PageGeometry, notes?: Note[], comments?: DocComment[], hf?: HeaderFooter, opts: DocWriteOptions = {}): Uint8Array {
  const mainParas = parseHtml(bodyHtml, true);
  const listSrc = opts.source ? docListSource(opts.source) : undefined;

  // Subdocuments follow the main text in a fixed CP order (footnote, comment, endnote). Each
  // one's bodies are ordered to match the order their references appear in the body, so ref[i]
  // lines up with body[i] in the PLCFs. Orphan refs (no matching body) get an empty body.
  const refSeq: { id: string; kind: SubKind }[] = [];
  for (const p of mainParas) for (const r of p.runs) if (r.fnRef) refSeq.push(r.fnRef);
  const noteById = new Map((notes ?? []).map((n) => [n.id, n]));
  const cmtById = new Map((comments ?? []).map((c) => [c.id, c]));
  const groupsFor = (kind: SubKind): Para[][] =>
    refSeq.filter((r) => r.kind === kind).map((r) =>
      kind === "comment" ? buildCommentParas(cmtById.get(r.id)?.text ?? "") : buildNoteParas(noteById.get(r.id)?.html ?? "", kind));
  // Each present subdocument = its bodies plus a trailing empty paragraph (Word's subdoc mark).
  const mkRegion = (kind: SubKind): { kind: SubKind; paras: Para[] } | null => {
    const groups = groupsFor(kind);
    return groups.length ? { kind, paras: [...groups.flat(), { align: 0, runs: [], istd: 0, noteBoundary: kind }] } : null;
  };
  // Subdocuments in Word's CP order: main, footnote, header/footer, comment, endnote.
  const secKeys = mainParas.filter((p) => p.secBreak).map((p) => p.secBands);
  const hddParas = buildHddParas(hf, secKeys);
  const paras = [...mainParas];
  const regionStartIdx = new Map<SubKind, number>();
  let hddStartIdx = -1;
  const pushRegion = (reg: { kind: SubKind; paras: Para[] } | null) => {
    if (reg) { regionStartIdx.set(reg.kind, paras.length); paras.push(...reg.paras); }
  };
  pushRegion(mkRegion("footnote"));
  // The header document ends with a mark past its last story ([MS-DOC] Plcfhdd).
  if (hddParas.length) { hddStartIdx = paras.length; paras.push(...hddParas, { align: 0, runs: [], istd: 0 }); }
  pushRegion(mkRegion("comment"));
  pushRegion(mkRegion("endnote"));
  // Text boxes kept with their shape: their stories, then the closing mark, after the endnotes.
  // Then the header text boxes, in the same shape.
  const boxStartIdx: [number, number] = [-1, -1];
  const pushBoxes = (part: 0 | 1, src: Para[]): void => {
    const runs = src.flatMap((p) => p.runs.filter((r) => r.txbx));
    if (!runs.length) return;
    boxStartIdx[part] = paras.length;
    let k = 0;
    for (const r of runs) {
      r.txids = [];
      for (const st of r.txbx!) {
        const story = st.length ? st : [{ align: 0, runs: [], istd: 0 }];
        story[0]!.boxStory = { part, k };
        r.txids.push((k + 1) << 16);
        paras.push(...story);
        k++;
      }
    }
    paras.push({ align: 0, runs: [], istd: 0, boxStory: { part, k } });
  };
  pushBoxes(0, mainParas);
  pushBoxes(1, hddParas);
  // With any other part present, one more paragraph mark closes the document ([MS-DOC] Document Parts).
  const docEndMark = paras.length > mainParas.length;
  // It carries the last main paragraph's properties, as Word writes it: Word for the web
  // formats that paragraph from this mark and drops its bullet otherwise.
  const lastMain = mainParas[mainParas.length - 1];
  if (docEndMark) paras.push(lastMain && !lastMain.table
    ? { ...lastMain, runs: [], list: lastMain.list && { ...lastMain.list }, endChar: undefined, secBreak: undefined, secBands: undefined, noteBoundary: undefined, hddStory: undefined, boxStory: undefined }
    : { align: 0, runs: [], istd: 0 });
  // Source lists keep their 1-based index; ours come after them: the shared bulleted and
  // numbered lists, then one per tree that has its own.
  const srcLfoCount = listSrc?.lists.lfos.length ?? 0;
  // A number in big type (a heading's) gets a hanging indent of 1.5 em, so its tab still shows.
  const hangDefs = new Map<number, number>();
  for (const p of paras) {
    const l = p.list;
    if (!l?.ordered || l.def != null || (l.ilfo && l.ilfo <= srcLfoCount)) continue;
    const hang = Math.ceil(Math.max(0, ...p.runs.map((r) => r.sizeHalf ?? 0)) * 15 / 360) * 360;
    if (hang <= 360) continue;
    if (!hangDefs.has(hang)) hangDefs.set(hang, writeCtx.listDefs.push({ ...builtinDef(true), hang }) - 1);
    l.def = hangDefs.get(hang);
  }
  for (const p of paras) {
    if (!p.list) continue;
    if (!p.list.ilfo || p.list.ilfo > srcLfoCount) p.list.ilfo = srcLfoCount + (p.list.def != null ? 3 + p.list.def : p.list.ordered ? 2 : 1);
  }
  ourUsed = undefined;
  if (srcLfoCount) {
    const used = [...new Set(paras.flatMap((p) => ((p.list?.ilfo ?? 0) > srcLfoCount ? [p.list!.ilfo! - srcLfoCount - 1] : [])))].sort((a, b) => a - b);
    for (const p of paras) if (p.list?.ilfo && p.list.ilfo > srcLfoCount) p.list.ilfo = srcLfoCount + 1 + used.indexOf(p.list.ilfo - srcLfoCount - 1);
    ourUsed = used;
  }
  // Lists the source set through a paragraph style go through a style here too: a heading's
  // level style, or a list style of our own; other paragraphs carry their list directly.
  const srcLfos = listSrc?.lists.lfos.length ?? 0;
  const styleLists: StyleLists = { headings: new Map(), extra: [], src: writeCtx.headings };
  for (const p of paras) {
    const l = p.list;
    if (!l?.viaStyle) continue;
    if (!l.ilfo || l.ilfo > srcLfos) { l.viaStyle = undefined; continue; }
    const want = { ilfo: l.ilfo, ilvl: l.ilvl };
    if (l.hstyle) p.istd = l.hstyle;
    if (p.istd >= 1 && p.istd <= 9) {
      const h = styleLists.headings.get(p.istd) ?? (styleLists.headings.set(p.istd, want), want);
      if (h.ilfo !== want.ilfo || h.ilvl !== want.ilvl) l.viaStyle = undefined;
      continue;
    }
    let k = styleLists.extra.findIndex((x) => x.ilfo === want.ilfo && x.ilvl === want.ilvl);
    if (k < 0) k = styleLists.extra.push(want) - 1;
    p.istd = TEMPLATE_CSTD + k;
  }

  // Named paragraph styles of the source go after the list styles, one style each.
  const namedStyles: { name: string; style: DocParaStyle }[] = [];
  for (const p of paras) {
    const st = p.styleName && p.istd === 0 ? writeCtx.paraStyles.get(p.styleName) : undefined;
    if (!st) continue;
    let k = namedStyles.findIndex((x) => x.name === p.styleName);
    if (k < 0) k = namedStyles.push({ name: p.styleName!, style: st }) - 1;
    p.istd = TEMPLATE_CSTD + styleLists.extra.length + k;
  }
  styleLists.named = namedStyles;

  // Collect fonts (base four match the template order) + any run fonts, build the table.
  const fontNames = ["Times New Roman", "Symbol", "Arial", "Times"];
  const srcNormal = opts.source ? docSourceNormal(opts.source) : undefined;
  for (const f of [srcNormal?.font, ...[...writeCtx.headings.values()].map((h) => h.font)])
    if (f && !fontNames.some((n) => n.toLowerCase() === f.toLowerCase())) fontNames.push(f);
  for (const n of namedStyles) if (n.style.chp.font && !fontNames.some((f) => f.toLowerCase() === n.style.chp.font!.toLowerCase())) fontNames.push(n.style.chp.font);
  for (const p of paras) for (const r of p.runs) {
    if (r.font && !fontNames.some((n) => n.toLowerCase() === r.font!.toLowerCase())) fontNames.push(r.font);
  }
  for (const l of listSrc?.lists.lists ?? []) for (const lv of l.levels) for (const f of lv.fonts) {
    const name = listSrc!.fonts[f.ftc];
    if (name && !fontNames.some((n) => n.toLowerCase() === name.toLowerCase())) fontNames.push(name);
  }
  for (const lfo of listSrc?.lists.lfos ?? []) for (const d of lfo.dataLevels) for (const f of d.level.fonts) {
    const name = listSrc!.fonts[f.ftc];
    if (name && !fontNames.some((n) => n.toLowerCase() === name.toLowerCase())) fontNames.push(name);
  }
  const fontTable = buildFontTable(fontNames);

  // Inline pictures: build a self-contained Data-stream blob per image and record each one's
  // byte offset, which its CHPX then points at via sprmCPicLocation.
  const dataBuf = new Buf();
  for (const p of paras) for (const r of p.runs) {
    if (r.formData) { r.picLoc = dataBuf.length; dataBuf.bytes(r.formData); continue; }
    if (r.rawPic) { r.picLoc = dataBuf.length; dataBuf.bytes(r.rawPic); continue; }
    if (!r.image) continue;
    const kind = BLIP_KINDS[r.image.mime];
    if (!kind) continue;
    r.picLoc = dataBuf.length;
    // Cropped: the goal is the whole picture at this scale, mx / my then shrink it to the kept part.
    const c = r.image.look?.crop;
    const kw = c ? (100 - c[0] - c[2]) / 100 : 1, kh = c ? (100 - c[1] - c[3]) / 100 : 1;
    let pic = buildPictureData(r.image.bytes, kind, Math.round(r.image.wTwips / kw), Math.round(r.image.hTwips / kh));
    if (r.image.look && Object.keys(r.image.look).length) pic = setPicfLook(pic, r.image.look);
    if (c) pic = scalePicf(pic, r.image.wTwips / 15, r.image.hTwips / 15);
    dataBuf.bytes(pic);
  }

  // Revision (tracked-change) authors -> SttbfRMark, with an author->index resolver.
  // The table's first entry must be "Unknown" (an author-less mark points at it).
  const rmAuthorList: string[] = ["Unknown"];
  const anyRev = paras.some((p) => p.runs.some((r) => r.rev));
  for (const p of paras) for (const r of p.runs) if (r.rev && r.rmAuthor && !rmAuthorList.includes(r.rmAuthor)) rmAuthorList.push(r.rmAuthor);
  const rmIbst = (author: string) => Math.max(0, rmAuthorList.indexOf(author));

  // 1. Build the text stream (UTF-16LE) and record run/para fc boundaries.
  const chars: number[] = [];
  const charRuns: CharRun[] = [];
  const paraRuns: ParaRun[] = [];
  // the text width TOC page numbers align to (Word's default page when none is given)
  const textTw = page ? Math.round((page.widthPx - page.margin.left - page.margin.right) * 15) : 8640;
  const fcAt = (cp: number) => TEXT_START + cp * 2;
  const refCps: Record<SubKind, number[]> = { footnote: [], comment: [], endnote: [] }; // ref char CPs in the main doc
  const txtCps: Record<SubKind, number[]> = { footnote: [], comment: [], endnote: [] }; // text-span starts within each subdoc
  const regionBaseCp = new Map<SubKind, number>(); // CP where each subdocument starts
  const fieldChars: { cp: number; ch: number; flt: number }[] = []; // every field char (0x13/0x14/0x15)
  const bookmarkCps: { name: string; end: boolean; cp: number }[] = []; // bookmark boundaries
  const cmtRangeCps: { id: string; end: boolean; cp: number }[] = []; // commented-range bounds
  const floatAnchors: FloatAnchor[] = []; // floating pictures, keyed by their 0x08 anchor CP
  const sectionEnds: { endCp: number; geom: PageGeometry }[] = []; // section-boundary paragraphs
  let hddBaseCp = -1; // CP where the header/footer subdocument starts
  const storyCp: number[] = []; // CP where each header/footer story slot starts
  const boxBaseCp: [number, number] = [-1, -1]; // CP where each text box subdocument starts
  const boxCps: [number[], number[]] = [[], []]; // CP where each story (then the closing mark) starts
  for (let pi = 0; pi < paras.length; pi++) {
    const p = paras[pi];
    const paraStartCp = chars.length;
    for (const [kind, idx] of regionStartIdx) if (pi === idx) regionBaseCp.set(kind, paraStartCp);
    if (pi === hddStartIdx) hddBaseCp = paraStartCp;
    if (p.hddStory != null) storyCp[p.hddStory] = paraStartCp;
    for (const part of [0, 1] as const) if (pi === boxStartIdx[part]) boxBaseCp[part] = paraStartCp;
    if (p.boxStory) boxCps[p.boxStory.part][p.boxStory.k] = paraStartCp;
    if (p.noteBoundary) txtCps[p.noteBoundary].push(paraStartCp);
    const runList = p.runs.length ? p.runs : [{ text: "", b: false, i: false, u: false, strike: false } as Run];
    for (const r of runList) {
      const startCp = chars.length;
      if (r.fnRef) refCps[r.fnRef.kind].push(startCp);
      if (r.bookmark) bookmarkCps.push({ name: r.bookmark.name, end: r.bookmark.end, cp: startCp });
      if (r.cmtRange) cmtRangeCps.push({ id: r.cmtRange.id, end: r.cmtRange.end, cp: startCp });
      if (r.text === "\x13" || r.text === "\x14" || r.text === "\x15")
        fieldChars.push({ cp: startCp, ch: r.text.charCodeAt(0), flt: r.text === "\x13" ? (r.fldFlt ?? 0) : r.text === "\x14" ? 0xff : 0x80 });
      if (r.float) floatAnchors.push({ cp: startCp, float: r.float, txids: r.txids });
      if (r.shape) floatAnchors.push({ cp: startCp, shape: r.shape, txids: r.txids, z: r.z });
      for (const ch of r.text) chars.push(ch.codePointAt(0)!);
      charRuns.push({ fcStart: fcAt(startCp), fcEnd: fcAt(chars.length), grpprl: chpxGrpprl(r, fontTable.ftc, rmIbst) });
    }
    chars.push(p.endChar ?? 0x0d); // paragraph / cell / row mark
    // The mark takes the last run's CHPX, but never a special char's: a list marker formats
    // from the mark, and Word for the web drops a bullet whose mark has sprmCFSpec.
    const last = runList[runList.length - 1]!;
    if (last.special || last.oleId !== undefined || last.picLoc !== undefined) {
      const plain: Run = { ...last, text: "", special: false, oleId: undefined, picLoc: undefined, formData: undefined, iss: last.fnRef ? undefined : last.iss };
      charRuns.push({ fcStart: fcAt(chars.length - 1), fcEnd: fcAt(chars.length), grpprl: chpxGrpprl(plain, fontTable.ftc, rmIbst) });
    } else charRuns[charRuns.length - 1].fcEnd = fcAt(chars.length);
    paraRuns.push({ fcStart: fcAt(paraStartCp), fcEnd: fcAt(chars.length), grpprl: hugePapx(papxGrpprl(p, textTw), dataBuf), istd: p.istd });
    if (p.secBreak) sectionEnds.push({ endCp: chars.length, geom: p.secBreak });
  }
  const total = chars.length;
  // Each subdocument's char count is the gap to the next present subdocument, in Word's CP
  // order: main, footnote, header/footer, comment, endnote.
  const baseOf = (kind: SubKind) => regionBaseCp.get(kind) ?? -1;
  const ftnBase = baseOf("footnote");
  const cmtBase = baseOf("comment");
  const ednBase = baseOf("endnote");
  const present = [
    ["ftn", ftnBase], ["hdd", hddBaseCp], ["atn", cmtBase], ["edn", ednBase], ["txbx", boxBaseCp[0]], ["hdrtxbx", boxBaseCp[1]],
  ].filter(([, cp]) => (cp as number) >= 0).sort((a, b) => (a[1] as number) - (b[1] as number)) as [string, number][];
  const ccpText = present.length ? present[0][1] : total;
  const ccpOf = (tag: string): number => {
    const i = present.findIndex(([t]) => t === tag);
    if (i < 0) return 0;
    return (i + 1 < present.length ? present[i + 1][1] : total - (docEndMark ? 1 : 0)) - present[i][1];
  };
  const ccpFtn = ccpOf("ftn"), ccpHdd = ccpOf("hdd"), ccpAtn = ccpOf("atn"), ccpEdn = ccpOf("edn"), ccpTxbx = ccpOf("txbx"), ccpHdrTxbx = ccpOf("hdrtxbx");
  // Each slot starts where it was written, or (empty) where the next written one starts.
  const slotCp: number[] = [];
  const nSlots = 6 * (secKeys.length + 1);
  for (let k = nSlots - 1, next = ccpHdd - 1; k >= 0; k--) { if (storyCp[k] != null) next = storyCp[k]! - hddBaseCp; slotCp[k] = next; }
  // PlcfHdd: 6 footnote/endnote separator stories (empty) + six stories per section; the primary
  // header is the odd-header (index 7), the primary footer the odd-footer (index 9). The last
  // story ends at ccpHdd - 1, before the closing mark; the final CP is ignored.
  const plcfHdd = ccpHdd ? [0, 0, 0, 0, 0, 0, ...slotCp, ccpHdd - 1, ccpHdd] : [];
  // Field boundaries in the main document, so Word recognises PAGE/NUMPAGES/HYPERLINK/EQ fields
  // (the inline 0x13/0x14/0x15 chars alone are not enough).
  const mainFields = fieldChars.filter((fc) => fc.cp < ccpText);
  // Each subdocument keeps its own field table. Without the header/footer one, a reader sees
  // the 0x13/0x14/0x15 characters in a band as ordinary text and shows the field's
  // instruction next to its value: a page number in a footer rendered as "Page PAGE 1".
  const subFields = (base: number, ccp: number) => ccp
    ? fieldChars.filter((fc) => fc.cp >= base && fc.cp < base + ccp).map((fc) => ({ ...fc, cp: fc.cp - base }))
    : [];
  const hddFields = subFields(hddBaseCp, ccpHdd);
  const ftnFields = subFields(ftnBase, ccpFtn), ednFields = subFields(ednBase, ccpEdn), atnFields = subFields(cmtBase, ccpAtn);
  const relTo = (base: number, cps: number[]) => cps.map((c) => c - base);
  const ftnRefCps = refCps.footnote, ednRefCps = refCps.endnote, atnRefCps = refCps.comment;
  const ftnTxtCps = relTo(ftnBase, txtCps.footnote), ednTxtCps = relTo(ednBase, txtCps.endnote), atnTxtCps = relTo(cmtBase, txtCps.comment);
  // PLCF CPs: refs are absolute in the main doc (terminated at ccpText); text spans are
  // already relative to each subdocument and terminate at its char count.
  const plcffndRef = ccpFtn ? [...ftnRefCps, ccpText] : [];
  const plcfendRef = ccpEdn ? [...ednRefCps, ccpText] : [];
  const plcfandRef = ccpAtn ? [...atnRefCps, ccpText] : [];
  const plcffndTxt = ccpFtn ? [...ftnTxtCps, ccpFtn] : [];
  const plcfendTxt = ccpEdn ? [...ednTxtCps, ccpEdn] : [];
  const plcfandTxt = ccpAtn ? [...atnTxtCps, ccpAtn] : [];
  // Comment authors: a group of Xst (cch + UTF-16) indexed by each ATRD's ibst.
  const commentList = ccpAtn ? atnRefCps.map((_, i) => cmtById.get(refSeq.filter((r) => r.kind === "comment")[i]!.id)) : [];
  const authorNames = [...new Set(commentList.map((c) => c?.author || "Author"))];
  const authorIbst = commentList.map((c) => Math.max(0, authorNames.indexOf(c?.author || "Author")));
  const textBytes = new Uint8Array(total * 2);
  {
    const dv = new DataView(textBytes.buffer);
    for (let i = 0; i < total; i++) dv.setUint16(i * 2, chars[i] > 0xffff ? 0x3f : chars[i], true);
  }

  // 2. WordDocument = FIB template + text + CHPX FKP + PAPX FKP.
  const fib = b64(B64.FIB).slice(); // 1536 bytes
  const chpxFkps = buildChpxFkps(charRuns);
  const papxFkps = buildPapxFkps(paraRuns);
  const textEnd = TEXT_START + textBytes.length;
  const fkpBase = Math.ceil(textEnd / 512) * 512;
  const chpxPage0 = fkpBase / 512; // first CHPX FKP page number; PAPX pages follow
  const papxPage0 = chpxPage0 + chpxFkps.length;
  const afterFkp = (papxPage0 + papxFkps.length) * 512;
  // Sections: each boundary paragraph ends a section carrying its geometry; the final section
  // uses the document page. A SEPX is emitted for an explicit page geometry, whenever there is a
  // header/footer (Word ignores the header/footer stories without one), or for every section of
  // a multi-section document. Each present section's SEPX is a blob placed after the PAPX page.
  const defaultPage: PageGeometry = { widthPx: 816, heightPx: 1056, margin: { top: 96, right: 96, bottom: 96, left: 96 } };
  const needSepx = !!page || ccpHdd > 0 || sectionEnds.length > 0;
  const sections: { endCp: number; geom: PageGeometry | null }[] = sectionEnds.length
    ? [...sectionEnds.map((s) => ({ endCp: s.endCp, geom: s.geom as PageGeometry | null })), { endCp: ccpText, geom: page ?? defaultPage }]
    : [{ endCp: ccpText, geom: needSepx ? page ?? defaultPage : null }];
  const noteSprms = opts.source ? docNoteSprms(opts.source) : undefined;
  let sepxCursor = afterFkp;
  const sepxBlobs: { off: number; bytes: Uint8Array }[] = [];
  const sedFcSepx = sections.map((s, k) => {
    if (!s.geom) return 0xffffffff;
    const bytes = buildSepx(s.geom, k === 0 && !!hf?.titlePage, noteSprms, page?.noteFmt);
    const off = sepxCursor;
    sepxBlobs.push({ off, bytes });
    sepxCursor += bytes.length;
    return off;
  });
  const wdEndBase = sepxBlobs.length ? sepxCursor : afterFkp;
  // Floating pictures store their blips in a delay area appended to WordDocument; the FSPA table and
  // the drawing group go in the table stream (added below). ccpText bounds the FSPA anchor CPs.
  const delayBase = floatAnchors.length ? Math.ceil(wdEndBase / 4) * 4 : wdEndBase;
  // Anchors in the header/footer part go to the header drawing, at CPs within that part.
  const inHdd = (cp: number) => hddBaseCp >= 0 && cp >= hddBaseCp && cp < hddBaseCp + ccpHdd;
  const anchorsMain = floatAnchors.filter((a) => a.cp < ccpText);
  const anchorsHdr = floatAnchors.filter((a) => inHdd(a.cp)).map((a) => ({ ...a, cp: a.cp - hddBaseCp }));
  const floats = anchorsMain.length || anchorsHdr.length ? buildFloats(anchorsMain, ccpText, delayBase, anchorsHdr, ccpHdd) : null;
  const wdEnd = floats ? delayBase + floats.delay.length : wdEndBase;
  const wdLen = Math.max(4096, Math.ceil(wdEnd / 512) * 512);
  const wd = new Uint8Array(wdLen);
  wd.set(fib, 0);
  wd.set(textBytes, TEXT_START);
  chpxFkps.forEach((p, i) => wd.set(p.page, (chpxPage0 + i) * 512));
  papxFkps.forEach((p, i) => wd.set(p.page, (papxPage0 + i) * 512));
  for (const b of sepxBlobs) wd.set(b.bytes, b.off);
  if (floats) wd.set(floats.delay, delayBase);

  // 3. 1Table = STSH + PlcfSed + PlcfBteChpx + PlcfBtePapx + Clx + Sttbfffn.
  const stsh = buildStshWithHeadings(styleLists, opts.source ? docDefaultLang(opts.source) : undefined, fontTable.ftc, srcNormal);
  const sttb = fontTable.bytes;
  const tbl = new Buf();
  const fcStshf = 0;
  tbl.bytes(stsh);

  const fcSed = tbl.length;
  // PlcfSed: aCP[nSec+1] = {0, sec0End, sec1End, ...}; a Sed per section (fn, fcSepx, fnMpr, fcMpr).
  tbl.u32(0);
  for (const s of sections) tbl.u32(s.endCp);
  for (const fcSepx of sedFcSepx) {
    tbl.u16(0);
    tbl.u32(fcSepx);
    tbl.u16(0);
    tbl.u32(0xffffffff);
  }
  const lcbSed = tbl.length - fcSed;

  // PlcfBteChpx / PlcfBtePapx: an FC array (one boundary per FKP page + a final FC) then the page
  // number of each FKP. With multi-page FKPs each page covers a contiguous FC sub-range.
  const fcChpxBte = tbl.length;
  for (const p of chpxFkps) tbl.u32(p.fcStart);
  tbl.u32(chpxFkps[chpxFkps.length - 1].fcEnd);
  for (let i = 0; i < chpxFkps.length; i++) tbl.u32(chpxPage0 + i);
  const lcbChpxBte = tbl.length - fcChpxBte;

  const fcPapxBte = tbl.length;
  for (const p of papxFkps) tbl.u32(p.fcStart);
  tbl.u32(papxFkps[papxFkps.length - 1].fcEnd);
  for (let i = 0; i < papxFkps.length; i++) tbl.u32(papxPage0 + i);
  const lcbPapxBte = tbl.length - fcPapxBte;

  // Footnote / endnote PLCFs: reference CPs (each with a 2-byte FRD of 0 = auto-numbered)
  // and text-span CPs (no per-element data). Empty when the doc has no notes of that kind.
  const writeRefPlc = (cps: number[]): { fc: number; lcb: number } => {
    const fc = tbl.length;
    if (!cps.length) return { fc: 0, lcb: 0 };
    for (const cp of cps) tbl.u32(cp);
    // One FRD per reference. nAuto = 1 means the note is automatically numbered; 0 means it
    // carries a custom mark, and a reader that believes that shows the mark it finds, which
    // came out as '?'.
    for (let k = 0; k < cps.length - 1; k++) tbl.u16(1);
    return { fc, lcb: tbl.length - fc };
  };
  const writeTxtPlc = (cps: number[]): { fc: number; lcb: number } => {
    const fc = tbl.length;
    if (!cps.length) return { fc: 0, lcb: 0 };
    for (const cp of cps) tbl.u32(cp);
    return { fc, lcb: tbl.length - fc };
  };
  const fndRef = writeRefPlc(plcffndRef);
  const fndTxt = writeTxtPlc(plcffndTxt);
  const endRef = writeRefPlc(plcfendRef);
  const endTxt = writeTxtPlc(plcfendTxt);
  // Comment reference PLCF: CPs of the 0x05 marks + a 30-byte ATRD each (ibst = author index,
  // lTagBkmk = -1 for no bookmark range; all other fields zero).
  // The text each comment covers, in the order the comments appear. A comment with no range
  // is anchored at its mark alone, which is what lTagBkmk = -1 says.
  const commentRanges = ((): (({ start: number; end: number }) | null)[] => {
    const open = new Map<string, number>();
    const byId = new Map<string, { start: number; end: number }>();
    for (const r of cmtRangeCps) {
      if (r.end) {
        const start = open.get(r.id);
        if (start !== undefined) { byId.set(r.id, { start, end: r.cp }); open.delete(r.id); }
      } else open.set(r.id, r.cp);
    }
    return commentList.map((c) => (c ? byId.get(c.id) ?? null : null));
  })();
  const rangedComments = commentRanges.map((r, i) => ({ r, i })).filter((x) => x.r) as { r: { start: number; end: number }; i: number }[];
  const andRef = ((): { fc: number; lcb: number } => {
    const fc = tbl.length;
    if (!plcfandRef.length) return { fc: 0, lcb: 0 };
    for (const cp of plcfandRef) tbl.u32(cp);
    for (let k = 0; k < plcfandRef.length - 1; k++) {
      const atrd = new Uint8Array(30);
      const dv = new DataView(atrd.buffer);
      dv.setUint16(20, authorIbst[k] ?? 0, true); // ibst
      // lTagBkmk: the index of this comment's range in the annotation bookmark tables, or
      // -1 when it has none.
      const ranged = rangedComments.findIndex((x) => x.i === k);
      dv.setInt32(26, ranged >= 0 ? ranged : -1, true);
      tbl.bytes(atrd);
    }
    return { fc, lcb: tbl.length - fc };
  })();
  // ATRDPost10: each comment's date (and no parent), which the Word 97 ATRD has no room for.
  const atrdExtra = ((): { fc: number; lcb: number } => {
    if (!commentList.length) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    for (const c of commentList) { tbl.u32(encodeDttm(c?.date)); tbl.u16(0); tbl.u32(0); tbl.u32(0); tbl.u32(0); }
    return { fc, lcb: tbl.length - fc };
  })();
  // The annotation bookmark tables: one entry per commented range, giving the text it covers.
  const atnBkf = ((): { fc: number; lcb: number } => {
    if (!rangedComments.length) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    for (const x of rangedComments) tbl.u32(x.r.start);
    tbl.u32(ccpText);
    rangedComments.forEach((_, i) => { tbl.u16(i); tbl.u16(0); });
    return { fc, lcb: tbl.length - fc };
  })();
  const atnBkl = ((): { fc: number; lcb: number } => {
    if (!rangedComments.length) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    for (const x of rangedComments) tbl.u32(x.r.end);
    tbl.u32(ccpText); // CPs only, no data elements
    return { fc, lcb: tbl.length - fc };
  })();
  const atnBkmkSttb = ((): { fc: number; lcb: number } => {
    if (!rangedComments.length) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    tbl.u16(0xffff); // fExtend
    tbl.u16(rangedComments.length); // cData
    tbl.u16(10); // cbExtra: an ATNBE per entry
    for (let i = 0; i < rangedComments.length; i++) {
      tbl.u16(0); // an empty name
      tbl.u16(0x0100); // bmc: an annotation bookmark
      tbl.u32(i); // lTag: the ATRD lTagBkmk of its comment
      tbl.u32(0xffffffff); // lTagOld
    }
    return { fc, lcb: tbl.length - fc };
  })();
  const andTxt = writeTxtPlc(plcfandTxt);
  const hddPlc = writeTxtPlc(plcfHdd); // PlcfHdd is just a CP array (story boundaries)
  // Plcffld: (n+1) CPs of the field chars (terminated at ccpText) + an FLD(ch, flt) per char.
  const writeFldPlc = (fields: { cp: number; ch: number; flt: number }[], end: number): { fc: number; lcb: number } => {
    if (!fields.length) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    for (const f of fields) tbl.u32(f.cp);
    tbl.u32(end); // terminating CP
    for (const f of fields) { tbl.u8(f.ch); tbl.u8(f.flt); }
    return { fc, lcb: tbl.length - fc };
  };
  // The list tables, written only when the document actually has a list.
  const anyList = paras.some((p) => p.list);
  const lstPlc = ((): { fc: number; lcb: number } => {
    if (!anyList) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    const lst = buildPlfLst(listSrc, fontTable.ftc);
    tbl.bytes(lst.bytes);
    return { fc, lcb: lst.declaredLen };
  })();
  const lfoPlc = ((): { fc: number; lcb: number } => {
    if (!anyList) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    tbl.bytes(buildPlfLfo(listSrc, fontTable.ftc));
    return { fc, lcb: tbl.length - fc };
  })();
  // Bookmarks: their names, where each opens and where each closes. A bookmark whose start
  // has no matching end is dropped rather than written half-formed.
  const bookmarks = ((): { name: string; start: number; end: number }[] => {
    const open = new Map<string, number>();
    const out: { name: string; start: number; end: number }[] = [];
    for (const b of bookmarkCps) {
      if (b.cp >= ccpText) continue; // only the main document has a bookmark table here
      if (b.end) {
        const start = open.get(b.name);
        if (start !== undefined) { out.push({ name: b.name, start, end: b.cp }); open.delete(b.name); }
      } else open.set(b.name, b.cp);
    }
    return out.sort((a, b) => a.start - b.start);
  })();
  const bkmkSttb = ((): { fc: number; lcb: number } => {
    if (!bookmarks.length) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    tbl.u16(0xffff); // fExtend
    tbl.u16(bookmarks.length); // cData
    tbl.u16(0); // cbExtra
    for (const b of bookmarks) {
      tbl.u16(b.name.length);
      for (const ch of b.name) tbl.u16(ch.charCodeAt(0));
    }
    return { fc, lcb: tbl.length - fc };
  })();
  const bkf = ((): { fc: number; lcb: number } => {
    if (!bookmarks.length) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    for (const b of bookmarks) tbl.u32(b.start);
    tbl.u32(ccpText); // terminating CP
    // A 4-byte BKF each: the index of this bookmark's end in PlcfBkl, then flags.
    bookmarks.forEach((_, i) => { tbl.u16(i); tbl.u16(0); });
    return { fc, lcb: tbl.length - fc };
  })();
  const bkl = ((): { fc: number; lcb: number } => {
    if (!bookmarks.length) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    for (const b of bookmarks) tbl.u32(b.end);
    tbl.u32(ccpText); // terminating CP; PlcfBkl carries no data elements
    return { fc, lcb: tbl.length - fc };
  })();
  const fldPlc = writeFldPlc(mainFields, ccpText);
  const fldHdrPlc = writeFldPlc(hddFields, ccpHdd);
  const fldFtnPlc = writeFldPlc(ftnFields, ccpFtn);
  const fldEdnPlc = writeFldPlc(ednFields, ccpEdn);
  const fldAtnPlc = writeFldPlc(atnFields, ccpAtn);
  const fldTxbxPlc = writeFldPlc(subFields(boxBaseCp[0], ccpTxbx), ccpTxbx);
  const fldHdrTxbxPlc = writeFldPlc(subFields(boxBaseCp[1], ccpHdrTxbx), ccpHdrTxbx);
  // Text box stories: PlcftxbxTxt (CPs + a 22-byte FTXBXS each, the last a reserved sentinel)
  // and PlcfTxbxBkd (the same CPs + a 6-byte break descriptor each).
  const txbxPlc = (bkd: boolean, part: 0 | 1 = 0): { fc: number; lcb: number } => {
    const ccp = part ? ccpHdrTxbx : ccpTxbx;
    if (!ccp) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    const rel = boxCps[part].map((c) => c - boxBaseCp[part]);
    for (const c of rel) tbl.u32(c);
    tbl.u32(ccp);
    const spidOf = (k: number) => (part ? floats?.txidSpidHdr : floats?.txidSpid)?.get((k + 1) << 16) ?? 0;
    rel.forEach((_, k) => {
      const last = k === rel.length - 1;
      if (bkd) { tbl.u16(last ? 0 : k); tbl.u16(0); tbl.u16(last ? 0 : 0x0800); return; }
      if (last) { for (let i = 0; i < 22; i++) tbl.u8(0); return; }
      tbl.u32(1); tbl.u32(0); tbl.u16(0); tbl.u32(0xffffffff); tbl.u32(spidOf(k)); tbl.u32(0);
    });
    return { fc, lcb: tbl.length - fc };
  };
  const txbxTxt = txbxPlc(false);
  const txbxBkd = txbxPlc(true);
  const hdrTxbxTxt = txbxPlc(false, 1);
  const hdrTxbxBkd = txbxPlc(true, 1);
  // SttbfRMark: revision author names as an extended Sttbf (double-byte, no extra data).
  const rmSttb = ((): { fc: number; lcb: number } => {
    if (!anyRev) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    tbl.u16(0xffff); // fExtend
    tbl.u16(rmAuthorList.length); // cData
    tbl.u16(0); // cbExtra
    for (const name of rmAuthorList) {
      tbl.u16(name.length);
      for (const ch of name) tbl.u16(ch.charCodeAt(0));
    }
    return { fc, lcb: tbl.length - fc };
  })();
  // GrpXstAtnOwners: the author names as back-to-back Xst (cch u16 + UTF-16 chars).
  const grpXst = ((): { fc: number; lcb: number } => {
    const fc = tbl.length;
    if (!authorNames.length) return { fc: 0, lcb: 0 };
    for (const name of authorNames) {
      tbl.u16(name.length);
      for (const ch of name) tbl.u16(ch.charCodeAt(0));
    }
    return { fc, lcb: tbl.length - fc };
  })();
  // Floating pictures: the FSPA anchor table and the OfficeArt drawing group live in the table stream.
  const spaMom = ((): { fc: number; lcb: number } => {
    if (!floats || !anchorsMain.length) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    tbl.bytes(floats.fspa);
    return { fc, lcb: tbl.length - fc };
  })();
  const spaHdr = ((): { fc: number; lcb: number } => {
    if (!floats || !anchorsHdr.length) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    tbl.bytes(floats.fspaHdr);
    return { fc, lcb: tbl.length - fc };
  })();
  const dggInfo = ((): { fc: number; lcb: number } => {
    if (!floats) return { fc: 0, lcb: 0 };
    const fc = tbl.length;
    tbl.bytes(floats.dgg);
    return { fc, lcb: tbl.length - fc };
  })();

  const fcClx = tbl.length;
  // Clx = Pcdt(0x02) + lcb(4) + PlcPcd{ aCP[2]={0,total}, aPcd[1]{flags:0, fc, prm:0} }. The
  // single piece spans the whole text (main + note subdocuments).
  const plcPcd = new Buf();
  plcPcd.u32(0);
  plcPcd.u32(total);
  plcPcd.u16(0); // PCD flags
  plcPcd.u32(TEXT_START); // FcCompressed: fCompressed=0, fc = byte offset of text
  plcPcd.u16(0); // prm
  const plc = plcPcd.done();
  tbl.u8(0x02);
  tbl.u32(plc.length);
  tbl.bytes(plc);
  const lcbClx = tbl.length - fcClx;

  const fcSttb = tbl.length;
  tbl.bytes(sttb);
  const lcbSttb = tbl.length - fcSttb;
  const fcDop = tbl.length;
  const dop = buildDop(opts.source ? docDop(opts.source) : undefined);
  if (opts.facingPages !== undefined) dop[0] = (dop[0]! & ~1) | (opts.facingPages ? 1 : 0); // fFacingPages
  if (page && (page.mirrorMargins || opts.source)) dop[6] = (dop[6]! & ~0x20) | (page.mirrorMargins ? 0x20 : 0); // fMirrorMargins
  // Note number formats: DopBase nfcFtnRef (bits 2-5) and nfcEdnRef (bits 6-9) of the word at 0x36.
  const nfcBits = (v: string | undefined, shift: number) => { if (v && NFC[v] != null) { const w = (dop[0x36]! | (dop[0x37]! << 8)) & ~(15 << shift) | (NFC[v]! << shift); dop[0x36] = w & 0xff; dop[0x37] = w >> 8; } };
  nfcBits(page?.noteFmt?.footnote, 2);
  nfcBits(page?.noteFmt?.endnote, 6);
  tbl.bytes(dop);

  const table = tbl.done();

  // 4. Patch the FIB: ccpText, the subdocument char counts, cbMac, and the fc/lcb pointers.
  patchFib(wd, {
    ccpText,
    ccpFtn,
    ccpHdd,
    ccpAtn,
    ccpEdn,
    ccpTxbx,
    ccpHdrTxbx,
    cbMac: wdLen,
    pointers: [
      [FC.stshf, fcStshf, stsh.length],
      [FC.plcffndRef, fndRef.fc, fndRef.lcb],
      [FC.plcffndTxt, fndTxt.fc, fndTxt.lcb],
      [FC.plcfandRef, andRef.fc, andRef.lcb],
      [FC.plcfandTxt, andTxt.fc, andTxt.lcb],
      [FC.plcfHdd, hddPlc.fc, hddPlc.lcb],
      [FC.plcffldMom, fldPlc.fc, fldPlc.lcb],
      [FC.plcffldHdr, fldHdrPlc.fc, fldHdrPlc.lcb],
      [FC.plcffldFtn, fldFtnPlc.fc, fldFtnPlc.lcb],
      [FC.plcffldEdn, fldEdnPlc.fc, fldEdnPlc.lcb],
      [FC.plcffldAtn, fldAtnPlc.fc, fldAtnPlc.lcb],
      [FC.sttbfAtnBkmk, atnBkmkSttb.fc, atnBkmkSttb.lcb],
      [FC.plcfAtnBkf, atnBkf.fc, atnBkf.lcb],
      [FC.plcfAtnBkl, atnBkl.fc, atnBkl.lcb],
      [FC.sttbfBkmk, bkmkSttb.fc, bkmkSttb.lcb],
      [FC.plcfBkf, bkf.fc, bkf.lcb],
      [FC.plcfBkl, bkl.fc, bkl.lcb],
      [FC.plfLst, lstPlc.fc, lstPlc.lcb],
      [FC.plfLfo, lfoPlc.fc, lfoPlc.lcb],
      [FC.sttbfRMark, rmSttb.fc, rmSttb.lcb],
      [FC.plcfSed, fcSed, lcbSed],
      [FC.plcfBteChpx, fcChpxBte, lcbChpxBte],
      [FC.plcfBtePapx, fcPapxBte, lcbPapxBte],
      [FC.clx, fcClx, lcbClx],
      [FC.sttbfffn, fcSttb, lcbSttb],
      [FC.dop, fcDop, DOP_LEN],
      [FC.grpXstAtnOwners, grpXst.fc, grpXst.lcb],
      [FC.plcfendRef, endRef.fc, endRef.lcb],
      [FC.plcfendTxt, endTxt.fc, endTxt.lcb],
      [FC.plcfspaMom, spaMom.fc, spaMom.lcb],
      [FC.dggInfo, dggInfo.fc, dggInfo.lcb],
      [FC.plcftxbxTxt, txbxTxt.fc, txbxTxt.lcb],
      [FC.plcffldTxbx, fldTxbxPlc.fc, fldTxbxPlc.lcb],
      [FC.plcfTxbxBkd, txbxBkd.fc, txbxBkd.lcb],
      [FC.plcfspaHdr, spaHdr.fc, spaHdr.lcb],
      [FC.plcfHdrtxbxTxt, hdrTxbxTxt.fc, hdrTxbxTxt.lcb],
      [FC.plcffldHdrTxbx, fldHdrTxbxPlc.fc, fldHdrTxbxPlc.lcb],
      [FC.plcfTxbxHdrBkd, hdrTxbxBkd.fc, hdrTxbxBkd.lcb],
      [FC.atrdExtra, atrdExtra.fc, atrdExtra.lcb],
    ],
  });

  return writeCfb([
    { name: "WordDocument", data: wd },
    { name: "1Table", data: table },
    ...(dataBuf.length ? [{ name: "Data", data: dataBuf.done() }] : []),
    { name: "\x05SummaryInformation", data: propertySet(opts.source, "\x05SummaryInformation") ?? b64(B64.SUMMARY) },
    { name: "\x05DocumentSummaryInformation", data: propertySet(opts.source, "\x05DocumentSummaryInformation") ?? b64(B64.DOCSUMMARY) },
  ], objectPool());
}

// The source's own property set stream (title, author, dates, editing time), kept as stored.
function propertySet(src: Uint8Array | undefined, name: string): Uint8Array | undefined {
  if (!src) return undefined;
  try {
    const d = readCfb(src).get(name);
    return d && d.length >= 48 && d[0] === 0xfe && d[1] === 0xff ? d : undefined; // PropertySetStream byte order mark
  } catch {
    return undefined;
  }
}

// The ObjectPool storage holding the embedded objects the written body still references.
function objectPool(): CfbStorage[] {
  const kids = [...writeCtx.used].map((id) => writeCtx.eqs.get(id) ?? writeCtx.ole(id)).filter((s): s is CfbStorage => !!s);
  return kids.length ? [{ name: "ObjectPool", children: kids }] : [];
}

function patchFib(
  wd: Uint8Array,
  opts: { ccpText: number; ccpFtn?: number; ccpHdd?: number; ccpAtn?: number; ccpEdn?: number; ccpTxbx?: number; ccpHdrTxbx?: number; cbMac: number; pointers: [number, number, number][] },
): void {
  const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  const csw = dv.getUint16(32, true);
  const rgLwOff = 34 + csw * 2 + 2;
  const cslw = dv.getUint16(34 + csw * 2, true);
  const blobOffset = rgLwOff + cslw * 4 + 2;
  // FibRgFcLcb2002 (136 pairs, for fcAtrdExtra) declared by nFib 0x0101 with cswNew 0, as
  // LibreOffice writes it: Word for the web refuses an nFib that does not match the pair count.
  const pairs = dv.getUint16(blobOffset - 2, true);
  if (pairs < 136) {
    const end = blobOffset + 136 * 8;
    wd.fill(0, blobOffset + pairs * 8, end + 6);
    dv.setUint16(blobOffset - 2, 136, true);
  }
  dv.setUint16(2, 0x0101, true); // nFib
  dv.setUint16(blobOffset + 136 * 8, 0, true); // cswNew
  dv.setUint32(rgLwOff + 0, opts.cbMac, true); // cbMac (fibRgLw[0])
  dv.setInt32(rgLwOff + 12, opts.ccpText, true); // ccpText (fibRgLw[3])
  dv.setInt32(rgLwOff + 16, opts.ccpFtn ?? 0, true); // ccpFtn (fibRgLw[4])
  dv.setInt32(rgLwOff + 20, opts.ccpHdd ?? 0, true); // ccpHdd (fibRgLw[5])
  dv.setInt32(rgLwOff + 28, opts.ccpAtn ?? 0, true); // ccpAtn (fibRgLw[7])
  dv.setInt32(rgLwOff + 32, opts.ccpEdn ?? 0, true); // ccpEdn (fibRgLw[8])
  dv.setInt32(rgLwOff + 36, opts.ccpTxbx ?? 0, true); // ccpTxbx (fibRgLw[9])
  dv.setInt32(rgLwOff + 40, opts.ccpHdrTxbx ?? 0, true); // ccpHdrTxbx (fibRgLw[10])
  for (const [idx, fc, lcb] of opts.pointers) {
    dv.setUint32(blobOffset + idx * 8, fc, true);
    dv.setUint32(blobOffset + idx * 8 + 4, lcb, true);
  }
}
