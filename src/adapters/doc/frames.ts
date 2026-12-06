// Paragraphs in a positioned frame (the PAP frame sprms of [MS-DOC] 2.6.2) as an editable shape:
// a text box placed like a drawing, its paragraphs written back with the frame on each.
import { bytesToBase64 } from "../../core/util";
import { inlineBlocks } from "./shape-html";

const r2 = (n: number) => Math.round(n * 100) / 100;

export interface Frame {
  pcVert?: number; pcHorz?: number;
  dxa?: number; dya?: number; // stored values (XAS_plusOne / YAS_plusOne)
  w?: number; h?: number; minH?: boolean;
  wr?: number;
}

const SIZE = [1, 1, 2, 4, 2, 2, 0, 3];

/** The frame sprms of a paragraph's carried frame bytes. */
export function parseFrame(b: Uint8Array): Frame {
  const f: Frame = {};
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  for (let i = 0; i + 2 <= b.length;) {
    const op = dv.getUint16(i, true);
    i += 2;
    const sz = SIZE[op >> 13]!;
    if (!sz || i + sz > b.length) break;
    const s16 = sz === 2 ? dv.getInt16(i, true) : 0;
    if (op === 0x261b) { f.pcVert = (b[i]! >> 4) & 3; f.pcHorz = (b[i]! >> 6) & 3; }
    else if (op === 0x8418) f.dxa = s16;
    else if (op === 0x8419) f.dya = s16;
    else if (op === 0x841a) f.w = s16;
    else if (op === 0x442b) { const u = dv.getUint16(i, true); f.h = u & 0x7fff; f.minH = (u & 0x8000) !== 0; }
    else if (op === 0x2423) f.wr = b[i];
    i += sz;
  }
  return f;
}

/** A frame the editor places as a box: one with a fixed width. An auto-width frame (a drop
 *  cap, a frame sized by its widest line) stays as framed paragraphs. */
export function boxedFrame(b: Uint8Array): Frame | null {
  const f = parseFrame(b);
  return f.w && f.w > 0 && f.pcVert !== 3 && f.pcHorz !== 3 ? f : null;
}

export interface FrameOpts { colW: number; z: number }

/** The shape markup of framed paragraphs (`inner`: their block HTML). */
export function frameHtml(bytes: Uint8Array, inner: string, f: Frame, o: FrameOpts): string {
  const w = r2(f.w! / 15);
  const wrap = f.wr === 1 ? "topbottom" : f.wr === 3 ? "front" : f.wr === 4 || f.wr === 5 ? "tight" : "square";
  const x = f.dxa && f.dxa > 0 ? r2((f.dxa - 1) / 15) : 0, y = f.dya && f.dya > 0 ? r2((f.dya - 1) / 15) : 0;
  const align = f.dxa === -4 ? "center" : f.dxa === -8 ? "right"
    : f.dxa && f.dxa > 0 && wrap !== "front" ? ((x + w / 2) / o.colW > 0.66 ? "right" : (x + w / 2) / o.colW > 0.34 ? "center" : "left") : "left";
  const attrs = [`data-doc-frame="${bytesToBase64(bytes)}"`, 'data-shape-plain="1"', `data-shape-wrap="${wrap}"`, `data-shape-align="${align}"`, `data-shape-z="${o.z}"`];
  if (wrap === "front") {
    const relh = f.pcHorz === 2 ? "page" : "margin", relv = f.pcVert === 1 ? "page" : f.pcVert === 0 ? "margin" : "para";
    attrs.push(`data-shape-relh="${relh}"`, `data-shape-relv="${relv}"`, `data-shape-x="${x}"`, `data-shape-y="${y}"`, `style="left:${x}px;top:${y}px"`);
  }
  // An auto height follows the text; an exact or minimum one is the box's.
  const css = [`width:${w}px`, f.h ? `${f.minH ? "min-height" : "height"}:${r2(f.h / 15)}px` : "height:auto"];
  const body = `<span class="docx-shape-body" contenteditable="true" style="padding:0">${inlineBlocks(inner) || '<span class="docx-tb-p"><br></span>'}</span>`;
  return `<span class="docx-shape" contenteditable="false" ${attrs.join(" ")}><span class="docx-shape-box" style="${css.join(";")}">${body}</span></span>`;
}

const px = (v: string | null | undefined) => parseFloat(v ?? "") || 0;
const tw = (v: number) => Math.round(v * 15);

/** The frame bytes for a frame shape's paragraphs: as stored, unless it was moved, sized or
 *  rewrapped; then its position, size and wrap sprms are rewritten and the rest kept. */
export function frameBytes(el: HTMLElement, colW: number): Uint8Array {
  const src = Uint8Array.from(atob(el.getAttribute("data-doc-frame") ?? ""), (c) => c.charCodeAt(0));
  const dirty = el.getAttribute("data-shape-dirty") ?? "";
  if (!/\b(pos|look|wrap)\b/.test(dirty)) return src;
  const f = parseFrame(src);
  const box = el.querySelector<HTMLElement>(":scope > .docx-shape-box");
  const out: number[] = [];
  const dv = new DataView(src.buffer, src.byteOffset, src.byteLength);
  const set = new Set([0x261b, 0x8418, 0x8419, 0x841a, 0x442b, 0x2423]);
  for (let i = 0; i + 2 <= src.length;) {
    const op = dv.getUint16(i, true), sz = SIZE[op >> 13]!;
    if (!sz) break;
    if (!set.has(op)) out.push(...src.subarray(i, i + 2 + sz));
    i += 2 + sz;
  }
  const s16 = (op: number, v: number) => out.push(op & 0xff, op >> 8, v & 0xff, (v >> 8) & 0xff);
  const wrap = el.getAttribute("data-shape-wrap");
  let { pcVert = 2, pcHorz = 0, dxa = 0, dya = 0 } = f;
  if (/\b(pos|wrap)\b/.test(dirty)) {
    if (wrap === "front" || wrap === "behind") {
      const relh = el.getAttribute("data-shape-relh"), relv = el.getAttribute("data-shape-relv");
      pcHorz = relh === "page" ? 2 : 1;
      pcVert = relv === "page" ? 1 : relv === "margin" ? 0 : 2;
      dxa = tw(px(el.getAttribute("data-shape-x"))) + 1;
      dya = tw(px(el.getAttribute("data-shape-y"))) + 1;
    } else {
      // Wrapped: at the top of its paragraph, aligned across the column.
      const a = el.getAttribute("data-shape-align");
      pcHorz = 0; dxa = a === "right" ? -8 : a === "center" ? -4 : 0;
      if (pcVert === 2 && dya > 0) dya = 0;
    }
  }
  const w = box ? px(box.style.width) || box.offsetWidth : colW;
  const hCss = box?.style.height && box.style.height !== "auto" ? px(box.style.height) : 0;
  const minCss = box ? px(box.style.minHeight) : 0;
  const wr = !/\bwrap\b/.test(dirty) && f.wr !== undefined ? f.wr : wrap === "topbottom" ? 1 : wrap === "front" || wrap === "behind" ? 3 : wrap === "tight" ? 4 : f.wr === 0 ? 0 : 2;
  out.push(0x1b, 0x26, (pcVert << 4) | (pcHorz << 6));
  s16(0x8418, dxa);
  s16(0x8419, dya);
  s16(0x841a, tw(w));
  const h = hCss ? tw(hCss) & 0x7fff : minCss ? (tw(minCss) & 0x7fff) | 0x8000 : 0;
  s16(0x442b, h);
  out.push(0x23, 0x24, wr);
  return Uint8Array.from(out);
}
