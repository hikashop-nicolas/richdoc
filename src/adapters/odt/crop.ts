// Picture cropping for odt: fo:clip on a frame's graphic style, as the editor's crop percentages.
import type { Crop } from "../../core/picture-look";
// fo:clip="rect(top, right, bottom, left)" gives the lengths cut from each edge of the picture
// at its natural size, which comes from its pixel size and resolution (96 dpi when unstated).

/** A picture's natural size in px at 96 dpi, from its header (PNG, JPEG, GIF, BMP). */
export function imageNaturalPx(b: Uint8Array): { w: number; h: number } | null {
  const u16be = (o: number) => (b[o]! << 8) | b[o + 1]!;
  const u32be = (o: number) => ((b[o]! << 24) >>> 0) + ((b[o + 1]! << 16) | (b[o + 2]! << 8) | b[o + 3]!);
  const u16le = (o: number) => b[o]! | (b[o + 1]! << 8);
  const i32le = (o: number) => b[o]! | (b[o + 1]! << 8) | (b[o + 2]! << 16) | (b[o + 3]! << 24);
  if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) {
    const w = u32be(16), h = u32be(20);
    let dpiX = 96, dpiY = 96;
    // pHYs: pixels per metre (unit 1).
    for (let o = 8; o + 12 <= b.length; ) {
      const len = u32be(o);
      const type = String.fromCharCode(b[o + 4]!, b[o + 5]!, b[o + 6]!, b[o + 7]!);
      if (type === "pHYs" && b[o + 16] === 1) {
        dpiX = u32be(o + 8) * 0.0254 || 96;
        dpiY = u32be(o + 12) * 0.0254 || 96;
      }
      if (type === "IDAT" || type === "IEND") break;
      o += 12 + len;
    }
    return { w: (w * 96) / dpiX, h: (h * 96) / dpiY };
  }
  if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8) {
    let dpiX = 96, dpiY = 96;
    for (let o = 2; o + 9 < b.length; ) {
      if (b[o] !== 0xff) { o++; continue; }
      const m = b[o + 1]!;
      const len = u16be(o + 2);
      // JFIF density: units 1 = dots per inch, 2 = dots per cm.
      if (m === 0xe0 && String.fromCharCode(b[o + 4]!, b[o + 5]!, b[o + 6]!, b[o + 7]!) === "JFIF") {
        const unit = b[o + 11], dx = u16be(o + 12), dy = u16be(o + 14);
        if (unit === 1 && dx && dy) { dpiX = dx; dpiY = dy; }
        else if (unit === 2 && dx && dy) { dpiX = dx * 2.54; dpiY = dy * 2.54; }
      }
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
        const h = u16be(o + 5), w = u16be(o + 7);
        return { w: (w * 96) / dpiX, h: (h * 96) / dpiY };
      }
      o += 2 + len;
    }
    return null;
  }
  if (b.length > 10 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { w: u16le(6), h: u16le(8) };
  if (b.length > 26 && b[0] === 0x42 && b[1] === 0x4d) return { w: Math.abs(i32le(18)), h: Math.abs(i32le(22)) };
  return null;
}

/** A picture's crop (percent cut per side, l t r b) from an fo:clip value, or null. */
export function clipCrop(clip: string | undefined, bytes: Uint8Array | undefined, lenToPx: (v: string | null) => number | undefined): Crop | null {
  const m = /^\s*rect\(([^)]*)\)\s*$/i.exec(clip ?? "");
  if (!m || !bytes) return null;
  const parts = m[1]!.split(/[\s,]+/).filter(Boolean);
  if (parts.length !== 4) return null;
  const nat = imageNaturalPx(bytes);
  if (!nat || nat.w <= 0 || nat.h <= 0) return null;
  const [t, r, bt, l] = parts.map((p) => (p === "auto" ? 0 : lenToPx(p) ?? 0));
  if (!t && !r && !bt && !l) return null;
  const pct = (v: number, of: number) => Math.round((Math.max(0, v) / of) * 10000) / 100;
  const c: Crop = [pct(l!, nat.w), pct(t!, nat.h), pct(r!, nat.w), pct(bt!, nat.h)];
  return 100 - c[0] - c[2] > 0 && 100 - c[1] - c[3] > 0 ? c : null;
}

/** The fo:clip for a crop of a picture (its natural size at its resolution), or null when uncut. */
export function cropClip(crop: Crop, bytes: Uint8Array): string | null {
  const nat = imageNaturalPx(bytes);
  if (!nat || crop.every((v) => !v)) return null;
  const cm = (pct: number, of: number) => `${Math.round(((pct / 100) * of * 2.54 / 96) * 1e6) / 1e6}cm`;
  return `rect(${cm(crop[1], nat.h)}, ${cm(crop[2], nat.w)}, ${cm(crop[3], nat.h)}, ${cm(crop[0], nat.w)})`;
}
