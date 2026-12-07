// A picture's rotation, flip and border: kept as data-rdoc-rot (degrees, clockwise),
// data-rdoc-flip ("h", "v", "hv") and data-rdoc-border ("<pt>pt #rrggbb" or "none"), and drawn
// with an inline transform and border. A writer touches the file's own values only when the
// attribute is there, so a picture nobody turned keeps whatever the file said.

export interface PictureBorder { pt: number; color: string }

export function parsePictureBorder(v: string | null): PictureBorder | null {
  const m = /^([\d.]+)pt\s+(#[0-9a-f]{6})$/i.exec((v ?? "").trim());
  return m && Number(m[1]) > 0 ? { pt: Number(m[1]), color: m[2]!.toLowerCase() } : null;
}

/** The CSS for a picture's look, from its attribute values ("" when it has none). */
export function pictureLookCss(rot: number, flip: string, border: PictureBorder | null): string {
  const tf: string[] = [];
  if (rot % 360) tf.push(`rotate(${Math.round(rot * 100) / 100}deg)`);
  const sx = flip.includes("h") ? -1 : 1, sy = flip.includes("v") ? -1 : 1;
  if (sx < 0 || sy < 0) tf.push(`scale(${sx}, ${sy})`);
  const css: string[] = [];
  if (tf.length) css.push(`transform:${tf.join(" ")}`);
  if (border) css.push(`border:${border.pt}pt solid ${border.color}`, "box-sizing:border-box");
  return css.join(";");
}

/** The attributes (with the inline style that draws them) a reader puts on a picture. */
export function pictureLookAttrs(rot: number, flip: string, border: PictureBorder | null): { attrs: string; css: string } {
  let attrs = "";
  if (rot % 360) attrs += ` data-rdoc-rot="${Math.round(rot * 100) / 100}"`;
  if (flip) attrs += ` data-rdoc-flip="${flip}"`;
  if (border) attrs += ` data-rdoc-border="${border.pt}pt ${border.color}"`;
  return { attrs, css: pictureLookCss(rot, flip, border) };
}

/** Draw an element's look again after its attributes changed. */
export function applyPictureLook(img: HTMLElement): void {
  const rot = Number(img.getAttribute("data-rdoc-rot")) || 0;
  const flip = img.getAttribute("data-rdoc-flip") ?? "";
  const border = parsePictureBorder(img.getAttribute("data-rdoc-border"));
  const tf: string[] = [];
  if (rot % 360) tf.push(`rotate(${rot}deg)`);
  const sx = flip.includes("h") ? -1 : 1, sy = flip.includes("v") ? -1 : 1;
  if (sx < 0 || sy < 0) tf.push(`scale(${sx}, ${sy})`);
  img.style.transform = tf.join(" ");
  img.style.border = border ? `${border.pt}pt solid ${border.color}` : "";
  img.style.boxSizing = border ? "border-box" : "";
}

/** Merge extra CSS into an attribute string that may already carry a style="...". */
export function withStyle(attrs: string, css: string): string {
  if (!css) return attrs;
  return attrs.includes(' style="') ? attrs.replace(' style="', ` style="${css};`) : `${attrs} style="${css}"`;
}

// Cropping: data-rdoc-crop="l,t,r,b", the percent of the picture cut from each side, shown by
// an SVG src that wraps the picture itself, so the uncropped picture is always at hand.
export type Crop = [number, number, number, number];

export function parseCrop(v: string | null | undefined): Crop | null {
  const p = (v ?? "").split(",").map(Number);
  if (p.length !== 4 || p.some((n) => !Number.isFinite(n))) return null;
  return 100 - p[0]! - p[2]! > 0 && 100 - p[1]! - p[3]! > 0 ? (p as Crop) : null;
}

const isCut = (c: Crop | null): c is Crop => !!c && c.some((n) => Math.abs(n) > 1e-6);
const r3 = (n: number) => Math.round(n * 1000) / 1000;

/** The picture `url` cropped (percent per side), as an SVG data URL; w and h its display size. */
export function croppedUrl(url: string, [l, t, r, b]: Crop, w?: number, h?: number): string {
  const size = w && h ? ` width="${Math.round(w)}" height="${Math.round(h)}"` : "";
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" class="rdoc-crop"${size} viewBox="${r3(l)} ${r3(t)} ${r3(100 - l - r)} ${r3(100 - t - b)}" preserveAspectRatio="none"><image width="100" height="100" preserveAspectRatio="none" href="${url}"/></svg>`;
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}

/** The picture a src shows before any crop (the src itself when it is not a cropped one). */
export function uncroppedUrl(src: string): string {
  if (!src.startsWith("data:image/svg+xml;charset=utf-8,%3Csvg")) return src;
  let svg: string;
  try { svg = decodeURIComponent(src.slice(src.indexOf(",") + 1)); } catch { return src; }
  if (!svg.includes('class="rdoc-crop"')) return src;
  return /<image [^>]*href="([^"]+)"/.exec(svg)?.[1] ?? src;
}

/** A picture's src and crop attribute for a crop: cut (an SVG src) or whole (its own src). */
export function setPictureCrop(img: HTMLElement, crop: Crop): void {
  const orig = uncroppedUrl(img.getAttribute("src") ?? "");
  const w = Number(img.getAttribute("width")) || 0, h = Number(img.getAttribute("height")) || 0;
  img.setAttribute("data-rdoc-crop", crop.map(r3).join(","));
  img.setAttribute("src", isCut(crop) ? croppedUrl(orig, crop, w, h) : orig);
}

/** Whether a crop cuts anything. */
export const cropCuts = (c: Crop | null): boolean => isCut(c);
