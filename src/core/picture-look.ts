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
