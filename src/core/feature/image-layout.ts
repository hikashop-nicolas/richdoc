// Image layout toolbar: a small bar shown above a selected image to set how it sits relative
// to the text (in line / wrap / break / behind / in front), its alignment, and its alt text.
// It only writes the format-agnostic data-rdoc-* attributes (the adapters map them to docx
// wp:anchor / odt draw:frame); CSS renders them. Behind/front images can be dragged to position.
import { t } from "../i18n";
import { makeDialogAccessible } from "./dialog-a11y";
import type { ImageWrap } from "../types";
import { applyCaption, captionAfter, captionText, topBlock } from "./caption";
import { behindAt, dropWrapped, ghostOf, placeImg, restack, setZ, stack, topZ } from "./stacking";
import { askText, colorChooser, setupPopovers } from "./popover";
import { applyPictureLook, parseCrop, parsePictureBorder, setPictureCrop, uncroppedUrl, type Crop } from "../picture-look";
import { placeholderPictureUrl } from "../util";

/** Bring forward / send back: the same pictures as the shape bar's. */
export const ORDER_ICONS = {
  front: '<svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true"><rect x="1.5" y="1.5" width="8" height="8" rx="1" fill="currentColor" opacity=".35"/><rect x="6.5" y="6.5" width="8" height="8" rx="1" fill="currentColor"/></svg>',
  back: '<svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true"><rect x="6.5" y="6.5" width="8" height="8" rx="1" fill="currentColor" opacity=".35"/><rect x="1.5" y="1.5" width="8" height="8" rx="1" fill="currentColor"/></svg>',
};

export interface ImageLayoutDeps {
  wrap: HTMLElement;
  doc: HTMLElement; // the editable body; the offset parent for behind/front images
  scroll: HTMLElement;
  mark: () => void;
  getZoom: () => number;
  reposition: () => void; // re-place the resize handle after a layout change moves the image
  replace?: (img: HTMLImageElement) => void; // pick another picture for this one
  resetSize?: (img: HTMLImageElement) => void; // back to the picture's own size
  setSize?: (img: HTMLImageElement, w: number, h: number) => void; // a size typed in the size panel
  editChart?: (chart: HTMLElement) => void; // open the chart dialog for a chart (odt img, docx span)
  /** What the format saves of a picture's look: rotation, flip and border, or flip and border
   *  (with rotation out of line for "floating"). */
  look?: "full" | "flip" | "floating";
  /** Whether the format saves a picture's crop. */
  crop?: boolean;
}

export const WRAP_ICONS: Record<"inline" | "square" | "tight" | "topbottom" | "behind" | "front", string> = {
  inline:
    '<svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true"><rect x="1.5" y="5" width="5" height="6" rx="1" fill="currentColor"/><rect x="8" y="5.4" width="6.5" height="1.4" rx=".6" fill="currentColor"/><rect x="8" y="9.2" width="6.5" height="1.4" rx=".6" fill="currentColor"/></svg>',
  square:
    '<svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true"><rect x="1.5" y="2.5" width="6" height="6" rx="1" fill="currentColor"/><rect x="9" y="2.8" width="5.5" height="1.3" rx=".5" fill="currentColor"/><rect x="9" y="6" width="5.5" height="1.3" rx=".5" fill="currentColor"/><rect x="1.5" y="10.6" width="13" height="1.3" rx=".5" fill="currentColor"/><rect x="1.5" y="13.2" width="13" height="1.3" rx=".5" fill="currentColor"/></svg>',
  tight:
    '<svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true"><path d="M8 2.2 11 6 8 9.8 5 6z" fill="currentColor"/><rect x="11.5" y="3.2" width="3" height="1.2" rx=".5" fill="currentColor"/><rect x="12" y="6" width="2.5" height="1.2" rx=".5" fill="currentColor"/><rect x="1.5" y="3.2" width="3" height="1.2" rx=".5" fill="currentColor"/><rect x="1.5" y="6" width="2.5" height="1.2" rx=".5" fill="currentColor"/><rect x="1.5" y="11" width="13" height="1.3" rx=".5" fill="currentColor"/><rect x="1.5" y="13.4" width="13" height="1.3" rx=".5" fill="currentColor"/></svg>',
  topbottom:
    '<svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true"><rect x="1.5" y="1.5" width="13" height="1.3" rx=".5" fill="currentColor"/><rect x="1.5" y="3.9" width="13" height="1.3" rx=".5" fill="currentColor"/><rect x="4.5" y="6.4" width="7" height="3.2" rx="1" fill="currentColor"/><rect x="1.5" y="10.8" width="13" height="1.3" rx=".5" fill="currentColor"/><rect x="1.5" y="13.2" width="13" height="1.3" rx=".5" fill="currentColor"/></svg>',
  behind:
    '<svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true"><rect x="3.5" y="3.5" width="9" height="9" rx="1" fill="currentColor" opacity=".35"/><rect x="1.5" y="5.2" width="13" height="1.5" rx=".6" fill="currentColor"/><rect x="1.5" y="8.6" width="13" height="1.5" rx=".6" fill="currentColor"/></svg>',
  front:
    '<svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true"><rect x="1.5" y="5.2" width="13" height="1.5" rx=".6" fill="currentColor" opacity=".35"/><rect x="1.5" y="8.6" width="13" height="1.5" rx=".6" fill="currentColor" opacity=".35"/><rect x="3.5" y="3.5" width="9" height="9" rx="1" fill="currentColor"/></svg>',
};
/** The floating toolbars' other icons (16 px, drawn in the text colour). */
const svg = (body: string, fill = true) => `<svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true"${fill ? ' fill="currentColor"' : ' fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"'}>${body}</svg>`;
export const BAR_ICONS = {
  move: svg('<path d="M8 1 10.4 3.4H8.75V7.25H12.6V5.6L15 8l-2.4 2.4V8.75H8.75v3.85h1.65L8 15l-2.4-2.4h1.65V8.75H3.4v1.65L1 8l2.4-2.4v1.65h3.85V3.4H5.6z"/>'),
  fill: svg('<path d="M3 8 7.5 3.5l4.5 4.5-4.5 4.5z"/><path d="M5.5 1.5 7.5 3.5"/><path d="M13.5 9.5s1.2 1.5 1.2 2.3a1.2 1.2 0 0 1-2.4 0c0-.8 1.2-2.3 1.2-2.3z" fill="currentColor" stroke="none"/>', false),
  outline: svg('<rect x="2.5" y="2.5" width="11" height="9" rx="1.5"/>', false),
  size: svg('<path d="M9.5 2.5h4v4M13.5 2.5 9 7M6.5 13.5h-4v-4M2.5 13.5 7 9"/>', false),
  trash: svg('<path d="M2.5 4.5h11M6 4.5V3h4v1.5M4 4.5l.8 9h6.4l.8-9M6.75 7v4.5M9.25 7v4.5"/>', false),
  weight: svg('<path d="M2 3.5h12" stroke-width="1"/><path d="M2 7.5h12" stroke-width="2"/><path d="M2 12h12" stroke-width="3"/>', false),
  lock: svg('<path d="M6.5 9.5 9.5 6.5"/><path d="M7.5 4.5l1-1a2.5 2.5 0 0 1 3.5 3.5l-1 1M8.5 11.5l-1 1A2.5 2.5 0 0 1 4 9l1-1"/>', false),
  width: svg('<path d="M1.5 8h13M4 5.5 1.5 8 4 10.5M12 5.5l2.5 2.5-2.5 2.5"/>', false),
  height: svg('<path d="M8 1.5v13M5.5 4 8 1.5 10.5 4M5.5 12 8 14.5l2.5-2.5"/>', false),
  alt: svg('<path d="M2.5 3.5h11v7h-6l-3 2.5v-2.5h-2z"/><path d="M5 6h6M5 8h4"/>', false),
  replace: svg('<rect x="1.5" y="3.5" width="9" height="8" rx="1"/><path d="m1.5 10 3-3 3 3"/><path d="M12 6.5a3 3 0 0 1 2.5 3M14.5 9.5l-1.5-.5M14.5 9.5l.5-1.5"/>', false),
  reset: svg('<rect x="4.5" y="4.5" width="7" height="7" rx="1"/><path d="M1.5 4.5v-3h3M14.5 4.5v-3h-3M1.5 11.5v3h3M14.5 11.5v3h-3"/>', false),
  embed: svg('<rect x="1.5" y="5.5" width="13" height="9" rx="1"/><path d="M8 1v8M5.5 6.5 8 9l2.5-2.5"/>', false),
  chart: svg('<rect x="2" y="8" width="3" height="6" rx=".5"/><rect x="6.5" y="4" width="3" height="10" rx=".5"/><rect x="11" y="6" width="3" height="8" rx=".5"/>'),
  rotate: svg('<path d="M3 8a5 5 0 1 0 1.5-3.5M3 2.5v2.5h2.5"/>', false),
  rotateL: svg('<path d="M3 8a5 5 0 1 0 1.5-3.5M3 2.5v2.5h2.5"/>', false),
  rotateR: svg('<path d="M13 8a5 5 0 1 1-1.5-3.5M13 2.5v2.5h-2.5"/>', false),
  flipH: svg('<path d="M8 1.5v13" stroke-dasharray="1.5 1.5"/><path d="M6 4 2 12h4zM10 4l4 8h-4z"/>', false),
  flipV: svg('<path d="M1.5 8h13" stroke-dasharray="1.5 1.5"/><path d="M4 6 12 2v4zM4 10l8 4v-4z"/>', false),
  border: svg('<rect x="2" y="2" width="12" height="12" rx="1" stroke-width="2.2"/>', false),
  crop: svg('<path d="M4 1.5V12h10.5M1.5 4H12v10.5"/>', false),
  relink: svg('<path d="M6.5 9.5 9.5 6.5"/><path d="M7.5 4.5l1-1a2.5 2.5 0 0 1 3.5 3.5l-1 1M8.5 11.5l-1 1A2.5 2.5 0 0 1 4 9l1-1"/><path d="M12 12.5h3M13.5 11v3" />', false),
};
export const ALIGN_ICONS: Record<"left" | "center" | "right", string> = {
  left: '<svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><rect x="2" y="3" width="8" height="1.6" rx=".6"/><rect x="2" y="7" width="12" height="1.6" rx=".6"/><rect x="2" y="11" width="8" height="1.6" rx=".6"/></svg>',
  center: '<svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><rect x="4" y="3" width="8" height="1.6" rx=".6"/><rect x="2" y="7" width="12" height="1.6" rx=".6"/><rect x="4" y="11" width="8" height="1.6" rx=".6"/></svg>',
  right: '<svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><rect x="6" y="3" width="8" height="1.6" rx=".6"/><rect x="2" y="7" width="12" height="1.6" rx=".6"/><rect x="6" y="11" width="8" height="1.6" rx=".6"/></svg>',
};

export function setupImageLayout(deps: ImageLayoutDeps) {
  const { wrap, doc, scroll, mark, getZoom, reposition, replace, resetSize, setSize, editChart, look, crop } = deps;
  let img: HTMLImageElement | null = null;

  const bar = document.createElement("div");
  bar.className = "docxedit-imgbar";
  bar.setAttribute("role", "toolbar");
  bar.setAttribute("aria-label", t("pictureBar"));
  bar.hidden = true;
  const mkBtn = (svg: string, title: string, fn: () => void): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-imgbar-btn";
    b.innerHTML = svg;
    b.title = title;
    b.setAttribute("aria-label", title);
    b.addEventListener("mousedown", (e) => e.preventDefault()); // keep the image selected
    b.addEventListener("click", (e) => {
      e.stopPropagation();
      fn();
    });
    return b;
  };
  // Apply a wrap mode. inline = remove the layout attrs (back in line with text). Switching to
  // behind/front seeds the offset from where the image currently sits so it does not jump.
  const setWrap = (mode: "inline" | ImageWrap): void => {
    if (!img) return;
    if (mode === "inline") {
      for (const a of ["data-rdoc-wrap", "data-rdoc-align", "data-rdoc-x", "data-rdoc-y", "data-rdoc-wrapdist", "data-rdoc-relh", "data-rdoc-relv"]) img.removeAttribute(a);
      // Drop the left/top/margin the floating layout set; the picture's own look stays.
      for (const prop of ["left", "top", "margin", "margin-left", "margin-top", "margin-right", "margin-bottom", "z-index", "position"]) img.style.removeProperty(prop);
    } else {
      if (mode === "behind" || mode === "front") {
        if (!/^(behind|front)$/.test(img.getAttribute("data-rdoc-wrap") ?? "")) {
          // Placed from its column and paragraph, as Word places a picture it floats, where it was.
          const before = img.getBoundingClientRect();
          img.setAttribute("data-rdoc-relh", "margin");
          img.setAttribute("data-rdoc-relv", "para");
          img.setAttribute("data-rdoc-x", "0");
          img.setAttribute("data-rdoc-y", "0");
          img.setAttribute("data-rdoc-wrap", mode);
          placeImg(img, getZoom());
          const after = img.getBoundingClientRect(), z = getZoom() || 1;
          img.setAttribute("data-rdoc-x", String(Math.round((before.left - after.left) / z)));
          img.setAttribute("data-rdoc-y", String(Math.round((before.top - after.top) / z)));
          img.removeAttribute("data-rdoc-wrap"); // still "not floating" for the order below
        }
        for (const at of ["data-rdoc-absx", "data-rdoc-absy"]) img.removeAttribute(at); // behind/front carry their own x/y
      } else {
        // square / tight / top-and-bottom: the editor positions these by alignment, so drop any
        // imported absolute offset (it would otherwise re-emit a stale position the user can't see).
        for (const at of ["data-rdoc-absx", "data-rdoc-absy", "data-rdoc-x", "data-rdoc-y", "data-rdoc-relh", "data-rdoc-relv"]) img.removeAttribute(at);
        img.style.left = img.style.top = "";
      }
      const floated = img.getAttribute("data-rdoc-wrap") === "behind" || img.getAttribute("data-rdoc-wrap") === "front";
      img.setAttribute("data-rdoc-wrap", mode);
      if (!img.getAttribute("data-rdoc-align")) img.setAttribute("data-rdoc-align", "left");
      if (mode === "behind" || mode === "front") {
        if (!floated) setZ(img, topZ([doc])); // a newly floating picture goes on top
        placeImg(img, getZoom());
      } else img.style.zIndex = "";
    }
    stack([doc]);
    mark();
    reposition();
    sync();
    place();
  };
  const setAlign = (a: "left" | "center" | "right"): void => {
    if (!img || !img.getAttribute("data-rdoc-wrap")) return;
    img.setAttribute("data-rdoc-align", a);
    // Choosing an alignment replaces an imported absolute offset with the alignment model.
    for (const at of ["data-rdoc-absx", "data-rdoc-absy", "data-rdoc-x", "data-rdoc-y"]) img.removeAttribute(at);
    mark();
    reposition();
    sync();
    place();
  };
  // A small dialog to set the image's alt text and an (optional) figure caption together.
  const overlay = document.createElement("div");
  overlay.className = "docxedit-dialog-overlay";
  overlay.hidden = true;
  const panel = document.createElement("div");
  panel.className = "docxedit-dialog docxedit-imgdialog";
  const dlgTitle = document.createElement("div");
  dlgTitle.className = "docxedit-dialog-title";
  dlgTitle.textContent = t("imageOptions");
  const mkField = (label: string): { row: HTMLElement; input: HTMLInputElement } => {
    const row = document.createElement("label");
    row.className = "docxedit-dialog-row docxedit-imgdialog-field";
    const span = document.createElement("span");
    span.textContent = label;
    const input = document.createElement("input");
    input.type = "text";
    input.className = "docxedit-dialog-font";
    row.append(span, input);
    return { row, input };
  };
  const altField = mkField(t("altText"));
  const capField = mkField(t("caption"));
  const dlgActions = document.createElement("div");
  dlgActions.className = "docxedit-dialog-row docxedit-dialog-actions";
  const dlgCancel = document.createElement("button");
  dlgCancel.type = "button"; dlgCancel.className = "docxedit-menu-item"; dlgCancel.textContent = t("cancel");
  const dlgApply = document.createElement("button");
  dlgApply.type = "button"; dlgApply.className = "docxedit-menu-item docxedit-dialog-primary"; dlgApply.textContent = t("apply");
  dlgActions.append(dlgCancel, dlgApply);
  panel.append(dlgTitle, altField.row, capField.row, dlgActions);
  overlay.appendChild(panel);
  wrap.appendChild(overlay);
  makeDialogAccessible(overlay);
  // The dialog keeps its own image reference: opening it moves focus, which deselects the image
  // (img -> null), so apply must act on the image captured when the dialog opened.
  let dlgImg: HTMLImageElement | null = null;
  const closeDlg = (): void => { overlay.hidden = true; dlgImg = null; };
  const editAlt = (): void => {
    if (!img) return;
    dlgImg = img;
    altField.input.value = img.getAttribute("alt") || "";
    const block = topBlock(img, doc);
    const cap = block ? captionAfter(block, "figure") : null;
    capField.input.value = cap ? captionText(cap) : "";
    overlay.hidden = false;
    altField.input.focus();
  };
  dlgApply.addEventListener("click", () => {
    if (!dlgImg) { closeDlg(); return; }
    dlgImg.setAttribute("alt", altField.input.value);
    const block = topBlock(dlgImg, doc);
    if (block) applyCaption(block, "figure", capField.input.value);
    closeDlg();
    mark();
  });
  dlgCancel.addEventListener("click", closeDlg);
  overlay.addEventListener("mousedown", (e) => { if (e.target === overlay) closeDlg(); });
  overlay.addEventListener("keydown", (e) => { if (e.key === "Escape") { e.preventDefault(); closeDlg(); } });

  const wrapBtns: Record<string, HTMLButtonElement> = {
    inline: mkBtn(WRAP_ICONS.inline, t("wrapInline"), () => setWrap("inline")),
    square: mkBtn(WRAP_ICONS.square, t("wrapSquare"), () => setWrap("square")),
    tight: mkBtn(WRAP_ICONS.tight, t("wrapTight"), () => setWrap("tight")),
    topbottom: mkBtn(WRAP_ICONS.topbottom, t("wrapTopBottom"), () => setWrap("topbottom")),
    behind: mkBtn(WRAP_ICONS.behind, t("wrapBehind"), () => setWrap("behind")),
    front: mkBtn(WRAP_ICONS.front, t("wrapFront"), () => setWrap("front")),
  };
  const sep = document.createElement("span");
  sep.className = "docxedit-imgbar-sep";
  const alignBtns: Record<string, HTMLButtonElement> = {
    left: mkBtn(ALIGN_ICONS.left, t("alignLeft"), () => setAlign("left")),
    center: mkBtn(ALIGN_ICONS.center, t("alignCenter"), () => setAlign("center")),
    right: mkBtn(ALIGN_ICONS.right, t("alignRight"), () => setAlign("right")),
  };
  const sep2 = document.createElement("span");
  sep2.className = "docxedit-imgbar-sep";
  // Stacking order among the floating pictures and shapes.
  const sepZ = document.createElement("span");
  sepZ.className = "docxedit-imgbar-sep";
  const order = (dir: 1 | -1) => { if (img) { restack(img, dir, [doc]); mark(); } };
  const frontBtn = mkBtn(ORDER_ICONS.front, t("shapeBringFront"), () => order(1));
  const backBtn = mkBtn(ORDER_ICONS.back, t("shapeSendBack"), () => order(-1));
  const altBtn = document.createElement("button");
  altBtn.type = "button";
  altBtn.className = "docxedit-imgbar-btn docxedit-imgbar-alt";
  altBtn.innerHTML = BAR_ICONS.alt;
  altBtn.title = t("imageOptions");
  altBtn.setAttribute("aria-label", t("imageOptions"));
  altBtn.addEventListener("mousedown", (e) => e.preventDefault());
  altBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    editAlt();
  });
  bar.append(wrapBtns.inline!, wrapBtns.square!, wrapBtns.tight!, wrapBtns.topbottom!, wrapBtns.behind!, wrapBtns.front!, sep, alignBtns.left!, alignBtns.center!, alignBtns.right!, sepZ, frontBtn, backBtn, sep2, altBtn);
  const replaceBtn = replace ? mkBtn(BAR_ICONS.replace, t("replacePicture"), () => { if (img) replace(img); }) : null;
  const resetBtn = resetSize ? mkBtn(BAR_ICONS.reset, t("resetPictureSize"), () => { if (img) { resetSize(img); reposition(); place(); } }) : null;
  // A linked picture: stored in the file from the copy shown (when there is one), or linked elsewhere.
  const embedBtn = mkBtn(BAR_ICONS.embed, t("embedPicture"), () => {
    if (!img || img.hasAttribute("data-rdoc-nodata")) return;
    img.removeAttribute("data-rdoc-link");
    mark();
    sync();
    place();
  });
  const relinkBtn = mkBtn(BAR_ICONS.relink, t("relinkPicture"), () => void relink());
  const relink = async (): Promise<void> => {
    const target = img;
    if (!target) return;
    const was = target.getAttribute("data-rdoc-link") ?? "";
    const v = (await askText(wrap, { label: t("pictureLinkPrompt"), value: was, okLabel: t("apply"), cancelLabel: t("cancel"), anchor: relinkBtn.getBoundingClientRect() }))?.trim();
    if (!v || v === was || !target.isConnected) return;
    target.setAttribute("data-rdoc-link", v);
    if (target.hasAttribute("data-rdoc-nodata")) {
      const w = Number(target.getAttribute("width")) || target.getBoundingClientRect().width || 96;
      const h = Number(target.getAttribute("height")) || target.getBoundingClientRect().height || 32;
      target.src = placeholderPictureUrl(v.split(/[\\/]/).pop() || v, w, h);
    }
    target.title = v;
    mark();
  };
  // An embedded object's size: width and height in centimetres, its proportions kept unless unlocked.
  const sizeBtn = mkBtn(BAR_ICONS.size, t("objectSize"), () => {});
  const PX_CM = 96 / 2.54;
  const num = (label: string) => {
    const i = document.createElement("input");
    i.type = "number"; i.min = "0.2"; i.step = "0.1";
    i.className = "docxedit-shapebar-num";
    i.title = label;
    i.setAttribute("aria-label", label);
    return i;
  };
  const wIn = num(t("shapeWidthCm")), hIn = num(t("shapeHeightCm"));
  const lock = mkBtn(BAR_ICONS.lock, t("shapeKeepRatio"), () => lock.setAttribute("aria-pressed", String(lock.getAttribute("aria-pressed") !== "true")));
  lock.setAttribute("aria-pressed", "true");
  const sizeRow = (icon: string, input: HTMLInputElement) => {
    const r = document.createElement("div");
    r.className = "rdoc-pop-row";
    const ic = document.createElement("span");
    ic.className = "rdoc-pop-icon";
    ic.setAttribute("aria-hidden", "true");
    ic.innerHTML = icon;
    const u = document.createElement("span");
    u.className = "rdoc-pop-unit";
    u.textContent = "cm";
    r.append(ic, input, u);
    return r;
  };
  const lockRow = document.createElement("div");
  lockRow.className = "rdoc-pop-row";
  lockRow.appendChild(lock);
  const sizePanel = document.createElement("div");
  sizePanel.className = "rdoc-pop-body";
  sizePanel.append(sizeRow(BAR_ICONS.width, wIn), sizeRow(BAR_ICONS.height, hIn), lockRow);
  const curSize = (el: HTMLImageElement): [number, number] => [Number(el.getAttribute("width")) || el.getBoundingClientRect().width || 0, Number(el.getAttribute("height")) || el.getBoundingClientRect().height || 0];
  const showSize = () => {
    if (!img) return;
    const [w, h] = curSize(img);
    wIn.value = String(Math.round((w / PX_CM) * 100) / 100);
    hIn.value = String(Math.round((h / PX_CM) * 100) / 100);
  };
  const typed = (which: "w" | "h") => {
    const v = parseFloat((which === "w" ? wIn : hIn).value);
    if (!img || !setSize || !(v > 0)) return;
    const [w0, h0] = curSize(img);
    let w = which === "w" ? v * PX_CM : w0, h = which === "h" ? v * PX_CM : h0;
    if (lock.getAttribute("aria-pressed") === "true" && w0 > 0 && h0 > 0) { if (which === "w") h = (w * h0) / w0; else w = (h * w0) / h0; }
    setSize(img, w, h);
    reposition();
    showSize();
    place();
  };
  wIn.addEventListener("change", () => typed("w"));
  hIn.addEventListener("change", () => typed("h"));
  // A docx chart is span.docx-chart around its picture; an odt chart is the img itself.
  const chartOf = (el: HTMLImageElement | null): HTMLElement | null => (el?.closest(".docx-chart") as HTMLElement | null) ?? null;
  const chartBtn = editChart ? mkBtn(BAR_ICONS.chart, t("editChart"), () => { const c = chartOf(img); if (c) editChart(c); }) : null;
  if (chartBtn) bar.append(chartBtn);
  bar.append(embedBtn, relinkBtn, sizeBtn);
  if (replaceBtn) bar.append(replaceBtn);
  if (resetBtn) bar.append(resetBtn);
  wrap.appendChild(bar);
  // Rotate a quarter turn and flip; a border of a colour and width.
  const changeLook = (fn: (el: HTMLImageElement) => void) => {
    if (!img) return;
    fn(img);
    applyPictureLook(img);
    mark();
    reposition();
    place();
  };
  const turn = (by: number) => changeLook((el) => el.setAttribute("data-rdoc-rot", String((((Number(el.getAttribute("data-rdoc-rot")) || 0) + by) % 360 + 360) % 360)));
  const flipBy = (axis: "h" | "v") => changeLook((el) => {
    const f = el.getAttribute("data-rdoc-flip") ?? "";
    const next = (axis === "h" ? !f.includes("h") : f.includes("h")) ? "h" : "";
    el.setAttribute("data-rdoc-flip", next + ((axis === "v" ? !f.includes("v") : f.includes("v")) ? "v" : ""));
  });
  const rotateBtn = mkBtn(BAR_ICONS.rotate, t("pictureRotate"), () => {});
  const rotatePanel = document.createElement("div");
  rotatePanel.className = "rdoc-pop-row";
  const rotL = mkBtn(BAR_ICONS.rotateL, t("pictureRotateLeft"), () => turn(-90));
  const rotR = mkBtn(BAR_ICONS.rotateR, t("pictureRotateRight"), () => turn(90));
  const flipHBtn = mkBtn(BAR_ICONS.flipH, t("pictureFlipH"), () => flipBy("h"));
  const flipVBtn = mkBtn(BAR_ICONS.flipV, t("pictureFlipV"), () => flipBy("v"));
  rotatePanel.append(rotL, rotR, flipHBtn, flipVBtn);
  const borderBtn = mkBtn(BAR_ICONS.border, t("pictureBorder"), () => {});
  const borderPanel = document.createElement("div");
  borderPanel.className = "rdoc-pop-body";
  let borderPt = 1;
  const setBorder = (color: string | null) => changeLook((el) => {
    if (!color) { el.setAttribute("data-rdoc-border", "none"); return; }
    el.setAttribute("data-rdoc-border", `${borderPt}pt ${color.toLowerCase()}`);
  });
  const borderColors = colorChooser({ noneLabel: t("pictureNoBorder"), otherLabel: t("shapeOtherColor"), onPick: (c) => setBorder(c) });
  const borderW = document.createElement("select");
  borderW.setAttribute("aria-label", t("pictureBorderWidth"));
  borderW.title = t("pictureBorderWidth");
  for (const w of [0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6]) borderW.add(new Option(`${w} pt`, String(w)));
  borderW.value = "1";
  borderW.addEventListener("change", () => {
    borderPt = Number(borderW.value) || 1;
    const b = img && parsePictureBorder(img.getAttribute("data-rdoc-border"));
    if (b) setBorder(b.color);
  });
  borderPanel.append(borderColors.el, borderW);
  const showBorder = () => {
    const b = img && parsePictureBorder(img.getAttribute("data-rdoc-border"));
    borderColors.set(b ? b.color : null);
    if (b) { borderPt = b.pt; borderW.value = [...borderW.options].some((o) => Number(o.value) === b.pt) ? String(b.pt) : borderW.value; }
  };
  // Crop: the percent cut from each side; the picture keeps its scale, so its box shrinks.
  const cropBtn = mkBtn(BAR_ICONS.crop, t("pictureCrop"), () => {});
  const cropPanel = document.createElement("div");
  cropPanel.className = "rdoc-pop-body rdoc-crop-panel";
  const cropIns = (["cropLeft", "cropTop", "cropRight", "cropBottom"] as const).map((key) => {
    const i = document.createElement("input");
    i.type = "number"; i.min = "0"; i.max = "95"; i.step = "1";
    i.className = "docxedit-shapebar-num";
    i.title = t(key);
    i.setAttribute("aria-label", t(key));
    const r = document.createElement("label");
    r.className = "rdoc-pop-row";
    const sp = document.createElement("span");
    sp.className = "rdoc-pop-label";
    sp.textContent = t(key);
    const u = document.createElement("span");
    u.className = "rdoc-pop-unit";
    u.textContent = "%";
    r.append(sp, i, u);
    cropPanel.appendChild(r);
    return i;
  });
  const cropOf = (el: HTMLImageElement): Crop => parseCrop(el.getAttribute("data-rdoc-crop")) ?? [0, 0, 0, 0];
  const showCrop = () => { if (img) cropOf(img).forEach((v, i) => { cropIns[i]!.value = String(Math.round(v * 10) / 10); }); };
  const setCrop = (next: Crop) => {
    if (!img) return;
    const was = cropOf(img);
    // At most 95% cut across or down, the rest kept.
    const c = next.map((v) => Math.max(0, Math.min(95, v))) as Crop;
    if (c[0] + c[2] > 95) c[2] = 95 - c[0];
    if (c[1] + c[3] > 95) c[3] = 95 - c[1];
    const [w, h] = curSize(img);
    const kw = (100 - c[0] - c[2]) / (100 - was[0] - was[2]), kh = (100 - c[1] - c[3]) / (100 - was[1] - was[3]);
    if (w && h) { img.setAttribute("width", String(Math.max(1, Math.round(w * kw)))); img.setAttribute("height", String(Math.max(1, Math.round(h * kh)))); }
    setPictureCrop(img, c);
    if (setSize) setSize(img, Number(img.getAttribute("width")) || w * kw, Number(img.getAttribute("height")) || h * kh);
    mark();
    reposition();
    showCrop();
    place();
  };
  for (const i of cropIns) i.addEventListener("change", () => setCrop(cropIns.map((x) => parseFloat(x.value) || 0) as Crop));
  const noCrop = document.createElement("button");
  noCrop.type = "button";
  noCrop.className = "docxedit-menu-item";
  noCrop.textContent = t("cropNone");
  noCrop.addEventListener("click", () => setCrop([0, 0, 0, 0]));
  cropPanel.appendChild(noCrop);
  if (crop) bar.insertBefore(cropBtn, sep2);
  if (look) bar.insertBefore(rotateBtn, sep2);
  if (look) bar.insertBefore(borderBtn, sep2);
  const pops = setupPopovers(wrap, bar);
  pops.add(sizeBtn, t("objectSize"), sizePanel, showSize);
  pops.add(rotateBtn, t("pictureRotate"), rotatePanel);
  pops.add(borderBtn, t("pictureBorder"), borderPanel, showBorder);
  pops.add(cropBtn, t("pictureCrop"), cropPanel, showCrop);

  // Reflect the image's current wrap/align on the buttons; hide alignment for behind/front.
  const sync = (): void => {
    const w = img?.getAttribute("data-rdoc-wrap") ?? "inline";
    for (const [k, b] of Object.entries(wrapBtns)) { b.classList.toggle("is-on", k === w); b.setAttribute("aria-pressed", String(k === w)); }
    // What this picture offers: an object or a linked picture has its own set.
    const ole = !!img?.hasAttribute("data-rdoc-ole"), linked = !!img?.hasAttribute("data-rdoc-link"), noData = !!img?.hasAttribute("data-rdoc-nodata");
    const fixed = !!img?.hasAttribute("data-rdoc-inline-only");
    for (const b of Object.values(wrapBtns)) b.hidden = fixed;
    sep2.hidden = fixed;
    const chart = !!chartOf(img);
    altBtn.hidden = ole;
    if (replaceBtn) replaceBtn.hidden = ole || chart;
    if (resetBtn) resetBtn.hidden = ole || noData || chart;
    sizeBtn.hidden = !ole || !setSize;
    if (chartBtn) chartBtn.hidden = !chart;
    // A picture's look: not on an object, a chart or a picture kept in its old markup.
    const plain = !ole && !chart && !fixed;
    rotateBtn.hidden = !look || !plain;
    rotL.hidden = rotR.hidden = !(look === "full" || (look === "floating" && w !== "inline"));
    borderBtn.hidden = !look || !plain;
    // Only a picture whose own pixels are at hand (a stored raster or SVG) can be cropped.
    cropBtn.hidden = !crop || !plain || noData || !uncroppedUrl(img?.getAttribute("src") ?? "").startsWith("data:image/");
    embedBtn.hidden = !linked || noData;
    relinkBtn.hidden = !linked;
    relinkBtn.title = linked ? `${t("relinkPicture")}: ${img!.getAttribute("data-rdoc-link")}` : t("relinkPicture");
    const aligned = w === "square" || w === "topbottom" || w === "tight";
    sepZ.hidden = frontBtn.hidden = backBtn.hidden = !(w === "behind" || w === "front");
    sep.hidden = !aligned;
    for (const b of Object.values(alignBtns)) b.hidden = !aligned;
    const a = img?.getAttribute("data-rdoc-align") ?? "left";
    for (const [k, b] of Object.entries(alignBtns)) { b.classList.toggle("is-on", k === a); b.setAttribute("aria-pressed", String(k === a)); }
  };
  // Position the bar just above the image (or below if there is no room), clamped to the view.
  const place = (): void => {
    if (!img || !wrap.contains(img)) {
      bar.hidden = true;
      return;
    }
    bar.hidden = false;
    const ir = img.getBoundingClientRect();
    // Inside what is on screen: the visual viewport (a zoomed phone) and the editor itself.
    const vv = window.visualViewport, wr = wrap.getBoundingClientRect();
    const lo = Math.max(vv ? vv.offsetLeft : 0, wr.width ? wr.left : 0) + 8;
    const hi = Math.min(vv ? vv.offsetLeft + vv.width : window.innerWidth, wr.width ? wr.right : Infinity) - 8;
    bar.style.maxWidth = `${Math.max(120, hi - lo)}px`;
    const bw = bar.offsetWidth || 220;
    const bh = bar.offsetHeight || 32;
    let left = Math.max(lo, Math.min(ir.left, hi - bw));
    let top = ir.top - bh - 6;
    if (top < 8) top = ir.bottom + 6;
    bar.style.left = `${left}px`;
    bar.style.top = `${top}px`;
    pops.place();
  };

  // Drag a behind/front image to reposition it (offsets are in the doc's own px, so divide the
  // screen delta by the zoom). Other wrap modes flow with the text and are not draggable.
  // A wrapped picture (square, tight, top and bottom) shows where it will land instead, and moves
  // on the drop to the paragraph there, aligned as dropped.
  let drag: { startX: number; startY: number; baseX: number; baseY: number; flow?: ReturnType<typeof ghostOf> | null; moved?: boolean } | null = null;
  const onDown = (e: PointerEvent): void => {
    // A selected picture behind the text is also picked up from the gaps between the letters.
    if (!img || (img !== e.target && behindAt(e.clientX, e.clientY, [doc]) !== img)) return;
    const mode = img.getAttribute("data-rdoc-wrap");
    if (mode !== "behind" && mode !== "front" && mode !== "square" && mode !== "tight" && mode !== "topbottom") return;
    e.preventDefault();
    drag = { startX: e.clientX, startY: e.clientY, baseX: Number(img.getAttribute("data-rdoc-x")) || 0, baseY: Number(img.getAttribute("data-rdoc-y")) || 0 };
    if (mode !== "behind" && mode !== "front") drag.flow = null;
    try { img.setPointerCapture(e.pointerId); } catch { /* no pointer */ }
  };
  const onMove = (e: PointerEvent): void => {
    if (!drag || !img) return;
    if (drag.flow !== undefined) {
      if (!drag.moved && Math.hypot(e.clientX - drag.startX, e.clientY - drag.startY) < 3) return;
      drag.moved = true;
      drag.flow ??= ghostOf(img);
      drag.flow.move(e.clientX - drag.startX, e.clientY - drag.startY);
      return;
    }
    const z = getZoom() || 1;
    const x = Math.round(drag.baseX + (e.clientX - drag.startX) / z);
    const y = Math.round(drag.baseY + (e.clientY - drag.startY) / z);
    img.setAttribute("data-rdoc-x", String(x));
    img.setAttribute("data-rdoc-y", String(y));
    placeImg(img, z);
    place();
  };
  const onUp = (e: PointerEvent): void => {
    if (!drag) return;
    const d = drag;
    drag = null;
    try { img?.releasePointerCapture(e.pointerId); } catch { /* not captured */ }
    d.flow?.remove();
    if (e.type === "pointercancel") return; // the browser took the gesture: nothing is dropped
    if (d.flow !== undefined) {
      if (!d.moved || !img) return;
      const r = img.getBoundingClientRect();
      const align = dropWrapped(img, r.left + e.clientX - d.startX, r.top + e.clientY - d.startY, r.width, [doc]);
      if (!align) return;
      img.setAttribute("data-rdoc-align", align);
      for (const at of ["data-rdoc-absx", "data-rdoc-absy", "data-rdoc-x", "data-rdoc-y"]) img.removeAttribute(at); // placed by its alignment now
      sync();
    }
    reposition();
    mark();
  };
  // Alt+F10 on a selected picture reaches the bar; arrows move along it; Escape goes back.
  const onKey = (e: KeyboardEvent): void => {
    if (e.key === "F10" && e.altKey && !e.ctrlKey && !e.metaKey && img && !bar.hidden) {
      e.preventDefault();
      bar.querySelector<HTMLButtonElement>("button:not([hidden])")?.focus();
    }
  };
  wrap.addEventListener("keydown", onKey);
  bar.addEventListener("keydown", (e) => {
    const items = Array.from(bar.querySelectorAll<HTMLButtonElement>("button:not([hidden])"));
    const i = items.indexOf(document.activeElement as HTMLButtonElement);
    if (e.key === "ArrowRight" || e.key === "ArrowLeft") {
      e.preventDefault();
      items[(i + (e.key === "ArrowRight" ? 1 : items.length - 1)) % items.length]?.focus();
    } else if (e.key === "Escape" && img) {
      e.preventDefault();
      e.stopPropagation();
      pops.close();
      img.closest<HTMLElement>('[contenteditable="true"], .docxedit-doc, .docxedit-hf-clone, .docxedit-note')?.focus({ preventScroll: true });
    }
  });
  doc.addEventListener("pointerdown", onDown);
  doc.addEventListener("pointermove", onMove);
  doc.addEventListener("pointerup", onUp);
  doc.addEventListener("pointercancel", onUp);
  scroll.addEventListener("scroll", place);
  // Floating pictures are drawn from their references once laid out, and stacked.
  requestAnimationFrame(() => {
    for (const el of Array.from(doc.querySelectorAll<HTMLElement>("img[data-rdoc-wrap]"))) placeImg(el, getZoom());
    stack([doc]);
  });

  const onSelect = (next: HTMLImageElement | null): void => {
    if (next !== img) pops.close();
    img = next;
    if (!img) {
      bar.hidden = true;
      return;
    }
    sync();
    place();
  };
  const teardown = (): void => {
    wrap.removeEventListener("keydown", onKey);
    doc.removeEventListener("pointerdown", onDown);
    doc.removeEventListener("pointermove", onMove);
    doc.removeEventListener("pointerup", onUp);
    doc.removeEventListener("pointercancel", onUp);
    scroll.removeEventListener("scroll", place);
    drag?.flow?.remove();
    drag = null;
    pops.teardown();
    bar.remove();
    overlay.remove();
  };
  return { onSelect, reposition: place, teardown };
}
