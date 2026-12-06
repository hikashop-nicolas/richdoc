// Image layout toolbar: a small bar shown above a selected image to set how it sits relative
// to the text (in line / wrap / break / behind / in front), its alignment, and its alt text.
// It only writes the format-agnostic data-rdoc-* attributes (the adapters map them to docx
// wp:anchor / odt draw:frame); CSS renders them. Behind/front images can be dragged to position.
import { t } from "../i18n";
import { makeDialogAccessible } from "./dialog-a11y";
import type { ImageWrap } from "../types";
import { applyCaption, captionAfter, captionText, topBlock } from "./caption";
import { behindAt, dropWrapped, ghostOf, placeImg, restack, setZ, stack, topZ } from "./stacking";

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
};
export const ALIGN_ICONS: Record<"left" | "center" | "right", string> = {
  left: '<svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><rect x="2" y="3" width="8" height="1.6" rx=".6"/><rect x="2" y="7" width="12" height="1.6" rx=".6"/><rect x="2" y="11" width="8" height="1.6" rx=".6"/></svg>',
  center: '<svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><rect x="4" y="3" width="8" height="1.6" rx=".6"/><rect x="2" y="7" width="12" height="1.6" rx=".6"/><rect x="4" y="11" width="8" height="1.6" rx=".6"/></svg>',
  right: '<svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><rect x="6" y="3" width="8" height="1.6" rx=".6"/><rect x="2" y="7" width="12" height="1.6" rx=".6"/><rect x="6" y="11" width="8" height="1.6" rx=".6"/></svg>',
};

export function setupImageLayout(deps: ImageLayoutDeps) {
  const { wrap, doc, scroll, mark, getZoom, reposition, replace, resetSize } = deps;
  let img: HTMLImageElement | null = null;

  const bar = document.createElement("div");
  bar.className = "docxedit-imgbar";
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
      img.style.cssText = ""; // drop the left/top/margin the floating layout set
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
  if (replace) bar.append(mkBtn(BAR_ICONS.replace, t("replacePicture"), () => { if (img) replace(img); }));
  if (resetSize) bar.append(mkBtn(BAR_ICONS.reset, t("resetPictureSize"), () => { if (img) { resetSize(img); reposition(); place(); } }));
  wrap.appendChild(bar);

  // Reflect the image's current wrap/align on the buttons; hide alignment for behind/front.
  const sync = (): void => {
    const w = img?.getAttribute("data-rdoc-wrap") ?? "inline";
    for (const [k, b] of Object.entries(wrapBtns)) b.classList.toggle("is-on", k === w);
    const aligned = w === "square" || w === "topbottom" || w === "tight";
    sepZ.hidden = frontBtn.hidden = backBtn.hidden = !(w === "behind" || w === "front");
    sep.hidden = !aligned;
    for (const b of Object.values(alignBtns)) b.hidden = !aligned;
    const a = img?.getAttribute("data-rdoc-align") ?? "left";
    for (const [k, b] of Object.entries(alignBtns)) b.classList.toggle("is-on", k === a);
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
    img = next;
    if (!img) {
      bar.hidden = true;
      return;
    }
    sync();
    place();
  };
  const teardown = (): void => {
    doc.removeEventListener("pointerdown", onDown);
    doc.removeEventListener("pointermove", onMove);
    doc.removeEventListener("pointerup", onUp);
    doc.removeEventListener("pointercancel", onUp);
    scroll.removeEventListener("scroll", place);
    drag?.flow?.remove();
    drag = null;
    bar.remove();
    overlay.remove();
  };
  return { onSelect, reposition: place, teardown };
}
