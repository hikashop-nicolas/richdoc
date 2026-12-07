// Shapes and text boxes: their text is edited in place (each text box body is its own editing
// host), a selected shape gets a small bar (layout, fill, outline, size, delete) and moves by
// dragging when it floats, and new text boxes / shapes are inserted at the caret. Edits are
// flagged on the shape (data-shape-dirty: "text", "look", "pos", "wrap", "z") so the adapter
// rewrites only what changed; untouched shapes save byte for byte.
import { t } from "../i18n";
import { paintShapeGeom } from "./shape-geom";
import { ALIGN_ICONS, BAR_ICONS, ORDER_ICONS, WRAP_ICONS } from "./image-layout";
import { colorChooser, setupPopovers } from "./popover";
import { behindAt as floatBehind, dropWrapped, ghostOf, markShapeDirty, originOf, restack as restackFloat, setZ, stack, topZ } from "./stacking";
import type { ShapeHooks, ShapeLook, ShapeModel, ShapeOption, ShapeWrap } from "../types";

export { markShapeDirty };

export type ShapeKind = "textbox" | "rect" | "roundRect" | "ellipse";

export interface ShapeEditDeps {
  wrap: HTMLElement;
  regions: HTMLElement[];
  mark: () => void;
  getActiveEl: () => HTMLElement;
  /** The view zoom, to turn a pointer's screen move into the document's px. */
  getZoom?: () => number;
  /** The adapter's drawn shapes: redrawn after a resize; ready-made ones to insert. */
  hooks?: ShapeHooks;
}

const TYPE_ICON = '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.3" aria-hidden="true"><circle cx="5" cy="5" r="3"/><rect x="8.5" y="8.5" width="5.5" height="5.5" rx=".5"/><path d="M11.25 1.5 14 6H8.5z"/></svg>';
const OPTIONS_ICON = '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true"><path d="M2 4h7M12 4h2M2 8h2M7 8h7M2 12h9M14 12h0"/><circle cx="10.5" cy="4" r="1.5"/><circle cx="5.5" cy="8" r="1.5"/><circle cx="12.5" cy="12" r="1.5"/></svg>';
const VALIGN_ICON = (y: number) => `<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" aria-hidden="true"><rect x="2" y="2" width="12" height="12" rx="1.5"/><path d="M5 ${y}h6M5 ${y + 2.2}h6"/></svg>`;
const TEXTBOX_ICON = '<svg width="28" height="20" viewBox="0 0 28 20" fill="none" stroke="currentColor" aria-hidden="true"><rect x="2.5" y="2.5" width="23" height="15" rx="1"/><path d="M7 7.5h14M7 10.5h14M7 13.5h9"/></svg>';
const BLOCK_SEL = "[class^='docx-tb-p'], [class^='docx-tb-h'], .docx-tb-li, .docx-tb-div";

/** A new shape's markup: the box (size, look) with an editable text body. */
export function newShapeEl(kind: ShapeKind): HTMLElement {
  const shape = document.createElement("span");
  shape.className = "docx-shape";
  shape.contentEditable = "false";
  shape.setAttribute("data-shape-new", kind);
  const box = document.createElement("span");
  box.className = "docx-shape-box";
  const isBox = kind === "textbox";
  Object.assign(box.style, {
    width: isBox ? "192px" : "144px",
    height: isBox ? "96px" : "96px",
    backgroundColor: isBox ? "#ffffff" : "#4472c4",
    border: isBox ? "1px solid #000000" : "1px solid #2f528f",
    color: isBox ? "" : "#ffffff",
    borderRadius: kind === "ellipse" ? "50%" : kind === "roundRect" ? "16.7%" : "",
  });
  const body = document.createElement("span");
  body.className = "docx-shape-body";
  body.contentEditable = "true";
  body.style.padding = "5px 10px";
  if (!isBox) body.style.justifyContent = "center";
  const p = document.createElement("span");
  p.className = "docx-tb-p";
  if (!isBox) p.style.textAlign = "center";
  p.appendChild(isBox ? document.createTextNode(t("shapeTextPlaceholder")) : document.createElement("br"));
  body.appendChild(p);
  box.appendChild(body);
  shape.appendChild(box);
  return shape;
}

export function setupShapeEdit(deps: ShapeEditDeps) {
  const { wrap, regions, mark, getActiveEl, getZoom, hooks } = deps;
  const inRegion = (n: Node | null) => !!n && regions.some((r) => r.contains(n));

  // Text edits inside a text box flag its shape.
  const onInput = (e: Event) => {
    const shape = (e.target as Element | null)?.closest?.(".docx-shape");
    if (shape) markShapeDirty(shape, "text");
  };
  // Enter splits the text box paragraph (a span) itself: a browser-made <div> inside the
  // surrounding paragraph would not survive being saved.
  const onKey = (e: KeyboardEvent) => {
    if (e.key !== "Enter" || e.isComposing) return;
    const sel = window.getSelection();
    const node = sel?.anchorNode;
    const body = (node?.nodeType === 1 ? (node as Element) : node?.parentElement)?.closest(".docx-shape-body");
    if (!sel || !sel.rangeCount || !body) return;
    if (body.tagName === "DIV") return; // a block text box holds real paragraphs: Enter as in the body
    e.preventDefault();
    const range = sel.getRangeAt(0);
    range.deleteContents();
    if (e.shiftKey) {
      const br = document.createElement("br");
      range.insertNode(br);
      range.setStartAfter(br);
    } else {
      let block = (range.startContainer.nodeType === 1 ? (range.startContainer as Element) : range.startContainer.parentElement)?.closest(BLOCK_SEL) as HTMLElement | null;
      if (!block || !body.contains(block)) {
        // Loose text: wrap it in a paragraph first.
        block = document.createElement("span");
        block.className = "docx-tb-p";
        while (body.firstChild) block.appendChild(body.firstChild);
        body.appendChild(block);
      }
      const tail = document.createRange();
      tail.setStart(range.startContainer, range.startOffset);
      tail.setEnd(block, block.childNodes.length);
      const next = block.cloneNode(false) as HTMLElement;
      next.appendChild(tail.extractContents());
      if (!next.textContent) next.replaceChildren(document.createElement("br"));
      if (!block.textContent && !block.querySelector("br")) block.appendChild(document.createElement("br"));
      block.after(next);
      range.setStart(next, 0);
    }
    range.collapse(true);
    sel.removeAllRanges();
    sel.addRange(range);
    const shape = body.closest(".docx-shape");
    if (shape) markShapeDirty(shape, "text");
    mark();
  };
  for (const r of regions) {
    r.addEventListener("input", onInput);
    r.addEventListener("keydown", onKey);
  }

  // --- the shape bar --------------------------------------------------------------------------
  // Icon buttons; the fill, outline, size and layout open a small panel of settings above it.
  let shape: HTMLElement | null = null;
  const bar = document.createElement("div");
  bar.className = "docxedit-imgbar docxedit-shapebar";
  bar.setAttribute("role", "toolbar");
  bar.setAttribute("aria-label", t("shapeBar"));
  bar.hidden = true;
  const btn = (icon: string, title: string, cls = ""): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = `docxedit-imgbar-btn ${cls}`.trim();
    b.innerHTML = icon;
    b.title = title;
    b.setAttribute("aria-label", title);
    b.addEventListener("mousedown", (e) => e.preventDefault()); // keep the caret in the shape's text
    return b;
  };
  const num = (label: string, min: string, step: string) => {
    const i = document.createElement("input");
    i.type = "number"; i.min = min; i.step = step;
    i.className = "docxedit-shapebar-num";
    i.title = label;
    i.setAttribute("aria-label", label);
    return i;
  };
  const row = (...kids: (HTMLElement | string)[]) => {
    const r = document.createElement("div");
    r.className = "rdoc-pop-row";
    for (const k of kids) {
      if (typeof k !== "string") { r.appendChild(k); continue; }
      const u = document.createElement("span");
      u.className = /^</.test(k) ? "rdoc-pop-icon" : "rdoc-pop-unit";
      if (/^</.test(k)) { u.innerHTML = k; u.setAttribute("aria-hidden", "true"); } else u.textContent = k;
      r.appendChild(u);
    }
    return r;
  };
  const colorBtn = (icon: string, title: string) => btn(`${icon}<span class="rdoc-colorbar"></span>`, title, "rdoc-color-btn");

  // A floating or wrapped shape moves by dragging it, or this handle; one in line with the text
  // moves with the text.
  const move = btn(BAR_ICONS.move, t("shapeMove"), "docxedit-shapebar-move");
  const layoutBtn = btn(WRAP_ICONS.inline, t("shapeLayout"), "docxedit-shapebar-layout");
  const fillBtn = colorBtn(BAR_ICONS.fill, t("shapeFill"));
  const lineBtn = colorBtn(BAR_ICONS.outline, t("shapeOutline"));
  const sizeBtn = btn(BAR_ICONS.size, t("shapeSize"));
  const typeBtn = btn(TYPE_ICON, t("shapeType"));
  const optsBtn = btn(OPTIONS_ICON, t("shapeOptions"));
  const del = btn(BAR_ICONS.trash, t("shapeDelete"));
  bar.append(move, layoutBtn, typeBtn, fillBtn, lineBtn, sizeBtn, optsBtn, del);
  wrap.append(bar);
  const pops = setupPopovers(wrap, bar);

  // Layout: how it sits in the text, its alignment and its stacking order.
  const WRAPS: [ShapeWrap, string][] = [["inline", "wrapInline"], ["square", "wrapSquare"], ["tight", "wrapTight"], ["topbottom", "wrapTopBottom"], ["behind", "wrapBehind"], ["front", "wrapFront"]];
  const wrapItems = new Map<ShapeWrap, HTMLButtonElement>();
  const wrapRow = row();
  for (const [w, key] of WRAPS) {
    const b = btn(WRAP_ICONS[w], t(key));
    b.addEventListener("click", () => setWrap(w));
    wrapItems.set(w, b);
    wrapRow.appendChild(b);
  }
  const alignRow = row();
  const alignBtns = new Map<"left" | "center" | "right", HTMLButtonElement>();
  for (const [a, key] of [["left", "alignLeft"], ["center", "alignCenter"], ["right", "alignRight"]] as const) {
    const b = btn(ALIGN_ICONS[a], t(key));
    b.addEventListener("click", () => setAlign(a));
    alignBtns.set(a, b);
    alignRow.appendChild(b);
  }
  const front = btn(ORDER_ICONS.front, t("shapeBringFront"));
  const back = btn(ORDER_ICONS.back, t("shapeSendBack"));
  front.addEventListener("click", () => restack(1));
  back.addEventListener("click", () => restack(-1));
  const orderRow = row(front, back);
  const layoutPanel = document.createElement("div");
  layoutPanel.className = "rdoc-pop-body";
  layoutPanel.append(wrapRow, alignRow, orderRow);
  pops.add(layoutBtn, t("shapeLayout"), layoutPanel, () => sync());

  // Fill: a colour, or none.
  const fillPick = colorChooser({ noneLabel: t("shapeNoFill"), otherLabel: t("shapeOtherColor"), onPick: (c) => { apply({ fill: c }); sync(); } });
  pops.add(fillBtn, t("shapeFill"), fillPick.el, () => sync());

  // Outline: a colour (or none) and a width in points.
  const lineW = num(t("shapeOutlineWidthPt"), "0", "0.25");
  lineW.max = "20";
  const linePick = colorChooser({
    noneLabel: t("shapeNoOutline"), otherLabel: t("shapeOtherColor"),
    onPick: (c) => {
      if (c && !(parseFloat(lineW.value) > 0)) lineW.value = "0.75";
      apply(c ? { line: c, lineW: (parseFloat(lineW.value) || 0.75) * PX_PT } : { line: null, lineW: 0 });
      sync();
    },
  });
  const linePanel = document.createElement("div");
  linePanel.className = "rdoc-pop-body";
  linePanel.append(linePick.el, row(BAR_ICONS.weight, lineW, "pt"));
  pops.add(lineBtn, t("shapeOutline"), linePanel, () => sync());

  // Size: width and height in centimetres, its proportions kept when locked.
  const wIn = num(t("shapeWidthCm"), "0.2", "0.1"), hIn = num(t("shapeHeightCm"), "0.2", "0.1");
  const lock = btn(BAR_ICONS.lock, t("shapeKeepRatio"));
  lock.setAttribute("aria-pressed", "false");
  lock.addEventListener("click", () => lock.setAttribute("aria-pressed", String(lock.getAttribute("aria-pressed") !== "true")));
  const sizePanel = document.createElement("div");
  sizePanel.className = "rdoc-pop-body";
  sizePanel.append(row(BAR_ICONS.width, wIn, "cm"), row(BAR_ICONS.height, hIn, "cm"), row(lock));
  pops.add(sizeBtn, t("shapeSize"), sizePanel, () => sync());

  // Shape options: rotation, dashes, transparency; its text's insets and anchor; where it sits.
  const rotIn = num(t("shapeRotation"), "-360", "1");
  rotIn.max = "360";
  const dashSel = document.createElement("select");
  dashSel.setAttribute("aria-label", t("shapeDash"));
  dashSel.title = t("shapeDash");
  for (const [v, key] of [["solid", "bsSolid"], ["dashed", "bsDashed"], ["dotted", "bsDotted"]] as const) dashSel.add(new Option(t(key), v));
  const alphaIn = document.createElement("input");
  alphaIn.type = "range"; alphaIn.min = "0"; alphaIn.max = "100"; alphaIn.step = "5";
  alphaIn.setAttribute("aria-label", t("shapeTransparency"));
  alphaIn.title = t("shapeTransparency");
  const insXIn = num(t("shapeInsetX"), "0", "0.05"), insYIn = num(t("shapeInsetY"), "0", "0.05");
  const vBtns = new Map<string, HTMLButtonElement>();
  const vRow = row();
  for (const [v, key, y] of [["", "tableVTop", 4.5], ["center", "tableVMiddle", 6.9], ["flex-end", "tableVBottom", 9.3]] as const) {
    const b = btn(VALIGN_ICON(y), t(key));
    b.addEventListener("click", () => extra((box) => { const body = box.querySelector<HTMLElement>(":scope > .docx-shape-body"); if (body) body.style.justifyContent = v; }));
    vBtns.set(v, b);
    vRow.appendChild(b);
  }
  const xIn = num(t("shapePosX"), "-100", "0.1"), yIn = num(t("shapePosY"), "-100", "0.1");
  const label = (text: string, ...kids: HTMLElement[]) => {
    const r = document.createElement("label");
    r.className = "rdoc-pop-row";
    const sp = document.createElement("span");
    sp.className = "rdoc-pop-label";
    sp.textContent = text;
    r.append(sp, ...kids);
    return r;
  };
  const unit = (u: string) => { const e = document.createElement("span"); e.className = "rdoc-pop-unit"; e.textContent = u; return e; };
  const textRows = [label(t("shapeInsetX"), insXIn, unit("cm")), label(t("shapeInsetY"), insYIn, unit("cm")), vRow];
  const posRows = [label(t("shapePosX"), xIn, unit("cm")), label(t("shapePosY"), yIn, unit("cm"))];
  const rotRow = label(t("shapeRotation"), rotIn, unit("°")), dashRow = label(t("shapeDash"), dashSel), alphaRow = label(t("shapeTransparency"), alphaIn);
  const optsPanel = document.createElement("div");
  optsPanel.className = "rdoc-pop-body rdoc-shape-opts";
  optsPanel.append(rotRow, dashRow, alphaRow, ...textRows, ...posRows);
  const ALL_OPTS: ShapeOption[] = ["rot", "dash", "alpha", "text", "pos"];
  /** A shape drawn by the adapter's model, with options of its own. */
  const optModel = (s: HTMLElement | null) => (s && hooks?.model?.options && s.matches(hooks.model.selector) ? hooks.model.options : null);
  /** The options a shape takes. */
  const optsWhich = (s: HTMLElement): ShapeOption[] => optModel(s)?.which(s) ?? hooks?.optionsFor?.(s) ?? ALL_OPTS;
  /** Change a model shape's options, then redraw and place it. */
  const modelOpts = (patch: Parameters<NonNullable<ReturnType<typeof optModel>>["set"]>[1]) => {
    const mo = optModel(shape);
    if (!shape || !mo) return false;
    mo.set(shape, patch);
    markShapeDirty(shape, "look");
    layout();
    mark();
    place();
    syncOpts();
    return true;
  };
  /** Change the selected box shape's CSS and flag its look as edited. */
  const extra = (fn: (box: HTMLElement) => void) => {
    const b = shape ? boxOf(shape) : null;
    if (!shape || !b || optModel(shape)) return;
    fn(b);
    paintShapeGeom(b);
    markShapeDirty(shape, "look");
    layout();
    mark();
    place();
    syncOpts();
  };
  rotIn.addEventListener("change", () => {
    const d = ((parseFloat(rotIn.value) || 0) % 360 + 360) % 360;
    if (!modelOpts({ rot: d })) extra((b) => { b.style.transform = d ? `rotate(${d}deg)` : ""; if (d) b.style.setProperty("--rdoc-rot", `${d}deg`); else b.style.removeProperty("--rdoc-rot"); });
  });
  dashSel.addEventListener("change", () => {
    if (!modelOpts({ dash: dashSel.value as "solid" | "dashed" | "dotted" })) extra((b) => { if (b.style.borderTopStyle && b.style.borderTopStyle !== "none") b.style.borderStyle = dashSel.value; });
  });
  alphaIn.addEventListener("input", () => modelOpts({ alpha: 1 - (Number(alphaIn.value) || 0) / 100 }) || extra((b) => {
    const bg = b.style.backgroundColor;
    if (bg && bg !== "transparent") b.style.backgroundColor = withAlpha(rgbHex(bg), 1 - (Number(alphaIn.value) || 0) / 100);
  }));
  // Only the sides typed change, so the other pair keeps the file's exact value.
  const insets = (inp: HTMLInputElement, a: "paddingLeft" | "paddingTop", z: "paddingRight" | "paddingBottom") => extra((b) => {
    const body = b.querySelector<HTMLElement>(":scope > .docx-shape-body");
    if (!body) return;
    const v = `${Math.round(Math.max(0, parseFloat(inp.value) || 0) * PX_CM * 100) / 100}px`;
    body.style[a] = v;
    body.style[z] = v;
  });
  insXIn.addEventListener("change", () => insets(insXIn, "paddingLeft", "paddingRight"));
  insYIn.addEventListener("change", () => insets(insYIn, "paddingTop", "paddingBottom"));
  const posTyped = () => {
    if (!shape || !floating(shape)) return;
    const x = parseFloat(xIn.value), y = parseFloat(yIn.value);
    if (optModel(shape)) { modelOpts({ ...(Number.isFinite(x) ? { x: x * PX_CM } : {}), ...(Number.isFinite(y) ? { y: y * PX_CM } : {}) }); return; }
    if (Number.isFinite(x)) { shape.setAttribute("data-shape-x", String(Math.round(x * PX_CM))); shape.removeAttribute("data-shape-alignh"); }
    if (Number.isFinite(y)) shape.setAttribute("data-shape-y", String(Math.round(y * PX_CM)));
    markShapeDirty(shape, "pos");
    layout();
    mark();
    place();
  };
  xIn.addEventListener("change", posTyped);
  yIn.addEventListener("change", posTyped);
  /** Whether the options panel applies: a box shape (not a group) of a format that saves them. */
  const optsFor = (s: HTMLElement | null) => {
    if (s && optModel(s)) return optsWhich(s).length > 0;
    const b = s && s.matches(".docx-shape") ? boxOf(s) : null;
    return !!hooks?.options && !!b && !isGroup(b) && !s!.hasAttribute("data-shape-plain") && optsWhich(s!).length > 0;
  };
  const syncOpts = () => {
    if (!shape) return;
    const which = new Set(optsWhich(shape));
    rotRow.hidden = !which.has("rot");
    dashRow.hidden = !which.has("dash");
    alphaRow.hidden = !which.has("alpha");
    const mo = optModel(shape);
    if (mo) {
      const o = mo.get(shape);
      rotIn.value = String(Math.round(o.rot));
      dashSel.value = o.dash;
      dashSel.disabled = !o.lined;
      alphaIn.value = String(Math.round((1 - o.alpha) * 100));
      alphaIn.disabled = !o.filled;
      for (const r of textRows) r.hidden = true;
      const fl = floating(shape) && which.has("pos") && o.x !== undefined;
      for (const r of posRows) r.hidden = !fl;
      if (fl) { xIn.value = String(Math.round((o.x! / PX_CM) * 100) / 100); yIn.value = String(Math.round(((o.y ?? 0) / PX_CM) * 100) / 100); }
      return;
    }
    const b = boxOf(shape);
    if (!b) return;
    rotIn.value = String(Math.round(Number(/rotate\(\s*(-?[\d.]+)deg/.exec(b.style.transform)?.[1]) || 0));
    const lined = !!b.style.borderTopStyle && b.style.borderTopStyle !== "none";
    dashSel.value = /^(dashed|dotted)$/.test(b.style.borderTopStyle) ? b.style.borderTopStyle : "solid";
    dashSel.disabled = !lined;
    const filled = !!b.style.backgroundColor && b.style.backgroundColor !== "transparent";
    alphaIn.value = String(Math.round((1 - alphaOf(b)) * 100));
    alphaIn.disabled = !filled;
    const body = which.has("text") ? b.querySelector<HTMLElement>(":scope > .docx-shape-body") : null;
    for (const r of textRows) r.hidden = !body;
    if (body) {
      insXIn.value = String(Math.round(((parseFloat(body.style.paddingLeft) || 0) / PX_CM) * 100) / 100);
      insYIn.value = String(Math.round(((parseFloat(body.style.paddingTop) || 0) / PX_CM) * 100) / 100);
      const jc = body.style.justifyContent === "center" || body.style.justifyContent === "flex-end" ? body.style.justifyContent : "";
      for (const [v, vb] of vBtns) vb.setAttribute("aria-pressed", String(v === jc));
    }
    const fl = floating(shape) && which.has("pos");
    for (const r of posRows) r.hidden = !fl;
    if (fl) {
      const x = parseFloat(shape.getAttribute("data-shape-x") ?? "");
      xIn.value = Number.isFinite(x) ? String(Math.round((x / PX_CM) * 100) / 100) : "";
      yIn.value = String(Math.round(((parseFloat(shape.getAttribute("data-shape-y") ?? "") || 0) / PX_CM) * 100) / 100);
    }
  };
  pops.add(optsBtn, t("shapeOptions"), optsPanel, () => syncOpts());

  // Type: the gallery's shapes, built on first open; a pick redraws the shape as that one.
  const typePanel = document.createElement("div");
  typePanel.className = "rdoc-pop-body rdoc-shape-types";
  const buildTypes = () => {
    if (typePanel.childElementCount || !hooks?.gallery) return;
    // A text box first, when the format has them: a shape turns into one and back.
    const groups = hooks.textBox ? [{ group: t("shapeTextBox"), items: [{ id: "textbox", label: t("shapeTextBox"), icon: TEXTBOX_ICON }] }, ...hooks.gallery()] : hooks.gallery();
    for (const g of groups) {
      const head = document.createElement("div");
      head.className = "docxedit-shape-gallery-head";
      head.textContent = g.group;
      const grid = document.createElement("div");
      grid.className = "docxedit-shape-gallery-grid";
      for (const it of g.items) {
        const b = btn(it.icon, it.label, "docxedit-shape-gallery-item");
        b.addEventListener("click", () => retype(it.id));
        grid.appendChild(b);
      }
      typePanel.append(head, grid);
    }
  };
  pops.add(typeBtn, t("shapeType"), typePanel, () => buildTypes());
  const retype = (id: string) => {
    if (!shape || !hooks?.retype) return;
    hooks.retype(shape, id);
    markShapeDirty(shape, "look");
    pops.close();
    layout();
    mark();
    sync();
    place();
  };

  const PX_CM = 96 / 2.54, PX_PT = 4 / 3;
  const rgbHex = (c: string): string => {
    const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c);
    return m ? `#${[m[1], m[2], m[3]].map((v) => Number(v).toString(16).padStart(2, "0")).join("")}` : /^#[0-9a-f]{6}$/i.test(c) ? c : "#000000";
  };
  const wrapOf = (s: HTMLElement): ShapeWrap => (s.getAttribute("data-shape-wrap") as ShapeWrap | null) ?? "inline";
  const floating = (s: HTMLElement | null) => !!s && /^(behind|front)$/.test(s.getAttribute("data-shape-wrap") ?? "");
  const zoom = () => getZoom?.() || 1;

  // A docx shape keeps its look as its box's CSS (what the writer reads) and its place as
  // data-shape-x / -y: the offset from its reference (the page or its margins across, the page,
  // its margins or its paragraph down), drawn as left / top from wherever it is positioned.
  const boxOf = (s: HTMLElement) => s.querySelector<HTMLElement>(":scope > .docx-shape-box");
  const origin = (s: HTMLElement) => originOf(s, zoom());
  /** Place a floating shape from its offsets. A docx axis aligned rather than offset (no
   *  data-shape-x) is placed by its alignment across its reference. */
  const placeCss = (s: HTMLElement) => {
    if (!floating(s)) return;
    const o = origin(s);
    if (!s.matches(".docx-shape")) {
      // An odt drawing: its box sits at its offsets (data-shape-bx / -by) from its references.
      const box = s.querySelector<HTMLElement>(":scope > .odt-shape-box");
      const bx = parseFloat(s.getAttribute("data-shape-bx") ?? ""), by = parseFloat(s.getAttribute("data-shape-by") ?? "");
      if (box && Number.isFinite(bx) && Number.isFinite(by)) setShapePos(box, Math.round((bx + o.x) * 100) / 100, Math.round((by + o.y) * 100) / 100);
      return;
    }
    let x = parseFloat(s.getAttribute("data-shape-x") ?? "");
    if (!Number.isFinite(x)) {
      const docEl = s.closest<HTMLElement>(".docxedit-doc");
      const ds = docEl ? getComputedStyle(docEl) : null;
      const page = s.getAttribute("data-shape-relh") === "page";
      const fw = docEl ? (page ? docEl.clientWidth : docEl.clientWidth - (parseFloat(ds!.paddingLeft) || 0) - (parseFloat(ds!.paddingRight) || 0)) : 0;
      const w = boxOf(s)?.offsetWidth ?? 0;
      const a = s.getAttribute("data-shape-alignh");
      x = a === "center" ? (fw - w) / 2 : a === "right" ? fw - w : 0;
    }
    const y = parseFloat(s.getAttribute("data-shape-y") ?? "") || 0;
    setShapePos(s, Math.round(x + o.x), Math.round(y + o.y));
  };
  // A group's members are boxes of their own; its look is theirs, edited all at once.
  const members = (b: HTMLElement) => Array.from(b.querySelectorAll<HTMLElement>(".docx-shape-box")).filter((m) => !m.querySelector(":scope > .docx-shape-box, :scope > img"));
  // A group, or a drawing the bar cannot paint (.rdoc-shape-art): it moves and sizes only.
  const isGroup = (b: HTMLElement) => !!b.querySelector(":scope > .docx-shape-box, :scope > img, :scope > .rdoc-shape-art");
  const alphaOf = (b: HTMLElement) => { const m = /rgba\([^)]*,\s*([\d.]+)\s*\)/.exec(b.style.backgroundColor); return m ? Number(m[1]) : 1; };
  const withAlpha = (hex: string, a: number) => {
    if (a >= 1) return hex;
    const h = rgbHex(hex).slice(1);
    return `rgba(${[0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16)).join(", ")}, ${Math.round(a * 100) / 100})`;
  };
  const lookOf = (b: HTMLElement) => {
    const bg = b.style.backgroundColor;
    const bw = parseFloat(b.style.borderTopWidth || "0");
    const lined = !!b.style.borderTopStyle && b.style.borderTopStyle !== "none" && bw > 0;
    return {
      fill: !bg || bg === "transparent" ? null : rgbHex(bg),
      line: lined ? rgbHex(b.style.borderTopColor || getComputedStyle(b).borderTopColor) : null,
      lineW: lined ? bw : 0,
    };
  };
  const paint = (b: HTMLElement, patch: Partial<ShapeLook>) => {
    // A new colour keeps the fill's transparency and the outline's dashes.
    if ("fill" in patch) b.style.backgroundColor = patch.fill ? withAlpha(patch.fill, alphaOf(b)) : "";
    if ("lineW" in patch || "line" in patch) {
      const w = patch.lineW ?? 0;
      const dash = /^(dashed|dotted)$/.test(b.style.borderTopStyle) ? b.style.borderTopStyle : "solid";
      b.style.border = w ? `${Math.round(w * 100) / 100}px ${dash} ${patch.line ?? "#000000"}` : "none";
    }
    paintShapeGeom(b);
  };
  const cssModel: ShapeModel = {
    selector: ".docx-shape",
    get(s) {
      const b = boxOf(s);
      if (!b) return undefined;
      if (isGroup(b)) {
        const ms = members(b);
        const first = ms.find((m) => lookOf(m).fill) ?? ms[0];
        return { ...(first ? lookOf(first) : { fill: null, line: null, lineW: 0 }), w: b.offsetWidth, h: b.offsetHeight, group: true, groupLook: ms.length > 0 };
      }
      // A box with no look of its own (data-shape-plain, e.g. a .doc frame): it moves, sizes and wraps.
      if (s.hasAttribute("data-shape-plain")) return { fill: null, line: null, lineW: 0, w: b.offsetWidth, h: b.offsetHeight, group: true, groupLook: false };
      return { ...lookOf(b), w: b.offsetWidth, h: b.offsetHeight };
    },
    set(s, patch) {
      const b = boxOf(s);
      if (!b) return;
      if (isGroup(b)) {
        for (const m of members(b)) paint(m, patch);
        if (patch.w || patch.h) {
          // Its members stretch with it (their places and sizes), and are drawn again.
          const sx = patch.w ? patch.w / (parseFloat(b.style.width) || b.offsetWidth || patch.w) : 1;
          const sy = patch.h ? patch.h / (parseFloat(b.style.height) || b.offsetHeight || patch.h) : 1;
          for (const m of Array.from(b.querySelectorAll<HTMLElement>(".docx-shape-box, img"))) {
            if (m.style.position !== "absolute") continue;
            for (const [k, f] of [["left", sx], ["top", sy], ["width", sx], ["height", sy]] as const) {
              const v = parseFloat(m.style[k]);
              if (Number.isFinite(v)) m.style[k] = `${Math.round(v * f * 100) / 100}px`;
            }
          }
          if (patch.w) b.style.width = `${Math.round(patch.w)}px`;
          if (patch.h) b.style.height = `${Math.round(patch.h)}px`;
          hooks?.redraw?.(s);
        }
        return;
      }
      paint(b, patch);
      if (patch.w) b.style.width = `${Math.round(patch.w)}px`;
      if (patch.h) b.style.height = `${Math.round(patch.h)}px`;
      if (patch.w || patch.h) { hooks?.redraw?.(s); paintShapeGeom(b); } // the outline is worked out again for the new size
    },
    posEl: (s) => s,
    moved(s) {
      const o = origin(s), p = shapePos(s);
      s.setAttribute("data-shape-x", String(Math.round(p.left - o.x)));
      s.setAttribute("data-shape-y", String(Math.round(p.top - o.y)));
      s.removeAttribute("data-shape-alignh");
    },
    setWrap(s, w, align) {
      s.style.left = s.style.top = s.style.zIndex = "";
      if (w === "inline") {
        for (const a of ["wrap", "align", "alignh", "relh", "relv", "x", "y"]) s.removeAttribute(`data-shape-${a}`);
        return;
      }
      s.setAttribute("data-shape-wrap", w);
      s.setAttribute("data-shape-align", align);
      if (w === "behind" || w === "front") {
        // Placed from its column and paragraph, as Word places a shape it floats.
        if (!s.hasAttribute("data-shape-relv")) { s.setAttribute("data-shape-relh", "margin"); s.setAttribute("data-shape-relv", "para"); }
        if (!s.hasAttribute("data-shape-x") && !s.hasAttribute("data-shape-alignh")) s.setAttribute("data-shape-x", "0");
        if (!s.hasAttribute("data-shape-y")) s.setAttribute("data-shape-y", "0");
        placeCss(s);
      } else {
        for (const a of ["alignh", "relh", "relv", "x", "y"]) s.removeAttribute(`data-shape-${a}`);
      }
    },
    wraps: (s) => hooks?.wraps?.(s) ?? WRAPS.map(([w]) => w),
  };
  const SEL = hooks?.model ? `.docx-shape, ${hooks.model.selector}` : ".docx-shape";
  const modelOf = (s: HTMLElement): ShapeModel => (hooks?.model && s.matches(hooks.model.selector) ? hooks.model : cssModel);
  const allShapes = () => regions.flatMap((r) => Array.from(r.querySelectorAll<HTMLElement>(SEL))).filter((s) => !s.parentElement?.closest(SEL));

  /** Lay the floating shapes out from their offsets, and stack every float (shapes and
   *  pictures) in its order. */
  const layout = () => {
    for (const s of allShapes()) placeCss(s);
    stack(regions);
  };
  requestAnimationFrame(layout);

  // Adjust handles (an arrow's head, a star's points ...): yellow diamonds on the selected shape,
  // dragged to reshape it.
  const handleEls: HTMLElement[] = [];
  let hdrag: { i: number; id: number; moved: boolean } | null = null;
  const handleAt = (i: number): HTMLElement => {
    let h = handleEls[i];
    if (h) return h;
    h = document.createElement("div");
    h.className = "rdoc-shape-handle";
    h.title = t("shapeAdjust");
    // Keyboard: focus a handle, then the arrow keys move it (Shift: ten times as far).
    h.tabIndex = 0;
    h.setAttribute("role", "button");
    h.setAttribute("aria-label", t("shapeAdjust"));
    h.addEventListener("keydown", (e) => {
      if (!shape || !/^Arrow(Left|Right|Up|Down)$/.test(e.key)) return;
      e.preventDefault();
      e.stopPropagation();
      const p = hooks?.handles?.(shape)?.points[i];
      if (!p) return;
      const k = e.shiftKey ? 10 : 1;
      hooks!.moveHandle!(shape, i, p.x + (e.key === "ArrowLeft" ? -k : e.key === "ArrowRight" ? k : 0), p.y + (e.key === "ArrowUp" ? -k : e.key === "ArrowDown" ? k : 0));
      markShapeDirty(shape, "adj");
      layout();
      mark();
      place();
    });
    h.addEventListener("pointerdown", (e) => {
      if (!shape || e.button !== 0) return;
      e.preventDefault();
      e.stopPropagation();
      hdrag = { i, id: e.pointerId, moved: false };
      try { h!.setPointerCapture(e.pointerId); } catch { /* no pointer */ }
    });
    h.addEventListener("pointermove", (e) => {
      if (!shape || !hdrag || hdrag.id !== e.pointerId) return;
      const hs = hooks?.handles?.(shape);
      if (!hs) return;
      const fr = hs.frame.getBoundingClientRect(), z = zoom();
      hooks!.moveHandle!(shape, hdrag.i, (e.clientX - fr.left) / z, (e.clientY - fr.top) / z);
      hdrag.moved = true;
      layout(); // a redrawn shape is placed and stacked again
      place();
    });
    const end = (e: PointerEvent) => {
      if (!hdrag || hdrag.id !== e.pointerId) return;
      const moved = hdrag.moved;
      hdrag = null;
      try { h!.releasePointerCapture(e.pointerId); } catch { /* not captured */ }
      if (moved && shape) { markShapeDirty(shape, "adj"); mark(); }
    };
    h.addEventListener("pointerup", end);
    h.addEventListener("pointercancel", end);
    wrap.appendChild(h);
    handleEls[i] = h;
    return h;
  };
  const showHandles = () => {
    const hs = shape && hooks?.moveHandle ? hooks.handles?.(shape) : undefined;
    const pts = hs?.points ?? [];
    const wr = wrap.getBoundingClientRect(), z = zoom();
    const fr = hs?.frame.getBoundingClientRect();
    pts.forEach((p, i) => {
      const h = handleAt(i);
      h.hidden = false;
      h.style.left = `${fr!.left - wr.left + p.x * z}px`;
      h.style.top = `${fr!.top - wr.top + p.y * z}px`;
    });
    for (let i = pts.length; i < handleEls.length; i++) handleEls[i]!.hidden = true;
    showResize();
  };

  // Resize handles: the selected shape's corners and sides, dragged (or focused and moved with
  // the arrow keys) to size it. A shape in the text flow grows right and down only. On a turned
  // shape they sit on its turned outline and pull along its own axes.
  const DIRS = ["nw", "n", "ne", "e", "se", "s", "sw", "w"] as const;
  type Dir = (typeof DIRS)[number];
  let rdrag: { dir: Dir; id: number; x0: number; y0: number; w0: number; h0: number; pos?: { left: number; top: number }; moved: boolean } | null = null;
  const turnOf = (s: HTMLElement) => (Number(/rotate\(\s*(-?[\d.]+)deg/.exec(boxOf(s)?.style.transform ?? "")?.[1]) || 0) * Math.PI / 180;
  const turnPt = (x: number, y: number, a: number) => ({ x: x * Math.cos(a) - y * Math.sin(a), y: x * Math.sin(a) + y * Math.cos(a) });
  // Its size: as laid out, else as styled (before layout).
  const sizeOf = (s: HTMLElement) => {
    const lk = modelOf(s).get(s), b = boxOf(s);
    return lk ? { w: lk.w || parseFloat(b?.style.width ?? "") || 0, h: lk.h || parseFloat(b?.style.height ?? "") || 0, fixed: !!lk.fixedSize } : undefined;
  };
  const dirsFor = (s: HTMLElement): Dir[] => {
    const sz = sizeOf(s);
    if (!sz || sz.fixed) return [];
    const all: Dir[] = floating(s) ? [...DIRS] : ["e", "se", "s"];
    return sz.h < 1 ? all.filter((d) => d === "e" || d === "w") : all; // a flat line: its ends only
  };
  /** Size the shape from a pull of (dx, dy) on a handle, from its size (and place) at the start.
   *  The pull is in page axes, or the shape's own when `own` (the arrow keys). */
  const resizeBy = (s: HTMLElement, dir: Dir, dx: number, dy: number, w0: number, h0: number, pos: { left: number; top: number } | undefined, ratio: boolean, own = false) => {
    const a = turnOf(s);
    if (a && !own) ({ x: dx, y: dy } = turnPt(dx, dy, -a));
    const sx = dir.includes("e") ? 1 : dir.includes("w") ? -1 : 0, sy = dir.includes("s") ? 1 : dir.includes("n") ? -1 : 0;
    let w = sx ? Math.max(8, w0 + sx * dx) : w0, h = sy ? Math.max(h0 < 1 ? 0 : 8, h0 + sy * dy) : h0;
    if (ratio && sx && sy && w0 > 0 && h0 > 0) { const k = Math.max(w / w0, h / h0); w = w0 * k; h = h0 * k; }
    const m = modelOf(s);
    m.set(s, { ...(sx ? { w } : {}), ...(sy && h ? { h } : {}) });
    const el = m.posEl(s);
    if (pos && el && (sx < 0 || sy < 0 || a)) {
      // The opposite side stays put: the centre moves half the growth along the shape's axes.
      const dw = w - w0, dh = h - h0, c = turnPt((sx * dw) / 2, (sy * dh) / 2, a);
      setShapePos(el, Math.round(pos.left + c.x - dw / 2), Math.round(pos.top + c.y - dh / 2));
      m.moved(s);
    }
    layout();
    place();
  };
  const resized = (s: HTMLElement, dir: Dir) => {
    markShapeDirty(s, "look");
    if (floating(s) && (dir.includes("n") || dir.includes("w") || turnOf(s))) markShapeDirty(s, "pos");
    mark();
    sync();
  };
  const resizeEls = new Map<Dir, HTMLElement>();
  const startOf = (s: HTMLElement) => {
    const sz = sizeOf(s) ?? { w: 0, h: 0 };
    const el = floating(s) ? modelOf(s).posEl(s) : null;
    return { w0: sz.w, h0: sz.h, pos: el ? shapePos(el) : undefined };
  };
  for (const dir of DIRS) {
    const h = document.createElement("div");
    h.className = `rdoc-shape-resize rdoc-shape-resize-${dir}`;
    h.hidden = true;
    h.tabIndex = 0;
    h.setAttribute("role", "button");
    h.title = t("shapeResize");
    h.setAttribute("aria-label", t("shapeResize"));
    h.addEventListener("keydown", (e) => {
      if (!shape || !/^Arrow(Left|Right|Up|Down)$/.test(e.key)) return;
      e.preventDefault();
      e.stopPropagation();
      const k = e.shiftKey ? 10 : 1;
      const { w0, h0, pos } = startOf(shape);
      resizeBy(shape, dir, e.key === "ArrowLeft" ? -k : e.key === "ArrowRight" ? k : 0, e.key === "ArrowUp" ? -k : e.key === "ArrowDown" ? k : 0, w0, h0, pos, false, true);
      resized(shape, dir);
    });
    h.addEventListener("pointerdown", (e) => {
      if (!shape || e.button !== 0) return;
      e.preventDefault();
      e.stopPropagation();
      rdrag = { dir, id: e.pointerId, x0: e.clientX, y0: e.clientY, ...startOf(shape), moved: false };
      try { h.setPointerCapture(e.pointerId); } catch { /* no pointer */ }
    });
    h.addEventListener("pointermove", (e) => {
      if (!shape || !rdrag || rdrag.id !== e.pointerId) return;
      const z = zoom();
      rdrag.moved = true;
      // Shift, or the size panel's lock, keeps the proportions on a corner.
      resizeBy(shape, rdrag.dir, (e.clientX - rdrag.x0) / z, (e.clientY - rdrag.y0) / z, rdrag.w0, rdrag.h0, rdrag.pos, e.shiftKey || lock.getAttribute("aria-pressed") === "true");
    });
    const end = (e: PointerEvent) => {
      if (!rdrag || rdrag.id !== e.pointerId) return;
      const d = rdrag;
      rdrag = null;
      try { h.releasePointerCapture(e.pointerId); } catch { /* not captured */ }
      if (d.moved && shape) resized(shape, d.dir);
    };
    h.addEventListener("pointerup", end);
    h.addEventListener("pointercancel", end);
    wrap.appendChild(h);
    resizeEls.set(dir, h);
  }
  function showResize() {
    const dirs = new Set(shape ? dirsFor(shape) : []);
    const box = shape ? (shape.querySelector<HTMLElement>(":scope > .odt-shape-box, :scope > .docx-shape-box") ?? shape) : null;
    const r = box?.getBoundingClientRect(), wr = wrap.getBoundingClientRect();
    // The layout size times the zoom; a turned box's bounds are wider than the box itself.
    const sz = (shape && sizeOf(shape)) || { w: 0, h: 0 }, a = shape ? turnOf(shape) : 0, z = zoom();
    if (r && !a && sz.w * z === 0) { sz.w = r.width / z; sz.h = r.height / z; }
    for (const [dir, h] of resizeEls) {
      h.hidden = !dirs.has(dir) || !r;
      if (h.hidden || !r) continue;
      // From the centre, along the shape's own (turned) axes.
      const sx = dir.includes("e") ? 1 : dir.includes("w") ? -1 : 0, sy = dir.includes("s") ? 1 : dir.includes("n") ? -1 : 0;
      const p = turnPt((sx * sz.w * z) / 2, (sy * sz.h * z) / 2, a);
      const x = (r.left + r.right) / 2 + p.x, y = (r.top + r.bottom) / 2 + p.y;
      h.style.left = `${x - wr.left}px`;
      h.style.top = `${y - wr.top}px`;
    }
  }

  const place = () => {
    showHandles();
    if (!shape) return;
    const r = (shape.querySelector(":scope > .odt-shape-box, :scope > .docx-shape-box") ?? shape).getBoundingClientRect(), wr = wrap.getBoundingClientRect();
    bar.style.left = `${Math.max(4, Math.min(r.left - wr.left, wr.width - bar.offsetWidth - 4))}px`;
    // Above the shape, or below it when there is no room above.
    const above = r.top - wr.top - bar.offsetHeight - 6;
    bar.style.top = `${above >= 4 ? above : Math.min(r.bottom - wr.top + 6, wr.height - bar.offsetHeight - 4)}px`;
    pops.place();
  };
  const sync = () => {
    if (!shape) return;
    const m = modelOf(shape);
    const lk = m.get(shape);
    if (!lk) return;
    fillPick.set(lk.fill);
    linePick.set(lk.line && lk.lineW ? lk.line : null);
    (fillBtn.lastElementChild as HTMLElement).style.background = lk.fill ?? "";
    (lineBtn.lastElementChild as HTMLElement).style.background = lk.line && lk.lineW ? lk.line : "";
    fillBtn.classList.toggle("is-none", !lk.fill);
    lineBtn.classList.toggle("is-none", !(lk.line && lk.lineW));
    lineW.value = !lk.line || !lk.lineW ? "0" : String(Math.round((lk.lineW / PX_PT) * 100) / 100);
    if (document.activeElement !== wIn) wIn.value = (lk.w / PX_CM).toFixed(1);
    if (document.activeElement !== hIn) hIn.value = (lk.h / PX_CM).toFixed(1);
    move.hidden = !floating(shape) && !wrapped(shape);
    fillBtn.disabled = lineBtn.disabled = !!lk.group && !lk.groupLook;
    sizeBtn.disabled = !!lk.fixedSize;
    const tb = boxOf(shape);
    optsBtn.hidden = !optsFor(shape);
    typeBtn.hidden = !hooks?.retype || !hooks.gallery || !tb || isGroup(tb) || shape.hasAttribute("data-shape-plain") || !(shape.hasAttribute("data-shape-prst") || hooks.retypable?.(shape) || (hooks.textBox && tb.querySelector(":scope > .docx-shape-body")));
    const w = wrapOf(shape), can = new Set(m.wraps(shape));
    layoutBtn.innerHTML = WRAP_ICONS[w];
    for (const [k, b] of wrapItems) {
      b.hidden = !can.has(k);
      b.setAttribute("aria-pressed", String(k === w));
      b.classList.toggle("is-on", k === w);
    }
    alignRow.hidden = !(w === "square" || w === "tight" || w === "topbottom");
    const a = shape.getAttribute("data-shape-align") ?? "left";
    for (const [k, b] of alignBtns) { b.classList.toggle("is-on", k === a); b.setAttribute("aria-pressed", String(k === a)); }
    orderRow.hidden = !floating(shape);
  };
  const closeMenu = () => pops.close();
  const select = (s: HTMLElement | null) => {
    if (s === shape) return place();
    shape?.classList.remove("docx-shape-selected");
    shape = s;
    bar.hidden = !s;
    closeMenu();
    if (!s) return showHandles();
    s.classList.add("docx-shape-selected");
    sync();
    requestAnimationFrame(place); // after the bar has a width to clamp
  };
  const apply = (patch: Partial<ShapeLook>) => {
    if (!shape) return;
    modelOf(shape).set(shape, patch);
    markShapeDirty(shape, "look");
    layout(); // a redrawn shape is placed and stacked again
    mark();
    place();
  };
  lineW.addEventListener("change", () => {
    const w = Math.max(0, parseFloat(lineW.value) || 0) * PX_PT;
    const cur = shape ? modelOf(shape).get(shape) : undefined;
    apply({ line: w ? cur?.line || "#000000" : null, lineW: w });
    sync();
  });
  const setSize = (changed: "w" | "h") => {
    if (!shape) return;
    const cur = modelOf(shape).get(shape);
    let w = parseFloat(wIn.value), h = parseFloat(hIn.value);
    // Locked: the other side follows, in the shape's present proportions.
    if (lock.getAttribute("aria-pressed") === "true" && cur && cur.w > 0 && cur.h > 0) {
      if (changed === "w" && w > 0) { h = (w * cur.h) / cur.w; hIn.value = h.toFixed(1); }
      if (changed === "h" && h > 0) { w = (h * cur.w) / cur.h; wIn.value = w.toFixed(1); }
    }
    apply({ ...(w > 0 ? { w: w * PX_CM } : {}), ...(h > 0 ? { h: h * PX_CM } : {}) });
    layout();
  };
  wIn.addEventListener("change", () => setSize("w"));
  hIn.addEventListener("change", () => setSize("h"));
  del.addEventListener("click", () => {
    if (!shape) return;
    const s = shape;
    select(null);
    s.remove();
    mark();
  });

  /** Move a floating shape by (dx, dy) document px. */
  const nudge = (s: HTMLElement, dx: number, dy: number) => {
    const m = modelOf(s);
    const el = m.posEl(s);
    if (!el || (!dx && !dy)) return;
    const p = shapePos(el);
    setShapePos(el, Math.round(p.left + dx), Math.round(p.top + dy));
    m.moved(s);
    markShapeDirty(s, "pos");
  };
  /** Change how a shape sits in the text. A shape that starts floating stays where it was drawn. */
  const setWrap = (w: ShapeWrap, s = shape) => {
    if (!s || !modelOf(s).wraps(s).includes(w)) return;
    const m = modelOf(s);
    const was = wrapOf(s);
    const before = (m.posEl(s) ?? s).getBoundingClientRect();
    const align = (s.getAttribute("data-shape-align") as "left" | "center" | "right" | null) ?? "left";
    m.setWrap(s, w, align);
    if ((w === "behind" || w === "front") && !(was === "behind" || was === "front")) {
      if (!(Number(s.getAttribute("data-shape-z")) > 0)) setZ(s, topZ(regions)); // a shape newly floating goes on top
      const after = (m.posEl(s) ?? s).getBoundingClientRect();
      nudge(s, (before.left - after.left) / zoom(), (before.top - after.top) / zoom());
    }
    markShapeDirty(s, "wrap");
    layout();
    mark();
    if (s === shape) { sync(); place(); }
  };
  const setAlign = (a: "left" | "center" | "right") => {
    if (!shape) return;
    modelOf(shape).setWrap(shape, wrapOf(shape), a);
    markShapeDirty(shape, "wrap");
    layout();
    mark();
    sync();
    place();
  };
  const restack = (dir: 1 | -1) => {
    if (!shape || !floating(shape)) return;
    restackFloat(shape, dir, regions);
    mark();
  };

  // A floating shape moves itself; a wrapped one (square, tight, top and bottom) shows where it
  // will land (flow) and moves on the drop, to the paragraph there.
  let drag: { s: HTMLElement; el: HTMLElement; x0: number; y0: number; left: number; top: number; id: number; moved: boolean; text?: { x: number; y: number }; flow?: ReturnType<typeof ghostOf> | null } | null = null;
  const wrapped = (s: HTMLElement) => /^(square|tight|topbottom)$/.test(s.getAttribute("data-shape-wrap") ?? "");
  const startDrag = (s: HTMLElement, e: PointerEvent) => {
    e.preventDefault(); // no text selection while dragging; this also stops the mousedown that selects
    select(s);
    if (wrapped(s)) {
      drag = { s, el: s, x0: e.clientX, y0: e.clientY, left: 0, top: 0, id: e.pointerId, moved: false, flow: null };
      return;
    }
    const el = modelOf(s).posEl(s);
    if (!el) return;
    const pos = shapePos(el);
    drag = { s, el, x0: e.clientX, y0: e.clientY, left: pos.left, top: pos.top, id: e.pointerId, moved: false };
  };
  const onPointerDown = (e: PointerEvent) => {
    const el = e.target as HTMLElement;
    if (el === move && shape && (floating(shape) || wrapped(shape))) return startDrag(shape, e);
    if (bar.contains(el) || pops.contains(el)) return;
    if (e.button !== 0) return;
    const s = el.closest?.(SEL) as HTMLElement | null;
    // A press on a floating shape picks it up to drag it; a click in its text without moving
    // places the caret there instead (on the pointer's release).
    if (s && inRegion(s) && (floating(s) || wrapped(s))) {
      startDrag(s, e);
      if (drag && el.closest?.(".docx-shape-body")) drag.text = { x: e.clientX, y: e.clientY };
      return;
    }
    if (el.closest?.(".docx-shape-body")) return;
    // A click on bare page over a shape behind the text (not on a letter) picks that shape.
    if (!s && inRegion(el) && !e.shiftKey) {
      const under = floatBehind(e.clientX, e.clientY, regions);
      if (under && under.matches(SEL)) startDrag(under, e);
    }
  };
  const caretAt = (x: number, y: number) => {
    const r = document.caretRangeFromPoint?.(x, y);
    const body = (r?.startContainer.nodeType === 1 ? (r.startContainer as Element) : r?.startContainer.parentElement)?.closest<HTMLElement>(".docx-shape-body");
    if (!r || !body) return;
    body.focus({ preventScroll: true });
    const sel = window.getSelection();
    sel?.removeAllRanges();
    sel?.addRange(r);
  };
  const onPointerMove = (e: PointerEvent) => {
    if (!drag || e.pointerId !== drag.id) return;
    const z = zoom();
    const dx = (e.clientX - drag.x0) / z, dy = (e.clientY - drag.y0) / z;
    if (!drag.moved && Math.hypot(dx, dy) < 3) return;
    drag.moved = true;
    if (drag.flow !== undefined) {
      drag.flow ??= ghostOf(drag.s);
      drag.flow.move(e.clientX - drag.x0, e.clientY - drag.y0);
      return;
    }
    setShapePos(drag.el, Math.round(drag.left + dx), Math.round(drag.top + dy));
    place();
  };
  const onPointerUp = (e: PointerEvent) => {
    if (!drag || e.pointerId !== drag.id) return;
    const d = drag;
    drag = null;
    d.flow?.remove();
    if (!d.moved) {
      if (d.text) caretAt(d.text.x, d.text.y);
      return;
    }
    if (d.flow !== undefined) {
      if (e.type === "pointercancel") return; // the browser took the gesture: nothing is dropped
      // Dropped where its outline's corner is: it leads that paragraph, aligned as dropped.
      const box = (d.s.querySelector<HTMLElement>(":scope > .docx-shape-box, :scope > .odt-shape-box") ?? d.s).getBoundingClientRect();
      const align = dropWrapped(d.s, box.left + e.clientX - d.x0, box.top + e.clientY - d.y0, box.width, regions);
      if (!align) return;
      modelOf(d.s).setWrap(d.s, wrapOf(d.s), align);
      markShapeDirty(d.s, "wrap");
      layout();
      mark();
      sync();
      place();
      return;
    }
    modelOf(d.s).moved(d.s);
    markShapeDirty(d.s, "pos");
    mark();
    place();
  };
  document.addEventListener("pointerdown", onPointerDown);
  document.addEventListener("pointermove", onPointerMove);
  document.addEventListener("pointerup", onPointerUp);
  document.addEventListener("pointercancel", onPointerUp);

  // Clicking in a shape selects it (the bar shows while its text is edited); elsewhere deselects.
  const onDown = (e: MouseEvent) => {
    const el = e.target as HTMLElement;
    if (bar.contains(el) || pops.contains(el) || el.closest?.(".rdoc-shape-handle, .rdoc-shape-resize")) return;
    // A click on a shape (its frame or its text) selects it; the text keeps the caret.
    const s = el.closest?.(SEL) as HTMLElement | null;
    select(s && inRegion(s) ? s : null);
  };
  document.addEventListener("mousedown", onDown);
  wrap.addEventListener("keydown", (e) => {
    if (!shape || bar.contains(e.target as Node) || pops.contains(e.target as Node)) return;
    const inText = !!(e.target as Element).closest?.(".docx-shape-body");
    if (e.key === "Escape") select(null);
    else if ((e.key === "Delete" || e.key === "Backspace") && !inText) {
      e.preventDefault();
      del.click();
    } else if (!inText && floating(shape) && /^Arrow(Left|Right|Up|Down)$/.test(e.key)) {
      // Arrow keys nudge a floating shape (Shift: ten times as far).
      e.preventDefault();
      const k = e.shiftKey ? 10 : 1;
      nudge(shape, e.key === "ArrowLeft" ? -k : e.key === "ArrowRight" ? k : 0, e.key === "ArrowUp" ? -k : e.key === "ArrowDown" ? k : 0);
      mark();
      place();
    }
  });

  /** Insert a new text box or shape at the caret. A shape floats in front of the text where it
   *  was inserted (it can be dragged from there); a text box sits beside the text. */
  const insert = (kind: string) => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !inRegion(sel.anchorNode)) return;
    const range = sel.getRangeAt(0).cloneRange();
    getActiveEl().focus({ preventScroll: true });
    range.deleteContents();
    // A caret inside an uneditable inline (an equation, a field) inserts after it, not in it.
    const sc = range.startContainer;
    const locked = (sc.nodeType === 1 ? (sc as Element) : sc.parentElement)?.closest('[contenteditable="false"]');
    if (locked && inRegion(locked) && !locked.matches(SEL)) { range.setStartAfter(locked); range.collapse(true); }
    const basic = ["textbox", "rect", "roundRect", "ellipse"].includes(kind);
    const el = hooks?.create?.(kind) ?? (basic ? newShapeEl(kind as ShapeKind) : undefined);
    if (!el) return;
    range.insertNode(el);
    range.setStartAfter(el);
    range.collapse(true);
    sel.removeAllRanges();
    sel.addRange(range);
    select(el);
    setWrap(kind === "textbox" ? "square" : "front", el);
    sync();
    mark();
  };

  const onScroll = () => { if (shape) place(); };
  wrap.addEventListener("scroll", onScroll, true);

  const teardown = () => {
    document.removeEventListener("mousedown", onDown);
    document.removeEventListener("pointerdown", onPointerDown);
    document.removeEventListener("pointermove", onPointerMove);
    document.removeEventListener("pointerup", onPointerUp);
    document.removeEventListener("pointercancel", onPointerUp);
    wrap.removeEventListener("scroll", onScroll, true);
    drag?.flow?.remove();
    drag = null;
    bar.remove();
    for (const h of handleEls) h.remove();
    for (const h of resizeEls.values()) h.remove();
    pops.teardown();
  };
  return { insert, select, layout, teardown };
}

/** A floating shape's offset (px, as its left / top). */
export function shapePos(s: HTMLElement): { left: number; top: number } {
  return { left: parseFloat(s.style.left) || 0, top: parseFloat(s.style.top) || 0 };
}

export function setShapePos(s: HTMLElement, left: number, top: number): void {
  s.style.left = `${left}px`;
  s.style.top = `${top}px`;
}
