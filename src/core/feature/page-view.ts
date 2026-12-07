// Page view: the on-screen page framing. Owns the margin rulers (Google-Docs-style
// draggable handles that rewrite the geometry margins) and zoom (visual scale plus the
// slider/percentage controls), assembles the centred canvas around the page box, and tracks
// whether the margins were edited (so the engine writes them back). Extracted from the
// engine; the geometry, layout callbacks and DOM refs come in as deps.
import { getLocale, rulerUnit, t } from "../i18n";
import { makeDialogAccessible } from "./dialog-a11y";
import type { Capabilities, EditorOptions, PageGeometry, SecGeom, SectionStart } from "../types";
import { columnBreakHtml } from "../page";

export interface PageViewDeps {
  page: HTMLElement;
  pagebox: HTMLElement;
  canvas: HTMLElement;
  leftSpacer: HTMLElement;
  rightArea: HTMLElement;
  scroll: HTMLElement;
  geometry: PageGeometry;
  options: EditorOptions;
  caps: Capabilities;
  /** Live writing-direction read (vertical/tategaki), so the dialog can switch direction. */
  getVertical: () => boolean;
  applyGeometry: () => void;
  mark: () => void;
  positionCards: () => void;
  reflow: () => void;
  scheduleReflow: () => void;
  /** Flag the document geometry as edited so it is written back on save. */
  markGeometryDirty: () => void;
  /** Geometry of the section the caret is in (the document geometry if not in a sub-section). */
  readSectionGeom: () => SecGeom;
  /** Apply a geometry to the caret's section (mutates the model; the caller reflows). */
  writeSectionGeom: (g: SecGeom) => void;
  /** Apply a geometry to every section, each keeping how it starts. */
  writeAllSectionGeoms: (g: SecGeom) => void;
  /** Insert a section break after the caret's paragraph (before it with `before`; mutates the model). */
  insertSectionBreak: (start?: SectionStart, before?: boolean) => void;
  /** Turn the document's first-page / even-odd header & footer variants on or off. */
  toggleHFVariant: (variant: "first" | "even", on: boolean) => void;
}

export function setupPageView(deps: PageViewDeps) {
  const { page, pagebox, canvas, leftSpacer, rightArea, scroll, geometry, options, caps, getVertical, applyGeometry, mark, positionCards, reflow, scheduleReflow, markGeometryDirty, readSectionGeom, writeSectionGeom, writeAllSectionGeoms, insertSectionBreak, toggleHFVariant } = deps;
  const opts = caps.pageOptions;
  const vertical = () => getVertical();

  // --- Tab-stop authoring state ---------------------------------------------
  // Tab stops live as data-rdoc-tabstops JSON on each paragraph block; the ruler reads the caret
  // block's stops to draw markers, and edits apply to every selected block (the caret block when
  // collapsed), like the other paragraph formatting.
  interface TabStop { pos: number; val: string; leader?: string }
  const TAB_TYPES = ["left", "center", "right", "decimal"] as const;
  let newTabType: (typeof TAB_TYPES)[number] = "left"; // the type given to stops added by clicking the ruler
  const TAB_BLOCK_SEL = "p,h1,h2,h3,h4,h5,h6,li,blockquote";
  const tabNear = (a: number, b: number) => Math.abs(a - b) < 6; // px tolerance to match a marker to a stop
  const tabBlocks = (): HTMLElement[] => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return [];
    const blockOf = (n: Node | null): HTMLElement | null => {
      const el = n ? (n.nodeType === 3 ? n.parentElement : (n as Element)) : null;
      const b = el?.closest?.(TAB_BLOCK_SEL) as HTMLElement | null;
      return b && page.contains(b) && !b.closest(".docxedit-note, .docxedit-hf-clone") ? b : null;
    };
    const range = sel.getRangeAt(0);
    const start = blockOf(range.startContainer);
    const end = blockOf(range.endContainer);
    const out: HTMLElement[] = start ? [start] : [];
    let n: HTMLElement | null = start;
    while (n && n !== end) { n = n.nextElementSibling as HTMLElement | null; if (n && n.matches(TAB_BLOCK_SEL)) out.push(n); }
    if (end && !out.includes(end)) out.push(end);
    return out;
  };
  const parseStops = (b: HTMLElement): TabStop[] => {
    try { const s = JSON.parse(b.getAttribute("data-rdoc-tabstops") || "[]"); return Array.isArray(s) ? s : []; } catch { return []; }
  };
  // Apply a mutation to the selected blocks' tab stops, rewrite the attr, and re-render. `live`
  // re-lays the tabs only (cheap, during a drag); otherwise a full reflow settles pagination.
  const applyTabEdit = (mutate: (stops: TabStop[]) => TabStop[], live = false): void => {
    const blocks = tabBlocks();
    if (!blocks.length) return;
    for (const b of blocks) {
      const stops = mutate(parseStops(b)).filter((s) => s.pos > 0).sort((a, c) => a.pos - c.pos);
      if (stops.length) b.setAttribute("data-rdoc-tabstops", JSON.stringify(stops));
      else {
        b.removeAttribute("data-rdoc-tabstops"); // no stops left: reset the tab spans to the default grid
        for (const tb of Array.from(b.querySelectorAll<HTMLElement>(".docx-tab"))) { tb.classList.remove("docx-tab-laid", "docx-tab-leader"); tb.style.width = ""; }
      }
    }
    mark();
    if (live) layoutTabs(); else reflow();
  };

  // --- Per-page rulers ------------------------------------------------------
  // One ruler set (a horizontal ruler above + a vertical ruler to the left) is drawn per
  // rendered page, each sized to that page and graduated in cm, via an overlay synced to the
  // page elements on every reflow/zoom. On single-section / columned documents the handles
  // drag the document margins; documents with mixed per-section pages get a correctly sized
  // ruler per section (per-section margin authoring is a later step).
  const pageWrap = document.createElement("div");
  pageWrap.className = "docxedit-pagewrap";
  pageWrap.append(pagebox);
  const rulerLayer = document.createElement("div"); // per-page ruler overlay, positioned over the pages
  rulerLayer.className = "docxedit-rulerlayer";
  rulerLayer.setAttribute("aria-hidden", "true");
  pageWrap.appendChild(rulerLayer);
  canvas.append(leftSpacer, pageWrap, rightArea);
  scroll.appendChild(canvas);

  const CM = 96 / 2.54;
  const RT = 16; // ruler thickness in screen px
  const MIN_CONTENT = 96; // ~1in of content must remain between opposing margins
  const tickGradient = (dir: "to right" | "to bottom", z: number): string =>
    `repeating-linear-gradient(${dir}, #6b7682 0, #6b7682 1px, transparent 1px, transparent ${CM * z}px),` +
    `repeating-linear-gradient(${dir}, #aab2bc 0, #aab2bc 1px, transparent 1px, transparent ${(CM / 2) * z}px)`;

  let dragging = false;
  const rulerTip = document.createElement("div");
  rulerTip.className = "docxedit-ruler-tip";
  rulerTip.hidden = true;
  scroll.appendChild(rulerTip);
  const showTipAt = (clientX: number, clientY: number, px: number) => {
    const inches = rulerUnit() === "in";
    const n = new Intl.NumberFormat(getLocale(), { minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(px / (inches ? 96 : CM));
    rulerTip.textContent = t(inches ? "rulerInches" : "rulerCm", { n });
    rulerTip.hidden = false;
    rulerTip.style.left = `${Math.round(clientX - rulerTip.offsetWidth / 2)}px`;
    rulerTip.style.top = `${Math.round(clientY - rulerTip.offsetHeight - 8)}px`;
  };

  interface RulerSet {
    root: HTMLElement;
    h: { r: HTMLElement; fill: HTMLElement; ticks: HTMLElement; left: HTMLElement; right: HTMLElement; tabmarks: HTMLElement };
    v: { r: HTMLElement; fill: HTMLElement; ticks: HTMLElement; top: HTMLElement; bottom: HTMLElement };
    typeSel: HTMLElement;
  }
  const mkBar = (cls: string) => {
    const r = document.createElement("div");
    r.className = `docxedit-ruler ${cls}`;
    const fill = document.createElement("div");
    fill.className = "docxedit-ruler-fill";
    const ticks = document.createElement("div");
    ticks.className = "docxedit-ruler-ticks";
    r.append(fill, ticks);
    return { r, fill, ticks };
  };
  const mkHandle = (cls: string, label: string, parent: HTMLElement) => {
    const h = document.createElement("div");
    h.className = `docxedit-ruler-handle ${cls}`;
    h.title = label;
    h.setAttribute("role", "slider");
    h.setAttribute("aria-label", label);
    parent.appendChild(h);
    return h;
  };
  // Drag a margin handle: map the pointer to unscaled page px, clamp, and live-update the margins
  // of whichever page the ruler is on, the document geometry or the caret's section.
  const bindDrag = (handle: HTMLElement, axis: "h" | "v", side: "left" | "right" | "top" | "bottom") => {
    handle.addEventListener("pointerdown", (e) => {
      e.preventDefault();
      dragging = true;
      const ruler = handle.parentElement!;
      const pg = activePage();
      const onSection = !!pg && pg.classList.contains("docxedit-secpage");
      try { handle.setPointerCapture(e.pointerId); } catch { /* no active pointer */ }
      const onMove = (ev: PointerEvent) => {
        const z = effectiveZoom();
        const rect = ruler.getBoundingClientRect();
        let pos = (axis === "h" ? ev.clientX - rect.left : ev.clientY - rect.top) / z;
        if (!ev.altKey) {
          const step = CM / 2; // magnet to 0.5cm graduations (Alt bypasses)
          const snapped = Math.round(pos / step) * step;
          if (Math.abs(snapped - pos) * z < 5) pos = snapped;
        }
        // Work against the active page's own geometry (section box or the document).
        const base = pg ? pageGeomOf(pg) : { w: geometry.widthPx, h: geometry.heightPx, m: { ...geometry.margin }, section: false };
        const m = { ...base.m }, W = base.w, H = base.h;
        if (side === "left") m.left = Math.max(0, Math.min(pos, W - m.right - MIN_CONTENT));
        else if (side === "right") m.right = Math.max(0, Math.min(W - pos, W - m.left - MIN_CONTENT));
        else if (side === "top") m.top = Math.max(0, Math.min(pos, H - m.bottom - MIN_CONTENT));
        else m.bottom = Math.max(0, Math.min(H - pos, H - m.top - MIN_CONTENT));
        showTipAt(ev.clientX, ev.clientY, pos);
        if (onSection) {
          // Commit to the section's geometry; live-update the box's padding + ruler attr so the
          // preview tracks the drag (a full re-bucket happens on pointerup).
          const cur = readSectionGeom();
          const g = { ...cur, mt: m.top, mr: m.right, mb: m.bottom, ml: m.left };
          writeSectionGeom(g);
          pg!.setAttribute("data-rdoc-secgeom", JSON.stringify(g));
          pg!.style.padding = `${g.mt}px ${g.mr}px ${g.mb}px ${g.ml}px`;
          syncRulers();
          mark();
        } else {
          geometry.margin.top = m.top; geometry.margin.right = m.right; geometry.margin.bottom = m.bottom; geometry.margin.left = m.left;
          markGeometryDirty();
          applyGeometry();
          syncRulers();
          scheduleReflow();
          mark();
        }
      };
      const onUp = (ev: PointerEvent) => {
        try { handle.releasePointerCapture(ev.pointerId); } catch { /* not captured */ }
        handle.removeEventListener("pointermove", onMove);
        handle.removeEventListener("pointerup", onUp);
        dragging = false;
        rulerTip.hidden = true;
        reflow();
      };
      handle.addEventListener("pointermove", onMove);
      handle.addEventListener("pointerup", onUp);
    });
  };
  const makeRulerSet = (): RulerSet => {
    const root = document.createElement("div");
    root.className = "docxedit-rulerset";
    const h = mkBar("docxedit-ruler-h");
    const v = mkBar("docxedit-ruler-v");
    const tabmarks = document.createElement("div");
    tabmarks.className = "docxedit-tabmarks";
    h.r.appendChild(tabmarks);
    // The tab-type selector in the corner where the two rulers meet: cycles the type used for stops
    // added by clicking the ruler (left -> center -> right -> decimal), Word-style.
    const typeSel = document.createElement("button");
    typeSel.type = "button";
    typeSel.title = t("tabStopType");
    typeSel.setAttribute("aria-label", t("tabStopType"));
    const paintTypeSel = () => { typeSel.className = `docxedit-tabtype is-${newTabType}`; };
    paintTypeSel();
    typeSel.addEventListener("click", () => { newTabType = TAB_TYPES[(TAB_TYPES.indexOf(newTabType) + 1) % TAB_TYPES.length]!; paintTypeSel(); });
    const set: RulerSet = {
      root,
      h: { ...h, tabmarks, left: mkHandle("docxedit-rh-h", t("marginLeft"), h.r), right: mkHandle("docxedit-rh-h", t("marginRight"), h.r) },
      v: { ...v, top: mkHandle("docxedit-rh-v", t("marginTop"), v.r), bottom: mkHandle("docxedit-rh-v", t("marginBottom"), v.r) },
      typeSel,
    };
    root.append(h.r, v.r, typeSel);
    bindDrag(set.h.left, "h", "left");
    bindDrag(set.h.right, "h", "right");
    bindDrag(set.v.top, "v", "top");
    bindDrag(set.v.bottom, "v", "bottom");
    // Press an empty spot on the horizontal ruler's content area to add a tab stop of the current
    // type. Handled on mousedown (with preventDefault) rather than click: pressing the non-editable
    // ruler would otherwise collapse the caret out of the paragraph before a click could read it, so
    // we keep the selection and read the caret's block while it is still there.
    h.r.addEventListener("mousedown", (e) => {
      const tgt = e.target as HTMLElement;
      if (tgt.closest(".docxedit-ruler-handle, .docxedit-tabmark")) return; // handles/markers run their own pointer logic
      e.preventDefault(); // keep the document selection in the paragraph
      if (dragging) return;
      const pg = activePage();
      if (!pg) return;
      const g = pageGeomOf(pg), z = effectiveZoom();
      let pos = (e.clientX - h.r.getBoundingClientRect().left) / z - g.m.left;
      if (pos <= 0 || pos >= g.w - g.m.left - g.m.right) return; // only within the content area
      const step = CM / 2;
      const snapped = Math.round((g.m.left + pos) / step) * step - g.m.left;
      if (Math.abs(snapped - pos) * z < 5) pos = snapped;
      pos = Math.round(pos);
      applyTabEdit((s) => [...s.filter((x) => !tabNear(x.pos, pos)), { pos, val: newTabType }]);
      syncRulers();
    });
    // Hover anywhere on a ruler: show the cursor's distance from the page's top-left corner.
    h.r.addEventListener("mousemove", (e) => { if (!dragging) showTipAt(e.clientX, e.clientY, (e.clientX - h.r.getBoundingClientRect().left) / effectiveZoom()); });
    v.r.addEventListener("mousemove", (e) => { if (!dragging) showTipAt(e.clientX, e.clientY, (e.clientY - v.r.getBoundingClientRect().top) / effectiveZoom()); });
    for (const bar of [h.r, v.r]) bar.addEventListener("mouseleave", () => { if (!dragging) rulerTip.hidden = true; });
    return set;
  };
  // A draggable tab-stop marker on the horizontal ruler. Drag to move (snap magnet, Alt bypasses),
  // click (no move) to cycle its type, drag it down off the ruler to remove it.
  const mkTabMark = (stop: TabStop, g: { m: { left: number } }, z: number, hRect: DOMRect): HTMLElement => {
    const m = document.createElement("div");
    m.className = `docxedit-tabmark is-${stop.val}${stop.leader ? " is-leader" : ""}`;
    m.style.left = `${(g.m.left + stop.pos) * z}px`;
    m.title = t("tabStop");
    m.addEventListener("pointerdown", (e) => {
      e.preventDefault();
      e.stopPropagation();
      dragging = true;
      let moved = false, lastY = e.clientY, cur = stop.pos;
      const startX = e.clientX;
      try { m.setPointerCapture(e.pointerId); } catch { /* no pointer */ }
      const onMove = (ev: PointerEvent) => {
        lastY = ev.clientY;
        if (Math.abs(ev.clientX - startX) > 3) moved = true;
        if (!moved) return;
        let pos = (ev.clientX - hRect.left) / z - g.m.left;
        if (!ev.altKey) { const step = CM / 2; const sn = Math.round((g.m.left + pos) / step) * step - g.m.left; if (Math.abs(sn - pos) * z < 5) pos = sn; }
        pos = Math.round(Math.max(0, pos));
        applyTabEdit((s) => s.map((x) => (tabNear(x.pos, cur) ? { ...x, pos } : x)), true);
        cur = pos;
        m.style.left = `${(g.m.left + cur) * z}px`;
        showTipAt(ev.clientX, ev.clientY, g.m.left + cur);
      };
      const onUp = (ev: PointerEvent) => {
        try { m.releasePointerCapture(ev.pointerId); } catch { /* not captured */ }
        m.removeEventListener("pointermove", onMove);
        m.removeEventListener("pointerup", onUp);
        dragging = false;
        rulerTip.hidden = true;
        if (!moved) { const i = (TAB_TYPES.indexOf(stop.val as (typeof TAB_TYPES)[number]) + 1) % TAB_TYPES.length; applyTabEdit((s) => s.map((x) => (tabNear(x.pos, cur) ? { ...x, val: TAB_TYPES[i]! } : x))); }
        else if (lastY > hRect.bottom + 14) applyTabEdit((s) => s.filter((x) => !tabNear(x.pos, cur))); // dragged off: remove
        else reflow();
        syncRulers();
      };
      m.addEventListener("pointermove", onMove);
      m.addEventListener("pointerup", onUp);
    });
    return m;
  };
  // Draw the caret paragraph's tab stops as markers on the horizontal ruler.
  const renderTabMarks = (g: { m: { left: number } }, z: number, hRect: DOMRect): void => {
    if (!set) return;
    set.h.tabmarks.replaceChildren();
    const block = tabBlocks()[0];
    if (!block) return;
    for (const stop of parseStops(block)) if (stop.pos > 0) set.h.tabmarks.appendChild(mkTabMark(stop, g, z, hRect));
  };

  // A page's unscaled geometry: a per-section box carries its own size/margins (edited through the
  // section's geometry JSON); a plain page card uses the document geometry. Both are draggable.
  const pageGeomOf = (pg: HTMLElement): { w: number; h: number; m: { top: number; right: number; bottom: number; left: number }; section: boolean } => {
    const sg = pg.getAttribute("data-rdoc-secgeom");
    if (sg) {
      try {
        const g = JSON.parse(sg);
        return { w: g.w, h: g.h, m: { top: g.mt, right: g.mr, bottom: g.mb, left: g.ml }, section: true };
      } catch { /* fall through */ }
    }
    return { w: geometry.widthPx, h: geometry.heightPx, m: geometry.margin, section: false };
  };
  // The page the caret (or last selection) is on: the section box the caret sits in, else the
  // card whose vertical band the caret falls in, else the first page.
  const activePage = (): HTMLElement | null => {
    const all = Array.from(page.querySelectorAll<HTMLElement>(".docxedit-pagecard, .docxedit-secpage"));
    if (!all.length) return null;
    const sel = window.getSelection();
    const node = sel && sel.rangeCount ? sel.anchorNode : null;
    const el = node ? (node.nodeType === 3 ? node.parentElement : (node as Element)) : null;
    if (el && page.contains(el)) {
      const box = el.closest<HTMLElement>(".docxedit-secpage");
      if (box) return box;
      // The caret is in the one flow, so map its position to a page card. A collapsed caret (e.g.
      // in an empty paragraph) can report a zero rect, so fall back to its element's rect. Vertical
      // pages advance along x (right to left), so match on the caret's horizontal position there.
      const cr = sel!.getRangeAt(0).getBoundingClientRect();
      if (vertical()) {
        const cx = cr.left || cr.right || el.getBoundingClientRect().left;
        const hit = all.find((c) => { const r = c.getBoundingClientRect(); return cx >= r.left - 2 && cx <= r.right + 2; });
        if (hit) return hit;
      } else {
        const cy = cr.top || cr.bottom || el.getBoundingClientRect().top;
        const hit = all.find((c) => { const r = c.getBoundingClientRect(); return cy >= r.top - 2 && cy <= r.bottom + 2; });
        if (hit) return hit;
      }
    }
    return all[0]!;
  };

  let set: RulerSet | null = null;
  const syncRulers = () => {
    const pg = activePage();
    if (!pg) { rulerLayer.style.display = "none"; return; } // nothing rendered yet: rulers off
    rulerLayer.style.display = "";
    if (!set) { set = makeRulerSet(); rulerLayer.appendChild(set.root); }
    const z = effectiveZoom();
    const wrapRect = pageWrap.getBoundingClientRect();
    const r = pg.getBoundingClientRect();
    const x = r.left - wrapRect.left;
    const y = r.top - wrapRect.top;
    const g = pageGeomOf(pg);
    // horizontal ruler above the page
    set.h.r.style.cssText = `left:${x}px;top:${y - RT}px;width:${r.width}px;height:${RT}px`;
    set.h.ticks.style.backgroundImage = tickGradient("to right", z);
    set.h.fill.style.left = `${g.m.left * z}px`;
    set.h.fill.style.right = `${g.m.right * z}px`;
    set.h.left.style.left = `${g.m.left * z}px`;
    set.h.right.style.left = `${(g.w - g.m.right) * z}px`;
    // vertical ruler left of the page
    set.v.r.style.cssText = `left:${x - RT}px;top:${y}px;width:${RT}px;height:${r.height}px`;
    set.v.ticks.style.backgroundImage = tickGradient("to bottom", z);
    set.v.fill.style.top = `${g.m.top * z}px`;
    set.v.fill.style.bottom = `${g.m.bottom * z}px`;
    set.v.top.style.top = `${g.m.top * z}px`;
    set.v.bottom.style.top = `${(g.h - g.m.bottom) * z}px`;
    for (const hd of [set.h.left, set.h.right, set.v.top, set.v.bottom]) hd.style.display = ""; // draggable on every page
    // tab-type selector in the corner + the caret paragraph's tab-stop markers
    set.typeSel.style.cssText = `left:${x - RT}px;top:${y - RT}px;width:${RT}px;height:${RT}px`;
    renderTabMarks(g, z, set.h.r.getBoundingClientRect());
  };
  const updateRulers = syncRulers; // applyZoom and reflow call this
  // Move the ruler to whatever page the caret is on (coalesced; setTimeout survives backgrounding).
  let rulerSyncTimer = 0;
  const onSelForRuler = () => {
    window.clearTimeout(rulerSyncTimer);
    rulerSyncTimer = window.setTimeout(syncRulers, 30);
  };
  document.addEventListener("selectionchange", onSelForRuler);

  // --- Zoom -----------------------------------------------------------------
  // Scale the page visually; userZoom null means fit-to-width. The body's layout (and so
  // pagination) stays unscaled because the transform does not affect offsetTop/Height.
  let userZoom: number | null = options.zoom ?? null;
  const fitZoom = (): number => {
    // Vertical pages grow along x, so fit to the page's fixed height; horizontal fit to width.
    // What the page really has is the scroll area less its own padding and the ruler inset in
    // front of the page. A fixed 56 was short of that on a phone, so a "fitted" page overflowed.
    const sc = getComputedStyle(scroll), pw = getComputedStyle(pageWrap);
    const px = (v: string): number => parseFloat(v) || 0;
    const inset = vertical()
      ? px(sc.paddingTop) + px(sc.paddingBottom) + px(pw.paddingTop)
      : px(sc.paddingLeft) + px(sc.paddingRight) + px(pw.paddingLeft);
    const avail = (vertical() ? scroll.clientHeight : scroll.clientWidth) - inset - 8;
    const dim = vertical() ? geometry.heightPx : geometry.widthPx;
    return Math.max(0.2, Math.min(1, avail / Math.max(1, dim)));
  };
  const effectiveZoom = (): number => userZoom ?? fitZoom();
  // A slider (like pdfedit) plus an editable percentage field the user can type into.
  const zoomSlider = document.createElement("input");
  zoomSlider.type = "range";
  zoomSlider.min = "30";
  zoomSlider.max = "250";
  zoomSlider.step = "5";
  zoomSlider.value = "100";
  zoomSlider.className = "docxedit-zoom-slider";
  zoomSlider.title = t("zoom");
  zoomSlider.setAttribute("aria-label", t("zoom"));
  zoomSlider.addEventListener("input", () => setZoom(Number(zoomSlider.value) / 100));
  const zoomLabel = document.createElement("input");
  zoomLabel.type = "text";
  zoomLabel.inputMode = "numeric";
  zoomLabel.className = "docxedit-zoom-label";
  zoomLabel.title = t("zoom");
  zoomLabel.setAttribute("aria-label", t("zoom"));
  zoomLabel.value = "100%";
  const commitZoom = () => {
    const n = parseInt(zoomLabel.value.replace(/[^0-9]/g, ""), 10);
    if (Number.isFinite(n) && n > 0) setZoom(n / 100);
    else applyZoom(); // invalid entry: restore the shown value
  };
  zoomLabel.addEventListener("focus", () => zoomLabel.select());
  zoomLabel.addEventListener("change", commitZoom);
  zoomLabel.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      commitZoom();
      zoomLabel.blur();
    }
  });
  // --- Tab stops: render tabs at their paragraph's custom stops, with alignment ---------------
  // Only paragraphs carrying data-rdoc-tabstops are touched; the rest keep the CSS default grid.
  // Each tab span's width is set so the segment after it aligns to the governing stop (left: starts
  // at it, right: ends at it, center: centred, decimal: the '.'/',' sits on it). Positions are read
  // live, left-to-right, so successive tabs and wrapped lines each resolve against the tab's own x.
  const DEFAULT_TAB = 48; // unscaled px, the default 0.5in grid used past the last stop
  // The unscaled x where a segment of width segW (decimal point at `dec`) must start to satisfy a stop.
  const alignStart = (val: string, pos: number, segW: number, dec: number): number =>
    val === "right" ? pos - segW : val === "center" ? pos - segW / 2 : val === "decimal" ? pos - dec : pos;
  // What each paragraph looked like when its tabs were last laid out: an unchanged one is skipped,
  // since laying out one tab paragraph costs a document layout (thousands in a long TOC).
  const tabsLaid = new WeakMap<HTMLElement, string>();
  const layoutTabs = () => {
    const z = effectiveZoom();
    if (!(z > 0)) return;
    const env = `${z}|${page.style.cssText}`;
    // Paragraphs with their own tab stops, plus styled paragraphs whose named style defines them
    // (a style's stops ride a --rdoc-tabstops custom property that the injected style CSS sets).
    const targets = new Map<HTMLElement, string>();
    for (const b of Array.from(page.querySelectorAll<HTMLElement>("[data-rdoc-tabstops]"))) targets.set(b, b.getAttribute("data-rdoc-tabstops") || "[]");
    for (const b of Array.from(page.querySelectorAll<HTMLElement>("[data-rdoc-style]"))) {
      if (targets.has(b) || !b.querySelector(".docx-tab")) continue; // own stops win
      const cv = getComputedStyle(b).getPropertyValue("--rdoc-tabstops").trim();
      if (cv) targets.set(b, cv);
    }
    const widths = new Map([...targets.keys()].map((b) => [b, b.offsetWidth])); // all reads before any write
    for (const [block, raw] of targets) {
      const tabs = Array.from(block.querySelectorAll<HTMLElement>(".docx-tab"));
      if (!tabs.length) continue;
      const sig = `${env}|${widths.get(block)}|${raw}|${block.outerHTML}`;
      if (tabsLaid.get(block) === sig) continue;
      // The tab stops run along the paragraph's inline axis: x in horizontal text, y (top-down) in
      // vertical (tategaki) text, where an inline-block's advance is its height, not its width.
      const vert = getComputedStyle(block).writingMode.startsWith("vertical");
      const inStart = (r: DOMRect): number => (vert ? r.top : r.left);
      const inSize = (r: DOMRect): number => (vert ? r.height : r.width);
      let stops: { pos: number; val: string; leader?: string }[];
      try { stops = JSON.parse(raw); } catch { continue; }
      stops = (Array.isArray(stops) ? stops : []).filter((s) => s && s.pos > 0).sort((a, b) => a.pos - b.pos);
      // .docx-tab-laid (in the stylesheet) makes the span an inline-block on the baseline; we set the
      // one inline-advance value: its width in horizontal text, its height in vertical.
      for (const tab of tabs) { tab.classList.add("docx-tab-laid"); tab.style.width = ""; tab.style.height = ""; tab.style[vert ? "height" : "width"] = "0px"; }
      const cs = getComputedStyle(block);
      const r0 = block.getBoundingClientRect();
      // Inline-axis origin: horizontal subtracts the indent (margin-left) so stops measure from the
      // text-area edge; vertical's inline-start is the block's top (the indent rides the block axis).
      const origin = vert ? r0.top : r0.left - (parseFloat(cs.marginLeft) || 0) * z;
      for (let i = 0; i < tabs.length; i++) {
        const tab = tabs[i]!;
        const xUnscaled = (inStart(tab.getBoundingClientRect()) - origin) / z; // tab's inline offset from the margin
        const next = tabs[i + 1] ?? null;
        // measure the segment after this tab (up to the next tab / line end) for non-left alignment
        const rng = document.createRange();
        rng.setStartAfter(tab);
        if (next) rng.setEndBefore(next); else rng.setEnd(block, block.childNodes.length);
        const segRect = rng.getBoundingClientRect();
        const segW = inSize(segRect) / z;
        let dec = segW; // decimal point offset within the segment (far edge if none found)
        if (stops.some((s) => s.val === "decimal")) {
          try {
            const w = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
            let n: Node | null;
            while ((n = w.nextNode())) {
              const afterTab = !!(tab.compareDocumentPosition(n) & Node.DOCUMENT_POSITION_FOLLOWING);
              const beforeNext = !next || !!(next.compareDocumentPosition(n) & Node.DOCUMENT_POSITION_PRECEDING);
              if (!afterTab || !beforeNext) continue;
              const m = (n.textContent || "").search(/[.,]/);
              if (m >= 0) { const r2 = document.createRange(); r2.setStart(n, m); r2.setEnd(n, m + 1); dec = (inStart(r2.getBoundingClientRect()) - inStart(segRect)) / z; break; }
            }
          } catch { /* leave dec = segW */ }
        }
        let targetStart: number | null = null;
        let leader: string | undefined;
        for (const s of stops) {
          if (s.pos <= xUnscaled + 0.5) continue;
          const ts = alignStart(s.val, s.pos, segW, dec);
          if (ts >= xUnscaled + 0.5) { targetStart = ts; leader = s.leader; break; } // first stop that fits
        }
        if (targetStart == null) targetStart = Math.ceil((xUnscaled + 0.5) / DEFAULT_TAB) * DEFAULT_TAB;
        tab.style[vert ? "height" : "width"] = `${Math.max(0, targetStart - xUnscaled)}px`;
        tab.classList.toggle("docx-tab-leader", !!leader && !vert);
        tab.classList.toggle("docx-tab-leader-v", !!leader && vert);
      }
      tabsLaid.set(block, `${env}|${widths.get(block)}|${raw}|${block.outerHTML}`);
    }
  };

  const applyZoom = () => {
    const z = effectiveZoom();
    page.style.transformOrigin = "top left";
    page.style.transform = `scale(${z})`;
    // Size the box to the page's real footprint (handles mixed per-section page widths too).
    // A vertical page grows in width and is fixed in height; a horizontal one is the reverse.
    pagebox.style.width = `${Math.round(page.offsetWidth * z)}px`;
    pagebox.style.height = `${Math.round((vertical() ? geometry.heightPx : page.offsetHeight) * z)}px`;
    if (document.activeElement !== zoomLabel) zoomLabel.value = `${Math.round(z * 100)}%`;
    zoomSlider.value = String(Math.round(z * 100));
    updateRulers();
    layoutTabs();
  };
  // Capture the document point at the viewport centre (as a fraction of the scaled page rect,
  // real screen px so it is robust to the CSS transform) so a user zoom can keep it fixed;
  // otherwise pagebox height changes while scrollTop stays and the view jumps to another page.
  const zoomAnchor = (at?: { x: number; y: number }): { cy: number; cx: number; fy: number; fx: number } | null => {
    const pr = page.getBoundingClientRect();
    if (!pr.height || !pr.width) return null;
    const sr = scroll.getBoundingClientRect();
    const cy = at ? at.y : sr.top + scroll.clientHeight / 2;
    const cx = at ? at.x : sr.left + scroll.clientWidth / 2;
    return { cy, cx, fy: (cy - pr.top) / pr.height, fx: (cx - pr.left) / pr.width };
  };
  const restoreAnchor = (a: { cy: number; cx: number; fy: number; fx: number } | null): void => {
    if (!a) return;
    const pr = page.getBoundingClientRect();
    scroll.scrollTop += pr.top + a.fy * pr.height - a.cy;
    scroll.scrollLeft += pr.left + a.fx * pr.width - a.cx;
  };
  /** Set the user zoom (null: fit), keeping the point under `at` (else the view's centre) in place. */
  const setZoom = (z: number | null, at?: { x: number; y: number }) => {
    const a = zoomAnchor(at);
    userZoom = z == null ? null : Math.max(0.3, Math.min(2.5, Math.round(z * 100) / 100));
    applyZoom();
    restoreAnchor(a);
    positionCards();
  };

  // --- Page setup -----------------------------------------------------------
  // A dialog to set the document's page size, orientation, margins and column count. It edits the
  // the section the caret is in (or the document geometry when not inside a sub-section).
  const PAGE_SIZES: Record<string, [number, number]> = {
    a4: [794, 1123], a5: [559, 794], a3: [1123, 1587], letter: [816, 1056], legal: [816, 1344], tabloid: [1056, 1632],
  };
  const SIZE_LABELS: Record<string, string> = { a4: "A4", a5: "A5", a3: "A3", letter: t("pageSizeLetter"), legal: t("pageSizeLegal"), tabloid: t("pageSizeTabloid") };
  const MARGIN_PRESETS: Record<string, { top: number; right: number; bottom: number; left: number }> = {
    normal: { top: 96, right: 96, bottom: 96, left: 96 },
    narrow: { top: 48, right: 48, bottom: 48, left: 48 },
    moderate: { top: 96, right: 72, bottom: 96, left: 72 },
    wide: { top: 96, right: 192, bottom: 96, left: 192 },
  };
  const near = (a: number, b: number, tol = 2) => Math.abs(a - b) <= tol;
  const matchSize = (g: SecGeom): { key: string; landscape: boolean } => {
    for (const [key, [pw, ph]] of Object.entries(PAGE_SIZES)) {
      if (near(g.w, pw) && near(g.h, ph)) return { key, landscape: false };
      if (near(g.w, ph) && near(g.h, pw)) return { key, landscape: true };
    }
    return { key: "custom", landscape: g.w > g.h };
  };
  const matchMargins = (g: SecGeom): string => {
    for (const [key, p] of Object.entries(MARGIN_PRESETS))
      if (near(g.mt, p.top, 1) && near(g.mr, p.right, 1) && near(g.mb, p.bottom, 1) && near(g.ml, p.left, 1)) return key;
    return "custom";
  };
  const psOverlay = document.createElement("div");
  psOverlay.className = "docxedit-dialog-overlay";
  psOverlay.hidden = true;
  const psPanel = document.createElement("div");
  psPanel.className = "docxedit-dialog docxedit-pagesetup";
  psOverlay.appendChild(psPanel);
  const psTitle = document.createElement("div");
  psTitle.className = "docxedit-dialog-title";
  psTitle.textContent = t("pageSetup");
  const mkSelectRow = (labelText: string, opts: [string, string][]): { row: HTMLElement; sel: HTMLSelectElement } => {
    const row = document.createElement("label");
    row.className = "docxedit-dialog-row docxedit-pagesetup-row";
    const span = document.createElement("span");
    span.className = "docxedit-pagesetup-label";
    span.textContent = labelText;
    const sel = document.createElement("select");
    for (const [v, lbl] of opts) sel.add(new Option(lbl, v));
    row.append(span, sel);
    return { row, sel };
  };
  const { row: sizeRow, sel: sizeSel } = mkSelectRow(t("pageSize"), [...Object.keys(PAGE_SIZES).map((k) => [k, SIZE_LABELS[k]!] as [string, string]), ["custom", t("custom")]]);
  const { row: orientRow, sel: orientSel } = mkSelectRow(t("orientation"), [["portrait", t("portrait")], ["landscape", t("landscape")]]);
  // A labelled cm field (caption above the input) so the meaning stays visible while typing.
  const cmField = (label: string, min: string): { wrap: HTMLElement; input: HTMLInputElement } => {
    const wrap = document.createElement("label");
    wrap.className = "docxedit-pagesetup-field";
    const cap = document.createElement("span");
    cap.className = "docxedit-pagesetup-fieldlabel";
    cap.textContent = label;
    const input = document.createElement("input");
    input.type = "number"; input.min = min; input.step = "0.1"; input.className = "docxedit-dialog-size";
    wrap.append(cap, input);
    return { wrap, input };
  };
  const customRow = document.createElement("div");
  customRow.className = "docxedit-dialog-row docxedit-pagesetup-custom";
  const fW = cmField(t("pageWidthCm"), "1");
  const fH = cmField(t("pageHeightCm"), "1");
  const wIn = fW.input, hIn = fH.input;
  customRow.append(fW.wrap, fH.wrap);
  const { row: marginRow, sel: marginSel } = mkSelectRow(t("margins"), [["normal", t("marginNormal")], ["narrow", t("marginNarrow")], ["moderate", t("marginModerate")], ["wide", t("marginWide")], ["custom", t("custom")]]);
  // Custom margins: four labelled cm fields revealed when the margin preset is "custom".
  const marginCustomRow = document.createElement("div");
  marginCustomRow.className = "docxedit-dialog-row docxedit-pagesetup-custom";
  const fMT = cmField(`${t("edgeTop")} (cm)`, "0");
  const fMR = cmField(`${t("edgeRight")} (cm)`, "0");
  const fMB = cmField(`${t("edgeBottom")} (cm)`, "0");
  const fML = cmField(`${t("edgeLeft")} (cm)`, "0");
  const mtIn = fMT.input, mrIn = fMR.input, mbIn = fMB.input, mlIn = fML.input;
  marginCustomRow.append(fMT.wrap, fMR.wrap, fMB.wrap, fML.wrap);
  const { row: colRow, sel: colSel } = mkSelectRow(t("columns"), [["1", "1"], ["2", "2"], ["3", "3"]]);
  // A small group heading inside the dialog.
  const mkHead = (label: string): HTMLElement => {
    const h = document.createElement("div");
    h.className = "docxedit-pagesetup-head";
    h.textContent = label;
    return h;
  };
  // Column spacing, a line between, and (where saved) unequal widths with a field per column.
  const colOptRow = document.createElement("div");
  colOptRow.className = "docxedit-dialog-row docxedit-pagesetup-custom";
  const fGap = cmField(t("colSpacingCm"), "0");
  colOptRow.append(fGap.wrap);
  // A checkbox row.
  const mkCheck = (label: string): { row: HTMLElement; input: HTMLInputElement } => {
    const row = document.createElement("label");
    row.className = "docxedit-dialog-row docxedit-pagesetup-check";
    const input = document.createElement("input");
    input.type = "checkbox";
    const span = document.createElement("span");
    span.textContent = label;
    row.append(input, span);
    return { row, input };
  };
  const sepCheck = mkCheck(t("colLineBetween"));
  const eqCheck = mkCheck(t("colEqualWidth"));
  const widthRow = document.createElement("div");
  widthRow.className = "docxedit-dialog-row docxedit-pagesetup-custom";
  const widthFields = [1, 2, 3].map((n) => cmField(t("colWidthCm", { n }), "0.5"));
  widthRow.append(...widthFields.map((f) => f.wrap));
  // How the section starts (only the types the format can save).
  const START_LABELS: Record<SectionStart, string> = { nextPage: t("sbNextPage"), continuous: t("sbContinuous"), evenPage: t("sbEvenPage"), oddPage: t("sbOddPage") };
  const starts = opts?.starts ?? ["nextPage"];
  const { row: startRow, sel: startSel } = mkSelectRow(t("sectionStart"), starts.map((k) => [k, START_LABELS[k]] as [string, string]));
  // Gutter + mirror margins (page), header / footer distance.
  const gutterRow = document.createElement("div");
  gutterRow.className = "docxedit-dialog-row docxedit-pagesetup-custom";
  const fGutter = cmField(t("gutterCm"), "0");
  gutterRow.append(fGutter.wrap);
  const mirrorCheck = mkCheck(t("mirrorMargins"));
  const hfDistRow = document.createElement("div");
  hfDistRow.className = "docxedit-dialog-row docxedit-pagesetup-custom";
  const fHdr = cmField(t("headerDistCm"), "0");
  const fFtr = cmField(t("footerDistCm"), "0");
  hfDistRow.append(fHdr.wrap, fFtr.wrap);
  // Page colour (document-wide).
  const colorCheck = mkCheck(t("pageColor"));
  const colorIn = document.createElement("input");
  colorIn.type = "color"; colorIn.title = t("pageColor"); colorIn.setAttribute("aria-label", t("pageColor"));
  colorCheck.row.append(colorIn);
  colorCheck.input.addEventListener("change", () => { colorIn.hidden = !colorCheck.input.checked; });
  // Footnote / endnote number formats (document-wide).
  const NOTE_FMTS: [string, string][] = [["decimal", "1, 2, 3"], ["lowerRoman", "i, ii, iii"], ["upperRoman", "I, II, III"], ["lowerLetter", "a, b, c"], ["upperLetter", "A, B, C"]];
  const { row: fnRow, sel: fnSel } = mkSelectRow(t("footnoteNumbering"), NOTE_FMTS);
  const { row: enRow, sel: enSel } = mkSelectRow(t("endnoteNumbering"), NOTE_FMTS);
  // Which sections the dialog changes.
  const { row: applyRow, sel: applySel } = mkSelectRow(t("applyTo"), [["section", t("applyThisSection")], ["forward", t("applyThisPointForward")], ["all", t("applyWholeDocument")]]);
  const syncCols = () => {
    const n = parseInt(colSel.value, 10) || 1;
    colOptRow.hidden = n < 2;
    sepCheck.row.hidden = n < 2 || !opts?.colSep;
    eqCheck.row.hidden = n < 2 || !opts?.colWidths;
    widthRow.hidden = n < 2 || !opts?.colWidths || eqCheck.input.checked;
    widthFields.forEach((f, i) => { f.wrap.hidden = i >= n; });
  };
  colSel.addEventListener("change", syncCols);
  eqCheck.input.addEventListener("change", () => {
    // Seed the width fields with an equal split of the text width.
    const g = readSectionGeom(), n = parseInt(colSel.value, 10) || 1;
    const gap = (parseFloat(fGap.input.value) || 0) * CM;
    const w = (g.w - g.ml - g.mr - (g.gutter ?? 0) - gap * (n - 1)) / n;
    if (!eqCheck.input.checked) widthFields.forEach((f, i) => { if (i < n && !(parseFloat(f.input.value) > 0)) f.input.value = (w / CM).toFixed(2); });
    syncCols();
  });
  const { row: dirRow, sel: dirSel } = mkSelectRow(t("textDirection"), [["horizontal", t("dirHorizontal")], ["vertical", t("dirVertical")], ["rtl", t("dirRtl")]]);
  const mkCheckRow = mkCheck; // line numbering and the header/footer variant toggles
  // Page border: a uniform box around the page. Style "none" removes it; width is in points.
  const { row: pbRow, sel: pbStyleSel } = mkSelectRow(t("pageBorder"), [["none", t("none")], ["solid", t("bsSolid")], ["double", t("bsDouble")], ["dashed", t("bsDashed")], ["dotted", t("bsDotted")]]);
  const pbWidth = document.createElement("input");
  pbWidth.type = "number"; pbWidth.min = "0.5"; pbWidth.step = "0.5"; pbWidth.className = "docxedit-dialog-size";
  pbWidth.title = t("borderWidth"); pbWidth.setAttribute("aria-label", t("borderWidth"));
  const pbColor = document.createElement("input");
  pbColor.type = "color"; pbColor.title = t("borderColor"); pbColor.setAttribute("aria-label", t("borderColor"));
  pbRow.append(pbWidth, pbColor);
  const syncPb = () => { const on = pbStyleSel.value !== "none"; pbWidth.style.display = on ? "" : "none"; pbColor.style.display = on ? "" : "none"; };
  pbStyleSel.addEventListener("change", syncPb);
  // Page numbering: format (both formats) and, where supported, a restart "start at N".
  const { row: pnRow, sel: pnFmtSel } = mkSelectRow(t("pageNumberFormat"), [["", t("pnDefault")], ["decimal", "1, 2, 3"], ["lowerRoman", "i, ii, iii"], ["upperRoman", "I, II, III"], ["lowerLetter", "a, b, c"], ["upperLetter", "A, B, C"]]);
  const pnStart = document.createElement("input");
  pnStart.type = "number"; pnStart.min = "1"; pnStart.step = "1"; pnStart.className = "docxedit-dialog-size";
  pnStart.placeholder = t("pageNumberStartPh"); pnStart.title = t("pageNumberStart"); pnStart.setAttribute("aria-label", t("pageNumberStart"));
  if (caps.pageNumbering === "full") pnRow.append(pnStart);
  // Line numbering: on/off + interval + restart. odt offers continuous / each page; docx adds each section.
  const { row: lnRow, input: lnCheck } = mkCheckRow(t("lineNumbers"));
  const lnInterval = document.createElement("input");
  lnInterval.type = "number"; lnInterval.min = "1"; lnInterval.step = "1"; lnInterval.className = "docxedit-dialog-size";
  lnInterval.title = t("lineNumberInterval"); lnInterval.setAttribute("aria-label", t("lineNumberInterval"));
  const lnRestart = document.createElement("select");
  const lnOpts: [string, string][] = [["continuous", t("lnContinuous")], ["newPage", t("lnNewPage")]];
  if (caps.lineNumbering === "full") lnOpts.push(["newSection", t("lnNewSection")]);
  for (const [v, lbl] of lnOpts) lnRestart.add(new Option(lbl, v));
  lnRow.append(lnInterval, lnRestart);
  const syncLn = () => { const on = lnCheck.checked; lnInterval.style.display = on ? "" : "none"; lnRestart.style.display = on ? "" : "none"; };
  lnCheck.addEventListener("change", syncLn);
  // Page vertical alignment (docx only): top / centre / bottom / justified.
  const { row: vaRow, sel: vaSel } = mkSelectRow(t("pageVAlign"), [["top", t("vaTop")], ["center", t("vaCenter")], ["bottom", t("vaBottom")], ["both", t("vaJustify")]]);
  // Document-level header/footer variant toggles (apply to the whole document, not just one section).
  const { row: firstRow, input: firstCheck } = mkCheckRow(t("differentFirstPage"));
  const { row: evenRow, input: evenCheck } = mkCheckRow(t("differentEvenOdd"));
  const syncCustom = () => {
    const customSize = sizeSel.value === "custom";
    customRow.hidden = !customSize;
    orientRow.hidden = customSize; // custom width/height already imply the orientation
    marginCustomRow.hidden = marginSel.value !== "custom";
  };
  sizeSel.addEventListener("change", syncCustom);
  marginSel.addEventListener("change", syncCustom);
  const psCancel = document.createElement("button");
  psCancel.type = "button"; psCancel.className = "docxedit-menu-item"; psCancel.textContent = t("cancel");
  const psApply = document.createElement("button");
  psApply.type = "button"; psApply.className = "docxedit-menu-item docxedit-dialog-primary"; psApply.textContent = t("apply");
  const psActions = document.createElement("div");
  psActions.className = "docxedit-dialog-row docxedit-dialog-actions";
  psActions.append(psCancel, psApply);
  // Scrolls when taller than the screen (a phone); the title and buttons stay put.
  const psBody = document.createElement("div");
  psBody.className = "docxedit-pagesetup-body";
  psBody.append(
    sizeRow, customRow, orientRow, marginRow, marginCustomRow, ...(opts?.gutter ? [gutterRow] : []), ...(opts?.mirror ? [mirrorCheck.row] : []),
    mkHead(t("psLayout")), colRow, colOptRow, sepCheck.row, eqCheck.row, widthRow, ...(caps.sections ? [startRow] : []), ...(caps.verticalText ? [dirRow] : []), ...(caps.pageVAlign ? [vaRow] : []),
    mkHead(t("psHeadersNumbers")), ...(opts?.hfDistance ? [hfDistRow] : []), firstRow, evenRow, ...(caps.pageNumbering ? [pnRow] : []), ...(caps.lineNumbering ? [lnRow] : []), ...(opts?.noteFormat ? [fnRow, enRow] : []),
    mkHead(t("psLook")), pbRow, ...(opts?.pageColor ? [colorCheck.row] : []),
  );
  psPanel.append(psTitle, psBody, ...(caps.sections ? [applyRow] : []), psActions);
  scroll.appendChild(psOverlay);
  makeDialogAccessible(psOverlay);
  const closePageSetup = () => { psOverlay.hidden = true; };
  const openPageSetup = () => {
    const g = readSectionGeom(); // the section the caret is in (document geometry if none)
    const m = matchSize(g);
    sizeSel.value = m.key;
    orientSel.value = m.landscape ? "landscape" : "portrait";
    wIn.value = (g.w / CM).toFixed(2);
    hIn.value = (g.h / CM).toFixed(2);
    marginSel.value = matchMargins(g);
    mtIn.value = (g.mt / CM).toFixed(2);
    mrIn.value = (g.mr / CM).toFixed(2);
    mbIn.value = (g.mb / CM).toFixed(2);
    mlIn.value = (g.ml / CM).toFixed(2);
    colSel.value = String(g.cols && g.cols > 1 ? g.cols : 1);
    dirSel.value = g.vertical ? "vertical" : g.rtl ? "rtl" : "horizontal";
    const pb = g.pageBorder;
    pbStyleSel.value = pb ? pb.style : "none";
    pbWidth.value = pb ? String(Math.round(pb.widthPx * 0.75 * 2) / 2) : "1"; // px -> pt
    pbColor.value = pb ? `#${pb.color}` : "#000000";
    syncPb();
    pnFmtSel.value = g.pageNumFormat ?? "";
    pnStart.value = g.pageNumStart != null ? String(g.pageNumStart) : "";
    lnCheck.checked = !!g.lineNumbers;
    lnInterval.value = String(g.lineNumberInterval ?? 1);
    lnRestart.value = g.lineNumberRestart ?? "continuous";
    syncLn();
    vaSel.value = g.pageVAlign ?? "top";
    const n = g.cols && g.cols > 1 ? g.cols : 1;
    fGap.input.value = ((g.colGap ?? 36) / CM).toFixed(2);
    sepCheck.input.checked = !!g.colSep;
    eqCheck.input.checked = !(g.colWidths && g.colWidths.length === n);
    widthFields.forEach((f, i) => { f.input.value = g.colWidths?.[i] != null ? (g.colWidths[i]! / CM).toFixed(2) : ""; });
    syncCols();
    startSel.value = starts.includes(g.start ?? "nextPage") ? (g.start ?? "nextPage") : "nextPage";
    fGutter.input.value = ((g.gutter ?? 0) / CM).toFixed(2);
    mirrorCheck.input.checked = !!geometry.mirrorMargins;
    fHdr.input.value = ((g.hdrDist ?? 48) / CM).toFixed(2);
    fFtr.input.value = ((g.ftrDist ?? 48) / CM).toFixed(2);
    colorCheck.input.checked = !!geometry.pageColor;
    colorIn.value = `#${geometry.pageColor ?? "FFFFFF"}`.toLowerCase();
    colorIn.hidden = !geometry.pageColor;
    fnSel.value = geometry.noteFmt?.footnote ?? "decimal";
    enSel.value = geometry.noteFmt?.endnote ?? "decimal";
    applySel.value = "section";
    firstCheck.checked = !!geometry.titlePage; // document-level, not per-section
    evenCheck.checked = !!geometry.evenOdd;
    syncCustom();
    psOverlay.hidden = false;
  };
  const applyPageSetup = () => {
    const cur = readSectionGeom();
    let w = cur.w, h = cur.h;
    if (sizeSel.value === "custom") {
      const cw = parseFloat(wIn.value), ch = parseFloat(hIn.value);
      if (cw > 0) w = Math.round(cw * CM);
      if (ch > 0) h = Math.round(ch * CM);
    } else {
      [w, h] = PAGE_SIZES[sizeSel.value]!;
    }
    // For a preset size the orientation drives the swap; custom typed dims already imply it.
    if (sizeSel.value !== "custom" && (orientSel.value === "landscape") !== w > h) [w, h] = [h, w];
    let mt = cur.mt, mr = cur.mr, mb = cur.mb, ml = cur.ml;
    if (marginSel.value === "custom") {
      const cm = (v: string, fallback: number) => { const n = parseFloat(v); return n >= 0 ? Math.round(n * CM) : fallback; };
      mt = cm(mtIn.value, cur.mt); mr = cm(mrIn.value, cur.mr); mb = cm(mbIn.value, cur.mb); ml = cm(mlIn.value, cur.ml);
    } else {
      const p = MARGIN_PRESETS[marginSel.value]!;
      mt = p.top; mr = p.right; mb = p.bottom; ml = p.left;
    }
    const c = parseInt(colSel.value, 10) || 1;
    const cmOr = (v: string, fallback: number | undefined) => { const x = parseFloat(v); return x >= 0 ? Math.round(x * CM) : fallback; };
    const gap = cmOr(fGap.input.value, cur.colGap ?? 36) ?? 36;
    const g: SecGeom = { w, h, mt, mr, mb, ml, cols: c > 1 ? c : undefined, colGap: c > 1 ? gap : undefined };
    if (c > 1 && opts?.colSep && sepCheck.input.checked) g.colSep = true;
    if (c > 1 && opts?.colWidths && !eqCheck.input.checked) {
      // Fit the typed widths to the text width, keeping their proportions.
      const typed = widthFields.slice(0, c).map((f) => Math.max(0.5 * CM, (parseFloat(f.input.value) || 0) * CM));
      const avail = w - ml - mr - (opts.gutter ? cmOr(fGutter.input.value, 0) ?? 0 : cur.gutter ?? 0) - gap * (c - 1);
      const sum = typed.reduce((a, b) => a + b, 0);
      if (avail > 0 && sum > 0) {
        g.colWidths = typed.map((x) => Math.round((x * avail) / sum));
        g.colSpaces = Array.from({ length: c - 1 }, () => gap);
      }
    }
    if (caps.sections) { const st = startSel.value as SectionStart; g.start = st !== "nextPage" ? st : undefined; }
    else g.start = cur.start;
    if (opts?.gutter) { const gu = cmOr(fGutter.input.value, 0); g.gutter = gu ? gu : undefined; } else g.gutter = cur.gutter;
    if (opts?.hfDistance) { g.hdrDist = cmOr(fHdr.input.value, cur.hdrDist); g.ftrDist = cmOr(fFtr.input.value, cur.ftrDist); }
    else { g.hdrDist = cur.hdrDist; g.ftrDist = cur.ftrDist; }
    if (caps.verticalText) { g.vertical = dirSel.value === "vertical" || undefined; g.rtl = dirSel.value === "rtl" || undefined; }
    if (pbStyleSel.value !== "none") {
      const widthPt = Math.max(0.5, parseFloat(pbWidth.value) || 1);
      g.pageBorder = { style: pbStyleSel.value, widthPx: Math.max(1, Math.round(widthPt / 0.75)), color: pbColor.value.replace(/^#/, "").toUpperCase(), spacePt: cur.pageBorder?.spacePt };
    }
    if (caps.pageNumbering) {
      g.pageNumFormat = pnFmtSel.value || undefined;
      if (caps.pageNumbering === "full") { const sn = parseInt(pnStart.value, 10); g.pageNumStart = Number.isFinite(sn) && sn >= 1 ? sn : undefined; }
    }
    if (caps.lineNumbering && lnCheck.checked) {
      g.lineNumbers = true;
      const iv = parseInt(lnInterval.value, 10);
      g.lineNumberInterval = Number.isFinite(iv) && iv > 1 ? iv : undefined;
      g.lineNumberRestart = (lnRestart.value as SecGeom["lineNumberRestart"]) || undefined;
      g.lineNumberStart = cur.lineNumberStart; // round-trip the (UI-less) start
    }
    if (caps.pageVAlign) g.pageVAlign = vaSel.value !== "top" ? (vaSel.value as SecGeom["pageVAlign"]) : undefined;
    // This section, a new section from the caret's paragraph on, or every section.
    if (applySel.value === "all" && caps.sections) writeAllSectionGeoms(g);
    else {
      if (applySel.value === "forward" && caps.sections) { insertSectionBreak("nextPage", true); g.start = undefined; }
      writeSectionGeom(g);
    }
    // Document-wide options.
    let docChanged = false;
    const setDoc = <K extends keyof PageGeometry>(k: K, v: PageGeometry[K]) => { if (JSON.stringify(geometry[k]) !== JSON.stringify(v)) { geometry[k] = v; docChanged = true; } };
    if (opts?.mirror) setDoc("mirrorMargins", mirrorCheck.input.checked || undefined);
    if (opts?.pageColor) setDoc("pageColor", colorCheck.input.checked ? colorIn.value.replace(/^#/, "").toUpperCase() : undefined);
    if (opts?.noteFormat) {
      // Explicit once changed, so a writer can tell "back to 1, 2, 3" from "not set".
      if (fnSel.value !== (geometry.noteFmt?.footnote ?? "decimal") || enSel.value !== (geometry.noteFmt?.endnote ?? "decimal")) setDoc("noteFmt", { footnote: fnSel.value, endnote: enSel.value });
    }
    if (docChanged) { markGeometryDirty(); applyGeometry(); }
    // Document-level header/footer variants: only act on a change (so existing bands are kept).
    if (!!geometry.titlePage !== firstCheck.checked) toggleHFVariant("first", firstCheck.checked);
    if (!!geometry.evenOdd !== evenCheck.checked) toggleHFVariant("even", evenCheck.checked);
    reflow();
    applyZoom();
    mark();
    closePageSetup();
  };
  psApply.addEventListener("click", applyPageSetup);
  psCancel.addEventListener("click", closePageSetup);
  psOverlay.addEventListener("click", (e) => { if (e.target === psOverlay) closePageSetup(); });
  psOverlay.addEventListener("keydown", (e) => { if (e.key === "Escape") { e.preventDefault(); closePageSetup(); } });
  const pageSetupBtn = document.createElement("button");
  pageSetupBtn.type = "button";
  pageSetupBtn.className = "docxedit-pagesetup-btn";
  pageSetupBtn.title = t("pageSetup");
  pageSetupBtn.setAttribute("aria-label", t("pageSetup"));
  pageSetupBtn.innerHTML = `<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.3"><rect x="3" y="1.5" width="10" height="13" rx="1"/><path d="M5 5h6M5 8h6M5 11h4"/></svg>`;
  pageSetupBtn.addEventListener("click", openPageSetup);

  // Insert a break: a section break of a chosen type, or a column break. A small dialog like Page
  // setup, opened from the bottom bar's section-break button (and the Insert menu).
  let sectionBreakBtn: HTMLButtonElement | null = null;
  if (caps.sections) {
    const bOverlay = document.createElement("div");
    bOverlay.className = "docxedit-dialog-overlay";
    bOverlay.hidden = true;
    const bPanel = document.createElement("div");
    bPanel.className = "docxedit-dialog docxedit-breakdlg";
    bOverlay.appendChild(bPanel);
    const bTitle = document.createElement("div");
    bTitle.className = "docxedit-dialog-title";
    bTitle.textContent = t("insertBreak");
    const group = document.createElement("div");
    group.className = "docxedit-breakdlg-list";
    group.setAttribute("role", "radiogroup");
    group.setAttribute("aria-label", t("insertBreak"));
    const kinds: [string, string][] = starts.map((k) => [k, START_LABELS[k]] as [string, string]);
    if (opts?.columnBreak) kinds.push(["column", t("columnBreak")]);
    const radios = kinds.map(([v, label]) => {
      const row = document.createElement("label");
      row.className = "docxedit-dialog-row docxedit-pagesetup-check";
      const input = document.createElement("input");
      input.type = "radio";
      input.name = "docxedit-break-kind";
      input.value = v;
      const span = document.createElement("span");
      span.textContent = v === "column" ? label : `${t("sectionBreak")}: ${label}`;
      row.append(input, span);
      group.appendChild(row);
      return input;
    });
    const bCancel = document.createElement("button");
    bCancel.type = "button"; bCancel.className = "docxedit-menu-item"; bCancel.textContent = t("cancel");
    const bOk = document.createElement("button");
    bOk.type = "button"; bOk.className = "docxedit-menu-item docxedit-dialog-primary"; bOk.textContent = t("insert");
    const bActions = document.createElement("div");
    bActions.className = "docxedit-dialog-row docxedit-dialog-actions";
    bActions.append(bCancel, bOk);
    bPanel.append(bTitle, group, bActions);
    scroll.appendChild(bOverlay);
    makeDialogAccessible(bOverlay);
    let saved: Range | null = null;
    const closeBreak = () => { bOverlay.hidden = true; };
    const insertColumnBreak = (): void => {
      const sel = window.getSelection();
      const r = saved ?? (sel && sel.rangeCount ? sel.getRangeAt(0) : null);
      if (!r || !page.contains(r.startContainer)) return;
      r.deleteContents();
      const tmp = document.createElement("div");
      tmp.innerHTML = columnBreakHtml();
      const el = tmp.firstChild as HTMLElement;
      r.insertNode(el);
      r.setStartAfter(el);
      r.collapse(true);
      sel?.removeAllRanges();
      sel?.addRange(r);
    };
    bOk.addEventListener("click", () => {
      const v = radios.find((r) => r.checked)?.value ?? "nextPage";
      closeBreak();
      if (saved) { const sel = window.getSelection(); sel?.removeAllRanges(); sel?.addRange(saved); }
      if (v === "column") insertColumnBreak();
      else insertSectionBreak(v as SectionStart);
      reflow();
      applyZoom();
      mark();
    });
    bCancel.addEventListener("click", closeBreak);
    bOverlay.addEventListener("click", (e) => { if (e.target === bOverlay) closeBreak(); });
    bOverlay.addEventListener("keydown", (e) => {
      if (e.key === "Escape") { e.preventDefault(); closeBreak(); }
      else if (e.key === "Enter" && (e.target as HTMLElement).tagName === "INPUT") { e.preventDefault(); bOk.click(); }
    });
    sectionBreakBtn = document.createElement("button");
    sectionBreakBtn.type = "button";
    sectionBreakBtn.className = "docxedit-pagesetup-btn docxedit-sectionbreak-btn";
    sectionBreakBtn.title = t("insertSectionBreak");
    sectionBreakBtn.setAttribute("aria-label", t("insertSectionBreak"));
    sectionBreakBtn.setAttribute("aria-haspopup", "dialog");
    sectionBreakBtn.innerHTML = `<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.3"><rect x="3" y="1.5" width="10" height="5" rx="1"/><rect x="3" y="9.5" width="10" height="5" rx="1"/><path d="M1 8h2M5 8h2M9 8h2M13 8h2" stroke-dasharray="0"/></svg>`;
    sectionBreakBtn.addEventListener("click", () => {
      const sel = window.getSelection();
      saved = sel && sel.rangeCount && page.contains(sel.getRangeAt(0).startContainer) ? sel.getRangeAt(0).cloneRange() : null;
      radios[0]!.checked = true;
      bOverlay.hidden = false;
      radios[0]!.focus();
    });
  }

  // Two-finger pinch zooms the pages about the point between the fingers. The scroller claims
  // the gesture (touch-action), so the browser never zooms the whole page and the host's UI.
  let pinch: { dist: number; zoom: number } | null = null;
  let pinchRaf = 0;
  let pinchTo = 1;
  let pinchAt = { x: 0, y: 0 };
  const touchDist = (e: TouchEvent): number => Math.hypot(e.touches[0]!.clientX - e.touches[1]!.clientX, e.touches[0]!.clientY - e.touches[1]!.clientY) || 1;
  scroll.style.touchAction = "pan-x pan-y";
  scroll.addEventListener("touchstart", (e) => { pinch = e.touches.length === 2 ? { dist: touchDist(e), zoom: effectiveZoom() } : null; }, { passive: true });
  scroll.addEventListener("touchmove", (e) => {
    if (!pinch || e.touches.length !== 2) return;
    if (e.cancelable) e.preventDefault();
    pinchTo = pinch.zoom * (touchDist(e) / pinch.dist);
    pinchAt = { x: (e.touches[0]!.clientX + e.touches[1]!.clientX) / 2, y: (e.touches[0]!.clientY + e.touches[1]!.clientY) / 2 };
    if (!pinchRaf) pinchRaf = requestAnimationFrame(() => { pinchRaf = 0; setZoom(pinchTo, pinchAt); });
  }, { passive: false });
  const endPinch = (e: TouchEvent): void => { if (e.touches.length < 2) pinch = null; };
  scroll.addEventListener("touchend", endPinch, { passive: true });
  scroll.addEventListener("touchcancel", endPinch, { passive: true });

  const teardown = () => {
    document.removeEventListener("selectionchange", onSelForRuler);
    window.clearTimeout(rulerSyncTimer);
  };
  return { applyZoom, effectiveZoom, setZoom, zoomSlider, zoomLabel, pageSetupBtn, sectionBreakBtn, teardown };
}
