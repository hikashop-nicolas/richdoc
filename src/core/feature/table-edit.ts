// Table editing, Google-Docs style: hovering a table shows a row handle on its left and a
// column handle on top (a drag grip + a "+" menu to insert/delete), and a per-cell menu
// button for merge/split. Dragging a grip reorders the row/column. Every structural change
// edits the DOM and drops the per-format skeleton (data-*-xml) so the adapter rebuilds the
// table from the DOM on save (reusing the preserved tblPr/tblGrid/tcPr / cell styles).
import { t } from "../i18n";
import { applyCaption, captionAfter, captionText, topBlock } from "./caption";
import { askText, colorChooser, fitX, setupPopovers } from "./popover";

export interface TableEditDeps {
  wrap: HTMLElement;
  scroll: HTMLElement;
  mark: () => void;
  scheduleReflow: () => void;
  /** The format saves a table's width, alignment and indent (the properties popover). */
  tableProps?: boolean;
}

const GRIP =
  '<svg width="10" height="14" viewBox="0 0 10 14" fill="currentColor" aria-hidden="true">' +
  '<circle cx="3" cy="3" r="1.2"/><circle cx="7" cy="3" r="1.2"/><circle cx="3" cy="7" r="1.2"/><circle cx="7" cy="7" r="1.2"/><circle cx="3" cy="11" r="1.2"/><circle cx="7" cy="11" r="1.2"/></svg>';
const PLUS =
  '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true"><path d="M8 3v10M3 8h10"/></svg>';
// The table bar's icons (16 px, drawn in the text colour).
const ic = (body: string) => `<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${body}</svg>`;
const valign = (y: number) => ic(`<rect x="2" y="2" width="12" height="12" rx="1.5"/><path d="M5 ${y}h6M5 ${y + 2.2}h6"/>`);
export const TABLE_ICONS = {
  insert: ic('<rect x="1.5" y="1.5" width="9" height="9" rx="1"/><path d="M1.5 6h9M6 1.5v9M12.5 9.5v5M10 12h5"/>'),
  remove: ic('<path d="M2.5 4.5h11M6 4.5V3h4v1.5M4 4.5l.8 9h6.4l.8-9M6.75 7v4.5M9.25 7v4.5"/>'),
  merge: ic('<rect x="1.5" y="3" width="13" height="10" rx="1"/><path d="M8 3v2.5M8 10.5V13M3.5 8h3M5.5 6.5 7 8l-1.5 1.5M12.5 8h-3M10.5 6.5 9 8l1.5 1.5"/>'),
  shade: ic('<path d="M3 8 7.5 3.5l4.5 4.5-4.5 4.5z"/><path d="M5.5 1.5 7.5 3.5"/><path d="M13.5 9.5s1.2 1.5 1.2 2.3a1.2 1.2 0 0 1-2.4 0c0-.8 1.2-2.3 1.2-2.3z" fill="currentColor" stroke="none"/>'),
  vtop: valign(4.5),
  vmiddle: valign(6.9),
  vbottom: valign(9.3),
  header: ic('<rect x="1.5" y="2.5" width="13" height="11" rx="1"/><path d="M1.5 6.5h13M6 6.5v7M10.5 6.5v7"/><path d="M2 3h12v3H2z" fill="currentColor" stroke="none"/>'),
  borders: ic('<rect x="2" y="2" width="12" height="12"/><path d="M8 2v12M2 8h12" stroke-dasharray="1.4 1.6"/>'),
  caption: ic('<rect x="2.5" y="2" width="11" height="7" rx="1"/><path d="M5 12h6M4 14.5h8"/>'),
  props: ic('<rect x="1.5" y="3" width="13" height="10" rx="1"/><path d="M1.5 6.5h13M6 6.5V13"/><path d="M9 9.5h3.5M9 11.5h2"/>'),
  aleft: ic('<path d="M2 2v12"/><rect x="4" y="5" width="8" height="6" rx="1"/>'),
  acenter: ic('<path d="M8 2v3M8 11v3"/><rect x="4" y="5" width="8" height="6" rx="1"/>'),
  aright: ic('<path d="M14 2v12"/><rect x="4" y="5" width="8" height="6" rx="1"/>'),
};

export function setupTableEdit(deps: TableEditDeps) {
  const { wrap, scroll, mark, scheduleReflow, tableProps } = deps;

  let curTable: HTMLTableElement | null = null;
  let curCell: HTMLTableCellElement | null = null;
  let menuOpen = false;

  // Multi-cell selection (drag across cells). Cell-menu operations act on the whole
  // selection when one exists, otherwise on the single hovered cell.
  const selected = new Set<HTMLTableCellElement>();
  let selAnchor: HTMLTableCellElement | null = null;
  let selDragging = false;
  const targets = (): HTMLTableCellElement[] => (selected.size ? [...selected] : curCell ? [curCell] : []);
  const clearSelection = (): void => {
    for (const c of selected) c.classList.remove("rdoc-sel");
    selected.clear();
  };

  // An editor table's cell holds an editable div; a plain table's cell (.doc) is edited in
  // place and copies a neighbour's border and padding.
  const newCell = (table?: HTMLTableElement | null): HTMLTableCellElement => {
    const td = document.createElement("td");
    if (table && !table.querySelector(".docx-cell")) {
      const ref = table.querySelector<HTMLTableCellElement>("td, th");
      if (ref) {
        for (const k of ["border", "padding"]) {
          const v = ref.style.getPropertyValue(k);
          if (v) td.style.setProperty(k, v);
        }
      }
      td.innerHTML = "<br>";
      return td;
    }
    const div = document.createElement("div");
    div.className = "docx-cell";
    div.contentEditable = "true";
    div.innerHTML = "<br>";
    td.appendChild(div);
    return td;
  };
  const bodyOf = (td: HTMLTableCellElement): HTMLElement => td.querySelector<HTMLElement>(":scope > .docx-cell") ?? td;
  const dirty = (table: HTMLTableElement): void => {
    table.removeAttribute("data-docx-xml");
    table.removeAttribute("data-odt-xml");
    mark();
    scheduleReflow();
  };

  // --- Grid layout (each cell placed in every grid cell it spans) ----------------------
  type Pos = { row: number; col: number; rowspan: number; colspan: number };
  const computeGrid = (table: HTMLTableElement): { pos: Map<HTMLTableCellElement, Pos>; at: (HTMLTableCellElement | undefined)[][] } => {
    const pos = new Map<HTMLTableCellElement, Pos>();
    const at: (HTMLTableCellElement | undefined)[][] = Array.from(table.rows, () => []);
    Array.from(table.rows).forEach((tr, r) => {
      let col = 0;
      for (const td of Array.from(tr.cells)) {
        while (at[r][col]) col++;
        const cs = td.colSpan || 1;
        const rs = td.rowSpan || 1;
        pos.set(td, { row: r, col, rowspan: rs, colspan: cs });
        for (let dr = 0; dr < rs; dr++) for (let dc = 0; dc < cs; dc++) if (at[r + dr]) at[r + dr][col + dc] = td;
        col += cs;
      }
    });
    return { pos, at };
  };
  // Column widths live in a <colgroup> (one <col> per grid column, px width). Creating it is
  // the signal that the table was resized, so the adapters only rewrite the grid then.
  const gridColCount = (table: HTMLTableElement): number => {
    let n = 0;
    for (const p of computeGrid(table).pos.values()) n = Math.max(n, p.col + p.colspan);
    return n;
  };
  const measureGridCols = (table: HTMLTableElement): number[] => {
    const { pos } = computeGrid(table);
    const n = gridColCount(table);
    const w = new Array(n).fill(0);
    for (const [td, p] of pos) if (p.colspan === 1) w[p.col] = Math.max(w[p.col], td.getBoundingClientRect().width);
    const known = w.filter((x) => x > 0);
    const avg = known.length ? known.reduce((a, b) => a + b, 0) / known.length : 64;
    return w.map((x) => Math.round(x || avg));
  };
  const ensureColgroup = (table: HTMLTableElement): HTMLElement => {
    const n = gridColCount(table);
    let cg = table.querySelector(":scope > colgroup") as HTMLElement | null;
    if (cg && cg.children.length === n) return cg;
    const widths = measureGridCols(table);
    if (cg) cg.remove();
    cg = document.createElement("colgroup");
    for (const wpx of widths) {
      const col = document.createElement("col");
      col.style.width = `${wpx}px`;
      cg.appendChild(col);
    }
    table.insertBefore(cg, table.firstChild);
    // The widths shown from the file give way to the colgroup, which now owns them.
    table.style.removeProperty("width");
    table.style.removeProperty("table-layout");
    for (const cell of Array.from(table.rows).flatMap((r) => Array.from(r.cells))) cell.style.removeProperty("width");
    return cg;
  };
  const moveContent = (src: HTMLTableCellElement, dst: HTMLTableCellElement): void => {
    const sd = bodyOf(src);
    const dd = bodyOf(dst);
    if ((sd.textContent ?? "").trim()) for (const n of Array.from(sd.childNodes)) dd.appendChild(n);
  };
  // The rectangle of grid cells spanned by two corner cells, grown to fully enclose any
  // merged cell that straddles the edge (so the selection is always a clean rectangle).
  const selectRect = (table: HTMLTableElement, a: HTMLTableCellElement, b: HTMLTableCellElement): HTMLTableCellElement[] => {
    const { pos } = computeGrid(table);
    const pa = pos.get(a);
    const pb = pos.get(b);
    if (!pa || !pb) return [];
    let r1 = Math.min(pa.row, pb.row);
    let r2 = Math.max(pa.row + pa.rowspan - 1, pb.row + pb.rowspan - 1);
    let c1 = Math.min(pa.col, pb.col);
    let c2 = Math.max(pa.col + pa.colspan - 1, pb.col + pb.colspan - 1);
    const overlaps = (p: { row: number; col: number; rowspan: number; colspan: number }): boolean =>
      p.row <= r2 && p.row + p.rowspan - 1 >= r1 && p.col <= c2 && p.col + p.colspan - 1 >= c1;
    for (let changed = true; changed; ) {
      changed = false;
      for (const p of pos.values()) {
        if (!overlaps(p)) continue;
        if (p.row < r1) (r1 = p.row), (changed = true);
        if (p.row + p.rowspan - 1 > r2) (r2 = p.row + p.rowspan - 1), (changed = true);
        if (p.col < c1) (c1 = p.col), (changed = true);
        if (p.col + p.colspan - 1 > c2) (c2 = p.col + p.colspan - 1), (changed = true);
      }
    }
    const out: HTMLTableCellElement[] = [];
    for (const [td, p] of pos) if (overlaps(p)) out.push(td);
    return out;
  };
  const mergeSelection = (): void => {
    if (!curTable || selected.size < 2) return;
    const table = curTable;
    const { pos } = computeGrid(table);
    let r1 = Infinity, r2 = -1, c1 = Infinity, c2 = -1;
    for (const td of selected) {
      const p = pos.get(td);
      if (!p) continue;
      r1 = Math.min(r1, p.row);
      r2 = Math.max(r2, p.row + p.rowspan - 1);
      c1 = Math.min(c1, p.col);
      c2 = Math.max(c2, p.col + p.colspan - 1);
    }
    let keep: HTMLTableCellElement | null = null;
    for (const td of selected) {
      const p = pos.get(td);
      if (p && p.row === r1 && p.col === c1) (keep = td);
    }
    if (!keep) return;
    keep.colSpan = c2 - c1 + 1;
    keep.rowSpan = r2 - r1 + 1;
    for (const td of selected) if (td !== keep) (moveContent(td, keep), td.remove());
    clearSelection();
    curCell = keep;
    dirty(table);
  };

  // Add / edit / clear the caption paragraph that sits just after the current table.
  const editTableCaption = async (): Promise<void> => {
    if (!curTable) return;
    const root = curTable.closest<HTMLElement>('[contenteditable="true"]') ?? curTable.closest<HTMLElement>(".docxedit-doc, .docx-cell");
    const block = root ? topBlock(curTable, root) : null;
    if (!block) return;
    const existing = captionAfter(block, "table");
    const v = await askText(wrap, { label: t("captionPrompt"), value: existing ? captionText(existing) : "", okLabel: t("apply"), cancelLabel: t("cancel"), anchor: captionBtn.getBoundingClientRect() });
    if (v === null || !block.isConnected) return;
    applyCaption(block, "table", v);
    mark();
    scheduleReflow();
  };

  // --- Structural operations (act on curCell / curTable) -------------------------------
  // Each works on the grid, so merged cells grow or shrink instead of breaking the table.
  const insertRow = (below: boolean): void => {
    if (!curTable || !curCell) return;
    const table = curTable;
    const { pos, at } = computeGrid(table);
    const p = pos.get(curCell);
    if (!p) return;
    const r = below ? p.row + p.rowspan - 1 : p.row;
    const nr = document.createElement("tr");
    const seen = new Set<HTMLTableCellElement>();
    for (const x of at[r] ?? []) {
      if (!x || seen.has(x)) continue;
      seen.add(x);
      const q = pos.get(x)!;
      if (below ? q.row + q.rowspan - 1 > r : q.row < r) { x.rowSpan = q.rowspan + 1; continue; } // a merge across the new row grows
      const td = newCell(table);
      if (q.colspan > 1) td.colSpan = q.colspan;
      copyBorders(x, td);
      nr.appendChild(td);
    }
    const ref = table.rows[r]!;
    ref.parentElement?.insertBefore(nr, below ? ref.nextSibling : ref);
    dirty(table);
  };
  const insertCol = (right: boolean): void => {
    if (!curTable || !curCell) return;
    const table = curTable;
    const { pos, at } = computeGrid(table);
    const p = pos.get(curCell);
    if (!p) return;
    const c = right ? p.col + p.colspan - 1 : p.col;
    const seen = new Set<HTMLTableCellElement>();
    at.forEach((row, rr) => {
      const x = row[c];
      if (!x || seen.has(x)) return;
      seen.add(x);
      const q = pos.get(x)!;
      if (right ? q.col + q.colspan - 1 > c : q.col < c) { x.colSpan = q.colspan + 1; return; } // a merge across the new column grows
      if (q.row !== rr) return;
      const td = newCell(table);
      if (q.rowspan > 1) td.rowSpan = q.rowspan;
      copyBorders(x, td);
      x.parentElement?.insertBefore(td, right ? x.nextSibling : x);
    });
    const cg = table.querySelector(":scope > colgroup");
    if (cg && cg.children[c]) {
      const col = document.createElement("col");
      col.style.width = (cg.children[c] as HTMLElement).style.width;
      cg.insertBefore(col, right ? cg.children[c]!.nextSibling : cg.children[c]!);
    }
    dirty(table);
  };
  // A new cell takes its neighbour's borders, so an inserted row or column looks like the rest.
  const copyBorders = (src: HTMLTableCellElement, dst: HTMLTableCellElement): void => {
    if (!src.classList.contains("rdoc-bordered") && !SIDES.some((k) => src.hasAttribute(`data-rdoc-b${k}`))) return;
    for (const k of SIDES) {
      const v = src.getAttribute(`data-rdoc-b${k}`);
      if (v) dst.setAttribute(`data-rdoc-b${k}`, v);
    }
    paintBorders(dst);
  };
  // The cell the caret goes to after its own cell was removed.
  const caretTo = (table: HTMLTableElement, row: number, col: number): void => {
    const { at } = computeGrid(table);
    const r = Math.max(0, Math.min(row, at.length - 1));
    const td = at[r]?.[Math.max(0, Math.min(col, (at[r]?.length ?? 1) - 1))];
    if (td) placeCaret(bodyOf(td));
  };
  const deleteRow = (): void => {
    if (!curTable || !curCell) return;
    const table = curTable;
    const { pos, at } = computeGrid(table);
    const p = pos.get(curCell);
    if (!p) return;
    if (table.rows.length <= 1) return deleteTable();
    const r = p.row;
    const tr = table.rows[r]!;
    const next = table.rows[r + 1];
    const seen = new Set<HTMLTableCellElement>();
    for (const x of at[r] ?? []) {
      if (!x || seen.has(x)) continue;
      seen.add(x);
      const q = pos.get(x)!;
      if (q.rowspan <= 1) continue;
      if (q.row < r) { x.rowSpan = q.rowspan - 1; continue; }
      // A merge starting here moves down to the next row, one row shorter.
      if (!next) continue;
      x.rowSpan = q.rowspan - 1;
      const after = Array.from(next.cells).find((c) => (pos.get(c)?.col ?? 0) > q.col) ?? null;
      next.insertBefore(x, after);
    }
    tr.remove();
    hideHandles();
    dirty(table);
    caretTo(table, r, p.col);
  };
  const deleteCol = (): void => {
    if (!curTable || !curCell) return;
    const table = curTable;
    const { pos, at } = computeGrid(table);
    const p = pos.get(curCell);
    if (!p) return;
    if (gridColCount(table) <= 1) return deleteTable();
    const c = p.col;
    const seen = new Set<HTMLTableCellElement>();
    for (const row of at) {
      const x = row[c];
      if (!x || seen.has(x)) continue;
      seen.add(x);
      const q = pos.get(x)!;
      if (q.colspan > 1) x.colSpan = q.colspan - 1;
      else x.remove();
    }
    table.querySelector(":scope > colgroup")?.children[c]?.remove();
    hideHandles();
    dirty(table);
    caretTo(table, p.row, c);
  };
  // Remove the table; the caret goes to the paragraph after it (one is made when none follows).
  const deleteTable = (): void => {
    if (!curTable) return;
    const table = curTable;
    let next = table.nextElementSibling as HTMLElement | null;
    if (!next || next.isContentEditable === false || /^(TABLE|UL|OL)$/.test(next.tagName)) {
      next = document.createElement("p");
      next.innerHTML = "<br>";
      table.after(next);
    }
    table.remove();
    hideHandles();
    clearSelection();
    mark();
    scheduleReflow();
    placeCaret(next);
  };
  // A rows x cols table inside the caret's cell, after the caret's paragraph there.
  const insertNestedTable = (rows = 2, cols = 2): void => {
    if (!curCell) return;
    const host = curCell.querySelector<HTMLElement>(":scope > .docx-cell") ?? curCell;
    // Loose inline content becomes a paragraph, so the table sits between blocks.
    if (Array.from(host.childNodes).some((n) => n.nodeType === 3 ? !!n.textContent?.trim() : /^(SPAN|A|B|I|U|S|BR|STRONG|EM|SUP|SUB|IMG)$/.test((n as Element).tagName))) {
      const p = document.createElement("p");
      while (host.firstChild && !(host.firstChild.nodeType === 1 && /^(P|H[1-6]|TABLE|UL|OL|DIV)$/.test((host.firstChild as Element).tagName))) p.appendChild(host.firstChild);
      if (!p.childNodes.length || (p.childNodes.length === 1 && p.firstChild!.nodeName === "BR")) p.innerHTML = "<br>";
      host.insertBefore(p, host.firstChild);
    }
    const sel = window.getSelection();
    let at: Node | null = sel && sel.rangeCount ? sel.getRangeAt(0).startContainer : null;
    while (at && at.parentNode !== host) at = at.parentNode;
    const avail = Math.max(60, host.clientWidth - 8);
    const table = document.createElement("table");
    table.className = "docx-table";
    table.contentEditable = "false";
    const colgroup = document.createElement("colgroup");
    for (let c = 0; c < cols; c++) { const col = document.createElement("col"); col.style.width = `${Math.floor(avail / cols)}px`; colgroup.appendChild(col); }
    table.appendChild(colgroup);
    for (let r = 0; r < rows; r++) {
      const tr = table.insertRow();
      for (let c = 0; c < cols; c++) {
        const div = document.createElement("div");
        div.className = "docx-cell";
        div.contentEditable = "true";
        div.innerHTML = "<br>";
        tr.insertCell().appendChild(div);
      }
    }
    host.insertBefore(table, at ? at.nextSibling : null);
    // A cell ends with a paragraph (Word requires one after a nested table).
    if (!table.nextElementSibling) { const p = document.createElement("p"); p.innerHTML = "<br>"; table.after(p); }
    for (let t2: HTMLTableElement | null = curTable; t2; t2 = t2.parentElement?.closest("table") ?? null) { t2.removeAttribute("data-docx-xml"); t2.removeAttribute("data-odt-xml"); }
    mark();
    scheduleReflow();
    placeCaret(table.querySelector<HTMLElement>(".docx-cell")!);
  };
  const placeCaret = (el: HTMLElement): void => {
    const sel = window.getSelection();
    if (!sel) return;
    const r = document.createRange();
    r.selectNodeContents(el);
    r.collapse(true);
    (el.closest<HTMLElement>('[contenteditable="true"]') ?? el).focus?.({ preventScroll: true });
    sel.removeAllRanges();
    sel.addRange(r);
  };
  const mergeRight = (): void => {
    if (!curTable || !curCell) return;
    const { pos, at } = computeGrid(curTable);
    const p = pos.get(curCell);
    const right = p ? at[p.row]?.[p.col + p.colspan] : undefined;
    const rp = right && pos.get(right);
    if (!p || !right || right === curCell || !rp || rp.row !== p.row || rp.rowspan !== p.rowspan) return;
    curCell.colSpan = p.colspan + rp.colspan;
    moveContent(right, curCell);
    right.remove();
    dirty(curTable);
  };
  const mergeDown = (): void => {
    if (!curTable || !curCell) return;
    const { pos, at } = computeGrid(curTable);
    const p = pos.get(curCell);
    const below = p ? at[p.row + p.rowspan]?.[p.col] : undefined;
    const bp = below && pos.get(below);
    if (!p || !below || !bp || bp.col !== p.col || bp.colspan !== p.colspan) return;
    curCell.rowSpan = p.rowspan + bp.rowspan;
    moveContent(below, curCell);
    below.remove();
    dirty(curTable);
  };
  const splitCell = (): void => {
    if (!curTable || !curCell) return;
    const { pos } = computeGrid(curTable);
    const p = pos.get(curCell);
    if (!p || (p.colspan <= 1 && p.rowspan <= 1)) return;
    const { colspan: cs, rowspan: rs, col, row } = p;
    curCell.colSpan = 1;
    curCell.rowSpan = 1;
    for (let k = 1; k < cs; k++) curCell.parentElement?.insertBefore(newCell(curTable), curCell.nextSibling);
    const rows = Array.from(curTable.rows);
    for (let dr = 1; dr < rs; dr++) {
      const tr = rows[row + dr];
      if (!tr) continue;
      const ref = Array.from(tr.cells).find((td) => (pos.get(td)?.col ?? 0) >= col) ?? null;
      for (let k = 0; k < cs; k++) tr.insertBefore(newCell(curTable), ref);
    }
    dirty(curTable);
  };
  const moveRow = (table: HTMLTableElement, from: number, to: number): void => {
    const rows = Array.from(table.rows);
    const src = rows[from];
    const tgt = rows[to];
    if (!src || !tgt || src === tgt) return;
    if (to > from) tgt.after(src);
    else tgt.before(src);
    dirty(table);
  };
  const moveCol = (table: HTMLTableElement, from: number, to: number): void => {
    if (from === to) return;
    for (const tr of Array.from(table.rows)) {
      const cells = Array.from(tr.cells);
      const src = cells[from];
      const tgt = cells[to];
      if (!src || !tgt) continue;
      if (to > from) tgt.after(src);
      else tgt.before(src);
    }
    dirty(table);
  };

  // --- Floating controls ----------------------------------------------------------------
  const mkHandle = (cls: string, title: string, onPlus: () => void, onDrag: (e: PointerEvent) => void): HTMLElement => {
    const h = document.createElement("div");
    h.className = `docxedit-th ${cls}`;
    h.hidden = true;
    const grip = document.createElement("span");
    grip.className = "docxedit-th-grip";
    grip.innerHTML = GRIP;
    grip.title = title;
    grip.addEventListener("pointerdown", onDrag);
    const add = document.createElement("button");
    add.type = "button";
    add.className = "docxedit-th-add";
    add.innerHTML = PLUS;
    add.title = title;
    add.addEventListener("mousedown", (e) => e.preventDefault());
    add.addEventListener("click", (e) => {
      e.stopPropagation();
      onPlus();
    });
    h.append(grip, add);
    return h;
  };

  const menu = document.createElement("div");
  menu.className = "docxedit-menu";
  menu.hidden = true;
  const showMenu = (anchor: HTMLElement, items: { label: string; fn: () => void }[]): void => {
    menu.innerHTML = "";
    for (const it of items) {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "docxedit-menu-item";
      b.textContent = it.label;
      b.addEventListener("mousedown", (e) => e.preventDefault());
      b.addEventListener("click", (e) => {
        e.stopPropagation();
        it.fn();
        closeMenu();
        hideHandles();
      });
      menu.appendChild(b);
    }
    const ar = anchor.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    menu.hidden = false;
    menu.style.left = `${ar.left - wr.left}px`;
    menu.style.top = `${ar.bottom - wr.top + 2}px`;
    menuOpen = true;
  };
  function closeMenu(): void {
    menu.hidden = true;
    menuOpen = false;
  }

  let drag: { axis: "row" | "col"; from: number; table: HTMLTableElement } | null = null;
  const onDragMove = (): void => {}; // drop target resolved on release
  const onDragUp = (e: PointerEvent): void => {
    document.removeEventListener("pointermove", onDragMove);
    document.removeEventListener("pointerup", onDragUp);
    const d = drag;
    drag = null;
    if (!d) return;
    const el = document.elementFromPoint(e.clientX, e.clientY) as HTMLElement | null;
    const td = el?.closest?.(".docx-cell")?.closest("td") as HTMLTableCellElement | null;
    if (!td || td.closest("table") !== d.table) return;
    const tp = computeGrid(d.table).pos.get(td);
    if (!tp) return;
    if (d.axis === "row") moveRow(d.table, d.from, tp.row);
    else moveCol(d.table, d.from, tp.col);
  };
  const startDrag = (axis: "row" | "col") => (e: PointerEvent): void => {
    if (!curTable || !curCell) return;
    e.preventDefault();
    const p = computeGrid(curTable).pos.get(curCell);
    if (!p) return;
    drag = { axis, from: axis === "row" ? p.row : p.col, table: curTable };
    document.addEventListener("pointermove", onDragMove);
    document.addEventListener("pointerup", onDragUp);
  };

  const rowHandle = mkHandle(
    "docxedit-th-row",
    t("tableRow"),
    () => showMenu(rowHandle, [
      { label: t("tableRowAbove"), fn: () => insertRow(false) },
      { label: t("tableRowBelow"), fn: () => insertRow(true) },
      { label: t("tableDelRow"), fn: deleteRow },
    ]),
    startDrag("row"),
  );
  const colHandle = mkHandle(
    "docxedit-th-col",
    t("tableColumn"),
    () => showMenu(colHandle, [
      { label: t("tableColLeft"), fn: () => insertCol(false) },
      { label: t("tableColRight"), fn: () => insertCol(true) },
      { label: t("tableDelCol"), fn: deleteCol },
    ]),
    startDrag("col"),
  );
  // Cell borders: side-classes (rdoc-bt/br/bb/bl) on the <td>, the source of truth for both
  // display (CSS) and save. Untouched cells keep their original borders (preserved tcPr /
  // cell style); a cell only switches to class-driven borders once edited here.
  // Per-side border state. A side is either off (the cell keeps its light editing-guide
  // border) or on with a chosen colour, drawn as an inset box-shadow so it survives the
  // border-collapse conflict; the side class suppresses the guide on that one edge.
  // Per-side border state lives in data-rdoc-b{t,r,b,l} = "<w>px <style> <#color>". A side is
  // off (the cell keeps its light editing-guide border) or on, drawn as a CSS gradient line in
  // a background layer: gradients give us colour, width and solid/dashed/dotted/double while
  // being immune to the border-collapse conflict that hands a shared edge to the neighbour.
  type SideKey = "t" | "r" | "b" | "l";
  const SIDE = { t: "rdoc-bt", r: "rdoc-br", b: "rdoc-bb", l: "rdoc-bl" } as const;
  const SIDES: readonly SideKey[] = ["t", "r", "b", "l"];
  let lastBorderColor = "#000000";
  let lastBorderStyle = "solid";
  let lastBorderWidth = 1;
  const buildSpec = (): string => `${lastBorderWidth}px ${lastBorderStyle} ${lastBorderColor}`;
  const borderIcon = (on: ReadonlySet<string>): string => {
    const line = (x1: number, y1: number, x2: number, y2: number, k: string): string =>
      `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${on.has(k) ? "#fff" : "#777"}" stroke-width="${on.has(k) ? 2 : 1}"${on.has(k) ? "" : ' stroke-dasharray="1.5 1.5"'}/>`;
    return `<svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">${line(3, 3, 13, 3, "t")}${line(13, 3, 13, 13, "r")}${line(3, 13, 13, 13, "b")}${line(3, 3, 3, 13, "l")}</svg>`;
  };
  const parseSpec = (v: string): { w: number; style: string; color: string } => {
    const m = v.match(/^([\d.]+)px\s+(\w+)\s+(#[0-9a-fA-F]{3,8}|[a-z]+)/i);
    return m ? { w: parseFloat(m[1]!), style: m[2]!.toLowerCase(), color: m[3]! } : { w: 1, style: "solid", color: "#000000" };
  };
  const lineGradient = (horizontal: boolean, style: string, color: string, w: number): string => {
    const along = horizontal ? "to right" : "to bottom";
    const cross = horizontal ? "to bottom" : "to right";
    if (style === "double") {
      if (w < 3) return `linear-gradient(${color}, ${color})`;
      const band = Math.max(1, Math.round(w / 3));
      return `linear-gradient(${cross}, ${color} 0, ${color} ${band}px, transparent ${band}px, transparent ${w - band}px, ${color} ${w - band}px)`;
    }
    if (style === "dashed" || style === "dotted") {
      const dash = style === "dotted" ? Math.max(1, w) : Math.max(2, w * 2);
      const gap = style === "dotted" ? Math.max(1, w) : Math.max(2, Math.round(w * 1.2));
      return `repeating-linear-gradient(${along}, ${color} 0, ${color} ${dash}px, transparent ${dash}px, transparent ${dash + gap}px)`;
    }
    return `linear-gradient(${color}, ${color})`; // solid
  };
  const paintBorders = (cell: HTMLTableCellElement): void => {
    const imgs: string[] = [];
    const poss: string[] = [];
    const sizes: string[] = [];
    let any = false;
    for (const s of SIDES) {
      const v = cell.getAttribute(`data-rdoc-b${s}`);
      cell.classList.toggle(SIDE[s], !!v); // suppress the guide on an on side
      if (!v) continue;
      any = true;
      const { w, style, color } = parseSpec(v);
      const horizontal = s === "t" || s === "b";
      imgs.push(lineGradient(horizontal, style, color, w));
      poss.push(s === "t" ? "left top" : s === "b" ? "left bottom" : s === "l" ? "left top" : "right top");
      sizes.push(horizontal ? `100% ${w}px` : `${w}px 100%`);
    }
    cell.classList.toggle("rdoc-bordered", any);
    if (any) {
      cell.style.backgroundImage = imgs.join(", ");
      cell.style.backgroundPosition = poss.join(", ");
      cell.style.backgroundSize = sizes.join(", ");
    } else {
      cell.style.removeProperty("background-image");
      cell.style.removeProperty("background-position");
      cell.style.removeProperty("background-size");
    }
  };
  const setSide = (cell: HTMLTableCellElement, s: SideKey, spec: string | null): void => {
    if (spec) cell.setAttribute(`data-rdoc-b${s}`, spec);
    else cell.removeAttribute(`data-rdoc-b${s}`);
    paintBorders(cell);
  };
  const applyBorder = (preset: "all" | "none" | SideKey, spec: string): void => {
    const cells = targets();
    if (!cells.length || !curTable) return;
    if (preset === "all") for (const c of cells) for (const s of SIDES) setSide(c, s, spec);
    else if (preset === "none") for (const c of cells) for (const s of SIDES) setSide(c, s, null);
    else {
      const allOn = cells.every((c) => c.hasAttribute(`data-rdoc-b${preset}`)); // group toggle
      for (const c of cells) setSide(c, preset, allOn ? null : spec);
    }
    dirty(curTable);
  };
  const BORDER_PRESETS = [
    { p: "all" as const, on: new Set(["t", "r", "b", "l"]), title: t("borderAll") },
    { p: "none" as const, on: new Set<string>(), title: t("borderNone") },
    { p: "t" as const, on: new Set(["t"]), title: t("borderTop") },
    { p: "b" as const, on: new Set(["b"]), title: t("borderBottom") },
    { p: "l" as const, on: new Set(["l"]), title: t("borderLeft") },
    { p: "r" as const, on: new Set(["r"]), title: t("borderRight") },
  ];
  // --- Table bar: shown while the caret or a selection is in a cell, for touch and keyboard --
  // Its actions work on the caret's cell, or on the drag-selected cells where that applies.
  const bar = document.createElement("div");
  bar.className = "docxedit-imgbar docxedit-tablebar";
  bar.setAttribute("role", "toolbar");
  bar.setAttribute("aria-label", t("tableBar"));
  bar.hidden = true;
  const barBtn = (icon: string, title: string, cls = ""): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = `docxedit-imgbar-btn ${cls}`.trim();
    b.innerHTML = icon;
    b.title = title;
    b.setAttribute("aria-label", title);
    b.addEventListener("mousedown", (e) => e.preventDefault()); // keep the caret in the cell
    return b;
  };
  const insertBtn = barBtn(TABLE_ICONS.insert, t("tableInsert"));
  const deleteBtn = barBtn(TABLE_ICONS.remove, t("tableDelete"));
  const mergeBtn = barBtn(TABLE_ICONS.merge, t("tableMerge"));
  const shadeBtn = barBtn(`${TABLE_ICONS.shade}<span class="rdoc-colorbar"></span>`, t("tableShading"), "rdoc-color-btn");
  const valignBtn = barBtn(TABLE_ICONS.vtop, t("tableVAlign"));
  const headerBtn = barBtn(TABLE_ICONS.header, t("tableHeaderRow"));
  headerBtn.setAttribute("aria-pressed", "false");
  const bordersBtn = barBtn(TABLE_ICONS.borders, t("tableBorders"));
  const captionBtn = barBtn(TABLE_ICONS.caption, t("addCaption"));
  const propsBtn = barBtn(TABLE_ICONS.props, t("tableProps"));
  propsBtn.hidden = !tableProps;
  bar.append(insertBtn, deleteBtn, mergeBtn, shadeBtn, valignBtn, headerBtn, bordersBtn, captionBtn, propsBtn);
  wrap.appendChild(bar);
  const pops = setupPopovers(wrap, bar);

  let barCell: HTMLTableCellElement | null = null; // the caret's cell
  // Point the operations at the caret's cell (the hover handles point them at the hovered one).
  const useCaret = (): boolean => {
    if (!barCell || !barCell.isConnected) return false;
    curCell = barCell;
    curTable = barCell.closest("table");
    return !!curTable;
  };
  const act = (fn: () => void) => () => {
    if (!useCaret()) return;
    // Moving rows or cells drops the selection inside them: put it back where it was.
    const sel = window.getSelection();
    const r = sel && sel.rangeCount ? sel.getRangeAt(0) : null;
    const keep = r && [r.startContainer, r.startOffset, r.endContainer, r.endOffset] as const;
    fn();
    if (keep && keep[0].isConnected && keep[2].isConnected && wrap.contains(keep[0]) && sel) {
      const nr = document.createRange();
      nr.setStart(keep[0], Math.min(keep[1], (keep[0].nodeType === 3 ? keep[0].textContent!.length : keep[0].childNodes.length)));
      nr.setEnd(keep[2], Math.min(keep[3], (keep[2].nodeType === 3 ? keep[2].textContent!.length : keep[2].childNodes.length)));
      sel.removeAllRanges();
      sel.addRange(nr);
    }
    pops.close();
    refreshBar();
  };
  // A popover of labelled actions.
  const itemsPanel = (items: { label: string; fn: () => void; key?: string; moveCaret?: boolean }[]) => {
    const el = document.createElement("div");
    el.className = "rdoc-pop-body rdoc-pop-items";
    const btns = new Map<string, HTMLButtonElement>();
    for (const it of items) {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "docxedit-menu-item";
      b.textContent = it.label;
      b.addEventListener("mousedown", (e) => e.preventDefault());
      // An action that puts the caret somewhere new keeps it there.
      b.addEventListener("click", it.moveCaret ? () => { if (useCaret()) { it.fn(); pops.close(); refreshBar(); } } : act(it.fn));
      if (it.key) btns.set(it.key, b);
      el.appendChild(b);
    }
    return { el, btns };
  };
  const insertPanel = itemsPanel([
    { label: t("tableRowAbove"), fn: () => insertRow(false) },
    { label: t("tableRowBelow"), fn: () => insertRow(true) },
    { label: t("tableColLeft"), fn: () => insertCol(false) },
    { label: t("tableColRight"), fn: () => insertCol(true) },
    { label: t("tableNested"), fn: () => insertNestedTable(), moveCaret: true },
  ]);
  pops.add(insertBtn, t("tableInsert"), insertPanel.el);
  const deletePanel = itemsPanel([
    { label: t("tableDelRow"), fn: deleteRow },
    { label: t("tableDelCol"), fn: deleteCol },
    { label: t("tableDelTable"), fn: deleteTable },
  ]);
  pops.add(deleteBtn, t("tableDelete"), deletePanel.el);
  const mergePanel = itemsPanel([
    { label: t("tableMergeCells"), fn: mergeSelection, key: "cells" },
    { label: t("tableMergeRight"), fn: mergeRight, key: "right" },
    { label: t("tableMergeDown"), fn: mergeDown, key: "down" },
    { label: t("tableSplit"), fn: splitCell, key: "split" },
  ]);
  pops.add(mergeBtn, t("tableMerge"), mergePanel.el, () => {
    if (!useCaret()) return;
    const many = selected.size > 1;
    const { pos, at } = computeGrid(curTable!);
    const p = pos.get(curCell!);
    const right = p ? at[p.row]?.[p.col + p.colspan] : undefined;
    const below = p ? at[p.row + p.rowspan]?.[p.col] : undefined;
    const rp = right && pos.get(right), bp = below && pos.get(below);
    mergePanel.btns.get("cells")!.hidden = !many;
    mergePanel.btns.get("right")!.hidden = many || !(p && rp && rp.row === p.row && rp.rowspan === p.rowspan);
    mergePanel.btns.get("down")!.hidden = many || !(p && bp && bp.col === p.col && bp.colspan === p.colspan);
    mergePanel.btns.get("split")!.hidden = many || !(p && (p.colspan > 1 || p.rowspan > 1));
  });

  // Shading: a swatch, any colour, or none (which also clears a table style's shading).
  const shadePick = colorChooser({
    noneLabel: t("tableNoShading"), otherLabel: t("shapeOtherColor"),
    onPick: (c) => {
      if (!useCaret()) return;
      for (const td of targets()) {
        td.setAttribute("data-rdoc-shd", c ?? "none");
        td.style.backgroundColor = c ?? "transparent";
      }
      dirty(curTable!);
      refreshBar();
    },
  });
  pops.add(shadeBtn, t("tableShading"), shadePick.el, () => refreshBar());

  const VALIGNS = [["top", "tableVTop", TABLE_ICONS.vtop], ["middle", "tableVMiddle", TABLE_ICONS.vmiddle], ["bottom", "tableVBottom", TABLE_ICONS.vbottom]] as const;
  const valignRow = document.createElement("div");
  valignRow.className = "rdoc-pop-row";
  const valignBtns = new Map<string, HTMLButtonElement>();
  for (const [v, key, icon] of VALIGNS) {
    const b = barBtn(icon, t(key));
    b.setAttribute("aria-pressed", "false");
    b.addEventListener("click", act(() => {
      for (const td of targets()) {
        td.setAttribute("data-rdoc-valign", v);
        td.style.verticalAlign = v;
      }
      dirty(curTable!);
    }));
    valignBtns.set(v, b);
    valignRow.appendChild(b);
  }
  pops.add(valignBtn, t("tableVAlign"), valignRow, () => refreshBar());

  // Repeat header row: the rows from the top down to the caret's row become the <thead>;
  // turning it off moves the caret's row and those below it back into the body.
  headerBtn.addEventListener("click", act(() => {
    const table = curTable!;
    const tr = curCell!.closest("tr")!;
    const rows = Array.from(table.rows);
    const idx = rows.indexOf(tr as HTMLTableRowElement);
    let head = table.tHead;
    if (head && tr.parentElement === head) {
      let body = table.tBodies[0];
      if (!body) { body = document.createElement("tbody"); head.after(body); }
      for (const r of rows.slice(idx).filter((r) => r.parentElement === head).reverse()) body.insertBefore(r, body.firstChild);
      if (!head.rows.length) head.remove();
    } else {
      if (!head) { head = document.createElement("thead"); table.insertBefore(head, table.tBodies[0] ?? null); }
      for (const r of rows.slice(0, idx + 1)) if (r.parentElement !== head) head.appendChild(r);
    }
    dirty(table);
  }));

  // Borders: colour, style and width, then which sides.
  const bordersPanel = document.createElement("div");
  bordersPanel.className = "rdoc-pop-body";
  const colorInput = document.createElement("input");
  colorInput.type = "color";
  colorInput.value = lastBorderColor;
  colorInput.title = t("borderColor");
  colorInput.setAttribute("aria-label", t("borderColor"));
  colorInput.addEventListener("input", () => (lastBorderColor = colorInput.value));
  const styleSel = document.createElement("select");
  styleSel.title = t("borderStyle");
  styleSel.setAttribute("aria-label", t("borderStyle"));
  for (const [v, key] of [["solid", "bsSolid"], ["dashed", "bsDashed"], ["dotted", "bsDotted"], ["double", "bsDouble"]] as const) styleSel.add(new Option(t(key), v));
  styleSel.value = lastBorderStyle;
  styleSel.addEventListener("change", () => (lastBorderStyle = styleSel.value));
  const widthSel = document.createElement("select");
  widthSel.title = t("borderWidth");
  widthSel.setAttribute("aria-label", t("borderWidth"));
  for (const w of [1, 2, 3, 4]) widthSel.add(new Option(`${w} px`, String(w)));
  widthSel.value = String(lastBorderWidth);
  widthSel.addEventListener("change", () => (lastBorderWidth = Number(widthSel.value)));
  const opts = document.createElement("div");
  opts.className = "docxedit-border-opts";
  opts.append(colorInput, styleSel, widthSel);
  const grid = document.createElement("div");
  grid.className = "docxedit-border-grid";
  for (const bp of BORDER_PRESETS) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-border-btn";
    b.innerHTML = borderIcon(bp.on);
    b.title = bp.title;
    b.setAttribute("aria-label", bp.title);
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", () => {
      if (!useCaret()) return;
      applyBorder(bp.p, buildSpec());
    });
    grid.appendChild(b);
  }
  bordersPanel.append(opts, grid);
  pops.add(bordersBtn, t("tableBorders"), bordersPanel);
  captionBtn.addEventListener("click", act(editTableCaption));

  // Table properties: width (automatic, % of the column, or cm), alignment, indent from the left.
  const PX_CM = 96 / 2.54;
  const propsPanel = document.createElement("div");
  propsPanel.className = "rdoc-pop-body rdoc-table-props";
  const propRow = (label: string, ...els: HTMLElement[]) => {
    const r = document.createElement("label");
    r.className = "rdoc-pop-row";
    const sp = document.createElement("span");
    sp.className = "rdoc-pop-label";
    sp.textContent = label;
    r.append(sp, ...els);
    return r;
  };
  const wUnit = document.createElement("select");
  wUnit.setAttribute("aria-label", t("tableWidthUnit"));
  for (const [v, key] of [["auto", "tableWidthAuto"], ["pct", "tableWidthPct"], ["cm", "tableWidthCm"]] as const) wUnit.add(new Option(t(key), v));
  const numIn = (label: string, step: string) => {
    const i = document.createElement("input");
    i.type = "number"; i.min = "0"; i.step = step;
    i.className = "docxedit-shapebar-num";
    i.setAttribute("aria-label", label);
    return i;
  };
  const wIn = numIn(t("tableWidth"), "1");
  const indIn = numIn(t("tableIndent"), "0.1");
  const alignRow = document.createElement("div");
  alignRow.className = "rdoc-pop-row";
  alignRow.setAttribute("role", "group");
  alignRow.setAttribute("aria-label", t("tableAlign"));
  const alignBtns = new Map<string, HTMLButtonElement>();
  for (const [v, key, icon] of [["left", "alignLeft", TABLE_ICONS.aleft], ["center", "alignCenter", TABLE_ICONS.acenter], ["right", "alignRight", TABLE_ICONS.aright]] as const) {
    const b = barBtn(icon, t(key));
    b.addEventListener("click", () => applyProps({ align: v }));
    alignBtns.set(v, b);
    alignRow.appendChild(b);
  }
  const indRow = propRow(t("tableIndent"), indIn);
  // The caret row's height: at least this much, empty for automatic.
  const rowHIn = numIn(t("tableRowHeight"), "0.1");
  propsPanel.append(propRow(t("tableWidth"), wUnit, wIn), alignRow, indRow, propRow(t("tableRowHeight"), rowHIn));
  const tableOfBar = (): HTMLTableElement | null => (barCell?.isConnected ? barCell.closest("table") : null);
  const showProps = (): void => {
    const table = tableOfBar();
    if (!table) return;
    const w = table.style.width;
    const unit = w.endsWith("%") ? "pct" : w.endsWith("px") ? "cm" : "auto";
    wUnit.value = unit;
    wIn.hidden = unit === "auto";
    wIn.value = unit === "pct" ? String(Math.round(parseFloat(w))) : unit === "cm" ? String(Math.round((parseFloat(w) / PX_CM) * 100) / 100) : "";
    const align = table.getAttribute("data-rdoc-talign") || "left";
    for (const [v, b] of alignBtns) b.setAttribute("aria-pressed", String(v === align));
    indRow.hidden = align !== "left";
    indIn.value = String(Math.round(((parseFloat(table.style.marginLeft) || 0) / PX_CM) * 100) / 100);
    const rh = parseFloat(barCell?.closest("tr")?.style.height ?? "");
    rowHIn.value = rh > 0 ? String(Math.round((rh / PX_CM) * 100) / 100) : "";
  };
  const applyProps = (o: { align?: string }): void => {
    const table = tableOfBar();
    if (!table) return;
    const unit = wUnit.value, v = parseFloat(wIn.value);
    const cg = table.querySelector<HTMLElement>(":scope > colgroup");
    if (unit === "auto") table.style.width = "";
    else if (v > 0) {
      const px = unit === "pct" ? 0 : v * PX_CM;
      table.style.width = unit === "pct" ? `${Math.min(100, v)}%` : `${Math.round(px)}px`;
      // Dragged column widths follow the new width (kept in proportion), or go for a percentage.
      if (cg && px) {
        const cols = Array.from(cg.children) as HTMLElement[];
        const sum = cols.reduce((a, c) => a + (parseFloat(c.style.width) || 0), 0);
        if (sum > 0) for (const c of cols) c.style.width = `${Math.round(((parseFloat(c.style.width) || 0) * px) / sum)}px`;
      } else cg?.remove();
    }
    const align = o.align ?? (table.getAttribute("data-rdoc-talign") || "left");
    if (align === "left") table.removeAttribute("data-rdoc-talign");
    else table.setAttribute("data-rdoc-talign", align);
    const ind = parseFloat(indIn.value);
    table.style.marginLeft = align === "left" && ind > 0 ? `${Math.round(ind * PX_CM)}px` : "";
    // The width in px as laid out, for a format that needs one besides a percentage (odt).
    table.setAttribute("data-rdoc-tprops", String(Math.round(table.offsetWidth || 0)));
    dirty(table);
    showProps();
    placeBar();
  };
  wUnit.addEventListener("change", () => {
    const table = tableOfBar();
    if (table && wUnit.value !== "auto" && !(parseFloat(wIn.value) > 0)) {
      const col = (table.parentElement?.clientWidth || 0);
      wIn.value = wUnit.value === "pct" ? "100" : String(Math.round(((table.offsetWidth || col || PX_CM * 15) / PX_CM) * 10) / 10);
    }
    wIn.hidden = wUnit.value === "auto";
    applyProps({});
  });
  wIn.addEventListener("change", () => applyProps({}));
  indIn.addEventListener("change", () => applyProps({}));
  rowHIn.addEventListener("change", () => {
    const tr = tableOfBar() ? barCell!.closest("tr") : null;
    if (!tr) return;
    const v = parseFloat(rowHIn.value);
    tr.style.height = v > 0 ? `${Math.round(Math.min(55, v) * PX_CM)}px` : "";
    dirty(tr.closest("table")!);
    placeBar();
  });
  pops.add(propsBtn, t("tableProps"), propsPanel, () => { useCaret(); showProps(); });

  const rgbToHex = (c: string): string | null => {
    const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/.exec(c);
    if (m) return m[4] === "0" ? null : `#${[m[1], m[2], m[3]].map((v) => Number(v).toString(16).padStart(2, "0")).join("")}`;
    return /^#[0-9a-f]{6}$/i.test(c) ? c.toLowerCase() : null;
  };
  // The caret's cell, when it is an editable cell of a table in the document.
  const caretCell = (): HTMLTableCellElement | null => {
    const sel = window.getSelection();
    const n = sel && sel.rangeCount ? sel.getRangeAt(0).startContainer : null;
    const el = n ? (n.nodeType === 1 ? (n as Element) : n.parentElement) : null;
    const td = el?.closest?.("td, th") as HTMLTableCellElement | null;
    if (!td || !wrap.contains(td) || bar.contains(td)) return null;
    const body = bodyOf(td);
    if (body.isContentEditable !== undefined) return body.isContentEditable ? td : null;
    return body.closest("[contenteditable]")?.getAttribute("contenteditable") !== "false" ? td : null; // no isContentEditable (jsdom)
  };
  const placeBar = (): void => {
    if (!barCell) return;
    const row = (barCell.closest("tr") ?? barCell).getBoundingClientRect();
    const cr = barCell.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    fitX(bar, wrap, cr.left - wr.left);
    // Above the table while its top is in view, else above the caret's row, else below it.
    const vis = Math.max(4, scroll.getBoundingClientRect().top - wr.top + 4);
    const tableTop = (barCell.closest("table") ?? barCell).getBoundingClientRect().top - wr.top - bar.offsetHeight - 6;
    const above = row.top - wr.top - bar.offsetHeight - 6;
    bar.style.top = `${tableTop >= vis ? tableTop : above >= vis ? above : row.bottom - wr.top + 6}px`;
    pops.place();
  };
  function refreshBar(): void {
    const td = (selected.size && curCell && selected.has(curCell) ? curCell : null) ?? caretCell();
    const hide = !td || !!wrap.querySelector("img.sel, .docx-shape-selected");
    if (hide) {
      const focusIn = bar.contains(document.activeElement) || pops.contains(document.activeElement);
      if (!focusIn) {
        bar.hidden = true;
        pops.close();
        barCell = null;
      }
      return;
    }
    const moved = td !== barCell;
    barCell = td;
    if (moved) pops.close();
    bar.hidden = false;
    // Reflect the cell's state on the buttons.
    const shd = td.getAttribute("data-rdoc-shd");
    const bg = shd === "none" ? null : shd ?? rgbToHex(td.style.backgroundColor);
    shadePick.set(bg);
    (shadeBtn.lastElementChild as HTMLElement).style.background = bg ?? "";
    shadeBtn.classList.toggle("is-none", !bg);
    const va = td.getAttribute("data-rdoc-valign") || td.style.verticalAlign || "top";
    valignBtn.innerHTML = va === "middle" ? TABLE_ICONS.vmiddle : va === "bottom" ? TABLE_ICONS.vbottom : TABLE_ICONS.vtop;
    for (const [v, b] of valignBtns) b.setAttribute("aria-pressed", String(v === va));
    headerBtn.setAttribute("aria-pressed", String(td.closest("thead") !== null));
    placeBar();
  }
  const onSelChange = (): void => refreshBar();
  document.addEventListener("selectionchange", onSelChange);
  const onScroll = (): void => { if (!bar.hidden) placeBar(); };
  scroll.addEventListener("scroll", onScroll, { passive: true });
  window.addEventListener("resize", onScroll);
  // Alt+F10 moves from the cell to the bar; Escape in the bar goes back to the cell.
  let backTo: Range | null = null;
  const onKey = (e: KeyboardEvent): void => {
    if (e.key !== "F10" || !e.altKey || e.ctrlKey || e.metaKey) return;
    refreshBar();
    if (bar.hidden) return;
    e.preventDefault();
    const sel = window.getSelection();
    backTo = sel && sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
    insertBtn.focus();
  };
  wrap.addEventListener("keydown", onKey);
  bar.addEventListener("keydown", (e) => {
    const btns = Array.from(bar.querySelectorAll<HTMLButtonElement>("button:not([hidden])"));
    const i = btns.indexOf(document.activeElement as HTMLButtonElement);
    if (e.key === "ArrowRight" || e.key === "ArrowLeft") {
      e.preventDefault();
      btns[(i + (e.key === "ArrowRight" ? 1 : btns.length - 1)) % btns.length]?.focus();
    } else if (e.key === "Escape") {
      e.preventDefault();
      pops.close();
      const host = barCell ? bodyOf(barCell) : null;
      host?.closest<HTMLElement>('[contenteditable="true"]')?.focus({ preventScroll: true });
      if (backTo) { const sel = window.getSelection(); sel?.removeAllRanges(); sel?.addRange(backTo); }
      backTo = null;
    }
  });
  // --- Column / row resize: a thin strip over a cell boundary, dragged to resize ---------
  const colResize = document.createElement("div");
  colResize.className = "docxedit-resize col";
  colResize.hidden = true;
  const rowResize = document.createElement("div");
  rowResize.className = "docxedit-resize row";
  rowResize.hidden = true;
  let colInfo: { table: HTMLTableElement; gridCol: number } | null = null;
  let rowInfo: { table: HTMLTableElement; row: number } | null = null;
  let rdrag: { axis: "col" | "row" | "indent"; table: HTMLTableElement; start: number; a: HTMLElement | null; aSize: number; b: HTMLElement | null; bSize: number } | null = null;
  const updateResizers = (e: MouseEvent, td: HTMLTableCellElement, table: HTMLTableElement): void => {
    const { pos } = computeGrid(table);
    const p = pos.get(td);
    const cr = td.getBoundingClientRect(); // the full cell box, so the whole edge is grabbable
    const tr = table.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    const NEAR = 4;
    const showCol = (clientLeft: number, gridCol: number): void => {
      colResize.hidden = false;
      colResize.style.left = `${clientLeft - wr.left - 2}px`;
      colResize.style.top = `${tr.top - wr.top}px`;
      colResize.style.width = "4px";
      colResize.style.height = `${tr.height}px`;
      colInfo = { table, gridCol }; // gridCol = the column LEFT of this boundary (-1 = table's left edge)
    };
    // A boundary resizes the columns on each side; the outer left/right edges resize the end
    // column (or, on the far left, indent the whole table). gridCol = boundary's left column.
    if (p && e.clientX >= cr.right - NEAR) showCol(cr.right, p.col + p.colspan - 1);
    else if (p && e.clientX <= cr.left + NEAR) showCol(cr.left, p.col - 1);
    else colResize.hidden = true;
    if (p && e.clientY >= cr.bottom - NEAR) {
      rowResize.hidden = false;
      rowResize.style.left = `${tr.left - wr.left}px`;
      rowResize.style.top = `${cr.bottom - wr.top - 2}px`;
      rowResize.style.width = `${tr.width}px`;
      rowResize.style.height = "4px";
      rowInfo = { table, row: p.row + p.rowspan - 1 };
    } else rowResize.hidden = true;
  };
  const onResizeMove = (e: PointerEvent): void => {
    if (!rdrag) return;
    const wr = wrap.getBoundingClientRect();
    if (rdrag.axis === "col") {
      const dx = e.clientX - rdrag.start;
      const MIN = 24;
      // Each side clamps to its own minimum: the dragged column follows the cursor and, once
      // the neighbour hits its minimum, the table widens rather than the drag stalling.
      if (rdrag.a) rdrag.a.style.width = `${Math.round(Math.max(MIN, rdrag.aSize + dx))}px`;
      if (rdrag.b) rdrag.b.style.width = `${Math.round(Math.max(MIN, rdrag.bSize - dx))}px`;
      colResize.style.left = `${e.clientX - wr.left - 2}px`;
    } else if (rdrag.axis === "indent") {
      const dx = e.clientX - rdrag.start; // the table's outer-left edge: drag to indent the table
      rdrag.table.style.marginLeft = `${Math.round(Math.max(0, rdrag.aSize + dx))}px`;
      colResize.style.left = `${e.clientX - wr.left - 2}px`;
    } else {
      const dy = e.clientY - rdrag.start;
      if (rdrag.a) rdrag.a.style.height = `${Math.round(Math.max(16, rdrag.aSize + dy))}px`;
      rowResize.style.top = `${e.clientY - wr.top - 2}px`;
    }
  };
  const onResizeUp = (): void => {
    document.removeEventListener("pointermove", onResizeMove);
    document.removeEventListener("pointerup", onResizeUp);
    colResize.classList.remove("dragging");
    rowResize.classList.remove("dragging");
    wrap.classList.remove("docxedit-resizing-col", "docxedit-resizing-row");
    const d = rdrag;
    rdrag = null;
    if (d) dirty(d.table);
  };
  colResize.addEventListener("pointerdown", (e) => {
    if (!colInfo) return;
    e.preventDefault();
    const table = colInfo.table;
    if (colInfo.gridCol < 0) {
      // The table's outer-left edge: drag to indent the whole table (not a column resize).
      rdrag = { axis: "indent", table, start: e.clientX, a: table, aSize: parseFloat(table.style.marginLeft) || 0, b: null, bSize: 0 };
    } else {
      const cg = ensureColgroup(table);
      const a = (cg.children[colInfo.gridCol] as HTMLElement) ?? null;
      const b = (cg.children[colInfo.gridCol + 1] as HTMLElement) ?? null;
      rdrag = { axis: "col", table, start: e.clientX, a, aSize: a ? parseFloat(a.style.width) || 64 : 0, b, bSize: b ? parseFloat(b.style.width) || 64 : 0 };
    }
    colResize.classList.add("dragging");
    wrap.classList.add("docxedit-resizing-col"); // global col-resize cursor during the drag
    document.addEventListener("pointermove", onResizeMove);
    document.addEventListener("pointerup", onResizeUp);
  });
  rowResize.addEventListener("pointerdown", (e) => {
    if (!rowInfo) return;
    e.preventDefault();
    const trEl = rowInfo.table.rows[rowInfo.row] as HTMLElement;
    rdrag = { axis: "row", table: rowInfo.table, start: e.clientY, a: trEl, aSize: trEl.getBoundingClientRect().height, b: null, bSize: 0 };
    rowResize.classList.add("dragging");
    wrap.classList.add("docxedit-resizing-row");
    document.addEventListener("pointermove", onResizeMove);
    document.addEventListener("pointerup", onResizeUp);
  });
  wrap.append(rowHandle, colHandle, colResize, rowResize, menu);

  // --- Hover positioning ----------------------------------------------------------------
  function hideHandles(): void {
    rowHandle.hidden = true;
    colHandle.hidden = true;
    colResize.hidden = true;
    rowResize.hidden = true;
    curCell = null;
    curTable = null;
  }
  const position = (cell: HTMLTableCellElement): void => {
    if (!curTable || !curCell) return;
    const cr = cell.getBoundingClientRect(); // position against the full cell box (the <td>)
    const tr = curTable.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    const p = computeGrid(curTable).pos.get(curCell);
    // The row/column handles sit at the table edge; only show them for a cell on that edge,
    // overlapping the table slightly so there is no gap to cross when reaching for them.
    if (p && p.col === 0) {
      rowHandle.hidden = false;
      rowHandle.style.left = `${tr.left - wr.left - rowHandle.offsetWidth + 6}px`;
      rowHandle.style.top = `${cr.top - wr.top + cr.height / 2 - rowHandle.offsetHeight / 2}px`;
    } else rowHandle.hidden = true;
    if (p && p.row === 0) {
      colHandle.hidden = false;
      colHandle.style.left = `${cr.left - wr.left + cr.width / 2 - colHandle.offsetWidth / 2}px`;
      colHandle.style.top = `${tr.top - wr.top - colHandle.offsetHeight + 6}px`;
    } else colHandle.hidden = true;
  };
  const onMove = (e: MouseEvent): void => {
    if (menuOpen || drag || selDragging || rdrag) return;
    const tgt = e.target as HTMLElement;
    if (tgt.closest?.(".docxedit-th, .docxedit-tablebar, .rdoc-pop, .docxedit-menu, .docxedit-resize")) return; // over a control: keep
    // Use the <td> (the cell box) so the whole cell area works, even where the content is short.
    const td = tgt.closest?.("td") as HTMLTableCellElement | null;
    const table = td?.closest("table.docx-table") as HTMLTableElement | null;
    if (!td || !table || !wrap.contains(td)) {
      hideHandles();
      return;
    }
    if (td !== curCell) {
      curCell = td;
      curTable = table;
      position(td);
    }
    updateResizers(e, td, table); // proximity to a boundary changes within one cell too
  };
  scroll.addEventListener("mousemove", onMove);

  // --- Multi-cell drag-select -----------------------------------------------------------
  const cellUnder = (e: MouseEvent): HTMLTableCellElement | null => {
    const td = (e.target as HTMLElement).closest?.("td") as HTMLTableCellElement | null;
    return td && td.closest("table.docx-table") ? td : null;
  };
  const onSelDown = (e: MouseEvent): void => {
    if (e.button !== 0) return;
    if ((e.target as HTMLElement).closest?.(".docxedit-th, .docxedit-tablebar, .rdoc-pop, .docxedit-menu, .docxedit-resize")) return;
    const td = cellUnder(e);
    clearSelection();
    selAnchor = td && wrap.contains(td) ? td : null;
    selDragging = false;
  };
  const onSelMove = (e: MouseEvent): void => {
    if (!selAnchor || (e.buttons & 1) === 0) return;
    const table = selAnchor.closest("table.docx-table") as HTMLTableElement | null;
    const td = cellUnder(e);
    if (!table || !td || td.closest("table") !== table) return;
    if (td === selAnchor && !selDragging) return; // still in the anchor cell: allow text selection
    selDragging = true;
    window.getSelection()?.removeAllRanges();
    clearSelection();
    for (const c of selectRect(table, selAnchor, td)) {
      c.classList.add("rdoc-sel");
      selected.add(c);
    }
    curTable = table;
    curCell = selAnchor;
    if (selected.size) position(selAnchor);
  };
  const onSelUp = (): void => {
    selAnchor = null;
    selDragging = false;
  };
  scroll.addEventListener("mousedown", onSelDown);
  scroll.addEventListener("mousemove", onSelMove);
  document.addEventListener("mouseup", onSelUp);

  const onDocClick = (e: MouseEvent): void => {
    const tgt = e.target as HTMLElement;
    if (menuOpen && !menu.contains(tgt)) closeMenu();
    // Clicking outside any table cell and outside the chrome retracts the handles and selection.
    // Keep handles/selection while the click is anywhere inside a table (a drag-select ends
    // with a synthetic click on the table element, not on a cell) or on the chrome.
    const inTable = tgt.closest?.(".docx-table");
    const inChrome = tgt.closest?.(".docxedit-th, .docxedit-tablebar, .rdoc-pop, .docxedit-menu, .docxedit-resize");
    if (!inTable && !inChrome) {
      hideHandles();
      clearSelection();
    }
  };
  document.addEventListener("click", onDocClick);

  // Paint borders the reader resolved from the document so they show on load (not just on edit).
  const paintImported = (root: ParentNode): void => {
    for (const td of Array.from(root.querySelectorAll<HTMLTableCellElement>(".docx-table td"))) {
      if (SIDES.some((s) => td.hasAttribute(`data-rdoc-b${s}`))) paintBorders(td);
    }
  };
  paintImported(wrap);

  const teardown = (): void => {
    document.removeEventListener("selectionchange", onSelChange);
    scroll.removeEventListener("scroll", onScroll);
    window.removeEventListener("resize", onScroll);
    wrap.removeEventListener("keydown", onKey);
    pops.teardown();
    bar.remove();
    scroll.removeEventListener("mousemove", onMove);
    scroll.removeEventListener("mousedown", onSelDown);
    scroll.removeEventListener("mousemove", onSelMove);
    document.removeEventListener("mouseup", onSelUp);
    document.removeEventListener("click", onDocClick);
    document.removeEventListener("pointermove", onDragMove);
    document.removeEventListener("pointerup", onDragUp);
    document.removeEventListener("pointermove", onResizeMove);
    document.removeEventListener("pointerup", onResizeUp);
  };
  return { paintImported, teardown };
}
