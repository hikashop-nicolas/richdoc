// Breaking paragraphs and lists across pages, for the single-column paginator. The paginator asks
// where a block can break (splitAt); the chosen breaks become view-only spacers inside the block:
// an inline-block line before the first line of the next page, or a block before a list item.
// Measured in one read phase (before any spacer goes in), in unscaled px from the block's top.

import type { BlockSplit } from "./page";

/** Fragments of one table split across pages share this group id (merged back before measuring). */
export const TSPLIT_ATTR = "data-rdoc-tsplit";
export const SPLITCOL_ATTR = "data-rdoc-splitcol"; // marks a colgroup added only to lock split-table widths

// Freeze a table's rendered column widths so its row heights survive being split across fragments.
export function readTableLock(t: HTMLTableElement, rows: HTMLElement[]): { widths: number[]; width: number } | undefined {
  const bodyRow = rows.find((r) => r.children.length) ?? rows[0];
  if (!bodyRow) return undefined;
  return { widths: Array.from(bodyRow.children).map((c) => (c as HTMLElement).getBoundingClientRect().width), width: t.getBoundingClientRect().width };
}
export function applyTableLock(t: HTMLTableElement, lock: { widths: number[]; width: number }): void {
  if (t.dataset.rdocSplitw === undefined) t.dataset.rdocSplitw = t.style.width;
  t.style.width = `${lock.width}px`;
  t.style.tableLayout = "fixed";
  const cg = document.createElement("colgroup");
  cg.setAttribute(SPLITCOL_ATTR, "1");
  for (const w of lock.widths) { const col = document.createElement("col"); col.style.width = `${w}px`; cg.appendChild(col); }
  t.insertBefore(cg, t.firstChild);
}


const INNER = "is-inner";
const SPLITTABLE = new Set(["P", "UL", "OL", "BLOCKQUOTE", "PRE", "H1", "H2", "H3", "H4", "H5", "H6"]);
const CONTAINER = new Set(["UL", "OL", "BLOCKQUOTE", "LI", "DIV"]);
const BLOCK_CHILD = new Set(["P", "UL", "OL", "LI", "DIV", "BLOCKQUOTE", "PRE", "H1", "H2", "H3", "H4", "H5", "H6", "TABLE"]);
// Content a line walk cannot account for: break the block elsewhere or not at all.
const UNSPLITTABLE_INSIDE = ".docx-float, .docx-shape, .docx-textbox, table, .docx-field-toc, [contenteditable=\"false\"] p";
const MIN_LINES = 2; // widow and orphan control: at least two lines on each side of a break

interface Cand {
  y: number; // where the next page's part starts
  fit: number; // bottom of the part before the break
  leaf?: Element; // the paragraph a line break falls in, and the line index
  line?: number;
  point?: () => void; // resolves the insertion point (read phase)
  insert?: (spacer: number) => void;
}

/** Remove the spacers a previous pass put inside blocks, rejoining the text they split. */
export function removeInnerSpacers(root: HTMLElement): void {
  for (const s of Array.from(root.querySelectorAll(`.docxedit-pagespacer.${INNER}`))) {
    const p = s.parentNode;
    s.remove();
    p?.normalize();
  }
}

function spacerEl(tag: "div" | "span", h: number, inner = true): HTMLElement {
  const sp = document.createElement(tag);
  sp.className = inner ? `docxedit-pagespacer ${INNER}` : "docxedit-pagespacer";
  sp.contentEditable = "false";
  sp.setAttribute("aria-hidden", "true");
  sp.style.cssText = tag === "span" ? `display:inline-block;width:100%;height:${h}px;vertical-align:top` : `height:${h}px`;
  return sp;
}

/** A splitter over the top-level blocks `kids`; `z` is the view zoom (rendered px per layout px). */
export function createSplitter(kids: HTMLElement[], z: number) {
  const cache = new Map<number, Cand[]>();
  const range = document.createRange();

  const textNodes = (el: Element): Text[] => {
    const out: Text[] = [];
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let n = w.nextNode(); n; n = w.nextNode()) if (n.nodeValue) out.push(n as Text);
    return out;
  };

  // Candidate breaks between the lines of a paragraph-like element.
  const lineCands = (el: Element, base: number, out: Cand[]): void => {
    if (el.hasAttribute("data-rdoc-keeplines") || el.querySelector(UNSPLITTABLE_INSIDE)) return;
    const rects: { t: number; b: number }[] = [];
    const nodes = textNodes(el);
    for (const n of nodes) {
      range.selectNodeContents(n);
      for (const r of Array.from(range.getClientRects())) if (r.height > 1) rects.push({ t: (r.top - base) / z, b: (r.bottom - base) / z });
    }
    for (const img of Array.from(el.querySelectorAll("img"))) {
      const r = img.getBoundingClientRect();
      if (r.height > 1) rects.push({ t: (r.top - base) / z, b: (r.bottom - base) / z });
    }
    rects.sort((a, b) => a.t - b.t);
    const lines: { t: number; b: number }[] = [];
    for (const r of rects) {
      const cur = lines[lines.length - 1];
      if (cur && r.t < cur.b - 2) cur.b = Math.max(cur.b, r.b);
      else lines.push({ ...r });
    }
    for (let k = MIN_LINES; k <= lines.length - MIN_LINES; k++) {
      const top = lines[k]!.t;
      const y = (lines[k - 1]!.b + top) / 2;
      const c: Cand = { y, fit: y, leaf: el, line: k };
      let at: { node: Text; off: number } | null = null;
      c.point = () => {
        // First character whose box starts on line k.
        const charTop = (n: Text, o: number) => { range.setStart(n, o); range.setEnd(n, o + 1); const r = range.getClientRects()[0]; return r ? (r.top - base) / z : -Infinity; };
        for (const n of nodes) {
          const len = n.nodeValue!.length;
          if (charTop(n, len - 1) < top - 1) continue;
          let lo = 0, hi = len - 1;
          while (lo < hi) { const mid = (lo + hi) >> 1; if (charTop(n, mid) >= top - 1) hi = mid; else lo = mid + 1; }
          at = { node: n, off: lo };
          return;
        }
      };
      c.insert = (h) => {
        if (!at) return;
        const { node, off } = at;
        const after = off > 0 ? node.splitText(off) : node;
        after.parentNode?.insertBefore(spacerEl("span", h), after);
      };
      out.push(c);
    }
  };

  // Candidate breaks between the rows of a table: the rows from the break on move to a new
  // fragment (same split group, columns locked to their measured widths).
  const tableCands = (t: HTMLTableElement, base: number, out: Cand[]): void => {
    const rc = (t.tBodies[0] as HTMLElement | undefined) ?? t;
    const rows = Array.from(rc.children).filter((r) => r.tagName === "TR") as HTMLTableRowElement[];
    if (rows.length < 2) return;
    // A row spanned into from above cannot start a fragment.
    const spannedTo = rows.map(() => 0);
    rows.forEach((r, k) => { for (const c of Array.from(r.cells)) for (let d = 1; d < c.rowSpan && k + d < rows.length; d++) spannedTo[k + d] = 1; });
    let lock: ReturnType<typeof readTableLock> | null = null;
    rows.forEach((row, k) => {
      if (k === 0 || spannedTo[k]) return;
      const y = (row.getBoundingClientRect().top - base) / z;
      out.push({
        y, fit: y,
        point: () => { if (!t.querySelector(`:scope > colgroup[${SPLITCOL_ATTR}]`)) lock ??= readTableLock(t, rows) ?? null; },
        insert: (h) => {
          if (lock && !t.querySelector(`:scope > colgroup[${SPLITCOL_ATTR}]`)) applyTableLock(t, lock);
          const gid = t.getAttribute(TSPLIT_ATTR) ?? "ts" + Math.random().toString(36).slice(2, 9);
          t.setAttribute(TSPLIT_ATTR, gid);
          const frag = t.cloneNode(false) as HTMLElement; // shell only (attrs + style)
          const cg = t.querySelector(`:scope > colgroup[${SPLITCOL_ATTR}]`);
          if (cg) frag.appendChild(cg.cloneNode(true));
          let dst: HTMLElement = frag;
          if (t.tBodies[0]) { dst = document.createElement("tbody"); frag.appendChild(dst); }
          for (let n: Element | null = row; n; ) { const next: Element | null = n.nextElementSibling; dst.appendChild(n); n = next; }
          t.after(spacerEl("div", h, false), frag);
        },
      });
    });
  };

  const isContainer = (el: Element): boolean => {
    if (!CONTAINER.has(el.tagName) || el.classList.length && el.tagName === "DIV") return false;
    const kids = Array.from(el.children);
    return kids.length > 0 && kids.every((c) => BLOCK_CHILD.has(c.tagName));
  };

  const cands = (el: Element, base: number, out: Cand[]): void => {
    if (isContainer(el)) {
      const ch = Array.from(el.children) as HTMLElement[];
      let prevBottom = 0;
      ch.forEach((c, j) => {
        const r = c.getBoundingClientRect();
        const t = (r.top - base) / z, b = (r.bottom - base) / z;
        if (j > 0 && r.height > 0) {
          const y = (prevBottom + t) / 2;
          out.push({ y, fit: prevBottom, insert: (h) => { c.before(spacerEl("div", h)); c.classList.add("docxedit-pagetop"); } });
        }
        if (c.tagName !== "TABLE") cands(c, base, out);
        prevBottom = Math.max(prevBottom, b);
      });
    } else lineCands(el, base, out);
  };

  const candsOf = (i: number): Cand[] => {
    let c = cache.get(i);
    if (!c) {
      c = [];
      const el = kids[i];
      if (el?.tagName === "TABLE") tableCands(el as HTMLTableElement, el.getBoundingClientRect().top, c);
      else if (el && SPLITTABLE.has(el.tagName) && el.getAttribute("contenteditable") !== "false" && !el.classList.contains("docx-pagebreak")) {
        cands(el, el.getBoundingClientRect().top, c);
        c.sort((a, b) => a.y - b.y);
      }
      cache.set(i, c);
    }
    return c;
  };

  const chosen = new Map<string, Cand>();
  const splitAt = (i: number, from: number, room: number): number | null => {
    const cs = candsOf(i);
    if (!cs.length) return null;
    // The break that started this part: a following break in the same paragraph keeps two lines.
    const prev = from > 0 ? cs.find((c) => Math.abs(c.y - from) < 0.5) : undefined;
    let best: Cand | undefined;
    for (const c of cs) {
      if (c.y <= from + 1) continue;
      if (c.fit - from > room) break;
      if (prev?.leaf && c.leaf === prev.leaf && c.line! - prev.line! < MIN_LINES) continue;
      best = c;
    }
    if (!best) return null;
    if (best.point) { best.point(); best.point = undefined; }
    chosen.set(`${i}:${best.y}`, best);
    return best.y;
  };

  /** Insert the spacers for the paginator's splits (write phase, after every measurement). */
  const apply = (splits: BlockSplit[]): void => {
    // Last first: a paragraph split twice keeps its earlier insertion point valid.
    for (const s of [...splits].reverse()) chosen.get(`${s.block}:${s.at}`)?.insert?.(Math.max(0, s.spacer));
  };

  return { splitAt, apply };
}
