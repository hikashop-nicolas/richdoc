import { t } from "./i18n";
import type { PageGeometry, PageSizeName } from "./types";

/** A column break marker (docx w:br type=column, doc 0x0E, odt fo:break-before=column). */
export const columnBreakHtml = (): string =>
  `<span class="docx-colbreak" contenteditable="false" data-rdoc-colbreak="1" data-label="${t("columnBreak").replace(/"/g, "&quot;")}"></span>`;

// Page geometry helpers. All measurements are CSS pixels at 96 dpi (1in = 96px).
// Pagination is a view concern: these sizes drive how a page is drawn, never what is saved.

const MM_PX = 96 / 25.4; // millimetres to px at 96 dpi
const IN_PX = 96; // inches to px

/** Named default page sizes, used when a document declares no geometry. */
export const PAGE_SIZES: Record<PageSizeName, { widthPx: number; heightPx: number }> = {
  a4: { widthPx: Math.round(210 * MM_PX), heightPx: Math.round(297 * MM_PX) }, // 794 x 1123
  letter: { widthPx: Math.round(8.5 * IN_PX), heightPx: Math.round(11 * IN_PX) }, // 816 x 1056
};

/** A default geometry for a named size with 1-inch margins all round. */
export function defaultPageGeometry(size: PageSizeName = "a4"): PageGeometry {
  const s = PAGE_SIZES[size];
  return { widthPx: s.widthPx, heightPx: s.heightPx, margin: { top: 96, right: 96, bottom: 96, left: 96 } };
}

// --- The paginator -----------------------------------------------------------
// Pure, DOM-free, so it unit-tests without layout. Given the measured height of each
// top-level block and the page metrics, it returns where to insert spacer gaps so the
// flow lands at each page's content top, plus how many page cards to draw.

export interface PageMetrics {
  /** Vertical distance between consecutive card tops: page height + the inter-page gap. */
  pageStep: number;
  /** Usable content height per page: page height minus top and bottom margins. */
  contentHeight: number;
  /** Extra space reserved at the bottom of a given page (e.g. for its footnotes), reducing how
      much body content fits there. */
  reserveOf?: (page: number) => number;
  /** Blocks kept on the same page as the block after them (headings, w:keepNext): such a
      block moves to the next page when it fits but the start of its follower does not. */
  keepWithNext?: ReadonlySet<number>;
  /** Where block `i` can break so that its part starting at `from` (px from the block's top) fills at
      most `room` px: the offset where the rest starts (> from), or null when it cannot break there
      (a single line, widow/orphan control, an indivisible block). */
  splitAt?: (i: number, from: number, room: number) => number | null;
  /** Blocks that, taller than a page and unbreakable here, run on from where they are instead of
      starting a new page (a table row Word would split across the pages). */
  flowOver?: ReadonlySet<number>;
}

/** A block broken across a page boundary: the part from `at` (px from its top) starts the next
    page, pushed down by a `spacer` px gap inserted inside the block. */
export interface BlockSplit {
  block: number;
  at: number;
  spacer: number;
}

export interface PaginationResult {
  /** blockIndex -> px height of an inert spacer inserted before that block. */
  spacerBefore: Map<number, number>;
  /** number of page cards to draw. */
  cardCount: number;
  /** the page each block landed on (same length as `heights`). */
  pageOfBlock: number[];
  /** each block's top offset from its page's content top, in px (same length as `heights`). */
  offsetInPage: number[];
  /** Blocks split across pages (only with `splitAt`), in document order. */
  splits: BlockSplit[];
  /** How far content reaches down each page, from its content top, in px. */
  usedOfPage: number[];
  /** What pushes each page's content to its top (index = page, none for page 0): the block
      whose spacer starts it, or the index in `splits` of the split that does. */
  pageStart: ({ block: number } | { split: number } | undefined)[];
}

const EPS = 1; // sub-pixel overflow tolerance
const KEEP_TAIL = 48; // how much of the follower must fit beside a kept block (about two lines)

/**
 * Greedy block-level fill. A block that does not fit moves to the next page, unless `splitAt`
 * breaks it at a line or child boundary so it fills the page and continues on the next ones.
 * A block taller than a page that cannot break overflows its card and the next block resumes
 * at the following card boundary (no negative gaps).
 * Indices in `forceBreakBefore` start a new page even if they would otherwise fit (used
 * for explicit/manual page breaks in the document).
 */
export function paginate(heights: number[], m: PageMetrics, forceBreakBefore?: ReadonlySet<number>): PaginationResult {
  const spacerBefore = new Map<number, number>();
  const pageOfBlock: number[] = [];
  const offsetInPage: number[] = [];
  const splits: BlockSplit[] = [];
  const usedOfPage: number[] = [];
  const pageStart: PaginationResult["pageStart"] = [];
  if (m.contentHeight <= 0 || m.pageStep <= 0)
    return { spacerBefore, cardCount: 1, pageOfBlock: heights.map(() => 0), offsetInPage: heights.map(() => 0), splits, usedOfPage, pageStart };
  const reach = (p: number, y: number) => { usedOfPage[p] = Math.max(usedOfPage[p] ?? 0, y - p * m.pageStep); };
  const bottomOf = (p: number) => p * m.pageStep + m.contentHeight - (m.reserveOf?.(p) ?? 0);

  let localY = 0; // doc-local y where the next block goes (y=0 is page 0 content top)
  let page = 0;
  let carry = 0; // a flow-over block's spill: its spacer-free end lies this far above localY
  for (let i = 0; i < heights.length; i++) {
    const h = heights[i] ?? 0;
    if (carry) { spacerBefore.set(i, carry); carry = 0; }
    const pageBottom = page * m.pageStep + m.contentHeight - (m.reserveOf?.(page) ?? 0);
    const pageTop = page * m.pageStep;
    let forced = forceBreakBefore?.has(i) ?? false;
    if (!forced && localY > pageTop && m.keepWithNext?.has(i) && i + 1 < heights.length) {
      // The kept chain (this block, any kept blocks after it, then the start of the follower).
      let total = h;
      for (let j = i + 1; j < heights.length; j++) {
        const hj = heights[j] ?? 0;
        if (!m.keepWithNext.has(j) || forceBreakBefore?.has(j)) { if (!forceBreakBefore?.has(j)) total += Math.min(hj, KEEP_TAIL); break; }
        total += hj;
      }
      if (total <= m.contentHeight && localY + total > pageBottom + EPS) forced = true;
    }
    // A block that does not fit breaks here when it can, filling this page first.
    let from = 0;
    if (!forced && localY > pageTop && localY + h > pageBottom + EPS && m.splitAt) {
      const at = m.splitAt(i, 0, pageBottom - localY);
      if (at != null && at > 0 && at < h) {
        pageOfBlock[i] = page;
        offsetInPage[i] = localY - page * m.pageStep;
        reach(page, localY + at);
        page += 1;
        pageStart[page] = { split: splits.length };
        splits.push({ block: i, at, spacer: page * m.pageStep - (localY + at) });
        localY = page * m.pageStep;
        from = at;
      }
    }
    const runOn = !forced && h > m.contentHeight + EPS && !!m.flowOver?.has(i);
    if (from === 0 && localY > pageTop && !runOn && (forced || localY + h > pageBottom + EPS)) {
      // Start a new page: a forced break always advances; otherwise only when the block
      // does not fit. Advance to the next card boundary at or below the current y (covers
      // a prior oversized block that overran).
      const nextPage = Math.max(page + 1, Math.ceil(localY / m.pageStep));
      const spacer = nextPage * m.pageStep - localY;
      if (spacer > 0) { spacerBefore.set(i, (spacerBefore.get(i) ?? 0) + spacer); pageStart[nextPage] = { block: i }; }
      page = nextPage;
      localY = page * m.pageStep;
    }
    if (from === 0) {
      pageOfBlock[i] = page;
      offsetInPage[i] = localY - page * m.pageStep;
    }
    // The rest of a block still taller than its page breaks again, page by page.
    while (m.splitAt && localY + (h - from) > bottomOf(page) + EPS) {
      const at = m.splitAt(i, from, bottomOf(page) - localY);
      if (at == null || at <= from || at >= h) break;
      const y = localY + (at - from);
      reach(page, y);
      page += 1;
      pageStart[page] = { split: splits.length };
      splits.push({ block: i, at, spacer: page * m.pageStep - y });
      localY = page * m.pageStep;
      from = at;
    }
    localY += h - from;
    reach(page, localY);
    // What a flow-over block shows past its page foot continues on the next pages, as a split row would.
    let over = runOn ? localY - bottomOf(page) : 0;
    if (over > EPS) {
      const end = localY;
      for (page++; over > m.contentHeight; page++) over -= m.contentHeight;
      localY = page * m.pageStep + over;
      carry = localY - end;
      reach(page, localY);
    }
  }
  const cardCount = Math.max(page + 1, Math.ceil(localY / m.pageStep) || 1);
  return { spacerBefore, cardCount, pageOfBlock, offsetInPage, splits, usedOfPage, pageStart };
}
