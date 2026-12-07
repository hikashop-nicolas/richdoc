import { describe, expect, it } from "vitest";
import { defaultPageGeometry, PAGE_SIZES, paginate } from "./page";

describe("page geometry defaults", () => {
  it("A4 and Letter sizes in px at 96 dpi", () => {
    expect(PAGE_SIZES.a4).toEqual({ widthPx: 794, heightPx: 1123 });
    expect(PAGE_SIZES.letter).toEqual({ widthPx: 816, heightPx: 1056 });
    expect(defaultPageGeometry("a4").margin).toEqual({ top: 96, right: 96, bottom: 96, left: 96 });
    expect(defaultPageGeometry().widthPx).toBe(794); // default is A4
  });
});

describe("paginate", () => {
  const M = { pageStep: 1100, contentHeight: 1000 };

  it("keeps everything on one page when it fits", () => {
    const r = paginate([100, 100, 100], M);
    expect(r.spacerBefore.size).toBe(0);
    expect(r.cardCount).toBe(1);
  });

  it("breaks before the block that would overflow", () => {
    const r = paginate([400, 400, 400, 400], M);
    // page 0 holds blocks 0,1 (800); block 2 would make 1200 > 1000 -> next page
    expect([...r.spacerBefore.keys()]).toEqual([2]);
    expect(r.spacerBefore.get(2)).toBe(300); // 1*1100 - 800
    expect(r.cardCount).toBe(2);
  });

  it("an oversized block overflows its card; the next block resumes after it", () => {
    const r = paginate([1500, 200], M);
    // block 0 (1500) overflows page 0 into card 1; block 1 must land on card 2
    expect(r.spacerBefore.get(1)).toBe(700); // 2*1100 - 1500
    expect(r.cardCount).toBe(3);
  });

  it("a single oversized block still draws enough cards", () => {
    const r = paginate([1500], M);
    expect(r.spacerBefore.size).toBe(0);
    expect(r.cardCount).toBe(2); // ceil(1500/1100)
  });

  it("a forced break starts a new page even when the block fits", () => {
    // blocks of 100 all fit on page 0, but a forced break before block 2 splits them
    const r = paginate([100, 100, 100, 100], M, new Set([2]));
    expect(r.spacerBefore.get(2)).toBe(900); // 1*1100 - 200
    expect(r.cardCount).toBe(2);
  });

  it("a forced break at index 0 (page already empty) does nothing", () => {
    const r = paginate([100, 100], M, new Set([0]));
    expect(r.spacerBefore.size).toBe(0);
    expect(r.cardCount).toBe(1);
  });

  it("empty document is one card", () => {
    const r = paginate([], M);
    expect(r.cardCount).toBe(1);
    expect(r.spacerBefore.size).toBe(0);
  });

  it("degenerate metrics fall back to a single card", () => {
    expect(paginate([100, 100], { pageStep: 0, contentHeight: 0 }).cardCount).toBe(1);
  });
});

describe("paginate keep-with-next", () => {
  const m = { pageStep: 1100, contentHeight: 1000 };
  it("moves a heading to the next page when its paragraph cannot start beside it", () => {
    // 940px of text, then a 40px heading that fits, then a 200px paragraph that does not.
    const r = paginate([940, 40, 200], { ...m, keepWithNext: new Set([1]) });
    expect(r.pageOfBlock).toEqual([0, 1, 1]);
  });
  it("leaves the heading when the start of its paragraph fits", () => {
    const r = paginate([880, 40, 200], { ...m, keepWithNext: new Set([1]) });
    expect(r.pageOfBlock).toEqual([0, 0, 1]); // 880+40+48 <= 1000
  });
  it("keeps a chain of kept blocks together, and gives up on one taller than a page", () => {
    expect(paginate([850, 60, 60, 200], { ...m, keepWithNext: new Set([1, 2]) }).pageOfBlock).toEqual([0, 1, 1, 1]);
    expect(paginate([100, 990, 200], { ...m, keepWithNext: new Set([1]) }).pageOfBlock).toEqual([0, 1, 2]);
  });
});

describe("paginate block splits", () => {
  // 100px pages, no gap: a block of 10px lines can break after any line.
  const lines = (from: number, room: number) => { const at = from + Math.floor(room / 10) * 10; return at > from ? at : null; };
  it("fills the page with the start of a block that does not fit, then continues", () => {
    const r = paginate([60, 80], { pageStep: 100, contentHeight: 100, splitAt: (i, from, room) => (i === 1 ? lines(from, room) : null) });
    expect(r.splits).toEqual([{ block: 1, at: 40, spacer: 0 }]);
    expect(r.spacerBefore.size).toBe(0);
    expect(r.pageOfBlock).toEqual([0, 0]);
    expect(r.cardCount).toBe(2);
  });
  it("breaks a block taller than several pages page by page", () => {
    const r = paginate([250], { pageStep: 120, contentHeight: 100, splitAt: (_i, from, room) => lines(from, room) });
    expect(r.splits.map((s) => s.at)).toEqual([100, 200]);
    expect(r.splits.map((s) => s.spacer)).toEqual([20, 20]);
    expect(r.cardCount).toBe(3);
  });
  it("runs a flow-over block taller than a page on from where it starts", () => {
    const r = paginate([30, 150, 20], { pageStep: 120, contentHeight: 100, splitAt: () => null, flowOver: new Set([1]) });
    expect(r.spacerBefore.has(1)).toBe(false);
    expect(r.pageOfBlock).toEqual([0, 0, 1]);
    expect(r.spacerBefore.get(2)).toBe(20); // its 80px spill sits below page 1's top, past the 20px gap
    expect(r.cardCount).toBe(2);
  });
  it("moves the block whole when it cannot break", () => {
    const r = paginate([60, 80], { pageStep: 100, contentHeight: 100, splitAt: () => null });
    expect(r.splits).toEqual([]);
    expect(r.spacerBefore.get(1)).toBe(40);
  });
});

describe("paginate page fill", () => {
  it("reports how far each page is filled and what starts it", () => {
    const r = paginate([60, 80, 30], { pageStep: 120, contentHeight: 100 });
    expect(r.usedOfPage).toEqual([60, 80, 30]);
    expect(r.pageStart[1]).toEqual({ block: 1 });
    const s = paginate([60, 80], { pageStep: 120, contentHeight: 100, splitAt: (_i, from, room) => from + Math.floor(room / 10) * 10 || null });
    expect(s.pageStart[1]).toEqual({ split: 0 });
    expect(s.usedOfPage).toEqual([100, 40]);
  });
});
