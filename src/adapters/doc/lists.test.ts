import { describe, expect, it } from "vitest";
import { readCfb, writeCfb } from "./cfb";
import { FC, parseFib } from "./fib";
import { ListNumberer, parseDocLists, type DocListLevel, type DocLists } from "./lists";
import { docToHtml } from "./read";
import { htmlToDoc } from "./write";

const lvl = (nfc: number, text: string, nums: number[], extra: Partial<DocListLevel> = {}): DocListLevel => ({
  start: 1, nfc, legal: false, noRestart: false, restartLim: 0, nums, follow: 0, text, raw: new Uint8Array(0), fonts: [], ...extra,
});

describe("ListNumberer", () => {
  it("numbers nested levels and restarts a level after a higher one", () => {
    const levels = [lvl(0, "\x00.", [1]), lvl(0, "\x00.\x01.", [1, 3]), ...Array.from({ length: 7 }, () => lvl(4, "\x02)", [1]))];
    const lists: DocLists = { lists: [{ lsid: 7, raw: new Uint8Array(28), levels }], lfos: [{ lsid: 7, raw: new Uint8Array(16), data: new Uint8Array(4), starts: new Map(), formats: new Map(), dataLevels: [] }] };
    const n = new ListNumberer(lists);
    const seq = [0, 1, 1, 0, 1].map((l) => n.next(1, l)!.text);
    expect(seq).toEqual(["1.", "1.1.", "1.2.", "2.", "2.1."]);
  });

  it("applies a list override's start", () => {
    const levels = [lvl(2, "\x00)", [1])];
    const lfo = (starts: Map<number, number>) => ({ lsid: 3, raw: new Uint8Array(16), data: new Uint8Array(4), starts, formats: new Map(), dataLevels: [] });
    const n = new ListNumberer({ lists: [{ lsid: 3, raw: new Uint8Array(28), levels }], lfos: [lfo(new Map()), lfo(new Map([[0, 4]]))] });
    expect([n.next(1, 0)!.text, n.next(1, 0)!.text, n.next(2, 0)!.text]).toEqual(["i)", "ii)", "iv)"]);
  });
});

// A .doc whose numbered list is lower roman: the first level of the list our writer gives the
// <ol> (after its shared bulleted and numbered lists), patched to nfc 2.
function romanListDoc(): Uint8Array {
  const s = readCfb(htmlToDoc("<ol><li>one</li><li>two</li></ol>"));
  const wd = s.get("WordDocument")!;
  const fib = parseFib(wd);
  const table = s.get(fib.tableStream)!.slice();
  const lst = fib.fc(FC.plfLst);
  const lists = parseDocLists(table, lst, fib.fc(FC.plfLfo))!;
  const cLst = lists.lists.length;
  const lvlBytes = (k: number) => lists.lists[k]!.levels.reduce((n, l) => n + l.raw.length, 0);
  const numbered = lst.fc + 2 + cLst * 28 + lvlBytes(0) + lvlBytes(1); // the <ol>'s own list
  table[numbered + 4] = 2; // nfc: lower roman
  return writeCfb([...s].map(([name, data]) => ({ name, data: name === fib.tableStream ? table : data })));
}

describe("list definitions on save", () => {
  it("keeps a source list's number format", () => {
    const src = romanListDoc();
    const html = docToHtml(src);
    expect(html).toContain("list-style-type:'ii. '");
    const saved = docToHtml(htmlToDoc(html.replace("one", "one!"), undefined, undefined, undefined, undefined, { source: src }));
    expect(saved).toContain("one!");
    expect(saved).toContain("list-style-type:'ii. '");
  });

  it("does not grow the list table on re-save", () => {
    const counts = (doc: Uint8Array) => {
      const s = readCfb(doc);
      const fib = parseFib(s.get("WordDocument")!);
      const l = parseDocLists(s.get(fib.tableStream)!, fib.fc(FC.plfLst), fib.fc(FC.plfLfo))!;
      return [l.lists.length, l.lfos.length];
    };
    const first = htmlToDoc("<ul><li>a</li></ul><ol><li>one</li><li>two</li></ol>");
    const second = htmlToDoc(docToHtml(first), undefined, undefined, undefined, undefined, { source: first });
    const third = htmlToDoc(docToHtml(second).replace("two", "two!"), undefined, undefined, undefined, undefined, { source: second });
    expect(counts(second)).toEqual(counts(first));
    expect(counts(third)).toEqual(counts(first));
    expect(docToHtml(third)).toContain("two!");
    // A list added on re-save gets one new definition, not the whole set.
    const added = htmlToDoc(docToHtml(second) + "<ol><li>new</li></ol>", undefined, undefined, undefined, undefined, { source: second });
    expect(counts(added)[1]).toBeLessThanOrEqual(counts(first)[1] + 1);
  });
});
