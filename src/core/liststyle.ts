// List styles chosen in the editor, shared by the display and the three writers. A <ul>/<ol>
// carries its level's format in data-rdoc-lfmt and its label in data-rdoc-ltext, in Word's
// lvlText form: %1..%9 stand for the counters of levels 1..9, a bullet is its glyph. A
// multilevel choice also names its preset on the outermost list (data-rdoc-lmulti), so a list
// nested later gets that preset's level.
import { formatNumber } from "./listnum";

export type LvlFmt = "bullet" | "decimal" | "lowerLetter" | "upperLetter" | "lowerRoman" | "upperRoman";
export interface LevelSpec { fmt: LvlFmt; text: string }
export interface ListPreset { id: string; kind: "bullet" | "number" | "multi"; label: string; levels: LevelSpec[] }

const LEVELS = 9;
const BULLETS = ["•", "◦", "▪"];
const lv = (fmt: LvlFmt, text: string): LevelSpec => ({ fmt, text });
const per = (f: (l: number) => LevelSpec): LevelSpec[] => Array.from({ length: LEVELS }, (_, l) => f(l));
const single = (fmt: LvlFmt, text: (l: number) => string) => per((l) => lv(fmt, text(l)));

/** The presets offered by the list menu. A single-level preset styles the caret's own list. */
export const LIST_PRESETS: ListPreset[] = [
  { id: "disc", kind: "bullet", label: "•", levels: single("bullet", () => "•") },
  { id: "circle", kind: "bullet", label: "◦", levels: single("bullet", () => "◦") },
  { id: "square", kind: "bullet", label: "▪", levels: single("bullet", () => "▪") },
  { id: "dash", kind: "bullet", label: "–", levels: single("bullet", () => "–") },
  { id: "arrow", kind: "bullet", label: "➢", levels: single("bullet", () => "➢") },
  { id: "check", kind: "bullet", label: "✓", levels: single("bullet", () => "✓") },
  { id: "decimal", kind: "number", label: "1.", levels: single("decimal", (l) => `%${l + 1}.`) },
  { id: "decimal-paren", kind: "number", label: "1)", levels: single("decimal", (l) => `%${l + 1})`) },
  { id: "lower-letter", kind: "number", label: "a.", levels: single("lowerLetter", (l) => `%${l + 1}.`) },
  { id: "upper-letter", kind: "number", label: "A.", levels: single("upperLetter", (l) => `%${l + 1}.`) },
  { id: "lower-roman", kind: "number", label: "i.", levels: single("lowerRoman", (l) => `%${l + 1}.`) },
  { id: "upper-roman", kind: "number", label: "I.", levels: single("upperRoman", (l) => `%${l + 1}.`) },
  { id: "multi-number", kind: "multi", label: "1. a. i.", levels: per((l) => lv((["decimal", "lowerLetter", "lowerRoman"] as const)[l % 3]!, `%${l + 1}.`)) },
  { id: "multi-legal", kind: "multi", label: "1. 1.1. 1.1.1.", levels: per((l) => lv("decimal", Array.from({ length: l + 1 }, (_, k) => `%${k + 1}.`).join(""))) },
  { id: "multi-outline", kind: "multi", label: "I. A. 1. a.", levels: per((l) => lv((["upperRoman", "upperLetter", "decimal", "lowerLetter", "lowerRoman"] as const)[l % 5]!, l % 5 === 4 ? `(%${l + 1})` : `%${l + 1}.`)) },
  { id: "multi-bullet", kind: "multi", label: "• ◦ ▪", levels: per((l) => lv("bullet", BULLETS[l % 3]!)) },
];
export const presetById = (id: string | null | undefined): ListPreset | undefined => LIST_PRESETS.find((p) => p.id === id);
/** A one-level preset the user defined: a bullet symbol, or a number format with its label (%1 = the number). */
export function customPreset(fmt: LvlFmt, text: string): ListPreset {
  const t = fmt === "bullet" ? Array.from(text.trim())[0] ?? "•" : text.includes("%1") ? text : `%1${text}`;
  return { id: "custom", kind: fmt === "bullet" ? "bullet" : "number", label: t, levels: single(fmt, (l) => (fmt === "bullet" ? t : t.replace(/%1/g, `%${l + 1}`))) };
}

/** After Tab / Shift+Tab moved an item: take the indent of an item already at its new level, so a
 *  demoted item lines up with the file's own level-2 items. */
export function matchLevelIndent(li: HTMLElement): void {
  const list = li.parentElement;
  if (!list) return;
  const depth = listDepth(list);
  const peerIn = (scope: Element): HTMLElement | undefined =>
    Array.from(scope.querySelectorAll<HTMLElement>("li")).find((x) => x !== li && x.parentElement && listDepth(x.parentElement) === depth && !li.contains(x) && x.style.marginLeft !== "");
  const peer = Array.from(list.children).find((x): x is HTMLElement => x !== li && x.tagName === "LI" && (x as HTMLElement).style.marginLeft !== "") ?? peerIn(rootList(list));
  if (!peer) return;
  li.style.marginLeft = peer.style.marginLeft;
  li.style.textIndent = peer.style.textIndent;
}

/** What a list level shows when nothing was chosen: bullets cycle, numbers go 1. a. i. */
export function defaultLevel(ordered: boolean, level: number): LevelSpec {
  return ordered ? lv((["decimal", "lowerLetter", "lowerRoman"] as const)[level % 3]!, `%${level + 1}.`) : lv("bullet", BULLETS[level % 3]!);
}

const isList = (el: Element | null): el is HTMLElement => !!el && /^(UL|OL)$/.test(el.tagName);
/** How deep a list sits among lists (0 = outermost). */
export function listDepth(list: Element): number {
  let d = 0;
  for (let p = list.parentElement; p; p = p.parentElement) if (isList(p)) d++;
  return d;
}
/** The outermost list holding this one. */
export function rootList(list: HTMLElement): HTMLElement {
  let top = list;
  for (let p = list.parentElement; p; p = p.parentElement) if (isList(p)) top = p;
  return top;
}
/** A list's own level spec, if one was chosen. */
export function ownLevel(list: Element): LevelSpec | null {
  const fmt = list.getAttribute("data-rdoc-lfmt") as LvlFmt | null;
  const text = list.getAttribute("data-rdoc-ltext");
  return fmt && text != null ? { fmt, text } : null;
}
/** Whether any list of the tree has a chosen style. */
export function isStyledTree(top: Element): boolean {
  return top.hasAttribute("data-rdoc-lfmt") || !!top.querySelector("[data-rdoc-lfmt]");
}
/** The nine levels of a tree: each level from its first list with a chosen style, else the
 *  multilevel preset, else the default for that list's kind. */
export function treeLevels(top: Element): LevelSpec[] {
  const out: (LevelSpec | undefined)[] = [];
  const kind: (boolean | undefined)[] = [];
  const walk = (list: Element, d: number): void => {
    if (d >= LEVELS) return;
    out[d] ??= ownLevel(list) ?? undefined;
    kind[d] ??= list.tagName === "OL";
    for (const li of Array.from(list.children)) {
      if (isList(li)) walk(li, d + 1);
      else for (const c of Array.from(li.children)) if (isList(c)) walk(c, d + 1);
    }
  };
  walk(top, 0);
  const multi = presetById(top.getAttribute("data-rdoc-lmulti"));
  return Array.from({ length: LEVELS }, (_, d) => out[d] ?? multi?.levels[d] ?? defaultLevel(kind[d] ?? top.tagName === "OL", d));
}

const NFC: Record<LvlFmt, number> = { decimal: 0, upperRoman: 1, lowerRoman: 2, upperLetter: 3, lowerLetter: 4, bullet: 23 };
/** Word's number format code for a level format. */
export const nfcOf = (f: LvlFmt): number => NFC[f];

/** A label from a level's text and the counters of levels 1..9. */
export function levelLabel(levels: LevelSpec[], d: number, counters: number[]): string {
  const spec = levels[d]!;
  if (spec.fmt === "bullet") return spec.text;
  return spec.text.replace(/%([1-9])/g, (_, k) => {
    const i = Number(k) - 1;
    const f = levels[i]?.fmt ?? "decimal";
    return formatNumber(counters[i] ?? 1, f === "bullet" ? 0 : NFC[f]);
  });
}

/** Set a list to a preset: a single-level one styles this list only, a multilevel one the
 *  whole tree. A bullet preset makes the list a <ul>, a number preset an <ol>. Item
 *  numbering read from the file is dropped so the writers use the chosen style. Returns the
 *  list that now holds the caret's items (it may have been replaced). */
export function applyListPreset(list: HTMLElement, preset: ListPreset): HTMLElement {
  const retag = (el: HTMLElement, ordered: boolean): HTMLElement => {
    if ((el.tagName === "OL") === ordered) return el;
    const n = el.ownerDocument.createElement(ordered ? "ol" : "ul");
    for (const a of Array.from(el.attributes)) if (a.name !== "start" || ordered) n.setAttribute(a.name, a.value);
    while (el.firstChild) n.appendChild(el.firstChild);
    el.replaceWith(n);
    return n;
  };
  const set = (el: HTMLElement, spec: LevelSpec): HTMLElement => {
    const n = retag(el, spec.fmt !== "bullet");
    n.setAttribute("data-rdoc-lfmt", spec.fmt);
    n.setAttribute("data-rdoc-ltext", spec.text);
    for (const li of Array.from(n.children)) {
      if (li.tagName !== "LI") continue;
      for (const a of ["data-docx-numid", "data-rdoc-num", "data-doc-ilfo", "data-doc-ilvl", "data-doc-lstyle", "data-doc-hstyle"]) li.removeAttribute(a);
      (li as HTMLElement).style.removeProperty("list-style-type");
      for (const c of Array.from(li.classList)) if (c.startsWith("rdoc-num-")) li.classList.remove(c);
    }
    return n;
  };
  if (preset.kind !== "multi") return set(list, preset.levels[listDepth(list)]!);
  let top = rootList(list);
  const lists = [top, ...Array.from(top.querySelectorAll<HTMLElement>("ul, ol"))];
  let mine = list;
  for (const el of lists) {
    const n = set(el, preset.levels[Math.min(LEVELS - 1, listDepth(el))]!);
    if (el === top) top = n;
    if (el === list) mine = n;
  }
  top.setAttribute("data-rdoc-lmulti", preset.id);
  return mine;
}

/** Give a list nested by Tab the level its tree's multilevel preset defines, if any. */
export function styleNewSublist(sub: HTMLElement): void {
  const multi = presetById(rootList(sub).getAttribute("data-rdoc-lmulti"));
  if (!multi) return;
  const spec = multi.levels[Math.min(LEVELS - 1, listDepth(sub))]!;
  sub.setAttribute("data-rdoc-lfmt", spec.fmt);
  sub.setAttribute("data-rdoc-ltext", spec.text);
}

let probe: HTMLElement | null = null;
const cssString = (s: string): string => `"${s.replace(/\\/g, "\\\\").replace(/"/g, '\\"')}"`;
/** Show the chosen labels: every item of a styled tree gets its label as its marker. */
export function labelStyledLists(root: HTMLElement): void {
  const tops = Array.from(root.querySelectorAll<HTMLElement>("ul, ol")).filter((l) => !l.parentElement?.closest("ul, ol") && isStyledTree(l));
  for (const top of tops) {
    const levels = treeLevels(top);
    const counters: number[] = [];
    const walk = (list: Element, d: number): void => {
      const start = d === 0 && list.tagName === "OL" ? Math.max(1, parseInt(list.getAttribute("start") || "1", 10) || 1) : 1;
      counters[d] = start - 1;
      for (const li of Array.from(list.children)) {
        if (isList(li)) { walk(li, d + 1); continue; }
        if (li.tagName !== "LI") continue;
        counters[d]!++;
        for (let k = d + 1; k < LEVELS; k++) counters[k] = 0;
        probe ??= document.createElement("span");
        probe.style.listStyleType = cssString(`${levelLabel(levels, Math.min(d, LEVELS - 1), counters)} `);
        const want = probe.style.listStyleType;
        if (want && (li as HTMLElement).style.listStyleType !== want) (li as HTMLElement).style.listStyleType = want;
        for (const c of Array.from(li.children)) if (isList(c)) walk(c, d + 1);
      }
    };
    walk(top, 0);
  }
}

/** A .doc item keeps its level in data-doc-ilvl: move it with the item, and borrow the live
 *  label template of an item already at the new level of the same list (else drop it). */
export function shiftItemLevel(li: HTMLElement, dir: 1 | -1): void {
  const ilvl = li.getAttribute("data-doc-ilvl");
  if (ilvl == null) return;
  const v = Math.max(0, Math.min(LEVELS - 1, Number(ilvl) + dir));
  li.setAttribute("data-doc-ilvl", String(v));
  const raw = li.getAttribute("data-rdoc-num");
  if (!raw) return;
  try {
    const spec = JSON.parse(raw) as { l: unknown; v: number };
    const root = li.closest(".docxedit-doc") ?? li.ownerDocument.body;
    const peer = Array.from(root.querySelectorAll<HTMLElement>("[data-rdoc-num]")).find((e) => {
      if (e === li) return false;
      try { const s = JSON.parse(e.getAttribute("data-rdoc-num")!) as { l: unknown; v: number }; return s.l === spec.l && s.v === v; } catch { return false; }
    });
    if (peer) li.setAttribute("data-rdoc-num", peer.getAttribute("data-rdoc-num")!);
    else { li.removeAttribute("data-rdoc-num"); li.style.removeProperty("list-style-type"); }
  } catch { /* not a template */ }
}
