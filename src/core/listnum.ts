// Live list numbers. A numbered item read from a file can carry data-rdoc-num, a template of
// its label; renumberLists recomputes every label in document order after an edit.

const ROMAN: [number, string][] = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
const roman = (n: number): string => { let s = ""; for (const [v, r] of ROMAN) while (n >= v) { s += r; n -= v; } return s; };
const letters = (n: number): string => { const c = String.fromCharCode(97 + ((n - 1) % 26)); return c.repeat(Math.floor((n - 1) / 26) + 1); };
const CJK_DIGITS = "〇一二三四五六七八九";
const cjkCount = (n: number): string => {
  if (n <= 0) return String(n);
  if (n < 10) return CJK_DIGITS[n]!;
  if (n < 100) { const t = Math.floor(n / 10), u = n % 10; return (t > 1 ? CJK_DIGITS[t] : "") + "十" + (u ? CJK_DIGITS[u] : ""); }
  return String(n).split("").map((c) => CJK_DIGITS[+c]).join("");
};
const fullWidth = (s: string): string => s.replace(/[0-9]/g, (c) => String.fromCharCode(c.charCodeAt(0) + 0xfee0));
const cycle = (set: string, n: number): string => set[(n - 1) % set.length] ?? String(n);
const AIUEO = "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン";
const IROHA = "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス";

/** A counter value in a Word number format. */
export function formatNumber(n: number, nfc: number): string {
  switch (nfc) {
    case 1: return roman(n).toUpperCase();
    case 2: return roman(n);
    case 3: return letters(n).toUpperCase();
    case 4: return letters(n);
    case 5: { const s = n % 100 >= 11 && n % 100 <= 13 ? "th" : (["th", "st", "nd", "rd"][n % 10] ?? "th"); return `${n}${s}`; }
    case 10: return String(n).split("").map((c) => CJK_DIGITS[+c]).join("");
    case 11: case 37: case 33: case 39: case 35: return cjkCount(n);
    case 12: return cycle(AIUEO, n);
    case 13: return cycle(IROHA, n);
    case 14: case 19: return fullWidth(String(n));
    case 18: return n >= 1 && n <= 20 ? String.fromCharCode(0x245f + n) : String(n);
    case 22: return n < 10 ? `0${n}` : String(n);
    case 30: return cycle("甲乙丙丁戊己庚辛壬癸", n);
    case 31: return cycle("子丑寅卯辰巳午未申酉戌亥", n);
    case 23: case 255: return "";
    default: return String(n);
  }
}

/** A label template: list key, level, own start, literal and [level, format, start] parts,
 *  levels a start override resets (r) and deeper levels this one does not reset (k). */
export interface NumSpec {
  l: number | string;
  v: number;
  s: number;
  t: (string | [number, number, number])[];
  r?: number[];
  k?: number[];
}

let probe: HTMLElement | null = null;
const cssString = (s: string): string => `"${s.replace(/\\/g, "\\\\").replace(/"/g, '\\"').replace(/\t/g, " ")}"`;

/** Recompute the label of every templated item under root, in document order. */
export function renumberLists(root: HTMLElement): void {
  const counters = new Map<string, (number | undefined)[]>();
  for (const el of Array.from(root.querySelectorAll<HTMLElement>("[data-rdoc-num]"))) {
    let s: NumSpec;
    try { s = JSON.parse(el.getAttribute("data-rdoc-num")!) as NumSpec; } catch { continue; }
    const key = String(s.l);
    let c = counters.get(key);
    if (!c) counters.set(key, (c = []));
    for (const k of s.r ?? []) c[k] = undefined;
    c[s.v] = c[s.v] == null ? s.s : c[s.v]! + 1;
    for (let k = s.v + 1; k < 9; k++) if (!s.k?.includes(k)) c[k] = undefined;
    const text = s.t.map((x) => (typeof x === "string" ? x : formatNumber(c![x[0]] ?? x[2], x[1]))).join("");
    if (el.tagName === "LI") {
      probe ??= document.createElement("span");
      probe.style.listStyleType = text.trim() ? cssString(text) : "none";
      const want = probe.style.listStyleType;
      if (want && el.style.listStyleType !== want) el.style.listStyleType = want;
    } else {
      const label = el.querySelector<HTMLElement>(":scope > .doc-numlabel");
      if (label && label.textContent !== text) label.textContent = text;
    }
  }
}
