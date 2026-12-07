// Field formats as Word writes them in a field instruction: "\@ pattern" for a date or time,
// "\* roman" and friends for a number. Every adapter stores them as data-field-fmt.
import { getLocale } from "./i18n";

/** The page number format token (as formatPageNumber takes) a "\*" switch asks for. */
export function numFmtOf(sw: string | null | undefined): string | undefined {
  const m = /\\\*\s*(\w+)/.exec(sw ?? "");
  if (!m) return undefined;
  const v = m[1]!;
  if (v === "roman") return "lowerRoman";
  if (v === "ROMAN") return "upperRoman";
  if (v === "alphabetic") return "lowerLetter";
  if (v === "ALPHABETIC") return "upperLetter";
  if (/^arabic$/i.test(v)) return "decimal";
  return undefined;
}

/** The "\*" switch for a page number format token. */
export function numSwitch(fmt: string): string {
  return { lowerRoman: "\\* roman", upperRoman: "\\* ROMAN", lowerLetter: "\\* alphabetic", upperLetter: "\\* ALPHABETIC" }[fmt] ?? "\\* Arabic";
}

/** The date/time pattern of a "\@" switch, quoted or not. */
export function datePatternOf(sw: string | null | undefined): string | undefined {
  const m = /\\@\s*(?:"([^"]*)"|(\S+))/.exec(sw ?? "");
  return m ? (m[1] ?? m[2]) : undefined;
}

/** The "\@" switch for a date/time pattern. */
export function dateSwitch(pattern: string): string {
  return `\\@ "${pattern}"`;
}

/** Text in the case a "\* Upper / Lower / FirstCap / Caps" switch asks for. */
export function applyCase(text: string, sw: string | null | undefined): string {
  const m = /\\\*\s*(upper|lower|firstcap|caps)\b/i.exec(sw ?? "");
  if (!m) return text;
  const k = m[1]!.toLowerCase();
  if (k === "upper") return text.toUpperCase();
  if (k === "lower") return text.toLowerCase();
  if (k === "firstcap") return text.charAt(0).toUpperCase() + text.slice(1);
  return text.replace(/(^|\s)(\S)/g, (_, a: string, b: string) => a + b.toUpperCase());
}

/** A FILENAME result: the name alone, or with "\p" the path too (the shown one's folder kept
 *  when only a bare name is known). */
export function fileNameValue(name: string, sw: string | null | undefined, shown: string): string {
  if (!/\\p\b/i.test(sw ?? "")) return name.replace(/^.*[\\/]/, "");
  if (/[\\/]/.test(name)) return name;
  const dir = /^(.*[\\/])[^\\/]*$/.exec(shown);
  return dir ? dir[1] + name : name;
}

/** The language date fields are written in: the document's, else the UI's. */
export function fieldLang(docLang?: string): string {
  try {
    if (docLang && Intl.getCanonicalLocales(docLang).length) return docLang;
  } catch {
    // a tag Intl rejects (e.g. "x-none") falls back to the UI language
  }
  return getLocale();
}

/** A month or weekday name in a language; a month next to a day number takes its in-date
 *  form (genitive in Russian or Polish), a lone one its standalone form. */
export function dateName(d: Date, what: "MMMM" | "MMM" | "dddd" | "ddd", lang: string, withDay = false): string {
  const long = what.length === 4;
  const opts: Intl.DateTimeFormatOptions = what[0] === "M" ? { month: long ? "long" : "short" } : { weekday: long ? "long" : "short" };
  if (withDay && what[0] === "M") opts.day = "numeric";
  try {
    const parts = new Intl.DateTimeFormat(lang, { ...opts, timeZone: "UTC" }).formatToParts(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
    const i = parts.findIndex((p) => p.type === (what[0] === "M" ? "month" : "weekday"));
    const v = parts[i]?.value ?? "", next = parts[i + 1];
    // A numeric month keeps its counter (ja/zh "9月", ko "9월").
    return /^\d+$/.test(v) && next?.type === "literal" && /^[^\d\s,./-]+$/.test(next.value.trim()) ? v + next.value.trim() : v;
  } catch {
    return lang === "en" ? "" : dateName(d, what, "en", withDay);
  }
}

/** A date shown in a Word date/time pattern: M for month, m for minute, H 24h, h 12h,
 *  AM/PM or am/pm, 'quoted' literal text. Names come out in lang. */
export function formatDateTime(d: Date, pattern: string, lang = "en"): string {
  const withDay = /(^|[^d])d{1,2}(?!d)/.test(pattern.replace(/'[^']*'/g, ""));
  const pad = (v: number) => String(v).padStart(2, "0");
  const h12 = d.getHours() % 12 || 12;
  return pattern.replace(/'[^']*'|yyyy|yy|MMMM|MMM|MM|M|dddd|ddd|dd|d|HH|H|hh|h|mm|m|ss|s|AM\/PM|am\/pm/g, (tok) => {
    switch (tok) {
      case "yyyy": return String(d.getFullYear());
      case "yy": return pad(d.getFullYear() % 100);
      case "MMMM":
      case "MMM": return dateName(d, tok, lang, withDay);
      case "MM": return pad(d.getMonth() + 1);
      case "M": return String(d.getMonth() + 1);
      case "dddd":
      case "ddd": return dateName(d, tok, lang);
      case "dd": return pad(d.getDate());
      case "d": return String(d.getDate());
      case "HH": return pad(d.getHours());
      case "H": return String(d.getHours());
      case "hh": return pad(h12);
      case "h": return String(h12);
      case "mm": return pad(d.getMinutes());
      case "m": return String(d.getMinutes());
      case "ss": return pad(d.getSeconds());
      case "s": return String(d.getSeconds());
      case "AM/PM": return d.getHours() < 12 ? "AM" : "PM";
      case "am/pm": return d.getHours() < 12 ? "am" : "pm";
      default: return tok.slice(1, -1);
    }
  });
}

/** Date patterns offered by the field bar, then time patterns. */
export const DATE_PATTERNS = ["dd/MM/yyyy", "MM/dd/yyyy", "yyyy-MM-dd", "d MMMM yyyy", "MMMM d, yyyy", "dddd d MMMM yyyy"];
export const TIME_PATTERNS = ["HH:mm", "HH:mm:ss", "h:mm am/pm"];
export const NUM_FORMATS = ["decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter"];
