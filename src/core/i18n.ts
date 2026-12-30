// Self-contained i18n for richdoc so the library is a complete multilingual product on its
// own. English is bundled in core as the always-available fallback; every other language lives
// in its own file under ./locales and is loaded on demand via a dynamic import, so a bundler
// code-splits each into its own chunk and a user only ever downloads the language they use.
//
// Adding a language: create ./locales/<code>.ts (export default a Dict) and add one entry to
// LOADERS below. Nothing else changes; the chunk loads only when that locale is selected.
//
// t() is synchronous (the UI is built synchronously), so it reads whatever dict is active and
// falls back to English per key. setLocale()/initLocale() are async because they fetch a chunk;
// a host should `await` one before creating an editor if it wants a non-English first paint.
import { setFontLocale } from "fontshelf";
import en from "./locales/en";

export type Dict = Record<string, string>;

/** Lazy loaders for the non-English locales. Each is a separate chunk (dynamic import). */
const LOADERS: Record<string, () => Promise<{ default: Dict }>> = {
  fr: () => import("./locales/fr"),
  ja: () => import("./locales/ja"),
  es: () => import("./locales/es"),
  de: () => import("./locales/de"),
  pt: () => import("./locales/pt"),
  ru: () => import("./locales/ru"),
  it: () => import("./locales/it"),
  pl: () => import("./locales/pl"),
  ko: () => import("./locales/ko"),
  tr: () => import("./locales/tr"),
  zh: () => import("./locales/zh"),
  nl: () => import("./locales/nl"),
  sv: () => import("./locales/sv"),
  nb: () => import("./locales/nb"),
  da: () => import("./locales/da"),
  uk: () => import("./locales/uk"),
  cs: () => import("./locales/cs"),
  sk: () => import("./locales/sk"),
  bg: () => import("./locales/bg"),
  sr: () => import("./locales/sr"),
  hr: () => import("./locales/hr"),
  hu: () => import("./locales/hu"),
  ro: () => import("./locales/ro"),
  el: () => import("./locales/el"),
  fi: () => import("./locales/fi"),
  vi: () => import("./locales/vi"),
  id: () => import("./locales/id"),
  he: () => import("./locales/he"),
  ar: () => import("./locales/ar"),
  fa: () => import("./locales/fa"),
  "zh-TW": () => import("./locales/zh-TW"),
};

const loaded: Record<string, Dict> = { en };
let active: Dict = en;
let activeCode = "en";
let activeTag = "en"; // the tag the host asked for, region included

/** The locale codes this build can serve (English plus every lazy-loadable language). */
export function availableLocales(): string[] {
  return ["en", ...Object.keys(LOADERS)];
}

/** The base language code currently active (e.g. "fr"). */
export function getLocale(): string {
  return activeCode;
}

/** The best base-language match from the browser's preferred-languages list, "en" otherwise. */
export function detectLocale(): string {
  const prefs = (typeof navigator !== "undefined" && navigator.languages) || ["en"];
  for (const tag of prefs) {
    const base = localeOf(tag);
    if (base === "en" || LOADERS[base]) return base;
  }
  return "en";
}

/** Force a locale (host escape hatch). Loads the language chunk if needed; unknown codes and
    failed loads fall back to English. Resolves once the active dict is in place. */
export async function setLocale(code: string): Promise<void> {
  activeTag = code;
  await applyLocale(code);
  await setFontLocale(activeCode); // the font picker and its dialogs follow
}

async function applyLocale(code: string): Promise<void> {
  const base = localeOf(code);
  if (base === "en" || !LOADERS[base]) {
    active = en;
    activeCode = "en";
    return;
  }
  if (!loaded[base]) {
    try {
      loaded[base] = (await LOADERS[base]!()).default;
    } catch {
      active = en;
      activeCode = "en";
      return;
    }
  }
  active = loaded[base]!;
  activeCode = base;
}

/** The ruler unit for the active locale: inches where the region measures in inches (US, LR,
    MM), from the tag set or else the browser's first tag of the same language; cm otherwise. */
export function rulerUnit(): "cm" | "in" {
  const region = (tag: string) => tag.split(/[-_]/).slice(1).find((p) => /^[A-Za-z]{2}$/.test(p))?.toUpperCase();
  let r = localeOf(activeTag) === activeCode ? region(activeTag) : undefined;
  if (!r) {
    const prefs = (typeof navigator !== "undefined" && navigator.languages) || [];
    r = prefs.filter((p) => localeOf(p) === activeCode).map(region).find(Boolean);
  }
  return r === "US" || r === "LR" || r === "MM" ? "in" : "cm";
}

/** Detect the browser locale and load it. Hosts call this once at startup, before mounting. */
export function initLocale(): Promise<void> {
  return setLocale(detectLocale());
}

export function t(key: string, params?: Record<string, string | number>): string {
  let s = active[key] ?? en[key] ?? key;
  if (params) s = s.replace(/\{(\w+)\}/g, (_, k: string) => (k in params ? String(params[k]) : `{${k}}`));
  return s;
}

/** Dictionary code for a language tag: zh-TW/HK/MO/Hant is Traditional Chinese, no/nn Bokmål, iw Hebrew. */
function localeOf(tag: string): string {
  const parts = tag.toLowerCase().split("-");
  const base = parts[0]!;
  if (base === "zh" && parts.some((p) => p === "tw" || p === "hk" || p === "mo" || p === "hant")) return "zh-TW";
  if (base === "no" || base === "nn") return "nb";
  if (base === "in") return "id";
  return base === "iw" ? "he" : base;
}
