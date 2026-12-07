// Every locale carries exactly the keys of en.ts, with the same placeholders.
import { describe, expect, it } from "vitest";
import type { Dict } from "../i18n";
import en from "./en";
import de from "./de";
import es from "./es";
import fr from "./fr";
import itDict from "./it";
import ja from "./ja";
import ko from "./ko";
import pl from "./pl";
import pt from "./pt";
import ru from "./ru";
import tr from "./tr";
import zh from "./zh";

const LOCALES: Record<string, Dict> = { de, es, fr, it: itDict, ja, ko, pl, pt, ru, tr, zh };
const placeholders = (s: string) => [...s.matchAll(/\{\w+\}|%\d/g)].map((m) => m[0]).sort();

describe("locale parity with en.ts", () => {
  for (const [code, dict] of Object.entries(LOCALES)) {
    it(`${code} has every en.ts key and no other`, () => {
      expect(Object.keys(en).filter((k) => !(k in dict))).toEqual([]);
      expect(Object.keys(dict).filter((k) => !(k in en))).toEqual([]);
    });
    it(`${code} keeps every placeholder`, () => {
      const lost = Object.keys(en).filter((k) => k in dict && placeholders(dict[k]!).join() !== placeholders(en[k]!).join());
      expect(lost).toEqual([]);
    });
    it(`${code} has no empty value`, () => {
      expect(Object.keys(dict).filter((k) => !dict[k]!.trim())).toEqual([]);
    });
  }
});
