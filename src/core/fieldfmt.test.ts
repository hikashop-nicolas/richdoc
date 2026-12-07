import { afterEach, describe, expect, it, vi } from "vitest";
import { fieldLang, formatDateTime } from "./fieldfmt";
import { formatDate } from "./feature/form-fields";
import { rulerUnit, setLocale } from "./i18n";

const d = new Date(2026, 8, 7, 14, 5); // Monday 7 September 2026

describe("date names follow the language", () => {
  it("keeps English by default", () => {
    expect(formatDateTime(d, "dddd d MMMM yyyy")).toBe("Monday 7 September 2026");
    expect(formatDate("2026-09-07", "ddd d MMM")).toBe("Mon 7 Sep");
  });
  it("writes French, Russian in-date and Japanese months", () => {
    expect(formatDateTime(d, "dddd d MMMM yyyy", "fr-FR")).toBe("lundi 7 septembre 2026");
    expect(formatDateTime(d, "d MMMM yyyy", "ru")).toBe("7 сентября 2026");
    expect(formatDateTime(d, "MMMM yyyy", "ru")).toBe("сентябрь 2026");
    expect(formatDate("2026-09-07", "yyyy MMMM d", "ja")).toBe("2026 9月 7");
  });
  it("falls back to the UI language for a tag Intl rejects", () => {
    expect(fieldLang("fr-FR")).toBe("fr-FR");
    expect(fieldLang("x-none!")).toBe("en");
    expect(fieldLang(undefined)).toBe("en");
  });
});

describe("ruler unit", () => {
  afterEach(async () => {
    vi.unstubAllGlobals();
    await setLocale("en");
  });
  it("is inches for a US tag, cm otherwise", async () => {
    await setLocale("en-US");
    expect(rulerUnit()).toBe("in");
    await setLocale("en-GB");
    expect(rulerUnit()).toBe("cm");
  });
  it("takes the region from the browser when the tag has none", async () => {
    vi.stubGlobal("navigator", { languages: ["en-US", "fr-FR"] });
    await setLocale("en");
    expect(rulerUnit()).toBe("in");
    await setLocale("fr");
    expect(rulerUnit()).toBe("cm");
  });
});
