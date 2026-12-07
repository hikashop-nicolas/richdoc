import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { roundTrip } from "./corpus-roundtrip";

// Not a test of behaviour: this writes the corpus that `npm run check:lo` hands to
// LibreOffice. A no-edit round trip of every fixture, .doc included: the legacy writer
// rebuilds the whole file rather than preserving it, so LibreOffice is the only judge it
// can have, and this is the only corpus that covers it.

const editShapes = (html: string, change: (s: HTMLElement) => void): string => {
  const root = document.createElement("div");
  root.innerHTML = html;
  root.querySelectorAll<HTMLElement>(".docx-shape[data-doc-shape], .docx-shape[data-doc-frame]").forEach(change);
  return root.innerHTML;
};
// A frame (data-doc-frame) is rebuilt with its size and wrap written again; it is never new.
const rebuildShapes = (s: HTMLElement) => s.setAttribute("data-shape-dirty", s.hasAttribute("data-doc-frame") ? "look wrap" : "look text");
const newShapes = (s: HTMLElement) => { if (s.hasAttribute("data-doc-frame")) return; s.removeAttribute("data-doc-shape"); s.setAttribute("data-shape-new", "1"); };

// A .doc's equations all rewritten (~eqedit) or all inserted as new objects (~eqnew), for LibreOffice to read back.
const editEquations = (html: string, fresh: boolean): string | null => {
  const root = document.createElement("div");
  root.innerHTML = html;
  const eqs = Array.from(root.querySelectorAll<HTMLElement>(".doc-ole[data-doc-ole-eq] > .docx-eq"));
  for (const eq of eqs) {
    eq.setAttribute("data-latex", "edited");
    if (fresh) eq.parentElement!.replaceWith(eq);
  }
  return eqs.length ? root.innerHTML : null;
};

const CORPUS = join(__dirname, "../../test-corpus");
const OUT = join(process.cwd(), ".cache", "lo-corpus");

describe.skipIf(!existsSync(CORPUS))("LibreOffice-oracle corpus", () => {
  it("round-trips every fixture without editing it", async () => {
    mkdirSync(OUT, { recursive: true });
    const names = readdirSync(CORPUS).filter((n) => /\.(docx|odt|doc)$/.test(n)).sort();
    expect(names.length).toBeGreaterThan(0);
    for (const name of names) {
      writeFileSync(join(OUT, name), await roundTrip(name, new Uint8Array(readFileSync(join(CORPUS, name)))));
    }
    // A .doc's shapes, written again from the editor's markup: every one rebuilt in place
    // (~rebuilt), and every one inserted as new (~new), so LibreOffice judges the records the
    // writer makes, not only the ones it carries.
    let variants = 0;
    for (const name of names.filter((n) => n.endsWith(".doc"))) {
      const bytes = new Uint8Array(readFileSync(join(CORPUS, name)));
      for (const [tag, change] of [["rebuilt", rebuildShapes], ["new", newShapes]] as const) {
        let found = false;
        const out = await roundTrip(name, bytes, (html) => editShapes(html, (s) => { found = true; change(s); }));
        if (!found) continue;
        writeFileSync(join(OUT, name.replace(/\.doc$/, `~${tag}.doc`)), out);
        variants++;
      }
    }
    for (const name of names.filter((n) => n.endsWith(".doc"))) {
      const bytes = new Uint8Array(readFileSync(join(CORPUS, name)));
      for (const [tag, fresh] of [["eqedit", false], ["eqnew", true]] as const) {
        let found = false;
        const out = await roundTrip(name, bytes, (html) => { const e = editEquations(html, fresh); found = !!e; return e ?? html; });
        if (!found) continue;
        writeFileSync(join(OUT, name.replace(/\.doc$/, `~${tag}.doc`)), out);
        variants++;
      }
    }
    // An .odt's text boxes, flagged as edited in every way: what was read is written as read.
    for (const name of names.filter((n) => n.endsWith(".odt"))) {
      let found = false;
      const out = await roundTrip(name, new Uint8Array(readFileSync(join(CORPUS, name))), (html) => {
        const root = document.createElement("div");
        root.innerHTML = html;
        root.querySelectorAll<HTMLElement>(".docx-shape[data-odt-textbox]").forEach((s) => { found = true; s.setAttribute("data-shape-dirty", "look wrap text"); });
        return root.innerHTML;
      });
      if (!found) continue;
      writeFileSync(join(OUT, name.replace(/\.odt$/, "~rebuilt.odt")), out);
      variants++;
    }
    expect(readdirSync(OUT).length).toBe(names.length + variants);
    // 60s, not vitest's 5s default: these round-trip every fixture, and under the full
    // suite's parallel load that runs past five seconds and fails as a timeout.
  }, 60_000);
});
