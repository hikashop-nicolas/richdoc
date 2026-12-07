import { beforeAll, describe, expect, it } from "vitest";
import { readdirSync, readFileSync, statSync } from "node:fs";
import { join } from "node:path";
import { strToU8, zipSync } from "fflate";
import { createDocxEditor } from "../../adapters/docx/index";
import { askText } from "./popover";

beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
});

const opts = { label: "Name:", okLabel: "Apply", cancelLabel: "Cancel" };

describe("askText", () => {
  it("resolves with the text on Enter or OK and null on Escape, Cancel or a press outside", async () => {
    const wrap = document.createElement("div");
    document.body.appendChild(wrap);
    const panel = () => wrap.querySelector<HTMLElement>(".rdoc-ask")!;
    let p = askText(wrap, { ...opts, value: "x" });
    expect(panel().getAttribute("role")).toBe("dialog");
    const input = panel().querySelector("input")!;
    expect(input.value).toBe("x");
    expect(document.activeElement).toBe(input);
    input.value = "abc";
    input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(await p).toBe("abc");
    expect(wrap.querySelector(".rdoc-ask")).toBeNull();

    p = askText(wrap, opts);
    panel().querySelector("input")!.value = "ok";
    Array.from(panel().querySelectorAll("button")).find((b) => b.textContent === "Apply")!.click();
    expect(await p).toBe("ok");

    p = askText(wrap, opts);
    panel().dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(await p).toBeNull();

    p = askText(wrap, opts);
    Array.from(panel().querySelectorAll("button")).find((b) => b.textContent === "Cancel")!.click();
    expect(await p).toBeNull();

    p = askText(wrap, opts);
    document.body.dispatchEvent(new Event("pointerdown", { bubbles: true }));
    expect(await p).toBeNull();
    wrap.remove();
  });
});

describe("no native dialogs", () => {
  it("the editor source never calls prompt, confirm or alert", () => {
    const root = join(__dirname, "..", "..");
    const hits: string[] = [];
    const walk = (dir: string) => {
      for (const name of readdirSync(dir)) {
        const p = join(dir, name);
        if (statSync(p).isDirectory()) { if (name !== "scratch") walk(p); continue; }
        if (!/\.ts$/.test(name) || /\.test\.ts$/.test(name)) continue;
        readFileSync(p, "utf8").split("\n").forEach((line, i) => {
          if (/(^|[^\w.])(window\.)?(prompt|confirm|alert)\(/.test(line.replace(/\/\/.*$/, ""))) hits.push(`${p}:${i + 1}`);
        });
      }
    };
    walk(root);
    expect(hits).toEqual([]);
  });

  it("names a bookmark in a panel", async () => {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const docx = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>Body text</w:t></w:r></w:p></w:body></w:document>`),
      "word/_rels/document.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
    });
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createDocxEditor(host, docx);
    const doc = host.querySelector<HTMLElement>(".docxedit-doc")!;
    const r = document.createRange();
    r.setStart(doc.querySelector("p")!.firstChild!, 4);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    const orig = window.prompt;
    window.prompt = () => { throw new Error("native prompt"); };
    try {
      Array.from(host.querySelectorAll<HTMLButtonElement>(".docxedit-insert-menu button")).find((b) => b.getAttribute("aria-label") === "Bookmark")!.click();
    } finally { window.prompt = orig; }
    const input = host.querySelector<HTMLInputElement>(".rdoc-ask input")!;
    input.value = "Intro";
    input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    await new Promise((res) => setTimeout(res, 0));
    expect(doc.querySelector('.docx-bookmark[data-rdoc-bm="Intro"]')).toBeTruthy();
    ed.destroy();
    host.remove();
  });
});
