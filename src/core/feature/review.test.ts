import { beforeAll, describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { createDocxEditor } from "../../adapters/docx/index";
import type { EditorOptions } from "../types";
import { collectMatches } from "./find-replace";

beforeAll(() => {
  if (!(globalThis as unknown as { ResizeObserver?: unknown }).ResizeObserver) {
    (globalThis as unknown as { ResizeObserver: unknown }).ResizeObserver = class {
      observe() {}
      unobserve() {}
      disconnect() {}
    };
  }
  const g = globalThis as unknown as { CSS?: { escape?: (s: string) => string } };
  if (!g.CSS?.escape) g.CSS = { ...g.CSS, escape: (s: string) => s.replace(/[^a-zA-Z0-9_-]/g, (c) => `\\${c}`) };
  const zeroRect = () => ({ x: 0, y: 0, top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, toJSON() {} }) as DOMRect;
  if (!Range.prototype.getBoundingClientRect) Range.prototype.getBoundingClientRect = zeroRect;
  if (!Range.prototype.getClientRects) Range.prototype.getClientRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const docx = (body: string, extra: Record<string, string> = {}, rels = "") =>
  zipSync({
    "[Content_Types].xml": strToU8(
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>`,
    ),
    "_rels/.rels": strToU8("<Relationships/>"),
    "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`),
    "word/_rels/document.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`),
    ...Object.fromEntries(Object.entries(extra).map(([k, v]) => [k, strToU8(v)])),
  });

const COMMENTS = (ids: string[]) =>
  `<w:comments ${W}>${ids.map((id) => `<w:comment w:id="${id}" w:author="Alice" w:date="2026-01-02T00:00:00Z"><w:p><w:r><w:t>note ${id}</w:t></w:r></w:p></w:comment>`).join("")}</w:comments>`;
const CMT_REL = '<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>';

function mount(bytes: Uint8Array, options: EditorOptions = {}) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = createDocxEditor(host, bytes, options);
  const docEl = host.querySelector(".docxedit-doc") as HTMLElement;
  const wrap = host.querySelector(".docxedit-wrap") as HTMLElement;
  const done = () => { ed.destroy(); host.remove(); };
  return { host, ed, docEl, wrap, done };
}
const menuItem = (host: HTMLElement, label: string) =>
  Array.from(host.querySelectorAll<HTMLButtonElement>(".docxedit-review-menu button")).find((b) => b.textContent === label)!;
const openReview = (host: HTMLElement) => host.querySelector<HTMLButtonElement>(".docxedit-tb-review")!.click();

describe("find across runs and outside the body", () => {
  it("matches text split over inline elements, but never across paragraphs", () => {
    const root = document.createElement("div");
    root.innerHTML = "<p>with <b>bo</b>ld</p><p>with</p><p>bold</p>";
    const m = collectMatches([root], /with bold/gi);
    expect(m.length).toBe(1);
    const r = document.createRange();
    r.setStart(m[0]!.node, m[0]!.start);
    r.setEnd(m[0]!.endNode, m[0]!.end);
    expect(r.toString()).toBe("with bold");
    expect(collectMatches([root], /with\s*bold/g).length).toBe(1); // the 2nd/3rd paragraphs stay apart
  });

  it("skips non-editable islands and searches every root given", () => {
    const a = document.createElement("div");
    a.innerHTML = '<p>cat <span contenteditable="false">cat</span></p>';
    const b = document.createElement("div");
    b.innerHTML = "<p>a cat</p>";
    expect(collectMatches([a, b], /cat/g).length).toBe(2);
  });

  it("counts matches in the header and in comment text from the panel", async () => {
    const { host, done } = mount(
      docx(
        `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>alpha </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>beta</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr>`,
        { "word/header1.xml": `<w:hdr ${W}><w:p><w:r><w:t>alpha beta head</w:t></w:r></w:p></w:hdr>`, "word/comments.xml": COMMENTS(["0"]).replace("note 0", "alpha beta?") },
        `<Relationship Id="rIdH" Type="x" Target="header1.xml"/>${CMT_REL}`,
      ),
      { paginated: false },
    );
    const input = host.querySelector<HTMLInputElement>(".docxedit-find-input")!;
    host.querySelector<HTMLButtonElement>(".docxedit-toolbar [aria-label='Find and replace']")?.click();
    input.value = "alpha beta";
    input.dispatchEvent(new Event("input"));
    await new Promise((r) => setTimeout(r, 200));
    expect(host.querySelector(".docxedit-find-count")?.textContent).toBe("1 / 3");
    done();
  });
});

describe("undo beyond the body", () => {
  const withHeader = () =>
    docx(`<w:p><w:r><w:t>body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr>`, { "word/header1.xml": `<w:hdr ${W}><w:p><w:r><w:t>Head</w:t></w:r></w:p></w:hdr>` }, '<Relationship Id="rIdH" Type="x" Target="header1.xml"/>');

  it("undoes and redoes a header edit, leaving the body alone", () => {
    const { host, ed, docEl, done } = mount(withHeader(), { paginated: false });
    const header = host.querySelector(".docxedit-header") as HTMLElement;
    header.querySelector("p")!.textContent = "Head edited";
    header.dispatchEvent(new Event("input", { bubbles: true }));
    expect(ed.canUndo()).toBe(true);
    const bodyEl = docEl.firstElementChild;
    ed.undo();
    expect(header.textContent).toBe("Head");
    expect(docEl.firstElementChild).toBe(bodyEl); // not rebuilt
    ed.redo();
    expect(header.textContent).toBe("Head edited");
    done();
  });

  it("undoes resolving and deleting a comment", async () => {
    const { host, ed, docEl, done } = mount(
      docx(`<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>flagged</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`, { "word/comments.xml": COMMENTS(["0"]) }, CMT_REL),
    );
    const card = () => host.querySelector(".docxedit-cmt-card") as HTMLElement | null;
    const resolveBtn = card()!.querySelector<HTMLButtonElement>(".docxedit-cmt-action")!;
    resolveBtn.click();
    expect(card()!.classList.contains("resolved")).toBe(true);
    await Promise.resolve();
    expect(resolveBtn.title).toBe("Reopen");
    ed.undo();
    expect(card()!.classList.contains("resolved")).toBe(false);

    card()!.querySelectorAll<HTMLButtonElement>(".docxedit-cmt-action")[1]!.click(); // delete
    expect(card()).toBeNull();
    expect(docEl.querySelector(".docx-comment")).toBeNull();
    ed.undo();
    expect(card()).not.toBeNull();
    expect(docEl.querySelector(".docx-comment")?.textContent).toBe("flagged");
    done();
  });

  it("marks a comment on a point so it can be seen", () => {
    const { docEl, done } = mount(docx(`<w:p><w:r><w:t>here</w:t></w:r><w:r><w:commentReference w:id="0"/></w:r></w:p>`, { "word/comments.xml": COMMENTS(["0"]) }, CMT_REL));
    expect(docEl.querySelector(".docx-comment-ref")?.classList.contains("docx-comment-point")).toBe(true);
    done();
  });
});

describe("review menu", () => {
  const tracked = () =>
    docx(
      `<w:p><w:r><w:t>Keep </w:t></w:r><w:ins w:id="1" w:author="Ann" w:date="2026-03-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins><w:del w:id="2" w:author="Bob" w:date="2026-03-02T00:00:00Z"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>`,
    );

  it("steps to a change, shows who made it, and accepts it", () => {
    const { host, docEl, done } = mount(tracked());
    openReview(host);
    expect(host.querySelector(".docxedit-review-head")?.textContent).toBe("Tracked changes (2)");
    menuItem(host, "Next change").click();
    const pop = host.querySelector(".docxedit-change-pop") as HTMLElement;
    expect(pop.textContent).toContain("Inserted · Ann · 2026-03-01");
    expect(pop.querySelector("button")?.getAttribute("aria-label")).toBe("Accept");
    (pop.querySelector("button") as HTMLButtonElement).click();
    expect(docEl.querySelector(".docx-ins")).toBeNull();
    expect(docEl.textContent).toContain("Keep added");
    expect(docEl.querySelector(".docx-del")).not.toBeNull();
    done();
  });

  it("rejects all changes by one author only", () => {
    const { host, docEl, done } = mount(tracked());
    openReview(host);
    const sel = host.querySelector<HTMLSelectElement>(".docxedit-review-author")!;
    sel.value = "Bob";
    sel.dispatchEvent(new Event("change"));
    menuItem(host, "Reject all changes").click();
    expect(docEl.querySelector(".docx-del")).toBeNull();
    expect(docEl.textContent).toContain("gone"); // Bob's deletion rejected: text kept
    expect(docEl.querySelector(".docx-ins")).not.toBeNull(); // Ann's insertion untouched
    done();
  });

  it("switches the markup view and spell check", () => {
    const seen: boolean[] = [];
    const { host, wrap, done } = mount(tracked(), { onSpellcheckChange: (on) => seen.push(on) });
    expect(wrap.spellcheck).toBe(false);
    openReview(host);
    menuItem(host, "Simple").click();
    expect(wrap.classList.contains("rdoc-markup-simple")).toBe(true);
    menuItem(host, "Original").click();
    expect(wrap.classList.contains("rdoc-markup-original")).toBe(true);
    expect(wrap.classList.contains("rdoc-markup-simple")).toBe(false);
    menuItem(host, "Check spelling").click();
    expect(wrap.spellcheck).toBe(true);
    expect(seen).toEqual([true]);
    menuItem(host, "Show comments").click();
    expect(wrap.classList.contains("rdoc-hide-comments")).toBe(true);
    done();
  });

  it("starts with spell check on when the host asks", () => {
    const { wrap, done } = mount(tracked(), { spellcheck: true });
    expect(wrap.spellcheck).toBe(true);
    done();
  });

  it("resolves both halves of a tracked move together", () => {
    const { docEl, wrap, done } = mount(tracked());
    docEl.innerHTML =
      '<p><del class="docx-del" data-docx-move="moveFrom" data-author="A" data-date="d">moved </del>stay <ins class="docx-ins" data-docx-move="moveTo" data-author="A" data-date="d">moved</ins></p>';
    docEl.querySelector("del")!.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    const pop = wrap.querySelector(".docxedit-change-pop") as HTMLElement;
    expect(pop.textContent).toContain("Moved");
    (pop.querySelectorAll("button")[1] as HTMLButtonElement).click(); // reject
    expect(docEl.innerHTML).toBe("<p>moved stay </p>");
    done();
  });

  it("rejecting a format change with no recorded old format keeps the text and its markup", () => {
    const { docEl, wrap, done } = mount(tracked());
    docEl.innerHTML = '<p><span class="docx-rpr-change" data-old="{}" data-rev-author="A"><b>x</b>y</span></p>';
    docEl.querySelector(".docx-rpr-change")!.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    (wrap.querySelectorAll(".docxedit-change-pop button")[1] as HTMLButtonElement).click();
    expect(docEl.innerHTML).toBe("<p><b>x</b>y</p>");
    done();
  });
});

describe("review menu lifecycle", () => {
  it("leaves no document or window listeners behind after destroy", () => {
    const live = new Set<unknown>();
    const key = (t: EventTarget, type: string, fn: unknown, opts: unknown) =>
      JSON.stringify([t === window ? "w" : "d", type, typeof opts === "boolean" ? opts : !!(opts as { capture?: boolean } | undefined)?.capture]) + String(fns.indexOf(fn) < 0 ? fns.push(fn) - 1 : fns.indexOf(fn));
    const fns: unknown[] = [];
    const restore: (() => void)[] = [];
    for (const t of [document, window] as EventTarget[]) {
      const add = t.addEventListener, rem = t.removeEventListener;
      t.addEventListener = function (type: string, fn: unknown, opts?: unknown) { live.add(key(t, type, fn, opts)); return add.call(this, type, fn as EventListener, opts as AddEventListenerOptions); } as typeof add;
      t.removeEventListener = function (type: string, fn: unknown, opts?: unknown) { live.delete(key(t, type, fn, opts)); return rem.call(this, type, fn as EventListener, opts as EventListenerOptions); } as typeof rem;
      restore.push(() => { t.addEventListener = add; t.removeEventListener = rem; });
    }
    try {
      const { host, done } = mount(docx(`<w:p><w:ins w:id="1" w:author="Ann" w:date="2026-03-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins></w:p>`));
      openReview(host);
      expect(host.querySelector(".docxedit-review-menu")?.hasAttribute("hidden")).toBe(false);
      menuItem(host, "Next change").click();
      done();
      expect([...live]).toEqual([]);
      expect(document.querySelector(".docxedit-review-menu, .docxedit-change-pop")).toBeNull();
    } finally {
      for (const r of restore) r();
    }
  });
});
