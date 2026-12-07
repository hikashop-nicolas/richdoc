// Review menu: one toolbar button opening a panel with the reviewing tools that have no other
// home: tracked-change markup view, previous/next change, accept/reject (current, all, or by
// author), previous/next comment, comment panel and resolved-comment visibility, and spell check.
import { t } from "../i18n";
import type { Capabilities, EditorOptions } from "../types";
import { fitX } from "./popover";

export interface ReviewChanges {
  count: () => number;
  step: (dir: 1 | -1) => boolean;
  resolveCurrent: (accept: boolean) => boolean;
  resolveAll: (accept: boolean, author?: string) => void;
  authors: () => string[];
}

export interface ReviewDeps {
  wrap: HTMLElement;
  doc: HTMLElement;
  options: EditorOptions;
  caps: Capabilities;
  iconBtn: (svg: string, title: string, fn: () => void) => HTMLElement;
  positionCards: () => void;
  setActiveComment: (threadId: string | null) => void;
  changes: ReviewChanges | null;
}

const REVIEW_ICON =
  '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
  '<path d="M2.5 3.5h11v7h-6l-3 2.5v-2.5h-2z"/><path d="m5.5 7 1.5 1.5L10.5 5"/></svg>';

export type MarkupMode = "all" | "simple" | "original";

export function setupReview(deps: ReviewDeps) {
  const { wrap, doc, options, caps, iconBtn, positionCards, setActiveComment, changes } = deps;

  const btn = iconBtn(REVIEW_ICON, t("review"), () => {}) as HTMLButtonElement;
  btn.classList.add("docxedit-tb-review");
  btn.setAttribute("aria-haspopup", "dialog");
  btn.setAttribute("aria-expanded", "false");
  const menu = document.createElement("div");
  menu.className = "docxedit-menu docxedit-review-menu";
  menu.setAttribute("role", "dialog");
  menu.setAttribute("aria-label", t("review"));
  menu.hidden = true;
  wrap.appendChild(menu);

  // A relayout without an edit (markup view hides or shows text), picked up by the editor.
  const relayout = () => wrap.dispatchEvent(new CustomEvent("rdoc-relayout"));

  let markup: MarkupMode = "all";
  const setMarkup = (m: MarkupMode) => {
    markup = m;
    wrap.classList.toggle("rdoc-markup-simple", m === "simple");
    wrap.classList.toggle("rdoc-markup-original", m === "original");
    relayout();
  };
  let author = ""; // "" = every author
  const setSpell = (on: boolean) => {
    wrap.spellcheck = on;
    options.onSpellcheckChange?.(on);
    // Browsers only re-check text they lay out again: nudge the focused editable.
    const a = document.activeElement as HTMLElement | null;
    if (a && wrap.contains(a)) { a.blur(); a.focus(); }
  };

  // Comment threads in document order (by their highlight or point marker), skipping hidden ones.
  const threads = (): string[] => {
    const ids: string[] = [];
    const hideResolved = wrap.classList.contains("rdoc-hide-resolved");
    for (const m of Array.from(doc.querySelectorAll(".docx-comment, .docx-comment-ref"))) {
      const id = m.getAttribute("data-comment-id") ?? "";
      if (!id || ids.includes(id)) continue;
      const card = wrap.querySelector<HTMLElement>(`.docxedit-cmt-card[data-comment-id="${CSS.escape(id)}"]`);
      if (!card || (hideResolved && card.classList.contains("resolved"))) continue;
      ids.push(id);
    }
    return ids;
  };
  const stepComment = (dir: 1 | -1): boolean => {
    const ids = threads();
    if (!ids.length) return false;
    const active = wrap.querySelector<HTMLElement>(".docxedit-cmt-card.active")?.dataset.commentId ?? "";
    const at = ids.indexOf(active);
    const id = ids[at < 0 ? (dir === 1 ? 0 : ids.length - 1) : (at + dir + ids.length) % ids.length]!;
    setActiveComment(id); // selects the commented text and scrolls it into view
    return true;
  };

  // `on` marks a choice in a row (highlighted); `check` a toggle (a tick before the label).
  const item = (label: string, fn: () => void, opts: { on?: boolean; check?: boolean; disabled?: boolean; keep?: boolean } = {}): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-menu-item" + (opts.on ? " is-on" : "");
    if (opts.check !== undefined) b.setAttribute("aria-pressed", String(opts.check));
    b.textContent = label;
    if (opts.on !== undefined) b.setAttribute("aria-pressed", String(opts.on));
    b.disabled = !!opts.disabled;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", (e) => {
      e.stopPropagation();
      if (!opts.keep) {
        close();
        // From the phone's "more" panel, get it out of the way of the change or comment shown
        const more = btn.closest<HTMLElement>(".docxedit-tb-overflow");
        if (more) more.hidden = true;
      }
      fn();
      if (opts.keep) build();
    });
    return b;
  };
  const row = (...kids: HTMLElement[]) => {
    const r = document.createElement("div");
    r.className = "docxedit-review-row";
    r.append(...kids);
    return r;
  };
  const heading = (text: string) => {
    const h = document.createElement("div");
    h.className = "docxedit-review-head";
    h.textContent = text;
    return h;
  };
  const sep = () => Object.assign(document.createElement("div"), { className: "docxedit-menu-sep" });

  const build = () => {
    const kids: HTMLElement[] = [];
    if (changes) {
      const n = changes.count();
      kids.push(heading(n ? t("reviewChanges").replace("{n}", String(n)) : t("reviewNoChanges")));
      kids.push(row(
        item(t("markupAll"), () => setMarkup("all"), { on: markup === "all", keep: true }),
        item(t("markupSimple"), () => setMarkup("simple"), { on: markup === "simple", keep: true }),
        item(t("markupOriginal"), () => setMarkup("original"), { on: markup === "original", keep: true }),
      ));
      kids.push(row(
        item(t("prevChange"), () => changes.step(-1), { disabled: !n }),
        item(t("nextChange"), () => changes.step(1), { disabled: !n }),
      ));
      kids.push(row(
        item(t("acceptChange"), () => changes.resolveCurrent(true), { disabled: !n, keep: true }),
        item(t("rejectChange"), () => changes.resolveCurrent(false), { disabled: !n, keep: true }),
      ));
      const names = changes.authors();
      if (names.length > 1) {
        const sel = document.createElement("select");
        sel.className = "docxedit-review-author";
        sel.setAttribute("aria-label", t("reviewAuthor"));
        sel.add(new Option(t("allAuthors"), ""));
        for (const a of names) sel.add(new Option(a || t("unknownAuthor"), a));
        if (!names.includes(author)) author = "";
        sel.value = author;
        sel.addEventListener("change", () => { author = sel.value; });
        kids.push(row(sel));
      } else author = "";
      const scope = () => (author ? author : undefined);
      kids.push(row(
        item(t("acceptAll"), () => changes.resolveAll(true, scope()), { disabled: !n, keep: true }),
        item(t("rejectAll"), () => changes.resolveAll(false, scope()), { disabled: !n, keep: true }),
      ));
    }
    if (caps.comments) {
      if (kids.length) kids.push(sep());
      const has = !!wrap.querySelector(".docxedit-cmt-card");
      kids.push(heading(t("reviewComments")));
      kids.push(row(
        item(t("prevComment"), () => stepComment(-1), { disabled: !has }),
        item(t("nextComment"), () => stepComment(1), { disabled: !has }),
      ));
      const shown = !wrap.classList.contains("rdoc-hide-comments");
      const resolved = !wrap.classList.contains("rdoc-hide-resolved");
      kids.push(item(t("showComments"), () => { wrap.classList.toggle("rdoc-hide-comments", shown); positionCards(); }, { check: shown, keep: true }));
      kids.push(item(t("showResolved"), () => { wrap.classList.toggle("rdoc-hide-resolved", resolved); positionCards(); }, { check: resolved, keep: true }));
    }
    if (kids.length) kids.push(sep());
    kids.push(item(t("checkSpelling"), () => setSpell(!wrap.spellcheck), { check: wrap.spellcheck, keep: true }));
    const focused = menu.contains(document.activeElement) ? (document.activeElement as HTMLElement).textContent : null;
    menu.replaceChildren(...kids);
    // A rebuild keeps focus on the same entry, so keyboard users are not thrown out of the panel.
    if (focused != null) Array.from(menu.querySelectorAll<HTMLElement>("button")).find((b) => b.textContent === focused && !b.hasAttribute("disabled"))?.focus();
  };

  const place = () => {
    const r = btn.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    menu.style.top = `${r.bottom - wr.top + 2}px`;
    fitX(menu, wrap, r.left - wr.left);
  };
  const open = (focusFirst = false) => {
    build();
    menu.hidden = false;
    btn.setAttribute("aria-expanded", "true");
    btn.classList.add("is-open");
    place();
    if (focusFirst) menu.querySelector<HTMLElement>("button:not([disabled])")?.focus();
  };
  const close = (focusBtn = false) => {
    if (menu.hidden) return;
    menu.hidden = true;
    btn.setAttribute("aria-expanded", "false");
    btn.classList.remove("is-open");
    if (focusBtn) btn.focus();
  };
  btn.addEventListener("click", (e) => {
    e.stopPropagation();
    if (menu.hidden) open(e.detail === 0); // a keyboard press (no pointer) focuses the first entry
    else close();
  });
  menu.addEventListener("keydown", (e) => {
    if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); close(true); return; }
    if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
    const list = Array.from(menu.querySelectorAll<HTMLElement>("button:not([disabled]), select"));
    const i = list.indexOf(document.activeElement as HTMLElement);
    list[(i + (e.key === "ArrowDown" ? 1 : -1) + list.length) % list.length]?.focus();
    e.preventDefault();
  });
  const onDown = (e: PointerEvent) => {
    const n = e.target as Node;
    if (!menu.hidden && !menu.contains(n) && !btn.contains(n)) close();
  };
  document.addEventListener("pointerdown", onDown, true);

  // Start state: spell check as the host asked (off unless told otherwise).
  wrap.spellcheck = !!options.spellcheck;

  return {
    btn,
    /** Refresh after an edit: a dot on the button while there are changes to review. */
    update() {
      btn.classList.toggle("has-changes", !!changes && changes.count() > 0);
      if (!menu.hidden) build();
    },
    setMarkup,
    stepComment,
    teardown() {
      document.removeEventListener("pointerdown", onDown, true);
      menu.remove();
    },
  };
}
