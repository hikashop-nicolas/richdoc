// Header/footer bar: shown while a header or footer is being edited. It inserts a page number
// (or "page X of Y"), turns the first-page and odd/even variants on or off, links a section's
// band to the previous section's, empties the band, and goes back to the body.
import { t } from "../i18n";
import { fitX } from "./popover";

export interface HFEditing {
  clone: HTMLElement; // the editable copy on the page
  src: HTMLElement; // the band it edits (the save source)
  role: "header" | "footer";
  /** A later section's band: whether it uses the previous section's band, and how to switch. */
  link?: { linked: boolean; toggle: () => void };
}

export interface HFBarDeps {
  wrap: HTMLElement;
  hflayer: HTMLElement;
  editing: (clone: HTMLElement) => HFEditing | null;
  variant: (v: "first" | "even") => boolean;
  toggleVariant: (v: "first" | "even", on: boolean) => void;
  /** Empty the band so it no longer shows, and save it that way. */
  remove: (e: HFEditing) => void;
  /** Back to the body. */
  close: () => void;
}

const ico = (body: string) => `<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true">${body}</svg>`;
const ICONS = {
  page: ico('<rect x="3" y="1.5" width="10" height="13" rx="1"/><text x="8" y="11.5" font-size="7" text-anchor="middle" fill="currentColor" stroke="none">1</text>'),
  pageOf: ico('<rect x="2" y="1.5" width="12" height="13" rx="1"/><text x="8" y="10.5" font-size="5.5" text-anchor="middle" fill="currentColor" stroke="none">1/n</text>'),
  first: ico('<rect x="2" y="2.5" width="6" height="11" rx=".5"/><rect x="9" y="2.5" width="5" height="11" rx=".5" stroke-opacity=".5"/><path d="M3.5 4.5h3" stroke-width="2"/>'),
  even: ico('<rect x="1.5" y="2.5" width="6" height="11" rx=".5"/><rect x="8.5" y="2.5" width="6" height="11" rx=".5"/><path d="M3 4.5h3M10 4.5h3" stroke-width="2"/>'),
  link: ico('<path d="M6.5 9.5l3-3M6 5.5L7.5 4a2.5 2.5 0 0 1 3.5 3.5L9.5 9M10 10.5L8.5 12A2.5 2.5 0 0 1 5 8.5L6.5 7"/>'),
  remove: ico('<path d="M3 4.5h10M6 4.5V3h4v1.5M4.5 4.5l.6 9h5.8l.6-9"/>'),
  close: ico('<path d="M4 4l8 8M12 4l-8 8"/>'),
};

export function setupHFBar(deps: HFBarDeps) {
  const { wrap, hflayer, editing, variant, toggleVariant, remove, close } = deps;
  const bar = document.createElement("div");
  bar.className = "docxedit-imgbar docxedit-hfbar";
  bar.setAttribute("role", "toolbar");
  bar.hidden = true;
  let cur: HFEditing | null = null;
  const btn = (icon: string, label: string, fn: (e: HFEditing) => void, pressed = false): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-imgbar-btn";
    b.innerHTML = icon;
    b.title = label;
    b.setAttribute("aria-label", label);
    if (pressed) b.setAttribute("aria-pressed", "false");
    b.addEventListener("mousedown", (e) => e.preventDefault()); // keep the caret in the band
    b.addEventListener("click", () => { const e = live(); if (e) fn(e); });
    return b;
  };
  // The band being edited, on its current copy: pages re-clone their bands as they re-lay.
  const live = (): HFEditing | null => {
    if (!cur) return null;
    if (cur.clone.isConnected) return cur;
    const sel = window.getSelection();
    const at = sel && sel.rangeCount ? sel.getRangeAt(0).startContainer : null;
    const clones = Array.from(hflayer.querySelectorAll<HTMLElement>(".docxedit-hf-clone")).filter((c) => editing(c)?.src === cur!.src);
    const c = clones.find((x) => at && x.contains(at)) ?? clones[0];
    if (c) cur = editing(c);
    return cur;
  };
  // A field at the caret in the band (or at its end), synced to the band like typing.
  const insertFields = (e: HFEditing, keys: string[]) => {
    const sel = window.getSelection();
    let r = sel && sel.rangeCount ? sel.getRangeAt(0) : null;
    if (!r || !e.clone.contains(r.startContainer)) {
      r = document.createRange();
      const last = e.clone.lastElementChild ?? e.clone;
      r.selectNodeContents(last);
      r.collapse(false);
    }
    // A caret on the band itself (an empty band) goes into its paragraph.
    if (r.startContainer === e.clone) {
      const block = e.clone.children[Math.min(r.startOffset, e.clone.children.length - 1)] ?? e.clone.appendChild(document.createElement("p"));
      r = document.createRange();
      r.selectNodeContents(block);
      r.collapse(false);
    }
    r.deleteContents();
    const host = r.startContainer;
    if (host.nodeType === 1 && host.childNodes.length === 1 && (host.firstChild as Element).tagName === "BR") { host.firstChild!.remove(); r.setStart(host, 0); r.collapse(true); } // an empty paragraph's placeholder
    const frag = document.createDocumentFragment();
    keys.forEach((k, i) => {
      if (i) frag.append(document.createTextNode(` ${t("hfOf")} `));
      const f = document.createElement("span");
      f.className = "docx-field";
      f.contentEditable = "false";
      f.setAttribute("data-field", k);
      f.textContent = "1";
      frag.append(f);
    });
    const end = frag.lastChild!;
    r.insertNode(frag);
    r.setStartAfter(end);
    r.collapse(true);
    sel?.removeAllRanges();
    sel?.addRange(r);
    e.clone.dispatchEvent(new Event("input", { bubbles: true }));
  };
  const pageBtn = btn(ICONS.page, t("hfPageNumber"), (e) => insertFields(e, ["PAGE"]));
  const pageOfBtn = btn(ICONS.pageOf, t("hfPageXofY"), (e) => insertFields(e, ["PAGE", "NUMPAGES"]));
  // After a change that re-lays the pages: back into the same band (or the same page slot).
  const follow = (e: HFEditing) => {
    const clones = Array.from(hflayer.querySelectorAll<HTMLElement>(".docxedit-hf-clone"));
    const next = clones.find((c) => editing(c)?.src === e.src) ?? clones.find((c) => editing(c)?.role === e.role);
    if (next && next !== document.activeElement) next.focus();
    if (next) show(next); else hide(true);
  };
  const firstBtn = btn(ICONS.first, t("differentFirstPage"), (e) => { toggleVariant("first", !variant("first")); follow(e); }, true);
  const evenBtn = btn(ICONS.even, t("differentEvenOdd"), (e) => { toggleVariant("even", !variant("even")); follow(e); }, true);
  const linkBtn = btn(ICONS.link, t("hfLinkPrevious"), (e) => { e.link?.toggle(); follow(e); }, true);
  const removeBtn = btn(ICONS.remove, "", (e) => { remove(e); hide(true); });
  const closeBtn = btn(ICONS.close, t("hfClose"), () => { hide(true); close(); });
  bar.append(pageBtn, pageOfBtn, firstBtn, evenBtn, linkBtn, removeBtn, closeBtn);
  wrap.appendChild(bar);

  const place = () => {
    if (!cur || !cur.clone.isConnected) return;
    const wr = wrap.getBoundingClientRect(), cr = cur.clone.getBoundingClientRect();
    fitX(bar, wrap, cr.left - wr.left);
    // Below a header, above a footer: the band itself stays visible.
    const top = cur.role === "header" ? cr.bottom - wr.top + 6 : cr.top - wr.top - bar.offsetHeight - 6;
    bar.style.top = `${Math.max(4, top)}px`;
  };
  const refresh = () => {
    if (!cur) return;
    const label = t(cur.role === "header" ? "hfBarHeader" : "hfBarFooter");
    bar.setAttribute("aria-label", label);
    const rm = t(cur.role === "header" ? "hfRemoveHeader" : "hfRemoveFooter");
    removeBtn.title = rm;
    removeBtn.setAttribute("aria-label", rm);
    firstBtn.setAttribute("aria-pressed", String(variant("first")));
    evenBtn.setAttribute("aria-pressed", String(variant("even")));
    linkBtn.hidden = !cur.link;
    if (cur.link) linkBtn.setAttribute("aria-pressed", String(cur.link.linked));
  };
  function hide(force = false): void {
    if (!force && bar.contains(document.activeElement)) return;
    bar.hidden = true;
    cur = null;
  }
  const show = (clone: HTMLElement) => {
    const e = editing(clone);
    if (!e) return;
    cur = e;
    bar.hidden = false;
    refresh();
    place();
  };
  const onFocusIn = (ev: FocusEvent) => {
    const c = (ev.target as HTMLElement | null)?.closest?.(".docxedit-hf-clone") as HTMLElement | null;
    if (c) show(c);
  };
  const onFocusOut = (ev: FocusEvent) => {
    const to = ev.relatedTarget as Node | null;
    if (to && (bar.contains(to) || (to as HTMLElement).closest?.(".docxedit-hf-clone"))) return;
    // Pagination re-clones bands on blur: wait a tick before deciding the band was left.
    setTimeout(() => {
      const a = document.activeElement as HTMLElement | null;
      if (a?.closest?.(".docxedit-hf-clone")) return show(a.closest(".docxedit-hf-clone") as HTMLElement);
      if (!bar.contains(a)) hide();
    }, 0);
  };
  hflayer.addEventListener("focusin", onFocusIn);
  hflayer.addEventListener("focusout", onFocusOut);
  bar.addEventListener("focusout", onFocusOut);
  // Alt+F10 from the band reaches the bar; arrows move along it; Escape goes back to the band.
  const onKey = (e: KeyboardEvent) => {
    if (e.key === "F10" && e.altKey && cur && !bar.hidden) {
      e.preventDefault();
      bar.querySelector<HTMLButtonElement>("button:not([hidden])")?.focus();
    }
  };
  hflayer.addEventListener("keydown", onKey);
  bar.addEventListener("keydown", (e) => {
    const items = Array.from(bar.querySelectorAll<HTMLButtonElement>("button:not([hidden])"));
    const i = items.indexOf(document.activeElement as HTMLButtonElement);
    if (e.key === "ArrowRight" || e.key === "ArrowLeft") {
      e.preventDefault();
      items[(i + (e.key === "ArrowRight" ? 1 : items.length - 1)) % items.length]?.focus();
    } else if (e.key === "Escape" && cur) {
      e.preventDefault();
      cur.clone.focus();
    }
  });
  return {
    bar,
    /** After a reflow re-cloned the bands: follow the band being edited. */
    refresh: () => {
      if (!cur) return;
      if (!cur.clone.isConnected) {
        const again = Array.from(hflayer.querySelectorAll<HTMLElement>(".docxedit-hf-clone")).find((c) => editing(c)?.src === cur!.src);
        if (again) cur = { ...cur, ...editing(again)!, clone: again };
      }
      refresh();
      place();
    },
    teardown: () => {
      hflayer.removeEventListener("focusin", onFocusIn);
      hflayer.removeEventListener("focusout", onFocusOut);
      hflayer.removeEventListener("keydown", onKey);
      bar.remove();
    },
  };
}
