// Link bar: with the caret in a link, a small bar shows where it goes and lets the user open it
// (a web page in a new tab, a place in the document by scrolling there), edit it or remove it.
import { t } from "../i18n";

export interface LinkBarDeps {
  wrap: HTMLElement;
  doc: HTMLElement;
  mark: () => void;
  /** Open the link dialog on this link. */
  edit: (a: HTMLAnchorElement) => void;
  /** Scroll to a bookmark or heading of this document by name. */
  goTo: (name: string) => void;
}

const ic = (body: string) => `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${body}</svg>`;
const ICON = {
  open: ic('<path d="M14 4h6v6M20 4l-9 9M18 14v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h5"/>'),
  edit: ic('<path d="M4 20h4L19 9l-4-4L4 16zM13.5 6.5l4 4"/>'),
  remove: ic('<path d="M9 15l6-6M10 6l1-1a4 4 0 0 1 6 6l-1 1M14 18l-1 1a4 4 0 0 1-6-6l1-1M4 4l16 16"/>'),
};

/** Schemes a link may open in a new tab; anything else (javascript:, data:...) is never opened. */
const SAFE = /^(https?:|mailto:|tel:|ftp:)/i;

/** The link (not a bookmark marker) a node sits in. */
export function linkOf(n: Node | null): HTMLAnchorElement | null {
  const el = n && (n.nodeType === 1 ? (n as Element) : n.parentElement);
  const a = el?.closest?.("a[href]") as HTMLAnchorElement | null;
  return a && !a.classList.contains("docx-bookmark") ? a : null;
}

export function setupLinkBar(deps: LinkBarDeps) {
  const { wrap, doc, mark, edit, goTo } = deps;
  let link: HTMLAnchorElement | null = null;
  const bar = document.createElement("div");
  bar.className = "docxedit-imgbar docxedit-shapebar rdoc-linkbar";
  bar.setAttribute("role", "toolbar");
  bar.setAttribute("aria-label", t("linkBar"));
  bar.hidden = true;
  const label = document.createElement("span");
  label.className = "rdoc-bar-label";
  const btn = (icon: string, title: string, fn: () => void): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-imgbar-btn";
    b.innerHTML = icon;
    b.title = title;
    b.setAttribute("aria-label", title);
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", () => { if (link) fn(); });
    return b;
  };
  const href = () => link?.getAttribute("href") ?? "";
  const openBtn = btn(ICON.open, t("linkOpen"), () => {
    const h = href();
    if (h.startsWith("#")) goTo(decodeURIComponent(h.slice(1)));
    else if (SAFE.test(h)) window.open(h, "_blank", "noopener,noreferrer");
  });
  const editBtn = btn(ICON.edit, t("linkEdit"), () => { const a = link!; hide(); edit(a); });
  const removeBtn = btn(ICON.remove, t("linkRemove"), () => {
    const a = link!;
    hide();
    const sel = window.getSelection();
    const first = a.firstChild, last = a.lastChild;
    a.replaceWith(...Array.from(a.childNodes));
    if (sel && first && last) {
      const r = document.createRange();
      r.setStartBefore(first);
      r.setEndAfter(last);
      r.collapse(false);
      sel.removeAllRanges();
      sel.addRange(r);
    }
    mark();
  });
  bar.append(label, openBtn, editBtn, removeBtn);
  wrap.appendChild(bar);

  const place = () => {
    if (!link || !link.isConnected) return hide();
    const r = link.getBoundingClientRect(), wr = wrap.getBoundingClientRect();
    bar.style.left = `${Math.max(4, Math.min(r.left - wr.left, wr.width - bar.offsetWidth - 4))}px`;
    // Below the link: the selection bar of a phone sits above the text.
    const below = r.bottom - wr.top + 6;
    bar.style.top = `${below + bar.offsetHeight <= wr.height - 4 ? below : Math.max(4, r.top - wr.top - bar.offsetHeight - 6)}px`;
  };
  function hide(): void {
    link = null;
    bar.hidden = true;
  }
  const show = (a: HTMLAnchorElement) => {
    link = a;
    const h = href();
    const inDoc = h.startsWith("#");
    label.textContent = inDoc ? decodeURIComponent(h.slice(1)) : h;
    label.title = h;
    openBtn.hidden = !inDoc && !SAFE.test(h);
    const title = t(inDoc ? "linkGoTo" : "linkOpen");
    openBtn.title = title;
    openBtn.setAttribute("aria-label", title);
    bar.hidden = false;
    place();
  };
  // A collapsed caret in a link shows the bar; a selection belongs to the formatting bars.
  const onSel = () => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const n = sel.anchorNode;
    if (n && bar.contains(n)) return;
    const a = sel.isCollapsed ? linkOf(n) : null;
    if (a && doc.contains(a)) { if (a !== link) show(a); else place(); return; }
    if (link && !bar.contains(document.activeElement)) hide();
  };
  const onKey = (e: KeyboardEvent) => {
    if (e.key === "Escape" && link && bar.contains(document.activeElement)) { e.preventDefault(); hide(); doc.focus(); }
  };
  const onScroll = () => { if (link) place(); };
  document.addEventListener("selectionchange", onSel);
  wrap.addEventListener("keydown", onKey);
  wrap.addEventListener("scroll", onScroll, true);
  return {
    show,
    hide,
    teardown: () => {
      document.removeEventListener("selectionchange", onSel);
      wrap.removeEventListener("keydown", onKey);
      wrap.removeEventListener("scroll", onScroll, true);
      bar.remove();
    },
  };
}
