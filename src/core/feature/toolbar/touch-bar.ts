// Touch selection bar: on a coarse pointer, where the mouse-driven float bar never shows, a small
// formatting bar appears near a text selection. It sits below the selection, clear of the
// selection handles under its ends, and the OS callout menu that rises above it; with no room
// below it goes above that callout instead.
import { t } from "../../i18n";
import { colorChooser, setupPopovers } from "../popover";
import { linkIcon } from "./icons";

export interface TouchBarDeps {
  wrap: HTMLElement;
  inEditingHost: (el: HTMLElement | null) => boolean;
  getActiveEl: () => HTMLElement;
  beginFormatChange: () => void;
  exec: (cmd: string, val?: string) => void;
  queryState: (cmd: string) => boolean;
  insertLink: () => void;
  /** Open the full character formatting controls. */
  openMore: () => void;
  /** Force touch mode (tests); else from the pointer media query. */
  coarse?: boolean;
}

const HANDLE_ROOM = 30; // below the selection: the drag handles hang about this far
const CALLOUT_ROOM = 56; // above it: the OS copy/paste callout
const ICONS = {
  clear: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true"><path d="M3 3h8M7 3 5 13M9.5 9.5l4 4M13.5 9.5l-4 4"/></svg>',
  color: '<svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><path d="M4 12 7 3h2l3 9h-1.8l-.7-2.2H6.5L5.8 12H4zm3-3.7h2L8 5.1 7 8.3z"/></svg>',
  more: '<svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><circle cx="3.5" cy="8" r="1.4"/><circle cx="8" cy="8" r="1.4"/><circle cx="12.5" cy="8" r="1.4"/></svg>',
};

export function setupTouchBar(deps: TouchBarDeps) {
  const { wrap, inEditingHost, getActiveEl, beginFormatChange, exec, queryState, insertLink, openMore } = deps;
  const coarse = deps.coarse ?? (typeof window.matchMedia === "function" && window.matchMedia("(pointer: coarse)").matches);
  const bar = document.createElement("div");
  bar.className = "docxedit-imgbar docxedit-touchbar";
  bar.setAttribute("role", "toolbar");
  bar.setAttribute("aria-label", t("touchBar"));
  bar.hidden = true;
  let saved: Range | null = null; // the selection: tapping a button may drop it on some phones
  const restore = () => {
    const sel = window.getSelection();
    if (saved && sel && saved.startContainer.isConnected) { sel.removeAllRanges(); sel.addRange(saved); }
  };
  const btn = (html: string, label: string, fn?: () => void, cls = ""): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = `docxedit-imgbar-btn ${cls}`.trim();
    b.innerHTML = html;
    b.title = label;
    b.setAttribute("aria-label", label);
    b.addEventListener("mousedown", (e) => e.preventDefault());
    if (fn) b.addEventListener("click", () => { getActiveEl().focus(); restore(); fn(); refresh(); });
    return b;
  };
  const fmt = (cmd: string) => () => { beginFormatChange(); exec(cmd); };
  const bold = btn("<b>B</b>", t("bold"), fmt("bold"));
  const italic = btn("<i>I</i>", t("italic"), fmt("italic"));
  const underline = btn("<u>U</u>", t("underline"), fmt("underline"));
  for (const b of [bold, italic, underline]) b.setAttribute("aria-pressed", "false");
  const colorBtn = btn(`${ICONS.color}<span class="rdoc-colorbar"></span>`, t("textColor"), undefined, "rdoc-color-btn");
  const link = btn(linkIcon, t("linkAria"), () => { hide(); insertLink(); });
  const clear = btn(ICONS.clear, t("clearFormatting"), () => { beginFormatChange(); exec("removeFormat"); exec("unlink"); });
  const more = btn(ICONS.more, t("moreFormatting"), () => { hide(); openMore(); });
  bar.append(bold, italic, underline, colorBtn, link, clear, more);
  wrap.appendChild(bar);
  const pops = setupPopovers(wrap, bar);
  const colors = colorChooser({
    noneLabel: t("automaticColor"), otherLabel: t("shapeOtherColor"),
    onPick: (c) => {
      getActiveEl().focus();
      restore();
      beginFormatChange();
      exec("foreColor", c ?? "#000000");
      (colorBtn.lastElementChild as HTMLElement).style.background = c ?? "";
      pops.close();
    },
  });
  pops.add(colorBtn, t("textColor"), colors.el);

  const refresh = () => {
    bold.setAttribute("aria-pressed", String(queryState("bold")));
    italic.setAttribute("aria-pressed", String(queryState("italic")));
    underline.setAttribute("aria-pressed", String(queryState("underline")));
  };
  const hide = () => {
    if (bar.contains(document.activeElement) || pops.contains(document.activeElement)) return;
    bar.hidden = true;
    pops.close();
  };
  // The selection to format, if it is a real (non-empty) one in the editor.
  const selection = (): Range | null => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || sel.isCollapsed) return null;
    const r = sel.getRangeAt(0);
    const n = r.commonAncestorContainer;
    const el = n.nodeType === 3 ? n.parentElement : (n as HTMLElement);
    if (!inEditingHost(el) || wrap.querySelector("img.sel, .docx-shape-selected")) return null;
    return r;
  };
  const place = (r: Range) => {
    const rect = r.getBoundingClientRect();
    const vv = window.visualViewport;
    const top0 = vv ? vv.offsetTop : 0, h = vv ? vv.height : window.innerHeight;
    const left0 = vv ? vv.offsetLeft : 0, w = vv ? vv.width : window.innerWidth;
    bar.style.maxWidth = `${w - 16}px`;
    const bw = bar.offsetWidth || 260, bh = bar.offsetHeight || 44;
    let top = rect.bottom + HANDLE_ROOM;
    if (top + bh > top0 + h - 8) top = rect.top - CALLOUT_ROOM - bh; // no room below: over the callout
    if (top < top0 + 8) top = top0 + h - bh - 8; // no room either: the bottom of the view
    const left = Math.max(left0 + 8, Math.min(rect.left + rect.width / 2 - bw / 2, left0 + w - bw - 8));
    bar.style.left = `${left}px`;
    bar.style.top = `${top}px`;
    pops.place();
  };
  let timer = 0;
  const onSel = () => {
    if (bar.contains(document.activeElement) || pops.contains(document.activeElement)) return;
    window.clearTimeout(timer);
    const r = selection();
    if (!r) { hide(); return; }
    // Wait for the handles to settle: dragging them fires selectionchange continuously.
    timer = window.setTimeout(() => {
      const now = selection();
      if (!now) return hide();
      saved = now.cloneRange();
      bar.hidden = false;
      refresh();
      place(now);
    }, 250);
  };
  const onScroll = () => { if (!bar.hidden && saved) place(saved); };
  bar.addEventListener("keydown", (e) => {
    const items = Array.from(bar.querySelectorAll<HTMLButtonElement>("button"));
    const i = items.indexOf(document.activeElement as HTMLButtonElement);
    if (e.key === "ArrowRight" || e.key === "ArrowLeft") {
      e.preventDefault();
      items[(i + (e.key === "ArrowRight" ? 1 : items.length - 1)) % items.length]?.focus();
    } else if (e.key === "Escape") {
      e.preventDefault();
      getActiveEl().focus();
      restore();
      bar.hidden = true;
    }
  });
  if (coarse) {
    document.addEventListener("selectionchange", onSel);
    wrap.addEventListener("scroll", onScroll, true);
    window.visualViewport?.addEventListener("resize", onScroll);
  }
  const teardown = () => {
    document.removeEventListener("selectionchange", onSel);
    wrap.removeEventListener("scroll", onScroll, true);
    window.visualViewport?.removeEventListener("resize", onScroll);
    window.clearTimeout(timer);
    pops.teardown();
    bar.remove();
  };
  return { bar, teardown };
}
