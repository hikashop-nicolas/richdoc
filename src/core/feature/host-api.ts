// Host-facing helpers: read-only mode, closing the topmost overlay (Android Back), plain text,
// and wording what a save drops.
import { t } from "../i18n";
import type { Adapter, SaveLoss } from "../types";

// Editing chrome hidden while read-only: toolbar groups (print stays), floating bars, handles.
const READ_ONLY_CSS = `
.docxedit-readonly .docxedit-toolbar > :not(.docxedit-tb-print),
.docxedit-readonly .docxedit-imgbar, .docxedit-readonly .docxedit-floatbar,
.docxedit-readonly .docxedit-resize, .docxedit-readonly .docxedit-img-handle,
.docxedit-readonly .rdoc-shape-handle, .docxedit-readonly .rdoc-shape-resize,
.docxedit-readonly .docxedit-ruler-handle { display: none !important; }`;
// Objects whose pointerdown starts a move, resize or edit bar.
const OBJECT_SEL = "img, svg, .docx-shape, .odt-shape, [data-shape-prst], .docx-chart, .docxedit-resize, .docxedit-img-handle, .rdoc-shape-handle, .rdoc-shape-resize";
// Shortcuts that only read: copy, select all, find, print, zoom.
const READ_KEYS = new Set(["c", "a", "f", "p", "g", "=", "+", "-", "0", "insert"]);

export interface ReadOnlyCtl {
  set(on: boolean): void;
  on(): boolean;
  /** Elements made editable again elsewhere (reading mode) while read-only: keep them frozen. */
  adopt(els: HTMLElement[]): void;
  teardown(): void;
}

/** Read-only mode over the editor's wrap. Local input is refused; remote applies still work. */
export function setupReadOnly(wrap: HTMLElement): ReadOnlyCtl {
  let ro = false;
  let frozen: HTMLElement[] = [];
  const style = document.createElement("style");
  style.textContent = READ_ONLY_CSS;
  // Only input aimed at the pages: the find bar and dialogs keep working.
  const inPages = (e: Event): boolean => {
    const el = e.target instanceof Element ? e.target : (e.target as Node | null)?.parentElement;
    if (!el || !el.closest(".docxedit-scroll")) return false;
    return !el.closest("input, textarea, select");
  };
  const refuse = (e: Event): void => {
    if (ro && inPages(e)) { e.preventDefault(); e.stopPropagation(); }
  };
  const onKey = (e: KeyboardEvent): void => {
    if (!ro || !inPages(e)) return;
    const k = e.key.toLowerCase();
    const edits = e.ctrlKey || e.metaKey ? !READ_KEYS.has(k) : k === "enter" || k === "tab" || k === "backspace" || k === "delete" || (k.length === 1 && !e.altKey);
    if (edits) { e.preventDefault(); e.stopPropagation(); }
  };
  const onDown = (e: PointerEvent): void => {
    if (ro && inPages(e) && (e.target as Element).closest?.(OBJECT_SEL)) e.stopPropagation();
  };
  const types = ["beforeinput", "paste", "cut", "drop", "dragstart"] as const;
  for (const ty of types) wrap.addEventListener(ty, refuse, true);
  wrap.addEventListener("keydown", onKey, true);
  wrap.addEventListener("pointerdown", onDown, true);
  return {
    set(on) {
      if (on === ro) return;
      ro = on;
      wrap.classList.toggle("docxedit-readonly", on);
      if (on) {
        wrap.appendChild(style);
        (document.activeElement as HTMLElement | null)?.blur?.();
        frozen = [...wrap.querySelectorAll<HTMLElement>('[contenteditable="true"]')];
        for (const f of frozen) f.setAttribute("contenteditable", "false");
      } else {
        style.remove();
        for (const f of frozen) f.setAttribute("contenteditable", "true");
        frozen = [];
      }
    },
    on: () => ro,
    adopt(els) {
      for (const f of els) { f.setAttribute("contenteditable", "false"); frozen.push(f); }
    },
    teardown() {
      for (const ty of types) wrap.removeEventListener(ty, refuse, true);
      wrap.removeEventListener("keydown", onKey, true);
      wrap.removeEventListener("pointerdown", onDown, true);
    },
  };
}

// Overlays by stacking: modal dialogs, then popovers and menus, then the find bar.
const LAYERS = [
  ".docxedit-dialog-overlay, [role='dialog'][aria-modal='true']",
  ".rdoc-pop, .docxedit-menu, .docxedit-change-pop, .docxedit-react-pop, .docxedit-assist-pop, .docxedit-assist-menu, [role='dialog'], [role='menu'], [role='listbox']",
  ".docxedit-find",
];

const shown = (el: HTMLElement): boolean => {
  if (!el.isConnected || el.hidden || el.closest("[hidden]")) return false;
  for (let n: HTMLElement | null = el; n; n = n.parentElement) {
    const cs = getComputedStyle(n);
    if (cs.display === "none" || cs.visibility === "hidden") return false;
  }
  return true;
};

/** Close the topmost open overlay in `wrap` the way Escape does. True when one closed. */
export function closeTopmost(wrap: HTMLElement): boolean {
  for (const sel of LAYERS) {
    const open = [...wrap.querySelectorAll<HTMLElement>(sel)].filter(shown);
    const top = open[open.length - 1]; // later in the DOM paints on top
    if (!top) continue;
    // Escape on the element its own handler listens on (an input inside, else the overlay).
    const target = (top.contains(document.activeElement) ? (document.activeElement as HTMLElement) : null)
      ?? top.querySelector<HTMLElement>("input, textarea") ?? top.querySelector<HTMLElement>("button") ?? top;
    target.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
    if (!shown(top)) return true;
    // Some popovers close only on an outside press.
    const Ev = typeof PointerEvent === "function" ? PointerEvent : MouseEvent;
    document.body.dispatchEvent(new Ev("pointerdown", { bubbles: true, cancelable: true }));
    if (!shown(top)) return true;
  }
  return false;
}

/** The body as plain text, one paragraph per line. */
export function plainText(doc: HTMLElement): string {
  const lines: string[] = [];
  const blocks = doc.querySelectorAll("p, h1, h2, h3, h4, h5, h6, li, td, th, pre");
  if (!blocks.length) return (doc.textContent ?? "").trim();
  for (const b of Array.from(blocks)) {
    if (b.querySelector("p, h1, h2, h3, h4, h5, h6, li, td, th")) continue; // only the innermost blocks
    lines.push((b.textContent ?? "").replace(/ /g, " "));
  }
  return lines.join("\n");
}

const LOSS_KEYS: Record<SaveLoss["code"], string> = {
  macros: "saveLossMacros",
  signature: "saveLossSignature",
  customData: "saveLossCustomData",
  storage: "saveLossStorage",
};

/** The adapter's save losses, worded for the user. */
export function wordLosses(adapter: Adapter): SaveLoss[] {
  let raw: { code: SaveLoss["code"]; detail?: string[] }[] = [];
  try {
    raw = adapter.saveLosses?.() ?? [];
  } catch {
    return [];
  }
  return raw.map((l) => ({ ...l, message: t(LOSS_KEYS[l.code], { names: (l.detail ?? []).join(", ") }) }));
}
