// Word-like keyboard shortcuts, delegated from the editor wrapper and gated to the editable
// hosts (body, header/footer, footnote bodies) so single-key bindings such as Ctrl+R for
// right-align only fire while editing and leave the browser's own shortcuts alone everywhere
// else. Delegating from one stable ancestor (instead of binding each region) means a footnote
// body inserted after mount is covered for free. The actual commands come from the toolbar.
import type { Capabilities } from "../../types";

export interface ShortcutDeps {
  wrap: HTMLElement;
  inEditingHost: (el: HTMLElement | null) => boolean;
  caps: Capabilities;
  getActiveEl: () => HTMLElement;
  exec: (cmd: string, val?: string) => void;
  beginFormatChange: () => void;
  styleSel: (prop: string, val: string) => void;
  selectedBlocks: () => HTMLElement[];
  mark: () => void;
  syncToolbarState: () => void;
  insertLink: () => void;
  insertFurigana: () => void | Promise<void>;
  insertSectionBreak: (() => void) | null;
  /** Demote (1) or promote (-1) a list item, as the indent buttons do. */
  listIndent: (li: HTMLElement, dir: 1 | -1) => void;
  /** Toolbar actions the extra Word keys reach. */
  more: {
    clearChar: () => void;
    lineHeight: (v: string) => void;
    pageBreak: (() => void) | null;
    paragraphStyle: (v: string) => void;
    textOptions: () => void;
    changeCase: () => void;
    repeat: () => void;
    toggleTrack: (() => void) | null;
    save?: () => void;
  };
}
// Word's grow / shrink font steps (Ctrl+Shift+> / <).
const SIZE_STEPS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

export function setupShortcuts(deps: ShortcutDeps) {
  const { wrap, inEditingHost, caps, getActiveEl, exec, beginFormatChange, styleSel, selectedBlocks, mark, syncToolbarState, insertLink, insertFurigana, insertSectionBreak, listIndent, more } = deps;

  const applyBlockTag = (tag: string) => {
    getActiveEl().focus();
    document.execCommand("formatBlock", false, tag);
    for (const b of selectedBlocks()) b.removeAttribute("data-rdoc-style");
    mark();
    syncToolbarState();
  };
  // delta: +-1 point (Ctrl+] / [) or +-2 for a step through SIZE_STEPS (Ctrl+Shift+> / <).
  const changeFontSize = (delta: number) => {
    const node = window.getSelection()?.anchorNode as Node | null;
    const el = node ? (node.nodeType === 3 ? node.parentElement : (node as HTMLElement)) : null;
    let pt = 11;
    if (el) {
      const px = parseFloat(getComputedStyle(el).fontSize);
      if (px) pt = Math.round((px * 72) / 96 * 2) / 2;
    }
    let next = pt + delta;
    if (Math.abs(delta) === 2) {
      next = delta > 0 ? SIZE_STEPS.find((s) => s > pt) ?? pt + 10 : [...SIZE_STEPS].reverse().find((s) => s < pt) ?? Math.max(1, pt - 1);
    }
    beginFormatChange();
    styleSel("fontSize", `${Math.max(1, next)}pt`);
  };
  // Keys with no Ctrl/Cmd: F4 repeats, Shift+F3 changes case.
  const onFnKey = (e: KeyboardEvent) => {
    if (e.ctrlKey || e.metaKey || e.altKey || !inEditingHost(e.target as HTMLElement | null)) return;
    if (e.key === "F4" && !e.shiftKey) { e.preventDefault(); more.repeat(); }
    else if (e.key === "F3" && e.shiftKey) { e.preventDefault(); more.changeCase(); }
  };
  wrap.addEventListener("keydown", onFnKey);
  const onShortcut = (e: KeyboardEvent) => {
    if (!(e.metaKey || e.ctrlKey)) return;
    if (!inEditingHost(e.target as HTMLElement | null)) return;
    const k = e.key.toLowerCase();
    const run = (fn: () => void) => {
      e.preventDefault();
      fn();
    };
    if (e.altKey && !e.shiftKey) {
      if (/^[1-6]$/.test(k)) return run(() => applyBlockTag(`H${k}`));
      if (k === "0") return run(() => applyBlockTag("P"));
      return;
    }
    if (e.shiftKey) {
      if (k === "l") return run(() => exec("insertUnorderedList")); // bulleted list
      if (k === "7") return run(() => exec("insertOrderedList")); // numbered list
      if (caps.verticalText && k === "f") return run(insertFurigana); // furigana (ruby)
      if (caps.sections && k === "enter" && insertSectionBreak) return run(insertSectionBreak); // section break
      if (caps.fontControls && (k === ">" || e.code === "Period")) return run(() => changeFontSize(2)); // grow font
      if (caps.fontControls && (k === "<" || e.code === "Comma")) return run(() => changeFontSize(-2)); // shrink font
      if (k === "+" || e.code === "Equal") return run(() => { beginFormatChange(); exec("superscript"); });
      if (k === "n") return run(() => more.paragraphStyle("P")); // Normal
      if (k === "e" && more.toggleTrack) return run(more.toggleTrack); // track changes
      return;
    }
    switch (k) {
      case " ": return run(more.clearChar);
      case "=": return run(() => { beginFormatChange(); exec("subscript"); });
      case "1": return run(() => more.lineHeight("1"));
      case "2": return run(() => more.lineHeight("2"));
      case "5": return run(() => more.lineHeight("1.5"));
      case "enter": if (more.pageBreak) return run(more.pageBreak); return;
      case "h": return run(openReplace);
      case "p": return run(() => wrap.querySelector<HTMLElement>(".docxedit-tb-print")?.click());
      case "s": if (more.save) return run(more.save); return;
      case "d": return run(more.textOptions);
      case "b": return run(() => { beginFormatChange(); exec("bold"); });
      case "i": return run(() => { beginFormatChange(); exec("italic"); });
      case "u": return run(() => { beginFormatChange(); exec("underline"); });
      case "k": return run(insertLink);
      case "l": if (caps.alignment) return run(() => exec("justifyLeft")); return;
      case "e": if (caps.alignment) return run(() => exec("justifyCenter")); return;
      case "r": if (caps.alignment) return run(() => exec("justifyRight")); return;
      case "j": if (caps.alignment) return run(() => exec("justifyFull")); return;
      case "]": if (caps.fontControls) return run(() => changeFontSize(1)); return;
      case "[": if (caps.fontControls) return run(() => changeFontSize(-1)); return;
    }
  };
  wrap.addEventListener("keydown", onShortcut);
  // Ctrl+H: the find panel, with the focus in its replace field.
  const openReplace = () => {
    const panel = wrap.querySelector<HTMLElement>(".docxedit-find");
    if (!panel) return;
    if (panel.hidden) getActiveEl().dispatchEvent(new KeyboardEvent("keydown", { key: "f", ctrlKey: true, bubbles: true, cancelable: true }));
    panel.querySelectorAll<HTMLInputElement>(".docxedit-find-input")[1]?.focus();
  };

  // Tab inserts a real tab (an atomic, non-editable span carrying a tab character so copy/paste
  // yields a tab); Shift+Tab removes a tab immediately before the caret, else moves focus normally.
  const insertTab = () => {
    getActiveEl().focus();
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const range = sel.getRangeAt(0);
    range.deleteContents();
    const span = document.createElement("span");
    span.className = "docx-tab";
    span.setAttribute("data-docx-tab", "1");
    span.contentEditable = "false";
    span.textContent = "\t";
    range.insertNode(span);
    range.setStartAfter(span);
    range.collapse(true);
    sel.removeAllRanges();
    sel.addRange(range);
    mark();
  };
  // The list item whose start the caret is at (a collapsed caret before any of its text).
  const itemAtStart = (): HTMLElement | null => {
    const sel = window.getSelection();
    const range = sel && sel.rangeCount ? sel.getRangeAt(0) : null;
    if (!range || !range.collapsed) return null;
    const c = range.startContainer;
    const li = (c.nodeType === 1 ? (c as Element) : c.parentElement)?.closest("li") as HTMLElement | null;
    if (!li) return null;
    const before = document.createRange();
    before.setStart(li, 0);
    before.setEnd(range.startContainer, range.startOffset);
    return before.toString().replace(/\u200b/g, "") === "" ? li : null;
  };
  // Enter on an empty nested item promotes it one level, as in Word, instead of leaving the list.
  const onEnter = (e: KeyboardEvent) => {
    if (e.key !== "Enter" || e.shiftKey || e.metaKey || e.ctrlKey || e.altKey || e.isComposing) return;
    if (!inEditingHost(e.target as HTMLElement | null)) return;
    const li = itemAtStart();
    if (!li || li.parentElement?.parentElement?.tagName !== "LI") return;
    const own = Array.from(li.childNodes).filter((n) => !(n.nodeType === 1 && /^(UL|OL)$/.test((n as Element).tagName)));
    if (own.some((n) => (n.textContent ?? "").replace(/\u200b/g, "") !== "" || (n.nodeType === 1 && (n as Element).querySelector("img, .docx-shape")))) return;
    e.preventDefault();
    listIndent(li, -1);
    mark();
    syncToolbarState();
  };
  wrap.addEventListener("keydown", onEnter);
  const onTab = (e: KeyboardEvent) => {
    if (e.key !== "Tab" || e.metaKey || e.ctrlKey || e.altKey) return;
    if (!inEditingHost(e.target as HTMLElement | null)) return;
    // Tab / Shift+Tab at the start of a list item demotes / promotes it, as in Word.
    const li = itemAtStart();
    if (li) {
      e.preventDefault();
      listIndent(li, e.shiftKey ? -1 : 1);
      mark();
      syncToolbarState();
      return;
    }
    if (e.shiftKey) {
      const sel = window.getSelection();
      const range = sel && sel.rangeCount ? sel.getRangeAt(0) : null;
      if (!range || !range.collapsed) return;
      const c = range.startContainer;
      const prev = c.nodeType === 1 && range.startOffset > 0 ? c.childNodes[range.startOffset - 1] : c.previousSibling;
      const el = prev && prev.nodeType === 1 ? (prev as HTMLElement) : null;
      if (el && el.getAttribute("data-docx-tab")) {
        e.preventDefault();
        el.remove();
        mark();
      }
      return; // no preceding tab: let Shift+Tab move focus as usual
    }
    e.preventDefault();
    insertTab();
  };
  wrap.addEventListener("keydown", onTab);

  const teardown = () => {
    wrap.removeEventListener("keydown", onShortcut);
    wrap.removeEventListener("keydown", onFnKey);
    wrap.removeEventListener("keydown", onTab);
    wrap.removeEventListener("keydown", onEnter);
  };
  return { insertTab, teardown };
}
