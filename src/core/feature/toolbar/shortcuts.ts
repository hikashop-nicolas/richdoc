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
}

export function setupShortcuts(deps: ShortcutDeps) {
  const { wrap, inEditingHost, caps, getActiveEl, exec, beginFormatChange, styleSel, selectedBlocks, mark, syncToolbarState, insertLink, insertFurigana, insertSectionBreak, listIndent } = deps;

  const applyBlockTag = (tag: string) => {
    getActiveEl().focus();
    document.execCommand("formatBlock", false, tag);
    for (const b of selectedBlocks()) b.removeAttribute("data-rdoc-style");
    mark();
    syncToolbarState();
  };
  const changeFontSize = (delta: number) => {
    const node = window.getSelection()?.anchorNode as Node | null;
    const el = node ? (node.nodeType === 3 ? node.parentElement : (node as HTMLElement)) : null;
    let pt = 11;
    if (el) {
      const px = parseFloat(getComputedStyle(el).fontSize);
      if (px) pt = Math.round((px * 72) / 96);
    }
    beginFormatChange();
    styleSel("fontSize", `${Math.max(1, pt + delta)}pt`);
  };
  const onShortcut = (e: KeyboardEvent) => {
    if (!(e.metaKey || e.ctrlKey)) return;
    if (!inEditingHost(e.target as HTMLElement | null)) return;
    const k = e.key.toLowerCase();
    const run = (fn: () => void) => {
      e.preventDefault();
      fn();
    };
    if (e.altKey && !e.shiftKey) {
      if (k === "1") return run(() => applyBlockTag("H1"));
      if (k === "2") return run(() => applyBlockTag("H2"));
      if (k === "3") return run(() => applyBlockTag("H3"));
      if (k === "0") return run(() => applyBlockTag("P"));
      return;
    }
    if (e.shiftKey) {
      if (k === "l") return run(() => exec("insertUnorderedList")); // bulleted list
      if (k === "7") return run(() => exec("insertOrderedList")); // numbered list
      if (caps.verticalText && k === "f") return run(insertFurigana); // furigana (ruby)
      if (caps.sections && k === "enter" && insertSectionBreak) return run(insertSectionBreak); // section break
      return;
    }
    switch (k) {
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
    wrap.removeEventListener("keydown", onTab);
  };
  return { teardown };
}
