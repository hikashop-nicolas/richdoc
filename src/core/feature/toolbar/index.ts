// Toolbar: the formatting controls and their wiring. Builds the button/select factories, the
// bold/italic/underline + list + alignment commands (execCommand), the font / size / colour
// pickers, link / page-break / image / table / field / comment actions, and the caret-state
// sync, then lays the row out with progressive grouping + an overflow popover. Named styles,
// the floating bar, the keyboard shortcuts and the icons each live in a sibling module.
import { t } from "../../i18n";
import { fieldLang } from "../../fieldfmt";
import { makeDialogAccessible } from "../dialog-a11y";
import { firstFontFamily, fontSizeToHalfPt } from "../../util";
import { setupTrackChanges } from "../track-changes";
import { setupStyles } from "./styles";
import { setupFloatBar } from "./float-bar";
import { setupShortcuts } from "./shortcuts";
import { setupReferences } from "./references";
import { setupEquation } from "../equation";
import { setupSymbols } from "../symbols";
import { setupFontPicker } from "./font-picker";
import { setupTouchBar } from "./touch-bar";
import { colorSlot, colorSplit, hiliteColors, shadeColors, type ColorSplitOptions } from "./color-split";
import { askText, caretRect, fitX } from "../popover";
import type { FieldKind } from "../form-fields";
import { LIST_PRESETS, applyListPreset, customPreset, labelStyledLists, matchLevelIndent, shiftItemLevel, styleNewSublist, type ListPreset, type LvlFmt } from "../../liststyle";
import {
  alignIcon, indentIcon, bulletIcon, numberIcon, linkIcon, pbIcon, imgIcon, cmtIcon,
  supIcon, subIcon, lineSpacingIcon, textOptionsIcon, formatPainterIcon, clipboardIcon, tableIcon, fieldIcon, furiganaIcon, footnoteIcon, bookmarkIcon, xrefIcon, captionIcon, equationIcon, symbolIcon, tabIcon, borderIcon, undoIcon, redoIcon, caret, styleGroupSvg, insertGroupSvg, INSERT_ICONS, clearFormatIcon, fontColorIcon, highlightIcon, paraShadingIcon,
} from "./icons";
import type { Adapter, Capabilities, CommentThread, EditorOptions, NewStyle, RichDoc } from "../../types";

export interface ToolbarDeps {
  toolbar: HTMLElement;
  wrap: HTMLElement;
  doc: HTMLElement;
  regions: HTMLElement[];
  caps: Capabilities;
  options: EditorOptions;
  parts: RichDoc;
  adapter: Adapter;
  getActiveEl: () => HTMLElement;
  mark: (coalesce?: string) => void;
  undo: () => void;
  redo: () => void;
  positionCards: () => void;
  addThreadCard: (thread: CommentThread) => HTMLElement;
  setActiveComment: (id: string | null) => void;
  allocId: () => string;
  freshParaId: () => string;
  insertImage: () => void;
  styleBar: HTMLElement; // the bottom-bar left slot for the style pickers
  newStyles: NewStyle[]; // styles authored in-session, collected for save
  newStyleCss: HTMLStyleElement; // live <style> for the appearance of in-session styles
  vertical: boolean; // vertical (tategaki) writing, for the floating bar layout
  insertSectionBreak: (() => void) | null; // section-break action (Ctrl+Shift+Enter), null if unsupported
  insertBreakDialog?: (() => void) | null; // the Insert menu's break dialog (section types, column break)
  insertNote: (kind: "footnote" | "endnote", text: string) => void; // insert a footnote/endnote at the caret
  insertShape?: (kind: string) => void; // insert a text box / shape (a basic kind or a gallery id)
  shapeGallery?: () => { group: string; items: { id: string; label: string; icon: string }[] }[];
  shapeTextBox?: boolean; // whether Insert > Shape offers a text box
  insertChart?: () => void; // insert a chart and open its dialog
  insertFormField?: (kind: FieldKind) => void; // insert a form field / content control
  editBand?: (kind: "header" | "footer") => void; // go to (or start) the header / footer
  updateAllFields?: () => void; // recompute every field (F9)
}

export function setupToolbar(deps: ToolbarDeps) {
  const {
    toolbar, wrap, doc, regions, caps, options, parts, adapter, getActiveEl, mark, undo, redo, positionCards,
    addThreadCard, setActiveComment, allocId, freshParaId, insertImage, styleBar,
    newStyles, newStyleCss, vertical, insertSectionBreak, insertBreakDialog, insertNote, insertShape, shapeGallery, shapeTextBox = true, insertChart, editBand, insertFormField, updateAllFields,
  } = deps;

  // An element counts as an editing host when it is inside the body/header/footer regions, or
  // inside a header/footer clone or a footnote/endnote body. The latter two live outside the
  // `regions` array (in the page overlay), so formatting state, the floating bar and selection
  // capture must recognise them explicitly or they would only respond inside the body.
  const inEditingHost = (el: HTMLElement | null): boolean =>
    !!el && (regions.some((r) => r.contains(el)) || !!el.closest(".docxedit-hf-clone, .docxedit-note"));

  // Clicking a toolbar <select> can drop the editor's selection (especially a non-collapsed
  // one). Capture it on mousedown, restore it before a style action reads it.
  let savedSel: Range | null = null;
  const captureSel = (): void => {
    const s = window.getSelection();
    if (!s || !s.rangeCount) return;
    const r = s.getRangeAt(0);
    const n = r.startContainer;
    const el = n.nodeType === 3 ? n.parentElement : (n as HTMLElement);
    if (inEditingHost(el)) savedSel = r.cloneRange();
  };
  const restoreSel = (): void => {
    if (!savedSel) return;
    const s = window.getSelection();
    if (s) {
      s.removeAllRanges();
      s.addRange(savedSel);
    }
  };

  // Named styles are created later (they need queryState/selectedBlocks/syncToolbarState), but
  // syncToolbarState refers to them, so the holder is declared up front.
  let styles: ReturnType<typeof setupStyles> | null = null;

  // The last formatting command, for F4 (repeat).
  let lastAction: (() => void) | null = null;
  const REPEATABLE = new Set(["bold", "italic", "underline", "strikeThrough", "superscript", "subscript", "foreColor", "hiliteColor", "fontName", "justifyLeft", "justifyCenter", "justifyRight", "justifyFull", "insertUnorderedList", "insertOrderedList", "removeFormat", "formatBlock"]);
  const exec = (cmd: string, val?: string) => {
    getActiveEl().focus();
    document.execCommand(cmd, false, val);
    if (REPEATABLE.has(cmd)) lastAction = () => { beginFormatChange(); exec(cmd, val); };
    mark();
    syncToolbarState();
  };
  // Format a keyboard shortcut for tooltips, platform-aware (⌘ on Mac, Ctrl elsewhere).
  const isMac = /Mac|iPhone|iPad/.test((typeof navigator !== "undefined" && (navigator.platform || navigator.userAgent)) || "");
  const sc = (key: string, opts: { shift?: boolean; alt?: boolean } = {}): string =>
    isMac
      ? `${opts.alt ? "⌥" : ""}${opts.shift ? "⇧" : ""}⌘${key.toUpperCase()}`
      : `Ctrl+${opts.alt ? "Alt+" : ""}${opts.shift ? "Shift+" : ""}${key.toUpperCase()}`;
  const withSc = (title: string, key: string, opts?: { shift?: boolean; alt?: boolean }): string => `${title} (${sc(key, opts)})`;
  // A size chosen with nothing selected: the browser marks what is typed next with its own largest
  // size, as it does for bold, and the mark is then given the real size.
  let nextSize: { val: string; node: Node; offset: number } | null = null;
  const sizeNextTyping = (val: string, at: Range): void => {
    document.execCommand("styleWithCSS", false, "true");
    document.execCommand("fontSize", false, "7");
    const now = window.getSelection()?.rangeCount ? window.getSelection()!.getRangeAt(0) : at;
    nextSize = { val, node: now.startContainer, offset: now.startOffset };
    syncToolbarState();
  };
  /** The chosen size, while the caret has not moved from where it was chosen. */
  const waitingSize = (): string | null => {
    const sel = window.getSelection();
    return nextSize && sel?.isCollapsed && sel.anchorNode === nextSize.node && sel.anchorOffset === nextSize.offset ? nextSize.val : null;
  };
  wrap.addEventListener("input", (e) => {
    if (!nextSize || !inEditingHost(e.target as HTMLElement)) return;
    const val = nextSize.val;
    for (const el of Array.from((e.target as HTMLElement).querySelectorAll<HTMLElement>("[style*='xxx-large'], font[size='7']"))) {
      el.removeAttribute("size");
      el.style.fontSize = val;
      el.style.setProperty("--rdoc-ea-size", val);
    }
    nextSize = null;
    syncToolbarState();
  }, true);
  // Wrap the current selection in a span carrying one CSS property (for font size, which
  // has no execCommand equivalent in CSS mode). With only a caret, a size waits for the next typing.
  const styleSel = (prop: string, val: string) => {
    lastAction = () => { beginFormatChange(); styleSel(prop, val); };
    getActiveEl().focus();
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const range = sel.getRangeAt(0);
    if (range.collapsed) {
      if (prop === "fontSize") sizeNextTyping(val, range);
      return;
    }
    const span = document.createElement("span");
    (span.style as unknown as Record<string, string>)[prop] = val;
    // A size set here applies to East Asian text too (its own size otherwise wins, see odt).
    if (prop === "fontSize") span.style.setProperty("--rdoc-ea-size", val);
    try {
      span.appendChild(range.extractContents());
      range.insertNode(span);
    } catch {
      return;
    }
    sel.removeAllRanges();
    const r2 = document.createRange();
    r2.selectNodeContents(span);
    sel.addRange(r2);
    mark();
    syncToolbarState();
  };
  const btn = (label: string, title: string, fn: () => void, cls = "") => {
    const b = document.createElement("button");
    b.type = "button";
    b.textContent = label;
    b.title = title;
    b.setAttribute("aria-label", title);
    if (cls) b.className = cls;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", fn);
    return b;
  };
  const sep = () => {
    const s = document.createElement("span");
    s.className = "sep";
    return s;
  };
  const iconBtn = (svg: string, title: string, fn: () => void) => {
    const b = btn("", title, fn);
    b.innerHTML = svg;
    return b;
  };

  // Colour split buttons: text colour, highlight, paragraph shading (built below with paraShade).
  // Their current colours are shared with the floating bar.
  const fontColor = colorSlot("#c00000");
  const hiliteColor = colorSlot("#ffff00");
  const shadeColor = colorSlot("#fff2a8");
  const split = (o: Pick<ColorSplitOptions, "icon" | "label" | "noneLabel" | "slot" | "colors" | "apply">) => colorSplit({
    ...o, arrowLabel: t("pickColorFor", { name: o.label }), otherLabel: t("shapeOtherColor"),
    host: wrap, fit: true, onOpen: captureSel, beforePick: restoreSel,
  });
  const fontSplit = split({
    icon: fontColorIcon, label: t("textColor"), noneLabel: t("automaticColor"), slot: fontColor,
    apply: (c) => { beginFormatChange(); exec("foreColor", c ?? "#000000"); },
  });
  // A named highlight maps to w:highlight, any other colour to w:shd shading.
  const hiliteSplit = split({
    icon: highlightIcon, label: t("highlight"), noneLabel: t("noColor"), slot: hiliteColor, colors: hiliteColors(),
    apply: (c) => { beginFormatChange(); exec("hiliteColor", c ?? "transparent"); },
  });

  // Fonts/sizes the document actually uses but that are not in the defaults are added to
  // the pickers, so the caret-sync can show them instead of falling back to the placeholder.
  const BASE_SIZES = ["8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "32", "48"];
  const docFonts = new Set<string>();
  const docSizes = new Set<string>();
  const scanStyles = (root: Element): void => {
    for (const el of Array.from(root.querySelectorAll<HTMLElement>("[style]"))) {
      const fam = firstFontFamily(el.style.fontFamily);
      if (fam) docFonts.add(fam);
      const hp = fontSizeToHalfPt(el.style.fontSize);
      if (hp) docSizes.add(String(Math.round(hp / 2)));
    }
  };
  scanStyles(doc);
  if (parts.defaultFont) docFonts.add(parts.defaultFont);
  // A new (empty) document starts in its default font, or Arial.
  const isNewDoc = caps.fontControls && !doc.textContent?.trim();
  const defFont = parts.defaultFont || "Arial";
  if (isNewDoc) docFonts.add(defFont);
  const SIZES = [...new Set([...BASE_SIZES, ...docSizes])].sort((a, b) => Number(a) - Number(b));
  const fontPicker = setupFontPicker({
    wrap, docFonts: [...docFonts], fontOptions: options.fonts, getActiveEl, captureSel, restoreSel,
    apply: (v) => {
      beginFormatChange();
      exec("fontName", v);
    },
  });
  const fontSel = fontPicker.select;

  // Font size: an editable combobox, so 10.5 or 13 can be typed as well as picked.
  const sizeSel = document.createElement("input");
  sizeSel.type = "text";
  sizeSel.inputMode = "decimal";
  sizeSel.className = "docxedit-tb-size";
  sizeSel.title = t("size");
  sizeSel.setAttribute("aria-label", t("size"));
  sizeSel.placeholder = t("size");
  // The sizes are a real select beside the box: Android's web view shows no datalist.
  const sizeList = document.createElement("select");
  sizeList.className = "docxedit-tb-sizes";
  sizeList.title = t("size");
  sizeList.setAttribute("aria-label", t("size"));
  for (const v of SIZES) sizeList.appendChild(new Option(v, v));
  sizeList.selectedIndex = -1;
  const sizeBox = document.createElement("span");
  sizeBox.className = "docxedit-tb-sizebox";
  sizeBox.append(sizeSel, sizeList);
  let applied = ""; // Enter applies, and leaving the box then reports the same change again
  const applySize = (): void => {
    const v = parseFloat(sizeSel.value.replace(",", "."));
    if (!(v >= 1 && v <= 1638)) return;
    const pt = String(Math.round(v * 2) / 2); // Word sizes go by half points
    if (applied === pt) return;
    sizeSel.value = applied = pt;
    restoreSel();
    beginFormatChange();
    styleSel("fontSize", `${pt}pt`);
  };
  sizeSel.addEventListener("mousedown", captureSel);
  sizeSel.addEventListener("focus", () => {
    captureSel();
    applied = "";
    sizeSel.select(); // typing replaces the size
  });
  sizeSel.addEventListener("change", applySize);
  sizeSel.addEventListener("input", () => { applied = ""; });
  sizeList.addEventListener("mousedown", captureSel);
  sizeList.addEventListener("focus", captureSel);
  sizeList.addEventListener("change", () => {
    sizeSel.value = sizeList.value;
    sizeList.selectedIndex = -1; // so the same size can be picked again
    applied = "";
    applySize();
  });
  sizeSel.addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); applySize(); }
    else if (e.key === "Escape") { e.preventDefault(); restoreSel(); getActiveEl().focus(); }
  });

  // A new (empty) document gets a default font + size, shown in the pickers and applied so
  // typing starts in them. Existing documents keep their own fonts; the pickers stay blank.
  if (isNewDoc) {
    const defSize = parts.defaultSizeHalfPt ? String(parts.defaultSizeHalfPt / 2) : "11";
    fontPicker.set(defFont);
    sizeSel.value = defSize;
    doc.style.fontFamily = `'${defFont}', sans-serif`;
    doc.style.fontSize = `${defSize}pt`;
  }

  const insertPageBreak = () => {
    getActiveEl().focus();
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const range = sel.getRangeAt(0);
    range.deleteContents();
    const el = document.createElement("span");
    el.className = "docx-pagebreak";
    el.contentEditable = "false";
    el.setAttribute("data-docx-pagebreak", "manual");
    el.setAttribute("data-label", t("pageBreak"));
    range.insertNode(el);
    range.setStartAfter(el);
    range.collapse(true);
    sel.removeAllRanges();
    sel.addRange(range);
    mark();
  };

  // Comment dialog (replaces the old window.prompt flow).
  const cmtOverlay = document.createElement("div");
  cmtOverlay.className = "docxedit-dialog-overlay";
  cmtOverlay.hidden = true;
  let cmtTa: HTMLTextAreaElement;
  {
    const panel = document.createElement("div");
    panel.className = "docxedit-dialog";
    const title = document.createElement("div");
    title.className = "docxedit-dialog-title";
    title.textContent = t("addComment");
    const ta = document.createElement("textarea");
    ta.className = "docxedit-dialog-textarea";
    ta.rows = 3;
    const actions = document.createElement("div");
    actions.className = "docxedit-dialog-row docxedit-dialog-actions";
    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.className = "docxedit-menu-item";
    cancel.textContent = t("cancel");
    const ok = document.createElement("button");
    ok.type = "button";
    ok.className = "docxedit-menu-item docxedit-dialog-primary";
    ok.textContent = t("send");
    actions.append(cancel, ok);
    panel.append(title, ta, actions);
    cmtOverlay.appendChild(panel);
    wrap.appendChild(cmtOverlay);
    makeDialogAccessible(cmtOverlay);
    cancel.addEventListener("click", () => (cmtOverlay.hidden = true));
    ok.addEventListener("click", () => {
      cmtOverlay.hidden = true;
      const text = ta.value.trim();
      if (text) commitComment(text);
    });
    ta.addEventListener("keydown", (e) => {
      if (e.key === "Enter" && !e.shiftKey) {
        e.preventDefault();
        ok.click();
      }
    });
    cmtOverlay.addEventListener("keydown", (e) => {
      if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); cmtOverlay.hidden = true; getActiveEl().focus(); }
    });
    cmtTa = ta;
  }
  let cmtRange: Range | null = null;
  const addComment = () => {
    getActiveEl().focus();
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || sel.isCollapsed) {
      const tip = document.createElement("div");
      tip.className = "docxedit-cmt-pop docxedit-cmt-tip";
      tip.textContent = t("commentSelect");
      wrap.appendChild(tip);
      setTimeout(() => tip.remove(), 1800);
      return;
    }
    cmtRange = sel.getRangeAt(0).cloneRange();
    cmtTa.value = "";
    cmtOverlay.hidden = false;
    cmtTa.focus();
  };
  const commitComment = (text: string) => {
    // Restore the captured selection (the dialog moved focus away).
    if (cmtRange) {
      const sel0 = window.getSelection();
      sel0?.removeAllRanges();
      sel0?.addRange(cmtRange);
      cmtRange = null;
    }
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || sel.isCollapsed) return;
    const id = allocId();
    const author = options.author || t("defaultAuthor");
    const date = options.now || new Date().toISOString();
    const paraId = freshParaId();
    const { start, end, ref } = adapter.newCommentMarkers({ id, author, date, text, paraId });
    const range = sel.getRangeAt(0);
    const visual = document.createElement("span");
    visual.className = "docx-comment";
    visual.setAttribute("data-comment-id", id);
    visual.appendChild(range.extractContents());
    range.insertNode(visual);
    const parent = visual.parentNode;
    if (parent) {
      parent.insertBefore(start, visual);
      parent.insertBefore(end, visual.nextSibling);
      parent.insertBefore(ref, end.nextSibling);
    }
    addThreadCard({ id, author, date, text, reactions: [], replies: [], paraId, resolved: false });
    setActiveComment(id);
    positionCards();
    mark();
  };

  // Track changes (suggestion mode) lives in its own feature module; it builds its own
  // toolbar buttons and exposes beginFormatChange for the bold/italic/underline buttons.
  const { beginFormatChange, suggestBtn, reviewBtn, updateChangeButtons, teardown: teardownTrack } = setupTrackChanges({
    doc, wrap, regions, options, mark, positionCards, getActiveEl, iconBtn, btn, caps, setActiveComment,
  });

  // Toolbar: shared controls always shown; image/comment/page-break/track-changes are
  // gated by the adapter's capabilities so a format can hide what it cannot serialize.
  // The link dialog is built later (it reuses the cross-reference target helpers); insertLink just opens it.
  let openLinkDialog: () => void = () => {};
  const insertLink = () => openLinkDialog();
  // Furigana (ruby): wrap the selection in <ruby>base<rt>reading</rt></ruby>, or edit / remove the
  // reading when the caret is already inside a ruby.
  const askReading = (value: string) =>
    askText(wrap, { label: t("furiganaPrompt"), value, okLabel: t("apply"), cancelLabel: t("cancel"), anchor: caretRect() });
  const insertFurigana = async () => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const range = sel.getRangeAt(0).cloneRange();
    const node = range.startContainer;
    const el = (node.nodeType === 3 ? node.parentElement : node) as HTMLElement | null;
    if (!el || !regions.some((r) => r.contains(el))) return;
    const host = regions.find((r) => r.contains(el))!;
    const existing = el.closest("ruby");
    if (existing) {
      const rt = existing.querySelector("rt");
      const reading = await askReading(rt?.textContent ?? "");
      host.focus({ preventScroll: true });
      if (reading === null) return;
      mark();
      if (reading === "") {
        for (const r of Array.from(existing.querySelectorAll("rt"))) r.remove();
        while (existing.firstChild) existing.parentNode!.insertBefore(existing.firstChild, existing);
        existing.remove();
      } else if (rt) rt.textContent = reading;
      else { const r = document.createElement("rt"); r.textContent = reading; existing.appendChild(r); }
      return;
    }
    if (range.collapsed) return; // need a base selection to annotate
    const reading = await askReading("");
    host.focus({ preventScroll: true });
    if (!reading) { sel.removeAllRanges(); sel.addRange(range); return; }
    const ruby = document.createElement("ruby");
    ruby.appendChild(range.extractContents());
    for (const r of Array.from(ruby.querySelectorAll("rt"))) r.remove(); // base only
    const rt = document.createElement("rt");
    rt.textContent = reading;
    ruby.appendChild(rt);
    range.insertNode(ruby);
    const after = document.createRange();
    after.setStartAfter(ruby);
    after.collapse(true);
    sel.removeAllRanges();
    sel.addRange(after);
    mark();
  };
  // Named so their pressed state can be reflected from the caret (see syncToolbarState).
  const boldBtn = btn("B", withSc(t("bold"), "B"), () => { beginFormatChange(); exec("bold"); }, "docxedit-tb-bold");
  const italicBtn = btn("I", withSc(t("italic"), "I"), () => { beginFormatChange(); exec("italic"); }, "docxedit-tb-italic");
  const underlineBtn = btn("U", withSc(t("underline"), "U"), () => { beginFormatChange(); exec("underline"); }, "docxedit-tb-underline");
  const strikeBtn = btn("S", t("strikethrough"), () => { beginFormatChange(); exec("strikeThrough"); }, "docxedit-tb-strike");
  const supBtn = iconBtn(supIcon, withSc(t("superscript"), "=", { shift: true }), () => { beginFormatChange(); exec("superscript"); });
  const subBtn = iconBtn(subIcon, withSc(t("subscript"), "="), () => { beginFormatChange(); exec("subscript"); });
  // Small caps and all caps have no editing command: a span with the CSS property, turned off
  // with the property's plain value so an outer setting is undone too.
  const caretEl = (): HTMLElement | null => {
    const n = window.getSelection()?.anchorNode ?? null;
    return n ? (n.nodeType === 3 ? n.parentElement : (n as HTMLElement)) : null;
  };
  const capsOn = (prop: "textTransform" | "fontVariant", on: string) => {
    const el = caretEl();
    return !!el && inEditingHost(el) && (getComputedStyle(el)[prop] || "").includes(on);
  };
  const toggleCaps = (prop: "textTransform" | "fontVariant", on: string, off: string) => {
    beginFormatChange();
    styleSel(prop, capsOn(prop, on) ? off : on);
  };
  const smallCapsBtn = btn("Aᴀ", t("smallCaps"), () => toggleCaps("fontVariant", "small-caps", "normal"), "docxedit-tb-caps");
  const allCapsBtn = btn("AA", t("allCaps"), () => toggleCaps("textTransform", "uppercase", "none"), "docxedit-tb-caps");
  // Wrap the selection in one span and let `fn` style it; returns the span (null when collapsed).
  const wrapSel = (fn: (span: HTMLElement) => void): HTMLElement | null => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || sel.getRangeAt(0).collapsed) return null;
    const range = sel.getRangeAt(0);
    const span = document.createElement("span");
    fn(span);
    try {
      span.appendChild(range.extractContents());
      range.insertNode(span);
    } catch {
      return null;
    }
    const r2 = document.createRange();
    r2.selectNodeContents(span);
    sel.removeAllRanges();
    sel.addRange(r2);
    return span;
  };
  // Change case on the selected text itself: lower, upper, title, sentence or toggle.
  const changeCase = (mode: "lower" | "upper" | "title" | "sentence" | "toggle" | "cycle"): void => {
    getActiveEl().focus();
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || sel.getRangeAt(0).collapsed) return;
    const range = sel.getRangeAt(0);
    if (mode === "cycle") {
      // Shift+F3: lowercase, then UPPERCASE, then Capitalize Each Word.
      const txt = range.toString();
      mode = txt === txt.toLowerCase() ? "upper" : txt === txt.toUpperCase() ? "title" : "lower";
    }
    const nodes: Text[] = [];
    const walker = document.createTreeWalker(range.commonAncestorContainer, NodeFilter.SHOW_TEXT);
    for (let n = walker.currentNode.nodeType === 3 ? walker.currentNode : walker.nextNode(); n; n = walker.nextNode()) if (range.intersectsNode(n)) nodes.push(n as Text);
    let atStart = true; // sentence case: the next letter starts a sentence
    let prevLetter = false; // title case: inside a word
    const conv = (str: string): string => Array.from(str).map((ch) => {
      const letter = ch.toLowerCase() !== ch.toUpperCase();
      let out = ch;
      if (mode === "lower") out = ch.toLowerCase();
      else if (mode === "upper") out = ch.toUpperCase();
      else if (mode === "toggle") out = ch === ch.toUpperCase() ? ch.toLowerCase() : ch.toUpperCase();
      else if (mode === "title") out = letter && !prevLetter ? ch.toUpperCase() : ch.toLowerCase();
      else if (mode === "sentence") out = letter && atStart ? ch.toUpperCase() : ch.toLowerCase();
      if (letter) atStart = false;
      else if (/[.!?]/.test(ch)) atStart = true;
      prevLetter = letter || ch === "'" || ch === "\u2019";
      return out;
    }).join("");
    const startNode = range.startContainer, startOff = range.startOffset, endNode = range.endContainer, endOff = range.endOffset;
    for (const n of nodes) {
      const a = n === startNode ? startOff : 0, b = n === endNode ? endOff : n.data.length;
      n.data = n.data.slice(0, a) + conv(n.data.slice(a, b)) + n.data.slice(b);
    }
    const r = document.createRange();
    r.setStart(startNode, startOff);
    r.setEnd(endNode, endOff);
    sel.removeAllRanges();
    sel.addRange(r);
    mark();
  };
  // "More text options": underline style, double strikethrough, hidden, character spacing, change case.
  const textPop = (() => {
    const pop = document.createElement("div");
    pop.className = "docxedit-menu docxedit-text-pop";
    pop.setAttribute("role", "dialog");
    pop.setAttribute("aria-label", t("moreTextOptions"));
    pop.hidden = true;
    const lab = (key: string, el: HTMLElement): HTMLLabelElement => {
      const l = document.createElement("label");
      l.className = "docxedit-dialog-num";
      l.append(document.createTextNode(t(key)), el);
      return l;
    };
    const uSel = document.createElement("select");
    for (const [v, k] of [["", "unchanged"], ["none", "underlineNone"], ["single", "underlineSingle"], ["double", "underlineDouble"], ["thick", "underlineThick"], ["dotted", "underlineDotted"], ["dashed", "underlineDashed"], ["wavy", "underlineWavy"]]) uSel.add(new Option(t(k), v));
    const spacing = document.createElement("input");
    spacing.type = "number";
    spacing.step = "0.5";
    spacing.min = "-20";
    spacing.max = "100";
    const chk = (key: string): [HTMLLabelElement, HTMLInputElement] => {
      const l = document.createElement("label");
      l.className = "docxedit-pagesetup-check";
      const i = document.createElement("input");
      i.type = "checkbox";
      l.append(i, document.createTextNode(t(key)));
      return [l, i];
    };
    const [dsLab, ds] = chk("doubleStrikethrough");
    const [hidLab, hid] = chk("hiddenText");
    const row = (...els: HTMLElement[]): HTMLElement => { const r = document.createElement("div"); r.className = "docxedit-dialog-row"; r.append(...els); return r; };
    const head = document.createElement("div");
    head.className = "docxedit-list-head";
    head.textContent = t("changeCase");
    const caseRow = row();
    caseRow.setAttribute("role", "group");
    caseRow.setAttribute("aria-label", t("changeCase"));
    for (const [mode, k] of [["sentence", "caseSentence"], ["lower", "caseLower"], ["upper", "caseUpper"], ["title", "caseTitle"], ["toggle", "caseToggle"]] as const) {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "docxedit-menu-item";
      b.textContent = t(k);
      b.addEventListener("mousedown", (e) => e.preventDefault());
      b.addEventListener("click", (e) => { e.stopPropagation(); restore(); changeCase(mode); close(); });
      caseRow.appendChild(b);
    }
    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.className = "docxedit-menu-item";
    cancel.textContent = t("cancel");
    const ok = document.createElement("button");
    ok.type = "button";
    ok.className = "docxedit-menu-item docxedit-dialog-primary";
    ok.textContent = t("apply");
    const actions = row(cancel, ok);
    actions.classList.add("docxedit-dialog-actions");
    pop.append(row(lab("underlineStyle", uSel), lab("charSpacingPt", spacing)), dsLab, hidLab, head, caseRow, actions);
    wrap.appendChild(pop);
    let saved: Range | null = null;
    let init = { ds: false, hid: false, sp: "" };
    const restore = (): void => {
      getActiveEl().focus({ preventScroll: true });
      if (saved) { const sel = window.getSelection(); sel?.removeAllRanges(); sel?.addRange(saved); }
    };
    const close = (): void => {
      pop.hidden = true;
      textBtn.setAttribute("aria-expanded", "false");
    };
    const intersecting = (sel: string): HTMLElement[] => {
      const r = window.getSelection()?.getRangeAt(0);
      return r ? Array.from(getActiveEl().querySelectorAll<HTMLElement>(sel)).filter((el) => r.intersectsNode(el)) : [];
    };
    const apply = (): void => {
      restore();
      beginFormatChange();
      const u = uSel.value;
      if (u === "none") {
        for (const el of intersecting("[data-rdoc-u]")) { el.removeAttribute("data-rdoc-u"); el.style.removeProperty("text-decoration"); el.style.removeProperty("text-decoration-style"); el.style.removeProperty("text-decoration-thickness"); }
        if (queryState("underline")) document.execCommand("underline");
      } else if (u) {
        wrapSel((sp) => {
          sp.setAttribute("data-rdoc-u", u);
          sp.style.textDecoration = "underline";
          if (u === "thick") sp.style.setProperty("text-decoration-thickness", "2px");
          else if (u !== "single") sp.style.setProperty("text-decoration-style", u === "dashed" ? "dashed" : u);
        });
      }
      if (ds.checked !== init.ds) {
        if (ds.checked) wrapSel((sp) => sp.classList.add("docx-dstrike"));
        else for (const el of intersecting(".docx-dstrike")) el.classList.remove("docx-dstrike");
      }
      if (hid.checked !== init.hid) {
        if (hid.checked) wrapSel((sp) => sp.classList.add("docx-hidden"));
        else for (const el of intersecting(".docx-hidden")) el.classList.remove("docx-hidden");
      }
      if (spacing.value !== init.sp) {
        const v = parseFloat(spacing.value);
        wrapSel((sp) => { sp.style.letterSpacing = Number.isFinite(v) && v !== 0 ? `${v}pt` : "0pt"; });
      }
      close();
      mark();
      syncToolbarState();
    };
    ok.addEventListener("click", (e) => { e.stopPropagation(); apply(); });
    cancel.addEventListener("click", (e) => { e.stopPropagation(); close(); restore(); });
    pop.addEventListener("click", (e) => e.stopPropagation());
    pop.addEventListener("keydown", (e) => {
      if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); close(); restore(); }
      else if (e.key === "Enter" && (e.target as HTMLElement).tagName === "INPUT") { e.preventDefault(); apply(); }
    });
    const open = (anchor: HTMLElement): void => {
      const sel = window.getSelection();
      saved = sel && sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
      const el = caretEl();
      if (!saved || !el || !inEditingHost(el)) return;
      init = {
        ds: !!el.closest(".docx-dstrike"),
        hid: !!el.closest(".docx-hidden"),
        sp: (() => { const v = parseFloat(getComputedStyle(el).letterSpacing); return Number.isFinite(v) && v ? String(Math.round(v * 0.75 * 10) / 10) : ""; })(),
      };
      uSel.value = "";
      ds.checked = init.ds;
      hid.checked = init.hid;
      spacing.value = init.sp;
      pop.hidden = false;
      textBtn.setAttribute("aria-expanded", "true");
      const vis = anchor.getBoundingClientRect().width > 0 ? anchor : toolbar;
      const r = vis.getBoundingClientRect(), wr = wrap.getBoundingClientRect();
      pop.style.top = `${r.bottom - wr.top + 2}px`;
      fitX(pop, wrap, r.left - wr.left);
      uSel.focus();
    };
    return { el: pop, open, close };
  })();
  const textBtn = iconBtn(textOptionsIcon, t("moreTextOptions"), () => {});
  textBtn.setAttribute("aria-haspopup", "dialog");
  textBtn.setAttribute("aria-expanded", "false");
  textBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    if (!textPop.el.hidden) return textPop.close();
    textPop.open(textBtn);
    const host = textBtn.closest<HTMLElement>(".docxedit-tb-groupmenu, .docxedit-tb-overflow");
    if (host && !textPop.el.hidden) host.hidden = true; // the group menu would cover the popover
  });
  // Format painter: copy the caret's character formatting, then paint it on the next selection.
  // A double click keeps it on until Escape or another click on the button.
  let painter: { css: Record<string, string>; cstyle: string | null; sticky: boolean } | null = null;
  const painterBtn = iconBtn(formatPainterIcon, t("formatPainter"), () => {});
  painterBtn.setAttribute("aria-pressed", "false");
  const setPainter = (p: typeof painter): void => {
    painter = p;
    painterBtn.classList.toggle("is-on", !!p);
    painterBtn.setAttribute("aria-pressed", String(!!p));
    wrap.classList.toggle("rdoc-painting", !!p);
  };
  const capturePainter = (): typeof painter => {
    const el = caretEl();
    if (!el || !inEditingHost(el)) return null;
    const cs = getComputedStyle(el);
    const css: Record<string, string> = {
      "font-weight": parseInt(cs.fontWeight, 10) >= 600 || cs.fontWeight === "bold" ? "bold" : "normal",
      "font-style": cs.fontStyle === "italic" ? "italic" : "normal",
    };
    const deco = [queryState("underline") && "underline", queryState("strikeThrough") && "line-through"].filter(Boolean).join(" ");
    if (deco) css["text-decoration"] = deco;
    if (cs.color) css["color"] = cs.color;
    const fam = firstFontFamily(cs.fontFamily);
    if (fam && caps.fontControls) css["font-family"] = `'${fam}'`;
    const hp = fontSizeToHalfPt(cs.fontSize);
    if (hp && caps.fontControls) css["font-size"] = `${hp / 2}pt`;
    for (let a: HTMLElement | null = el; a && inEditingHost(a); a = a.parentElement) {
      if (a.style.backgroundColor) { css["background-color"] = a.style.backgroundColor; break; }
      if (/^(P|LI|H[1-6]|TD)$/.test(a.tagName)) break;
    }
    return { css, cstyle: el.closest("[data-rdoc-cstyle]")?.getAttribute("data-rdoc-cstyle") ?? null, sticky: false };
  };
  painterBtn.addEventListener("click", (e) => {
    if (e.detail >= 2) { if (painter) painter.sticky = true; return; } // double click: keep painting
    setPainter(painter ? null : capturePainter());
  });
  const paint = (): void => {
    if (!painter) return;
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || sel.isCollapsed || !inEditingHost(caretEl())) return;
    const p = painter;
    beginFormatChange();
    document.execCommand("removeFormat");
    wrapSel((sp) => {
      for (const [k, v] of Object.entries(p.css)) sp.style.setProperty(k, v);
      if (p.cstyle) sp.setAttribute("data-rdoc-cstyle", p.cstyle);
    });
    mark();
    syncToolbarState();
    if (!p.sticky) setPainter(null);
  };
  const onPaintUp = (): void => { if (painter) setTimeout(paint, 0); };
  const onPaintKey = (e: KeyboardEvent): void => { if (painter && e.key === "Escape") setPainter(null); };
  for (const r of regions) r.addEventListener("pointerup", onPaintUp);
  wrap.addEventListener("keydown", onPaintKey);

  // Cut, copy, paste and paste as plain text, for when the keys are not known (no context menu here).
  const clipMenu = document.createElement("div");
  clipMenu.className = "docxedit-menu";
  clipMenu.setAttribute("role", "menu");
  clipMenu.setAttribute("aria-label", t("clipboard"));
  clipMenu.hidden = true;
  const pasteFrom = async (plain: boolean): Promise<void> => {
    const host = getActiveEl();
    let html = "", text = "";
    try {
      if (!plain && navigator.clipboard?.read) {
        for (const item of await navigator.clipboard.read()) {
          if (item.types.includes("text/html")) html = await (await item.getType("text/html")).text();
          if (item.types.includes("text/plain")) text = await (await item.getType("text/plain")).text();
        }
      } else text = (await navigator.clipboard?.readText?.()) ?? "";
    } catch {
      return; // no clipboard access: the keys still work
    }
    host.focus({ preventScroll: true });
    restoreSel();
    if (html) {
      const dt = new DataTransfer();
      dt.setData("text/html", html);
      dt.setData("text/plain", text);
      const ev = new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true });
      host.dispatchEvent(ev);
      if (ev.defaultPrevented) return;
      document.execCommand("insertHTML", false, html);
    } else if (text) document.execCommand("insertText", false, text);
    mark();
  };
  for (const [key, run] of [
    ["cut", () => { restoreSel(); document.execCommand("cut"); mark(); }],
    ["copy", () => { restoreSel(); document.execCommand("copy"); }],
    ["paste", () => void pasteFrom(false)],
    ["pastePlain", () => void pasteFrom(true)],
  ] as const) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-menu-item";
    b.setAttribute("role", "menuitem");
    b.textContent = t(key);
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", (e) => { e.stopPropagation(); clipMenu.hidden = true; clipBtn.setAttribute("aria-expanded", "false"); run(); });
    clipMenu.appendChild(b);
  }
  const clipBtn = iconBtn(clipboardIcon, t("clipboard"), () => {});
  clipBtn.setAttribute("aria-haspopup", "menu");
  clipBtn.setAttribute("aria-expanded", "false");
  clipBtn.addEventListener("mousedown", captureSel);
  clipBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    captureSel();
    const r = clipBtn.getBoundingClientRect(), wr = wrap.getBoundingClientRect();
    clipMenu.hidden = !clipMenu.hidden;
    clipBtn.setAttribute("aria-expanded", String(!clipMenu.hidden));
    clipMenu.style.top = `${r.bottom - wr.top + 2}px`;
    fitX(clipMenu, wrap, r.left - wr.left);
    if (!clipMenu.hidden && e.detail === 0) clipMenu.querySelector<HTMLElement>("button")?.focus();
  });
  clipMenu.addEventListener("keydown", (e) => {
    if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); clipMenu.hidden = true; clipBtn.setAttribute("aria-expanded", "false"); clipBtn.focus(); }
  });
  // Clear formatting keeps links. Character only (Ctrl+Space), or all: the paragraphs go back to Normal too.
  const clearCharFormatting = () => {
    beginFormatChange();
    exec("removeFormat");
    const sel = window.getSelection();
    const range = sel && sel.rangeCount ? sel.getRangeAt(0) : null;
    if (!range) return;
    for (const s of Array.from(getActiveEl().querySelectorAll<HTMLElement>("[data-rdoc-cstyle]"))) if (range.intersectsNode(s)) s.removeAttribute("data-rdoc-cstyle");
    mark();
  };
  const clearAllFormatting = () => {
    clearCharFormatting();
    const blocks = selectedBlocks();
    if (blocks.some((b) => /^(H[1-6]|BLOCKQUOTE|PRE)$/.test(b.tagName))) document.execCommand("formatBlock", false, "P");
    for (const b of selectedBlocks()) {
      b.removeAttribute("data-rdoc-style");
      for (const p of ["text-align", "margin-left", "margin-right", "margin-top", "margin-bottom", "text-indent", "line-height", "background-color", "border-top", "border-right", "border-bottom", "border-left", "padding"]) b.style.removeProperty(p);
      if (!b.getAttribute("style")) b.removeAttribute("style");
    }
    mark();
    syncToolbarState();
  };
  const clearBtn = iconBtn(clearFormatIcon, t("clearFormatting"), clearAllFormatting);
  const alignLeftBtn = caps.alignment ? iconBtn(alignIcon([[2, 12], [2, 8], [2, 11]]), withSc(t("alignLeft"), "L"), () => exec("justifyLeft")) : null;
  const alignCenterBtn = caps.alignment ? iconBtn(alignIcon([[2, 12], [4, 8], [3, 10]]), withSc(t("alignCenter"), "E"), () => exec("justifyCenter")) : null;
  const alignRightBtn = caps.alignment ? iconBtn(alignIcon([[2, 12], [6, 8], [3, 11]]), withSc(t("alignRight"), "R"), () => exec("justifyRight")) : null;
  const alignJustifyBtn = caps.alignment ? iconBtn(alignIcon([[2, 12], [2, 12], [2, 12]]), withSc(t("alignJustify"), "J"), () => exec("justifyFull")) : null;

  // Paragraph indent + line spacing operate on the block(s) intersecting the selection.
  const BLOCK_SEL = "p,h1,h2,h3,h4,h5,h6,li,blockquote,div";
  const selectedBlocks = (): HTMLElement[] => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return [];
    const region = getActiveEl();
    const blockOf = (n: Node | null): HTMLElement | null => {
      const el = n ? (n.nodeType === 3 ? n.parentElement : (n as Element)) : null;
      const b = el?.closest?.(BLOCK_SEL) as HTMLElement | null;
      return b && region.contains(b) && !b.classList.contains("docxedit-doc") ? b : null;
    };
    const range = sel.getRangeAt(0);
    const start = blockOf(range.startContainer);
    const end = blockOf(range.endContainer);
    const out: HTMLElement[] = start ? [start] : [];
    let n = start;
    while (n && n !== end) {
      n = n.nextElementSibling as HTMLElement | null;
      if (n && n.matches(BLOCK_SEL)) out.push(n);
    }
    if (end && !out.includes(end)) out.push(end);
    return out;
  };
  const STEP = 48; // 0.5in
  const marginAdjust = (b: HTMLElement, dir: 1 | -1) => {
    const next = Math.max(0, (parseFloat(b.style.marginLeft) || 0) + dir * STEP);
    b.style.marginLeft = next ? `${next}px` : "";
  };
  // Indent a list item by sinking it into a sublist on its previous sibling (real nesting,
  // so it round-trips as w:ilvl / a deeper text:list rather than a margin).
  const indentLi = (li: HTMLElement) => {
    const prev = li.previousElementSibling as HTMLElement | null;
    if (!prev || prev.tagName !== "LI") return marginAdjust(li, 1); // first item can't nest
    const parentTag = (li.parentElement?.tagName ?? "UL").toLowerCase();
    let sub = prev.lastElementChild as HTMLElement | null;
    if (!sub || (sub.tagName !== "UL" && sub.tagName !== "OL")) {
      sub = li.ownerDocument.createElement(parentTag);
      prev.appendChild(sub);
      styleNewSublist(sub);
    }
    sub.appendChild(li);
    shiftItemLevel(li, 1);
    matchLevelIndent(li);
  };
  const outdentLi = (li: HTMLElement) => {
    const parentList = li.parentElement as HTMLElement | null;
    const grandLi = parentList?.parentElement as HTMLElement | null;
    if (!parentList || !grandLi || grandLi.tagName !== "LI") return marginAdjust(li, -1); // already top level
    const outerList = grandLi.parentElement as HTMLElement;
    // following siblings stay nested under the outdented item, preserving their depth
    let next: Element | null = li.nextElementSibling;
    if (next) {
      const newSub = li.ownerDocument.createElement(parentList.tagName.toLowerCase());
      while (next) {
        const after: Element | null = next.nextElementSibling;
        newSub.appendChild(next);
        next = after;
      }
      li.appendChild(newSub);
    }
    outerList.insertBefore(li, grandLi.nextElementSibling);
    if (!parentList.children.length) parentList.remove();
    shiftItemLevel(li, -1);
    matchLevelIndent(li);
  };
  const adjustIndent = (dir: 1 | -1) => {
    getActiveEl().focus();
    for (const b of selectedBlocks()) {
      if (b.tagName === "LI") dir === 1 ? indentLi(b) : outdentLi(b);
      else marginAdjust(b, dir);
    }
    mark();
  };
  const indentBtn = iconBtn(indentIcon(1), t("indent"), () => adjustIndent(1));
  const outdentBtn = iconBtn(indentIcon(-1), t("outdent"), () => adjustIndent(-1));

  // Paragraph shading: a colour split button that fills the selected paragraphs' background,
  // round-tripping as a pPr w:shd (docx) / paragraph-properties fo:background-color (odt).
  const paraShade = (color: string | null): void => {
    getActiveEl().focus();
    for (const b of selectedBlocks()) {
      if (color) b.style.backgroundColor = color;
      else b.style.removeProperty("background-color");
    }
    mark();
  };
  const shadeSplit = caps.textColor ? split({
    icon: paraShadingIcon, label: t("paraShading"), noneLabel: t("noColor"), slot: shadeColor, colors: shadeColors(),
    apply: (c) => paraShade(c),
  }) : null;

  // Paragraph border: a menu with colour / line-style / width controls plus side presets
  // (box / top / bottom / both / none). The chosen colour, style and width are applied to the
  // selected sides; "none" clears every side.
  const BORDER_SIDES = ["top", "right", "bottom", "left"] as const;
  const borderMenu = document.createElement("div");
  borderMenu.className = "docxedit-menu";
  borderMenu.hidden = true;
  const borderOpts = document.createElement("div");
  borderOpts.className = "docxedit-border-opts";
  const bColor = document.createElement("input");
  bColor.type = "color";
  bColor.value = "#000000";
  bColor.title = t("borderColor");
  bColor.addEventListener("mousedown", (e) => e.preventDefault());
  const bStyle = document.createElement("select");
  bStyle.title = t("borderStyle");
  for (const [v, key] of [["solid", "bsSolid"], ["dashed", "bsDashed"], ["dotted", "bsDotted"], ["double", "bsDouble"]] as const) bStyle.add(new Option(t(key), v));
  const bWidth = document.createElement("select");
  bWidth.title = t("borderWidth");
  for (const w of [1, 2, 3, 4]) bWidth.add(new Option(`${w} px`, String(w)));
  borderOpts.append(bColor, bStyle, bWidth);
  borderMenu.appendChild(borderOpts);
  const applyBorder = (sides: readonly ("top" | "right" | "bottom" | "left")[] | null): void => {
    getActiveEl().focus();
    const spec = `${bWidth.value}px ${bStyle.value} ${bColor.value}`;
    for (const b of selectedBlocks()) {
      for (const s of BORDER_SIDES) b.style.removeProperty(`border-${s}`);
      if (sides) {
        for (const s of sides) b.style.setProperty(`border-${s}`, spec);
        b.style.padding = "2px 6px";
      } else {
        b.style.removeProperty("padding");
      }
    }
    mark();
    borderMenu.hidden = true;
  };
  for (const [label, sides] of [
    [t("borderAll"), BORDER_SIDES],
    [t("borderTop"), ["top"]],
    [t("borderBottom"), ["bottom"]],
    [t("borderLeft"), ["left"]],
    [t("borderRight"), ["right"]],
    [t("borderTopBottom"), ["top", "bottom"]],
    [t("borderLeftRight"), ["left", "right"]],
    [t("borderNone"), null],
  ] as const) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-menu-item";
    b.textContent = label;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", (e) => { e.stopPropagation(); applyBorder(sides); });
    borderMenu.appendChild(b);
  }
  const borderBtn = iconBtn(borderIcon, t("paraBorder"), () => {});
  borderBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    const r = borderBtn.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    borderMenu.style.left = `${r.left - wr.left}px`;
    borderMenu.style.top = `${r.bottom - wr.top + 2}px`;
    borderMenu.hidden = !borderMenu.hidden;
  });

  // Line spacing: an icon button (like the others) opening a small menu of presets.
  const lineSpacingMenu = document.createElement("div");
  lineSpacingMenu.className = "docxedit-menu";
  lineSpacingMenu.hidden = true;
  const setLineHeight = (v: string): void => {
    lastAction = () => setLineHeight(v);
    getActiveEl().focus();
    for (const b of selectedBlocks()) b.style.lineHeight = v;
    mark();
    lineSpacingMenu.hidden = true;
  };
  const lsButtons = ([["1", "1.0"], ["1.15", "1.15"], ["1.5", "1.5"], ["2", "2.0"]] as const).map(([v, label]) => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-menu-item";
    b.textContent = label;
    b.dataset.v = v;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", (e) => {
      e.stopPropagation();
      setLineHeight(v);
    });
    return b;
  });
  lineSpacingMenu.append(...lsButtons);
  // Paragraph space before/after: a default add, or an explicit 0 to remove inherited spacing.
  const SPACE_ADD = 14; // px, ~10.5pt, a sensible "add space" default
  const divider = document.createElement("div");
  divider.className = "docxedit-menu-sep";
  const setSpace = (side: "marginTop" | "marginBottom", on: boolean): void => {
    getActiveEl().focus();
    for (const b of selectedBlocks()) b.style[side] = on ? `${SPACE_ADD}px` : "0px";
    mark();
    lineSpacingMenu.hidden = true;
  };
  const spaceItem = (side: "marginTop" | "marginBottom"): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-menu-item";
    b.dataset.side = side;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", (e) => {
      e.stopPropagation();
      setSpace(side, b.dataset.on !== "1"); // toggle off when currently on
    });
    return b;
  };
  const spaceBeforeItem = spaceItem("marginTop");
  const spaceAfterItem = spaceItem("marginBottom");
  lineSpacingMenu.append(divider, spaceBeforeItem, spaceAfterItem);
  // "Paragraph...": every paragraph property in one popover (indents, spacing, line rule, flow).
  const paraPop = buildParagraphPopover();
  const paraItem = document.createElement("button");
  paraItem.type = "button";
  paraItem.className = "docxedit-menu-item";
  paraItem.textContent = t("paragraphDialog");
  paraItem.addEventListener("mousedown", (e) => e.preventDefault());
  paraItem.addEventListener("click", (e) => {
    e.stopPropagation();
    lineSpacingMenu.hidden = true;
    paraPop.open(lineSpacingBtn);
  });
  const divider2 = document.createElement("div");
  divider2.className = "docxedit-menu-sep";
  lineSpacingMenu.append(divider2, paraItem);
  function buildParagraphPopover() {
    const full = !!caps.paragraphProps;
    const pop = document.createElement("div");
    pop.className = "docxedit-menu docxedit-para-pop";
    pop.setAttribute("role", "dialog");
    pop.setAttribute("aria-label", t("paragraphDialog"));
    pop.hidden = true;
    const field = (key: string, el: HTMLInputElement | HTMLSelectElement): HTMLLabelElement => {
      const lab = document.createElement("label");
      lab.className = "docxedit-dialog-num";
      lab.append(document.createTextNode(t(key)), el);
      return lab;
    };
    const num = (step: string, min = "0"): HTMLInputElement => {
      const i = document.createElement("input");
      i.type = "number";
      i.step = step;
      i.min = min;
      return i;
    };
    const select = (opts: [string, string][]): HTMLSelectElement => {
      const sel = document.createElement("select");
      for (const [v, k] of opts) sel.add(new Option(t(k), v));
      return sel;
    };
    const check = (key: string): [HTMLLabelElement, HTMLInputElement] => {
      const lab = document.createElement("label");
      lab.className = "docxedit-pagesetup-check";
      const i = document.createElement("input");
      i.type = "checkbox";
      lab.append(i, document.createTextNode(t(key)));
      return [lab, i];
    };
    const head = (key: string): HTMLElement => {
      const h = document.createElement("div");
      h.className = "docxedit-list-head";
      h.textContent = t(key);
      return h;
    };
    const row = (...els: HTMLElement[]): HTMLElement => {
      const r = document.createElement("div");
      r.className = "docxedit-dialog-row";
      r.append(...els);
      return r;
    };
    const left = num("0.1", "-20"), right = num("0.1"), by = num("0.1");
    const special = select([["", "indentSpecialNone"], ["first", "indentFirstLine"], ["hanging", "indentHanging"]]);
    const before = num("1"), after = num("1"), at = num("0.25");
    const rule = select([["1", "lineSingle"], ["1.15", "line115"], ["1.5", "line15"], ["2", "lineDouble"], ["multiple", "lineMultiple"], ...(full ? [["exact", "lineExact"], ["atLeast", "lineAtLeast"]] as [string, string][] : [])]);
    const [keepNextLab, keepNext] = check("keepWithNext");
    const [keepLinesLab, keepLines] = check("keepLinesTogether");
    const [widowLab, widow] = check("widowControl");
    const [pbbLab, pbb] = check("pageBreakBefore");
    const atLab = field("lineAt", at);
    const syncAt = (): void => {
      atLab.hidden = !["multiple", "exact", "atLeast"].includes(rule.value);
      at.step = rule.value === "multiple" ? "0.05" : "0.5";
    };
    rule.addEventListener("change", () => {
      if (rule.value === "multiple" && !(parseFloat(at.value) > 0)) at.value = "1";
      if ((rule.value === "exact" || rule.value === "atLeast") && !(parseFloat(at.value) > 3)) at.value = "12";
      syncAt();
    });
    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.className = "docxedit-menu-item";
    cancel.textContent = t("cancel");
    const ok = document.createElement("button");
    ok.type = "button";
    ok.className = "docxedit-menu-item docxedit-dialog-primary";
    ok.textContent = t("apply");
    pop.append(
      head("indentation"), row(field("indentLeftSideCm", left), ...(full ? [field("indentRightCm", right)] : [])),
      ...(full ? [row(field("indentSpecial", special), field("indentByCm", by))] : []),
      head("spacing"), row(field("spaceBeforePt", before), field("spaceAfterPt", after)),
      row(field("lineSpacing", rule), atLab),
      ...(full ? [head("textFlow"), keepNextLab, keepLinesLab, widowLab] : []),
      ...(full && caps.pageBreak ? [pbbLab] : []),
      row(cancel, ok),
    );
    (ok.parentElement as HTMLElement).classList.add("docxedit-dialog-actions");
    wrap.appendChild(pop);
    let targets: HTMLElement[] = [];
    let saved: Range | null = null;
    let opener: HTMLElement | null = null;
    const CM = 96 / 2.54, PT = 4 / 3;
    const round = (n: number): string => String(Math.round(n * 100) / 100);
    const pageBreakBefore = (b: HTMLElement): boolean => {
      const prev = b.previousElementSibling;
      return b.getAttribute("data-rdoc-pbb") === "1" || (b.getAttribute("data-odt-break-before") === "page" && !b.hasAttribute("data-odt-masterpage")) || (!!prev && prev.getAttribute("data-docx-pagebreak") === "manual");
    };
    const fill = (b: HTMLElement): void => {
      const ml = parseFloat(b.style.marginLeft) || 0, ti = parseFloat(b.style.textIndent) || 0;
      left.value = round(ml / CM);
      right.value = round((parseFloat(b.style.marginRight) || 0) / CM);
      special.value = ti > 0 ? "first" : ti < 0 ? "hanging" : "";
      by.value = ti ? round(Math.abs(ti) / CM) : "";
      before.value = b.style.marginTop !== "" ? round((parseFloat(b.style.marginTop) || 0) / PT) : "";
      after.value = b.style.marginBottom !== "" ? round((parseFloat(b.style.marginBottom) || 0) / PT) : "";
      const lh = b.style.lineHeight;
      if (/(pt|px)$/.test(lh)) {
        rule.value = b.getAttribute("data-rdoc-line-rule") === "atLeast" ? "atLeast" : "exact";
        at.value = round(parseFloat(lh) * (lh.endsWith("px") ? 0.75 : 1));
      } else if (!lh || ["1", "1.15", "1.5", "2"].includes(lh)) {
        rule.value = lh || "1";
        at.value = "";
      } else {
        rule.value = "multiple";
        at.value = lh;
      }
      if (!rule.value) rule.value = "1"; // an exact rule on a format without it
      keepNext.checked = b.getAttribute("data-rdoc-keepnext") === "1";
      keepLines.checked = b.getAttribute("data-rdoc-keeplines") === "1";
      widow.checked = b.getAttribute("data-rdoc-widow") !== "0";
      pbb.checked = pageBreakBefore(b);
      syncAt();
    };
    const setFlag = (b: HTMLElement, attr: string, on: boolean, offValue: string | null = null): void => {
      if (on) b.setAttribute(attr, "1");
      else if (offValue) b.setAttribute(attr, offValue);
      else b.removeAttribute(attr);
    };
    const apply = (): void => {
      const len = (v: string, per: number): string => (v.trim() !== "" && Number.isFinite(parseFloat(v)) && parseFloat(v) !== 0 ? `${Math.round(parseFloat(v) * per * 100) / 100}px` : "");
      for (const b of targets) {
        b.style.marginLeft = len(left.value, CM);
        if (full) {
          b.style.marginRight = len(right.value, CM);
          const ti = special.value ? len(by.value, CM) : "";
          b.style.textIndent = ti && special.value === "hanging" ? `-${ti}` : ti;
        }
        // Spacing: an empty field leaves the style's value; 0 is an explicit "none".
        for (const [inp, prop] of [[before, "marginTop"], [after, "marginBottom"]] as const) {
          b.style[prop] = inp.value.trim() === "" ? "" : `${Math.max(0, Math.round((parseFloat(inp.value) || 0) * PT * 100) / 100)}px`;
        }
        b.removeAttribute("data-rdoc-line-rule");
        const a = parseFloat(at.value);
        if (rule.value === "multiple") b.style.lineHeight = a > 0 ? String(a) : "";
        else if (rule.value === "exact" || rule.value === "atLeast") {
          b.style.lineHeight = a > 0 ? `${a}pt` : "";
          if (a > 0 && rule.value === "atLeast") b.setAttribute("data-rdoc-line-rule", "atLeast");
        } else b.style.lineHeight = rule.value === "1" && !b.style.lineHeight ? "" : rule.value;
        if (full) {
          setFlag(b, "data-rdoc-keepnext", keepNext.checked);
          setFlag(b, "data-rdoc-keeplines", keepLines.checked);
          setFlag(b, "data-rdoc-widow", false, widow.checked ? null : "0");
          if (caps.pageBreak && pbb.checked !== pageBreakBefore(b)) {
            if (pbb.checked) b.setAttribute("data-rdoc-pbb", "1");
            else {
              b.removeAttribute("data-rdoc-pbb");
              if (!b.hasAttribute("data-odt-masterpage")) b.removeAttribute("data-odt-break-before");
              const prev = b.previousElementSibling;
              if (prev?.getAttribute("data-docx-pagebreak") === "manual") prev.remove();
            }
          }
          b.setAttribute("data-rdoc-pedit", "1");
        }
        if (!b.getAttribute("style")) b.removeAttribute("style");
      }
      close();
      mark();
      getActiveEl().dispatchEvent(new Event("input", { bubbles: true })); // reflow / repaginate
      syncToolbarState();
    };
    const close = (): void => {
      if (pop.hidden) return;
      pop.hidden = true;
      getActiveEl().focus({ preventScroll: true });
      if (saved) { const sel = window.getSelection(); sel?.removeAllRanges(); sel?.addRange(saved); }
      opener?.setAttribute("aria-expanded", "false");
    };
    ok.addEventListener("click", (e) => { e.stopPropagation(); apply(); });
    cancel.addEventListener("click", (e) => { e.stopPropagation(); close(); });
    pop.addEventListener("click", (e) => e.stopPropagation());
    pop.addEventListener("keydown", (e) => {
      if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); close(); opener?.focus(); }
      else if (e.key === "Enter" && (e.target as HTMLElement).tagName === "INPUT") { e.preventDefault(); apply(); }
    });
    const open = (anchor: HTMLElement): void => {
      targets = selectedBlocks();
      if (!targets.length) return;
      const sel = window.getSelection();
      saved = sel && sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
      opener = anchor;
      fill(targets[0]!);
      pop.hidden = false;
      const vis = anchor.getBoundingClientRect().width > 0 ? anchor : toolbar;
      const r = vis.getBoundingClientRect(), wr = wrap.getBoundingClientRect();
      pop.style.top = `${r.bottom - wr.top + 2}px`;
      fitX(pop, wrap, r.left - wr.left);
      left.focus();
    };
    return { el: pop, open, close };
  }
  // Reflect the current block's state on the two toggle items (add vs remove).
  const refreshSpaceItems = (): void => {
    const b = selectedBlocks()[0];
    const on = (prop: "marginTop" | "marginBottom"): boolean => (parseFloat(b?.style[prop] ?? "") || 0) > 0;
    const beforeOn = on("marginTop");
    const afterOn = on("marginBottom");
    spaceBeforeItem.dataset.on = beforeOn ? "1" : "0";
    spaceAfterItem.dataset.on = afterOn ? "1" : "0";
    spaceBeforeItem.textContent = t(beforeOn ? "removeSpaceBefore" : "addSpaceBefore");
    spaceAfterItem.textContent = t(afterOn ? "removeSpaceAfter" : "addSpaceAfter");
  };
  const lineSpacingBtn = iconBtn(lineSpacingIcon, t("lineSpacing"), () => {});
  lineSpacingBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    const r = lineSpacingBtn.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    lineSpacingMenu.style.left = `${r.left - wr.left}px`;
    lineSpacingMenu.style.top = `${r.bottom - wr.top + 2}px`;
    if (lineSpacingMenu.hidden) refreshSpaceItems();
    lineSpacingMenu.hidden = !lineSpacingMenu.hidden;
  });

  // --- Insert table: a button opening a grid picker (drag/hover to size, click to insert) ---
  const insertTable = (rows: number, cols: number) => {
    getActiveEl().focus();
    const table = document.createElement("table");
    table.className = "docx-table";
    table.contentEditable = "false";
    // Fill the available content width with equal columns (a <colgroup> the adapters read).
    const cs = getComputedStyle(doc);
    const avail = Math.max(120, doc.clientWidth - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.paddingRight) || 0));
    const colW = Math.floor(avail / cols);
    const colgroup = document.createElement("colgroup");
    for (let c = 0; c < cols; c++) {
      const col = document.createElement("col");
      col.style.width = `${colW}px`;
      colgroup.appendChild(col);
    }
    table.appendChild(colgroup);
    for (let r = 0; r < rows; r++) {
      const tr = table.insertRow();
      for (let c = 0; c < cols; c++) {
        const td = tr.insertCell();
        const div = document.createElement("div");
        div.className = "docx-cell";
        div.contentEditable = "true";
        div.innerHTML = "<br>";
        td.appendChild(div);
      }
    }
    // Insert as a top-level block after the block holding the caret, then a paragraph after.
    const sel = window.getSelection();
    const trailing = document.createElement("p");
    trailing.innerHTML = "<br>";
    // The caret in a table cell: the new table nests there, after the caret's paragraph.
    const startEl = sel && sel.rangeCount ? ((n) => (n.nodeType === 3 ? n.parentElement : (n as Element)))(sel.getRangeAt(0).startContainer) : null;
    const cell = startEl?.closest<HTMLElement>(".docx-cell");
    if (cell && doc.contains(cell)) {
      let at: Node | null = startEl;
      while (at && at.parentNode !== cell) at = at.parentNode;
      const w = Math.max(60, cell.clientWidth - 8);
      for (const col of Array.from(table.querySelectorAll("col"))) col.style.width = `${Math.floor(w / cols)}px`;
      cell.insertBefore(table, at ? at.nextSibling : null);
      if (!table.nextElementSibling) cell.insertBefore(trailing, table.nextSibling); // a cell ends with a paragraph
      for (let t2 = table.parentElement?.closest("table"); t2; t2 = t2.parentElement?.closest("table")) { t2.removeAttribute("data-docx-xml"); t2.removeAttribute("data-odt-xml"); }
      table.style.width = "";
    }
    let anchor: HTMLElement | null = null;
    if (sel && sel.rangeCount) {
      let el: Element | null = ((n) => (n.nodeType === 3 ? n.parentElement : (n as Element)))(sel.getRangeAt(0).startContainer);
      while (el && el.parentElement !== doc) el = el.parentElement;
      anchor = el as HTMLElement | null;
    }
    if (table.isConnected) { /* nested above */ }
    else if (anchor && anchor.parentElement === doc) {
      doc.insertBefore(table, anchor.nextSibling);
      doc.insertBefore(trailing, table.nextSibling);
    } else {
      doc.append(table, trailing);
    }
    mark();
    doc.dispatchEvent(new Event("input", { bubbles: true })); // reflow
    const firstCell = table.querySelector(".docx-cell") as HTMLElement | null;
    if (firstCell) {
      const r = document.createRange();
      r.selectNodeContents(firstCell);
      r.collapse(true);
      sel?.removeAllRanges();
      sel?.addRange(r);
      firstCell.focus();
    }
  };
  const GRID_ROWS = 8;
  const GRID_COLS = 10;
  const tablePicker = document.createElement("div");
  tablePicker.className = "docxedit-table-picker";
  tablePicker.hidden = true;
  const tableGrid = document.createElement("div");
  tableGrid.className = "docxedit-table-grid";
  const tableLabel = document.createElement("div");
  tableLabel.className = "docxedit-table-label";
  tableLabel.textContent = t("insertTable");
  const squares: HTMLElement[] = [];
  let pickR = -1, pickC = -1;
  const highlight = (rr: number, cc: number) => {
    pickR = rr;
    pickC = cc;
    for (let r = 0; r < GRID_ROWS; r++) for (let c = 0; c < GRID_COLS; c++) squares[r * GRID_COLS + c].classList.toggle("on", r <= rr && c <= cc);
    tableLabel.textContent = rr >= 0 ? `${cc + 1} × ${rr + 1}` : t("insertTable");
    if (rr >= 0) { rowsIn.value = String(rr + 1); colsIn.value = String(cc + 1); }
  };
  // The grid: hover and click with a mouse, arrows and Enter from the keyboard; a touch only sizes it.
  tablePicker.setAttribute("role", "dialog");
  tablePicker.setAttribute("aria-label", t("insertTable"));
  tableGrid.tabIndex = 0;
  tableGrid.setAttribute("aria-label", t("tableGridHint"));
  let touchPick = false;
  const pickAndInsert = (rows: number, cols: number) => {
    tablePicker.hidden = true;
    restoreSel();
    insertTable(Math.max(1, Math.min(63, rows)), Math.max(1, Math.min(63, cols)));
  };
  for (let r = 0; r < GRID_ROWS; r++) {
    for (let c = 0; c < GRID_COLS; c++) {
      const sq = document.createElement("div");
      sq.className = "docxedit-table-sq";
      sq.addEventListener("mouseenter", () => { if (!touchPick) highlight(r, c); });
      sq.addEventListener("pointerdown", (e) => { touchPick = e.pointerType === "touch" || e.pointerType === "pen"; if (touchPick) { e.preventDefault(); highlight(r, c); } });
      sq.addEventListener("mousedown", (e) => {
        e.preventDefault();
        if (!touchPick) pickAndInsert(r + 1, c + 1);
      });
      tableGrid.appendChild(sq);
      squares.push(sq);
    }
  }
  tableGrid.addEventListener("keydown", (e) => {
    const mv: Record<string, [number, number]> = { ArrowRight: [0, 1], ArrowLeft: [0, -1], ArrowDown: [1, 0], ArrowUp: [-1, 0] };
    if (mv[e.key]) {
      e.preventDefault();
      highlight(Math.max(0, Math.min(GRID_ROWS - 1, Math.max(0, pickR) + mv[e.key]![0])), Math.max(0, Math.min(GRID_COLS - 1, Math.max(0, pickC) + mv[e.key]![1])));
    } else if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      if (pickR >= 0) pickAndInsert(pickR + 1, pickC + 1);
    }
  });
  tablePicker.addEventListener("keydown", (e) => {
    if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); tablePicker.hidden = true; restoreSel(); getActiveEl().focus(); }
  });
  // Any size: rows and columns fields, then Insert.
  const sizeRow = document.createElement("div");
  sizeRow.className = "docxedit-table-size";
  const numIn = (key: string): [HTMLLabelElement, HTMLInputElement] => {
    const lab = document.createElement("label");
    lab.className = "docxedit-dialog-num";
    const i = document.createElement("input");
    i.type = "number";
    i.min = "1";
    i.max = "63";
    i.value = "2";
    lab.append(document.createTextNode(t(key)), i);
    return [lab, i];
  };
  const [colsLab, colsIn] = numIn("tableColumns");
  const [rowsLab, rowsIn] = numIn("tableRows");
  const tableInsertBtn = document.createElement("button");
  tableInsertBtn.type = "button";
  tableInsertBtn.className = "docxedit-menu-item docxedit-dialog-primary";
  tableInsertBtn.textContent = t("insert");
  tableInsertBtn.addEventListener("mousedown", (e) => e.preventDefault());
  tableInsertBtn.addEventListener("click", (e) => { e.stopPropagation(); pickAndInsert(parseInt(rowsIn.value, 10) || 1, parseInt(colsIn.value, 10) || 1); });
  for (const i of [rowsIn, colsIn]) i.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); tableInsertBtn.click(); } });
  sizeRow.append(colsLab, rowsLab, tableInsertBtn);
  tablePicker.append(tableGrid, tableLabel, sizeRow);
  const tableBtn = iconBtn(tableIcon, t("insertTable"), () => {});
  tableBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    const r = tableBtn.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    tablePicker.style.left = `${r.left - wr.left}px`;
    tablePicker.style.top = `${r.bottom - wr.top + 2}px`;
    tablePicker.hidden = !tablePicker.hidden;
    if (!tablePicker.hidden) { captureSel(); highlight(-1, -1); if (e.detail === 0) tableGrid.focus(); }
  });

  // --- Insert field: page number / count / table of contents (docx fields) ---------------
  const insertAtCaret = (node: Node): void => {
    getActiveEl().focus();
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const range = sel.getRangeAt(0);
    range.deleteContents();
    range.insertNode(node);
    range.setStartAfter(node);
    range.collapse(true);
    sel.removeAllRanges();
    sel.addRange(range);
    getActiveEl().dispatchEvent(new Event("input", { bubbles: true })); // sync header/footer clone + reflow
  };
  const fieldSpan = (instr: string, text: string): HTMLElement => {
    const s = document.createElement("span");
    s.className = "docx-field";
    s.contentEditable = "false";
    s.setAttribute("data-field", instr);
    s.textContent = text;
    return s;
  };
  const insertField = (instr: string) => insertAtCaret(fieldSpan(instr, "1"));
  // Information fields: a fixed snapshot value at insert time (date / time / author / file name).
  // They round-trip as real fields (docx w:fldSimple, odt text:date/time/author-name/file-name).
  const fieldNow = (): Date => (options.now ? new Date(options.now) : new Date());
  const insertInfoField = (key: string, text: string) => insertAtCaret(fieldSpan(key, text));
  const insertPageXofY = () => {
    const frag = document.createDocumentFragment();
    frag.append(fieldSpan("PAGE", "1"), document.createTextNode(" / "), fieldSpan("NUMPAGES", "1"));
    insertAtCaret(frag);
  };
  const insertTOC = () => {
    const toc = document.createElement("div");
    toc.className = "docx-field-toc";
    toc.contentEditable = "false";
    toc.setAttribute("data-field", "TOC");
    toc.innerHTML = `<div class="docx-field-toc-empty">${t("tocEmpty")}</div>`;
    const trailing = document.createElement("p");
    trailing.innerHTML = "<br>";
    // The TOC belongs in the body: insert after the caret's top-level block, else at the top.
    const sel = window.getSelection();
    let anchor: HTMLElement | null = null;
    if (sel && sel.rangeCount && doc.contains(sel.getRangeAt(0).startContainer)) {
      let el: Element | null = ((n) => (n.nodeType === 3 ? n.parentElement : (n as Element)))(sel.getRangeAt(0).startContainer);
      while (el && el.parentElement !== doc) el = el.parentElement;
      anchor = el as HTMLElement | null;
    }
    if (anchor && anchor.parentElement === doc) {
      doc.insertBefore(toc, anchor.nextSibling);
      doc.insertBefore(trailing, toc.nextSibling);
    } else {
      doc.insertBefore(trailing, doc.firstChild);
      doc.insertBefore(toc, doc.firstChild);
    }
    doc.dispatchEvent(new Event("input", { bubbles: true }));
  };
  const fieldsMenu = document.createElement("div");
  fieldsMenu.className = "docxedit-menu";
  fieldsMenu.hidden = true;
  for (const it of [
    { label: t("fieldPageNumber"), fn: () => insertField("PAGE") },
    { label: t("fieldPageCount"), fn: () => insertField("NUMPAGES") },
    { label: t("fieldPageXofY"), fn: insertPageXofY },
    { label: t("fieldDate"), fn: () => insertInfoField("DATE", fieldNow().toLocaleDateString(fieldLang(parts.lang))) },
    { label: t("fieldTime"), fn: () => insertInfoField("TIME", fieldNow().toLocaleTimeString(fieldLang(parts.lang))) },
    { label: t("fieldAuthor"), fn: () => insertInfoField("AUTHOR", options.author || t("fieldAuthor")) },
    { label: t("fieldFileName"), fn: () => insertInfoField("FILENAME", options.fileName || t("fieldFileName")) },
    { label: t("fieldToc"), fn: insertTOC },
  ]) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-menu-item";
    b.textContent = it.label;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", (e) => {
      e.stopPropagation();
      it.fn();
      fieldsMenu.hidden = true;
    });
    fieldsMenu.appendChild(b);
  }
  const fieldsBtn = iconBtn(fieldIcon, t("insertField"), () => {});
  fieldsBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    const r = fieldsBtn.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    fieldsMenu.style.left = `${r.left - wr.left}px`;
    fieldsMenu.style.top = `${r.bottom - wr.top + 2}px`;
    fieldsMenu.hidden = !fieldsMenu.hidden;
  });

  // --- Shapes: insert a text box or a basic shape at the caret ----------------------------------
  const shapeIcon = '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true"><rect x="1.5" y="1.5" width="8" height="6" rx="1"/><circle cx="10.5" cy="10.5" r="4"/></svg>';
  const shapesMenu = document.createElement("div");
  shapesMenu.className = "docxedit-menu";
  shapesMenu.hidden = true;
  const pick = (e: Event, kind: string) => {
    e.stopPropagation();
    shapesMenu.hidden = true;
    for (const m of Array.from(wrap.querySelectorAll<HTMLElement>(".docxedit-tb-groupmenu"))) m.hidden = true;
    restoreSel();
    insertShape?.(kind);
  };
  // The text box has its own Insert entry, so the shape panel leaves it out.
  const basics = shapeGallery ? [] : ([["rect", t("shapeRect")], ["roundRect", t("shapeRoundRect")], ["ellipse", t("shapeEllipse")]] as const);
  for (const [kind, label] of basics) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-menu-item";
    b.textContent = label;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", (e) => pick(e, kind));
    shapesMenu.appendChild(b);
  }
  // The ready-made shapes, as a grid of pictures per group, built on first open.
  let galleryBuilt = false;
  const buildGallery = () => {
    if (galleryBuilt || !shapeGallery) return;
    galleryBuilt = true;
    shapesMenu.classList.add("docxedit-shape-gallery");
    for (const g of shapeGallery()) {
      const h = document.createElement("div");
      h.className = "docxedit-shape-gallery-head";
      h.textContent = g.group;
      const grid = document.createElement("div");
      grid.className = "docxedit-shape-gallery-grid";
      grid.setAttribute("role", "group");
      grid.setAttribute("aria-label", g.group);
      for (const it of g.items) {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "docxedit-shape-gallery-item";
        b.title = it.label;
        b.setAttribute("aria-label", it.label);
        b.innerHTML = it.icon;
        b.addEventListener("mousedown", (e) => e.preventDefault());
        b.addEventListener("click", (e) => pick(e, it.id));
        grid.appendChild(b);
      }
      shapesMenu.append(h, grid);
    }
  };
  const shapesBtn = insertShape ? iconBtn(shapeIcon, t("insertShape"), () => {}) : null;
  const chartIcon = '<svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><rect x="2" y="8" width="3" height="6" rx=".5"/><rect x="6.5" y="4" width="3" height="10" rx=".5"/><rect x="11" y="6" width="3" height="8" rx=".5"/></svg>';
  const chartBtn = insertChart ? iconBtn(chartIcon, t("insertChart"), () => { restoreSel(); insertChart(); }) : null;
  chartBtn?.addEventListener("mousedown", captureSel);
  shapesBtn?.addEventListener("click", (e) => {
    e.stopPropagation();
    captureSel();
    const r = shapesBtn.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    shapesMenu.style.left = `${r.left - wr.left}px`;
    shapesMenu.style.top = `${r.bottom - wr.top + 2}px`;
    buildGallery();
    shapesMenu.hidden = !shapesMenu.hidden;
    // Keep the menu inside the view (the button may sit in an overflow menu, or near an edge).
    if (!shapesMenu.hidden) {
      const m = shapesMenu.getBoundingClientRect();
      if (m.right > window.innerWidth - 4) shapesMenu.style.left = `${Math.max(4, window.innerWidth - 4 - m.width - wr.left)}px`;
      if (m.top < wr.top + 4 || m.bottom > window.innerHeight - 4) shapesMenu.style.top = `${Math.max(4, Math.min(r.bottom - wr.top + 2, window.innerHeight - 4 - m.height - wr.top))}px`;
      if (m.left < 4) shapesMenu.style.left = `${4 - wr.left}px`;
    }
  });

  // --- Ordered-list numbering: restart / continue / start-at on the list at the caret -------
  const currentOl = (): HTMLOListElement | null => {
    // The caret, or where it was when the list menu opened (its number field takes focus).
    for (const n of [window.getSelection()?.anchorNode, listRange?.startContainer]) {
      const el = n ? (n.nodeType === 3 ? n.parentElement : (n as Element)) : null;
      const ol = el?.closest?.("ol") as HTMLOListElement | null;
      if (ol && regions.some((r) => r.contains(ol))) return ol;
    }
    return null;
  };
  const setListStart = (ol: HTMLOListElement, start: number): void => {
    if (start > 1) ol.setAttribute("start", String(start));
    else ol.removeAttribute("start"); // restart at 1 = no start attribute
    // Numbering changed: drop preserved original numbering ids so the writer mints
    // a fresh definition honouring the new start instead of reusing the file's.
    for (const li of Array.from(ol.children)) if (li.tagName === "LI") li.removeAttribute("data-docx-numid");
    mark();
    syncToolbarState();
  };
  const restartList = () => { const ol = currentOl(); if (ol) setListStart(ol, 1); };
  const continueList = () => {
    const ol = currentOl();
    if (!ol) return;
    let prev = ol.previousElementSibling; // the previous ordered list in the body
    while (prev && prev.tagName !== "OL") prev = prev.previousElementSibling;
    if (!prev) return;
    const prevStart = parseInt(prev.getAttribute("start") || "1", 10) || 1;
    const prevCount = Array.from(prev.children).filter((c) => c.tagName === "LI").length;
    setListStart(ol, prevStart + prevCount);
  };
  // The list menu: bullet, number and multilevel styles, then restart / continue / start at.
  const currentList = (): HTMLElement | null => {
    const n = window.getSelection()?.anchorNode as Node | null;
    const el = n ? (n.nodeType === 3 ? n.parentElement : (n as Element)) : null;
    const list = el?.closest?.("ul, ol") as HTMLElement | null;
    return list && regions.some((r) => r.contains(list)) ? list : null;
  };
  let listRange: Range | null = null; // the caret when the menu opened: focus moves into the menu
  const pickStyle = (preset: ListPreset) => {
    getActiveEl().focus();
    if (listRange) { const s = window.getSelection(); s?.removeAllRanges(); s?.addRange(listRange); }
    let list = currentList();
    if (!list) {
      // Not in a list yet: make one of the right kind first.
      document.execCommand(preset.levels[0]!.fmt === "bullet" ? "insertUnorderedList" : "insertOrderedList");
      list = currentList();
    }
    if (!list) return;
    const sel = window.getSelection();
    const r = sel && sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
    applyListPreset(list, preset);
    if (r && sel) { sel.removeAllRanges(); sel.addRange(r); }
    labelStyledLists(getActiveEl());
    mark();
    syncToolbarState();
  };
  const listMenu = document.createElement("div");
  listMenu.className = "docxedit-menu docxedit-list-menu";
  listMenu.setAttribute("role", "dialog");
  listMenu.setAttribute("aria-label", t("listMenu"));
  listMenu.hidden = true;
  const closeListMenu = (focusBtn = false) => {
    listMenu.hidden = true;
    listNumBtn.setAttribute("aria-expanded", "false");
    if (focusBtn) listNumBtn.focus();
  };
  const menuItem = (label: string, fn: () => void, cls = "docxedit-menu-item", aria?: string): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = cls;
    b.textContent = label;
    if (aria) { b.setAttribute("aria-label", aria); b.title = aria; }
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", (e) => {
      e.stopPropagation();
      fn();
      closeListMenu();
    });
    return b;
  };
  for (const [kind, key] of [["bullet", "listBullets"], ["number", "listNumbers"], ["multi", "listMultilevel"]] as const) {
    const head = document.createElement("div");
    head.className = "docxedit-list-head";
    head.textContent = t(key);
    const grid = document.createElement("div");
    grid.className = `docxedit-list-grid is-${kind}`;
    grid.setAttribute("role", "group");
    grid.setAttribute("aria-label", t(key));
    for (const p of LIST_PRESETS.filter((x) => x.kind === kind)) grid.appendChild(menuItem(p.label, () => pickStyle(p), "docxedit-list-swatch", `${t(key)}: ${p.label}`));
    listMenu.append(head, grid);
  }
  const numHead = document.createElement("div");
  numHead.className = "docxedit-list-head";
  numHead.textContent = t("listNumbering");
  listMenu.append(numHead, menuItem(t("listRestart"), restartList), menuItem(t("listContinue"), continueList));
  // Start at: a number field instead of a prompt box.
  const startRow = document.createElement("label");
  startRow.className = "docxedit-list-start";
  const startLabel = document.createElement("span");
  startLabel.textContent = t("listStartAtLabel");
  const startIn = document.createElement("input");
  startIn.type = "number";
  startIn.min = "1";
  startIn.step = "1";
  startIn.setAttribute("aria-label", t("listStartAtLabel"));
  const applyStart = () => {
    const ol = currentOl();
    const n = parseInt(startIn.value, 10);
    if (ol) setListStart(ol, Number.isFinite(n) && n > 0 ? n : 1);
  };
  startIn.addEventListener("change", applyStart);
  startIn.addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); applyStart(); closeListMenu(true); }
  });
  startRow.append(startLabel, startIn);
  listMenu.appendChild(startRow);
  // Define a new bullet (any symbol) or number format (its label, %1 = the number).
  const defHead = document.createElement("div");
  defHead.className = "docxedit-list-head";
  defHead.textContent = t("listDefine");
  const defRow = document.createElement("div");
  defRow.className = "docxedit-list-start";
  const defFmt = document.createElement("select");
  defFmt.setAttribute("aria-label", t("listDefineFormat"));
  for (const [v, label] of [["bullet", t("listBullets")], ["decimal", "1, 2, 3"], ["lowerLetter", "a, b, c"], ["upperLetter", "A, B, C"], ["lowerRoman", "i, ii, iii"], ["upperRoman", "I, II, III"]]) defFmt.add(new Option(label, v));
  const defText = document.createElement("input");
  defText.type = "text";
  defText.size = 5;
  defText.value = "★";
  defText.setAttribute("aria-label", t("listDefineText"));
  defFmt.addEventListener("change", () => { defText.value = defFmt.value === "bullet" ? "★" : "%1)"; });
  const applyDef = () => { pickStyle(customPreset(defFmt.value as LvlFmt, defText.value)); closeListMenu(true); };
  defText.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); applyDef(); } });
  const defOk = menuItem(t("apply"), applyDef);
  defRow.append(defFmt, defText, defOk);
  listMenu.append(defHead, defRow);
  listMenu.addEventListener("keydown", (e) => {
    if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); closeListMenu(true); }
  });
  const listNumBtn = iconBtn(numberIcon + caret, t("listMenu"), () => {});
  listNumBtn.setAttribute("aria-haspopup", "dialog");
  listNumBtn.setAttribute("aria-expanded", "false");
  listNumBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    if (!listMenu.hidden) return closeListMenu();
    const r = listNumBtn.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    const sel = window.getSelection();
    listRange = sel && sel.rangeCount && currentList() ? sel.getRangeAt(0).cloneRange() : null;
    const ol = currentOl();
    startIn.value = ol?.getAttribute("start") || "1";
    startIn.disabled = !ol;
    listMenu.hidden = false;
    listNumBtn.setAttribute("aria-expanded", "true");
    listMenu.style.left = `${Math.max(4, Math.min(r.left - wr.left, wr.width - listMenu.offsetWidth - 4))}px`;
    listMenu.style.top = `${r.bottom - wr.top + 2}px`;
    if (e.detail === 0) listMenu.querySelector<HTMLElement>("button")?.focus(); // keyboard: into the menu
  });

  // Reflect the caret's formatting in the controls: the font / size pickers track the text
  // under the caret, bold/italic/underline/alignment show their pressed state, and the named
  // style dropdowns are refreshed by the styles module. rAF-coalesced on selection change.
  const queryState = (cmd: string): boolean => {
    try { return document.queryCommandState(cmd); } catch { return false; }
  };
  const syncToolbarState = () => {
    const sel = window.getSelection();
    const node = sel && sel.rangeCount ? sel.anchorNode : null;
    const el = node ? (node.nodeType === 3 ? node.parentElement : (node as HTMLElement)) : null;
    if (!el || !inEditingHost(el)) return; // only while editing a host
    const cs = getComputedStyle(el);
    if (caps.fontControls) {
      const fam = firstFontFamily(cs.fontFamily);
      fontPicker.set(fam && fontPicker.has(fam) ? fam : "");
      const hp = fontSizeToHalfPt(waitingSize() ?? cs.fontSize);
      if (document.activeElement !== sizeSel) sizeSel.value = hp ? String(hp / 2) : "";
    }
    styles?.syncStyleState(el); // paragraph + character style dropdowns
    const lh = (el.closest(BLOCK_SEL) as HTMLElement | null)?.style.lineHeight ?? "";
    for (const b of lsButtons) b.classList.toggle("is-on", b.dataset.v === lh);
    const setOn = (b: HTMLElement | null, on: boolean) => b?.classList.toggle("is-on", on);
    setOn(boldBtn, queryState("bold"));
    setOn(italicBtn, queryState("italic"));
    setOn(underlineBtn, queryState("underline") && !insUnderlineOnly(el));
    setOn(strikeBtn, queryState("strikeThrough"));
    setOn(supBtn, queryState("superscript"));
    setOn(subBtn, queryState("subscript"));
    setOn(smallCapsBtn, cs.fontVariant.includes("small-caps"));
    setOn(allCapsBtn, cs.textTransform === "uppercase");
    setOn(alignLeftBtn, queryState("justifyLeft"));
    setOn(alignCenterBtn, queryState("justifyCenter"));
    setOn(alignRightBtn, queryState("justifyRight"));
    setOn(alignJustifyBtn, queryState("justifyFull"));
  };
  // A tracked insertion is drawn underlined: that alone is not underline formatting.
  const insUnderlineOnly = (el: HTMLElement): boolean => {
    if (!el.closest(".docx-ins")) return false;
    for (let a: HTMLElement | null = el; a && inEditingHost(a); a = a.parentElement) {
      if (a.classList.contains("docx-ins")) continue;
      if (a.tagName === "U" || a.hasAttribute("data-rdoc-u") || /underline/.test(a.style.textDecoration || a.style.textDecorationLine || "")) return false;
    }
    return true;
  };
  // Coalesce bursts of selectionchange (e.g. during a drag-select) with a short timer.
  // setTimeout (not rAF) so it still fires when the tab is in the background.
  let syncTimer = 0;
  const scheduleSync = () => {
    window.clearTimeout(syncTimer);
    syncTimer = window.setTimeout(syncToolbarState, 16);
  };
  document.addEventListener("selectionchange", scheduleSync);

  // Named paragraph / character styles: the two bottom-bar dropdowns + the authoring dialog.
  styles = setupStyles({
    wrap, regions, parts, styleBar, newStyles, newStyleCss, fonts: fontPicker.fonts,
    getActiveEl, mark, exec, selectedBlocks, queryState, captureSel, restoreSel,
    resync: syncToolbarState, sc,
  });

  // Insert-note popup: one "Insert note" button opens it; the user types the note text and picks
  // footnote (default) or endnote. The body caret is captured when the button is clicked and
  // restored before inserting, so the note lands where the caret was.
  const noteOverlay = document.createElement("div");
  noteOverlay.className = "docxedit-dialog-overlay";
  noteOverlay.hidden = true;
  const notePanel = document.createElement("div");
  notePanel.className = "docxedit-dialog docxedit-noteinsert";
  const noteTitle = document.createElement("div");
  noteTitle.className = "docxedit-dialog-title";
  noteTitle.textContent = t("insertNote");
  const noteText = document.createElement("textarea");
  noteText.className = "docxedit-dialog-textarea";
  noteText.rows = 3;
  const kindRow = document.createElement("div");
  kindRow.className = "docxedit-dialog-row docxedit-noteinsert-kind";
  const mkRadio = (value: "footnote" | "endnote", label: string, checked: boolean) => {
    const lab = document.createElement("label");
    lab.className = "docxedit-noteinsert-opt";
    const input = document.createElement("input");
    input.type = "radio"; input.name = "rdoc-note-kind"; input.value = value; input.checked = checked;
    lab.append(input, document.createTextNode(` ${label}`));
    return { lab, input };
  };
  const fnOpt = mkRadio("footnote", t("footnote"), true);
  const enOpt = mkRadio("endnote", t("endnote"), false);
  kindRow.append(fnOpt.lab, enOpt.lab);
  const noteActions = document.createElement("div");
  noteActions.className = "docxedit-dialog-row docxedit-dialog-actions";
  const noteCancel = document.createElement("button");
  noteCancel.type = "button"; noteCancel.className = "docxedit-menu-item"; noteCancel.textContent = t("cancel");
  const noteInsertBtn = document.createElement("button");
  noteInsertBtn.type = "button"; noteInsertBtn.className = "docxedit-menu-item docxedit-dialog-primary"; noteInsertBtn.textContent = t("insert");
  noteActions.append(noteCancel, noteInsertBtn);
  notePanel.append(noteTitle, noteText, kindRow, noteActions);
  noteOverlay.appendChild(notePanel);
  wrap.appendChild(noteOverlay);
  makeDialogAccessible(noteOverlay);
  const closeNote = () => { noteOverlay.hidden = true; };
  const openNoteDialog = (kind: "footnote" | "endnote" = "footnote") => {
    captureSel();
    noteText.value = "";
    (kind === "endnote" ? enOpt : fnOpt).input.checked = true;
    noteOverlay.hidden = false;
    setTimeout(() => noteText.focus(), 0);
  };
  noteOverlay.addEventListener("mousedown", (e) => { if (e.target === noteOverlay) closeNote(); });
  noteOverlay.addEventListener("keydown", (e) => { if (e.key === "Escape") { e.preventDefault(); closeNote(); } });
  noteCancel.addEventListener("click", closeNote);
  noteInsertBtn.addEventListener("click", () => {
    const kind = enOpt.input.checked ? "endnote" : "footnote";
    const text = noteText.value;
    closeNote();
    restoreSel();
    insertNote(kind, text);
  });

  // --- Bookmarks, cross-references, captions and links (own module: shared target helpers) --------
  const { insertBookmark, openCaptionDialog, openXrefDialog, openLinkDialog: openLink, teardown: teardownRefs } = setupReferences({
    doc, wrap, mark, exec, captureSel, restoreSel, getActiveEl,
  });
  openLinkDialog = openLink;
  const equation = caps.equations ? setupEquation({ doc, wrap, mark, captureSel, restoreSel, inHost: inEditingHost, display: !!caps.equationDisplay }) : null;
  // Special characters insert as plain text, so the picker works on both formats without gating.
  const symbols = setupSymbols({ doc, wrap, mark, getActiveEl, captureSel, restoreSel });

  // --- Insert menu: labelled entries in sections, at every width ------------------------------
  // A horizontal line: a paragraph with a bottom border after the caret's block (all formats),
  // then an empty paragraph for the caret.
  const insertHr = () => {
    const host = getActiveEl();
    host.focus();
    const sel = window.getSelection();
    let block: Element | null = sel && sel.rangeCount ? ((n) => (n.nodeType === 3 ? n.parentElement : (n as Element)))(sel.getRangeAt(0).startContainer) : null;
    while (block && block.parentElement !== host) block = block.parentElement;
    const hr = document.createElement("p");
    hr.style.borderBottom = "1px solid #000000";
    hr.setAttribute("data-rdoc-hr", "1");
    hr.innerHTML = "<br>";
    const next = document.createElement("p");
    next.innerHTML = "<br>";
    if (block) block.after(hr, next); else host.append(hr, next);
    const r = document.createRange();
    r.setStart(next, 0);
    r.collapse(true);
    sel?.removeAllRanges();
    sel?.addRange(r);
    host.dispatchEvent(new Event("input", { bubbles: true }));
  };
  function buildInsertMenu() {
    const I = INSERT_ICONS;
    const btn = iconBtn(insertGroupSvg + caret, t("insertMenu"), () => {});
    btn.classList.add("docxedit-tb-insert");
    btn.setAttribute("aria-haspopup", "dialog");
    btn.setAttribute("aria-expanded", "false");
    const menu = document.createElement("div");
    menu.className = "docxedit-menu docxedit-insert-menu";
    menu.setAttribute("role", "dialog");
    menu.setAttribute("aria-label", t("insertMenu"));
    menu.hidden = true;
    const close = (focusBtn = false) => {
      menu.hidden = true;
      btn.setAttribute("aria-expanded", "false");
      if (focusBtn) btn.focus();
    };
    // A panel opened from an entry (table grid, shape gallery) drops below the Insert button.
    const openBelow = (el: HTMLElement) => {
      const r = btn.getBoundingClientRect(), wr = wrap.getBoundingClientRect();
      el.hidden = false;
      el.style.right = "auto";
      el.style.top = `${r.bottom - wr.top + 2}px`;
      fitX(el, wrap, r.left - wr.left);
    };
    type Entry = [icon: string, label: string, fn: () => void] | null | false | undefined;
    const sections: [string, Entry[]][] = [
      [t("insText"), [
        [linkIcon, t("insLink"), insertLink],
        caps.comments && [cmtIcon, t("insComment"), addComment],
        [footnoteIcon, t("insFootnote"), () => openNoteDialog("footnote")],
        [I.endnote, t("insEndnote"), () => openNoteDialog("endnote")],
        [symbolIcon, t("insSymbol"), () => symbols.openDialog()],
        [tabIcon, t("insTab"), () => shortcuts.insertTab()], // phone keyboards have no Tab key
        [bookmarkIcon, t("insBookmark"), insertBookmark],
        caps.verticalText && [furiganaIcon, t("insFurigana"), insertFurigana],
      ]],
      [t("insMedia"), [
        caps.images && [imgIcon, t("insPicture"), insertImage],
        caps.tables && [tableIcon, t("insTable"), () => { openBelow(tablePicker); highlight(-1, -1); tableGrid.focus({ preventScroll: true }); }],
        insertChart && [I.chart, t("insChart"), () => { restoreSel(); insertChart(); }],
        equation && [equationIcon, t("insEquation"), () => equation.openDialog()],
        insertShape && shapeTextBox && [I.textbox, t("insTextBox"), () => insertShape("textbox")],
        insertShape && [I.shape, t("insShape"), () => { buildGallery(); openBelow(shapesMenu); }],
        [I.hr, t("insHr"), insertHr],
      ]],
      [t("insStructure"), [
        caps.pageBreak && [pbIcon, t("insPageBreak"), insertPageBreak],
        insertSectionBreak && [I.section, t("insSectionBreak"), insertBreakDialog ?? insertSectionBreak],
        editBand && [I.header, t("insHeader"), () => editBand("header")],
        editBand && [I.footer, t("insFooter"), () => editBand("footer")],
        caps.fields && [I.toc, t("fieldToc"), insertTOC],
        [captionIcon, t("insCaption"), openCaptionDialog],
        [xrefIcon, t("insXref"), openXrefDialog],
      ]],
      [t("insForms"), insertFormField ? [
        caps.formFields?.includes("checkbox") && [I.ffCheck, t("insFfCheckbox"), () => insertFormField("checkbox")],
        caps.formFields?.includes("dropdown") && [I.ffDropdown, t("insFfDropdown"), () => insertFormField("dropdown")],
        caps.formFields?.includes("combo") && [I.ffCombo, t("insFfCombo"), () => insertFormField("combo")],
        caps.formFields?.includes("text") && [I.ffText, t("insFfText"), () => insertFormField("text")],
        caps.formFields?.includes("date") && [I.ffDate, t("insFfDate"), () => insertFormField("date")],
      ] : []],
      [t("insFields"), caps.fields ? [
        [fieldIcon, t("fieldPageNumber"), () => insertField("PAGE")],
        [fieldIcon, t("fieldPageCount"), () => insertField("NUMPAGES")],
        [fieldIcon, t("fieldPageXofY"), insertPageXofY],
        [fieldIcon, t("fieldDate"), () => insertInfoField("DATE", fieldNow().toLocaleDateString(fieldLang(parts.lang)))],
        [fieldIcon, t("fieldTime"), () => insertInfoField("TIME", fieldNow().toLocaleTimeString(fieldLang(parts.lang)))],
        [fieldIcon, t("fieldAuthor"), () => insertInfoField("AUTHOR", options.author || t("fieldAuthor"))],
        [fieldIcon, t("fieldFileName"), () => insertInfoField("FILENAME", options.fileName || t("fieldFileName"))],
        updateAllFields && [fieldIcon, t("fieldUpdateAll"), updateAllFields],
      ] : []],
    ];
    for (const [title, entries] of sections) {
      const list = entries.filter((e): e is [string, string, () => void] => !!e);
      if (!list.length) continue;
      const head = document.createElement("div");
      head.className = "docxedit-list-head";
      head.textContent = title;
      const group = document.createElement("div");
      group.className = "docxedit-insert-group";
      group.setAttribute("role", "group");
      group.setAttribute("aria-label", title);
      for (const [icon, label, fn] of list) {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "docxedit-menu-item docxedit-insert-item";
        b.innerHTML = `<span class="docxedit-insert-icon" aria-hidden="true">${icon}</span><span class="docxedit-insert-label"></span>`;
        b.lastElementChild!.textContent = label;
        b.setAttribute("aria-label", label);
        b.addEventListener("mousedown", (e) => e.preventDefault());
        b.addEventListener("click", (e) => {
          e.stopPropagation(); // the document click would close a panel this opens
          close();
          restoreSel();
          fn();
          // Done with the "..." panel too, unless the entry opened a panel below the button.
          const ov = btn.closest<HTMLElement>(".docxedit-tb-overflow");
          if (ov && tablePicker.hidden && shapesMenu.hidden) ov.hidden = true;
        });
        group.appendChild(b);
      }
      menu.append(head, group);
    }
    btn.addEventListener("mousedown", captureSel);
    btn.addEventListener("click", (e) => {
      e.stopPropagation();
      if (!menu.hidden) return close();
      tablePicker.hidden = true;
      shapesMenu.hidden = true;
      menu.hidden = false;
      btn.setAttribute("aria-expanded", "true");
      const r = btn.getBoundingClientRect(), wr = wrap.getBoundingClientRect();
      menu.style.top = `${r.bottom - wr.top + 2}px`;
      fitX(menu, wrap, r.left - wr.left);
      if (e.detail === 0) menu.querySelector<HTMLElement>("button")?.focus(); // keyboard: into the menu
    });
    menu.addEventListener("keydown", (e) => {
      const items = Array.from(menu.querySelectorAll<HTMLButtonElement>("button"));
      const i = items.indexOf(document.activeElement as HTMLButtonElement);
      if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); close(true); }
      else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        items[(i + (e.key === "ArrowDown" ? 1 : items.length - 1)) % items.length]?.focus();
      }
    });
    return { btn, menu, close };
  }

  // Two clusters collapse into a single dropdown button when the toolbar runs out of room:
  // the character-formatting controls ("style"), and the insert controls.
  const styleSrc: (HTMLElement | null)[] = [boldBtn, italicBtn, underlineBtn, strikeBtn, supBtn, subBtn, smallCapsBtn, allCapsBtn, textBtn, painterBtn, clearBtn, caps.textColor ? fontSplit.el : null, caps.textColor ? hiliteSplit.el : null, caps.fontControls ? fontSel : null, caps.fontControls ? sizeBox : null];
  const styleControls = styleSrc.filter((n): n is HTMLElement => n != null);
  // A collapsible cluster: a slot that holds the controls inline or a group button + a popover.
  const makeGroup = (controls: HTMLElement[], svg: string, title: string) => {
    const slot = document.createElement("span");
    slot.className = "docxedit-tb-slot";
    const btn = iconBtn(svg + caret, title, () => {});
    btn.classList.add("docxedit-tb-group");
    const menu = document.createElement("div");
    menu.className = "docxedit-toolbar docxedit-tb-overflow docxedit-tb-groupmenu";
    menu.hidden = true;
    let collapsed = false;
    btn.addEventListener("mousedown", (e) => e.preventDefault());
    btn.addEventListener("click", (e) => {
      e.stopPropagation();
      const r = btn.getBoundingClientRect();
      const wr = wrap.getBoundingClientRect();
      menu.style.top = `${r.bottom - wr.top + 2}px`;
      menu.style.left = `${r.left - wr.left}px`;
      menu.style.right = "auto";
      menu.hidden = !menu.hidden;
    });
    slot.replaceChildren(...controls); // start expanded
    const expand = () => {
      if (!collapsed) return;
      slot.replaceChildren(...controls);
      menu.hidden = true;
      collapsed = false;
    };
    const collapse = () => {
      if (collapsed || !controls.length) return;
      menu.replaceChildren(...controls);
      slot.replaceChildren(btn);
      collapsed = true;
    };
    return { slot, btn, menu, expand, collapse, has: controls.length > 0 };
  };
  const styleGroup = makeGroup(styleControls, styleGroupSvg, t("formatting"));
  const insert = buildInsertMenu();

  const items: (Node | null)[] = [
    iconBtn(undoIcon, withSc(t("undo"), "Z"), undo),
    iconBtn(redoIcon, withSc(t("redo"), "Y"), redo),
    clipBtn,
    sep(),
    styleGroup.has ? styleGroup.slot : null,
    styleGroup.has ? sep() : null,
    iconBtn(bulletIcon, withSc(t("bulleted"), "L", { shift: true }), () => exec("insertUnorderedList")),
    iconBtn(numberIcon, withSc(t("numbered"), "7", { shift: true }), () => exec("insertOrderedList")),
    listNumBtn,
    caps.alignment ? sep() : null,
    alignLeftBtn,
    alignCenterBtn,
    alignRightBtn,
    alignJustifyBtn,
    outdentBtn,
    indentBtn,
    lineSpacingBtn,
    borderBtn,
    shadeSplit?.el ?? null,
    sep(),
    insert.btn,
    caps.trackChanges ? sep() : null,
    caps.trackChanges ? suggestBtn : null,
    reviewBtn,
  ];
  // Overflow menu: anything that still does not fit after the groups collapse moves into a "…"
  // popover so nothing is lost on very narrow widths.
  const toolbarItems = items.filter((n): n is HTMLElement => n != null);
  const moreBtn = document.createElement("button");
  moreBtn.type = "button";
  moreBtn.className = "docxedit-tb-more";
  moreBtn.textContent = "⋯";
  moreBtn.title = t("moreTools");
  moreBtn.setAttribute("aria-label", t("moreTools"));
  const overflow = document.createElement("div");
  overflow.className = "docxedit-toolbar docxedit-tb-overflow";
  overflow.hidden = true;
  moreBtn.addEventListener("mousedown", (e) => e.preventDefault());
  moreBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    overflow.style.top = `${toolbar.offsetHeight}px`;
    overflow.hidden = !overflow.hidden;
  });
  const closeOverflow = (e: MouseEvent) => {
    if (!overflow.hidden && !overflow.contains(e.target as Node) && e.target !== moreBtn) overflow.hidden = true;
    if (!styleGroup.menu.hidden && !styleGroup.menu.contains(e.target as Node) && !styleGroup.btn.contains(e.target as Node)) styleGroup.menu.hidden = true;
    if (!insert.menu.hidden && !insert.menu.contains(e.target as Node) && !insert.btn.contains(e.target as Node)) insert.close();
    if (!tablePicker.hidden && !tablePicker.contains(e.target as Node) && !tableBtn.contains(e.target as Node)) tablePicker.hidden = true;
    if (!lineSpacingMenu.hidden && !lineSpacingMenu.contains(e.target as Node) && !lineSpacingBtn.contains(e.target as Node)) lineSpacingMenu.hidden = true;
    if (!fieldsMenu.hidden && !fieldsMenu.contains(e.target as Node) && !fieldsBtn.contains(e.target as Node)) fieldsMenu.hidden = true;
    if (!shapesMenu.hidden && !shapesMenu.contains(e.target as Node) && !shapesBtn?.contains(e.target as Node)) shapesMenu.hidden = true;
    if (!listMenu.hidden && !listMenu.contains(e.target as Node) && !listNumBtn.contains(e.target as Node)) closeListMenu();
    if (!borderMenu.hidden && !borderMenu.contains(e.target as Node) && !borderBtn.contains(e.target as Node)) borderMenu.hidden = true;
    if (!paraPop.el.hidden && !paraPop.el.contains(e.target as Node)) paraPop.close();
    if (!textPop.el.hidden && !textPop.el.contains(e.target as Node) && !textBtn.contains(e.target as Node)) textPop.close();
    if (!clipMenu.hidden && !clipMenu.contains(e.target as Node) && !clipBtn.contains(e.target as Node)) { clipMenu.hidden = true; clipBtn.setAttribute("aria-expanded", "false"); }
  };
  document.addEventListener("click", closeOverflow);
  toolbar.append(...toolbarItems, moreBtn);
  wrap.append(clipMenu, overflow, styleGroup.menu, insert.menu, tablePicker, lineSpacingMenu, fieldsMenu, shapesMenu, listMenu, borderMenu);
  // Any toolbar menu open: the contextual bars (table, picture, header/footer...) step aside (CSS).
  const tbMenus = [clipMenu, overflow, styleGroup.menu, insert.menu, tablePicker, lineSpacingMenu, fieldsMenu, shapesMenu, listMenu, borderMenu, paraPop.el, textPop.el, fontSplit.menu, hiliteSplit.menu, ...(shadeSplit ? [shadeSplit.menu] : [])];
  const syncMenuOpen = (): void => { wrap.classList.toggle("rdoc-tbmenu-open", tbMenus.some((m) => !m.hidden)); };
  const menuObserver = new MutationObserver(syncMenuOpen);
  for (const m of tbMenus) menuObserver.observe(m, { attributes: true, attributeFilter: ["hidden"] });

  const fits = () => toolbar.scrollWidth <= toolbar.clientWidth + 1;
  // The editor's own print button. A host usually has one of its own, and on a phone the second
  // one only takes room from formatting controls, so there it lives in "⋯".
  // matchMedia is missing outside a real browser (jsdom): no media query means never narrow.
  const narrow = typeof window.matchMedia === "function" ? window.matchMedia("(max-width: 600px)") : null;
  const printBtn = (): HTMLElement | null => wrap.querySelector<HTMLElement>(".docxedit-tb-print");
  const layoutToolbar = () => {
    overflow.hidden = true;
    const print = printBtn();
    if (print && print.parentElement !== toolbar) toolbar.prepend(print); // back to its place, leftmost
    for (const it of toolbarItems) toolbar.insertBefore(it, moreBtn); // pull everything back in
    moreBtn.style.display = "none";
    styleGroup.expand();
    if (narrow?.matches) {
      // A phone has its own print and clipboard: these two wait in "⋯".
      if (print) overflow.appendChild(print);
      overflow.appendChild(clipBtn);
      moreBtn.style.display = "";
    }
    if (fits()) return;
    styleGroup.collapse(); // then the formatting cluster
    if (fits()) return;
    moreBtn.style.display = ""; // final fallback: pocket trailing items
    for (let i = toolbarItems.length - 1; i >= 0; i--) {
      if (fits()) break;
      overflow.insertBefore(toolbarItems[i], overflow.firstChild);
    }
  };
  narrow?.addEventListener("change", layoutToolbar);
  layoutToolbar();
  requestAnimationFrame(layoutToolbar);
  setTimeout(layoutToolbar, 150);
  const toolbarObserver = new ResizeObserver(() => layoutToolbar());
  toolbarObserver.observe(toolbar);

  scheduleSync(); // reflect the initial caret position once mounted

  // The floating formatting bar and the keyboard shortcuts each live in a sibling module.
  const floatBar = setupFloatBar({ wrap, regions, inEditingHost, getActiveEl, beginFormatChange, exec, queryState, withSc, vertical, fontColor, hiliteColor });
  // On touch, the selection gets its own bar; "more" opens the formatting controls.
  // Deferred: the tap that asked for it still has to reach the document click handler, which would close it.
  const touchBar = setupTouchBar({ wrap, inEditingHost, getActiveEl, beginFormatChange, exec, queryState, insertLink, clearFormatting: clearAllFormatting, openMore: () => setTimeout(() => {
    if (overflow.contains(styleGroup.slot) || overflow.contains(boldBtn)) { overflow.style.top = `${toolbar.offsetHeight}px`; overflow.hidden = false; }
    if (styleGroup.slot.contains(styleGroup.btn)) { if (styleGroup.menu.hidden) styleGroup.btn.click(); styleGroup.menu.querySelector<HTMLElement>("button")?.focus(); }
    else boldBtn.focus();
  }, 0) });
  const shortcuts = setupShortcuts({ wrap, inEditingHost, caps, getActiveEl, exec, beginFormatChange, styleSel, selectedBlocks, mark, syncToolbarState, insertLink, insertFurigana, insertSectionBreak, listIndent: (li, dir) => {
    const sel = window.getSelection();
    const r = sel && sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
    if (dir === 1) indentLi(li); else outdentLi(li);
    if (r && sel) { sel.removeAllRanges(); sel.addRange(r); } // moving the item drops the caret
    labelStyledLists(getActiveEl());
  }, more: {
    clearChar: clearCharFormatting,
    lineHeight: setLineHeight,
    pageBreak: caps.pageBreak ? insertPageBreak : null,
    paragraphStyle: (v) => styles?.applyParagraphStyle(v),
    textOptions: () => textPop.open(textBtn),
    changeCase: () => changeCase("cycle"),
    repeat: () => lastAction?.(),
    toggleTrack: caps.trackChanges ? () => suggestBtn.click() : null,
    save: options.onSave,
  } });

  // Keyboard: the main toolbar is one Tab stop (arrows move along it, Home / End jump), Alt+F10
  // from the document reaches it when no contextual bar claims the key, Escape goes back.
  const rovingCands = (): HTMLElement[] =>
    Array.from(toolbar.querySelectorAll<HTMLElement>("button, select, input")).filter((el) => !(el as HTMLButtonElement).disabled && !el.closest("[hidden]") && el.style.display !== "none");
  // Computed style only when the keyboard moves: it is costly on every toolbar change.
  const rovingItems = (): HTMLElement[] => rovingCands().filter((el) => getComputedStyle(el).display !== "none");
  let rovingCur: HTMLElement | null = null;
  const applyRoving = (): void => {
    const items = rovingCands();
    if (!rovingCur || !items.includes(rovingCur)) rovingCur = items[0] ?? null;
    for (const el of Array.from(toolbar.querySelectorAll<HTMLElement>("button, select, input"))) el.tabIndex = el === rovingCur ? 0 : -1;
    // Controls pocketed in "⋯" or the Formatting group are ordinary Tab stops there.
    for (const m of [overflow, styleGroup.menu]) for (const el of Array.from(m.querySelectorAll<HTMLElement>("button, select, input"))) el.removeAttribute("tabindex");
  };
  toolbar.addEventListener("focusin", (e) => {
    const el = e.target as HTMLElement;
    if (toolbar.contains(el) && el !== rovingCur) { rovingCur = el; applyRoving(); }
  });
  let backToDoc: Range | null = null;
  toolbar.addEventListener("keydown", (e) => {
    const el = e.target as HTMLElement;
    const textual = el.tagName === "SELECT" || (el.tagName === "INPUT" && (el as HTMLInputElement).type !== "color");
    if (e.key === "Escape" && backToDoc) {
      e.preventDefault();
      getActiveEl().focus({ preventScroll: true });
      const sel = window.getSelection();
      sel?.removeAllRanges();
      sel?.addRange(backToDoc);
      backToDoc = null;
      return;
    }
    if (textual || !["ArrowRight", "ArrowLeft", "Home", "End"].includes(e.key)) return;
    const items = rovingItems();
    const i = items.indexOf(el);
    if (i < 0) return;
    e.preventDefault();
    const n = e.key === "Home" ? 0 : e.key === "End" ? items.length - 1 : (i + (e.key === "ArrowRight" ? 1 : items.length - 1)) % items.length;
    items[n]?.focus();
  });
  const onAltF10 = (e: KeyboardEvent): void => {
    if (e.key !== "F10" || !e.altKey || e.ctrlKey || e.metaKey || e.defaultPrevented) return;
    if (!wrap.contains(e.target as Node) || !inEditingHost(e.target as HTMLElement)) return;
    const act = document.activeElement as HTMLElement | null;
    if (act && act !== document.body && !inEditingHost(act)) return; // another bar already took focus
    e.preventDefault();
    const sel = window.getSelection();
    backToDoc = sel && sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
    const items = rovingItems();
    if (!rovingCur || !items.includes(rovingCur)) rovingCur = items[0] ?? null;
    applyRoving();
    rovingCur?.focus();
  };
  document.addEventListener("keydown", onAltF10); // after the table / header bars had their turn
  // The small menus: opened from the keyboard, focus goes in; arrows move, Escape closes.
  const menuKeys = (menu: HTMLElement, opener: HTMLElement): void => {
    opener.setAttribute("aria-haspopup", "true");
    opener.addEventListener("click", (e) => {
      opener.setAttribute("aria-expanded", String(!menu.hidden));
      if (!menu.hidden && e.detail === 0) setTimeout(() => menu.querySelector<HTMLElement>("button, input, select, [tabindex]")?.focus(), 0);
    });
    menu.addEventListener("keydown", (e) => {
      const items = Array.from(menu.querySelectorAll<HTMLElement>("button, input, select")).filter((x) => !x.closest("[hidden]"));
      const i = items.indexOf(document.activeElement as HTMLElement);
      if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); menu.hidden = true; opener.setAttribute("aria-expanded", "false"); opener.focus(); }
      else if ((e.key === "ArrowDown" || e.key === "ArrowUp") && (document.activeElement as HTMLElement)?.tagName === "BUTTON") {
        e.preventDefault();
        items[(i + (e.key === "ArrowDown" ? 1 : items.length - 1)) % items.length]?.focus();
      }
    });
  };
  menuKeys(lineSpacingMenu, lineSpacingBtn);
  menuKeys(borderMenu, borderBtn);
  menuKeys(fieldsMenu, fieldsBtn);
  if (shapesBtn) menuKeys(shapesMenu, shapesBtn);
  const rovingObserver = new MutationObserver(() => applyRoving());
  rovingObserver.observe(toolbar, { childList: true, subtree: true });
  applyRoving();

  const teardown = () => {
    rovingObserver.disconnect();
    document.removeEventListener("keydown", onAltF10);
    toolbarObserver.disconnect();
    menuObserver.disconnect();
    styles?.teardown();
    narrow?.removeEventListener("change", layoutToolbar);
    document.removeEventListener("click", closeOverflow);
    for (const r of regions) r.removeEventListener("pointerup", onPaintUp);
    wrap.removeEventListener("keydown", onPaintKey);
    document.removeEventListener("selectionchange", scheduleSync);
    floatBar.teardown();
    touchBar.teardown();
    for (const sp of [fontSplit, hiliteSplit, shadeSplit]) sp?.teardown();
    shortcuts.teardown();
    equation?.teardown();
    teardownRefs();
    symbols.teardown();
    window.clearTimeout(syncTimer);
    fontPicker.teardown();
    teardownTrack();
  };
  /** Offer the fonts and sizes of body blocks added after setup (the rest of a long body). */
  const addDocStyles = (blocks: readonly Element[]): void => {
    const fonts = docFonts.size, sizes = docSizes.size;
    for (const b of blocks) {
      if (b instanceof HTMLElement && b.hasAttribute("style")) {
        const fam = firstFontFamily(b.style.fontFamily);
        if (fam) docFonts.add(fam);
        const hp = fontSizeToHalfPt(b.style.fontSize);
        if (hp) docSizes.add(String(Math.round(hp / 2)));
      }
      scanStyles(b);
    }
    if (docFonts.size !== fonts) fontPicker.setDocFonts([...docFonts]);
    if (docSizes.size !== sizes) {
      sizeList.replaceChildren(...[...new Set([...BASE_SIZES, ...docSizes])].sort((a, b) => Number(a) - Number(b)).map((v) => new Option(v, v)));
      sizeList.selectedIndex = -1;
    }
  };
  return { updateChangeButtons, addDocStyles, teardown };
}
