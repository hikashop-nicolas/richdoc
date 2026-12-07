// Find & Replace: a floating panel that searches the body, then headers/footers (one page copy
// each), notes and comment text, and replaces through execCommand so edits join the editor's
// dirty/reflow/undo tracking. Text is matched per block across inline elements ("<b>fo</b>o"
// finds "foo"). Matches are highlighted with the CSS Custom Highlight API, so nothing in the
// document DOM is mutated just to show them. Replacement is literal (no regex backreferences).
import { t } from "../i18n";

export interface FindReplaceDeps {
  doc: HTMLElement; // the editable body to search / replace within
  wrap: HTMLElement; // the editor chrome the panel overlays
  /** Every place to search, in order (default: the body only). */
  roots?: () => HTMLElement[];
}

interface Match { node: Text; start: number; endNode: Text; end: number }

// Text is joined per block, so a match can span runs but never paragraphs.
const BLOCK = "p,h1,h2,h3,h4,h5,h6,li,td,th,caption,pre,blockquote,dt,dd,div";
const SKIP = '.docx-field, .docx-field-toc, .docx-xref, .docx-pass, .docx-comment-ref, .docx-fnref, rt';

/** All matches of `re` under `roots`, joining each block's text nodes so a match may cross inline elements. */
export function collectMatches(roots: HTMLElement[], re: RegExp): Match[] {
  const out: Match[] = [];
  for (const root of roots) {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
      acceptNode(n) {
        if (!n.nodeValue) return NodeFilter.FILTER_REJECT;
        const el = (n as Text).parentElement;
        // Computed or non-editable widgets (fields, xrefs, bookmark markers, the TOC, passthrough
        // spans) are not searched; a non-editable island inside an editable root neither.
        if (!el || el.closest(SKIP)) return NodeFilter.FILTER_REJECT;
        const ce = el.closest("[contenteditable]");
        if (ce && root.contains(ce) && ce !== root && ce.getAttribute("contenteditable") === "false") return NodeFilter.FILTER_REJECT;
        return NodeFilter.FILTER_ACCEPT;
      },
    });
    let block: Element | null = null;
    let segs: { node: Text; at: number }[] = [];
    let text = "";
    const flush = () => {
      if (!segs.length) return;
      const nodeAt = (pos: number, end: boolean): { node: Text; off: number } => {
        // the last segment starting before pos (for an end, the one the match's last char is in)
        let i = segs.length - 1;
        while (i > 0 && (end ? segs[i]!.at >= pos : segs[i]!.at > pos)) i--;
        return { node: segs[i]!.node, off: pos - segs[i]!.at };
      };
      re.lastIndex = 0;
      for (let m = re.exec(text); m; m = re.exec(text)) {
        if (m[0].length === 0) { re.lastIndex++; continue; } // never advance on an empty match
        const a = nodeAt(m.index, false), b = nodeAt(m.index + m[0].length, true);
        out.push({ node: a.node, start: a.off, endNode: b.node, end: b.off });
      }
      segs = [];
      text = "";
    };
    for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
      const b = node.parentElement!.closest(BLOCK);
      const blk = b && root.contains(b) ? b : root;
      if (blk !== block) { flush(); block = blk; }
      segs.push({ node, at: text.length });
      text += node.nodeValue!;
    }
    flush();
  }
  return out;
}

// Minimal typing for the CSS Custom Highlight API (not in every TS lib.dom yet); feature-detected.
type HighlightLike = { add(r: Range): void };
type HighlightCtor = new (...ranges: Range[]) => HighlightLike;
const HighlightAPI = (globalThis as unknown as { Highlight?: HighlightCtor }).Highlight;
const hlRegistry = (globalThis as unknown as { CSS?: { highlights?: { set(k: string, h: HighlightLike): void; delete(k: string): void } } }).CSS?.highlights;

const escapeRegExp = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

const ICON = (paths: string): string =>
  `<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${paths}</svg>`;
const SEARCH_ICON = ICON('<circle cx="7" cy="7" r="4.5"/><path d="M11 11l3 3"/>');

export function setupFindReplace(deps: FindReplaceDeps) {
  const { doc, wrap } = deps;

  // --- Panel DOM ---------------------------------------------------------------------------------
  const panel = document.createElement("div");
  panel.className = "docxedit-find";
  panel.hidden = true;
  const mkInput = (placeholder: string): HTMLInputElement => {
    const i = document.createElement("input");
    i.type = "text"; i.className = "docxedit-find-input"; i.placeholder = placeholder; i.spellcheck = false;
    i.setAttribute("aria-label", placeholder);
    return i;
  };
  const findInput = mkInput(t("findLabel"));
  const replaceInput = mkInput(t("findReplaceWith"));
  const count = document.createElement("span");
  count.className = "docxedit-find-count";
  const mkBtn = (label: string, title: string, fn: () => void, html = false): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button"; b.className = "docxedit-find-btn"; b.title = title; b.setAttribute("aria-label", title);
    if (html) b.innerHTML = label; else b.textContent = label;
    b.addEventListener("mousedown", (e) => e.preventDefault()); // keep the document selection
    b.addEventListener("click", (e) => { e.preventDefault(); fn(); });
    return b;
  };
  const mkToggle = (label: string, title: string): HTMLButtonElement => {
    const b = mkBtn(label, title, () => { b.classList.toggle("is-on"); search(); });
    b.classList.add("docxedit-find-toggle");
    return b;
  };
  const caseBtn = mkToggle("Aa", t("findMatchCase"));
  const wordBtn = mkToggle("〈W〉", t("findWholeWord"));
  const regexBtn = mkToggle(".*", t("findRegex"));
  const prevBtn = mkBtn("‹", t("findPrev"), () => navigate(-1));
  const nextBtn = mkBtn("›", t("findNext"), () => navigate(1));
  const closeBtn = mkBtn("×", t("findClose"), () => close());
  const replaceBtn = mkBtn(t("findReplaceOne"), t("findReplaceOne"), () => replaceOne());
  const replaceAllBtn = mkBtn(t("findReplaceAll"), t("findReplaceAll"), () => replaceAll());

  const findRow = document.createElement("div");
  findRow.className = "docxedit-find-row";
  const opts = document.createElement("span");
  opts.className = "docxedit-find-opts";
  opts.append(caseBtn, wordBtn, regexBtn);
  findRow.append(SEARCH_ICON ? Object.assign(document.createElement("span"), { className: "docxedit-find-ico", innerHTML: SEARCH_ICON }) : document.createElement("span"), findInput, opts, count, prevBtn, nextBtn, closeBtn);
  const replaceRow = document.createElement("div");
  replaceRow.className = "docxedit-find-row";
  replaceRow.append(replaceInput, replaceBtn, replaceAllBtn);
  panel.append(findRow, replaceRow);
  wrap.appendChild(panel);

  const toggleBtn = document.createElement("button");
  toggleBtn.type = "button";
  toggleBtn.className = "docxedit-bottombar-btn";
  toggleBtn.innerHTML = SEARCH_ICON;
  toggleBtn.title = t("findReplace");
  toggleBtn.setAttribute("aria-label", t("findReplace"));
  toggleBtn.addEventListener("click", () => (panel.hidden ? open() : close()));

  // --- Search ------------------------------------------------------------------------------------
  let matches: Match[] = [];
  let current = 0;

  const buildRegex = (): RegExp | null => {
    const q = findInput.value;
    if (!q) return null;
    const flags = "g" + (caseBtn.classList.contains("is-on") ? "" : "i");
    try {
      if (regexBtn.classList.contains("is-on")) return new RegExp(q, flags);
      const pat = escapeRegExp(q);
      return new RegExp(wordBtn.classList.contains("is-on") ? `\\b${pat}\\b` : pat, flags);
    } catch {
      return null; // invalid regex: treat as no matches
    }
  };
  const collect = (re: RegExp): Match[] => collectMatches(deps.roots?.() ?? [doc], re);
  const rangeOf = (m: Match): Range | null => {
    if (!m.node.isConnected || !m.endNode.isConnected || m.end > (m.endNode.nodeValue?.length ?? 0)) return null;
    const r = document.createRange();
    try { r.setStart(m.node, m.start); r.setEnd(m.endNode, m.end); return r; } catch { return null; }
  };
  // The editing host a match sits in (body, header/footer copy, note), or null when read-only.
  const hostOf = (n: Node): HTMLElement | null => {
    const ce = n.parentElement?.closest("[contenteditable]") as HTMLElement | null;
    if (!ce || ce.getAttribute("contenteditable") !== "true") return null;
    let host = ce;
    for (let p = host.parentElement?.closest("[contenteditable]"); p && p.getAttribute("contenteditable") === "true"; p = p.parentElement?.closest("[contenteditable]")) host = p as HTMLElement;
    return host;
  };
  const renderHighlights = (): void => {
    if (!HighlightAPI || !hlRegistry) return;
    if (panel.hidden || !matches.length) { hlRegistry.delete("rdoc-find"); hlRegistry.delete("rdoc-find-current"); return; }
    const all = new HighlightAPI();
    const cur = new HighlightAPI();
    matches.forEach((m, i) => { const r = rangeOf(m); if (r) (i === current ? cur : all).add(r); });
    hlRegistry.set("rdoc-find", all);
    hlRegistry.set("rdoc-find-current", cur);
  };
  const updateCount = (): void => {
    count.textContent = !findInput.value ? "" : matches.length ? `${current + 1} / ${matches.length}` : t("findNone");
    count.classList.toggle("is-none", !!findInput.value && !matches.length);
  };
  const search = (): void => {
    const re = buildRegex();
    matches = re ? collect(re) : [];
    if (current >= matches.length) current = Math.max(0, matches.length - 1);
    renderHighlights();
    updateCount();
  };
  const navigate = (delta: number): void => {
    if (!matches.length) return;
    current = (current + delta + matches.length) % matches.length;
    renderHighlights();
    updateCount();
    matches[current]?.node.parentElement?.scrollIntoView?.({ block: "center", behavior: "smooth" });
  };

  // --- Replace (via execCommand, so it joins undo + dirty/reflow) ---------------------------------
  const replaceRange = (r: Range): boolean => {
    const host = hostOf(r.startContainer);
    if (!host || hostOf(r.endContainer) !== host) return false; // comment text is find-only
    const sel = window.getSelection();
    host.focus();
    sel?.removeAllRanges(); sel?.addRange(r);
    document.execCommand(replaceInput.value ? "insertText" : "delete", false, replaceInput.value);
    return true;
  };
  const replaceOne = (): void => {
    const r = matches[current] ? rangeOf(matches[current]!) : null;
    if (r && replaceRange(r)) search();
    else navigate(1);
  };
  const replaceAll = (): void => {
    // Live ranges follow the edits, so replacing from the last match back keeps the rest valid.
    const ranges = matches.map(rangeOf).filter((r): r is Range => !!r);
    for (let i = ranges.length - 1; i >= 0; i--) if (!ranges[i]!.collapsed) replaceRange(ranges[i]!);
    search();
  };

  // --- Open / close ------------------------------------------------------------------------------
  const open = (replace = false): void => {
    panel.hidden = false;
    toggleBtn.classList.add("is-on");
    const sel = window.getSelection();
    const picked = sel && !sel.isCollapsed && wrap.contains(sel.anchorNode) && !panel.contains(sel.anchorNode) ? sel.toString() : "";
    if (picked && !picked.includes("\n")) findInput.value = picked;
    current = 0;
    search();
    const input = replace && findInput.value ? replaceInput : findInput;
    input.focus();
    input.select();
  };
  const close = (): void => {
    panel.hidden = true;
    toggleBtn.classList.remove("is-on");
    renderHighlights(); // clears, since hidden
    doc.focus();
  };

  // --- Wiring ------------------------------------------------------------------------------------
  let searchTimer = 0;
  const scheduleSearch = () => { window.clearTimeout(searchTimer); searchTimer = window.setTimeout(search, 120); };
  findInput.addEventListener("input", () => { current = 0; scheduleSearch(); });
  findInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); navigate(e.shiftKey ? -1 : 1); }
    else if (e.key === "Escape") { e.preventDefault(); close(); }
  });
  replaceInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); replaceOne(); }
    else if (e.key === "Escape") { e.preventDefault(); close(); }
  });
  // Re-scan when the document (body, band copy, note) changes while the panel is open.
  const onDocInput = (e: Event) => { if (!panel.hidden && !panel.contains(e.target as Node)) scheduleSearch(); };
  wrap.addEventListener("input", onDocInput);
  // Ctrl/Cmd-F opens the panel when focus is inside the editor (replacing the degraded native find);
  // Ctrl+H opens it on the Replace field (Ctrl only: Cmd+H hides the app on a Mac).
  const onKey = (e: KeyboardEvent) => {
    if (e.altKey || e.shiftKey) return;
    const k = e.key.toLowerCase();
    if ((e.metaKey || e.ctrlKey) && k === "f") { e.preventDefault(); open(); }
    else if (e.ctrlKey && !e.metaKey && k === "h") { e.preventDefault(); open(true); }
  };
  wrap.addEventListener("keydown", onKey);

  return {
    panel,
    toggleBtn,
    open,
    teardown(): void {
      wrap.removeEventListener("input", onDocInput);
      wrap.removeEventListener("keydown", onKey);
      hlRegistry?.delete("rdoc-find");
      hlRegistry?.delete("rdoc-find-current");
      panel.remove();
      toggleBtn.remove();
    },
  };
}
