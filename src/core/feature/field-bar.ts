// Field bar: tapping a document field (page number, page count, date, time, author, file
// name, table of contents) shows a small bar to update it, change its format, turn it into
// plain text or delete it. The format is kept as Word's switch in data-field-fmt.
import { t } from "../i18n";
import { DATE_PATTERNS, NUM_FORMATS, TIME_PATTERNS, applyCase, dateSwitch, datePatternOf, fieldLang, fileNameValue, formatDateTime, numFmtOf, numSwitch } from "../fieldfmt";
import { formatPageNumber } from "../util";
import { setupPopovers } from "./popover";
import { setTocOptions, tocOptions } from "../toc";

export interface FieldBarDeps {
  wrap: HTMLElement;
  /** Where fields can be tapped: the body, the header/footer copies, the notes. */
  inDoc: (n: Node) => boolean;
  mark: () => void;
  now: () => Date;
  author: () => string;
  lang?: () => string | undefined; // the document's language, for date names
  fileName: () => string;
  /** Lay the pages out again (a TOC or page number recomputes then). */
  reflow: () => void;
}

const KINDS = new Set(["PAGE", "NUMPAGES", "DATE", "TIME", "AUTHOR", "FILENAME"]);
const ic = (body: string) => `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true">${body}</svg>`;
const ICON = {
  update: ic('<path d="M19 12a7 7 0 1 1-2-4.9M19 4v4h-4"/>'),
  format: ic('<path d="M5 6h14M5 12h9M5 18h12"/><circle cx="18" cy="12" r="2"/>'),
  text: ic('<path d="M5 6h14M12 6v13M9 19h6"/>'),
  remove: ic('<path d="M4 7h16M9 7V5h6v2M6 7l1 13h10l1-13"/>'),
  toc: ic('<path d="M4 6h10M7 12h8M7 18h8M18 6h2M18 12h2M18 18h2"/>'),
};

/** The field element a node belongs to, if it is one the bar edits. */
export function docFieldOf(n: Node | null): HTMLElement | null {
  const el = (n && (n.nodeType === 1 ? (n as Element) : n.parentElement))?.closest?.(".docx-field, .docx-field-toc") as HTMLElement | null;
  if (!el) return null;
  if (el.classList.contains("docx-field-toc")) return el;
  // A field read with its instruction kept (STYLEREF, MERGEFIELD...) can still become text or go.
  return KINDS.has(el.getAttribute("data-field") ?? "") || el.hasAttribute("data-field-instr") ? el : null;
}

/** A field's switches with its format part replaced (other switches such as MERGEFORMAT stay). */
export function withFormat(sw: string, next: string): string {
  const rest = sw.replace(/\\@\s*(?:"[^"]*"|\S+)/g, "").replace(/\\\*\s*(roman|ROMAN|alphabetic|ALPHABETIC|arabic|Arabic)\b/g, "").replace(/\s+/g, " ").trim();
  return [next, rest].filter(Boolean).join(" ");
}

export function setupFieldBar(deps: FieldBarDeps) {
  const { wrap, inDoc, mark, now, author, fileName, reflow } = deps;
  const lang = () => fieldLang(deps.lang?.());
  let field: HTMLElement | null = null;
  const bar = document.createElement("div");
  bar.className = "docxedit-imgbar docxedit-shapebar rdoc-docfieldbar";
  bar.setAttribute("role", "toolbar");
  bar.setAttribute("aria-label", t("docFieldBar"));
  bar.hidden = true;
  const btn = (icon: string, title: string): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "docxedit-imgbar-btn";
    b.innerHTML = icon;
    b.title = title;
    b.setAttribute("aria-label", title);
    b.addEventListener("mousedown", (e) => e.preventDefault());
    return b;
  };
  const updateBtn = btn(ICON.update, t("docFieldUpdate"));
  const formatBtn = btn(ICON.format, t("docFieldFormat"));
  const textBtn = btn(ICON.text, t("docFieldToText"));
  const removeBtn = btn(ICON.remove, t("docFieldDelete"));
  const tocBtn = btn(ICON.toc, t("tocOptions"));
  // A field kept as read shows its code: the editor cannot recompute or reformat it.
  const codeLabel = document.createElement("span");
  codeLabel.className = "rdoc-docfield-code";
  bar.append(codeLabel, updateBtn, formatBtn, tocBtn, textBtn, removeBtn);
  wrap.appendChild(bar);
  const pops = setupPopovers(wrap, bar);

  const kind = (el: HTMLElement) => (el.classList.contains("docx-field-toc") ? "TOC" : el.getAttribute("data-field") ?? "");
  // A header/footer copy or a note saves itself on input; the body is marked directly.
  const changed = (el: HTMLElement) => {
    const host = el.closest<HTMLElement>(".docxedit-hf-clone, .docxedit-note");
    if (host) host.dispatchEvent(new Event("input", { bubbles: true }));
    else mark();
    reflow();
  };
  /** The text a field shows now, in its format. */
  const valueOf = (el: HTMLElement): string | null => {
    // A field kept as read takes its switches from its own instruction.
    const k = kind(el), sw = el.getAttribute("data-field-fmt") ?? el.getAttribute("data-field-instr")?.trim().replace(/^\S+\s*/, "") ?? null, pat = datePatternOf(sw);
    if (k === "DATE") return pat ? formatDateTime(now(), pat, lang()) : now().toLocaleDateString(lang());
    if (k === "TIME") return pat ? formatDateTime(now(), pat, lang()) : now().toLocaleTimeString(lang());
    if (k === "AUTHOR") return author() ? applyCase(author(), sw) : el.textContent;
    if (k === "FILENAME") return fileName() ? applyCase(fileNameValue(fileName(), sw, el.textContent ?? ""), sw) : el.textContent;
    return null; // page numbers and the TOC are recomputed by the layout
  };
  updateBtn.addEventListener("click", () => {
    if (!field) return;
    const v = valueOf(field);
    if (v !== null) field.textContent = v;
    changed(field);
  });

  // Format panel: the choices for the field's kind, each shown as it would look.
  const fmtPanel = document.createElement("div");
  fmtPanel.className = "rdoc-pop-body rdoc-pop-items rdoc-docfield-fmt";
  const fillFormats = () => {
    fmtPanel.replaceChildren();
    if (!field) return;
    const el = field, k = kind(el), sw = el.getAttribute("data-field-fmt") ?? "";
    const opts: { label: string; sw: string; on: boolean }[] = [];
    if (k === "DATE" || k === "TIME") {
      const cur = datePatternOf(sw);
      opts.push({ label: t("docFieldDefault"), sw: "", on: !cur });
      for (const p of k === "DATE" ? DATE_PATTERNS : TIME_PATTERNS) opts.push({ label: formatDateTime(now(), p, lang()), sw: dateSwitch(p), on: cur === p });
    } else {
      const cur = numFmtOf(sw);
      opts.push({ label: t("docFieldDefault"), sw: "", on: !cur });
      for (const f of NUM_FORMATS) opts.push({ label: [1, 2, 3].map((n) => formatPageNumber(n, f)).join(", "), sw: numSwitch(f), on: cur === f });
    }
    for (const o of opts) {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "docxedit-menu-item";
      b.textContent = o.label;
      b.setAttribute("aria-pressed", String(o.on));
      b.addEventListener("mousedown", (e) => e.preventDefault());
      b.addEventListener("click", () => {
        const next = withFormat(el.getAttribute("data-field-fmt") ?? "", o.sw);
        if (next) el.setAttribute("data-field-fmt", next);
        else el.removeAttribute("data-field-fmt");
        const v = valueOf(el);
        if (v !== null) el.textContent = v;
        changed(el);
        pops.close();
        place();
      });
      fmtPanel.appendChild(b);
    }
  };
  pops.add(formatBtn, t("docFieldFormat"), fmtPanel, fillFormats);

  // TOC options: how many heading levels, page numbers, the leader before them, links.
  const tocPanel = document.createElement("div");
  tocPanel.className = "rdoc-pop-body rdoc-toc-opts";
  const optRow = (label: string, control: HTMLElement) => {
    const r = document.createElement("label");
    r.className = "rdoc-pop-row";
    const sp = document.createElement("span");
    sp.className = "rdoc-pop-label";
    sp.textContent = label;
    r.append(sp, control);
    return r;
  };
  const levelsSel = document.createElement("select");
  for (let n = 1; n <= 6; n++) levelsSel.add(new Option(String(n), String(n)));
  const leaderSel = document.createElement("select");
  leaderSel.add(new Option(t("tocLeaderDots"), "dot"));
  leaderSel.add(new Option(t("tocLeaderNone"), "none"));
  const check = () => { const c = document.createElement("input"); c.type = "checkbox"; return c; };
  const pagesBox = check(), linksBox = check();
  const leaderRow = optRow(t("tocLeader"), leaderSel);
  tocPanel.append(optRow(t("tocLevels"), levelsSel), optRow(t("tocPageNumbers"), pagesBox), leaderRow, optRow(t("tocLinks"), linksBox));
  const fillToc = () => {
    if (!field) return;
    const o = tocOptions(field);
    levelsSel.value = String(Math.min(6, o.levels));
    pagesBox.checked = o.pages;
    leaderSel.value = o.leader;
    linksBox.checked = o.links;
    leaderRow.hidden = !o.pages;
  };
  const applyToc = () => {
    if (!field) return;
    setTocOptions(field, { levels: Number(levelsSel.value), pages: pagesBox.checked, leader: leaderSel.value === "none" ? "none" : "dot", links: linksBox.checked });
    leaderRow.hidden = !pagesBox.checked;
    changed(field);
  };
  for (const c of [levelsSel, leaderSel, pagesBox, linksBox]) c.addEventListener("change", applyToc);
  pops.add(tocBtn, t("tocOptions"), tocPanel, fillToc);

  const caretAt = (node: Node, after: boolean) => {
    const sel = window.getSelection();
    if (!sel || !node.parentNode) return;
    const r = document.createRange();
    if (after) r.setStartAfter(node); else r.setStartBefore(node);
    r.collapse(true);
    sel.removeAllRanges();
    sel.addRange(r);
  };
  textBtn.addEventListener("click", () => {
    if (!field) return;
    const el = field, host = el.parentElement!;
    const tn = document.createTextNode(el.textContent ?? "");
    hide();
    el.replaceWith(tn);
    caretAt(tn, true);
    changedIn(host);
  });
  removeBtn.addEventListener("click", () => {
    if (!field) return;
    const el = field, host = el.parentElement!;
    const block = el.classList.contains("docx-field-toc");
    hide();
    if (block) {
      const next = el.nextElementSibling;
      el.remove();
      if (next) caretAt(next.firstChild ?? next, false);
    } else {
      const mark0 = document.createTextNode("");
      el.replaceWith(mark0);
      caretAt(mark0, true);
    }
    changedIn(host);
  });
  // After the field itself is gone: notify through where it was.
  const changedIn = (host: HTMLElement) => {
    const h = host.closest<HTMLElement>(".docxedit-hf-clone, .docxedit-note");
    if (h) h.dispatchEvent(new Event("input", { bubbles: true }));
    else mark();
    reflow();
  };

  const place = () => {
    if (!field || !field.isConnected) return hide();
    const r = field.getBoundingClientRect(), wr = wrap.getBoundingClientRect();
    bar.style.left = `${Math.max(4, Math.min(r.left - wr.left, wr.width - bar.offsetWidth - 4))}px`;
    const above = r.top - wr.top - bar.offsetHeight - 6;
    bar.style.top = `${above >= 4 ? above : r.bottom - wr.top + 6}px`;
    pops.place();
  };
  function hide(): void {
    pops.close();
    field?.classList.remove("is-selected");
    field = null;
    bar.hidden = true;
  }
  const select = (el: HTMLElement) => {
    if (field !== el) { pops.close(); field?.classList.remove("is-selected"); }
    field = el;
    el.classList.add("is-selected");
    const k = kind(el);
    const kept = k !== "TOC" && !KINDS.has(k); // saved with its own instruction, as read
    const asRead = el.hasAttribute("data-field-instr"); // the writer ignores a format change then
    updateBtn.hidden = k === "PAGE" || k === "NUMPAGES" || kept;
    formatBtn.hidden = asRead || !(k === "PAGE" || k === "NUMPAGES" || k === "DATE" || k === "TIME");
    codeLabel.hidden = !kept;
    codeLabel.textContent = kept ? k : "";
    codeLabel.title = kept ? `${el.getAttribute("data-field-instr") ?? k}\n${t("docFieldKept")}` : "";
    textBtn.hidden = k === "TOC";
    tocBtn.hidden = k !== "TOC";
    bar.hidden = false;
    place();
  };

  const onClick = (e: MouseEvent) => {
    const el = docFieldOf(e.target as Node);
    if (el && inDoc(el)) { select(el); return; }
    if (field && !bar.contains(e.target as Node) && !pops.contains(e.target as Node)) hide();
  };
  const onKey = (e: KeyboardEvent) => {
    if (e.key === "Escape" && field && (bar.contains(document.activeElement) || pops.contains(document.activeElement))) { e.preventDefault(); hide(); }
  };
  const onScroll = () => { if (field) place(); };
  /** Update every field the editor can recompute: dates, times, author, file name; the layout
      then renumbers pages, captions, cross-references and tables of contents. */
  const updateAll = () => {
    const hosts = new Set<HTMLElement>();
    for (const el of Array.from(wrap.querySelectorAll<HTMLElement>(".docx-field[data-field]"))) {
      if (!inDoc(el) || el.hasAttribute("data-field-instr")) continue;
      const v = valueOf(el);
      if (v === null || v === el.textContent) continue;
      el.textContent = v;
      const h = el.closest<HTMLElement>(".docxedit-hf-clone, .docxedit-note");
      if (h) hosts.add(h);
    }
    for (const h of hosts) h.dispatchEvent(new Event("input", { bubbles: true }));
    mark();
    reflow();
  };
  const onF9 = (e: KeyboardEvent) => {
    if (e.key === "F9" && !e.altKey && !e.ctrlKey && !e.metaKey && !e.shiftKey && inDoc(e.target as Node)) { e.preventDefault(); updateAll(); }
  };
  wrap.addEventListener("click", onClick);
  wrap.addEventListener("keydown", onKey);
  wrap.addEventListener("keydown", onF9);
  wrap.addEventListener("scroll", onScroll, true);
  return {
    select,
    hide,
    updateAll,
    teardown: () => {
      wrap.removeEventListener("click", onClick);
      wrap.removeEventListener("keydown", onKey);
      wrap.removeEventListener("keydown", onF9);
      wrap.removeEventListener("scroll", onScroll, true);
      pops.teardown();
      bar.remove();
    },
  };
}
