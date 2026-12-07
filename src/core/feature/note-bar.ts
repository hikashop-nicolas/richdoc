// Note bar: on a footnote or endnote reference, or while typing in a note, a small bar goes to
// the note (or back to its reference), turns a footnote into an endnote and back, or deletes it.
import { t } from "../i18n";

export interface NoteBarDeps {
  wrap: HTMLElement;
  doc: HTMLElement;
  /** The editable body of a reference's note. */
  noteOf: (ref: HTMLElement) => HTMLElement | null;
  /** The reference of an editable note body. */
  refOf: (note: HTMLElement) => HTMLElement | null;
  /** Switch a note between footnote and endnote. */
  convert: (ref: HTMLElement) => void;
  mark: () => void;
  /** Lay the pages out now, so a moved note is where the caret goes. */
  reflow: () => void;
}

const ic = (body: string) => `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true">${body}</svg>`;
const ICON = {
  go: ic('<path d="M12 4v13M6 11l6 6 6-6M5 20h14"/>'),
  back: ic('<path d="M12 20V7M6 13l6-6 6 6M5 4h14"/>'),
  convert: ic('<path d="M7 4v14M3 14l4 4 4-4M17 20V6M13 10l4-4 4 4"/>'),
  remove: ic('<path d="M4 7h16M9 7V5h6v2M6 7l1 13h10l1-13"/>'),
};

export function setupNoteBar(deps: NoteBarDeps) {
  const { wrap, doc, noteOf, refOf, convert, mark, reflow } = deps;
  // The reference being worked on, and whether the bar sits on it or on its note.
  let ref: HTMLElement | null = null;
  let onNote: HTMLElement | null = null;
  const bar = document.createElement("div");
  bar.className = "docxedit-imgbar docxedit-shapebar rdoc-notebar";
  bar.setAttribute("role", "toolbar");
  bar.setAttribute("aria-label", t("noteBar"));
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
  const goBtn = btn(ICON.go, t("noteGoTo"));
  const backBtn = btn(ICON.back, t("noteBack"));
  const convertBtn = btn(ICON.convert, t("noteToEndnote"));
  const removeBtn = btn(ICON.remove, t("noteDelete"));
  bar.append(goBtn, backBtn, convertBtn, removeBtn);
  wrap.appendChild(bar);

  const caretIn = (el: HTMLElement, atEnd: boolean) => {
    const host = el.closest<HTMLElement>('[contenteditable="true"]') ?? el;
    host.focus({ preventScroll: true });
    const r = document.createRange();
    r.selectNodeContents(el);
    r.collapse(!atEnd);
    const sel = window.getSelection();
    sel?.removeAllRanges();
    sel?.addRange(r);
    el.scrollIntoView?.({ block: "center" });
  };
  const caretAfter = (node: Node) => {
    doc.focus({ preventScroll: true });
    const r = document.createRange();
    r.setStartAfter(node);
    r.collapse(true);
    const sel = window.getSelection();
    sel?.removeAllRanges();
    sel?.addRange(r);
    (node as Element).scrollIntoView?.({ block: "center" });
  };
  goBtn.addEventListener("click", () => {
    const note = ref && noteOf(ref);
    if (!note) return;
    reflow();
    const last = note.lastElementChild as HTMLElement | null;
    caretIn(last ?? note, true);
    show(ref!, note);
  });
  backBtn.addEventListener("click", () => {
    if (!ref || !ref.isConnected) return;
    const r = ref;
    caretAfter(r);
    show(r, null);
  });
  convertBtn.addEventListener("click", () => {
    if (!ref) return;
    const r = ref, wasNote = onNote;
    convert(r);
    mark();
    reflow();
    const note = noteOf(r);
    if (wasNote && note) caretIn((note.lastElementChild as HTMLElement | null) ?? note, true);
    show(r, wasNote && note ? note : null);
  });
  removeBtn.addEventListener("click", () => {
    if (!ref) return;
    const r = ref;
    const at = document.createTextNode("");
    r.replaceWith(at);
    hide();
    caretAfter(at);
    mark();
    reflow();
  });

  const place = () => {
    const target = onNote ?? ref;
    if (!target) return hide();
    // A relayout takes a note out of the page for a moment: keep the bar, place it later.
    if (!target.isConnected) return onNote && ref?.isConnected ? undefined : hide();
    const r = target.getBoundingClientRect(), wr = wrap.getBoundingClientRect();
    bar.style.left = `${Math.max(4, Math.min(r.left - wr.left, wr.width - bar.offsetWidth - 4))}px`;
    const above = r.top - wr.top - bar.offsetHeight - 6;
    bar.style.top = `${above >= 4 ? above : r.bottom - wr.top + 6}px`;
  };
  function hide(): void {
    ref?.classList.remove("is-selected");
    ref = null;
    onNote = null;
    bar.hidden = true;
  }
  const show = (r: HTMLElement, note: HTMLElement | null) => {
    if (ref !== r) ref?.classList.remove("is-selected");
    ref = r;
    onNote = note;
    r.classList.toggle("is-selected", !note);
    goBtn.hidden = !!note;
    backBtn.hidden = !note;
    const end = r.getAttribute("data-fn-kind") === "endnote";
    const label = t(end ? "noteToFootnote" : "noteToEndnote");
    convertBtn.title = label;
    convertBtn.setAttribute("aria-label", label);
    bar.hidden = false;
    place();
  };

  const onClick = (e: MouseEvent) => {
    const tg = e.target as Element | null;
    const r = tg?.closest?.(".docx-fnref") as HTMLElement | null;
    if (r && doc.contains(r)) { show(r, null); return; }
    if (ref && !onNote && tg && !bar.contains(tg)) hide();
  };
  // The caret in a note shows the bar on it; leaving the note hides it.
  const onSel = () => {
    const sel = window.getSelection();
    const n = sel?.rangeCount ? sel.anchorNode : null;
    if (!n || bar.contains(n)) return;
    const note = (n.nodeType === 1 ? (n as Element) : n.parentElement)?.closest?.(".docxedit-note") as HTMLElement | null;
    const r = note && refOf(note);
    if (note && r) { if (ref !== r || onNote !== note) show(r, note); return; }
    if (onNote && !bar.contains(document.activeElement)) hide();
  };
  // Typing in the body leaves the reference.
  const onInput = () => { if (ref && !onNote) hide(); };
  doc.addEventListener("input", onInput);
  const onScroll = () => { if (!bar.hidden) place(); };
  wrap.addEventListener("click", onClick);
  document.addEventListener("selectionchange", onSel);
  wrap.addEventListener("scroll", onScroll, true);
  return {
    show,
    hide,
    refresh: () => { if (ref && !ref.isConnected) hide(); else if (!bar.hidden) place(); },
    teardown: () => {
      wrap.removeEventListener("click", onClick);
      document.removeEventListener("selectionchange", onSel);
      doc.removeEventListener("input", onInput);
      wrap.removeEventListener("scroll", onScroll, true);
      bar.remove();
    },
  };
}
