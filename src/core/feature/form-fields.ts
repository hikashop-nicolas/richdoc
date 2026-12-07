// Form fields and content controls, the same markup in every format: a checkbox toggles when
// tapped, a dropdown or date opens a small list or picker, a text field is typed into. A small
// bar on the selected field opens its properties (name, options, default, checked state).
import { t } from "../i18n";
import { dateName, fieldLang } from "../fieldfmt";
import { setupPopovers } from "./popover";

export type FieldKind = "checkbox" | "dropdown" | "combo" | "text" | "date";

/** A field as the editor holds it. `value`: the chosen entry, typed text or shown date. */
export interface FieldInfo {
  kind: FieldKind;
  name: string;
  checked: boolean;
  options: string[];
  value: string;
  /** The default text (text) or default state ("1": checked by default). */
  def: string;
  /** A date's display format (Word pattern, e.g. dd/MM/yyyy). */
  format: string;
  /** A date's ISO value (yyyy-mm-dd), when set. */
  date: string;
}

export const BOX_ON = "☒", BOX_OFF = "☐";
/** What Word shows in an empty text field: five en spaces. */
export const EMPTY_TEXT = " ".repeat(5);
const KINDS: FieldKind[] = ["checkbox", "dropdown", "combo", "text", "date"];

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

export function isField(el: Element | null | undefined): el is HTMLElement {
  return !!el && el.nodeType === 1 && el.classList.contains("rdoc-field");
}

export function fieldOf(el: HTMLElement): FieldInfo {
  let options: string[] = [];
  try { options = JSON.parse(el.getAttribute("data-field-options") || "[]") as string[]; } catch { /* none */ }
  const kind = (KINDS as string[]).includes(el.getAttribute("data-field") ?? "") ? el.getAttribute("data-field") as FieldKind : "text";
  return {
    kind,
    name: el.getAttribute("data-field-name") ?? "",
    checked: el.getAttribute("data-field-checked") === "1",
    options,
    value: kind === "text" ? textOf(el) : kind === "checkbox" ? "" : el.getAttribute("data-field-value") ?? "",
    def: el.getAttribute("data-field-default") ?? "",
    format: el.getAttribute("data-field-format") ?? "",
    date: el.getAttribute("data-field-date") ?? "",
  };
}

/** A text field's typed text (its editable island), or a field's shown text. */
export function textOf(el: HTMLElement): string {
  return (el.querySelector(":scope > .rdoc-field-text") ?? el).textContent ?? "";
}

/** The inner HTML that shows a field's state. */
function innerOf(f: FieldInfo, textHtml?: string): string {
  if (f.kind === "checkbox") return f.checked ? BOX_ON : BOX_OFF;
  if (f.kind === "text") return `<span class="rdoc-field-text" contenteditable="true">${textHtml ?? esc(f.value || EMPTY_TEXT)}</span>`;
  return esc(f.value || (f.kind === "dropdown" ? f.options[0] ?? "" : "") || EMPTY_TEXT);
}

/** A field's markup. `extra`: the format's own attributes (its source data), already escaped.
 *  `textHtml`: a text field's content as HTML (its runs), else its value as plain text. */
export function fieldHtml(f: Partial<FieldInfo> & { kind: FieldKind }, extra = "", textHtml?: string): string {
  const full: FieldInfo = { name: "", checked: false, options: [], value: "", def: "", format: "", date: "", ...f };
  const a = [`class="rdoc-field"`, `contenteditable="false"`, `data-field="${full.kind}"`];
  if (full.name) a.push(`data-field-name="${esc(full.name)}"`);
  if (full.kind === "checkbox") a.push(`data-field-checked="${full.checked ? 1 : 0}"`);
  if (full.options.length) a.push(`data-field-options="${esc(JSON.stringify(full.options))}"`);
  if (full.kind !== "checkbox" && full.kind !== "text" && full.value) a.push(`data-field-value="${esc(full.value)}"`);
  if (full.def) a.push(`data-field-default="${esc(full.def)}"`);
  if (full.format) a.push(`data-field-format="${esc(full.format)}"`);
  if (full.date) a.push(`data-field-date="${esc(full.date)}"`);
  if (extra) a.push(extra.trim());
  return `<span ${a.join(" ")}>${innerOf(full, textHtml)}</span>`;
}

/** Mark what changed: "value" (state only) or "props" (name, options, defaults). */
export function markFieldDirty(el: HTMLElement, what: "value" | "props"): void {
  const now = new Set((el.getAttribute("data-field-dirty") ?? "").split(" ").filter(Boolean));
  now.add(what);
  el.setAttribute("data-field-dirty", [...now].join(" "));
}

/** Change a field and show its new state. */
export function setField(el: HTMLElement, patch: Partial<FieldInfo>): void {
  const f = { ...fieldOf(el), ...patch };
  const set = (n: string, v: string | null) => (v === null || v === "" ? el.removeAttribute(n) : el.setAttribute(n, v));
  set("data-field-name", f.name);
  if (f.kind === "checkbox") el.setAttribute("data-field-checked", f.checked ? "1" : "0");
  set("data-field-options", f.options.length ? JSON.stringify(f.options) : null);
  if (f.kind !== "checkbox" && f.kind !== "text") set("data-field-value", f.value);
  set("data-field-default", f.def);
  set("data-field-format", f.format);
  set("data-field-date", f.date);
  if (f.kind === "text") {
    if ("value" in patch) {
      const island = el.querySelector<HTMLElement>(":scope > .rdoc-field-text");
      if (island) island.textContent = f.value || EMPTY_TEXT;
      else el.innerHTML = innerOf(f);
    }
  } else el.innerHTML = innerOf(f);
}

/** A new field of a kind, as Insert makes it. */
export function newFieldEl(kind: FieldKind): HTMLElement {
  const tmp = document.createElement("div");
  const n = (document.querySelectorAll(`.rdoc-field[data-field="${kind}"]`).length || 0) + 1;
  const name = { checkbox: "Check", dropdown: "Dropdown", combo: "Combo", text: "Text", date: "Date" }[kind] + n;
  const options = kind === "dropdown" || kind === "combo" ? [t("fieldChoice", { n: 1 }), t("fieldChoice", { n: 2 })] : [];
  tmp.innerHTML = fieldHtml({ kind, name, options, value: kind === "dropdown" ? options[0] : "", format: kind === "date" ? "dd/MM/yyyy" : "" }, 'data-field-new="1"');
  return tmp.firstElementChild as HTMLElement;
}

/** An ISO date (yyyy-mm-dd) shown in a Word date pattern (d, dd, ddd, dddd, M, MM, MMM, MMMM, yy, yyyy),
 *  month and day names in lang. */
export function formatDate(iso: string, pattern: string, lang = "en"): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso);
  if (!m) return iso;
  const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  const date = new Date(y, mo - 1, d);
  date.setFullYear(y); // years below 100
  const pat = pattern || "yyyy-MM-dd";
  const withDay = /(^|[^d])d{1,2}(?!d)/.test(pat);
  const pad = (v: number) => String(v).padStart(2, "0");
  return pat.replace(/yyyy|yy|MMMM|MMM|MM|M|dddd|ddd|dd|d/g, (tok) => {
    switch (tok) {
      case "yyyy": return String(y);
      case "yy": return pad(y % 100);
      case "MMMM":
      case "MMM": return dateName(date, tok, lang, withDay);
      case "MM": return pad(mo);
      case "M": return String(mo);
      case "dddd":
      case "ddd": return dateName(date, tok, lang);
      case "dd": return pad(d);
      default: return String(d);
    }
  });
}

export interface FormFieldDeps {
  wrap: HTMLElement;
  regions: HTMLElement[];
  mark: () => void;
  getActiveEl: () => HTMLElement;
  lang?: () => string | undefined; // the document's language, for date names
}

const ICON = {
  props: '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><path d="M4 7h10M18 7h2M4 17h4M12 17h8"/><circle cx="16" cy="7" r="2"/><circle cx="10" cy="17" r="2"/></svg>',
  list: '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><path d="M5 7h14M5 12h14M5 17h9"/></svg>',
  date: '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><rect x="4" y="5" width="16" height="15" rx="2"/><path d="M4 10h16M9 3v4M15 3v4"/></svg>',
  del: '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><path d="M5 7h14M10 7V5h4v2M7 7l1 12h8l1-12"/></svg>',
  check: '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><rect x="4" y="4" width="16" height="16" rx="2"/><path d="M8 12l3 3 5-6"/></svg>',
};

export function setupFormFields(deps: FormFieldDeps) {
  const { wrap, regions, mark, getActiveEl } = deps;
  const lang = () => fieldLang(deps.lang?.());
  const inDoc = (n: Node | null) => !!n && regions.some((r) => r.contains(n));
  let field: HTMLElement | null = null;

  const bar = document.createElement("div");
  bar.className = "docxedit-imgbar docxedit-shapebar rdoc-fieldbar";
  bar.setAttribute("role", "toolbar");
  bar.setAttribute("aria-label", t("fieldBar"));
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
  const toggleBtn = btn(ICON.check, t("fieldToggle"));
  const listBtn = btn(ICON.list, t("fieldChoose"));
  const dateBtn = btn(ICON.date, t("fieldPickDate"));
  const propsBtn = btn(ICON.props, t("fieldProps"));
  const delBtn = btn(ICON.del, t("fieldDelete"));
  bar.append(toggleBtn, listBtn, dateBtn, propsBtn, delBtn);
  wrap.appendChild(bar);
  const pops = setupPopovers(wrap, bar);

  const changed = (el: HTMLElement, what: "value" | "props") => {
    markFieldDirty(el, what);
    syncAria(el);
    mark();
  };

  // The choices of a dropdown or combo box; a combo box also takes any text.
  const list = document.createElement("div");
  list.className = "rdoc-field-list";
  list.setAttribute("role", "listbox");
  list.setAttribute("aria-label", t("fieldChoose"));
  const fillList = () => {
    if (!field) return;
    const f = fieldOf(field);
    list.replaceChildren();
    for (const o of f.options) {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "docxedit-menu-item";
      b.setAttribute("role", "option");
      b.setAttribute("aria-selected", String(o === f.value));
      b.textContent = o || " ";
      b.addEventListener("click", () => pick(o));
      list.appendChild(b);
    }
    if (f.kind === "combo") {
      const other = document.createElement("input");
      other.className = "docxedit-name-input";
      other.placeholder = t("fieldOther");
      other.setAttribute("aria-label", t("fieldOther"));
      other.value = f.options.includes(f.value) ? "" : f.value;
      other.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); pick(other.value); } });
      list.appendChild(other);
    }
  };
  const pick = (v: string) => {
    if (!field) return;
    setField(field, { value: v });
    changed(field, "value");
    pops.close();
    place();
  };
  pops.add(listBtn, t("fieldChoose"), list, fillList);

  // A date: the browser's date picker; shown in the field's own format.
  const dateBox = document.createElement("div");
  dateBox.className = "rdoc-field-date";
  const dateIn = document.createElement("input");
  dateIn.type = "date";
  dateIn.setAttribute("aria-label", t("fieldPickDate"));
  dateIn.addEventListener("change", () => {
    if (!field || !dateIn.value) return;
    const f = fieldOf(field);
    setField(field, { date: dateIn.value, value: formatDate(dateIn.value, f.format, lang()) });
    changed(field, "value");
    pops.close();
    place();
  });
  dateBox.appendChild(dateIn);
  pops.add(dateBtn, t("fieldPickDate"), dateBox, () => { if (field) dateIn.value = fieldOf(field).date; });

  // Properties: name, options (one a line), default and checked state, date format.
  const props = document.createElement("div");
  props.className = "rdoc-field-props";
  const row = (label: string, input: HTMLElement) => {
    const l = document.createElement("label");
    l.className = "docxedit-chart-field";
    const s = document.createElement("span");
    s.textContent = label;
    l.append(s, input);
    return l;
  };
  const nameIn = document.createElement("input");
  nameIn.className = "docxedit-name-input";
  const optsIn = document.createElement("textarea");
  optsIn.className = "docxedit-name-input rdoc-field-opts";
  optsIn.rows = 4;
  const defIn = document.createElement("input");
  defIn.className = "docxedit-name-input";
  const fmtIn = document.createElement("input");
  fmtIn.className = "docxedit-name-input";
  const chkIn = document.createElement("input");
  chkIn.type = "checkbox";
  const nameRow = row(t("fieldName"), nameIn), optsRow = row(t("fieldOptions"), optsIn), defRow = row(t("fieldDefault"), defIn), fmtRow = row(t("fieldFormat"), fmtIn);
  const chkRow = document.createElement("label");
  chkRow.className = "docxedit-pagesetup-check";
  const chkText = document.createElement("span");
  chkText.textContent = t("fieldCheckedDefault");
  chkRow.append(chkIn, chkText);
  const apply = document.createElement("button");
  apply.type = "button";
  apply.className = "docxedit-menu-item docxedit-dialog-primary";
  apply.textContent = t("apply");
  props.append(nameRow, optsRow, defRow, fmtRow, chkRow, apply);
  const fillProps = () => {
    if (!field) return;
    const f = fieldOf(field);
    nameIn.value = f.name;
    optsIn.value = f.options.join("\n");
    defIn.value = f.kind === "checkbox" ? "" : f.def;
    fmtIn.value = f.format;
    chkIn.checked = f.kind === "checkbox" ? f.def === "1" : false;
    optsRow.hidden = f.kind !== "dropdown" && f.kind !== "combo";
    defRow.hidden = f.kind !== "text";
    fmtRow.hidden = f.kind !== "date";
    chkRow.hidden = f.kind !== "checkbox";
  };
  apply.addEventListener("click", () => {
    if (!field) return;
    const f = fieldOf(field);
    const patch: Partial<FieldInfo> = { name: nameIn.value.trim() };
    if (f.kind === "dropdown" || f.kind === "combo") {
      patch.options = optsIn.value.split("\n").map((s) => s.trim()).filter(Boolean);
      if (f.kind === "dropdown" && !patch.options.includes(f.value)) patch.value = patch.options[0] ?? "";
    }
    if (f.kind === "text") patch.def = defIn.value;
    if (f.kind === "checkbox") patch.def = chkIn.checked ? "1" : "";
    if (f.kind === "date") {
      patch.format = fmtIn.value.trim();
      if (f.date) patch.value = formatDate(f.date, patch.format, lang());
    }
    setField(field, patch);
    changed(field, "props");
    pops.close(true);
    place();
  });
  pops.add(propsBtn, t("fieldProps"), props, fillProps);

  const syncAria = (el: HTMLElement) => {
    const f = fieldOf(el);
    if (f.kind === "checkbox") { el.setAttribute("role", "checkbox"); el.setAttribute("aria-checked", String(f.checked)); }
    else if (f.kind === "dropdown" || f.kind === "combo" || f.kind === "date") { el.setAttribute("role", "button"); el.setAttribute("aria-haspopup", f.kind === "date" ? "dialog" : "listbox"); }
    if (f.name) el.setAttribute("aria-label", f.name);
  };

  const place = () => {
    if (!field || !field.isConnected) return hide();
    const r = field.getBoundingClientRect(), wr = wrap.getBoundingClientRect();
    bar.style.left = `${Math.max(4, Math.min(r.left - wr.left, wr.width - bar.offsetWidth - 4))}px`;
    const above = r.top - wr.top - bar.offsetHeight - 6;
    bar.style.top = `${above >= 4 ? above : r.bottom - wr.top + 6}px`;
    pops.place();
  };
  const hide = () => {
    pops.close();
    field?.classList.remove("is-selected");
    field = null;
    bar.hidden = true;
  };
  const select = (el: HTMLElement) => {
    if (field !== el) { pops.close(); field?.classList.remove("is-selected"); }
    field = el;
    el.classList.add("is-selected");
    syncAria(el);
    const k = fieldOf(el).kind;
    toggleBtn.hidden = k !== "checkbox";
    listBtn.hidden = k !== "dropdown" && k !== "combo";
    dateBtn.hidden = k !== "date";
    bar.hidden = false;
    place();
  };

  /** Fill a field in place: toggle a checkbox, open a dropdown's list or a date's picker. */
  const activate = (el: HTMLElement) => {
    select(el);
    const k = fieldOf(el).kind;
    if (k === "checkbox") toggle();
    else if (k === "dropdown" || k === "combo") listBtn.click();
    else if (k === "date") dateBtn.click();
  };
  const toggle = () => {
    if (!field) return;
    setField(field, { checked: !fieldOf(field).checked });
    changed(field, "value");
  };
  toggleBtn.addEventListener("click", toggle);
  // Delete the field; the caret goes where it was.
  delBtn.addEventListener("click", () => {
    const el = field;
    if (!el) return;
    const r = document.createRange();
    r.setStartBefore(el);
    r.collapse(true);
    hide();
    el.remove();
    getActiveEl().focus({ preventScroll: true });
    const sel = window.getSelection();
    sel?.removeAllRanges();
    sel?.addRange(r);
    mark();
  });

  const onClick = (e: MouseEvent) => {
    const el = (e.target as Element | null)?.closest?.(".rdoc-field") as HTMLElement | null;
    if (!el || !inDoc(el)) return;
    // A text field is typed into; the others are filled from the bar's controls.
    if ((e.target as Element).closest(".rdoc-field-text")) { select(el); return; }
    e.preventDefault();
    activate(el);
  };
  const onKey = (e: KeyboardEvent) => {
    const island = (e.target as Element | null)?.closest?.(".rdoc-field-text");
    // A text field holds one line.
    if (island && e.key === "Enter") { e.preventDefault(); return; }
    if (island) { const f = island.parentElement; if (isField(f)) queueMicrotask(() => { if (f.isConnected) markFieldDirty(f, "value"); }); }
  };
  const onSel = () => {
    const sel = window.getSelection();
    const n = sel?.rangeCount ? sel.anchorNode : null;
    if (!n || !inDoc(n)) return;
    const el = (n.nodeType === 1 ? n as Element : n.parentElement)?.closest(".rdoc-field") as HTMLElement | null;
    if (el) { if (el !== field) select(el); }
    else if (field && !bar.contains(document.activeElement) && !pops.contains(document.activeElement)) hide();
  };
  for (const r of regions) {
    r.addEventListener("click", onClick);
    r.addEventListener("keydown", onKey);
  }
  document.addEventListener("selectionchange", onSel);
  const onScroll = () => { if (field) place(); };
  wrap.addEventListener("scroll", onScroll, true);

  /** Insert a new field at the caret and select it. */
  const insert = (kind: FieldKind) => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !inDoc(sel.anchorNode)) return;
    const range = sel.getRangeAt(0).cloneRange();
    getActiveEl().focus({ preventScroll: true });
    range.deleteContents();
    const el = newFieldEl(kind);
    range.insertNode(el);
    range.setStartAfter(el);
    range.collapse(true);
    sel.removeAllRanges();
    sel.addRange(range);
    mark();
    select(el);
  };

  const teardown = () => {
    for (const r of regions) {
      r.removeEventListener("click", onClick);
      r.removeEventListener("keydown", onKey);
    }
    document.removeEventListener("selectionchange", onSel);
    wrap.removeEventListener("scroll", onScroll, true);
    pops.teardown();
    bar.remove();
  };
  return { insert, select, activate, teardown };
}
