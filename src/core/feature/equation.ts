// Equation editor: insert and edit math, authored as LaTeX and stored as MathML (which the browser
// renders natively). LaTeX -> MathML uses temml, lazy-loaded only when the dialog opens. The MathML is
// the in-document representation; the docx adapter converts it to/from OMML. An equation is a single
// non-editable inline span: <span class="docx-eq" data-rdoc-eq data-latex="...">{<math>…</math>}</span>.
// Insert / edit / delete go through execCommand so they join the native undo stack and dirty tracking.
import { t } from "../i18n";
import { makeDialogAccessible } from "./dialog-a11y";
import { mathmlToLatex } from "./mathml-latex";

export interface EquationDeps {
  doc: HTMLElement; // the editable body
  wrap: HTMLElement; // chrome the dialog overlays
  mark: () => void; // flag dirty + schedule reflow after a DOM edit
  captureSel: () => void;
  restoreSel: () => void;
  /** Where equations are edited and inserted: the body, header/footer copies, notes. */
  inHost?: (el: HTMLElement) => boolean;
  /** The format keeps an equation on its own line (docx oMathPara, odt MathML display). */
  display?: boolean;
}

/** The palette: structures first (the selection goes in the first box), then symbols. */
const STRUCTS: [string, string, string][] = [
  ["a/b", "\\frac{}{}", "eqFraction"], ["x²", "^{}", "eqSuperscript"], ["xᵢ", "_{}", "eqSubscript"],
  ["√x", "\\sqrt{}", "eqRoot"], ["ⁿ√x", "\\sqrt[]{}", "eqNthRoot"], ["∑", "\\sum_{i=1}^{n} ", "eqSum"],
  ["∫", "\\int_{a}^{b} ", "eqIntegral"], ["lim", "\\lim_{x \\to \\infty} ", "eqLimit"], ["( )", "\\left( {} \\right)", "eqBrackets"],
  ["[ ]", "\\begin{pmatrix} {} & b \\\\ c & d \\end{pmatrix}", "eqMatrix"],
];
const SYMBOLS: [string, string][] = [
  ["α", "\\alpha"], ["β", "\\beta"], ["γ", "\\gamma"], ["δ", "\\delta"], ["θ", "\\theta"], ["λ", "\\lambda"], ["μ", "\\mu"], ["π", "\\pi"],
  ["σ", "\\sigma"], ["φ", "\\phi"], ["ω", "\\omega"], ["Δ", "\\Delta"], ["Σ", "\\Sigma"], ["Ω", "\\Omega"],
  ["±", "\\pm"], ["×", "\\times"], ["÷", "\\div"], ["·", "\\cdot"], ["≤", "\\le"], ["≥", "\\ge"], ["≠", "\\ne"], ["≈", "\\approx"],
  ["∞", "\\infty"], ["→", "\\to"], ["∈", "\\in"], ["∂", "\\partial"], ["∇", "\\nabla"],
];

type Temml = { renderToString(latex: string, opts?: { xml?: boolean; displayMode?: boolean; throwOnError?: boolean }): string };
let temmlMod: Temml | null = null;
const loadTemml = async (): Promise<Temml> => {
  if (!temmlMod) {
    // temml's export shape varies through bundlers (namespace / default / nested default); pick the
    // level that actually exposes renderToString.
    const mod = (await import("temml")) as unknown as Record<string, unknown>;
    const cands = [mod, mod.default, (mod.default as Record<string, unknown> | undefined)?.default];
    const found = cands.find((c) => c && typeof (c as Partial<Temml>).renderToString === "function") as Temml | undefined;
    if (!found) throw new Error("temml: renderToString not found");
    temmlMod = found;
  }
  return temmlMod;
};
const toMathml = (temml: Temml, latex: string, displayMode = false): string => temml.renderToString(latex, { xml: true, displayMode, throwOnError: false });

export function setupEquation(deps: EquationDeps) {
  const { doc, wrap, mark, captureSel, restoreSel } = deps;
  const inHost = deps.inHost ?? ((el: HTMLElement) => doc.contains(el));

  const overlay = document.createElement("div");
  overlay.className = "docxedit-dialog-overlay";
  overlay.hidden = true;
  const panel = document.createElement("div");
  panel.className = "docxedit-dialog docxedit-eq";
  const title = document.createElement("div");
  title.className = "docxedit-dialog-title";
  title.textContent = t("insertEquation");
  const input = document.createElement("textarea");
  input.className = "docxedit-eq-input";
  input.rows = 2;
  input.placeholder = "x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}";
  input.spellcheck = false;
  const preview = document.createElement("div");
  preview.className = "docxedit-eq-preview";
  const actions = document.createElement("div");
  actions.className = "docxedit-dialog-row docxedit-dialog-actions";
  const cancelBtn = document.createElement("button");
  cancelBtn.type = "button"; cancelBtn.className = "docxedit-menu-item"; cancelBtn.textContent = t("cancel");
  const applyBtn = document.createElement("button");
  applyBtn.type = "button"; applyBtn.className = "docxedit-menu-item docxedit-dialog-primary"; applyBtn.textContent = t("insert");
  actions.append(cancelBtn, applyBtn);
  // Palette: puts LaTeX at the caret in the box, around the selected text when there is one.
  const palette = document.createElement("div");
  palette.className = "docxedit-eq-palette";
  palette.setAttribute("role", "toolbar");
  palette.setAttribute("aria-label", t("eqPalette"));
  const put = (snippet: string) => {
    const a = input.selectionStart ?? input.value.length, b = input.selectionEnd ?? a;
    const picked = input.value.slice(a, b);
    const box = snippet.indexOf("{}");
    const text = box >= 0 ? snippet.slice(0, box + 1) + picked + snippet.slice(box + 1) : snippet + (/[a-z]$/i.test(snippet) ? " " : "");
    input.setRangeText(text, a, b, "end");
    // The caret lands in the first empty box when nothing was selected.
    if (box >= 0 && !picked) input.setSelectionRange(a + box + 1, a + box + 1);
    input.focus();
    input.dispatchEvent(new Event("input"));
  };
  const palBtn = (label: string, snippet: string, name: string) => {
    const pb = document.createElement("button");
    pb.type = "button";
    pb.className = "docxedit-eq-pal";
    pb.textContent = label;
    pb.title = name;
    pb.setAttribute("aria-label", name);
    pb.addEventListener("mousedown", (e) => e.preventDefault()); // keep the box's caret
    pb.addEventListener("click", () => put(snippet));
    return pb;
  };
  for (const [label, snippet, key] of STRUCTS) palette.appendChild(palBtn(label, snippet, t(key)));
  const palSep = document.createElement("span");
  palSep.className = "docxedit-eq-palsep";
  palette.appendChild(palSep);
  for (const [label, cmd] of SYMBOLS) palette.appendChild(palBtn(label, cmd, `${label} ${cmd}`));
  // On its own line (a display equation) or in the text.
  const displayRow = document.createElement("label");
  displayRow.className = "docxedit-dialog-row docxedit-eq-display";
  const displayBox = document.createElement("input");
  displayBox.type = "checkbox";
  displayRow.append(displayBox, document.createTextNode(` ${t("eqDisplay")}`));
  displayRow.hidden = !deps.display;
  panel.append(title, palette, input, preview, displayRow, actions);
  overlay.appendChild(panel);
  wrap.appendChild(overlay);
  makeDialogAccessible(overlay);

  let editing: HTMLElement | null = null; // the equation being edited, or null for a fresh insert
  let opened = ""; // its LaTeX when the dialog opened: applied unchanged, the equation is left as it was
  let openedDisplay = false;
  const close = (): void => { overlay.hidden = true; editing = null; };

  // Render the current LaTeX into the preview (a temml error renders inline in red).
  let previewTimer = 0;
  const renderPreview = async (): Promise<void> => {
    const latex = input.value.trim();
    if (!latex) { preview.replaceChildren(); return; }
    try { preview.innerHTML = toMathml(await loadTemml(), latex, displayBox.checked); } catch { preview.textContent = "…"; }
  };
  input.addEventListener("input", () => { window.clearTimeout(previewTimer); previewTimer = window.setTimeout(renderPreview, 150); });

  const open = (target?: HTMLElement): void => {
    captureSel();
    editing = target ?? null;
    // An authored equation keeps its LaTeX; an imported one (no data-latex) recovers it from the MathML.
    const math = target?.querySelector("math");
    input.value = target?.getAttribute("data-latex") || (math ? mathmlToLatex(math) : "");
    opened = input.value.trim();
    displayBox.checked = openedDisplay = math?.getAttribute("display") === "block";
    title.textContent = t(target ? "editEquation" : "insertEquation");
    applyBtn.textContent = t(target ? "apply" : "insert");
    void renderPreview();
    overlay.hidden = false;
    input.focus();
  };

  const mkSpan = (latex: string, mathml: string): HTMLElement => {
    const span = document.createElement("span");
    span.className = "docx-eq";
    span.setAttribute("data-rdoc-eq", "");
    span.setAttribute("data-latex", latex);
    span.setAttribute("contenteditable", "false");
    span.innerHTML = mathml; // a fresh equation has no original OMML, so the writer rebuilds it from MathML
    return span;
  };
  // A header/footer copy or a note saves itself on input; the body is marked directly.
  const changed = (host: Element | null) => {
    const h = host?.closest(".docxedit-hf-clone, .docxedit-note");
    if (h) h.dispatchEvent(new Event("input", { bubbles: true }));
    mark();
  };
  displayBox.addEventListener("change", () => void renderPreview());
  const apply = async (): Promise<void> => {
    const latex = input.value.trim();
    const target = editing;
    const display = !displayRow.hidden && displayBox.checked;
    close();
    if (target && !latex) { const host = target.parentElement; target.remove(); changed(host); return; } // cleared: remove the equation
    if (!latex) return;
    if (target && latex === opened) {
      if (display === openedDisplay) return; // untouched: the stored equation stays byte for byte
      target.querySelector("math")?.setAttribute("display", display ? "block" : "inline"); // only its placement changed
      changed(target);
      return;
    }
    let mathml: string;
    try { mathml = toMathml(await loadTemml(), latex, display); } catch { return; }
    const span = mkSpan(latex, mathml);
    if (target) { target.replaceWith(span); changed(span); return; }
    // Insert at the saved caret via a Range (execCommand misplaces a non-editable inline span,
    // dropping it outside the paragraph); this matches how bookmarks / captions are inserted.
    restoreSel();
    const sel = window.getSelection();
    const range = sel && sel.rangeCount ? sel.getRangeAt(0) : null;
    const cont = range && (range.startContainer.nodeType === 3 ? range.startContainer.parentElement : (range.startContainer as HTMLElement));
    if (range && cont && inHost(cont)) { range.collapse(false); range.insertNode(span); range.setStartAfter(span); range.collapse(true); }
    else { (doc.querySelector("p,h1,h2,h3,li") ?? doc).appendChild(span); } // no caret: append to the first block
    changed(span);
  };

  cancelBtn.addEventListener("click", close);
  applyBtn.addEventListener("click", () => void apply());
  overlay.addEventListener("mousedown", (e) => { if (e.target === overlay) close(); });
  input.addEventListener("keydown", (e) => {
    if (e.key === "Escape") { e.preventDefault(); close(); }
    else if (e.key === "Enter" && (e.metaKey || e.ctrlKey)) { e.preventDefault(); void apply(); }
  });
  // Click an existing equation to edit it: in the body, a header or footer, or a note.
  const onClick = (e: MouseEvent) => {
    const eq = (e.target as HTMLElement).closest?.(".docx-eq") as HTMLElement | null;
    if (eq && !overlay.contains(eq) && inHost(eq)) { e.preventDefault(); open(eq); }
  };
  wrap.addEventListener("click", onClick);

  return {
    openDialog: () => open(),
    teardown(): void { wrap.removeEventListener("click", onClick); overlay.remove(); },
  };
}
