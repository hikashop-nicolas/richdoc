// Floating toolbars hold icon buttons; one with several settings opens a small panel just above
// the toolbar (below it when there is no room). One panel is open at a time; Escape or a press
// elsewhere closes it, and its button reports it as an expanded dialog.

export interface Popovers {
  /** A button that opens `content` in a panel above `bar`; `onOpen` refreshes it first. */
  add(btn: HTMLButtonElement, label: string, content: HTMLElement, onOpen?: () => void): void;
  close(focusButton?: boolean): void;
  /** Keep the open panel on its button after the toolbar moved. */
  place(): void;
  contains(n: Node | null): boolean;
  teardown(): void;
}

/** The part of `wrap` on screen, in wrap coordinates, with a 4px margin: a wrap wider than a
    phone's viewport must not push a bar past its edge. */
export function visibleSpan(wrap: HTMLElement): { lo: number; hi: number } {
  const wr = wrap.getBoundingClientRect();
  const vv = window.visualViewport;
  const vl = vv ? vv.offsetLeft : 0;
  const vw = vv ? vv.width : window.innerWidth;
  const lo = Math.max(0, vl - wr.left) + 4;
  const hi = Math.min(wr.width || vw, vl + vw - wr.left) - 4;
  return hi - lo > 40 ? { lo, hi } : { lo: 4, hi: Math.max(44, (wr.width || vw) - 4) };
}

/** Put a floating bar or panel at `left` (wrap coordinates) inside the visible span; a bar wider
    than the span is narrowed so it wraps (or scrolls) instead of running off screen. */
export function fitX(el: HTMLElement, wrap: HTMLElement, left: number): void {
  const { lo, hi } = visibleSpan(wrap);
  el.style.maxWidth = `${hi - lo}px`;
  el.style.left = `${Math.max(lo, Math.min(left, hi - el.offsetWidth))}px`;
}

export function setupPopovers(wrap: HTMLElement, bar: HTMLElement): Popovers {
  const panels: { btn: HTMLButtonElement; el: HTMLElement }[] = [];
  let open: { btn: HTMLButtonElement; el: HTMLElement } | null = null;
  const place = () => {
    if (!open) return;
    const wr = wrap.getBoundingClientRect(), br = bar.getBoundingClientRect(), b = open.btn.getBoundingClientRect();
    const el = open.el;
    fitX(el, wrap, b.left - wr.left);
    const above = br.top - wr.top - el.offsetHeight - 6;
    el.style.top = `${above >= 4 ? above : br.bottom - wr.top + 6}px`;
  };
  const close = (focusButton = false) => {
    if (!open) return;
    const { btn, el } = open;
    el.hidden = true;
    btn.setAttribute("aria-expanded", "false");
    btn.classList.remove("is-open");
    open = null;
    if (focusButton) btn.focus();
  };
  const onDown = (e: PointerEvent) => {
    const t = e.target as Node;
    if (open && !open.el.contains(t) && !open.btn.contains(t)) close();
  };
  document.addEventListener("pointerdown", onDown, true);
  return {
    add(btn, label, content, onOpen) {
      const el = document.createElement("div");
      el.className = "rdoc-pop";
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", label);
      el.hidden = true;
      el.appendChild(content);
      el.addEventListener("keydown", (e) => {
        if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); close(true); }
      });
      wrap.appendChild(el);
      panels.push({ btn, el });
      btn.setAttribute("aria-haspopup", "dialog");
      btn.setAttribute("aria-expanded", "false");
      btn.addEventListener("click", (e) => {
        e.stopPropagation();
        if (open?.btn === btn) return close();
        close();
        onOpen?.();
        el.hidden = false;
        btn.setAttribute("aria-expanded", "true");
        btn.classList.add("is-open");
        open = { btn, el };
        place();
        // Keyboard users land on its first control; a pointer keeps the caret where it was.
        if (e.detail === 0) el.querySelector<HTMLElement>("button:not([hidden]), input:not([disabled])")?.focus();
      });
    },
    close,
    place,
    contains: (n) => !!n && panels.some((p) => p.el.contains(n)),
    teardown() {
      document.removeEventListener("pointerdown", onDown, true);
      for (const p of panels) p.el.remove();
    },
  };
}

/** Colours offered as swatches: black, white, then Office's theme accents and greys. */
const SWATCHES = ["#000000", "#ffffff", "#7f7f7f", "#c00000", "#ed7d31", "#ffc000", "#70ad47", "#4472c4", "#5b9bd5", "#7030a0"];

/** A colour chooser: swatches, any other colour, and "none". Returns its element and a setter.
    `colors` replaces the default swatches ([hex, name]); `noneRow` puts "none" first as a labelled row. */
export function colorChooser(opts: { noneLabel: string; otherLabel: string; onPick: (c: string | null) => void; colors?: [string, string?][]; noneRow?: boolean }) {
  const el = document.createElement("div");
  el.className = "rdoc-swatches";
  el.setAttribute("role", "group");
  const cells: HTMLButtonElement[] = [];
  for (const [c, name] of opts.colors ?? SWATCHES.map((c): [string] => [c])) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "rdoc-swatch";
    b.style.background = c;
    b.title = name ?? c;
    b.setAttribute("aria-label", name ?? c);
    b.dataset.color = c;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", () => opts.onPick(c));
    cells.push(b);
    el.appendChild(b);
  }
  const none = document.createElement("button");
  none.type = "button";
  none.className = "rdoc-swatch rdoc-swatch-none";
  none.title = opts.noneLabel;
  none.setAttribute("aria-label", opts.noneLabel);
  none.addEventListener("mousedown", (e) => e.preventDefault());
  none.addEventListener("click", () => opts.onPick(null));
  const other = document.createElement("input");
  other.type = "color";
  other.className = "rdoc-swatch rdoc-swatch-other";
  other.title = opts.otherLabel;
  other.setAttribute("aria-label", opts.otherLabel);
  other.addEventListener("input", () => opts.onPick(other.value));
  if (opts.noneRow) {
    none.className = "docxedit-menu-item rdoc-swatch-nonerow";
    none.removeAttribute("aria-label"); // named by its text
    none.innerHTML = '<span class="rdoc-swatch rdoc-swatch-none" aria-hidden="true"></span>';
    none.append(opts.noneLabel);
    el.prepend(none);
    el.append(other);
  } else el.append(none, other);
  return {
    el,
    set(c: string | null) {
      const hex = c?.toLowerCase() ?? null;
      for (const b of cells) b.setAttribute("aria-pressed", String(b.dataset.color === hex));
      none.setAttribute("aria-pressed", String(hex === null));
      if (hex) other.value = hex;
    },
  };
}

export interface AskOptions {
  label: string;
  value?: string;
  okLabel: string;
  cancelLabel: string;
  /** Screen rectangle to show the panel under (the caret, a button). */
  anchor?: DOMRect | null;
}

/** A small panel asking for one line of text, in place of window.prompt. Resolves with the
    text on OK or Enter, null on Cancel, Escape or a press elsewhere. */
export function askText(wrap: HTMLElement, o: AskOptions): Promise<string | null> {
  return new Promise((resolve) => {
    const el = document.createElement("div");
    el.className = "rdoc-pop rdoc-ask";
    el.setAttribute("role", "dialog");
    el.setAttribute("aria-label", o.label);
    const body = document.createElement("div");
    body.className = "rdoc-pop-body";
    const lab = document.createElement("label");
    lab.className = "rdoc-ask-label";
    lab.textContent = o.label;
    const input = document.createElement("input");
    input.className = "docxedit-name-input";
    input.value = o.value ?? "";
    lab.appendChild(input);
    const row = document.createElement("div");
    row.className = "rdoc-pop-row docxedit-dialog-actions";
    const mk = (text: string, primary: boolean) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = primary ? "docxedit-menu-item docxedit-dialog-primary" : "docxedit-menu-item";
      b.textContent = text;
      return b;
    };
    const cancel = mk(o.cancelLabel, false), ok = mk(o.okLabel, true);
    row.append(cancel, ok);
    body.append(lab, row);
    el.appendChild(body);
    wrap.appendChild(el);
    const done = (v: string | null) => {
      document.removeEventListener("pointerdown", onDown, true);
      el.remove();
      resolve(v);
    };
    const onDown = (e: PointerEvent) => { if (!el.contains(e.target as Node)) done(null); };
    document.addEventListener("pointerdown", onDown, true);
    ok.addEventListener("click", () => done(input.value));
    cancel.addEventListener("click", () => done(null));
    el.addEventListener("keydown", (e) => {
      if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); done(null); }
      else if (e.key === "Enter" && e.target === input) { e.preventDefault(); done(input.value); }
    });
    const wr = wrap.getBoundingClientRect();
    const a = o.anchor && (o.anchor.width || o.anchor.height || o.anchor.top) ? o.anchor : null;
    fitX(el, wrap, a ? a.left - wr.left : 40);
    el.style.top = `${Math.max(4, (a ? a.bottom - wr.top : 40) + 6)}px`;
    input.focus();
    input.select();
  });
}

/** The caret's screen rectangle, or null when there is no selection. */
export function caretRect(): DOMRect | null {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return null;
  const r = sel.getRangeAt(0);
  if (typeof r.getClientRects !== "function") return null; // jsdom
  const rects = r.getClientRects();
  return rects.length ? rects[rects.length - 1]! : r.getBoundingClientRect();
}
