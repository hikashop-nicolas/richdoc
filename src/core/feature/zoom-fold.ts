// A zoom slider that becomes a button in a narrow bar: the button opens the same slider, upright, above it.
// The same file lives in omnitext, richdoc and scoredit.

const ICON =
  '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/><path d="M8 11h6"/><path d="M11 8v6"/></svg>';
/** Shorter than this, a slider in the bar is too fiddly to drag. */
const MIN_SLIDER = 60;
const UPRIGHT = "writing-mode:vertical-lr;direction:rtl;width:28px;height:150px;min-width:0;max-width:none;flex:none;margin:0;touch-action:none";

export interface ZoomFoldOptions {
  /** The bar that must not overflow; the slider is one of its descendants. */
  row: HTMLElement;
  slider: HTMLInputElement;
  /** The bar's own class for icon buttons. */
  buttonClass: string;
  /** What else may go when even the button is not enough. */
  drop?: HTMLElement[];
  /** Parts of the bar whose width changes on their own. */
  watch?: HTMLElement[];
  /** The bar can wrap: keep the slider on the second row when the button would not save a row. */
  wraps?: boolean;
  /** Says whether the bar fits, when its width alone does not tell. */
  fits?: () => boolean;
}

export interface ZoomFold {
  button: HTMLButtonElement;
  layout(): void;
  dispose(): void;
}

export function foldZoom(o: ZoomFoldOptions): ZoomFold {
  const { row, slider, drop = [], watch = [] } = o;
  const doc = row.ownerDocument;
  const label = slider.getAttribute("aria-label") || slider.title;
  const button = doc.createElement("button");
  button.type = "button";
  button.className = o.buttonClass;
  button.title = label;
  button.setAttribute("aria-label", label);
  button.setAttribute("aria-expanded", "false");
  button.innerHTML = ICON;
  button.style.display = "none";
  const pop = doc.createElement("div");
  pop.className = "zoomfold-pop";
  pop.hidden = true;
  slider.after(button, pop);

  const place = (): void => {
    const bar = getComputedStyle(row);
    let ground: HTMLElement | null = row;
    while (ground && /^(transparent|rgba\(0, 0, 0, 0\))$/.test(getComputedStyle(ground).backgroundColor)) ground = ground.parentElement;
    pop.style.cssText =
      `position:fixed;z-index:50;box-sizing:border-box;padding:10px 8px;display:flex;border-radius:10px;border:1px solid color-mix(in srgb, ${bar.color} 25%, transparent);` +
      `background:${ground ? getComputedStyle(ground).backgroundColor : "Canvas"};box-shadow:0 4px 16px rgba(0,0,0,.3);left:0;top:0`;
    const b = button.getBoundingClientRect();
    const p = pop.getBoundingClientRect(); // where 0,0 is, should an ancestor be the reference
    const left = Math.max(4, Math.min(b.left + (b.width - p.width) / 2, doc.documentElement.clientWidth - p.width - 4));
    pop.style.left = `${left - p.left}px`;
    pop.style.top = `${Math.max(4, b.top - p.height - 6) - p.top}px`;
  };
  const outside = (e: Event): void => {
    if (!pop.contains(e.target as Node) && !button.contains(e.target as Node)) show(false);
  };
  const onKey = (e: KeyboardEvent): void => {
    if (e.key !== "Escape") return;
    e.preventDefault();
    e.stopPropagation();
    show(false);
    button.focus();
  };
  const show = (on: boolean): void => {
    if (on === !pop.hidden) return;
    pop.hidden = !on;
    button.setAttribute("aria-expanded", String(on));
    if (on) {
      place();
      doc.defaultView?.addEventListener("resize", place);
      doc.addEventListener("pointerdown", outside, true);
      doc.addEventListener("keydown", onKey, true);
    } else {
      pop.style.display = "none";
      doc.defaultView?.removeEventListener("resize", place);
      doc.removeEventListener("pointerdown", outside, true);
      doc.removeEventListener("keydown", onKey, true);
    }
  };
  button.addEventListener("mousedown", (e) => e.preventDefault()); // the text keeps its caret and keyboard
  button.addEventListener("click", (e) => {
    show(pop.hidden !== false);
    if (e.detail === 0 && !pop.hidden) slider.focus(); // pressed from the keyboard
  });

  const own = slider.style.cssText;
  const fold = (on: boolean): void => {
    button.style.display = on ? "" : "none";
    if (on === (slider.parentNode === pop)) return;
    if (on) pop.append(slider);
    else button.before(slider);
    slider.style.cssText = on ? UPRIGHT : own;
  };
  const fits = o.fits ?? ((): boolean => row.scrollWidth <= row.clientWidth + 1);
  // A wrapped bar holds its first and last shown items on different rows.
  const oneRow = (): boolean => {
    const first = row.firstElementChild?.getBoundingClientRect();
    const last = (button.style.display ? slider : button).getBoundingClientRect();
    return !first || last.top < first.bottom;
  };
  const good = (): boolean => (o.wraps ? oneRow() : fits() && (button.style.display === "" || slider.offsetWidth >= MIN_SLIDER));

  const layout = (): void => {
    if (!row.clientWidth) return;
    show(false);
    for (const e of drop) e.style.display = "";
    fold(false);
    if (good()) return;
    fold(true);
    if (o.wraps && !oneRow()) return fold(false);
    for (const e of drop) {
      if (fits()) return;
      e.style.display = "none";
    }
  };
  let seen = "";
  let frame = 0;
  const observer = typeof ResizeObserver === "undefined" ? null : new ResizeObserver(() => {
    const widths = [row.clientWidth, ...watch.map((e) => e.offsetWidth)].join();
    if (widths === seen) return; // only the height changed, or the layout itself moved things
    seen = widths;
    frame = requestAnimationFrame(layout); // not inside the observer: it changes what is observed
  });
  for (const e of [row, ...watch]) observer?.observe(e);

  return {
    button,
    layout,
    dispose() {
      observer?.disconnect();
      cancelAnimationFrame(frame);
      show(false);
    },
  };
}
