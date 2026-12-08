// Colour split buttons (text colour, highlight, paragraph shading), as in Word and LibreOffice:
// the icon part applies the current colour, shown in a bar under it; the arrow opens the colour
// list, with "no colour" first. Picking a colour applies it and makes it the current one.
import { t } from "../../i18n";
import { colorChooser, fitX } from "../popover";
import { caret } from "./icons";

/** A current colour shared by every split button of one kind (toolbar and floating bar). */
export interface ColorSlot {
  value: string | null;
  set(v: string | null): void;
  on(fn: (v: string | null) => void): void;
}

export function colorSlot(initial: string | null): ColorSlot {
  const fns: ((v: string | null) => void)[] = [];
  const slot: ColorSlot = {
    value: initial,
    set(v) { slot.value = v; for (const f of fns) f(v); },
    on(fn) { fns.push(fn); fn(slot.value); },
  };
  return slot;
}

/** Word's named highlight colours (they round-trip as w:highlight), bright row then dark row. */
export const hiliteColors = (): [string, string?][] => [
  ["#ffff00", t("hlYellow")], ["#00ff00", t("hlGreen")], ["#00ffff", t("hlCyan")], ["#ff00ff", t("hlMagenta")], ["#0000ff", t("hlBlue")], ["#ff0000", t("hlRed")],
  ["#808000"], ["#008000"], ["#008080"], ["#800080"], ["#000080"], ["#800000"],
  ["#c0c0c0"], ["#808080"], ["#000000"], ["#ffffff"],
];

/** Light tints that keep black text readable, then stronger accents. */
export const shadeColors = (): [string, string?][] => [
  ["#fff2a8"], ["#e2efda"], ["#ddebf7"], ["#fce4d6"], ["#f8dbe8"], ["#e6e0ec"],
  ["#f2f2f2"], ["#d9d9d9"], ["#ffc000"], ["#70ad47"], ["#5b9bd5"], ["#ed7d31"],
];

export interface ColorSplitOptions {
  icon: string;
  label: string;
  /** Accessible name of the arrow part. */
  arrowLabel: string;
  noneLabel: string;
  otherLabel: string;
  /** Swatches as [hex, name]; the chooser's defaults when absent. */
  colors?: [string, string?][];
  slot: ColorSlot;
  /** The positioned element the menu lives in (the editor wrap, or a floating bar). */
  host: HTMLElement;
  /** Keep the menu inside the visible part of `host` (the editor wrap). */
  fit?: boolean;
  apply: (c: string | null) => void;
  /** Called before the menu opens (save the editor selection). */
  onOpen?: () => void;
  /** Called before a colour picked in the menu is applied (restore the editor selection). */
  beforePick?: () => void;
  /** Extra class for both buttons (a floating bar's own button look). */
  btnClass?: string;
}

export function colorSplit(o: ColorSplitOptions) {
  const el = document.createElement("span");
  el.className = "rdoc-csplit";
  el.setAttribute("role", "group");
  el.setAttribute("aria-label", o.label);
  const mk = (cls: string, html: string, label: string): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = `${cls}${o.btnClass ? ` ${o.btnClass}` : ""}`;
    b.innerHTML = html;
    b.title = label;
    b.setAttribute("aria-label", label);
    b.addEventListener("mousedown", (e) => e.preventDefault()); // keep the editor selection
    return b;
  };
  const main = mk("rdoc-csplit-main rdoc-color-btn", `${o.icon}<span class="rdoc-colorbar"></span>`, o.label);
  const arrow = mk("rdoc-csplit-arrow", caret, o.arrowLabel);
  arrow.setAttribute("aria-haspopup", "dialog");
  arrow.setAttribute("aria-expanded", "false");
  el.append(main, arrow);

  const menu = document.createElement("div");
  menu.className = "rdoc-pop rdoc-csplit-menu";
  menu.setAttribute("role", "dialog");
  menu.setAttribute("aria-label", o.label);
  menu.hidden = true;
  const chooser = colorChooser({
    noneLabel: o.noneLabel, otherLabel: o.otherLabel, colors: o.colors, noneRow: true,
    onPick: (c) => {
      const fromOther = document.activeElement === other; // its native picker may still be open
      o.slot.set(c);
      o.beforePick?.();
      o.apply(c);
      if (!fromOther) close();
    },
  });
  const other = chooser.el.querySelector<HTMLInputElement>("input[type=color]");
  other?.addEventListener("change", () => close());
  menu.appendChild(chooser.el);
  o.host.appendChild(menu);

  const bar = main.querySelector<HTMLElement>(".rdoc-colorbar")!;
  o.slot.on((v) => {
    bar.style.background = v ?? "";
    main.classList.toggle("is-none", v === null);
  });

  const close = (focusArrow = false): void => {
    if (menu.hidden) return;
    menu.hidden = true;
    arrow.setAttribute("aria-expanded", "false");
    if (focusArrow) arrow.focus();
  };
  const open = (keyboard: boolean): void => {
    o.onOpen?.();
    chooser.set(o.slot.value);
    menu.hidden = false;
    arrow.setAttribute("aria-expanded", "true");
    const hr = o.host.getBoundingClientRect(), r = el.getBoundingClientRect();
    menu.style.top = `${r.bottom - hr.top + 2}px`;
    if (o.fit) fitX(menu, o.host, r.left - hr.left);
    else menu.style.left = `${r.left - hr.left}px`;
    if (keyboard) menu.querySelector<HTMLElement>("button")?.focus();
  };
  main.addEventListener("click", () => { close(); o.apply(o.slot.value); });
  arrow.addEventListener("click", (e) => {
    e.stopPropagation();
    if (menu.hidden) open(e.detail === 0);
    else close();
  });
  arrow.addEventListener("keydown", (e) => {
    if (e.key === "ArrowDown" && menu.hidden) { e.preventDefault(); open(true); }
  });
  menu.addEventListener("keydown", (e) => {
    const items = Array.from(menu.querySelectorAll<HTMLElement>("button, input"));
    const i = items.indexOf(document.activeElement as HTMLElement);
    if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); close(true); }
    else if (["ArrowRight", "ArrowDown", "ArrowLeft", "ArrowUp"].includes(e.key)) {
      e.preventDefault();
      const step = e.key === "ArrowRight" || e.key === "ArrowDown" ? 1 : items.length - 1;
      items[(Math.max(i, 0) + step) % items.length]?.focus();
    }
  });
  const onDown = (e: PointerEvent): void => {
    const tg = e.target as Node;
    if (!menu.hidden && !menu.contains(tg) && !el.contains(tg)) close();
  };
  document.addEventListener("pointerdown", onDown, true);
  const teardown = (): void => {
    document.removeEventListener("pointerdown", onDown, true);
    menu.remove();
  };
  return { el, main, arrow, menu, close, teardown };
}
