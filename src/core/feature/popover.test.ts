import { describe, expect, it } from "vitest";
import { fitX } from "./popover";

const rect = (left: number, width: number) => ({ x: left, y: 0, left, top: 0, right: left + width, bottom: 0, width, height: 0, toJSON() {} }) as DOMRect;

describe("floating bar placement", () => {
  it("keeps a bar inside a phone's viewport when the editor is wider than it", () => {
    const wrap = document.createElement("div");
    const bar = document.createElement("div");
    wrap.getBoundingClientRect = () => rect(0, 900); // the editor overflows a 375px screen
    Object.defineProperty(bar, "offsetWidth", { get: () => Math.min(500, parseFloat(bar.style.maxWidth) || 500) });
    const iw = window.innerWidth;
    Object.defineProperty(window, "innerWidth", { value: 375, configurable: true });
    try {
      fitX(bar, wrap, 300);
      expect(bar.style.maxWidth).toBe("367px"); // narrowed: it wraps instead of running off
      expect(parseFloat(bar.style.left)).toBe(4);
      fitX(bar, wrap, 0);
      expect(parseFloat(bar.style.left)).toBe(4);
      // Scrolled sideways: the visible part starts further in.
      wrap.getBoundingClientRect = () => rect(-200, 900);
      fitX(bar, wrap, 0);
      expect(parseFloat(bar.style.left)).toBe(204);
    } finally {
      Object.defineProperty(window, "innerWidth", { value: iw, configurable: true });
    }
  });
});
