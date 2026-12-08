import { describe, expect, it, vi } from "vitest";
import { colorSlot, colorSplit } from "./color-split";

function make() {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const apply = vi.fn();
  const slot = colorSlot("#ffff00");
  const sp = colorSplit({
    icon: "<svg></svg>", label: "Highlight", arrowLabel: "Highlight: choose colour", noneLabel: "No colour", otherLabel: "Other colour",
    colors: [["#ffff00", "Yellow"], ["#00ff00", "Green"]], slot, host, apply,
  });
  host.appendChild(sp.el);
  return { host, apply, slot, sp };
}

describe("colour split button", () => {
  it("names both parts and applies the current colour from the icon part", () => {
    const { apply, sp } = make();
    expect(sp.el.getAttribute("role")).toBe("group");
    expect(sp.main.getAttribute("aria-label")).toBe("Highlight");
    expect(sp.arrow.getAttribute("aria-label")).toBe("Highlight: choose colour");
    expect(sp.arrow.getAttribute("aria-haspopup")).toBe("dialog");
    expect((sp.main.querySelector(".rdoc-colorbar") as HTMLElement).style.background).toBeTruthy();
    sp.main.click();
    expect(apply).toHaveBeenCalledWith("#ffff00");
  });

  it("lists 'No colour' first; picking it removes and becomes the current colour", () => {
    const { apply, slot, sp } = make();
    sp.arrow.click();
    expect(sp.menu.hidden).toBe(false);
    expect(sp.arrow.getAttribute("aria-expanded")).toBe("true");
    const first = sp.menu.querySelector("button")!;
    expect(first.textContent).toBe("No colour");
    first.click();
    expect(apply).toHaveBeenLastCalledWith(null);
    expect(slot.value).toBeNull();
    expect(sp.menu.hidden).toBe(true);
    expect(sp.main.classList.contains("is-none")).toBe(true);
  });

  it("picks a swatch, and opens / closes from the keyboard", () => {
    const { apply, slot, sp } = make();
    sp.arrow.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
    expect(document.activeElement?.textContent).toBe("No colour");
    (document.activeElement as HTMLElement).dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
    expect(document.activeElement?.getAttribute("aria-label")).toBe("Yellow");
    (document.activeElement as HTMLElement).dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(sp.menu.hidden).toBe(true);
    expect(document.activeElement).toBe(sp.arrow);
    sp.arrow.click();
    sp.menu.querySelector<HTMLElement>('[aria-label="Green"]')!.click();
    expect(apply).toHaveBeenLastCalledWith("#00ff00");
    expect(slot.value).toBe("#00ff00");
  });
});
