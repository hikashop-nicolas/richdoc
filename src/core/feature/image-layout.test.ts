import { describe, expect, it } from "vitest";
import { setupImageLayout } from "./image-layout";

function mount() {
  document.body.innerHTML = `<div id="wrap"><div id="scroll"><div id="doc"><p><img id="i" data-rdoc-wrap="square"> text</p></div></div></div>`;
  const doc = document.getElementById("doc")!;
  const img = document.getElementById("i") as HTMLImageElement;
  const layout = setupImageLayout({ wrap: document.getElementById("wrap")!, doc, scroll: document.getElementById("scroll")!, mark: () => {}, getZoom: () => 1, reposition: () => {} });
  layout.onSelect(img);
  const fire = (type: string, x: number) => img.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, clientX: x, clientY: 0, pointerId: 1 }));
  const ghosts = () => document.querySelectorAll(".rdoc-float-ghost").length;
  return { img, layout, fire, ghosts };
}

describe("dragging a wrapped picture", () => {
  it("removes its outline when the browser cancels the drag, and drops nothing", () => {
    const { img, fire, ghosts } = mount();
    const para = img.parentElement;
    fire("pointerdown", 0);
    fire("pointermove", 20);
    expect(ghosts()).toBe(1);
    fire("pointercancel", 20);
    expect(ghosts()).toBe(0);
    expect(img.parentElement).toBe(para);
    fire("pointerdown", 0); // a later drag starts afresh
    fire("pointermove", 20);
    fire("pointercancel", 20);
    expect(ghosts()).toBe(0);
  });

  it("removes the outline of a drag still running when the editor closes", () => {
    const { layout, fire, ghosts } = mount();
    fire("pointerdown", 0);
    fire("pointermove", 20);
    layout.teardown();
    expect(ghosts()).toBe(0);
  });
});
