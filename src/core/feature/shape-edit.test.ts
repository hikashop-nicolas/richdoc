import { describe, expect, it } from "vitest";
import { setupShapeEdit } from "./shape-edit";

async function mount(shapeHtml: string) {
  document.body.innerHTML = `<div id="w"><div id="doc" class="docxedit-doc" contenteditable="true"><p>Text.${shapeHtml}</p></div></div>`;
  const wrap = document.getElementById("w")!, doc = document.getElementById("doc")!;
  let marks = 0;
  const ed = setupShapeEdit({ wrap, regions: [doc], mark: () => { marks++; }, getActiveEl: () => doc });
  const shape = doc.querySelector<HTMLElement>(".docx-shape")!;
  ed.select(shape);
  await new Promise((r) => requestAnimationFrame(r)); // the bar and handles are placed on the next frame
  const handle = (d: string) => wrap.querySelector<HTMLElement>(`.rdoc-shape-resize-${d}`)!;
  const box = shape.querySelector<HTMLElement>(".docx-shape-box")!;
  return { ed, shape, box, handle, marks: () => marks };
}
const FLOAT = '<span class="docx-shape" contenteditable="false" data-shape-wrap="front" data-shape-relh="margin" data-shape-relv="para" data-shape-x="50" data-shape-y="20" style="left:50px;top:20px"><span class="docx-shape-box" style="width:100px;height:60px;background-color:#ff0000"></span></span>';
const pull = (h: HTMLElement, dx: number, dy: number, shiftKey = false) => {
  h.dispatchEvent(new MouseEvent("pointerdown", { bubbles: true, button: 0, clientX: 100, clientY: 100 }));
  h.dispatchEvent(new MouseEvent("pointermove", { bubbles: true, clientX: 100 + dx, clientY: 100 + dy, shiftKey }));
  h.dispatchEvent(new MouseEvent("pointerup", { bubbles: true, clientX: 100 + dx, clientY: 100 + dy }));
};

describe("shape resize handles", () => {
  it("shows eight handles on a floating shape and sizes it from a corner", async () => {
    const { shape, box, handle, marks } = await mount(FLOAT);
    expect(["nw", "n", "ne", "e", "se", "s", "sw", "w"].map((d) => handle(d).hidden)).toEqual(new Array(8).fill(false));
    pull(handle("se"), 40, 20);
    expect([box.style.width, box.style.height]).toEqual(["140px", "80px"]);
    expect(shape.getAttribute("data-shape-dirty")).toContain("look");
    expect(marks()).toBeGreaterThan(0);
  });

  it("keeps the opposite corner in place when pulled from the top left", async () => {
    const { shape, box, handle } = await mount(FLOAT);
    pull(handle("nw"), -10, -20);
    expect([box.style.width, box.style.height]).toEqual(["110px", "80px"]);
    expect([shape.style.left, shape.style.top]).toEqual(["40px", "0px"]);
    expect(shape.getAttribute("data-shape-dirty")).toMatch(/pos/);
  });

  it("keeps the proportions on a corner with Shift", async () => {
    const { box, handle } = await mount(FLOAT);
    pull(handle("se"), 100, 0, true);
    expect([box.style.width, box.style.height]).toEqual(["200px", "120px"]);
  });

  it("grows a shape in the text flow right and down only, and sizes it from the keyboard", async () => {
    const { box, handle } = await mount(FLOAT.replace('data-shape-wrap="front"', 'data-shape-wrap="square"'));
    expect(["nw", "n", "ne", "e", "se", "s", "sw", "w"].filter((d) => !handle(d).hidden)).toEqual(["e", "se", "s"]);
    handle("e").dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", shiftKey: true, bubbles: true }));
    expect(box.style.width).toBe("110px");
  });

  it("offers no handles on a turned shape", async () => {
    const { handle } = await mount(FLOAT.replace("background-color:#ff0000", "background-color:#ff0000;transform:rotate(30deg)"));
    expect(["nw", "se"].map((d) => handle(d).hidden)).toEqual([true, true]);
  });
});
