import { describe, expect, it } from "vitest";
import { setupShapeEdit } from "./shape-edit";
import type { ShapeHooks } from "../types";

async function mount(shapeHtml: string, hooks?: ShapeHooks) {
  document.body.innerHTML = `<div id="w"><div id="doc" class="docxedit-doc" contenteditable="true"><p>Text.${shapeHtml}</p></div></div>`;
  const wrap = document.getElementById("w")!, doc = document.getElementById("doc")!;
  let marks = 0;
  const ed = setupShapeEdit({ wrap, regions: [doc], mark: () => { marks++; }, getActiveEl: () => doc, hooks });
  const shape = doc.querySelector<HTMLElement>(".docx-shape")!;
  ed.select(shape);
  await new Promise((r) => requestAnimationFrame(r)); // the bar and handles are placed on the next frame
  const handle = (d: string) => wrap.querySelector<HTMLElement>(`.rdoc-shape-resize-${d}`)!;
  const box = shape.querySelector<HTMLElement>(".docx-shape-box")!;
  return { ed, shape, box, handle, wrap, marks: () => marks };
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

  it("pulls a turned shape along its own axes, its opposite side kept in place", async () => {
    const { shape, box, handle } = await mount(FLOAT.replace("background-color:#ff0000", "background-color:#ff0000;transform:rotate(90deg)"));
    expect(["nw", "se"].map((d) => handle(d).hidden)).toEqual([false, false]);
    // Turned a quarter, its right side faces down: pulling that handle down widens it.
    pull(handle("e"), 0, 20);
    expect([box.style.width, box.style.height]).toEqual(["120px", "60px"]);
    expect([shape.style.left, shape.style.top]).toEqual(["40px", "30px"]);
    expect(shape.getAttribute("data-shape-dirty")).toMatch(/pos/);
  });
});

describe("shape type", () => {
  const typed: string[] = [];
  const hooks: ShapeHooks = {
    gallery: () => [{ group: "Basic", items: [{ id: "star5", label: "Star", icon: "<svg></svg>" }] }],
    retype: (s, id) => { typed.push(id); s.setAttribute("data-shape-prst", id); },
  };
  const typeBtn = (wrap: HTMLElement) => [...wrap.querySelectorAll<HTMLButtonElement>(".docxedit-shapebar button")].find((b) => b.title === "Shape type")!;

  it("offers the gallery's shapes for a drawn shape and turns it into the one picked", async () => {
    const { shape, wrap } = await mount(FLOAT.replace('data-shape-wrap', 'data-shape-prst="rect" data-shape-wrap'), hooks);
    const b = typeBtn(wrap);
    expect(b.hidden).toBe(false);
    b.click();
    const item = wrap.querySelector<HTMLButtonElement>(".rdoc-shape-types .docxedit-shape-gallery-item")!;
    expect(item.title).toBe("Star");
    item.click();
    expect(typed).toEqual(["star5"]);
    expect(shape.getAttribute("data-shape-prst")).toBe("star5");
    expect(shape.getAttribute("data-shape-dirty")).toContain("look");
  });

  it("is not offered for a text box, nor by a format that cannot change types", async () => {
    expect(typeBtn((await mount(FLOAT, hooks)).wrap).hidden).toBe(true);
    expect(typeBtn((await mount(FLOAT.replace('data-shape-wrap', 'data-shape-prst="rect" data-shape-wrap'))).wrap).hidden).toBe(true);
  });

  it("offers a text box, and the gallery for a text box, when the format has text boxes", async () => {
    const withBox: ShapeHooks = { ...hooks, textBox: true };
    const box = FLOAT.replace("></span></span>", '><span class="docx-shape-body" contenteditable="true"><span class="docx-tb-p">Hi</span></span></span></span>');
    const { wrap } = await mount(box, withBox);
    const b = typeBtn(wrap);
    expect(b.hidden).toBe(false);
    b.click();
    const first = wrap.querySelector<HTMLButtonElement>(".rdoc-shape-types .docxedit-shape-gallery-item")!;
    expect(first.title).toBe("Text box");
    first.click();
    expect(typed.at(-1)).toBe("textbox");
  });

  it("offers neither type nor look for a plain box (a frame), only its size and place", async () => {
    const box = FLOAT.replace("data-shape-wrap", 'data-shape-plain="1" data-shape-wrap').replace("></span></span>", '><span class="docx-shape-body" contenteditable="true"><span class="docx-tb-p">Hi</span></span></span></span>');
    const { wrap } = await mount(box, { ...hooks, textBox: true });
    expect(typeBtn(wrap).hidden).toBe(true);
    const fill = [...wrap.querySelectorAll<HTMLButtonElement>(".docxedit-shapebar button")].find((b) => b.title === "Fill");
    expect(fill?.disabled).toBe(true);
  });

  it("is offered for a read shape the format can retype", async () => {
    expect(typeBtn((await mount(FLOAT, { ...hooks, retypable: () => true })).wrap).hidden).toBe(false);
  });
});
