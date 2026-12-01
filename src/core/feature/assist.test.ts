import { describe, expect, it, vi } from "vitest";
import { setupAssist } from "./assist";

describe("writing assist", () => {
  it("removes its document listeners on teardown", () => {
    document.body.innerHTML = '<div id="w"><div id="d" contenteditable="true">x</div></div>';
    const wrap = document.getElementById("w")!, doc = document.getElementById("d")!;
    const add = vi.spyOn(document, "addEventListener");
    const remove = vi.spyOn(document, "removeEventListener");
    const assist = setupAssist({ doc, wrap, regions: [doc], locale: "en" });
    const added = add.mock.calls.map((c) => [c[0], c[1]]);
    expect(added.map((c) => c[0])).toEqual(expect.arrayContaining(["mousedown", "keydown"]));
    assist.teardown();
    expect(remove.mock.calls.map((c) => [c[0], c[1]])).toEqual(expect.arrayContaining(added));
    add.mockRestore();
    remove.mockRestore();
  });

  it("still closes its menu on a press elsewhere while mounted", () => {
    document.body.innerHTML = '<div id="w"><div id="d" contenteditable="true">x</div></div><p id="out">y</p>';
    const wrap = document.getElementById("w")!, doc = document.getElementById("d")!;
    const assist = setupAssist({ doc, wrap, regions: [doc], locale: "en" });
    wrap.appendChild(assist.control);
    assist.control.click();
    const menu = wrap.querySelector<HTMLElement>(".docxedit-assist-menu")!;
    expect(menu.hidden).toBe(false);
    document.getElementById("out")!.dispatchEvent(new MouseEvent("mousedown", { bubbles: true }));
    expect(menu.hidden).toBe(true);
    assist.teardown();
  });
});
