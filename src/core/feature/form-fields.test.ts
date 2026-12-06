import { describe, expect, it } from "vitest";
import { fieldHtml, fieldOf, formatDate, setupFormFields } from "./form-fields";

function mount(inner: string) {
  document.body.innerHTML = `<div id="w"><div id="doc" contenteditable="true"><p>Fill: ${inner}</p></div></div>`;
  const wrap = document.getElementById("w")!, doc = document.getElementById("doc")!;
  let marks = 0;
  const ed = setupFormFields({ wrap, regions: [doc], mark: () => { marks++; }, getActiveEl: () => doc });
  const field = doc.querySelector<HTMLElement>(".rdoc-field")!;
  const bar = wrap.querySelector<HTMLElement>(".rdoc-fieldbar")!;
  const barBtn = (title: string) => [...bar.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.title === title)!;
  const pop = (label: string) => wrap.querySelector<HTMLElement>(`.rdoc-pop[aria-label="${label}"]`)!;
  return { ed, wrap, doc, field, bar, barBtn, pop, marks: () => marks };
}

describe("form fields", () => {
  it("toggles a checkbox when tapped, marked as a value change", () => {
    const { field, bar, marks } = mount(fieldHtml({ kind: "checkbox", name: "Agree" }));
    field.click();
    expect(fieldOf(field).checked).toBe(true);
    expect(field.textContent).toBe("☒");
    expect(field.getAttribute("aria-checked")).toBe("true");
    expect(field.getAttribute("data-field-dirty")).toBe("value");
    expect(bar.hidden).toBe(false);
    field.click();
    expect(field.textContent).toBe("☐");
    expect(marks()).toBe(2);
  });

  it("opens a dropdown's list and takes the entry picked", () => {
    const { field, pop } = mount(fieldHtml({ kind: "dropdown", options: ["Red", "Green"], value: "Red" }));
    field.click();
    const list = pop("Choose an entry");
    expect(list.hidden).toBe(false);
    const items = [...list.querySelectorAll<HTMLButtonElement>('[role="option"]')];
    expect(items.map((b) => b.textContent)).toEqual(["Red", "Green"]);
    items[1]!.click();
    expect(fieldOf(field).value).toBe("Green");
    expect(field.textContent).toBe("Green");
    expect(list.hidden).toBe(true);
  });

  it("takes any text in a combo box", () => {
    const { field, pop } = mount(fieldHtml({ kind: "combo", options: ["A"] }));
    field.click();
    const other = pop("Choose an entry").querySelector("input")!;
    other.value = "Mine";
    other.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(fieldOf(field).value).toBe("Mine");
  });

  it("sets a date from the picker, shown in the field's format", () => {
    const { field, pop } = mount(fieldHtml({ kind: "date", format: "d MMMM yyyy" }));
    field.click();
    const input = pop("Pick a date").querySelector("input")!;
    input.value = "2026-12-06";
    input.dispatchEvent(new Event("change"));
    expect(fieldOf(field)).toMatchObject({ date: "2026-12-06", value: "6 December 2026" });
  });

  it("keeps a text field's typing in its island, one line", () => {
    const { field } = mount(fieldHtml({ kind: "text", value: "abc" }));
    const island = field.querySelector<HTMLElement>(".rdoc-field-text")!;
    expect(island.getAttribute("contenteditable")).toBe("true");
    const enter = new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true });
    island.dispatchEvent(enter);
    expect(enter.defaultPrevented).toBe(true);
    island.textContent = "typed";
    expect(fieldOf(field).value).toBe("typed");
  });

  it("edits a field's name and entries from the properties popover", () => {
    const { field, barBtn, pop } = mount(fieldHtml({ kind: "dropdown", name: "Old", options: ["A", "B"], value: "B" }));
    field.click();
    barBtn("Field properties").click();
    const p = pop("Field properties");
    const [name] = [...p.querySelectorAll("input")];
    name!.value = "Colour";
    p.querySelector("textarea")!.value = "Red\nGreen\n";
    [...p.querySelectorAll("button")].find((b) => b.textContent === "Apply")!.click();
    expect(fieldOf(field)).toMatchObject({ name: "Colour", options: ["Red", "Green"], value: "Red" });
    expect(field.getAttribute("data-field-dirty")).toContain("props");
  });

  it("inserts a new field at the caret", () => {
    const { ed, doc } = mount("");
    const p = doc.querySelector("p")!;
    const r = document.createRange();
    r.setStart(p.firstChild!, 2);
    r.collapse(true);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(r);
    ed.insert("checkbox");
    const f = doc.querySelector<HTMLElement>(".rdoc-field")!;
    expect(f.getAttribute("data-field-new")).toBe("1");
    expect(fieldOf(f)).toMatchObject({ kind: "checkbox", name: "Check1", checked: false });
    expect(p.textContent!.startsWith("Fi☐")).toBe(true);
  });

  it("formats dates in Word patterns", () => {
    expect(formatDate("2026-03-04", "dd/MM/yyyy")).toBe("04/03/2026");
    expect(formatDate("2026-03-04", "M/d/yy")).toBe("3/4/26");
    expect(formatDate("2026-03-04", "dddd, MMM d")).toBe("Wednesday, Mar 4");
  });
});
