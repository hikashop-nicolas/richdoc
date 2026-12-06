import { describe, expect, it } from "vitest";
import { docToHtml } from "./read";
import { htmlToDoc } from "./write";
import { fieldOf, markFieldDirty, newFieldEl, setField, type FieldKind } from "../../core/feature/form-fields";

const body = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, "text/html").body;
const fields = (html: string) => [...body(html).querySelectorAll<HTMLElement>(".rdoc-field")];
const roundTrip = (html: string) => docToHtml(htmlToDoc(html));
const made = (kind: FieldKind, patch: Parameters<typeof setField>[1] = {}) => { const el = newFieldEl(kind); setField(el, patch); return el.outerHTML; };

describe("doc form fields", () => {
  it("writes new fields of each kind as legacy fields that read back", () => {
    const html = `<p>A ${made("checkbox", { name: "Agree", checked: true })} B ${made("dropdown", { name: "Colour", options: ["Red", "Green"], value: "Green" })} C ${made("text", { name: "Who", value: "Ann" })} D ${made("date", { name: "When", format: "dd/MM/yyyy", value: "06/12/2026" })}</p>`;
    const got = fields(roundTrip(html)).map(fieldOf);
    expect(got.map((f) => f.kind)).toEqual(["checkbox", "dropdown", "text", "date"]);
    expect(got[0]).toMatchObject({ name: "Agree", checked: true });
    expect(got[1]).toMatchObject({ name: "Colour", options: ["Red", "Green"], value: "Green" });
    expect(got[2]).toMatchObject({ name: "Who", value: "Ann" });
    expect(got[3]).toMatchObject({ name: "When", format: "dd/MM/yyyy", value: "06/12/2026" });
  });

  it("keeps an untouched field's data as read, and saves a filled-in one", () => {
    const once = roundTrip(`<p>${made("checkbox", { name: "C1" })} ${made("dropdown", { options: ["a", "b"], value: "a" })}</p>`);
    const twice = roundTrip(once);
    const [c1, d1] = fields(once), [c2, d2] = fields(twice);
    expect(c2!.getAttribute("data-ff")).toBe(c1!.getAttribute("data-ff"));
    expect(d2!.getAttribute("data-ff")).toBe(d1!.getAttribute("data-ff"));
    const b = body(once);
    const [c, d] = [...b.querySelectorAll<HTMLElement>(".rdoc-field")];
    setField(c!, { checked: true }); markFieldDirty(c!, "value");
    setField(d!, { value: "b" }); markFieldDirty(d!, "value");
    const filled = fields(roundTrip(b.innerHTML)).map(fieldOf);
    expect(filled[0]!.checked).toBe(true);
    expect(filled[1]!.value).toBe("b");
  });

  it("saves the text typed into a read text field", () => {
    const b = body(roundTrip(`<p>Name: ${made("text", { name: "N" })}.</p>`));
    b.querySelector(".rdoc-field-text")!.textContent = "Typed";
    const html = roundTrip(b.innerHTML);
    expect(fieldOf(fields(html)[0]!).value).toBe("Typed");
    expect(body(html).querySelector("p")!.textContent).toBe("Name: Typed.");
  });
});
