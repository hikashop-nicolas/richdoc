import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { htmlToOdt, odtToHtml } from "./index";
import { fieldOf, markFieldDirty, newFieldEl, setField, type FieldKind } from "../../core/feature/form-fields";

const ROOT = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:form="urn:oasis:names:tc:opendocument:xmlns:form:1.0"';
const odt = (forms: string, para: string) => zipSync({
  mimetype: strToU8("application/vnd.oasis.opendocument.text"),
  "content.xml": strToU8(`<?xml version="1.0"?><office:document-content ${ROOT}><office:body><office:text>${forms}<text:p>${para}</text:p></office:text></office:body></office:document-content>`),
  "styles.xml": strToU8("<x/>"),
});
const ctl = (id: string) => `<draw:control text:anchor-type="as-char" svg:width="1cm" svg:height="0.5cm" draw:control="${id}"/>`;
const FORMS = '<office:forms><form:form form:name="Form">' +
  '<form:checkbox form:name="Agree" form:id="c1" form:current-state="checked"/>' +
  '<form:listbox form:name="Colour" form:id="c2" form:dropdown="true"><form:option form:label="Red"/><form:option form:label="Green" form:current-selected="true"/></form:listbox>' +
  '<form:combobox form:name="Size" form:id="c3" form:current-value="M"><form:item form:label="S"/><form:item form:label="M"/></form:combobox>' +
  '<form:date form:name="When" form:id="c4" form:current-value="2026-01-02"/>' +
  '<form:text form:name="Who" form:id="c5" form:current-value="Ann"/>' +
  "</form:form></office:forms>";
const DOC = odt(FORMS, `A ${ctl("c1")} ${ctl("c2")} ${ctl("c3")} ${ctl("c4")} ${ctl("c5")} <text:drop-down text:name="Pick"><text:label text:value="x"/><text:label text:value="y"/>y</text:drop-down> <text:text-input text:description="Note">hello</text:text-input>`);
const B = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, "text/html").body;
const fieldsIn = (html: string) => [...B(html).querySelectorAll<HTMLElement>(".rdoc-field")].map(fieldOf);
const contentOf = (bytes: Uint8Array) => strFromU8(unzipSync(bytes)["content.xml"]!);

describe("odt form fields", () => {
  it("reads form controls and text fields", () => {
    const got = fieldsIn(odtToHtml(DOC));
    expect(got.map((f) => f.kind)).toEqual(["checkbox", "dropdown", "combo", "date", "text", "dropdown", "text"]);
    expect(got[0]).toMatchObject({ name: "Agree", checked: true });
    expect(got[1]).toMatchObject({ options: ["Red", "Green"], value: "Green" });
    expect(got[2]).toMatchObject({ options: ["S", "M"], value: "M" });
    expect(got[3]).toMatchObject({ date: "2026-01-02" });
    expect(got[4]!.value).toBe("Ann");
    expect(got[5]).toMatchObject({ name: "Pick", options: ["x", "y"], value: "y" });
    expect(got[6]).toMatchObject({ name: "Note", value: "hello" });
  });

  it("keeps the controls through a save, and writes what was filled in", () => {
    const untouched = contentOf(htmlToOdt(odtToHtml(DOC), DOC));
    expect(untouched).toMatch(/<office:text><office:forms>.*form:id="c5"/);
    expect(untouched).toContain('draw:control="c3"');
    const b = B(odtToHtml(DOC));
    const f = [...b.querySelectorAll<HTMLElement>(".rdoc-field")];
    setField(f[0]!, { checked: false }); markFieldDirty(f[0]!, "value");
    setField(f[1]!, { value: "Red" }); markFieldDirty(f[1]!, "value");
    setField(f[2]!, { value: "XL" }); markFieldDirty(f[2]!, "value");
    setField(f[3]!, { date: "2026-03-04", value: "2026-03-04" }); markFieldDirty(f[3]!, "value");
    f[4]!.querySelector(".rdoc-field-text")!.textContent = "Bob";
    setField(f[5]!, { value: "x" }); markFieldDirty(f[5]!, "value");
    f[6]!.querySelector(".rdoc-field-text")!.textContent = "bye";
    const out = htmlToOdt(b.innerHTML, DOC);
    const back = fieldsIn(odtToHtml(out));
    expect(back.map((x) => x.kind === "checkbox" ? x.checked : x.kind === "date" ? x.date : x.value)).toEqual([false, "Red", "XL", "2026-03-04", "Bob", "x", "bye"]);
    expect((contentOf(out).match(/<office:forms/g) ?? []).length).toBe(1);
  });

  it("inserts checkboxes, combo boxes and dates as controls, dropdowns and text as text fields", () => {
    const d = odt("", "x");
    const made = (kind: FieldKind, patch: Parameters<typeof setField>[1]) => { const el = newFieldEl(kind); setField(el, patch); return el.outerHTML; };
    const html = `<p>${made("checkbox", { name: "Ok", checked: true })}${made("combo", { name: "C", options: ["a"], value: "b" })}${made("date", { name: "D", date: "2026-12-06", value: "06/12/2026" })}${made("dropdown", { name: "P", options: ["1", "2"], value: "2" })}${made("text", { name: "T", value: "typed" })}</p>`;
    const out = htmlToOdt(html, d);
    const xml = contentOf(out);
    expect(xml).toContain("form:checkbox");
    expect(xml).toContain("text:drop-down");
    expect(xml).toContain("text:text-input");
    const back = fieldsIn(odtToHtml(out));
    expect(back.map((x) => x.kind)).toEqual(["checkbox", "combo", "date", "dropdown", "text"]);
    expect(back[0]).toMatchObject({ name: "Ok", checked: true });
    expect(back[1]).toMatchObject({ name: "C", options: ["a"], value: "b" });
    expect(back[2]).toMatchObject({ name: "D", date: "2026-12-06" });
    expect(back[3]).toMatchObject({ name: "P", options: ["1", "2"], value: "2" });
    expect(back[4]).toMatchObject({ name: "T", value: "typed" });
  });
});
