import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { docxToParts, htmlToDocx } from "./index";
import { fieldOf, markFieldDirty, newFieldEl, setField, type FieldKind } from "../../core/feature/form-fields";

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const docx = (body: string) => zipSync({
  "[Content_Types].xml": strToU8("<Types/>"),
  "_rels/.rels": strToU8("<Relationships/>"),
  "word/document.xml": strToU8(`<?xml version="1.0"?><w:document ${NS}><w:body>${body}<w:sectPr/></w:body></w:document>`),
  "word/_rels/document.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`),
});
const B = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, "text/html").body;
const fieldsIn = (html: string) => [...B(html).querySelectorAll<HTMLElement>(".rdoc-field")].map(fieldOf);
const xmlOf = (html: string, d: Uint8Array) => strFromU8(unzipSync(htmlToDocx(html, d))["word/document.xml"]!);
const r = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const fld = (ff: string, instr: string, result = "") =>
  `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="F"/>${ff}</w:ffData></w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${result ? r(result) : ""}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const sdt = (pr: string, text: string) => `<w:sdt><w:sdtPr><w:alias w:val="C"/><w:id w:val="7"/>${pr}</w:sdtPr><w:sdtContent>${r(text)}</w:sdtContent></w:sdt>`;

const LEGACY = docx(`<w:p>${r("a ")}${fld('<w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox>', "FORMCHECKBOX")}${r(" b ")}${fld('<w:ddList><w:result w:val="1"/><w:listEntry w:val="x"/><w:listEntry w:val="y"/></w:ddList>', "FORMDROPDOWN", "y")}${r(" c ")}${fld('<w:textInput/>', "FORMTEXT", "typed")}</w:p>`);
const CC = docx(`<w:p>${sdt('<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>', "☒")} ${sdt('<w:dropDownList><w:listItem w:displayText="One" w:value="1"/><w:listItem w:displayText="Two" w:value="2"/></w:dropDownList>', "One")}${sdt('<w:comboBox><w:listItem w:displayText="Any" w:value="Any"/></w:comboBox>', "Free")}${sdt('<w:date w:fullDate="2026-01-02T00:00:00Z"><w:dateFormat w:val="d/M/yyyy"/></w:date>', "2/1/2026")}${sdt("<w:showingPlcHdr/><w:text/>", "Click here")}</w:p>`);

describe("docx form fields", () => {
  it("reads legacy form fields with their state", () => {
    const got = fieldsIn(docxToParts(LEGACY).body);
    expect(got.map((f) => f.kind)).toEqual(["checkbox", "dropdown", "text"]);
    expect(got[0]).toMatchObject({ name: "F", checked: false });
    expect(got[1]).toMatchObject({ options: ["x", "y"], value: "y" });
    expect(got[2]!.value).toBe("typed");
  });

  it("saves filled-in legacy fields, untouched ones as read", () => {
    const body = B(docxToParts(LEGACY).body);
    const untouched = xmlOf(body.innerHTML, LEGACY);
    expect(untouched).toContain('<w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox>');
    const [cb, dd, tx] = [...body.querySelectorAll<HTMLElement>(".rdoc-field")];
    setField(cb!, { checked: true }); markFieldDirty(cb!, "value");
    setField(dd!, { value: "x" }); markFieldDirty(dd!, "value");
    tx!.querySelector(".rdoc-field-text")!.textContent = "new text";
    const xml = xmlOf(body.innerHTML, LEGACY);
    expect(xml).toContain('<w:checked w:val="1"/>');
    expect(xml).toMatch(/<w:result w:val="0"\/>/);
    expect(xml).toContain("new text");
    const back = fieldsIn(docxToParts(htmlToDocx(body.innerHTML, LEGACY)).body);
    expect(back.map((f) => f.kind === "checkbox" ? f.checked : f.value)).toEqual([true, "x", "new text"]);
  });

  it("reads content controls: checkbox, dropdown, combo box, date and plain text", () => {
    const got = fieldsIn(docxToParts(CC).body);
    expect(got.map((f) => f.kind)).toEqual(["checkbox", "dropdown", "combo", "date", "text"]);
    expect(got[0]).toMatchObject({ name: "C", checked: true });
    expect(got[1]).toMatchObject({ options: ["One", "Two"], value: "One" });
    expect(got[2]!.value).toBe("Free");
    expect(got[3]).toMatchObject({ date: "2026-01-02", format: "d/M/yyyy", value: "2/1/2026" });
    expect(got[4]!.value).toBe("Click here");
  });

  it("saves filled-in content controls; typing over a placeholder drops it", () => {
    const body = B(docxToParts(CC).body);
    const [cb, dd, , date, tx] = [...body.querySelectorAll<HTMLElement>(".rdoc-field")];
    setField(cb!, { checked: false }); markFieldDirty(cb!, "value");
    setField(dd!, { value: "Two" }); markFieldDirty(dd!, "value");
    setField(date!, { date: "2026-03-04", value: "4/3/2026" }); markFieldDirty(date!, "value");
    tx!.querySelector(".rdoc-field-text")!.textContent = "Mine";
    const xml = xmlOf(body.innerHTML, CC);
    expect(xml).toMatch(/<w14:checked w14:val="0"\/>/);
    expect(xml).toContain('w:fullDate="2026-03-04T00:00:00Z"');
    expect(xml).not.toContain("showingPlcHdr");
    expect(xml).toContain('<w:listItem w:displayText="One" w:value="1"/>'); // its entries as read
    const back = fieldsIn(docxToParts(htmlToDocx(body.innerHTML, CC)).body);
    expect(back.map((f) => f.kind === "checkbox" ? f.checked : f.value)).toEqual([false, "Two", "Free", "4/3/2026", "Mine"]);
  });

  it("inserts new fields as content controls that read back", () => {
    const d = docx("<w:p/>");
    const made = (kind: FieldKind, patch: Parameters<typeof setField>[1]) => { const el = newFieldEl(kind); setField(el, patch); return el.outerHTML; };
    const html = `<p>${made("checkbox", { name: "Ok", checked: true })}${made("dropdown", { name: "Pick", options: ["A", "B"], value: "B" })}${made("combo", { options: ["X"], value: "Y" })}${made("text", { name: "T", value: "hello" })}${made("date", { date: "2026-12-06", format: "yyyy-MM-dd", value: "2026-12-06" })}</p>`;
    const xml = xmlOf(html, d);
    expect(xml).toContain("w14:checkbox");
    expect(xml).toMatch(/<w:alias w:val="Pick"\/><w:tag w:val="Pick"\/><w:id w:val="\d+"\/><w:dropDownList>/);
    const back = fieldsIn(docxToParts(htmlToDocx(html, d)).body);
    expect(back.map((f) => f.kind)).toEqual(["checkbox", "dropdown", "combo", "text", "date"]);
    expect(back[0]).toMatchObject({ name: "Ok", checked: true });
    expect(back[1]).toMatchObject({ name: "Pick", options: ["A", "B"], value: "B" });
    expect(back[2]!.value).toBe("Y");
    expect(back[3]).toMatchObject({ name: "T", value: "hello" });
    expect(back[4]).toMatchObject({ date: "2026-12-06", format: "yyyy-MM-dd" });
  });
});
