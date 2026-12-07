import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readOdtChart } from "./chart";
import { NS, chartXml } from "./chart.fixture";
import { odtChartHooks } from "./chart-hooks";
import { htmlToOdt, odtToHtml } from "./index";

const BODY = (frame: string) => `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content ${NS} office:version="1.3"><office:body><office:text><text:p>Before ${frame}</text:p></office:text></office:body></office:document-content>`;
const FRAME = '<draw:frame draw:name="Object1" text:anchor-type="as-char" svg:width="16cm" svg:height="9cm"><draw:object xlink:href="./Object 1" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/><draw:image xlink:href="./ObjectReplacements/Object 1" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>';
const MANIFEST = `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="Object 1/" manifest:media-type="application/vnd.oasis.opendocument.chart"/><manifest:file-entry manifest:full-path="Object 1/content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="Object 1/styles.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="ObjectReplacements/Object 1" manifest:media-type="application/x-openoffice-gdimetafile"/></manifest:manifest>`;
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3]);
function makeOdt(): Uint8Array {
  return zipSync({
    mimetype: [strToU8("application/vnd.oasis.opendocument.text"), { level: 0 }],
    "content.xml": strToU8(BODY(FRAME)),
    "styles.xml": strToU8("<x/>"),
    "META-INF/manifest.xml": strToU8(MANIFEST),
    "Object 1/content.xml": strToU8(chartXml()),
    "Object 1/styles.xml": strToU8("<office:document-styles/>"),
    "ObjectReplacements/Object 1": PNG,
  });
}
const host = (html: string): HTMLElement => { const d = document.createElement("div"); d.innerHTML = html; return d; };

describe("odt charts in the package", () => {
  it("shows a chart object as an editable chart", () => {
    const img = host(odtToHtml(makeOdt())).querySelector("img.docx-chart");
    expect(img).toBeTruthy();
    expect(img!.hasAttribute("data-rdoc-ole")).toBe(true);
  });

  it("draws a chart from its data when its replacement cannot be shown", () => {
    const f = unzipSync(makeOdt());
    f["ObjectReplacements/Object 1"] = new Uint8Array([0x56, 0x43, 0x4c, 0x4d]); // a StarView metafile
    const img = host(odtToHtml(zipSync(f))).querySelector("img.docx-chart")!;
    expect(img.getAttribute("src")).toMatch(/^data:image\/svg\+xml/);
  });

  it("writes an untouched chart object back byte for byte", () => {
    const src = makeOdt();
    const out = unzipSync(htmlToOdt(odtToHtml(src), src));
    const orig = unzipSync(src);
    for (const k of ["Object 1/content.xml", "Object 1/styles.xml", "ObjectReplacements/Object 1", "META-INF/manifest.xml"]) expect(out[k]).toEqual(orig[k]);
    expect(strFromU8(out["content.xml"]!)).toContain("ObjectReplacements/Object 1");
  });

  it("an edited chart rewrites its content.xml and lets the stale replacement go", () => {
    const src = makeOdt();
    const files = unzipSync(src);
    const d = host(odtToHtml(src));
    const img = d.querySelector<HTMLElement>("img.docx-chart")!;
    const hooks = odtChartHooks(() => files);
    const m = hooks.read(img)!;
    m.series[0]!.values[0] = 77;
    m.type = "line";
    hooks.update(img, m);
    expect(img.getAttribute("src")).toMatch(/^data:image\/svg\+xml/);
    const out = unzipSync(htmlToOdt(d.innerHTML, src));
    const r = readOdtChart(strFromU8(out["Object 1/content.xml"]!))!.model;
    expect(r.series[0]!.values[0]).toBe(77);
    expect(r.type).toBe("line");
    expect(out["Object 1/styles.xml"]).toEqual(files["Object 1/styles.xml"]);
    expect(out["ObjectReplacements/Object 1"]).toBeUndefined();
    expect(strFromU8(out["content.xml"]!)).not.toContain("ObjectReplacements");
    expect(strFromU8(out["META-INF/manifest.xml"]!)).not.toContain("ObjectReplacements");
    expect(strFromU8(out["content.xml"]!)).toContain('xlink:href="./Object 1"');
  });

  it("editing one of two frames sharing a chart object copies it for that frame", () => {
    const f = unzipSync(makeOdt());
    f["content.xml"] = strToU8(BODY(FRAME + FRAME.replace('"Object1"', '"Object2"')));
    const src = zipSync(f);
    const d = host(odtToHtml(src));
    const [a, b] = Array.from(d.querySelectorAll<HTMLElement>("img.docx-chart"));
    expect(b).toBeTruthy();
    const hooks = odtChartHooks(() => f);
    const m = hooks.read(a!)!;
    m.series[0]!.values[0] = 77;
    hooks.update(a!, m);
    const out = unzipSync(htmlToOdt(d.innerHTML, src));
    const body = strFromU8(out["content.xml"]!);
    expect(body).toContain('xlink:href="./Chart_rdoc1"');
    expect(body).toContain('xlink:href="./Object 1"');
    expect(readOdtChart(strFromU8(out["Chart_rdoc1/content.xml"]!))!.model.series[0]!.values[0]).toBe(77);
    expect(out["Object 1/content.xml"]).toEqual(f["Object 1/content.xml"]);
    expect(out["Chart_rdoc1/styles.xml"]).toEqual(f["Object 1/styles.xml"]);
    // The other frame still shows its replacement picture.
    expect(out["ObjectReplacements/Object 1"]).toEqual(f["ObjectReplacements/Object 1"]);
    const mf = strFromU8(out["META-INF/manifest.xml"]!);
    for (const e of ["Chart_rdoc1/", "Chart_rdoc1/content.xml", "Chart_rdoc1/styles.xml"]) expect(mf).toContain(`manifest:full-path="${e}"`);
  });

  it("an edited chart that is not shared stays in its object", () => {
    const src = makeOdt();
    const files = unzipSync(src);
    const d = host(odtToHtml(src));
    const img = d.querySelector<HTMLElement>("img.docx-chart")!;
    const hooks = odtChartHooks(() => files);
    const m = hooks.read(img)!;
    m.title = "New";
    hooks.update(img, m);
    const out = unzipSync(htmlToOdt(d.innerHTML, src));
    expect(Object.keys(out).some((k) => k.startsWith("Chart_rdoc"))).toBe(false);
  });

  it("an inserted chart becomes a new chart object in the manifest", () => {
    const src = makeOdt();
    const hooks = odtChartHooks(() => unzipSync(src));
    const d = host("<p>Text</p>");
    d.querySelector("p")!.appendChild(hooks.create());
    const out = unzipSync(htmlToOdt(d.innerHTML, src));
    expect(readOdtChart(strFromU8(out["Chart_rdoc1/content.xml"]!))!.model.series.length).toBe(3);
    const mf = strFromU8(out["META-INF/manifest.xml"]!);
    expect(mf).toContain('manifest:full-path="Chart_rdoc1/" manifest:media-type="application/vnd.oasis.opendocument.chart"');
    expect(mf).toContain('manifest:full-path="Chart_rdoc1/content.xml"');
    expect(strFromU8(out["content.xml"]!)).toContain('xlink:href="./Chart_rdoc1"');
  });

  it("a second insert takes the next free object name", () => {
    const src = makeOdt();
    const hooks = odtChartHooks(() => unzipSync(src));
    const d = host("<p>Text</p>");
    d.querySelector("p")!.append(hooks.create(), hooks.create());
    const out = unzipSync(htmlToOdt(d.innerHTML, src));
    expect(out["Chart_rdoc1/content.xml"]).toBeTruthy();
    expect(out["Chart_rdoc2/content.xml"]).toBeTruthy();
  });
});
