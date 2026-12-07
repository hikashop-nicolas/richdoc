import { describe, expect, it } from "vitest";
import { newOdtChartXml, odtChartSvgUrl, readOdtChart, writeOdtChart } from "./chart";
import { chartXml } from "./chart.fixture";
import { sampleChart } from "../docx/chart-spec";
import type { ChartModel } from "../../core/types";

const doc = (xml: string) => new DOMParser().parseFromString(xml, "application/xml");
const attrs = (xml: string, tag: string, name: string) => Array.from(doc(xml).getElementsByTagName(tag)).map((e) => e.getAttribute(name));
const edit = (xml: string, f: (m: ChartModel) => void): string => {
  const m = readOdtChart(xml)!.model;
  f(m);
  return writeOdtChart(xml, m);
};

describe("odt chart model", () => {
  it("reads the local table, type, title and legend", () => {
    const r = readOdtChart(chartXml())!;
    expect(r.model).toEqual({ title: "Leave", categories: ["Ann", "Bob", "Cy"], series: [{ name: "2022", values: [22, 18, 32] }, { name: "2023", values: [24, 16, 30] }], type: "column", legend: "right", dataLabels: false, fixed: false });
    expect(r.colors.slice(0, 2)).toEqual(["112233", "445566"]);
  });

  it("reads horizontal and stacked bars, pies and lines", () => {
    expect(readOdtChart(chartXml({ plotProps: 'chart:vertical="true"' }))!.model.type).toBe("bar");
    expect(readOdtChart(chartXml({ plotProps: 'chart:stacked="true"' }))!.model.type).toBe("columnStacked");
    expect(readOdtChart(chartXml({ cls: "chart:circle" }))!.model.type).toBe("pie");
    expect(readOdtChart(chartXml({ cls: "chart:line" }))!.model.type).toBe("line");
  });

  it("keeps a 3D, percent or radar chart's type and table size (fixed)", () => {
    for (const o of [{ plotProps: 'chart:three-dimensional="true"' }, { plotProps: 'chart:percentage="true"' }, { cls: "chart:radar" }]) {
      const m = readOdtChart(chartXml(o))!.model;
      expect(m.fixed).toBe(true);
      expect(m.type).toBeUndefined();
    }
  });

  it("leaves a chart whose data is outside its own table read-only", () => {
    expect(readOdtChart(chartXml({ ranges: "Table1.$B$2:.$B$4" }))).toBeUndefined();
  });

  it("an unchanged model writes the content back as it was", () => {
    const xml = chartXml();
    expect(writeOdtChart(xml, readOdtChart(xml)!.model)).toBe(xml);
  });

  it("writes an edited value and title, keeping series styles", () => {
    const out = edit(chartXml(), (m) => { m.series[0]!.values[1] = 99; m.title = "Days off"; });
    const r = readOdtChart(out)!.model;
    expect(r.series[0]!.values).toEqual([22, 99, 32]);
    expect(r.title).toBe("Days off");
    expect(attrs(out, "chart:series", "chart:style-name")).toEqual(["ch9", "ch10"]);
    expect(doc(out).getElementsByTagName("chart:title")[0]!.hasAttribute("svg:x")).toBe(false);
  });

  it("grows the table: a new row and series get ranges, points and their own colour", () => {
    const out = edit(chartXml(), (m) => {
      m.categories.push("Dee");
      m.series.forEach((s) => s.values.push(5));
      m.series.push({ name: "2024", values: [1, 2, 3, 4] });
    });
    const r = readOdtChart(out)!.model;
    expect(r.categories).toEqual(["Ann", "Bob", "Cy", "Dee"]);
    expect(r.series.map((s) => s.name)).toEqual(["2022", "2023", "2024"]);
    expect(r.series[2]!.values).toEqual([1, 2, 3, 4]);
    expect(attrs(out, "chart:series", "chart:values-cell-range-address")).toEqual(["local-table.$B$2:.$B$5", "local-table.$C$2:.$C$5", "local-table.$D$2:.$D$5"]);
    expect(attrs(out, "chart:categories", "table:cell-range-address")).toEqual(["local-table.$A$2:.$A$5"]);
    expect(attrs(out, "chart:data-point", "chart:repeated")).toEqual(["3", null, "3", null]); // the new series has no point overrides
    const styles = attrs(out, "chart:series", "chart:style-name");
    expect(new Set(styles).size).toBe(3);
    expect(readOdtChart(out)!.colors[2]).not.toBe("445566");
  });

  it("shrinks the table: dropped series and points go", () => {
    const out = edit(chartXml(), (m) => { m.categories.pop(); m.series.pop(); m.series[0]!.values.pop(); });
    expect(attrs(out, "chart:series", "chart:style-name")).toEqual(["ch9"]);
    expect(attrs(out, "chart:data-point", "chart:repeated")).toEqual(["2"]);
    expect(readOdtChart(out)!.model.series).toEqual([{ name: "2022", values: [22, 18] }]);
  });

  it("changes the type: class, plot style and line colours", () => {
    const bar = edit(chartXml(), (m) => { m.type = "barStacked"; });
    expect(attrs(bar, "chart:chart", "chart:class")).toEqual(["chart:bar"]);
    expect(readOdtChart(bar)!.model.type).toBe("barStacked");
    const line = edit(chartXml(), (m) => { m.type = "line"; });
    expect(readOdtChart(line)!.model.type).toBe("line");
    expect(attrs(line, "chart:series", "chart:class")).toEqual(["chart:line", "chart:line"]);
    expect(readOdtChart(line)!.colors.slice(0, 2)).toEqual(["112233", "445566"]); // stroke takes the fill colour
    const pie = edit(chartXml(), (m) => { m.type = "doughnut"; });
    expect(attrs(pie, "chart:chart", "chart:class")).toEqual(["chart:ring"]);
    expect(attrs(pie, "chart:series", "chart:class")).toEqual(["chart:circle", "chart:circle"]); // LibreOffice drops ring series
    expect(readOdtChart(pie)!.model.type).toBe("doughnut");
    // A plot area laid out by hand is let go after a type change.
    expect(doc(pie).getElementsByTagName("chart:plot-area")[0]!.hasAttribute("svg:x")).toBe(false);
  });

  it("scatter: x values become each series' domain", () => {
    const xml = edit(chartXml(), (m) => { m.type = "scatter"; m.categories = ["1", "2", "3"]; });
    expect(attrs(xml, "chart:domain", "table:cell-range-address")).toEqual(["local-table.$A$2:.$A$4", "local-table.$A$2:.$A$4"]);
    expect(xml).not.toContain("chart:categories");
    const r = readOdtChart(xml)!.model;
    expect(r.type).toBe("scatter");
    expect(r.categories).toEqual(["1", "2", "3"]);
  });

  it("moves, removes and adds the legend; toggles value labels", () => {
    const top = edit(chartXml(), (m) => { m.legend = "top"; });
    expect(attrs(top, "chart:legend", "chart:legend-position")).toEqual(["top"]);
    expect(doc(top).getElementsByTagName("chart:legend")[0]!.hasAttribute("svg:x")).toBe(false);
    const none = edit(chartXml(), (m) => { m.legend = undefined; });
    expect(none).not.toContain("chart:legend");
    expect(attrs(edit(none, (m) => { m.legend = "left"; }), "chart:legend", "chart:legend-position")).toEqual(["start"]);
    const lab = edit(chartXml(), (m) => { m.dataLabels = true; });
    expect(readOdtChart(lab)!.model.dataLabels).toBe(true);
    expect(attrs(lab, "style:chart-properties", "chart:data-label-number").filter(Boolean)).toEqual(["value", "value"]);
  });

  it("a fixed chart writes values, names and labels in place", () => {
    const xml = chartXml({ cls: "chart:radar" });
    const out = edit(xml, (m) => { m.series[1]!.values[2] = 7; m.series[0]!.name = "Y1"; m.categories[0] = "Al"; m.type = "pie"; });
    expect(attrs(out, "chart:chart", "chart:class")).toEqual(["chart:radar"]);
    const r = readOdtChart(out)!.model;
    expect(r.series[1]!.values).toEqual([24, 16, 7]);
    expect(r.series[0]!.name).toBe("Y1");
    expect(r.categories[0]).toBe("Al");
  });

  it("keeps the data table's row, column and cell styles on edit", () => {
    const xml = chartXml()
      .replace("<table:table-columns><table:table-column ", '<table:table-columns><table:table-column table:style-name="co2" ')
      .replace(/<table:table-rows><table:table-row>/, '<table:table-rows><table:table-row table:style-name="ro1">')
      .replace('<table:table-cell office:value-type="float" office:value="22">', '<table:table-cell table:style-name="ce1" office:value-type="currency" office:currency="EUR" office:value="22">');
    const out = edit(xml, (m) => { m.series[0]!.values[0] = 23; m.categories.push("Di"); m.series[0]!.values.push(5); m.series[1]!.values.push(6); });
    const cells = Array.from(doc(out).getElementsByTagName("table:table-cell"));
    const c = cells.find((e) => e.getAttribute("office:value") === "23")!;
    expect([c.getAttribute("table:style-name"), c.getAttribute("office:value-type"), c.getAttribute("office:currency")]).toEqual(["ce1", "currency", "EUR"]);
    expect(attrs(out, "table:table-column", "table:style-name")).toEqual([null, "co2"]);
    expect(attrs(out, "table:table-row", "table:style-name")).toEqual([null, "ro1", null, null, null]);
    expect(readOdtChart(out)!.model.series[0]!.values).toEqual([23, 18, 32, 5]);
  });

  it("draws the subtitle under the title", () => {
    const xml = chartXml().replace("</chart:title>", '</chart:title><chart:subtitle chart:style-name="ch2"><text:p>2022 to 2023</text:p></chart:subtitle>');
    const r = readOdtChart(xml)!;
    expect(r.subtitle).toBe("2022 to 2023");
    const svg = decodeURIComponent(odtChartSvgUrl(r, 400, 300)!.split(",")[1]!);
    const texts = Array.from(svg.matchAll(/<text [^>]*>([^<]*)<\/text>/g)).map((m) => m[1]);
    expect(texts.slice(0, 2)).toEqual(["Leave", "2022 to 2023"]);
    expect(readOdtChart(edit(xml, (m) => { m.title = "Days"; }))!.subtitle).toBe("2022 to 2023");
    expect(readOdtChart(chartXml())!.subtitle).toBeUndefined();
  });

  it("a new chart reads back as its sample", () => {
    const s = sampleChart("column");
    const r = readOdtChart(newOdtChartXml(s))!.model;
    expect(r).toMatchObject({ type: "column", legend: "bottom", categories: s.categories, series: s.series, dataLabels: false, fixed: false });
  });
});

