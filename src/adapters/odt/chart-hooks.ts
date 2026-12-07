// Chart editing in the odt editor: a chart is the object's <img> (class docx-chart). An edit keeps
// the object's rewritten content.xml on the element (data-odt-chart-xml) for the writer.
import type { ChartHooks, ChartModel } from "../../core/types";
import { strFromU8 } from "fflate";
import { sampleChart } from "../docx/chart-spec";
import { CHART_TYPES, LEGEND_POSITIONS, newOdtChartXml, odtChartSvgUrl, readOdtChart, writeOdtChart } from "./chart";

const unescape = (s: string): string => s.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");

/** The package directory an object href names ("./Object 1" -> "Object 1"); undefined if external. */
export function objectDir(href: string | null | undefined): string | undefined {
  const h = (href ?? "").replace(/^\.\//, "").replace(/\/$/, "");
  return h && !/^[a-z][\w+.-]*:|^\.\.|^\//i.test(h) ? h : undefined;
}

/** The object directory a stashed frame points at, if any. */
export function objectDirOf(frameXml: string | null): string | undefined {
  const m = frameXml ? /<draw:object\b[^>]*?\sxlink:href="([^"]*)"/.exec(frameXml) : null;
  return m ? objectDir(unescape(m[1]!)) : undefined;
}

/** A chart object's content.xml in the package, if the directory holds a chart. */
export function chartXmlIn(files: Record<string, Uint8Array>, dir: string | undefined): string | undefined {
  const bytes = dir ? files[dir.endsWith(".xml") ? dir : `${dir}/content.xml`] : undefined;
  if (!bytes) return undefined;
  const xml = strFromU8(bytes);
  return /<office:chart[\s>]/.test(xml) ? xml : undefined;
}

const sizeOf = (el: HTMLElement): [number, number] => [parseFloat(el.getAttribute("width") ?? "") || 576, parseFloat(el.getAttribute("height") ?? "") || 336];

export function odtChartHooks(files: () => Record<string, Uint8Array>): ChartHooks {
  const xmlOf = (el: HTMLElement): string | undefined => el.getAttribute("data-odt-chart-xml") ?? chartXmlIn(files(), objectDirOf(el.getAttribute("data-odt-xml")));
  const render = (el: HTMLElement, xml: string) => {
    const r = readOdtChart(xml);
    const [w, h] = sizeOf(el);
    const url = r && odtChartSvgUrl(r, w, h);
    if (url) el.setAttribute("src", url);
  };
  return {
    types: [...CHART_TYPES],
    legends: [...LEGEND_POSITIONS],
    read(el) {
      const xml = xmlOf(el);
      return xml ? readOdtChart(xml)?.model : undefined;
    },
    update(el, m: ChartModel) {
      const xml = xmlOf(el);
      if (!xml) return;
      const next = writeOdtChart(xml, m);
      if (next === xml) return;
      el.setAttribute("data-odt-chart-xml", next);
      el.setAttribute("data-chart-dirty", "1");
      render(el, next);
    },
    create() {
      const el = document.createElement("img");
      el.className = "docx-chart";
      el.contentEditable = "false";
      el.alt = "";
      el.setAttribute("data-rdoc-ole", "");
      el.setAttribute("data-chart-new", "1");
      el.setAttribute("width", "576");
      el.setAttribute("height", "336");
      const xml = newOdtChartXml(sampleChart("column"));
      el.setAttribute("data-odt-chart-xml", xml);
      render(el, xml);
      return el;
    },
  };
}
