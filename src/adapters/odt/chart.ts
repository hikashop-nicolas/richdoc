// Charts in .odt: an embedded chart object (Object N/content.xml holding chart:chart and its own
// local table of data). Reads it as the chart dialog's model and writes an edit back into that
// content.xml, touching only what changed: the data table and ranges, type, title, legend, labels.
import type { ChartModel } from "../../core/types";
import { serializeXml } from "../../core/xml-ns";
import { chartToSvg } from "../docx/chart";
import { CHART_TYPES, LEGEND_POSITIONS, chartXml, sanitize } from "../docx/chart-spec";
import type { ChartSpec, ChartType, LegendPos } from "../docx/chart-spec";
import { NS } from "./shared";

const NS_CHART = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
const NS_NUMBER = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
/** Media type of a chart sub-document in the manifest. */
export const CHART_MEDIA = "application/vnd.oasis.opendocument.chart";
/** LibreOffice's default series colours. */
const PALETTE = ["004586", "ff420e", "ffd320", "579d1c", "7e0021", "83caff", "314004", "aecf00", "4b1f6f", "ff950e", "c5000b", "0084d1"];
const MAX_GRID = 100_000;

type Cell = string | number | null;
interface Range { c1: number; r1: number; c2: number; r2: number }

/** What a chart object reads as: the dialog's model, how to draw it and in which colours. */
export interface OdtChartRead {
  model: ChartModel;
  look: ChartType;
  colors: string[];
  /** chart:subtitle text, drawn under the title (not edited). */
  subtitle?: string;
}

const kids = (e: Element | null | undefined, tag: string): Element[] => (e ? Array.from(e.children).filter((c) => c.tagName === tag) : []);
const kid = (e: Element | null | undefined, tag: string): Element | undefined => kids(e, tag)[0];

function parse(xml: string): Document | null {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  return doc.getElementsByTagName("parsererror").length ? null : doc;
}
const chartOf = (doc: Document): Element | undefined => doc.getElementsByTagName("chart:chart")[0];

/** Whether a sub-document's content.xml is a chart. */
export const isChartXml = (xml: string): boolean => /<office:chart[\s>]/.test(xml);

// ---- cell ranges ----
const colIndex = (s: string): number => [...s.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
const colName = (i: number): string => { let s = ""; for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
const CELL = /^(?:(?:'((?:[^']|'')*)'|([^.'\s:$]*))\.)?\$?([A-Za-z]{1,3})\$?(\d{1,7})$/;

/** A single cell range of the table named `table` (e.g. "local-table.$B$2:.$B$5"), else undefined. */
function parseRange(addr: string | null, table: string): Range | undefined {
  const a = (addr ?? "").trim();
  if (!a || /\s/.test(a.replace(/'(?:[^']|'')*'/g, ""))) return undefined;
  const parts = a.split(/:(?=(?:[^']*'[^']*')*[^']*$)/);
  if (parts.length > 2) return undefined;
  const cells = parts.map((p) => CELL.exec(p));
  if (cells.some((m) => !m)) return undefined;
  const named = (m: RegExpExecArray) => (m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]);
  const n0 = named(cells[0]!);
  if (n0 !== undefined && n0 !== "" && n0 !== table) return undefined;
  if (cells[1]) { const n1 = named(cells[1]); if (n1 && n1 !== table) return undefined; }
  const c1 = colIndex(cells[0]![3]!), r1 = Number(cells[0]![4]) - 1;
  const c2 = cells[1] ? colIndex(cells[1][3]!) : c1, r2 = cells[1] ? Number(cells[1][4]) - 1 : r1;
  return { c1: Math.min(c1, c2), r1: Math.min(r1, r2), c2: Math.max(c1, c2), r2: Math.max(r1, r2) };
}
const quoteName = (t: string): string => (/^[A-Za-z_][\w-]*$/.test(t) ? t : `'${t.replace(/'/g, "''")}'`);
const cellAddr = (t: string, c: number, r: number): string => `${quoteName(t)}.$${colName(c)}$${r + 1}`;
const rangeAddr = (t: string, r: Range): string => `${cellAddr(t, r.c1, r.r1)}:.$${colName(r.c2)}$${r.r2 + 1}`;
/** The cells of a one-row or one-column range, in order; undefined for a block. */
function cellsOf(r: Range): [number, number][] | undefined {
  if (r.c1 !== r.c2 && r.r1 !== r.r2) return undefined;
  const out: [number, number][] = [];
  for (let row = r.r1; row <= r.r2; row++) for (let c = r.c1; c <= r.c2; c++) out.push([c, row]);
  return out.length > MAX_GRID ? undefined : out;
}

// ---- the local table ----
function cellValue(cell: Element): Cell {
  const type = cell.getAttribute("office:value-type");
  const text = kids(cell, "text:p").map((p) => p.textContent ?? "").join("\n");
  if (type && type !== "string" && type !== "boolean") {
    const v = Number(cell.getAttribute("office:value"));
    return Number.isFinite(v) ? v : null;
  }
  return type === "string" || text ? text : null;
}

/** The table's cells (row-major, header rows first) and how many rows are header rows. */
function readGrid(table: Element): { grid: Cell[][]; headRows: number; headCols: number } {
  const grid: Cell[][] = [];
  let headRows = 0, total = 0;
  const addRow = (row: Element) => {
    const cells: Cell[] = [];
    for (const c of Array.from(row.children)) {
      if (c.tagName !== "table:table-cell" && c.tagName !== "table:covered-table-cell") continue;
      const n = Math.min(Number(c.getAttribute("table:number-columns-repeated")) || 1, 1024);
      const v = cellValue(c);
      for (let i = 0; i < n; i++) cells.push(v);
    }
    const n = Math.min(Number(row.getAttribute("table:number-rows-repeated")) || 1, 4096);
    for (let i = 0; i < n && total < MAX_GRID; i++, total += cells.length || 1) grid.push(cells.slice());
  };
  const walk = (e: Element, head: boolean) => {
    for (const c of Array.from(e.children)) {
      if (c.tagName === "table:table-row") { addRow(c); if (head) headRows++; }
      else if (c.tagName === "table:table-header-rows") walk(c, true);
      else if (c.tagName === "table:table-rows" || c.tagName === "table:table-row-group") walk(c, head);
    }
  };
  walk(table, false);
  const headCols = kids(kid(table, "table:table-header-columns"), "table:table-column").reduce((n, c) => n + (Number(c.getAttribute("table:number-columns-repeated")) || 1), 0);
  return { grid, headRows, headCols };
}

/** The table's rows, cells and columns as elements, repeats expanded (shared, not cloned). */
function gridElements(table: Element): { rows: Element[]; cells: Element[][]; cols: Element[] } {
  const rows: Element[] = [], cells: Element[][] = [], cols: Element[] = [];
  const walk = (e: Element) => {
    for (const c of Array.from(e.children)) {
      if (c.tagName === "table:table-column") for (let i = Math.min(Number(c.getAttribute("table:number-columns-repeated")) || 1, 1024); i > 0; i--) cols.push(c);
      else if (c.tagName === "table:table-row") {
        const r: Element[] = [];
        for (const td of Array.from(c.children)) if (td.tagName === "table:table-cell" || td.tagName === "table:covered-table-cell") for (let i = Math.min(Number(td.getAttribute("table:number-columns-repeated")) || 1, 1024); i > 0; i--) r.push(td);
        for (let i = Math.min(Number(c.getAttribute("table:number-rows-repeated")) || 1, 4096); i > 0 && rows.length < MAX_GRID; i--) { rows.push(c); cells.push(r); }
      } else if (/^table:table-(header-)?(rows|columns)$|^table:table-(row|column)-group$/.test(c.tagName)) walk(c);
    }
  };
  walk(table);
  return { rows, cells, cols };
}

const VALUE_ATTRS = ["office:value-type", "office:value", "office:date-value", "office:time-value", "office:boolean-value", "office:string-value", "table:number-columns-repeated", "table:number-rows-repeated", "table:number-columns-spanned", "table:number-rows-spanned", "table:formula"];
/** Copy `from`'s attributes (its style, currency...) onto `to`, leaving out the value and repeats. */
function copyLook(from: Element | undefined, to: Element): void {
  for (const a of Array.from(from?.attributes ?? [])) if (!VALUE_ATTRS.includes(a.name) && !a.name.startsWith("xmlns")) to.setAttributeNS(a.namespaceURI, a.name, a.value);
}

/** Replace the table's rows and columns with `grid` (its first `headRows` rows as header rows).
 *  Row, column and cell styles stay with their place; new rows take the last row's. */
function writeGrid(doc: Document, table: Element, grid: Cell[][], headRows: number, headCols: number): void {
  const old = gridElements(table);
  while (table.firstChild) table.removeChild(table.firstChild);
  const width = Math.max(1, ...grid.map((r) => r.length));
  const el = (tag: string) => doc.createElementNS(tag.startsWith("text:") ? NS.text : tag.startsWith("office:") ? NS.office : NS.table, tag);
  const lastOld = old.rows.length - 1;
  const oldAt = (r: number): number => (r < old.rows.length ? r : r >= headRows && lastOld >= headRows ? lastOld : -1);
  const cols = (wrapTag: string, from: number, n: number) => {
    if (n <= 0) return;
    const w = el(wrapTag);
    // Consecutive columns with the same look share one element.
    for (let i = from; i < from + n;) {
      const src = old.cols[i] ?? old.cols[old.cols.length - 1];
      let k = 1;
      while (i + k < from + n && (old.cols[i + k] ?? old.cols[old.cols.length - 1]) === src) k++;
      const c = el("table:table-column");
      copyLook(src, c);
      if (k > 1) c.setAttributeNS(NS.table, "table:number-columns-repeated", String(k));
      w.appendChild(c);
      i += k;
    }
    table.appendChild(w);
  };
  const hc = Math.min(headCols, width);
  cols("table:table-header-columns", 0, hc);
  cols("table:table-columns", hc, width - hc);
  const rowsEl = (wrapTag: string, rows: Cell[][], first: number) => {
    if (!rows.length) return;
    const w = el(wrapTag);
    rows.forEach((r, k) => {
      const tr = el("table:table-row");
      const o = oldAt(first + k);
      copyLook(old.rows[o], tr);
      for (let i = 0; i < width; i++) {
        const v = r[i] ?? null;
        const td = el("table:table-cell");
        const was = old.cells[o]?.[i];
        copyLook(was?.tagName === "table:table-cell" ? was : undefined, td);
        const p = el("text:p");
        const wasType = was?.getAttribute("office:value-type") ?? "";
        if (typeof v !== "number") td.removeAttributeNS(NS.office, "currency");
        if (typeof v === "number") {
          // A percentage or currency cell keeps its kind.
          td.setAttributeNS(NS.office, "office:value-type", wasType === "percentage" || wasType === "currency" ? wasType : "float");
          td.setAttributeNS(NS.office, "office:value", String(v));
          p.textContent = String(v);
        } else if (typeof v === "string" && v !== "") {
          td.setAttributeNS(NS.office, "office:value-type", "string");
          p.textContent = v;
        }
        td.appendChild(p);
        tr.appendChild(td);
      }
      w.appendChild(tr);
    });
    table.appendChild(w);
  };
  rowsEl("table:table-header-rows", grid.slice(0, headRows), 0);
  rowsEl("table:table-rows", grid.slice(headRows), headRows);
}

const cellText = (v: Cell): string => (v === null ? "" : typeof v === "number" ? String(v) : v);
const cellNum = (v: Cell): number | null => (typeof v === "number" ? v : typeof v === "string" && v.trim() !== "" && Number.isFinite(Number(v)) ? Number(v) : null);

// ---- styles ----
function autoStyles(doc: Document): Element {
  let auto = doc.getElementsByTagName("office:automatic-styles")[0];
  if (!auto) {
    auto = doc.createElementNS(NS.office, "office:automatic-styles");
    const root = doc.documentElement;
    root.insertBefore(auto, kid(root, "office:body") ?? null);
  }
  return auto;
}
const styleMap = (doc: Document): Map<string, Element> =>
  new Map(Array.from(doc.getElementsByTagName("style:style")).filter((s) => s.getAttribute("style:family") === "chart").map((s) => [s.getAttribute("style:name") ?? "", s]));

function props(st: Element, tag: "style:chart-properties" | "style:graphic-properties" | "style:text-properties"): Element {
  let p = kid(st, tag);
  if (!p) {
    p = st.ownerDocument.createElementNS(NS.style, tag);
    const order = ["style:chart-properties", "style:graphic-properties", "style:paragraph-properties", "style:text-properties"];
    const after = Array.from(st.children).find((c) => order.indexOf(c.tagName) > order.indexOf(tag));
    st.insertBefore(p, after ?? null);
  }
  return p;
}

/** A new automatic chart style named after `base`, copied from `from` when given. */
function newStyle(doc: Document, base: string, from?: Element): Element {
  const names = styleMap(doc);
  let n = 1;
  while (names.has(`${base}${n}`)) n++;
  const st = from ? (from.cloneNode(true) as Element) : doc.createElementNS(NS.style, "style:style");
  st.setAttributeNS(NS.style, "style:name", `${base}${n}`);
  st.setAttributeNS(NS.style, "style:family", "chart");
  autoStyles(doc).appendChild(st);
  return st;
}

/** The element's automatic style, made when it has none. */
function ownStyle(doc: Document, e: Element, base: string): Element {
  const names = styleMap(doc);
  const cur = names.get(e.getAttribute("chart:style-name") ?? "");
  if (cur) return cur;
  const st = newStyle(doc, base);
  e.setAttributeNS(NS_CHART, "chart:style-name", st.getAttribute("style:name")!);
  return st;
}

// ---- type ----
const CLASS_OF: Record<ChartType, string> = { column: "chart:bar", columnStacked: "chart:bar", bar: "chart:bar", barStacked: "chart:bar", line: "chart:line", area: "chart:area", pie: "chart:circle", doughnut: "chart:ring", scatter: "chart:scatter" };
// A doughnut's series are pie series (as LibreOffice writes and needs them).
const seriesClass = (t: ChartType): string => (t === "doughnut" ? "chart:circle" : CLASS_OF[t]);
const isRound = (t: ChartType) => t === "pie" || t === "doughnut";
const isLine = (t: ChartType) => t === "line" || t === "scatter";
const LEGEND_OF: Record<LegendPos, string> = { right: "end", left: "start", top: "top", bottom: "bottom" };

interface Parts {
  chart: Element;
  plot: Element;
  table: Element;
  tableName: string;
  series: Element[];
}
function partsOf(doc: Document): Parts | undefined {
  const chart = chartOf(doc);
  const plot = kid(chart, "chart:plot-area");
  const table = kid(chart, "table:table");
  if (!chart || !plot || !table) return undefined;
  return { chart, plot, table, tableName: table.getAttribute("table:name") ?? "local-table", series: kids(plot, "chart:series") };
}

const chartProp = (doc: Document, e: Element | undefined, name: string): string | null => {
  const st = e && styleMap(doc).get(e.getAttribute("chart:style-name") ?? "");
  return st ? kid(st, "style:chart-properties")?.getAttribute(name) ?? null : null;
};
const isTrue = (v: string | null) => v === "true";

/** The editable type, and how the chart draws (its nearest type) when it has none. */
function typeOf(doc: Document, p: Parts): { type?: ChartType; look: ChartType } {
  const cls = (p.chart.getAttribute("chart:class") ?? "").replace(/^chart:/, "");
  const vertical = isTrue(chartProp(doc, p.plot, "chart:vertical"));
  const stacked = isTrue(chartProp(doc, p.plot, "chart:stacked"));
  const percent = isTrue(chartProp(doc, p.plot, "chart:percentage"));
  const deep = isTrue(chartProp(doc, p.plot, "chart:three-dimensional"));
  let look: ChartType;
  switch (cls) {
    case "bar": look = vertical ? (stacked || percent ? "barStacked" : "bar") : stacked || percent ? "columnStacked" : "column"; break;
    case "line": case "radar": case "filled-radar": case "stock": look = "line"; break;
    case "area": look = "area"; break;
    case "circle": look = "pie"; break;
    case "ring": look = "doughnut"; break;
    case "scatter": case "bubble": look = "scatter"; break;
    default: look = "column";
  }
  // Only a plain 2D chart of one of the dialog's types can change type freely.
  const plain = ["bar", "line", "area", "circle", "ring", "scatter"].includes(cls) && !percent && !deep
    && (stacked ? cls === "bar" : true)
    && p.series.every((s) => (!s.getAttribute("chart:class") || s.getAttribute("chart:class") === `chart:${cls === "ring" ? "circle" : cls}`) && (s.getAttribute("chart:attached-axis") ?? "primary-y") === "primary-y");
  return { type: plain ? look : undefined, look };
}

function colorOf(doc: Document, e: Element, line: boolean): string | undefined {
  const st = styleMap(doc).get(e.getAttribute("chart:style-name") ?? "");
  const g = st && kid(st, "style:graphic-properties");
  const c = g?.getAttribute(line ? "svg:stroke-color" : "draw:fill-color") ?? g?.getAttribute(line ? "draw:fill-color" : "svg:stroke-color");
  return c && /^#[0-9a-f]{6}$/i.test(c) ? c.slice(1) : undefined;
}

// ---- read ----
interface Layout {
  doc: Document;
  p: Parts;
  grid: Cell[][];
  headRows: number;
  headCols: number;
  cats?: [number, number][];
  vals: [number, number][][];
  labels: ([number, number] | undefined)[];
}

function layoutOf(xml: string): Layout | undefined {
  const doc = parse(xml);
  const p = doc && partsOf(doc);
  if (!doc || !p) return undefined;
  const { grid, headRows, headCols } = readGrid(p.table);
  const vals: [number, number][][] = [];
  const labels: ([number, number] | undefined)[] = [];
  let domain: string | null = null;
  for (const s of p.series) {
    const r = parseRange(s.getAttribute("chart:values-cell-range-address"), p.tableName);
    const cells = r && cellsOf(r);
    if (!cells) return undefined;
    vals.push(cells);
    const la = s.getAttribute("chart:label-cell-address");
    const lr = la ? parseRange(la, p.tableName) : undefined;
    if (la && !lr) return undefined;
    labels.push(lr && [lr.c1, lr.r1]);
    domain ??= kid(s, "chart:domain")?.getAttribute("table:cell-range-address") ?? null;
  }
  const scatter = /scatter|bubble/.test(p.chart.getAttribute("chart:class") ?? "");
  const catEl = Array.from(p.plot.getElementsByTagName("chart:categories"))[0];
  const catAddr = scatter && domain ? domain : catEl?.getAttribute("table:cell-range-address") ?? null;
  let cats: [number, number][] | undefined;
  if (catAddr) {
    const r = parseRange(catAddr, p.tableName);
    cats = r && cellsOf(r);
    if (!cats) return undefined;
  }
  return { doc, p, grid, headRows, headCols, cats, vals, labels };
}

const at = (g: Cell[][], [c, r]: [number, number]): Cell => g[r]?.[c] ?? null;

function readLayout(l: Layout): OdtChartRead {
  const { doc, p, grid } = l;
  const n = Math.max(l.cats?.length ?? 0, ...l.vals.map((v) => v.length));
  const categories = Array.from({ length: n }, (_, i) => (l.cats?.[i] ? cellText(at(grid, l.cats[i]!)) : String(i + 1)));
  const series = l.vals.map((cells, j) => ({
    name: l.labels[j] ? cellText(at(grid, l.labels[j]!)) : "",
    values: Array.from({ length: n }, (_, i) => (cells[i] ? cellNum(at(grid, cells[i]!)) : null)),
  }));
  const titleEl = kid(p.chart, "chart:title");
  const title = titleEl ? kids(titleEl, "text:p").map((t) => t.textContent ?? "").join(" ") : "";
  const legEl = kid(p.chart, "chart:legend");
  const pos = legEl?.getAttribute("chart:legend-position") ?? "end";
  const legend: LegendPos | undefined = !legEl ? undefined : pos.startsWith("top") ? "top" : pos.startsWith("bottom") ? "bottom" : pos === "start" ? "left" : "right";
  const labelsOn = p.series.some((s) => /value/.test(chartProp(doc, s, "chart:data-label-number") ?? "")) || /value/.test(chartProp(doc, p.plot, "chart:data-label-number") ?? "");
  const { type, look } = typeOf(doc, p);
  const line = isLine(look);
  const colors = isRound(look)
    ? (p.series[0] ? kids(p.series[0], "chart:data-point").map((d) => colorOf(doc, d, false)).filter((c): c is string => !!c) : [])
    : p.series.map((s, j) => colorOf(doc, s, line) ?? PALETTE[j % PALETTE.length]!);
  const subEl = kid(p.chart, "chart:subtitle");
  const subtitle = subEl ? kids(subEl, "text:p").map((t) => t.textContent ?? "").join(" ").trim() : "";
  return { model: { title, categories, series, type, legend, dataLabels: labelsOn, fixed: !type }, look, colors, ...(subtitle ? { subtitle } : {}) };
}

/** A chart object's content.xml as the dialog's model; undefined when its data is not all in its own table. */
export function readOdtChart(xml: string): OdtChartRead | undefined {
  const l = layoutOf(xml);
  return l && readLayout(l);
}

// ---- write ----
const sameData = (a: ChartModel, b: ChartModel): boolean => JSON.stringify([a.categories, a.series]) === JSON.stringify([b.categories, b.series]);

function setTitle(doc: Document, chart: Element, title: string): void {
  let el = kid(chart, "chart:title");
  if (!title) { el?.remove(); return; }
  if (!el) {
    el = doc.createElementNS(NS_CHART, "chart:title");
    chart.insertBefore(el, chart.firstElementChild);
  }
  el.removeAttributeNS(NS.svg, "x");
  el.removeAttributeNS(NS.svg, "y");
  while (el.firstChild) el.removeChild(el.firstChild);
  const tp = doc.createElementNS(NS.text, "text:p");
  tp.textContent = title;
  el.appendChild(tp);
}

function setLegend(doc: Document, p: Parts, legend: LegendPos | undefined): void {
  let el = kid(p.chart, "chart:legend");
  if (!legend) { el?.remove(); return; }
  if (!el) {
    el = doc.createElementNS(NS_CHART, "chart:legend");
    const st = newStyle(doc, "chLegend");
    const g = props(st, "style:graphic-properties");
    g.setAttributeNS(NS.draw, "draw:stroke", "none");
    g.setAttributeNS(NS.draw, "draw:fill", "none");
    el.setAttributeNS(NS_CHART, "chart:style-name", st.getAttribute("style:name")!);
    p.chart.insertBefore(el, p.plot);
  }
  el.setAttributeNS(NS_CHART, "chart:legend-position", LEGEND_OF[legend]);
  el.removeAttributeNS(NS.svg, "x");
  el.removeAttributeNS(NS.svg, "y");
}

/** Let the reader lay the plot area out again (after a title or legend moved). */
function autoLayout(doc: Document, p: Parts): void {
  for (const a of ["x", "y", "width", "height"]) p.plot.removeAttributeNS(NS.svg, a);
  for (const c of Array.from(p.plot.children)) if (c.localName === "coordinate-region") c.remove();
  const cp = props(ownStyle(doc, p.plot, "chPlot"), "style:chart-properties");
  cp.setAttributeNS(NS_CHART, "chart:auto-position", "true");
  cp.setAttributeNS(NS_CHART, "chart:auto-size", "true");
}

function setLabels(doc: Document, p: Parts, on: boolean): void {
  for (const s of p.series) props(ownStyle(doc, s, "chSeries"), "style:chart-properties").setAttributeNS(NS_CHART, "chart:data-label-number", on ? "value" : "none");
  const pp = styleMap(doc).get(p.plot.getAttribute("chart:style-name") ?? "");
  const cp = pp && kid(pp, "style:chart-properties");
  if (cp?.hasAttribute("chart:data-label-number")) cp.setAttributeNS(NS_CHART, "chart:data-label-number", on ? "value" : "none");
}

function axis(doc: Document, p: Parts, dim: "x" | "y"): Element {
  const have = kids(p.plot, "chart:axis").find((a) => a.getAttribute("chart:dimension") === dim && (a.getAttribute("chart:name") ?? `primary-${dim}`).startsWith("primary"));
  if (have) return have;
  const a = doc.createElementNS(NS_CHART, "chart:axis");
  a.setAttributeNS(NS_CHART, "chart:dimension", dim);
  a.setAttributeNS(NS_CHART, "chart:name", `primary-${dim}`);
  const st = newStyle(doc, "chAxis");
  props(st, "style:chart-properties").setAttributeNS(NS_CHART, "chart:display-label", "true");
  props(st, "style:graphic-properties").setAttributeNS(NS.svg, "svg:stroke-color", "#b3b3b3");
  a.setAttributeNS(NS_CHART, "chart:style-name", st.getAttribute("style:name")!);
  if (dim === "y") {
    const g = doc.createElementNS(NS_CHART, "chart:grid");
    g.setAttributeNS(NS_CHART, "chart:class", "major");
    const gs = newStyle(doc, "chGrid");
    props(gs, "style:graphic-properties").setAttributeNS(NS.svg, "svg:stroke-color", "#b3b3b3");
    g.setAttributeNS(NS_CHART, "chart:style-name", gs.getAttribute("style:name")!);
    a.appendChild(g);
  }
  const ys = kids(p.plot, "chart:axis").find((x) => x.getAttribute("chart:dimension") === "y");
  const before = dim === "x" ? kids(p.plot, "chart:axis")[0] ?? p.series[0] : ys?.nextElementSibling ?? p.series[0];
  p.plot.insertBefore(a, before ?? kid(p.plot, "chart:wall") ?? kid(p.plot, "chart:floor") ?? null);
  return a;
}

function setType(doc: Document, p: Parts, type: ChartType, from: ChartType | undefined): void {
  const cls = CLASS_OF[type];
  p.chart.setAttributeNS(NS_CHART, "chart:class", cls);
  const cp = props(ownStyle(doc, p.plot, "chPlot"), "style:chart-properties");
  cp.setAttributeNS(NS_CHART, "chart:vertical", String(type === "bar" || type === "barStacked"));
  cp.setAttributeNS(NS_CHART, "chart:stacked", String(type === "columnStacked" || type === "barStacked"));
  cp.setAttributeNS(NS_CHART, "chart:percentage", "false");
  if (!isRound(type)) { axis(doc, p, "x"); axis(doc, p, "y"); }
  // Lines draw with the stroke, the rest fill: carry each series' colour across.
  const wasLine = from ? isLine(from) : false;
  p.series.forEach((s, j) => {
    s.setAttributeNS(NS_CHART, "chart:class", seriesClass(type));
    if (from && isLine(type) === wasLine) return;
    const colour = `#${colorOf(doc, s, wasLine) ?? PALETTE[j % PALETTE.length]}`;
    const g = props(ownStyle(doc, s, "chSeries"), "style:graphic-properties");
    if (isLine(type)) {
      g.setAttributeNS(NS.draw, "draw:stroke", "solid");
      g.setAttributeNS(NS.svg, "svg:stroke-color", colour);
      if (!(parseFloat(g.getAttribute("svg:stroke-width") ?? "") > 0)) g.setAttributeNS(NS.svg, "svg:stroke-width", "0.08cm");
      g.setAttributeNS(NS.draw, "draw:fill-color", colour);
    } else {
      g.setAttributeNS(NS.draw, "draw:fill", "solid");
      g.setAttributeNS(NS.draw, "draw:fill-color", colour);
    }
  });
}

/** Points of a series beyond `n` dropped, missing ones added as plain points. */
function fitPoints(doc: Document, s: Element, n: number): void {
  let seen = 0;
  for (const d of kids(s, "chart:data-point")) {
    const rep = Math.max(1, Number(d.getAttribute("chart:repeated")) || 1);
    if (seen >= n) { d.remove(); continue; }
    if (seen + rep > n) {
      if (n - seen > 1) d.setAttributeNS(NS_CHART, "chart:repeated", String(n - seen));
      else d.removeAttributeNS(NS_CHART, "repeated");
    }
    seen += rep;
  }
  if (seen > 0 && seen < n) {
    const d = doc.createElementNS(NS_CHART, "chart:data-point");
    if (n - seen > 1) d.setAttributeNS(NS_CHART, "chart:repeated", String(n - seen));
    const last = kids(s, "chart:data-point").pop()!;
    s.insertBefore(d, last.nextSibling);
  }
}

/** The free table: a header row of series names, then a row per category. */
function writeData(doc: Document, p: Parts, m: ChartModel, type: ChartType): void {
  const n = m.categories.length, ns = m.series.length;
  const scatter = type === "scatter";
  const grid: Cell[][] = [["", ...m.series.map((s) => s.name)]];
  m.categories.forEach((c, i) => grid.push([scatter ? cellNum(c) : c, ...m.series.map((s) => s.values[i] ?? null)]));
  writeGrid(doc, p.table, grid, 1, 1);
  const t = p.tableName;
  const last = n > 0 ? n : 1;
  p.plot.setAttributeNS(NS.table, "table:cell-range-address", rangeAddr(t, { c1: 0, r1: 0, c2: Math.max(ns, 1), r2: last }));
  p.plot.setAttributeNS(NS_CHART, "chart:data-source-has-labels", "both");
  p.plot.removeAttributeNS(NS_CHART, "series-source");
  const catRange = rangeAddr(t, { c1: 0, r1: 1, c2: 0, r2: last });
  // Categories on the x axis (none for scatter, whose x values are each series' domain).
  for (const c of Array.from(p.plot.getElementsByTagName("chart:categories"))) c.remove();
  if (!scatter && !isRound(type)) {
    const c = doc.createElementNS(NS_CHART, "chart:categories");
    c.setAttributeNS(NS.table, "table:cell-range-address", catRange);
    axis(doc, p, "x").insertBefore(c, null);
  } else if (isRound(type)) {
    const x = kids(p.plot, "chart:axis").find((a) => a.getAttribute("chart:dimension") === "x");
    if (x) { const c = doc.createElementNS(NS_CHART, "chart:categories"); c.setAttributeNS(NS.table, "table:cell-range-address", catRange); x.appendChild(c); }
  }
  // Series: kept in order, extra ones cloned from the last with their own colour, the rest dropped.
  const have = p.series;
  const map = styleMap(doc);
  const out: Element[] = [];
  for (let j = 0; j < ns; j++) {
    let s = have[j];
    if (!s) {
      const tmpl = have[have.length - 1] ?? out[out.length - 1];
      s = tmpl ? (tmpl.cloneNode(true) as Element) : doc.createElementNS(NS_CHART, "chart:series");
      for (const d of kids(s, "chart:data-point")) d.remove();
      const base = map.get(s.getAttribute("chart:style-name") ?? "");
      const st = newStyle(doc, "chSeries", base);
      const g = props(st, "style:graphic-properties");
      const colour = `#${PALETTE[j % PALETTE.length]}`;
      g.setAttributeNS(NS.draw, "draw:fill", "solid");
      g.setAttributeNS(NS.draw, "draw:fill-color", colour);
      const bg = base && kid(base, "style:graphic-properties");
      if (isLine(type) || (bg && bg.getAttribute("svg:stroke-color") === bg.getAttribute("draw:fill-color"))) g.setAttributeNS(NS.svg, "svg:stroke-color", colour);
      s.setAttributeNS(NS_CHART, "chart:style-name", st.getAttribute("style:name")!);
      const after = out[out.length - 1] ?? kids(p.plot, "chart:axis").pop();
      p.plot.insertBefore(s, after ? after.nextSibling : kid(p.plot, "chart:wall") ?? kid(p.plot, "chart:floor") ?? null);
    }
    const col = j + 1;
    s.setAttributeNS(NS_CHART, "chart:class", seriesClass(type));
    s.setAttributeNS(NS_CHART, "chart:values-cell-range-address", rangeAddr(t, { c1: col, r1: 1, c2: col, r2: last }));
    s.setAttributeNS(NS_CHART, "chart:label-cell-address", cellAddr(t, col, 0));
    for (const d of kids(s, "chart:domain")) d.remove();
    if (scatter) {
      const d = doc.createElementNS(NS_CHART, "chart:domain");
      d.setAttributeNS(NS.table, "table:cell-range-address", catRange);
      s.insertBefore(d, s.firstChild);
    }
    fitPoints(doc, s, n);
    out.push(s);
  }
  for (const s of have.slice(ns)) s.remove();
  p.series = out;
}

/** A fixed chart: the edited cells written in place, the table keeping its size. */
function writeFixed(doc: Document, l: Layout, m: ChartModel): void {
  const g = l.grid.map((r) => r.slice());
  const put = ([c, r]: [number, number], v: Cell) => { while (g.length <= r) g.push([]); g[r]![c] = v; };
  l.cats?.forEach((cell, i) => {
    if (i >= m.categories.length) return;
    const was = at(l.grid, cell);
    const txt = m.categories[i]!;
    put(cell, typeof was === "number" && cellNum(txt) !== null ? cellNum(txt) : txt);
  });
  l.labels.forEach((cell, j) => { if (cell && m.series[j]) put(cell, m.series[j]!.name); });
  l.vals.forEach((cells, j) => cells.forEach((cell, i) => { const v = m.series[j]?.values[i]; if (v !== undefined) put(cell, v); }));
  writeGrid(doc, l.p.table, g, l.headRows, l.headCols);
}

function serialize(doc: Document): string {
  const s = serializeXml(doc);
  return s.startsWith("<?xml") ? s : `<?xml version="1.0" encoding="UTF-8"?>\n${s}`;
}

/** The chart's content.xml with `model` applied; only what differs from what it holds now is rewritten. */
export function writeOdtChart(xml: string, model: ChartModel): string {
  const l = layoutOf(xml);
  if (!l) return xml;
  const prev = readLayout(l).model;
  const { doc, p } = l;
  const spec = sanitize({ type: (CHART_TYPES.includes(model.type as ChartType) ? model.type : "column") as ChartType, categories: model.categories, series: model.series, title: model.title, legend: model.legend as LegendPos | undefined, dataLabels: !!model.dataLabels });
  const m: ChartModel = { title: spec.title ?? "", categories: spec.categories, series: spec.series, type: spec.type, legend: spec.legend, dataLabels: spec.dataLabels, fixed: prev.fixed };
  const same = m.title === prev.title && sameData(m, prev) && (prev.fixed || ((model.legend || undefined) === prev.legend && m.type === prev.type && m.dataLabels === prev.dataLabels));
  if (same) return xml;
  let relayout = false;
  if (m.title !== prev.title) { setTitle(doc, p.chart, m.title); relayout ||= !m.title !== !prev.title; }
  if (prev.fixed) {
    if (!sameData(m, prev)) writeFixed(doc, l, m);
  } else {
    const type = m.type as ChartType;
    if ((model.legend || undefined) !== prev.legend) { setLegend(doc, p, m.legend as LegendPos | undefined); relayout = true; }
    if (type !== prev.type) { setType(doc, p, type, prev.type as ChartType); relayout = true; }
    if (!sameData(m, prev) || type !== prev.type && (type === "scatter" || prev.type === "scatter" || isRound(type) !== isRound(prev.type as ChartType))) writeData(doc, p, m, type);
    if (m.dataLabels !== prev.dataLabels) setLabels(doc, p, !!m.dataLabels);
  }
  if (relayout) autoLayout(doc, p);
  return serialize(doc);
}

/** The chart's size in its content.xml set to the frame's (centimetres). */
export function sizeOdtChart(xml: string, wCm: string, hCm: string): string {
  const doc = parse(xml);
  const chart = doc && chartOf(doc);
  if (!doc || !chart) return xml;
  if (chart.getAttribute("svg:width") === wCm && chart.getAttribute("svg:height") === hCm) return xml;
  chart.setAttributeNS(NS.svg, "svg:width", wCm);
  chart.setAttributeNS(NS.svg, "svg:height", hCm);
  return serialize(doc);
}

/** content.xml of a new chart object holding `spec`. */
export function newOdtChartXml(spec: ChartSpec, wCm = "16cm", hCm = "9cm"): string {
  const skeleton = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="${NS.office}" xmlns:style="${NS.style}" xmlns:text="${NS.text}" xmlns:table="${NS.table}" xmlns:draw="${NS.draw}" xmlns:fo="${NS.fo}" xmlns:xlink="${NS.xlink}" xmlns:svg="${NS.svg}" xmlns:chart="${NS_CHART}" xmlns:number="${NS_NUMBER}" office:version="1.3"><office:automatic-styles><style:style style:name="ch1" style:family="chart"><style:graphic-properties draw:stroke="none" draw:fill="solid" draw:fill-color="#ffffff"/></style:style><style:style style:name="ch2" style:family="chart"><style:chart-properties chart:auto-position="true" chart:auto-size="true" chart:right-angled-axes="true"/></style:style><style:style style:name="ch3" style:family="chart"><style:graphic-properties draw:stroke="none" draw:fill="none"/></style:style></office:automatic-styles><office:body><office:chart><chart:chart svg:width="${wCm}" svg:height="${hCm}" chart:class="chart:bar" chart:style-name="ch1"><chart:plot-area chart:style-name="ch2" chart:data-source-has-labels="both"><chart:wall chart:style-name="ch3"/><chart:floor chart:style-name="ch3"/></chart:plot-area><table:table table:name="local-table"/></chart:chart></office:chart></office:body></office:document-content>`;
  const doc = parse(skeleton)!;
  const p = partsOf(doc)!;
  const s = sanitize(spec);
  const m: ChartModel = { title: s.title ?? "", categories: s.categories, series: s.series, type: s.type, legend: s.legend, dataLabels: s.dataLabels, fixed: false };
  setType(doc, p, s.type, undefined);
  writeData(doc, p, m, s.type);
  setTitle(doc, p.chart, m.title);
  setLegend(doc, p, s.legend);
  setLabels(doc, p, s.dataLabels);
  return serialize(doc);
}

// ---- drawing ----
const PX_PT = 0.75;

/** The chart drawn as an SVG data URL at `wPx` x `hPx`, from what it reads as. */
export function odtChartSvgUrl(read: OdtChartRead, wPx: number, hPx: number): string | undefined {
  const { model: m, look, colors } = read;
  const spec = sanitize({ type: look, categories: m.categories, series: m.series, title: m.title || undefined, legend: m.legend as LegendPos | undefined, dataLabels: !!m.dataLabels });
  const theme: Record<string, string> = { dk1: "000000", lt1: "FFFFFF", dk2: "000000", lt2: "EEEEEE" };
  for (let i = 0; i < 6; i++) theme[`accent${i + 1}`] = (colors[i] ?? PALETTE[i]!).toUpperCase();
  const svg = chartToSvg(chartXml(spec), theme, wPx * PX_PT, hPx * PX_PT, { subtitle: read.subtitle });
  return svg ? `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}` : undefined;
}

export { CHART_TYPES, LEGEND_POSITIONS };
