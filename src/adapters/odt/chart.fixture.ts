// Synthetic chart objects for the odt chart tests, in the shape LibreOffice writes them.
export const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0"';
const cell = (v: string | number) => (typeof v === "number" ? `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>` : `<table:table-cell office:value-type="string"><text:p>${v}</text:p></table:table-cell>`);
const row = (...v: (string | number)[]) => `<table:table-row>${v.map(cell).join("")}</table:table-row>`;

/** A synthetic two-series bar chart in the shape LibreOffice writes. */
export function chartXml(opts: { cls?: string; plotProps?: string; ranges?: string } = {}): string {
  return `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content ${NS} office:version="1.3"><office:automatic-styles>
<style:style style:name="ch1" style:family="chart"><style:graphic-properties draw:stroke="none"/></style:style>
<style:style style:name="ch2" style:family="chart"><style:chart-properties chart:auto-position="true"/></style:style>
<style:style style:name="ch5" style:family="chart"><style:chart-properties chart:auto-position="true" chart:auto-size="false" ${opts.plotProps ?? ""}/></style:style>
<style:style style:name="ch9" style:family="chart"><style:chart-properties chart:data-label-number="none"/><style:graphic-properties draw:fill="solid" draw:fill-color="#112233" svg:stroke-color="#b3b3b3"/></style:style>
<style:style style:name="ch10" style:family="chart"><style:chart-properties chart:data-label-number="none"/><style:graphic-properties draw:fill="solid" draw:fill-color="#445566" svg:stroke-color="#b3b3b3"/></style:style>
</office:automatic-styles><office:body><office:chart><chart:chart svg:width="16cm" svg:height="9cm" chart:class="${opts.cls ?? "chart:bar"}" chart:style-name="ch1">
<chart:title svg:x="6cm" svg:y="0.3cm" chart:style-name="ch2"><text:p>Leave</text:p></chart:title>
<chart:legend chart:legend-position="end" svg:x="14cm" svg:y="4cm"/>
<chart:plot-area chart:style-name="ch5" chart:data-source-has-labels="both" svg:x="0.3cm" svg:y="2cm" svg:width="13cm" svg:height="6cm">
<chart:axis chart:dimension="x" chart:name="primary-x"><chart:categories table:cell-range-address="local-table.$A$2:.$A$4"/></chart:axis>
<chart:axis chart:dimension="y" chart:name="primary-y"><chart:grid chart:class="major"/></chart:axis>
<chart:series chart:style-name="ch9" chart:values-cell-range-address="${opts.ranges ?? "local-table.$B$2:.$B$4"}" chart:label-cell-address="local-table.$B$1" chart:class="${opts.cls ?? "chart:bar"}"><chart:data-point chart:repeated="3"/></chart:series>
<chart:series chart:style-name="ch10" chart:values-cell-range-address="local-table.$C$2:.$C$4" chart:label-cell-address="local-table.$C$1" chart:class="${opts.cls ?? "chart:bar"}"><chart:data-point chart:repeated="3"/></chart:series>
<chart:wall/><chart:floor/>
</chart:plot-area>
<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns><table:table-columns><table:table-column table:number-columns-repeated="2"/></table:table-columns>
<table:table-header-rows><table:table-row><table:table-cell><text:p/></table:table-cell>${cell("2022")}${cell("2023")}</table:table-row></table:table-header-rows>
<table:table-rows>${row("Ann", 22, 24)}${row("Bob", 18, 16)}${row("Cy", 32, 30)}</table:table-rows></table:table>
</chart:chart></office:chart></office:body></office:document-content>`;
}

