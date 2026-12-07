// Shared odt (OpenDocument) primitives used by both halves of the adapter: namespaces,
// the run/paragraph formatting model, escaping, and passthrough (preserve-as-XML) helpers.

export const NS = {
  office: "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
  text: "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
  table: "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
  style: "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
  fo: "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
  xlink: "http://www.w3.org/1999/xlink",
  draw: "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
  svg: "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
  manifest: "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
  dc: "http://purl.org/dc/elements/1.1/",
  loext: "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
  math: "http://www.w3.org/1998/Math/MathML",
} as const;

export interface Fmt {
  b: boolean;
  i: boolean;
  u: boolean;
  strike?: boolean; // style:text-line-through-style
  vertAlign?: "super" | "sub"; // style:text-position
  color?: string; // 6-hex, no leading #
  bg?: string; // highlight, 6-hex
  font?: string; // family name
  sizePt?: number; // font size in points
  eaFont?: string; // East Asian typeface family (display only; the stash keeps the XML)
  eaSizePt?: number; // East Asian font size (style:font-size-asian), in points
  cStyle?: string; // named character style id (text:style-name)
  caps?: boolean; // fo:text-transform uppercase
  smallCaps?: boolean; // fo:font-variant small-caps
  dstrike?: boolean; // double line-through (class docx-dstrike)
  hidden?: boolean; // text:display none (class docx-hidden)
  spacing?: string; // fo:letter-spacing (CSS letter-spacing)
  uStyle?: string; // underline flavour set in the editor (data-rdoc-u)
}
export const FMT0: Fmt = { b: false, i: false, u: false };
export const fmtKey = (f: Fmt): string =>
  [f.b ? "b" : "", f.i ? "i" : "", f.u ? "u" : "", f.strike ? "k" : "", f.vertAlign ? "v" + f.vertAlign : "", f.color ? "c" + f.color : "", f.bg ? "g" + f.bg : "", f.font ? "f" + f.font : "", f.sizePt ? "s" + f.sizePt : "", f.eaSizePt ? "e" + f.eaSizePt : "", f.caps ? "C" : "", f.smallCaps ? "K" : "", f.dstrike ? "D" : "", f.hidden ? "H" : "", f.spacing ? "l" + f.spacing : "", f.uStyle ? "U" + f.uStyle : ""].join("");

/** Paragraph-level formatting (text alignment), kept separate from run formatting. */
export interface PFmt {
  align?: string; // left | right | center | justify
  indentPx?: number; // fo:margin-left, in px
  lineHeight?: number; // fo:line-height (% form), as a multiple
  spaceBeforePx?: number; // fo:margin-top, in px
  spaceAfterPx?: number; // fo:margin-bottom, in px
  shading?: string; // fo:background-color (paragraph shading), as CSS "#rrggbb"
  border?: string; // fo:border(-side) as a CSS declaration block ("border-top:1px solid #000;...")
  extra?: string; // text-indent, margin-right, exact/at-least line height, direction, as CSS
}
export const ODF_ALIGN: Record<string, string> = { start: "left", left: "left", end: "right", right: "right", center: "center", justify: "justify" };

export const IMG_MIME: Record<string, string> = {
  png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif",
  bmp: "image/bmp", webp: "image/webp", svg: "image/svg+xml", tif: "image/tiff", tiff: "image/tiff",
};

export const escapeHtml = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
export const escapeAttr = (s: string): string => escapeHtml(s).replace(/"/g, "&quot;");

// Passthrough: anything we don't model (tables, frames/images, comments, tracked changes,
// fields, ...) is kept verbatim so editing the text never drops it. The original XML is
// stored, namespace-decorated, in a data-odt-xml attribute and re-emitted on save.
export const XMLNS = "http://www.w3.org/2000/xmlns/";
export const NS_DECLS: Record<string, string> = {
  "xmlns:office": NS.office,
  "xmlns:text": NS.text,
  "xmlns:style": NS.style,
  "xmlns:fo": NS.fo,
  "xmlns:xlink": NS.xlink,
  "xmlns:table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
  "xmlns:draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
  "xmlns:svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
  "xmlns:dc": "http://purl.org/dc/elements/1.1/",
  "xmlns:meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
  "xmlns:math": "http://www.w3.org/1998/Math/MathML",
  "xmlns:loext": "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
  "xmlns:officeooo": "http://openoffice.org/2009/office",
};
export function serializePassthrough(node: Element): string {
  const clone = node.cloneNode(true) as Element;
  for (const [k, v] of Object.entries(NS_DECLS)) {
    try {
      clone.setAttributeNS(XMLNS, k, v);
    } catch {
      /* declaration already present */
    }
  }
  return new XMLSerializer().serializeToString(clone);
}
export const passthroughAttr = (node: Element): string => ` data-odt-xml="${escapeAttr(serializePassthrough(node))}"`;
// Comments/notes carry out-of-band text; preserve them but don't show their text inline.
export const HIDDEN_PASS = new Set(["office:annotation", "office:annotation-end", "text:note"]);
export const inlinePass = (el: Element): string => {
  const txt = HIDDEN_PASS.has(el.tagName) ? "" : escapeHtml(el.textContent ?? "");
  return `<span class="docx-pass" contenteditable="false"${passthroughAttr(el)}>${txt}</span>`;
};
export const blockPass = (el: Element): string => `<div class="docx-pass-block" contenteditable="false"${passthroughAttr(el)}>${escapeHtml(el.textContent ?? "")}</div>`;
export function importPassthrough(doc: Document, xml: string): Element | null {
  try {
    const frag = new DOMParser().parseFromString(xml, "application/xml");
    if (frag.getElementsByTagName("parsererror").length || !frag.documentElement) return null;
    return doc.importNode(frag.documentElement, true) as Element;
  } catch {
    return null;
  }
}


/** A style's identity ignoring its name: sorted attributes plus the same for its children,
    so two styles built by different paths still compare equal when they mean the same.
    Namespace declarations are excluded: a style rebuilt from a stashed fragment carries
    its own xmlns attributes, while the same style already in the document inherits them
    from the root, and that difference is scaffolding rather than meaning. */
export function styleSignature(el: Element): string {
  const attrs = Array.from(el.attributes)
    .filter((a) => a.name !== "style:name" && a.name !== "xmlns" && !a.name.startsWith("xmlns:"))
    .map((a) => `${a.name}=${a.value}`)
    .sort()
    .join(" ");
  return `${el.tagName}[${attrs}]{${Array.from(el.children).map(styleSignature).join("")}}`;
}

/** The name of an existing automatic style equivalent to `st`, if the document has one.
    Without this the writers minted a fresh style on every save, so opening and saving a
    document repeatedly grew content.xml without bound with duplicate automatic styles. */
export function equivalentStyleName(auto: Element, st: Element): string | null {
  const sig = styleSignature(st);
  for (const existing of Array.from(auto.children)) {
    if (existing !== st && styleSignature(existing) === sig) return existing.getAttribute("style:name");
  }
  return null;
}

/** A table's rows in order, header rows and row groups included. */
export function odtTableRows(el: Element): Element[] {
  const out: Element[] = [];
  for (const c of Array.from(el.children)) {
    if (c.tagName === "table:table-row") out.push(c);
    else if (/^table:table-(header-rows|rows|row-group)$/.test(c.tagName)) out.push(...odtTableRows(c));
  }
  return out;
}
