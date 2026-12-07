// Flat OpenDocument text (.fodt): the whole package as one XML document (ODF 1.3 part 3, 3.1.2).
// fodtToOdt splits it into the parts of a zipped .odt so the odt reader and writer handle it;
// odtToFodt joins a saved .odt back into one document, with pictures and objects inline.
import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from "fflate";

const NS_OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const NS_XLINK = "http://www.w3.org/1999/xlink";
const NS_DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const MT_TEXT = "application/vnd.oasis.opendocument.text";

const parse = (xml: string): Document => {
  const d = new DOMParser().parseFromString(xml, "application/xml");
  if (d.getElementsByTagName("parsererror").length) throw new Error("This flat OpenDocument file is not well-formed XML.");
  return d;
};
const ser = (n: Node): string => new XMLSerializer().serializeToString(n);
const kid = (el: Element | null | undefined, local: string): Element | undefined =>
  el ? Array.from(el.children).find((c) => c.localName === local && c.namespaceURI === NS_OFFICE) : undefined;

function b64encode(b: Uint8Array): string {
  let s = "";
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000));
  return btoa(s);
}
function b64decode(s: string): Uint8Array {
  const bin = atob(s.replace(/\s+/g, ""));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

// A picture's extension and media type, from its first bytes.
function picKind(b: Uint8Array): [string, string] {
  if (b[0] === 0x89 && b[1] === 0x50) return ["png", "image/png"];
  if (b[0] === 0xff && b[1] === 0xd8) return ["jpg", "image/jpeg"];
  if (b[0] === 0x47 && b[1] === 0x49) return ["gif", "image/gif"];
  if (b[0] === 0x42 && b[1] === 0x4d) return ["bmp", "image/bmp"];
  if (b[0] === 0xd7 && b[1] === 0xcd) return ["wmf", "image/x-wmf"];
  if (b[0] === 0x01 && b[40] === 0x20 && b[41] === 0x45) return ["emf", "image/x-emf"];
  if (b[0] === 0x3c || (b[0] === 0xef && b[3] === 0x3c)) return ["svg", "image/svg+xml"];
  return ["bin", "application/octet-stream"];
}

// The namespace declarations and version of a root element, as attribute text.
function rootAttrs(root: Element, extra: Element[] = []): string {
  const seen = new Map<string, string>();
  for (const el of [root, ...extra]) for (const a of Array.from(el.attributes)) if (a.name.startsWith("xmlns") && !seen.has(a.name)) seen.set(a.name, a.value);
  const ver = root.getAttributeNS(NS_OFFICE, "version") || "1.3";
  return [...seen].map(([k, v]) => ` ${k}="${v.replace(/&/g, "&amp;").replace(/"/g, "&quot;")}"`).join("") + ` office:version="${ver}"`;
}
// A root element with these declarations and the given children. Built in one document so the
// serializer keeps the ODF prefixes (a detached element's attributes get generated ones).
function rootWith(tag: string, attrs: string, inner: (Element | undefined)[]): Element {
  const d = parse(`<office:${tag}${attrs}/>`);
  for (const e of inner) if (e) d.documentElement.appendChild(d.importNode(e, true));
  return d.documentElement;
}
const wrapXml = (tag: string, attrs: string, inner: (Element | undefined)[]): string =>
  `<?xml version="1.0" encoding="UTF-8"?>\n${ser(rootWith(tag, attrs, inner))}`;

/** True when `bytes` is a flat OpenDocument text document. */
export function isFlatOdtBytes(bytes: Uint8Array): boolean {
  const h = new TextDecoder().decode(bytes.subarray(0, 4096)).replace(/^﻿/, "").trimStart();
  return h.startsWith("<") && /<office:document[\s>]/.test(h) && /opendocument\.text/.test(h);
}

// The office:document an element belongs to (a nested one inside a draw:object, or the root).
const ownerDoc = (el: Element): Element | null => {
  for (let p = el.parentElement; p; p = p.parentElement) if (p.localName === "document" && p.namespaceURI === NS_OFFICE) return p;
  return null;
};

/** Split a flat ODF document element into package parts under `dir` ("" or "Object 1/"). */
function splitDocument(root: Element, dir: string, files: Zippable, manifest: [string, string][]): void {
  let n = 0;
  const free = (base: string, ext: string): string => {
    let p: string;
    do p = `${dir}${base}${++n}${ext}`; while (p in files);
    return p;
  };
  // Inline pictures to Pictures/ files.
  for (const bd of Array.from(root.getElementsByTagNameNS(NS_OFFICE, "binary-data"))) {
    const host = bd.parentElement;
    if (!host || ownerDoc(bd) !== root) continue;
    let bytes: Uint8Array;
    try { bytes = b64decode(bd.textContent ?? ""); } catch { continue; }
    const isOle = host.localName === "object-ole";
    const [ext, mime] = isOle ? ["", "application/vnd.sun.star.oleobject"] : picKind(bytes);
    const path = isOle ? free("Object ", "") : free("Pictures/flat", `.${ext}`);
    files[path] = bytes;
    manifest.push([path, mime]);
    host.setAttributeNS(NS_XLINK, "xlink:href", path.slice(dir.length));
    if (!host.getAttributeNS(NS_XLINK, "type")) host.setAttributeNS(NS_XLINK, "xlink:type", "simple");
    host.setAttributeNS(NS_XLINK, "xlink:show", "embed");
    host.setAttributeNS(NS_XLINK, "xlink:actuate", "onLoad");
    bd.remove();
  }
  // Embedded objects (charts, formulas): a nested office:document or a bare math:math.
  for (const obj of Array.from(root.getElementsByTagNameNS(NS_DRAW, "object"))) {
    const sub = Array.from(obj.children)[0];
    if (!sub || obj.getAttributeNS(NS_XLINK, "href") || ownerDoc(obj) !== root) continue;
    const odir = free("Object ", "/");
    if (sub.localName === "document" && sub.namespaceURI === NS_OFFICE) {
      splitDocument(sub, odir, files, manifest);
    } else {
      files[`${odir}content.xml`] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>\n${ser(sub)}`);
      manifest.push([odir, "application/vnd.oasis.opendocument.formula"], [`${odir}content.xml`, "text/xml"]);
    }
    sub.remove();
    obj.setAttributeNS(NS_XLINK, "xlink:href", `./${odir.slice(dir.length, -1)}`);
    obj.setAttributeNS(NS_XLINK, "xlink:type", "simple");
    obj.setAttributeNS(NS_XLINK, "xlink:show", "embed");
    obj.setAttributeNS(NS_XLINK, "xlink:actuate", "onLoad");
  }
  const attrs = rootAttrs(root);
  const meta = kid(root, "meta"), settings = kid(root, "settings"), scripts = kid(root, "scripts");
  const fonts = kid(root, "font-face-decls"), styles = kid(root, "styles"), auto = kid(root, "automatic-styles");
  const master = kid(root, "master-styles"), body = kid(root, "body");
  // Automatic styles serve both halves; a part ignores the ones it does not use.
  files[`${dir}content.xml`] = strToU8(wrapXml("document-content", attrs, [scripts, fonts, auto, body]));
  files[`${dir}styles.xml`] = strToU8(wrapXml("document-styles", attrs, [fonts, styles, auto, master]));
  if (meta) files[`${dir}meta.xml`] = strToU8(wrapXml("document-meta", attrs, [meta]));
  if (settings) files[`${dir}settings.xml`] = strToU8(wrapXml("document-settings", attrs, [settings]));
  const mt = root.getAttributeNS(NS_OFFICE, "mimetype") || MT_TEXT;
  manifest.push([dir || "/", mt]);
  for (const p of ["content.xml", "styles.xml", "meta.xml", "settings.xml"]) if (`${dir}${p}` in files) manifest.push([`${dir}${p}`, "text/xml"]);
}

/** A flat .fodt as the bytes of the equivalent zipped .odt. */
export function fodtToOdt(bytes: Uint8Array): Uint8Array {
  const doc = parse(new TextDecoder().decode(bytes).replace(/^﻿/, ""));
  const root = doc.documentElement;
  if (root.localName !== "document" || root.namespaceURI !== NS_OFFICE) throw new Error("This file is not a flat OpenDocument text document.");
  const files: Zippable = {};
  const manifest: [string, string][] = [];
  splitDocument(root, "", files, manifest);
  const entries = manifest
    .sort((a, b) => (a[0] === "/" ? -1 : b[0] === "/" ? 1 : 0))
    .map(([p, m]) => ` <manifest:file-entry manifest:full-path="${p.replace(/&/g, "&amp;").replace(/"/g, "&quot;")}" manifest:media-type="${m}"${p === "/" ? ' manifest:version="1.3"' : ""}/>`)
    .join("\n");
  return zipSync({
    mimetype: [strToU8(MT_TEXT), { level: 0 }],
    ...files,
    "META-INF/manifest.xml": strToU8(`<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n${entries}\n</manifest:manifest>`),
  });
}

// Attributes that name an automatic style (or page layout) of the same part.
const isStyleRef = (a: Attr): boolean => /style-name$|^page-layout-name$/.test(a.localName) && a.localName !== "parent-style-name";

/** Join the parts under `dir` of an unzipped package into one office:document element string. */
function joinDocument(files: Record<string, Uint8Array>, dir: string, mimetype: string): string {
  const read = (p: string): Document | undefined => (files[`${dir}${p}`] ? parse(strFromU8(files[`${dir}${p}`]!)) : undefined);
  const content = read("content.xml");
  if (!content) throw new Error("This document has no content.xml.");
  const styles = read("styles.xml"), meta = read("meta.xml"), settings = read("settings.xml");
  const croot = content.documentElement, sroot = styles?.documentElement;
  // Automatic styles of styles.xml whose names content.xml also uses get a fresh name.
  const cAuto = kid(croot, "automatic-styles"), sAuto = kid(sroot, "automatic-styles");
  const taken = new Set(Array.from(cAuto?.children ?? []).map((s) => s.getAttribute("style:name") ?? ""));
  const rename = new Map<string, string>();
  for (const s of Array.from(sAuto?.children ?? [])) {
    const name = s.getAttribute("style:name");
    if (!name || !taken.has(name) || s.localName === "page-layout") continue;
    let nn = `M${name}`;
    while (taken.has(nn) || rename.has(nn)) nn = `M${nn}`;
    rename.set(name, nn);
    taken.add(nn);
  }
  const fix = (el: Element | undefined): void => {
    if (!el || !rename.size) return;
    for (const e of [el, ...Array.from(el.getElementsByTagName("*"))]) {
      for (const a of Array.from(e.attributes)) if ((isStyleRef(a) || (a.localName === "name" && e.parentElement === sAuto)) && rename.has(a.value)) a.value = rename.get(a.value)!;
    }
  };
  fix(sAuto);
  fix(kid(sroot, "master-styles"));
  // Pictures and objects inline.
  const inline = (part: Element | undefined): void => {
    if (!part) return;
    for (const el of Array.from(part.getElementsByTagName("*"))) {
      const href = el.getAttributeNS(NS_XLINK, "href");
      if (!href || /^[a-z]+:|^\.\.\//i.test(href)) continue;
      const path = `${dir}${href.replace(/^\.\//, "")}`;
      if (el.localName === "object" && el.namespaceURI === NS_DRAW) {
        const odir = `${path.replace(/\/$/, "")}/`;
        if (!files[`${odir}content.xml`]) continue;
        const sub = parse(strFromU8(files[`${odir}content.xml`]!)).documentElement;
        const media = manifestType(files, odir) ?? "";
        const xml = sub.namespaceURI === NS_OFFICE ? joinDocument(files, odir, media) : ser(sub);
        el.appendChild(el.ownerDocument.importNode(parse(xml).documentElement, true));
      } else if (files[path]) {
        const bd = el.ownerDocument.createElementNS(NS_OFFICE, "office:binary-data");
        bd.textContent = b64encode(files[path]!);
        el.appendChild(bd);
      } else continue;
      for (const n of ["href", "type", "show", "actuate"]) el.removeAttributeNS(NS_XLINK, n);
    }
  };
  inline(kid(croot, "body"));
  inline(kid(sroot, "styles"));
  inline(kid(sroot, "master-styles"));
  // Font declarations of both parts, each name once.
  const fonts = kid(croot, "font-face-decls") ?? kid(sroot, "font-face-decls");
  const other = fonts === kid(croot, "font-face-decls") ? kid(sroot, "font-face-decls") : undefined;
  if (fonts && other) {
    const have = new Set(Array.from(fonts.children).map((f) => f.getAttribute("style:name")));
    for (const f of Array.from(other.children)) if (!have.has(f.getAttribute("style:name"))) fonts.appendChild(fonts.ownerDocument.importNode(f, true));
  }
  // One automatic-styles: content's, plus the styles part's.
  let auto = cAuto;
  if (sAuto?.children.length) {
    if (!auto) auto = sAuto;
    else for (const s of Array.from(sAuto.children)) auto.appendChild(auto.ownerDocument.importNode(s, true));
  }
  const attrs = rootAttrs(croot, [sroot, meta?.documentElement, settings?.documentElement].filter(Boolean) as Element[]);
  const parts = [kid(meta?.documentElement, "meta"), kid(settings?.documentElement, "settings"), kid(croot, "scripts"), fonts, kid(sroot, "styles"), auto, kid(sroot, "master-styles"), kid(croot, "body")];
  return ser(rootWith("document", `${attrs} office:mimetype="${mimetype}"`, parts));
}

function manifestType(files: Record<string, Uint8Array>, path: string): string | undefined {
  const mf = files["META-INF/manifest.xml"];
  if (!mf) return undefined;
  const d = parse(strFromU8(mf));
  for (const e of Array.from(d.getElementsByTagName("manifest:file-entry"))) if (e.getAttribute("manifest:full-path") === path) return e.getAttribute("manifest:media-type") ?? undefined;
  return undefined;
}

/** A zipped .odt as a flat .fodt document. */
export function odtToFodt(bytes: Uint8Array | Record<string, Uint8Array>): Uint8Array {
  const files = bytes instanceof Uint8Array ? unzipSync(bytes) : bytes;
  return strToU8(`<?xml version="1.0" encoding="UTF-8"?>\n${joinDocument(files, "", MT_TEXT)}\n`);
}
