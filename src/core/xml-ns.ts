// Namespace declarations for written XML parts. Nodes made with createElementNS /
// setAttributeNS in a namespace the part's root does not declare are serialized with
// generated prefixes (ns1:...) or per-element xmlns attributes; readers expect the usual
// prefixes, declared once on the root.

const XMLNS = "http://www.w3.org/2000/xmlns/";
const XML = "http://www.w3.org/XML/1998/namespace";

/** Declare on the root every prefix used below it that the root does not declare yet. */
export function declareNamespaces(root: Element): void {
  const have = new Map<string, string>();
  for (const a of Array.from(root.attributes)) {
    if (a.name.startsWith("xmlns:")) have.set(a.name.slice(6), a.value);
  }
  const want = (prefix: string | null, uri: string | null) => {
    if (!prefix || !uri || uri === XMLNS || uri === XML || prefix === "xmlns") return;
    if (!have.has(prefix)) {
      have.set(prefix, uri);
      root.setAttributeNS(XMLNS, `xmlns:${prefix}`, uri);
    }
  };
  // Iterative: a deeply nested part (thousands of nested tables) must not overflow the stack.
  const stack: Element[] = [root];
  while (stack.length) {
    const el = stack.pop()!;
    want(el.prefix, el.namespaceURI);
    for (const a of Array.from(el.attributes)) want(a.prefix, a.namespaceURI);
    for (let c = el.lastElementChild; c; c = c.previousElementSibling) stack.push(c);
  }
}

const escText = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const escAttr = (s: string): string => escText(s).replace(/"/g, "&quot;").replace(/\t/g, "&#9;").replace(/\n/g, "&#10;").replace(/\r/g, "&#13;");

/** Serialize without recursion (elements, attributes, text, CDATA, comments, PIs), for trees
    too deep for XMLSerializer. Prefixes used below the root but declared above it are declared
    on the root, plus any `rootDecls` ("xmlns:p" -> uri) it lacks. */
export function serializeFlat(node: Document | Element, rootDecls: Record<string, string> = {}): string {
  const root = node.nodeType === 9 ? (node as Document).documentElement : (node as Element);
  if (!root) return "";
  const decl = new Map<string, string>(Object.entries(rootDecls));
  const own = new Set(Array.from(root.attributes).filter((a) => a.name.startsWith("xmlns")).map((a) => a.name));
  const out: string[] = [];
  type Item = Node | string;
  const stack: Item[] = [root];
  let rootAt = -1;
  while (stack.length) {
    const it = stack.pop()!;
    if (typeof it === "string") { out.push(it); continue; }
    if (it.nodeType === 3) { out.push(escText(it.nodeValue ?? "")); continue; }
    if (it.nodeType === 4) { out.push(`<![CDATA[${it.nodeValue ?? ""}]]>`); continue; }
    if (it.nodeType === 8) { out.push(`<!--${it.nodeValue ?? ""}-->`); continue; }
    if (it.nodeType === 7) { out.push(`<?${(it as ProcessingInstruction).target} ${it.nodeValue ?? ""}?>`); continue; }
    if (it.nodeType !== 1) continue;
    const el = it as Element;
    if (el.prefix && el.namespaceURI && !decl.has(`xmlns:${el.prefix}`)) decl.set(`xmlns:${el.prefix}`, el.namespaceURI);
    let tag = `<${el.tagName}`;
    for (const a of Array.from(el.attributes)) {
      if (a.prefix && a.prefix !== "xmlns" && a.namespaceURI && a.namespaceURI !== XML && !decl.has(`xmlns:${a.prefix}`)) decl.set(`xmlns:${a.prefix}`, a.namespaceURI);
      tag += ` ${a.name}="${escAttr(a.value)}"`;
    }
    out.push(tag);
    if (el === root) rootAt = out.length;
    if (!el.firstChild) { out.push("/>"); continue; }
    out.push(">");
    stack.push(`</${el.tagName}>`);
    for (let c = el.lastChild; c; c = c.previousSibling) stack.push(c);
  }
  const extra = [...decl].filter(([k]) => !own.has(k)).map(([k, v]) => ` ${k}="${escAttr(v)}"`).join("");
  if (rootAt >= 0) out.splice(rootAt, 0, extra);
  return out.join("");
}

/** An XML document or element as text, its namespaces declared on its root first. */
export function serializeXml(node: Document | Element): string {
  const root = node.nodeType === 9 ? (node as Document).documentElement : (node as Element);
  if (root) declareNamespaces(root);
  try {
    return new XMLSerializer().serializeToString(node);
  } catch (e) {
    if (!(e instanceof RangeError)) throw e;
    return serializeFlat(node);
  }
}
