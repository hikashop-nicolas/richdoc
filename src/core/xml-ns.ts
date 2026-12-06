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
  const walk = (el: Element) => {
    want(el.prefix, el.namespaceURI);
    for (const a of Array.from(el.attributes)) want(a.prefix, a.namespaceURI);
    for (let c = el.firstElementChild; c; c = c.nextElementSibling) walk(c);
  };
  walk(root);
}

/** An XML document or element as text, its namespaces declared on its root first. */
export function serializeXml(node: Document | Element): string {
  const root = node.nodeType === 9 ? (node as Document).documentElement : (node as Element);
  if (root) declareNamespaces(root);
  return new XMLSerializer().serializeToString(node);
}
