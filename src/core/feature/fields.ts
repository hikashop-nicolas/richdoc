// Field decoration: the pass that recomputes every computed field's text after a reflow. It owns
// page-number / page-count fields, caption sequence numbers, cross-reference text (heading / bookmark
// / caption text, page number, or above/below), and the table-of-contents rebuild. Pure DOM over the
// editable body; the only outward effect is asking for one more reflow when a TOC's height changed.
import { tocOptions } from "../toc";
import { t } from "../i18n";
import { renumberLists } from "../listnum";
import { labelStyledLists } from "../liststyle";
import { numFmtOf } from "../fieldfmt";
import { formatPageNumber } from "../util";

export interface FieldsDeps {
  doc: HTMLElement; // the editable body
  scheduleReflow: () => void; // a TOC rebuild can change page heights; settle pagination once more
  formatPage: (n: number, fmt?: string) => string; // a 1-based page number per the restart/format, or the field's own format
}

export function setupFields(deps: FieldsDeps) {
  const { doc, scheduleReflow, formatPage } = deps;

  // Flatten a fragment to one line, inserting a space at each block boundary so a range bookmark that
  // spans paragraphs does not run its text together ("a gammadelta b"); whitespace is then collapsed.
  const BLOCK_TAGS = /^(P|H[1-6]|LI|DIV|TD|TH|BLOCKQUOTE|PRE|TR)$/;
  const fragText = (node: Node): string => {
    let out = "";
    for (const child of Array.from(node.childNodes)) {
      if (child.nodeType === 3) { out += child.textContent ?? ""; continue; }
      if (child.nodeType !== 1) continue;
      const el = child as HTMLElement;
      const block = BLOCK_TAGS.test(el.tagName);
      if (block && out && !out.endsWith(" ")) out += " ";
      out += fragText(el);
      if (block) out += " ";
    }
    return out;
  };
  // The display text for a cross-reference to `target`: a heading's text, a range bookmark's spanned
  // text, or the bookmark name as a fallback for a point bookmark.
  const xrefTargetText = (target: HTMLElement, name: string): string => {
    if (/^H[1-6]$/.test(target.tagName)) return (target.textContent ?? "").trim() || name;
    const id = target.getAttribute("data-rdoc-bm-id");
    const end = id ? (bmEnds ??= new Map(Array.from(doc.querySelectorAll<HTMLElement>(".docx-bookmark-end")).map((e) => [e.getAttribute("data-rdoc-bm-id") ?? "", e]))).get(id) ?? null : null;
    if (end && target.compareDocumentPosition(end) & Node.DOCUMENT_POSITION_FOLLOWING) {
      const r = document.createRange();
      r.setStartAfter(target);
      r.setEndBefore(end);
      const txt = fragText(r.cloneContents()).replace(/\s+/g, " ").trim();
      if (txt) return txt;
    }
    return name;
  };
  let bmEnds: Map<string, HTMLElement> | undefined; // per decorate pass
  const tocSig = new WeakMap<Element, string>();
  const decorateFields = (cardCount: number, pageStep: number, vertical: boolean): void => {
    // The 1-based page an element sits on. Guard pageStep <= 0 (e.g. before pagination has measured,
    // or a pageless view) so the division never yields Infinity in a page number.
    const pageAt = (el: HTMLElement) => (pageStep > 0 ? Math.max(1, Math.floor(el.offsetTop / pageStep) + 1) : 1);
    renumberLists(doc); // list items read from a file show their live number
    labelStyledLists(doc); // and lists styled in the editor their chosen labels
    for (const f of Array.from(doc.querySelectorAll<HTMLElement>('.docx-field[data-field="NUMPAGES"]'))) f.textContent = formatPageNumber(cardCount, numFmtOf(f.getAttribute("data-field-fmt")));
    // Every page-dependent value is read before any is written: a write between two reads would
    // lay out the whole document again for each field.
    bmEnds = undefined;
    const pageFields = Array.from(doc.querySelectorAll<HTMLElement>('.docx-field[data-field="PAGE"]'));
    const pageTexts = pageFields.map((f) => formatPage(vertical ? 1 : pageAt(f), numFmtOf(f.getAttribute("data-field-fmt"))));
    const bms = new Map<string, HTMLElement>();
    for (const e of Array.from(doc.querySelectorAll<HTMLElement>("[data-rdoc-bm]"))) { const n = e.getAttribute("data-rdoc-bm")!; if (!bms.has(n)) bms.set(n, e); }
    const xrefs = Array.from(doc.querySelectorAll<HTMLElement>(".docx-xref"));
    const xrefPages = xrefs.map((x) => { const name = x.getAttribute("data-rdoc-xref"); const tg = name ? bms.get(name) : undefined; return tg && x.getAttribute("data-rdoc-xref-fmt") === "page" && !vertical ? String(pageAt(tg)) : ""; });
    pageFields.forEach((f, k) => { if (f.textContent !== pageTexts[k]) f.textContent = pageTexts[k]!; });
    // Caption numbers: number each sequence (data-seq) on its own, in document order.
    const seqCounts = new Map<string, number>();
    for (const s of Array.from(doc.querySelectorAll<HTMLElement>('.docx-field[data-field="seq"]'))) {
      const n = (seqCounts.get(s.getAttribute("data-seq") || "") ?? 0) + 1;
      seqCounts.set(s.getAttribute("data-seq") || "", n);
      if (s.textContent !== String(n)) s.textContent = String(n);
    }
    // Cross-references: recompute each xref's text from its target (a heading or bookmark carrying
    // the matching data-rdoc-bm) - its text, or its page number for the "page" format.
    xrefs.forEach((x, k) => {
      const name = x.getAttribute("data-rdoc-xref");
      const target = name ? bms.get(name) : undefined;
      if (!target) return;
      const fmt = x.getAttribute("data-rdoc-xref-fmt");
      let text: string;
      if (fmt === "page") text = vertical ? "1" : xrefPages[k]!;
      else if (fmt === "direction") text = x.compareDocumentPosition(target) & Node.DOCUMENT_POSITION_FOLLOWING ? t("refBelow") : t("refAbove");
      else text = xrefTargetText(target, name!);
      if (text && x.textContent !== text) x.textContent = text;
    });
    let needReflow = false;
    // The paginator may split a tall TOC into sibling fragments (data-rdoc-tsplit); treat a group
    // as one, keyed by its first fragment. When the entries change we merge the fragments back and
    // rebuild the whole TOC (the next reflow re-splits it); when unchanged we leave the split in place.
    const seenToc = new Set<Element>();
    for (const first of Array.from(doc.querySelectorAll<HTMLElement>(".docx-field-toc"))) {
      if (seenToc.has(first)) continue;
      const gid = first.getAttribute("data-rdoc-tsplit");
      const frags = gid ? Array.from(doc.querySelectorAll<HTMLElement>(`.docx-field-toc[data-rdoc-tsplit="${gid}"]`)) : [first];
      frags.forEach((f) => seenToc.add(f));
      const toc = frags[0]!;
      // The headings the TOC's levels take in, with or without their page numbers.
      const opts = tocOptions(toc);
      const sel = Array.from({ length: Math.min(6, opts.levels) }, (_, k) => `h${k + 1}`).join(",");
      const headings = Array.from(doc.querySelectorAll<HTMLElement>(sel)).filter((h) => !h.closest(".docx-field-toc"));
      const pageOf = (el: HTMLElement) => (vertical || !opts.pages ? "" : String(pageAt(el)));
      const sig = `${cardCount}|${opts.levels}|${opts.pages}|` + headings.map((h) => `${h.tagName}:${h.textContent}`).join("|");
      // A file's TOC listing entries we cannot rebuild (no headings) keeps its own rows.
      if (!headings.length && toc.querySelector(".docx-field-toc-row")) continue;
      if (tocSig.get(toc) === sig) {
        // Same entries: refresh page numbers in place, without a rebuild or another reflow (a
        // rebuild could change the TOC height and the pages again, looping forever).
        const pages = frags.flatMap((f) => Array.from(f.querySelectorAll<HTMLElement>(".docx-field-toc-page")));
        if (pages.length === headings.length) {
          const vals = headings.map(pageOf); // all reads, then the writes
          vals.forEach((v, k) => { if (pages[k]!.textContent !== v) pages[k]!.textContent = v; });
          continue;
        }
      }
      tocSig.set(toc, sig);
      needReflow = true;
      const headingPages = headings.map(pageOf); // read before the rebuild writes
      for (let k = 1; k < frags.length; k++) frags[k]!.remove(); // discard split fragments; rebuild whole
      toc.removeAttribute("data-rdoc-tsplit");
      toc.replaceChildren();
      if (!headings.length) {
        const e = document.createElement("div");
        e.className = "docx-field-toc-empty";
        e.textContent = t("tocEmpty");
        toc.appendChild(e);
        continue;
      }
      // A TOC read from a file has its title, if any, in a paragraph of its own.
      if (!toc.hasAttribute("data-rdoc-toc-notitle")) {
        const title = document.createElement("div");
        title.className = "docx-field-toc-title";
        title.textContent = t("tocTitle");
        toc.appendChild(title);
      }
      for (const [k, h] of headings.entries()) {
        const row = document.createElement("div");
        row.className = `docx-field-toc-row toc-${h.tagName.toLowerCase()}`;
        const txt = document.createElement("span");
        txt.className = "docx-field-toc-text";
        txt.textContent = h.textContent || "";
        const pg = document.createElement("span");
        pg.className = "docx-field-toc-page";
        pg.textContent = headingPages[k]!;
        row.append(txt, pg);
        toc.appendChild(row);
      }
    }
    if (needReflow) scheduleReflow(); // TOC height changed; one more pass settles pagination
  };

  return { decorateFields };
}
