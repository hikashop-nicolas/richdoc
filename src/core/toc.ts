// Table of contents options, kept on the TOC element (data-toc-*) and turned into Word's TOC
// field switches by the docx and .doc writers. A TOC read with its own instruction keeps it
// until its options are changed in the editor.

export interface TocOptions {
  levels: number; // headings 1..levels are listed
  pages: boolean; // page numbers shown
  leader: "dot" | "none"; // what fills the gap before the page number
  links: boolean; // entries link to their headings
}

const DEFAULTS: TocOptions = { levels: 3, pages: true, leader: "dot", links: true };

/** Options from a TOC field instruction (TOC \o "1-3" \h \n ...). */
export function tocOptionsFromInstr(instr: string): TocOptions {
  const o = /\\o\s+"?\s*(\d)\s*-\s*(\d)/.exec(instr);
  return {
    levels: o ? Math.min(9, Math.max(1, Number(o[2]))) : DEFAULTS.levels,
    pages: !/\\n\b/.test(instr),
    leader: "dot",
    links: /\\h\b/.test(instr),
  };
}

/** Whether the options were set in the editor (the element then decides the switches). */
export const tocEdited = (el: Element): boolean => el.hasAttribute("data-toc-levels");

/** A TOC element's options: set in the editor, else from its instruction, else the defaults. */
export function tocOptions(el: Element): TocOptions {
  if (!tocEdited(el)) {
    const instr = el.getAttribute("data-field-instr");
    return instr ? tocOptionsFromInstr(instr) : { ...DEFAULTS };
  }
  return {
    levels: Math.min(9, Math.max(1, Number(el.getAttribute("data-toc-levels")) || DEFAULTS.levels)),
    pages: !el.hasAttribute("data-toc-nopages"),
    leader: el.getAttribute("data-toc-leader") === "none" ? "none" : "dot",
    links: !el.hasAttribute("data-toc-nolinks"),
  };
}

export function setTocOptions(el: Element, o: TocOptions): void {
  el.setAttribute("data-toc-levels", String(o.levels));
  el.toggleAttribute("data-toc-nopages", !o.pages);
  if (o.leader === "none") el.setAttribute("data-toc-leader", "none"); else el.removeAttribute("data-toc-leader");
  el.toggleAttribute("data-toc-nolinks", !o.links);
}

/** The TOC field instruction for an element, padded with spaces as Word writes it. */
export function tocInstr(el: Element): string {
  const own = el.getAttribute("data-field-instr");
  if (own && !tocEdited(el)) return ` ${own.trim()} `;
  const o = tocOptions(el);
  const label = own ? /\\c\s+("[^"]+"|\S+)/i.exec(own) : null; // a table of figures keeps its label
  if (label) return ` TOC${o.links ? " \\h" : ""} \\z \\c ${label[1]}${o.pages ? "" : " \\n"} `;
  return ` TOC \\o "1-${o.levels}"${o.links ? " \\h" : ""} \\z \\u${o.pages ? "" : " \\n"} `;
}
