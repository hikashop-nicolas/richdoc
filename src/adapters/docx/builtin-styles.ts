// Word-like definitions for built-in styles a saved file uses but does not define (ECMA-376
// 17.7.4). Ids and names are Word's; "Normal" in basedOn/next is remapped by the caller.

type Builtin = { type: "paragraph" | "character" | "table" | "numbering"; name: string; body: string };

const HIDDEN = `<w:semiHidden/><w:unhideWhenUsed/>`;
const para = (name: string, prio: number, extra: string, pPr: string, rPr: string, next = true): Builtin => ({
  type: "paragraph",
  name,
  body: `<w:basedOn w:val="Normal"/>${next ? `<w:next w:val="Normal"/>` : ""}<w:uiPriority w:val="${prio}"/>${extra}${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}`,
});
const char = (name: string, prio: number, extra: string, rPr: string): Builtin => ({
  type: "character",
  name,
  body: `<w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="${prio}"/>${extra}<w:rPr>${rPr}</w:rPr>`,
});
const sz = (half: number) => `<w:sz w:val="${half}"/><w:szCs w:val="${half}"/>`;
const SINGLE = `<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>`;
// Heading sizes match the .doc writer and the editor's h1..h6 (2em, 1.5em, ...).
const HEADING_SIZE = [48, 36, 28, 24, 22, 20, 20, 20, 20];

export const BUILTIN_STYLES: Record<string, Builtin> = {
  Normal: { type: "paragraph", name: "Normal", body: `<w:qFormat/>` },
  DefaultParagraphFont: { type: "character", name: "Default Paragraph Font", body: `<w:uiPriority w:val="1"/>${HIDDEN}` },
  TableNormal: {
    type: "table",
    name: "Normal Table",
    body: `<w:uiPriority w:val="99"/>${HIDDEN}<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>`,
  },
  NoList: { type: "numbering", name: "No List", body: `<w:uiPriority w:val="99"/>${HIDDEN}` },
  Title: para("Title", 10, `<w:qFormat/>`, `<w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>`, `<w:kern w:val="28"/>${sz(56)}`),
  Subtitle: para("Subtitle", 11, `<w:qFormat/>`, `<w:spacing w:after="160"/>`, `<w:color w:val="5A5A5A"/>${sz(24)}`),
  ListParagraph: para("List Paragraph", 34, `<w:qFormat/>`, `<w:ind w:left="720"/><w:contextualSpacing/>`, "", false),
  NoSpacing: { type: "paragraph", name: "No Spacing", body: `<w:uiPriority w:val="1"/><w:qFormat/><w:pPr>${SINGLE}</w:pPr>` },
  Quote: para("Quote", 29, `<w:qFormat/>`, `<w:spacing w:before="200" w:after="160"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/>`, `<w:i/><w:iCs/><w:color w:val="404040"/>`),
  IntenseQuote: para("Intense Quote", 30, `<w:qFormat/>`, `<w:pBdr><w:top w:val="single" w:sz="4" w:space="10" w:color="4472C4"/><w:bottom w:val="single" w:sz="4" w:space="10" w:color="4472C4"/></w:pBdr><w:spacing w:before="360" w:after="360"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/>`, `<w:i/><w:iCs/><w:color w:val="4472C4"/>`),
  Caption: para("caption", 35, `${HIDDEN}<w:qFormat/>`, `<w:spacing w:after="200" w:line="240" w:lineRule="auto"/>`, `<w:i/><w:iCs/><w:color w:val="44546A"/>${sz(18)}`),
  Header: para("header", 99, `<w:unhideWhenUsed/>`, `<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs>${SINGLE}`, "", false),
  Footer: para("footer", 99, `<w:unhideWhenUsed/>`, `<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs>${SINGLE}`, "", false),
  FootnoteText: para("footnote text", 99, HIDDEN, SINGLE, sz(20), false),
  EndnoteText: para("endnote text", 99, HIDDEN, SINGLE, sz(20), false),
  CommentText: para("annotation text", 99, HIDDEN, `<w:spacing w:line="240" w:lineRule="auto"/>`, sz(20), false),
  FootnoteReference: char("footnote reference", 99, HIDDEN, `<w:vertAlign w:val="superscript"/>`),
  EndnoteReference: char("endnote reference", 99, HIDDEN, `<w:vertAlign w:val="superscript"/>`),
  CommentReference: char("annotation reference", 99, HIDDEN, sz(16)),
  Hyperlink: char("Hyperlink", 99, `<w:unhideWhenUsed/>`, `<w:color w:val="0563C1"/><w:u w:val="single"/>`),
  Strong: char("Strong", 22, `<w:qFormat/>`, `<w:b/><w:bCs/>`),
  Emphasis: char("Emphasis", 20, `<w:qFormat/>`, `<w:i/><w:iCs/>`),
  TableGrid: {
    type: "table",
    name: "Table Grid",
    body: `<w:basedOn w:val="TableNormal"/><w:uiPriority w:val="39"/><w:pPr>${SINGLE}</w:pPr><w:tblPr><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("")}</w:tblBorders></w:tblPr>`,
  },
  TOCHeading: { type: "paragraph", name: "TOC Heading", body: `<w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:outlineLvl w:val="9"/></w:pPr>` },
};
for (let n = 1; n <= 9; n++) {
  BUILTIN_STYLES[`Heading${n}`] = para(`heading ${n}`, 9, n > 1 ? `${HIDDEN}<w:qFormat/>` : `<w:qFormat/>`, `<w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="60"/><w:outlineLvl w:val="${n - 1}"/>`, `<w:b/><w:bCs/>${n === 2 || n === 5 ? "<w:i/><w:iCs/>" : ""}${sz(HEADING_SIZE[n - 1]!)}`);
  BUILTIN_STYLES[`TOC${n}`] = para(`toc ${n}`, 39, `<w:unhideWhenUsed/>`, `<w:spacing w:after="100"/>${n > 1 ? `<w:ind w:left="${(n - 1) * 220}"/>` : ""}`, "");
}

/** The w:style XML for a built-in id, with Normal mapped to the file's default paragraph style ("" drops basedOn/next). */
export function builtinStyleXml(id: string, normalId: string, isDefault = false): string | null {
  const b = BUILTIN_STYLES[id];
  if (!b) return null;
  const body = b.body.replace(/<w:(basedOn|next) w:val="Normal"\/>/g, (_m, tag: string) => (normalId ? `<w:${tag} w:val="${normalId}"/>` : ""));
  return `<w:style w:type="${b.type}"${isDefault ? ` w:default="1"` : ""} w:styleId="${id}"><w:name w:val="${b.name}"/>${body}</w:style>`;
}
