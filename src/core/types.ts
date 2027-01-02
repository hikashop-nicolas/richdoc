// The contract between the shared engine (core/editor.ts) and a per-format adapter.
// The engine knows nothing about OOXML/ODF; the adapter knows nothing about the toolbar.

/** One emoji reaction on a comment, with the people who reacted. */
export interface CommentReaction {
  emoji: string;
  people: string[];
}

/** A single comment (top-level or a reply). */
export interface CommentEntry {
  id: string;
  author: string;
  date: string;
  text: string;
  reactions: CommentReaction[];
  paraId: string; // threading key (last paragraph id of the comment)
}

/** A top-level comment plus its nested replies. */
export interface CommentThread extends CommentEntry {
  replies: CommentEntry[];
  resolved: boolean;
}

/** How a floating image sits relative to the text. Absent on the element = "inline". */
export type ImageWrap = "square" | "tight" | "topbottom" | "behind" | "front";
/** A floating picture's or shape's reference: the page, its margins, or its paragraph. */
export type FloatRef = "page" | "margin" | "para";

/** A floating image's wrap mode, alignment, absolute px offset (behind/front), and the
 *  distance (px) kept clear of the text on each side. */
export interface ImageLayout {
  wrap: ImageWrap;
  align: "left" | "center" | "right";
  x: number; // px offset from the anchor (behind/front, or a wrapped image whose H is offset-placed)
  y: number; // px offset from the anchor (behind/front, or a wrapped image whose V is offset-placed)
  dist?: { t: number; r: number; b: number; l: number }; // wrap padding; omitted = adapter default
  // A wrapped (square/tight/topbottom) image whose horizontal / vertical position is an absolute
  // offset rather than alignment. Each axis is independent (Word commonly aligns H but offsets V).
  // Rendered float-approximate, but the offset axes round-trip instead of snapping to alignment.
  absX?: boolean;
  /** Its stacking order among floating pictures and shapes (higher is on top). */
  z?: number;
  /** What its offsets are from (behind / in front): across, the page or its margins (or its
   *  paragraph); down, the page, its margins or its paragraph. Unset: margins and paragraph. */
  relh?: FloatRef;
  relv?: FloatRef;
  absY?: boolean;
}

/** A named default page size used when a document carries no geometry of its own. */
export type PageSizeName = "a4" | "letter";

/** Physical page size and margins, in CSS pixels at 96 dpi. A view concern only. */
/** A uniform page border (same on all four sides), drawn inset from the page edge. */
export interface PageBorder {
  style: string; // CSS border-style: solid | double | dashed | dotted
  widthPx: number;
  color: string; // 6-hex, no leading #
  spacePt?: number; // offset from the page edge in points (docx w:space), kept for round-trip
}

export interface PageGeometry {
  widthPx: number;
  heightPx: number;
  margin: { top: number; right: number; bottom: number; left: number };
  /** Header / footer distance from the page edge (docx w:pgMar header, footer): the body starts
      below whichever of the band and the margin reaches further. Absent: bands add to the margin. */
  headerFromPx?: number;
  footerFromPx?: number;
  /** A border drawn around the whole page (docx w:pgBorders, odt page-layout fo:border). */
  pageBorder?: PageBorder;
  /** Restart page numbering at this value (docx w:pgNumType@w:start; docx only). */
  pageNumStart?: number;
  /** Page-number format: decimal | lowerRoman | upperRoman | lowerLetter | upperLetter. */
  pageNumFormat?: string;
  /** Show line numbers in the margin (docx w:lnNumType, odt text:linenumbering-configuration). */
  lineNumbers?: boolean;
  /** Number every Nth line (docx w:countBy, odt text:increment); 1 = every line. */
  lineNumberInterval?: number;
  /** Where the count restarts (docx w:restart; odt supports newPage / continuous only). */
  lineNumberRestart?: "continuous" | "newPage" | "newSection";
  /** Starting line number (docx w:lnNumType@w:start); round-tripped, no dedicated control. */
  lineNumberStart?: number;
  /** Line grid pitch (docx w:docGrid of type lines): paragraphs without their own line spacing
      advance by this many px per line. View-only, never written back. */
  linePitchPx?: number;
  /** Vertical alignment of page content (docx w:vAlign; docx only). "top" = default. */
  pageVAlign?: "top" | "center" | "both" | "bottom";
  /** Top-to-bottom, right-to-left text (Japanese tategaki) when true. */
  vertical?: boolean;
  /** Horizontal right-to-left text (Arabic/Hebrew) when true. Ignored if `vertical`. */
  rtl?: boolean;
  /** Number of text columns on the (single) section; >1 renders multi-column. */
  columns?: number;
  /** Gap between columns, in px. */
  columnGapPx?: number;
  /** Different first-page header/footer (docx w:titlePg, odt first-page master). */
  titlePage?: boolean;
  /** Different odd & even page header/footer (docx w:evenAndOddHeaders, odt *-left). */
  evenOdd?: boolean;
  /** How the (final) section starts; absent = on a new page. */
  start?: SectionStart;
  /** A line between columns (docx w:cols@w:sep, odt style:column-sep, doc sprmSLBetween). */
  colSep?: boolean;
  /** Unequal columns: each column's width and the space after it, in px. */
  colWidths?: number[];
  colSpaces?: number[];
  /** Binding gutter in px, added to the inside margin. */
  gutter?: number;
  /** Mirror margins on facing pages (document-level): left/right become inside/outside. */
  mirrorMargins?: boolean;
  /** The page colour, 6-hex without # (document-level). */
  pageColor?: string;
  /** Footnote / endnote number formats (document-level; seeded from RichDoc.noteFormats). */
  noteFmt?: { footnote?: string; endnote?: string };
}

/** The section and page setup options a format can hold. */
export interface PageOptions {
  starts: SectionStart[]; // section break types it can save
  columnBreak: boolean;
  colSep: boolean;
  colWidths: boolean;
  gutter: boolean;
  hfDistance: boolean;
  mirror: boolean;
  pageColor: boolean;
  noteFormat: boolean;
}

/** How a section starts: on a new page (the default), on the same page, or on the next odd / even page. */
export type SectionStart = "nextPage" | "continuous" | "evenPage" | "oddPage";

/** The editable model the engine renders: body + header/footer HTML, comments, fonts. */
export interface RichDoc {
  body: string;
  /** When `body` holds only the first blocks: renders the next ones, about `maxChars` of
      text (all of them without it), and "" once every block is out. */
  bodyRest?: (maxChars?: number) => string;
  header: string;
  footer: string;
  headerPath?: string; // adapter-specific key of the header part, for write-back
  footerPath?: string;
  /** First-page and even-page header/footer variants (the default lives in header/footer above).
      Present only when the document declares them; `path` is the adapter write-back key. */
  headerFirst?: { html: string; path?: string };
  footerFirst?: { html: string; path?: string };
  headerEven?: { html: string; path?: string };
  footerEven?: { html: string; path?: string };
  /** Distinct per-section header/footer parts, keyed by an opaque key that a section's boundary
      paragraph carries (data-rdoc-secheaderkey / data-rdoc-secfooterkey). `path` is the
      adapter-specific write-back key (docx: the real part path; odt: "header@<master>"). */
  sectionBands?: Record<string, { html: string; path: string }>;
  /** Footnote / endnote bodies, keyed by the id their inline reference (data-fn-id) carries. */
  notes?: Note[];
  comments: CommentThread[];
  fontCss?: string; // @font-face rules for embedded fonts
  fontUrls?: string[]; // blob URLs to revoke on destroy
  defaultFont?: string;
  defaultFontEastAsia?: string; // the default East Asian typeface, a display fallback after defaultFont
  defaultSizeHalfPt?: number; // the default run size (half-points), the page's base font size
  hyphenate?: boolean; // the document turns on automatic hyphenation
  lang?: string; // the document's default language (BCP 47), which hyphenation needs
  page?: PageGeometry; // the document's own page size/margins, if it declares them
  paragraphStyles?: ParagraphStyle[]; // named paragraph styles, for the style picker
  characterStyles?: ParagraphStyle[]; // named character styles, for the character-style picker
  styleDefs?: StyleDef[]; // each named style's resolved CSS, so its definition can be edited
  styleCss?: string; // CSS rules giving each named style its appearance in the editor
  /** The document's footnote/endnote body style as inheritable CSS declarations (font family,
      size, line-height, colour), applied to the note area so footnotes render at the document's
      footnote size/font instead of a hardcoded default. Empty when the document defines none. */
  noteCss?: string;
  /** Footnote / endnote number formats (decimal, lowerRoman, upperRoman, lowerLetter, upperLetter); decimal when absent. */
  noteFormats?: { footnote?: string; endnote?: string };
}

/** A named style's resolved appearance, so the editor can prefill the edit dialog. */
export interface StyleDef {
  id: string;
  kind: "paragraph" | "character";
  css: Record<string, string>;
}

/** A named paragraph style the user can pick from the style dropdown. */
export interface ParagraphStyle {
  id: string; // the style id written back (docx w:pStyle val / odt style:name)
  name: string; // display name shown in the dropdown
}

/** Structured side-channel of comment edits the engine collects and the adapter applies. */
export interface CommentEdits {
  reactions: { commentId: string; emoji: string; person: string; date: string }[];
  replies: { id: string; paraId: string; parentParaId: string; author: string; date: string; text: string }[];
  done: Map<string, boolean>; // thread paraId -> resolved
  deletedComments: string[]; // comment ids removed from the document
  /** Existing comments whose body text was rewritten in the editor. */
  edited: { id: string; text: string }[];
}

/** Metadata for a comment the user adds in the editor. */
export interface NewCommentMeta {
  id: string;
  author: string;
  date: string;
  text: string;
  paraId: string;
}

/** The three markers the adapter builds for a new comment (engine inserts them). */
export interface CommentMarkers {
  start: HTMLElement;
  end: HTMLElement;
  ref: HTMLElement;
}

/** Which engine features a format supports; the toolbar hides what is false. */
export interface Capabilities {
  comments: boolean;
  /** Threaded replies on comments (off for formats with no reply model, e.g. ODF). */
  commentReplies: boolean;
  /** Emoji reactions on comments (off for formats that cannot store them, e.g. ODF). */
  commentReactions: boolean;
  trackChanges: boolean;
  images: boolean;
  /** What is saved of a picture's look: "full" rotation, flip and border, "flip" flip and border,
   *  "floating" flip and border, and rotation for a picture out of line. */
  pictureLook?: "full" | "flip" | "floating";
  /** A picture's crop is saved (the picture bar's Crop panel). */
  pictureCrop?: boolean;
  /** Inserting and editing shapes and text boxes; "edit" edits existing shapes only. */
  shapes?: boolean | "edit";
  /** The form fields / content controls Insert > Forms can add (filling read ones needs none). */
  formFields?: ("checkbox" | "dropdown" | "combo" | "text" | "date")[];
  /** Inserting new tables (existing tables are always editable when present). */
  tables: boolean;
  /** A table's width, alignment and indent are saved (the table properties popover). */
  tableProps?: boolean;
  headerFooter: boolean;
  pageBreak: boolean;
  /** Text + background colour controls (needs inline run colour/shading on save). */
  textColor: boolean;
  /** Font family + size pickers (needs run-level font props on save). */
  fontControls: boolean;
  /** Paragraph alignment buttons. */
  alignment: boolean;
  /** Vertical (top-to-bottom, right-to-left) writing is supported / rendered. */
  verticalText: boolean;
  /** Insertable fields: page number, page count, table of contents. */
  fields: boolean;
  /** Inserting / editing equations (needs math round-trip; docx OMML for now, odt deferred). */
  equations: boolean;
  /** An equation can sit on its own line (docx oMathPara, odt MathML display="block"). */
  equationDisplay?: boolean;
  /** Section-break authoring, and which paragraph carries a section's geometry:
      "trailing" = the last paragraph of the section (docx w:sectPr / data-rdoc-secbreak),
      "leading"  = the first paragraph of the section (odt master-page / data-rdoc-secstart),
      false      = sections are not authorable. */
  sections: "trailing" | "leading" | false;
  /** Section and page options the format can save (unset = none of them). */
  pageOptions?: PageOptions;
  /** Page-number authoring: "full" = format + restart (docx), "format" = format only
      (odt has no page-layout home for a start number), false = not authorable. */
  pageNumbering: "full" | "format" | false;
  /** Line-number authoring: "full" = restart per page / section (docx), "basic" = on/off +
      interval + restart-each-page (odt), false = not authorable. */
  lineNumbering: "full" | "basic" | false;
  /** Page-content vertical alignment authoring (docx w:vAlign; odt has no equivalent). */
  pageVAlign: boolean;
  /** The paragraph popover's first-line / hanging and right indents, exact line heights and keep
      flags save (docx, odt); without it only left indent, spacing and line multiples show. */
  paragraphProps?: boolean;
  /** Pictures in front of or behind the text are offset from their paragraph (odt anchors to the
      paragraph or a character) rather than from the page (docx). */
  floatsFromParagraph?: boolean;
}

/** A section's page geometry in px (the on-the-wire shape stashed on a section-boundary
    paragraph as data-rdoc-secbreak / data-rdoc-secstart). */
export interface SecGeom {
  w: number;
  h: number;
  mt: number;
  mr: number;
  mb: number;
  ml: number;
  cols?: number;
  colGap?: number;
  vertical?: boolean; // tategaki (vertical-rl) writing for this section
  rtl?: boolean; // horizontal right-to-left
  pageBorder?: PageBorder; // a border around the page, per-section
  pageNumStart?: number; // restart page numbering at N (docx only)
  pageNumFormat?: string; // page-number format token
  lineNumbers?: boolean; // show line numbers (docx per-section; odt document-level)
  lineNumberInterval?: number; // number every Nth line
  lineNumberRestart?: "continuous" | "newPage" | "newSection";
  lineNumberStart?: number; // starting line number (round-tripped)
  pageVAlign?: "top" | "center" | "both" | "bottom"; // page-content vertical alignment (docx only)
  start?: SectionStart; // how this section starts (absent = next page)
  colSep?: boolean; // a line between columns
  colWidths?: number[]; // unequal columns: widths in px
  colSpaces?: number[]; // ...and the space after each, in px
  gutter?: number; // binding gutter in px
  hdrDist?: number; // header distance from the top edge, px
  ftrDist?: number; // footer distance from the bottom edge, px
}

/** A footnote / endnote body. The inline reference in the body HTML carries the matching id. */
export interface Note {
  id: string;
  kind: "footnote" | "endnote";
  html: string;
}

/** A style the user authored in-session, to be added to the document's stylesheet on save.
    `css` uses the same property vocabulary the reader emits (text-align, margin-left "Npx",
    line-height, margin-top/bottom, font-weight, font-style, text-decoration, color "#hex",
    font-size "Npt", font-family). */
export interface NewStyle {
  id: string;
  name: string;
  kind: "paragraph" | "character";
  css: Record<string, string>;
  /** Paragraph styles: the style it is based on and the next paragraph's style (ids, "" = Normal); unset = unchanged. */
  basedOn?: string;
  next?: string;
}

/** The document-wide default run font and size, as the editor applies them to the page. */
export interface DocDefaultsEdit {
  font?: string;
  sizeHalfPt?: number;
}

/** A chart as the chart dialog edits it: a table of categories x series plus its options.
    `fixed` = the table keeps its shape and type (a chart the format cannot rewrite wholesale). */
export interface ChartModel {
  title: string;
  categories: string[];
  series: { name: string; values: (number | null)[] }[];
  type?: string;
  legend?: string;
  dataLabels?: boolean;
  fixed: boolean;
}

/** Chart support an adapter offers: read / update a chart element, make a new one. */
export interface ChartHooks {
  types: string[];
  legends: string[];
  read(el: HTMLElement): ChartModel | undefined;
  update(el: HTMLElement, model: ChartModel): void;
  create(): HTMLElement;
}

/** A shape's look as the shape bar edits it: colours #rrggbb (null for none), sizes in px. */
export interface ShapeLook { fill: string | null; line: string | null; lineW: number; w: number; h: number }

/** The parts of the Shape options panel: rotation, dashes, fill transparency, text insets and
 *  anchor, typed position. */
export type ShapeOption = "rot" | "dash" | "alpha" | "text" | "pos";

/** A model shape's options as the panel shows them: degrees clockwise, opacity 0 to 1, px. */
export interface ShapeOpts { rot: number; dash: "solid" | "dashed" | "dotted"; alpha: number; lined: boolean; filled: boolean; x?: number; y?: number }

/** Shapes whose look the adapter keeps itself instead of as the box's CSS (odt drawings). */
export interface ShapeModel {
  /** What a shape element matches, e.g. ".odt-shape". */
  selector: string;
  /** Its look. A `group`'s look is its members' (editable only with `groupLook`); `fixedSize`
   *  when its size cannot change. */
  get(shape: HTMLElement): (ShapeLook & { group?: boolean; groupLook?: boolean; fixedSize?: boolean }) | undefined;
  /** Change its look and redraw it. */
  set(shape: HTMLElement, patch: Partial<ShapeLook>): void;
  /** The element dragging moves (by its left / top). */
  posEl(shape: HTMLElement): HTMLElement | null;
  /** After a drag: record the move. */
  moved(shape: HTMLElement): void;
  /** How it sits in the text; `inline` back in the text flow. Redraws it. */
  setWrap(shape: HTMLElement, wrap: ShapeWrap, align: "left" | "center" | "right"): void;
  /** The wrap modes it can take (lines and groups cannot go in line in odt). */
  wraps(shape: HTMLElement): ShapeWrap[];
  /** Its Shape options, when the format saves them; `which` the parts it takes. */
  options?: {
    get(shape: HTMLElement): ShapeOpts;
    set(shape: HTMLElement, patch: Partial<Pick<ShapeOpts, "rot" | "dash" | "alpha" | "x" | "y">>): void;
    which(shape: HTMLElement): ShapeOption[];
  };
}

/** How a shape sits in the text. */
export type ShapeWrap = "inline" | "square" | "tight" | "topbottom" | "behind" | "front";

/** Drawn shapes beyond plain boxes: redrawn after a resize, and offered by Insert > Shape. */
export interface ShapeHooks {
  /** Redraw a shape's outline at its box's current size. */
  redraw?(shape: HTMLElement): void;
  /** Ready-made shapes for the insert menu, by group; each with a small SVG picture of it. */
  gallery?(): { group: string; items: { id: string; label: string; icon: string }[] }[];
  /** A new shape element for a gallery id (or "textbox" when `textBox`). */
  create?(id: string): HTMLElement | undefined;
  /** Whether it can insert text boxes. */
  textBox?: boolean;
  /** A shape's adjust handles (an arrow's head, a star's points ...): px from the top-left of
   *  `frame`, unscaled. Undefined when it has none (or is rotated). */
  handles?(shape: HTMLElement): { frame: HTMLElement; points: { x: number; y: number }[] } | undefined;
  /** Move handle `i` toward (x, y) px in its frame; the shape is redrawn. */
  moveHandle?(shape: HTMLElement, i: number, x: number, y: number): void;
  /** Shapes edited through the adapter rather than their box's CSS. */
  model?: ShapeModel;
  /** The wrap modes a CSS-box shape can take, when the format limits them. */
  wraps?(shape: HTMLElement): ShapeWrap[];
  /** Turn a drawn shape (data-shape-prst) into gallery shape `id`, keeping its size, look and
   *  text; the shape bar then offers its type among the gallery's. */
  retype?(shape: HTMLElement, id: string): void;
  /** Whether a shape without data-shape-prst can change type all the same (a read one). */
  retypable?(shape: HTMLElement): boolean;
  /** A box shape's rotation, dashes, fill transparency, text insets and anchor and typed
   *  position are saved (the shape bar's Shape options panel). */
  options?: boolean;
  /** The parts of Shape options a box shape takes, when not all of them. */
  optionsFor?(shape: HTMLElement): ShapeOption[];
}

/** One of the formats richdoc reads and writes. */
export type EditorFormat = "docx" | "odt" | "doc";

/** Why a file could not be opened: password-protected, another format, or damaged. */
export interface ReadProblem {
  kind: "encrypted" | "unsupported" | "damaged";
  /** For "unsupported": what the file is instead, in words (e.g. "WordPerfect"). */
  format?: string;
}

/** What a file is, from inspectDocument. `format` is null when it is none of richdoc's. */
export interface DocumentInfo {
  format: EditorFormat | null;
  /** A flat (single XML) OpenDocument file (.fodt), read and saved back as one. */
  flat?: boolean;
  problem?: ReadProblem;
}

/** Something the source file has that saving cannot keep, for a host to warn with. */
export interface SaveLoss {
  code: "macros" | "signature" | "customData" | "storage";
  /** One localised sentence for the user. */
  message: string;
  /** Raw names of what goes (stream or part names), for logs. */
  detail?: string[];
}

/** The irreducible per-format layer: parse, serialize, comment markers, feature flags. */
export interface Adapter {
  original: Uint8Array;
  read(): RichDoc;
  /** Serialize edits. `page` is passed when the user changed the page geometry (margins);
      `newStyles` are styles authored in-session, to add to the stylesheet. `docDefaults` is the
      document-wide font/size the editor shows (a new document's default), to store as such. */
  write(bodyHtml: string, parts: { path: string; html: string }[], edits: CommentEdits, page?: PageGeometry, newStyles?: NewStyle[], notes?: Note[], docDefaults?: DocDefaultsEdit): Uint8Array | Promise<Uint8Array>;
  newCommentMarkers(meta: NewCommentMeta): CommentMarkers;
  capabilities: Capabilities;
  /** Chart editing, when the format supports it. */
  charts?: ChartHooks;
  shapes?: ShapeHooks;
  /** The format, for read-failure messages. */
  format?: EditorFormat;
  /** What the source holds that write() drops or invalidates (codes only; the engine words them). */
  saveLosses?(): { code: SaveLoss["code"]; detail?: string[] }[];
}

/** One block's identity and current markup. */
export interface BlockState {
  id: string;
  html: string;
}

/** What changed in the body, described per block rather than as a new whole body. */
export interface BlockChanges {
  /** Blocks whose markup differs, and blocks that are new. Both need sending. */
  changed: BlockState[];
  /** Ids that are no longer in the body. */
  removed: string[];
  /** Every id in document order, so a peer can reproduce a move without diffing. */
  order: string[];
}

/** Where a caret is: which block, and how many characters into it. */
export interface BlockPosition {
  blockId: string;
  offset: number;
}

/** Another person's cursor, as presence delivers it. */
export interface PeerCaret extends BlockPosition {
  /** Stable for the life of that peer's session. */
  id: string;
  name: string;
  colour: string;
}

/**
 * Everything a document carries besides its body: the headers and footers, the footnote
 * and endnote bodies, the page geometry, and any styles added in this session.
 *
 * One channel rather than four, because they are all "the document, minus the blocks" and
 * a session wants them to arrive together. Each entry says what kind it is, so a reader
 * does not have to guess from the id.
 */
export interface DocExtra {
  /**
   * What this entry is. Comment edits use "comment:reply", "comment:reaction" and so on,
   * each keyed by the thing itself rather than by a position, so two people adding
   * different replies end up with both rather than one.
   */
  kind: "band" | "note" | "geometry" | "styles" | `comment:${string}`;
  /** The part path for a band, the note's id for a note, "" for the document-wide ones. */
  id: string;
  /** HTML for a band, JSON for everything else. */
  value: string;
}

/** Undo and redo owned by someone else. See RichEditor.setUndoHandler. */
export interface UndoHandler {
  undo(): void;
  redo(): void;
  canUndo(): boolean;
  canRedo(): boolean;
}

/** Font picker options. */
export interface FontOptions {
  /** Offer "Show my fonts" (installed fonts, found on the device; nothing is sent). Default true. */
  local?: boolean;
  /** Offer "Get more fonts" from a web font provider, after an in-app consent. Default off, as
      it downloads from a third party that receives each request. */
  remote?: false | { provider: "google" };
}

export interface EditorOptions {
  onChange?: () => void;
  /** Author name stamped on comments and tracked changes added in the editor. */
  author?: string;
  /** ISO date string for added comments (injected so the build stays deterministic). */
  now?: string;
  /** Document file name (e.g. "report.docx"), shown by an inserted "file name" field.
      Hosts should pass it so that field shows the real name. */
  fileName?: string;
  /** Open read-only: the document can be read, selected and printed but not changed.
      Same as calling setReadOnly(true) right after mounting. */
  readOnly?: boolean;
  /** Page size used only when the document carries no geometry of its own. Default "a4". */
  defaultPageSize?: PageSizeName;
  /** Paginated view (page cards + reflow) vs a single continuous page. Default true. */
  paginated?: boolean;
  /** Initial zoom factor (1 = 100%); omit for fit-to-width. */
  zoom?: number;
  /** Show a fullscreen button beside the zoom; the host enters or leaves fullscreen when it is pressed. */
  onFullscreen?: () => void;
  /** On-device writing assist (translate / elaborate / shorten / write) via localml. Default
      on; set false to hide the toolbar control (and never load the models). */
  assist?: boolean;
  /** Font picker sources: installed fonts and (opt-in) web fonts. */
  fonts?: FontOptions;
  /**
   * Turns an inserted or dropped picture into one the document can keep (say a phone's HEIC
   * photo into JPEG). Without it the picture goes in as picked. A rejection cancels the insert.
   */
  convertPicture?: (file: File) => Promise<{ name: string; bytes: Uint8Array; mime: string }>;
  /** Browser spell check in the document (red underlines, suggestions from the browser). Default off. */
  spellcheck?: boolean;
  /** Told when the user turns spell check on or off from the Review menu, so a host can keep it. */
  onSpellcheckChange?: (on: boolean) => void;
  /** Ctrl/Cmd+S in the editor: the host saves. Without it the browser's own save is left alone. */
  onSave?: () => void;
}

export interface RichEditor {
  getBytes(): Promise<Uint8Array>;
  isDirty(): boolean;
  /** Document-level undo/redo (body content; bands and notes keep native undo). */
  undo(): void;
  redo(): void;
  canUndo(): boolean;
  canRedo(): boolean;
  /**
   * Be told which blocks each local edit touched, or pass null to stop.
   *
   * A subscription rather than an option because the answer is not free: it costs a walk
   * of every block on every change, which is not a price to pay in the ordinary case where
   * nobody is sharing the document. Subscribing also fixes the baseline at that moment, so
   * the first report describes an edit rather than the whole document.
   */
  setBlockReporter(handler: ((changes: BlockChanges) => void) | null): void;
  /**
   * Be told where this person's caret is, or pass null to stop. Reports on every caret
   * move while subscribed, so like block reporting it is a session's cost to opt into.
   */
  setSelectionReporter(handler: ((at: BlockPosition | null) => void) | null): void;
  /**
   * Draw the other people's cursors. Replaces the whole set each call.
   *
   * They are drawn over the page, never inserted into it: a peer's caret in the body would
   * end up in the undo history, in the saved file, and in the next per-block diff.
   */
  setPeerCarets(carets: readonly PeerCaret[]): void;
  /**
   * Change the name new tracked changes and comments are attributed to.
   *
   * Set at mount from the host's settings, which is enough alone and not enough shared: a
   * session hands everyone the name their peers see, deduplicated, and two peers editing
   * under one name is not a cosmetic problem. A suggested insertion merges into an
   * adjacent one by the same author, so a second "Author" typing next to the first has
   * their words absorbed into that person's change, to be accepted or rejected with it.
   */
  setAuthor(name: string): void;
  /** The document beside its body: bands, notes, page geometry, added styles. */
  docExtras(): DocExtra[];
  setDocExtrasReporter(handler: ((extras: DocExtra[]) => void) | null): void;
  /** Take a peer's bands, notes, geometry and styles. Reports nothing back. */
  applyRemoteDocExtras(extras: DocExtra[]): void;
  /** Every block as it stands, in document order. A host seeds a session from this. */
  blockSnapshot(): BlockState[];
  /**
   * Put a peer's blocks into the body: replace the ones named, drop the ones removed, and
   * put the body in `order`. Does not report back as a local change.
   */
  applyRemoteBlocks(changes: BlockChanges): void;
  /**
   * Hand undo and redo to the host, or pass null to take them back.
   *
   * A collaboration session must do this. This editor's undo restores a whole-body
   * snapshot, so once a peer's edit has landed, undoing would revert THEIR work along with
   * yours and the two documents would silently diverge.
   */
  setUndoHandler(handler: UndoHandler | null): void;
  /**
   * Hand printing to the host, or pass null to take it back.
   *
   * The toolbar's print button opens a window and prints a clone of the pages, which needs
   * window.print(). A WebView does not implement it, so inside a native shell that button
   * silently opens a window and prints nothing; such a host prints through the platform
   * instead and takes this over.
   */
  setPrintHandler(handler: (() => void) | null): void;
  /** Reading mode, for a host's fullscreen: no toolbars, rulers, caret or selection. */
  setReadingMode(on: boolean): void;
  /**
   * A clean copy of the pages, for a host that prints them itself.
   *
   * The live pages sit inside this editor's backdrop, at the zoom in use, under its bars,
   * so printing them prints all of that too. This copy has none of it, and none of the
   * handles and affordances that only mean something while editing. It is at full size and
   * carries an @page rule; data-page-height is the page's own height in CSS pixels, a little
   * less than the rule's, which includes the gap between two pages.
   */
  printClone(): HTMLElement;
  /**
   * Read-only on or off. Local typing, pasting, dropping and the editing toolbars stop;
   * reading, selecting, copying and printing still work, and so does applyRemoteBlocks
   * (a view-only collaboration peer still receives the others' edits).
   */
  setReadOnly(on: boolean): void;
  isReadOnly(): boolean;
  /**
   * Close the topmost dialog, popover, menu or the find bar, as Escape would.
   * True when one was closed; false when none was open (a host's Back can then go on).
   */
  closeTopmost(): boolean;
  /** Why the document could not be read, or null when it was. */
  readProblem(): ReadProblem | null;
  /** The body text as plain text (paragraphs on their own lines). */
  getText(): string;
  /** Put the caret in the document. */
  focus(): void;
  /**
   * What saving will drop from the source file (macros, signatures, data parts the writer
   * cannot carry), one localised sentence each. Empty when nothing is lost.
   */
  saveLosses(): SaveLoss[];
  destroy(): void;
}
