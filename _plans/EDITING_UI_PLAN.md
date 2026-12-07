# richdoc editing UI: audit and draft plan

Draft for review. Research only, nothing changed in richdoc or Omnitext.
Source read at richdoc `106ec5b` (2026-12-06). Screenshots (live demo harness, docx/doc samples) in this folder:
`01-docx-top-toolbar.jpg`, `02-docx-image-floating-bar.jpg`, `03-narrow-toolbar-collapsed-groups.jpg`,
`04-insert-menu-open.jpg`, `05-table-cell-menu.jpg`, `06-doc-page-setup-dialog.jpg`, `07-docx-textbox-shape-bar.jpg`.

Effort: S = under a day, M = 1-3 days, L = about a week, XL = more.

---

## 1. Inventory of the current UI

Omnitext adds nothing and hides nothing: `editors/richdoc-adapter.ts` passes options only
(author, fonts, page size, paginated, convertPicture, onFullscreen) and `app.css` only re-themes
`--rdoc-*` variables. Everything below is richdoc's own UI.

### 1.1 Top toolbar (`src/core/feature/toolbar/index.ts`)
Progressive layout: the Insert cluster collapses first, then the Formatting cluster, then trailing
items go into a "..." overflow. On phones the print button moves into "...".

| Group | Controls |
|---|---|
| History | Print / PDF, Undo, Redo |
| Formatting (collapses to "A") | Bold, Italic, Underline, Strike, Superscript, Subscript, Text colour, Highlight (+ clear), Font picker (with "Get more fonts"), Size |
| Lists | Bulleted, Numbered, List numbering menu (Restart at 1, Continue, Start at N via `prompt()`) |
| Paragraph | Align L/C/R/J, Outdent, Indent, Line spacing menu (1.0/1.15/1.5/2.0 + add/remove space before/after), Paragraph border menu (colour, style, width, 8 side presets), Paragraph shading (+ clear) |
| Insert (collapses to "+", a 2-row grid of 15 unlabeled icons) | Image, Shape or text box (gallery), Chart, Table (grid picker 10x8), Field menu (Page, Page count, Page X of Y, Date, Time, Author, File name, TOC), Comment, Page break, Link (dialog: web / in-document), Note (dialog: footnote or endnote), Caption, Bookmark (`prompt()`), Cross-reference (dialog), Equation (LaTeX dialog), Special character, Furigana (`prompt()`) |
| Review | Suggesting mode, Accept all, Reject all |
| Right side | Find and replace, Assist (on-device AI) |

Gating by adapter capabilities: `.doc` has no Shape, Chart or Equation button (no `shapes`, `equations: false`);
`.odt` has no Page break. `.doc` also has `pageNumbering`/`lineNumbering` off.

### 1.2 Bottom bar (`editor.ts`)
Outline pane toggle, word/char count, Paragraph style picker, Character style picker (both with
create / edit style dialog from `styles.ts`), Section break, Page setup, zoom slider + %, Fullscreen (when host asks).

### 1.3 Floating / contextual bars and popovers
| Bar | Trigger | Controls |
|---|---|---|
| Float format bar (`float-bar.ts`) | mouse near a selection; **hidden on touch** | B, I, U, S, x2, x2, text colour, highlight |
| Image bar (`image-layout.ts` + `images.ts`) | click an `<img>` | Wrap: inline / square / tight / top-bottom / behind / in front; align L/C/R; bring front / send back; alt text + caption dialog; corner resize handle; red delete button; drag when behind/front |
| Shape bar (`shape-edit.ts`, docx/odt only) | click a `.docx-shape` | Move, Layout (wrap), Fill (palette + no fill), Outline (colour, width, none), Size (cm, keep ratio), Bring front / Send back, Delete; yellow adjust handles for presets; text edited in place. No drag-resize, no rotate |
| Table handles (`table-edit.ts`) | **mouse hover** over a table | Row grip (left) and column grip (top): drag to reorder, "+" menu: insert above/below/left/right, delete row/col; drag column/row borders to resize; drag-select cells |
| Table cell menu | caret in a cell (small chevron) | Merge down, Merge right, Split, Add/edit caption, cell border colour/style/width + 6 side presets |
| Chart dialog (`chart-edit.ts`, docx) | double-click a chart | Title, type, legend, data labels, data grid |
| Equation dialog (`equation.ts`, docx/odt) | click an equation | LaTeX source, preview, apply |
| Track-change popover | click a change | Accept, Reject |
| Comment panel (`comments.ts`) | side cards | Edit, Reply*, Reaction*, Resolve, Delete (*docx only) |
| Header/footer band (`editor.ts`) | click a band ("Click to edit"); double-click empty margin creates one | Edit in place; per-section link/unlink chip |
| Page setup dialog (`page-view.ts`) | bottom bar | Size, orientation, margins (presets/custom), columns, direction, page border, first-page / odd-even headers, page number format/start, line numbers, vertical align (per caps) |
| Rulers | page view | Drag margins, indents, tab stops (tab type picker) |

### 1.4 Context menus and shortcuts
- **No context menu** anywhere (`contextmenu` is not handled; the browser's own menu shows).
- Shortcuts (`shortcuts.ts`): Ctrl/Cmd + B, I, U, K (link), L/E/R/J (align), ] / [ (size), Shift+L (bullets),
  Shift+7 (numbers), Shift+F (furigana), Shift+Enter (section break), Alt+1/2/3/0 (H1-H3, Normal); Tab inserts a tab
  character (also inside list items), Shift+Tab removes one; Delete/Backspace deletes a selected image.

---

## 2. What users can do today, per structure

Legend: C create, S select, T edit text/content, P change properties, M move/resize, D delete, RO read-only.

| Structure | .docx | .odt | .doc |
|---|---|---|---|
| Floating text boxes / frames | C S T P M(drag, size dialog) D | same | T only (text editable inline; no select, move, resize, delete; `shape-edit` targets `.docx-shape`, .doc emits `.docx-textbox` / `data-doc-frame`) |
| Vector shapes and groups | C S T P M D; groups: text + look together | same | RO (SVG in `doc-shape`, contenteditable=false) |
| OLE objects / metafile pictures | RO passthrough | RO passthrough | RO (placeholder or preview) |
| Pictures | C S P(wrap, align, z, alt, caption) M D | same | C S M D; wrap/align/alt are not written by `doc/write.ts` (no `data-rdoc-*`), and a source `doc-pic` keeps its read PICF, so resizing it likely does not save (verify) |
| Linked pictures | n/a in UI | n/a | RO label |
| Horizontal rules | no insert | no insert | RO (drawn) |
| Equations | C S T (LaTeX) D | C S T D | RO (`docx-eq` from MTEF/OLE, or `equation` placeholder) |
| Charts | C, edit dialog | RO | n/a |
| Tables | C T P(borders, merge/split, widths) M(reorder) D(rows/cols) | same | same (table-edit is format-agnostic) |
| Nested tables | T and edit existing | same | same; **cannot create** (Insert table always lands at top level, after the caret's top block) |
| Lists | toggle, indent/outdent nesting, restart/continue/start-at | same | same, live renumbering; no style choice |
| Headers/footers | T, create by double-click, first/even toggles, link/unlink | same | T, create; first/even present |
| Header/footer tables, pictures | T, image tools | same | T |
| Footnotes/endnotes | C (dialog), T (inline), D (delete the mark) | same | same |
| Comments | C T reply react resolve D | C T resolve D | C T resolve D |
| Fields: PAGE, NUMPAGES, DATE, TIME, AUTHOR, FILENAME, TOC | C, D; no edit (format, update) | same | same |
| Fields: STYLEREF, REF/PAGEREF, SEQ | REF/SEQ via cross-ref and caption dialogs; STYLEREF RO | same | RO |
| Legacy form fields (checkbox, dropdown, text) | passthrough | passthrough | RO (`doc-formfield` span) |
| Page size / orientation / margins | P (dialog, rulers) | P | P (columns, border, direction: verify the .doc writer honours them) |
| Small caps / caps | RO (kept) | RO | RO |
| Heading styles | P (style picker, Alt+1-3, style dialog) | same | same |
| Bookmarks, captions, cross-refs, links | C P D | same | same |
| Track changes | suggest, accept/reject one or all | same | same |

---

## 3. Gap table

| # | Structure | Today | Missing | Proposed control | Effort | Formats |
|---|---|---|---|---|---|---|
| G1 | Tables | rows/cols via hover grips, merge/split, borders | Delete table, cell shading, vertical align, repeat header row, table alignment/width, insert row/col reachable on touch | Grow the **cell menu** into the table contextual bar: Insert row/col, Delete row/col/table, Shading swatch, V-align (3 icons), Header row toggle, Borders (existing), Table properties popover (width %, align). Hover grips stay for mouse | M | all; .doc writer needs v-align and header-row checks |
| G2 | Lists | bullet/number toggle, restart/continue | Bullet glyph and number format (1. a. i. A. I.), multilevel presets, Tab/Shift+Tab promote/demote at item start, custom start without `prompt()` | Turn the "List numbering" caret button into a **List menu**: format gallery (bullets, numbers, multilevel), Restart/Continue/Start at (inline field). Tab at item start = indent level | M (+M .doc writer: levels deeper than 2 are broken today) | all |
| G3 | Touch reachability | float bar hidden on touch; table grips hover-only; no long-press menu | Formatting near the selection on phones; table ops without hover | **Touch selection bar**: same component as float bar, shown on non-collapsed selection on coarse pointers (B, I, U, colour, link, comment, "More" opens Formatting group). Covered for tables by G1 | S-M | all |
| G4 | Insert menu + headers/footers | 15 unlabeled icons; header only via double-click margin | Discoverability, header/footer entry, band tools | **Insert menu as a labeled list** in sections (see 4.2). Add "Header", "Footer", "Horizontal line". While a band has focus show a **Header/footer bar**: Page number, Page X of Y, Date, Different first page, Different odd/even, Link to previous, Remove header, Close | M | all (.doc: confirm first/even write paths) |
| G5 | Pictures | full bar on docx/odt; .doc saves only some edits | .doc persistence of wrap/align/size; replace picture; border; reset size; crop (later) | Same image bar for all formats; teach `doc/write.ts` the `data-rdoc-*` wrap/align and resized `doc-pic`, or hide the wrap/align buttons on .doc until then. Add "Replace" and "Reset size" to the bar; crop deferred | M (.doc) + S (replace/reset) | .doc mainly; replace all |
| G6 | Legacy form fields | RO in .doc, passthrough in docx/odt | Filling forms: tick a checkbox, pick a dropdown value, type in a text field | Click a checkbox toggles it; click a dropdown opens a small chooser; text form field becomes an editable span. No authoring of new fields at first | M (.doc, `formfield.ts` already parses result/choices) ; M each for docx `w:ffData` / odt `form:` | .doc first, then docx/odt |
| G7 | Text boxes / frames (.doc) and shapes (all) | .doc text-only; docx/odt shapes lack drag-resize | Select, move, resize, delete .doc text boxes and frames; drag handles on all shapes | Give the .doc adapter `ShapeHooks` for text boxes and frames (anchor rect + wrap in Escher / PAP frame sprms) so the existing **shape bar** appears (Move, Layout, Size, Delete; Fill/Outline later). Add 8 drag-resize handles to the shape bar selection (all formats) | L (.doc), S-M (handles) | .doc; handles all |
| G8 | Character formatting extras | B/I/U/S/sup/sub, colour, font, size | Clear formatting, Small caps, All caps, character spacing | Add **Clear formatting** to Formatting group; a "More text options" popover (small caps, caps, double strike, spacing, hidden). Model already reads/writes small caps/caps | S (clear) + S-M (popover) | all |
| G9 | Fields | insert only | Update TOC, TOC levels/style, date/time format, delete field, STYLEREF insert | **Field popover** on click of a field: Update (TOC), Format (date/page), Convert to text, Delete. TOC options dialog (levels 1-n, page numbers on/off) | M | all |
| G10 | Context menu | none | Right-click / long-press menu | Contextual menu: Cut/Copy/Paste, then the current object's actions (table, image, link, comment, field) reusing the contextual bar commands | M | all |
| G11 | Horizontal rules | .doc drawn RO; no insert | Insert, delete | Insert > Horizontal line (paragraph bottom border in docx/odt, the drawn HR in .doc); selectable + Delete | S-M | all |
| G12 | Nested tables | edit only | Create a table inside a cell | Insert table: when the caret is in a cell insert inside that cell instead of after the top block | S | all |
| G13 | Footnotes/endnotes | insert, edit inline | Convert foot<->end, go to note / back to mark, numbering format | Note popover on the reference mark: Go to note, Convert, Delete. Numbering format in Page setup | S-M | all (.doc endnote format is an open writer issue) |
| G14 | Equations (.doc) | Edit | Edit | Done: MTEF v3 read into MathML and written back from it (Equation 3.0 object, EMF preview); edit, insert and delete through the shared equation dialog, untouched objects kept byte for byte | XL | .doc |
| G15 | Vector shapes (.doc) | RO SVG | Fill, outline, geometry, move | Escher record writer for shape properties via `ShapeHooks`; reuse the shape bar. Step 1 move/delete with G7, step 2 fill/outline | L-XL (by design RO today) | .doc |
| G16 | OLE objects | RO everywhere | Delete; resize; replace with picture | Select + Delete + Size popover; no content editing (needs the source app) | S-M (by design RO) | all |
| G17 | Linked pictures | label only | See target, embed, relink | Image bar extra "Link: path, Embed, Change" | M | .doc (docx linked images similar) |
| G18 | Small UX debts | `prompt()` for bookmark, furigana, list start | Native prompts look broken on mobile | Replace with the existing dialog component | S | all |
| G19 | Charts | docx dialog | done: odt charts editable + Insert > Chart; Edit chart on the picture bar | Port ChartHooks to odt | L | .odt |

---

## 4. Priorities and layout

### 4.1 Order (by what users editing real files most need)
1. **G1 Tables**: the most common structural edit after text; delete table and shading are table stakes.
2. **G2 Lists**: list style choice and Tab demotion are expected by every Word/LibreOffice user.
3. **G3 Touch reachability**: Omnitext is phone-first; formatting near the selection and table ops without hover.
4. **G4 Labeled Insert menu + Header/footer bar**: headers are invisible as a feature today.
5. **G5 Pictures**: make .doc edits save (silent loss is worse than a missing button), then Replace/Reset.
6. **G6 Form fields**: filling received .doc forms is a real, frequent task; read-only blocks it.
7. **G7 Text boxes/frames (.doc) + resize handles**: needed to fix layouts of imported Word docs.
8. **G8 Clear formatting + caps/small caps**.
Then G9 fields, G10 context menu, G11-G13 small inserts, G18 prompt cleanup; G14-G17, G19 last.

### 4.2 Keeping the toolbar uncluttered
- **Top bar stays as is** in count. Only two changes: "Clear formatting" joins the Formatting group; the list caret button becomes the List menu.
- **Insert becomes a labeled menu** (icons + text, sectioned), not a flat icon grid:
  - Objects: Picture, Table, Shape / text box, Chart, Equation, Horizontal line
  - Text: Link, Comment, Footnote / endnote, Special character, Furigana
  - Page: Page break, Section break, Header, Footer, Page number, Table of contents
  - References: Field..., Caption, Bookmark, Cross-reference
  On wide screens keep 4-5 pinned icons (Picture, Table, Link, Comment) beside "+".
- **Contextual bars appear only on selection**, one at a time, same visual component (`popover.ts`): text selection (touch), image, shape/text box, table cell, header/footer band, field, note mark.
- **Context menu / long-press** mirrors the visible contextual bar, so no command lives only there.
- Rare properties go into small popovers from the bar (Table properties, More text options), not a new toolbar row.

---

## 5. Open questions for you

1. **Shapes in .doc**: keep vector shapes read-only, allow move/delete only, or go for full editing (fill/outline/geometry, L-XL Escher writer)?
2. **.doc picture tools now**: hide wrap/align on .doc until the writer supports them, or ship the writer work first (G5)?
3. **Properties side panel**: is a right-side properties panel acceptable (desktop), with a bottom sheet on mobile, or do you want popovers only?
4. **Form fields**: fill-only (G6), or also authoring new checkboxes/dropdowns? And for docx, content controls (`w:sdt` checkboxes) too?
5. **Context menu**: replace the browser's right-click menu inside the document (loses spellcheck suggestions unless we proxy them), or only add long-press on touch?
6. **Insert menu**: labeled list for all widths, or keep the icon grid on desktop and use the list only on phones?
7. **Equations in .doc**: accept read-only indefinitely (with delete), or is MTEF writing worth an XL item?
8. **Tab in lists**: switch Tab at the start of a list item to demote (Word behaviour) even though Tab inserts a tab elsewhere?

## Decisions (user, 2026-12-06)

- .doc vector shapes: fully editable (move, resize, delete, fill, line, shape type, text), like .docx shapes. Needs the .doc writer to rebuild shape records.
- Properties: popovers and contextual floating bars only. No side panel, no bottom sheet.
- Form fields: fill in AND create, in all formats (.doc legacy form fields, .docx legacy fields and content controls including checkbox/dropdown/date/plain text, .odt form fields).
- Context menu: none. Toolbars and floating bars only. Anything that cannot be done that way is discussed with the user before adding another mechanism.
- Defaults taken (no objection): Tab at the start of a list item demotes it; labeled Insert menu at every width; .doc picture wrap/alignment saved by the writer before the controls are added; .doc equations read-only with delete for now.

## Phases

1. Tables bar (touch-friendly, replaces hover handles) and list styles/multilevel/Tab demote, plus the .doc writer fix for lists deeper than two levels.
2. Touch selection bar; labeled Insert menu; header/footer bar.
3. Pictures: .doc wrap/alignment/resize saved, then Replace and Reset size; caps, small caps, clear formatting.
4. Form fields and content controls: fill in, then create, all formats.
5. Text boxes and shapes: .doc shape support in the adapter so the shape bar appears; drag-resize handles in all formats; full .doc shape editing (writer rebuilds shape records).
6. Field popover (update, format), notes tools, horizontal rule and nested table insert, replace native prompt() boxes.
