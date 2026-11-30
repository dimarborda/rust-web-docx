// Type definitions for @dimarborda/docx-editor

export type Alignment = 'left' | 'center' | 'right' | 'both';

export interface TextPosition {
  /** Paragraph index in document order (body and table cells) */
  paragraph: number;
  /** Offset in Unicode code points within the paragraph text */
  offset: number;
}

export interface Selection {
  anchor: TextPosition;
  focus: TextPosition;
  start: TextPosition;
  end: TextPosition;
  collapsed: boolean;
}

export interface Format {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  superscript: boolean;
  subscript: boolean;
  /** "#RRGGBB" or null when the text uses the automatic color */
  color: string | null;
  /** "#RRGGBB" of the highlight, or null without one (or a mix) */
  highlight: string | null;
  /** Null when the selection mixes several */
  fontFamily: string | null;
  /** Points; null when the selection mixes several */
  fontSize: number | null;
  align: Alignment;
  /** Paragraph style id of the paragraph at the caret (as in `paragraphStyles()`) */
  style: string | null;
  list: ListKind | null;
  /** 0–8 while the paragraph is in a list */
  listLevel: number | null;
  /** Multiple of single spacing, or null when the paragraph uses an exact height */
  lineSpacing: number | null;
}

export type ListKind = 'bullet' | 'number';

export interface ParagraphStyle {
  id: string;
  /** In the editor's language for Word's built-in styles */
  name: string;
}

export interface ReplaceResult {
  occurrences_replaced: number;
  affected_files: string[];
  message: string;
}

export interface DocumentStats {
  word_count: number;
  char_count: number;
  paragraph_count: number;
  table_count: number;
  page_count: number;
  page_setup?: { orientation: 'portrait' | 'landscape'; [key: string]: unknown };
  [key: string]: unknown;
}

export interface DocumentFont {
  name: string;
  /** True when a metric-compatible substitute is drawn instead of the real font */
  substitute: boolean;
}

export interface DocxEditorLabels {
  editor: string;
  page: (n: number, total: number) => string;
  nothingToUndo: string;
  nothingToRedo: string;
  clickToFormat: string;
  /** Names of Word's built-in paragraph styles in the style menu */
  styleNames: Partial<Record<'normal' | 'title' | 'subtitle' | 'quote' | 'intense quote' | 'list paragraph' | 'no spacing', string>> & {
    heading?: (level: string) => string;
  };
  /** Default file name for `openBlank()` */
  untitled: string;
  /** Labels shown on the header and footer while editing them */
  header: string;
  footer: string;
  /** Default label of `markActivity()` marks */
  agent: string;
  /** Tooltip of the activity chips */
  goToActivity: string;
  /** Hint when an edit by hand touches a section whose content is locked */
  sectionContentLocked: (title: string) => string;
  /** Hint when an edit by hand would delete a section that cannot be deleted */
  sectionLocked: (title: string) => string;
  /** Marks after a section's title in the margin outline */
  sectionLockedMark: string;
  sectionContentLockedMark: string;
  /** Messages of `validateSections()` issues */
  sectionIssues: Partial<Record<SectionIssueKind, (title: string, details: { count?: number; expected?: string | null }) => string>>;
}

/** A marker of the standard lexicon, as `markers()` lists it */
export interface Marker {
  /** `<paragraph>:<offset>` when listed; `fillMarker()` also takes it */
  id: string;
  /** `field`: `{{KEY}}`, `{{KEY: hint}}` or `{key}`; `pending`: `[ … ]` content still to be written */
  kind: 'field' | 'pending';
  syntax: 'double' | 'single' | 'bracket';
  /** The marker as written */
  raw: string;
  /** Field name; null for pending content */
  key: string | null;
  /** Text after the field's colon, or the text inside `[ … ]`; null when there is none */
  hint: string | null;
  paragraph: number;
  /** Code points, as `selection` */
  offset: number;
  length: number;
  place: 'body' | 'table' | 'textbox' | 'headerFooter' | 'headerFooterTextbox';
  /** Key of the deepest logical section holding it */
  section: string | null;
}

/** What an activity mark points at */
export type ActivityTarget =
  | string
  | { section: string }
  | { from: number; to?: number }
  | { first: number; count: number }
  | { paragraph: number; offset?: number; length?: number };

export interface ActivityHandle {
  id: string;
  /** Moves the mark (e.g. to the next paragraph being written) or changes its label */
  update(target?: ActivityTarget, options?: { label?: string }): void;
  /** Removes the mark */
  done(): void;
  /** Scrolls the mark into view; the caret stays where it is */
  reveal(): boolean;
}

/** A tracked change (Word's Track Changes), as `revisions()` lists it */
export interface RevisionInfo {
  /** Pass it to `acceptRevision` / `rejectRevision` */
  id: string;
  kind:
    | 'insert' | 'delete' | 'moveFrom' | 'moveTo'
    | 'format' | 'paragraphFormat' | 'paragraphInsert' | 'paragraphDelete'
    | 'rowInsert' | 'rowDelete';
  author: string;
  /** ISO date written by the program that made the change, when it wrote one */
  date?: string;
  /** Paragraph the change is in (for a row, its first paragraph) */
  paragraph: number;
  /** Characters of the paragraph text it covers. Deleted text is not part of the paragraph's
   *  text: it sits at `offset` with `length` 0 */
  offset: number;
  length: number;
  /** Inserted or deleted text; empty for formatting, paragraph marks and rows */
  text: string;
}

export interface ActivityInfo {
  id: string;
  /** `work`: from `markActivity()`; `flash`: a change made from code a moment ago */
  kind: 'work' | 'flash';
  label: string;
  from: number | null;
  to: number | null;
  section: string | null;
  /** Page where the mark starts, once painted */
  page: number | null;
}

export type PageSize = 'a4' | 'letter' | 'legal';

/** `cursor` falls back to the end of the document when there is no caret */
/** Where new content goes: the caret, the start or end of the body, or an exact position */
export type InsertPosition = 'cursor' | 'start' | 'end' | TextPosition;

export interface NewParagraph {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  /** Points */
  fontSize?: number;
  align?: Alignment;
  /** Word style; created in the document when missing (gray tones, Word's sizes) */
  style?: 'Title' | 'Heading1' | 'Heading2' | 'Heading3';
}

/** A block of the body, from `structure()` */
export type DocumentBlock =
  | { kind: 'paragraph'; paragraph: number; text: string; headingLevel: number | null }
  | {
      kind: 'table';
      /** Index for `setTableCell` / `insertTableRows` / `deleteTableRows` (see `tables()`) */
      index: number | null;
      first: number;
      last: number;
      rows: number;
      cols: number;
    };

/**
 * A logical section (Introducción, Caracterización, Conclusiones…), from `sections()`. In the
 * .docx it is a block-level content control (`w:sdt`) whose `w:tag` is `section:<key>` and
 * whose `w:alias` is the title, so other tools reading the file find the same boundaries.
 */
export interface SectionInfo {
  /** What `sectionContent`, `replaceSection` and `unwrapSection` take */
  key: string;
  /** Human-readable name (the key when the document gives none) */
  title: string;
  /** First and last paragraph inside, table cells included: same numbering as `structure()`; null when empty */
  first: number | null;
  last: number | null;
  /** 0 for a top-level section, 1 inside another one… */
  depth: number;
  /** Key of the enclosing section */
  parent: string | null;
  /** The section cannot be deleted (in Word or by hand here) */
  locked: boolean;
  /** Its content cannot be edited by hand, in Word or here; code can still fill it */
  contentLocked: boolean;
}

/** A section in a document type's schema, see `setSectionSchema()` */
export interface SchemaSection {
  key: string;
  title?: string | null;
  /** Default true */
  required?: boolean;
  /** Key of the section it must be nested in (listed before it) */
  parent?: string | null;
}

/** Which sections a type of document must have, in order */
export interface SectionSchema {
  /** Document type, e.g. 'informe-tecnico' */
  type: string;
  title?: string | null;
  sections: SchemaSection[];
}

export type SectionIssueKind = 'missing' | 'duplicated' | 'parent' | 'empty' | 'order' | 'unexpected';

/** A problem found by `validateSections()` */
export interface SectionIssue {
  kind: SectionIssueKind;
  key: string;
  title: string;
  /** Readable explanation in the editor's locale */
  message: string;
  /** `duplicated`: how many times the key appears */
  count?: number;
  /** `parent`: where the schema wants it and where it is */
  expected?: string | null;
  actual?: string | null;
}

export interface SectionValidation {
  /** False when any issue other than `unexpected` was found */
  valid: boolean;
  /** The schema's document type, null without a schema */
  type: string | null;
  issues: SectionIssue[];
}

/** A section added by `insertSection()` or `addMissingSections()` */
export interface InsertedSection {
  section: SectionInfo;
  /** First new paragraph and how many were inserted (the heading included) */
  first: number;
  count: number;
}

export interface InsertSectionOptions {
  /** Default: the key */
  title?: string;
  /** Section key to insert after, before or inside (at the end of its content); none: end of the document */
  after?: string;
  before?: string;
  inside?: string;
  /** A heading with the title: true (default, Heading 1–3 by depth), a style or false */
  heading?: boolean | 'Title' | 'Heading1' | 'Heading2' | 'Heading3';
  /** Content after the heading (default: one empty paragraph) */
  paragraphs?: string | Array<string | NewParagraph>;
  locked?: boolean;
  contentLocked?: boolean;
}

/** A section with its content, from `sectionContent()` */
export interface SectionContent extends SectionInfo {
  /** Blocks inside, as in `structure()` */
  blocks: DocumentBlock[];
  /** Plain text: one line per paragraph, table rows as lines with cells separated by tabs */
  text: string;
}

/** A table of the body, from `tables()` */
export interface TableInfo {
  /** What `setTableCell`, `insertTableRows` and `deleteTableRows` take */
  index: number;
  rows: number;
  /** Grid columns (a cell merged across columns counts every column it covers) */
  cols: number;
  /** Text of the first row by column ("" under the continuation of a merged cell) */
  header: string[];
  /** First and last paragraph of the cells: same numbering as `structure()` and `TextPosition` */
  first: number;
  last: number;
}

/** A table cell with a picture (PNG, JPEG or GIF) and optional text below it */
export interface NewTableImageCell {
  text?: string;
  /** Bytes or a `data:` URL (read a Blob/File first with `await file.arrayBuffer()`) */
  image: Uint8Array | ArrayBuffer | string;
  /** CSS px; without a size the picture fills the column width, keeping its proportions */
  width?: number;
  height?: number;
  alt?: string;
}

export interface NewTable {
  /** Cells as text ("\n" is a line break inside the cell) or with a picture. Short rows are padded. */
  rows: Array<Array<string | NewTableImageCell>>;
  /** First row bold, shaded and repeated on every page (default true) */
  header?: boolean;
  /** Relative column widths, e.g. [2, 1, 1]; equal columns when unset */
  widths?: number[];
  /** Per-column alignment */
  align?: Array<'left' | 'center' | 'right'>;
}

/**
 * How text flows around a picture: in line with it, wrapped around its box ('square') or
 * contour ('tight', 'through'; drawn as its box), above and below only, or floating behind /
 * in front of the text (which then ignores it)
 */
export type ImageWrap = 'inline' | 'square' | 'tight' | 'through' | 'topAndBottom' | 'behind' | 'inFront';

/** Side(s) text may take next to a wrapped picture; 'bothSides' uses the wider side */
export type ImageWrapSide = 'bothSides' | 'left' | 'right' | 'largest';

export type ImageHorizontalFrame =
  | 'margin' | 'page' | 'column' | 'character' | 'leftMargin' | 'rightMargin' | 'insideMargin' | 'outsideMargin';
export type ImageVerticalFrame =
  | 'margin' | 'page' | 'paragraph' | 'line' | 'topMargin' | 'bottomMargin' | 'insideMargin' | 'outsideMargin';

/** Position of a floating picture on one axis: an offset from the frame's edge, or an alignment in it */
export interface ImageAxis<Frame extends string, Align extends string> {
  relativeTo?: Frame;
  /** CSS px from the frame's left/top edge (replaces `align`) */
  offset?: number;
  /** Replaces `offset` */
  align?: Align;
}

export type ImageHorizontal = ImageAxis<ImageHorizontalFrame, 'left' | 'center' | 'right' | 'inside' | 'outside'>;
export type ImageVertical = ImageAxis<ImageVerticalFrame, 'top' | 'center' | 'bottom' | 'inside' | 'outside'>;

/** A picture: its paragraph and its index among that paragraph's pictures */
export interface ImageRef {
  paragraph: number;
  index: number;
}

export interface ImageInfo extends ImageRef {
  /** A picture, a text box or a shape without text; all three are edited the same way */
  kind: 'picture' | 'textbox' | 'shape';
  /** CSS px at 100 % zoom */
  width: number;
  height: number;
  wrap: ImageWrap;
  wrapSide: ImageWrapSide | null;
  /** Floating (any wrap but 'inline') */
  anchored: boolean;
  /** null for pictures in line with the text */
  horizontal: { relativeTo: ImageHorizontalFrame; offset: number; align: string | null } | null;
  vertical: { relativeTo: ImageVerticalFrame; offset: number; align: string | null } | null;
  /** Space kept free between the picture and the text */
  distance: { top: number; bottom: number; left: number; right: number };
  alt: string;
  /** Text of a text box, paragraphs separated by "\n" ("" otherwise) */
  text: string;
  /** Outline and fill of a text box or shape ("#RRGGBB"; null for pictures) */
  shape: { geometry: 'rect' | 'roundRect' | 'ellipse' | 'line' | string; fill: string | null; stroke: string | null; strokeWidth: number } | null;
  /** Character offset in the paragraph text where the picture sits */
  textOffset: number;
  /** Where the picture is drawn (page number, page px), or null before it is laid out */
  bounds: { page: number; x: number; y: number; width: number; height: number } | null;
}

export interface ImageChanges {
  width?: number;
  height?: number;
  /** With only width or height, scale the other side (default true) */
  keepRatio?: boolean;
  wrap?: ImageWrap;
  wrapSide?: ImageWrapSide;
  horizontal?: ImageHorizontal;
  vertical?: ImageVertical;
  /** Space between the picture and the text, on every side or per side */
  distance?: number | { top?: number; bottom?: number; left?: number; right?: number };
  alt?: string;
}

export interface InsertImageOptions {
  at?: InsertPosition;
  /** CSS px; with only one of width/height the aspect ratio is kept */
  width?: number;
  height?: number;
  /** Alignment of an inline picture's paragraph */
  align?: 'left' | 'center' | 'right';
  /** Alternative text */
  alt?: string;
  /**
   * 'inline' (default) puts the picture in a paragraph of its own; any other wrap anchors it
   * to the paragraph at the position, which keeps its text and the caret
   */
  wrap?: ImageWrap;
  wrapSide?: ImageWrapSide;
  horizontal?: ImageHorizontal;
  vertical?: ImageVertical;
  distance?: number;
}

export interface DocxEditorOptions {
  /** 1 = 100 % (default) */
  zoom?: number;
  /** Dashed guides where table cells have no border (default true) */
  gridlines?: boolean;
  /** "Page 1 of 3" above each page (default true) */
  pageLabels?: boolean;
  /** Default 'es' */
  locale?: 'es' | 'en';
  labels?: Partial<DocxEditorLabels>;
  /** Where docx_engine_bg.wasm is served from, when the bundler does not handle it */
  wasmUrl?: string | URL;
  /** Start in read-only mode (default false: editable); see `setReadOnly` */
  readOnly?: boolean;
  /** Milliseconds a change made from code stays highlighted (default 1800); false: none */
  flash?: number | false;
  /** Outline the logical sections in the left margin (default false); see `setShowSections` */
  showSections?: boolean;
  /**
   * Highlight the pending `[ … ]` markers on the pages (default false); `{ fields: true }`
   * highlights the `{{fields}}` too. See `setHighlightPending`
   */
  highlightPending?: boolean | { fields?: boolean };
  /**
   * Draw tracked changes (default true): inserted text underlined and deleted text struck
   * through in the author's color, with a bar in the margin. false shows the text as if every
   * change were accepted. See `setShowRevisions`
   */
  showRevisions?: boolean;
  /**
   * Track changes mode: typing, deleting and the editing API record their changes as tracked
   * changes of `author`. By default it follows the document (Word's "Track Changes" setting).
   * See `setTrackChanges`
   */
  trackChanges?: boolean;
  /** Who the recorded changes belong to (default "Autor" / "Author") */
  author?: string;
}

export interface DocxEditorEventMap {
  load: CustomEvent<{ fileName: string }>;
  change: CustomEvent<Record<string, never>>;
  selectionchange: CustomEvent<{ selection: Selection | null; format: Format | null }>;
  /** A picture was selected (mouse or `selectImage()`), changed with the mouse, or deselected (null) */
  imageselect: CustomEvent<{ image: ImageInfo | null }>;
  /** `setReadOnly()` changed the mode */
  readonlychange: CustomEvent<{ readOnly: boolean }>;
  message: CustomEvent<{ message: string; error: boolean }>;
  /** Activity marks appeared, moved or went away */
  activity: CustomEvent<{ activities: ActivityInfo[] }>;
  /** The tracked changes are not the same as before (open, edit, undo, accept, reject) */
  revisionschange: CustomEvent<{ revisions: RevisionInfo[] }>;
  /** Track changes mode was turned on or off (`setTrackChanges()`, or a document asking for it) */
  trackchangeschange: CustomEvent<TrackChangesState>;
}

export interface TrackChangesState {
  enabled: boolean;
  /** Who the changes are recorded under */
  author: string;
}

export class DocxEditor extends EventTarget {
  /** Loads the engine if needed and mounts an editor in `container` */
  static create(container: HTMLElement, options?: DocxEditorOptions): Promise<DocxEditor>;
  /** Requires the engine to be initialized already (see initEngine) */
  constructor(container: HTMLElement, options?: DocxEditorOptions);

  /** The element passed to `create()`; the editor never changes it */
  readonly container: HTMLElement;
  /** The editor's own element (class `docx-editor`), created inside `container` and removed by `destroy()` */
  readonly root: HTMLElement;
  readonly options: Required<Omit<DocxEditorOptions, 'labels' | 'wasmUrl'>> & DocxEditorOptions;
  readonly labels: DocxEditorLabels;
  readonly hasDocument: boolean;
  readonly fileName: string;
  readonly zoom: number;
  readonly selection: Selection | null;
  /** True while the user cannot edit (see `setReadOnly`) */
  readonly readOnly: boolean;

  open(source: Uint8Array | ArrayBuffer | Blob, options?: { fileName?: string }): Promise<void>;
  openSample(): void;
  /** New empty document (A4 by default) with the caret at its start */
  openBlank(options?: { fileName?: string; pageSize?: PageSize; focus?: boolean }): void;
  close(): void;
  /** The edited document as .docx bytes */
  save(): Uint8Array;
  saveBlob(): Blob;
  /** Triggers a browser download */
  download(fileName?: string): void;
  /**
   * The pages as a vector PDF (selectable text, embedded fonts, pictures, tables, shapes).
   * pdf-lib is loaded on first use. `watermark` (default true) includes the view watermark.
   */
  exportPdf(options?: { watermark?: boolean }): Promise<Uint8Array>;
  exportPdfBlob(options?: { watermark?: boolean }): Promise<Blob>;
  /** Downloads the PDF; the name defaults to the document's with .pdf */
  downloadPdf(fileName?: string, options?: { watermark?: boolean }): Promise<void>;

  text(): string;
  /** Fields as written, such as "{{CLIENTE}}" or "{fecha}" (see `markers()`) */
  variables(): string[];
  /**
   * A key with braces is replaced as written; a bare key fills every spelling of the field:
   * { CLIENTE: 'Acme' } fills {{CLIENTE}}, {{ CLIENTE }}, {CLIENTE} and {{CLIENTE: hint}}
   */
  replaceVariables(values: Record<string, string> | { key: string; value: string }[]): ReplaceResult;
  /**
   * Markers of the standard lexicon in document order: `{{KEY}}` / `{key}` fields and `[ … ]`
   * pending content (citations such as [1], checkboxes and [sic] are not markers)
   */
  markers(filter?: { kind?: 'field' | 'pending'; section?: string }): Marker[];
  /**
   * The first marker after `from` (default: the end of the selection, or the document start),
   * in document order; with `wrap`, the first one when none is left after it. Null when none
   */
  nextMarker(options?: { kind?: 'field' | 'pending'; from?: TextPosition; wrap?: boolean }): Marker | null;
  /** Kinds of marker highlighted on the pages: [] (off), ['pending'] or ['pending', 'field'] */
  readonly highlightedMarkers: Array<'pending' | 'field'>;
  /**
   * Highlights the pending `[ … ]` markers on the pages (`{ fields: true }`: the fields too), or
   * turns it off with false. View only: not saved, printed or exported. Colors: the CSS
   * variables `--docx-pending-highlight` and `--docx-field-highlight`
   */
  setHighlightPending(show?: boolean | { fields?: boolean }): void;
  /**
   * Replaces one marker with text as one undo step, keeping its formatting, and highlights the
   * change for a moment. Throws when the marker is no longer there.
   */
  fillMarker(marker: Marker | string, text: string): { paragraph: number; offset: number; end: TextPosition };
  /**
   * Writes content (OOXML already built: paragraphs, tables) inside the text box holding
   * `marker` (from `markers()`, or its `id`; must have `place: "textbox"` or
   * `"headerFooterTextbox"`), replacing whatever it had, as one undo step. Each
   * `{{img:placeholder}}` token in `ooxml` becomes an inline picture, registered in the package
   * like `insertImage`. Throws when the marker is not in a text box, no longer exists, or
   * `ooxml` is not valid XML — the document is left unchanged.
   */
  fillTextBox(marker: Marker | string, ooxml: string, images?: Array<{ placeholder: string; bytes: Uint8Array | ArrayBuffer; format?: 'png' | 'jpeg' | 'gif' }>): void;
  /**
   * Shows where an agent or any code is working (tinted area, margin bar, label and a chip at
   * the top that scrolls there). View only: not saved, the caret and scroll stay put.
   */
  markActivity(target: ActivityTarget, options?: { label?: string; color?: string; ttl?: number }): ActivityHandle;
  /** Activity marks shown now, in document order */
  activities(): ActivityInfo[];
  /** Scrolls an activity mark (the latest `work` one by default) into view */
  revealActivity(id?: string): boolean;
  /** Removes one activity mark, or all of them */
  clearActivity(id?: string): void;
  findReplace(search: string, replacement: string, options?: { matchCase?: boolean; regex?: boolean }): ReplaceResult;
  stats(): DocumentStats | null;
  fonts(): DocumentFont[];

  undo(): void;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  redo(): void;
  toggleBold(): void;
  toggleItalic(): void;
  toggleUnderline(): void;
  toggleStrikethrough(): void;
  /** Superscript on or off (back to the baseline) */
  toggleSuperscript(): void;
  /** Subscript on or off (back to the baseline) */
  toggleSubscript(): void;
  setColor(hex: string, options?: { refocus?: boolean }): void;
  /** Font of the selection (or of the paragraph at the caret), e.g. "Arial" */
  setFontFamily(family: string, options?: { refocus?: boolean }): void;
  /** Font size in points (1–1638) */
  setFontSize(points: number, options?: { refocus?: boolean }): void;
  /** Each character to the next (`step` > 0) or previous size of Word's size list */
  changeFontSize(step: number): void;
  /** Fonts the document uses, then common Office fonts */
  fontFamilies(): string[];
  /** One of Word's highlight colors ("#FFFF00"; other colors use the closest), or null to remove it */
  setHighlight(color: string | null, options?: { refocus?: boolean }): void;
  /**
   * Removes direct character formatting (font, size, bold, italic, underline, strikethrough,
   * superscript/subscript, color, highlight) so the paragraph style shows again
   */
  clearFormatting(): void;
  setAlignment(align: Alignment): void;
  /** Paragraph styles for a style menu, default style first; Title and Heading 1–3 are always offered */
  paragraphStyles(): ParagraphStyle[];
  /** Applies a paragraph style (an id from `paragraphStyles()`) to the selected paragraphs */
  setParagraphStyle(id: string): void;
  /** Line spacing as a multiple of single spacing: 1, 1.15, 1.5, 2… */
  setLineSpacing(multiple: number): void;
  /** Space before and/or after the selected paragraphs, in points */
  setParagraphSpacing(spacing: { before?: number; after?: number }): void;
  /** List items go one level down; other paragraphs move 0.5" right */
  indent(): void;
  /** List items go one level up; other paragraphs move 0.5" left */
  outdent(): void;
  /** Bulleted or numbered list, or `'none'` to take the paragraphs out of it */
  setList(kind: ListKind | 'none'): void;
  toggleBulletList(): void;
  toggleNumberedList(): void;
  /**
   * Inserts paragraphs as one undo step and leaves the caret after them. Existing text before
   * and after the insertion point keeps its own paragraphs.
   */
  insertParagraphs(paragraphs: string | Array<string | NewParagraph>, options?: { at?: InsertPosition }): { first: number; count: number };
  /** Inserts plain text as one undo step; each line becomes a paragraph */
  insertText(text: string, options?: { at?: InsertPosition }): { first: number; count: number };
  /**
   * Inserts a table as one undo step at the caret (or start/end); the caret goes to the
   * paragraph after it. Throws when the position is inside another table.
   */
  insertTable(table: NewTable, options?: { at?: InsertPosition }): { first: number };
  /**
   * Inserts a copy of table `table` (index of `tables()`) as one undo step, placed like
   * `insertTable`: same table, row and cell properties, merged cells, formatting and text.
   * `values` rewrites cells of the copy by row and grid column, keeping their formatting (null
   * keeps the copied text). Bookmarks, comment marks, footnote references and content control
   * ids are left out of the copy; tracked changes are accepted in it. Throws for a table
   * holding a logical section.
   */
  duplicateTable(
    table: number,
    options?: { at?: InsertPosition; values?: Array<Array<string | null>> },
  ): { table: number; first: number };
  /** @deprecated Appends an empty table at the end; use `insertTable({ rows })` */
  insertTable(rows: number, cols: number, headers?: string[]): { first: number };
  /**
   * Inserts a PNG, JPEG or GIF picture as one undo step; it never exceeds the text width of the
   * page. Inline (default): in its own paragraph, caret after it. Floating (`wrap`): anchored to
   * the paragraph at the position, placed with `horizontal` / `vertical`.
   */
  insertImage(image: Uint8Array | ArrayBuffer | Blob | string, options?: InsertImageOptions): Promise<ImageRef>;

  /** Body blocks in order: paragraphs with their heading level and tables with their paragraph range */
  structure(): DocumentBlock[];
  /**
   * Replaces the blocks from paragraph `from` to `to` (included, with the tables between them)
   * as one undo step. Throws when the range cuts a table or holds a section break.
   */
  replaceParagraphs(range: { from: number; to: number }, paragraphs: string | Array<string | NewParagraph>): { first: number; count: number };
  /**
   * Deletes the blocks from paragraph `from` to `to` (included, with the tables between them)
   * as one undo step. Throws when the range cuts a table or a content control, or holds a
   * section break. The body keeps at least one paragraph.
   */
  deleteParagraphs(range: { from: number; to: number }): { count: number };
  /**
   * Moves the blocks from paragraph `from` to `to` (included) in front of paragraph `before`
   * (numbered before the move; the paragraph count moves them to the end) as one undo step,
   * keeping their formatting, pictures, links and notes. Throws like `deleteParagraphs`, and
   * when `before` falls inside the range or a table. `first` is where they start now.
   */
  moveParagraphs(range: { from: number; to: number }, before: number): { first: number; count: number };
  /**
   * Logical sections in document order (outer before inner). Documents edited in Word keep
   * them: they are content controls tagged `section:<key>`.
   */
  sections(): SectionInfo[];
  /** A section with its blocks and plain text, or null when no section has that key */
  sectionContent(key: string): SectionContent | null;
  /**
   * Wraps the blocks from paragraph `from` to `to` (included, with the tables between them)
   * in a new section, as one undo step. A table is taken whole when `from` is its first
   * paragraph or `to` its last one. Keys: letters, digits, `-`, `_`, `.` (up to 64).
   * Throws, without changing anything, on a key in use, or a range that cuts a table or
   * another section, lies inside a table or holds a section break. Sections can be nested.
   */
  defineSection(
    key: string,
    range: { from: number; to: number },
    options?: { title?: string; locked?: boolean; contentLocked?: boolean },
  ): SectionInfo;
  /**
   * Replaces the content of a section as one undo step, keeping the section (key, title,
   * lock). `keepHeading`: a heading paragraph opening the section stays and the paragraphs go
   * after it. Sections nested in the replaced content go with it. Throws when the key is
   * missing or used by more than one section.
   */
  replaceSection(key: string, paragraphs: string | Array<string | NewParagraph>, options?: { keepHeading?: boolean }): { first: number; count: number };
  /** Removes a section's marker as one undo step; its content and inner sections stay */
  unwrapSection(key: string): void;
  /**
   * Sets a section's locks as one undo step. `locked`: it cannot be deleted; `contentLocked`:
   * typing, formatting and picture edits inside it are refused (with a `message` event), in
   * Word too. Calls from code still change it.
   */
  setSectionLock(key: string, locks: { locked?: boolean; contentLocked?: boolean }): SectionInfo;
  /** Inserts a new section (by default a heading and an empty paragraph) as one undo step */
  insertSection(key: string, options?: InsertSectionOptions): InsertedSection;
  /**
   * Creates sections from the headings of levels `fromLevel`–`toLevel` (default 1–1) as one
   * undo step; lower levels nest in higher ones and keys come from the heading text.
   */
  sectionsFromHeadings(options?: { fromLevel?: number; toLevel?: number }): {
    created: SectionInfo[];
    skipped: Array<{ paragraph: number; text: string; reason: string }>;
  };
  /** The section schema stored in the document, or null */
  sectionSchema(): SectionSchema | null;
  /**
   * Stores the section schema in the .docx (a custom XML part other tools can read), or
   * removes it with null, as one undo step. Throws on an empty type, invalid or repeated keys
   * and parents not listed before their children.
   */
  setSectionSchema(schema: SectionSchema | null): void;
  /** Checks the sections against the schema (always valid without one) */
  validateSections(): SectionValidation;
  /**
   * Inserts the schema's required sections that are missing (`optional`: all of them), each
   * where the schema's order puts it, as one undo step
   */
  addMissingSections(options?: {
    optional?: boolean;
    heading?: boolean;
    paragraphs?: string | Array<string | NewParagraph>;
  }): InsertedSection[];
  /** Whether the sections are outlined in the margin */
  readonly sectionsVisible: boolean;
  /** Outlines the logical sections in the left margin (a bracket and the title), or hides them */
  setShowSections(show?: boolean): void;
  /**
   * Tables of the body in order, with their size, first row text and paragraph range. Tables
   * nested in cells or text boxes are not listed.
   */
  tables(): TableInfo[];
  /**
   * Replaces the text of a cell of an existing table as one undo step, keeping the cell's
   * paragraph properties and the formatting of its first run (font, size, color, bold).
   * "\n" is a line break inside the cell. `col` is a grid column: a cell merged across columns
   * is written through its first column. Throws, without changing anything, on indices out of
   * range, a cell continuing a vertical merge or a cell holding a nested table.
   * Works in read-only mode; fires `change`.
   */
  setTableCell(table: number, row: number, col: number, text: string): void;
  /**
   * Inserts rows into an existing table as one undo step: `at` = 0 before the first row,
   * `at` = row count at the end. Each new row copies the borders, shading, cell widths,
   * paragraph properties and first run formatting of row `copyFormatFrom` (default: the row
   * before `at`, or the next one at the top). Short rows are completed with empty cells; rows
   * with more values than cells throw. A repeated header row is copied as a header only at
   * the top. Throws, without changing anything, on indices out of range or when the template
   * row or the position involves vertically merged cells.
   * @returns the index of the first new row and how many were inserted
   */
  insertTableRows(
    table: number,
    at: number,
    rows: Array<Array<string>>,
    options?: { copyFormatFrom?: number },
  ): { first: number; count: number };
  /**
   * Deletes `count` rows from row `from` as one undo step. Throws when the table would be left
   * without rows, on indices out of range or when the range cuts a vertical merge.
   */
  deleteTableRows(table: number, from: number, count: number): void;
  /** Every picture, text box and shape of the body (table cells included) in document order */
  images(): ImageInfo[];
  /** The picture selected with the mouse or `selectImage()`, or null */
  readonly selectedImage: ImageInfo | null;
  /** Selects a picture as if it had been clicked; null goes back to the text caret */
  selectImage(ref: ImageRef | null): void;
  /**
   * Changes size, wrapping, position, distance to the text or alternative text as one undo
   * step; unset fields keep their value. Returns the picture as it is now.
   * Positions need a floating picture (set `wrap` first or in the same call).
   */
  updateImage(ref: ImageRef, changes: ImageChanges): ImageInfo;
  /** One side keeps the aspect ratio unless `keepRatio` is false; `scale` multiplies the size */
  resizeImage(ref: ImageRef, size: { width?: number; height?: number; keepRatio?: boolean; scale?: number }): ImageInfo;
  /**
   * Moves a floating picture to page coordinates `{x, y}` (top-left corner) or by `{dx, dy}`,
   * keeping its frame when it has an offset. An inline picture first becomes 'square'.
   */
  moveImage(ref: ImageRef, to: { x?: number; y?: number; dx?: number; dy?: number }): ImageInfo;
  setImageWrap(ref: ImageRef, wrap: ImageWrap, options?: { side?: ImageWrapSide; distance?: ImageChanges['distance'] }): ImageInfo;
  /** A floating picture aligns within the margins; an inline one aligns its paragraph */
  alignImage(ref: ImageRef, align: 'left' | 'center' | 'right'): ImageInfo;
  deleteImage(ref: ImageRef): void;
  setBackgroundColor(hex: string): void;
  /** View-only diagonal watermark; pass null to remove it */
  setWatermark(text: string | null, options?: { opacity?: number }): void;

  /** Places a caret (or a selection from `anchor` to `focus`) and scrolls its focus end into view, also while the editor is not focused */
  select(anchor: TextPosition, focus?: TextPosition): void;

  setZoom(zoom: number): void;
  /**
   * Read-only mode (editable by default): the user can move the caret, select, copy, zoom and
   * scroll, but not type, delete, paste, cut, format, undo or edit pictures; the toolbar
   * disables its editing buttons. Calls from code still change the document.
   */
  setReadOnly(readOnly?: boolean): void;

  /** Tracked changes of the document, tables, text boxes, headers and footers, in order */
  revisions(): RevisionInfo[];
  /** The tracked change at `position` (default: the caret), or null */
  revisionAt(position?: TextPosition): RevisionInfo | null;
  /** Accepts change `id`: inserted text stays, deleted text goes. One undo step */
  acceptRevision(id: string): { caret: TextPosition };
  /** Rejects change `id`: text and formatting go back to what they were. One undo step */
  rejectRevision(id: string): { caret: TextPosition };
  /** Accepts every change, or only those of `author`, as one undo step */
  acceptAllRevisions(options?: { author?: string }): { count: number };
  /** Rejects every change, or only those of `author`, as one undo step */
  rejectAllRevisions(options?: { author?: string }): { count: number };
  /** Selects the next change after the caret; null when none is left */
  nextRevision(): RevisionInfo | null;
  /** Selects the change before the caret; null when none is left */
  previousRevision(): RevisionInfo | null;
  /** Whether tracked changes are drawn (see `showRevisions`) */
  readonly showRevisions: boolean;
  /** Draws the changes, or shows the text as if all were accepted; the document is not changed */
  setShowRevisions(show?: boolean): void;
  /**
   * Track changes mode. While it is on, typing, deleting, Enter and the editing API
   * (`insertText`, `replaceVariables`, `insertParagraphs`, `deleteParagraphs`, `setTableCell`…)
   * record tracked changes of `author` instead of changing the text silently. Formatting,
   * pictures, tables and moves are not tracked.
   */
  readonly trackChanges: TrackChangesState;
  /**
   * Turns track changes on (default) or off; `author` replaces the `author` option. The
   * document remembers the mode so Word opens it the same way; switching is not an undo step.
   */
  setTrackChanges(enabled?: boolean, options?: { author?: string }): void;

  /** Focuses the editor; when there is no caret yet it goes to the start of the document */
  focus(): void;
  destroy(): void;

  addEventListener<K extends keyof DocxEditorEventMap>(
    type: K, listener: (event: DocxEditorEventMap[K]) => void, options?: boolean | AddEventListenerOptions): void;
  addEventListener(type: string, listener: EventListenerOrEventListenerObject | null, options?: boolean | AddEventListenerOptions): void;
  removeEventListener<K extends keyof DocxEditorEventMap>(
    type: K, listener: (event: DocxEditorEventMap[K]) => void, options?: boolean | EventListenerOptions): void;
  removeEventListener(type: string, listener: EventListenerOrEventListenerObject | null, options?: boolean | EventListenerOptions): void;
}

export type ToolbarItem =
  | 'undo' | 'redo' | 'style' | 'font' | 'fontSize'
  | 'bold' | 'italic' | 'underline' | 'strike' | 'superscript' | 'subscript' | 'color' | 'highlight' | 'clearFormat'
  | 'left' | 'center' | 'right' | 'both' | 'lineSpacing'
  | 'bulletList' | 'numberedList' | 'outdent' | 'indent' | 'imageWrap'
  | 'trackChanges' | 'prevChange' | 'nextChange' | 'acceptChange' | 'rejectChange' | 'acceptAllChanges'
  | 'zoom' | '|';

export const DEFAULT_TOOLBAR_ITEMS: ToolbarItem[];

export function createDocxToolbar(
  editor: DocxEditor,
  container: HTMLElement,
  options?: { items?: ToolbarItem[]; locale?: 'es' | 'en'; labels?: Record<string, string> },
): { destroy(): void };

export class DocxEditorElement extends HTMLElement {
  /** The DocxEditor, null until the `ready` event */
  editor: DocxEditor | null;
  whenReady(): Promise<DocxEditor>;
}

export class DocxToolbarElement extends HTMLElement {}

/** Registers <docx-editor> and <docx-toolbar>; importing the package already does it */
export function defineDocxElements(): void;

export function initEngine(wasmUrl?: string | URL): Promise<void>;
/** Markers of the standard lexicon in any text, without a document (needs `initEngine()`) */
export function findMarkers(text: string): Array<Omit<Marker, 'id' | 'paragraph' | 'place' | 'section'>>;
/** Bytes of the built-in demo contract */
export function sampleDocx(): Promise<Uint8Array>;

export interface StoredFont {
  id: string;
  family: string;
  fileName: string;
  size: number;
  weight: string;
  style: string;
  buffer: ArrayBuffer;
  addedAt: number;
}

export function registerFont(file: File | { name: string; buffer: ArrayBuffer }, options?: { persist?: boolean }): Promise<StoredFont>;
export function loadStoredFonts(): Promise<StoredFont[]>;
export function listStoredFonts(): Promise<StoredFont[]>;
export function removeStoredFont(id: string): Promise<void>;

declare global {
  interface HTMLElementTagNameMap {
    'docx-editor': DocxEditorElement;
    'docx-toolbar': DocxToolbarElement;
  }
}
