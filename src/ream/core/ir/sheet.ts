// SheetDoc — the SpreadsheetML IR tree (E-SHEET), the spreadsheet sibling of
// FlowDoc. A workbook of grid sheets plus its workbook-scoped companions: the
// style table, the shared-string table, defined names, the date system, parsed
// charts, binary resources and metadata.
//
// Cells keep their RAW stored value + a style index — resolution (shared
// strings, number formats, the style cascade, the print model) happens at the
// projection boundary (SheetDoc → FlowDoc today, a dedicated grid layout
// later), never in the tree. Like FlowDoc, caller-supplied conversion options
// (fonts, PDF/A profile, …) are NOT part of it — they parameterize transforms.

import type { Chart, DocumentInfo, ShapeBlock } from '../document-model';
import type {
  DefinedName,
  MergedRange,
  ParsedWorksheet,
  ProtectionPassword,
  SheetRichRun,
  XlsxStyles,
} from '../spreadsheet-model';
import type { ResourceId, ResourceStore } from './resources';

/**
 * document-kit: §20.5.2.15 `<xdr:from>` / `<xdr:to>` — a cell corner a drawing
 * is pinned to: 0-based row and column, plus an offset into that cell in points.
 */
export interface SheetAnchorPoint {
  readonly row: number;
  readonly column: number;
  readonly rowOffsetPt?: number;
  readonly columnOffsetPt?: number;
}

/**
 * document-kit: §20.5.2.33/.24 — where a drawing is pinned on the grid, as the
 * file says it. With `to` it is a two-cell anchor (the drawing moves and sizes
 * with the cells between the two corners); without, a one-cell anchor (it moves
 * with `from` and keeps its own size). `editAs` is the two-cell anchor's
 * `editAs` (`twoCell`, `oneCell` or `absolute`).
 */
export interface SheetDrawingAnchor {
  readonly from: SheetAnchorPoint;
  readonly to?: SheetAnchorPoint;
  readonly editAs?: 'twoCell' | 'oneCell' | 'absolute';
}

/**
 * document-kit: a text box (§20.5.2.29 `xdr:sp` with `txBox="1"`, or a plain
 * rectangle with text) as the xlsx writer writes it: a box, a fill and outline,
 * and paragraphs of styled runs. Placed by {@link anchor} when given, else at
 * ({@link xPt}, {@link yPt}) from the grid's top-left.
 */
export interface SheetTextBox {
  readonly anchor?: SheetDrawingAnchor;
  readonly xPt?: number;
  readonly yPt?: number;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly paragraphs: ReadonlyArray<SheetTextParagraph>;
  /** §20.1.9.18 preset geometry; absent ⇒ `rect`. */
  readonly geometry?: string;
  /** Solid fill, 6-hex; absent ⇒ no fill. */
  readonly fillHex?: string;
  /** Outline colour, 6-hex; absent ⇒ no outline. */
  readonly lineHex?: string;
  readonly lineWidthPt?: number;
  readonly verticalAnchor?: 'top' | 'middle' | 'bottom';
  /** Inner margins in points (Excel's defaults are 7.2 left/right, 3.6 top/bottom). */
  readonly insetsPt?: { readonly left?: number; readonly top?: number; readonly right?: number; readonly bottom?: number };
  /** `false` ⇒ the text runs on one line (`wrap="none"`). */
  readonly wrap?: boolean;
  readonly name?: string;
  /** §20.5.2.3 `fPrintsWithSheet="0"` — shown in the window, left off the paper. */
  readonly screenOnly?: true;
  /** §20.5.2.3 `fLocksWithSheet` — false lets a user move the box on a protected sheet. */
  readonly locked?: boolean;
}

/** document-kit: one paragraph of a {@link SheetTextBox}. */
export interface SheetTextParagraph {
  readonly runs: ReadonlyArray<SheetRichRun>;
  readonly align?: 'left' | 'center' | 'right' | 'justify';
}

/**
 * §20.5 SpreadsheetDrawingML — a chart frame anchored over a sheet's grid,
 * already sized from its two-cell anchor. `chartPartPath` keys into
 * {@link SheetDoc.chartData} for the resolved chart.
 */
export interface SheetChartRef {
  readonly chartPartPath: string;
  readonly widthPt: number;
  readonly heightPt: number;
  /** Where the anchor puts it, in points from the grid's top-left. */
  readonly xPt?: number;
  readonly yPt?: number;
  /**
   * §20.5.2.3 `fPrintsWithSheet="0"` — on the sheet, not on its paper: a
   * window shows it, a print leaves it out.
   */
  readonly screenOnly?: true;
  /** document-kit: the cells the frame is pinned to, as the file says; the writer keeps it. */
  readonly anchor?: SheetDrawingAnchor;
}

/**
 * §20.5.2.1 xdr:pic — a picture anchored over a sheet's grid, sized from its
 * anchor. The bytes live in {@link SheetDoc.resources}; `resourceId` keys into
 * it. The projection emits an ImageBlock per picture after the grid.
 */
export interface SheetImageRef {
  readonly resourceId: ResourceId;
  readonly widthPt: number;
  readonly heightPt: number;
  /** Where the anchor puts it, in points from the grid's top-left. */
  readonly xPt?: number;
  readonly yPt?: number;
  /**
   * §20.5.2.3 `fPrintsWithSheet="0"` — on the sheet, not on its paper: a
   * window shows it, a print leaves it out.
   */
  readonly screenOnly?: true;
  /** document-kit: the cells the picture is pinned to, as the file says; the writer keeps it. */
  readonly anchor?: SheetDrawingAnchor;
  /** document-kit: §20.5.2.8 `cNvPr name` / `descr` — the picture's name and alternative text. */
  readonly name?: string;
  readonly altText?: string;
}

/** One item (label + selection state) in a {@link SheetSlicer}. */
export interface SheetSlicerItem {
  /** The item's display label. */
  readonly label: string;
  /** Whether the item is currently selected (filtered in). */
  readonly selected: boolean;
}

/**
 * A slicer panel (xl/slicers + xl/slicerCaches, E-SHEET SV2) resolved against
 * its source so the projection can render it as a captioned button box after the
 * grid. Items + selection resolve for native-table slicers; an OLAP/pivot slicer
 * the cache cannot resolve inline degrades to a caption-only box.
 */
export interface SheetSlicer {
  readonly caption: string;
  readonly columnCount: number;
  readonly items: ReadonlyArray<SheetSlicerItem>;
  /**
   * Resolved fills + header text colour from the slicer style name + workbook
   * theme (the same accent heuristic as tables/pivots). Absent ⇒ a plain box.
   */
  readonly headerHex?: string;
  readonly selectedHex?: string;
  readonly headerTextHex?: string;
  readonly selectedTextHex?: string;
}

/**
 * §18.3.1.47 — a cell (or range) hyperlink resolved to an external URL (E-SHEET
 * W3). The projection stamps `run.href` on every cell the range covers.
 */
export interface SheetHyperlink {
  readonly ref: MergedRange;
  readonly url: string;
}

/**
 * A cell comment / note (E-SHEET W7): an A1 anchor, the resolved author display
 * name, the text body, and whether it came from the modern threaded comments
 * part (a conversation) or the legacy note part.
 */
export interface SheetComment {
  readonly ref: string;
  readonly author?: string;
  readonly text: string;
  /** The note as written, run by run with each run's own font — the bold "Author:" line included. */
  readonly runs?: ReadonlyArray<SheetRichRun>;
  readonly threaded: boolean;
  /**
   * The note's box, when its legacy VML shape SHOWS it (`<x:Visible/>`):
   * Excel draws a shown note on the sheet beside its cell, with a line to the
   * cell's corner, and prints it there when `<pageSetup cellComments>` is
   * `asDisplayed`. Absent ⇒ the note is only flagged in its cell.
   */
  readonly shown?: SheetNoteBox;
  /**
   * document-kit: the note's box as its legacy VML shape anchors it — LeftColumn,
   * LeftOffset, TopRow, TopOffset, RightColumn, RightOffset, BottomRow,
   * BottomOffset (cells 0-based, offsets in pixels at 96 per inch), shown or
   * not. Kept so a note written again keeps the size it was given.
   */
  readonly anchor?: readonly [number, number, number, number, number, number, number, number];
}

/**
 * Where a shown note stands and how it is painted. Distances are in points
 * from the sheet's top-left corner, measured in the file's own column order —
 * a sheet that reads from the right mirrors them with everything else.
 */
export interface SheetNoteBox {
  readonly xPt: number;
  readonly yPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
  /** The top-right corner of the cell (or merge) the note belongs to — its line ends there. */
  readonly cornerXPt: number;
  readonly cornerYPt: number;
  readonly fillHex: string;
  readonly lineHex: string;
  readonly shadow: boolean;
  /** The side the note's text is set to; absent ⇒ its start. */
  readonly textAlign?: 'left' | 'center' | 'right';
}

/**
 * A form control resolved against its ctrlProp part (E-SHEET W8): the display
 * name, the `objectType` (CheckBox / Radio / Spin / …) and the bit of state the
 * listing shows — `checked` for check/option buttons, `value` for
 * spin/scroll/list controls. Render-only.
 */
export interface SheetFormControl {
  /**
   * §18.3.1.19 `<control name>` — the shape's NAME, an identifier like
   * "CheckBox28". Excel shows it in the name box, never on the page; it is what
   * the after-the-grid listing calls a control that has no geometry.
   */
  readonly name?: string;
  /**
   * The visible label, from the control's legacy VML `<v:textbox>`. A control
   * drawn in place draws THIS beside its widget — never {@link name}, which is
   * an internal id: 45540_form_Header.xlsx has forty captionless check boxes
   * and printing their names put "CheckBox28" across the form's own text.
   */
  readonly caption?: string;
  readonly objectType?: string;
  readonly checked?: boolean;
  readonly value?: number;
  /** Where the control sits on the sheet, in points from the grid's origin. */
  readonly box?: SheetControlBox;
  /** The caption's declared size, when the shape names one. */
  readonly fontSizePt?: number;
}

/**
 * A control's rectangle on the sheet, in points from the grid's top-left — read
 * from its legacy VML shape, the only part that says where a control goes.
 * Absent when the drawing carries no geometry, in which case the control is
 * listed after the grid rather than drawn in place.
 */
export interface SheetControlBox {
  readonly xPt: number;
  readonly yPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
}

/**
 * An ActiveX control resolved against its activeX part (E-SHEET W10): the control
 * class (`type`, from the `<oleObject progId>` or, for a §18.3.1.19 `<control>`,
 * its class id) plus the visible state persisted in the property bag —
 * `caption`, `value` (checked/text/number, as a string) and OptionButton
 * `groupName`. Render-only.
 */
export interface SheetActiveXControl {
  readonly type: string;
  /** Where the control sits on the sheet — from the VML shape sharing its `shapeId`. */
  readonly box?: SheetControlBox;
  /** §18.3.1.19 `<control name>` — the control's identifier, when it came that way. */
  readonly name?: string;
  readonly caption?: string;
  readonly value?: string;
  readonly groupName?: string;
}

/** One worksheet: the parsed grid plus its resolved, anchor-ordered overlays. */
export interface Sheet {
  /** document-kit: a newly authored native PivotTable and its cache. Read pivots carry display metadata only. */
  readonly pivotParts?: {
    readonly id: number;
    readonly table: Uint8Array;
    readonly definition: Uint8Array;
    readonly records: Uint8Array;
  };
  /** The sheet (tab) name. */
  readonly name: string;
  /**
   * §18.2.19 `<sheet @state>` — the tab is `hidden` or `veryHidden`. Carried
   * because a consumer that shows the workbook (the HTML writer) may still want
   * it; the paginated projection skips it, as Excel and LibreOffice do.
   */
  readonly hidden?: boolean;
  /** document-kit: §18.2.19 `state="veryHidden"` — hidden so that only a macro can show it again. */
  readonly veryHidden?: boolean;
  /**
   * The grid + per-sheet geometry exactly as parsed: cells, columns, rows,
   * merges, dimensions, pageSetup/printOptions, manual breaks, drawingRelId.
   */
  readonly grid: ParsedWorksheet;
  /** Chart frames on this sheet, anchor-ordered (resolved data in {@link SheetDoc.chartData}). */
  readonly charts?: ReadonlyArray<SheetChartRef>;
  /** Picture frames on this sheet, anchor-ordered (bytes in {@link SheetDoc.resources}). */
  readonly images?: ReadonlyArray<SheetImageRef>;
  /** Drawing shapes on this sheet (E-SHEET W2), fully resolved + anchor-ordered. */
  readonly shapes?: ReadonlyArray<ShapeBlock>;
  /**
   * document-kit: text boxes for the xlsx writer, given by a builder. (A read
   * workbook's drawn shapes are in {@link shapes}; the writer writes those with
   * text as text boxes too.)
   */
  readonly textBoxes?: ReadonlyArray<SheetTextBox>;
  /**
   * The indexes into {@link shapes} of those that do not print with the sheet
   * (§20.5.2.3 `fPrintsWithSheet="0"`): a window shows them, paper does not.
   */
  readonly screenOnlyShapes?: ReadonlySet<number>;
  /**
   * Cell hyperlinks resolved to external URLs (E-SHEET W3); the projection sets
   * `run.href` on covered cells. In-workbook (location-only) links are not carried.
   */
  readonly hyperlinks?: ReadonlyArray<SheetHyperlink>;
  /** Slicer panels on this sheet (E-SHEET SV2), rendered after the grid + charts. */
  readonly slicers?: ReadonlyArray<SheetSlicer>;
  /**
   * Cell comments / notes (E-SHEET W7), legacy and threaded. The projection
   * lists them in a "Comments" section after the grid (mirroring Excel's "print
   * comments at end of sheet"); render-only.
   */
  readonly comments?: ReadonlyArray<SheetComment>;
  /**
   * Form controls on this sheet (E-SHEET W8), resolved to type + state. Listed
   * in a "Form controls" section after the grid; render-only.
   */
  readonly formControls?: ReadonlyArray<SheetFormControl>;
  /**
   * ActiveX controls on this sheet (E-SHEET W10), resolved to type + visible
   * state. Listed in an "ActiveX controls" section after the grid; render-only.
   */
  readonly activeXControls?: ReadonlyArray<SheetActiveXControl>;
}

/**
 * The SpreadsheetML IR tree (E-SHEET): a workbook of grid {@link Sheet}s plus
 * its workbook-scoped companions — the style table, shared-string table, defined
 * names, date system, parsed charts, binary resources and metadata. Cells keep
 * their RAW stored value + a style index; resolution (shared strings, number
 * formats, the style cascade, the print model) happens at the projection
 * boundary, never in the tree.
 */
export interface SheetDoc {
  /** Discriminant for {@link SourceDoc} (projected to a FlowDoc for rendering). */
  readonly kind: 'sheet';
  /** The workbook's worksheets, in tab order. */
  readonly sheets: ReadonlyArray<Sheet>;
  /** §18.8 workbook style table (cellXfs + fonts/fills/borders/numFmts). */
  readonly styles: XlsxStyles;
  /** §18.4 shared string table; a cell with type 's' indexes into it. */
  readonly sharedStrings: ReadonlyArray<string>;
  /**
   * §18.4.4 per-index rich-text runs (E-SHEET W6), parallel to sharedStrings —
   * `[i]` is defined only when shared string i carries per-run formatting.
   * Render-only: the writer flattens to plain text, so it is absent on round-trip.
   */
  readonly sharedStringRuns?: ReadonlyArray<ReadonlyArray<SheetRichRun> | undefined>;
  /** §18.2.5 workbook defined names (print areas/titles, named ranges). */
  readonly definedNames: ReadonlyArray<DefinedName>;
  /** §18.2.28 1904 date system (serial-to-date epoch). */
  readonly date1904: boolean;
  /** Parsed charts keyed by part path (SheetChartRef.chartPartPath). */
  readonly chartData?: ReadonlyMap<string, Chart>;
  /**
   * document-kit: chart parts as XML, keyed like {@link chartData}. The xlsx
   * writer writes one of these as it stands instead of re-serializing the
   * parsed chart, which keeps its cell references, axes, markers and line
   * styles. The reader fills it with each chart part as read; a builder fills
   * it with the charts it writes. Remove an entry to have the writer
   * serialize {@link chartData} instead.
   */
  readonly chartParts?: ReadonlyMap<string, string>;
  /** Content-addressed binary resources (sheet images). */
  readonly resources: ResourceStore;
  /** Document metadata from docProps/core.xml. */
  readonly info?: DocumentInfo;
  /**
   * §20.1.6.2 the workbook theme's colour scheme, slot name → 6-hex. Cell
   * colours are resolved against it at parse time; a header/footer's `&K` theme
   * reference is resolved at projection time, which is why the palette travels.
   */
  readonly themePalette?: ReadonlyMap<string, string>;
  /**
   * §18.3.* — how many embedded objects (`<oleObject progId="Package">` and the
   * like) the workbook carries. They print as an icon and a caption in Excel
   * and Calc, both of which live in a metafile; the projection reports them.
   */
  readonly embeddedObjects?: number;
  /**
   * §20.5.2.x — how many anchored pictures are a metafile (WMF / EMF / PICT)
   * rather than a raster. They keep their anchor and their box, and draw
   * nothing: replaying a metafile is a different feature from embedding an
   * image. The projection reports them.
   */
  readonly metafilePictures?: number;
  /**
   * document-kit: §18.2.2 `<calcPr>` — how Excel calculates. `fullCalcOnLoad`
   * makes it recalculate every formula when the file opens, which a writer that
   * does not calculate (this one) wants whenever it writes a formula.
   */
  readonly calcProperties?: WorkbookCalcProperties;
  /** document-kit: §18.2.29 `<workbookProtection>` — the workbook's structure and windows locked. */
  readonly workbookProtection?: WorkbookProtection;
  /** document-kit: §18.2.30 `<workbookView activeTab>` — the sheet shown when the file opens (0-based). */
  readonly activeTab?: number;
  /**
   * document-kit: the workbook's theme part (`xl/theme/theme1.xml`) as read,
   * byte for byte. The writer writes it back; without one it writes a default
   * Office theme.
   */
  readonly themePart?: Uint8Array;
  /** document-kit: `docProps/app.xml` — the application and company. */
  readonly appProperties?: WorkbookAppProperties;
  /**
   * document-kit: parts of the source package nothing in this tree models
   * (pivot caches, slicers, macros, custom XML, …), listed by the reader so a
   * writer can report what it leaves behind.
   */
  readonly unmodelledParts?: ReadonlyArray<string>;
}

/** document-kit: §18.2.2 `<calcPr>`. */
export interface WorkbookCalcProperties {
  readonly fullCalcOnLoad?: boolean;
  readonly calcId?: number;
  readonly calcMode?: 'auto' | 'manual' | 'autoNoTable';
}

/** document-kit: §18.2.29 `<workbookProtection>`. */
export interface WorkbookProtection {
  readonly lockStructure?: boolean;
  readonly lockWindows?: boolean;
  readonly password?: ProtectionPassword;
}

/** document-kit: `docProps/app.xml` (Extended Properties). */
export interface WorkbookAppProperties {
  readonly application?: string;
  readonly company?: string;
  readonly manager?: string;
}
