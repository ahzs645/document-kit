// XLSX writer (E-SHEET SD1) — SheetDoc → .xlsx. The first writer that consumes
// the SpreadsheetML IR node directly (not the FlowDoc projection): a meaningful
// spreadsheet writer is only possible on the grid tree, because the cells carry
// their RAW value + style index, which the print-model projection deliberately
// resolves away. Re-emits workbook / worksheets / sharedStrings / styles through
// the core OPC writer, so the SheetDoc is a stable round-trip fixpoint (SD2).
//
// Writes the full grid surface: cell values, shared strings, styles (numFmts/
// fonts/fills/borders/cellXfs/dxfs), merges, column widths, row heights, the
// page model (margins/setup/print options/breaks), conditional formatting,
// sparklines (extLst), table parts (SD1 + SD3a/b) and embedded charts — a sheet's
// drawing + chart parts, re-serialized from the parsed Chart model (WT1).
//
// document-kit: the writer also writes what a workbook needs to stay live and
// look the same when it is built rather than copied — formulas (normal, shared,
// array, dynamic array, data table) with their cached values and `calcPr`;
// sheet and workbook protection, protected ranges and cell protection; hidden
// rows, columns and sheets; column and row default styles and the sheet's
// default row height; the tab colour and window settings; 2010-extension data
// validations (a list drawn from another sheet); hyperlinks; every header and
// footer; named cell styles and table styles; rich text; the theme part and
// docProps; pictures and text boxes beside the charts; a chart part's own XML
// when the SheetDoc keeps it. What it still cannot write, it reports as a Loss.

import type { DocumentWriter, WriteResult } from '../core/ir/adapters';
import type {
  Sheet,
  SheetComment,
  SheetAnchorPoint,
  SheetChartRef,
  SheetDoc,
  SheetDrawingAnchor,
  SheetImageRef,
  SheetTextBox,
  SheetTextParagraph,
} from '../core/ir/sheet';
import type { Loss } from '../core/ir';
import type { OpcPart, OpcPartRelationships, Relationship } from '../core/opc';
import type { ShapeBlock } from '../core/document-model';
import type {
  CfRule,
  Cfvo,
  ConditionalFormat,
  DataValidation,
  DefinedName,
  Dxf,
  ExcelTable,
  HeaderFooter,
  ParsedSparkline,
  ParsedWorksheet,
  ProtectedRange,
  ProtectionPassword,
  SheetPane,
  SheetProtection,
  SheetRichRun,
  WorksheetCell,
  XlsxBorder,
  XlsxBorderEdge,
  XlsxCellXf,
  XlsxFill,
  XlsxFont,
  XlsxPageMargins,
  XlsxPageSetup,
  XlsxPrintOptions,
  XlsxStyles,
} from '../core/spreadsheet-model';

import { FEATURES } from '../core/ir';
import { chartSpaceXml } from '../core/drawingml/chart-serializer';
import { buildOpcPackage } from '../core/opc';
import { detectImageFormat } from '../core/images';

const encoder = new TextEncoder();
const EMU_PER_PT = 12700; // §20.1.2.1

const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL_OFFICE_DOCUMENT = `${RELS}/officeDocument`;
const REL_WORKSHEET = `${RELS}/worksheet`;
const REL_SHARED_STRINGS = `${RELS}/sharedStrings`;
const REL_STYLES = `${RELS}/styles`;
const REL_THEME = `${RELS}/theme`;
const REL_TABLE = `${RELS}/table`;
const REL_DRAWING = `${RELS}/drawing`;
const REL_CHART = `${RELS}/chart`;
const REL_IMAGE = `${RELS}/image`;
const REL_HYPERLINK = `${RELS}/hyperlink`;
const REL_COMMENTS = `${RELS}/comments`;
const REL_VML_DRAWING = `${RELS}/vmlDrawing`;
const CT_COMMENTS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const CT_VML = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
const REL_SHEET_METADATA = `${RELS}/sheetMetadata`;
const REL_EXTENDED_PROPERTIES = `${RELS}/extended-properties`;
const REL_CORE_PROPERTIES =
  'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties';
const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const CT_THEME = 'application/vnd.openxmlformats-officedocument.theme+xml';
const CT_METADATA = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml';
const CT_CORE = 'application/vnd.openxmlformats-package.core-properties+xml';
const CT_APP = 'application/vnd.openxmlformats-officedocument.extended-properties+xml';
const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

const CT_WORKBOOK = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const CT_WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const CT_SHARED_STRINGS =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml';
const CT_STYLES = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml';
const CT_TABLE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';

const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R_NS = RELS;

/** The media types the writer can embed a picture as, by its file extension. */
const IMAGE_TYPES: Readonly<Record<string, string>> = {
  png: 'image/png',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  tiff: 'image/tiff',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
};

/** document-kit: options for {@link writeXlsx}. */
export interface XlsxWriteOptions {
  /**
   * Set `<calcPr fullCalcOnLoad="1">`, so Excel recalculates every formula when
   * the file opens. Overrides {@link SheetDoc.calcProperties}; absent ⇒ the
   * SheetDoc's own setting.
   */
  readonly fullCalcOnLoad?: boolean;
}

/**
 * Serialize a {@link SheetDoc} back to a `.xlsx` (E-SHEET SD1). The first writer
 * that consumes the SpreadsheetML IR node directly (not the FlowDoc projection),
 * so the cells keep their RAW value + style index and the SheetDoc is a stable
 * round-trip fixpoint (SD2). Re-emits the full grid surface — values, formulas,
 * shared strings, styles, merges, column/row geometry, the page model,
 * protection, validations, conditional formatting, sparklines, table parts,
 * pictures, text boxes and embedded charts — through the core OPC writer.
 *
 * @param sheet   The spreadsheet IR tree to write.
 * @param options document-kit: write-time switches (recalculation on open).
 * @returns The encoded `.xlsx` bytes and the write-time losses: everything the
 *   SheetDoc carries that the file does not (comments, slicers, unmodelled
 *   parts, a chart frame whose data could not be resolved, …).
 */
export function writeXlsx(sheet: SheetDoc, options: XlsxWriteOptions = {}): WriteResult {
  const losses: Array<Loss> = [];

  const worksheetParts: Array<OpcPart> = [];
  const tableParts: Array<OpcPart> = [];
  const drawingParts: Array<OpcPart> = []; // drawingN.xml + chartN.xml (WT1)
  const mediaParts: Array<OpcPart> = [];
  // document-kit: §18.10 authoring. Each pivot has its own cache, with the cache definition
  // reachable from both xl/workbook.xml and the PivotTable part.
  const pivotParts: Array<OpcPart> = [];
  const pivotRels: Array<OpcPartRelationships> = [];
  const worksheetRels: Array<OpcPartRelationships> = [];
  const drawingRels: Array<OpcPartRelationships> = [];
  const sheetEntries: Array<SheetEntry> = [];
  const workbookRels: Array<Relationship> = [];
  const media = new Map<string, string>(); // resource id → media part path
  const commentParts: Array<OpcPart> = [];
  let tableCounter = 0;
  let commentCounter = 0;
  let drawingCounter = 0;
  let chartCounter = 0;
  let dynamicArrays = false;

  sheet.sheets.forEach((s, i) => {
    const idx = i + 1;
    const rid = `rId${idx}`;
    const wsPath = `xl/worksheets/sheet${idx}.xml`;

    const wsRels: Array<Relationship> = [];

    if (s.pivotParts) {
      const { id, table, definition, records } = s.pivotParts;
      const tableName = `pivotTables/pivotTable${id}.xml`;
      const cacheName = `pivotCache/pivotCacheDefinition${id}.xml`;
      const recordsName = `pivotCacheRecords${id}.xml`;
      const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
      pivotParts.push(
        { path: `xl/${tableName}`, data: table, contentType: type + 'pivotTable+xml' },
        { path: `xl/${cacheName}`, data: definition, contentType: type + 'pivotCacheDefinition+xml' },
        { path: `xl/pivotCache/${recordsName}`, data: records, contentType: type + 'pivotCacheRecords+xml' },
      );
      wsRels.push(rel('rIdPivot', `${RELS}/pivotTable`, `../${tableName}`));
      workbookRels.push(rel(`rIdCache${id}`, `${RELS}/pivotCacheDefinition`, cacheName));
      pivotRels.push(
        {
          sourcePart: `xl/${tableName}`,
          relationships: [rel('rId1', `${RELS}/pivotCacheDefinition`, `../${cacheName}`)],
        },
        {
          sourcePart: `xl/${cacheName}`,
          relationships: [rel('rId1', `${RELS}/pivotCacheRecords`, recordsName)],
        },
      );
    }

    // §18.5 table parts (E-SHEET SD3b): one tableN.xml per table + a worksheet
    // relationship; the worksheet's <tableParts> references them by rId.
    const tableRelIds: Array<string> = [];
    for (const t of s.grid.tables ?? []) {
      const tid = ++tableCounter;
      const tRid = `rIdTbl${tid}`;
      tableRelIds.push(tRid);
      tableParts.push({
        path: `xl/tables/table${tid}.xml`,
        data: encoder.encode(tableXml(t, tid)),
        contentType: CT_TABLE,
      });
      wsRels.push(rel(tRid, REL_TABLE, `../tables/table${tid}.xml`));
    }

    // §20.5 the sheet's drawing: chart frames (WT1), pictures and text boxes.
    const drawingRelId = emitSheetDrawing(s, sheet, idx, {
      drawingParts,
      drawingRels,
      mediaParts,
      media,
      wsRels,
      nextDrawing: () => ++drawingCounter,
      nextChart: () => ++chartCounter,
      losses,
    });

    // §18.3.1.47 hyperlinks: an external address is a relationship.
    const hyperlinkRelIds = new Map<number, string>();
    (s.grid.hyperlinks ?? []).forEach((h, hi) => {
      const target = h.target ?? hyperlinkTarget(s, h.ref);
      if (target === undefined) {
        if (h.location === undefined) {
          losses.push({
            severity: 'dropped',
            feature: FEATURES.hyperlinks,
            detail: `a hyperlink on ${h.ref} whose target could not be resolved was dropped`,
            where: `sheet "${s.name}"`,
          });
        }
        return;
      }
      const hRid = `rIdLink${hi + 1}`;
      hyperlinkRelIds.set(hi, hRid);
      wsRels.push({ id: hRid, type: REL_HYPERLINK, target, targetMode: 'External' });
    });

    // document-kit: §18.7 the sheet's notes — a comments part for what they say and a
    // legacy VML drawing for their boxes, which <legacyDrawing> names.
    let legacyDrawingRelId: string | undefined;
    if (s.comments && s.comments.length > 0) {
      const cid = ++commentCounter;
      wsRels.push(rel(`rIdCmt${cid}`, REL_COMMENTS, `../comments${cid}.xml`));
      legacyDrawingRelId = `rIdVml${cid}`;
      wsRels.push(rel(legacyDrawingRelId, REL_VML_DRAWING, `../drawings/vmlDrawing${cid}.vml`));
      commentParts.push(
        { path: `xl/comments${cid}.xml`, data: encoder.encode(commentsXml(s.comments)), contentType: CT_COMMENTS },
        { path: `xl/drawings/vmlDrawing${cid}.vml`, data: encoder.encode(notesVml(s.comments, cid)), contentType: CT_VML },
      );
    }

    if (wsRels.length > 0) worksheetRels.push({ sourcePart: wsPath, relationships: wsRels });

    if (s.grid.cells.some((c) => c.dynamicArray)) dynamicArrays = true;
    worksheetParts.push({
      path: wsPath,
      data: encoder.encode(worksheetXml(s.grid, tableRelIds, drawingRelId, hyperlinkRelIds, legacyDrawingRelId)),
      contentType: CT_WORKSHEET,
    });
    workbookRels.push(rel(rid, REL_WORKSHEET, `worksheets/sheet${idx}.xml`));
    sheetEntries.push({
      name: s.name,
      sheetId: idx,
      rid,
      ...(s.veryHidden ? { state: 'veryHidden' as const } : s.hidden ? { state: 'hidden' as const } : {}),
    });
    reportSheetLosses(s, losses);
  });

  // Shared strings + styles come after the sheets in the relationship list.
  const sstRid = `rId${sheet.sheets.length + 1}`;
  const stylesRid = `rId${sheet.sheets.length + 2}`;
  workbookRels.push(rel(sstRid, REL_SHARED_STRINGS, 'sharedStrings.xml'));
  workbookRels.push(rel(stylesRid, REL_STYLES, 'styles.xml'));

  const extraParts: Array<OpcPart> = [];
  if (sheet.themePart) {
    workbookRels.push(rel(`rId${sheet.sheets.length + 3}`, REL_THEME, 'theme/theme1.xml'));
    extraParts.push({ path: 'xl/theme/theme1.xml', data: sheet.themePart, contentType: CT_THEME });
  }
  if (dynamicArrays) {
    workbookRels.push(rel(`rId${sheet.sheets.length + 4}`, REL_SHEET_METADATA, 'metadata.xml'));
    extraParts.push({
      path: 'xl/metadata.xml',
      data: encoder.encode(DYNAMIC_ARRAY_METADATA),
      contentType: CT_METADATA,
    });
  }

  const rootRels: Array<Relationship> = [rel('rId1', REL_OFFICE_DOCUMENT, 'xl/workbook.xml')];
  if (sheet.info) {
    rootRels.push(rel('rId2', REL_CORE_PROPERTIES, 'docProps/core.xml'));
    extraParts.push({
      path: 'docProps/core.xml',
      data: encoder.encode(corePropertiesXml(sheet.info)),
      contentType: CT_CORE,
    });
  }
  if (sheet.appProperties) {
    rootRels.push(rel('rId3', REL_EXTENDED_PROPERTIES, 'docProps/app.xml'));
    extraParts.push({
      path: 'docProps/app.xml',
      data: encoder.encode(appPropertiesXml(sheet.appProperties)),
      contentType: CT_APP,
    });
  }

  const calc = {
    ...sheet.calcProperties,
    ...(options.fullCalcOnLoad !== undefined ? { fullCalcOnLoad: options.fullCalcOnLoad } : {}),
  };
  reportWorkbookLosses(sheet, losses);

  const bytes = buildOpcPackage({
    parts: [
      {
        path: 'xl/workbook.xml',
        data: encoder.encode(workbookXml(sheetEntries, sheet, calc)),
        contentType: CT_WORKBOOK,
      },
      ...worksheetParts,
      ...tableParts,
      ...pivotParts,
      ...commentParts,
      ...drawingParts,
      ...mediaParts,
      {
        path: 'xl/sharedStrings.xml',
        data: encoder.encode(sharedStringsXml(sheet.sharedStrings, sheet.sharedStringRuns)),
        contentType: CT_SHARED_STRINGS,
      },
      {
        path: 'xl/styles.xml',
        data: encoder.encode(stylesXml(sheet.styles)),
        contentType: CT_STYLES,
      },
      ...extraParts,
    ],
    rootRelationships: rootRels,
    partRelationships: [
      { sourcePart: 'xl/workbook.xml', relationships: workbookRels },
      ...worksheetRels,
      ...pivotRels,
      ...drawingRels,
    ],
    defaultsByExtension: {
      ...mediaDefaults(mediaParts),
      ...(commentParts.length > 0 ? { vml: CT_VML } : {}),
    },
  });

  return { bytes, losses };
}

/** The `.xlsx` {@link DocumentWriter}: a thin wrapper over {@link writeXlsx}. */
export const xlsxWriter: DocumentWriter<SheetDoc> = {
  id: 'xlsx',
  consumes: 'sheet',
  supports: new Set([FEATURES.text, FEATURES.tables]),
  write: (doc) => writeXlsx(doc),
};

interface SheetEntry {
  readonly name: string;
  readonly sheetId: number;
  readonly rid: string;
  readonly state?: 'hidden' | 'veryHidden';
}

function rel(id: string, type: string, target: string): Relationship {
  return { id, type, target, targetMode: 'Internal' };
}

function mediaDefaults(parts: ReadonlyArray<OpcPart>): Record<string, string> {
  const out: Record<string, string> = {};
  for (const p of parts) {
    const ext = p.path.slice(p.path.lastIndexOf('.') + 1);
    out[ext] = p.contentType;
  }
  return out;
}

// The address of a link the reader resolved onto the Sheet but not the grid.
function hyperlinkTarget(s: Sheet, ref: string): string | undefined {
  for (const h of s.hyperlinks ?? []) if (rangeRef(h.ref) === ref.replace(/\$/g, '')) return h.url;
  return undefined;
}

// ── losses ────────────────────────────────────────────────────────────────

// What a sheet carries that this writer does not write.
function reportSheetLosses(s: Sheet, losses: Array<Loss>): void {
  const where = `sheet "${s.name}"`;
  const drop = (feature: string, detail: string, severity: Loss['severity'] = 'dropped'): void => {
    losses.push({ severity, feature, detail, where });
  };
  const threaded = (s.comments ?? []).filter((c) => c.threaded).length;
  if (threaded > 0) {
    drop('comments', `${threaded} threaded comment(s) written as notes, without their replies' thread`, 'degraded');
  }
  if (s.slicers && s.slicers.length > 0) drop('slicers', `${s.slicers.length} slicer(s) not written`);
  if (s.formControls && s.formControls.length > 0) {
    drop('formControls', `${s.formControls.length} form control(s) not written`);
  }
  if (s.activeXControls && s.activeXControls.length > 0) {
    drop('activeX', `${s.activeXControls.length} ActiveX control(s) not written`);
  }
  if (s.grid.pivotTables && s.grid.pivotTables.length > 0) {
    drop(
      'pivotTables',
      `${s.grid.pivotTables.length} pivot table(s) written as plain cells`,
      'degraded',
    );
  }
  if (s.grid.chartSheet) {
    drop('charts', 'a chart sheet is written as a worksheet holding its chart', 'degraded');
  }
  const vm = s.grid.cells.filter((c) => c.valueMetadataIndex !== undefined).length;
  if (vm > 0) drop('richValues', `${vm} cell(s) holding a rich value (a picture in a cell, …) keep only their stand-in value`, 'degraded');
}

// What the workbook carries that this writer does not write.
function reportWorkbookLosses(doc: SheetDoc, losses: Array<Loss>): void {
  if (doc.embeddedObjects) {
    losses.push({
      severity: 'dropped',
      feature: 'embeddedObjects',
      detail: `${doc.embeddedObjects} embedded object(s) not written`,
    });
  }
  const groups = new Map<string, Array<string>>();
  for (const p of doc.unmodelledParts ?? []) {
    // One report per kind of part: its folder (`xl/activeX`, `customXml`), or a
    // lone part's own name (`xl/vbaProject.bin`, `docProps/custom.xml`).
    const segs = p.split('/').filter((seg) => seg !== '_rels');
    const key =
      segs.length >= 3 ? `${segs[0]}/${segs[1]}` : segs[0] === 'customXml' ? 'customXml' : segs.join('/');
    const list = groups.get(key) ?? [];
    list.push(p);
    groups.set(key, list);
  }
  for (const [key, parts] of groups) {
    losses.push({
      severity: 'dropped',
      feature: 'package',
      detail: `${key}: ${parts.length} part(s) not modelled, not written`,
    });
  }
  if (doc.styles.fonts.some((f) => f.colorRef?.startsWith('theme:'))) {
    losses.push({
      severity: 'substituted',
      feature: FEATURES.cellFormatting,
      detail: 'theme colours are written as the RGB values they resolved to',
    });
  }
}

// ── the sheet drawing: charts (WT1), pictures, text boxes ──────────────────

interface DrawingEmitCtx {
  readonly drawingParts: Array<OpcPart>;
  readonly drawingRels: Array<OpcPartRelationships>;
  readonly mediaParts: Array<OpcPart>;
  readonly media: Map<string, string>;
  readonly wsRels: Array<Relationship>;
  readonly nextDrawing: () => number;
  readonly nextChart: () => number;
  readonly losses: Array<Loss>;
}

// Emit a sheet's drawing: one drawingN.xml holding its chart frames (each
// referencing a chartN.xml), pictures (each referencing a media part) and text
// boxes. Returns the worksheet relationship id of the drawing, or undefined
// when the sheet has nothing to draw.
function emitSheetDrawing(
  s: Sheet,
  doc: SheetDoc,
  idx: number,
  ctx: DrawingEmitCtx,
): string | undefined {
  const anchors: Array<string> = [];
  const dRels: Array<Relationship> = [];
  let shapeId = 1;
  const where = `sheet "${s.name}"`;

  (s.charts ?? []).forEach((ref, ci) => {
    const chart = doc.chartData?.get(ref.chartPartPath);
    const raw = doc.chartParts?.get(ref.chartPartPath);
    const rawUsable = raw !== undefined && !/\br:(id|embed|link)=/.test(raw);
    if (!chart && !rawUsable) {
      ctx.losses.push({
        severity: 'dropped',
        feature: FEATURES.charts,
        detail: `sheet "${s.name}": a chart frame had no resolved data and was dropped`,
      });
      return;
    }
    if (raw !== undefined && !rawUsable) {
      ctx.losses.push({
        severity: 'degraded',
        feature: FEATURES.charts,
        detail: 'a chart that refers to parts of its own (pictures, drawn shapes, embedded data) is redrawn from its cached data',
        where,
      });
    }
    const cid = ctx.nextChart();
    ctx.drawingParts.push({
      path: `xl/charts/chart${cid}.xml`,
      data: encoder.encode(rawUsable ? raw : chartSpaceXml(chart!)),
      contentType: CT_CHART,
    });
    const cRel = `rIdChart${ci + 1}`;
    dRels.push(rel(cRel, REL_CHART, `../charts/chart${cid}.xml`));
    shapeId++;
    anchors.push(
      anchorXml(
        ref,
        chartFrameXml(cRel, shapeId, `Chart ${ci + 1}`, ref),
        { legacyIndex: ci },
      ),
    );
  });

  (s.images ?? []).forEach((img, pi) => {
    const bytes = doc.resources.get(img.resourceId);
    const ext = bytes ? imageExtension(bytes) : undefined;
    if (!bytes || !ext) {
      ctx.losses.push({
        severity: 'dropped',
        feature: FEATURES.images,
        detail: 'a picture in a format that cannot be embedded was dropped',
        where,
      });
      return;
    }
    let path = ctx.media.get(img.resourceId);
    if (!path) {
      path = `xl/media/image${ctx.media.size + 1}.${ext}`;
      ctx.media.set(img.resourceId, path);
      ctx.mediaParts.push({ path, data: bytes, contentType: IMAGE_TYPES[ext]! });
    }
    const pRel = `rIdImg${pi + 1}`;
    dRels.push(rel(pRel, REL_IMAGE, `../media/${path.slice('xl/media/'.length)}`));
    shapeId++;
    anchors.push(anchorXml(img, pictureXml(img, pRel, shapeId, pi), {}));
  });

  const boxes: Array<SheetTextBox> = [...(s.textBoxes ?? [])];
  (s.shapes ?? []).forEach((shape, si) => {
    const box = shapeAsTextBox(shape, s.screenOnlyShapes?.has(si) ?? false, ctx.losses, where);
    if (box) boxes.push(box);
  });
  boxes.forEach((box, bi) => {
    shapeId++;
    anchors.push(anchorXml(box, textBoxXml(box, shapeId, bi), {}));
  });

  if (anchors.length === 0) return undefined;

  const did = ctx.nextDrawing();
  const drawingPath = `xl/drawings/drawing${did}.xml`;
  ctx.drawingParts.push({
    path: drawingPath,
    data: encoder.encode(
      `${XML_DECL}<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${A_NS}">${anchors.join('')}</xdr:wsDr>`,
    ),
    contentType: CT_DRAWING,
  });
  if (dRels.length > 0) ctx.drawingRels.push({ sourcePart: drawingPath, relationships: dRels });
  const dRid = `rIdDraw${idx}`;
  ctx.wsRels.push(rel(dRid, REL_DRAWING, `../drawings/drawing${did}.xml`));
  return dRid;
}

function imageExtension(bytes: Uint8Array): string | undefined {
  const fmt = detectImageFormat(bytes);
  if (fmt === 'png' || fmt === 'jpeg' || fmt === 'gif' || fmt === 'bmp' || fmt === 'tiff') {
    return fmt;
  }
  // The two Windows metafiles Excel embeds as they are: EMF (EMR_HEADER with
  // " EMF" at byte 40) and placeable WMF (D7 CD C6 9A).
  if (
    bytes.length > 44 &&
    bytes[0] === 1 &&
    bytes[40] === 0x20 &&
    bytes[41] === 0x45 &&
    bytes[42] === 0x4d &&
    bytes[43] === 0x46
  ) {
    return 'emf';
  }
  if (bytes.length > 4 && bytes[0] === 0xd7 && bytes[1] === 0xcd && bytes[2] === 0xc6 && bytes[3] === 0x9a) {
    return 'wmf';
  }
  return undefined;
}

interface Placed {
  readonly anchor?: SheetDrawingAnchor;
  readonly xPt?: number;
  readonly yPt?: number;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly screenOnly?: true;
  readonly locked?: boolean;
}

// One anchor around a drawing object. With an anchor the object is pinned to
// cells (two-cell when it names both corners, one-cell otherwise); without one
// it is placed at its point from the grid's origin (an absolute anchor); a
// chart with neither — a SheetDoc from before anchors were kept — is stacked
// down column A as the writer always did.
function anchorXml(p: Placed, content: string, opts: { legacyIndex?: number }): string {
  const cx = emu(p.widthPt);
  const cy = emu(p.heightPt);
  const client =
    p.screenOnly || p.locked === false
      ? `<xdr:clientData${p.locked === false ? ' fLocksWithSheet="0"' : ''}${
          p.screenOnly ? ' fPrintsWithSheet="0"' : ''
        }/>`
      : '<xdr:clientData/>';
  if (p.anchor?.to) {
    const editAs = p.anchor.editAs ? ` editAs="${p.anchor.editAs}"` : '';
    return (
      `<xdr:twoCellAnchor${editAs}>${markerXml('from', p.anchor.from)}${markerXml('to', p.anchor.to)}` +
      content +
      client +
      '</xdr:twoCellAnchor>'
    );
  }
  if (p.anchor) {
    return (
      `<xdr:oneCellAnchor>${markerXml('from', p.anchor.from)}<xdr:ext cx="${cx}" cy="${cy}"/>` +
      content +
      client +
      '</xdr:oneCellAnchor>'
    );
  }
  if (p.xPt !== undefined && p.yPt !== undefined) {
    return (
      `<xdr:absoluteAnchor><xdr:pos x="${emu(p.xPt)}" y="${emu(p.yPt)}"/><xdr:ext cx="${cx}" cy="${cy}"/>` +
      content +
      client +
      '</xdr:absoluteAnchor>'
    );
  }
  const row = (opts.legacyIndex ?? 0) * 16;
  return (
    '<xdr:oneCellAnchor>' +
    `<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff>` +
    `<xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
    `<xdr:ext cx="${cx}" cy="${cy}"/>` +
    content +
    client +
    '</xdr:oneCellAnchor>'
  );
}

function markerXml(tag: 'from' | 'to', m: SheetAnchorPoint): string {
  return (
    `<xdr:${tag}><xdr:col>${m.column}</xdr:col><xdr:colOff>${emu(m.columnOffsetPt ?? 0)}</xdr:colOff>` +
    `<xdr:row>${m.row}</xdr:row><xdr:rowOff>${emu(m.rowOffsetPt ?? 0)}</xdr:rowOff></xdr:${tag}>`
  );
}

function emu(pt: number): number {
  return Math.round(pt * EMU_PER_PT);
}

function xfrmXml(p: Placed): string {
  return (
    `<a:xfrm><a:off x="${emu(p.xPt ?? 0)}" y="${emu(p.yPt ?? 0)}"/>` +
    `<a:ext cx="${emu(p.widthPt)}" cy="${emu(p.heightPt)}"/></a:xfrm>`
  );
}

function chartFrameXml(chartRelId: string, id: number, name: string, ref: SheetChartRef): string {
  const cx = emu(ref.widthPt);
  const cy = emu(ref.heightPt);
  return (
    '<xdr:graphicFrame macro="">' +
    `<xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${escapeAttr(name)}"/>` +
    '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
    `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></xdr:xfrm>` +
    `<a:graphic><a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" xmlns:r="${R_NS}" r:id="${chartRelId}"/></a:graphicData></a:graphic>` +
    '</xdr:graphicFrame>'
  );
}

function pictureXml(img: SheetImageRef, relId: string, id: number, index: number): string {
  const name = img.name ?? `Picture ${index + 1}`;
  return (
    '<xdr:pic><xdr:nvPicPr>' +
    `<xdr:cNvPr id="${id}" name="${escapeAttr(name)}"${img.altText ? ` descr="${escapeAttr(img.altText)}"` : ''}/>` +
    '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
    `<xdr:blipFill><a:blip xmlns:r="${R_NS}" r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
    `<xdr:spPr>${xfrmXml(img)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
    '</xdr:pic>'
  );
}

function textBoxXml(box: SheetTextBox, id: number, index: number): string {
  const name = box.name ?? `TextBox ${index + 1}`;
  const fill = box.fillHex ? `<a:solidFill><a:srgbClr val="${box.fillHex}"/></a:solidFill>` : '<a:noFill/>';
  const line = box.lineHex
    ? `<a:ln w="${emu(box.lineWidthPt ?? 0.75)}"><a:solidFill><a:srgbClr val="${box.lineHex}"/></a:solidFill></a:ln>`
    : '<a:ln><a:noFill/></a:ln>';
  const ins = box.insetsPt ?? {};
  const insets =
    (ins.left !== undefined ? ` lIns="${emu(ins.left)}"` : '') +
    (ins.top !== undefined ? ` tIns="${emu(ins.top)}"` : '') +
    (ins.right !== undefined ? ` rIns="${emu(ins.right)}"` : '') +
    (ins.bottom !== undefined ? ` bIns="${emu(ins.bottom)}"` : '');
  const anchor =
    box.verticalAnchor === 'middle' ? 'ctr' : box.verticalAnchor === 'bottom' ? 'b' : 't';
  const paragraphs = box.paragraphs.length > 0 ? box.paragraphs : [{ runs: [] }];
  return (
    '<xdr:sp macro="" textlink="">' +
    `<xdr:nvSpPr><xdr:cNvPr id="${id}" name="${escapeAttr(name)}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>` +
    `<xdr:spPr>${xfrmXml(box)}<a:prstGeom prst="${escapeAttr(box.geometry ?? 'rect')}"><a:avLst/></a:prstGeom>${fill}${line}</xdr:spPr>` +
    `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="${box.wrap === false ? 'none' : 'square'}"${insets} rtlCol="0" anchor="${anchor}"/><a:lstStyle/>` +
    paragraphs.map(drawingParagraphXml).join('') +
    '</xdr:txBody></xdr:sp>'
  );
}

function drawingParagraphXml(p: SheetTextParagraph): string {
  const algn =
    p.align === 'center' ? 'ctr' : p.align === 'right' ? 'r' : p.align === 'justify' ? 'just' : 'l';
  const runs = p.runs
    .map((r) => {
      const rPr = drawingRunPr(r);
      return r.text
        .split('\n')
        .map((part) => `<a:r>${rPr}<a:t>${escapeText(part)}</a:t></a:r>`)
        .join(`<a:br>${rPr}</a:br>`);
    })
    .join('');
  const first = p.runs[0];
  const end = first?.sizePt !== undefined ? `<a:endParaRPr lang="en-US" sz="${Math.round(first.sizePt * 100)}"/>` : '';
  return `<a:p><a:pPr algn="${algn}"/>${runs}${end}</a:p>`;
}

function drawingRunPr(r: SheetRichRun): string {
  const attrs =
    ' lang="en-US"' +
    (r.sizePt !== undefined ? ` sz="${Math.round(r.sizePt * 100)}"` : '') +
    (r.bold ? ' b="1"' : '') +
    (r.italic ? ' i="1"' : '') +
    (r.underline ? ' u="sng"' : '') +
    (r.strike ? ' strike="sngStrike"' : '') +
    (r.vertAlign === 'superscript' ? ' baseline="30000"' : r.vertAlign === 'subscript' ? ' baseline="-25000"' : '');
  const color = r.colorHex ? `<a:solidFill><a:srgbClr val="${r.colorHex}"/></a:solidFill>` : '';
  const font = r.fontName
    ? `<a:latin typeface="${escapeAttr(r.fontName)}"/><a:cs typeface="${escapeAttr(r.fontName)}"/>`
    : '';
  return `<a:rPr${attrs}>${color}${font}</a:rPr>`;
}

// A drawn shape read from a workbook, as a text box the writer can write: its
// box, preset geometry, solid fill, outline and text. A group, a custom
// geometry or a picture fill is reported rather than written.
function shapeAsTextBox(
  shape: ShapeBlock,
  screenOnly: boolean,
  losses: Array<Loss>,
  where: string,
): SheetTextBox | undefined {
  if (shape.children && shape.children.length > 0) {
    losses.push({ severity: 'dropped', feature: FEATURES.shapes, detail: 'a group of shapes was not written', where });
    return undefined;
  }
  if (shape.geometry.kind !== 'preset') {
    losses.push({ severity: 'dropped', feature: FEATURES.shapes, detail: 'a shape with a custom outline was not written', where });
    return undefined;
  }
  if (shape.fill.kind === 'gradient' || shape.fill.kind === 'picture' || shape.shadow || shape.transform) {
    losses.push({
      severity: 'degraded',
      feature: FEATURES.shapes,
      detail: 'a shape is written with a plain fill, no shadow and no rotation',
      where,
    });
  }
  const paragraphs: Array<SheetTextParagraph> = [];
  for (const el of shape.text?.content ?? []) {
    if (el.kind !== 'paragraph') continue;
    const align = el.paragraph.properties.alignment;
    paragraphs.push({
      runs: el.paragraph.runs.map((r) => {
        const p = r.properties;
        const font = p.fontFamily?.ascii ?? p.fontFamily?.hAnsi;
        return {
          text: r.text,
          ...(p.bold ? { bold: true } : {}),
          ...(p.italic ? { italic: true } : {}),
          ...(p.underline && p.underline !== 'none' ? { underline: true } : {}),
          ...(p.strike ? { strike: true } : {}),
          ...(p.colorHex ? { colorHex: p.colorHex } : {}),
          ...(p.fontSizePt !== undefined ? { sizePt: p.fontSizePt } : {}),
          ...(font ? { fontName: font } : {}),
        };
      }),
      ...(align === 'center' || align === 'right'
        ? { align }
        : align === 'both' || align === 'distribute'
          ? { align: 'justify' as const }
          : {}),
    });
  }
  const t = shape.text;
  const fillHex = shape.fill.kind === 'solid' ? shape.fill.colorHex : shape.fill.gradient?.stops?.[0]?.colorHex;
  const lineHex = shape.line && shape.line.fill !== 'none' ? shape.line.colorHex : undefined;
  return {
    xPt: shape.float?.posH?.offsetPt ?? 0,
    yPt: shape.float?.posV?.offsetPt ?? 0,
    widthPt: shape.width,
    heightPt: shape.height,
    paragraphs,
    geometry: shape.geometry.preset ?? 'rect',
    ...(fillHex ? { fillHex } : {}),
    ...(lineHex ? { lineHex } : {}),
    ...(shape.line?.width !== undefined ? { lineWidthPt: shape.line.width } : {}),
    ...(t?.anchor === 'ctr' ? { verticalAnchor: 'middle' as const } : t?.anchor === 'b' ? { verticalAnchor: 'bottom' as const } : {}),
    ...(t?.noWrap ? { wrap: false } : {}),
    ...(t && (t.insetLeft !== undefined || t.insetTop !== undefined || t.insetRight !== undefined || t.insetBottom !== undefined)
      ? {
          insetsPt: {
            ...(t.insetLeft !== undefined ? { left: t.insetLeft } : {}),
            ...(t.insetTop !== undefined ? { top: t.insetTop } : {}),
            ...(t.insetRight !== undefined ? { right: t.insetRight } : {}),
            ...(t.insetBottom !== undefined ? { bottom: t.insetBottom } : {}),
          },
        }
      : {}),
    ...(screenOnly ? { screenOnly: true as const } : {}),
  };
}

// ── workbook.xml ───────────────────────────────────────────────────────────

function workbookXml(
  sheets: ReadonlyArray<SheetEntry>,
  doc: SheetDoc,
  calc: { fullCalcOnLoad?: boolean; calcId?: number; calcMode?: string },
): string {
  const sheetTags = sheets
    .map(
      (s) =>
        `<sheet name="${escapeAttr(s.name)}" sheetId="${s.sheetId}"${s.state ? ` state="${s.state}"` : ''} r:id="${s.rid}"/>`,
    )
    .join('');
  const definedNames: ReadonlyArray<DefinedName> = doc.definedNames;
  const definedNamesXml =
    definedNames.length > 0
      ? `<definedNames>${definedNames
          .map(
            (d) =>
              `<definedName name="${escapeAttr(d.name)}"${
                d.localSheetId !== undefined ? ` localSheetId="${d.localSheetId}"` : ''
              }>${escapeText(d.value)}</definedName>`,
          )
          .join('')}</definedNames>`
      : '';
  const wp = doc.workbookProtection;
  const protection = wp
    ? `<workbookProtection${passwordAttrs(wp.password, 'workbook')}${
        wp.lockStructure ? ' lockStructure="1"' : ''
      }${wp.lockWindows ? ' lockWindows="1"' : ''}/>`
    : '';
  const views =
    doc.activeTab !== undefined && doc.activeTab > 0
      ? `<bookViews><workbookView activeTab="${doc.activeTab}"/></bookViews>`
      : '';
  // document-kit: only a newly authored pivot includes the fields and cache needed for refresh.
  const caches = doc.sheets.map(({ pivotParts }) => pivotParts
    ? `<pivotCache cacheId="${pivotParts.id}" r:id="rIdCache${pivotParts.id}"/>` : '').join('');
  const calcAttrs =
    (calc.calcId !== undefined ? ` calcId="${calc.calcId}"` : '') +
    (calc.calcMode !== undefined && calc.calcMode !== 'auto' ? ` calcMode="${calc.calcMode}"` : '') +
    (calc.fullCalcOnLoad ? ' fullCalcOnLoad="1"' : '');
  return (
    XML_DECL +
    `<workbook xmlns="${MAIN_NS}" xmlns:r="${R_NS}">` +
    (doc.date1904 ? '<workbookPr date1904="1"/>' : '') +
    protection +
    views +
    `<sheets>${sheetTags}</sheets>` +
    definedNamesXml +
    (calcAttrs ? `<calcPr${calcAttrs}/>` : '') +
    (caches ? `<pivotCaches>${caches}</pivotCaches>` : '') +
    '</workbook>'
  );
}

// §18.2.29 / §18.3.1.85 — a stored password hash; `prefix` is `workbook` for
// workbookProtection's own spelling (workbookAlgorithmName, workbookPassword).
function passwordAttrs(p: ProtectionPassword | undefined, prefix: '' | 'workbook' = ''): string {
  if (!p) return '';
  const n = (name: string): string =>
    prefix ? `${prefix}${name[0]!.toUpperCase()}${name.slice(1)}` : name;
  return (
    (p.legacy ? ` ${n('password')}="${escapeAttr(p.legacy)}"` : '') +
    (p.algorithmName ? ` ${n('algorithmName')}="${escapeAttr(p.algorithmName)}"` : '') +
    (p.hashValue ? ` ${n('hashValue')}="${escapeAttr(p.hashValue)}"` : '') +
    (p.saltValue ? ` ${n('saltValue')}="${escapeAttr(p.saltValue)}"` : '') +
    (p.spinCount !== undefined ? ` ${n('spinCount')}="${p.spinCount}"` : '')
  );
}

// ── docProps ───────────────────────────────────────────────────────────────

function corePropertiesXml(info: NonNullable<SheetDoc['info']>): string {
  const el = (tag: string, v: string | undefined): string =>
    v ? `<${tag}>${escapeText(v)}</${tag}>` : '';
  const date = (tag: string, d: Date | undefined): string =>
    d && !Number.isNaN(d.getTime())
      ? `<${tag} xsi:type="dcterms:W3CDTF">${d.toISOString().replace(/\.\d{3}Z$/, 'Z')}</${tag}>`
      : '';
  return (
    XML_DECL +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    el('dc:title', info.title) +
    el('dc:subject', info.subject) +
    el('dc:creator', info.author) +
    el('cp:keywords', info.keywords) +
    date('dcterms:created', info.creationDate) +
    date('dcterms:modified', info.modificationDate) +
    '</cp:coreProperties>'
  );
}

function appPropertiesXml(app: NonNullable<SheetDoc['appProperties']>): string {
  const el = (tag: string, v: string | undefined): string =>
    v ? `<${tag}>${escapeText(v)}</${tag}>` : '';
  return (
    XML_DECL +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    el('Application', app.application) +
    el('Manager', app.manager) +
    el('Company', app.company) +
    '</Properties>'
  );
}

// §18.3.1.4 `cm` → the dynamic-array metadata Excel 365 writes for a spilling
// formula: one cell-metadata block pointing at the XLDAPR future metadata.
const DYNAMIC_ARRAY_METADATA =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  `<metadata xmlns="${MAIN_NS}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">` +
  '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>' +
  '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' +
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>' +
  '</metadata>';

// ── worksheet.xml ──────────────────────────────────────────────────────────

function worksheetXml(
  grid: ParsedWorksheet,
  tableRelIds: ReadonlyArray<string> = [],
  drawingRelId?: string,
  hyperlinkRelIds: ReadonlyMap<number, string> = new Map(),
  legacyDrawingRelId?: string,
): string {
  const dimension =
    grid.maxRow >= 0 && grid.maxColumn >= 0
      ? `<dimension ref="A1:${cellRef(grid.maxRow, grid.maxColumn)}"/>`
      : '<dimension ref="A1"/>';

  const rowMeta = new Map<number, { h?: { heightPt: number; customHeight: boolean; hidden?: boolean }; s?: number }>();
  for (const rh of grid.rowHeights) {
    rowMeta.set(rh.row, { ...rowMeta.get(rh.row), h: rh });
  }
  for (const rs of grid.rowStyles ?? []) {
    rowMeta.set(rs.row, { ...rowMeta.get(rs.row), s: rs.styleIndex });
  }

  // Group cells by row, ascending; cells within a row ascending by column.
  const cellsByRow = new Map<number, Array<WorksheetCell>>();
  for (const cell of grid.cells) {
    let row = cellsByRow.get(cell.row);
    if (!row) {
      row = [];
      cellsByRow.set(cell.row, row);
    }
    row.push(cell);
  }
  const rowIndices = new Set<number>([...cellsByRow.keys(), ...rowMeta.keys()]);
  const sortedRows = [...rowIndices].sort((a, b) => a - b);

  const rowsXml = sortedRows
    .map((r) => {
      const cells = (cellsByRow.get(r) ?? []).slice().sort((a, b) => a.column - b.column);
      const meta = rowMeta.get(r);
      const h = meta?.h;
      const styleAttrs = meta?.s !== undefined ? ` s="${meta.s}" customFormat="1"` : '';
      const heightAttrs = h
        ? (h.hidden && h.heightPt === 0 ? '' : ` ht="${h.heightPt}"`) +
          (h.customHeight ? ' customHeight="1"' : '') +
          (h.hidden ? ' hidden="1"' : '')
        : '';
      return `<row r="${r + 1}"${styleAttrs}${heightAttrs}>${cells.map(cellXml).join('')}</row>`;
    })
    .join('');

  const mergesXml =
    grid.merges.length > 0
      ? `<mergeCells count="${grid.merges.length}">${grid.merges
          .map(
            (m) =>
              `<mergeCell ref="${cellRef(m.startRow, m.startColumn)}:${cellRef(
                m.endRow,
                m.endColumn,
              )}"/>`,
          )
          .join('')}</mergeCells>`
      : '';

  const x14Validations = (grid.dataValidations ?? []).filter(wantsExtendedForm);
  const plainValidations = (grid.dataValidations ?? []).filter((dv) => !wantsExtendedForm(dv));

  // Worksheet child order follows the ECMA-376 §18.3.1.99 sequence so the output
  // opens in Excel and round-trips through the reader (E-SHEET SD3a).
  return (
    XML_DECL +
    `<worksheet xmlns="${MAIN_NS}" xmlns:r="${R_NS}">` +
    sheetPrXml(grid) +
    dimension +
    sheetViewsXml(grid) +
    sheetFormatPrXml(grid) +
    colsXml(grid) +
    `<sheetData>${rowsXml}</sheetData>` +
    sheetProtectionXml(grid.protection) +
    protectedRangesXml(grid.protectedRanges) +
    mergesXml +
    conditionalFormattingXml(grid.conditionalFormats) +
    dataValidationsXml(plainValidations) +
    hyperlinksXml(grid, hyperlinkRelIds) +
    printOptionsXml(grid.printOptions) +
    pageMarginsXml(grid.pageMargins) +
    pageSetupXml(grid.pageSetup) +
    headerFooterXml(grid.headerFooter) +
    breaksXml('rowBreaks', grid.rowBreaks) +
    breaksXml('colBreaks', grid.colBreaks) +
    // §18.3.1.99 child order: <drawing> precedes <tableParts>, both before extLst.
    (drawingRelId ? `<drawing r:id="${drawingRelId}"/>` : '') +
    (legacyDrawingRelId ? `<legacyDrawing r:id="${legacyDrawingRelId}"/>` : '') +
    (tableRelIds.length > 0
      ? `<tableParts count="${tableRelIds.length}">${tableRelIds
          .map((id) => `<tablePart r:id="${id}"/>`)
          .join('')}</tableParts>`
      : '') +
    extLstXml(x14Validations, grid.sparklines) +
    '</worksheet>'
  );
}

// §18.3.1.82 <sheetPr>: the tab colour, then the fit-to-page switch.
function sheetPrXml(grid: ParsedWorksheet): string {
  const tab = grid.tabColorHex ? `<tabColor rgb="FF${grid.tabColorHex}"/>` : '';
  const fit = grid.fitToPage ? '<pageSetUpPr fitToPage="1"/>' : '';
  return tab || fit ? `<sheetPr>${tab}${fit}</sheetPr>` : '';
}

// §18.3.1.81 <sheetFormatPr> — written when the sheet set any of its defaults.
function sheetFormatPrXml(grid: ParsedWorksheet): string {
  if (
    grid.defaultRowHeightPt === undefined &&
    grid.defaultColWidthChars === undefined &&
    grid.baseColWidthChars === undefined
  ) {
    return '';
  }
  return (
    '<sheetFormatPr' +
    (grid.baseColWidthChars !== undefined ? ` baseColWidth="${grid.baseColWidthChars}"` : '') +
    (grid.defaultColWidthChars !== undefined ? ` defaultColWidth="${grid.defaultColWidthChars}"` : '') +
    ` defaultRowHeight="${grid.defaultRowHeightPt ?? 15}"` +
    (grid.customDefaultRowHeight ? ' customHeight="1"' : '') +
    '/>'
  );
}

// §18.3.1.13 <cols> — widths, hidden flags and default styles, which the model
// keeps apart, written as one run of <col> spans cut wherever either changes.
function colsXml(grid: ParsedWorksheet): string {
  const widths = grid.columns;
  const styles = grid.columnStyles ?? [];
  if (widths.length === 0 && styles.length === 0) return '';
  const cuts = new Set<number>();
  for (const c of [...widths, ...styles]) {
    cuts.add(c.min);
    cuts.add(c.max + 1);
  }
  const points = [...cuts].sort((a, b) => a - b);
  const segs: Array<{ min: number; max: number; key: string; xml: string }> = [];
  for (let i = 0; i + 1 < points.length; i++) {
    const min = points[i]!;
    const max = points[i + 1]! - 1;
    const w = lastCovering(widths, min);
    const st = lastCovering(styles, min);
    if (!w && !st) continue;
    const attrs =
      (w ? ` width="${w.widthChars}"${w.widthChars > 0 || !w.hidden ? ' customWidth="1"' : ''}` : '') +
      (st ? ` style="${st.styleIndex}"` : '') +
      (w?.hidden ? ' hidden="1"' : '');
    const prev = segs[segs.length - 1];
    if (prev && prev.max + 1 === min && prev.key === attrs) {
      prev.max = max;
      continue;
    }
    segs.push({ min, max, key: attrs, xml: attrs });
  }
  if (segs.length === 0) return '';
  return `<cols>${segs.map((s) => `<col min="${s.min}" max="${s.max}"${s.xml}/>`).join('')}</cols>`;
}

function lastCovering<T extends { min: number; max: number }>(
  list: ReadonlyArray<T>,
  col: number,
): T | undefined {
  let found: T | undefined;
  for (const c of list) if (col >= c.min && col <= c.max) found = c;
  return found;
}

// §18.3.1.66 <sheetViews><sheetView><pane> — re-emit a frozen pane so the freeze
// survives a round-trip. The reader reads only xSplit/ySplit/state; topLeftCell
// and activePane are written for Excel's benefit but ignored on re-read. A
// sheet that hides its gridlines says so on the view (§18.3.1.87), and so does
// one that reads from the right. document-kit: and so do the zoom, the
// page-break view, the headings, the zeros, the selected tab and the selection.
function sheetViewsXml(grid: ParsedWorksheet): string {
  const pane: SheetPane | undefined = grid.pane;
  const v = grid.sheetView ?? {};
  const attrs =
    (v.tabSelected ? ' tabSelected="1"' : '') +
    (grid.showGridLines === false ? ' showGridLines="0"' : '') +
    (v.showRowColHeaders === false ? ' showRowColHeaders="0"' : '') +
    (v.showZeros === false ? ' showZeros="0"' : '') +
    (grid.rightToLeft ? ' rightToLeft="1"' : '') +
    (v.view && v.view !== 'normal' ? ` view="${v.view}"` : '') +
    (v.topLeftCell ? ` topLeftCell="${escapeAttr(v.topLeftCell)}"` : '') +
    (v.zoomScale !== undefined ? ` zoomScale="${v.zoomScale}"` : '') +
    (v.zoomScale !== undefined && v.view === 'pageBreakPreview'
      ? ` zoomScaleSheetLayoutView="${v.zoomScale}"`
      : '');
  const frozen = pane && (pane.frozenRows > 0 || pane.frozenCols > 0);
  let paneXml = '';
  let activePane: string | undefined;
  if (frozen) {
    const { frozenRows, frozenCols } = pane;
    const topLeftCell = cellRef(frozenRows, frozenCols);
    activePane =
      frozenRows > 0 && frozenCols > 0 ? 'bottomRight' : frozenRows > 0 ? 'bottomLeft' : 'topRight';
    paneXml =
      '<pane' +
      (frozenCols > 0 ? ` xSplit="${frozenCols}"` : '') +
      (frozenRows > 0 ? ` ySplit="${frozenRows}"` : '') +
      ` topLeftCell="${topLeftCell}" activePane="${activePane}" state="frozen"/>`;
  }
  const selection =
    v.activeCell || v.selection
      ? `<selection${activePane ? ` pane="${activePane}"` : ''}${
          v.activeCell ? ` activeCell="${escapeAttr(v.activeCell)}"` : ''
        }${v.selection ? ` sqref="${escapeAttr(v.selection)}"` : ''}/>`
      : '';
  if (!attrs && !paneXml && !selection) return '';
  const inner = paneXml + selection;
  return `<sheetViews><sheetView${attrs} workbookViewId="0"${inner ? `>${inner}</sheetView>` : '/>'}</sheetViews>`;
}

// §18.3.1.85 <sheetProtection> — every flag the model states, as it states it.
const PROTECTION_FLAGS: ReadonlyArray<keyof SheetProtection> = [
  'sheet',
  'objects',
  'scenarios',
  'formatCells',
  'formatColumns',
  'formatRows',
  'insertColumns',
  'insertRows',
  'insertHyperlinks',
  'deleteColumns',
  'deleteRows',
  'selectLockedCells',
  'sort',
  'autoFilter',
  'pivotTables',
  'selectUnlockedCells',
];

function sheetProtectionXml(p: SheetProtection | undefined): string {
  if (!p) return '';
  const flags = PROTECTION_FLAGS.map((k) => {
    const v = p[k];
    return typeof v === 'boolean' ? ` ${k}="${v ? 1 : 0}"` : '';
  }).join('');
  return `<sheetProtection${passwordAttrs(p.password)}${flags}/>`;
}

function protectedRangesXml(ranges: ReadonlyArray<ProtectedRange> | undefined): string {
  if (!ranges || ranges.length === 0) return '';
  return `<protectedRanges>${ranges
    .map(
      (r) =>
        `<protectedRange${passwordAttrs(r.password)} sqref="${r.ranges.map(rangeRef).join(' ')}" name="${escapeAttr(r.name)}"${
          r.securityDescriptor ? ` securityDescriptor="${escapeAttr(r.securityDescriptor)}"` : ''
        }/>`,
    )
    .join('')}</protectedRanges>`;
}

// §18.3.1.47 <hyperlinks>: an external link by relationship, an in-workbook
// one by location.
function hyperlinksXml(grid: ParsedWorksheet, relIds: ReadonlyMap<number, string>): string {
  const links = (grid.hyperlinks ?? [])
    .map((h, i) => {
      const rid = relIds.get(i);
      if (!rid && h.location === undefined) return '';
      return (
        `<hyperlink ref="${escapeAttr(h.ref)}"` +
        (rid ? ` r:id="${rid}"` : '') +
        (h.location !== undefined ? ` location="${escapeAttr(h.location)}"` : '') +
        (h.display !== undefined ? ` display="${escapeAttr(h.display)}"` : '') +
        (h.tooltip !== undefined ? ` tooltip="${escapeAttr(h.tooltip)}"` : '') +
        '/>'
      );
    })
    .join('');
  return links ? `<hyperlinks>${links}</hyperlinks>` : '';
}

// §18.3.1.46 <headerFooter>.
function headerFooterXml(hf: HeaderFooter | undefined): string {
  if (!hf) return '';
  const attrs =
    (hf.differentOddEven ? ' differentOddEven="1"' : '') +
    (hf.differentFirst ? ' differentFirst="1"' : '') +
    (hf.scaleWithDoc === false ? ' scaleWithDoc="0"' : '') +
    (hf.alignWithMargins === false ? ' alignWithMargins="0"' : '');
  const el = (tag: string, v: string | undefined): string =>
    v !== undefined ? `<${tag}>${escapeText(v)}</${tag}>` : '';
  return (
    `<headerFooter${attrs}>` +
    el('oddHeader', hf.oddHeader) +
    el('oddFooter', hf.oddFooter) +
    el('evenHeader', hf.evenHeader) +
    el('evenFooter', hf.evenFooter) +
    el('firstHeader', hf.firstHeader) +
    el('firstFooter', hf.firstFooter) +
    '</headerFooter>'
  );
}

// §18.5.1.2 xl/tables/tableN.xml. Its columns keep their names — a structured
// reference (`tblIncome[Amount]`) finds a column by nothing else; the resolved
// header/band colours are NOT written — the reader re-derives them from the
// style name + theme (E-SHEET SD3b).
function tableXml(t: ExcelTable, id: number): string {
  const ref = rangeRef(t.ref);
  const name = t.name ?? `Table${id}`;
  const ncols = t.ref.endColumn - t.ref.startColumn + 1;
  const columns = Array.from(
    { length: ncols },
    (_, c) => {
      const open = `<tableColumn id="${c + 1}" name="${escapeAttr(t.columns?.[c] ?? `Column${c + 1}`)}"`;
      const formula = t.calculatedColumnFormulas?.[c];
      return formula !== undefined
        ? `${open}><calculatedColumnFormula>${escapeText(formula)}</calculatedColumnFormula></tableColumn>`
        : `${open}/>`;
    },
  ).join('');
  const styleInfo = t.styleName
    ? `<tableStyleInfo name="${escapeAttr(t.styleName)}" showFirstColumn="${
        t.showFirstColumn ? 1 : 0
      }" showLastColumn="${t.showLastColumn ? 1 : 0}" showRowStripes="${
        t.showRowStripes ? 1 : 0
      }" showColumnStripes="${t.showColumnStripes ? 1 : 0}"/>`
    : '';
  return (
    XML_DECL +
    `<table xmlns="${MAIN_NS}" id="${id}" name="${escapeAttr(name)}" displayName="${escapeAttr(
      name,
    )}" ref="${ref}"${t.headerRowCount !== 1 ? ` headerRowCount="${t.headerRowCount}"` : ''}${
      t.totalsRowCount ? ` totalsRowCount="${t.totalsRowCount}"` : ' totalsRowShown="0"'
    }>` +
    (t.autoFilter ? `<autoFilter ref="${ref}"/>` : '') +
    `<tableColumns count="${ncols}">${columns}</tableColumns>` +
    styleInfo +
    '</table>'
  );
}

// §18.3.1.18 <conditionalFormatting> — one per range group; rules write back per
// type (E-SHEET SD3b). The dxfs the cellIs rules reference are emitted in
// styles.xml; the reader re-derives the colorScale/dataBar/iconSet visuals.
function conditionalFormattingXml(cfs: ReadonlyArray<ConditionalFormat> | undefined): string {
  if (!cfs || cfs.length === 0) return '';
  return cfs
    .map((cf) => {
      const sqref = cf.ranges.map(rangeRef).join(' ');
      return `<conditionalFormatting sqref="${sqref}">${cf.rules.map(cfRuleXml).join('')}</conditionalFormatting>`;
    })
    .join('');
}

function cfRuleXml(rule: CfRule): string {
  const p = ` priority="${rule.priority}"`;
  switch (rule.type) {
    case 'cellIs':
      return (
        `<cfRule type="cellIs"${p} operator="${rule.operator}" dxfId="${rule.dxfId}">` +
        rule.formulas.map((f) => `<formula>${escapeText(f)}</formula>`).join('') +
        '</cfRule>'
      );
    case 'colorScale':
      return (
        `<cfRule type="colorScale"${p}><colorScale>` +
        rule.cfvos.map(cfvoXml).join('') +
        rule.colorsHex.map((c) => `<color rgb="FF${c}"/>`).join('') +
        '</colorScale></cfRule>'
      );
    case 'dataBar':
      return (
        `<cfRule type="dataBar"${p}><dataBar` +
        (rule.minLength !== undefined ? ` minLength="${rule.minLength}"` : '') +
        (rule.maxLength !== undefined ? ` maxLength="${rule.maxLength}"` : '') +
        '>' +
        rule.cfvos.map(cfvoXml).join('') +
        `<color rgb="FF${rule.colorHex}"/></dataBar></cfRule>`
      );
    case 'iconSet':
      return (
        `<cfRule type="iconSet"${p}><iconSet iconSet="${rule.iconSet}"` +
        (rule.reverse ? ' reverse="1"' : '') +
        '>' +
        rule.cfvos.map(cfvoXml).join('') +
        '</iconSet></cfRule>'
      );
    case 'top10':
      return (
        `<cfRule type="top10"${p} dxfId="${rule.dxfId}" rank="${rule.rank}"` +
        (rule.percent ? ' percent="1"' : '') +
        (rule.bottom ? ' bottom="1"' : '') +
        '/>'
      );
    case 'aboveAverage':
      return (
        `<cfRule type="aboveAverage"${p} dxfId="${rule.dxfId}"` +
        // aboveAverage defaults to true; only the false case needs the attribute.
        (rule.aboveAverage ? '' : ' aboveAverage="0"') +
        (rule.equalAverage ? ' equalAverage="1"' : '') +
        (rule.stdDev !== undefined ? ` stdDev="${rule.stdDev}"` : '') +
        '/>'
      );
    case 'duplicateValues':
    case 'uniqueValues':
      return `<cfRule type="${rule.type}"${p} dxfId="${rule.dxfId}"/>`;
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith':
      return (
        `<cfRule type="${rule.type}"${p} operator="${rule.type}" dxfId="${rule.dxfId}"` +
        ` text="${escapeAttr(rule.text)}">` +
        (rule.formula !== undefined ? `<formula>${escapeText(rule.formula)}</formula>` : '') +
        '</cfRule>'
      );
    case 'expression':
      return (
        `<cfRule type="expression"${p} dxfId="${rule.dxfId}">` +
        `<formula>${escapeText(rule.formula)}</formula></cfRule>`
      );
    case 'timePeriod':
      return (
        `<cfRule type="timePeriod"${p} timePeriod="${rule.timePeriod}" dxfId="${rule.dxfId}">` +
        (rule.formula !== undefined ? `<formula>${escapeText(rule.formula)}</formula>` : '') +
        '</cfRule>'
      );
  }
}

function cfvoXml(cfvo: Cfvo): string {
  return `<cfvo type="${cfvo.type}"${cfvo.val !== undefined ? ` val="${escapeAttr(cfvo.val)}"` : ''}/>`;
}

// §18.3.1.32 <dataValidations> — per-range input constraints written back so the
// SheetDoc stays a byte-stable fixpoint (E-SHEET SV1). Every field round-trips;
// `showDropDown` keeps ECMA's inverted sense (the attr is "1" to HIDE the in-cell
// dropdown). Sits between <conditionalFormatting> and <printOptions> per
// §18.3.1.99 child order.
function dataValidationsXml(dvs: ReadonlyArray<DataValidation> | undefined): string {
  if (!dvs || dvs.length === 0) return '';
  return `<dataValidations count="${dvs.length}">${dvs.map(dataValidationXml).join('')}</dataValidations>`;
}

function dataValidationAttrs(dv: DataValidation): string {
  return (
    (dv.type !== 'none' ? ` type="${dv.type}"` : '') +
    (dv.errorStyle !== undefined ? ` errorStyle="${escapeAttr(dv.errorStyle)}"` : '') +
    (dv.operator !== undefined ? ` operator="${escapeAttr(dv.operator)}"` : '') +
    (dv.allowBlank ? ' allowBlank="1"' : '') +
    (dv.showDropDown ? ' showDropDown="1"' : '') +
    (dv.showInputMessage ? ' showInputMessage="1"' : '') +
    (dv.showErrorMessage ? ' showErrorMessage="1"' : '') +
    (dv.errorTitle !== undefined ? ` errorTitle="${escapeAttr(dv.errorTitle)}"` : '') +
    (dv.error !== undefined ? ` error="${escapeAttr(dv.error)}"` : '') +
    (dv.promptTitle !== undefined ? ` promptTitle="${escapeAttr(dv.promptTitle)}"` : '') +
    (dv.prompt !== undefined ? ` prompt="${escapeAttr(dv.prompt)}"` : '')
  );
}

function dataValidationXml(dv: DataValidation): string {
  const sqref = dv.ranges.map(rangeRef).join(' ');
  const children =
    (dv.formula1 !== undefined ? `<formula1>${escapeText(dv.formula1)}</formula1>` : '') +
    (dv.formula2 !== undefined ? `<formula2>${escapeText(dv.formula2)}</formula2>` : '');
  return `<dataValidation${dataValidationAttrs(dv)} sqref="${sqref}">${children}</dataValidation>`;
}

// document-kit: a validation whose list or bound names another sheet goes in
// the 2010 extension, which is where Excel writes it (and where Excel 2007
// required it); one read from there stays there.
function wantsExtendedForm(dv: DataValidation): boolean {
  return dv.extended === true || namesAnotherSheet(dv.formula1) || namesAnotherSheet(dv.formula2);
}

function namesAnotherSheet(formula: string | undefined): boolean {
  if (formula === undefined) return false;
  // A sheet reference is `Name!A1` or `'My sheet'!A1`; a `!` inside a string
  // literal is just text.
  const withoutStrings = formula.replace(/"(?:[^"]|"")*"/g, '""');
  return withoutStrings.includes('!');
}

function x14DataValidationXml(dv: DataValidation): string {
  const f = (tag: string, v: string | undefined): string =>
    v !== undefined ? `<x14:${tag}><xm:f>${escapeText(v)}</xm:f></x14:${tag}>` : '';
  return (
    `<x14:dataValidation${dataValidationAttrs(dv)}>` +
    f('formula1', dv.formula1) +
    f('formula2', dv.formula2) +
    `<xm:sqref>${dv.ranges.map(rangeRef).join(' ')}</xm:sqref>` +
    '</x14:dataValidation>'
  );
}

// x14 sparklines back into the worksheet extLst (E-SHEET SD3b). Our model is flat
// (one kind/colour per sparkline), so each round-trips as its own group — the
// reader recovers the same flat list and the writer stays a byte-stable fixpoint.
const X14_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM_NS = 'http://schemas.microsoft.com/office/excel/2006/main';

// The worksheet's extLst: 2010-extension data validations, then sparklines, in
// the order Excel writes its extensions.
function extLstXml(
  validations: ReadonlyArray<DataValidation>,
  sparklines: ReadonlyArray<ParsedSparkline> | undefined,
): string {
  const dv =
    validations.length > 0
      ? `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14_NS}">` +
        `<x14:dataValidations count="${validations.length}" xmlns:xm="${XM_NS}">` +
        validations.map(x14DataValidationXml).join('') +
        '</x14:dataValidations></ext>'
      : '';
  const sp = sparklineExtXml(sparklines);
  return dv || sp ? `<extLst>${dv}${sp}</extLst>` : '';
}

function sparklineExtXml(sparklines: ReadonlyArray<ParsedSparkline> | undefined): string {
  if (!sparklines || sparklines.length === 0) return '';
  const groups = sparklines
    .map((sp) => {
      const type =
        sp.kind === 'column' ? ' type="column"' : sp.kind === 'winLoss' ? ' type="stacked"' : '';
      const color = sp.colorHex ? `<x14:colorSeries rgb="FF${sp.colorHex}"/>` : '';
      return (
        `<x14:sparklineGroup${type}>${color}<x14:sparklines>` +
        `<x14:sparkline><xm:f>${escapeText(sp.dataRange)}</xm:f>` +
        `<xm:sqref>${escapeText(sp.sqref)}</xm:sqref></x14:sparkline>` +
        '</x14:sparklines></x14:sparklineGroup>'
      );
    })
    .join('');
  return (
    `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14_NS}">` +
    `<x14:sparklineGroups xmlns:xm="${XM_NS}">${groups}</x14:sparklineGroups></ext>`
  );
}

// A range box → A1 reference (a single cell drops the redundant ":A1").
function rangeRef(r: {
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
}): string {
  const a = cellRef(r.startRow, r.startColumn);
  if (r.startRow === r.endRow && r.startColumn === r.endColumn) return a;
  return `${a}:${cellRef(r.endRow, r.endColumn)}`;
}

function printOptionsXml(po: XlsxPrintOptions | undefined): string {
  if (!po) return '';
  const flag = (name: string, v: boolean | undefined): string =>
    v !== undefined ? ` ${name}="${v ? '1' : '0'}"` : '';
  const attrs =
    flag('horizontalCentered', po.horizontalCentered) +
    flag('verticalCentered', po.verticalCentered) +
    flag('headings', po.headings) +
    flag('gridLines', po.gridLines);
  return attrs ? `<printOptions${attrs}/>` : '';
}

function pageMarginsXml(m: XlsxPageMargins | undefined): string {
  if (!m) return '';
  return (
    `<pageMargins left="${m.leftInches}" right="${m.rightInches}"` +
    ` top="${m.topInches}" bottom="${m.bottomInches}"` +
    (m.headerInches !== undefined ? ` header="${m.headerInches}"` : '') +
    (m.footerInches !== undefined ? ` footer="${m.footerInches}"` : '') +
    '/>'
  );
}

function pageSetupXml(s: XlsxPageSetup | undefined): string {
  if (!s) return '';
  const attr = (name: string, v: number | string | undefined): string =>
    v !== undefined ? ` ${name}="${v}"` : '';
  const attrs =
    attr('paperSize', s.paperSize) +
    attr('scale', s.scale) +
    attr('fitToWidth', s.fitToWidth) +
    attr('fitToHeight', s.fitToHeight) +
    attr('orientation', s.orientation) +
    attr('cellComments', s.cellComments);
  return attrs ? `<pageSetup${attrs}/>` : '';
}

function breaksXml(tag: string, breaks: ReadonlyArray<number> | undefined): string {
  if (!breaks || breaks.length === 0) return '';
  const brks = breaks.map((id) => `<brk id="${id}" man="1"/>`).join('');
  return `<${tag} count="${breaks.length}" manualBreakCount="${breaks.length}">${brks}</${tag}>`;
}

// §18.3.1.4 <c> — the value, and document-kit: §18.3.1.40 its formula. A shared
// formula's master carries the text and the range (`ref`), its dependents only
// the group (`si`); an array formula carries its range, and a spilling one
// points at the dynamic-array metadata (`cm`).
function cellXml(cell: WorksheetCell): string {
  const ref = cellRef(cell.row, cell.column);
  const sAttr = cell.styleIndex !== undefined ? ` s="${cell.styleIndex}"` : '';
  // `n` is the default type and is emitted without a t attribute (round-trips).
  const tAttr = cell.type === 'n' ? '' : ` t="${cell.type}"`;
  const cmAttr = cell.dynamicArray ? ' cm="1"' : '';
  if (cell.type === 'inlineStr') {
    const text = cell.inlineText ?? '';
    return `<c r="${ref}"${sAttr}${tAttr}><is><t xml:space="preserve">${escapeText(text)}</t></is></c>`;
  }
  const f = formulaXml(cell);
  const v = cell.rawValue === '' ? '' : `<v>${escapeText(cell.rawValue)}</v>`;
  if (!f && !v) return `<c r="${ref}"${sAttr}${tAttr}/>`;
  return `<c r="${ref}"${sAttr}${tAttr}${cmAttr}>${f}${v}</c>`;
}

function formulaXml(cell: WorksheetCell): string {
  const shared = cell.sharedFormula !== undefined;
  if (cell.formula === undefined && !shared && cell.formulaType === undefined) return '';
  const dt = cell.dataTable;
  const attrs =
    (cell.formulaType ? ` t="${cell.formulaType}"` : shared ? ' t="shared"' : '') +
    (cell.formulaRef !== undefined && (cell.formulaType !== undefined || (shared && cell.formula !== undefined))
      ? ` ref="${escapeAttr(cell.formulaRef)}"`
      : '') +
    (dt?.dt2D ? ' dt2D="1"' : '') +
    (dt?.dtr ? ' dtr="1"' : '') +
    (dt?.del1 ? ' del1="1"' : '') +
    (dt?.del2 ? ' del2="1"' : '') +
    (dt?.r1 !== undefined ? ` r1="${escapeAttr(dt.r1)}"` : '') +
    (dt?.r2 !== undefined ? ` r2="${escapeAttr(dt.r2)}"` : '') +
    (shared && cell.formulaType === undefined ? ` si="${cell.sharedFormula}"` : '');
  return cell.formula !== undefined && cell.formula !== ''
    ? `<f${attrs}>${escapeText(cell.formula)}</f>`
    : `<f${attrs}/>`;
}

// ── sharedStrings.xml ──────────────────────────────────────────────────────

// document-kit: a string with per-run formatting is written as its runs.
// ── notes (§18.7 + the legacy VML drawing) ──────────────────────────────────

// document-kit: xl/commentsN.xml. The text is written run by run as the note
// keeps it (Excel's bold "Author:" line included); a note with no runs gets that
// line from its author, as Excel writes one.
function commentsXml(comments: ReadonlyArray<SheetComment>): string {
  const authors: Array<string> = [];
  const authorId = (a: string): number => {
    let i = authors.indexOf(a);
    if (i < 0) i = authors.push(a) - 1;
    return i;
  };
  const list = comments
    .map((c) => {
      const id = authorId(c.author ?? '');
      const runs: ReadonlyArray<SheetRichRun> =
        c.runs && c.runs.length > 0
          ? c.runs
          : c.author
            ? [
                { text: `${c.author}:`, bold: true, sizePt: 9, fontName: 'Tahoma' },
                { text: `\n${c.text}`, sizePt: 9, fontName: 'Tahoma' },
              ]
            : [{ text: c.text, sizePt: 9, fontName: 'Tahoma' }];
      return `<comment ref="${escapeAttr(c.ref.replace(/\$/g, ''))}" authorId="${id}"><text>${runs
        .map(richRunXml)
        .join('')}</text></comment>`;
    })
    .join('');
  return (
    XML_DECL +
    `<comments xmlns="${MAIN_NS}"><authors>${authors
      .map((a) => `<author>${escapeText(a)}</author>`)
      .join('')}</authors><commentList>${list}</commentList></comments>`
  );
}

// document-kit: xl/drawings/vmlDrawingN.vml — one Note shape per comment, at its
// anchor (Excel's default box beside the cell when it has none), hidden unless
// the note is shown. Shape ids follow Excel's: 1024 per drawing.
function notesVml(comments: ReadonlyArray<SheetComment>, part: number): string {
  const shapes = comments
    .map((c, i) => {
      let cell: { row: number; column: number };
      try {
        cell = cellOf(c.ref);
      } catch {
        return '';
      }
      const a =
        c.anchor ??
        ([
          cell.column + 1,
          15,
          Math.max(cell.row - 1, 0),
          cell.row === 0 ? 2 : 10,
          cell.column + 3,
          15,
          Math.max(cell.row - 1, 0) + 4,
          cell.row === 0 ? 16 : 4,
        ] as const);
      const visible = c.shown !== undefined;
      const w = c.shown?.widthPt ?? 108;
      const h = c.shown?.heightPt ?? 59.25;
      return (
        `<v:shape id="_x0000_s${part * 1024 + i + 1}" type="#_x0000_t202" style="position:absolute;margin-left:0;margin-top:0;width:${w}pt;height:${h}pt;z-index:${
          i + 1
        };visibility:${visible ? 'visible' : 'hidden'}" fillcolor="#${c.shown?.fillHex ?? 'ffffe1'}" o:insetmode="auto">` +
        `<v:fill color2="#${c.shown?.fillHex ?? 'ffffe1'}"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>` +
        `<v:textbox style="mso-direction-alt:auto"><div style="text-align:${c.shown?.textAlign ?? 'left'}"></div></v:textbox>` +
        `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${a.join(', ')}</x:Anchor><x:AutoFill>False</x:AutoFill>` +
        `<x:Row>${cell.row}</x:Row><x:Column>${cell.column}</x:Column>${visible ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`
      );
    })
    .join('');
  return (
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${part}"/></o:shapelayout>` +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
    shapes +
    '</xml>'
  );
}

// "B12" → 0-based row and column.
function cellOf(ref: string): { row: number; column: number } {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(ref.trim());
  if (!m) throw new Error(`not a cell: ${ref}`);
  let column = 0;
  for (const ch of m[1]!.toUpperCase()) column = column * 26 + (ch.charCodeAt(0) - 64);
  return { row: Number(m[2]) - 1, column: column - 1 };
}

function sharedStringsXml(
  strings: ReadonlyArray<string>,
  runs?: ReadonlyArray<ReadonlyArray<SheetRichRun> | undefined>,
): string {
  const items = strings
    .map((s, i) => {
      const r = runs?.[i];
      if (r && r.length > 0) return `<si>${r.map(richRunXml).join('')}</si>`;
      return `<si><t xml:space="preserve">${escapeText(s)}</t></si>`;
    })
    .join('');
  return (
    XML_DECL +
    `<sst xmlns="${MAIN_NS}" count="${strings.length}" uniqueCount="${strings.length}">` +
    items +
    '</sst>'
  );
}

// §18.4.4 <r><rPr> — CT_RPrElt's children in schema order.
function richRunXml(r: SheetRichRun): string {
  const rPr =
    (r.fontName ? `<rFont val="${escapeAttr(r.fontName)}"/>` : '') +
    (r.bold ? '<b/>' : '') +
    (r.italic ? '<i/>' : '') +
    (r.strike ? '<strike/>' : '') +
    (r.colorHex ? `<color rgb="FF${r.colorHex}"/>` : '') +
    (r.sizePt !== undefined ? `<sz val="${r.sizePt}"/>` : '') +
    (r.underline ? '<u/>' : '') +
    (r.vertAlign ? `<vertAlign val="${r.vertAlign}"/>` : '');
  return `<r>${rPr ? `<rPr>${rPr}</rPr>` : ''}<t xml:space="preserve">${escapeText(r.text)}</t></r>`;
}

// ── styles.xml ─────────────────────────────────────────────────────────────

function stylesXml(styles: XlsxStyles): string {
  const numFmts =
    styles.numFmts.size > 0
      ? `<numFmts count="${styles.numFmts.size}">${[...styles.numFmts]
          .map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`)
          .join('')}</numFmts>`
      : '';
  const fonts = `<fonts count="${styles.fonts.length}">${styles.fonts.map(fontXml).join('')}</fonts>`;
  const fills = `<fills count="${styles.fills.length}">${styles.fills.map(fillXml).join('')}</fills>`;
  const borders = `<borders count="${styles.borders.length}">${styles.borders
    .map(borderXml)
    .join('')}</borders>`;
  const styleXfs = styles.cellStyleXfs ?? [{ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 }];
  const cellStyleXfs = `<cellStyleXfs count="${styleXfs.length}">${styleXfs
    .map((xf) => cellXfXml(xf, false))
    .join('')}</cellStyleXfs>`;
  const cellXfs = `<cellXfs count="${styles.cellXfs.length}">${styles.cellXfs
    .map((xf) => cellXfXml(xf, true))
    .join('')}</cellXfs>`;
  const named = styles.cellStyles ?? [{ name: 'Normal', xfId: 0, builtinId: 0 }];
  const cellStyles = `<cellStyles count="${named.length}">${named
    .map(
      (n) =>
        `<cellStyle name="${escapeAttr(n.name)}" xfId="${n.xfId}"${
          n.builtinId !== undefined ? ` builtinId="${n.builtinId}"` : ''
        }${n.customBuiltin ? ' customBuiltin="1"' : ''}${n.hidden ? ' hidden="1"' : ''}/>`,
    )
    .join('')}</cellStyles>`;
  const dxfs =
    styles.dxfs && styles.dxfs.length > 0
      ? `<dxfs count="${styles.dxfs.length}">${styles.dxfs.map(dxfXml).join('')}</dxfs>`
      : '';
  const tableStyles =
    styles.tableStyles && styles.tableStyles.size > 0
      ? `<tableStyles count="${styles.tableStyles.size}">${[...styles.tableStyles]
          .map(
            ([name, ts]) =>
              `<tableStyle name="${escapeAttr(name)}" pivot="0" count="${ts.elements.length}">${ts.elements
                .map(
                  (e) =>
                    `<tableStyleElement type="${e.type}"${e.size !== undefined ? ` size="${e.size}"` : ''} dxfId="${e.dxfId}"/>`,
                )
                .join('')}</tableStyle>`,
          )
          .join('')}</tableStyles>`
      : '';
  return (
    XML_DECL +
    `<styleSheet xmlns="${MAIN_NS}">` +
    numFmts +
    fonts +
    fills +
    borders +
    cellStyleXfs +
    cellXfs +
    cellStyles +
    dxfs +
    tableStyles +
    '</styleSheet>'
  );
}

// §18.8.14 <dxf>: font, numFmt, fill, border in schema order.
function dxfXml(d: Dxf): string {
  return (
    '<dxf>' +
    (d.font ? `<font>${fontInner(d.font)}</font>` : '') +
    (d.numberFormat !== undefined
      ? `<numFmt numFmtId="${dxfNumFmtId(d.numberFormat)}" formatCode="${escapeAttr(d.numberFormat)}"/>`
      : '') +
    (d.fill ? `<fill>${patternFill(d.fill)}</fill>` : '') +
    (d.border ? borderXml(d.border) : '') +
    '</dxf>'
  );
}

// A differential format's number format needs an id of its own; one derived
// from the code keeps the output stable.
function dxfNumFmtId(code: string): number {
  let h = 0;
  for (let i = 0; i < code.length; i++) h = (h * 31 + code.charCodeAt(i)) >>> 0;
  return 164 + (h % 30000);
}

function fontXml(f: XlsxFont): string {
  return `<font>${fontInner(f)}</font>`;
}

function fontInner(f: XlsxFont): string {
  return (
    (f.bold ? '<b/>' : '') +
    (f.italic ? '<i/>' : '') +
    (f.strike ? '<strike/>' : '') +
    (f.underline ? (f.underlineStyle ? `<u val="${f.underlineStyle}"/>` : '<u/>') : '') +
    (f.vertAlign ? `<vertAlign val="${f.vertAlign}"/>` : '') +
    (f.sizePt !== undefined ? `<sz val="${f.sizePt}"/>` : '') +
    (f.colorHex ? `<color rgb="FF${f.colorHex}"/>` : '') +
    (f.name ? `<name val="${escapeAttr(f.name)}"/>` : '') +
    (f.family !== undefined ? `<family val="${f.family}"/>` : '') +
    (f.scheme ? `<scheme val="${f.scheme}"/>` : '')
  );
}

function fillXml(f: XlsxFill): string {
  return `<fill>${patternFill(f)}</fill>`;
}

function patternFill(f: XlsxFill): string {
  const inner =
    (f.fgColorHex ? `<fgColor rgb="FF${f.fgColorHex}"/>` : '') +
    (f.bgColorHex ? `<bgColor rgb="FF${f.bgColorHex}"/>` : '');
  return `<patternFill${f.patternType ? ` patternType="${f.patternType}"` : ''}>${inner}</patternFill>`;
}

function borderXml(b: XlsxBorder): string {
  const diag = b.diagonal
    ? `${b.diagonalUp ? ' diagonalUp="1"' : ''}${b.diagonalDown ? ' diagonalDown="1"' : ''}`
    : '';
  return `<border${diag}>${edgeXml('left', b.left)}${edgeXml('right', b.right)}${edgeXml(
    'top',
    b.top,
  )}${edgeXml('bottom', b.bottom)}${edgeXml('diagonal', b.diagonal)}${
    b.vertical ? edgeXml('vertical', b.vertical) : ''
  }${b.horizontal ? edgeXml('horizontal', b.horizontal) : ''}</border>`;
}

function edgeXml(name: string, edge: XlsxBorderEdge | undefined): string {
  if (!edge || !edge.style) return `<${name}/>`;
  const color = edge.colorHex ? `<color rgb="FF${edge.colorHex}"/>` : '';
  return `<${name} style="${edge.style}">${color}</${name}>`;
}

function cellXfXml(xf: XlsxCellXf, inCellXfs: boolean): string {
  const apply =
    applyAttr('applyNumberFormat', xf.applyNumberFormat) +
    applyAttr('applyFont', xf.applyFont) +
    applyAttr('applyFill', xf.applyFill) +
    applyAttr('applyBorder', xf.applyBorder) +
    applyAttr('applyAlignment', xf.applyAlignment) +
    applyAttr('applyProtection', xf.applyProtection);
  const a = xf.alignment;
  const alignment = a
    ? `<alignment${a.horizontal ? ` horizontal="${a.horizontal}"` : ''}${
        a.vertical ? ` vertical="${a.vertical}"` : ''
      }${a.wrapText ? ' wrapText="1"' : ''}${a.textRotation !== undefined ? ` textRotation="${a.textRotation}"` : ''}${
        a.indent !== undefined ? ` indent="${a.indent}"` : ''
      }${a.shrinkToFit ? ' shrinkToFit="1"' : ''}${
        a.readingOrder ? ` readingOrder="${a.readingOrder === 'rtl' ? 2 : 1}"` : ''
      }/>`
    : '';
  const p = xf.protection;
  const protection = p
    ? `<protection${p.locked !== undefined ? ` locked="${p.locked ? 1 : 0}"` : ''}${
        p.hidden !== undefined ? ` hidden="${p.hidden ? 1 : 0}"` : ''
      }/>`
    : '';
  const xfId = inCellXfs && xf.xfId !== undefined ? ` xfId="${xf.xfId}"` : '';
  const quote = xf.quotePrefix ? ' quotePrefix="1"' : '';
  const inner = alignment + protection;
  return (
    `<xf numFmtId="${xf.numFmtId}" fontId="${xf.fontId}" fillId="${xf.fillId}" borderId="${xf.borderId}"${xfId}${quote}${apply}` +
    (inner ? `>${inner}</xf>` : '/>')
  );
}

function applyAttr(name: string, value: boolean | undefined): string {
  return value !== undefined ? ` ${name}="${value ? '1' : '0'}"` : '';
}

// ── helpers ────────────────────────────────────────────────────────────────

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

// 0-based (row, col) → an A1 reference (column letters + 1-based row).
function cellRef(row: number, col: number): string {
  let n = col + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return `${letters}${row + 1}`;
}

function escapeText(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function escapeAttr(s: string): string {
  return escapeText(s).replace(/"/g, '&quot;');
}
