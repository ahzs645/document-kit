/**
 * document-kit/xlsx: build Excel workbooks from data. A workbook is described as plain, immutable data — sheets of
 * values and formulas, styles as plain objects, validations, conditional formats, protection, pictures, text boxes,
 * charts that read their cells, print set-up — and written to an `.xlsx` in the browser, with a report of anything
 * that could not be written. `readXlsx` / `writeXlsx` give the spreadsheet tree underneath, for a caller that reads a
 * workbook, changes it and writes it again.
 */
export {
  excelDate,
  excelSerial,
  sheet,
  style,
  toSheetDoc,
  workbook,
  writeWorkbook,
  type Cell,
  type CellLink,
  type CellSpec,
  type CellValue,
  type ColumnSpec,
  type ConditionalFormatSpec,
  type ConditionalRule,
  type HeaderFooterText,
  type ImageSpec,
  type NoteSpec,
  type Password,
  type Placement,
  type PrintSpec,
  type ProtectionSpec,
  type RowSpec,
  type SheetSpec,
  type TableSpec,
  type TextBoxParagraph,
  type TextBoxSpec,
  type TextRun,
  type ValidationSpec,
  type ViewSpec,
  type WorkbookProperties,
  type WorkbookSpec,
} from './build'
export {
  mergeStyles,
  type AlignmentStyle,
  type BorderEdge,
  type BorderLine,
  type BorderStyle,
  type CellStyle,
  type Color,
  type FillStyle,
  type FontStyle,
  type ProtectionStyle,
} from './style'
export { themeBodyFont, themeRoles, themeXml, type StyleRoles, type ThemeColors, type WorkbookTheme } from './theme'
export type { ChartAxisSpec, ChartSeriesSpec, ChartSpec, LineDash, MarkerSpec } from './chart'
export type { PivotSpec } from './pivot'
export { legacyPasswordHash, sha512Password } from './password'
export { cellAddress, columnLetters, parseCell, parseRange } from './address'

// The spreadsheet tree, for reading a workbook and writing it again.
export { readXlsxToSheetDoc as readXlsx } from '../ream/excel/xlsx-reader'
export { writeXlsx, type XlsxWriteOptions } from '../ream/excel/xlsx-writer'
export type { Loss, LossReport } from '../ream/core/ir/loss'
export type { WriteResult } from '../ream/core/ir/adapters'
export type {
  Sheet,
  SheetAnchorPoint,
  SheetChartRef,
  SheetDoc,
  SheetDrawingAnchor,
  SheetImageRef,
  SheetTextBox,
  SheetTextParagraph,
  WorkbookAppProperties,
  WorkbookCalcProperties,
  WorkbookProtection,
} from '../ream/core/ir/sheet'
export type {
  CfOperator,
  Cfvo,
  DataValidation,
  ParsedWorksheet,
  ProtectionPassword,
  SheetProtection,
  WorksheetCell,
  XlsxStyles,
} from '../ream/core/spreadsheet-model'
