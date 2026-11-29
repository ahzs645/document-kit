/**
 * The workbook's theme part, and the kit's document theme as spreadsheet roles. A workbook needs a theme for the
 * colours and fonts Excel offers in its pickers and for anything that names a theme colour; the default here is a
 * plain Office-style theme whose colours and fonts an application can replace.
 */
import type { Border, ThemeInput, ThemeText } from '../model/types'
import { resolveTheme } from '../model/theme'
import type { BorderEdge, CellStyle, Color, FontStyle } from './style'
import { normalizeColor } from './style'

/** The twelve colours of a theme. */
export interface ThemeColors {
  readonly dark1?: Color
  readonly light1?: Color
  readonly dark2?: Color
  readonly light2?: Color
  readonly accent1?: Color
  readonly accent2?: Color
  readonly accent3?: Color
  readonly accent4?: Color
  readonly accent5?: Color
  readonly accent6?: Color
  readonly hyperlink?: Color
  readonly followedHyperlink?: Color
}

/** A workbook theme: its name, colours, and the heading (major) and body (minor) fonts. */
export interface WorkbookTheme {
  readonly name?: string
  readonly colors?: ThemeColors
  readonly majorFont?: string
  readonly minorFont?: string
}

const DEFAULT_COLORS: Required<ThemeColors> = {
  dark1: '000000',
  light1: 'FFFFFF',
  dark2: '44546A',
  light2: 'E7E6E6',
  accent1: '4472C4',
  accent2: 'ED7D31',
  accent3: 'A5A5A5',
  accent4: 'FFC000',
  accent5: '5B9BD5',
  accent6: '70AD47',
  hyperlink: '0563C1',
  followedHyperlink: '954F72',
}

const esc = (s: string): string =>
  s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/**
 * `xl/theme/theme1.xml` for a theme: the colour scheme, the font scheme, and the plain format scheme (fills, lines,
 * effects) every theme must carry. Unset colours and fonts are those of Office's own default theme (Calibri).
 */
export function themeXml(theme: WorkbookTheme = {}): string {
  const c = { ...DEFAULT_COLORS }
  for (const [k, v] of Object.entries(theme.colors ?? {})) {
    if (v !== undefined) (c as Record<string, string>)[k] = normalizeColor(v)
  }
  const major = esc(theme.majorFont ?? 'Calibri Light')
  const minor = esc(theme.minorFont ?? 'Calibri')
  const name = esc(theme.name ?? 'Office Theme')
  const srgb = (tag: string, hex: string): string => `<a:${tag}><a:srgbClr val="${hex}"/></a:${tag}>`
  const solid = (inner: string): string => `<a:solidFill>${inner}</a:solidFill>`
  const phClr = (mods = ''): string => `<a:schemeClr val="phClr">${mods}</a:schemeClr>`
  const line = (w: number): string =>
    `<a:ln w="${w}" cap="flat" cmpd="sng" algn="ctr">${solid(phClr())}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${name}">` +
    '<a:themeElements>' +
    `<a:clrScheme name="${name}">` +
    `<a:dk1><a:sysClr val="windowText" lastClr="${c.dark1}"/></a:dk1>` +
    `<a:lt1><a:sysClr val="window" lastClr="${c.light1}"/></a:lt1>` +
    srgb('dk2', c.dark2) +
    srgb('lt2', c.light2) +
    srgb('accent1', c.accent1) +
    srgb('accent2', c.accent2) +
    srgb('accent3', c.accent3) +
    srgb('accent4', c.accent4) +
    srgb('accent5', c.accent5) +
    srgb('accent6', c.accent6) +
    srgb('hlink', c.hyperlink) +
    srgb('folHlink', c.followedHyperlink) +
    '</a:clrScheme>' +
    `<a:fontScheme name="${name}">` +
    `<a:majorFont><a:latin typeface="${major}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
    `<a:minorFont><a:latin typeface="${minor}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>` +
    '</a:fontScheme>' +
    `<a:fmtScheme name="${name}">` +
    '<a:fillStyleLst>' +
    solid(phClr()) +
    solid(phClr('<a:tint val="50000"/>')) +
    solid(phClr('<a:shade val="80000"/>')) +
    '</a:fillStyleLst>' +
    `<a:lnStyleLst>${line(6350)}${line(12700)}${line(19050)}</a:lnStyleLst>` +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>' +
    '<a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
    '<a:bgFillStyleLst>' +
    solid(phClr()) +
    solid(phClr('<a:tint val="95000"/>')) +
    solid(phClr('<a:shade val="90000"/>')) +
    '</a:bgFillStyleLst>' +
    '</a:fmtScheme>' +
    '</a:themeElements>' +
    '<a:objectDefaults/><a:extraClrSchemeLst/>' +
    '</a:theme>'
  )
}

/** The styles a report sheet is made of, by role. */
export interface StyleRoles {
  /** Column headings. */
  readonly header: CellStyle
  /** A group's heading row. */
  readonly group: CellStyle
  /** A row's label (the left-hand column). */
  readonly label: CellStyle
  /** A value. */
  readonly value: CellStyle
  /** A note under a table. */
  readonly note: CellStyle
}

/** The body font a theme gives a sheet: its family, at the table's size, in its colour. */
export function themeBodyFont(input?: ThemeInput): FontStyle {
  const theme = resolveTheme(input)
  return { name: theme.body.font, size: theme.table.size, color: theme.body.color }
}

/**
 * The kit's document theme (the one `document-kit/docx` and `/html` set tables in) as spreadsheet roles, so a
 * workbook a report goes with looks like the report: the header fill and text, the group and label fills, the body
 * font and the table's inner and outer rules. The roles are named cell styles, so a user who edits the workbook
 * finds them in Excel's Cell Styles gallery. Refine one with {@link mergeStyles}.
 */
export function themeRoles(input?: ThemeInput): StyleRoles {
  const theme = resolveTheme(input)
  const t = theme.table
  const body = themeBodyFont(input)
  const inner = edge(t.innerBorder)
  const outer = edge(t.outerBorder)
  const grid = inner ? { all: inner } : undefined
  const freeze = <T extends object>(o: T): T => Object.freeze(o)
  return freeze({
    header: freeze({
      name: 'Header',
      font: fontFrom(t.headerText, body),
      fill: t.headerFill,
      ...(outer || inner ? { border: { all: (outer ?? inner)! } } : {}),
      alignment: { horizontal: alignOf(t.headerAlign), vertical: 'center' as const, wrap: true },
    }),
    group: freeze({
      name: 'Group',
      font: fontFrom(t.groupText, body),
      fill: t.groupFill,
      ...(grid ? { border: grid } : {}),
    }),
    label: freeze({
      name: 'Label',
      font: body,
      fill: t.labelFill,
      ...(grid ? { border: grid } : {}),
    }),
    value: freeze({
      name: 'Value',
      font: body,
      ...(grid ? { border: grid } : {}),
    }),
    note: freeze({
      name: 'Note',
      font: fontFrom(t.noteText, body),
      alignment: { wrap: true, vertical: 'top' as const },
    }),
  })
}

function fontFrom(text: ThemeText, body: FontStyle): FontStyle {
  return {
    ...body,
    ...(text.font !== undefined ? { name: text.font } : {}),
    ...(text.size !== undefined ? { size: text.size } : {}),
    ...(text.color !== undefined ? { color: text.color } : {}),
    ...(text.bold !== undefined ? { bold: text.bold } : {}),
    ...(text.italic !== undefined ? { italic: text.italic } : {}),
  }
}

function alignOf(align: string): 'left' | 'center' | 'right' | 'justify' {
  return align === 'center' || align === 'right' || align === 'justify' ? align : 'left'
}

// A document border (points, a dash style) as the nearest Excel line.
function edge(b: Border | undefined): BorderEdge | undefined {
  if (!b || b.style === 'none') return undefined
  const w = b.width ?? 0.5
  const style =
    b.style === 'double'
      ? 'double'
      : b.style === 'dashed'
        ? w > 1
          ? 'mediumDashed'
          : 'dashed'
        : b.style === 'dotted'
          ? 'dotted'
          : w <= 1
            ? 'thin'
            : w <= 2
              ? 'medium'
              : 'thick'
  return b.color !== undefined ? { style, color: b.color } : style
}
