// Does another reader open what the builder writes? SheetJS (`xlsx`) is not a dependency of the kit; the check runs
// when it can be imported — from the package, or from the path in DOCUMENT_KIT_SHEETJS — and is skipped otherwise.
import { describe, expect, it } from 'vitest'

import { writeWorkbook } from '../../src/xlsx/index'
import { fullWorkbook } from './fixture'

interface SheetJs {
  read(data: Uint8Array, opts: Record<string, unknown>): {
    SheetNames: Array<string>
    Sheets: Record<string, Record<string, { v?: unknown; f?: string; F?: string; t?: string; w?: string } | undefined>>
  }
}

async function loadSheetJs(): Promise<SheetJs | undefined> {
  const candidates = [process.env['DOCUMENT_KIT_SHEETJS'], 'xlsx'].filter((c): c is string => !!c)
  for (const name of candidates) {
    try {
      const mod = (await import(/* @vite-ignore */ name)) as SheetJs & { default?: SheetJs }
      return mod.default ?? mod
    } catch {
      // not installed here
    }
  }
  return undefined
}

const sheetjs = await loadSheetJs()

describe.skipIf(!sheetjs)('SheetJS opens the builder output', () => {
  it('reads the values, formulas and sheets', () => {
    const wb = sheetjs!.read(writeWorkbook(fullWorkbook()).bytes, { type: 'array', cellFormula: true, cellDates: false })
    expect(wb.SheetNames).toEqual(['QC', 'Codes'])
    const qc = wb.Sheets['QC']!
    expect(qc['B7']).toMatchObject({ f: 'SUM(B2:B6)', v: 60 })
    expect(qc['F3']).toMatchObject({ f: 'B2:B6*2', F: 'F3:F7' })
    expect(qc['A9']).toMatchObject({ v: 'Rich text' })
    expect(qc['A2']).toMatchObject({ v: 46023 })
    expect(wb.Sheets['Codes']!['A3']).toMatchObject({ v: 'C3' })
  })
})
