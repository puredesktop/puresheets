import { describe, expect, it } from 'vitest'
import { createBlankSheet, lockRange, upsertCell } from './workbookModel'
import {
  applyMobileRowEdit,
  contiguousCellRuns,
  dirtyMobileValues,
  EMPTY_SHEET_FIELD_COUNT,
  filterMobileRows,
  mobileRowCell,
  mobileRowDraft,
  previewMobileRow,
  readMobileTable,
} from './mobileRows'
import type { WorkbookSheet } from '../types'

function sheetFrom(cells: Record<string, string>): WorkbookSheet {
  let sheet = createBlankSheet('s1', 'Sheet1')
  for (const [key, value] of Object.entries(cells)) sheet = upsertCell(sheet, key, value)
  return sheet
}

const budget = (): WorkbookSheet =>
  sheetFrom({
    A1: 'Item', B1: 'Qty', C1: 'Price', D1: 'Total',
    A2: 'Pens', B2: '3', C2: '2', D2: '=B2*C2',
    A3: 'Paper', B3: '10', C3: 'n/a',
    // row 4 blank
    A5: 'Ink', D5: '=B5*C5',
  })

describe('readMobileTable', () => {
  it('reads row 0 as header and non-blank rows under it as records', () => {
    const table = readMobileTable(budget())
    expect(table.hasHeader).toBe(true)
    expect(table.fields.map(f => f.label)).toEqual(['Item', 'Qty', 'Price', 'Total'])
    expect(table.rows.map(r => r.row)).toEqual([1, 2, 4])
    expect(table.appendRow).toBe(5)
  })

  it('keeps a formula source and its computed display apart', () => {
    const table = readMobileTable(budget())
    const total = mobileRowCell(table.rows[0], 3)
    expect(total).toMatchObject({ raw: '=B2*C2', display: '6', kind: 'formula' })
  })

  it('keeps non-numeric text as text and blanks as blank', () => {
    const [, paper] = readMobileTable(budget()).rows
    expect(mobileRowCell(paper, 2)).toMatchObject({ raw: 'n/a', display: 'n/a', kind: 'text' })
    expect(mobileRowCell(paper, 3)).toMatchObject({ raw: '', display: '', kind: 'blank' })
  })

  it('stores only populated cells per row and synthesizes blanks when a row opens', () => {
    const table = readMobileTable(budget())
    const ink = table.rows[2]
    expect(ink.cells.map(c => c.column)).toEqual([0, 3])
    expect(mobileRowDraft(ink, table.fields)).toEqual({ 0: 'Ink', 1: '', 2: '', 3: '=B5*C5' })
  })

  it('reads sparse far-apart cells (A1 + XFD50000) in one pass without scanning the rectangle', () => {
    const sheet = sheetFrom({ A1: 'Name', XFD50000: 'far' })
    const started = performance.now()
    const table = readMobileTable(sheet)
    const elapsed = performance.now() - started
    expect(elapsed).toBeLessThan(50)
    expect(table.rows.map(r => r.row)).toEqual([49999])
    expect(table.rows[0].cells).toEqual([
      { column: 16383, raw: 'far', display: 'far', kind: 'text' },
    ])
    expect(table.fields.map(f => f.letter)).toEqual(['A', 'XFD'])
    expect(table.appendRow).toBe(50000)
  })

  it('prefers the live grid display for formula cells and falls back to the model', () => {
    const reads: string[] = []
    const table = readMobileTable(budget(), undefined, {
      displayValueReader: (row, column) => {
        reads.push(`${row}:${column}`)
        return row === 1 ? 'grid-6' : undefined
      },
    })
    expect(mobileRowCell(table.rows[0], 3).display).toBe('grid-6')
    expect(mobileRowCell(table.rows[2], 3).display).toBe('0')
    // Plain values are never sent to the live reader.
    expect(reads).toEqual(['1:3', '4:3'])
  })

  it('labels blank header cells by column letter', () => {
    const table = readMobileTable(sheetFrom({ A1: 'Name', C1: '', A2: 'x', C2: 'y' }))
    expect(table.fields.map(f => f.label)).toEqual(['Name', 'Column B', 'Column C'])
  })

  it('handles an empty sheet: no header, no rows, a few starter fields, append to row 0', () => {
    const table = readMobileTable(createBlankSheet('e', 'Empty'))
    expect(table).toMatchObject({ hasHeader: false, rows: [], appendRow: 0 })
    expect(table.fields).toHaveLength(EMPTY_SHEET_FIELD_COUNT)
    expect(table.fields[0]).toEqual({ column: 0, letter: 'A', label: 'Column A' })
  })

  it('handles a header with no rows', () => {
    const table = readMobileTable(sheetFrom({ A1: 'Only' }))
    expect(table).toMatchObject({ hasHeader: true, rows: [], appendRow: 1 })
  })

  it('treats data with a blank first row as headerless records', () => {
    const table = readMobileTable(sheetFrom({ A3: 'x' }))
    expect(table.hasHeader).toBe(false)
    expect(table.rows.map(r => r.row)).toEqual([2])
  })
})

describe('filterMobileRows', () => {
  const rows = readMobileTable(budget()).rows
  it('matches display, stored formula text and row number, case-insensitively', () => {
    expect(filterMobileRows(rows, 'PAPER').map(r => r.row)).toEqual([2])
    expect(filterMobileRows(rows, 'b5*').map(r => r.row)).toEqual([4])
    expect(filterMobileRows(rows, '6').map(r => r.row)).toEqual([1])
    expect(filterMobileRows(rows, '5').map(r => r.row)).toEqual([4])
    expect(filterMobileRows(rows, '  ')).toBe(rows)
    expect(filterMobileRows(rows, 'zzz')).toEqual([])
  })
})

describe('previewMobileRow', () => {
  it('uses the first value as the title and labels the next ones', () => {
    const table = readMobileTable(budget())
    const preview = previewMobileRow(table.rows[0], table.fields)
    expect(preview.title).toBe('Pens')
    expect(preview.details).toEqual([
      { label: 'Qty', value: '3', formula: false },
      { label: 'Price', value: '2', formula: false },
      { label: 'Total', value: '6', formula: true },
    ])
  })
})

describe('applyMobileRowEdit', () => {
  it('writes only changed fields and reports the row range', () => {
    const sheet = budget()
    const edit = applyMobileRowEdit(sheet, 1, { 0: 'Pens', 1: '5', 2: '2', 3: '=B2*C2' })
    expect(edit.changed).toEqual(['B2'])
    expect(edit.range).toBe('A2:D2')
    expect(edit.sheet.cells.B2).toMatchObject({ value: '5', kind: 'number' })
    expect(mobileRowCell(readMobileTable(edit.sheet).rows[0], 3).display).toBe('10')
  })

  it('a dirty-only save leaves a concurrent edit to another column intact', () => {
    const opened = mobileRowDraft(readMobileTable(budget()).rows[0], readMobileTable(budget()).fields)
    const draft = { ...opened, 1: '7' }
    // Meanwhile an agent rewrote A2 on the live sheet.
    const live = upsertCell(budget(), 'A2', 'Markers')
    const edit = applyMobileRowEdit(live, 1, dirtyMobileValues(draft, opened))
    expect(edit.changed).toEqual(['B2'])
    expect(edit.sheet.cells.A2.value).toBe('Markers')
    expect(edit.sheet.cells.B2.value).toBe('7')
  })

  it('stores formulas as formulas and clears emptied fields', () => {
    const edit = applyMobileRowEdit(budget(), 2, { 2: '', 3: '=B3*2' })
    expect(edit.changed).toEqual(['C3', 'D3'])
    expect(edit.sheet.cells.C3).toBeUndefined()
    expect(edit.sheet.cells.D3).toMatchObject({ value: '=B3*2', kind: 'formula' })
  })

  it('appends a new row and grows the sheet past its end', () => {
    const sheet = { ...budget(), rowCount: 5 }
    const edit = applyMobileRowEdit(sheet, 5, { 0: 'Tape', 1: '1' })
    expect(edit.changed).toEqual(['A6', 'B6'])
    expect(edit.sheet.rowCount).toBe(6)
    expect(readMobileTable(edit.sheet).rows.map(r => r.row)).toEqual([1, 2, 4, 5])
  })

  it('skips locked cells and reports them', () => {
    const sheet = lockRange(budget(), 'B2:B2')
    const edit = applyMobileRowEdit(sheet, 1, { 0: 'Pencils', 1: '9' })
    expect(edit.changed).toEqual(['A2'])
    expect(edit.locked).toEqual(['B2'])
    expect(edit.sheet.cells.B2.value).toBe('3')
  })

  it('groups changed cells into adjacent runs so live writes skip the gaps', () => {
    expect(contiguousCellRuns(['D2', 'A2', 'B2'])).toEqual(['A2:B2', 'D2:D2'])
    expect(contiguousCellRuns(['C5'])).toEqual(['C5:C5'])
    expect(contiguousCellRuns([])).toEqual([])
  })

  it('dirtyMobileValues returns only the columns that differ from the opened values', () => {
    expect(dirtyMobileValues({ 0: 'a', 1: 'B', 2: '' }, { 0: 'a', 1: 'b', 2: '' })).toEqual({ 1: 'B' })
    expect(dirtyMobileValues({ 0: 'x' }, {})).toEqual({ 0: 'x' })
  })

  it('returns the same sheet when nothing changed', () => {
    const sheet = budget()
    const edit = applyMobileRowEdit(sheet, 1, { 0: 'Pens', 2: '2' })
    expect(edit.changed).toEqual([])
    expect(edit.sheet).toBe(sheet)
  })
})
