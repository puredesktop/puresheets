import type { CellValueKind, WorkbookSheet } from '../types'
import {
  cellKey,
  columnLabel,
  displayCellValue,
  isCellLocked,
  parseCellKey,
  upsertCell,
  type FormulaWorkbook,
} from './workbookModel'

/**
 * The phone card view's reading of a sheet: row 0 is the header, every
 * non-blank row under it is a record. Pure, so the card editor, any agent
 * tool and the tests all agree on what a "row" is.
 */

/** Columns shown when a sheet has no header row yet. */
export const EMPTY_SHEET_FIELD_COUNT = 3

/**
 * Up to this many columns, every column from A to the last used one is a
 * field (so a gap column still gets an input). Wider sheets list only the
 * columns that hold something, so one far-off cell can't produce thousands of
 * empty fields.
 */
export const MAX_DENSE_FIELD_COUNT = 64

export interface MobileField {
  column: number
  /** Column letter, `A`. */
  letter: string
  /** Header text, or `Column A` when the header cell is blank. */
  label: string
}

export interface MobileCellValue {
  column: number
  /** What is stored: a formula's source (`=SUM(B2:C2)`) or the typed value. */
  raw: string
  /** What the grid shows: a formula's result, formatted. */
  display: string
  kind: CellValueKind
}

export interface MobileRow {
  /** Zero-based sheet row index. */
  row: number
  /**
   * The row's populated cells only, in column order (sparse). Read a column
   * that may be blank with `mobileRowCell`.
   */
  cells: MobileCellValue[]
}

export interface MobileTable {
  /** True when row 0 has at least one non-blank cell. */
  hasHeader: boolean
  fields: MobileField[]
  rows: MobileRow[]
  /** Where a new row goes: one under the last used row (never row 0 once there is a header). */
  appendRow: number
}

/**
 * Reads what the live grid shows for a cell, or `undefined` when it can't (no
 * live surface, out of range). Lets Cards show the same calculated value as
 * the grid for formulas the model's own evaluator does not cover.
 */
export type MobileDisplayValueReader = (row: number, column: number) => string | undefined

export interface ReadMobileTableOptions {
  displayValueReader?: MobileDisplayValueReader
}

function blankCell(column: number): MobileCellValue {
  return { column, raw: '', display: '', kind: 'blank' }
}

function readCell(
  sheet: WorkbookSheet,
  key: string,
  row: number,
  column: number,
  workbook: FormulaWorkbook | undefined,
  reader: MobileDisplayValueReader | undefined,
): MobileCellValue {
  const cell = sheet.cells[key]!
  let display: string | undefined
  // The live grid is the authority for formula results; the model's evaluator
  // is the fallback (and the reader for plain values, which it formats the
  // same way the grid does).
  if (reader && cell.kind === 'formula') {
    try {
      display = reader(row, column)
    } catch {
      display = undefined
    }
  }
  if (display === undefined) {
    try {
      display = displayCellValue(sheet, key, workbook)
    } catch {
      display = cell.value
    }
  }
  return { column, raw: cell.value, display, kind: cell.kind }
}

/**
 * One sparse pass over the sheet's stored cells, grouped by row. The cost is
 * proportional to populated cells, never to the used rectangle, so `A1` plus
 * `XFD50000` reads as two cells. Rows carry only their populated cells; blank
 * fields are synthesized by `mobileRowDraft` when a row is opened.
 */
export function readMobileTable(
  sheet: WorkbookSheet,
  workbook?: FormulaWorkbook,
  options: ReadMobileTableOptions = {},
): MobileTable {
  const byRow = new Map<number, Array<{ key: string; column: number }>>()
  const usedColumns = new Set<number>()
  let maxRow = -1
  let maxColumn = -1
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cell || !String(cell.value ?? '').trim()) continue
    const position = parseCellKey(key)
    if (!position) continue
    let entries = byRow.get(position.row)
    if (!entries) {
      entries = []
      byRow.set(position.row, entries)
    }
    entries.push({ key, column: position.column })
    usedColumns.add(position.column)
    if (position.row > maxRow) maxRow = position.row
    if (position.column > maxColumn) maxColumn = position.column
  }
  if (maxRow < 0) {
    return {
      hasHeader: false,
      fields: Array.from(
        { length: Math.min(EMPTY_SHEET_FIELD_COUNT, Math.max(1, sheet.columnCount)) },
        (_, column) => field(column, ''),
      ),
      rows: [],
      appendRow: 0,
    }
  }
  const reader = options.displayValueReader
  const readRow = (row: number): MobileCellValue[] =>
    (byRow.get(row) ?? [])
      .sort((a, b) => a.column - b.column)
      .map(entry => readCell(sheet, entry.key, row, entry.column, workbook, reader))

  const headerCells = readRow(0)
  const hasHeader = headerCells.length > 0
  const headerText = new Map(headerCells.map(cell => [cell.column, cell.display || cell.raw]))
  const fieldColumns =
    maxColumn + 1 <= MAX_DENSE_FIELD_COUNT
      ? Array.from({ length: maxColumn + 1 }, (_, column) => column)
      : [...usedColumns].sort((a, b) => a - b)
  const fields = fieldColumns.map(column => field(column, headerText.get(column) ?? ''))

  const rows: MobileRow[] = [...byRow.keys()]
    .filter(row => row > 0)
    .sort((a, b) => a - b)
    .map(row => ({ row, cells: readRow(row) }))
  return { hasHeader, fields, rows, appendRow: Math.max(1, maxRow + 1) }
}

/** A row's value in one column; blank when that column holds nothing. */
export function mobileRowCell(entry: MobileRow | undefined, column: number): MobileCellValue {
  return entry?.cells.find(cell => cell.column === column) ?? blankCell(column)
}

/**
 * The stored text of every field for the row being opened for editing —
 * blanks are synthesized here, for the one open row only.
 */
export function mobileRowDraft(
  entry: MobileRow | undefined,
  fields: MobileField[],
): Record<number, string> {
  const draft: Record<number, string> = {}
  for (const f of fields) draft[f.column] = mobileRowCell(entry, f.column).raw
  return draft
}

/**
 * Only the columns the person changed since the editor opened. Saving just
 * these means a concurrent edit (an agent, a live update) to another column
 * of the same row is never written back over.
 */
export function dirtyMobileValues(
  draft: Record<number, string>,
  initial: Record<number, string>,
): Record<number, string> {
  const dirty: Record<number, string> = {}
  for (const [key, value] of Object.entries(draft)) {
    const column = Number(key)
    if ((value ?? '') !== (initial[column] ?? '')) dirty[column] = value ?? ''
  }
  return dirty
}

function field(column: number, header: string): MobileField {
  const letter = columnLabel(column)
  const label = header.trim() || `Column ${letter}`
  return { column, letter, label }
}

/** Rows whose any value (shown or stored) or row number contains `query`, case-insensitively. */
export function filterMobileRows(rows: MobileRow[], query: string): MobileRow[] {
  const needle = query.trim().toLowerCase()
  if (!needle) return rows
  return rows.filter(
    entry =>
      String(entry.row + 1) === needle ||
      entry.cells.some(
        cell =>
          cell.display.toLowerCase().includes(needle) ||
          cell.raw.toLowerCase().includes(needle),
      ),
  )
}

/** The card's title (first non-blank value) and up to `limit` labelled values after it. */
export function previewMobileRow(
  entry: MobileRow,
  fields: MobileField[],
  limit = 3,
): { title: string; details: Array<{ label: string; value: string; formula: boolean }> } {
  const filled = entry.cells.filter(cell => cell.kind !== 'blank')
  const [first, ...rest] = filled
  return {
    title: first ? first.display || first.raw : '',
    details: rest.slice(0, limit).map(cell => ({
      label: fields.find(f => f.column === cell.column)?.label ?? columnLabel(cell.column),
      value: cell.display || cell.raw,
      formula: cell.kind === 'formula',
    })),
  }
}

/**
 * Groups cell keys into runs of horizontally adjacent cells
 * (`['A2','B2','D2']` → `['A2:B2','D2:D2']`), so a live write touches only
 * those cells and never the untouched, formatted or locked cells between them.
 */
export function contiguousCellRuns(keys: string[]): string[] {
  const positions = keys
    .map(key => parseCellKey(key))
    .filter((p): p is NonNullable<typeof p> => Boolean(p))
    .sort((a, b) => a.row - b.row || a.column - b.column)
  const runs: string[] = []
  let start: (typeof positions)[number] | undefined
  let end: (typeof positions)[number] | undefined
  const flush = (): void => {
    if (start && end) runs.push(`${cellKey(start.row, start.column)}:${cellKey(end.row, end.column)}`)
  }
  for (const position of positions) {
    if (end && position.row === end.row && position.column === end.column + 1) {
      end = position
      continue
    }
    flush()
    start = position
    end = position
  }
  flush()
  return runs
}

export interface MobileRowEdit {
  sheet: WorkbookSheet
  /** Cells whose stored value changed. */
  changed: string[]
  /** Cells left alone because the sheet protects them. */
  locked: string[]
  /** A1 range spanning the edited fields on that row (`A5:D5`). */
  range: string
}

/**
 * Writes one row of field values into the sheet. `values` maps column index →
 * the new stored text (a leading `=` makes it a formula). Unchanged fields are
 * not touched, locked cells are skipped and reported, and the sheet grows when
 * the row is past its end.
 */
export function applyMobileRowEdit(
  sheet: WorkbookSheet,
  row: number,
  values: Record<number, string>,
): MobileRowEdit {
  let next = sheet
  const changed: string[] = []
  const locked: string[] = []
  const columns = Object.keys(values)
    .map(Number)
    .filter(column => Number.isInteger(column) && column >= 0)
    .sort((a, b) => a - b)
  for (const column of columns) {
    const key = cellKey(row, column)
    const value = values[column] ?? ''
    const before = sheet.cells[key]?.value ?? ''
    if (before === value || (!before.trim() && !value.trim())) continue
    if (isCellLocked(sheet, key)) {
      locked.push(key)
      continue
    }
    next = upsertCell(next, key, value)
    changed.push(key)
  }
  if (changed.length) {
    const neededRows = row + 1
    const neededColumns = (columns[columns.length - 1] ?? 0) + 1
    if (neededRows > next.rowCount || neededColumns > next.columnCount) {
      next = {
        ...next,
        rowCount: Math.max(next.rowCount, neededRows),
        columnCount: Math.max(next.columnCount, neededColumns),
      }
    }
  }
  const first = columns[0] ?? 0
  const last = columns[columns.length - 1] ?? first
  return {
    sheet: next,
    changed,
    locked,
    range: `${cellKey(row, first)}:${cellKey(row, last)}`,
  }
}
