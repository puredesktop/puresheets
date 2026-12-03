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

function usedExtent(sheet: WorkbookSheet): { maxRow: number; maxColumn: number } {
  let maxRow = -1
  let maxColumn = -1
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cell || !String(cell.value ?? '').trim()) continue
    const position = parseCellKey(key)
    if (!position) continue
    if (position.row > maxRow) maxRow = position.row
    if (position.column > maxColumn) maxColumn = position.column
  }
  return { maxRow, maxColumn }
}

function readCell(
  sheet: WorkbookSheet,
  row: number,
  column: number,
  workbook?: FormulaWorkbook,
): MobileCellValue {
  const key = cellKey(row, column)
  const cell = sheet.cells[key]
  if (!cell || !String(cell.value ?? '').trim()) {
    return { column, raw: '', display: '', kind: 'blank' }
  }
  let display: string
  try {
    display = displayCellValue(sheet, key, workbook)
  } catch {
    display = cell.value
  }
  return { column, raw: cell.value, display, kind: cell.kind }
}

export function readMobileTable(
  sheet: WorkbookSheet,
  workbook?: FormulaWorkbook,
): MobileTable {
  const { maxRow, maxColumn } = usedExtent(sheet)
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
  const fieldCount = maxColumn + 1
  const header = Array.from({ length: fieldCount }, (_, column) =>
    readCell(sheet, 0, column, workbook),
  )
  const hasHeader = header.some(cell => cell.kind !== 'blank')
  const fields = header.map(cell => field(cell.column, cell.display || cell.raw))
  const rows: MobileRow[] = []
  for (let row = 1; row <= maxRow; row += 1) {
    const cells = Array.from({ length: fieldCount }, (_, column) =>
      readCell(sheet, row, column, workbook),
    )
    if (cells.some(cell => cell.kind !== 'blank')) rows.push({ row, cells })
  }
  return { hasHeader, fields, rows, appendRow: Math.max(1, maxRow + 1) }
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
