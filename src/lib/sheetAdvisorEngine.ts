import type {
  CellStyle,
  CellValueKind,
  SheetCell,
  WorkbookSheet,
} from '../types'
import {
  cellKey,
  columnLabel,
  computedCellValue,
  deleteRow,
  deriveCellKind,
  isCellLocked,
  isFormulaError,
  isRowDeletionBlockedByProtection,
  parseCellKey,
  upsertCell,
  type FormulaWorkbook,
} from './workbookModel'
import {
  assertLoopbackUrl,
  DEFAULT_OLLAMA_ENDPOINT,
  requestLocalOllamaFormula,
  type LocalOllamaRequestOptions,
} from './localOllamaClient'

export type ProposalKind =
  | 'formula'
  | 'trim-whitespace'
  | 'normalize-dates'
  | 'normalize-numbers'
  | 'deduplicate-rows'

export interface ProposalCellDiff {
  cell: string
  row: number
  column: number
  before: string
  after: string
  beforeKind?: CellValueKind
  afterKind?: CellValueKind
  beforeStyle?: CellStyle
  stylePatch?: Partial<CellStyle>
  reason?: string
}

export interface DuplicateRowGroup {
  kind: 'exact' | 'key'
  /** 1-based row number of the first occurrence kept. */
  primaryRowNumber: number
  /** 1-based row numbers of duplicate rows. */
  duplicateRowNumbers: number[]
  keySummary: string
}

export interface AppliedProposalSnapshot {
  proposalId: string
  sheetId: string
  appliedAt: string
  mode: 'cells' | 'full-sheet'
  /** Exact prior cell objects (undefined = cell did not exist before apply). */
  priorCells: Record<string, SheetCell | undefined>
  priorRowCount: number
  /** Full structural sheet snapshot captured before row deletion. */
  priorSheet?: WorkbookSheet
  /** Expected post-apply cell values (`cells` mode) to prevent clobbering later user edits on Revert. */
  expectedAfterCells?: Record<string, { value: string; kind: CellValueKind } | undefined>
  /** Digest of the full sheet cells immediately after apply (`full-sheet` mode). */
  postApplyDigest?: string
}

export interface SheetProposal {
  id: string
  kind: ProposalKind
  title: string
  summary: string
  explanation: string
  source: 'deterministic' | 'ollama-local'
  model?: string
  sheetId: string
  /** Sheet cells digest captured at preview time for stale-proposal detection. */
  sourceDigest?: string
  diffs: ProposalCellDiff[]
  /** 1-based duplicate row numbers highlighted by deduplication analysis. */
  duplicateRowNumbers?: number[]
  duplicateGroups?: DuplicateRowGroup[]
  /** Row indices (0-based) removed when applying a deduplicate-rows proposal (exact duplicates only). */
  removedRowIndices?: number[]
  /** True when the proposal only reports items for manual review (e.g. key collisions with distinct row values). */
  reviewOnly?: boolean
  /** Generated formula string (for formula proposals). */
  formula?: string
  targetCell?: string
  previewResult?: string
  /** Immutable snapshot populated once applied so 1-click Revert restores exact state. */
  appliedSnapshot?: AppliedProposalSnapshot
}

export interface SheetColumnSchema {
  columnIndex: number
  letter: string
  header: string
  isNumeric: boolean
  sampleValues: string[]
}

export interface SheetTableSchema {
  headerRow: number
  firstDataRow: number
  lastDataRow: number
  startColumn: number
  endColumn: number
  columns: SheetColumnSchema[]
}

let proposalCounter = 1
function nextProposalId(prefix: string): string {
  return `${prefix}-${Date.now()}-${proposalCounter++}`
}

function cloneCell(cell: SheetCell | undefined): SheetCell | undefined {
  if (!cell) return undefined
  return {
    ...cell,
    style: cell.style
      ? {
          ...cell.style,
          ...(cell.style.borderSides
            ? { borderSides: [...cell.style.borderSides] }
            : {}),
        }
      : undefined,
  }
}

const MAX_ADVISOR_POPULATED_CELLS = 25_000
const MAX_ADVISOR_COLUMNS = 100

/** Fast deterministic digest of populated cells on a sheet for stale & revert conflict checks. */
export function sheetCellsDigest(sheet: WorkbookSheet): string {
  const keys = Object.keys(sheet.cells).sort()
  let hash = 2166136261
  const mix = (s: string) => {
    for (let i = 0; i < s.length; i += 1) {
      hash ^= s.charCodeAt(i)
      hash = Math.imul(hash, 16777619)
    }
    hash ^= 0x1f
    hash = Math.imul(hash, 16777619)
  }
  for (const k of keys) {
    const c = sheet.cells[k]
    if (!c) continue
    mix(k)
    mix(c.kind)
    mix(c.value)
    if (c.style) mix(JSON.stringify(c.style))
  }
  return `${keys.length}:${(hash >>> 0).toString(36)}`
}

/**
 * Inspect populated bounds and header schema of a sheet in O(populated cells).
 * Safe on sparse worksheets (never iterates empty cells in a wide bounding box).
 */
export function inspectSheetTable(
  sheet: WorkbookSheet,
  workbook?: FormulaWorkbook,
): SheetTableSchema {
  const entries = Object.entries(sheet.cells)
  const populatedByCol = new Map<number, Array<{ row: number; key: string }>>()
  let minRow = Infinity
  let maxRow = -1
  let minCol = Infinity
  let maxCol = -1
  let count = 0

  for (const [key, cell] of entries) {
    if (!cell || cell.value === '') continue
    if (++count > MAX_ADVISOR_POPULATED_CELLS) break
    const pos = parseCellKey(key)
    if (!pos) continue
    minRow = Math.min(minRow, pos.row)
    maxRow = Math.max(maxRow, pos.row)
    minCol = Math.min(minCol, pos.column)
    maxCol = Math.max(maxCol, pos.column)
    const list = populatedByCol.get(pos.column) ?? []
    list.push({ row: pos.row, key })
    populatedByCol.set(pos.column, list)
  }

  if (maxRow < 0 || maxCol < 0) {
    return {
      headerRow: 0,
      firstDataRow: 1,
      lastDataRow: 1,
      startColumn: 0,
      endColumn: 0,
      columns: [],
    }
  }

  const headerRow = minRow
  const firstDataRow = maxRow > headerRow ? headerRow + 1 : headerRow
  const lastDataRow = Math.max(firstDataRow, maxRow)

  const sortedCols = [...populatedByCol.keys()]
    .sort((a, b) => a - b)
    .slice(0, MAX_ADVISOR_COLUMNS)

  const columns: SheetColumnSchema[] = []
  for (const col of sortedCols) {
    const letter = columnLabel(col)
    const headerVal = (sheet.cells[cellKey(headerRow, col)]?.value ?? '').trim()
    const header = headerVal || `Column ${letter}`
    let numericCount = 0
    let nonBlank = 0
    const samples: string[] = []
    const colCells = populatedByCol.get(col) ?? []
    colCells.sort((a, b) => a.row - b.row)
    for (const item of colCells) {
      if (item.row < firstDataRow || item.row > lastDataRow) continue
      const val = computedCellValue(sheet, item.key, workbook).trim()
      if (!val) continue
      nonBlank += 1
      if (samples.length < 5) samples.push(val)
      if (Number.isFinite(Number(val.replace(/[$,€£¥\s]/g, '')))) {
        numericCount += 1
      }
    }
    columns.push({
      columnIndex: col,
      letter,
      header,
      isNumeric: nonBlank > 0 && numericCount / nonBlank >= 0.6,
      sampleValues: samples,
    })
  }

  return {
    headerRow,
    firstDataRow,
    lastDataRow,
    startColumn: sortedCols[0] ?? minCol,
    endColumn: sortedCols[sortedCols.length - 1] ?? maxCol,
    columns,
  }
}

function escapeFormulaString(value: string): string {
  return value.replace(/"/g, '""')
}

function colLetterToIndex(letter: string): number {
  let idx = 0
  const upper = letter.toUpperCase()
  for (let i = 0; i < upper.length; i += 1) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64)
  }
  return idx - 1
}

function resolveColumnReference(
  token: string,
  schema: SheetTableSchema,
): SheetColumnSchema | null {
  const cleaned = token
    .trim()
    .replace(/^["'`]|["'`]$/g, '')
    .replace(/\b(?:column|col)\s+/i, '')
    .trim()
  if (!cleaned) return null

  // Direct column letter match when explicitly prefixed with "column X" or single/double letter matching a schema column
  if (/^[A-Z]{1,2}$/i.test(cleaned)) {
    const targetLetter = cleaned.toUpperCase()
    const exactCol = schema.columns.find(c => c.letter === targetLetter)
    if (exactCol) return exactCol
    const idx = colLetterToIndex(targetLetter)
    return {
      columnIndex: idx,
      letter: targetLetter,
      header: `Column ${targetLetter}`,
      isNumeric: true,
      sampleValues: [],
    }
  }

  const lower = cleaned.toLowerCase()
  // Exact header match
  const exact = schema.columns.find(c => c.header.toLowerCase() === lower)
  if (exact) return exact
  // Substring header match
  const partial = schema.columns.find(
    c =>
      c.header.toLowerCase().includes(lower) ||
      lower.includes(c.header.toLowerCase()),
  )
  if (partial) return partial
  return null
}

function findColumnMentionedInText(
  text: string,
  schema: SheetTableSchema,
  preferNumeric?: boolean,
): SheetColumnSchema | null {
  // Check explicit "column X" / "col X"
  const colMatch = /\b(?:column|col)\s+([A-Z]{1,2})\b/i.exec(text)
  if (colMatch) {
    return resolveColumnReference(colMatch[1], schema)
  }
  // Check header matches (longest header first to avoid partial collisions)
  const sorted = [...schema.columns].sort(
    (a, b) => b.header.length - a.header.length,
  )
  const lower = text.toLowerCase()
  for (const col of sorted) {
    const h = col.header.toLowerCase()
    if (h.length >= 2 && lower.includes(h)) {
      return col
    }
  }
  if (preferNumeric !== undefined) {
    return schema.columns.find(c => c.isNumeric === preferNumeric) ?? schema.columns[0] ?? null
  }
  return null
}

function colRange(col: SheetColumnSchema, schema: SheetTableSchema, abs = false): string {
  const r1 = schema.firstDataRow + 1
  const r2 = schema.lastDataRow + 1
  return abs
    ? `$${col.letter}$${r1}:$${col.letter}$${r2}`
    : `${col.letter}${r1}:${col.letter}${r2}`
}

function pickDefaultTargetCell(
  sheet: WorkbookSheet,
  schema: SheetTableSchema,
  preferredCell?: string,
): string {
  if (preferredCell && parseCellKey(preferredCell)) {
    return preferredCell.toUpperCase()
  }
  const col = schema.columns.length > 0 ? schema.endColumn + 1 : 0
  return cellKey(schema.firstDataRow, col)
}

const GRID_NATIVE_FUNCTIONS_RE = /\b(?:SUMIFS|COUNTIFS|AVERAGEIFS|MEDIAN|INDEX|MATCH|XLOOKUP)\s*\(/i

function previewFormulaValue(
  sheet: WorkbookSheet,
  targetCell: string,
  formula: string,
  workbook?: FormulaWorkbook,
): string | undefined {
  const previewSheet = upsertCell(sheet, targetCell, formula)
  const previewWorkbook: FormulaWorkbook | undefined = workbook
    ? {
        ...workbook,
        sheets: workbook.sheets.map(s =>
          s.id === sheet.id ? previewSheet : s,
        ),
      }
    : undefined
  const computed = computedCellValue(previewSheet, targetCell, previewWorkbook)
  // The lightweight JS preview evaluator does not implement every Univer grid
  // function (e.g. SUMIFS, COUNTIFS, AVERAGEIFS, MEDIAN, INDEX/MATCH); omit
  // false #NAME? errors so the Advisor never misleads the user.
  if (
    computed.trim().toUpperCase() === '#NAME?' &&
    GRID_NATIVE_FUNCTIONS_RE.test(formula)
  ) {
    return undefined
  }
  if (isFormulaError(computed) && GRID_NATIVE_FUNCTIONS_RE.test(formula)) {
    return undefined
  }
  return computed
}

export interface FormulaBuilderOptions {
  targetCell?: string
  workbook?: FormulaWorkbook
}

/**
 * 100% offline deterministic Natural-Language Formula Builder.
 * Translates plain-English requests into valid spreadsheet formulas (`SUMIF`,
 * `SUMIFS`, `COUNTIF`, `AVERAGEIF`, `VLOOKUP`, `INDEX/MATCH`, running totals,
 * percentage of total, aggregates, `IF`) with exact before -> after diffs.
 */
export function buildDeterministicFormulaProposal(
  sheet: WorkbookSheet,
  naturalPrompt: string,
  options: FormulaBuilderOptions = {},
): SheetProposal {
  const prompt = naturalPrompt.trim()
  const schema = inspectSheetTable(sheet, options.workbook)
  const targetCell = pickDefaultTargetCell(sheet, schema, options.targetCell)
  const targetPos = parseCellKey(targetCell) ?? { row: 1, column: 0 }
  const firstNum =
    schema.columns.find(c => c.isNumeric) ??
    schema.columns[schema.columns.length - 1] ?? {
      columnIndex: 0,
      letter: 'A',
      header: 'Column A',
      isNumeric: true,
      sampleValues: [],
    }
  const firstCat =
    schema.columns.find(c => !c.isNumeric) ??
    schema.columns[0] ?? {
      columnIndex: 0,
      letter: 'A',
      header: 'Column A',
      isNumeric: false,
      sampleValues: [],
    }

  const lower = prompt.toLowerCase()
  let formula = ''
  let title = 'Formula proposal'
  let explanation = ''
  let diffs: ProposalCellDiff[] = []

  const makeSingleDiff = (
    cell: string,
    nextFormula: string,
    stylePatch?: Partial<CellStyle>,
    reason?: string,
  ): ProposalCellDiff => {
    const pos = parseCellKey(cell) ?? targetPos
    const existing = sheet.cells[cell]
    return {
      cell,
      row: pos.row,
      column: pos.column,
      before: existing?.value ?? '',
      after: nextFormula,
      beforeKind: existing?.kind ?? 'blank',
      afterKind: 'formula',
      beforeStyle: existing?.style,
      stylePatch,
      reason,
    }
  }

  // 1. Running total / cumulative sum
  if (/\b(?:running\s+total|cumulative\s+(?:sum|total))\b/i.test(lower)) {
    const valCol = findColumnMentionedInText(prompt, schema, true) ?? firstNum
    const startRowNum = schema.firstDataRow + 1
    const endRowNum = schema.lastDataRow + 1
    const baseCol = targetPos.column
    const fillRows =
      schema.columns.length > 0 &&
      targetPos.row === schema.firstDataRow &&
      endRowNum >= startRowNum
    if (fillRows) {
      for (let r = schema.firstDataRow; r <= schema.lastDataRow; r += 1) {
        const rowNum = r + 1
        const cell = cellKey(r, baseCol)
        const f = `=SUM($${valCol.letter}$${startRowNum}:${valCol.letter}${rowNum})`
        diffs.push(makeSingleDiff(cell, f, undefined, `Running total through row ${rowNum}`))
      }
      formula = diffs[0].after
    } else {
      const rowNum = Math.max(startRowNum, targetPos.row + 1)
      formula = `=SUM($${valCol.letter}$${startRowNum}:${valCol.letter}${rowNum})`
      diffs = [makeSingleDiff(targetCell, formula, undefined, 'Running total formula')]
    }
    title = `Running total of ${valCol.header}`
    explanation = `Computes the cumulative sum of ${valCol.header} (${valCol.letter}${startRowNum}:${valCol.letter}${endRowNum}) row by row using an anchored start cell.`
  }
  // 2. Percentage of total / share of total
  else if (/\b(?:percent(?:age)?\s+of\s+total|%\s+of\s+total|share\s+of)\b/i.test(lower)) {
    const valCol = findColumnMentionedInText(prompt, schema, true) ?? firstNum
    const rangeAbs = colRange(valCol, schema, true)
    const baseCol = targetPos.column
    const fillRows =
      schema.columns.length > 0 &&
      targetPos.row === schema.firstDataRow &&
      schema.lastDataRow >= schema.firstDataRow
    const pctStyle: Partial<CellStyle> = { numberFormat: 'percent', decimals: 1 }
    if (fillRows) {
      for (let r = schema.firstDataRow; r <= schema.lastDataRow; r += 1) {
        const rowNum = r + 1
        const cell = cellKey(r, baseCol)
        const f = `=${valCol.letter}${rowNum}/SUM(${rangeAbs})`
        diffs.push(makeSingleDiff(cell, f, pctStyle, `Row ${rowNum} share of ${valCol.header}`))
      }
      formula = diffs[0].after
      explanation = `Divides each ${valCol.header} value by SUM(${rangeAbs}) and formats the output as a percentage.`
    } else {
      const inDataRange =
        targetPos.row >= schema.firstDataRow &&
        targetPos.row <= schema.lastDataRow
      const sourceRowNum = inDataRange
        ? targetPos.row + 1
        : schema.firstDataRow + 1
      formula = `=${valCol.letter}${sourceRowNum}/SUM(${rangeAbs})`
      diffs = [makeSingleDiff(targetCell, formula, pctStyle, `Row ${sourceRowNum} share of ${valCol.header}`)]
      explanation = inDataRange
        ? `Divides row ${sourceRowNum}'s ${valCol.header} (${valCol.letter}${sourceRowNum}) by SUM(${rangeAbs}) and formats the output as a percentage.`
        : `Target ${targetCell} is outside rows ${schema.firstDataRow + 1}–${schema.lastDataRow + 1}; divides row ${sourceRowNum}'s ${valCol.header} (${valCol.letter}${sourceRowNum}) by SUM(${rangeAbs}).`
    }
    title = `Percentage of total ${valCol.header}`
  }
  // 3. Lookup (VLOOKUP / INDEX-MATCH)
  else if (/\b(?:vlookup|xlookup|lookup|look\s+up|index\s*[-/]?\s*match|find)\b/i.test(lower)) {
    const lookupMatch =
      /(?:vlookup|xlookup|lookup|look\s+up|index\s*[-/]?\s*match|find)\s+(.+?)\s+(?:by|for|using|from|where)\s+(.+?)(?:\s+in\s+.+)?$/i.exec(
        prompt,
      )
    const valCol =
      (lookupMatch ? findColumnMentionedInText(lookupMatch[1], schema) : null) ??
      firstNum
    const keyCol =
      (lookupMatch ? findColumnMentionedInText(lookupMatch[2], schema) : null) ??
      firstCat

    const leftCell =
      targetPos.column > 0
        ? cellKey(targetPos.row, targetPos.column - 1)
        : cellKey(schema.firstDataRow, keyCol.columnIndex)
    const lookupKeyRef =
      sheet.cells[leftCell]?.value && targetPos.column > schema.endColumn
        ? leftCell
        : `${keyCol.letter}${schema.firstDataRow + 1}`

    const preferIndexMatch =
      /\bindex\b/i.test(lower) || valCol.columnIndex < keyCol.columnIndex

    if (preferIndexMatch) {
      formula = `=INDEX(${colRange(valCol, schema, true)}, MATCH(${lookupKeyRef}, ${colRange(keyCol, schema, true)}, 0))`
      title = `Lookup ${valCol.header} by ${keyCol.header} (INDEX/MATCH)`
      explanation = `Finds exact match for ${lookupKeyRef} in ${keyCol.header} (${colRange(keyCol, schema)}) and returns the matching ${valCol.header} value.`
    } else {
      const tableRange = `$${keyCol.letter}$${schema.firstDataRow + 1}:$${valCol.letter}$${schema.lastDataRow + 1}`
      const colOffset = Math.max(1, valCol.columnIndex - keyCol.columnIndex + 1)
      formula = `=VLOOKUP(${lookupKeyRef}, ${tableRange}, ${colOffset}, FALSE)`
      title = `Lookup ${valCol.header} by ${keyCol.header} (VLOOKUP)`
      explanation = `Looks up ${lookupKeyRef} in the leftmost column (${keyCol.header}) of ${tableRange} and returns column ${colOffset} (${valCol.header}) with exact match.`
    }
    diffs = [makeSingleDiff(targetCell, formula, undefined, 'Lookup formula')]
  }
  // 4. Conditional aggregate: SUMIF / SUMIFS / COUNTIF / AVERAGEIF
  else if (/\b(?:where|when|if|for)\b/i.test(lower) && /\b(?:sum|total|add|count|how\s+many|avg|average|mean)\b/i.test(lower)) {
    const isCount = /\b(?:count|how\s+many)\b/i.test(lower)
    const isAvg = /\b(?:avg|average|mean)\b/i.test(lower)

    const splitIdx = lower.search(/\b(?:where|when|if|for)\b/i)
    const beforeWhere = prompt.slice(0, splitIdx)
    const afterWhere = prompt.slice(splitIdx).replace(/^(?:where|when|if|for)\s+/i, '')

    const valCol = findColumnMentionedInText(beforeWhere, schema, true) ?? firstNum

    // Parse 1 or more conditions joined by "and"
    const rawClauses = afterWhere
      .split(/\s+and\s+/i)
      .map(s => s.trim())
      .filter(Boolean)

    const conditions: Array<{ col: SheetColumnSchema; criterion: string }> = []
    for (const clause of rawClauses) {
      // Comparison operator: "Revenue > 100", "column C >= 50"
      const cmp = /^(.+?)\s*(>=|<=|<>|!=|>|<|=)\s*(.+)$/.exec(clause)
      if (cmp) {
        const col = resolveColumnReference(cmp[1], schema) ?? findColumnMentionedInText(cmp[1], schema) ?? firstCat
        const op = cmp[2] === '!=' ? '<>' : cmp[2]
        const rhs = cmp[3].trim().replace(/^["']|["']$/g, '')
        const crit = op === '=' ? rhs : `${op}${rhs}`
        conditions.push({ col, criterion: crit })
        continue
      }
      // "column A is Engineering" / "Region equals North" / "Status is 'Done'"
      const eq = /^(.+?)\s+(?:is|equals?|matches)\s+(.+)$/i.exec(clause)
      if (eq) {
        const col = resolveColumnReference(eq[1], schema) ?? findColumnMentionedInText(eq[1], schema) ?? firstCat
        const rhs = eq[2].trim().replace(/^["']|["']$/g, '').replace(/[.?]+$/, '')
        conditions.push({ col, criterion: rhs })
        continue
      }
    }

    if (conditions.length === 0) {
      conditions.push({ col: firstCat, criterion: firstCat.sampleValues[0] ?? 'Yes' })
    }

    if (isCount) {
      if (conditions.length === 1) {
        const c = conditions[0]
        formula = `=COUNTIF(${colRange(c.col, schema)}, "${escapeFormulaString(c.criterion)}")`
        title = `Count rows where ${c.col.header} is "${c.criterion}"`
        explanation = `Counts cells in ${c.col.header} (${colRange(c.col, schema)}) matching "${c.criterion}".`
      } else {
        const pairs = conditions
          .map(c => `${colRange(c.col, schema)}, "${escapeFormulaString(c.criterion)}"`)
          .join(', ')
        formula = `=COUNTIFS(${pairs})`
        title = `Count rows matching ${conditions.length} criteria`
        explanation = `Counts rows where ${conditions.map(c => `${c.col.header} matches "${c.criterion}"`).join(' and ')}.`
      }
    } else if (isAvg) {
      if (conditions.length === 1) {
        const c = conditions[0]
        const sameCol = c.col.columnIndex === valCol.columnIndex
        formula = sameCol
          ? `=AVERAGEIF(${colRange(c.col, schema)}, "${escapeFormulaString(c.criterion)}")`
          : `=AVERAGEIF(${colRange(c.col, schema)}, "${escapeFormulaString(c.criterion)}", ${colRange(valCol, schema)})`
        title = `Average ${valCol.header} where ${c.col.header} is "${c.criterion}"`
        explanation = `Averages ${valCol.header} (${colRange(valCol, schema)}) for rows where ${c.col.header} matches "${c.criterion}".`
      } else {
        const pairs = conditions
          .map(c => `${colRange(c.col, schema)}, "${escapeFormulaString(c.criterion)}"`)
          .join(', ')
        formula = `=AVERAGEIFS(${colRange(valCol, schema)}, ${pairs})`
        title = `Average ${valCol.header} (${conditions.length} criteria)`
        explanation = `Averages ${valCol.header} for rows matching all ${conditions.length} conditions.`
      }
    } else {
      if (conditions.length === 1) {
        const c = conditions[0]
        const sameCol = c.col.columnIndex === valCol.columnIndex
        formula = sameCol
          ? `=SUMIF(${colRange(c.col, schema)}, "${escapeFormulaString(c.criterion)}")`
          : `=SUMIF(${colRange(c.col, schema)}, "${escapeFormulaString(c.criterion)}", ${colRange(valCol, schema)})`
        title = `Sum ${valCol.header} where ${c.col.header} is "${c.criterion}"`
        explanation = `Sums ${valCol.header} (${colRange(valCol, schema)}) for every row where ${c.col.header} (${colRange(c.col, schema)}) matches "${c.criterion}".`
      } else {
        const pairs = conditions
          .map(c => `${colRange(c.col, schema)}, "${escapeFormulaString(c.criterion)}"`)
          .join(', ')
        formula = `=SUMIFS(${colRange(valCol, schema)}, ${pairs})`
        title = `Sum ${valCol.header} (${conditions.length} criteria)`
        explanation = `Sums ${valCol.header} for rows where ${conditions.map(c => `${c.col.header} matches "${c.criterion}"`).join(' and ')}.`
      }
    }
    diffs = [makeSingleDiff(targetCell, formula, undefined, 'Conditional aggregate formula')]
  }
  // 5. Conditional IF rule: "if Revenue > 500 then High else Low"
  else if (/^if\s+(.+?)\s*(>=|<=|<>|!=|>|<|=)\s*(.+?)\s+then\s+(.+?)(?:\s+else\s+(.+))?$/i.test(prompt)) {
    const m = /^if\s+(.+?)\s*(>=|<=|<>|!=|>|<|=)\s*(.+?)\s+then\s+(.+?)(?:\s+else\s+(.+))?$/i.exec(prompt)!
    const col = resolveColumnReference(m[1], schema) ?? findColumnMentionedInText(m[1], schema) ?? firstNum
    const op = m[2] === '!=' ? '<>' : m[2]
    const rhsRaw = m[3].trim().replace(/^["']|["']$/g, '')
    const rhs = Number.isFinite(Number(rhsRaw)) ? rhsRaw : `"${escapeFormulaString(rhsRaw)}"`
    const thenVal = m[4].trim().replace(/^["']|["']$/g, '')
    const elseVal = (m[5] ?? '').trim().replace(/^["']|["']$/g, '')
    const fmtVal = (v: string) => (v !== '' && Number.isFinite(Number(v)) ? v : `"${escapeFormulaString(v)}"`)
    const rowNum = schema.firstDataRow + 1
    formula = `=IF(${col.letter}${rowNum}${op}${rhs}, ${fmtVal(thenVal)}, ${fmtVal(elseVal)})`
    title = `IF condition on ${col.header}`
    explanation = `Returns "${thenVal}" when ${col.header} (${col.letter}${rowNum}) ${op} ${rhsRaw}, otherwise "${elseVal}".`
    diffs = [makeSingleDiff(targetCell, formula, undefined, 'Conditional IF formula')]
  }
  // 6. Basic single-column aggregates: SUM, AVERAGE, MIN, MAX, COUNT, MEDIAN
  else {
    const fnMap: Array<{ re: RegExp; fn: string; label: string }> = [
      { re: /\b(?:avg|average|mean)\b/i, fn: 'AVERAGE', label: 'Average' },
      { re: /\b(?:median)\b/i, fn: 'MEDIAN', label: 'Median' },
      { re: /\b(?:min|minimum|lowest|smallest)\b/i, fn: 'MIN', label: 'Minimum' },
      { re: /\b(?:max|maximum|highest|largest)\b/i, fn: 'MAX', label: 'Maximum' },
      { re: /\b(?:count|number\s+of)\b/i, fn: 'COUNT', label: 'Count' },
      { re: /\b(?:sum|total|add\s+up)\b/i, fn: 'SUM', label: 'Sum' },
    ]
    const matched = fnMap.find(entry => entry.re.test(lower)) ?? {
      fn: 'SUM',
      label: 'Sum',
    }
    const targetCol =
      findColumnMentionedInText(prompt, schema, matched.fn !== 'COUNT') ??
      firstNum
    const range = colRange(targetCol, schema)
    const fn =
      matched.fn === 'COUNT' && !targetCol.isNumeric ? 'COUNTA' : matched.fn
    formula = `=${fn}(${range})`
    title = `${matched.label} of ${targetCol.header}`
    explanation = `Computes ${fn} across ${targetCol.header} (${range}).`
    diffs = [makeSingleDiff(targetCell, formula, undefined, `${matched.label} formula`)]
  }

  const previewResult = previewFormulaValue(
    sheet,
    diffs[0]?.cell ?? targetCell,
    formula,
    options.workbook,
  )

  return {
    id: nextProposalId('prop-formula'),
    kind: 'formula',
    title,
    summary: `${diffs.length === 1 ? `${diffs[0].cell} → ${formula}` : `${diffs.length} cells starting at ${diffs[0].cell}`}`,
    explanation,
    source: 'deterministic',
    sheetId: sheet.id,
    sourceDigest: sheetCellsDigest(sheet),
    diffs,
    formula,
    targetCell: diffs[0]?.cell ?? targetCell,
    previewResult,
  }
}

/**
 * Natural-language formula builder that tries local loopback Ollama when enabled,
 * strictly enforcing `LoopbackSecurityError` for any non-loopback endpoint, and
 * falling back cleanly to the offline deterministic engine whenever Ollama is
 * unavailable.
 */
export async function buildFormulaProposalWithLocalOllama(
  sheet: WorkbookSheet,
  naturalPrompt: string,
  options: FormulaBuilderOptions & {
    useOllama?: boolean
    ollama?: LocalOllamaRequestOptions
  } = {},
): Promise<SheetProposal> {
  // Always validate endpoint if provided (even before falling back) so security invariants hold unconditionally.
  if (options.ollama?.endpoint) {
    assertLoopbackUrl(options.ollama.endpoint)
  }

  const deterministic = buildDeterministicFormulaProposal(
    sheet,
    naturalPrompt,
    options,
  )
  if (!options.useOllama) {
    return deterministic
  }

  const schema = inspectSheetTable(sheet, options.workbook)
  const targetCell = deterministic.targetCell ?? pickDefaultTargetCell(sheet, schema, options.targetCell)
  const suggestion = await requestLocalOllamaFormula(
    naturalPrompt,
    {
      sheetName: sheet.name,
      targetCell,
      columns: schema.columns.map(c => ({
        letter: c.letter,
        header: c.header,
        sample: c.sampleValues,
      })),
      firstDataRow: schema.firstDataRow + 1,
      lastDataRow: schema.lastDataRow + 1,
    },
    {
      endpoint: options.ollama?.endpoint ?? DEFAULT_OLLAMA_ENDPOINT,
      model: options.ollama?.model,
      fetchImpl: options.ollama?.fetchImpl,
      timeoutMs: options.ollama?.timeoutMs,
    },
  )

  if (!suggestion) {
    return deterministic
  }

  const pos = parseCellKey(targetCell) ?? { row: 1, column: 0 }
  const existing = sheet.cells[targetCell]
  const previewResult = previewFormulaValue(
    sheet,
    targetCell,
    suggestion.formula,
    options.workbook,
  )

  return {
    id: nextProposalId('prop-ollama'),
    kind: 'formula',
    title: `Local AI formula (${suggestion.model})`,
    summary: `${targetCell} → ${suggestion.formula}`,
    explanation: suggestion.explanation,
    source: 'ollama-local',
    model: suggestion.model,
    sheetId: sheet.id,
    sourceDigest: sheetCellsDigest(sheet),
    diffs: [
      {
        cell: targetCell,
        row: pos.row,
        column: pos.column,
        before: existing?.value ?? '',
        after: suggestion.formula,
        beforeKind: existing?.kind ?? 'blank',
        afterKind: 'formula',
        beforeStyle: existing?.style,
        reason: `Suggested locally by ${suggestion.model}`,
      },
    ],
    formula: suggestion.formula,
    targetCell,
    previewResult,
  }
}

// ── Sheet Cleanup Analyzers (100% Offline Deterministic) ─────────────────────

/** 1. Trim leading/trailing whitespace & collapse internal spaces/tabs/NBSPs. */
export function analyzeWhitespaceCleanup(sheet: WorkbookSheet): SheetProposal | null {
  const diffs: ProposalCellDiff[] = []
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cell || cell.kind === 'formula' || cell.kind === 'blank') continue
    const raw = cell.value
    if (!raw) continue
    const cleaned = raw.replace(/[\u00A0\t]+/g, ' ').replace(/\s{2,}/g, ' ').trim()
    if (cleaned !== raw) {
      const pos = parseCellKey(key)
      if (!pos) continue
      diffs.push({
        cell: key,
        row: pos.row,
        column: pos.column,
        before: raw,
        after: cleaned,
        beforeKind: cell.kind,
        afterKind: deriveCellKind(cleaned),
        beforeStyle: cell.style,
        reason: 'Trim edges & collapse repeated spaces',
      })
    }
  }
  if (!diffs.length) return null
  diffs.sort((a, b) => a.row - b.row || a.column - b.column)
  return {
    id: nextProposalId('clean-ws'),
    kind: 'trim-whitespace',
    title: 'Trim & collapse whitespace',
    summary: `${diffs.length} cell${diffs.length === 1 ? '' : 's'} with extra leading, trailing, or internal spaces`,
    explanation: 'Removes stray leading/trailing spaces, non-breaking spaces, and collapses multiple internal spaces into single spaces.',
    source: 'deterministic',
    sheetId: sheet.id,
    diffs,
  }
}

const MONTH_NAMES: Record<string, number> = {
  jan: 1, january: 1,
  feb: 2, february: 2,
  mar: 3, march: 3,
  apr: 4, april: 4,
  may: 5,
  jun: 6, june: 6,
  jul: 7, july: 7,
  aug: 8, august: 8,
  sep: 9, sept: 9, september: 9,
  oct: 10, october: 10,
  nov: 11, november: 11,
  dec: 12, december: 12,
}

function isValidYmd(year: number, month: number, day: number): boolean {
  if (year < 1900 || year > 2199 || month < 1 || month > 12 || day < 1 || day > 31) {
    return false
  }
  const dt = new Date(Date.UTC(year, month - 1, day))
  return (
    dt.getUTCFullYear() === year &&
    dt.getUTCMonth() === month - 1 &&
    dt.getUTCDate() === day
  )
}

function formatIsoDate(year: number, month: number, day: number): string {
  return `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`
}

function expandTwoDigitYear(yy: number): number {
  return yy >= 70 ? 1900 + yy : 2000 + yy
}

/** Parse common non-ISO date strings into `YYYY-MM-DD`, or `null` if already ISO or not a date. */
export function parseNonIsoDateToIso(raw: string): string | null {
  const s = raw.trim()
  if (!s) return null
  // Already ISO YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return null

  // YYYY/M/D or YYYY.M.D or YYYY-M-D (non-padded)
  let m = /^(\d{4})[/. -](\d{1,2})[/. -](\d{1,2})$/.exec(s)
  if (m) {
    const y = Number(m[1])
    const mo = Number(m[2])
    const d = Number(m[3])
    return isValidYmd(y, mo, d) ? formatIsoDate(y, mo, d) : null
  }

  // M/D/YYYY, MM/DD/YY, DD/MM/YYYY (when first part > 12), or M-D-YYYY
  m = /^(\d{1,2})[/-](\d{1,2})[/-](\d{2}|\d{4})$/.exec(s)
  if (m) {
    const a = Number(m[1])
    const b = Number(m[2])
    const y = m[3].length === 2 ? expandTwoDigitYear(Number(m[3])) : Number(m[3])
    let mo = a
    let d = b
    if (a > 12 && b <= 12) {
      d = a
      mo = b
    }
    return isValidYmd(y, mo, d) ? formatIsoDate(y, mo, d) : null
  }

  // DD-Mon-YYYY or DD Mon YYYY (e.g. 15-Mar-2026, 5 Jan 2025)
  m = /^(\d{1,2})[\s-]+([A-Za-z]{3,9})[\s,-]+(\d{2}|\d{4})$/.exec(s)
  if (m) {
    const d = Number(m[1])
    const mo = MONTH_NAMES[m[2].toLowerCase()]
    const y = m[3].length === 2 ? expandTwoDigitYear(Number(m[3])) : Number(m[3])
    if (mo && isValidYmd(y, mo, d)) return formatIsoDate(y, mo, d)
  }

  // Month DD, YYYY or Mon DD YYYY (e.g. March 15, 2026)
  m = /^([A-Za-z]{3,9})\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{2}|\d{4})$/.exec(s)
  if (m) {
    const mo = MONTH_NAMES[m[1].toLowerCase()]
    const d = Number(m[2])
    const y = m[3].length === 2 ? expandTwoDigitYear(Number(m[3])) : Number(m[3])
    if (mo && isValidYmd(y, mo, d)) return formatIsoDate(y, mo, d)
  }

  return null
}

/** 2. Normalize date strings to ISO YYYY-MM-DD. */
export function analyzeDateNormalization(sheet: WorkbookSheet): SheetProposal | null {
  const diffs: ProposalCellDiff[] = []
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cell || cell.kind === 'formula' || cell.kind === 'blank') continue
    const iso = parseNonIsoDateToIso(cell.value)
    if (!iso || iso === cell.value) continue
    const pos = parseCellKey(key)
    if (!pos) continue
    diffs.push({
      cell: key,
      row: pos.row,
      column: pos.column,
      before: cell.value,
      after: iso,
      beforeKind: cell.kind,
      afterKind: 'text',
      beforeStyle: cell.style,
      stylePatch: { numberFormat: 'date' },
      reason: 'Normalize to ISO YYYY-MM-DD',
    })
  }
  if (!diffs.length) return null
  diffs.sort((a, b) => a.row - b.row || a.column - b.column)
  return {
    id: nextProposalId('clean-dates'),
    kind: 'normalize-dates',
    title: 'Normalize dates to ISO (YYYY-MM-DD)',
    summary: `${diffs.length} date cell${diffs.length === 1 ? '' : 's'} formatted inconsistently`,
    explanation: 'Converts mixed locale and text dates into unambiguous ISO-8601 YYYY-MM-DD format so sorting and date formulas work reliably.',
    source: 'deterministic',
    sheetId: sheet.id,
    diffs,
  }
}

type CurrencySymbol = '$' | '€' | '£' | '¥'

interface ParsedFormattedNumber {
  numericString: string
  currencySymbol?: CurrencySymbol
  formatHint: 'currency' | 'number'
}

const CURRENCY_CODE_TO_SYMBOL: Record<string, CurrencySymbol> = {
  USD: '$',
  US$: '$',
  $: '$',
  EUR: '€',
  '€': '€',
  GBP: '£',
  '£': '£',
  JPY: '¥',
  '¥': '¥',
}

/**
 * Parse currency / grouped number strings (e.g. `$1,250.50`, `EUR 420`, `($500.00)`, `1,450`)
 * into a clean numeric value + format hint. Returns `null` if already a plain number or not numeric.
 */
export function parseFormattedCurrencyOrNumber(raw: string): ParsedFormattedNumber | null {
  const trimmed = raw.trim()
  if (!trimmed) return null
  // Already a clean plain number -> no normalization needed
  if (/^-?\d+(?:\.\d+)?$/.test(trimmed)) return null

  let working = trimmed
  let negative = false

  // Accounting negative parentheses: ($1,250.50) or (420.00)
  if (working.startsWith('(') && working.endsWith(')')) {
    negative = true
    working = working.slice(1, -1).trim()
  }

  // Leading minus sign
  if (working.startsWith('-') || working.startsWith('−')) {
    negative = !negative
    working = working.slice(1).trim()
  }

  let currencySymbol: CurrencySymbol | undefined

  // Leading currency symbol or ISO code: "$ 1,250.50", "EUR 420", "US$ 99", "£99.95"
  const leadMatch = /^(US\$|USD|EUR|GBP|JPY|\$|€|£|¥)\s*/i.exec(working)
  if (leadMatch) {
    const token = leadMatch[1].toUpperCase()
    currencySymbol = CURRENCY_CODE_TO_SYMBOL[token] ?? CURRENCY_CODE_TO_SYMBOL[leadMatch[1]]
    working = working.slice(leadMatch[0].length).trim()
    // Handle sign after currency symbol e.g. "$ -50"
    if (working.startsWith('-') || working.startsWith('−')) {
      negative = !negative
      working = working.slice(1).trim()
    }
  } else {
    // Trailing currency code or symbol: "420 EUR", "1,250.50 €"
    const trailMatch = /\s*(USD|EUR|GBP|JPY|\$|€|£|¥)$/i.exec(working)
    if (trailMatch) {
      const token = trailMatch[1].toUpperCase()
      currencySymbol = CURRENCY_CODE_TO_SYMBOL[token] ?? CURRENCY_CODE_TO_SYMBOL[trailMatch[1]]
      working = working.slice(0, working.length - trailMatch[0].length).trim()
    }
  }

  // Must now be a valid grouped or plain number (e.g. 1,250.50 or 420 or 1,250)
  const hasCommas = working.includes(',')
  if (!currencySymbol && !hasCommas && !negative) return null

  const validNumPattern = hasCommas
    ? /^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/
    : /^\d+(?:\.\d+)?$/
  if (!validNumPattern.test(working)) return null

  const stripped = working.replace(/,/g, '')
  const num = Number(stripped) * (negative ? -1 : 1)
  if (!Number.isFinite(num)) return null

  return {
    numericString: String(num),
    currencySymbol,
    formatHint: currencySymbol ? 'currency' : 'number',
  }
}

/** 3. Normalize currency & formatted number strings to clean numbers + format hints. */
export function analyzeCurrencyNumberNormalization(sheet: WorkbookSheet): SheetProposal | null {
  const diffs: ProposalCellDiff[] = []
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cell || cell.kind === 'formula' || cell.kind === 'blank') continue
    const parsed = parseFormattedCurrencyOrNumber(cell.value)
    if (!parsed) continue
    const pos = parseCellKey(key)
    if (!pos) continue
    const stylePatch: Partial<CellStyle> =
      parsed.formatHint === 'currency'
        ? {
            numberFormat: 'currency',
            ...(parsed.currencySymbol ? { currencySymbol: parsed.currencySymbol } : {}),
            decimals: 2,
          }
        : { numberFormat: 'number' }
    diffs.push({
      cell: key,
      row: pos.row,
      column: pos.column,
      before: cell.value,
      after: parsed.numericString,
      beforeKind: cell.kind,
      afterKind: 'number',
      beforeStyle: cell.style,
      stylePatch,
      reason:
        parsed.formatHint === 'currency'
          ? `Numeric value + ${parsed.currencySymbol ?? '$'} currency format`
          : 'Clean numeric value',
    })
  }
  if (!diffs.length) return null
  diffs.sort((a, b) => a.row - b.row || a.column - b.column)
  return {
    id: nextProposalId('clean-num'),
    kind: 'normalize-numbers',
    title: 'Normalize currency & number strings',
    summary: `${diffs.length} formatted text number${diffs.length === 1 ? '' : 's'} ready for numeric conversion`,
    explanation: 'Converts currency-prefixed and comma-formatted text strings into real numeric values with matching currency/number display formats so SUM and pivots include them.',
    source: 'deterministic',
    sheetId: sheet.id,
    diffs,
  }
}

/** 4. Detect exact duplicate rows and key-duplicate rows, highlighting exact row indices. */
export function analyzeDuplicateRows(
  sheet: WorkbookSheet,
  workbook?: FormulaWorkbook,
): SheetProposal | null {
  const schema = inspectSheetTable(sheet, workbook)
  if (schema.columns.length === 0 || schema.lastDataRow <= schema.firstDataRow) {
    return null
  }

  // Collect only populated data rows in O(populated cells) so sparse sheets never freeze
  const populatedRowSet = new Set<number>()
  let cellScanCount = 0
  for (const [k, c] of Object.entries(sheet.cells)) {
    if (!c || c.value === '') continue
    if (++cellScanCount > MAX_ADVISOR_POPULATED_CELLS) break
    const pos = parseCellKey(k)
    if (!pos) continue
    if (pos.row >= schema.firstDataRow && pos.row <= schema.lastDataRow) {
      populatedRowSet.add(pos.row)
    }
  }
  const populatedRows = [...populatedRowSet].sort((a, b) => a - b)
  if (populatedRows.length < 2) return null

  const exactSeen = new Map<string, number>() // case & formula-preserving raw signature -> first 0-based row
  const exactGroups = new Map<number, { primaryRow: number; dupRows: number[]; summary: string }>()
  const exactDupRowIndices = new Set<number>()

  // Identify key column (column 0 if header looks like an ID/SKU/Email/Code)
  const keyCol = schema.columns[0]
  const keyHeaderLooksLikeKey =
    /\b(?:id|sku|code|email|order|invoice|account|key|ref|number|no\.?)\b/i.test(
      keyCol.header,
    )
  const keySeen = new Map<string, number>()
  const keyGroups = new Map<number, { primaryRow: number; dupRows: number[]; summary: string }>()
  const keyDupRowIndices = new Set<number>()

  for (const r of populatedRows) {
    // Compare exact raw value & kind (preserving case and formula identity) for safe deduplication
    const rawParts: string[] = []
    const displayVals: string[] = []
    let anyNonBlank = false
    for (const col of schema.columns) {
      const k = cellKey(r, col.columnIndex)
      const cell = sheet.cells[k]
      const rawVal = cell?.value ?? ''
      const kind = cell?.kind ?? 'blank'
      if (rawVal !== '') anyNonBlank = true
      rawParts.push(`${kind}:${rawVal}`)
      displayVals.push(rawVal.trim())
    }
    if (!anyNonBlank) continue

    const exactSig = rawParts.join('\u0001')
    const existingExact = exactSeen.get(exactSig)
    if (existingExact !== undefined) {
      exactDupRowIndices.add(r)
      const g = exactGroups.get(existingExact) ?? {
        primaryRow: existingExact,
        dupRows: [],
        summary: displayVals.filter(Boolean).slice(0, 3).join(' · '),
      }
      g.dupRows.push(r)
      exactGroups.set(existingExact, g)
    } else {
      exactSeen.set(exactSig, r)
    }

    if (keyHeaderLooksLikeKey) {
      const keyVal = displayVals[0]
      if (keyVal) {
        const existingKey = keySeen.get(keyVal)
        if (existingKey !== undefined) {
          if (!exactDupRowIndices.has(r)) {
            keyDupRowIndices.add(r)
            const g = keyGroups.get(existingKey) ?? {
              primaryRow: existingKey,
              dupRows: [],
              summary: `${keyCol.header}: ${keyVal}`,
            }
            g.dupRows.push(r)
            keyGroups.set(existingKey, g)
          }
        } else {
          keySeen.set(keyVal, r)
        }
      }
    }
  }

  const duplicateGroups: DuplicateRowGroup[] = [
    ...[...exactGroups.values()].map(g => ({
      kind: 'exact' as const,
      primaryRowNumber: g.primaryRow + 1,
      duplicateRowNumbers: g.dupRows.map(r => r + 1),
      keySummary: g.summary,
    })),
    ...[...keyGroups.values()].map(g => ({
      kind: 'key' as const,
      primaryRowNumber: g.primaryRow + 1,
      duplicateRowNumbers: g.dupRows.map(r => r + 1),
      keySummary: g.summary,
    })),
  ]

  if (!duplicateGroups.length) return null

  // Only EXACT duplicates are eligible for 1-click deletion; distinct rows sharing
  // a guessed key column are surfaced as review-only collisions so data is never lost.
  const removedRowIndices = [...exactDupRowIndices].sort((a, b) => a - b)
  const reviewOnly = removedRowIndices.length === 0

  const duplicateRowNumbers = [
    ...new Set([
      ...[...exactDupRowIndices].map(r => r + 1),
      ...[...keyDupRowIndices].map(r => r + 1),
    ]),
  ].sort((a, b) => a - b)

  const diffs: ProposalCellDiff[] = []
  for (const r of removedRowIndices) {
    for (const col of schema.columns) {
      const key = cellKey(r, col.columnIndex)
      const existing = sheet.cells[key]
      if (!existing || existing.value === '') continue
      diffs.push({
        cell: key,
        row: r,
        column: col.columnIndex,
        before: existing.value,
        after: '(removed row)',
        beforeKind: existing.kind,
        afterKind: 'blank',
        beforeStyle: existing.style,
        reason: `Exact duplicate row ${r + 1}`,
      })
    }
  }

  // For review-only key collisions, list the colliding key cells so the user can jump to them
  if (reviewOnly) {
    for (const r of [...keyDupRowIndices].sort((a, b) => a - b)) {
      const key = cellKey(r, keyCol.columnIndex)
      const existing = sheet.cells[key]
      if (!existing) continue
      diffs.push({
        cell: key,
        row: r,
        column: keyCol.columnIndex,
        before: existing.value,
        after: existing.value,
        beforeKind: existing.kind,
        afterKind: existing.kind,
        beforeStyle: existing.style,
        reason: `Shared ${keyCol.header} key on row ${r + 1} (review manually)`,
      })
    }
  }

  const exactCount = exactDupRowIndices.size
  const keyCount = keyDupRowIndices.size
  const summaryParts: string[] = []
  if (exactCount > 0) {
    summaryParts.push(`${exactCount} exact duplicate row${exactCount === 1 ? '' : 's'}`)
  }
  if (keyCount > 0) {
    summaryParts.push(`${keyCount} ${keyCol.header} key collision${keyCount === 1 ? '' : 's'} (review only)`)
  }

  return {
    id: nextProposalId('clean-dedupe'),
    kind: 'deduplicate-rows',
    title: reviewOnly ? `Review duplicate ${keyCol.header} keys` : 'Deduplicate rows',
    summary: `${summaryParts.join(' · ')} (Rows ${duplicateRowNumbers.join(', ')})`,
    explanation: reviewOnly
      ? `Found ${keyCount} row${keyCount === 1 ? '' : 's'} sharing a ${keyCol.header} value with distinct data in other columns. Review and merge manually; no rows will be auto-deleted.`
      : `Removes ${exactCount} exact duplicate row${exactCount === 1 ? '' : 's'} (Rows ${[...exactDupRowIndices].map(r => r + 1).join(', ')}) using structural row deletion so formulas and metadata stay aligned.${keyCount > 0 ? ` ${keyCount} key collision(s) with distinct values are preserved for manual review.` : ''}`,
    source: 'deterministic',
    sheetId: sheet.id,
    sourceDigest: sheetCellsDigest(sheet),
    diffs,
    duplicateRowNumbers,
    duplicateGroups,
    removedRowIndices,
    reviewOnly,
  }
}

/** Run all 4 deterministic Sheet Cleanup analyzers and return non-empty proposals. */
export function analyzeSheetCleanup(
  sheet: WorkbookSheet,
  workbook?: FormulaWorkbook,
): SheetProposal[] {
  const results: Array<SheetProposal | null> = [
    analyzeWhitespaceCleanup(sheet),
    analyzeDateNormalization(sheet),
    analyzeCurrencyNumberNormalization(sheet),
    analyzeDuplicateRows(sheet, workbook),
  ]
  return results.filter((p): p is SheetProposal => p !== null)
}

// ── Reversible Apply & 1-Click Revert ────────────────────────────────────────

export interface ApplyProposalResult {
  sheet: WorkbookSheet
  appliedProposal: SheetProposal
  appliedCount: number
  skippedLockedCells: string[]
  staleReason?: string
}

function cloneSheetForSnapshot(sheet: WorkbookSheet): WorkbookSheet {
  const cells: Record<string, SheetCell> = {}
  for (const [k, v] of Object.entries(sheet.cells)) {
    const cloned = cloneCell(v)
    if (cloned) cells[k] = cloned
  }
  return {
    ...sheet,
    cells,
    ...(sheet.comments ? { comments: { ...sheet.comments } } : {}),
    ...(sheet.merges ? { merges: [...sheet.merges] } : {}),
    ...(sheet.hiddenRows ? { hiddenRows: [...sheet.hiddenRows] } : {}),
    ...(sheet.rowHeights ? { rowHeights: { ...sheet.rowHeights } } : {}),
    ...(sheet.validations ? { validations: sheet.validations.map(v => ({ ...v })) } : {}),
    ...(sheet.conditionalFormats
      ? { conditionalFormats: sheet.conditionalFormats.map(c => ({ ...c, condition: { ...c.condition }, style: { ...c.style } })) }
      : {}),
  }
}

/**
 * Apply a formula or cleanup proposal to a sheet, recording an immutable undo
 * snapshot so 1-click Revert restores exact prior values, kinds, and styles.
 */
export function applySheetProposal(
  sheet: WorkbookSheet,
  proposal: SheetProposal,
): ApplyProposalResult {
  if (proposal.sheetId && proposal.sheetId !== sheet.id) {
    return {
      sheet,
      appliedProposal: proposal,
      appliedCount: 0,
      skippedLockedCells: [],
      staleReason: 'Proposal belongs to a different sheet. Rebuild the preview on the active sheet.',
    }
  }

  if (proposal.reviewOnly) {
    return {
      sheet,
      appliedProposal: proposal,
      appliedCount: 0,
      skippedLockedCells: [],
    }
  }

  if (proposal.kind === 'deduplicate-rows' && proposal.removedRowIndices?.length) {
    if (proposal.sourceDigest && proposal.sourceDigest !== sheetCellsDigest(sheet)) {
      return {
        sheet,
        appliedProposal: proposal,
        appliedCount: 0,
        skippedLockedCells: [],
        staleReason: 'Sheet cells changed since this duplicate preview was generated. Rescan before applying.',
      }
    }

    const descendingRows = [...new Set(proposal.removedRowIndices)].sort(
      (a, b) => b - a,
    )
    const minRemovedRow = descendingRows[descendingRows.length - 1]
    const skippedLockedCells = new Set<string>()

    // Preflight protection checks across EVERY removed row AND every cell shifted by deletion
    for (const r of descendingRows) {
      if (isRowDeletionBlockedByProtection(sheet, r)) {
        skippedLockedCells.add(`Row ${r + 1}`)
      }
    }
    const removeSet = new Set(descendingRows)
    for (const key of Object.keys(sheet.cells)) {
      const pos = parseCellKey(key)
      if (!pos || pos.row < minRemovedRow) continue
      if (isCellLocked(sheet, key)) {
        skippedLockedCells.add(key)
      }
      if (!removeSet.has(pos.row)) {
        let shift = 0
        for (const r of descendingRows) {
          if (r < pos.row) shift += 1
        }
        if (shift > 0) {
          const destKey = cellKey(pos.row - shift, pos.column)
          if (isCellLocked(sheet, destKey)) {
            skippedLockedCells.add(destKey)
          }
        }
      }
    }

    if (skippedLockedCells.size > 0) {
      return {
        sheet,
        appliedProposal: proposal,
        appliedCount: 0,
        skippedLockedCells: [...skippedLockedCells],
      }
    }

    const priorSheet = cloneSheetForSnapshot(sheet)
    const priorCells: Record<string, SheetCell | undefined> = {}
    for (const [k, v] of Object.entries(priorSheet.cells)) {
      priorCells[k] = v
    }

    // Use the workbook's structural deleteRow (bottom-to-top) so formulas, notes,
    // merges, validations, and conditional formats shift consistently.
    let nextSheet = sheet
    for (const r of descendingRows) {
      nextSheet = deleteRow(nextSheet, r)
    }

    const appliedSnapshot: AppliedProposalSnapshot = {
      proposalId: proposal.id,
      sheetId: sheet.id,
      appliedAt: new Date().toISOString(),
      mode: 'full-sheet',
      priorCells,
      priorRowCount: sheet.rowCount,
      priorSheet,
      postApplyDigest: sheetCellsDigest(nextSheet),
    }

    return {
      sheet: nextSheet,
      appliedProposal: {
        ...proposal,
        appliedSnapshot,
      },
      appliedCount: descendingRows.length,
      skippedLockedCells: [],
    }
  }

  // Verify preview is not stale: every destination cell must still hold its previewed `before` value
  for (const diff of proposal.diffs) {
    const key = diff.cell.toUpperCase()
    const currentValue = sheet.cells[key]?.value ?? ''
    if (currentValue !== diff.before) {
      return {
        sheet,
        appliedProposal: proposal,
        appliedCount: 0,
        skippedLockedCells: [],
        staleReason: `Cell ${key} changed since this preview was generated (expected "${diff.before || '(empty)'}", found "${currentValue || '(empty)'}"). Rebuild or rescan before applying.`,
      }
    }
  }

  const priorCells: Record<string, SheetCell | undefined> = {}
  const expectedAfterCells: Record<
    string,
    { value: string; kind: CellValueKind } | undefined
  > = {}
  const skippedLockedCells: string[] = []
  const nextCells: Record<string, SheetCell> = { ...sheet.cells }
  let appliedCount = 0
  let maxRow = sheet.rowCount
  let maxCol = sheet.columnCount

  for (const diff of proposal.diffs) {
    const key = diff.cell.toUpperCase()
    if (isCellLocked(sheet, key)) {
      skippedLockedCells.push(key)
      continue
    }
    if (!(key in priorCells)) {
      priorCells[key] = cloneCell(sheet.cells[key])
    }
    const existing = nextCells[key]
    const nextValue = diff.after
    const nextKind = diff.afterKind ?? deriveCellKind(nextValue)
    const mergedStyle: CellStyle | undefined =
      existing?.style || diff.stylePatch
        ? { ...(existing?.style ?? {}), ...(diff.stylePatch ?? {}) }
        : undefined

    if (nextValue === '' && !mergedStyle) {
      delete nextCells[key]
      expectedAfterCells[key] = undefined
    } else {
      nextCells[key] = {
        ...(existing ?? {}),
        value: nextValue,
        kind: nextKind,
        ...(mergedStyle ? { style: mergedStyle } : {}),
      }
      expectedAfterCells[key] = { value: nextValue, kind: nextKind }
    }
    maxRow = Math.max(maxRow, diff.row + 1)
    maxCol = Math.max(maxCol, diff.column + 1)
    appliedCount += 1
  }

  if (appliedCount === 0) {
    return {
      sheet,
      appliedProposal: proposal,
      appliedCount: 0,
      skippedLockedCells,
    }
  }

  const appliedSnapshot: AppliedProposalSnapshot = {
    proposalId: proposal.id,
    sheetId: sheet.id,
    appliedAt: new Date().toISOString(),
    mode: 'cells',
    priorCells,
    priorRowCount: sheet.rowCount,
    expectedAfterCells,
  }

  return {
    sheet: {
      ...sheet,
      rowCount: maxRow,
      columnCount: maxCol,
      cells: nextCells,
    },
    appliedProposal: {
      ...proposal,
      appliedSnapshot,
    },
    appliedCount,
    skippedLockedCells,
  }
}

export interface RevertProposalResult {
  sheet: WorkbookSheet
  revertedCount: number
  conflictReason?: string
}

/**
 * 1-click Undo / Revert: restores the exact prior cell values, kinds, and styles
 * recorded when the proposal was applied, while refusing to clobber later user
 * edits or newly protected cells.
 */
export function revertSheetProposal(
  sheet: WorkbookSheet,
  proposal: SheetProposal,
): RevertProposalResult {
  const snap = proposal.appliedSnapshot
  if (!snap) return { sheet, revertedCount: 0 }

  if (snap.mode === 'full-sheet') {
    if (snap.postApplyDigest && sheetCellsDigest(sheet) !== snap.postApplyDigest) {
      return {
        sheet,
        revertedCount: 0,
        conflictReason:
          'Sheet cells were edited after deduplication was applied. Use Undo (⌘Z) or revert later edits first to avoid discarding newer work.',
      }
    }
    // Also verify no cell that would be restored is currently locked
    for (const k of Object.keys(snap.priorCells)) {
      if (isCellLocked(sheet, k)) {
        return {
          sheet,
          revertedCount: 0,
          conflictReason: `Cannot revert deduplication because cell ${k} is now protected.`,
        }
      }
    }
    if (snap.priorSheet) {
      const restoredSheet = cloneSheetForSnapshot(snap.priorSheet)
      return {
        sheet: {
          ...sheet,
          rowCount: restoredSheet.rowCount,
          cells: restoredSheet.cells,
          comments: restoredSheet.comments,
          merges: restoredSheet.merges,
          hiddenRows: restoredSheet.hiddenRows,
          rowHeights: restoredSheet.rowHeights,
          validations: restoredSheet.validations,
          conditionalFormats: restoredSheet.conditionalFormats,
        },
        revertedCount:
          proposal.removedRowIndices?.length ??
          Object.keys(restoredSheet.cells).length,
      }
    }
  }

  // Per-cell conflict & protection check: do not overwrite cells edited or locked after Apply
  for (const k of Object.keys(snap.priorCells)) {
    if (isCellLocked(sheet, k)) {
      return {
        sheet,
        revertedCount: 0,
        conflictReason: `Cannot revert because cell ${k} is now protected.`,
      }
    }
    if (snap.expectedAfterCells && k in snap.expectedAfterCells) {
      const expected = snap.expectedAfterCells[k]
      const current = sheet.cells[k]
      const matches =
        expected === undefined
          ? current === undefined || current.value === ''
          : current !== undefined &&
            current.value === expected.value &&
            current.kind === expected.kind
      if (!matches) {
        return {
          sheet,
          revertedCount: 0,
          conflictReason: `Cell ${k} was edited after "${proposal.title}" was applied. Revert blocked to preserve your newer edit.`,
        }
      }
    }
  }

  const nextCells: Record<string, SheetCell> = { ...sheet.cells }
  let revertedCount = 0
  for (const [k, prior] of Object.entries(snap.priorCells)) {
    if (prior === undefined) {
      delete nextCells[k]
    } else {
      nextCells[k] = cloneCell(prior)!
    }
    revertedCount += 1
  }

  return {
    sheet: {
      ...sheet,
      rowCount: snap.priorRowCount,
      cells: nextCells,
    },
    revertedCount,
  }
}
