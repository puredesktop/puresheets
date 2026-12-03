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
  deriveCellKind,
  isCellLocked,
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
  mode: 'cells' | 'full-cells'
  /** Exact prior cell objects (undefined = cell did not exist before apply). */
  priorCells: Record<string, SheetCell | undefined>
  priorRowCount: number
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
  diffs: ProposalCellDiff[]
  /** 1-based duplicate row numbers highlighted by deduplication analysis. */
  duplicateRowNumbers?: number[]
  duplicateGroups?: DuplicateRowGroup[]
  /** Row indices (0-based) removed when applying a deduplicate-rows proposal. */
  removedRowIndices?: number[]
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

/** Inspect populated bounds and header schema of a sheet. */
export function inspectSheetTable(
  sheet: WorkbookSheet,
  workbook?: FormulaWorkbook,
): SheetTableSchema {
  let minRow = Infinity
  let maxRow = -1
  let minCol = Infinity
  let maxCol = -1

  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cell || cell.value === '') continue
    const pos = parseCellKey(key)
    if (!pos) continue
    minRow = Math.min(minRow, pos.row)
    maxRow = Math.max(maxRow, pos.row)
    minCol = Math.min(minCol, pos.column)
    maxCol = Math.max(maxCol, pos.column)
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
  const columns: SheetColumnSchema[] = []

  for (let col = minCol; col <= maxCol; col += 1) {
    const letter = columnLabel(col)
    const headerVal = (sheet.cells[cellKey(headerRow, col)]?.value ?? '').trim()
    const header = headerVal || `Column ${letter}`
    let numericCount = 0
    let nonBlank = 0
    const samples: string[] = []
    for (let r = firstDataRow; r <= lastDataRow; r += 1) {
      const val = computedCellValue(sheet, cellKey(r, col), workbook).trim()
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
    startColumn: minCol,
    endColumn: maxCol,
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

function previewFormulaValue(
  sheet: WorkbookSheet,
  targetCell: string,
  formula: string,
  workbook?: FormulaWorkbook,
): string {
  const previewSheet = upsertCell(sheet, targetCell, formula)
  const previewWorkbook: FormulaWorkbook | undefined = workbook
    ? {
        ...workbook,
        sheets: workbook.sheets.map(s =>
          s.id === sheet.id ? previewSheet : s,
        ),
      }
    : undefined
  return computedCellValue(previewSheet, targetCell, previewWorkbook)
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
    } else {
      const rowNum = schema.firstDataRow + 1
      formula = `=${valCol.letter}${rowNum}/SUM(${rangeAbs})`
      diffs = [makeSingleDiff(targetCell, formula, pctStyle, 'Percentage of total')]
    }
    title = `Percentage of total ${valCol.header}`
    explanation = `Divides each ${valCol.header} value by SUM(${rangeAbs}) and formats the output as a percentage.`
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

  const exactSeen = new Map<string, number>() // signature -> first 0-based row
  const exactGroups = new Map<number, { primaryRow: number; dupRows: number[]; summary: string }>()
  const exactDupRowIndices = new Set<number>()

  // Identify key column (column 0 if header looks like an ID/SKU/Email/Code/Name)
  const keyCol = schema.columns[0]
  const keyHeaderLooksLikeKey =
    /\b(?:id|sku|code|email|order|invoice|account|key|ref|number|no\.?)\b/i.test(
      keyCol.header,
    )
  const keySeen = new Map<string, number>()
  const keyGroups = new Map<number, { primaryRow: number; dupRows: number[]; summary: string }>()
  const keyDupRowIndices = new Set<number>()

  const rowValuesByRow = new Map<number, string[]>()

  for (let r = schema.firstDataRow; r <= schema.lastDataRow; r += 1) {
    const vals = schema.columns.map(col =>
      computedCellValue(sheet, cellKey(r, col.columnIndex), workbook).trim(),
    )
    if (vals.every(v => v === '')) continue
    rowValuesByRow.set(r, vals)

    const exactSig = vals.map(v => v.toLowerCase()).join('\u0001')
    const existingExact = exactSeen.get(exactSig)
    if (existingExact !== undefined) {
      exactDupRowIndices.add(r)
      const g = exactGroups.get(existingExact) ?? {
        primaryRow: existingExact,
        dupRows: [],
        summary: vals.filter(Boolean).slice(0, 3).join(' · '),
      }
      g.dupRows.push(r)
      exactGroups.set(existingExact, g)
    } else {
      exactSeen.set(exactSig, r)
    }

    if (keyHeaderLooksLikeKey) {
      const keyVal = vals[0].toLowerCase()
      if (keyVal) {
        const existingKey = keySeen.get(keyVal)
        if (existingKey !== undefined) {
          if (!exactDupRowIndices.has(r)) {
            keyDupRowIndices.add(r)
            const g = keyGroups.get(existingKey) ?? {
              primaryRow: existingKey,
              dupRows: [],
              summary: `${keyCol.header}: ${vals[0]}`,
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

  // Exact duplicates are removed by default; if there are only key duplicates, remove later key-duplicate rows
  const removedRowIndices = (
    exactDupRowIndices.size > 0
      ? [...exactDupRowIndices]
      : [...keyDupRowIndices]
  ).sort((a, b) => a - b)

  const duplicateRowNumbers = [
    ...new Set([
      ...[...exactDupRowIndices].map(r => r + 1),
      ...[...keyDupRowIndices].map(r => r + 1),
    ]),
  ].sort((a, b) => a - b)

  const diffs: ProposalCellDiff[] = []
  for (const r of removedRowIndices) {
    const isExact = exactDupRowIndices.has(r)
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
        reason: isExact
          ? `Exact duplicate row ${r + 1}`
          : `Duplicate ${keyCol.header} key on row ${r + 1}`,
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
    summaryParts.push(`${keyCount} duplicate ${keyCol.header} row${keyCount === 1 ? '' : 's'}`)
  }

  return {
    id: nextProposalId('clean-dedupe'),
    kind: 'deduplicate-rows',
    title: 'Deduplicate rows',
    summary: `${summaryParts.join(' · ')} (Rows ${duplicateRowNumbers.join(', ')})`,
    explanation:
      exactCount > 0
        ? `Removes ${exactCount} exact duplicate row${exactCount === 1 ? '' : 's'} (Rows ${[...exactDupRowIndices].map(r => r + 1).join(', ')}) and compacts remaining rows upward cleanly.`
        : `Removes ${keyCount} duplicate-${keyCol.header} row${keyCount === 1 ? '' : 's'} (Rows ${[...keyDupRowIndices].map(r => r + 1).join(', ')}) keeping the first occurrence.`,
    source: 'deterministic',
    sheetId: sheet.id,
    diffs,
    duplicateRowNumbers,
    duplicateGroups,
    removedRowIndices,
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
}

/**
 * Apply a formula or cleanup proposal to a sheet, recording an immutable undo
 * snapshot so 1-click Revert restores exact prior values, kinds, and styles.
 */
export function applySheetProposal(
  sheet: WorkbookSheet,
  proposal: SheetProposal,
): ApplyProposalResult {
  if (proposal.kind === 'deduplicate-rows' && proposal.removedRowIndices?.length) {
    const removeSet = new Set(proposal.removedRowIndices)
    const skippedLockedCells: string[] = []
    for (const diff of proposal.diffs) {
      if (isCellLocked(sheet, diff.cell)) {
        skippedLockedCells.push(diff.cell)
      }
    }
    if (skippedLockedCells.length > 0) {
      return {
        sheet,
        appliedProposal: proposal,
        appliedCount: 0,
        skippedLockedCells,
      }
    }

    // Snapshot full cell map so row shifts revert to exact prior state
    const priorCells: Record<string, SheetCell | undefined> = {}
    for (const [k, v] of Object.entries(sheet.cells)) {
      priorCells[k] = cloneCell(v)
    }

    const nextCells: Record<string, SheetCell> = {}
    for (const [k, v] of Object.entries(sheet.cells)) {
      const pos = parseCellKey(k)
      if (!pos) continue
      if (removeSet.has(pos.row)) continue
      let shift = 0
      for (const removed of removeSet) {
        if (removed < pos.row) shift += 1
      }
      const nextKey = shift > 0 ? cellKey(pos.row - shift, pos.column) : k
      nextCells[nextKey] = cloneCell(v)!
    }

    const appliedSnapshot: AppliedProposalSnapshot = {
      proposalId: proposal.id,
      sheetId: sheet.id,
      appliedAt: new Date().toISOString(),
      mode: 'full-cells',
      priorCells,
      priorRowCount: sheet.rowCount,
    }

    return {
      sheet: {
        ...sheet,
        cells: nextCells,
      },
      appliedProposal: {
        ...proposal,
        appliedSnapshot,
      },
      appliedCount: removeSet.size,
      skippedLockedCells: [],
    }
  }

  const priorCells: Record<string, SheetCell | undefined> = {}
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
    } else {
      nextCells[key] = {
        ...(existing ?? {}),
        value: nextValue,
        kind: nextKind,
        ...(mergedStyle ? { style: mergedStyle } : {}),
      }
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
}

/**
 * 1-click Undo / Revert: restores the exact prior cell values, kinds, and styles
 * recorded when the proposal was applied.
 */
export function revertSheetProposal(
  sheet: WorkbookSheet,
  proposal: SheetProposal,
): RevertProposalResult {
  const snap = proposal.appliedSnapshot
  if (!snap) return { sheet, revertedCount: 0 }

  if (snap.mode === 'full-cells') {
    const restored: Record<string, SheetCell> = {}
    for (const [k, v] of Object.entries(snap.priorCells)) {
      if (v) restored[k] = cloneCell(v)!
    }
    return {
      sheet: {
        ...sheet,
        rowCount: snap.priorRowCount,
        cells: restored,
      },
      revertedCount: proposal.removedRowIndices?.length ?? Object.keys(restored).length,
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
