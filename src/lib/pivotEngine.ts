import type {
  CellStyle,
  PivotAggregate,
  PivotDefinition,
  PivotFieldRef,
  PivotFilterRef,
  PureSheetsDocument,
  SheetCell,
  WorkbookSheet,
} from '../types'
import { DEFAULT_COLUMN_COUNT, DEFAULT_ROW_COUNT } from '../constants'
import {
  cellKey,
  columnLabel,
  computedCellValue,
  deriveCellKind,
  displayCellValue,
  normalizeRangeToken,
  parseCellKey,
  type FormulaWorkbook,
} from './workbookModel'

export interface InferredPivotField extends PivotFieldRef {
  isNumeric: boolean
  distinctCount: number
  sampleValues: string[]
}

export interface PivotSlicerOption {
  value: string
  /** Number of rows matching all *other* active slicers that have this value. */
  matchCount: number
  /** Whether this value is currently selected (active). */
  selected: boolean
}

export interface PivotSlicerGroup {
  columnIndex: number
  label: string
  options: PivotSlicerOption[]
  allSelected: boolean
  selectedCount: number
  totalDistinct: number
  /** Total rows passing all *other* slicers for this field. */
  availableRows: number
}

export interface PivotDrillDownRow {
  /** 0-based row index in the source sheet. */
  rowIndex: number
  /** 1-based display row number in the source sheet (e.g. 2 for A2). */
  rowNumber: number
  /** Top-left A1 cell reference for jumping directly to this row. */
  anchorCell: string
  /** Full source row range in A1 form (e.g. A2:D2). */
  rowRange: string
  /** Ordered cell values matching `headers`. */
  values: string[]
  /** Column index -> value map. */
  cellsByCol: Record<number, string>
}

export interface PivotDrillDownResult {
  pivotCell: string
  rowLabel: string
  colLabel: string | null
  valueLabel: string
  aggregate: PivotAggregate
  aggregatedValue: string
  isGrandTotalRow: boolean
  isGrandTotalCol: boolean
  sourceSheetId: string
  sourceSheetName: string
  headers: string[]
  columnIndices: number[]
  rows: PivotDrillDownRow[]
}

interface ParsedBounds {
  startRow: number
  startColumn: number
  endRow: number
  endColumn: number
}

interface SourceRecord {
  rowIndex: number
  values: Map<number, string>
}

interface DataColumnSpec {
  cKey: string | null
  cLabel: string | null
  vfIndex: number
  label: string
}

interface PivotComputationModel {
  bounds: ParsedBounds
  headers: string[]
  columnIndices: number[]
  rowFields: PivotFieldRef[]
  colFields: PivotFieldRef[]
  valueFields: Array<{ columnIndex: number; label: string; aggregate: PivotAggregate }>
  records: SourceRecord[]
  rowKeys: string[]
  rowTupleMap: Map<string, string[]>
  colKeys: string[]
  colTupleMap: Map<string, string[]>
  buckets: Map<string, SourceRecord[]>
  rowTotals: Map<string, SourceRecord[]>
  colTotals: Map<string, SourceRecord[]>
  grandSums: number[]
  rowHeaderColCount: number
  hasCrossTab: boolean
  dataColumnSpecs: DataColumnSpec[]
}

function parseBounds(rangeToken: string): ParsedBounds | null {
  const norm = normalizeRangeToken(rangeToken)
  if (!norm) return null
  const [a, b] = norm.split(':')
  const s = parseCellKey(a)
  const e = parseCellKey(b ?? a)
  if (!s || !e) return null
  return {
    startRow: Math.min(s.row, e.row),
    startColumn: Math.min(s.column, e.column),
    endRow: Math.max(s.row, e.row),
    endColumn: Math.max(s.column, e.column),
  }
}

const MAX_PIVOT_SOURCE_ROWS = 25_000

/**
 * True when a pivot owns its entire destination sheet (created via Insert Pivot
 * Sheet), vs. an Analyze / imported Excel pivot placed inside a bounded range
 * on a regular worksheet (`output` / `outputRows` / `outputColumns` present).
 */
export function isDedicatedPivotSheet(def: PivotDefinition | undefined): boolean {
  if (!def) return false
  return (
    def.output === undefined &&
    def.outputRows === undefined &&
    def.outputColumns === undefined
  )
}

function extractAllSourceRecords(
  source: WorkbookSheet,
  bounds: ParsedBounds,
  workbook?: FormulaWorkbook,
): SourceRecord[] {
  const all: SourceRecord[] = []
  const maxRows = Math.min(bounds.endRow, bounds.startRow + MAX_PIVOT_SOURCE_ROWS)
  for (let row = bounds.startRow + 1; row <= maxRows; row += 1) {
    const rec = new Map<number, string>()
    let anyNonBlank = false
    for (let col = bounds.startColumn; col <= bounds.endColumn; col += 1) {
      const v = computedCellValue(source, cellKey(row, col), workbook).trim()
      rec.set(col, v)
      if (v !== '') anyNonBlank = true
    }
    if (!anyNonBlank) continue
    all.push({ rowIndex: row, values: rec })
  }
  return all
}

function matchesFilters(
  rec: SourceRecord,
  filters: PivotFilterRef[] | undefined,
  ignoreColumnIndex?: number,
): boolean {
  if (!filters?.length) return true
  return filters.every(f => {
    if (ignoreColumnIndex !== undefined && f.columnIndex === ignoreColumnIndex) {
      return true
    }
    const val = rec.values.get(f.columnIndex) || '(Blank)'
    return f.selectedValues.includes(val)
  })
}

export function inferPivotFields(
  source: WorkbookSheet,
  sourceRange: string,
  workbook?: FormulaWorkbook,
): InferredPivotField[] {
  const bounds = parseBounds(sourceRange)
  if (!bounds) return []
  const fields: InferredPivotField[] = []
  for (let col = bounds.startColumn; col <= bounds.endColumn; col += 1) {
    const header =
      displayCellValue(source, cellKey(bounds.startRow, col), workbook).trim() ||
      `Col ${columnLabel(col)}`
    let numericCount = 0
    let nonBlank = 0
    const distinct = new Set<string>()
    for (let row = bounds.startRow + 1; row <= bounds.endRow; row += 1) {
      const comp = computedCellValue(source, cellKey(row, col), workbook).trim()
      if (!comp) continue
      nonBlank += 1
      distinct.add(comp)
      if (Number.isFinite(Number(comp))) numericCount += 1
    }
    fields.push({
      columnIndex: col,
      label: header,
      isNumeric: nonBlank > 0 && numericCount / nonBlank >= 0.7,
      distinctCount: distinct.size,
      sampleValues: [...distinct].slice(0, 6),
    })
  }
  return fields
}

export function computePivotSourceSignature(
  source: WorkbookSheet,
  sourceRange: string,
  workbook?: FormulaWorkbook,
): string {
  const bounds = parseBounds(sourceRange)
  if (!bounds) return ''
  let hash = 2166136261
  const maxRow = Math.min(bounds.endRow, bounds.startRow + MAX_PIVOT_SOURCE_ROWS)
  for (let row = bounds.startRow; row <= maxRow; row += 1) {
    for (let col = bounds.startColumn; col <= bounds.endColumn; col += 1) {
      const val = computedCellValue(source, cellKey(row, col), workbook)
      for (let i = 0; i < val.length; i += 1) {
        hash ^= val.charCodeAt(i)
        hash = Math.imul(hash, 16777619)
      }
      hash ^= 0x1f
      hash = Math.imul(hash, 16777619)
    }
  }
  return (hash >>> 0).toString(36)
}

export function isPivotStale(
  pivotSheet: WorkbookSheet,
  sourceSheet: WorkbookSheet | undefined,
  workbook?: FormulaWorkbook,
): boolean {
  if (!pivotSheet.pivot) return false
  if (!sourceSheet) return true
  if (!pivotSheet.pivot.sourceSignature) return false
  const current = computePivotSourceSignature(
    sourceSheet,
    pivotSheet.pivot.sourceRange,
    workbook,
  )
  return current !== pivotSheet.pivot.sourceSignature
}

function aggregateValues(
  nums: number[],
  rawCount: number,
  agg: PivotAggregate,
  grandSum: number,
): number {
  if (agg === 'count') return rawCount
  if (!nums.length) return 0
  if (agg === 'sum') return nums.reduce((a, b) => a + b, 0)
  if (agg === 'avg') return nums.reduce((a, b) => a + b, 0) / nums.length
  if (agg === 'min') return Math.min(...nums)
  if (agg === 'max') return Math.max(...nums)
  if (agg === 'percent-of-total') {
    const sum = nums.reduce((a, b) => a + b, 0)
    return grandSum === 0 ? 0 : sum / grandSum
  }
  return 0
}

function aggLabel(agg: PivotAggregate): string {
  switch (agg) {
    case 'sum':
      return 'Sum'
    case 'count':
      return 'Count'
    case 'avg':
      return 'Avg'
    case 'min':
      return 'Min'
    case 'max':
      return 'Max'
    case 'percent-of-total':
      return '% Total'
  }
}

const HEADER_STYLE: CellStyle = {
  bold: true,
  fillColor: '#eef1f5',
  borderSides: ['bottom'],
}

const TOTAL_STYLE: CellStyle = {
  bold: true,
  fillColor: '#f6f7f9',
  borderSides: ['top', 'bottom'],
}

const VALUE_NUMBER_STYLE: CellStyle = {
  align: 'right',
  numberFormat: 'number',
  decimals: 2,
}

const VALUE_PERCENT_STYLE: CellStyle = {
  align: 'right',
  numberFormat: 'percent',
  decimals: 1,
}

const VALUE_COUNT_STYLE: CellStyle = {
  align: 'right',
  numberFormat: 'number',
  decimals: 0,
}

function valueStyle(agg: PivotAggregate, isTotal = false): CellStyle {
  const base =
    agg === 'percent-of-total'
      ? VALUE_PERCENT_STYLE
      : agg === 'count'
      ? VALUE_COUNT_STYLE
      : VALUE_NUMBER_STYLE
  return isTotal ? { ...base, ...TOTAL_STYLE } : base
}

function roundClean(n: number): string {
  if (!Number.isFinite(n)) return '0'
  return String(Number(n.toFixed(6)))
}

function buildPivotModel(
  source: WorkbookSheet,
  def: PivotDefinition,
  workbook?: FormulaWorkbook,
): PivotComputationModel | null {
  const bounds = parseBounds(def.sourceRange)
  if (!bounds || (!def.rows.length && !def.values.length)) return null

  const headers: string[] = []
  const columnIndices: number[] = []
  for (let col = bounds.startColumn; col <= bounds.endColumn; col += 1) {
    columnIndices.push(col)
    headers.push(
      displayCellValue(source, cellKey(bounds.startRow, col), workbook).trim() ||
        `Col ${columnLabel(col)}`,
    )
  }

  const allRecords = extractAllSourceRecords(source, bounds, workbook)
  const records = allRecords.filter(rec => matchesFilters(rec, def.filters))

  const rowFields = def.rows
  const colFields = def.columns ?? []
  const valueFields = def.values.length
    ? def.values
    : [{ columnIndex: bounds.startColumn, label: 'Rows', aggregate: 'count' as PivotAggregate }]

  const rowKeys: string[] = []
  const rowTupleMap = new Map<string, string[]>()
  const colKeys: string[] = []
  const colTupleMap = new Map<string, string[]>()

  const buckets = new Map<string, SourceRecord[]>()
  const rowTotals = new Map<string, SourceRecord[]>()
  const colTotals = new Map<string, SourceRecord[]>()

  for (const rec of records) {
    const rTuple = rowFields.length
      ? rowFields.map(f => rec.values.get(f.columnIndex) || '(Blank)')
      : ['All']
    const rKey = rTuple.join('\u0001')
    if (!rowTupleMap.has(rKey)) {
      rowTupleMap.set(rKey, rTuple)
      rowKeys.push(rKey)
    }

    const cTuple = colFields.length
      ? colFields.map(f => rec.values.get(f.columnIndex) || '(Blank)')
      : ['']
    const cKey = cTuple.join('\u0001')
    if (!colTupleMap.has(cKey)) {
      colTupleMap.set(cKey, cTuple)
      colKeys.push(cKey)
    }

    const bucketKey = `${rKey}\u0002${cKey}`
    const bucket = buckets.get(bucketKey) ?? []
    bucket.push(rec)
    buckets.set(bucketKey, bucket)

    const rBucket = rowTotals.get(rKey) ?? []
    rBucket.push(rec)
    rowTotals.set(rKey, rBucket)

    const cBucket = colTotals.get(cKey) ?? []
    cBucket.push(rec)
    colTotals.set(cKey, cBucket)
  }

  rowKeys.sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
  colKeys.sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))

  const grandSums = valueFields.map(vf => {
    let sum = 0
    for (const rec of records) {
      const n = Number(rec.values.get(vf.columnIndex) ?? '')
      if (Number.isFinite(n)) sum += n
    }
    return sum
  })

  const rowHeaderColCount = Math.max(1, rowFields.length)
  const hasCrossTab = colFields.length > 0

  const dataColumnSpecs: DataColumnSpec[] = []
  if (colKeys.length > 0) {
    for (const cKey of colKeys) {
      const cLabel = (colTupleMap.get(cKey) ?? []).filter(Boolean).join(' / ')
      valueFields.forEach((vf, vfIndex) => {
        const base = `${aggLabel(vf.aggregate)} of ${vf.label}`
        dataColumnSpecs.push({
          cKey,
          cLabel: hasCrossTab ? cLabel : null,
          vfIndex,
          label: hasCrossTab ? `${cLabel} · ${base}` : base,
        })
      })
    }
  } else if (!hasCrossTab) {
    valueFields.forEach((vf, vfIndex) => {
      dataColumnSpecs.push({
        cKey: '',
        cLabel: null,
        vfIndex,
        label: `${aggLabel(vf.aggregate)} of ${vf.label}`,
      })
    })
  }

  if (hasCrossTab) {
    valueFields.forEach((vf, vfIndex) => {
      dataColumnSpecs.push({
        cKey: null,
        cLabel: 'Total',
        vfIndex,
        label: `Total · ${aggLabel(vf.aggregate)} of ${vf.label}`,
      })
    })
  }

  return {
    bounds,
    headers,
    columnIndices,
    rowFields,
    colFields,
    valueFields,
    records,
    rowKeys,
    rowTupleMap,
    colKeys,
    colTupleMap,
    buckets,
    rowTotals,
    colTotals,
    grandSums,
    rowHeaderColCount,
    hasCrossTab,
    dataColumnSpecs,
  }
}

/**
 * Pure pivot computation: produces a normal, protected derived WorkbookSheet
 * with row grouping, optional column cross-tab, multi-value aggregates, filters,
 * and grand totals.
 */
export function computePivotSheet(
  source: WorkbookSheet,
  def: PivotDefinition,
  targetMeta: { id: string; name: string },
  workbook?: FormulaWorkbook,
): WorkbookSheet {
  const cells: Record<string, SheetCell> = {}
  const signature = computePivotSourceSignature(source, def.sourceRange, workbook)
  const refreshedDef: PivotDefinition = {
    ...def,
    refreshedAt: new Date().toISOString(),
    sourceSignature: signature,
  }

  const model = buildPivotModel(source, def, workbook)
  if (!model) {
    cells['A1'] = {
      value: 'Configure row and value fields in the Pivot inspector.',
      kind: 'text',
      style: { italic: true, textColor: '#666c75' },
    }
    return {
      id: targetMeta.id,
      name: targetMeta.name,
      rowCount: DEFAULT_ROW_COUNT,
      columnCount: DEFAULT_COLUMN_COUNT,
      cells,
      pivot: refreshedDef,
    }
  }

  const {
    rowFields,
    valueFields,
    records,
    rowKeys,
    rowTupleMap,
    buckets,
    rowTotals,
    colTotals,
    grandSums,
    rowHeaderColCount,
    dataColumnSpecs,
  } = model

  // Row 0: Header row
  const pivotHeaders: string[] = rowFields.length
    ? rowFields.map(f => f.label)
    : ['Summary']

  pivotHeaders.forEach((h, c) => {
    cells[cellKey(0, c)] = { value: h, kind: 'text', style: HEADER_STYLE }
  })
  dataColumnSpecs.forEach((spec, idx) => {
    cells[cellKey(0, rowHeaderColCount + idx)] = {
      value: spec.label,
      kind: 'text',
      style: { ...HEADER_STYLE, align: 'right' },
    }
  })

  // Data rows
  rowKeys.forEach((rKey, rIdx) => {
    const row = rIdx + 1
    const tuple = rowTupleMap.get(rKey) ?? ['']
    tuple.forEach((label, c) => {
      cells[cellKey(row, c)] = {
        value: label,
        kind: deriveCellKind(label),
        style: rIdx % 2 === 1 ? { fillColor: '#fafbfc' } : undefined,
      }
    })
    dataColumnSpecs.forEach((spec, idx) => {
      const vf = valueFields[spec.vfIndex]
      const recs =
        spec.cKey === null
          ? rowTotals.get(rKey) ?? []
          : buckets.get(`${rKey}\u0002${spec.cKey}`) ?? []
      const nums = recs
        .map(rec => Number(rec.values.get(vf.columnIndex) ?? ''))
        .filter(Number.isFinite)
      const val = aggregateValues(nums, recs.length, vf.aggregate, grandSums[spec.vfIndex])
      const text = roundClean(val)
      cells[cellKey(row, rowHeaderColCount + idx)] = {
        value: text,
        kind: 'number',
        style: {
          ...valueStyle(vf.aggregate, spec.cKey === null),
          ...(rIdx % 2 === 1 && spec.cKey !== null ? { fillColor: '#fafbfc' } : {}),
        },
      }
    })
  })

  // Grand total row
  const totalRow = rowKeys.length + 1
  for (let c = 0; c < rowHeaderColCount; c += 1) {
    cells[cellKey(totalRow, c)] = {
      value: c === 0 ? 'Grand Total' : '',
      kind: c === 0 ? 'text' : 'blank',
      style: TOTAL_STYLE,
    }
  }
  dataColumnSpecs.forEach((spec, idx) => {
    const vf = valueFields[spec.vfIndex]
    const recs =
      spec.cKey === null ? records : colTotals.get(spec.cKey) ?? []
    const nums = recs
      .map(rec => Number(rec.values.get(vf.columnIndex) ?? ''))
      .filter(Number.isFinite)
    const val = aggregateValues(nums, recs.length, vf.aggregate, grandSums[spec.vfIndex])
    cells[cellKey(totalRow, rowHeaderColCount + idx)] = {
      value: roundClean(val),
      kind: 'number',
      style: valueStyle(vf.aggregate, true),
    }
  })

  const totalCols = rowHeaderColCount + dataColumnSpecs.length
  const usedRange = `A1:${cellKey(totalRow, Math.max(0, totalCols - 1))}`

  return {
    id: targetMeta.id,
    name: targetMeta.name,
    rowCount: Math.max(DEFAULT_ROW_COUNT, totalRow + 10),
    columnCount: Math.max(DEFAULT_COLUMN_COUNT, totalCols + 4),
    cells,
    frozenRows: 1,
    protection: { lockedRanges: [usedRange] },
    pivot: refreshedDef,
  }
}

/**
 * Determine which columns should appear as interactive Slicers on a pivot sheet.
 * Uses explicit `def.slicerColumns` when present, otherwise auto-selects up to
 * 2 categorical (non-numeric) fields from the source table.
 */
export function resolvePivotSlicerColumns(
  source: WorkbookSheet,
  def: PivotDefinition,
  workbook?: FormulaWorkbook,
): number[] {
  const fields = inferPivotFields(source, def.sourceRange, workbook)
  const validCols = new Set(fields.map(f => f.columnIndex))
  if (def.slicerColumns !== undefined) {
    return def.slicerColumns.filter(col => validCols.has(col))
  }
  const categorical = fields.filter(f => !f.isNumeric && f.distinctCount > 0 && f.distinctCount <= 24)
  if (categorical.length > 0) {
    return categorical.slice(0, 2).map(f => f.columnIndex)
  }
  return def.rows.slice(0, 1).map(r => r.columnIndex).filter(col => validCols.has(col))
}

/**
 * Compute interactive Slicer groups with live cross-filtered match counts for each
 * distinct value chip.
 */
export function computePivotSlicerGroups(
  source: WorkbookSheet,
  def: PivotDefinition,
  workbook?: FormulaWorkbook,
  columnIndices?: number[],
): PivotSlicerGroup[] {
  const bounds = parseBounds(def.sourceRange)
  if (!bounds) return []
  const fields = inferPivotFields(source, def.sourceRange, workbook)
  const fieldByCol = new Map(fields.map(f => [f.columnIndex, f]))
  const targetCols = columnIndices ?? resolvePivotSlicerColumns(source, def, workbook)
  if (!targetCols.length) return []

  const allRecords = extractAllSourceRecords(source, bounds, workbook)

  return targetCols.flatMap(colIndex => {
    const field = fieldByCol.get(colIndex)
    if (!field) return []
    const distinctValues = new Set<string>()
    for (const rec of allRecords) {
      distinctValues.add(rec.values.get(colIndex) || '(Blank)')
    }
    const sortedValues = [...distinctValues].sort((a, b) =>
      a.localeCompare(b, undefined, { numeric: true }),
    )

    // Cross-filter: apply all OTHER active slicers to compute live match counts
    const peerRecords = allRecords.filter(rec =>
      matchesFilters(rec, def.filters, colIndex),
    )
    const counts = new Map<string, number>()
    for (const rec of peerRecords) {
      const val = rec.values.get(colIndex) || '(Blank)'
      counts.set(val, (counts.get(val) ?? 0) + 1)
    }

    const activeFilter = def.filters?.find(f => f.columnIndex === colIndex)
    const selectedSet = activeFilter
      ? new Set(activeFilter.selectedValues)
      : new Set(sortedValues)

    const options: PivotSlicerOption[] = sortedValues.map(value => ({
      value,
      matchCount: counts.get(value) ?? 0,
      selected: selectedSet.has(value),
    }))

    const selectedCount = options.filter(o => o.selected).length
    // Distinguish an absent filter from an active filter that happens to match
    // all remaining values after a source edit, so "All" stays enabled to clear it.
    const allSelected = !activeFilter

    return [
      {
        columnIndex: colIndex,
        label: field.label,
        options,
        allSelected,
        selectedCount,
        totalDistinct: options.length,
        availableRows: peerRecords.length,
      },
    ]
  })
}

/**
 * Toggle a single slicer value chip.
 * - When the slicer is currently unfiltered ("All"), clicking a chip isolates
 *   that value immediately in one click (standard BI slicer UX).
 * - Otherwise toggles the value in the multi-select set; if every distinct value
 *   ends up selected, normalizes by removing the filter entry ("All").
 */
export function togglePivotSlicerValue(
  def: PivotDefinition,
  field: PivotFieldRef,
  value: string,
  allDistinctValues: string[],
): PivotDefinition {
  const existingFilters = def.filters ?? []
  const current = existingFilters.find(f => f.columnIndex === field.columnIndex)

  let nextSelected: string[]
  if (!current) {
    // Transition from unfiltered "All" -> isolate clicked value
    nextSelected = [value]
  } else if (current.selectedValues.includes(value)) {
    nextSelected = current.selectedValues.filter(v => v !== value)
  } else {
    nextSelected = [...current.selectedValues, value]
  }

  const allSelected =
    allDistinctValues.length > 0 &&
    allDistinctValues.every(v => nextSelected.includes(v))

  const otherFilters = existingFilters.filter(
    f => f.columnIndex !== field.columnIndex,
  )
  const nextFilters = allSelected
    ? otherFilters
    : [
        ...otherFilters,
        {
          columnIndex: field.columnIndex,
          label: field.label,
          selectedValues: nextSelected,
        },
      ]

  return {
    ...def,
    filters: nextFilters.length ? nextFilters : undefined,
  }
}

/** Select all values for a slicer field (clears its active filter restriction). */
export function selectAllPivotSlicer(
  def: PivotDefinition,
  columnIndex: number,
): PivotDefinition {
  const nextFilters = (def.filters ?? []).filter(
    f => f.columnIndex !== columnIndex,
  )
  return {
    ...def,
    filters: nextFilters.length ? nextFilters : undefined,
  }
}

/** Clear all selected values for a slicer field (0 rows match until chips are picked). */
export function clearPivotSlicer(
  def: PivotDefinition,
  field: PivotFieldRef,
): PivotDefinition {
  const otherFilters = (def.filters ?? []).filter(
    f => f.columnIndex !== field.columnIndex,
  )
  return {
    ...def,
    filters: [
      ...otherFilters,
      {
        columnIndex: field.columnIndex,
        label: field.label,
        selectedValues: [],
      },
    ],
  }
}

/** Add or remove a column from the pivot's visible Slicer bar. */
export function togglePivotSlicerField(
  def: PivotDefinition,
  columnIndex: number,
  currentResolvedColumns: number[],
): PivotDefinition {
  const has = currentResolvedColumns.includes(columnIndex)
  const nextCols = has
    ? currentResolvedColumns.filter(c => c !== columnIndex)
    : [...currentResolvedColumns, columnIndex]
  // Also clear any active filter on a removed slicer so hidden filters don't confuse users
  const nextFilters = has
    ? (def.filters ?? []).filter(f => f.columnIndex !== columnIndex)
    : def.filters
  return {
    ...def,
    slicerColumns: nextCols,
    filters: nextFilters?.length ? nextFilters : undefined,
  }
}

/**
 * Click-through drill-down: maps any aggregated cell on a pivot sheet (regular
 * data cell, cross-tab row total, column total, or Grand Total) back to the exact
 * contributing source rows.
 */
export function resolvePivotCellDrillDown(
  source: WorkbookSheet,
  pivotSheet: WorkbookSheet,
  pivotCellKey: string,
  workbook?: FormulaWorkbook,
): PivotDrillDownResult | null {
  const def = pivotSheet.pivot
  if (!def || !isDedicatedPivotSheet(def)) return null
  // Do not show drill-down rows when the pivot is stale (e.g. Live Sync paused
  // and source edited), because current source rows would not match the displayed total.
  if (isPivotStale(pivotSheet, source, workbook)) return null
  const pos = parseCellKey(pivotCellKey)
  if (!pos) return null

  const model = buildPivotModel(source, def, workbook)
  if (!model) return null

  const {
    bounds,
    headers,
    columnIndices,
    valueFields,
    records,
    rowKeys,
    rowTupleMap,
    buckets,
    rowTotals,
    colTotals,
    grandSums,
    rowHeaderColCount,
    dataColumnSpecs,
  } = model

  // Must be on a data row (1..rowKeys.length) or the Grand Total row (rowKeys.length + 1)
  const totalRow = rowKeys.length + 1
  if (pos.row < 1 || pos.row > totalRow) return null
  // Must be in the aggregated value columns (not the row header columns)
  const specIdx = pos.column - rowHeaderColCount
  if (specIdx < 0 || specIdx >= dataColumnSpecs.length) return null

  const spec = dataColumnSpecs[specIdx]
  const vf = valueFields[spec.vfIndex]
  const isGrandTotalRow = pos.row === totalRow
  const isGrandTotalCol = spec.cKey === null

  let contributing: SourceRecord[]
  let rowLabel: string

  if (isGrandTotalRow) {
    rowLabel = 'Grand Total'
    contributing =
      spec.cKey === null ? records : colTotals.get(spec.cKey) ?? []
  } else {
    const rKey = rowKeys[pos.row - 1]
    if (rKey === undefined) return null
    rowLabel = (rowTupleMap.get(rKey) ?? ['']).join(' / ')
    contributing =
      spec.cKey === null
        ? rowTotals.get(rKey) ?? []
        : buckets.get(`${rKey}\u0002${spec.cKey}`) ?? []
  }

  const nums = contributing
    .map(rec => Number(rec.values.get(vf.columnIndex) ?? ''))
    .filter(Number.isFinite)
  const aggregatedVal = aggregateValues(
    nums,
    contributing.length,
    vf.aggregate,
    grandSums[spec.vfIndex],
  )

  const rows: PivotDrillDownRow[] = contributing.map(rec => {
    const cellsByCol: Record<number, string> = {}
    const values = columnIndices.map(col => {
      const v = rec.values.get(col) ?? ''
      cellsByCol[col] = v
      return v
    })
    const anchorCell = cellKey(rec.rowIndex, bounds.startColumn)
    const endCell = cellKey(rec.rowIndex, bounds.endColumn)
    return {
      rowIndex: rec.rowIndex,
      rowNumber: rec.rowIndex + 1,
      anchorCell,
      rowRange: `${anchorCell}:${endCell}`,
      values,
      cellsByCol,
    }
  })

  return {
    pivotCell: pivotCellKey.toUpperCase(),
    rowLabel,
    colLabel: spec.cLabel,
    valueLabel: `${aggLabel(vf.aggregate)} of ${vf.label}`,
    aggregate: vf.aggregate,
    aggregatedValue: roundClean(aggregatedVal),
    isGrandTotalRow,
    isGrandTotalCol,
    sourceSheetId: source.id,
    sourceSheetName: source.name,
    headers,
    columnIndices,
    rows,
  }
}

/**
 * Recompute all live reactive pivot sheets in a workbook whose source signature
 * is stale (including indirect cross-sheet formula changes and chained pivots,
 * with cycle protection). Respects `autoRefresh === false` (paused) and skips
 * in-place Analyze/imported pivots so surrounding cells are never overwritten.
 */
export function recomputeReactivePivotsInSheets(
  sheets: WorkbookSheet[],
  workbook: FormulaWorkbook,
  _changedSheetId?: string,
): { sheets: WorkbookSheet[]; updatedSheetIds: string[] } {
  const updatedSet = new Set<string>()
  let currentSheets = sheets
  let currentWorkbook: FormulaWorkbook = workbook
  const maxPasses = Math.max(1, Math.min(sheets.length, 16))

  for (let pass = 0; pass < maxPasses; pass += 1) {
    const byId = new Map(currentSheets.map(s => [s.id, s]))
    let passChanged = false

    const nextSheets = currentSheets.map(sheet => {
      const pivot = sheet.pivot
      if (!pivot || pivot.autoRefresh === false || !isDedicatedPivotSheet(pivot)) {
        return sheet
      }
      const source = byId.get(pivot.sourceSheetId)
      if (!source || source.id === sheet.id) return sheet
      if (!isPivotStale(sheet, source, currentWorkbook)) return sheet

      const recomputed = computePivotSheet(
        source,
        pivot,
        { id: sheet.id, name: sheet.name },
        currentWorkbook,
      )
      passChanged = true
      updatedSet.add(sheet.id)
      return {
        ...sheet,
        cells: recomputed.cells,
        rowCount: recomputed.rowCount,
        columnCount: recomputed.columnCount,
        frozenRows: recomputed.frozenRows,
        protection: recomputed.protection,
        pivot: recomputed.pivot,
      }
    })

    if (!passChanged) break
    currentSheets = nextSheets
    currentWorkbook = { ...currentWorkbook, sheets: currentSheets }
  }

  const updatedSheetIds = [...updatedSet]
  return {
    sheets: updatedSheetIds.length ? currentSheets : sheets,
    updatedSheetIds,
  }
}

/**
 * Recompute reactive pivot sheets inside a PureSheetsDocument when source cells change.
 * Returns the exact same document reference when no reactive pivot changed.
 */
export function recomputeDocumentPivots(
  document: PureSheetsDocument,
  changedSheetId?: string,
): { document: PureSheetsDocument; updatedSheetIds: string[] } {
  const { sheets, updatedSheetIds } = recomputeReactivePivotsInSheets(
    document.workbook.sheets,
    document.workbook,
    changedSheetId,
  )
  if (!updatedSheetIds.length) {
    return { document, updatedSheetIds }
  }
  return {
    document: {
      ...document,
      metadata: {
        ...document.metadata,
        updatedAt: new Date().toISOString(),
      },
      workbook: {
        ...document.workbook,
        sheets,
      },
    },
    updatedSheetIds,
  }
}

/**
 * Detach a reactive pivot sheet into a regular static sheet containing its
 * materialized cells. Only clears whole-sheet protection for dedicated pivot
 * sheets; in-place Analyze/imported pivots preserve unrelated sheet protection.
 */
export function detachPivotSheet(sheet: WorkbookSheet): WorkbookSheet {
  if (!sheet.pivot) return sheet
  const dedicated = isDedicatedPivotSheet(sheet.pivot)
  return {
    ...sheet,
    pivot: undefined,
    ...(dedicated ? { protection: undefined } : {}),
  }
}
