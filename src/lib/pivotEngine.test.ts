import { describe, expect, it } from 'vitest'
import { createBlankWorkbook, upsertCell } from './workbookModel'
import {
  clearPivotSlicer,
  computePivotSheet,
  computePivotSlicerGroups,
  detachPivotSheet,
  inferPivotFields,
  isPivotStale,
  recomputeDocumentPivots,
  resolvePivotCellDrillDown,
  resolvePivotSlicerColumns,
  selectAllPivotSlicer,
  togglePivotSlicerField,
  togglePivotSlicerValue,
} from './pivotEngine'
import { normalizePivotDefinition } from './sheetMetadataNormalize'
import type { PivotAggregate, PivotDefinition, PureSheetsDocument, WorkbookSheet } from '../types'

function buildSalesDoc(): { doc: PureSheetsDocument; source: WorkbookSheet } {
  const doc = createBlankWorkbook('Regional Sales')
  let source = doc.workbook.sheets[0]
  const rows = [
    ['Region', 'Quarter', 'Category', 'Revenue'],
    ['North', 'Q1', 'Hardware', '100'],
    ['North', 'Q2', 'Software', '150'],
    ['North', 'Q1', 'Software', '50'],
    ['South', 'Q1', 'Hardware', '200'],
    ['South', 'Q2', 'Hardware', '300'],
    ['West', 'Q2', 'Software', '400'],
  ]
  rows.forEach((r, ri) => {
    r.forEach((v, ci) => {
      source = upsertCell(source, `${String.fromCharCode(65 + ci)}${ri + 1}`, v)
    })
  })
  return {
    source,
    doc: {
      ...doc,
      workbook: {
        ...doc.workbook,
        sheets: [source],
      },
    },
  }
}

describe('Live Reactive Pivot Engine (Phase 12)', () => {
  it('supports all aggregations (sum, count, avg, min, max, percent-of-total)', () => {
    const { source } = buildSalesDoc()
    const aggregates: PivotAggregate[] = [
      'sum',
      'count',
      'avg',
      'min',
      'max',
      'percent-of-total',
    ]

    const def: PivotDefinition = {
      id: 'piv-aggs',
      sourceSheetId: source.id,
      sourceRange: 'A1:D7',
      rows: [{ columnIndex: 0, label: 'Region' }],
      columns: [],
      values: aggregates.map(aggregate => ({
        columnIndex: 3,
        label: 'Revenue',
        aggregate,
      })),
      autoRefresh: true,
      refreshedAt: new Date().toISOString(),
    }

    const pivot = computePivotSheet(source, def, { id: 'p1', name: 'Pivot' })

    // North has 100, 150, 50 => sum=300, count=3, avg=100, min=50, max=150, %total=300/1200=0.25
    expect(pivot.cells.A2?.value).toBe('North')
    expect(pivot.cells.B2?.value).toBe('300')
    expect(pivot.cells.C2?.value).toBe('3')
    expect(pivot.cells.D2?.value).toBe('100')
    expect(pivot.cells.E2?.value).toBe('50')
    expect(pivot.cells.F2?.value).toBe('150')
    expect(pivot.cells.G2?.value).toBe('0.25')

    // South has 200, 300 => sum=500, count=2, avg=250, min=200, max=300
    expect(pivot.cells.A3?.value).toBe('South')
    expect(pivot.cells.B3?.value).toBe('500')
    expect(pivot.cells.C3?.value).toBe('2')
    expect(pivot.cells.D3?.value).toBe('250')
    expect(pivot.cells.E3?.value).toBe('200')
    expect(pivot.cells.F3?.value).toBe('300')

    // Grand Total row (row 5): sum=1200, count=6, avg=200, min=50, max=400, %total=1
    expect(pivot.cells.A5?.value).toBe('Grand Total')
    expect(pivot.cells.B5?.value).toBe('1200')
    expect(pivot.cells.C5?.value).toBe('6')
    expect(pivot.cells.D5?.value).toBe('200')
    expect(pivot.cells.E5?.value).toBe('50')
    expect(pivot.cells.F5?.value).toBe('400')
    expect(pivot.cells.G5?.value).toBe('1')
  })

  it('recomputes reactive pivots automatically when source cells change, and skips paused pivots', () => {
    const { doc, source } = buildSalesDoc()

    const liveDef: PivotDefinition = {
      id: 'piv-live',
      sourceSheetId: source.id,
      sourceRange: 'A1:D7',
      rows: [{ columnIndex: 0, label: 'Region' }],
      columns: [],
      values: [{ columnIndex: 3, label: 'Revenue', aggregate: 'sum' }],
      autoRefresh: true,
      refreshedAt: new Date().toISOString(),
    }
    const pausedDef: PivotDefinition = {
      ...liveDef,
      id: 'piv-paused',
      autoRefresh: false,
    }

    const livePivot = computePivotSheet(source, liveDef, { id: 'p-live', name: 'Live Pivot' })
    const pausedPivot = computePivotSheet(source, pausedDef, { id: 'p-paused', name: 'Paused Pivot' })

    // Edit North Q1 Revenue from 100 -> 600 (+500)
    const editedSource = upsertCell(source, 'D2', '600')
    const editedDoc: PureSheetsDocument = {
      ...doc,
      workbook: {
        ...doc.workbook,
        sheets: [editedSource, livePivot, pausedPivot],
      },
    }

    const { document: synced, updatedSheetIds } = recomputeDocumentPivots(editedDoc, source.id)
    expect(updatedSheetIds).toEqual(['p-live'])

    const updatedLive = synced.workbook.sheets.find(s => s.id === 'p-live')!
    const untouchedPaused = synced.workbook.sheets.find(s => s.id === 'p-paused')!

    // Live pivot updated immediately: North 300 -> 800, Grand Total 1200 -> 1700
    expect(updatedLive.cells.B2?.value).toBe('800')
    expect(updatedLive.cells.B5?.value).toBe('1700')
    expect(isPivotStale(updatedLive, editedSource)).toBe(false)

    // Paused pivot stayed at old values and reports stale
    expect(untouchedPaused.cells.B2?.value).toBe('300')
    expect(isPivotStale(untouchedPaused, editedSource)).toBe(true)

    // Running recompute again is a fast no-op
    const secondPass = recomputeDocumentPivots(synced, source.id)
    expect(secondPass.updatedSheetIds).toEqual([])
    expect(secondPass.document).toBe(synced)
  })

  it('computes multi-slicer cross-filtered match counts and supports toggle, All, Clear, and field removal', () => {
    const { source } = buildSalesDoc()
    let def: PivotDefinition = {
      id: 'piv-slicers',
      sourceSheetId: source.id,
      sourceRange: 'A1:D7',
      rows: [{ columnIndex: 0, label: 'Region' }],
      columns: [{ columnIndex: 1, label: 'Quarter' }],
      values: [{ columnIndex: 3, label: 'Revenue', aggregate: 'sum' }],
      slicerColumns: [0, 2], // Region & Category
      autoRefresh: true,
      refreshedAt: new Date().toISOString(),
    }

    // Initial unfiltered slicers
    let groups = computePivotSlicerGroups(source, def)
    expect(groups).toHaveLength(2)
    expect(groups[0].label).toBe('Region')
    expect(groups[0].allSelected).toBe(true)
    expect(groups[0].options).toEqual([
      { value: 'North', matchCount: 3, selected: true },
      { value: 'South', matchCount: 2, selected: true },
      { value: 'West', matchCount: 1, selected: true },
    ])
    expect(groups[1].label).toBe('Category')
    expect(groups[1].options).toEqual([
      { value: 'Hardware', matchCount: 3, selected: true },
      { value: 'Software', matchCount: 3, selected: true },
    ])

    // Click 'Software' chip on Category -> isolates Software
    def = togglePivotSlicerValue(
      def,
      { columnIndex: 2, label: 'Category' },
      'Software',
      ['Hardware', 'Software'],
    )
    groups = computePivotSlicerGroups(source, def)
    // Region slicer shows cross-filtered counts under Category=Software: North=2, South=0, West=1
    expect(groups[0].options).toEqual([
      { value: 'North', matchCount: 2, selected: true },
      { value: 'South', matchCount: 0, selected: true },
      { value: 'West', matchCount: 1, selected: true },
    ])
    // Category slicer still shows its own unfiltered peer counts (3 Hardware, 3 Software)
    expect(groups[1].allSelected).toBe(false)
    expect(groups[1].selectedCount).toBe(1)

    const filteredPivot = computePivotSheet(source, def, { id: 'p-f', name: 'Filtered' })
    // Software rows: North Q2=150, North Q1=50, West Q2=400 => Grand Total = 600
    expect(filteredPivot.cells.A2?.value).toBe('North')
    expect(filteredPivot.cells.B2?.value).toBe('50') // Q1
    expect(filteredPivot.cells.C2?.value).toBe('150') // Q2
    expect(filteredPivot.cells.D2?.value).toBe('200') // Row total
    expect(filteredPivot.cells.A3?.value).toBe('West')
    expect(filteredPivot.cells.C3?.value).toBe('400')
    expect(filteredPivot.cells.D4?.value).toBe('600')

    // Multi-select: also add 'North' on Region, then add 'West'
    def = togglePivotSlicerValue(
      def,
      { columnIndex: 0, label: 'Region' },
      'North',
      ['North', 'South', 'West'],
    )
    const northSoftware = computePivotSheet(source, def, { id: 'p-ns', name: 'NS' })
    expect(northSoftware.cells.D3?.value).toBe('200') // Grand total = 200

    // Clear Region slicer -> 0 matching rows, clean structure
    def = clearPivotSlicer(def, { columnIndex: 0, label: 'Region' })
    const cleared = computePivotSheet(source, def, { id: 'p-clr', name: 'Cleared' })
    expect(cleared.cells.A2?.value).toBe('Grand Total')
    expect(cleared.cells.B2?.value).toBe('0')

    // Click "All" on Region -> restores all regions under Software
    def = selectAllPivotSlicer(def, 0)
    expect(def.filters?.map(f => f.columnIndex)).toEqual([2])

    // Removing Category slicer field also removes its filter
    def = togglePivotSlicerField(def, 2, [0, 2])
    expect(def.slicerColumns).toEqual([0])
    expect(def.filters).toBeUndefined()
  })

  it('auto-selects categorical slicer columns when slicerColumns is omitted', () => {
    const { source } = buildSalesDoc()
    const def: PivotDefinition = {
      id: 'piv-auto',
      sourceSheetId: source.id,
      sourceRange: 'A1:D7',
      rows: [{ columnIndex: 0, label: 'Region' }],
      columns: [],
      values: [{ columnIndex: 3, label: 'Revenue', aggregate: 'sum' }],
      refreshedAt: new Date().toISOString(),
    }
    const fields = inferPivotFields(source, 'A1:D7')
    expect(fields.map(f => f.label)).toEqual(['Region', 'Quarter', 'Category', 'Revenue'])
    expect(resolvePivotSlicerColumns(source, def)).toEqual([0, 1])
  })

  it('maps clicked pivot data, row-total, column-total, and Grand Total cells to exact source rows', () => {
    const { source } = buildSalesDoc()
    const def: PivotDefinition = {
      id: 'piv-drill',
      sourceSheetId: source.id,
      sourceRange: 'A1:D7',
      rows: [{ columnIndex: 0, label: 'Region' }],
      columns: [{ columnIndex: 1, label: 'Quarter' }],
      values: [{ columnIndex: 3, label: 'Revenue', aggregate: 'sum' }],
      refreshedAt: new Date().toISOString(),
    }
    const pivot = computePivotSheet(source, def, { id: 'p-drill', name: 'Pivot' })

    // Header and row-label cells return null
    expect(resolvePivotCellDrillDown(source, pivot, 'A1')).toBeNull()
    expect(resolvePivotCellDrillDown(source, pivot, 'B1')).toBeNull()
    expect(resolvePivotCellDrillDown(source, pivot, 'A2')).toBeNull()

    // B2 = North · Q1 => rows 2 (A2:D2, 100) and 4 (A4:D4, 50)
    const northQ1 = resolvePivotCellDrillDown(source, pivot, 'B2')
    expect(northQ1).not.toBeNull()
    expect(northQ1!.rowLabel).toBe('North')
    expect(northQ1!.colLabel).toBe('Q1')
    expect(northQ1!.aggregatedValue).toBe('150')
    expect(northQ1!.rows.map(r => r.rowNumber)).toEqual([2, 4])
    expect(northQ1!.rows.map(r => r.anchorCell)).toEqual(['A2', 'A4'])
    expect(northQ1!.rows.map(r => r.rowRange)).toEqual(['A2:D2', 'A4:D4'])
    expect(northQ1!.rows[0].values).toEqual(['North', 'Q1', 'Hardware', '100'])

    // D2 = North · Total => rows 2, 3, 4 (sum 300)
    const northTotal = resolvePivotCellDrillDown(source, pivot, 'D2')
    expect(northTotal!.isGrandTotalCol).toBe(true)
    expect(northTotal!.isGrandTotalRow).toBe(false)
    expect(northTotal!.aggregatedValue).toBe('300')
    expect(northTotal!.rows.map(r => r.rowNumber)).toEqual([2, 3, 4])

    // B5 = Grand Total · Q1 => rows 2, 4, 5 (sum 350)
    const q1Total = resolvePivotCellDrillDown(source, pivot, 'B5')
    expect(q1Total!.isGrandTotalRow).toBe(true)
    expect(q1Total!.colLabel).toBe('Q1')
    expect(q1Total!.aggregatedValue).toBe('350')
    expect(q1Total!.rows.map(r => r.rowNumber)).toEqual([2, 4, 5])

    // D5 = Grand Total · Total => all 6 data rows (rows 2..7, sum 1200)
    const grandTotal = resolvePivotCellDrillDown(source, pivot, 'D5')
    expect(grandTotal!.isGrandTotalRow).toBe(true)
    expect(grandTotal!.isGrandTotalCol).toBe(true)
    expect(grandTotal!.aggregatedValue).toBe('1200')
    expect(grandTotal!.rows.map(r => r.rowNumber)).toEqual([2, 3, 4, 5, 6, 7])
  })

  it('detaches a pivot sheet into an editable static sheet and preserves metadata normalization', () => {
    const { source } = buildSalesDoc()
    const def: PivotDefinition = {
      id: 'piv-detach',
      sourceSheetId: source.id,
      sourceRange: 'A1:D7',
      rows: [{ columnIndex: 0, label: 'Region' }],
      columns: [],
      values: [{ columnIndex: 3, label: 'Revenue', aggregate: 'sum' }],
      slicerColumns: [0, 2],
      autoRefresh: false,
      refreshedAt: new Date().toISOString(),
    }

    const normalized = normalizePivotDefinition(def)
    expect(normalized?.slicerColumns).toEqual([0, 2])
    expect(normalized?.autoRefresh).toBe(false)

    const pivot = computePivotSheet(source, def, { id: 'p-det', name: 'Pivot' })
    expect(pivot.pivot).toBeDefined()
    expect(pivot.protection?.lockedRanges?.length).toBe(1)

    const detached = detachPivotSheet(pivot)
    expect(detached.pivot).toBeUndefined()
    expect(detached.protection).toBeUndefined()
    expect(detached.cells.B2?.value).toBe('300')
  })

  it('skips in-place Analyze pivots during live refresh, hides drill-down when stale, and preserves empty slicerColumns', () => {
    const { doc, source } = buildSalesDoc()

    // Explicitly empty slicerColumns array survives normalization
    const emptySlicersNorm = normalizePivotDefinition({
      id: 'piv-empty-slicers',
      sourceSheetId: source.id,
      sourceRange: 'A1:D7',
      rows: [{ columnIndex: 0, label: 'Region' }],
      columns: [],
      values: [{ columnIndex: 3, label: 'Revenue', aggregate: 'sum' }],
      slicerColumns: [],
      refreshedAt: new Date().toISOString(),
    })
    expect(emptySlicersNorm?.slicerColumns).toEqual([])
    expect(resolvePivotSlicerColumns(source, emptySlicersNorm!)).toEqual([])

    // In-place Analyze pivot (has `output` set) is NOT overwritten by live refresh
    const inPlaceDef: PivotDefinition = {
      id: 'piv-inplace',
      sourceSheetId: source.id,
      sourceRange: 'A1:D7',
      rows: [{ columnIndex: 0, label: 'Region' }],
      columns: [],
      values: [{ columnIndex: 3, label: 'Revenue', aggregate: 'sum' }],
      output: 'F1',
      outputRows: 4,
      outputColumns: 2,
      autoRefresh: true,
      refreshedAt: new Date().toISOString(),
      sourceSignature: 'stale-sig',
    }
    const inPlaceSheet: WorkbookSheet = {
      ...upsertCell(createBlankWorkbook('InPlace').workbook.sheets[0], 'A1', 'Keep Me'),
      id: 's-inplace',
      pivot: inPlaceDef,
    }
    const editedSource = upsertCell(source, 'D2', '999')
    const synced = recomputeDocumentPivots(
      { ...doc, workbook: { ...doc.workbook, sheets: [editedSource, inPlaceSheet] } },
      source.id,
    )
    expect(synced.updatedSheetIds).toEqual([])
    expect(synced.document.workbook.sheets[1].cells.A1?.value).toBe('Keep Me')

    // Stale paused dedicated pivot hides drill-down until refreshed
    const pausedDef: PivotDefinition = {
      id: 'piv-stale-dd',
      sourceSheetId: source.id,
      sourceRange: 'A1:D7',
      rows: [{ columnIndex: 0, label: 'Region' }],
      columns: [],
      values: [{ columnIndex: 3, label: 'Revenue', aggregate: 'sum' }],
      autoRefresh: false,
      refreshedAt: new Date().toISOString(),
    }
    const pausedPivot = computePivotSheet(source, pausedDef, { id: 'p-dd', name: 'Pivot' })
    expect(resolvePivotCellDrillDown(source, pausedPivot, 'B2')).not.toBeNull()
    expect(resolvePivotCellDrillDown(editedSource, pausedPivot, 'B2')).toBeNull()
  })
})
