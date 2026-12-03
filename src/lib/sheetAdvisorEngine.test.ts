import { describe, expect, it, vi } from 'vitest'
import { createBlankWorkbook, lockRange, upsertCell } from './workbookModel'
import {
  assertLoopbackUrl,
  isCloudOllamaModel,
  LoopbackSecurityError,
  probeLocalOllama,
  requestLocalOllamaFormula,
} from './localOllamaClient'
import {
  analyzeCurrencyNumberNormalization,
  analyzeDateNormalization,
  analyzeDuplicateRows,
  analyzeSheetCleanup,
  analyzeWhitespaceCleanup,
  applySheetProposal,
  applyWorkbookProposal,
  buildDeterministicFormulaProposal,
  buildFormulaProposalWithLocalOllama,
  parseFormattedCurrencyOrNumber,
  parseNonIsoDateToIso,
  revertSheetProposal,
  revertWorkbookProposal,
} from './sheetAdvisorEngine'
import type { WorkbookSheet } from '../types'

function sheetFromMatrix(rows: string[][], name = 'Sheet 1'): WorkbookSheet {
  let sheet = createBlankWorkbook(name).workbook.sheets[0]
  rows.forEach((r, ri) => {
    r.forEach((v, ci) => {
      if (v !== '') {
        sheet = upsertCell(sheet, `${String.fromCharCode(65 + ci)}${ri + 1}`, v)
      }
    })
  })
  return sheet
}

describe('Loopback-only local Ollama security guard', () => {
  it('accepts 127.0.0.1, localhost, and [::1] endpoints', () => {
    expect(assertLoopbackUrl('http://127.0.0.1:11434').hostname).toBe('127.0.0.1')
    expect(assertLoopbackUrl('http://localhost:11434').hostname).toBe('localhost')
    expect(assertLoopbackUrl('http://[::1]:11434').hostname).toMatch(/^(\[::1\]|::1)$/)
  })

  it('throws LoopbackSecurityError on non-loopback hosts, bad protocols, or embedded credentials', () => {
    expect(() => assertLoopbackUrl('https://api.openai.com/v1')).toThrow(LoopbackSecurityError)
    expect(() => assertLoopbackUrl('http://192.168.1.50:11434')).toThrow(LoopbackSecurityError)
    expect(() => assertLoopbackUrl('http://user:pass@127.0.0.1:11434')).toThrow(LoopbackSecurityError)
    expect(() => assertLoopbackUrl('file:///etc/passwd')).toThrow(LoopbackSecurityError)
    expect(() => assertLoopbackUrl('not-a-url')).toThrow(LoopbackSecurityError)
  })

  it('rejects cloud-backed Ollama models and HTTP redirects', async () => {
    expect(isCloudOllamaModel('qwen3:cloud')).toBe(true)
    expect(isCloudOllamaModel('llama3-cloud')).toBe(true)
    expect(isCloudOllamaModel('gemma4', { remote_host: 'https://ollama.com' })).toBe(true)
    expect(isCloudOllamaModel('gemma4:latest')).toBe(false)

    await expect(
      requestLocalOllamaFormula(
        'sum column C',
        { sheetName: 'S1', targetCell: 'D2', columns: [], firstDataRow: 2, lastDataRow: 5 },
        { endpoint: 'http://127.0.0.1:11434', model: 'llama3:cloud' },
      ),
    ).rejects.toThrow(LoopbackSecurityError)

    const redirectFetch = vi.fn().mockResolvedValue({
      status: 302,
      ok: false,
      json: async () => ({}),
    }) as unknown as typeof fetch

    await expect(
      probeLocalOllama({ endpoint: 'http://127.0.0.1:11434', fetchImpl: redirectFetch }),
    ).rejects.toThrow(LoopbackSecurityError)
  })

  it('probes local Ollama models and falls back gracefully when Ollama is offline', async () => {
    const okFetch = vi.fn().mockResolvedValue({
      status: 200,
      ok: true,
      json: async () => ({
        models: [
          { name: 'cloud-model:cloud' },
          { name: 'gemma4:latest' },
          { name: 'qwen2.5:7b' },
        ],
      }),
    }) as unknown as typeof fetch

    const probe = await probeLocalOllama({ fetchImpl: okFetch })
    expect(probe.available).toBe(true)
    expect(probe.models).toEqual(['gemma4:latest', 'qwen2.5:7b'])
    expect(probe.preferredModel).toBe('gemma4:latest')

    const offlineFetch = vi.fn().mockRejectedValue(new Error('ECONNREFUSED')) as unknown as typeof fetch
    const offline = await probeLocalOllama({ fetchImpl: offlineFetch })
    expect(offline.available).toBe(false)
    expect(offline.models).toEqual([])
  })
})

describe('Natural-Language Formula Builder (Offline + Local Ollama)', () => {
  const teamSheet = sheetFromMatrix([
    ['Department', 'SKU', 'Revenue', 'Price'],
    ['Engineering', 'SKU-1', '1000', '49.99'],
    ['Sales', 'SKU-2', '2500', '99.50'],
    ['Engineering', 'SKU-3', '1500', '19.00'],
    ['Design', 'SKU-4', '800', '75.00'],
  ])

  it('builds SUMIF from "sum column C where column A is Engineering"', () => {
    const prop = buildDeterministicFormulaProposal(
      teamSheet,
      'sum column C where column A is Engineering',
      { targetCell: 'F2' },
    )
    expect(prop.formula).toBe('=SUMIF(A2:A5, "Engineering", C2:C5)')
    expect(prop.targetCell).toBe('F2')
    expect(prop.previewResult).toBe('2500')
    expect(prop.diffs).toHaveLength(1)
    expect(prop.diffs[0].cell).toBe('F2')
    expect(prop.diffs[0].after).toBe('=SUMIF(A2:A5, "Engineering", C2:C5)')
  })

  it('builds AVERAGE from "average of Revenue"', () => {
    const prop = buildDeterministicFormulaProposal(teamSheet, 'average of Revenue', {
      targetCell: 'F3',
    })
    expect(prop.formula).toBe('=AVERAGE(C2:C5)')
    expect(prop.previewResult).toBe('1450')
  })

  it('builds COUNTIF from "count rows where Department is Engineering"', () => {
    const prop = buildDeterministicFormulaProposal(
      teamSheet,
      'count rows where Department is Engineering',
      { targetCell: 'F4' },
    )
    expect(prop.formula).toBe('=COUNTIF(A2:A5, "Engineering")')
    expect(prop.previewResult).toBe('2')
  })

  it('builds VLOOKUP and INDEX/MATCH for lookup requests', () => {
    const vlookup = buildDeterministicFormulaProposal(teamSheet, 'lookup Price by SKU', {
      targetCell: 'F2',
    })
    expect(vlookup.formula).toBe('=VLOOKUP(B2, $B$2:$D$5, 3, FALSE)')

    // Left-lookup (Department is column A, left of SKU column B) uses INDEX/MATCH
    const leftLookup = buildDeterministicFormulaProposal(
      teamSheet,
      'lookup Department by SKU',
      { targetCell: 'F2' },
    )
    expect(leftLookup.formula).toBe('=INDEX($A$2:$A$5, MATCH(B2, $B$2:$B$5, 0))')
  })

  it('builds multi-row running total and percentage of total proposals', () => {
    const running = buildDeterministicFormulaProposal(
      teamSheet,
      'running total of Revenue',
      { targetCell: 'E2' },
    )
    expect(running.diffs.map(d => `${d.cell}:${d.after}`)).toEqual([
      'E2:=SUM($C$2:C2)',
      'E3:=SUM($C$2:C3)',
      'E4:=SUM($C$2:C4)',
      'E5:=SUM($C$2:C5)',
    ])

    const pct = buildDeterministicFormulaProposal(
      teamSheet,
      'percentage of total Revenue',
      { targetCell: 'E2' },
    )
    expect(pct.diffs[0].after).toBe('=C2/SUM($C$2:$C$5)')
    expect(pct.diffs[0].stylePatch).toEqual({ numberFormat: 'percent', decimals: 1 })
    expect(pct.diffs).toHaveLength(4)
  })

  it('enhances formula via loopback Ollama when running and falls back when offline, while blocking non-loopback', async () => {
    // Non-loopback throws LoopbackSecurityError
    await expect(
      buildFormulaProposalWithLocalOllama(teamSheet, 'sum Revenue', {
        useOllama: true,
        ollama: { endpoint: 'https://evil.example.com' },
      }),
    ).rejects.toThrow(LoopbackSecurityError)

    // Mock loopback Ollama response (verifies /api/tags first, then /api/generate)
    const mockFetch = vi.fn().mockImplementation(async (url: string) => {
      if (url.endsWith('/api/tags')) {
        return {
          status: 200,
          ok: true,
          json: async () => ({ models: [{ name: 'gemma4:latest' }] }),
        }
      }
      return {
        status: 200,
        ok: true,
        json: async () => ({
          response: JSON.stringify({
            formula: '=SUMIF(A2:A5, "Engineering", C2:C5)',
            explanation: 'Sums Engineering revenue across C2:C5.',
          }),
        }),
      }
    }) as unknown as typeof fetch

    const ollamaProp = await buildFormulaProposalWithLocalOllama(
      teamSheet,
      'total engineering revenue',
      {
        targetCell: 'F2',
        useOllama: true,
        ollama: { endpoint: 'http://127.0.0.1:11434', model: 'gemma4', fetchImpl: mockFetch },
      },
    )
    expect(ollamaProp.source).toBe('ollama-local')
    expect(ollamaProp.model).toBe('gemma4')
    expect(ollamaProp.formula).toBe('=SUMIF(A2:A5, "Engineering", C2:C5)')
    expect(ollamaProp.previewResult).toBe('2500')

    // Cloud-backed model metadata on the current endpoint throws LoopbackSecurityError
    const cloudMetaFetch = vi.fn().mockResolvedValue({
      status: 200,
      ok: true,
      json: async () => ({
        models: [{ name: 'gemma4:latest', remote_host: 'https://ollama.com' }],
      }),
    }) as unknown as typeof fetch
    await expect(
      buildFormulaProposalWithLocalOllama(teamSheet, 'sum Revenue', {
        targetCell: 'F2',
        useOllama: true,
        ollama: { endpoint: 'http://localhost:11434', model: 'gemma4', fetchImpl: cloudMetaFetch },
      }),
    ).rejects.toThrow(LoopbackSecurityError)

    // Offline fallback returns deterministic result
    const failFetch = vi.fn().mockRejectedValue(new Error('offline')) as unknown as typeof fetch
    const fallbackProp = await buildFormulaProposalWithLocalOllama(
      teamSheet,
      'average of Revenue',
      {
        targetCell: 'F2',
        useOllama: true,
        ollama: { endpoint: 'http://127.0.0.1:11434', model: 'gemma4', fetchImpl: failFetch },
      },
    )
    expect(fallbackProp.source).toBe('deterministic')
    expect(fallbackProp.formula).toBe('=AVERAGE(C2:C5)')
  })
})

describe('Sheet Cleanup Advisor (4 deterministic analyzers) + Reversible Apply/Revert', () => {
  it('detects and trims leading/trailing and collapsed internal whitespace, skipping formulas', () => {
    let sheet = sheetFromMatrix([
      ['Name', 'Formula'],
      ['  Acme   Corp  ', '=SUM(A1:A2)'],
      ['North\u00A0\u00A0Region', 'Clean'],
    ])
    const prop = analyzeWhitespaceCleanup(sheet)
    expect(prop).not.toBeNull()
    expect(prop!.diffs.map(d => `${d.cell}:${d.before}->${d.after}`)).toEqual([
      'A2:  Acme   Corp  ->Acme Corp',
      'A3:North\u00A0\u00A0Region->North Region',
    ])

    const { sheet: cleaned, appliedProposal } = applySheetProposal(sheet, prop!)
    expect(cleaned.cells.A2?.value).toBe('Acme Corp')
    expect(cleaned.cells.A3?.value).toBe('North Region')
    expect(cleaned.cells.B2?.value).toBe('=SUM(A1:A2)')

    const { sheet: reverted } = revertSheetProposal(cleaned, appliedProposal)
    expect(reverted.cells).toEqual(sheet.cells)
  })

  it('normalizes mixed date formats to ISO YYYY-MM-DD and skips invalid/already-ISO dates', () => {
    expect(parseNonIsoDateToIso('03/15/2026')).toBe('2026-03-15')
    expect(parseNonIsoDateToIso('15-Mar-2026')).toBe('2026-03-15')
    expect(parseNonIsoDateToIso('March 5, 2026')).toBe('2026-03-05')
    expect(parseNonIsoDateToIso('2026/03/05')).toBe('2026-03-05')
    expect(parseNonIsoDateToIso('2026-03-05')).toBeNull()
    expect(parseNonIsoDateToIso('02/30/2026')).toBeNull()

    const sheet = sheetFromMatrix([
      ['Date'],
      ['03/15/2026'],
      ['15-Mar-2026'],
      ['2026-03-15'],
    ])
    const prop = analyzeDateNormalization(sheet)
    expect(prop).not.toBeNull()
    expect(prop!.diffs).toHaveLength(2)
    expect(prop!.diffs.map(d => d.after)).toEqual(['2026-03-15', '2026-03-15'])

    const { sheet: applied, appliedProposal } = applySheetProposal(sheet, prop!)
    expect(applied.cells.A2?.value).toBe('2026-03-15')
    expect(applied.cells.A2?.style?.numberFormat).toBe('date')
    const { sheet: reverted } = revertSheetProposal(applied, appliedProposal)
    expect(reverted.cells).toEqual(sheet.cells)
  })

  it('normalizes currency and formatted numbers with exact format hints and reverts cleanly', () => {
    expect(parseFormattedCurrencyOrNumber('$1,250.50')).toEqual({
      numericString: '1250.5',
      currencySymbol: '$',
      formatHint: 'currency',
    })
    expect(parseFormattedCurrencyOrNumber('EUR 420')).toEqual({
      numericString: '420',
      currencySymbol: '€',
      formatHint: 'currency',
    })
    expect(parseFormattedCurrencyOrNumber('($500.00)')).toEqual({
      numericString: '-500',
      currencySymbol: '$',
      formatHint: 'currency',
    })
    expect(parseFormattedCurrencyOrNumber('1,450')).toEqual({
      numericString: '1450',
      currencySymbol: undefined,
      formatHint: 'number',
    })
    expect(parseFormattedCurrencyOrNumber('420')).toBeNull()

    const sheet = sheetFromMatrix([
      ['Amount'],
      ['$1,250.50'],
      ['EUR 420'],
      ['($500.00)'],
      ['1,450'],
      ['420'],
    ])
    const prop = analyzeCurrencyNumberNormalization(sheet)
    expect(prop).not.toBeNull()
    expect(prop!.diffs).toHaveLength(4)

    const { sheet: applied, appliedProposal } = applySheetProposal(sheet, prop!)
    expect(applied.cells.A2?.value).toBe('1250.5')
    expect(applied.cells.A2?.kind).toBe('number')
    expect(applied.cells.A2?.style).toMatchObject({
      numberFormat: 'currency',
      currencySymbol: '$',
    })
    expect(applied.cells.A3?.value).toBe('420')
    expect(applied.cells.A3?.style).toMatchObject({
      numberFormat: 'currency',
      currencySymbol: '€',
    })
    expect(applied.cells.A4?.value).toBe('-500')
    expect(applied.cells.A5?.value).toBe('1450')
    expect(applied.cells.A5?.style).toMatchObject({ numberFormat: 'number' })

    const { sheet: reverted } = revertSheetProposal(applied, appliedProposal)
    expect(reverted.cells).toEqual(sheet.cells)
  })

  it('highlights exact and key duplicate rows, removes duplicates on apply, and restores exact state on revert', () => {
    const sheet = sheetFromMatrix([
      ['Order ID', 'Customer', 'Total'],
      ['ORD-100', 'Alice', '250'],
      ['ORD-101', 'Bob', '400'],
      ['ORD-100', 'Alice', '250'], // exact duplicate of row 2 (row 4)
      ['ORD-101', 'Bob Updated', '450'], // key duplicate of row 3 (row 5)
      ['ORD-102', 'Cara', '120'],
    ])
    const prop = analyzeDuplicateRows(sheet)
    expect(prop).not.toBeNull()
    expect(prop!.duplicateRowNumbers).toEqual([4, 5])
    expect(prop!.duplicateGroups).toEqual([
      expect.objectContaining({
        kind: 'exact',
        primaryRowNumber: 2,
        duplicateRowNumbers: [4],
      }),
      expect.objectContaining({
        kind: 'key',
        primaryRowNumber: 3,
        duplicateRowNumbers: [5],
      }),
    ])
    expect(prop!.removedRowIndices).toEqual([3]) // removes exact duplicate row 4 (0-based 3)

    const { sheet: deduped, appliedProposal, appliedCount } = applySheetProposal(sheet, prop!)
    expect(appliedCount).toBe(1)
    expect(deduped.cells.A4?.value).toBe('ORD-101')
    expect(deduped.cells.B4?.value).toBe('Bob Updated')
    expect(deduped.cells.A5?.value).toBe('ORD-102')
    expect(deduped.cells.A6).toBeUndefined()

    const { sheet: reverted } = revertSheetProposal(deduped, appliedProposal)
    expect(reverted.cells).toEqual(sheet.cells)
  })

  it('runs all 4 cleanup analyzers together and respects locked ranges', () => {
    let sheet = sheetFromMatrix([
      ['SKU', 'Date', 'Amount'],
      ['  SKU-1  ', '03/15/2026', '$1,250.50'],
      ['  SKU-1  ', '03/15/2026', '$1,250.50'],
    ])
    const proposals = analyzeSheetCleanup(sheet)
    expect(proposals.map(p => p.kind)).toEqual([
      'trim-whitespace',
      'normalize-dates',
      'normalize-numbers',
      'deduplicate-rows',
    ])

    // Lock A2 -> apply skips A2 and reports it cleanly
    sheet = lockRange(sheet, 'A2:A2')
    const ws = proposals.find(p => p.kind === 'trim-whitespace')!
    const res = applySheetProposal(sheet, ws)
    expect(res.skippedLockedCells).toEqual(['A2'])
    expect(res.appliedCount).toBe(1) // A3 still cleaned
    expect(res.sheet.cells.A2?.value).toBe('  SKU-1  ')
    expect(res.sheet.cells.A3?.value).toBe('SKU-1')

    const { sheet: reverted } = revertSheetProposal(res.sheet, res.appliedProposal)
    expect(reverted.cells).toEqual(sheet.cells)
  })

  it('guards against sparse-sheet blowups, case/formula false duplicates, key-only deletion, shifted-row locks, stale apply, and post-apply revert conflicts', () => {
    // 1. Sparse worksheet (A1:B3 + distant note in XFD10000) scans instantaneously
    let sparse = sheetFromMatrix([
      ['Name', 'Amount'],
      ['  Alpha  ', '$100.00'],
      ['Beta', '200'],
    ])
    sparse = upsertCell(sparse, 'XFD10000', 'stray note')
    const sparseProposals = analyzeSheetCleanup(sparse)
    expect(sparseProposals.some(p => p.kind === 'trim-whitespace')).toBe(true)

    // 2. Key-only collisions (distinct line items sharing Order ID) are reviewOnly and NEVER auto-deleted
    const keyOnly = sheetFromMatrix([
      ['Order ID', 'Item', 'Qty'],
      ['ORD-1', 'Widget', '2'],
      ['ORD-1', 'Gadget', '5'],
    ])
    const keyProp = analyzeDuplicateRows(keyOnly)
    expect(keyProp).not.toBeNull()
    expect(keyProp!.reviewOnly).toBe(true)
    expect(keyProp!.removedRowIndices).toEqual([])
    expect(applySheetProposal(keyOnly, keyProp!).appliedCount).toBe(0)

    // 3. Case-sensitive IDs and formulas with equal computed results are NOT treated as exact duplicates
    const caseAndFormula = sheetFromMatrix([
      ['Code', 'Val'],
      ['abc', '100'],
      ['ABC', '100'],
      ['abc', '=50+50'],
    ])
    const cfRes = analyzeDuplicateRows(caseAndFormula)
    expect(cfRes?.removedRowIndices ?? []).toEqual([])
    expect(cfRes?.reviewOnly).toBe(true)
    expect(cfRes?.duplicateRowNumbers).toEqual([4]) // Row 3 ('ABC') is distinct; Row 4 is review-only key collision

    // 4. Structural dedupe shifts formula references on surviving rows AND respects locks on shifted rows
    const withFormula = sheetFromMatrix([
      ['Item', 'Qty', 'Price', 'Total'],
      ['Pen', '2', '5', '=B2*C2'],
      ['Pen', '2', '5', '=B2*C2'], // exact dup row 3
      ['Book', '3', '10', '=B4*C4'], // row 4 shifts to row 3 -> formula becomes =B3*C3
    ])
    const dupProp = analyzeDuplicateRows(withFormula)!
    expect(dupProp.removedRowIndices).toEqual([2])
    // Locking row 4 (shifted row) blocks deduplication cleanly
    const lockedBelow = lockRange(withFormula, 'A4:A4')
    const lockedDupProp = analyzeDuplicateRows(lockedBelow)!
    const blocked = applySheetProposal(lockedBelow, lockedDupProp)
    expect(blocked.appliedCount).toBe(0)
    expect(blocked.skippedLockedCells.length).toBeGreaterThan(0)

    // Applying unlocked structural dedupe shifts row 4 formula to =B3*C3
    const { sheet: deduped, appliedProposal: appliedDup } = applySheetProposal(
      withFormula,
      dupProp,
    )
    expect(deduped.cells.A3?.value).toBe('Book')
    expect(deduped.cells.D3?.value).toBe('=B3*C3')

    // Editing after apply blocks full-sheet Revert so later user edits are preserved
    const editedAfter = upsertCell(deduped, 'A3', 'Notebook')
    const blockedRevert = revertSheetProposal(editedAfter, appliedDup)
    expect(blockedRevert.revertedCount).toBe(0)
    expect(blockedRevert.conflictReason).toBeTruthy()
    expect(blockedRevert.sheet.cells.A3?.value).toBe('Notebook')

    // Unmodified post-apply state reverts cleanly back to exact original sheet
    const cleanRevert = revertSheetProposal(deduped, appliedDup)
    expect(cleanRevert.revertedCount).toBe(1)
    expect(cleanRevert.sheet.cells).toEqual(withFormula.cells)

    // 5. Stale preview detection & single-cell target-row percentage formula
    const pctTargetRow = buildDeterministicFormulaProposal(
      withFormula,
      'percentage of total Price',
      { targetCell: 'E4' },
    )
    expect(pctTargetRow.formula).toBe('=C4/SUM($C$2:$C$4)')

    const mutatedBeforeApply = upsertCell(withFormula, 'E4', 'Manual Value')
    const staleRes = applySheetProposal(mutatedBeforeApply, pctTargetRow)
    expect(staleRes.appliedCount).toBe(0)
    expect(staleRes.staleReason).toContain('E4')

    // 6. Row-level IF uses destination row when inside data range
    const ifProp = buildDeterministicFormulaProposal(
      withFormula,
      'if Price > 8 then High else Low',
      { targetCell: 'E4' },
    )
    expect(ifProp.formula).toBe('=IF(C4>8, "High", "Low")')

    // 7. Cell revert preserves later unrelated formatting (e.g. bold) and subsequent sheet growth
    const fmtSheet = sheetFromMatrix([['Amount'], ['$100.00']])
    const numProp = analyzeCurrencyNumberNormalization(fmtSheet)!
    const appliedNum = applySheetProposal(fmtSheet, numProp)
    const userBoldedAndGrown: WorkbookSheet = {
      ...appliedNum.sheet,
      rowCount: appliedNum.sheet.rowCount + 20,
      cells: {
        ...appliedNum.sheet.cells,
        A2: {
          ...appliedNum.sheet.cells.A2!,
          style: { ...appliedNum.sheet.cells.A2!.style, bold: true },
        },
      },
    }
    const revNum = revertSheetProposal(userBoldedAndGrown, appliedNum.appliedProposal)
    expect(revNum.revertedCount).toBe(1)
    expect(revNum.sheet.cells.A2?.value).toBe('$100.00')
    expect(revNum.sheet.cells.A2?.style?.bold).toBe(true)
    expect(revNum.sheet.rowCount).toBe(userBoldedAndGrown.rowCount)

    // 8. Workbook-aware dedupe shifts cross-sheet formulas and named ranges, and reverts cleanly
    const dataSheet = { ...withFormula, id: 'data-sheet', name: 'Data' }
    const summarySheet = {
      ...upsertCell(createBlankWorkbook('Summary').workbook.sheets[0], 'A1', '=Data!D4'),
      id: 'summary-sheet',
      name: 'Summary',
    }
    const wbDoc = {
      ...createBlankWorkbook('CrossSheet'),
      workbook: {
        activeSheetId: 'data-sheet',
        sheets: [dataSheet, summarySheet],
        namedRanges: [{ id: 'nr-1', name: 'AllPrices', sheetId: 'data-sheet', range: 'C2:C4' }],
      },
    }
    const wbDup = analyzeDuplicateRows(dataSheet)!
    const wbApplied = applyWorkbookProposal(wbDoc, wbDup)
    expect(wbApplied.appliedCount).toBe(1)
    expect(wbApplied.document.workbook.sheets[1].cells.A1?.value).toBe('=Data!D3')
    expect(wbApplied.document.workbook.namedRanges?.[0].range).toBe('C2:C3')

    const wbReverted = revertWorkbookProposal(wbApplied.document, wbApplied.appliedProposal)
    expect(wbReverted.revertedCount).toBe(1)
    expect(wbReverted.document.workbook.sheets[1].cells.A1?.value).toBe('=Data!D4')
    expect(wbReverted.document.workbook.namedRanges?.[0].range).toBe('C2:C4')
  })
})
