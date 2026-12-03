// @vitest-environment happy-dom
import { act } from 'react'
import type React from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { PureSheetsShell } from './PureSheetsShell'
import { createBlankWorkbook, upsertCell } from '../lib/workbookModel'
import type { PureSheetsDocument } from '../types'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

vi.mock('./UniverSpreadsheetSurface', () => ({
  UniverSpreadsheetSurface: () => null,
}))
vi.mock('../hooks/useSheetsAgentTools', () => ({
  useSheetsAgentTools: () => undefined,
}))
vi.mock('../hooks/useCompactInRoom', () => ({
  useCompactInRoom: () => false,
}))
vi.mock('@purescience/platform-ui/bridge/documents.mjs', () => ({
  createPlatformDraft: vi.fn(async () => ({ path: '/workspace/PureDrafts/Test.sheets' })),
  autosavePlatformDocument: vi.fn(async () => ({ savedAt: '2026-12-02T12:00:00.000Z' })),
  promotePlatformDocument: vi.fn(async () => ({ path: '/workspace/Test.sheets' })),
  renamePlatformDocument: vi.fn(async () => ({ path: '/workspace/Test.sheets' })),
  duplicatePlatformDocument: vi.fn(async () => ({ path: '/workspace/copy.sheets' })),
  listPlatformDocumentsByType: vi.fn(async () => []),
  listPlatformRecentDocuments: vi.fn(async () => []),
  onPlatformDocumentsChanged: vi.fn(() => () => undefined),
  touchPlatformRecentDocument: vi.fn(async () => undefined),
  suggestPlatformDocumentLocation: vi.fn(async () => ({ dir: '/workspace' })),
}))
vi.mock('@purescience/platform-ui/bridge/workspace', () => ({
  updateCurrentWorkspaceTab: vi.fn(async () => ({ updated: true })),
}))
vi.mock('../bridge/platformBridge', () => ({
  isStandaloneDevMode: () => false,
  openImportFile: vi.fn(),
  writeBinaryFile: vi.fn(),
  chooseSaveFilePath: vi.fn(),
  fileExists: vi.fn(),
  readBinaryFile: vi.fn(),
  readClipboard: vi.fn(),
  readTextFile: vi.fn(),
  writeClipboard: vi.fn(),
  writeTextFile: vi.fn(),
  recordOperation: vi.fn(async () => undefined),
  updatePureSheetsSettings: vi.fn(async () => undefined),
}))

const roots: Root[] = []
function render(ui: React.ReactElement): void {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  roots.push(root)
  act(() => {
    root.render(ui)
  })
}
function cleanup(): void {
  for (const root of roots.splice(0)) act(() => root.unmount())
  document.body.innerHTML = ''
}

function setInput(input: HTMLInputElement, value: string): void {
  const setter = Object.getOwnPropertyDescriptor(
    HTMLInputElement.prototype,
    'value',
  )?.set
  setter?.call(input, value)
  input.dispatchEvent(new Event('input', { bubbles: true }))
}

function gridCell(key: string): HTMLElement | null {
  return document.querySelector<HTMLElement>(
    `[role="grid"] [aria-label="${key}"], [aria-label*="compatibility spreadsheet grid"] [aria-label="${key}"]`,
  )
}

function buildSalesWorkbook(): PureSheetsDocument {
  const doc = createBlankWorkbook('Phase 12 Demo')
  let sheet = { ...doc.workbook.sheets[0], rowCount: 12, columnCount: 8 }
  const rows = [
    ['Department', 'Region', 'Revenue', 'Date'],
    ['Engineering', 'North', '1000', '2026-01-10'],
    ['Engineering', 'South', '1500', '2026-02-14'],
    ['Sales', 'North', '2000', '2026-03-01'],
    ['Sales', 'South', '500', '2026-03-15'],
  ]
  rows.forEach((r, ri) =>
    r.forEach((v, ci) => {
      sheet = upsertCell(sheet, `${String.fromCharCode(65 + ci)}${ri + 1}`, v)
    }),
  )
  return {
    ...doc,
    workbook: {
      ...doc.workbook,
      sheets: [sheet],
    },
  }
}

function buildMessyWorkbook(): PureSheetsDocument {
  const doc = createBlankWorkbook('Messy Import')
  let sheet = { ...doc.workbook.sheets[0], rowCount: 12, columnCount: 8 }
  const rows = [
    ['SKU', 'Vendor', 'Date', 'Amount'],
    ['SKU-1', '  Acme   Corp  ', '03/15/2026', '$1,250.50'],
    ['SKU-2', 'Beta Labs', '15-Apr-2026', 'EUR 420'],
    ['SKU-1', '  Acme   Corp  ', '03/15/2026', '$1,250.50'],
  ]
  rows.forEach((r, ri) =>
    r.forEach((v, ci) => {
      sheet = upsertCell(sheet, `${String.fromCharCode(65 + ci)}${ri + 1}`, v)
    }),
  )
  return {
    ...doc,
    workbook: {
      ...doc.workbook,
      sheets: [sheet],
    },
  }
}

afterEach(() => {
  cleanup()
})

describe('Phase 12 Track A UI Integration', () => {
  it('supports live reactive pivot slicers, cell click-through drill-down, jump-to-row, and live recomputation on source edits', async () => {
    render(<PureSheetsShell initialDocument={buildSalesWorkbook()} />)

    // Select table range A1:D5
    const rangeInput = document.querySelector<HTMLInputElement>(
      'input[aria-label="Selected range"]',
    )!
    await act(async () => {
      setInput(rangeInput, 'A1:D5')
      rangeInput.dispatchEvent(new FocusEvent('blur', { bubbles: true }))
    })

    // Switch to Data tab and insert Pivot Table
    const dataTab = Array.from(
      document.querySelectorAll<HTMLButtonElement>('[role="tab"]'),
    ).find(el => el.textContent?.includes('Data'))
    await act(async () => {
      dataTab?.click()
    })

    const pivotBtn = document.querySelector<HTMLButtonElement>(
      'button[aria-label="Insert Pivot Table"]',
    )!
    expect(pivotBtn).toBeTruthy()
    await act(async () => {
      pivotBtn.click()
    })

    // Live Pivot Bar & Slicers appear
    const slicerBar = document.querySelector('[data-testid="pivot-slicer-bar"]')
    expect(slicerBar).toBeTruthy()
    expect(slicerBar!.textContent).toContain('Live Sync')

    const deptSlicer = document.querySelector('[data-testid="pivot-slicer-0"]')
    expect(deptSlicer).toBeTruthy()
    expect(deptSlicer!.textContent).toContain('Engineering')
    expect(deptSlicer!.textContent).toContain('Sales')

    // Click 'Engineering' slicer chip -> filters pivot to Engineering only (Sum = 2,500.00)
    const engChip = Array.from(
      deptSlicer!.querySelectorAll<HTMLButtonElement>('button'),
    ).find(b => b.textContent?.includes('Engineering'))!
    await act(async () => {
      engChip.click()
    })

    const pivotB2 = gridCell('B2')
    expect(pivotB2).toBeTruthy()
    expect(pivotB2!.textContent?.replace(/,/g, '')).toContain('2500')

    // Click aggregated cell B2 -> opens Pivot Drill-Down drawer with rows 2 & 3
    await act(async () => {
      pivotB2!.click()
    })
    const drawer = document.querySelector('[data-testid="pivot-drilldown-drawer"]')
    expect(drawer).toBeTruthy()
    expect(drawer!.textContent).toContain('Engineering')
    expect(drawer!.textContent).toContain('2 contributing source rows')

    // Click 1-click jump button for Row 2 -> switches back to Sheet 1 at A2:D2
    const jumpRow2 = document.querySelector<HTMLButtonElement>(
      '[data-testid="drilldown-jump-row-2"]',
    )!
    expect(jumpRow2).toBeTruthy()
    await act(async () => {
      jumpRow2.click()
    })

    // Now back on Sheet 1, edit C2 from 1000 -> 3000 via FormulaBar
    const formulaInput = document.querySelector<HTMLInputElement>(
      'input[aria-label="Formula or value"]',
    )!
    const cellC2 = gridCell('C2')!
    expect(cellC2).toBeTruthy()
    await act(async () => {
      cellC2.click()
    })
    await act(async () => {
      setInput(formulaInput, '3000')
      formulaInput.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }),
      )
    })

    // Switch back to the Pivot sheet tab -> verify reactive recomputation updated Engineering from 2500 -> 4500!
    const pivotTab = Array.from(
      document.querySelectorAll<HTMLButtonElement>('button'),
    ).find(b => b.textContent?.includes('Pivot · Sheet 1'))!
    expect(pivotTab).toBeTruthy()
    await act(async () => {
      pivotTab.click()
    })
    const updatedB2 = gridCell('B2')
    expect(updatedB2?.textContent?.replace(/,/g, '')).toContain('4500')
  }, 20_000)

  it('runs Local Formula & Cleanup Advisor with preview diffs, 1-click Apply, 1-click Revert, and loopback security block', async () => {
    render(<PureSheetsShell initialDocument={buildMessyWorkbook()} />)

    // Open Advisor via CommandBar button
    const advisorBtn = document.querySelector<HTMLButtonElement>(
      'button[aria-label="Formula and cleanup advisor"]',
    )!
    expect(advisorBtn).toBeTruthy()
    await act(async () => {
      advisorBtn.click()
    })

    const advisor = document.querySelector('[data-testid="formula-cleanup-advisor"]')
    expect(advisor).toBeTruthy()

    // All 4 cleanup proposals detected automatically
    expect(document.querySelector('[data-testid="advisor-cleanup-trim-whitespace"]')).toBeTruthy()
    expect(document.querySelector('[data-testid="advisor-cleanup-normalize-dates"]')).toBeTruthy()
    expect(document.querySelector('[data-testid="advisor-cleanup-normalize-numbers"]')).toBeTruthy()
    expect(document.querySelector('[data-testid="advisor-cleanup-deduplicate-rows"]')).toBeTruthy()

    // Apply currency normalization with 1 click
    const applyNumBtn = document.querySelector<HTMLButtonElement>(
      '[data-testid="advisor-apply-normalize-numbers"]',
    )!
    await act(async () => {
      applyNumBtn.click()
    })
    expect(gridCell('D2')?.textContent).toContain('1,250.50')
    expect(document.querySelector('[data-testid="advisor-applied-normalize-numbers"]')).toBeTruthy()

    // Revert with 1 click -> restores exact raw string "$1,250.50" and re-detects cleanup
    const revertBtn = document.querySelector<HTMLButtonElement>(
      '[data-testid="advisor-revert-normalize-numbers"]',
    )!
    await act(async () => {
      revertBtn.click()
    })
    expect(document.querySelector('[data-testid="advisor-cleanup-normalize-numbers"]')).toBeTruthy()

    // Test Natural-Language Formula Builder
    const targetInput = document.querySelector<HTMLInputElement>(
      'input[aria-label="Formula target cell"]',
    )!
    const promptInput = document.querySelector<HTMLInputElement>(
      '[data-testid="advisor-formula-input"]',
    )!
    await act(async () => {
      setInput(targetInput, 'F2')
      setInput(promptInput, 'count rows where SKU is SKU-1')
    })
    const buildBtn = document.querySelector<HTMLButtonElement>(
      '[data-testid="advisor-build-formula-btn"]',
    )!
    await act(async () => {
      buildBtn.click()
    })
    const proposalCard = document.querySelector('[data-testid="advisor-formula-proposal"]')
    expect(proposalCard).toBeTruthy()
    expect(proposalCard!.textContent).toContain('=COUNTIF(A2:A4, "SKU-1")')

    // Apply formula -> revert formula
    await act(async () => {
      document
        .querySelector<HTMLButtonElement>('[data-testid="advisor-apply-formula-btn"]')!
        .click()
    })
    expect(gridCell('F2')?.textContent).toBe('2')
    await act(async () => {
      document
        .querySelector<HTMLButtonElement>('[data-testid="advisor-revert-formula"]')!
        .click()
    })
    expect(gridCell('F2')?.textContent ?? '').toBe('')

    // Test loopback-only security enforcement in UI
    const endpointInput = document.querySelector<HTMLInputElement>(
      'input[aria-label="Local Ollama endpoint"]',
    )!
    const probeBtn = Array.from(advisor!.querySelectorAll<HTMLButtonElement>('button')).find(
      b => b.textContent?.includes('Probe'),
    )!
    await act(async () => {
      setInput(endpointInput, 'https://api.openai.com/v1')
    })
    await act(async () => {
      probeBtn.click()
    })
    const errBox = document.querySelector('[data-testid="advisor-loopback-error"]')
    expect(errBox).toBeTruthy()
    expect(errBox!.textContent).toContain('Blocked non-loopback')
  }, 20_000)
})
