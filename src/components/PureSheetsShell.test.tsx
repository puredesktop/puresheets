import ExcelJS from 'exceljs'
// @vitest-environment happy-dom
import { act } from 'react'
import type React from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createUniverSnapshot } from '../lib/univerAdapter'
import {
  serializeSheetsHtmlDocument,
  loadSheetsDocument,
  loadSheetsHtmlDocument,
} from '../lib/sheetsDocument'
import type { UniverEditorBridge } from './univerBridgeTypes'
import { createBlankWorkbook, upsertCell } from '../lib/workbookModel'
import { PureSheetsShell } from './PureSheetsShell'
import { updateCurrentWorkspaceTab } from '@purescience/platform-ui/bridge/workspace'
import type { SheetsAgentToolContext } from '../agents/catalog'

let agentContext: SheetsAgentToolContext
const surfaceRender = vi.hoisted(() => vi.fn())
vi.mock('./UniverSpreadsheetSurface', async importOriginal => {
  const actual = await importOriginal<typeof import('./UniverSpreadsheetSurface')>()
  return {
    ...actual,
    UniverSpreadsheetSurface: (props: React.ComponentProps<typeof actual.UniverSpreadsheetSurface>) => {
      surfaceRender(props)
      return <actual.UniverSpreadsheetSurface {...props} />
    },
  }
})
vi.mock('../hooks/useSheetsAgentTools', () => ({
  useSheetsAgentTools: (_ready: boolean, context: SheetsAgentToolContext) => { agentContext = context },
}))
const compactInRoom = vi.hoisted(() => ({ current: false }))
vi.mock('../hooks/useCompactInRoom', () => ({
  useCompactInRoom: () => compactInRoom.current,
}))

const readTextFile = vi.fn()
const writeTextFile = vi.fn()
const readClipboard = vi.fn()
const writeClipboard = vi.fn()
const readBinaryFile = vi.fn()
const openImportFile = vi.fn()
const writeBinaryFile = vi.fn()
const chooseSaveFilePath = vi.fn()
const fileExists = vi.fn()
const updatePureSheetsSettings = vi.fn()
const createPlatformDraft = vi.fn(async (..._args: unknown[]) => ({
  path: '/workspace/PureDrafts/Untitled — Test.sheets',
}))
const autosavePlatformDocument = vi.fn(async (..._args: unknown[]) => ({
  savedAt: '2026-07-02T12:00:00.000Z',
}))
const promotePlatformDocument = vi.fn(async (...args: unknown[]) => ({
  path: `/workspace/PureDesktop/${
    (args[0] as { title?: string } | undefined)?.title ?? 'Untitled'
  }.sheets`,
}))
const renamePlatformDocument = vi.fn(async (...args: unknown[]) => ({
  path: `/workspace/PureDesktop/${
    (args[0] as { title?: string } | undefined)?.title ?? 'Untitled'
  }.sheets`,
}))

;(
  globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }
).IS_REACT_ACT_ENVIRONMENT = true

vi.mock('@purescience/platform-ui/bridge/documents.mjs', () => ({
  createPlatformDraft: (...args: unknown[]) => createPlatformDraft(...args),
  autosavePlatformDocument: (...args: unknown[]) =>
    autosavePlatformDocument(...args),
  promotePlatformDocument: (...args: unknown[]) =>
    promotePlatformDocument(...args),
  renamePlatformDocument: (...args: unknown[]) =>
    renamePlatformDocument(...args),
  duplicatePlatformDocument: vi.fn(async () => ({ path: '/workspace/copy' })),
  listPlatformDocumentsByType: vi.fn(async () => []),
  listPlatformRecentDocuments: vi.fn(async () => []),
  onPlatformDocumentsChanged: vi.fn(() => () => undefined),
  touchPlatformRecentDocument: vi.fn(async () => undefined),
  suggestPlatformDocumentLocation: vi.fn(async () => ({ dir: '/workspace' })),
}))

// The tab binding (useWorkspaceDocumentBinding) talks to the desktop; here there is none, so it answers at once.
vi.mock('@purescience/platform-ui/bridge/workspace', () => ({ updateCurrentWorkspaceTab: vi.fn(async () => ({ updated: true })) }))

vi.mock('../bridge/platformBridge', () => ({
  isStandaloneDevMode: () => false,
  openImportFile: (...args: unknown[]) => openImportFile(...args),
  writeBinaryFile: (...args: unknown[]) => writeBinaryFile(...args),
  chooseSaveFilePath: (...args: unknown[]) => chooseSaveFilePath(...args),
  fileExists: (...args: unknown[]) => fileExists(...args),
  readBinaryFile: (...args: unknown[]) => readBinaryFile(...args),
  readClipboard: (...args: unknown[]) => readClipboard(...args),
  readTextFile: (...args: unknown[]) => readTextFile(...args),
  writeClipboard: (...args: unknown[]) => writeClipboard(...args),
  writeTextFile: (...args: unknown[]) => writeTextFile(...args),
  updatePureSheetsSettings: (...args: unknown[]) =>
    updatePureSheetsSettings(...args),
}))

// Roots are unmounted in afterEach. Without this, each test's mounted Univer
// editor is never torn down, so its global editor state leaks into later tests
// (a prior sheet's cells bleeding into an unrelated document), making the suite
// order-dependent and flaky.
const mountedRoots: Root[] = []

function render(ui: React.ReactElement): {
  container: HTMLDivElement
  root: Root
} {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  mountedRoots.push(root)
  act(() => {
    root.render(ui)
  })
  return { container, root }
}

function triggerSave(): void {
  window.dispatchEvent(
    new KeyboardEvent('keydown', {
      bubbles: true,
      key: 's',
      metaKey: true,
    }),
  )
}

async function flushAsync(count = 16): Promise<void> {
  for (let index = 0; index < count; index += 1) {
    await Promise.resolve()
  }
}

/** Workbook JSON from the last lifecycle save — the `workbook.json` entry of
 * a `.sheets` package payload (or the sole file of a legacy flat write). */
function lastSavedContent(): string {
  type FilePayload = { name: string | null; content?: string }
  const pickWorkbook = (files?: FilePayload[]): string | undefined => {
    if (!files?.length) return undefined
    const workbook = files.find(file => file.name === 'workbook.json')
    return (workbook ?? files[0])?.content
  }
  const autosaveCall = autosavePlatformDocument.mock.calls.at(-1) as
    | [{ files?: FilePayload[] }]
    | undefined
  const fromAutosave = pickWorkbook(autosaveCall?.[0]?.files)
  if (fromAutosave !== undefined) return String(fromAutosave)
  const draftCall = createPlatformDraft.mock.calls.at(-1) as
    | [{ files?: FilePayload[] }]
    | undefined
  return String(pickWorkbook(draftCall?.[0]?.files) ?? '')
}

describe('compact beside the Executive room', () => {
  afterEach(() => {
    compactInRoom.current = false
  })

  const titleInput = (container: Element): HTMLInputElement =>
    container.querySelector('input[aria-label="Workbook title"]') as HTMLInputElement
  const commandBar = (container: Element): Element | null | undefined =>
    titleInput(container).closest('header')
  const sheetActions = (container: Element): number =>
    ['Rename sheet', 'Duplicate sheet', 'Delete sheet'].filter(title =>
      container.querySelector(`button[title="${title}"]`),
    ).length
  const pressOpen = (): void => {
    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'o', metaKey: true }))
    })
  }

  it('adds nothing when it is off', async () => {
    const { container } = render(<PureSheetsShell initialDocument={createBlankWorkbook('Plain')} />)
    await act(async () => { await flushAsync() })
    expect(document.querySelector('[data-compact-room], [data-compact-hidden]')).toBeNull()
    expect(document.body.innerHTML).not.toContain('display: none !important')
    expect(sheetActions(container)).toBe(3)
    pressOpen()
    await act(async () => { await flushAsync() })
    expect(document.body.textContent).toContain('Open a workbook')
  })

  it('shows the grid, formula bar and tabs, and hides the rest without unmounting it', async () => {
    compactInRoom.current = true
    const { container } = render(<PureSheetsShell initialDocument={createBlankWorkbook('Budget')} />)
    await act(async () => { await flushAsync() })

    expect(commandBar(container)?.hasAttribute('data-compact-hidden')).toBe(true)
    expect(titleInput(container).value).toBe('Budget')
    expect(document.querySelector('[data-compact-room]')).not.toBeNull()
    expect(window.getComputedStyle(commandBar(container) as Element).display).toBe('none')

    for (const visible of [
      '[aria-label="Formula bar"]',
      '[data-testid="univer-spreadsheet-surface"]',
      '[aria-label="Sheet tabs"]',
    ]) {
      const element = container.querySelector(visible)
      expect(element).not.toBeNull()
      expect(element?.closest('[data-compact-hidden]')).toBeNull()
      expect(window.getComputedStyle(element as Element).display).not.toBe('none')
    }
    expect(sheetActions(container)).toBe(0)
    expect(agentContext.document?.metadata.title).toBe('Budget')

    pressOpen()
    await act(async () => { await flushAsync() })
    expect(document.body.textContent).not.toContain('Open a workbook')
  })

  it('keeps the same mounted chrome when the split starts and ends', async () => {
    const ui = <PureSheetsShell initialDocument={createBlankWorkbook('Budget')} />
    const { container, root } = render(ui)
    await act(async () => { await flushAsync() })
    const bar = commandBar(container)
    const grid = container.querySelector('[data-testid="univer-spreadsheet-surface"]')

    compactInRoom.current = true
    act(() => { root.render(<PureSheetsShell initialDocument={createBlankWorkbook('Budget')} />) })
    expect(commandBar(container)).toBe(bar)
    expect(bar?.hasAttribute('data-compact-hidden')).toBe(true)
    expect(container.querySelector('[data-testid="univer-spreadsheet-surface"]')).toBe(grid)

    compactInRoom.current = false
    act(() => { root.render(<PureSheetsShell initialDocument={createBlankWorkbook('Budget')} />) })
    expect(commandBar(container)).toBe(bar)
    expect(bar?.hasAttribute('data-compact-hidden')).toBe(false)
    expect(sheetActions(container)).toBe(3)
  })
})

describe('agent workbook completion integration', () => {
  it('opens a selected Excel path through the agent pipeline, keeping its source untouched', async () => {
    const excel = new ExcelJS.Workbook()
    excel.addWorksheet('Evidence').addRows([['Item','Complete'],['A',true]])
    excel.addWorksheet('Budget').addRows([['Amount'],[120]])
    const bytes = await excel.xlsx.writeBuffer()
    readBinaryFile.mockResolvedValue({base64:Buffer.from(bytes).toString('base64'),truncated:false})
    render(<PureSheetsShell initialDocument={createBlankWorkbook('Unrelated restored workbook')} />)
    await act(async () => { await flushAsync() })
    let receipt: Awaited<ReturnType<NonNullable<SheetsAgentToolContext['openWorkbook']>>> | undefined
    await act(async () => { receipt = await agentContext.openWorkbook!('C:\\Work\\audit.xlsx'); await flushAsync() })
    expect(receipt).toMatchObject({title:'audit',sourcePath:'C:\\Work\\audit.xlsx',filePath:null})
    expect(agentContext.document?.workbook.sheets.map(sheet=>sheet.name)).toEqual(['Evidence','Budget'])
    expect(readBinaryFile).toHaveBeenCalledWith('C:\\Work\\audit.xlsx',30_000_000)
    expect(writeTextFile.mock.calls.every(([path])=>path!=='C:\\Work\\audit.xlsx')).toBe(true)
  })
  it('imports an Excel resource before acknowledging the host open request', async () => {
    const excel = new ExcelJS.Workbook(); excel.addWorksheet('Imported').addRows([['Name'],['Ada']])
    const bytes=await excel.xlsx.writeBuffer()
    readBinaryFile.mockResolvedValue({base64:Buffer.from(bytes).toString('base64'),truncated:false})
    const handled=vi.fn()
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} resource={{path:'/work/selected.xlsx'}} onResourceHandled={handled}/>)
    await vi.waitFor(async () => {
      await act(async () => { await flushAsync() })
      expect(handled).toHaveBeenCalledTimes(1)
    })
    expect(agentContext.document?.workbook.sheets[0]?.name).toBe('Imported')
    expect(handled).toHaveBeenCalledTimes(1)
  })

  it('keeps the latest explicit open when an older read finishes afterward', async () => {
    let finishOld!: (value: string) => void
    const old = createBlankWorkbook('Slow old file')
    const latest = createBlankWorkbook('Latest file')
    readTextFile.mockImplementation((path: string) => path.startsWith('/workspace/old.sheets')
      ? new Promise<string>(resolve => { finishOld = resolve })
      : Promise.resolve(JSON.stringify(latest)))
    const handledOld = vi.fn(), handledLatest = vi.fn()
    const { root } = render(<PureSheetsShell initialDocument={createBlankWorkbook()}
      resource={{ path: '/workspace/old.sheets' }} onResourceHandled={handledOld} />)
    await act(async () => { await flushAsync() })
    await act(async () => {
      root.render(<PureSheetsShell initialDocument={createBlankWorkbook()}
        resource={{ path: '/workspace/latest.sheets' }} onResourceHandled={handledLatest} />)
    })
    await act(async () => { await flushAsync() })
    await act(async () => { finishOld(JSON.stringify(old)); await flushAsync() })
    expect(agentContext.document?.metadata.title).toBe('Latest file')
    expect(agentContext.filePath).toBe('/workspace/latest.sheets')
    expect(handledOld).not.toHaveBeenCalled()
    expect(handledLatest).toHaveBeenCalledTimes(1)
    expect(updatePureSheetsSettings).toHaveBeenCalledTimes(1)
  })

  it('does not let a delayed boot read replace an explicitly created workbook', async () => {
    const old = createBlankWorkbook('Delayed old workbook')
    old.workbook.sheets[0].cells.A1 = { value: 'Old content', kind: 'text' }
    let resolveRead!: (value: string) => void
    readTextFile.mockImplementation(() => new Promise<string>(resolve => { resolveRead = resolve }))
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} resource={{ path: '/workspace/old.sheets' }} />)
    await act(async () => { await flushAsync() })
    expect(readTextFile).toHaveBeenCalled()
    await act(async () => { await agentContext.createWorkbook!('New mission output') })
    await act(async () => { resolveRead(JSON.stringify(old)); await flushAsync() })
    expect(agentContext.document?.metadata.title).toBe('New mission output')
    expect(agentContext.filePath).toBe('')
    expect(agentContext.document?.workbook.sheets[0].cells).toEqual({})
    expect(autosavePlatformDocument).not.toHaveBeenCalled()
    expect(updatePureSheetsSettings).not.toHaveBeenCalled()
  })

  it('keeps the current workbook when flushing edits before creation fails', async () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook('Keep current')} />)
    readTextFile.mockImplementation(async () => lastSavedContent())
    await act(async () => { await agentContext.completeWorkbook!() })
    const existingPath = agentContext.filePath
    await act(async () => {
      agentContext.setDocument(current => ({ ...current, metadata: { ...current.metadata, title: 'Unsaved edit' } }))
    })
    autosavePlatformDocument.mockRejectedValueOnce(new Error('cannot flush'))
    await act(async () => {
      await expect(agentContext.createWorkbook!('Must not appear')).rejects.toThrow('cannot flush')
    })
    expect(agentContext.filePath).toBe(existingPath)
    expect(agentContext.document?.metadata.title).toBe('Unsaved edit')
  })

  it('creates a separate workbook from an existing file and saves only the new content there', async () => {
    const old = createBlankWorkbook('Existing workbook')
    old.workbook.sheets[0].cells.A1 = { value: 'Keep this', kind: 'text' }
    readTextFile.mockResolvedValue(JSON.stringify(old))
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} resource={{ path: '/workspace/existing.sheets' }} />)
    await act(async () => { await flushAsync() })
    expect(agentContext.filePath).toBe('/workspace/existing.sheets')
    await act(async () => { await agentContext.createWorkbook!('Fresh deliverable') })
    expect(autosavePlatformDocument).not.toHaveBeenCalled()
    expect(agentContext.filePath).toBe('')
    expect(agentContext.document?.metadata.title).toBe('Fresh deliverable')
    expect(agentContext.document?.workbook.sheets[0].cells).toEqual({})
    await act(async () => {
      agentContext.setDocument(current => ({ ...current, workbook: { ...current.workbook,
        sheets: current.workbook.sheets.map(sheet => ({ ...sheet, cells: { A1: { value: 'New output', kind: 'text' as const } } })) } }))
      await flushAsync()
    })
    readTextFile.mockImplementation(async () => lastSavedContent())
    await act(async () => { await agentContext.completeWorkbook!() })
    expect(agentContext.filePath).toBe('/workspace/PureDrafts/Untitled — Test.sheets')
    expect(lastSavedContent()).toContain('New output')
    for (const [args] of autosavePlatformDocument.mock.calls as [{ path: string; files: unknown }][]) {
      if (args.path === '/workspace/existing.sheets') expect(JSON.stringify(args.files)).not.toContain('New output')
    }
  })

  it('creates a package and verifies the saved current workbook', async () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} />)
    readTextFile.mockImplementation(async () => lastSavedContent())
    // Serialization touches timestamps. Readback must compare the written
    // payload, not a new serialization after storage latency.
    autosavePlatformDocument.mockImplementationOnce(async () => {
      await new Promise(resolve => setTimeout(resolve, 20))
      return { savedAt: new Date().toISOString() }
    })
    let receipt: Awaited<ReturnType<NonNullable<SheetsAgentToolContext['completeWorkbook']>>> | undefined
    await act(async () => { receipt = await agentContext.completeWorkbook!() })
    expect(receipt?.artifactPaths).toEqual([
      '/workspace/PureDrafts/Untitled — Test.sheets',
      '/workspace/PureDrafts/Untitled — Test.sheets/workbook.json',
    ])
    expect(JSON.parse(lastSavedContent()).workbook.sheets.length).toBeGreaterThan(0)
  })

  it('cannot issue a receipt when persistence rejects', async () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} />)
    autosavePlatformDocument.mockRejectedValueOnce(new Error('disk full'))
    await act(async () => {
      await expect(agentContext.completeWorkbook!()).rejects.toThrow('disk full')
    })
  })

  it('rejects readback that does not match the saved workbook', async () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} />)
    readTextFile.mockResolvedValueOnce('stale bytes')
    await act(async () => {
      await expect(agentContext.completeWorkbook!()).rejects.toThrow('differs')
    })
  })

  it('rejects a workbook edit while saved bytes are being verified', async () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} />)
    let finishRead!: (value: string) => void
    readTextFile.mockImplementationOnce(() => new Promise<string>(resolve => { finishRead = resolve }))
    let completion!: Promise<unknown>
    await act(async () => {
      completion = agentContext.completeWorkbook!()
      await flushAsync()
    })
    const rejection = expect(completion).rejects.toThrow('changed')
    await act(async () => {
      agentContext.setDocument(current => ({ ...current, metadata: { ...current.metadata, title: 'Changed during completion' } }))
    })
    await act(async () => { finishRead(lastSavedContent()); await rejection })
  })
})

afterEach(() => {
  // Unmount every rendered shell — zombie instances keep window listeners
  // (⌘S, lifecycle flush) alive and pollute later tests' save payloads.
  for (const root of mountedRoots.splice(0)) {
    act(() => root.unmount())
  }
  document.body.innerHTML = ''
  vi.clearAllMocks()
  autosavePlatformDocument
    .mockReset()
    .mockResolvedValue({ savedAt: '2026-07-02T12:00:00.000Z' })
  vi.useRealTimers()
})

describe('PureSheetsShell file safety', () => {
  it('refreshes the engine for agent edits and a new workbook with the same title', async () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} />)
    const lastSurface = () => surfaceRender.mock.calls.at(-1)![0]
    const initialRevision = lastSurface().revision
    const id = lastSurface().snapshot.id
    await act(async () => {
      agentContext.setDocument(current => ({ ...current, workbook: { ...current.workbook,
        sheets: current.workbook.sheets.map(sheet => ({ ...sheet, cells: { A1: { value: 'Agent content', kind: 'text' as const } } })) } }))
    })
    expect(lastSurface().revision).toBe(initialRevision + 1)
    expect(lastSurface().snapshot.id).toBe(id)
    expect(lastSurface().snapshot.sheets['sheet-1'].cellData[0][0].v).toBe('Agent content')
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'n', metaKey: true }))
      await flushAsync()
    })
    expect(lastSurface().revision).toBe(initialRevision + 2)
    // Each newly created workbook owns a distinct unit ID so selection/scroll
    // never leaks across workbooks that happen to share the default title.
    expect(lastSurface().snapshot.id).not.toBe(id)
    expect(lastSurface().snapshot.sheets['sheet-1'].cellData).toEqual({})
  })

  it('requests a canvas reload on each successful same-ID reopen, but not a failed read', async () => {
    const initialDocument = createBlankWorkbook('Same workbook')
    readTextFile.mockResolvedValue(JSON.stringify(initialDocument))
    updatePureSheetsSettings.mockResolvedValue(undefined)
    const { root } = render(<PureSheetsShell initialDocument={initialDocument} />)
    const lastSurface = () => surfaceRender.mock.calls.at(-1)![0]
    const initialRevision = lastSurface().revision
    const open = async () => {
      act(() => root.render(<PureSheetsShell initialDocument={initialDocument} />))
      await act(async () => {
        root.render(<PureSheetsShell initialDocument={initialDocument} resource={{ path: '/workspace/same.sheets' }} />)
        await flushAsync()
      })
    }
    await open()
    const firstId = lastSurface().snapshot.id
    expect(lastSurface().revision).toBe(initialRevision + 1)
    await open()
    expect(lastSurface().snapshot.id).toBe(firstId)
    expect(lastSurface().revision).toBe(initialRevision + 2)
    readTextFile.mockRejectedValue(new Error('read failed'))
    await open()
    expect(lastSurface().snapshot.id).toBe(firstId)
    expect(lastSurface().revision).toBe(initialRevision + 2)
  })

  it('keeps a corrupt opened spreadsheet untouched and recoverable', async () => {
    readTextFile.mockResolvedValue('{not valid sheets json')
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)
    const onResourceHandled = vi.fn()

    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Unsaved')}
        resource={{ path: '/workspace/broken.sheets' }}
        onResourceHandled={onResourceHandled}
      />,
    )

    await act(async () => {
      await Promise.resolve()
    })

    expect(readTextFile).toHaveBeenCalledWith(
      '/workspace/broken.sheets/workbook.json',
    )
    expect(onResourceHandled).not.toHaveBeenCalled()
    expect(document.body.textContent).toContain('JSON')

    await act(async () => {
      triggerSave()
      await Promise.resolve()
    })

    expect(writeTextFile).not.toHaveBeenCalled()
    expect(updatePureSheetsSettings).not.toHaveBeenCalled()
  })

  it('normalizes the editable selected range and uses it for chart actions', async () => {
    let workbookDocument = createBlankWorkbook('Range test')
    workbookDocument = {
      ...workbookDocument,
      workbook: {
        ...workbookDocument.workbook,
        sheets: [
          {
            ...workbookDocument.workbook.sheets[0],
            cells: {
              A1: { value: 'North', kind: 'text' },
              B1: { value: '12', kind: 'number' },
              A2: { value: 'South', kind: 'text' },
              B2: { value: '8', kind: 'number' },
            },
          },
        ],
      },
    }
    render(<PureSheetsShell initialDocument={workbookDocument} />)

    const rangeInput = document.querySelector(
      'input[aria-label="Selected range"]',
    )
    if (!(rangeInput instanceof HTMLInputElement)) {
      throw new Error('Selected range input not found')
    }
    const chartMenuTrigger = document.querySelector(
      'button[aria-label="Insert chart from selected range"]',
    )
    if (!(chartMenuTrigger instanceof HTMLButtonElement)) {
      throw new Error('Chart menu trigger not found')
    }

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(rangeInput, 'b2:a1')
      rangeInput.dispatchEvent(new Event('input', { bubbles: true }))
      rangeInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })

    expect(rangeInput.value).toBe('A1:B2')

    await act(async () => {
      chartMenuTrigger.click()
    })
    const barOption = Array.from(
      document.querySelectorAll<HTMLButtonElement>(
        '[data-platform-menu-surface] [role="menuitem"]',
      ),
    ).find(item => item.textContent?.trim() === 'Bar')
    if (!barOption) throw new Error('Bar chart menu item not found')
    await act(async () => {
      barOption.click()
    })

    expect(document.body.textContent).toContain('Created bar chart from A1:B2')
    expect(document.body.textContent).toContain('A1:B2 · bar')
  })

  it('toggles first-row and first-column freeze controls', async () => {
    render(
      <PureSheetsShell initialDocument={createBlankWorkbook('Freeze test')} />,
    )

    const freezeRow = document.querySelector('button[title="Freeze first row"]')
    const freezeColumn = document.querySelector(
      'button[title="Freeze first column"]',
    )
    if (!(freezeRow instanceof HTMLButtonElement)) {
      throw new Error('Freeze first row button not found')
    }
    if (!(freezeColumn instanceof HTMLButtonElement)) {
      throw new Error('Freeze first column button not found')
    }

    await act(async () => {
      freezeRow.click()
      freezeColumn.click()
    })

    expect(document.body.textContent).toContain('Row frozen.')
    expect(document.body.textContent).toContain('Column frozen.')
  })

  it('renders the enterprise spreadsheet surface with accessible toolbar controls', () => {
    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('UI requirements')}
      />,
    )

    expect(
      document.querySelector('[data-testid="univer-spreadsheet-surface"]'),
    ).toBeTruthy()
    expect(document.querySelector('[aria-label="Formula bar"]')).toBeTruthy()
    expect(
      document.querySelector('[aria-label="Formula or value"]'),
    ).toBeTruthy()
    expect(document.querySelector('[role="columnheader"]')?.textContent).toBe(
      'A',
    )
    expect(document.body.textContent).toContain('Sheet 1')

    const toolbarButtons = Array.from(
      document.querySelectorAll<HTMLButtonElement>(
        '[aria-label="Spreadsheet toolbar"] button',
      ),
    )
    const accessibleLabels = toolbarButtons.map(button =>
      button.getAttribute('aria-label'),
    )
    expect(accessibleLabels).not.toContain('Save')
    expect(accessibleLabels).toContain('Undo')
    expect(accessibleLabels).toContain('Redo')
    expect(accessibleLabels).toContain('Freeze first row')
    expect(accessibleLabels).toContain('Freeze first column')
    expect(accessibleLabels).toContain('Clear selected range')
    expect(accessibleLabels).toContain('Insert row')
    expect(accessibleLabels).toContain('Insert column')
    expect(accessibleLabels).toContain('Find next')
    expect(accessibleLabels).toContain('Replace matches in selected range')
    // Dropdowns are custom menus, never native <select> (enterprise rules).
    expect(
      document.querySelector(
        'button[aria-label="Insert formula or operation"]',
      ),
    ).toBeTruthy()
    expect(
      document.querySelector('button[aria-label="Number format"]'),
    ).toBeTruthy()
    expect(
      document.querySelector('button[aria-label="Font size"]'),
    ).toBeTruthy()
    expect(
      document.querySelector('[aria-label="Spreadsheet toolbar"] select'),
    ).toBeNull()
    expect(document.querySelector('label[title="Text color"]')).toBeTruthy()
    expect(document.querySelector('label[title="Fill color"]')).toBeTruthy()

    const mysteryLabels = new Set([
      'S',
      'U',
      'R',
      'FR',
      'FC',
      'W+',
      'W-',
      'H+',
      'H-',
    ])
    const visibleButtonLabels = toolbarButtons.map(
      button => button.textContent?.trim() ?? '',
    )
    expect(visibleButtonLabels.some(label => mysteryLabels.has(label))).toBe(
      false,
    )
    expect(document.head.textContent).toContain('content:attr(aria-label)')
    expect(document.head.textContent).toContain('content:attr(title)')
  })

  it('inserts named formula and operation templates from the toolbar', async () => {
    vi.useFakeTimers()
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)

    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Formula helper')}
      />,
    )

    const formulaTrigger = document.querySelector(
      'button[aria-label="Insert formula or operation"]',
    )
    const rangeInput = document.querySelector(
      'input[aria-label="Selected range"]',
    )
    if (!(formulaTrigger instanceof HTMLButtonElement)) {
      throw new Error('Formula menu trigger not found')
    }
    if (!(rangeInput instanceof HTMLInputElement)) {
      throw new Error('Range input not found')
    }

    await act(async () => {
      formulaTrigger.click()
    })

    const menuItems = Array.from(
      document.querySelectorAll<HTMLButtonElement>(
        '[data-platform-menu-surface] [role="menuitem"]',
      ),
    )
    expect(menuItems.map(item => item.textContent?.trim())).toEqual([
      'SUM',
      'AVERAGE',
      'MIN',
      'MAX',
      'COUNT',
      'COUNTA',
      'IF',
      'ROUND',
      'CONCAT',
      'LEFT',
      'RIGHT',
      'XLOOKUP',
      'VLOOKUP',
      'COUNTIF',
      'SUMIF',
      'SUMIFS',
      'AVERAGEIF',
      'RANK',
      'IFERROR',
      'TODAY',
      'NOW',
      'Add (+)',
      'Subtract (-)',
      'Multiply (*)',
      'Divide (/)',
    ])
    const sumItem = menuItems.find(item => item.textContent?.trim() === 'SUM')
    if (!sumItem) throw new Error('SUM menu item not found')

    await act(async () => {
      sumItem.click()
    })

    expect(
      document.querySelector<HTMLInputElement>(
        'input[aria-label="Formula or value"]',
      )?.value,
    ).toBe('=SUM()')
    expect(document.body.textContent).toContain('Select a range for SUM')

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(rangeInput, 'B2:C3')
      rangeInput.dispatchEvent(new Event('input', { bubbles: true }))
      await vi.advanceTimersByTimeAsync(400)
    })

    expect(
      document.querySelector<HTMLInputElement>(
        'input[aria-label="Formula or value"]',
      )?.value,
    ).toBe('=SUM(B2:C3)')
    expect(document.body.textContent).toContain(
      'Inserted SUM formula from B2:C3',
    )

    await act(async () => {
      triggerSave()
      await flushAsync()
    })

    const saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.A1.value).toBe('=SUM(B2:C3)')
    expect(saved.workbook.sheets[0].cells.A1.kind).toBe('formula')
  })

  it('autosaves edited cells after the debounce interval', async () => {
    vi.useFakeTimers()
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)

    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Autosave test')}
      />,
    )

    const formulaInput = document.querySelector(
      'input[aria-label="Formula or value"]',
    )
    if (!(formulaInput instanceof HTMLInputElement)) {
      throw new Error('Formula input not found')
    }

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, '42')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
      formulaInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })

    expect(autosavePlatformDocument).not.toHaveBeenCalled()

    await act(async () => {
      await vi.advanceTimersByTimeAsync(1600)
    })

    expect(createPlatformDraft).toHaveBeenCalledTimes(1)
    expect(autosavePlatformDocument).toHaveBeenCalledTimes(1)
    expect(lastSavedContent()).toContain('"value": "42"')
    expect(writeTextFile).not.toHaveBeenCalled()
  })

  it('applies range formatting and structural toolbar edits to saved workbooks', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)

    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Toolbar operations')}
      />,
    )

    const formulaInput = document.querySelector(
      'input[aria-label="Formula or value"]',
    )
    const rangeInput = document.querySelector(
      'input[aria-label="Selected range"]',
    )
    const borderButton = document.querySelector(
      'button[title="Toggle all borders"]',
    )
    const insertRowButton = document.querySelector('button[title="Insert row"]')
    const insertColumnButton = document.querySelector(
      'button[title="Insert column"]',
    )
    if (!(formulaInput instanceof HTMLInputElement)) {
      throw new Error('Formula input not found')
    }
    if (!(rangeInput instanceof HTMLInputElement)) {
      throw new Error('Range input not found')
    }
    if (!(borderButton instanceof HTMLButtonElement)) {
      throw new Error('Border button not found')
    }
    if (!(insertRowButton instanceof HTMLButtonElement)) {
      throw new Error('Insert row button not found')
    }
    if (!(insertColumnButton instanceof HTMLButtonElement)) {
      throw new Error('Insert column button not found')
    }

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, '42')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
      formulaInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(rangeInput, 'A1:B1')
      rangeInput.dispatchEvent(new Event('input', { bubbles: true }))
      rangeInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
      borderButton.click()
      insertRowButton.click()
      insertColumnButton.click()
    })

    await act(async () => {
      triggerSave()
      await flushAsync()
    })

    const saved = JSON.parse(lastSavedContent())
    const sheet = saved.workbook.sheets[0]
    expect(sheet.rowCount).toBe(41)
    expect(sheet.columnCount).toBe(19)
    expect(sheet.cells.B2.value).toBe('42')
    expect(sheet.cells.B2.style.border).toBe(true)
    expect(saved.engine.snapshot.styles).toBeTruthy()
  })

  it('undoes and redoes row and column edits with formulas intact after reload', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)
    const initial = createBlankWorkbook('Structural history')
    initial.workbook.sheets[0].cells = {
      A1: { value: '1', kind: 'number' },
      A2: { value: '2', kind: 'number' },
      B4: { value: '=SUM(A1:A2)', kind: 'formula' },
    }
    render(<PureSheetsShell initialDocument={initial} />)
    const click = async (title: string) => {
      const button = document.querySelector(`button[title="${title}"]`)
      if (!(button instanceof HTMLButtonElement)) throw new Error(`${title} not found`)
      await act(async () => {
        button.click()
      })
    }
    const formula = () => {
      const cells = agentContext.document?.workbook.sheets[0]?.cells
      if (!cells) throw new Error('The active workbook is unavailable')
      return cells
    }

    await click('Insert row')
    expect(formula().B5?.value).toBe('=SUM(A2:A3)')
    await click('Undo')
    expect(formula().B4?.value).toBe('=SUM(A1:A2)')
    await click('Redo')
    expect(formula().B5?.value).toBe('=SUM(A2:A3)')
    await click('Delete row')
    expect(formula().B4?.value).toBe('=SUM(A1:A2)')
    await click('Undo')
    expect(formula().B5?.value).toBe('=SUM(A2:A3)')
    await click('Redo')
    expect(formula().B4?.value).toBe('=SUM(A1:A2)')

    await click('Insert column')
    expect(formula().C4?.value).toBe('=SUM(B1:B2)')
    await click('Undo')
    expect(formula().B4?.value).toBe('=SUM(A1:A2)')
    await click('Redo')
    expect(formula().C4?.value).toBe('=SUM(B1:B2)')
    await click('Delete column')
    expect(formula().B4?.value).toBe('=SUM(A1:A2)')
    await click('Undo')
    expect(formula().C4?.value).toBe('=SUM(B1:B2)')
    await click('Redo')
    expect(formula().B4?.value).toBe('=SUM(A1:A2)')

    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    const reloaded = loadSheetsDocument(lastSavedContent())
    expect(reloaded.workbook.sheets[0].cells.A1?.value).toBe('1')
    expect(reloaded.workbook.sheets[0].cells.A2?.value).toBe('2')
    expect(reloaded.workbook.sheets[0].cells.B4?.value).toBe('=SUM(A1:A2)')
  })

  it('replaces matches and clears selected ranges from the grid keyboard', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)

    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Replace operations')}
      />,
    )

    const formulaInput = document.querySelector(
      'input[aria-label="Formula or value"]',
    )
    const findInput = document.querySelector('input[aria-label="Find cells"]')
    const replaceInput = document.querySelector(
      'input[aria-label="Replace with"]',
    )
    const replaceButton = document.querySelector(
      'button[title="Replace matches in selected range"]',
    )
    const cellA1 = document.querySelector('button[aria-label="A1"]')
    if (!(formulaInput instanceof HTMLInputElement)) {
      throw new Error('Formula input not found')
    }
    if (!(findInput instanceof HTMLInputElement)) {
      throw new Error('Find input not found')
    }
    if (!(replaceInput instanceof HTMLInputElement)) {
      throw new Error('Replace input not found')
    }
    if (!(replaceButton instanceof HTMLButtonElement)) {
      throw new Error('Replace button not found')
    }

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, 'North forecast')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
      formulaInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(findInput, 'North')
      findInput.dispatchEvent(new Event('input', { bubbles: true }))
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(replaceInput, 'South')
      replaceInput.dispatchEvent(new Event('input', { bubbles: true }))
      replaceButton.click()
    })

    expect(document.body.textContent).toContain('Replaced 1 match in A1:A1')

    await act(async () => {
      triggerSave()
      await flushAsync()
    })

    let saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.A1.value).toBe('South forecast')

    const updatedCellA1 = document.querySelector('button[aria-label="A1"]')
    if (!(updatedCellA1 instanceof HTMLButtonElement)) {
      throw new Error('A1 cell not found')
    }

    await act(async () => {
      updatedCellA1.dispatchEvent(
        new KeyboardEvent('keydown', {
          bubbles: true,
          key: 'Delete',
        }),
      )
    })

    await act(async () => {
      triggerSave()
      await Promise.resolve()
    })

    saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.A1).toBeUndefined()
    expect(cellA1).toBeTruthy()
  })

  it('reports autosave write failures without losing dirty-state feedback', async () => {
    vi.useFakeTimers()
    autosavePlatformDocument.mockRejectedValue(new Error('Disk full'))

    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Autosave failure')}
      />,
    )

    const formulaInput = document.querySelector(
      'input[aria-label="Formula or value"]',
    )
    if (!(formulaInput instanceof HTMLInputElement)) {
      throw new Error('Formula input not found')
    }

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, 'Unsaved')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
      formulaInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })

    await act(async () => {
      await vi.advanceTimersByTimeAsync(1600)
    })

    expect(autosavePlatformDocument).toHaveBeenCalledTimes(1)
    expect(writeTextFile).not.toHaveBeenCalled()
  })

  it('undoes and redoes formatting without losing the edited cell value', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)

    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Undo formatting')}
      />,
    )

    const formulaInput = document.querySelector(
      'input[aria-label="Formula or value"]',
    )
    const boldButton = document.querySelector('button[title="Bold"]')
    const undoButton = document.querySelector('button[title="Undo"]')
    const redoButton = document.querySelector('button[title="Redo"]')
    if (!(formulaInput instanceof HTMLInputElement)) {
      throw new Error('Formula input not found')
    }
    if (!(boldButton instanceof HTMLButtonElement)) {
      throw new Error('Bold button not found')
    }
    if (!(undoButton instanceof HTMLButtonElement)) {
      throw new Error('Undo button not found')
    }
    if (!(redoButton instanceof HTMLButtonElement)) {
      throw new Error('Redo button not found')
    }

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, '42')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
      formulaInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })

    await act(async () => {
      boldButton.click()
    })

    await act(async () => {
      undoButton.click()
    })

    await act(async () => {
      triggerSave()
      await Promise.resolve()
    })

    const undoneSave = JSON.parse(lastSavedContent())
    const undoneCell = undoneSave.workbook.sheets[0].cells.A1
    expect(undoneCell.value).toBe('42')
    expect(undoneCell.style?.bold).toBeUndefined()

    await act(async () => {
      redoButton.click()
    })

    await act(async () => {
      triggerSave()
      await Promise.resolve()
    })

    const redoneSave = JSON.parse(lastSavedContent())
    const redoneCell = redoneSave.workbook.sheets[0].cells.A1
    expect(redoneCell.value).toBe('42')
    expect(redoneCell.style.bold).toBe(true)
  })

  it('pastes values-only and formatting-only from the in-app clipboard', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)
    writeClipboard.mockResolvedValue(undefined)
    let workbookDocument = createBlankWorkbook('Paste special')
    workbookDocument = {
      ...workbookDocument,
      workbook: {
        ...workbookDocument.workbook,
        sheets: [
          {
            ...workbookDocument.workbook.sheets[0],
            cells: {
              A1: { value: '2', kind: 'number' },
              A2: { value: '3', kind: 'number' },
              B1: {
                value: '=SUM(A1:A2)',
                kind: 'formula',
                style: { bold: true },
              },
            },
          },
        ],
      },
    }

    render(<PureSheetsShell initialDocument={workbookDocument} />)

    const cellB1 = document.querySelector('button[aria-label="B1"]')
    const cellD1 = document.querySelector('button[aria-label="D1"]')
    const copyButton = document.querySelector(
      'button[title="Copy selected range"]',
    )
    const pasteValuesButton = document.querySelector(
      'button[title="Paste values only"]',
    )
    const pasteFormattingButton = document.querySelector(
      'button[title="Paste formatting only"]',
    )
    if (!(cellB1 instanceof HTMLButtonElement)) {
      throw new Error('B1 cell not found')
    }
    if (!(cellD1 instanceof HTMLButtonElement)) {
      throw new Error('D1 cell not found')
    }
    if (!(copyButton instanceof HTMLButtonElement)) {
      throw new Error('Copy button not found')
    }
    if (!(pasteValuesButton instanceof HTMLButtonElement)) {
      throw new Error('Paste values button not found')
    }
    if (!(pasteFormattingButton instanceof HTMLButtonElement)) {
      throw new Error('Paste formatting button not found')
    }

    // Copy B1 (a bold formula), then paste values-only at D1.
    await act(async () => {
      cellB1.click()
    })
    await act(async () => {
      copyButton.click()
      await Promise.resolve()
    })
    await act(async () => {
      cellD1.click()
    })
    await act(async () => {
      pasteValuesButton.click()
    })

    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    let saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.D1.value).toBe('5')
    expect(saved.workbook.sheets[0].cells.D1.kind).toBe('number')
    expect(saved.workbook.sheets[0].cells.D1.style).toBeUndefined()

    // Paste formatting-only at E1: no value, just the bold style.
    const cellE1 = document.querySelector('button[aria-label="E1"]')
    if (!(cellE1 instanceof HTMLButtonElement)) {
      throw new Error('E1 cell not found')
    }
    await act(async () => {
      cellE1.click()
    })
    await act(async () => {
      pasteFormattingButton.click()
    })
    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.E1.value).toBe('')
    expect(saved.workbook.sheets[0].cells.E1.style).toEqual({ bold: true })
    // The original formula cell is untouched.
    expect(saved.workbook.sheets[0].cells.B1.value).toBe('=SUM(A1:A2)')
  })

  it('offers formula autocomplete, highlights references, and surfaces errors', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)

    render(
      <PureSheetsShell initialDocument={createBlankWorkbook('Formula UX')} />,
    )

    const formulaInput = document.querySelector(
      'input[aria-label="Formula or value"]',
    )
    if (!(formulaInput instanceof HTMLInputElement)) {
      throw new Error('Formula input not found')
    }

    // Autocomplete: typing "=SU" while focused suggests SUM/SUMIF.
    await act(async () => {
      formulaInput.focus()
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, '=SU')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
    })
    const listbox = document.querySelector(
      '[role="listbox"][aria-label="Formula suggestions"]',
    )
    if (!listbox) throw new Error('Formula suggestion listbox not found')
    const optionLabels = Array.from(
      listbox.querySelectorAll('[role="option"]'),
    ).map(option => option.textContent ?? '')
    expect(optionLabels.some(label => label.includes('SUM(range)'))).toBe(true)
    expect(
      optionLabels.some(label => label.includes('SUMIF(range, criteria')),
    ).toBe(true)

    // Accepting a suggestion completes the function name with its paren.
    const sumOption = Array.from(
      listbox.querySelectorAll<HTMLButtonElement>('[role="option"]'),
    ).find(option => option.textContent?.includes('SUM(range)'))
    if (!sumOption) throw new Error('SUM suggestion not found')
    await act(async () => {
      sumOption.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, cancelable: true }),
      )
    })
    expect(formulaInput.value).toBe('=SUM(')

    // Reference highlighting: each unique reference gets a colored token.
    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, '=SUM(A1:B2)+C3')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
    })
    const referenceTokens = Array.from(
      document.querySelectorAll('[data-formula-reference]'),
    ).map(token => token.textContent)
    expect(referenceTokens).toEqual(['A1:B2', 'C3'])

    // Error surfacing: a bad formula commits and shows its error value.
    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, '=1/0')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
      formulaInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })
    expect(document.body.textContent).toContain('#DIV/0!')
  })

  it('adjusts decimal places and applies table style presets from the toolbar', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)
    let workbookDocument = createBlankWorkbook('Formatting S2')
    workbookDocument = {
      ...workbookDocument,
      workbook: {
        ...workbookDocument.workbook,
        sheets: [
          {
            ...workbookDocument.workbook.sheets[0],
            cells: {
              A1: { value: 'Region', kind: 'text' },
              B1: { value: 'Revenue', kind: 'text' },
              A2: { value: 'North', kind: 'text' },
              B2: { value: '1200.5', kind: 'number' },
            },
          },
        ],
      },
    }

    render(<PureSheetsShell initialDocument={workbookDocument} />)

    const rangeInput = document.querySelector(
      'input[aria-label="Selected range"]',
    )
    const cellB2 = document.querySelector('button[aria-label="B2"]')
    const increaseDecimals = document.querySelector(
      'button[title="Increase decimal places"]',
    )
    if (!(rangeInput instanceof HTMLInputElement)) {
      throw new Error('Range input not found')
    }
    if (!(cellB2 instanceof HTMLButtonElement)) {
      throw new Error('B2 cell not found')
    }
    if (!(increaseDecimals instanceof HTMLButtonElement)) {
      throw new Error('Increase decimals button not found')
    }

    // Decimals: select B2 and add a decimal place (default 2 → 3).
    await act(async () => {
      cellB2.click()
    })
    await act(async () => {
      increaseDecimals.click()
    })
    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    let saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.B2.style).toEqual({
      numberFormat: 'number',
      decimals: 3,
    })
    expect(document.body.textContent).toContain('1200.500')

    // Table preset: header row over A1:B2 via the Table style menu.
    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(rangeInput, 'A1:B2')
      rangeInput.dispatchEvent(new Event('input', { bubbles: true }))
      rangeInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })
    const tableMenuTrigger = document.querySelector(
      'button[aria-label="Table style"]',
    )
    if (!(tableMenuTrigger instanceof HTMLButtonElement)) {
      throw new Error('Table style menu trigger not found')
    }
    await act(async () => {
      tableMenuTrigger.click()
    })
    const headerRowItem = Array.from(
      document.querySelectorAll<HTMLButtonElement>(
        '[data-platform-menu-surface] [role="menuitem"]',
      ),
    ).find(item => item.textContent?.trim() === 'Header row')
    if (!headerRowItem) throw new Error('Header row menu item not found')
    await act(async () => {
      headerRowItem.click()
    })
    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.A1.style).toEqual({
      bold: true,
      fillColor: '#eef1eb',
      border: true,
    })
    expect(saved.workbook.sheets[0].cells.B1.style.bold).toBe(true)
    expect(saved.workbook.sheets[0].cells.A2.style).toBeUndefined()
  })

  it('fills down with the platform fill shortcut', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)
    let workbookDocument = createBlankWorkbook('Fill shortcut')
    workbookDocument = {
      ...workbookDocument,
      workbook: {
        ...workbookDocument.workbook,
        sheets: [
          {
            ...workbookDocument.workbook.sheets[0],
            cells: {
              A1: { value: '5', kind: 'number' },
            },
          },
        ],
      },
    }

    render(<PureSheetsShell initialDocument={workbookDocument} />)

    const rangeInput = document.querySelector(
      'input[aria-label="Selected range"]',
    )
    if (!(rangeInput instanceof HTMLInputElement)) {
      throw new Error('Range input not found')
    }

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(rangeInput, 'A1:A3')
      rangeInput.dispatchEvent(new Event('input', { bubbles: true }))
      rangeInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })

    await act(async () => {
      window.dispatchEvent(
        new KeyboardEvent('keydown', {
          bubbles: true,
          cancelable: true,
          key: 'd',
          metaKey: true,
        }),
      )
    })

    expect(document.body.textContent).toContain('Filled down A1:A3')

    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    const saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.A2.value).toBe('5')
    expect(saved.workbook.sheets[0].cells.A3.value).toBe('5')
  })

  it('saves cell comments from the comment bar and marks the cell', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)

    render(
      <PureSheetsShell initialDocument={createBlankWorkbook('Comments')} />,
    )

    const commentToggle = document.querySelector('button[title="Cell comment"]')
    if (!(commentToggle instanceof HTMLButtonElement)) {
      throw new Error('Cell comment button not found')
    }
    await act(async () => {
      commentToggle.click()
    })

    const commentInput = document.querySelector(
      'input[aria-label="Cell comment"]',
    )
    if (!(commentInput instanceof HTMLInputElement)) {
      throw new Error('Comment input not found')
    }
    // Type first so the field is dirty (the Save button is disabled until the
    // draft differs from the stored comment), then flush before clicking Save.
    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(commentInput, 'double-check with finance')
      commentInput.dispatchEvent(new Event('input', { bubbles: true }))
    })
    const saveNoteButton = Array.from(
      document.querySelectorAll<HTMLButtonElement>(
        '[aria-label="Cell comment editor"] button',
      ),
    ).find(button => button.textContent === 'Save comment')
    if (!saveNoteButton) throw new Error('Save comment button not found')

    await act(async () => {
      saveNoteButton.click()
    })

    expect(document.body.textContent).toContain('Saved comment on A1')
    const cellA1 = document.querySelector('button[aria-label="A1"]')
    expect(cellA1?.getAttribute('title')).toContain(
      'Note: double-check with finance',
    )

    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    const saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].comments).toEqual({
      A1: 'double-check with finance',
    })
  })

  it('protects ranges: locked cells refuse edits until unprotected', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)
    let workbookDocument = createBlankWorkbook('Protection')
    workbookDocument = {
      ...workbookDocument,
      workbook: {
        ...workbookDocument.workbook,
        sheets: [
          {
            ...workbookDocument.workbook.sheets[0],
            cells: {
              A1: { value: 'keep me', kind: 'text' },
            },
          },
        ],
      },
    }

    render(<PureSheetsShell initialDocument={workbookDocument} />)

    const lockButton = document.querySelector(
      'button[title="Protect selected range"]',
    )
    const unlockButton = document.querySelector(
      'button[title="Unprotect selected range"]',
    )
    const formulaInput = document.querySelector(
      'input[aria-label="Formula or value"]',
    )
    if (!(lockButton instanceof HTMLButtonElement)) {
      throw new Error('Protect button not found')
    }
    if (!(unlockButton instanceof HTMLButtonElement)) {
      throw new Error('Unprotect button not found')
    }
    if (!(formulaInput instanceof HTMLInputElement)) {
      throw new Error('Formula input not found')
    }

    // Lock A1 (default selection), then try to edit it.
    await act(async () => {
      lockButton.click()
    })
    expect(document.body.textContent).toContain('Protected A1:A1')

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, 'overwrite attempt')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
      formulaInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })
    expect(document.body.textContent).toContain(
      'A1 is protected — unlock the range to edit it',
    )

    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    let saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.A1.value).toBe('keep me')
    expect(saved.workbook.sheets[0].protection).toEqual({
      lockedRanges: ['A1:A1'],
    })

    // Unlock and the edit goes through.
    await act(async () => {
      unlockButton.click()
    })
    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, 'edited freely')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
      formulaInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })
    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.A1.value).toBe('edited freely')
    expect(saved.workbook.sheets[0].protection).toBeUndefined()
  })

  it('applies and refreshes a deferred paste without overwriting locked cells', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)
    const workbookDocument = createBlankWorkbook('Protected paste')
    workbookDocument.workbook.sheets[0].cells.B1 = {
      value: 'keep',
      kind: 'text',
    }
    workbookDocument.workbook.sheets[0].protection = {
      lockedRanges: ['B1:B1'],
    }
    render(<PureSheetsShell initialDocument={workbookDocument} />)
    const lastSurface = () => surfaceRender.mock.calls.at(-1)![0]
    const initialRevision = lastSurface().revision
    await act(async () => {
      lastSurface().onEditorReady({
        isCellEditing: () => false,
        pasteTabularData: vi.fn(async () => false),
      } as unknown as UniverEditorBridge)
    })
    const cellA1 = document.querySelector('button[aria-label="A1"]')
    if (!(cellA1 instanceof HTMLButtonElement)) throw new Error('A1 not found')
    const paste = new Event('paste', { bubbles: true, cancelable: true })
    Object.defineProperty(paste, 'clipboardData', {
      value: { getData: () => 'new\toverwrite' },
    })
    await act(async () => {
      cellA1.dispatchEvent(paste)
      await flushAsync()
    })

    expect(agentContext.document?.workbook.sheets[0].cells.A1?.value).toBe('new')
    expect(agentContext.document?.workbook.sheets[0].cells.B1?.value).toBe('keep')
    expect(lastSurface().revision).toBe(initialRevision + 1)
    const undoButton = document.querySelector('button[title="Undo"]')
    const redoButton = document.querySelector('button[title="Redo"]')
    if (!(undoButton instanceof HTMLButtonElement) || !(redoButton instanceof HTMLButtonElement)) {
      throw new Error('History controls not found')
    }
    await act(async () => {
      undoButton.click()
    })
    expect(agentContext.document?.workbook.sheets[0].cells.A1).toBeUndefined()
    expect(agentContext.document?.workbook.sheets[0].cells.B1?.value).toBe('keep')
    await act(async () => {
      redoButton.click()
    })
    expect(agentContext.document?.workbook.sheets[0].cells.A1?.value).toBe('new')
    expect(agentContext.document?.workbook.sheets[0].cells.B1?.value).toBe('keep')
    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    const reloaded = loadSheetsDocument(lastSavedContent())
    expect(reloaded.workbook.sheets[0].cells.A1?.value).toBe('new')
    expect(reloaded.workbook.sheets[0].cells.B1?.value).toBe('keep')
  })

  it('applies validation and conditional-format rules and flags invalid entries', async () => {
    // Validation feedback is computed by the shell from the LIVE workbook
    // (invalidCellFlagsForSheet) and handed to both editing surfaces: the
    // Univer canvas paints the flagged cells, and the fallback grid (the
    // surface under vitest) titles them — the assertions below exercise that
    // shared shell-computed map, plus the commit-time status line.
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)

    render(<PureSheetsShell initialDocument={createBlankWorkbook('Rules')} />)

    // --- validation: number range 0..10 on A1:A1 ---
    const validationToggle = document.querySelector(
      'button[aria-label="Data validation"]',
    )
    if (!(validationToggle instanceof HTMLButtonElement)) {
      throw new Error('Data validation button not found')
    }
    await act(async () => {
      validationToggle.click()
    })
    const numberRangeOption = Array.from(
      document.querySelectorAll<HTMLButtonElement>(
        '[aria-label="Data validation rule"] [role="radio"]',
      ),
    ).find(option => option.textContent === 'Number range')
    if (!numberRangeOption) throw new Error('Number range option not found')
    await act(async () => {
      numberRangeOption.click()
    })
    const maxInput = document.querySelector('input[aria-label="Maximum value"]')
    if (!(maxInput instanceof HTMLInputElement)) {
      throw new Error('Maximum value input not found')
    }
    const applyValidationButton = Array.from(
      document.querySelectorAll<HTMLButtonElement>(
        '[aria-label="Data validation rule"] button',
      ),
    ).find(button => button.textContent === 'Apply rule')
    if (!applyValidationButton) throw new Error('Apply rule button not found')
    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(maxInput, '10')
      maxInput.dispatchEvent(new Event('input', { bubbles: true }))
      applyValidationButton.click()
    })
    expect(document.body.textContent).toContain(
      'Added number-range validation for A1:A1',
    )

    // Committing an out-of-range value is FLAGGED but not rejected.
    const formulaInput = document.querySelector(
      'input[aria-label="Formula or value"]',
    )
    if (!(formulaInput instanceof HTMLInputElement)) {
      throw new Error('Formula input not found')
    }
    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(formulaInput, '50')
      formulaInput.dispatchEvent(new Event('input', { bubbles: true }))
      formulaInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })
    expect(document.body.textContent).toContain(
      'A1 flagged: Value must be at most 10',
    )
    const cellA1 = document.querySelector('button[aria-label="A1"]')
    expect(cellA1?.getAttribute('title')).toContain('Invalid:')

    // --- conditional formatting: greater than 10 → preset style ---
    const conditionalToggle = document.querySelector(
      'button[aria-label="Conditional formatting"]',
    )
    if (!(conditionalToggle instanceof HTMLButtonElement)) {
      throw new Error('Conditional formatting button not found')
    }
    await act(async () => {
      conditionalToggle.click()
    })
    const conditionValueInput = document.querySelector(
      'input[aria-label="Condition value"]',
    )
    if (!(conditionValueInput instanceof HTMLInputElement)) {
      throw new Error('Condition value input not found')
    }
    const applyConditionalButton = Array.from(
      document.querySelectorAll<HTMLButtonElement>(
        '[aria-label="Conditional formatting rule"] button',
      ),
    ).find(button => button.textContent === 'Apply rule')
    if (!applyConditionalButton) {
      throw new Error('Apply conditional rule button not found')
    }
    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(conditionValueInput, '10')
      conditionValueInput.dispatchEvent(new Event('input', { bubbles: true }))
      applyConditionalButton.click()
    })
    expect(document.body.textContent).toContain(
      'Added conditional format for A1:A1',
    )

    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    const saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.A1.value).toBe('50')
    expect(saved.workbook.sheets[0].validations).toHaveLength(1)
    expect(saved.workbook.sheets[0].validations[0]).toMatchObject({
      range: 'A1:A1',
      kind: 'number-range',
      max: 10,
    })
    expect(saved.workbook.sheets[0].conditionalFormats).toHaveLength(1)
    expect(saved.workbook.sheets[0].conditionalFormats[0]).toMatchObject({
      range: 'A1:A1',
      condition: { kind: 'greater', value: '10' },
      style: { textColor: '#982d25', bold: true },
    })
  })

  it('shows drawer-agent activity from the workbook agent log', async () => {
    let workbookDocument = createBlankWorkbook('Agent log')
    workbookDocument = {
      ...workbookDocument,
      workbook: {
        ...workbookDocument.workbook,
        agentLog: [
          {
            id: 'agent-log-1',
            at: '2026-08-30T09:30:00.000Z',
            agentName: 'PureSheets Assistant',
            tool: 'applyCellChanges',
            summary: 'Filled the totals row from Q3 data.',
            sheetId: workbookDocument.workbook.sheets[0].id,
            sheetName: 'Sheet 1',
            range: 'A9:D9',
            cells: [{ cell: 'A9', after: 'Total', kind: 'text' as const }],
          },
        ],
      },
    }
    render(<PureSheetsShell initialDocument={workbookDocument} />)

    const activityToggle = document.querySelector(
      'button[title="Agent activity (1) — click to view"]',
    )
    if (!(activityToggle instanceof HTMLButtonElement)) {
      throw new Error('Agent activity button not found')
    }
    expect(document.body.textContent).not.toContain(
      'Filled the totals row from Q3 data.',
    )

    await act(async () => {
      activityToggle.click()
    })

    expect(document.body.textContent).toContain('Agent activity')
    expect(document.body.textContent).toContain(
      'Filled the totals row from Q3 data.',
    )
    expect(document.body.textContent).toContain('PureSheets Assistant')
    expect(document.body.textContent).toContain('A9:D9')

    const closeButton = Array.from(
      document.querySelectorAll<HTMLButtonElement>('button'),
    ).find(button => button.textContent === 'Close')
    if (!closeButton) throw new Error('Close button not found')
    await act(async () => {
      closeButton.click()
    })
    expect(document.body.textContent).not.toContain(
      'Filled the totals row from Q3 data.',
    )
  })

  it('replaces across the whole sheet honoring match case', async () => {
    writeTextFile.mockResolvedValue(undefined)
    updatePureSheetsSettings.mockResolvedValue(undefined)
    let workbookDocument = createBlankWorkbook('Replace all')
    workbookDocument = {
      ...workbookDocument,
      workbook: {
        ...workbookDocument.workbook,
        sheets: [
          {
            ...workbookDocument.workbook.sheets[0],
            cells: {
              A1: { value: 'North', kind: 'text' },
              A2: { value: 'NORTH', kind: 'text' },
              B1: { value: 'north wind', kind: 'text' },
            },
          },
        ],
      },
    }

    render(<PureSheetsShell initialDocument={workbookDocument} />)

    const findInput = document.querySelector('input[aria-label="Find cells"]')
    const replaceInput = document.querySelector(
      'input[aria-label="Replace with"]',
    )
    const matchCaseToggle = document.querySelector(
      'button[title="Match case: off"]',
    )
    const replaceAllButton = document.querySelector(
      'button[title="Replace all in sheet"]',
    )
    if (!(findInput instanceof HTMLInputElement)) {
      throw new Error('Find input not found')
    }
    if (!(replaceInput instanceof HTMLInputElement)) {
      throw new Error('Replace input not found')
    }
    if (!(matchCaseToggle instanceof HTMLButtonElement)) {
      throw new Error('Match case toggle not found')
    }
    if (!(replaceAllButton instanceof HTMLButtonElement)) {
      throw new Error('Replace all button not found')
    }

    // Turn match case ON, replace "North" → "West": only the exact-case
    // occurrences change.
    await act(async () => {
      matchCaseToggle.click()
    })
    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(findInput, 'North')
      findInput.dispatchEvent(new Event('input', { bubbles: true }))
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(replaceInput, 'West')
      replaceInput.dispatchEvent(new Event('input', { bubbles: true }))
      replaceAllButton.click()
    })
    expect(document.body.textContent).toContain('Replaced 1 match in Sheet 1')

    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    const saved = JSON.parse(lastSavedContent())
    expect(saved.workbook.sheets[0].cells.A1.value).toBe('West')
    expect(saved.workbook.sheets[0].cells.A2.value).toBe('NORTH')
    expect(saved.workbook.sheets[0].cells.B1.value).toBe('north wind')
  })

  it('shows range summaries (sum, average, min, max, count) in the status bar', async () => {
    let workbookDocument = createBlankWorkbook('Summaries')
    workbookDocument = {
      ...workbookDocument,
      workbook: {
        ...workbookDocument.workbook,
        sheets: [
          {
            ...workbookDocument.workbook.sheets[0],
            cells: {
              A1: { value: '10', kind: 'number' },
              A2: { value: '20', kind: 'number' },
              A3: { value: '=A1+A2', kind: 'formula' },
              A4: { value: 'label', kind: 'text' },
            },
          },
        ],
      },
    }

    render(<PureSheetsShell initialDocument={workbookDocument} />)

    const rangeInput = document.querySelector(
      'input[aria-label="Selected range"]',
    )
    if (!(rangeInput instanceof HTMLInputElement)) {
      throw new Error('Range input not found')
    }

    // Single cell: no summary shown.
    expect(document.body.textContent).not.toContain('Sum ')

    await act(async () => {
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(rangeInput, 'A1:A4')
      rangeInput.dispatchEvent(new Event('input', { bubbles: true }))
      rangeInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })

    // Formula A3 computes to 30; the text cell is ignored by the numerics.
    expect(document.body.textContent).toContain(
      'Sum 60 · Avg 20 · Min 10 · Max 30 · Count 3',
    )
  })
})


describe('workbook persistence audit regressions', () => {
  function editCell(value: string): void {
    agentContext.setDocument(current => ({
      ...current,
      workbook: {
        ...current.workbook,
        sheets: current.workbook.sheets.map(sheet => ({
          ...sheet,
          cells: { ...sheet.cells, A1: { value, kind: 'text' as const } },
        })),
      },
    }))
  }
  it('reports explicit save failure instead of claiming all changes saved', async () => {
    autosavePlatformDocument.mockRejectedValueOnce(
      Error('Disk full on explicit save'),
    )
    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Do not lose this')}
      />,
    )
    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    expect(document.body.textContent).toContain('Disk full on explicit save')
    expect(document.body.textContent).not.toContain('All changes saved')
    expect(document.body.textContent).not.toContain('Draft saved — name it')
    expect(agentContext.document?.metadata.title).toBe('Do not lose this')
  })
  it('keeps the old workbook and binding when saving before an open fails', async () => {
    const first = createBlankWorkbook('Keep A'),
      second = createBlankWorkbook('Do not open B')
    readTextFile.mockImplementation(async (path: string) =>
      JSON.stringify(path.startsWith('/A') ? first : second),
    )
    const { root } = render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook()}
        resource={{ path: '/A.sheets' }}
      />,
    )
    await act(async () => {
      await flushAsync()
    })
    await act(async () => editCell('Unsaved A'))
    autosavePlatformDocument.mockRejectedValueOnce(Error('Cannot write A'))
    const handled = vi.fn()
    await act(async () => {
      root.render(
        <PureSheetsShell
          initialDocument={createBlankWorkbook()}
          resource={{ path: '/B.sheets' }}
          onResourceHandled={handled}
        />,
      )
      await flushAsync()
    })
    expect(agentContext.document?.metadata.title).toBe('Keep A')
    expect(agentContext.document?.workbook.sheets[0].cells.A1.value).toBe(
      'Unsaved A',
    )
    expect(agentContext.currentFilePath?.()).toBe('/A.sheets')
    expect(handled).not.toHaveBeenCalled()
    expect(document.body.textContent).toContain('Cannot write A')
  })
  it('does not replace an unsaved workbook when creating its draft fails', async () => {
    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Unsaved predecessor')}
      />,
    )
    createPlatformDraft.mockRejectedValueOnce(
      Error('Draft storage unavailable'),
    )
    await act(async () => editCell('Keep this typing'))
    createPlatformDraft.mockRejectedValueOnce(
      Error('Draft storage unavailable'),
    )
    await act(async () => {
      await expect(
        agentContext.createWorkbook!('Must not replace'),
      ).rejects.toThrow()
    })
    expect(agentContext.document?.metadata.title).toBe('Unsaved predecessor')
    expect(agentContext.document?.workbook.sheets[0].cells.A1.value).toBe(
      'Keep this typing',
    )
    expect(agentContext.currentFilePath?.()).toBe('')
  })
  it('saves the old HTML file as HTML before adopting a package', async () => {
    const first = createBlankWorkbook('Flat A'),
      second = createBlankWorkbook('Package B')
    readTextFile.mockImplementation(async (path: string) =>
      path === '/A.sheets.html'
        ? serializeSheetsHtmlDocument(first)
        : JSON.stringify(second),
    )
    const { root } = render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook()}
        resource={{ path: '/A.sheets.html' }}
      />,
    )
    await act(async () => {
      await flushAsync()
    })
    await act(async () => editCell('Flat edit'))
    await act(async () => {
      root.render(
        <PureSheetsShell
          initialDocument={createBlankWorkbook()}
          resource={{ path: '/B.sheets' }}
        />,
      )
      await flushAsync()
    })
    const request = autosavePlatformDocument.mock.calls[0][0] as {
      path: string
      files: { name: string | null; content: string }[]
    }
    expect(request.path).toBe('/A.sheets.html')
    expect(request.files).toHaveLength(1)
    expect(request.files[0].name).toBeNull()
    expect(
      loadSheetsHtmlDocument(request.files[0].content).workbook.sheets[0].cells
        .A1.value,
    ).toBe('Flat edit')
    expect(agentContext.document?.metadata.title).toBe('Package B')
  })
  it('saves the old package with workbook.json before adopting a legacy flat file', async () => {
    const first = createBlankWorkbook('Package A'),
      second = createBlankWorkbook('Legacy B')
    readTextFile.mockImplementation(async (path: string) => {
      if (path === '/B.sheets/workbook.json') throw Error('ENOTDIR')
      return JSON.stringify(path.startsWith('/A') ? first : second)
    })
    const { root } = render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook()}
        resource={{ path: '/A.sheets' }}
      />,
    )
    await act(async () => {
      await flushAsync()
    })
    await act(async () => editCell('Package edit'))
    await act(async () => {
      root.render(
        <PureSheetsShell
          initialDocument={createBlankWorkbook()}
          resource={{ path: '/B.sheets' }}
        />,
      )
      await flushAsync()
    })
    const request = autosavePlatformDocument.mock.calls[0][0] as {
      path: string
      files: { name: string | null; content: string }[]
    }
    expect(request.path).toBe('/A.sheets')
    expect(request.files.map(file => file.name)).toEqual([
      'manifest.json',
      'workbook.json',
    ])
    expect(
      JSON.parse(request.files[1].content).workbook.sheets[0].cells.A1.value,
    ).toBe('Package edit')
    expect(agentContext.document?.metadata.title).toBe('Legacy B')
  })
  it('New saves its dirty predecessor as a package before detaching', async () => {
    readTextFile.mockResolvedValue(
      JSON.stringify(createBlankWorkbook('Previous')),
    )
    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook()}
        resource={{ path: '/A.sheets' }}
      />,
    )
    await act(async () => {
      await flushAsync()
    })
    await act(async () => editCell('Retain this'))
    await act(async () => {
      window.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'n', metaKey: true }),
      )
      await flushAsync()
    })
    const request = autosavePlatformDocument.mock.calls[0][0] as {
      path: string
      files: { name: string | null; content: string }[]
    }
    expect(request.path).toBe('/A.sheets')
    expect(request.files[1].name).toBe('workbook.json')
    expect(request.files[1].content).toContain('Retain this')
    expect(agentContext.currentFilePath?.()).toBe('')
    expect(agentContext.document?.metadata.title).toBe('Untitled')
  })
  it('commits a pending in-cell edit before saving its current snapshot', async () => {
    const initial = createBlankWorkbook('Pending cell')
    render(<PureSheetsShell initialDocument={initial} />)
    const commit = vi.fn(async () => true)
    const live = {
      ...initial,
      workbook: {
        ...initial.workbook,
        sheets: initial.workbook.sheets.map(sheet => ({
          ...sheet,
          cells: { A1: { value: 'Latest typing', kind: 'text' as const } },
        })),
      },
    }
    const snapshot = vi.fn(async () => {
      expect(commit).toHaveBeenCalledTimes(1)
      return createUniverSnapshot(live)
    })
    await act(async () =>
      surfaceRender.mock.calls.at(-1)![0].onEditorReady({
        isCellEditing: () => true,
        commitEditing: commit,
        flushSnapshot: snapshot,
      } as unknown as UniverEditorBridge),
    )
    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    expect(lastSavedContent()).toContain('Latest typing')
    expect(document.body.textContent).toMatch(/Draft saved|All changes saved/)
  })
  it('rejects a delayed tool mutation from the previous workbook', async () => {
    const initial = createBlankWorkbook('Previous context')
    initial.workbook.sheets[0].rowCount = 4
    render(<PureSheetsShell initialDocument={initial} />)
    const previousContext = agentContext
    await act(async () => {
      await agentContext.createWorkbook!('Current context')
    })
    expect(() =>
      previousContext.setDocument(current => ({
        ...current,
        metadata: { ...current.metadata, title: 'Stale tool overwrite' },
      })),
    ).toThrow('workbook changed')
    expect(agentContext.document?.metadata.title).toBe('Current context')
  })
  it('saves formula-bar typing with Command-S before the field loses focus', async () => {
    const initial = createBlankWorkbook('Formula draft')
    initial.workbook.sheets[0].rowCount = 4
    render(<PureSheetsShell initialDocument={initial} />)
    const input = document.querySelector<HTMLInputElement>(
      'input[aria-label="Formula or value"]',
    )!
    await act(async () => {
      input.focus()
      Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        'value',
      )?.set?.call(input, '=SUM(10,20)')
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
    await act(async () => {
      triggerSave()
      await flushAsync(24)
    })
    expect(lastSavedContent()).toContain('=SUM(10,20)')
    expect(agentContext.document?.workbook.sheets[0].cells.A1.value).toBe(
      '=SUM(10,20)',
    )
  })
  it('refuses a success indication when the editor snapshot cannot be read', async () => {
    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Keep editor content')}
      />,
    )
    await act(async () =>
      surfaceRender.mock.calls.at(-1)![0].onEditorReady({
        isCellEditing: () => false,
        flushSnapshot: async () => {
          throw Error('Editor read failed')
        },
      } as unknown as UniverEditorBridge),
    )
    await act(async () => {
      triggerSave()
      await flushAsync()
    })
    expect(document.body.textContent).toContain('Editor read failed')
    expect(createPlatformDraft).not.toHaveBeenCalled()
    expect(autosavePlatformDocument).not.toHaveBeenCalled()
  })
  it('keeps failed resources retryable and consumes only a successful retry', async () => {
    readTextFile.mockRejectedValue(Error('Permission denied'))
    const handled = vi.fn()
    render(
      <PureSheetsShell
        initialDocument={createBlankWorkbook('Stay here')}
        resource={{ path: '/Retry.sheets' }}
        onResourceHandled={handled}
      />,
    )
    await act(async () => {
      await flushAsync()
    })
    expect(handled).not.toHaveBeenCalled()
    expect(agentContext.document?.metadata.title).toBe('Stay here')
    readTextFile.mockResolvedValue(
      JSON.stringify(createBlankWorkbook('Retry worked')),
    )
    await act(async () => {
      Array.from(document.querySelectorAll('button'))
        .find(button => button.textContent === 'Retry opening workbook')!
        .click()
      await flushAsync()
    })
    expect(handled).toHaveBeenCalledTimes(1)
    expect(agentContext.document?.metadata.title).toBe('Retry worked')
    expect(createPlatformDraft).not.toHaveBeenCalled()
    expect(autosavePlatformDocument).not.toHaveBeenCalled()
  })
})

describe('files the desk hands over', () => {
  it('binds the opened workbook to its tab, so the desk and Share know which document is in front', async () => {
    readTextFile.mockImplementation(async () => JSON.stringify(createBlankWorkbook('Bound')))
    render(
      <PureSheetsShell initialDocument={createBlankWorkbook()} resource={{ path: '/docs/Bound.sheets' }} />,
    )
    await act(async () => {
      await flushAsync()
    })
    expect(agentContext.document?.metadata.title).toBe('Bound')
    expect(vi.mocked(updateCurrentWorkspaceTab)).toHaveBeenCalledWith({ resource: { path: '/docs/Bound.sheets' } })
  })

  it('uses tabs when importing a TSV as a new sheet from the Data menu', async () => {
    openImportFile.mockResolvedValue('/work/demo.tsv')
    readTextFile.mockResolvedValue('name\tnote\nalpha\t1,2,3\n')
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} />)
    const dataMenu = document.querySelector('button[aria-label="Import or export data"]')
    if (!(dataMenu instanceof HTMLButtonElement)) throw new Error('Data menu not found')
    await act(async () => {
      dataMenu.click()
    })
    const importOption = Array.from(document.querySelectorAll('button')).find(
      button => button.textContent === 'Import CSV as new sheet…',
    )
    if (!(importOption instanceof HTMLButtonElement)) throw new Error('Import option not found')
    await act(async () => {
      importOption.click()
      await flushAsync()
    })

    const imported = agentContext.document?.workbook.sheets[1]
    expect(imported?.cells.A2?.value).toBe('alpha')
    expect(imported?.cells.B2?.value).toBe('1,2,3')
    expect(imported?.cells.C2).toBeUndefined()
  })

  it('opens a CSV as a new workbook of one sheet, not as workbook JSON', async () => {
    readTextFile.mockImplementation(async () => 'Item,Cost\nTea,3\n')
    render(
      <PureSheetsShell initialDocument={createBlankWorkbook()} resource={{ path: '/shared/Budget.csv' }} />,
    )
    await act(async () => {
      await flushAsync()
    })
    expect(agentContext.document?.metadata.title).toBe('Budget')
    expect(agentContext.document?.workbook.sheets.map(sheet => sheet.name)).toEqual(['Budget'])
    expect(agentContext.document?.workbook.sheets[0]?.cells.B2?.value).toBe('3')
    expect(document.body.textContent).toContain('Imported Budget.csv')
  })
})

describe('workspace command navigation', () => {
  it('switches command sections with arrow keys without altering the workbook selection', () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook('Navigation')} />)
    const tabs = Array.from(document.querySelectorAll<HTMLButtonElement>('[role="tablist"][aria-label="Spreadsheet tools"] [role="tab"]'))
    const panel = (tab: HTMLButtonElement) => document.getElementById(tab.getAttribute('aria-controls')!)!
    expect(tabs.map(tab => tab.textContent)).toEqual(['Format', 'Data', 'Edit'])
    expect(panel(tabs[0]).hidden).toBe(false)
    expect(panel(tabs[1]).hidden).toBe(true)
    act(() => {
      tabs[0].focus()
      tabs[0].dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true }))
    })
    expect(document.activeElement).toBe(tabs[1])
    expect(tabs[1].getAttribute('aria-selected')).toBe('true')
    expect(panel(tabs[0]).hidden).toBe(true)
    expect(panel(tabs[1]).hidden).toBe(false)
    expect((document.querySelector('[aria-label="Selected range"]') as HTMLInputElement).value).toBe('A1:A1')
    act(() => tabs[1].dispatchEvent(new KeyboardEvent('keydown', { key: 'End', bubbles: true })))
    expect(document.activeElement).toBe(tabs[2])
    expect(panel(tabs[2]).hidden).toBe(false)
  })

  it('focuses find on open and returns focus on Escape while retaining the query', () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook('Search')} />)
    const trigger = document.querySelector<HTMLButtonElement>('[aria-label="Find and replace"]')!
    const input = document.querySelector<HTMLInputElement>('[aria-label="Find cells"]')!
    const region = document.getElementById(trigger.getAttribute('aria-controls')!)!
    expect(region.hidden).toBe(true)
    act(() => trigger.click())
    expect(document.activeElement).toBe(input)
    expect(region.hidden).toBe(false)
    act(() => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set?.call(input, 'forecast')
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
    act(() => input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })))
    expect(region.hidden).toBe(true)
    expect(document.activeElement).toBe(trigger)
    act(() => trigger.click())
    expect(input.value).toBe('forecast')
    expect(document.activeElement).toBe(input)
  })

  it('reflects formatting state and keeps a cancelled sheet rename unchanged', () => {
    const doc = createBlankWorkbook('Formatting')
    doc.workbook.sheets[0].cells.A1 = { value: 'Heading', kind: 'text', style: { bold: true } }
    render(<PureSheetsShell initialDocument={doc} />)
    const bold = document.querySelector<HTMLButtonElement>('[aria-label="Bold"]')!
    expect(bold.getAttribute('aria-pressed')).toBe('true')
    act(() => bold.click())
    expect(bold.getAttribute('aria-pressed')).toBe('false')
    act(() => document.querySelector<HTMLButtonElement>('[aria-label="Rename sheet"]')!.click())
    const input = document.querySelector<HTMLInputElement>('[aria-label="Sheet name"]')!
    expect(input.closest('button')).toBeNull()
    act(() => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set?.call(input, 'Uncommitted')
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
    act(() => input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })))
    expect(document.querySelector('[aria-label="Sheet name"]')).toBeNull()
    expect(document.querySelector('[aria-label="Sheet tabs"]')?.textContent).toContain('Sheet 1')
    expect(document.querySelector('[aria-label="Sheet tabs"]')?.textContent).not.toContain('Uncommitted')
  })
})

describe('live range clipboard publication', () => {
  it('saves the source before copying portable linked HTML and ordinary TSV', async () => {
    const doc = createBlankWorkbook('Linked budget')
    doc.workbook.sheets[0].cells.A1 = { value: '42', kind: 'number' }
    render(<PureSheetsShell initialDocument={doc} />)
    await act(async () => {
      document.querySelector<HTMLButtonElement>('[title="Copy selected range"]')!.click()
      await flushAsync(80)
    })
    expect(writeClipboard).toHaveBeenCalled()
    const [text, html] = writeClipboard.mock.calls.at(-1)!
    expect(text).toBe('42')
    const table = new DOMParser().parseFromString(html, 'text/html').querySelector('figure[data-live-table]')!
    const ref = JSON.parse(table.getAttribute('data-live-table')!)
    expect(ref).toMatchObject({ version: 1, tableId: 'sheet-1', range: 'A1:A1', file: 'workbook.json' })
    expect(ref.path).toMatch(/\.sheets$/)
    expect(JSON.parse(lastSavedContent()).linkedTables.tables[0].cells.A1.text).toBe('42')
  })

  it('keeps copy useful as a static table when saving the source fails', async () => {
    createPlatformDraft.mockRejectedValueOnce(Error('No write access'))
    const doc = createBlankWorkbook('Unsaved')
    doc.workbook.sheets[0].cells.A1 = { value: 'Retained value', kind: 'text' }
    render(<PureSheetsShell initialDocument={doc} />)
    await act(async () => {
      document.querySelector<HTMLButtonElement>('[title="Copy selected range"]')!.click()
      await flushAsync(80)
    })
    const [text, html] = writeClipboard.mock.calls.at(-1)!
    expect(text).toBe('Retained value')
    expect(html).toContain('<table')
    expect(html).not.toContain('data-live-table')
    expect(document.body.textContent).toContain('source could not be linked')
  })

  it('uses the same linked copy path for a canvas copy, but never links a cut', async () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook('Keyboard copy')} />)
    await act(async () => {
      surfaceRender.mock.calls.at(-1)![0].onEditorCopy?.(false)
      await flushAsync(80)
    })
    expect(writeClipboard.mock.calls.at(-1)?.[1]).toContain('data-live-table')
    writeClipboard.mockClear()
    await act(async () => {
      surfaceRender.mock.calls.at(-1)![0].onEditorCopy?.(true)
      await flushAsync()
    })
    expect(writeClipboard).not.toHaveBeenCalled()
  })
})

describe('Excel in and out', () => {
  async function workbookWithMerge() {
    const excel = new ExcelJS.Workbook()
    const sheet = excel.addWorksheet('Plan')
    sheet.addRows([['Quarter one'], ['Cost', 40], ['Total', null]])
    sheet.getCell('B3').value = { formula: 'SUM(B2:B2)', result: 40 }
    sheet.mergeCells('A1:B1')
    const oddsSheet = excel.addWorksheet('Odds')
    oddsSheet.getCell('A1').value = { text: 'site', hyperlink: 'https://pure.science' }
    oddsSheet.getCell('A2').value = 'tilted'
    oddsSheet.getCell('A2').alignment = { textRotation: 45 }
    return Buffer.from(await excel.xlsx.writeBuffer()).toString('base64')
  }

  async function savedWorkbook(): Promise<ExcelJS.Workbook> {
    const [, base64] = writeBinaryFile.mock.calls.at(-1) as [string, string]
    const saved = new ExcelJS.Workbook()
    await saved.xlsx.load(Uint8Array.from(Buffer.from(base64, 'base64')).buffer)
    return saved
  }

  it('opens an Excel workbook and lists what did not come over in the notice', async () => {
    readBinaryFile.mockResolvedValue({ base64: await workbookWithMerge(), truncated: false })
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} />)
    await act(async () => { await flushAsync() })
    await act(async () => { await agentContext.openWorkbook!('/work/plan.xlsx'); await flushAsync() })
    expect(agentContext.document?.workbook.sheets[0]?.merges).toEqual(['A1:B1'])
    expect(agentContext.document?.workbook.sheets[1]?.cells.A1?.hyperlink).toBe('https://pure.science')
    const notice = document.querySelector('[aria-label="Import warnings"]')
    expect(notice?.textContent).toContain('Imported with limitations')
    expect(notice?.textContent).toContain('Odds: rotated text (shown level).')
  })

  it('saves as Excel from the Data menu and from the agent tool through the same writer', async () => {
    readBinaryFile.mockResolvedValue({ base64: await workbookWithMerge(), truncated: false })
    render(<PureSheetsShell initialDocument={createBlankWorkbook()} />)
    await act(async () => { await flushAsync() })
    await act(async () => { await agentContext.openWorkbook!('/work/plan.xlsx'); await flushAsync() })

    chooseSaveFilePath.mockResolvedValue('/work/plan copy.xlsx')
    const dataMenu = document.querySelector('button[aria-label="Import or export data"]')
    if (!(dataMenu instanceof HTMLButtonElement)) throw new Error('Data menu not found')
    await act(async () => { dataMenu.click() })
    const saveOption = Array.from(document.querySelectorAll('button')).find(
      button => button.textContent === 'Save as Excel (.xlsx)…',
    )
    if (!(saveOption instanceof HTMLButtonElement)) throw new Error('Save as Excel option not found')
    await act(async () => { saveOption.click(); await flushAsync(64) })
    await vi.waitFor(() => expect(writeBinaryFile).toHaveBeenCalledTimes(1))
    expect(writeBinaryFile.mock.calls[0][0]).toBe('/work/plan copy.xlsx')
    const fromMenu = await savedWorkbook()
    expect(fromMenu.worksheets.map(sheet => sheet.name)).toEqual(['Plan', 'Odds'])
    expect((fromMenu.getWorksheet('Plan')!.model as { merges: string[] }).merges).toEqual(['A1:B1'])
    expect(fromMenu.getWorksheet('Plan')!.getCell('B3').value).toMatchObject({ formula: 'SUM(B2:B2)', result: 40 })

    fileExists.mockResolvedValue(false)
    let receipt: Awaited<ReturnType<NonNullable<SheetsAgentToolContext['saveAsXlsx']>>> | undefined
    await act(async () => { receipt = await agentContext.saveAsXlsx!('/work/for-finance.xlsx', false) })
    expect(receipt).toEqual({ path: '/work/for-finance.xlsx', sheets: ['Plan', 'Odds'], warnings: [] })
    const fromTool = await savedWorkbook()
    expect(fromTool.worksheets.map(sheet => sheet.name)).toEqual(['Plan', 'Odds'])
    expect((fromTool.getWorksheet('Plan')!.model as { merges: string[] }).merges).toEqual(['A1:B1'])
    expect(fromTool.getWorksheet('Plan')!.getCell('B3').value).toEqual(fromMenu.getWorksheet('Plan')!.getCell('B3').value)
  })

  it('will not replace an existing file unless told to', async () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook('Budget')} />)
    await act(async () => { await flushAsync() })
    fileExists.mockResolvedValue(true)
    await expect(agentContext.saveAsXlsx!('/work/plan.xlsx', false)).rejects.toThrow(/already exists/)
    expect(writeBinaryFile).not.toHaveBeenCalled()
    await expect(agentContext.saveAsXlsx!('/work/plan.csv', true)).rejects.toThrow(/must end in \.xlsx/)
    await act(async () => { await agentContext.saveAsXlsx!('/work/plan.xlsx', true) })
    expect(writeBinaryFile).toHaveBeenCalledWith('/work/plan.xlsx', expect.any(String))
  })
})

describe('Waves 1-5 Parity UX & Power Features', () => {
  function setFieldValue(input: HTMLInputElement, value: string): void {
    const setter = Object.getOwnPropertyDescriptor(
      HTMLInputElement.prototype,
      'value',
    )?.set
    setter?.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  }

  it('opens the Cmd+K Command Palette, filters commands, and executes actions', async () => {
    render(<PureSheetsShell initialDocument={createBlankWorkbook('Palette Test')} />)
    await act(async () => { await flushAsync() })

    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'k', metaKey: true, bubbles: true }))
    })
    const search = document.querySelector<HTMLInputElement>('input[aria-label="Search commands"]')
    expect(search).toBeTruthy()
    await act(async () => {
      setFieldValue(search!, 'named ranges')
    })
    const options = Array.from(document.querySelectorAll<HTMLButtonElement>('[aria-label="Matching commands"] [role="option"]'))
    expect(options.some(o => o.textContent?.includes('Named Ranges'))).toBe(true)
    await act(async () => { options[0].click() })
    expect(document.querySelector('[aria-label="Sheet inspector"]')).toBeTruthy()
  })

  it('merges/unmerges cells, creates named ranges, and builds a live Pivot sheet from the UI', async () => {
    let doc = createBlankWorkbook('Parity Flow')
    let sheet = upsertCell(doc.workbook.sheets[0], 'A1', 'Region')
    sheet = upsertCell(sheet, 'B1', 'Revenue')
    sheet = upsertCell(sheet, 'A2', 'North')
    sheet = upsertCell(sheet, 'B2', '100')
    sheet = upsertCell(sheet, 'A3', 'South')
    sheet = upsertCell(sheet, 'B3', '250')
    doc = { ...doc, workbook: { ...doc.workbook, sheets: [sheet] } }

    render(<PureSheetsShell initialDocument={doc} />)
    await act(async () => { await flushAsync() })

    const rangeInput = document.querySelector<HTMLInputElement>('input[aria-label="Selected range"]')!
    await act(async () => {
      setFieldValue(rangeInput, 'A1:B3')
      rangeInput.dispatchEvent(new FocusEvent('blur', { bubbles: true }))
    })

    // Trigger Pivot Table creation
    const pivotBtn = document.querySelector<HTMLButtonElement>('button[aria-label="Insert Pivot Table"]')
    expect(pivotBtn).toBeTruthy()
    await act(async () => { pivotBtn!.click() })

    expect(agentContext.document?.workbook.sheets.length).toBe(2)
    const pivotSheet = agentContext.document?.workbook.sheets[1]
    expect(pivotSheet?.pivot).toBeTruthy()
    expect(pivotSheet?.cells.A4?.value).toBe('Grand Total')
    expect(pivotSheet?.cells.B4?.value).toBe('350')
  })

  it('shows live function parameter hints and one-click IFERROR fix in the Formula Bar', async () => {
    let doc = createBlankWorkbook('Formula UX')
    let sheet = upsertCell(doc.workbook.sheets[0], 'A1', '10')
    sheet = upsertCell(sheet, 'B1', '0')
    sheet = upsertCell(sheet, 'C1', '=A1/B1')
    doc = { ...doc, workbook: { ...doc.workbook, sheets: [sheet] } }

    render(<PureSheetsShell initialDocument={doc} />)
    await act(async () => { await flushAsync() })

    const cellC1 = document.querySelector<HTMLButtonElement>('button[aria-label="C1"]')!
    await act(async () => { cellC1.click() })

    // Error pill should appear and offer IFERROR fix
    const errPill = Array.from(document.querySelectorAll('button')).find(
      b => b.textContent?.trim() === '#DIV/0!',
    )
    expect(errPill).toBeTruthy()
    await act(async () => { errPill!.click() })
    const fixBtn = Array.from(document.querySelectorAll('button')).find(
      b => b.textContent?.includes('Wrap in IFERROR'),
    )
    expect(fixBtn).toBeTruthy()
    await act(async () => { fixBtn!.click() })
    expect(agentContext.document?.workbook.sheets[0].cells.C1?.value).toBe('=IFERROR(A1/B1, 0)')
  })

  it('toggles Show Formulas (Ctrl+`) and displays raw formulas on the grid and overview strip', async () => {
    let doc = createBlankWorkbook('Show Formulas')
    let sheet = upsertCell(doc.workbook.sheets[0], 'A1', '4')
    sheet = upsertCell(sheet, 'B1', '6')
    sheet = upsertCell(sheet, 'C1', '=A1+B1')
    doc = { ...doc, workbook: { ...doc.workbook, sheets: [sheet] } }

    render(<PureSheetsShell initialDocument={doc} />)
    await act(async () => { await flushAsync() })

    const cellC1 = document.querySelector<HTMLButtonElement>('button[aria-label="C1"]')!
    expect(cellC1.textContent).toBe('10')

    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: '`', ctrlKey: true, bubbles: true }))
    })
    expect(cellC1.textContent).toBe('=A1+B1')
    expect(document.querySelector('[aria-label="Sheet formulas overview"]')?.textContent).toContain('C1:')
  })
})

describe('phone-first layout (≤640px and ?embed=mobile)', () => {
  const originalMatchMedia = window.matchMedia
  const originalUrl = window.location.href

  function setPhone(phone: boolean): void {
    window.matchMedia = ((query: string) => ({
      matches: phone && query.includes('max-width: 640px'),
      media: query,
      onchange: null,
      addEventListener: () => undefined,
      removeEventListener: () => undefined,
      addListener: () => undefined,
      removeListener: () => undefined,
      dispatchEvent: () => false,
    })) as unknown as typeof window.matchMedia
  }

  afterEach(() => {
    window.matchMedia = originalMatchMedia
    window.history.replaceState(null, '', originalUrl)
  })

  function budgetWorkbook() {
    const doc = createBlankWorkbook('Budget')
    let sheet = doc.workbook.sheets[0]
    for (const [key, value] of Object.entries({
      A1: 'Item', B1: 'Qty', A2: 'Pens', B2: '3', A3: 'Paper', B3: '10',
    })) sheet = upsertCell(sheet, key, value)
    return { ...doc, workbook: { ...doc.workbook, sheets: [sheet] } }
  }

  const titleHeader = (container: Element) =>
    (container.querySelector('input[aria-label="Workbook title"]') as HTMLInputElement).closest('header')

  async function typeInto(input: HTMLInputElement, value: string): Promise<void> {
    await act(async () => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set?.call(input, value)
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
  }

  const buttonWithText = (container: Element, text: string) =>
    [...container.querySelectorAll('button')].find(b => b.textContent?.trim() === text) as HTMLButtonElement

  it('keeps the desktop layout on a wide viewport without the embed', async () => {
    setPhone(false)
    const { container } = render(<PureSheetsShell initialDocument={budgetWorkbook()} />)
    await act(async () => { await flushAsync() })
    expect(container.querySelector('[data-testid="mobile-bar"]')).toBeNull()
    expect(container.querySelector('[data-testid="mobile-card-row-editor"]')).toBeNull()
    expect(document.querySelector('[data-mobile-chrome]')).toBeNull()
    expect(titleHeader(container)?.hasAttribute('data-mobile-hidden')).toBe(false)
  })

  it('on a phone: one 48px bar replaces the header and ribbon, and cards are the default view', async () => {
    setPhone(true)
    const { container } = render(<PureSheetsShell initialDocument={budgetWorkbook()} />)
    await act(async () => { await flushAsync() })
    expect(container.querySelector('[data-testid="mobile-bar"]')?.textContent).toContain('Budget')
    expect(titleHeader(container)?.hasAttribute('data-mobile-hidden')).toBe(true)
    expect(window.getComputedStyle(titleHeader(container) as Element).display).toBe('none')
    expect(document.querySelector('[data-mobile-view="cards"]')).not.toBeNull()
    expect(container.querySelectorAll('button[data-row]')).toHaveLength(2)
    // The ribbon stays mounted for when the viewport widens again.
    expect(container.querySelector('input[aria-label="Workbook title"]')).not.toBeNull()
  })

  it('saving a card writes the row back into the active sheet', async () => {
    setPhone(true)
    const { container } = render(<PureSheetsShell initialDocument={budgetWorkbook()} />)
    await act(async () => { await flushAsync() })
    act(() => (container.querySelector('button[data-row="2"]') as HTMLButtonElement).click())
    await typeInto(container.querySelector('input[name="col-1"]') as HTMLInputElement, '=B2*4')
    await act(async () => { buttonWithText(container, 'Save').click(); await flushAsync() })
    const sheet = agentContext.document!.workbook.sheets[0]
    expect(sheet.cells.B3).toMatchObject({ value: '=B2*4', kind: 'formula' })
    expect(sheet.cells.A3.value).toBe('Paper')
  })

  it('+ Add Row appends a new row from the phone', async () => {
    setPhone(true)
    const { container } = render(<PureSheetsShell initialDocument={budgetWorkbook()} />)
    await act(async () => { await flushAsync() })
    act(() => buttonWithText(container, 'Add Row').click())
    await typeInto(container.querySelector('input[name="col-0"]') as HTMLInputElement, 'Tape')
    await act(async () => { buttonWithText(container, 'Save').click(); await flushAsync() })
    expect(agentContext.document!.workbook.sheets[0].cells.A4?.value).toBe('Tape')
    expect(container.querySelectorAll('button[data-row]')).toHaveLength(3)
  })

  it('the Grid / Cards toggle switches views in one tap', async () => {
    setPhone(true)
    const { container } = render(<PureSheetsShell initialDocument={budgetWorkbook()} />)
    await act(async () => { await flushAsync() })
    const toggle = () => container.querySelector('[data-testid="mobile-view-toggle"]') as HTMLButtonElement
    expect(toggle().textContent).toBe('Grid')
    act(() => toggle().click())
    expect(container.querySelector('[data-testid="mobile-card-row-editor"]')).toBeNull()
    expect(document.querySelector('[data-mobile-view="grid"]')).not.toBeNull()
    expect(toggle().textContent).toBe('Cards')
    // Grid view: the ribbon comes back under Tools.
    expect(titleHeader(container)?.hasAttribute('data-mobile-hidden')).toBe(true)
    act(() => (container.querySelector('button[aria-label="Tools"]') as HTMLButtonElement).click())
    expect(titleHeader(container)?.hasAttribute('data-mobile-hidden')).toBe(false)
    act(() => toggle().click())
    expect(container.querySelector('[data-testid="mobile-card-row-editor"]')).not.toBeNull()
  })

  it('?embed=mobile collapses the chrome to the mobile bar even on a wide viewport, grid first', async () => {
    setPhone(false)
    window.history.replaceState(null, '', '/?embed=mobile')
    const { container } = render(<PureSheetsShell initialDocument={budgetWorkbook()} />)
    await act(async () => { await flushAsync() })
    expect(container.querySelector('[data-testid="mobile-bar"]')).not.toBeNull()
    expect(document.querySelector('[data-embed="mobile"]')).not.toBeNull()
    expect(document.querySelector('[data-mobile-view="grid"]')).not.toBeNull()
    expect(titleHeader(container)?.hasAttribute('data-mobile-hidden')).toBe(true)
  })

  it('held beside the room, compact wins over the phone layout', async () => {
    setPhone(true)
    compactInRoom.current = true
    try {
      const { container } = render(<PureSheetsShell initialDocument={budgetWorkbook()} />)
      await act(async () => { await flushAsync() })
      expect(container.querySelector('[data-testid="mobile-bar"]')).toBeNull()
      expect(container.querySelector('[data-testid="mobile-card-row-editor"]')).toBeNull()
    } finally {
      compactInRoom.current = false
    }
  })
})
