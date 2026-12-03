// @vitest-environment happy-dom
import { act } from 'react'
import type React from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createBlankSheet, lockRange, upsertCell } from '../lib/workbookModel'
import type { WorkbookSheet } from '../types'
import { MobileCardRowEditor, type MobileEditState } from './MobileCardRowEditor'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const roots: Root[] = []
afterEach(() => {
  for (const root of roots.splice(0)) act(() => root.unmount())
  document.body.innerHTML = ''
})

function sheetFrom(cells: Record<string, string>, id = 's1'): WorkbookSheet {
  let sheet = createBlankSheet(id, 'Sheet1')
  for (const [key, value] of Object.entries(cells)) sheet = upsertCell(sheet, key, value)
  return sheet
}

const budget = (): WorkbookSheet =>
  sheetFrom({
    A1: 'Item', B1: 'Qty', C1: 'Price', D1: 'Total',
    A2: 'Pens', B2: '3', C2: '2', D2: '=B2*C2',
    A3: 'Paper', B3: '10', C3: 'n/a',
  })

function mount(sheet: WorkbookSheet, onSaveRow = vi.fn()) {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  roots.push(root)
  act(() => root.render(<MobileCardRowEditor sheet={sheet} onSaveRow={onSaveRow} />))
  return {
    container,
    onSaveRow,
    rerender: (next: WorkbookSheet) =>
      act(() => root.render(<MobileCardRowEditor sheet={next} onSaveRow={onSaveRow} />)),
  }
}

function type(input: HTMLInputElement, value: string): void {
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set?.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

function click(element: Element | null): void {
  if (!(element instanceof HTMLElement)) throw new Error('element not found')
  act(() => element.click())
}

const cards = (c: HTMLElement) => [...c.querySelectorAll<HTMLButtonElement>('button[data-row]')]
const field = (c: HTMLElement, column: number) =>
  c.querySelector<HTMLInputElement>(`input[name="col-${column}"]`)!
const button = (c: HTMLElement, text: string) =>
  [...c.querySelectorAll('button')].find(b => b.textContent?.trim() === text) ?? null

describe('MobileCardRowEditor', () => {
  it('shows one card per data row with a row badge, title and computed values', () => {
    const { container } = mount(budget())
    const list = cards(container)
    expect(list.map(b => b.dataset.row)).toEqual(['1', '2'])
    expect(list[0].getAttribute('aria-label')).toBe('Edit row 2: Pens')
    expect(list[0].textContent).toContain('2')
    expect(list[0].textContent).toContain('Pens')
    expect(list[0].textContent).toContain('Total')
    expect(list[0].textContent).toContain('ƒx6')
    expect(list[0].textContent).not.toContain('=B2*C2')
  })

  it('filters cards from a 16px search field', () => {
    const { container } = mount(budget())
    const search = container.querySelector<HTMLInputElement>('input[aria-label="Search rows"]')!
    type(search, 'paper')
    expect(cards(container).map(b => b.dataset.row)).toEqual(['2'])
    type(search, 'nothing')
    expect(cards(container)).toHaveLength(0)
    expect(container.textContent).toContain('No rows match')
    click(container.querySelector('button[aria-label="Clear search"]'))
    expect(cards(container)).toHaveLength(2)
  })

  it('opens a row editor with one field per column, showing formula source and result', () => {
    const { container } = mount(budget())
    click(cards(container)[0])
    const dialog = container.querySelector('[role="dialog"]')!
    expect(dialog.textContent).toContain('Row 2')
    expect(field(container, 0).value).toBe('Pens')
    expect(field(container, 3).value).toBe('=B2*C2')
    expect(container.querySelector('[aria-label="Total result"]')?.textContent).toBe('= 6')
    expect(dialog.querySelectorAll('input')).toHaveLength(4)
  })

  it('saves the edited row back through onSaveRow and closes', () => {
    const { container, onSaveRow } = mount(budget())
    click(cards(container)[1])
    type(field(container, 2), '4.5')
    click(button(container, 'Save'))
    expect(onSaveRow).toHaveBeenCalledWith(2, { 2: '4.5' })
    expect(container.querySelector('[role="dialog"]')).toBeNull()
  })

  it('saves only dirty columns, so a live edit to another column of the open row survives', () => {
    const { container, onSaveRow, rerender } = mount(budget())
    click(cards(container)[0])
    // An agent rewrites A2 while the card is open.
    rerender(upsertCell(budget(), 'A2', 'Markers'))
    type(field(container, 1), '9')
    click(button(container, 'Save'))
    expect(onSaveRow).toHaveBeenCalledWith(1, { 1: '9' })
  })

  it('cancel discards edits and never writes', () => {
    const { container, onSaveRow } = mount(budget())
    click(cards(container)[0])
    type(field(container, 0), 'Changed')
    click(button(container, 'Cancel'))
    expect(onSaveRow).not.toHaveBeenCalled()
    expect(container.querySelector('[role="dialog"]')).toBeNull()
  })

  it('does not write when Save is pressed with nothing changed', () => {
    const { container, onSaveRow } = mount(budget())
    click(cards(container)[0])
    click(button(container, 'Save'))
    expect(onSaveRow).not.toHaveBeenCalled()
  })

  it('+ Add Row appends under the last used row', () => {
    const { container, onSaveRow } = mount(budget())
    click(button(container, 'Add Row'))
    expect(container.querySelector('[role="dialog"]')?.textContent).toContain('New row 4')
    type(field(container, 0), 'Tape')
    type(field(container, 1), '2')
    click(button(container, 'Save'))
    expect(onSaveRow).toHaveBeenCalledWith(3, { 0: 'Tape', 1: '2' })
  })

  it('an empty sheet offers a header row first', () => {
    const { container, onSaveRow } = mount(createBlankSheet('e', 'Empty'))
    expect(container.textContent).toContain('This sheet is empty.')
    click(button(container, 'Add Header'))
    expect(container.querySelector('[role="dialog"]')?.textContent).toContain('New header row')
    type(field(container, 0), 'Name')
    click(button(container, 'Save'))
    expect(onSaveRow).toHaveBeenCalledWith(0, { 0: 'Name' })
  })

  it('a header-only sheet says there are no rows yet', () => {
    const { container } = mount(sheetFrom({ A1: 'Name' }))
    expect(container.textContent).toContain('No rows yet.')
    expect(button(container, 'Add Row')).not.toBeNull()
  })

  it('reflects live sheet updates and closes the editor on a sheet switch', () => {
    const { container, rerender } = mount(budget())
    rerender(upsertCell(budget(), 'A4', 'Glue'))
    expect(cards(container).map(b => b.dataset.row)).toEqual(['1', '2', '3'])
    click(cards(container)[0])
    expect(container.querySelector('[role="dialog"]')).not.toBeNull()
    rerender(sheetFrom({ A1: 'Other', A2: 'row' }, 's2'))
    expect(container.querySelector('[role="dialog"]')).toBeNull()
    expect(cards(container).map(b => b.dataset.row)).toEqual(['1'])
  })

  it('marks locked fields read-only with a Locked badge and a protection note', () => {
    const { container } = mount(lockRange(budget(), 'B2:B2'))
    click(cards(container)[0])
    expect(field(container, 1).readOnly).toBe(true)
    expect(field(container, 0).readOnly).toBe(false)
    expect(container.querySelector('[data-testid="locked-1"]')?.textContent).toContain('Locked')
    expect(container.querySelector('[role="note"]')?.textContent).toContain('protected')
  })

  it('keeps the editor open with an inline notice when Save hits locked cells', async () => {
    const onSaveRow = vi.fn(() => ({ locked: ['B2'] }))
    const { container } = mount(budget(), onSaveRow)
    click(cards(container)[0])
    type(field(container, 0), 'Pencils')
    type(field(container, 1), '9')
    await act(async () => {
      button(container, 'Save')!.dispatchEvent(new MouseEvent('click', { bubbles: true }))
    })
    expect(container.querySelector('[role="dialog"]')).not.toBeNull()
    const notice = container.querySelector('[data-testid="mobile-row-notice"]')?.textContent ?? ''
    expect(notice).toContain('B2 is protected')
    expect(notice).toContain('other changes were saved')
    // A retry sends only what is still outstanding (B2), not the saved A2.
    await act(async () => {
      button(container, 'Save')!.dispatchEvent(new MouseEvent('click', { bubbles: true }))
    })
    expect(onSaveRow).toHaveBeenLastCalledWith(1, { 1: '9' })
  })

  it('keeps the editor open and shows the reason when an async save fails', async () => {
    const onSaveRow = vi.fn(async () => ({ error: 'The sheet changed before the row finished saving.' }))
    const { container } = mount(budget(), onSaveRow)
    click(cards(container)[0])
    type(field(container, 1), '9')
    await act(async () => {
      button(container, 'Save')!.dispatchEvent(new MouseEvent('click', { bubbles: true }))
    })
    expect(container.querySelector('[role="dialog"]')).not.toBeNull()
    expect(container.querySelector('[role="alert"]')?.textContent).toContain('sheet changed')
    expect(field(container, 1).value).toBe('9')
  })

  it('a lifted edit state survives unmount and remount (crossing the 640px breakpoint)', () => {
    let state: MobileEditState | null = null
    const setState = (next: React.SetStateAction<MobileEditState | null>): void => {
      state = typeof next === 'function' ? next(state) : next
      render()
    }
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    roots.push(root)
    let shown = true
    const render = (): void =>
      act(() =>
        root.render(
          shown ? (
            <MobileCardRowEditor
              sheet={budget()}
              onSaveRow={vi.fn()}
              editState={state}
              onEditStateChange={setState}
            />
          ) : (
            <div />
          ),
        ),
      )
    render()
    click(cards(container)[0])
    type(field(container, 0), 'Unsaved')
    shown = false
    render()
    expect(container.querySelector('[role="dialog"]')).toBeNull()
    shown = true
    render()
    expect(container.querySelector('[role="dialog"]')).not.toBeNull()
    expect(field(container, 0).value).toBe('Unsaved')
  })

  it('Escape closes the editor', () => {
    const { container } = mount(budget())
    click(cards(container)[0])
    const dialog = container.querySelector('[role="dialog"]')!
    act(() => {
      dialog.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(container.querySelector('[role="dialog"]')).toBeNull()
  })
})
