import { useEffect, useId, useMemo, useRef, useState } from 'react'
import type React from 'react'
import styled from 'styled-components'
import { ChevronLeft, Plus, Search, X } from 'lucide-react'
import { PlatformIcon } from '@purescience/platform-ui/components/chrome/PlatformIcon'
import type { WorkbookSheet } from '../types'
import type { FormulaWorkbook } from '../lib/workbookModel'
import {
  filterMobileRows,
  previewMobileRow,
  readMobileTable,
  type MobileField,
} from '../lib/mobileRows'
import { quiet, primaryLook } from '../ui/styles'

type Editing =
  | { mode: 'row'; row: number }
  | { mode: 'new'; row: number }
  | { mode: 'header'; row: 0 }

export interface MobileCardRowEditorProps {
  sheet: WorkbookSheet
  workbook?: FormulaWorkbook
  /**
   * Write one row back to the sheet. `values` maps column index → stored text
   * (a leading `=` is a formula). Only called when something changed.
   */
  onSaveRow: (row: number, values: Record<number, string>) => void
  /** Optional: disables editing (a workbook load or switch is under way). */
  disabled?: boolean
}

/**
 * The phone view of a sheet: row 0 is the header, each row under it a card.
 * Tap a card to edit every field in a slide-over; Save writes the row back to
 * the active sheet through `onSaveRow` (the shell routes that through Univer).
 */
export function MobileCardRowEditor({
  sheet,
  workbook,
  onSaveRow,
  disabled = false,
}: MobileCardRowEditorProps): React.ReactElement {
  const table = useMemo(() => readMobileTable(sheet, workbook), [sheet, workbook])
  const [query, setQuery] = useState('')
  const [editing, setEditing] = useState<Editing | null>(null)
  const [draft, setDraft] = useState<Record<number, string>>({})
  const visibleRows = useMemo(() => filterMobileRows(table.rows, query), [table.rows, query])
  const titleId = useId()
  const firstFieldRef = useRef<HTMLInputElement | null>(null)

  // A sheet switch closes an open editor: its row belongs to the old sheet.
  useEffect(() => {
    setEditing(null)
    setQuery('')
  }, [sheet.id])

  useEffect(() => {
    if (editing) firstFieldRef.current?.focus({ preventScroll: true })
  }, [editing])

  const fields: MobileField[] = table.fields
  const editingRow =
    editing?.mode === 'row' ? table.rows.find(entry => entry.row === editing.row) : undefined

  function openRow(row: number): void {
    const entry = table.rows.find(r => r.row === row)
    const next: Record<number, string> = {}
    for (const f of fields) next[f.column] = entry?.cells.find(c => c.column === f.column)?.raw ?? ''
    setDraft(next)
    setEditing({ mode: 'row', row })
  }

  function openNew(): void {
    const next: Record<number, string> = {}
    for (const f of fields) next[f.column] = ''
    setDraft(next)
    setEditing(table.hasHeader ? { mode: 'new', row: table.appendRow } : { mode: 'header', row: 0 })
  }

  function cancel(): void {
    setEditing(null)
    setDraft({})
  }

  function save(): void {
    if (!editing) return
    const original: Record<number, string> = {}
    for (const f of fields) original[f.column] = editingRow?.cells.find(c => c.column === f.column)?.raw ?? ''
    const changed = fields.some(f => (draft[f.column] ?? '') !== original[f.column])
    if (changed) onSaveRow(editing.row, { ...draft })
    cancel()
  }

  const editorTitle =
    editing?.mode === 'header'
      ? 'New header row'
      : editing?.mode === 'new'
      ? `New row ${editing.row + 1}`
      : editing
      ? `Row ${editing.row + 1}`
      : ''

  return (
    <Root data-testid="mobile-card-row-editor" aria-label={`${sheet.name} rows`}>
      <Toolbar>
        <SearchField>
          <PlatformIcon icon={Search} size={16} />
          <SearchInput
            type="search"
            inputMode="search"
            aria-label="Search rows"
            placeholder={`Search ${table.rows.length} row${table.rows.length === 1 ? '' : 's'}`}
            value={query}
            onChange={event => setQuery(event.currentTarget.value)}
          />
          {query && (
            <ClearButton type="button" aria-label="Clear search" onClick={() => setQuery('')}>
              <PlatformIcon icon={X} size={16} />
            </ClearButton>
          )}
        </SearchField>
        <AddRowButton type="button" onClick={openNew} disabled={disabled}>
          <PlatformIcon icon={Plus} size={16} strokeWidth={2.2} />
          {table.hasHeader ? 'Add Row' : 'Add Header'}
        </AddRowButton>
      </Toolbar>

      <CardList role="list" aria-label="Rows">
        {!table.hasHeader && table.rows.length === 0 && (
          <Empty role="status">
            <strong>This sheet is empty.</strong>
            <span>Add a header row to name your columns, then add rows.</span>
          </Empty>
        )}
        {table.hasHeader && table.rows.length === 0 && (
          <Empty role="status">
            <strong>No rows yet.</strong>
            <span>Tap Add Row to add the first one.</span>
          </Empty>
        )}
        {table.rows.length > 0 && visibleRows.length === 0 && (
          <Empty role="status">
            <strong>No rows match “{query.trim()}”.</strong>
          </Empty>
        )}
        {visibleRows.map(entry => {
          const preview = previewMobileRow(entry, fields)
          return (
            <li key={entry.row} role="listitem">
              <Card
                type="button"
                data-row={entry.row}
                aria-label={`Edit row ${entry.row + 1}${preview.title ? `: ${preview.title}` : ''}`}
                onClick={() => openRow(entry.row)}
              >
                <RowBadge aria-hidden="true">{entry.row + 1}</RowBadge>
                <CardBody>
                  <CardTitle>{preview.title || '(blank)'}</CardTitle>
                  {preview.details.map(detail => (
                    <CardDetail key={detail.label}>
                      <span>{detail.label}</span>
                      <b>
                        {detail.formula && <FxTag aria-label="formula">ƒx</FxTag>}
                        {detail.value}
                      </b>
                    </CardDetail>
                  ))}
                </CardBody>
              </Card>
            </li>
          )
        })}
      </CardList>

      {editing && (
        <Editor
          role="dialog"
          aria-modal="true"
          aria-labelledby={titleId}
          onKeyDown={event => {
            if (event.key === 'Escape') {
              event.preventDefault()
              cancel()
            }
          }}
        >
          <EditorHead>
            <BackButton type="button" aria-label="Back to rows" onClick={cancel}>
              <PlatformIcon icon={ChevronLeft} size={20} />
            </BackButton>
            <EditorTitle id={titleId}>{editorTitle}</EditorTitle>
          </EditorHead>
          <EditorForm
            onSubmit={event => {
              event.preventDefault()
              save()
            }}
          >
            <Fields>
              {fields.map((f, index) => {
                const cell = editingRow?.cells.find(c => c.column === f.column)
                const value = draft[f.column] ?? ''
                const showResult =
                  cell?.kind === 'formula' && value === cell.raw && cell.display !== cell.raw
                const inputId = `${titleId}-field-${f.column}`
                return (
                  <Field key={f.column}>
                    <FieldLabel htmlFor={inputId}>
                      <span>{editing.mode === 'header' ? `Column ${f.letter} name` : f.label}</span>
                      <small>{f.letter}{editing.row + 1}</small>
                    </FieldLabel>
                    <FieldInput
                      ref={index === 0 ? firstFieldRef : undefined}
                      id={inputId}
                      name={`col-${f.column}`}
                      value={value}
                      $formula={value.trim().startsWith('=')}
                      autoComplete="off"
                      enterKeyHint={index === fields.length - 1 ? 'done' : 'next'}
                      onChange={event => {
                        const next = event.currentTarget.value
                        setDraft(current => ({ ...current, [f.column]: next }))
                      }}
                    />
                    {showResult && (
                      <FormulaResult aria-label={`${f.label} result`}>= {cell.display}</FormulaResult>
                    )}
                  </Field>
                )
              })}
            </Fields>
            <EditorActions>
              <CancelButton type="button" onClick={cancel}>
                Cancel
              </CancelButton>
              <SaveButton type="submit" disabled={disabled}>
                Save
              </SaveButton>
            </EditorActions>
          </EditorForm>
        </Editor>
      )}
    </Root>
  )
}

/* Touch rules: every control is ≥44px tall and every field is 16px (so iOS never zooms on focus). */
const TOUCH = '44px'

/* Sits over the (still mounted, hidden) Univer grid: its own stacking context,
   above Univer's positioned canvas layers, on a solid themed ground so no grid
   line ever shows through (Light, Dark and Sepia all define these tokens; the
   last fallback keeps it opaque if none do). */
const Root = styled.section`
  position: absolute;
  inset: 0;
  z-index: 40;
  isolation: isolate;
  display: flex;
  flex-direction: column;
  min-width: 0;
  overflow: hidden;
  background: var(
    --n-ground,
    var(--n-surface, var(--platform-colors-background, var(--platform-colors-bg, #ffffff)))
  );
  color: var(--n-ink, var(--sheets-ink));
`

const Toolbar = styled.div`
  display: flex;
  gap: 8px;
  align-items: center;
  flex: none;
  padding: 8px 12px;
  border-bottom: 1px solid var(--n-line, var(--pure-chrome-line));
  background: var(--n-sheet, var(--pure-chrome-surface));
  min-width: 0;
`

const SearchField = styled.label`
  display: flex;
  flex: 1 1 auto;
  align-items: center;
  gap: 6px;
  box-sizing: border-box;
  min-width: 0;
  min-height: ${TOUCH};
  padding: 0 4px 0 10px;
  border: 1px solid var(--n-btn-line, var(--pure-chrome-line));
  border-radius: 3px;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-faint, var(--pure-chrome-muted));

  &:focus-within {
    outline: 2px solid var(--p-text, var(--sheets-accent));
    outline-offset: -1px;
  }
`

const SearchInput = styled.input`
  flex: 1 1 auto;
  min-width: 0;
  height: 42px;
  padding: 0;
  border: 0;
  background: transparent;
  color: var(--n-ink, var(--sheets-ink));
  font: inherit;
  font-size: 16px;
  outline: none;

  &::placeholder { color: var(--n-faint, var(--pure-chrome-muted)); }
  &::-webkit-search-cancel-button { display: none; }
`

const ClearButton = styled.button`
  display: inline-grid;
  place-items: center;
  flex: none;
  width: ${TOUCH};
  height: 42px;
  padding: 0;
  border: 0;
  background: transparent;
  color: var(--n-soft, var(--pure-chrome-soft));
  cursor: pointer;
`

const AddRowButton = styled.button`
  ${quiet}
  ${primaryLook}
  flex: none;
  height: ${TOUCH};
  min-height: ${TOUCH};
  padding: 0 14px;
  font-size: 15px;
`

const CardList = styled.ul`
  flex: 1 1 auto;
  min-height: 0;
  margin: 0;
  padding: 10px 12px calc(16px + env(safe-area-inset-bottom, 0px));
  overflow-x: hidden;
  overflow-y: auto;
  overscroll-behavior: contain;
  -webkit-overflow-scrolling: touch;
  list-style: none;
  display: flex;
  flex-direction: column;
  gap: 8px;

  > li { min-width: 0; }
`

const Card = styled.button`
  display: grid;
  grid-template-columns: auto minmax(0, 1fr);
  gap: 12px;
  align-items: start;
  box-sizing: border-box;
  width: 100%;
  min-height: 56px;
  padding: 12px;
  border: 1px solid var(--n-line, var(--pure-chrome-line));
  border-radius: 4px;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: inherit;
  font: inherit;
  text-align: left;
  cursor: pointer;

  &:hover { background: var(--n-hover, var(--pure-chrome-hover)); }
  &:active { background: var(--n-selected, var(--pure-chrome-selection)); }
  &:focus-visible { outline: 2px solid var(--p-text, var(--sheets-accent)); outline-offset: 2px; }
`

const RowBadge = styled.span`
  display: inline-grid;
  place-items: center;
  box-sizing: border-box;
  min-width: 32px;
  height: 24px;
  padding: 0 6px;
  border: 1px solid var(--n-line, var(--pure-chrome-line));
  border-radius: 3px;
  background: var(--n-panel, var(--pure-chrome-well));
  color: var(--n-soft, var(--pure-chrome-soft));
  font-family: var(--sheets-mono, var(--platform-typography-font-family-mono));
  font-size: 12px;
  font-weight: 600;
`

const CardBody = styled.span`
  display: grid;
  gap: 4px;
  min-width: 0;
`

const CardTitle = styled.span`
  overflow: hidden;
  color: var(--n-ink, var(--sheets-ink));
  font-size: 16px;
  font-weight: 600;
  line-height: 1.3;
  text-overflow: ellipsis;
  white-space: nowrap;
`

const CardDetail = styled.span`
  display: flex;
  gap: 8px;
  min-width: 0;
  font-size: 14px;
  line-height: 1.35;

  > span {
    flex: 0 1 auto;
    max-width: 45%;
    overflow: hidden;
    color: var(--n-faint, var(--pure-chrome-muted));
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  > b {
    flex: 1 1 auto;
    min-width: 0;
    overflow: hidden;
    color: var(--n-soft, var(--pure-chrome-soft));
    font-weight: 500;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
`

const FxTag = styled.i`
  margin-right: 4px;
  color: var(--p-text, var(--sheets-accent));
  font-family: var(--sheets-mono, var(--platform-typography-font-family-mono));
  font-size: 11px;
  font-style: italic;
  font-weight: 700;
`

const Empty = styled.li`
  display: grid;
  gap: 4px;
  padding: 24px 12px;
  color: var(--n-soft, var(--pure-chrome-soft));
  font-size: 15px;
  text-align: center;

  strong { color: var(--n-ink, var(--sheets-ink)); }
`

const Editor = styled.div`
  position: absolute;
  inset: 0;
  z-index: 2;
  display: flex;
  flex-direction: column;
  min-width: 0;
  background: var(--n-sheet, var(--pure-chrome-surface));
  animation: ps-mobile-slide-in 160ms ease-out;

  @keyframes ps-mobile-slide-in {
    from { transform: translateX(16px); opacity: 0; }
    to { transform: none; opacity: 1; }
  }
  @media (prefers-reduced-motion: reduce) { animation: none; }
`

const EditorHead = styled.div`
  display: flex;
  align-items: center;
  gap: 4px;
  flex: none;
  min-height: 48px;
  padding: 0 8px 0 4px;
  border-bottom: 1px solid var(--n-line, var(--pure-chrome-line));
`

const BackButton = styled.button`
  display: inline-grid;
  place-items: center;
  width: ${TOUCH};
  height: ${TOUCH};
  padding: 0;
  border: 0;
  background: transparent;
  color: var(--n-ink, var(--sheets-ink));
  cursor: pointer;
`

const EditorTitle = styled.h2`
  margin: 0;
  overflow: hidden;
  font-size: 16px;
  font-weight: 600;
  text-overflow: ellipsis;
  white-space: nowrap;
`

const EditorForm = styled.form`
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  min-height: 0;
  margin: 0;
`

const Fields = styled.div`
  flex: 1 1 auto;
  min-height: 0;
  padding: 12px;
  overflow-x: hidden;
  overflow-y: auto;
  overscroll-behavior: contain;
  display: grid;
  align-content: start;
  gap: 14px;
`

const Field = styled.div`
  display: grid;
  gap: 6px;
  min-width: 0;
`

const FieldLabel = styled.label`
  display: flex;
  justify-content: space-between;
  gap: 8px;
  min-width: 0;
  color: var(--n-soft, var(--pure-chrome-soft));
  font-size: 13px;
  font-weight: 600;

  > span { min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  > small {
    flex: none;
    color: var(--n-faint, var(--pure-chrome-muted));
    font-family: var(--sheets-mono, var(--platform-typography-font-family-mono));
    font-size: 11px;
    font-weight: 500;
  }
`

const FieldInput = styled.input<{ $formula?: boolean }>`
  box-sizing: border-box;
  width: 100%;
  min-width: 0;
  min-height: ${TOUCH};
  padding: 10px 12px;
  border: 1px solid var(--n-btn-line, var(--pure-chrome-line));
  border-radius: 3px;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-ink, var(--sheets-ink));
  font-family: ${({ $formula }) =>
    $formula ? 'var(--sheets-mono, var(--platform-typography-font-family-mono))' : 'inherit'};
  font-size: 16px;

  &:focus { outline: 2px solid var(--p-text, var(--sheets-accent)); outline-offset: -1px; }
`

const FormulaResult = styled.span`
  color: var(--n-faint, var(--pure-chrome-muted));
  font-family: var(--sheets-mono, var(--platform-typography-font-family-mono));
  font-size: 13px;
  overflow-wrap: anywhere;
`

const EditorActions = styled.div`
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 10px;
  flex: none;
  padding: 10px 12px calc(10px + env(safe-area-inset-bottom, 0px));
  border-top: 1px solid var(--n-line, var(--pure-chrome-line));
  background: var(--n-panel, var(--pure-chrome-well));
`

const CancelButton = styled.button`
  ${quiet}
  height: ${TOUCH};
  min-height: ${TOUCH};
  font-size: 15px;
`

const SaveButton = styled.button`
  ${quiet}
  ${primaryLook}
  height: ${TOUCH};
  min-height: ${TOUCH};
  font-size: 15px;
`
