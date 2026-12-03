import { useEffect, useState } from 'react'
import type React from 'react'
import styled, { css } from 'styled-components'
import { ArrowUpRight, Table2, X } from 'lucide-react'
import { PlatformIcon } from '@purescience/platform-ui/components/chrome/PlatformIcon'
import type { PivotDrillDownResult } from '../lib/pivotEngine'

const DRILLDOWN_PAGE_SIZE = 50

export interface PivotDrillDownDrawerProps {
  result: PivotDrillDownResult
  onJumpToSourceRow: (sheetId: string, rowRange: string) => void
  onClose: () => void
}

export function PivotDrillDownDrawer({
  result,
  onJumpToSourceRow,
  onClose,
}: PivotDrillDownDrawerProps): React.ReactElement {
  const [page, setPage] = useState(0)
  useEffect(() => {
    setPage(0)
  }, [result.pivotCell, result.sourceSheetId, result.rows.length])

  const totalPages = Math.max(
    1,
    Math.ceil(result.rows.length / DRILLDOWN_PAGE_SIZE),
  )
  const safePage = Math.min(page, totalPages - 1)
  const pageStart = safePage * DRILLDOWN_PAGE_SIZE
  const visibleRows = result.rows.slice(
    pageStart,
    pageStart + DRILLDOWN_PAGE_SIZE,
  )

  const groupTitle = result.colLabel
    ? `${result.rowLabel} · ${result.colLabel}`
    : result.rowLabel

  return (
    <Drawer
      role="region"
      aria-label="Pivot cell drill-down"
      data-testid="pivot-drilldown-drawer"
    >
      <Header>
        <TitleBlock>
          <Kicker>
            <PlatformIcon icon={Table2} size={12} />
            Drill-Down · {result.pivotCell}
          </Kicker>
          <SummaryLine>
            <strong>{groupTitle}</strong>
            <span>— {result.valueLabel}:</span>
            <MetricPill>{result.aggregatedValue}</MetricPill>
            <RowCount>
              ({result.rows.length} contributing source row
              {result.rows.length === 1 ? '' : 's'} in {result.sourceSheetName})
            </RowCount>
          </SummaryLine>
        </TitleBlock>
        <CloseBtn
          type="button"
          aria-label="Close drill-down"
          onClick={onClose}
        >
          <PlatformIcon icon={X} size={14} />
        </CloseBtn>
      </Header>

      <TableWrap>
        {result.rows.length === 0 ? (
          <EmptyState>
            <span>
              No source rows contribute to this cell under the current slicer
              filters. Widen or clear a slicer above to include more rows.
            </span>
            <TextBtn type="button" onClick={onClose}>
              Close
            </TextBtn>
          </EmptyState>
        ) : (
          <Table>
            <thead>
              <tr>
                <RowColHead>Row</RowColHead>
                {result.headers.map((header, idx) => (
                  <th key={`${header}-${idx}`}>{header}</th>
                ))}
                <ActionColHead>Source</ActionColHead>
              </tr>
            </thead>
            <tbody>
              {visibleRows.map(row => (
                <tr key={row.rowIndex}>
                  <RowNumCell>#{row.rowNumber}</RowNumCell>
                  {row.values.map((val, idx) => (
                    <td key={idx}>{val || '—'}</td>
                  ))}
                  <ActionCell>
                    <JumpBtn
                      type="button"
                      onClick={() =>
                        onJumpToSourceRow(result.sourceSheetId, row.rowRange)
                      }
                      aria-label={`Jump to ${result.sourceSheetName} row ${row.rowNumber}`}
                      data-testid={`drilldown-jump-row-${row.rowNumber}`}
                    >
                      <span>{row.anchorCell}</span>
                      <PlatformIcon icon={ArrowUpRight} size={11} />
                    </JumpBtn>
                  </ActionCell>
                </tr>
              ))}
            </tbody>
          </Table>
        )}
      </TableWrap>

      {totalPages > 1 && (
        <PagerBar aria-label="Drill-down pagination">
          <span>
            Showing {pageStart + 1}–
            {Math.min(pageStart + DRILLDOWN_PAGE_SIZE, result.rows.length)} of{' '}
            {result.rows.length} rows
          </span>
          <PagerActions>
            <TextBtn
              type="button"
              disabled={safePage === 0}
              onClick={() => setPage(p => Math.max(0, p - 1))}
            >
              Prev
            </TextBtn>
            <TextBtn
              type="button"
              disabled={safePage >= totalPages - 1}
              onClick={() => setPage(p => Math.min(totalPages - 1, p + 1))}
            >
              Next
            </TextBtn>
          </PagerActions>
        </PagerBar>
      )}
    </Drawer>
  )
}

/** 44px targets at phone widths and on touch screens; desktop keeps its dense desk sizes. */
const touch = '@media (max-width: 768px), (pointer: coarse)'

const focusRing = css`
  &:focus-visible {
    outline: 2px solid var(--p-text, var(--sheets-accent));
    outline-offset: -2px;
  }
`

const Drawer = styled.section`
  display: flex;
  flex-direction: column;
  box-sizing: border-box;
  min-width: 0;
  max-width: 100%;
  max-height: 240px;
  border-top: 2px solid var(--p-text, var(--sheets-accent));
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-ink, var(--sheets-ink));

  @media (max-width: 768px) {
    max-height: min(50vh, 340px);
  }
`

const Header = styled.div`
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 8px;
  min-width: 0;
  padding: 6px var(--pure-chrome-inset, 12px);
  border-bottom: 1px solid var(--n-line, var(--pure-chrome-line));
  background: var(--n-panel, var(--pure-chrome-bar));
`

const TitleBlock = styled.div`
  display: grid;
  gap: 2px;
  min-width: 0;
`

const Kicker = styled.div`
  display: inline-flex;
  align-items: center;
  gap: 4px;
  font-size: 10.5px;
  font-weight: 700;
  letter-spacing: 0.05em;
  text-transform: uppercase;
  color: var(--n-faint, var(--pure-chrome-muted));
  font-variant-numeric: tabular-nums;
`

const SummaryLine = styled.div`
  display: flex;
  flex-wrap: wrap;
  align-items: baseline;
  gap: 4px 6px;
  min-width: 0;
  font-size: 12px;
  color: var(--n-soft, var(--pure-chrome-soft));
  overflow-wrap: anywhere;
  strong {
    color: var(--n-ink, var(--sheets-ink));
    font-weight: 600;
  }
`

const MetricPill = styled.span`
  padding: 1px 6px;
  border: 1px solid var(--n-line, var(--pure-chrome-line));
  border-radius: 0;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-ink, var(--sheets-ink));
  font-family: var(--sheets-mono, monospace);
  font-size: 11.5px;
  font-weight: 700;
  font-variant-numeric: tabular-nums;
`

const RowCount = styled.span`
  font-size: 11.5px;
  color: var(--n-faint, var(--pure-chrome-muted));
  font-variant-numeric: tabular-nums;
`

const CloseBtn = styled.button`
  display: inline-grid;
  flex: none;
  place-items: center;
  width: 24px;
  height: 24px;
  border: 0;
  border-radius: 0;
  background: transparent;
  color: var(--n-soft, var(--pure-chrome-soft));
  cursor: pointer;

  &:hover {
    background: var(--n-hover, var(--pure-chrome-hover));
    color: var(--n-ink, var(--sheets-ink));
  }
  ${focusRing}
  ${touch} {
    width: 44px;
    height: 44px;
  }
`

const TableWrap = styled.div`
  flex: 1 1 auto;
  min-width: 0;
  overflow: auto;
  overscroll-behavior: contain;
`

const EmptyState = styled.div`
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding: 14px var(--pure-chrome-inset, 12px);
  font-size: 12px;
  line-height: 1.4;
  color: var(--n-soft, var(--pure-chrome-soft));

  > span {
    flex: 1 1 220px;
    min-width: 0;
  }
`

const TextBtn = styled.button`
  height: 24px;
  padding: 0 10px;
  border: 1px solid var(--n-btn-line, var(--pure-chrome-line));
  border-radius: 2px;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-ink, var(--sheets-ink));
  font-size: 11.5px;
  font-weight: 600;
  cursor: pointer;

  &:hover {
    background: var(--n-hover, var(--pure-chrome-hover));
  }
  ${focusRing}
  ${touch} {
    min-height: 44px;
  }
`

const Table = styled.table`
  width: 100%;
  border-collapse: collapse;
  font-size: 12px;
  font-variant-numeric: tabular-nums;

  thead th {
    position: sticky;
    top: 0;
    z-index: 1;
    padding: 5px 8px;
    border-bottom: 1px solid var(--n-line, var(--pure-chrome-line));
    background: var(--n-panel, var(--pure-chrome-bar));
    color: var(--n-soft, var(--pure-chrome-soft));
    font-size: 11px;
    font-weight: 700;
    text-align: left;
    white-space: nowrap;
  }

  tbody tr {
    border-bottom: 1px solid var(--n-fence, var(--pure-chrome-fence));
  }

  tbody tr:nth-child(even) {
    background: var(--n-zebra, transparent);
  }

  tbody tr:hover {
    background: var(--n-hover, var(--pure-chrome-hover));
  }

  tbody td {
    padding: 4px 8px;
    color: var(--n-ink, var(--sheets-ink));
    max-width: 220px;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
`

const RowColHead = styled.th`
  width: 56px;
`

const ActionColHead = styled.th`
  width: 84px;
  text-align: right;
`

const RowNumCell = styled.td`
  font-family: var(--sheets-mono, monospace);
  font-size: 11px;
  font-variant-numeric: tabular-nums;
  color: var(--n-faint, var(--pure-chrome-muted));
`

const ActionCell = styled.td`
  text-align: right;

  /* Beats the table's ellipsis rule so the jump button is never clipped. */
  &&& {
    overflow: visible;
  }
`

const JumpBtn = styled.button`
  display: inline-flex;
  align-items: center;
  gap: 3px;
  height: 22px;
  padding: 0 6px;
  border: 1px solid var(--n-btn-line, var(--pure-chrome-line));
  border-radius: 2px;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--p-text, var(--sheets-accent));
  font-family: var(--sheets-mono, monospace);
  font-size: 11px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
  cursor: pointer;

  &:hover {
    background: var(--p-chosen, var(--pure-chrome-selection));
  }
  ${focusRing}
  ${touch} {
    min-height: 44px;
    padding: 0 10px;
  }
`

const PagerBar = styled.div`
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding: 4px 12px;
  border-top: 1px solid var(--n-line, var(--pure-chrome-line));
  background: var(--n-panel, var(--pure-chrome-bar));
  color: var(--n-soft, var(--pure-chrome-soft));
  font-size: 11.5px;
  font-variant-numeric: tabular-nums;
`

const PagerActions = styled.div`
  display: inline-flex;
  gap: 4px;
`
