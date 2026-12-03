import type React from 'react'
import styled, { css } from 'styled-components'
import {
  Filter,
  Pause,
  Radio,
  RefreshCw,
  SlidersHorizontal,
  Table2,
  Unlink,
} from 'lucide-react'
import { PlatformIcon } from '@purescience/platform-ui/components/chrome/PlatformIcon'
import type { PivotDefinition, PivotFieldRef } from '../types'
import type { PivotDrillDownResult, PivotSlicerGroup } from '../lib/pivotEngine'

export interface PivotSlicerBarProps {
  pivot: PivotDefinition
  sourceSheetName: string | undefined
  stale: boolean
  slicers: PivotSlicerGroup[]
  selectedDrillDown: PivotDrillDownResult | null
  drillDownOpen: boolean
  onToggleAutoRefresh: () => void
  onRefresh: () => void
  onDetach: () => void
  onConfigure: () => void
  onToggleSlicerValue: (
    field: PivotFieldRef,
    value: string,
    allValues: string[],
  ) => void
  onSelectAllSlicer: (columnIndex: number) => void
  onClearSlicer: (field: PivotFieldRef) => void
  onOpenDrillDown: () => void
}

export function PivotSlicerBar({
  pivot,
  sourceSheetName,
  stale,
  slicers,
  selectedDrillDown,
  drillDownOpen,
  onToggleAutoRefresh,
  onRefresh,
  onDetach,
  onConfigure,
  onToggleSlicerValue,
  onSelectAllSlicer,
  onClearSlicer,
  onOpenDrillDown,
}: PivotSlicerBarProps): React.ReactElement {
  const autoRefresh = pivot.autoRefresh !== false
  const activeFilterCount = (pivot.filters ?? []).length

  return (
    <Wrapper aria-label="Pivot table status" data-testid="pivot-slicer-bar">
      <TopRow>
        <StatusCluster>
          <LiveBadge
            $state={!sourceSheetName ? 'error' : stale ? 'warn' : autoRefresh ? 'live' : 'paused'}
            title={
              !sourceSheetName
                ? 'Source sheet was deleted'
                : stale
                ? 'Source changed since last refresh'
                : autoRefresh
                ? 'Automatically recomputes when source cells change'
                : 'Auto-refresh paused — click Refresh to update'
            }
          >
            <PlatformIcon
              icon={autoRefresh && !stale ? Radio : Pause}
              size={11}
            />
            {!sourceSheetName
              ? 'Source missing'
              : stale
              ? 'Stale'
              : autoRefresh
              ? 'Live Sync'
              : 'Manual'}
          </LiveBadge>
          <SourceMeta>
            <strong>Pivot View</strong> from{' '}
            <code>
              {sourceSheetName ?? 'deleted sheet'}!{pivot.sourceRange}
            </code>
            {activeFilterCount > 0 && (
              <FilterCount>
                · {activeFilterCount} slicer filter
                {activeFilterCount === 1 ? '' : 's'} active
              </FilterCount>
            )}
          </SourceMeta>
        </StatusCluster>

        <ActionCluster>
          {selectedDrillDown && (
            <ActionBtn
              type="button"
              $accent={!drillDownOpen}
              aria-pressed={drillDownOpen}
              onClick={onOpenDrillDown}
              data-testid="pivot-drilldown-trigger"
            >
              <PlatformIcon icon={Table2} size={12} />
              Inspect {selectedDrillDown.rows.length} row
              {selectedDrillDown.rows.length === 1 ? '' : 's'}
            </ActionBtn>
          )}
          <ActionBtn
            type="button"
            aria-pressed={autoRefresh}
            onClick={onToggleAutoRefresh}
            title={
              autoRefresh
                ? 'Pause automatic recomputation on source edits'
                : 'Enable automatic recomputation on source edits'
            }
            data-testid="pivot-autosync-toggle"
          >
            <PlatformIcon icon={autoRefresh ? Radio : Pause} size={12} />
            {autoRefresh ? 'Live' : 'Paused'}
          </ActionBtn>
          <ActionBtn
            type="button"
            onClick={onRefresh}
            disabled={!sourceSheetName}
            data-testid="pivot-refresh-btn"
          >
            <PlatformIcon icon={RefreshCw} size={12} />
            Refresh
          </ActionBtn>
          <ActionBtn
            type="button"
            onClick={onDetach}
            title="Convert this pivot into a regular editable sheet with its current values"
            data-testid="pivot-detach-btn"
          >
            <PlatformIcon icon={Unlink} size={12} />
            Detach
          </ActionBtn>
          <ActionBtn type="button" onClick={onConfigure}>
            <PlatformIcon icon={SlidersHorizontal} size={12} />
            Configure
          </ActionBtn>
        </ActionCluster>
      </TopRow>

      {(!sourceSheetName || stale) && (
        <Notice
          role="status"
          $tone={!sourceSheetName ? 'error' : 'warn'}
          data-testid="pivot-source-notice"
        >
          <NoticeText>
            {!sourceSheetName ? (
              <>
                <strong>Source sheet was deleted.</strong> These values are
                frozen at the last refresh and can no longer update. Detach to
                keep them as a regular, editable sheet.
              </>
            ) : (
              <>
                <strong>Source data changed since the last refresh.</strong>{' '}
                Totals below may be out of date.
              </>
            )}
          </NoticeText>
          <NoticeActions>
            {!sourceSheetName ? (
              <ActionBtn type="button" $accent onClick={onDetach}>
                <PlatformIcon icon={Unlink} size={12} />
                Detach values
              </ActionBtn>
            ) : (
              <>
                <ActionBtn type="button" $accent onClick={onRefresh}>
                  <PlatformIcon icon={RefreshCw} size={12} />
                  Refresh now
                </ActionBtn>
                {!autoRefresh && (
                  <ActionBtn type="button" onClick={onToggleAutoRefresh}>
                    <PlatformIcon icon={Radio} size={12} />
                    Turn on Live Sync
                  </ActionBtn>
                )}
              </>
            )}
          </NoticeActions>
        </Notice>
      )}

      {slicers.length > 0 && (
        <SlicerStrip aria-label="Pivot field slicers">
          {slicers.map(group => {
            const fieldRef: PivotFieldRef = {
              columnIndex: group.columnIndex,
              label: group.label,
            }
            const allValues = group.options.map(o => o.value)
            return (
              <SlicerCard
                key={group.columnIndex}
                role="group"
                aria-label={`${group.label} slicer`}
                data-testid={`pivot-slicer-${group.columnIndex}`}
              >
                <SlicerHead>
                  <SlicerTitle>
                    <PlatformIcon icon={Filter} size={11} />
                    <span>{group.label}</span>
                    <SlicerSummary>
                      {group.allSelected
                        ? `All (${group.totalDistinct})`
                        : `${group.selectedCount}/${group.totalDistinct}`}
                    </SlicerSummary>
                  </SlicerTitle>
                  <SlicerMiniActions>
                    <MiniTextBtn
                      type="button"
                      disabled={group.allSelected}
                      aria-label={`Select all ${group.label}`}
                      onClick={() => onSelectAllSlicer(group.columnIndex)}
                    >
                      All
                    </MiniTextBtn>
                    <MiniTextBtn
                      type="button"
                      disabled={group.selectedCount === 0}
                      aria-label={`Clear ${group.label} selection`}
                      onClick={() => onClearSlicer(fieldRef)}
                    >
                      Clear
                    </MiniTextBtn>
                  </SlicerMiniActions>
                </SlicerHead>
                <ChipRow>
                  {group.options.map(opt => (
                    <SlicerChip
                      key={opt.value}
                      type="button"
                      aria-pressed={opt.selected}
                      $selected={opt.selected}
                      $empty={opt.matchCount === 0}
                      onClick={() =>
                        onToggleSlicerValue(fieldRef, opt.value, allValues)
                      }
                    >
                      <ChipLabel>{opt.value}</ChipLabel>
                      <ChipCount $selected={opt.selected}>
                        {opt.matchCount}
                      </ChipCount>
                    </SlicerChip>
                  ))}
                </ChipRow>
              </SlicerCard>
            )
          })}
        </SlicerStrip>
      )}
    </Wrapper>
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

const Wrapper = styled.section`
  display: grid;
  gap: 6px;
  box-sizing: border-box;
  min-width: 0;
  max-width: 100%;
  padding: 6px var(--pure-chrome-inset, 12px);
  border-bottom: 1px solid var(--n-line, var(--pure-chrome-line));
  background: var(--n-panel, var(--pure-chrome-well));
  color: var(--n-ink, var(--sheets-ink));
  font-size: 12px;
  overflow-x: hidden;
`

const TopRow = styled.div`
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  min-width: 0;
`

const Notice = styled.div<{ $tone: 'warn' | 'error' }>`
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 6px 10px;
  min-width: 0;
  padding: 5px 8px;
  border: 1px solid
    ${({ $tone }) =>
      $tone === 'error'
        ? 'var(--p-failed-mark, var(--platform-colors-semantic-red-border))'
        : 'var(--b-amber, var(--platform-colors-semantic-orange-border))'};
  border-left-width: 3px;
  border-radius: 0;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-soft, var(--pure-chrome-soft));
  line-height: 1.4;

  strong {
    color: ${({ $tone }) =>
      $tone === 'error'
        ? 'var(--p-failed-text, var(--platform-colors-semantic-red-text))'
        : 'var(--p-needs-you-text, var(--platform-colors-semantic-orange-text))'};
    font-weight: 700;
  }
`

const NoticeText = styled.span`
  flex: 1 1 220px;
  min-width: 0;
`

const NoticeActions = styled.div`
  display: inline-flex;
  flex-wrap: wrap;
  gap: 4px;
`

const StatusCluster = styled.div`
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
  min-width: 0;
`

const LiveBadge = styled.span<{ $state: 'live' | 'paused' | 'warn' | 'error' }>`
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 20px;
  padding: 0 6px;
  border: 1px solid
    ${({ $state }) =>
      $state === 'live'
        ? 'var(--p-done-mark, var(--platform-colors-semantic-green-border))'
        : $state === 'warn'
        ? 'var(--b-amber, var(--platform-colors-semantic-orange-border))'
        : $state === 'error'
        ? 'var(--p-failed-mark, var(--platform-colors-semantic-red-border))'
        : 'var(--n-line, var(--pure-chrome-line))'};
  border-radius: 0;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: ${({ $state }) =>
    $state === 'live'
      ? 'var(--p-done-text, var(--platform-colors-semantic-green-text))'
      : $state === 'warn'
      ? 'var(--p-needs-you-text, var(--platform-colors-semantic-orange-text))'
      : $state === 'error'
      ? 'var(--p-failed-text, var(--platform-colors-semantic-red-text))'
      : 'var(--n-soft, var(--pure-chrome-soft))'};
  flex: none;
  font-size: 10.5px;
  font-weight: 700;
  letter-spacing: 0.03em;
  text-transform: uppercase;
  white-space: nowrap;
`

const SourceMeta = styled.span`
  min-width: 0;
  color: var(--n-soft, var(--pure-chrome-soft));
  font-size: 12px;
  overflow-wrap: anywhere;
  strong {
    color: var(--n-ink, var(--sheets-ink));
    font-weight: 600;
  }
  code {
    font-family: var(--sheets-mono, monospace);
    font-size: 11.5px;
    font-variant-numeric: tabular-nums;
    color: var(--n-ink, var(--sheets-ink));
  }
`

const FilterCount = styled.span`
  margin-left: 4px;
  color: var(--p-text, var(--sheets-accent));
  font-weight: 600;
  font-variant-numeric: tabular-nums;
`

const ActionCluster = styled.div`
  display: inline-flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 4px;
  min-width: 0;
`

const ActionBtn = styled.button<{ $accent?: boolean }>`
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 24px;
  padding: 0 8px;
  border: 1px solid
    ${({ $accent }) =>
      $accent
        ? 'var(--p-text, var(--pure-chrome-accent))'
        : 'var(--n-btn-line, var(--pure-chrome-line))'};
  border-radius: 2px;
  background: ${({ $accent }) =>
    $accent
      ? 'var(--p-text, var(--pure-chrome-accent))'
      : 'var(--n-sheet, var(--pure-chrome-surface))'};
  color: ${({ $accent }) =>
    $accent
      ? 'var(--p-on-text, var(--pure-chrome-on-accent))'
      : 'var(--n-ink, var(--sheets-ink))'};
  font-size: 11.5px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
  cursor: pointer;

  &:hover:not(:disabled) {
    background: ${({ $accent }) =>
      $accent
        ? 'var(--p-deep, var(--pure-chrome-accent))'
        : 'var(--n-hover, var(--pure-chrome-hover))'};
  }
  /* A toggle that is on is pressed, not selected: grey with ink (styles.ts). */
  &[aria-pressed='true'] {
    background: var(--n-selected, var(--pure-chrome-selection));
  }
  &:disabled {
    opacity: 0.45;
    cursor: default;
  }
  ${focusRing}
  ${touch} {
    min-height: 44px;
    padding: 0 12px;
  }
`

const SlicerStrip = styled.div`
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  min-width: 0;
  padding-top: 6px;
  border-top: 1px solid var(--n-fence, var(--pure-chrome-fence));
`

const SlicerCard = styled.div`
  display: grid;
  gap: 5px;
  box-sizing: border-box;
  min-width: min(180px, 100%);
  max-width: 100%;
  flex: 1 1 220px;
  padding: 6px 8px;
  border: 1px solid var(--n-fence, var(--pure-chrome-line));
  border-radius: 0;
  background: var(--n-sheet, var(--pure-chrome-surface));
`

const SlicerHead = styled.div`
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
  min-width: 0;
`

const SlicerTitle = styled.div`
  display: inline-flex;
  align-items: center;
  gap: 4px;
  min-width: 0;
  font-size: 11px;
  font-weight: 700;
  color: var(--n-ink, var(--sheets-ink));
  text-transform: uppercase;
  letter-spacing: 0.04em;

  > span:first-of-type {
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
`

const SlicerSummary = styled.span`
  flex: none;
  font-family: var(--sheets-mono, monospace);
  font-size: 10.5px;
  font-weight: 500;
  font-variant-numeric: tabular-nums;
  text-transform: none;
  letter-spacing: 0;
  color: var(--n-faint, var(--pure-chrome-muted));
`

const SlicerMiniActions = styled.div`
  display: inline-flex;
  flex: none;
  gap: 4px;
`

const MiniTextBtn = styled.button`
  height: 18px;
  padding: 0 5px;
  border: 1px solid var(--n-fence, var(--pure-chrome-line));
  border-radius: 0;
  background: var(--n-panel, var(--pure-chrome-well));
  color: var(--n-soft, var(--pure-chrome-soft));
  font-size: 10px;
  font-weight: 600;
  cursor: pointer;

  &:hover:not(:disabled) {
    background: var(--n-hover, var(--pure-chrome-hover));
    color: var(--n-ink, var(--sheets-ink));
  }
  &:disabled {
    opacity: 0.4;
    cursor: default;
  }
  ${focusRing}
  ${touch} {
    min-width: 44px;
    min-height: 44px;
    font-size: 11.5px;
  }
`

const ChipRow = styled.div`
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
  min-width: 0;
`

const SlicerChip = styled.button<{ $selected: boolean; $empty: boolean }>`
  display: inline-flex;
  align-items: center;
  gap: 5px;
  height: 22px;
  padding: 0 6px;
  border: 1px solid
    ${({ $selected }) =>
      $selected
        ? 'var(--p-text, var(--sheets-accent))'
        : 'var(--n-line, var(--pure-chrome-line))'};
  border-radius: 0;
  background: ${({ $selected }) =>
    $selected
      ? 'var(--p-chosen, var(--pure-chrome-selection))'
      : 'var(--n-sheet, var(--pure-chrome-surface))'};
  box-shadow: ${({ $selected }) =>
    $selected ? 'var(--p-chosen-edge, none)' : 'none'};
  color: var(--n-ink, var(--sheets-ink));
  opacity: ${({ $empty, $selected }) => ($empty && !$selected ? 0.55 : 1)};
  max-width: 100%;
  min-width: 0;
  font-size: 11.5px;
  font-weight: 500;
  cursor: pointer;

  &:hover {
    background: ${({ $selected }) =>
      $selected
        ? 'var(--p-chosen, var(--pure-chrome-selection))'
        : 'var(--n-hover, var(--pure-chrome-hover))'};
  }
  ${focusRing}
  ${touch} {
    min-height: 44px;
    padding: 0 10px;
  }
`

const ChipLabel = styled.span`
  min-width: 0;
  max-width: 140px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
`

const ChipCount = styled.span<{ $selected: boolean }>`
  flex: none;
  font-family: var(--sheets-mono, monospace);
  font-size: 10px;
  font-variant-numeric: tabular-nums;
  color: ${({ $selected }) =>
    $selected
      ? 'var(--n-ink, var(--sheets-ink))'
      : 'var(--n-faint, var(--pure-chrome-muted))'};
`
