import type React from 'react'
import styled from 'styled-components'
import { FolderOpen, LayoutGrid, Rows3, SlidersHorizontal, Undo2 } from 'lucide-react'
import { PlatformIcon } from '@purescience/platform-ui/components/chrome/PlatformIcon'
import { primaryLook, quiet } from '../ui/styles'

export type MobileView = 'cards' | 'grid'

/**
 * The one bar PureSheets draws on a phone or inside PureMobile (`?embed=mobile`):
 * title, Undo, the Cards/Grid switch, the full tool ribbon on demand, and the
 * document switcher. 48px tall; it replaces the desktop header and ribbon.
 */
export function MobileBar({
  title,
  view,
  toolsOpen,
  canUndo,
  onToggleView,
  onToggleTools,
  onUndo,
  onOpenDocuments,
}: {
  title: string
  view: MobileView
  toolsOpen: boolean
  canUndo: boolean
  onToggleView: () => void
  onToggleTools: () => void
  onUndo: () => void
  onOpenDocuments: () => void
}): React.ReactElement {
  const nextView: MobileView = view === 'cards' ? 'grid' : 'cards'
  return (
    <Bar data-testid="mobile-bar" aria-label="PureSheets">
      <Title title={title}>{title || 'Untitled'}</Title>
      <BarButton type="button" aria-label="Undo" title="Undo" disabled={!canUndo} onClick={onUndo}>
        <PlatformIcon icon={Undo2} size={18} />
      </BarButton>
      <BarButton
        type="button"
        aria-label="Open a workbook"
        title="Open a workbook"
        onClick={onOpenDocuments}
      >
        <PlatformIcon icon={FolderOpen} size={18} />
      </BarButton>
      {view === 'grid' && (
        <BarButton
          type="button"
          aria-label="Tools"
          title="Tools"
          aria-pressed={toolsOpen}
          onClick={onToggleTools}
        >
          <PlatformIcon icon={SlidersHorizontal} size={18} />
        </BarButton>
      )}
      <ViewToggle
        type="button"
        data-testid="mobile-view-toggle"
        aria-label={nextView === 'grid' ? 'Show spreadsheet grid' : 'Show row cards'}
        onClick={onToggleView}
      >
        <PlatformIcon icon={nextView === 'grid' ? LayoutGrid : Rows3} size={16} strokeWidth={2.1} />
        {nextView === 'grid' ? 'Grid' : 'Cards'}
      </ViewToggle>
    </Bar>
  )
}

const Bar = styled.header`
  display: flex;
  align-items: center;
  gap: 2px;
  flex: none;
  box-sizing: border-box;
  height: 48px;
  max-height: 48px;
  min-width: 0;
  padding: 0 6px 0 12px;
  border-bottom: 1px solid var(--n-line, var(--pure-chrome-line));
  background: var(--n-sheet, var(--pure-chrome-bar));
  color: var(--n-ink, var(--sheets-ink));
`

const Title = styled.h1`
  flex: 1 1 auto;
  min-width: 0;
  margin: 0 6px 0 0;
  overflow: hidden;
  font-size: 16px;
  font-weight: 600;
  line-height: 1.2;
  text-overflow: ellipsis;
  white-space: nowrap;
`

const BarButton = styled.button`
  display: inline-grid;
  place-items: center;
  flex: none;
  width: 44px;
  height: 44px;
  padding: 0;
  border: 0;
  border-radius: 3px;
  background: transparent;
  color: var(--n-soft, var(--pure-chrome-soft));
  cursor: pointer;

  &:hover:not(:disabled) { background: var(--n-hover, var(--pure-chrome-hover)); color: var(--n-ink, var(--sheets-ink)); }
  &[aria-pressed='true'] { background: var(--n-selected, var(--pure-chrome-selection)); color: var(--n-ink, var(--sheets-ink)); }
  &:disabled { color: var(--n-disabled, var(--pure-chrome-muted)); cursor: default; }
  &:focus-visible { outline: 2px solid var(--p-text, var(--sheets-accent)); outline-offset: -2px; }
`

const ViewToggle = styled.button`
  ${quiet}
  ${primaryLook}
  flex: none;
  height: 44px;
  min-height: 44px;
  min-width: 76px;
  margin-left: 4px;
  padding: 0 12px;
  font-size: 15px;
`
