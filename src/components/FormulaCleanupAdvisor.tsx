import { useEffect, useMemo, useRef, useState } from 'react'
import type React from 'react'
import styled, { css } from 'styled-components'
import {
  AlertTriangle,
  Check,
  Eraser,
  Lock,
  RefreshCw,
  RotateCcw,
  ShieldCheck,
  Sparkles,
  Wand2,
} from 'lucide-react'
import { PlatformIcon } from '@purescience/platform-ui/components/chrome/PlatformIcon'
import type { WorkbookSheet } from '../types'
import type { FormulaWorkbook } from '../lib/workbookModel'
import {
  assertLoopbackUrl,
  DEFAULT_OLLAMA_ENDPOINT,
  LoopbackSecurityError,
  probeLocalOllama,
  type LocalOllamaProbeResult,
} from '../lib/localOllamaClient'
import {
  analyzeSheetCleanup,
  buildFormulaProposalWithLocalOllama,
  type SheetProposal,
} from '../lib/sheetAdvisorEngine'

export interface FormulaCleanupAdvisorProps {
  sheet: WorkbookSheet
  workbook: FormulaWorkbook
  selectedCell: string
  appliedProposals: SheetProposal[]
  onApplyProposal: (proposal: SheetProposal) => {
    appliedCount: number
    skippedLockedCells: string[]
    staleReason?: string
  }
  onRevertProposal: (proposal: SheetProposal) => {
    revertedCount: number
    conflictReason?: string
  }
  onJumpToCell: (sheetId: string, rangeOrCell: string) => void
}

const EXAMPLE_PROMPTS = [
  'sum column C where column A is Engineering',
  'average of Revenue',
  'lookup Price by SKU',
  'running total of Amount',
  'percentage of total Revenue',
]

export function FormulaCleanupAdvisor({
  sheet,
  workbook,
  selectedCell,
  appliedProposals,
  onApplyProposal,
  onRevertProposal,
  onJumpToCell,
}: FormulaCleanupAdvisorProps): React.ReactElement {
  const [endpoint, setEndpoint] = useState(DEFAULT_OLLAMA_ENDPOINT)
  const [endpointError, setEndpointError] = useState<string | null>(null)
  const [useOllama, setUseOllama] = useState(false)
  const [ollamaStatus, setOllamaStatus] =
    useState<LocalOllamaProbeResult | null>(null)
  const [probing, setProbing] = useState(false)

  // Formula builder state
  const [prompt, setPrompt] = useState('')
  const [targetCell, setTargetCell] = useState(selectedCell)
  const [buildingFormula, setBuildingFormula] = useState(false)
  const [formulaProposal, setFormulaProposal] = useState<SheetProposal | null>(
    null,
  )
  const [formulaError, setFormulaError] = useState<string | null>(null)
  const [lockedNotice, setLockedNotice] = useState<string[] | null>(null)
  const [conflictNotice, setConflictNotice] = useState<string | null>(null)

  // Cleanup scan state
  const [scanTick, setScanTick] = useState(0)
  const [expandedDiffId, setExpandedDiffId] = useState<string | null>(null)
  const requestSeqRef = useRef(0)

  useEffect(() => {
    setTargetCell(selectedCell)
  }, [selectedCell])

  // Clear formula preview and cancel any in-flight Ollama response when switching sheets
  useEffect(() => {
    requestSeqRef.current += 1
    setFormulaProposal(null)
    setFormulaError(null)
    setLockedNotice(null)
    setConflictNotice(null)
    setBuildingFormula(false)
  }, [sheet.id])

  // Auto-scan cleanup proposals deterministically (100% offline, instant)
  const cleanupProposals = useMemo(
    () => analyzeSheetCleanup(sheet, workbook),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [sheet, workbook, scanTick],
  )

  const sheetAppliedProposals = useMemo(
    () => appliedProposals.filter(p => p.sheetId === sheet.id),
    [appliedProposals, sheet.id],
  )

  async function handleProbeOllama(): Promise<void> {
    setEndpointError(null)
    try {
      assertLoopbackUrl(endpoint.trim())
    } catch (error) {
      setEndpointError(
        error instanceof LoopbackSecurityError
          ? error.message
          : 'Endpoint must be a local loopback URL (127.0.0.1, localhost, or [::1]).',
      )
      setOllamaStatus(null)
      return
    }

    setProbing(true)
    try {
      const result = await probeLocalOllama({ endpoint: endpoint.trim() })
      setOllamaStatus(result)
      if (result.available) setUseOllama(true)
    } catch (error) {
      setEndpointError(
        error instanceof Error ? error.message : String(error),
      )
      setOllamaStatus(null)
    } finally {
      setProbing(false)
    }
  }

  async function handleBuildFormula(
    overridePrompt?: string,
  ): Promise<void> {
    const query = (overridePrompt ?? prompt).trim()
    if (!query) return
    setFormulaError(null)
    setEndpointError(null)
    setLockedNotice(null)

    if (useOllama) {
      try {
        assertLoopbackUrl(endpoint.trim())
      } catch (error) {
        setEndpointError(
          error instanceof Error ? error.message : String(error),
        )
        return
      }
    }

    const seq = ++requestSeqRef.current
    setBuildingFormula(true)
    try {
      const next = await buildFormulaProposalWithLocalOllama(sheet, query, {
        targetCell: targetCell.trim() || selectedCell,
        workbook,
        useOllama,
        ollama: useOllama
          ? {
              endpoint: endpoint.trim(),
              model: ollamaStatus?.preferredModel,
            }
          : undefined,
      })
      if (seq !== requestSeqRef.current) return
      setFormulaProposal(next)
      setExpandedDiffId(next.id)
    } catch (error) {
      if (seq !== requestSeqRef.current) return
      if (error instanceof LoopbackSecurityError) {
        setEndpointError(error.message)
      } else {
        setFormulaError(
          error instanceof Error ? error.message : String(error),
        )
      }
    } finally {
      if (seq === requestSeqRef.current) {
        setBuildingFormula(false)
      }
    }
  }

  function handleApply(proposal: SheetProposal): void {
    setLockedNotice(null)
    setConflictNotice(null)
    const result = onApplyProposal(proposal)
    if (result.staleReason) {
      setConflictNotice(result.staleReason)
      setScanTick(t => t + 1)
      return
    }
    if (result.skippedLockedCells.length > 0) {
      setLockedNotice(result.skippedLockedCells)
    }
    if (result.appliedCount > 0 && formulaProposal?.id === proposal.id) {
      setFormulaProposal(null)
    }
  }

  function handleRevert(proposal: SheetProposal): void {
    setConflictNotice(null)
    const result = onRevertProposal(proposal)
    if (result.conflictReason) {
      setConflictNotice(result.conflictReason)
    }
  }

  return (
    <Root data-testid="formula-cleanup-advisor">
      <LocalStatusCard>
        <StatusTop>
          <PrivacyBadge>
            <PlatformIcon icon={ShieldCheck} size={12} />
            Local-Only Engine
          </PrivacyBadge>
          <StatusText>
            {ollamaStatus?.available
              ? `Ollama ready · ${ollamaStatus.preferredModel}`
              : 'Offline deterministic'}
          </StatusText>
        </StatusTop>
        <EndpointRow>
          <EndpointInput
            value={endpoint}
            onChange={e => {
              setEndpoint(e.currentTarget.value)
              setEndpointError(null)
              setOllamaStatus(null)
            }}
            aria-label="Local Ollama endpoint"
            placeholder="http://127.0.0.1:11434"
          />
          <QuietBtn
            type="button"
            onClick={() => void handleProbeOllama()}
            disabled={probing}
          >
            <PlatformIcon icon={RefreshCw} size={11} />
            {probing ? 'Checking…' : 'Probe'}
          </QuietBtn>
        </EndpointRow>
        <ToggleRow>
          <label>
            <input
              type="checkbox"
              checked={useOllama}
              onChange={e => setUseOllama(e.currentTarget.checked)}
            />
            <span>Enhance formulas with local Ollama when available</span>
          </label>
        </ToggleRow>
        {endpointError && (
          <ErrorBox role="alert" data-testid="advisor-loopback-error">
            <PlatformIcon icon={AlertTriangle} size={12} />
            <NoticeBody>
              <span>{endpointError}</span>
              <NoticeHint>
                Only this device (127.0.0.1, localhost or [::1]) is allowed,
                so sheet data never leaves your machine. Offline formulas keep
                working meanwhile.
              </NoticeHint>
              <NoticeActions>
                <QuietBtn
                  type="button"
                  onClick={() => {
                    setEndpoint(DEFAULT_OLLAMA_ENDPOINT)
                    setEndpointError(null)
                  }}
                >
                  <PlatformIcon icon={RotateCcw} size={11} />
                  Reset to {DEFAULT_OLLAMA_ENDPOINT}
                </QuietBtn>
              </NoticeActions>
            </NoticeBody>
          </ErrorBox>
        )}
        {ollamaStatus && !ollamaStatus.available && !endpointError && (
          <HintText>
            {ollamaStatus.reason} Start Ollama on this device, then check
            again. Offline deterministic formulas still work.
          </HintText>
        )}
      </LocalStatusCard>

      <Block aria-label="Natural-language formula builder">
        <BlockHead>
          <BlockTitle>
            <PlatformIcon icon={Sparkles} size={12} />
            Formula Builder
          </BlockTitle>
          <TargetCellInput
            value={targetCell}
            onChange={e => setTargetCell(e.currentTarget.value.toUpperCase())}
            aria-label="Formula target cell"
            title="Target cell for generated formula"
          />
        </BlockHead>

        <PromptRow>
          <PromptInput
            value={prompt}
            onChange={e => setPrompt(e.currentTarget.value)}
            onKeyDown={e => {
              if (e.key === 'Enter') {
                e.preventDefault()
                void handleBuildFormula()
              }
            }}
            placeholder='e.g. "sum column C where column A is Engineering"'
            aria-label="Describe a formula in plain English"
            data-testid="advisor-formula-input"
          />
          <PrimaryBtn
            type="button"
            disabled={!prompt.trim() || buildingFormula}
            onClick={() => void handleBuildFormula()}
            data-testid="advisor-build-formula-btn"
          >
            <PlatformIcon icon={Wand2} size={12} />
            Build
          </PrimaryBtn>
        </PromptRow>

        <ExampleRow>
          {EXAMPLE_PROMPTS.map(ex => (
            <ExampleChip
              key={ex}
              type="button"
              onClick={() => {
                setPrompt(ex)
                void handleBuildFormula(ex)
              }}
            >
              {ex}
            </ExampleChip>
          ))}
        </ExampleRow>

        {formulaError && (
          <ErrorBox role="alert">
            <PlatformIcon icon={AlertTriangle} size={12} />
            <NoticeBody>
              <span>{formulaError}</span>
              <NoticeHint>
                Rephrase using column letters or header names, or start from
                one of the examples above.
              </NoticeHint>
            </NoticeBody>
          </ErrorBox>
        )}

        {formulaProposal && (
          <ProposalCard data-testid="advisor-formula-proposal">
            <ProposalHead>
              <ProposalTitle>{formulaProposal.title}</ProposalTitle>
              <SourcePill>
                {formulaProposal.source === 'ollama-local'
                  ? formulaProposal.model ?? 'Ollama'
                  : 'Offline'}
              </SourcePill>
            </ProposalHead>
            <FormulaPreviewBox>
              <code>{formulaProposal.formula}</code>
              {formulaProposal.previewResult !== undefined &&
                formulaProposal.previewResult !== '' && (
                  <PreviewMetric>
                    = {formulaProposal.previewResult}
                  </PreviewMetric>
                )}
            </FormulaPreviewBox>
            <ProposalDesc>{formulaProposal.explanation}</ProposalDesc>
            <DiffPreviewList diffs={formulaProposal.diffs} />
            <ProposalActions>
              <PrimaryBtn
                type="button"
                onClick={() => handleApply(formulaProposal)}
                data-testid="advisor-apply-formula-btn"
              >
                <PlatformIcon icon={Check} size={12} />
                Apply ({formulaProposal.diffs.length} cell
                {formulaProposal.diffs.length === 1 ? '' : 's'})
              </PrimaryBtn>
              <QuietBtn
                type="button"
                onClick={() => setFormulaProposal(null)}
              >
                Dismiss
              </QuietBtn>
            </ProposalActions>
          </ProposalCard>
        )}
      </Block>

      <Block aria-label="Sheet cleanup advisor">
        <BlockHead>
          <BlockTitle>
            <PlatformIcon icon={Eraser} size={12} />
            Cleanup Advisor ({cleanupProposals.length})
          </BlockTitle>
          <QuietBtn
            type="button"
            onClick={() => setScanTick(t => t + 1)}
            data-testid="advisor-rescan-btn"
          >
            <PlatformIcon icon={RefreshCw} size={11} />
            Rescan
          </QuietBtn>
        </BlockHead>

        {conflictNotice && (
          <WarnBox role="alert" data-testid="advisor-conflict-notice">
            <PlatformIcon icon={AlertTriangle} size={12} />
            <NoticeBody>
              <span>{conflictNotice}</span>
              <NoticeActions>
                <QuietBtn
                  type="button"
                  onClick={() => {
                    setConflictNotice(null)
                    setScanTick(t => t + 1)
                  }}
                >
                  Dismiss
                </QuietBtn>
              </NoticeActions>
            </NoticeBody>
          </WarnBox>
        )}

        {lockedNotice && lockedNotice.length > 0 && (
          <WarnBox role="alert">
            <PlatformIcon icon={Lock} size={12} />
            <NoticeBody>
              <span>
                <strong>
                  Skipped protected cells ({lockedNotice.slice(0, 5).join(', ')}
                  {lockedNotice.length > 5 ? '…' : ''})
                </strong>{' '}
                — unlock range to modify, then apply again.
              </span>
              <NoticeActions>
                <QuietBtn
                  type="button"
                  onClick={() => onJumpToCell(sheet.id, lockedNotice[0])}
                >
                  Go to {lockedNotice[0]}
                </QuietBtn>
                <QuietBtn type="button" onClick={() => setLockedNotice(null)}>
                  Dismiss
                </QuietBtn>
              </NoticeActions>
            </NoticeBody>
          </WarnBox>
        )}

        {cleanupProposals.length === 0 ? (
          <CleanEmpty>
            No whitespace, date, currency, or duplicate-row issues detected on{' '}
            <strong>{sheet.name}</strong>.
          </CleanEmpty>
        ) : (
          <ProposalList>
            {cleanupProposals.map(prop => {
              const expanded = expandedDiffId === prop.id
              return (
                <ProposalCard
                  key={prop.id}
                  data-testid={`advisor-cleanup-${prop.kind}`}
                >
                  <ProposalHead>
                    <ProposalTitle>{prop.title}</ProposalTitle>
                    <CountTag>{prop.diffs.length} diff{prop.diffs.length === 1 ? '' : 's'}</CountTag>
                  </ProposalHead>
                  <ProposalDesc>{prop.summary}</ProposalDesc>
                  {prop.duplicateGroups && prop.duplicateGroups.length > 0 && (
                    <DupRowList>
                      {prop.duplicateGroups.map((g, idx) => (
                        <DupBadge key={idx}>
                          {g.kind === 'exact' ? 'Exact' : 'Key'} dup: Row{' '}
                          {g.duplicateRowNumbers.join(', ')} = Row{' '}
                          {g.primaryRowNumber} ({g.keySummary})
                        </DupBadge>
                      ))}
                    </DupRowList>
                  )}
                  <DiffPreviewList
                    diffs={expanded ? prop.diffs : prop.diffs.slice(0, 3)}
                    onJump={cell => onJumpToCell(sheet.id, cell)}
                  />
                  {prop.diffs.length > 3 && (
                    <ToggleDiffBtn
                      type="button"
                      onClick={() =>
                        setExpandedDiffId(expanded ? null : prop.id)
                      }
                    >
                      {expanded
                        ? 'Show fewer diffs'
                        : `Show all ${prop.diffs.length} cell diffs`}
                    </ToggleDiffBtn>
                  )}
                  {prop.reviewOnly ? (
                    <HintText>
                      Distinct rows share a key value — click a cell above to
                      inspect and resolve manually. No rows are auto-deleted.
                    </HintText>
                  ) : (
                    <ProposalActions>
                      <PrimaryBtn
                        type="button"
                        onClick={() => handleApply(prop)}
                        data-testid={`advisor-apply-${prop.kind}`}
                      >
                        <PlatformIcon icon={Check} size={12} />
                        Apply cleanup
                      </PrimaryBtn>
                    </ProposalActions>
                  )}
                </ProposalCard>
              )
            })}
          </ProposalList>
        )}
      </Block>

      {sheetAppliedProposals.length > 0 && (
        <Block aria-label="Applied proposals (reversible)">
          <BlockHead>
            <BlockTitle>
              <PlatformIcon icon={RotateCcw} size={12} />
              Applied & Reversible ({sheetAppliedProposals.length})
            </BlockTitle>
          </BlockHead>
          <ProposalList>
            {sheetAppliedProposals.map(applied => (
              <AppliedCard
                key={applied.id}
                data-testid={`advisor-applied-${applied.kind}`}
              >
                <AppliedInfo>
                  <ProposalTitle>{applied.title}</ProposalTitle>
                  <AppliedMeta>{applied.summary}</AppliedMeta>
                </AppliedInfo>
                <RevertBtn
                  type="button"
                  onClick={() => handleRevert(applied)}
                  data-testid={`advisor-revert-${applied.kind}`}
                >
                  <PlatformIcon icon={RotateCcw} size={11} />
                  Revert
                </RevertBtn>
              </AppliedCard>
            ))}
          </ProposalList>
        </Block>
      )}
    </Root>
  )
}

function DiffPreviewList({
  diffs,
  onJump,
}: {
  diffs: SheetProposal['diffs']
  onJump?: (cell: string) => void
}): React.ReactElement {
  return (
    <DiffTable role="list" aria-label="Cell diff preview">
      {diffs.map((d, idx) => (
        <DiffRow key={`${d.cell}-${idx}`} role="listitem">
          {onJump ? (
            <DiffCellBtn type="button" onClick={() => onJump(d.cell)}>
              {d.cell}
            </DiffCellBtn>
          ) : (
            <DiffCellTag>{d.cell}</DiffCellTag>
          )}
          <DiffBefore title={d.before || '(empty)'}>
            {d.before === '' ? '(empty)' : d.before}
          </DiffBefore>
          <DiffArrow aria-hidden="true">→</DiffArrow>
          <DiffAfter title={d.after}>{d.after}</DiffAfter>
        </DiffRow>
      ))}
    </DiffTable>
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

const Root = styled.div`
  display: grid;
  gap: 12px;
  box-sizing: border-box;
  min-width: 0;
  max-width: 100%;

  input {
    box-sizing: border-box;
    ${focusRing}
  }
  ${touch} {
    input:not([type='checkbox']) {
      min-height: 44px;
    }
  }
`

const LocalStatusCard = styled.div`
  display: grid;
  gap: 6px;
  min-width: 0;
  padding: 8px;
  border: 1px solid var(--n-line, var(--pure-chrome-line));
  background: var(--n-panel, var(--pure-chrome-well));
`

const StatusTop = styled.div`
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 4px 6px;
  min-width: 0;
`

const PrivacyBadge = styled.span`
  flex: none;
  display: inline-flex;
  align-items: center;
  gap: 4px;
  font-size: 10.5px;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.04em;
  color: var(--p-done-text, var(--platform-colors-semantic-green-text));
`

const StatusText = styled.span`
  min-width: 0;
  font-family: var(--sheets-mono, monospace);
  font-size: 10.5px;
  color: var(--n-faint, var(--pure-chrome-muted));
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
`

const EndpointRow = styled.div`
  display: flex;
  gap: 4px;
  min-width: 0;
`

const EndpointInput = styled.input`
  flex: 1 1 auto;
  min-width: 0;
  height: 26px;
  padding: 0 7px;
  border: 1px solid var(--n-line, var(--pure-chrome-line));
  border-radius: 2px;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-ink, var(--sheets-ink));
  font-family: var(--sheets-mono, monospace);
  font-size: 11px;
`

const ToggleRow = styled.div`
  font-size: 11px;
  color: var(--n-soft, var(--pure-chrome-soft));
  label {
    display: flex;
    align-items: center;
    gap: 6px;
    cursor: pointer;
  }
  ${touch} {
    label {
      min-height: 44px;
    }
  }
`

const HintText = styled.div`
  font-size: 11px;
  line-height: 1.4;
  color: var(--n-soft, var(--pure-chrome-soft));
`

const ErrorBox = styled.div`
  display: flex;
  align-items: flex-start;
  gap: 6px;
  min-width: 0;
  padding: 6px 8px;
  border: 1px solid var(--p-failed-mark, var(--platform-colors-semantic-red-border));
  border-left-width: 3px;
  border-radius: 0;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--p-failed-text, var(--platform-colors-danger-text));
  font-size: 11px;
  line-height: 1.4;
  overflow-wrap: anywhere;

  > svg {
    flex: none;
    margin-top: 2px;
  }
`

const WarnBox = styled(ErrorBox)`
  border-color: var(--b-amber, var(--platform-colors-semantic-orange-border));
  color: var(--n-soft, var(--pure-chrome-soft));

  > svg,
  strong {
    color: var(--p-needs-you-text, var(--platform-colors-semantic-orange-text));
  }
  strong {
    font-weight: 700;
    font-variant-numeric: tabular-nums;
  }
`

const NoticeBody = styled.div`
  display: grid;
  gap: 5px;
  min-width: 0;
  flex: 1 1 auto;
`

const NoticeHint = styled.span`
  color: var(--n-soft, var(--pure-chrome-soft));
`

const NoticeActions = styled.div`
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
`

const Block = styled.section`
  display: grid;
  gap: 6px;
  min-width: 0;
`

const BlockHead = styled.div`
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
  min-width: 0;
`

const BlockTitle = styled.h3`
  display: inline-flex;
  align-items: center;
  gap: 5px;
  margin: 0;
  font-size: 11px;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.04em;
  font-variant-numeric: tabular-nums;
  color: var(--n-faint, var(--pure-chrome-muted));
`

const TargetCellInput = styled.input`
  flex: none;
  width: 58px;
  height: 22px;
  padding: 0 6px;
  border: 1px solid var(--n-line, var(--pure-chrome-line));
  border-radius: 2px;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-ink, var(--sheets-ink));
  font-family: var(--sheets-mono, monospace);
  font-size: 11px;
  font-weight: 700;
  text-align: center;
`

const PromptRow = styled.div`
  display: flex;
  gap: 4px;
  min-width: 0;
`

const PromptInput = styled.input`
  flex: 1 1 auto;
  min-width: 0;
  height: 28px;
  padding: 0 8px;
  border: 1px solid var(--n-line, var(--pure-chrome-line));
  border-radius: 2px;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-ink, var(--sheets-ink));
  font-size: 12px;
`

const ExampleRow = styled.div`
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
`

const ExampleChip = styled.button`
  max-width: 100%;
  padding: 2px 6px;
  border: 1px solid var(--n-fence, var(--pure-chrome-line));
  border-radius: 0;
  background: var(--n-panel, var(--pure-chrome-well));
  color: var(--n-soft, var(--pure-chrome-soft));
  font-size: 10.5px;
  text-align: left;
  overflow-wrap: anywhere;
  cursor: pointer;

  &:hover {
    background: var(--n-hover, var(--pure-chrome-hover));
    color: var(--n-ink, var(--sheets-ink));
  }
  ${focusRing}
  ${touch} {
    min-height: 44px;
    padding: 4px 10px;
    font-size: 11.5px;
  }
`

const ProposalList = styled.div`
  display: grid;
  gap: 8px;
  min-width: 0;
`

const ProposalCard = styled.div`
  display: grid;
  gap: 6px;
  min-width: 0;
  padding: 8px;
  border: 1px solid var(--n-line, var(--pure-chrome-line));
  border-radius: 0;
  background: var(--n-panel, var(--pure-chrome-surface));
`

const ProposalHead = styled.div`
  display: flex;
  align-items: baseline;
  justify-content: space-between;
  gap: 6px;
  min-width: 0;
`

const ProposalTitle = styled.div`
  min-width: 0;
  font-size: 12px;
  font-weight: 700;
  line-height: 1.3;
  color: var(--n-ink, var(--sheets-ink));
  overflow-wrap: anywhere;
`

const SourcePill = styled.span`
  flex: none;
  padding: 1px 5px;
  border: 1px solid var(--n-line, var(--pure-chrome-line));
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-soft, var(--pure-chrome-soft));
  font-family: var(--sheets-mono, monospace);
  font-size: 10px;
`

const CountTag = styled.span`
  flex: none;
  font-family: var(--sheets-mono, monospace);
  font-size: 10.5px;
  font-variant-numeric: tabular-nums;
  color: var(--n-faint, var(--pure-chrome-muted));
`

const FormulaPreviewBox = styled.div`
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
  min-width: 0;
  padding: 5px 7px;
  font-variant-numeric: tabular-nums;
  border: 1px solid var(--n-fence, var(--pure-chrome-line));
  background: var(--n-sheet, var(--pure-chrome-surface));
  font-family: var(--sheets-mono, monospace);
  font-size: 11px;
  overflow-x: auto;
  code {
    color: var(--p-text, var(--sheets-accent));
    font-weight: 600;
  }
`

const PreviewMetric = styled.span`
  flex: none;
  font-weight: 700;
  color: var(--p-done-text, var(--platform-colors-semantic-green-text));
`

const ProposalDesc = styled.p`
  margin: 0;
  font-size: 11.5px;
  line-height: 1.4;
  color: var(--n-soft, var(--pure-chrome-soft));
`

const DupRowList = styled.div`
  display: grid;
  gap: 3px;
`

const DupBadge = styled.div`
  padding: 3px 6px;
  border-left: 2px solid var(--b-amber, var(--platform-colors-semantic-orange-border));
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-ink, var(--sheets-ink));
  font-family: var(--sheets-mono, monospace);
  font-size: 10.5px;
  font-variant-numeric: tabular-nums;
  overflow-wrap: anywhere;
`

const DiffTable = styled.div`
  display: grid;
  gap: 2px;
  min-width: 0;
  max-height: 132px;
  overflow-x: hidden;
  overflow-y: auto;
  overscroll-behavior: contain;
  padding: 4px;
  border: 1px solid var(--n-fence, var(--pure-chrome-fence));
  background: var(--n-sheet, var(--pure-chrome-surface));

  ${touch} {
    max-height: 240px;
  }
`

const DiffRow = styled.div`
  display: grid;
  grid-template-columns: 40px minmax(0, 1fr) 12px minmax(0, 1fr);
  align-items: center;
  gap: 4px;
  min-width: 0;
  font-family: var(--sheets-mono, monospace);
  font-size: 10.5px;
  font-variant-numeric: tabular-nums;

  ${touch} {
    min-height: 44px;
    font-size: 11.5px;
  }
`

const DiffCellTag = styled.span`
  font-weight: 700;
  color: var(--n-soft, var(--pure-chrome-soft));
`

const DiffCellBtn = styled.button`
  padding: 0;
  border: 0;
  background: transparent;
  color: var(--p-text, var(--sheets-accent));
  font-family: inherit;
  font-size: inherit;
  font-weight: 700;
  text-align: left;
  cursor: pointer;
  &:hover {
    text-decoration: underline;
  }
  ${focusRing}
  ${touch} {
    align-self: stretch;
    min-height: 44px;
  }
`

const DiffBefore = styled.span`
  color: var(--n-faint, var(--pure-chrome-muted));
  text-decoration: line-through;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
`

const DiffArrow = styled.span`
  color: var(--n-faint, var(--pure-chrome-muted));
  text-align: center;
`

const DiffAfter = styled.span`
  color: var(--p-done-text, var(--platform-colors-semantic-green-text));
  font-weight: 600;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
`

const ToggleDiffBtn = styled.button`
  justify-self: start;
  padding: 0;
  border: 0;
  background: transparent;
  color: var(--p-text, var(--sheets-accent));
  font-size: 11px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  cursor: pointer;
  ${focusRing}
  ${touch} {
    min-height: 44px;
  }
`

const ProposalActions = styled.div`
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 6px;
`

const PrimaryBtn = styled.button`
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  height: 26px;
  padding: 0 9px;
  border: 1px solid var(--p-text, var(--pure-chrome-accent));
  border-radius: 2px;
  background: var(--p-text, var(--pure-chrome-accent));
  color: var(--p-on-text, var(--pure-chrome-on-accent));
  font-size: 11.5px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
  cursor: pointer;
  &:hover:not(:disabled) {
    border-color: var(--p-deep, var(--pure-chrome-accent));
    background: var(--p-deep, var(--pure-chrome-accent));
  }
  &:disabled {
    opacity: 0.45;
    cursor: default;
  }
  ${focusRing}
  &:focus-visible {
    outline-offset: 1px;
  }
  ${touch} {
    min-height: 44px;
    padding: 0 14px;
  }
`

const QuietBtn = styled.button`
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  height: 26px;
  padding: 0 8px;
  border: 1px solid var(--n-btn-line, var(--pure-chrome-line));
  border-radius: 2px;
  background: var(--n-sheet, var(--pure-chrome-surface));
  color: var(--n-ink, var(--sheets-ink));
  max-width: 100%;
  font-size: 11.5px;
  font-weight: 600;
  overflow-wrap: anywhere;
  cursor: pointer;
  &:hover:not(:disabled) {
    background: var(--n-hover, var(--pure-chrome-hover));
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

const CleanEmpty = styled.div`
  padding: 10px 8px;
  border: 1px solid var(--n-fence, var(--pure-chrome-fence));
  background: var(--n-panel, var(--pure-chrome-well));
  font-size: 11.5px;
  color: var(--n-soft, var(--pure-chrome-soft));
`

const AppliedCard = styled.div`
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  min-width: 0;
  padding: 6px 8px;
  border: 1px solid var(--p-done-mark, var(--platform-colors-semantic-green-border));
  border-radius: 0;
  background: var(--n-panel, var(--pure-chrome-surface));
`

const AppliedInfo = styled.div`
  display: grid;
  gap: 2px;
  min-width: 0;
`

const AppliedMeta = styled.div`
  font-family: var(--sheets-mono, monospace);
  font-size: 10.5px;
  color: var(--n-faint, var(--pure-chrome-muted));
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
`

const RevertBtn = styled(QuietBtn)`
  flex: none;
  height: 24px;
  border-color: var(--p-needs-you-text, var(--platform-colors-semantic-orange-border));
  color: var(--p-needs-you-text, var(--platform-colors-semantic-orange-text));
`
