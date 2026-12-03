/**
 * Loopback-only local Ollama HTTP client for PureSheets Formula & Cleanup Advisor.
 *
 * Security invariants (aligned with @purescience/pure-primitives/localMedia):
 *  - Only loopback hosts (`127.0.0.1`, `localhost`, `::1`, `[::1]`) are permitted.
 *  - Any non-loopback URL, unsupported protocol, or embedded credential throws `LoopbackSecurityError`.
 *  - HTTP redirects are strictly disabled (`redirect: 'error'` + 3xx status rejection).
 *  - Cloud-backed Ollama models (`:cloud`, `-cloud`, `remote_host`, `remote_model`) are rejected.
 */

export const DEFAULT_OLLAMA_ENDPOINT = 'http://127.0.0.1:11434'

export class LoopbackSecurityError extends Error {
  readonly endpoint: string
  constructor(endpoint: string, reason: string) {
    super(`Blocked non-loopback Ollama endpoint "${endpoint}": ${reason}`)
    this.name = 'LoopbackSecurityError'
    this.endpoint = endpoint
  }
}

/**
 * Strictly validates that `rawUrl` points to a local loopback host
 * (`127.0.0.1`, `localhost`, `::1`, or `[::1]`) over `http:` or `https:`
 * with no embedded credentials.
 */
export function assertLoopbackUrl(rawUrl: string): URL {
  let parsed: URL
  try {
    parsed = new URL(rawUrl)
  } catch {
    throw new LoopbackSecurityError(rawUrl, 'Malformed URL.')
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new LoopbackSecurityError(
      rawUrl,
      `Unsupported protocol "${parsed.protocol}".`,
    )
  }
  if (parsed.username || parsed.password) {
    throw new LoopbackSecurityError(
      rawUrl,
      'Embedded credentials are not permitted.',
    )
  }
  const host = parsed.hostname.toLowerCase()
  const allowed =
    host === '127.0.0.1' ||
    host === 'localhost' ||
    host === '::1' ||
    host === '[::1]'
  if (!allowed) {
    throw new LoopbackSecurityError(
      rawUrl,
      `Host "${parsed.hostname}" is not a loopback address (expected 127.0.0.1, localhost, or [::1]).`,
    )
  }
  return parsed
}

interface OllamaTagRaw {
  name?: string
  remote_host?: string
  remote_model?: string
}

export function isCloudOllamaModel(
  name: string,
  raw?: { remote_host?: string; remote_model?: string },
): boolean {
  const lower = name.trim().toLowerCase()
  if (
    lower.endsWith(':cloud') ||
    lower.endsWith('-cloud') ||
    lower.includes(':cloud-')
  ) {
    return true
  }
  if (raw?.remote_host?.trim() || raw?.remote_model?.trim()) {
    return true
  }
  return false
}

export interface LocalOllamaProbeResult {
  available: boolean
  endpoint: string
  models: string[]
  cloudModels?: string[]
  preferredModel?: string
  reason?: string
}

export interface LocalOllamaRequestOptions {
  endpoint?: string
  model?: string
  fetchImpl?: typeof fetch
  timeoutMs?: number
}

const PREFERRED_LOCAL_MODELS = [
  'gemma4',
  'qwen2.5',
  'qwen3',
  'llama3.2',
  'llama3.1',
  'mistral',
  'phi4',
]

function pickPreferredLocalModel(models: string[]): string | undefined {
  for (const pref of PREFERRED_LOCAL_MODELS) {
    const match = models.find(m => m.toLowerCase().includes(pref))
    if (match) return match
  }
  return models[0]
}

async function fetchLoopbackJson(
  url: URL,
  init: RequestInit,
  fetchImpl: typeof fetch,
  timeoutMs: number,
): Promise<{ ok: boolean; status: number; data: unknown }> {
  const controller = new AbortController()
  const timer = setTimeout(() => controller.abort(), timeoutMs)
  try {
    const res = await fetchImpl(url.toString(), {
      ...init,
      redirect: 'error',
      signal: controller.signal,
    })
    if (res.status >= 300 && res.status < 400) {
      throw new LoopbackSecurityError(
        url.origin,
        `Rejected HTTP ${res.status} redirect from local endpoint.`,
      )
    }
    if (!res.ok) {
      return { ok: false, status: res.status, data: null }
    }
    const data = (await res.json()) as unknown
    return { ok: true, status: res.status, data }
  } finally {
    clearTimeout(timer)
  }
}

/**
 * Probe local loopback Ollama (`/api/tags`).
 * Throws `LoopbackSecurityError` immediately if `endpoint` is not loopback.
 */
export async function probeLocalOllama(
  options: LocalOllamaRequestOptions = {},
): Promise<LocalOllamaProbeResult> {
  const rawEndpoint = (options.endpoint ?? DEFAULT_OLLAMA_ENDPOINT).trim()
  const parsed = assertLoopbackUrl(rawEndpoint)
  const origin = parsed.origin
  const fetchImpl = options.fetchImpl ?? globalThis.fetch
  const timeoutMs = options.timeoutMs ?? 2500

  if (typeof fetchImpl !== 'function') {
    return {
      available: false,
      endpoint: origin,
      models: [],
      reason: 'Fetch API unavailable in this environment.',
    }
  }

  try {
    const tagsUrl = new URL('/api/tags', origin)
    const { ok, status, data } = await fetchLoopbackJson(
      tagsUrl,
      { method: 'GET' },
      fetchImpl,
      timeoutMs,
    )
    if (!ok) {
      return {
        available: false,
        endpoint: origin,
        models: [],
        reason: `Local Ollama responded with HTTP ${status}.`,
      }
    }
    const rawModels = Array.isArray((data as { models?: unknown[] })?.models)
      ? ((data as { models: OllamaTagRaw[] }).models ?? [])
      : []
    const cloudModels = rawModels
      .filter(
        (m): m is OllamaTagRaw & { name: string } =>
          typeof m?.name === 'string' &&
          m.name.trim().length > 0 &&
          isCloudOllamaModel(m.name, m),
      )
      .map(m => m.name.trim())
    const localModels = rawModels
      .filter(
        (m): m is OllamaTagRaw & { name: string } =>
          typeof m?.name === 'string' &&
          m.name.trim().length > 0 &&
          !isCloudOllamaModel(m.name, m),
      )
      .map(m => m.name.trim())

    if (!localModels.length) {
      return {
        available: false,
        endpoint: origin,
        models: [],
        cloudModels,
        reason: 'Ollama is running, but no local on-device models are installed.',
      }
    }

    return {
      available: true,
      endpoint: origin,
      models: localModels,
      cloudModels,
      preferredModel: pickPreferredLocalModel(localModels),
    }
  } catch (error) {
    if (error instanceof LoopbackSecurityError) throw error
    return {
      available: false,
      endpoint: origin,
      models: [],
      reason:
        error instanceof Error && error.name === 'AbortError'
          ? 'Local Ollama probe timed out.'
          : 'Local Ollama not running — using offline deterministic engine.',
    }
  }
}

export interface OllamaFormulaContext {
  sheetName: string
  targetCell: string
  columns: Array<{ letter: string; header: string; sample: string[] }>
  firstDataRow: number
  lastDataRow: number
}

export interface OllamaFormulaSuggestion {
  formula: string
  explanation: string
  model: string
}

/**
 * Ask a local loopback Ollama model to synthesize a spreadsheet formula from
 * natural language. Returns `null` if Ollama is unreachable or output is invalid
 * so callers can seamlessly fall back to the deterministic engine.
 * Throws `LoopbackSecurityError` on any non-loopback endpoint or cloud-backed model.
 */
export async function requestLocalOllamaFormula(
  userPrompt: string,
  context: OllamaFormulaContext,
  options: LocalOllamaRequestOptions = {},
): Promise<OllamaFormulaSuggestion | null> {
  const rawEndpoint = (options.endpoint ?? DEFAULT_OLLAMA_ENDPOINT).trim()
  const parsed = assertLoopbackUrl(rawEndpoint)
  const origin = parsed.origin
  const fetchImpl = options.fetchImpl ?? globalThis.fetch
  const timeoutMs = options.timeoutMs ?? 6000

  if (options.model && isCloudOllamaModel(options.model)) {
    throw new LoopbackSecurityError(
      origin,
      `Model "${options.model}" is cloud-backed; local PureSheets advisor permits on-device models only.`,
    )
  }

  // Always verify model metadata against the current endpoint's /api/tags before
  // transmitting worksheet samples, so a cloud-backed model (remote_host/remote_model)
  // on a switched endpoint can never receive local data.
  const probe = await probeLocalOllama({
    endpoint: origin,
    fetchImpl,
    timeoutMs: Math.min(timeoutMs, 2000),
  })
  const requested = options.model?.trim()
  if (requested) {
    const reqLower = requested.toLowerCase()
    const reqLatest = reqLower.includes(':') ? reqLower : `${reqLower}:latest`
    const matchesCloud = (probe.cloudModels ?? []).some(m => {
      const lower = m.toLowerCase()
      return lower === reqLower || lower === reqLatest
    })
    if (matchesCloud) {
      throw new LoopbackSecurityError(
        origin,
        `Model "${requested}" on ${origin} is cloud-backed (remote_host/remote_model); only local on-device models are permitted.`,
      )
    }
    const matchedLocal = probe.models.find(m => {
      const lower = m.toLowerCase()
      return lower === reqLower || lower === reqLatest
    })
    if (!matchedLocal) {
      return null
    }
  }
  const model = requested || probe.preferredModel
  if (!probe.available || !model) return null

  if (typeof fetchImpl !== 'function') return null

  const schemaSummary = context.columns
    .map(c => `${c.letter} ("${c.header}", sample: ${c.sample.slice(0, 3).join(', ') || 'empty'})`)
    .join('; ')

  const systemPrompt = [
    'You translate plain-English requests into a single standard Excel/PureSheets formula.',
    'Return strict JSON only: {"formula": "=...", "explanation": "one concise sentence"}',
    'Use standard functions (SUM, SUMIF, SUMIFS, AVERAGE, AVERAGEIF, COUNT, COUNTIF, MIN, MAX, MEDIAN, VLOOKUP, INDEX, MATCH, IF).',
    `Sheet: ${context.sheetName}. Data rows: ${context.firstDataRow} to ${context.lastDataRow}. Target cell: ${context.targetCell}.`,
    `Columns: ${schemaSummary || 'none detected'}.`,
  ].join('\n')

  try {
    const generateUrl = new URL('/api/generate', origin)
    const { ok, data } = await fetchLoopbackJson(
      generateUrl,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          model,
          stream: false,
          format: 'json',
          prompt: `${systemPrompt}\n\nRequest: ${userPrompt.trim()}`,
          options: { temperature: 0.1 },
        }),
      },
      fetchImpl,
      timeoutMs,
    )
    if (!ok || !data || typeof data !== 'object') return null
    const rawText = (data as { response?: unknown }).response
    if (typeof rawText !== 'string' || !rawText.trim()) return null

    const parsedJson = JSON.parse(rawText) as {
      formula?: unknown
      explanation?: unknown
    }
    const formula =
      typeof parsedJson.formula === 'string' ? parsedJson.formula.trim() : ''
    if (!formula.startsWith('=') || formula.length < 3 || formula.length > 500) {
      return null
    }
    const explanation =
      typeof parsedJson.explanation === 'string' && parsedJson.explanation.trim()
        ? parsedJson.explanation.trim()
        : `Generated locally by ${model}.`

    return { formula, explanation, model }
  } catch (error) {
    if (error instanceof LoopbackSecurityError) throw error
    return null
  }
}
