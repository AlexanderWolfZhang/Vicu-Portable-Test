// Mirror to classic Outlook (fork-only): runs plan.ts against Vikunja and hands the differences to
// resources/outlook/outlook-mirror.ps1. Copied to src/main/outlook-mirror/service.ts by apply.mjs.
//
// - Off until it is turned on in Settings, and only for the chosen projects.
// - A run reads Vikunja, compares with the ledger (userData/outlook-mirror.json) and starts the
//   script only when something differs. While Outlook is closed nothing is lost: the ledger stays
//   as it is, so the next run finds the same differences.
// - Runs: a few seconds after a change made in this app stopped coming, every 15 minutes for changes
//   made elsewhere, sooner while Outlook was closed, and on "Sync now".
// - Vicu never starts Outlook, and the script only touches items it marked itself.

import { execFile } from 'child_process'
import { existsSync, unlinkSync, writeFileSync } from 'fs'
import { join } from 'path'
import { app } from 'electron'
import { currentLanguage } from '../../shared/i18n'
import type { MirrorAnswer, MirrorPreviewItem, MirrorProblem, MirrorProject, MirrorRunSummary, MirrorStatus } from '../../shared/outlook-mirror-types'
import { fetchProjects, fetchTaskById, fetchTasks } from '../api-client'
import { KEEP_NESTED_SUBTASKS_PARAM, MAX_PAGE_SIZE } from '../api-v2'
import { parseAnswer } from '../calendar/outlook'
import { loadConfig } from '../config'
import { JsonFileStore } from '../json-file-store'
import { ensureKnownUserId } from '../known-user'
import { isWindows } from '../platform'
import { handleTrusted } from '../secure-ipc'
import { powershellPath } from '../system-tools'
import {
  LABELS,
  applyResults,
  decideGone,
  planMirror,
  projectList,
  projectsInScope,
  pruneLedger,
  tooManyRemovals,
  type LedgerEntry,
  type MirrorTask,
  type OpResult,
  type PlannedOp,
} from './plan'

const FOLDER_NAME = 'Vicu'
const FIRST_RUN_MS = 25_000
const EVERY_MS = 15 * 60_000
const CLOSED_RETRY_MS = 5 * 60_000
const SETTLE_MS = 10_000
const BATCH = 40
const SCRIPT_TIMEOUT_MS = 180_000

interface MirrorState {
  enabled: boolean
  projectIds: number[]
  /** The account the ledger belongs to: the server's host and the user's id. */
  server: string
  userId: number
  ledger: LedgerEntry[]
  last?: MirrorRunSummary
}

const emptyState = (): MirrorState => ({ enabled: false, projectIds: [], server: '', userId: 0, ledger: [] })

function parseState(json: unknown): MirrorState {
  const v = json as Partial<MirrorState> | null
  if (!v || typeof v !== 'object' || !Array.isArray(v.ledger)) throw new Error('not a mirror file') // i18n-ignore: caught by the store
  return {
    enabled: v.enabled === true,
    projectIds: Array.isArray(v.projectIds) ? v.projectIds.filter((id): id is number => typeof id === 'number') : [],
    server: typeof v.server === 'string' ? v.server : '',
    userId: typeof v.userId === 'number' ? v.userId : 0,
    ledger: v.ledger.filter((e) => e && typeof e.taskId === 'number' && typeof e.due === 'number'),
    last: v.last,
  }
}

let store: JsonFileStore<MirrorState> | null = null
let running: Promise<void> | null = null
let again = false
let checkedAt: string | undefined
let problem: MirrorProblem | undefined
let detail: string | undefined
let soonTimer: ReturnType<typeof setTimeout> | null = null
let nextTimer: ReturnType<typeof setTimeout> | null = null

function state(): MirrorState {
  if (!store) {
    store = new JsonFileStore<MirrorState>({
      path: join(app.getPath('userData'), 'outlook-mirror.json'),
      backup: true,
      quarantineCorrupt: true,
      label: 'outlook mirror',
      empty: emptyState,
      parse: parseState,
    })
    store.load()
  }
  return store.state
}

async function change(patch: Partial<MirrorState>): Promise<void> {
  state()
  store!.state = { ...store!.state, ...patch }
  await store!.save()
}

class MirrorError extends Error {
  constructor(readonly problem: MirrorProblem, readonly detail?: string) {
    super(problem)
  }
}

// --- Vikunja --------------------------------------------------------------------------------------

interface Connection {
  url: string
  server: string
  userId: number
}

async function connection(): Promise<Connection> {
  if (!isWindows) throw new MirrorError('unsupported')
  const config = loadConfig()
  if (!config || config.standalone_mode || !config.vikunja_url) throw new MirrorError('not-connected')
  const userId = await ensureKnownUserId()
  if (userId === undefined) throw new MirrorError('vikunja')
  const url = config.vikunja_url.replace(/\/+$/, '')
  let server: string
  try {
    server = new URL(url).host.toLowerCase()
  } catch {
    throw new MirrorError('not-connected')
  }
  return { url, server, userId }
}

async function projects(): Promise<{ projects: MirrorProject[]; archived: Set<number> }> {
  const result = await fetchProjects(true)
  if (!result.success) throw new MirrorError('vikunja', result.error)
  return projectList(result.data)
}

/** Everything that differs from what Outlook has, as the ledger knows it. Reads only. */
async function plan(recheck: boolean): Promise<{ ops: PlannedOp[]; at: Connection }> {
  const at = await connection()
  const s = state()
  // Another account's tasks are not in the list: without this its items would all look deleted.
  if (s.ledger.length > 0 && (s.server !== at.server || s.userId !== at.userId)) throw new MirrorError('account-changed', s.server)
  if (s.projectIds.length === 0 && s.ledger.length === 0) throw new MirrorError('no-projects')
  const list = await projects()
  const scope = projectsInScope(list.projects, list.archived, s.projectIds)
  const result = await fetchTasks({
    filter: `done = false && due_date > '1970-01-02T00:00:00Z'`,
    [KEEP_NESTED_SUBTASKS_PARAM]: true,
    per_page: MAX_PAGE_SIZE,
  })
  if (!result.success) throw new MirrorError('vikunja', result.error)
  const { ops, gone } = planMirror({
    tasks: result.data as MirrorTask[],
    projects: list.projects,
    scope,
    ledger: s.ledger,
    linkOf: (id) => `${at.url}/tasks/${id}`,
    labels: LABELS[currentLanguage().toLowerCase().startsWith('zh') ? 'zh' : 'en'],
    now: Date.now(),
    recheck,
  })
  for (const entry of gone) {
    const decision = decideGone(entry, scope, await fetchTaskById(entry.taskId))
    if (decision !== 'keep') ops.push(decision)
  }
  return { ops, at }
}

// --- Outlook --------------------------------------------------------------------------------------

function scriptPath(): string {
  const base = app.isPackaged ? process.resourcesPath : app.getAppPath()
  return join(base, 'resources', 'outlook', 'outlook-mirror.ps1')
}

function runScript(server: string, ops: readonly PlannedOp[]): Promise<OpResult[]> {
  const script = scriptPath()
  if (!existsSync(script)) return Promise.reject(new MirrorError('outlook-failed', 'outlook-mirror.ps1'))
  // Task notes go through a file in the profile, not the command line, and it is deleted at once.
  const payload = join(app.getPath('userData'), 'outlook-mirror-run.json')
  writeFileSync(payload, JSON.stringify({ server, ops: ops.map((planned) => planned.op) }), { encoding: 'utf8', mode: 0o600 })
  return new Promise<OpResult[]>((resolve, reject) => {
    execFile(
      powershellPath(),
      ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', script, '-Command', 'apply', '-FolderName', FOLDER_NAME, '-Payload', payload],
      { timeout: SCRIPT_TIMEOUT_MS, maxBuffer: 16 * 1024 * 1024, windowsHide: true, encoding: 'utf8' },
      (error, stdout) => {
        const answer = parseAnswer(String(stdout ?? '')) as { error?: string; message?: string; results?: OpResult[] } | null
        if (answer && Array.isArray(answer.results)) return resolve(answer.results)
        if (answer?.error === 'closed') return reject(new MirrorError('outlook-closed'))
        if (answer?.error === 'missing') return reject(new MirrorError('outlook-missing'))
        if (answer?.message?.startsWith('folder-not-ours')) return reject(new MirrorError('folder-not-ours', FOLDER_NAME))
        reject(new MirrorError('outlook-failed', answer?.message ?? error?.message))
      },
    )
  }).finally(() => {
    try {
      unlinkSync(payload)
    } catch {
      // Already gone.
    }
  })
}

// --- Runs -----------------------------------------------------------------------------------------

async function sync(options: { recheck?: boolean; allowRemovals?: boolean }): Promise<void> {
  const { ops, at } = await plan(options.recheck === true)
  checkedAt = new Date().toISOString()
  if (ops.length === 0) return
  const removals = tooManyRemovals(ops, state().ledger.filter((e) => e.state === 'open').length)
  if (removals > 0 && !options.allowRemovals) throw new MirrorError('many-removals', String(removals))

  const summary: MirrorRunSummary = { at: '', created: 0, updated: 0, completed: 0, removed: 0, failed: 0 }
  const failures: string[] = []
  for (let i = 0; i < ops.length; i += BATCH) {
    const batch = ops.slice(i, i + BATCH)
    const results = await runScript(at.server, batch)
    // Saved after every batch: what Outlook already has is never forgotten.
    const applied = applyResults(state().ledger, batch, results)
    batch.forEach((planned, n) => {
      const result = results[n]?.result
      if (!result || result === 'error') summary.failed++
      else if (result === 'created') summary.created++
      else if (result === 'updated') summary.updated++
      else if (result === 'completed') summary.completed++
      else if (result === 'removed') summary.removed++
    })
    failures.push(...applied.failed)
    summary.at = new Date().toISOString()
    await change({ ledger: pruneLedger(applied.ledger, Date.now()), server: at.server, userId: at.userId, last: summary })
  }
  if (failures.length > 0) throw new MirrorError('some-failed', failures[0])
}

/** One run at a time; a run asked for meanwhile follows it. */
function run(options: { recheck?: boolean; allowRemovals?: boolean } = {}): Promise<void> {
  if (running) {
    again = true
    return running
  }
  running = (async () => {
    try {
      await sync(options)
      problem = undefined
      detail = undefined
    } catch (error) {
      problem = error instanceof MirrorError ? error.problem : 'outlook-failed'
      detail = error instanceof MirrorError ? error.detail : error instanceof Error ? error.message : undefined
      console.warn(`[Outlook mirror] ${problem}${detail ? `: ${detail}` : ''}`)
    }
  })().finally(() => {
    running = null
    scheduleNext()
    if (again) {
      again = false
      outlookMirrorSoon()
    }
  })
  return running
}

function scheduleNext(delay = problem === 'outlook-closed' ? CLOSED_RETRY_MS : EVERY_MS): void {
  if (nextTimer) clearTimeout(nextTimer)
  nextTimer = state().enabled ? setTimeout(() => void run(), delay) : null
}

/** A task was changed in this app: sync once the changes stop coming. */
export function outlookMirrorSoon(): void {
  if (!isWindows || !state().enabled) return
  if (soonTimer) clearTimeout(soonTimer)
  soonTimer = setTimeout(() => {
    soonTimer = null
    if (state().enabled) void run()
  }, SETTLE_MS)
}

function status(): MirrorStatus {
  const s = state()
  return {
    supported: isWindows,
    enabled: s.enabled,
    running: running !== null,
    projectIds: s.projectIds,
    mirrored: s.ledger.filter((e) => e.state === 'open').length,
    checkedAt,
    last: s.last,
    problem,
    detail,
  }
}

const failed = (error: unknown): { success: false; problem: MirrorProblem; detail?: string } =>
  error instanceof MirrorError
    ? { success: false, problem: error.problem, detail: error.detail }
    : { success: false, problem: 'outlook-failed', detail: error instanceof Error ? error.message : undefined }

/** Called once at start (src/main/index.ts). */
export function startOutlookMirror(): void {
  handleTrusted('outlook-mirror:status', () => status())

  handleTrusted('outlook-mirror:projects', async (): Promise<MirrorAnswer<MirrorProject[]>> => {
    try {
      await connection()
      const { projects: all, archived } = await projects()
      return { success: true, data: all.filter((p) => !archived.has(p.id)) }
    } catch (error) {
      return failed(error)
    }
  })

  handleTrusted('outlook-mirror:save', async (_event, patch: { enabled?: unknown; projectIds?: unknown }) => {
    const next: Partial<MirrorState> = {}
    if (typeof patch?.enabled === 'boolean') next.enabled = patch.enabled
    if (Array.isArray(patch?.projectIds)) next.projectIds = [...new Set(patch.projectIds.filter((id): id is number => Number.isInteger(id) && id > 0))]
    await change(next)
    if (state().enabled) outlookMirrorSoon()
    else {
      problem = undefined
      detail = undefined
      scheduleNext()
    }
    return status()
  })

  handleTrusted('outlook-mirror:preview', async (): Promise<MirrorAnswer<MirrorPreviewItem[]>> => {
    try {
      return { success: true, data: (await plan(false)).ops.map((planned) => planned.preview) }
    } catch (error) {
      return failed(error)
    }
  })

  handleTrusted('outlook-mirror:run', async (_event, options?: { recheck?: unknown; allowRemovals?: unknown }) => {
    if (state().enabled) {
      if (running) await running
      await run({ recheck: options?.recheck === true, allowRemovals: options?.allowRemovals === true })
    }
    return status()
  })

  if (isWindows) scheduleNext(FIRST_RUN_MS)
}
