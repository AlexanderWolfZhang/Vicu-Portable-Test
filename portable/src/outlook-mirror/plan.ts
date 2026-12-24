// Mirror to classic Outlook (fork-only): what has to change in Outlook, decided from the open tasks
// Vikunja has now and the ledger of what was written before. Pure: no Electron, no network, no disk.
// Copied to src/main/outlook-mirror/plan.ts by portable/apply.mjs.
//
// - One item per occurrence, keyed by task id and due date. Outlook never gets a repeating item: a
//   repeating task keeps its id in Vikunja and moves its due date on, so its item is marked done and
//   the next occurrence becomes a new item.
// - Vikunja stamps `done_at` when an occurrence is completed and leaves it alone when a date is
//   edited (updateDone, Vikunja 2.8.0). That tells "completed" from "moved to another day".
// - The fingerprint is made of what the task says, never of the time it is computed, so a task that
//   did not change is never written again.

import { createHash } from 'crypto'
import { startOfLocalDay, toLocalDate } from '../../shared/due-dates'
import { isHiddenTask } from '../../shared/hidden-tasks'
import { dueInstant, isRepeatingTask } from '../../shared/repeat-completion'
import type { MirrorAction, MirrorPreviewItem, MirrorProject } from '../../shared/outlook-mirror-types'

export interface MirrorTask {
  id: number
  title: string
  description?: string | null
  done?: boolean
  done_at?: string | null
  due_date?: string | null
  project_id: number
  reminders?: Array<{ reminder?: string | null }> | null
  repeat_after?: number
  repeat_mode?: number
}

/** One item written to Outlook. */
export interface LedgerEntry {
  taskId: number
  /** The due date in the item's key, ms. */
  due: number
  hash: string
  entryId: string
  /** The task's `done_at` when the item was written. */
  doneAt: number | null
  repeating: boolean
  state: 'open' | 'done'
  title: string
  path: string
}

/** An operation of resources/outlook/outlook-mirror.ps1. */
export interface MirrorOp {
  op: 'upsert' | 'complete' | 'remove'
  taskId: number
  due: number
  previousDue?: number
  entryId?: string
  hash?: string
  subject?: string
  body?: string
  allDay?: boolean
  day?: string
  start?: number
  end?: number
  reminderMinutes?: number | null
}

export interface PlannedOp {
  action: MirrorAction
  op: MirrorOp
  /** The ledger entry the operation is about, when there is one. */
  previous?: LedgerEntry
  /** The entry to keep once Outlook has it (upserts). */
  next?: Omit<LedgerEntry, 'entryId'>
  preview: MirrorPreviewItem
}

export interface Labels {
  project: string
  reminders: string
  image: string
}

export const LABELS: Record<'zh' | 'en', Labels> = {
  zh: { project: '项目', reminders: '全部提醒', image: '[图片]' }, // i18n-ignore
  en: { project: 'Project', reminders: 'All reminders', image: '[image]' }, // i18n-ignore
}

const MAX_NOTE = 20_000
const MAX_TITLE = 250

// --- Projects -------------------------------------------------------------------------------------

/** The projects with their path from the top, sorted by it. Archived ones are only used for paths. */
export function projectList(raw: readonly unknown[]): { projects: MirrorProject[]; archived: Set<number> } {
  const byId = new Map<number, { title: string; parentId: number; archived: boolean }>()
  for (const entry of raw) {
    const p = entry as { id?: unknown; title?: unknown; parent_project_id?: unknown; is_archived?: unknown } | null
    if (!p || typeof p.id !== 'number' || p.id <= 0) continue
    byId.set(p.id, { title: String(p.title ?? ''), parentId: typeof p.parent_project_id === 'number' ? p.parent_project_id : 0, archived: p.is_archived === true })
  }
  const archived = new Set<number>()
  const projects = [...byId].map(([id, project]) => {
    const names: string[] = []
    const seen = new Set<number>()
    for (let at: number = id; byId.has(at) && !seen.has(at); at = byId.get(at)!.parentId) {
      seen.add(at)
      names.unshift(byId.get(at)!.title)
      if (byId.get(at)!.archived) archived.add(id)
    }
    return { id, title: project.title, parentId: byId.has(project.parentId) ? project.parentId : 0, path: names.join('\\') }
  })
  projects.sort((a, b) => a.path.localeCompare(b.path))
  return { projects, archived }
}

/** The chosen projects and everything under them, without the archived ones. */
export function projectsInScope(projects: readonly MirrorProject[], archived: ReadonlySet<number>, chosen: readonly number[]): Set<number> {
  const parents = new Map(projects.map((p) => [p.id, p.parentId]))
  const picked = new Set(chosen)
  const scope = new Set<number>()
  for (const project of projects) {
    if (archived.has(project.id)) continue
    const seen = new Set<number>()
    for (let at = project.id; at > 0 && !seen.has(at); at = parents.get(at) ?? 0) {
      seen.add(at)
      if (picked.has(at)) {
        scope.add(project.id)
        break
      }
    }
  }
  return scope
}

// --- A task as an Outlook item --------------------------------------------------------------------

const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' }

/** A task's notes (HTML, docs/description-format-v1.md) as plain text. */
export function noteText(html: string | null | undefined, image: string): string {
  if (!html) return ''
  let text = html
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/\r?\n/g, ' ')
    .replace(/<li\b[^>]*data-checked="true"[^>]*>/gi, '\n[x] ')
    .replace(/<li\b[^>]*data-checked="false"[^>]*>/gi, '\n[ ] ')
    .replace(/<li\b[^>]*>/gi, '\n- ')
    // A list entry's own paragraph stays on the entry's line.
    .replace(/(\n(?:\[[x ]\]|-) )(?:\s|<label\b[\s\S]*?<\/label>|<div\b[^>]*>)*<p\b[^>]*>/gi, '$1')
    .replace(/<a\b[^>]*href="([^"]*)"[^>]*>([\s\S]*?)<\/a>/gi, (_all, href: string, label: string) => {
      const name = label.replace(/<[^>]+>/g, '').trim()
      return !name || name === href ? href : `${name} (${href})`
    })
    .replace(/<img\b[^>]*>/gi, image)
    .replace(/\[\[image(?:-pending)?:[^\]]*\]\]/g, `\n${image}`)
    .replace(/<hr\b[^>]*>/gi, '\n---\n')
    .replace(/<br\b[^>]*>/gi, '\n')
    .replace(/<\/?(?:p|div|h[1-6]|blockquote|pre|ul|ol|table|tr)\b[^>]*>/gi, '\n')
    .replace(/<[^>]+>/g, '')
  text = text.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (all, name: string) => {
    if (name[0] === '#') {
      const code = /^#x/i.test(name) ? parseInt(name.slice(2), 16) : parseInt(name.slice(1), 10)
      return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : ''
    }
    return ENTITIES[name.toLowerCase()] ?? all
  })
  text = text
    .split('\n')
    .map((line) => line.replace(/[ \t]+/g, ' ').trimEnd().replace(/^ (?!\[)/, ''))
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim()
  return text.length > MAX_NOTE ? `${text.slice(0, MAX_NOTE)}...` : text
}

/** No time of its own: local 23:59:59, or the older local 00:00:00 (src/shared/due-dates.ts). */
export function isDateOnly(due: number): boolean {
  const d = new Date(due)
  const clock = d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()
  return clock === 0 || clock === 23 * 3600 + 59 * 60 + 59
}

function reminderTimes(task: MirrorTask): number[] {
  const times = (task.reminders ?? []).map((r) => dueInstant(r?.reminder)).filter((at): at is number => at !== null)
  return [...new Set(times)].sort((a, b) => a - b)
}

const titleOf = (task: MirrorTask) => task.title.replace(/[\u0000-\u001f\u007f]+/g, ' ').trim().slice(0, MAX_TITLE)

/** What the task says, as far as Outlook shows it. The time of writing is not part of it. */
export function fingerprint(task: MirrorTask, path: string, link: string): string {
  const said = [titleOf(task), task.description ?? '', dueInstant(task.due_date), reminderTimes(task), path, link]
  return createHash('sha256').update(JSON.stringify(said)).digest('hex').slice(0, 24)
}

const pad = (n: number) => String(n).padStart(2, '0')
function stamp(ms: number): string {
  const d = new Date(ms)
  return `${toLocalDate(d)} ${pad(d.getHours())}:${pad(d.getMinutes())}`
}

/**
 * When the item is and when it reminds. Outlook has one reminder, minutes before the start, never
 * after it: the first reminder still to come is used.
 * - A due time: an item without length at that time.
 * - A date: an all-day item. A reminder on that day itself cannot be expressed on one (the day starts
 *   at midnight), so the item then runs from the reminder to the end of the day.
 */
export function timing(task: MirrorTask, now: number): Pick<MirrorOp, 'allDay' | 'day' | 'start' | 'end' | 'reminderMinutes'> {
  const due = dueInstant(task.due_date)!
  const coming = reminderTimes(task).filter((at) => at > now)
  if (!isDateOnly(due)) {
    const at = coming.find((time) => time <= due)
    return { allDay: false, start: due, end: due, reminderMinutes: at === undefined ? null : Math.floor((due - at) / 60_000) }
  }
  const day = toLocalDate(new Date(due))
  const midnight = startOfLocalDay(day).getTime()
  const at = coming.find((time) => toLocalDate(new Date(time)) <= day)
  if (at !== undefined && at > midnight) {
    const end = startOfLocalDay(day)
    end.setHours(23, 59, 0, 0)
    return { allDay: false, start: at, end: Math.max(at, end.getTime()), reminderMinutes: 0 }
  }
  return { allDay: true, day, reminderMinutes: at === undefined ? null : Math.floor((midnight - at) / 60_000) }
}

function itemOf(task: MirrorTask, path: string, link: string, labels: Labels, now: number): Omit<MirrorOp, 'op' | 'taskId' | 'due'> {
  const reminders = reminderTimes(task)
  const head = [link, `${labels.project}: ${path}`]
  if (reminders.length > 1) head.push(`${labels.reminders}: ${reminders.map(stamp).join(', ')}`)
  const note = noteText(task.description, labels.image)
  return {
    subject: titleOf(task),
    body: [...head, ...(note ? ['', note] : [])].join('\n').replace(/\n/g, '\r\n'),
    hash: fingerprint(task, path, link),
    ...timing(task, now),
  }
}

// --- The plan -------------------------------------------------------------------------------------

export interface PlanInput {
  tasks: readonly MirrorTask[]
  projects: readonly MirrorProject[]
  scope: ReadonlySet<number>
  ledger: readonly LedgerEntry[]
  linkOf(taskId: number): string
  labels: Labels
  now: number
  /** Compare every item with Outlook again, also those the ledger has as written. */
  recheck?: boolean
}

export interface Plan {
  ops: PlannedOp[]
  /** Open entries whose task is not among the open tasks in scope: look each one up. */
  gone: LedgerEntry[]
}

/** The tasks that belong in Outlook: open, with a due date, in scope, never Vicu's own data tasks. */
export function wantedTasks(tasks: readonly MirrorTask[], scope: ReadonlySet<number>): Map<number, MirrorTask> {
  const wanted = new Map<number, MirrorTask>()
  for (const task of tasks) {
    if (!task || typeof task.id !== 'number' || task.id <= 0 || typeof task.title !== 'string') continue
    if (task.done === true || !scope.has(task.project_id) || isHiddenTask(task.description) || dueInstant(task.due_date) === null) continue
    wanted.set(task.id, task)
  }
  return wanted
}

export function planMirror(input: PlanInput): Plan {
  const paths = new Map(input.projects.map((p) => [p.id, p.path]))
  const wanted = wantedTasks(input.tasks, input.scope)
  const ops: PlannedOp[] = []
  const gone: LedgerEntry[] = []
  const open = new Map<number, LedgerEntry[]>()
  const byKey = new Map<string, LedgerEntry>()
  for (const entry of input.ledger) {
    byKey.set(`${entry.taskId}|${entry.due}`, entry)
    if (entry.state === 'open') open.set(entry.taskId, [...(open.get(entry.taskId) ?? []), entry])
  }

  for (const [taskId, task] of wanted) {
    const due = dueInstant(task.due_date)!
    const path = paths.get(task.project_id) ?? ''
    const item = itemOf(task, path, input.linkOf(taskId), input.labels, input.now)
    const doneAt = dueInstant(task.done_at)
    const repeating = isRepeatingTask(task)
    const held = open.get(taskId) ?? []
    const next = { taskId, due, hash: item.hash!, doneAt, repeating, state: 'open' as const, title: item.subject!, path }
    const preview = { title: item.subject!, path, due, dateOnly: isDateOnly(due) }
    const upsert = (action: MirrorAction, previous?: LedgerEntry): PlannedOp => ({
      action,
      op: {
        op: 'upsert', taskId, due, ...item,
        ...(previous?.entryId ? { entryId: previous.entryId } : {}),
        ...(previous && previous.due !== due ? { previousDue: previous.due } : {}),
      },
      previous,
      next,
      preview: { action, ...preview },
    })

    const same = byKey.get(`${taskId}|${due}`)
    if (same) {
      // Reopened (a completion undone): the item of this occurrence comes back, the later one goes.
      // Otherwise an older open one is an occurrence whose completion did not get through last time.
      for (const other of held) if (other !== same) ops.push(same.state === 'done' ? removal(other) : completion(other))
      if (same.state === 'done' || same.hash !== item.hash || input.recheck) ops.push(upsert('update', same))
      continue
    }
    const current = held[held.length - 1]
    if (!current) {
      ops.push(upsert('create'))
      continue
    }
    for (const other of held) if (other !== current) ops.push(completion(other))
    const completed = (repeating || current.repeating) && doneAt !== null && doneAt !== current.doneAt
    if (completed) {
      ops.push(completion(current), upsert('create'))
    } else {
      ops.push(upsert('reschedule', current))
    }
  }

  for (const [taskId, entries] of open) if (!wanted.has(taskId)) gone.push(...entries)
  return { ops, gone }
}

const previewOf = (action: MirrorAction, entry: LedgerEntry): MirrorPreviewItem => ({ action, title: entry.title, path: entry.path, due: entry.due, dateOnly: isDateOnly(entry.due) })
const target = (entry: LedgerEntry) => ({ taskId: entry.taskId, due: entry.due, ...(entry.entryId ? { entryId: entry.entryId } : {}) })

export function completion(entry: LedgerEntry): PlannedOp {
  return { action: 'complete', op: { op: 'complete', ...target(entry) }, previous: entry, preview: previewOf('complete', entry) }
}

export function removal(entry: LedgerEntry): PlannedOp {
  return { action: 'remove', op: { op: 'remove', ...target(entry) }, previous: entry, preview: previewOf('remove', entry) }
}

/**
 * What to do with an entry whose task is not open and in scope any more, from a read of the task.
 * `keep`: the read did not tell (offline, no permission), so nothing is touched.
 */
export function decideGone(entry: LedgerEntry, scope: ReadonlySet<number>, read: { success: true; data: unknown } | { success: false; statusCode?: number }): PlannedOp | 'keep' {
  if (!read.success) return read.statusCode === 404 ? removal(entry) : 'keep'
  const task = read.data as MirrorTask | null
  if (!task || task.id !== entry.taskId) return 'keep'
  if (task.done === true) return completion(entry)
  // Open, dated and in scope after all: the list was read a moment earlier. The next run has it.
  if (wantedTasks([task], scope).size > 0) return 'keep'
  return removal(entry)
}

/** More than this many removals at once, and more than half of what is there, need a yes first. */
export const REMOVALS_WITHOUT_ASKING = 10
export function tooManyRemovals(ops: readonly PlannedOp[], openEntries: number): number {
  const removals = ops.filter((op) => op.action === 'remove').length
  return removals > REMOVALS_WITHOUT_ASKING && removals * 2 > openEntries ? removals : 0
}

export interface OpResult {
  result?: string
  entryId?: string
  message?: string
}

/** The ledger after Outlook answered; an operation that failed leaves its entry as it was. */
export function applyResults(ledger: readonly LedgerEntry[], ops: readonly PlannedOp[], results: readonly OpResult[]): { ledger: LedgerEntry[]; failed: string[] } {
  let next = [...ledger]
  const failed: string[] = []
  const without = (entry: Pick<LedgerEntry, 'taskId' | 'due'> | undefined) => {
    if (entry) next = next.filter((e) => e.taskId !== entry.taskId || e.due !== entry.due)
  }
  ops.forEach((planned, i) => {
    const answer = results[i]
    if (!answer || !answer.result || answer.result === 'error') {
      failed.push(answer?.message ?? 'no answer') // i18n-ignore: a technical detail
      return
    }
    without(planned.previous)
    if (planned.op.op === 'upsert' && planned.next) {
      without(planned.next)
      next.push({ ...planned.next, entryId: answer.entryId ?? '' })
    } else if (planned.op.op === 'complete' && planned.previous && answer.result !== 'absent') {
      next.push({ ...planned.previous, state: 'done', entryId: answer.entryId ?? planned.previous.entryId })
    }
  })
  return { ledger: next, failed }
}

/** Done entries are only kept for undoing a completion: the newest few per task, for 60 days. */
export function pruneLedger(ledger: readonly LedgerEntry[], now: number): LedgerEntry[] {
  return ledger.filter((entry) => entry.state === 'open' || entry.due > now - 60 * 24 * 3600_000)
}
