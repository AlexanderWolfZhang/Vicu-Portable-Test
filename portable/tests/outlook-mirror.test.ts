// Copied to src/main/__tests__ by portable/apply.mjs and run in the build after the edits.
import { describe, expect, it } from 'vitest'
import {
  LABELS, applyResults, decideGone, fingerprint, noteText, planMirror, projectList, projectsInScope, timing, tooManyRemovals,
  type LedgerEntry, type MirrorTask, type PlanInput, type PlannedOp,
} from '../outlook-mirror/plan'

const at = (day: number, h = 0, m = 0, s = 0) => new Date(2026, 11, day, h, m, s)
const iso = (d: Date) => d.toISOString()
const now = at(24, 12).getTime()
const { projects, archived } = projectList([
  { id: 1, title: 'Work', parent_project_id: 0 },
  { id: 2, title: 'Tooling', parent_project_id: 1 },
  { id: 3, title: 'Vicu', parent_project_id: 2 },
  { id: 4, title: 'Home', parent_project_id: 0 },
  { id: 5, title: 'Old', parent_project_id: 1, is_archived: true },
  { id: 6, title: 'Loop a', parent_project_id: 7 },
  { id: 7, title: 'Loop b', parent_project_id: 6 },
])
const scope = projectsInScope(projects, archived, [1])
const task = (over: Partial<MirrorTask> = {}): MirrorTask => ({ id: 10, title: 'Call', project_id: 3, due_date: iso(at(26, 15)), description: '', reminders: [], done: false, done_at: '0001-01-01T00:00:00Z', repeat_after: 0, repeat_mode: 0, ...over })
const input = (tasks: MirrorTask[], ledger: LedgerEntry[] = [], over: Partial<PlanInput> = {}): PlanInput => ({ tasks, projects, scope, ledger, linkOf: (id) => `https://v.example/tasks/${id}`, labels: LABELS.en, now, ...over })
const write = (ledger: LedgerEntry[], ops: PlannedOp[]) => applyResults(ledger, ops, ops.map((o, i) => ({ result: o.op.op === 'upsert' ? 'created' : o.op.op === 'complete' ? 'completed' : 'removed', entryId: `E${i}` }))).ledger
const actions = (ops: PlannedOp[]) => ops.map((o) => `${o.action}:${o.op.taskId}`)

describe('projects', () => {
  it('has the path from the top and survives a loop', () => {
    expect(projects.find((p) => p.id === 3)?.path).toBe('Work\\Tooling\\Vicu')
    expect(projects.find((p) => p.id === 6)?.path).toBe('Loop b\\Loop a')
  })
  it('includes subprojects, never archived or other ones', () => {
    expect([...scope].sort()).toEqual([1, 2, 3])
  })
})

describe('what is written', () => {
  it('leaves out done, undated, out of scope and Vicu data tasks', () => {
    const { ops } = planMirror(input([
      task(), task({ id: 11, done: true }), task({ id: 12, due_date: '0001-01-01T00:00:00Z' }), task({ id: 13, project_id: 4 }),
      task({ id: 14, description: '<!-- vicu-prefs:{} -->' }),
    ]))
    expect(actions(ops)).toEqual(['create:10'])
    expect(ops[0].op.body).toBe('https://v.example/tasks/10\r\nProject: Work\\Tooling\\Vicu')
  })
  it('writes nothing twice, also when time passes a reminder', () => {
    const t = task({ reminders: [{ reminder: iso(at(26, 14)) }] })
    const ledger = write([], planMirror(input([t])).ops)
    expect(planMirror(input([t], ledger)).ops).toEqual([])
    expect(planMirror(input([t], ledger, { now: at(26, 14, 30).getTime() })).ops).toEqual([])
    expect(actions(planMirror(input([t], ledger, { recheck: true })).ops)).toEqual(['update:10'])
  })
  it('updates on a change of title, note, reminder or project path', () => {
    const base = fingerprint(task(), 'a', 'l')
    for (const other of [task({ title: 'x' }), task({ description: '<p>n</p>' }), task({ reminders: [{ reminder: iso(at(26, 9)) }] })]) expect(fingerprint(other, 'a', 'l')).not.toBe(base)
    expect(fingerprint(task(), 'b', 'l')).not.toBe(base)
    expect(fingerprint(task({ done_at: iso(at(1)) }), 'a', 'l')).toBe(base)
  })
})

describe('dates', () => {
  it('moves the item of a task that got another date', () => {
    const ledger = write([], planMirror(input([task()])).ops)
    const { ops } = planMirror(input([task({ due_date: iso(at(28, 9)) })], ledger))
    expect(actions(ops)).toEqual(['reschedule:10'])
    expect(ops[0].op).toMatchObject({ previousDue: at(26, 15).getTime(), entryId: 'E0' })
    expect(write(ledger, ops)).toHaveLength(1)
  })
  it('puts a due time at that time with one reminder still to come', () => {
    expect(timing(task(), now)).toEqual({ allDay: false, start: at(26, 15).getTime(), end: at(26, 15).getTime(), reminderMinutes: null })
    const reminders = [at(23, 9), at(26, 14, 30), at(26, 14), at(27, 9)].map((d) => ({ reminder: iso(d) }))
    expect(timing(task({ reminders }), now).reminderMinutes).toBe(60)
    expect(timing(task({ reminders: [{ reminder: iso(at(27, 9)) }] }), now).reminderMinutes).toBeNull()
  })
  it('makes a date an all-day item, or a span when it reminds on the day itself', () => {
    const dated = (reminder?: Date) => task({ due_date: iso(at(26, 23, 59, 59)), reminders: reminder ? [{ reminder: iso(reminder) }] : [] })
    expect(timing(dated(), now)).toEqual({ allDay: true, day: '2026-12-26', reminderMinutes: null })
    expect(timing(dated(at(25, 9)), now)).toEqual({ allDay: true, day: '2026-12-26', reminderMinutes: 15 * 60 })
    expect(timing(dated(at(26, 9)), now)).toEqual({ allDay: false, start: at(26, 9).getTime(), end: at(26, 23, 59).getTime(), reminderMinutes: 0 })
  })
})

describe('repeating tasks', () => {
  const first = task({ repeat_after: 86400 })
  const second = task({ repeat_after: 86400, due_date: iso(at(27, 15)), done_at: iso(at(24, 11)) })
  const ledger = write([], planMirror(input([first])).ops)
  it('completes the occurrence and makes the next one', () => {
    const { ops } = planMirror(input([second], ledger))
    expect(actions(ops)).toEqual(['complete:10', 'create:10'])
    const after = write(ledger, ops)
    expect(after.map((e) => e.state)).toEqual(['done', 'open'])
    expect(planMirror(input([second], after)).ops).toEqual([])
  })
  it('only moves it when the date was edited by hand', () => {
    expect(actions(planMirror(input([{ ...second, done_at: first.done_at }], ledger)).ops)).toEqual(['reschedule:10'])
  })
  it('takes the next one back when the completion is undone', () => {
    const after = write(ledger, planMirror(input([second], ledger)).ops)
    const { ops } = planMirror(input([first], after))
    expect(actions(ops)).toEqual(['remove:10', 'update:10'])
    expect(write(after, ops).map((e) => [e.state, e.due])).toEqual([['open', at(26, 15).getTime()]])
  })
  it('tries a completion again that did not get through', () => {
    const { ops } = planMirror(input([second], ledger))
    const half = applyResults(ledger, ops, [{ result: 'error', message: 'x' }, { result: 'created', entryId: 'N' }])
    expect(half.failed).toEqual(['x'])
    expect(actions(planMirror(input([second], half.ledger)).ops)).toEqual(['complete:10'])
  })
})

describe('tasks that are gone', () => {
  const [entry] = write([], planMirror(input([task()])).ops)
  it('looks them up and never guesses', () => {
    expect(planMirror(input([], [entry])).gone).toEqual([entry])
    const decide = (read: Parameters<typeof decideGone>[2]) => {
      const d = decideGone(entry, scope, read)
      return d === 'keep' ? d : d.action
    }
    expect(decide({ success: true, data: task({ done: true }) })).toBe('complete')
    expect(decide({ success: true, data: task({ due_date: null }) })).toBe('remove')
    expect(decide({ success: true, data: task({ project_id: 4 }) })).toBe('remove')
    expect(decide({ success: true, data: task() })).toBe('keep')
    expect(decide({ success: false, statusCode: 404 })).toBe('remove')
    expect(decide({ success: false, statusCode: 403 })).toBe('keep')
    expect(decide({ success: false })).toBe('keep')
  })
  it('asks before a large removal', () => {
    const removals = (n: number) => Array.from({ length: n }, () => ({ action: 'remove' }) as PlannedOp)
    expect(tooManyRemovals(removals(10), 12)).toBe(0)
    expect(tooManyRemovals(removals(11), 12)).toBe(11)
    expect(tooManyRemovals(removals(11), 100)).toBe(0)
  })
})

describe('notes as text', () => {
  it('keeps lines, lists, checks, links and entities', () => {
    expect(noteText('<p>One &amp; <strong>two</strong></p><p>\u4e2d\u6587<br>next</p>', '[image]')).toBe('One & two\n\n\u4e2d\u6587\nnext')
    expect(noteText('<ul><li><p>a</p></li><li><p>b</p></li></ul>', '')).toMatch(/^- a\n+- b$/)
    expect(noteText('<ul data-type="taskList"><li data-type="taskItem" data-checked="true"><label contenteditable="false"><input type="checkbox"><span></span></label><div><p>did</p></div></li></ul>', '')).toBe('[x] did')
    expect(noteText('<a href="https://x.y">site</a> <a href="https://z">https://z</a>', '')).toBe('site (https://x.y) https://z')
    expect(noteText('<p>x</p>[[image:4]]<!-- notelink:a -->', '[image]')).toBe('x\n\n[image]')
    expect(noteText('&lt;b&gt; &#20013;', '')).toBe('<b> \u4e2d')
  })
})

