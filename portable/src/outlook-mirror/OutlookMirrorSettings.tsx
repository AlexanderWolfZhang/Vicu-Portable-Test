import { useCallback, useEffect, useMemo, useState } from 'react'
import { useTranslation } from 'react-i18next'
import { Checkbox } from '@/components/shared/Checkbox'
import type { MirrorAction, MirrorPreviewItem, MirrorProblem, MirrorProject, MirrorStatus, OutlookMirrorApi } from '../../../shared/outlook-mirror-types'

// Mirror to classic Outlook (fork-only), under Plan's settings. Copied to
// src/renderer/components/settings/ by portable/apply.mjs. Its texts live here, not in the app's
// catalogs, so an upstream change of those never breaks the build. i18n-ignore

const TEXT = {
  en: {
    title: 'Write tasks to classic Outlook',
    note: 'Tasks with a due date from the chosen projects appear in a separate "Vicu" calendar of classic Outlook, while Outlook is open. Vicu only changes items it wrote itself. Changes made in Outlook are not sent back. Titles and notes are stored in that mailbox.',
    enable: 'Write to Outlook',
    projects: 'Projects',
    projectsNote: 'A chosen project includes its subprojects.',
    loading: 'Loading projects...',
    preview: 'Preview',
    previewNone: 'Nothing to write: Outlook has everything already.',
    previewCount: (n: number) => `${n} changes (nothing is written by a preview)`,
    sync: 'Sync now',
    recheck: 'Check everything again',
    recheckNote: 'Also restores items deleted in Outlook.',
    confirmRemovals: 'Remove them and sync',
    running: 'Syncing...',
    mirrored: (n: number) => `${n} open tasks in Outlook`,
    checked: (at: string) => `Last compared ${at}`,
    last: (s: NonNullable<MirrorStatus['last']>, at: string) =>
      `Last write ${at}: ${s.created} new, ${s.updated} updated, ${s.completed} completed, ${s.removed} removed${s.failed ? `, ${s.failed} failed` : ''}`,
    allDay: 'all day',
    actions: { create: 'New', update: 'Update', reschedule: 'Move', complete: 'Complete', remove: 'Remove' } satisfies Record<MirrorAction, string>,
    problems: {
      unsupported: 'Only on Windows.',
      'not-connected': 'Connect to a Vikunja server first.',
      'account-changed': 'Paused: this is another server address or account than the one these items were written for. Go back to it to continue.',
      'no-projects': 'Choose at least one project.',
      vikunja: 'Vikunja could not be read. Vicu tries again later.',
      'outlook-missing': 'Classic Outlook is not installed on this PC.',
      'outlook-closed': 'Outlook is closed. Changes are written once it is open; Vicu never starts it.',
      'folder-not-ours': 'Outlook already has a "Vicu" calendar that Vicu did not make. Rename it, then sync again.',
      'outlook-failed': 'Outlook could not be written to. Vicu tries again later.',
      'some-failed': 'Some items could not be written. Vicu tries them again later.',
      'many-removals': 'Paused: an unusual number of items would be removed from the Vicu calendar.',
    } satisfies Record<MirrorProblem, string>,
  },
  zh: {
    title: '把任务写入 classic Outlook',
    note: '所选项目中带截止日期的任务,会在 Outlook 打开时写入它的独立日历"Vicu"。Vicu 只改自己写入的条目;在 Outlook 里的修改不会传回。标题和备注会保存在该邮箱中。',
    enable: '写入 Outlook',
    projects: '项目',
    projectsNote: '选中的项目包含它的子项目。',
    loading: '正在读取项目...',
    preview: '预览',
    previewNone: '没有要写入的内容,Outlook 已是最新。',
    previewCount: (n: number) => `${n} 项变更(预览不会写入任何内容)`,
    sync: '立即同步',
    recheck: '全部重新核对',
    recheckNote: '也会恢复在 Outlook 里被删掉的条目。',
    confirmRemovals: '确认移除并同步',
    running: '正在同步...',
    mirrored: (n: number) => `Outlook 中有 ${n} 个未完成任务`,
    checked: (at: string) => `上次比对 ${at}`,
    last: (s: NonNullable<MirrorStatus['last']>, at: string) =>
      `上次写入 ${at}: 新建 ${s.created},更新 ${s.updated},完成 ${s.completed},移除 ${s.removed}${s.failed ? `,失败 ${s.failed}` : ''}`,
    allDay: '全天',
    actions: { create: '新建', update: '更新', reschedule: '改期', complete: '完成', remove: '移除' } satisfies Record<MirrorAction, string>,
    problems: {
      unsupported: '仅支持 Windows。',
      'not-connected': '请先连接 Vikunja 服务器。',
      'account-changed': '已暂停:当前的服务器地址或账号,与写入这些条目时不同。切换回去后会继续。',
      'no-projects': '请至少选择一个项目。',
      vikunja: '暂时读不到 Vikunja,稍后会重试。',
      'outlook-missing': '这台电脑没有安装 classic Outlook。',
      'outlook-closed': 'Outlook 没有打开。打开后会写入;Vicu 不会启动它。',
      'folder-not-ours': 'Outlook 里已有一个不是 Vicu 创建的"Vicu"日历。请先给它改名,再同步。',
      'outlook-failed': '写入 Outlook 失败,稍后会重试。',
      'some-failed': '部分条目写入失败,稍后会重试。',
      'many-removals': '已暂停:将从 Vicu 日历移除的条目数量异常多。',
    } satisfies Record<MirrorProblem, string>,
  },
}

const bridge = (): OutlookMirrorApi | undefined => (window as unknown as { vicuOutlookMirror?: OutlookMirrorApi }).vicuOutlookMirror

const BUTTON = 'rounded-control border border-[var(--border-color)] px-3 py-1.5 text-sm text-[var(--text-primary)] disabled:opacity-50'
const POLL_MS = 3000
const PREVIEW_ROWS = 100

function depthOf(project: MirrorProject, byId: Map<number, MirrorProject>): number {
  let depth = 0
  for (let at = byId.get(project.parentId); at && depth < 12; at = byId.get(at.parentId)) depth++
  return depth
}

function underChosen(project: MirrorProject, byId: Map<number, MirrorProject>, chosen: ReadonlySet<number>): boolean {
  let steps = 0
  for (let at = byId.get(project.parentId); at && steps < 50; at = byId.get(at.parentId), steps++) if (chosen.has(at.id)) return true
  return false
}

export function OutlookMirrorSettings() {
  const { i18n } = useTranslation()
  const language = i18n.language
  const text = language?.toLowerCase().startsWith('zh') ? TEXT.zh : TEXT.en
  const [status, setStatus] = useState<MirrorStatus | null>(null)
  const [projects, setProjects] = useState<MirrorProject[] | null>(null)
  const [preview, setPreview] = useState<MirrorPreviewItem[] | null>(null)
  const [problem, setProblem] = useState<MirrorProblem | null>(null)
  const [busy, setBusy] = useState(false)

  useEffect(() => {
    const api = bridge()
    if (!api) return
    let live = true
    const read = () => void api.status().then((next) => live && setStatus(next)).catch(() => {})
    read()
    void api.projects().then((answer) => {
      if (!live) return
      if (answer.success) setProjects(answer.data)
      else setProblem(answer.problem)
    }).catch(() => {})
    const timer = setInterval(read, POLL_MS)
    return () => {
      live = false
      clearInterval(timer)
    }
  }, [])

  const byId = useMemo(() => new Map((projects ?? []).map((p) => [p.id, p])), [projects])
  const chosen = useMemo(() => new Set(status?.projectIds ?? []), [status?.projectIds])
  const time = useCallback((at: string | number, dateOnly = false) => {
    const date = new Date(at)
    return dateOnly ? date.toLocaleDateString(language) : date.toLocaleString(language, { dateStyle: 'short', timeStyle: 'short' })
  }, [language])

  const act = async (work: (api: OutlookMirrorApi) => Promise<void>) => {
    const api = bridge()
    if (!api) return
    setBusy(true)
    setProblem(null)
    try {
      await work(api)
    } catch {
      setProblem('outlook-failed')
    } finally {
      setBusy(false)
    }
  }
  const save = (patch: { enabled?: boolean; projectIds?: number[] }) => act(async (api) => {
    setPreview(null)
    setStatus(await api.save(patch))
  })
  const run = (options?: { recheck?: boolean; allowRemovals?: boolean }) => act(async (api) => {
    setPreview(null)
    setStatus(await api.run(options))
  })
  const showPreview = () => act(async (api) => {
    const answer = await api.preview()
    if (answer.success) setPreview(answer.data)
    else setProblem(answer.problem)
  })

  if (!status?.supported) return null
  const toggle = (id: number, on: boolean) => {
    const next = new Set(chosen)
    if (on) next.add(id)
    else next.delete(id)
    void save({ projectIds: [...next] })
  }
  const shownProblem = problem ?? status.problem ?? null
  const working = busy || status.running

  return (
    <div className="rounded-card border border-[var(--border-color)] bg-[var(--bg-primary)] p-5" data-outlook-mirror>
      <h2 className="mb-1 text-sm font-semibold text-[var(--text-primary)]">{text.title}</h2>
      <p className="mb-4 text-xs text-[var(--text-secondary)]">{text.note}</p>

      <div className="mb-1 text-sm text-[var(--text-primary)]">{text.projects}</div>
      <p className="mb-2 text-xs text-[var(--text-secondary)]">{text.projectsNote}</p>
      <div className="mb-4 max-h-64 overflow-y-auto rounded-control border border-[var(--border-color)] p-2">
        {!projects && !shownProblem && <p className="text-xs text-[var(--text-secondary)]">{text.loading}</p>}
        {(projects ?? []).map((project) => {
          const inherited = underChosen(project, byId, chosen)
          return (
            <label key={project.id} className="flex cursor-pointer items-center gap-2 py-1" style={{ paddingLeft: depthOf(project, byId) * 18 }}>
              <Checkbox
                checked={inherited || chosen.has(project.id)}
                disabled={inherited || busy}
                onChange={(event) => toggle(project.id, event.target.checked)}
              />
              <span className="truncate text-sm text-[var(--text-primary)]">{project.title}</span>
            </label>
          )
        })}
      </div>

      <label className="flex cursor-pointer items-center gap-2">
        <Checkbox
          checked={status.enabled}
          disabled={busy || (!status.enabled && chosen.size === 0)}
          onChange={(event) => void save({ enabled: event.target.checked })}
        />
        <span className="text-sm text-[var(--text-primary)]">{text.enable}</span>
      </label>

      <div className="mt-4 flex flex-wrap items-center gap-2">
        <button type="button" className={BUTTON} disabled={working || chosen.size === 0} onClick={() => void showPreview()}>{text.preview}</button>
        <button type="button" className={BUTTON} disabled={working || !status.enabled} onClick={() => void run()}>{text.sync}</button>
        <button type="button" className={BUTTON} disabled={working || !status.enabled} title={text.recheckNote} onClick={() => void run({ recheck: true })}>{text.recheck}</button>
        {status.running && <span className="text-xs text-[var(--text-secondary)]">{text.running}</span>}
      </div>

      {shownProblem && (
        <p className="mt-3 text-xs text-[var(--text-primary)]" role="status">
          {text.problems[shownProblem]}
          {!problem && status.detail ? ` (${status.detail})` : ''}
        </p>
      )}
      {!problem && status.problem === 'many-removals' && (
        <button type="button" className={`${BUTTON} mt-2`} disabled={working} onClick={() => void run({ allowRemovals: true })}>{text.confirmRemovals}</button>
      )}

      <div className="mt-3 text-xs text-[var(--text-secondary)]">
        <p>{text.mirrored(status.mirrored)}</p>
        {status.checkedAt && <p>{text.checked(time(status.checkedAt))}</p>}
        {status.last && <p>{text.last(status.last, time(status.last.at))}</p>}
      </div>

      {preview && (
        <div className="mt-3 border-t border-[var(--border-color)] pt-3">
          <p className="mb-2 text-xs text-[var(--text-secondary)]">{preview.length === 0 ? text.previewNone : text.previewCount(preview.length)}</p>
          <ul className="max-h-64 overflow-y-auto">
            {preview.slice(0, PREVIEW_ROWS).map((item, index) => (
              <li key={index} className="py-1 text-xs text-[var(--text-primary)]">
                <span className="font-medium">{text.actions[item.action]}</span>
                {' · '}{item.title}{' · '}{time(item.due, item.dateOnly)}{item.dateOnly ? ` ${text.allDay}` : ''}
                <span className="block text-[var(--text-secondary)]">{item.path}</span>
              </li>
            ))}
          </ul>
        </div>
      )}
    </div>
  )
}
