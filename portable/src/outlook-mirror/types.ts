// Mirror to classic Outlook (a fork-only feature): the shapes the settings page and the main process
// share. Copied to src/shared/outlook-mirror-types.ts by portable/apply.mjs. Pure types.

export type MirrorAction = 'create' | 'update' | 'reschedule' | 'complete' | 'remove'

/** Why nothing is written now; the settings page has the sentence. */
export type MirrorProblem =
  | 'unsupported'
  | 'not-connected'
  | 'account-changed'
  | 'no-projects'
  | 'vikunja'
  | 'outlook-missing'
  | 'outlook-closed'
  | 'folder-not-ours'
  | 'outlook-failed'
  | 'some-failed'
  | 'many-removals'

export interface MirrorProject {
  id: number
  title: string
  parentId: number
  /** `top\to\bottom`. */
  path: string
}

export interface MirrorPreviewItem {
  action: MirrorAction
  title: string
  path: string
  /** Due date, ms. */
  due: number
  dateOnly: boolean
}

export interface MirrorRunSummary {
  at: string
  created: number
  updated: number
  completed: number
  removed: number
  failed: number
}

export interface MirrorStatus {
  supported: boolean
  enabled: boolean
  running: boolean
  /** The chosen projects; their subprojects are included. */
  projectIds: number[]
  /** Open items Vicu keeps in Outlook now. */
  mirrored: number
  /** When Vikunja was last compared. */
  checkedAt?: string
  /** The last run that wrote something. */
  last?: MirrorRunSummary
  problem?: MirrorProblem
  /** Technical detail of the problem, or the number of removals waiting. */
  detail?: string
}

export type MirrorAnswer<T> = { success: true; data: T } | { success: false; problem: MirrorProblem; detail?: string }

export interface OutlookMirrorApi {
  status(): Promise<MirrorStatus>
  projects(): Promise<MirrorAnswer<MirrorProject[]>>
  save(patch: { enabled?: boolean; projectIds?: number[] }): Promise<MirrorStatus>
  /** What a sync would write now; writes nothing. */
  preview(): Promise<MirrorAnswer<MirrorPreviewItem[]>>
  /** Sync now. `recheck` compares every item with Outlook again; `allowRemovals` confirms a large removal. */
  run(options?: { recheck?: boolean; allowRemovals?: boolean }): Promise<MirrorStatus>
}
