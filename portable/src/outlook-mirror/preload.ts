// Mirror to classic Outlook (fork-only): the settings page's calls. Copied to
// src/preload/outlook-mirror.ts by portable/apply.mjs.

import { contextBridge, ipcRenderer } from 'electron'
import type { OutlookMirrorApi } from '../shared/outlook-mirror-types'

export function exposeOutlookMirror(): void {
  const api: OutlookMirrorApi = {
    status: () => ipcRenderer.invoke('outlook-mirror:status'),
    projects: () => ipcRenderer.invoke('outlook-mirror:projects'),
    save: (patch) => ipcRenderer.invoke('outlook-mirror:save', patch),
    preview: () => ipcRenderer.invoke('outlook-mirror:preview'),
    run: (options) => ipcRenderer.invoke('outlook-mirror:run', options),
  }
  contextBridge.exposeInMainWorld('vicuOutlookMirror', api)
}
