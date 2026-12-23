// Portable mode. A fork-only file: portable/apply.mjs copies it to src/main/portable.ts of the
// upstream sources at build time, and index.ts imports it first so it runs before anything reads
// app.getPath('userData'). Nothing here runs outside Windows.
//
// Two forms are detected:
//   - the single-file build (electron-builder "portable" target): the launcher exports
//     PORTABLE_EXECUTABLE_FILE and PORTABLE_EXECUTABLE_DIR. process.execPath is then a copy unpacked
//     to %TEMP% that disappears, so every path that must outlive the process uses the launcher.
//   - the zip build: a file named portable.flag next to Vicu.exe.
//
// What it does:
//   - user data goes to VicuData next to the executable (not %APPDATA%\vicu);
//   - "Launch on startup" writes the portable executable to the Run key under its own name, so it
//     does not collide with an installed Vicu's entry and never points into %TEMP%;
//   - the AppUserModelID is its own and is registered with a display name and icon, so desktop
//     notifications are attributed to "Vicu (Portable)" without a Start menu shortcut;
//   - the vicu:// scheme is not registered (the path would be the temporary copy);
//   - the update banner links to this fork's releases.

import { app } from 'electron'
import { execFile } from 'child_process'
import { accessSync, constants, copyFileSync, existsSync, mkdirSync } from 'fs'
import { dirname, join } from 'path'
import type { LoginItemSettingsPayload } from './login-item-settings'

// Replaced with the fork's "owner/repo" by portable/apply.mjs.
const FORK_REPO = '__PORTABLE_REPO__'

const PORTABLE_APP_ID = 'com.rendyhd.vicu.portable'
const PORTABLE_DISPLAY_NAME = 'Vicu (Portable)'
const PORTABLE_RUN_NAME = 'VicuPortable'

interface PortableInfo {
  /** The file to start again: the launcher, or Vicu.exe of the zip build. */
  exe: string
  /** The folder it lives in. */
  dir: string
}

function detect(): PortableInfo | null {
  if (process.platform !== 'win32') return null
  const launcher = process.env.PORTABLE_EXECUTABLE_FILE
  if (launcher) {
    return { exe: launcher, dir: process.env.PORTABLE_EXECUTABLE_DIR || dirname(launcher) }
  }
  const dir = dirname(process.execPath)
  if (app.isPackaged && existsSync(join(dir, 'portable.flag'))) return { exe: process.execPath, dir }
  return null
}

const info = detect()

export const isPortable: boolean = info !== null

/** The AppUserModelID of a portable run, or null when this is not one. */
export function portableAppId(): string | null {
  return info ? PORTABLE_APP_ID : null
}

function setUpDataDir(portable: PortableInfo): string | null {
  // A throwaway profile (tests) keeps winning: index.ts applies it after this module.
  if (process.env.VICU_USER_DATA_DIR) return null
  try {
    const dataDir = join(portable.dir, 'VicuData')
    mkdirSync(dataDir, { recursive: true })
    accessSync(dataDir, constants.W_OK)
    app.setPath('userData', dataDir)
    return dataDir
  } catch (err) {
    // A read-only folder: keep the default profile instead of failing to start.
    console.error('Portable data folder is not writable, using the default profile:', err)
    return null
  }
}

// Notifications on Windows are attributed through HKCU\Software\Classes\AppUserModelId\<id>. An
// installed build gets that from its Start menu shortcut; a portable one has none, so it writes
// the display name and an icon file that stays on disk.
function registerToastIdentity(dataDir: string | null): void {
  const key = `HKCU\\Software\\Classes\\AppUserModelId\\${PORTABLE_APP_ID}`
  const add = (name: string, value: string): void => {
    execFile('reg', ['add', key, '/v', name, '/t', 'REG_SZ', '/d', value, '/f'], { windowsHide: true }, (err) => {
      if (err) console.warn(`Could not register notification ${name}:`, err.message)
    })
  }
  add('DisplayName', PORTABLE_DISPLAY_NAME)
  if (!dataDir) return
  try {
    const source = join(process.resourcesPath, 'resources', 'icon.png')
    const target = join(dataDir, 'icon.png')
    if (existsSync(source)) {
      copyFileSync(source, target)
      add('IconUri', target)
    }
  } catch (err) {
    console.warn('Could not copy the notification icon:', err)
  }
}

if (info) {
  const dataDir = setUpDataDir(info)
  registerToastIdentity(dataDir)
}

/** The login item of a portable run: its own Run-key name, and the launcher as the program. */
export function withPortableLoginItem(
  settings: LoginItemSettingsPayload,
): LoginItemSettingsPayload & { path?: string } {
  if (!info) return settings
  return { ...settings, name: settings.name ?? PORTABLE_RUN_NAME, path: info.exe }
}

/** The release the update banner opens: this fork's latest portable release. */
export function portableRelease<T>(release: T): T {
  if (!info || typeof release !== 'object' || release === null) return release
  return { ...(release as object), html_url: `https://github.com/${FORK_REPO}/releases/latest` } as T
}
