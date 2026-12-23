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
//   - "Launch on startup" is a shortcut to the portable executable in the user's Startup folder,
//     not a registry Run entry: it does not collide with an installed Vicu's entry, never points
//     into %TEMP%, and is rewritten at every start, so moving the program only needs one start;
//   - the AppUserModelID is its own, so desktop notifications are not tied to an installed Vicu.
//     Nothing is written to the registry or the Start menu for notifications: Windows shows the
//     toast under the id's text. Nothing in portable mode writes to the registry;
//   - the vicu:// scheme is not registered (the path would be the temporary copy);
//   - the update banner links to this fork's releases.

import { app, shell } from 'electron'
import { accessSync, constants, existsSync, mkdirSync, rmSync } from 'fs'
import { dirname, join } from 'path'
import type { LoginItemSettingsPayload } from './login-item-settings'

// Replaced with the fork's "owner/repo" by portable/apply.mjs.
const FORK_REPO = '__PORTABLE_REPO__'

// The text Windows shows as the source of a toast when the id has no shortcut or registry entry.
const PORTABLE_APP_ID = 'Vicu.Portable'
const STARTUP_SHORTCUT_NAME = 'Vicu Portable.lnk'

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

function setUpDataDir(portable: PortableInfo): void {
  // A throwaway profile (tests) keeps winning: index.ts applies it after this module.
  if (process.env.VICU_USER_DATA_DIR) return
  try {
    const dataDir = join(portable.dir, 'VicuData')
    mkdirSync(dataDir, { recursive: true })
    accessSync(dataDir, constants.W_OK)
    app.setPath('userData', dataDir)
  } catch (err) {
    // A read-only folder: keep the default profile instead of failing to start.
    console.error('Portable data folder is not writable, using the default profile:', err)
  }
}

if (info) setUpDataDir(info)

function quoteArg(arg: string): string {
  return /[\s"]/.test(arg) ? `"${arg.replace(/"/g, '\\"')}"` : arg
}

/**
 * "Launch on startup" of a portable run: a shortcut in the Startup folder. Returns true when it
 * handled the setting (every portable run), so the caller does not touch the registry login item.
 * A call that names a login item (the clean-up of an older Windows build's entry) is ignored.
 */
export function applyPortableStartup(settings: LoginItemSettingsPayload): boolean {
  if (!info) return false
  if (settings.name !== undefined) return true
  const shortcut = join(
    app.getPath('appData'),
    'Microsoft',
    'Windows',
    'Start Menu',
    'Programs',
    'Startup',
    STARTUP_SHORTCUT_NAME,
  )
  try {
    if (!settings.openAtLogin) {
      rmSync(shortcut, { force: true })
      return true
    }
    const written = shell.writeShortcutLink(shortcut, 'create', {
      target: info.exe,
      args: (settings.args ?? []).map(quoteArg).join(' '),
      cwd: info.dir,
      description: 'Vicu (portable)',
    })
    if (!written) console.warn('Could not write the startup shortcut:', shortcut)
  } catch (err) {
    console.warn('Could not update the startup shortcut:', err)
  }
  return true
}

/** The release the update banner opens: this fork's latest portable release. */
export function portableRelease<T>(release: T): T {
  if (!info || typeof release !== 'object' || release === null) return release
  return { ...(release as object), html_url: `https://github.com/${FORK_REPO}/releases/latest` } as T
}
