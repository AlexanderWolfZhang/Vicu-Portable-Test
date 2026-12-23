#!/usr/bin/env node
// Turns a checkout of upstream Vicu (rendyhd/Vicu) into the sources of the portable build.
//
//   node portable/apply.mjs <upstream-checkout-dir>
//
// It copies the fork-only files in and makes a few anchored edits. An edit whose anchor is not
// found exactly once fails the run: upstream changed that code, so look at it before shipping.
// The edits are idempotent, running the script twice changes nothing the second time.

import { copyFileSync, readFileSync, writeFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url))
const target = resolve(process.argv[2] ?? '')
if (!process.argv[2]) {
  console.error('usage: node portable/apply.mjs <upstream-checkout-dir>')
  process.exit(2)
}

const repo = process.env.GITHUB_REPOSITORY || process.env.PORTABLE_REPO
if (!repo || !/^[\w.-]+\/[\w.-]+$/.test(repo)) {
  console.error('GITHUB_REPOSITORY (owner/repo of the fork) is not set')
  process.exit(2)
}

// Fork-only files.
const portableSource = readFileSync(join(here, 'src', 'portable.ts'), 'utf8').replace('__PORTABLE_REPO__', repo)
writeFileSync(join(target, 'src', 'main', 'portable.ts'), portableSource)
copyFileSync(join(here, 'electron-builder.portable.yml'), join(target, 'electron-builder.portable.yml'))

// Edits. `prepend` puts a line at the top of the file; `replace` swaps an anchor found once.
const edits = [
  {
    file: 'src/main/index.ts',
    // First import of the file: the module runs before the rest and sets the user data folder.
    prepend: "import { isPortable, portableAppId } from './portable'\n",
  },
  {
    file: 'src/main/index.ts',
    find: 'app.setAppUserModelId(appUserModelId(',
    replace: 'app.setAppUserModelId(portableAppId() ?? appUserModelId(',
  },
  {
    file: 'src/main/index.ts',
    find: 'app.isPackaged && !process.env.VICU_USER_DATA_DIR && !app.isDefaultProtocolClient(',
    replace: 'app.isPackaged && !process.env.VICU_USER_DATA_DIR && !isPortable && !app.isDefaultProtocolClient(',
  },
  {
    file: 'src/main/startup-env.ts',
    prepend: "import { withPortableLoginItem } from './portable'\n",
  },
  {
    file: 'src/main/startup-env.ts',
    find: 'setLoginItemSettings: (settings) => app.setLoginItemSettings(settings),',
    replace: 'setLoginItemSettings: (settings) => app.setLoginItemSettings(withPortableLoginItem(settings)),',
  },
  {
    file: 'src/main/update-checker.ts',
    prepend: "import { portableRelease } from './portable'\n",
  },
  {
    file: 'src/main/update-checker.ts',
    find: 'updateStatusFromRelease(currentVersion, JSON.parse(body), Date.now())',
    replace: 'updateStatusFromRelease(currentVersion, portableRelease(JSON.parse(body)), Date.now())',
  },
]

let failed = false
for (const edit of edits) {
  const path = join(target, edit.file)
  let text = readFileSync(path, 'utf8')
  if (edit.prepend !== undefined) {
    if (!text.includes(edit.prepend)) text = edit.prepend + text
  } else if (text.includes(edit.replace)) {
    // Already applied.
  } else {
    const count = text.split(edit.find).length - 1
    if (count !== 1) {
      console.error(`::error file=${edit.file}::anchor found ${count} times (expected 1): ${edit.find}`)
      failed = true
      continue
    }
    text = text.replace(edit.find, () => edit.replace)
  }
  writeFileSync(path, text)
}

if (failed) {
  console.error('Upstream changed code the portable build patches. Update portable/apply.mjs.')
  process.exit(1)
}
console.log(`Portable changes applied to ${target} (fork ${repo}).`)
