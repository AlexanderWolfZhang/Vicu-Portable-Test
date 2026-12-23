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

// Edits. Each one lists the forms of the code it may find (`variants`, newest first) and the import
// it needs. The import is added only when a variant was applied, so a skipped optional edit leaves
// no unused import behind. `optional` edits only warn when no variant is found: they decorate the
// build (the update banner link) and an older or newer upstream may not have that code.
const edits = [
  {
    file: 'src/main/index.ts',
    import: "import { isPortable, portableAppId } from './portable'\n",
    variants: [
      {
        find: 'app.setAppUserModelId(appUserModelId(',
        replace: 'app.setAppUserModelId(portableAppId() ?? appUserModelId(',
      },
    ],
  },
  {
    file: 'src/main/index.ts',
    import: "import { isPortable, portableAppId } from './portable'\n",
    variants: [
      {
        find: 'app.isPackaged && !process.env.VICU_USER_DATA_DIR && !app.isDefaultProtocolClient(',
        replace: 'app.isPackaged && !process.env.VICU_USER_DATA_DIR && !isPortable && !app.isDefaultProtocolClient(',
      },
    ],
  },
  {
    file: 'src/main/startup-env.ts',
    import: "import { applyPortableStartup } from './portable'\n",
    variants: [
      {
        find: 'setLoginItemSettings: (settings) => app.setLoginItemSettings(settings),',
        replace:
          'setLoginItemSettings: (settings) => {\n      if (!applyPortableStartup(settings)) app.setLoginItemSettings(settings)\n    },',
      },
    ],
  },
  {
    file: 'src/main/update-checker.ts',
    optional: true,
    import: "import { portableRelease } from './portable'\n",
    variants: [
      {
        // Vicu 3.0.1 and later.
        find: 'updateStatusFromRelease(currentVersion, JSON.parse(body), Date.now())',
        replace: 'updateStatusFromRelease(currentVersion, portableRelease(JSON.parse(body)), Date.now())',
      },
      {
        // Vicu 3.0.0 and earlier.
        find: 'const data = JSON.parse(body)',
        replace: 'const data = portableRelease(JSON.parse(body))',
      },
    ],
  },
]

let failed = false
for (const edit of edits) {
  const path = join(target, edit.file)
  let text = readFileSync(path, 'utf8')
  let applied = false
  for (const variant of edit.variants) {
    if (text.includes(variant.replace)) {
      applied = true // already applied
      break
    }
    const count = text.split(variant.find).length - 1
    if (count === 1) {
      text = text.replace(variant.find, () => variant.replace)
      applied = true
      break
    }
    if (count > 1) {
      console.error(`::error file=${edit.file}::anchor found ${count} times (expected 1): ${variant.find}`)
      failed = true
      applied = null
      break
    }
  }
  if (applied === null) continue
  if (!applied) {
    const tried = edit.variants.map((v) => v.find).join(' | ')
    if (edit.optional) {
      console.warn(`::warning file=${edit.file}::skipped, none of these found: ${tried}`)
    } else {
      console.error(`::error file=${edit.file}::none of these found: ${tried}`)
      failed = true
    }
    continue
  }
  if (!text.includes(edit.import)) text = edit.import + text
  writeFileSync(path, text)
}

if (failed) {
  console.error('Upstream changed code the portable build patches. Update portable/apply.mjs.')
  process.exit(1)
}
console.log(`Portable changes applied to ${target} (fork ${repo}).`)
