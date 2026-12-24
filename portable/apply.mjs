#!/usr/bin/env node
// Turns a checkout of upstream Vicu (rendyhd/Vicu) into the sources of the portable build.
//
//   node portable/apply.mjs <upstream-checkout-dir>
//
// It copies the fork-only files in and makes a few anchored edits. An edit whose anchor is not
// found exactly once fails the run: upstream changed that code, so look at it before shipping.
// The edits are idempotent, running the script twice changes nothing the second time.

import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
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

// Mirror to classic Outlook: portable/src/outlook-mirror/ (see portable/README.md).
for (const [from, to] of [
  ['src/outlook-mirror/types.ts', 'src/shared/outlook-mirror-types.ts'],
  ['src/outlook-mirror/plan.ts', 'src/main/outlook-mirror/plan.ts'],
  ['src/outlook-mirror/service.ts', 'src/main/outlook-mirror/service.ts'],
  ['src/outlook-mirror/preload.ts', 'src/preload/outlook-mirror.ts'],
  ['src/outlook-mirror/OutlookMirrorSettings.tsx', 'src/renderer/components/settings/OutlookMirrorSettings.tsx'],
  ['resources/outlook-mirror.ps1', 'resources/outlook/outlook-mirror.ps1'],
  ['tests/outlook-mirror.test.ts', 'src/main/__tests__/outlook-mirror.test.ts'],
]) {
  mkdirSync(dirname(join(target, to)), { recursive: true })
  copyFileSync(join(here, from), join(target, to))
}

// Edits. Each one lists the forms of the code it may find (`variants`, newest first) and the import
// it needs, if any. The import is added only when a variant was applied, so a skipped optional edit leaves
// no unused import behind. `optional` edits only warn when no variant is found: they decorate the
// build (the update banner link) and an older or newer upstream may not have that code.
const edits = [
  // Imports are put on top, so the last one added runs first. That has to be ./portable (it sets the
  // data folder), so this edit of index.ts comes before the ones that import it.
  {
    file: 'src/main/index.ts',
    import: "import { startOutlookMirror } from './outlook-mirror/service'\n",
    variants: [
      {
        find: '    initNotifications()\n',
        replace: '    initNotifications()\n    startOutlookMirror()\n',
      },
    ],
  },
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

  // --- Mirror to classic Outlook ---
  // Vicu's reader of Outlook calendars must never read back what the mirror wrote. These three are
  // required: without them mirrored tasks would come back as events, so the build has to stop.
  {
    file: 'resources/outlook/outlook-calendar.ps1',
    variants: [
      {
        find: '      param($folder, $account, $depth)\n',
        replace:
          '      param($folder, $account, $depth)\n' +
          "      # Vicu's own mirror calendar is never offered as a calendar to read.\n" +
          "      if (([string]$folder.Description).Contains('[vicu-mirror:')) { return }\n",
      },
    ],
  },
  {
    file: 'resources/outlook/outlook-calendar.ps1',
    variants: [
      {
        find: '      $items = $folder.Items\n',
        replace:
          '      # Items the mirror wrote (also when moved to another calendar) are never read back.\n' +
          '      $own = @{}\n' +
          "      $marked = $folder.Items.Restrict('@SQL=\"http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/VicuMirrorKey/0x0000001f\" IS NOT NULL')\n" +
          '      for ($i = 1; $i -le $marked.Count; $i++) { $own[[string]$marked.Item($i).EntryID] = $true }\n' +
          '      $items = $folder.Items\n',
      },
    ],
  },
  {
    file: 'resources/outlook/outlook-calendar.ps1',
    variants: [
      {
        find: '        if ($item.Class -eq 26) {',
        replace: '        if ($item.Class -eq 26 -and -not $own.ContainsKey([string]$item.EntryID)) {',
      },
    ],
  },
  {
    // Optional: without it a change made in the app is found by the 15-minute comparison.
    file: 'src/main/ipc-handlers.ts',
    optional: true,
    import: "import { outlookMirrorSoon } from './outlook-mirror/service'\n",
    variants: [
      {
        find: 'function notifyViewerSync(): void {\n',
        replace: 'function notifyViewerSync(): void {\n  outlookMirrorSoon()\n',
      },
    ],
  },
  {
    file: 'src/preload/index.ts',
    optional: true,
    import: "import { exposeOutlookMirror } from './outlook-mirror'\n",
    variants: [
      {
        find: "contextBridge.exposeInMainWorld('api', api)\n",
        replace: "contextBridge.exposeInMainWorld('api', api)\nexposeOutlookMirror()\n",
      },
    ],
  },
  {
    file: 'src/renderer/views/SettingsView.tsx',
    optional: true,
    import: "import { OutlookMirrorSettings } from '@/components/settings/OutlookMirrorSettings'\n",
    variants: [
      {
        find: '          {fullConfig && !fullConfig.standalone_mode && <PlannerSettings config={fullConfig} onChange={handleQuickEntryChange} />}\n',
        replace:
          '          {fullConfig && !fullConfig.standalone_mode && <PlannerSettings config={fullConfig} onChange={handleQuickEntryChange} />}\n' +
          '          {fullConfig && !fullConfig.standalone_mode && <OutlookMirrorSettings />}\n',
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
  if (edit.import && !text.includes(edit.import)) text = edit.import + text
  writeFileSync(path, text)
}

if (failed) {
  console.error('Upstream changed code the portable build patches. Update portable/apply.mjs.')
  process.exit(1)
}
console.log(`Portable changes applied to ${target} (fork ${repo}).`)
