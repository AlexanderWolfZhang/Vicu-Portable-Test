# Vicu portable build

This fork builds a Windows portable version of upstream [rendyhd/Vicu](https://github.com/rendyhd/Vicu) and follows its releases.

## How it works

`.github/workflows/portable.yml` runs every 6 hours, on manual start, and when files in `portable/` change.
It reads the newest upstream release (pre-releases included: upstream publishes all its 3.x versions as pre-releases, so "latest" would stay at 3.0.0), and if this fork has no `portable-<tag>` release yet it:

1. checks out the upstream sources at that tag (this fork's `main` is never merged with upstream),
2. runs upstream's tests on the untouched sources,
3. runs `portable/apply.mjs`, which adds `src/main/portable.ts` and makes a few anchored edits,
4. typechecks, builds, and packages the single-file exe and a zip,
5. starts the unpacked app once and checks that its data lands next to it,
6. publishes both files and `SHA256SUMS.txt` as release `portable-<tag>`.

A push that changes `portable/` or the workflow rebuilds the release of the version it finds (the release is replaced).
Manual start (Actions, Portable build, Run workflow): a tag to build, include pre-releases (on by default), force a rebuild.
Scheduled and push runs follow pre-releases; to follow stable releases only, change the `INCLUDE_PRE` default in the workflow.

## What portable mode changes (`portable/src/portable.ts`)

- User data in `VicuData` next to the program, not `%APPDATA%\vicu`.
- Launch on startup: a shortcut `Vicu Portable.lnk` in the Startup folder (`shell:startup`) that points at the portable file (not the temporary copy the single-file exe runs from). It is rewritten at every start, so after moving the program, start it once. Nothing in portable mode writes to the registry.
- Notifications: its own AppUserModelID `Vicu.Portable`. Nothing is written to the registry or the Start menu for it; Windows shows the toast under that text.
- The `vicu://` scheme is not registered.
- The update banner opens this fork's latest release.

Not covered: the browser extension link (its Windows wrapper would point at the temporary copy of the single-file exe).

## When a build fails

If `apply.mjs` reports an anchor that is not found, upstream changed one of the lines it edits (the update banner link is optional and only warns). Open the file named in the error, adjust the `edits` list in `portable/apply.mjs`, push.

## Inherited upstream workflows

The upstream workflows (`build-*`, `release`, `pro-build`, `site`, `web-image`) were removed from this fork: they build installers on every push, publish to GHCR and GitHub Pages, and react to `v*` tags. They are in git history if needed.

## Writing tasks to classic Outlook

Settings, Pro, "Write tasks to classic Outlook" (off by default). Tasks with a due date from the chosen projects are written to a separate calendar named `Vicu` in the default mailbox of classic Outlook, while Outlook is open.

- One way only. Changes made in Outlook are not sent back; the next change of the task writes the item again.
- Each item has the task's link, its project path (`top\to\bottom`) and its notes. Outlook has one reminder per item: the first one still to come, never after the due time.
- Nothing is written unless a task changed. A change made in the app is written after about 10 seconds; one made elsewhere is found within 15 minutes.
- A repeating task never becomes a repeating Outlook item. When it is completed, its item is marked with a check mark and the next date becomes a new item.
- Items carry a hidden key. Vicu changes or removes only items with the matching key inside its own calendar, and its Outlook calendar reader skips them. Do not change the calendar's description: it holds the mark Vicu recognises the calendar by.
- A completed task's item stays, with a check mark. A task that is deleted, loses its due date or leaves the chosen projects has its item moved to Deleted Items.
- The list of written items is `VicuData\outlook-mirror.json`.

Files: `src/outlook-mirror/` (rules in `plan.ts`), `resources/outlook-mirror.ps1`, `tests/`. The edits of `outlook-calendar.ps1` in `apply.mjs` keep written items from coming back as events; they are required, so the build stops when upstream changes that code.

## Test builds

Push a branch named `test/<name>`: it publishes the pre-release `portable-<tag>-test-<name>` and leaves the release of `main` alone. Put a test build in a folder of its own, so it has its own `VicuData`.
