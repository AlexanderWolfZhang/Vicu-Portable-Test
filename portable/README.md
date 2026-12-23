# Vicu portable build

This fork builds a Windows portable version of upstream [rendyhd/Vicu](https://github.com/rendyhd/Vicu) and follows its releases.

## How it works

`.github/workflows/portable.yml` runs every 6 hours, on manual start, and when files in `portable/` change.
It reads the newest upstream release, and if this fork has no `portable-<tag>` release yet it:

1. checks out the upstream sources at that tag (this fork's `main` is never merged with upstream),
2. runs upstream's tests on the untouched sources,
3. runs `portable/apply.mjs`, which adds `src/main/portable.ts` and makes a few anchored edits,
4. typechecks, builds, and packages the single-file exe and a zip,
5. starts the unpacked app once and checks that its data lands next to it,
6. publishes both files and `SHA256SUMS.txt` as release `portable-<tag>`.

Manual start (Actions, Portable build, Run workflow): a tag to build, include pre-releases, force a rebuild.

## What portable mode changes (`portable/src/portable.ts`)

- User data in `VicuData` next to the program, not `%APPDATA%\vicu`.
- Launch on startup: a Run-key entry named `VicuPortable` that points at the portable file (not the temporary copy the single-file exe runs from).
- Notifications: its own AppUserModelID `com.rendyhd.vicu.portable`, registered with the display name "Vicu (Portable)" and an icon, so toasts work without a Start menu shortcut.
- The `vicu://` scheme is not registered.
- The update banner opens this fork's latest release.

Not covered: the browser extension link (its Windows wrapper would point at the temporary copy of the single-file exe).

## When a build fails

If `apply.mjs` reports an anchor that is not found, upstream changed one of the lines it edits. Open the file named in the error, adjust the `edits` list in `portable/apply.mjs`, push.

## Inherited upstream workflows

The upstream workflows (`build-*`, `release`, `pro-build`, `site`, `web-image`) were removed from this fork: they build installers on every push, publish to GHCR and GitHub Pages, and react to `v*` tags. They are in git history if needed.
