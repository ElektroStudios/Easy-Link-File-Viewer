---
name: easy-link-file-viewer
description: >-
  Develop, review, fix, refactor, test, document and release Easy Link File Viewer, the VB.NET Windows .lnk editor and CLI. Use for ShortcutFileInfo, Shell COM/PIDL, AppUserModelID, CLI parsing, WinForms, Jot, DPI, theming, raw hex viewing, native interop and project or CI changes. También para revisa, corrige, crea tests, mejora la interfaz, accesos directos, rutas relativas y regresiones.
---

# Easy Link File Viewer

## Scope and mandatory workflow

1. Treat the user's current local tree or supplied archive as authoritative. Inspect git status, the real projects, affected source, tests and relevant recent commits before changes; use remote history as reference, not permission to overwrite local work.
2. Read [repository-and-standards.md](references/repository-and-standards.md) and [lessons-and-regressions.md](references/lessons-and-regressions.md) for every implementation, review or testing task. Read the other relevant references in full before editing.
3. For shortcut persistence, virtual targets, AppUserModelID or native interfaces, read [shortcut-and-shell-semantics.md](references/shortcut-and-shell-semantics.md) and [com-and-native-interop.md](references/com-and-native-interop.md). For CLI work read [cli-contract.md](references/cli-contract.md).
4. For GUI, theme, startup, settings, DPI or raw viewer work, read [gui-and-persistence.md](references/gui-and-persistence.md). Review impacts on both GUI and CLI whenever changing Shared.
5. For verification read [testing-and-verification.md](references/testing-and-verification.md). For project files, versioning, docs, CI or handoff read [delivery-and-release.md](references/delivery-and-release.md).
6. Respect explicit user instructions, including review-only/static-only, restricted paths and changed-method-only delivery. Make small evidence-based changes and keep all unaffected behavior. Do not repair unrelated risks without scope authorization.
7. Keep inspection non-executing: do not launch inspected shortcut targets, follow unknown links, invoke cmd payloads, access external shares or edit registry associations as a side effect of reading or tests. Only explicit user actions may launch targets in the application.
8. Check actual tools and platform before verification. Do not require a fixed sandbox setup. Do not claim an unexecuted build, test, COM interaction or visual check succeeded.

## Definition of Done

- Preserve the net48 API surface, GUI/CLI behavior, real paths, project references, resources, explicit Compile entries and existing dependency-management style.
- Preserve `.lnk` fields, intentional empty values, native enum meanings, special targets, AppUserModelID and read-only state; distinguish fresh create from modify and explicit execution from inspection.
- Validate COM ABI, bounded binary parsing, ownership of PIDLs/RCWs/native memory, cleanup on exceptions and STA affinity for affected code.
- Preserve portable settings, MRU, shortcuts, light/dark styling, first-show order, handle recreation and DPI/font-dependent layout. No cloaking, arbitrary startup delays or broad workaround for a localized defect.
- Add or update meaningful regression tests for changed behavior; do not weaken assertions to make failures disappear. Use isolated temporary files and actual Windows integration tests where needed.
- Report actual build/test counts, skips, errors and unverified Windows behavior. No zero-test success.
- Preserve unrelated work and deliver only requested changes; use English code/comments/docs and commit title/body, Spanish explanation by default. Never commit, push or release without explicit authorization.
