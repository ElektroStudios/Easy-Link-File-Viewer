# Lessons and regression history

## Evidence and precedence

This baseline was reconstructed from the supplied source archive, README, changelog, the 82 commit messages on master at 148bcbcffa105d94cf51a161bfbd2086c3e1d120 and maintainer-provided historical conversations. Historical assistant assertions and counts are not current verification. Use current source/tests and actual reproduced behavior first. Do not copy rejected patches or repeat private conversation material in public artifacts.

| Evidence | Regression / decision to preserve |
|---|---|
| v1.5 / issues #2,#7,#8,#9,#10 | Explorer context-menu integration, bounded native buffers, toolbars, saving read-only links, executable-local cache |
| v1.6 / issues #5,#11 | Experimental MSI targets, optional Raw/editor toolbar/MRU, description-read failure handling, exclusive theme selection |
| v1.6.1 | PropertyGrid view-mode persistence conflict; do not reintroduce competing trackers |
| v1.6.2 / #14 / 9123a6e | Native GetShowCmd recognition; preserve show-state values |
| 9085d5a / PR #12 | Keep keyboard shortcuts and contributor credit |
| v1.7–1.8.2 / #16,#19,#20 | Missing MRU recreate/error handling, virtual targets, AppUserModelID, dark title bar, only create registry entry when missing, styled message box |
| v1.9.0 / b0c8dc1 | CLI separated; Reflection.Emit removed; Raw viewer no longer holds file open during AppId save |
| v1.9.1 / c6c6268 / #21 | Portable relative path modes via Explorer and Command Prompt; cross-root rejection and argument distinction |
| fd07ae339ba46f7e9e982183c9409c56449617eb | v1.9.2: MSTest, create-from-scratch Force, strict window state, Normal default, clear read-only bit, null-safe operators, Jot startup fix, per-handle dark title |
| 068f2383c3a4b396a70fa5b3838887b3ddf90941 | #22: system-DPI icon scaling, auto-fit tabs with scaled minimum, high-DPI setting, font-size layout |
| f872b941ce789327613f99928af8de71e2beba11 | Removed hallucinated Sonar property; consult real scanner documentation and actual logs |
| eb18ec6 / 87f9281 / 148bcbc | Current CI/installer baseline; tests excluded from release artifact; installer version already 1.9.2 |

## Historical anti-patterns explicitly rejected

- DWM cloaking, delayed Show, opacity tricks to hide startup flashes: maintainer rejected the symptom-only approach. Restore Jot bounds/state in first OnHandleCreated instead of Load. Do not resurrect SetDwmCloak or its tests. Retain the independent per-handle title-bar fix.
- VB overload trap: RunCli with ByRef output/error and another ParamArray-only RunCli caused literal arguments to be captured as output parameters; rename short helper RunCliSilently. Eight historical failures were test harness mistakes, not proof of app faults. After fixing tests a real Normal-default bug was found. Keep setup assertions and fix real failures separately.
- A .lnk model freshly created with zero-valued show state launched hidden. Default to Normal. Numeric Enum.TryParse can accept invalid states/combination strings; maintain strict parser tests. Never let Force load old shortcut properties; never invert ReadOnly clearing or dereference null equality operands.
- DPI #22: fixed-size icons and fixed-width tabs are not acceptable when text/font scales. Preserve logical sizes, drop-downs populated later, AutoFit, minimum scaled dimensions, system-aware config. Do not advertise PerMonitorV2 without implementing and testing it. Issue response should thank reporter, state user-visible fix/version, avoid excessive technical detail and invite reopening if it persists; do not post without authorization.

## Current static audit candidates (not reproduced defects)

Investigate only when requested or directly relevant to the task. Re-check actual source, SDK and tests; do not claim resolved without evidence.

1. `ShortcutFileInfo.ReadIDListFromLnkBinary` checks outer bounds but copies unchecked internal ItemID data. `CloneTargetPidl` walks until zero without a known bound. A malformed item length (including 1) or missing terminator could lead to invalid memory access. Validate bounded binary fixture first, then safe native use; never run destructive malformed-pointer experiments in the normal test host.
2. `ReadLink`, `WriteLink`, `Create`, `Resolve` release multiple interface casts of the same CShellLink and generally lack comprehensive Try/Finally for exceptional paths. Investigate RCW aliasing and cleanup; avoid repeated FinalReleaseComObject on a shared RCW. `Create` restores ViewMode after WriteLink only on success; `WriteLink` restores ReadOnly only on success. A failure could leave changed flags or state. Add isolated failure-path tests and safe restoration.
3. CLI ExecuteCreate with Force deletes old file before new Create succeeds; GUI/shared Create writes a blank link first. Preserve overwrite-from-scratch but examine data-loss risk on subsequent COM/property-store failures. Require failure recovery tests and explicit overwrite scope; do not use real shortcuts.
4. `ShortcutAppIdHelper.PropVariantNative` explicit pointer-only union may be undersized on x64; check native sizeof/layout, property-store marshaling, HRESULT handling and PropVariantClear ownership. Forced GC calls are not a substitute for deterministic cleanup. This is an ABI review candidate, not an observed crash.
5. `WriteLink` rewrites logical target_/targetArguments_ into explorer/cmd launcher values in place. Repeated saves, Save As, directory vs file target attributes and cmd metacharacters deserve dedicated regressions; inspect persisted data without launching. Do not silently change documented mode semantics.
6. `LoadShortcutInHexBox` disposes old provider before new load succeeds; inspect stale provider/MemoryStream ownership on read failure and very large files. Ensure no source file lock or disposed-provider callbacks.
7. `ScaleImagesAndTabsForDpi` disposes original tab icons, and LoadFontSize creates replacement Fonts. Audit asset ownership and repeated font changes/GDI lifetime if modifying those paths; do not dispose shared resources or double-scale.

These are static observations. No current Windows build, native tests, rendering or failure reproduction was performed while authoring this skill.
