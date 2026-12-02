# Repository and engineering standards

## Verified baseline (2026-12-02)

Repository: https://github.com/ElektroStudios/Easy-Link-File-Viewer

The supplied archive's ten key source/project/document files match Git blob IDs at `master`, revision `148bcbcffa105d94cf51a161bfbd2086c3e1d120`, after CRLF-to-LF normalization. This is a historical reference, not a required checkout. Always re-check the actual local version. All three product assemblies report 1.9.2.0; the installer archive's `install_script.iss` defines 1.9.2. The solution is `Source/Easy Link File Viewer.sln` (not `.slnx`).

| Project | Format / target | Role |
|---|---|---|
| `Source/GUI/GUI.vbproj` | classic net48 WinExe | `Easy Link File Viewer.exe`, `My.MyApplication` |
| `Source/CLI/CLI.vbproj` | classic net48 Exe | `EasyLink.CLI.exe`, STA Main |
| `Source/Shared/Shared.vbproj` | classic net48 library | `Shared.dll`, Shell model and UI/interop helpers |
| `Source/Tests/Tests.vbproj` | SDK-style net48 | `EasyLink.Tests`, MSTest 4.5.2, references CLI and Shared |

All four projects use AnyCPU and Prefer32Bit=False. Keep real assembly names, empty root namespaces where configured, and InternalsVisibleTo("EasyLink.Tests") in CLI and Shared. The GUI is not a test-project reference. Do not replace MSTest with xUnit simply because another project uses it.

## Dependency baseline and migration rules

- GUI still uses `Source/GUI/packages.config` and classic HintPath references. CLI and Shared are classic projects without that package file; Tests uses PackageReference. Never assume a migration or rollback is required.
- At the baseline the GUI packages include HexBox 1.6.1, Jot 2.1.17, Newtonsoft.Json 13.0.4, PagedControl 2.2.0, TabControl 2.1.2, System.Collections.Immutable 10.0.9 and supporting BCL packages. Read the live project and packages.config before changing dependencies.
- System.Resources.Extensions is not declared in the inspected project/package files, but the current Sonar workflow passes GenerateResourceUsePreserializedResources=true. Do not invent a removal commit or copy resource settings from a different repository. Verify the actual resource generation path and package requirements before changing anything.
- Preserve existing binding redirects, .resx, manifest, resource designer metadata, ProjectReference and Compile entries. Register every new VB file in a classic project. SDK-style tests normally glob sources. When migration is requested, change only the authoritative project file and required dependent files, then validate clean restore/build; do not restore obsolete HintPaths or packages.config from a stale checkout.

## Source map

- CLI: `CommandLineAction.vb`, `CommandLineOptions.vb`, `CommandLineParser.vb`, `CommandLineProcessor.vb`, `Program.vb` under `Source/CLI/`.
- GUI: `ApplicationEvents.vb`, `JotUtil.vb`, `UI/Form1.vb`, `UI/AboutBox1.vb`, their designer/resx pairs, app.config and manifest under `Source/GUI/` (actual file is `App.config`).
- Shared: `Source/Shared/DevCase/ShortcutFileInfo.vb`, `TargetExecutionMode.vb`, `ShortcutWindowState.vb`, `ShortcutHotkeyModifier.vb`, property editors and DevCase utility classes. `DevCase/Win32/` contains ABI declarations. `AppId Support/` contains ShortcutAppIdHelper, InstalledAppInfo and the AppId editor. `DevCase/Extensions/` contains form/control/menu/property-grid helpers.
- Tests: `Source/Tests/Cli/`, `SharedLibrary/`, `Helpers/`, `TestAssemblySetup.vb`. CI: `.github/workflows/build.yml`, `appveyor.yml`; documentation: `README.md`, `Docs/CHANGELOG.md`; installer: `# Inno Setup Source-Code.zip`.

## Coding rules

- VB.NET Option Strict On, Explicit On, Infer Off; explicit types, English identifiers, messages, XML documentation and comments; preserve existing #Region structure and Microsoft XML doc style. Document added/changed members including tests and private helpers. No ornamental XML separator blocks.
- Preserve actual encoding/BOM/line endings (VB source predominantly UTF-8 BOM and CRLF in supplied working tree; do not normalize unrelated files). Preserve existing .gitattributes behavior. Avoid whole-file reformatting.
- Use fail-fast argument checks where contract requires them, meaningful exceptions and explicit string comparisons; avoid redundant guards, silent catch-and-ignore, unbounded recursion and LINQ in hot paths. Preserve existing intentional optional/null semantics. Do not change public enum values, overloads, or UI labels casually.
- net48 has no Span/Memory APIs, modern ThrowIf methods, or modern-only framework overloads. Check target APIs before using new syntax or packages. ConfigureAwait(False) in asynchronous library code when no context is required; retain STA/UI context where necessary. Never use Task.Run as a blanket COM or UI solution.
- Treat vendored DevCase as this project's implementation, not a live reference to another repository. Compare ABI and behavior before importing anything; prefer minimal fixes.
