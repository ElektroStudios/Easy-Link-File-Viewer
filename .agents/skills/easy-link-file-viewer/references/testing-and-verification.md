# Testing and verification

## Existing test infrastructure

- `Source/Tests/Tests.vbproj` is SDK-style MSTest 4.5.2 net48 AnyCPU Prefer32Bit=False. References CLI and Shared only. `TestAssemblySetup.vb` sets assembly-level DoNotParallelize because console redirection and Shell COM are process-wide/shared. Preserve that isolation; use STATestClass for COM and WinForms classes as existing. Do not add a competing test framework.
- `Cli/CommandLineParserTests.vb`, `Cli/CommandLineProcessorTests.vb`; `SharedLibrary/ShortcutFileInfoTests.vb`, `ShortcutAppIdHelperTests.vb`, `FormExtensionsTests.vb`, `RegistryUtilTests.vb`, `ExtensionsTests.vb`, `EnumValuesTests.vb`, `EnumDescriptionConverterTests.vb`, `FileSizeConverterTests.vb`. `Helpers/ConsoleCapture.vb`, `TempDirectory.vb`, `NativeMethods.vb`, `TextAssert.vb`. Reuse these fixtures; no real user shortcuts, registry entries, installed app data, network paths or desktop pins.
- Use descriptive Method_Scenario_Expected tests, XML docs, explicit types, DataRow where meaningful and existing TestCategory("Integration") for actual Shell round-trips. Assert exact values and preconditions; avoid fixed sleeps and localized system output assumptions. Use temporary .lnk and harmless target files, clean up even on failure; never execute target payloads. Validate byte preservation on rejected operations and that file handles are released.
- ConsoleCapture must restore original streams in Dispose. Use `RunCliSilently` and distinct ByRef helper; verify setup exit code before assertions. Do not call UI modal commands or rely on interactive keystrokes in automated tests. GUI project is currently not referenced; add testable isolated logic or a separate UI harness only when justified, not fake Form1 coverage.

## Regression matrix

| Area | Required relevant coverage |
|---|---|
| CLI | All actions/switches, aliases, first-colon split, quoted values, empty vs absent, invalid states/flags, exit codes, stdout/stderr, Force refusal/overwrite, Modify preservation, normal default |
| Model | All supported properties, empty link, hotkey, length boundaries, target folders/missing paths, read-only flags, ViewMode, file operations, null equality, existing unusual show states |
| PIDL | Header size/flag/length, malformed bounded item sizes/terminators, clone independence, real valid shell PIDLs, no invalid native pointers in runner |
| Relative paths | Explorer/cmd encodings, target args, destination-based paths, same/different drive, repeated Save and Save As, quoting, target type; inspect without execution |
| AppId | Create/set/get/clear, modify unrelated fields, save with Raw tab, read-only link, exceptions and COM ownership |
| Theme/GUI | No forced handle creation, handle recreation, no resize while hidden, first-show Jot order, default/light/dark, repeated About, high DPI and font, MRU/Raw visibility |
| Interop | Native constants, sizes/offsets x86/x64, HRESULT, Unicode and native buffer boundaries, cleanup on failures |

Historical test count (~280) is not an execution result. FormExtensionsTests cover no handle creation, default colors, handle recreation and no hidden resize; they do not prove Jot startup or the full GUI. Add regressions before changing vulnerable paths; do not replace native COM by mocks and claim equivalence.

## Windows verification (from repository root)

Detect Visual Studio MSBuild (Developer PowerShell or PATH; otherwise use vswhere if available), NuGet, dotnet SDK and net48 targeting pack. Respect explicit static-only requests. Commands reflect the baseline mixed project styles and AppVeyor, but check actual files first. Avoid global NuGet cache clearing by default. If restoring requires network permission, report the blocker.

```powershell
$solution = 'Source\Easy Link File Viewer.sln'
$tests = 'Source\Tests\Tests.vbproj'
& nuget restore $solution
if ($LASTEXITCODE -ne 0) { throw 'NuGet restore failed.' }
& msbuild $solution /p:Configuration=Release /maxcpucount
if ($LASTEXITCODE -ne 0) { throw 'Release build failed.' }
& dotnet test $tests -c Release --no-build --logger 'trx;LogFileName=easy-link.trx' --results-directory $resultsDir
if ($LASTEXITCODE -ne 0) { throw 'Test runner failed; inspect TRX.' }
```

Before running, create a unique empty `$resultsDir` in a temporary directory (e.g. `[IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString('N')))).FullName`) and retain its path. Read fresh TRX XML counters/results; assert file exists, total and executed >0, all required tests executed, failed/errors/timeouts/aborted/inconclusive/notExecuted zero, passed equals expected total. Report counts and runner exit code independently, including skips and their justification. If the runner uses a different report format, obtain equivalent fresh proof; never accept no tests discovered. `--no-build` only after a successful matching configuration build. Check Debug as needed and x86/x64 interop where available. Do not modify repository or CI to paper over build failures.

## Platform limitations and manual verification

- On Linux, reference assemblies and an available SDK can support a limited static cross-build in a disposable copy. Classic projects, packages.config, resources and WinForms may block it. No hardcoded SDK path, unauthorized installs or invented tools. Any temporary build targets/reference overrides stay outside delivered files. Do not add System.Resources.Extensions or change package format merely to satisfy the sandbox.
- A successful reference-assembly compilation does not execute net48. No genuine Shell COM, DWM, Win32 registry, MSI, Windows path behavior or rendered WinForms proof without Windows. A ported harness or mock run must be labeled separately with actual changes and excluded tests. Never call skipped/inconclusive tests passed.
- Manual GUI: restart with remember+dark enabled/disabled, restored/maximized windows, repeated About opens, change theme/font, 100/150/250% DPI, actual secondary monitor, Raw tab open/closed, Save/Save As and AppId; verify drag/drop, MRU missing files, read-only shortcut, context menu enabled states. No automatic registration, target launch or real user settings mutation during tests. Record exact OS/DPI and actual observations, or mark unverified.
