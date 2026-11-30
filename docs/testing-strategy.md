# Testing strategy

The add-in has three distinct testing layers, each catching a different bug
class. Keeping them separate (rather than one giant test database) is
deliberate — each layer trades scope for fidelity.

| Layer | What it tests | Lives in |
|---|---|---|
| **1. VBA logic tests** | "Given inputs, does this function return the right output?" | `modTestSuite.bas` |
| **2. Object round-trip tests** | "Does this database object survive a serialize/deserialize cycle unchanged?" | `modTestRoundtrip.bas` + `Testing/Fixtures/` |
| **3. Whole-database integration** | "Does building an entire database from source produce a working database?" | `Testing/Testing.accdb.src` |

The compiled worker and ribbon library have unit suites and live-Access probes of
their own, and their suites also run inside the add-in's runner — see
[Worker and library suites, and the probes](#worker-and-library-suites-and-the-probes).

For how to *write* a test — module and class shapes, discovery rules,
`TestAssert`, tags, global hooks — see
[.cursor/rules/testing.mdc](../.cursor/rules/testing.mdc). For the runner's web
UI and its VBA-to-JavaScript bridge, see
[web-test-runner.md](web-test-runner.md). For the filter syntax used by
`VCS.RunTests`, see [AGENTS.md](../AGENTS.md).

### Which project a run executes in

A run spans two VBA projects, and almost every surprise in the harness traces back
to that split. The **installed add-in** is the driver: `clsVersionControl.ExecuteTests`
runs there, acquires the root lease, and owns the log, the console, and the results
JSON. The **tests** run in the current project, reached by `Application.Run` through
`clsTestRunner.BuildRunCmd`, because the runner scans `CurrentVBProject`.

For a user database those are obviously different projects. For this repository they
are two loaded copies of the *same* project — `Version Control.accda` open as the
current database, plus the installed copy under `%AppData%\MSAccessVCS` — both named
`MSAccessVCS`. `BuildRunCmd` qualifies by file path precisely for this case.

The consequence that costs the most time: **global state is per-copy**. A test
reading `Operation` gets the current project's singleton, which has no root and
reports `eosReady`, normal interaction, and no automation source no matter what the
driver is doing. Test code calling `MsgBox2` resolves to the current project's copy
too, so the driver's silent mode does not reach it.

### Harness invariants

Harness-driven runs (`VCS.RunTests`, the web runner bridge, `RunTestsHeadless`,
MCP `vcs_run_tests`) acquire a root lease with silent effective interaction and
`ForceUnattended` when automation cannot interact with the session. **No message
box or modal conflict dialog may appear** during these runs; errors belong in the
log, JSON results, and `loggedErrors`. Individual tests do not need hand-rolled
`eimSilent` guards for harness protection.

Because the root lease lives in the driver, it cannot carry that guarantee across
the project boundary. `clsTestRunner` therefore announces the run to the project it
is driving: `SetHostedTestRunFlag` calls `modTestAssert.SetTestRunActive`, setting a
public `TestRunActive` flag that any project can read — including user projects,
which have no operation API at all. `modUIUtil.PromptWouldDisplay` returns `False`
whenever that flag is set, gesture prompts included, and the flag is cleared in the
runner's `CleanUp` on every exit path.

---

## `modTest*` naming convention

All test-infrastructure modules use the `modTest*` family prefix. This matches
the family grouping already used in the codebase (`clsDb*` for component
classes, `clsLv*` for ListView property parsers) and gives "Test" maximum
prominence for developer and agent discoverability.

- `modTestSuite` — heterogeneous unit tests (encoding, JSON, sanitization,
  formatter, hashing, `IDbComponent` invariants).
- `modTestRoundtrip` — generalized object round-trip regression harness.
- Future siblings (e.g., `modTestPerf`, `modTestFixtures`, `modTestEncoding`)
  adopt the same prefix automatically.

New test modules go under `Version Control.accda.src/modules/Tests/`. If a module
wraps an existing concept (encoding, hashing, sanitization), prefer extracting it
from `modTestSuite` into a focused `modTest<Topic>` module rather than letting
`modTestSuite` grow indefinitely.

---

## Object round-trip harness (`modTestRoundtrip`)

The Layer 2 harness is generic over `IDbComponent`. It currently covers queries
(`Testing/Fixtures/queries/`) and local table definitions
(`Testing/Fixtures/tabledefs/`); forms, reports, modules, and table data follow
the same pattern by adding a per-type helper.

Table definition fixtures additionally assert **which import path ran**: fixtures
under `tabledefs/` must be built by `modTableDefBuilder` through DAO, while those
under `tabledefs/fallback/` must be refused by it and fall back to
`Application.ImportXML`. Expected path is decided only by that folder placement —
there is no per-fixture declaration. Put attachment, multi-value, and other
deliberately unsupported constructs under `fallback/`. One case is easy to miss: a
text or memo field whose XML carries no `AllowZeroLength` property also belongs
under `fallback/`, because `CreateField` always materializes that property and it
cannot be deleted, so the DAO build can never re-export identically. Because the DAO builder's
output only matches source under the canonical property ordering, the harness
forces `ExportFormatVersion = EFV_5_1_0` for the duration of the run and restores
it afterwards.

For each fixture under `Testing/Fixtures/`, the harness:

1. Imports the fixture into the running database under a sandboxed name
   (`vcs_test_<basename>_<hash>`).
2. Validates the emitter's `.qdef` output:
   - `import_path` — for a fixture carrying a `DesignLayout`, asserts Access
     really stored a designer grid (`MSysObjects.LvExtra` populated), so a lost
     layout fails here rather than as a later layout diff.
   - `qdef_joins` — structural check: each join row's `LeftTable`/`RightTable`
     matches its `Expression` (Design View only).
   - `qdef_vs_fixture` — drift check: compares generated `.qdef` against the
     stored `.qdef` baseline (if present).
3. Exports it twice (Pass 1 and Pass 2), into a per-run scratch folder.
4. Asserts Pass 2 == Pass 1 (idempotency, hard requirement).
5. Asserts Pass 1 == fixture (drift check, soft requirement).
6. Drops the sandboxed object and moves on.

Output goes to three coordinated channels:

- **`frmVCSMain` console** — live progress (one line per fixture), then a summary
  that echoes the log file and scratch folder paths as plain text so they can be
  copied straight into an agent session.
- **Per-session log file** — `Testing/Fixtures/logs/ObjectRoundtrip_<opId>.log`,
  with full unified diffs for any failures.
- **JSON return value** — machine-parseable summary suitable for `vcs_run_vba`
  callers and CI. Includes `logPath` and `scratchFolder`.

All external invocations go through the public API method
`VCS.RunRoundtripTests`. The implementation in `modTestRoundtrip.bas` uses
`Option Private Module` so test internals stay hidden from cross-project
`Application.Run` lookups, matching the rest of the add-in.

```vba
?VCS.RunRoundtripTests                             ' Immediate Window
?VCS.RunRoundtripTests("C:\path\to\my-fixtures\")  ' A user's own corpus
```

Via MCP (requires `McpAllowRunVBA`, same as any other agent-driven execution):

```
vcs_run_vba(<addin-path>, "MCP_TempFunction = VCS.RunRoundtripTests()")
```

Pass `True` as the second argument to rebaseline mismatched fixtures (review the
resulting git diff before committing). When working inside the add-in's own VBE —
debugging the harness itself — the in-project entry point
`?modTestRoundtrip.RunObjectRoundtripTests()` also works, since
`Option Private Module` only blocks cross-project callers.

### Bug-as-fixture: the contribution workflow

The harness supports a contribution workflow uniquely enabled by the add-in's
text-source format. When a user hits an edge case where an object fails to
round-trip:

1. They reproduce the bug in their own database.
2. They sanitize the failing object's `.sql` + `.json` pair (strip
   business-sensitive names, replace `Connect` strings with `env:` references,
   remove embedded data).
3. They drop the pair into `Testing/Fixtures/queries/regression/` (or the
   appropriate category) on a branch.
4. They optionally add a sibling `<name>.notes.md` describing the bug and linking
   to the issue.
5. They open a PR against the add-in.

The fixture becomes a permanent regression test against every future change. The
bug report and the regression test are literally the same artifact.

When adding regression fixtures from a user or production database, sanitize both
the fixture and its `.notes.md`. Do not include source database names, source
query names, table/field names, business concepts, file paths, customer names, or
server names. Use generic parser-shape language such as "production validation
exposed a cross-subtree join predicate placement bug."

See [Testing/Fixtures/README.md](../Testing/Fixtures/README.md) for the full
workflow, the `_scaffold/` convention (fixtures with shared dependencies), and a
sanitization checklist.

---

## Headless runs (CI / automation)

`VCS.RunTestsHeadless` takes the same filter arguments as `VCS.RunTests` but is
designed for unattended sessions: no forms are opened, no prompts are raised (a
missing `modTestAssert` is installed silently), the web runner is bypassed, and
JUnit XML is always exported regardless of the `ExportTestResultsJUnit` option.
Any run whose `Operation.Source` is API or MCP is forced onto this path as well,
so `vcs_run_tests` and `Application.Run` callers never open the web runner even
if they call `RunTests` or `RunFilteredTests`. The returned JSON includes
`allPassed`, `cancelled`, `junitPath`, `statePath`, `logPath`, and `resultsPath`
in the root, so a pipeline can assert the outcome without parsing per-test detail.

```powershell
# Drive from PowerShell via COM automation.
# Headless means no add-in UI, not a hidden Access window — show it so a
# dialog or a VBA break is on screen.
# Application.Run on the add-in's public API function loads the add-in library
# and routes the call to clsVersionControl (see modAPI.bas `API`); up to three
# filter arguments are supported through this route.
$addin = "$env:AppData\MSAccessVCS\Version Control.API"
$access = New-Object -ComObject Access.Application
$access.OpenCurrentDatabase("C:\path\to\Database.accdb")
$access.Visible = $true
$access.UserControl = $true   # after opening, so AutoRun still sees automation
$json = $access.Run($addin, "RunTestsHeadless", "-slow")
$access.Quit()
$result = $json | ConvertFrom-Json
if (-not $result.allPassed) { exit 1 }
```

From an MCP session, `MCP_TempFunction = VCS.RunTestsHeadless()` via
`vcs_run_vba` works the same way. The dedicated `vcs_run_tests` tool calls
`RunFilteredTests` and is forced headless by `Operation.Source`; it does not
need `RunTestsHeadless` by name.

---

## Where results and logs land

Results from any run are:

- Streamed live to the `frmVCSMain` console (color-coded: green PASS, red
  FAIL/ERROR/NOT CALLABLE, gray EMPTY, orange SKIP for a test that called
  `TestSkip` or whose result came from a build other than this checkout's) or to
  the web runner UI. A skipped test was not tested, so any SKIP makes `allPassed`
  false.
- Saved as JSON to `<export-folder>/logs/TestResults_<timestamp>.json`
  (ephemeral per-run history).
- Merged into `<export-folder>/test-results/test-state.json` (single durable
  current state; survives Access restarts, partial runs mark untouched tests
  `stale`).
- Exported as JUnit XML to `<export-folder>/test-results/test-results.xml` when
  `Options.ExportTestResultsJUnit` is enabled (default on).
- Exported as a self-contained HTML report to
  `<export-folder>/test-results/test-results.html` when
  `Options.ExportTestResultsHtml` is enabled (default on).
- Returned as a JSON string from `VCS.RunTests`, with a `"tags"` array per entry.
  Headless / API / MCP runs also include `logPath` (the `TestRun_*.log`) and
  `resultsPath` (the ephemeral `TestResults_*.json`) in the root.

`VCS.ExportTestResultsJUnit` and `VCS.ExportTestResultsHtml` regenerate those
artifacts from current state without re-running tests.

**Log files are gitignored.** All `logs/` directories and `*.log` files are
excluded by `.gitignore`, along with `test-results/`. Agent tools that respect
`.gitignore` (Glob, Grep, semantic search) will silently skip them — use shell
commands instead:

```powershell
# Find log files (run from repository root)
Get-ChildItem -Recurse -Include "*.log","*.json" | Where-Object { $_.DirectoryName -like "*logs*" }
```

Key locations:

- `Version Control.accda.src/logs/` — build, export, merge, and ephemeral test
  run logs (`TestResults_*.json`, `TestRun_*.log`).
- `Version Control.accda.src/test-results/` — durable test state, JUnit XML, and
  the HTML report.
- `Testing/Fixtures/logs/` — object round-trip logs (`ObjectRoundtrip_*.log`).

Operation logs are named for the operation type, not the entry point:
`Export_*.log` for exports, `Build_*.log` for full builds, and `Merge_*.log` for
merge builds **and single-object imports** (`LoadSelected` / `ImportObject` begin
an `eotMerge` operation, and `clsLog.LogFilePath` maps that to the `Merge`
prefix). A single-object import that appears to have produced no log has almost
certainly written a `Merge_*.log`.

---

## Live tests share one hidden Access instance

Tests named `TestLive_*`, and a few others, need a second Access: a host database to
run against, a copy of the add-in loaded as a library, the scratch companion.
Starting Access is the most expensive part of that, so a test run starts one hidden
instance and the live tests share it (`modTestLiveSession`):

- **Each test gets a new, empty database** of its own in the shared instance
  (`AcquireLiveHost`), and the add-in copy loaded there has its test seams and
  cached options and index reset first. The test builds its host in that database.
- **A session that may be damaged is not handed on.** When a test acquires or
  releases it (`ReleaseLiveHost`), the instance must be running, show no dialog,
  answer its window within a short timeout, and hold one copy of its host project.
  Otherwise it is ended and the next test gets a new one.
- **Instances are ended, not quit**, so a quit that does not return cannot hold up
  the run.
- **One instance per automation-security level.** The companion-trust tests need
  the user's trust settings (ByUI) and discard their instance after each use.
- **The run's `GlobalTestTeardown` hook** closes the instances and removes the
  run's fixtures in `scratch/live-session`; `GlobalTestSetup` ends any instance an
  aborted run left behind (their process ids are kept in a file there, and only an
  Access process is ended).

`modTestDisposableAccess` remains for a test that needs an instance entirely of its
own.

---

## Worker and library suites, and the probes

The add-in ships two compiled binaries with unit suites of their own: the worker
(`Worker/`, an executable) and the ribbon library (`Ribbon/`, an ActiveX DLL).
The code they share, including the suites that run in both, lives in `Shared/`.

### In the add-in's runner

When the current database is this repository's development copy, a test run
includes both binaries' suites after the VBA tests, and every check appears as a
test of its own, keyed `Worker_<Suite>.<Check>` or `Library_<Suite>.<Check>`:

- **The worker's suites** run as a worker job, launched hidden, exactly as the
  add-in launches the worker for real work.
- **The library's suites** run in a disposable, hidden second Access instance, so
  their window and dialog tests never meet your own session. The worker opens a
  copy of an empty host database in `scratch/` at the repository root (created on
  first use; never the temp folder, which Access does not trust) and calls the
  installed add-in's `RunLibraryTests`. The copy is deleted afterwards.
- **Results arrive one binary at a time**, so the counts jump when each finishes;
  meanwhile the web runner shows which suite is running.
- **There is no fixed timeout.** Each run writes a heartbeat beside its job's
  result. The runner waits while the worker is alive and still beating, and ends a
  run — the worker and any Access it started — only after a silence longer than
  three times that suite's last recorded duration (never less than 30 seconds;
  two minutes when there is no history). A stalled run is reported as one ERRORED
  test, `Worker_Run.RunAll` or `Library_Run.RunAll`, naming where it stopped.

Filters select them like any other test: `external` (both binaries), `worker`,
`library`, `Worker_ContractTests`, or a single key; `-external` excludes both.
Running one check from the web runner runs its whole suite, because a suite is
the smallest unit a binary can run.

**SKIPPED here means "not this checkout's build".** The binaries that run are the
INSTALLED ones. Each reports its own file path, and the runner compares that file
with this checkout's build (`Worker/Build/`, `Ribbon/Build/`). If they differ, every
result from that binary is reported SKIPPED with both paths and both hashes, and
the run is not green: those results describe some other code. Build, install,
and run again.

To check that a failure really reaches the runner, start Access with the
environment variable `MSACCESSVCS_TEST_NEGATIVE_CONTROL=1`. Each binary then
records one deliberately failing check, `NegativeControl_DeliberateFailure`, and
the run must show both as FAILED by name. The runner passes the setting on to the
hidden Access explicitly, because an Access started through COM does not inherit
its caller's environment.

### From a shell

| Command | Runs |
|---|---|
| `Worker\Build\MSAccessVCSWorker_win64.exe --test [Suite,...]` | The worker's suites; JSON on stdout, exit code 0 when all pass |
| `Ribbon\Tests\Invoke-RibbonTests.ps1` | The library's suites through late-bound COM (do not use `New-Object -ComObject`; the script explains why) |
| `Worker\Tests\Invoke-TestContractProbe.ps1` | Both binaries' result contract, including the negative control |

### The probes

Behaviour that needs a real Access session — binding to an instance, saving a VBA
project, closing a session, dismissing a dialog — cannot be unit tested, so each
has a probe script that drives the real thing. They create their own fixtures in
`scratch/` and delete them, default `-WorkerPath` to the build output beside
them, and share one exit-code convention: **0** all assertions passed, **1** an
assertion failed, **2** preconditions unmet (it did not run — for example, the
worker is missing), and **3**, where used, inconclusive (it ran, but the case it
exists for did not arise). Each script's header says exactly what it checks.

| Probe | Checks | Needs |
|---|---|---|
| `Worker\Tests\Invoke-SaveVbaProjectProbe.ps1` | A saved VBA edit survives reopening; an unsaved one does not | Access |
| `Worker\Tests\Invoke-CompileReportProbe.ps1` | A rebuild of source that does not compile reports the compiler's message, module and line, installs nothing, and leaves the build instance open | Access |
| `Worker\Tests\Invoke-SaveVbaUncProbe.ps1` | The save job finds a project opened through a mapped drive | Access; the repository on a local fixed drive (the probe maps a free letter, default `T:`, to the machine's own admin share) |
| `Worker\Tests\Invoke-UninstallProbe.ps1` | The uninstall job closes the session holding a file, then deletes it | Access |
| `Worker\Tests\Invoke-InstallDialogProbe.ps1` | The install and uninstall progress window, driven from outside: its steps, Cancel, the Restore / Keep ending (after a cancel and after a failure), closing it from the taskbar, abandoning a restore, and reopening the add-in after installing | Access, no other Access open. Installs builds of this checkout into the real install folder and leaves this checkout's build installed; uninstalls only a copy in `scratch` |
| `Worker\Tests\Invoke-BindProbe.ps1` | Binding to a named Access instance | Access |
| `Worker\Tests\Invoke-DialogProbe.ps1` | Identifying real dialogs; reading and clearing break mode | Access |
| `Worker\Tests\Invoke-RemedyProbe.ps1` | Observing a blocked session, then acting only on approval | Access |
| `Worker\Tests\Invoke-ScratchModuleProbe.ps1` | The worker finds the scratch companion's module by its file and creates nothing, a same-named copy loaded elsewhere is not mistaken for it, and the payload procedure's lines are read correctly | Access, the installed companion (the probe works on copies) |
| `Worker\Tests\Invoke-RunVbaProbe.ps1` | The worker writes and invokes a payload in the companion, bound to a host database, and reads its value, a run-time error with its line, and a payload that returned nothing | Access, the installed companion (the probe works on a copy) |
| `Worker\Tests\Invoke-DispatchCollectProbe.ps1` | A dispatched `run_vba` job driven only through the worker's command line: a value with `RunVBA`'s fields, a wedge reported while blocked and answered, a Yes/No answered with a named control, a stale fingerprint refused, a long payload reported running | Access, the add-in built from this checkout, the installed companion; `scratch` a trusted location |
| `Ribbon\Tests\Invoke-ReflectionProbe.ps1` | The library's reflection layer against live Access | Access; a fixture from `New-ReflectionFixture.ps1` |
| `Ribbon\Tests\Invoke-UnhandledProbe.ps1` | The library's exported-boundary error contract | The registered library |

---

## Fixture corpus vs. sample database

The canonical object round-trip fixture corpus is `Testing/Fixtures/`, as plain
text files. Query fixtures live under `Testing/Fixtures/queries/` as `.sql` +
`.json` pairs, with optional `.notes.md` files for regression context.

`Testing/Testing.accdb.src` is the sample/integration database used for full
build/export flows; do not look there for the primary `VCS.RunRoundtripTests`
fixture corpus. `MSysQueriesExamples` and `db-analysis-tools` are useful sources
or validation projects for query shapes, but they are not the add-in's canonical
regression fixture store.
