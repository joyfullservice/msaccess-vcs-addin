# Architecture reference

How the MSAccess VCS Add-in is put together: what lives where, the interfaces
that hold it together, and the conventions every module follows. Read this when
orienting in the codebase, adding a component type, or trying to find the class
responsible for a given object type.

For the day-to-day workflow and the invariants that matter on every change, see
[AGENTS.md](../AGENTS.md).

---

## Repository structure

| Folder | Purpose |
|--------|---------|
| `Version Control.accda.src/` | **Core add-in source code** — exported VBA modules, classes, forms, and queries |
| `Ribbon/` | **COM add-in for ribbon UI** — twinBASIC project providing 64-bit ribbon toolbar support, plus the in-process helpers the add-in calls (VBA reflection, the dialog observer that watches a compile check) and its probes (`Tests/`) |
| `Worker/` | **Background worker** — twinBASIC program for the jobs the add-in cannot run in its own process; see [Background worker](#background-worker-clsworker). Probes in `Tests/` |
| `Shared/` | **Shared twinBASIC package** — job contract, helpers and test suites used by both `Ribbon/` and `Worker/` |
| `Companion/` | **Scratch companion** — `MSAccessVCSScratch.accda`, the library `RunVBA` runs agents' code in, and its source; see [mcp-runvba.md](mcp-runvba.md) |
| `Hook/` | **Export-on-save hook DLLs** — external library for automatic export when saving objects |
| `TestRunner/` | **Web test runner HTML** — packaging assets embedded at build (e.g. `runner.html`); not part of the Access export tree |
| `Testing/` | **Test database and fixtures** — sample database (`Testing.accdb.src`) plus the round-trip fixture corpus (`Fixtures/`) |
| `Translation/` | **Localization files** — `.pot` and `.po` files for UI translation support |
| `Wiki/` | **Documentation** — Markdown files synced to the GitHub Wiki |
| `docs/` | **Contributor reference** — architecture, conventions and topic guides such as this one |
| `tools/` | **Developer tools** — standalone probes and scripts (e.g. the DPI layout probe) |
| `Template/` | **Database template** — binary template used when creating new databases |
| `img/` | **README images** — screenshots and demos for documentation |

---

## Component diagram

```
┌────────────────────────────────────────────────────────────────────┐
│                        Microsoft Access                            │
├────────────────────────────────────────────────────────────────────┤
│  ┌─────────────────────┐    ┌──────────────────────────────────┐   │
│  │  COM Ribbon Add-in  │───▶│  Version Control.accda (Add-in)  │   │
│  │  (twinBASIC DLLs)   │◀───│  ┌────────────────────────────┐  │   │
│  │  - MSAccessVCSLib   │    │  │ clsVersionControl (API)    │  │   │
│  │  - reflection,      │    │  │ modImportExport (Core)     │  │   │
│  │    dialog observer  │    │  │ IDbComponent (Interface)   │  │   │
│  └─────────────────────┘    │  │ clsDb* (Component Classes) │  │   │
│                             │  │ clsOptions, clsVCSIndex    │  │   │
│  ┌─────────────────────┐    │  │ clsWorker (jobs)           │  │   │
│  │  Hook DLLs          │    │  └────────────────────────────┘  │   │
│  │  - Export on Save   │───▶│                                  │   │
│  └─────────────────────┘    └──────────────────────────────────┘   │
│                                 │ binds per RunVBA call            │
│                                 ▼                                  │
│                    ┌──────────────────────────────────┐            │
│                    │  MSAccessVCSScratch.accda        │            │
│                    │  (scratch companion library)     │            │
│                    └──────────────────────────────────┘            │
└────────────────────────────────────────────────────────────────────┘
          ▲  job request / result files          │
          │                                      ▼
┌──────────────────────────┐        ┌────────────────────────┐
│  Background worker       │        │   Source Files (.src)  │
│  MSAccessVCSWorker_*.exe │        │   - forms/*.form,*.cls │
│  (separate process)      │        │   - modules/*.bas,*.cls│
└──────────────────────────┘        │   - queries/*.sql,*.json│
                                    │   - vcs-options.json   │
                                    │   - vcs-index.idx      │
                                    └────────────────────────┘
```

## Key architectural patterns

1. **Interface-based component system.** All database object types implement
   `IDbComponent`, providing a consistent API for export, import, merge, and
   metadata operations.
2. **Singleton pattern for global state.** Key objects (`Options`, `VCSIndex`,
   `Log`, `Perf`, `Operation`) are accessed via `modObjects` module-level
   functions.
3. **Two types of build.** Full builds create a new database from source; merge
   builds update existing databases with changed files only.
4. **Index-based change detection.** `vcs-index.idx` (binary format) tracks file
   hashes and timestamps to detect changes and enable "fast save" exports.

---

## Public API (`clsVersionControl`)

The primary entry point for external automation. Exposed via the `VCS` object in
`modAPI`.

```vba
' Key public methods:
VCS.Export [folder]     ' Export all source (fast save), or a full export to another folder
VCS.FullExport [folder] ' Export all source (full)
VCS.ExportVBA [folder]  ' Export VBA components only
VCS.ExportByType types  ' Export one or more categories (category-scoped sync)
VCS.Build strFolder     ' Full build from source
VCS.RebuildAddIn [folder] ' Rebuild and install this add-in from source
VCS.MergeBuild          ' Merge changes into existing database
VCS.ImportByType types  ' Import one or more categories (category-scoped sync)
VCS.Options             ' Access project options
```

### Category-scoped sync (`ExportByType` / `ImportByType`)

A middle tier between the single-object API (`ExportObject` / `ImportObject`)
and full Export/Build:

| Tier | Entry point | Scope | Deletions | Backup | Conflicts |
|---|---|---|---|---|---|
| Surgical | `ExportObject` / `ImportObject` | one named object | no | no | mode-driven |
| **Category sync** | **`ExportByType` / `ImportByType`** | **whole category(ies)** | **yes, within category** | **no** | **mode-driven** |
| Comprehensive | `Export` / `Build` / `MergeBuild` | entire project | yes | yes (merge) | mode-driven |

```vba
' varTypes accepts a single type or Array of types (enum or string alias):
?VCS.ExportByType("menus")                        ' Changed command bars only
?VCS.ExportByType("menus", True)                  ' All command bars (full re-export)
?VCS.ExportByType(Array(edbCommandBar, edbQuery)) ' Multiple categories
?VCS.ImportByType("command_bars")                 ' Merge changed command bars from source
?VCS.ImportByType("menus", True)                  ' Merge all command bars from source
```

Accepted aliases include `menu`/`menus` and `command_bar`/`command_bars`
(on-disk folder is `menus/`). Duplicate types in an array are collapsed. Types
not supported in the current database format (for example `connection` on an ADP
project) are rejected before the operation starts.

**Import restrictions.** `ImportByType` rejects categories whose merge path is
unsupported, including `table_data` and ADP schema objects. Use `Build` /
`MergeBuild` for those. Table data *is* merged by a normal merge build —
reconciled row by row against the primary key, gated on
`Options.MergeTableData` (see `Wiki/Merge-Build.md` and the 2026-07-28
DECISIONS.md entry). It is only category-scoped sync that rejects it, because
scoped sync takes no database backup.

**Export restrictions.** When global export options have changed (export format
version, Access version), run a normal full `Export` or `FullExport` to migrate
the project before relying on fast category export. Category-scoped export
updates index metadata only for the categories processed; it does not update the
project-wide full-export timestamp or untouched option hashes.

These methods treat each named category **as a whole**: they reconcile deletions
within the category (export removes orphaned source files; import removes
orphaned DB objects). Conflicts are auto-resolved under MCP/API and prompted
interactively. No database backup is taken. Open UI objects of targeted
categories are closed before export/import (save behavior follows interaction
mode); module code is flushed via VBA project save rather than closing module
windows.

Cross-project access uses
`Application.Run(Environ$("AppData") & "\MSAccessVCS\Version Control.API", "ExportByType", "menus")`
— pass one type per call when using `Application.Run` (VBA arrays do not marshal
reliably across projects). Qualify the call with the **full path** to the add-in,
which also loads it on demand. The bare file name (`"Version Control.API"`) does
not resolve, because `Application.Run` matches on the VBA project name rather
than the file name; `"MSAccessVCS.API"` does work, but only once the add-in is
already loaded.

---

## Component interface (`IDbComponent`)

Every exportable object type implements this interface:

| Method/Property | Purpose |
|-----------------|---------|
| `Export()` | Export object to source file(s) |
| `Import(strFile)` | Import object from source file |
| `Merge(strFile)` | Update or replace existing object |
| `GetAllFromDB()` | Return dictionary of all objects of this type |
| `IsModified()` | Check if object changed since last export |
| `SourceFile` | Path to primary source file |
| `BaseFolder` | Export folder for this component type |
| `Category` | Display name (e.g., "Forms", "Queries") |
| `ComponentType` | Enum value from `eDatabaseComponentType` |

### Optional batch import (`IDbBatchImport`)

Component classes that can defer metadata and index work during a full build also
implement `IDbBatchImport`. `ImportFast(strFile)` creates the object and records a
successful import; `FinalizeImports()` refreshes the relevant DAO `Documents`
collection once, then applies metadata and updates the index for every recorded
file. `modBuild` discovers this capability with `TypeOf` and uses it only for full
builds. Ordinary `IDbComponent.Import` and `Merge` remain immediate so
single-object and merge/export flows see a fully finalized object before returning.

### Component classes (`clsDb*`)

Each database object type has a dedicated class implementing `IDbComponent`.
The authoritative list is the contents of
`Version Control.accda.src/modules/Database/` plus the registrations in
`GetContainers()` in `modVCSUtility`; representative members include `clsDbForm`,
`clsDbReport`, `clsDbQuery`, `clsDbModule`, `clsDbTableDef`, `clsDbTableData`,
`clsDbTableDataMacro`, `clsDbRelation`, `clsDbProperty`, `clsDbVbeReference`,
`clsDbTheme`, `clsDbSharedImage`, and `clsDbCommandBar`.

### Core modules

| Module | Purpose |
|--------|---------|
| `modImportExport` | Main export/import/build logic |
| `modObjects` | Global singleton accessors (`Options`, `Log`, `VCSIndex`, etc.) |
| `modConstants` | Shared constants and enums |
| `modDatabase` | Database utility functions |
| `modFileAccess` | File I/O operations |
| `modEncoding` | UTF-8/BOM encoding handling |
| `modErrorHandling` | Error trapping and logging |
| `modLoadFromText` | Access `LoadFromText`/`SaveAsText` wrappers |
| `modHash` | Hashing functions for change detection |

---

## Key enums (`modConstants`)

### `eDatabaseComponentType`

Defines all exportable object types. Maps to Access object types where
applicable:

```vba
edbForm = acForm          ' Forms
edbModule = acModule      ' VBA modules
edbQuery = acQuery        ' Queries
edbReport = acReport      ' Reports
edbTableDef = acTable     ' Table definitions
edbTableData              ' Table data (custom)
edbVbeReference           ' VBA references (custom)
' ... etc.
```

### `eErrorLevel`

```vba
eelNoError   ' No error
eelWarning   ' Logged to file
eelError     ' Displayed and logged
eelCritical  ' Cancels current operation
```

### `eOperationType`

```vba
eotExport = 1  ' Exporting source files
eotBuild = 2   ' Full build from source
eotMerge = 3   ' Merge build
eotTestRun = 4 ' VCS.RunTests / clsTestRunner suite
eotOther = 9   ' Other / catch-all operations
```

---

## Modifying the query parser

The query parser (`clsQueryComposer.cls` + `clsDbQuery.cls`) carries hard-won
decisions in places that are not always obvious from a casual read. Export writes
a query's `.sql` in three stages with separate jobs: the builder
(`clsQueryComposer.ReconstructSQL`) keeps Access's structure, `clsSqlCanonicalizer`
removes only redundant WHERE/HAVING parentheses, and `clsSqlFormatter` changes only
whitespace. Keep a change in the stage that owns it; see "Export stages" in
access-query-storage.md. Before modifying any of these classes, read these in order:

- **[access-query-storage.md](access-query-storage.md)** — how Access stores
  queries, what shapes our parser handles (with the canonical fixture for each),
  known gaps where behaviour is unverified, and findings unique to our pipeline
  (`Application.LoadFromText` / `Application.SaveAsText` asymmetries).
- **[DECISIONS.md](../DECISIONS.md)** — search for entries mentioning
  `clsQueryComposer` or `clsDbQuery` (e.g. `rg "clsQueryComposer" DECISIONS.md -A 30`).
  Captures the rationale and rejected alternatives behind each choice.
- **`Testing/Fixtures/queries/regression/*.notes.md`** — each one pins a specific
  SQL shape and explains what would re-break if a careful decision were reverted.
- **Procedure-header comments** on the functions you're modifying —
  `RequiresDesignView`, `IsDesignerCompatible`, `HasTopLevelBoolean`,
  `ParseJoinExpression`, `SafeBreak`, and `EmitDbMemoSql` carry constraints in
  their headers that the body alone does not convey.

Do not look in `Testing.accdb.src` for query regression fixtures; the round-trip
corpus is `Testing/Fixtures/queries/`. When you discover a new invariant or edge
case worth preserving, follow the four-layer documentation pattern at
[Testing/Fixtures/README.md](../Testing/Fixtures/README.md).

---

## Header and option conventions

| Element | Convention | Example |
| --- | --- | --- |
| Modules, classes, interfaces, forms | `mod` / `cls` / `I` / `frm` | `modImportExport`, `clsDbForm`, `IDbComponent`, `frmVCSMain` |
| Test modules and classes | `modTest` / `clsTest` | `modTestRoundtrip` |
| Private module vars; UDT instance | `m_`; `this` | `m_Items`; `Private this As udtThis` |
| Constants; enums | `UPPER_CASE` or `PascalCase`; `e` | `CHUNK_SIZE`; `eErrorLevel` |
| Boolean / String / numeric params | `bln` / `str` / `lng` / `int` | `blnModifiedOnly`, `strFile` |
| Dictionary / Collection / class object | `d` / `col` / `c` | `dFiles`, `colCategories`, `cDbObject` |

Every module and class opens with a header block:

```vba
'---------------------------------------------------------------------------------------
' Module    : ModuleName
' Author    : Author Name
' Date      : MM/DD/YYYY
' Purpose   : Brief description of the module's purpose
'---------------------------------------------------------------------------------------
Option Compare Database  ' Use database collation for string comparison
Option Explicit          ' Require variable declaration
Option Private Module    ' For internal modules (not exposed via add-in API)
```

Public procedures and significant private procedures carry the same treatment:

```vba
'---------------------------------------------------------------------------------------
' Procedure : ProcedureName
' Author    : Author Name
' Date      : MM/DD/YYYY
' Purpose   : What this procedure does
'---------------------------------------------------------------------------------------
'
Public Sub ProcedureName()
```

---

## COM ribbon add-in (`Ribbon/`)

The ribbon toolbar is implemented as a COM add-in using **twinBASIC**, enabling
64-bit compatibility.

| File | Purpose |
|------|---------|
| `MSAccessVCS_Ribbon.twinproj` | twinBASIC project file |
| `AddInRibbon.twin` | Main class implementing `IDTExtensibility2` and `IRibbonExtensibility` |
| `Ribbon.xml` | Ribbon UI definition |
| `Build/*.dll` | Compiled 32-bit and 64-bit DLLs |

The ribbon add-in is a thin wrapper: it loads the UI from `Ribbon.xml`, relays
button clicks to `Version Control.accda` via `Application.Run`, and loads
localized strings from `Ribbon.json`.

## Background worker (`clsWorker`)

A handful of jobs cannot run in the process that is running the add-in. For
those, `clsWorker` launches the background worker, a compiled program
(`MSAccessVCSWorker_win32.exe` / `MSAccessVCSWorker_win64.exe`, matching Office)
that the installer places in the install folder. It replaced the VBScript helper
(`Worker.vbs`) the add-in used to write and run; `clsWorker` still deletes a
leftover copy of that script from an older installation.

Each job is a request file: `CallWorker` reserves a result path in the
`WorkerJobs` folder beside the add-in, writes `<job>.request.json` naming the job
type and its parameters, and launches `"<worker>" --job "<request file>"` hidden,
without waiting. The worker writes `<job>.result.started` (its process id) before
it runs and publishes its answer to `<job>.result.done`. `WaitForQueue` polls for
that file and hands the result to `ReturnWorker`, so every job reports through one
channel. `Worker.IsDatabaseAccessible` preserves `Empty` for unknown;
`modBuild.DatabaseAccessibleToOtherClients` is the policy boundary that collapses
unknown to `False`.

The worker launched is the one embedded in the add-in: the installed copy when it
is the same build, otherwise a copy staged for that launch, so a job always
matches the code that requested it. `DispatchVba` / `CollectVba` use the same
files for jobs a caller collects later, including `run_vba`; see
[mcp-runvba.md](mcp-runvba.md).

| Consumer | Why out of process |
|---|---|
| `Run_SaveVbaProject` (via `modVbeUtility.SaveCurrentVBProject`) | The VBE Save command saves nothing while the caller's own VBA is on the stack. No in-process substitute works — that procedure's header lists four that were tried. |
| `IsDatabaseAccessible` | The engine does not report its lock state to same-process callers. Result is file-delivered; see above. |
| `Run_UninstallAddin` | Deletes the add-in file, which Access holds open until it exits. |
| `Run_BuildAndInstall` (`VCS.RebuildAddIn`) | The add-in cannot rebuild and reinstall itself while loaded. `vcs_rebuild_addin` carries its HTTP callback identity through the worker's request file, so the builder uses the normal `APIAsync` log/progress stream; `logs/rebuild-status.json` covers compile/install and recovery after Access exits. Refuses when another `MSACCESS.EXE` in the session has one of the files it replaces loaded as a VBA project, and never closes another process. See [agentic-rebuild.md](agentic-rebuild.md). |

Endpoint protection in some managed environments blocks Access from launching a
helper program, so `modInstall.UseWorker` (per-user, default on, the installer's
**Use background worker**) turns the whole mechanism off. `CallWorker` checks it
and no-ops, which makes a call site that forgets to branch degrade rather than
launch anything. Each consumer has a script-free fallback;
the one with correctness stakes is the VBA project save, which warns the user to
save in the VBE rather than letting an export silently omit unsaved class-module
edits. See the 2026-08-07 `DECISIONS.md` entry.

## Export-on-save hook (`Hook/`)

Optional DLLs that hook into Access to automatically export objects when saved.
Source: https://github.com/bclothier/AccessAppHook, licensed under LGPL-2.1.
