# Running VBA over MCP

Caller-supplied VBA runs in a small **scratch companion** library that the add-in
installs beside itself, bound to your database for the length of one call. Your
database is not modified to run it. There is one contract for writing the code
and two ways to run it:

| | `RunVBA` | `DispatchVba` / `CollectVba` |
|---|---|---|
| Shape | One call, blocks until done | Hand over a job, get its id, collect later |
| Where the code runs | The scratch companion (your database's temporary module only as a fallback) | The same: the job runs `RunVBA` |
| While a dialog blocks it | Nothing until the call returns | Reported while it is blocked, and answerable |
| Result | `RunVBA`'s fields | The same fields, plus `job_id` and `job_type` |

Read this before using either to inspect a database, and when an agent-authored
snippet fails and you need to know what the returned JSON is telling you.

For the general `DebugMode` / `CatchAny` / `LogUnhandledErrors` system used
throughout the add-in, see [error-handling.md](error-handling.md).

---

## Write it as if it were a separate module in your database

Write the payload as the body of a function in **a separate standard module of
your database**, and assign the result to `MCP_TempFunction`:

```vba
Dim dbs As DAO.Database
Set dbs = CurrentDb
MCP_TempFunction = dbs.TableDefs.Count & " tables, canary " & GetCanary()
```

Everything a separate module could use works, against the live database:
`Public` procedures and variables of your modules (`GetCanary()` or
`modHost.GetCanary()`), `Const`, `Enum` and `Type` declarations, `DoCmd`,
`CurrentDb`, `Forms!`, and the references your project has. `CodeProject` and
`CodeDb` mean your database, as they would in your own module, and so does
`SysCmd(acSysCmdGetObjectState, acModule, ...)`.

Two things a separate module cannot do, and neither can the payload:

- **Reach another module's `Private` procedures by name.** Call them through
  [`VbaReflection`](#calling-a-procedure-that-already-exists-in-the-database)
  instead.
- **Use your class, form or report modules by type name, or create them with
  `New`.** Get the instance from a procedure of your database that returns it
  `As Object`, and use it late-bound — or give the class `Instancing =
  PublicNotCreatable`, which makes its type visible outside your project. A payload
  that tries returns `compile_error`, and its result carries `guidance` naming the
  alternative.

The payload compiles in the companion's own module, whose public names are found
before yours: `MCP_TempFunction`, `VcsScratchError` and `VcsScratchPing`. Do not
name a procedure of your own after one of them and expect the payload to reach it.

## Where it runs

`RunVBA` decides; the caller does not choose. Every result says what happened:

| Field | |
|---|---|
| `executedIn` | `companion`, `host` (your database's temporary module) or `none` (refused before anything ran) |
| `routingReason` | `companion` on the default route; otherwise the reason the companion could not be used |
| `hostStateReset` | `true` only when it ran in your database's temporary module, which resets your project's module state and leaves it uncompiled |
| `returnedNothing` | `true` when the payload assigned nothing to `MCP_TempFunction`. An empty string is a value: `false` |

**The companion, by default.** It is `MSAccessVCSScratch.accda`, installed in the
add-in's install folder. For each call the add-in loads it, mirrors your project's
references into it, adds a reference to your database, writes the payload, checks
that it compiles, runs it, then blanks the payload and removes the reference to
your database — on every path out. Nothing is left in either project between
calls.

**Your database's temporary module, only as a fallback.** When the companion
cannot be used — `companion_missing`, `companion_untrusted`, `companion_not_empty`,
`companion_name_conflict`, `companion_compiled`, `companion_load_failed`, `companion_reference_failed`,
`companion_gate_unavailable` (the ribbon library that watches its compile check is
not available), or `companion_host_is_addin` (the add-in itself is the current
database) — the call runs in a temporary module of your database instead,
**provided your database is not compiled**. `routingReason` carries the
pattern, `hostStateReset` is `true`, and the [reset and temporary-module
recovery](#reset-and-temporary-module-recovery) below applies.

**A compiled database (`.accde`) runs in the companion like any other.** The
companion is never compiled into your database, so compiling yours does not
affect it. What a compiled database cannot do is take the fallback: no module
can be added to an `.accde`. So when the companion is unusable *and* your
database is compiled, there is nowhere left to run the code, and the call is
refused: `executedIn` is `none` and `routingReason` carries the companion's
pattern, which says what to fix (for example, install or trust the companion).

**One call at a time.** A call arriving while another is using the companion is
refused with `companion_busy`.

**The companion must be in a trusted location.** The add-in's install folder is
one when **Trust Add-In Folder** is set at installation. Anywhere else the
companion loads but cannot run, and fails with error 40351 with no prompt — which
is why `RunVBA` checks the companion's location before it uses it and reports
`companion_untrusted` rather than trying.

## Compile errors are caught before anything runs

The payload is compiled before it is called. A payload that does not compile is
never invoked; the call returns at once:

```json
{
  "success": false,
  "error_pattern": "compile_error",
  "compileError": "User-defined type not defined",
  "compileErrorLocation": { "project": "MSAccessVCSScratch", "module": "modVcsScratch",
                            "line": 7, "text": "Dim c As clsHostClass", "inHost": false, "agentLine": 2 },
  "generatedSource": "Option Compare Database\r\nOption Explicit\r\n...",
  "executedIn": "companion",
  "routingReason": "companion",
  "hostStateReset": false
}
```

`agentLine` is the line of **your** code, counted the same way as `errorLine`
below. `inHost` is `true` when the error is in your database's own modules rather
than in the payload — your database does not compile, and the payload is not the
cause. The compile-error dialog this raises in Access is dismissed by the add-in;
nothing is left for a human to clear.

## Dispatch and collect: a wedge you can see and answer

A synchronous call cannot report its own wedge: the component that would report it
is the one that is blocked. `DispatchVba` hands the code to the add-in's background
worker and returns at once; the worker runs it through `RunVBA` and watches Access
from outside while it runs.

```vba
strJson = VCS.DispatchVba("run_vba", "MCP_TempFunction = MsgBox(""Proceed?"", vbYesNo)")
```

```json
{
  "success": true,
  "job_id": "run_vba-21040-cb6d5ea",
  "worker_path": "...\\MSAccessVCSWorker_win64.exe",
  "job_file": "...\\WorkerJobs\\run_vba-21040-cb6d5ea.result",
  "result_path": "...\\WorkerJobs\\run_vba-21040-cb6d5ea.result.done",
  "request_path": "...\\WorkerJobs\\run_vba-21040-cb6d5ea.request.json",
  "status_path": "...\\WorkerJobs\\run_vba-21040-cb6d5ea.result.status"
}
```

A database must be open, and an empty payload is refused without dispatching. The
job runs against the Access instance and the database that dispatched it; if that
instance has since closed or switched databases, the job refuses with
`host_changed` and runs nothing.

### Collecting from inside Access

`VCS.CollectVba(job_id)` returns `ready: false` until the job finishes, then
`ready: true` and the `result` — `RunVBA`'s JSON plus `job_id` and `job_type`. While
the payload is blocked on a dialog it also says so:

```json
{ "success": true, "ready": false, "wedged": true,
  "dialog": { "kind": "unrecognised", "message": "Proceed?",
              "fingerprint": "unrecognised|1180234|6,7,65535",
              "control_ids": [6, 7, 65535] } }
```

`CollectVba` is a call into Access. While the payload is executing with no dialog,
Access cannot answer any call — `CollectVba` included — until the VBA finishes. A
caller in another process that must not wait uses the worker's command line
instead.

### Collecting and answering from outside Access

The worker that ran the job reads its state from the job's files, without Access:

```
"<worker_path>" --collect "<job_file>"
```

prints `state` — `done` (with `result`), `running`, `wedged` (with `dialog`),
`died`, `never_launched` or `unknown` — and answers while Access is busy or blocked,
which is exactly when it is needed. The same report is in the file at
`status_path`, rewritten whenever what the worker sees changes.

A wedge is left for the caller to decide; nothing is pressed on its behalf. To
answer it:

```
"<worker_path>" --answer "<job_file>" --fingerprint "<fingerprint>" [--control <id>]
```

- The **fingerprint** must be the one the report gave. If the dialog on screen is
  no longer that one — a person cleared it, another took its place — nothing is
  pressed and the outcome is `refused`, with the live fingerprint. With no dialog
  left the outcome is `not_needed`.
- **`--control`** names the button, by one of the dialog's own `control_ids`: `7`
  answers the Yes/No above with No. Without it, the catalogued default for the
  dialog's kind is pressed (OK on a message box, Cancel on the VBE's reset prompt),
  and an unrecognised dialog is refused rather than guessed at. Control `4801`
  (Debug) is never pressed: it would leave VBA suspended.
- On `acted`, the blocked call continues; the job then finishes with the payload's
  value, as any other.

The job's own refusals use `RunVBA`'s result shape with `executedIn` `none`:
`invalid_request`, `bind_failed`, `host_changed`, `api_refused` (another add-in API
call was in progress) and `invoke_failed`.

### Why the add-in returns before the code runs

Editing a `CodeModule` while VBA is executing causes Access to defer a reset of
that project's state — measured five times out of five — and the failure does not
look like a reset: it surfaced as error 2517, "cannot find the procedure
`MCP_TempFunction`", for a wrapper that had just been written. `DispatchVba`
returns instead of waiting, so no frame of the add-in is on the stack when the
companion's module is edited, and the result is a file named by the job id: a
caller holding an id needs no lookup table, and there is no in-memory map for a
state reset to take with it.

## Error numbers worth knowing

| | |
|---|---|
| 2517 | "Cannot find the procedure". `Application.Run` cannot see `Private` procedures or class methods — use `VbaReflection`. It also appears when a module was edited while VBA was running, above |
| 40040 | Arrives from `Application.Run` for several different causes — the called VBA stack torn down mid-call, a modal dialog, a project that does not compile — with no line. The number alone cannot tell them apart; `RunVBA` reports the cause it can identify (`compile_error`, the observer's dialog) instead |
| 40351 | The companion (or any library) was loaded from a location Access does not trust: it loads, but its code cannot run, and no prompt is shown |

---

## Reading schema facts you cannot query

`vcs_execute_sql` reaches data, not schema metadata. Index membership,
uniqueness, primary keys, AutoNumber attributes, and field properties are not
exposed to SQL in ACE: `MSysIndexes` was a Jet-era table and does not exist in an
`.accdb`, so querying it fails with error 3078. DAO through `vcs_run_vba` is the
only way to read them.

**Read these facts rather than deducing them.** A DAO error number tells you that
a constraint was violated, not which one. And row order is not evidence of an
index at all: without an explicit `ORDER BY` the order is undefined, and in
practice ACE commonly returns physical insertion order, so a result that comes
back looking sorted may reflect nothing but the sequence the rows were written
in. Both invite a confident wrong answer, and one call settles it:

```vba
Dim dbs As DAO.Database
Dim tdf As DAO.TableDef
Dim idx As DAO.Index
Dim strOut As String
Dim i As Long, j As Long
Set dbs = CurrentDb
Set tdf = dbs.TableDefs("MSysIMEXSpecs")
For i = 0 To tdf.Fields.Count - 1
    strOut = strOut & "F " & tdf.Fields(i).Name & " auto=" & _
        CBool((tdf.Fields(i).Attributes And dbAutoIncrField) <> 0) & vbCrLf
Next i
For i = 0 To tdf.Indexes.Count - 1
    Set idx = tdf.Indexes(i)
    strOut = strOut & "I " & idx.Name & " unique=" & idx.Unique & _
        " primary=" & idx.Primary & " flds="
    For j = 0 To idx.Fields.Count - 1
        strOut = strOut & idx.Fields(j).Name & ","
    Next j
    strOut = strOut & vbCrLf
Next i
MCP_TempFunction = strOut
```

Two traps this surfaces that nothing else will. A column missing from
`TableDef.Indexes` has **no** uniqueness enforcement even when it is an
AutoNumber, so an explicit insert can duplicate it silently. And ODBC-sourced
column metadata (the `db-inspector` MCP server) reports AutoNumber as plain
`Long` and nullability unreliably for system tables, so it cannot answer either
question.

## Hold a database reference

`Set tdf = CurrentDb.TableDefs("x")` fails on the *next* statement with error
3420, "Object invalid or no longer set". `CurrentDb` returns a fresh `Database`
object that is released when the statement ends, taking the `TableDef` with it.
Assign it to a variable first, as above. The add-in's own code caches one
reference through `SharedDb` in `modObjects` for the same reason.

---

## MCP/API calls never break into the debugger

All MCP and external API entry points (`modAPI.API`, `modAPI.APIAsync`, and the
async timer handler in `modTimer`) open an in-memory **error-break suppression**
scope via `SuppressErrorBreaks` in `modErrorHandling`. While that scope is active:

- `LogUnhandledErrors` **never** executes its `Stop` statement, even when
  **Break on Error** is enabled in Options.
- `DebugMode` returns `False`, so add-in code uses `On Error Resume Next` rather
  than `On Error GoTo 0`.

Leftover errors are logged (``Unhandled error, likely before `On Error` directive``)
or returned as JSON (`RunVBA`) instead of halting Access until a human dismisses a
debugger break. Scopes nest (e.g. `APIAsync` to `API` to `RunVBA`) via a counter,
not a Boolean.

This scope does **not** mutate `Options.BreakOnError` — export persists options to
disk, and toggling the option would write through to `vcs-options.json`. VBE error
trapping during operations remains **Break in Class Modules** so any break that
does survive lands where the error was raised.

After an MCP call completes, interactive debugging from the ribbon behaves
normally.

## Reset and temporary-module recovery

**This section is about the fallback route only** — a call that ran in your
database's temporary module (`executedIn` `host`). On the companion route nothing
in your project is edited: there is no reset, no sweep, and no `MCP_Temp_` module
to recover.

`ResetVbaProjectState` prepares your project for the temporary-module route. A
caller that resets before every call discards your project's module state even
when the call then runs in the companion, where no reset is needed and the payload
may have wanted to read that state. Before calling `RunVBA`, the MCP worker queues
a reset of the current database's VBA project as a separate API call. It then performs a harmless built-in COM
property read as a message-pump barrier, reacquires the Access and add-in COM
references, and only then creates or executes the temporary module. The separation
is required because the VBE Reset command returns before its teardown runs; doing
payload work on the same VBA stack can end that work inside `Application.Run` and
surface as error 2517 ("cannot find the procedure `MCP_TempFunction`").

The reset is fail-closed. A response with `error_pattern` `reset_refused` or
`reset_failed` means no submitted VBA ran. Do not retry through another execution
path that skips the reset; resolve the stated Access/VBE condition first.

`RunVBA` also removes stale standard modules whose names begin `MCP_Temp_` before
creating a new wrapper. A previous failed call can leave one behind, and two
modules declaring `MCP_TempFunction` make the unqualified name unresolvable:

- `sweptModules` lists stale modules removed before this call.
- `temp_module_sweep_failed` and `orphanModules` mean cleanup was incomplete, so
  the payload was not started.
- `temp_module_unresolvable` means the post-compile canary could not resolve the
  generated module, so the payload was not started.
- `temp_module_cleanup_failed`, `cleanupFailed`, and `orphanModule` mean the
  payload may have completed but its wrapper survived. If a return value was
  already available it is carried as `payloadResult`.

Stop and tell the user when cleanup fails rather than repeatedly issuing calls.
The next properly reset call will attempt the stale-module sweep, but a module
that resists removal needs inspection in the VBE.

---

## Watching for a dialog that blocks the call

A `MsgBox` in submitted code, or a VBE dialog raised by what the code touches,
stops Access dead. The dialog waits for a human, VBA does not return, and the
caller learns nothing — not even that a dialog is why. Over MCP, where nobody may
be looking at the screen, that is indistinguishable from a hang.

This is `RunVBA`'s answer to that problem, and it reports the dialog after the
call returns. Dispatch/collect reports it while the call is still blocked and lets
you answer it — see [Dispatch and collect](#dispatch-and-collect-a-wedge-you-can-see-and-answer).

`RunVBA` takes an optional second argument that turns on an observer for the
duration of the call:

```vba
VCS.RunVBA strCode                                  ' unchanged, the default
VCS.RunVBA strCode, ervmObserveOnly                 ' watch and report
VCS.RunVBA strCode, ervmAttemptAutoDismiss          ' also try to clear it
```

| `eRunVbaMode` | | |
|---|---|---|
| `ervmNone` | 0 | No observer. Identical to calling `RunVBA` with one argument |
| `ervmObserveOnly` | 1 | Watch, report, and bring the dialog to the front. A human clears it |
| `ervmAttemptAutoDismiss` | 2 | As above, and press a button when this dialog is one of the recognised safe cases |

The observer runs on its own thread inside Access and polls for a dialog owned by
the process. It cannot be started after the fact: once Access is blocked, it can
no longer run the VBA that would start an observer, so the observer has to be
armed before the payload begins. That is what the parameter does.

**`ervmNone` is the default and routes through the original code path**, so
existing one-argument callers are unaffected — nothing about the unobserved case
changed.

### What you get back

The result gains an `observer` object alongside the usual fields. The payload's
own result is reported exactly as it always was; the observation is additional.

```json
{
  "success": true,
  "observer": {
    "thread_ran": true,
    "wedged": true,
    "dialog_kind": "reset_confirm",
    "dialog_text": "This action will reset your project, proceed anyway?",
    "foreground": "foreground_set",
    "dismiss_outcome": "dismissed",
    "dismissed_count": 1,
    "first_seen_at_ms": "5391",
    "times_seen": 1
  }
}
```

- **`wedged`** — a dialog was seen while the payload was running. It stays `true`
  after a successful dismissal: the call *was* blocked, and a caller deciding
  whether to trust an elapsed time needs to know that.
- **`dialog_text`** — the dialog's message, not its button caption. This is
  usually the only record of what went wrong, because the message is gone once
  the dialog closes.
- **`thread_ran`** — whether the observer actually started. `false` means the
  observation is absent, not that nothing happened.

`dismiss_outcome` is one of five values rather than a boolean, because "did not
press anything" covers several different situations and a caller may want to act
differently on each:

| | |
|---|---|
| `nothing_to_dismiss` | No dialog appeared, or the mode was observe-only |
| `dismissed` | A button was pressed **and the window closed** |
| `declined_unsafe` | Recognised, but not one this may press |
| `not_recognised` | An unfamiliar dialog. Never pressed |
| `press_did_not_close` | A button was pressed and the dialog is still there |

`dismissed` specifically means the window went away. A click that is delivered
but achieves nothing is reported as `press_did_not_close`, not as success.

### Unknown dialogs are always left alone

Auto-dismiss presses a button on exactly one kind of dialog: the VBE's **"This
action will reset your project"** prompt, where it presses **Cancel**. Everything
else is reported and left for a human, including dialogs that are recognised. (The
compile-error dialog raised by the companion's own compile check, before the
payload runs, is the add-in's to dismiss and is not part of this list.)

The rule is not "is pressing this safe" but **"does pressing it finish the job"**.
Dismissing a compile error leaves the project in break mode. On a run-time error,
Debug enters break mode and End destroys the call stack — neither gets you back to
a running session. A remedy that converts one interruption into a different one is
not a remedy; it just moves the problem somewhere the caller can no longer see it.

A `MsgBox` raised by submitted code is never pressed, whatever it says. Its buttons
belong to whoever wrote the code: control 2 is Cancel in one variant and No in
another, so the same click means different things in different payloads. Guessing
on behalf of someone else's code is out of scope by design.

This list can be narrowed but not widened. A `vcs-dialog-allowlist.json` beside the
installed add-in may **remove** entries; it cannot add them. A malformed or hostile
file therefore cannot cause a press that would not otherwise happen — the worst it
can do is fall back to observe-only, which fails in the safe direction.

### Bringing the dialog to the user's attention

Under either observed mode the dialog is raised toward the foreground, and
`foreground` reports how far that got: `foreground_set`,
`activated_via_main_window`, `flashed`, `refused`, or `not_attempted`.

It is a ladder rather than a single call because Windows does not always grant a
foreground change. An application cannot take the foreground while the user is
working in another window; the documented behaviour in that case is to flash the
taskbar button instead. So `flashed` is a normal outcome, not a failure — it means
the notification was delivered the way the system permits. Which rung is reached
depends on whether Access is the foreground application at that moment, which is
not something the add-in controls.

### The timeout is a floor, not a ceiling

**A call can take arbitrarily longer than any timeout while a dialog holds the
thread.** This is structural, not a defect to work around: the observer cannot
interrupt a blocked VBA thread. The timeout governs how long the observer is
willing to *wait*, not how long the call can *take*. The real bound is how long it
takes someone to click the button.

A measured example: a payload holding a `MsgBox` returned after **293 seconds**
against a 30-second timeout. The observer polled throughout, the wait joined
cleanly, and the payload completed normally — nothing degraded. But a caller that
budgeted 30 seconds from the documented timeout was wrong by a factor of ten.

Build timeouts around what a human might do, or use `ervmAttemptAutoDismiss` for
the one case it can clear unattended. Do not treat the timeout as an upper bound.

### Cost

Observing adds a thread and a poll loop for the life of the call. On a payload
that never blocks, the observer sees nothing and reports `wedged: false` with no
measurable effect on elapsed time. The reason it is opt-in is not cost — it is
that a background thread pressing buttons in a live Access session should be
something a caller asks for explicitly.

The observer is best-effort; the payload is not. If the observer cannot be
started, the payload still runs, through exactly the unobserved path. A failure to
observe never costs you a completed result.

---

## Calling a procedure that already exists in the database

Everything above runs code you supply. When the procedure you want is already
written in the host database, you do not need to send a payload at all — and for
a `Private` one, sending a payload will not work regardless.

`Application.Run` and ordinary late binding both resolve names through
`IDispatch::GetIDsOfNames`, **which cannot see `Private` procedures**. A call to
one fails with error 2517, "cannot find the procedure", which reads like a typo
and is not. It also resolves only procedures in standard modules, so a method on
a class is out of reach the same way.

The `MSAccessVCSLib.VbaReflection` COM class resolves the member id from the
project's **type library** instead, which lists every procedure a module
declares, `Private` included, and then invokes by that id:

```vba
Dim objReflect As Object
Dim strResult As String
Set objReflect = CreateObject("MSAccessVCSLib.VbaReflection")
strResult = objReflect.Execute( _
    Application.VBE, _
    CurrentDb.Name, _
    "modPrivateThings", _
    "APrivateFunction")
```

Arguments are `VBE`, the project's **file path**, the module name, the procedure
name, and an optional `Variant` array of arguments. The result is the same JSON
envelope shape used elsewhere:

```json
{ "id": "vba_reflect", "success": true,
  "procedure": "APrivateFunction", "member_id": 1610612736, "value": "42" }
```

Five things about the parameters are load-bearing:

- **The project is identified by its FILE PATH, and only by that.** There is no
  fallback to the VBA project name, because a name is not unique across loaded
  projects and a name match silently returns the wrong one — a real risk when
  the add-in and the database under test can both be open. The comparison is a
  whole-string match against `VBProject.FileName`, so pass the full path with
  its extension: `CurrentDb.Name` for the host database, or the add-in's own
  path to reach into the add-in.
- **A mapped drive and its UNC equivalent are the same file but not the same
  string.** `VBProject.FileName` reports one spelling and your caller may hold
  the other, and the result is "project not found" for a path that is
  perfectly valid. Normalise before calling if the database might live on a
  network share — the add-in's own code runs `CurrentProject.FullName` through
  `GetUncPath()` before making this comparison, for exactly this reason. The
  match is case-insensitive, which it has to be: the VBE reports `FileName`
  upper-cased whatever case the file actually has.
- **Names are matched case-insensitively**, as everywhere else in VBA. The
  match happens against the type library's own member names rather than
  through COM — that is what makes `Private` procedures reachable at all — but
  moving the comparison does not change what counts as the same name.
  `privatetarget` finds `PrivateTarget`. This matters more than it sounds:
  the VBE rewrites a declaration's casing project-wide when the name is
  retyped anywhere, so a name held by a caller can change spelling without
  anyone editing that caller.
- **`args` is `ByRef`.** A `ByRef` parameter in the called procedure writes back
  into the variant that was passed, and the caller sees it. Passing by value
  would discard exactly the mutation a caller asked for.
- **Nothing acquired is cached.** Every pointer is dead by the time the call
  returns. That is what makes it safe to call repeatedly, and it is also why
  there is no "get me a handle to this module" call to hold on to.

### What this is safe for, and what it is not

This reaches undocumented COM internals. The failure mode when it is misused is
not a wrong answer or a trappable error — it is Access disappearing, often not
at the statement that caused it. Two consequences for a caller:

**Do not enter break mode and then rely on positional assumptions.** Breaking
adds a pseudo-module to the project's type library that persists for the rest of
the session. This class matches by name for that reason; anything you build on
top of it should too.

**Invoked VBA that raises is handled**, and the accessor is released even then —
the error comes back in the envelope rather than leaking a reference. But VBA
that opens a dialog blocks the same way as anything else, so the observed mode
above applies if you are driving this unattended.

### When to use which

| | |
|---|---|
| Procedure exists, is `Public`, in a standard module | `Application.Run` — simplest thing that works |
| Procedure exists but is `Private`, or is a class method | `VbaReflection.Execute` |
| Code does not exist yet | `RunVBA`, or `DispatchVba` to see a dialog while it is up |

Reflection is the narrow tool: it calls what is already there, with no payload, no
compile and no companion. That makes it the cleanest option when it applies.

---

## Auto-injected line numbers and `errorLine`

Before the wrapper is built, `RunVBA` runs the submitted code through
`AddVbaLineNumbers` (in `modFunctions`), on either route. That helper prepends sequential
1-based VBA line numbers to every executable statement. The number equals the
1-based ordinal of the line within the original `code` string — the counter
advances on every physical input line, blanks, comments, and continuations
included — so when a runtime error fires, the JSON result carries an `errorLine`
that maps directly back to the caller's source.

```json
{
  "success": false,
  "error": "Type mismatch",
  "errorNumber": 13,
  "errorLine": 7
}
```

`errorLine: 7` literally means "line 7 of what I submitted" — no offset math
required. The field is omitted when no `Erl` value is available (the wrapper
itself failed to compile, or the error fired before any numbered line ran).

Lines that cannot legally carry a VBA line number — blank lines, pure comments,
continuations of a prior `_`-terminated line, and lines the caller already
pre-numbered — pass through unchanged. The counter still advances over them so the
numbers stay in sync with the original text.

## Concise multi-error test procedures

The default wrapper uses `On Error Resume Next` and reports the **last** runtime
error. When you want a test to keep going past the first failure and report every
problem in a single round-trip, write your own handler that exploits the
auto-injected line numbers:

```vba
Dim col As New Collection
On Error GoTo H
CurrentDb.Execute "DELETE * FROM tblA"
CurrentDb.Execute "INSERT INTO tblB SELECT * FROM nope"
CurrentDb.Execute "UPDATE tblC SET x = 1"
MCP_TempFunction = "errors=" & col.Count & " | " & Join(CollectionToArray(col), "; ")
Exit Function
H: col.Add Erl & ": " & Err.Number & " " & Err.Description
Resume Next
```

Each `Erl` value collected inside the `H:` label is meaningful because the wrapper
auto-numbered every line for you. You do not need to write `10`, `20`, `30`
yourself.

The choice between default single-error capture and an explicit multi-error
handler is per-test: pick whichever shape matches what the test is verifying.

---

## VBA error-handler state: `Err.Clear` is not enough

When execution is inside an active `On Error GoTo Handler` block, `Err.Clear`
clears the error object but does **not** reset the active exception/handler state.
Expected cleanup errors inside that handler can still break or poison the wrapper
if you only write `On Error Resume Next`.

Use this pattern before any expected-error cleanup inside a handler:

```vba
Handler:
    strMsg = Err.Description
    Err.Clear
    On Error GoTo -1      ' clear active handler state
    On Error Resume Next  ' now expected cleanup errors are safe
    CurrentDb.QueryDefs.Delete "__temp_query__"
    Err.Clear
    On Error GoTo 0
    GoTo ContinueAfterHandler
```

Do not use `Resume` after `On Error GoTo -1`; jump to a continuation label
instead. Prefer explicit existence checks over expected-error cleanup when the
code is simple enough.
