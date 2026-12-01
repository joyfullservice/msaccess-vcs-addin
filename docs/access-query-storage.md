# Access Query Storage Reference

In-repo reference for how Microsoft Access stores queries internally and what
this add-in's query parser (`clsQueryComposer` + `clsDbQuery`) currently
handles, deliberately doesn't handle, or has had to work around.

## Provenance and attribution

Three sources contribute to this document:

- **Primary source for the field reference (sections 2 and 3):** Colin
  Riddington, Mendip Data Systems —
  [Part 1: The MSysQueries Table](https://www.isladogs.co.uk/explaining-queries/index.html)
  (first published 3 Feb 2019, last updated 7 Aug 2022) and
  [Part 2: Design View vs SQL View](https://www.isladogs.co.uk/explaining-queries-2/index.html)
  (8 Aug 2022, last updated 1 Sept 2022).
- **Worked-example queries:** also Colin Riddington — provided as an
  example download alongside the articles. A subset of those queries
  has been ported into this add-in's fixture corpus
  (`Testing/Fixtures/queries/`) to prove round-trip idempotence on the
  shapes Colin documents.
- **Secondary source / packaging:** the `MSysQueriesExamples` companion
  repo (Adam Waller) is an internally-maintained package built around
  Colin's example download — it organizes the queries by topic in a
  live test database and adds the April 2026 Lv/MSysObjects
  binary-format addendum. It is not vendored into this repo; see
  `docs/how-access-stores-queries.md` in that companion checkout for
  the exhaustive treatment.
- **Unique to this repo (sections 4–6):** empirical findings from
  running the round-trip fixture corpus and the `clsQueryComposer`
  test runs, including `Application.LoadFromText` /
  `Application.SaveAsText` asymmetries that are not in the upstream
  documentation.

## 1. Scope and how to read this doc

**Covers:**

- The MSysQueries fields the parser actually reads from (Attributes 1, 3, 5,
  6, 7, 8, 9, 10, 11, plus the undocumented `Order` byte sequence) and the
  MSysObjects `LvProp` / `LvExtra` blobs the exporter consumes.
- The Design-View-vs-SQL-View arbitration logic the importer uses to
  reproduce a query in its last-saved view.
- A complete table of which query shapes have a fixture and which don't.
- Findings unique to our import pipeline (`LoadFromText` / `SaveAsText`
  asymmetries, the legacy `ForceImportOriginalQuerySQL` safety net).

**Does not cover:**

- Exhaustive Access query trivia. Use `MSysQueriesExamples` /
  `how-access-stores-queries.md` or the isladogs articles for that.
- Why specific decisions were made. That's `DECISIONS.md` at the repo root.
  This doc captures *what is true today*; `DECISIONS.md` captures *why we
  chose it and what alternatives were ruled out*.
- One-bug-one-shape regression context. That's the per-fixture `.notes.md`
  files alongside `Testing/Fixtures/queries/regression/*.sql`.

## 2. MSysQueries field reference

Every Access query is stored as a row sequence in `MSysQueries`, joined to a
single `MSysObjects` parent row by `ObjectId`. Each row carries an
`Attribute`, `Flag`, `Expression`, `Name1`, and `Name2`, plus an
undocumented `Order` blob that establishes the row sequence within an
`Attribute` group. Read with `ORDER BY Attribute, [Order]` to match the
order `Application.SaveAsText` emits.

### Attribute 1 — query type

`Flag` carries the query kind. The full set is in the
[Attribute 1 Quick Reference](https://www.isladogs.co.uk/explaining-queries/index.html).
The parser handles every value below:

| Flag | Query type                | Where Name1/Name2 carry data                           |
|------|---------------------------|--------------------------------------------------------|
| 1    | SELECT                    | —                                                      |
| 3    | Append (INSERT INTO)      | Name1 = target table; Name2 = external DB path if any; Expression = connect string of an `IN '' [ODBC;...]` target |
| 4    | UPDATE                    | —                                                      |
| 5    | DELETE                    | —                                                      |
| 6    | TRANSFORM (Crosstab)      | —                                                      |
| 7    | Data Definition (DDL)     | Expression = full DDL statement                        |
| 8    | Pass-through (returns records) | Expression = SQL command; Name1 = ODBC connect string  |
| 10   | Pass-through (no records)        | Expression = SQL command; Name1 = ODBC connect string  |
| 9    | UNION                     | —                                                      |

Flag 2 (Make-Table / `SELECT INTO`) is in the upstream reference but has no
fixture in this repo (see § 5).

### Attribute 2 — declared parameters

One row per parameter declared in the query's `PARAMETERS` clause. `Name1` is
the parameter name and `Flag` is its DAO data type. `Expression`, when present,
carries a complete declaration that overrides the name/type pair.

Names are stored **exactly as authored**. A parameter declared `[Enter ID]`
keeps its brackets; one declared `StatusFilter` stays unbracketed — even though
Access rewrites the matching reference inside the `WHERE` clause to
`[StatusFilter]`. Anything that re-brackets the name on the way out will not
round-trip.

The keywords accepted in a `PARAMETERS` clause are **not** the DAO type names,
and the difference is not cosmetic: an unaccepted spelling raises error 3139
("Syntax error in PARAMETERS clause") and, on the SQL View import path, fails
the whole object with "Could not create or set the property SQL". The mapping
below was obtained by round-tripping each keyword through `CreateQueryDef` and
reading back both `Parameters(0).Type` and the SQL Access normalized it to.

| DAO type | Keyword Access writes | Also accepted                          | Rejected spelling |
|----------|-----------------------|----------------------------------------|-------------------|
| 1        | `Bit`                 | `YesNo`, `Logical`                     | `Boolean`         |
| 2        | `Byte`                | —                                      | —                 |
| 3        | `Short`               | `SmallInt`                             | —                 |
| 4        | `Long`                | `Integer`, `Int`                       | `LongInteger`, `Counter` |
| 5        | `Currency`            | `Money`                                | —                 |
| 6        | `IEEESingle`          | `Single`, `Real`                       | —                 |
| 7        | `IEEEDouble`          | `Double`, `Float`, `Number`, `Numeric` | —                 |
| 8        | `DateTime`            | `Date`, `Time`                         | —                 |
| 9        | `Binary`              | `VarBinary`                            | —                 |
| 10       | `Text ( 255 )`        | `Text`, `Char`, `VarChar`, `String`    | `ShortText`       |
| 11       | `LongBinary`          | —                                      | `OLEObject`, `Image` |
| 12       | `LongText`            | `Note`                                 | `Memo`            |
| 15       | `Guid`                | `GUID`                                 | `ReplicationID`   |
| 19       | `BigInt`              | —                                      | `LargeInt`        |

Two entries surprise: `BigInt` reports as 19 (`dbNumeric`) rather than 16
(`dbBigInt`), and `Value` is accepted but is simply a spelling of `dbText` (10)
rather than an untyped parameter. There is no parseable keyword for a decimal
parameter — `Decimal` is rejected and `Numeric` resolves to `IEEEDouble`.

A size specifier such as `Text ( 255 )` exists only in the SQL clause. It has
no representation in the Design View block, so a round trip through Design View
normalizes every text parameter to the default width.

### Attribute 3 — query options (bitmask)

The full set:

| Flag | Option                                  |
|------|------------------------------------------|
| 0    | None (default — omitted in SQL View)    |
| 1    | Output All Fields / UNION ALL / TEMP    |
| 2    | DISTINCT (Unique Values)                |
| 3    | UNION                                   |
| 4    | WITH OWNERACCESS OPTION                 |
| 8    | DISTINCTROW                             |
| 9    | TEMP query                              |
| 16   | TOP *n*                                 |
| 18   | DISTINCT + TOP                          |
| 24   | DISTINCTROW + TOP                       |
| 48   | TOP *n* PERCENT                         |
| 50   | DISTINCT + TOP PERCENT                  |
| 56   | DISTINCTROW + TOP PERCENT               |

For `TOP n` and `TOP n PERCENT`, `Name1` carries the count.

### Attribute 4 — source database (`FROM ... IN`)

Present when the tables come from another database. `FROM t IN '<path>'` stores
the path in `Name1`; `FROM t IN '' [ODBC;...]` stores the connect string in
`Expression`. The export writes the clause after the table list, and import keeps
such a query in SQL View.

### Attribute 5 — input tables (FROM)

One row per table, query, or UNION segment. `Name1` is the table or query
name; `Name2` is the alias (if any) or the UNION segment id.

### Attribute 6 — output columns (SELECT list)

| Flag    | Meaning                                     |
|---------|----------------------------------------------|
| 0       | Normal field or expression                   |
| 1       | Crosstab column heading field                |
| 2       | Crosstab row heading field                   |
| -32768  | Append VALUES literal                        |

The April 2026 addendum corrects the upstream docs: simple field references
go in `Expression` (not `Name1`); only the alias of a calculated column
goes in `Name1`.

For UPDATE, `Name2` is the SET target and `Expression` its new value. The target's
spelling depends on how the query was saved: `Order Lines.Unit Cost` from SQL View,
`[Order Lines].[Unit Cost]` from Design View. See § 6, "UPDATE SET targets".

### Attribute 7 — joins

| Flag | Join type           |
|------|---------------------|
| 1    | INNER JOIN          |
| 2    | LEFT (OUTER) JOIN   |
| 3    | RIGHT (OUTER) JOIN  |

`Name1` = left table, `Name2` = right table, `Expression` = the ON clause.

### Join reconstruction specification

Access stores a nested SQL join tree as ordered Attribute 5 input bindings plus
ordered Attribute 7 predicate fragments. Reconstruction must preserve the
tree implied by those ordered rows; treating Attribute 7 rows as unordered graph
edges is not sufficient.

**Bindings.** Attribute 5 rows define the available table references:

- `Name1` is the base table/query name.
- `Name2` is the alias when present; joins reference the alias, not the base
  name.
- For derived tables, `Expression` carries the inner `SELECT` and `Name2`
  carries the alias.

**Predicate fragments.** Attribute 7 rows are processed in `[Order]` sequence:

- `Flag` gives the join operator (`INNER`, `LEFT`, `RIGHT`).
- `Name1` and `Name2` are table references visible in the current join scope.
- `Expression` is one ON predicate fragment. Access can store one logical
  `ON (...) AND (...)` clause as multiple Attribute 7 rows.

**Logical join ownership.** A logical join node owns one or more Attribute 7
predicate fragments. A fragment belongs on the deepest join node whose left and
right operand scopes contain the two table references used by the fragment.
When a later Attribute 7 row would create a cycle in the already-built table
component, it is a secondary predicate for an existing logical join, not a new
join. Attach that secondary predicate to the primary join that introduced the
later-visible endpoint of the secondary predicate:

1. Track which primary join first introduced each table reference into the
   current component.
2. For a secondary predicate between `A` and `B`, compare the introduction
   order for `A` and `B`.
3. Attach the predicate to the join that introduced the later endpoint.
4. If neither endpoint has an introduction join (malformed/ambiguous storage),
   fall back to the deepest prior join that shares either endpoint and emit a
   warning if no valid owner is found.

The introduced-endpoint rule covers both nested-subtree directions. If a
secondary predicate references a table newly joined inside a subtree, it stays
with that nested join. If it references a root table newly joined to an existing
subtree, it stays with the root-to-subtree join. Attaching it to a later parent
join can produce Access SQL whose `ON` clause references a table outside the
joined operand; such SQL can fail with `JOIN expression not supported`.

**Validation invariants.**

- Every Attribute 7 `Name1`/`Name2` reference must resolve to an Attribute 5
  binding or alias.
- A generated join's `ON` clause must reference only tables visible in the
  join's left and right operands.
- Secondary predicates must be preserved; if no valid owner can be identified,
  validation should warn rather than silently moving or dropping the predicate.
- For query shapes with available dependencies, generated SQL must be accepted
  by Access and produce matching row count/schema against Access's
  `QueryDefs.SQL`.

### Attribute 8/9/10/11 — WHERE / GROUP BY / HAVING / ORDER BY

- **8** WHERE — `Expression` = the full criteria text (single row).
- **9** GROUP BY — one row per grouped field, `Name1` = field.
- **10** HAVING — `Expression` = the criteria.
- **11** ORDER BY — `Name1` = `D` or `d` for descending (blank = ascending);
  the field name lives in `Expression` per the April 2026 addendum
  (upstream docs say `Name2` — actual data uses `Expression`).

### Undocumented columns

- **`Order`** — 510-byte binary blob whose 4th byte (1-indexed) holds a
  1-based sequence number for rows within each Attribute group. Bytes 1–3
  are always `0x00`. The exporter must `ORDER BY Attribute, [Order]` to
  reproduce the canonical row order. Source: April 2026 addendum.
- **`MSysQueries.LvExtra`** — always NULL for query rows; not to be
  confused with `MSysObjects.LvExtra`, which is the design-layout blob.

### MSysObjects binary blobs (`LvProp`, `LvExtra`)

Both are `OLE Object` columns; only one (`LvProp`) is always present for
queries:

- **`LvProp`** — MR2 binary format (same as linked tables). Carries query
  properties (`ODBCTimeout`, `RecordsetType`, `DefaultView`, `Orientation`,
  `LogMessages`, etc.) and per-column metadata (`Name`, `AggregateType`,
  `ColumnWidth`, `ColumnHidden`). Parsed by `clsLvPropParser`. Always
  present. **`ReturnsRecords` is not stored in `LvProp`** for pass-through
  queries; export derives it from MSysQueries Attribute 1 Flag (`10` = no
  records) and writes it to the `.json` `QueryProperties` block when
  non-default. Action queries saved from the designer also pick up
  `UseTransaction` and `FailOnError`, so a hand-written fixture for an
  UPDATE/DELETE/append query needs `FailOnError` in its `QueryProperties` block
  or it diffs on the first run.
- **`LvExtra`** — present only for queries last saved in Design View.
  Carries the design layout: window position, designer pane dimensions,
  table positions. Total size = 68 + (tableCount + 1) × 284 bytes. We
  serialize it into the `.json` companion's `DesignLayout` block and read
  it back on import. Header (68 bytes): magic `0x99 0x99 0xCE 0xAC`,
  12-byte `0xAA` padding, window RECT, state, designer pane RECT, grid
  origin, ColumnsShown, table count. Per-table entries (284 bytes each):
  five Longs (Left, Top, Right, Bottom, ScrollTop) + 132-byte
  null-terminated UTF-16LE name + 132-byte alias; one phantom
  all-zeros entry beyond the table count.
- **`Lv`** and **`LvModule`** — always NULL for queries; the parser
  ignores them.

### OptionFlag (`.json` companion)

`OptionFlag` is the JSON-serialized copy of MSysQueries Attribute 3
(e.g. 48 = TOP n PERCENT, 2 = DISTINCT, 1 = OutputAllFields). The `.sql`
file is the sole source of truth for **every** bit in it — DISTINCT,
DISTINCTROW, TOP, PERCENT, OWNERACCESS, UNION / UNION ALL, and Output
All Fields, which SQL spells as a bare `*` in the field list. Import
parses all of them from the `.sql` and never lets `OptionFlag` change
the result; a companion that disagrees is ignored and logged as a
warning. The comparison is symmetric, because a bit the `.json` claims
and the `.sql` lacks and a modifier the `.sql` spells out that the
`.json` dropped are the same stale companion seen from two sides.

One shape is exempt: a bare `SELECT *` sets bit 1 while storing no
output columns, and exports omit the flag because the `*` already
carries it. Both spellings of that query agree.

From export format 5.1.0, `ReconstructSQL` injects Attribute 3 modifiers
that Access omitted from Attribute 0 raw SQL into the emitted `.sql`, and
`OptionFlag` is written from that SQL alone. Injection is limited to what
Jet can parse back: `TOP` only onto a SELECT-shaped statement (Jet rejects
it on UPDATE / DELETE, which can still carry the bit in Attribute 3), and
never a bare `*`, whose position in the field list is not recoverable.
Earlier format versions keep the pre-5.1.0 split: raw Attribute 0 SQL and
Attribute 3 as `OptionFlag`.

Because these keywords are legal inside string literals and bracketed
identifiers, the UNION and OWNERACCESS scans are quote-, bracket-, and
depth-aware. A criterion of `= "UNION ALL"` used to classify a plain
`SELECT DISTINCT` as a union query, which swapped the DISTINCT bit for
the UNION ALL flag on export
([regression/qryRegressionUnionWordInLiteral.sql](../Testing/Fixtures/queries/regression/qryRegressionUnionWordInLiteral.sql)).

## 3. Design View vs SQL View

### When Access uses each storage form

The MSysQueries data **differs** depending on the last-saved view, but the
difference is minimal — it does not encode the view itself. The view is
encoded in `MSysObjects.LvExtra`:

- **`MSysObjects.LvExtra IS NOT NULL`** ⇒ query was last saved in **Design
  View**. `Application.SaveAsText` emits a `.qdef` that begins with
  `Operation = N` (where N matches Attribute 1's Flag) and contains
  structured `InputTables` / `OutputColumns` / `Joins` blocks plus a
  layout block.
- **`MSysObjects.LvExtra IS NULL`** ⇒ query was last saved in **SQL
  View**. `Application.SaveAsText` emits a `.qdef` that begins with
  `dbMemo "SQL" = "..."` containing the raw SQL text and no structured
  blocks.

Differences in MSysQueries between the two saves (both forms still hold the
same query):

- SQL View saves omit Attribute 1 with Flag = 1 (SELECT) and Attribute 3
  with Flag = 0 (no options) — both are the default in SQL view, no need
  to store. Action queries (INSERT/UPDATE/DELETE/Make-Table) still keep
  Attribute 1 because Flag ≠ 1.
- If Attribute 3 Flag ≠ 0 (e.g., DISTINCT, TOP, PERCENT), the row is
  retained in SQL View because the Flag carries meaningful information.

Some shapes have no Design View representation and are SQL-View-only by
necessity:

- **UNION**, **Data Definition (DDL)**, **Pass-through** — Access itself
  refuses to display these in Design View.
- Non-equi joins (e.g., `ON A.x > B.y`) — display will fail.

### Design View `.qdef` block order

`Application.LoadFromText` parses the structured `.qdef` positionally, not by
name. Blocks appear in a fixed order, and a block in the wrong place is a parse
error rather than something Access tolerates or reorders:

```
Operation =N                       header scalars: Operation, Option,
Option =N                          RowCount (with Option =16), Where, Having
Where ="..."
Begin InputTables ... End
Begin OutputColumns ... End
Begin Parameters ... End           declared parameters (MSysQueries Attribute 2)
Begin Joins ... End
Begin OrderBy ... End
Begin Groups ... End
dbBoolean "ReturnsRecords" ...     query properties
dbBinary "GUID" = Begin ... End
Begin ... End                      column metadata, then the layout section
```

The parameters block is the one most easily misplaced, because in a simple
single-table query it happens to be adjacent to the properties and appears to
work anywhere after the output columns. It is not: moving it produces

| Position of `Begin Parameters`     | `LoadFromText` result                        |
|------------------------------------|----------------------------------------------|
| After `Begin OutputColumns ... End` | Loads; Access re-emits it in place           |
| After `Begin Joins ... End`         | `Expected: End of file.  Found: Parameters.` |
| After `Begin OrderBy ... End`       | `Expected: End of file.  Found: Parameters.` |
| After `Begin Groups ... End`        | `Expected: 'End'.  Found: Parameters.`       |
| Before `Begin InputTables`          | `Expected: End of file.  Found: InputTables.` |

Native `Application.SaveAsText` output agrees across every shape checked —
single table, join with `ORDER BY`, `GROUP BY`, `TOP n`, parameterized `UPDATE`
and crosstab — so the position is a property of the grammar, not of the query
type.

Two adjacent traps in the header worth recording, since both surface as
misleading errors:

- `Option =16` (`TOP n`) requires a matching `RowCount` line. Without it the
  load fails with a bare `Resource failure` reported against whichever line
  follows, not against the option.
- A parameterized crosstab must name its column headings (`PIVOT ... In (...)`)
  if it is to be saved from the designer unattended. Otherwise Access runs the
  query to discover the headings and prompts for the parameter value.

### Crosstab (`Operation =6`) block shape

Roles are carried by `GroupLevel` markers that *follow* the expression they
annotate, and `Begin Groups` repeats the same levels. Captured from Access
16.0 across a two-row-heading crosstab with `ORDER BY` and a parameterized
crosstab with a fixed `PIVOT` list:

```
Operation =6
Option =0
Begin InputTables
    Name ="tblA"
End
Begin OutputColumns
    Expression ="tblA.Manufacturer"                row heading
    GroupLevel =2
    Expression ="tblA.Yr"                          second row heading, same level
    GroupLevel =2
    Expression ="tblA.Model"                       column heading
    GroupLevel =1
    Alias ="CountOfColour"                         aggregate: Alias, no GroupLevel
    Expression ="Count(tblA.Colour)"
End
Begin Parameters ... End                           only when parameters exist
Begin Joins ... End
Begin OrderBy ... End                              ordinary Flag =0 rows
Begin Groups
    Expression ="tblA.Manufacturer"
    GroupLevel =2
    Expression ="tblA.Yr"
    GroupLevel =2
    Expression ="tblA.Model"                       no In (...) list here
    GroupLevel =1
End
```

`GroupLevel` is a **role marker, not a nesting depth**: every row heading gets
`2` no matter how many there are, the single column heading gets `1`, and the
aggregate gets none. The values match the Attribute 6 flags in § 2. Ordinary
non-crosstab `GROUP BY` rows use `GroupLevel =0`.

Column order within `OutputColumns` is fixed: row headings in `SELECT` order,
then the column heading, then the aggregate. `Begin OrderBy` and
`Begin Parameters` keep the same positions they hold for any other query type.

A fixed `PIVOT` heading list is part of the column-heading `Expression` in
`OutputColumns` but is absent from the matching `Groups` row. It is written
with the same spacing Access uses in the stored SQL — `In (1, 2, 3)`, spaces
after the commas — so the expression passes through unchanged. (An earlier
capture recorded here claimed the qdef used an unspaced `In (1,2,3)` while the
SQL used the spaced form; re-capturing on Access 16.0 shows both spaced. Emit
what the SQL holds.)

`Application.LoadFromText` accepts this shape directly, including for a
parameterized crosstab whose `PIVOT` has *no* heading list, and reconstructs
the `PARAMETERS` clause and `PIVOT` list verbatim. A layout block loads with
it, leaving `MSysObjects.LvExtra` populated — so a crosstab can be imported as
Design View without losing its designer grid.

The column metadata block that follows the properties does **not** match what we
emit, and deliberately so. Native output for the crosstab above lists only the
first row heading (`AggregateType =-1`) and the aggregate's alias (carrying an
Access-assigned `GUID`, no `AggregateType`), skipping the second row heading and
the pivot field entirely. `EmitColumnMetadata` instead synthesizes one
`AggregateType =-1` entry per parsed output column, which for a crosstab means
the row headings and not the aggregate. That heuristic is shared by every Design
View query type — it also adds `WHERE`-referenced fields Access never lists — and
the round trip shows Access normalizes the difference away: the re-exported
`.json` carries no column metadata either way. Do not special-case crosstabs
here without changing the heuristic for every query type.

### Capturing native `.qdef` ground truth

Every claim in the two sections above came from reading what Access itself
writes, which is the only reliable arbiter for undocumented grammar. The
captures are not committed — regenerate them when a question comes up:

1. Create the query with `CurrentDb.CreateQueryDef`. This stores it as SQL View,
   so it has no layout yet and `SaveAsText` would emit a `dbMemo "SQL"` qdef.
2. Open it in Design View (`DoCmd.OpenQuery name, acViewDesign`) and force a save
   with `DoCmd.RunCommand acCmdSave`, then close it. This is what makes Access
   write the designer grid to `MSysObjects.LvExtra`.
3. Confirm `LvExtra` is non-null before trusting the result — if it is null you
   captured a SQL View qdef and step 2 did not take.
4. `Application.SaveAsText acQuery, name, path`.
5. Delete the scratch queries and tables afterwards.

Four traps, each of which costs a debugging cycle:

- `acCmdShowTableNames` is not a VBA constant and will not compile. Nothing
  beyond `acCmdSave` is needed to dirty and persist the design.
- `CurrentDb` returns a snapshot. Re-fetch it after `CreateQueryDef` or
  `LoadFromText`, or reading `QueryDefs` raises 3265 "Item not found in this
  collection" for the object you just created.
- A parameter prompt blocks an unattended run, and `DoCmd.SetParameter` does not
  reliably prevent it. It applies to the object opened by the next `DoCmd`
  action, so it does not cover work `acCmdSave` does afterwards: saving a
  parameterized crosstab whose `PIVOT` has no heading list still hangs on a
  modal prompt, because Access runs the query to discover its column headings.
  Shape the query so Access never has to evaluate it — for a crosstab, that
  means naming the headings with `PIVOT ... In (...)`. This trap belongs to the
  *designer*, not to the import path: `LoadFromText` never executes the query
  and never prompts.
- Do not assemble a long qdef as a VBA string literal; past ~25 continuations it
  fails with 40192 "Too many line continuations". Write the file from the shell
  and load it.

### Our arbitration rule

`clsDbQuery.ImportNewFormat` decides which view to generate when building
the on-the-fly `.qdef` for `Application.LoadFromText`:

```vba
blnDesignView = cComposer.IsDesignerCompatible And _
    ((Not dLayout Is Nothing) Or cComposer.RequiresDesignView)
```

The rule has two clauses, both necessary:

1. **`IsDesignerCompatible`** (gate on the SQL itself). Returns `False`
   for shapes Access Design View cannot render at all (UNION, DDL,
   pass-through, non-equi joins). Importing an incompatible shape via
   Design View qdef yields `Resource failure` from `LoadFromText`.

2. **`(Not dLayout Is Nothing) Or RequiresDesignView`** (gate on intent +
   constraint). Either:
   - `dLayout` is present in the `.json` companion — meaning the original
     `MSysObjects.LvExtra` was non-NULL, meaning the query was originally
     saved in Design View, so we should preserve that, **or**
   - `RequiresDesignView` is true — meaning the SQL contains a shape
     `LoadFromText` cannot consume in SQL View qdef format (currently:
     multi-condition `ON` clauses, see § 6).

If neither clause holds, we emit a SQL View qdef. This is the safe default
because `LoadFromText` accepts SQL View qdefs for every shape that doesn't
fall into § 6's asymmetry list.

The current implementation lives at:

- `clsQueryComposer.IsDesignerCompatible` — line 532
- `clsQueryComposer.RequiresDesignView` — line 559 (with detailed
  procedure-header documenting the constraint)
- `clsQueryComposer.HasTopLevelBoolean` — line 2263 (helper that detects
  the multi-condition `ON` shape)
- `clsDbQuery.ImportNewFormat` — site of the `blnDesignView` decision

**Table-less scalar SELECT in Design View.** Queries such as `SELECT
Date() AS Today;` (no `FROM` clause) store Attribute 6 output-column
rows but no Attribute 5 input-table rows. When the `.json` companion
carries `DesignLayout`, the importer uses the Design View path and must:

1. Parse the field list even when no `FROM` is present (`ParseSelectQuery`
   calls `ParseFieldList` on the entire post-`SELECT` remainder — same as
   `ParseInsertQuery` already did for append queries without a source
   table).
2. Always emit an empty `Begin InputTables` / `End` block in the generated
   `.qdef`. Access `SaveAsText` does this for Design View queries;
   omitting the block causes `LoadFromText` to silently drop
   `OutputColumns`, producing `SELECT FROM ;` on the next export.

The SQL View path (no `DesignLayout`) stores the raw SQL in `dbMemo "SQL"`
and is unaffected. Regression fixtures:
`qryRegressionScalarNoTable` (SQL View) and
`qryRegressionScalarNoTableDesignView` (Design View).

### Export stages

Arbitration above is import. On export, `clsDbQuery.ExportNewFormat` writes the
`.sql` from `MSysQueries` in three stages, for SQL View and Design View queries
alike. Each stage has one job (DECISIONS 2026-10-28, "Exported query SQL is
standard SQL wherever Access accepts it"):

1. **Builder** — `clsQueryComposer.ReconstructSQL` rebuilds Access's structure and
   every stored attribute. `ValidateQuerySqlBuilder` compares this output, and only
   this output, to `QueryDefs.SQL`.
2. **Canonicalizer** — `clsSqlCanonicalizer` removes redundant WHERE/HAVING
   parentheses (§ 6, "The designer rewrites stored WHERE and HAVING text"). From
   export format 5.2.0; never for pass-through queries.
3. **Formatter** — `clsSqlFormatter` changes whitespace only. Skipped for
   pass-through queries, whose SQL is the server's dialect. The 5.2.0 layout rules
   are in DECISIONS 2026-10-28 ("Query SQL layout at export format 5.2.0") and
   2026-11-17 ("Query column lists one per line and ON on its own line").

`ExportLegacy` is the frozen bridge and runs the formatter alone. The round-trip
harness checks the result with a paste test: `CreateQueryDef("", <exported .sql>)`
must succeed unless Access's own `QueryDefs.SQL` for the query fails too (§ 6,
"A compound `ON` comparing a column to a constant does not parse as Access writes
it").

## 4. What our parser handles

Each row below has a canonical fixture under `Testing/Fixtures/queries/`.
A fixture entry means the round-trip harness verifies the shape on every
test run; a regression entry additionally implies "if this regresses we
have re-introduced a known bug." See
[Testing/Fixtures/README.md](../Testing/Fixtures/README.md) for the harness
contract.

| Shape                                       | Fixture                                                                                                                  |
|---------------------------------------------|--------------------------------------------------------------------------------------------------------------------------|
| Plain SELECT                                | [select/qryCars.sql](../Testing/Fixtures/queries/select/qryCars.sql)                                                     |
| SELECT with WHERE                           | [select/qryCarsFiltered.sql](../Testing/Fixtures/queries/select/qryCarsFiltered.sql)                                     |
| Aggregate / GROUP BY / Count                | [select/qryCarColoursCount.sql](../Testing/Fixtures/queries/select/qryCarColoursCount.sql)                               |
| INNER JOIN                                  | [select/qryCurrencyExchangeINNER.sql](../Testing/Fixtures/queries/select/qryCurrencyExchangeINNER.sql)                   |
| INNER JOIN with WHERE                       | [select/qryCurrencyExchangeINNERFiltered.sql](../Testing/Fixtures/queries/select/qryCurrencyExchangeINNERFiltered.sql)   |
| LEFT JOIN                                   | [select/qryCurrencyExchangeLEFT.sql](../Testing/Fixtures/queries/select/qryCurrencyExchangeLEFT.sql)                     |
| Mixed LEFT/RIGHT outer joins                | [regression/qryRegressionMixedOuterJoin.sql](../Testing/Fixtures/queries/regression/qryRegressionMixedOuterJoin.sql)     |
| Self-join, fully aliased (`AS a`/`AS b`)    | [regression/qryRegressionSelfJoinAliased.sql](../Testing/Fixtures/queries/regression/qryRegressionSelfJoinAliased.sql)   |
| Self-join, unaliased (`_1` synthetic alias) | [regression/qryRegressionSelfJoinUnaliased.sql](../Testing/Fixtures/queries/regression/qryRegressionSelfJoinUnaliased.sql) |
| 3-table inner-join chain                    | [regression/qryRegressionStrandedAlias.sql](../Testing/Fixtures/queries/regression/qryRegressionStrandedAlias.sql)       |
| Multi-condition `ON` (parenthesized AND/OR) | [regression/qryRegressionMultiCondJoin.sql](../Testing/Fixtures/queries/regression/qryRegressionMultiCondJoin.sql)       |
| Cross-subtree `ON` predicate placement      | [regression/qryRegressionJoinPredicatePlacement.sql](../Testing/Fixtures/queries/regression/qryRegressionJoinPredicatePlacement.sql) |
| Aggregate cross-subtree `ON` placement      | [regression/qryRegressionJoinPredicatePlacementAggregate.sql](../Testing/Fixtures/queries/regression/qryRegressionJoinPredicatePlacementAggregate.sql) |
| Cross-table multi-condition `ON`            | [regression/qryRegressionCrossTableOn.sql](../Testing/Fixtures/queries/regression/qryRegressionCrossTableOn.sql)                                 |
| Cross-table `ON` emitter table pairs       | [regression/qryRegressionCrossTableOnEmitter.sql](../Testing/Fixtures/queries/regression/qryRegressionCrossTableOnEmitter.sql)                   |
| Nested secondary `ON` predicate placement   | [regression/qryRegressionNestedSecondaryJoinPredicate.sql](../Testing/Fixtures/queries/regression/qryRegressionNestedSecondaryJoinPredicate.sql) |
| Disconnected join graph (Cartesian + chain) | [regression/qryRegressionDisconnectedComponents.sql](../Testing/Fixtures/queries/regression/qryRegressionDisconnectedComponents.sql) |
| Unjoined table + nested join, designer WHERE/HAVING (Design View) | [regression/qryRegressionDisconnectedNestedJoinDesignView.sql](../Testing/Fixtures/queries/regression/qryRegressionDisconnectedNestedJoinDesignView.sql) |
| UPDATE over a join + unjoined lookup table (Design View) | [regression/qryRegressionUpdateCartesianDesignView.sql](../Testing/Fixtures/queries/regression/qryRegressionUpdateCartesianDesignView.sql) |
| Reserved-word aliases (Design View)         | [regression/qryRegressionReservedAliasDesignView.sql](../Testing/Fixtures/queries/regression/qryRegressionReservedAliasDesignView.sql) |
| `IN (SELECT ...)` subquery                  | [regression/qryRegressionFindDuplicates.sql](../Testing/Fixtures/queries/regression/qryRegressionFindDuplicates.sql)     |
| Derived table in `FROM` (`%$##@_Alias`)     | [regression/qryRegressionFromSubquery.sql](../Testing/Fixtures/queries/regression/qryRegressionFromSubquery.sql)         |
| Quoted identifiers / brackets               | [regression/qryRegressionQuotes.sql](../Testing/Fixtures/queries/regression/qryRegressionQuotes.sql)                     |
| Bracketed table name with parentheses (Design View) | [regression/qryRegressionBracketedParenName.sql](../Testing/Fixtures/queries/regression/qryRegressionBracketedParenName.sql) |
| Single-quoted literal spacing (Design View)  | [regression/qryRegressionSingleQuotedLiteralSpacing.sql](../Testing/Fixtures/queries/regression/qryRegressionSingleQuotedLiteralSpacing.sql) |
| Backslash literals in string concat         | [regression/qryRegressionBackslash.sql](../Testing/Fixtures/queries/regression/qryRegressionBackslash.sql)               |
| `TOP N PERCENT`                             | [regression/qryRegressionTopPercent.sql](../Testing/Fixtures/queries/regression/qryRegressionTopPercent.sql)             |
| Scalar no-table SELECT                      | [regression/qryRegressionScalarNoTable.sql](../Testing/Fixtures/queries/regression/qryRegressionScalarNoTable.sql)       |
| Scalar no-table SELECT (Design View)        | [regression/qryRegressionScalarNoTableDesignView.sql](../Testing/Fixtures/queries/regression/qryRegressionScalarNoTableDesignView.sql) |
| Explicit `table.*` plus all-fields `*`      | [regression/qryRegressionExplicitAndAllFields.sql](../Testing/Fixtures/queries/regression/qryRegressionExplicitAndAllFields.sql) |
| Make-Table (`SELECT ... INTO`)              | [regression/qryRegressionExternalMakeTable.sql](../Testing/Fixtures/queries/regression/qryRegressionExternalMakeTable.sql) |
| Query parameters (Attribute 2)               | [regression/qryRegressionParameterizedCrosstab.sql](../Testing/Fixtures/queries/regression/qryRegressionParameterizedCrosstab.sql) |
| Query parameters, Design View (`Begin Parameters` block) | [regression/qryRegressionDesignViewParameters.sql](../Testing/Fixtures/queries/regression/qryRegressionDesignViewParameters.sql) |
| Query parameters, Design View — typed (Boolean/DateTime/Currency/Double) + unbracketed name | [regression/qryRegressionDesignViewParameterTypes.sql](../Testing/Fixtures/queries/regression/qryRegressionDesignViewParameterTypes.sql) |
| Query parameters, Design View — with INNER JOIN + ORDER BY (`Begin Parameters` before `Begin Joins`) | [regression/qryRegressionDesignViewParametersJoinOrderBy.sql](../Testing/Fixtures/queries/regression/qryRegressionDesignViewParametersJoinOrderBy.sql) |
| Query parameters, Design View — with GROUP BY (`Begin Parameters` before `Begin Groups`) | [regression/qryRegressionDesignViewParametersGroupBy.sql](../Testing/Fixtures/queries/regression/qryRegressionDesignViewParametersGroupBy.sql) |
| Query parameters, Design View — with `TOP n` (`Option`/`RowCount` header scalars) | [regression/qryRegressionDesignViewParametersTopN.sql](../Testing/Fixtures/queries/regression/qryRegressionDesignViewParametersTopN.sql) |
| Query parameters, Design View — UPDATE action query (`Operation =4`) | [regression/qryRegressionDesignViewParametersUpdate.sql](../Testing/Fixtures/queries/regression/qryRegressionDesignViewParametersUpdate.sql) |
| Query parameters on a crosstab with fixed `PIVOT` headings (Design View) | [regression/qryRegressionParametersCrosstabFixedPivot.sql](../Testing/Fixtures/queries/regression/qryRegressionParametersCrosstabFixedPivot.sql) |
| INSERT INTO ... SELECT (Append)             | [append/qryAppendCars.sql](../Testing/Fixtures/queries/append/qryAppendCars.sql)                                         |
| Scalar append without source table          | [regression/qryRegressionScalarAppendNoTable.sql](../Testing/Fixtures/queries/regression/qryRegressionScalarAppendNoTable.sql) |
| UPDATE                                      | [update/qryUpdateCarsPrice.sql](../Testing/Fixtures/queries/update/qryUpdateCarsPrice.sql)                               |
| UPDATE DISTINCTROW                          | [regression/qryRegressionUpdateDistinctRow.sql](../Testing/Fixtures/queries/regression/qryRegressionUpdateDistinctRow.sql) |
| DELETE                                      | [delete/qryDeleteUnusedCurrencies.sql](../Testing/Fixtures/queries/delete/qryDeleteUnusedCurrencies.sql)                 |
| DELETE DISTINCTROW                          | [regression/qryRegressionDeleteDistinctRow.sql](../Testing/Fixtures/queries/regression/qryRegressionDeleteDistinctRow.sql) |
| TRANSFORM (Crosstab, Design View — two row headings + `ORDER BY`) | [crosstab/qryCarsCrosstab.sql](../Testing/Fixtures/queries/crosstab/qryCarsCrosstab.sql)                                 |
| UNION                                       | [union/qryUnionMakers.sql](../Testing/Fixtures/queries/union/qryUnionMakers.sql)                                         |
| UNION with global ORDER BY                  | [regression/qryRegressionUnionOrderBy.sql](../Testing/Fixtures/queries/regression/qryRegressionUnionOrderBy.sql)         |
| Data Definition (DDL)                       | [ddl/qryCreateTempTable.sql](../Testing/Fixtures/queries/ddl/qryCreateTempTable.sql)                                     |
| MSysQueries / MSysObjects introspection     | [select/qryMSysQueries.sql](../Testing/Fixtures/queries/select/qryMSysQueries.sql)                                       |

## 5. Known gaps — what we do not yet handle

Each row below is a query shape documented in the upstream Riddington
articles or `MSysQueriesExamples` repo that has **no fixture in this
repo**. Behaviour through our import/export pipeline is therefore
**unverified**; the parser may produce correct output, may silently drop
information, or may fail loudly. Treat each row as an opportunity to
contribute a fixture (see the bug-as-fixture workflow in
[Testing/Fixtures/README.md](../Testing/Fixtures/README.md)).

| Shape                                              | Status / what would be needed                                                                                                  |
|----------------------------------------------------|--------------------------------------------------------------------------------------------------------------------------------|
| Query parameters beyond Long/Text (`Attribute 2`)  | `qryRegressionParameterizedCrosstab` pins Text via the SQL-memo path; `qryRegressionDesignViewParameters` pins Long + Text, `qryRegressionDesignViewParameterTypes` pins Boolean, DateTime, Currency + Double (plus an unbracketed parameter name), and `qryRegressionDesignViewParametersJoinOrderBy` pins Long + Short (unbracketed) alongside an INNER JOIN and ORDER BY \u2014 all through the Design View `Begin Parameters` block. `ParameterFlagFromType` maps the remaining DAO flags Riddington documents (Byte, Single, OLE, Memo, GUID, BigInt), but those are not yet exercised by a round-trip fixture; add fixtures for them if observed in the wild. |
| `WITH OWNERACCESS OPTION` (Attribute 3 Flag = 4)   | **Covered** by [regression/qryRegressionOwnerAccess.sql](../Testing/Fixtures/queries/regression/qryRegressionOwnerAccess.sql) and [regression/qryRegressionOwnerAccessLiteral.sql](../Testing/Fixtures/queries/regression/qryRegressionOwnerAccessLiteral.sql), which repeats the phrase inside a criterion so the clause scan cannot be satisfied by a string literal. |
| Multi-value field (MVF) references                 | No fixture. Riddington Part 1 § 21. Likely shows up in Attribute 12 Flag = 2.                                                  |
| Attachment field references                        | No fixture. Same Attribute 12 Flag = 2 family as MVF.                                                                          |
| Long-text version-history references               | No fixture. Attribute 12 Flag = 1. Likely out of scope (version history is an Access-managed feature).                         |
| TEMP queries (`MSysObjects.Flags = 3`)             | Intentionally not exported. Access auto-creates these (`~sq_*` names) for form/report record sources; they're regenerated on demand. The `clsDbQuery.GetAllFromDB` enumerator filters them out. |
| Deleted-query tombstones (`~TMPCLP*`)              | Intentionally not exported. Access marks recently-deleted queries this way; they're permanently removed on compact.            |
| Pass-through queries                               | Covered by `passthrough/qryPassThroughNoConnect`, `qryPassThroughReturnsRecords` (Attribute 1 Flag 8), and `qryPassThroughNoRecords` (Flag 10 / `ReturnsRecords=false`, issue #724). SQL is the verbatim Attribute 1 `Expression`; connect is Attribute 1 `Name1` (or Attribute 4 when present). |
| Scalar `SELECT 1 ... AS X` subqueries in projection | No fixture. Riddington Part 1 § 27 example uses `Exists (SELECT 1 ...)` inside a DELETE; only the outer DELETE shape is currently exercised. |
| `INSERT INTO ... VALUES (...)` (literal append)    | No fixture. Differs structurally from `INSERT INTO ... SELECT` (uses Attribute 6 Flag = -32768 for VALUES literals).           |
| Non-equi joins (`A.x > B.y`)                       | **Covered** by [regression/qryRegressionNonEquiJoin.sql](../Testing/Fixtures/queries/regression/qryRegressionNonEquiJoin.sql) (inside a compound `ON`, with a `.qdef` baseline). Access cannot *display* these in Design View, but it does store them as Attribute 7 rows and `LoadFromText` accepts them. `ExtractTableFromOnSide` keys off `=`, so both sides come back empty and the pair is taken from the parent join. |
| Top-level `OR` in a compound `ON`                  | No fixture. `HasTopLevelBoolean` returns True for `OR`, so `RequiresDesignView` is set and Design View is forced — but `EmitDesignViewQdef` splits on `" AND "` only, so the whole `OR` expression lands in a single join row with the pair taken from the first `=`. Whether Access accepts and round-trips that is unverified. |
| Post-import validation of the stored query         | None. Import treats a `LoadFromText` success as success, and Access accepts structurally invalid `Joins` rows silently (see § 6). Reading `QueryDefs(name).SQL` after import would surface error 3080 / 3082 corruption at merge time instead of at first execution. |
| Function calls in ON-clause operands (`Left(a.x,3)=b.y`) | **Covered.** `ExtractTableFromOnSide` returns empty for expression operands; `ResolveConditionJoinTables` validates against `InputTables` and falls back via qualifier scan / parent join. Pinned by [regression/qryRegressionFunctionInOnClause.sql](../Testing/Fixtures/queries/regression/qryRegressionFunctionInOnClause.sql). See § 6. |
| External-database sources (`FROM ... IN '...'`)    | **Covered** by [select/qrySelectSourceDatabase.sql](../Testing/Fixtures/queries/select/qrySelectSourceDatabase.sql). Attribute 4 carries the path (`Name1`) or connect string (`Expression`); exports before the `Queries = 1` exporter revision dropped it. A connect-string source has unit coverage only. |
| Crosstab in Design View (`Operation =6` + layout)  | **Covered.** `EmitCrosstabOutputColumns` supplies the Attribute 6 `GroupLevel` role markers and the matching `Groups` rows, so a crosstab carrying a `DesignLayout` keeps its designer grid. Pinned by [crosstab/qryCarsCrosstab.sql](../Testing/Fixtures/queries/crosstab/qryCarsCrosstab.sql) (two row headings plus `ORDER BY`) and [regression/qryRegressionParametersCrosstabFixedPivot.sql](../Testing/Fixtures/queries/regression/qryRegressionParametersCrosstabFixedPivot.sql) (parameterized, fixed heading list), with unit coverage in `clsTestQueryComposerCrosstab`. |

When adding a fixture for any of the above, follow the contribution
workflow in [Testing/Fixtures/README.md § Bug-as-fixture](../Testing/Fixtures/README.md).
If the new fixture exposes a parser bug, fix it in `clsQueryComposer`
under the protection of the new fixture; if it exposes an
`Application.LoadFromText` quirk, document it in § 6 below.

## 6. Findings unique to our pipeline

Findings below were discovered through running the round-trip harness
and are **not** in the upstream Riddington documentation. They are
specific to this add-in's use of `Application.LoadFromText` and
`Application.SaveAsText` for object I/O.

### Literal tabs in SQL View qdefs must use the octal `\011` escape

**Symptom.** A pass-through query whose SQL uses leading tabs loses those tabs
after build, while leading spaces survive. The query still runs, but the next
export reports every affected line as changed.

**Cause.** Pass-through queries are imported through a SQL View qdef because
Access cannot represent them in Design View. A literal tab inside the generated
`dbMemo "SQL"` value is consumed by `Application.LoadFromText` as qdef
whitespace rather than stored as part of the memo. SQL formatting is not
involved: pass-through SQL deliberately bypasses `clsSqlFormatter`.

**Implementation.** `EscapeQdefString` serializes a tab as the qdef octal escape
`\011`, alongside `EmitDbMemoSql`'s existing `\015`/`\012` CR/LF escapes.
`SafeBreak` recognizes all three four-character escapes so a wrapped quoted
segment cannot split one. This is an import-only fix; the authoritative `.sql`
file remains byte-for-byte unchanged.

**Pinned by:**
[`regression/qryRegressionPassThroughTabs.sql`](../Testing/Fixtures/queries/regression/qryRegressionPassThroughTabs.sql)
with sibling `.json` / `.qdef` / `.notes.md`
([issue #786](https://github.com/joyfullservice/msaccess-vcs-addin/issues/786)).

### LoadFromText / SaveAsText asymmetry for multi-condition `ON`

**Symptom.** A query with a multi-condition `ON` clause —
`JOIN tblB ON (tblA.x = tblB.x) AND (tblA.y = tblB.y)` — that Access
itself displays in either view, when emitted as a SQL View qdef
(`dbMemo "SQL" = "..."`), is **rejected by `Application.LoadFromText`**
even though `Application.SaveAsText` will happily produce the same text.

**Empirical evidence.**

1. Created the query in Access via Design View; saved.
2. `Application.SaveAsText` produced a SQL View qdef
   (`dbMemo "SQL" = "..."`) — Access stored the query in SQL View.
3. Re-running `Application.LoadFromText` on that exact same file failed
   with `Error 2128 — Version Control System encountered errors while
   importing`.
4. Generating a Design View qdef from the same SQL (with structured
   `Joins` rows, one per ON sub-condition) loaded successfully.

**Implication.** The composer cannot rely on Access's own SQL View
representation. For multi-condition `ON` it must emit Design View qdef
format regardless of whether the source query had `LvExtra` populated.

**Implementation.** `clsQueryComposer.HasTopLevelBoolean` (line 2263)
detects `AND` / `OR` at the top level of an ON expression after stripping
outer parentheses. When it returns `True` for any join expression,
`m_blnRequiresDesignView` is set, exposed via the `RequiresDesignView`
property (line 559), and consumed by the arbitration rule in
`clsDbQuery.ImportNewFormat` (see § 3).

**Pinned by:** [regression/qryRegressionMultiCondJoin.sql](../Testing/Fixtures/queries/regression/qryRegressionMultiCondJoin.sql)
+ sibling `.notes.md`.

### Function-call operands in compound `ON` corrupt Design View join rows

**Symptom.** A multi-condition `ON` with a function on one side of an
equality — e.g. `prior.OrderDate = DateAdd('yyyy', -1, cur.OrderDate)` —
imported without error, then failed at runtime with DAO error 3080
("Joined table 'DateAdd('yyyy', -1, cur' not listed in FROM clause").

**Cause.** Two compounding gaps:

1. `ExtractTableFromOnSide` was not expression-aware. For the right side
   of that condition it stripped the trailing `)`, found the first
   qualifying dot, and returned the prefix `DateAdd('yyyy', -1, cur` as
   the table name.
2. The per-condition emit loop in `EmitDesignViewQdef` fell back to the
   parent join's tables only when extraction returned *empty*. A
   non-empty garbage token bypassed the fallback and was written as
   `RightTable`. `LoadFromText` accepted it silently.

Multi-condition `ON` forces Design View (`RequiresDesignView`), so the
SQL View path — which would have stored the SQL verbatim — was never
taken. `IsDesignerCompatible` does not gate function-call operands.

**Fix.** `ExtractTableFromOnSide` returns empty unless the side is a
single bare or qualified identifier. `ResolveConditionJoinTables` then
ranks whole candidate pairs by whether they *cover* the condition — every
`InputTables` ref named in the condition must equal the pair's left or
right value, the same invariant the round-trip harness checks:

1. Per-condition extraction, when both sides resolve to known refs. This
   ordering preserves the cross-table `ON` fix below, where a condition's
   own pair must win over the parent join's.
2. The parent join's pair. This covers single-table predicates
   (`tblB.ID > 0`) and non-equi conditions (`A.x > B.y`), neither of
   which yields an extractable name, and keeps them on the parent's
   orientation.
3. Extraction plus a ref named in the condition, normalized to parent
   orientation when it is merely a swap, because outer-join `Flag` values
   (2 = LEFT, 3 = RIGHT) are orientation-sensitive.

Resolving each side independently instead is not sufficient: it cannot
distinguish "this side is unknown" from "this condition names only one
table", and collapses single-table predicates to
`LeftTable = RightTable`.

**Pinned by:** [regression/qryRegressionFunctionInOnClause.sql](../Testing/Fixtures/queries/regression/qryRegressionFunctionInOnClause.sql)
+ sibling `.notes.md` / `.qdef`.

### `TOP N PERCENT` lives in SQL View in Access

**Symptom.** When the importer attempted to emit a Design View qdef for a
`TOP N PERCENT` query that lacked `DesignLayout` in its `.json`,
`Application.LoadFromText` returned `Resource failure`.

**Cause.** Access itself stores `TOP N PERCENT` queries in SQL View
(`MSysObjects.LvExtra IS NULL`, `Application.SaveAsText` emits
`dbMemo "SQL" = "..."`). The composer was previously generating a Design
View qdef whenever `IsDesignerCompatible` returned `True`, regardless of
whether the original was actually Design View. For `TOP N PERCENT`,
Access's own Design View qdef format apparently can't represent the
`PERCENT` flag in the way `LoadFromText` expects, hence the failure.

**Implication.** `IsDesignerCompatible` is necessary but not sufficient
for Design View import. Absence of `DesignLayout` in the `.json` is
authoritative for SQL View intent.

**Implementation.** The arbitration rule in § 3 — Design View only when
`(Not dLayout Is Nothing) Or RequiresDesignView` — is what fixes this.
`TOP N PERCENT` queries with no `DesignLayout` and no multi-cond `ON`
correctly fall through to SQL View, which `LoadFromText` accepts.

**Pinned by:** [regression/qryRegressionTopPercent.sql](../Testing/Fixtures/queries/regression/qryRegressionTopPercent.sql)
+ sibling `.notes.md`.

### Derived tables in `FROM` live in MSysQueries `Expression`, not `Name1`

**Symptom.** A query whose `FROM` clause contains a derived table
(subquery), e.g. `FROM (SELECT ... FROM ...) AS [%$##@_Alias]`, exported
through the v5 pipeline lost the entire subquery. The emitted `.sql`
collapsed to `FROM   AS % $ ##@_Alias;` (empty table reference, alias
also corrupted by the formatter).

**Cause.** Two compounding bugs in `clsQueryComposer.ReconstructSQL` /
`BuildFromClause` (line 657):

1. **Wrong field read.** Access stores derived tables in MSysQueries with
   `Attribute = 5`, `Name1 = NULL`, `Name2 = <alias>`,
   `Expression = <inner SELECT>`. The composer read `Name1` as the table
   name and ignored `Expression` (which is only consumed by the UNION
   branch). With `Name1` empty the FROM emitter produced no table
   reference at all.
2. **Alias bracketing too narrow.** `BracketIfNeeded` only bracketed
   names containing spaces or matching the reserved-word list. The
   `%$##@_Alias` placeholder has neither, so it passed through
   unbracketed and `clsSqlFormatter` then tokenized `%`, `$`, `#`, `@`
   as separate operators -- producing `% $ ##@_Alias` in the output.

**How Access generates the `%$##@_Alias` placeholder.** When the query
designer wraps an unnamed subquery in the FROM clause, Access auto-names
it `%$##@_Alias`. User-written SQL with a named subquery
(`FROM (SELECT ...) AS sub`) hits the same code path with `Name2 = "sub"`
instead. The placeholder is not the bug -- it's the most common shape
to trip it.

**Fix.** A new helper `FormatInputTableName` in `clsQueryComposer`
detects the empty-`Name1`/non-empty-`Expression` case and emits
`(<expression>)` so the FROM clause reads `(SELECT ...) AS [<alias>]`.
`BracketIfNeeded` was extended via `HasNonIdentChars` to bracket any
identifier containing characters outside `[A-Za-z0-9_]`, and to pass
already-parenthesized expressions (derived-table subqueries) through
unchanged.

**Why `IsDesignerCompatible` is still the right gate.** `HasSubqueries`
returns True when any FROM operand is a derived table, so the importer
continues to emit SQL View qdef (`dbMemo "SQL"`) for these. Each operand
is classified in `AddInputTable` while it still carries its brackets
(`IsDerivedTableOperand`): a single bracketed identifier such as
`[Funds (Clients)]` is a name, whatever it contains; any other operand
is a derived table when its name contains `(` or `SELECT `. Checking the
stored (unbracketed) names instead, as the first version did, sent every
query on a table with parentheses in its name to SQL View and dropped its
`DesignLayout` without a warning
([regression/qryRegressionBracketedParenName](../Testing/Fixtures/queries/regression/qryRegressionBracketedParenName.sql)). Access's `LoadFromText`
accepts SQL View qdefs containing FROM-clause subqueries (verified by
the harness); the legacy 4.x `.bas` shape that triggered the original
user report --
`InputTables.Name = "<entire SELECT>"` / `Alias = "%$##@_Alias"` -- is
specific to `Application.SaveAsText`'s Design View qdef format and is
the asymmetry the new pipeline was already designed to sidestep.

**Pinned by:** [regression/qryRegressionFromSubquery.sql](../Testing/Fixtures/queries/regression/qryRegressionFromSubquery.sql)
+ sibling `.notes.md`.

### Design View layout cannot be restored for non-designer-compatible queries

**Symptom.** After a full build from source, queries that were imported
via SQL View qdef (`dbMemo "SQL"`) — e.g. FROM-clause subqueries, UNION,
DDL, pass-through — have `MSysObjects.LvExtra IS NULL`. The user must
manually switch to Design View (for shapes that support it) to get
a layout; this layout is Access's auto-default, not the original.

**Why the original layout cannot be programmatically restored.**
Three approaches were tested (April 2026); all fail:

1. **Direct DAO write to `MSysObjects.LvExtra`** — `DAO.Recordset.Edit`
   returns error 3027 ("Cannot update. Database or object is read-only")
   even with `dbOpenDynaset`.
2. **ADO write after `GRANT UPDATE ON MSysObjects TO Admin`** — the
   `GRANT` succeeds but the subsequent `ADODB.Recordset.Update` returns
   error −2147217911 (same "read-only" message). The ACE engine
   hardcodes `MSysObjects` write protection at a level below the
   Jet security model.
3. **`DoCmd.OpenQuery acViewDesign` + `DoCmd.Close acSaveYes`** — this
   *does* populate `LvExtra` (verified: 636 bytes for a 2-table
   derived-table query), but only when Access dirties the query during
   the save. For queries whose output columns lack explicit `AS` aliases,
   Access auto-renames them to `Expr1, Expr2, …`, which breaks
   downstream consumers. The original SQL can be restored afterward via
   `qdef.SQL = originalSQL` (LvExtra survives the SQL setter), but the
   layout written is always Access's auto-default (one table box at
   position 72,18), not the original coordinates from the `.json`
   companion. For queries that already have explicit aliases, Access
   does not dirty the query, so LvExtra stays NULL.

**Why this is accepted as a known limitation.** The purpose of
preserving `DesignLayout` in the `.json` companion is to restore the
*user's* layout — table positions, window size, designer pane scroll.
Since none of the available write paths can place arbitrary coordinates
into `LvExtra`, auto-generating a default layout provides no value over
the user simply switching from SQL View to Design View manually (which
produces the same default layout in one click). Adding automated
complexity for a result the user can trivially achieve themselves is not
justified.

**What the user sees.** After rebuilding a database that contained a
FROM-subquery query originally saved in Design View:

- The query opens in SQL View (because `LvExtra` is NULL).
- The SQL is correct and fully functional.
- The user can switch to Design View at any time; Access generates a
  fresh default layout.
- Re-exporting captures the new layout in `DesignLayout`, which will
  differ from the original (source-control diff on first re-export,
  then stable).

### `ForceImportOriginalQuerySQL` is legacy-only

**Status.** The `ForceImportOriginalQuerySQL` option in `clsOptions`
(default `False`) is consulted **only** by
`clsDbQuery.ImportLegacyFormat` for legacy `.qdef` / `.bas` source
files. The new `.sql` / `.json` pipeline (`ImportNewFormat`) does
**not** read it.

**Why it was originally added.** Some rare query shapes can be exported
natively by `Application.SaveAsText` but cannot be re-imported by
`Application.LoadFromText`. The option lets the importer fall back to
setting `QueryDefs(name).SQL` directly from a sidecar `.sql` file,
losing visual designer state but recovering an unusable `.qdef`.

**Why it stays in place.** It remains a safety net for users on the
legacy path. **No deprecation plan.** When the same kind of
asymmetry was discovered in the new pipeline (multi-condition `ON`,
above), we addressed it structurally with `RequiresDesignView` rather
than by reusing the option, because the new pipeline can choose its
qdef shape rather than being handed a pre-baked one.

**Implementation.** `clsDbQuery.ImportLegacyFormat` (handles `.qdef` /
`.bas`); `clsOptions.ForceImportOriginalQuerySQL`. The user-facing
description of the option is at
[Wiki/Options.md](../Wiki/Options.md).

### Cross-table `ON` condition requires per-condition `LeftTable`/`RightTable` in Design View qdef

**Symptom.** A query with a compound `ON` clause whose individual
conditions reference different table pairs — e.g.
`ON (A.x = B.x) AND (A.x = C.x)` — imports successfully via
`Application.LoadFromText` but fails at execution time with DAO error
3082 ("JOIN operation refers to a field that is not in one of the joined
tables"). The error occurs when one of the referenced tables also
appears inside a saved subquery referenced in another condition of the
same compound `ON`.

**Root cause.** Access stores each compound `ON` condition as a
separate Attribute 7 row in `MSysQueries`, each with its own
`Name1`/`Name2` (the specific table pair for that condition). When the
VCS emitter generated a Design View `.qdef`, it reused the parent
join's `LeftTable`/`RightTable` for all split conditions. For the
second condition (`A.x = C.x`), the emitted `RightTable` was `B`
(the parent join's right table) instead of `C`.

`Application.LoadFromText` accepted the `.qdef` without error, but the
internal `MSysQueries` storage then had `Name2 = B` for a condition
referencing `C`. When Access compiled the query at execution time, it
looked for `C.x` within the scope of table `B` — and when `B` is a
saved query that itself references a table sharing columns with `C`,
the engine's scope resolution produced the ambiguity that triggers
error 3082.

**Empirical evidence.**

1. Exported a production query with `SaveAsText` — the native `.qdef`
   had per-condition `LeftTable`/`RightTable` (correct).
2. The VCS emitter produced a `.qdef` with the parent join's
   `RightTable` on all conditions (incorrect).
3. `LoadFromText` on the VCS-emitted `.qdef` succeeded (no error).
4. Executing the reimported query failed with error 3082.
5. Manually correcting the `RightTable` to match the condition's
   actual table pair, then re-importing, produced a query that
   executed correctly with the expected row count.

**Implication.** Unlike the multi-condition `ON` `LoadFromText`
asymmetry (above), this bug was in the VCS emitter, not in Access.
`LoadFromText` accepts the wrong `LeftTable`/`RightTable` silently —
the error manifests only at query execution, making it hard to
diagnose.

**Implementation.** `clsQueryComposer.EmitDesignViewQdef` resolves each
split condition through `ResolveConditionJoinTables`, which prefers the
condition's own extracted pair whenever both sides resolve to known
`InputTables` refs — which is what this finding requires — and only then
considers the parent pair. (The earlier empty-only fallback was
insufficient for function-call operands; see the finding above.)

**Pinned by:** [regression/qryRegressionCrossTableOn.sql](../Testing/Fixtures/queries/regression/qryRegressionCrossTableOn.sql)
\+ sibling `.notes.md`.

### Reserved-word aliases: what Access brackets, and error 3141

**Storage.** `MSysQueries` stores an Attribute 6 alias (`Name1`) without brackets,
whether the query was saved in SQL View or in the designer. Access adds brackets
when it writes `QueryDefs.SQL`, so the builder has to know which words to bracket.

**Not the published list.** Access brackets aliases with its own word list, which
differs from Microsoft's published reserved-word list: `Name` is published but stays
bare (`AS Name`), while `Option`, `First`, `Second` and `To` are bracketed. A bare
`AS Option` is a real error, not a style difference: `SELECT 1 AS Option` fails with
error 3141 (reserved word or misspelled argument), so a `.sql` written that way cannot
be pasted or imported through SQL View. `First`, `Second` and `To` parse bare; bracketing them is fidelity.

**How the list was sourced.** Candidates were the published Access and SQL-92
reserved words plus the earlier hand-picked list. Each was loaded as a Design View
alias in a scratch database (following "Capturing native `.qdef` ground truth" in
§ 3) and read back through `QueryDefs.SQL`, and each was tried as a bare alias. The
result is the words the designer brackets plus `EQV`, `IMP`, `MOD` and `XOR`, which
the engine rejects as table aliases: 296 words in `clsSqlSyntax`
(`DESIGNER_RESERVED_WORDS`), used from export format 5.2.0. `Name`, `Parameter` and
`Yes` are not on it. Earlier formats keep the hand-picked list, and a change to the
5.2.0 list needs a new format version.

**Pinned by:** [regression/qryRegressionReservedAliasDesignView.sql](../Testing/Fixtures/queries/regression/qryRegressionReservedAliasDesignView.sql)
(the builder path) and `qryRegressionReservedAlias` (SQL View text).

### Access writes tables outside every join first

**Observation.** When some input tables are not in any join, `QueryDefs.SQL` lists
them first, in stored Attribute 5 order, followed by the join groups without a
wrapping pair: `FROM X, A INNER JOIN (B INNER JOIN C ON ...) ON ...`. This holds for
SELECT and for UPDATE (`UPDATE X, A INNER JOIN B ON ... SET ...`). Earlier export
formats wrote `(A INNER JOIN ...), X`: valid, with the same rows, but different text.

**Implementation.** `clsQueryComposer.BuildJoinForestSql` matches Access from export
format 5.2.0. `DecomposeSQL` reads both orders.

**Pinned by:** [regression/qryRegressionDisconnectedNestedJoinDesignView.sql](../Testing/Fixtures/queries/regression/qryRegressionDisconnectedNestedJoinDesignView.sql),
[regression/qryRegressionUpdateCartesianDesignView.sql](../Testing/Fixtures/queries/regression/qryRegressionUpdateCartesianDesignView.sql),
and `qryRegressionDisconnectedComponents`.

### The designer rewrites stored WHERE and HAVING text

**Observation.** Saving a query through the designer, including one written in SQL
View and only opened in Design View, regenerates its Attribute 8 and 10 text. Each
criterion is wrapped around its field and again around the comparison, and the
whole condition is wrapped once more: `WHERE t.a = 1 AND t.b = 2` is stored as
`WHERE (((t.a)=1) AND ((t.b)=2))`. The logic does not change, but the `.sql` diff
does.

**Implementation.** From export format 5.2.0, `clsSqlCanonicalizer` removes a pair that
wraps a whole WHERE or HAVING condition and a pair around a single value (a name,
`Forms!` reference, bracketed parameter, string, `#date#`, or unsigned number). The
example exports as `WHERE (t.a=1) AND (t.b=2)`, and a further designer save exports
the same way. It uses no operator precedence and never touches function
calls, `IN`/`EXISTS`/`ANY`/`ALL`/`SOME`, subqueries, FROM or ON. The designer form
`HAVING (((Count(t.b))>1))` exports as `HAVING (Count(t.b))>1`: the pair around a
function call is not a single value. If its rewrite would change any other token or
unbalance the parentheses, it keeps the builder's text and sets `DeclineReason`.

**Not canonicalized: the designer also restructures criteria.** A designer save of a
query written in SQL View puts the criteria in grid-column order, distributes AND over
OR (`(A OR B) AND C` is stored as `(A AND C) OR (C AND B)`), and merges criteria on
one field into one cell joined by a lowercase `And`. The logic is the same, but these
changes reach the `.sql`; only the parentheses are removed. Undoing them would mean
choosing a canonical order and factoring boolean expressions, which is a rewrite of
the query rather than a spelling fix, so the export follows what Access stores.

### A compound `ON` does not always parse as Access writes it

**Observation.** SQL View reads each top-level AND term of an ON as one join
condition, and each term must name one table from each side of the join. Measured
with `CreateQueryDef` on synthetic joins:

| ON spelling | INNER JOIN | LEFT JOIN |
|---|---|---|
| `(a.x = b.x) AND (b.y > 0)` | 3296 | 3296 |
| `((a.x = b.x) AND (b.y > 0))` | parses | parses |
| `(a.x = b.x) AND (a.y = b.y)`, either spelling | parses | parses |
| `(a.x = c.x) AND (b.y = c.y)`, with `a` and `b` joined on the left | parses | 3296 |
| `((a.x = c.x) AND (b.y = c.y))` | 3296 | 3296 |
| `((a.x = c.x) AND (c.z > 0)) AND (b.y = c.y)` | parses | 3296 |

`QueryDefs.SQL` writes every compound ON as a flat `(cond) AND (cond)`, so a
condition naming one table (a column compared to a constant) fails with error 3296
("Join expression not supported"). The query itself is valid and runs, because Access
reads the stored rows, not the text. An outer join whose ON names two tables from one
side fails in every spelling. A bare `SELECT;` (a stored query with no output columns)
fails with error 3141.

**Implementation.** From export format 5.2.0, `ConsolidateJoins` encloses the
conditions on each table pair (one Attribute 7 row each) as one term and joins
conditions on other pairs as separate terms, matching the rows above that parse.
Wrapping the whole ON instead breaks the cross-pair rows. Import descends into enclosed
AND groups (`AndConditionLeaves`), so the qdef still gets one join row per condition.
The round-trip paste check tolerates a fixture only when Access's own `QueryDefs.SQL`
for it fails to parse too; that leaves `qryRegressionMultiCondJoin` (an outer join with
a cross-pair ON) and `qryNoTable`.

### `INSERT INTO t IN '<path>' (a, b)` is rejected

**Observation.** Access parses an external append target only with the column list
before `IN`: `INSERT INTO t (a, b) IN '<path>' SELECT ...`. A target reached through
a connect string (`IN '' [ODBC;...]`) leaves `Name2` empty and keeps the connect
string in Attribute 1 `Expression`.

**Implementation.** Exports before the `Queries = 1` exporter revision wrote
`INSERT INTO t IN '<path>' (a, b)`, which Access rejects, and dropped a connect-string
target entirely. The composer now writes the clause after the column list, including
`IN '' [<connect>]`. An external target imports in SQL View, which hands the text to
Access unchanged, so `ParseInsertQuery` rewrites the legacy order
(`ReorderLegacyExternalAppend`) before import. Pinned by
[append/qryAppendExternalTarget.sql](../Testing/Fixtures/queries/append/qryAppendExternalTarget.sql).

### UPDATE SET targets

**Observation.** Attribute 6 `Name2` holds the SET target exactly as the save wrote
it. A query saved in SQL View stores it unbracketed (`Order Lines.Unit Cost`), so
writing `Name2` back verbatim gives SQL that does not parse (#840). A query saved in
Design View stores the designer's form (`[Order Lines].[Unit Cost]`,
`[Order Lines].Month`). Measured with `CreateQueryDef`:

- A qualified target parses with any reserved word as its field name.
- As an unqualified target, 84 words fail, `Level` and `Value` among them. That list
  differs from both alias lists in `IsAccessReservedWord`.
- An unqualified target comes only from SQL View, where Access stores it unbracketed.
- No table or field name can contain a period, local or linked, so the first period
  outside brackets always separates table from field.

To capture the Design View form, a probe that opens the query in the designer must
`DoCmd.Save` it before closing. Closing without saving leaves the SQL View rows in
place.

**Implementation.** `clsSqlSyntax.FormatSetTarget` writes both stored forms the way
the designer does: each part keeps its brackets, and gains them only for characters
outside `[A-Za-z0-9_]`. An unqualified target is also bracketed for a word on
`SET_TARGET_RESERVED_WORDS`, on top of `BracketIfNeeded`'s own list, so no bracket an
older export wrote is dropped. Import stores a qualified target in the designer's
form. This ships under the `Queries = 1` exporter revision rather than a format
version, because the old output did not parse. Pinned by
[update/qryUpdateSpacedTargetSqlView.sql](../Testing/Fixtures/queries/update/qryUpdateSpacedTargetSqlView.sql)
and [update/qryUpdateSpacedTargetDesign.sql](../Testing/Fixtures/queries/update/qryUpdateSpacedTargetDesign.sql).

### Column lookup properties can stay in name order

**Observation.** On a table field, Access's designer resets any lookup property
(`ColumnCount`, `ColumnWidths`, `BoundColumn`, and so on) that was created before
`DisplayControl` (#691). Query columns do not behave this way. A query column whose
lookup properties were created in name order, which puts `BoundColumn`,
`ColumnCount` and `ColumnWidths` ahead of `DisplayControl`, kept every value through
a Design View save, a round trip through SQL View, and hand edits on the column's
Lookup tab. Measured on Access 16.0.20625 (64-bit), through DAO and through export
and import, with a table in the same order losing its values in the same session.

**Implementation.** The `.json` `Columns` block lists each column's properties by
name, and `EmitColumnBlock` writes them to `LoadFromText` in that order. Do not add
`GetFieldPropertyApplyOrder` to this path without a measurement that shows a query
losing a value. See DECISIONS.md 2026-12-01.

## 7. References

**External:**

- [Colin Riddington — Explaining Queries Part 1](https://www.isladogs.co.uk/explaining-queries/index.html)
- [Colin Riddington — Explaining Queries Part 2 (Design vs SQL view)](https://www.isladogs.co.uk/explaining-queries-2/index.html)
- `MSysQueriesExamples` companion repo — worked-example queries, live
  test database, April 2026 binary-format addendum.
- [Access Database Engine — Recover Deleted Database Objects](https://www.isladogs.co.uk/recover-deleted-objects/) (referenced from Riddington Part 1 § 29).

**In this repo:**

- [DECISIONS.md](../DECISIONS.md) — entries tagged with `clsQueryComposer`
  or `clsDbQuery` carry the rationale behind every choice this doc
  describes. Notable: `2026-04-14 — SQL reconstruction fidelity`,
  `2026-04-14 — Round-trip import with Design View / SQL View fallback`,
  `2026-04-14 — Column metadata and property serialization strategy`,
  `2026-04-20 — Wrap query composer pipeline in CatchAny error handling`,
  `2026-04-10 — Deterministic query export with performance optimization`.
- [Testing/Fixtures/README.md](../Testing/Fixtures/README.md) — the
  round-trip harness contract and the bug-as-fixture contribution workflow.
- [Testing/Fixtures/queries/](../Testing/Fixtures/queries/) — the fixture
  corpus referenced from § 4. Each `regression/*.notes.md` carries
  shape-specific context for the fixture next to it.
- [Version Control.accda.src/AGENTS.md § Query Files](../Version%20Control.accda.src/AGENTS.md) —
  user-facing description of the `.sql` / `.json` source format and the
  "Before changing the query parser" pointer.
- [Version Control.accda.src/modules/Utility/clsQueryComposer.cls](../Version%20Control.accda.src/modules/Utility/clsQueryComposer.cls)
  — the composer; key entry points are `DecomposeSQL`, `GenerateQdef`,
  `IsDesignerCompatible`, `RequiresDesignView`, `HasTopLevelBoolean`.
- [Version Control.accda.src/modules/Components/clsDbQuery.cls](../Version%20Control.accda.src/modules/Components/clsDbQuery.cls)
  — the component class; key entry points are `ExportNewFormat`,
  `ImportNewFormat`, `ImportLegacyFormat`.
- [Version Control.accda.src/modules/Utility/clsLvExtraParser.cls](../Version%20Control.accda.src/modules/Utility/clsLvExtraParser.cls)
  — the binary parser for the `MSysObjects.LvExtra` design-layout blob.
