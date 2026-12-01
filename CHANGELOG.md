# Changelog

## 0.7.74

**Navigation forms in the dependency graph.** Fork-only; no new tools (still
**71**). Builds on upstream v0.7.66, which made navigation buttons visible to
the control parser.

### Added

- **`navigation-target` edges**: a NavigationButton links to the form (or
  report) named in its `NavigationTargetName`, with the button in
  `meta.controlName`. A form opened only from a navigation form no longer
  looks like an orphan, and `impact` on it now lists the navigation form. A
  target that doesn't exist is reported by `broken` as a `MissingReference`.
- `Forms!frm!ctl` references in a button's `NavigationWhereClause` become
  `form-reference` edges.

## 0.7.73

Merges upstream unmateria **v0.7.66** (navigation forms, MIT license) into
this graph-enabled fork. No new tools (still **71**). The dependency graph is
untouched.

### Fixed

- **Navigation buttons are no longer invisible** (upstream v0.7.66).
  `NavigationControl` is now a container, so its `NavigationButton`s appear in
  `access_list_controls`, `access_get_control` and the lint, each with
  `parent=<navigation control>`.
- `access_find_usages` and `access_search_controls` search
  `NavigationTargetName` and `NavigationWhereClause`.
- `access_create_control` / `access_manage_tab_order` report the right
  `type_name` for navigation controls/buttons and web browsers (COM's
  `AcControlType` numbering diverges from SaveAsText above 123).

### Added

- `access_tips('controls')` explains how to build a navigation form.
- MIT `LICENSE` file (upstream, issue #43).

## 0.7.72

Merges upstream unmateria **v0.7.65** (Access session lifecycle, PR #42 by
Juanjo Luna) into this graph-enabled fork. No new tools (still **71**). The
dependency graph is untouched; it only uses `_Session.connect` and
`_Session._app`, which did not change.

### Changed

- **The MCP no longer closes your own database or quits your own Access**
  (upstream v0.7.65). A user-owned database found open in an attached Access
  stays open when the session switches targets, creates a database, compiles
  or compacts; `access_close` disconnects from an attached instance instead
  of quitting it and now returns an accurate message.
- MCP-owned Access is shut down more reliably: child proxies are released,
  STA messages are pumped while the dialog watchdog runs, and only an
  MCP-owned process still alive after 10 s is force-terminated. A script that
  exits without `access_close` no longer leaves Access holding the file lock.
- Upstream tests: `tests/test_session_lifecycle.py` (mocked, no COM).

## 0.7.71

Merges upstream unmateria **v0.7.64** into this graph-enabled fork. No new
tools (still **71**: upstream's 69 + `access_graph` + `access_graph_query`).
The dependency graph is untouched.

### Fixed

- **`access_get_code` → `access_set_code` round trip works for forms and
  reports** (upstream v0.7.64, reported by Tom van Stiphout). Binary blocks
  (`RecSrcDt`, `GUID`, `NameMap`, `PrtMip`, `PrtDevMode`…) were restored after
  the sections block, where Access accepts only `End`, so every import failed.
  They are now collected per owner (form/report, each section and control) and
  restored right after the property they followed. Section and control GUIDs,
  previously dropped, survive the round trip.

### Added

- **`section` on `access_set_form_property` / `access_get_form_property`**
  (upstream v0.7.64): read or set a section's properties (number 0–8 or a name
  such as `Detail`, `FormHeader`, `PageHeader`), invoked through the raw
  IDispatch because pywin32 can't call `Form.Section(n)`.
- `tests/test_binary_sections.py` (upstream, 10 pure tests).

### Docs

- README: manual install now pins `mcp<2` and includes Pillow; Python 3.10+
  to match `requires-python` (upstream).
- Upstream note worth knowing: Access keeps a form's `NameMap` (Name
  AutoCorrect) only when the imported text has a valid `Checksum`, so any
  edited import drops it.

## 0.7.70

**Values that exist only at runtime, narrowed statically.** Fork-only; no new
tools (still **71**); `access_graph` gains `read_data`. On Northwind 2 the two
remaining dynamic references are now explained as "iterates every table"
(its ResetDates loop), with zero warnings.

### Added

- **One static evaluator (`_expr_values`)** behind every runtime name, so the
  sources chain — e.g. a TempVar assigned from a list box whose values come
  from a table.
- **Form controls as name sources**: `Me.lstReports`, `Me!cbo.Column(1)`,
  `Forms!frm!ctl`, or a bare control name in form code. A **Value List** row
  source resolves from the form design; captions in other columns are
  reported as `unmatched`, not as missing objects.
- **Loops over collections**: `For Each td In db.TableDefs … td.Name` (and
  QueryDefs / AllForms / AllReports / Forms / Containers, or
  `Set td = db.TableDefs(i)`) is recorded as `iterates: ["table"]`, and
  `impact` on any table explains it instead of a generic caveat.
- **`access_graph(read_data=true)`** (opt-in, default off): resolves names
  stored in table data — Table/Query row sources, `DLookup`-family calls,
  `rs!Field` on a known recordset — by reading that one column read-only
  (≤500 rows). Only values matching an existing object name are kept;
  anything else is **counted, never stored**. Refuses ODBC, SharePoint,
  Excel and text links, including through queries; linked Access back-ends
  are fine.
- Values assigned to a variable anywhere in the procedure are followed;
  `Nz`/`Trim`/`CStr` wrappers are looked through.
- **`ControlParseFailed`** warning: a form whose controls can't be read no
  longer silently loses its control bindings.

### Fixed

- A general-purpose string formatter (`StringFormat`) made one reference fan
  out to every SQL template in the application: templates are now read
  before a helper's return values, and a parameter/function with more than
  20 distinct values is treated as a helper, not a name source.
- Arguments containing nested calls with commas (`DLookup("F", "T", …)`) are
  captured whole.

## 0.7.69

**Runtime names, computed table names, and library code.** Fork-only; no new
tools (still **71**). On Northwind 2 the unresolved dynamic references fell
from 16 to 2 (both genuinely computed table names), edges grew 1,958 → 2,228,
still zero warnings. Library code analysis verified live.

### Added

- **Runtime names resolved after the fact** (`resolve_dynamic_refs`, run once
  every module is read):
  - *parameters* — through every call site's arguments (positional, named,
    `Call`, statement form), a caller's own parameter recursively, and
    `Optional` defaults;
  - *TempVars* — through every `TempVars!X = ...`, `TempVars.Add` and macro
    `SetTempVar` (Northwind: `DoCmd.OpenReport TempVars!ReportName` now links
    to all six reports it can open);
  - *function results* — through the literals a function assigns to its name.
  Edges carry `meta.via`; references resolved only partly stay listed with
  `resolved` and `partial: true`; `stats.resolvedDynamicReferences` counts the
  rest.
- **Computed table names in SQL** — `RunSQL`/`Execute`/`OpenRecordset` are now
  handled line by line in the procedure walker, so concatenated SQL resolves;
  SQL whose table is a runtime value (`"FROM " & strTable`,
  `StringFormat("update {0} ...")`) is recorded as a dynamic `data` reference,
  which `impact` shows for every table and query.
- **Code inside library databases is analyzed** as the library node: the host
  tables, forms and fields it uses become edges from the library.
- **SQL template helpers**: a call whose first argument is a SQL template
  (`StringFormat("DELETE FROM T WHERE ID={0}", x)`) resolves to the template.
- `Execute`/`OpenRecordset` naming an object that doesn't exist →
  `MissingReference`.

### Fixed

- **VBA line numbers** (`30  sql = ...`) hid every statement-start pattern
  (assignments, `Set`, bare calls, TempVars) in numbered code — common in
  production error-handling style. They are now blanked with comments.
- Unknown variables are no longer hinted as function calls.

## 0.7.68

**Concatenated SQL, re-pointed recordsets, and what lives inside a library.**
Fork-only; no new tools (still **71**). Library detection verified live against
a throwaway host + library database; Northwind 2 unchanged (no regressions).

### Added

- **Recordsets opened on concatenated SQL.** String expressions are reduced to
  their static text with runtime parts as a placeholder, so
  `OpenRecordset("SELECT * FROM T WHERE ID=" & x)`, a `strSQL` built across a
  `_` continuation, and `s = s & "..."` accumulation all resolve their source.
- **QueryDef / TableDef variables**: `Set qdf = db.QueryDefs("q")`,
  `.TableDefs("t")` and `.CreateQueryDef("", sql)` feed `qdf.OpenRecordset`.
- **Library contents**: each referenced library is opened read-only through
  DAO and its MSysObjects read, so its tables, queries, macros and forms
  *without* a code module are listed on the library node and resolve (edges
  into a library carry `meta.inLibrary`). Falls back to TableDefs/QueryDefs if
  MSysObjects is unreadable; system/hidden objects are skipped.

### Changed

- **Re-pointed recordsets are followed instead of skipped.** Each procedure is
  walked line by line, so a field read is attributed to whatever the variable
  points at on that line; `Set rs = Nothing` or an unknown source stops
  attribution. A string variable reassigned to something that can't be
  followed is forgotten rather than guessed.
- Library node meta lists `tables`, `queries`, `forms`, `reports`, `macros`,
  `modules` and `objectsRead`.

## 0.7.67

**The four remaining blind spots.** Fork-only; no new tools (still **71**).
Re-verified on a Northwind 2 copy: zero false warnings, graph fresh after
build, 15 VBA field links, 82 more SQL field links.

### Added

- **Names held in variables and constants.** `DoCmd.OpenForm strX`,
  `.QueryDefs(QRY)`, `Application.Run PROC` resolve through string literals
  assigned in the procedure, module-level Consts, and Public Consts of every
  standard module (and library). Edges carry `meta.via`. Names that are only
  known at runtime (parameters, `TempVars`, concatenation) are recorded in
  `meta.dynamicReferences`, and `impact` lists those of the same group under
  `dynamic_references` — so an empty impact no longer hides them.
- **`Eval("Fn()")` and `Application.Run "Proc"`** link to the module that
  defines the procedure.
- **Recordset fields in VBA** (`vba-field`): `rs!Phone`, `rs("Phone")`,
  `rs.Fields("Phone")` and `!Phone` inside `With rs`, traced to the table/query
  the recordset was opened on (`OpenRecordset` with a name, single-source SQL,
  or a variable holding one; `Me.RecordsetClone`). A field that does not exist
  on the source → `MissingField`. In form/report code, `Me!Phone` links to the
  RecordSource field when it is not a control.
- **Unqualified field names in SQL** are attributed when exactly one source
  table or query defines them; query analysis is now two-pass so SQL over
  another query sees its fields.
- **Library databases**: referenced `.accda`/`.accdb`/`.mda` VBA projects
  become `library` nodes; calls to their public procedures and opens of their
  forms/reports link to them instead of being unknown or reported missing.
  **`BrokenReference`** warnings for broken VBA references.

### Fixed

- `DoCmd.OpenForm "frm" & x` was read as a reference to a form named `frm`
  (and could raise a false `MissingReference`); it is now a dynamic reference.
- `.QueryDefs("x").Execute` and `DoCmd.OpenForm("x")` capture the name cleanly
  (argument cut at the first unbalanced `)`).

## 0.7.66

**The graph can now answer "what breaks if I rename this field?"** Closes the
detection gaps from the graph review. Fork-only; no new tools (still **71**).
Verified end to end on a copy of Northwind 2 (571 nodes, 1,782 edges, 215
lineage edges, zero spurious warnings).

### Added

- **Field lineage through queries.** Row-returning queries record their DAO
  output fields with `SourceTable`/`SourceField`; a query field bound by a
  control links (`field-lineage`) to the table field it comes from, recursively
  through query-on-query. SQL naming `Table.Field` / `alias.Field` adds
  `query-field` / `sql-field` edges, which covers WHERE/JOIN/ORDER BY and action
  queries. `impact` on a table field now reaches the forms and reports bound
  through queries. A single-table SQL RecordSource binds controls to that
  table's fields.
- **`MissingField` warning** — a control bound to a name that is not a field of
  its table/query. With `broken`, this is what a field rename leaves behind.
  **`QueryFieldsUnavailable`** when DAO cannot resolve a query's columns —
  usually a broken query.
- **Event properties and embedded macros.** `OnClick ="=MyFunc()"` (and any
  `=` expression property) links to the module defining the function
  (`event-call` / `expression-call`); `OnClick ="mcrX"` links to the macro
  (`event-macro`) or reports it missing; `OnXxxEmMacro` blocks are parsed like
  standalone macros. Functions and macros used only from buttons no longer look
  like orphans.
- **`Forms!frm!ctl` / `Reports!rpt` references** in saved-query SQL, inline
  SQL, property expressions and VBA (`Forms("x")` too) → `form-reference`,
  with the target control in `meta.targetControl`. Renaming a control or form
  now shows the queries that break.
- **Macros**: `RunMacro` (incl. `grp.sub`) and `RunCode` actions.
- **VBA**: `DoCmd.Open*` with parentheses or a named first argument;
  `.Execute` / `.OpenRecordset` with a saved object or inline SQL;
  `.QueryDefs("x")` on any database variable.
- Viewer styles for the new edge kinds.

### Fixed

- **Sub calls without parentheses** (`DoWork 1, 2`, `If x Then Helper`) are
  detected; only `Foo(` and `Call Foo` were before. String literals and
  declaration lines are blanked before matching, and a same-named procedure in
  the calling module shadows the public one.
- **Class-module methods are no longer indexed as global functions** — any
  `Init(` anywhere used to link to every class with an `Init`.
- `vba-call` edges are labelled with the procedure, so two calls into the same
  module no longer collapse into one edge that names only the first.
- **Staleness no longer uses the file mtime.** Measured on Northwind: Access
  rewrites the `.accdb` when it closes, so 0.7.65 flagged every graph stale.
  The build now snapshots per-object design timestamps (DAO `LastUpdated`,
  `AccessObject.DateModified`); `stale` ignores data edits and closes, and
  lists exactly which objects changed, were added or removed. It is `null`
  when the database is not open in the session. Graphs built by 0.7.65 must be
  rebuilt to get it.
- An unverified reference no longer downgrades a verified field node.

## 0.7.65

**The dependency graph answered "what breaks?" backwards.** Fork-only fixes to
`access_graph` / `access_graph_query`, found in a code review of how useful the
graph is to an agent about to edit a database. No new tools (still **71**).

### Fixed

- **`impact` returned dependencies, not dependents.** Edges point consumer →
  dependency (form → query → table), but `impact` followed them forwards, so
  `impact("Customers")` came back empty while every query and form using the
  table was ignored — and `impact` of a form listed what the form *uses*. It now
  walks edges backwards, descends through a table/query's field nodes so
  controls bound to its fields are found, and reports a `depth` per hit.
  `impact` on a field node does not climb to its owner. For the old
  what-does-this-use view, use `neighbors` with `direction="out"`.
- **Long `RecordSource` values were truncated.** `_extract_record_source` used
  its own single-line regex, so a SQL RecordSource that `SaveAsText` wrapped at
  80 characters produced a partial SQL node and missed table edges. It now uses
  `helpers.join_wrapped_value` like the control parser, which also keeps a
  value's own closing quote.
- **The HTML viewer could run script from database content.** Graph JSON was
  embedded in a `<script>` block unescaped, so any SQL, caption or string
  literal containing `</script>` closed the tag. Every `<` in the embedded JSON
  is now written as `\u003c`.
- **Query results dropped what an agent needs to act.** Edges now carry their
  `meta` (control name, procedure, relationship fields, …), and nodes expose
  `preview` / `origin` / `ownerId` — SQL nodes used to show only `SQL 3fa9c2e1`
  because the formatter looked for the wrong key.
- **`summary(group=...)` applied the filter after taking the top 15**, often
  returning few or no nodes.
- **A name shared by two groups resolved silently to the first one** (a table
  and a form both called `Customers` picked the table). It is now reported as
  ambiguous with the full ids to choose from.

### Added

- **`broken` action on `access_graph_query`** — lists build warnings, now
  including **`MissingReference`**: a literal name in VBA (`DoCmd.Open*`,
  `RunMacro`, `QueryDefs("x")`, `.SourceObject =`), a control's SourceObject or
  a macro action that points at an object not in the database. These used to
  be dropped silently — exactly the breakage an agent needs to see after a
  rename or delete. `node` filters by owner *or* target name as plain text, so
  `broken(node="frmOld")` still works once `frmOld` is gone. `access_graph`
  also returns `warnings_by_code`. The viewer's Broken Objects report picks the
  new warnings up unchanged.
- **Staleness on every query result** — `graph: {generatedAt, stale}`. The
  build records the `.accdb` mtime (`meta.databaseMtime`); `stale` is true once
  the file has changed since. Server-side file times on both sides, so clock
  skew on a network share can't fake it. Any write trips it, data included,
  so it errs toward rebuilding.
- **`access_tips('graph')`** — the edit workflow (impact → edit → rebuild →
  broken), edge direction, node id format, staleness, and an explicit list of
  what the graph cannot see, so an empty `impact` is not read as proof of
  safety. Previously this guidance lived only in CLAUDE.md, which other MCP
  clients never read.
- `tests/test_graph.py` — 28 pure tests, no COM.
- The `access_graph_query` description now says to run `impact` before a
  rename/delete and to check `graph.stale`.

### Changed

- **VBA comments are stripped before every code heuristic**, so commented-out
  `DoCmd.OpenForm` lines, calls and string literals no longer create edges (or
  the new missing-reference warnings).
- Control `SourceObject` values of the form `Table.x` / `Query.x` now resolve
  to the table/query; `RunMacro "mcrGroup.Sub"` resolves to `mcrGroup`.
- `UnresolvedRecordSource` warnings carry `ownerId`.

## 0.7.64

Merges upstream unmateria **v0.7.60 → v0.7.63** into this graph-enabled fork.
One new tool upstream (`access_search_controls`), so the fork is now **71
tools** (69 upstream + `access_graph` + `access_graph_query`). The fork's
0.7.60 version number predates upstream's; this release skips past it.

### Added

- **`access_search_controls`** (upstream v0.7.61) — text/regex search across
  control properties of every form/report, matching on the **joined** value so
  a term split across export lines is found. Form-level `RecordSource` /
  `Filter` / `OrderBy` hits come back with `scope: "form"`.
- **Continuation-aware VBA search** (upstream v0.7.60) — `access_vbe_find`,
  `access_vbe_search_all` and `access_find_usages` add `statement_line`,
  `end_line` and `content_full` when a hit sits inside a ` _`-continued
  statement. Single-line hits are byte-identical to before.
- `access_list_controls(fields=[...])`, `access_vbe_search_all(context_lines=N)`,
  and `caption_text` / `control_source_text` (octal escapes decoded, added only
  when an escape is present) (upstream v0.7.61).

### Fixed

- **Long control property values are no longer silently truncated**
  (upstream v0.7.61). `SaveAsText` splits quoted values at 80 characters;
  `_parse_controls` kept only the first fragment. `helpers.join_wrapped_value`
  now reassembles them for `access_list_controls`, `access_get_control`, the
  lint model and `access_find_usages`. This also benefits the dependency
  graph, which reads `ControlSource` / `RowSource` / `SourceObject` through the
  same parser — long expressions and inline SQL are now seen whole.
- **A value ending in its own quote keeps it** (upstream v0.7.62) — delimiters
  are removed by position instead of `.strip('"')`.
- **Host databases that reference a library database** (upstream v0.7.63,
  PR #40) — `VBE.ActiveVBProject` is the *library* right after opening such a
  host. `_get_vb_project` now matches `CurrentProject.FullName` first, and
  `access_list_references`, `access_manage_reference` and the remaining
  `compile.py` checks use it; nothing reads `ActiveVBProject` any more.
- `Loop` / `Wend` followed by a comment no longer leave a false open block in
  `access_vbe_check_syntax` / `access_compile_vba` (upstream v0.7.63).

### Preserved

- `graph.py`, `graph_query.py`, `viewer.html`, the graph tool definitions and
  dispatcher branches, the extra control-parse fields (`source_object`,
  `row_source`, `link_master_fields`, `link_child_fields`) and the
  `viewer.html` package-data entry. None of the internal APIs the graph
  imports changed signature.

## 0.7.60

Merges upstream unmateria **v0.7.53 → v0.7.59** into this graph-enabled fork.
No new tools upstream, so the fork stays at **70 tools** (68 upstream +
`access_graph` + `access_graph_query`). The dependency-graph feature is fully
preserved.

### Added

- **`MCP_ACCESS_SHIFT_BYPASS`** (upstream v0.7.53) — opt **out** of the global
  SHIFT AutoExec bypass. Fails *open*: unset or unparseable keeps the bypass.
  The SHIFT key-down is a global OS event, so every keystroke typed anywhere on
  the machine during the hold arrives shifted. All three synthesis sites now go
  through `core._press_shift_bypass()`.
- **`view` on `access_screenshot`** (upstream v0.7.54) — `normal` (default),
  `design`, `preview`, `datasheet`. `design` fires no `Form_Open`/`Form_Load`,
  so it cannot block on login dialogs or Modal/PopUp forms.
- **`MCP_ACCESS_EXCLUSIVE`** (upstream v0.7.55) — open the session's database
  exclusively so design-lock work fails loudly instead of silently no-op'ing.
  Off by default, fails *closed*, and the mode is **verified** against the lock
  file rather than assumed (Access reports none of the failure modes).
- **Shared-open advisory** (upstream v0.7.56) — with the exclusive switch off,
  the call that opens a database already held by another Access session now
  carries a warning naming the holders.
- **`Tab` (123) is a recognised control type** (upstream v0.7.59) — added to
  `CTRL_TYPE` *and* `CONTAINER_TYPES`. The second half is load-bearing: a
  recognised non-container makes `_parse_controls` skip its whole block, which
  would swallow every Page and every control on them. `access_list_controls`
  now returns tab controls, and each Page carries its `parent`.
- **`access_create_control` warns when a control lands on a tab by accident**
  (upstream v0.7.59) — when the new control's rectangle falls inside a tab
  control and `parent` was empty. Nothing is ever re-parented automatically.
- Upstream test suites: `test_attach_policy.py`, `test_compile_trigger.py`,
  `test_exclusive_gate.py`, `test_parse_controls.py`,
  `test_shared_open_advisory.py`, `test_shift_bypass_gate.py`.

### Fixed

- **`access_compile_vba` no longer misreports a failed compile *trigger* as a
  compile *error*** (upstream v0.7.53). A code pane of the current database's
  project is activated first (`_ensure_code_pane`), the dirty-marking resolves
  the project via `_get_vb_project` instead of `VBE.ActiveVBProject`, and the
  trigger is a chain (VBE menu item → `RunCommand`).
- **`access_delete_object` no longer wedges behind an invisible modal**
  (upstream v0.7.53) — `RunCommand(280)` runs under a dialog watchdog, and a
  dismissed dialog means the per-module `DoCmd.Save` fallback runs.
- **`mcp` is pinned `>=1.0.0,<2`** (upstream v0.7.57) — the v2 SDK renamed
  `Tool.inputSchema` and dropped the decorator API, so the server did not even
  finish importing.
- **The session no longer hijacks an Access instance holding a different
  database** (upstream v0.7.58) — `_Session._launch()` reuses a running
  instance only when it is idle or already holds the target path;
  `access_create_database` passes its target so it always spawns its own.
- **`access_get_control` no longer reports `control_type: -1`** (upstream
  v0.7.59) — resolved from the `Begin <Type>` token via `CTRL_TYPE_BY_NAME`.
- **The string `"-1"` no longer places controls at 1 twip** (upstream v0.7.59)
  — `coerce_prop` maps `"-1"` to `True`, so the four geometry arguments of
  `ac_create_control` and the `snap_to_grid` loop in `ac_set_control_props` now
  use a dedicated numeric helper.
- A database another process holds **exclusively** is reported as a lock
  conflict instead of being diagnosed as a broken AutoExec (upstream v0.7.56).

### Changed

- `access_tips` gained `design_vbe` (injecting code rewrites the form-level
  `Left/Top/Right/Bottom` + `Checksum` — that is the design *window*, not the
  layout) and a `vbe` note on project-wide identifier casing; the `controls`
  topic's control-type numbers were wrong and are fixed.
- **The README no longer duplicates the release history** — it links here, as
  upstream now does. The fork's graph documentation in the README is unchanged.
- `.mcp.json` is no longer tracked; `.mcp.json.example` ships instead.

### Preserved

- `graph.py`, `graph_query.py`, `viewer.html`, the `access_graph` /
  `access_graph_query` tool definitions and dispatcher branches, the extra
  control-parse fields (`source_object`, `row_source`, `link_master_fields`,
  `link_child_fields`) and the `viewer.html` package-data entry.

## 0.7.53

Merges upstream unmateria **v0.7.52** (VBE robustness) into this graph-enabled
fork. One new tool (`access_vbe_check_syntax`) and a hardened
`access_vbe_patch_proc`; the dependency-graph feature is fully preserved. Fork is
now **70 tools**.

### Added

- **`access_vbe_check_syntax`** (upstream v0.7.52) — static structural check of
  the already-open VBA project (balanced `If`/`For`/`Do`/`While`/`Select`/`With`/
  `Type`/`Enum` blocks, code outside a procedure, misplaced `Option` statements).
  A safe alternative to `access_compile_vba`, which decompiles first and can
  discard unsaved VBA. Not a compiler — `ok=true` does not prove it compiles.

### Changed

- **`access_vbe_patch_proc` is now atomic by default** (upstream v0.7.52): if any
  patch fails to match, the module is left byte-for-byte unchanged (`atomic`,
  default `true`). Anchors match **case-insensitively** by default (`match_case`,
  default `false`) since the VBE rewrites casing; adds a `require_unique` guard
  and `proc_name='(Declarations)'` support for the module declarations section.
- Refreshed `mcp_access/vbe.py`, `compile.py`, `ui.py`, `tips.py` to the upstream
  v0.7.52 state (atomic VBE patching, Unicode-safe length handling,
  simulate-then-commit).

### Preserved

- The dependency-graph feature (`graph.py`, `graph_query.py`, `viewer.html`, the
  graph tools/branches, extra control-parse fields) and the `viewer.html`
  package-data entry are untouched.

## 0.7.52

Merges the upstream security hardening from unmateria (v0.7.50 + v0.7.51) into
this graph-enabled fork, and exposes the v0.7.48 schema surface the fork already
implemented. The dependency-graph feature (`access_graph` / `access_graph_query`)
is fully preserved. Still **69 tools**.

### Security

- **Opt-in code-execution gate (upstream v0.7.51).** The three tools that can
  run arbitrary VBA / `Shell` — `access_run_vba`, `access_eval_vba`,
  `access_run_macro` — are now **disabled by default** and only enabled when the
  operator sets `MCP_ACCESS_ALLOW_CODE_EXEC` (`1/true/yes/on`) in the server's
  environment. Two layers: `list_tools()` hides them when closed, and
  `dispatcher.call_tool_sync` refuses them at dispatch time (so a direct call is
  still blocked). New module `mcp_access/security.py`; see `SECURITY.md`.
- **Prompt-injection fix (upstream v0.7.50, GHSA-9jp6-hph9-jm5f).**
  `server.get_prompt` now sanitizes `db_path` via `_sanitize_db_path()`: control
  characters / newlines are stripped, the value is capped at `MAX_PATH` and
  reflected inside backticks, so a crafted path can no longer inject extra
  prompt instructions.

### Added

- **Schema surface for already-implemented params (upstream v0.7.48).** No new
  tools — the input schemas now advertise options the fork already honored:
  `full_lint` on `access_create_control`, `access_set_control_props` and
  `access_set_multiple_controls`; `name` / `names_only` / `mask_password` on
  `access_list_linked_tables`; and `refresh` on `access_relink_table` (with
  `new_connect` no longer required when `refresh=true`).
- Tests: `tests/test_code_exec_gate.py`, `tests/test_prompt_injection.py`.
- `.gitignore`: ignore local `web/` and `INFORME_*.md`.

### Preserved

- The dependency-graph feature (`graph.py`, `graph_query.py`, `viewer.html`, the
  graph tools, and the extra control-parse fields) plus the `viewer.html`
  package-data entry are untouched.

## 0.7.50

Ports the upgraded **dependency-graph** functionality from the PowerShell
AccessPOSH grapher into the Python server — richer node metadata, an optional
raw-export debug mode, and a substantially upgraded HTML viewer with built-in
analytical reports. No new tools (still **69**); `access_graph` /
`access_graph_query` gain capability.

### Added

- **`raw_export_mode` parameter on `access_graph`** (`none` | `debug`, default
  `none`). `none` computes `rawHash`/`rawSize` from temporary `SaveAsText`
  exports and cleans them up. `debug` additionally keeps the raw exports under
  `<out>/raw/{forms,reports,queries,macros,modules}` and runs a supplemental
  pass so **every** UI/query object carries raw meta + a kept file — even
  objects whose heuristic pass was skipped (e.g. when code/macro heuristics are
  off). The pass is idempotent: objects already carrying `rawHash` are left
  untouched.
- **Enriched node metadata** on `graph.json`:
  - `sql` nodes — `sqlPath` (path to the extracted `.sql` file) and a merged
    `origin` list (see Changed).
  - `field` nodes — `ownerId` and `ownerGroup` (the owning table/query node).
  - `query` nodes — `connect` (the `Connect` string for pass-through / linked
    sources) plus `rawHash` / `rawSize` / `rawPath` when raw export ran.
  - `form` / `report` / `macro` / `module` nodes — `rawHash` / `rawSize` /
    `rawPath` when raw export ran.
- **Upgraded HTML viewer** (`viewer.html`) ported wholesale from AccessPOSH:
  ten analytical **Reports** panels (broken objects, orphans, inline-SQL
  inventory, linked tables, high fan-in, duplicate SQL by hash, unverified
  field bindings, circular dependencies via Tarjan SCC, complexity hotspots,
  tables without relationships), **pinned tooltips**, and a **hierarchical
  layout** toggle. The `<!-- EMBED_GRAPH_DATA -->` embed contract is unchanged,
  so embedded and external-JSON viewing both keep working.

### Changed

- **`sql` node `origin` accumulates on dedupe.** When two or more objects share
  identical SQL (same hash) they merge into one `sql` node and its `origin`
  becomes a **list** of every place the statement appears; single-origin nodes
  keep a plain string. This mirrors the PowerShell grapher and drives the new
  "Duplicate Inline SQL" report. Both the viewer and `access_graph_query` handle
  either shape, so this is a backward-compatible **`graph.json`** enrichment.

### Notes

- `rawSize` is the byte length (UTF-8) of the object's `SaveAsText` export and
  is an **approximate logical size**: for forms and reports the binary print
  sections (`PrtMip` / `PrtDevMode`) are stripped before measuring, so the
  number reflects the design text rather than the on-disk object size.

## 0.7.46 — 2026-06-19

Real design taste for `access_build_form` — three curated **design directions**
replace the ad-hoc themes, plus the fix for the washed-out two-tone header band
they surfaced. No new tool (still **67**).

### Added

- **Three curated design directions** for `access_build_form` (`theme=`):
  `despacho` (serif Constantia title on warm paper, teal accent band),
  `panel` (Segoe UI Semibold, a white card on a cool canvas, slate band) and
  `archivo` (serif Cambria, warm editorial, spacious, clay band). Each is a
  *coherent bundle* — a typeface with character, an intentional modular type
  scale, a dominant+accent palette with **WCAG-verified contrast**, a spacing
  density and an accent header band — translating real design-system thinking
  into what native Access can render. Each passes the lint clean by construction.
- **Design tokens** in `mcp_access/design_defaults.py`: `type_scale(base, ratio)`
  (a modular scale rounded to whole points), `SPACE` (a closed spacing scale;
  the legacy `MARGIN_X`/`GAP_LABEL`/… are now aliases into it, same values),
  `DENSITY` (compact/comfortable/spacious — margins & gaps only, never control
  sizes) and `DIRECTIONS` (the three palettes, built with `bgr()` straight from
  the hex so they can't drift).
- **`access_tips('design')`** — the design guide the model reads: the three
  directions, the principles (typeface with character, cohesive palette,
  hierarchy, rhythm, containment, active-voice copy) and the **honest ceiling**
  (native Access has no gradients, shadows, rounded corners, blur or animation).
- **Two `info`-only lint rules:** `generic_font` (flags Arial/Roboto/Inter/Times
  New Roman/MS Sans Serif — a closed list) and a `type_hierarchy` extension of
  the `hierarchy` rule (the header title should be larger than the body text).
  Both `info`, so they never change the verdict nor reach the embedded mutation
  lint.

### Fixed

- **Two-tone header band / unpainted canvas.** `build_form`'s `_set_section`
  resolved sections via `Form.Section(index)`, which pywin32 can't late-bind
  (it raises *"member not found"* for every index) — so the call failed
  **silently**: the canvas colour was never painted and the header/footer kept
  Access' oversized default heights, leaving the themed light-blue header
  showing past the accent rectangle (the "two-tone band"). Sections are now
  resolved by their **named** properties (`Detail`/`FormHeader`/`FormFooter`),
  which bind correctly, and a header band is painted on the section BackColor
  (full document-window width) with the Rectangle kept as a fallback.

## 0.7.45 — 2026-06-19

Making the LLM design **much** better Access forms — by moving the layout
arithmetic out of the model and into the MCP (no skill, no hooks required, as
requested). One new tool — tool count goes **66 → 67**.

### Added

- **`access_build_form` — declarative form auto-layout.** Instead of many
  blind `access_create_control` calls with hand-picked twips, describe the form
  declaratively: a `title`, an ordered list of `fields` (string or
  `{field, label, control, name, control_source, row_source, width_units,
  height, props}`), a row of `actions` (footer buttons), `layout`
  (`single`|`two-column`) and `theme` (`light`|`plain`). The tool computes every
  Left/Top/Width/Height from a canonical 60-twip grid, applies a closed
  WCAG-safe palette, binds matching `record_source` columns, assigns a
  per-section tab order, sizes the form + header/footer sections, and attaches
  the embedded lint. A form it builds passes the lint clean by construction. The
  geometry is a pure function (`_plan_layout`) covered by
  `tests/test_build_form_layout.py`.
- **Design tokens (`mcp_access/design_defaults.py`).** Single source of truth
  for the grid, standard control sizes, margins/gaps, fonts and a closed BGR
  palette (`bgr(r,g,b)` builds an Access colour Long; `snap(v)` rounds to the
  grid). `lint.py`, `build_form.py` and `access_tips('layout')` all read from it.
- **`snap_to_grid` (opt-in, default false)** on `access_create_control` and
  `access_set_control_props` — rounds Left/Top/Width/Height to the 60-twip grid;
  `-1` (auto) values are left untouched.
- **`access_tips('layout')`** — the canonical numbers, the columnar/two-column
  recipe, the palette and a `build_form` example, for hand placement.

### Changed

- **Four new lint rules, all `info`-severity:** `grid_alignment` (off the
  60-twip grid), `spacing_consistency` (uneven column gaps), `edge_margin`
  (control hugging the form edge), `hierarchy` (action text smaller than body
  text). They enrich the full `access_lint_form` report but **never** change the
  PASS/REVIEW/FAIL verdict (which only counts errors/warnings) and **never**
  reach the compact lint embedded in mutation results — so the embedded path is
  not made noisier. Each is deliberately conservative.

## 0.7.44 — 2026-06-12

Follow-ups to the attached-mode dialog hangs reported by
[@CaptainStormfield](https://github.com/CaptainStormfield)
([#31](https://github.com/unmateria/MCP-Access/issues/31)). The core complaint
(global watchdog disabled on attached instances) was already fixed in v0.7.43,
released the same day as the reported incidents — the remaining gaps are
closed here. No new tools — tool count stays **66**.

### Fixed

- **`access_eval_vba` gains an optional `timeout` parameter** — same dialog
  watchdog treatment as `access_run_vba`. With it, a MsgBox/InputBox (or any
  modal) raised by the evaluated expression is auto-dismissed and an
  actionable error returned, instead of relying solely on the global
  watchdog's grace period. Covers both `Application.Eval` and the temp-module
  fallback (which runs via `Application.Run` and is just as blockable). (#31)
- **Stale `_mcp_eval_wrapper` temp modules no longer wedge the session.**
  When the eval fallback's `VBComponents.Remove` failed (e.g. a modal was
  blocking), the orphan module's dangling name broke every later call with
  *"cannot find the procedure 'Module1._mcp_eval_wrapper'"* until a full
  reconnect. The fallback now sweeps leftover marker-tagged std modules
  before creating a new one (best-effort, scans only the first lines of each
  std module). (#31)
- **`access_delete_object` no longer triggers the *"Do you want to save
  changes to the design of module X?"* prompt.** Dirty VBA modules (often
  left by user code run via eval, e.g. a `VBComponents.Add`) are persisted
  best-effort before `DoCmd.DeleteObject` — `RunCommand acCmdSaveAllModules`
  (280), falling back to per-module `DoCmd.Save`. Deliberately NOT applied to
  close/quit paths: on attached instances that would silently persist the
  interactive user's half-finished VBE edits without being asked. (#31)
- **Watchdog dismissals are now surfaced in the tool result.** Every dialog
  auto-dismissed by any watchdog records its title; if it happened while a
  tool call was in flight, the result gains a note naming the dialog —
  converting a silent dismissal (whose Cancel may have altered the outcome)
  into a traceable event. (#31)

## 0.7.43 — 2026-06-11

Wedged-session detection — thanks to
[@CaptainStormfield](https://github.com/CaptainStormfield)
([#30](https://github.com/unmateria/MCP-Access/pull/30)) — plus a usability
bughunt round across the whole server. No new tools — tool count stays **66**.

### Fixed

- **Self-closing databases no longer wedge the COM session permanently**
  (from PR #30 by @CaptainStormfield, reimplemented with refinements). Two
  holes worked together: `_switch()` recorded `_db_open` without verifying the
  database actually stayed open (a startup form erroring out — e.g. broken
  backend links with `AllowBypassKey=False` defeating the SHIFT bypass — can
  close the db during the open), and `connect()`'s health check only probed
  `app.Visible`, which passes on an Access instance whose database was closed
  under it. On attached instances, reconnects re-attached to the same broken
  instance forever. Now: `_switch()` validates `CurrentDb()` after the open and
  raises an actionable error (naming AutoExec/startup-form failure, broken
  links, `AllowBypassKey=False`) after resetting the session via `quit()`;
  `connect()` detects a dead db on an otherwise-alive instance and
  auto-reconnects with a specific log message. The same post-open validation
  was added to `access_create_database`'s reopen path (a gap the PR didn't
  cover).
- **Modal dialogs no longer hang VBE tool calls on ATTACHED Access instances.**
  The v0.7.40 global dialog watchdog was disabled entirely when the session
  attached to the user's running Access (to never dismiss an interactive
  user's dialogs) — but that left any modal provoked by OUR blocked COM call
  (e.g. *"Error accessing file. Network connection may have been lost."* from
  a VBA project with a `TYPE_E_LIBNOTREGISTERED` reference) hanging the tool
  call until a human clicked, observed for ~1 hour in the field. The watchdog
  now also runs on attached instances but only dismisses dialogs while one of
  our tool calls has been in flight longer than a conservative 5 s grace
  (vs 3 s for spawned). A dialog with no tool call in flight belongs to the
  interactive user and is never touched.
- **`access_vbe_search_all` / `access_find_usages` / `access_find_definition`
  no longer report a clean `total: 0` when modules are inaccessible.** Each
  per-object failure used to be swallowed (`except: continue`) — so a VBA
  project that fails to load returned "0 matches", a false *"it doesn't
  exist"*. Results now include `objects_skipped`, an `errors` list (capped at
  20) and a warning when anything was skipped.
- **`access_list_references` no longer dies on a broken reference.** Reading
  `FullPath` on an unregistered library raises `com_error` and killed the whole
  call — exactly when you need the tool most. Every property is now read
  defensively (`null` on failure, reference marked `is_broken`), and the
  result carries `broken_count` + a warning.
- **Unclosed `/* ...` block comment no longer slips past the destructive-SQL
  guard.** `_sql_effective_prefix` returned `""` for an unclosed comment, so
  `/*\nDELETE FROM t` was classified non-destructive. Now fails closed by
  classifying the remaining text.
- **`access_set_code` with VBA-only code for a non-existent form/report** now
  raises a clear error ("create it first with access_create_form, or pass a
  full definition") instead of falling through to `LoadFromText` and dying
  with an opaque *"errors while importing"*.
- **`access_vbe_module_info` text fallback** (used when VBE can't locate a
  proc variant) now recognises `End Sub ' comment` — a trailing comment after
  the End keyword no longer breaks the proc-length scan.

### Improved

- **`access_vbe_replace_lines`**: omitting `start_line` in single mode now
  raises *"start_line is required (1-based)…"* instead of the cryptic
  *"start_line 0 out of range (1-N)"*. Batch mode gained the same
  destructive-delete note single mode already had (operations that delete
  lines but insert nothing are called out — the misnamed-argument footgun).
- **`access_execute_batch`**: new optional `limit` parameter for SELECT rows
  per statement (1-10000, default 100 — previously hardcoded).
- **`access_vbe_get_lines`**: an empty module now reports *"module is empty
  (0 lines)"* instead of *"start_line 1 out of range (1-0)"*, and
  `end_line < start_line` is rejected with a clear message.

## 0.7.42 — 2026-06-06

VBE procedure-editing fixes from field reports (thanks to
[@TvanStiphout-Home](https://github.com/TvanStiphout-Home)). No new tools — tool
count stays **66**.

### Fixed

- **`access_vbe_replace_proc` no longer eats the blank separator line above a
  procedure.** `ProcStartLine` is the previous proc's `End` + 1, so it *includes*
  the blank line VBE attributes to the proc; the old code deleted from there and
  re-inserted code with no leading blank, consuming the separator on every
  replace. Replaces now preserve the leading blank line(s) — delete/insert happen
  below them. A pure delete (`new_code=''`) still removes the whole range incl.
  the leading blank (so deleting a proc closes its gap cleanly).
- **No more spurious "Option … expected in first 5 lines" warning on modules
  with a long comment header** (e.g. a banner block pushing `Option Compare` past
  line 5). The structural health check replaced its fixed line-number threshold
  with a rule that flags an Option statement only when real (non-comment,
  non-blank) code already appeared above it — still catching genuinely misplaced
  Option statements.

### Added

- **`access_vbe_replace_lines` accepts `new_lines`** (a list of strings, joined
  with `\n`; `''` entries become blank lines) as an alias for `new_code`. This
  closes a destructive footgun: a call that passed the code under a wrong key
  left `new_code` empty and silently degraded into a pure delete. A replace that
  deletes lines but inserts nothing now also appends an explicit note to its
  result, so a destructive no-op is never silent.

### Changed

- `access_vbe_get_proc` / `access_vbe_module_info` descriptions and docstrings
  now spell out `start_line` (VBE proc start — includes preceding blank/comment
  lines) vs `body_line` (the `Sub`/`Function`/`Property` declaration line).
  `access_tips('vbe')` documents both, the separator-preserving replace, and
  `new_code=''` deletion.

### Tests

- `tests/test_vbe_fixes.py` — 11 COM-free tests for the Option-placement check
  and the `new_lines` alias normalisation. Blank-separator preservation and the
  end-to-end `new_lines` path were verified with a live COM integration run.

## 0.7.41 — 2026-05-29

Adds **deterministic UI design validation** so the assistant stops accepting
objectively broken form/report layouts. **65 → 66 tools.**

### Added

- **`access_lint_form`** — pure-Python, rules-based lint of a form/report.
  Returns structured JSON violations with `summary.verdict` (PASS / REVIEW /
  FAIL) and per-violation `suggested_fix`. Rules: `contrast` (WCAG 2.1
  ratio — catches white-on-white & low-contrast text), `overlap`,
  `out_of_bounds`, `truncation`, `sibling_inconsistency`, `misalignment`,
  `invisible_or_zero_size`. Static — one `SaveAsText` export, never opens
  Design view. `measure="auto"|"wizhook"|"heuristic"` (WizHook gives exact
  rendered text width when the VBA project is compiled; otherwise a
  conservative heuristic).
- **Embedded enforcement.** `access_set_control_props`,
  `access_set_multiple_controls` and `access_create_control` now attach a
  compact `lint` block (errors + warnings) to their result **automatically**.
  The validation is deterministic and lives entirely inside the MCP — it
  cannot be skipped or "talked past" by the model. `skip_lint=true` opts out
  for bulk programmatic edits. A lint failure never breaks the mutation.
- `access_tips('lint')` documents the rules, thresholds and colour encoding.
- Unit tests: `tests/test_lint.py` (29 COM-free tests for colour decoding,
  WCAG contrast, geometry parsing, and every rule incl. false-positive guards).

### Notes

False-positive guards, hardened against a real 85-control ERP form (findings
dropped 62 → 10, remainder genuine):

- **Conditional formatting** overrides colours at runtime (binary in the export)
  → contrast skips + notes those controls.
- **Captions wrap** — Labels *and* CommandButtons; line breaks (`\015\012`) are
  split, truncation compares wrapped-line count vs lines that fit the height.
- **`sibling_inconsistency` clusters** values: two legitimate sizes (main vs
  inline buttons) are both accepted; only a lone outlier flags.
- **Transparent buttons** stacked on styled labels (the custom-button pattern)
  are not flagged as overlaps.
- **Heuristic width is calibrated** for narrow UI fonts (≈0.46×) and only flags
  overflow past 1.25× — bold header labels that fit are no longer flagged.
- Absent dimensions inherit form defaults (not zero); attached labels,
  cross-tab-page controls, container Pages and transparent layering never count
  as overlaps; icon buttons aren't measured for caption truncation.
- Access auto-grows form Width / section Height to fit controls, so horizontal
  `out_of_bounds` rarely fires for forms (still effective for reports and
  negative coordinates).

## 0.7.40 — 2026-05-29

Fixes an indefinite hang on databases whose **startup form raises a blocking
modal** during open / VBE access.

### Fixed

- **Global dialog watchdog.** Until now the dialog-dismiss watchdog only ran
  during `open` / `compile` / `run_vba`. Operations that access the VBE
  (`vbe_get_proc`, `find_definition`, `module_info`, ...) had **no** watchdog,
  so a modal raised by a DB's startup form — e.g.
  `"Error accessing file. Network connection may have been lost."` on a DB with
  `StartupForm` set — would hang the COM call forever (observed: a ~1-hour hang
  on one such database). `_Session` now starts a background watchdog in
  `_launch()` that dismisses Access-owned `#32770` / wizard dialogs which
  persist past a 3 s grace period, for the whole lifetime of the spawned Access
  process. The grace period lets operation-specific watchdogs handle (and
  screenshot) their own dialogs first; the global thread only backstops
  un-watched operations. It is **not** started when attached to an existing
  interactive user session.
- Factored the dialog enumeration into `_find_dialog_hwnds_by_pid()` (shared by
  the dismisser and the new watchdog).

## 0.7.39 — 2026-05-28

Hardening of the v0.7.38 `_looks_like_vba_only` detector. No behaviour change
for the well-formed cases that v0.7.38 already handled.

### Fixed

- **VBA comments containing "Begin Form" or "Version =" no longer
  misclassify pure VBA as a form export.** The previous detector ran
  `_FORM_EXPORT_RE.search(code)` over the whole text, so a comment like
  `' Begin Form: this sub opens it` made `_looks_like_vba_only` return
  False — sending the file through `LoadFromText` instead of VBE
  injection, which would then fail with "errors while importing". The
  new detector only inspects the first non-blank line for `Version =NN`
  and the first 20 lines for `Option Compare` / Sub/Function/etc.,
  matching how Access actually emits form text exports (the `Version`
  declaration is the very first line of any SaveAsText output).
- `_VBA_HINT_RE` now also matches `Public Static Sub` / `Public Static
  Function` (a real-world VBA pattern used by counters and singletons).

## 0.7.38 — 2026-05-28

DX fixes for `access_set_code` on freshly-created forms, `access_create_control`
with TabControl-Page parents, and the cryptic VBE error you got when the form
had no code module yet. All real-world tripping points hit while building
`frmSugerirPedido` for an ERP — see notes below for the actual reproductions.

### Fixed

- **`ac_set_code(form|report)`** failed on forms recently created via
  `ac_create_form` because `LoadFromText` was always invoked even when the
  caller passed pure VBA (`Option Compare Database` + `Private Sub …`). Pure
  VBA isn't a valid form text export, and the binary-section restoration only
  works against an already-exported baseline — so the import raised `errors
  while importing` and rolled the form back. The same code now detects
  VBA-only input and routes it through `_inject_vba_after_import` (open in
  Design view → activate `HasModule` → write via VBE), preserving the form
  layout and never touching `LoadFromText`. A full form export (containing
  `Version =` / `Begin Form`) still takes the original `LoadFromText` path.
  See `code.py:_looks_like_vba_only`.

- **`ac_vbe_module_info` / any VBE read on a brand-new form** raised
  `Subscript out of range` with a misleading error mentioning *"Trust access to
  the VBA project object model"*. The actual cause: `HasModule=False` on a
  form just made by `ac_create_form`, so `VBComponents("Form_xxx")` had nothing
  to return. `_force_vbe_init` now flips `HasModule` on when the form/report is
  opened in Design view before retrying. The fallback error message is also
  rewritten so it no longer blames Trust Center first when the obvious cause
  is a missing module. See `vbe.py:_force_vbe_init`.

- **`ac_create_control` rejected `Parent`** (capital P) with `Property
  'CreateControl.Parent' can not be set` because special keys were popped from
  `props` case-sensitively. Hand a control to a TabControl Page using
  `{"parent": "myTab", ...}` or `{"Parent": "myTab", ...}` — both work now.
  Same case-insensitive treatment for `section`, `column_name`, `left`, `top`,
  `width`, `height`. See `controls.py:_pop_ci`.

- **`ac_create_control` lost properties Access exposes only via the
  `Properties` collection.** `setattr(ctrl, "ScrollBars", 2)` raises for some
  control types even when `ctrl.Properties("ScrollBars").Value = 2` succeeds.
  The loop now retries via the Properties collection before recording an
  entry in `property_errors`. Properties that don't exist at all on a given
  control type (e.g. the `MultiLine` UserForm property on an Access TextBox)
  still fail loudly — those are legitimate user errors.

### Added

- **`ac_create_control` accepts `control_name` at the top level** (in addition
  to `{"Name": "..."}` inside `props`). Without this you had to discover that
  the control was auto-named `Command1` / `Label2` and rename it via
  `set_control_props` in a second round-trip. `props["Name"]` still wins if
  both are provided, so existing callers don't change behaviour.

### Notes

- No schema changes to existing required fields — `control_name` is optional,
  the `Parent` fix is silent, and `set_code` only takes the new path when the
  caller passes VBA-only code to an existing form/report. Old fixtures that
  pass complete form exports continue using `LoadFromText`.
- The CLAUDE.md *Recipes* section gained two entries documenting the new flows
  for callers who want to build forms from scratch in one MCP session.

## 0.7.36 — 2026-05-25

Five new capabilities. Net tool count 62 → 65 (3 new tools; macros and the Office-version autodetect refactor are non-additive). All changes are additive — no existing schema or function signature was modified.

### Added
- **`access_search_data`** — search any text string across Text/Memo fields of any local table in a single call. Skips system tables (`MSys*`, `~*`) and linked tables (querying remote SQL servers with `LIKE` per column is rarely what the caller wants). Per-table and total caps, `match_case`, optional `tables` whitelist. Returns matches grouped by table with an `_excerpt` around each hit. See `sql.py:ac_search_data`.
- **`access_clone_object`** — duplicate a form, report, module, class_module, query or macro to a new name. Internally `SaveAsText` → `LoadFromText` with binary sections (PrtMip / PrtDevMode / NameMap / GUID) preserved by using a raw read path that bypasses `strip_binary_sections`. VBA code-behind comes along via the existing `ac_set_code` injection. Refuses to overwrite unless `overwrite=true`. See `code.py:ac_clone_object`.
- **`access_manage_tab_order`** — get / set / auto_renumber the `TabIndex` of controls on a form or report. `get` returns controls grouped by section, sorted by TabIndex. `set` assigns 0..N-1 in the order of `tab_order` (two-phase write to avoid the unique-index collision Access enforces per section). `auto_renumber` re-sequences existing TabIndex values per section. Skips controls that don't support TabIndex (Label, Line, Rectangle, Image, PageBreak, Page). Optional `section` filter. See `controls.py:ac_manage_tab_order`.

### Changed
- **Macros: docs and tips upgrade only — no new tool**. Macros were already fully supported via `access_get_code` / `access_set_code` (UTF-16 encoding correctly applied for SaveAsText/LoadFromText), `access_list_objects`, `access_run_macro`, `access_delete_object`. Tool descriptions now call macros out explicitly, and `access_tips('macros')` documents the read → edit → write workflow.
- **Office version autodetect**. The hardcoded `16.0` / `Office16` references in `_Session._suppress_recovery_dialog`, `_Session._decompile` and `maintenance.ac_decompile_compact` are now driven by a one-shot registry probe (`_Session._detect_office_install`). Detection enumerates `Software\Microsoft\Office\<ver>\Access\InstallRoot\Path` under HKLM, HKLM\\WOW6432Node and HKCU (per-user Click-to-Run) and picks the highest version with a working `MSACCESS.EXE`. Falls back to `App Paths\MSACCESS.EXE\(Default)` and finally to the previous hardcoded defaults — so machines with a normal Office install keep working unchanged, and machines with a different major version (15.0 / 14.0) or a non-default install root start working without manual edits. Schema of `access_decompile_compact` is unchanged.

### Notes
- Test passing the `access_clone_object` overwrite path on a class_module — the `_ensure_class_module_header` re-injection runs after the raw export.
- `_detect_office_install` never raises; the worst case logs `Could not detect Office install via registry — using hardcoded defaults` and behaviour is identical to v0.7.35.

## 0.7.35 — 2026-05-25

Preventive bug sweep across the codebase. No reported regressions, but several latent issues fixed.

### Fixed (critical)
- **`_Session.quit()`** captured the Access PID by calling `app.hWndAccessApp()` from the `atexit` thread, but the COM proxy was created on the COM worker — the cross-thread call returned silently and `pid` was `None`, disabling the `taskkill` fallback added recently. PID is now captured in `_launch()` on the COM worker and stored as `cls._pid`.
- **`coerce_arguments`** only widened scalar argument types — clients that serialize arrays/objects as JSON strings (common with some MCP transports) failed on every batch tool. The coerce now JSON-parses string-typed arrays/objects, and the schema fixup also widens `number`, `array`, `object`. Boolean coercion also accepts `on`/`y`/`si`/`sí`.
- **`restore_binary_sections`** matched the first `End` after `Begin Form` as the injection point. Forms with embedded subforms (their own nested `Begin Form ... End`) had `PrtMip` / `PrtDevMode` / `NameMap` injected inside the subform, corrupting the result on `ac_set_code`. Now tracks full block depth and injects at the outermost End.
- **`write_tmp`** used `errors="replace"` for ANSI codepage writes (`.bas` modules) — a non-cp1252 character (emoji, asian, `✓`) was silently replaced with `?`. Now `errors="strict"` and the resulting `UnicodeEncodeError` carries a concrete snippet of the offending text.
- **`access_compile_vba`** accepted a `timeout` parameter but never used it. Now controls the watchdog grace window (default 2s, clamped to 1–30).

### Fixed (medium)
- VBE read operations (`ac_vbe_get_lines`, `get_proc`, `module_info`, `find`, `search_all`) now close the form/report Design view before reading the CodeModule. Skipping this could surface as `Catastrophic failure` (-2147418113) when the same object was open in design mode.
- `ac_vbe_replace_lines` no longer calls `cm.DeleteLines(start, 0)` when the count clamps to zero (raised in VBE); error message now lists separate upper bounds for replace/delete vs pure insert.
- `ac_vbe_patch_proc` normalizes `find_text`/`replace_text` line endings to CRLF before the exact-match check (callers commonly send LF and were always falling through to the ws-normalized fallback), and warns when `find_text` appears more than once (only the first occurrence is replaced).
- `_proc_kind` no longer silently picks the first matching kind when a procedure name resolves to multiple kinds (a class with both `Property Get Foo` and `Property Let Foo` is normal VBA). It raises a descriptive error so the caller can disambiguate.
- `set_db_property` / `set_field_property` infer `dbDouble`, `dbDate`, `dbSingle`, `dbMemo` for float/datetime/long-string values. Previously these fell to `dbText` (stored as string).
- `_eval_via_temp_module` pre-binds `temp_name` to avoid `UnboundLocalError` in the cleanup `finally` if creation fails before `comp.Name` is read.
- Compile watchdog captures up to 3 dialog screenshots / texts and the caller picks the last one — the first dialog is often a benign "Save changes?" and the real compile error came last (and used to be discarded).
- `ac_create_relationship` validates that local/foreign fields exist on the referenced tables before `Append`, so the error names the missing field instead of a cryptic DAO message.
- `_check_module_health` and `module_info` regex now recognize `Public Static Sub`/`Function`/`Property`.
- `decompile_compact` resets `_Session._pid` and `_attached` when killing the spawned process, keeping the `quit()` fallback consistent.

### Fixed (low / hardening)
- `read_tmp` tries UTF-8 before cp1252 (cp1252 single-byte never raises and was masking real UTF-8 files as mojibake).
- `_invoke_app_run` validates `len(args) <= 30` explicitly instead of producing a confusing InvokeTypes failure via negative-multiplier padding.
- `_split_code_behind` matches `CodeBehindForm` only at the start of a line to avoid false positives from property values containing that literal.
- `_SQL_LINE_COMMENT` / `_SQL_BLOCK_COMMENT` removed (dead code) — the destructive guard already uses `_sql_effective_prefix`. `SELECT … INTO` (make-table) now flagged as destructive.
- `ac_create_database` rejects paths without `.accdb` / `.mdb` extension.
- `relink_table` UID/PWD detection uses a parameter-boundary regex (`(^|;)UID=`), not a substring check.
- Linked-table count query escapes `]` in table names by doubling.
- `compact_repair` cleans up the orphaned `_compact_tmp.accdb` if rollback succeeds.
- Safe-args logging in `server.py` / `dispatcher.py` guards against non-string `code`.
- `tools.py` docstring now reports 62 tools (was 58).

## 0.7.34 — 2026-05-05

### Fixed
- **`access_list_controls`** silently lost controls inside `Page` / `OptionGroup` containers when any earlier control in the same Page had a multi-line property block (`GUID = Begin … End`, `NameMap = Begin … End`, `ConditionalFormat = Begin … End`, etc.). The depth counter inside a control's body matched plain `Begin <Type>` but not `Property = Begin`, so the property's closing `End` was decremented without ever being incremented — the enclosing control was closed prematurely, and every control that came after it inside the Page was never enumerated. The form-level loop already handled this; the per-control loop now mirrors it.

  Visible symptom: `access_list_controls` reported a TabControl Page as a 15-line empty stub even though the Page actually contained dozens of controls. Fixed in `mcp_access/controls.py:_parse_controls`.
