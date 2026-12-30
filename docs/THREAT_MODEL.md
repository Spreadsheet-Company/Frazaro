# THREAT MODEL — SEC.0

*What a program may reach; what a phrasebook may reach; who is trusted at
each layer; what "zero-trust runtime" actually promises today versus what
an IT reviewer will assume it promises. Written from reading the real
dispatch code (`VLA_Interpreter.bas`, `VLA.bas`), not from the roadmap's
own secondhand description of it — every claim below is cited by file and,
where useful, by line, and marked CONFIRMED (read directly, or reproduced)
or OPEN QUESTION (named, not yet resolved) rather than asserted either way.
`SEC.1`–`SEC.3`, `SEC.6` all depend on this document existing; nothing here
is itself a fix — this is the artifact `SEC.0` asks for, no more.*

---

## 0. The one thing to get right before anything else

**"Zero-trust runtime" (`IN.9`, `BETA_REARVIEW.md`) does not mean what an
IT reviewer will assume it means.** IN.9's own text: the interpreter is the
default runtime specifically because it needs *"no VBProject trust"* — it
runs VLA source directly against a live workbook, generating no VBA code,
so the Trust Center's "Trust access to the VBA project object model"
setting is never required. That is the *entire* claim: no macro-trust
prompt at install/first-run.

An IT reviewer hearing "zero-trust runtime" will very plausibly assume the
modern security-architecture sense instead — nothing is trusted by
default, every capability is explicitly granted, least privilege
throughout. **That is not true today**, per every finding below. This gap
— between "doesn't need a Trust Center prompt" and "verifies every
capability before granting it" — is this document's own single most
important finding, because it is the one a procurement conversation is
most likely to walk into blind.

---

## 1. What a program may reach — the real object-model surface

Confirmed by reading `VLA_Interpreter.bas` directly. Four tiers, in
increasing order of how ungoverned they are.

### 1.1 Native dispatch (bounded, enumerated, safe)

A fixed, hand-written list of Excel object-model members and six "place
helpers" (`Range`/`Cells`/`Rows`/`Columns`/`Worksheets`/`Workbooks`),
called directly as native VBA, never through reflection:

- The six place helpers (`EvalDynamicHead`, ~line 1690) — called
  unqualified (`Range(...)`, not `Application.Range(...)`) because
  `CallByName(Application, "range", ...)` is documented to fail against
  Excel's parameterized default members (a real, live-found gap, not a
  guess — see the comment at `VLA_Interpreter.bas:1677`).
- `Application.WorksheetFunction`'s seven most-used members, dispatched
  natively for the identical reason (`~line 1756`) — CallByName against a
  parameterized member here doesn't raise, it silently returns garbage
  (found live: `sum-of` returned a raw-pointer-shaped number instead of a
  real sum, no error at all).
- `DynamicSet`'s own ~20 named `.`-settable members (`Value`, `Size`,
  `Color`, `Formula`, `Bold`, `Italic`, `HorizontalAlignment`,
  `ColumnWidth`, `ColorIndex`, `NumberFormat`, `LineStyle`, `Hidden`,
  `RowHeight`, `Name`, `FreezePanes`, `WrapText`, plus the five
  bare-dotted-global `Application` members `Calculation`/`CutCopyMode`/
  `DisplayAlerts`/`ScreenUpdating`/`StatusBar` — `VLA_Interpreter.bas`
  ~2301 onward) — census-built from real corpus usage, not designed
  up front (`IN.3`'s own history note names the exact live incidents that
  grew this list one member at a time). `G-FORMAT` slice 1 added five,
  each a formatting property with no effect beyond the cell it styles:
  `Underline`, `Strikethrough`, `VerticalAlignment`, `IndentLevel`,
  `Orientation` (mirrored on the read side), and taught the existing
  `Borders` read to honour its one index argument instead of ignoring
  it. No method was added — the outline border is four edge writes, not
  `Range.BorderAround`. `G-SORTFILTER` added one settable member,
  `Worksheet.AutoFilterMode`, which Excel lets a program set to `False`
  only — it takes a sheet's filter buttons away and shows every row, and
  changes no cell — plus three reads, each navigation to cells already on
  the sheet: `Range.Columns(n)` (a sort key), `Worksheet.UsedRange`
  ("Sort this sheet") and `Range.SpecialCells(type)` ("Copy only the
  visible cells of"). It widened two existing named-argument calls
  rather than adding methods: `Range.Sort` takes an optional second key
  (`Key2`/`Order2`) and `Range.AutoFilter` an optional second condition
  (`Operator`/`Criteria2`). Turning filter buttons on is a runtime
  helper (`VlaAddFilters`, tier 1.3), not a new member, because
  `Range.AutoFilter` with no arguments is a toggle and the helper exists
  to make "add" never take them away. `G-TEXT` slice 1 added no member:
  it widened `Range.Replace` with optional `LookAt`/`MatchCase`, so the
  phrasebook's Replace no longer inherits whatever the last Find used,
  and its text sentences are one runtime helper (`VlaTextInRange`, tier
  1.3) that writes only cells already holding text, in the range the
  sentence names. That helper writes `Value` itself, so it carries
  `SEC.4`'s rule itself - text that would start with `=`/`+`/`-`/`@` is
  written behind an apostrophe - because the runtime must compile alone
  in a user's workbook (since `SEC.26` the rule's general form,
  `VlaValueAsWritten`, is the runtime's own; this helper keeps its
  writing of it, since it also asks Excel whether the text read back as
  text).
  Slice 2 added no member either: `VlaTextBeside` and `VlaTextPad` compute
  on values, and `VlaJoinRange` reads the cells of the range the sentence
  names (a column only as far as its used range) and writes nothing.
  Slice 3 added none, and closed a path around `SEC.4`: the phrasebook's
  Replace was `Range.Replace`, which enters every changed cell again as if
  typed, so a value that came to start with `=` became a live formula.
  Replace is now `VlaReplaceInRange` (tier 1.3). It changes constant cells
  only and writes them as `Value`, never `Formula`. A result starting
  `=`/`+`/`-`/`@` that is not a plain number is written behind an
  apostrophe, carried in the helper itself as slice 1's rule is. Formula
  text changes only through the sentence that says `in the formulas of`.
  Until `SEC.19` that was `Range.Replace` on the formula cells alone, let
  stand as the reach `put formula … into cell …` already gave a program;
  once `SEC.15` refused that reach by name, the sentence was a way around
  it (`LEN` replaced by `WEBSERVICE`). The helper now works out each
  changed formula itself, the match found as the values sentence finds it,
  scans every one before the first is written and writes each through
  `VlaSetFormula`, so what is scanned is what is written and a refusal
  changes nothing. The `Range.Replace` member itself, which a raw form
  reaches under Interpret (`(. r replace :what … :replacement …)`), was
  Excel's own Replace until `SEC.22` and passed neither `SEC.4`'s rule nor
  `SEC.15`'s scan. It is `VlaReplaceInRange` now, its kind `"all"`: the
  formulas planned and scanned before any cell is written, then the values
  changed under the rule, then the formulas written, with the member's
  `LookAt` and `MatchCase` honoured. No shipped line calls Excel's
  Replace, and `tools/check_no_network.ps1` fails on one. A compiled
  program still writes the raw form as Excel's call (`SEC.30`, open).
  `VlaSplitColumn` writes its pieces under the same rule and never over a
  cell; `VlaFindText` and `VlaCountText` only read.
- `VlaPutValue` (`SEC.26`, tier 1.3) is the interpreter's value sink, as
  `VlaSetFormula` is the formula sink: the `Value` member writes through
  it, and since `IN.16` so does the one member a set hands an argument,
  `Range` with one: `(set! (. sheet range "b2") v)`, the phrasebook's
  write to a cell of a sheet it names, which the interpreter refused. The
  argument says which cells of the object, as it does on the read side;
  the value is held to the same rule. A set hands no other member an
  argument: it is refused by name, where the argument used to be dropped
  unread and the member set without it.
  What it writes is `VlaValueAsWritten`'s answer, `SEC.4`'s rule over
  everything a value can be: a text with a leading `=`/`+`/`-`/`@` is
  written behind an apostrophe; so is each such text of a list, of one
  dimension or two; and a cell or a range handed as the value is read for
  its values first. Until `SEC.26` the rule (`NeutralizeFormulaInjection`,
  in the interpreter) read a single text only: a list went to Excel
  unread, and a cell handed as the value stopped the run. `VlaSlabWrite`,
  for-each-row's write-back on both backends, holds its slab to the same
  rule. `tools/check_no_network.ps1` lists every value write in the
  interpreter and the runtime with the reason it cannot make a formula,
  and fails on a new one. A compiled program writes its values itself
  (`SEC.30`, open). A full-width `＝` begins no formula on an Excel in
  English, measured 2026-12-11; on one in an East Asian language it is
  unmeasured (`SEC.34`).
- `VlaSetFormula` (`SEC.15`, tier 1.3) is the one formula sink on both
  backends: the emitter writes a call to it for `put formula … into …`
  where it wrote `.Formula2 =` itself, and the interpreter's `Formula`
  member calls it. Before writing, it scans the text, whatever it begins
  with, and refuses by name a formula that reaches outside the workbook on
  its own: `WEBSERVICE`, `FILTERXML`, `HYPERLINK`, `RTD`, `IMAGE`,
  `STOCKHISTORY`, the XLM functions that start a program or a DLL (`CALL`,
  `REGISTER`, `REGISTER.ID`, `EXEC`) or hold a DDE conversation
  (`INITIATE`, `EXECUTE`, `POKE`, `REQUEST`), `SEND.MAIL`, Sheets' `IMPORT*`
  and `GOOGLE*` fetches, Calc's `DDE`, and the worksheet DDE link
  `application|topic!item`. A refusal, never an apostrophe: a value
  beginning with `=` is data (`SEC.4`), a formula calling `WEBSERVICE` is
  never data, and marking it as text would hide the planting under a
  green row. Text inside a string literal, a quoted sheet name or a bracket
  group is not a call; a name without `(` after it is not a call. The same
  list, held equal by `tools/check_egress_golden.ps1`, guards `frazaro
  build`'s writer and the web page's download (`build-formula-egress`).
  The list is deliberately wide (the owner's standing rule for the SEC
  tranche); a program that needs one of these functions will have `SEC.7`'s
  capability as its door.
- `VlaOpenWorkbook` (`SEC.20`, `SEC.24`) is a program's one open of a
  workbook, on both backends. It is in the runtime, so a compiled program
  and a standalone export carry it: the sentence `Open workbook …` is a
  call of it by name, which the interpreter answers natively
  (`TryRuntimeHelper`), and `DynamicCall`'s `open` member, a raw
  `(. workbooks open p)`, hands it the receiver; `SEC.8`'s gate stands
  before both in the interpreter, which opens nothing itself. A workbook
  opened by code opens at Excel's `AutomationSecurity`, which starts at
  its lowest setting, so its `Workbook_Open` ran with no prompt on the
  strength of the sentence. The helper raises the setting to by-UI for
  the open, so that the Trust Center answers for the file as it would for
  a person opening it by hand (a trusted workbook's macros run; an
  untrusted one is asked about or opened with them off; one marked as
  from the internet stays blocked), never loosens a session that already
  stands stricter, and gives the setting back, on the failure path too.
  `tools/check_word_automation_security.ps1` holds that the guard stands
  before the open and that neither module has another. `SEC.8` asks where
  the program came from, never what it opens, so it was no answer to
  this. Still at the lowest setting, and open, both behind VBA-project
  trust: the standalone export's open of its own copy (`SEC.23`), and a
  raw `(. workbooks open p)` in a compiled program, which is Excel's own
  call in the program's module (`SEC.30`).

This tier is safe *by construction*: every reachable member is a line of
VBA someone wrote and can audit. It is also, honestly, the smallest tier.

### 1.2 The `CallByName` fallback (unbounded — the real finding)

**STATUS UPDATE (SEC.1 Tier 2, this session, awaiting the owner's own
live verification before this finding is called closed):** the fallback
described below has been removed from `DynamicGet`/`DynamicCall`/
`DynamicSet` (`VLA_Interpreter.bas`). A full-repo census (every
`(. obj member...)` and bare dotted-global shape across `scripts/*.vla`,
`scripts/polyglotta/*.vla`, and the `src/*.bas` test suites) found 25
distinct members still reached only through it — not only the G-TABLES
surface SEC.1's own text anticipated, but also plain cell-`.value` reads
and cross-sheet `.range` lookups the census almost missed because they
appear mainly in the host-test suite, not the shipped corpus text. Each
was promoted to its own fixed, audited native `Select Case` arm (Tier 0
by the same definition as every member already there); anything still
unmatched now refuses in words instead of reaching arbitrary late-bound
dispatch. The audit narrative below is preserved as-is — it is still an
accurate account of how this hole was found and why detection-based
alternatives don't work here, and everything in it up to the removal
itself remains true history.

**CONFIRMED, this is the audit finding the roadmap's own `SEC` section
intro names, verified by reading the code rather than trusted on the
intro's own word:** any member name reaching `DynamicGet`/`DynamicSet`/
`DynamicCall` that is *not* in the native list above (§1.1) falls through
to VBA's own `CallByName(obj, member, ...)` (`VLA_Interpreter.bas:2398`,
`2427`). This is a **heuristic, not a capability gate** — the code's own
comment at `~2057` says exactly that. There is no allowlist and no
denylist: if VBA's own late-bound reflection can resolve `member` against
whatever object `obj` currently is (a `Range`, or `Application` itself,
reached via a bare dotted-global like `application.somemember`), it runs.
A name that doesn't resolve raises VBA error 1004, caught and reported as
"not handled" — a *availability* failure, not a *security* one.

**What this concretely means:** a phrasebook rule that can construct a
dotted-member reference to `Application` (already reachable — see the
five bare-dotted-globals above, which are exactly this shape, just
pre-enumerated) can attempt to reach *any* `Application` member VBA's own
`CallByName` can resolve, not just the ~20 already-known ones. Nothing
in the interpreter distinguishes "a member we've audited and expect" from
"a member nobody has looked at yet." The list in §1.1 grew by live
incident, not by security review — three separate corpus runs each found
a new gap the hard way (`Value`, `Size`/`Color`, `screenupdating`).

**OPEN QUESTION, not resolved here:** the practical ceiling of what
`Application`'s own member surface actually allows (file-system access via
`Application.FileDialog`, `Shell`-adjacent members, etc.) has not been
enumerated. `SEC.1` is the item that turns this heuristic into an actual
capability gate; this document only establishes that no such gate exists
today.

### 1.3 `Application.Run` against `VLA_Runtime.bas` (bounded to one module,
confirmed — narrower than it first looks)

`TryRuntimeHelper` (`VLA_Interpreter.bas:2020`) dispatches "nearly all
`VLA_Runtime.bas` helpers... through ONE mechanism" via
`Application.Run("'" & ThisWorkbook.Name & "'!VLA_Runtime." & MangleIdent(h))`
(`~line 2037`). **Read carefully, not assumed:** the module prefix
(`VLA_Runtime.`) is a hardcoded string literal, never derived from user or
phrasebook input — only `h` (the head symbol, run through `MangleIdent`)
is program-controlled. This means the reachable surface through this
specific mechanism is bounded to `VLA_Runtime.bas`'s own `Public`
procedures, by name, with program-author-controlled arguments — **not**
an arbitrary module or an arbitrary project, and not a path to code
outside this codebase's own already-published surface. Real, but
narrower than "Application.Run" read in isolation suggests.

`OPTIMIZE.3` slice 5 adds the one program-reachable procedure outside
`VLA_Runtime.bas`: a native `Case`, `vlaoptimizecell`, calling
`VLA_Optimize.VlaOptimizeCell` directly and by name, as every native `Case`
does. It is the sentence "Optimize cell C1.", and the Frazaro > Logic Engines
> Optimize Selected Cell button calls the same procedure. Only the
interpreter reaches it: the emitter refuses the call at transpile
(`RefuseInterpreterOnlyCall`, `VLA_ERR_INTERPRETER_ONLY`), so no compiled
program ever calls it. What it does:
- it reads the named cell's own formula, which must be one call to an
  `OPTIMIZE` function;
- it reads that call's arguments from their text and evaluates none
  (since `SEC.35`'s Found 8): a text in quotes, a cell or a range by its
  address, a Table, or a defined name whose formula is an address; any
  other argument is refused. Before, it handed them to
  `Worksheet.Evaluate`, where no cell was calling and the guard let a
  closed function through;
- it runs `OPTIMIZE`, and writes one new sheet of values.

It overwrites nothing, and it never writes a formula: every text value
goes behind an apostrophe, `SEC.4`'s rule, carried by the command itself.
A refusal, or Esc, writes nothing. It adds no reach a program did not
already have: the sentence `put formula … into cell …` already lets a
program write any formula that passes `SEC.15`'s screen, which Excel then
evaluates.

### 1.4 `raw` — the ungoverned ceiling

**CONFIRMED, `VLA.bas:3288`:** `Case "raw": EmitTop = StrLitContent(Nth(lst, 2)) & vbCrLf`.
A `(raw "...")` form's own string content is spliced **verbatim, with zero
validation or transformation**, directly into the emitted VBA module. Once
that module runs, its contents run with full VBA privilege — file I/O,
`Shell`, COM automation of other applications, anything VBA itself can do.
This is real arbitrary-code-execution capability, and it is reachable from
any phrasebook rule whose expansion happens to produce a `(raw ...)` form,
exactly as reachable as any other form in the language.

**No static analysis can ever bound this, by design** — this project's own
already-adjudicated position (`SEC.1`'s own roadmap text): `raw`'s payload
is opaque text, the same way `eval(base64_decode(...))` defeats a source
scanner. This is not a gap to be closed by cleverer detection; it is a
capability that needs **consent**, not analysis. That is exactly `SEC.2`'s
own scope, and exactly why it is scoped as "behind explicit per-phrasebook
consent" rather than "detected and refused."

---

## 2. What a phrasebook may reach, and who is trusted at each layer

**CONFIRMED, the honest finding this section exists to state plainly:**
today, there are no distinct trust layers. A `.vla` file is loaded the
same way regardless of where it came from — the base corpus shipped with
the product, an organization's own internal phrasebook, or a phrasebook
downloaded from a community source all load through the identical
mechanism (`VLA_English.bas`'s vocabulary loader, now `VLA_SentenceEngine.bas`
post-`LX.5`), with no provenance tag distinguishing them and no consent
prompt gating what any of them may contain. A rule using `raw` from a
community-sourced phrasebook loads exactly as silently as one from the
base corpus.

The roadmap's own SEC tranche already names four layers as the *intended*
model, worth recording here as the target this document's findings are
measured against, not as something already built:

1. **Base corpus** — shipped with the product, presumably the
   highest-trust tier by construction (the owner wrote it).
2. **Org phrasebook** — authored or vetted by the organization running
   Frazaro.
3. **Community phrasebook** — sourced from outside the organization,
   lowest presumptive trust.
4. **A `raw`-bearing rule specifically** — a cross-cutting concern
   regardless of which of the above three tiers it appears in, since
   `raw`'s own ceiling (§1.4) is the same no matter who wrote it.

`GO.3` already calls the phrasebook registry "a supply chain" with no
mechanism (per `SEC.3`'s own citation) — this section is that same
observation, grounded in the actual loader rather than the registry
concept.

---

## 3. What this document is not

Not a resolved architecture, and not a vulnerability report — the
roadmap's own `SEC` section intro already draws this line and it is worth
repeating: the `Application`-reachability and `raw`-no-consent findings
above are **audit findings, not confirmed live exploits.** Nothing here
was exploited against a real workbook; everything here was read directly
from the dispatch code and, where the code's own comments already
documented a live incident (`Value`, `WorksheetFunction`, `screenupdating`),
cited to that incident rather than re-asserted from scratch.

Not a complete enumeration of `Application`'s own member surface (§1.2's
own open question) — that is real, uncompleted work, not an oversight.

Not `SEC.1`/`SEC.2`/`SEC.3` themselves — this document is what makes
those items buildable against real findings instead of a restated
intuition; it fixes nothing on its own.

---

## 4. What each downstream `SEC.*` item closes, precisely

- **`SEC.1`** turns §1.2's heuristic (whatever `CallByName` can resolve,
  runs) into an actual capability gate — the roadmap's own adjudication
  already on record: signature/pattern detection over *forms* was
  considered and rejected, because a form's own danger depends on what its
  member-name argument resolves to *at runtime*, undecidable from the
  form's shape alone.
- **`SEC.2`** closes §1.4's consent gap specifically — `raw` behind an
  explicit `requires: capability:raw` declaration and a trust dialog,
  shippable ahead of `SEC.1`'s own full generalization.
- **`SEC.3`** answers §2's own "who do I hold accountable" question once
  `SEC.1`'s tiers exist to attribute an effect to.
- **`SEC.6`** is the point at which this document's own findings get a
  real external security review — gated specifically on §1.2 becoming
  default-deny and §1.4 becoming consent-gated, not before, since
  reviewing a surface that is about to change is reviewing the wrong one.

## 5. A workbook the core reads (`PORT.7`, appended 2026-10-03)

The core (`core/`) reads one kind of file someone else made: the model
`frazaro build --into model.xlsx` adds sheets to. The surface is small and
bounded, and the bounds are in the code, not in a policy. The core reads
the zip's central directory and, of its parts, only the four or five it
must edit (the workbook, its relationships, the content types, the styles,
the cell metadata when there is one); every other part is copied as the
compressed bytes it already is, never decoded. A part inflates to at most
256 MB, a part whose checksum or size disagrees with the directory is
refused, a zip64 archive and an older or encrypted workbook (an OLE
compound file) are refused by name, and a stream that ends early is an
error, never a panic; the decoder is the core's own (`sheet/inflate.rs`),
so no dependency's parser is on this path. No entry name is ever taken for
a path: the core has no file system, and the door writes exactly one file,
the one `--out` names, refusing to replace a file already there without
`--replace`. A sentence that would write into one of the model's own
sheets is refused; the model's cells are read by the host, in formulas,
when the file opens. Nothing here changes §1 or §2: the add-in's surface is
as it was, and the core's wasm build still imports nothing
(`tools/check_core_imports.ps1`).

*Appended 2026-10-03, `PORT.8` slice 8a: the reader.* `frazaro reflect`
widens what the core decodes to every part of a workbook that holds cells:
the workbook part, its relationships, the shared-string table, each sheet
part, each sheet's relationships and the Table parts they name, and each
external link's relationships, for the linked file's name. Styles, the
theme, the calculation chain, comments, drawings and the properties are
still never decoded. The bounds are the same, and in the code: a part
inflates to at most 256 MB and is dropped before the next is read; a
checksum or size that disagrees with the directory is refused; and the XML
cursor (`core/src/reflect/cursor.rs`) is a forward scan over the subset
sheet XML needs, which refuses a `DOCTYPE` or `ENTITY` declaration
outright, so that no entity is ever expanded, refuses markup that never
closes, and passes over everything it does not know unread. Nothing is
written: the door prints text. A relationship's target is resolved as a
path inside the package only (`..` cannot leave it), and an external link's
target is read for its file name alone and never opened: the core has no
file system, and the door reads the one file it was given. `--counts`
prints counts and times and no cell's content, for a measurement over a
confidential model. *Appended 2026-10-04, slice 8c:* `frazaro diff` reads
two files the same way, one sheet of each at a time, and prints what
differs between them; the same parts, the same bounds, nothing written,
and its `--counts` prints counts alone. *Appended 2026-10-05, slice 8d:*
`frazaro audit` reads one file the same way into an index of every cell,
as `--cone` does, and prints the audit list's findings; the same parts,
the same bounds, nothing written, and its `--counts` prints the six
counts alone. *Appended 2026-10-05, slice 8e:* an OpenDocument `.ods`
file is read the same way, its `mimetype` entry and its `content.xml`
(held whole, since it holds every sheet) under the same bounds and the
same cursor; its styles, settings, manifest and metadata are never
decoded, and a link's file is read for its name alone. *Appended
2026-10-05, slice 8f:* the web page reads a workbook too, one the person
picks: the browser's file reader hands the bytes to the module's memory,
the same reader runs there under the same bounds, and the lines come back
as a record; nothing is fetched, nothing is written, and the file never
leaves the browser. The C linkage gains three functions
(`frazaro_reflect`, `frazaro_audit`, `frazaro_diff`) and no capability,
and the module's import section is still empty.

*Appended 2026-10-22, `KERNEL.57`: the looks.* Under `--looks` the reader
decodes more of a file, read for the looks the record prints and nothing
else: of a package, the styles part and the theme part; of an OpenDocument
file, `styles.xml` and `settings.xml` beside `content.xml`. Each is read
under the same bounds and through the same cursor, which refuses a
`DOCTYPE` or an entity. What comes of them is data: a format's properties,
a color, a width, a height, a sheet's gridlines, and a number format's code
as text, printed as the file holds it and never run; a load refuses a code
the language does not draw. The relations without the flag read no more
than before. The page's Reflect pane prints the looks too, and the C
linkage gains one function (`frazaro_reflect_looks`) and no capability; the
module's import section is still empty.

*Appended 2026-11-01, `KERNEL.58`'s fourth slice: a conditional format.* `--looks` reads
two more places of the parts it already reads: the styles part's differential formats,
and each sheet part's `conditionalFormatting` elements and its extension list, of which
it reads the conditional formats and passes over the rest whole. What comes of them is
data, as above: a format's properties, a range, and a rule's formula as text, printed as
the file holds it and never run by the reader or a door. A person loading those rows
gives the formula to the machine, which computes it as it computes a formula in a cell,
under the same bounds and refusing the same calls, and whose answer no cell can read.
So a rule that reads a hidden sheet or spells a game's state is printed where it stands,
and `diff`, `audit` and `--cone`, which see no look, do not see it (the item's *Found*).
The writer writes a rule's formula through the same escapes as a cell's, and leaves out
whole what a file cannot spell, a sheet's last frame and another workbook, rather than
write what would cost the file a repair. No capability is added, and the module's import
section is still empty.

*Appended 2026-11-01, `KERNEL.58`'s fifth slice: a conditional format in an OpenDocument file.*
`--looks` reads two more things of `content.xml` and `styles.xml`, which it already reads: a
cell style's `style:map` and a table's `calcext:conditional-formats`. What comes of them is
data, as a package's: a range, a format and a rule's formula as text, printed and never run.
Asking whether a load would compute a rule parses its text and looks each name up in the
library, which runs nothing, and a rule that would be refused is left out and counted, of a
package and of this file alike. No capability is added, and the module's import section is
still empty.

*Appended 2026-11-01, `KERNEL.58`'s sixth slice: a merged range.* `--looks` reads the `ref` of a
`mergeCell` and the spans of a cell, which it passed by, as rectangles, data printed and never run;
one a load would refuse is left out and counted. Each is held against those before it by the index
a fill's rectangles use: a package of a million of a row each, 34 MB, reads through the door in 1.4 s,
and one of a million of 1,024 rows side by side, which that search reads most of, in 9.4 s (*measured*).
A record prints each as a row, and each of a range's cells a rule's row only while its sheet's merged
cells by its rules are at most the 1,048,576 cells rules may answer for, so that a merge of the whole
sheet in a file of three rows costs a record one row and not seventeen billion. No capability is added,
and the module's import section is still empty.

*Appended 2026-11-02, `KERNEL.58`'s seventh slice: the kinds no formula says.* `--looks` reads what a
color scale, a data bar, a set of icons, a rank and an average say beside a rule's element, and
LibreOffice's twins of them. What comes of them is data, printed: a stop's text and a color. A stop may
hold a formula: a load parses it and nothing runs it, so that it reads no cell and calls no function, and
the writer writes it through a value's escapes, a file's attribute where a rule's formula is an element's
text. Each is bounded as a row is: a rule of these plans nothing and answers for no cell, however wide its
range. No capability is added, and the module's import section is still empty.

*Appended 2026-12-17, `PORT.19`: the reader under git.* With two settings a person types, git runs
`frazaro diff --git` and `frazaro reflect --git` on every workbook a command of git's shows, a
stranger's that was just pulled among them, with nothing asked. The reader is the same, under the
same bounds. Three things are new. A text is printed to a terminal that nobody chose to open it in,
so under `--git` each row is one line and the characters that could command a terminal or turn a
line's direction are spelled out (`_x001B_`); without the word they are printed as the file holds
them, for a program. The file is named by the path git gave and a refusal never stops git's answer
for the other files. And the settings are the person's own: a repository can say which of its files
are workbooks and can never name the command, which is git's rule and not this door's. The door
reads the two files git hands it, runs no program, and writes nothing.

## 6. What a formula may reach (`SEC.35`, appended 2026-12-18; a guard built the same day, the item open)

Sections 1 to 4 ask what a program and a phrasebook may reach, and each gate
they name stands where a program runs or a phrasebook loads. A formula is
neither. Excel lets a cell of any open workbook call a public function of a
loaded add-in by its name, and until `0.16.0` Frazaro's modules were not
written against that: 261 of the 325 public functions of the modules that
ship took only arguments a cell can hand over, and no entry asked who was
calling. Measured 2026-12-18 on the development workbook: a formula typed
into a new workbook called the loader's reader of a text file and showed a
file of the Windows folder in the cell. By a reading of the code, other
entries wrote the list of files Excel opens at every start, loaded a
phrasebook from a path the formula named, and handed a text to the
interpreter as an expression.

**The rule since `0.16.0`.** A public function a cell can call, in a module
that ships, is one of five things. A *worksheet function*, meant for cells:
`SQL`, `DATALOG`, `PROLOG`, `OPTIMIZE` and its other spelling,
`OPTIMIZE_STATUS`, `OPTIMIZE_VIOLATIONS`. *Closed:* its first statement asks
the guard (`VLA_Provenance.VlaClosedToCells`), which raises a refusal where
Excel says a cell is calling, so the cell shows `#VALUE!` and the entry has
done nothing. *Silent:* it leaves with no answer when a cell asks; two, the
readers of the last refusal, which a worksheet function's own run may read.
*Quiet:* along its calls it reaches nothing outside its arguments (no file,
no registry, no workbook, no other program, no dialog, none of Excel's
objects) and keeps nothing between calls. Or *open by a written reason*,
each on a list in the check. `tools/check_sec35_cell_callers.ps1` holds the
rule: a new public function that is none of the five fails it, and so does
an open function that reaches a closed one.

**Who is trusted at this layer.** The workbook that holds the formula holds
no macro, so Excel's macro settings are not asked about it, and the person
who opens it runs no program. The guard trusts one thing, Excel's own word
for who is calling (`Application.Caller`, a range when a cell's formula
calls). It trusts no argument, asks no setting and has no switch.

**What it does not cover.** (1) The guard sees a cell. Who Excel says is
calling when the formula stands in a defined name, a conditional format or a
validation rule is not measured yet, and a caller that is no range passes.
(2) A shape or a button on a sheet of a workbook that arrives can be given a
public procedure of a loaded add-in to run when it is clicked, and a click
is no cell. Frazaro's own sheet buttons arrive the same way, so the guard
cannot tell the two apart; closing it needs each door of Frazaro's own to
mark itself. Whether such a workbook keeps the assignment with no macro in
it is not measured. (3) The functions open by a reason, the largest group
fifteen helpers of compiled programs whose text is copied into a person's
workbook, where no guard stands beside it: through them a cell can read the
trace of a run while tracing is on, and the step a compiled run last stopped
at. (4) Of the two entries the item named for their shape, the reader of a
file keeps it for now and still takes any path, behind the guard. The
writers of Excel's auto-load list take none (built with `SEC.33`): each
acts on the add-in's own file alone, its work in a procedure handed the
registry as an object, which a text is not thought able to carry. So a
click that runs one, which (2) leaves open, registers or unregisters that
file and no other. Until (1) and (2) are measured
the bound outside the product stands: an add-in that is not loaded answers
no formula. The item's record (`BETA_REARVIEW.md`) holds the inventory, what
is unmeasured and each remainder's cost.
