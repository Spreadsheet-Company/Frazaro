# THE GRAMMAR SINCE-LEDGER

*CO.6. One question, answered per form: **which release did this first
work in?** `CO.4` made versions orderable and `SD-14` says what each number
means; neither says when any particular thing you can say became sayable.
Without that, an author writing `F.10`'s `requires: version:X` is guessing
at X, and a version number alone is a loose gate — `SD-14`'s `MINOR` fires
for a new ribbon button (`GO.6`) exactly as readily as for a new grammar
rule, so "this build is ≥ 0.6.0" implies nothing about any specific form.
This file is what makes the gate tight.*

---

## The rule

1. **It records when a form first WORKED, not when it was first spelled.**
   These come apart, and the founding case is in the seed below.
   `paint cell {r:text}` shipped in `0.5.0` and `0.5.1` and never worked
   once: it called `vlacolr`, a name that resolves nowhere in the shipped
   modules, and carried no cell slot at all, so it could not have painted
   a cell even with the spelling fixed (`AS.1`'s own finding, `0.5.2`).
   It is therefore recorded at `0.5.2` — the release where the corrected
   `paint cell {r:cell} {e:expr}` first did something — and not at `0.5.0`.
   Recording the earlier date would tell an author their phrasebook runs
   on `0.5.0`, which is false, and this file exists to answer exactly
   that question. `SD-4` is untouched by this: it governs what a shipped
   spelling may be changed to, which is a different question from what a
   compatibility check should report.

2. **Append-only.** Once a row carries a `since:`, that value never
   changes — `SD-9`'s never-re-mint discipline at form scale. A wrong
   `since:` is not a cosmetic error: it is frozen, and it makes a
   `requires:` gate reject builds that would have run the phrasebook
   fine. This is why the seed below was verified against source history
   rather than taken from the generated artifact (see *How this was
   seeded*).

3. **A retired form keeps its row** and gains an `until:`. Retirement
   itself is `CO.1`'s refusal path; this file only records the dates.
   **A rule whose sentences a function phrase now carries** (`LX.14`) is
   not retired: its sentences work as they always did, through a general
   rule and the phrase. Its row keeps its date and gains `carried-by:`
   naming the phrase, or several joined by ` | `, and
   `check_grammar_since.ps1` fails a `carried-by:` that names no live
   phrase. A carried rule that never reached a release has no row to keep:
   its row goes, as `G-PROLOG` slice 2's four did, and the phrase's own row
   dates its sentences.
   **A rule widened where it stands** (`G-PARAPHRASE`) is the same case: its
   pattern gains an optional word or an alternative (`work on sheet
   {s:sheet}` became `work on [sheet|tab|worksheet] {s:sheet}`), every
   sentence it took it still takes, and the rows here are keyed on a
   pattern's text. The shipped pattern's row keeps its date and gains
   `carried-by:` naming the wider pattern, which has a row of its own at the
   release the new wordings first worked in. So a `carried-by:` names a live
   phrase or a live rule, and the check fails one that names neither. A
   rule widened before it reached a release has only its wider row.

## How this was seeded, and how to reproduce it

Two inventories, dated by presence at each release tag (`v0.5.0`,
`v0.5.1`), which are immutable — a GitHub ruleset forbids moving or
deleting `v*`, so the mapping cannot silently shift underneath this file.

- **Phrasebook rules** — the inventory comes from
  `scripts/polyglotta/english_expanded.vla`, the generated artifact
  `check_rule_coverage.ps1` already reads *instead of* `english.vla`,
  because the source undercounts: three rules here
  (`hide the total row of table`, `show the total row of table`,
  `set style of table`) are generator-emitted and appear in no source
  file at all.
- **Core dispatch arms** — from
  `tools/check_emitter_coverage.ps1 -ListArms`, which is that script's
  own `Get-CaseArmGroups` over its own six named dispatch functions. The
  switch was added for this file rather than copying the parsing into a
  seeder, because a second copy of subtle parsing is the divergence this
  project keeps paying for. A comma-grouped arm (`Case "exit-for",
  "exit-do"`) stays one row joined by `|`, matching how that script
  already reports it: this ledger dates a code path, not a spelling.
  `-SourceDir` points the same parser at a tag extracted to a temp
  directory, which is how the historical columns were taken.

**Two traps found while seeding, both of which would have frozen wrong
dates into an append-only file:**

- **The generated rule artifact is not safe for historical seeding.** At
  `v0.5.0` `english_expanded.vla` carried 147 rules and at `v0.5.1` it
  carried 150, which reads as three rules added in `0.5.1`. It is not:
  `english.vla`'s own rule membership is **identical** between those two
  tags. The `v0.5.0` artifact was simply stale — `0.5.1`'s release notes
  record both the re-export and the staleness stamp that had been
  ignoring whitespace. Seeding from `git show <tag>:…english_expanded.vla`
  would have stamped `show every …` / `show everyone who reports to …`
  as `since: 0.5.1` when they were sayable in `0.5.0`, permanently.
  **The inventory comes from the artifact; the dates come from source.**
- **Source alone undercounts**, per the generator-emitted three above —
  which is why the inventory cannot come from source either.

## Maintenance

This file is maintained by hand at release time: **adding a form means
adding its row in the same commit.** That discipline is no longer
enforced by review alone —
[`tools/check_grammar_since.ps1`](../tools/check_grammar_since.ps1)
(`F.10`, which is this ledger's first real consumer) fails when a live
form has no row here, so a new form cannot reach a release undated.

It takes both inventories from the scripts that already own that
parsing rather than re-deriving either: `check_rule_coverage.ps1
-ListRules` for the 150 phrase rules and `check_emitter_coverage.ps1
-ListArms` for the 128 dispatch arms. Since `LX.14` it takes a third the
same way, the function words and phrases: `check_engine_call_names.ps1
-ListFunctionWords` for the engine's seeding and `check_rule_coverage.ps1
-ListPhrases` for `english.vla`'s directives. `-ListArms` was added for the
seed above; `-ListRules` was added for the checker, and both for the
same stated reason — a second copy of subtle parsing is the divergence
this project keeps paying for, and the rule-pattern reader had already
been silently broken for two weeks by exactly that class of drift.
Each script's default output was diffed byte-for-byte against a
pre-change baseline when its switch was added.

**A new ARM is not the same as a new FORM** — `IN.15`, `0.5.3`, is the
case that shows it, and it is rule 1 read in the other direction.
Sixteen `TryRuntimeHelper` arms (`vlacolor`, `vladictget`, and the
fourteen pivot helpers) appeared in the live inventory that release and
are dated **`0.5.0`**, not `0.5.3`. They are dated to the release they
first *worked* in, and every one of them worked in `0.5.0`: they were
reachable then through `TryRuntimeHelper`'s generic `Application.Run`
tier, which returns a helper's value perfectly well. What `IN.15`
changed is where a *refusal* goes — `Application.Run` never propagated
one — so what gained a date here is the dispatch mechanism, not the
sayability of the form. Dating them `0.5.3` would tell an author their
phrasebook needs `0.5.3` when it ran on `0.5.0`, which is precisely the
frozen-wrong-`since:` failure rule 2 exists to prevent. Verified, not
assumed: all sixteen are present as `Public` procedures in
`VLA_Runtime.bas` at the immutable `v0.5.0` tag.

**What the ratchet does not do**, because nothing can: check that a
date is *correct*. That is why the seed was verified against source
history rather than the generated artifact, and why rule 2 above makes
these rows append-only. It answers one question — does every live form
have a row — and its baseline is `0` undated, a ceiling with no honest
reason to rise. Rows with no live form are *reported and not failed
on*: a retired form keeps its row and gains an `until:` (rule 3), so an
extra row is legal.

---

## Snapshot

Taken 2026-09-07, during `0.5.2`'s development — `0.5.0` and `0.5.1` were
the tagged releases at the time.
**150 phrasebook rules, 128 core dispatch arms, 278 rows.** Every entry
below was present at `v0.5.0` except the one marked `0.5.2`.

*Appended since the snapshot:* thirty-five phrasebook rows marked
`0.5.6` — `G-FORMAT`'s first slice (`pareto.txt` §5, the cosmetic
layer, seventeen) and its second (§6's number formats and border colour,
eighteen), each added in the same change as its rules, per *Maintenance*
above — and one core dispatch arm, `TryRuntimeHelper vlanumberformatcode`,
the second slice's new runtime helper, dated `0.5.6` because the helper
itself is new that release (unlike *A new ARM is not the same as a new
FORM*'s sixteen, which only moved). Two
of them (`add borders to every cell in …`, `clear fill-color of …`) are
`SD-19` siblings of vague shipped spellings, which keep their own `0.5.0`
rows unchanged: the sibling is a new form, not a re-dating of the old.
Then thirteen more phrasebook rows marked `0.5.6` — `G-SORTFILTER`
(`pareto.txt` §8, sorting and filtering) — and four core dispatch arms,
`TryRuntimeHelper vlaaddfilters`, `vlacolumninrange`,
`vlafiltercriterion` and `vlafilterfield`, its four new runtime helpers,
each new that release.
`clear filter condition/s` is the `SD-19` sibling of `show all rows`, whose
`0.5.0` row stands, the same way.
Then four phrasebook rows marked `0.6.0` — `G-PROLOG`'s first slice
(`scripts/pareto_logic.txt` §1, one rule sentence and three questions) —
and one core dispatch arm, `TryRuntimeHelper vlatablearguments`, that
slice's one new runtime helper, new that release. These four are the
first rows whose pattern carries a `{:conditions}` slot, `SD-16`'s third
built-in sub-grammar, and `{:role}` and `{:relation}` slots; the ledger records the form,
not the machinery, so the slots need no rows of their own.
Then `G-PROLOG`'s second slice replaced those four rows, before `0.6.0`
was tagged, with two: `write in cell {r:cell} that {h:clause}` and `show in
cell {r:cell} {q:question} by applying …`, the first rows carrying
`{:clause}` and `{:question}`, `SD-16`'s fourth and fifth built-in
sub-grammars. The four were **removed**, not given an `until:` — the
owner's call. Rule 1 records when a form first worked *in a release*, and
these never did, so a row saying `0.6.0` for them would tell an author
something false; rule 2's append-only protects released dates, which these
were not. Every sentence the four accepted is accepted by the two, with the
same meaning.
Then ten phrasebook rows marked `0.7.0` — `G-TEXT`'s first slice
(`pareto.txt` §12, text changed in place: upper and lower case, capitalizing
each word, extra spaces and non-printing characters, each on a range and on a
column) — and two core dispatch arms, `TryRuntimeHelper vlatextinrange` and
`vlatextop`, its two new runtime helpers, each new that release. The same
slice pinned `replace-in`'s `LookAt` and `MatchCase`, which changes no
form, so the two `replace … with …` rows keep their `0.5.0`.
Every row dated `0.6.3` here was re-dated `0.7.0` on 2026-09-26, when the
owner renamed that release before it was tagged: rule 2 guards released
dates, and `0.6.3` never shipped.
Then twelve more phrasebook rows marked `0.7.0` — `G-TEXT`'s second slice
(text in a variable: before and after a marker, characters, padding, a
range or column as one list, and slice 1's changes made to a value) —
and three core dispatch arms, `TryRuntimeHelper vlajoinrange`,
`vlatextbeside` and `vlatextpad`, each new that release. `first|last {n}
characters of` is the sibling of `first|last {n} letters of`, whose
`0.5.0` rows stand; the sibling is a new form, not a re-dating.
Then one phrasebook row marked `0.7.0` — `OPTIMIZE.3`'s fifth slice, `optimize
cell {r:cell}`, which runs a cell's own `=OPTIMIZE(...)` formula again as a
command — and one core dispatch arm, `TryRuntimeHelper vlaoptimizecell`, the
command itself, new that release.
Then one core dispatch arm marked `0.7.0` — `ExecStmt at-line`, `TER-10`: the
interpreter runs the line marks its Run now asks for, so a stop names its
sentence. `EmitStmt at-line` keeps its `0.5.0`; the form is not new, only the
interpreter's reading of it.
Then eleven phrasebook rows marked `0.7.1` — `G-TEXT`'s third slice
(`pareto.txt` §12 and §13: replace on this sheet and in formulas, split a
column, the row or column of the first cell containing a text, and how many
cells contain one) — and four core dispatch arms, `TryRuntimeHelper
vlacounttext`, `vlafindtext`, `vlareplaceinrange` and `vlasplitcolumn`, each
new that release. The two shipped `replace … with … in range|column` rows keep
their `0.5.0` although their meaning narrowed in the same slice, to values
only (a formula is no longer touched, and a value never becomes one): the
forms are unchanged, and rule 1 dates when a form first worked, which they
did. A phrasebook that means formulas says `in formulas of`, dated `0.7.1`.
`If range … contains …` and `If column … does not contain …` are the core's
condition grammar, which this ledger has no row type for; they are new in
`0.7.1` too.
Then `IN.17`, which changes no row. `TryEvalBuiltin instr` read two
arguments, so under Interpret the core's `contains`, `does not contain` and
`starts with` (VBA's four-argument `InStr`) were wrong until `0.7.1`; under
Compile they worked from `0.5.0`. This ledger has no row type for
conditions, so this note stands in for one. The fourteen `TryEvalBuiltin`
arms keep their `0.5.0` rows, since the arms are not new, only the argument
counts they take.
Then `LX.13`, which changes no row either: a word shaped like a cell is
refused wherever a name is made and wherever a value is read, in every form
that takes one. What narrowed is what may fill those slots, not any form, so
every row keeps its date.
Then five phrasebook rows marked `0.7.1` - `G-FORMULA`'s first slice
(`pareto.txt` §11): a formula into a range, and into rows counted as the
program runs (`to` or `through`); largest and smallest of a range; average,
largest and smallest of a range into a cell; and a range's empty or filled
cells counted. No core dispatch arm is new: the slice rides `set-formula`
and the WorksheetFunction macros already here, plus three phrasebook
macros (`set-formula-rows`, `count-empty-cells`, `count-filled-cells`).
`put sum of range …` keeps its `0.5.0` row beside its new siblings.
Then five phrasebook rows marked `0.8.0` - `G-FORMULA`'s second slice
(`pareto.txt` §11): a range's median, set and put; its standard deviation,
set and put, the reading named at the end (`as a sample` or `as the
population`, Excel's STDEV.S and STDEV.P); and an average over the rows
that match, beside the sum. Four core dispatch arms are new that release
too, `EvalDynamicHead application.worksheetfunction.median`, `stdev_s`,
`stdev_p` and `averageif`: the interpreter refuses a WorksheetFunction
member it has no arm for, so each new macro needed its own. The median is
two new rules, not a new branch of slice 1's `{d:…}` alternations: this
ledger dates a rule by its pattern, and one widened pattern could carry
only one date for branches sayable from two releases.
Then four more phrasebook rows marked `0.8.0` - `G-FORMULA`'s third slice
(`pareto.txt` §11): automatic calculation turned off and on, and
recalculating this sheet or all open workbooks. No core dispatch arm is
new: the slice's one interpreter change is `calculate`, a member among
`DynamicCall`'s reviewed ones, which `check_emitter_coverage` lists no
more than it lists `save` or `activate`; turning calculation off and on
rides `DynamicSet`'s `calculation`, there since `IN.3`.
Then six more phrasebook rows marked `0.8.0` - `G-FORMULA`'s fourth slice
(`pareto.txt` §11, and slice 2's deferrals): the median and the standard
deviation of a range remembered by a name, each set and put; a sum and an
average over the rows that match, put into a cell; and a formula put into
a cell and filled down to the last filled row of a named column. No core
dispatch arm is new, and no interpreter member: the fill-down resizes with
a named row count, which `DynamicNamedCall` has had since `IN.2`, and the
named figures ride slice 2's arms. The median of a name is two rules, not a function word:
this ledger dates rules and arms and has no row for a function word, so a
function word would have been sayable from `0.8.0` with nothing here to
say so.
Then six core dispatch arms marked `0.8.0` - `U.30`: `TryEvalBuiltin abs`,
`day`, `hour`, `minute`, `month` and `year`, what English's `absolute of`,
`day of`, `hour of`, `minute of`, `month of` and `year of` compile to. Each
arm is new that release, and rule 1 dates an arm by when it first worked:
before it, the interpreter answered none of the six, so each word stopped
under Interpret, naming its target. Under Compile each word has worked
since `0.5.0`, where VBA's own function answers it. This ledger has no row
for a function word, so this note stands in for one, as `IN.17`'s does for
a condition.
Then one core dispatch arm marked `0.8.0` - `SEC.15`: `TryRuntimeHelper
vlasetformula`, the runtime's formula sink called by name. No sentence
changed: `put formula … into …` still expands to `(set! (. r formula) f)`,
which both backends now route through the helper; the arm is there so a
phrasebook that calls the helper by name, as the emitted code does, gets
its refusal in words under Interpret (IN.15). What the sink refuses is a
narrowing the release notes say in the user's words, dated by this row.
Then `LX.14`'s second slice: function words and phrases get their own
section, below, with the twenty-one words that already existed dated
`0.5.0` and nine phrases `0.8.0` (`median of`, and `median`, `sum`,
`average`, `largest` and `smallest of range`, `standard deviation of` a
value and of a range `as sample|population`, and `last filled row of
column`). Fourteen rules whose sentences the phrases now carry left the
grammar. The six that reached a release keep their dates and gain
`carried-by:` (rule 3): `put sum of range …`, `put {d:average|largest|smallest}
of range …`, and `set … to` a range's sum, average, largest or smallest, and
its column's last filled row. The eight median and standard-deviation rules
of `G-FORMULA` slices 2 and 4 never reached a release, so their rows are
removed; the phrases' own `0.8.0` rows date the same sentences.
Then thirteen phrasebook rows marked `0.16.0` - `G-TABS`'s first slice
(`pareto.txt` §14, the sheet sentences): a sheet renamed, copied, copied
under a name, moved after or before another, added after or before another,
hidden, shown (`show sheet` and `unhide sheet`, two spellings of one
meaning) and cleared, and two values read after `set … to`, the number of
sheets and the name of this sheet. Two core dispatch arms are new that
release, `TryRuntimeHelper vlasheetcount`, the count's helper, and
`TryRuntimeHelper vlaopenworkbook` (`SEC.24`), the one open of a workbook on
both backends. The seven `TryRuntimeHelper` arms the other sentences ride
keep their `0.8.1`, when `L-SHEET-HELPERS` made them for raw programs: the
sentences are the new forms, not the helpers. `open workbook {p:expr}` keeps
its `0.5.0` row: the sentence is unchanged, and what `SEC.24` changed is
where it leads under Compile, to the guarded open, which the release notes
say in the user's words. `add [new] sheet called {s:sheet}` keeps its
`0.5.0` beside its two new siblings, and still goes to its new sheet, which
they do not.
Then `G-PARAPHRASE`, in the same `0.16.0`: 124 rules widened where they stand
and one new one. A sentence may leave out the word `cell` or `range` before
a reference (`put {e:expr} into|in [cell] {r:cell}`), say `tab` or
`worksheet` where it said `sheet` (`hide sheet|tab|worksheet {s:sheet}`),
and name the sheet it works on or goes to with any of the three words or
none (`work on [sheet|tab|worksheet] {s:sheet}`, `go to ...`, and the new
`switch to ...`, which means what `work on` means). The 111 patterns that
had reached a release keep their rows and their dates and gain `carried-by:`
(rule 3), each beside its wider pattern's `0.16.0` row; the thirteen of
`G-TABS`'s first slice, widened before any release, stand under their wider
patterns alone, still thirteen rows of that slice. `copy cell {a:cell} to
cell {b:cell}` is not widened: its two words are what tell it from `copy
[range] {a:range} to [range] {b:range}`, so its row stands as it was.
Then its second pass, in the same `0.16.0`: fourteen rules widened again
where they stand, the sheet's word optional (`hide [sheet|tab|worksheet]
{s:sheet}`) and `named` beside `called`, each row written under its pattern
as it stands now, since none had reached a release under the first pass's;
and 58 new rules, all at the end of the phrasebook, after every rule that
was there, so that no sentence a release reads is read by one of them
first: a sheet's name said before its word (`hide {s:sheet}
sheet|tab|worksheet`) and the verbs a person tries first (`select`, `use`,
`duplicate`, `remove`, `create`, `write`, `set [cell] {r:cell} to`, `let`,
`bold`, `italicize`, `color`, `fill … with`, `erase`, `insert row`,
`autofit`, `resize`, `freeze`, `save workbook`). Three readings of that
pass are the engine's and have no row here: a word shaped like a cell read
as the cell, the word `range` left out of a function phrase (`sum of
B2:B10`), and `Create a sheet called …` left to the rules.
Then its last, in the same `0.16.0`: one core dispatch arm, `TryRuntimeHelper
vlachecksheetpresent`, the check the phrasebook's `activate-sheet` makes
before it goes to a sheet, so that a sheet that is not there is refused by
name where the run stopped in VBA's own words. No sentence form is new
with it.
Then `AXM.2`, in the same `0.16.0`: a row that says `must` or `should` is a
control, `Cell B9 must equal cell C4.` and `Column G should not contain
"Unpaid".`, which a run checks and reports beside its sentence. Its two
shapes are the engine's and have no row here, as an `If`'s condition has
none: a value, the modal, one of the twenty comparisons a condition makes and
a value; or a range or a column, the modal, `contain` or `not contain` and a
text. The two words are reserved from this release: a sentence that says
either outside quotes is a control, or is refused as one. A sentence that
ends with a question mark is refused as a question from this release, where
every release before read it as its sentence with a period, and `Summary!B9`
is the cell on that sheet wherever a value is read. Three core dispatch arms
are new, `TryRuntimeHelper vlacontrol`, `vlacomparable` and
`vlacontrolunchecked`, the helpers a control's translation calls.
Then `AXM.14`, in the same `0.16.0`: one more core dispatch arm,
`TryRuntimeHelper vlacompare`, the order of two values that a control's
comparison asks, so that two numbers a formula in a cell holds equal, equal to
fifteen significant digits, are equal to a control. No sentence form is new
with it, and an `If` compares as it did.
Then its second slice, in the same `0.16.0`: a control allows a difference,
`Cell B9 must be within 5 of cell C4.` and `Cell B9 should be within 5% of
cell C4.`, the percent a percent of the value after `of`. The shape is the
engine's and has no row here: a value, the modal, `be within`, the difference
allowed, `of` and a value. One more core dispatch arm, `TryRuntimeHelper
vlacontrolwithin`, the helper that control's translation calls. And two texts
a control compares are compared with their capitals set aside, as a formula in
a cell compares them, which is no sentence form.

### Phrasebook rules

```
0.5.0  add [new] sheet called {s:sheet}  carried-by: add [new] sheet|tab|worksheet called|named {s:sheet}
0.16.0  add [new] sheet|tab|worksheet called|named {n:sheet} after [sheet|tab|worksheet] {s:sheet}
0.16.0  add [new] sheet|tab|worksheet called|named {n:sheet} before [sheet|tab|worksheet] {s:sheet}
0.16.0  add [new] sheet|tab|worksheet called|named {s:sheet}
0.5.0  add a row to table {n:text}
0.16.0  add border around [cell|range] {r:range}
0.5.6  add border around cell|range {r:range}  carried-by: add border around [cell|range] {r:range}
0.16.0  add border colored {c:color} around [cell|range] {r:range}
0.5.6  add border colored {c:color} around cell|range {r:range}  carried-by: add border colored {c:color} around [cell|range] {r:range}
0.16.0  add border to [cell|range] {r:range}
0.5.0  add border to range {r:range}  carried-by: add border to [cell|range] {r:range}
0.5.6  add borders colored {c:color} to every cell in [range] {r:range}
0.5.6  add borders to every cell in [range] {r:range}
0.16.0  add filter/s to [cell|range] {r:range}
0.5.6  add filter/s to range {r:range}  carried-by: add filter/s to [cell|range] {r:range}
0.5.0  add {d:rows|columns|filters} of {f:text-list} to pivot {n:text}
0.16.0  add {d:top|bottom|left|right} border colored {c:color} to [cell|range] {r:range}
0.5.6  add {d:top|bottom|left|right} border colored {c:color} to cell|range {r:range}  carried-by: add {d:top|bottom|left|right} border colored {c:color} to [cell|range] {r:range}
0.16.0  add {d:top|bottom|left|right} border to [cell|range] {r:range}
0.5.6  add {d:top|bottom|left|right} border to cell|range {r:range}  carried-by: add {d:top|bottom|left|right} border to [cell|range] {r:range}
0.5.0  add {f:text-list} to pivot {n:text} as {d:sum|count|average}
0.16.0  align [cell|range] {r:range} to {d:top|middle|bottom}
0.16.0  align [cell|range] {r:range} {d:left|right|center/ed}
0.5.6  align cell|range {r:range} to {d:top|middle|bottom}  carried-by: align [cell|range] {r:range} to {d:top|middle|bottom}
0.5.0  align cell|range {r:range} {d:left|right|center/ed}  carried-by: align [cell|range] {r:range} {d:left|right|center/ed}
0.5.0  ask {q:expr} and put answer into {v:var}
0.5.0  band every other row of {r:range} {n:expr}
0.16.0  capitalize each word in [cell|range] {r:range} after any {k:space|non-letter}
0.7.0  capitalize each word in cell|range {r:range} after any {k:space|non-letter}  carried-by: capitalize each word in [cell|range] {r:range} after any {k:space|non-letter}
0.7.0  capitalize each word in column {c:column} after any {k:space|non-letter}
0.16.0  center [cell|range] {r:range}
0.5.0  center cell|range {r:range}  carried-by: center [cell|range] {r:range}
0.5.0  change the source of pivot {n:text} to {r:range}
0.16.0  clear [cell|range] {r:range}
0.5.0  clear cell in column {c:column} row {n:expr}
0.5.0  clear cell|range {r:range}  carried-by: clear [cell|range] {r:range}
0.16.0  clear color of [cell] {r:cell}
0.5.0  clear color of cell {r:cell}  carried-by: clear color of [cell] {r:cell}
0.16.0  clear everything from sheet|tab|worksheet {s:sheet}
0.5.0  clear everything from {r:range}
0.16.0  clear fill-color of [cell|range] {r:range}
0.5.6  clear fill-color of cell|range {r:range}  carried-by: clear fill-color of [cell|range] {r:range}
0.5.6  clear filter condition/s
0.16.0  clear formatting of [range] {r:range}
0.5.0  clear formatting of range {r:range}  carried-by: clear formatting of [range] {r:range}
0.5.0  clear pivot {n:text}
0.5.0  clear status bar
0.5.0  close this workbook
0.5.0  collapse {f:text-list} in pivot {n:text}
0.16.0  convert [range] {r:range} to values
0.5.0  convert range {r:range} to values  carried-by: convert [range] {r:range} to values
0.16.0  copy [range] {a:range} to [range] {b:range}
0.16.0  copy [range] {a:range} to {b:cell} transposed
0.16.0  copy [range] {r:range} to [sheet|tab|worksheet] {s:sheet}
0.5.0  copy cell {a:cell} to cell {b:cell}
0.5.0  copy column widths of {a:range} to {b:range}
0.5.0  copy formatting of {a:range} to {b:range}
0.5.0  copy formulas of {a:range} to {b:cell}
0.5.6  copy only visible cells of [range] {a:range} to [cell] {b:cell}
0.5.0  copy range {a:range} to range {b:range}  carried-by: copy [range] {a:range} to [range] {b:range}
0.5.0  copy range {a:range} to {b:cell} transposed  carried-by: copy [range] {a:range} to {b:cell} transposed
0.5.0  copy range {r:range} to sheet {s:sheet}  carried-by: copy [range] {r:range} to [sheet|tab|worksheet] {s:sheet}
0.5.0  copy row {r:expr} to row {n:expr}
0.16.0  copy sheet|tab|worksheet {s:sheet}
0.16.0  copy [sheet|tab|worksheet] {s:sheet} and call it {n:sheet}
0.5.0  delete blank rows in {r:range}
0.5.0  delete column {c:column}
0.5.0  delete pivot {n:text}
0.5.0  delete row {n:expr}
0.5.0  delete row {r:expr} of table {n:text}
0.5.0  delete rows {a:expr} through {b:expr}
0.5.0  delete sheet {s:sheet}  carried-by: delete sheet|tab|worksheet {s:sheet}
0.16.0  delete sheet|tab|worksheet {s:sheet}
0.5.0  delete {n:expr} row
0.5.0  delete {r:range} and shift cells left
0.5.0  delete {r:range} and shift cells up
0.5.0  email {who:expr} with subject {s:expr} and message {m:expr}
0.5.0  email {who:expr} with subject {s:expr} and message {m:expr} and attachment {p:expr}
0.5.0  expand {f:text-list} in pivot {n:text}
0.5.0  export this sheet as pdf {p:expr}  carried-by: export this sheet|tab|worksheet as pdf {p:expr}
0.16.0  export this sheet|tab|worksheet as pdf {p:expr}
0.16.0  fill {d:down|right} [range] {r:range}
0.5.0  fill {d:down|right} range {r:range}  carried-by: fill {d:down|right} [range] {r:range}
0.5.0  fill {r:range} with a growth series starting at {n:expr}
0.5.0  fill {r:range} with a growth series starting at {n:expr} with step {s:expr}
0.5.0  fill {r:range} with a series starting at {n:expr}
0.5.0  fill {r:range} with a series starting at {n:expr} with step {s:expr}
0.5.6  filter [range] {r:range} to show rows where column {c:column} contains {v:expr}
0.5.6  filter [range] {r:range} to show rows where column {c:column} is {d:greater|less} than {v:expr}
0.5.6  filter [range] {r:range} to show rows where column {c:column} is {v:expr}
0.5.0  fit all columns
0.5.0  fit column {c:column}
0.5.0  fit row {r:expr}
0.16.0  format [cell] {r:cell} as {d:currency|percent|date}
0.16.0  format [cell|range] {r:range} as accounting in {d:dollars|euros|pounds}
0.16.0  format [cell|range] {r:range} as accounting in {d:dollars|euros|pounds} with {n:expr} decimal/s
0.16.0  format [cell|range] {r:range} as general
0.16.0  format [cell|range] {r:range} as number
0.16.0  format [cell|range] {r:range} as number with thousands separators
0.16.0  format [cell|range] {r:range} as number with {n:expr} decimal/s
0.16.0  format [cell|range] {r:range} as number with {n:expr} decimal/s and thousands separators
0.16.0  format [cell|range] {r:range} as percent with {n:expr} decimal/s
0.16.0  format [cell|range] {r:range} as text for new entries
0.16.0  format [cell|range] {r:range} as time
0.16.0  format [cell|range] {r:range} as {d:dollars|euros|pounds}
0.16.0  format [cell|range] {r:range} as {d:dollars|euros|pounds} with {n:expr} decimal/s
0.16.0  format [cell|range] {r:range} as {d:short|long|iso} date
0.16.0  format [cell|range] {r:range} using {n:text}
0.16.0  format [range] {r:range} as percent
0.5.0  format cell {r:cell} as {d:currency|percent|date}  carried-by: format [cell] {r:cell} as {d:currency|percent|date}
0.5.6  format cell|range {r:range} as accounting in {d:dollars|euros|pounds}  carried-by: format [cell|range] {r:range} as accounting in {d:dollars|euros|pounds}
0.5.6  format cell|range {r:range} as accounting in {d:dollars|euros|pounds} with {n:expr} decimal/s  carried-by: format [cell|range] {r:range} as accounting in {d:dollars|euros|pounds} with {n:expr} decimal/s
0.5.6  format cell|range {r:range} as general  carried-by: format [cell|range] {r:range} as general
0.5.6  format cell|range {r:range} as number  carried-by: format [cell|range] {r:range} as number
0.5.6  format cell|range {r:range} as number with thousands separators  carried-by: format [cell|range] {r:range} as number with thousands separators
0.5.6  format cell|range {r:range} as number with {n:expr} decimal/s  carried-by: format [cell|range] {r:range} as number with {n:expr} decimal/s
0.5.6  format cell|range {r:range} as number with {n:expr} decimal/s and thousands separators  carried-by: format [cell|range] {r:range} as number with {n:expr} decimal/s and thousands separators
0.5.6  format cell|range {r:range} as percent with {n:expr} decimal/s  carried-by: format [cell|range] {r:range} as percent with {n:expr} decimal/s
0.5.6  format cell|range {r:range} as text for new entries  carried-by: format [cell|range] {r:range} as text for new entries
0.5.6  format cell|range {r:range} as time  carried-by: format [cell|range] {r:range} as time
0.5.6  format cell|range {r:range} as {d:dollars|euros|pounds}  carried-by: format [cell|range] {r:range} as {d:dollars|euros|pounds}
0.5.6  format cell|range {r:range} as {d:dollars|euros|pounds} with {n:expr} decimal/s  carried-by: format [cell|range] {r:range} as {d:dollars|euros|pounds} with {n:expr} decimal/s
0.5.6  format cell|range {r:range} as {d:short|long|iso} date  carried-by: format [cell|range] {r:range} as {d:short|long|iso} date
0.5.6  format cell|range {r:range} using {n:text}  carried-by: format [cell|range] {r:range} using {n:text}
0.5.6  format range {r:range} as percent  carried-by: format [range] {r:range} as percent
0.5.0  freeze the first {n:expr} rows
0.5.0  freeze top row
0.16.0  go to [sheet|tab|worksheet] {s:sheet}
0.5.0  go to sheet {s:sheet}  carried-by: go to [sheet|tab|worksheet] {s:sheet}
0.5.0  group rows {a:expr} through {b:expr}
0.16.0  hide [sheet|tab|worksheet] {s:sheet}
0.5.0  hide the total row of table {n:text}
0.16.0  indent [cell|range] {r:range} by {n:expr}
0.5.6  indent cell|range {r:range} by {n:expr}  carried-by: indent [cell|range] {r:range} by {n:expr}
0.5.0  insert column before {c:column}
0.5.0  insert row [at] {n:expr=1}
0.5.0  insert {n:expr} rows at row {r:expr}
0.16.0  keep only rows of [range] {r:range} where column {f:expr} is {v:expr}
0.5.0  keep only rows of range {r:range} where column {f:expr} is {v:expr}  carried-by: keep only rows of [range] {r:range} where column {f:expr} is {v:expr}
0.16.0  make [cell] {r:cell} {d:bold|italic}
0.16.0  make [cell] {r:cell} {d:red|yellow|black|blue|cyan|green|magenta|white}
0.16.0  make [cell|range] {r:range} not {d:bold|italic}
0.16.0  make [cell|range] {r:range} {k:uppercase|lowercase}
0.16.0  make [cell|range] {r:range} {k:upper|lower} case
0.16.0  make [range] {r:range} {d:bold|italic}
0.16.0  make [range] {r:range} {d:red|yellow|black|blue|cyan|green|magenta|white}
0.16.0  make a button [called] {c:text} at [cell] {r:cell}
0.5.0  make a button [called] {c:text} at cell {r:cell}  carried-by: make a button [called] {c:text} at [cell] {r:cell}
0.5.0  make a pivot table from {r:range} at {b:cell} called {n:text}
0.5.0  make a pivot table from {r:range} at {b:cell} called {n:text} with rows of {a:text-list} and columns of {c:text-list} and values of {v:text-list}
0.5.0  make cell in column {c:column} row {n:expr} bold
0.5.0  make cell {r:cell} {d:bold|italic}  carried-by: make [cell] {r:cell} {d:bold|italic}
0.5.0  make cell {r:cell} {d:red|yellow|black|blue|cyan|green|magenta|white}  carried-by: make [cell] {r:cell} {d:red|yellow|black|blue|cyan|green|magenta|white}
0.5.6  make cell|range {r:range} not {d:bold|italic}  carried-by: make [cell|range] {r:range} not {d:bold|italic}
0.7.0  make cell|range {r:range} {k:uppercase|lowercase}  carried-by: make [cell|range] {r:range} {k:uppercase|lowercase}
0.7.0  make cell|range {r:range} {k:upper|lower} case  carried-by: make [cell|range] {r:range} {k:upper|lower} case
0.7.0  make column {c:column} {k:uppercase|lowercase}
0.7.0  make column {c:column} {k:upper|lower} case
0.5.6  make range {r:range} {d:bold|italic}  carried-by: make [range] {r:range} {d:bold|italic}
0.5.6  make range {r:range} {d:red|yellow|black|blue|cyan|green|magenta|white}  carried-by: make [range] {r:range} {d:red|yellow|black|blue|cyan|green|magenta|white}
0.5.0  make row {r:expr} a header row
0.5.0  make {a:range} look like {b:range}
0.16.0  move [range] {a:range} to {b:cell}
0.5.0  move column {c:column} before column {d:column}
0.5.0  move range {a:range} to {b:cell}  carried-by: move [range] {a:range} to {b:cell}
0.16.0  move [sheet|tab|worksheet] {s:sheet} after [sheet|tab|worksheet] {t:sheet}
0.16.0  move [sheet|tab|worksheet] {s:sheet} before [sheet|tab|worksheet] {t:sheet}
0.16.0  name [range] {r:range} as {n:text}
0.5.0  name range {r:range} as {n:text}  carried-by: name [range] {r:range} as {n:text}
0.5.0  open workbook {p:expr}
0.16.0  optimize [cell] {r:cell}
0.7.0  optimize cell {r:cell}  carried-by: optimize [cell] {r:cell}
0.16.0  paint [cell] {r:cell} {e:expr}
0.5.2  paint cell {r:cell} {e:expr}  carried-by: paint [cell] {r:cell} {e:expr}
0.16.0  paste values of [range] {a:range} into [range] {b:range}
0.5.0  paste values of range {a:range} into range {b:range}  carried-by: paste values of [range] {a:range} into [range] {b:range}
0.5.0  print this sheet  carried-by: print this sheet|tab|worksheet
0.16.0  print this sheet|tab|worksheet
0.16.0  put formula {f:text} into|in [cell] {r:cell}
0.16.0  put formula {f:text} into|in [cell] {r:cell} and fill down to last filled row of column {k:column}
0.16.0  put formula {f:text} into|in [range] {r:range}
0.5.0  put formula {f:text} into|in cell {r:cell}  carried-by: put formula {f:text} into|in [cell] {r:cell}
0.8.0  put formula {f:text} into|in cell {r:cell} and fill down to last filled row of column {k:column}  carried-by: put formula {f:text} into|in [cell] {r:cell} and fill down to last filled row of column {k:column}
0.7.1  put formula {f:text} into|in range {r:range}  carried-by: put formula {f:text} into|in [range] {r:range}
0.7.1  put formula {f:text} into|in rows {a:expr} to|through {b:expr} of column {c:column}
0.5.0  put sum of range {r:range} into|in cell {c:cell}  carried-by: sum of range {r:range}
0.16.0  put today into|in [cell] {r:cell}
0.5.0  put today into|in cell {r:cell}  carried-by: put today into|in [cell] {r:cell}
0.7.1  put {d:average|largest|smallest} of range {r:range} into|in cell {c:cell}  carried-by: average of range {r:range} | largest of range {r:range} | smallest of range {r:range}
0.16.0  put {d:sum|average} of [range] {r:range} where [range] {c:range} matches {e:expr} into|in [cell] {t:cell}
0.8.0  put {d:sum|average} of range {r:range} where range {c:range} matches {e:expr} into|in cell {t:cell}  carried-by: put {d:sum|average} of [range] {r:range} where [range] {c:range} matches {e:expr} into|in [cell] {t:cell}
0.5.0  put {e:expr} in status bar
0.16.0  put {e:expr} into|in [cell] {r:cell}
0.16.0  put {e:expr} into|in [cell] {r:cell} of [sheet|tab|worksheet] {s:sheet}
0.16.0  put {e:expr} into|in [range] {r:range}
0.5.0  put {e:expr} into|in cell {r:cell}  carried-by: put {e:expr} into|in [cell] {r:cell}
0.5.0  put {e:expr} into|in cell {r:cell} of sheet {s:sheet}  carried-by: put {e:expr} into|in [cell] {r:cell} of [sheet|tab|worksheet] {s:sheet}
0.5.0  put {e:expr} into|in column number {c:expr} row {n:expr}
0.5.0  put {e:expr} into|in column {c:column} row {n:expr}
0.5.0  put {e:expr} into|in range {r:range}  carried-by: put {e:expr} into|in [range] {r:range}
0.8.0  recalculate all open workbooks
0.8.0  recalculate this sheet  carried-by: recalculate this sheet|tab|worksheet
0.16.0  recalculate this sheet|tab|worksheet
0.5.0  refresh every pivot table
0.5.0  refresh everything
0.5.0  refresh pivot {n:text}
0.16.0  remember [range] {r:range} as {v:var}
0.5.0  remember range {r:range} as {v:var}  carried-by: remember [range] {r:range} as {v:var}
0.5.0  remember rows {a:expr} to {b:expr} of column {c:column} as {v:var}
0.16.0  remove duplicates from [range] {r:range}
0.16.0  remove duplicates from [range] {r:range} by column {k:expr}
0.5.0  remove duplicates from range {r:range}  carried-by: remove duplicates from [range] {r:range}
0.5.0  remove duplicates from range {r:range} by column {k:expr}  carried-by: remove duplicates from [range] {r:range} by column {k:expr}
0.16.0  remove extra spaces from [cell|range] {r:range}
0.7.0  remove extra spaces from cell|range {r:range}  carried-by: remove extra spaces from [cell|range] {r:range}
0.7.0  remove extra spaces from column {c:column}
0.5.6  remove filter/s
0.16.0  remove non-printing characters from [cell|range] {r:range}
0.7.0  remove non-printing characters from cell|range {r:range}  carried-by: remove non-printing characters from [cell|range] {r:range}
0.7.0  remove non-printing characters from column {c:column}
0.5.0  remove trailing empty rows and columns
0.16.0  remove {d:underline|strikethrough|borders} from [cell|range] {r:range}
0.5.6  remove {d:underline|strikethrough|borders} from cell|range {r:range}  carried-by: remove {d:underline|strikethrough|borders} from [cell|range] {r:range}
0.5.0  remove {f:text-list} from pivot {n:text}
0.5.0  rename pivot {n:text} to {m:text}
0.16.0  rename [sheet|tab|worksheet] {s:sheet} to {n:sheet}
0.16.0  replace {a:expr} with {b:expr} in [range] {r:range}
0.5.0  replace {a:expr} with {b:expr} in column {c:column}
0.16.0  replace {a:expr} with {b:expr} in formulas of [range] {r:range}
0.7.1  replace {a:expr} with {b:expr} in formulas of column {c:column}
0.7.1  replace {a:expr} with {b:expr} in formulas of range {r:range}  carried-by: replace {a:expr} with {b:expr} in formulas of [range] {r:range}
0.7.1  replace {a:expr} with {b:expr} in formulas on this sheet  carried-by: replace {a:expr} with {b:expr} in formulas on this sheet|tab|worksheet
0.16.0  replace {a:expr} with {b:expr} in formulas on this sheet|tab|worksheet
0.5.0  replace {a:expr} with {b:expr} in range {r:range}  carried-by: replace {a:expr} with {b:expr} in [range] {r:range}
0.7.1  replace {a:expr} with {b:expr} on this sheet  carried-by: replace {a:expr} with {b:expr} on this sheet|tab|worksheet
0.16.0  replace {a:expr} with {b:expr} on this sheet|tab|worksheet
0.16.0  rotate text in [cell|range] {r:range} by {n:expr} degrees
0.5.6  rotate text in cell|range {r:range} by {n:expr} degrees  carried-by: rotate text in [cell|range] {r:range} by {n:expr} degrees
0.5.0  save a copy as {p:expr}
0.5.0  save this workbook
0.5.0  save this workbook as {p:expr}
0.16.0  set fill-color of [cell] {r:cell} to {e:expr}
0.16.0  set fill-color of [range] {r:range} to {e:expr}
0.5.0  set fill-color of cell {r:cell} to {e:expr}  carried-by: set fill-color of [cell] {r:cell} to {e:expr}
0.5.6  set fill-color of range {r:range} to {e:expr}  carried-by: set fill-color of [range] {r:range} to {e:expr}
0.16.0  set font of [cell|range] {r:range} to {n:text}
0.5.6  set font of cell|range {r:range} to {n:text}  carried-by: set font of [cell|range] {r:range} to {n:text}
0.16.0  set font size of [cell] {r:cell} to {n:expr}
0.16.0  set font size of [range] {r:range} to {n:expr}
0.5.0  set font size of cell {r:cell} to {n:expr}  carried-by: set font size of [cell] {r:cell} to {n:expr}
0.5.6  set font size of range {r:range} to {n:expr}  carried-by: set font size of [range] {r:range} to {n:expr}
0.16.0  set font-color of [cell] {r:cell} to {e:expr}
0.16.0  set font-color of [range] {r:range} to {e:expr}
0.5.0  set font-color of cell {r:cell} to {e:expr}  carried-by: set font-color of [cell] {r:cell} to {e:expr}
0.5.6  set font-color of range {r:range} to {e:expr}  carried-by: set font-color of [range] {r:range} to {e:expr}
0.5.0  set height of row {n:expr} to {h:expr}
0.5.0  set style of table {n:text} to {s:text}
0.5.0  set tab-color of sheet {s:sheet} to {e:expr}  carried-by: set tab-color of [sheet|tab|worksheet] {s:sheet} to {e:expr}
0.16.0  set tab-color of [sheet|tab|worksheet] {s:sheet} to {e:expr}
0.5.0  set width of column {c:column} to {w:expr}
0.16.0  set {v:var} to [cell] {r:cell} of [sheet|tab|worksheet] {s:sheet}
0.16.0  set {v:var} to [range] {r:range} as one list
0.16.0  set {v:var} to [range] {r:range} as one list separated by {s:expr}
0.16.0  set {v:var} to average of [range] {r:range} where [range] {c:range} matches {e:expr}
0.5.0  set {v:var} to average of range {r:range}  carried-by: average of range {r:range}
0.8.0  set {v:var} to average of range {r:range} where range {c:range} matches {e:expr}  carried-by: set {v:var} to average of [range] {r:range} where [range] {c:range} matches {e:expr}
0.5.0  set {v:var} to cell {r:cell} of sheet {s:sheet}  carried-by: set {v:var} to [cell] {r:cell} of [sheet|tab|worksheet] {s:sheet}
0.16.0  set {v:var} to column of first cell in [range] {r:range} containing {t:expr}
0.7.1  set {v:var} to column of first cell in range {r:range} containing {t:expr}  carried-by: set {v:var} to column of first cell in [range] {r:range} containing {t:expr}
0.7.0  set {v:var} to column {c:column} as one list
0.7.0  set {v:var} to column {c:column} as one list separated by {s:expr}
0.5.0  set {v:var} to column {c:text} of table {n:text}
0.16.0  set {v:var} to count of [range] {c:range} matching {e:expr}
0.5.0  set {v:var} to count of range {c:range} matching {e:expr}  carried-by: set {v:var} to count of [range] {c:range} matching {e:expr}
0.16.0  set {v:var} to count of {k:empty|filled} cells in [range] {r:range}
0.7.1  set {v:var} to count of {k:empty|filled} cells in range {r:range}  carried-by: set {v:var} to count of {k:empty|filled} cells in [range] {r:range}
0.7.0  set {v:var} to first {n:expr} characters of {t:expr}
0.5.0  set {v:var} to first {n:expr} letters of {t:expr}
0.16.0  set {v:var} to how many cells in [range] {r:range} contain {t:expr}
0.7.1  set {v:var} to how many cells in column {c:column} contain {t:expr}
0.7.1  set {v:var} to how many cells in range {r:range} contain {t:expr}  carried-by: set {v:var} to how many cells in [range] {r:range} contain {t:expr}
0.5.0  set {v:var} to last filled row of column {c:column}  carried-by: last filled row of column {c:column}
0.7.0  set {v:var} to last {n:expr} characters of {t:expr}
0.5.0  set {v:var} to last {n:expr} letters of {t:expr}
0.16.0  set {v:var} to lookup of {e:expr} in [range] {r:range} column {k:expr}
0.5.0  set {v:var} to lookup of {e:expr} in range {r:range} column {k:expr}  carried-by: set {v:var} to lookup of {e:expr} in [range] {r:range} column {k:expr}
0.16.0  set {v:var} to name of this sheet|tab|worksheet
0.16.0  set {v:var} to number of sheets|tabs|worksheets
0.5.0  set {v:var} to position of {a:expr} in {t:expr}
0.7.0  set {v:var} to range {r:range} as one list  carried-by: set {v:var} to [range] {r:range} as one list
0.7.0  set {v:var} to range {r:range} as one list separated by {s:expr}  carried-by: set {v:var} to [range] {r:range} as one list separated by {s:expr}
0.16.0  set {v:var} to row of first cell in [range] {r:range} containing {t:expr}
0.7.1  set {v:var} to row of first cell in column {c:column} containing {t:expr}
0.7.1  set {v:var} to row of first cell in range {r:range} containing {t:expr}  carried-by: set {v:var} to row of first cell in [range] {r:range} containing {t:expr}
0.5.0  set {v:var} to row of {e:expr} in column {c:column}
0.16.0  set {v:var} to sum of [range] {r:range} where [range] {c:range} matches {e:expr}
0.5.0  set {v:var} to sum of range {r:range}  carried-by: sum of range {r:range}
0.5.0  set {v:var} to sum of range {r:range} where range {c:range} matches {e:expr}  carried-by: set {v:var} to sum of [range] {r:range} where [range] {c:range} matches {e:expr}
0.7.0  set {v:var} to text {d:before|after} last {a:expr} in {t:expr}
0.7.0  set {v:var} to text {d:before|after} {a:expr} in {t:expr}
0.5.0  set {v:var} to trimmed {t:expr}
0.7.1  set {v:var} to {d:largest|smallest} of range {r:range}  carried-by: largest of range {r:range} | smallest of range {r:range}
0.5.0  set {v:var} to {e:expr} rounded to {n:expr} decimals
0.7.0  set {v:var} to {t:expr} padded on {d:left|right} with {c:expr} to {n:expr} characters
0.7.0  set {v:var} to {t:expr} with each word capitalized after any {k:space|non-letter}
0.7.0  set {v:var} to {t:expr} with extra spaces removed
0.7.0  set {v:var} to {t:expr} with non-printing characters removed
0.5.0  set {v:var} to {t:expr} with {a:expr} replaced by {b:expr}
0.5.0  show all rows
0.16.0  show every {shown:text} in {table:text} with {filtercol:text} over {val:expr} as {alias:text} in [cell] {r:cell}
0.5.0  show every {shown:text} in {table:text} with {filtercol:text} over {val:expr} as {alias:text} in cell {r:cell}  carried-by: show every {shown:text} in {table:text} with {filtercol:text} over {val:expr} as {alias:text} in [cell] {r:cell}
0.16.0  show every {table:text} {shown:text} whose {filtercol:text} is over {val:expr} as {alias:text} in [cell] {r:cell}
0.5.0  show every {table:text} {shown:text} whose {filtercol:text} is over {val:expr} as {alias:text} in cell {r:cell}  carried-by: show every {table:text} {shown:text} whose {filtercol:text} is over {val:expr} as {alias:text} in [cell] {r:cell}
0.16.0  show everyone who reports to {person:expr} directly or not in {table:text} as {alias:text} in [cell] {r:cell}
0.5.0  show everyone who reports to {person:expr} directly or not in {table:text} as {alias:text} in cell {r:cell}  carried-by: show everyone who reports to {person:expr} directly or not in {table:text} as {alias:text} in [cell] {r:cell}
0.16.0  show in [cell] {r:cell} {q:question} by applying the rules in {rules:range} to the data tables {t:text-list}
0.6.0  show in cell {r:cell} {q:question} by applying the rules in {rules:range} to the data tables {t:text-list}  carried-by: show in [cell] {r:cell} {q:question} by applying the rules in {rules:range} to the data tables {t:text-list}
0.5.0  show pivot {n:text} in {d:compact|tabular|outline} form
0.16.0  show sheet|tab|worksheet {s:sheet}
0.5.0  show the total row of table {n:text}
0.5.6  sort [range] {r:range} by column {c:column} then [by] column {e:column} {h:with|without} header [row]
0.5.6  sort [range] {r:range} by column {c:column} {d:ascending|descending} then [by] column {e:column} {f:ascending|descending} {h:with|without} header [row]
0.5.6  sort [range] {r:range} by column {c:column} {d:ascending|descending} {h:with|without} header [row]
0.5.6  sort [range] {r:range} by column {c:column} {h:with|without} header [row]
0.16.0  sort [range] {r:range} by column {k:cell} [ascending]
0.16.0  sort [range] {r:range} by column {k:cell} descending
0.5.6  sort [this] sheet by column {c:column} {d:ascending|descending} {h:with|without} header [row]  carried-by: sort [this] sheet|tab|worksheet by column {c:column} {d:ascending|descending} {h:with|without} header [row]
0.5.6  sort [this] sheet by column {c:column} {h:with|without} header [row]  carried-by: sort [this] sheet|tab|worksheet by column {c:column} {h:with|without} header [row]
0.16.0  sort [this] sheet|tab|worksheet by column {c:column} {d:ascending|descending} {h:with|without} header [row]
0.16.0  sort [this] sheet|tab|worksheet by column {c:column} {h:with|without} header [row]
0.5.0  sort range {r:range} by column {k:cell} [ascending]  carried-by: sort [range] {r:range} by column {k:cell} [ascending]
0.5.0  sort range {r:range} by column {k:cell} descending  carried-by: sort [range] {r:range} by column {k:cell} descending
0.5.0  sort {f:text} in pivot {n:text} {d:ascending|descending}
0.5.0  sort {f:text} in pivot {n:text} {d:ascending|descending} by {v:text}
0.7.1  split column {c:column} by {d:expr} as text
0.7.1  split column {c:column} by {d:expr} reading numbers
0.16.0  stamp {e:expr} into|in [cell] {r:cell}
0.5.0  stamp {e:expr} into|in cell {r:cell}  carried-by: stamp {e:expr} into|in [cell] {r:cell}
0.5.0  store {e:expr} at|under [key] {k:expr} in {d:var}
0.16.0  strike through [cell|range] {r:range}
0.5.6  strike through cell|range {r:range}  carried-by: strike through [cell|range] {r:range}
0.16.0  switch to [sheet|tab|worksheet] {s:sheet}
0.8.0  turn off automatic calculation
0.5.0  turn off screen updating
0.8.0  turn on automatic calculation
0.5.0  turn on screen updating
0.5.0  turn table {n:text} back into a range
0.5.0  turn {r:range} into a table called {n:text}
0.16.0  underline [cell|range] {r:range}
0.5.6  underline cell|range {r:range}  carried-by: underline [cell|range] {r:range}
0.5.0  unfreeze panes
0.5.0  ungroup rows {a:expr} through {b:expr}
0.5.0  unhide all rows and columns
0.16.0  unhide [sheet|tab|worksheet] {s:sheet}
0.5.0  wait {n:expr} seconds
0.16.0  work on [sheet|tab|worksheet] {s:sheet}
0.5.0  work on sheet {s:sheet}  carried-by: work on [sheet|tab|worksheet] {s:sheet}
0.16.0  write in [cell] {r:cell} that {h:clause}
0.6.0  write in cell {r:cell} that {h:clause}  carried-by: write in [cell] {r:cell} that {h:clause}
0.5.0  {d:add|remove} a blank row after {f:text-list} in pivot {n:text}
0.5.0  {d:hide|show} subtotals for {f:text-list} in pivot {n:text}
0.5.0  {d:hide|unhide} column {c:column}
0.5.0  {d:hide|unhide} row {n:expr}
0.16.0  {d:merge|unmerge} [range] {r:range}
0.5.0  {d:merge|unmerge} range {r:range}  carried-by: {d:merge|unmerge} [range] {r:range}
0.5.0  {d:protect|unprotect} sheet {s:sheet} with password {p:expr}  carried-by: {d:protect|unprotect} [sheet|tab|worksheet] {s:sheet} with password {p:expr}
0.16.0  {d:protect|unprotect} [sheet|tab|worksheet] {s:sheet} with password {p:expr}
0.5.0  {d:protect|unprotect} this sheet with password {p:expr}  carried-by: {d:protect|unprotect} this sheet|tab|worksheet with password {p:expr}
0.16.0  {d:protect|unprotect} this sheet|tab|worksheet with password {p:expr}
0.16.0  {d:wrap|unwrap} text in [range] {r:range}
0.5.0  {d:wrap|unwrap} text in range {r:range}  carried-by: {d:wrap|unwrap} text in [range] {r:range}
0.16.0  work on {s:sheet} sheet|tab|worksheet
0.16.0  go to {s:sheet} sheet|tab|worksheet
0.16.0  switch to {s:sheet} sheet|tab|worksheet
0.16.0  delete {s:sheet} sheet|tab|worksheet
0.16.0  rename {s:sheet} sheet|tab|worksheet to {n:sheet}
0.16.0  copy {s:sheet} sheet|tab|worksheet
0.16.0  copy {s:sheet} sheet|tab|worksheet and call it {n:sheet}
0.16.0  move {s:sheet} sheet|tab|worksheet after {t:sheet} sheet|tab|worksheet
0.16.0  move {s:sheet} sheet|tab|worksheet before {t:sheet} sheet|tab|worksheet
0.16.0  add [new] sheet|tab|worksheet called|named {n:sheet} after {s:sheet} sheet|tab|worksheet
0.16.0  add [new] sheet|tab|worksheet called|named {n:sheet} before {s:sheet} sheet|tab|worksheet
0.16.0  hide {s:sheet} sheet|tab|worksheet
0.16.0  show {s:sheet} sheet|tab|worksheet
0.16.0  unhide {s:sheet} sheet|tab|worksheet
0.16.0  clear everything from {s:sheet} sheet|tab|worksheet
0.16.0  set tab-color of {s:sheet} sheet|tab|worksheet to {e:expr}
0.16.0  copy [range] {r:range} to {s:sheet} sheet|tab|worksheet
0.16.0  put {e:expr} into|in [cell] {r:cell} of {s:sheet} sheet|tab|worksheet
0.16.0  set {v:var} to [cell] {r:cell} of {s:sheet} sheet|tab|worksheet
0.16.0  {d:protect|unprotect} {s:sheet} sheet|tab|worksheet with password {p:expr}
0.16.0  select|activate|open sheet|tab|worksheet {s:sheet}
0.16.0  select|activate|open {s:sheet} sheet|tab|worksheet
0.16.0  use sheet|tab|worksheet {s:sheet}
0.16.0  use {s:sheet} sheet|tab|worksheet
0.16.0  duplicate sheet|tab|worksheet {s:sheet}
0.16.0  duplicate {s:sheet} sheet|tab|worksheet
0.16.0  remove sheet|tab|worksheet {s:sheet}
0.16.0  remove {s:sheet} sheet|tab|worksheet
0.16.0  create|make|insert [new] sheet|tab|worksheet called|named {s:sheet}
0.16.0  new sheet|tab|worksheet called|named {s:sheet}
0.16.0  write|enter|type formula {f:text} into|in [cell] {r:cell}
0.16.0  write|enter|type formula {f:text} into|in [range] {r:range}
0.16.0  write|enter|type {e:expr} into|in [cell] {r:cell}
0.16.0  write|enter|type {e:expr} into|in [range] {r:range}
0.16.0  set [cell] {r:cell} to {e:expr}
0.16.0  set [range] {r:range} to {e:expr}
0.16.0  set formula of [cell] {r:cell} to {f:text}
0.16.0  set formula of [range] {r:range} to {f:text}
0.16.0  let {v:var} be {e:expr}
0.16.0  bold [cell|range] {r:range}
0.16.0  italicize [cell|range] {r:range}
0.16.0  color|highlight [cell|range] {r:range} {c:color}
0.16.0  fill [cell|range] {r:range} with {c:color}
0.16.0  erase|empty [cell|range] {r:range}
0.16.0  remove row {n:expr}
0.16.0  remove column {c:column}
0.16.0  insert row above|before [row] {n:expr}
0.16.0  insert row below|after [row] {n:expr}
0.16.0  add row at|above|before [row] {n:expr}
0.16.0  autofit|auto-fit column {c:column}
0.16.0  autofit|auto-fit columns {r:range}
0.16.0  autofit|auto-fit [all] columns
0.16.0  autofit|auto-fit row {r:expr}
0.16.0  resize column {c:column} to fit
0.16.0  freeze first|header row
0.16.0  make column {c:column} {w:expr} wide
0.16.0  save workbook
0.16.0  save workbook as {p:expr}
```

### Core dispatch arms

*Backend function, then the arm. All 128 are unchanged across `v0.5.0`,
`v0.5.1` and `0.5.2` — verified by running the same parser against each
tag, not assumed.*

```
0.5.0  EmitExpr           + | * | & | / | \ | = | <> | < | > | <= | >= | and | or | xor | mod | is | like | imp | eqv
0.5.0  EmitExpr           -
0.5.0  EmitExpr           .
0.5.0  EmitExpr           array
0.5.0  EmitExpr           empty | Empty
0.5.0  EmitExpr           false | False
0.5.0  EmitExpr           include
0.5.0  EmitExpr           interpolate
0.5.0  EmitExpr           new
0.5.0  EmitExpr           not
0.5.0  EmitExpr           nothing | Nothing
0.5.0  EmitExpr           null | Null
0.5.0  EmitExpr           quote
0.5.0  EmitExpr           true | True
0.5.0  EmitStmt           .
0.5.0  EmitStmt           at-line
0.5.0  EmitStmt           begin
0.5.0  EmitStmt           call
0.5.0  EmitStmt           const
0.5.0  EmitStmt           debug-print
0.5.0  EmitStmt           deflambda
0.5.0  EmitStmt           dim
0.5.0  EmitStmt           do-until
0.5.0  EmitStmt           doc
0.5.0  EmitStmt           exit-do
0.5.0  EmitStmt           exit-for
0.5.0  EmitStmt           exit-function
0.5.0  EmitStmt           exit-sub
0.5.0  EmitStmt           for
0.5.0  EmitStmt           for-each
0.5.0  EmitStmt           for-each-row
0.5.0  EmitStmt           gen-row
0.5.0  EmitStmt           goto
0.5.0  EmitStmt           if
0.5.0  EmitStmt           include
0.5.0  EmitStmt           label
0.5.0  EmitStmt           make-button
0.5.0  EmitStmt           obj-set!
0.5.0  EmitStmt           on-error
0.5.0  EmitStmt           quote
0.5.0  EmitStmt           raw
0.5.0  EmitStmt           redim
0.5.0  EmitStmt           resume
0.5.0  EmitStmt           return
0.5.0  EmitStmt           select
0.5.0  EmitStmt           set!
0.5.0  EmitStmt           then | else | elseif | case | case-else
0.5.0  EmitStmt           type | enum
0.5.0  EmitStmt           while
0.5.0  EmitStmt           with
0.5.0  EmitTop            begin
0.5.0  EmitTop            const
0.5.0  EmitTop            deflambda
0.5.0  EmitTop            dim
0.5.0  EmitTop            enum
0.5.0  EmitTop            function
0.5.0  EmitTop            include
0.5.0  EmitTop            public | private
0.5.0  EmitTop            raw
0.5.0  EmitTop            sub
0.5.0  EmitTop            type
0.5.0  EvalDynamicHead    application.worksheetfunction.average
0.8.0  EvalDynamicHead    application.worksheetfunction.averageif
0.5.0  EvalDynamicHead    application.worksheetfunction.countif
0.5.0  EvalDynamicHead    application.worksheetfunction.max
0.8.0  EvalDynamicHead    application.worksheetfunction.median
0.5.0  EvalDynamicHead    application.worksheetfunction.min
0.8.0  EvalDynamicHead    application.worksheetfunction.stdev_p
0.8.0  EvalDynamicHead    application.worksheetfunction.stdev_s
0.5.0  EvalDynamicHead    application.worksheetfunction.sum
0.5.0  EvalDynamicHead    application.worksheetfunction.sumif
0.5.0  EvalDynamicHead    application.worksheetfunction.vlookup
0.5.0  EvalDynamicHead    cells
0.5.0  EvalDynamicHead    columns
0.5.0  EvalDynamicHead    make-button
0.5.0  EvalDynamicHead    range
0.5.0  EvalDynamicHead    rows
0.5.0  EvalDynamicHead    workbooks
0.5.0  EvalDynamicHead    worksheets
0.5.0  EvalExpr           * | & | / | \ | = | <> | < | > | <= | >= | and | or | xor | mod | is | like | imp | eqv
0.5.0  EvalExpr           +
0.5.0  EvalExpr           -
0.5.0  EvalExpr           .
0.5.0  EvalExpr           array
0.5.0  EvalExpr           collection
0.5.0  EvalExpr           description
0.5.0  EvalExpr           false
0.5.0  EvalExpr           interpolate
0.5.0  EvalExpr           new
0.5.0  EvalExpr           not
0.5.0  EvalExpr           number
0.5.0  EvalExpr           quote
0.5.0  EvalExpr           source
0.5.0  EvalExpr           true
0.5.0  ExecStmt           .
0.7.0  ExecStmt           at-line
0.5.0  ExecStmt           begin
0.5.0  ExecStmt           const
0.5.0  ExecStmt           debug-print
0.5.0  ExecStmt           dim
0.5.0  ExecStmt           do-until
0.5.0  ExecStmt           exit-for | exit-do
0.5.0  ExecStmt           exit-sub | exit-function
0.5.0  ExecStmt           for
0.5.0  ExecStmt           for-each
0.5.0  ExecStmt           for-each-row
0.5.0  ExecStmt           goto
0.5.0  ExecStmt           if
0.5.0  ExecStmt           label
0.5.0  ExecStmt           obj-set!
0.5.0  ExecStmt           on-error
0.5.0  ExecStmt           resume
0.5.0  ExecStmt           return
0.5.0  ExecStmt           select
0.5.0  ExecStmt           set!
0.5.0  ExecStmt           while
0.8.0  TryEvalBuiltin     abs
0.5.0  TryEvalBuiltin     date
0.8.0  TryEvalBuiltin     day
0.8.0  TryEvalBuiltin     hour
0.5.0  TryEvalBuiltin     inputbox
0.5.0  TryEvalBuiltin     instr
0.5.0  TryEvalBuiltin     isempty
0.5.0  TryEvalBuiltin     lcase
0.5.0  TryEvalBuiltin     left
0.5.0  TryEvalBuiltin     len
0.8.0  TryEvalBuiltin     minute
0.8.0  TryEvalBuiltin     month
0.5.0  TryEvalBuiltin     msgbox
0.5.0  TryEvalBuiltin     now
0.5.0  TryEvalBuiltin     right
0.5.0  TryEvalBuiltin     round
0.5.0  TryEvalBuiltin     time
0.5.0  TryEvalBuiltin     trim
0.5.0  TryEvalBuiltin     ucase
0.8.0  TryEvalBuiltin     year
0.5.6  TryRuntimeHelper   vlaaddfilters
0.8.1  TryRuntimeHelper   vlaaddsheetat
0.5.0  TryRuntimeHelper   vlacheckrangename
0.5.0  TryRuntimeHelper   vlachecksheetabsent
0.5.0  TryRuntimeHelper   vlachecksheetname
0.16.0  TryRuntimeHelper   vlachecksheetpresent
0.8.1  TryRuntimeHelper   vlaclearsheet
0.5.0  TryRuntimeHelper   vlacolor
0.5.6  TryRuntimeHelper   vlacolumninrange
0.16.0  TryRuntimeHelper   vlacomparable
0.16.0  TryRuntimeHelper   vlacompare
0.16.0  TryRuntimeHelper   vlacontrol
0.16.0  TryRuntimeHelper   vlacontrolunchecked
0.16.0  TryRuntimeHelper   vlacontrolwithin
0.8.1  TryRuntimeHelper   vlacopysheet
0.7.1  TryRuntimeHelper   vlacounttext
0.8.1  TryRuntimeHelper   vladeletesheet
0.5.0  TryRuntimeHelper   vladictget
0.5.0  TryRuntimeHelper   vlafillseries
0.5.6  TryRuntimeHelper   vlafiltercriterion
0.5.6  TryRuntimeHelper   vlafilterfield
0.7.1  TryRuntimeHelper   vlafindtext
0.5.0  TryRuntimeHelper   vlafreezepanes
0.8.1  TryRuntimeHelper   vlahidesheet
0.7.0  TryRuntimeHelper   vlajoinrange
0.8.1  TryRuntimeHelper   vlamovesheet
0.5.6  TryRuntimeHelper   vlanumberformatcode
0.16.0  TryRuntimeHelper   vlaopenworkbook
0.7.0  TryRuntimeHelper   vlaoptimizecell
0.5.0  TryRuntimeHelper   vlapivotaddvalues
0.5.0  TryRuntimeHelper   vlapivotchangesource
0.5.0  TryRuntimeHelper   vlapivotclear
0.5.0  TryRuntimeHelper   vlapivotdelete
0.5.0  TryRuntimeHelper   vlapivotrefresh
0.5.0  TryRuntimeHelper   vlapivotrename
0.5.0  TryRuntimeHelper   vlapivotsetblankline
0.5.0  TryRuntimeHelper   vlapivotsetorientation
0.5.0  TryRuntimeHelper   vlapivotsetrowlayout
0.5.0  TryRuntimeHelper   vlapivotsetshowdetail
0.5.0  TryRuntimeHelper   vlapivotsetsubtotals
0.5.0  TryRuntimeHelper   vlapivotsort
0.8.1  TryRuntimeHelper   vlarenamesheet
0.7.1  TryRuntimeHelper   vlareplaceinrange
0.5.0  TryRuntimeHelper   vlasendmail
0.8.0  TryRuntimeHelper   vlasetformula
0.16.0  TryRuntimeHelper   vlasheetcount
0.8.1  TryRuntimeHelper   vlashowsheet
0.7.1  TryRuntimeHelper   vlasplitcolumn
0.6.0  TryRuntimeHelper   vlatablearguments
0.7.0  TryRuntimeHelper   vlatextbeside
0.7.0  TryRuntimeHelper   vlatextinrange
0.7.0  TryRuntimeHelper   vlatextop
0.7.0  TryRuntimeHelper   vlatextpad
```

### Function words and phrases

*`LX.14`. A value said in words: the engine's own function words, and a
phrasebook's function words and phrases, each with its hole written out
(`length of {x:value}`; a value word has none). The inventory is the
engine's seeding (`check_engine_call_names.ps1 -ListFunctionWords`) and
`english.vla`'s `(english-function ...)` directives, read from the export
(`check_rule_coverage.ps1 -ListPhrases`). All twenty-one words that existed
before `LX.14` are present at the immutable `v0.5.0` tag, the engine's in
`RegisterBuiltinFuncWords` and `english.vla`'s five in its source, so each
is dated `0.5.0`; six of the engine's ran under Interpret only from `0.8.0`
(`U.30`'s note, above). The phrases are `0.8.0`.*

```
0.5.0  absolute of {x:value}
0.5.0  average of {x:value}
0.8.0  average of range {r:range}
0.5.0  count of {x:value}
0.5.0  day of {x:value}
0.5.0  first of {x:value}
0.5.0  hour of {x:value}
0.5.0  key of {x:value}
0.5.0  keys of {x:value}
0.5.0  largest of {x:value}
0.8.0  largest of range {r:range}
0.5.0  last of {x:value}
0.8.0  last filled row of column {c:column}
0.5.0  length of {x:value}
0.5.0  lowercase of {x:value}
0.8.0  median of {x:value}
0.8.0  median of range {r:range}
0.5.0  minute of {x:value}
0.5.0  month of {x:value}
0.5.0  now
0.5.0  smallest of {x:value}
0.8.0  smallest of range {r:range}
0.8.0  standard deviation of range {r:range} as {k:sample|population}
0.8.0  standard deviation of {x:value} as {k:sample|population}
0.5.0  sum of {x:value}
0.8.0  sum of range {r:range}
0.5.0  today
0.5.0  uppercase of {x:value}
0.5.0  value of {x:value}
0.5.0  year of {x:value}
```
