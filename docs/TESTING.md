# Testing checklist

The standard verification path for changes to VLA/Frazaro's grammar,
phrasebook (`english.vla`), or runtime (`VLA_Runtime.bas` and friends).
Six passes, in order - each depends on the previous one passing clean,
and not every pass applies to every change (see each pass's own "when
this applies" note). Where a step says "confirm your new ...", fill in
the specific rule/pin/check the current pass actually added or touched.

## The lab bench, from nothing (once per clone)

`VLA.xlsm`, the development workbook every pass below runs in, is not
tracked (since the `0.5.0` public import; see `.gitignore` for why). It is
nothing but a blank workbook with the modules imported, so a fresh clone
rebuilds it in three steps:

1. In Excel, create a new blank workbook and save it as `VLA.xlsm`
   (macro-enabled) in the repository root, beside `src/`. The reload rig
   finds `src` by that adjacency.
2. Once, in File → Options → Trust Center → Trust Center Settings → Macro
   Settings, check **"Trust access to the VBA project object model"** —
   the reload rig imports modules through the VBProject, which needs it
   (the shipped add-in's Interpret path does not; this is a developer
   setting only).
3. Alt+F11, File → Import File…, import `src\VLA_DevRig.bas` by hand (a
   module cannot import itself), then in the Immediate window run
   `VlaDevReload`. It imports every other module from `src/` — standard
   modules, the classes, and `frmCLI` — then **Debug → Compile VBAProject**.

That is the whole lab bench. Everything the passes below need beyond code
(`Output`, `Demo`, `GStruct`, `GFormat`, `GSortFilter`, `GText`, the `VLA_Log` sheet) is created by the runs
themselves. Building the distributable add-ins from it is `DEPLOY.md`'s
"Building the add-in" section.

## Pass 0 — Reload changed source

Immediate window: `VlaDevReload` (no arguments needed - it defaults to
the `src` folder beside the workbook). One call re-imports every module
in its own list (`VLA_DevRig.bas`'s `mods` array) from disk, whether or
not each one actually changed - safe to run every time rather than
tracking which files you touched. It cannot reload `VLA_DevRig.bas`
itself (a module can't replace itself while running) - update that one
by hand if it's what changed.

`VlaDevReload` re-imports the code but does not recompile it - after it
prints its "N module(s) refreshed" summary, do **Debug > Compile
VBAProject** in the VBE before running anything else, same as the
tool's own closing note says. Skipping this step means you're about to
test against a mix of old compiled code and new uncompiled source.

`.vla` vocabulary files and `.txt` scripts (`english.vla`,
`instructions.txt`) are read from disk at runtime, not imported - no
action needed there beyond them being in place at the expected path.

## Pass 1 — VlaSelfTests (static, safe on any workbook state)

*Always applies.*

1. Immediate window: `? VlaSelfTests()` (the leading `?` is not
   required - a bare `VlaSelfTests` runs it identically, same
   `Debug.Print` output either way - it's there because the function
   returns a `Boolean`, and `?` prints that final True/False verdict as
   its own line after the summary, so you don't have to read and parse
   the "pure PASS, host PASS" text yourself to know pass/fail.)
2. Expect: `pure PASS (N/N), host PASS (N/N)` on the summary line, then
   `True`. AS7.2: if either half failed, its full failure list (name +
   detail, not just the count) now reprints again right below this
   line too - no need to scroll back up to the point in the run where
   that half's own tail already printed it once.
3. Confirm any regression pin(s) added for this change appear and read
   `PASS` (a new pin proves the fix; its absence from the run means it
   isn't wired into `VlaSelfTest`/`VlaSelfTestHost`'s dispatch list yet).
4. Confirm pins for anything this change's edit could plausibly have
   disturbed still read `PASS` - especially a shared dispatch block
   (a `Select Case`, a shared helper) that gained a new branch, since
   that's exactly the shape of edit that can silently break a sibling
   case.
5. When `VLA_Diff.bas`, `VLA_Align.bas`, or the core's `diff.rs` or
   `align.rs` changed (`AXM.11`): also `? VlaDiffSelfTest()`, which
   `VlaSelfTests` does not run. It hands the comparison each pair of
   workbooks in `scripts\reflect\diff_cases.txt`, which the core writes
   with the door's rows under each, says each pair as the list *What
   changed?* writes (`VLA_DiffList.bas`, whose change asks for this test
   too), and its last line is its verdict: `PASS: N cases, each compared
   twice and said as a list, the numbers' vectors, what a comparison
   leaves, and the list's sentences`.
   When `VLA_DiffHost.bas` changed, the reader's pass too. Open
   `scripts\reflect\ledger.xlsx` and `ledger_rows.xlsx`, then click
   into a module of `VLA.xlsm`: the Immediate window answers for the
   project selected in the editor, and after a workbook is opened a
   command can be refused as `Sub or Function not defined`. Then
   `? VlaDiffOpen("ledger.xlsx", "ledger_rows.xlsx", Environ$("TEMP")
   & "\ledger_rows_live.vla")`, whose answer is the tally, and
   `fc.exe` over the file it wrote and
   `scripts\reflect\ledger_rows_diff.vla` must say `FC: no differences
   encountered`. `ledger_columns.xlsx` against
   `ledger_columns_diff.vla` the same way.
   When `VLA_DiffList.bas` or the command in `VLA_IDE.bas` changed
   (`AXM.11`'s step 2), the list's pass too. `TestWhatChanged` and
   `TestWhatChangedHost` run in `? VlaSelfTests()`, their pins beginning
   `what changed:`. Then by hand, with `scripts\reflect\ledger.xlsx` and
   `ledger_rows.xlsx` open and no other workbook but `VLA.xlsm`: press
   Alt+F8 and run `VLA.xlsm!EnglishIdeWhatChanged` (the development
   workbook has no ribbon; in a built add-in the command is **What
   changed?**, the first button of the Auditing group). A box titled
   *Frazaro - What changed?* names `ledger.xlsx` as the older and
   `ledger_rows.xlsx` as the newer, by the times their files were saved;
   choose **Yes**. A new workbook comes to the front, its sheet named
   *What changed*. Cell A3 reads `2 rows inserted, 1 row deleted, and 14
   cells changed. 54 cells were compared.` From row 9, column A reads
   `What was done (11)`, `Delete row 8 of sheet Ledger. That is its
   number in the older version.`, `Insert 2 rows at row 6 of sheet
   Ledger.` with eight lines folded under it, `Errors that appeared
   (1)`, `Cell Ledger!B14 now shows #REF!. Its formula lost what it
   referred to.`, `What moved because of it (5)`, and a note with five
   lines folded under it. Click `B14` in column C: Excel may ask first
   in its *Microsoft Excel Security Notice*, naming the file; choose
   **Yes**, and Excel goes to cell B14 of `ledger_rows.xlsx`. Close the
   list without saving it.
6. When a public `Function` was added to a module, or the first
   statement of one or what it calls changed (`SEC.35`):
   `tools\check_sec35_cell_callers.ps1` decides first, outside Excel.
   In Excel the host suite's last test, `TestCellCallersHost`, types
   every closed entry into a cell of a scratch workbook as a formula
   and requires each to be refused; its pins begin `sec.35:`. **It is
   out of the suite's list since 2026-12-23,** when its first run ended
   Excel: the suite prints `sec.35: TestCellCallersHost NOT RUN` in its
   place. `SEC.35`'s record (`BETA_REARVIEW.md`, *The sitting that
   tells them apart* and what follows it) holds what is known.
   Meanwhile the test is run by one command, `VlaCellCallerSteps`,
   typed alone in the Immediate window after Debug > Compile and
   before anything else is run in the session: it takes the steps
   one at a time, the test whole as its last, and writes each to
   `%TEMP%\frazaro_sec35_steps.txt` before it is taken, so that if
   Excel ends, the file's last line names the step. Its last line in
   the Immediate window is its verdict, `SEC.35 STEPS: every step
   returned`, under the test's eight `PASS` lines (2026-12-28: every
   step returned, 102 closed entries refused from cells). Since
   2026-12-29 (`SEC.35`'s Found 8) two steps come before the scratch
   workbook is closed: 9a writes an `OPTIMIZE` cell whose rules name a
   closed entry, and 9b runs *Optimize Selected Cell* on it as a
   command, which should refuse the first argument as no text, cell,
   range, Table or name, the guard counting nothing, since nothing ran.
   Until the
   faults' cause is measured, two rules: `? VlaSelfTests()` is not
   run while a workbook whose cells call into `VLA.xlsm` is open,
   which is what ended Excel on 2026-12-28; and `VlaCellCallerSteps
   True`, which first builds a scratch module as the suite's own
   tests do, is expected to end Excel and is typed only to ask that.
   The probes are still unrun, and their eighth and ninth questions
   ask a name no cell can use (`Fold`, which two modules hold).
   `VlaCellCallerProbes` is a Sub, so its name is typed alone in the
   Immediate window: it asks Excel seventeen questions that no reading
   of the code settles, prints what each cell shows, and leaves its
   workbook open for the four that need a person. Its last line says
   which cell to look at and which to type into; click the three
   shapes too, then click into a module of `VLA.xlsm` and
   `? VlaWhoCalled()` lists who Excel named as the caller each time.

If anything fails, stop here - don't proceed to later passes until this
is clean.

## Pass 2 — retired

Was `EnglishFormPathSelfCheck`: loaded a vocabulary twice, once with
F.2's form path on and once off, and confirmed the `test:`/`fail:`
corpus agreed both ways. Retired along with the toggle itself and the
old `Replace()`-text fallback it was proving safe - there is only one
path now (F.2's own closure bar is met; see `BETA_REARVIEW.md`'s F.2
entry), so there is nothing left to compare against. Ordinary
vocabulary loading already re-verifies every `test:`/`fail:` proof
through that one path on every load, which is what this pass's own
comparison reduces to now - no separate step needed. (Steps 5-7
retired with it; Pass 3 below still starts at step 8, not renumbered,
so cross-references elsewhere in this file stay valid.)

## Pass 3 — VlaGoldens (static, regenerates + diffs, no live workbook needed)

*Applies whenever `english.vla`, `instructions.txt`, or anything in the
compile/emit pipeline (`VLA.bas`, `VLA_English.bas`, a `defmacro`, a new
`VLA_Runtime.bas` helper) changed - i.e. almost every pass.* Distinct
from Pass 1's `TestGoldens`, which only proves translation/transpilation
are deterministic - it never touches the golden files on disk. This
pass is what actually regenerates and inspects them.

8. Immediate window: `? VlaGoldens()` - runs `VlaWriteGoldens` (rewrites
   `instructions_golden.vla`/`instructions_golden.vba` beside
   `instructions.txt`) then `VlaWriteInterpreterGoldens` (rewrites
   `scripts/interpreter_golden.txt`), one call. Needs no live workbook -
   pure transpile/emit over files already on disk.
9. Expect: `True`, no `FAILED` lines.
10. `git diff` the three golden files. This diff is the total-pipeline
    witness, in the tool's own words: **empty means behavior preserved;
    any change is a contract change and must be read, not skimmed.**
    Confirm every changed line is something this change actually
    intended (the new rule's emitted VBA, a changed step number from an
    earlier insertion, etc.) - an unexpected line anywhere else in the
    diff means something this change wasn't supposed to touch, changed.
11. Commit the regenerated golden files alongside the source change -
    an uncommitted golden diff left behind means the next person's
    `git diff` shows noise that isn't theirs.

## Pass 4 — Live Excel run (both backends, in the dev workbook)

*Applies whenever the change touches the object model - a new or
changed `defmacro`, a new Tier-2 `VLA_Runtime.bas` helper, or anything
`instructions.txt`/`VerifyReportChecks` was extended to exercise.*

**Precondition:** if this change added anything to `instructions.txt`
that creates a NAMED object (a table, pivot table, sheet, defined name,
etc.) that didn't exist in the file before, use a fresh workbook, or
delete/clear the relevant sheets from a prior run first. Rerunning over
leftover state will collide (Excel refuses to recreate a same-named
table/pivot/sheet). The interpreter side is self-cleaning
(`VerifyReportInterpreter` deletes-and-recreates the `Output` sheet
itself); the compile side is not.

12. Trigger the compile-backend run (the ribbon's **Compile and Run**,
    or Immediate window `EnglishIdeRun`).
13. Expect: no error dialog - `instructions.txt` compiles and runs clean.
14. Immediate window: `? VerifyReport()`
15. Expect: `0 failed`, then `True` (same Boolean-return convention as
    Pass 1), including every check added or changed for this pass
    reading `PASS`.
16. Immediate window: `? VerifyReportInterpreter()`
17. Expect: same - `0 failed`, then `True`, same checks passing, run
    independently through the interpreter backend (it compiles and
    executes `instructions.txt` itself - no dependency on step 12's run).

Shortcut for 14-17: `? VerifyReports()` runs `VerifyReport` then
`VerifyReportInterpreter` in that order - but step 12 still has to
happen first for `VerifyReport`'s own half. AS7.2: the combined summary
line now shows counts for both (`emitter PASS (N/N), interpreter PASS
(N/N)`), and either side's failure list reprints again right below it
if that side failed.

## Pass 5 — Optional visual spot-check

*Worth doing whenever a change exercises a genuinely new kind of COM
interaction - something no existing helper or macro has exercised
before - since an existence/property check can miss a result that's
structurally wrong in a way the check didn't think to ask about.*

18. Open the relevant sheet(s) and eyeball the objects this change
    created or modified - does it actually look like what the English
    sentence said it would do, not just "did a check pass."

Not required for correctness when Pass 4 already asserts the resulting
state programmatically - this is a sanity net for the specific class of
bug that a same-shape existing check wouldn't catch on a first-of-its-
kind interaction.

## Pass 6 — VlaBuildAddin clickthrough (the shipped artifact, a fresh workbook, no dev-only modules)

*Applies whenever the shipped module list changed (`VLA_Build.bas`'s own
`mods` array), a shipped module now references something new by name, or
before treating a change as release-ready.* Every earlier pass runs
inside the dev workbook, which carries every dev-only module too - it
cannot catch a shipped module calling something that isn't actually
shipped. That exact failure has hit this project multiple times
(`VLA_Build.bas`'s own F5.0/IN.6/IN.7 history notes): a fresh-built
add-in failing **Debug > Compile** with "Variable not defined," only
visible once something outside the dev workbook actually loads it.

19. In the dev workbook's Immediate window: `VlaBuildAddin`.
20. Expect a message box that begins `2 edition(s) built, 0 failed.`,
    with `Frazaro_English.xlam` and `Frazaro_Espanol.xlam` next to the
    dev workbook and no phrasebook-audit or ribbon-injection failure
    noted in it.
21. Open a genuinely new, blank Excel workbook - not the dev workbook,
    no prior `VlaDevReload` state.
22. Load `Frazaro_English.xlam` as an add-in for that session (open
    the file directly, or install it via Add-ins) so the **Frazaro**
    ribbon tab appears.
23. Click **New Frazaro** (IDE group). Expect a sheet named *Frazaro* to
    appear and activate, no error.
24. Type a trivial one-line program into it, e.g. `Put 1 into cell A1.`
25. Click **Compile and Run** (Compiler group). Expect no VBA
    runtime-error dialog and cell A1 of the *Output* sheet, which the run
    makes, to actually hold `1` - proves the compile backend works
    standalone, with only the shipped module list.
26. Click **Interpret and Run** (Interpreter group) on the same
    program. Expect the same - no crash, same resulting value - proving
    the interpreter backend works standalone too.

This pass is intentionally not about full corpus correctness (Pass 4
already covers that in depth) - it is specifically checking "does the
thing a real user would install even survive being opened," which nothing
else in this checklist can catch.
