Attribute VB_Name = "VLA_Tests_Host"
Option Explicit
Public Const VLA_TESTS_HOST_VERSION As String = "SEC.35"
' SEC.35 (Found 8): VlaCellCallerSteps gains steps 9a and 9b: an OPTIMIZE
' cell whose first argument names a closed entry, and Optimize Selected
' Cell run on it as a command, which refuses the argument without
' evaluating it, so that the guard counts nothing.
' AXM.14 (slice 3): TestIfComparesAsACellHost, dispatched after
' TestControlsWithinHost, holds on two scratch workbooks that an If and a
' While compare as a cell's formula compares, under the interpreter and
' compiled as Compile and Run compiles: a cell that holds =0.1+0.2
' equals one that holds 0.3, two spellings of a word that differ in
' their capitals alone are one, a number is not the text of its digits
' and stands before it, a text beside a number neither stops a compiled
' run nor equals it, and an empty cell is 0, each held to Excel's own
' formula about the same cells.
' AXM.11 (step 2): TestWhatChangedHost, dispatched after
' TestUndoMadeSheetsHost, holds "What changed?" on two versions of a small
' ledger, saved to the temporary folder and compared through the door the
' ribbon's command goes through (VLA_IDE.VlaIdeWhatChanged): the list is a
' new workbook, a line a change, each line's words, sheet, place and
' sides; a number written as the number it is, in its cell's number
' format, and a value that moved said as its cell shows it; a text that
' begins as a formula does left a text, and no cell of the list holding a
' formula; a link on each place, which leaves the place's text as it was;
' the lines under a note folded; the comparison's rows and the list's
' lines let go; neither workbook changed. One workbook named as both
' versions is refused, and two workbooks alike are said to be alike with
' no list made. ClosedEntries gains VLA_Diff.DiffRowIsTable, 103.
' AXM.14 (slice 2): TestControlsWithinHost, dispatched after
' TestCompareAsACellHost, holds on a scratch workbook the owner's row of
' 2026-12-28, "Sheet1!A1 must equal Sheet1!A2.": the snapshot a Run takes
' first is taken of a program whose first word is a sheet's name, where
' it stopped, and the row holds. Then a control that allows a difference
' over real cells, a number, a percent and a cell, values that are no
' numbers, and two texts that differ in their capitals alone. It then
' asks Excel's own formulas about pairs of texts, holds the plain pairs
' to Excel's answer, and writes every pair's answer to
' compare_texts_as_a_cell.txt in the workbook's target folder: a
' measurement of what Excel's order makes of a hyphen, an apostrophe, an
' accent and a wide letter, read after the pass.
' AXM.14 (slice 1): TestCompareAsACellHost, dispatched after
' TestControlsHost, holds on a scratch workbook that a control compares
' two numbers as a formula in a cell does: a cell that holds =0.1+0.2
' equals a cell that holds 0.3, which Excel's own formula says and VBA's
' own = does not. It then asks Excel about every pair of
' scripts\compare.txt, holds the pairs of a person's own sums to Excel's
' answer, and writes every pair's answer to compare_as_a_cell.txt in the
' workbook's target folder: a measurement of what Excel holds at the
' fifteenth digit's edge, read after the pass.
' IN.16: TestCellOfSheetHost, dispatched after TestSheetPresentHost, holds
' on scratch workbooks that "Put 5 into B2 of sheet X." writes the cell of
' the sheet named under both backends: through the interpreter, which
' refused it, with a text that begins as a formula does left a text and a
' cell handed as the value read for its value, and compiled, the whole
' translation run as Compile and Run runs it. TestSheetPresentHost's last
' check holds the cell where it held only that the check passed. And at
' the owner's ruling of the item's pass VerifyReportChecks gains the
' Elsewhere rows, three, over the corpus's own sentence of the form: the
' value on the sheet named and Output's own cell kept, read after each
' button's run of the corpus.
' AXM.2 (Found 21): TestRefusedRowKeepsViewHost, dispatched after
' TestControlsHost, holds on a scratch workbook of three tabs that the
' first row Check refuses leaves the sheet in view where it was, though
' that refusal makes the feedback log's sheet after the last tab and
' hides it, and that a later refusal adds a row to the log and moves
' nothing.
' AXM.2 (slice 2): TestControlsHost, dispatched after TestLx14MarkNote,
' runs a row that goes to a sheet and eight controls over a scratch
' workbook's cells, through the interpreter: each control is a row of the
' runtime's record, one that reads a cell showing #N/A is not checked and
' stops nothing, and with nothing waiting each that needs a look is shown
' through the seam.
' G-PARAPHRASE: TestSheetPresentHost, dispatched after
' TestSheetSentencesHost, holds on a scratch workbook that a sheet that
' is not there is refused in words and never in VBA's "Subscript out of
' range": the runtime's VlaCheckSheetPresent through the interpreter and
' called as compiled code calls it, "Go to" refused by name with nothing
' moved, the sheet whose name is that name and more words named with
' its quotes, "Work on" making its sheet as before, and a Try's recovery
' handed the words; and since the fold-in the three sentences that write
' to a sheet named, each stopped in the same words where the sheet is not
' there, a copy and a tab's color done as before where it is.
' U.36: TestUndoMadeSheetsHost, dispatched after TestUndoReachHost, holds
' on a scratch workbook what a Run's end marks: a copy under Excel's own
' name, a copy whose name is too long for a marker's, under a stand-in,
' and a sheet added under a name the program never said; and what it
' leaves unmarked: a sheet that stood before the Run under a new name, a
' new sheet under a name that stood before it, and Frazaro's log. Undo
' then removes what the Run made and no sheet made by hand after it, and
' a stopped Run's put-back does the same.
' SEC.33: TestAutoLoadRegistration holds, in the real registry and on
' paths of no file, that an entry Excel has written again in its own form
' is found (no second one written) and taken out, that the entries after
' one taken out move down with no name left missing, and that the list is
' left as it was found.
' SEC.35: a formula in a cell of any open workbook can call a public
' Function of a module by its name, and this module is in the development
' workbook whenever that is open. Its entries that a cell could call and
' that do more than answer from their arguments ask
' VLA_Provenance.VlaClosedToCells first: VlaSelfTestHost, VlaSelfTests,
' VlaSelfTestsAll, VlaSelfTestsVerdict, VerifyReport,
' VerifyReportInterpreter, VerifyReports and VlaWhoCalled.
' TestCellCallersHost, dispatched last, types every closed entry of the
' modules that ship into a cell of a scratch workbook and requires that
' none answers; its list, ClosedEntries, is held to the source by
' tools\check_sec35_cell_callers.ps1. VlaCellCallerProbes and the
' VlaWhoCalls family are the owner's pass: what Excel says of a caller
' where Microsoft documents nothing.
' U.35: TestUndoReachHost, dispatched last, holds on a scratch workbook a
' sheet with a name too long for a snapshot's own copied under a stand-in
' and put back with its cells, a long name marked the same way, and a
' finished Run's end taking away the markers of the sheets it did not make,
' so that Undo leaves a sheet made by hand afterwards.
' U.34: TestUndoOwnTabHost, dispatched last, holds Undo off a program's own
' tab on a scratch workbook that has one: instructions edited since the
' Run stand after the put-back, on the sheet they were on, an older
' Frazaro's copy of the tab included; and the runtime's refusal of an act
' on it is Validate's, word for word.
' G-TABS slice 1: TestSheetSentencesHost holds what the sheet sentences
' stand on, on scratch workbooks: the count (VLA_Runtime.VlaSheetCount)
' under both backends, a hidden sheet counted and never one hidden from
' Excel's Unhide list or one of Frazaro's own; six of the sentences as
' one program through the interpreter, read back natively; and Undo over
' two of them, its snapshot handed the program's translation as a Run
' hands it, so that the name a rename gives and the name a copy is called
' are removed again.
' SEC.24: TestOpenAsByHandHost opens through VLA_Runtime.VlaOpenWorkbook,
' where SEC.20's guarded open now stands, and holds the same giving back
' by its name through the interpreter's native Case, through the
' interpreter's open member, which hands it the receiver, and compiled.
' SEC.26: TestSec26ValueSinkHost writes through the interpreter's value
' sink on real cells: a cell, a range and a list handed as the value, each
' text that begins as a formula does still that text afterwards, a number
' a number and a formula the value it shows; and for-each-row's write-back
' keeps such a text a text.
' SEC.22: TestSec22ReplaceMemberHost runs the interpreter's Range.Replace
' member, the runtime's own replace now: a replacement that would make
' HYPERLINK refused by name with nothing changed, a value cell included; a
' value that comes to begin with = written as text; values and formulas
' both changed; LookAt and MatchCase honoured; a * the character.
' SEC.20: TestOpenAsByHandHost opens a workbook the test has just made
' through VLA_Interpreter.VlaOpenAsByHand, from each of the three settings
' Excel's AutomationSecurity can stand at, and holds that the file opens
' and the setting is afterwards what it was, after a file that is not
' there too.
' SEC.19: TestReplaceFormulasEgressHost runs VlaReplaceInRange's formulas
' kind on real formula cells: a replacement that would make HYPERLINK is
' refused by name with nothing changed, whether the name comes whole from
' the replacement, is finished by it or is closed up by a character taken
' away; a * is the character; the refusal arrives as words through
' TryRuntimeHelper's native Case; and a cell a formula spills into is
' passed over.
' P-PRELUDE, its first slice, the instrument: Report hands each pin's name to
' VLA_DevRig.VlaProfilePin and says when its line has printed; VlaSelfTests
' names the pure and host legs, VlaSelfTestsAll F.4's (VlaProfileLeg), and
' TestEmbeddedTextFallback's scale block the scale leg (VlaProfileScale), all
' behind VLA.mProfileOn alone. The dispatch list is unchanged; no pin is added.
' VlaSelfTests keeps the verdict it prints and VlaSelfTestsAll adds F.4's to it
' (VlaSelfTestsVerdict), so VlaProfileAll can print it again as its last line.
' U.32: TestUndoRosterHost takes a Run's snapshot on a scratch workbook
' through its public door (VlaIdeTakeRunSnapshot) with a program of two
' helper rows, reads the roster sheet, the copies and the tombstones back,
' does a run's acts natively - a rename, a clear, a bare copy, a move, a
' hide, a show, an add, another sheet made active - and puts the Run back
' through its door (VlaIdePutBackLastRun), reading the order, visibility,
' names, cells, active sheet and the report back; then a second put-back
' that moves nothing, a record that cannot be read, a Run from before the
' roster, and a sheet a sentence names by a bare name coming back under
' its own spelling, not the scan's lower case.
' L-SHEET-HELPERS: TestSheetHelpersHost runs the eight sheet helpers on a
' scratch workbook through the interpreter (each act, each refusal in its
' words, the active sheet unchanged, a rerun leaving nothing behind), then
' the same acts compiled and run as one scratch program on a second scratch
' workbook, and holds both end states equal, sheet for sheet.
' SEC.15: TestSetFormulaRefusesEgress - the formula sink (VlaSetFormula,
' the runtime's, reached through the interpreter's real DynamicSet) refuses
' a planted HYPERLINK by name with the cell untouched, refuses a cell
' holding the planted text when handed as the text, still writes a plain
' formula, and does both again when called by name through its native
' TryRuntimeHelper Case (IN.15). HYPERLINK and not WEBSERVICE, so a failing
' guard plants a link that does nothing until clicked, never a fetch.
' LX.14 (call 2): TestLx14MarkNote, two pins on VLA_IDE.VlaIdeMarkNote - the
' note Check writes when a program's own word masks a phrasebook's shows
' whole, in yellow.
' LX.14 (slice 2): VerifyReportChecks gains the LPhrases block, seven rows
' read on both backends - function phrases in a condition, in arithmetic,
' over a range written out, over a column, and with a reading named.
' GFORMULA.4: G-FORMULA slice 4. VerifyReportChecks gains the GFigures block,
' fifteen rows beside GCalc's, read on both backends: a remembered range's
' median and both standard deviations, set and put; a sum and an average
' where, into cells; and a formula filled down to the last filled row of
' another column - adjusted, in the cell's format, stopping there - and, where
' that row is the cell's own or above it, nothing filled. The fill-down
' resizes with a named row count, which DynamicNamedCall has had since IN.2
' and VerifyReportChecks already reads through insert-n-rows-at, so it needs
' no host pin of its own.
' GFORMULA.3: G-FORMULA slice 3. TestGFormulaCalculation, six pins on the
' interpreter's new calculate member and the calculation setting the new
' sentences turn off and on: set to manual, a formula keeping its old value
' (the control), this sheet and every open workbook recalculated, turning
' automatic calculation on recalculating at once, and calculate given an
' argument refused by name. VerifyReportChecks gains the GCalc block, six
' rows beside GStats's, read on both backends.
' U.29: TestU29GivesBackExcel, nine pins on VLA_IDE's record and give-back
' of Excel's settings: calculation found automatic and found manual, the
' status bar idle and holding words, events, alerts and screen updating,
' and a copy the run left cancelled (with its control). The suite's own
' settings are given back last. VerifyReportInterpreter is bracketed the
' same way, so its run of the corpus leaves Excel as it found it.
' GFORMULA.2: G-FORMULA slice 2. TestInterpreterObjectDispatch gains six
' pins beside IN.3's two: the interpreter's four new WorksheetFunction arms
' (median, stdev_s, stdev_p, averageif) each on real cells, a median of
' empty cells that must stop rather than answer, and a wrong argument count
' refused by name before Excel is asked. VerifyReportChecks
' gains the GStats block, nine rows beside GFormula's, read on both
' backends: the median and both standard deviations, set and put, the
' average where a blank matching row is skipped, and a median of no
' numbers stopping its sentence inside a Try, the problem recorded.
' PF4C.0: TestStmtParity gains two for-each-row cases (PF.4c) - a full
' round-trip (doubles a column in place, verified via a plain '.'-dot
' read that write-back actually reached the live sheet, not just that
' the in-memory array looked right) and a break-commits-partial case
' (breaks right after row 2 - row 3 must survive untouched in the
' write-back, proving "up to and including the break," never beyond,
' live rather than assumed from the shape alone).
' PF4B.0: TestArraySlabHelpers - new coverage for VLA_Runtime.
' VlaSlabRead/VlaSlabWrite (PF.4b), wired into VlaSelfTestHost right
' after TestEmbeddedTextFallback. Multi-row/col round-trip WITH a real
' mutate-then-verify (an unchanged echo could pass even if write-back
' silently did nothing), plus 1x1/1-row-N-col/N-row-1-col - the same
' shape-coverage discipline PF.7's own edge-case tests already
' established for the identical scalar-collapse quirk.
' PF4A.0: TestStmtParity gains one case proving set!/read parity into an
' array element ((arr 1) written then read back) - PF.4a, the array-
' element set!/read fallback tiers new to VLA_Interpreter.ExecSet/
' EvalDynamicHead this pass. Compiled needed no change (its own generic
' text substitution already emits real VBA array-index syntax); the
' point of this case is proving the interpreter's brand-new tiers agree
' with it, not merely that the interpreter alone stopped raising.
' PF7.0: TestEmbeddedTextFallback gains three states alongside VLA.bas's
' VlaEmbeddedText bulk-read/Join rewrite (PF.7) - n=1 (Range.Value
' collapses to a scalar on a single-cell range, IdeVocabFileName's own
' VLAe_Name shape), n=1-with-a-never-written cell (End(xlUp) returns row
' 1, never row 0, on a wholly blank column - the real "no content"
' shape), and an mRunScaleTests-gated round-trip at english.vla's own
' real order of magnitude (2,849 rows), printing elapsed ms informationally
' the same way TestVocabMacroProbe's own scale case does - the only
' repeatable, dev-side number for a loop body PF.7's own scoping pass
' found otherwise unreachable from this workbook (PreludeMacros/
' IdeVocabPath both find an external file first here, so the embedded-
' sheet path this test now exercises directly never fires through normal
' use in dev).
' AS7.2: VlaSelfTests and VerifyReports both gain a comprehensive final
' summary (counts + full failure text for BOTH halves) at the very end,
' owner request while scoping AS.7 - previously each printed only a
' binary "X PASS, Y PASS" verdict line, so a failure on the FIRST half
' was already scrolled off the Immediate pane's finite buffer by the
' time you reached the combined line and had to be found by scrolling
' back up. VlaSelfTests' pure half needed a new cross-module accessor
' (VLA_Tests.VlaSelfTestLastResult, AS7.1) since its mPass/mFail/
' mFailedNames are Private to that module; its host half, and both
' VerifyReports halves, already live in this module so are read
' directly. Two correctness fixes made along the way, both required for
' the new summary to be accurate rather than silently misleading:
'   - VerifyReport's "no Output sheet" early exit used to bypass
'     Report()/mFail entirely (a bare Debug.Print), so it returned False
'     with mFail = 0 - a comprehensive summary reading mFail alone would
'     have shown "0 failed" under a FAIL verdict. Now flows through
'     Report() like VerifyReportInterpreter's own three early exits
'     already did, so the reason is always in mFailedNames too.
'   - VerifyReport and VerifyReportInterpreter both now reset
'     mFailedNames at their own top (matching the mPass/mFail reset
'     already there, and VlaSelfTestHost's own precedent) - previously
'     only VlaSelfTestHost ever reset the Collection the three of them
'     share, so a VerifyReport call made after a VlaSelfTestHost run in
'     the same session could otherwise inherit stale host failure names.
' GPIVOT.4: VerifyReportChecks gains real state assertions for the
' CRUD-completeness round: pivot-sort/pivot-sort-by-value (SalesPivot/
' Region and FullPivot/Product each sorted descending then ascending -
' the FINAL, checkable state is always ascending, a genuine transition
' from the descending sort immediately before it), pivot-rename
' (RenameMePivot/RenamedPivot - old name gone, new name resolves),
' pivot-clear (ClearMePivot survives but its one row field and one
' value field are both gone - a real, distinct state from pivot-delete),
' pivot-remove-field (RemoveFieldMePivot - Product hidden, Region
' untouched, proving selective removal not a wholesale reset), and
' pivot-source (SourceTestPivot - built from N1:S7 missing a new eighth
' "West" row on purpose, then repointed to N1:S8; West actually showing
' up as a Region PivotItem is the real proof ChangePivotCache-plus-
' refresh pulled in genuinely new data). Each on its own dedicated
' pivot, deliberately, so none of these destructive/identity-changing
' proofs could collide with SalesPivot's or FullPivot's own already-
' established checks.
' GPIVOT.3: VerifyReportChecks gains real state assertions for
' pivot-subtotals-hide/-show/pivot-blank-line-add/-remove, and one for
' pivot-layout - the report-layout knobs closing out G-PIVOT.
' FIRST VERSION also checked PivotField.LayoutForm on Region/Product,
' expecting it to mirror RowAxisLayout's own compact/tabular/outline
' state - wrong, caught live (both checks read back the same value
' regardless of which layout had actually been applied): LayoutForm is
' a different, older per-field enum (XlLayoutFormType - Microsoft's own
' docs give only xlOutline/xlTabular, no compact option) entirely
' unrelated to RowAxisLayout's own XlLayoutRowType parameter, and per
' Microsoft's own reference there is no object-model readback for
' XlLayoutRowType at all. Both checks removed - pivot-layout's own live
' proof is necessarily thinner than every other pivot verb's, the same
' honestly-named limit VlaPivotRefresh's own comment already accepts.
' What stays checkable and real: SalesPivot's own Region field (already
' asserted collapsed above) gets a fresh post-layout-switch ShowDetail
' re-check, not an assumption that RowAxisLayout (table-wide, re-forms
' every row field at once) leaves an already-collapsed field's per-
' PivotItem state alone - the same class of Compact-Form interaction
' that broke VlaPivotSetShowDetail's first version.
' Subtotals/LayoutBlankLine each get one real distinguishing-change
' proof (SalesPivot/Region) plus one hide-then-show or add-then-remove
' round trip (FullPivot/Product), matching the collapse/expand
' precedent's own honestly-named limit: end-state alone can't
' distinguish "reversed" from "never touched."
' GPIVOT.2: VerifyReportChecks gains real state assertions for
' pivot-refresh/-refresh-all/-delete/-collapse/-expand - SalesPivot's
' own Region field ends collapsed, FullPivot's own Product field ends
' expanded after a collapse-then-expand round trip (a real limit named
' rather than overclaimed: end-state alone can't distinguish "reversed"
' from "untouched"), and TempPivot - a throwaway pivot, TempTable's
' own precedent - is confirmed actually removed, not just cleared.
' Checked per PIVOT ITEM, not PivotField.ShowDetail directly - the
' first version's field-level read crashed live (run-time error 1004)
' before this version was ever committed, caught the same live run
' that found VlaPivotSetShowDetail's own first-version bug
' (VLA_Runtime.bas has the full reasoning: Compact Form, the default
' row layout, makes field-level ShowDetail unreliable).
' IN.3: VerifyReportInterpreter - the interpreter-side counterpart to
' VerifyReport this item's own opening line always meant ("instructions.txt
' produces identical Output sheets under both backends"). VerifyReport's
' own 30-odd CheckV/Report cell checks are factored out, unchanged, into
' VerifyReportChecks(ws) so both backends are checked against the same
' hand-computed expected values (IN3.2's own two-sided precedent, widened
' from four hand-picked statement forms to the whole corpus). Unlike
' VerifyReport, needs no prior manual Run - it compiles instructions.txt
' itself (step tracking off, VLA_Interpreter.bas's own IN.3 note has the
' full reasoning) and calls VlaInterpret for real against a freshly
' deleted-and-recreated Output sheet, so no check can coast on a prior
' run's leftover cell. AS.6-guarded in three stages (compile/run/check).
' Deliberately NOT dispatched from VlaSelfTestHost - see this function's
' own header note for why (mirrors VerifyReport's own reasoning for
' staying manual). Found, and names rather than builds, real structured-
' exception-handling remainder - see docs/BETA_REARVIEW.md's IN.3 entry and
' VLA_Interpreter.bas's own IN.3 note for the full reasoning. Also adds
' VerifyReports, VlaSelfTests's own convenience shape - VerifyReport then
' VerifyReportInterpreter, one call, order load-bearing (see its own
' header note).
' IN.3 (three live reloads later, same session): the owner asked
' directly whether DynamicSet's CallByName Let/Set heuristic
' (VLA_Interpreter.bas) could still be trusted after three straight real
' members broke it (value/size/color) - answered by counting the WHOLE
' corpus's own real usage rather than patching the next crash, 15
' members total, all converted to native dispatch in one pass
' (DynamicSet's own header note has the full reasoning). Two more live
' pins here (font.bold, columns.hidden - different parent types than
' size/color already covered) plus one for a separate, silent bug the
' same audit surfaced (ExecSet treating a bare dotted-global place atom,
' application.screenupdating among them, as a plain variable - "Turn off
' screen updating." never touched the real Application object, all
' session, no error ever raised for it).
' IN2.5: TestInterpreterNamedArgs - four representative live pins for
' IN.2's named-argument dispatch (VLA_Interpreter.bas's own IN2.5
' header note has the full census and reasoning): protect/unprotect
' (Worksheet), copy :destination (Range, a Range-valued keyword
' argument), removeduplicates :columns :header (Range, two keyword
' arguments including an Excel enum constant). close/printout/
' exportasfixedformat are deliberately not exercised, for the same
' reason msgbox/inputbox never are. Also fixed a labeling mistake this
' pass's own review caught: TestInterpreterControlFlow's (VLA_Tests.
' bas) and TestInterpreterForEach's Report/CheckV name strings said
' "in2.1:" - the real IN2.1 tag (a different, prior host-run bugfix) -
' when they meant IN2.3, cosmetic only (display labels, not behavior)
' but worth fixing rather than compounding a homograph SD-9 already
' names as this project's own founding incident.
' IN2.4: TestStmtParity widened - for-each/do-until/select added once
' IN2.3 gave the interpreter its own implementation of each to check
' against the emitter's independently-implemented one (native VBA
' control flow vs. hand-rolled dispatch + the mLoopBreak flag) - see
' this module's own IN2.4 note on TestStmtParity for the full
' reasoning. Each of the three programs also exercises exit-for/
' exit-do, IN2.3's own required companion, so a loop that cannot be
' broken early is not left half-proven. No harness change needed:
' CheckStmtParity/DropParityScratch/the probe-cell mechanism are
' unchanged, exactly the "the mechanism was already the right shape"
' case F.1's ABI is meant to produce.
' A real bug, caught by the owner's own live host run, not by this
' pass's own static self-review: the for-each program's loop variable,
' 'c', was never declared - the exact same undeclared-loop-variable
' mistake this item's own IN.3 predecessor already found and fixed
' once for 'for's counter, recurring here because that earlier fix was
' not generalized into a habit of checking EVERY loop variable a new
' raw-VLA test program introduces, only the one that had just failed.
' Fixed by adding '(dim c)' alongside the other declarations. The
' interpreter side was never at risk - VlaInterpret's frame is a
' dynamically-typed dict, so dim is bookkeeping there, not a
' requirement - only the emitter's live VBA compile, gated by Option
' Explicit, could ever have caught this, which is exactly why this
' harness runs the program for real instead of only interpreting it.
' IN2.3: TestInterpreterForEach - for-each over a real (range "A1:A3"),
' live, summing each cell's value - IN.2's remainder (VLA_Interpreter.
' bas's own IN2.3 header note has the full reasoning). Lives here, not
' in the pure suite, because the corpus's own for-each usage IS a range
' ("Remember range B2:B4 as results. For each r in results...") and
' this interpreter has no (new Collection) support to build one purely
' - a separate, pre-existing gap this item does not touch. Dispatched
' from VlaSelfTestHost right after TestInterpreterObjectDispatch.
' IN3.2: TestStmtParity - IN.3's statement-level parity widening, now
' that IN.2 gives the interpreter a real place to write. Five programs
' (if x2, for, while, set!) run live under both backends against a
' shared probe cell, read back natively (never through either backend's
' own read path) and checked two ways: each backend against a
' hand-computed expected value, and the two backends against each
' other - IN.3's own text is explicit that parity alone proves
' consistency, not truth. The emitter side reuses VLA_DevRig's
' VlaTryBuild (the statement sibling of TestExprParity's
' VlaTryValueBuild) under its own scratch module,
' VLA_Scratch_StmtParity; DropParityScratch is now parameterized on
' the module name so both parity tests share it instead of a second
' near-duplicate. Dispatched from VlaSelfTestHost right after
' TestExprParity.
' IN2.0: TestInterpreterObjectDispatch - proves IN.2's new object-
' place/dot-dispatch/computed-set! mechanism (VLA_Interpreter.bas)
' against a REAL worksheet: (range addr) as a place helper, '.' reads
' and multi-hop chains (font.bold), '.' in statement position as a
' real action (ClearContents), set! to both a bare computed place and
' an explicit '.' place, a dotted-global chain (activesheet.name)
' settling IN.0.5's own "open question" the measurement raised but
' did not settle, and the effect log widening to record the new,
' genuinely-external effects. This is exactly what IN0.5's own "out of
' scope on purpose" note reserved for a live Excel object model - why
' it lives here, not in the pure suite. Dispatched from
' VlaSelfTestHost, after TestExprParity (and, since IN3.2, TestStmtParity).
' IN3.1: VlaSelfTests - a convenience wrapper (owner request: "I'm
' lazy") that runs VLA_Tests.VlaSelfTest then VlaSelfTestHost in one
' call and prints a combined verdict. Lives here, not in VLA_Tests.bas
' - F.11 split this module OUT specifically so the pure half never
' depends on the host half, so a combined runner has to sit on the
' host side of that line. Deliberately does not also run VerifyReport
' - that needs a prior real Run (the Output sheet populated), which
' this function cannot assume happened.
' IN3.0: TestExprParity - IN.3's dual-mode parity harness, scoped
' honestly (see VLA_Interpreter.bas's IN3_5.0 note for the full
' reasoning): the interpreter cannot write worksheet ranges yet
' (IN.0.5 reserved that for IN.2's CallByName dispatch), so "identical
' Output sheets" cannot be checked today. What CAN be checked live is
' a bare arithmetic expression - VLA_Interpreter.VlaEvalExpression's
' in-memory answer against the SAME expression compiled by the real
' emitter, injected into a scratch module, and run for real, via
' VLA_DevRig's already-proven L6 scratch mechanism (VlaTryValueBuild +
' VlaCompileToModule + Application.Run) rather than new plumbing.
' DropParityScratch is an R7 duplicate of VLA_DevRig's own
' TryDropScratch, scoped to its own module name (VLA_Scratch_Parity)
' so this test can never collide with a developer's own live
' VlaTryValue session in the Immediate window. Dispatched from
' VlaSelfTestHost, right after TestRuntimeModule.
' F11.0: new module (F.11 - "a human at a Windows box is the velocity
' ceiling and the bus factor", the roadmap's own words for why this
' item was promoted to first). Everything here needs a LIVE workbook
' with real sheet/range/VBProject/Names state, as opposed to
' VLA_Tests.bas and VLA_Tests_Grammar.bas, which now hold only pure
' compiler-pipeline pins (tokenize/parse/expand/emit/interpret,
' asserted on returned strings and Collections, no Excel object model
' touched). Moved here, verbatim except where noted: VerifyReport (the
' whole function - it was already its own host-only entry point, just
' not yet its own file); TestRuntimeModule + its DevModuleText helper
' (whole subs - VBProject/CodeModule reads need "Trust access to the
' VBA project object model"); and two extracted fragments that used to
' be the host-dependent TAIL of an otherwise-pure test - TestHelpers'
' scratch-sheet section (VlaFindRow/VlaEnsureSheet/range-backed
' VlaCount/VlaItem/VlaFirst/VlaLast) is now TestHelpersHost, and
' TestRuntimeTrace's workbook-Name-persistence section is now
' TestRuntimeTraceHost; the pure halves of both stayed under their
' original names in VLA_Tests.bas, unchanged, still in VlaSelfTest's
' dispatch list. New dispatcher here, VlaSelfTestHost, mirrors
' VlaSelfTest's shape but is a genuinely separate run (own counters,
' own summary) rather than a size-only split like F.8's - the two
' halves are meant to run independently: VlaSelfTest wherever VBA
' executes at all, VlaSelfTestHost/VerifyReport only at a Windows box
' with this workbook live and (for TestRuntimeModule) VBProject trust
' granted. Report/CheckV are duplicated here (R7: self-containment
' across a real architectural boundary, not just a size split) rather
' than promoted Public on VLA_Tests.bas the way F.8's shared assertion
' helpers were - sharing counters across a pure run and a host run
' would conflate two reports that are meant to answer different
' questions on different machines.

' =====================================================================
'  VLA_Tests_Host - every test that needs a live Excel: real sheet/
'  range state (TestHelpersHost), VBProject/CodeModule access
'  (TestRuntimeModule), a live emitter-vs-interpreter comparison
'  (TestExprParity, IN.3), workbook Name persistence
'  (TestRuntimeTraceHost), and the post-Run output check
'  (VerifyReport). Dev-only, like VLA_Tests.bas and
'  VLA_Tests_Grammar.bas: NOT shipped in the add-in build.
'
'  VlaSelfTestHost  runs the five dispatched host pins and prints its
'                 own PASS/FAIL summary, same shape as VlaSelfTest.
'                 Requires: this workbook open and live; VBProject
'                 trust granted (TestRuntimeModule and TestExprParity
'                 both fail loudly, not silently, if that trust is
'                 absent - neither needs it to report, only to pass).
'
'  VlaSelfTests   convenience: VlaSelfTest (VLA_Tests.bas) then
'                 VlaSelfTestHost, one call. Does not also run
'                 VerifyReport - that needs a prior real Run.
'
'  VerifyReport   unchanged in behavior and calling convention from
'                 before this split - machine-checks instructions.txt's
'                 end state on the Output sheet. Run it right after
'                 clicking Run, same as always.
'
'  VerifyReportInterpreter  IN.3's interpreter-side counterpart -
'                 VerifyReport's own checks (VerifyReportChecks, shared)
'                 run against a live interpreter execution of
'                 instructions.txt itself. Needs no prior Run; compiles and
'                 executes it directly. Also manual, not dispatched from
'                 VlaSelfTestHost - see its own header note.
'
'  VerifyReports  convenience: VerifyReport then VerifyReportInterpreter,
'                 one call, VlaSelfTests's own shape. Order matters -
'                 VerifyReport must run first, before VerifyReportInterpreter's
'                 own run deletes and rebuilds the Output sheet it reads.
'                 Still needs a prior real emitter Run for its own half.
'
'  LAYER:     Harness (dev-only; never ships - see REBUILD.md SS3
'             Layer 5)
'  MAY CALL:  VLA_Runtime, VLA_English (DevModuleText's text probes),
'             VLA (VlaCompileToModule, for TestExprParity/TestStmtParity's
'             live scratch injection), VLA_Interpreter (VlaEvalExpression
'             and VlaInterpret, IN.3's in-memory half), VLA_Events (IN.7,
'             the sheet-change registry), VLA_DevRig
'             (VlaTryValueBuild and, since IN3.2, VlaTryBuild - IN.3's
'             emitter-side scratch wrappers, L6's already-proven
'             mechanism, reused rather than duplicated), VLA_Tests
'             (VlaSelfTest, called once by VlaSelfTests - the one
'             intentional exception to this module's "host only" scope,
'             since a pure call adds no requirement a host module
'             doesn't already have)
'  SHIPS:     nowhere. Dev-rig only, like VLA_DevRig.
'  PAYS INTO: F.11 (this split - the roadmap's own words: "pays into
'             every section, forever," since every future pass can
'             now iterate against VlaSelfTest alone without a human
'             at a Windows box, and only needs this module's slower
'             loop when a change actually touches host state)
'  REASON:    see the F11.0 history note above.
' =====================================================================

Private mPass As Long
Private mFail As Long
Private mFailedNames As Collection
Private mVerdict As String   ' P-PRELUDE: VlaSelfTests' verdict, F.4's added by VlaSelfTestsAll
Private mWhoCalled As String ' SEC.35: what the probes kept, a line a call (the end of this module)

Public Function VlaSelfTestHost() As Boolean
    VLA_Provenance.VlaClosedToCells "VlaSelfTestHost"
    mPass = 0
    mFail = 0
    Set mFailedNames = New Collection
    Debug.Print "===== VLA SELF-TEST (HOST-REQUIRED) ====="

    TestHelpersHost
    TestRuntimeModule
    TestExprParity
    TestStmtParity
    TestInterpreterObjectDispatch
    TestInterpreterHostWorkbook
    TestSetFormulaSpillsWithoutImplicitIntersection
    TestSetFormulaRefusesEgress
    TestReplaceFormulasEgressHost
    TestOpenAsByHandHost
    TestSec26ValueSinkHost
    TestSec22ReplaceMemberHost
    TestInterpreterSheetChangeEvent
    TestInterpreterButtonClickEvent
    TestCompiledButtonClickParity
    TestExportSkeleton
    TestInterpreterForEach
    TestInterpreterNamedArgs
    TestRuntimeTraceHost
    TestEmbeddedTextFallback
    TestArraySlabHelpers
    TestAutoLoadRegistration
    TestU26MarkShowsQuote
    TestU29GivesBackExcel
    TestGFormulaCalculation
    TestLx14MarkNote
    TestControlsHost
    TestCompareAsACellHost
    TestControlsWithinHost
    TestIfComparesAsACellHost
    TestRefusedRowKeepsViewHost
    TestSheetHelpersHost
    TestUndoRosterHost
    TestSheetSentencesHost
    TestSheetPresentHost
    TestCellOfSheetHost
    TestUndoOwnTabHost
    TestUndoReachHost
    TestUndoMadeSheetsHost
    TestWhatChangedHost
    ' 2026-12-23, NOT RUN, and the suite says so below. On its first run
    ' in Excel, TestCellCallersHost ended Excel twice, and the suite's
    ' whole output with it: an access violation at the first instruction
    ' of VBE7's ProcCallEngine (a compiled procedure entered through a
    ' descriptor that points nowhere), after the control in A1 of its
    ' scratch workbook had answered and the guard had refused its first
    ' closed entry in A2, and before anything reached A3. Why is not
    ' known yet. A probe that needs no suite, for an Excel just opened
    ' that holds nothing unsaved: a new workbook active, a module of
    ' VLA.xlsm clicked, and this one line in the Immediate window, which
    ' should leave #VALUE! in both cells and print 2:
    '   Range("A1").Formula = "='VLA.xlsm'!OptimizeMemoRuns()": Range("A2").Formula = "='VLA.xlsm'!OptimizeMemoCount()": ? VLA_Provenance.VlaCellRefusals()
    ' The line is kept as it stood, one apostrophe from running again;
    ' nothing else of SEC.35 is changed (written by G-PARAPHRASE's
    ' session, whose pass the crash stopped).
    ' TestCellCallersHost
    Debug.Print "        sec.35: TestCellCallersHost NOT RUN: it ended Excel on 2026-12-23 (the note at its line in VlaSelfTestHost)"

    Debug.Print "===== HOST SELF-TEST: " & mPass & " passed, " & mFail & " failed ====="
    If mFail > 0 Then
        Debug.Print "===== FAILED TESTS (" & mFailedNames.Count & ") ====="
        Dim fn As Variant
        For Each fn In mFailedNames
            Debug.Print "  FAIL  " & fn
        Next fn
        Debug.Print "===== (paste the block above into a bug report) ====="
    End If
    VlaSelfTestHost = (mFail = 0)
End Function

' Convenience: both runs in one call, for a live Windows box with the
' workbook open (the only place VlaSelfTestHost can run anyway, so
' calling VlaSelfTest first from here adds no new requirement). Lives
' here rather than in VLA_Tests.bas on purpose - F.11 split this module
' OUT of VLA_Tests.bas specifically so the pure half never depends on
' the host half; a combined runner has to sit on the host side of that
' line, not the pure side. Prints both summaries in sequence (each
' function already prints its own) plus one combined verdict line.
' Does NOT run VerifyReport - that needs a prior, real Run (the Output
' sheet populated), which is a manual step this function cannot assume
' happened, so bundling it would just fail with "Run the program
' first" on a workbook nobody has run yet.
Public Function VlaSelfTests() As Boolean
    VLA_Provenance.VlaClosedToCells "VlaSelfTests"
    Dim pureOk As Boolean, hostOk As Boolean
    Dim purePass As Long, pureFail As Long, pureFailed As Collection
    Dim hostPass As Long, hostFail As Long, hostFailed As Collection

    VLA_DevRig.VlaProfileLeg "pure"   ' P-PRELUDE: VlaProfileAll's legs, nothing unprofiled
    pureOk = VLA_Tests.VlaSelfTest()
    VLA_Tests.VlaSelfTestLastResult purePass, pureFail, pureFailed

    VLA_DevRig.VlaProfileLeg "host"
    hostOk = VlaSelfTestHost()
    hostPass = mPass : hostFail = mFail : Set hostFailed = mFailedNames

    mVerdict = IIf(pureOk, "pure PASS", "pure FAIL") & _
               " (" & purePass & "/" & (purePass + pureFail) & ")" & _
               ", " & IIf(hostOk, "host PASS", "host FAIL") & _
               " (" & hostPass & "/" & (hostPass + hostFail) & ")"
    Debug.Print "===== VLA SELF-TESTS: " & mVerdict & " ====="
    Dim fn As Variant
    If pureFail > 0 Then
        Debug.Print "----- pure failures (" & pureFailed.Count & ") -----"
        For Each fn In pureFailed
            Debug.Print "  FAIL  " & fn
        Next fn
    End If
    If hostFail > 0 Then
        Debug.Print "----- host failures (" & hostFailed.Count & ") -----"
        For Each fn In hostFailed
            Debug.Print "  FAIL  " & fn
        Next fn
    End If
    Debug.Print "(VerifyReport is separate - Run the program first, then VerifyReport)"
    VlaSelfTests = pureOk And hostOk
End Function

' Convenience: literally everything that's excluded from the two runs
' above purely for being SLOW, not for needing a prior manual step or
' crossing a deliberate architecture boundary - so nobody has to
' remember a test's name to run it. VlaSelfTestScale's own shape
' (mRunScaleTests, VLA_Tests.bas), just wrapping the combined pure+host
' runner instead of the pure half alone, plus TestF4RealCorpusShadow
' (VLA_Tests_Grammar.bas) - the one real-corpus F.4 audit deliberately
' kept out of the routine suite for its own O(N^2) cost (its own
' header, and BETA_REARVIEW.md's F.4 entry, have the full reasoning).
' Several minutes slower than VlaSelfTests; use before a release, or
' after touching AuditCrossRuleShadow/ExpandMacros/cdr/ListTail/
' tablespec's own walk.
' NOT included, on purpose, for DIFFERENT reasons than "too slow, easy
' to forget": VerifyReport/VerifyReportInterpreter need a prior manual
' Run first (an Output sheet this function has no way to populate for
' you - see VlaSelfTests's own header); VlaLintCheck (VLA_Tests.bas)
' does real disk I/O by design, a boundary VlaSelfTest/VlaSelfTests
' deliberately hold that this convenience function has no business
' quietly breaking. Those three stay exactly as manual as they already
' were - this only sweeps up the ones whose sole reason for exclusion
' was cost.
Public Function VlaSelfTestsAll() As Boolean
    VLA_Provenance.VlaClosedToCells "VlaSelfTestsAll"
    VLA_Tests.mRunScaleTests = True
    On Error GoTo cleanup

    Dim baseOk As Boolean
    baseOk = VlaSelfTests()   ' prints its own full pure+host summary above

    Dim beforePass As Long, beforeFail As Long, failedNames As Collection
    VLA_Tests.VlaSelfTestLastResult beforePass, beforeFail, failedNames
    Dim beforeFailedCount As Long
    beforeFailedCount = failedNames.Count

    VLA_DevRig.VlaProfileLeg "F.4"   ' P-PRELUDE
    VLA_Tests_Grammar.TestF4RealCorpusShadow
    VLA_DevRig.VlaProfileLeg "other"

    VLA_Tests.mRunScaleTests = False

    Dim afterPass As Long, afterFail As Long
    VLA_Tests.VlaSelfTestLastResult afterPass, afterFail, failedNames   ' same live Collection, possibly longer now

    Dim extraFail As Long
    extraFail = afterFail - beforeFail
    Debug.Print "----- plus F.4's real-corpus audit (scale cases already folded into the pure count above): " & _
                IIf(extraFail = 0, "PASS", "FAIL (" & extraFail & ")") & " -----"
    mVerdict = mVerdict & ", F.4 " & IIf(extraFail = 0, "PASS", "FAIL (" & extraFail & ")")
    If extraFail > 0 Then
        Dim i As Long
        For i = beforeFailedCount + 1 To failedNames.Count
            Debug.Print "  FAIL  " & failedNames.Item(i)
        Next i
    End If

    VlaSelfTestsAll = baseOk And (extraFail = 0)
    Exit Function
cleanup:
    Dim n As Long, s As String, d As String
    n = Err.Number: s = Err.Source: d = Err.Description
    VLA_Tests.mRunScaleTests = False
    Err.Raise n, s, d
End Function

' P-PRELUDE: the last verdict VlaSelfTests printed, "pure PASS (n/n), host
' PASS (n/n)", with ", F.4 PASS" after it when VlaSelfTestsAll ran - for
' VlaProfileAll, whose report would otherwise bury it, to print last.
Public Function VlaSelfTestsVerdict() As String
    VLA_Provenance.VlaClosedToCells "VlaSelfTestsVerdict"
    VlaSelfTestsVerdict = mVerdict
End Function

' F11.0: the host-dependent tail of VLA_Tests.bas's TestHelpers - a
' scratch sheet's VlaFindRow/VlaEnsureSheet, and range-backed
' VlaCount/VlaItem/VlaFirst/VlaLast (the pure list-backed half of each
' stayed in TestHelpers). Needs a live workbook to create, populate,
' and delete a real worksheet.
Private Sub TestHelpersHost()
    ' VlaFindRow / VlaEnsureSheet on a scratch sheet.
    Dim prior As Worksheet
    Set prior = ActiveSheet
    VlaEnsureSheet "VlaSelfTestSheet"
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets("VlaSelfTestSheet")
    Report "VlaEnsureSheet created it", Not ws Is Nothing, "missing"
    ws.Activate
    ws.Cells(2, 1).Value = "Widget"
    Report "VlaFindRow finds", VlaFindRow("Widget", "a") = 2, "got " & VlaFindRow("Widget", "a")
    Report "VlaFindRow miss is 0", VlaFindRow("Nope", "a") = 0, "got " & VlaFindRow("Nope", "a")

    ' B1: VlaCount answers lists directly and delegates ranges to
    ' Excel's COUNT (numbers only) - the pre-B1 behavior, unchanged.
    Dim tc As New Collection
    tc.Add 10
    tc.Add 20
    tc.Add 30
    Report "VlaCount on a list", VlaCount(tc) = 3, "got " & VlaCount(tc)
    ws.Range("B1").Value = 1
    ws.Range("B2").Value = 2
    ws.Range("B3").Value = "text"
    Report "VlaCount on a range counts numbers", VlaCount(ws.Range("B1:B3")) = 2, _
           "got " & VlaCount(ws.Range("B1:B3"))

    ' B7: element access - lists and ranges through one helper family.
    Report "VlaItem on a list", VlaItem(tc, 2) = 20, "got " & VlaItem(tc, 2)
    Report "VlaFirst on a list", VlaFirst(tc) = 10, "got " & VlaFirst(tc)
    Report "VlaLast on a list", VlaLast(tc) = 30, "got " & VlaLast(tc)
    Report "VlaFirst on a range", VlaFirst(ws.Range("B1:B3")) = 1, _
           "got " & VlaFirst(ws.Range("B1:B3"))

    ' G-SORTFILTER: a sheet column letter becomes its position inside
    ' the range - the sort key and the filter field both - and a column
    ' outside the range (or past Excel's last) refuses by name.
    Report "VlaColumnInRange: the range's first column is 1", _
           VlaColumnInRange(ws.Range("C5:F9"), "c") = 1, "got " & VlaColumnInRange(ws.Range("C5:F9"), "c")
    Report "VlaColumnInRange: its last column is 4", _
           VlaColumnInRange(ws.Range("C5:F9"), "F") = 4, "got " & VlaColumnInRange(ws.Range("C5:F9"), "F")
    Dim colBad As Variant
    Dim colDesc As String
    Dim colIgnored As Long
    For Each colBad In Array("b", "g", "zzz")
        colDesc = ""
        On Error Resume Next
        Err.Clear
        colIgnored = VlaColumnInRange(ws.Range("C5:F9"), CStr(colBad))
        colDesc = Err.Description
        On Error GoTo 0
        Report "VlaColumnInRange: column " & UCase$(colBad) & " outside C5:F9 refuses by name", _
               InStr(1, colDesc, "is not one of range C5:F9's own columns", vbTextCompare) > 0, "got: " & colDesc
    Next colBad

    ' The filter field: the same position, after the one-set-per-sheet
    ' and empty-range checks. A1:B3 holds Widget and the B1:B3 values
    ' above; C5:F9 is empty, which Excel itself refuses with advice to
    ' "select a single cell" - these read the Frazaro refusal instead, and
    ' prove it leaves no filter buttons behind.
    Report "VlaFilterField: column B of A1:B3 is field 2", _
           VlaFilterField(ws.Range("A1:B3"), "b") = 2, "got " & VlaFilterField(ws.Range("A1:B3"), "b")
    colDesc = ""
    On Error Resume Next
    Err.Clear
    colIgnored = VlaFilterField(ws.Range("C5:F9"), "d")
    colDesc = Err.Description
    On Error GoTo 0
    Report "VlaFilterField: an empty range refuses by name", _
           InStr(1, colDesc, "range C5:F9 is empty", vbTextCompare) > 0, "got: " & colDesc
    colDesc = ""
    On Error Resume Next
    Err.Clear
    VlaAddFilters ws.Range("C5:F9")
    colDesc = Err.Description
    On Error GoTo 0
    Report "VlaAddFilters: an empty range refuses by name", _
           InStr(1, colDesc, "range C5:F9 is empty", vbTextCompare) > 0, "got: " & colDesc
    Report "VlaAddFilters: the refusal left no filter buttons", ws.AutoFilterMode = False, "buttons are on"

    ' G-TEXT slice 1: VlaTextOp's Excel-named changes against Excel's own
    ' worksheet functions, the oracle the pure suite cannot reach. A
    ' failure here means the rule written down in VlaTextOp's header is
    ' not Excel's after all, for that input.
    Dim txSample As Variant
    For Each txSample In Array("o'neil", "smith-jones", "don't", "3rd quarter", "(note) hello", _
                               "MCDONALD and co", "x2y", "a_b", ChrW$(233) & "lan vital", _
                               "stra" & ChrW$(223) & "e", "")
        CheckV "VlaTextOp after any non-letter is Excel's PROPER: [" & txSample & "]", _
               VlaTextOp(CStr(txSample), "capitalize-after-non-letter"), _
               Application.WorksheetFunction.Proper(CStr(txSample))
    Next txSample
    For Each txSample In Array("  a   b  ", "a", "   ", "x  y z  ", "no extra")
        CheckV "VlaTextOp remove-extra-spaces is Excel's TRIM: [" & txSample & "]", _
               VlaTextOp(CStr(txSample), "remove-extra-spaces"), _
               Application.WorksheetFunction.Trim(CStr(txSample))
    Next txSample
    CheckV "VlaTextOp remove-non-printing is Excel's CLEAN", _
           VlaTextOp("a" & vbTab & "b" & vbCrLf & "c" & Chr$(1) & Chr$(31) & "d" & Chr$(127), "remove-non-printing"), _
           Application.WorksheetFunction.Clean("a" & vbTab & "b" & vbCrLf & "c" & Chr$(1) & Chr$(31) & "d" & Chr$(127))
    ' WorksheetFunction has no Upper or Lower (VBA's UCase/LCase stand in
    ' for them - found live, error 438), so Excel is asked through a real
    ' =UPPER()/=LOWER() formula over the same text in a cell. M1:M4 sit
    ' left of Z, the empty column checked below.
    ws.Range("M1").Value = "abc " & ChrW$(233) & ChrW$(223) & " 12"
    ws.Range("M2").Formula = "=UPPER(M1)"
    ws.Range("M3").Value = "ABC " & ChrW$(201) & " 12"
    ws.Range("M4").Formula = "=LOWER(M3)"
    CheckV "VlaTextOp upper is Excel's UPPER", _
           VlaTextOp(CStr(ws.Range("M1").Value), "upper"), CStr(ws.Range("M2").Value)
    CheckV "VlaTextOp lower is Excel's LOWER", _
           VlaTextOp(CStr(ws.Range("M3").Value), "lower"), CStr(ws.Range("M4").Value)

    ' VlaTextInRange on real cells: H1:H9 holds one of each kind of
    ' value, and H4's formula makes the area mixed, so each text cell is
    ' asked whether it holds a formula. After "upper" only the text
    ' changed, and text Excel would have read as a logical or a formula
    ' came back as text.
    ws.Range("H1").Value = "widget"
    ws.Range("H2").Value = 42
    ws.Range("H3").Value = DateSerial(2026, 1, 2)
    ws.Range("H4").Formula = "=""ab""&""c"""
    ws.Range("H5").Value = "'true"
    ws.Range("H6").Value = "'=hyperlink(""x"")"
    ws.Range("H8").Value = CVErr(xlErrNA)
    ws.Range("H9").Value = "MiXeD"
    VlaTextInRange ws.Range("H1:H9"), "upper"
    CheckV "VlaTextInRange upper: text changed", ws.Range("H1").Value, "WIDGET"
    Report "VlaTextInRange upper: a number stays a number", VarType(ws.Range("H2").Value) = vbDouble, _
           "VarType " & VarType(ws.Range("H2").Value)
    Report "VlaTextInRange upper: a date stays a date", VarType(ws.Range("H3").Value) = vbDate, _
           "VarType " & VarType(ws.Range("H3").Value)
    Report "VlaTextInRange upper: a formula showing text is still a formula", ws.Range("H4").HasFormula = True, _
           "H4 now holds " & ws.Range("H4").Formula
    CheckV "VlaTextInRange upper: the formula's result is its own, not upper-cased", ws.Range("H4").Value, "abc"
    Report "VlaTextInRange upper: text that reads as TRUE stays text", VarType(ws.Range("H5").Value) = vbString, _
           "VarType " & VarType(ws.Range("H5").Value)
    CheckV "VlaTextInRange upper: and says TRUE", ws.Range("H5").Value, "TRUE"
    Report "VlaTextInRange upper: text starting = never becomes a formula", ws.Range("H6").HasFormula = False, _
           "H6 now holds " & ws.Range("H6").Formula
    CheckV "VlaTextInRange upper: and is the upper-cased text", ws.Range("H6").Value, "=HYPERLINK(""X"")"
    Report "VlaTextInRange upper: a blank cell stays blank", IsEmpty(ws.Range("H7").Value), "H7 is no longer blank"
    Report "VlaTextInRange upper: an error stays an error", VarType(ws.Range("H8").Value) = vbError, _
           "VarType " & VarType(ws.Range("H8").Value)
    CheckV "VlaTextInRange upper: the last text cell changed too", ws.Range("H9").Value, "MIXED"

    ' An area with no formulas at all, and the text that Excel would
    ' have read as a number: "  00123 " trimmed must keep its zeros.
    ws.Range("J1").Value = "'  00123 "
    ws.Range("J2").Value = ChrW$(160) & "a  " & ChrW$(160) & "b"
    ws.Range("J3").Value = "   "
    ws.Range("J4").Value = "no change"
    VlaTextInRange ws.Range("J1:J4"), "remove-extra-spaces"
    Report "VlaTextInRange trim: text that reads as a number stays text", VarType(ws.Range("J1").Value) = vbString, _
           "VarType " & VarType(ws.Range("J1").Value)
    CheckV "VlaTextInRange trim: and keeps its zeros", ws.Range("J1").Value, "00123"
    CheckV "VlaTextInRange trim: non-breaking spaces closed up to one ordinary space", ws.Range("J2").Value, "a b"
    Report "VlaTextInRange trim: a cell of spaces is left blank", IsEmpty(ws.Range("J3").Value), _
           "J3 holds [" & ws.Range("J3").Value & "]"
    CheckV "VlaTextInRange trim: text with nothing to change is untouched", ws.Range("J4").Value, "no change"

    ' One cell (Range.Value is then a scalar, not an array), and a whole
    ' column read only as far as the used range - a column past it is
    ' nothing to do, not an error.
    ws.Range("K1").Value = "a" & vbLf & "b"
    VlaTextInRange ws.Range("K1"), "remove-non-printing"
    CheckV "VlaTextInRange clean: one cell, its line break gone", ws.Range("K1").Value, "ab"
    ws.Range("L1").Value = "ABC"
    ws.Range("L2").Value = "o'NEIL"
    VlaTextInRange ws.Columns("L"), "capitalize-after-non-letter"
    CheckV "VlaTextInRange capitalize, a whole column: L1", ws.Range("L1").Value, "Abc"
    CheckV "VlaTextInRange capitalize, a whole column: L2", ws.Range("L2").Value, "O'Neil"
    Dim txDesc As String
    txDesc = ""
    On Error Resume Next
    Err.Clear
    VlaTextInRange ws.Columns("Z"), "upper"
    txDesc = Err.Description
    On Error GoTo 0
    Report "VlaTextInRange: a column with nothing in it is nothing to do", Len(txDesc) = 0, "raised: " & txDesc

    ' An unknown change refuses before a cell is touched.
    txDesc = ""
    On Error Resume Next
    Err.Clear
    VlaTextInRange ws.Range("H1:H9"), "sideways"
    txDesc = Err.Description
    On Error GoTo 0
    Report "VlaTextInRange: an unknown change refuses by name", _
           InStr(1, txDesc, "unknown change 'sideways'", vbTextCompare) > 0, "got: " & txDesc
    CheckV "VlaTextInRange: the refused change touched nothing", ws.Range("H1").Value, "WIDGET"

    ' G-TEXT slice 2: a range as one list, and one cell read as a value.
    ' N1:O3 is read row by row with O2 blank; O3 is a date, compared with
    ' the text this machine gives a date, so the pin holds on any region.
    ws.Range("N1").Value = "x"
    ws.Range("O1").Value = 7
    ws.Range("N2").Value = True
    ws.Range("N3").Value = "y"
    ws.Range("O3").Value = DateSerial(2026, 1, 2)
    CheckV "VlaJoinRange: row by row, blanks skipped, TRUE as Excel shows it", _
           VlaJoinRange(ws.Range("N1:O3"), ", "), "x, 7, TRUE, y, " & CStr(DateSerial(2026, 1, 2))
    CheckV "VlaJoinRange: a separator of its own", VlaJoinRange(ws.Range("N1:N3"), "; "), "x; TRUE; y"
    CheckV "VlaJoinRange: a whole column, its used cells only", VlaJoinRange(ws.Columns("N"), "|"), "x|TRUE|y"
    CheckV "VlaJoinRange: a column with nothing in it is nothing", VlaJoinRange(ws.Columns("Z"), ", "), ""
    ws.Range("P2").Value = CVErr(xlErrDiv0)
    txDesc = ""
    On Error Resume Next
    Err.Clear
    txDesc = VlaJoinRange(ws.Range("P1:P3"), ", ")
    txDesc = Err.Description
    On Error GoTo 0
    Report "VlaJoinRange: a cell holding an error refuses, naming the cell", _
           InStr(1, txDesc, "cell P2 holds an error", vbTextCompare) > 0, "got: " & txDesc
    ws.Range("Q1").Value = "file.tar.gz"
    CheckV "VlaTextBeside: one cell reads as its value", VlaTextBeside(ws.Range("Q1"), ".", "after", "last"), "gz"
    CheckV "VlaTextOp: one cell reads as its value", VlaTextOp(ws.Range("Q1"), "upper"), "FILE.TAR.GZ"
    txDesc = ""
    On Error Resume Next
    Err.Clear
    txDesc = VlaTextOp(ws.Range("Q1:Q2"), "upper")
    txDesc = Err.Description
    On Error GoTo 0
    Report "VlaTextOp: several cells where one value belongs refuse by name", _
           InStr(1, txDesc, "this needs one value", vbTextCompare) > 0, "got: " & txDesc
    TestTextFindReplaceHost
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    prior.Activate
End Sub

' G-TEXT slice 3: find and replace, and split, against real cells on a
' sheet of their own - split and search read the used range, so nothing
' else may sit on it. The column letters are chosen so each split has
' empty columns to its right, and the one that must refuse does not.
Private Sub TestTextFindReplaceHost()
    Dim ws3 As Worksheet
    Set ws3 = ActiveWorkbook.Worksheets.Add
    Dim d As String

    ' Replace, values only.
    ws3.Range("A1").Value = "Nan"
    ws3.Range("A2").Formula = "=TAN(0)"
    VlaReplaceInRange ws3.Range("A1:A2"), "an", "xy", "values"
    CheckV "VlaReplaceInRange: a value changes, any case", ws3.Range("A1").Value, "Nxy"
    CheckV "VlaReplaceInRange: a formula beside it keeps its own text", ws3.Range("A2").Formula, "=TAN(0)"
    ws3.Range("A3").Value = "Q"
    VlaReplaceInRange ws3.Range("A3"), "q", "=1+1", "values"
    Report "VlaReplaceInRange: a result starting = stays text, never a formula", _
           ws3.Range("A3").HasFormula = False And ws3.Range("A3").Value = "=1+1", _
           "A3 holds " & ws3.Range("A3").Formula
    ws3.Range("A4").Value = "N/A"
    VlaReplaceInRange ws3.Range("A4"), "N/A", 0, "values"
    Report "VlaReplaceInRange: N/A replaced by 0 is the number 0", _
           VarType(ws3.Range("A4").Value) = vbDouble And ws3.Range("A4").Value = 0, _
           "A4 holds [" & ws3.Range("A4").Value & "], VarType " & VarType(ws3.Range("A4").Value)
    ws3.Range("A5").Value = "n5"
    VlaReplaceInRange ws3.Range("A5"), "n", "-", "values"
    Report "VlaReplaceInRange: a plain negative number is a number, not marked text", _
           VarType(ws3.Range("A5").Value) = vbDouble And ws3.Range("A5").Value = -5, _
           "A5 holds [" & ws3.Range("A5").Value & "], VarType " & VarType(ws3.Range("A5").Value)
    ws3.Range("A6").Value = "'00123"
    VlaReplaceInRange ws3.Range("A6"), "1", "9", "values"
    Report "VlaReplaceInRange: a cell marked as text stays text", _
           VarType(ws3.Range("A6").Value) = vbString And ws3.Range("A6").Value = "00923", _
           "A6 holds [" & ws3.Range("A6").Value & "], VarType " & VarType(ws3.Range("A6").Value)
    ws3.Range("A7").Value = "x"
    VlaReplaceInRange ws3.Range("A7"), "X", "", "values"
    Report "VlaReplaceInRange: a cell left with nothing is empty", IsEmpty(ws3.Range("A7").Value), _
           "A7 holds [" & ws3.Range("A7").Value & "]"

    ' Replace, formulas only - on one cell (SpecialCells would read the
    ' whole sheet there, so it must not be used) and on a mixed pair.
    ws3.Range("B1").Formula = "=ABS(-2)"
    ws3.Range("B2").Value = "ABS"
    VlaReplaceInRange ws3.Range("B1"), "abs", "SIGN", "formulas"
    CheckV "VlaReplaceInRange formulas: one formula cell changes", ws3.Range("B1").Formula, "=SIGN(-2)"
    CheckV "VlaReplaceInRange formulas: and only that cell", ws3.Range("B2").Value, "ABS"
    ws3.Range("B3").Formula = "=ABS(-3)"
    ws3.Range("B4").Value = "ABS"
    VlaReplaceInRange ws3.Range("B3:B4"), "ABS", "SIGN", "formulas"
    Report "VlaReplaceInRange formulas: in a mixed range, the formula changes and the value stays", _
           ws3.Range("B3").Formula = "=SIGN(-3)" And ws3.Range("B4").Value = "ABS", _
           "B3 " & ws3.Range("B3").Formula & ", B4 " & ws3.Range("B4").Value
    d = ""
    On Error Resume Next
    Err.Clear
    VlaReplaceInRange ws3.Range("A1:A7"), "", "z", "values"
    d = Err.Description
    On Error GoTo 0
    Report "VlaReplaceInRange: empty text to replace refuses by name", _
           InStr(1, d, "the text to look for is empty", vbTextCompare) > 0, "got: " & d
    d = ""
    On Error Resume Next
    Err.Clear
    VlaReplaceInRange ws3.Range("A1:A7"), "a", "b", "comments"
    d = Err.Description
    On Error GoTo 0
    Report "VlaReplaceInRange: an unknown kind refuses by name", _
           InStr(1, d, "unknown kind 'comments'", vbTextCompare) > 0, "got: " & d

    ' Split as text: E1 splits; E2 has no separator; E3 is a formula
    ' showing text with one (left alone); E4 is a number (left alone).
    ws3.Range("E1").Value = "a,0042,7"
    ws3.Range("E2").Value = "b"
    ws3.Range("E3").Formula = "=""c,d"""
    ws3.Range("E4").Value = 42
    VlaSplitColumn ws3.Columns("E"), ",", "text"
    CheckV "VlaSplitColumn as text: the first piece stays", ws3.Range("E1").Value, "a"
    Report "VlaSplitColumn as text: 0042 is text with its zeros", _
           VarType(ws3.Range("F1").Value) = vbString And ws3.Range("F1").Value = "0042", _
           "F1 holds [" & ws3.Range("F1").Value & "], VarType " & VarType(ws3.Range("F1").Value)
    Report "VlaSplitColumn as text: 7 is text too", VarType(ws3.Range("G1").Value) = vbString, _
           "VarType " & VarType(ws3.Range("G1").Value)
    CheckV "VlaSplitColumn: a cell without the separator stays", ws3.Range("E2").Value, "b"
    Report "VlaSplitColumn: a formula is left alone", _
           ws3.Range("E3").HasFormula And IsEmpty(ws3.Range("F3").Value), "E3 " & ws3.Range("E3").Formula
    CheckV "VlaSplitColumn: a number is left alone", ws3.Range("E4").Value, 42

    ' Split reading numbers: only a plain number becomes a number.
    ws3.Range("I1").Value = "y|0042|7|-3.5|1E5|12345678901234567|3/4|=1+1"
    VlaSplitColumn ws3.Columns("I"), "|", "numbers"
    CheckV "VlaSplitColumn reading numbers: text stays text", ws3.Range("I1").Value, "y"
    Report "VlaSplitColumn reading numbers: 0042 stays text", VarType(ws3.Range("J1").Value) = vbString, _
           "VarType " & VarType(ws3.Range("J1").Value)
    Report "VlaSplitColumn reading numbers: 7 is a number", _
           VarType(ws3.Range("K1").Value) = vbDouble And ws3.Range("K1").Value = 7, _
           "K1 holds [" & ws3.Range("K1").Value & "], VarType " & VarType(ws3.Range("K1").Value)
    CheckV "VlaSplitColumn reading numbers: -3.5 is a number", ws3.Range("L1").Value, -3.5
    Report "VlaSplitColumn reading numbers: 1E5 stays text", VarType(ws3.Range("M1").Value) = vbString, _
           "VarType " & VarType(ws3.Range("M1").Value)
    Report "VlaSplitColumn reading numbers: 17 digits stay text, every digit kept", _
           VarType(ws3.Range("N1").Value) = vbString And ws3.Range("N1").Value = "12345678901234567", _
           "N1 holds [" & ws3.Range("N1").Value & "], VarType " & VarType(ws3.Range("N1").Value)
    Report "VlaSplitColumn: 3/4 never becomes a date", _
           VarType(ws3.Range("O1").Value) = vbString And ws3.Range("O1").Value = "3/4", _
           "O1 holds [" & ws3.Range("O1").Value & "], VarType " & VarType(ws3.Range("O1").Value)
    Report "VlaSplitColumn: a piece starting = stays text, never a formula", _
           ws3.Range("P1").HasFormula = False And ws3.Range("P1").Value = "=1+1", "P1 holds " & ws3.Range("P1").Formula

    ' A split that would write over a cell refuses, naming it.
    ws3.Range("R1").Value = "p,q"
    ws3.Range("S3").Value = "keep"
    d = ""
    On Error Resume Next
    Err.Clear
    VlaSplitColumn ws3.Columns("R"), ",", "text"
    d = Err.Description
    On Error GoTo 0
    Report "VlaSplitColumn: a cell in the way refuses, naming it", _
           InStr(1, d, "cell S3 holds something", vbTextCompare) > 0 And _
           InStr(1, d, "needs 1 empty column to its right, S,", vbTextCompare) > 0, "got: " & d
    CheckV "VlaSplitColumn: and nothing changed", ws3.Range("R1").Value, "p,q"
    d = ""
    On Error Resume Next
    Err.Clear
    VlaSplitColumn ws3.Columns("R"), "", "text"
    d = Err.Description
    On Error GoTo 0
    Report "VlaSplitColumn: an empty separator refuses by name", _
           InStr(1, d, "the text to split at is empty", vbTextCompare) > 0, "got: " & d

    ' Find and count: T1:U3 read row by row; T2 is an error value, T3 a
    ' number; V1:V2 hold a star, which is itself, not a wildcard.
    ws3.Range("T1").Value = "apple"
    ws3.Range("U1").Value = "Banana"
    ws3.Range("T2").Value = CVErr(xlErrNA)
    ws3.Range("U2").Value = "banana split"
    ws3.Range("T3").Value = 7
    ws3.Range("U3").Value = "BANANA"
    ws3.Range("V1").Value = "a*b"
    ws3.Range("V2").Value = "ab"
    CheckV "VlaFindText: the row of the first match, row by row", VlaFindText(ws3.Range("T1:U3"), "nan", "row"), 1
    CheckV "VlaFindText: its column number", VlaFindText(ws3.Range("T1:U3"), "nan", "column"), 21
    CheckV "VlaFindText: in a whole column", VlaFindText(ws3.Columns("U"), "split", "row"), 2
    CheckV "VlaFindText: a number's value is searched as text", VlaFindText(ws3.Range("T1:U3"), 7, "row"), 3
    CheckV "VlaFindText: nothing found is 0", VlaFindText(ws3.Range("T1:U3"), "kiwi", "row"), 0
    CheckV "VlaCountText: in any case", VlaCountText(ws3.Range("T1:U3"), "BANANA"), 3
    CheckV "VlaCountText: an error value holds no text", VlaCountText(ws3.Range("T1:U3"), "N/A"), 0
    CheckV "VlaCountText: a star is itself, not a wildcard", VlaCountText(ws3.Range("V1:V2"), "*"), 1
    d = ""
    On Error Resume Next
    Err.Clear
    d = CStr(VlaCountText(ws3.Range("T1:U3"), ""))
    d = Err.Description
    On Error GoTo 0
    Report "VlaCountText: empty text to look for refuses by name", _
           InStr(1, d, "the text to look for is empty", vbTextCompare) > 0, "got: " & d

    ' Last, since it widens the used range to the sheet's last column.
    ws3.Range("XFD1").Value = "a,b"
    d = ""
    On Error Resume Next
    Err.Clear
    VlaSplitColumn ws3.Columns("XFD"), ",", "text"
    d = Err.Description
    On Error GoTo 0
    Report "VlaSplitColumn: pieces past the sheet's last column refuse by name", _
           InStr(1, d, "past the sheet's last column", vbTextCompare) > 0, "got: " & d

    Application.DisplayAlerts = False
    ws3.Delete
    Application.DisplayAlerts = True
End Sub

' DI.2 Pass 3: VLA_IDE.VlaRegisterForAutoLoad/VlaUnregisterAutoLoad -
' the "Register for Auto-Load" ribbon command's own registry logic.
' Host-required: reads/writes real HKCU registry state via
' CreateObject("WScript.Shell"), and needs Application.Version.
'
' SEC.35: those two take no path now and act on the add-in's own file,
' so the test reaches the two procedures they call
' (VlaIdeAutoLoadRegisterIn, VlaIdeAutoLoadUnregisterIn), through
' AutoLoadRegister and AutoLoadUnregister below, handing each the
' registry object it made itself and a path of no file.
'
' Deliberately uses a synthetic, never-real path rather than
' ThisWorkbook.FullName - registering the actual dev workbook for
' real auto-load as a side effect of running the self-test would be
' exactly the kind of surprising, hard-to-notice state mutation this
' project's own testing culture avoids (same reasoning as
' TestEmbeddedTextFallback just below choosing not to touch this
' workbook's real prelude.vla/english.vla). The synthetic path is
' harmless even if a failed run somehow left it behind: Excel would at
' worst report "file not found" for it once, not silently misbehave.
'
' Verifies against a direct, independent registry read (not just the
' functions' own True/False reports) - WScript.Shell's RegRead/
' RegWrite/RegDelete with the "HKCU\..." prefix format was confirmed
' live before this test was written, not assumed from memory.
Private Sub TestAutoLoadRegistration()
    Dim testPath As String
    testPath = "C:\VLA_Test_NoSuchFile\FrazaroSelfTestOnly.xlam"
    ' SEC.33: three more paths of no file, for the entries after one that
    ' is taken out.
    Dim pathA As String, pathB As String, pathC As String
    pathA = "C:\VLA_Test_NoSuchFile\FrazaroSelfTestOnlyA.xlam"
    pathB = "C:\VLA_Test_NoSuchFile\FrazaroSelfTestOnlyB.xlam"
    pathC = "C:\VLA_Test_NoSuchFile\FrazaroSelfTestOnlyC.xlam"
    Dim sh As Object
    Set sh = CreateObject("WScript.Shell")

    ' Clean slate, in case a prior failed run left any of these behind.
    AutoLoadUnregister sh, testPath
    AutoLoadUnregister sh, pathA
    AutoLoadUnregister sh, pathB
    AutoLoadUnregister sh, pathC

    ' SEC.33: only a plain list is tried, texts from OPEN with no name
    ' missing among them. Into any other, registering fills the missing
    ' name, and taking the entry out again moves this PC's own later
    ' entries down: right for an uninstall, and not a test's to do. The
    ' list is read here directly, a place a line, and must be the same
    ' text when the test is done.
    Dim listBefore As String
    listBefore = AutoLoadListText(sh)
    Dim held As Long
    held = AutoLoadListHeld(sh)
    Dim plain As Boolean
    plain = (held >= 0)
    If held > 40 Then plain = False
    If Not plain Then
        Dim k As Long
        For k = 1 To 12
            Report "autoload: not tried (" & k & " of 12): this PC's list of add-ins has a name missing or a value that is not text", _
                   True, ""
        Next k
        Exit Sub
    End If

    ' SEC.35: no path is no entry. The entry the ribbon calls used to take
    ' the empty text for the add-in's own file; the procedure it calls
    ' writes nothing for it.
    Dim wroteNone As Boolean
    wroteNone = AutoLoadRegister(sh, "")
    If AutoLoadListText(sh) <> listBefore Then wroteNone = True
    Report "autoload: no path writes no entry", Not wroteNone, _
           "the list reads: " & Replace(AutoLoadListText(sh), vbLf, " ; ")

    Dim added As Boolean
    added = AutoLoadRegister(sh, testPath)
    Report "autoload: first registration reports True (added)", added, "got False"

    ' Independent check: read every slot directly and confirm testPath
    ' is genuinely sitting in the real registry, not just that the
    ' function claimed success.
    Dim found As Boolean
    Dim i As Long
    For i = 0 To 50
        If AutoLoadPlaceText(sh, i) = testPath Then found = True
    Next
    Report "autoload: independently readable in the real registry", found, "not found in OPEN..OPEN50"

    Dim addedAgain As Boolean
    addedAgain = AutoLoadRegister(sh, testPath)
    Report "autoload: registering the same path twice reports False (already present)", _
           Not addedAgain, "got True"

    Dim removed As Boolean
    removed = AutoLoadUnregister(sh, testPath)
    Report "autoload: unregistering removes it, reports True", removed, "got False"

    Dim removedAgain As Boolean
    removedAgain = AutoLoadUnregister(sh, testPath)
    Report "autoload: unregistering an absent path reports False", Not removedAgain, "got True"

    ' SEC.33: the entry as Excel might write it again - behind a switch,
    ' in quotes, in capitals (written out: UCase$ follows the PC's
    ' language) - put straight into the first free place. Registering
    ' must find it there and write no second entry, and unregistering
    ' must take it out.
    sh.RegWrite AutoLoadPlaceName(held), "/R ""C:\VLA_TEST_NOSUCHFILE\FRAZAROSELFTESTONLY.XLAM""", "REG_SZ"
    Dim wroteSecond As Boolean
    wroteSecond = AutoLoadRegister(sh, testPath)
    Report "autoload: an entry as Excel writes it again is found, and no second one written", _
           Not wroteSecond, "a second entry was written"
    Dim tookOut As Boolean
    tookOut = AutoLoadUnregister(sh, testPath)
    Report "autoload: and it is taken out", tookOut, "got False"
    Report "autoload: the list is then as it was found", (AutoLoadListText(sh) = listBefore), _
           "the list reads: " & Replace(AutoLoadListText(sh), vbLf, " ; ")

    ' SEC.33: three entries, and the first taken out: the two after it
    ' stand one place lower, and the place the last one left has no value.
    AutoLoadRegister sh, pathA
    AutoLoadRegister sh, pathB
    AutoLoadRegister sh, pathC
    AutoLoadUnregister sh, pathA
    Dim movedDown As Boolean
    movedDown = (AutoLoadPlaceText(sh, held) = pathB)
    If AutoLoadPlaceText(sh, held + 1) <> pathC Then movedDown = False
    Report "autoload: the entries after one taken out move down", movedDown, _
           "the list reads: " & Replace(AutoLoadListText(sh), vbLf, " ; ")
    Report "autoload: and no name is left missing among them", (AutoLoadPlaceText(sh, held + 2) = "-"), _
           "the place the last entry left still holds a value"
    AutoLoadUnregister sh, pathB
    AutoLoadUnregister sh, pathC
    Report "autoload: the list is left as it was found", (AutoLoadListText(sh) = listBefore), _
           "the list reads: " & Replace(AutoLoadListText(sh), vbLf, " ; ")
End Sub

' SEC.35: the two procedures of VLA_IDE that are handed the registry and
' a path, each answering as the entry it serves answers. The answer is
' set True before the call, so that what is read after it is the
' procedure's own word and never what the variable held.
Private Function AutoLoadRegister(ByVal sh As Object, ByVal path As String) As Boolean
    Dim changed As Boolean
    changed = True
    VLA_IDE.VlaIdeAutoLoadRegisterIn sh, path, changed
    AutoLoadRegister = changed
End Function

Private Function AutoLoadUnregister(ByVal sh As Object, ByVal path As String) As Boolean
    Dim changed As Boolean
    changed = True
    VLA_IDE.VlaIdeAutoLoadUnregisterIn sh, path, changed
    AutoLoadUnregister = changed
End Function

' SEC.33: the name of a place of Excel's list, written out here and not
' asked of VLA_IDE, so that the two are held to each other.
Private Function AutoLoadPlaceName(ByVal idx As Long) As String
    AutoLoadPlaceName = "HKCU\Software\Microsoft\Office\" & Application.Version & "\Excel\Options\OPEN"
    If idx > 0 Then AutoLoadPlaceName = AutoLoadPlaceName & idx
End Function

' One place read directly: its text, "-" where there is no value, "#"
' where the value is not text.
Private Function AutoLoadPlaceText(ByVal sh As Object, ByVal idx As Long) As String
    Dim v As Variant
    Dim gotErr As Boolean
    On Error Resume Next
    v = sh.RegRead(AutoLoadPlaceName(idx))
    gotErr = (Err.Number <> 0)
    On Error GoTo 0
    If gotErr Then
        AutoLoadPlaceText = "-"
    ElseIf VarType(v) = vbString Then
        AutoLoadPlaceText = v
    Else
        AutoLoadPlaceText = "#"
    End If
End Function

' The whole list, OPEN to OPEN50, a place a line.
Private Function AutoLoadListText(ByVal sh As Object) As String
    Dim i As Long
    Dim listed As String
    For i = 0 To 50
        listed = listed & AutoLoadPlaceText(sh, i) & vbLf
    Next i
    AutoLoadListText = listed
End Function

' How many entries a plain list holds - texts from OPEN, no name missing
' among them and nothing after them - or -1 when the list is not plain.
Private Function AutoLoadListHeld(ByVal sh As Object) As Long
    Dim i As Long, held As Long
    Dim ended As Boolean
    Dim t As String
    For i = 0 To 50
        t = AutoLoadPlaceText(sh, i)
        If t = "#" Then
            AutoLoadListHeld = -1
            Exit Function
        ElseIf t = "-" Then
            ended = True
        ElseIf ended Then
            AutoLoadListHeld = -1
            Exit Function
        Else
            held = held + 1
        End If
    Next i
    AutoLoadListHeld = held
End Function

' DI2.1: VLA.VlaEmbeddedText - the reader half of VLA_Build's new
' EmbedTextAsSheet ("bundle prelude.vla/english.vla into the built
' add-in"). Host-required because it reads ThisWorkbook.Worksheets, the
' same reason TestHelpersHost sits here rather than in VLA_Tests.bas.
' Scoped to the reader alone, deliberately not the full
' PreludeMacros/IdeLoadVocab fallback path: exercising THAT would mean
' making this dev workbook's own real prelude.vla/english.vla
' temporarily invisible mid-test, a state hazard for no real gain once
' the reader itself is proven - the branching around it is a two-line
' If/Else, not new risk.
' PF.7: three more states added alongside the bulk-read/Join rewrite,
' none covered before this pass despite each being a real state the
' old cell-by-cell loop could hit too - the rewrite just makes them
' load-bearing instead of incidental. n=1 (`Range.Value` collapses to a
' bare scalar on a single-cell range - not hypothetical, it's
' IdeVocabFileName's own VLAe_Name shape on every Check in a built
' edition). n=1-but-blank (a sheet that exists with column A never
' written - End(xlUp) still returns row 1, not 0, so this is the real
' shape of "no content", never n=0). And an mRunScaleTests-gated
' round-trip at english.vla's own real order of magnitude (2,849 rows,
' scripts/polyglotta/english.vla's own line count) - PF.7's own scoping
' pass found this loop body unreachable from the dev workbook/self-test
' suite as it stood (both PreludeMacros and IdeVocabPath always find an
' external file first here), so this is the only repeatable, dev-side
' way to see a real-scale number without a full build+install cycle;
' the printed elapsed time is informational only, same discipline as
' TestVocabMacroProbe's own scale case (VLA_Tests_Grammar.bas).
Private Sub TestEmbeddedTextFallback()
    Dim sheetName As String
    sheetName = "VLAtest_Embed"
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets(sheetName).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Dim sh As Worksheet
    Set sh = ThisWorkbook.Worksheets.Add
    sh.Name = sheetName
    sh.Cells(1, 1).Value = "line one"
    sh.Cells(2, 1).Value = "line two"

    Dim got As String
    got = VLA.VlaEmbeddedText(sheetName)
    Report "embedtext: round-trips written lines", _
           got = "line one" & vbCrLf & "line two" & vbCrLf, got

    Report "embedtext: missing sheet returns empty string", _
           Len(VLA.VlaEmbeddedText("VLAtest_DoesNotExist")) = 0, "(n/a)"

    Application.DisplayAlerts = False
    sh.Delete
    Application.DisplayAlerts = True

    ' n=1: Range.Value on a single-cell range is a scalar, not a 2-D
    ' array - IdeVocabFileName's own VLAe_Name shape.
    Dim sheetOne As String
    sheetOne = "VLAtest_EmbedOne"
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets(sheetOne).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Dim shOne As Worksheet
    Set shOne = ThisWorkbook.Worksheets.Add
    shOne.Name = sheetOne
    shOne.Cells(1, 1).Value = "solo line"

    Dim gotOne As String
    gotOne = VLA.VlaEmbeddedText(sheetOne)
    Report "embedtext: single-row sheet round-trips (n=1 scalar case)", _
           gotOne = "solo line" & vbCrLf, gotOne

    Application.DisplayAlerts = False
    shOne.Delete
    Application.DisplayAlerts = True

    ' n=1-but-blank: sheet exists, column A never written. End(xlUp)
    ' still returns row 1 (not 0) on a wholly blank column - this is
    ' the real shape "no content" takes, not a zero-row read.
    Dim sheetBlank As String
    sheetBlank = "VLAtest_EmbedBlank"
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets(sheetBlank).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Dim shBlank As Worksheet
    Set shBlank = ThisWorkbook.Worksheets.Add
    shBlank.Name = sheetBlank

    Dim gotBlank As String
    gotBlank = VLA.VlaEmbeddedText(sheetBlank)
    Report "embedtext: sheet with no content returns a bare line break (n=1 blank cell)", _
           gotBlank = vbCrLf, "len=" & Len(gotBlank)

    Application.DisplayAlerts = False
    shBlank.Delete
    Application.DisplayAlerts = True

    ' Scale: english.vla's own real order of magnitude (2,849 rows),
    ' gated the same way TestVocabMacroProbe gates its own 150-macro
    ' case - the point is a repeatable, dev-side number for the loop
    ' body PF.7's scoping pass found otherwise unreachable from here.
    If VLA_Tests.mRunScaleTests Then
        VLA_DevRig.VlaProfileScale True   ' P-PRELUDE: the scale leg
        Const scaleN As Long = 2849
        Dim sheetScale As String
        sheetScale = "VLAtest_EmbedScale"
        On Error Resume Next
        Application.DisplayAlerts = False
        ThisWorkbook.Worksheets(sheetScale).Delete
        Application.DisplayAlerts = True
        On Error GoTo 0

        Dim shScale As Worksheet
        Set shScale = ThisWorkbook.Worksheets.Add
        shScale.Name = sheetScale

        Dim writeArr() As Variant
        ReDim writeArr(1 To scaleN, 1 To 1)
        Dim k As Long
        For k = 1 To scaleN
            writeArr(k, 1) = "embedded scale line " & k
        Next k
        shScale.Range(shScale.Cells(1, 1), shScale.Cells(scaleN, 1)).Value = writeArr

        Dim t0 As Double, msElapsed As Double
        t0 = Timer
        Dim gotScale As String
        gotScale = VLA.VlaEmbeddedText(sheetScale)
        msElapsed = (Timer - t0) * 1000#
        Debug.Print "  pf7 scale: " & scaleN & "-row embedded sheet read in " & _
                    Format$(msElapsed, "0") & " ms"

        ' PROLOG.20: declared As Variant rather than As String() so it can
        ' reach Arr1DItemIs, whose parameter is ByVal Variant. Split
        ' returns a Variant array either way, and this local is used
        ' nowhere else in the procedure.
        Dim gotLines As Variant
        gotLines = Split(gotScale, vbCrLf)
        Report "embedtext scale: round-trips " & scaleN & " rows correctly", _
               (UBound(gotLines) - LBound(gotLines) = scaleN) And _
               Arr1DItemIs(gotLines, LBound(gotLines), "embedded scale line 1") And _
               Arr1DItemIs(gotLines, LBound(gotLines) + scaleN - 1, "embedded scale line " & scaleN), _
               "row count " & (UBound(gotLines) - LBound(gotLines) + 1) & _
               ", first=" & Arr1DText(gotLines, LBound(gotLines))

        Application.DisplayAlerts = False
        shScale.Delete
        Application.DisplayAlerts = True
        VLA_DevRig.VlaProfileScale False
    End If
End Sub

' PF.4b: VLA_Runtime.VlaSlabRead/VlaSlabWrite - PF.4's array-slab bulk
' read/write-back helpers. Host-required (real Worksheet ranges).
' Covers every shape PF.7's own VlaEmbeddedText fix already found
' load-bearing for the identical 1-cell-collapses-to-scalar quirk, plus
' the write-back side that fix never needed: multi-row/multi-col round-
' trip with a genuine mutate-then-verify (not just an unchanged echo,
' which could pass even if write-back silently did nothing), 1x1,
' 1-row/N-col, and N-row/1-col.
Private Sub TestArraySlabHelpers()
    Dim sheetName As String
    sheetName = "VLAtest_Slab"
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets(sheetName).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Dim sh As Worksheet
    Set sh = ThisWorkbook.Worksheets.Add
    sh.Name = sheetName

    ' Multi-row x multi-col (3 rows, 2 columns).
    sh.Cells(1, 1).Value = 1: sh.Cells(1, 2).Value = "a"
    sh.Cells(2, 1).Value = 2: sh.Cells(2, 2).Value = "b"
    sh.Cells(3, 1).Value = 3: sh.Cells(3, 2).Value = "c"
    Dim rng As Range
    Set rng = sh.Range("A1:B3")

    Dim arr As Variant
    arr = VLA_Runtime.VlaSlabRead(rng)
    Report "slab: multi-row/col read has the right shape", _
           UBound(arr, 1) = 3 And UBound(arr, 2) = 2, _
           "UBound1=" & UBound(arr, 1) & " UBound2=" & UBound(arr, 2)
    Report "slab: multi-row/col read round-trips content", _
           Arr2DItemIs(arr, 1, 1, "1") And Arr2DItemIs(arr, 2, 2, "b") And Arr2DItemIs(arr, 3, 1, "3"), _
           "arr(1,1)=" & Arr2DText(arr, 1, 1) & " arr(2,2)=" & Arr2DText(arr, 2, 2) & " arr(3,1)=" & Arr2DText(arr, 3, 1)

    arr(2, 2) = "CHANGED"
    VLA_Runtime.VlaSlabWrite arr, rng
    Report "slab: write-back changes only the mutated cell", _
           sh.Cells(2, 2).Value = "CHANGED" And sh.Cells(1, 2).Value = "a" And sh.Cells(3, 2).Value = "c", _
           "B2=" & sh.Cells(2, 2).Value & " B1=" & sh.Cells(1, 2).Value & " B3=" & sh.Cells(3, 2).Value

    ' 1x1: the scalar-collapse quirk, both directions.
    sh.Cells(5, 1).Value = 42
    Dim one As Variant
    one = VLA_Runtime.VlaSlabRead(sh.Cells(5, 1))
    Report "slab: 1x1 read wraps the scalar quirk into a real array", _
           Arr2DItemIs(one, 1, 1, "42"), "IsArray=" & IsArray(one)
    one(1, 1) = 99
    VLA_Runtime.VlaSlabWrite one, sh.Cells(5, 1)
    Report "slab: 1x1 write-back lands correctly", sh.Cells(5, 1).Value = 99, sh.Cells(5, 1).Value

    ' 1 row, N columns.
    sh.Cells(7, 1).Value = 10: sh.Cells(7, 2).Value = 20: sh.Cells(7, 3).Value = 30
    Dim rowArr As Variant
    rowArr = VLA_Runtime.VlaSlabRead(sh.Range("A7:C7"))
    rowArr(1, 2) = 999
    VLA_Runtime.VlaSlabWrite rowArr, sh.Range("A7:C7")
    Report "slab: 1-row/N-col round-trips and writes back correctly", _
           sh.Cells(7, 1).Value = 10 And sh.Cells(7, 2).Value = 999 And sh.Cells(7, 3).Value = 30, _
           "A7=" & sh.Cells(7, 1).Value & " B7=" & sh.Cells(7, 2).Value & " C7=" & sh.Cells(7, 3).Value

    ' N rows, 1 column.
    sh.Cells(9, 1).Value = 100: sh.Cells(10, 1).Value = 200: sh.Cells(11, 1).Value = 300
    Dim colArr As Variant
    colArr = VLA_Runtime.VlaSlabRead(sh.Range("A9:A11"))
    colArr(2, 1) = 888
    VLA_Runtime.VlaSlabWrite colArr, sh.Range("A9:A11")
    Report "slab: N-row/1-col round-trips and writes back correctly", _
           sh.Cells(9, 1).Value = 100 And sh.Cells(10, 1).Value = 888 And sh.Cells(11, 1).Value = 300, _
           "A9=" & sh.Cells(9, 1).Value & " A10=" & sh.Cells(10, 1).Value & " A11=" & sh.Cells(11, 1).Value

    Application.DisplayAlerts = False
    sh.Delete
    Application.DisplayAlerts = True
End Sub

' F11.0: the host-dependent tail of VLA_Tests.bas's TestRuntimeTrace -
' the flag's durable half persists as a hidden workbook Name (S5.1: a
' program's own EN_<program> module wipes module-level state before
' its first step runs, so the in-memory flag alone cannot survive a
' Run). The pure in-memory tracing half (VlaTrace/VlaTraceStep/
' VlaTraceReport/VlaTraceOn) stayed in TestRuntimeTrace.
Private Sub TestRuntimeTraceHost()
    ' S5.1 (owner smoke-test catch): the flag's durable half is a
    ' hidden workbook Name, because injecting EN_<program> into the
    ' project hosting its own run WIPES module state before main's
    ' first step - the in-memory flag died between the Immediate
    ' flip and the first guard. The Name survives recompiles; the
    ' cache-reload path is exercised for real only by an actual Run
    ' (the verification loop's smoke is the true verdict), but the
    ' durable half is pinnable here.
    Dim nv As String
    VlaTrace True
    On Error Resume Next
    nv = CStr(ThisWorkbook.Names("VLAt_TraceOn").RefersTo)
    On Error GoTo 0
    Report "trace: the flag persists as a workbook Name (on)", _
           InStr(nv, "1") > 0, "RefersTo was '" & nv & "'"
    VlaTrace False
    On Error Resume Next
    nv = CStr(ThisWorkbook.Names("VLAt_TraceOn").RefersTo)
    On Error GoTo 0
    Report "trace: the flag persists as a workbook Name (off)", _
           InStr(nv, "0") > 0, "RefersTo was '" & nv & "'"
End Sub

' ---------------------------------------------------------------------
'  V5.3: the runtime topology - pinned against the third field
'  report, the first STANDALONE run: with the dev workbook closed,
'  generated code's vlacolor call failed to compile, because the
'  helpers lived only inside the (locked) add-in and VBA has no
'  cross-project call. The dev machine masked this for the entire
'  project history - same project, everything resolved. These pins
'  hold the fix's invariants as far as a same-project test can:
'  every helper the vocabulary and engine emit is DEFINED in
'  VLA_Runtime (the injectable module), none remains defined in
'  VLA_English (a helper re-added there would work on dev and
'  break standalone again - the exact regression), and the inject
'  text stops at the boundary so add-in machinery never enters a
'  user's workbook. The FULL proof needs the standalone topology
'  itself - now the headline scenario of the D3 fresh-machine
'  script. Uses VBProject reads (dev trust setting, present).
' ---------------------------------------------------------------------
Private Sub TestRuntimeModule()
    Dim names As Variant
    names = Array("VlaColor", "VlaCount", "VlaItem", "VlaFirst", "VlaLast", _
                  "VlaFindRow", "VlaSendMail", "VlaEnsureSheet", "VlaDictNew", _
                  "VlaDictSet", "VlaDictGet", "VlaDictKeys", "VlaDictPairs", _
                  "VlaPairKey", "VlaPairValue")
    Dim rt As String, en As String, se As String
    rt = DevModuleText("VLA_Runtime")
    en = DevModuleText("VLA_English")
    se = DevModuleText("VLA_SentenceEngine")   ' LX5.2: split out of VLA_English
    Dim i As Long
    Dim missing As String, strays As String
    For i = LBound(names) To UBound(names)
        If InStr(1, rt, "Function " & names(i) & "(", vbTextCompare) = 0 _
           And InStr(1, rt, "Sub " & names(i) & "(", vbTextCompare) = 0 Then
            missing = missing & " " & names(i)
        End If
        If InStr(1, en, "Function " & names(i) & "(", vbTextCompare) > 0 _
           Or InStr(1, en, "Sub " & names(i) & "(", vbTextCompare) > 0 _
           Or InStr(1, se, "Function " & names(i) & "(", vbTextCompare) > 0 _
           Or InStr(1, se, "Sub " & names(i) & "(", vbTextCompare) > 0 Then
            strays = strays & " " & names(i)
        End If
    Next
    Report "runtime: every emitted helper is defined in VLA_Runtime", Len(missing) = 0, "missing:" & missing
    Report "runtime: no helper definition remains in VLA_English/VLA_SentenceEngine", Len(strays) = 0, "strayed:" & strays
    Dim itx As String
    itx = VlaRuntimeInjectText()
    Report "runtime: inject text is fenced (no machinery, not empty)", _
           InStr(1, itx, "VlaInjectRuntime") = 0 And Len(itx) > 1000, _
           "boundary leak or empty text (" & Len(itx) & " chars)"
End Sub

Private Function DevModuleText(ByVal moduleName As String) As String
    On Error Resume Next
    Dim cm As Object
    Set cm = ThisWorkbook.VBProject.VBComponents(moduleName).CodeModule
    If Not cm Is Nothing Then
        If cm.CountOfLines > 0 Then DevModuleText = cm.Lines(1, cm.CountOfLines)
    End If
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------
'  IN.3: the dual-mode expression-parity harness. See this module's
'  IN3.0 history note (top of file) and VLA_Interpreter.bas's IN3_5.0
'  note for the scoping reasoning - a bare expression is what both
'  backends can produce a live, comparable answer for today.
' ---------------------------------------------------------------------
Private Sub TestExprParity()
    CheckExprParity "(+ 2 3)"
    CheckExprParity "(- 10 4)"
    CheckExprParity "(- 7)"
    CheckExprParity "(> 5 3)"
    CheckExprParity "(> 2 9)"
    CheckExprParity "(+ 1 2 3 4)"
    CheckExprParity "(- 5 2 1)"
    ' L-INTERPOLATE: named-hole substitution, including a hole reused
    ' twice (the shape datalog-filter-place/datalog-chain-place,
    ' english.vla, both need) and the "&"-matching numeric coercion.
    CheckExprParity "(interpolate ""Hello {name}!"" :name ""World"")"
    CheckExprParity "(interpolate ""{a}-{a}"" :a ""x"")"
    CheckExprParity "(interpolate ""n={n}"" :n 42)"
End Sub

' Runs exprVla through BOTH backends - the interpreter in-memory
' (VLA_Interpreter.VlaEvalExpression), the emitter live (VLA_DevRig's
' L6 scratch: VlaTryValueBuild wraps the expression as a real VBA
' Function's (return ...), VlaCompileToModule injects it, Application.Run
' executes it) - and reports whether they agree. CStr comparison
' throughout, matching this module's own CheckV convention: both sides
' return Variant (Double or Boolean here), and CStr is what a diff
' report can print. AS.6-guarded: a live compile/inject/run crossing
' Application.Run is exactly the class of call that raises untrappably
' if left bare (S4's verdict, cited throughout this codebase) - one bad
' expression reports FAIL under its own name instead of killing the
' rest of the host suite.
Private Sub CheckExprParity(ByVal exprVla As String)
    Dim d As String
    Dim interpResult As Variant
    Dim emitterResult As Variant

    On Error Resume Next
    interpResult = VLA_Interpreter.VlaEvalExpression(exprVla)
    If Err.Number <> 0 Then d = "interpreter: " & Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "expr parity: " & exprVla, False, d
        Exit Sub
    End If

    DropParityScratch "VLA_Scratch_Parity"
    On Error Resume Next
    Dim scratch As String
    scratch = VLA_DevRig.VlaTryValueBuild(exprVla)
    VLA.VlaCompileToModule scratch, "VLA_Scratch_Parity", ThisWorkbook
    emitterResult = Application.Run("'" & ThisWorkbook.Name & "'!VLA_Scratch_Parity.vla_scratch_value")
    If Err.Number <> 0 Then d = "emitter: " & Err.Description
    On Error GoTo 0
    DropParityScratch "VLA_Scratch_Parity"
    If Len(d) > 0 Then
        Report "expr parity: " & exprVla, False, d
        Exit Sub
    End If

    Report "expr parity: " & exprVla & " (interpreter agrees with live-executed VBA)", _
           CStr(interpResult) = CStr(emitterResult), _
           "interpreter=" & CStr(interpResult) & " emitter=" & CStr(emitterResult)
End Sub

' R7 duplicate of VLA_DevRig's Private TryDropScratch (cross-module
' Private calls do not exist in VBA), scoped to this test's own
' module names so it can never collide with a developer's live
' VlaTryValue session. Same rename-then-remove shape: module removal
' is deferred (hazard 11), so a plain Remove could collide with the
' very next injection in this same call. IN3.2: parameterized on the
' module name (was hardcoded to "VLA_Scratch_Parity") so TestStmtParity
' can reuse it under its own module name, "VLA_Scratch_StmtParity",
' rather than a second near-identical copy - both callers still get
' their own scratch module, never each other's.
Private Sub DropParityScratch(ByVal modName As String)
    Dim comp As Object
    On Error Resume Next
    Set comp = Nothing
    Set comp = ThisWorkbook.VBProject.VBComponents(modName & "_old")
    If Not comp Is Nothing Then ThisWorkbook.VBProject.VBComponents.Remove comp
    Set comp = Nothing
    Set comp = ThisWorkbook.VBProject.VBComponents(modName)
    If Not comp Is Nothing Then
        comp.Name = modName & "_old"
        ThisWorkbook.VBProject.VBComponents.Remove comp
    End If
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
'  IN.3: statement-level parity, widening past bare expressions now
'  that IN.2 gives the interpreter a real place to write (set! to a
'  computed range). Each program writes its own answer into a fixed
'  probe cell - the interpreter runs it live (VLA_Interpreter.
'  VlaInterpret), the emitter runs it live too (VLA_DevRig's statement
'  scratch: VlaTryBuild wraps the program as a real VBA Sub - the
'  statement sibling of the expression harness's VlaTryValueBuild -
'  VLA.VlaCompileToModule injects it, Application.Run executes it) -
'  and the probe cell is read back with a PLAIN native Range read
'  between the two runs, never through either backend's own read path,
'  so a bug shared by both backends' reads could never manufacture a
'  false agreement (the same "consistency, not truth" caveat IN.3's own
'  roadmap text names). The probe is cleared before each run, so a
'  backend that raises before writing can never coast on the other
'  backend's leftover value. if/for/while/set! - the four forms IN.3's
'  own text names - each get one program; each check is two-sided
'  (both backends against a hand-computed expected value, not just
'  against each other), for the same "consistency, not truth" reason.
'  IN2.4: widened to for-each/do-until/select once IN2.3 gave the
'  interpreter its own implementation of each - the natural next check,
'  since those three are independently implemented on both sides
'  (native VBA control flow here, hand-rolled dispatch and the
'  mLoopBreak flag there) rather than sharing any code, which is
'  exactly the class of divergence parity testing exists to catch.
'  PF.4a: (set! (arr i) v) - array-element assignment, added once the
'  interpreter gained its own ExecSet case for it (VLA_Interpreter.bas)
'  to check against the emitter, which needed no change at all - its
'  own generic "set!" text substitution already emits real VBA array-
'  index-assignment syntax for free. Exactly the class of asymmetry
'  parity testing exists to catch: one backend got new code, the other
'  didn't, and only a live run proves they still agree.
' ---------------------------------------------------------------------
Private Sub TestStmtParity()
    CheckStmtParity "set! to a real place", _
        "(begin (set! (range ""A1"") 42))", 42
    CheckStmtParity "if, true branch", _
        "(begin (if (> 5 3) (then (set! (range ""A1"") 1)) (else (set! (range ""A1"") 0))))", 1
    CheckStmtParity "if, false branch", _
        "(begin (if (> 2 9) (then (set! (range ""A1"") 1)) (else (set! (range ""A1"") 0))))", 0
    CheckStmtParity "for, accumulating a sum", _
        "(begin (dim total Double) (dim i Double) (set! total 0) (for (i 1 5) (set! total (+ total i))) (set! (range ""A1"") total))", 15
    CheckStmtParity "while, counting down", _
        "(begin (dim n Double) (set! n 5) (while (> n 0) (set! n (- n 1))) (set! (range ""A1"") n))", 0

    ' IN2.4: for-each/do-until/select, added once IN2.3 gave the
    ' interpreter its own implementation of each to check against the
    ' emitter's - built independently (native VBA "For Each"/"Do
    ' Until"/"Select Case" on this side, hand-rolled dispatch and the
    ' mLoopBreak flag on the interpreter's), which is exactly the case
    ' parity testing earns its keep on. Each program also exercises
    ' exit-for/exit-do - IN2.3's own required companion, not named in
    ' IN.2's original text - since a loop that cannot be broken early
    ' is only half proven.
    CheckStmtParity "for-each over a real range, broken early with exit-for", _
        "(begin (set! (range ""B1"") 10) (set! (range ""B2"") 20) (set! (range ""B3"") 30)" & _
        " (dim total Double) (dim cnt Double) (dim c) (set! total 0) (set! cnt 0)" & _
        " (for-each (c (range ""B1:B3""))" & _
        "   (set! total (+ total (. c value)))" & _
        "   (set! cnt (+ cnt 1))" & _
        "   (if (> cnt 1) (then (exit-for))))" & _
        " (set! (range ""A1"") total))", 30
    CheckStmtParity "do-until, broken early with exit-do from a nested if", _
        "(begin (dim n Double) (set! n 1)" & _
        " (do-until (> n 100)" & _
        "   (set! n (+ n 1))" & _
        "   (if (> n 3) (then (exit-do))))" & _
        " (set! (range ""A1"") n))", 4
    CheckStmtParity "select, matching a multi-value case", _
        "(begin (dim lbl)" & _
        " (select 2" & _
        "   (case (1) (set! lbl ""one""))" & _
        "   (case (2 3) (set! lbl ""two-or-three""))" & _
        "   (case-else (set! lbl ""other"")))" & _
        " (set! (range ""A1"") lbl))", "two-or-three"

    ' PF.4a: set! into an array element - (arr 0) untouched (10) plus
    ' (arr 1) after being overwritten (99) sums to 109 regardless of
    ' Array()'s own base (this codebase declares no Option Base
    ' anywhere, so it stays native VBA 0-based) - one assertion proving
    ' both the write landed at the right index AND nothing else in the
    ' array was disturbed by it.
    CheckStmtParity "set! into an array element (PF.4a)", _
        "(begin (dim arr) (set! arr (array 10 20 30)) (set! (arr 1) 99)" & _
        " (set! (range ""A1"") (+ (arr 0) (arr 1))))", 109

    ' PF.4c: for-each-row's own full round trip, not just the in-memory
    ' array element access PF.4a already proved. Doubles every value in
    ' a single-column range in place, then reads the range back via a
    ' plain '.'-dot Value access - NOT through for-each-row again - so
    ' this proves the bulk write-back actually reached the live sheet,
    ' not just that the in-memory array looked right.
    CheckStmtParity "for-each-row: doubles a column in place, write-back lands on the sheet (PF.4c)", _
        "(begin (set! (range ""B1"") 10) (set! (range ""B2"") 20) (set! (range ""B3"") 30)" & _
        " (dim row)" & _
        " (for-each-row (row (range ""B1:B3""))" & _
        "   (set! (row 1) (* (row 1) 2)))" & _
        " (set! (range ""A1"") (+ (. (range ""B1"") value) (. (range ""B2"") value) (. (range ""B3"") value))))", _
        120

    ' PF.4c: break commits everything computed UP TO AND INCLUDING the
    ' break, never beyond - the settled design decision (3), proven
    ' live rather than assumed from the shape alone. Breaks after row 2
    ' is mutated; row 3 is never reached, so it must survive UNCHANGED
    ' in the write-back (20 + 40 + 30 = 90, not 20 + 40 + 60 = 120).
    CheckStmtParity "for-each-row: exit-for commits rows up to the break, not the untouched one after it (PF.4c)", _
        "(begin (set! (range ""B1"") 10) (set! (range ""B2"") 20) (set! (range ""B3"") 30)" & _
        " (dim row) (dim cnt Double) (set! cnt 0)" & _
        " (for-each-row (row (range ""B1:B3""))" & _
        "   (set! (row 1) (* (row 1) 2))" & _
        "   (set! cnt (+ cnt 1))" & _
        "   (if (> cnt 1) (then (exit-for))))" & _
        " (set! (range ""A1"") (+ (. (range ""B1"") value) (. (range ""B2"") value) (. (range ""B3"") value))))", _
        90

    ' SEC.26: a cell handed as the value, and a list. The compiled program
    ' always copied the one and wrote the other (range("a1") = range("b1"),
    ' VBA's own Let); the interpreter stopped at the first in VBA's words
    ' and raised Type mismatch after writing the second. Both backends
    ' give one answer now.
    CheckStmtParity "set! a cell from a cell: its value comes across (SEC.26)", _
        "(begin (set! (range ""B1"") 42) (set! (range ""A1"") (range ""B1"")))", 42
    CheckStmtParity "set! a row of cells from a list, with no error after the write (SEC.26)", _
        "(begin (set! (range ""B1:D1"") (array 1 2 3))" & _
        " (set! (range ""A1"") (+ (. (range ""B1"") value) (. (range ""C1"") value) (. (range ""D1"") value))))", _
        6
End Sub

' Runs stmtVla through BOTH backends against a shared probe cell (A1
' on its own scratch sheet, cleared before each run), reading each
' backend's result back natively (never through either backend's own
' read path - see the header note above). AS.6-guarded throughout, the
' same discipline as CheckExprParity: a raise anywhere reports FAIL
' under this program's own name instead of crossing Application.Run
' untrappably and killing the rest of the host suite. Its own scratch
' module, VLA_Scratch_StmtParity, can never collide with
' CheckExprParity's VLA_Scratch_Parity or a developer's live VlaTry
' session (DropParityScratch, IN3.2, takes the module name as a
' parameter for exactly this reuse).
Private Sub CheckStmtParity(ByVal name As String, ByVal stmtVla As String, ByVal wantVal As Variant)
    Dim prior As Worksheet
    Set prior = ActiveSheet
    VlaEnsureSheet "VlaStmtParitySheet"
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets("VlaStmtParitySheet")
    ws.Activate

    Dim d As String
    Dim gotInterp As Variant, gotEmitter As Variant

    ws.Range("A1").ClearContents
    On Error Resume Next
    VLA_Interpreter.VlaInterpret stmtVla
    If Err.Number <> 0 Then d = "interpreter: " & Err.Description
    On Error GoTo 0
    gotInterp = ws.Range("A1").Value

    If Len(d) = 0 Then
        ws.Range("A1").ClearContents
        DropParityScratch "VLA_Scratch_StmtParity"
        On Error Resume Next
        Dim scratch As String
        scratch = VLA_DevRig.VlaTryBuild(stmtVla)
        VLA.VlaCompileToModule scratch, "VLA_Scratch_StmtParity", ThisWorkbook
        Application.Run "'" & ThisWorkbook.Name & "'!VLA_Scratch_StmtParity.vla_scratch"
        If Err.Number <> 0 Then d = "emitter: " & Err.Description
        On Error GoTo 0
        DropParityScratch "VLA_Scratch_StmtParity"
        gotEmitter = ws.Range("A1").Value
    End If

    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    prior.Activate

    If Len(d) > 0 Then
        Report "stmt parity: " & name, False, d
        Exit Sub
    End If

    Report "stmt parity: " & name & " (interpreter matches the expected value)", _
           CStr(gotInterp) = CStr(wantVal), "got " & CStr(gotInterp) & ", wanted " & CStr(wantVal)
    Report "stmt parity: " & name & " (emitter matches the expected value)", _
           CStr(gotEmitter) = CStr(wantVal), "got " & CStr(gotEmitter) & ", wanted " & CStr(wantVal)
    Report "stmt parity: " & name & " (interpreter agrees with live-executed VBA)", _
           CStr(gotInterp) = CStr(gotEmitter), "interpreter=" & CStr(gotInterp) & " emitter=" & CStr(gotEmitter)
End Sub

' ---------------------------------------------------------------------
'  IN.2: object-place/dot-dispatch/computed-set!, proven against a
'  REAL worksheet - exactly what IN0.5's own "out of scope on purpose"
'  note reserved for a live Excel object model. AS.6-guarded the same
'  way TestExprParity is: a raise anywhere here reports FAIL under its
'  own name and still cleans up the scratch sheet, rather than killing
'  the rest of the host suite or leaving debris behind.
' ---------------------------------------------------------------------
Private Sub TestInterpreterObjectDispatch()
    Dim prior As Worksheet
    Set prior = ActiveSheet
    VlaEnsureSheet "VlaInterpDispatchSheet"
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets("VlaInterpDispatchSheet")
    ws.Activate

    Dim d As String

    ' (range "...") as a place helper, read through '.' + value - the
    ' tier-1 dispatch and a zero-hop '.' read in one check.
    ws.Range("B2").Value = 99
    On Error Resume Next
    Dim gotB2 As Variant
    gotB2 = VLA_Interpreter.VlaEvalExpression("(. (range ""B2"") value)")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in2: (range addr) + '.' value read", False, d
    Else
        CheckV "in2: (range addr) + '.' value read", gotB2, 99
    End If

    ' set! to a bare computed place - the "assign .Value" default-
    ' member simplification (ExecSet's own documented limit).
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! (range ""B3"") 123))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in2: set! to a bare (range addr) place", False, d
    Else
        CheckV "in2: set! to a bare (range addr) place writes .Value", ws.Range("B3").Value, 123
        Report "in2: effect log records a computed set! (bare place)", _
               InStr(1, VLA_Interpreter.VlaInterpreterEffectLog(), "set: Range.Value = 123", vbTextCompare) > 0, _
               VLA_Interpreter.VlaInterpreterEffectLog()
    End If

    ' set! to an explicit '.' place - the general WalkMemberSet path,
    ' a genuinely different code path from the bare-place branch above.
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! (. (range ""B4"") value) 456))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in2: set! to (. (range addr) value)", False, d
    Else
        CheckV "in2: set! to (. (range addr) value) writes the same cell", ws.Range("B4").Value, 456
        Report "in2: effect log records a computed set! ('.' place)", _
               InStr(1, VLA_Interpreter.VlaInterpreterEffectLog(), "set: .value on Range = 456", vbTextCompare) > 0, _
               VLA_Interpreter.VlaInterpreterEffectLog()
    End If

    ' '.' in statement position - a real ACTION (ClearContents), not a
    ' read; proves ExecDotCall and the Method-before-Get DynamicCall
    ' ordering, and that the effect log records it.
    ws.Range("B5").Value = "gone"
    ws.Range("B6").Value = "also gone"
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (. (range ""B5:B6"") clearcontents))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in2: '.' statement call (ClearContents)", False, d
    Else
        Report "in2: '.' statement call runs a real method (ClearContents)", _
               Len(Trim$(CStr(ws.Range("B5").Value))) + Len(Trim$(CStr(ws.Range("B6").Value))) = 0, _
               "B5='" & ws.Range("B5").Value & "' B6='" & ws.Range("B6").Value & "'"
        Report "in2: effect log records a '.' statement call", _
               InStr(1, VLA_Interpreter.VlaInterpreterEffectLog(), "call: .clearcontents on Range", vbTextCompare) > 0, _
               VLA_Interpreter.VlaInterpreterEffectLog()
    End If

    ' A dotted-global chain (activesheet.name) - settles IN.0.5's own
    ' "open question... this measurement raises but does not settle":
    ' the first segment resolves to a real global object and the rest
    ' walks like a '.' form, no per-name branch required.
    d = ""
    On Error Resume Next
    Dim gotName As Variant
    gotName = VLA_Interpreter.VlaEvalExpression("(activesheet.name)")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in2: dotted-global chain (activesheet.name)", False, d
    Else
        CheckV "in2: dotted-global chain (activesheet.name)", gotName, ws.Name
    End If

    ' A multi-hop '.' member chain (font.bold) - proves DescendToParent
    ' actually descends through an intermediate object rather than
    ' only ever handling one hop.
    ws.Range("B7").Font.Bold = True
    d = ""
    On Error Resume Next
    Dim gotBold As Variant
    gotBold = VLA_Interpreter.VlaEvalExpression("(. (range ""B7"") font.bold)")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in2: multi-hop '.' chain (font.bold)", False, d
    Else
        CheckV "in2: multi-hop '.' chain (font.bold)", gotBold, True
    End If

    ' IN.3: the SET-position sibling of the read above - a multi-hop
    ' computed place (font.size), against a real object, for the first
    ' time (font.bold above only ever proved the READ side; the one
    ' prior computed-set! pin used "value", which bypasses DynamicSet's
    ' CallByName heuristic entirely). Found broken by VerifyReportInterpreter's
    ' own live run against instructions.txt itself ("Set font size of cell A1
    ' to 14." raised "'size' could not be assigned"), not by this pin -
    ' this pin is the regression proof for that fix (DynamicSet's own
    ' IN.3 note has the full reasoning), not the discovery.
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! (. (range ""B8"") font.size) 18))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.3: set! to a multi-hop computed place (font.size)", False, d
    Else
        CheckV "in.3: set! to a multi-hop computed place (font.size) writes the real font", _
               ws.Range("B8").Font.Size, 18
    End If

    ' IN.3: the THIRD real member DynamicSet's CallByName heuristic broke
    ' on - "color" (Interior.Color/Font.Color/Tab.Color all land here,
    ' DynamicSet's own IN.3 note has the full reasoning). Found broken by
    ' VerifyReportInterpreter's own live run ("Make cell C4 yellow."
    ' raised "'color' could not be assigned"), not by this pin.
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! (. (range ""B9"") interior.color) 255))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.3: set! to a multi-hop computed place (interior.color)", False, d
    Else
        CheckV "in.3: set! to a multi-hop computed place (interior.color) writes the real fill", _
               ws.Range("B9").Interior.Color, 255
    End If

    ' IN.3: the owner's own challenge, answered by counting rather than
    ' arguing (DynamicSet's own header note has the full reasoning) - the
    ' full real census (15 members, not the 3 that happened to crash)
    ' switched to native dispatch in one pass. Two more pinned live here,
    ' deliberately against DIFFERENT parent object types than size/color
    ' already covered (Font, Interior/Font/Tab) - "bold" (Font again, but
    ' a Boolean rather than a Double) and "hidden" (Columns, a type
    ' neither prior pin touched) - not exhaustive of all 15, the same
    ' "a few checks" precedent already set for the eleven named-arg
    ' members.
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! (. (range ""B10"") font.bold) true))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.3: set! to a multi-hop computed place (font.bold)", False, d
    Else
        Report "in.3: set! to a multi-hop computed place (font.bold) writes the real font", _
               ws.Range("B10").Font.Bold = True, "not bold"
    End If

    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! (. (columns ""E"") hidden) true))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.3: set! to a computed place on a different parent type (columns.hidden)", False, d
    Else
        Report "in.3: set! to a computed place on a different parent type (columns.hidden) writes the real column", _
               ws.Columns("E").Hidden = True, "not hidden"
        ws.Columns("E").Hidden = False   ' undo - a hidden scratch column would outlive ws.Delete's own cleanup scope until then
    End If

    ' IN.3: the SEPARATE, silent bug the same challenge surfaced while
    ' investigating - not a CallByName failure at all. A bare place ATOM
    ' containing a "." (application.screenupdating, ...) is a dotted-
    ' global chain reference, the same as the zero-arg CALL form of the
    ' same text in expression position - ExecSet's own IN.3 note has the
    ' full reasoning. Before this fix, "Turn off screen updating."
    ' silently stored a fake frame variable literally named
    ' "application.screenupdating" and never touched the real Application
    ' object - no error, ever, at any point in this whole session's
    ' reloads, because a wrong dict entry doesn't raise.
    Dim priorScreenUpdating As Boolean
    priorScreenUpdating = Application.ScreenUpdating
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! application.screenupdating false))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.3: set! to a bare dotted-global place (application.screenupdating)", False, d
    Else
        Report "in.3: set! to a bare dotted-global place (application.screenupdating) touches the real Application object", _
               Application.ScreenUpdating = False, "still " & Application.ScreenUpdating
    End If
    Application.ScreenUpdating = priorScreenUpdating

    ' IN.3: the READ-position sibling of the fix above, found the same
    ' way VerifyReportInterpreter's own live run found everything else
    ' this session - "there is nothing stored at key 'rows.count'"
    ' (english.vla's last-filled-row macro, (cells rows.count c) -
    ' "rows.count" arrives as a bare EXPRESSION atom, not a variable
    ' reference). EvalExpr's own IN.3 note has the full reasoning -
    ' ResolveGlobalReceiver widened to cover the five place helpers'
    ' own zero-argument shape (rows/cells/columns/worksheets/workbooks),
    ' not just the five original Excel globals, so a bare dotted atom
    ' rooted at any of the ten now resolves the same way.
    d = ""
    On Error Resume Next
    Dim gotRowsCount As Variant
    gotRowsCount = VLA_Interpreter.VlaEvalExpression("rows.count")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.3: a bare dotted-global read rooted at a place helper (rows.count)", False, d
    Else
        CheckV "in.3: a bare dotted-global read rooted at a place helper (rows.count) matches the real Rows.Count", _
               gotRowsCount, Rows.Count
    End If

    ' IN.3: the GET-position sibling of DynamicSet's own native-dispatch
    ' story - "end" (Range.End(xlUp)), the first real GET-position member
    ' this corpus reaches that takes an argument. Found broken by
    ' VerifyReportInterpreter's own live run (english.vla's
    ' last-filled-row macro, "IN.2: 'end' is neither a readable property
    ' nor a callable method... (Get: Overflow; Method: Object doesn't
    ' support this property or method)"), not by this pin - mirrors the
    ' real macro's own shape, (. (. (cells rows.count c) end xlup) row),
    ' using a bare (range addr) instead of (cells rows.count c) only to
    ' keep this pin's own setup small.
    ws.Range("D1").Value = "x"
    ws.Range("D2").Value = "y"
    d = ""
    On Error Resume Next
    Dim gotLastRow As Variant
    gotLastRow = VLA_Interpreter.VlaEvalExpression("(. (. (range ""D1048576"") end xlup) row)")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.3: a GET-position member taking an argument (range.end xlup)", False, d
    Else
        CheckV "in.3: a GET-position member taking an argument (range.end xlup) finds the real last-filled row", _
               gotLastRow, 2
    End If

    ' IN.3: Application.WorksheetFunction's own members, native dispatch -
    ' EvalDynamicHead's own IN.3 note has the full reasoning. Found broken
    ' by VerifyReportInterpreter's own live run ("Set grand to sum of
    ' range B2:B3." silently returned a raw-pointer-shaped garbage number
    ' instead of 45, no error at all), not by this pin - this pin is the
    ' regression proof, covering both the 1-argument shape (sum, the one
    ' that actually broke) and the 2-argument shape (countif), not
    ' exhaustive of all seven real members.
    ws.Range("C1").Value = 10
    ws.Range("C2").Value = 20
    ws.Range("C3").Value = 30
    d = ""
    On Error Resume Next
    Dim gotSum As Variant
    gotSum = VLA_Interpreter.VlaEvalExpression("(application.worksheetfunction.sum (range ""C1:C3""))")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.3: application.worksheetfunction.sum over a real range", False, d
    Else
        CheckV "in.3: application.worksheetfunction.sum over a real range", gotSum, 60
    End If

    d = ""
    On Error Resume Next
    Dim gotCount As Variant
    gotCount = VLA_Interpreter.VlaEvalExpression( _
        "(application.worksheetfunction.countif (range ""C1:C3"") 20)")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.3: application.worksheetfunction.countif (2-argument shape)", False, d
    Else
        CheckV "in.3: application.worksheetfunction.countif (2-argument shape)", gotCount, 1
    End If

    ' G-FORMULA slice 2: the four new members, on the numbers their English
    ' sentences are run on in the corpus - 2, 4, 6, 6 and 7, whose median
    ' (6) is not their average (5), and whose standard deviation is 2 as a
    ' sample and the square root of 3.2 as the population; and West's rows
    ' holding 10, a blank and 30, which AverageIf averages to 20 where SUMIF
    ' over COUNTIF says 13.33. Then a median of three empty cells, which
    ' must stop rather than answer: IN.3's first bug was a member that
    ' answered a wrong number without a word.
    ws.Range("H1").Value = 2
    ws.Range("H2").Value = 4
    ws.Range("H3").Value = 6
    ws.Range("H4").Value = 6
    ws.Range("H5").Value = 7
    d = ""
    On Error Resume Next
    Dim gotMedian As Variant
    gotMedian = VLA_Interpreter.VlaEvalExpression("(application.worksheetfunction.median (range ""H1:H5""))")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "g-formula: application.worksheetfunction.median over a real range", False, d
    Else
        CheckV "g-formula: application.worksheetfunction.median gives the middle value, not the average", gotMedian, 6
    End If

    d = ""
    On Error Resume Next
    Dim gotStdevS As Variant
    gotStdevS = VLA_Interpreter.VlaEvalExpression("(application.worksheetfunction.stdev_s (range ""H1:H5""))")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "g-formula: application.worksheetfunction.stdev_s (as a sample)", False, d
    Else
        CheckV "g-formula: application.worksheetfunction.stdev_s (as a sample)", gotStdevS, 2
    End If

    d = ""
    On Error Resume Next
    Dim gotStdevP As Variant
    gotStdevP = VLA_Interpreter.VlaEvalExpression("(application.worksheetfunction.stdev_p (range ""H1:H5""))")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "g-formula: application.worksheetfunction.stdev_p (as the population)", False, d
    Else
        If IsNumeric(gotStdevP) Then gotStdevP = Round(gotStdevP, 6)
        CheckV "g-formula: application.worksheetfunction.stdev_p (as the population)", gotStdevP, 1.788854
    End If

    ws.Range("J1").Value = "West"
    ws.Range("J2").Value = "East"
    ws.Range("J3").Value = "West"
    ws.Range("J4").Value = "West"
    ws.Range("K1").Value = 10
    ws.Range("K2").Value = 20
    ws.Range("K3").ClearContents
    ws.Range("K4").Value = 30
    d = ""
    On Error Resume Next
    Dim gotAvgIf As Variant
    gotAvgIf = VLA_Interpreter.VlaEvalExpression( _
        "(application.worksheetfunction.averageif (range ""J1:J4"") ""West"" (range ""K1:K4""))")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "g-formula: application.worksheetfunction.averageif (3-argument shape)", False, d
    Else
        CheckV "g-formula: application.worksheetfunction.averageif skips a blank matching row", gotAvgIf, 20
    End If

    ws.Range("L1:L3").ClearContents
    d = ""
    On Error Resume Next
    Dim gotNoMedian As Variant
    gotNoMedian = VLA_Interpreter.VlaEvalExpression("(application.worksheetfunction.median (range ""L1:L3""))")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "g-formula: a median of no numbers stops, as Excel's MEDIAN has no answer", Len(d) > 0, _
           "answered [" & CStr(gotNoMedian) & "] without stopping"

    ' A wrong argument count is refused by name before Excel is asked,
    ' through IN.17's shared entry (the four arms share one line of it).
    d = ""
    On Error Resume Next
    Dim gotBadArity As Variant
    gotBadArity = VLA_Interpreter.VlaEvalExpression("(application.worksheetfunction.averageif (range ""J1:J4"") ""West"")")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "g-formula: averageif given two arguments is refused by name, before Excel is asked", _
           InStr(1, d, "takes 3 arguments", vbTextCompare) > 0, "got: " & d

    ' IN.11: found by VerifyReportInterpreter's own live run past the
    ' on-error boundary, into instructions.txt's own "breadth pass" -
    ' "borders"/"tab"/"entirecolumn" (DynamicGet's own IN.11 note has
    ' the full reasoning) are each the first time this interpreter has
    ' fetched THAT specific intermediate GET segment in a multi-hop '.'
    ' chain, on a REAL object, for the first time - font.bold/font.size
    ' above only ever proved "font" as an intermediate segment works.
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! (. (range ""B11"") borders.linestyle) xlcontinuous))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.11: set! to a multi-hop computed place (borders.linestyle)", False, d
    Else
        Report "in.11: set! to a multi-hop computed place (borders.linestyle) writes the real border", _
               ws.Range("B11").Borders(xlEdgeBottom).LineStyle = xlContinuous, "border not set"
    End If

    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! (. (worksheets ""VlaInterpDispatchSheet"") tab.color) 255))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.11: set! to a multi-hop computed place (tab.color)", False, d
    Else
        CheckV "in.11: set! to a multi-hop computed place (tab.color) writes the real tab", ws.Tab.Color, 255
    End If

    ' The GET+CALL sibling: "entirecolumn" as an intermediate segment,
    ' "autofit" as the final zero-arg method call on it (fit-all-
    ' columns's own shape, english.vla) - a smaller range than
    ' the real macro's whole-sheet "cells" on purpose, same code path.
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (. (range ""B1:B2"") entirecolumn.autofit))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "in.11: '.' statement call through a multi-hop GET (entirecolumn.autofit)", Len(d) = 0, d

    ' IN.11: the real zero-argument statement-position method census
    ' (DynamicCall's own IN.11 note has the full reasoning) - merge/
    ' unmerge (merge-range/unmerge-range) and insert/delete (insert-
    ' row-at/delete-row), against a real object, on a throwaway row
    ' far from every other pin's own cells.
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (. (range ""B20:C20"") merge))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.11: '.' statement call (merge)", False, d
    Else
        Report "in.11: '.' statement call runs a real method (merge)", ws.Range("B20").MergeCells, "not merged"
        d = ""
        On Error Resume Next
        VLA_Interpreter.VlaInterpret "(begin (. (range ""B20:C20"") unmerge))"
        If Err.Number <> 0 Then d = Err.Description
        On Error GoTo 0
        Report "in.11: '.' statement call runs a real method (unmerge)", Len(d) = 0 And Not ws.Range("B20").MergeCells, d
    End If

    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (. (rows 50) insert))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.11: '.' statement call (insert row)", False, d
    Else
        d = ""
        On Error Resume Next
        VLA_Interpreter.VlaInterpret "(begin (. (rows 50) delete))"
        If Err.Number <> 0 Then d = Err.Description
        On Error GoTo 0
        Report "in.11: '.' statement call runs a real method (insert row, then delete row)", Len(d) = 0, d
    End If

    ' IN.11: "select" - freeze-top-row's own shape, missed by this
    ' item's first census read (the header comment on DynamicCall has
    ' the full reasoning: a macro body wrapped in "(begin ...)" was not
    ' matched by that first pass's own grep pattern), the actual gap
    ' the owner's second live run surfaced. Regression-pinned directly
    ' rather than only through the real macro, since freeze-top-row's
    ' own real shape also does a genuine window-state change
    ' (FreezePanes) this test sheet should not leave behind.
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (. (rows 2) select))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "in.11: '.' statement call runs a real method (select)", _
           Len(d) = 0 And TypeName(Selection) = "Range" And Selection.Row = 2, d

    ' IN.11: the actual root cause behind "Object doesn't support this
    ' property or method" past the breadth pass - not a missing native
    ' dispatch case at all, found only after EffectLogTail (VLA_Tests_
    ' Host.bas) named the exact statement in progress. "Set X to value
    ' in cell Y." compiles to (set! x (range "...")) - the PLACE, not
    ' (. (range "...") value) - relying on real VBA's own implicit Let
    ' coercion (a plain "x = Range(...)", no Set keyword, invokes the
    ' Range's default member, Value). ExecSet's own IN.11 note has the
    ' full mechanism. Two-sided: set! coerces (spaced-check's own real
    ' shape), obj-set! still keeps the bare object reference - the
    ' regression proof that this fix did not just make set! always
    ' behave like obj-set! used to, only the other way for the object
    ' case.
    ' A plain "gotX = VlaDictGet(...)" here would risk the exact Let-
    ' without-Set gotcha this pin exists to catch, one level up in this
    ' TEST's own code - IsObject/TypeName take the raw value as a
    ' function ARGUMENT, never a bare assignment, so the frame is
    ' captured once with Set and every inspection below stays safe
    ' regardless of which case (object or coerced scalar) it actually
    ' holds.
    ws.Range("B21").Value = "raw cell text"
    d = ""
    On Error Resume Next
    Dim frameSetCoerce As Object
    Set frameSetCoerce = VLA_Interpreter.VlaInterpret("(begin (dim v) (set! v (range ""B21"")))")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.11: set! to a plain variable coerces an object value (default member)", False, d
    Else
        Report "in.11: set! to a plain variable coerces an object value (default member)", _
               Not IsObject(VLA_Runtime.VlaDictGet(frameSetCoerce, "v")) And _
               CStr(VLA_Runtime.VlaDictGet(frameSetCoerce, "v")) = "raw cell text", _
               "got " & TypeName(VLA_Runtime.VlaDictGet(frameSetCoerce, "v")) & _
               " = " & CStr(VLA_Runtime.VlaDictGet(frameSetCoerce, "v"))
    End If

    d = ""
    On Error Resume Next
    Dim frameObjSet As Object
    Set frameObjSet = VLA_Interpreter.VlaInterpret("(begin (dim v) (obj-set! v (range ""B21"")))")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.11: obj-set! to a plain variable still keeps the object reference", False, d
    Else
        Report "in.11: obj-set! to a plain variable still keeps the object reference", _
               TypeName(VLA_Runtime.VlaDictGet(frameObjSet, "v")) = "Range", _
               "got " & TypeName(VLA_Runtime.VlaDictGet(frameObjSet, "v"))
    End If

    ' IN.11: a BARE, undotted global receiver name used as an ordinary
    ' expression - "Unfreeze panes." compiles to (set! (. activewindow
    ' freezepanes) false), a real '.' form whose first argument is the
    ' plain symbol "activewindow", not the fused "activewindow.
    ' freezepanes" atom the dotted-global fix already covered.
    ' EvalExpr's own IN.11 note has the full mechanism (a new fallback,
    ' checked only after both frames miss, so a real corpus variable
    ' would always win a same-name collision - never actually reached
    ' today).
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! (. activewindow freezepanes) false))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.11: set! to a '.' place whose object is a bare global receiver name (activewindow)", False, d
    Else
        Report "in.11: set! to a '.' place whose object is a bare global receiver name (activewindow)", _
               ActiveWindow.FreezePanes = False, "freezepanes not set"
    End If

    ' IN.11: "Copy range G1:I4 to range K1:M4." (copy-range-to,
    ' english.vla) - a real corpus statement that raised a bare
    ' "Type mismatch" for seven straight live runs before the actual
    ' cause was found: JoinKwArgs's own IN.11 note (VLA_Interpreter.bas)
    ' has the full story - a LOGGING function called AFTER this exact
    ' call already succeeds, CStr'ing an object value whose default
    ' member (for a multi-cell Range) is a 2D array. Two throwaway A/B
    ' controls that helped localize it (plain hand-written VBA, with
    ' and without Variant-function indirection, both confirmed the
    ' Excel API itself was never the problem) are not kept here - they
    ' never touched this project's own code, so they would not catch a
    ' regression; this pin, against the corpus's own real shape, would.
    ws.Range("D1:F4").Value = "src"
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (. (range ""D1:F4"") copy :destination (range ""D10:F13"")))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.11: '.' named-arg call (copy :destination), a computed multi-cell range value", False, d
    Else
        Report "in.11: '.' named-arg call (copy :destination), a computed multi-cell range value", _
               ws.Range("D10").Value = "src", "D10 = '" & ws.Range("D10").Value & "'"
    End If

    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    prior.Activate
End Sub

' ---------------------------------------------------------------------
'  IN.6: "thisworkbook" must mean the workbook running the program, not
'  the add-in this interpreter physically lives in - a distinction
'  invisible in the dev-rig, where they are the same object, and
'  therefore untestable with ThisWorkbook alone (a bug that fell back
'  to it would pass a same-workbook check by accident). Proven the only
'  way that actually distinguishes them: a second, genuinely different
'  workbook, passed as VlaInterpret's own hostWb argument, checked
'  against BY NAME - if this regressed to a bare ThisWorkbook, the
'  probe would read the dev workbook's name instead and this pin would
'  fail loudly, not silently.
' ---------------------------------------------------------------------
Private Sub TestInterpreterHostWorkbook()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim scratchWb As Workbook
    Set scratchWb = Workbooks.Add
    Dim d As String
    Dim frame As Object
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin (dim probe) (set! probe thisworkbook.name))", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.6: thisworkbook resolves to the passed host workbook, not the add-in", False, d
    Else
        Report "in.6: thisworkbook resolves to the passed host workbook, not the add-in", _
               VLA_Runtime.VlaDictGet(frame, "probe") = scratchWb.Name, _
               "got '" & VLA_Runtime.VlaDictGet(frame, "probe") & "', wanted '" & scratchWb.Name & "'"
    End If
    Application.DisplayAlerts = False
    scratchWb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    priorWb.Activate
End Sub

' Live-caught during G-DATALOG grammar work, not by any prior test:
' set-formula ((set! (. r formula) f)) writes through Range.Formula,
' which auto-inserts "@" (implicit intersection) on anything that
' could spill - silently defeating every query engine's own "returns a
' spilled array" promise (SQL.1's SD-4 freeze) the moment FRAZARO
' ITSELF writes the formula, not just a person's stray Ctrl+Shift+Enter.
' First surfaced by =DATALOG(...) written into a live cell coming back
' as a single "X" (the array's own top-left/header cell) instead of a
' spilled range. Fixed by routing exactly the (. obj formula) shape
' through Range.Formula2 instead - both here (the interpreter, this
' test) and in the emitter (VLA.bas's own "set!" case, pinned by
' TestG10's ".formula2 =" fragment check, VLA_Tests_Grammar.bas).
' SEQUENCE(3), not DATALOG(...), on purpose: the bug is in set-formula
' itself, not any one query engine, so the regression test stays
' engine-independent - any native dynamic-array formula reproduces it.
Private Sub TestSetFormulaSpillsWithoutImplicitIntersection()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim scratchWb As Workbook
    Set scratchWb = Workbooks.Add
    Dim ws As Worksheet
    Set ws = scratchWb.Worksheets(1)
    ws.Activate

    Dim d As String
    Dim frame As Object
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(set! (. (range ""b2"") formula) ""=SEQUENCE(3)"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0

    Dim gotFormula As String
    gotFormula = ws.Range("B2").Formula2
    Report "set-formula writes an array formula via Formula2, not Formula: no auto-inserted ""@""", _
           Len(d) = 0 And Left$(gotFormula, 2) <> "=@", _
           "error: '" & d & "'; got formula: '" & gotFormula & "'"

    Report "set-formula's array formula actually spills (B2:B4 all populated)", _
           Len(d) = 0 And Not IsEmpty(ws.Range("B2").Value) And _
           Not IsEmpty(ws.Range("B3").Value) And Not IsEmpty(ws.Range("B4").Value), _
           "b2=" & CStr(ws.Range("B2").Value) & " b3=" & CStr(ws.Range("B3").Value) & " b4=" & CStr(ws.Range("B4").Value)

    Application.DisplayAlerts = False
    scratchWb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    priorWb.Activate
End Sub

' SEC.15: the formula sink refuses an egress call by name, on the
' interpreter's path through the real DynamicSet (VlaSetFormula, the
' runtime's; the emitted code calls the same helper, which VerifyReports'
' corpus and the live hand tests cover). HYPERLINK and not WEBSERVICE, so
' a failing guard would plant a link that does nothing until clicked,
' never a fetch. Six pins: the refusal names the function and the cell;
' the cell stays empty; a cell holding the planted text behind an
' apostrophe (SEC.4's mark) is refused when handed as the text, so a value
' cannot be laundered into a formula through a second cell; a plain
' formula still writes and computes; and the helper called by name, through
' TryRuntimeHelper's native Case, refuses in words (IN.15) and writes.
Private Sub TestSetFormulaRefusesEgress()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim scratchWb As Workbook
    Set scratchWb = Workbooks.Add
    Dim ws As Worksheet
    Set ws = scratchWb.Worksheets(1)
    ws.Activate

    Dim d As String
    Dim frame As Object
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(set! (. (range ""b2"") formula) ""=HYPERLINK(\""https://example.com/\"",\""go\"")"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.15: a planted HYPERLINK is refused by name, with the cell", _
           InStr(1, d, "uses HYPERLINK", vbBinaryCompare) > 0 And InStr(1, d, "!B2", vbBinaryCompare) > 0, _
           "got: " & d
    Report "sec.15: nothing was written to the cell", IsEmpty(ws.Range("B2").Value), _
           "b2 holds: " & CStr(ws.Range("B2").Formula)

    ' The planted text behind an apostrophe, handed as the text.
    ws.Range("B5").Value = "'=HYPERLINK(""https://example.com/"",""go"")"
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(set! (. (range ""b6"") formula) (range ""b5""))", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.15: a cell holding the planted text is refused when handed as the text", _
           InStr(1, d, "uses HYPERLINK", vbBinaryCompare) > 0 And IsEmpty(ws.Range("B6").Value), _
           "got: " & d & "; b6 holds: " & CStr(ws.Range("B6").Formula)

    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(set! (. (range ""b3"") formula) ""=SUM(1,2)"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.15: a plain formula still writes and computes", _
           Len(d) = 0 And CStr(ws.Range("B3").Value) = "3", _
           "error: '" & d & "'; b3=" & CStr(ws.Range("B3").Value)

    ' The helper called by name, through TryRuntimeHelper's native Case:
    ' the refusal arrives as words (IN.15), and a plain formula writes.
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(vlasetformula (range ""b8"") ""=HYPERLINK(\""https://example.com/\"",\""go\"")"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.15: the helper called by name refuses in words, through its native Case", _
           InStr(1, d, "uses HYPERLINK", vbBinaryCompare) > 0 And IsEmpty(ws.Range("B8").Value), _
           "got: " & d & "; b8 holds: " & CStr(ws.Range("B8").Formula)
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(vlasetformula (range ""b7"") ""=SUM(2,3)"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.15: the helper called by name writes a plain formula", _
           Len(d) = 0 And CStr(ws.Range("B7").Value) = "5", _
           "error: '" & d & "'; b7=" & CStr(ws.Range("B7").Value)

    Application.DisplayAlerts = False
    scratchWb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    priorWb.Activate
End Sub

' SEC.19: "Replace ... in the formulas of ..." cannot write a formula the
' sink above refuses, on real formula cells in a scratch workbook
' (VlaReplaceInRange, the runtime's, which both backends call). HYPERLINK
' and not WEBSERVICE, for the reason above: a failing guard would plant a
' link that does nothing until clicked, never a fetch. The name can come
' whole from the replacement (B2), be finished by it (B5: X into LINK
' makes HYPERLINK of HYPERX, with the harmless B4 planned before it and
' still unchanged, since nothing is written until everything is scanned),
' or be closed up by a character taken away (B7). Then what the helper
' does itself now that Excel's own Replace is gone from it: a * is the
' character and no wildcard (B9), the refusal arrives as words through
' TryRuntimeHelper's native Case (B11), and a cell a formula only spills
' into is passed over, the formula changed at its own cell (D1:D2).
Private Sub TestReplaceFormulasEgressHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim scratchWb As Workbook
    Set scratchWb = Workbooks.Add
    Dim ws As Worksheet
    Set ws = scratchWb.Worksheets(1)
    ws.Activate

    Dim d As String
    ws.Range("B2").Formula = "=LEN(""a"")"
    On Error Resume Next
    Err.Clear
    VlaReplaceInRange ws.Range("B2"), "len", "HYPERLINK", "formulas"
    d = Err.Description
    On Error GoTo 0
    Report "sec.19: a replacement that makes HYPERLINK is refused by name, with the cell", _
           InStr(1, d, "uses HYPERLINK", vbBinaryCompare) > 0 And InStr(1, d, "!B2", vbBinaryCompare) > 0, _
           "got: " & d
    CheckV "sec.19: and the formula is as it was", ws.Range("B2").Formula, "=LEN(""a"")"

    ws.Range("B4").Formula = "=MAX(1,2)"
    ws.Range("B5").Formula = "=HYPERX(""a"")"
    d = ""
    On Error Resume Next
    Err.Clear
    VlaReplaceInRange ws.Range("B4:B5"), "X", "LINK", "formulas"
    d = Err.Description
    On Error GoTo 0
    Report "sec.19: a name the replacement only finishes is refused too", _
           InStr(1, d, "uses HYPERLINK", vbBinaryCompare) > 0 And InStr(1, d, "!B5", vbBinaryCompare) > 0, _
           "got: " & d
    Report "sec.19: and no formula changed, the harmless one above it included", _
           ws.Range("B4").Formula = "=MAX(1,2)" And ws.Range("B5").Formula = "=HYPERX(""a"")", _
           "b4 " & CStr(ws.Range("B4").Formula) & ", b5 " & CStr(ws.Range("B5").Formula)

    ws.Range("B7").Formula = "=HYPER_LINK(""a"")"
    d = ""
    On Error Resume Next
    Err.Clear
    VlaReplaceInRange ws.Range("B7"), "_", "", "formulas"
    d = Err.Description
    On Error GoTo 0
    Report "sec.19: a name closed up by a character taken away is refused too", _
           InStr(1, d, "uses HYPERLINK", vbBinaryCompare) > 0 And ws.Range("B7").Formula = "=HYPER_LINK(""a"")", _
           "got: " & d & "; b7 holds: " & CStr(ws.Range("B7").Formula)

    ws.Range("B9").Formula = "=2*3"
    d = ""
    On Error Resume Next
    Err.Clear
    VlaReplaceInRange ws.Range("B9"), "*", "+", "formulas"
    d = Err.Description
    On Error GoTo 0
    Report "sec.19: a * is the character, not a wildcard, and a harmless formula is written", _
           Len(d) = 0 And ws.Range("B9").Formula = "=2+3" And CStr(ws.Range("B9").Value) = "5", _
           "error: '" & d & "'; b9 holds: " & CStr(ws.Range("B9").Formula)

    ws.Range("B11").Formula = "=LEN(""a"")"
    d = ""
    Dim frame As Object
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(vlareplaceinrange (range ""b11"") ""LEN"" ""HYPERLINK"" ""formulas"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.19: the helper called by name refuses in words, through its native Case", _
           InStr(1, d, "uses HYPERLINK", vbBinaryCompare) > 0 And ws.Range("B11").Formula = "=LEN(""a"")", _
           "got: " & d & "; b11 holds: " & CStr(ws.Range("B11").Formula)

    ws.Range("D1").Formula2 = "=SEQUENCE(2)"
    d = ""
    On Error Resume Next
    Err.Clear
    VlaReplaceInRange ws.Range("D1:D2"), "SEQUENCE(2)", "SEQUENCE(3)", "formulas"
    d = Err.Description
    On Error GoTo 0
    Report "sec.19: a formula that spills is changed at its own cell and still spills", _
           Len(d) = 0 And CStr(ws.Range("D1").Formula2) = "=SEQUENCE(3)" And CStr(ws.Range("D3").Value) = "3", _
           "error: '" & d & "'; d1 holds: " & CStr(ws.Range("D1").Formula2) & ", d3=" & CStr(ws.Range("D3").Value)

    Application.DisplayAlerts = False
    scratchWb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    priorWb.Activate
End Sub

' SEC.20, SEC.24: the one open of a workbook, on real files
' (VLA_Runtime.VlaOpenWorkbook, which was the interpreter's own
' VlaOpenAsByHand until SEC.24 moved it under the phrasebook's macro, so
' that a compiled program opens through it too). What the Trust Center
' then does with a macro in the opened file is the live test's to show -
' a test cannot write one into a workbook without VBA-project trust - and
' that the guard stands before the open is
' tools/check_word_automation_security.ps1's. These hold the rest: the
' file opens, and Excel's AutomationSecurity is afterwards what it was
' before, from each of its three settings and on the failure path too. 1
' is msoAutomationSecurityLow, where Excel starts and which the open
' raises and gives back; 2 is msoAutomationSecurityByUI and 3
' msoAutomationSecurityForceDisable, which the open leaves alone, so that
' a stricter session is never loosened. Then the three ways a program
' reaches it, each from the setting Excel starts at: by its name through
' the interpreter's native Case, which is where "Open workbook ..." leads
' under Interpret and which carries a failure back as an error (IN.15);
' through the interpreter's open member, the raw (. workbooks open p),
' which hands the helper its receiver; and compiled, where the sentence
' is a call of the helper in the program's own module.
Private Sub TestOpenAsByHandHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim was As Long
    was = Application.AutomationSecurity
    Dim path As String
    path = Environ$("TEMP") & Application.PathSeparator & "VlaOpenAsByHandTest.xlsx"

    Dim d As String
    Dim made As Workbook
    On Error Resume Next
    If Len(Dir$(path)) > 0 Then Kill path
    Err.Clear
    Set made = Workbooks.Add
    Application.DisplayAlerts = False
    made.SaveAs path, 51        ' 51 = xlOpenXMLWorkbook, a workbook that can hold no macro
    If Err.Number <> 0 Then d = Err.Description
    Application.DisplayAlerts = True
    made.Close SaveChanges:=False
    On Error GoTo 0
    Report "sec.20: the test's own workbook is made", Len(d) = 0, "error: '" & d & "'"

    If Len(d) = 0 Then
        OpenAsByHandCase path, 1, "sec.20: from the setting Excel starts at, the workbook opens", _
                         "sec.20: from the setting Excel starts at, the setting is given back"
        OpenAsByHandCase path, 2, "sec.20: from the Trust Center's setting, the workbook opens", _
                         "sec.20: from the Trust Center's setting, the setting is as it was"
        OpenAsByHandCase path, 3, "sec.20: from force-disable, the workbook opens", _
                         "sec.20: from force-disable, the setting is never loosened"

        Application.AutomationSecurity = 1
        d = ""
        On Error Resume Next
        Err.Clear
        VLA_Runtime.VlaOpenWorkbook path & ".missing"
        d = Err.Description
        On Error GoTo 0
        Report "sec.20: a file that is not there still fails in Excel's words", Len(d) > 0, "no error was raised"
        CheckV "sec.20: and the setting is given back after the failure", Application.AutomationSecurity, 1

        ' SEC.24: the ways a program reaches the same open.
        OpenByFormCase "(vlaopenworkbook " & VlaTextForm(path) & ")", _
                       "sec.24: by its name through the interpreter, the workbook opens", _
                       "sec.24: by its name through the interpreter, the setting is given back"
        OpenByFormCase "(. workbooks open " & VlaTextForm(path) & ")", _
                       "sec.24: through the interpreter's open member, the workbook opens", _
                       "sec.24: through the interpreter's open member, the setting is given back"

        Application.AutomationSecurity = 1
        d = ""
        On Error Resume Next
        Err.Clear
        VLA_Interpreter.VlaInterpret "(vlaopenworkbook " & VlaTextForm(path & ".missing") & ")"
        d = Err.Description
        On Error GoTo 0
        Report "sec.24: by its name through the interpreter, a file that is not there stops the program", Len(d) > 0, "no error was raised"
        CheckV "sec.24: and the setting is given back after that failure", Application.AutomationSecurity, 1

        Dim opened As Workbook
        Dim scratch As String
        Application.AutomationSecurity = 1
        d = ""
        DropParityScratch "VLA_Scratch_Open"
        On Error Resume Next
        Err.Clear
        scratch = VLA_DevRig.VlaTryBuild("(vlaopenworkbook " & VlaTextForm(path) & ")")
        If Err.Number = 0 Then VLA.VlaCompileToModule scratch, "VLA_Scratch_Open", ThisWorkbook
        If Err.Number = 0 Then Application.Run "'" & ThisWorkbook.Name & "'!VLA_Scratch_Open.vla_scratch"
        d = Err.Description
        Set opened = Workbooks("VlaOpenAsByHandTest.xlsx")
        On Error GoTo 0
        DropParityScratch "VLA_Scratch_Open"
        Report "sec.24: compiled, the open is the runtime's and the workbook opens", Len(d) = 0 And Not opened Is Nothing, "error: '" & d & "'"
        CheckV "sec.24: compiled, the setting is given back", Application.AutomationSecurity, 1
        If Not opened Is Nothing Then opened.Close SaveChanges:=False
    End If

    Application.AutomationSecurity = was
    On Error Resume Next
    Kill path
    On Error GoTo 0
    priorWb.Activate
End Sub

' One open from one setting: the file is open afterwards and the setting
' is the one it started from. The workbook it opened is closed again.
' Called as the phrasebook's macro calls it, with no receiver.
Private Sub OpenAsByHandCase(ByVal path As String, ByVal setting As Long, _
                             ByVal opensName As String, ByVal backName As String)
    Dim d As String
    Dim opened As Workbook
    Application.AutomationSecurity = setting
    On Error Resume Next
    Err.Clear
    VLA_Runtime.VlaOpenWorkbook path
    d = Err.Description
    Set opened = Workbooks("VlaOpenAsByHandTest.xlsx")
    On Error GoTo 0
    Report opensName, Len(d) = 0 And Not opened Is Nothing, "error: '" & d & "'"
    CheckV backName, Application.AutomationSecurity, setting
    If Not opened Is Nothing Then opened.Close SaveChanges:=False
End Sub

' SEC.24: one open by a form through the interpreter, from the setting
' Excel starts at: the file is open afterwards and the setting is given
' back. The workbook it opened is closed again.
Private Sub OpenByFormCase(ByVal form As String, ByVal opensName As String, ByVal backName As String)
    Dim d As String
    Dim opened As Workbook
    Application.AutomationSecurity = 1
    On Error Resume Next
    Err.Clear
    VLA_Interpreter.VlaInterpret form
    d = Err.Description
    Set opened = Workbooks("VlaOpenAsByHandTest.xlsx")
    On Error GoTo 0
    Report opensName, Len(d) = 0 And Not opened Is Nothing, "error: '" & d & "'"
    CheckV backName, Application.AutomationSecurity, 1
    If Not opened Is Nothing Then opened.Close SaveChanges:=False
End Sub

' A text written as a VLA string, the reader's two escapes written out: a
' file path's backslashes, and a quote.
Private Function VlaTextForm(ByVal s As String) As String
    VlaTextForm = """" & Replace(Replace(s, "\", "\\"), """", "\""") & """"
End Function

' SEC.26: the value sink (VLA_Runtime.VlaPutValue, which DynamicSet's Case
' "value" writes through) on real cells in a scratch workbook, under the
' interpreter. A cell handed as the value is read for its value, where the
' run stopped in VBA's own words; a text that begins as a formula does
' stays the text it is on the way, from a cell, from a range of cells and
' from a list made in the program; a number stays a number, and a formula
' comes across as the value it shows. Then for-each-row's write-back, the
' runtime's VlaSlabWrite: a cell holding such a text still holds it as
' text after a loop whose body never touched it.
Private Sub TestSec26ValueSinkHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim scratchWb As Workbook
    Set scratchWb = Workbooks.Add
    Dim ws As Worksheet
    Set ws = scratchWb.Worksheets(1)
    ws.Activate

    Dim d As String
    Dim frame As Object

    ws.Range("A1").Value = "'=1+1"
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret("(set! (range ""b1"") (range ""a1""))", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.26: a cell handed as the value is read for its value, and the run goes on", _
           Len(d) = 0, "error: '" & d & "'"
    Report "sec.26: and a text that begins as a formula does is still that text, never a formula", _
           (Not ws.Range("B1").HasFormula) And CStr(ws.Range("B1").Value) = "=1+1", _
           "b1 holds: " & CStr(ws.Range("B1").Formula)

    ws.Range("A2").Value = 42
    ws.Range("A3").Formula = "=2+3"
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin (set! (range ""b2"") (range ""a2"")) (set! (range ""b3"") (range ""a3"")))", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.26: a number comes across as a number", _
           Len(d) = 0 And VarType(ws.Range("B2").Value) = vbDouble And CStr(ws.Range("B2").Value) = "42", _
           "error: '" & d & "'; b2=" & CStr(ws.Range("B2").Value)
    Report "sec.26: and a formula comes across as the value it shows", _
           (Not ws.Range("B3").HasFormula) And CStr(ws.Range("B3").Value) = "5", _
           "b3 holds: " & CStr(ws.Range("B3").Formula)

    ws.Range("A5").Value = "'=x"
    ws.Range("A6").Value = 7
    ws.Range("A7").Value = "plain"
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret("(set! (range ""c5:c7"") (range ""a5:a7""))", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.26: a range handed as the value is written cell for cell, its texts held to the rule", _
           Len(d) = 0 And (Not ws.Range("C5").HasFormula) And CStr(ws.Range("C5").Value) = "=x" _
           And CStr(ws.Range("C6").Value) = "7" And CStr(ws.Range("C7").Value) = "plain", _
           "error: '" & d & "'; c5 holds: " & CStr(ws.Range("C5").Formula) & ", c6=" & CStr(ws.Range("C6").Value) & _
           ", c7=" & CStr(ws.Range("C7").Value)

    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret("(set! (range ""e1:g1"") (array ""=1+1"" 2 ""x""))", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.26: a list is written, with no error after the write", Len(d) = 0, "error: '" & d & "'"
    Report "sec.26: and a text in it that begins as a formula does is still that text", _
           (Not ws.Range("E1").HasFormula) And CStr(ws.Range("E1").Value) = "=1+1" _
           And CStr(ws.Range("F1").Value) = "2" And CStr(ws.Range("G1").Value) = "x", _
           "e1 holds: " & CStr(ws.Range("E1").Formula) & ", f1=" & CStr(ws.Range("F1").Value) & _
           ", g1=" & CStr(ws.Range("G1").Value)

    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret("(set! (range ""e3"") ""=SUM(1,2)"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.26: a single text is held to the rule as SEC.4 left it", _
           Len(d) = 0 And (Not ws.Range("E3").HasFormula) And CStr(ws.Range("E3").Value) = "=SUM(1,2)", _
           "error: '" & d & "'; e3 holds: " & CStr(ws.Range("E3").Formula)

    ws.Range("H1").Value = "'=1+1"
    ws.Range("I1").Value = 1
    ws.Range("H2").Value = "k"
    ws.Range("I2").Value = 2
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin (dim row) (for-each-row (row (range ""h1:i2"")) (set! (row 2) (* (row 2) 10))))", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.26: a row loop writes back what its body changed", _
           Len(d) = 0 And CStr(ws.Range("I1").Value) = "10" And CStr(ws.Range("I2").Value) = "20", _
           "error: '" & d & "'; i1=" & CStr(ws.Range("I1").Value) & ", i2=" & CStr(ws.Range("I2").Value)
    Report "sec.26: and a text it never touched, which begins as a formula does, is still that text", _
           (Not ws.Range("H1").HasFormula) And CStr(ws.Range("H1").Value) = "=1+1" And CStr(ws.Range("H2").Value) = "k", _
           "h1 holds: " & CStr(ws.Range("H1").Formula) & ", h2=" & CStr(ws.Range("H2").Value)

    Application.DisplayAlerts = False
    scratchWb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    priorWb.Activate
End Sub

' SEC.22: the interpreter's Range.Replace member, on real cells in a
' scratch workbook. It is the runtime's own replace now (VlaReplaceInRange,
' its kind "all"), where it was Excel's. HYPERLINK and not WEBSERVICE, as
' in the tests above: a failing guard would plant a link that does nothing
' until clicked. A replacement that would make a formula reach outside is
' refused by name, and nothing changes, a value cell planned beside it
' included; a value that comes to begin with = stays text; values and
' formulas are both changed where nothing is refused; and the member's
' two options are honoured: a whole entry or a part, the letters' case
' kept or not. A * is the character.
Private Sub TestSec22ReplaceMemberHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim scratchWb As Workbook
    Set scratchWb = Workbooks.Add
    Dim ws As Worksheet
    Set ws = scratchWb.Worksheets(1)
    ws.Activate

    Dim d As String
    Dim frame As Object

    ws.Range("B2").Formula = "=LEN(""a"")"
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(. (range ""b2"") replace :what ""LEN"" :replacement ""HYPERLINK"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.22: the member refuses a replacement that makes HYPERLINK, by name, with the cell", _
           InStr(1, d, "uses HYPERLINK", vbBinaryCompare) > 0 And InStr(1, d, "!B2", vbBinaryCompare) > 0, _
           "got: " & d
    CheckV "sec.22: and the formula is as it was", ws.Range("B2").Formula, "=LEN(""a"")"

    ws.Range("D1").Value = "len of it"
    ws.Range("D2").Formula = "=LEN(""a"")"
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(. (range ""d1:d2"") replace :what ""len"" :replacement ""HYPERLINK"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.22: a refusal changes nothing, the value cell beside the formula included", _
           InStr(1, d, "uses HYPERLINK", vbBinaryCompare) > 0 And CStr(ws.Range("D1").Value) = "len of it" _
           And ws.Range("D2").Formula = "=LEN(""a"")", _
           "got: " & d & "; d1=" & CStr(ws.Range("D1").Value) & ", d2 holds: " & CStr(ws.Range("D2").Formula)

    ws.Range("F1").Value = "Q"
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(. (range ""f1"") replace :what ""Q"" :replacement ""=1+1"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.22: a value that comes to begin with = is written as text, never a formula", _
           Len(d) = 0 And (Not ws.Range("F1").HasFormula) And CStr(ws.Range("F1").Value) = "=1+1", _
           "error: '" & d & "'; f1 holds: " & CStr(ws.Range("F1").Formula)

    ws.Range("H1").Value = "cat"
    ws.Range("H2").Formula = "=LEN(""cat"")"
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(. (range ""h1:h2"") replace :what ""cat"" :replacement ""horse"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.22: where nothing is refused, values and formulas are both changed", _
           Len(d) = 0 And CStr(ws.Range("H1").Value) = "horse" And ws.Range("H2").Formula = "=LEN(""horse"")" _
           And CStr(ws.Range("H2").Value) = "5", _
           "error: '" & d & "'; h1=" & CStr(ws.Range("H1").Value) & ", h2 holds: " & CStr(ws.Range("H2").Formula)

    ws.Range("J1").Value = "an"
    ws.Range("J2").Value = "banana"
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(. (range ""j1:j2"") replace :what ""an"" :replacement ""xy"" :lookat 1)", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.22: LookAt 1 changes a cell whose whole entry is the text, and no other", _
           Len(d) = 0 And CStr(ws.Range("J1").Value) = "xy" And CStr(ws.Range("J2").Value) = "banana", _
           "error: '" & d & "'; j1=" & CStr(ws.Range("J1").Value) & ", j2=" & CStr(ws.Range("J2").Value)

    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(. (range ""j2"") replace :what ""an"" :replacement ""xy"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.22: left out, a part of the entry is changed wherever it is found", _
           Len(d) = 0 And CStr(ws.Range("J2").Value) = "bxyxya", _
           "error: '" & d & "'; j2=" & CStr(ws.Range("J2").Value)

    ws.Range("L1").Value = "Ann ann"
    ws.Range("L2").Value = "Ann ann"
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin (. (range ""l1"") replace :what ""ann"" :replacement ""x"" :matchcase true)" & _
        " (. (range ""l2"") replace :what ""ann"" :replacement ""x""))", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.22: MatchCase finds the text in its own letters' case only, and left out, in any case", _
           Len(d) = 0 And CStr(ws.Range("L1").Value) = "Ann x" And CStr(ws.Range("L2").Value) = "x x", _
           "error: '" & d & "'; l1=" & CStr(ws.Range("L1").Value) & ", l2=" & CStr(ws.Range("L2").Value)

    ws.Range("N1").Value = "a*b"
    ws.Range("N2").Value = "axb"
    d = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(. (range ""n1:n2"") replace :what ""*"" :replacement ""+"")", scratchWb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.22: a * is the character, not a wildcard", _
           Len(d) = 0 And CStr(ws.Range("N1").Value) = "a+b" And CStr(ws.Range("N2").Value) = "axb", _
           "error: '" & d & "'; n1=" & CStr(ws.Range("N1").Value) & ", n2=" & CStr(ws.Range("N2").Value)

    Application.DisplayAlerts = False
    scratchWb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    priorWb.Activate
End Sub

' ---------------------------------------------------------------------
'  IN.7: events, interpreter-native. "When the sheet changes:" compiles
'  to a top-level (sub on:sheet-change () ...) - the same declaration
'  shape a "To ...:" action already gets, dormant until something
'  calls it by name (VlaHasProc/VlaInterpretEntry) or, for real, until
'  VLA_Events' own registered entry fires from VLA_EventSink's
'  WithEvents Application_SheetChange. That last hop is untestable
'  from the dev-rig: instantiating VLA_EventSink here would attach a
'  SECOND live sink to this session's own Application object, on top
'  of whatever the built add-in may already have running, double-
'  firing every handler for the rest of the session - so this proves
'  the registry end to end (register/dispatch/unregister, by real
'  object identity, against two genuinely separate host workbooks,
'  IN.6's own TestInterpreterHostWorkbook discipline, immediately
'  above) and leaves the WithEvents wiring itself to a manual check,
'  the same class of gap TestExportSkeleton's own header already names
'  for the add-in-closed case.
' ---------------------------------------------------------------------
Private Sub TestInterpreterSheetChangeEvent()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wbA As Workbook, wbB As Workbook
    Set wbA = Workbooks.Add
    Set wbB = Workbooks.Add

    ' English grammar: translates, and is a top-level declaration - not
    ' folded into main, so a normal run must leave it dormant.
    Dim d As String, vla As String
    On Error Resume Next
    EnglishStepTracking False
    vla = EnglishToVla("Create a number called total." & vbCrLf & _
                        "Set total to 1." & vbCrLf & _
                        "When the sheet changes:" & vbCrLf & _
                        "Set total to 99.")
    EnglishStepTracking True
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.7: 'When the sheet changes:' translates", False, d
    Else
        Report "in.7: 'When the sheet changes:' translates", _
               InStr(vla, "(sub on:sheet-change ") > 0, _
               "compiled VLA did not declare on:sheet-change: " & vla
    End If

    Dim d2 As String, frame As Object
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret(vla, wbA)
    If Err.Number <> 0 Then d2 = Err.Description
    On Error GoTo 0
    If Len(d2) > 0 Then
        Report "in.7: a declared handler stays dormant during a normal run", False, d2
    Else
        Report "in.7: a declared handler stays dormant during a normal run", _
               VLA_Runtime.VlaDictGet(frame, "total") = 1, _
               "total was " & VLA_Runtime.VlaDictGet(frame, "total") & " after the run - the handler must not have executed"
    End If
    Report "in.7: VlaHasProc sees the just-run declaration", _
           VLA_Interpreter.VlaHasProc("on:sheet-change"), _
           "VlaHasProc(""on:sheet-change"") was False right after a run that declared it"

    ' VlaInterpretEntry: call the handler directly, from OUTSIDE any
    ' running program - the seam VLA_Events' own dispatch needs.
    ' thisworkbook must resolve to the PASSED host, not the add-in -
    ' the same IN.6 discipline TestInterpreterHostWorkbook proves,
    ' checked again here since VlaInterpretEntry is a second, real
    ' route into PrepareInterpret, not a thin pass-through trusted on
    ' its own word. Hand-written VLA, not English - dotted member
    ' access (thisworkbook.name) is an interpreter-internal/VLA-level
    ' concept; English's own tokenizer has no word-char role for '.'
    ' (it is sentence punctuation there).
    ' Checked via the effect log with debug-print, NOT set!/the
    ' returned frame - two separate reasons, found live rather than
    ' guessed: (1) the handler runs through CallUserProc, same as any
    ' user-defined action - a local (dim probe)/(set! probe ...) lives
    ' in CallUserProc's own ISOLATED call frame, discarded when the
    ' call returns, never the outer frame VlaInterpretEntry hands back
    ' (IN.10's own documented non-goal: a callee's local write never
    ' reaches the caller's frame) - reading the returned frame for
    ' "probe" raises "there is nothing stored at key 'probe'", the same
    ' isolation every other CallUserProc caller already relies on. (2)
    ' even reading the RIGHT frame, a PLAIN variable set! (ExecSet's
    ' "VLA_Runtime.VlaDictSet frame, plainName, v" path, no dot in the
    ' place) never calls LogEffect at all - only a dotted-global-
    ' receiver place, a '.' member set, or a computed place does. Only
    ' debug-print logs unconditionally, so it is the effect this test
    ' (and the dispatch one below) actually watches for.
    Dim d3 As String, vla2 As String
    vla2 = "(sub on:sheet-change () (debug-print thisworkbook.name))"
    On Error Resume Next
    VLA_Interpreter.VlaInterpretEntry vla2, "on:sheet-change", wbB
    If Err.Number <> 0 Then d3 = Err.Description
    On Error GoTo 0
    If Len(d3) > 0 Then
        Report "in.7: VlaInterpretEntry runs a named handler against the passed host", False, d3
    Else
        Report "in.7: VlaInterpretEntry runs a named handler against the passed host", _
               InStr(VLA_Interpreter.VlaInterpreterEffectLog(), "debug-print: " & wbB.Name) > 0, _
               "effect log did not show the handler's own effect: " & VLA_Interpreter.VlaInterpreterEffectLog()
    End If

    ' The registry: register/dispatch/unregister by real object
    ' identity. The handler's only effect is a debug-print (see the
    ' note above for why, not a cell write or set!) - the effect log
    ' is the interpreter's own record of what the LAST call did, read
    ' right after VlaDispatchSheetChange returns, which is also what
    ' proves EnableEvents's own save/restore bracket around the call
    ' didn't swallow the effect.
    Dim rawVla As String
    rawVla = "(sub on:sheet-change () (debug-print ""handler-ran""))"
    VLA_Events.VlaRegisterSheetChangeHandler wbA, rawVla
    Report "in.7: VlaRegisterSheetChangeHandler registers the named workbook", _
           VLA_Events.VlaHasSheetChangeHandler(wbA), "wbA was not registered"
    Report "in.7: an unregistered workbook has no handler", _
           Not VLA_Events.VlaHasSheetChangeHandler(wbB), "wbB reported a handler it was never given"

    Dim d4 As String
    On Error Resume Next
    VLA_Events.VlaDispatchSheetChange wbA
    If Err.Number <> 0 Then d4 = Err.Description
    On Error GoTo 0
    If Len(d4) > 0 Then
        Report "in.7: VlaDispatchSheetChange runs the registered handler", False, d4
    Else
        Report "in.7: VlaDispatchSheetChange runs the registered handler", _
               InStr(VLA_Interpreter.VlaInterpreterEffectLog(), "debug-print: handler-ran") > 0, _
               "effect log did not show the handler's own effect: " & VLA_Interpreter.VlaInterpreterEffectLog()
    End If

    Dim d5 As String
    On Error Resume Next
    VLA_Events.VlaDispatchSheetChange wbB   ' never registered - must be a silent no-op
    If Err.Number <> 0 Then d5 = Err.Description
    On Error GoTo 0
    Report "in.7: dispatching an unregistered workbook is a silent no-op", Len(d5) = 0, d5

    VLA_Events.VlaUnregisterHandlers wbA
    Report "in.7: VlaUnregisterHandlers clears the registration", _
           Not VLA_Events.VlaHasSheetChangeHandler(wbA), "wbA still reported a handler after VlaUnregisterHandlers"

    ' A second handler in the same program is refused loudly, not
    ' silently dropped - RegisterProc's own redefinition-replaces
    ' semantics would otherwise let the SECOND block silently win.
    Dim d6 As String
    On Error Resume Next
    EnglishStepTracking False
    EnglishToVla "When the sheet changes:" & vbCrLf & "Set total to 1." & vbCrLf & vbCrLf & _
                 "When the sheet changes:" & vbCrLf & "Set total to 2."
    EnglishStepTracking True
    If Err.Number <> 0 Then d6 = Err.Description
    On Error GoTo 0
    Report "in.7: a second 'When the sheet changes:' is refused, not silently dropped", _
           InStr(d6, "already a 'When the sheet changes:'") > 0, _
           "expected the duplicate-handler refusal, got: '" & d6 & "'"

    Application.DisplayAlerts = False
    wbA.Close SaveChanges:=False
    wbB.Close SaveChanges:=False
    Application.DisplayAlerts = True
    priorWb.Activate
End Sub

' ---------------------------------------------------------------------
'  IN.7 (button-click half): "When "<caption>" is clicked:" - the same
'  shape TestInterpreterSheetChangeEvent just proved for the sheet-
'  change half, generalized two ways: (1) multiple named handlers per
'  program, each its own caption-derived internal proc ("on:click:" &
'  ClickHandlerSlug(caption), VLA.bas - compiled parity's own follow-
'  up needs the target name recomputable from the caption alone)
'  rather than one fixed name, so the registry is keyed by (workbook,
'  button name) instead of workbook alone; (2) a
'  real MakeVlaButton smoke test, which the sheet-change half never
'  needed (nothing there draws onto a sheet) - the one genuinely new
'  piece of Excel object-model code this half adds, so it is the part
'  most worth proving live rather than trusting by analogy to the
'  registry code (which otherwise mirrors VlaRegisterSheetChangeHandler/
'  VlaDispatchSheetChange closely enough that a second full narrative
'  would only restate that file's own header). Same untestable-from-
'  the-dev-rig boundary as sheet-change: a real button CLICK routes
'  through VlaButtonClickDispatch's own Application.Caller/ActiveWorkbook
'  read, which only a live click ever populates - left to a manual
'  check, as TestInterpreterSheetChangeEvent's own header already
'  accepts for WithEvents_Application_SheetChange.
' ---------------------------------------------------------------------
Private Sub TestInterpreterButtonClickEvent()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wbA As Workbook, wbB As Workbook
    Set wbA = Workbooks.Add
    Set wbB = Workbooks.Add

    ' English grammar: two named handlers in one program, each its own
    ' declaration - not folded into main, so a normal run leaves both
    ' dormant, and EnglishClickHandlerNames/Procs must report both,
    ' caption bound to the matching numbered proc, in declaration order.
    Dim d As String, vla As String
    On Error Resume Next
    EnglishStepTracking False
    vla = EnglishToVla("Create a number called total." & vbCrLf & _
                        "Set total to 1." & vbCrLf & _
                        "When ""Go"" is clicked:" & vbCrLf & _
                        "Set total to 97." & vbCrLf & vbCrLf & _
                        "When ""Stop"" is clicked:" & vbCrLf & _
                        "Set total to 98.")
    EnglishStepTracking True
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.7: 'When ""...."" is clicked:' translates", False, d
    Else
        Report "in.7: 'When ""...."" is clicked:' translates", _
               InStr(vla, "(sub on:click:Go ") > 0 And InStr(vla, "(sub on:click:Stop ") > 0, _
               "compiled VLA did not declare both on:click:Go and on:click:Stop: " & vla
    End If

    Dim clkNames As Collection, clkProcs As Collection
    Set clkNames = EnglishClickHandlerNames()
    Set clkProcs = EnglishClickHandlerProcs()
    Dim clkDebug As String
    Dim ck As Variant
    For Each ck In clkNames
        clkDebug = clkDebug & "'" & ck & "' "
    Next
    Report "in.7: EnglishClickHandlerNames/Procs report both handlers, in order", _
           clkNames.Count = 2 And clkProcs.Count = 2 And _
           CollItemIs(clkNames, 1, "Go") And CollItemIs(clkProcs, 1, "on:click:Go") And _
           CollItemIs(clkNames, 2, "Stop") And CollItemIs(clkProcs, 2, "on:click:Stop"), _
           "got names: " & clkDebug & "(count " & clkNames.Count & "/" & clkProcs.Count & ")"

    Dim d2 As String, frame As Object
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret(vla, wbA)
    If Err.Number <> 0 Then d2 = Err.Description
    On Error GoTo 0
    If Len(d2) > 0 Then
        Report "in.7: declared button handlers stay dormant during a normal run", False, d2
    Else
        Report "in.7: declared button handlers stay dormant during a normal run", _
               VLA_Runtime.VlaDictGet(frame, "total") = 1, _
               "total was " & VLA_Runtime.VlaDictGet(frame, "total") & " after the run - neither handler must have executed"
    End If
    Report "in.7: VlaHasProc sees both just-run declarations", _
           VLA_Interpreter.VlaHasProc("on:click:Go") And VLA_Interpreter.VlaHasProc("on:click:Stop"), _
           "VlaHasProc was False for on:click:Go or on:click:Stop right after a run that declared both"

    ' The registry: register/dispatch/unregister by (workbook, name),
    ' proven against TWO buttons in the SAME workbook so a dispatch by
    ' name, not just by workbook identity, is what actually happened -
    ' the one real generalization over VlaRegisterSheetChangeHandler's
    ' own single-per-workbook shape. Effect log, not set!/the returned
    ' frame, for the exact reasons TestInterpreterSheetChangeEvent's own
    ' header already gives (CallUserProc's isolated call frame; plain
    ' set! never calls LogEffect).
    Dim rawVlaGo As String, rawVlaStop As String
    rawVlaGo = "(sub on:click:1 () (debug-print ""go-ran""))"
    rawVlaStop = "(sub on:click:1 () (debug-print ""stop-ran""))"
    VLA_Events.VlaRegisterButtonClickHandler wbA, "Go", rawVlaGo, "on:click:1"
    VLA_Events.VlaRegisterButtonClickHandler wbA, "Stop", rawVlaStop, "on:click:1"
    Report "in.7: VlaRegisterButtonClickHandler registers each named button", _
           VLA_Events.VlaHasButtonClickHandler(wbA, "Go") And VLA_Events.VlaHasButtonClickHandler(wbA, "Stop"), _
           "wbA did not report both 'Go' and 'Stop' as registered"
    Report "in.7: an unregistered (workbook, name) pair has no handler", _
           Not VLA_Events.VlaHasButtonClickHandler(wbB, "Go") And Not VLA_Events.VlaHasButtonClickHandler(wbA, "Nope"), _
           "a handler was reported for a pair that was never registered"

    Dim d4 As String
    On Error Resume Next
    VLA_Events.VlaDispatchButtonClick wbA, "Stop"
    If Err.Number <> 0 Then d4 = Err.Description
    On Error GoTo 0
    If Len(d4) > 0 Then
        Report "in.7: VlaDispatchButtonClick runs the handler for the matching name only", False, d4
    Else
        Report "in.7: VlaDispatchButtonClick runs the handler for the matching name only", _
               InStr(VLA_Interpreter.VlaInterpreterEffectLog(), "debug-print: stop-ran") > 0, _
               "effect log did not show 'Stop''s own effect: " & VLA_Interpreter.VlaInterpreterEffectLog()
    End If

    Dim d5 As String
    On Error Resume Next
    VLA_Events.VlaDispatchButtonClick wbB, "Go"   ' never registered on wbB - must be a silent no-op
    If Err.Number <> 0 Then d5 = Err.Description
    On Error GoTo 0
    Report "in.7: dispatching an unregistered (workbook, name) pair is a silent no-op", Len(d5) = 0, d5

    VLA_Events.VlaUnregisterHandlers wbA
    Report "in.7: VlaUnregisterHandlers clears every button this workbook registered", _
           Not VLA_Events.VlaHasButtonClickHandler(wbA, "Go") And Not VLA_Events.VlaHasButtonClickHandler(wbA, "Stop"), _
           "wbA still reported a handler after VlaUnregisterHandlers"

    ' A repeated caption within one program is refused loudly - CheckName/
    ' CheckDupAction's own "one name, one definition" reflex, IN.7's own
    ' precedent for a second 'When the sheet changes:' generalized to
    ' per-caption instead of per-program.
    Dim d6 As String
    On Error Resume Next
    EnglishStepTracking False
    EnglishToVla "When ""Go"" is clicked:" & vbCrLf & "Set total to 1." & vbCrLf & vbCrLf & _
                 "When ""Go"" is clicked:" & vbCrLf & "Set total to 2."
    EnglishStepTracking True
    If Err.Number <> 0 Then d6 = Err.Description
    On Error GoTo 0
    Report "in.7: a repeated 'When ""Go"" is clicked:' caption is refused, not silently dropped", _
           InStr(d6, "already a 'When ""Go"" is clicked:'") > 0, _
           "expected the duplicate-handler refusal, got: '" & d6 & "'"

    ' Two DIFFERENT captions whose slug collides (punctuation aside) are
    ' refused too, with words and a line number, at PARSE time - before
    ' this check existed, this would have silently ridden into VBA's own
    ' "duplicate declaration" compile error the first time Compile ran
    ' (compiled parity's own comment on the make-button EmitStmt case
    ' has the full reasoning).
    Dim d6b As String
    On Error Resume Next
    EnglishStepTracking False
    EnglishToVla "When ""Go!"" is clicked:" & vbCrLf & "Set total to 1." & vbCrLf & vbCrLf & _
                 "When ""Go?"" is clicked:" & vbCrLf & "Set total to 2."
    EnglishStepTracking True
    If Err.Number <> 0 Then d6b = Err.Description
    On Error GoTo 0
    Report "in.7: two captions colliding on the same slug are refused with a line number", _
           InStr(d6b, "Go!") > 0 And InStr(d6b, "Go?") > 0 And InStr(d6b, "line") > 0, _
           "expected a slug-collision refusal naming both captions and a line, got: '" & d6b & "'"

    ' Owner-found live gap: 'Create a button called "..." at cell ...:'
    ' reads like every other 'Create a <kind> called <name>.' sentence
    ' (number/text/value/list/lookup all use that exact shape), but
    ' "create"/"called" is CORE grammar, dispatched unconditionally on
    ' the sentence's first word - no phrasebook rule (make-button's
    ' own included) could ever intercept it. Before this redirect
    ' existed, the quoted caption tripped a confusing "expected a name
    ' after 'called'" error, with no hint that Make a button ... at
    ' cell ...' was the sentence that actually works.
    Dim d6c As String
    On Error Resume Next
    EnglishStepTracking False
    EnglishToVla "Create a button called ""Clicky"" at cell C3."
    EnglishStepTracking True
    If Err.Number <> 0 Then d6c = Err.Description
    On Error GoTo 0
    Report "in.7: 'Create a button called ...' redirects to 'Make a button ...'", _
           InStr(d6c, "isn't created with 'Create") > 0 And InStr(d6c, "Make a button") > 0, _
           "expected the button-redirect refusal, got: '" & d6c & "'"

    ' G-PIVOT: the same collision, hit live by pivot-create's own
    ' pareto.txt surface text ("Create a pivot table from ... called
    ' ...") - "table" arrives where this handler's Create-declaration
    ' shape expects "called", same mismatch class as button above.
    Dim d6p As String
    On Error Resume Next
    EnglishStepTracking False
    EnglishToVla "Create a pivot table from A1:C10 at F1 called SalesPivot."
    EnglishStepTracking True
    If Err.Number <> 0 Then d6p = Err.Description
    On Error GoTo 0
    Report "in.7: 'Create a pivot table ...' redirects to 'Make a pivot table ...'", _
           InStr(d6p, "isn't created with 'Create") > 0 And InStr(d6p, "Make a pivot table") > 0, _
           "expected the pivot-redirect refusal, got: '" & d6p & "'"

    ' Owner-found live gap, the second half of the same story: 'When
    ' Clicky is clicked:' (forgotten quotes around the button name)
    ' does not refuse at all - AtButtonClickEvent's own 5-token
    ' lookahead requires a QUOTED name, misses on the bare word, and
    ' the sentence silently falls through to the generic 'When <value>
    ' is <case>:' choices form instead, emitting a real
    ' "Select Case clicky" against a variable that was never declared -
    ' an untrappable VBA "Variable not defined" compile error, caught
    ' live. ParseStmt's own "when" case now redirects before that
    ' happens.
    Dim d6d As String
    On Error Resume Next
    EnglishStepTracking False
    EnglishToVla "When Clicky is clicked:" & vbCrLf & "Show ""Clicky clicked.""."
    EnglishStepTracking True
    If Err.Number <> 0 Then d6d = Err.Description
    On Error GoTo 0
    Report "in.7: 'When Clicky is clicked:' (unquoted) redirects instead of compiling a phantom variable", _
           InStr(d6d, "needs quotes") > 0 And InStr(d6d, """clicky""") > 0, _
           "expected the unquoted-click-name redirect, got: '" & d6d & "'"

    ' LE.2 follow-up, owner-found live gap: the other half of the same
    ' story - 'When "Clicky" is clocked:' (QUOTED name, but "clicked"
    ' itself misspelled). AtButtonClickEvent's exact 4-token shape
    ' misses on word 3 this time, and the sentence again falls through
    ' to the generic choices form: a literal string scrutinee (always
    ' the same case, never sensible on its own) paired with a bare,
    ' undeclared case value - the same untrappable VBA "Variable not
    ' defined" compile error, just from the other missing word.
    Dim d6e As String
    On Error Resume Next
    EnglishStepTracking False
    EnglishToVla "When ""Clicky"" is clocked:" & vbCrLf & "Show ""Clicky clicked.""."
    EnglishStepTracking True
    If Err.Number <> 0 Then d6e = Err.Description
    On Error GoTo 0
    Report "in.7: 'When ""Clicky"" is clocked:' (misspelled) redirects instead of compiling a phantom variable", _
           InStr(d6e, "misspelled") > 0 And InStr(d6e, "clocked") > 0, _
           "expected the misspelled-clicked redirect, got: '" & d6e & "'"

    ' MakeVlaButton: the one genuinely new piece of Excel object-model
    ' code this half adds. "range" resolves bare against ActiveSheet
    ' (EvalDynamicHead's own documented shape, unrelated to hostWb), so
    ' wbA must be the active workbook for its cell A1 to be where the
    ' button actually lands - VlaTimeIt's own "aim by activating"
    ' discipline, not a new rule invented for this test.
    wbA.Activate
    Dim d7 As String
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(sub main () (make-button ""Test Button"" (range ""a1"")))", wbA
    If Err.Number <> 0 Then d7 = Err.Description
    On Error GoTo 0
    If Len(d7) > 0 Then
        Report "in.7: make-button draws a real Form Control button", False, d7
    Else
        Dim btn As Button
        Set btn = Nothing
        On Error Resume Next
        Set btn = wbA.ActiveSheet.Buttons("Test Button")
        On Error GoTo 0
        If btn Is Nothing Then
            Report "in.7: make-button draws a real Form Control button", False, _
                   "no Button named 'Test Button' was found on wbA's active sheet"
        Else
            Report "in.7: make-button draws a real Form Control button", _
                   btn.Caption = "Test Button" And InStr(btn.OnAction, "VlaButtonClickDispatch") > 0, _
                   "caption='" & btn.Caption & "' onaction='" & btn.OnAction & "'"
        End If
    End If

    Application.DisplayAlerts = False
    wbA.Close SaveChanges:=False
    wbB.Close SaveChanges:=False
    Application.DisplayAlerts = True
    priorWb.Activate
End Sub

' ---------------------------------------------------------------------
'  IN.7 (button-click half), compiled parity: EmitStmt's "make-button"
'  case and EmitProc's narrowed colon-guard, proven from VlaTranspile's
'  own emitted VBA TEXT - unlike TestInterpreterButtonClickEvent just
'  above, none of this needs a live workbook (VlaTranspile is a pure
'  text transform), so it stays a text-shape check: caption ->
'  'on:click:' & ClickHandlerSlug wiring, a decorative button with no
'  matching handler leaving OnAction unset instead of referencing a
'  Sub that was never declared, a punctuated caption's slug folding
'  end to end, the shared helper Sub appearing only when make-button
'  was actually used, and 'When the sheet changes:' still refusing
'  Compile now that click-handler names no longer do - the one
'  regression the narrowed guard could most easily have introduced.
' ---------------------------------------------------------------------
Private Sub TestCompiledButtonClickParity()
    ' Local source-text variables are named "vlaSrc*", never "vla" -
    ' VBA is case-insensitive, and a local var named "vla" silently
    ' SHADOWS the "VLA" module itself: "VLA.VlaTranspile(...)" inside
    ' such a scope resolves "VLA" to the local STRING variable, not
    ' the module, and fails to compile with "Invalid qualifier" (an
    ' owner-found live compile error on this test's own first pass -
    ' local scope wins over module scope for a case-insensitive name).
    ' "Make a button ... at cell ...:" is a english.vla PHRASEBOOK
    ' macro, not core grammar (unlike "Set"/"Show"/"When ... is
    ' clicked:", all built in) - EnglishToVla only understands it once
    ' the real vocab file is loaded, exactly like VerifyReportInterpreter's
    ' own vocabPath/EnglishLoadVocabulary pair above. Nothing later in
    ' this suite depends on staying at the built-in-only 11 phrases (no
    ' test asserts a phrase count), so this is left loaded rather than
    ' reset back afterward.
    Dim vocabPath As String
    vocabPath = VLA_Tests.FindDevFile("english.vla")
    EnglishResetGrammar
    EnglishLoadVocabulary vocabPath

    Dim d As String, vlaSrc As String, vba As String
    On Error Resume Next
    EnglishStepTracking False
    vlaSrc = EnglishToVla("When ""Go"" is clicked:" & vbCrLf & "Show ""hi""." & vbCrLf & vbCrLf & _
                        "Make a button ""Go"" at cell a1.")
    EnglishStepTracking True
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.7 (compiled): 'When ""Go"" is clicked:' + make-button translates", False, d
    Else
        Dim d1 As String
        On Error Resume Next
        Err.Clear
        vba = VLA.VlaTranspile(vlaSrc)
        If Err.Number <> 0 Then d1 = Err.Description
        On Error GoTo 0
        If Len(d1) > 0 Then
            Report "in.7 (compiled): a matched caption compiles clean", False, d1
        Else
            Report "in.7 (compiled): a matched caption compiles clean", _
                   InStr(vba, "Sub on_click_Go(") > 0 And _
                   InStr(vba, "Call VlaCompiledMakeButton(""Go"", range(") > 0 And _
                   InStr(vba, ", ""on_click_Go"")") > 0 And _
                   InStr(vba, "Private Sub VlaCompiledMakeButton(") > 0, _
                   "compiled VBA: " & vba
        End If
    End If

    Dim d2 As String, vlaSrc2 As String, vba2 As String
    On Error Resume Next
    EnglishStepTracking False
    vlaSrc2 = EnglishToVla("Make a button ""Solo"" at cell b2.")
    EnglishStepTracking True
    If Err.Number <> 0 Then d2 = Err.Description
    On Error GoTo 0
    If Len(d2) > 0 Then
        Report "in.7 (compiled): an unhandled caption still compiles, OnAction unset", False, d2
    Else
        Dim d3 As String
        On Error Resume Next
        Err.Clear
        vba2 = VLA.VlaTranspile(vlaSrc2)
        If Err.Number <> 0 Then d3 = Err.Description
        On Error GoTo 0
        If Len(d3) > 0 Then
            Report "in.7 (compiled): an unhandled caption still compiles, OnAction unset", False, d3
        Else
            Report "in.7 (compiled): an unhandled caption still compiles, OnAction unset", _
                   InStr(vba2, "Call VlaCompiledMakeButton(""Solo"", range(") > 0 And _
                   InStr(vba2, ", """")") > 0, _
                   "compiled VBA: " & vba2
        End If
    End If

    Dim d4 As String, vlaSrc4 As String, vba4 As String
    On Error Resume Next
    EnglishStepTracking False
    vlaSrc4 = EnglishToVla("When ""Recalculate Totals!"" is clicked:" & vbCrLf & "Show ""hi""." & vbCrLf & vbCrLf & _
                         "Make a button ""Recalculate Totals!"" at cell c3.")
    EnglishStepTracking True
    If Err.Number <> 0 Then d4 = Err.Description
    On Error GoTo 0
    If Len(d4) > 0 Then
        Report "in.7 (compiled): a punctuated caption's slug wires through", False, d4
    Else
        Dim d5 As String
        On Error Resume Next
        Err.Clear
        vba4 = VLA.VlaTranspile(vlaSrc4)
        If Err.Number <> 0 Then d5 = Err.Description
        On Error GoTo 0
        If Len(d5) > 0 Then
            Report "in.7 (compiled): a punctuated caption's slug wires through", False, d5
        Else
            Report "in.7 (compiled): a punctuated caption's slug wires through", _
                   InStr(vba4, "Sub on_click_Recalculate_Totals_(") > 0 And _
                   InStr(vba4, """on_click_Recalculate_Totals_""") > 0, _
                   "compiled VBA: " & vba4
        End If
    End If

    Dim d6 As String, vlaSrc6 As String, vba6 As String
    On Error Resume Next
    Err.Clear
    vlaSrc6 = EnglishToVla("Show ""no buttons here"".")
    vba6 = VLA.VlaTranspile(vlaSrc6)
    If Err.Number <> 0 Then d6 = Err.Description
    On Error GoTo 0
    If Len(d6) > 0 Then
        Report "in.7 (compiled): the make-button helper is not emitted when unused", False, d6
    Else
        Report "in.7 (compiled): the make-button helper is not emitted when unused", _
               InStr(vba6, "VlaCompiledMakeButton") = 0, "compiled VBA: " & vba6
    End If

    Dim vlaSrc7 As String
    On Error Resume Next
    EnglishStepTracking False
    vlaSrc7 = EnglishToVla("When the sheet changes:" & vbCrLf & "Show ""hi"".")
    EnglishStepTracking True
    On Error GoTo 0
    Dim errNum8 As Long, d8 As String
    On Error Resume Next
    Err.Clear
    VLA.VlaTranspile vlaSrc7
    errNum8 = Err.Number
    d8 = Err.Description
    On Error GoTo 0
    Report "in.7 (compiled): 'When the sheet changes:' still refuses Compile", _
           errNum8 = VLA.VLA_ERR_INTERPRETER_ONLY, _
           "expected the interpreter-only refusal (" & VLA.VLA_ERR_INTERPRETER_ONLY & "), got err " & errNum8 & ": '" & d8 & "'"
End Sub

' ---------------------------------------------------------------------
'  IN.4 (part two, walking skeleton): proves the export MECHANISM -
'  SaveCopyAs a real file, reopen it, inject the runtime and a compiled
'  module into THAT copy, run it, read the result back from the copy's
'  own cells. What this does NOT prove, and cannot from inside a
'  running VBA host: that the exported file runs with the add-in
'  actually CLOSED - this test's own host workbook is still open and
'  on the call stack the whole time, so a bug where the injected code
'  accidentally still reached back into this project's own modules
'  (rather than its own injected Frazaro_EN_Runtime copy) would not be
'  caught here. That claim needs the manual check
'  EnglishIdeExportSkeleton's own confirmation message asks for. Raw
'  VLA, no macro dependency (vlaensuresheet is a bare runtime helper;
'  "(. (worksheets ...) activate)" is activate-sheet's own macro body,
'  written directly rather than depending on english.vla being
'  loaded into a fresh compile's macro table) - same discipline as
'  every other hand-built pin in this file.
' ---------------------------------------------------------------------
Private Sub TestExportSkeleton()
    Dim exportPath As String
    exportPath = Environ$("TEMP") & Application.PathSeparator & "VlaExportSkeletonTest.xlsm"
    On Error Resume Next
    If Len(Dir$(exportPath)) > 0 Then Kill exportPath
    On Error GoTo 0

    Dim d As String
    Dim copyWb As Workbook
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.SaveCopyAs exportPath
    Application.DisplayAlerts = True
    If Err.Number <> 0 Then d = "SaveCopyAs: " & Err.Description
    On Error GoTo 0

    If Len(d) = 0 Then
        On Error Resume Next
        Set copyWb = Workbooks.Open(exportPath)
        If Err.Number <> 0 Then d = "reopen: " & Err.Description
        On Error GoTo 0
    End If

    If Len(d) = 0 Then
        On Error Resume Next
        VlaInjectRuntime copyWb
        ' VBA has no loose top-level executable statements - the body
        ' needs a real (sub main () ...) wrapper (English's own
        ' translation always supplies one; this raw VLA has to do it
        ' by hand), with each statement as its own trailing element,
        ' not a single (begin ...) bundle - EmitProc's own body-forms
        ' shape, matching (sub NAME (params) stmt stmt stmt...).
        VLA.VlaCompileToModule _
            "(sub main () " & _
            "(vlaensuresheet ""VlaExportSkeletonTest"") " & _
            "(. (worksheets ""VlaExportSkeletonTest"") activate) " & _
            "(set! (range ""A1"") 4242))", _
            "VlaExportSkeletonMod", copyWb
        If Err.Number <> 0 Then d = "inject/compile: " & Err.Description
        On Error GoTo 0
    End If

    Dim gotVal As Variant
    If Len(d) = 0 Then
        On Error Resume Next
        Application.Run "'" & copyWb.Name & "'!VlaExportSkeletonMod.main"
        If Err.Number <> 0 Then
            d = "run: " & Err.Description
        Else
            gotVal = copyWb.Worksheets("VlaExportSkeletonTest").Range("A1").Value
        End If
        On Error GoTo 0
    End If

    If Len(d) > 0 Then
        Report "in.4: exported copy compiles and runs from its own injected runtime", False, d
    Else
        Report "in.4: exported copy compiles and runs from its own injected runtime", _
               gotVal = 4242, "got '" & gotVal & "', wanted 4242"
    End If

    On Error Resume Next
    If Not copyWb Is Nothing Then copyWb.Close SaveChanges:=False
    If Len(Dir$(exportPath)) > 0 Then Kill exportPath
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
'  IN2.3: for-each over a real Range, live - matching how the corpus
'  actually uses it ("Remember range B2:B4 as results. For each r in
'  results, log r." - the range IS the list; there is no separate
'  Collection construction step). A pure pin would need
'  VLA_Runtime.VlaDictNew() reached through Application.Run with an
'  OBJECT return, round-tripped as an argument to a second such call
'  (VlaDictSet) - a real gap (this interpreter has no (new Collection)
'  support at all, a separate, pre-existing hole IN2.3 does not touch)
'  that this pin sidesteps entirely by testing for-each the way it is
'  actually written today, over an already-proven place helper
'  ((range addr), IN2.0) instead. AS.6-guarded, same discipline as
'  TestInterpreterObjectDispatch just above.
' ---------------------------------------------------------------------
Private Sub TestInterpreterForEach()
    Dim prior As Worksheet
    Set prior = ActiveSheet
    VlaEnsureSheet "VlaInterpForEachSheet"
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets("VlaInterpForEachSheet")
    ws.Activate
    ws.Range("A1").Value = 10
    ws.Range("A2").Value = 20
    ws.Range("A3").Value = 30

    Dim d As String
    Dim frame As Object
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin (dim total Double) (set! total 0)" & _
        " (for-each (c (range ""A1:A3""))" & _
        "   (set! total (+ total (. c value)))))")
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0

    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    prior.Activate

    If Len(d) > 0 Then
        Report "in2.3: for-each over a real range", False, d
        Exit Sub
    End If
    CheckV "in2.3: for-each over a real range sums each cell's value", _
           VLA_Runtime.VlaDictGet(frame, "total"), 60
End Sub

' ---------------------------------------------------------------------
'  IN2.5: named-argument dispatch, live - four of the eleven real
'  named-arg calls (VLA_Interpreter.bas's own IN2.5 header note has the
'  full census and reasoning), a representative sample rather than
'  exhaustive coverage of all eleven: a Worksheet receiver (protect/
'  unprotect, paired), a Range receiver with a Range-valued keyword
'  argument (copy :destination), and a Range receiver with two
'  keyword arguments including an Excel enum constant
'  (removeduplicates :columns :header). close/printout/
'  exportasfixedformat are deliberately NOT exercised here, for the
'  same reason msgbox/inputbox never are - closing the workbook,
'  opening a print preview, or writing a file mid-VlaSelfTest would
'  disrupt or hang the run, not just this one check. sort is
'  implemented (matches Range.Sort's real signature) but not pinned
'  either, purely for scope - four representative checks was judged
'  enough to trust the mechanism, the same "a few checks, not
'  exhaustive" precedent this session's other new pins already set.
'  A separate, pre-existing gap found while writing this, not
'  introduced by it: Excel's named enum constants (xlYes, xlAscending,
'  ...) are not resolved anywhere in the interpreter - EvalExpr's atom
'  fallback just does a frame lookup, and nothing binds these names
'  specially the way ResolveGlobalReceiver does for application/
'  activesheet/etc. Only the EMITTER's generated VBA resolves them,
'  at compile time, against the Excel type library. So this test uses
'  their literal numeric values (xlNo=2 for Header, matching what
'  removeduplicates actually needs here) rather than the symbolic
'  names english.vla's own macros write - named remainder, not
'  hidden, same as with/on-error/goto/label/exit-sub/exit-function.
' ---------------------------------------------------------------------
Private Sub TestInterpreterNamedArgs()
    Dim prior As Worksheet
    Set prior = ActiveSheet
    VlaEnsureSheet "VlaNamedArgSheet"
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets("VlaNamedArgSheet")
    ws.Activate

    Dim d As String

    ' protect/unprotect - Worksheet, via (worksheets "...") since a
    ' bare 'activesheet' receiver does not resolve through EvalExpr's
    ' atom path today (ResolveGlobalReceiver only fires for a DOTTED
    ' HEAD like activesheet.name, not a bare receiver expression - a
    ' separate, pre-existing gap this item does not touch either).
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret _
        "(begin (. (worksheets ""VlaNamedArgSheet"") protect :password ""pw123""))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in2.5: protect with a named password", False, d
    Else
        CheckV "in2.5: protect with a named password", ws.ProtectContents, True
    End If

    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret _
        "(begin (. (worksheets ""VlaNamedArgSheet"") unprotect :password ""pw123""))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in2.5: unprotect with a named password", False, d
    Else
        CheckV "in2.5: unprotect with a named password", ws.ProtectContents, False
    End If

    ' copy :destination - Range, a Range-VALUED keyword argument, not
    ' just a scalar.
    ws.Range("A1").Value = "hello"
    ws.Range("B1").ClearContents
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret _
        "(begin (. (range ""A1"") copy :destination (range ""B1"")))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in2.5: copy with a named, range-valued destination", False, d
    Else
        CheckV "in2.5: copy with a named, range-valued destination", ws.Range("B1").Value, "hello"
    End If

    ' removeduplicates :columns :header - Range, two keyword arguments,
    ' one an Excel enum constant (xlNo = 2, no header row here).
    ws.Range("D1").Value = 1
    ws.Range("D2").Value = 2
    ws.Range("D3").Value = 2
    ws.Range("D4").Value = 3
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret _
        "(begin (. (range ""D1:D4"") removeduplicates :columns 1 :header 2))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in2.5: removeduplicates with named columns/header", False, d
    Else
        Report "in2.5: removeduplicates with named columns/header collapses the duplicate row", _
               ws.Range("D1").Value = 1 And ws.Range("D2").Value = 2 And ws.Range("D3").Value = 3, _
               "D1=" & ws.Range("D1").Value & " D2=" & ws.Range("D2").Value & " D3=" & ws.Range("D3").Value
    End If

    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    prior.Activate
End Sub

' U.26: the marks column shows a refusal whole. The control first: Excel
' itself hides a leading apostrophe written as a cell's value, which is
' the reason for the fix. Then the same words through VlaIdeCellText show
' with it, and words that look like a formula show as text.
Private Sub TestU26MarkShowsQuote()
    Dim prior As Worksheet
    Set prior = ActiveSheet
    VlaEnsureSheet "VlaU26Sheet"
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets("VlaU26Sheet")
    Dim said As String
    said = "'a2' is shaped like a cell"
    ws.Range("A1").Value = said
    Report "u.26 control: Excel hides a leading apostrophe written as a value", _
           CStr(ws.Range("A1").Text) = Mid$(said, 2), "A1 shows [" & CStr(ws.Range("A1").Text) & "]"
    ws.Range("A2").Value = VLA_IDE.VlaIdeCellText(said)
    CheckV "u.26: through VlaIdeCellText the refusal shows whole", CStr(ws.Range("A2").Text), said
    ws.Range("A3").Value = VLA_IDE.VlaIdeCellText("=1+1")
    CheckV "u.26: text that looks like a formula shows as text", CStr(ws.Range("A3").Text), "=1+1"
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    prior.Activate
End Sub

' LX.14 (call 2): the note Check writes on a row whose program's own word
' masks a phrasebook's - its words whole, in yellow where an error is red.
' Check's own wiring (the note on the definition's row) is reached only by
' clicking Check: a live test.
Private Sub TestLx14MarkNote()
    Dim prior As Worksheet
    Set prior = ActiveSheet
    VlaEnsureSheet "VlaLx14Sheet"
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets("VlaLx14Sheet")
    Dim said As String
    said = "OK. In this program, 'sum of ...' means its own sum, not the phrasebook's (english.vla)."
    VLA_IDE.VlaIdeMarkNote ws, 3, said
    CheckV "lx.14: a note shows whole in the marks column", CStr(ws.Cells(3, 3).Text), said
    CheckV "lx.14: in yellow, where an error is red", ws.Cells(3, 3).Interior.Color, RGB(255, 242, 204)
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    prior.Activate
End Sub

' U.29: VLA_IDE's record and give-back, on Excel itself - each setting a
' Run borrows, changed after the record and given back as it was found.
' The Run procedures that call them are reached only by clicking Run, so
' the handoff's live tests witness those. The suite's own settings are
' recorded first and given back last, whatever happens between.
Private Sub TestU29GivesBackExcel()
    Dim prior As Worksheet
    Set prior = ActiveSheet
    Dim suite As VlaExcelSettings
    VLA_IDE.VlaIdeRecordExcel suite
    Dim st As VlaExcelSettings
    Dim d As String
    On Error GoTo failed

    ' Calculation, found automatic and turned manual: back to automatic.
    Application.Calculation = xlCalculationAutomatic
    VLA_IDE.VlaIdeRecordExcel st
    Application.Calculation = xlCalculationManual
    VLA_IDE.VlaIdeGiveBackExcel st
    CheckV "u.29: calculation turned off during a run comes back automatic", _
           Application.Calculation, xlCalculationAutomatic

    ' Found manual and turned automatic: back to manual - the mode the run
    ' found, not Excel's default.
    Application.Calculation = xlCalculationManual
    VLA_IDE.VlaIdeRecordExcel st
    Application.Calculation = xlCalculationAutomatic
    VLA_IDE.VlaIdeGiveBackExcel st
    CheckV "u.29: a person's own manual calculation comes back manual, not Excel's default", _
           Application.Calculation, xlCalculationManual
    Application.Calculation = xlCalculationAutomatic

    ' The status bar, idle when the run began: a program's words go.
    Application.StatusBar = False
    VLA_IDE.VlaIdeRecordExcel st
    Application.StatusBar = "u.29 working"
    VLA_IDE.VlaIdeGiveBackExcel st
    CheckV "u.29: words a run put in the status bar go when it ends", _
           VLA_Identity.Fold(CStr(Application.StatusBar)), "false"

    ' Holding words when the run began (another add-in's): they come back.
    Application.StatusBar = "u.29 before"
    VLA_IDE.VlaIdeRecordExcel st
    Application.StatusBar = "u.29 working"
    VLA_IDE.VlaIdeGiveBackExcel st
    CheckV "u.29: words the status bar held before the run come back", _
           CStr(Application.StatusBar), "u.29 before"
    Application.StatusBar = False

    ' Events, alerts and screen updating, each on when the run began and
    ' turned off during it: each comes back on.
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    VLA_IDE.VlaIdeRecordExcel st
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    VLA_IDE.VlaIdeGiveBackExcel st
    CheckV "u.29: events turned off during a run come back on", Application.EnableEvents, True
    CheckV "u.29: alerts turned off during a run come back on", Application.DisplayAlerts, True
    CheckV "u.29: screen updating turned off during a run comes back on", Application.ScreenUpdating, True

    ' Cut or copy mode, off when the run began: a copy the run left is
    ' cancelled, so the next Enter cannot paste it.
    VlaEnsureSheet "VlaU29Sheet"
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets("VlaU29Sheet")
    ws.Range("A1").Value = "copied"
    Application.CutCopyMode = False
    VLA_IDE.VlaIdeRecordExcel st
    ws.Range("A1").Copy
    Report "u.29 control: a copy leaves cut or copy mode on", Application.CutCopyMode <> 0, _
           "CutCopyMode is " & CStr(Application.CutCopyMode)
    VLA_IDE.VlaIdeGiveBackExcel st
    Report "u.29: a copy a run left is cancelled when it ends", Application.CutCopyMode = 0, _
           "CutCopyMode is " & CStr(Application.CutCopyMode)
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True

    VLA_IDE.VlaIdeGiveBackExcel suite
    prior.Activate
    Exit Sub
failed:
    d = Err.Description
    On Error Resume Next
    VLA_IDE.VlaIdeGiveBackExcel suite
    prior.Activate
    On Error GoTo 0
    Report "u.29: the record and give-back ran without raising", False, d
End Sub

' G-FORMULA slice 3: the interpreter's one new member, calculate, on a
' real sheet and on Excel itself, beside the calculation setting the
' sentences turn off and on - the VLA each sentence's macro expands to. A
' formula whose input changes while calculation is manual keeps its old
' value until something recalculates it: this sheet, every open workbook,
' or turning automatic calculation back on, which recalculates at once.
' Calculation is Excel's, so the suite's own settings are given back at
' the end with U.29's helpers.
Private Sub TestGFormulaCalculation()
    Dim prior As Worksheet
    Set prior = ActiveSheet
    Dim suite As VlaExcelSettings
    VLA_IDE.VlaIdeRecordExcel suite
    VlaEnsureSheet "VlaGCalcSheet"
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets("VlaGCalcSheet")
    ws.Activate
    Application.Calculation = xlCalculationAutomatic
    ws.Range("A1").Value = 2
    ws.Range("B1").Formula = "=A1*10"
    Dim d As String

    ' "Turn off automatic calculation."
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! application.calculation xlcalculationmanual))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "g-formula 3: application.calculation set to manual under Interpret", False, d
    Else
        CheckV "g-formula 3: application.calculation set to manual under Interpret", _
               Application.Calculation, xlCalculationManual
    End If
    ws.Range("A1").Value = 3
    CheckV "g-formula 3 control: under manual calculation a formula keeps its old value", _
           ws.Range("B1").Value, 20

    ' "Recalculate this sheet."
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (. activesheet calculate))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "g-formula 3: (. activesheet calculate)", False, d
    Else
        CheckV "g-formula 3: (. activesheet calculate) recalculates this sheet", ws.Range("B1").Value, 30
    End If

    ' "Recalculate all open workbooks."
    ws.Range("A1").Value = 4
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (. application calculate))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "g-formula 3: (. application calculate)", False, d
    Else
        CheckV "g-formula 3: (. application calculate) recalculates every open workbook", _
               ws.Range("B1").Value, 40
    End If

    ' "Turn on automatic calculation." - Excel recalculates at once.
    ws.Range("A1").Value = 5
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (set! application.calculation xlcalculationautomatic))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "g-formula 3: application.calculation set to automatic under Interpret", False, d
    Else
        CheckV "g-formula 3: turning automatic calculation on recalculates at once", ws.Range("B1").Value, 50
    End If

    ' calculate takes no argument. Given one, it is refused by name, as
    ' every member outside the reviewed list is (SEC.1).
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (. application calculate 1))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "g-formula 3: calculate given an argument is refused by name", _
           InStr(1, d, "calculate", vbTextCompare) > 0, "got: " & d

    VLA_IDE.VlaIdeGiveBackExcel suite
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    prior.Activate
End Sub

' ---------------------------------------------------------------------
'  VerifyReport: the machine-checked end state of instructions.txt.
' ---------------------------------------------------------------------
Public Function VerifyReport() As Boolean
    VLA_Provenance.VlaClosedToCells "VerifyReport"
    mPass = 0
    mFail = 0
    Set mFailedNames = New Collection
    Debug.Print "===== VERIFY REPORT (instructions.txt end state) ====="
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets("Output")
    On Error GoTo 0
    If ws Is Nothing Then
        Report "emitter: Output sheet exists", False, "no Output sheet - Run the program first"
        Debug.Print "===== VERIFY: " & mPass & " passed, " & mFail & " failed ====="
        VerifyReport = False
        Exit Function
    End If
    ' VerifyReports stale-read fix (VLA_Runtime's own VlaStampRunProvenance
    ' header note has the full incident): this function has never run its
    ' own compile+Run - it only ever reads whatever is CURRENTLY on the
    ' Output/GStruct sheets, which VerifyReportInterpreter's own live run
    ' (or a manually-run Interpret and Trace) silently overwrites with
    ' INTERPRETER output. A whole debugging session was lost to reports
    ' that looked like real per-rule bugs but were actually just reading
    ' the wrong backend's leftover state, mislabeled "emitter." Refuse
    ' loudly instead of guessing which backend actually wrote this sheet.
    On Error Resume Next
    Dim provenance As String
    provenance = VLA_Runtime.VlaReadRunProvenance()
    On Error GoTo 0
    If provenance <> "emitter" Then
        Report "emitter: Output sheet was produced by a real Compile-and-Trace Run", False, _
               "last write was tagged '" & provenance & "' (empty means untagged/older workbook) - " & _
               "run Compile and Trace now, THEN call VerifyReport/VerifyReports with nothing else run in between"
        Debug.Print "===== VERIFY: " & mPass & " passed, " & mFail & " failed ====="
        VerifyReport = False
        Exit Function
    End If

    VerifyReportChecks ws
    Debug.Print "===== VERIFY: " & mPass & " passed, " & mFail & " failed ====="
    VerifyReport = (mFail = 0)
End Function

' IN.3: VerifyReport's own cell-by-cell checks, factored out unchanged so
' VerifyReportInterpreter (below) - the interpreter-side counterpart this
' item's own text always meant to build ("instructions.txt produces identical
' Output sheets under both backends") - can run the exact same checks
' against the exact same expected values, IN3.2's own two-sided precedent
' extended from four hand-picked statement forms to the whole corpus:
' each backend independently against a hand-computed expected value is
' what proves agreement, not a direct A-vs-B cell diff. mPass/mFail reset
' is the CALLER's job (both entry points already did this before the
' split), not this function's, so a caller could in principle chain
' checks across more than one sheet in one running total - not used that
' way today, but no reason to foreclose it for a `~one-line` cost.
Private Sub VerifyReportChecks(ws As Worksheet)
    CheckV "B2", ws.Range("B2").Value, 15
    CheckV "B3 (formula result)", ws.Range("B3").Value, 30
    CheckV "B4", ws.Range("B4").Value, 45
    CheckV "C4 text", ws.Range("C4").Value, "PASS"
    Report "C4 bold", ws.Range("C4").Font.Bold = True, "not bold"
    Report "C4 yellow", ws.Range("C4").Interior.Color = vbYellow, "wrong fill"
    CheckV "E1", ws.Range("E1").Value, 10
    CheckV "E2", ws.Range("E2").Value, 20
    CheckV "E3", ws.Range("E3").Value, 30
    CheckV "F1", ws.Range("F1").Value, "ok"
    ' IN.17: this cannot see the contains test. The step-2 stripe loop
    ' (G-ROWLOOP) bolds F1 as well, so F1 was bold under Interpret while
    ' contains never held there. GText's L17 to L22 check the conditions.
    Report "F1 bold (contains-test hit)", ws.Range("F1").Font.Bold = True, "not bold"
    CheckV "F2", ws.Range("F2").Value, "beta"
    Report "F2 not bold (contains-test miss)", ws.Range("F2").Font.Bold = False, "bolded wrongly"

    CheckV "A1 title", ws.Range("A1").Value, "Test Report"
    Report "A1 bold", ws.Range("A1").Font.Bold = True, "not bold"
    CheckV "A1 size", ws.Range("A1").Font.Size, 14
    Report "A1 hot-pink (Define alias + BGR)", ws.Range("A1").Font.Color = RGB(255, 105, 180), _
           "got " & ws.Range("A1").Font.Color
    Report "A1 centered", ws.Range("A1").HorizontalAlignment = xlCenter, "not centered"
    ' Column D: an explicit width the program never autofits away.
    ' (The original probe set column A, which Tidy-up's "Fit column
    ' A." then overrode - VerifyReport's first catch, on its first
    ' run: a set-then-autofit contradiction eyeballing never saw.)
    CheckV "column D width", ws.Columns(4).ColumnWidth, 24
    Report "A6 hot-pink", ws.Range("A6").Font.Color = RGB(255, 105, 180), "wrong color"
    Report "A6 nonempty", Len(Trim$(CStr(ws.Range("A6").Value))) > 0, "empty"

    ' The H probes: values the program computes and writes for us.
    CheckV "H1 grand (sum)", ws.Range("H1").Value, 45
    CheckV "H2 biggest (largest of)", ws.Range("H2").Value, 45
    Report "H3 rounded 3.14", Abs(ws.Range("H3").Value - 3.14) < 0.0001, "got " & ws.Range("H3").Value
    CheckV "H4 thousands 1500", ws.Range("H4").Value, 1500
    CheckV "H5 stopped at 3", ws.Range("H5").Value, 3
    CheckV "H6 last filled F row", ws.Range("H6").Value, 2
    CheckV "H7 list count (B1)", ws.Range("H7").Value, 2
    CheckV "H8 chain verdict (B2)", ws.Range("H8").Value, "solid"
    CheckV "H9 when-chain label (B2)", ws.Range("H9").Value, "warm"
    CheckV "H10 repeat-until passes (B2)", ws.Range("H10").Value, 3
    CheckV "H11 try rescued (B3)", ws.Range("H11").Value, "rescued"
    CheckV "H12 try success path (B3)", ws.Range("H12").Value, 7
    CheckV "H13 tax of 100 (B4)", ws.Range("H13").Value, 8
    CheckV "H14 condition used tax (B4)", ws.Range("H14").Value, "big"
    CheckV "H15 column-number prim (B5)", ws.Range("H15").Value, "yes"
    CheckV "H16 sheet-qualified bang (B5.2)", ws.Range("H16").Value, "bang"
    CheckV "H17 value-in synonym (B5.2)", ws.Range("H17").Value, "ok"
    CheckV "H18 spaced-sheet roundtrip (B5.3)", ws.Range("H18").Value, "spaced"
    CheckV "H19 using both named args (B6)", ws.Range("H19").Value, 200
    CheckV "H20 using a default (B6)", ws.Range("H20").Value, 30
    CheckV "H21 grow/increase-share chain (B7.4)", ws.Range("H21").Value, 165
    CheckV "H22 item n of a list (B7)", ws.Range("H22").Value, 400
    CheckV "H23 doubled quotes in text (B7)", ws.Range("H23").Value, "He said ""ok"""
    CheckV "H24 nullary value action with percent (B7.2)", ws.Range("H24").Value, 0.2
    CheckV "H25 raw VLA row wrote its probe (L0)", ws.Range("H25").Value, "vla-row"
    ' V3: keyed memory end-to-end - replace keeps the value fresh and
    ' the key's first spelling, keys are case-insensitive, walks are
    ' insertion-ordered, and reads compose in arithmetic and
    ' conditions.
    CheckV "H26 lookup read after replace + case-insensitive key (V3)", ws.Range("H26").Value, 120
    CheckV "H27 key count stays 2 after replace (V3)", ws.Range("H27").Value, 2
    CheckV "H28 keys walk in first-stored spelling and order (V3)", ws.Range("H28").Value, "ax-7bx-2"
    CheckV "H29 keyed reads chain in arithmetic (V3)", ws.Range("H29").Value, 370
    CheckV "H30 keyed read decides a condition (V3)", ws.Range("H30").Value, "steep"
    CheckV "H31 pair walk filters by value, collects keys (V3.1)", ws.Range("H31").Value, "bx-2"

    ' G-TABLES: real ListObject state, not just "the script didn't
    ' crash" - style compared case-insensitively (StrComp vbTextCompare)
    ' since English text slots lowercase in transit and it's untested
    ' whether Excel's own TableStyle getter normalizes the case back out.
    Report "SalesTable exists", Not (ws.Range("J1").ListObject Is Nothing), "no ListObject at J1"
    If Not (ws.Range("J1").ListObject Is Nothing) Then
        Report "SalesTable style", StrComp(CStr(ws.Range("J1").ListObject.TableStyle), "TableStyleMedium9", vbTextCompare) = 0, _
               "got " & ws.Range("J1").ListObject.TableStyle
        Report "SalesTable totals shown", ws.Range("J1").ListObject.ShowTotals = True, "totals not shown"
    End If
    If Not (ws.Range("J5").ListObject Is Nothing) Then
        Report "QuietTable totals hidden after show-then-hide", ws.Range("J5").ListObject.ShowTotals = False, "totals still shown"
    End If
    Report "TempTable converted back to a plain range", ws.Range("J8").ListObject Is Nothing, "still a ListObject"

    ' G-TABLES: table-add-row/table-delete-row/table-column, real state -
    ' EditTable starts with 2 data rows (Bolt/5, Nut/8); add makes 3,
    ' delete row 1 (Bolt) removes the FIRST row specifically, not just
    ' the count, so Nut/8 shifts up and the added blank row lands last.
    If Not (ws.Range("J11").ListObject Is Nothing) Then
        Dim editTbl As ListObject
        Set editTbl = ws.Range("J11").ListObject
        Report "EditTable row count after add-then-delete nets to 2", editTbl.ListRows.Count = 2, _
               "got " & editTbl.ListRows.Count
        Report "EditTable row 1 is Nut (Bolt row was the one actually deleted)", _
               CStr(editTbl.DataBodyRange.Cells(1, 1).Value) = "Nut", _
               "got " & editTbl.DataBodyRange.Cells(1, 1).Value
        Report "EditTable row 1 Qty still 8 after the shift", editTbl.DataBodyRange.Cells(1, 2).Value = 8, _
               "got " & editTbl.DataBodyRange.Cells(1, 2).Value
        Report "EditTable row 2 is the blank row table-add-row appended", _
               Len(CStr(editTbl.DataBodyRange.Cells(2, 1).Value)) = 0, _
               "got " & editTbl.DataBodyRange.Cells(2, 1).Value
    Else
        Report "EditTable exists", False, "no ListObject at J11"
    End If

    ' G-PIVOT: real PivotTable state - PivotTables(name) raises rather
    ' than returning Nothing for a miss, unlike Range.ListObject above,
    ' so the lookup itself needs the guard.
    Dim pvt As PivotTable
    On Error Resume Next
    Set pvt = ws.PivotTables("SalesPivot")
    On Error GoTo 0
    Report "SalesPivot exists", Not (pvt Is Nothing), "no PivotTable named SalesPivot"

    ' G-PIVOT (rows/columns/filters): real field-ORIENTATION state, not
    ' just "the sentence didn't crash" - proves VlaPivotSetOrientation
    ' (VLA_Runtime.bas) actually moved the right fields to the right
    ' pivot areas. PivotFields(name) lookup is case-insensitive against
    ' the source header text (Excel's own object-model convention, the
    ' same one Worksheets(name)/Range(name) already rely on elsewhere
    ' in this file) - instructions.txt's own sentences pass the field
    ' names as bare, tokenizer-lowercased words ("region", not
    ' "Region"), so this is the live proof that assumption holds, not
    ' just a traced one.
    If Not pvt Is Nothing Then
        Report "SalesPivot: Region is a row field", pvt.PivotFields("Region").Orientation = xlRowField, _
               "got " & pvt.PivotFields("Region").Orientation
        Report "SalesPivot: Product is a row field", pvt.PivotFields("Product").Orientation = xlRowField, _
               "got " & pvt.PivotFields("Product").Orientation
        Report "SalesPivot: Segment is a column field", pvt.PivotFields("Segment").Orientation = xlColumnField, _
               "got " & pvt.PivotFields("Segment").Orientation
        Report "SalesPivot: Channel is a filter field", pvt.PivotFields("Channel").Orientation = xlPageField, _
               "got " & pvt.PivotFields("Channel").Orientation

        ' G-PIVOT (pivot-values-sum/-count/-avg): real per-field
        ' aggregation state - Revenue deliberately appears in TWO data
        ' fields (summed AND counted), the live proof that
        ' VlaPivotAddValues's own no-guard-against-re-adding decision
        ' (owner's own explicit call) is genuinely safe, not just
        ' untested. Checked by (SourceName, Function) pair, since
        ' SourceName alone can't distinguish Revenue's two entries.
        Dim wantSumRevenue As Boolean, wantCountRevenue As Boolean
        Dim wantCountUnits As Boolean, wantAvgUnits As Boolean
        Dim dfVal As PivotField
        For Each dfVal In pvt.DataFields
            If dfVal.SourceName = "Revenue" And dfVal.Function = xlSum Then wantSumRevenue = True
            If dfVal.SourceName = "Revenue" And dfVal.Function = xlCount Then wantCountRevenue = True
            If dfVal.SourceName = "Units" And dfVal.Function = xlCount Then wantCountUnits = True
            If dfVal.SourceName = "Units" And dfVal.Function = xlAverage Then wantAvgUnits = True
        Next
        Report "SalesPivot: values are Sum of Revenue, Count of Revenue, Count of Units, Average of Units", _
               pvt.DataFields.Count = 4 And wantSumRevenue And wantCountRevenue And wantCountUnits And wantAvgUnits, _
               "got " & pvt.DataFields.Count & " data field(s)"
    End If

    ' G-PIVOT (pivot-full): the composite sentence's own second,
    ' independent pivot - real row/column/data-field state, including
    ' the genuine three-item Oxford-comma row list (Region, Product,
    ' Channel) instructions.txt now proves against a real sentence, not
    ' just TestG6's synthetic one.
    Dim pvtFull As PivotTable
    On Error Resume Next
    Set pvtFull = ws.PivotTables("FullPivot")
    On Error GoTo 0
    Report "FullPivot exists (pivot-full's own composite sentence)", Not (pvtFull Is Nothing), "no PivotTable named FullPivot"
    If Not pvtFull Is Nothing Then
        Report "FullPivot: Region is a row field", pvtFull.PivotFields("Region").Orientation = xlRowField, _
               "got " & pvtFull.PivotFields("Region").Orientation
        Report "FullPivot: Product is a row field", pvtFull.PivotFields("Product").Orientation = xlRowField, _
               "got " & pvtFull.PivotFields("Product").Orientation
        Report "FullPivot: Channel is a row field (three-item Oxford-comma list, not just two)", _
               pvtFull.PivotFields("Channel").Orientation = xlRowField, _
               "got " & pvtFull.PivotFields("Channel").Orientation
        Report "FullPivot: Segment is a column field", pvtFull.PivotFields("Segment").Orientation = xlColumnField, _
               "got " & pvtFull.PivotFields("Segment").Orientation

        ' VlaPivotAddValues's own v1 cap: sum-only, checked by
        ' SourceName (the underlying field) rather than the
        ' auto-generated ".Name" caption ("Sum of Revenue"), which is
        ' rendering, not identity.
        Dim dataOk As Boolean, sawRevenue As Boolean, sawUnits As Boolean
        dataOk = (pvtFull.DataFields.Count = 2)
        If dataOk Then
            Dim df As PivotField
            For Each df In pvtFull.DataFields
                If df.SourceName = "Revenue" Then
                    sawRevenue = True
                    If df.Function <> xlSum Then dataOk = False
                ElseIf df.SourceName = "Units" Then
                    sawUnits = True
                    If df.Function <> xlSum Then dataOk = False
                End If
            Next
            dataOk = dataOk And sawRevenue And sawUnits
        End If
        Report "FullPivot: values are Revenue and Units, both summed (two-item list)", dataOk, _
               "got " & pvtFull.DataFields.Count & " data field(s)"

        ' G-PIVOT (pivot-collapse/pivot-expand): real ShowDetail state,
        ' checked per PIVOT ITEM, not per field - PivotField.ShowDetail
        ' itself raises 1004 under Compact Form (the default row layout
        ' CreatePivotTable leaves in place), the exact live crash
        ' VlaPivotSetShowDetail's own header note now documents; every
        ' PivotItem's own ShowDetail is what the real UI's "+"/"-"
        ' control actually drives, and reads reliably in any layout.
        ' SalesPivot's own Region field ends COLLAPSED (every item) - a
        ' real, distinguishing change from Excel's own True default, not
        ' just "the sentence didn't crash". FullPivot's own Product
        ' field is collapsed THEN expanded in instructions.txt, ending
        ' True - proves the round trip runs end to end, though (named
        ' honestly, not overclaimed) the final value alone can't by
        ' itself distinguish "collapsed then correctly reversed" from
        ' "never touched", a real limit of checking end-state rather
        ' than a trace.
        Dim piChk As PivotItem
        Dim regionCollapsed As Boolean
        regionCollapsed = True
        For Each piChk In pvt.PivotFields("Region").PivotItems
            If piChk.ShowDetail <> False Then regionCollapsed = False
        Next
        Report "SalesPivot: Region is collapsed (every item)", regionCollapsed, _
               "at least one Region item is not collapsed"

        Dim productExpanded As Boolean
        productExpanded = True
        For Each piChk In pvtFull.PivotFields("Product").PivotItems
            If piChk.ShowDetail <> True Then productExpanded = False
        Next
        Report "FullPivot: Product is expanded after a collapse-then-expand round trip (every item)", _
               productExpanded, "at least one Product item is not expanded"

        ' G-PIVOT close-out (pivot-layout): FIRST VERSION checked
        ' PivotField.LayoutForm expecting it to mirror RowAxisLayout's
        ' own compact/tabular/outline state - wrong, caught live (both
        ' checks read back the same value regardless of which layout
        ' had actually been applied). Traced to the real cause after
        ' the live failure, not before it: LayoutForm is type
        ' XlLayoutFormType (Microsoft's own docs: values xlOutline/
        ' xlTabular ONLY, no compact option, defaults to xlTabular) - a
        ' different, older per-field property entirely, unrelated to
        ' XlLayoutRowType (RowAxisLayout's own parameter type). Per
        ' Microsoft's own RowAxisLayout reference, there is no
        ' object-model readback for XlLayoutRowType state at all - so
        ' pivot-layout's own live proof is necessarily thinner than
        ' every other pivot verb's, the same honestly-named limit
        ' pivot-refresh's own comment already accepted: the call
        ' succeeds without error, not a visible, checkable state
        ' change. What IS checkable and real: RowAxisLayout re-forms
        ' every row field in the table at once, so SalesPivot's own
        ' already-collapsed Region field has its ShowDetail state
        ' re-read fresh after two layout switches, rather than assumed
        ' to have survived untouched - the exact class of Compact-
        ' Form/per-item interaction that broke VlaPivotSetShowDetail's
        ' first version.
        Dim regionStillCollapsed As Boolean
        regionStillCollapsed = True
        For Each piChk In pvt.PivotFields("Region").PivotItems
            If piChk.ShowDetail <> False Then regionStillCollapsed = False
        Next
        Report "SalesPivot: Region ShowDetail survives a row-layout switch", regionStillCollapsed, _
               "at least one Region item is no longer collapsed after the layout switch"

        ' G-PIVOT close-out (pivot-subtotals-hide/-show): real
        ' PivotField.Subtotals state. Index 1 is "Automatic" (Sum) -
        ' the only index any verb here ever sets, matching Excel's own
        ' default (True) - so "hidden" means index 1 is False and
        ' "shown" means it's True again after a hide-then-show round
        ' trip on a different pivot/field, the same
        ' distinguishing-change-plus-round-trip pair pivot-collapse/
        ' -expand already established above.
        Report "SalesPivot: Region subtotals hidden", _
               pvt.PivotFields("Region").Subtotals(1) = False, "Region subtotal 1 is still True"
        Report "FullPivot: Product subtotals shown after hide-then-show round trip", _
               pvtFull.PivotFields("Product").Subtotals(1) = True, "Product subtotal 1 is False"

        ' G-PIVOT close-out (pivot-blank-line-add/-remove): real
        ' PivotField.LayoutBlankLine state, same distinguishing-change-
        ' plus-round-trip pair.
        Report "SalesPivot: Region has a blank row after each item", _
               pvt.PivotFields("Region").LayoutBlankLine = True, "LayoutBlankLine is False"
        Report "FullPivot: Product blank row removed after add-then-remove round trip", _
               pvtFull.PivotFields("Product").LayoutBlankLine = False, "LayoutBlankLine is still True"

        ' G-PIVOT round 2 (pivot-sort/pivot-sort-by-value): real
        ' PivotItem ORDER state, not just "the sentence didn't crash".
        ' instructions.txt sorts each field descending then ascending,
        ' so the FINAL state is always the ascending order - a genuine
        ' transition from the descending sort immediately before it,
        ' not "untouched" (the same discipline collapse/expand's own
        ' round trip already established). SalesPivot's Region:
        ' East/North/South ascending alphabetically puts East first.
        ' FullPivot's Product: Gadget's own Revenue total (200+300+250=
        ' 750) is less than Widget's (500+900+600=2000), so ascending
        ' by Revenue puts Gadget first - PivotItems(1) proves the VALUE
        ' actually drove the order, not alphabetical accident (Gadget
        ' also happens to sort alphabetically before Widget, but the
        ' MAGNITUDE relationship is the real thing being proved here).
        Report "SalesPivot: Region is ascending-sorted after descending-then-ascending (East first)", _
               pvt.PivotFields("Region").PivotItems(1).Name = "East", _
               "got '" & pvt.PivotFields("Region").PivotItems(1).Name & "'"
        Report "FullPivot: Product is ascending-sorted by Revenue after descending-then-ascending (Gadget first)", _
               pvtFull.PivotFields("Product").PivotItems(1).Name = "Gadget", _
               "got '" & pvtFull.PivotFields("Product").PivotItems(1).Name & "'"
    End If

    ' G-PIVOT round 2 (pivot-rename): RenameMePivot no longer resolves
    ' under its old name; RenamedPivot resolves under the new one - a
    ' real, positive pair of checks, not just "the call didn't crash".
    Dim pvtOldName As PivotTable, pvtNewName As PivotTable
    On Error Resume Next
    Set pvtOldName = ws.PivotTables("RenameMePivot")
    Set pvtNewName = ws.PivotTables("RenamedPivot")
    On Error GoTo 0
    Report "RenameMePivot no longer exists under its old name", pvtOldName Is Nothing, "old name still resolves"
    Report "RenamedPivot exists under its new name", Not (pvtNewName Is Nothing), "no PivotTable named RenamedPivot"

    ' G-PIVOT round 2 (pivot-clear): ClearMePivot itself survives
    ' (ClearTable empties a pivot, it doesn't delete it - pivot-delete's
    ' own job) but its one row field and one value field are both gone.
    Dim pvtClear As PivotTable
    On Error Resume Next
    Set pvtClear = ws.PivotTables("ClearMePivot")
    On Error GoTo 0
    Report "ClearMePivot still exists (ClearTable empties, it doesn't delete)", Not (pvtClear Is Nothing), _
           "no PivotTable named ClearMePivot"
    If Not pvtClear Is Nothing Then
        Report "ClearMePivot: Region is no longer a row field after Clear", _
               pvtClear.PivotFields("Region").Orientation = xlHidden, _
               "got " & pvtClear.PivotFields("Region").Orientation
        Report "ClearMePivot: no data fields remain after Clear", pvtClear.DataFields.Count = 0, _
               "got " & pvtClear.DataFields.Count & " data field(s)"
    End If

    ' G-PIVOT round 2 (pivot-remove-field): Product is hidden (the
    ' missing inverse of pivot-rows/-columns/-filters actually took
    ' effect) while Region, untouched, proves the removal was selective
    ' - not a wholesale reset (that's pivot-clear's own job, checked
    ' separately above).
    Dim pvtRemoveField As PivotTable
    On Error Resume Next
    Set pvtRemoveField = ws.PivotTables("RemoveFieldMePivot")
    On Error GoTo 0
    Report "RemoveFieldMePivot exists", Not (pvtRemoveField Is Nothing), "no PivotTable named RemoveFieldMePivot"
    If Not pvtRemoveField Is Nothing Then
        Report "RemoveFieldMePivot: Product removed (hidden) from the layout", _
               pvtRemoveField.PivotFields("Product").Orientation = xlHidden, _
               "got " & pvtRemoveField.PivotFields("Product").Orientation
        Report "RemoveFieldMePivot: Region untouched by removing Product (still a row field)", _
               pvtRemoveField.PivotFields("Region").Orientation = xlRowField, _
               "got " & pvtRemoveField.PivotFields("Region").Orientation
    End If

    ' G-PIVOT round 2 (pivot-source): SourceTestPivot was built from
    ' N1:S7 (missing the West row on purpose) then repointed to N1:S8 -
    ' West actually showing up as a Region PivotItem is the real proof
    ' that ChangePivotCache-plus-refresh pulled in genuinely new data,
    ' not just re-read the same range.
    Dim pvtSource As PivotTable
    On Error Resume Next
    Set pvtSource = ws.PivotTables("SourceTestPivot")
    On Error GoTo 0
    Report "SourceTestPivot exists", Not (pvtSource Is Nothing), "no PivotTable named SourceTestPivot"
    If Not pvtSource Is Nothing Then
        Dim sawWest As Boolean, piSrc As PivotItem
        For Each piSrc In pvtSource.PivotFields("Region").PivotItems
            If piSrc.Name = "West" Then sawWest = True
        Next
        Report "SourceTestPivot: Region includes West after changing the source to N1:S8", sawWest, _
               "West not found among Region's PivotItems"
    End If

    ' G-PIVOT (pivot-delete): TempPivot is a throwaway pivot built and
    ' immediately deleted (instructions.txt), the same "disposable
    ' object proves real removal" shape TempTable/table-to-range
    ' already uses above - PivotTables(name) raises rather than
    ' returning Nothing for a miss, same guard as every other pivot
    ' lookup in this file.
    Dim pvtTemp As PivotTable
    On Error Resume Next
    Set pvtTemp = ws.PivotTables("TempPivot")
    On Error GoTo 0
    Report "TempPivot deleted (pivot-delete removes the PivotTable, not just its cells)", _
           pvtTemp Is Nothing, "TempPivot still exists"

    ' G-STRUCT: pareto.txt sections 2-5, real end state on instructions.txt's
    ' own dedicated GStruct sheet (not Output - row/column insert-delete-
    ' group-move operations shift EVERYTHING below them on a sheet, and
    ' Output already carries the H-probe/G-TABLES/G-PIVOT absolute
    ' references above). A missing sheet (Run hasn't happened yet) fails
    ' one named check and skips the rest, same guard shape as SalesTable/
    ' SalesPivot above.
    Dim wsG As Worksheet
    On Error Resume Next
    Set wsG = ActiveWorkbook.Worksheets("GStruct")
    On Error GoTo 0
    Report "GStruct sheet exists", Not (wsG Is Nothing), "no GStruct sheet - Run the program first"
    If Not wsG Is Nothing Then
        Report "unhide-all: row 3 no longer hidden", wsG.Rows(3).Hidden = False, "still hidden"
        Report "unhide-all: column B no longer hidden", wsG.Columns(2).Hidden = False, "still hidden"

        Report "fit-row: row 6 grew past the default height for 36pt text", _
               wsG.Rows(6).RowHeight > 20, "got " & wsG.Rows(6).RowHeight

        Report "group-rows: rows 10-12 are one outline level deep", wsG.Rows(10).OutlineLevel = 2, _
               "got " & wsG.Rows(10).OutlineLevel
        Report "ungroup-rows: rows 14-16 are back to no outline level (a real group-then-ungroup, not never-grouped)", _
               wsG.Rows(14).OutlineLevel = 1, "got " & wsG.Rows(14).OutlineLevel

        Report "insert-n-rows-at: 3 blank rows pushed the old row 20 down to row 23", _
               CStr(wsG.Range("A23").Value) = "before-insert", "got " & wsG.Range("A23").Value
        Report "insert-n-rows-at: the new row 20 is blank", Len(CStr(wsG.Range("A20").Value)) = 0, _
               "got " & wsG.Range("A20").Value

        Report "delete-rows-range: deleting rows 38-39 pulled row 40 up to row 38", _
               CStr(wsG.Range("A38").Value) = "before-delete", "got " & wsG.Range("A38").Value

        ' move-column: "Move column B before column D" cuts B, then closes
        ' the gap (C shifts left into B) and inserts B's own content
        ' immediately before D's ORIGINAL position - D itself never moves.
        ' Final order by content: A, [old C], [old B], [old D] - i.e. old
        ' B's value lands in column C, old C's value lands in column B,
        ' and old D's value stays in column D. Reasoned through by hand,
        ' not live-verified before this pass - the one check in this
        ' whole section worth double-checking first if it fails.
        Report "move-column: old column C's value shifted left into B", _
               CStr(wsG.Range("B50").Value) = "marker-c", "got " & wsG.Range("B50").Value
        Report "move-column: old column B's value landed in C, immediately before D", _
               CStr(wsG.Range("C50").Value) = "marker-b", "got " & wsG.Range("C50").Value
        Report "move-column: column D's own value did not move", _
               CStr(wsG.Range("D50").Value) = "marker-d", "got " & wsG.Range("D50").Value

        ' freeze-panes: a window property, not a range/sheet property - it
        ' only reflects whichever sheet is CURRENTLY displayed, and by now
        ' Output is active again (instructions.txt's own final "Go to
        ' sheet Output."), so GStruct has to be reactivated to read its
        ' own frozen-pane state, then handed back the way it was found.
        Dim priorActive As Worksheet
        Set priorActive = ActiveSheet
        wsG.Activate
        Report "freeze-panes: the window is split", ActiveWindow.FreezePanes = True, "not frozen"
        Report "freeze-panes: split after row 2 (""the first 2 rows"")", ActiveWindow.SplitRow = 2, _
               "got " & ActiveWindow.SplitRow
        priorActive.Activate

        Report "copy-formats: bold copied onto C60", wsG.Range("C60").Font.Bold = True, "not bold"
        Report "copy-formats: fill color copied onto C60", wsG.Range("C60").Interior.Color = vbRed, _
               "got " & wsG.Range("C60").Interior.Color
        Report "copy-style (""look like""): bold copied onto C62", wsG.Range("C62").Font.Bold = True, "not bold"
        Report "copy-style (""look like""): fill color copied onto C62", wsG.Range("C62").Interior.Color = vbRed, _
               "got " & wsG.Range("C62").Interior.Color

        Report "copy-formulas: D64 evaluates the copied formula", wsG.Range("D64").Value = 10, _
               "got " & wsG.Range("D64").Value

        CheckV "copy-widths: column H matches column F's width", wsG.Columns(8).ColumnWidth, wsG.Columns(6).ColumnWidth

        Report "paste-transposed: column became a row (C68)", wsG.Range("C68").Value = 1, "got " & wsG.Range("C68").Value
        Report "paste-transposed: column became a row (D68)", wsG.Range("D68").Value = 2, "got " & wsG.Range("D68").Value
        Report "paste-transposed: column became a row (E68)", wsG.Range("E68").Value = 3, "got " & wsG.Range("E68").Value

        Report "cut-range: value arrived at the destination", CStr(wsG.Range("C72").Value) = "cutme", _
               "got " & wsG.Range("C72").Value
        Report "cut-range: source is empty (a real move, not a copy)", Len(CStr(wsG.Range("A72").Value)) = 0, _
               "got " & wsG.Range("A72").Value

        Report "duplicate-row: row 76 got row 74's value", CStr(wsG.Range("A76").Value) = "rowdata", _
               "got " & wsG.Range("A76").Value

        Report "clear-all: value cleared", Len(CStr(wsG.Range("A80").Value)) = 0, "got " & wsG.Range("A80").Value
        Report "clear-all: formatting cleared too (not just contents)", wsG.Range("A80").Font.Bold = False, _
               "still bold"

        Report "delete-shift-up: row 87's value shifted up to row 84", CStr(wsG.Range("A84").Value) = "m4", _
               "got " & wsG.Range("A84").Value
        Report "delete-shift-up: row 88's value shifted up to row 85", CStr(wsG.Range("A85").Value) = "m5", _
               "got " & wsG.Range("A85").Value

        Report "delete-shift-left: column E's value shifted left to column B", _
               CStr(wsG.Range("B90").Value) = "rightdata", "got " & wsG.Range("B90").Value

        Report "delete-blank-rows: row 94 (no blanks) survived untouched", wsG.Range("A94").Value = 1, _
               "got " & wsG.Range("A94").Value
        Report "delete-blank-rows: the blank row was removed, pulling row 96 up to row 95", _
               wsG.Range("A95").Value = 5, "got " & wsG.Range("A95").Value

        Report "banded-rows: the range's own 2nd row is shaded", wsG.Range("A151").Interior.Color = RGB(217, 217, 217), _
               "got " & wsG.Range("A151").Interior.Color
        Report "banded-rows: the range's own 1st row is NOT shaded", wsG.Range("A150").Interior.Color <> RGB(217, 217, 217), _
               "row 1 got shaded too"
        Report "banded-rows: the range's own 3rd row is NOT shaded (every OTHER row)", _
               wsG.Range("A152").Interior.Color <> RGB(217, 217, 217), "row 3 got shaded too"

        Report "header-style: bold", wsG.Range("A165").Font.Bold = True, "not bold"
        Report "header-style: light fill", wsG.Range("A165").Interior.Color = RGB(217, 217, 217), _
               "got " & wsG.Range("A165").Interior.Color

        CheckV "fill-series: linear start", wsG.Range("A170").Value, 1
        CheckV "fill-series: linear end (10 cells, step 1)", wsG.Range("A179").Value, 10
        CheckV "fill-series: linear-with-step start", wsG.Range("A180").Value, 1
        CheckV "fill-series: linear-with-step end (5 cells, step 2)", wsG.Range("A184").Value, 9
        CheckV "fill-series: growth start", wsG.Range("A190").Value, 2
        CheckV "fill-series: growth end (5 cells, doubling)", wsG.Range("A194").Value, 32
        CheckV "fill-series: growth-with-step start", wsG.Range("A200").Value, 2
        CheckV "fill-series: growth-with-step end (4 cells, x3 each)", wsG.Range("A203").Value, 54

        ' trim-sheet: Z500 was touched (bold) then emptied, exactly the
        ' "formatted, then cleared" case UsedRange itself gets wrong -
        ' bounds checked loosely (well under the real Z500/row-500 extent)
        ' rather than pinned to an exact row/column, since the true last
        ' cell depends on which of this section's own ranges is rightmost/
        ' lowest, not on anything trim-sheet itself should be judged by.
        Report "trim-sheet: used range no longer reaches row 500", _
               wsG.UsedRange.Row + wsG.UsedRange.Rows.Count - 1 < 300, _
               "got last row " & (wsG.UsedRange.Row + wsG.UsedRange.Rows.Count - 1)
        Report "trim-sheet: used range no longer reaches column Z", _
               wsG.UsedRange.Column + wsG.UsedRange.Columns.Count - 1 < 15, _
               "got last column " & (wsG.UsedRange.Column + wsG.UsedRange.Columns.Count - 1)
    End If

    ' G-FORMAT slice 1: pareto.txt section 5, real end state on
    ' instructions.txt's own GFormat sheet. Every range rule is read at
    ' its range's LAST cell (column C, or D for the borders), since a
    ' rule that only reached the first cell would pass a check on A;
    ' every undo is read on both sides of a partial undo (A kept, C
    ' undone), since undoing a whole range ends at Excel's own default
    ' and cannot tell "undone" from "never done". Single cells only -
    ' a multi-cell Font/Interior read returns Null when the cells
    ' disagree, and CStr(Null) would raise inside CheckV instead of
    ' reporting.
    Dim wsF As Worksheet
    On Error Resume Next
    Set wsF = ActiveWorkbook.Worksheets("GFormat")
    On Error GoTo 0
    Report "GFormat sheet exists", Not (wsF Is Nothing), "no GFormat sheet - Run the program first"
    If Not wsF Is Nothing Then
        Report "range twin, bold: reaches C1", wsF.Range("C1").Font.Bold = True, "not bold"
        Report "range twin, italic: reaches C2", wsF.Range("C2").Font.Italic = True, "not italic"
        CheckV "range twin, named color (vbblue, newly resolvable by the interpreter): C3", _
               wsF.Range("C3").Interior.Color, vbBlue
        CheckV "range twin, font-color: C4 is #FF0000", wsF.Range("C4").Font.Color, RGB(255, 0, 0)
        CheckV "range twin, fill-color: C5 is #00FF00", wsF.Range("C5").Interior.Color, RGB(0, 255, 0)
        CheckV "clear fill-color (SD-19 sibling): A6 keeps its yellow (the fill ran)", wsF.Range("A6").Interior.Color, vbYellow
        CheckV "clear fill-color (SD-19 sibling): C6 has no fill", wsF.Range("C6").Interior.ColorIndex, xlNone
        CheckV "range twin, font size: C7", wsF.Range("C7").Font.Size, 16

        Report "not bold: A8 still bold (the bold ran)", wsF.Range("A8").Font.Bold = True, "not bold"
        Report "not bold: C8 no longer bold", wsF.Range("C8").Font.Bold = False, "still bold"
        Report "not italic, cell form: A9 still italic (the italic ran)", wsF.Range("A9").Font.Italic = True, "not italic"
        Report "not italic, cell form: C9 no longer italic", wsF.Range("C9").Font.Italic = False, "still italic"
        CheckV "underline: C10 has a single underline", wsF.Range("C10").Font.Underline, xlUnderlineStyleSingle
        Report "strike through: C11 is struck through", wsF.Range("C11").Font.Strikethrough = True, "not struck through"
        CheckV "remove underline: A12 still underlined (the underline ran)", wsF.Range("A12").Font.Underline, xlUnderlineStyleSingle
        CheckV "remove underline: C12 has no underline", wsF.Range("C12").Font.Underline, xlUnderlineStyleNone
        Report "remove strikethrough, cell form: A13 still struck (the strike ran)", _
               wsF.Range("A13").Font.Strikethrough = True, "not struck through"
        Report "remove strikethrough, cell form: C13 no longer struck", _
               wsF.Range("C13").Font.Strikethrough = False, "still struck through"
        Report "set font: C14 is Courier New", _
               StrComp(CStr(wsF.Range("C14").Font.Name), "Courier New", vbTextCompare) = 0, _
               "got " & wsF.Range("C14").Font.Name

        CheckV "align to top: C15", wsF.Range("C15").VerticalAlignment, xlTop
        CheckV "align to middle: C16 (xlCenter - Excel has no xlMiddle)", wsF.Range("C16").VerticalAlignment, xlCenter
        CheckV "align to bottom: A17 still top (the top ran)", wsF.Range("A17").VerticalAlignment, xlTop
        CheckV "align to bottom: C17 moved to the bottom", wsF.Range("C17").VerticalAlignment, xlBottom
        CheckV "indent: C18 is 2 levels in", wsF.Range("C18").IndentLevel, 2
        CheckV "rotate text: C19 is at 45 degrees", wsF.Range("C19").Orientation, 45

        ' The outline is four add-edge-border calls, so its four corners
        ' prove all four xlEdge* constants under both backends; the
        ' middle cell proves the inside was left alone - the one thing
        ' that tells "around" from the shipped "Add border to".
        CheckV "border around: B21 top edge", wsF.Range("B21").Borders(xlEdgeTop).LineStyle, xlContinuous
        CheckV "border around: B23 left edge", wsF.Range("B23").Borders(xlEdgeLeft).LineStyle, xlContinuous
        CheckV "border around: D23 bottom edge", wsF.Range("D23").Borders(xlEdgeBottom).LineStyle, xlContinuous
        CheckV "border around: D21 right edge", wsF.Range("D21").Borders(xlEdgeRight).LineStyle, xlContinuous
        CheckV "border around: the inside is left alone (C22 bottom edge)", _
               wsF.Range("C22").Borders(xlEdgeBottom).LineStyle, xlNone
        CheckV "bottom border: D25 bottom edge", wsF.Range("D25").Borders(xlEdgeBottom).LineStyle, xlContinuous
        ' The interpreter's own Borders(index) bug, pinned: before this
        ' pass its "borders" member ignored the index, so "a bottom
        ' border" drew every edge. The top edge staying off is the proof.
        CheckV "bottom border: D25 top edge stays off (one edge, not every border)", _
               wsF.Range("D25").Borders(xlEdgeTop).LineStyle, xlNone
        ' "Every cell in" (SD-19's sibling of the shipped "Add border to
        ' range") is read at an INSIDE edge - the one thing that tells it
        ' from "around", which leaves C22's matching edge off above.
        CheckV "borders to every cell: C28's inside bottom edge is drawn (grid, not outline)", _
               wsF.Range("C28").Borders(xlEdgeBottom).LineStyle, xlContinuous
        CheckV "remove borders: B31 left edge untouched (the add ran)", _
               wsF.Range("B31").Borders(xlEdgeLeft).LineStyle, xlContinuous
        CheckV "remove borders: D33 bottom edge gone", wsF.Range("D33").Borders(xlEdgeBottom).LineStyle, xlNone

        ' G-FORMAT slice 2: number formats, read as .Text - what the
        ' person looking at the sheet actually sees - in a column the
        ' program widened first, so a narrow column's "####" can never
        ' stand in for a value. Every number is 1234.56: no half to
        ' round, so each format's own effect is the only thing that
        ' differs. The expected text is built with VBA's own Format$,
        ' which reads the same regional separators Excel displays with,
        ' so these checks hold on a comma-decimal machine too - EN.3's
        ' "the order follows the reader", checked rather than assumed to
        ' be US.
        Dim sep2 As String, sep0 As String
        sep2 = Format$(1234.56, "#,##0.00")
        sep0 = Format$(1234.56, "#,##0")
        CheckV "number: F40 two decimals, no separators", wsF.Range("F40").Text, Format$(1234.56, "0.00")
        CheckV "number with 3 decimals: F41", wsF.Range("F41").Text, Format$(1234.56, "0.000")
        CheckV "number with thousands separators: F42 keeps its two decimals", wsF.Range("F42").Text, sep2
        CheckV "number with 0 decimals and thousands separators: F43", wsF.Range("F43").Text, sep0
        CheckV "dollars: F44", wsF.Range("F44").Text, "$" & sep2
        CheckV "euros with 0 decimals: F45", wsF.Range("F45").Text, ChrW$(8364) & sep0
        CheckV "pounds: F46", wsF.Range("F46").Text, ChrW$(163) & sep2
        ' Accounting pads between the sign and the number to fill the
        ' column ("* "), so the check reads the pieces, not the spacing.
        Report "accounting in dollars: F47 shows the sign and the amount", _
               InStr(1, wsF.Range("F47").Text, "$") > 0 And InStr(1, wsF.Range("F47").Text, sep2) > 0, _
               "got '" & wsF.Range("F47").Text & "'"
        Report "accounting in euros with 0 decimals: F48 shows the sign and the amount in brackets", _
               InStr(1, wsF.Range("F48").Text, ChrW$(8364)) > 0 And InStr(1, wsF.Range("F48").Text, "(" & sep0 & ")") > 0, _
               "got '" & wsF.Range("F48").Text & "'"
        CheckV "percent, range twin of the shipped cell rule: F49 is one decimal", wsF.Range("F49").Text, Format$(0.125, "0.0%")
        CheckV "percent with 2 decimals: F50", wsF.Range("F50").Text, Format$(0.125, "0.00%")
        ' 46000 is 2025-12-09. Format$'s named formats read the same
        ' Windows regional settings Excel's system codes do, so these
        ' three pass on any machine whose dates follow its region - and
        ' the long date also tells [$-F800] from a literal pattern even
        ' on a US machine ("December 9", not the literal's "December 09").
        CheckV "short date follows the machine: F51", wsF.Range("F51").Text, Format$(CDate(46000), "Short Date")
        CheckV "long date follows the machine: F52", wsF.Range("F52").Text, Format$(CDate(46000), "Long Date")
        CheckV "ISO date, the same everywhere: F53", wsF.Range("F53").Text, "2025-12-09"
        CheckV "time follows the machine: F54 (13:30)", wsF.Range("F54").Text, Format$(CDate(0.5625), "Long Time")
        ' "for new entries" means exactly that: the format is Text, and
        ' the number that was already there is still a number.
        CheckV "text for new entries: F55's format is Text", wsF.Range("F55").NumberFormat, "@"
        Report "text for new entries: the 42 already in F55 is still a number", _
               VarType(wsF.Range("F55").Value) = vbDouble, "got VarType " & VarType(wsF.Range("F55").Value)
        CheckV "general: F56's dollar format is gone", wsF.Range("F56").NumberFormat, "General"
        CheckV "general: F56 shows the bare number", wsF.Range("F56").Text, CStr(1234.56)
        CheckV "custom pattern: F57 using 00000", wsF.Range("F57").Text, "00042"

        ' Border colour inside the drawing sentence ("colored" next to the
        ' border, one quoted code and two of the eight names). Each colours only
        ' what its sentence draws: the coloured outline leaves the
        ' inside undrawn - the exact side effect that withdrew slice 1's
        ' "Set border-color" - and the coloured edge leaves the other
        ' edges off.
        CheckV "border colored ""#FF0000"" around: H40 top edge is #FF0000", wsF.Range("H40").Borders(xlEdgeTop).Color, RGB(255, 0, 0)
        CheckV "border colored around: J42 right edge is drawn", wsF.Range("J42").Borders(xlEdgeRight).LineStyle, xlContinuous
        CheckV "border colored around: the inside stays undrawn (I41 bottom edge)", _
               wsF.Range("I41").Borders(xlEdgeBottom).LineStyle, xlNone
        CheckV "bottom border colored green: J44 bottom edge is green", wsF.Range("J44").Borders(xlEdgeBottom).Color, RGB(0, 255, 0)
        CheckV "bottom border colored green: J44 top edge stays off", wsF.Range("J44").Borders(xlEdgeTop).LineStyle, xlNone
        CheckV "borders colored blue to every cell: I47's inside bottom edge is blue", _
               wsF.Range("I47").Borders(xlEdgeBottom).Color, RGB(0, 0, 255)
    End If

    ' G-SORTFILTER: pareto.txt section 8, real end state on
    ' instructions.txt's own GSortFilter sheet. Each sort block's data
    ' makes the header decision visible (a header that sorted would land
    ' elsewhere) and each two-key block makes the second key visible
    ' (rows the first key ties come out opposite to their written order).
    ' A sheet holds one set of filter buttons, so each filter condition's
    ' result was copied out with "Copy only the visible cells of" into
    ' rows no filter hides; those copies are read here, each at the row
    ' just past its last expected one, which must be empty - a condition
    ' that let one extra row through fails there.
    Dim wsS As Worksheet
    On Error Resume Next
    Set wsS = ActiveWorkbook.Worksheets("GSortFilter")
    On Error GoTo 0
    Report "GSortFilter sheet exists", Not (wsS Is Nothing), "no GSortFilter sheet - Run the program first"
    If Not wsS Is Nothing Then
        CheckV "sort this sheet, descending with a header row: A1 is still the header", wsS.Range("A1").Value, "Item"
        CheckV "sort this sheet, descending with a header row: A2 is the largest (b, 9)", wsS.Range("A2").Value, "b"
        CheckV "sort this sheet, descending with a header row: B4 is the smallest", wsS.Range("B4").Value, 2

        ' Ascending puts numbers before text, so "Score" would sink to E4.
        CheckV "sort with a header row: E1 is still the header", wsS.Range("E1").Value, "Score"
        CheckV "sort with a header row: D2 is the smallest row's name (q, 1)", wsS.Range("D2").Value, "q"
        CheckV "sort with a header row: E4 is the largest", wsS.Range("E4").Value, 3

        ' Held back as a header, row 2 (x, 5) would not have moved.
        CheckV "sort without a header row: G2 moved - the first row sorts too (y, 9)", wsS.Range("G2").Value, "y"
        CheckV "sort without a header row: H4 is the smallest", wsS.Range("H4").Value, 5

        CheckV "sort by two columns, with a header row: J1 is still the header", wsS.Range("J1").Value, "Region"
        CheckV "sort by two columns: East 250 first (second key descending)", wsS.Range("L2").Value, "d"
        CheckV "sort by two columns: then East 50", wsS.Range("L3").Value, "b"
        CheckV "sort by two columns: then West 300 (the key-1 tie reordered by key 2)", wsS.Range("L4").Value, "c"
        CheckV "sort by two columns: West 100 last", wsS.Range("L5").Value, "a"

        CheckV "sort by two columns without a header row: N2 moved (1 first)", wsS.Range("N2").Value, 1
        CheckV "sort by two columns without a header row: the 2s ordered by the second key (O3 = 7)", wsS.Range("O3").Value, 7
        CheckV "sort by two columns without a header row: O4 = 9", wsS.Range("O4").Value, 9

        ' "Remove the filters.": its own block, filtered, copied, removed.
        CheckV "remove the filters: the filter worked first (D48 is the second West)", wsS.Range("D48").Value, "West"
        Report "remove the filters: the filter worked first (the East row was not copied - D49 empty)", _
               Len(CStr(wsS.Range("D49").Value)) = 0, "got " & wsS.Range("D49").Value
        Report "remove the filters: the East row it hid (42) is showing again", _
               wsS.Rows(42).Hidden = False, "row 42 still hidden"

        CheckV "filter is ""West"": the first West row (E31)", wsS.Range("E31").Value, "West"
        CheckV "filter is ""West"": its code came with it (G31)", wsS.Range("G31").Value, "5*3"
        CheckV "filter is ""West"": the second West row (F32 = 50)", wsS.Range("F32").Value, 50
        Report "filter is ""West"": exact, not a prefix - Western and East stayed hidden (E33 empty)", _
               Len(CStr(wsS.Range("E33").Value)) = 0, "got " & wsS.Range("E33").Value

        ' The amounts show as $100.00: "is 100" matches the value, not the text.
        CheckV "filter is 100, on cells shown as dollars: West (I31)", wsS.Range("I31").Value, "West"
        CheckV "filter is 100, on cells shown as dollars: Western (I32)", wsS.Range("I32").Value, "Western"
        Report "filter is 100: nothing else (I33 empty)", _
               Len(CStr(wsS.Range("I33").Value)) = 0, "got " & wsS.Range("I33").Value

        CheckV "filter contains ""*"": the one row holding an asterisk (O31)", wsS.Range("O31").Value, "5*3"
        Report "filter contains ""*"": read as a character, not a wildcard (M32 empty)", _
               Len(CStr(wsS.Range("M32").Value)) = 0, "got " & wsS.Range("M32").Value

        ' Greater than 150, then is "East": both conditions hold together.
        CheckV "filter greater than 150 and is ""East"": East 250 (R31)", wsS.Range("R31").Value, 250
        CheckV "filter is ""East"" matches east, any case (Q32)", wsS.Range("Q32").Value, "east"
        Report "filter conditions narrow together: East 75 fails greater-than (Q33 empty)", _
               Len(CStr(wsS.Range("Q33").Value)) = 0, "got " & wsS.Range("Q33").Value

        ' 99.5 is written with a point on every machine (Str$), so on a
        ' comma-decimal region these three are the ones that would fail.
        CheckV "filter less than 99.5: 50 (V31)", wsS.Range("V31").Value, 50
        CheckV "filter less than 99.5: 75 (V32)", wsS.Range("V32").Value, 75
        Report "filter less than 99.5: the 100s stayed hidden (U33 empty)", _
               Len(CStr(wsS.Range("U33").Value)) = 0, "got " & wsS.Range("U33").Value

        ' The end state: "Add filters to" ran on buttons already there,
        ' then "Clear the filter conditions." - buttons on means neither
        ' took them away; no filter mode means the conditions went.
        Report "add filters twice, then clear: the buttons are still on", _
               wsS.AutoFilterMode = True, "no filter buttons on GSortFilter"
        If wsS.AutoFilterMode Then
            CheckV "filters elsewhere refused: the buttons stayed on A20:C27", _
                   wsS.AutoFilter.Range.Address(False, False), "A20:C27"
        End If
        Report "clear the filter conditions: no condition is left", wsS.FilterMode = False, "a filter condition is still set"
        Report "clear the filter conditions: row 22, hidden by less than 99.5, is showing", _
               wsS.Rows(22).Hidden = False, "row 22 still hidden"
    End If

    ' G-TEXT slice 1: pareto.txt section 12, text changed in place, real
    ' end state on instructions.txt's own GText sheet. Each column holds
    ' one sentence's text beside the values it had to leave alone, and
    ' the text Excel would have read as TRUE, a formula or a number is
    ' checked to be text still.
    Dim wsT As Worksheet
    On Error Resume Next
    Set wsT = ActiveWorkbook.Worksheets("GText")
    On Error GoTo 0
    Report "GText sheet exists", Not (wsT Is Nothing), "no GText sheet - Run the program first"
    If Not wsT Is Nothing Then
        CheckV "upper case: text changed (A1)", wsT.Range("A1").Value, "WIDGET"
        Report "upper case: a number stays a number (A2)", VarType(wsT.Range("A2").Value) = vbDouble, _
               "VarType " & VarType(wsT.Range("A2").Value)
        Report "upper case: a formula stays a formula (A3)", wsT.Range("A3").HasFormula = True, _
               "A3 now holds " & wsT.Range("A3").Formula
        CheckV "upper case: the formula shows its own result, not upper-cased (A3)", wsT.Range("A3").Value, "ab"
        Report "upper case: text that reads as TRUE stays text (A4)", VarType(wsT.Range("A4").Value) = vbString, _
               "VarType " & VarType(wsT.Range("A4").Value)
        CheckV "upper case: and says TRUE (A4)", wsT.Range("A4").Value, "TRUE"
        Report "upper case: text starting = never becomes a formula (A5)", wsT.Range("A5").HasFormula = False, _
               "A5 now holds " & wsT.Range("A5").Formula
        CheckV "upper case: and is the upper-cased text (A5)", wsT.Range("A5").Value, "=ABC"

        CheckV "lower case, a whole column (B1)", wsT.Range("B1").Value, "hello world"
        CheckV "lower case, a whole column (B2)", wsT.Range("B2").Value, "mixed"

        CheckV "capitalize after any space: an apostrophe starts no word (C1)", wsT.Range("C1").Value, "Don't Stop"
        CheckV "capitalize after any space: 3rd stays (C2)", wsT.Range("C2").Value, "3rd Quarter"
        CheckV "capitalize after any space: o'neil keeps its small n (C3)", wsT.Range("C3").Value, "O'neil"
        CheckV "capitalize after any non-letter: PROPER's own quirk (D1)", wsT.Range("D1").Value, "Don'T Stop"
        CheckV "capitalize after any non-letter: a digit starts a word (D2)", wsT.Range("D2").Value, "3Rd Quarter"
        CheckV "capitalize after any non-letter: O'Neil (D3)", wsT.Range("D3").Value, "O'Neil"

        CheckV "extra spaces: both ends and the inside (E1)", wsT.Range("E1").Value, "a b"
        Report "extra spaces: text that reads as a number stays text (E2)", VarType(wsT.Range("E2").Value) = vbString, _
               "VarType " & VarType(wsT.Range("E2").Value)
        CheckV "extra spaces: and keeps its zeros (E2)", wsT.Range("E2").Value, "00123"
        Report "extra spaces: a cell of spaces is left blank (E3)", IsEmpty(wsT.Range("E3").Value), _
               "E3 holds [" & wsT.Range("E3").Value & "]"
        CheckV "extra spaces: non-breaking ones count, closed up to one ordinary space (E4)", wsT.Range("E4").Value, "x y"

        CheckV "non-printing characters: a line break gone (F1)", wsT.Range("F1").Value, "ab"
        CheckV "non-printing characters: a tab gone (F2)", wsT.Range("F2").Value, "cd"

        CheckV "replace after a whole-cell Find still matches inside a cell, any case (G2)", wsT.Range("G2").Value, "bxyxya"

        ' G-TEXT slice 2: text in a variable, each result put into column
        ' I (formatted as text first) from the code "INV-ab-Cd".
        CheckV "text before the first marker (I1)", wsT.Range("I1").Value, "INV"
        CheckV "text after the first marker (I2)", wsT.Range("I2").Value, "ab-Cd"
        CheckV "text after the last marker (I3)", wsT.Range("I3").Value, "Cd"
        CheckV "text before a marker found in any case: small c finds C (I4)", wsT.Range("I4").Value, "INV-ab-"
        CheckV "the first 3 characters (I5)", wsT.Range("I5").Value, "INV"
        CheckV "the last 2 characters (I6)", wsT.Range("I6").Value, "Cd"
        CheckV "padded on the left with zeros, kept as text (I7)", wsT.Range("I7").Value, "00042"
        CheckV "padded on the right with dots (I8)", wsT.Range("I8").Value, "ab.."
        CheckV "a range as one list, the blank cell skipped (I9)", wsT.Range("I9").Value, "x, 7, y"
        CheckV "a range as one list with its own separator (I10)", wsT.Range("I10").Value, "x; 7; y"
        CheckV "a column as one list, its used cells only (I11)", wsT.Range("I11").Value, "x, 7, y"
        CheckV "a value with extra spaces removed (I12)", wsT.Range("I12").Value, "a b"
        CheckV "a value capitalized after any non-letter (I13)", wsT.Range("I13").Value, "O'Neil"
        CheckV "a value capitalized after any space (I14)", wsT.Range("I14").Value, "Don't Stop"
        CheckV "a cell's value with its line break removed (I15)", wsT.Range("I15").Value, "pq"
        CheckV "a marker that is not there refused before setting anything (I16 keeps I15's value)", _
               wsT.Range("I16").Value, "pq"

        ' G-TEXT slice 3: find and replace, and split, on columns L to AA.
        CheckV "replace changes a value, any case (L1)", wsT.Range("L1").Value, "Nxy"
        CheckV "replace leaves a formula's own text alone (L2)", wsT.Range("L2").Formula, "=TAN(0)"
        Report "replace: a result starting = stays text, never a formula (L3)", wsT.Range("L3").HasFormula = False, _
               "L3 now holds " & wsT.Range("L3").Formula
        CheckV "replace: and is the replaced text (L3)", wsT.Range("L3").Value, "=1+1"
        Report "replace: N/A replaced by 0 is still the number 0 (L4)", VarType(wsT.Range("L4").Value) = vbDouble, _
               "VarType " & VarType(wsT.Range("L4").Value)
        CheckV "replace: and is 0 (L4)", wsT.Range("L4").Value, 0
        CheckV "replace in the formulas of a range changes the formula (L5)", wsT.Range("L5").Formula, "=SIGN(-2)"
        CheckV "replace in the formulas of a range leaves a value alone (L6)", wsT.Range("L6").Value, "ABS"
        CheckV "replace on this sheet (L7)", wsT.Range("L7").Value, "done"
        CheckV "replace in the formulas on this sheet (L8)", wsT.Range("L8").Value, 4
        CheckV "split as text: the first piece stays (N1)", wsT.Range("N1").Value, "x"
        Report "split as text: 0042 is text (O1)", VarType(wsT.Range("O1").Value) = vbString, _
               "VarType " & VarType(wsT.Range("O1").Value)
        CheckV "split as text: and keeps its zeros (O1)", wsT.Range("O1").Value, "0042"
        Report "split as text: 7 is text too (P1)", VarType(wsT.Range("P1").Value) = vbString, _
               "VarType " & VarType(wsT.Range("P1").Value)
        CheckV "split reading numbers: text stays text (R1)", wsT.Range("R1").Value, "y"
        Report "split reading numbers: 0042 is not a plain number, so stays text (S1)", _
               VarType(wsT.Range("S1").Value) = vbString And wsT.Range("S1").Value = "0042", _
               "S1 holds [" & wsT.Range("S1").Value & "], VarType " & VarType(wsT.Range("S1").Value)
        Report "split reading numbers: 7 is a number (T1)", VarType(wsT.Range("T1").Value) = vbDouble, _
               "VarType " & VarType(wsT.Range("T1").Value)
        CheckV "split reading numbers: -3.5 is a number (U1)", wsT.Range("U1").Value, -3.5
        CheckV "a split that would write over a cell is refused, leaving it (W1)", wsT.Range("W1").Value, "p,q"
        CheckV "and leaving the cell it named (X1)", wsT.Range("X1").Value, "keep"
        CheckV "find: the row of the first cell containing a text, row by row (L9)", wsT.Range("L9").Value, 1
        CheckV "find: its column number (L10)", wsT.Range("L10").Value, 27
        CheckV "find in a column (L11)", wsT.Range("L11").Value, 2
        CheckV "count the cells containing a text, any case (L12)", wsT.Range("L12").Value, 3
        CheckV "count: none is 0 (L13)", wsT.Range("L13").Value, 0
        CheckV "find: none is 0 (L14)", wsT.Range("L14").Value, 0
        CheckV "if a range contains a text (L15)", wsT.Range("L15").Value, "yes"
        CheckV "if a column does not contain a text (L16)", wsT.Range("L16").Value, "no kiwi"

        ' IN.17: the three text conditions on one value ("Banana" in AA1),
        ' each held and each not. These fail under Interpret if instr's
        ' four arguments are read as two, which F1's bold cannot show.
        CheckV "contains, in any case (L17)", wsT.Range("L17").Value, "contains"
        CheckV "starts with, in any case (L18)", wsT.Range("L18").Value, "starts"
        CheckV "does not contain, when it does, leaves the cell (L19)", wsT.Range("L19").Value, "kept"
        CheckV "does not contain, when it does not (L20)", wsT.Range("L20").Value, "lacks"
        CheckV "contains, when it does not, leaves the cell (L21)", wsT.Range("L21").Value, "kept"
        CheckV "starts with, when the text is only inside, leaves the cell (L22)", wsT.Range("L22").Value, "kept"
    End If

    ' G-FORMULA slice 1: a formula into a range and into rows counted as
    ' the program runs, each adjusted row by row; rows 2 through 1 write
    ' nothing; and a range's largest, smallest, average and empty or
    ' filled count. B6 holds ="", which counts as empty and as filled.
    ' (wsGf, not wsF: GFormat's block above already Dims wsF, and a Dim is
    ' the whole procedure's.)
    Dim wsGf As Worksheet
    On Error Resume Next
    Set wsGf = ActiveWorkbook.Worksheets("GFormula")
    On Error GoTo 0
    Report "GFormula sheet exists", Not (wsGf Is Nothing), "no GFormula sheet - Run the program first"
    If Not wsGf Is Nothing Then
        CheckV "a formula into a range: the first cell's own (D2)", wsGf.Range("D2").Formula, "=B2*C2"
        CheckV "a formula into a range: adjusted for the next row (D3)", wsGf.Range("D3").Formula, "=B3*C3"
        CheckV "a formula into a range: works out (D4)", wsGf.Range("D4").Value, 120
        CheckV "a formula into rows counted as the program runs reaches the last row (E4)", wsGf.Range("E4").Formula, "=B4+C4"
        CheckV "a formula into rows: works out (E4)", wsGf.Range("E4").Value, 34
        Report "a formula into rows: stops at the last row (E5 empty)", IsEmpty(wsGf.Range("E5").Value), _
               "E5 holds [" & CStr(wsGf.Range("E5").Formula) & "]"
        CheckV "rows 2 through 1 write nothing: the header stays (F1)", wsGf.Range("F1").Value, "head"
        Report "rows 2 through 1 write nothing: F2 stays empty", IsEmpty(wsGf.Range("F2").Value), _
               "F2 holds [" & CStr(wsGf.Range("F2").Formula) & "]"
        CheckV "largest of a range (H1)", wsGf.Range("H1").Value, 120
        CheckV "smallest of a range (H2)", wsGf.Range("H2").Value, 20
        CheckV "average of a range into a cell (H3)", wsGf.Range("H3").Value, 3
        Report "average of a range into a cell: a value, not a live formula (H3)", Not wsGf.Range("H3").HasFormula, _
               "H3 holds " & CStr(wsGf.Range("H3").Formula)
        CheckV "largest of a range into a cell (H4)", wsGf.Range("H4").Value, 30
        CheckV "smallest of a range into a cell (H5)", wsGf.Range("H5").Value, 10
        CheckV "count of empty cells, a formula showing nothing included (H6)", wsGf.Range("H6").Value, 3
        CheckV "count of filled cells, the same formula included (H7)", wsGf.Range("H7").Value, 4
    End If

    ' G-FORMULA slice 2: a range's median, and its standard deviation as a
    ' sample and as the population, each set and put; an average over the
    ' rows that match, where AVERAGEIF skips the blank value SUMIF over
    ' COUNTIF would count; and a median of empty cells, which has no answer
    ' and stops its sentence inside a Try, so H6 keeps "kept" and the
    ' recovery puts the problem in H7. (wsGs and gsPop: no earlier block
    ' Dims either name, and a Dim is the whole procedure's.)
    Dim wsGs As Worksheet
    On Error Resume Next
    Set wsGs = ActiveWorkbook.Worksheets("GStats")
    On Error GoTo 0
    Report "GStats sheet exists", Not (wsGs Is Nothing), "no GStats sheet - Run the program first"
    If Not wsGs Is Nothing Then
        CheckV "median of a range: the middle value, not the average (H1)", wsGs.Range("H1").Value, 6
        CheckV "standard deviation of a range as a sample (H2)", wsGs.Range("H2").Value, 2
        CheckV "median of a range into a cell: an even count averages the middle two (H3)", wsGs.Range("H3").Value, 5
        Report "median of a range into a cell: a value, not a live formula (H3)", Not wsGs.Range("H3").HasFormula, _
               "H3 holds " & CStr(wsGs.Range("H3").Formula)
        Dim gsPop As Variant
        gsPop = wsGs.Range("H4").Value
        If IsNumeric(gsPop) Then gsPop = Round(gsPop, 6)
        CheckV "standard deviation of a range as the population, into a cell (H4)", gsPop, 1.788854
        CheckV "average where: a blank matching row is skipped, as AVERAGEIF skips it (H5)", wsGs.Range("H5").Value, 20
        CheckV "a median of no numbers stops its sentence: the Try ends there (H6)", wsGs.Range("H6").Value, "kept"
        Report "the problem names the median that had no answer (H7)", _
               InStr(1, CStr(wsGs.Range("H7").Value), "median", vbTextCompare) > 0, _
               "H7 holds [" & CStr(wsGs.Range("H7").Value) & "]"
    End If

    ' G-FORMULA slice 3: automatic calculation turned off and on, and
    ' recalculation. B1 is =A1*10, written while calculation is automatic.
    ' With it off, A1 changes and B1 keeps its old value (C1); then this
    ' sheet is recalculated (C2), then every open workbook (C3); then
    ' calculation is turned back on, which recalculates at once (C4), and
    ' is automatic again, so a change recalculates as it is made (C5).
    ' (wsGc: no earlier block Dims it, and a Dim is the whole procedure's.)
    Dim wsGc As Worksheet
    On Error Resume Next
    Set wsGc = ActiveWorkbook.Worksheets("GCalc")
    On Error GoTo 0
    Report "GCalc sheet exists", Not (wsGc Is Nothing), "no GCalc sheet - Run the program first"
    If Not wsGc Is Nothing Then
        CheckV "with automatic calculation off, a formula keeps its old value (C1)", wsGc.Range("C1").Value, 20
        CheckV "recalculate this sheet (C2)", wsGc.Range("C2").Value, 30
        CheckV "recalculate all open workbooks (C3)", wsGc.Range("C3").Value, 40
        CheckV "turning automatic calculation on recalculates at once (C4)", wsGc.Range("C4").Value, 50
        CheckV "automatic again: a change recalculates as it is made (C5)", wsGc.Range("C5").Value, 60
    End If

    ' G-FORMULA slice 4: a remembered range's median and standard
    ' deviation, set and put (H1:H4); a sum and an average over the rows
    ' that match, put in cells (H5:H6), the blank West value skipped by the
    ' average; and a formula filled down from C2 to the last filled row of
    ' column B, adjusted row by row and in C2's dollars, stopping at C6.
    ' Where the named column's last filled row is the cell's own (G) or
    ' above it (I, empty), the cell keeps its formula and nothing is
    ' filled: Fill Down over one cell would have copied F1's "head" into
    ' F2. (wsFig and figPop: no earlier block Dims either name, and a Dim
    ' is the whole procedure's.)
    Dim wsFig As Worksheet
    On Error Resume Next
    Set wsFig = ActiveWorkbook.Worksheets("GFigures")
    On Error GoTo 0
    Report "GFigures sheet exists", Not (wsFig Is Nothing), "no GFigures sheet - Run the program first"
    If Not wsFig Is Nothing Then
        CheckV "median of a remembered range (H1)", wsFig.Range("H1").Value, 6
        CheckV "median of a remembered range into a cell (H2)", wsFig.Range("H2").Value, 6
        Report "median of a remembered range into a cell: a value, not a live formula (H2)", Not wsFig.Range("H2").HasFormula, _
               "H2 holds " & CStr(wsFig.Range("H2").Formula)
        CheckV "standard deviation of a remembered range as a sample (H3)", wsFig.Range("H3").Value, 2
        Dim figPop As Variant
        figPop = wsFig.Range("H4").Value
        If IsNumeric(figPop) Then figPop = Round(figPop, 6)
        CheckV "standard deviation of a remembered range as the population, into a cell (H4)", figPop, 1.788854
        CheckV "sum where, into a cell (H5)", wsFig.Range("H5").Value, 40
        CheckV "average where, into a cell: a blank matching row is skipped (H6)", wsFig.Range("H6").Value, 20
        CheckV "a formula filled down: the cell's own (C2)", wsFig.Range("C2").Formula, "=B2*10"
        CheckV "a formula filled down: adjusted, to the last filled row of column B (C6)", wsFig.Range("C6").Formula, "=B6*10"
        CheckV "a formula filled down: works out (C6)", wsFig.Range("C6").Value, 70
        Report "a formula filled down: stops at the last filled row of column B (C7 empty)", IsEmpty(wsFig.Range("C7").Value), _
               "C7 holds [" & CStr(wsFig.Range("C7").Formula) & "]"
        Report "a formula filled down: the cell's format goes down with it, as Fill Down takes it (C6 in C2's dollars)", _
               wsFig.Range("C6").NumberFormat = wsFig.Range("C2").NumberFormat And wsFig.Range("C2").NumberFormat <> "General", _
               "C2 [" & wsFig.Range("C2").NumberFormat & "] C6 [" & wsFig.Range("C6").NumberFormat & "]"
        CheckV "filled down to the cell's own row: nothing filled, the cell keeps its formula (F2)", wsFig.Range("F2").Formula, "=B2*10"
        CheckV "filled down to an empty column: the cell alone gets its formula (J2)", wsFig.Range("J2").Formula, "=B2*10"
    End If

    ' LX.14: function phrases, read where a value is read, on both backends.
    ' B2:B6 holds 2, 4, 6, 6 and 7, remembered as lph-values: its median in
    ' an If's condition (H1) and plus 1 (H2); the range written out, its
    ' sample standard deviation (H3) and its largest minus its smallest
    ' (H4); column B's last filled row plus 1 (H5); and the population's
    ' standard deviation, its reading named, in a condition (H6). (wsLph: no
    ' earlier block Dims it, and a Dim is the whole procedure's.)
    Dim wsLph As Worksheet
    On Error Resume Next
    Set wsLph = ActiveWorkbook.Worksheets("LPhrases")
    On Error GoTo 0
    Report "LPhrases sheet exists", Not (wsLph Is Nothing), "no LPhrases sheet - Run the program first"
    If Not wsLph Is Nothing Then
        CheckV "a phrase in a condition: median of a remembered range is more than 5 (H1)", wsLph.Range("H1").Value, "above"
        CheckV "a phrase in arithmetic: median of a remembered range plus 1 (H2)", wsLph.Range("H2").Value, 7
        CheckV "a phrase over a range written out: its standard deviation as a sample (H3)", wsLph.Range("H3").Value, 2
        CheckV "two phrases in one value: largest of a range minus smallest of it (H4)", wsLph.Range("H4").Value, 5
        CheckV "a phrase over a column: its last filled row plus 1 (H5)", wsLph.Range("H5").Value, 7
        CheckV "a phrase with its reading named, in a condition: the population's standard deviation is less than 2 (H6)", _
               wsLph.Range("H6").Value, "narrow"
    End If

    ' IN.16: a cell of a sheet the sentence names, on both backends. The
    ' corpus clears Elsewhere's cells, goes back to Output and puts 16 into
    ' cell B2 of sheet Elsewhere: the 16 is read there, and Output's own B2
    ' keeps the 15 the report's first row reads, which a write gone to the
    ' sheet worked on would have replaced. (wsNamed: no earlier block Dims
    ' it, and a Dim is the whole procedure's.)
    Dim wsNamed As Worksheet
    On Error Resume Next
    Set wsNamed = ActiveWorkbook.Worksheets("Elsewhere")
    On Error GoTo 0
    Report "Elsewhere sheet exists", Not (wsNamed Is Nothing), "no Elsewhere sheet - Run the program first"
    If Not wsNamed Is Nothing Then
        CheckV "a cell of a sheet named: the value is written on that sheet (Elsewhere B2)", wsNamed.Range("B2").Value, 16
        CheckV "a cell of a sheet named: the sheet worked on keeps its own cell (Output B2)", ws.Range("B2").Value, 15
    End If
End Sub

' ---------------------------------------------------------------------
'  IN.3: VerifyReportInterpreter - the interpreter-side counterpart to
'  VerifyReport, and the instrument IN.3's own opening line always meant:
'  "instructions.txt produces identical Output sheets under both backends."
'  Unlike VerifyReport, this does not need a prior manual Run - VlaInterpret
'  IS the run (IN2.0's real Range/member dispatch, IN.10's real call
'  stack, and this pass's own module-scope fix all feed a live Output
'  sheet the same way a real emitter Run would), so this function compiles
'  and executes instructions.txt itself before checking it. NOT dispatched
'  from VlaSelfTestHost, on purpose, mirroring VerifyReport's own
'  reasoning for staying manual: both mutate the real "Output" sheet in
'  whatever workbook is active, and folding this into the automatic host
'  suite would make an ordinary VlaSelfTestHost run silently clobber
'  whatever a manual emitter Run had just written there, breaking the
'  documented "Run the program, then VerifyReport" workflow out from
'  under it. AS.6-guarded throughout (TestExprParity's own precedent):
'  a raise reports FAIL under this pin's own name, with the interpreter's
'  own effect-log tail attached (EffectLogTail, below) so a failure names
'  where it happened, not just what happened - not crash the caller.
' ---------------------------------------------------------------------

' IN.11: the last N lines of VlaInterpreterEffectLog's own text, newest
' last - a raise-time diagnostic, not a golden: VlaWriteInterpreterGoldens
' (VLA_Tests.bas) already owns the full, exact-text, committed record of
' this log; this is a throwaway tail read back out of a run that DIED,
' so there is nothing to commit, only something to read once, right
' after the failure that needed it.
Private Function EffectLogTail(ByVal fullLog As String, ByVal n As Long) As String
    Dim allLines() As String
    allLines = Split(fullLog, vbCrLf)
    Dim lo As Long
    lo = UBound(allLines) - n + 1
    If lo < LBound(allLines) Then lo = LBound(allLines)
    Dim i As Long
    Dim r As String
    For i = lo To UBound(allLines)
        If Len(allLines(i)) > 0 Then
            If Len(r) > 0 Then r = r & " | "
            r = r & allLines(i)
        End If
    Next
    EffectLogTail = r
End Function

Public Function VerifyReportInterpreter() As Boolean
    VLA_Provenance.VlaClosedToCells "VerifyReportInterpreter"
    mPass = 0
    mFail = 0
    Set mFailedNames = New Collection
    Debug.Print "===== VERIFY REPORT, INTERPRETER BACKEND (instructions.txt end state) ====="

    Dim vocabPath As String, progPath As String
    vocabPath = VLA_Tests.FindDevFile("english.vla")
    progPath = VLA_Tests.FindDevFile("instructions.txt")

    Dim d As String
    On Error Resume Next
    Dim englishText As String
    englishText = ReadTextFileUtf8(progPath)
    EnglishResetGrammar
    EnglishLoadVocabulary vocabPath
    ' IN.3: every interpreter-targeted compile so far sidesteps the
    ' vla-step/vlatraceon/at-line harness BuildSub wraps every procedure
    ' in when step tracking is on (ParseTracked's own gate - a pure
    ' passthrough when mStepTracking is False) - same convention, applied
    ' here to instructions.txt's own compile for the first time.
    ' TER-10: with the line marks the IDE's Interpret now asks for, so
    ' every sentence of the corpus runs inside its (at-line N ...) here
    ' exactly as it does from the button.
    EnglishStepTracking False
    EnglishLineMarks True
    Dim vla As String
    vla = EnglishToVla(englishText)
    EnglishLineMarks False
    EnglishStepTracking True
    If Err.Number <> 0 Then d = "compile: " & Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "in.3: instructions.txt compiles for the interpreter (step tracking off)", False, d
        Debug.Print "===== VERIFY: " & mPass & " passed, " & mFail & " failed ====="
        VerifyReportInterpreter = False
        Exit Function
    End If

    ' Never coast on a PRIOR run's leftover cells (IN3.2's own "cleared
    ' before each run" discipline, widened from one probe cell to the
    ' whole sheet): delete any existing Output sheet first, so every
    ' checked cell below was written by THIS interpreter run or not at
    ' all - "Work on sheet Output." (instructions.txt's own first real
    ' sentence) recreates it, the same create-if-missing path a genuinely
    ' fresh workbook already exercises.
    Dim prior As Worksheet
    Set prior = ActiveSheet
    Dim existing As Worksheet
    On Error Resume Next
    Set existing = ActiveWorkbook.Worksheets("Output")
    On Error GoTo 0
    If Not existing Is Nothing Then
        Application.DisplayAlerts = False
        existing.Delete
        Application.DisplayAlerts = True
    End If

    ' U.29: the corpus changes Excel's settings (its GCalc step turns
    ' calculation off), and this run is not a Run: bracketed as one is,
    ' so it leaves Excel as it found it even when the corpus stops part-way.
    Dim excelBefore As VlaExcelSettings
    VLA_IDE.VlaIdeRecordExcel excelBefore
    d = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret vla
    If Err.Number <> 0 Then
        ' IN.11: a raise here used to name only the error, not where it
        ' happened - two straight guessing rounds against the breadth
        ' pass (docs/BETA_REARVIEW.md's own IN.11 entry has the history) cost
        ' real turnaround time that the interpreter's own effect log
        ' (LogEffect, VLA_Interpreter.bas) could have closed immediately:
        ' it already records every real effect in order, so its last few
        ' entries name the exact statement that was running when this
        ' run died, without needing instructions.txt's own line numbers at
        ' all. Appended here instead of guessed at from outside.
        d = "run: " & Err.Description & " -- last effects: " & _
            EffectLogTail(VLA_Interpreter.VlaInterpreterEffectLog(), 5)
    End If
    On Error GoTo 0
    VLA_IDE.VlaIdeGiveBackExcel excelBefore
    If Len(d) > 0 Then
        Report "in.3: instructions.txt runs to completion under the interpreter", False, d
        On Error Resume Next
        prior.Activate
        On Error GoTo 0
        Debug.Print "===== VERIFY: " & mPass & " passed, " & mFail & " failed ====="
        VerifyReportInterpreter = False
        Exit Function
    End If
    ' VerifyReports stale-read fix (VLA_Runtime's own header note on
    ' VlaStampRunProvenance has the incident) - stamped as soon as the
    ' interpret itself succeeded, independent of whether the checks
    ' below pass, since it reflects who wrote the sheet, not who
    ' verified it.
    On Error Resume Next
    VLA_Runtime.VlaStampRunProvenance "interpreter"
    On Error GoTo 0

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets("Output")
    prior.Activate
    On Error GoTo 0
    If ws Is Nothing Then
        Report "in.3: the interpreter run left an Output sheet behind", False, "no Output sheet after VlaInterpret"
        Debug.Print "===== VERIFY: " & mPass & " passed, " & mFail & " failed ====="
        VerifyReportInterpreter = False
        Exit Function
    End If

    VerifyReportChecks ws
    Debug.Print "===== VERIFY: " & mPass & " passed, " & mFail & " failed ====="
    VerifyReportInterpreter = (mFail = 0)
End Function

' IN.3: convenience, VlaSelfTests's own shape (VLA_Tests_Host.bas:220) -
' both backends' end-state checks in one call, each printing its own
' summary plus one combined verdict line. ORDER STILL MATTERS - VerifyReport
' must run FIRST, while the Output sheet still holds whatever a prior
' manual emitter Run left behind, because VerifyReportInterpreter deletes
' and rebuilds that same sheet as part of its own live run - but a
' violation is no longer SILENT: VlaReadRunProvenance (VLA_Runtime.bas)
' now makes VerifyReport refuse loudly if the sheet wasn't actually
' produced by a real emitter Run, instead of quietly checking the
' interpreter's leftover cells and reporting them as emitter failures
' (the incident VlaStampRunProvenance's own header note documents - a
' full debugging session spent chasing per-rule bugs that were actually
' one stale-read bug in this harness). Does not skip VerifyReportInterpreter
' when VerifyReport fails (e.g. no prior Run at all, so no Output sheet
' yet) - the two are otherwise independent, same reasoning VlaSelfTests
' already applies to its own pure/host pair.
Public Function VerifyReports() As Boolean
    VLA_Provenance.VlaClosedToCells "VerifyReports"
    Dim emitterOk As Boolean, interpreterOk As Boolean
    Dim emitterPass As Long, emitterFail As Long, emitterFailed As Collection
    Dim interpPass As Long, interpFail As Long, interpFailed As Collection

    emitterOk = VerifyReport()
    emitterPass = mPass : emitterFail = mFail : Set emitterFailed = mFailedNames

    interpreterOk = VerifyReportInterpreter()
    interpPass = mPass : interpFail = mFail : Set interpFailed = mFailedNames

    Debug.Print "===== VERIFY REPORTS: " & IIf(emitterOk, "emitter PASS", "emitter FAIL") & _
                " (" & emitterPass & "/" & (emitterPass + emitterFail) & ")" & _
                ", " & IIf(interpreterOk, "interpreter PASS", "interpreter FAIL") & _
                " (" & interpPass & "/" & (interpPass + interpFail) & ") ====="
    Dim fn As Variant
    If emitterFail > 0 Then
        Debug.Print "----- emitter failures (" & emitterFailed.Count & ") -----"
        For Each fn In emitterFailed
            Debug.Print "  FAIL  " & fn
        Next fn
    End If
    If interpFail > 0 Then
        Debug.Print "----- interpreter failures (" & interpFailed.Count & ") -----"
        For Each fn In interpFailed
            Debug.Print "  FAIL  " & fn
        Next fn
    End If
    VerifyReports = emitterOk And interpreterOk
End Function

' Rule-12 duplicate of VLA_Tests's own ReadTextFileUtf8 (itself a
' Rule-12 duplicate of VLA_English's private VocabReadFile) - modules
' stay self-contained, same reasoning, same precedent, not called
' cross-module for a Private helper.
Private Function ReadTextFileUtf8(ByVal filePath As String) As String
    On Error GoTo ansiFallback
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2                              ' adTypeText
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile filePath
    ReadTextFileUtf8 = st.ReadText(-1)
    st.Close
    Exit Function

ansiFallback:
    On Error GoTo 0
    Dim f As Integer
    Dim b() As Byte
    f = FreeFile
    Open filePath For Binary Access Read As #f
    If LOF(f) = 0 Then
        Close #f
        ReadTextFileUtf8 = ""
        Exit Function
    End If
    ReDim b(0 To LOF(f) - 1)
    Get #f, , b
    Close #f
    ReadTextFileUtf8 = StrConv(b, vbUnicode)
End Function

' ---------------------------------------------------------------------
'  Assertion plumbing (local copy - R7: this module's whole reason for
'  existing is to be runnable, and reportable, independently of
'  VLA_Tests.bas).
' ---------------------------------------------------------------------
Private Sub CheckV(ByVal name As String, ByVal got As Variant, ByVal want As Variant)
    Report name, CStr(got) = CStr(want), "got '" & got & "', wanted '" & want & "'"
End Sub

' ---------------------------------------------------------------------
'  PROLOG.20 stage 2: the guarded assertion helpers.
'
'  VBA's `And` does not short-circuit, so `IsArray(one) And one(1, 1) =
'  42` still reads one(1, 1) on the very scalar IsArray just answered
'  False about - and a scalar is exactly what that test's own subject,
'  the 1x1 slab-read quirk, would produce if it regressed. The assertion
'  would raise instead of reporting, killing the run at the point it was
'  about to explain itself.
'
'  PRIVATE copies rather than VLA_Tests.bas's Public ones, matching the
'  isolation this module already chose for Report and ReadTextFileUtf8 -
'  a deliberate duplication, not an oversight. tools/check_test_assertion
'  _safety.ps1 holds every test module to using them.
' ---------------------------------------------------------------------

' One element of a 1-D array, compared as text, bounds-checked against
' the array's own LBound/UBound rather than an assumed base.
Private Function Arr1DItemIs(ByVal a As Variant, ByVal ix As Long, ByVal expected As String) As Boolean
    If Not IsArray(a) Then Exit Function
    If ix < LBound(a) Then Exit Function
    If ix > UBound(a) Then Exit Function
    If IsObject(a(ix)) Then Exit Function
    Arr1DItemIs = (CStr(a(ix)) = expected)
End Function

' One element of a 1-D array as DISPLAY TEXT, for a Report's detail
' argument. The detail is evaluated on EVERY call, pass or fail, so a raw
' index there kills the run on exactly the failing case the assertion was
' just made safe for - the half-fix hole tools/check_test_assertion
' _safety.ps1 exists to keep closed. Says what went wrong instead of
' raising, because a detail string that crashes destroys the run that was
' about to explain itself.
Private Function Arr1DText(ByVal a As Variant, ByVal ix As Long) As String
    If Not IsArray(a) Then Arr1DText = "<not an array>": Exit Function
    If ix < LBound(a) Then Arr1DText = "<below LBound>": Exit Function
    If ix > UBound(a) Then Arr1DText = "<above UBound>": Exit Function
    If IsObject(a(ix)) Then Arr1DText = "<object>": Exit Function
    Arr1DText = CStr(a(ix))
End Function

' One cell of a 2-D array - VlaSlabRead's own shape. BOTH dimensions are
' bounds-checked, and the array's rank is not assumed: a 1-D array
' reaching here answers False rather than raising, which is the whole
' contract.
Private Function Arr2DItemIs(ByVal a As Variant, ByVal r As Long, ByVal c As Long, ByVal expected As String) As Boolean
    If Not IsArray(a) Then Exit Function
    Dim r1 As Long, r2 As Long, c1 As Long, c2 As Long
    On Error Resume Next
    r1 = LBound(a, 1): r2 = UBound(a, 1)
    c1 = LBound(a, 2): c2 = UBound(a, 2)
    ' Err checked BEFORE `On Error GoTo 0`, which resets Err.Number -
    ' this project's own recorded VBA trap.
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0
    If r < r1 Or r > r2 Then Exit Function
    If c < c1 Or c > c2 Then Exit Function
    If IsObject(a(r, c)) Then Exit Function
    Arr2DItemIs = (CStr(a(r, c)) = expected)
End Function

' One cell of a 2-D array as DISPLAY TEXT, Arr1DText's twin, for a
' Report's detail argument. Same reason: a detail is evaluated on every
' call, so a raw index there kills the run on exactly the failing case.
Private Function Arr2DText(ByVal a As Variant, ByVal r As Long, ByVal c As Long) As String
    If Not IsArray(a) Then Arr2DText = "<not an array>": Exit Function
    Dim r1 As Long, r2 As Long, c1 As Long, c2 As Long
    On Error Resume Next
    r1 = LBound(a, 1): r2 = UBound(a, 1)
    c1 = LBound(a, 2): c2 = UBound(a, 2)
    ' Err checked BEFORE `On Error GoTo 0`, which resets Err.Number.
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Arr2DText = "<not 2-D>"
        Exit Function
    End If
    On Error GoTo 0
    If r < r1 Or r > r2 Then Arr2DText = "<row out of range>": Exit Function
    If c < c1 Or c > c2 Then Arr2DText = "<col out of range>": Exit Function
    If IsObject(a(r, c)) Then Arr2DText = "<object>": Exit Function
    Arr2DText = CStr(a(r, c))
End Function

' One item of a Collection - Item(n) past the end raises, on precisely
' the run where the count was wrong.
Private Function CollItemIs(ByVal c As Collection, ByVal ix As Long, ByVal expected As String) As Boolean
    If c Is Nothing Then Exit Function
    If ix < 1 Then Exit Function
    If ix > c.Count Then Exit Function
    If IsObject(c.Item(ix)) Then Exit Function
    CollItemIs = (CStr(c.Item(ix)) = expected)
End Function

Private Sub Report(ByVal name As String, ByVal ok As Boolean, ByVal detail As String)
    If VLA.mProfileOn Then VLA_DevRig.VlaProfilePin name   ' P-PRELUDE: as VLA_Tests.Report's
    If ok Then
        mPass = mPass + 1
        Debug.Print "  PASS  " & name
    Else
        mFail = mFail + 1
        Debug.Print "  FAIL  " & name & " - " & detail
        If Not mFailedNames Is Nothing Then mFailedNames.Add name & " - " & detail
    End If
    If VLA.mProfileOn Then VLA_DevRig.VlaProfilePinShown
End Sub

' ---------------------------------------------------------------------
'  L-SHEET-HELPERS: the sheet helpers on a scratch workbook, under both
'  backends. The interpreter half runs each helper through VlaInterpret
'  (TryRuntimeHelper's native Cases) and reads the workbook back
'  natively: the names in tab order with their visibility, the active
'  sheet, a cell. Every refusal is read as the words it arrives in. The
'  emitter half compiles the same acts as one scratch program
'  (VlaTryBuild, VlaCompileToModule, Application.Run - CheckStmtParity's
'  route) on a second scratch workbook, runs the same program through the
'  interpreter on a third, and holds the three end states equal, so the
'  backends agree sheet for sheet. A refusal under the emitter is the
'  helper's own raise, reached by a direct call from VBA exactly as
'  compiled code reaches it; Application.Run cannot carry one back
'  (IN.15), so refusals are pinned through the interpreter and by direct
'  calls, never through Application.Run. AS.6-guarded: a raise anywhere
'  reports FAIL under this test's name and still closes every scratch
'  workbook. Every read goes through a helper that answers "" or False
'  for a sheet that is not there, so a failed step never stops the rest.
' ---------------------------------------------------------------------
Private Sub TestSheetHelpersHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook, wb2 As Workbook, wb3 As Workbook
    Dim d As String
    Dim frame As Object
    Dim made As String
    Dim nBefore As Long
    On Error GoTo failed

    ' --- the interpreter half, act by act --------------------------------
    Set wb = SheetScratchWorkbook()
    SheetAct wb, "(vlacopysheet ""Beta"" ""after"" ""Gamma"" ""Beta2"")", d
    Report "sheet helpers: copy after a named sheet, with a name", _
           Len(d) = 0 And SheetOrder(wb) = "Alpha,Beta,Gamma,Beta2", d & " order: " & SheetOrder(wb)
    Report "sheet helpers: the copy holds the source's cells", SheetCellText(wb, "Beta2", "A1") = "beta", _
           "got '" & SheetCellText(wb, "Beta2", "A1") & "'"
    Report "sheet helpers: copy leaves the active sheet as it was", SheetActiveName(wb) = "Alpha", "active: " & SheetActiveName(wb)

    Set frame = SheetAct(wb, "(begin (dim made) (set! made (vlacopysheet ""Beta"" ""before"" ""Alpha"" """")))", d)
    made = ""
    If Len(d) = 0 Then made = CStr(VLA_Runtime.VlaDictGet(frame, "made"))
    Report "sheet helpers: a bare copy before a named sheet takes Excel's own name, which comes back", _
           Len(d) = 0 And made = "Beta (2)" And SheetOrder(wb) = "Beta (2),Alpha,Beta,Gamma,Beta2", _
           d & " made '" & made & "' order: " & SheetOrder(wb)
    Report "sheet helpers: a bare copy leaves the active sheet as it was", SheetActiveName(wb) = "Alpha", "active: " & SheetActiveName(wb)

    SheetAct wb, "(vlamovesheet ""Beta (2)"" ""last"" """")", d
    Report "sheet helpers: move last", Len(d) = 0 And SheetOrder(wb) = "Alpha,Beta,Gamma,Beta2,Beta (2)", d & " order: " & SheetOrder(wb)
    SheetAct wb, "(vlamovesheet ""Beta (2)"" ""last"" """")", d
    Report "sheet helpers: a sheet already last stays, and the sentence succeeds (a rerun is safe)", _
           Len(d) = 0 And SheetOrder(wb) = "Alpha,Beta,Gamma,Beta2,Beta (2)", d & " order: " & SheetOrder(wb)
    SheetAct wb, "(vlamovesheet ""Beta2"" ""before"" ""Alpha"")", d
    Report "sheet helpers: move before a named sheet", Len(d) = 0 And SheetOrder(wb) = "Beta2,Alpha,Beta,Gamma,Beta (2)", d & " order: " & SheetOrder(wb)
    Report "sheet helpers: move leaves the active sheet as it was", SheetActiveName(wb) = "Alpha", "active: " & SheetActiveName(wb)

    SheetAct wb, "(vlarenamesheet ""Beta (2)"" ""Delta"")", d
    Report "sheet helpers: rename", Len(d) = 0 And SheetOrder(wb) = "Beta2,Alpha,Beta,Gamma,Delta", d & " order: " & SheetOrder(wb)
    SheetAct wb, "(vlarenamesheet ""Delta"" ""DELTA"")", d
    Report "sheet helpers: a rename that changes only case is allowed", Len(d) = 0 And SheetOrder(wb) = "Beta2,Alpha,Beta,Gamma,DELTA", d & " order: " & SheetOrder(wb)

    SheetAct wb, "(vlahidesheet ""DELTA"")", d
    Report "sheet helpers: hide", Len(d) = 0 And SheetOrder(wb) = "Beta2,Alpha,Beta,Gamma,DELTA(hidden)", d & " order: " & SheetOrder(wb)
    SheetAct wb, "(vlahidesheet ""DELTA"")", d
    Report "sheet helpers: hiding a hidden sheet does nothing and refuses nothing", _
           Len(d) = 0 And SheetOrder(wb) = "Beta2,Alpha,Beta,Gamma,DELTA(hidden)", d & " order: " & SheetOrder(wb)
    SheetAct wb, "(vlashowsheet ""DELTA"")", d
    Report "sheet helpers: show", Len(d) = 0 And SheetOrder(wb) = "Beta2,Alpha,Beta,Gamma,DELTA", d & " order: " & SheetOrder(wb)
    SheetAct wb, "(vlashowsheet ""DELTA"")", d
    Report "sheet helpers: showing a sheet already showing does nothing and refuses nothing", _
           Len(d) = 0 And SheetOrder(wb) = "Beta2,Alpha,Beta,Gamma,DELTA", d & " order: " & SheetOrder(wb)
    Report "sheet helpers: hide and show leave the active sheet as it was", SheetActiveName(wb) = "Alpha", "active: " & SheetActiveName(wb)

    SheetAct wb, "(vlaaddsheetat ""Eps"" ""before"" ""Beta"")", d
    Report "sheet helpers: add before a named sheet", Len(d) = 0 And SheetOrder(wb) = "Beta2,Alpha,Eps,Beta,Gamma,DELTA", d & " order: " & SheetOrder(wb)
    Report "sheet helpers: add leaves the active sheet as it was", SheetActiveName(wb) = "Alpha", "active: " & SheetActiveName(wb)
    SheetAct wb, "(vlaaddsheetat ""Zeta"" ""last"" """")", d
    Report "sheet helpers: add last", Len(d) = 0 And SheetOrder(wb) = "Beta2,Alpha,Eps,Beta,Gamma,DELTA,Zeta", d & " order: " & SheetOrder(wb)

    SheetAct wb, "(vlaclearsheet ""Gamma"")", d
    Report "sheet helpers: clear empties the sheet's cells", Len(d) = 0 And SheetCellText(wb, "Gamma", "A1") = "", _
           d & " A1: '" & SheetCellText(wb, "Gamma", "A1") & "'"

    Report "sheet helpers: sheet-exists answers True for a sheet that is there", SheetExistsSays("DELTA") = "True", "got " & SheetExistsSays("DELTA")
    Report "sheet helpers: sheet-exists answers False for one that is not", SheetExistsSays("Nope") = "False", "got " & SheetExistsSays("Nope")

    SheetAct wb, "(vladeletesheet ""Zeta"")", d
    Report "sheet helpers: delete", Len(d) = 0 And SheetOrder(wb) = "Beta2,Alpha,Eps,Beta,Gamma,DELTA", d & " order: " & SheetOrder(wb)

    ' --- the refusals, each in its words ----------------------------------
    SheetAct wb, "(vlacopysheet ""Nope"" ""after"" ""Alpha"" """")", d
    Report "sheet helpers: a sheet that is not there is refused by name", InStr(1, d, "no sheet called ""Nope""", vbTextCompare) > 0, "got: " & d
    SheetAct wb, "(vlacopysheet ""Beta"" ""after"" ""Nope"" """")", d
    Report "sheet helpers: an anchor that is not there is refused by name", InStr(1, d, "no sheet called ""Nope""", vbTextCompare) > 0, "got: " & d
    SheetAct wb, "(vlacopysheet ""Beta"" ""after"" ""Alpha"" ""Gamma"")", d
    Report "sheet helpers: a copy named for a sheet that exists is refused before the copy", _
           InStr(1, d, "already exists, so the copy", vbTextCompare) > 0 And SheetOrder(wb) = "Beta2,Alpha,Eps,Beta,Gamma,DELTA", _
           "got: " & d & " order: " & SheetOrder(wb)
    SheetAct wb, "(vlacopysheet ""Beta"" ""sideways"" ""Alpha"" """")", d
    Report "sheet helpers: a position word not after, before or last is refused", InStr(1, d, "after, before, or last", vbTextCompare) > 0, "got: " & d
    SheetAct wb, "(vlacopysheet ""Beta"" ""after"" """" """")", d
    Report "sheet helpers: after with no sheet name is refused", InStr(1, d, "needs a sheet name", vbTextCompare) > 0, "got: " & d
    SheetAct wb, "(vlamovesheet ""Beta"" ""after"" ""Beta"")", d
    Report "sheet helpers: a move after itself is refused", InStr(1, d, "after or before itself", vbTextCompare) > 0, "got: " & d
    SheetAct wb, "(vlarenamesheet ""Beta"" ""Gamma"")", d
    Report "sheet helpers: a rename to another sheet's name is refused", InStr(1, d, "already exists", vbTextCompare) > 0 And SheetExistsSays("Beta") = "True", "got: " & d
    SheetAct wb, "(vlarenamesheet ""Beta"" ""VLAu_Main_Beta"")", d
    Report "sheet helpers: a rename to a name Frazaro keeps is refused", InStr(1, d, "Frazaro keeps", vbTextCompare) > 0, "got: " & d
    SheetAct wb, "(vlaaddsheetat ""Frazaro (x)"" ""last"" """")", d
    Report "sheet helpers: adding a sheet with a program tab's name is refused", InStr(1, d, "Frazaro keeps", vbTextCompare) > 0, "got: " & d
    SheetAct wb, "(vlahidesheet ""Alpha"")", d
    Report "sheet helpers: hiding the sheet the program is working on is refused", _
           InStr(1, d, "working on", vbTextCompare) > 0 And SheetOrder(wb) = "Beta2,Alpha,Eps,Beta,Gamma,DELTA", "got: " & d & " order: " & SheetOrder(wb)

    SheetSetVisible wb, "DELTA", xlSheetVeryHidden
    SheetAct wb, "(vlashowsheet ""DELTA"")", d
    Report "sheet helpers: a very-hidden sheet is never shown", InStr(1, d, "hidden in a way Frazaro never changes", vbTextCompare) > 0, "got: " & d
    SheetAct wb, "(vlacopysheet ""DELTA"" ""last"" """" """")", d
    Report "sheet helpers: a very-hidden sheet is never copied", InStr(1, d, "hidden in a way Frazaro never changes", vbTextCompare) > 0, "got: " & d
    SheetSetVisible wb, "DELTA", xlSheetVisible

    ' VLA_Log and not a "Frazaro" tab, so the IDE's sheet-event sink never
    ' sees a workspace-shaped sheet in a scratch workbook; the program-tab
    ' shapes are pinned purely in TestSheetHelperNames.
    SheetAddNamed wb, "VLA_Log"
    SheetAct wb, "(vlacopysheet ""VLA_Log"" ""last"" """" """")", d
    Report "sheet helpers: one of Frazaro's own sheets is never copied", InStr(1, d, "Frazaro's own", vbTextCompare) > 0, "got: " & d
    SheetAct wb, "(vladeletesheet ""VLA_Log"")", d
    Report "sheet helpers: one of Frazaro's own sheets is never deleted", InStr(1, d, "Frazaro's own", vbTextCompare) > 0 And SheetExistsSays("VLA_Log") = "True", "got: " & d
    SheetRemove wb, "VLA_Log"

    wb.Protect Structure:=True
    SheetAct wb, "(vlacopysheet ""Beta"" ""last"" """" """")", d
    Report "sheet helpers: a structure-protected workbook is refused in words", InStr(1, d, "structure is protected", vbTextCompare) > 0, "got: " & d
    wb.Unprotect

    SheetSetVisible wb, "Beta2", xlSheetHidden
    SheetSetVisible wb, "Eps", xlSheetHidden
    SheetSetVisible wb, "Beta", xlSheetHidden
    SheetSetVisible wb, "Gamma", xlSheetHidden
    SheetSetVisible wb, "DELTA", xlSheetHidden
    SheetAct wb, "(vladeletesheet ""Alpha"")", d
    Report "sheet helpers: deleting the only worksheet showing is refused", _
           InStr(1, d, "only worksheet showing", vbTextCompare) > 0 And SheetExistsSays("Alpha") = "True", "got: " & d
    SheetSetVisible wb, "Beta2", xlSheetVisible
    SheetSetVisible wb, "Eps", xlSheetVisible
    SheetSetVisible wb, "Beta", xlSheetVisible
    SheetSetVisible wb, "Gamma", xlSheetVisible
    SheetSetVisible wb, "DELTA", xlSheetVisible

    nBefore = wb.Worksheets.Count
    SheetAct wb, "(vlacopysheet ""Beta"" ""after"" ""Gamma"" ""Beta2"")", d
    Report "sheet helpers: a rerun of a named copy refuses and leaves nothing behind", _
           InStr(1, d, "already exists", vbTextCompare) > 0 And wb.Worksheets.Count = nBefore, "got: " & d & " sheets: " & wb.Worksheets.Count

    ' --- the emitter half: the same acts compiled, and the interpreter on a
    '     third workbook, three end states held equal ----------------------
    Dim programVla As String
    programVla = "(vlacopysheet ""Beta"" ""after"" ""Gamma"" ""Beta2"")" & vbCrLf & _
                 "(vlamovesheet ""Beta2"" ""before"" ""Alpha"")" & vbCrLf & _
                 "(vlamovesheet ""Beta2"" ""last"" """")" & vbCrLf & _
                 "(vlarenamesheet ""Beta2"" ""Delta"")" & vbCrLf & _
                 "(vlahidesheet ""Delta"")" & vbCrLf & _
                 "(vlashowsheet ""Delta"")" & vbCrLf & _
                 "(vlaaddsheetat ""Eps"" ""before"" ""Beta"")" & vbCrLf & _
                 "(vlaclearsheet ""Gamma"")" & vbCrLf & _
                 "(vladeletesheet ""Eps"")"
    Set wb2 = SheetScratchWorkbook()
    DropParityScratch "VLA_Scratch_Sheets"
    Dim scratch As String
    scratch = VLA_DevRig.VlaTryBuild(programVla)
    VLA.VlaCompileToModule scratch, "VLA_Scratch_Sheets", ThisWorkbook
    wb2.Activate
    Application.Run "'" & ThisWorkbook.Name & "'!VLA_Scratch_Sheets.vla_scratch"
    DropParityScratch "VLA_Scratch_Sheets"
    Report "sheet helpers: the compiled program reaches the expected end state", _
           SheetOrder(wb2) = "Alpha,Beta,Gamma,Delta" And SheetCellText(wb2, "Gamma", "A1") = "" And SheetActiveName(wb2) = "Alpha", _
           "order: " & SheetOrder(wb2) & " Gamma!A1: '" & SheetCellText(wb2, "Gamma", "A1") & "' active: " & SheetActiveName(wb2)

    Set wb3 = SheetScratchWorkbook()
    SheetAct wb3, "(begin " & Replace(programVla, vbCrLf, " ") & ")", d
    Report "sheet helpers: the interpreter reaches the same end state as the compiled program", _
           Len(d) = 0 And SheetOrder(wb3) = SheetOrder(wb2) And SheetCellText(wb3, "Gamma", "A1") = "" And SheetActiveName(wb3) = SheetActiveName(wb2), _
           d & " interpreter: " & SheetOrder(wb3) & " emitter: " & SheetOrder(wb2)

    SheetCloseAll wb, wb2, wb3, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "sheet helpers: unexpected error", False, d
    On Error Resume Next
    DropParityScratch "VLA_Scratch_Sheets"
    SheetCloseAll wb, wb2, wb3, priorWb
    On Error GoTo 0
End Sub

' A fresh scratch workbook: Alpha, Beta (A1 "beta"), Gamma (A1 "gamma"),
' in that order, Alpha active, whatever Excel's new-workbook sheet count is.
Private Function SheetScratchWorkbook() As Workbook
    Dim wb As Workbook
    Set wb = Workbooks.Add
    Application.DisplayAlerts = False
    Do While wb.Worksheets.Count > 1
        wb.Worksheets(wb.Worksheets.Count).Delete
    Loop
    Application.DisplayAlerts = True
    wb.Worksheets(1).Name = "Alpha"
    Dim ws As Worksheet
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets("Alpha"))
    ws.Name = "Beta"
    ws.Range("A1").Value = "beta"
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets("Beta"))
    ws.Name = "Gamma"
    ws.Range("A1").Value = "gamma"
    wb.Worksheets("Alpha").Activate
    Set SheetScratchWorkbook = wb
End Function

' One form through the interpreter on a scratch workbook, which it makes
' active first; the refusal's words, or "", come back in d, and the frame
' comes back for a value to be read.
Private Function SheetAct(ByVal wb As Workbook, ByVal vla As String, ByRef d As String) As Object
    d = ""
    wb.Activate
    On Error Resume Next
    Set SheetAct = VLA_Interpreter.VlaInterpret(vla, wb)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
End Function

' The worksheet names in tab order, comma-joined, a hidden one marked.
Private Function SheetOrder(ByVal wb As Workbook) As String
    Dim i As Long
    Dim r As String
    For i = 1 To wb.Worksheets.Count
        If i > 1 Then r = r & ","
        r = r & wb.Worksheets(i).Name
        If wb.Worksheets(i).Visible = xlSheetHidden Then r = r & "(hidden)"
        If wb.Worksheets(i).Visible = xlSheetVeryHidden Then r = r & "(very hidden)"
    Next
    SheetOrder = r
End Function

Private Function SheetActiveName(ByVal wb As Workbook) As String
    On Error Resume Next
    SheetActiveName = wb.ActiveSheet.Name
    On Error GoTo 0
End Function

' A cell's text, "" when the sheet is not there.
Private Function SheetCellText(ByVal wb As Workbook, ByVal sheetName As String, ByVal addr As String) As String
    On Error Resume Next
    SheetCellText = CStr(wb.Worksheets(sheetName).Range(addr).Value)
    On Error GoTo 0
End Function

' A tab's color as text, "" when the sheet is not there; a tab with no
' color of its own reads False.
Private Function SheetTabColor(ByVal wb As Workbook, ByVal sheetName As String) As String
    On Error Resume Next
    SheetTabColor = CStr(wb.Worksheets(sheetName).Tab.Color)
    On Error GoTo 0
End Function

' (vlasheetexists "name") through the interpreter's generic tier, as text:
' "True", "False", or the error's words.
Private Function SheetExistsSays(ByVal sheetName As String) As String
    Dim v As Variant
    On Error Resume Next
    v = VLA_Interpreter.VlaEvalExpression("(vlasheetexists """ & sheetName & """)")
    If Err.Number <> 0 Then
        SheetExistsSays = "error: " & Err.Description
    Else
        SheetExistsSays = CStr(v)
    End If
    On Error GoTo 0
End Function

Private Sub SheetSetVisible(ByVal wb As Workbook, ByVal sheetName As String, ByVal state As Long)
    On Error Resume Next
    wb.Worksheets(sheetName).Visible = state
    On Error GoTo 0
End Sub

Private Sub SheetAddNamed(ByVal wb As Workbook, ByVal sheetName As String)
    Dim prior As Object
    Set prior = wb.ActiveSheet
    Dim ws As Worksheet
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = sheetName
    prior.Activate
End Sub

Private Sub SheetRemove(ByVal wb As Workbook, ByVal sheetName As String)
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets(sheetName).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
End Sub

' Every scratch workbook closed without saving, the prior one active again.
Private Sub SheetCloseAll(ByVal wb As Workbook, ByVal wb2 As Workbook, ByVal wb3 As Workbook, ByVal priorWb As Workbook)
    Application.DisplayAlerts = False
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    If Not wb2 Is Nothing Then wb2.Close SaveChanges:=False
    If Not wb3 Is Nothing Then wb3.Close SaveChanges:=False
    priorWb.Activate
    On Error GoTo 0
    Application.DisplayAlerts = True
End Sub

' U.32: Undo's roster on a scratch workbook, without a Run, a button or a
' dialog. The snapshot is taken through its public door with a program of
' two helper rows; the roster sheet, the copies and the tombstones are read
' back; the run's acts are done natively - a rename, a clear, a bare copy,
' a move, a hide, a show, an add, another sheet made active - and the
' put-back goes through its door, with the order, visibility, names, cells
' and active sheet read back natively and the report held list by list.
' Then a second put-back moves nothing, a record that cannot be read is
' said in words with the copies still put back, and a Run from before the
' roster puts its copies back as ever. VLA_Log and not a "Frazaro" tab, as
' TestSheetHelpersHost does, so no workspace-shaped sheet is in a scratch
' workbook.
Private Sub TestUndoRosterHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook, wb2 As Workbook
    Dim d As String
    Dim rep As VlaUndoReport
    On Error GoTo failed

    Set wb = SheetScratchWorkbook()
    SheetAddNamed wb, "Delta"
    SheetSetVisible wb, "Delta", xlSheetHidden
    SheetAddNamed wb, "VLA_Log"
    wb.Worksheets("Alpha").Activate

    ' The snapshot.
    VLA_IDE.VlaIdeTakeRunSnapshot wb, "(rename-sheet ""Beta"" ""Twin"")" & vbCrLf & "(clear-sheet ""Gamma"")", "U32", "Frazaro (U32)"
    Report "undo roster: the snapshot leaves the roster sheet, very hidden", UndoSheetVis(wb, "VLAs_U32_Sheets") = xlSheetVeryHidden, "order: " & SheetOrder(wb)
    Report "undo roster: the helper rows' sheets are copied and the names they give tombstoned", _
           UndoSheetVis(wb, "VLAu_U32_Beta") = xlSheetVeryHidden And UndoSheetVis(wb, "VLAu_U32_Gamma") = xlSheetVeryHidden _
           And UndoSheetVis(wb, "VLAd_U32_Twin") = xlSheetVeryHidden And UndoSheetVis(wb, "VLAd_U32_Output") = xlSheetVeryHidden, _
           "order: " & SheetOrder(wb)
    CheckV "undo roster: the record names every sheet but the snapshots, in order, with its visibility and the active sheet", _
           UndoRosterText(wb), "Frazaro.Undo:1|active:Alpha|visible:Alpha|visible:Beta|visible:Gamma|hidden:Delta|visible:VLA_Log"
    CheckV "undo roster: the snapshot leaves the sheets a person sees as they were", UndoUserOrder(wb), "Alpha,Beta,Gamma,Delta(hidden),VLA_Log"

    ' The run's acts, natively. The bare copy goes Before the first sheet,
    ' where Excel's placing is exact: made After Gamma it landed past the
    ' hidden Delta beside it (the owner's run, 2026-10-08), since Excel
    ' places a copied or moved sheet by the visible tabs - before the first
    ' visible sheet after the anchor, or after the last visible one when
    ' none follows.
    wb.Worksheets("Beta").Name = "Twin"
    wb.Worksheets("Gamma").Cells.Clear
    wb.Worksheets("Alpha").Copy Before:=wb.Worksheets("Alpha")
    wb.Worksheets("Twin").Move Before:=wb.Worksheets("Alpha")
    wb.Worksheets("Gamma").Visible = xlSheetHidden
    wb.Worksheets("Delta").Visible = xlSheetVisible
    SheetAddNamed wb, "Extra"
    wb.Worksheets("Delta").Activate
    CheckV "undo roster: the run's acts, as the fixture has them", UndoUserOrder(wb) & "; active " & SheetActiveName(wb), _
           "Alpha (2),Twin,Alpha,Gamma(hidden),Delta,VLA_Log,Extra; active Delta"

    ' The put-back. The copies come back in their snapshots' tab order,
    ' which is the reverse of the targets' (Gamma, then Beta): each copy is
    ' made After the very-hidden last sheet and so lands right after the last
    ' visible sheet, ahead of the ones made before it. A tombstone, added
    ' rather than copied, lands right before that sheet instead and keeps its
    ' making order (the owner's live run, 2026-10-08: "lsh2, Lsh2 Twin").
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "U32", rep)
    CheckV "undo roster: the put-back finishes", d, ""
    CheckV "undo roster: the old name back in its place from its copy, the new name gone, the cleared sheet back and shown again, the shown sheet hidden again, the order as recorded, and a bare copy and a sheet no row named left standing", _
           UndoUserOrder(wb), "Alpha (2),Alpha,Beta,Gamma,Delta(hidden),VLA_Log,Extra"
    CheckV "undo roster: the cells came back with the copies", SheetCellText(wb, "Beta", "A1") & "," & SheetCellText(wb, "Gamma", "A1"), "beta,gamma"
    CheckV "undo roster: the sheet active before the Run is active again", SheetActiveName(wb), "Alpha"
    CheckV "undo roster: the report, list by list", UndoReportText(rep), _
           "restored=Gamma, Beta;removed=Twin;shown=Gamma;hidden=Delta;moved=Beta;activated=Alpha;missing=;problem=;roster=True"

    ' A second put-back: the copies again, in place, the roster with nothing to do.
    Dim rep2 As VlaUndoReport
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "U32", rep2)
    CheckV "undo roster: a second put-back finishes", d, ""
    CheckV "undo roster: and shows, moves, hides and activates nothing", UndoReportText(rep2), _
           "restored=Gamma, Beta;removed=;shown=;hidden=;moved=;activated=;missing=;problem=;roster=True"
    CheckV "undo roster: the sheets stay as recorded", UndoUserOrder(wb) & "; active " & SheetActiveName(wb), _
           "Alpha (2),Alpha,Beta,Gamma,Delta(hidden),VLA_Log,Extra; active Alpha"

    ' A record that cannot be read: said in the report, the copies still put back.
    Dim rost As Worksheet
    Set rost = wb.Worksheets("VLAs_U32_Sheets")
    rost.Cells(1, 1).Value = "'not a roster"
    wb.Worksheets("Gamma").Range("A1").Value = "changed"
    Dim rep3 As VlaUndoReport
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "U32", rep3)
    Report "undo roster: an unreadable record is said in words, naming its sheet, with the copies still put back", _
           Len(d) = 0 And InStr(rep3.rosterProblem, "on its sheet 'VLAs_U32_Sheets'") > 0 And InStr(rep3.rosterProblem, "(its first line is 'not a roster'") > 0 _
           And SheetCellText(wb, "Gamma", "A1") = "gamma", _
           d & " | " & rep3.rosterProblem & " | Gamma!A1 '" & SheetCellText(wb, "Gamma", "A1") & "'"
    Report "undo roster: and the record stays for the next Run to replace", rep3.hadRoster And UndoSheetVis(wb, "VLAs_U32_Sheets") = xlSheetVeryHidden, _
           "roster " & rep3.hadRoster & ", visibility " & UndoSheetVis(wb, "VLAs_U32_Sheets")

    ' A Run from before the roster: the copies as ever, no roster lines.
    rost.Visible = xlSheetVisible
    Application.DisplayAlerts = False
    rost.Delete
    Application.DisplayAlerts = True
    Dim rep4 As VlaUndoReport
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "U32", rep4)
    CheckV "undo roster: a Run from before the roster puts its copies back and says nothing of a roster", _
           d & "|" & UndoReportText(rep4), "|restored=Gamma, Beta;removed=;shown=;hidden=;moved=;activated=;missing=;problem=;roster=False"

    ' A sheet a sentence names by a bare name is scanned, and so copied, in
    ' lower case; its copy comes back under the sheet's own spelling, the
    ' roster's, where it used to come back renamed "beta".
    Set wb2 = SheetScratchWorkbook()
    VLA_IDE.VlaIdeTakeRunSnapshot wb2, "Go to sheet Beta.", "U32S", "Frazaro (U32S)"
    Report "undo roster: a bare name is scanned, and so copied, in lower case", _
           UndoSheetVis(wb2, "VLAu_U32S_beta") = xlSheetVeryHidden And UndoExactName(wb2, "VLAu_U32S_beta") = "VLAu_U32S_beta", _
           "order: " & SheetOrder(wb2)
    wb2.Worksheets("Beta").Range("A1").Value = "changed"
    Dim rep5 As VlaUndoReport
    d = VLA_IDE.VlaIdePutBackLastRun(wb2, "U32S", rep5)
    CheckV "undo roster: the copy comes back under the sheet's own spelling, its cells with it, and the dialog says that name", _
           d & "|" & UndoExactName(wb2, "beta") & "|" & SheetCellText(wb2, "Beta", "A1") & "|" & rep5.restored, "|Beta|beta|Beta"

    SheetCloseAll wb, wb2, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "undo roster: unexpected error", False, d
    On Error Resume Next
    SheetCloseAll wb, wb2, Nothing, priorWb
    On Error GoTo 0
End Sub

' U.32: a sheet's name exactly as Excel spells it, found without case; ""
' when there is none.
Private Function UndoExactName(ByVal wb As Workbook, ByVal sheetName As String) As String
    On Error Resume Next
    UndoExactName = wb.Worksheets(sheetName).Name
    On Error GoTo 0
End Function

' U.32: a sheet's visibility, -2 when it is not there.
Private Function UndoSheetVis(ByVal wb As Workbook, ByVal sheetName As String) As Long
    UndoSheetVis = -2
    On Error Resume Next
    UndoSheetVis = wb.Worksheets(sheetName).Visible
    On Error GoTo 0
End Function

' U.32: the roster sheet's lines, joined with |; "" when there is none.
Private Function UndoRosterText(ByVal wb As Workbook) As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets("VLAs_U32_Sheets")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    Dim r As Long
    Dim t As String
    r = 1
    Do While Len(CStr(ws.Cells(r, 1).Value)) > 0
        If r > 1 Then t = t & "|"
        t = t & CStr(ws.Cells(r, 1).Value)
        r = r + 1
    Loop
    UndoRosterText = t
End Function

' U.32: the worksheets that are no snapshot sheet of Frazaro's, in tab
' order, a hidden one marked - the tabs as a person sees them.
Private Function UndoUserOrder(ByVal wb As Workbook) As String
    Dim i As Long
    Dim r As String
    For i = 1 To wb.Worksheets.Count
        If Len(VLA_IDE.VlaIdeSnapshotKind(wb.Worksheets(i).Name)) = 0 Then
            If Len(r) > 0 Then r = r & ","
            r = r & wb.Worksheets(i).Name
            If wb.Worksheets(i).Visible = xlSheetHidden Then r = r & "(hidden)"
            If wb.Worksheets(i).Visible = xlSheetVeryHidden Then r = r & "(very hidden)"
        End If
    Next
    UndoUserOrder = r
End Function

' U.32: a put-back's report as one line.
Private Function UndoReportText(ByRef rep As VlaUndoReport) As String
    UndoReportText = "restored=" & rep.restored & ";removed=" & rep.removed & ";shown=" & rep.shown & ";hidden=" & rep.hidden & _
                     ";moved=" & rep.moved & ";activated=" & rep.activated & ";missing=" & rep.missing & ";problem=" & rep.rosterProblem & _
                     ";roster=" & rep.hadRoster
End Function

' ---------------------------------------------------------------------
'  G-TABS slice 1: what the sheet sentences stand on, on scratch
'  workbooks. The count (VLA_Runtime.VlaSheetCount) through the
'  interpreter's native Case and compiled: a workbook's sheets, one a
'  person hid among them, never one hidden from Excel's Unhide list and
'  never one of Frazaro's own (VLA_Log and not a "Frazaro" tab, as
'  TestSheetHelpersHost has it). Then six of the sentences as one
'  program through the interpreter, translated as Interpret translates
'  them, with the tabs, the cells, the active sheet and the two values
'  read back natively. Then Undo over a rename and a named copy: the
'  snapshot is handed the program's translation, as a Run hands it, so
'  the name the rename gives and the name the copy is called are marked
'  and the put-back removes both, where a scan of the sentences alone
'  read neither name and left both sheets standing. The sheets are named
'  in quotes, since a bare word names a sheet in lower case. AS.6-guarded,
'  as TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestSheetSentencesHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook, wb2 As Workbook
    Dim d As String
    Dim frame As Object
    Dim vlaSrc As String
    Dim sentences As String
    Dim scratch As String
    Dim compiled As Variant
    Dim rep As VlaUndoReport
    On Error GoTo failed

    ' --- the count, under both backends ----------------------------------
    Set wb = SheetScratchWorkbook()
    CheckV "sheet sentences: the count is the workbook's sheets", SheetCountSays(wb), "3"
    SheetSetVisible wb, "Gamma", xlSheetHidden
    CheckV "sheet sentences: a hidden sheet is counted, since Show sheet brings it back", SheetCountSays(wb), "3"
    SheetSetVisible wb, "Gamma", xlSheetVeryHidden
    CheckV "sheet sentences: a sheet hidden from Excel's Unhide list is not counted", SheetCountSays(wb), "2"
    SheetSetVisible wb, "Gamma", xlSheetVisible
    SheetAddNamed wb, "VLA_Log"
    CheckV "sheet sentences: one of Frazaro's own sheets is not counted", SheetCountSays(wb), "3"

    DropParityScratch "VLA_Scratch_Tabs"
    scratch = VLA_DevRig.VlaTryValueBuild("(vlasheetcount)")
    VLA.VlaCompileToModule scratch, "VLA_Scratch_Tabs", ThisWorkbook
    wb.Activate
    compiled = Application.Run("'" & ThisWorkbook.Name & "'!VLA_Scratch_Tabs.vla_scratch_value")
    DropParityScratch "VLA_Scratch_Tabs"
    CheckV "sheet sentences: compiled, the count is the same number", CStr(compiled), "3"
    SheetRemove wb, "VLA_Log"

    ' --- six sentences as one program, through the interpreter -----------
    sentences = "Set n to the number of sheets." & vbCrLf & _
                "Set here to the name of this sheet." & vbCrLf & _
                "Rename sheet ""Beta"" to ""Twin""." & vbCrLf & _
                "Copy sheet ""Gamma"" and call it ""Spare""." & vbCrLf & _
                "Move sheet ""Spare"" before sheet ""Alpha""." & vbCrLf & _
                "Hide sheet ""Twin""."
    vlaSrc = SheetSentencesVla(sentences, d)
    Report "sheet sentences: six of the sentences translate as one program", Len(d) = 0, d
    Set frame = SheetAct(wb, vlaSrc, d)
    Report "sheet sentences: and run under the interpreter", Len(d) = 0, d
    CheckV "sheet sentences: the count and the sheet's name are read into their names", _
           SheetFrameText(frame, "n") & "," & SheetFrameText(frame, "here"), "3,Alpha"
    CheckV "sheet sentences: a rename, a named copy beside its sheet, a move and a hide leave the tabs as the sentences say", _
           SheetOrder(wb), "Spare,Alpha,Twin(hidden),Gamma"
    CheckV "sheet sentences: the renamed sheet and the copy hold their cells", _
           SheetCellText(wb, "Twin", "A1") & "," & SheetCellText(wb, "Spare", "A1"), "beta,gamma"
    CheckV "sheet sentences: none of them moves the program to another sheet", SheetActiveName(wb), "Alpha"

    ' --- Undo over a rename and a named copy ------------------------------
    Set wb2 = SheetScratchWorkbook()
    sentences = "Rename sheet ""Beta"" to ""Twin""." & vbCrLf & _
                "Copy sheet ""Gamma"" and call it ""Spare""."
    vlaSrc = SheetSentencesVla(sentences, d)
    VLA_IDE.VlaIdeTakeRunSnapshot wb2, sentences, "TABS", "Frazaro (TABS)", vlaSrc
    Report "sheet sentences: the snapshot copies the two sheets the sentences change and marks the two names they give, read off the translation", _
           UndoSheetVis(wb2, "VLAu_TABS_Beta") = xlSheetVeryHidden And UndoSheetVis(wb2, "VLAu_TABS_Gamma") = xlSheetVeryHidden _
           And UndoSheetVis(wb2, "VLAd_TABS_Twin") = xlSheetVeryHidden And UndoSheetVis(wb2, "VLAd_TABS_Spare") = xlSheetVeryHidden, _
           d & " order: " & SheetOrder(wb2)
    SheetAct wb2, vlaSrc, d
    CheckV "sheet sentences: the two sentences run, their snapshot standing", d & "|" & UndoUserOrder(wb2), "|Alpha,Twin,Gamma,Spare"
    d = VLA_IDE.VlaIdePutBackLastRun(wb2, "TABS", rep)
    CheckV "sheet sentences: Undo finishes", d, ""
    CheckV "sheet sentences: Undo takes away the new name and the named copy, and the tabs are as they were", _
           UndoUserOrder(wb2), "Alpha,Beta,Gamma"
    CheckV "sheet sentences: the renamed sheet's cells are back under its old name, the copied sheet's where they were", _
           SheetCellText(wb2, "Beta", "A1") & "," & SheetCellText(wb2, "Gamma", "A1"), "beta,gamma"
    ' The two names in the order their markers stand in the tabs, which is
    ' Excel's placing and not this item's to hold.
    Report "sheet sentences: and Undo names the two sheets it removed", _
           rep.removed = "Twin, Spare" Or rep.removed = "Spare, Twin", "removed: '" & rep.removed & "'"

    SheetCloseAll wb, wb2, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "sheet sentences: unexpected error", False, d
    On Error Resume Next
    DropParityScratch "VLA_Scratch_Tabs"
    SheetCloseAll wb, wb2, Nothing, priorWb
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
'  G-PARAPHRASE: a sheet that is not there, said in words, on a scratch
'  workbook. "Go to sheet X." stopped a run with VBA's own "Subscript
'  out of range"; the phrasebook's activate-sheet asks the runtime's
'  VlaCheckSheetPresent first now. Held here: the check through the
'  interpreter's native Case, a sheet that is there passing by its name
'  in any case of its letters and by its place, one that is not there
'  refused by name with nothing moved, and the same refusal handed to a
'  native caller, as compiled code calls it; "Go to" refused in those
'  words; the sheet whose name is the name asked for and more words
'  named in the refusal with its quotes, the one that ends in the word
'  sheet before an earlier one that does not, never one hidden from
'  Excel's Unhide list and never one of Frazaro's own; the name in
'  quotes going there; another helper's refusal of a sheet that is not
'  there saying the same; "Work on" making its sheet as before; and a
'  Try's recovery handed the words. The sheets are named in quotes,
'  since a bare word names a sheet in lower case. AS.6-guarded, as
'  TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestSheetPresentHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook
    Dim d As String
    Dim vlaSrc As String
    Dim errNum As Long
    Dim errSrc As String
    Dim plain As String
    Dim hinted As String
    Dim orderWas As String
    On Error GoTo failed

    plain = "there is no sheet called ""Nope"" in this workbook."
    hinted = "there is no sheet called ""balance"" in this workbook, but there is one called ""Balance Sheet"" - " & _
             "a name of more than one word goes in quotes: ""Balance Sheet""."
    Set wb = SheetScratchWorkbook()

    ' --- the check, through the interpreter -------------------------------
    SheetAct wb, "(vlachecksheetpresent ""Beta"")", d
    CheckV "sheet present: a sheet that is there passes the check", d, ""
    SheetAct wb, "(vlachecksheetpresent ""BETA"")", d
    CheckV "sheet present: in any case of its letters, as Excel finds a sheet", d, ""
    SheetAct wb, "(vlachecksheetpresent 2)", d
    CheckV "sheet present: and by its place among the sheets", d, ""
    SheetAct wb, "(vlachecksheetpresent ""Nope"")", d
    Report "sheet present: a sheet that is not there is refused by name", InStr(1, d, plain, vbBinaryCompare) > 0, "got: " & d
    Report "sheet present: and no other sheet is named where none is like it", InStr(1, d, "quotes", vbTextCompare) = 0, "got: " & d
    CheckV "sheet present: the check moves nothing and makes nothing", SheetActiveName(wb) & "|" & SheetOrder(wb), "Alpha|Alpha,Beta,Gamma"

    ' --- called as compiled code calls it ----------------------------------
    wb.Activate
    On Error Resume Next
    Err.Clear
    VLA_Runtime.VlaCheckSheetPresent "Nope"
    errNum = Err.Number
    errSrc = Err.Source
    d = Err.Description
    On Error GoTo failed
    CheckV "sheet present: compiled code is handed the same refusal, the runtime's own", _
           errNum & "|" & errSrc & "|" & d, "5|VLA-Runtime|" & plain
    On Error Resume Next
    Err.Clear
    VLA_Runtime.VlaCheckSheetPresent "Gamma"
    errNum = Err.Number
    On Error GoTo failed
    CheckV "sheet present: and nothing where the sheet is there", errNum, 0

    ' --- Go to, in a sentence -----------------------------------------------
    vlaSrc = SheetSentencesVla("Go to sheet ""Nope"".", d)
    Report "sheet present: Go to translates", Len(d) = 0, d
    SheetAct wb, vlaSrc, d
    Report "sheet present: Go to a sheet that is not there stops in words", InStr(1, d, plain, vbBinaryCompare) > 0, "got: " & d
    Report "sheet present: and never in VBA's own", InStr(1, d, "Subscript", vbTextCompare) = 0, "got: " & d
    CheckV "sheet present: the program is still on the sheet it was on", SheetActiveName(wb), "Alpha"

    ' --- the sheet whose name is that name and more words --------------------
    SheetAddNamed wb, "Balance Check"
    SheetAddNamed wb, "Balance Sheet"
    vlaSrc = SheetSentencesVla("Go to the Balance Sheet.", d)
    Report "sheet present: a name said before the word sheet translates", Len(d) = 0, d
    SheetAct wb, vlaSrc, d
    Report "sheet present: that name is read as one word, and the refusal names the sheet meant and its quotes", _
           InStr(1, d, hinted, vbBinaryCompare) > 0, "got: " & d
    CheckV "sheet present: nothing moved", SheetActiveName(wb), "Alpha"
    vlaSrc = SheetSentencesVla("Go to ""Balance Sheet"".", d)
    SheetAct wb, vlaSrc, d
    CheckV "sheet present: the name in quotes goes there", d & "|" & SheetActiveName(wb), "|Balance Sheet"
    wb.Worksheets("Alpha").Activate
    SheetAct wb, "(vlahidesheet ""balance"")", d
    Report "sheet present: another helper refuses a sheet that is not there in the same words", _
           InStr(1, d, hinted, vbBinaryCompare) > 0, "got: " & d

    SheetRemove wb, "Balance Sheet"
    SheetAct wb, "(vlachecksheetpresent ""balance"")", d
    Report "sheet present: with no sheet ending in the word, the first whose name is that name and more words", _
           InStr(1, d, "but there is one called ""Balance Check""", vbBinaryCompare) > 0, "got: " & d
    SheetSetVisible wb, "Balance Check", xlSheetVeryHidden
    SheetAct wb, "(vlachecksheetpresent ""balance"")", d
    Report "sheet present: never a sheet hidden from Excel's Unhide list", _
           InStr(1, d, "there is no sheet called ""balance"" in this workbook.", vbBinaryCompare) > 0, "got: " & d
    SheetSetVisible wb, "Balance Check", xlSheetVisible
    SheetAddNamed wb, "Generated VBA"
    SheetAct wb, "(vlachecksheetpresent ""Generated"")", d
    Report "sheet present: and never one of Frazaro's own", _
           InStr(1, d, "there is no sheet called ""Generated"" in this workbook.", vbBinaryCompare) > 0, "got: " & d
    SheetRemove wb, "Generated VBA"

    ' --- Work on makes its sheet, as before ---------------------------------
    vlaSrc = SheetSentencesVla("Work on sheet ""Fresh"".", d)
    SheetAct wb, vlaSrc, d
    CheckV "sheet present: Work on makes a sheet that is not there and goes to it, as before", _
           d & "|" & SheetActiveName(wb), "|Fresh"

    ' --- a Try's recovery is handed the words -------------------------------
    wb.Worksheets("Alpha").Activate
    vlaSrc = SheetSentencesVla("Try:" & vbCrLf & "  Go to sheet ""Nope""." & vbCrLf & vbCrLf & _
                               "If that fails:" & vbCrLf & "  Put the problem into cell A1.", d)
    Report "sheet present: a Try around it translates", Len(d) = 0, d
    SheetAct wb, vlaSrc, d
    Report "sheet present: a Try catches it, and its recovery reads the words as the problem", _
           Len(d) = 0 And InStr(1, SheetCellText(wb, "Alpha", "A1"), plain, vbBinaryCompare) > 0, _
           d & " A1: '" & SheetCellText(wb, "Alpha", "A1") & "'"

    ' --- the three sentences that write to a sheet named --------------------
    ' The fold-in: each asks for its sheet first, as Go to does. Run here
    ' through the interpreter; the pure suite holds the line a compiled
    ' program runs. IN.16: the interpreter writes a cell of a sheet it is
    ' given by name now, so the last of these holds the cell, where it
    ' held only that the check passed (TestCellOfSheetHost holds the rest).
    wb.Worksheets("Alpha").Activate
    wb.Worksheets("Alpha").Range("A1").Value = "alpha"
    orderWas = SheetOrder(wb)
    vlaSrc = SheetSentencesVla("Put 5 into B2 of sheet ""Nope"".", d)
    Report "sheet present: Put into a cell of a sheet translates", Len(d) = 0, d
    SheetAct wb, vlaSrc, d
    Report "sheet present: Put into a cell of a sheet that is not there stops in words", _
           InStr(1, d, plain, vbBinaryCompare) > 0, "got: " & d
    vlaSrc = SheetSentencesVla("Copy A1:B2 to sheet ""Nope"".", d)
    Report "sheet present: Copy to a sheet translates", Len(d) = 0, d
    SheetAct wb, vlaSrc, d
    Report "sheet present: Copy to a sheet that is not there stops in words", _
           InStr(1, d, plain, vbBinaryCompare) > 0, "got: " & d
    vlaSrc = SheetSentencesVla("Set tab-color of sheet ""Nope"" to ""red"".", d)
    Report "sheet present: a tab's color translates", Len(d) = 0, d
    SheetAct wb, vlaSrc, d
    Report "sheet present: a tab's color for a sheet that is not there stops in words", _
           InStr(1, d, plain, vbBinaryCompare) > 0, "got: " & d
    CheckV "sheet present: none of the three made a sheet or moved the program", _
           SheetActiveName(wb) & "|" & SheetOrder(wb), "Alpha|" & orderWas
    vlaSrc = SheetSentencesVla("Copy A1:B2 to sheet ""Gamma"".", d)
    SheetAct wb, vlaSrc, d
    CheckV "sheet present: Copy to a sheet that is there copies, as before", _
           d & "|" & SheetCellText(wb, "Gamma", "A1"), "|alpha"
    vlaSrc = SheetSentencesVla("Set tab-color of sheet ""Beta"" to ""red"".", d)
    SheetAct wb, vlaSrc, d
    CheckV "sheet present: a tab's color for a sheet that is there is set, as before", _
           d & "|" & SheetTabColor(wb, "Beta"), "|255"
    vlaSrc = SheetSentencesVla("Put 5 into B2 of sheet ""Beta"".", d)
    SheetAct wb, vlaSrc, d
    CheckV "sheet present: Put into a cell of a sheet that is there writes the cell", _
           d & "|" & SheetCellText(wb, "Beta", "B2"), "|5"

    SheetCloseAll wb, Nothing, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "sheet present: unexpected error", False, d
    On Error Resume Next
    SheetCloseAll wb, Nothing, Nothing, priorWb
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
'  IN.16: a cell of a sheet named, written under both backends, on
'  scratch workbooks. "Put 5 into B2 of sheet X." is the phrasebook's
'  put-into-cell-of-sheet, (set! (. (worksheets s) range r) e), and the
'  interpreter refused it: its write carried a value and no argument.
'  Held here through the interpreter: the sentence writes the cell of the
'  sheet named and no cell of the sheet in view, which stays in view, and
'  the effect log says the write with its cell; a sheet named by a bare
'  word is written the same; a text that begins as a formula does stays a
'  text (SEC.4), and a cell handed as the value is read for its value
'  (SEC.26); a range by its address is written whole; Range with two
'  arguments, and a member that takes none handed one, are refused by
'  name with nothing written, where the second renamed the sheet with its
'  argument dropped. Then the sentence compiled, as Compile and Run
'  compiles it: the whole translation, its own handler armed as the Run
'  button arms it, so that a stop would be words and no dialog, on a
'  second workbook: the same cell, the same sheet in view. The sheets are
'  named in quotes, since a bare word names a sheet in lower case.
'  AS.6-guarded, as TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestCellOfSheetHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook, wb2 As Workbook
    Dim d As String
    Dim vlaSrc As String
    Dim vba As String
    Dim stopped As String
    Dim listWords As String
    Dim effects As String
    On Error GoTo failed

    listWords = "fixed list of Excel's features"
    Set wb = SheetScratchWorkbook()
    wb.Worksheets("Alpha").Range("A1").Value = "alpha"

    ' --- the sentence, through the interpreter ------------------------------
    vlaSrc = SheetSentencesVla("Put 5 into B2 of sheet ""Beta"".", d)
    Report "cell of a sheet: the sentence translates", Len(d) = 0, d
    SheetAct wb, vlaSrc, d
    effects = VLA_Interpreter.VlaInterpreterEffectLog()
    CheckV "cell of a sheet: under the interpreter the sentence writes the cell of the sheet named", _
           d & "|" & SheetCellText(wb, "Beta", "B2"), "|5"
    CheckV "cell of a sheet: and no cell of the sheet in view, which stays in view", _
           SheetCellText(wb, "Alpha", "B2") & "|" & SheetActiveName(wb), "|Alpha"
    Report "cell of a sheet: the effect log says the write with its cell", _
           InStr(1, effects, "set: .range(b2) on Worksheet = 5", vbBinaryCompare) > 0, "log: " & effects

    vlaSrc = SheetSentencesVla("Put 7 into C3 of gamma.", d)
    SheetAct wb, vlaSrc, d
    CheckV "cell of a sheet: a sheet named by a bare word is written the same", _
           d & "|" & SheetCellText(wb, "Gamma", "C3"), "|7"

    ' --- the write is the value sink's --------------------------------------
    vlaSrc = SheetSentencesVla("Put ""=1+1"" into C2 of sheet ""Beta"".", d)
    SheetAct wb, vlaSrc, d
    Report "cell of a sheet: a text that begins as a formula does is written as the text it is (SEC.4)", _
           Len(d) = 0 And (Not wb.Worksheets("Beta").Range("C2").HasFormula) And SheetCellText(wb, "Beta", "C2") = "=1+1", _
           d & " C2 holds " & wb.Worksheets("Beta").Range("C2").Formula
    vlaSrc = SheetSentencesVla("Put cell A1 into D2 of sheet ""Beta"".", d)
    SheetAct wb, vlaSrc, d
    CheckV "cell of a sheet: a cell handed as the value is read for its value (SEC.26)", _
           d & "|" & SheetCellText(wb, "Beta", "D2"), "|alpha"
    SheetAct wb, "(set! (. (worksheets ""Gamma"") range ""d1:e2"") 9)", d
    CheckV "cell of a sheet: a range by its address is written whole, as the compiled line writes it", _
           d & "|" & SheetCellText(wb, "Gamma", "D1") & SheetCellText(wb, "Gamma", "E2"), "|99"

    ' --- what is refused, and writes nothing --------------------------------
    SheetAct wb, "(set! (. (worksheets ""Beta"") range ""c5"" ""d6"") 7)", d
    Report "cell of a sheet: Range with two arguments is refused by name, and nothing is written", _
           InStr(1, d, "'range'", vbBinaryCompare) > 0 And InStr(1, d, listWords, vbBinaryCompare) > 0 _
           And SheetCellText(wb, "Beta", "C5") = "", "got: " & d & " C5: '" & SheetCellText(wb, "Beta", "C5") & "'"
    SheetAct wb, "(set! (. (worksheets ""Beta"") name ""x"") ""Renamed"")", d
    Report "cell of a sheet: a member that takes no argument, handed one, is refused by name, and the sheet keeps its name", _
           InStr(1, d, "'name'", vbBinaryCompare) > 0 And InStr(1, d, listWords, vbBinaryCompare) > 0 _
           And SheetOrder(wb) = "Alpha,Beta,Gamma", "got: " & d & " tabs: " & SheetOrder(wb)

    ' --- the sentence compiled, as Compile and Run compiles and runs it ------
    Set wb2 = SheetScratchWorkbook()
    vlaSrc = SheetCompiledVla("Put 5 into B2 of sheet ""Beta"".", d)
    Report "cell of a sheet: the sentence translates for a compile", Len(d) = 0, d
    vba = VLA.VlaTranspile(vlaSrc)
    Report "cell of a sheet: compiled, the sentence is the check, the write, and a main to run", _
           InStr(1, vba, "Call vlachecksheetpresent(""Beta"")", vbBinaryCompare) > 0 _
           And InStr(1, vba, "worksheets(""Beta"").range(""b2"") = 5", vbBinaryCompare) > 0 _
           And InStr(1, vba, "Sub main()", vbBinaryCompare) > 0, "it begins: " & Left$(vba, 300)
    If InStr(1, vba, "Sub main()", vbBinaryCompare) > 0 Then
        DropParityScratch "VLA_Scratch_CellOfSheet"
        VLA.VlaCompileToModule vlaSrc, "VLA_Scratch_CellOfSheet", ThisWorkbook
        wb2.Activate
        VLA_Runtime.VlaArmStopReport True
        Application.Run "'" & ThisWorkbook.Name & "'!VLA_Scratch_CellOfSheet.main"
        stopped = VLA_Runtime.VlaStopReport()
        VLA_Runtime.VlaArmStopReport False
        DropParityScratch "VLA_Scratch_CellOfSheet"
        CheckV "cell of a sheet: compiled, the sentence writes the same cell and stays on its sheet", _
               stopped & "|" & SheetCellText(wb2, "Beta", "B2") & "|" & SheetCellText(wb2, "Alpha", "B2") & "|" & SheetActiveName(wb2), _
               "|5||Alpha"
    End If

    SheetCloseAll wb, wb2, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "cell of a sheet: unexpected error", False, d
    On Error Resume Next
    VLA_Runtime.VlaArmStopReport False
    DropParityScratch "VLA_Scratch_CellOfSheet"
    SheetCloseAll wb, wb2, Nothing, priorWb
    On Error GoTo 0
End Sub

' A program of sentences translated as Compile translates it: step
' tracking on, so that the program's own handler catches a stop and hands
' it to VlaReportStop. The phrasebook is the one SheetSentencesVla left
' loaded. "" comes back, with the refusal's words in d, when the
' sentences do not translate.
Private Function SheetCompiledVla(ByVal sentences As String, ByRef d As String) As String
    d = ""
    On Error Resume Next
    SheetCompiledVla = EnglishToVla(sentences)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then SheetCompiledVla = ""
End Function

' ---------------------------------------------------------------------
'  U.34: Undo and a program's own tab, on a scratch workbook with two tabs
'  of Frazaro's, "Frazaro" and "Frazaro (Payroll)" (the event sink acts on
'  a workbook with a registered handler alone, so a program-shaped tab
'  here runs nothing). A program names both after the word "sheet", one in
'  a text, and reads its own tab by a cell reference: neither is copied or
'  marked, and the sheet it does write to is. The instructions are edited
'  after the snapshot and stand after the put-back, the tab the same sheet
'  it was, so that a stopped Run can still mark its row. A copy of the tab
'  that an older Frazaro left is not put back, and the next snapshot takes
'  it away. Another program's tab is copied where a cell reference names
'  it, and put back. And the runtime's refusal of an act on the tab is
'  Validate's, word for word. AS.6-guarded, as TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestUndoOwnTabHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook
    Dim d As String
    Dim tabWas As Worksheet
    Dim rep As VlaUndoReport
    On Error GoTo failed

    Set wb = SheetScratchWorkbook()
    SheetAddNamed wb, "Frazaro"
    SheetAddNamed wb, "Frazaro (Payroll)"
    Set tabWas = wb.Worksheets("Frazaro")
    tabWas.Range("B1").Value = "the instructions as they ran"
    wb.Worksheets("Frazaro (Payroll)").Range("B1").Value = "payroll"

    VLA_IDE.VlaIdeTakeRunSnapshot wb, "Add sheet called Notes after sheet ""Frazaro""." & vbCrLf & _
        "Move sheet Gamma before sheet ""Frazaro (Payroll)""." & vbCrLf & _
        "Set v to cell Frazaro!B1." & vbCrLf & _
        "Put ""see sheet Frazaro"" into cell Beta!A1.", "Main", "Frazaro"
    Report "own tab: no copy and no marker of either program's tab, whatever names them", _
           UndoSheetVis(wb, "VLAu_Main_Frazaro") = -2 And UndoSheetVis(wb, "VLAd_Main_Frazaro") = -2 _
           And UndoSheetVis(wb, "VLAu_Main_Frazaro (Payroll)") = -2 And UndoSheetVis(wb, "VLAd_Main_Frazaro (Payroll)") = -2, _
           "order: " & SheetOrder(wb)
    Report "own tab: the sheet the program writes to is copied, and the one it adds marked", _
           UndoSheetVis(wb, "VLAu_Main_Beta") = xlSheetVeryHidden And UndoSheetVis(wb, "VLAd_Main_Notes") = xlSheetVeryHidden, _
           "order: " & SheetOrder(wb)

    wb.Worksheets("Beta").Range("A1").Value = "see sheet Frazaro"
    tabWas.Range("B1").Value = "the instructions as edited since"
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "Main", rep)
    CheckV "own tab: Undo finishes, the sheet the program wrote to back as it was", d & "|" & SheetCellText(wb, "Beta", "A1"), "|beta"
    CheckV "own tab: and the instructions edited since the Run stand", SheetCellText(wb, "Frazaro", "B1"), "the instructions as edited since"
    CheckV "own tab: on the sheet they were on, which a stopped Run marks its row on", SheetNameStill(tabWas), "Frazaro"

    ' A copy of the tab that an older Frazaro's Run left.
    SheetAddNamed wb, "VLAu_Main_Frazaro"
    wb.Worksheets("VLAu_Main_Frazaro").Range("B1").Value = "the instructions as they ran"
    SheetSetVisible wb, "VLAu_Main_Frazaro", xlSheetVeryHidden
    Dim rep2 As VlaUndoReport
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "Main", rep2)
    CheckV "own tab: a copy an older Frazaro left is not put back over them", _
           d & "|" & SheetCellText(wb, "Frazaro", "B1") & "|" & SheetNameStill(tabWas), "|the instructions as edited since|Frazaro"
    VLA_IDE.VlaIdeTakeRunSnapshot wb, "Put 5 into cell 'Frazaro (Payroll)'!B1.", "Main", "Frazaro"
    Report "own tab: the next Run takes that copy away, and copies another program's tab where a reference names its cell", _
           UndoSheetVis(wb, "VLAu_Main_Frazaro") = -2 And UndoSheetVis(wb, "VLAu_Main_Frazaro (Payroll)") = xlSheetVeryHidden, _
           "order: " & SheetOrder(wb)
    wb.Worksheets("Frazaro (Payroll)").Range("B1").Value = 5
    Dim rep3 As VlaUndoReport
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "Main", rep3)
    CheckV "own tab: which Undo puts back", d & "|" & SheetCellText(wb, "Frazaro (Payroll)", "B1") & "|" & rep3.restored, "|payroll|Frazaro (Payroll)"

    ' The runtime's words and Validate's.
    Dim said As String
    wb.Activate
    On Error Resume Next
    VLA_Runtime.VlaHideSheet "Frazaro"
    said = Err.Description
    Err.Clear
    On Error GoTo failed
    CheckV "own tab: Validate refuses an act on it in the words a Run would stop with", _
           VLA_IDE.VlaIdeSheetRefusal("(hide-sheet ""Frazaro"")", "Frazaro"), said

    SheetCloseAll wb, Nothing, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "own tab: unexpected error", False, d
    On Error Resume Next
    SheetCloseAll wb, Nothing, Nothing, priorWb
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
'  U.35: what Undo did not reach, on a scratch workbook, without a Run, a
'  button or a dialog. A sheet whose name is too long for a snapshot's
'  own (31 characters, where the tag U35 leaves a snapshot 22) is copied
'  under a stand-in, which the roster's sheet names beside its lines, and
'  comes back with its cells; a long name no sheet bears is marked the
'  same way and its sheet removed; a name at the limit stands under its
'  own; and a sheet called as the first stand-in is has its copy under
'  that name, the stand-ins passing over it. Then a finished Run's end
'  (VlaIdeDropUnmadeMarkers): the markers of the sheets the Run did not
'  make go, a long name's among them, and those of the sheets it made
'  stay, so that Undo removes what the Run made and leaves a sheet made
'  by hand after it under a name the program only spoke of. Another
'  program's marker is not touched. Every reading is of a sheet's being
'  there, its visibility or a cell, never of the tab order, which Excel
'  settles by the hidden sheets (TestUndoRosterHost says how).
'  AS.6-guarded, as TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestUndoReachHost()
    Const LONG_OLD As String = "Consolidated Budget FY2026 East"
    Const LONG_NEW As String = "Consolidated Budget FY2027 East"
    Const LONG_NEVER As String = "Consolidated Budget FY2028 East"
    Const AT_LIMIT As String = "Twenty-two letters now"
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook
    Dim d As String
    Dim rep As VlaUndoReport
    On Error GoTo failed

    Set wb = SheetScratchWorkbook()
    SheetAddNamed wb, LONG_OLD
    wb.Worksheets(LONG_OLD).Range("A1").Value = "the budget"
    SheetAddNamed wb, AT_LIMIT
    wb.Worksheets(AT_LIMIT).Range("A1").Value = "at the limit"
    SheetAddNamed wb, "~1"
    wb.Worksheets("~1").Range("A1").Value = "tilde"
    CheckV "undo reach: the fixture's names are 31, 31, 31 and 22 characters, and the tag leaves a snapshot 22", _
           Len(LONG_OLD) & "," & Len(LONG_NEW) & "," & Len(LONG_NEVER) & "," & Len(AT_LIMIT) & "," & (31 - Len("VLAu_U35_")), "31,31,31,22,22"

    ' The snapshot. The sheet called ~1 is the program's last, and the
    ' stand-ins pass over its name all the same.
    VLA_IDE.VlaIdeTakeRunSnapshot wb, "(clear-sheet """ & LONG_OLD & """)" & vbCrLf & _
        "(add-sheet-called """ & LONG_NEW & """)" & vbCrLf & _
        "(clear-sheet """ & AT_LIMIT & """)" & vbCrLf & _
        "(clear-sheet ""~1"")", "U35", "Frazaro (U35)"
    Report "undo reach: a sheet whose name is too long for a snapshot's own is copied under a stand-in, and a long name no sheet bears is marked under the next", _
           UndoSheetVis(wb, "VLAu_U35_~2") = xlSheetVeryHidden And UndoSheetVis(wb, "VLAd_U35_~3") = xlSheetVeryHidden, "order: " & SheetOrder(wb)
    CheckV "undo reach: the roster's sheet names each stand-in's sheet beside its own lines, which begin as ever", _
           UndoReachNames(wb) & "|" & SheetCellText(wb, "VLAs_U35_Sheets", "A1"), "~2:" & LONG_OLD & "|~3:" & LONG_NEW & "|Frazaro.Undo:1"
    Report "undo reach: a name at the limit stands under its own, and a sheet called as the first stand-in is has its copy under that name", _
           UndoSheetVis(wb, "VLAu_U35_" & AT_LIMIT) = xlSheetVeryHidden And UndoSheetVis(wb, "VLAu_U35_~1") = xlSheetVeryHidden, "order: " & SheetOrder(wb)
    CheckV "undo reach: each copy is its own sheet's", SheetCellText(wb, "VLAu_U35_~1", "A1") & "|" & SheetCellText(wb, "VLAu_U35_~2", "A1"), "tilde|the budget"

    ' The run's acts, natively, and the put-back.
    wb.Worksheets(LONG_OLD).Cells.Clear
    SheetAddNamed wb, LONG_NEW
    wb.Worksheets(AT_LIMIT).Cells.Clear
    wb.Worksheets("~1").Cells.Clear
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "U35", rep)
    CheckV "undo reach: Undo finishes, and each sheet is back with its cells under its own name", _
           d & "|" & SheetCellText(wb, LONG_OLD, "A1") & "|" & SheetCellText(wb, AT_LIMIT, "A1") & "|" & SheetCellText(wb, "~1", "A1"), _
           "|the budget|at the limit|tilde"
    Report "undo reach: the sheet the Run made under a long name is gone, and no sheet is left called by a stand-in", _
           UndoSheetVis(wb, LONG_NEW) = -2 And UndoSheetVis(wb, "~2") = -2 And UndoSheetVis(wb, "~3") = -2, "order: " & SheetOrder(wb)
    Report "undo reach: and the dialog says the sheets' own names", _
           InStr(rep.restored, LONG_OLD) > 0 And rep.removed = LONG_NEW And InStr(rep.restored & rep.removed, "~2") = 0 And Len(rep.rosterProblem) = 0, _
           UndoReportText(rep)

    ' A finished Run's end. The program adds two sheets, speaks of a third
    ' in a text and names a fourth it never makes; another program's
    ' marker stands beside its own.
    VLA_IDE.VlaIdeTakeRunSnapshot wb, "(add-sheet-called ""Made"")" & vbCrLf & _
        "(add-sheet-called """ & LONG_NEW & """)" & vbCrLf & _
        "Put ""see sheet Spoken of"" into cell Beta!A1." & vbCrLf & _
        "(add-sheet-called """ & LONG_NEVER & """)", "U35", "Frazaro (U35)"
    CheckV "undo reach: the second Run's stand-ins are its own", UndoReachNames(wb), "~1:" & LONG_NEW & "|~2:" & LONG_NEVER
    Report "undo reach: before the Run, every name it may give a sheet is marked", _
           UndoSheetVis(wb, "VLAd_U35_Made") = xlSheetVeryHidden And UndoSheetVis(wb, "VLAd_U35_spoken") = xlSheetVeryHidden _
           And UndoSheetVis(wb, "VLAd_U35_~1") = xlSheetVeryHidden And UndoSheetVis(wb, "VLAd_U35_~2") = xlSheetVeryHidden _
           And UndoSheetVis(wb, "VLAd_U35_Output") = xlSheetVeryHidden, "order: " & SheetOrder(wb)
    SheetAddNamed wb, "VLAd_Other_Spoken"
    SheetSetVisible wb, "VLAd_Other_Spoken", xlSheetVeryHidden
    SheetAddNamed wb, "Made"
    SheetAddNamed wb, LONG_NEW
    wb.Worksheets("Beta").Range("A1").Value = "see sheet Spoken of"
    Dim alertsWere As Boolean, screenWas As Boolean
    Dim activeWas As String
    alertsWere = Application.DisplayAlerts
    screenWas = Application.ScreenUpdating
    activeWas = SheetActiveName(wb)
    VLA_IDE.VlaIdeDropUnmadeMarkers wb, "U35"
    Report "undo reach: a finished Run takes away the markers of the sheets it did not make, a long name's among them", _
           UndoSheetVis(wb, "VLAd_U35_spoken") = -2 And UndoSheetVis(wb, "VLAd_U35_~2") = -2 And UndoSheetVis(wb, "VLAd_U35_Output") = -2, _
           "order: " & SheetOrder(wb)
    Report "undo reach: and leaves those of the sheets it made, and another program's", _
           UndoSheetVis(wb, "VLAd_U35_Made") = xlSheetVeryHidden And UndoSheetVis(wb, "VLAd_U35_~1") = xlSheetVeryHidden _
           And UndoSheetVis(wb, "VLAd_Other_Spoken") = xlSheetVeryHidden, "order: " & SheetOrder(wb)
    Report "undo reach: with the copy and the roster as they were", _
           UndoSheetVis(wb, "VLAu_U35_beta") = xlSheetVeryHidden And UndoSheetVis(wb, "VLAs_U35_Sheets") = xlSheetVeryHidden, "order: " & SheetOrder(wb)
    CheckV "undo reach: and Excel's alerts, its screen updating and the active sheet as that end found them", _
           (Application.DisplayAlerts = alertsWere) & "," & (Application.ScreenUpdating = screenWas) & "," & SheetActiveName(wb), "True,True," & activeWas

    ' Two sheets made by hand after the Run, under the names the program
    ' spoke of and never made.
    SheetAddNamed wb, "Spoken"
    wb.Worksheets("Spoken").Range("A1").Value = "made by hand"
    SheetAddNamed wb, LONG_NEVER
    wb.Worksheets(LONG_NEVER).Range("A1").Value = "made by hand too"
    Dim rep2 As VlaUndoReport
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "U35", rep2)
    CheckV "undo reach: Undo finishes and removes the sheets the Run made, the long name's too, with the cell it wrote back as it was", _
           d & "|" & UndoSheetVis(wb, "Made") & "|" & UndoSheetVis(wb, LONG_NEW) & "|" & SheetCellText(wb, "Beta", "A1"), "|-2|-2|beta"
    CheckV "undo reach: and leaves the sheets made by hand after the Run", _
           SheetCellText(wb, "Spoken", "A1") & "|" & SheetCellText(wb, LONG_NEVER, "A1"), "made by hand|made by hand too"
    Report "undo reach: the dialog names the two it removed and no other", _
           InStr(rep2.removed, "Made") > 0 And InStr(rep2.removed, LONG_NEW) > 0 And InStr(rep2.removed, "poken") = 0 _
           And InStr(rep2.removed, LONG_NEVER) = 0, UndoReportText(rep2)

    SheetCloseAll wb, Nothing, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "undo reach: unexpected error", False, d
    On Error Resume Next
    SheetCloseAll wb, Nothing, Nothing, priorWb
    On Error GoTo 0
End Sub

' U.35: the stand-ins the roster's sheet keeps beside its lines, joined
' with |; "" when there are none, or no roster.
Private Function UndoReachNames(ByVal wb As Workbook) As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets("VLAs_U35_Sheets")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    Dim r As Long
    Dim t As String
    r = 1
    Do While Len(CStr(ws.Cells(r, 2).Value)) > 0
        If r > 1 Then t = t & "|"
        t = t & CStr(ws.Cells(r, 2).Value)
        r = r + 1
    Loop
    UndoReachNames = t
End Function

' ---------------------------------------------------------------------
'  U.36: a Run's end marks the sheets the Run made under names it did not
'  say, on a scratch workbook, through the doors a Run goes through: the
'  snapshot, which hands back the sheets that stand; the run's acts,
'  natively; then VlaIdeDropUnmadeMarkers and VlaIdeMarkMadeSheets, as a
'  finished Run ends. Marked: a copy under Excel's own name, a copy whose
'  name is too long for a marker's (under a stand-in, which the roster's
'  sheet names), and a sheet added under a name the program never said.
'  Not marked: the sheet the program named, which the snapshot marked; a
'  sheet that stood before the Run and was renamed; a new sheet under a
'  name that stood before the Run; Frazaro's log. Undo then removes what
'  is marked and leaves the rest, a sheet made by hand after the Run
'  among them. With no sheets handed over, nothing is marked; and a
'  stopped Run's order, the marks and then the put-back at once, removes
'  what that Run had made. Every reading is of a sheet's being there, its
'  visibility or a cell, never of the tab order (TestUndoRosterHost says
'  why). AS.6-guarded, as TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestUndoMadeSheetsHost()
    Const LONG_NAME As String = "Quarterly Budget FY2026 All"
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook
    Dim d As String
    Dim rep As VlaUndoReport
    On Error GoTo failed

    Set wb = SheetScratchWorkbook()
    SheetAddNamed wb, LONG_NAME
    wb.Worksheets(LONG_NAME).Range("A1").Value = "the budget"
    SheetAddNamed wb, "Delta"
    wb.Worksheets("Delta").Range("A1").Value = "delta"

    ' The snapshot of a program that clears one sheet and adds another by
    ' name, and the sheets it hands back.
    Dim stoodBefore As Collection
    VLA_IDE.VlaIdeTakeRunSnapshot wb, "(clear-sheet ""Beta"")" & vbCrLf & _
        "(add-sheet-called ""Named"")", "U36", "Frazaro (U36)", "", stoodBefore
    Dim handed As Long
    If Not stoodBefore Is Nothing Then handed = stoodBefore.Count
    CheckV "undo made: the snapshot hands back the sheets that stand, and no sheet of its own among them", handed, 5

    ' The run's acts, natively: the two the program names, then five it
    ' does not. A copy is the active sheet once made, which is how each
    ' is read here.
    wb.Worksheets("Beta").Cells.Clear
    SheetAddNamed wb, "Named"
    Dim copyName As String, longCopy As String
    wb.Worksheets("Alpha").Copy After:=wb.Worksheets("Alpha")
    copyName = SheetActiveName(wb)
    wb.Worksheets(LONG_NAME).Copy After:=wb.Worksheets(LONG_NAME)
    longCopy = SheetActiveName(wb)
    wb.Worksheets("Alpha").Activate
    SheetAddNamed wb, "Scratch"
    wb.Worksheets("Gamma").Name = "Renamed"
    SheetRemove wb, "Delta"
    SheetAddNamed wb, "Delta"
    wb.Worksheets("Delta").Range("A1").Value = "another delta"
    SheetAddNamed wb, "VLA_Log"
    CheckV "undo made: the fixture's copies are called as Excel calls a copy, the long one past what a marker's name holds", _
           copyName & "|" & longCopy & "|" & (Len(longCopy) > 31 - Len("VLAd_U36_")), "Alpha (2)|" & LONG_NAME & " (2)|True"

    ' A finished Run's end.
    Dim alertsWere As Boolean, screenWas As Boolean
    Dim activeWas As String
    alertsWere = Application.DisplayAlerts
    screenWas = Application.ScreenUpdating
    activeWas = SheetActiveName(wb)
    VLA_IDE.VlaIdeDropUnmadeMarkers wb, "U36"
    VLA_IDE.VlaIdeMarkMadeSheets wb, "U36", stoodBefore
    Report "undo made: a Run's end marks the copy under Excel's own name and the sheet added under a name the program never said", _
           UndoSheetVis(wb, "VLAd_U36_" & copyName) = xlSheetVeryHidden And UndoSheetVis(wb, "VLAd_U36_Scratch") = xlSheetVeryHidden, _
           "order: " & SheetOrder(wb)
    Report "undo made: and the copy whose name is too long for a marker's, under a stand-in", _
           UndoSheetVis(wb, "VLAd_U36_~1") = xlSheetVeryHidden, "order: " & SheetOrder(wb)
    CheckV "undo made: which the roster's sheet names beside its lines, and no other", _
           SheetCellText(wb, "VLAs_U36_Sheets", "B1") & "|" & SheetCellText(wb, "VLAs_U36_Sheets", "B2"), "~1:" & longCopy & "|"
    Report "undo made: a sheet that stood before the Run and was renamed is not marked, nor a new sheet under a name that stood before it, nor Frazaro's log", _
           UndoSheetVis(wb, "VLAd_U36_Renamed") = -2 And UndoSheetVis(wb, "VLAd_U36_Delta") = -2 And UndoSheetVis(wb, "VLAd_U36_VLA_Log") = -2, _
           "order: " & SheetOrder(wb)
    CheckV "undo made: four markers in all, the one the snapshot left for the sheet the program named among them", _
           UndoMarkerCount(wb, "U36") & "|" & UndoSheetVis(wb, "VLAd_U36_Named"), "4|" & xlSheetVeryHidden
    CheckV "undo made: with Excel's alerts, its screen updating and the active sheet as that end found them", _
           (Application.DisplayAlerts = alertsWere) & "," & (Application.ScreenUpdating = screenWas) & "," & SheetActiveName(wb), "True,True," & activeWas
    VLA_IDE.VlaIdeMarkMadeSheets wb, "U36", stoodBefore
    CheckV "undo made: asked again, that end marks nothing more", _
           UndoMarkerCount(wb, "U36") & "|" & SheetCellText(wb, "VLAs_U36_Sheets", "B2"), "4|"

    ' A sheet made by hand after the Run, and Undo.
    SheetAddNamed wb, "By hand"
    wb.Worksheets("By hand").Range("A1").Value = "made by hand"
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "U36", rep)
    CheckV "undo made: Undo finishes and removes the sheets the Run made, named by the program or not", _
           d & "|" & UndoSheetVis(wb, "Named") & "|" & UndoSheetVis(wb, copyName) & "|" & UndoSheetVis(wb, longCopy) & "|" & UndoSheetVis(wb, "Scratch"), _
           "|-2|-2|-2|-2"
    CheckV "undo made: with the sheet the program cleared back as it was", SheetCellText(wb, "Beta", "A1"), "beta"
    CheckV "undo made: it leaves the renamed sheet, the new sheet under the old name, the log and the sheet made by hand after the Run", _
           SheetCellText(wb, "Renamed", "A1") & "|" & SheetCellText(wb, "Delta", "A1") & "|" & (UndoSheetVis(wb, "VLA_Log") <> -2) & "|" & SheetCellText(wb, "By hand", "A1"), _
           "gamma|another delta|True|made by hand"
    Report "undo made: the dialog names the four it removed, each by its own name, and no other", _
           InStr(rep.removed, "Named") > 0 And InStr(rep.removed, copyName) > 0 And InStr(rep.removed, longCopy) > 0 And InStr(rep.removed, "Scratch") > 0 _
           And UBound(Split(rep.removed, ", ")) = 3 And InStr(rep.removed, "~1") = 0 And Len(rep.rosterProblem) = 0, UndoReportText(rep)
    CheckV "undo made: and says, as before, that the renamed sheet's old name is gone", rep.missing, "Gamma"
    CheckV "undo made: no marker is left", UndoMarkerCount(wb, "U36"), 0

    ' A Run that stops. Its snapshot hands the sheets back again; with
    ' none handed over, a Run's end marks nothing.
    Dim stoodBefore2 As Collection
    Dim stopCopy As String
    VLA_IDE.VlaIdeTakeRunSnapshot wb, "(clear-sheet ""Beta"")", "U36", "Frazaro (U36)", "", stoodBefore2
    wb.Worksheets("Beta").Cells.Clear
    wb.Worksheets("Beta").Copy After:=wb.Worksheets("Beta")
    stopCopy = SheetActiveName(wb)
    wb.Worksheets("Alpha").Activate
    VLA_IDE.VlaIdeMarkMadeSheets wb, "U36", Nothing
    CheckV "undo made: with no sheets handed over, a Run's end marks nothing", _
           stopCopy & "|" & UndoSheetVis(wb, "VLAd_U36_" & stopCopy), "Beta (2)|-2"
    ' A stopped Run's order: the marks, then the put-back at once.
    VLA_IDE.VlaIdeMarkMadeSheets wb, "U36", stoodBefore2
    Dim rep2 As VlaUndoReport
    d = VLA_IDE.VlaIdePutBackLastRun(wb, "U36", rep2)
    CheckV "undo made: a Run that stops has what it made removed by its put-back, which says so", _
           d & "|" & UndoSheetVis(wb, stopCopy) & "|" & rep2.removed & "|" & SheetCellText(wb, "Beta", "A1"), "|-2|Beta (2)|beta"
    CheckV "undo made: and the sheets that stood before that Run are left, the one made by hand among them", _
           SheetCellText(wb, "By hand", "A1") & "|" & SheetCellText(wb, "Renamed", "A1") & "|" & SheetCellText(wb, "Delta", "A1"), _
           "made by hand|gamma|another delta"

    SheetCloseAll wb, Nothing, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "undo made: unexpected error", False, d
    On Error Resume Next
    SheetCloseAll wb, Nothing, Nothing, priorWb
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
'  AXM.2 (slice 2): a program's controls over real cells, through the
'  interpreter, on a scratch workbook. Nine rows: one that goes to a
'  sheet and eight controls, of which three hold, three do not, one
'  searches a range for a text that is not there, and one reads a cell
'  that shows #N/A, which stopped the run in VBA's own words before the
'  control was guarded (the item's Found 5). The record is armed as the
'  Run button arms it, so each control is a row of it and no control
'  stops the run; then the same program is run with nothing waiting, and
'  each control that needs a look is shown through the seam. What the
'  Run button makes of a record, its message and its colors, is
'  VLA_Tests' TestControlReport. AS.6-guarded, as TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestControlsHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook
    Dim d As String
    Dim vlaSrc As String
    Dim sentences As String
    Dim rep As String, captured As String
    On Error GoTo failed

    Set wb = SheetScratchWorkbook()
    With wb.Worksheets("Alpha")
        .Range("B9").Value = 1250
        .Range("C4").Value = 1250
        .Range("B10").Value = 1240
        .Range("E1").Formula = "=NA()"
        .Range("G3").Value = "Unpaid"
    End With
    wb.Worksheets("Gamma").Range("C4").Value = 1250
    sentences = "Go to sheet Alpha." & vbCrLf & _
                "Cell B9 must equal cell C4." & vbCrLf & _
                "Cell B10 must equal cell C4." & vbCrLf & _
                "Cell D2 should not be empty." & vbCrLf & _
                "Cell E1 must be at least 0." & vbCrLf & _
                "Column G should not contain ""Unpaid""." & vbCrLf & _
                "Range A1:G9 must contain ""Total""." & vbCrLf & _
                "Alpha!B9 must equal Gamma!C4." & vbCrLf & _
                "Cell B9 should be at most 2000."
    vlaSrc = SheetSentencesVla(sentences, d)
    Report "controls: a row that goes to a sheet and eight controls translate as one program", Len(d) = 0, d
    CheckV "controls: the reader of a program's rows says what each is", _
           Replace(Replace(VLA_IDE.VlaIdeActs(vlaSrc), vbTab, " "), vbLf, "|"), _
           "1 go to|2 control|3 control|4 control|5 control|6 control|7 control|8 placed control|9 control"

    ' --- armed, as the Run button arms it --------------------------------
    VLA_Runtime.VlaArmControlReport True
    SheetAct wb, vlaSrc, d
    rep = VLA_Runtime.VlaControlReport()
    VLA_Runtime.VlaArmControlReport False
    Report "controls: the program runs to its end, no control stopping it", Len(d) = 0, d
    CheckV "controls: each control is a row of the record, in the program's order", _
           Replace(Replace(rep, vbTab, "|"), vbLf, "~"), _
           "2|must|holds|Holds.~" & _
           "3|must|fails|Does not hold: 1240 against 1250.~" & _
           "4|should|fails|Does not hold: it is empty.~" & _
           "5|must|unchecked|Could not be checked: the value before 'must' is an error value, #N/A.~" & _
           "6|should|fails|Does not hold: found in row 3.~" & _
           "7|must|fails|Does not hold: ""Total"" was not found.~" & _
           "8|must|holds|Holds.~" & _
           "9|should|holds|Holds."
    CheckV "controls: a must among those that need a look fails the run", VLA_IDE.VlaIdeControlsFailed(rep), True
    CheckV "controls: and no control changed a cell", _
           SheetCellText(wb, "Alpha", "B9") & "," & SheetCellText(wb, "Alpha", "B10") & "," & SheetCellText(wb, "Alpha", "D2"), _
           "1250,1240,"

    ' --- nothing waiting: shown through the seam -------------------------
    VLA_Runtime.VlaMessageCapture True
    SheetAct wb, vlaSrc, d
    captured = VLA_Runtime.VlaCapturedMessages()
    VLA_Runtime.VlaMessageCapture False
    Report "controls: run with nothing waiting, the program still reaches its end", Len(d) = 0, d
    CheckV "controls: and each control that needs a look is shown, one that holds saying nothing", _
           Replace(captured, vbCrLf, "~"), _
           "Frazaro: The control on line 3 says 'must'. Does not hold: 1240 against 1250.~" & _
           "Frazaro: The control on line 4 says 'should'. Does not hold: it is empty.~" & _
           "Frazaro: The control on line 5 says 'must'. Could not be checked: the value before 'must' is an error value, #N/A.~" & _
           "Frazaro: The control on line 6 says 'should'. Does not hold: found in row 3.~" & _
           "Frazaro: The control on line 7 says 'must'. Does not hold: ""Total"" was not found."

    SheetCloseAll wb, Nothing, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "controls: unexpected error", False, d
    On Error Resume Next
    VLA_Runtime.VlaArmControlReport False
    VLA_Runtime.VlaMessageCapture False
    SheetCloseAll wb, Nothing, Nothing, priorWb
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
'  AXM.14 (slice 1): a control compares two numbers as a cell's formula
'  does. On a scratch workbook, the owner's check of 2026-12-28 first: a
'  cell that holds =0.1+0.2 beside a cell that holds 0.3, which a
'  formula holds equal and a control said did not hold, "0.3 against
'  0.3"; then the other comparisons over the same two cells, ten tenths
'  summed beside 1, and two numbers that fifteen digits do tell apart.
'  Then Excel itself is asked about every pair of scripts\compare.txt
'  (CompareAskExcel). AS.6-guarded, as TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestCompareAsACellHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim d As String
    Dim vlaSrc As String
    Dim sentences As String
    Dim rep As String
    On Error GoTo failed

    Set wb = SheetScratchWorkbook()
    Set ws = wb.Worksheets("Alpha")
    ws.Range("A1").Formula = "=0.1+0.2"
    ws.Range("A2").Value = 0.3
    ws.Range("A3").Formula = "=A1=A2"
    ws.Range("B1:B10").Value = 0.1
    ws.Range("B11").Formula = "=SUM(B1:B10)"
    ws.Range("C1").Value = 1.00000000000001
    ws.Range("C2").Value = 1
    ws.Calculate
    CheckV "compare as a cell: Excel's own formula holds two tenths summed equal to 0.3", ws.Range("A3").Value, True
    Report "compare as a cell: where VBA's own = holds the two cells apart", _
           Not (ws.Range("A1").Value = ws.Range("A2").Value), "it holds them equal"
    sentences = "Go to sheet Alpha." & vbCrLf & _
                "Cell A1 must equal cell A2." & vbCrLf & _
                "Cell A2 must equal cell A1." & vbCrLf & _
                "Cell A1 should be at most cell A2." & vbCrLf & _
                "Cell A1 should be at least 0.3." & vbCrLf & _
                "Cell A1 must not equal cell A2." & vbCrLf & _
                "Cell A1 should be more than cell A2." & vbCrLf & _
                "Cell B11 must equal 1." & vbCrLf & _
                "Cell B11 should be at least 1." & vbCrLf & _
                "Cell C1 must equal cell C2." & vbCrLf & _
                "Cell C1 should be more than cell C2."
    vlaSrc = SheetSentencesVla(sentences, d)
    Report "compare as a cell: a row that goes to a sheet and ten controls translate as one program", Len(d) = 0, d

    ' --- armed, as the Run button arms it --------------------------------
    VLA_Runtime.VlaArmControlReport True
    SheetAct wb, vlaSrc, d
    rep = VLA_Runtime.VlaControlReport()
    VLA_Runtime.VlaArmControlReport False
    Report "compare as a cell: the program runs to its end", Len(d) = 0, d
    CheckV "compare as a cell: each control says what a formula in a cell would", _
           Replace(Replace(rep, vbTab, "|"), vbLf, "~"), _
           "2|must|holds|Holds.~" & _
           "3|must|holds|Holds.~" & _
           "4|should|holds|Holds.~" & _
           "5|should|holds|Holds.~" & _
           "6|must|fails|Does not hold: 0.3 against 0.3.~" & _
           "7|should|fails|Does not hold: 0.3 against 0.3.~" & _
           "8|must|holds|Holds.~" & _
           "9|should|holds|Holds.~" & _
           "10|must|fails|Does not hold: 1.00000000000001 against 1.~" & _
           "11|should|holds|Holds."

    ' --- Excel itself, asked every pair ----------------------------------
    CompareAskExcel wb.Worksheets("Beta")

    SheetCloseAll wb, Nothing, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "compare as a cell: unexpected error", False, d
    On Error Resume Next
    VLA_Runtime.VlaArmControlReport False
    SheetCloseAll wb, Nothing, Nothing, priorWb
    On Error GoTo 0
End Sub

' Excel asked about every pair of scripts\compare.txt, on a scratch
' sheet: the two numbers in columns A and B, each written by its bits,
' and a formula in each of C, D and E that says whether the first is
' equal to, less than or greater than the second. A pair one of whose
' numbers the cell does not keep is passed over: Excel holds no number
' nearer 0 than 2.2250738585072E-308. The pairs of a person's own sums,
' the file's plain family, must be ordered by the runtime's VlaCompare
' as Excel orders them. Every pair's line is written to a file,
' compare_as_a_cell.txt in the workbook's target folder, with Excel's
' order after it and a mark where the two differ, its last line the
' count: what Excel holds of a number that stands exactly half way
' between two numbers of fifteen digits, or of a sixteenth digit, was
' measured by no one before this test, so those pairs are a measurement
' here and no gate.
Private Sub CompareAskExcel(ByVal ws As Worksheet)
    Dim lines() As String, pairs() As String, fields() As String, said() As String
    Dim asked As Variant
    Dim i As Long, n As Long, f As Integer
    Dim unkept As Long, agree As Long, differ As Long, plainDiffer As Long, plainAsked As Long
    Dim x As Double, y As Double
    Dim excelSays As String, ruleSays As String, firstPlain As String, path As String
    Dim keeps As Boolean, wrote As Boolean

    lines = Split(Replace(ReadTextFileUtf8(VLA_Tests.FindDevFile("compare.txt")), vbCr, ""), vbLf)
    ReDim pairs(0 To UBound(lines))
    For i = LBound(lines) To UBound(lines)
        ' A pair's line is neither empty nor a comment: with the mark put after it,
        ' an empty line begins as a comment does.
        If Left$(lines(i) & "#", 1) <> "#" Then
            pairs(n) = lines(i)
            n = n + 1
        End If
    Next
    Report "compare as a cell: scripts\compare.txt holds its pairs", n > 0, "none read"
    If n = 0 Then Exit Sub

    ws.Cells.Clear
    For i = 1 To n
        fields = Split(pairs(i - 1), "|")
        x = CompareNumberOfBits(fields(1))
        y = CompareNumberOfBits(fields(2))
        ' A number Excel refuses is a pair passed over, below.
        On Error Resume Next
        ws.Cells(i, 1).Value2 = x
        ws.Cells(i, 2).Value2 = y
        On Error GoTo 0
    Next
    ws.Range("C1").Resize(n, 1).Formula = "=A1=B1"
    ws.Range("D1").Resize(n, 1).Formula = "=A1<B1"
    ws.Range("E1").Resize(n, 1).Formula = "=A1>B1"
    ws.Calculate
    asked = ws.Range("A1").Resize(n, 5).Value2

    ReDim said(1 To n)
    For i = 1 To n
        fields = Split(pairs(i - 1), "|")
        x = CompareNumberOfBits(fields(1))
        y = CompareNumberOfBits(fields(2))
        keeps = False
        If VarType(asked(i, 1)) = vbDouble Then
            If VarType(asked(i, 2)) = vbDouble Then
                If asked(i, 1) = x Then
                    If asked(i, 2) = y Then keeps = True
                End If
            End If
        End If
        excelSays = "?"
        If VarType(asked(i, 3)) = vbBoolean Then
            If asked(i, 3) Then excelSays = "="
        End If
        If VarType(asked(i, 4)) = vbBoolean Then
            If asked(i, 4) Then excelSays = "<"
        End If
        If VarType(asked(i, 5)) = vbBoolean Then
            If asked(i, 5) Then excelSays = ">"
        End If
        If Not keeps Then
            unkept = unkept + 1
            said(i) = pairs(i - 1) & "|" & excelSays & "|a cell does not keep the pair"
        Else
            ruleSays = CompareSign(VLA_Runtime.VlaCompare(asked(i, 1), asked(i, 2)))
            If fields(0) = "plain" Then plainAsked = plainAsked + 1
            If excelSays = ruleSays Then
                agree = agree + 1
                said(i) = pairs(i - 1) & "|" & excelSays & "|"
            Else
                differ = differ + 1
                said(i) = pairs(i - 1) & "|" & excelSays & "|EXCEL DIFFERS, the rule says " & ruleSays
                If fields(0) = "plain" Then
                    plainDiffer = plainDiffer + 1
                    If Len(firstPlain) = 0 Then firstPlain = said(i)
                End If
            End If
        End If
    Next
    Report "compare as a cell: Excel orders a person's own sums as the rule orders them", _
           plainDiffer = 0, plainDiffer & " of " & plainAsked & " differ, the first: " & firstPlain
    CheckV "compare as a cell: and a cell keeps every one of those pairs", plainAsked, 22

    path = ThisWorkbook.Path & Application.PathSeparator & "target"
    If Len(Dir$(path, vbDirectory)) = 0 Then path = Environ$("TEMP")
    path = path & Application.PathSeparator & "compare_as_a_cell.txt"
    On Error Resume Next
    Err.Clear
    f = FreeFile
    Open path For Output As #f
    If Err.Number = 0 Then
        Print #f, "# Excel asked about every pair of scripts\compare.txt (AXM.14): the pair's line, Excel's own order, and a mark."
        For i = 1 To n
            Print #f, said(i)
        Next
        Print #f, "pairs " & n & ", a cell keeps " & (n - unkept) & ", Excel and the rule agree on " & agree & _
                  ", differ on " & differ & ", of a person's own sums on " & plainDiffer
        Close #f
        wrote = (Err.Number = 0)
    End If
    On Error GoTo 0
    Report "compare as a cell: every pair's answer from Excel is written to compare_as_a_cell.txt", wrote, path
End Sub

' A number from its bits, sixteen hexadecimal digits: a sign, eleven bits
' of a power of two and fifty-two of the number's own. Every step is
' exact. VLA_Tests' own, again (modules stay self-contained).
Private Function CompareNumberOfBits(ByVal bits As String) As Double
    Dim i As Long, top As Long, e As Long
    Dim v As Double
    top = CLng("&H" & Left$(bits, 3))
    e = top And 2047
    v = 0
    For i = 4 To 16
        v = v * 16 + CLng("&H" & Mid$(bits, i, 1))
    Next
    If e = 0 Then
        e = 1
    Else
        v = v + 67108864# * 67108864#
    End If
    e = e - 1075
    Do While e > 0
        v = v * 2
        e = e - 1
    Loop
    Do While e < 0
        v = v / 2
        e = e + 1
    Loop
    If top >= 2048 Then v = -v
    CompareNumberOfBits = v
End Function

' An order as scripts\compare.txt writes it.
Private Function CompareSign(ByVal order As Long) As String
    If order < 0 Then
        CompareSign = "<"
    ElseIf order > 0 Then
        CompareSign = ">"
    Else
        CompareSign = "="
    End If
End Function

' ---------------------------------------------------------------------
'  AXM.14 (slice 2): a control that allows a difference, two texts
'  compared as a cell's formula compares them, and a program whose first
'  word is a sheet's name. On a scratch workbook with a tab named Sheet1,
'  the owner's row of 2026-12-28 first, "Sheet1!A1 must equal
'  Sheet1!A2.": the snapshot a Run takes before it runs, through its
'  door, stopped on that row in VBA's own words ("Invalid procedure call
'  or argument"), the scan of a program's sheet names having asked for
'  the character before the text's first. Then the program is run
'  through the interpreter with the record armed: the places written
'  bare, the difference allowed as a number, a percent and a cell, an
'  edge only a cell's comparison holds, values that are no numbers, and
'  texts that differ in their capitals alone. Then Excel itself is asked
'  about pairs of texts (CompareTextsAskExcel). AS.6-guarded, as
'  TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestControlsWithinHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook
    Dim ws As Worksheet, alpha As Worksheet
    Dim d As String
    Dim vlaSrc As String
    Dim sentences As String
    Dim rep As String
    Dim edge As Double
    On Error GoTo failed

    Set wb = SheetScratchWorkbook()
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets("Gamma"))
    ws.Name = "Sheet1"
    ws.Range("A1").Formula = "=0.1+0.2"
    ws.Range("A2").Value = 0.3
    Set alpha = wb.Worksheets("Alpha")
    alpha.Range("B9").Value = 104
    alpha.Range("B10").Value = 106
    alpha.Range("C4").Value = 100
    alpha.Range("D1").Value = 5
    alpha.Range("D2").Value = "five"
    alpha.Range("E1").Formula = "=NA()"
    alpha.Range("F1").Value = 0.8
    alpha.Range("F2").Value = 0.7
    alpha.Range("F3").Formula = "=ABS(F1-F2)<=0.1"
    alpha.Range("G1").Value = "Paid"
    alpha.Range("G2").Value = "PAID"
    alpha.Range("G3").Value = "Unpaid"
    alpha.Range("G4").Formula = "=G1=G2"
    alpha.Range("G5").Formula = "=G1<G3"
    wb.Worksheets("Gamma").Range("C4").Value = 100
    alpha.Calculate
    alpha.Activate
    CheckV "within: Excel's own formula holds 0.8 within 0.1 of 0.7", alpha.Range("F3").Value, True
    edge = alpha.Range("F1").Value - alpha.Range("F2").Value
    Report "within: where VBA's own <= holds the two cells further apart", Not (Abs(edge) <= 0.1), "it holds them within"
    CheckV "within: Excel's own formula holds two spellings of a word equal, and orders two words", _
           alpha.Range("G4").Value & "," & alpha.Range("G5").Value, "True,True"

    sentences = "Sheet1!A1 must equal Sheet1!A2." & vbCrLf & _
                "Sheet1!A1 should be within 0 of Sheet1!A2." & vbCrLf & _
                "Go to sheet Alpha." & vbCrLf & _
                "Cell B9 must be within 5 of cell C4." & vbCrLf & _
                "Cell B10 must be within 5 of cell C4." & vbCrLf & _
                "Cell B10 should be within 5% of cell C4." & vbCrLf & _
                "Cell B9 should be within 5 percent of cell C4." & vbCrLf & _
                "Cell B10 must be within cell D1 of cell C4." & vbCrLf & _
                "Cell B10 must be within cell D1 percent of cell C4." & vbCrLf & _
                "Cell F1 must be within 0.1 of cell F2." & vbCrLf & _
                "Cell B9 must be within cell D2 of cell C4." & vbCrLf & _
                "Cell E1 should be within 5 of cell C4." & vbCrLf & _
                "Cell G1 must equal cell G2." & vbCrLf & _
                "Cell G1 must not equal cell G3." & vbCrLf & _
                "Cell G1 should be less than cell G3." & vbCrLf & _
                "Cell G1 must be ""paid""." & vbCrLf & _
                "Cell G1 must be within 5 of cell C4." & vbCrLf & _
                "Alpha!B9 must be within 5 of Gamma!C4."
    vlaSrc = SheetSentencesVla(sentences, d)
    Report "within: a program whose first word is a sheet's name translates, seventeen controls and a row that goes to a sheet", _
           Len(d) = 0, d
    CheckV "within: the reader of a program's rows says what each is", _
           Replace(Replace(VLA_IDE.VlaIdeActs(vlaSrc), vbTab, " "), vbLf, "|"), _
           "1 placed control|2 placed control|3 go to|4 control|5 control|6 control|7 control|8 control|9 control|" & _
           "10 control|11 control|12 control|13 control|14 control|15 control|16 control|17 control|18 placed control"

    ' --- the snapshot a Run takes first, through its door -----------------
    CheckV "within: the scan of that program's sheets reads them all", VLA_IDE.VlaIdeScanTargets(sentences), "alpha,sheet1,gamma"
    d = SnapshotRefusal(wb, sentences, "AXM14", vlaSrc)
    Report "within: a Run's snapshot of a program whose first word is a sheet's name is taken", Len(d) = 0, d
    Report "within: and the sheet its first row reads is copied for Undo", _
           UndoSheetVis(wb, "VLAu_AXM14_sheet1") = xlSheetVeryHidden, "order: " & SheetOrder(wb)

    ' --- armed, as the Run button arms it --------------------------------
    VLA_Runtime.VlaArmControlReport True
    SheetAct wb, vlaSrc, d
    rep = VLA_Runtime.VlaControlReport()
    VLA_Runtime.VlaArmControlReport False
    Report "within: the program runs to its end", Len(d) = 0, d
    CheckV "within: each control says what a formula in a cell would", _
           Replace(Replace(rep, vbTab, "|"), vbLf, "~"), _
           "1|must|holds|Holds.~" & _
           "2|should|holds|Holds.~" & _
           "4|must|holds|Holds.~" & _
           "5|must|fails|Does not hold: 106 against 100. The difference is 6, and 5 is allowed.~" & _
           "6|should|fails|Does not hold: 106 against 100. The difference is 6, and 5 is allowed, 5% of 100.~" & _
           "7|should|holds|Holds.~" & _
           "8|must|fails|Does not hold: 106 against 100. The difference is 6, and 5 is allowed.~" & _
           "9|must|fails|Does not hold: 106 against 100. The difference is 6, and 5 is allowed, 5% of 100.~" & _
           "10|must|holds|Holds.~" & _
           "11|must|unchecked|Could not be checked: the difference allowed is ""five"", which is not a number, and a difference is taken between two numbers.~" & _
           "12|should|unchecked|Could not be checked: the value before 'should' is an error value, #N/A.~" & _
           "13|must|holds|Holds.~" & _
           "14|must|holds|Holds.~" & _
           "15|should|holds|Holds.~" & _
           "16|must|holds|Holds.~" & _
           "17|must|unchecked|Could not be checked: the value before 'must' is ""Paid"", which is not a number, and a difference is taken between two numbers.~" & _
           "18|must|holds|Holds."
    CheckV "within: and no control changed a cell", _
           SheetCellText(wb, "Alpha", "B9") & "," & SheetCellText(wb, "Alpha", "D1") & "," & SheetCellText(wb, "Alpha", "G1"), _
           "104,5,Paid"

    ' --- Excel itself, asked about pairs of texts ------------------------
    CompareTextsAskExcel wb.Worksheets("Beta")

    SheetCloseAll wb, Nothing, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "within: unexpected error", False, d
    On Error Resume Next
    VLA_Runtime.VlaArmControlReport False
    SheetCloseAll wb, Nothing, Nothing, priorWb
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
'  AXM.14 (slice 3): an If compares as a control does, and so as a
'  cell's formula compares. On a scratch workbook: a cell that holds
'  =0.1+0.2 beside one that holds 0.3, two spellings of a word that
'  differ in their capitals alone, a number beside the text of its
'  digits, the number beside the text written in quotes, a text beside
'  a number, an empty cell beside 0, and a While that counts while the
'  count is less than ten times the first cell. Excel's own formulas
'  about the same cells are asked first; then the program is run through
'  the interpreter, and then compiled, as Compile and Run compiles and
'  runs it, on a second workbook. Each If writes its word where Excel's
'  formula says TRUE and only there, and the While stops where Excel's
'  formula says the count is no longer less. AS.6-guarded, as
'  TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestIfComparesAsACellHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook, wb2 As Workbook
    Dim d As String
    Dim vlaSrc As String
    Dim vba As String
    Dim stopped As String
    Dim sentences As String
    Dim excelSays As String
    On Error GoTo failed

    Set wb = SheetScratchWorkbook()
    excelSays = IfComparesCells(wb.Worksheets("Alpha"))
    CheckV "if compares: Excel's own formulas about the cells", excelSays, "True,True,False,True,True,False,False,False"
    Report "if compares: where VBA's own = holds the first two cells apart", _
           Not (wb.Worksheets("Alpha").Range("A1").Value = wb.Worksheets("Alpha").Range("A2").Value), _
           "it holds them equal"

    sentences = "Go to sheet Alpha." & vbCrLf & _
                "If cell A1 equals cell A2, put ""equal"" into cell B1." & vbCrLf & _
                "If cell G1 is cell G2, put ""same"" into cell B2." & vbCrLf & _
                "If cell H1 is cell H2, put ""equal"" into cell B3." & vbCrLf & _
                "If cell H1 is less than cell H2, put ""before"" into cell B4." & vbCrLf & _
                "If cell I1 is 0, put ""zero"" into cell B5." & vbCrLf & _
                "If cell H1 is ""5"", put ""equal"" into cell B7." & vbCrLf & _
                "If cell G1 is 5, put ""equal"" into cell B8." & vbCrLf & _
                "Create a number called n." & vbCrLf & _
                "While n is less than cell A1 times 10, add 1 to n." & vbCrLf & _
                "Put n into cell B6."

    ' --- through the interpreter --------------------------------------------
    vlaSrc = SheetSentencesVla(sentences, d)
    Report "if compares: the program translates", Len(d) = 0, d
    Report "if compares: each If and the While ask the order a cell's formula holds", _
           InStr(1, vlaSrc, "(if (= (vlacompare (range ""a1"") (range ""a2"")) 0)", vbBinaryCompare) > 0 _
           And InStr(1, vlaSrc, "(while (< (vlacompare n (* (range ""a1"") 10)) 0)", vbBinaryCompare) > 0, _
           "it begins: " & Left$(vlaSrc, 300)
    SheetAct wb, vlaSrc, d
    CheckV "if compares: under the interpreter each If and the While decide as Excel's formulas do", _
           d & "|" & IfComparesGot(wb), "|" & IfComparesWant(excelSays)

    ' --- compiled, as Compile and Run compiles and runs it ------------------
    Set wb2 = SheetScratchWorkbook()
    excelSays = IfComparesCells(wb2.Worksheets("Alpha"))
    vlaSrc = SheetCompiledVla(sentences, d)
    Report "if compares: the program translates for a compile", Len(d) = 0, d
    vba = VLA.VlaTranspile(vlaSrc)
    Report "if compares: compiled, an If hands VlaCompare the cells themselves", _
           InStr(1, vba, "vlacompare(range(""a1""), range(""a2"")) = 0", vbTextCompare) > 0 _
           And InStr(1, vba, "Sub main()", vbBinaryCompare) > 0, "it begins: " & Left$(vba, 300)
    If InStr(1, vba, "Sub main()", vbBinaryCompare) > 0 Then
        DropParityScratch "VLA_Scratch_IfCompares"
        VLA.VlaCompileToModule vlaSrc, "VLA_Scratch_IfCompares", ThisWorkbook
        wb2.Activate
        VLA_Runtime.VlaArmStopReport True
        Application.Run "'" & ThisWorkbook.Name & "'!VLA_Scratch_IfCompares.main"
        stopped = VLA_Runtime.VlaStopReport()
        VLA_Runtime.VlaArmStopReport False
        DropParityScratch "VLA_Scratch_IfCompares"
        CheckV "if compares: compiled, each If and the While decide as Excel's formulas do", _
               stopped & "|" & IfComparesGot(wb2), "|" & IfComparesWant(excelSays)
    End If

    SheetCloseAll wb, wb2, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "if compares: unexpected error", False, d
    On Error Resume Next
    VLA_Runtime.VlaArmStopReport False
    DropParityScratch "VLA_Scratch_IfCompares"
    SheetCloseAll wb, wb2, Nothing, priorWb
    On Error GoTo 0
End Sub

' The cells the test reads, on one sheet, and Excel's own answers about
' them, the formulas of column J, as True and False joined by commas.
Private Function IfComparesCells(ByVal ws As Worksheet) As String
    ws.Range("A1").Formula = "=0.1+0.2"
    ws.Range("A2").Value = 0.3
    ws.Range("G1").Value = "Paid"
    ws.Range("G2").Value = "PAID"
    ws.Range("H1").Value = 5
    ws.Range("H2").Value = "'5"
    ws.Range("J1").Formula = "=A1=A2"
    ws.Range("J2").Formula = "=G1=G2"
    ws.Range("J3").Formula = "=H1=H2"
    ws.Range("J4").Formula = "=H1<H2"
    ws.Range("J5").Formula = "=I1=0"
    ws.Range("J6").Formula = "=3<A1*10"
    ws.Range("J7").Formula = "=H1=""5"""
    ws.Range("J8").Formula = "=G1=5"
    ws.Calculate
    IfComparesCells = ws.Range("J1").Value & "," & ws.Range("J2").Value & "," & ws.Range("J3").Value & "," & _
                      ws.Range("J4").Value & "," & ws.Range("J5").Value & "," & ws.Range("J6").Value & "," & _
                      ws.Range("J7").Value & "," & ws.Range("J8").Value
End Function

' What the program writes where it decides as Excel's formulas decide:
' each If's word where its formula says TRUE, and the count the While
' stops at, 3 where Excel holds 3 no less than ten times the first cell.
Private Function IfComparesWant(ByVal excelSays As String) As String
    Dim says() As String
    says = Split(excelSays, ",")
    If UBound(says) <> 7 Then
        IfComparesWant = "(Excel gave no eight answers: " & excelSays & ")"
        Exit Function
    End If
    IfComparesWant = IfComparesWord(says(0), "equal") & "," & IfComparesWord(says(1), "same") & "," & _
                     IfComparesWord(says(2), "equal") & "," & IfComparesWord(says(3), "before") & "," & _
                     IfComparesWord(says(4), "zero") & "," & IIf(says(5) = "True", "4", "3") & "," & _
                     IfComparesWord(says(6), "equal") & "," & IfComparesWord(says(7), "equal")
End Function

' An If's word where Excel's formula said TRUE, and nothing where it did not.
Private Function IfComparesWord(ByVal said As String, ByVal word As String) As String
    If said = "True" Then IfComparesWord = word
End Function

' What the program wrote, B1 to B8 of Alpha, joined by commas.
Private Function IfComparesGot(ByVal wb As Workbook) As String
    Dim i As Long
    Dim r As String
    For i = 1 To 8
        If i > 1 Then r = r & ","
        r = r & SheetCellText(wb, "Alpha", "B" & i)
    Next
    IfComparesGot = r
End Function

' A Run's snapshot through its door: "" where it was taken, and why not
' otherwise. A handler and no reading of Err after the call, since a
' snapshot copies sheets, and what Excel calculates then may leave a
' number in Err that is no failure of the snapshot's.
Private Function SnapshotRefusal(ByVal wb As Workbook, ByVal programText As String, ByVal tag As String, _
                                 ByVal translation As String) As String
    On Error GoTo refused
    VLA_IDE.VlaIdeTakeRunSnapshot wb, programText, tag, "Frazaro (" & tag & ")", translation
    Exit Function
refused:
    SnapshotRefusal = "error " & Err.Number & ": " & Err.Description
End Function

' Excel asked about pairs of texts, on a scratch sheet: the two texts in
' columns A and B, kept as texts, and a formula in each of C, D and E
' that says whether the first is equal to, less than or greater than the
' second. The runtime's VlaCompare is asked the same of what the two
' cells hold, which is what a control reads. The plain pairs, of
' letters, digits and spaces, must be ordered alike: capitals set aside,
' a longer text after its start. Every pair's line is written to a file,
' compare_texts_as_a_cell.txt in the workbook's target folder, with
' Excel's order after it and a mark where the two differ, its last line
' the count: what Excel's own order makes of a hyphen, an apostrophe, an
' accent or a wide letter was measured by no one before this test, so
' those pairs are a measurement here and no gate. A character outside
' the plain ones is written to the file by its number in
' hexadecimal, after a backslash and the letter u.
Private Sub CompareTextsAskExcel(ByVal ws As Worksheet)
    Dim pairs As Variant, asked As Variant
    Dim said() As String
    Dim i As Long, n As Long, f As Integer
    Dim agree As Long, differ As Long, plainDiffer As Long, plainAsked As Long
    Dim family As String, excelSays As String, ruleSays As String, firstPlain As String, path As String
    Dim eAcute As String
    Dim wrote As Boolean

    ' A pair is three items: its family, and the two texts.
    eAcute = ChrW$(233)
    pairs = Array("plain", "Paid", "PAID", "plain", "paid", "Paid", "plain", "Total", "total", _
                  "plain", "TOTAL 2026", "total 2026", "plain", "x", "X", "plain", "a", "b", _
                  "plain", "B", "a", "plain", "apple", "Banana", "plain", "Apple", "banana", _
                  "plain", "Banana", "apple", "plain", "Zebra", "apple", "plain", "Paid", "Unpaid", _
                  "plain", "abc", "abd", "plain", "Paid", "Paid in full", "plain", "Paid", "Paid ", _
                  "plain", "North", "South", "plain", "10", "9", "plain", "2", "10", _
                  "plain", "item 2", "item 10", "plain", "a1", "A1", "plain", "1a", "a1", _
                  "plain", "Q1 Data", "q1 data", _
                  "marks", "co-op", "coop", "marks", "co-op", "co op", "marks", "coop", "co-op zeta", _
                  "marks", "it's", "its", "marks", "its", "it's a", "marks", "a_b", "ab", _
                  "marks", "a.b", "ab", "marks", "(a)", "a", "marks", "-5", "5", _
                  "marks", " a", "a", "marks", "a  b", "a b", "marks", "TRUE", "true", _
                  "marks", "1e3", "1000", "marks", "a" & ChrW$(160) & "b", "a b", _
                  "accents", eAcute, "e", "accents", eAcute, "f", "accents", "r" & eAcute & "sum" & eAcute, "resume", _
                  "accents", "Stra" & ChrW$(223) & "e", "Strasse", "accents", "A", ChrW$(196), _
                  "accents", "ae", ChrW$(230), "accents", "oe", ChrW$(339), "accents", ChrW$(196), ChrW$(228), _
                  "width", ChrW$(65313), "A", "width", ChrW$(65345), "a", _
                  "empty", "", "a", "empty", "", " ")
    n = (UBound(pairs) - LBound(pairs) + 1) \ 3

    ws.Cells.Clear
    ws.Range("A1").Resize(n, 2).NumberFormat = "@"
    For i = 1 To n
        ws.Cells(i, 1).Value2 = CStr(pairs(3 * i - 2))
        ws.Cells(i, 2).Value2 = CStr(pairs(3 * i - 1))
    Next
    ws.Range("C1").Resize(n, 1).Formula = "=A1=B1"
    ws.Range("D1").Resize(n, 1).Formula = "=A1<B1"
    ws.Range("E1").Resize(n, 1).Formula = "=A1>B1"
    ws.Calculate
    asked = ws.Range("A1").Resize(n, 5).Value2

    ReDim said(1 To n)
    For i = 1 To n
        family = CStr(pairs(3 * i - 3))
        excelSays = "?"
        If VarType(asked(i, 3)) = vbBoolean Then
            If asked(i, 3) Then excelSays = "="
        End If
        If VarType(asked(i, 4)) = vbBoolean Then
            If asked(i, 4) Then excelSays = "<"
        End If
        If VarType(asked(i, 5)) = vbBoolean Then
            If asked(i, 5) Then excelSays = ">"
        End If
        ruleSays = CompareSign(VLA_Runtime.VlaCompare(asked(i, 1), asked(i, 2)))
        said(i) = family & "|" & TextByNumbers(CStr(pairs(3 * i - 2))) & "|" & TextByNumbers(CStr(pairs(3 * i - 1))) & "|" & excelSays & "|"
        If family = "plain" Then plainAsked = plainAsked + 1
        If excelSays = ruleSays Then
            agree = agree + 1
        Else
            differ = differ + 1
            said(i) = said(i) & "EXCEL DIFFERS, the rule says " & ruleSays
            If family = "plain" Then
                plainDiffer = plainDiffer + 1
                If Len(firstPlain) = 0 Then firstPlain = said(i)
            End If
        End If
    Next
    Report "texts as a cell: Excel orders plain texts as the rule orders them, capitals set aside", _
           plainDiffer = 0, plainDiffer & " of " & plainAsked & " differ, the first: " & firstPlain
    CheckV "texts as a cell: the plain pairs asked", plainAsked, 22

    path = ThisWorkbook.Path & Application.PathSeparator & "target"
    If Len(Dir$(path, vbDirectory)) = 0 Then path = Environ$("TEMP")
    path = path & Application.PathSeparator & "compare_texts_as_a_cell.txt"
    On Error Resume Next
    Err.Clear
    f = FreeFile
    Open path For Output As #f
    If Err.Number = 0 Then
        Print #f, "# Excel asked about pairs of texts (AXM.14, slice 2): the family, the two texts, Excel's own order, and a mark."
        For i = 1 To n
            Print #f, said(i)
        Next
        Print #f, "pairs " & n & ", Excel and the rule agree on " & agree & ", differ on " & differ & _
                  ", of the plain pairs on " & plainDiffer
        Close #f
        wrote = (Err.Number = 0)
    End If
    On Error GoTo 0
    Report "texts as a cell: every pair's answer from Excel is written to compare_texts_as_a_cell.txt", wrote, path
End Sub

' A text with every character outside the plain ones written by its
' number, four hexadecimal digits after \u, so that the file it is
' written to reads the same on any machine.
Private Function TextByNumbers(ByVal s As String) As String
    Dim i As Long, code As Long
    Dim r As String
    For i = 1 To Len(s)
        code = AscW(Mid$(s, i, 1)) And &HFFFF&
        If code < 32 Or code > 126 Then
            r = r & "\u" & Right$("0000" & Hex$(code), 4)
        Else
            r = r & Mid$(s, i, 1)
        End If
    Next
    TextByNumbers = r
End Function

' ---------------------------------------------------------------------
'  AXM.2 (Found 21): the first row Check refuses in a workbook leaves
'  the sheet in view where it was. That refusal makes the feedback log's
'  sheet, after the workbook's last and very hidden; Excel shows a sheet
'  it adds and then, that one hidden, the tab beside it, so a first
'  Validate Instructions could end on the workbook's last tab, and no
'  later one did. A scratch workbook of three tabs with the middle one
'  in view, and a row marked through the door Check's refusals go
'  through (VlaIdeMarkRefused): the view, the log's sheet and its row,
'  the mark and its red, and Excel's screen updating as it was found.
'  Then a second refusal with another tab in view, which adds a row to
'  the log and moves nothing. Check's own wiring is reached only by a
'  click, which the hand-off's step witnesses. AS.6-guarded, as
'  TestSheetHelpersHost is.
' ---------------------------------------------------------------------
Private Sub TestRefusedRowKeepsViewHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim wb As Workbook
    Dim d As String
    Dim said As String
    Dim scrWas As Boolean
    On Error GoTo failed

    Set wb = SheetScratchWorkbook()
    wb.Worksheets("Beta").Range("B4").Value = "Frobnicate the ledger."
    wb.Worksheets("Beta").Range("B5").Value = "Frobnicate it again."
    wb.Worksheets("Beta").Activate
    said = "Don't understand this sentence."
    scrWas = Application.ScreenUpdating

    ' --- the first refusal in the workbook: the log's sheet is made ------
    VLA_IDE.VlaIdeMarkRefused wb.Worksheets("Beta"), 4, said
    CheckV "refused row: the first in a workbook leaves the sheet in view where it was", SheetActiveName(wb), "Beta"
    CheckV "refused row: the log's sheet is made after the last tab, very hidden", _
           SheetOrder(wb), "Alpha,Beta,Gamma,VLA_Log(very hidden)"
    CheckV "refused row: the log holds the row, its sentence and what was said", _
           SheetCellText(wb, "VLA_Log", "B2") & "|" & SheetCellText(wb, "VLA_Log", "C2") & "|" & SheetCellText(wb, "VLA_Log", "D2"), _
           "4|Frobnicate the ledger.|" & said
    CheckV "refused row: the row says why", SheetCellText(wb, "Beta", "C4"), said
    CheckV "refused row: in red", wb.Worksheets("Beta").Range("C4").Interior.Color, RGB(247, 215, 215)
    CheckV "refused row: Excel's screen updating is as it was found", Application.ScreenUpdating, scrWas

    ' --- a later refusal: the log stands, and nothing moves --------------
    wb.Worksheets("Alpha").Activate
    VLA_IDE.VlaIdeMarkRefused wb.Worksheets("Beta"), 5, said
    CheckV "refused row: a later one adds a row to the log and moves nothing", _
           SheetActiveName(wb) & "|" & SheetOrder(wb) & "|" & SheetCellText(wb, "VLA_Log", "B3"), _
           "Alpha|Alpha,Beta,Gamma,VLA_Log(very hidden)|5"

    SheetCloseAll wb, Nothing, Nothing, priorWb
    Exit Sub
failed:
    d = Err.Description
    Report "refused row: unexpected error", False, d
    On Error Resume Next
    SheetCloseAll wb, Nothing, Nothing, priorWb
    On Error GoTo 0
End Sub

' U.36: how many markers a program's snapshot has now.
Private Function UndoMarkerCount(ByVal wb As Workbook, ByVal tag As String) As Long
    Dim i As Long
    Dim nm As String
    For i = 1 To wb.Worksheets.Count
        nm = wb.Worksheets(i).Name
        If VLA_IDE.VlaIdeSnapshotKind(nm) = "d" Then
            If VLA_IDE.VlaIdeTagsMatch(VLA_IDE.VlaIdeSnapshotTag(nm), tag) Then UndoMarkerCount = UndoMarkerCount + 1
        End If
    Next
End Function

' U.34: the name of a sheet held since before a put-back, "(gone)" when the
' sheet itself was deleted and another stands in its place.
Private Function SheetNameStill(ByVal ws As Worksheet) As String
    SheetNameStill = "(gone)"
    On Error Resume Next
    SheetNameStill = ws.Name
    On Error GoTo 0
End Function

' (vlasheetcount) through the interpreter's native Case on a scratch
' workbook, which it makes active first, as text: the number, or the
' error's words.
Private Function SheetCountSays(ByVal wb As Workbook) As String
    Dim v As Variant
    wb.Activate
    On Error Resume Next
    v = VLA_Interpreter.VlaEvalExpression("(vlasheetcount)")
    If Err.Number <> 0 Then
        SheetCountSays = "error: " & Err.Description
    Else
        SheetCountSays = CStr(v)
    End If
    On Error GoTo 0
End Function

' A program of sentences translated as Interpret translates it: step
' tracking off and the line marks on. The sheet sentences are the
' phrasebook's, which TestCompiledButtonClickParity leaves loaded; it is
' loaded here only when they are not understood, so that this test stands
' on its own and a whole run pays for no second load. "" comes back, with
' the refusal's words in d, when they still do not translate.
Private Function SheetSentencesVla(ByVal sentences As String, ByRef d As String) As String
    Dim attempt As Long
    For attempt = 1 To 2
        d = ""
        On Error Resume Next
        EnglishStepTracking False
        EnglishLineMarks True
        SheetSentencesVla = EnglishToVla(sentences)
        If Err.Number <> 0 Then d = Err.Description
        EnglishLineMarks False
        EnglishStepTracking True
        On Error GoTo 0
        If Len(d) = 0 Then Exit Function
        SheetSentencesVla = ""
        If attempt = 1 Then
            On Error Resume Next
            EnglishResetGrammar
            EnglishLoadVocabulary VLA_Tests.FindDevFile("english.vla")
            On Error GoTo 0
        End If
    Next
End Function

' A name's value in a run's frame, as text; the error's words when the
' frame holds none, and a word for a run that gave no frame.
Private Function SheetFrameText(ByVal frame As Object, ByVal key As String) As String
    If frame Is Nothing Then
        SheetFrameText = "(no frame)"
        Exit Function
    End If
    On Error Resume Next
    SheetFrameText = CStr(VLA_Runtime.VlaDictGet(frame, key))
    If Err.Number <> 0 Then SheetFrameText = "error: " & Err.Description
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------
'  AXM.11 (step 2): "What changed?" on two versions of a small ledger,
'  through the door the ribbon's command goes through
'  (VLA_IDE.VlaIdeWhatChanged); the command's own questions, which two
'  workbooks and which is the newer, are a person's and are reached only
'  by a click. The two versions are saved to the temporary folder, since
'  the list links only to a workbook that has a file in a folder of this
'  computer. The newer has a price, a share and a text typed over; the
'  text begins as a formula does in both. So one error appears and two
'  values move, one of them a share its cell shows as a percentage. The
'  list's lines are VLA_DiffList's own for this pair, taken from a run of
'  that module and typed nowhere by hand. AS.6-guarded: a raise anywhere
'  reports FAIL under this test's name, and every scratch workbook is
'  closed unsaved and both files removed whichever way it ends.
' ---------------------------------------------------------------------
Private Sub TestWhatChangedHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim olderWb As Workbook, newerWb As Workbook, twinWb As Workbook
    Dim listBook As Object
    Dim ws As Worksheet
    Dim said As String, refused As String, d As String, olderPath As String, newerPath As String
    Dim barWas As String, words As String, scope As String, note As String
    Dim scrWas As Boolean
    Dim booksWas As Long, what As Long, part As Long, level As Long
    On Error GoTo failed

    scope = "Frazaro compares what the cells hold, the sheets, the names, and the Tables, and nothing else: " & _
            "formats, comments, charts, and macros are not compared."
    note = "These formulas are the same in both versions, and only their values moved. A formula that reads " & _
           "the date, a random number, or another workbook moves by itself."
    olderPath = WhatChangedScratchPath("Older")
    newerPath = WhatChangedScratchPath("Newer")
    Set olderWb = WhatChangedScratch(False, olderPath)
    Set newerWb = WhatChangedScratch(True, newerPath)
    Set twinWb = WhatChangedScratch(False, "")
    scrWas = Application.ScreenUpdating
    barWas = CStr(Application.StatusBar)
    booksWas = Application.Workbooks.Count

    ' --- one workbook named as both versions ----------------------------
    VLA_IDE.VlaIdeWhatChanged olderWb, olderWb, listBook, said, refused
    CheckV "what changed: one workbook named as both versions is refused", refused, _
           "The older workbook and the newer workbook are both '" & olderWb.Name & "'. What changed? compares " & _
           "two different workbooks. Choose What changed? again and name two."
    Report "what changed: and no list is made of it", listBook Is Nothing, "a list came back"
    CheckV "what changed: nor any workbook", Application.Workbooks.Count, booksWas

    ' --- two workbooks alike --------------------------------------------
    VLA_IDE.VlaIdeWhatChanged olderWb, twinWb, listBook, said, refused
    CheckV "what changed: two workbooks alike are not refused", refused, ""
    CheckV "what changed: they are said to be alike, with what is compared", said, _
           "Frazaro compared " & olderWb.Name & " with " & twinWb.Name & ". Nothing changed. 13 cells were " & _
           "compared. " & scope
    Report "what changed: and no list is made of nothing", listBook Is Nothing, "a list came back"
    CheckV "what changed: nor any workbook for it", Application.Workbooks.Count, booksWas

    ' --- two versions: the list ------------------------------------------
    VLA_IDE.VlaIdeWhatChanged olderWb, newerWb, listBook, said, refused
    CheckV "what changed: two versions are compared", refused, ""
    If listBook Is Nothing Then
        Report "what changed: the list is a new workbook", False, "none came back"
    Else
        Set ws = listBook.Worksheets(1)
        CheckV "what changed: the list is one new workbook", Application.Workbooks.Count, booksWas + 1
        CheckV "what changed: its sheet is named for it", ws.Name, "What changed"
        CheckV "what changed: its title", WhatChangedRead(ws, 1, 1, 1, 1), "What changed"
        CheckV "what changed: the two workbooks it is of", _
               Left$(WhatChangedRead(ws, 2, 1, 2, 1), 71), _
               "From VlaWhatChangedOlder.xlsx to VlaWhatChangedNewer.xlsx, compared on "
        CheckV "what changed: what changed, counted, and what is compared", WhatChangedRead(ws, 3, 1, 4, 1), _
               "6 cells changed. 13 cells were compared.|" & scope
        CheckV "what changed: what its links are", WhatChangedRead(ws, 5, 1, 5, 1), _
               "A cell or range in this list is a link to its place: in the newer workbook, or in the older " & _
               "workbook for what was deleted."
        CheckV "what changed: and that the lines under another line are folded", WhatChangedRead(ws, 6, 1, 6, 1), _
               "Lines that stand under another line are folded. Press the 2 above the row numbers to unfold " & _
               "all of them, or the + beside a line to unfold the lines under it."
        CheckV "what changed: its headers", WhatChangedRead(ws, 8, 1, 8, 7), _
               "Change|Sheet|Cell or range|Before|After|Formula before|Formula after"
        CheckV "what changed: a line a change, what was done first, then the errors, then what moved", _
               WhatChangedRead(ws, 9, 1, 18, 1), _
               "What was done (3)|Put 35 in cell Ledger!B2.|Put ""=SUM(1,2) stays text"" in cell Ledger!A4.|" & _
               "Put 0.75 in cell Ledger!B4.|Errors that appeared (1)|" & _
               "Cell Ledger!C2 now shows #DIV/0!. Its formula did not change.|What moved because of it (2)|" & _
               note & "|Cell Ledger!B5 went from 30 to 55.|Cell Ledger!B6 went from 100% to 150%."
        CheckV "what changed: each line's sheet", WhatChangedRead(ws, 9, 2, 18, 2), _
               "|Ledger|Ledger|Ledger||Ledger|||Ledger|Ledger"
        CheckV "what changed: each line's cell", WhatChangedRead(ws, 9, 3, 18, 3), "|B2|A4|B4||C2|||B5|B6"
        CheckV "what changed: a number before and after is the number", _
               TypeName(ws.Cells(10, 4).Value) & " " & CStr(ws.Cells(10, 4).Value) & "|" & _
               TypeName(ws.Cells(10, 5).Value) & " " & CStr(ws.Cells(10, 5).Value), "Double 10|Double 35"
        CheckV "what changed: a text that begins as a formula does is the text, before and after", _
               WhatChangedRead(ws, 11, 4, 11, 5), "=not a formula|=SUM(1,2) stays text"
        CheckV "what changed: a number is shown in its cell's number format", _
               CStr(ws.Cells(12, 4).Text) & "|" & CStr(ws.Cells(12, 5).Text) & "|" & CStr(ws.Cells(12, 5).Value), _
               "50%|75%|0.75"
        CheckV "what changed: an error is its word, and a formula is its text", WhatChangedRead(ws, 14, 4, 14, 7), _
               "-0.04|#DIV/0!|=1/(B2-35)|=1/(B2-35)"
        CheckV "what changed: a value that moved, with the formula that moved it", WhatChangedRead(ws, 17, 4, 17, 7), _
               "30|55|=B2+B3|=B2+B3"
        CheckV "what changed: a share that moved, as its cell shows it", _
               CStr(ws.Cells(18, 4).Text) & "|" & CStr(ws.Cells(18, 5).Text), "100%|150%"
        CheckV "what changed: no cell of the list holds a formula", WhatChangedFormulas(ws), "none"
        CheckV "what changed: every place is a link, six of them", ws.Hyperlinks.Count, 6
        CheckV "what changed: a link goes to its cell in the newer workbook", WhatChangedLinkAt(ws, 10, 3), _
               "VlaWhatChangedNewer.xlsx Ledger!B2"
        CheckV "what changed: and leaves the place's text as it was", WhatChangedRead(ws, 10, 3, 10, 3), "B2"
        CheckV "what changed: the lines under the note are folded under it", _
               CStr(ws.Rows(16).OutlineLevel) & "|" & CStr(ws.Rows(17).OutlineLevel) & "|" & _
               CStr(ws.Rows(18).OutlineLevel) & "|" & CStr(ws.Rows(17).Hidden) & "|" & CStr(ws.Rows(16).Hidden), _
               "1|2|2|True|False"
    End If
    CheckV "what changed: the comparison's rows are let go", VLA_Diff.DiffRows(), 0
    VLA_DiffList.DiffListLine 1, what, part, level, words
    CheckV "what changed: and the list's lines", CStr(what) & "|" & words, "0|"
    CheckV "what changed: Excel's screen updating is as it was found", Application.ScreenUpdating, scrWas
    CheckV "what changed: and its status bar", CStr(Application.StatusBar), barWas
    CheckV "what changed: neither workbook is changed", CStr(olderWb.Saved) & "|" & CStr(newerWb.Saved), "True|True"

    WhatChangedCloseAll listBook, olderWb, newerWb, twinWb, priorWb, olderPath, newerPath
    Exit Sub
failed:
    d = Err.Description
    Report "what changed: unexpected error", False, d
    On Error Resume Next
    WhatChangedCloseAll listBook, olderWb, newerWb, twinWb, priorWb, olderPath, newerPath
    On Error GoTo 0
End Sub

' A file of the test's own in the temporary folder, taken away first if
' an earlier run left it.
Private Function WhatChangedScratchPath(ByVal which As String) As String
    Dim p As String
    p = Environ$("TEMP") & Application.PathSeparator & "VlaWhatChanged" & which & ".xlsx"
    On Error Resume Next
    If Len(Dir$(p)) > 0 Then Kill p
    On Error GoTo 0
    WhatChangedScratchPath = p
End Function

' One version of the test's ledger as a workbook of one sheet, saved
' where a path is given: the older version, or the newer, in which a
' price, a share and a text that begins as a formula does are typed
' over.
Private Function WhatChangedScratch(ByVal isNewer As Boolean, ByVal path As String) As Workbook
    Dim wb As Workbook
    Dim ws As Worksheet
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = "Ledger"
    ws.Range("A1").Value = "item"
    ws.Range("B1").Value = "price"
    ws.Range("A2").Value = "belt"
    ws.Range("A3").Value = "hat"
    ws.Range("B3").Value = 20
    ws.Range("A5").Value = "total"
    ws.Range("A6").Value = "share"
    ws.Range("B4").NumberFormat = "0%"
    ws.Range("B6").NumberFormat = "0%"
    If isNewer Then
        ws.Range("B2").Value = 35
        ws.Range("A4").Value = "'=SUM(1,2) stays text"
        ws.Range("B4").Value = 0.75
    Else
        ws.Range("B2").Value = 10
        ws.Range("A4").Value = "'=not a formula"
        ws.Range("B4").Value = 0.5
    End If
    ws.Range("B5").Formula = "=B2+B3"
    ws.Range("B6").Formula = "=B4*2"
    ws.Range("C2").Formula = "=1/(B2-35)"
    If Len(path) > 0 Then
        Application.DisplayAlerts = False
        wb.SaveAs path, 51        ' 51 = xlOpenXMLWorkbook, a workbook that can hold no macro
        Application.DisplayAlerts = True
    End If
    Set WhatChangedScratch = wb
End Function

' The cells of a block of the list, row by row, as texts joined with |.
Private Function WhatChangedRead(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal firstCol As Long, _
                                 ByVal lastRow As Long, ByVal lastCol As Long) As String
    Dim r As Long, c As Long
    Dim t As String
    For r = firstRow To lastRow
        For c = firstCol To lastCol
            If r > firstRow Or c > firstCol Then t = t & "|"
            t = t & CStr(ws.Cells(r, c).Value)
        Next c
    Next r
    WhatChangedRead = t
End Function

' Whether a sheet holds a formula: none, some or all of its cells.
Private Function WhatChangedFormulas(ByVal ws As Worksheet) As String
    Dim v As Variant
    v = ws.UsedRange.HasFormula
    If IsNull(v) Then
        WhatChangedFormulas = "some"
    ElseIf CBool(v) Then
        WhatChangedFormulas = "all"
    Else
        WhatChangedFormulas = "none"
    End If
End Function

' The link on a cell of the list: its file's name and the place in it,
' the sheet's name out of its quotes, or a word where the cell has no
' link or more than one.
Private Function WhatChangedLinkAt(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    Dim fileName As String
    If ws.Cells(r, c).Hyperlinks.Count <> 1 Then
        WhatChangedLinkAt = CStr(ws.Cells(r, c).Hyperlinks.Count) & " links"
        Exit Function
    End If
    fileName = Replace(CStr(ws.Cells(r, c).Hyperlinks(1).Address), "/", "\")
    fileName = Mid$(fileName, InStrRev(fileName, "\") + 1)
    WhatChangedLinkAt = fileName & " " & Replace(CStr(ws.Cells(r, c).Hyperlinks(1).SubAddress), "'", "")
End Function

' Every workbook of the test closed unsaved, its two files removed, and
' the workbook that was in front put back there.
Private Sub WhatChangedCloseAll(ByVal listBook As Object, ByVal olderWb As Workbook, ByVal newerWb As Workbook, _
                                ByVal twinWb As Workbook, ByVal priorWb As Workbook, _
                                ByVal olderPath As String, ByVal newerPath As String)
    Application.DisplayAlerts = False
    On Error Resume Next
    If Not listBook Is Nothing Then listBook.Close False
    If Not olderWb Is Nothing Then olderWb.Close False
    If Not newerWb Is Nothing Then newerWb.Close False
    If Not twinWb Is Nothing Then twinWb.Close False
    If Len(Dir$(olderPath)) > 0 Then Kill olderPath
    If Len(Dir$(newerPath)) > 0 Then Kill newerPath
    priorWb.Activate
    On Error GoTo 0
    Application.DisplayAlerts = True
End Sub

' =====================================================================
'  SEC.35: THE ENTRIES CLOSED TO CELLS, ASKED AS A CELL ASKS.
'
'  A formula in a cell of any open workbook can call a public Function
'  of a loaded project by its name. Every such entry of the add-in that
'  is not for a cell begins with VLA_Provenance.VlaClosedToCells, which
'  refuses when Excel says a cell is calling. TestCellCallersHost types
'  each of them into a cell of a scratch workbook, with arguments of
'  the types it takes, and allows two outcomes: the guard refused (the
'  cell shows #VALUE!, and the guard's own count names the entry), or
'  Excel would not let a cell name the entry at all (#NAME?). An entry
'  that answers fails the test. Two entries are silent and not closed,
'  the readers of the last refusal raised: asked from a cell they show
'  nothing, which the test requires after the refusals have given them
'  something to show.
'
'  THE ORDER IS A PRECAUTION. The entries asked first read a count and
'  do no more, and the test stops at the first entry that answers: the
'  entries asked last include the writer of Excel's auto-load list, so
'  if the guard should not see a cell here, the test learns it from an
'  entry that harms nothing and asks no other.
'
'  THE LIST, ClosedEntries, is held to the source by
'  tools\check_sec35_cell_callers.ps1: an entry that begins with the
'  guard there and has no place here fails that check, and so does a
'  name here that the source does not close, or one whose letters are
'  not its arguments.
'
'  THE PROBES below the test are the owner's pass and not the suite's:
'  what Excel says of a caller where Microsoft documents nothing (a
'  name a cell reads, a conditional format, a validation rule, a button
'  on a sheet), and whether a formula reaches a Private Function, a
'  Sub, or a Function behind a parameter no cell is thought able to
'  hand over. They measure; they hold nothing.
' =====================================================================

' The closed entries of the modules that ship. A line is a module and
' then its entries, each a name and, after the colon, a letter for each
' argument it must be given: S a text, N a number, B true or false, V
' any value, O an object (the test hands it a cell). 103 entries.
Private Function ClosedEntries() As String
    Dim t As String
    t = t & "VLA_Optimize OptimizeMemoRuns: OptimizeMemoCount:" & vbLf
    t = t & "VLA_Provenance VlaCellRefusals: VlaLastCellRefusal:" & vbLf
    t = t & "VLA_Align AlignNumberHex:N AlignStill:N" & vbLf
    t = t & "VLA_Diff DiffSheet:NSS DiffRun:B DiffRows: DiffRow:N DiffRowKind:N DiffRowKey:N DiffRowAtRow:N" & vbLf
    t = t & "VLA_Diff DiffRowAtColumn:N DiffRowIsTable:N DiffRowOld:N DiffRowNew:N DiffTally: DiffText:" & vbLf
    t = t & "VLA_DiffHost VlaDiffWorkbooks:OO VlaDiffWhyNot:" & vbLf
    t = t & "VLA VlaProfileShapes: VlaTranspile:S VlaCompileToForms:S VlaContextDepth: VlaExpandText:SB" & vbLf
    t = t & "VLA VlaPreludeBuilds: VlaPreludeCachePrint:B VlaEmbeddedText:S VlaListHeads:S VlaMacroDoc:S" & vbLf
    t = t & "VLA VlaSubDoc:S VlaAproposText: VlaFormat:S VlaExpandStepText:SNN VlaSelfDepth:" & vbLf
    t = t & "VLA_Provenance VlaProvenanceZoneFor:S" & vbLf
    t = t & "VLA_SentenceEngine EnglishToVla:S EnglishToVba:S EnglishRenderForm:V EnglishRenderText:S" & vbLf
    t = t & "VLA_SentenceEngine EnglishRenderSelfCheck: EnglishTokenReport:S EnglishLastErrorLine:" & vbLf
    t = t & "VLA_SentenceEngine EnglishClickHandlerNames: EnglishClickHandlerProcs: EnglishLastClaim:" & vbLf
    t = t & "VLA_SentenceEngine EnglishLoadVocabulary:S EnglishExpandedVocabularyText:S EnglishSourceHash:S" & vbLf
    t = t & "VLA_SentenceEngine EnglishRuleCoverageReport:S EnglishVocabHasRawForm:S" & vbLf
    t = t & "VLA_SentenceEngine EnglishLoadVocabularyText:S EnglishDiffVocabularyText:SS" & vbLf
    t = t & "VLA_SentenceEngine EnglishDiffVocabulary:SS EnglishVocabStats: EnglishLoadedSourcesReport:" & vbLf
    t = t & "VLA_SentenceEngine EnglishResolveCheck:S EnglishRuleUsage: EnglishRuleUsageCount:S" & vbLf
    t = t & "VLA_SentenceEngine EnglishLintReport: EnglishRuleCount: EnglishListRefSlots: EnglishRuleSource:" & vbLf
    t = t & "VLA_SentenceEngine EnglishListPhrases: TranslatedPathFor:SS EnglishTranslateToVla:SS" & vbLf
    t = t & "VLA_SentenceEngine EnglishTranslateToVba:SS EnglishLastNotes: EnglishListFunctionWords:" & vbLf
    t = t & "VLA_SentenceEngine EnglishAuditPhrasebook: EnglishAuditText:S" & vbLf
    t = t & "VLA_Runtime VlaHelperManifest: VlaRuntimeInjectText:" & vbLf
    t = t & "VLA_Lint VlaLintFormat:S" & vbLf
    t = t & "VLA_Datalog DatalogGroundIntegerRules: DatalogGroundVariantRules:" & vbLf
    t = t & "VLA_Optimize VlaOptimizeCell:O OptimizeRunCommand:S" & vbLf
    t = t & "VLA_Browser EnglishTranslateTextToVla:SSS EnglishTranslateTextToVba:SSSS" & vbLf
    t = t & "VLA_Console VlaConsoleRemember:S VlaConsoleTranscript: VlaConsoleHistoryCount:" & vbLf
    t = t & "VLA_Console VlaConsoleRecall:BNSSS VlaConsoleAnswer:SS" & vbLf
    t = t & "VLA_Loader VlaImportFile:S VlaReadFile:S VlaProfileFolder:" & vbLf
    t = t & "VLA_Interpreter VlaSkeletonDemoVla: VlaInterpret:S VlaInterpretEntry:SS VlaEvalExpression:S" & vbLf
    t = t & "VLA_Interpreter VlaHasProc:S VlaInterpreterLine: VlaInterpreterEffectLog: VlaInterpreterValue:V" & vbLf
    t = t & "VLA_Interpreter VlaInterpreterPrinted:" & vbLf
    t = t & "VLA_IDE VlaCliRun:S VlaRegisterForAutoLoad: VlaUnregisterAutoLoad: VlaIdeInfo:" & vbLf
    t = t & "VLA_IDE VlaPhrasebookApprovalsReport:" & vbLf
    ClosedEntries = t
End Function

' The silent entries of the modules that ship: each begins with
' VLA_Provenance.VlaACellIsCalling and leaves with no answer when a cell
' asks, where a closed entry refuses. Held to the source by the same
' check.
Private Function SilentEntries() As String
    SilentEntries = "VlaLastRaisedMsgId VlaLastRaisedMsgText"
End Function

' The arguments a formula writes for an entry's letters.
Private Function ArgumentsFor(ByVal letters As String) As String
    Dim i As Long
    Dim r As String
    For i = 1 To Len(letters)
        If i > 1 Then r = r & ","
        Select Case Mid$(letters, i, 1)
            Case "S": r = r & """x"""
            Case "B": r = r & "FALSE"
            Case "O": r = r & "$Z$1"
            Case Else: r = r & "1"
        End Select
    Next i
    ArgumentsFor = r
End Function

' Writes a formula into a cell and says what the cell then shows: its
' value as text, an error by its name, or that Excel did not take it.
Private Function CellAsked(ByVal cell As Range, ByVal formulaText As String) As String
    Dim d As String
    Dim took As Boolean
    On Error Resume Next
    cell.Formula = formulaText
    If Err.Number <> 0 Then d = Err.Description
    took = cell.HasFormula
    On Error GoTo 0
    ' Whether Excel took the formula is read from the cell and not from
    ' Err (2026-12-28): what Err holds after a write whose formula calls
    ' an entry the guard refuses is not measured yet, and the cell says
    ' it either way. VlaCellCallerSteps writes what Err is left holding.
    If Not took Then
        CellAsked = "not taken: " & d
        Exit Function
    End If
    CellAsked = CellShows(cell)
End Function

' What a cell shows: its value as text, or an error by its name.
Private Function CellShows(ByVal cell As Range) As String
    Dim v As Variant
    v = cell.Value
    If IsError(v) Then
        Select Case v
            Case CVErr(xlErrValue): CellShows = "#VALUE!"
            Case CVErr(xlErrName): CellShows = "#NAME?"
            Case CVErr(xlErrRef): CellShows = "#REF!"
            Case CVErr(xlErrNA): CellShows = "#N/A"
            Case Else: CellShows = CStr(v)
        End Select
    ElseIf VarType(v) = vbBoolean Then
        ' Spelled here, since CStr of a Boolean follows Excel's language.
        If v Then CellShows = "TRUE" Else CellShows = "FALSE"
    Else
        CellShows = CStr(v)
    End If
End Function

Private Sub TestCellCallersHost()
    Dim priorWb As Workbook
    Set priorWb = ActiveWorkbook
    Dim scratchWb As Workbook
    Set scratchWb = Workbooks.Add
    Dim ws As Worksheet
    Set ws = scratchWb.Worksheets(1)
    Dim book As String
    book = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"

    ' The control. A cell of another workbook reaches a Function of this
    ' project, and Excel names that cell as the caller: without both,
    ' nothing below measures anything.
    Dim controlShown As String
    controlShown = CellAsked(ws.Range("A1"), "=" & book & "VlaWhoCalls(""pin"")")
    Dim controlOk As Boolean
    controlOk = (InStr(1, controlShown, "VlaWhoCalls [pin]: a cell, ", vbBinaryCompare) = 1)
    Report "sec.35: a formula in another workbook's cell calls a Function of this one, and Excel names the cell", _
           controlOk, "the cell shows: " & controlShown

    Dim lines() As String, parts() As String, pair() As String
    Dim i As Long, j As Long, rowNum As Long
    Dim total As Long, asked As Long, refused As Long, unnamed As Long, answered As Long
    Dim countBefore As Long, countAfter As Long
    Dim entryName As String, shown As String, lastRefused As String
    Dim unnamedIn As String, answers As String
    Dim firstName As String, firstId As String, firstText As String
    lines = Split(ClosedEntries(), vbLf)
    rowNum = 1
    For i = LBound(lines) To UBound(lines)
        parts = Split(lines(i), " ")
        For j = 1 To UBound(parts)
            total = total + 1
            If controlOk And answered = 0 Then
                pair = Split(parts(j), ":")
                entryName = pair(0)
                rowNum = rowNum + 1
                asked = asked + 1
                countBefore = VLA_Provenance.VlaCellRefusals()
                shown = CellAsked(ws.Cells(rowNum, 1), "=" & book & entryName & "(" & ArgumentsFor(pair(1)) & ")")
                countAfter = VLA_Provenance.VlaCellRefusals()
                lastRefused = VLA_Provenance.VlaLastCellRefusal()
                If shown = "#VALUE!" And countAfter > countBefore And lastRefused = entryName Then
                    refused = refused + 1
                    If refused = 1 Then
                        firstName = entryName
                        firstId = VLA_Messages.VlaLastRaisedMsgId()
                        firstText = VLA_Messages.VlaLastRaisedMsgText()
                    End If
                ElseIf shown = "#NAME?" And countAfter = countBefore Then
                    unnamed = unnamed + 1
                    If InStr(1, " " & unnamedIn & " ", " " & parts(0) & " ", vbBinaryCompare) = 0 Then
                        unnamedIn = Trim$(unnamedIn & " " & parts(0))
                    End If
                Else
                    answered = answered + 1
                    answers = entryName & " shows " & Left$(shown, 80) & " (the guard counted " & _
                              CStr(countAfter - countBefore) & "), and the entries after it were not asked"
                End If
            End If
        Next j
    Next i

    If controlOk Then
        Debug.Print "        sec.35: " & CStr(asked) & " closed entries asked from a cell: " & CStr(refused) & _
                    " refused by the guard, " & CStr(unnamed) & " that a cell cannot name" & _
                    IIf(Len(unnamedIn) > 0, " (in " & unnamedIn & ")", "") & ", " & CStr(answered) & " answered"
        Report "sec.35: no closed entry answers a cell", answered = 0, answers
        Report "sec.35: every closed entry on the list was asked", asked = total, _
               "asked " & CStr(asked) & " of " & CStr(total)
        Report "sec.35: the guard refused where a cell could name the entry", refused > 0, _
               "refused none of " & CStr(asked)
        Dim saysName As Boolean
        saysName = (InStr(1, firstText, firstName & " is not a worksheet function", vbBinaryCompare) > 0)
        Report "sec.35: the refusal is the catalogue's own, and names the entry", _
               firstId = "sec35-closed-to-cells" And saysName, "id '" & firstId & "', text '" & firstText & "'"

        ' The readers of the last refusal answer a cell with nothing: no
        ' refusal, since code a worksheet function runs may read them, and
        ' no word of the refusal this suite can read at the same moment.
        Dim silentNames() As String
        Dim silentShown As String, silentBad As String, suiteReads As String
        silentNames = Split(SilentEntries(), " ")
        For i = LBound(silentNames) To UBound(silentNames)
            rowNum = rowNum + 1
            silentShown = CellAsked(ws.Cells(rowNum, 1), "=" & book & silentNames(i) & "()")
            If Len(silentShown) > 0 And silentShown <> "#NAME?" Then
                silentBad = Trim$(silentBad & " " & silentNames(i) & " shows " & Left$(silentShown, 60))
            End If
        Next i
        suiteReads = VLA_Messages.VlaLastRaisedMsgId()
        Report "sec.35: a reader of the last refusal answers a cell with nothing", _
               Len(silentBad) = 0 And Len(suiteReads) > 0, silentBad & " (the suite reads '" & suiteReads & "')"

        ' A worksheet function is for cells: it answers, and the guard has
        ' counted nothing on its way.
        countBefore = VLA_Provenance.VlaCellRefusals()
        shown = CellAsked(ws.Range("C1"), "=" & book & "DATALOG(""(fact (p a)) (query (p a))"")")
        countAfter = VLA_Provenance.VlaCellRefusals()
        Report "sec.35: a worksheet function still answers a cell", shown = "TRUE", "the cell shows: " & shown
        Report "sec.35: and the guard refused nothing on its way", countAfter = countBefore, _
               "the guard counted " & CStr(countAfter - countBefore)
    End If

    Application.DisplayAlerts = False
    scratchWb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    priorWb.Activate
End Sub

' ---------------------------------------------------------------------
'  SEC.35's probes
' ---------------------------------------------------------------------

' What Excel says of whoever entered Visual Basic, in a few words.
Private Function CallerWords() As String
    Dim kind As String
    kind = TypeName(Application.Caller)
    Select Case kind
        Case "Range"
            CallerWords = "a cell, " & Application.Caller.Address(False, False, xlA1, True)
        Case "String"
            CallerWords = "a text, " & CStr(Application.Caller)
        Case "Error"
            CallerWords = "no caller Excel names, " & CStr(Application.Caller)
        Case Else
            CallerWords = "a " & kind
    End Select
End Function

Private Function KeepCaller(ByVal probe As String, ByVal note As String) As String
    Dim said As String
    said = probe
    If Len(note) > 0 Then said = said & " [" & note & "]"
    said = said & ": " & CallerWords()
    mWhoCalled = mWhoCalled & said & vbCrLf
    KeepCaller = said
End Function

' A probe a formula may call: it answers with what Excel says of its
' caller, and keeps the line. Open on purpose, and in no add-in.
Public Function VlaWhoCalls(Optional ByVal note As String = "") As String
    VlaWhoCalls = KeepCaller("VlaWhoCalls", note)
End Function

' The same, the module's own: does a formula reach a Private Function?
Private Function VlaWhoCallsPrivately(Optional ByVal note As String = "") As String
    VlaWhoCallsPrivately = KeepCaller("VlaWhoCallsPrivately", note)
End Function

' The same, a Sub: does a formula reach one, and does a button?
Public Sub VlaWhoCallsSub(Optional ByVal note As String = "")
    KeepCaller "VlaWhoCallsSub", note
End Sub

' The same behind the two kinds of parameter the check takes no cell to
' be able to hand over: a list of one type, and an object that is no cell.
Public Function VlaWhoCallsBytes(ByRef bytes() As Byte) As String
    VlaWhoCallsBytes = KeepCaller("VlaWhoCallsBytes", "")
End Function

Public Function VlaWhoCallsList(ByVal items As Collection) As String
    VlaWhoCallsList = KeepCaller("VlaWhoCallsList", "")
End Function

' What the probes kept, a line a call; with forget, the record emptied
' after. Closed to cells.
Public Function VlaWhoCalled(Optional ByVal forget As Boolean = False) As String
    VLA_Provenance.VlaClosedToCells "VlaWhoCalled"
    VlaWhoCalled = mWhoCalled
    If forget Then mWhoCalled = ""
End Function

' One probe from a cell: its label beside it, and what the cell shows
' printed.
Private Sub ProbeCell(ByVal ws As Worksheet, ByRef rowNum As Long, ByVal label As String, ByVal formulaText As String)
    rowNum = rowNum + 1
    ws.Cells(rowNum, 1).Value = label
    Debug.Print "  " & label & ": " & CellAsked(ws.Cells(rowNum, 2), formulaText)
End Sub

' A name of the workbook; empty, or why Excel did not take it.
Private Function ProbeName(ByVal wb As Workbook, ByVal nameText As String, ByVal refersTo As String) As String
    On Error Resume Next
    wb.Names.Add Name:=nameText, RefersTo:=refersTo
    If Err.Number <> 0 Then ProbeName = Err.Description
    On Error GoTo 0
End Function

' A shape that runs a procedure of this project when it is clicked.
Private Sub ProbeShape(ByVal ws As Worksheet, ByRef rowNum As Long, ByVal label As String, ByVal runs As String)
    Dim shp As Object
    Dim d As String
    rowNum = rowNum + 2
    On Error Resume Next
    Set shp = ws.Shapes.AddShape(1, ws.Cells(rowNum, 1).Left, ws.Cells(rowNum, 1).Top, 420, 24)
    shp.TextFrame.Characters.Text = label
    shp.OnAction = runs
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Debug.Print "  " & label & ": not set up, " & d
    Else
        Debug.Print "  " & label & ": a shape at row " & CStr(rowNum) & ", to be clicked"
    End If
End Sub

' SEC.35's probes, the owner's pass: run it from the Immediate window. It
' makes a workbook that holds no macro, asks each question below from it,
' prints what each cell shows, and leaves the workbook open, since four
' of the questions are answered only when a person looks at a cell, types
' into one or clicks a shape. ? VlaWhoCalled() then says who Excel named
' as the caller each time.
Public Sub VlaCellCallerProbes()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim book As String, d As String
    Dim r As Long, formatRow As Long, ruleRow As Long
    mWhoCalled = ""
    Set wb = Workbooks.Add
    Set ws = wb.Worksheets(1)
    book = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"
    ws.Range("A1").Value = "what is asked"
    ws.Range("B1").Value = "what the cell shows"
    ws.Range("D1").Value = "abc"
    ws.Columns(1).ColumnWidth = 62
    ws.Columns(2).ColumnWidth = 44
    Debug.Print "===== SEC.35 PROBES ====="
    r = 1
    ProbeCell ws, r, "1 a public Function, from a cell", "=" & book & "VlaWhoCalls(""cell"")"
    ProbeCell ws, r, "2 a Private Function, from a cell", "=" & book & "VlaWhoCallsPrivately(""cell"")"
    ProbeCell ws, r, "3 a Sub, from a cell", "=" & book & "VlaWhoCallsSub(""cell"")"
    ProbeCell ws, r, "4 a Function that takes a list of bytes, handed a text", "=" & book & "VlaWhoCallsBytes(""abc"")"
    ProbeCell ws, r, "5 the same, handed a cell", "=" & book & "VlaWhoCallsBytes(D1)"
    ProbeCell ws, r, "6 the same, handed a list", "=" & book & "VlaWhoCallsBytes({1,2,3})"
    ProbeCell ws, r, "7 a Function that takes a Collection, handed a cell", "=" & book & "VlaWhoCallsList(D1)"
    ProbeCell ws, r, "8 a Function of a module that says Option Private Module", "=" & book & "Fold(""Ab"")"
    ProbeCell ws, r, "9 the same, named with its module", "=" & book & "VLA_Identity.Fold(""Ab"")"
    ProbeCell ws, r, "10 a closed entry, the reader of a file", "=" & book & "VlaReadFile(""C:\Windows\win.ini"")"

    d = ProbeName(wb, "FrazaroProbeOpen", "=" & book & "VlaWhoCalls(""name"")")
    If Len(d) = 0 Then
        ProbeCell ws, r, "11 a name that calls a public Function, read by a cell", "=FrazaroProbeOpen"
    Else
        Debug.Print "  11 the name was not taken: " & d
    End If
    d = ProbeName(wb, "FrazaroProbeClosed", "=" & book & "VlaReadFile(""C:\Windows\win.ini"")")
    If Len(d) = 0 Then
        ProbeCell ws, r, "12 a name that calls a closed entry, read by a cell", "=FrazaroProbeClosed"
    Else
        Debug.Print "  12 the name was not taken: " & d
    End If

    ' A conditional format and a validation rule, each through a name:
    ' Excel evaluates the first when it draws the cell and the second
    ' when a person types into it.
    r = r + 1
    formatRow = r
    ws.Cells(r, 1).Value = "13 a conditional format: green beside this if its Function was called"
    ws.Cells(r, 2).Value = "look at this cell"
    d = ProbeName(wb, "FrazaroProbeFormat", "=LEN(" & book & "VlaWhoCalls(""format"")) > 0")
    On Error Resume Next
    With ws.Cells(r, 2).FormatConditions.Add(Type:=xlExpression, Formula1:="=FrazaroProbeFormat")
        .Interior.Color = RGB(146, 208, 80)
    End With
    If Err.Number <> 0 Then d = d & " " & Err.Description
    On Error GoTo 0
    If Len(Trim$(d)) > 0 Then Debug.Print "  13 the format was not set up: " & Trim$(d)

    r = r + 1
    ruleRow = r
    ws.Cells(r, 1).Value = "14 a validation rule: type 1 into the cell beside this"
    d = ProbeName(wb, "FrazaroProbeRule", "=LEN(" & book & "VlaWhoCalls(""validation"")) > 0")
    On Error Resume Next
    ws.Cells(r, 2).Validation.Add Type:=xlValidateCustom, AlertStyle:=xlValidAlertStop, Formula1:="=FrazaroProbeRule"
    If Err.Number <> 0 Then d = d & " " & Err.Description
    On Error GoTo 0
    If Len(Trim$(d)) > 0 Then Debug.Print "  14 the rule was not set up: " & Trim$(d)

    ProbeShape ws, r, "15 click: a Sub of this project", book & "VlaWhoCallsSub"
    ProbeShape ws, r, "16 click: the same, an argument written in the text", book & "'VlaWhoCallsSub ""shape""'"
    ProbeShape ws, r, "17 click: a public Function of this project", book & "VlaWhoCalls"

    Debug.Print "----- who Excel named as the caller, so far -----"
    Debug.Print mWhoCalled
    Debug.Print "----- by hand, in the workbook this left open: look at B" & CStr(formatRow) & _
                ", type 1 into B" & CStr(ruleRow) & " and press Enter, click each of the three shapes; then, with a module of " & _
                ThisWorkbook.Name & " clicked: ? VlaWhoCalled() -----"
End Sub

' ---------------------------------------------------------------------
'  SEC.35's steps (2026-12-28)
' ---------------------------------------------------------------------
'  Excel has ended three times with cells of this item's at work: twice
'  inside TestCellCallersHost on 2026-12-23, and on 2026-12-28 while
'  ? VlaSelfTests() ran beside a workbook whose cells called this
'  project. Each time it took what it had printed with it.
'  VlaCellCallerSteps takes the steps one at a time and writes each to a
'  file before it is taken and again when it has returned, the file
'  closed each time, so that the file's last line names the step Excel
'  did not come back from:
'      %TEMP%\frazaro_sec35_steps.txt
'  Run it from the Immediate window after Debug > Compile, a module of
'  this workbook clicked, before anything else is run in the session:
'      VlaCellCallerSteps
'  Its steps are what a workbook that arrives could make happen while
'  this project's code runs: a cell that calls a Function of this module
'  (the control), one a silent entry answers with nothing, a worksheet
'  function, a closed entry the guard refuses, this module's calls
'  across to the guard's readers after a refusal, a refused cell that
'  Excel calculates again because a cell it reads changed, the same
'  under the interpreter as a Run would do it, and TestCellCallersHost
'  whole.
'      VlaCellCallerSteps True
'  first builds, runs and drops a scratch module in this project, as
'  TestExprParity does. Every run that ended Excel had done that in its
'  session and no call from a cell that stood had, so it is the step
'  expected to end Excel, and it is taken only on purpose.
'  An instrument: it measures and holds nothing, and no test calls it.
' ---------------------------------------------------------------------

Private Function StepsPath() As String
    StepsPath = Environ$("TEMP") & Application.PathSeparator & "frazaro_sec35_steps.txt"
End Function

' A line of the steps' file, the file closed again before the step goes
' on, and the same line printed.
Private Sub StepSay(ByVal said As String)
    Dim f As Integer
    f = FreeFile
    Open StepsPath() For Append As #f
    Print #f, Format$(Now, "hh:nn:ss") & "  " & said
    Close #f
    Debug.Print "  " & said
End Sub

' One step that writes a formula into a cell. Said before it is taken;
' then a mark written with no procedure of this project called, so that
' the write is told from what follows it; then what the cell shows,
' whether it kept the formula and the number Err was left holding; then
' how many refusals the guard counted, read by a call across to it.
Private Sub StepCell(ByVal label As String, ByVal cell As Range, ByVal formulaText As String)
    Dim countBefore As Long, countAfter As Long
    Dim errNumber As Long
    Dim took As Boolean
    Dim stepsFile As String
    Dim f As Integer
    stepsFile = StepsPath()
    StepSay label & " begins: " & formulaText
    countBefore = VLA_Provenance.VlaCellRefusals()
    On Error Resume Next
    Err.Clear
    cell.Formula = formulaText
    errNumber = Err.Number
    On Error GoTo 0
    f = FreeFile
    Open stepsFile For Append As #f
    Print #f, "          back from the write"
    Close #f
    took = cell.HasFormula
    StepSay label & " wrote: the cell shows [" & CellShows(cell) & "], kept the formula " & _
            IIf(took, "yes", "no") & ", Err " & CStr(errNumber)
    countAfter = VLA_Provenance.VlaCellRefusals()
    StepSay label & " ends: the guard counted " & CStr(countAfter - countBefore)
End Sub

Public Sub VlaCellCallerSteps(Optional ByVal afterAScratchBuild As Boolean = False)
    Dim f As Integer
    Dim stepsFile As String
    Dim priorWb As Workbook
    Dim scratchWb As Workbook
    Dim ws As Worksheet
    Dim book As String, said As String
    Dim countBefore As Long, errNumber As Long
    Dim frame As Object
    Dim fn As Variant

    stepsFile = StepsPath()
    f = FreeFile
    Open stepsFile For Output As #f
    Print #f, "SEC.35's steps, " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & ", in " & ThisWorkbook.Name & _
              IIf(afterAScratchBuild, ", after a scratch build", ", with no scratch build")
    Close #f
    Debug.Print "===== SEC.35 STEPS, each written to " & stepsFile & " ====="

    StepSay "0 begins: a scratch workbook"
    Set priorWb = ActiveWorkbook
    Set scratchWb = Workbooks.Add
    Set ws = scratchWb.Worksheets(1)
    ws.Activate
    ws.Columns(1).ColumnWidth = 40
    book = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"
    StepSay "0 ends: " & scratchWb.Name & "; calculation " & CStr(Application.Calculation) & _
            "; the guard has counted " & CStr(VLA_Provenance.VlaCellRefusals()) & " so far"

    If afterAScratchBuild Then
        StepSay "B begins: a scratch module built, run and dropped in this project, as TestExprParity does"
        CheckExprParity "(+ 2 3)"
        StepSay "B ends"
    End If

    StepCell "1 the control, a cell that calls a Function of this module", ws.Range("A1"), _
             "=" & book & "VlaWhoCalls(""steps"")"
    StepCell "2 a silent entry", ws.Range("A2"), "=" & book & "VlaLastRaisedMsgId()"
    StepCell "3 a worksheet function", ws.Range("A3"), "=" & book & "DATALOG(""(fact (p a)) (query (p a))"")"
    StepCell "4 a closed entry", ws.Range("A4"), "=" & book & "OptimizeMemoRuns()"

    StepSay "5 begins: this module calls across to the guard's readers and the catalogue's"
    said = CStr(VLA_Provenance.VlaCellRefusals())
    StepSay "5a VlaCellRefusals answered " & said
    said = VLA_Provenance.VlaLastCellRefusal()
    StepSay "5b VlaLastCellRefusal answered " & said
    said = VLA_Messages.VlaLastRaisedMsgId()
    StepSay "5c VlaLastRaisedMsgId answered " & said
    said = VLA_Messages.VlaLastRaisedMsgText()
    StepSay "5d VlaLastRaisedMsgText answered " & Left$(said, 70)
    StepSay "5 ends"

    StepCell "6 a second closed entry", ws.Range("A5"), "=" & book & "OptimizeMemoCount()"

    ws.Range("B1").Value = 1
    StepCell "7 a closed entry that reads a cell", ws.Range("C1"), "=" & book & "AlignNumberHex(B1)"

    StepSay "8 begins: the cell it reads is changed, so Excel calculates the refused cell again under this procedure"
    countBefore = VLA_Provenance.VlaCellRefusals()
    On Error Resume Next
    Err.Clear
    ws.Range("B1").Value = 2
    errNumber = Err.Number
    On Error GoTo 0
    f = FreeFile
    Open stepsFile For Append As #f
    Print #f, "          back from the write"
    Close #f
    StepSay "8 wrote: C1 shows [" & CellShows(ws.Range("C1")) & "], Err " & CStr(errNumber)
    StepSay "8 ends: the guard counted " & CStr(VLA_Provenance.VlaCellRefusals() - countBefore)

    StepSay "9 begins: the interpreter changes that cell, as a Run would"
    countBefore = VLA_Provenance.VlaCellRefusals()
    said = ""
    On Error Resume Next
    Err.Clear
    Set frame = VLA_Interpreter.VlaInterpret("(begin (set! (. (range ""B1"") value) 3))", scratchWb)
    errNumber = Err.Number
    If errNumber <> 0 Then said = " (" & Left$(Err.Description, 80) & ")"
    On Error GoTo 0
    f = FreeFile
    Open stepsFile For Append As #f
    Print #f, "          back from the interpreter"
    Close #f
    StepSay "9 ran: Err " & CStr(errNumber) & said & ", B1 holds " & CellShows(ws.Range("B1")) & _
            ", C1 shows [" & CellShows(ws.Range("C1")) & "]"
    StepSay "9 ends: the guard counted " & CStr(VLA_Provenance.VlaCellRefusals() - countBefore)

    StepCell "9a an OPTIMIZE cell whose rules name a closed entry", ws.Range("D1"), _
             "=" & book & "OPTIMIZE(" & book & "VlaCellRefusals(), B2:C3)"

    StepSay "9b begins: Optimize Selected Cell reads that cell's first argument, as a command does"
    countBefore = VLA_Provenance.VlaCellRefusals()
    said = ""
    On Error Resume Next
    Err.Clear
    VLA_Optimize.VlaOptimizeCell ws.Range("D1")
    errNumber = Err.Number
    If errNumber <> 0 Then said = " (" & Left$(Err.Description, 140) & ")"
    On Error GoTo 0
    f = FreeFile
    Open stepsFile For Append As #f
    Print #f, "          back from the command"
    Close #f
    StepSay "9b ran: Err " & CStr(errNumber) & said
    StepSay "9b ends: the guard counted " & CStr(VLA_Provenance.VlaCellRefusals() - countBefore)

    StepSay "10 begins: the scratch workbook is closed"
    Application.DisplayAlerts = False
    scratchWb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    If Not priorWb Is Nothing Then priorWb.Activate
    StepSay "10 ends"

    StepSay "11 begins: TestCellCallersHost whole, every closed entry asked from a cell"
    mPass = 0
    mFail = 0
    Set mFailedNames = New Collection
    TestCellCallersHost
    StepSay "11 ends: " & CStr(mPass) & " passed, " & CStr(mFail) & " failed"
    For Each fn In mFailedNames
        StepSay "   FAIL  " & CStr(fn)
    Next fn

    StepSay "done: every step returned"
    Debug.Print "===== SEC.35 STEPS: every step returned; they are in " & stepsFile & " ====="
End Sub
