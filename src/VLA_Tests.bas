Attribute VB_Name = "VLA_Tests"
Option Explicit
Public Const VLA_TESTS_VERSION As String = "SEC.35"
' SEC.35 (Found 8): TestOptimizeArgShape, dispatched after
' TestCellCallerRule, holds how the command that solves an OPTIMIZE cell
' reads an argument from its text: a text in quotes, an address, a name,
' and every formula refused, so that it never hands Excel one to evaluate.
' AXM.14 (slice 3): eleven pins of a condition that an If, an Otherwise
' if, a While or an Until makes hold it to the form a control's
' comparison has, the operator over the order VlaCompare gives the two
' values, (> (vlacompare l r) 0) where it was (> l r).
' AXM.14 (a half): TestCompare holds a number half way between two numbers
' of fifteen digits to the one further from 0, six pins, and the counts of
' scripts\compare.txt as it is written again, 341 pairs and 165 of them
' equal.
' AXM.11 (step 2): TestWhatChanged, dispatched after TestBuildRibbon, holds
' which of two workbooks "What changed?" takes for the newer before it
' asks its person (VLA_IDE.VlaIdeWhatChangedOrder), and the list's
' sentences over the pairs VLA_Tests_Diff makes by hand (its
' DiffTestList, which the diff self-test runs too); and TestBuildRibbon
' counts twenty-five buttons, "What changed?" the first of the Auditing
' group.
' AXM.14 (slice 2): TestControlWithin, dispatched after TestCompare, holds
' a control that allows a difference: the runtime's VlaControlWithin, its
' record and its words, a number and a percent, the edge as a cell's
' formula holds it, two equal values no distance apart, nothing as 0,
' each value that is no number recorded as not checked, and what the
' reader of a program's rows makes of such a control. TestCompare's pins
' of two texts move with their meaning: capitals are set aside now, as a
' cell's formula sets them. And TestUndoScan holds the Run's scan to a
' program whose first word begins with the letters "sheet", which stopped
' it.
' VLA.24: TestWordTest, dispatched after TestBinderAsBoundWord, holds
' (word? x), a word told from a text, a number and a list, read as every
' primitive's argument is.
' VLA.23: TestBinderAsBoundWord, dispatched after TestRefuseExpand, holds a
' binder's name written as a bind-expand's word refused where the binder is
' read, bindings that are computed read as any form, and what was never
' refused.
' AXM.14 (slice 1): TestCompare, dispatched after TestControlReport, holds
' the runtime's VlaCompare, the order a control's comparison asks: two
' numbers as a cell's formula orders them, over the pairs of
' scripts\compare.txt, the language's own writing, each number taken from
' its bits; every kind of number a number, and a date one; and any other
' pair as VBA's own operators order it. ControlForm writes a control's
' comparison as the engine writes it now.
' IN.16: TestInterpreterSec1DynamicMemberRefused holds the refusal to the
' words a person reads, the member's name and the Interpreter's fixed
' list, to naming no part of how the interpreter is built and, at the
' owner's ruling of the item's pass, to ending on Compile and Run; and
' TestInterpreterSetPlaceArguments, dispatched after it, holds that what a
' '.' place says after its member is read and handed to the write: a
' member that takes no argument handed one, and Range with two or with
' none, each refused by name where the first was set with its argument
' dropped, and an argument evaluated before the write.
' VLA.22: TestRefuseExpand, dispatched after TestBoundWords, holds a refusal
' a source raises in its own words, (refuse-expand piece ...): its words, a
' branch not chosen never reaching it, and its own three refusals.
' VLA.21: TestBoundWords, dispatched after TestFormulaNames, holds
' bind-expand binding the words its form names; and four pins of
' TestSelfForms move with their meaning: the shape's words, another word
' bound where it was refused, self bound twice refused by the word's id
' where the shape's refused it, and self beside another word.
' G-PARAPHRASE: TestSheetMacros holds the phrasebook's activate-sheet to
' two lines of VBA, the runtime's VlaCheckSheetPresent and then the act
' as it was, so that a sheet that is not there is refused in words; and
' since the fold-in the three macros that write to a sheet named,
' put-into-cell-of-sheet, copy-range-to-sheet and set-tab-color, the same.
' AXM.2 (slice 2): TestControlReport, dispatched after TestGActSeam,
' holds a control's result: the runtime's record of the controls a
' program checked and its words for each (VlaControl, VlaComparable and
' VlaControlUnchecked, armed and read as a stop's is, and shown through
' the seam when nothing is waiting), and what the Run button makes of a
' record: the color of a row, the message a Run ends with, and what a
' program's rows are, read from its translation (VLA_IDE's VlaIdeActs,
' VlaIdeControlsOnly and VlaIdeUnplacedControl).
' AXM.2 (slice 1): VlaSelfTest dispatches VLA_Tests_Grammar's TestGActSeam
' after TestGFormulaNamedFigures: the act seam and the control, the port's
' tests of core/src/english/act.rs asked of the reference.
' U.36: TestUndoMadeMarks, dispatched after TestSheetContext, holds
' VLA_IDE's VlaIdeMadeMarks, the markers a Run's end makes for the sheets
' the Run made: a sheet marked under its own name, never one whose name
' stood before the Run or has a marker already, and under a stand-in
' where a marker's name cannot hold the sheet's or the name is a part in
' use.
' G-PARAPHRASE: TestSheetContext, dispatched after TestUndoReach, holds
' the two readers of the sheet a program works on, VLA_IDE's
' VlaIdeSheetContext (the rows of a translation that work on a sheet or
' go to one, in the order of the program's lines) and VlaIdeDeclaredSheet
' (a Run's workspace, the first sheet worked on and never one only gone
' to). TestSheetMacros holds both over the phrasebook's own sentences in
' their new wordings, "Work on Sheet1.", "Switch to tab Results.",
' "Go to worksheet Data.", with Undo's scan of a sentence that says tab
' or worksheet and Validate's refusal of Frazaro's own sheets in them.
'
' SEC.33: TestAutoLoadRule, dispatched after TestUninstallGuard, holds the
' rule by which Frazaro finds its own entry among the add-ins Excel loads
' (VLA_IDE's VlaIdeAutoLoadTarget, Names, Plan, Slot and Place) to the
' cases of scripts\autoload.txt, read line by line, the file the
' installer's copy of the rule is held to as well; a case is a pin.
' SEC.35: a formula in a cell of any open workbook can call a public
' Function of a module by its name, and this module is in the development
' workbook whenever that is open. Its entries that a cell could call and
' that do more than answer from their arguments ask
' VLA_Provenance.VlaClosedToCells first: VlaSelfTest, VlaSelfTestScale,
' VlaWriteGoldens, VlaWriteInterpreterGoldens, VlaGoldens,
' VlaWriteTokenGolden, VlaWriteRefusalGolden, VlaWriteRefersGolden,
' VlaWriteEgressGolden, VlaWriteExpandGolden, VlaMeasureEach,
' VlaWriteFormatsGolden, VlaWriteAppearanceGolden, VlaWriteLooksGolden,
' VlaWriteRulesGolden, VlaWriteRulesWrittenGolden, VlaLintCheck,
' VlaDotCount, VlaCorpusFamilyOk, FindDevFile, TryTranspile and
' TryEnglish.
' TestCellCallerRule, dispatched after TestSec8Provenance, holds the
' guard's rule, VLA_Provenance.VlaCallerIsACell, over the type of each
' caller Excel can name, and that the guard passes this suite.
' U.35: TestUndoReach, dispatched after TestOwnSheets, holds which names a
' snapshot's own can hold, the stand-ins a longer one goes under and the
' sheet each stands for, the sheet a marker is of, and the scan of the two
' rows a sentence that works on a sheet or goes to one is translated to;
' TestSheetMacros holds that scan over the phrasebook's own translation,
' the sentence unread.
' U.34: TestOwnSheets, dispatched after TestUndoRoster, holds what Validate
' says of a row aimed at one of Frazaro's own sheets (VlaIdeSheetRefusal)
' and what Undo's scan no longer takes for a target; TestSheetMacros holds
' the same over the sheet sentences as the phrasebook translates them.
' G-TABS slice 1: TestUndoRoster's scan pins read a translation too
' (VlaIdeScanTargets' second argument): the name a rename gives and a named
' copy's name come from the helper row the sentence translates into, a
' macro's definition is not read, and with no translation the scan is as it
' was. TestSheetMacros holds sheet-count to the runtime's VlaSheetCount
' and, each sheet sentence translated by the phrasebook itself, Undo's scan
' of the sentence with its translation, the vocabulary's own macros in it.
' SEC.24: TestSheetMacros holds open-workbook to the runtime's
' VlaOpenWorkbook, where it compiled to Excel's own Workbooks.Open.
' SEC.26: TestSec26ValueAsWritten holds VLA_Runtime.VlaValueAsWritten over
' lists, SEC.4's rule where it never reached: each text of a list that
' begins as a formula does marked, the others and the list's shape kept.
' TestInterpreterCsvInjectionGuard's pins of a single value hold the same
' function, where they held VLA_Interpreter.NeutralizeFormulaInjection.
' SEC.25: TestSec25ReportNames holds VLA_IDE.VlaIdeApprovalLine, a recorded
' phrasebook decision as a report shows it: the file's name alone in the
' report copied out, its whole path on this device's own screen.
' SEC.21: TestSec21LogKept holds VLA_IDE.VlaIdeLogKept, what the feedback
' log may keep: an ordinary sentence and its message word for word, a
' placeholder for each where either names a secret.
' P-PRELUDE, its second slice, the definitions kept: three pins. A compile that
' takes the prelude's definitions from the cache says what a compile reading the
' prelude says, through the three entry points, a refusal's words and line
' among it (TestPreludeCacheAgrees, by VLA.mPreludeCacheOff); the cache is built
' once a text, again for another, and never for a prelude holding a form other
' than a definition (TestPreludeBuiltOnce, by VlaPreludeBuilds and the override,
' cleared on every way out); and no compile changes a record the cache shares
' (TestPreludeNeverChanged, last in the list, by VlaPreludeCachePrint).
' PreludeRun is their one compile, the switch off again on every way out.
' P-PRELUDE, its first slice, the instrument: Report hands each pin's name to
' VLA_DevRig.VlaProfilePin before its line prints and says when the line has
' printed (VlaProfilePinShown), and the three scale blocks say where the scale
' leg begins and ends (VlaProfileScale), all behind VLA.mProfileOn alone. The
' dispatch list is unchanged; no pin is added.
' VLA.11, its third slice: TestFormulaNames - the formula, 25 pins: a free word
' refused, on a sheet, a let's name used before it binds, a word outside its
' lambda, a function handed in by its name and a word a macro's formula writes,
' the form's first free word named, and a define's word in its own form keeping
' its refusal; a ref, a lambda's and a let's names, a head, funcall's function
' by name, an array constant, references, truth values, numerals and texts
' passing; a lambda's parameter or a let's name spelled as a define's word, a
' parameter's or self refused, a define's word elsewhere in a formula and a
' lambda outside one reading as they did. Wired after TestHeads. One pin moved:
' TestSelfForms' lambda's parameter named self, refused now as a formula's name
' taken, before the walk reads its body. And seven written over ref after the
' owner's first pass, their wanted strings the same: TestFormulaSyntax's four
' and TestFormulaFuncall's three each wrote a bare name in a formula-expand, a
' free word now; their twins in formula_syntax.rs hold the writer alone.
'
' VLA.11, its second slice: TestHeads - the heads, 29 pins: a parameter, a
' rest, a function's parameter, a loop's name and a let-expand's name at a
' list's head refused where each binds, in a loop's body too, the kit's old
' trap's text whole; a quote's datum data, a parameter's word, a piece's and a
' loop's name read at a head there and a function's argument there data, a
' function's body, a call handed in and an unquote under a quasiquote's quote
' keeping the rule (six pins of the owner's first pass, where pl5 failed); a
' parameter unquoted at a head, a piece handed
' on under its own word and a nested signature's name each reading; call-expand
' over a function, a macro and a primitive, the prelude's quote-filter over
' null?, a tail call through it past the depth, a define's word its callee,
' its four refusals; and dotimes' binding. Wired after TestHygiene. Seven pins
' moved with the meanings: a macro calling itself by its own piece reads, a
' piece's word at a head is the form it spells, and a parameter named self
' binds in its own bind-expand; a parameter at the head of the piece it hands
' on, a rest at the operator and a macro's parameter at a function's head are
' refused; and a function handed to a function is called by call-expand.
'
' VLA.11: TestHygiene - hygiene by design, its first slice, the definitions,
' 28 pins: a macro defined twice refused, by its fold with the first one's
' line named, the prelude's own with none, one used before its one definition
' standing; a parameter binding the forms after its own and read as a value;
' a door's value in its place, by the word's fold, a list for a list; a door's
' value of another kind, one no parameter declares, one for a define, a word
' given twice and a form of another shape, each refused by name; the door's
' values forgotten after it; one pass holding none; a parameter's refusals
' naming it, a define's as they were; and the word reserved. HygieneGiven its
' helper, the door given and forgotten on every way out. Wired after
' TestFunctions. And ExpandReportFor, the expand golden's writer, gives a
' case's ";door " lines to VlaSetParameters before the case and forgets them
' after it.
'
' VLA.8: TestFunctions - functions at expand time and let-expand, 65 pins: a
' call at the top, in a primitive's argument, in a template and as a helper's
' value where &expand reads it; a docstring, a constant, a rest, one defined
' after its caller; a value built as an expression walked again; a predicate
' as quote-if's test, a filter, a run of numbers, a map as a loop; a tail call
' looping to the last of the fuel and a cond's, a cond that waits; the fuel
' and the depth refused, the trail named, cut, past four calls and a vast value
' as dots; a function handed to a function and a parameter hiding one; self
' through a function to the walk's forms, and a primitive refusing it;
' let-expand's four readings and six refusals; a define's word and a call
' handed in read as values; every refusal of a definition; and the stepper
' showing a call and then its value. And the changed meaning of decision 5 in
' TestDefineForms: a primitive reads a define's word as its form. Wired after
' TestRawStrings. VlaFunctionDepthProbe measures the reference's stack for a
' function's nested calls at the form depth's limit, logging each depth before
' it is tried. Its second slice: TestListopsStdlib's twelve more, the
' prelude's list library over functions - a value reaching a primitive, a
' call handed in, the empty lists, a map and a fold over functions,
' quote-filter three ways, 3,000 elements in a tail call, a macro of a
' function's name refused, and (doc) and apropos reading a docstring; its
' arity pin a function's text.
'
' VLA.18: TestRawStrings - a raw string, #"..."#, 16 pins: the text as
' written, quotes and backslashes standing; two # for a text holding "#;
' the empty one; a word after one's close, and a # inside a word the
' word's; a paren and a semicolon inside one; the string its escaped twin
' is; a CRLF read as LF and a lone CR kept, where an escaped string keeps
' its CR; the line of a list after one of three lines; an unclosed one and
' a word of # refused by name at their lines, a close of too few # and of
' one too many, and a stray ) refused first; and Undo's roster reading a
' sheet's name written as one, counted at its place beside a quoted one.
' RawFirstForm, RawReadAll and RawReadRefused its helpers. Wired after
' TestFormTooDeep.
'
' VLA.17: TestFormulaFuncall - (funcall f a ...) in the formula syntax, 15
' pins: a name called by its name, a call, a LAMBDA and a funcall called
' where they are written, curried calls, no argument, an operand, a LET's
' name; and its refusals by id: no function, a number, a text, an operator,
' a sum, an array, a reference, and what IFERROR answers. Wired after TestFormulaSyntax.
'
' VLA.16: TestEachNames - an entry's parts named in a loop, 20 pins: each name
' bound to its part (cells by address and value, the rows car and cdr wrote;
' one name in a list; a part that is a list; the empty list; each-index's count
' beside the parts; a loop of names inside another; spliced as an element), and
' every refusal by its words: an entry too short, too long, an atom, a text; no
' names, a text or a list among them; two alike, the index among them, an
' expand-time name, the macro's parameter. Wired after TestSelfForms.
'
' KERNEL.58: a rules target of the kind held, what a rule of a kind the language does
' not compute says through the object model, in its row's words, which the writer's
' own workbook reads since it writes them.
' KERNEL.58: a rules target of the kind merge, Range.MergeArea, which the writer's
' own workbook reads since its merged ranges.
' KERNEL.58: VlaWriteRulesWrittenGolden, dev-only, the reference's reading of the
' writer's own workbook of rules, rules_written.xlsx, into
' rules_written_golden.txt, by VlaWriteRulesGolden's readers.
' KERNEL.58: VlaWriteRulesGolden, dev-only, the reference's reading of a
' conditional format: every target of rules.xlsx, rules_plain.xlsx and
' rules_x14.xlsx through Range.DisplayFormat, Range.Text and
' Range.FormatConditions, into rules_golden.txt. LooksRead takes an Object, so
' that a DisplayFormat reads as a Range does, in one spelling.
' KERNEL.58: VlaWriteAppearanceGolden and VlaWriteLooksGolden take and read
' a font's underline, strike and family in the record's words, where the looks
' golden said them after its " !": AppearanceFont sets them, by Font.Underline,
' Font.Strikethrough and Font.Name; AppearanceFontWords reads them back, a
' family where it is not the workbook's Normal style's and by its name alone,
' the object model saying no generic. No pin of the pure suite moves.
'
' VLA.10: TestSelfForms - the fill's own place as a word, 176 pins: a binding and its
' read, by the fold, where it stands as an expression and nowhere else; a verb binding
' its range's first cell and an expression macro over it; a reference moved as Excel's
' OFFSET moves it; the binding's extent, an inner hiding the outer, a sibling's and a
' set-aside form's, a define's form and a piece's default read at their use; a free
' word refused where it would be read and kept in a statement; the words that mean one
' thing and a parameter that hides one; a primitive over the word, and the ones that
' carry it as data; every refusal by its id or its whole text, in one order; the
' stepper's frames at a spent budget and one pass; VlaSelfDepth 0 after every refusal;
' and two 50-deep chains as siblings, in either order, and a recursive hand-off,
' LISTOPS-CONFLUENCE's three. Each expected value is the port's record of the pin's
' source. Wired after TestNamedPieces.
'
' VLA.9: TestNamedPieces - named pieces with defaults, 109 pins: a piece's
' value or its default, one call's pieces in two orders, a call's words and a
' declaration's folding; a default substituted under the parameters bound
' before it, a positional one, an earlier piece, a primitive reading one and a
' default leaning on a default, a macro expanding where the call does, a word
' reading the define the call sees and written above it, a default not read
' when its piece is given; the walks around a call, through on, a template, a
' quasiquote, a loop and a begin a macro made, the trampoline keeping its forms;
' the capture VLA.11 owns, refused by name or replaced as a parameter's is;
' every refusal of the definition and of the call in one order, by its id or its
' whole text; the line a call's refusal names, or none for a call a macro made;
' the record's doc and name read as before; one pass; and the rest's mark and
' the text-joining operator, two places that never meet. Each expected value
' is the port's record of the pin's source. Wired after TestAddressForms.
'
' VLA.15: TestAddressForms - a name where an address stands, 67 pins: list?
' true for every list, the empty one, a loop's results and a cdr's view
' among them, and false for a word, a text, a number and a define's word,
' read as data; a template telling a word from a pair, and a block's labels
' and words from words and pairs; the three marks on a cell, a range, a whole
' column or row, with no sheet, a quoted sheet and a twin, a mark written
' standing, each commuting with the others and with last either way round,
' and a fill citing a word anchored; first-cell-expand's first cell, a
' range's top-left written either way with the marks written on it, of a
' word, of a ref made of a word's two parts and of an anchored word, and
' count at a word writing the row count at addresses writes; the walk's two
' parts reading what a head writes; the trampoline keeping a begin's forms
' before the first cell; and every refusal by its words or its id. Wired
' after TestDefineForms.
'
' VLA.6: TestDefineForms - a name at expand time and a reference's twin, 69
' pins: a define binding the forms after its own and replaced only where the
' walk meets its word as an expression, never a head, a quote, a text or a
' primitive's argument; a macro's parameter shadowing it; a define naming
' another, before or after it; its form expanding where its word stands; a
' define a macro writes and labels and names a loop writes from one list;
' the stop rule by names writing Kairos's row, as its twin by addresses
' does; one pass leaving a define whole; every refusal by its words or its
' id; last's twins and refusals; sheet-expand and range-expand, a row at a
' name; the three reserved names; and the trampoline keeping a begin's
' forms before a quote, a formula and a primitive, found while scoping.
' Wired after TestEachForms.
'
' VLA.5: TestEachForms - the loop at expand time and assoc-expand, 49 pins:
' a loop standing alone one begin of its rows, its rows expanded, a
' template's loop, each-index from its start, a loop spliced as a list's
' element (a sum, inside formula-expand, a loop inside a loop), the list
' of its results where a value is read (a primitive's argument, another
' loop's list, unquote-splicing), every refusal by its words, the three
' reserved names, the trampoline keeping a begin's forms before an atom,
' and 2,500 rows in one loop, past the walker's 2,499; wired after
' TestListopsObjectModel. VlaMeasureEach, dev-only: the kit's cells walker
' over 2,000 entries against the loop over 2,000 and 10,000, timed.
'
' KERNEL.57: VlaWriteLooksGolden, dev-only, which opens
' scripts/reflect/looks.xlsx and looks_book.xlsx, frazaro-core's
' hand-made workbooks of a case a row, reads each case's targets through
' the object model in the record's spelling (a cell's look, a fill's theme
' color, a column's width, a row's height, a merge, a conditional format,
' the gridlines, a sheet's standard width and height), saves each as
' Excel's own beside it, and writes scripts/reflect/looks_golden.txt, the
' golden frazaro-core's package reader is held to.
'
' KERNEL.50: VlaWriteAppearanceGolden, dev-only, which has Excel set every
' case of scripts/appearance.txt, a format's fill, number format, wrap,
' font, alignment and border as the record spells them, on a cell of a
' workbook it adds, through the object model, and read it back; saves that
' workbook as scripts/appearance_saved.xlsx, Excel's own styles part; reads
' back each cell of scripts/appearance_written.xlsx, the same cases as
' frazaro-core's writer writes them; and writes
' scripts/appearance_golden.txt, the golden vla-lang's appearance and
' frazaro-core's writer are held to.
'
' KERNEL.8, SLICE F: TestFormulaSyntax writes an array constant, a row and
' rows, `{1,2}` and `{1,"a";TRUE,#N/A}`, where it held one refused,
' refuses one whose rows differ in length, and writes `:` between two
' expressions, `A1:INDEX(A:A,5)`, as vla-lang's formula_syntax does.
'
' KERNEL.47: VlaWriteFormatsGolden, dev-only, which has Excel draw every
' case of scripts/formats.txt, a number format's code and the values it
' draws, in a workbook it adds and closes unsaved, and writes
' scripts/formats_golden.txt, the golden vla-lang's number formats are
' held to: each code as Range.NumberFormat reads it back, or Excel's
' refusal, and each value's Range.Text.
'
' VLA.4: TestFormulaSyntax - the formula syntax at expand time
' (formula-expand), its canonical spelling, a macro inside the expression
' firing first, a template's parameters filled in inside it, each of its
' refusals by id (ExpandRefusalId, new), and the walk outside every
' formula-expand again after a refusal; wired after TestListopsObjectModel.
' TestHeadTableFormulaDeclared - F.7's test: no row of the head table is
' undeclared in a formula, the formula syntax refuses every refused head,
' EmitFormula refuses (new x), and type and xor stay Excel's; wired after
' TestHeadTableExportOnly. TestHeadTable's count pins move to 66, the
' table having gained for-each-row's row.
'
' VLA.3: TestListopsObjectModel - the expand-time object model's ten
' primitives, each alone and inside a macro (both recognition sites), each
' refusal and each reserved name, wired after TestListopsExpand; and
' VlaWriteExpandGolden, dev-only, which writes scripts/expand_golden.txt
' from scripts/expand.txt, the golden vla-lang's expander is held to.
'
' VLA.1: TestFormTooDeep - four pins: 64 nested lists read and a 65th is
' refused by name (vla-form-too-deep, naming line 1); a macro nesting a call
' to exactly 64 expands, and one nesting it to 65 is refused by the
' expander's walk though its text is 56 deep.
'
' U.32: TestUndoRoster - the roster's snapshot kind, tag and sweep, the
' record's parse (VlaIdeRosterParse) and each way it refuses, the plan
' (VlaIdeRosterPlan: shown, lifted, moved, dropped, hidden, activated,
' missing, and nothing when nothing differs), the spelling a restored
' copy takes (VlaIdeRosterSpelling), the dialog's words
' (VlaIdeRosterWords, and the stopped Run's message carrying them), the
' refusal of an unreadable record, and the helper rows the snapshot's scan
' now reads (VlaIdeScanTargets). TestSheetHelperNames pins the roster's
' prefix as Frazaro's own.
' KERNEL.2: TestDistroManifest - the distro manifest as the add-in builder
' reads it (VLA_Build.bas, one directive a line): the chain in load order
' with its paths collapsed, the add-in's file name, a line's quoted strings
' with their escapes, and the refusals by id through the recorder; nine
' pins, dispatched after TestSheetMacros.
' L-SHEET-HELPERS: TestSheetHelperNames pins VlaIsFrazaroSheetName, the
' runtime's pure copy of the IDE's own-sheet rule; TestSheetMacros expands
' each sheet macro of english.vla through the emitter from a raw row and
' pins the helper call it compiles to (delete-sheet's is VlaDeleteSheet now).
' SEC.15: TestFormulaEgress - the formula sink's scan (VlaFormulaEgress,
' VLA_Runtime.bas) as a proof table: every case of scripts/egress.txt with
' the record VlaWriteEgressGolden writes for it, generated from the fixture
' and the golden together; then the empty text, the name's spelling, a DDE
' link, and the call the emitter now writes for (set! (. obj formula) v).
' VlaWriteEgressGolden writes the egress golden, scripts/egress_golden.txt,
' which the core's egress.rs is held to by its own test and
' tools/check_egress_golden.ps1 holds in shape. Dev-only, like
' VlaWriteTokenGolden: git diff is the witness.
' AXM.7: TestFormulaRefs - the formula-reference reader's proof table:
' every case of scripts/refers.txt with the reading VlaWriteRefersGolden
' writes for it, so the pure suite holds VLA_Refers without the file; then
' the sheet quoting rule, the home cell's parse, a record's fields and a
' name past ASCII. The owner's pass of 2026-10-04 moved one pin: a period
' does not quote a sheet name (Excel writes Q1.Data!A1), so the dot case
' and its pin now say so. VlaWriteRefersGolden writes the refers golden,
' scripts/refers_golden.txt, from the cases in scripts/refers.txt (each
' the cell holding the formula, then the formula): one record per
' reference - its kind, the token as written, the second field of its
' refers row - or NONE, then the formula in R1C1 relative to the cell;
' the core's refers.rs (PORT.8, slice 8b) is held to it by its own test.
' Dev-only, like VlaWriteTokenGolden: git diff is the witness. Not in
' VlaSelfTest's list (no disk I/O there).
' PORT.6 (slice 6f): VlaWriteRefusalGolden writes the refusal golden,
' scripts/refusals_golden.txt, from the cases in scripts/refusals.txt: each
' case's refusal from the reference (its id, line and text), or TRANSLATED or
' LOADED where the reference does not refuse; the core's refusals.rs is held
' to it by its own test. Dev-only, like VlaWriteTokenGolden: git diff is the
' witness. Not in VlaSelfTest's list (no disk I/O there).
' F.18 (two latent bugs the refusal golden found): VlaSelfTest dispatches
' VLA_Tests_Grammar's TestF18 after TestF4NoiseWordBeforeSlot.
' U.31: TestU31ReservedWords - the seven reserved words IsReservedName
' lacked (return, gosub, global, scale, circle, decimal, longlong) are
' refused as names, and a hyphenated name that begins with one still works;
' CheckReservedRefused takes the item id it reports under.
' PORT.6 step 0 (the goldens without markers, 2026-10-02): VlaWriteGoldens
' writes EnglishToVla's text under the stamp alone, so instructions_golden.vla
' is the treaty's translate oracle as written and the .vba is what Compile
' makes; F.9's InsertSectionMarkers, EnglishParagraphs, their helpers and
' TestSectionMarkers (8 pins) are gone with the markers.
' PORT.6 (slice 6b): VlaWriteTokenGolden writes the token golden,
' scripts/tokenize_golden.txt, from the programs in scripts/tokenize.txt
' through EnglishTokenReport (VLA_SentenceEngine.bas); the core's tokenizer
' is held to it by its own test. Dev-only, like VlaWriteGoldens: git diff is
' the witness. Not in VlaSelfTest's list (no disk I/O there).
' F.7 (the two latent bugs): VlaSelfTest dispatches VLA_Tests_Grammar's
' TestF7 after TestL14.
' LE.11: TestEnglishCore's phrase-row pins read each row's category (the
' rows have no header rows now), and VlaSelfTest dispatches
' VLA_Tests_Grammar's TestLe11PhraseCategories after TestLx14Spanish.
' LX.14 (call 2): VlaSelfTest dispatches VLA_Tests_Grammar's TestLx14Masking
' after TestU30EngineCallNames - a program's own "To <word> of ...:" masking
' a phrasebook's one-word head, with a note for Check.
' LX.14 (slice 2): and TestLx14Phrases after it - function phrases in the
' value grammar and the load's audit of them.
' LX.14 (slice 3): and TestLx14Spanish - espanol.vla's own phrases.
'
' U.30: TestU30EngineCallNames, dispatched after TestGFormulaNamedFigures -
' a name the code Frazaro writes calls by name refused wherever a name is
' made, each by id, word and line; what stays sayable; the reserved list's
' new members; and the six built-ins the interpreter now answers.
'
' GFORMULA.4: VlaSelfTest dispatches VLA_Tests_Grammar's
' TestGFormulaNamedFigures after TestU29StatusBarBack - three pins holding
' G-FORMULA slice 4's median of a remembered range to rules over a name, so
' a program's own "To median of ...:" keeps its meaning.
'
' U.29: TestU29StatusBarBack, dispatched after TestU26CellText - three pins
' on VLA_IDE.VlaIdeStatusBarBack, what a Run hands the status bar back as:
' the text FALSE (how an idle bar reads back) in either spelling gives the
' bar back to Excel, and other words are shown again.
'
' METAPROOF.1: TestMessageRecorder, dispatched after TestMessageSeam -
' three pins on VLA_Messages' new memory of the last refusal it raised (its
' id and its finished words), which the DATALOG proof corpus
' (scripts/proofs/datalog.vla, run by VLA_Tests_Query's TestDatalogProofs)
' uses to name a refusal by id: remembered by id, with the very words
' raised, and forgotten on clearing. Its comment says why the two failing
' raises are held by construction and not pinned.
'
' AS7.1: VlaSelfTestLastResult - a Public accessor exposing this
' module's own Private mPass/mFail/mFailedNames to VlaSelfTests
' (VLA_Tests_Host.bas), which cannot read them directly (cross-module
' Private). Read immediately after VlaSelfTest() returns - a snapshot
' of that one call, not live. Built so VlaSelfTests' own combined
' summary can print full counts and failure text for BOTH halves
' together at the very end (previously: pure's own failure list only
' ever appeared once, at VlaSelfTest's own tail, long since scrolled
' past the Immediate pane's buffer by the time the combined verdict
' line printed) - the owner's own request, prompted while scoping AS.7.
' COND.0: TestCond - pins the tenth engine primitive (VLA.bas's own
' COND.0, VLA_CORE_VERSION) - expand-time folding with the untaken
' branch never touched, the standalone compound-test case that broke
' the original naive defmacro attempt, runtime deferral into a native
' If/Else, a later folded-true clause hoisted into else rather than
' re-wrapped, the no-match-no-else no-op, a misplaced else, a malformed
' clause, reserved-name refusal, and nesting inside an ordinary
' defmacro. Wired into VlaSelfTest right after TestListopsExpand.
' LISTOPSEXPAND.0: TestListopsExpand - pins the seven new expand-time
' arithmetic/comparison primitives (VLA.bas's own LISTOPSEXPAND.0,
' VLA_CORE_VERSION) - arity, the strict non-numeric-operand gate,
' IsNumericLiteralText's own narrower scope vs. VBA's IsNumeric (a
' thousands-separator literal explicitly rejected), reserved-name
' refusal, and both recognition sites (standalone and nested inside a
' defmacro). Wired into VlaSelfTest right after TestListops.
' G6.0: TestArrayPrimitive - pins the new `array` runtime primitive
' (VLA.bas's EmitExpr, VLA_Interpreter.bas's EvalExpr) directly against
' both backends, structurally on the interpreter side (CStr on a VBA
' array raises Type mismatch, so CheckV can't be used there). TestG6
' itself (list-valued slots, the grammar-tier half) lives in
' VLA_Tests_Grammar.bas, dispatched right after TestG11r.
' TABLESPECSCALE.0: TestListopsBudget/TestListopsDepthSafety/
' TestTablespecDepthSafety extended with 2000/5500-row cases to prove
' TABLESPEC-SCALE's ExpandMacros trampoline (VLA.bas) at genuinely large
' scale - 250/900-row cases that used to fail past the old depth>200
' ceiling now expand cleanly; new 5500-row cases prove the trampoline's
' own new, purely-logical 5000 chainLen cap still fires loudly. New
' mRunScaleTests flag (off by default) and VlaSelfTestScale wrapper gate
' the cdr/ListTail- and GetMacro-registry-cost cases out of the ordinary
' VlaSelfTest run - a separate, pre-existing O(n^2) wall-clock cost the
' trampoline doesn't touch (it only removes VBA-stack cost), confirmed
' live at several minutes for a 5500-row walk. Run VlaSelfTestScale
' instead of VlaSelfTest when a change touches ExpandMacros/cdr/
' ListTail/GetMacro/tablespec's own walk and needs re-proving at scale.
' IN2.7: TestInterpreterOperators - pure pins for VLA_Interpreter.bas's
' own new EvalOpChain (18 operators AS.8's coverage scan found had no
' interpreter case at all - see VLA_Interpreter.bas's own IN2.7 header
' note for the fold-vs-chaining semantics this pins). Dispatched right
' after TestInterpreterExcelConstants.
' IN2.6: TestInterpreterExcelConstants - pure pins for
' VLA_Interpreter.bas's own new ResolveExcelConstant (one representative
' name per enum family the live corpus measured, plus a case-fold check
' and an ordinary-variable regression check). Dispatched right after
' TestInterpreterDynamicHead.
' IN2.3: TestInterpreterControlFlow - pure pins for IN.2's for-each/
' do-until/select/exit-for/exit-do (VLA_Interpreter.bas's own IN2.3
' header note has the full reasoning for what shipped and what was
' deliberately left out). do-until basic, exit-do fired from inside a
' nested if (proving mLoopBreak propagates through ExecBody/ExecIf,
' not just a loop's own direct child), select matching a multi-value
' case, select falling to case-else. Dispatched right after
' TestInterpreterDynamicHead.
' GROWLOOP.0: dispatch TestGRowLoop (VLA_Tests_Grammar.bas) right after
' TestG8 - G-ROWLOOP's step clause on the existing "Count" loop.
' IN2.0: TestInterpreterDynamicHead - pins IN.2's bounded-builtin tier
' (len/trim/ucase/left/round/instr - real VBA global functions with no
' object receiver) and its VLA_Runtime-helper fallback tier (vlacolor,
' via Application.Run against the module by name) plus obj-set! to a
' plain variable. None of these touch worksheet/range state, so this
' pin stays in the pure suite - VLA_Interpreter.bas's own IN2.0 header
' note has the full four-tier design. msgbox/inputbox are deliberately
' NOT exercised here (a modal mid-VlaSelfTest would hang the run
' untrappably - see TryEvalBuiltin's own note); the object-place/
' dot-dispatch/computed-set! tiers need a real worksheet and are
' pinned in VLA_Tests_Host.bas's TestInterpreterObjectDispatch instead.
' IN3_5.1: VlaGoldens - a convenience wrapper (owner request, same
' spirit as VLA_Tests_Host.bas's VlaSelfTests) that runs VlaWriteGoldens
' then VlaWriteInterpreterGoldens in one call. Both writers still run
' (and print) even if one fails, so a broken golden never hides the
' other's result.
' IN3_5.0: VlaWriteInterpreterGoldens - the interpreter's own
' VlaWriteGoldens (IN.3.5), scoped to what VLA_Interpreter.bas can run
' today (the walking skeleton's own demo program via the new
' VLA_Interpreter.VlaSkeletonDemoVla, not instructions.txt - IN.2 is what
' widens the corpus this can cover). Writes scripts/interpreter_golden.txt,
' same "commit deliberately, empty git diff is the pass" discipline as
' the emitter's own goldens. New pin TestInterpreterEffectLog, dispatched
' right after TestInterpreterSkeleton, proves the log's content on a
' small hand-built program independent of the demo/golden.
' N1.0: TestHelpers - VlaCheckSheetName / VlaCheckRangeName pins
' (accepts an ordinary name, rejects empty/forbidden-char/too-long/
' reserved-word for sheets, rejects hyphen/cell-shaped/leading-digit
' for range names, and checks the hyphen refusal's message actually
' offers "demo_table" as the fix).
' G8.0: dispatch TestG8 (VLA_Tests_Grammar.bas) right after TestG7 -
' number words and ordinals.
' G7.0: dispatch TestG7 (VLA_Tests_Grammar.bas) right after TestG11r -
' slot defaults, {n:expr=1}.
' G11r.0: dispatch TestG11r (VLA_Tests_Grammar.bas) right after TestG11 -
' the template-face remainder (wrap-text/unwrap-text, hide-row/unhide-row,
' hide-column/unhide-column, format-as-currency/percent/date) G11 itself
' left as an open remainder.
' IN5.0: TestHeadTableExportOnly - pins IN.5's adjudicated export-only
' set (raw, deflambda, lambda) by exact symbol list, and the nine rows
' corrected from the draft's True (sub/function/type/enum/public/
' private/include/at-line/doc) by name, not just by count. Dispatched
' right after TestHeadTable.
' F5.0: TestContextPushPop + TestContextUnderflow - VLA.bas's new
' VlaPushContext/VlaPopContext (F.5) round-trip real compile state
' (observed through VlaMacroDoc, not just the depth counter) and the
' underflow guard raises instead of silently no-opping. Both dispatched
' from VlaSelfTest, registered at the end of the list.
' IN1.0: TestHeadTable - sanity checks on the new VLA_HeadTable catalog
' (IN.1). Not behavior pins; VLA.bas's emitter is unchanged.
' LX6.0: TestNonAsciiIdentifiers - an accented sub name transliterates
' and emits correctly; an entirely unmappable name (a different script)
' refuses in words instead of reaching generated VBA source untouched.
' F1.0: VlaDotCount + TestDotCount - the published scoreboard for
' english.vla's dot count, pinned at 0.
' F1.1: TestMacroCallKeepsSourceTag, reverted in F1.3 - it pinned a
' VLA.bas change (tagging a macro call's single-statement expansion)
' that broke two pre-existing pins asserting the opposite, deliberate
' behavior. See VLA_CORE_VERSION's F1.1/F1.2 notes for the full account.
' F1.2: VlaSelfTest now collects every FAIL's name+detail (mFailedNames)
' and reprints them as a block after the summary line, so a failure
' near the top of the suite survives the Immediate Window's finite
' scrollback instead of scrolling off before the run finishes. Kept -
' unaffected by F1.3's revert, and how the two broken pins below were
' found in the first place.
' F1.3: TestMacroCallKeepsSourceTag removed - it pinned incorrect
' behavior (see F1.1 above). Nothing replaces it; the two pre-existing
' pins it should have been checked against already cover this.
' F1.4: F.1's residual closed - the seven application.worksheetfunction.*
' calls (sum/average/max/min/vlookup/sumif/countif) left out of the F1.0
' pass are now named macros too. VlaDotCount extended to also count
' "application.worksheetfunction." outside a macro: line, so this
' category is guarded the same way "(. " already is; the pinned count
' stays 0, now over both categories.
' IO6.0: TestIdeNaming's two module-name pins updated for the
' generated-module rename (EN_Sheet/EN_<tag> -> Frazaro_EN_Sheet/
' Frazaro_EN_<tag>) - a declared contract change, not a surprise diff.
' IN0.5: TestInterpreterSkeleton - one deterministic pin for the new
' walking-skeleton interpreter (VLA_Interpreter.bas), exercising all
' ten forms it supports in a single hand-written VLA snippet.
' LX4.0: TestHeadTable extended with VlaHeadTableRow's alias-scan path;
' TestHeadAlias (new) proves the actual chokepoint at the emitter -
' VlaTranspile of set!/if/debug-print and their new aliases
' (fijar!/si/depurar) emit byte-identical VBA.
' F9.0: VlaWriteGoldens now splices stable section markers into both
' goldens (InsertSectionMarkers, EnglishParagraphs and small helpers) -
' one (raw "' ---- instructions.txt:N label ----") line per blank-line-
' delimited paragraph, so a diff's surrounding context names the
' section instead of a bare vla:N tag. TestSectionMarkers (new) pins
' the boundary detection and escaping directly, on a hand-built
' sample, not the real corpus - this test's expectations do not drift
' when a corpus sentence is added or reworded.
' F8.0: this file crossed 4,945 lines - REBUILD.md R4's measured
' trigger for this exact split (F.8). The grammar/phrasebook feature
' pins (the G*/L*/V*/PL* series plus TestAlonzoLib, ~2,500 lines, the
' largest and fastest-growing concern in the file) moved to a new
' module, VLA_Tests_Grammar.bas. VlaSelfTest's dispatch list is
' unchanged - VBA calls a Public Sub in another standard module by
' bare name, no qualification needed - but every moved sub changed
' Private->Public (VBA cannot call a Private Sub across modules), and
' twelve shared assertion/report helpers below (Report, CheckFrags,
' CheckV, Norm, AssertVla, AssertEnglish, TryTranspile, TryEnglish,
' AssertErrLine, AssertClaim, AssertClaimRefusal, CountOcc) plus
' FindDevFile changed Private->Public for the same reason, since the
' new module calls them. Nothing else moved or changed; this pass is
' a pure file split, verified by an unchanged VlaSelfTest pass/fail
' count and an empty golden diff.
' F11.0: split again, this time by what a test NEEDS rather than by
' concern - F.11, "promoted to first on Theory-of-Constraints grounds"
' (the roadmap's own words: a human at a Windows box is the velocity
' ceiling and the bus factor). Everything needing a live workbook
' moved to a new module, VLA_Tests_Host.bas: VerifyReport (whole
' function, unchanged in behavior); TestRuntimeModule + DevModuleText
' (whole subs - VBProject/CodeModule reads); and two extracted
' fragments that used to be the host-dependent TAIL of an otherwise-
' pure test - TestHelpers lost its scratch-sheet section (kept its
' VlaColor/VlaDict-family assertions, which need no host), and
' TestRuntimeTrace lost its workbook-Name-persistence section (kept
' its in-memory VlaTrace/VlaTraceStep/VlaTraceReport assertions).
' VlaSelfTest's dispatch list dropped TestRuntimeModule; TestHelpers
' and TestRuntimeTrace stayed on it under their original names, now
' pure. The new module gets its own dispatcher (VlaSelfTestHost) and
' its own local Report/CheckV (R7 - a real architectural boundary,
' not a size-only split, so counters do not cross it). Nothing pure
' changed behavior; verified by an unchanged VlaSelfTest pass/fail
' count and an empty golden diff, same as F8.0.
' AS6.0: SD-6 ("the corpus family is a fixture... already in force")
' turned out to hold for none of the three files under a genuine
' absence. english.vla's absence crashed VlaSelfTest mid-run
' (TestDotCount's bare VlaDotCount call, unguarded); alonzo.vla's
' absence ALSO crashed it (TestAlonzoLib, VLA_Tests_Grammar.bas -
' its FindDevFile call was equally bare; the Dir$ recheck right
' after it was dead code, since FindDevFile raises on a miss and
' never returns "" - caught only by this pass's adversarial
' verification, not by the first read of that Sub, which is why the
' first draft of this note wrongly called it "already fine"); and
' instructions.txt was never checked by VlaSelfTest at all - only by the
' separately-invoked VlaWriteGoldens. Both bare calls now capture
' Err.Description under Resume Next and report FAIL instead of
' dying, same hazard class as L2.1/L2.2. New: VlaCorpusFamilyOk (one
' function, checks all three via FindDevFile, names every missing
' file) and TestCorpusFamily (dispatched FIRST, so a missing corpus
' file is named immediately instead of surfacing as an unrelated
' failure - or a crash - further down the run).

' =====================================================================
'  VLA_Tests - the developer rig's proof half: the harness (assertion
'  and report primitives), the goldens machinery, and the pure
'  core-mechanics pins (emitter, loader, IDE naming, head table,
'  interpreter skeleton, section markers) - nothing here touches a
'  live workbook. The grammar/phrasebook feature pins live in the
'  sibling module VLA_Tests_Grammar.bas (F.8), also pure. Everything
'  needing a live Excel - VerifyReport, TestRuntimeModule, and the
'  host-dependent tails TestHelpers and TestRuntimeTrace used to
'  carry - lives in VLA_Tests_Host.bas (F.11). All three are dev-only:
'  NOT shipped in the add-in build.
'
'  VlaSelfTest    golden tests for the transpiler (which previously
'                 had NO direct tests), tokenizer regressions through
'                 EnglishToVla, loader behavior (two-line gathering,
'                 failing tests must fail loads), and pure helper
'                 units (VlaColor's BGR swap, the VlaDict family).
'                 Prints PASS/FAIL per test to the Immediate window.
'                 Dispatches into VLA_Tests_Grammar's pins too - a
'                 Public Sub in another standard module is callable
'                 by bare name, so the single dispatch list here still
'                 covers both modules' tests. Needs nothing but VBA
'                 itself - no live workbook state, so it is the run
'                 every pass can iterate against without a Windows box
'                 (F.11).
'                 NOTE: resets the grammar - Reload vocab afterwards.
'                 NOTE: host-required tests are a separate run -
'                 VlaSelfTestHost, then VerifyReport after a Run - see
'                 VLA_Tests_Host.bas.
'
'  VlaWriteGoldens  S1: regenerates the whole-corpus golden files
'                 (instructions_golden.vla / instructions_golden.vba) beside
'                 instructions.txt. git diff on them is the total-pipeline
'                 witness - run in every verification loop.
'
'  VlaWriteInterpreterGoldens  IN.3.5: the interpreter's own version -
'                 regenerates scripts/interpreter_golden.txt, the
'                 walking skeleton's ordered runtime-effect record.
'
'  VlaGoldens     convenience: VlaWriteGoldens then
'                 VlaWriteInterpreterGoldens, one call.
'
'  LAYER:     Harness (dev-only; never ships - see REBUILD.md SS3
'             Layer 5)
'  MAY CALL:  VLA (transpiler), VLA_English (grammar engine),
'             VLA_Loader, VLA_HeadTable, VLA_Runtime, VLA_IDE,
'             VLA_Build, VLA_Interpreter, VLA_Console (CLI.3's pure
'             half only), VLA_Tests_Grammar (dispatch
'             only, from VlaSelfTest), VLA_DevRig (VlaTryBuild's family,
'             and P-PRELUDE's profile hooks, which record only under
'             VlaProfileAll) - none of these calls touches a
'             live workbook; VLA_Runtime's VlaColor/VlaDict family and
'             VLA_IDE's naming/scan helpers are pure functions
'  SHIPS:     nowhere. Dev-rig only, like VLA_DevRig.
'  PAYS INTO: F.8 (the concern split), F.11 (the pure/host split - this
'             is now the pure half, callable without a live workbook),
'             R4 (the 1,200-line budget REBUILD.md names - not yet
'             met; this is a first cut, not the full Layer-5
'             topology), every roadmap item these pins hold the
'             machinery for.
'  REASON:    see the F8.0 history note above.
' =====================================================================

Private mPass As Long
Private mFail As Long
Private mFailedNames As Collection
' TABLESPEC-SCALE / TABLESPECSCALE.0: off by default so an ordinary
' VlaSelfTest run stays fast during daily development. Gates the
' 2000/5500-row cdr-based scale cases in TestListopsDepthSafety/
' TestTablespecDepthSafety - NOT the trampoline fix's own stack-depth
' cost (that's O(1) per row now, cheap at any N tested), but a
' pre-existing, separate O(n^2) cost in cdr/ListTail (VLA.bas): every
' cdr call copies the ENTIRE remaining tail into a new Collection, so a
' full walk-rows/tablespec walk of length N does ~N^2/2 element copies
' regardless of the trampoline - invisible below ~1000 rows, several
' minutes at 5500, confirmed live. Fixing cdr itself is real, separate
' engine work (same family as the already-backlogged P-NTH, gated on
' P-PROF) - not something to do under time pressure here. Set True and
' call VlaSelfTest (or use VlaSelfTestScale below) only when a change
' actually touches ExpandMacros/cdr/ListTail/tablespec's own walk and
' needs re-proving at genuinely large scale.
Public mRunScaleTests As Boolean

Public Function VlaSelfTest() As Boolean
    VLA_Provenance.VlaClosedToCells "VlaSelfTest"
    mPass = 0
    mFail = 0
    Set mFailedNames = New Collection
    Debug.Print "===== VLA SELF-TEST ====="

    TestCorpusFamily
    TestEmitter
    TestTier1
    TestPreludeLibrary
    TestPreludeCacheAgrees
    TestPreludeBuiltOnce
    TestVlaExpand
    TestEnglishCore
    TestRawVlaRows
    TestExplainTrace
    TestLoader
    TestHelpers
    TestIdeNaming
    TestIdeImportRouting
    TestIdeTags
    TestBuildRibbon
    TestWhatChanged
    TestUninstallGuard
    TestAutoLoadRule
    TestUndoScan
    TestUndoSnapshotSafety
    TestUndoSnapshotNames
    TestUndoRoster
    TestOwnSheets
    TestUndoReach
    TestSheetContext
    TestUndoMadeMarks
    TestGoldens
    TestRuleUsage
    TestMessageSeam
    TestMessageRecorder
    TestRunStops
    TestSec8Provenance
    TestCellCallerRule
    TestOptimizeArgShape
    TestSec11Digest
    TestSec9PhrasebookPaths
    TestResolveCheck
    TestRuntimeTrace
    TestVlaTry
    TestPreludeGrowth
    TestTemplateLimits
    TestG1
    TestG2
    TestLE2
    TestG4
    TestG3
    TestL4
    TestVocabDiff
    TestMetaVocab
    TestVocabMacroProbe
    TestTableFamily
    TestAtRow
    TestGExpander
    TestRuleCoverage
    TestRawConsentDeviceScope
    TestRawConsentWorkbookScope
    TestRawConsentTextPathUngated
    TestPhrasebookPersistence
    TestPhrasebookReplayAddsNotReplaces
    TestSec9DeniedPhrasebookIsNotReplayed
    TestGenRow
    TestListopsBudget
    TestListopsConfluence
    TestQuasiquote
    TestListops
    TestListopsExpand
    TestListopsObjectModel
    TestEachForms
    TestDefineForms
    TestAddressForms
    TestNamedPieces
    TestSelfForms
    TestEachNames
    TestFormulaSyntax
    TestFormulaFuncall
    TestCond
    TestListopsDepthSafety
    TestFormTooDeep
    TestRawStrings
    TestFunctions
    TestHygiene
    TestHeads
    TestFormulaNames
    TestBoundWords
    TestRefuseExpand
    TestBinderAsBoundWord
    TestWordTest
    TestAntonymSweep
    TestListopsStdlib
    TestTablespecDepthSafety
    TestTablespec
    TestG5
    TestG10
    TestG11
    TestG11r
    TestG6
    TestG7
    TestG8
    TestGRowLoop
    TestV7
    TestV8
    TestL6
    TestEvalDisplay
    TestL16
    TestL7
    TestL17
    TestL11
    TestL11_1
    TestAproposPlus
    TestL8
    TestL82
    TestL12
    TestL15
    TestPL1
    TestPL2
    TestPL3
    TestPL4
    TestPL5
    TestPL6
    TestPL7
    TestL13
    TestG12
    TestL14
    TestF7
    TestL18
    TestAlonzoLib
    TestLx10NonEnglishFixture
    TestF4NoiseWordBeforeSlot
    TestF18
    TestF4CrossRuleShadow
    TestGPath
    TestHeadTable
    TestHeadTableExportOnly
    TestHeadTableFormulaDeclared
    TestHeadAlias
    TestNonAsciiIdentifiers
    TestDotCount
    TestInterpreterSkeleton
    TestInterpreterEffectLog
    TestInterpreterDynamicHead
    TestInterpreterCsvInjectionGuard
    TestSec26ValueAsWritten
    TestInterpreterExcelConstants
    TestInterpreterVbConstants
    TestNumberFormatCodes
    TestFilterCriteria
    TestTextOps
    TestTextValues
    TestInterpreterOperators
    TestInterpreterQuote
    TestArrayPrimitive
    TestLInterpolate
    TestInterpreterControlFlow
    TestInterpreterCallReturn
    TestInterpreterModuleScope
    TestInterpreterNewCollection
    TestInterpreterSec1DynamicMemberRefused
    TestInterpreterSetPlaceArguments
    TestInterpreterOnError
    TestContextPushPop
    TestContextUnderflow
    TestCo4VersionSemver
    TestF10Requires
    TestVlaLint
    TestU20LintFileBytes
    TestTer7EmptyProgram
    TestTer8EmptyForms
    TestCliHistory
    TestCliHistoryFile
    TestCliTranscript
    TestCliConsoleResults
    TestLx13CellShapedNames
    TestU26CellText
    TestSec21LogKept
    TestSec25ReportNames
    TestU29StatusBarBack
    TestGFormulaNamedFigures
    TestGActSeam
    TestControlReport
    TestCompare
    TestControlWithin
    TestU31ReservedWords
    TestU30EngineCallNames
    TestLx14Masking
    TestLx14Phrases
    TestLx14Spanish
    TestLe11PhraseCategories
    TestLe12NegatingWords
    TestLe12OwnNegatingWords
    TestLe12ApostropheInAWord
    TestLe12Seams
    TestFormulaRefs
    TestFormulaEgress
    TestSheetHelperNames
    TestSheetMacros
    TestDistroManifest
    TestPreludeNeverChanged     ' P-PRELUDE: last, after every expansion

    Debug.Print "===== SELF-TEST: " & mPass & " passed, " & mFail & " failed ====="
    If mFail > 0 Then
        Debug.Print "===== FAILED TESTS (" & mFailedNames.Count & ") ====="
        Dim fn As Variant
        For Each fn In mFailedNames
            Debug.Print "  FAIL  " & fn
        Next fn
        Debug.Print "===== (paste the block above into a bug report) ====="
    End If
    If mFail = 0 Then Debug.Print "(grammar was reset - Reload vocabulary before the next Run)"
    Debug.Print "(host-required tests are separate - VlaSelfTestHost, then VerifyReport after a Run)"
    Debug.Print "(QUERY AND LOGIC's DSL tests are separate too, and never run from here - TestDSLs)"
    VlaSelfTest = (mFail = 0)
End Function

' TABLESPEC-SCALE / TABLESPECSCALE.0: convenience wrapper, VlaSelfTests's
' own shape (VLA_Tests_Host.bas) - runs the full suite INCLUDING the
' 2000/5500-row cdr-based scale cases mRunScaleTests normally skips (see
' its own declaration above for why they're gated). Several minutes
' slower than a plain VlaSelfTest run; use only when a change actually
' touches ExpandMacros/cdr/ListTail/tablespec's own walk.
Public Function VlaSelfTestScale() As Boolean
    VLA_Provenance.VlaClosedToCells "VlaSelfTestScale"
    mRunScaleTests = True
    On Error GoTo cleanup
    VlaSelfTestScale = VlaSelfTest()
    mRunScaleTests = False
    Exit Function
cleanup:
    Dim n As Long, s As String, d As String
    n = Err.Number: s = Err.Source: d = Err.Description
    mRunScaleTests = False
    Err.Raise n, s, d
End Function

' ---------------------------------------------------------------------
'  AS.6: SD-6 says the corpus family is a fixture - absence of
'  instructions.txt / english.vla / alonzo.vla fails the suite - and
'  called that "already in force." Auditing every corpus-file touch in
'  the dispatch chain found it was NOT actually true for any of the
'  three: english.vla's absence crashed the suite (TestDotCount's
'  bare VlaDotCount call), alonzo.vla's absence ALSO crashed it
'  (TestAlonzoLib's FindDevFile call was equally bare - its Dir$
'  recheck right after was dead code, since FindDevFile raises on a
'  miss and never returns "" - both fixed alongside this test), and
'  instructions.txt was never checked by VlaSelfTest at all - only by the
'  separately-invoked VlaWriteGoldens. Dispatched first, so a missing
'  corpus file is named immediately instead of surfacing as an
'  unrelated-looking failure (or a crash) further down the run.
' ---------------------------------------------------------------------
Private Sub TestCorpusFamily()
    Dim detail As String
    Report "corpus: instructions.txt / english.vla / alonzo.vla are all present", _
           VlaCorpusFamilyOk(detail), "missing:" & detail
End Sub

' ---------------------------------------------------------------------
'  Emitter goldens: VLA -> VBA fragments (case-insensitive contains).
' ---------------------------------------------------------------------
Private Sub TestEmitter()
    AssertVla "dim", "(sub t () (dim x Long))", "Dim x As Long"
    AssertVla "assignment+operators", "(sub t () (set! x (+ 1 2)))", "x = (1 + 2)"
    AssertVla "obj-set!", "(sub t () (obj-set! r (range ""a1"")))", "Set r = range(""a1"")"
    AssertVla "dot chain property set", "(sub t () (set! (. (range ""a1"") font.bold) true))", _
              "range(""a1"").font.bold = True"
    AssertVla "keyword args", "(sub t () (. ws exportasfixedformat :type xltypepdf))", "type:=xltypepdf"
    AssertVla "hyphen names", "(sub t () (set! grand-total 5))", "grand_total = 5"
    AssertVla "if/else", "(sub t () (if (> x 1) (then (debug-print 1)) (else (debug-print 2))))", _
              "If (x > 1) Then", "Else", "End If"
    AssertVla "macro: when", "(sub t () (when (> x 1) (debug-print x)))", "If (x > 1) Then"
    AssertVla "macro: dotimes", "(sub t () (dotimes counter 3 (debug-print counter)))", _
              "For counter = 1 To 3"
    AssertVla "string literal", "(sub t () (debug-print ""hi""))", "Debug.Print ""hi"""
    AssertVla "top-level const", "(const pink ""#FF69B4"")", "Const pink = ""#FF69B4"""
    AssertVla "optional param default", "(sub t ((optional p Variant 1)) (debug-print p))", _
              "Optional p As Variant = 1"
    ' (function name (params) ReturnType body...) - params third,
    ' return type fourth; the original golden had them swapped and
    ' the emitter's own error corrected it. First self-test, 2026.
    AssertVla "function return", "(function f () Long (return 5))", "As Long", "f = 5", "Exit Function"
    AssertVla "for step", "(sub t () (for (k 9 2 -1) (debug-print k)))", "Step -1"
    ' B1: the (new ...) expression - present in the emitter but never
    ' pinned until lists made it a shipped path.
    AssertVla "new expression", "(sub t () (obj-set! c (new Collection)))", _
              "Set c = New Collection"
End Sub

' ---------------------------------------------------------------------
'  C2 Tier 1 goldens: visibility, arrays/ReDim, Type/Enum, and the
'  ' vla:N source map. Map pins use Norm's newline collapse the same
'  way C1's ordering pins do: "For k = 1 To 3 Debug.Print k ' vla:3"
'  pins that the macro-template line is clean AND the user's argument
'  kept its line, in one fragment.
' ---------------------------------------------------------------------
Private Sub TestTier1()
    AssertVla "tier1: private sub", _
              "(private (sub helper () (set! x 1)))", _
              "Private Sub helper"
    AssertVla "tier1: visibility on dim, const, function", _
              "(begin (private (dim counter-base Long)) (private (const k 5)) (public (function f () Long (return k))))", _
              "Private counter_base As Long", _
              "Private Const k = 5", _
              "Public Function f"
    AssertVla "tier1: array declarations", _
              "(sub t () (dim a (array Long 10)) (dim b (array Double (to 1 5))) (dim c (array)))", _
              "Dim a(10) As Long", _
              "Dim b(1 To 5) As Double", _
              "Dim c() As Variant"
    AssertVla "tier1: redim and redim preserve", _
              "(sub t () (dim a (array Long)) (redim a n) (redim preserve a (to 1 n) 4))", _
              "ReDim a(n)", _
              "ReDim Preserve a(1 To n, 4)"
    AssertVla "tier1: type definition", _
              "(type Point (x Double) (y Double) (tags (array String 3)))", _
              "Type Point", _
              "x As Double", _
              "tags(3) As String", _
              "End Type"
    AssertVla "tier1: private enum with values", _
              "(private (enum Color red (green 5) blue))", _
              "Private Enum Color", _
              "green = 5", _
              "End Enum"
    ' The source map: a statement is tagged with the line of its
    ' opening paren in the USER source (the prelude never maps).
    AssertVla "map: statements carry their vla line", _
              "(sub t ()" & vbCrLf & "(set! x 1)" & vbCrLf & "(set! y 2))", _
              "x = 1 ' vla:2", _
              "y = 2 ' vla:3"
    ' Through a macro: the template's For line is clean (no user line
    ' to name), the user's body statement keeps its own.
    AssertVla "map: macro args keep lines, templates stay clean", _
              "(sub t ()" & vbCrLf & "(dotimes k 3" & vbCrLf & "(debug-print k)))", _
              "For k = 1 To 3 Debug.Print k ' vla:3"

    ' V4: the three-layer join. (at-line N ...) is a zero-runtime
    ' annotation: everything emitted inside carries src:N beside its
    ' vla line. The first pin fixes the full dual-tag format AND both
    ' values ((set! x 1) opens on user line 3 of this source).
    AssertVla "map: at-line adds the source coordinate", _
              "(sub t ()" & vbCrLf & "(at-line 7" & vbCrLf & "(set! x 1)))", _
              "x = 1 ' vla:3 src:7"
    ' Several sibling forms share one wrapper (English's Try emits a
    ' train of forms from one sentence) - EACH must carry the tag.
    Dim vb As String
    vb = ""
    On Error Resume Next
    vb = VlaTranspile("(sub t () (at-line 3 (set! x 1) (set! y 2)))")
    On Error GoTo 0
    Report "map: at-line covers every sibling it wraps", CountOcc(vb, "src:3") = 2, _
           "wanted 2 x 'src:3', got " & CountOcc(vb, "src:3")
    ' Through (begin ...): begin only delegates and never tags itself,
    ' so the wrapper's dynamic extent is what carries the sentence
    ' line onto begin's inner statements - the vocabulary multi-step
    ' sentence path.
    vb = ""
    On Error Resume Next
    vb = VlaTranspile("(sub t () (at-line 4 (begin (set! x 1) (set! y 2))))")
    On Error GoTo 0
    Report "map: at-line reaches through begin", CountOcc(vb, "src:4") = 2, _
           "wanted 2 x 'src:4', got " & CountOcc(vb, "src:4")
    ' Nesting: an inner wrapper overrides within its own extent (block
    ' bodies re-wrap per sentence); the If opener keeps the outer line.
    AssertVla "map: an inner at-line overrides within its extent", _
              "(sub t ()" & vbCrLf & "(at-line 2" & vbCrLf & "(if x" & vbCrLf & _
              "(then" & vbCrLf & "(at-line 5" & vbCrLf & "(set! y 1))))))", _
              "If x Then ' vla:3 src:2", _
              "y = 1 ' vla:6 src:5"
    ' The extent ENDS with the wrapper: a following statement must not
    ' inherit the tag (exactly one src: in this whole module).
    vb = ""
    On Error Resume Next
    vb = VlaTranspile("(sub t () (at-line 2 (set! x 1)) (set! z 9))")
    On Error GoTo 0
    Report "map: at-line scope ends with its wrapper", CountOcc(vb, "src:") = 1, _
           "wanted exactly 1 'src:', got " & CountOcc(vb, "src:")
    ' The refusal exists (proven before pinning): a non-number where
    ' the line belongs is a loud emitter error, not a silent 0.
    Dim atErr As String
    atErr = ""
    On Error Resume Next
    vb = VlaTranspile("(sub t () (at-line banana (set! x 1)))")
    If Err.Number <> 0 Then atErr = Err.Description
    On Error GoTo 0
    Report "map: at-line refuses a non-number line", InStr(1, atErr, "line number", vbTextCompare) > 0, _
           "wanted a 'line number' refusal, got: " & Left$(atErr, 120)
End Sub

' Occurrences of a fragment in a text (used by the V4 map pins).
Public Function CountOcc(ByVal text As String, ByVal frag As String) As Long
    Dim i As Long, k As Long
    i = 1
    Do
        i = InStr(i, text, frag, vbTextCompare)
        If i = 0 Then Exit Do
        k = k + 1
        i = i + Len(frag)
    Loop
    CountOcc = k
End Function

' ---------------------------------------------------------------------
'  C1 prelude library goldens: the with- macros. Norm collapses
'  newlines to single spaces, so a fragment spanning two emitted lines
'  ("fastexit: Application.ScreenUpdating = True") pins ORDERING, not
'  just presence - the restore must sit after the label, the exit
'  before it. That trick is what makes soft pins strong enough here.
' ---------------------------------------------------------------------
Private Sub TestPreludeLibrary()
    ' with-fast-excel: both switches off, the trap armed at the
    ' caller-supplied label, the re-raise guard present.
    AssertVla "prelude: with-fast-excel arms and guards", _
              "(sub t () (with-fast-excel fastexit (set! (range ""a1"") 5)))", _
              "Application.ScreenUpdating = False", _
              "Application.Calculation = xlcalculationmanual", _
              "On Error GoTo fastexit", _
              "Call err.raise(err.number, err.source, err.description)", _
              "On Error GoTo 0"
    ' ...and the restore lands AFTER the label (ordering pin), so the
    ' error path cannot skip it.
    AssertVla "prelude: with-fast-excel restores after the label", _
              "(sub t () (with-fast-excel fastexit (set! (range ""a1"") 5)))", _
              "fastexit: Application.ScreenUpdating = True", _
              "Application.Calculation = xlcalculationautomatic"
    ' with-error-handler in a Sub: the classic tail idiom - Exit Sub
    ' immediately before the label (ordering pin), handler after it.
    AssertVla "prelude: with-error-handler (sub)", _
              "(sub t () (with-error-handler oops (debug-print err.description) (set! x 1)))", _
              "On Error GoTo oops", _
              "Exit Sub oops:", _
              "oops: Debug.Print Err.Description"
    ' ...and in a Function the same macro exits with Exit Function -
    ' the (return) polymorphism is the reason the macro uses it.
    AssertVla "prelude: with-error-handler (function)", _
              "(function f () Long (with-error-handler oops (return 0) (return (* x 2))))", _
              "On Error GoTo oops", _
              "Exit Function oops:"
    ' with-sheet: save the departure point into the caller-named
    ' temporary, activate the target, work, hand the prior sheet back.
    AssertVla "prelude: with-sheet saves and activates", _
              "(sub t () (with-sheet ""Data"" prev (set! (range ""a1"") 5)))", _
              "Dim prev As Object", _
              "Set prev = activesheet", _
              "Call worksheets(""Data"").activate", _
              "Call prev.activate"
    ' ...restore strictly after the body (ordering pin). Blessed at
    ' C2: the body statement is the USER'S form, so it now carries its
    ' source-map tag - the pin carries it too, and so double-pins the
    ' C2 rule that macro arguments keep their lines.
    AssertVla "prelude: with-sheet restores after the body", _
              "(sub t () (with-sheet ""Data"" prev (set! (range ""a1"") 5)))", _
              "range(""a1"") = 5 ' vla:1 Call prev.activate"
End Sub

' ---------------------------------------------------------------------
'  P-PRELUDE, its second slice: the prelude's definitions kept. A compile
'  that takes them from the cache says what a compile reading the prelude
'  as before says: the emitted text with its map tags, the forms, the
'  expansion, and a refusal's words and its line - a prelude macro's second
'  definition, a source macro defined twice on lines 2 and 3, a list left
'  open on line 1. Three entry points, nine sources, one pin.
' ---------------------------------------------------------------------
Private Sub TestPreludeCacheAgrees()
    Dim srcs As Variant
    srcs = Array( _
        "(sub t () (with-fast-excel fastexit (set! (range ""a1"") 5)))", _
        "(sub t () (with-sheet ""Data"" prev (set! (range ""a1"") 5)))", _
        "(sub t () (let-one x 5 (debug-print x)))", _
        "(let-one x 5 (debug-print x))", _
        "(defmacro (twice f) (begin f f))" & vbLf & "(sub t () (twice (debug-print 1)))", _
        "(defexpand (sq n) (*expand n n))" & vbLf & "(sub t () (set! x (sq 3)))", _
        "(defmacro (when c & body) 0)", _
        vbLf & "(defmacro (m) 1)" & vbLf & "(defmacro (m) 2)", _
        "(sub t ()" & vbLf & "(set! x 1)" & vbLf & "(set! y 2)")
    Dim i As Long, how As Long, n As Long
    Dim asRead As String, asCached As String, bad As String
    For i = LBound(srcs) To UBound(srcs)
        For how = 1 To 3
            asRead = PreludeRun(how, CStr(srcs(i)), True)
            asCached = PreludeRun(how, CStr(srcs(i)), False)
            n = n + 1
            If asRead <> asCached And Len(bad) = 0 Then
                bad = "compile " & i & "." & how & " of " & n & ", read: " & Left$(Norm(asRead), 150) & _
                      " / cached: " & Left$(Norm(asCached), 150)
            End If
        Next
    Next
    Report "p-prelude: a compile from the cache says what a compile reading the prelude says", _
           Len(bad) = 0, bad
End Sub

' The cache is built once a text: again for another (the override's), never
' for a prelude holding a form other than a definition, which every compile
' reads as before, and again for the file's text when the override is cleared.
' The override is cleared on every way out.
Private Sub TestPreludeBuiltOnce()
    Dim plainSource As String, probeSource As String, defsOnly As String, withBody As String
    plainSource = "(sub t () (set! x 1))"
    probeSource = "(sub t () (set! y (p-prelude-probe 2)))"
    defsOnly = "(defmacro (p-prelude-probe x) x)"
    withBody = defsOnly & vbCrLf & "(sub p-prelude-helper () (set! z 0))"
    Dim builtAt(1 To 8) As Long, agree As Boolean, detail As String
    On Error GoTo raised
    builtAt(1) = VLA.VlaPreludeBuilds()
    PreludeRun 1, plainSource, False                  ' the file's prelude
    builtAt(2) = VLA.VlaPreludeBuilds()
    PreludeRun 1, plainSource, False                  ' the same text: no build
    builtAt(3) = VLA.VlaPreludeBuilds()
    VLA.VlaSetPreludeOverride defsOnly
    PreludeRun 1, probeSource, False                  ' another text: a build
    builtAt(4) = VLA.VlaPreludeBuilds()
    PreludeRun 1, probeSource, False
    builtAt(5) = VLA.VlaPreludeBuilds()
    VLA.VlaSetPreludeOverride withBody                ' a body form: no tables kept
    agree = (PreludeRun(1, probeSource, True) = PreludeRun(1, probeSource, False))
    builtAt(6) = VLA.VlaPreludeBuilds()
    VLA.VlaClearPreludeOverride
    PreludeRun 1, plainSource, False                  ' the file's text again: a build
    builtAt(7) = VLA.VlaPreludeBuilds()
    PreludeRun 1, plainSource, False
    builtAt(8) = VLA.VlaPreludeBuilds()
    detail = "builds counted after each step " & builtAt(1) & " " & builtAt(2) & " " & builtAt(3) & " " & _
             builtAt(4) & " " & builtAt(5) & " " & builtAt(6) & " " & builtAt(7) & " " & builtAt(8) & _
             "; the body form's prelude read alike from either: " & agree
    GoTo judged
raised:
    detail = "raised " & Err.Number & ": " & Err.Description
    agree = False
judged:
    On Error GoTo 0
    VLA.VlaClearPreludeOverride
    Dim held As Boolean                               ' each step's builds, one at a time
    held = agree
    If builtAt(2) - builtAt(1) > 1 Then held = False  ' the file's: once at most
    If builtAt(3) <> builtAt(2) Then held = False     ' the same text: none
    If builtAt(4) - builtAt(3) <> 1 Then held = False ' another text: one
    If builtAt(5) <> builtAt(4) Then held = False
    If builtAt(6) <> builtAt(5) Then held = False     ' a body form: none
    If builtAt(7) - builtAt(6) <> 1 Then held = False ' the file's again: one
    If builtAt(8) <> builtAt(7) Then held = False
    Report "p-prelude: the cache is built once a text, again for another, and never for a prelude it keeps no tables of", _
           held, detail
End Sub

' No compile changes a record the cache shares: after every expansion of the
' suite, the cache's tables print as a build made now from the same text.
Private Sub TestPreludeNeverChanged()
    Dim cacheText As String, buildText As String, detail As String, i As Long
    PreludeRun 1, "(sub t () (set! x 1))", False      ' the file's prelude in the cache
    cacheText = VLA.VlaPreludeCachePrint(False)
    buildText = VLA.VlaPreludeCachePrint(True)
    If Len(cacheText) = 0 Then
        detail = "the cache holds no tables"
    ElseIf cacheText <> buildText Then
        For i = 1 To Len(cacheText)
            If Mid$(cacheText, i, 1) <> Mid$(buildText, i, 1) Then Exit For
        Next
        detail = "the cache and a build made now differ at character " & i & ": " & _
                 Mid$(cacheText, IIf(i > 60, i - 60, 1), 140) & " / " & Mid$(buildText, IIf(i > 60, i - 60, 1), 140)
    End If
    Report "p-prelude: no compile changed a record the cache shares", _
           Len(cacheText) > 0 And cacheText = buildText, detail
End Sub

' One compile of a source through an entry point, 1 VlaTranspile, 2
' VlaCompileToForms, 3 VlaExpandText to its fixpoint: read as before when
' asBefore, else from the cache; what it returned or what it raised, and the
' switch off again on every way out.
Private Function PreludeRun(ByVal how As Long, ByVal src As String, ByVal asBefore As Boolean) As String
    Dim fired As Long, forms As Collection, f As Variant, s As String
    VLA.mPreludeCacheOff = asBefore
    On Error GoTo raised
    Select Case how
        Case 1
            s = VLA.VlaTranspile(src)
        Case 2
            Set forms = VLA.VlaCompileToForms(src)
            For Each f In forms
                s = s & VLA.VlaWriteForm(f) & vbLf
            Next
        Case 3
            s = VLA.VlaExpandText(src, True, fired) & " (fired " & fired & ")"
    End Select
    VLA.mPreludeCacheOff = False
    PreludeRun = "returned: " & s
    Exit Function
raised:
    VLA.mPreludeCacheOff = False
    PreludeRun = "raised " & Err.Number & ": " & Err.Description
End Function

' ---------------------------------------------------------------------
'  L1 goldens: VlaExpand's programmatic half. ONE PASS shows the
'  template substitution untouched (nested macro calls survive as
'  calls); FIXPOINT shows what the emitter sees; firedCount reports
'  applications. Fragment checks ride Norm, so the pretty-printer's
'  line breaks never enter the contract - only the datums do.
' ---------------------------------------------------------------------
Private Sub TestVlaExpand()
    Dim t As String
    Dim fired As Long

    ' One pass: the template substitution, nothing more.
    t = VlaExpandText("(inc! x)", False, fired)
    CheckFrags "expand: one pass shows the template", t, Array("(set! x (+ x 1))")
    CheckV "expand: one pass fired count", fired, 1

    ' One pass stops at the outermost call: the inner macro survives
    ' spelled as a call - the defining contrast with fixpoint.
    t = VlaExpandText("(when (> x 1) (inc! x))", False, fired)
    CheckFrags "expand: one pass keeps inner macro calls", t, _
               Array("(if (> x 1) (then (inc! x)))")

    ' Fixpoint expands the nest fully and leaves no macro heads.
    t = VlaExpandText("(when (> x 1) (inc! x))", True, fired)
    CheckFrags "expand: fixpoint expands the nest", t, _
               Array("(if (> x 1)", "(set! x (+ x 1))")
    Report "expand: fixpoint leaves no macro calls", _
           InStr(1, t, "(inc!", vbTextCompare) = 0, _
           "found '(inc!' in: " & Left$(Norm(t), 160)
    CheckV "expand: fixpoint fired count", fired, 2

    ' Core VLA passes through untouched, count zero.
    t = VlaExpandText("(set! x 1)", True, fired)
    CheckFrags "expand: core form prints normalized", t, Array("(set! x 1)")
    CheckV "expand: core form fires nothing", fired, 0

    ' String literals round-trip with their escapes (backslashes
    ' re-escaped before quotes - the printer's ordering rule).
    t = VlaExpandText("(debug-print ""a\""b\\c"")", True, fired)
    CheckFrags "expand: string literal re-escapes", t, Array("""a\""b\\c""")

    ' A user defmacro drives expansion and is not echoed - only the
    ' expanded body forms print, same two-pass shape as a transpile.
    t = VlaExpandText("(defmacro (twice s) (begin s s))" & vbCrLf & _
                      "(twice (set! x 1))", True, fired)
    CheckFrags "expand: user defmacro expands", t, _
               Array("(begin (set! x 1) (set! x 1))")
    Report "expand: defmacro definition not echoed", _
           InStr(1, t, "defmacro", vbTextCompare) = 0, _
           "found 'defmacro' in: " & Left$(Norm(t), 160)

    ' The C1 flagship: with-fast-excel's whole bracket, body spliced,
    ' restore after the label - the expansion a macro author reads
    ' here is the one the emitter receives.
    t = VlaExpandText("(with-fast-excel done (set! x 1))", True, fired)
    CheckFrags "expand: with-fast-excel golden", t, Array( _
        "(set! application.screenupdating false)", _
        "(on-error goto done)", _
        "(set! x 1)", _
        "(label done)", _
        "(set! application.screenupdating true)")

    ' Several top-level forms all print, in order.
    t = VlaExpandText("(inc! a)" & vbCrLf & "(dec! b)", True, fired)
    CheckFrags "expand: multi-form source prints all forms", t, _
               Array("(set! a (+ a 1))", "(set! b (- b 1))")

    ' Reader errors still raise from the programmatic half (the
    ' printing Sub catches and prints them; Explain's panel skips).
    Dim d As String
    On Error Resume Next
    t = VlaExpandText("(set! x", True, fired)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "expand: reader error raises", _
           InStr(1, d, "unbalanced", vbTextCompare) > 0, "got: " & d
End Sub

' ---------------------------------------------------------------------
'  English core: structural forms and tokenizer regressions, prelude
'  only (no vocabulary file needed).
' ---------------------------------------------------------------------
Private Sub TestEnglishCore()
    EnglishResetGrammar
    AssertEnglish "thousands separator", "Set budget to 1,000,000.", "(set! budget 1000000)"
    AssertEnglish "decimal point", "Set pi-ish to 3.14 plus 1.", "(+ 3.14 1)"
    AssertEnglish "mixed 1,234.56", "Set price to 1,234.56.", "1234.56"
    AssertEnglish "count loop", "Count k from 2 to 9, log k.", "(for (k 2 9)"
    AssertEnglish "count down", "Count k down from 9 to 2, log k.", "(for (k 9 2 -1)"
    AssertEnglish "stop the loop picks Exit For", "Repeat 2 times, stop the loop.", "(exit-for)"
    AssertEnglish "stop the loop picks Exit Do", "While x is greater than 0, stop the loop.", "(exit-do)"
    AssertEnglish "text comparator", "If code contains ""x"", log ""hit"".", "vbtextcompare"
    ' DF1: the is-empty condition now reads through blank? - the
    ' frag follows the machine (the old plumbing spelling lives one
    ' expansion below, where TestPL1 pins it byte-exact).
    AssertEnglish "is empty", "If x is empty, log ""blank"".", "(blank? x)"
    AssertEnglish "cells as values", "Set v to cell B2 plus 1.", "(+ (range ""b2"") 1)"
    AssertEnglish "function word", "Set n to length of code.", "(len code)"
    AssertEnglish "nullary today", "Set d to month of today.", "(month (date))"
    AssertEnglish "show is a box", "Show total.", "(msgbox total)"
    AssertEnglish "log is the log", "Log total.", "(debug-print total)"

    ' B1: lists are core language - no vocabulary file needed.
    AssertEnglish "create a list declares", "Create a list called found-items.", _
                  "(dim found-items Collection)"
    AssertEnglish "create a list initializes", "Create a list called found-items.", _
                  "(new Collection)"
    AssertEnglish "append is Collection.Add", "Append 5 to found-items.", _
                  "(. found-items add 5)"
    AssertEnglish "count of a list", "Set n to count of found-items.", _
                  "(vlacount found-items)"

    ' B2: branching completeness. Block forms carry step markers, so
    ' these pin fragments rather than whole translations.
    Dim chainP As String
    chainP = "If x is 1:" & vbLf & "  Log ""one""." & vbLf & vbLf & _
             "Otherwise, if x is 2:" & vbLf & "  Log ""two""." & vbLf & vbLf & _
             "Otherwise:" & vbLf & "  Log ""many""."
    AssertEnglish "otherwise-if becomes elseif", chainP, "(elseif (= (vlacompare x 2) 0)"
    AssertEnglish "chain keeps its final else", chainP, "(else"
    AssertEnglish "one-line otherwise-if branch", _
                  "If x is 1:" & vbLf & "  Log ""one""." & vbLf & vbLf & _
                  "Otherwise, if x is 2, log ""two"".", "(elseif (= (vlacompare x 2) 0)"
    Dim whenP As String
    whenP = "When region is ""North"":" & vbLf & "  Log ""cold""." & vbLf & vbLf & _
            "When it is ""South"" or ""East"":" & vbLf & "  Log ""warm""." & vbLf & vbLf & _
            "Otherwise:" & vbLf & "  Log ""where?""."
    AssertEnglish "when chain is a select", whenP, "(select region"
    AssertEnglish "when values join with or", whenP, "(case (""South"" ""East"")"
    AssertEnglish "when chain catch-all", whenP, "(case-else"
    AssertEnglish "repeat until is do-until", _
                  "Repeat until fuel is 0, decrease fuel by 1.", "(do-until (= (vlacompare fuel 0) 0)"
    AssertEnglish "stop inside repeat-until picks Exit Do", _
                  "Repeat until fuel is 0, stop the loop.", "(exit-do)"

    ' B3: Try blocks. Label numbers are per-translation, so fragments
    ' pin the label FAMILY, never the number.
    Dim tryP As String
    tryP = "Try:" & vbLf & "  Set x to 1." & vbLf & vbLf & _
           "If that fails:" & vbLf & "  Log ""saved""."
    AssertEnglish "try arms a local handler", tryP, "(on-error goto vla-tryf-"
    AssertEnglish "try failure resumes out of the handler", tryP, "(resume vla-tryr-"
    AssertEnglish "try restores the step handler", tryP, "(on-error goto vla-fail)"
    AssertEnglish "try success skips the recovery", tryP, "(goto vla-tryd-"
    AssertEnglish "try without recovery is legal", _
                  "Try:" & vbLf & "  Set x to 1.", "(label vla-tryr-"

    ' A stray recovery paragraph is refused, naming its line.
    AssertErrLine "stray 'If that fails' names its line", _
        "Set x to 1." & vbLf & vbLf & "If that fails:" & vbLf & "  Log ""x"".", 3

    ' The Known Sentences listing must cover the structural forms -
    ' they live in the parser, not the rule list, so this gate is what
    ' keeps the listing honest as the grammar grows. Add a structural
    ' form? Add its fragment here AND its line in EnglishListPhrases.
    Dim structFrags As Variant
    structFrags = Array("create a number", "if <condition>", "otherwise, if", _
                        "when <value> is", "when it is", "try:", "if that fails", _
                        "repeat <n> times", "repeat until", "while <condition>", _
                        "count <name> from", "for each", "stop the loop", _
                        "to <name>:", "to <name> of <param>", "to [get] <name> using", _
                        "give back", "define <name> as")
    CheckFrags "listing covers structural forms", EnglishListPhrases(), structFrags

    ' LE.1 (thin slice): EnglishPhraseRows is EnglishListPhrases's own
    ' walk handed back structured (Category/Template/Example parallel
    ' Collections, LE.11) instead of preformatted text - the "What can I
    ' say?" button's real table data source (VLA_IDE.bas). Proven here:
    ' the three Collections stay in lockstep, the first row is a built-in
    ' shape under the word it starts with and has a blank example, and -
    ' the part that actually matters for the button - a freshly loaded
    ' rule sits under its own first word, with its own PASSING test:
    ' sentence as its worked example in the Example column, not a
    ' synthesized one.
    Dim rowCategories As Collection, rowTemplates As Collection, rowExamples As Collection
    EnglishPhraseRows rowCategories, rowTemplates, rowExamples
    Report "phrase rows: category/template/example stay the same length", _
           rowTemplates.Count = rowExamples.Count And rowTemplates.Count = rowCategories.Count, _
           "categories " & rowCategories.Count & " templates " & rowTemplates.Count & " examples " & rowExamples.Count
    Report "phrase rows: the first row is the built-in Create shape, under create, with a blank example", _
           CStr(rowTemplates.Item(1)) = "Create a number/text/value/list/lookup called <name>." And _
           CStr(rowCategories.Item(1)) = "create" And CStr(rowExamples.Item(1)) = "", _
           "category '" & CStr(rowCategories.Item(1)) & "' template '" & CStr(rowTemplates.Item(1)) & _
           "' example '" & CStr(rowExamples.Item(1)) & "'"

    EnglishResetGrammar
    EnglishLoadVocabularyText _
        "(english-vla ""praise cell {r:cell}"" (debug-print {r}))" & vbCrLf & _
        "(test-success ""Praise cell B2."" (debug-print ""b2""))", "phrase-rows-vocab"
    EnglishPhraseRows rowCategories, rowTemplates, rowExamples
    Dim prI As Long, foundRow As Boolean, foundExample As String, foundCategory As String
    foundRow = False
    For prI = 1 To rowTemplates.Count
        If InStr(1, CStr(rowTemplates.Item(prI)), "praise cell", vbTextCompare) > 0 Then
            foundRow = True
            foundExample = CStr(rowExamples.Item(prI))
            foundCategory = CStr(rowCategories.Item(prI))
        End If
    Next
    Report "phrase rows: a loaded rule sits under its first word, its own passing test its worked example", _
           foundRow And foundCategory = "praise" And InStr(1, foundExample, "Praise cell B2", vbTextCompare) > 0, _
           "found " & foundRow & " category '" & foundCategory & "' example '" & foundExample & "'"
    EnglishResetGrammar

    ' B4: value-returning actions. One program covers the definition,
    ' the Function shape, composition into Set, and - the phase's
    ' done-when - a user-defined calculation inside a condition.
    Dim fnP As String
    fnP = "To tax of amount:" & vbLf & "  Give back amount times 0.08." & vbLf & vbLf & _
          "Set fee to tax of 100." & vbLf & _
          "If tax of 50 is greater than 3, log ""big""."
    AssertEnglish "to-of defines a Function", fnP, "(function tax ((amount Variant))"
    AssertEnglish "give back is return", fnP, "(return (* amount 0.08))"
    AssertEnglish "the new word composes in Set", fnP, "(set! fee (tax 100))"
    AssertEnglish "the new word composes in a condition", fnP, "(if (> (vlacompare (tax 50) 3) 0)"
    AssertEnglish "function instrumentation exits as Function", fnP, "(exit-function)"
    AssertEnglish "bare Stop inside a function exits the Function", _
        "To probe of x:" & vbLf & "  Stop." & vbLf & "  Give back x.", "(exit-function)"

    ' The guards, each pinned to its line.
    AssertErrLine "Give back outside a function names its line", "Give back 5.", 1
    AssertErrLine "shadowing a built-in word is refused", _
        "To length of x:" & vbLf & "  Give back x.", 1
    AssertErrLine "duplicate action names are refused", _
        "To greet:" & vbLf & "  Log 1." & vbLf & vbLf & "To greet:" & vbLf & "  Log 2.", 4

    ' B5: the prim's "number" branch - computed columns as VALUES.
    AssertEnglish "column-number cell in a condition", _
        "If cell in column number 3 row k is 5, log ""hit"".", "(= (vlacompare (cells k 3) 5) 0)"
    ' Blessed after this golden's maiden failure: the row expression
    ' is greedy - "row 2 plus 1" IS row 3 (the lettered form always
    ' bound the same way). Arithmetic on the VALUE names it first.
    AssertEnglish "row expression is greedy (row 2 plus 1 = row 3)", _
        "Set x to cell in column number c-pick row 2 plus 1.", "(cells (+ 2 1) c-pick)"

    ' B5.2: "value in ..." - the honest synonym for reading cells.
    AssertEnglish "value in column composes in a condition", _
        "If value in column number 3 row k is 5, log ""hit"".", "(= (vlacompare (cells k 3) 5) 0)"
    AssertEnglish "value in cell reads the cell", _
        "Set v to value in cell B2.", "(set! v (range ""b2""))"

    ' B5.2, owner decision: word-flanked ! is a sheet qualifier;
    ' free-standing ! is still a full stop.
    AssertEnglish "sheet-qualified bang is one reference", _
        "Set x to cell Data!B2.", "(range ""data!b2"")"
    AssertEnglish "qualified bang chains with the range colon", _
        "Set x to cell Data!B2 plus 1.", "(+ (range ""data!b2"") 1)"
    AssertEnglish "free-standing bang still ends the sentence", _
        "Log total!", "(debug-print total)"

    ' B5.3, owner decision: Excel's spaced-sheet syntax works bare.
    AssertEnglish "single-quoted spaced sheet binds bare", _
        "Set x to cell 'Q1 Data'!B2.", "(range ""'Q1 Data'!B2"")"
    AssertEnglish "spaced sheet chains with the range colon", _
        "Set x to cell 'Q1 Data'!A1:B10 plus 0.", "(range ""'Q1 Data'!A1:B10"")"
    AssertErrLine "a contraction apostrophe is still refused", _
        "Set label to don't.", 1

    ' B6: using-style value actions - named parameters and defaults.
    Dim useP As String
    useP = "To get tax using income of 1000 and rate of 15:" & vbLf & _
           "  Give back income times rate divided by 100." & vbLf & vbLf & _
           "Set fee to tax using income of 50000 and rate of 20." & vbLf & _
           "Set base-fee to get tax using income of 800." & vbLf & _
           "If tax using income of 5000 and rate of 10 is greater than 400 and fee is greater than 0, log ""rich""."
    AssertEnglish "using-def is a Function with optionals", useP, _
        "(function tax ((optional income Variant 1000) (optional rate Variant 15))"
    AssertEnglish "using-call emits named arguments", useP, "(tax :income 50000 :rate 20)"
    AssertEnglish "omitted parameters take defaults (and get is call sugar)", useP, "(tax :income 800)"
    AssertEnglish "the and-collision resolves by parameter lookahead", useP, _
        "(> (vlacompare (tax :income 5000 :rate 10) 400) 0)"
    AssertEnglish "required parameters emit plain", _
        "To ship using weight and speed of 9:" & vbLf & "  Give back weight times speed." & vbLf & vbLf & _
        "Set x to ship using weight of 2.", "(function ship ((weight Variant) (optional speed Variant 9))"

    ' The guards, line-pinned.
    AssertErrLine "unknown call parameter names its line", _
        "To tx using a of 1:" & vbLf & "  Give back a." & vbLf & vbLf & _
        "Set x to tx using b of 2.", 4
    AssertErrLine "missing required parameter names the call line", _
        "To ship2 using weight and speed of 9:" & vbLf & "  Give back weight." & vbLf & vbLf & _
        "Set x to ship2 using speed of 1.", 4
    AssertErrLine "required-after-optional refused at definition", _
        "To bad using a of 1 and b:" & vbLf & "  Give back a.", 1
    AssertErrLine "with-clause ordering hole is closed too", _
        "To stampx, with a of 1 and b:" & vbLf & "  Log a.", 1
    AssertErrLine "parameter shadowing a function word is refused", _
        "To f using length of 2:" & vbLf & "  Give back length.", 1

    ' B6.3, owner decision: % is a postfix divide-by-100, Excel's own
    ' reading, binding at the primary level.
    AssertEnglish "percent on a number", "Set x to 15%.", "(/ 15 100)"
    AssertEnglish "percent binds tighter than times", _
        "Set x to 2 times 50%.", "(* 2 (/ 50 100))"
    AssertEnglish "percent on a name", "Set x to rate%.", "(/ rate 100)"
    AssertEnglish "percent as a using default", _
        "To tv using rate of 15%:" & vbLf & "  Give back rate.", _
        "(optional rate Variant (/ 15 100))"

    ' B7: the percent hazard is loud, and the multiplicative verbs
    ' carry the meaning typists intend.
    ' B7.4 (owner revision): a SIMPLE share - one number or name
    ' wearing % or percent - after Increase/Decrease/Add is the
    ' idiomatic growth spelling and now MEANS it, emitting the exact
    ' Grow/Shrink template.
    AssertEnglish "increase by percent grows", "Increase total by 10%.", "(set! total (* total (+ 1 (/ 10 100))))"
    AssertEnglish "decrease by percent-name shrinks", "Decrease x by rate%.", "(set! x (* x (- 1 (/ rate 100))))"
    AssertEnglish "add percent grows too", "Add 10% to total.", "(set! total (* total (+ 1 (/ 10 100))))"
    AssertEnglish "the word percent grows too", "Increase total by 10 percent.", "(+ 1 (/ 10 100))"
    ' ...and % blended into longer arithmetic still refuses - HARDER
    ' than B7, which refused "5 plus 5%" but let "10% times 2" fall
    ' through to a silent additive read of 0.2.
    AssertErrLine "percent blended after arithmetic is refused", "Increase total by 5 plus 5%.", 1
    AssertErrLine "percent blended before arithmetic is refused", "Increase total by 10% times 2.", 1
    AssertErrLine "add with a blended percent is refused", "Add 10% times 2 to total.", 1
    ' A variable merely named percent stays usable as a target.
    AssertEnglish "a target named percent survives the guard", "Increase percent by 5.", "(add! percent 5)"
    AssertEnglish "plain increase untouched", "Increase total by 5.", "(add! total 5)"
    AssertEnglish "plain add untouched", "Add 5 to total.", "(add! total 5)"
    AssertEnglish "grow is multiplicative", "Grow total by 10%.", "(* total (+ 1 (/ 10 100)))"
    AssertEnglish "shrink is multiplicative", "Shrink total by 25%.", "(* total (- 1 (/ 25 100)))"

    ' B7: doubled quotes inside text (VBA's own escape).
    AssertEnglish "doubled quotes read as one", _
        "Set label to " & Chr$(34) & "He said " & Chr$(34) & Chr$(34) & "hi" & Chr$(34) & Chr$(34) & Chr$(34) & ".", _
        "(set! label " & Chr$(34) & "He said \" & Chr$(34) & "hi\" & Chr$(34) & Chr$(34) & ")"

    ' B7: element access over lists.
    AssertEnglish "item n of a list", "Set x to item 3 of found-items.", "(vlaitem found-items 3)"
    AssertEnglish "first of a list", "Set x to first of found-items.", "(vlafirst found-items)"
    AssertEnglish "last of a list", "Set x to last of found-items.", "(vlalast found-items)"

    ' B7: recovery can say what went wrong.
    Dim probP As String
    probP = "Try:" & vbLf & "  Set x to 1." & vbLf & vbLf & _
            "If that fails:" & vbLf & "  Log the problem."
    AssertEnglish "the problem is declared", probP, "(dim vla-problem String)"
    AssertEnglish "the problem is captured before Resume", probP, "(set! vla-problem err.description)"
    AssertEnglish "the problem reads in recovery", probP, "(debug-print vla-problem)"

    ' B7: a bare using-call is refused with a pointer. (LX.13: the action
    ' was called tx2 until a name could no longer be shaped like a cell.)
    AssertErrLine "standalone Get is refused with a pointer", _
        "To taxed using a of 1:" & vbLf & "  Give back a." & vbLf & vbLf & _
        "Get taxed using a of 5.", 4

    ' B7.2: the word percent is the % postfix. (Its refusal pin for
    ' "Increase ... by 10 percent." was superseded by B7.4 - that
    ' sentence now GROWS, pinned above as "the word percent grows
    ' too" - so this slot pins the word-form BLEND refusal instead,
    ' keeping the guard symmetric across both spellings.)
    AssertEnglish "the word percent is the postfix", "Set x to 10 percent.", "(/ 10 100)"
    AssertEnglish "grow by percent-the-word", "Grow total by 10 percent.", "(* total (+ 1 (/ 10 100)))"
    AssertErrLine "percent-the-word blended is refused too", "Increase total by 5 plus 5 percent.", 1

    ' B7.2: nullary value actions - To get <name>: ... Give back ...
    Dim nulP As String
    nulP = "To get answer:" & vbLf & "  Give back 42." & vbLf & vbLf & _
           "Set x to answer." & vbLf & _
           "If answer is 42, log ""yes""."
    AssertEnglish "get-nullary defines a Function", nulP, "(function answer ()"
    AssertEnglish "nullary name is a value in Set", nulP, "(set! x (answer))"
    AssertEnglish "nullary name composes in a condition", nulP, "(= (vlacompare (answer) 42) 0)"
    ' Blessed after this pin's maiden failure: Get is VBA-reserved,
    ' so "To get:" was NEVER definable - CheckName refuses it with
    ' the hyphenate-it guidance, correctly. What the sugar gate must
    ' actually protect is sentences merely STARTING with get reaching
    ' the phrase rules, pinned directly:
    EnglishAddPhrase "get busy", "(debug-print 1)"
    AssertEnglish "a get-rule still reaches the phrase rules", "Get busy.", "(debug-print 1)"


    ' B5: stray characters refuse loudly, on their line, with a hint.
    AssertErrLine "a formula plus sign is refused with words", "Set x to 5 + 3.", 1
    AssertErrLine "stray char names its line mid-program", _
        "Set x to 1." & vbLf & "Set y to 2 * x.", 2

    ' B5: curly double quotes tokenize as straight ones.
    AssertEnglish "curly quotes are accepted", _
        "Set label to " & ChrW$(8220) & "hi" & ChrW$(8221) & ".", "(set! label ""hi"")"

    ' A1: errors carry their source line.
    AssertErrLine "unmatched sentence names its line", _
        "Set x to 1." & vbLf & vbLf & "Blorp the fizzles.", 3
    AssertErrLine "call-check names the CALL's line", _
        "To stamp, with row-number of 1:" & vbLf & "  Log row-number." & vbLf & vbLf & _
        "Stamp with row of 2.", 4

    ' V1: the alias-assignment refusal is raised during sub assembly,
    ' AFTER parsing - the one user-reachable Check error with no token
    ' position in hand at raise time. It now carries the assigning
    ' sentence's line (recorded at MarkAssigned time), so the IDE's
    ' translate-once Check - which retired the progressive-prefix
    ' fallback that used to locate this row by re-translation - still
    ' lands it red on the exact row. First assignment wins when the
    ' alias is assigned more than once.
    AssertErrLine "assigning a Defined alias names the assigning line", _
        "Define pi as 3." & vbLf & "Set total to 1." & vbLf & "Set pi to 4.", 3
    AssertErrLine "alias line: first assignment wins", _
        "Define pi as 3." & vbLf & "Set pi to 4." & vbLf & "Set pi to 5.", 2

    ' V4: every tracked sentence rides in an (at-line N ...) wrapper
    ' carrying its own line - the English half of the three-layer map
    ' (the emitter half is pinned in TestTier1). Block bodies re-wrap
    ' per sentence, so a body line carries ITS line, not the header's.
    ' Vocab test: lines and Explain go through ParseStmt directly and
    ' stay wrapper-free - the 179 vocabulary proofs compare exact VLA
    ' and must never see instrumentation.
    AssertEnglish "V4: a tracked sentence is wrapped with its line", _
        "Set total to 5.", "(at-line 1"
    AssertEnglish "V4: a block-body sentence carries its own line", _
        "Repeat 2 times:" & vbCrLf & "Log counter.", "(at-line 2"

    ' V3: keyed memory. "Create a lookup" declares, initializes, and
    ' registers the name; registration is what turns on the keyed
    ' read, "<lookup> for <key>" - a value anywhere, key binding
    ' tightly like "length of" so reads chain in arithmetic. Without
    ' the declaration "for" stays inert and the sentence refuses -
    ' pinning that no rule's greediness changed for ordinary
    ' programs. Walking a lookup directly is refused (the two
    ' representations disagree on what a walk yields); "keys of" is
    ' the taught spelling. The store rules themselves (at key /
    ' under, one template - V3.2's owner-revised verb) are
    ' vocabulary and carry their proofs in english.vla.
    AssertEnglish "V3: Create a lookup declares and initializes", _
        "Create a lookup called prices.", _
        "(obj-set! prices (vladictnew))"
    AssertEnglish "V3: the keyed read composes in Set", _
        "Create a lookup called prices." & vbLf & "Set p to prices for ""ax-7"".", _
        "(vladictget prices ""ax-7"")"
    AssertEnglish "V3: the keyed read composes in a condition", _
        "Create a lookup called prices." & vbLf & _
        "If prices for ""x"" is greater than 5, log ""big"".", _
        "(> (vlacompare (vladictget prices ""x"") 5) 0)"
    AssertEnglish "V3: the key binds tightly, reads chain in arithmetic", _
        "Create a lookup called prices." & vbLf & "Set p to prices for a plus prices for b.", _
        "(+ (vladictget prices a) (vladictget prices b))"
    AssertErrLine "V3: 'for' stays inert without a lookup declaration", _
        "Set p to prices for 3.", 1
    ' V3.1 (owner revision): the direct walk is no longer refused -
    ' it walks ENTRIES as (key, value) pairs via VlaDictPairs, which
    ' answers identically under both representations, DISSOLVING the
    ' ambiguity V3 had guarded rather than guarding it. key of /
    ' value of are engine-seeded (a structural feature must not
    ' depend on a vocabulary file for its reading), so these pins
    ' run on the prelude-only grammar.
    AssertEnglish "V3.1: For each over a lookup walks its pairs", _
        "Create a lookup called prices." & vbLf & "For each pair in prices:" & vbLf & "Log key of pair.", _
        "(for-each (pair (vladictpairs prices))"
    AssertEnglish "V3.1: value of decides a condition on the pair", _
        "Create a lookup called prices." & vbLf & _
        "For each pair in prices:" & vbLf & _
        "If value of pair is greater than 200, log key of pair.", _
        "(> (vlacompare (vlapairvalue pair) 200) 0)"
    AssertEnglish "V3.1: pair accessors compose in arithmetic (one-liner walk)", _
        "Create a lookup called prices." & vbLf & _
        "For each pair in prices, log value of pair times 10.", _
        "(* (vlapairvalue pair) 10)"
End Sub

Public Sub AssertErrLine(ByVal name As String, ByVal program As String, ByVal wantLine As Long)
    Dim failed As Boolean
    On Error Resume Next
    Err.Clear
    EnglishToVla program
    failed = (Err.Number <> 0)
    On Error GoTo 0
    If Not failed Then
        Report "line: " & name, False, "no error was raised"
    Else
        Report "line: " & name, EnglishLastErrorLine() = wantLine, _
               "got line " & EnglishLastErrorLine() & ", wanted " & wantLine
    End If
End Sub

' ---------------------------------------------------------------------
'  Loader behavior: two-line gathering, function: lines, and the rule
'  that a failing test: must fail the load.
' ---------------------------------------------------------------------
' ---------------------------------------------------------------------
'  A4 claim goldens: the Explain trace's attribution state, pinned
'  through EnglishLastClaim(). Claims are per top-level sentence and
'  first-wins within one, so each program's LAST top-level sentence
'  is the one whose claim these read. Grammar state: runs right after
'  TestEnglishCore, prelude only - core forms and built-in rules.
' ---------------------------------------------------------------------
' L0 pins: raw VLA rows. A row beginning with "(" is a VLA statement
' wherever a sentence can stand; Check validates it; steps cover it.
Private Sub TestRawVlaRows()
    AssertEnglish "vla row: a raw form passes through verbatim", _
        "(set! (range ""h25"") ""vla-row"")", _
        "(set! (range ""h25"") ""vla-row"")"
    AssertEnglish "vla row: composes inside a block", _
        "Repeat 2 times:" & vbCrLf & "(debug-print counter)", _
        "(debug-print counter)"
    AssertErrLine "vla row: unbalanced form names its row", _
        "(set! x 1", 1
    ' (First spelling of this pin used "(if x)" and assumed the
    ' emitter would refuse it - it does not, correctly: a clause-less
    ' If emits as a vacuous "If x Then / End If", legal VBA, per the
    ' 1:1 doctrine. The pin now uses a form that IS malformed - a
    ' set! missing its value - so the emitter's own "expects" error
    ' rides the probe into a red, line-attributed Check row.)
    AssertErrLine "vla row: a malformed form goes red at Check", _
        "(set! x)", 1
    AssertErrLine "vla row: top-level heads are refused with directions", _
        "(sub evil () (set! x 1))", 1
    ' L0.2: a form may now span multiple rows - the old one-row rule
    ' existed only for the progressive-prefix Check's false-red interior
    ' rows, and V1's translate-once Check has no such interior state to
    ' be wrong about (EnTokenize's own header comment, VLA_English.bas).
    AssertEnglish "vla row: a form now spans multiple rows", _
        "(set!" & vbCrLf & "x" & vbCrLf & "(+ 1 2))", _
        "(set! x (+ 1 2))"
    ' The real regression risk isn't the spanning form itself - it's
    ' every row AFTER it. lineNo must advance once per swallowed
    ' newline inside the form, or every later error attributes to the
    ' wrong row (this pin's form spans rows 1-3; row 4 is deliberately
    ' unparseable, and the refusal must still name row 4, not row 2).
    AssertErrLine "vla row: line numbers stay correct after a multi-row form", _
        "(set!" & vbCrLf & "x" & vbCrLf & "(+ 1 2))" & vbCrLf & "Xyzzy plugh nonsense.", 4
    AssertErrLine "vla row: a form spanning rows still refuses if never closed", _
        "(set!" & vbCrLf & "x" & vbCrLf & "(+ 1 2)", 1
End Sub

Private Sub TestExplainTrace()
    ' A When paragraph is claimed by the choices form - the trace no
    ' longer answers with the pre-B generic list.
    AssertClaim "when chain names its case", _
        "Set region to 1." & vbCrLf & "When region is 1: Set region-label to 2.", _
        "the When choices form"
    ' One-line If: the OUTERMOST form is the headline even though the
    ' body fired a phrase rule (shown by Explain as the inner rule).
    AssertClaim "one-line If headlines over its inner rule", _
        "If total is 1, set x to 2.", _
        "the If form"
    AssertClaim "Try block claims", _
        "Try: Set x to 1.", _
        "the Try block"
    ' An action call is a claim too - Explain used to show the stale
    ' structural list for these.
    AssertClaim "action call claims by name", _
        "To tidy-up:" & vbCrLf & "Set x to 1." & vbCrLf & vbCrLf & "Tidy-up.", _
        "a call to the action 'tidy-up'"
    ' The A4 acceptance case: a failed using-call is claimed by the
    ' value call, and the refusal names the parameter check.
    AssertClaimRefusal "failed using-call names the parameter check", _
        "To get commission using sale of 1000 and rate of 5:" & vbCrLf & _
        "Give back sale times rate." & vbCrLf & vbCrLf & _
        "Set fee to commission using bogus of 3.", _
        "a value call: 'commission using ...'", _
        "no parameter called 'bogus'"
    ' B7.4: the simple share is now a success owned by the percent
    ' form; only a % blended into arithmetic still meets the guard,
    ' and the trace names whichever one spoke.
    AssertClaim "a raw VLA row claims as itself", _
        "(set! x 1)", _
        "a raw VLA form"
    AssertClaim "percent form claims its growth", _
        "Increase total by 10%.", _
        "the percent form of Increase/Decrease/Add"
    AssertClaimRefusal "percent guard claims the blend refusal", _
        "Increase total by 10% times 2.", _
        "the percent guard on Increase/Decrease/Add", _
        "mixes % into a longer amount"
End Sub

Public Sub AssertClaim(ByVal name As String, ByVal program As String, ByVal wantClaim As String)
    Dim t As String, d As String
    On Error Resume Next
    t = EnglishToVla(program)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "claim: " & name, False, "unexpected refusal: " & d
    Else
        Report "claim: " & name, EnglishLastClaim() = wantClaim, _
               "got '" & EnglishLastClaim() & "', wanted '" & wantClaim & "'"
    End If
End Sub

Public Sub AssertClaimRefusal(ByVal name As String, ByVal program As String, _
                               ByVal wantClaim As String, ByVal errFrag As String)
    Dim t As String, d As String
    On Error Resume Next
    t = EnglishToVla(program)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) = 0 Then
        Report "claim: " & name, False, "expected a refusal mentioning '" & errFrag & "' but it translated"
    ElseIf InStr(1, d, errFrag, vbTextCompare) = 0 Then
        Report "claim: " & name, False, "refusal missing '" & errFrag & "': " & d
    Else
        Report "claim: " & name, EnglishLastClaim() = wantClaim, _
               "got claim '" & EnglishLastClaim() & "', wanted '" & wantClaim & "'"
    End If
End Sub

' F.13: rewritten for the vocabulary-grammar migration - every fixture
' below used to be old-format text (pattern => template, test:,
' function:), which the loader no longer understands at all (forms are
' the only path now - see BETA_REARVIEW.md's F.13 entry). Same
' intent, same assertions, new-grammar fixtures.
Private Sub TestLoader()
    Dim v As String
    EnglishResetGrammar
    v = "(english-vla ""make cell {r:text} glow""" & vbLf & _
        "    (set! (. (range {r}) interior.color)" & vbLf & _
        "          vbyellow))" & vbLf & _
        "(test-success ""Make cell B2 glow.""" & vbLf & _
        "    (set! (. (range ""b2"") interior.color) vbyellow))" & vbLf & _
        "(english-function ""doubled of"" vladoubletest)"
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    Report "multi-line load with passing test", Err.Number = 0, Err.Description
    On Error GoTo 0
    AssertEnglish "loaded rule matches (bare range token)", "Make cell C4 glow.", "(range ""c4"")"
    AssertEnglish "function-word directive registered", "Set d to doubled of x.", "(vladoubletest x)"

    ' G0: the old question-mark slot spelling refuses with directions
    ' (braces are the only spelling; a stale phrasebook fails loud).
    ' Unrelated to file format - IsSlotTok's own refusal, exercised the
    ' same way regardless of which directive carries the pattern text.
    EnglishResetGrammar
    v = "(english-vla ""make cell ?r:text glow"" (set! (range {r}) 1))"
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    Report "old ?slot spelling refuses with directions", _
           Err.Number <> 0 And InStr(1, Err.Description, "braces", vbTextCompare) > 0, _
           "wanted a braces-teaching refusal, got: " & Err.Description
    On Error GoTo 0

    ' A vocabulary whose test fails must refuse to load.
    EnglishResetGrammar
    v = "(test-success ""Log total."" (this-is-wrong))"
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    Report "failing test refuses the load", Err.Number <> 0, "load succeeded but should not have"
    On Error GoTo 0

    ' The audit: a duplicate-shaped rule is reported; a clean
    ' phrasebook returns "".
    Dim aud As String
    aud = EnglishAuditText( _
        "(english-vla ""warm cell {r:text}"" (set! (. (range {r}) interior.color) vbyellow))" & vbLf & _
        "(english-vla ""warm cell {x:text}"" (set! (. (range {x}) interior.color) vbyellow))" & vbLf & _
        "(test-success ""Warm cell B2."" (set! (. (range ""b2"") interior.color) vbyellow))")
    Report "audit flags duplicate signatures", InStr(1, aud, "duplicates", vbTextCompare) > 0, _
           "report was: " & Left$(aud, 120)
    aud = EnglishAuditText( _
        "(english-vla ""warm cell {r:text}"" (set! (. (range {r}) interior.color) vbyellow))" & vbLf & _
        "(test-success ""Warm cell B2."" (set! (. (range ""b2"") interior.color) vbyellow))")
    Report "audit passes a clean phrasebook", Len(aud) = 0, "unexpected: " & Left$(aud, 120)

    ' An unclosed form must say so - now VLA.bas's own reader's job
    ' (VlaReadFormsWithLines), not a hand-rolled paren scanner's.
    EnglishResetGrammar
    v = "(english-vla ""broken rule {r:text}"" (never closes"
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    Report "unclosed form is refused", Err.Number <> 0, "load succeeded but should not have"
    On Error GoTo 0

    ' G0: a bare atom sitting at the top level (not a parenthesized
    ' directive) must refuse cleanly, not crash with a raw VBA "Object
    ' required" - exactly what old-format text fed to this reader by
    ' mistake produces (a bare word sequence, not a syntax error), live-
    ' caught during the F.13 migration and worth pinning permanently.
    EnglishResetGrammar
    v = "stray-atom"
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    Report "a bare top-level atom refuses cleanly", _
           Err.Number <> 0 And InStr(1, Err.Description, "bare word", vbTextCompare) > 0, _
           "wanted a bare-word teaching refusal, got: " & Err.Description
    On Error GoTo 0

    EnglishResetGrammar
End Sub

' ---------------------------------------------------------------------
'  Helper units.
' ---------------------------------------------------------------------
' =====================================================================
'  SEC.8 - the provenance gate's PURE half.
'
'  What this can and cannot cover, stated plainly because SEC.8's own
'  roadmap entry promises the same honesty SEC.13 and F.10 gave their
'  coverage gaps: the pure suite does no COM and cannot fabricate a
'  Mark-of-the-Web, so NOTHING here proves that a real internet-marked
'  workbook is actually refused - that is a live test the owner runs,
'  plus check_sec8_provenance_gate.ps1's static pin on the call sites.
'  What IS covered here is the whole of the DECISION: the stream parse,
'  the path classification, the policy that combines them, and the
'  guard's own refusal, each exercised through the memo seam so no file
'  is needed. Every assertion below fails if the line it targets is
'  removed - checked by writing each one to distinguish the real
'  behaviour from the most plausible wrong one, not merely to pass.
' =====================================================================
Private Sub TestSec8Provenance()
    ' --- the stream parse ---
    Report "SEC.8 parses ZoneId=3 (CRLF, the real stream's own form)", _
           VlaParseZoneIdentifier("[ZoneTransfer]" & vbCrLf & "ZoneId=3" & vbCrLf) = VlaZoneInternet, _
           "got " & VlaParseZoneIdentifier("[ZoneTransfer]" & vbCrLf & "ZoneId=3" & vbCrLf)
    Report "SEC.8 parses ZoneId=3 with bare LF too", _
           VlaParseZoneIdentifier("[ZoneTransfer]" & vbLf & "ZoneId=3") = VlaZoneInternet, _
           "bare-LF stream did not parse"
    Report "SEC.8 parses ZoneId=0 as local machine, not as 'no mark'", _
           VlaParseZoneIdentifier("ZoneId=0") = VlaZoneLocalMachine, _
           "got " & VlaParseZoneIdentifier("ZoneId=0")
    Report "SEC.8 ignores ReferrerUrl (attacker-supplied text, never a decision input)", _
           VlaParseZoneIdentifier("[ZoneTransfer]" & vbCrLf & _
                                  "ReferrerUrl=https://evil.invalid/ZoneId=0" & vbCrLf & _
                                  "ZoneId=3") = VlaZoneInternet, _
           "a ReferrerUrl containing 'ZoneId=0' changed the verdict"
    Report "SEC.8 reads an absent ZoneId line as unreadable", _
           VlaParseZoneIdentifier("[ZoneTransfer]" & vbCrLf & "HostUrl=x") = VlaZoneUnreadable, _
           "a stream with no ZoneId did not read as unreadable"
    Report "SEC.8 reads an empty stream as unreadable", _
           VlaParseZoneIdentifier("") = VlaZoneUnreadable, "empty stream was not unreadable"
    ' The rounding trap: IsNumeric+CLng alone would turn "3.7" into 4
    ' (VlaZoneRestricted) - a decimal must never land on a zone id it
    ' does not name. Fails if AllDigits is dropped for a bare IsNumeric.
    Report "SEC.8 refuses a decimal ZoneId rather than rounding it onto a real zone", _
           VlaParseZoneIdentifier("ZoneId=3.7") = VlaZoneUnreadable, _
           "got " & VlaParseZoneIdentifier("ZoneId=3.7") & " - a decimal rounded onto a zone id"
    ' The stream's bytes travel WITH the file, so its content is
    ' attacker-authored. An all-digit value too big for a Long would
    ' overflow CLng and raise error 6 out of a function this module
    ' calls pure and total. Fails if the length cap is dropped.
    Dim overflowed As Boolean
    On Error Resume Next
    Err.Clear
    Report "SEC.8 reads an oversized ZoneId as unreadable", _
           VlaParseZoneIdentifier("ZoneId=99999999999999") = VlaZoneUnreadable, _
           "an oversized ZoneId did not read as unreadable"
    overflowed = (Err.Number <> 0)
    On Error GoTo 0
    Report "SEC.8 does not raise on an oversized ZoneId (no CLng overflow escapes)", _
           Not overflowed, "parsing an oversized ZoneId raised an error"
    ' A number that is not one of the six real zones is not a zone.
    Report "SEC.8 reads a ZoneId outside the real zone range as unreadable", _
           VlaParseZoneIdentifier("ZoneId=7") = VlaZoneUnreadable, _
           "got " & VlaParseZoneIdentifier("ZoneId=7") & " - an unknown zone number was accepted"
    Report "SEC.8 refuses a negative ZoneId", _
           VlaParseZoneIdentifier("ZoneId=-1") = VlaZoneUnreadable, _
           "a negative ZoneId was accepted"

    ' --- the path classification ---
    Report "SEC.8 counts a drive-letter path as demonstrably local", _
           VlaPathIsDemonstrablyLocal("C:\Users\someone\book.xlsx"), "C:\ path was not local"
    Report "SEC.8 does NOT count a UNC share as demonstrably local", _
           Not VlaPathIsDemonstrablyLocal("\\server\share\book.xlsx"), "UNC path counted as local"
    Report "SEC.8 does NOT count an https:// (WebDAV/SharePoint) path as local", _
           Not VlaPathIsDemonstrablyLocal("https://contoso.sharepoint.com/x/book.xlsx"), _
           "https path counted as local"
    Report "SEC.8 does NOT count an http:// path as local", _
           Not VlaPathIsDemonstrablyLocal("http://host/book.xlsx"), "http path counted as local"
    Report "SEC.8 counts a never-saved workbook (empty path) as local", _
           VlaPathIsDemonstrablyLocal(""), "unsaved workbook was not treated as local"

    ' --- the policy ---
    Report "SEC.8 refuses a workbook positively marked internet-zone", _
           VlaProvenanceRefuses(VlaZoneInternet, True), "ZoneId=3 on a local path was allowed"
    Report "SEC.8 refuses a workbook marked restricted-zone", _
           VlaProvenanceRefuses(VlaZoneRestricted, True), "ZoneId=4 was allowed"
    Report "SEC.8 allows a workbook positively marked local-machine", _
           Not VlaProvenanceRefuses(VlaZoneLocalMachine, True), "ZoneId=0 was refused"
    Report "SEC.8 allows an intranet-marked workbook", _
           Not VlaProvenanceRefuses(VlaZoneIntranet, True), "ZoneId=1 was refused"
    ' The two halves of the forced positive-only answer. An unreadable
    ' mark is safe ONLY where a mark could have been stored and was not.
    Report "SEC.8 allows an unreadable mark on a demonstrably local path", _
           Not VlaProvenanceRefuses(VlaZoneUnreadable, True), _
           "an ordinary local file with no mark was refused - this would break every normal workbook"
    Report "SEC.8 refuses an unreadable mark where no mark could have been stored", _
           VlaProvenanceRefuses(VlaZoneUnreadable, False), _
           "unknown provenance on a UNC/URL path was allowed"

    ' --- the guard itself, through the memo seam (no file, no COM) ---
    Dim refused As Boolean
    VlaProvenanceResetMemo
    VlaProvenanceSeedMemoForTest "C:\Users\someone\mailed.xlsx", VlaZoneInternet
    On Error Resume Next
    Err.Clear
    VlaProvenanceGuardCaptured "email something out of Excel"
    refused = (Err.Number <> 0)
    Dim msg As String
    msg = Err.Description
    On Error GoTo 0
    Report "SEC.8 guard refuses an external effect on an internet-marked workbook", _
           refused, "the guard allowed the call"
    Report "SEC.8 refusal names the verb the program actually tried", _
           InStr(msg, "email something out of Excel") > 0, "verb missing from: " & msg
    Report "SEC.8 refusal tells the person how to grant it (Windows' own Unblock)", _
           InStr(msg, "Unblock") > 0, "no Unblock instruction in: " & msg

    VlaProvenanceResetMemo
    VlaProvenanceSeedMemoForTest "C:\Users\someone\mine.xlsx", VlaZoneLocalMachine
    On Error Resume Next
    Err.Clear
    VlaProvenanceGuardCaptured "email something out of Excel"
    refused = (Err.Number <> 0)
    On Error GoTo 0
    Report "SEC.8 guard allows the same effect on a local-marked workbook", _
           Not refused, "an ordinary local workbook was refused"
    VlaProvenanceResetMemo
End Sub

' SEC.11 - VLA_Digest is a PURE function, so unlike SEC.8 (which cannot
' fabricate a Mark-of-the-Web and says so) this item has no coverage gap
' to confess. Known input, known digest, no host object, no file.
'
' The expected values are the published FIPS 180-4 vectors and their
' companions, NOT values read back out of this implementation - a digest
' that agrees only with itself proves nothing. The same strings are held
' in tools/check_hash_twin.ps1, which fails if this baseline and the
' PowerShell twin's ever separate; that is the mechanical half of the
' "change one side and you must change the other" rule that used to be a
' comment and nothing else.
Private Sub TestSec11Digest()
    Dim counted As Long

    ' --- the published vectors ---
    Report "SEC.11 SHA-256('abc') matches the FIPS 180-4 one-block vector", _
           VlaSha256HexOfAsciiText("abc") = _
           "BA7816BF8F01CFEA414140DE5DAE2223B00361A396177A9CB410FF61F20015AD", _
           "got " & VlaSha256HexOfAsciiText("abc")
    Report "SEC.11 SHA-256 matches the FIPS 180-4 two-block (448-bit) vector", _
           VlaSha256HexOfAsciiText("abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq") = _
           "248D6A61D20638B8E5C026930C3E6039A33CE45964FF2167F6ECEDD419DB06C1", _
           "got " & VlaSha256HexOfAsciiText("abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq")
    Report "SEC.11 SHA-256 of the empty message is the published value", _
           VlaSha256HexOfAsciiText("") = _
           "E3B0C44298FC1C149AFBF4C8996FB92427AE41E4649B934CA495991B7852B855", _
           "got " & VlaSha256HexOfAsciiText("")

    ' --- the padding boundaries ---
    ' 55 is the last length that fits its own length word in one block;
    ' 56 forces a second block that is pure padding; 64 and 65 straddle
    ' the block size itself. An implementation that miscounts the
    ' padding or writes the bit-length in the wrong byte order passes
    ' "abc" and fails precisely here, which is why these are pinned
    ' rather than trusted.
    Report "SEC.11 SHA-256 is correct at 55 bytes (last single-block length)", _
           VlaSha256HexOfAsciiText(String$(55, "x")) = _
           "D5E285683CD4EFC02D021A5C62014694958901005D6F71E89E0989FAC77E4072", _
           "got " & VlaSha256HexOfAsciiText(String$(55, "x"))
    Report "SEC.11 SHA-256 is correct at 56 bytes (forces an all-padding second block)", _
           VlaSha256HexOfAsciiText(String$(56, "x")) = _
           "04C26261370EE7541549D16DEE320C723E3FD14671E66A099AFE0A377C16888E", _
           "got " & VlaSha256HexOfAsciiText(String$(56, "x"))
    Report "SEC.11 SHA-256 is correct at exactly one block (64 bytes)", _
           VlaSha256HexOfAsciiText(String$(64, "x")) = _
           "7CE100971F64E7001E8FE5A51973ECDFE1CED42BEFE7EE8D5FD6219506B5393C", _
           "got " & VlaSha256HexOfAsciiText(String$(64, "x"))
    Report "SEC.11 SHA-256 is correct just past one block (65 bytes)", _
           VlaSha256HexOfAsciiText(String$(65, "x")) = _
           "9537C5FDF120482F7D58D25E9ED583F52C02B4E304EA814DB1633AD565AED7E9", _
           "got " & VlaSha256HexOfAsciiText(String$(65, "x"))

    ' --- the whitespace-skip property, which is what makes the key
    '     portable across a CRLF checkout and an LF one ---
    Dim crlfSpelling As String, lfSpelling As String
    Dim crlfHash As String, lfHash As String, crlfCount As Long, lfCount As Long
    crlfSpelling = "(say" & vbTab & """hello"")" & vbCrLf
    lfSpelling = " ( say ""hello"" ) " & vbLf
    crlfHash = VlaSha256HexOfAsciiTextSkippingWhitespace(crlfSpelling, crlfCount)
    lfHash = VlaSha256HexOfAsciiTextSkippingWhitespace(lfSpelling, lfCount)
    Report "SEC.11 the same phrasebook line hashes the same with CRLF+tabs as with LF+spaces", _
           crlfHash = lfHash, crlfHash & " vs " & lfHash
    Report "SEC.11 the whitespace-skipped digest is the digest of the packed bytes", _
           crlfHash = "F5885BDE1D136B3F76E2F8392A31D8EBF4F84AEA0445CF23F251B9F27A98A728", _
           "got " & crlfHash
    Report "SEC.11 the byte count reports only the bytes that took part", _
           crlfCount = 12 And lfCount = 12, _
           "CRLF counted " & crlfCount & ", LF counted " & lfCount

    ' A one-character token edit must move the digest. This is the
    ' property consent actually rests on: it is why editing a phrasebook
    ' re-prompts. Whitespace is skipped; MEANING is not.
    Report "SEC.11 a one-character token edit changes the digest", _
           VlaSha256HexOfAsciiTextSkippingWhitespace("(say ""hello"")", counted) <> _
           VlaSha256HexOfAsciiTextSkippingWhitespace("(say ""hellp"")", counted), _
           "a token edit left the digest unchanged"

    ' (SEC.9's own pure pins are in TestSec9PhrasebookPaths, below.)

    ' The stamp FORMAT (the "sha256:" prefix and the shape of the string
    ' EnglishSourceHash returns) is pinned next to the 0.5.1 assertions
    ' it replaces, in VLA_Tests_Grammar.bas's TestGexpander - that is
    ' where the temp-file probe already lives, and keeping the old and
    ' new shape assertions side by side is what makes the migration
    ' legible.
End Sub

' SEC.9 - the path policy, pinned where it is decidable: as pure string
' predicates, with no file, no workbook and no dialog. Same split SEC.8
' used, and for the same reason - the part that can be tested properly
' is separated from the part that cannot, rather than the whole thing
' being left to a live pass.
'
' What these DO cover: whether a path is remote (the credential-leak
' class) and whether it is inside the add-in's own folder (the
' trusted-by-construction class). Those two predicates are the entire
' security decision; everything around them is bookkeeping.
'
' What they deliberately do NOT cover, stated the way SEC.8 and SEC.13
' stated theirs: the consent record itself and the dialog around it,
' because both need a registry and a person. Those rest on the live
' pass.
Private Sub TestSec9PhrasebookPaths()
    ' --- remote detection: the paths that must never be touched ---
    Report "SEC.9 a UNC path is remote", _
           VlaPhrasebookPathIsRemote("\\attacker\share\english.vla"), "UNC not detected"
    Report "SEC.9 a forward-slash UNC path is remote too (Windows accepts // as an introducer)", _
           VlaPhrasebookPathIsRemote("//attacker/share/english.vla"), "// form not detected"
    Report "SEC.9 the \\?\ extended-length prefix is remote-shaped and refused", _
           VlaPhrasebookPathIsRemote("\\?\UNC\attacker\share\x.vla"), "\\?\ form not detected"
    Report "SEC.9 an http URL is remote", _
           VlaPhrasebookPathIsRemote("http://evil.invalid/x.vla"), "http not detected"
    Report "SEC.9 an https URL is remote", _
           VlaPhrasebookPathIsRemote("https://evil.invalid/x.vla"), "https not detected"
    Report "SEC.9 a file:// URL is remote", _
           VlaPhrasebookPathIsRemote("file://server/x.vla"), "file:// not detected"
    ' The OneDrive shape is real, not invented: EDITIONMANIFEST.7 caught
    ' hb.Path coming back as an https URL for a OneDrive-stored workbook.
    Report "SEC.9 a OneDrive-style https workbook path is remote", _
           VlaPhrasebookPathIsRemote("https://d.docs.live.net/abc/Documents/english.vla"), _
           "OneDrive URL not detected"

    ' --- and the ordinary local paths that must NOT be swept up ---
    Report "SEC.9 an ordinary drive path is not remote", _
           Not VlaPhrasebookPathIsRemote("C:\Users\me\english.vla"), "false positive on a drive path"
    Report "SEC.9 a drive path with forward slashes is not remote", _
           Not VlaPhrasebookPathIsRemote("C:/Users/me/english.vla"), "false positive on forward slashes"
    Report "SEC.9 a mapped drive letter is not treated as remote (stated limit, not an oversight)", _
           Not VlaPhrasebookPathIsRemote("Z:\team\english.vla"), "mapped drive flagged"
    Report "SEC.9 an empty path is not remote", _
           Not VlaPhrasebookPathIsRemote(""), "empty flagged"
    ' A single leading backslash is a root-relative local path, not UNC.
    ' Getting this wrong in the other direction would refuse a legitimate
    ' path, so it is pinned rather than assumed.
    Report "SEC.9 one leading backslash is not UNC", _
           Not VlaPhrasebookPathIsRemote("\scripts\english.vla"), "single backslash read as UNC"

    ' --- trusted-by-construction: the add-in's own folder ---
    Report "SEC.9 a file inside the add-in folder is under it", _
           VlaPhrasebookPathIsUnderDir("C:\Frazaro\scripts\english.vla", "C:\Frazaro"), _
           "not recognised as inside"
    Report "SEC.9 the check is case-insensitive, as Windows paths are", _
           VlaPhrasebookPathIsUnderDir("c:\frazaro\SCRIPTS\English.vla", "C:\Frazaro"), _
           "case difference broke the match"
    Report "SEC.9 a trailing separator on the folder makes no difference", _
           VlaPhrasebookPathIsUnderDir("C:\Frazaro\x.vla", "C:\Frazaro\"), _
           "trailing separator broke the match"
    ' The prefix trap, and the reason this is a named function rather
    ' than an inline InStr: a sibling folder whose name merely STARTS
    ' with the trusted one must not inherit its trust.
    Report "SEC.9 a sibling folder with a longer name is NOT inside the trusted one", _
           Not VlaPhrasebookPathIsUnderDir("C:\Frazaro-evil\english.vla", "C:\Frazaro"), _
           "C:\Frazaro-evil passed as inside C:\Frazaro"
    Report "SEC.9 an unrelated folder is not inside", _
           Not VlaPhrasebookPathIsUnderDir("C:\Downloads\english.vla", "C:\Frazaro"), _
           "unrelated path passed as inside"
    Report "SEC.9 the folder itself is not 'inside' itself", _
           Not VlaPhrasebookPathIsUnderDir("C:\Frazaro", "C:\Frazaro"), _
           "the directory matched as its own child"
    Report "SEC.9 an empty folder never confers trust", _
           Not VlaPhrasebookPathIsUnderDir("C:\anything\x.vla", ""), _
           "an empty trusted-dir matched everything"
End Sub

Private Sub TestHelpers()
    ' The BGR swap: naive CLng("&HFF69B4") would be 16738740; the
    ' correct VBA color for hot pink is RGB(255,105,180).
    Report "VlaColor #FF69B4 is RGB(255,105,180)", VlaColor("#FF69B4") = RGB(255, 105, 180), _
           "got " & VlaColor("#FF69B4")
    Report "VlaColor bare hex", VlaColor("FF69B4") = RGB(255, 105, 180), "bare hex failed"
    Report "VlaColor numeric passthrough", VlaColor(255) = 255, "got " & VlaColor(255)
    ' G-FORMAT slice 2: the eight names {c:color} hands over as text.
    ' "yellow" is the one that proves the order - six letters, so the
    ' hex path would have tried it and refused.
    CheckV "VlaColor names: red", VlaColor("red"), 255
    CheckV "VlaColor names: yellow, checked before the six-character hex path", VlaColor("yellow"), 65535
    CheckV "VlaColor names: blue", VlaColor("blue"), 16711680
    CheckV "VlaColor names: green", VlaColor("green"), 65280
    CheckV "VlaColor names: black", VlaColor("black"), 0
    CheckV "VlaColor names: white", VlaColor("white"), 16777215
    CheckV "VlaColor names: cyan", VlaColor("cyan"), 16776960
    CheckV "VlaColor names: magenta", VlaColor("magenta"), 16711935
    CheckV "VlaColor names: case-insensitive", VlaColor("Blue"), 16711680
    Dim bad As Boolean
    On Error Resume Next
    VlaColor "#GGGGGG"
    bad = (Err.Number <> 0)
    On Error GoTo 0
    Report "VlaColor rejects non-hex", bad, "accepted #GGGGGG"

    ' N1: VlaCheckSheetName / VlaCheckRangeName - name-range and
    ' add-sheet-called's shared refusal, checked directly (no live
    ' Excel object needed - pure string rules).
    Dim ok As Boolean
    On Error Resume Next
    Err.Clear
    VlaCheckSheetName "Demo"
    ok = (Err.Number = 0)
    On Error GoTo 0
    Report "VlaCheckSheetName accepts an ordinary name", ok, "refused a legal name"

    On Error Resume Next
    Err.Clear
    VlaCheckSheetName ""
    bad = (Err.Number <> 0)
    On Error GoTo 0
    Report "VlaCheckSheetName rejects an empty name", bad, "accepted an empty sheet name"

    On Error Resume Next
    Err.Clear
    VlaCheckSheetName "Q1/Report"
    bad = (Err.Number <> 0)
    On Error GoTo 0
    Report "VlaCheckSheetName rejects a forbidden character", bad, "accepted a slash"

    On Error Resume Next
    Err.Clear
    VlaCheckSheetName String(32, "x")
    bad = (Err.Number <> 0)
    On Error GoTo 0
    Report "VlaCheckSheetName rejects over 31 characters", bad, "accepted a 32-char name"

    On Error Resume Next
    Err.Clear
    VlaCheckSheetName "History"
    bad = (Err.Number <> 0)
    On Error GoTo 0
    Report "VlaCheckSheetName rejects the reserved word History", bad, "accepted History"

    On Error Resume Next
    Err.Clear
    VlaCheckRangeName "prices"
    ok = (Err.Number = 0)
    On Error GoTo 0
    Report "VlaCheckRangeName accepts an ordinary name", ok, "refused a legal name"

    ' The bug report this whole helper exists for: a hyphenated name,
    ' the same shape VLA's own identifiers use freely, rejected here
    ' because Range.Name is a different, stricter namespace.
    On Error Resume Next
    Err.Clear
    VlaCheckRangeName "demo-table"
    bad = (Err.Number <> 0)
    On Error GoTo 0
    Report "VlaCheckRangeName rejects a hyphen", bad, "accepted demo-table"

    On Error Resume Next
    Err.Clear
    Dim d As String
    VlaCheckRangeName "demo-table"
    d = Err.Description
    On Error GoTo 0
    Report "VlaCheckRangeName's message offers a legal alternative", _
           InStr(1, d, "demo_table", vbTextCompare) > 0, "no suggestion in: " & d

    On Error Resume Next
    Err.Clear
    VlaCheckRangeName "A1"
    bad = (Err.Number <> 0)
    On Error GoTo 0
    Report "VlaCheckRangeName rejects a cell-shaped name", bad, "accepted A1"

    On Error Resume Next
    Err.Clear
    VlaCheckRangeName "9prices"
    bad = (Err.Number <> 0)
    On Error GoTo 0
    Report "VlaCheckRangeName rejects a leading digit", bad, "accepted 9prices"

    ' V3: the VlaDict family. First against whatever representation
    ' this machine gives (Scripting.Dictionary on Windows), then
    ' explicitly against the pair-Collection fallback - the branch a
    ' Windows dev machine would otherwise never execute. The contract
    ' both must honor: add-or-replace, first key spelling survives
    ' replacement, case-insensitive lookup, insertion-ordered keys,
    ' one .Count, loud miss naming the key.
    Dim dd As Object
    Set dd = VlaDictNew()
    VlaDictSet dd, "ax-7", 100
    VlaDictSet dd, "bx-2", 250
    Report "VlaDict: set/get roundtrip", VlaDictGet(dd, "ax-7") = 100, _
           "got " & VlaDictGet(dd, "ax-7")
    VlaDictSet dd, "AX-7", 120
    Report "VlaDict: store-again replaces", VlaDictGet(dd, "ax-7") = 120, _
           "expected 120 after replace"
    Report "VlaDict: keys are case-insensitive", VlaDictGet(dd, "Bx-2") = 250, _
           "case-varied key missed"
    Report "VlaDict: count stays 2 after replace", VlaCount(dd) = 2, _
           "got " & VlaCount(dd)
    Dim kk As Collection
    Dim entriesOk As Boolean
    Set kk = VlaDictKeys(dd)
    ' Guarded shape (V3.1 hardening): And evaluates BOTH sides, so a
    ' wrong count must not reach .Item(1) - a regression should FAIL,
    ' not crash the suite.
    entriesOk = False
    If kk.Count = 2 Then
        entriesOk = CStr(kk.Item(1)) = "ax-7" And CStr(kk.Item(2)) = "bx-2"
    End If
    Report "VlaDict: keys walk in first-stored order", entriesOk, _
           "got " & kk.Count & " keys"
    Dim missed As Boolean
    Dim missMsg As String
    On Error Resume Next
    VlaDictGet dd, "zz-9"
    missed = (Err.Number <> 0)
    missMsg = Err.Description
    On Error GoTo 0
    Report "VlaDict: a miss is loud and names the key", _
           missed And InStr(1, missMsg, "zz-9", vbTextCompare) > 0, _
           "miss message: " & missMsg
    ' The fallback branch, forced: a plain Collection through the
    ' same helpers, same contract.
    Dim fb As Object
    Set fb = New Collection
    VlaDictSet fb, "ax-7", 100
    VlaDictSet fb, "AX-7", 120
    VlaDictSet fb, "bx-2", 250
    Report "VlaDict fallback: replace + case-insensitive get", _
           VlaDictGet(fb, "Ax-7") = 120, "fallback get failed"
    Set kk = VlaDictKeys(fb)
    entriesOk = False
    If kk.Count = 2 Then
        entriesOk = CStr(kk.Item(1)) = "ax-7" And CStr(kk.Item(2)) = "bx-2"
    End If
    Report "VlaDict fallback: first spelling survives, order kept", entriesOk, _
           "got " & kk.Count & " keys"
    Report "VlaDict fallback: VlaCount agrees", VlaCount(fb) = 2, _
           "got " & VlaCount(fb)
    ' V3.1: pair walks - the entries as (key, value) pairs, same
    ' order and content under both representations. dd holds
    ' ax-7 -> 120 (after replace) and bx-2 -> 250; so does fb.
    Dim pp As Collection
    Set pp = VlaDictPairs(dd)
    entriesOk = False
    If pp.Count = 2 Then
        entriesOk = CStr(VlaPairKey(pp.Item(1))) = "ax-7" And VlaPairValue(pp.Item(1)) = 120 _
                    And CStr(VlaPairKey(pp.Item(2))) = "bx-2" And VlaPairValue(pp.Item(2)) = 250
    End If
    Report "VlaDict pairs: entries in order, key and value readable", entriesOk, _
           "got " & pp.Count & " pairs"
    Set pp = VlaDictPairs(fb)
    entriesOk = False
    If pp.Count = 2 Then
        entriesOk = CStr(VlaPairKey(pp.Item(1))) = "ax-7" And VlaPairValue(pp.Item(1)) = 120 _
                    And CStr(VlaPairKey(pp.Item(2))) = "bx-2" And VlaPairValue(pp.Item(2)) = 250
    End If
    Report "VlaDict pairs: fallback deals identical pairs", entriesOk, _
           "got " & pp.Count & " pairs"
    ' DATALOG.13: the guard's new sense, pinned on BOTH representations.
    ' Every VlaDict wrapper now tests for the FALLBACK (VlaDictIsFallback:
    ' Is Nothing, then TypeOf d Is Collection) and leaves the dictionary
    ' as the Else, so
    ' each object is read back natively to prove which branch wrote it -
    ' a plain value in a Dictionary, a (key, value) pair in a Collection.
    ' Has is pinned on both, since it is on DATALOG's per-row path and
    ' nothing above asks it. Nothing keeps the fallback's handling: Has
    ' answers False and Get misses loudly, which VLA_Interpreter's
    ' module-scope read relies on (its And calls VlaDictHas even while
    ' mModuleFrame is Nothing).
    Dim senseD As Object, senseC As Object, sensePair As Object, senseNone As Object
    Dim senseItem As Variant
    Dim senseOk As Boolean, senseHasOk As Boolean, senseRaised As Boolean
    Dim senseSkip As String, senseMsg As String
    Set senseD = VlaDictNew()
    If TypeOf senseD Is Collection Then
        senseSkip = " (skipped: this host has no Scripting runtime)"
        senseOk = True
        senseHasOk = True
    Else
        VlaDictSet senseD, "ax-7", 100
        On Error Resume Next
        senseItem = senseD.Item("ax-7")
        senseOk = (Err.Number = 0)
        On Error GoTo 0
        If senseOk Then senseOk = IsNumeric(senseItem)
        If senseOk Then senseOk = (senseItem = 100)
        senseHasOk = VlaDictHas(senseD, "AX-7") And Not VlaDictHas(senseD, "zz-9")
    End If
    Report "VlaDict sense: a Dictionary takes the native branch" & senseSkip, senseOk, _
           "the Dictionary does not hold 100 at ax-7 natively"
    Report "VlaDict sense: Has reads a Dictionary" & senseSkip, senseHasOk, _
           "expected AX-7 found and zz-9 not"
    Set senseC = New Collection
    VlaDictSet senseC, "ax-7", 100
    senseOk = False
    On Error Resume Next
    Set sensePair = senseC.Item("ax-7")
    On Error GoTo 0
    If Not sensePair Is Nothing Then
        If TypeOf sensePair Is Collection Then
            If sensePair.Count = 2 Then
                senseOk = (CStr(sensePair.Item(1)) = "ax-7")
                If senseOk Then senseOk = (sensePair.Item(2) = 100)
            End If
        End If
    End If
    Report "VlaDict sense: a Collection takes the fallback branch", senseOk, _
           "the Collection does not hold the pair (ax-7, 100) at ax-7"
    senseHasOk = VlaDictHas(senseC, "AX-7") And Not VlaDictHas(senseC, "zz-9")
    Report "VlaDict sense: Has reads the fallback", senseHasOk, _
           "expected AX-7 found and zz-9 not"
    senseOk = True
    On Error Resume Next
    senseOk = VlaDictHas(senseNone, "qx-5")
    senseRaised = (Err.Number <> 0)
    senseMsg = Err.Description
    On Error GoTo 0
    Report "VlaDict sense: Has on Nothing answers False, raising nothing", _
           Not senseOk And Not senseRaised, "raised: " & senseRaised & " " & senseMsg
    On Error Resume Next
    VlaDictGet senseNone, "qx-5"
    senseRaised = (Err.Number <> 0)
    senseMsg = Err.Description
    On Error GoTo 0
    Report "VlaDict sense: Get on Nothing misses loudly, naming the key", _
           senseRaised And InStr(1, senseMsg, "qx-5", vbTextCompare) > 0, _
           "miss message: " & senseMsg
End Sub

' ---------------------------------------------------------------------
'  Assertion plumbing.
' ---------------------------------------------------------------------
' ---------------------------------------------------------------------
'  V2: program identity - the pure name-derivation core of the multi-
'  program IDE, pinned without a workbook in hand. The contract:
'  named workspaces "Frazaro (<name>)" derive an alnum-only tag (max
'  10) that scopes their module (Frazaro_EN_<tag>) and snapshot
'  prefixes (VLAu_<tag>_...); the default workspace keeps tag "Main"
'  and module Frazaro_EN_Sheet (IO.6: was EN_Sheet/EN_<tag> - renamed
'  to prevent, not just catch, a collision with a foreign module of
'  the same name). No-underscore-in-tags is what keeps snapshot names
'  parseable, so the sanitizer is pinned hard.
' ---------------------------------------------------------------------
Private Sub TestIdeNaming()
    CheckV "ide: default sheet is a workspace", VlaIdeIsWorkspaceName("Frazaro"), True
    CheckV "ide: named sheet is a workspace", VlaIdeIsWorkspaceName("Frazaro (Invoices)"), True
    CheckV "ide: a plain sheet is not", VlaIdeIsWorkspaceName("Invoices"), False
    CheckV "ide: default tag is Main", VlaIdeProgramTag("Frazaro"), "Main"
    CheckV "ide: named tag is the name", VlaIdeProgramTag("Frazaro (Invoices)"), "Invoices"
    CheckV "ide: tag keeps letters and digits only", VlaIdeProgramTag("Frazaro (Q1 Data!)"), "Q1Data"
    CheckV "ide: tag never carries an underscore", VlaIdeProgramTag("Frazaro (My_Copy)"), "MyCopy"
    CheckV "ide: tag caps at 10", VlaIdeProgramTag("Frazaro (ABCDEFGHIJKLMNOP)"), "ABCDEFGHIJ"
    CheckV "ide: default module stays Frazaro_EN_Sheet", VlaIdeModuleFor("Frazaro"), "Frazaro_EN_Sheet"
    CheckV "ide: named module is Frazaro_EN_tag", VlaIdeModuleFor("Frazaro (Invoices)"), "Frazaro_EN_Invoices"
End Sub

' ---------------------------------------------------------------------
'  SOP.1: the two decisions in the import path that can be settled
'  without Word. Everything else about reading a .docx or a .pdf needs
'  a live Word and is owner-run (archive/sec13_word_fixture.md), so these
'  two are pinned here precisely because the rest cannot be:
'  - which extensions go to Word at all. ".pdf" is pinned OUT: SOP.1
'    measured Word's PDF conversion and the owner deferred PDF intake
'    on the result, so a PDF is refused by name in ImportFromPath.
'    Were it routed to Word it would import re-nested and green; were
'    it routed to VlaReadFile it would pour its raw bytes into the
'    sheet. Neither is a refusal, and this is the line that keeps the
'    decision from being undone by a one-word edit.
'  - what counts as "Word gave us nothing readable", which is how a
'    scanned page is caught before PourProgram clears the sheet. The
'    cases below are the characters Word actually emits for one: Chr(1)
'    where a picture sits, Chr(7) at a table cell, Chr(12) at a page
'    break, Chr(13) at every paragraph.
' ---------------------------------------------------------------------
Private Sub TestIdeImportRouting()
    CheckV "sop1: .docx goes to Word", VlaIdeReadsThroughWord("docx"), True
    CheckV "sop1: .doc goes to Word", VlaIdeReadsThroughWord("doc"), True
    CheckV "sop1: .docm goes to Word", VlaIdeReadsThroughWord("docm"), True
    CheckV "sop1: .pdf does NOT go to Word - it is refused by name", VlaIdeReadsThroughWord("pdf"), False
    CheckV "sop1: .PDF in capitals does not either", VlaIdeReadsThroughWord("PDF"), False
    CheckV "sop1: .DOCX in capitals still goes to Word", VlaIdeReadsThroughWord("DOCX"), True
    CheckV "sop1: .txt does not", VlaIdeReadsThroughWord("txt"), False
    CheckV "sop1: .en does not", VlaIdeReadsThroughWord("en"), False
    CheckV "sop1: a page of pictures has no readable text", _
           VlaIdeHasReadableText(Chr$(1) & vbCr & Chr$(12) & Chr$(1) & vbCr), False
    CheckV "sop1: a table of pictures has none either", _
           VlaIdeHasReadableText(Chr$(1) & Chr$(7) & Chr$(7) & vbCr), False
    CheckV "sop1: whitespace alone is not text", _
           VlaIdeHasReadableText(" " & vbTab & vbCrLf & ChrW$(160)), False
    CheckV "sop1: an empty document is not text", VlaIdeHasReadableText(""), False
    CheckV "sop1: one letter is text", VlaIdeHasReadableText(Chr$(1) & vbCr & "a" & vbCr), True
    CheckV "sop1: a document of only notes is still text", _
           VlaIdeHasReadableText("# a note" & vbCr), True
End Sub

' ---------------------------------------------------------------------
'  SOP.6: the <Frazaro> tag's pre-scan, VlaIdeFrazaroSections - the part
'  of Load and Reload that decides which of a document's lines are its
'  program. Every case runs with the release and the languages pinned
'  (0.6.2; English and Spanish), so no pin depends on the machine. A "|"
'  in a case is a line break. TagRows is everything the sheet would get;
'  TagProgram leaves out the rows saying where the program came from.
'  Both return a refusal as "REFUSED: <message>" rather than raising, so
'  one wrong case reports itself and the run goes on.
' ---------------------------------------------------------------------
Private Sub TestIdeTags()
    ' No tag: nothing changes.
    CheckV "sop6: no tag - the document comes back exactly as it went in", _
           TagRows("Weekly report|Work on sheet ""Sales"".|Fit all columns."), _
           "Weekly report|Work on sheet ""Sales"".|Fit all columns."
    CheckV "sop6: no tag - and says it found none", TagFound("Weekly report|Fit all columns."), False
    CheckV "sop6: a sentence that mentions the tag is not one", _
           TagRows("<Frazaro> marks the part that runs.|Fit all columns."), _
           "<Frazaro> marks the part that runs.|Fit all columns."
    CheckV "sop6: a longer name is not the tag", TagRows("<Frazaros>|Fit all columns."), "<Frazaros>|Fit all columns."
    CheckV "sop6: a tag inside a note is not one", _
           TagRows("# put <Frazaro> above the steps|Fit all columns."), "# put <Frazaro> above the steps|Fit all columns."

    ' Sections.
    CheckV "sop6: only the section is read, under a row saying so", _
           TagRows("Expense run|<Frazaro>|Fit all columns.|</Frazaro>|Revision history"), _
           "# From ""t.txt"": Frazaro read only the <Frazaro> section on lines 2-4, and left out the document's other 2 lines.|Fit all columns."
    CheckV "sop6: and says it found one", TagFound("Expense run|<Frazaro>|Fit all columns.|</Frazaro>"), True
    CheckV "sop6: any case, and spaces inside and around", _
           TagRows("  < FRAZARO >  |Fit all columns.|" & vbTab & "</frazaro >"), _
           "# From ""t.txt"": Frazaro read only the <Frazaro> section on lines 1-3.|Fit all columns."
    CheckV "sop6: an opener with no closer runs to the end", _
           TagRows("Notes for people.|<Frazaro>|Fit all columns.|Freeze top row."), _
           "# From ""t.txt"": Frazaro read only the <Frazaro> section from line 2 to the end, and left out the document's other line.|Fit all columns.|Freeze top row."
    CheckV "sop6: two sections, and the boundary between them is a blank line", _
           TagRows("a|<Frazaro>|Fit all columns.|</Frazaro>|b|<Frazaro>|Freeze top row.|</Frazaro>"), _
           "# From ""t.txt"": Frazaro read only the 2 <Frazaro> sections (on lines 2-4 and on lines 6-8), and left out the document's other 2 lines.|Fit all columns.||Freeze top row."
    CheckV "sop6: three sections, the last left open", _
           TagRows("<Frazaro>|Fit all columns.|</Frazaro>|<Frazaro>|Freeze top row.|</Frazaro>|<Frazaro>|Fit all columns."), _
           "# From ""t.txt"": Frazaro read only the 3 <Frazaro> sections (on lines 1-3, on lines 4-6 and from line 7 to the end).|Fit all columns.||Freeze top row.||Fit all columns."
    CheckV "sop6: blank lines are not counted as left out", _
           TagRows("a||<Frazaro>|Fit all columns.|</Frazaro>||"), _
           "# From ""t.txt"": Frazaro read only the <Frazaro> section on lines 3-5, and left out the document's other line.|Fit all columns."
    CheckV "sop6: a tag's contents get a row of their own, in the order written", _
           TagRows("<Frazaro 0.6.2 espanol period=""Q3"" year=2026 (audited Sep. 30 2026)>|Put {period} into cell A1.|</Frazaro>"), _
           "# From ""t.txt"": Frazaro read only the <Frazaro> section on lines 1-3.|# The section on lines 1-3: Frazaro 0.6.2; espanol; period = ""Q3""; year = 2026; (audited Sep. 30 2026)|Put ""Q3"" into cell A1."

    ' Values: each goes in as the one literal it would be typed as.
    CheckV "sop6: a quoted value goes into an instruction as text", _
           TagProgram("<Frazaro period=""Q3"">|Work on sheet {period}.|</Frazaro>"), "Work on sheet ""Q3""."
    CheckV "sop6: a number goes in as a number", _
           TagProgram("<Frazaro n=21>|Count r from 2 to {n}:|</Frazaro>"), "Count r from 2 to 21:"
    CheckV "sop6: thousands commas are read as a sentence reads them", _
           TagProgram("<Frazaro amount=1,500>|Set total to {amount}.|</Frazaro>"), "Set total to 1500."
    CheckV "sop6: a negative decimal is a number", _
           TagProgram("<Frazaro rate=-0.25>|Set r to {rate}.|</Frazaro>"), "Set r to -0.25."
    CheckV "sop6: a leading zero stays exactly as typed", _
           TagProgram("<Frazaro cc=0450>|Set c to {cc}.|</Frazaro>"), "Set c to 0450."
    CheckV "sop6: an unquoted value that is not a number is text", _
           TagProgram("<Frazaro v=0.6.1>|Show {v}.|</Frazaro>"), "Show ""0.6.1""."
    CheckV "sop6: a quoted number stays text", _
           TagProgram("<Frazaro year=""2026"">|Show {year}.|</Frazaro>"), "Show ""2026""."
    CheckV "sop6: 1,50 is not a number", _
           TagProgram("<Frazaro x=1,50>|Show {x}.|</Frazaro>"), "Show ""1,50""."
    CheckV "sop6: inside a quoted string, a value is its text", _
           TagProgram("<Frazaro week=""Week 39"">|Show ""Total for {week}"".|</Frazaro>"), "Show ""Total for Week 39""."
    CheckV "sop6: inside a string, a number keeps its commas", _
           TagProgram("<Frazaro amount=1,500>|Show ""Paid {amount} today"".|</Frazaro>"), "Show ""Paid 1,500 today""."
    CheckV "sop6: a quote inside a value is doubled, in an instruction and in a string", _
           TagProgram("<Frazaro who=""the """"A"""" team"">|Show {who}.|Show ""Hi {who}"".|</Frazaro>"), _
           "Show ""the """"A"""" team"".|Show ""Hi the """"A"""" team""."
    CheckV "sop6: a value with a full stop cannot end the sentence", _
           TagProgram("<Frazaro p=""Q3. Final"">|Work on sheet {p}.|</Frazaro>"), "Work on sheet ""Q3. Final""."
    CheckV "sop6: a value with a # cannot start a note", _
           TagProgram("<Frazaro c=""#1"">|Show {c}.|</Frazaro>"), "Show ""#1""."

    ' Braces: filled only where the line would otherwise read them.
    CheckV "sop6: a doubled brace is the brace itself", _
           TagProgram("<Frazaro a=1>|Show ""{{a}}"".|</Frazaro>"), "Show ""{a}""."
    CheckV "sop6: a lone closing brace is only a brace", _
           TagProgram("<Frazaro a=1>|Show ""a}b"".|</Frazaro>"), "Show ""a}b""."
    CheckV "sop6: after a #, the rest of the line is left as written", _
           TagProgram("<Frazaro a=1>|Put {a} into cell A1. # from {a}|</Frazaro>"), "Put 1 into cell A1. # from {a}"
    CheckV "sop6: inside a 'Sheet name'! reference, a value is its text", _
           TagProgram("<Frazaro q=Q1>|Put 1 into '{q} Data'!A1.|</Frazaro>"), "Put 1 into 'Q1 Data'!A1."
    CheckV "sop6: a raw VLA form is the Lisp layer's, braces and all", _
           TagProgram("<Frazaro a=1>|(show (interpolate ""{x}"" :x 5))|Put {a} into cell A1.|</Frazaro>"), _
           "(show (interpolate ""{x}"" :x 5))|Put 1 into cell A1."
    CheckV "sop6: however many rows the form takes", _
           TagProgram("<Frazaro a=1>|(show|  (interpolate ""{x}"" :x 5))|Put {a} into cell A1.|</Frazaro>"), _
           "(show|  (interpolate ""{x}"" :x 5))|Put 1 into cell A1."
    CheckV "sop6: a string that runs onto the next row is still a string", _
           TagProgram("<Frazaro a=1>|Show ""one {a}|two {a}"".|</Frazaro>"), "Show ""one 1|two 1""."
    CheckV "sop6: a bare section is read exactly as the whole document would be", _
           TagProgram("<Frazaro>|Show ""{a}"".|</Frazaro>"), "Show ""{a}""."
    CheckV "sop6: so is a section whose tag gives no values", _
           TagProgram("<Frazaro (reviewed)>|Show ""{a}"".|</Frazaro>"), "Show ""{a}""."

    ' Names, versions, languages.
    CheckV "sop6: names are matched without case", _
           TagProgram("<Frazaro Period=""Q3"">|Put {PERIOD} into cell A1.|</Frazaro>"), "Put ""Q3"" into cell A1."
    CheckV "sop6: an unused value is fine", _
           TagProgram("<Frazaro a=1 b=2>|Put {a} into cell A1.|</Frazaro>"), "Put 1 into cell A1."
    CheckV "sop6: spaces around = are fine", _
           TagProgram("<Frazaro a = 1>|Put {a} into cell A1.|</Frazaro>"), "Put 1 into cell A1."
    CheckV "sop6: a hyphen in a name", _
           TagProgram("<Frazaro cost-center=""0450"">|Show {cost-center}.|</Frazaro>"), "Show ""0450""."
    CheckV "sop6: the running version is enough", TagProgram("<Frazaro 0.6.2>|Fit all columns."), "Fit all columns."
    CheckV "sop6: an older version is enough", TagProgram("<Frazaro 0.5.9>|Fit all columns."), "Fit all columns."
    CheckV "sop6: a language this Frazaro has", TagProgram("<Frazaro espanol>|Fit all columns."), "Fit all columns."
    CheckV "sop6: a language in its own spelling", _
           TagProgram("<Frazaro Espa" & ChrW$(241) & "ol>|Fit all columns."), "Fit all columns."

    ' Refusals: each names the file and the line, and nothing is poured.
    CheckTagRefused "sop6: a second opener inside an open section is refused, naming both lines", _
        "<Frazaro>|Fit all columns.|<Frazaro>|Freeze top row.", _
        "line 3: this <Frazaro> starts a new section while the one started on line 1"
    CheckTagRefused "sop6: a closer with no opener is refused", _
        "Fit all columns.|</Frazaro>", "line 2: </Frazaro> ends a section, but no <Frazaro>"
    CheckTagRefused "sop6: so is a second closer", _
        "<Frazaro>|Fit all columns.|</Frazaro>|</Frazaro>", "line 4: </Frazaro> ends a section"
    CheckTagRefused "sop6: a tag with no > is refused", _
        "<Frazaro period=""Q3""|Fit all columns.", "it never closes with >"
    CheckTagRefused "sop6: a closing tag holds only its name", _
        "<Frazaro>|Fit all columns.|</Frazaro period=1>", "a closing tag holds nothing but its name"
    CheckTagRefused "sop6: a tag cannot close itself", "<Frazaro/>|Fit all columns.", "cannot close itself"
    CheckTagRefused "sop6: a bare word Frazaro does not know is refused", _
        "<Frazaro approved>|Fit all columns.", "does not know the word 'approved'"
    CheckTagRefused "sop6: and the refusal shows it as a note", _
        "<Frazaro approved>|Fit all columns.", "(approved)"
    CheckTagRefused "sop6: a quoted name on its own is kept for later", _
        "<Frazaro ""Month-end close"">|Fit all columns.", "a quoted name on its own in a tag, like ""Month-end close"""
    CheckTagRefused "sop6: a value's name starts with a letter", _
        "<Frazaro 2x=1>|Fit all columns.", "'2x' cannot name a value"
    CheckTagRefused "sop6: a value with a bracket needs quotes", _
        "<Frazaro week=Week(39)>|Fit all columns.", "the value of week needs double quotes"
    CheckTagRefused "sop6: so does a value in single quotes", _
        "<Frazaro p='Q3'>|Fit all columns.", "the value of p needs double quotes"
    CheckTagRefused "sop6: a name with no value is refused", _
        "<Frazaro a=>|Fit all columns.", "a= has no value after the ="
    CheckTagRefused "sop6: the same value twice is refused, whatever its case", _
        "<Frazaro a=1 A=2>|Fit all columns.", "gives the value A twice"
    CheckTagRefused "sop6: two versions are refused", _
        "<Frazaro 0.6.1 0.6.2>|Fit all columns.", "gives a Frazaro version twice"
    CheckTagRefused "sop6: two languages are refused", _
        "<Frazaro english espanol>|Fit all columns.", "gives a language twice"
    CheckTagRefused "sop6: a version is three numbers", _
        "<Frazaro 0.6>|Fit all columns.", "0.6 is not a Frazaro version"
    CheckTagRefused "sop6: a version newer than this Frazaro is refused", _
        "<Frazaro 0.7.0>|Fit all columns.", "needs Frazaro 0.7.0 or later, and this copy is Frazaro 0.6.2"
    CheckTagRefused "sop6: a language this Frazaro lacks is refused", _
        "<Frazaro deutsche>|Fit all columns.", "written for the deutsche phrasebook"
    CheckTagRefused "sop6: a note must close", _
        "<Frazaro (audited>|Fit all columns.", "a note that opens with ( never closes with )"
    CheckTagRefused "sop6: a quoted value must close", _
        "<Frazaro a=""Q3>|Fit all columns.", "a quote that opens a value never closes"
    CheckTagRefused "sop6: a placeholder names one of its own section's values", _
        "<Frazaro a=1>|Put {a} into cell A1.|</Frazaro>|<Frazaro b=2>|Put {a} into cell A2.|</Frazaro>", _
        "line 5: {a} is not one of this section's values - the tag on line 4 gives b"
    CheckTagRefused "sop6: the refusal lists every value the tag gives", _
        "<Frazaro a=1 b=2 c=3>|Put {d} into cell A1.", "gives a, b and c"
    CheckTagRefused "sop6: a placeholder must close", _
        "<Frazaro a=1>|Put {a into cell A1.", "never closes it"
    CheckTagRefused "sop6: a placeholder must have a name", _
        "<Frazaro a=1>|Show ""{}"".", "no name between them"
    CheckTagRefused "sop6: a placeholder holds only a name", _
        "<Frazaro a=1>|Show ""{a b}"".", "{a b} holds something that is not a value's name"
    CheckTagRefused "sop6: an apostrophe cannot go inside a 'Sheet name'! reference", _
        "<Frazaro q=""O'Brien"">|Put 1 into '{q}'!A1.", "the value of q contains an apostrophe"
    CheckTagRefused "sop6: sections with nothing in them are refused", _
        "a|<Frazaro>||</Frazaro>|b", "have no instructions in them"
    CheckTagRefused "sop6: every refusal names the file and the line", _
        "a|b|<Frazaro approved>", "t.txt, line 3"
End Sub

Private Function TagRows(ByVal text As String) As String
    Dim found As Boolean
    Dim r As String
    On Error Resume Next
    r = VlaIdeFrazaroSections(Replace(text, "|", vbLf), "t.txt", "0.6.2", "english espanol", found)
    If Err.Number <> 0 Then r = "REFUSED: " & Err.Description
    On Error GoTo 0
    TagRows = Replace(r, vbLf, "|")
End Function

Private Function TagProgram(ByVal text As String) As String
    Dim parts() As String
    parts = Split(TagRows(text), "|")
    Dim r As String
    Dim kept As Long
    Dim ln As String
    Dim i As Long
    For i = LBound(parts) To UBound(parts)
        ln = parts(i)
        If Left$(ln, 7) <> "# From " Then
            If Left$(ln, 14) <> "# The section " Then
                If kept > 0 Then r = r & "|"
                r = r & ln
                kept = kept + 1
            End If
        End If
    Next i
    TagProgram = r
End Function

Private Function TagFound(ByVal text As String) As Boolean
    Dim found As Boolean
    Dim r As String
    On Error Resume Next
    r = VlaIdeFrazaroSections(Replace(text, "|", vbLf), "t.txt", "0.6.2", "english espanol", found)
    On Error GoTo 0
    TagFound = found
End Function

Private Sub CheckTagRefused(ByVal name As String, ByVal text As String, ByVal wantFrag As String)
    Dim got As String
    got = TagRows(text)
    Report name, Left$(got, 9) = "REFUSED: " And InStr(1, got, wantFrag, vbTextCompare) > 0, "got: " & got
End Sub

' ---------------------------------------------------------------------
'  V5: the ribbon contract. VlaRibbonXml (VLA_Build) and the
'  VlaRibbonAction dispatcher (VLA_IDE) meet only inside Excel's
'  ribbon loader, which fails SILENTLY on a mismatch - so the pins
'  hold the two ends together here instead: every button id the XML
'  declares must be one the dispatcher's Select Case knows, and
'  every button (fifteen now, with IN.6's Interpret/Interpret and
'  Trace, IN.4's Show Compiled VBA, DI.2 Pass 3's Register for
'  Auto-Load, and DI.2 Pass 4's Uninstall Frazaro) must ride the one
'  callback. Twenty as of this session's Lint VLA button (owner
'  request - VLA_Lint.VlaLintFormat, on demand, over any .vla file).
'  Twenty-two with GO.6's own Load Phrasebook button.
'  (Requires VLA_Build in
'  the dev project, which the build flow already assumes.)
' ---------------------------------------------------------------------
' ---------------------------------------------------------------------
'  V5.2: the Undo target scan, pinned against the first field report
'  - a screenshot of the Undo dialog naming phantom sheets minted
'  from comment prose ("and", "already", "the") and from a raw VLA
'  row's set! (the ! scanner checked only its left flank). Every
'  phantom class from that screenshot is a pin here; the legitimate
'  reaches are pinned beside them so the fix cannot overcorrect.
' ---------------------------------------------------------------------
Private Sub TestUndoScan()
    CheckV "scan: a sentence target is found", VlaIdeScanTargets("Go to sheet Data."), "data"
    CheckV "scan: comment prose mints no targets", _
           VlaIdeScanTargets("# fails at the missing sheet and runs" & vbLf & "# the sheet already exists" & vbLf & "# removes a sheet the run created"), ""
    CheckV "scan: a commented-out Go to is inactive", VlaIdeScanTargets("# Go to sheet Ghost."), ""
    CheckV "scan: a raw VLA set! is punctuation, not a sheet", VlaIdeScanTargets("(set! (range " & Chr$(34) & "h25" & Chr$(34) & ") 5)"), ""
    CheckV "scan: qualified reference still found", VlaIdeScanTargets("Put 1 into cell Output!H16."), "output"
    CheckV "scan: spaced sheet qualifier keeps its case", VlaIdeScanTargets("Put 1 into cell 'Q1 Data'!A1."), "Q1 Data"
    CheckV "scan: Add sheet called chains to the quoted name", VlaIdeScanTargets("Add sheet called " & Chr$(34) & "Report" & Chr$(34) & "."), "Report"
    ' AXM.14 (slice 2): a program whose text begins with the letters
    ' "sheet". The scan asked for the character before the text's first
    ' and stopped, so a Run of "Sheet1!A1 must equal Sheet1!A2." never began.
    CheckV "scan: a program whose first word is a sheet's name", VlaIdeScanTargets("Sheet1!A1 must equal Sheet1!A2."), "sheet1"
    CheckV "scan: and the rows under it are read as ever", _
           VlaIdeScanTargets("Sheet1!A1 must equal Sheet1!A2." & vbLf & "Go to sheet Summary."), "summary,sheet1"
    CheckV "scan: the word sheet first, and its name", VlaIdeScanTargets("Sheet Summary is the one to read."), "summary"
    CheckV "scan: the word alone, and a longer word that begins with it, name nothing", _
           VlaIdeScanTargets("sheet") & "|" & VlaIdeScanTargets("Sheets are fun."), "|"
End Sub

' ---------------------------------------------------------------------
'  U.19: a failed Undo snapshot leaves nothing behind. The copy, the
'  roll-back and the Run stopping need a live workbook; the pure half
'  is pinned here - how the copy is FOUND (by the name that is new,
'  never by where Excel put it), which scanned names could be sheets
'  at all (a tombstone for a name no sheet can have failed its rename
'  every time, and would now stop the Run), and the refusal's words.
' ---------------------------------------------------------------------
Private Sub TestUndoSnapshotSafety()
    Dim priorNames As Collection
    Dim afterNames As Collection
    Dim added As Collection
    Dim cnt As Long
    Dim firstAdded As String
    Set priorNames = U19NameList("Output", "gp1", "VLAd_gp1_Output")
    Set afterNames = U19NameList("Output", "gp1", "gp1 (2)", "VLAd_gp1_Output")
    Set added = VlaIdeAddedSheetNames(priorNames, afterNames)
    cnt = added.Count
    firstAdded = ""
    If cnt > 0 Then firstAdded = CStr(added.Item(1))
    CheckV "undo snapshot: the copy is the new name, not the last tab", cnt & "|" & firstAdded, "1|gp1 (2)"
    Set afterNames = U19NameList("output", "GP1", "VLAd_gp1_Output")
    CheckV "undo snapshot: a name differing only in case is not new", VlaIdeAddedSheetNames(priorNames, afterNames).Count, 0
    Set afterNames = U19NameList("Output", "gp1", "gp1 (2)", "Sheet4", "VLAd_gp1_Output")
    CheckV "undo snapshot: two new sheets are counted, never guessed between", VlaIdeAddedSheetNames(priorNames, afterNames).Count, 2

    CheckV "sheet name: an ordinary name can be a sheet", VlaIdeCanBeSheetName("Q1 Data"), True
    CheckV "sheet name: an inner apostrophe is allowed", VlaIdeCanBeSheetName("O'Brien"), True
    CheckV "sheet name: 31 characters is the limit", VlaIdeCanBeSheetName(String$(31, "a")), True
    CheckV "sheet name: 32 characters is too long", VlaIdeCanBeSheetName(String$(32, "a")), False
    CheckV "sheet name: empty is not a name", VlaIdeCanBeSheetName(""), False
    CheckV "sheet name: a slash cannot be in one", VlaIdeCanBeSheetName("Q1/Q2"), False
    CheckV "sheet name: nor a colon", VlaIdeCanBeSheetName("a:b"), False
    CheckV "sheet name: nor a bracket", VlaIdeCanBeSheetName("[x]"), False
    CheckV "sheet name: nor a leading apostrophe", VlaIdeCanBeSheetName("'x"), False
    CheckV "sheet name: nor a trailing apostrophe", VlaIdeCanBeSheetName("x'"), False
    CheckV "sheet name: History is reserved, in any case", VlaIdeCanBeSheetName("history"), False
    ' The live shape: quoted text the scan reads as a qualified reference.
    Dim scanned As String
    scanned = VlaIdeScanTargets("Put " & Chr$(34) & "see 'Q1/Q2'!A1" & Chr$(34) & " into cell B2.")
    CheckV "sheet name: the scan still offers Q1/Q2 from quoted text", scanned, "Q1/Q2"
    CheckV "sheet name: and Q1/Q2 is no target, so no tombstone is tried", VlaIdeCanBeSheetName(scanned), False

    Dim d As String
    Dim msgSource As String
    On Error Resume Next
    VLA_Messages.RaiseMsg "ide-undo-snapshot-failed", "program", "Frazaro (gp1)", "sheet", "gp1", "reason", "That name is already taken."
    d = Err.Description
    msgSource = Err.Source
    Err.Clear
    On Error GoTo 0
    Report "undo snapshot: the refusal names the program, the sheet and Excel's words", _
           InStr(d, "'Frazaro (gp1)' has not run.") > 0 And InStr(d, "the sheet 'gp1' (That name is already taken.)") > 0, d
    Report "undo snapshot: the refusal says nothing ran and nothing was left, from VLA-IDE", _
           InStr(d, "None of the program's sentences ran, and nothing Frazaro made for Undo was left behind.") > 0 _
           And InStr(d, "{") = 0 And msgSource = "VLA-IDE", d & " [" & msgSource & "]"
    On Error Resume Next
    VLA_Messages.RaiseMsg "ide-undo-snapshot-failed-copies-left", "program", "Frazaro (gp1)", "sheet", "gp1", "reason", "x", "left", "'gp1 (2)'"
    d = Err.Description
    Err.Clear
    On Error GoTo 0
    Report "undo snapshot: a roll-back that could not finish names what is left and how to clear it", _
           InStr(d, "these sheets it had made for Undo: 'gp1 (2)'. Delete them") > 0 And InStr(d, "{") = 0, d
    On Error Resume Next
    VLA_Messages.RaiseMsg "ide-undo-snapshot-copy-not-found", "count", "2"
    d = Err.Description
    Err.Clear
    On Error GoTo 0
    Report "undo snapshot: an unidentifiable copy says how many sheets appeared", _
           InStr(d, "2 new sheets appeared where one was expected") > 0, d
End Sub

' ---------------------------------------------------------------------
'  U.22 and U.23: the Undo bookkeeping, pinned by name. Excel compares
'  sheet names without case, so a snapshot's tag is compared the same
'  way (U.22): a program whose tab was re-cased must still own, sweep
'  and undo its copies, and two programs whose tags differ only in case
'  share every snapshot name, so they must be refused. The sweep before
'  a Run's copies exist keeps that program's previous Undo (U.23) and
'  removes only orphans and its own interrupted staging; the sweep once
'  they exist removes the rest. (U.21's restore finds its copy through
'  VlaIdeAddedSheetNames, pinned above.)
' ---------------------------------------------------------------------
Private Sub TestUndoSnapshotNames()
    CheckV "snapshot kind: an Undo copy", VlaIdeSnapshotKind("VLAu_Main_Output"), "u"
    CheckV "snapshot kind: a tombstone, in any case", VlaIdeSnapshotKind("vlad_main_x"), "d"
    CheckV "snapshot kind: a staged copy", VlaIdeSnapshotKind("VLAn_Q1_x"), "n"
    CheckV "snapshot kind: the log is not a snapshot", VlaIdeSnapshotKind("VLA_Log"), ""
    CheckV "snapshot kind: nor an edition sheet", VlaIdeSnapshotKind("VLAe_Source"), ""
    CheckV "snapshot kind: nor a person's sheet", VlaIdeSnapshotKind("Output"), ""
    CheckV "snapshot tag: the part before the next underscore", VlaIdeSnapshotTag("VLAu_Main_Output"), "Main"
    CheckV "snapshot tag: the sheet part may hold spaces", VlaIdeSnapshotTag("VLAd_gp1_Q1 Data"), "gp1"
    CheckV "snapshot tag: a pre-tag legacy name has none", VlaIdeSnapshotTag("VLAu_Output"), ""
    CheckV "snapshot tag: an empty tag is none", VlaIdeSnapshotTag("VLAu__x"), ""
    CheckV "snapshot tag: a sheet that is no snapshot has none", VlaIdeSnapshotTag("Data_2024_x"), ""
    CheckV "tags: case alone does not make two tags", VlaIdeTagsMatch("GP1", "gp1"), True
    CheckV "tags: a longer tag is a different tag", VlaIdeTagsMatch("gp1", "gp10"), False
    CheckV "tags: no tag matches nothing", VlaIdeTagsMatch("", "gp1"), False

    Dim knownTags As Collection
    Set knownTags = New Collection
    knownTags.Add "1", "U22A"
    knownTags.Add "1", "Other"
    CheckV "sweep before the copies: the previous Undo stays, even re-cased", VlaIdeSweepsSnapshot("VLAu_u22a_x", "U22A", knownTags, False), False
    CheckV "sweep before the copies: the previous tombstone stays too", VlaIdeSweepsSnapshot("VLAd_U22A_Output", "U22A", knownTags, False), False
    CheckV "sweep before the copies: an interrupted staging goes", VlaIdeSweepsSnapshot("VLAn_U22A_x", "U22A", knownTags, False), True
    CheckV "sweep once the copies exist: the previous Undo goes", VlaIdeSweepsSnapshot("VLAu_u22a_x", "U22A", knownTags, True), True
    CheckV "sweep: another live program's copy is never touched", VlaIdeSweepsSnapshot("VLAu_Other_x", "U22A", knownTags, True), False
    CheckV "sweep: another live program's staging is never touched", VlaIdeSweepsSnapshot("VLAn_Other_x", "U22A", knownTags, True), False
    CheckV "sweep: a copy whose program is gone is an orphan", VlaIdeSweepsSnapshot("VLAu_Gone_x", "U22A", knownTags, False), True
    CheckV "sweep: a legacy name is an orphan", VlaIdeSweepsSnapshot("VLAu_Output", "U22A", knownTags, False), True
    CheckV "sweep: the log is not a snapshot", VlaIdeSweepsSnapshot("VLA_Log", "U22A", knownTags, True), False
End Sub

' ---------------------------------------------------------------------
'  U.32: Undo's roster. Before a Run, TakeRunSnapshot records every
'  worksheet's name and visibility in tab order and the active sheet on
'  the Run's own marker sheet (VLAs_<tag>_Sheets, a fourth snapshot kind
'  beside the copies, the tombstones and the staging); at Undo, once the
'  copies and tombstones are done, PutBackLastRun shows, moves, hides
'  and activates what the roster says. The record's parse, the plan -
'  which acts, in which order, and none when nothing differs - and the
'  dialog's words are pure, pinned here. The snapshot's scan also reads
'  the helper rows a raw program can hold, so a renamed sheet's old name
'  is copied and its new name tombstoned, as for the sentence.
' ---------------------------------------------------------------------
Private Sub TestUndoRoster()
    ' The kind, the tag and the sweep.
    CheckV "roster: a roster sheet is the fourth snapshot kind", VlaIdeSnapshotKind("VLAs_Main_Sheets"), "s"
    CheckV "roster: in any case", VlaIdeSnapshotKind("vlas_gp1_sheets"), "s"
    CheckV "roster: its tag is the program's", VlaIdeSnapshotTag("VLAs_Main_Sheets"), "Main"
    Dim knownTags As Collection
    Set knownTags = New Collection
    knownTags.Add "1", "U32"
    knownTags.Add "1", "Other"
    CheckV "roster: the previous Run's roster stays until the new copies exist", VlaIdeSweepsSnapshot("VLAs_u32_Sheets", "U32", knownTags, False), False
    CheckV "roster: and goes once they do", VlaIdeSweepsSnapshot("VLAs_u32_Sheets", "U32", knownTags, True), True
    CheckV "roster: a roster whose program is gone is an orphan", VlaIdeSweepsSnapshot("VLAs_Gone_Sheets", "U32", knownTags, False), True
    CheckV "roster: another live program's roster is never touched", VlaIdeSweepsSnapshot("VLAs_Other_Sheets", "U32", knownTags, True), False

    ' The record's parse.
    Dim recRows As Collection
    Dim activeName As String
    Dim why As String
    why = VlaIdeRosterParse("Frazaro.Undo:1" & vbLf & "active:Frazaro" & vbLf & "visible:Frazaro" & vbLf & "hidden:Q1 Data" & vbLf & "very hidden:VLAr_Source" & vbLf, recRows, activeName)
    CheckV "roster parse: a roster reads", why, ""
    CheckV "roster parse: the active sheet", activeName, "Frazaro"
    CheckV "roster parse: the rows in order, a trailing line break ignored", U32Join(recRows), "visible:Frazaro|hidden:Q1 Data|very hidden:VLAr_Source"
    why = VlaIdeRosterParse("Frazaro.Undo:1" & vbCrLf & "active:A" & vbCrLf & "visible:A", recRows, activeName)
    CheckV "roster parse: CRLF reads the same", why & "|" & U32Join(recRows), "|visible:A"
    CheckV "roster parse: empty text is said", VlaIdeRosterParse("", recRows, activeName), "it is empty"
    why = VlaIdeRosterParse("hello" & vbLf & "active:A", recRows, activeName)
    Report "roster parse: a first line that is not Frazaro's is said", InStr(why, "first line is 'hello'") > 0, why
    why = VlaIdeRosterParse("Frazaro.Undo:1" & vbLf & "visible:A", recRows, activeName)
    Report "roster parse: a missing active line is said", InStr(why, "second line") > 0, why
    why = VlaIdeRosterParse("Frazaro.Undo:1" & vbLf & "active:A" & vbLf & "visible:A" & vbLf & "gone:B", recRows, activeName)
    Report "roster parse: a row of an unknown shape is said with its line", InStr(why, "line 4 is 'gone:B'") > 0, why
    why = VlaIdeRosterParse("Frazaro.Undo:1" & vbLf & "active:A" & vbLf & "visible:", recRows, activeName)
    Report "roster parse: a row naming no sheet is said", InStr(why, "names no sheet") > 0, why

    ' The plan.
    Dim recd As Collection
    Set recd = U19NameList("visible:A", "visible:B", "visible:C")
    CheckV "roster plan: nothing differs, nothing is decided", U32Plan(recd, "A", U19NameList("visible:A", "visible:B", "visible:C"), "A"), ""
    CheckV "roster plan: a sheet the run hid is shown, then the active sheet made sure of", U32Plan(recd, "A", U19NameList("visible:A", "hidden:B", "visible:C"), "A"), "show:B|activate:A"
    Set recd = U19NameList("visible:A", "hidden:B", "visible:C")
    CheckV "roster plan: a sheet the run showed is hidden again", U32Plan(recd, "A", U19NameList("visible:A", "visible:B", "visible:C"), "A"), "hide:B|activate:A"
    Set recd = U19NameList("visible:A", "visible:B", "visible:C")
    CheckV "roster plan: the order, the first sheet first and each next one after the one before", U32Plan(recd, "A", U19NameList("visible:C", "visible:A", "visible:B"), "A"), "move:A:before:C|move:B:after:A|activate:A"
    CheckV "roster plan: a restored copy at the end goes back after the sheet before it", U32Plan(recd, "A", U19NameList("visible:A", "visible:C", "visible:B"), "A"), "move:B:after:A|activate:A"
    CheckV "roster plan: a sheet not on the roster between two of its sheets changes nothing", U32Plan(recd, "A", U19NameList("visible:A", "visible:X", "visible:B", "visible:C"), "A"), ""
    Set recd = U19NameList("visible:A", "very hidden:V", "visible:B")
    CheckV "roster plan: a very-hidden sheet is left where it is", U32Plan(recd, "A", U19NameList("visible:A", "visible:B", "very hidden:V"), "A"), ""
    CheckV "roster plan: and one the run showed is still left alone", U32Plan(recd, "A", U19NameList("visible:A", "visible:V", "visible:B"), "A"), ""
    Set recd = U19NameList("visible:A", "visible:B")
    CheckV "roster plan: a sheet gone with no copy is reported, never made", U32Plan(recd, "A", U19NameList("visible:A"), "A"), "missing:B|activate:A"
    CheckV "roster plan: the active sheet alone", U32Plan(recd, "A", U19NameList("visible:A", "visible:B"), "B"), "activate:A"
    CheckV "roster plan: the active sheet is shown before it is made active", U32Plan(recd, "A", U19NameList("hidden:A", "visible:B"), "B"), "show:A|activate:A"
    CheckV "roster plan: an active sheet that is gone is only reported", U32Plan(recd, "B", U19NameList("visible:A"), "A"), "missing:B"
    CheckV "roster plan: an active sheet recorded hidden is never activated", U32Plan(U19NameList("visible:A", "hidden:B"), "B", U19NameList("visible:A", "hidden:B"), "A"), ""
    CheckV "roster plan: names compare without case", U32Plan(U19NameList("visible:data"), "data", U19NameList("visible:DATA"), "DATA"), ""
    Set recd = U19NameList("visible:A", "hidden:B", "visible:C")
    CheckV "roster plan: a hidden sheet a move needs is lifted for the move and dropped after it", U32Plan(recd, "A", U19NameList("visible:A", "visible:C", "hidden:B"), "A"), "lift:B|move:B:after:A|drop:B|activate:A"
    Set recd = U19NameList("visible:A", "hidden:B", "visible:C", "visible:D")
    CheckV "roster plan: so is a hidden sheet a move lands beside", U32Plan(recd, "A", U19NameList("visible:A", "hidden:B", "visible:D", "visible:C"), "A"), "lift:B|move:C:after:B|drop:B|activate:A"
    Set recd = U19NameList("visible:A", "visible:B", "visible:C", "hidden:D")
    CheckV "roster plan: and every other hidden roster sheet, since Excel places a moved sheet by the visible tabs", _
           U32Plan(recd, "A", U19NameList("visible:B", "visible:A", "visible:C", "hidden:D"), "A"), "lift:D|move:A:before:B|drop:D|activate:A"
    Set recd = U19NameList("visible:A", "visible:B", "visible:C")
    CheckV "roster plan: a sheet a show act shows is not lifted again", U32Plan(recd, "A", U19NameList("hidden:B", "visible:A", "visible:C"), "A"), "show:B|move:A:before:B|activate:A"

    ' The name a restored copy comes back under: a sheet a sentence names
    ' by a bare name is scanned in lower case, and its copy takes the
    ' recorded spelling back.
    Set recd = U19NameList("visible:Sales", "hidden:Q1 Data")
    CheckV "roster spelling: a name scanned in lower case gets the sheet's own spelling back", VlaIdeRosterSpelling(recd, "sales"), "Sales"
    CheckV "roster spelling: a name spelled as recorded is itself", VlaIdeRosterSpelling(recd, "Q1 Data"), "Q1 Data"
    CheckV "roster spelling: a sheet not on the roster has none", VlaIdeRosterSpelling(recd, "Notes"), ""

    ' The words.
    CheckV "roster words: nothing to say is no line", VlaIdeRosterWords("", "", "", "", "", ""), ""
    CheckV "roster words: one line per kind of act, in order", VlaIdeRosterWords("Gamma", "Delta", "Beta", "Frazaro", "Notes", ""), _
           "Shown again: Gamma" & vbCrLf & "Hidden again: Delta" & vbCrLf & "Put back in their place: Beta" & vbCrLf & "Back on sheet: Frazaro" & vbCrLf & "Not put back, the run removed them and Undo had no copy: Notes"
    CheckV "roster words: a record that could not be read is its own line", VlaIdeRosterWords("", "", "", "", "", "the words"), "the words"
    Dim m As String
    m = VlaIdeStopMessage(3, "Go to sheet Q.", "boom", "", "", "Output", "", "Shown again: Data")
    CheckFrags "roster words: the stopped Run's message carries the roster's lines after its two", m, _
               Array("Put back as they were before the run: Output." & vbCrLf & "Shown again: Data" & vbCrLf, "stays as it is.")
    m = VlaIdeStopMessage(3, "Go to sheet Q.", "boom", "", "", "", "", "Hidden again: Data")
    Report "roster words: a stop with only the roster's lines does not say there was nothing to put back", _
           InStr(m, "nothing to put back") = 0 And InStr(m, "Hidden again: Data") > 0, m

    ' The refusal.
    Dim d As String
    On Error Resume Next
    VLA_Messages.RaiseMsg "ide-undo-roster-unreadable", "sheet", "VLAs_Main_Sheets", "why", "its first line is 'x', not Frazaro.Undo:1"
    d = Err.Description
    Err.Clear
    On Error GoTo 0
    Report "roster: an unreadable record is said with its sheet and why, and what was still put back", _
           InStr(d, "on its sheet 'VLAs_Main_Sheets'") > 0 And InStr(d, "(its first line is 'x', not Frazaro.Undo:1)") > 0 And InStr(d, "{") = 0, d

    ' The helper rows the scan reads.
    CheckV "scan: a rename row names the old name and the new", VlaIdeScanTargets("(rename-sheet ""Data"" ""Archive"")"), "Data,Archive"
    CheckV "scan: a named copy names the copy", VlaIdeScanTargets("(copy-sheet-named ""Data"" ""Archive"" ""after"" ""Data"")"), "Archive"
    CheckV "scan: a bare copy names nothing, the copy's name being Excel's", VlaIdeScanTargets("(copy-sheet ""Data"" ""last"" """")"), ""
    CheckV "scan: a move names nothing, the order being the roster's", VlaIdeScanTargets("(move-sheet ""Data"" ""before"" ""Report"")"), ""
    CheckV "scan: hide and show name nothing, the visibility being the roster's", VlaIdeScanTargets("(hide-sheet ""Data"")" & vbLf & "(show-sheet ""Data"")"), ""
    CheckV "scan: a clear names its sheet", VlaIdeScanTargets("(clear-sheet ""Scratch"")"), "Scratch"
    CheckV "scan: a raw delete names its sheet", VlaIdeScanTargets("(delete-sheet ""Old"")"), "Old"
    CheckV "scan: an add names the new sheet", VlaIdeScanTargets("(add-sheet-at ""Report"" ""after"" ""Data"")" & vbLf & "(add-sheet-called ""Scratch"")"), "Report,Scratch"
    CheckV "scan: the runtime call under a macro is read too", VlaIdeScanTargets("(vlarenamesheet ""A"" ""B"")" & vbLf & "(vlacopysheet ""A"" ""last"" """" ""C"")"), "A,B,C"
    CheckV "scan: a name in a variable is not known before the run", VlaIdeScanTargets("(rename-sheet nm ""Archive"")"), "Archive"
    CheckV "scan: a nested form as an argument is stepped over", VlaIdeScanTargets("(rename-sheet (sheet-name 1) ""Archive"")"), "Archive"
    CheckV "scan: a commented-out helper row is inactive", VlaIdeScanTargets("# (rename-sheet ""Data"" ""Archive"")"), ""
    CheckV "scan: the head is matched whole", VlaIdeScanTargets("(copy-sheet-named ""Data"" ""Archive"" ""last"" """")"), "Archive"
    CheckV "scan: the head is matched without case", VlaIdeScanTargets("(Rename-Sheet ""Data"" ""Archive"")"), "Data,Archive"
    CheckV "scan: an escaped quote in a name is read as the reader reads it", VlaIdeScanTargets("(clear-sheet ""Q\""1"")"), "Q""1"
    CheckV "scan: a sentence and a helper row together, one name once", VlaIdeScanTargets("Go to sheet Data." & vbLf & "(rename-sheet ""Data"" ""Archive"")"), "data,Archive"

    ' G-TABS slice 1: the helper rows of a sentence's translation, which
    ' say the name the sentence gives a sheet after "to" or "call it".
    CheckV "scan: with no translation, a rename sentence names the old name alone", VlaIdeScanTargets("Rename sheet Jan to January."), "jan"
    CheckV "scan: its translation names the new name too", _
           VlaIdeScanTargets("Rename sheet Jan to January.", "(sub main ()" & vbLf & "  (rename-sheet ""jan"" ""january""))"), "jan,january"
    CheckV "scan: a named copy's name comes from its translation", _
           VlaIdeScanTargets("Copy sheet Jan and call it Feb.", "(sub main ()" & vbLf & "  (copy-sheet-named ""jan"" ""feb"" ""after"" ""jan""))"), "jan,feb"
    CheckV "scan: a bare copy's translation adds nothing, the copy's name being Excel's", _
           VlaIdeScanTargets("Copy sheet Jan.", "(sub main ()" & vbLf & "  (copy-sheet ""jan"" ""after"" ""jan""))"), "jan"
    CheckV "scan: quoted names keep their capitals from both", _
           VlaIdeScanTargets("Rename sheet ""Jan"" to ""January 2026"".", "(sub main ()" & vbLf & "  (rename-sheet ""Jan"" ""January 2026""))"), "Jan,January 2026"
    CheckV "scan: a macro's definition in the translation is not read, its docstring's parentheses not the form's", _
           VlaIdeScanTargets("Hide sheet Jan.", "(sub main ()" & vbLf & "  (hide-sheet ""jan""))" & vbLf & _
                             "(defmacro (archive) ""copy (the report) aside"" (copy-sheet-named ""Report"" ""Archive"" ""last"" """"))"), "jan"
    CheckV "scan: a definition over several lines is passed over whole, and a form after it is read", _
           VlaIdeScanTargets("Log 1.", "(defmacro (archive)" & vbLf & "  ""a ) in its words""" & vbLf & "  (rename-sheet ""A"" ""B""))" & vbLf & _
                             "(sub main ()" & vbLf & "  (clear-sheet ""Scratch""))"), "Scratch"
    CheckV "scan: a head that only begins like defmacro is a form of the program's", _
           VlaIdeScanTargets("Log 1.", "(defmacros-of ""x"")" & vbLf & "(clear-sheet ""Scratch"")"), "Scratch"
End Sub

' U.32: the plan's rows joined with |, and a collection's.
Private Function U32Plan(recRows As Collection, ByVal recActive As String, curRows As Collection, ByVal curActive As String) As String
    U32Plan = U32Join(VlaIdeRosterPlan(recRows, recActive, curRows, curActive))
End Function

Private Function U32Join(col As Collection) As String
    Dim v As Variant
    Dim r As String
    For Each v In col
        If Len(r) > 0 Then r = r & "|"
        r = r & CStr(v)
    Next
    U32Join = r
End Function

' ---------------------------------------------------------------------
'  U.34: Frazaro's own sheets. Validate's half is VlaIdeSheetRefusal, pure
'  over a translation, the rows written out here: each act the runtime
'  refuses is refused on the row's line and in the runtime's words, a name
'  a row gives too; working on a sheet, writing into it and adding one so
'  called, where the name is one only Frazaro uses; and unprotecting the
'  program's own tab. What places a sheet beside one, reads one or only
'  says the name in a text is let through. Undo's half is the scan, which
'  no longer takes one of Frazaro's own for a target by the word "sheet".
'  TestSheetMacros holds both over the phrasebook's own sentences, and
'  TestUndoOwnTabHost the snapshot and the put-back.
' ---------------------------------------------------------------------
Private Sub TestOwnSheets()
    Dim c As Variant
    Dim parts As Variant
    For Each c In Array("copy-sheet|copy", "move-sheet|move", "rename-sheet|rename", "hide-sheet|hide", "show-sheet|show", _
                        "clear-sheet|clear", "delete-sheet|delete", "vlacopysheet|copy", "vlamovesheet|move", _
                        "vlarenamesheet|rename", "vlahidesheet|hide", "vlashowsheet|show", "vlaclearsheet|clear", _
                        "vladeletesheet|delete", "activate-sheet|work on", "vlaensuresheet|work on")
        parts = Split(CStr(c), "|")
        CheckV "own sheets: a program's tab is refused as the sheet of " & parts(0), _
               OwnSheetSays("(" & parts(0) & " ""Frazaro"")"), OwnSheetAct("Frazaro", CStr(parts(1)))
    Next c

    ' The names a row gives.
    CheckV "own sheets: a sheet may not be renamed to a name Frazaro keeps", OwnSheetSays("(rename-sheet ""Jan"" ""Phrasebook"")"), OwnSheetName("Phrasebook")
    CheckV "own sheets: nor by the runtime call under the macro", OwnSheetSays("(vlarenamesheet ""Jan"" ""VLAu_Main_Jan"")"), OwnSheetName("VLAu_Main_Jan")
    CheckV "own sheets: nor a copy be called one", OwnSheetSays("(copy-sheet-named ""Jan"" ""Trace"" ""after"" ""Jan"")"), OwnSheetName("Trace")
    CheckV "own sheets: the runtime call's name is its fourth argument", OwnSheetSays("(vlacopysheet ""Jan"" ""last"" """" ""Frazaro (Jan)"")"), OwnSheetName("Frazaro (Jan)")
    CheckV "own sheets: nor a sheet added in a place", OwnSheetSays("(add-sheet-at ""Feedback"" ""after"" ""Jan"")"), OwnSheetName("Feedback")
    CheckV "own sheets: nor one added with no place, called as a program's tab is", OwnSheetSays("(add-sheet-called ""Frazaro (Payroll)"")"), OwnSheetName("Frazaro (Payroll)")
    CheckV "own sheets: a row refused for its sheet and for the name it gives says the sheet", _
           OwnSheetSays("(copy-sheet-named ""Frazaro"" ""Trace"" ""after"" ""Frazaro"")"), OwnSheetAct("Frazaro", "copy")

    ' Writing to one.
    CheckV "own sheets: a value put into a cell of any program's tab is refused", _
           OwnSheetSays("(put-into-cell-of-sheet 5 ""b2"" ""frazaro (payroll)"")"), OwnSheetAct("frazaro (payroll)", "write to")
    CheckV "own sheets: and a range copied to one", _
           OwnSheetSays("(copy-range-to-sheet (range ""a1:d10"") ""Frazaro"" ""a1:d10"")"), OwnSheetAct("Frazaro", "write to")
    CheckV "own sheets: parentheses and quotes in the value's texts do not hide the sheet after it", _
           OwnSheetSays("(put-into-cell-of-sheet (vlajoin ""a) (b \"""" #""c"") ""# total) ""b2"" ""Frazaro"")"), OwnSheetAct("Frazaro", "write to")
    For Each c In Array("VLA_Log", "VLAr_Source", "VLAu_Main_Jan", "VLAd_Main_Feb", "VLAn_Main_Jan", "VLAs_Main_Sheets")
        CheckV "own sheets: and into " & c, OwnSheetSays("(put-into-cell-of-sheet 5 ""b2"" """ & c & """)"), OwnSheetAct(CStr(c), "write to")
    Next c
    For Each c In Array("Trace", "Feedback", "Phrasebook", "Generated VBA")
        CheckV "own sheets: a sheet called " & c & " may be a person's own, so it is written to, worked on and added", _
               OwnSheetSays("(put-into-cell-of-sheet 5 ""b2"" """ & c & """)") & OwnSheetSays("(activate-sheet """ & c & """)") & _
               OwnSheetSays("(add-sheet-called """ & c & """)"), ""
        CheckV "own sheets: and refused where the runtime refuses it: " & c, OwnSheetSays("(hide-sheet """ & c & """)"), OwnSheetAct(CStr(c), "hide")
    Next c

    ' The program's own tab, which a Run protects.
    CheckV "own sheets: a program may not unprotect its own tab", _
           OwnSheetSaysFor("Frazaro (Pay)", "(unprotect-sheet (worksheets ""frazaro (pay)"") ""abc"")"), OwnSheetAct("frazaro (pay)", "unprotect")
    CheckV "own sheets: another program's it may, and it may protect either", _
           OwnSheetSays("(unprotect-sheet (worksheets ""Frazaro (Pay)"") ""abc"")") & OwnSheetSays("(protect-sheet (worksheets ""Frazaro"") ""abc"")"), ""

    ' How a row is read.
    CheckV "own sheets: a name in a raw string is read", OwnSheetSays("(hide-sheet #""Frazaro""#)"), OwnSheetAct("Frazaro", "hide")
    CheckV "own sheets: the head and the name are read without case", OwnSheetSays("( Hide-Sheet ""FRAZARO"")"), OwnSheetAct("FRAZARO", "hide")
    CheckV "own sheets: a row over two lines is one row", OwnSheetSays("(rename-sheet ""Jan""" & vbCrLf & "   ""Frazaro"")"), OwnSheetName("Frazaro")
    For Each c In Array("(move-sheet ""Dec"" ""after"" ""Frazaro"")", "(add-sheet-at ""Notes"" ""before"" ""Frazaro"")", _
                        "(copy-sheet ""Jan"" ""after"" ""Frazaro"")", "(set! v (cell-of-sheet ""b2"" ""Frazaro""))", _
                        "(if (sheet-exists ""Frazaro"") (then (log 1)))", "(set-tab-color ""Frazaro"" (vlacolor ""#FF69B4""))", _
                        "(set! (range ""frazaro!b2"") 5)", "(hide-sheet s)", "(hide-sheet (sheet-name))", "(hide-sheet ""My Data"")", _
                        "(hide-sheet ""Frazaro Data"")", "(set! (range ""a1"") ""(hide-sheet \""Frazaro\"")"")", _
                        "(log #""""(hide-sheet ""Frazaro"")""""#)")
        CheckV "own sheets: let through: " & c, OwnSheetSays(CStr(c)), ""
    Next c

    ' Which row.
    Dim ln As Long
    Dim why As String
    why = VlaIdeSheetRefusal("(sub tidy ()" & vbLf & "  (at-line 9" & vbLf & "  (hide-sheet ""Frazaro"")))" & vbLf & _
                             "(sub main ()" & vbLf & "  (at-line 2" & vbLf & "  (show-sheet ""jan""))" & vbLf & _
                             "  (at-line 4" & vbLf & "  (delete-sheet ""VLA_Log"")))", "Frazaro", ln)
    CheckV "own sheets: of two rows the one higher on the sheet is named, though an action's are translated first", ln & ": " & why, "4: " & OwnSheetAct("VLA_Log", "delete")
    why = VlaIdeSheetRefusal("(hide-sheet ""Frazaro"")", "Frazaro", ln)
    CheckV "own sheets: a translation that marks no line says line 0", ln & ": " & why, "0: " & OwnSheetAct("Frazaro", "hide")
    why = VlaIdeSheetRefusal("(sub main ()" & vbLf & "  (at-line 1" & vbLf & "  (hush)))" & vbLf & _
                             "(defmacro (hush) ""hides (one) of ours"" (hide-sheet ""Frazaro""))", "Frazaro", ln)
    CheckV "own sheets: a phrasebook's macro is not a row of the program", ln & ": " & why, "0: "
    CheckV "own sheets: nothing translated, nothing refused", VlaIdeSheetRefusal("", "Frazaro", ln), ""

    ' The runtime's own words, raised before it looks at a workbook.
    Dim d As String
    On Error Resume Next
    VLA_Runtime.VlaAddSheetAt "Frazaro", "last", ""
    d = Err.Description
    Err.Clear
    On Error GoTo 0
    CheckV "own sheets: a kept name is refused in the words a Run would stop with", OwnSheetSays("(add-sheet-at ""Frazaro"" ""last"" """")"), d

    ' Undo's scan.
    CheckV "scan: a sheet placed beside a program's tab names the new sheet alone", VlaIdeScanTargets("Add sheet called Notes after sheet ""Frazaro"".", ""), "notes"
    CheckV "scan: a program's tab that is read is no target", VlaIdeScanTargets("Set v to cell B2 of sheet ""Frazaro (Payroll)"".", ""), ""
    CheckV "scan: nor one a text speaks of", VlaIdeScanTargets("Put ""see sheet Frazaro first"" into cell Data!A1.", ""), "data"
    CheckV "scan: nor the log", VlaIdeScanTargets("Set v to cell B2 of sheet VLA_Log.", ""), ""
    CheckV "scan: a sheet called Feedback may be a person's own, and is one", VlaIdeScanTargets("Put 5 into cell B2 of sheet Feedback.", ""), "feedback"
    CheckV "scan: and so is a program's tab whose cell a reference names", VlaIdeScanTargets("Put 5 into cell 'Frazaro (Payroll)'!B2.", ""), "Frazaro (Payroll)"
    CheckV "scan: a parenthesis in a nested form's text does not move the names after it", _
           VlaIdeScanTargets("(rename-sheet (vlajoin ""a)"" x) ""Archive"")", ""), "Archive"
End Sub

' U.34: what Validate says of one row of a translation, on line 3 of the
' program `programName`, "" when it lets it through; any other line it
' names is said too.
Private Function OwnSheetSaysFor(ByVal programName As String, ByVal row As String) As String
    Dim ln As Long
    OwnSheetSaysFor = VlaIdeSheetRefusal("(sub main ()" & vbCrLf & "  (at-line 3" & vbCrLf & "  " & row & "))", programName, ln)
    If Len(OwnSheetSaysFor) > 0 And ln <> 3 Then OwnSheetSaysFor = "line " & ln & ": " & OwnSheetSaysFor
End Function

Private Function OwnSheetSays(ByVal row As String) As String
    OwnSheetSays = OwnSheetSaysFor("Frazaro", row)
End Function

' U.34: the two refusals, written out.
Public Function OwnSheetAct(ByVal nm As String, ByVal act As String) As String
    OwnSheetAct = "the sheet """ & nm & """ is Frazaro's own - a program tab, its log, or an Undo copy - so a program can't " & act & " it."
End Function

Private Function OwnSheetName(ByVal nm As String) As String
    OwnSheetName = "the name """ & nm & """ is one Frazaro keeps for its own sheets - pick another name."
End Function

' ---------------------------------------------------------------------
'  U.35: what Undo did not reach. A snapshot is called by its prefix, the
'  program's tag and the sheet's name, and Excel allows a name 31
'  characters, so a sheet whose name was longer than the tag left room
'  for had no copy and no marker: it stands under a stand-in now, ~1,
'  which the roster's sheet names (VlaIdeSnapshotNameFits,
'  VlaIdeSnapshotAlias, VlaIdeSnapshotTarget). A finished Run takes away
'  the markers of the sheets it did not make, and VlaIdeMarkedSheet says
'  which sheet a marker is of. And the sheet a sentence works on or goes
'  to was found by the English word "sheet" alone: the scan reads the
'  two rows such a sentence is translated to, in any language.
'  TestUndoReachHost holds the snapshot, the put-back and the markers on
'  a workbook; TestSheetMacros and TestLx14Spanish the sentences.
' ---------------------------------------------------------------------
Private Sub TestUndoReach()
    ' Which names a snapshot's own can hold.
    CheckV "undo reach: 21 characters fit a snapshot's name under the tag Main", VlaIdeSnapshotNameFits(String$(21, "a"), "Main"), True
    CheckV "undo reach: 22 do not", VlaIdeSnapshotNameFits(String$(22, "a"), "Main"), False
    CheckV "undo reach: under a tag of ten letters 15 fit", VlaIdeSnapshotNameFits(String$(15, "a"), "Quarterly1"), True
    CheckV "undo reach: and 16 do not", VlaIdeSnapshotNameFits(String$(16, "a"), "Quarterly1"), False

    ' The stand-ins.
    Dim targets As Collection
    Set targets = New Collection
    targets.Add "Output", VLA_Identity.Fold("Output")
    targets.Add "~2", VLA_Identity.Fold("~2")
    Dim nextNo As Long
    Dim standIn As String
    standIn = VlaIdeSnapshotAlias(targets, nextNo)
    CheckV "undo reach: the first stand-in", standIn, "~1"
    standIn = VlaIdeSnapshotAlias(targets, nextNo)
    CheckV "undo reach: the next passes over one that is a target's own name", standIn, "~3"
    standIn = VlaIdeSnapshotAlias(targets, nextNo)
    CheckV "undo reach: and the count goes on from there", standIn & ", " & nextNo, "~4, 4"
    CheckV "undo reach: a stand-in fits under the longest tag", VlaIdeSnapshotNameFits("~999", "Quarterly1"), True

    ' The sheet a snapshot is of.
    Dim noRows As Collection
    Set noRows = New Collection
    Dim standIns As Collection
    Set standIns = U35Rows("~1:Consolidated Budget FY2026 East|~3:Notes for the Auditors 2026")
    CheckV "undo reach: a stand-in is the sheet the roster names for it", VlaIdeSnapshotTarget("~3", standIns), "Notes for the Auditors 2026"
    CheckV "undo reach: a part no row names is the sheet's own name", VlaIdeSnapshotTarget("Output", standIns), "Output"
    CheckV "undo reach: as every part is where the Run needed no stand-in, or an older Frazaro took the snapshot", _
           VlaIdeSnapshotTarget("~1", noRows), "~1"
    CheckV "undo reach: a row that names no sheet is passed over", VlaIdeSnapshotTarget("~2", U35Rows("~2:|:x|~2|~2:Kept")), "Kept"

    ' The sheet a marker is of.
    CheckV "undo reach: a marker's sheet", VlaIdeMarkedSheet("VLAd_Main_Report", "Main", noRows), "Report"
    CheckV "undo reach: under a stand-in, the sheet the roster names", VlaIdeMarkedSheet("VLAd_Main_~1", "Main", standIns), "Consolidated Budget FY2026 East"
    CheckV "undo reach: read whatever the case of the marker's name", VlaIdeMarkedSheet("vlad_main_Report", "Main", noRows), "Report"
    CheckV "undo reach: a name's own underscore is kept", VlaIdeMarkedSheet("VLAd_Q1_Data_2026", "Q1", noRows), "Data_2026"
    CheckV "undo reach: a copy is no marker, nor the roster, nor a staged sheet", _
           VlaIdeMarkedSheet("VLAu_Main_Report", "Main", noRows) & VlaIdeMarkedSheet("VLAs_Main_Sheets", "Main", noRows) & _
           VlaIdeMarkedSheet("VLAn_Main_Report", "Main", noRows), ""
    CheckV "undo reach: nor another program's marker, nor a person's sheet", _
           VlaIdeMarkedSheet("VLAd_Other_Report", "Main", noRows) & VlaIdeMarkedSheet("Report", "Main", noRows), ""

    ' The scan: the sheet a row works on or goes to.
    CheckV "scan: the sheet a translated row works on, whatever language its sentence was written in", _
           VlaIdeScanTargets("Trabaja en la hoja ""Datos"".", "(begin (vlaensuresheet ""Datos"") (activate-sheet ""Datos""))"), "Datos"
    CheckV "scan: and the sheet a row goes to", VlaIdeScanTargets("", "(activate-sheet ""Data"")"), "Data"
    CheckV "scan: a sheet a row names by a value is not known before the Run, as ever", VlaIdeScanTargets("", "(activate-sheet s)"), ""
    CheckV "scan: an English sentence's sheet is one target, found by its word and by its row", _
           VlaIdeScanTargets("Work on sheet Jan.", "(begin (vlaensuresheet ""jan"") (activate-sheet ""jan""))"), "jan"
End Sub

' =====================================================================
'  G-PARAPHRASE: the sheet a program works on, read from its translation.
'  VlaIdeSheetContext is what a Run's workspace and S4.3's gate read now,
'  where each read the sentences for the words "work on sheet": the rows
'  that work on a sheet or go to one, a row a line, "<line> <act> <name>"
'  parted by tabs, in the order of the program's lines. Pure, no workbook;
'  TestSheetMacros holds it over the phrasebook's own sentences, in every
'  wording, with the four rows Undo's scan gained.
' =====================================================================
Private Sub TestSheetContext()
    Dim workOn As String
    workOn = "(sub main ()" & vbLf & "  (at-line 1" & vbLf & _
             "  (begin (vlaensuresheet ""sheet1"") (activate-sheet ""sheet1"")))" & vbLf & _
             "  (at-line 2" & vbLf & "  (set! (range ""a1"") 23)))"
    CheckV "sheet context: a sentence that works on a sheet is its two rows, at its line", _
           SheetContextSaid(VlaIdeSheetContext(workOn)), "1 work on sheet1|1 go to sheet1"
    CheckV "sheet context: a program that names no sheet has none", _
           SheetContextSaid(VlaIdeSheetContext("(sub main ()" & vbLf & "  (at-line 1" & vbLf & "  (set! (range ""a1"") 23)))")), ""
    CheckV "sheet context: nor has no translation at all", SheetContextSaid(VlaIdeSheetContext("")), ""
    CheckV "sheet context: a quoted name keeps its capitals and its spaces", _
           SheetContextSaid(VlaIdeSheetContext("(at-line 4" & vbLf & "  (begin (vlaensuresheet ""Q1 Data"") (activate-sheet ""Q1 Data"")))")), _
           "4 work on Q1 Data|4 go to Q1 Data"
    CheckV "sheet context: a sentence that goes to a sheet is one row", _
           SheetContextSaid(VlaIdeSheetContext("(at-line 3" & vbLf & "  (activate-sheet ""data""))")), "3 go to data"
    CheckV "sheet context: the rows come in the order of the lines, a To block being translated ahead", _
           SheetContextSaid(VlaIdeSheetContext("(sub prepare ()" & vbLf & "  (at-line 5" & vbLf & "  (activate-sheet ""late"")))" & vbLf & _
                                               "(sub main ()" & vbLf & "  (at-line 2" & vbLf & "  (begin (vlaensuresheet ""early"") (activate-sheet ""early""))))")), _
           "2 work on early|2 go to early|5 go to late"
    CheckV "sheet context: a sheet named by a value is not known before the Run", _
           SheetContextSaid(VlaIdeSheetContext("(at-line 1" & vbLf & "  (begin (vlaensuresheet nm) (activate-sheet (sheet-name))))")), ""
    CheckV "sheet context: the vocabulary's macro definitions add none", _
           SheetContextSaid(VlaIdeSheetContext("(at-line 1" & vbLf & "  (log 1))" & vbLf & _
                                               "(defmacro (prepare)" & vbLf & "  ""a ) in its words""" & vbLf & "  (vlaensuresheet ""Scratch""))")), ""
    CheckV "sheet context: a row inside a text is no row", _
           SheetContextSaid(VlaIdeSheetContext("(at-line 1" & vbLf & "  (log ""(vlaensuresheet "" ""x""))")), ""
    CheckV "sheet context: the head is matched whole, and without case", _
           SheetContextSaid(VlaIdeSheetContext("(at-line 1" & vbLf & "  (VlaEnsureSheet ""A""))" & vbLf & "(at-line 2" & vbLf & _
                                               "  (vlaensuresheets ""B""))" & vbLf & "(at-line 3" & vbLf & "  (activate-sheet-now ""C""))")), "1 work on A"
    CheckV "sheet context: a translation that marks no line stands at line 0", _
           SheetContextSaid(VlaIdeSheetContext("(begin (vlaensuresheet ""Data"") (activate-sheet ""Data""))")), _
           "0 work on Data|0 go to Data"
    CheckV "sheet context: rows of one line keep the order they were written in", _
           SheetContextSaid(VlaIdeSheetContext("(at-line 1" & vbLf & "  (begin (activate-sheet ""a"") (vlaensuresheet ""b"") (activate-sheet ""c"")))")), _
           "1 go to a|1 work on b|1 go to c"
    ' A Run's workspace (VlaIdeDeclaredSheet): the first sheet a program
    ' works on, and never one it only goes to.
    CheckV "sheet context: a Run's workspace is the sheet its program works on", VlaIdeDeclaredSheet(workOn), "sheet1"
    CheckV "sheet context: the first one, by the program's lines", _
           VlaIdeDeclaredSheet("(sub prepare ()" & vbLf & "  (at-line 5" & vbLf & "  (begin (vlaensuresheet ""late"") (activate-sheet ""late""))))" & vbLf & _
                               "(sub main ()" & vbLf & "  (at-line 2" & vbLf & "  (begin (vlaensuresheet ""early"") (activate-sheet ""early""))))"), "early"
    CheckV "sheet context: a sheet a program goes to is not its workspace", _
           VlaIdeDeclaredSheet("(at-line 1" & vbLf & "  (activate-sheet ""data""))" & vbLf & _
                               "(at-line 2" & vbLf & "  (begin (vlaensuresheet ""Q1 Data"") (activate-sheet ""Q1 Data"")))"), "Q1 Data"
    CheckV "sheet context: a program that works on no sheet declares none", _
           VlaIdeDeclaredSheet("(at-line 1" & vbLf & "  (activate-sheet ""data""))"), ""
    CheckV "sheet context: nor does no translation", VlaIdeDeclaredSheet(""), ""
End Sub

' G-PARAPHRASE: VlaIdeSheetContext's answer on one line, a space where it
' has a tab and a bar where it has a line's end, for a pin a person reads.
Private Function SheetContextSaid(ByVal rows As String) As String
    SheetContextSaid = Replace(Replace(rows, vbTab, " "), vbLf, "|")
End Function

' ---------------------------------------------------------------------
'  U.36: the markers a Run's end makes for the sheets the Run made
'  (VLA_IDE.VlaIdeMadeMarks): which of them are marked, and under what
'  part of a marker's name. Which worksheets a Run made is told by the
'  sheets themselves, on a workbook: TestUndoMadeSheetsHost.
' ---------------------------------------------------------------------
Private Sub TestUndoMadeMarks()
    Const LONG_A As String = "Quarterly Summary 2026"
    Const LONG_B As String = "Quarterly Summary 2027"
    CheckV "undo made: a sheet the Run made is marked under its own name", _
           U36Marks("Summary (2)", "visible:Summary|visible:Frazaro", "", "", "Main"), "Summary (2):Summary (2)"
    CheckV "undo made: one whose name stood before the Run is not, though the sheet is new", _
           U36Marks("Summary", "visible:Summary|visible:Frazaro", "", "", "Main"), ""
    CheckV "undo made: whatever the case of either, and hidden or not", _
           U36Marks("SUMMARY|data", "hidden:summary|very hidden:Data", "", "", "Main"), ""
    CheckV "undo made: nor one the snapshot marked, which has its marker", _
           U36Marks("Backup|Summary (2)", "visible:Summary", "backup", "backup", "Main"), "Summary (2):Summary (2)"
    CheckV "undo made: each sheet once, in the order given, and a name of no letters none", _
           U36Marks("B (2)||A (2)|b (2)", "visible:A|visible:B", "", "", "Main"), "B (2):B (2)|A (2):A (2)"
    CheckV "undo made: nothing made, nothing marked", U36Marks("", "visible:A", "", "", "Main"), ""
    CheckV "undo made: the two long names are 22 characters, one more than a marker's holds under the tag Main", _
           Len(LONG_A) & "," & Len(LONG_B) & "," & (31 - Len("VLAd_Main_")), "22,22,21"
    CheckV "undo made: a name a marker's can just hold stands under its own", _
           U36Marks(Left$(LONG_A, 21), "", "", "", "Main"), Left$(LONG_A, 21) & ":" & Left$(LONG_A, 21)
    CheckV "undo made: a name too long for a marker's stands under a stand-in", _
           U36Marks(LONG_A, "", "", "", "Main"), "~1:" & LONG_A
    CheckV "undo made: under a longer tag a shorter name is too long", _
           U36Marks("Summary (2) copy", "", "", "", "Budget2026"), "~1:Summary (2) copy"
    CheckV "undo made: two long names take two stand-ins, a short one between them its own name", _
           U36Marks(LONG_A & "|Notes|" & LONG_B, "", "", "", "Main"), "~1:" & LONG_A & "|Notes:Notes|~2:" & LONG_B
    CheckV "undo made: a stand-in passes over the parts the snapshot's sheets bear and the stand-ins its roster lists", _
           U36Marks(LONG_A, "", "", "~1|data|~2", "Main"), "~3:" & LONG_A
    CheckV "undo made: a sheet called as a part in use is marked under a stand-in, since that part says another sheet", _
           U36Marks("~1|DATA", "", "", "~1|data", "Main"), "~2:~1|~3:DATA"
    CheckV "undo made: a sheet called as a stand-in would be keeps its name, and the stand-ins pass over it", _
           U36Marks(LONG_A & "|~1|" & LONG_B, "", "", "", "Main"), "~2:" & LONG_A & "|~1:~1|~3:" & LONG_B
End Sub

' U.36: VlaIdeMadeMarks' rows joined with |, each list given as one text
' with | between its rows.
Private Function U36Marks(ByVal made As String, ByVal roster As String, ByVal marked As String, _
                          ByVal parts As String, ByVal tag As String) As String
    U36Marks = U32Join(VLA_IDE.VlaIdeMadeMarks(U35Rows(made), U35Rows(roster), U35Rows(marked), U35Rows(parts), tag))
End Function

' =====================================================================
'  AXM.2 (slice 2): a control's result. The runtime's record of the
'  controls a program checked (VlaControl, VlaComparable,
'  VlaControlUnchecked, armed and read as a stop's is), its words for
'  each, and what the Run button makes of a record: the color of a row,
'  the message a Run ends with, and what a program's rows are, read from
'  its translation. Pure, no workbook; real cells are TestControlsHost's.
'  A pin reads a tab as a bar and a line's end as a tilde.
' =====================================================================
Private Function ControlRows(ByVal pin As String) As String
    ControlRows = Replace(Replace(pin, "|", vbTab), "~", vbLf)
End Function

Private Function ControlPin(ByVal said As String) As String
    ControlPin = Replace(Replace(Replace(said, vbTab, "|"), vbCrLf, "~"), vbLf, "~")
End Function

' A control's translation as the engine writes it, for the readers of a
' program's rows.
Private Function ControlForm(ByVal leftRead As String, ByVal rightRead As String) As String
    ControlForm = "(begin (set! vla-control-left " & leftRead & ") (set! vla-control-right " & rightRead & ") " & _
                  "(if (vlacomparable vla-control-left vla-control-right) (then (vlacontrol 1 ""must"" ""equals"" " & _
                  "(= (vlacompare vla-control-left vla-control-right) 0) vla-control-left vla-control-right)) " & _
                  "(else (vlacontrolunchecked 1 ""must"" ""equals"" vla-control-left vla-control-right))))"
End Function

Private Function ControlProgram(ByVal forms As Variant) As String
    Dim i As Long
    Dim t As String
    t = "(sub main ()"
    For i = LBound(forms) To UBound(forms)
        t = t & vbLf & "  (at-line " & (i - LBound(forms) + 1) & vbLf & "  " & CStr(forms(i)) & ")"
    Next
    ControlProgram = t & ")"
End Function

Private Sub TestControlReport()
    Dim rep As String, captured As String, longText As String, m As String
    Dim search As String

    ' --- the record: armed, a control is a row, in the order they ran ----
    VLA_Runtime.VlaArmControlReport True
    VLA_Runtime.VlaControl 2, "must", "equals", True, 1250, 1250
    VLA_Runtime.VlaControl 3, "must", "equals", False, 1240, 1250
    VLA_Runtime.VlaControl 4, "should", "is not empty", False, Empty, ""
    VLA_Runtime.VlaControl 5, "must", "is empty", False, "x", ""
    VLA_Runtime.VlaControl 6, "should", "column does not contain", False, 14, "Unpaid"
    VLA_Runtime.VlaControl 7, "must", "range contains", False, 0, "Total"
    VLA_Runtime.VlaControl 8, "should", "is at least", False, 3, 5
    VLA_Runtime.VlaControl 9, "must", "contains", False, "abc", "x"
    VLA_Runtime.VlaControl 10, "must", "is", False, True, "yes"
    VLA_Runtime.VlaControl 11, "should", "equals", False, Empty, 7
    rep = VLA_Runtime.VlaControlReport()
    CheckV "control record: a row a control, its line, its modal, its state and its words", ControlPin(rep), _
           "2|must|holds|Holds.~" & _
           "3|must|fails|Does not hold: 1240 against 1250.~" & _
           "4|should|fails|Does not hold: it is empty.~" & _
           "5|must|fails|Does not hold: it holds ""x"".~" & _
           "6|should|fails|Does not hold: found in row 14.~" & _
           "7|must|fails|Does not hold: ""Total"" was not found.~" & _
           "8|should|fails|Does not hold: 3 against 5.~" & _
           "9|must|fails|Does not hold: ""abc"" against ""x"".~" & _
           "10|must|fails|Does not hold: TRUE against ""yes"".~" & _
           "11|should|fails|Does not hold: nothing against 7."
    VLA_Runtime.VlaArmControlReport True
    CheckV "control record: arming again starts it empty", VLA_Runtime.VlaControlReport(), ""

    ' --- values that cannot be compared ---------------------------------
    CheckV "comparable: a number and a text", VLA_Runtime.VlaComparable(1, "x"), True
    CheckV "comparable: nothing and the empty text", VLA_Runtime.VlaComparable(Empty, ""), True
    CheckV "comparable: a date and a number", VLA_Runtime.VlaComparable(DateSerial(2026, 12, 31), 5), True
    CheckV "comparable: an error value on the left is not", VLA_Runtime.VlaComparable(CVErr(2042), 1), False
    CheckV "comparable: nor on the right", VLA_Runtime.VlaComparable(1, CVErr(2023)), False
    CheckV "comparable: a list is not", VLA_Runtime.VlaComparable(Array(1, 2), 1), False
    CheckV "comparable: nor is Null", VLA_Runtime.VlaComparable(1, Null), False
    VLA_Runtime.VlaControlUnchecked 2, "must", "equals", CVErr(2042), 5
    VLA_Runtime.VlaControlUnchecked 3, "should", "is at least", 5, CVErr(2007)
    VLA_Runtime.VlaControlUnchecked 4, "must", "equals", Array(1, 2), 5
    VLA_Runtime.VlaControlUnchecked 5, "should", "equals", 5, Array(1, 2)
    VLA_Runtime.VlaControlUnchecked 6, "must", "equals", CVErr(2099), 5
    rep = VLA_Runtime.VlaControlReport()
    CheckV "control record: a control whose value cannot be compared says which value and why", ControlPin(rep), _
           "2|must|unchecked|Could not be checked: the value before 'must' is an error value, #N/A.~" & _
           "3|should|unchecked|Could not be checked: the value after 'should' is an error value, #DIV/0!.~" & _
           "4|must|unchecked|Could not be checked: the value before 'must' is not one value, and a control compares one value with another.~" & _
           "5|should|unchecked|Could not be checked: the value after 'should' is not one value, and a control compares one value with another.~" & _
           "6|must|unchecked|Could not be checked: the value before 'must' is an error value, error 2099."

    ' --- a value's words stand on one line, and a long text is cut -------
    VLA_Runtime.VlaArmControlReport True
    longText = String$(70, "a")
    VLA_Runtime.VlaControl 2, "must", "equals", False, "a" & vbTab & "b" & vbCrLf & "c", longText
    rep = VLA_Runtime.VlaControlReport()
    CheckV "control record: a tab or a line's end in a value is a space, and a long text is cut", ControlPin(rep), _
           "2|must|fails|Does not hold: ""a b  c"" against """ & String$(57, "a") & "...""."
    VLA_Runtime.VlaArmControlReport False
    CheckV "control record: letting it go empties it", VLA_Runtime.VlaControlReport(), ""

    ' --- nothing waiting: shown at once, and one that holds says nothing --
    VLA_Runtime.VlaMessageCapture True
    VLA_Runtime.VlaControl 2, "must", "equals", True, 1250, 1250
    VLA_Runtime.VlaControl 3, "must", "equals", False, 1240, 1250
    VLA_Runtime.VlaControl 4, "should", "is not empty", False, Empty, ""
    VLA_Runtime.VlaControlUnchecked 5, "must", "equals", CVErr(2042), 5
    captured = VLA_Runtime.VlaCapturedMessages()
    VLA_Runtime.VlaMessageCapture False
    CheckV "control, nothing waiting: each that needs a look is shown, by its line and its modal", _
           Replace(captured, vbCrLf, "~"), _
           "Frazaro: The control on line 3 says 'must'. Does not hold: 1240 against 1250.~" & _
           "Frazaro: The control on line 4 says 'should'. Does not hold: it is empty.~" & _
           "Frazaro: The control on line 5 says 'must'. Could not be checked: the value before 'must' is an error value, #N/A."
    CheckV "control, nothing waiting: and nothing is recorded", VLA_Runtime.VlaControlReport(), ""

    ' --- the color of a row ----------------------------------------------
    CheckV "control shade: one that holds is green, must or should", _
           VlaIdeControlShade("must", "holds") & "," & VlaIdeControlShade("should", "holds"), "green,green"
    CheckV "control shade: a must that does not hold, or could not be checked, is red", _
           VlaIdeControlShade("must", "fails") & "," & VlaIdeControlShade("must", "unchecked"), "red,red"
    CheckV "control shade: a should is yellow", _
           VlaIdeControlShade("should", "fails") & "," & VlaIdeControlShade("should", "unchecked"), "yellow,yellow"

    ' --- the message a Run ends with -------------------------------------
    CheckV "controls message: every control holding, there is none", _
           VlaIdeControlsMessage(ControlRows("2|must|holds|Holds.~3|should|holds|Holds."), ""), ""
    CheckV "controls message: nor with no control at all", VlaIdeControlsMessage("", ""), ""
    m = VlaIdeControlsMessage(ControlRows("2|must|holds|Holds.~3|must|fails|Does not hold: 1240 against 1250.~" & _
                                          "4|should|fails|Does not hold: it is empty."), _
                              ControlRows("3|Cell B10 must equal cell C4.~4|Cell D2 should not be empty."))
    CheckV "controls message: the musts, then the shoulds, each with its line, its sentence and its words", ControlPin(m), _
           "The run finished. It checked 3 controls, and 2 of them need a look. At least one says 'must', so the run counts as failed.~" & _
           "~Must:~Line 3: Cell B10 must equal cell C4.~    Does not hold: 1240 against 1250.~" & _
           "~Should:~Line 4: Cell D2 should not be empty.~    Does not hold: it is empty.~" & _
           "~Column C says each control's result beside its sentence."
    m = VlaIdeControlsMessage(ControlRows("2|should|fails|Does not hold: it is empty."), ControlRows("2|Cell D2 should not be empty."))
    CheckV "controls message: one control, a should, and the run does not count as failed", ControlPin(m), _
           "The run finished. It checked 1 control, and that one needs a look.~" & _
           "~Should:~Line 2: Cell D2 should not be empty.~    Does not hold: it is empty.~" & _
           "~Column C says each control's result beside its sentence."
    m = VlaIdeControlsMessage(ControlRows("1|must|holds|Holds.~2|must|unchecked|Could not be checked: x."), ControlRows("2|Cell E1 must be 5."))
    CheckV "controls message: one of two, and a must that could not be checked fails the run", ControlPin(m), _
           "The run finished. It checked 2 controls, and 1 of them needs a look. At least one says 'must', so the run counts as failed.~" & _
           "~Must:~Line 2: Cell E1 must be 5.~    Could not be checked: x.~" & _
           "~Column C says each control's result beside its sentence."
    m = VlaIdeControlsMessage(ControlRows("1|should|fails|a.~2|must|fails|b.~3|must|fails|c.~4|should|fails|d.~5|must|fails|e.~6|must|fails|f."), _
                              ControlRows("1|S1.~2|S2.~3|S3.~4|S4.~5|S5.~6|S6."))
    CheckV "controls message: four are listed, the musts first, and the rest counted", ControlPin(m), _
           "The run finished. It checked 6 controls, and 6 of them need a look. At least one says 'must', so the run counts as failed.~" & _
           "~Must:~Line 2: S2.~    b.~Line 3: S3.~    c.~Line 5: S5.~    e.~Line 6: S6.~    f.~" & _
           "~And 2 more. Column C says each control's result beside its sentence."
    m = VlaIdeControlsMessage(ControlRows("1|must|fails|" & String$(130, "w")), ControlRows("1|" & String$(80, "s")))
    CheckV "controls message: a long sentence and long words are cut", ControlPin(m), _
           "The run finished. It checked 1 control, and that one needs a look. At least one says 'must', so the run counts as failed.~" & _
           "~Must:~Line 1: " & String$(57, "s") & "...~    " & String$(107, "w") & "...~" & _
           "~Column C says each control's result beside its sentence."
    CheckV "controls failed: a must that does not hold fails the run, a should does not", _
           VlaIdeControlsFailed(ControlRows("1|should|fails|a.~2|must|fails|b.")) & "," & _
           VlaIdeControlsFailed(ControlRows("1|should|fails|a.~2|must|holds|Holds.")) & "," & VlaIdeControlsFailed(""), _
           "True,False,False"

    ' --- what a program's rows are, read from its translation ------------
    search = "(begin (set! vla-control-right ""Unpaid"") (set! vla-control-left (vlafindtext (columns ""g"") " & _
             "vla-control-right ""row"")) (vlacontrol 3 ""should"" ""column does not contain"" (zero? vla-control-left) " & _
             "vla-control-left vla-control-right))"
    CheckV "acts: a row that goes to a sheet, a control, and a control that searches a column", _
           ControlPin(VlaIdeActs(ControlProgram(Array("(activate-sheet ""summary"")", ControlForm("(range ""b9"")", "(range ""c4"")"), search)))), _
           "1|go to~2|control~3|control"
    CheckV "acts: a control whose every cell names its sheet is placed", _
           ControlPin(VlaIdeActs(ControlProgram(Array(ControlForm("(range ""summary!b9"")", "(range ""gl!c4"")"), _
                                                ControlForm("(range ""summary!b9"")", "1250"), _
                                                ControlForm("(range ""summary!b9"")", """paid"""), _
                                                ControlForm("(range ""summary!b9"")", "limit"))))), _
           "1|placed control~2|placed control~3|placed control~4|placed control"
    CheckV "acts: one bare cell, a function's phrase or a text that holds a bang is not", _
           ControlPin(VlaIdeActs(ControlProgram(Array(ControlForm("(range ""summary!b9"")", "(range ""c4"")"), _
                                                ControlForm("(sum-of (range ""summary!f2:f9""))", "5"), _
                                                ControlForm("(range ""b9"")", """a!b"""))))), _
           "1|control~2|control~3|control"
    CheckV "acts: a search of a range named with its sheet is placed", _
           ControlPin(VlaIdeActs(ControlProgram(Array(Replace(search, "(columns ""g"")", "(range ""data!a1:d50"")"))))), "1|placed control"
    CheckV "acts: a row that works on a sheet, and every other sentence", _
           ControlPin(VlaIdeActs(ControlProgram(Array("(begin (vlaensuresheet ""data"") (activate-sheet ""data""))", _
                                                "(set! (range ""a1"") 5)", "(begin (set! total 5) (msgbox total))", _
                                                "(if (= total 5) (then (msgbox ""(vlacontrol 1)"")))", _
                                                "(begin (set! total 5) (msgbox ""(vlacontrol 1 2)""))")))), _
           "1|work on~2|other~3|other~4|other~5|other"
    CheckV "acts: a sentence inside a block is a row of its own", _
           ControlPin(VlaIdeActs("(sub main ()" & vbLf & "  (at-line 1" & vbLf & "  (if (= total 5) (then" & vbLf & _
                                 "    (at-line 2" & vbLf & "    (msgbox 1))))))")), "1|other~2|other"
    CheckV "acts: a translation with no line marked says nothing", _
           VlaIdeActs("(sub main ()" & vbLf & "  " & ControlForm("(range ""b9"")", "5") & ")"), ""
    CheckV "acts: nor does none", VlaIdeActs(""), ""

    CheckV "controls only: controls, and rows that go to a sheet or work on one", _
           VlaIdeControlsOnly(ControlRows("1|go to~2|control~3|placed control")) & "," & _
           VlaIdeControlsOnly(ControlRows("1|work on~2|control")) & "," & VlaIdeControlsOnly(ControlRows("1|placed control")), _
           "True,True,True"
    CheckV "controls only: not with any other sentence, and not with no control", _
           VlaIdeControlsOnly(ControlRows("1|go to~2|control~3|other")) & "," & _
           VlaIdeControlsOnly(ControlRows("1|go to")) & "," & VlaIdeControlsOnly(""), "False,False,False"
    CheckV "unplaced control: none under a row that goes to a sheet, and none where each names its sheet", _
           VlaIdeUnplacedControl(ControlRows("1|go to~2|control~3|control")) & "," & _
           VlaIdeUnplacedControl(ControlRows("1|placed control~2|placed control")) & "," & VlaIdeUnplacedControl(""), "0,0,0"
    CheckV "unplaced control: the first control above every row that goes to a sheet", _
           VlaIdeUnplacedControl(ControlRows("1|control~2|go to")) & "," & _
           VlaIdeUnplacedControl(ControlRows("1|placed control~2|control~3|go to~4|control")), "1,2"
    CheckV "unplaced control: a row that works on a sheet does not place a control", _
           VlaIdeUnplacedControl(ControlRows("1|work on~2|control")), "2"
End Sub

' =====================================================================
'  AXM.14 (slice 1): how a control compares two values. The runtime's
'  VlaCompare orders two numbers as a cell's formula orders them, equal
'  where they are equal to fifteen significant digits, and any other
'  pair as VBA's own operators do. It is held to the pairs of
'  scripts\compare.txt, the writing of the language's own rule
'  (vla-lang's compare_held, which holds the same file): each number is
'  taken from its bits here, by doublings and halvings, and never from a
'  text, so that no conversion decides which number is asked and the
'  reader shares no step with the rule. Pure, no workbook; what Excel's
'  own formula says of the same pairs is TestCompareAsACellHost's.
' =====================================================================

' A number from its bits, sixteen hexadecimal digits: a sign, eleven bits
' of a power of two and fifty-two of the number's own. Every step is
' exact: a sum of whole numbers under 2 ^ 53, then doublings or halvings.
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

Private Sub TestCompare()
    ' The pairs of scripts\compare.txt and those among them a cell holds
    ' equal, the language's pins too (compare_held.rs's PAIRS and EQUAL).
    Const COMPARE_PAIRS As Long = 341
    Const COMPARE_EQUAL As Long = 165
    Dim text As String, got As String, firstWrong As String
    Dim lines() As String, fields() As String
    Dim i As Long, pairs As Long, equal As Long, wrong As Long
    Dim x As Double, y As Double, tenths As Double, tenTenths As Double

    ' --- two numbers, as a cell's formula orders them --------------------
    tenths = 0.1 + 0.2
    tenTenths = 0
    For i = 1 To 10
        tenTenths = tenTenths + 0.1
    Next
    Report "compare: VBA's own = holds two tenths summed apart from 0.3", Not (tenths = 0.3), "it holds them equal"
    CheckV "compare: two tenths summed are 0.3, as a cell's formula holds", VLA_Runtime.VlaCompare(tenths, 0.3), 0
    CheckV "compare: and 0.3 is the sum", VLA_Runtime.VlaCompare(0.3, tenths), 0
    CheckV "compare: ten tenths summed are 1", VLA_Runtime.VlaCompare(tenTenths, 1), 0
    CheckV "compare: fifteen digits tell 1.00000000000001 from 1", VLA_Runtime.VlaCompare(1.00000000000001, 1), 1
    CheckV "compare: and 1250 from a hundredth of a cent more", VLA_Runtime.VlaCompare(1250, 1250.0001), -1
    CheckV "compare: 100.1 less 100 is under 0.1, to a formula too", VLA_Runtime.VlaCompare(100.1 - 100, 0.1), -1
    CheckV "compare: no number is equal to 0 but 0", VLA_Runtime.VlaCompare(1E-20, 0), 1
    CheckV "compare: a number and its negative are apart", VLA_Runtime.VlaCompare(-5, 5), -1

    ' --- a number half way between two numbers of fifteen digits ---------
    ' It is the one further from 0, as Excel's own = holds it (the owner's
    ' measurement, 2026-12-28). A number of sixteen digits is a sum here,
    ' since the editor keeps fifteen digits of a number typed.
    CheckV "compare: a half at the sixteenth digit is the fifteen digits above it", _
           VLA_Runtime.VlaCompare(1E+15 + 5, 1E+15 + 10), 0
    CheckV "compare: and more than the fifteen digits below it", VLA_Runtime.VlaCompare(1E+15 + 5, 1E+15), 1
    CheckV "compare: a half over an odd digit goes up too", VLA_Runtime.VlaCompare(1E+15 + 15, 1E+15 + 20), 0
    CheckV "compare: and is more than the fifteen digits below it", _
           VLA_Runtime.VlaCompare(1E+15 + 15, 1E+15 + 10), 1
    CheckV "compare: a half of a fraction", VLA_Runtime.VlaCompare(12345 / 65536, 0.188369750976563), 0
    CheckV "compare: a half under 0, by its size", VLA_Runtime.VlaCompare(-(1E+15 + 5), -(1E+15 + 10)), 0

    ' --- every kind of number is a number, and a date is one -------------
    CheckV "compare: a date and its number", VLA_Runtime.VlaCompare(CDate(45000), 45000), 0
    CheckV "compare: two dates a sum apart", VLA_Runtime.VlaCompare(CDate(tenths), CDate(0.3)), 0
    CheckV "compare: a date before a later date", _
           VLA_Runtime.VlaCompare(DateSerial(2026, 12, 30), DateSerial(2026, 12, 31)), -1
    CheckV "compare: money and a sum", VLA_Runtime.VlaCompare(CCur(0.3), tenths), 0
    CheckV "compare: a whole number and a sum", VLA_Runtime.VlaCompare(CLng(1), tenTenths), 0
    CheckV "compare: a single and a double", VLA_Runtime.VlaCompare(CSng(0.5), 0.5), 0
    CheckV "compare: a byte and a product", VLA_Runtime.VlaCompare(CByte(3), 0.1 * 30), 0
    CheckV "compare: a decimal and a sum", VLA_Runtime.VlaCompare(CDec(0.3), tenths), 0

    ' --- two texts, as a cell's formula orders them: capitals set aside ---
    ' (slice 2, the owner's ruling: ="Paid"="PAID" is TRUE in a cell)
    CheckV "compare: a text before a later text", VLA_Runtime.VlaCompare("a", "b"), -1
    CheckV "compare: a text after an earlier text", VLA_Runtime.VlaCompare("b", "a"), 1
    CheckV "compare: a text and itself", VLA_Runtime.VlaCompare("a", "a"), 0
    Report "compare: VBA's own = holds two spellings of a word apart", Not ("Paid" = "PAID"), "it holds them equal"
    CheckV "compare: capitals set aside, as a cell's formula sets them", VLA_Runtime.VlaCompare("yes", "Yes"), 0
    CheckV "compare: a whole word in capitals", VLA_Runtime.VlaCompare("PAID", "paid"), 0
    CheckV "compare: a capital before a later small letter", VLA_Runtime.VlaCompare("Apple", "banana"), -1
    CheckV "compare: a small letter before a later capital", VLA_Runtime.VlaCompare("apple", "Banana"), -1
    CheckV "compare: a later capital after a small letter", VLA_Runtime.VlaCompare("Banana", "apple"), 1
    CheckV "compare: a longer text after its start", VLA_Runtime.VlaCompare("Paid", "Paid in full"), -1
    CheckV "compare: a space at a text's end counts", VLA_Runtime.VlaCompare("Paid", "Paid "), -1
    CheckV "compare: the empty text before any other", VLA_Runtime.VlaCompare("", "a"), -1
    CheckV "compare: two empty texts", VLA_Runtime.VlaCompare("", ""), 0
    CheckV "compare: digits in a text, character by character", VLA_Runtime.VlaCompare("10", "9"), -1

    ' --- every other pair, as VBA's own operators order it ---------------
    CheckV "compare: a number before any text", VLA_Runtime.VlaCompare(1, "1"), -1
    CheckV "compare: a text after any number", VLA_Runtime.VlaCompare("1", 1), 1
    CheckV "compare: TRUE before FALSE, as VBA holds them", VLA_Runtime.VlaCompare(True, False), -1
    CheckV "compare: TRUE and TRUE", VLA_Runtime.VlaCompare(True, True), 0
    CheckV "compare: nothing and 0", VLA_Runtime.VlaCompare(Empty, 0), 0
    CheckV "compare: nothing and the empty text", VLA_Runtime.VlaCompare(Empty, ""), 0
    CheckV "compare: nothing before 1", VLA_Runtime.VlaCompare(Empty, 1), -1
    CheckV "compare: nothing before a text", VLA_Runtime.VlaCompare(Empty, "a"), -1
    CheckV "compare: nothing and nothing", VLA_Runtime.VlaCompare(Empty, Empty), 0

    ' --- the pairs the language's own rule wrote -------------------------
    On Error Resume Next
    text = ReadTextFileUtf8(FindDevFile("compare.txt"))
    On Error GoTo 0
    lines = Split(Replace(text, vbCr, ""), vbLf)
    For i = LBound(lines) To UBound(lines)
        ' A pair's line is neither empty nor a comment: with the mark put after it,
        ' an empty line begins as a comment does.
        If Left$(lines(i) & "#", 1) <> "#" Then
            fields = Split(lines(i), "|")
            x = CompareNumberOfBits(fields(1))
            y = CompareNumberOfBits(fields(2))
            got = CompareSign(VLA_Runtime.VlaCompare(x, y))
            pairs = pairs + 1
            If got = "=" Then equal = equal + 1
            ' The other way about, the order turned.
            If got <> fields(3) Or CompareSign(-VLA_Runtime.VlaCompare(y, x)) <> fields(3) Then
                wrong = wrong + 1
                If Len(firstWrong) = 0 Then firstWrong = lines(i) & " is " & got
            End If
        End If
    Next
    Report "compare: every pair of scripts\compare.txt is ordered as the language orders it", wrong = 0, _
           wrong & " of " & pairs & " are not, the first: " & firstWrong
    CheckV "compare: the pairs of scripts\compare.txt", pairs, COMPARE_PAIRS
    CheckV "compare: and those a cell holds equal", equal, COMPARE_EQUAL
End Sub

' =====================================================================
'  AXM.14 (slice 2): a control that allows a difference. The runtime's
'  VlaControlWithin holds where two values are no further apart than the
'  difference allowed, a percent being a percent of the size of the value
'  after "of", and the two are compared as a cell's formula compares two
'  numbers; each of the three values is a number, a date among them, or
'  nothing, and a control handed anything else is recorded as not
'  checked, with which value it was. Then what the reader of a program's
'  rows makes of such a control. Pure, no workbook; real cells are
'  TestControlsWithinHost's. A pin reads a tab as a bar and a line's end
'  as a tilde (ControlPin).
' =====================================================================

' A control that allows a difference, as the engine writes it.
Private Function WithinForm(ByVal leftRead As String, ByVal rightRead As String, ByVal allowedRead As String) As String
    WithinForm = "(begin (set! vla-control-left " & leftRead & ") (set! vla-control-right " & rightRead & ") " & _
                 "(set! vla-control-allowed " & allowedRead & ") (vlacontrolwithin 1 ""must"" ""is within"" " & _
                 "vla-control-left vla-control-right vla-control-allowed))"
End Function

Private Sub TestControlWithin()
    Dim rep As String, captured As String
    Dim tenths As Double, edge As Double

    ' --- a number, and a percent of the value after "of" -----------------
    VLA_Runtime.VlaArmControlReport True
    VLA_Runtime.VlaControlWithin 2, "must", "is within", 104, 100, 5
    VLA_Runtime.VlaControlWithin 3, "must", "is within", 105, 100, 5
    VLA_Runtime.VlaControlWithin 4, "must", "is within", 106, 100, 5
    VLA_Runtime.VlaControlWithin 5, "should", "is within", 93.5, 100, 5
    VLA_Runtime.VlaControlWithin 6, "should", "is within percent of", 105, 100, 5
    VLA_Runtime.VlaControlWithin 7, "should", "is within percent of", 106, 100, 5
    VLA_Runtime.VlaControlWithin 8, "must", "is within percent of", -212, -200, 5
    VLA_Runtime.VlaControlWithin 9, "must", "is within percent of", 1250.5, 1000, 2.5
    VLA_Runtime.VlaControlWithin 10, "must", "is within", -3, 2.5, 5
    VLA_Runtime.VlaControlWithin 11, "must", "is within percent of", 1, 0, 5
    rep = VLA_Runtime.VlaControlReport()
    CheckV "within record: a row a control, and one that does not hold says how far apart and how far allowed", ControlPin(rep), _
           "2|must|holds|Holds.~" & _
           "3|must|holds|Holds.~" & _
           "4|must|fails|Does not hold: 106 against 100. The difference is 6, and 5 is allowed.~" & _
           "5|should|fails|Does not hold: 93.5 against 100. The difference is 6.5, and 5 is allowed.~" & _
           "6|should|holds|Holds.~" & _
           "7|should|fails|Does not hold: 106 against 100. The difference is 6, and 5 is allowed, 5% of 100.~" & _
           "8|must|fails|Does not hold: -212 against -200. The difference is 12, and 10 is allowed, 5% of -200.~" & _
           "9|must|fails|Does not hold: 1250.5 against 1000. The difference is 250.5, and 25 is allowed, 2.5% of 1000.~" & _
           "10|must|fails|Does not hold: -3 against 2.5. The difference is 5.5, and 5 is allowed.~" & _
           "11|must|fails|Does not hold: 1 against 0. The difference is 1, and 0 is allowed, 5% of 0."

    ' --- the edge as a cell holds it, equal values, nothing, every kind ---
    tenths = 0.1 + 0.2
    edge = 0.8 - 0.7
    Report "within: VBA's own <= holds 0.8 further than 0.1 from 0.7", Not (edge <= 0.1), "it holds it within"
    VLA_Runtime.VlaArmControlReport True
    VLA_Runtime.VlaControlWithin 2, "must", "is within", 0.8, 0.7, 0.1
    VLA_Runtime.VlaControlWithin 3, "must", "is within", 0.81, 0.7, 0.1
    VLA_Runtime.VlaControlWithin 4, "must", "is within", tenths, 0.3, 0
    VLA_Runtime.VlaControlWithin 5, "must", "is within", 5, 6, 0
    VLA_Runtime.VlaControlWithin 6, "must", "is within", Empty, 4, 5
    VLA_Runtime.VlaControlWithin 7, "must", "is within", 6, Empty, 5
    VLA_Runtime.VlaControlWithin 8, "must", "is within", 5, 5, Empty
    VLA_Runtime.VlaControlWithin 9, "should", "is within", DateSerial(2026, 12, 28), DateSerial(2026, 12, 20), 10
    VLA_Runtime.VlaControlWithin 10, "should", "is within", CDec(104), CCur(100), CLng(5)
    VLA_Runtime.VlaControlWithin 11, "must", "is within percent of", 0.33, 0.3, 10
    rep = VLA_Runtime.VlaControlReport()
    CheckV "within record: the edge as a cell holds it, equal values no distance apart, nothing as 0, every kind of number", _
           ControlPin(rep), _
           "2|must|holds|Holds.~" & _
           "3|must|fails|Does not hold: 0.81 against 0.7. The difference is 0.11, and 0.1 is allowed.~" & _
           "4|must|holds|Holds.~" & _
           "5|must|fails|Does not hold: 5 against 6. The difference is 1, and 0 is allowed.~" & _
           "6|must|holds|Holds.~" & _
           "7|must|fails|Does not hold: 6 against nothing. The difference is 6, and 5 is allowed.~" & _
           "8|must|holds|Holds.~" & _
           "9|should|holds|Holds.~" & _
           "10|should|holds|Holds.~" & _
           "11|must|holds|Holds."

    ' --- what is no number is not checked, and the row says which value ---
    VLA_Runtime.VlaArmControlReport True
    VLA_Runtime.VlaControlWithin 2, "must", "is within", "abc", 100, 5
    VLA_Runtime.VlaControlWithin 3, "should", "is within", 100, "5", 5
    VLA_Runtime.VlaControlWithin 4, "must", "is within percent of", 100, 100, "five"
    VLA_Runtime.VlaControlWithin 5, "must", "is within", "", 100, 5
    VLA_Runtime.VlaControlWithin 6, "must", "is within", True, 100, 5
    VLA_Runtime.VlaControlWithin 7, "must", "is within", Array(1, 2), 100, 5
    VLA_Runtime.VlaControlWithin 8, "must", "is within", 100, Null, 5
    VLA_Runtime.VlaControlWithin 9, "must", "is within", "a", "b", "c"
    VLA_Runtime.VlaControlWithin 10, "must", "is within", 100, 100, -1
    VLA_Runtime.VlaControlWithin 11, "must", "is within", 1.7E+308, -1.7E+308, 5
    VLA_Runtime.VlaControlWithin 12, "must", "is within percent of", 5, 1.7E+308, 300
    rep = VLA_Runtime.VlaControlReport()
    CheckV "within record: a value that is no number, a difference under 0 and numbers too large are not checked", _
           ControlPin(rep), _
           "2|must|unchecked|Could not be checked: the value before 'must' is ""abc"", which is not a number, and a difference is taken between two numbers.~" & _
           "3|should|unchecked|Could not be checked: the value after 'of' is ""5"", which is not a number, and a difference is taken between two numbers.~" & _
           "4|must|unchecked|Could not be checked: the difference allowed is ""five"", which is not a number, and a difference is taken between two numbers.~" & _
           "5|must|unchecked|Could not be checked: the value before 'must' is """", which is not a number, and a difference is taken between two numbers.~" & _
           "6|must|unchecked|Could not be checked: the value before 'must' is TRUE, which is not a number, and a difference is taken between two numbers.~" & _
           "7|must|unchecked|Could not be checked: the value before 'must' is not one value, and a difference is taken between one number and another.~" & _
           "8|must|unchecked|Could not be checked: the value after 'of' is not one value, and a difference is taken between one number and another.~" & _
           "9|must|unchecked|Could not be checked: the value before 'must' is ""a"", which is not a number, and a difference is taken between two numbers.~" & _
           "10|must|unchecked|Could not be checked: the difference allowed is -1, and it has to be 0 or more.~" & _
           "11|must|unchecked|Could not be checked: the numbers are too large to take their difference.~" & _
           "12|must|unchecked|Could not be checked: the numbers are too large to take their difference."

    ' --- an error value, which a cell that shows #N/A hands over ---------
    VLA_Runtime.VlaArmControlReport True
    VLA_Runtime.VlaControlWithin 2, "must", "is within", CVErr(2042), 100, 5
    VLA_Runtime.VlaControlWithin 3, "should", "is within", 100, CVErr(2007), 5
    VLA_Runtime.VlaControlWithin 4, "must", "is within percent of", 100, 100, CVErr(2015)
    rep = VLA_Runtime.VlaControlReport()
    VLA_Runtime.VlaArmControlReport False
    CheckV "within record: an error value is not checked, and the row says which value it was", ControlPin(rep), _
           "2|must|unchecked|Could not be checked: the value before 'must' is an error value, #N/A.~" & _
           "3|should|unchecked|Could not be checked: the value after 'of' is an error value, #DIV/0!.~" & _
           "4|must|unchecked|Could not be checked: the difference allowed is an error value, #VALUE!."

    ' --- nothing waiting: shown at once, and one that holds says nothing --
    VLA_Runtime.VlaMessageCapture True
    VLA_Runtime.VlaControlWithin 2, "must", "is within", 104, 100, 5
    VLA_Runtime.VlaControlWithin 3, "should", "is within percent of", 106, 100, 5
    captured = VLA_Runtime.VlaCapturedMessages()
    VLA_Runtime.VlaMessageCapture False
    CheckV "within, nothing waiting: one that needs a look is shown, and one that holds says nothing", _
           Replace(captured, vbCrLf, "~"), _
           "Frazaro: The control on line 3 says 'should'. Does not hold: 106 against 100. The difference is 6, and 5 is allowed, 5% of 100."
    CheckV "within, nothing waiting: and nothing is recorded", VLA_Runtime.VlaControlReport(), ""

    ' --- what a program's rows are, read from its translation ------------
    CheckV "acts: a control that allows a difference is a control, placed where its three values name their sheets", _
           ControlPin(VlaIdeActs(ControlProgram(Array(WithinForm("(range ""b9"")", "(range ""c4"")", "5"), _
                                                WithinForm("(range ""summary!b9"")", "(range ""gl!c4"")", "5"), _
                                                WithinForm("(range ""summary!b9"")", "(range ""gl!c4"")", "(range ""limits!b2"")"), _
                                                WithinForm("(range ""summary!b9"")", "(range ""gl!c4"")", "limit"))))), _
           "1|control~2|placed control~3|placed control~4|placed control"
    CheckV "acts: and not where the difference allowed is a bare cell or a function's phrase", _
           ControlPin(VlaIdeActs(ControlProgram(Array(WithinForm("(range ""summary!b9"")", "(range ""gl!c4"")", "(range ""d1"")"), _
                                                WithinForm("(range ""summary!b9"")", "(range ""gl!c4"")", "(sum-of (range ""limits!b2:b9""))"))))), _
           "1|control~2|control"
End Sub

' U.35: the roster's stand-in rows, from one text with | between them.
Private Function U35Rows(ByVal joined As String) As Collection
    Dim r As Collection
    Set r = New Collection
    Dim v As Variant
    For Each v In Split(joined, "|")
        r.Add CStr(v)
    Next
    Set U35Rows = r
End Function

Private Function U19NameList(ParamArray nameList() As Variant) As Collection
    Dim r As Collection
    Set r = New Collection
    Dim v As Variant
    For Each v In nameList
        r.Add CStr(v)
    Next
    Set U19NameList = r
End Function

Private Sub TestBuildRibbon()
    Dim x As String
    x = VlaRibbonXml()
    CheckV "ribbon: one well-formed customUI document", _
           (InStr(x, "<customUI ") > 0 And InStr(x, "</customUI>") > 0), True
    Dim ids As Variant
    ids = Array("VlaSetup", "VlaRegister", "VlaAddProgram", "VlaImport", "VlaReload", "VlaUninstall", _
                "VlaCheck", "VlaInterpret", "VlaInterpretTrace", "VlaRun", "VlaRunTrace", "VlaShowVba", _
                "VlaTranslateVla", "VlaTranslateVba", "VlaUndo", "VlaPhrases", "VlaLoadPhrasebook", _
                "VlaExportExpanded", "VlaRuleCoverage", "VlaLintVla", "VlaFeedback", "VlaOpenCli", _
                "VlaForgetPhrasebooks", "VlaOptimizeCell", "VlaWhatChanged")
    Dim i As Long
    Dim missing As String
    For i = LBound(ids) To UBound(ids)
        If InStr(x, "id=" & Chr$(34) & ids(i) & Chr$(34)) = 0 Then missing = missing & " " & ids(i)
    Next
    Report "ribbon: all twenty-five command ids present", Len(missing) = 0, "missing:" & missing
    Report "ribbon: every button rides the one callback", _
           CountOcc(x, "onAction=" & Chr$(34) & "VlaRibbonAction" & Chr$(34)) = 25, _
           "got " & CountOcc(x, "onAction=" & Chr$(34) & "VlaRibbonAction" & Chr$(34))
    ' AXM.11 (step 2): "What changed?" is the Auditing group's first
    ' button, and its label is the question.
    Dim groupAt As Long, changedAt As Long, vbaAt As Long
    groupAt = InStr(x, "<group id=" & Chr$(34) & "FrazaroHelp" & Chr$(34))
    If groupAt > 0 Then
        changedAt = InStr(groupAt, x, "id=" & Chr$(34) & "VlaWhatChanged" & Chr$(34))
        vbaAt = InStr(groupAt, x, "id=" & Chr$(34) & "VlaShowVba" & Chr$(34))
    End If
    Report "ribbon: What changed? is the Auditing group's first button", _
           groupAt > 0 And changedAt > 0 And changedAt < vbaAt, "it does not stand before Show me the VBA"
    CheckV "ribbon: its label is the question", _
           CountOcc(x, "label=" & Chr$(34) & "What changed?" & Chr$(34)), 1
    ' OPTIMIZE.3 slice 5: the Logic Engines dropdown. customUI refuses the
    ' whole part when a button inside a menu carries a size, and the tab
    ' vanishes - so the menu's own button must have none.
    Dim menuAt As Long, menuEnd As Long, btnAt As Long, optAt As Long
    Dim sizedInMenu As Boolean
    menuAt = InStr(x, "<menu id=" & Chr$(34) & "FrazaroEngines" & Chr$(34))
    If menuAt > 0 Then
        menuEnd = InStr(menuAt, x, "</menu>")
        btnAt = InStr(menuAt, x, "<button")
        optAt = InStr(menuAt, x, "id=" & Chr$(34) & "VlaOptimizeCell" & Chr$(34))
        If btnAt > 0 And btnAt < menuEnd Then sizedInMenu = (InStr(btnAt, Left$(x, menuEnd), "size=") > 0)
    End If
    Report "ribbon: the Logic Engines dropdown holds Optimize Selected Cell", _
           menuAt > 0 And optAt > 0 And optAt < menuEnd, "no FrazaroEngines menu around VlaOptimizeCell"
    Report "ribbon: and no button inside it carries a size", _
           btnAt > 0 And btnAt < menuEnd And Not sizedInMenu, "a button inside the menu has a size"
End Sub

' AXM.11 (step 2): which of two workbooks "What changed?" takes for the
' newer before it asks its person: the one whose file was saved later,
' else the one in front, else the second. And the list's sentences, over
' the pairs VLA_Tests_Diff makes by hand: every kind of line, what a line
' keeps beside its words, a part that keeps two lines, and a fact said in
' the words its cell shows. The 91 cases of the door's file are the diff
' self-test's (? VlaDiffSelfTest()), which reads a file and is slow.
Private Sub TestWhatChanged()
    Dim newerIs As Long, failures As Long
    Dim findings As String
    Dim earlier As Date, later As Date
    earlier = DateSerial(2026, 12, 1) + TimeSerial(9, 0, 0)
    later = DateSerial(2026, 12, 1) + TimeSerial(9, 0, 1)
    VLA_IDE.VlaIdeWhatChangedOrder earlier, later, 1, newerIs
    CheckV "what changed: of two files the one saved later is taken for the newer", newerIs, 2
    VLA_IDE.VlaIdeWhatChangedOrder later, earlier, 2, newerIs
    CheckV "what changed: whichever of the two is in front", newerIs, 1
    VLA_IDE.VlaIdeWhatChangedOrder earlier, earlier, 1, newerIs
    CheckV "what changed: saved at the same moment, the workbook in front is the newer", newerIs, 1
    VLA_IDE.VlaIdeWhatChangedOrder 0, later, 1, newerIs
    CheckV "what changed: where one has no file to ask, the workbook in front is the newer", newerIs, 1
    VLA_IDE.VlaIdeWhatChangedOrder earlier, 0, 2, newerIs
    CheckV "what changed: and so where the other has none", newerIs, 2
    VLA_IDE.VlaIdeWhatChangedOrder 0, 0, 0, newerIs
    CheckV "what changed: neither in front and no file to ask, the second is the newer", newerIs, 2
    VLA_IDE.VlaIdeWhatChangedOrder earlier, earlier, 7, newerIs
    CheckV "what changed: a workbook in front that is neither of the two decides nothing", newerIs, 2
    failures = VLA_Tests_Diff.DiffTestList(findings)
    Report "what changed: the list's sentences, over the pairs made by hand", failures = 0, findings
    VLA_Diff.DiffBegin
    VLA_DiffList.DiffListEmpty
End Sub

' 0.6.1: Uninstall Frazaro deleted the dev workbook VLA.xlsm - the bare
' ribbon callback ran the dev workbook's own copy, and nothing asked
' which file ThisWorkbook was. VlaUninstallRefusal is that question;
' only a built add-in (IsAddin AND a .xlam name) may be uninstalled.
Private Sub TestUninstallGuard()
    Report "uninstall: refuses the dev workbook", _
           Len(VLA_IDE.VlaUninstallRefusal(False, "C:\repo\VLA.xlsm")) > 0, "no refusal"
    Report "uninstall: refuses a workbook even with an .xlam name", _
           Len(VLA_IDE.VlaUninstallRefusal(False, "C:\x\Frazaro_English.xlam")) > 0, "no refusal"
    Report "uninstall: refuses an IsAddin file that is not .xlam", _
           Len(VLA_IDE.VlaUninstallRefusal(True, "C:\repo\VLA.xlsm")) > 0, "no refusal"
    CheckV "uninstall: allows the built add-in", _
           VLA_IDE.VlaUninstallRefusal(True, "C:\x\Frazaro_English.xlam"), ""
    CheckV "uninstall: .xlam match ignores case", _
           VLA_IDE.VlaUninstallRefusal(True, "C:\x\Frazaro_Beta.XLAM"), ""
    Report "uninstall: this dev workbook itself is refused", _
           Len(VLA_IDE.VlaUninstallRefusal(ThisWorkbook.IsAddin, ThisWorkbook.FullName)) > 0, ThisWorkbook.FullName
    ' The leftover-files line names only Frazaro's own companions - the
    ' old one pointed at the repo's own scripts\ folder, beside a dev copy.
    CheckV "uninstall: prelude.vla is a companion", VLA_IDE.VlaIsUninstallCompanion("prelude.vla"), True
    CheckV "uninstall: companion match ignores case", VLA_IDE.VlaIsUninstallCompanion("English.VLA"), True
    CheckV "uninstall: espanol.vla is a companion", VLA_IDE.VlaIsUninstallCompanion("espanol.vla"), True
    CheckV "uninstall: a user's own .vla is not", VLA_IDE.VlaIsUninstallCompanion("alonzo.vla"), False
    CheckV "uninstall: a program file is not", VLA_IDE.VlaIsUninstallCompanion("instructions.txt"), False
End Sub

' =====================================================================
'  SEC.33: the rule by which Frazaro finds its own entry among the
'  add-ins Excel loads (VLA_IDE's VlaIdeAutoLoadTarget and its kin),
'  purely. The proof table is scripts\autoload.txt itself, read here a
'  line a case, because the installer's copy of the rule, in Pascal, is
'  held to that same file (tools\check_autoload_twin.ps1 -Run): a table
'  written out here would be a third statement of the cases. A case is
'  a pin, named by its line, and the count of them is a pin too, so a
'  file cut short fails; the check holds that number to the file's.
'  What the rule does to the registry is pinned in VLA_Tests_Host.bas
'  (TestAutoLoadRegistration).
' =====================================================================
Private Sub TestAutoLoadRule()
    Const AUTOLOAD_CASES As Long = 106
    Dim fileText As String
    On Error Resume Next
    fileText = ReadTextFileUtf8(FindDevFile("autoload.txt"))
    On Error GoTo 0
    Dim lines() As String
    lines = Split(Replace(fileText, vbCrLf, vbLf), vbLf)
    Dim i As Long, cases As Long
    Dim ln As String, why As String
    Dim holds As Boolean
    For i = LBound(lines) To UBound(lines)
        ln = AutoLoadCaseTrim(lines(i))
        If Len(ln) > 0 Then
            If Left$(ln, 1) <> "#" Then
                cases = cases + 1
                why = ""
                holds = AutoLoadCaseHolds(ln, why)
                Report "autoload: line " & (i + 1) & ", " & AutoLoadCaseKind(ln), holds, why & " in: " & ln
            End If
        End If
    Next i
    CheckV "autoload: scripts\autoload.txt holds its cases", cases, AUTOLOAD_CASES
End Sub

' A line or a field of the cases without the blanks at its two ends, a
' blank being a character of code 32 or below. The rule's own trim is
' private to VLA_IDE, and modules stay self-contained.
Private Function AutoLoadCaseTrim(ByVal s As String) As String
    Dim a As Long, b As Long, c As Long
    a = 1
    b = Len(s)
    Do While a <= b
        c = AscW(Mid$(s, a, 1))
        If c > 32 Then Exit Do
        If c < 0 Then Exit Do
        a = a + 1
    Loop
    Do While b >= a
        c = AscW(Mid$(s, b, 1))
        If c > 32 Then Exit Do
        If c < 0 Then Exit Do
        b = b - 1
    Loop
    AutoLoadCaseTrim = Mid$(s, a, b - a + 1)
End Function

' The kind a case begins with: its first field.
Private Function AutoLoadCaseKind(ByVal ln As String) As String
    Dim bar As Long
    bar = InStr(1, ln, "|", vbBinaryCompare)
    If bar > 0 Then
        AutoLoadCaseKind = AutoLoadCaseTrim(Left$(ln, bar - 1))
    Else
        AutoLoadCaseKind = ln
    End If
End Function

' The fields of s, parted by sep, each without the blanks at its ends.
' An empty text is one empty field.
Private Function AutoLoadCaseFields(ByVal s As String, ByVal sep As String) As String()
    Dim parts() As String
    Dim i As Long
    If Len(s) = 0 Then
        ReDim parts(0 To 0)
    Else
        parts = Split(s, sep)
    End If
    For i = LBound(parts) To UBound(parts)
        parts(i) = AutoLoadCaseTrim(parts(i))
    Next i
    AutoLoadCaseFields = parts
End Function

' Four hexadecimal digits as a number, or -1.
Private Function AutoLoadCaseHex(ByVal digits As String) As Long
    Dim i As Long, c As Long, n As Long
    AutoLoadCaseHex = -1
    If Len(digits) <> 4 Then Exit Function
    For i = 1 To 4
        c = AscW(Mid$(digits, i, 1))
        If c >= 48 And c <= 57 Then
            n = n * 16 + (c - 48)
        ElseIf c >= 65 And c <= 70 Then
            n = n * 16 + (c - 55)
        ElseIf c >= 97 And c <= 102 Then
            n = n * 16 + (c - 87)
        Else
            Exit Function
        End If
    Next i
    AutoLoadCaseHex = n
End Function

' A whole number written in digits alone, or -2.
Private Function AutoLoadCaseNumber(ByVal s As String) As Long
    Dim i As Long, c As Long, n As Long
    AutoLoadCaseNumber = -2
    If Len(s) = 0 Then Exit Function
    If Len(s) > 6 Then Exit Function
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 48 Then Exit Function
        If c > 57 Then Exit Function
        n = n * 10 + (c - 48)
    Next i
    AutoLoadCaseNumber = n
End Function

' A field with each {U+0041} made the character of that code.
Private Function AutoLoadCaseDecode(ByVal s As String) As String
    Dim i As Long, code As Long
    Dim decoded As String
    i = 1
    Do While i <= Len(s)
        code = -1
        If Mid$(s, i, 3) = "{U+" Then
            If Mid$(s, i + 7, 1) = "}" Then code = AutoLoadCaseHex(Mid$(s, i + 3, 4))
        End If
        If code >= 0 Then
            decoded = decoded & ChrW$(code)
            i = i + 8
        Else
            decoded = decoded & Mid$(s, i, 1)
            i = i + 1
        End If
    Loop
    AutoLoadCaseDecode = decoded
End Function

' A list of values as the cases write it: - no value, # not a text.
Private Sub AutoLoadCaseList(ByVal s As String, ByRef kinds() As Long, ByRef texts() As String)
    Dim parts() As String
    Dim i As Long
    parts = AutoLoadCaseFields(s, ";")
    ReDim kinds(0 To UBound(parts))
    ReDim texts(0 To UBound(parts))
    For i = 0 To UBound(parts)
        If parts(i) = "-" Then
            kinds(i) = VLA_IDE.VLA_AUTOLOAD_ABSENT
        ElseIf parts(i) = "#" Then
            kinds(i) = VLA_IDE.VLA_AUTOLOAD_OTHER
        Else
            kinds(i) = VLA_IDE.VLA_AUTOLOAD_TEXT
            texts(i) = AutoLoadCaseDecode(parts(i))
        End If
    Next i
End Sub

' The places up to the last that holds a value: the absent ones at a
' list's end say nothing.
Private Function AutoLoadCaseCount(ByRef kinds() As Long) As Long
    Dim n As Long
    n = UBound(kinds) + 1
    Do While n > 0
        If kinds(n - 1) <> VLA_IDE.VLA_AUTOLOAD_ABSENT Then Exit Do
        n = n - 1
    Loop
    AutoLoadCaseCount = n
End Function

Private Function AutoLoadCaseSame(ByRef aKinds() As Long, ByRef aTexts() As String, _
                                  ByRef bKinds() As Long, ByRef bTexts() As String) As Boolean
    Dim i As Long, n As Long
    n = AutoLoadCaseCount(aKinds)
    If n <> AutoLoadCaseCount(bKinds) Then Exit Function
    For i = 0 To n - 1
        If aKinds(i) <> bKinds(i) Then Exit Function
        If aKinds(i) = VLA_IDE.VLA_AUTOLOAD_TEXT Then
            If aTexts(i) <> bTexts(i) Then Exit Function
        End If
    Next i
    AutoLoadCaseSame = True
End Function

Private Function AutoLoadCaseShow(ByRef kinds() As Long, ByRef texts() As String) As String
    Dim i As Long, n As Long
    Dim shown As String
    n = AutoLoadCaseCount(kinds)
    If n = 0 Then
        AutoLoadCaseShow = "-"
        Exit Function
    End If
    For i = 0 To n - 1
        If i > 0 Then shown = shown & " ; "
        If kinds(i) = VLA_IDE.VLA_AUTOLOAD_ABSENT Then
            shown = shown & "-"
        ElseIf kinds(i) = VLA_IDE.VLA_AUTOLOAD_OTHER Then
            shown = shown & "#"
        Else
            shown = shown & texts(i)
        End If
    Next i
    AutoLoadCaseShow = shown
End Function

' One case: True when the rule answers as the line says, else why.
Private Function AutoLoadCaseHolds(ByVal ln As String, ByRef why As String) As Boolean
    Dim f() As String
    Dim n As Long, slot As Long, want As Long
    Dim got As String
    Dim kinds() As Long, texts() As String
    Dim wantKinds() As Long, wantTexts() As String
    f = AutoLoadCaseFields(ln, "|")
    n = UBound(f) + 1
    Select Case f(0)
        Case "target"
            If n <> 3 Then
                why = "a target case has three fields"
                Exit Function
            End If
            got = VLA_IDE.VlaIdeAutoLoadTarget(AutoLoadCaseDecode(f(1)))
            why = "got [" & got & "]"
            AutoLoadCaseHolds = (got = AutoLoadCaseDecode(f(2)))
        Case "names"
            If n <> 5 Then
                why = "a names case has five fields"
                Exit Function
            End If
            If VLA_IDE.VlaIdeAutoLoadNames(AutoLoadCaseDecode(f(1)), AutoLoadCaseDecode(f(2)), _
                                           AutoLoadCaseDecode(f(3))) Then
                got = "yes"
            Else
                got = "no"
            End If
            why = "got " & got
            If f(4) = "yes" Then
                AutoLoadCaseHolds = (got = "yes")
            ElseIf f(4) = "no" Then
                AutoLoadCaseHolds = (got = "no")
            Else
                why = "a names case ends in yes or no"
            End If
        Case "plan"
            If n <> 5 Then
                why = "a plan case has five fields"
                Exit Function
            End If
            AutoLoadCaseList f(3), kinds, texts
            AutoLoadCaseList f(4), wantKinds, wantTexts
            VLA_IDE.VlaIdeAutoLoadPlan kinds, texts, AutoLoadCaseDecode(f(1)), AutoLoadCaseDecode(f(2))
            why = "got " & AutoLoadCaseShow(kinds, texts)
            AutoLoadCaseHolds = AutoLoadCaseSame(kinds, texts, wantKinds, wantTexts)
        Case "slot"
            If n <> 5 Then
                why = "a slot case has five fields"
                Exit Function
            End If
            AutoLoadCaseList f(3), kinds, texts
            slot = VLA_IDE.VlaIdeAutoLoadSlot(kinds, texts, AutoLoadCaseDecode(f(1)), AutoLoadCaseDecode(f(2)))
            If f(4) = "already" Then
                want = -1
            Else
                want = AutoLoadCaseNumber(f(4))
            End If
            If slot < 0 Then
                why = "got already"
            Else
                why = "got " & slot
            End If
            AutoLoadCaseHolds = (slot = want)
        Case "place"
            If n <> 3 Then
                why = "a place case has three fields"
                Exit Function
            End If
            got = VLA_IDE.VlaIdeAutoLoadPlace(AutoLoadCaseNumber(f(1)))
            why = "got " & got
            AutoLoadCaseHolds = (got = f(2))
        Case Else
            why = "not a kind of case"
    End Select
End Function

' =====================================================================
'  S1: the whole-corpus goldens. Translates instructions.txt through the
'  Run path's own machinery - vocabulary loaded fresh from disk, step
'  tracking on (its default and the Run state) - and writes TWO
'  golden files beside the program: the complete generated VLA
'  (instructions_golden.vla) and the transpiled VBA (instructions_golden.vba).
'
'  git diff on the goldens is the total-pipeline witness: a pass that
'  claims to preserve behavior regenerates them and shows an EMPTY
'  diff; a pass that changes translation shows exactly what changed,
'  everywhere - not just where a fragment pin happened to look. Run
'  in every verification loop; commit golden changes DELIBERATELY
'  (a golden change is a contract change - say so in the commit).
'
'  Dev-only like everything in this module. Paths default beside the
'  dev workbook (the git working tree); pass others to golden a
'  different corpus. Leaves the loaded vocabulary in place, like a
'  Check would.
'
' =====================================================================
Public Function VlaWriteGoldens(Optional ByVal programPath As String = "", _
                                Optional ByVal vocabPath As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteGoldens"
    On Error GoTo failed
    ' S1.1 (maiden-run incident): the first draft assumed the corpus
    ' beside the workbook; the real layout keeps it in a scripts
    ' subfolder. Defaults now PROBE the known layouts instead of
    ' assuming one, and the refusal names every location tried plus
    ' the escape hatch. The deeper fix - one workbook-scoped path
    ' seam instead of per-tool guesses - is proposed item S6 on the
    ' Alpha 3 roadmap.
    If Len(programPath) = 0 Then programPath = FindDevFile("instructions.txt")
    If Len(vocabPath) = 0 Then vocabPath = FindDevFile("english.vla")
    If Len(Dir$(programPath)) = 0 Then Err.Raise 53, "VLA_Tests", "program file not found: " & programPath
    If Len(Dir$(vocabPath)) = 0 Then Err.Raise 53, "VLA_Tests", "vocabulary file not found: " & vocabPath

    Debug.Print "===== WRITE GOLDENS ====="
    EnglishResetGrammar
    Dim rules As Long
    rules = EnglishLoadVocabulary(vocabPath)
    Debug.Print "  vocabulary: " & rules & " rules from " & vocabPath

    ' The Run state: step tracking on. It is the module default and
    ' there is no state getter to save/restore; on IS the resting
    ' state, so the generator asserts it rather than assuming it.
    EnglishStepTracking True

    Dim program As String
    program = ReadTextFileUtf8(programPath)
    Dim vla As String
    vla = EnglishToVla(program)
    Dim vbaText As String
    vbaText = VlaTranspile(vla)

    Dim vlaPath As String, vbaPath As String
    vlaPath = GoldenPathFor(programPath, ".vla")
    vbaPath = GoldenPathFor(programPath, ".vba")
    ' TER-5: the .vla golden carries a GENERATED stamp, so Lint VLA refuses
    ' it by name - it is regenerated, never hand-formatted (it is not even
    ' in house style). Added after VlaTranspile, so the .vba golden is
    ' untouched, and deterministic, so an unchanged corpus still diffs
    ' empty after the one deliberate change that adds it.
    ' TER-6: written UTF-8, like every other .vla this project writes.
    WriteTextFile vlaPath, "; GENERATED by VlaWriteGoldens from " & _
        Mid$(programPath, InStrRev(programPath, Application.PathSeparator) + 1) & _
        " - do not hand-edit or lint; regenerate with VlaWriteGoldens." & vbCrLf & vla, utf8:=True
    WriteTextFile vbaPath, vbaText
    Debug.Print "  wrote " & Len(vla) & " chars -> " & vlaPath
    Debug.Print "  wrote " & Len(vbaText) & " chars -> " & vbaPath
    Debug.Print "  (git diff is the witness: empty = behavior preserved;"
    Debug.Print "   a golden change is a contract change - commit it deliberately)"
    Debug.Print "===== GOLDENS WRITTEN ====="
    VlaWriteGoldens = True
    Exit Function
failed:
    Debug.Print "  GOLDENS FAILED: " & Err.Description
End Function

' =====================================================================
'  IN.3.5: the interpreter's own VlaWriteGoldens. instructions_golden.vla/
'  .vba witness the WHOLE-CORPUS emitter pipeline; nothing played that
'  role for the interpreter, and IN.9 makes the interpreter the
'  runtime, not a side experiment - "making the interpreter the
'  runtime demotes the primary golden with it," per the roadmap entry
'  this implements. VlaWriteInterpreterGoldens is that replacement,
'  scoped honestly to what VLA_Interpreter.bas can run TODAY: the
'  walking skeleton's own ten-form demo program (VlaSkeletonDemoVla),
'  not instructions.txt - the interpreter cannot run the real corpus until
'  IN.2 exists, and this golden's whole point is to be a behavior
'  witness for code that actually runs, not an aspiration. Same
'  discipline as VlaWriteGoldens: run by hand from the Immediate
'  window, commit a changed golden deliberately, empty git diff is
'  the pass.
' =====================================================================
Public Function VlaWriteInterpreterGoldens() As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteInterpreterGoldens"
    On Error GoTo failed
    Debug.Print "===== WRITE INTERPRETER GOLDEN ====="
    Dim english As String
    Dim vla As String
    vla = VLA_Interpreter.VlaSkeletonDemoVla(english)
    VLA_Interpreter.VlaInterpret vla
    Dim effectLog As String
    effectLog = VLA_Interpreter.VlaInterpreterEffectLog()

    Dim goldenPath As String
    goldenPath = ThisWorkbook.Path & Application.PathSeparator & "scripts" & _
                 Application.PathSeparator & "interpreter_golden.txt"
    WriteTextFile goldenPath, effectLog
    Debug.Print "  wrote " & Len(effectLog) & " chars -> " & goldenPath
    Debug.Print "  (git diff is the witness: empty = interpreter behavior preserved;"
    Debug.Print "   a golden change is a contract change - commit it deliberately)"
    Debug.Print "===== INTERPRETER GOLDEN WRITTEN ====="
    VlaWriteInterpreterGoldens = True
    Exit Function
failed:
    Debug.Print "  INTERPRETER GOLDEN FAILED: " & Err.Description
End Function

' Convenience: both golden writers in one call (owner request, same
' spirit as VLA_Tests_Host.bas's VlaSelfTests). Lives here rather than
' split across a wrapper module - both VlaWriteGoldens and
' VlaWriteInterpreterGoldens already live in this module, so this is a
' same-module convenience, not a new cross-module dependency. Each
' writer keeps running (and printing) even if the other fails, so one
' broken golden never hides the other's result; the grammar reset both
' already do individually happens twice here, harmlessly redundant -
' same "reload vocab afterwards" caveat VlaSelfTest already carries.
Public Function VlaGoldens() As Boolean
    VLA_Provenance.VlaClosedToCells "VlaGoldens"
    Dim corpusOk As Boolean, interpOk As Boolean
    corpusOk = VlaWriteGoldens()
    interpOk = VlaWriteInterpreterGoldens()
    Debug.Print "===== VLA GOLDENS: " & IIf(corpusOk, "corpus PASS", "corpus FAILED") & _
                ", " & IIf(interpOk, "interpreter PASS", "interpreter FAILED") & " ====="
    Debug.Print "(grammar was reset twice - Reload vocabulary before the next Run)"
    VlaGoldens = corpusOk And interpOk
End Function

' PORT.6 (slice 6b): the token golden. scripts/tokenize.txt holds programs,
' each under a line "=== <name>" (lines before the first header are
' ignored); this writes EnglishTokenReport's reading of every program to
' scripts/tokenize_golden.txt under the same header, or one line
' "REFUSED<TAB><line><TAB><id><TAB><message>" where EnTokenize refuses it.
' The core's tokenizer (core/src/english/tokenize.rs) is held to the file by
' its own test, so a tokenizer change here is a golden change there: run
' this, then git diff, as for VlaWriteGoldens. A program's lines are joined
' with a line feed, exactly as they stand in the file; the file's own
' trailing line break gives the last program a trailing one, and the core's
' reader of the fixture splits it the same way.
Public Function VlaWriteTokenGolden(Optional ByVal fixturePath As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteTokenGolden"
    On Error GoTo failed
    If Len(fixturePath) = 0 Then fixturePath = FindDevFile("tokenize.txt")
    If Len(Dir$(fixturePath)) = 0 Then Err.Raise 53, "VLA_Tests", "fixture file not found: " & fixturePath
    Debug.Print "===== WRITE TOKEN GOLDEN ====="
    Dim lines() As String
    lines = Split(Replace(ReadTextFileUtf8(fixturePath), vbCrLf, vbLf), vbLf)
    Dim outText As String, header As String, program As String, ln As String
    Dim haveSection As Boolean, firstLine As Boolean
    Dim sections As Long
    Dim i As Long
    For i = LBound(lines) To UBound(lines) + 1
        If i <= UBound(lines) Then ln = lines(i) Else ln = "=== "   ' one past: flushes the last section
        If Left$(ln, 4) = "=== " Then
            If haveSection Then
                outText = outText & header & vbCrLf & TokenReportOrRefusal(program)
                sections = sections + 1
            End If
            header = ln
            program = ""
            haveSection = True
            firstLine = True
        ElseIf haveSection Then
            If firstLine Then
                program = ln
                firstLine = False
            Else
                program = program & vbLf & ln
            End If
        End If
    Next i
    ' The writer adds one trailing break (WriteTextFile), so the report's own
    ' last break is dropped first: the file ends with exactly one.
    If Right$(outText, 2) = vbCrLf Then outText = Left$(outText, Len(outText) - 2)
    Dim goldenPath As String
    goldenPath = GoldenPathFor(fixturePath, ".txt")
    WriteTextFile goldenPath, outText, utf8:=True
    Debug.Print "  " & sections & " programs -> " & goldenPath
    Debug.Print "  (git diff is the witness: empty = the core's tokenizer prediction held)"
    Debug.Print "===== TOKEN GOLDEN WRITTEN ====="
    VlaWriteTokenGolden = True
    Exit Function
failed:
    Debug.Print "  TOKEN GOLDEN FAILED: " & Err.Description
End Function

' One program's report, or its refusal as the golden records it. The
' description is captured before the handler is cleared (On Error GoTo 0
' resets Err), and the id comes from the message seam's own record.
Private Function TokenReportOrRefusal(ByVal program As String) As String
    On Error GoTo refused
    VLA_Messages.VlaClearLastRaisedMsg
    TokenReportOrRefusal = VLA_SentenceEngine.EnglishTokenReport(program)
    Exit Function
refused:
    Dim d As String
    d = Err.Description
    On Error GoTo 0
    TokenReportOrRefusal = "REFUSED" & vbTab & VLA_SentenceEngine.EnglishLastErrorLine() & vbTab & _
                           VLA_Messages.VlaLastRaisedMsgId() & vbTab & d & vbCrLf
End Function

' PORT.6 (slice 6f): the refusal golden. scripts/refusals.txt holds cases,
' each under a line "=== program <name>" or "=== phrasebook <name>"; this
' writes the reference's reading of every case to refusals_golden.txt
' beside it: the header, then REFUSED<TAB><line><TAB><id><TAB><text>, or
' TRANSLATED, or LOADED<TAB><n> rules, where the reference does not refuse.
' A program case translates through EnglishToVla after english.vla has
' loaded from its text (a line of exactly "---" inside the case divides a
' phrasebook text, loaded first under the case's name, from the program);
' a phrasebook case loads after english.vla under the case's name. The
' core's refusals.rs reads the same fixture the same way and is held to
' this file by its own test, so every refusal id on the path is compared
' in the situation that raises it, text and all. Dev-only, like
' VlaWriteTokenGolden: run it, then git diff.
Public Function VlaWriteRefusalGolden(Optional ByVal fixturePath As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteRefusalGolden"
    On Error GoTo failed
    If Len(fixturePath) = 0 Then fixturePath = FindDevFile("refusals.txt")
    If Len(Dir$(fixturePath)) = 0 Then Err.Raise 53, "VLA_Tests", "fixture file not found: " & fixturePath
    Debug.Print "===== WRITE REFUSAL GOLDEN ====="
    Dim englishText As String
    englishText = ReadTextFileUtf8(FindDevFile("english.vla"))
    EnglishStepTracking True
    Dim lines() As String
    lines = Split(Replace(ReadTextFileUtf8(fixturePath), vbCrLf, vbLf), vbLf)
    Dim outText As String, header As String, body As String, ln As String, rec As String
    Dim haveSection As Boolean, firstLine As Boolean
    Dim sections As Long, nRefused As Long
    Dim i As Long
    For i = LBound(lines) To UBound(lines) + 1
        If i <= UBound(lines) Then ln = lines(i) Else ln = "=== "   ' one past: flushes the last section
        If Left$(ln, 4) = "=== " Then
            If haveSection Then
                rec = RefusalReportFor(header, body, englishText)
                If Left$(rec, 7) = "REFUSED" Then nRefused = nRefused + 1
                outText = outText & header & vbCrLf & rec
                sections = sections + 1
            End If
            header = ln
            body = ""
            haveSection = True
            firstLine = True
        ElseIf haveSection Then
            If firstLine Then
                body = ln
                firstLine = False
            Else
                body = body & vbLf & ln
            End If
        End If
    Next i
    ' The writer adds one trailing break (WriteTextFile), so the report's own
    ' last break is dropped first: the file ends with exactly one.
    If Right$(outText, 2) = vbCrLf Then outText = Left$(outText, Len(outText) - 2)
    Dim goldenPath As String
    goldenPath = GoldenPathFor(fixturePath, ".txt")
    WriteTextFile goldenPath, outText, utf8:=True
    EnglishResetGrammar
    Debug.Print "  " & sections & " cases, " & nRefused & " refused -> " & goldenPath
    Debug.Print "  (git diff is the witness: empty = the core's prediction held)"
    Debug.Print "===== REFUSAL GOLDEN WRITTEN ====="
    VlaWriteRefusalGolden = True
    Exit Function
failed:
    Debug.Print "  REFUSAL GOLDEN FAILED: " & Err.Description
End Function

' One case's record. The header's second word is the kind and the rest the
' name; english.vla loads first, from its text, under its own name. The
' description is captured before the handler is cleared (On Error GoTo 0
' resets Err), the id comes from the message seam's own record, and the
' line is EnglishLastErrorLine() for a program (EnglishToVla sets it for
' the translation) and "-" for a phrasebook (a loader's refusal carries its
' own location, and no translation of the case's own set the line).
Private Function RefusalReportFor(ByVal header As String, ByVal body As String, _
                                  ByVal englishText As String) As String
    Dim caseKind As String, caseName As String
    caseKind = Mid$(header, 5)
    If InStr(caseKind, " ") > 0 Then
        caseName = Mid$(caseKind, InStr(caseKind, " ") + 1)
        caseKind = Left$(caseKind, InStr(caseKind, " ") - 1)
    End If
    Dim book As String, program As String
    Dim p As Long
    If caseKind = "program" Then
        p = InStr(body, vbLf & "---" & vbLf)
        If p > 0 Then
            book = Left$(body, p - 1)
            program = Mid$(body, p + 5)
        Else
            program = body
        End If
    Else
        book = body
    End If
    Dim n As Long
    On Error GoTo refused
    VLA_Messages.VlaClearLastRaisedMsg
    EnglishResetGrammar
    EnglishLoadVocabularyText englishText, "english.vla"
    If caseKind = "program" Then
        If Len(book) > 0 Then EnglishLoadVocabularyText book, caseName
        EnglishToVla program
        RefusalReportFor = "TRANSLATED" & vbCrLf
    Else
        n = EnglishLoadVocabularyText(book, caseName)
        RefusalReportFor = "LOADED" & vbTab & n & " rules" & vbCrLf
    End If
    Exit Function
refused:
    Dim d As String
    d = Err.Description
    On Error GoTo 0
    Dim lineCol As String
    If caseKind = "program" Then lineCol = CStr(EnglishLastErrorLine()) Else lineCol = "-"
    RefusalReportFor = "REFUSED" & vbTab & lineCol & vbTab & VLA_Messages.VlaLastRaisedMsgId() & vbTab & d & vbCrLf
End Function

' The readings golden. english.vla's readings as this engine makes them:
' every sentence its rules and the engine's own can make and every proof's
' sentence, each with the rule that read it and the VLA it wrote, or its
' refusal's id (VLA_SentenceEngine.EnglishReadingsInto has the row and the
' order), written to english_readings.txt beside the phrasebook. The core's
' readings.rs writes the same rows by the port's matcher and is held to
' this file by its own test, so the two engines are compared on every
' sentence the rules can make, where the proofs compare them on the
' sentences somebody wrote. A rule of english.vla added or changed, or an
' arm of the sentence engine, is a golden change there: run this, then the
' core's test (cargo test -p frazaro-core --lib english::readings), which
' names the rows the two engines read differently; a row written
' (raised ...) is an error of this engine's that is no refusal, and the
' port writes none. english.vla loads from its text, under its own name, as
' VlaWriteRefusalGolden loads it, and the grammar is reset at the end.
' Dev-only, like VlaWriteTokenGolden. It is slow beside its kin: every
' sentence is tokenized and parsed, about four times the proofs of a load.
Public Function VlaWriteReadingsGolden(Optional ByVal vocabPath As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteReadingsGolden"
    On Error GoTo failed
    If Len(vocabPath) = 0 Then vocabPath = FindDevFile("english.vla")
    If Len(Dir$(vocabPath)) = 0 Then Err.Raise 53, "VLA_Tests", "phrasebook not found: " & vocabPath
    Debug.Print "===== WRITE READINGS GOLDEN ====="
    Dim started As Double
    started = Timer
    Dim rows As String, summary As String
    VLA_SentenceEngine.EnglishReadingsInto ReadTextFileUtf8(vocabPath), Dir$(vocabPath), rows, summary
    ' "english.vla" -> "english_readings.txt", beside it.
    Dim goldenPath As String, dotPos As Long
    dotPos = InStrRev(vocabPath, ".")
    If dotPos > InStrRev(vocabPath, "\") Then
        goldenPath = Left$(vocabPath, dotPos - 1) & "_readings.txt"
    Else
        goldenPath = vocabPath & "_readings.txt"
    End If
    ' The writer adds the one trailing break (WriteTextFile); the rows end
    ' with none.
    WriteTextFile goldenPath, rows, utf8:=True
    EnglishResetGrammar
    Debug.Print "  -> " & goldenPath & " (" & Format$(Timer - started, "0") & " s)"
    Debug.Print "  (the core's test is the witness: cargo test -p frazaro-core --lib english::readings)"
    Debug.Print "  (grammar was reset - Reload vocabulary before the next Run)"
    Debug.Print "===== READINGS GOLDEN WRITTEN: " & summary & " ====="
    VlaWriteReadingsGolden = True
    Exit Function
failed:
    Debug.Print "  READINGS GOLDEN FAILED: " & Err.Description
End Function

' AXM.7: the refers golden. scripts/refers.txt holds cases, each under a
' line "=== <name>": the first line of a case is the cell holding the
' formula, spelled as a refers row spells its first field (Model!B3,
' 'Q1 Data'!C5), and the lines after it are the formula with its =. This
' writes VLA_Refers' reading of every case to refers_golden.txt beside
' it: the header, then one line per reference in formula order,
' <kind><TAB><the token as written><TAB><the second field of its refers
' row>, or NONE where the formula holds none, then R1C1<TAB><the formula
' rendered relative to the cell>. The core's refers.rs (PORT.8, slice 8b)
' reads the same fixture and is held to this file by its own test, and
' tools/check_refers_golden.ps1 holds the pair's shape and the kinds
' reached. Dev-only, like VlaWriteTokenGolden: run it, then git diff.
Public Function VlaWriteRefersGolden(Optional ByVal fixturePath As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteRefersGolden"
    On Error GoTo failed
    If Len(fixturePath) = 0 Then fixturePath = FindDevFile("refers.txt")
    If Len(Dir$(fixturePath)) = 0 Then Err.Raise 53, "VLA_Tests", "fixture file not found: " & fixturePath
    Debug.Print "===== WRITE REFERS GOLDEN ====="
    Dim lines() As String
    lines = Split(Replace(ReadTextFileUtf8(fixturePath), vbCrLf, vbLf), vbLf)
    Dim outText As String, header As String, body As String, ln As String
    Dim haveSection As Boolean, firstLine As Boolean
    Dim sections As Long, nRefs As Long
    Dim i As Long
    For i = LBound(lines) To UBound(lines) + 1
        If i <= UBound(lines) Then ln = lines(i) Else ln = "=== "   ' one past: flushes the last section
        If Left$(ln, 4) = "=== " Then
            If haveSection Then
                outText = outText & header & vbCrLf & RefersReportFor(body, nRefs)
                sections = sections + 1
            End If
            header = ln
            body = ""
            haveSection = True
            firstLine = True
        ElseIf haveSection Then
            If firstLine Then
                body = ln
                firstLine = False
            Else
                body = body & vbLf & ln
            End If
        End If
    Next i
    ' The writer adds one trailing break (WriteTextFile), so the report's own
    ' last break is dropped first: the file ends with exactly one.
    If Right$(outText, 2) = vbCrLf Then outText = Left$(outText, Len(outText) - 2)
    Dim goldenPath As String
    goldenPath = GoldenPathFor(fixturePath, ".txt")
    WriteTextFile goldenPath, outText, utf8:=True
    Debug.Print "  " & sections & " cases, " & nRefs & " references -> " & goldenPath
    Debug.Print "  (git diff is the witness: empty = the prediction held)"
    Debug.Print "===== REFERS GOLDEN WRITTEN ====="
    VlaWriteRefersGolden = True
    Exit Function
failed:
    Debug.Print "  REFERS GOLDEN FAILED: " & Err.Description
End Function

' One case's record: its first line is the cell, the rest the formula,
' blank lines at the end dropped (the fixture's own last line is one).
' BAD HOME names a cell line the reader could not read, which
' check_refers_golden.ps1 fails.
Private Function RefersReportFor(ByVal body As String, ByRef nRefs As Long) As String
    Dim homeText As String, formulaText As String
    Dim p As Long
    p = InStr(1, body, vbLf, vbBinaryCompare)
    If p > 0 Then
        homeText = Left$(body, p - 1)
        formulaText = Mid$(body, p + 1)
    Else
        homeText = body
    End If
    Do While Right$(formulaText, 1) = vbLf
        formulaText = Left$(formulaText, Len(formulaText) - 1)
    Loop
    Dim homeSheet As String, homeRow As Long, homeCol As Long
    If Not VLA_Refers.RefersParseHome(homeText, homeSheet, homeRow, homeCol) Then
        RefersReportFor = "BAD HOME" & vbTab & homeText & vbCrLf
        Exit Function
    End If
    Dim refs() As FormulaRef
    Dim cnt As Long, i As Long
    Dim outText As String
    cnt = VLA_Refers.RefersScan(formulaText, refs)
    If cnt = 0 Then
        outText = "NONE" & vbCrLf
    Else
        For i = 1 To cnt
            outText = outText & refs(i).Kind & vbTab & refs(i).Written & vbTab & _
                      VLA_Refers.RefersSpell(refs(i), homeSheet) & vbCrLf
        Next i
    End If
    nRefs = nRefs + cnt
    RefersReportFor = outText & "R1C1" & vbTab & VLA_Refers.RefersR1C1(formulaText, homeRow, homeCol) & vbCrLf
End Function

' SEC.15: the egress golden. scripts/egress.txt holds cases, each under a
' line "=== <name>": the lines of a case are one text as the formula sink
' receives it (what "Put formula ... into cell ..." hands to
' VlaSetFormula). This writes VlaFormulaEgress' reading of every case to
' egress_golden.txt beside it: the header, then one line, REFUSED<TAB><the
' function named, or DDE for a DDE link> or WRITTEN. The core's egress.rs
' reads the same fixture and is held to this file by its own test, and
' tools/check_egress_golden.ps1 holds the pair's shape, the two lists
' equal and every listed name reached. Dev-only, like VlaWriteTokenGolden:
' run it, then git diff.
Public Function VlaWriteEgressGolden(Optional ByVal fixturePath As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteEgressGolden"
    On Error GoTo failed
    If Len(fixturePath) = 0 Then fixturePath = FindDevFile("egress.txt")
    If Len(Dir$(fixturePath)) = 0 Then Err.Raise 53, "VLA_Tests", "fixture file not found: " & fixturePath
    Debug.Print "===== WRITE EGRESS GOLDEN ====="
    Dim lines() As String
    lines = Split(Replace(ReadTextFileUtf8(fixturePath), vbCrLf, vbLf), vbLf)
    Dim outText As String, header As String, body As String, ln As String, rec As String
    Dim haveSection As Boolean, firstLine As Boolean
    Dim sections As Long, refused As Long
    Dim i As Long
    For i = LBound(lines) To UBound(lines) + 1
        If i <= UBound(lines) Then ln = lines(i) Else ln = "=== "   ' one past: flushes the last section
        If Left$(ln, 4) = "=== " Then
            If haveSection Then
                rec = EgressReportFor(body)
                If Left$(rec, 7) = "REFUSED" Then refused = refused + 1
                outText = outText & header & vbCrLf & rec
                sections = sections + 1
            End If
            header = ln
            body = ""
            haveSection = True
            firstLine = True
        ElseIf haveSection Then
            If firstLine Then
                body = ln
                firstLine = False
            Else
                body = body & vbLf & ln
            End If
        End If
    Next i
    ' The writer adds one trailing break (WriteTextFile), so the report's own
    ' last break is dropped first: the file ends with exactly one.
    If Right$(outText, 2) = vbCrLf Then outText = Left$(outText, Len(outText) - 2)
    Dim goldenPath As String
    goldenPath = GoldenPathFor(fixturePath, ".txt")
    WriteTextFile goldenPath, outText, utf8:=True
    Debug.Print "  " & sections & " cases, " & refused & " refused -> " & goldenPath
    Debug.Print "  (git diff is the witness: empty = the prediction held)"
    Debug.Print "===== EGRESS GOLDEN WRITTEN ====="
    VlaWriteEgressGolden = True
    Exit Function
failed:
    Debug.Print "  EGRESS GOLDEN FAILED: " & Err.Description
End Function

' One case's record: the text (blank lines at its end dropped, the
' fixture's own last line being one) read by the scan, REFUSED and the
' name it gives, or WRITTEN, one line.
Private Function EgressReportFor(ByVal body As String) As String
    Do While Right$(body, 1) = vbLf
        body = Left$(body, Len(body) - 1)
    Loop
    Dim found As String
    found = VLA_Runtime.VlaFormulaEgress(body)
    If Len(found) > 0 Then
        EgressReportFor = "REFUSED" & vbTab & found & vbCrLf
    Else
        EgressReportFor = "WRITTEN" & vbCrLf
    End If
End Function

' VLA.3: the expand golden. scripts/expand.txt holds cases, each under a
' line "=== <name>": the lines of a case are one VLA text, expanded to its
' fixpoint under the prelude as VlaExpandText expands it. This writes
' every case's record to expand_golden.txt beside it: the header, then
' EXPANDED<TAB><the applications that fired> and the text VlaExpandText
' prints, or REFUSED<TAB><the catalogue's id><TAB><the text>. vla-lang
' reads the same fixture and is held to this file by its own test
' (tests/expand_golden.rs), and tools/check_expand_golden.ps1 holds the
' pair's shape and every primitive reached. Dev-only, like
' VlaWriteRefersGolden: run it, then git diff.
Public Function VlaWriteExpandGolden(Optional ByVal fixturePath As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteExpandGolden"
    On Error GoTo failed
    If Len(fixturePath) = 0 Then fixturePath = FindDevFile("expand.txt")
    If Len(Dir$(fixturePath)) = 0 Then Err.Raise 53, "VLA_Tests", "fixture file not found: " & fixturePath
    Debug.Print "===== WRITE EXPAND GOLDEN ====="
    Dim lines() As String
    lines = Split(Replace(ReadTextFileUtf8(fixturePath), vbCrLf, vbLf), vbLf)
    Dim outText As String, header As String, body As String, ln As String, rec As String
    Dim haveSection As Boolean, firstLine As Boolean
    Dim sections As Long, refused As Long
    Dim i As Long
    For i = LBound(lines) To UBound(lines) + 1
        If i <= UBound(lines) Then ln = lines(i) Else ln = "=== "   ' one past: flushes the last section
        If Left$(ln, 4) = "=== " Then
            If haveSection Then
                rec = ExpandReportFor(body)
                If Left$(rec, 7) = "REFUSED" Then refused = refused + 1
                outText = outText & header & vbCrLf & rec
                sections = sections + 1
            End If
            header = ln
            body = ""
            haveSection = True
            firstLine = True
        ElseIf haveSection Then
            If firstLine Then
                body = ln
                firstLine = False
            Else
                body = body & vbLf & ln
            End If
        End If
    Next i
    ' The writer adds one trailing break (WriteTextFile), so the report's own
    ' last break is dropped first: the file ends with exactly one.
    If Right$(outText, 2) = vbCrLf Then outText = Left$(outText, Len(outText) - 2)
    Dim goldenPath As String
    goldenPath = GoldenPathFor(fixturePath, ".txt")
    WriteTextFile goldenPath, outText, utf8:=True
    Debug.Print "  " & sections & " cases, " & refused & " refused -> " & goldenPath
    Debug.Print "  (git diff is the witness: empty = the prediction held)"
    Debug.Print "===== EXPAND GOLDEN WRITTEN ====="
    VlaWriteExpandGolden = True
    Exit Function
failed:
    Debug.Print "  EXPAND GOLDEN FAILED: " & Err.Description
End Function

' One case's record: the text, blank lines at its end dropped, expanded to
' its fixpoint - EXPANDED, the applications fired and the printed text,
' its last break dropped - or REFUSED, the id and the text of the refusal.
' VLA.11: a line of the case that begins ";door " is a door's (parameter word
' value) form, given before the case expands (VlaSetParameters) and forgotten
' after it, on every way out; to the reader it is a comment, so the case's
' lines count alike in both implementations.
Private Function ExpandReportFor(ByVal body As String) As String
    Do While Right$(body, 1) = vbLf
        body = Left$(body, Len(body) - 1)
    Loop
    Dim t As String, d As String
    Dim fired As Long
    Dim door As String
    Dim ln As Variant
    For Each ln In Split(body, vbLf)
        If Left$(CStr(ln), 6) = ";door " Then door = door & Mid$(CStr(ln), 7) & vbLf
    Next
    On Error GoTo refused
    VLA_Messages.VlaClearLastRaisedMsg
    VLA.VlaClearParameters
    If Len(door) > 0 Then VLA.VlaSetParameters door
    t = VlaExpandText(body, True, fired)
    VLA.VlaClearParameters
    If Right$(t, 2) = vbCrLf Then t = Left$(t, Len(t) - 2)
    ExpandReportFor = "EXPANDED" & vbTab & fired & vbCrLf & t & vbCrLf
    Exit Function
refused:
    d = Err.Description
    On Error GoTo 0
    VLA.VlaClearParameters
    ExpandReportFor = "REFUSED" & vbTab & VLA_Messages.VlaLastRaisedMsgId() & vbTab & d & vbCrLf
End Function

' VLA.5: dev-only, not in VlaSelfTest - the loop's cost against the walk it
' replaces, timed by Timer (a tick about 16 ms), each case once: the kit's
' cells walker over 2,000 entries, which splices the rest of its list into
' its next call at every step, and the loop over 2,000 and over 10,000.
' The numbers are printed for VLA.5's record in BETA_REARVIEW.md.
Public Function VlaMeasureEach() As Boolean
    VLA_Provenance.VlaClosedToCells "VlaMeasureEach"
    Dim walker As String, looped As String
    walker = "(defmacro (cells sheet & entries) (quote-if (null? entries) (begin) (begin " & _
        "(cell sheet (car (car entries)) (car (cdr (car entries)))) " & _
        "(quasiquote (cells (unquote sheet) (unquote-splicing (cdr entries)))))))"
    looped = "(defmacro (cells sheet & entries) (each (entry entries) " & _
        "(cell sheet (car entry) (car (cdr entry)))))"
    Debug.Print "===== MEASURE EACH ====="
    MeasureEachCase "the walker", walker, 2000
    MeasureEachCase "the loop", looped, 2000
    MeasureEachCase "the loop", looped, 10000
    Debug.Print "===== MEASURED ====="
    VlaMeasureEach = True
End Function

' VLA.5: one of VlaMeasureEach's cases: n entries ("A1" 1) ... in one call,
' expanded to the fixpoint under the prelude, its time, its applications and
' its text's length printed, or the refusal it met.
Private Sub MeasureEachCase(ByVal what As String, ByVal macroText As String, ByVal n As Long)
    Dim parts() As String
    ReDim parts(1 To n)
    Dim i As Long
    For i = 1 To n
        parts(i) = "(""A" & i & """ " & i & ")"
    Next
    Dim src As String
    src = macroText & vbCrLf & "(cells ""S"" " & Join(parts, " ") & ")"
    Dim fired As Long
    Dim t As String, d As String
    Dim t0 As Double, ms As Double
    t0 = Timer
    On Error Resume Next
    t = VlaExpandText(src, True, fired)
    d = Err.Description
    On Error GoTo 0
    ms = (Timer - t0) * 1000#
    If ms < 0 Then ms = ms + 86400000#   ' Timer wraps at midnight
    If Len(d) > 0 Then
        Debug.Print "  " & what & ", " & n & " entries: refused - " & d
    Else
        Debug.Print "  " & what & ", " & n & " entries: " & Format$(ms, "0") & " ms, " & fired & " application(s), " & Len(t) & " characters"
    End If
End Sub

' KERNEL.47: the number formats golden. scripts/formats.txt holds cases,
' each under a line "=== <name>": the first line of a case is a format
' code as Range.NumberFormat takes it, and each line after it a value the
' code draws, a number in the record's spelling or a text after an
' apostrophe ('abc), Excel's own mark for a text. This has Excel draw
' every case in a workbook it adds and closes unsaved, and writes
' formats_golden.txt beside the fixture: the header, then CODE<TAB><the
' code as Range.NumberFormat reads it back>, or REFUSED<TAB><Excel's error
' number> for a code Excel does not take, then one line a value, <the
' value as written><TAB><Range.Text in a column 255 characters wide>.
' vla-lang's numfmt.rs reads the same fixture and is held to this file by
' its own test, and tools/check_formats_golden.ps1 holds the pair's shape
' and the constructs reached. Dev-only, like VlaWriteRefersGolden: run it,
' then git diff. It adds a workbook, which can move the VBE's project, so
' click a module's code window before the next Immediate command.
Public Function VlaWriteFormatsGolden(Optional ByVal fixturePath As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteFormatsGolden"
    Dim scratchWb As Workbook
    On Error GoTo failed
    If Len(fixturePath) = 0 Then fixturePath = FindDevFile("formats.txt")
    If Len(Dir$(fixturePath)) = 0 Then Err.Raise 53, "VLA_Tests", "fixture file not found: " & fixturePath
    Debug.Print "===== WRITE FORMATS GOLDEN ====="
    Dim lines() As String
    lines = Split(Replace(ReadTextFileUtf8(fixturePath), vbCrLf, vbLf), vbLf)
    Set scratchWb = Workbooks.Add
    Dim target As Range
    Set target = scratchWb.Worksheets(1).Cells(1, 1)
    target.EntireColumn.ColumnWidth = 255
    Dim outText As String, ln As String, fmtCode As String
    Dim haveSection As Boolean, codeLine As Boolean, accepted As Boolean
    Dim sections As Long, nValues As Long, nRefused As Long
    Dim i As Long
    For i = LBound(lines) To UBound(lines)
        ln = lines(i)
        If Left$(ln, 4) = "=== " Then
            outText = outText & ln & vbCrLf
            haveSection = True
            codeLine = True
            sections = sections + 1
        ElseIf haveSection And Len(ln) > 0 Then
            If codeLine Then
                fmtCode = ln
                outText = outText & FormatsCodeRecord(target, fmtCode, accepted)
                If Not accepted Then nRefused = nRefused + 1
                codeLine = False
            ElseIf accepted Then
                outText = outText & ln & vbTab & FormatsDrawn(target, fmtCode, ln) & vbCrLf
                nValues = nValues + 1
            End If
        End If
    Next i
    scratchWb.Close SaveChanges:=False
    Set scratchWb = Nothing
    ' The writer adds one trailing break (WriteTextFile), so the report's own
    ' last break is dropped first: the file ends with exactly one.
    If Right$(outText, 2) = vbCrLf Then outText = Left$(outText, Len(outText) - 2)
    Dim goldenPath As String
    goldenPath = GoldenPathFor(fixturePath, ".txt")
    WriteTextFile goldenPath, outText, utf8:=True
    Debug.Print "  " & sections & " cases, " & nValues & " values, " & nRefused & " codes Excel refused -> " & goldenPath
    Debug.Print "  (git diff is the witness: empty = the prediction held)"
    Debug.Print "===== FORMATS GOLDEN WRITTEN ====="
    VlaWriteFormatsGolden = True
    Exit Function
failed:
    Dim failNo As Long, failWords As String
    failNo = Err.Number
    failWords = Err.Description
    On Error Resume Next
    If Not scratchWb Is Nothing Then scratchWb.Close SaveChanges:=False
    On Error GoTo 0
    Debug.Print "  FORMATS GOLDEN FAILED: " & failWords & " (" & failNo & ")"
End Function

' A case's code given to Excel: CODE and the code as Excel reads it back,
' or REFUSED and Excel's error number where Excel takes no such code.
Private Function FormatsCodeRecord(ByVal target As Range, ByVal fmtCode As String, _
                                   ByRef accepted As Boolean) As String
    Dim n As Long
    On Error Resume Next
    target.NumberFormat = fmtCode
    n = Err.Number
    On Error GoTo 0
    If n <> 0 Then
        accepted = False
        FormatsCodeRecord = "REFUSED" & vbTab & CStr(n) & vbCrLf
    Else
        accepted = True
        FormatsCodeRecord = "CODE" & vbTab & CStr(target.NumberFormat) & vbCrLf
    End If
End Function

' One value drawn under the code: a text after an apostrophe, else a number
' read as the record spells it (Val reads the point whatever the machine),
' and the cell's text as Excel draws it.
Private Function FormatsDrawn(ByVal target As Range, ByVal fmtCode As String, _
                              ByVal valueLine As String) As String
    target.NumberFormat = fmtCode
    If Left$(valueLine, 1) = "'" Then
        target.Value2 = Mid$(valueLine, 2)
    Else
        target.Value2 = Val(valueLine)
    End If
    FormatsDrawn = CStr(target.Text)
End Function

' KERNEL.50: the appearance golden. scripts/appearance.txt holds cases,
' each the one line under a line "=== <name>": a format as the record
' spells it after its index, its fill, number format and wrap, then what it
' says of a font, an alignment and a border. This has Excel set every case
' on the cell beside its name in a workbook it adds, through the object
' model, and read the cell back; saves that workbook beside the fixture as
' appearance_saved.xlsx, Excel's own styles part, with no personal
' information; opens appearance_written.xlsx beside it, the same cases as
' frazaro-core's writer writes them, row for row, and reads each of its
' cells back; and writes appearance_golden.txt: the header, then
' EXCEL<TAB><its own cell read back>, or EXCEL<TAB>REFUSED <Excel's error
' number> where the object model takes no such property, then
' WRITTEN<TAB><the written cell read back>, or WRITTEN<TAB>REFUSED for a
' case the language refuses (a header ending "!refused <words>"). Each
' reading is in the record's spelling, every property at Excel's default
' left out. vla-lang's tests/appearance_golden.rs holds the language to
' this file, and tools/check_appearance_golden.ps1 its shape and the
' properties its cases reach. Dev-only, like VlaWriteFormatsGolden: run it,
' then git diff. It adds and opens workbooks, which can move the VBE's
' project, so click a module's code window before the next Immediate
' command.
Public Function VlaWriteAppearanceGolden(Optional ByVal fixturePath As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteAppearanceGolden"
    Dim ownWb As Workbook, writtenWb As Workbook
    On Error GoTo failed
    If Len(fixturePath) = 0 Then fixturePath = FindDevFile("appearance.txt")
    If Len(Dir$(fixturePath)) = 0 Then Err.Raise 53, "VLA_Tests", "fixture file not found: " & fixturePath
    Dim folder As String, writtenPath As String, savedPath As String
    folder = Left$(fixturePath, InStrRev(fixturePath, Application.PathSeparator))
    writtenPath = folder & "appearance_written.xlsx"
    savedPath = folder & "appearance_saved.xlsx"
    If Len(Dir$(writtenPath)) = 0 Then Err.Raise 53, "VLA_Tests", "the written workbook not found: " & writtenPath
    Debug.Print "===== WRITE APPEARANCE GOLDEN ====="
    ' The cases: each header's name and the one line under it.
    Dim lines() As String, caseNames() As String, caseBodies() As String
    Dim nCases As Long, i As Long
    lines = Split(Replace(ReadTextFileUtf8(fixturePath), vbCrLf, vbLf), vbLf)
    ReDim caseNames(1 To UBound(lines) + 1)
    ReDim caseBodies(1 To UBound(lines) + 1)
    For i = LBound(lines) To UBound(lines)
        If Left$(lines(i), 4) = "=== " Then
            nCases = nCases + 1
            caseNames(nCases) = Mid$(lines(i), 5)
        ElseIf nCases > 0 Then
            If Len(lines(i)) > 0 Then
                If Len(caseBodies(nCases)) > 0 Then Err.Raise 5, "VLA_Tests", "a case of two lines: " & caseNames(nCases)
                caseBodies(nCases) = lines(i)
            End If
        End If
    Next i
    If nCases = 0 Then Err.Raise 5, "VLA_Tests", "no case in " & fixturePath
    ' Excel's own cells, laid out as the written workbook's are: a case every
    ' other row, so that no two of its cells share an edge, which the object
    ' model reads as either cell's.
    Set ownWb = Workbooks.Add
    Dim ws As Worksheet
    Set ws = ownWb.Worksheets(1)
    ws.Name = "Appearance"
    ws.Columns(1).ColumnWidth = 44
    ws.Columns(2).ColumnWidth = 30
    ws.Cells(1, 1).Value2 = "case"
    ws.Cells(1, 2).Value2 = "drawn"
    Dim ownReads() As String, target As Range
    Dim k As Long, refusedNo As Long, nRefused As Long
    ReDim ownReads(1 To nCases)
    For k = 1 To nCases
        ws.Cells(2 * k, 1).Value2 = caseNames(k)
        Set target = ws.Cells(2 * k, 2)
        target.Value2 = "Aa 123"
        refusedNo = AppearanceApply(target, VLA.VlaReadForms(caseBodies(k)))
        If refusedNo = 0 Then
            ownReads(k) = AppearanceRead(target)
        Else
            ownReads(k) = "REFUSED " & CStr(refusedNo)
            nRefused = nRefused + 1
            target.Clear
            target.Value2 = "refused"
        End If
    Next k
    ownWb.RemovePersonalInformation = True
    Application.DisplayAlerts = False
    ownWb.SaveAs savedPath, FileFormat:=51
    Application.DisplayAlerts = True
    ownWb.Close SaveChanges:=False
    Set ownWb = Nothing
    ' The written workbook's cells, read back in the same order.
    Set writtenWb = Workbooks.Open(writtenPath, ReadOnly:=True)
    Dim wsWritten As Worksheet
    Set wsWritten = writtenWb.Worksheets("Appearance")
    Dim outText As String, nWritten As Long
    For k = 1 To nCases
        If CStr(wsWritten.Cells(2 * k, 1).Value2) <> caseNames(k) Then
            Err.Raise 5, "VLA_Tests", "appearance_written.xlsx's row " & (2 * k) & " is not the case """ & _
                      caseNames(k) & """: FRAZARO_BLESS=1 and frazaro-core's tests write it again"
        End If
        outText = outText & "=== " & caseNames(k) & vbCrLf & "EXCEL" & vbTab & ownReads(k) & vbCrLf
        If InStr(caseNames(k), " !refused ") > 0 Then
            outText = outText & "WRITTEN" & vbTab & "REFUSED" & vbCrLf
        Else
            outText = outText & "WRITTEN" & vbTab & AppearanceRead(wsWritten.Cells(2 * k, 2)) & vbCrLf
            nWritten = nWritten + 1
        End If
    Next k
    writtenWb.Close SaveChanges:=False
    Set writtenWb = Nothing
    ' The writer adds one trailing break (WriteTextFile), so the report's own
    ' last break is dropped first: the file ends with exactly one.
    If Right$(outText, 2) = vbCrLf Then outText = Left$(outText, Len(outText) - 2)
    Dim goldenPath As String
    goldenPath = GoldenPathFor(fixturePath, ".txt")
    WriteTextFile goldenPath, outText, utf8:=True
    Debug.Print "  " & nCases & " cases, " & nRefused & " Excel refused, " & nWritten & " written cells read -> " & goldenPath
    Debug.Print "  Excel's own workbook saved -> " & savedPath
    Debug.Print "  (git diff is the witness: empty = the prediction held)"
    Debug.Print "===== APPEARANCE GOLDEN WRITTEN ====="
    VlaWriteAppearanceGolden = True
    Exit Function
failed:
    Dim failNo As Long, failWords As String
    failNo = Err.Number
    failWords = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = True
    If Not ownWb Is Nothing Then ownWb.Close SaveChanges:=False
    If Not writtenWb Is Nothing Then writtenWb.Close SaveChanges:=False
    On Error GoTo 0
    Debug.Print "  APPEARANCE GOLDEN FAILED: " & failWords & " (" & failNo & ")"
End Function

' A case's format set on a cell through Excel's object model: 0, or Excel's
' error number where the object model takes no such property. A word the
' fixture should not hold is raised to the caller, never answered as a
' refusal of Excel's.
Private Function AppearanceApply(ByVal target As Range, ByVal caseForms As Collection) As Long
    Dim fillAtom As String, numAtom As String, i As Long, grp As Object
    On Error GoTo refused
    fillAtom = AppearanceAtom(caseForms, 1)
    If fillAtom = "none" Then
        target.Interior.Pattern = xlNone
    Else
        target.Interior.Color = AppearanceRgb(fillAtom)
    End If
    numAtom = AppearanceAtom(caseForms, 2)
    Select Case numAtom
    Case "general": target.NumberFormat = "General"
    Case "text": target.NumberFormat = "@"
    Case Else
        If Left$(numAtom, 1) <> Chr$(34) Then Err.Raise 5, "VLA_Tests", "appearance.txt: no number format: " & numAtom
        target.NumberFormat = Mid$(numAtom, 2)
    End Select
    Select Case AppearanceAtom(caseForms, 3)
    Case "wrap": target.WrapText = True
    Case "nowrap": target.WrapText = False
    Case Else: Err.Raise 5, "VLA_Tests", "appearance.txt: no wrap: " & AppearanceAtom(caseForms, 3)
    End Select
    For i = 4 To caseForms.Count
        If Not IsObject(caseForms.Item(i)) Then Err.Raise 5, "VLA_Tests", "appearance.txt: a group that is no list"
        Set grp = caseForms.Item(i)
        Select Case AppearanceAtom(grp, 1)
        Case "font": AppearanceFont target, grp
        Case "align": AppearanceAlign target, grp
        Case "border": AppearanceBorders target, grp
        Case Else: Err.Raise 5, "VLA_Tests", "appearance.txt: a group of no such head: " & AppearanceAtom(grp, 1)
        End Select
    Next i
    Exit Function
refused:
    Dim n As Long, src As String, d As String
    n = Err.Number
    src = Err.Source
    d = Err.Description
    If src = "VLA_Tests" Then Err.Raise n, src, d
    AppearanceApply = n
End Function

' The i-th item of a case's list, an atom: a word, or a string after the
' opening quote the reader keeps.
Private Function AppearanceAtom(ByVal lst As Object, ByVal i As Long) As String
    If i > lst.Count Then Err.Raise 5, "VLA_Tests", "appearance.txt: a list short of its items"
    If IsObject(lst.Item(i)) Then Err.Raise 5, "VLA_Tests", "appearance.txt: a list where a word belongs"
    AppearanceAtom = CStr(lst.Item(i))
End Function

' A color the record spells "RRGGBB", as the object model takes it.
Private Function AppearanceRgb(ByVal atom As String) As Long
    If Left$(atom, 1) <> Chr$(34) Or Len(atom) <> 7 Then Err.Raise 5, "VLA_Tests", "appearance.txt: no color: " & atom
    AppearanceRgb = RGB(CLng("&H" & Mid$(atom, 2, 2)), CLng("&H" & Mid$(atom, 4, 2)), CLng("&H" & Mid$(atom, 6, 2)))
End Function

' A font group: bold, not-bold, italic, not-italic, a size in points (Val
' reads the point whatever the machine), a color, an underline, a strike, and
' since KERNEL.58 a family, a list of its name and a generic the object model
' has no property for.
Private Sub AppearanceFont(ByVal target As Range, ByVal grp As Object)
    Dim i As Long, w As String, famList As Object
    For i = 2 To grp.Count
        If IsObject(grp.Item(i)) Then
            Set famList = grp.Item(i)
            If AppearanceAtom(famList, 1) <> "family" Then Err.Raise 5, "VLA_Tests", "appearance.txt: a font's list of no such head"
            target.Font.Name = Mid$(AppearanceAtom(famList, 2), 2)
        Else
            w = AppearanceAtom(grp, i)
            Select Case w
            Case "bold": target.Font.Bold = True
            Case "not-bold": target.Font.Bold = False
            Case "italic": target.Font.Italic = True
            Case "not-italic": target.Font.Italic = False
            Case "underline": target.Font.Underline = xlUnderlineStyleSingle
            Case "double-underline": target.Font.Underline = xlUnderlineStyleDouble
            Case "accounting-underline": target.Font.Underline = xlUnderlineStyleSingleAccounting
            Case "double-accounting-underline": target.Font.Underline = xlUnderlineStyleDoubleAccounting
            Case "not-underline": target.Font.Underline = xlUnderlineStyleNone
            Case "strike": target.Font.Strikethrough = True
            Case "not-strike": target.Font.Strikethrough = False
            Case Else
                If Left$(w, 1) = Chr$(34) Then
                    target.Font.Color = AppearanceRgb(w)
                ElseIf w Like "#*" Then
                    target.Font.Size = Val(w)
                Else
                    Err.Raise 5, "VLA_Tests", "appearance.txt: a font of no such word: " & w
                End If
            End Select
        End If
    Next i
End Sub

' An align group: a horizontal and a vertical, middle being the object
' model's vertical center.
Private Sub AppearanceAlign(ByVal target As Range, ByVal grp As Object)
    Dim i As Long
    For i = 2 To grp.Count
        Select Case AppearanceAtom(grp, i)
        Case "general": target.HorizontalAlignment = xlGeneral
        Case "left": target.HorizontalAlignment = xlLeft
        Case "center": target.HorizontalAlignment = xlCenter
        Case "right": target.HorizontalAlignment = xlRight
        Case "top": target.VerticalAlignment = xlTop
        Case "middle": target.VerticalAlignment = xlCenter
        Case "bottom": target.VerticalAlignment = xlBottom
        Case Else: Err.Raise 5, "VLA_Tests", "appearance.txt: an alignment of no such word: " & AppearanceAtom(grp, i)
        End Select
    Next i
End Sub

' A border group: each edge (side line [color]), the line set as the object
' model spells it, a style and a weight, in the pairs Excel's macro
' recorder writes for its thirteen lines.
Private Sub AppearanceBorders(ByVal target As Range, ByVal grp As Object)
    Dim i As Long, edgeList As Object, b As Excel.Border
    For i = 2 To grp.Count
        If Not IsObject(grp.Item(i)) Then Err.Raise 5, "VLA_Tests", "appearance.txt: an edge that is no list"
        Set edgeList = grp.Item(i)
        Set b = target.Borders(AppearanceEdgeIndex(AppearanceAtom(edgeList, 1)))
        Select Case AppearanceAtom(edgeList, 2)
        Case "none": b.LineStyle = xlLineStyleNone
        Case "thin": b.LineStyle = xlContinuous: b.Weight = xlThin
        Case "medium": b.LineStyle = xlContinuous: b.Weight = xlMedium
        Case "thick": b.LineStyle = xlContinuous: b.Weight = xlThick
        Case "double": b.LineStyle = xlDouble: b.Weight = xlThick
        Case "hair": b.LineStyle = xlContinuous: b.Weight = xlHairline
        Case "dotted": b.LineStyle = xlDot: b.Weight = xlThin
        Case "dashed": b.LineStyle = xlDash: b.Weight = xlThin
        Case "dash-dot": b.LineStyle = xlDashDot: b.Weight = xlThin
        Case "dash-dot-dot": b.LineStyle = xlDashDotDot: b.Weight = xlThin
        Case "medium-dashed": b.LineStyle = xlDash: b.Weight = xlMedium
        Case "medium-dash-dot": b.LineStyle = xlDashDot: b.Weight = xlMedium
        Case "medium-dash-dot-dot": b.LineStyle = xlDashDotDot: b.Weight = xlMedium
        Case "slant-dash-dot": b.LineStyle = xlSlantDashDot: b.Weight = xlMedium
        Case Else: Err.Raise 5, "VLA_Tests", "appearance.txt: a line of no such word: " & AppearanceAtom(edgeList, 2)
        End Select
        If edgeList.Count >= 3 Then b.Color = AppearanceRgb(AppearanceAtom(edgeList, 3))
    Next i
End Sub

' An edge's side as the object model numbers it.
Private Function AppearanceEdgeIndex(ByVal side As String) As Long
    Select Case side
    Case "left": AppearanceEdgeIndex = xlEdgeLeft
    Case "right": AppearanceEdgeIndex = xlEdgeRight
    Case "top": AppearanceEdgeIndex = xlEdgeTop
    Case "bottom": AppearanceEdgeIndex = xlEdgeBottom
    Case Else: Err.Raise 5, "VLA_Tests", "appearance.txt: an edge of no such side: " & side
    End Select
End Function

' A cell's format read back in the record's spelling, every property at
' Excel's default left out: its fill, number format and wrap; then (font
' ...) for a weight, a slant, a size other than 11, a color other than the
' automatic or black, an underline, a strike and a family other than the
' workbook's Normal style's; (align ...) for a horizontal other than general
' and a vertical other than bottom; (border ...) for each edge with a line,
' its color where it is not the automatic. A value the record has no word
' for is read as its number, so that the golden shows it.
Private Function AppearanceRead(ByVal target As Range) As String
    Dim s As String, said As String, j As Long, sides As Variant
    If target.Interior.Pattern = xlNone Then
        s = "none"
    Else
        s = Chr$(34) & AppearanceHex(target.Interior.Color) & Chr$(34)
    End If
    Select Case CStr(target.NumberFormat)
    Case "General": s = s & " general"
    Case "@": s = s & " text"
    Case Else
        s = s & " " & Chr$(34) & Replace(Replace(CStr(target.NumberFormat), "\", "\\"), Chr$(34), "\" & Chr$(34)) & Chr$(34)
    End Select
    If target.WrapText Then s = s & " wrap" Else s = s & " nowrap"
    said = ""
    If target.Font.Bold Then said = said & " bold"
    If target.Font.Italic Then said = said & " italic"
    If target.Font.Size <> 11 Then said = said & " " & AppearanceSize(target.Font.Size)
    If target.Font.ColorIndex <> xlColorIndexAutomatic And target.Font.Color <> 0 Then
        said = said & " " & Chr$(34) & AppearanceHex(target.Font.Color) & Chr$(34)
    End If
    said = said & AppearanceFontWords(target.Font, CStr(target.Worksheet.Parent.Styles("Normal").Font.Name))
    If Len(said) > 0 Then s = s & " (font" & said & ")"
    said = ""
    Select Case target.HorizontalAlignment
    Case xlGeneral
    Case xlLeft: said = " left"
    Case xlCenter: said = " center"
    Case xlRight: said = " right"
    Case Else: said = " horizontal=" & CStr(target.HorizontalAlignment)
    End Select
    Select Case target.VerticalAlignment
    Case xlBottom
    Case xlTop: said = said & " top"
    Case xlCenter: said = said & " middle"
    Case Else: said = said & " vertical=" & CStr(target.VerticalAlignment)
    End Select
    If Len(said) > 0 Then s = s & " (align" & said & ")"
    said = ""
    sides = Array("left", "right", "top", "bottom")
    For j = 0 To 3
        said = said & AppearanceEdgeRead(target.Borders(AppearanceEdgeIndex(CStr(sides(j)))), CStr(sides(j)))
    Next j
    If Len(said) > 0 Then s = s & " (border" & said & ")"
    AppearanceRead = s
End Function

' A font's underline, strike and family as the record spells them after its
' color (KERNEL.58), each with its space: a family where it is not nName, the
' Normal style's, by its name alone, the object model saying no generic; an
' underline of no word read as its number, so that the golden shows it.
Private Function AppearanceFontWords(ByVal f As Object, ByVal nName As String) As String
    Dim said As String
    Select Case f.Underline
    Case xlUnderlineStyleNone
    Case xlUnderlineStyleSingle: said = " underline"
    Case xlUnderlineStyleDouble: said = " double-underline"
    Case xlUnderlineStyleSingleAccounting: said = " accounting-underline"
    Case xlUnderlineStyleDoubleAccounting: said = " double-accounting-underline"
    Case Else: said = " underline=" & CStr(f.Underline)
    End Select
    If f.Strikethrough Then said = said & " strike"
    If CStr(f.Name) <> nName Then said = said & " (family " & Chr$(34) & CStr(f.Name) & Chr$(34) & ")"
    AppearanceFontWords = said
End Function

' One edge read back: nothing where it has no line, else " (side line)",
' its color after the line where it is not the automatic. A style and a
' weight that are none of Excel's thirteen pairs read as both numbers.
Private Function AppearanceEdgeRead(ByVal b As Excel.Border, ByVal side As String) As String
    Dim ls As Long, wt As Long, lineWord As String
    ls = b.LineStyle
    If ls = xlLineStyleNone Then Exit Function
    wt = b.Weight
    Select Case ls
    Case xlContinuous
        Select Case wt
        Case xlHairline: lineWord = "hair"
        Case xlThin: lineWord = "thin"
        Case xlMedium: lineWord = "medium"
        Case xlThick: lineWord = "thick"
        End Select
    Case xlDouble
        If wt = xlThick Then lineWord = "double"
    Case xlDot
        If wt = xlThin Then lineWord = "dotted"
    Case xlDash
        Select Case wt
        Case xlThin: lineWord = "dashed"
        Case xlMedium: lineWord = "medium-dashed"
        End Select
    Case xlDashDot
        Select Case wt
        Case xlThin: lineWord = "dash-dot"
        Case xlMedium: lineWord = "medium-dash-dot"
        End Select
    Case xlDashDotDot
        Select Case wt
        Case xlThin: lineWord = "dash-dot-dot"
        Case xlMedium: lineWord = "medium-dash-dot-dot"
        End Select
    Case xlSlantDashDot
        If wt = xlMedium Then lineWord = "slant-dash-dot"
    End Select
    If Len(lineWord) = 0 Then lineWord = "style=" & CStr(ls) & " weight=" & CStr(wt)
    AppearanceEdgeRead = " (" & side & " " & lineWord
    If b.ColorIndex <> xlColorIndexAutomatic Then
        AppearanceEdgeRead = AppearanceEdgeRead & " " & Chr$(34) & AppearanceHex(b.Color) & Chr$(34)
    End If
    AppearanceEdgeRead = AppearanceEdgeRead & ")"
End Function

' A size in points as the record spells it, from its twentieths: whole,
' then a point and one or two digits where it has a part (22, 10.5,
' 10.25); a size that is no whole number of twentieths read as Str$ reads
' it, so that the golden shows it.
Private Function AppearanceSize(ByVal points As Double) As String
    Dim tw As Long, h As Long
    tw = CLng(points * 20)
    If Abs(points * 20 - tw) > 0.001 Then
        AppearanceSize = "size=" & Trim$(Str$(points))
        Exit Function
    End If
    h = (tw Mod 20) * 5
    If h = 0 Then
        AppearanceSize = CStr(tw \ 20)
    ElseIf h Mod 10 = 0 Then
        AppearanceSize = CStr(tw \ 20) & "." & CStr(h \ 10)
    Else
        AppearanceSize = CStr(tw \ 20) & "." & Format$(h, "00")
    End If
End Function

' A color as the object model gives it, red in the low byte, as the record
' spells it: RRGGBB in capitals.
Private Function AppearanceHex(ByVal bgr As Long) As String
    AppearanceHex = Right$("0" & Hex$(bgr And &HFF&), 2) & Right$("0" & Hex$((bgr \ &H100&) And &HFF&), 2) & _
                    Right$("0" & Hex$((bgr \ &H10000) And &HFF&), 2)
End Function

' KERNEL.57: the looks golden. scripts/reflect/looks.xlsx and
' looks_book.xlsx, written by frazaro-core's test-only builder
' (core/src/reflect/looks_golden.rs) and held there byte for byte, hold a
' case a row, its name in column A and in column B the targets read of it,
' separated by spaces. This opens each workbook in Excel, reads every
' target through the object model, saves the workbook beside it as Excel's
' own (looks_saved.xlsx, looks_book_saved.xlsx), with no personal
' information, and writes looks_golden.txt beside them: a first line,
' source<TAB>excel <version> <build>, then each case's header, "===
' <file>!<sheet>!<name>", and a line a target, <target><TAB><reading>. A
' cell's reading (cell:, empty:, blank:) is its look in the record's
' spelling, every property at the workbook's default left out (the Normal
' style's font, Excel's automatic color), then " !" and the words for what
' the record has no word for, where the cell says any; theme: is a fill's
' ThemeColor and TintAndShade; col: a column's ColumnWidth and shown or
' hidden; row: a row's RowHeight and shown or hidden; merge: the merge
' area; cf: the format conditions counted and the fill they draw; grid: the
' window's gridlines; std: the sheet's StandardWidth and StandardHeight. A
' width and a height are the screen's, Excel counting a column's
' characters at the screen's own pixels. frazaro-core's looks_golden.rs
' holds the reader to this file, and tools/check_looks_golden.ps1 its
' shape and the cases it reaches. Dev-only, like VlaWriteAppearanceGolden:
' run it, then compare the golden with its prediction, kept apart (a new
' file, which git diff does not compare). It opens workbooks, which can
' move the VBE's project, so click a module's code window before the next
' Immediate command.
Public Function VlaWriteLooksGolden(Optional ByVal folder As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteLooksGolden"
    Dim wb As Workbook
    On Error GoTo failed
    Dim sep As String
    sep = Application.PathSeparator
    If Len(folder) = 0 Then
        folder = FindDevFile("reflect" & sep & "looks.xlsx")
        folder = Left$(folder, InStrRev(folder, sep))
    End If
    If Right$(folder, 1) <> sep Then folder = folder & sep
    Debug.Print "===== WRITE LOOKS GOLDEN ====="
    Dim books As Variant, k As Long, outText As String
    Dim nCases As Long, nTargets As Long
    books = Array("looks", "looks_book")
    outText = "source" & vbTab & "excel " & Application.Version & " " & CStr(Application.Build) & vbCrLf
    Application.ScreenUpdating = False
    For k = LBound(books) To UBound(books)
        Dim bookPath As String, savedPath As String
        bookPath = folder & books(k) & ".xlsx"
        savedPath = folder & books(k) & "_saved.xlsx"
        If Len(Dir$(bookPath)) = 0 Then
            Err.Raise 53, "VLA_Tests", bookPath & " not found: FRAZARO_BLESS=1 and frazaro-core's tests write it"
        End If
        Set wb = Workbooks.Open(bookPath, UpdateLinks:=0, ReadOnly:=True)
        outText = outText & LooksBookRead(wb, books(k) & ".xlsx", nCases, nTargets)
        wb.RemovePersonalInformation = True
        Application.DisplayAlerts = False
        wb.SaveAs savedPath, FileFormat:=51
        Application.DisplayAlerts = True
        wb.Close SaveChanges:=False
        Set wb = Nothing
    Next k
    Application.ScreenUpdating = True
    ' The writer adds one trailing break (WriteTextFile), so the report's own
    ' last break is dropped first: the file ends with exactly one.
    If Right$(outText, 2) = vbCrLf Then outText = Left$(outText, Len(outText) - 2)
    Dim goldenPath As String
    goldenPath = folder & "looks_golden.txt"
    WriteTextFile goldenPath, outText, utf8:=True
    Debug.Print "  " & nCases & " cases, " & nTargets & " targets read -> " & goldenPath
    Debug.Print "  Excel's own workbooks saved -> " & folder & "looks_saved.xlsx, looks_book_saved.xlsx"
    Debug.Print "  (the witness: git diff --no-index between the prediction and the golden)"
    Debug.Print "===== LOOKS GOLDEN WRITTEN ====="
    VlaWriteLooksGolden = True
    Exit Function
failed:
    Dim failNo As Long, failWords As String
    failNo = Err.Number
    failWords = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Debug.Print "  LOOKS GOLDEN FAILED: " & failWords & " (" & failNo & ")"
End Function

' One workbook's cases, each sheet's in its row order: a case is a row with
' a name in column A, its targets the words of column B. The workbook's
' defaults are its Normal style's font.
Private Function LooksBookRead(ByVal wb As Workbook, ByVal label As String, _
                               ByRef nCases As Long, ByRef nTargets As Long) As String
    Dim nf As Object, nName As String, nSize As Double, nColor As Long
    Dim nBold As Boolean, nItalic As Boolean
    Set nf = wb.Styles("Normal").Font
    nName = CStr(nf.Name)
    nSize = nf.Size
    nColor = nf.Color
    nBold = nf.Bold
    nItalic = nf.Italic
    Dim ws As Worksheet, r As Long, lastRow As Long, caseName As String
    Dim targets() As String, t As Long, s As String
    For Each ws In wb.Worksheets
        lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        For r = 2 To lastRow
            caseName = CStr(ws.Cells(r, 1).Value2)
            If Len(caseName) > 0 Then
                s = s & "=== " & label & "!" & ws.Name & "!" & caseName & vbCrLf
                nCases = nCases + 1
                targets = Split(CStr(ws.Cells(r, 2).Value2), " ")
                For t = LBound(targets) To UBound(targets)
                    If Len(targets(t)) > 0 Then
                        s = s & targets(t) & vbTab & _
                            LooksTargetRead(ws, targets(t), nName, nSize, nColor, nBold, nItalic) & vbCrLf
                        nTargets = nTargets + 1
                    End If
                Next t
            End If
        Next r
    Next ws
    LooksBookRead = s
End Function

' One target read: its kind before a colon, its place after it.
Private Function LooksTargetRead(ByVal ws As Worksheet, ByVal target As String, _
                                 ByVal nName As String, ByVal nSize As Double, ByVal nColor As Long, _
                                 ByVal nBold As Boolean, ByVal nItalic As Boolean) As String
    Dim kind As String, place As String, at As Long
    at = InStr(target, ":")
    If at = 0 Then
        kind = target
    Else
        kind = Left$(target, at - 1)
        place = Mid$(target, at + 1)
    End If
    Select Case kind
    Case "cell", "empty", "blank"
        LooksTargetRead = LooksRead(ws.Range(place), nName, nSize, nColor, nBold, nItalic)
    Case "theme"
        LooksTargetRead = LooksThemeRead(ws.Range(place))
    Case "col"
        LooksTargetRead = LooksNumber(ws.Columns(place).ColumnWidth) & " " & _
                          LooksShown(ws.Columns(place).Hidden)
    Case "row"
        LooksTargetRead = LooksNumber(ws.Rows(CLng(place)).RowHeight) & " " & _
                          LooksShown(ws.Rows(CLng(place)).Hidden)
    Case "merge"
        LooksTargetRead = ws.Range(place).MergeArea.Address(False, False)
    Case "cf"
        LooksTargetRead = CStr(ws.Range(place).FormatConditions.Count) & " " & _
                          LooksFill(ws.Range(place).DisplayFormat.Interior)
    Case "grid"
        ws.Parent.Activate
        ws.Activate
        If ActiveWindow.DisplayGridlines Then LooksTargetRead = "on" Else LooksTargetRead = "off"
    Case "std"
        LooksTargetRead = LooksNumber(ws.StandardWidth) & " " & LooksNumber(ws.StandardHeight)
    Case Else
        Err.Raise 5, "VLA_Tests", "looks: a target of no such kind: " & target
    End Select
End Function

' A cell's look read back in the record's spelling, every property at the
' workbook's default left out: its fill, number format and wrap; (font
' ...) for a weight, a slant and a size other than the Normal style's, a color
' other than Excel's automatic and the Normal style's, an underline, a strike
' and a family other than the Normal style's (KERNEL.58); (align ...)
' for a horizontal other than general and a vertical other than bottom;
' (border ...) for each edge with a line, as VlaWriteAppearanceGolden reads
' one. Then " !" and a word for each look the record has no word for, a
' value after it where it has one: a pattern, a rich text's runs (its font
' read at its last character, a run of the cell's own font), a raised or
' lowered text, an outline, a shadow, a
' horizontal or a vertical the record does not name, an indent, a
' rotation, shrinking to fit, a right-to-left order, a diagonal.
Private Function LooksRead(ByVal target As Object, ByVal nName As String, ByVal nSize As Double, _
                           ByVal nColor As Long, ByVal nBold As Boolean, ByVal nItalic As Boolean) As String
    Dim s As String, said As String, unheld As String, j As Long, sides As Variant
    Dim pat As Long, f As Object
    pat = target.Interior.Pattern
    If pat = xlNone Then
        s = "none"
    ElseIf pat = xlSolid Then
        s = Chr$(34) & AppearanceHex(target.Interior.Color) & Chr$(34)
    Else
        s = "none"
        unheld = unheld & " pattern " & CStr(pat)
    End If
    Select Case CStr(target.NumberFormat)
    Case "General": s = s & " general"
    Case "@": s = s & " text"
    Case Else
        s = s & " " & Chr$(34) & Replace(Replace(CStr(target.NumberFormat), "\", "\\"), Chr$(34), "\" & Chr$(34)) & Chr$(34)
    End Select
    If target.WrapText Then s = s & " wrap" Else s = s & " nowrap"
    Set f = target.Font
    If IsNull(f.Bold) Or IsNull(f.Italic) Or IsNull(f.Size) Or IsNull(f.Color) Or IsNull(f.Name) Or IsNull(f.Underline) Or IsNull(f.Strikethrough) Then
        unheld = unheld & " runs"
        Set f = target.Characters(Len(CStr(target.Text)), 1).Font
    End If
    said = ""
    If f.Bold <> nBold Then
        If f.Bold Then said = said & " bold" Else said = said & " not-bold"
    End If
    If f.Italic <> nItalic Then
        If f.Italic Then said = said & " italic" Else said = said & " not-italic"
    End If
    If f.Size <> nSize Then said = said & " " & AppearanceSize(f.Size)
    If f.ColorIndex <> xlColorIndexAutomatic And f.Color <> nColor Then
        said = said & " " & Chr$(34) & AppearanceHex(f.Color) & Chr$(34)
    End If
    said = said & AppearanceFontWords(f, nName)
    If Len(said) > 0 Then s = s & " (font" & said & ")"
    If f.Superscript Then unheld = unheld & " superscript"
    If f.Subscript Then unheld = unheld & " subscript"
    If f.OutlineFont Then unheld = unheld & " outline"
    If f.Shadow Then unheld = unheld & " shadow"
    said = ""
    Select Case target.HorizontalAlignment
    Case xlGeneral
    Case xlLeft: said = " left"
    Case xlCenter: said = " center"
    Case xlRight: said = " right"
    Case Else: unheld = unheld & " horizontal " & CStr(target.HorizontalAlignment)
    End Select
    Select Case target.VerticalAlignment
    Case xlBottom
    Case xlTop: said = said & " top"
    Case xlCenter: said = said & " middle"
    Case Else: unheld = unheld & " vertical " & CStr(target.VerticalAlignment)
    End Select
    If Len(said) > 0 Then s = s & " (align" & said & ")"
    If target.IndentLevel <> 0 Then unheld = unheld & " indent " & CStr(target.IndentLevel)
    If target.Orientation <> xlHorizontal Then unheld = unheld & " rotation " & CStr(target.Orientation)
    If target.ShrinkToFit Then unheld = unheld & " shrink"
    If target.ReadingOrder = xlRTL Then unheld = unheld & " rtl"
    said = ""
    sides = Array("left", "right", "top", "bottom")
    For j = 0 To 3
        said = said & AppearanceEdgeRead(target.Borders(AppearanceEdgeIndex(CStr(sides(j)))), CStr(sides(j)))
    Next j
    If Len(said) > 0 Then s = s & " (border" & said & ")"
    If target.Borders(xlDiagonalUp).LineStyle <> xlLineStyleNone Then unheld = unheld & " diagonal"
    If target.Borders(xlDiagonalDown).LineStyle <> xlLineStyleNone Then unheld = unheld & " diagonal"
    If Len(unheld) > 0 Then s = s & " !" & unheld
    LooksRead = s
End Function

' A fill's theme color as the object model numbers it, and its tint;
' "none" for a fill whose color is no theme's.
Private Function LooksThemeRead(ByVal target As Range) As String
    Dim slot As Long, tint As Double
    On Error GoTo noTheme
    slot = target.Interior.ThemeColor
    tint = target.Interior.TintAndShade
    LooksThemeRead = CStr(slot) & " " & LooksNumber(tint)
    Exit Function
noTheme:
    LooksThemeRead = "none"
End Function

' A drawn fill as the record spells one: none, or its color.
Private Function LooksFill(ByVal fill As Object) As String
    If fill.Pattern = xlNone Then
        LooksFill = "none"
    Else
        LooksFill = Chr$(34) & AppearanceHex(fill.Color) & Chr$(34)
    End If
End Function

Private Function LooksShown(ByVal hidden As Boolean) As String
    If hidden Then LooksShown = "hidden" Else LooksShown = "shown"
End Function

' A number as the record spells one: Str$ reads the point whatever the
' machine, and its leading zero restored.
Private Function LooksNumber(ByVal x As Double) As String
    Dim s As String
    s = Trim$(Str$(x))
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    LooksNumber = s
End Function

' KERNEL.58: the rules golden. scripts/reflect/rules.xlsx, rules_plain.xlsx
' and rules_x14.xlsx, written by frazaro-core's test-only builder
' (core/src/reflect/rules_golden.rs) and held there byte for byte, hold a case
' a row, its name in column A and in column B the targets read of it,
' separated by spaces. This opens each workbook in Excel, reads every target
' through the object model, saves the workbook beside it as Excel's own
' (<name>_saved.xlsx and <name>_saved.ods), with no personal information, and
' writes rules_golden.txt beside them: a first line, source<TAB>excel <version>
' <build>, then for each case "=== <file>!<sheet>!<name>" and a line for each
' target. shown:<A1> is the look the cell shows, its rules applied, by
' Range.DisplayFormat, in the looks golden's spelling; text:<A1> is the text it
' shows, by Range.Text; rule:<A1> is a line for each rule over the cell: where
' it applies, its kind, its operator, its priority, stop or go, and its formulas,
' a member its kind has not read as "-" and a formula left out. The cell is
' selected first; a rule's Formula1 read alike from every cell of the rule in
' the first run, as its file wrote it, though a formula added reads relative to
' the active cell, and DisplayFormat keeps a cell's own number format where a
' rule says another, so that a rule's code shows by text:<A1> alone.
' A case's target the object model refuses reads "!error", so that one edge
' costs its line and not the run; a workbook Excel refuses is said in the
' report and the others are read. rules_plain.xlsx and rules_x14.xlsx may be
' repaired by Excel, which asks the person first: the window's caption, in the
' report, says so, and a repair is itself the answer those two exist for.
' Dev-only, like VlaWriteLooksGolden, and it opens workbooks, so click a
' module's code window before the next command in the Immediate window.
Public Function VlaWriteRulesGolden(Optional ByVal folder As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteRulesGolden"
    Dim wb As Workbook
    On Error GoTo failed
    Dim sep As String
    sep = Application.PathSeparator
    If Len(folder) = 0 Then
        folder = FindDevFile("reflect" & sep & "rules.xlsx")
        folder = Left$(folder, InStrRev(folder, sep))
    End If
    If Right$(folder, 1) <> sep Then folder = folder & sep
    Debug.Print "===== WRITE RULES GOLDEN ====="
    Dim books As Variant, k As Long, outText As String
    Dim nCases As Long, nTargets As Long
    books = Array("rules", "rules_plain", "rules_x14")
    outText = "source" & vbTab & "excel " & Application.Version & " " & CStr(Application.Build) & vbCrLf
    For k = LBound(books) To UBound(books)
        Dim bookPath As String
        bookPath = folder & books(k) & ".xlsx"
        If Len(Dir$(bookPath)) = 0 Then
            Err.Raise 53, "VLA_Tests", bookPath & " not found: FRAZARO_BLESS=1 and frazaro-core's tests write it"
        End If
        Set wb = RulesBookOpen(bookPath)
        If Not wb Is Nothing Then
            Debug.Print "  opened: " & wb.Windows(1).Caption
            Application.ScreenUpdating = False
            outText = outText & RulesBookRead(wb, books(k) & ".xlsx", nCases, nTargets)
            wb.RemovePersonalInformation = True
            Application.DisplayAlerts = False
            RulesBookSave wb, folder & books(k) & "_saved.xlsx", 51
            RulesBookSave wb, folder & books(k) & "_saved.ods", 60
            wb.Close SaveChanges:=False
            Application.DisplayAlerts = True
            Application.ScreenUpdating = True
            Set wb = Nothing
        End If
    Next k
    ' The writer adds one trailing break (WriteTextFile), so the report's own
    ' last break is dropped first: the file ends with exactly one.
    If Right$(outText, 2) = vbCrLf Then outText = Left$(outText, Len(outText) - 2)
    Dim goldenPath As String
    goldenPath = folder & "rules_golden.txt"
    WriteTextFile goldenPath, outText, utf8:=True
    Debug.Print "  " & nCases & " cases, " & nTargets & " targets read -> " & goldenPath
    Debug.Print "  Excel's own workbooks saved beside it, <name>_saved.xlsx and <name>_saved.ods"
    Debug.Print "  (the witness: git diff --no-index between the prediction and the golden)"
    Debug.Print "===== RULES GOLDEN WRITTEN ====="
    VlaWriteRulesGolden = True
    Exit Function
failed:
    Dim failNo As Long, failWords As String
    failNo = Err.Number
    failWords = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Debug.Print "  RULES GOLDEN FAILED: " & failWords & " (" & failNo & ")"
End Function

' A workbook opened to be read, Nothing where Excel refuses it or the person
' declines its repair, which the report says.
Private Function RulesBookOpen(ByVal bookPath As String) As Workbook
    On Error GoTo refused
    Set RulesBookOpen = Workbooks.Open(bookPath, UpdateLinks:=0, ReadOnly:=True)
    Exit Function
refused:
    Debug.Print "  NOT OPENED: " & bookPath & ": " & Err.Description & " (" & Err.Number & ")"
End Function

' One save beside the golden; a save Excel refuses is said and the next goes on.
Private Sub RulesBookSave(ByVal wb As Workbook, ByVal savedPath As String, ByVal fileKind As Long)
    On Error GoTo refused
    wb.SaveAs savedPath, FileFormat:=fileKind
    Exit Sub
refused:
    Debug.Print "  NOT SAVED: " & savedPath & ": " & Err.Description & " (" & Err.Number & ")"
End Sub

' One workbook's cases, each sheet's in its row order, as LooksBookRead reads
' the looks': a sheet of values alone has no case below its first row.
Private Function RulesBookRead(ByVal wb As Workbook, ByVal label As String, _
                               ByRef nCases As Long, ByRef nTargets As Long) As String
    Dim nf As Object, nName As String, nSize As Double, nColor As Long
    Dim nBold As Boolean, nItalic As Boolean
    Set nf = wb.Styles("Normal").Font
    nName = CStr(nf.Name)
    nSize = nf.Size
    nColor = nf.Color
    nBold = nf.Bold
    nItalic = nf.Italic
    Dim ws As Worksheet, r As Long, lastRow As Long, caseName As String
    Dim targets() As String, t As Long, s As String
    For Each ws In wb.Worksheets
        lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        For r = 2 To lastRow
            caseName = CStr(ws.Cells(r, 1).Value2)
            If Len(caseName) > 0 Then
                s = s & "=== " & label & "!" & ws.Name & "!" & caseName & vbCrLf
                nCases = nCases + 1
                targets = Split(CStr(ws.Cells(r, 2).Value2), " ")
                For t = LBound(targets) To UBound(targets)
                    If Len(targets(t)) > 0 Then
                        s = s & RulesTargetLines(ws, targets(t), nName, nSize, nColor, nBold, nItalic)
                        nTargets = nTargets + 1
                    End If
                Next t
            End If
        Next r
    Next ws
    RulesBookRead = s
End Function

' One target's lines: its kind before a colon, its place after it.
Private Function RulesTargetLines(ByVal ws As Worksheet, ByVal target As String, _
                                  ByVal nName As String, ByVal nSize As Double, ByVal nColor As Long, _
                                  ByVal nBold As Boolean, ByVal nItalic As Boolean) As String
    Dim kind As String, place As String, at As Long
    On Error GoTo unread
    at = InStr(target, ":")
    kind = Left$(target, at - 1)
    place = Mid$(target, at + 1)
    Select Case kind
    Case "shown"
        RulesTargetLines = target & vbTab & _
            LooksRead(ws.Range(place).DisplayFormat, nName, nSize, nColor, nBold, nItalic) & vbCrLf
    Case "text"
        RulesTargetLines = target & vbTab & RulesQuoted(CStr(ws.Range(place).Text)) & vbCrLf
    Case "merge"
        RulesTargetLines = target & vbTab & ws.Range(place).MergeArea.Address(False, False) & vbCrLf
    Case "held"
        RulesTargetLines = RulesHeld(ws, target, place)
    Case "rule"
        RulesTargetLines = RulesConditions(ws, target, place)
    Case Else
        Err.Raise 5, "VLA_Tests", "rules: a target of no such kind: " & target
    End Select
    Exit Function
unread:
    RulesTargetLines = target & vbTab & "!error " & CStr(Err.Number) & " " & Err.Description & vbCrLf
End Function

' A line for each rule over a cell, that cell selected; "none" where it has none.
Private Function RulesConditions(ByVal ws As Worksheet, ByVal target As String, ByVal place As String) As String
    Dim conditions As Object, i As Long, s As String
    ws.Parent.Activate
    ws.Activate
    ws.Range(place).Select
    Set conditions = ws.Range(place).FormatConditions
    For i = 1 To conditions.Count
        s = s & target & vbTab & RulesConditionRead(conditions.Item(i)) & vbCrLf
    Next i
    If conditions.Count = 0 Then s = target & vbTab & "none" & vbCrLf
    RulesConditions = s
End Function

' A line for the rule over a cell of a kind the language does not compute, in its
' row's words, that cell selected; "none" where none is over it.
Private Function RulesHeld(ByVal ws As Worksheet, ByVal target As String, ByVal place As String) As String
    Dim conditions As Object, i As Long, s As String
    ws.Parent.Activate
    ws.Activate
    ws.Range(place).Select
    Set conditions = ws.Range(place).FormatConditions
    For i = 1 To conditions.Count
        Select Case RulesMember(conditions.Item(i), "Type")
        Case "3", "4", "5", "6", "8", "12"
            s = s & target & vbTab & RulesHeldWords(conditions.Item(i)) & vbCrLf
        End Select
    Next i
    If Len(s) = 0 Then s = target & vbTab & "none" & vbCrLf
    RulesHeld = s
End Function

' A rule of a kind the language does not compute, in its row's words: each kind by
' its own object, by XlFormatConditionType.
Private Function RulesHeldWords(ByVal rule As Object) As String
    Dim i As Long, s As String, colors As String
    Select Case RulesMember(rule, "Type")
    Case "3"
        For i = 1 To rule.ColorScaleCriteria.Count
            s = s & " " & RulesStopWords(rule.ColorScaleCriteria(i), False)
            colors = colors & " " & Chr$(34) & AppearanceHex(rule.ColorScaleCriteria(i).FormatColor.Color) & Chr$(34)
        Next i
        RulesHeldWords = "(color-scale" & s & colors & ")"
    Case "4"
        s = "(data-bar " & RulesStopWords(rule.MinPoint, False) & " " & RulesStopWords(rule.MaxPoint, False) & _
            " " & Chr$(34) & AppearanceHex(rule.BarColor.Color) & Chr$(34)
        If rule.PercentMin <> 10 Or rule.PercentMax <> 90 Then
            s = s & " (length " & CStr(rule.PercentMin) & " " & CStr(rule.PercentMax) & ")"
        End If
        If Not rule.ShowValue Then s = s & " no-value"
        RulesHeldWords = s & ")"
    Case "6"
        s = "(icon-set " & Chr$(34) & RulesIconSetWord(CLng(rule.IconSet.ID)) & Chr$(34)
        For i = 1 To rule.IconCriteria.Count
            s = s & " " & RulesStopWords(rule.IconCriteria(i), i > 1)
        Next i
        If rule.ReverseOrder Then s = s & " reverse"
        If rule.ShowIconOnly Then s = s & " no-value"
        RulesHeldWords = s & ")"
    Case "5"
        If rule.TopBottom = 0 Then s = "(bottom " Else s = "(top "
        s = s & CStr(rule.Rank)
        If rule.Percent Then s = s & " percent"
        RulesHeldWords = s & ")"
    Case "12"
        Select Case rule.AboveBelow
        Case 0: s = "(above-average"
        Case 1: s = "(below-average"
        Case 2: s = "(above-average equal"
        Case 3: s = "(below-average equal"
        Case 4: s = "(above-average (deviations " & CStr(rule.NumStdDev) & ")"
        Case 5: s = "(below-average (deviations " & CStr(rule.NumStdDev) & ")"
        Case Else: s = "(average=" & CStr(rule.AboveBelow)
        End Select
        RulesHeldWords = s & ")"
    Case "8"
        If rule.DupeUnique = 1 Then RulesHeldWords = "(duplicate)" Else RulesHeldWords = "(unique)"
    End Select
End Function

' A point of a scale, a bar or a set of icons in its row's words, by
' XlConditionValueTypes; at an icon after the first, whether a value must pass it.
Private Function RulesStopWords(ByVal point As Object, ByVal icon As Boolean) As String
    Dim s As String
    Select Case RulesMember(point, "Type")
    Case "1": s = "(min"
    Case "2": s = "(max"
    Case "0": s = "(number " & RulesStopValue(RulesMember(point, "Value"))
    Case "3": s = "(percent " & RulesStopValue(RulesMember(point, "Value"))
    Case "5": s = "(percentile " & RulesStopValue(RulesMember(point, "Value"))
    Case "4": s = "(formula " & RulesStopValue(RulesMember(point, "Value"))
    Case Else: s = "(type=" & RulesMember(point, "Type")
    End Select
    If icon Then
        If RulesMember(point, "Operator") = "5" Then s = s & " greater"
    End If
    RulesStopWords = s & ")"
End Function

' A point's value: a number as it stands, a formula in its quotes.
Private Function RulesStopValue(ByVal value As String) As String
    If Left$(value, 1) = "=" Then RulesStopValue = RulesQuoted(value) Else RulesStopValue = value
End Function

' A set of icons by XlIconSet, in a file's name for it.
Private Function RulesIconSetWord(ByVal id As Long) As String
    Dim names As Variant
    names = Array("3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", _
                  "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", _
                  "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters")
    Select Case id
    Case 1 To 17: RulesIconSetWord = names(id - 1)
    Case Else: RulesIconSetWord = "set=" & CStr(id)
    End Select
End Function

' One rule: where it applies, its kind, its operator, its priority, stop or go
' and its formulas. The object model's kinds of rule share few members, so each
' is asked by name and reads "-" where the kind has none.
Private Function RulesConditionRead(ByVal rule As Object) As String
    Dim s As String, first As String, second As String
    s = rule.AppliesTo.Address(False, False)
    s = s & " " & RulesKindWord(RulesMember(rule, "Type"))
    s = s & " " & RulesOperatorWord(RulesMember(rule, "Operator"))
    s = s & " " & RulesMember(rule, "Priority")
    If RulesMember(rule, "StopIfTrue") = "True" Then s = s & " stop" Else s = s & " go"
    first = RulesMember(rule, "Formula1")
    second = RulesMember(rule, "Formula2")
    If first <> "-" Then s = s & " " & RulesQuoted(first)
    If second <> "-" Then s = s & " " & RulesQuoted(second)
    RulesConditionRead = s
End Function

' A member of a rule as text, "-" where the rule's kind has none or none now.
Private Function RulesMember(ByVal rule As Object, ByVal memberName As String) As String
    On Error GoTo absent
    RulesMember = CStr(CallByName(rule, memberName, VbGet))
    If Len(RulesMember) = 0 Then RulesMember = "-"
    Exit Function
absent:
    RulesMember = "-"
End Function

' A rule's kind by XlFormatConditionType, a kind of no word by its number.
Private Function RulesKindWord(ByVal code As String) As String
    Select Case code
    Case "1": RulesKindWord = "cell"
    Case "2": RulesKindWord = "expression"
    Case "3": RulesKindWord = "color-scale"
    Case "4": RulesKindWord = "data-bar"
    Case "5": RulesKindWord = "top10"
    Case "6": RulesKindWord = "icon-set"
    Case "8": RulesKindWord = "unique-values"
    Case "9": RulesKindWord = "text"
    Case "10": RulesKindWord = "blanks"
    Case "11": RulesKindWord = "time-period"
    Case "12": RulesKindWord = "above-average"
    Case "13": RulesKindWord = "no-blanks"
    Case "16": RulesKindWord = "errors"
    Case "17": RulesKindWord = "no-errors"
    Case Else: RulesKindWord = "kind=" & code
    End Select
End Function

' A rule's operator by XlFormatConditionOperator, in the conditional row's words.
Private Function RulesOperatorWord(ByVal code As String) As String
    Select Case code
    Case "-": RulesOperatorWord = "-"
    Case "1": RulesOperatorWord = "between"
    Case "2": RulesOperatorWord = "not-between"
    Case "3": RulesOperatorWord = "equal"
    Case "4": RulesOperatorWord = "not-equal"
    Case "5": RulesOperatorWord = "greater"
    Case "6": RulesOperatorWord = "less"
    Case "7": RulesOperatorWord = "greater-or-equal"
    Case "8": RulesOperatorWord = "less-or-equal"
    Case Else: RulesOperatorWord = "operator=" & code
    End Select
End Function

' A text as the record quotes one.
Private Function RulesQuoted(ByVal words As String) As String
    RulesQuoted = Chr$(34) & Replace(Replace(words, "\", "\\"), Chr$(34), "\" & Chr$(34)) & Chr$(34)
End Function

' KERNEL.58's fourth slice: the writer's own workbook. scripts/reflect/
' rules_written.xlsx, which frazaro-core's writer writes from the rows of its
' test-only builder (core/src/reflect/rules_golden.rs) and holds there byte for
' byte, holds every form it writes of a rule and a differential format, a case a
' row as the rules golden's workbooks do. This opens it in Excel, reads every
' target as VlaWriteRulesGolden reads them, saves it beside it as Excel's own
' (rules_written_saved.xlsx), with no personal information, and writes
' rules_written_golden.txt beside them. A file Excel repairs asks the person
' first, and the window's caption, in the report, says so: that is the answer
' this run exists for. Dev-only, and it opens a workbook, so click a module's code
' window before the next command in the Immediate window.
Public Function VlaWriteRulesWrittenGolden(Optional ByVal folder As String = "") As Boolean
    VLA_Provenance.VlaClosedToCells "VlaWriteRulesWrittenGolden"
    Dim wb As Workbook
    On Error GoTo failed
    Dim sep As String
    sep = Application.PathSeparator
    If Len(folder) = 0 Then
        folder = FindDevFile("reflect" & sep & "rules_written.xlsx")
        folder = Left$(folder, InStrRev(folder, sep))
    End If
    If Right$(folder, 1) <> sep Then folder = folder & sep
    Debug.Print "===== WRITE THE WRITER'S RULES GOLDEN ====="
    Dim nCases As Long, nTargets As Long, outText As String
    Set wb = RulesBookOpen(folder & "rules_written.xlsx")
    If wb Is Nothing Then
        Debug.Print "  no golden written: Excel did not open the writer's workbook"
        Exit Function
    End If
    Debug.Print "  opened: " & wb.Windows(1).Caption
    Application.ScreenUpdating = False
    outText = "source" & vbTab & "excel " & Application.Version & " " & CStr(Application.Build) & vbCrLf
    outText = outText & RulesBookRead(wb, "rules_written.xlsx", nCases, nTargets)
    wb.RemovePersonalInformation = True
    Application.DisplayAlerts = False
    RulesBookSave wb, folder & "rules_written_saved.xlsx", 51
    wb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Set wb = Nothing
    ' The writer adds one trailing break (WriteTextFile), so the report's own
    ' last break is dropped first: the file ends with exactly one.
    If Right$(outText, 2) = vbCrLf Then outText = Left$(outText, Len(outText) - 2)
    Dim goldenPath As String
    goldenPath = folder & "rules_written_golden.txt"
    WriteTextFile goldenPath, outText, utf8:=True
    Debug.Print "  " & nCases & " cases, " & nTargets & " targets read -> " & goldenPath
    Debug.Print "  Excel's own workbook saved beside it, rules_written_saved.xlsx"
    Debug.Print "  (the witness: git diff --no-index between the prediction and the golden)"
    Debug.Print "===== THE WRITER'S RULES GOLDEN WRITTEN ====="
    VlaWriteRulesWrittenGolden = True
    Exit Function
failed:
    Dim failNo As Long, failWords As String
    failNo = Err.Number
    failWords = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Debug.Print "  THE WRITER'S RULES GOLDEN FAILED: " & failWords & " (" & failNo & ")"
End Function

' VLALINT.0: unlike VlaWriteGoldens (which REGENERATES a golden and
' leaves git diff as the check), scripts/english.vla/prelude.vla are
' hand-edited directly - nothing in the runtime writes them
' programmatically - so the only "is this still canonically linted"
' answer has to come from reformatting each in memory (VLA_Lint.
' VlaLintFormat) and comparing against what's actually on disk.
' Dev-only, like everything else in this module; run by hand from the
' Immediate window (?VlaLintCheck(d): ?d) after any hand-edit to either
' corpus file - same discipline VlaGoldens already asks for.
' Deliberately NOT wired into VlaSelfTest's own dispatch list: nothing
' there does real disk I/O beyond FindDevFile's own cheap Dir$
' existence probe (VlaWriteGoldens/VlaGoldens are themselves excluded
' for the identical reason) - a full read+reformat+compare of two
' multi-hundred-line files would be the first entry to break that norm.
' Deliberately scoped to exactly these two files - NOT
' scripts/english_expanded.vla, G-EXPANDER's own artifact: that file is
' a flat, one-form-per-line machine-scan artifact for AS.1's own future
' line-based scan, and running the full pretty-printer over it would
' split every english-vla/test-success pair across two lines, breaking
' that design. A future "lint every .vla file" pass must not silently
' sweep it in.
Public Function VlaLintCheck(ByRef detail As String) As Boolean
    VLA_Provenance.VlaClosedToCells "VlaLintCheck"
    Dim names As Variant
    names = Array("english.vla", "prelude.vla")
    Dim bad As String
    Dim i As Long
    For i = LBound(names) To UBound(names)
        Dim p As String
        p = ""
        On Error Resume Next
        p = FindDevFile(CStr(names(i)))
        On Error GoTo 0
        If Len(p) = 0 Then
            bad = bad & " " & names(i) & " (not found)"
        Else
            Dim orig As String, formatted As String
            orig = ReadTextFileUtf8(p)
            formatted = VLA_Lint.VlaLintFormat(orig)
            Dim origLines() As String, fmtLines() As String
            origLines = Split(Replace(orig, vbCrLf, vbLf), vbLf)
            fmtLines = Split(Replace(formatted, vbCrLf, vbLf), vbLf)
            Dim maxJ As Long
            maxJ = UBound(origLines)
            If UBound(fmtLines) > maxJ Then maxJ = UBound(fmtLines)
            Dim firstDiff As Long
            firstDiff = -1
            Dim j As Long
            For j = 0 To maxJ
                Dim oLine As String, fLine As String
                oLine = "": fLine = ""
                If j <= UBound(origLines) Then oLine = origLines(j)
                If j <= UBound(fmtLines) Then fLine = fmtLines(j)
                If oLine <> fLine Then
                    firstDiff = j + 1
                    Exit For
                End If
            Next
            If firstDiff > 0 Then
                bad = bad & " " & names(i) & " (not canonically linted - first differing line " & firstDiff & ")"
            End If
        End If
    Next i
    detail = bad
    VlaLintCheck = (Len(bad) = 0)
End Function

' =====================================================================
'  VLALINT.0 self-test - cheap, in-memory only (no file I/O; the real
'  corpus-file check is VlaLintCheck above, deliberately NOT dispatched
'  from here). Each pin's expected string is computed by hand, exactly,
'  so a mismatch names precisely what diverged rather than a fuzzy
'  substring guess.
' =====================================================================
Private Sub TestVlaLint()
    Dim s1 As String
    s1 = "(vladictset prices ""ax-7"" 100)"
    Report "vlalint: a short form stays flat regardless of its 3-argument count", _
           VLA_Lint.VlaLintFormat(s1) = s1 & vbCrLf & vbCrLf & vbCrLf, _
           "got: [" & VLA_Lint.VlaLintFormat(s1) & "]"

    Dim functor As String, a1 As String, a2 As String, a3 As String
    functor = "plain-call"
    a1 = String$(40, "a")
    a2 = String$(40, "b")
    a3 = String$(40, "c")
    Dim s2 As String
    s2 = "(" & functor & " " & a1 & " " & a2 & " " & a3 & ")"
    ' Owner correction (third pass, settling where the second pass
    ' overreached): "plain-call" (10 chars) sits at or under
    ' MAX_INLINE_FUNCTOR, so it keeps PpVerticalizeInline's original
    ' shape - functor and first argument share the opening line, the
    ' rest align beneath it - same as VLA's own short control-flow
    ' keywords (if, begin, quote-if, ...) now do. Only a functor LONGER
    ' than the threshold (expected2b below) falls back to PpVerticalize's
    ' full split.
    Dim expected2 As String
    expected2 = "(" & functor & " " & a1 & vbCrLf & _
                Space$(12) & a2 & vbCrLf & _
                Space$(12) & a3 & ")" & vbCrLf & vbCrLf & vbCrLf
    Report "vlalint: a short-functor form too wide to fit flat keeps PpVerticalizeInline's shape - functor and first argument share the opening line", _
           VLA_Lint.VlaLintFormat(s2) = expected2, _
           "got: [" & VLA_Lint.VlaLintFormat(s2) & "]"

    ' The actual motivating case: a functor longer than
    ' MAX_INLINE_FUNCTOR (table-property-family's own real length is 22;
    ' this pin uses it directly) falls back to PpVerticalize's full
    ' split even though the arguments themselves are short - length of
    ' the FUNCTOR decides, not overall line width alone.
    Dim longFunctor As String
    longFunctor = "table-property-family"
    Dim s2b As String
    s2b = "(" & longFunctor & " " & a1 & " " & a2 & " " & a3 & ")"
    Dim expected2b As String
    expected2b = "(" & longFunctor & vbCrLf & _
                 Space$(4) & a1 & vbCrLf & _
                 Space$(4) & a2 & vbCrLf & _
                 Space$(4) & a3 & ")" & vbCrLf & vbCrLf & vbCrLf
    Report "vlalint: a functor longer than MAX_INLINE_FUNCTOR falls back to PpVerticalize's full split", _
           VLA_Lint.VlaLintFormat(s2b) = expected2b, _
           "got: [" & VLA_Lint.VlaLintFormat(s2b) & "]"

    ' The regression this whole correction exists for, caught live: a
    ' short control-flow-shaped functor (if - 2 chars) must NOT get
    ' PpVerticalize's full split just because it doesn't fit flat -
    ' "(if" alone on its own line, with the condition and both branches
    ' each on their own line below, reads as alien Lisp, not a fix.
    Dim s2c As String
    s2c = "(if " & a1 & " " & a2 & " " & a3 & ")"
    Dim expected2c As String
    expected2c = "(if " & a1 & vbCrLf & _
                 Space$(4) & a2 & vbCrLf & _
                 Space$(4) & a3 & ")" & vbCrLf & vbCrLf & vbCrLf
    Report "vlalint: a short control-flow functor (if) keeps the inline shape even when it doesn't fit flat - the regression this correction fixes", _
           VLA_Lint.VlaLintFormat(s2c) = expected2c, _
           "got: [" & VLA_Lint.VlaLintFormat(s2c) & "]"

    Dim expected3 As String
    expected3 = "(defmacro" & vbCrLf & _
                "    (f x)" & vbCrLf & _
                "    " & Chr$(34) & "doc" & Chr$(34) & vbCrLf & _
                "    (stop))" & vbCrLf & vbCrLf & vbCrLf
    Report "vlalint: defmacro always gets the fixed multi-line layout, even when short", _
           VLA_Lint.VlaLintFormat("(defmacro (f x) ""doc"" (stop))") = expected3, _
           "got: [" & VLA_Lint.VlaLintFormat("(defmacro (f x) ""doc"" (stop))") & "]"

    ' Owner correction: a directive-shaped node's OWN two arguments now
    ' both drop below the functor (PpVerticalize), rather than the
    ' first staying inline with it - "both arguments as one aligned
    ' list beneath the functor," matching defmacro's own layout.
    Dim expected4 As String
    expected4 = "(english-vla" & vbCrLf & _
                Space$(4) & Chr$(34) & "hi." & Chr$(34) & vbCrLf & _
                Space$(4) & "(debug-print 1))" & vbCrLf & vbCrLf & vbCrLf
    Report "vlalint: english-vla always splits EVERY argument onto its own line below the functor, even when short", _
           VLA_Lint.VlaLintFormat("(english-vla ""hi."" (debug-print 1))") = expected4, _
           "got: [" & VLA_Lint.VlaLintFormat("(english-vla ""hi."" (debug-print 1))") & "]"

    ' begin (5 chars, well under MAX_INLINE_FUNCTOR) is NOT directive-
    ' shaped itself, but containing a directive-shaped argument
    ' (test-success) still forces IT vertical - keeping
    ' PpVerticalizeInline's own shape ("x" stays inline with "begin");
    ' the nested test-success is directive-shaped, so IT still gets
    ' PpVerticalize's unconditional full split regardless of its own
    ' (12-char) functor length.
    Dim expected5 As String
    expected5 = "(begin x" & vbCrLf & _
                Space$(7) & "(test-success" & vbCrLf & _
                Space$(11) & Chr$(34) & "a" & Chr$(34) & vbCrLf & _
                Space$(11) & "b))" & vbCrLf & vbCrLf & vbCrLf
    Report "vlalint: a non-first directive-shaped argument forces the parent vertical too - the parent (short functor) stays inline, the directive itself still fully splits", _
           VLA_Lint.VlaLintFormat("(begin x (test-success ""a"" b))") = expected5, _
           "got: [" & VLA_Lint.VlaLintFormat("(begin x (test-success ""a"" b))") & "]"

    Dim s6 As String
    s6 = "; a comment" & vbCrLf & vbCrLf & "(stop)"
    Dim expected6 As String
    expected6 = "; a comment" & vbCrLf & vbCrLf & "(stop)" & vbCrLf & vbCrLf & vbCrLf
    Report "vlalint: comments and blank lines pass through byte-for-byte at their original position", _
           VLA_Lint.VlaLintFormat(s6) = expected6, _
           "got: [" & VLA_Lint.VlaLintFormat(s6) & "]"

    Dim s7 As String
    s7 = "(begin" & vbCrLf & "  ; inner comment, dropped on purpose" & vbCrLf & "  (stop))"
    Dim out7 As String
    out7 = VLA_Lint.VlaLintFormat(s7)
    Report "vlalint: a comment INSIDE a form's own parens is dropped, matching tools/vla_lint.pl's own already-installed behavior (not a regression)", _
           InStr(1, out7, "inner comment", vbTextCompare) = 0, _
           "got: [" & out7 & "]"

    ' Owner QoL house rule (VLA_Lint.bas's own addition, no Perl-tool
    ' ancestor): a bare top-level defmacro is always followed by a
    ' blank line before whatever comes next - inserted when missing,
    ' not duplicated when already present. Both inputs below canonicalize
    ' to the identical expected8 text.
    Dim defmacroBlock As String
    defmacroBlock = "(defmacro" & vbCrLf & _
                     "    (f x)" & vbCrLf & _
                     "    " & Chr$(34) & "doc" & Chr$(34) & vbCrLf & _
                     "    (stop))"
    Dim expected8 As String
    expected8 = defmacroBlock & vbCrLf & vbCrLf & "(g x)" & vbCrLf & vbCrLf & vbCrLf

    Dim s8 As String
    s8 = "(defmacro (f x) ""doc"" (stop))" & vbCrLf & "(g x)"
    Report "vlalint: a bare top-level defmacro with no blank line after it gets one inserted before the next form", _
           VLA_Lint.VlaLintFormat(s8) = expected8, _
           "got: [" & VLA_Lint.VlaLintFormat(s8) & "]"

    Dim s9 As String
    s9 = "(defmacro (f x) ""doc"" (stop))" & vbCrLf & vbCrLf & "(g x)"
    Report "vlalint: a blank line already present after a defmacro is not duplicated", _
           VLA_Lint.VlaLintFormat(s9) = expected8, _
           "got: [" & VLA_Lint.VlaLintFormat(s9) & "]"

    ' Regression pin, caught live: a real corpus file with its OWN
    ' trailing blank lines came back with six, not two, because the
    ' first cut of the two-blank-lines-at-EOF rule appended three more
    ' unconditionally instead of normalizing what the source already
    ' had. Both checks below must hold for the rule to be trustworthy:
    ' excess blanks collapse to exactly two, and an already-canonical
    ' file (also VlaLintCheck's whole comparison depends on this) is
    ' left byte-for-byte alone.
    Dim expected10 As String
    expected10 = "(stop)" & vbCrLf & vbCrLf & vbCrLf

    Dim s10 As String
    s10 = "(stop)" & vbCrLf & vbCrLf & vbCrLf & vbCrLf & vbCrLf
    Report "vlalint: excess trailing blank lines already in the source collapse to the canonical two, not accumulate", _
           VLA_Lint.VlaLintFormat(s10) = expected10, _
           "got: [" & VLA_Lint.VlaLintFormat(s10) & "]"

    Report "vlalint: formatting an already-canonical file is idempotent (a no-op)", _
           VLA_Lint.VlaLintFormat(expected10) = expected10, _
           "got: [" & VLA_Lint.VlaLintFormat(expected10) & "]"

    ' Owner-found regression, live: alonzo.vla's own register-bricks (a
    ' sub whose body is five back-to-back deflambdas) had no blank line
    ' between any of them - the top-level "defmacro gets a blank line
    ' after it" rule never reached a NESTED body position at all.
    ' IntroducesDefinition (defmacro OR deflambda) now fires inside
    ' every body-rendering loop (PpDefmacro, PpVerticalize,
    ' PpVerticalizeInline's both the first-argument slot and its own
    ' m=3+ loop), not just at VlaLintFormat's own top-level segment
    ' boundary. Exact-match pin below traces a nested DEFMACRO (via
    ' PpVerticalizeInline's first-argument slot, table-property-family's
    ' own real (begin (defmacro ...) ...) shape) end to end; the InStr
    ' pin after it confirms DEFLAMBDA specifically triggers the same
    ' rule, without re-tracing a second full layout by hand.
    Dim expected11 As String
    expected11 = "(begin (defmacro" & vbCrLf & _
                 Space$(11) & "(f x)" & vbCrLf & _
                 Space$(11) & Chr$(34) & "doc" & Chr$(34) & vbCrLf & _
                 Space$(11) & "(stop))" & vbCrLf & _
                 vbCrLf & _
                 Space$(7) & "(g x))" & vbCrLf & vbCrLf & vbCrLf
    Report "vlalint: a nested defmacro (first argument of an enclosing begin) also gets a blank line after it, not just a top-level one", _
           VLA_Lint.VlaLintFormat("(begin (defmacro (f x) ""doc"" (stop)) (g x))") = expected11, _
           "got: [" & VLA_Lint.VlaLintFormat("(begin (defmacro (f x) ""doc"" (stop)) (g x))") & "]"

    Dim padDoc As String
    padDoc = "this docstring is intentionally long enough to push the whole enclosing form past one hundred columns wide"
    Dim s12 As String
    s12 = "(sub reg () ""d"" (deflambda f1 (x) """ & padDoc & """ (+ x 1)) (deflambda f2 (y) ""short"" (+ y 2)))"
    Dim out12 As String
    out12 = VLA_Lint.VlaLintFormat(s12)
    Report "vlalint: a deflambda body form also gets a blank line after it, same as defmacro - the alonzo.vla regression itself", _
           InStr(1, out12, "(+ x 1))" & vbCrLf & vbCrLf, vbBinaryCompare) > 0, _
           "got: [" & out12 & "]"
End Sub

' =====================================================================
'  U.20 - Lint VLA must never break a file it rewrites. Pure: bytes in,
'  bytes out, no file I/O - the UTF-8 codec (VLA_Loader) and the whole
'  per-file decision (VLA_Lint.VlaLintFileBytes). Non-ASCII fixture text
'  is built with ChrW, so this module's own source stays ASCII.
' =====================================================================
Private Sub TestU20LintFileBytes()
    Dim b() As Byte, n As Long, s As String, badAt As Long, ok As Boolean

    ' --- the codec ---
    Dim mixed As String
    mixed = "a" & ChrW(&HA3) & ChrW(&HE9) & ChrW(&H2014) & ChrW(&HD83D) & ChrW(&HDE00)
    n = VLA_Loader.VlaUtf8Encode(mixed, b)
    Report "U.20 UTF-8 encode: ASCII, a pound sign, an e-acute, an em dash, and an emoji as one four-byte code point", _
           U20HexOf(b, n) = "61 C2 A3 C3 A9 E2 80 94 F0 9F 98 80", "got " & U20HexOf(b, n)
    n = VLA_Loader.VlaUtf8Encode(ChrW(&HD83D) & "x", b)
    Report "U.20 UTF-8 encode: a lone surrogate is written as U+FFFD, never as a sequence no reader accepts", _
           U20HexOf(b, n) = "EF BF BD 78", "got " & U20HexOf(b, n)
    n = U20Hex("61 C2 A3 C3 A9 E2 80 94 F0 9F 98 80", b)
    ok = VLA_Loader.VlaUtf8Decode(b, 0, n, s, badAt)
    Report "U.20 UTF-8 decode: those bytes read back as the same text", _
           ok And s = mixed, "ok " & ok & ", badAt " & badAt

    Dim invalidCases As Variant, k As Long, caseHex As String, wantAt As Long
    invalidCases = Array("A3", 0, "61 A3", 1, "C0 80", 0, "E0 80 80", 0, "ED A0 80", 0, _
                         "F4 90 80 80", 0, "E2 80", 0, "61 62 E2 28 A1", 2)
    For k = 0 To UBound(invalidCases) Step 2
        caseHex = CStr(invalidCases(k))
        wantAt = CLng(invalidCases(k + 1))
        n = U20Hex(caseHex, b)
        ok = VLA_Loader.VlaUtf8Decode(b, 0, n, s, badAt)
        Report "U.20 UTF-8 decode refuses [" & caseHex & "] at byte index " & wantAt, _
               (Not ok) And badAt = wantAt, "ok " & ok & ", badAt " & badAt
    Next

    ' --- one file, start to finish ---
    Dim src() As Byte, srcN As Long, out1() As Byte, out1N As Long, out2() As Byte, out2N As Long
    Dim at As Long, detail As String, st As String, t As String

    Dim fixture As String
    fixture = "; a comment with " & ChrW(&HA3) & ", an em dash " & ChrW(&H2014) & " and " & _
              ChrW(&HD83D) & ChrW(&HDE00) & vbCrLf & _
              "(english-vla ""caf" & ChrW(&HE9) & " {r:cell}."" (debug-print ""x""))"
    srcN = VLA_Loader.VlaUtf8Encode(fixture, src)
    st = VLA_Lint.VlaLintFileBytes(src, srcN, out1, out1N, at, detail)
    ok = VLA_Loader.VlaUtf8Decode(out1, 0, out1N, t, badAt)
    Report "U.20 lint a file: non-ASCII text in a comment and in a pattern comes back as the same characters (the pound sign's incident)", _
           st = "rewrite" And ok _
           And InStr(1, t, ChrW(&HA3) & ", an em dash " & ChrW(&H2014) & " and " & ChrW(&HD83D) & ChrW(&HDE00), vbBinaryCompare) > 0 _
           And InStr(1, t, "caf" & ChrW(&HE9) & " {r:cell}.", vbBinaryCompare) > 0, _
           "status " & st & " / " & detail & ", decoded " & ok
    Report "U.20 lint a file: it ends with house style's three line breaks plus the one Print # always added - four, not five", _
           Right$(t, 8) = vbCrLf & vbCrLf & vbCrLf & vbCrLf And Right$(t, 10) <> vbCrLf & vbCrLf & vbCrLf & vbCrLf & vbCrLf, _
           "got: [" & t & "]"
    Dim counted1 As Long, counted2 As Long
    Report "U.20 lint a file: the non-whitespace digest - the expanded stamp's own hash - is the same before and after", _
           VLA_Digest.VlaSha256HexSkippingWhitespace(src, srcN, counted1) = _
           VLA_Digest.VlaSha256HexSkippingWhitespace(out1, out1N, counted2), _
           "counted " & counted1 & " vs " & counted2
    st = VLA_Lint.VlaLintFileBytes(out1, out1N, out2, out2N, at, detail)
    Report "U.20 lint a file: linting the result again changes nothing, byte for byte", _
           st = "unchanged" And U20Same(out1, out1N, out2, out2N), "status " & st & " / " & detail

    srcN = U20Hex("EF BB BF 28 73 74 6F 70 29", src)                    ' BOM, then (stop)
    st = VLA_Lint.VlaLintFileBytes(src, srcN, out1, out1N, at, detail)
    Report "U.20 lint a file: a UTF-8 BOM is kept", _
           st = "rewrite" And U20HexOf(out1, out1N) = "EF BB BF 28 73 74 6F 70 29 0D 0A 0D 0A 0D 0A 0D 0A", _
           "status " & st & ", got " & U20HexOf(out1, out1N)

    srcN = VLA_Loader.VlaUtf8Encode("; x" & vbLf & "(stop)", src)
    st = VLA_Lint.VlaLintFileBytes(src, srcN, out1, out1N, at, detail)
    Report "U.20 lint a file: LF-only line breaks stay LF-only", _
           st = "rewrite" And U20HexOf(out1, out1N) = "3B 20 78 0A 28 73 74 6F 70 29 0A 0A 0A 0A", _
           "status " & st & ", got " & U20HexOf(out1, out1N)

    ' --- the refusals ---
    srcN = VLA_Loader.VlaUtf8Encode("; GENERATED by EnglishExpandedVocabularyText from x.vla - do not hand-edit" & vbCrLf & "(stop)", src)
    st = VLA_Lint.VlaLintFileBytes(src, srcN, out1, out1N, at, detail)
    Report "U.20 lint a file: a generated artifact is refused by name", st = "generated", "status " & st

    srcN = U20Hex("28 61 29 0D 0A 3B 20 A3 0D 0A", src)                 ' (a), then "; " and a lone A3
    st = VLA_Lint.VlaLintFileBytes(src, srcN, out1, out1N, at, detail)
    Report "U.20 lint a file: invalid UTF-8 - a lone A3, the incident's own byte - is refused, naming its byte and line", _
           st = "not-utf8" And at = 7 And detail = "2", "status " & st & ", at " & at & ", line " & detail

    srcN = VLA_Loader.VlaUtf8Encode("(begin" & vbCrLf & "  ; inner comment" & vbCrLf & "  (stop))", src)
    st = VLA_Lint.VlaLintFileBytes(src, srcN, out1, out1N, at, detail)
    Report "U.20 lint a file: a comment inside a form, which the formatter drops, is refused with its line instead of lost", _
           st = "meaning" And at = 2 And detail = "; inner comment" And out1N = 0, _
           "status " & st & ", at " & at & ", detail " & detail

    srcN = VLA_Loader.VlaUtf8Encode("(debug-print ""C:\Users"")", src)
    st = VLA_Lint.VlaLintFileBytes(src, srcN, out1, out1N, at, detail)
    Report "U.20 lint a file: a lone backslash in a string, which the formatter doubles, is refused", _
           st = "meaning" And at = 1, "status " & st & ", at " & at & ", detail " & detail

    srcN = VLA_Loader.VlaUtf8Encode("(a b) c", src)
    st = VLA_Lint.VlaLintFileBytes(src, srcN, out1, out1N, at, detail)
    Report "U.20 lint a file: text after a form's closing paren is refused with the formatter's own reason", _
           st = "unparseable" And Len(detail) > 0, "status " & st & ", detail " & detail
End Sub

' U.20 fixture bytes from space-separated hex ("C2 A3"); returns the count.
Private Function U20Hex(ByVal hexText As String, ByRef b() As Byte) As Long
    Dim parts() As String
    parts = Split(Trim$(hexText), " ")
    ReDim b(0 To UBound(parts))
    Dim i As Long
    For i = 0 To UBound(parts)
        b(i) = CByte("&H" & parts(i))
    Next
    U20Hex = UBound(parts) + 1
End Function

' The first n bytes as space-separated uppercase hex, for a readable FAIL.
Private Function U20HexOf(ByRef b() As Byte, ByVal n As Long) As String
    Dim i As Long, s As String
    For i = 0 To n - 1
        If i > 0 Then s = s & " "
        s = s & Right$("0" & Hex$(b(i)), 2)
    Next
    U20HexOf = s
End Function

Private Function U20Same(ByRef a() As Byte, ByVal aN As Long, ByRef b() As Byte, ByVal bN As Long) As Boolean
    If aN <> bN Then Exit Function
    Dim i As Long
    For i = 0 To aN - 1
        If a(i) <> b(i) Then Exit Function
    Next
    U20Same = True
End Function

' =====================================================================
'  TER-7 - a program with no sentences translates to nothing, without
'  an error. EnTokenize ended with ReDim toksArr(1 To outc.Count), and
'  when the text held no token at all - empty, only whitespace, or only
'  # comments - that is ReDim (1 To 0), which VBA refuses as "Subscript
'  out of range" before the translator had read a thing.
' =====================================================================
Private Sub TestTer7EmptyProgram()
    Dim cases As Variant, k As Long
    Dim caseName As String, program As String, translated As String, errText As String
    cases = Array("an empty program", "", _
                  "a program of only line breaks, spaces and a tab", vbCrLf & "  " & vbTab & vbCrLf, _
                  "a program of only comments", "# a note" & vbCrLf & "# another note")
    For k = 0 To UBound(cases) Step 2
        caseName = CStr(cases(k))
        program = CStr(cases(k + 1))
        translated = ""
        errText = ""
        On Error Resume Next
        translated = EnglishToVla(program)
        If Err.Number <> 0 Then errText = Err.Description
        On Error GoTo 0
        Report "TER-7 translating " & caseName & " raises no error and writes no main program", _
               Len(errText) = 0 And InStr(1, translated, "(sub main", vbTextCompare) = 0, _
               "error: " & errText
    Next
End Sub

' =====================================================================
'  TER-8 - VLA.bas's reader reads text with no token. Tokenize had
'  EnTokenize's ReDim (1 To 0) for zero tokens, which VBA refuses as
'  "Subscript out of range"; it now gives (0 To 0), and every reader that
'  does not prepend the prelude returns no forms. A count, never a Count
'  on the result in the same expression as the error check: a raise leaves
'  the Collection unset.
' =====================================================================
Private Sub TestTer8EmptyForms()
    Dim cases As Variant, k As Long
    Dim caseName As String, errText As String, n As Long
    Dim forms As Collection, lines As Collection
    Dim formatted As String
    cases = Array("empty text", "", _
                  "only line breaks, spaces and a tab", vbCrLf & "  " & vbTab & vbCrLf, _
                  "only a comment", "; only a comment", _
                  "comments on two lines", "; one note" & vbLf & "; another note")
    For k = 0 To UBound(cases) Step 2
        caseName = CStr(cases(k))
        errText = ""
        n = -1
        On Error Resume Next
        Set forms = VLA.VlaReadForms(CStr(cases(k + 1)))
        If Err.Number <> 0 Then errText = Err.Description
        On Error GoTo 0
        If Len(errText) = 0 Then n = forms.Count
        Report "TER-8 VlaReadForms of " & caseName & " returns no forms and raises nothing", _
               Len(errText) = 0 And n = 0, "error: " & errText & ", count: " & n
    Next
    errText = ""
    n = -1
    On Error Resume Next
    Set forms = VLA.VlaReadFormsWithLines("; only a comment", lines)
    If Err.Number <> 0 Then errText = Err.Description
    On Error GoTo 0
    If Len(errText) = 0 Then n = forms.Count + lines.Count
    Report "TER-8 VlaReadFormsWithLines of only a comment returns no forms and no lines", _
           Len(errText) = 0 And n = 0, "error: " & errText & ", count: " & n
    errText = ""
    formatted = "not run"
    On Error Resume Next
    formatted = VLA.VlaFormat("")
    If Err.Number <> 0 Then errText = Err.Description
    On Error GoTo 0
    Report "TER-8 VlaFormat of empty text is empty text", _
           Len(errText) = 0 And Len(formatted) = 0, "error: " & errText & ", got: [" & formatted & "]"
    errText = ""
    n = -1
    On Error Resume Next
    Set forms = VLA.VlaReadForms("(a 1) ; a note")
    If Err.Number <> 0 Then errText = Err.Description
    On Error GoTo 0
    If Len(errText) = 0 Then n = forms.Count
    Report "TER-8 ...while text holding a form still reads it - one form", _
           Len(errText) = 0 And n = 1, "error: " & errText & ", count: " & n
End Sub

' CLI.3: the console's history - VLA_Console's pure half, over throwaway
' histories, so a run in the middle of a CLI session leaves the
' session's own history as it was. What the form does with the keys is
' the owner's live test; everything it decides is decided here.
Private Sub TestCliHistory()
    Dim h As Collection, lines As Variant, cases As Variant, k As Long
    Dim letGo As Long, moved As Boolean, movedUp As Boolean, isWord As Boolean
    Dim sb As Long, dr As String, bx As String, nt As String, entryNo As Long
    Dim boxText As String, status As String, listing As String, errText As String
    Dim caseText As String

    ' --- keeping ---
    Set h = CliHistoryOf("a", "b", "c")
    Report "CLI.3 history keeps commands oldest first", _
           h.Count = 3 And CollItemIs(h, 1, "a") And CollItemIs(h, 2, "b") And CollItemIs(h, 3, "c"), _
           "count " & h.Count
    letGo = VLA_Console.VlaHistoryPush(h, "c", 5)
    Report "CLI.3 history keeps a command run twice in a row once", _
           h.Count = 3 And letGo = 0, "count " & h.Count & ", let go " & letGo
    VLA_Console.VlaHistoryPush h, "a", 5
    Report "CLI.3 history keeps a repeat that is not the newest", _
           h.Count = 4 And CollItemIs(h, 4, "a"), "count " & h.Count
    VLA_Console.VlaHistoryPush h, "", 5
    VLA_Console.VlaHistoryPush h, "   ", 5
    VLA_Console.VlaHistoryPush h, vbCrLf & vbTab & " " & vbLf, 5
    Report "CLI.3 history never keeps blank text", h.Count = 4, "count " & h.Count
    Set h = CliHistoryOf("(a" & vbCrLf & "  b)")
    Report "CLI.3 history keeps a many-line command byte for byte", _
           CollItemIs(h, 1, "(a" & vbCrLf & "  b)"), "count " & h.Count
    Set h = New Collection
    VLA_Console.VlaHistoryPush h, "a", 3
    VLA_Console.VlaHistoryPush h, "b", 3
    VLA_Console.VlaHistoryPush h, "c", 3
    letGo = VLA_Console.VlaHistoryPush(h, "d", 3)
    Report "CLI.3 past its cap, history lets the oldest go and says how many", _
           h.Count = 3 And letGo = 1 And CollItemIs(h, 1, "b") And CollItemIs(h, 3, "d"), _
           "count " & h.Count & ", let go " & letGo

    ' --- walking: Ctrl+Up and Ctrl+Down ---
    Set h = CliHistoryOf("a", "b", "c")
    sb = 0: dr = "": bx = "half typ"
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, bx, True, nt, entryNo)
    Report "CLI.3 Ctrl+Up shows the newest and keeps what was being typed", _
           moved And nt = "c" And entryNo = 3 And sb = 1 And dr = "half typ", _
           "moved " & moved & " to '" & nt & "' #" & entryNo & ", kept '" & dr & "'"
    bx = nt
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, bx, True, nt, entryNo)
    Report "CLI.3 Ctrl+Up again goes one older", _
           moved And nt = "b" And entryNo = 2 And sb = 2, "moved " & moved & " to '" & nt & "' #" & entryNo
    bx = nt
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, bx, True, nt, entryNo)
    bx = nt
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, bx, True, nt, entryNo)
    Report "CLI.3 Ctrl+Up at the oldest changes nothing", _
           Not moved And sb = 3 And nt = "a", "moved " & moved & ", at " & sb & " '" & nt & "'"
    bx = nt
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, bx, False, nt, entryNo)
    bx = nt
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, bx, False, nt, entryNo)
    bx = nt
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, bx, False, nt, entryNo)
    Report "CLI.3 Ctrl+Down walks back to exactly what was being typed", _
           moved And nt = "half typ" And entryNo = 0 And sb = 0, _
           "moved " & moved & " to '" & nt & "' #" & entryNo & ", at " & sb
    bx = nt
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, bx, False, nt, entryNo)
    Report "CLI.3 Ctrl+Down at what is being typed changes nothing", _
           Not moved And sb = 0, "moved " & moved & ", at " & sb

    Set h = New Collection
    sb = 0: dr = ""
    movedUp = VLA_Console.VlaHistoryMove(h, 0, sb, dr, "x", True, nt, entryNo)
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, "x", False, nt, entryNo)
    Report "CLI.3 an empty history recalls nothing, either way", _
           Not movedUp And Not moved And sb = 0, "up " & movedUp & ", down " & moved

    Set h = CliHistoryOf("a", "b", "c")
    sb = 0: dr = ""
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, "c", True, nt, entryNo)
    Report "CLI.3 with the newest already in the box, Ctrl+Up skips to the one before", _
           moved And nt = "b" And entryNo = 2 And sb = 2, _
           "moved " & moved & " to '" & nt & "' #" & entryNo & ", at " & sb
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, "b", False, nt, entryNo)
    Report "CLI.3 ...and Ctrl+Down skips it again, back to the box as it was", _
           moved And nt = "c" And entryNo = 0 And sb = 0, _
           "moved " & moved & " to '" & nt & "' #" & entryNo & ", at " & sb

    Set h = CliHistoryOf("only")
    sb = 0: dr = "": nt = ""
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, "only", True, nt, entryNo)
    Report "CLI.3 a lone command already in the box has nothing older", _
           Not moved And sb = 0, "moved " & moved & " to '" & nt & "'"

    Set h = CliHistoryOf("a", "b", "c")
    sb = 0: dr = ""
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, "mine", True, nt, entryNo)
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, "c", True, nt, entryNo)
    sb = 0                                  ' what the form's Change handler does on any edit
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, "b, edited", True, nt, entryNo)
    Report "CLI.3 after an edit, Ctrl+Up keeps the edit and starts again from the newest", _
           moved And nt = "c" And dr = "b, edited" And sb = 1, _
           "moved " & moved & " to '" & nt & "', kept '" & dr & "'"

    sb = 0: dr = ""
    moved = VLA_Console.VlaHistoryMove(h, 10, sb, dr, "", True, nt, entryNo)
    Report "CLI.3 a recalled command's number counts the ones the cap let go", _
           moved And entryNo = 13, "moved " & moved & ", #" & entryNo

    sb = 9: dr = ""
    moved = VLA_Console.VlaHistoryMove(h, 0, sb, dr, "x", True, nt, entryNo)
    Report "CLI.3 a position past the end starts again from what is being typed", _
           moved And nt = "c" And sb = 1 And dr = "x", "moved " & moved & " to '" & nt & "', at " & sb

    ' --- the console's own words ---
    Set h = CliHistoryOf("a", "b", "c")
    ' CLI.5: history's list comes back in listing, for the transcript, and
    ' leaves the box alone - only !N ever fills the box.
    isWord = CliHistoryAnswer("history", h, 0, boxText, status, listing, errText)
    Report "CLI.3 history lists what is kept, numbered, newest last", _
           isWord And listing = "1  a" & vbCrLf & "2  b" & vbCrLf & "3  c" And Len(boxText) = 0 And Len(errText) = 0, _
           "word " & isWord & ", got [" & listing & "], box [" & boxText & "] " & errText
    isWord = CliHistoryAnswer("history 2", h, 0, boxText, status, listing, errText)
    Report "CLI.3 history N lists only the last N", _
           isWord And listing = "2  b" & vbCrLf & "3  c", "got [" & listing & "] " & errText
    isWord = CliHistoryAnswer("history", h, 97, boxText, status, listing, errText)
    Report "CLI.3 history's numbers count the ones the cap let go, lined up", _
           isWord And listing = " 98  a" & vbCrLf & " 99  b" & vbCrLf & "100  c", "got [" & listing & "]"
    isWord = CliHistoryAnswer("history 0", h, 0, boxText, status, listing, errText)
    Report "CLI.3 history 0 lists nothing and leaves the box alone", _
           isWord And Len(listing) = 0 And Len(boxText) = 0 And Len(status) > 0 And Len(errText) = 0, _
           "got [" & listing & "] status [" & status & "] " & errText
    isWord = CliHistoryAnswer("  HISTORY 1 ", h, 0, boxText, status, listing, errText)
    Report "CLI.3 the console's words forgive case and surrounding spaces", _
           isWord And listing = "3  c", "got [" & listing & "] " & errText

    Set h = CliHistoryOf("(defmacro" & vbCrLf & "  (modal message)" & vbCrLf & vbTab & "(msgbox message))", _
                         String$(70, "x"))
    isWord = CliHistoryAnswer("history", h, 0, boxText, status, listing, errText)
    lines = Split(listing, vbCrLf)
    Report "CLI.3 history lists a many-line command as one line", _
           Arr1DItemIs(lines, 0, "1  (defmacro (modal message) (msgbox message))"), "got [" & listing & "]"
    Report "CLI.3 history cuts a long command short with ...", _
           Arr1DItemIs(lines, 1, "2  " & String$(57, "x") & "..."), "got [" & listing & "]"

    Set h = New Collection
    isWord = CliHistoryAnswer("history", h, 0, boxText, status, listing, errText)
    Report "CLI.3 history with nothing kept says so and leaves the box alone", _
           isWord And Len(listing) = 0 And Len(boxText) = 0 And Len(status) > 0 And Len(errText) = 0, _
           "got [" & listing & "] status [" & status & "] " & errText
    isWord = CliHistoryAnswer("!1", h, 0, boxText, status, listing, errText)
    Report "CLI.3 !N with nothing kept is refused, saying why", _
           InStr(errText, "no entry 1 ") > 0 And InStr(errText, "nothing has been kept") > 0, "got: " & errText

    Set h = CliHistoryOf("a", "(b" & vbCrLf & "  c)", "d")
    isWord = CliHistoryAnswer("!2", h, 0, boxText, status, listing, errText)
    Report "CLI.3 !N brings command N back exactly, line breaks and all", _
           isWord And boxText = "(b" & vbCrLf & "  c)" And Len(listing) = 0 And Len(errText) = 0, _
           "got [" & boxText & "] " & errText
    isWord = CliHistoryAnswer(" !003" & vbCrLf, h, 0, boxText, status, listing, errText)
    Report "CLI.3 !N forgives leading zeros and a trailing line break", _
           isWord And boxText = "d", "got [" & boxText & "] " & errText
    isWord = CliHistoryAnswer("!5", h, 10, boxText, status, listing, errText)
    Report "CLI.3 !N older than what is kept is refused, naming what is", _
           InStr(errText, "no entry 5 ") > 0 And InStr(errText, "11 to 13") > 0, "got: " & errText
    isWord = CliHistoryAnswer("!14", h, 10, boxText, status, listing, errText)
    Report "CLI.3 !N past the newest is refused the same way", _
           InStr(errText, "no entry 14 ") > 0 And InStr(errText, "11 to 13") > 0, "got: " & errText
    isWord = CliHistoryAnswer("!99999999999", h, 10, boxText, status, listing, errText)
    Report "CLI.3 !N too long to be a number is refused, not overflowed", _
           InStr(errText, "no entry 99999999999 ") > 0, "got: " & errText

    Set h = CliHistoryOf("a", "b", "c")
    cases = Array("History.", "history of A1:B2.", "historyx", "history -1", "history 2 3", _
                  "!", "!x", "! 3", "(history)", "Put 5 in A1.", "!3" & vbCrLf & "Put 5 in A1.")
    For k = LBound(cases) To UBound(cases)
        caseText = CStr(cases(k))
        isWord = CliHistoryAnswer(caseText, h, 0, boxText, status, listing, errText)
        Report "CLI.3 not one of the console's words, so it runs as before: " & Replace(caseText, vbCrLf, " / "), _
               Not isWord And Len(boxText) = 0 And Len(status) = 0 And Len(errText) = 0, _
               "word " & isWord & ", box [" & boxText & "] " & errText
    Next

    ' CLI.5 retired the two pins that stood here - the list refused when
    ' run unchanged from the box - with the guard itself: the list goes to
    ' the transcript now, and never into the box.
End Sub

' CLI.3: a throwaway history holding these commands, oldest first.
Private Function CliHistoryOf(ParamArray commands() As Variant) As Collection
    Dim h As Collection
    Dim v As Variant
    Set h = New Collection
    For Each v In commands
        VLA_Console.VlaHistoryPush h, CStr(v), 500
    Next
    Set CliHistoryOf = h
End Function

' CLI.3: one VLA_Console.VlaConsoleWordAnswer call with any refusal
' caught - its words in errText, "" when nothing was refused.
Private Function CliHistoryAnswer(ByVal text As String, ByVal h As Collection, ByVal base As Long, _
                                  ByRef boxText As String, ByRef status As String, _
                                  ByRef listing As String, ByRef errText As String) As Boolean
    errText = ""
    boxText = ""
    status = ""
    listing = ""
    On Error Resume Next
    CliHistoryAnswer = VLA_Console.VlaConsoleWordAnswer(text, h, base, boxText, status, listing)
    If Err.Number <> 0 Then errText = Err.Description
    On Error GoTo 0
End Function

' CLI.4: history.txt, as text and as bytes - VLA_Console's pure half
' again, so no pin touches the disk (U.20's own rule for this suite) and
' none reads the person's real history. The file itself - made, added
' to, read back after Excel restarts - is the owner's live test.
' Non-ASCII fixture text is built with ChrW, so this source stays ASCII.
Private Sub TestCliHistoryFile()
    Dim cases As Variant, k As Long, caseText As String, want As Boolean
    Dim enc As String, dec As String, ok As Boolean
    Dim h As Collection, tidy As Boolean, fileText As String, got As String
    Dim b() As Byte, n As Long, clean As Boolean

    ' --- one record, and back ---
    cases = Array("plain words", "a" & vbCrLf & "b", "a" & vbCr & "b", "a" & vbLf & "b", _
                  "C:\temp", "a literal \n, not a line break", "ends with \", "\\ two \\", _
                  "tab" & vbTab & "in it", _
                  ChrW(&HE9) & ChrW(&HA3) & ChrW(&H2014) & ChrW(&HD83D) & ChrW(&HDE00), _
                  "(defmacro" & vbCrLf & "  (twice x) ""a\""b""" & vbCrLf & "  (begin x x))")
    For k = LBound(cases) To UBound(cases)
        caseText = CStr(cases(k))
        enc = VLA_Console.VlaHistoryEncode(caseText)
        dec = ""
        ok = VLA_Console.VlaHistoryDecode(enc, dec)
        Report "CLI.4 a history record round-trips: " & CliShow(caseText), _
               ok And dec = caseText And InStr(enc, vbCr) = 0 And InStr(enc, vbLf) = 0, _
               "decoded " & ok & ", record [" & CliShow(enc) & "], back [" & CliShow(dec) & "]"
    Next
    Report "CLI.4 a record doubles a backslash", _
           VLA_Console.VlaHistoryEncode("C:\temp") = "C:\\temp", "got " & VLA_Console.VlaHistoryEncode("C:\temp")
    Report "CLI.4 a record writes a CRLF as \r\n", _
           VLA_Console.VlaHistoryEncode("a" & vbCrLf & "b") = "a\r\nb", _
           "got " & VLA_Console.VlaHistoryEncode("a" & vbCrLf & "b")
    Report "CLI.4 a literal backslash-n in a command stays itself, doubled", _
           VLA_Console.VlaHistoryEncode("\n") = "\\n", "got " & VLA_Console.VlaHistoryEncode("\n")
    Report "CLI.4 an e-acute is written as itself, not escaped", _
           VLA_Console.VlaHistoryEncode("caf" & ChrW(&HE9)) = "caf" & ChrW(&HE9), _
           "got " & CliShow(VLA_Console.VlaHistoryEncode("caf" & ChrW(&HE9)))

    cases = Array("\q", "ends in a lone \", "\", "a\x")
    For k = LBound(cases) To UBound(cases)
        caseText = CStr(cases(k))
        dec = "unset"
        ok = VLA_Console.VlaHistoryDecode(caseText, dec)
        Report "CLI.4 a damaged record is refused, not half-read: " & caseText, _
               Not ok And Len(dec) = 0, "decoded " & ok & " as [" & dec & "]"
    Next

    ' --- a whole file's text ---
    Set h = CliHistoryOf("a", "(b" & vbCrLf & "  c)", "d")
    fileText = VLA_Console.VlaHistoryFileText(h)
    Report "CLI.4 the tidy file is one record a line, each line ending CRLF", _
           fileText = "a" & vbCrLf & "(b\r\n  c)" & vbCrLf & "d" & vbCrLf, "got [" & CliShow(fileText) & "]"
    Set h = VLA_Console.VlaHistoryFromFileText(fileText, 500, tidy)
    Report "CLI.4 the tidy file reads back as the same commands, and is tidy", _
           h.Count = 3 And CollItemIs(h, 2, "(b" & vbCrLf & "  c)") And tidy, "count " & h.Count & ", tidy " & tidy
    Report "CLI.4 no commands is an empty file", _
           Len(VLA_Console.VlaHistoryFileText(New Collection)) = 0, "not empty"
    Set h = VLA_Console.VlaHistoryFromFileText("a" & vbLf & "b" & vbCrLf & "c" & vbCr & "d", 500, tidy)
    Report "CLI.4 a file reads with any line ending, and is untidy until rewritten", _
           h.Count = 4 And CollItemIs(h, 1, "a") And CollItemIs(h, 4, "d") And Not tidy, _
           "count " & h.Count & ", tidy " & tidy
    Set h = VLA_Console.VlaHistoryFromFileText("a" & vbCrLf & vbCrLf & "\q" & vbCrLf & "   " & vbCrLf & "b" & vbCrLf, 500, tidy)
    Report "CLI.4 blank, damaged and all-space lines are skipped", _
           h.Count = 2 And CollItemIs(h, 1, "a") And CollItemIs(h, 2, "b") And Not tidy, _
           "count " & h.Count & ", tidy " & tidy
    Set h = VLA_Console.VlaHistoryFromFileText("a" & vbCrLf & "a" & vbCrLf & "b" & vbCrLf, 500, tidy)
    Report "CLI.4 a repeat in the file collapses as it is read", _
           h.Count = 2 And Not tidy, "count " & h.Count & ", tidy " & tidy
    Set h = VLA_Console.VlaHistoryFromFileText("a" & vbCrLf & "b" & vbCrLf & "c" & vbCrLf & "d" & vbCrLf & "e" & vbCrLf, 3, tidy)
    Report "CLI.4 a file over the cap keeps only the newest", _
           h.Count = 3 And CollItemIs(h, 1, "c") And CollItemIs(h, 3, "e") And Not tidy, _
           "count " & h.Count & ", tidy " & tidy
    Set h = VLA_Console.VlaHistoryFromFileText("a" & vbCrLf & "b", 500, tidy)
    Report "CLI.4 a last line with no line break still reads", _
           h.Count = 2 And CollItemIs(h, 2, "b") And Not tidy, "count " & h.Count & ", tidy " & tidy
    Set h = VLA_Console.VlaHistoryFromFileText(ChrW(&HFEFF&) & "a" & vbCrLf, 500, tidy)
    Report "CLI.4 a byte-order mark is set aside, not read into the first command", _
           h.Count = 1 And CollItemIs(h, 1, "a") And Not tidy, "count " & h.Count & ", tidy " & tidy
    Set h = VLA_Console.VlaHistoryFromFileText("", 500, tidy)
    Report "CLI.4 an empty file is an empty history, already tidy", _
           h.Count = 0 And tidy, "count " & h.Count & ", tidy " & tidy

    ' --- the file's bytes ---
    n = VLA_Loader.VlaUtf8Encode("ab" & vbLf & "cd" & vbLf, b)
    Report "CLI.4 a whole file is read from its first byte", _
           VLA_Console.VlaHistoryTailStart(b, n, n) = 0, "got " & VLA_Console.VlaHistoryTailStart(b, n, n)
    Report "CLI.4 a tail read starts just past its first line feed", _
           VLA_Console.VlaHistoryTailStart(b, n, n + 10) = 3, "got " & VLA_Console.VlaHistoryTailStart(b, n, n + 10)
    n = VLA_Loader.VlaUtf8Encode("abcd", b)
    Report "CLI.4 a tail read with no line feed holds no whole line", _
           VLA_Console.VlaHistoryTailStart(b, n, n + 10) = n, "got " & VLA_Console.VlaHistoryTailStart(b, n, n + 10)
    n = VLA_Loader.VlaUtf8Encode("caf" & ChrW(&HE9) & vbCrLf, b)
    got = VLA_Console.VlaHistoryTextFromBytes(b, 0, n, clean)
    Report "CLI.4 a file that decodes comes back whole, and clean", _
           clean And got = "caf" & ChrW(&HE9) & vbCrLf, "clean " & clean & ", got [" & CliShow(got) & "]"
    fileText = "good" & vbCrLf & "bad X" & vbCrLf & "also good" & vbCrLf
    n = VLA_Loader.VlaUtf8Encode(fileText, b)
    b(InStr(fileText, "X") - 1) = &HE9       ' an e-acute saved as one ANSI byte by some other editor
    got = VLA_Console.VlaHistoryTextFromBytes(b, 0, n, clean)
    Report "CLI.4 a line in the wrong encoding costs that line, not the history", _
           Not clean And got = "good" & vbCrLf & "also good" & vbCrLf, _
           "clean " & clean & ", got [" & CliShow(got) & "]"

    ' --- what may be written to disk at all ---
    cases = Array("Protect this sheet with password hunter2.", False, _
                  "PROTECT SHEET WITH PASSWORD X.", False, _
                  "(set! apikey ""k"")", False, _
                  "Put my API key in A1.", False, _
                  "(debug-print ""a secret"")", False, _
                  "Put 5 in A1.", True, _
                  "(debug-print ""one"")", True, _
                  "history", True)
    For k = LBound(cases) To UBound(cases) Step 2
        caseText = CStr(cases(k))
        want = CBool(cases(k + 1))
        Report "CLI.4 " & IIf(want, "may be written to disk: ", "stays off the disk: ") & caseText, _
               VLA_Console.VlaHistoryMayKeepOnDisk(caseText) = want, _
               "got " & VLA_Console.VlaHistoryMayKeepOnDisk(caseText)
    Next
End Sub

' CLI.4: a text for a test's name or detail, with its line breaks and
' tabs made visible.
Private Function CliShow(ByVal s As String) As String
    CliShow = Replace(Replace(Replace(s, vbCr, "<CR>"), vbLf, "<LF>"), vbTab, "<TAB>")
End Function

' CLI.5: the transcript and the last three results - VLA_Console's pure
' half once more: the lines one command leaves, how a value is written,
' and the ring *, ** and *** ride in. Scalars, arrays and lists only - a
' range's own rendering needs a live sheet, so it is the owner's live
' test, beside the pane itself.
Private Sub TestCliTranscript()
    Dim printed As Collection, entry As String, res As Collection, lst As Collection
    Dim entries As Collection, k As Long, grid() As Variant
    Dim isWord As Boolean, wipes As Boolean, boxText As String, status As String, listing As String

    ' --- one command's lines ---
    entry = VLA_Console.VlaTranscriptEntry("(* 6 7)", Nothing, "", True, "42", "OK - 18:02:11")
    Report "CLI.5 an expression's entry: the command after ~, its value, the status", _
           entry = "~ (* 6 7)" & vbCrLf & "= 42" & vbCrLf & "OK - 18:02:11", "got [" & CliShow(entry) & "]"
    Set printed = New Collection
    printed.Add "one"
    printed.Add "two"
    entry = VLA_Console.VlaTranscriptEntry("(debug-print" & vbCrLf & "  ""one"")" & vbCrLf, printed, "", False, "", "OK")
    Report "CLI.5 a many-line command sits indented under its ~, and what it printed follows it", _
           entry = "~ (debug-print" & vbCrLf & "    ""one"")" & vbCrLf & "one" & vbCrLf & "two" & vbCrLf & "OK", _
           "got [" & CliShow(entry) & "]"
    entry = VLA_Console.VlaTranscriptEntry("!42", Nothing, "Frazaro: There is no entry 42." & vbCrLf & _
                                           "Frazaro: And a second.", False, "", "")
    Report "CLI.5 what Frazaro said is written in its own words, without the dialog's title - and an entry given no status ends there", _
           entry = "~ !42" & vbCrLf & "There is no entry 42." & vbCrLf & "And a second.", _
           "got [" & CliShow(entry) & "]"
    entry = VLA_Console.VlaTranscriptEntry("Put 5 in A1.", Nothing, "", False, "", "OK - 18:02:11")
    Report "CLI.5 a sentence that comes to nothing shows no = line", _
           entry = "~ Put 5 in A1." & vbCrLf & "OK - 18:02:11", "got [" & CliShow(entry) & "]"

    ' --- how a value is written ---
    CheckV "CLI.5 a whole number shows as itself", VLA_Console.VlaConsoleShowValue(42), "42"
    CheckV "CLI.5 a fraction shows with a full stop, whatever the locale", VLA_Console.VlaConsoleShowValue(2.5), "2.5"
    CheckV "CLI.5 a negative number keeps its sign", VLA_Console.VlaConsoleShowValue(-3), "-3"
    CheckV "CLI.5 text is quoted, its quotes and backslashes escaped as VLA writes them", _
           VLA_Console.VlaConsoleShowValue("say ""hi"" C:\x"), """say \""hi\"" C:\\x"""
    CheckV "CLI.5 true and false are spelled as VLA spells them", _
           VLA_Console.VlaConsoleShowValue(True) & " " & VLA_Console.VlaConsoleShowValue(False), "true false"
    CheckV "CLI.5 a date with no time shows as its day", VLA_Console.VlaConsoleShowValue(DateSerial(2026, 9, 24)), "2026-09-24"
    CheckV "CLI.5 a worksheet error shows by Excel's own name for it", VLA_Console.VlaConsoleShowValue(CVErr(2042)), "#N/A"
    CheckV "CLI.5 null shows as null", VLA_Console.VlaConsoleShowValue(Null), "null"
    CheckV "CLI.5 an array shows as (array ...), each item by the same rules", _
           VLA_Console.VlaConsoleShowValue(Array(1, "a", True)), "(array 1 ""a"" true)"
    CheckV "CLI.5 an empty array shows as (array)", VLA_Console.VlaConsoleShowValue(Array()), "(array)"
    ReDim grid(1 To 3, 1 To 2)
    CheckV "CLI.5 a grid - what a range's values come back as - shows by its size", _
           VLA_Console.VlaConsoleShowValue(grid), "an array of 3 rows and 2 columns"
    Set lst = New Collection
    lst.Add "a"
    lst.Add "b"
    CheckV "CLI.5 a list shows the way VLA writes it", VLA_Console.VlaConsoleShowValue(lst), "(a b)"
    CheckV "CLI.5 nothing shows as nothing", VLA_Console.VlaConsoleShowValue(Nothing), "nothing"
    CheckV "CLI.5 a long value is cut short at 400 characters", Len(VLA_Console.VlaConsoleShowValue(String$(500, "x"))), 400

    ' --- *, ** and *** ---
    Set res = New Collection
    VLA_Console.VlaResultsPush res, 1
    VLA_Console.VlaResultsPush res, 2
    Report "CLI.5 the newest result goes in front - it is * now", _
           res.Count = 2 And CollItemIs(res, 1, "2") And CollItemIs(res, 2, "1"), "count " & res.Count
    VLA_Console.VlaResultsPush res, 3
    VLA_Console.VlaResultsPush res, 4
    Report "CLI.5 only three results are kept - *, ** and ***", _
           res.Count = 3 And CollItemIs(res, 1, "4") And CollItemIs(res, 3, "2"), "count " & res.Count
    VLA_Console.VlaResultsPush res, lst
    Report "CLI.5 an object result goes in front like any other", _
           res.Count = 3 And CollItemIs(res, 2, "4") And CollItemIs(res, 3, "3"), "count " & res.Count

    ' --- the transcript's own cap ---
    Set entries = New Collection
    For k = 1 To 5
        VLA_Console.VlaTranscriptPush entries, "entry " & k, 3
    Next
    Report "CLI.5 the transcript keeps only its newest entries", _
           entries.Count = 3 And CollItemIs(entries, 1, "entry 3") And CollItemIs(entries, 3, "entry 5"), _
           "count " & entries.Count

    ' --- clear, and what Clear History asks (the owner's calls) ---
    isWord = VLA_Console.VlaConsoleWordAnswer("  CLEAR ", New Collection, 0, boxText, status, listing, wipes)
    Report "CLI.5 clear, alone and in any case, is the console's word for emptying the transcript", _
           isWord And wipes And Len(boxText) = 0 And Len(listing) = 0 And Len(status) > 0, _
           "word " & isWord & ", clears " & wipes & ", status [" & status & "]"
    isWord = VLA_Console.VlaConsoleWordAnswer("clear.", New Collection, 0, boxText, status, listing, wipes)
    Report "CLI.5 clear. with a full stop is not the console's word - it goes to the English reader", _
           Not isWord And Not wipes, "word " & isWord & ", clears " & wipes
    isWord = VLA_Console.VlaConsoleWordAnswer("Clear range A1:C10.", New Collection, 0, boxText, status, listing, wipes)
    Report "CLI.5 an English sentence that begins Clear is never the console's word", _
           Not isWord And Not wipes, "word " & isWord & ", clears " & wipes
    Report "CLI.5 Clear History's question names what goes - one command, and history.txt", _
           InStr(VLA_Console.VlaConsoleClearPrompt(1), "the 1 command kept") > 0 And _
           InStr(VLA_Console.VlaConsoleClearPrompt(1), "history.txt") > 0, "got: " & VLA_Console.VlaConsoleClearPrompt(1)
    Report "CLI.5 ...and counts several as several", _
           InStr(VLA_Console.VlaConsoleClearPrompt(9), "the 9 commands kept") > 0, "got: " & VLA_Console.VlaConsoleClearPrompt(9)

    ' --- the keys that work wherever the focus is (the owner's calls) ---
    ' Name, key, MSForms' Shift mask (1 Shift, 2 Ctrl, 4 Alt), what it does.
    Dim keyCases As Variant
    keyCases = Array("Esc closes the window", vbKeyEscape, 0, "close", _
                     "Ctrl+Shift+Delete clears the history", vbKeyDelete, 3, "clear history", _
                     "Ctrl+Backspace stays the box's - delete the word before", vbKeyBack, 2, "", _
                     "Ctrl+Delete stays the box's - delete the word after", vbKeyDelete, 2, "", _
                     "Shift+Delete stays the box's - cut", vbKeyDelete, 1, "", _
                     "Delete alone stays the box's", vbKeyDelete, 0, "", _
                     "Ctrl+Shift+Delete with Alt held too is not the chord", vbKeyDelete, 7, "")
    For k = LBound(keyCases) To UBound(keyCases) Step 4
        Report "CLI.5 " & keyCases(k), _
               VLA_Console.VlaConsoleWindowKey(CLng(keyCases(k + 1)), CLng(keyCases(k + 2))) = CStr(keyCases(k + 3)), _
               "got [" & VLA_Console.VlaConsoleWindowKey(CLng(keyCases(k + 1)), CLng(keyCases(k + 2))) & "]"
    Next
End Sub

' CLI.5: what a run comes to, and *, ** and *** - VLA_Interpreter's own
' half of the transcript, pinned through VlaInterpret itself. Pure: no
' program here touches a sheet. Every value is compared through
' VlaConsoleShowValue, which is safe on anything a run might come to.
Private Sub TestCliConsoleResults()
    Dim frame As Object, v As Variant, had As Boolean, res As Collection
    Dim printed As Collection, errText As String

    Set frame = VLA_Interpreter.VlaInterpret("(+ 2 3)")
    had = VLA_Interpreter.VlaInterpreterValue(v)
    Report "CLI.5 a top-level expression is what the run comes to", _
           had And VLA_Console.VlaConsoleShowValue(v) = "5", "had " & had & ", " & VLA_Console.VlaConsoleShowValue(v)
    Set frame = VLA_Interpreter.VlaInterpret("(set! x 6) (* x 7)")
    had = VLA_Interpreter.VlaInterpreterValue(v)
    Report "CLI.5 it is the LAST top-level form's value", _
           had And VLA_Console.VlaConsoleShowValue(v) = "42", "had " & had & ", " & VLA_Console.VlaConsoleShowValue(v)
    Set frame = VLA_Interpreter.VlaInterpret("7")
    had = VLA_Interpreter.VlaInterpreterValue(v)
    Report "CLI.5 a bare value at top level is what the run comes to", _
           had And VLA_Console.VlaConsoleShowValue(v) = "7", "had " & had & ", " & VLA_Console.VlaConsoleShowValue(v)
    Set frame = VLA_Interpreter.VlaInterpret("(function twice ((n)) (return (* n 2))) (twice 21)")
    had = VLA_Interpreter.VlaInterpreterValue(v)
    Report "CLI.5 a call to the run's own function comes to what it returns", _
           had And VLA_Console.VlaConsoleShowValue(v) = "42", "had " & had & ", " & VLA_Console.VlaConsoleShowValue(v)
    Set frame = VLA_Interpreter.VlaInterpret("(+ 1 1) (debug-print ""x"")")
    had = VLA_Interpreter.VlaInterpreterValue(v)
    Report "CLI.5 a run that ends in a statement comes to nothing", Not had, "had " & had
    Set frame = VLA_Interpreter.VlaInterpret("(begin (+ 1 2))")
    had = VLA_Interpreter.VlaInterpreterValue(v)
    Report "CLI.5 only the top-level form counts - an expression inside a statement does not", _
           Not had, "had " & had
    Set frame = VLA_Interpreter.VlaInterpret("(+ 1 2) (function f () (return 1))")
    had = VLA_Interpreter.VlaInterpreterValue(v)
    Report "CLI.5 a run that ends in a definition comes to nothing", Not had, "had " & had

    Set frame = VLA_Interpreter.VlaInterpret("(debug-print ""a"") (debug-print 1 2)")
    Set printed = VLA_Interpreter.VlaInterpreterPrinted()
    Report "CLI.5 what debug-print printed comes back one line each", _
           printed.Count = 2 And CollItemIs(printed, 1, "a") And CollItemIs(printed, 2, "1 2"), _
           "count " & printed.Count

    Set res = New Collection
    res.Add 21                  ' * - the newest
    res.Add 5                   ' **
    Set frame = VLA_Interpreter.VlaInterpret("(* * 2)", consoleResults:=res)
    had = VLA_Interpreter.VlaInterpreterValue(v)
    Report "CLI.5 * is the last result, and (* * 2) doubles it - * in head position is still multiplication", _
           had And VLA_Console.VlaConsoleShowValue(v) = "42", "had " & had & ", " & VLA_Console.VlaConsoleShowValue(v)
    Set frame = VLA_Interpreter.VlaInterpret("(+ ** 1)", consoleResults:=res)
    had = VLA_Interpreter.VlaInterpreterValue(v)
    Report "CLI.5 ** is the result before it", _
           had And VLA_Console.VlaConsoleShowValue(v) = "6", "had " & had & ", " & VLA_Console.VlaConsoleShowValue(v)
    errText = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret("(+ *** 1)", consoleResults:=res)
    If Err.Number <> 0 Then errText = Err.Description
    On Error GoTo 0
    Report "CLI.5 *** before there are three results is refused in the console's own words", _
           InStr(errText, "'***' holds one of the CLI's last three results") > 0, "got: " & errText
    errText = ""
    On Error Resume Next
    Set frame = VLA_Interpreter.VlaInterpret("(+ * 1)")
    If Err.Number <> 0 Then errText = Err.Description
    On Error GoTo 0
    Report "CLI.5 outside the CLI, * is an ordinary name with nothing bound to it", _
           Len(errText) > 0 And InStr(errText, "CLI's last three results") = 0, "got: " & errText

    ' What the CLI hands straight to the interpreter (VLA_IDE.VlaCliIsVla).
    Dim cases As Variant, k As Long, caseText As String, want As Boolean
    cases = Array("(+ 1 2)", True, "  *  ", True, "**", True, "***", True, _
                  vbCrLf & "  (+ 1 2)", True, "****", False, "* 2", False, "Put 5 in A1.", False, _
                  "; a note" & vbCrLf & "(+ 1 2)", True, "  ; nothing but a note", True)
    For k = LBound(cases) To UBound(cases) Step 2
        caseText = CStr(cases(k))
        want = CBool(cases(k + 1))
        Report "CLI.5 " & IIf(want, "goes to the interpreter: ", "goes to the English reader: ") & CliShow(caseText), _
               VLA_IDE.VlaCliIsVla(caseText) = want, "got " & VLA_IDE.VlaCliIsVla(caseText)
    Next

    ' The sample the CLI opens with, since CLI.5 under three ; comments -
    ' which the English reader would refuse, had the switch above not
    ' learned that ; is VLA's.
    Report "CLI.5 the sample the CLI opens with goes to the interpreter, comments and all", _
           VLA_IDE.VlaCliIsVla(VLA_Console.VlaConsoleSample()), "it would go to the English reader"
    Dim sampleForms As Long
    sampleForms = -1
    On Error Resume Next
    sampleForms = VLA.VlaReadForms(VLA_Console.VlaConsoleSample()).Count
    On Error GoTo 0
    Report "CLI.5 the sample reads as its three forms - the comments are only comments", _
           sampleForms = 3, "forms: " & sampleForms & IIf(sampleForms = -1, " (the reader refused it)", "")
End Sub

' ---------------------------------------------------------------------
'  LX.13: a word shaped like a cell (one to three letters, then one to
'  seven digits) is never a name. It is refused where a name is made,
'  and each refusal is read for its id, the word it names (as written
'  and as a cell) and the line the IDE marks red.
'  Then the sentences that must keep working: a cell after the word
'  "cell", quoted text, a longer name - and, with english.vla loaded, a
'  sheet and a pivot field called Q1 and the one sentence where an
'  earlier rule reads the word as a value before a later rule matches it
'  as a range. Loading english.vla runs its two LX.13 test-fail proofs.
'  G-PARAPHRASE: where a value is read such a word is the cell, as
'  "cell A1" is, so the three refusals of a value read are readings
'  here. A rule that would make a name of one steps aside for a later
'  rule, so with english.vla loaded "Set A1 to 5." puts 5 into A1, and
'  where no rule reads a cell the lesson is the refusal as it was, on
'  its own line. Beside them the engine's other arms of that item: the
'  word range left out of a function phrase, the Create declaration
'  standing aside for a sheet, and "this" never a sheet's name. Every
'  expectation is the port's answer (core/src/english).
' ---------------------------------------------------------------------
Private Sub TestLx13CellShapedNames()
    EnglishResetGrammar

    ' Names, where each is made.
    CheckCellShapedRefused "Set A1 to 5.", "a1", "A1", 1
    CheckCellShapedRefused "Add 5 to B2.", "b2", "B2", 1
    CheckCellShapedRefused "Increase q1 by 5.", "q1", "Q1", 1
    CheckCellShapedRefused "Create a number called fy24.", "fy24", "FY24", 1
    CheckCellShapedRefused "Count c1 from 1 to 3, log c1.", "c1", "C1", 1
    CheckCellShapedRefused "Create a list called items." & vbLf & "For each r2 in items, log r2.", "r2", "R2", 2
    CheckCellShapedRefused "Log 1." & vbLf & vbLf & "To tx2:" & vbLf & "  Log 2.", "tx2", "TX2", 3
    CheckCellShapedRefused "To stamp, with q1 of 1:" & vbLf & "  Log 2.", "q1", "Q1", 1
    CheckCellShapedRefused "Define h2 as 5.", "h2", "H2", 1

    ' Values, where each is read: the cell (G-PARAPHRASE; each of these
    ' three was refused). Only the built-in phrases are loaded here, so
    ' no Put: that is a phrasebook rule, and its cases wait for
    ' english.vla below.
    AssertEnglish "lx.13: a bare cell in a condition is the cell", _
        "Set total to 1." & vbLf & "If A1 is 5, log ""five"".", "(if (= (vlacompare (range ""a1"") 5) 0)"
    AssertEnglish "lx.13: a bare cell in arithmetic is the cell", _
        "Set total to fy24 times 2.", "(set! total (* (range ""fy24"") 2))"
    AssertEnglish "lx.13: a bare cell in a block's sentence is the cell", _
        "Repeat 2 times:" & vbLf & "  Log 1." & vbLf & "  Set total to b2 plus 1.", "(set! total (+ (range ""b2"") 1))"
    ' A name made in a later sentence is refused on that sentence's line.
    CheckCellShapedRefused "Set total to 1." & vbLf & "Add 5 to B2.", "b2", "B2", 2
    ' With no rule for it, a sheet created is the rules' refusal and no
    ' longer the Create declaration's.
    CheckRefusedAs "g-paraphrase: with the built-in phrases alone, Create a sheet is not understood", _
        "Create a sheet called Report.", "english-parse-error", 1
    AssertEnglish "g-paraphrase: a declaration is still the Create declaration's", _
        "Create a number called total.", "(dim total Double)"

    ' Still sayable.
    AssertEnglish "lx.13: a cell after the word cell still reads as a value", "Set total to cell A1 plus 1.", "(set! total (+ (range ""a1"") 1))"
    AssertEnglish "lx.13: a hyphenated name that begins like a cell is a name", "Set q1-total to 5.", "(set! q1-total 5)"
    AssertEnglish "lx.13: four letters and digits are not a cell, so they are a name", "Set abcd1 to 5.", "(set! abcd1 5)"
    AssertEnglish "lx.13: quoted text is text", "Set label to ""A1"".", "(set! label ""A1"")"

    Dim loadErr As String
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabulary FindDevFile("english.vla")
    If Err.Number <> 0 Then loadErr = Err.Description
    On Error GoTo 0
    Report "lx.13: english.vla loads, its two cell-shaped test-fail proofs included", Len(loadErr) = 0, loadErr
    If Len(loadErr) = 0 Then
        AssertEnglish "lx.13: bare cells read under a phrasebook rule are the cells", _
            "Put A1 plus B1 into cell C1.", "(set! (range ""c1"") (+ (range ""a1"") (range ""b1"")))"
        CheckCellShapedRefused "Remember range A1:A3 as fy24.", "fy24", "FY24", 1
        ' G-PARAPHRASE: the built-in "set {v:var} to {e:expr}" steps
        ' aside, and the phrasebook's "set [cell] {r:cell} to {e:expr}"
        ' takes the sentence.
        AssertEnglish "g-paraphrase: Set A1 to 5 puts 5 into the cell", _
            "Set A1 to 5.", "(set! (range ""a1"") 5)"
        AssertEnglish "g-paraphrase: a cell written bare is read bare", _
            "Set A1 to 5." & vbLf & "Set total to A1.", "(set! total (range ""a1""))"
        ' Where no rule reads a cell, the lesson, on the sentence's line.
        CheckCellShapedRefused "Add 5 to B2.", "b2", "B2", 1
        CheckCellShapedRefused "Set A1 to 5." & vbLf & "Increase B2 by 10.", "b2", "B2", 2
        ' The word a walk keeps is that walk's: the next sentence's
        ' refusal is its own.
        CheckRefusedAs "g-paraphrase: a sentence after a cell is set is refused for itself", _
            "Set A1 to 5." & vbLf & "Flibber wobble.", "english-parse-error", 2
        ' The word range left out of a function phrase, and only there.
        AssertEnglish "g-paraphrase: the sum of a range said bare", _
            "Set total to the sum of B2:B10.", "(set! total (sum-of (range ""b2:b10"")))"
        AssertEnglish "g-paraphrase: a phrase with a closing clause over a range said bare", _
            "Set spread to standard deviation of B2:B50 as a sample.", _
            "(set! spread (sample-standard-deviation-of (range ""b2:b50"")))"
        AssertEnglish "g-paraphrase: a name under the same word is the function word's", _
            "Set total to sum of revenues.", "(set! total (sum-of revenues))"
        CheckRefusedAs "g-paraphrase: a function word with no such phrase reads no bare range", _
            "Set n to count of B2:B10.", "english-parse-error", 1
        ' The Create declaration stands aside for a sheet, and for nothing else.
        AssertEnglish "g-paraphrase: Create a sheet called Report adds the sheet", _
            "Create a sheet called Report.", "(add-sheet-called ""report"")"
        CheckRefusedAs "g-paraphrase: Create a chart is still the Create declaration's refusal", _
            "Create a chart called Sales.", "english-create-unknown-kind", -1
        ' "this sheet" is never a sheet called this.
        CheckRefusedAs "g-paraphrase: this is not a sheet's name", _
            "Work on this sheet.", "english-parse-error", 1
        AssertEnglish "g-paraphrase: in quotes it is a name like any other", _
            "Work on ""this"".", "(vlaensuresheet ""this"")"
        AssertEnglish "lx.13: a cell after the word cell is still a cell", "Put 5 into cell A1.", "(set! (range ""a1"") 5)"
        AssertEnglish "lx.13: a sheet called Q1 is still a sheet", "Work on sheet Q1.", "(vlaensuresheet ""q1"")"
        AssertEnglish "lx.13: a pivot field called Q1 still reaches the pivot rule", _
            "Add Q1 to pivot SalesPivot as a sum.", "(pivot-values-sum ""salespivot"" (array ""q1""))"
        AssertEnglish "lx.13: a rule reading B2 as a value first does not stop a later one reading it as a range", _
            "Delete B2 and shift cells up.", "(delete-shift-up (range ""b2""))"
    End If
    EnglishResetGrammar
End Sub

' U.26: VLA_IDE.VlaIdeCellText, purely - what the marks column is handed
' so that it shows a refusal whole. That Excel really hides a leading
' apostrophe, and shows this text whole, is the host half:
' VLA_Tests_Host.TestU26MarkShowsQuote.
Private Sub TestU26CellText()
    CheckV "u.26: a refusal opening with a quote keeps it, behind Excel's own mark", _
           VLA_IDE.VlaIdeCellText("'a2' is shaped like a cell"), "''a2' is shaped like a cell"
    CheckV "u.26: text Excel would read as a formula stays text", _
           VLA_IDE.VlaIdeCellText("=SUM(A1:A2)"), "'=SUM(A1:A2)"
    CheckV "u.26: an ordinary refusal is written as it is", _
           VLA_IDE.VlaIdeCellText("I understood 'put 1'"), "I understood 'put 1'"
    CheckV "u.26: nothing stays nothing", VLA_IDE.VlaIdeCellText(""), ""
End Sub

' SEC.21: VLA_IDE.VlaIdeLogKept, purely - what the feedback log may keep
' of a sentence Check did not understand and of the message it was given.
' An ordinary pair is kept word for word; a sentence naming a secret is
' not kept and neither is its message, which can quote the word Check did
' not know; and a message naming one keeps neither. The words that name a
' secret are CLI.4's (TestCliHistoryFile holds the list).
Private Sub TestSec21LogKept()
    Dim keptSentence As String
    Dim keptSaid As String
    VLA_IDE.VlaIdeLogKept "Frobnicate the widget.", "I don't understand 'frobnicate'", keptSentence, keptSaid
    CheckV "sec.21: an ordinary sentence is kept word for word", keptSentence, "Frobnicate the widget."
    CheckV "sec.21: and so is what was said of it", keptSaid, "I don't understand 'frobnicate'"

    VLA_IDE.VlaIdeLogKept "Frobnicate the password hunter2.", "I don't know the word 'hunter2'", keptSentence, keptSaid
    Report "sec.21: a sentence naming a password is not kept", _
           InStr(1, keptSentence, "hunter2", vbTextCompare) = 0 And InStr(1, keptSentence, "not kept", vbTextCompare) > 0, _
           "kept: " & keptSentence
    Report "sec.21: nor is the message, which can quote it", _
           InStr(1, keptSaid, "hunter2", vbTextCompare) = 0 And InStr(1, keptSaid, "not kept", vbTextCompare) > 0, _
           "kept: " & keptSaid

    VLA_IDE.VlaIdeLogKept "Set x to 1.", "the API key 'abc123' is not a number", keptSentence, keptSaid
    Report "sec.21: a message naming a secret keeps neither", _
           InStr(1, keptSaid, "abc123", vbTextCompare) = 0 And keptSentence <> "Set x to 1.", _
           "kept: " & keptSentence & " / " & keptSaid

    VLA_IDE.VlaIdeLogKept "", "", keptSentence, keptSaid
    Report "sec.21: an empty pair is kept as it is", Len(keptSentence) = 0 And Len(keptSaid) = 0, _
           "kept: " & keptSentence & " / " & keptSaid
End Sub

' SEC.25: VLA_IDE.VlaIdeApprovalLine, purely - one recorded phrasebook
' decision as a report shows it. The report a person copies out and sends
' on names the file and leaves its folder out, whichever way the path's
' slashes lean; this device's own screen shows the whole path, as before;
' and a decision recorded with no digest still says it will not ask again.
Private Sub TestSec25ReportNames()
    CheckV "sec.25: the report copied out names the file and leaves its folder out", _
           VLA_IDE.VlaIdeApprovalLine("c:\users\ann\downloads\english.vla", "abc123|granted", True), _
           "  granted: english.vla"
    CheckV "sec.25: this device's own screen shows the whole path, as before", _
           VLA_IDE.VlaIdeApprovalLine("c:\users\ann\downloads\english.vla", "abc123|granted", False), _
           "  granted: c:\users\ann\downloads\english.vla"
    CheckV "sec.25: a path written with forward slashes is cut the same way", _
           VLA_IDE.VlaIdeApprovalLine("https://example.com/books/team.vla", "abc123|denied", True), _
           "  denied: team.vla"
    CheckV "sec.25: a decision with no digest still says it will not ask again", _
           VLA_IDE.VlaIdeApprovalLine("c:\x\team.vla", "|denied", True), _
           "  denied: team.vla   (remembered regardless of the file's contents - editing it will not re-ask)"
End Sub

' U.29: VLA_IDE.VlaIdeStatusBarBack, purely - what a Run hands the status
' bar back as. An idle bar reads back as the text FALSE, and handing that
' text back would show the word, so FALSE in any case gives the bar back to
' Excel; other words are shown again. That a Run gives the settings back
' at all is the host half: VLA_Tests_Host.TestU29GivesBackExcel.
Private Sub TestU29StatusBarBack()
    Dim back As Variant
    back = VLA_IDE.VlaIdeStatusBarBack("FALSE")
    CheckV "u.29: an idle status bar, read back as the text FALSE, goes back to Excel", _
           TypeName(back) & ":" & CStr(back), "Boolean:False"
    back = VLA_IDE.VlaIdeStatusBarBack("False")
    CheckV "u.29: so does VBA's own spelling of it", TypeName(back) & ":" & CStr(back), "Boolean:False"
    back = VLA_IDE.VlaIdeStatusBarBack("Reading the ledger...")
    CheckV "u.29: words that were there before the run are shown again", _
           TypeName(back) & ":" & CStr(back), "String:Reading the ledger..."
End Sub

' G-PARAPHRASE: one program refused, by its id and by the line the IDE
' will mark red; a line below 0 asks for no line.
Private Sub CheckRefusedAs(ByVal label As String, ByVal program As String, _
                           ByVal wantId As String, ByVal wantLine As Long)
    Dim en As Long, d As String, gotId As String, gotLine As Long
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    Err.Clear
    EnglishToVla program
    en = Err.Number
    d = Err.Description
    On Error GoTo 0
    gotId = VLA_Messages.VlaLastRaisedMsgId()
    gotLine = EnglishLastErrorLine()
    Report label, en <> 0 And gotId = wantId And (wantLine < 0 Or gotLine = wantLine), _
           "err " & en & " [" & gotId & "] line " & gotLine & ": " & d
End Sub

' LX.13: one program refused by id, by the word it names - as written and
' as a cell - and by the line the IDE will mark red.
Private Sub CheckCellShapedRefused(ByVal program As String, ByVal word As String, _
                                   ByVal shown As String, ByVal wantLine As Long)
    Dim en As Long, d As String, gotId As String, gotLine As Long
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    Err.Clear
    EnglishToVla program
    en = Err.Number
    d = Err.Description
    On Error GoTo 0
    gotId = VLA_Messages.VlaLastRaisedMsgId()
    gotLine = EnglishLastErrorLine()
    Report "lx.13: " & Replace(program, vbLf, " / ") & " is refused, naming '" & word & "'", _
           en <> 0 And gotId = "english-cell-shaped-name" _
           And InStr(1, d, "'" & word & "' is shaped like a cell", vbBinaryCompare) > 0 _
           And InStr(1, d, "cell " & shown, vbBinaryCompare) > 0 _
           And gotLine = wantLine, _
           "err " & en & " [" & gotId & "] line " & gotLine & ": " & d
End Sub

' ---------------------------------------------------------------------
'  U.31: the seven reserved identifiers VBA's editor refuses that
'  IsReservedName accepted (found under U.30, 2026-10-01): a value or a step
'  of such a name checked clean and failed to compile. Each is refused where
'  the name is made, by the reserved-word refusal; a hyphenated name that
'  begins with one is a name as before. Dispatched before
'  TestU30EngineCallNames, whose reload of the phrasebook serves the tests
'  after it; this one needs only the built-in rules.
' ---------------------------------------------------------------------
Private Sub TestU31ReservedWords()
    EnglishResetGrammar
    CheckReservedRefused "Set return to 5.", "return", "u.31"
    CheckReservedRefused "Set gosub to 5.", "gosub", "u.31"
    CheckReservedRefused "Set global to 5.", "global", "u.31"
    CheckReservedRefused "Set scale to 5.", "scale", "u.31"
    CheckReservedRefused "Set circle to 5.", "circle", "u.31"
    CheckReservedRefused "Set decimal to 5.", "decimal", "u.31"
    CheckReservedRefused "To longlong of x:" & vbLf & "  Give back x.", "longlong", "u.31"
    AssertEnglish "u.31: a hyphenated name that begins with a reserved word is a name", _
        "Set return-code to 5.", "(set! return-code 5)"
End Sub

' ---------------------------------------------------------------------
'  U.30: a name the code Frazaro writes calls by name - VBA's functions,
'  Excel's objects, what a built-in function word compiles to - is never
'  one of the program's names. Refused where every name is made, each
'  read for its id, the word and the line the IDE marks red: an action in
'  all four To forms, a parameter after with, using and of, a variable
'  made by Set, Create, Count, For each and Increase, a Define, and, with
'  english.vla loaded, a name a phrasebook rule makes. One of each source:
'  the interpreter's builtins (len, trim, left, round, instr, msgbox), the
'  function words' targets (month, vlafirst), Excel's objects (range,
'  cells, rows, worksheets, application) and the emitter's own words
'  (array, debug, err). Then what must keep working: a longer name, a
'  function word's own English word as a name, and the function words
'  themselves. Then the reserved list's new members, by the reserved-word
'  refusal. Then the six built-ins the interpreter answers from U.30, and
'  a wrong count refused by name, as IN.17's are.
' ---------------------------------------------------------------------
Private Sub TestU30EngineCallNames()
    EnglishResetGrammar

    ' The done-when's three, and the other To forms.
    CheckEngineCallRefused "Log 1." & vbLf & vbLf & "To len of x:" & vbLf & "  Give back x.", "len", 3
    CheckEngineCallRefused "To range of x:" & vbLf & "  Give back x.", "range", 1
    CheckEngineCallRefused "To get trim:" & vbLf & "  Give back 1.", "trim", 1
    CheckEngineCallRefused "To cells:" & vbLf & "  Log 1.", "cells", 1
    CheckEngineCallRefused "To month of x:" & vbLf & "  Give back x.", "month", 1
    CheckEngineCallRefused "To get vlafirst using x:" & vbLf & "  Give back x.", "vlafirst", 1

    ' Parameters, after with, using and of.
    CheckEngineCallRefused "To stamp, with round of 1:" & vbLf & "  Log round.", "round", 1
    CheckEngineCallRefused "To tally using left:" & vbLf & "  Give back left.", "left", 1
    CheckEngineCallRefused "To shift of rows:" & vbLf & "  Give back rows.", "rows", 1

    ' Variables, where each is made, and a Define.
    CheckEngineCallRefused "Set worksheets to 5.", "worksheets", 1
    CheckEngineCallRefused "Set Range to 5.", "range", 1
    CheckEngineCallRefused "Create a list called application.", "application", 1
    CheckEngineCallRefused "Count err from 1 to 3, log err.", "err", 1
    CheckEngineCallRefused "Create a list called items." & vbLf & "For each debug in items, log debug.", "debug", 2
    CheckEngineCallRefused "Increase instr by 5.", "instr", 1
    CheckEngineCallRefused "Log 1." & vbLf & "Define array as 5.", "array", 2

    ' Still sayable: a longer name, a function word's English word, and the
    ' function words themselves.
    AssertEnglish "u.30: a longer name is a name", _
        "To length-of-text of x:" & vbLf & "  Give back length of x." & vbLf & vbLf & _
        "Set n to length-of-text of ""abc"".", "(set! n (length-of-text ""abc""))"
    AssertEnglish "u.30: a hyphenated name that begins like one is a name", "Set trim-width to 5.", "(set! trim-width 5)"
    AssertEnglish "u.30: a function word's English word is still a name", "Set length to 5.", "(set! length 5)"
    AssertEnglish "u.30: length of still compiles to len", "Set n to length of ""abc"".", "(set! n (len ""abc""))"
    AssertEnglish "u.30: month of still compiles to month", "Set m to month of today.", "(set! m (month (date)))"

    ' The reserved list's new members: VBA refuses them as names outright.
    CheckReservedRefused "Set cstr to 5.", "cstr"
    CheckReservedRefused "Set int to 5.", "int"
    CheckReservedRefused "To fix of x:" & vbLf & "  Give back x.", "fix"

    Dim loadErr As String
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabulary FindDevFile("english.vla")
    If Err.Number <> 0 Then loadErr = Err.Description
    On Error GoTo 0
    Report "u.30: english.vla loads, every proof's names allowed", Len(loadErr) = 0, loadErr
    If Len(loadErr) = 0 Then
        CheckEngineCallRefused "Remember range A1:A3 as columns.", "columns", 1
        CheckEngineCallRefused "Ask ""Name?"" and put answer into msgbox.", "msgbox", 1
    End If
    EnglishResetGrammar

    ' The six built-ins the interpreter answers from U.30. 45000 is
    ' 15 March 2023; 45000.75 is six in the evening of that day, and
    ' .7604166667 a quarter past.
    CheckV "u.30: abs under Interpret", VLA_Interpreter.VlaEvalExpression("(abs -3)"), 3
    CheckV "u.30: month under Interpret", VLA_Interpreter.VlaEvalExpression("(month 45000)"), 3
    CheckV "u.30: year under Interpret", VLA_Interpreter.VlaEvalExpression("(year 45000)"), 2023
    CheckV "u.30: day under Interpret", VLA_Interpreter.VlaEvalExpression("(day 45000)"), 15
    CheckV "u.30: hour under Interpret", VLA_Interpreter.VlaEvalExpression("(hour 45000.75)"), 18
    CheckV "u.30: minute under Interpret", VLA_Interpreter.VlaEvalExpression("(minute 45000.7604166667)"), 15
    CheckV "u.30: month of today, as English writes it, under Interpret", _
           VLA_Interpreter.VlaEvalExpression("(month (date))"), Month(Date)
    Dim arN As Long, arD As String
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    Err.Clear
    VLA_Interpreter.VlaEvalExpression "(month 1 2)"
    arN = Err.Number
    arD = Err.Description
    On Error GoTo 0
    Report "u.30: (month 1 2) is refused by name, before it runs", _
           arN <> 0 And VLA_Messages.VlaLastRaisedMsgId() = "interp-builtin-arity" _
           And InStr(1, arD, "'month' takes 1 argument, but this call gives it 2.", vbBinaryCompare) > 0, _
           "err " & arN & " [" & VLA_Messages.VlaLastRaisedMsgId() & "] " & arD
End Sub

' U.30: one program refused by id, by the word it names and by the line the
' IDE will mark red.
Private Sub CheckEngineCallRefused(ByVal program As String, ByVal word As String, ByVal wantLine As Long)
    Dim en As Long, d As String, gotId As String, gotLine As Long
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    Err.Clear
    EnglishToVla program
    en = Err.Number
    d = Err.Description
    On Error GoTo 0
    gotId = VLA_Messages.VlaLastRaisedMsgId()
    gotLine = EnglishLastErrorLine()
    Report "u.30: " & Replace(program, vbLf, " / ") & " is refused, naming '" & word & "'", _
           en <> 0 And gotId = "english-engine-call-name" _
           And InStr(1, d, "'" & word & "' already means something to Excel", vbBinaryCompare) > 0 _
           And gotLine = wantLine, _
           "err " & en & " [" & gotId & "] line " & gotLine & ": " & d
End Sub

' U.30: one program refused as a reserved word, by id and word.
Private Sub CheckReservedRefused(ByVal program As String, ByVal word As String, Optional ByVal itemId As String = "u.30")
    Dim en As Long, d As String, gotId As String
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    Err.Clear
    EnglishToVla program
    en = Err.Number
    d = Err.Description
    On Error GoTo 0
    gotId = VLA_Messages.VlaLastRaisedMsgId()
    Report itemId & ": " & Replace(program, vbLf, " / ") & " is refused as a reserved word", _
           en <> 0 And gotId = "english-reserved-word-name" _
           And InStr(1, d, "'" & word & "' is a reserved word", vbBinaryCompare) > 0, _
           "err " & en & " [" & gotId & "]: " & d
End Sub

' F.1: the dot count - rules whose template reaches the VBA object
' model directly instead of through a named macro or runtime helper.
' Publish it; watch it fall; fail a test when it rises (BETA_REARVIEW.md's
' own words for this item). Counts every top-level form containing
' "(. " that is NOT itself a (defmacro ...) form - macro BODIES are
' where the dots are supposed to live, per F.1's own finish line ("the
' dots live in prelude.vla," today the phrasebook's own defmacro
' forms, since prelude.vla (F.3) does not exist yet). Also counts
' "application.worksheetfunction." outside a defmacro form - F.1's
' other bare-dotted-call category (sum/average/max/min/vlookup/sumif/
' countif).
' Excludes the two core-language "Append to <list>" proofs by name
' (they test Collection.Add, a language feature, not a spreadsheet
' rule) rather than silently, so a real regression is never absorbed
' into that exception unnoticed.
' F.13: rewritten for the vocabulary-grammar migration - the old
' version recognized a macro body by its own "macro:" line prefix,
' which no longer exists (defmacro forms are bare now, no wrapper).
' The new version reads the whole file as real forms (VLA.VlaReadForms
' - the same reader every other caller in this codebase now uses) and
' asks each top-level form's OWN head symbol whether it is "defmacro"
' - structural, not a line-prefix guess, and correct regardless of how
' a defmacro form happens to be formatted across lines.
Public Function VlaDotCount(Optional ByVal vocabPath As String = "") As Long
    VLA_Provenance.VlaClosedToCells "VlaDotCount"
    If Len(vocabPath) = 0 Then vocabPath = FindDevFile("english.vla")
    Dim src As String
    src = ReadTextFileUtf8(vocabPath)
    Dim forms As Collection
    Set forms = VLA.VlaReadForms(src)
    Dim n As Long
    Dim f As Variant
    For Each f In forms
        Dim isMacro As Boolean
        isMacro = False
        If IsObject(f) Then
            Dim fl As Collection
            Set fl = f
            If fl.Count > 0 Then
                If Not IsObject(fl.Item(1)) Then
                    isMacro = (VLA_Identity.Fold(CStr(fl.Item(1))) = "defmacro")
                End If
            End If
        End If
        If Not isMacro Then
            Dim ftxt As String
            ftxt = VLA.VlaWriteForm(f)
            If InStr(1, ftxt, "found-items", vbBinaryCompare) = 0 Then
                If InStr(1, ftxt, "(. ", vbBinaryCompare) > 0 Then
                    n = n + 1
                ElseIf InStr(1, ftxt, "application.worksheetfunction.", vbBinaryCompare) > 0 Then
                    n = n + 1
                End If
            End If
        End If
    Next
    VlaDotCount = n
End Function

' AS.6: SD-6's contract, as one callable function instead of three
' ad-hoc checks - instructions.txt, english.vla, and alonzo.vla (the
' function loader, renamed from hello.vla) all resolve through
' FindDevFile's own probe (beside the workbook, then its scripts
' folder, then scripts/polyglotta), so this can never drift onto a
' different assumption about where the corpus lives. detail comes
' back empty when all three are present; otherwise it names every
' missing file (not just the first), so one report explains the
' whole gap.
Public Function VlaCorpusFamilyOk(ByRef detail As String) As Boolean
    VLA_Provenance.VlaClosedToCells "VlaCorpusFamilyOk"
    Dim names As Variant
    names = Array("instructions.txt", "english.vla", "alonzo.vla")
    Dim missing As String
    Dim i As Long
    For i = LBound(names) To UBound(names)
        Dim p As String
        p = ""
        On Error Resume Next
        p = FindDevFile(CStr(names(i)))
        On Error GoTo 0
        If Len(p) = 0 Then missing = missing & " " & names(i)
    Next i
    detail = missing
    VlaCorpusFamilyOk = (Len(missing) = 0)
End Function

' =====================================================================
'  SEC.15: the formula sink's scan (VlaFormulaEgress, VLA_Runtime.bas),
'  purely. The proof table is every case of scripts/egress.txt with the
'  record VlaWriteEgressGolden writes for it, generated from the fixture
'  and the golden together so that the two cannot disagree: a row's
'  expected record is "REFUSED|<name>" or "WRITTEN". Then the pieces the
'  table reaches only through the whole: the empty text, the name's
'  spelling, a DDE link, and the call the emitter now writes for exactly
'  (set! (. obj formula) v), with a read of the member untouched. The
'  sink itself (VlaSetFormula) needs a cell, so it is pinned in
'  VLA_Tests_Host.bas (TestSetFormulaRefusesEgress).
' =====================================================================
Private Sub TestFormulaEgress()
    CheckEgress "webservice", "=WEBSERVICE(""https://example.com/"")", "REFUSED|WEBSERVICE"
    CheckEgress "filterxml", "=FILTERXML(A1,""//x"")", "REFUSED|FILTERXML"
    CheckEgress "hyperlink", "=HYPERLINK(""https://example.com/"",""go"")", "REFUSED|HYPERLINK"
    CheckEgress "rtd", "=RTD(""server.progid"",,""topic"")", "REFUSED|RTD"
    CheckEgress "image", "=IMAGE(""https://example.com/a.png"")", "REFUSED|IMAGE"
    CheckEgress "stockhistory", "=STOCKHISTORY(""MSFT"",""2026-01-01"")", "REFUSED|STOCKHISTORY"
    CheckEgress "call", "=CALL(""Kernel32"",""Beep"",""JJJ"",750,300)", "REFUSED|CALL"
    CheckEgress "register", "=REGISTER(""Kernel32"",""Beep"",""JJJ"")", "REFUSED|REGISTER"
    CheckEgress "register-id", "=REGISTER.ID(""Kernel32"",""Beep"",""JJJ"")", "REFUSED|REGISTER.ID"
    CheckEgress "exec", "=EXEC(""calc.exe"")", "REFUSED|EXEC"
    CheckEgress "initiate", "=INITIATE(""app"",""topic"")", "REFUSED|INITIATE"
    CheckEgress "execute", "=EXECUTE(1,""[open(""""c:\x"""")]"")", "REFUSED|EXECUTE"
    CheckEgress "poke", "=POKE(1,""item"",A1)", "REFUSED|POKE"
    CheckEgress "request", "=REQUEST(1,""item"")", "REFUSED|REQUEST"
    CheckEgress "send-mail", "=SEND.MAIL(""a@example.com"",""subject"")", "REFUSED|SEND.MAIL"
    CheckEgress "dde-function", "=DDE(""soffice"";""c:\file.ods"";""Sheet1.A1"")", "REFUSED|DDE"
    CheckEgress "dde-link", "=cmd|'/c calc'!A0", "REFUSED|DDE"
    CheckEgress "importxml", "=IMPORTXML(""https://example.com/"",""//a"")", "REFUSED|IMPORTXML"
    CheckEgress "importdata", "=IMPORTDATA(""https://example.com/a.csv"")", "REFUSED|IMPORTDATA"
    CheckEgress "importhtml", "=IMPORTHTML(""https://example.com/"",""table"",1)", "REFUSED|IMPORTHTML"
    CheckEgress "importrange", "=IMPORTRANGE(""https://docs.google.com/x"",""Sheet1!A1:B2"")", "REFUSED|IMPORTRANGE"
    CheckEgress "importfeed", "=IMPORTFEED(""https://example.com/feed"")", "REFUSED|IMPORTFEED"
    CheckEgress "googlefinance", "=GOOGLEFINANCE(""MSFT"")", "REFUSED|GOOGLEFINANCE"
    CheckEgress "googletranslate", "=GOOGLETRANSLATE(A1,""en"",""fr"")", "REFUSED|GOOGLETRANSLATE"
    CheckEgress "lower-case", "=webservice(""https://example.com/"")", "REFUSED|WEBSERVICE"
    CheckEgress "mixed-case", "=WebService(""https://example.com/"")", "REFUSED|WEBSERVICE"
    CheckEgress "file-prefix", "=_xlfn.WEBSERVICE(""https://example.com/"")", "REFUSED|WEBSERVICE"
    CheckEgress "file-prefix-xlws", "=_xlfn._xlws.WEBSERVICE(""https://example.com/"")", "REFUSED|WEBSERVICE"
    CheckEgress "space-before-the-parenthesis", "=HYPERLINK (""https://example.com/"")", "REFUSED|HYPERLINK"
    CheckEgress "nested-in-a-call", "=IF(A1>0,WEBSERVICE(""https://example.com/""),0)", "REFUSED|WEBSERVICE"
    CheckEgress "joined-to-text", "=""x""&WEBSERVICE(""https://example.com/"")", "REFUSED|WEBSERVICE"
    CheckEgress "after-implicit-intersection", "=@WEBSERVICE(""https://example.com/"")", "REFUSED|WEBSERVICE"
    CheckEgress "two-calls-the-first-named", "=HYPERLINK(""https://example.com/"")&WEBSERVICE(""https://example.com/"")", "REFUSED|HYPERLINK"
    CheckEgress "after-a-line-break", "=SUM(A1," & vbLf & "WEBSERVICE(""https://example.com/""))", "REFUSED|WEBSERVICE"
    CheckEgress "not-a-formula-but-scanned", "WEBSERVICE(""https://example.com/"")", "REFUSED|WEBSERVICE"
    CheckEgress "dde-link-after-a-quoted-name", "='Q1 Data'!A1&cmd|topic!item", "REFUSED|DDE"
    CheckEgress "name-inside-a-string", "=""WEBSERVICE(""", "WRITTEN"
    CheckEgress "name-inside-a-string-with-doubled-quotes", "=""say """"WEBSERVICE("""" now""", "WRITTEN"
    CheckEgress "unclosed-string", "=""WEBSERVICE(", "WRITTEN"
    CheckEgress "name-as-a-sheet", "='WEBSERVICE'!A1", "WRITTEN"
    CheckEgress "name-as-a-defined-name", "=WEBSERVICE+1", "WRITTEN"
    CheckEgress "name-as-a-structured-column", "=Sales[[#This Row],[WEBSERVICE(]]", "WRITTEN"
    CheckEgress "bar-inside-a-string", "=""a|b""", "WRITTEN"
    CheckEgress "bar-inside-brackets", "=Sales[[#This Row],[a|b]]", "WRITTEN"
    CheckEgress "longer-name-is-another-function", "=MYWEBSERVICE(""https://example.com/"")", "WRITTEN"
    CheckEgress "name-with-a-suffix-is-another-function", "=WEBSERVICE2(""https://example.com/"")", "WRITTEN"
    CheckEgress "name-with-a-period-is-another-function", "=WEBSERVICE.X(""https://example.com/"")", "WRITTEN"
    CheckEgress "filter-is-not-on-the-list", "=_xlfn._xlws.FILTER(A1:A2,B1:B2)", "WRITTEN"
    CheckEgress "indirect-reaches-cells-not-outside", "=INDIRECT(""A1"")", "WRITTEN"
    CheckEgress "a-newer-function-written-plain", "=IFS(A1>3,""big"",TRUE,""small"")", "WRITTEN"
    CheckEgress "plain-formula", "=SUM(A1:A2)", "WRITTEN"
    CheckEgress "plain-text", "hello", "WRITTEN"
    CheckEgress "a-name-past-ascii", "=" & ChrW$(220) & "BER(1)", "WRITTEN"
    CheckEgress "a-token-that-is-not-a-name", "=A1(1)", "WRITTEN"
    CheckEgress "line-break-before-the-parenthesis", "=HYPERLINK" & vbLf & "(""https://example.com/"")", "REFUSED|HYPERLINK"

    ' The pieces the table reaches only through the whole.
    CheckV "sec.15: an empty text is written", VLA_Runtime.VlaFormulaEgress(""), ""
    CheckV "sec.15: the name comes back in the list's upper-case spelling", _
           VLA_Runtime.VlaFormulaEgress("=register.id(1)"), "REGISTER.ID"
    CheckV "sec.15: a DDE link is named DDE", VLA_Runtime.VlaFormulaEgress("=a|b!c"), "DDE"
    CheckV "sec.15: a formula with no call and no link is written", VLA_Runtime.VlaFormulaEgress("=A1+B1"), ""

    ' The emitter writes the sink's call for exactly (set! (. obj formula) v),
    ' and nothing else for a read of the member or for any other member.
    Dim vbaOut As String
    vbaOut = TryTranspile("sec.15: the emitter writes VlaSetFormula for the formula member", _
                          "(sub t () (set! (. (range ""b3"") formula) ""=A1""))")
    If Len(vbaOut) > 0 Then
        CheckFrags "sec.15: the emitter writes VlaSetFormula for the formula member", vbaOut, _
                   Array("Call VlaSetFormula(range(""b3""), ""=A1"")")
        Report "sec.15: the emitter no longer writes Formula2 itself", _
               InStr(1, vbaOut, "Formula2", vbTextCompare) = 0, "got: " & Left$(vbaOut, 200)
    End If
    vbaOut = TryTranspile("sec.15: a read of the formula member is untouched", _
                          "(sub t () (set! x (. (range ""b3"") formula)))")
    If Len(vbaOut) > 0 Then
        CheckFrags "sec.15: a read of the formula member is untouched", vbaOut, Array("x = range(""b3"").formula")
    End If
    vbaOut = TryTranspile("sec.15: another member is written as it was", _
                          "(sub t () (set! (. (range ""b3"") value) ""=A1""))")
    If Len(vbaOut) > 0 Then
        CheckFrags "sec.15: another member is written as it was", vbaOut, Array("range(""b3"").value = ""=A1""")
    End If
End Sub

' One row of the proof table: the record ("REFUSED|<name>" or "WRITTEN")
' against EgressReportFor's report for the case, which is exactly the
' golden's section body.
Private Sub CheckEgress(ByVal caseName As String, ByVal formulaText As String, ByVal wantRecord As String)
    CheckV "sec.15: " & caseName, EgressReportFor(formulaText), Replace(wantRecord, "|", vbTab) & vbCrLf
End Sub

' =====================================================================
'  AXM.7: the formula-reference reader (VLA_Refers.bas), purely. The
'  proof table is every case of scripts/refers.txt with the reading
'  VlaWriteRefersGolden writes for it, generated from the fixture and
'  the golden together so that the two cannot disagree: a row's expected
'  records are "<kind>|<as written>|<spelled>" joined by ";", or NONE,
'  and the last argument is the formula in R1C1 relative to the cell.
'  Then the pieces the table reaches only through the whole: the sheet
'  quoting rule, the home cell's parse, a record's fields, and a name
'  and a sheet past ASCII. A pin marked "predicted" states Excel's own
'  rule as this reader has it; the live pass checks each in Excel.
' =====================================================================
Private Sub TestFormulaRefs()
    CheckRefs "cell-relative", "Model!B3", "=B1", "cell|B1|Model!B1", "=R[-2]C"
    CheckRefs "cell-absolute", "Model!B3", "=$A$1", "cell|$A$1|Model!A1", "=R1C1"
    CheckRefs "cell-row-absolute", "Model!B3", "=A$1", "cell|A$1|Model!A1", "=R1C[-1]"
    CheckRefs "cell-column-absolute", "Model!B3", "=$A1", "cell|$A1|Model!A1", "=R[-2]C1"
    CheckRefs "cell-same-row", "Model!B3", "=A3", "cell|A3|Model!A3", "=RC[-1]"
    CheckRefs "cell-itself", "Model!B3", "=B3", "cell|B3|Model!B3", "=RC"
    CheckRefs "cell-lower-case", "Model!B3", "=a1*2", "cell|a1|Model!A1", "=R[-2]C[-1]*2"
    CheckRefs "two-cells", "Model!B3", "=B1-B2", "cell|B1|Model!B1;cell|B2|Model!B2", "=R[-2]C-R[-1]C"
    CheckRefs "duplicates-kept-in-order", "Model!B3", "=A1+A1", "cell|A1|Model!A1;cell|A1|Model!A1", "=R[-2]C[-1]+R[-2]C[-1]"
    CheckRefs "range", "Model!B3", "=SUM(A1:B2)", "range|A1:B2|Model!A1:B2", "=SUM(R[-2]C[-1]:R[-1]C)"
    CheckRefs "range-mixed-marks", "Model!B3", "=SUM($A$1:B$2)", "range|$A$1:B$2|Model!A1:B2", "=SUM(R1C1:R2C)"
    CheckRefs "column", "Model!B3", "=SUM(A:A)", "column|A:A|Model!A:A", "=SUM(C[-1])"
    CheckRefs "columns", "Model!B3", "=SUM(A:C)", "column|A:C|Model!A:C", "=SUM(C[-1]:C[1])"
    CheckRefs "column-absolute", "Model!B3", "=SUM($A:$A)", "column|$A:$A|Model!A:A", "=SUM(C1)"
    CheckRefs "column-half-absolute", "Model!B3", "=SUM($A:A)", "column|$A:A|Model!A:A", "=SUM(C1:C[-1])"
    CheckRefs "row", "Model!B3", "=SUM(1:1)", "row|1:1|Model!1:1", "=SUM(R[-2])"
    CheckRefs "rows", "Model!B3", "=SUM(1:3)", "row|1:3|Model!1:3", "=SUM(R[-2]:R)"
    CheckRefs "row-absolute", "Model!B3", "=SUM($1:$1)", "row|$1:$1|Model!1:1", "=SUM(R1)"
    CheckRefs "last-cell", "Model!B3", "=XFD1048576", "cell|XFD1048576|Model!XFD1048576", "=R[1048573]C[16382]"
    CheckRefs "name-past-the-last-column", "Model!B3", "=XFE1", "name|XFE1|XFE1", "=XFE1"
    CheckRefs "name-past-the-last-row", "Model!B3", "=A1048577", "name|A1048577|A1048577", "=A1048577"
    CheckRefs "name", "Model!B3", "=Rate*A1", "name|Rate|Rate;cell|A1|Model!A1", "=Rate*R[-2]C[-1]"
    CheckRefs "name-with-underscore-and-dot", "Model!B3", "=Tax_Rate.2024", "name|Tax_Rate.2024|Tax_Rate.2024", "=Tax_Rate.2024"
    CheckRefs "name-shaped-like-r1c1", "Model!B3", "=R1C1", "name|R1C1|R1C1", "=R1C1"
    CheckRefs "name-with-letters-after-digits", "Model!B3", "=ABC123X", "name|ABC123X|ABC123X", "=ABC123X"
    CheckRefs "names-either-side-of-a-colon", "Model!B3", "=SUM(Start:Finish)", "name|Start|Start;name|Finish|Finish", "=SUM(Start:Finish)"
    CheckRefs "sheet-qualified", "Model!B3", "=Data!A1", "cell|Data!A1|Data!A1", "=Data!R[-2]C[-1]"
    CheckRefs "sheet-qualified-range", "Model!B3", "=SUM(Data!A1:B2)", "range|Data!A1:B2|Data!A1:B2", "=SUM(Data!R[-2]C[-1]:R[-1]C)"
    CheckRefs "sheet-qualified-column-and-row", "Model!B3", "=SUM(Data!A:A)+SUM(Data!1:1)", "column|Data!A:A|Data!A:A;row|Data!1:1|Data!1:1", "=SUM(Data!C[-1])+SUM(Data!R[-2])"
    CheckRefs "sheet-quoted", "Model!B3", "='Q1 Data'!A1", "cell|'Q1 Data'!A1|'Q1 Data'!A1", "='Q1 Data'!R[-2]C[-1]"
    CheckRefs "sheet-quoted-doubled-apostrophe", "Model!B3", "='It''s'!A1", "cell|'It''s'!A1|'It''s'!A1", "='It''s'!R[-2]C[-1]"
    CheckRefs "sheet-quoted-needlessly", "Model!B3", "='Data'!A1", "cell|'Data'!A1|Data!A1", "='Data'!R[-2]C[-1]"
    CheckRefs "sheet-named-like-a-cell", "Model!B3", "='A1'!B2", "cell|'A1'!B2|'A1'!B2", "='A1'!R[-1]C"
    CheckRefs "sheet-starting-with-a-digit", "Model!B3", "='2024'!A1", "cell|'2024'!A1|'2024'!A1", "='2024'!R[-2]C[-1]"
    CheckRefs "sheet-with-a-dot", "Model!B3", "=Q1.Data!A1", "cell|Q1.Data!A1|Q1.Data!A1", "=Q1.Data!R[-2]C[-1]"
    CheckRefs "sheet-scoped-name", "Model!B3", "=Model!Local", "name|Model!Local|Model!Local", "=Model!Local"
    CheckRefs "home-sheet-quoted", "'Q1 Data'!C5", "=A1+B2", "cell|A1|'Q1 Data'!A1;cell|B2|'Q1 Data'!B2", "=R[-4]C[-2]+R[-3]C[-1]"
    CheckRefs "function-spelled-like-a-cell", "Model!B3", "=LOG10(A1)", "cell|A1|Model!A1", "=LOG10(R[-2]C[-1])"
    CheckRefs "function-lower-case", "Model!B3", "=log10(a1)+atan2(1,2)", "cell|a1|Model!A1", "=log10(R[-2]C[-1])+atan2(1,2)"
    CheckRefs "true-and-false", "Model!B3", "=IF(TRUE,FALSE,A1)", "cell|A1|Model!A1", "=IF(TRUE,FALSE,R[-2]C[-1])"
    CheckRefs "true-as-a-function", "Model!B3", "=TRUE()", "NONE", "=TRUE()"
    CheckRefs "no-reference", "Model!B3", "=""hello""", "NONE", "=""hello"""
    CheckRefs "number-literals", "Model!B3", "=1.5+2E+3+.5", "NONE", "=1.5+2E+3+.5"
    CheckRefs "percent", "Model!B3", "=A1*10%", "cell|A1|Model!A1", "=R[-2]C[-1]*10%"
    CheckRefs "unary-signs", "Model!B3", "=-A1+-B1", "cell|A1|Model!A1;cell|B1|Model!B1", "=-R[-2]C[-1]+-R[-2]C"
    CheckRefs "string-spelled-like-a-cell", "Model!B3", "=""A1""&A1", "cell|A1|Model!A1", "=""A1""&R[-2]C[-1]"
    CheckRefs "string-with-doubled-quotes", "Model!B3", "=""say """"A1""""""&B1", "cell|B1|Model!B1", "=""say """"A1""""""&R[-2]C"
    CheckRefs "string-with-apostrophe-and-bang", "Model!B3", "=""Don't!""&A1", "cell|A1|Model!A1", "=""Don't!""&R[-2]C[-1]"
    CheckRefs "bang-in-a-string", "Model!B3", "=A1&""!""", "cell|A1|Model!A1", "=R[-2]C[-1]&""!"""
    CheckRefs "xlfn-prefix-as-a-file-holds-it", "Model!B3", "=_xlfn.STDEV.S(A1:A3)", "range|A1:A3|Model!A1:A3", "=_xlfn.STDEV.S(R[-2]C[-1]:RC[-1])"
    CheckRefs "xlfn-single-as-a-file-holds-it", "Model!B3", "=_xlfn.SINGLE(A1:A3)", "range|A1:A3|Model!A1:A3", "=_xlfn.SINGLE(R[-2]C[-1]:RC[-1])"
    CheckRefs "implicit-intersection", "Model!B3", "=@A1:A3", "range|A1:A3|Model!A1:A3", "=@R[-2]C[-1]:RC[-1]"
    CheckRefs "let-binders-read-as-names", "Model!B3", "=LET(x,A1,x*2)", "name|x|x;cell|A1|Model!A1;name|x|x", "=LET(x,R[-2]C[-1],x*2)"
    CheckRefs "structured-column", "Model!B3", "=SUM(Sales[Amount])", "structured|Sales[Amount]|Sales[Amount]", "=SUM(Sales[Amount])"
    CheckRefs "structured-this-row-long-form", "Model!B3", "=Sales[[#This Row],[Amount]]", "structured|Sales[[#This Row],[Amount]]|Sales[[#This Row],[Amount]]", "=Sales[[#This Row],[Amount]]"
    CheckRefs "structured-this-row-short-form", "Model!B3", "=Sales[@Amount]", "structured|Sales[@Amount]|Sales[@Amount]", "=Sales[@Amount]"
    CheckRefs "structured-bare-this-row", "Model!B3", "=[@Amount]*2", "structured|[@Amount]|[@Amount]", "=[@Amount]*2"
    CheckRefs "structured-bare-column", "Model!B3", "=SUM([Amount])", "structured|[Amount]|[Amount]", "=SUM([Amount])"
    CheckRefs "structured-headers-and-totals", "Model!B3", "=Sales[[#Headers],[Amount]]&Sales[[#Totals],[Amount]]", "structured|Sales[[#Headers],[Amount]]|Sales[[#Headers],[Amount]];structured|Sales[[#Totals],[Amount]]|Sales[[#Totals],[Amount]]", "=Sales[[#Headers],[Amount]]&Sales[[#Totals],[Amount]]"
    CheckRefs "structured-all", "Model!B3", "=ROWS(Sales[#All])", "structured|Sales[#All]|Sales[#All]", "=ROWS(Sales[#All])"
    CheckRefs "structured-column-span", "Model!B3", "=SUM(Sales[[Amount]:[Cost]])", "structured|Sales[[Amount]:[Cost]]|Sales[[Amount]:[Cost]]", "=SUM(Sales[[Amount]:[Cost]])"
    CheckRefs "structured-with-a-cell-shaped-column", "Model!B3", "=Sales[[#This Row],[A1]]+A1", "structured|Sales[[#This Row],[A1]]|Sales[[#This Row],[A1]];cell|A1|Model!A1", "=Sales[[#This Row],[A1]]+R[-2]C[-1]"
    CheckRefs "external-as-a-file-holds-it", "Model!B3", "=[1]Sheet1!A1", "external|[1]Sheet1!A1|[1]Sheet1!A1", "=[1]Sheet1!R[-2]C[-1]"
    CheckRefs "external-as-the-formula-bar-shows-it", "Model!B3", "=[Book.xlsx]Sheet1!A1", "external|[Book.xlsx]Sheet1!A1|[Book.xlsx]Sheet1!A1", "=[Book.xlsx]Sheet1!R[-2]C[-1]"
    CheckRefs "external-quoted", "Model!B3", "='[Book.xlsx]Q1 Data'!A1", "external|'[Book.xlsx]Q1 Data'!A1|'[Book.xlsx]Q1 Data'!A1", "='[Book.xlsx]Q1 Data'!R[-2]C[-1]"
    CheckRefs "external-closed-book-with-path", "Model!B3", "='C:\Models\[Book.xlsx]Sheet1'!$A$1", "external|'C:\Models\[Book.xlsx]Sheet1'!$A$1|'C:\Models\[Book.xlsx]Sheet1'!$A$1", "='C:\Models\[Book.xlsx]Sheet1'!R1C1"
    CheckRefs "external-name-as-a-file-holds-it", "Model!B3", "=[1]!Rate", "external|[1]!Rate|[1]!Rate", "=[1]!Rate"
    CheckRefs "external-name-as-the-formula-bar-shows-it", "Model!B3", "=Book.xlsx!Rate", "name|Book.xlsx!Rate|Book.xlsx!Rate", "=Book.xlsx!Rate"
    CheckRefs "three-d-span", "Model!B3", "=SUM(Jan:Dec!A1)", "3d|Jan:Dec!A1|Jan:Dec!A1", "=SUM(Jan:Dec!R[-2]C[-1])"
    CheckRefs "three-d-span-quoted", "Model!B3", "=SUM('Q1 Data:Q4 Data'!A1)", "3d|'Q1 Data:Q4 Data'!A1|'Q1 Data:Q4 Data'!A1", "=SUM('Q1 Data:Q4 Data'!R[-2]C[-1])"
    CheckRefs "spill", "Model!B3", "=A1#", "spill|A1#|Model!A1#", "=R[-2]C[-1]#"
    CheckRefs "spill-qualified", "Model!B3", "=SUM(Data!A1#)", "spill|Data!A1#|Data!A1#", "=SUM(Data!R[-2]C[-1]#)"
    CheckRefs "spill-of-a-name", "Model!B3", "=Rate#", "spill|Rate#|Rate#", "=Rate#"
    CheckRefs "indirect", "Model!B3", "=INDIRECT(""B1"")", "unreadable|INDIRECT|(unreadable ""INDIRECT"")", "=INDIRECT(""B1"")"
    CheckRefs "indirect-of-a-cell", "Model!B3", "=INDIRECT(A1)", "unreadable|INDIRECT|(unreadable ""INDIRECT"");cell|A1|Model!A1", "=INDIRECT(R[-2]C[-1])"
    CheckRefs "indirect-lower-case-behind-at", "Model!B3", "=@indirect(""B1"")", "unreadable|indirect|(unreadable ""INDIRECT"")", "=@indirect(""B1"")"
    CheckRefs "two-indirects-two-records", "Model!B3", "=INDIRECT(""A1"")+INDIRECT(""A2"")", "unreadable|INDIRECT|(unreadable ""INDIRECT"");unreadable|INDIRECT|(unreadable ""INDIRECT"")", "=INDIRECT(""A1"")+INDIRECT(""A2"")"
    CheckRefs "offset", "Model!B3", "=SUM(OFFSET(A1,1,0,2,1))", "unreadable|OFFSET|(unreadable ""OFFSET"");cell|A1|Model!A1", "=SUM(OFFSET(R[-2]C[-1],1,0,2,1))"
    CheckRefs "broken-bare", "Model!B3", "=#REF!+A1", "broken|#REF!|Model!#REF!;cell|A1|Model!A1", "=#REF!+R[-2]C[-1]"
    CheckRefs "broken-qualified", "Model!B3", "=Data!#REF!", "broken|Data!#REF!|Data!#REF!", "=Data!#REF!"
    CheckRefs "broken-deleted-sheet", "Model!B3", "=#REF!A1", "broken|#REF!A1|#REF!A1", "=#REF!R[-2]C[-1]"
    CheckRefs "other-error-literals", "Model!B3", "=IF(A1=#N/A,#VALUE!,#DIV/0!)", "cell|A1|Model!A1", "=IF(R[-2]C[-1]=#N/A,#VALUE!,#DIV/0!)"
    CheckRefs "space-operator", "Model!B3", "=SUM(A1:B2 B1:C3)", "range|A1:B2|Model!A1:B2;range|B1:C3|Model!B1:C3", "=SUM(R[-2]C[-1]:R[-1]C R[-2]C:RC[1])"
    CheckRefs "comma-union", "Model!B3", "=SUM((A1,B1))", "cell|A1|Model!A1;cell|B1|Model!B1", "=SUM((R[-2]C[-1],R[-2]C))"
    CheckRefs "range-across-two-qualifiers-is-two-references", "Model!B3", "=Data!A1:Data!B2", "cell|Data!A1|Data!A1;cell|Data!B2|Data!B2", "=Data!R[-2]C[-1]:Data!R[-1]C"

    ' Past ASCII: a letter of another alphabet is a name's, or a sheet's.
    CheckRefs "name-past-ascii", "Model!B3", "=Umsatz_" & ChrW$(214) & "*2", _
              "name|Umsatz_" & ChrW$(214) & "|Umsatz_" & ChrW$(214), "=Umsatz_" & ChrW$(214) & "*2"
    CheckRefs "sheet-past-ascii-unquoted (predicted)", "Model!B3", "=" & ChrW$(220) & "bersicht!A1", _
              "cell|" & ChrW$(220) & "bersicht!A1|" & ChrW$(220) & "bersicht!A1", "=" & ChrW$(220) & "bersicht!R[-2]C[-1]"

    ' The sheet quoting rule, as a reference spells a sheet.
    CheckV "axm.7: a plain sheet name is not quoted", VLA_Refers.RefersQuoteSheet("Data"), "Data"
    CheckV "axm.7: a space quotes a sheet name", VLA_Refers.RefersQuoteSheet("Q1 Data"), "'Q1 Data'"
    CheckV "axm.7: an apostrophe is doubled inside the quotes", VLA_Refers.RefersQuoteSheet("It's"), "'It''s'"
    CheckV "axm.7: a cell-shaped sheet name is quoted", VLA_Refers.RefersQuoteSheet("A1"), "'A1'"
    CheckV "axm.7: a sheet name starting with a digit is quoted", VLA_Refers.RefersQuoteSheet("2024"), "'2024'"
    CheckV "axm.7: a dot does not quote a sheet name (checked live 2026-10-04)", VLA_Refers.RefersQuoteSheet("Q1.Data"), "Q1.Data"
    CheckV "axm.7: an R1C1-shaped sheet name is quoted (checked live 2026-10-04)", VLA_Refers.RefersQuoteSheet("R1C1"), "'R1C1'"
    CheckV "axm.7: an underscore does not quote", VLA_Refers.RefersQuoteSheet("Tax_Rate"), "Tax_Rate"
    CheckV "axm.7: a letter past ASCII does not quote (predicted)", VLA_Refers.RefersQuoteSheet("Umsatz" & ChrW$(214)), "Umsatz" & ChrW$(214)

    ' The home cell, read with the same scan.
    Dim sh As String, rw As Long, cl As Long
    Report "axm.7: the home cell Model!B3 parses", VLA_Refers.RefersParseHome("Model!B3", sh, rw, cl), "refused"
    CheckV "axm.7: Model!B3 is sheet Model, row 3, column 2", sh & "|" & rw & "|" & cl, "Model|3|2"
    Report "axm.7: a quoted home sheet parses", VLA_Refers.RefersParseHome("'Q1 Data'!C5", sh, rw, cl), "refused"
    CheckV "axm.7: 'Q1 Data'!C5 is sheet Q1 Data, row 5, column 3", sh & "|" & rw & "|" & cl, "Q1 Data|5|3"
    Report "axm.7: a home cell without its sheet is refused", Not VLA_Refers.RefersParseHome("B3", sh, rw, cl), "accepted"
    Report "axm.7: a home that is a column is refused", Not VLA_Refers.RefersParseHome("Model!A:A", sh, rw, cl), "accepted"
    Report "axm.7: a home followed by more text is refused", Not VLA_Refers.RefersParseHome("Model!B3+1", sh, rw, cl), "accepted"

    ' A record's fields: kind, shape, sheet, book, part, numbers, marks, position.
    CheckV "axm.7: the record of a quoted, mixed range", RefsDescribe("='Q1 Data'!$A$1:B2"), _
           "1: [range shape=range sheet=Q1 Data book= part=$A$1:B2 1,1,2,2 abs=TTFF at 2+17 part@12]"
    CheckV "axm.7: the record of an external cell carries its book and sheet", RefsDescribe("='[Book.xlsx]Q1 Data'!A1"), _
           "1: [external shape=cell sheet=Q1 Data book=Book.xlsx part=A1 1,1,0,0 abs=FFFF at 2+23 part@23]"
    CheckV "axm.7: the record of #REF!A1 keeps the cell's numbers", RefsDescribe("=#REF!A1"), _
           "1: [broken shape=cell sheet= book= part=A1 1,1,0,0 abs=FFFF at 2+7 part@7]"
    CheckV "axm.7: the record of a spill", RefsDescribe("=A1#"), _
           "1: [spill shape=cell sheet= book= part=A1# 1,1,0,0 abs=FFFF at 2+3 part@2]"
    CheckV "axm.7: the records of INDIRECT(A1), in formula order", RefsDescribe("=INDIRECT(A1)"), _
           "2: [unreadable shape= sheet= book= part=INDIRECT 0,0,0,0 abs=FFFF at 2+8 part@2] [cell shape=cell sheet= book= part=A1 1,1,0,0 abs=FFFF at 11+2 part@11]"

    ' The scan itself.
    Dim refs() As FormulaRef
    Report "axm.7: a text without = reads the same two cells", VLA_Refers.RefersScan("A1+B1", refs) = 2, "count differs"
    Report "axm.7: a formula with no reference counts none", VLA_Refers.RefersScan("=1+1", refs) = 0, "count differs"
End Sub

' One row of the proof table: the records joined by ";" with "|" between
' fields (or NONE), and the R1C1 text, against RefersReportFor's whole
' report for the case, which is exactly the golden's section body.
Private Sub CheckRefs(ByVal caseName As String, ByVal homeText As String, ByVal formulaText As String, _
                      ByVal wantRows As String, ByVal wantR1C1 As String)
    Dim want As String, n As Long
    want = Replace(Replace(wantRows, "|", vbTab), ";", vbCrLf) & vbCrLf & "R1C1" & vbTab & wantR1C1 & vbCrLf
    CheckV "axm.7: " & caseName, RefersReportFor(homeText & vbLf & formulaText, n), want
End Sub

' Every field of every record a scan finds, on one line.
Private Function RefsDescribe(ByVal formulaText As String) As String
    Dim refs() As FormulaRef
    Dim cnt As Long, i As Long
    Dim s As String
    cnt = VLA_Refers.RefersScan(formulaText, refs)
    s = CStr(cnt) & ":"
    For i = 1 To cnt
        s = s & " [" & refs(i).Kind & " shape=" & refs(i).PartShape & " sheet=" & refs(i).SheetName & _
            " book=" & refs(i).Book & " part=" & refs(i).Part & " " & refs(i).Row1 & "," & refs(i).Col1 & "," & _
            refs(i).Row2 & "," & refs(i).Col2 & " abs=" & RefsMark(refs(i).RowAbs1) & RefsMark(refs(i).ColAbs1) & _
            RefsMark(refs(i).RowAbs2) & RefsMark(refs(i).ColAbs2) & " at " & refs(i).Pos & "+" & refs(i).Span & _
            " part@" & refs(i).PartPos & "]"
    Next i
    RefsDescribe = s
End Function

Private Function RefsMark(ByVal b As Boolean) As String
    If b Then RefsMark = "T" Else RefsMark = "F"
End Function

' S1.1: resolve a dev corpus file by probing the known layouts -
' beside the workbook, then in its scripts subfolder, then in
' scripts/polyglotta (the non-English dialect files' own home, so the
' corpus can grow to ten or twenty languages without scripts/ itself
' getting crowded) - taking the first hit. A miss refuses loudly,
' naming every probed location and the explicit-path escape hatch
' (error voice: say what was tried, teach the way out). One resolver,
' so the corpus files cannot drift onto different assumptions.
Public Function FindDevFile(ByVal fileName As String) As String
    VLA_Provenance.VlaClosedToCells "FindDevFile"
    Dim sep As String
    sep = Application.PathSeparator
    Dim c1 As String, c2 As String, c3 As String
    c1 = ThisWorkbook.Path & sep & fileName
    c2 = ThisWorkbook.Path & sep & "scripts" & sep & fileName
    c3 = ThisWorkbook.Path & sep & "scripts" & sep & "polyglotta" & sep & fileName
    If Len(Dir$(c1)) > 0 Then
        FindDevFile = c1
    ElseIf Len(Dir$(c2)) > 0 Then
        FindDevFile = c2
    ElseIf Len(Dir$(c3)) > 0 Then
        FindDevFile = c3
    Else
        Err.Raise 53, "VLA_Tests", fileName & " not found - I looked beside the workbook (" & _
                  c1 & "), in its scripts folder (" & c2 & "), and in scripts/polyglotta (" & c3 & _
                  "); pass the full path to VlaWriteGoldens if it lives elsewhere"
    End If
End Function

' <program folder>\<base>_golden<ext> - instructions.txt -> instructions_golden.vla
Private Function GoldenPathFor(ByVal programPath As String, ByVal ext As String) As String
    Dim sep As String
    sep = Application.PathSeparator
    Dim i As Long
    i = InStrRev(programPath, sep)
    Dim folder As String, base As String
    folder = Left$(programPath, i)           ' keeps the separator; "" if none
    base = Mid$(programPath, i + 1)
    Dim d As Long
    d = InStrRev(base, ".")
    If d > 0 Then base = Left$(base, d - 1)
    GoldenPathFor = folder & base & "_golden" & ext
End Function

' Rule-12 duplicate of VLA_English's private VocabReadFile (modules
' stay self-contained): utf-8 via ADODB.Stream with an ANSI binary
' fallback, so the golden translation reads the program byte-for-byte
' the way a Run's file import would.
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

' Plain-text writer for the goldens. Print # writes CRLF line endings
' and appends one trailing break - both deterministic, which is all a
' diff baseline asks; the corpus and everything generated from it is
' plain ASCII.
' TER-6: utf8:=True for the .vla golden, through VLA_Loader's UTF-8
' writer - byte-identical while the corpus is ASCII, and right the day it
' is not. The .vba golden and interpreter_golden.txt keep Print #.
Private Sub WriteTextFile(ByVal filePath As String, ByVal text As String, _
                          Optional ByVal utf8 As Boolean = False)
    If utf8 Then
        Dim b() As Byte, n As Long
        n = VLA_Loader.VlaUtf8Encode(text & vbCrLf, b)
        VLA_Loader.VlaWriteFileBytes filePath, b, n
        Exit Sub
    End If
    Dim f As Integer
    f = FreeFile
    Open filePath For Output As #f
    Print #f, text
    Close #f
End Sub

' ---------------------------------------------------------------------
'  S1 pins: the property the goldens rely on - translation and
'  transpilation are DETERMINISTIC, so a golden diff is always a
'  behavior diff, never noise. (The golden files themselves are
'  proven by git diff in the verification loop, which the self-test
'  cannot reach; these pins prove the property that makes that proof
'  sound.)
' ---------------------------------------------------------------------
Private Sub TestGoldens()
    EnglishResetGrammar
    Dim prog As String
    prog = "Create a number called total." & vbCrLf & _
           "Repeat 3 times:" & vbCrLf & _
           "  Increase total by counter." & vbCrLf & vbCrLf & _
           "Log total."
    Dim a As String, b As String
    a = EnglishToVla(prog)
    b = EnglishToVla(prog)
    Report "golden: translation is deterministic", a = b And Len(a) > 0, _
           "two translations of one program differ"
    Dim va As String, vbOut As String
    va = VlaTranspile(a)
    vbOut = VlaTranspile(b)
    Report "golden: transpilation is deterministic", va = vbOut And Len(va) > 0, _
           "two transpiles of one translation differ"

    ' S3.1 regression: the pin above caught heap-dependent PHANTOM map
    ' tags - template-copied lists were keyless in the ObjPtr map, so
    ' one born at a dead tagged form's address read the dead form's
    ' line. Template statements must be deliberately, EXPLICITLY
    ' untagged: present in the output, never wearing a tag.
    Dim tv As String
    tv = VlaTranspile("(sub t () (inc! x))")
    Report "map: template statements are deliberately untagged", _
           InStr(1, tv, "x = (x + 1)", vbTextCompare) > 0 And _
           InStr(1, tv, "x = (x + 1) ' vla:", vbTextCompare) = 0, _
           Left$(Norm(tv), 200)
End Sub

' ---------------------------------------------------------------------
'  LISTOPS-PROVENANCE: (gen-row label stmt...), a zero-runtime emitter
'  annotation, same shape as at-line but a DIFFERENT provenance - which
'  row of a GENERATOR's own source table a macro's body came from, not
'  which line of the calling program. Deliberately does NOT touch
'  TagLine/FormLine/ObjPtr at all (label is ordinary DATA copied by
'  Substitute like any other literal) - the previous pin's own
'  regression (template statements deliberately untagged) must hold
'  completely unchanged when gen-row is never used; these pins prove
'  the tag DOES appear when it is, and restores cleanly afterward.
' ---------------------------------------------------------------------
Private Sub TestGenRow()
    Dim tv As String

    tv = VlaTranspile("(sub t () (gen-row ""37"" (set! x 1)))")
    Report "gen-row: a wrapped statement's emitted comment carries vla-row", _
           InStr(1, tv, "vla-row:37", vbTextCompare) > 0, Left$(Norm(tv), 200)

    ' The wrapper's own dynamic extent ends where it says it does - a
    ' sibling statement AFTER the wrapper is an ordinary, directly-
    ' parsed statement (a real source line, unlike a macro's own
    ' Substitute-copied body), so it keeps its NORMAL vla:N tag - it
    ' just must not ALSO pick up vla-row. Exactly one "vla-row" in the
    ' whole output, not two, proves both that the sibling didn't
    ' inherit it AND that the wrapper's own line was never additionally
    ' tagged (at-line's own "tagging the wrapper would inject a
    ' duplicate" note applies here identically).
    tv = VlaTranspile("(sub t () (gen-row ""37"" (set! x 1)) (set! y 2))")
    Dim rowCount As Long
    rowCount = (Len(tv) - Len(Replace(tv, "vla-row", ""))) \ Len("vla-row")
    Report "gen-row: its own extent ends where it says - a later sibling keeps its normal tag but no row-tag, and there is no duplicate", _
           rowCount = 1 And InStr(1, tv, "y = 2", vbTextCompare) > 0, Left$(Norm(tv), 250)
End Sub

' ---------------------------------------------------------------------
'  LISTOPS-BUDGET: verify, don't assume, that the engine fails LOUDLY
'  under realistic LISTOPS-scale expansion volume rather than silently
'  handing back a partial, truncated-but-plausible-looking rule set.
'  LISTOPS itself doesn't exist yet (no car/cdr to walk a table with),
'  but the actual risk doesn't need it to exist: a table-walker written
'  the natural recursive way (each step consumes one row, calls itself
'  on the rest) is a CHAIN of macro re-expansions at one position -
'  exactly what ExpandMacros's own `depth` counts, already, today, with
'  ordinary substitution-only defmacro. Built here with a VBA loop
'  (never hand-typed), not because LISTOPS is being simulated, but
'  because the depth-guard's OWN behavior at scale is what needs
'  proving, independent of how the chain gets generated.
'
'  Finding, stated so it isn't rediscovered by surprise later: the
'  guard (`ExpandMacros`'s own `depth > 200`) DOES fail loudly, never
'  silently - the good half of the news. The other half: 200 sequential
'  steps is not a large number for a real spreadsheet table (a 250-row
'  pricing sheet is entirely ordinary), so a naive recursive LISTOPS
'  table-walker would hit this ceiling on a table smaller than "large"
'  by any normal measure. Two options for whoever scopes LISTOPS, not
'  decided here: raise the constant, or steer LISTOPS's own walking
'  convention away from one long recursive chain. Either way, the
'  failure mode today is the safe one (loud, not silent) - this pin is
'  the proof, not a fix.
'
'  TABLESPEC-SCALE / TABLESPECSCALE.0: the fix, eventually - neither of
'  the two options above turned out to be it. Raising the constant was
'  tried (LISTOPS.0) and disproven live (native stack, not the soft
'  guard, was the real ceiling). Steering the walking convention away
'  from a chain (TABLESPEC's own first cut) didn't help either, once
'  traced: ANY self-recursive macro walk pays the identical per-row
'  ExpandMacros `depth` cost regardless of accumulator shape, because
'  the cost comes from chained re-expansion, not from what shape the
'  result takes. The actual fix was hand-trampolining `ExpandMacros`'s
'  own head-resolution chain (VLA.bas) - VBA has no built-in tail-call
'  optimization, but the chain was always a tail call in substance - so
'  it no longer costs a VBA stack frame per row at all. The 250-deep case
'  below now expands cleanly instead of failing; a new 2000-deep case
'  and a new 5500-deep (past the trampoline's own new, purely-logical
'  5000 cap) case were added alongside it.
' ---------------------------------------------------------------------
Private Sub TestListopsBudget()
    Dim i As Long, chainLen As Long

    ' A legitimate, finite chain safely under the guard expands
    ' COMPLETELY - the fixpoint is reached, nothing silently stops
    ' partway and hands back a plausible-looking but incomplete result.
    chainLen = 150
    Dim src150 As String
    src150 = ""
    For i = 0 To chainLen - 1
        src150 = src150 & "(defmacro (step" & i & ") (step" & (i + 1) & "))" & vbCrLf
    Next
    src150 = src150 & "(defmacro (step" & chainLen & ") (debug-print ""done""))" & vbCrLf
    src150 = src150 & "(sub t () (step0))"
    Dim vba150 As String
    On Error Resume Next
    Err.Clear
    vba150 = VlaTranspile(src150)
    Dim n150 As Long, d150 As String
    n150 = Err.Number
    d150 = Err.Description
    On Error GoTo 0
    ' G0 gotcha: On Error GoTo 0 itself resets Err.Number to 0 - Err.Number
    ' must be captured to a local (n150) BEFORE it executes, the same
    ' discipline Err.Description already gets everywhere else in this
    ' suite, never read live after the fact.
    Report "listops-budget: a 150-deep legitimate macro chain expands completely, not truncated", _
           n150 = 0 And InStr(1, vba150, "done", vbTextCompare) > 0, _
           "err: " & d150 & " / vba: " & Left$(vba150, 200)

    ' The stepper's own budget counters (mExpandBudget/mExpandFired,
    ' LISTOPS-BUDGET's own literal namesakes) stay correct at scale too -
    ' asking for step 100 of the 150-chain (chainLen is still 150 here,
    ' read before the next block reassigns it) returns exactly the
    ' state after 100 applications (parked on step100, not one off in
    ' either direction, and nowhere near the fixpoint's own "done").
    Dim expectTotal As Long
    expectTotal = chainLen + 1
    Dim total As Long, step100 As String
    step100 = VlaExpandStepText(src150, 100, total)
    Report "listops-budget: the stepper's own count stays correct across a large chain", _
           total = expectTotal And _
           InStr(1, step100, "step100", vbTextCompare) > 0 And _
           InStr(1, step100, "step101", vbTextCompare) = 0 And _
           InStr(1, step100, "done", vbTextCompare) = 0, _
           "total: " & total & " (expected " & expectTotal & ") / step100: " & Left$(step100, 150)

    ' TABLESPEC-SCALE / TABLESPECSCALE.0: this used to be "a 250-deep
    ' chain fails LOUDLY" - the whole reason LISTOPS-BUDGET's depth-chain
    ' problem stayed open. Trampolining ExpandMacros's own head-chain
    ' (VLA.bas) uncoupled chain length from native VBA stack usage
    ' entirely, so 250 - "a 250-row pricing sheet is entirely ordinary,"
    ' this item's own original illustrative case - now EXPANDS CLEANLY
    ' instead of failing. Renamed from src250/n250/etc. to reflect what
    ' it now proves.
    ' TABLESPEC-SCALE / TABLESPECSCALE.0: built via a pre-sized array +
    ' Join, not `src250 = src250 & ...` in the loop - naive string
    ' concatenation reallocates and copies the WHOLE result on every
    ' append (VLA.bas's own SbAdd comment: "invisible at 100... dominant
    ' at 5,000"), and this file has no SbAdd of its own (Private,
    ' invisible cross-module) - found live, Excel visibly hanging on
    ' this test's own 2000/5500-row siblings, not caught by tracing.
    chainLen = 250
    Dim parts250() As String
    ReDim parts250(0 To chainLen - 1)
    For i = 0 To chainLen - 1
        parts250(i) = "(defmacro (rung" & i & ") (rung" & (i + 1) & "))"
    Next
    Dim src250 As String
    src250 = Join(parts250, vbCrLf) & vbCrLf & _
             "(defmacro (rung" & chainLen & ") (debug-print ""done""))" & vbCrLf & _
             "(sub t () (rung0))"
    Dim vba250 As String
    On Error Resume Next
    Err.Clear
    vba250 = VlaTranspile(src250)
    Dim n250 As Long, d250 As String
    n250 = Err.Number
    d250 = Err.Description
    On Error GoTo 0
    Report "listops-budget: a 250-deep chain now expands completely - TABLESPEC-SCALE's own motivating case, no longer failing", _
           n250 = 0 And InStr(1, vba250, "done", vbTextCompare) > 0, _
           "err: " & d250 & " / vba: " & Left$(vba250, 200)

    ' TABLESPEC-SCALE / TABLESPECSCALE.0: 2000/5500-deep chains - the
    ' former genuinely large (20x the "250-row pricing sheet" case), the
    ' latter past the trampoline's OWN new ceiling (chainLen > 5000,
    ' ExpandMacros, VLA.bas), a purely logical guard now rather than a
    ' stack-safety one, still proven to fire loudly. Gated on
    ' mRunScaleTests, same reasoning as TestListopsDepthSafety/
    ' TestTablespecDepthSafety's own gated cases: `GetMacro` (VLA.bas)
    ' looks up `mMacros` by key on every chain step, and a chain this
    ' long resolving through a growing macro table is the same cost
    ' family flagged by the roadmap's own P-DICT ("registry lookups off
    ' Collection error-traps") - noticeably slow at 2000, confirmed live,
    ' not the O(1)-per-step cost this test's own header comment assumed
    ' when only the cdr-based tests were gated. Worth a P-DICT/P-PROF
    ' note for whoever picks that up; not something to fix here.
    If mRunScaleTests Then
        VLA_DevRig.VlaProfileScale True   ' P-PRELUDE: the scale leg
        chainLen = 2000
        Dim parts2000() As String
        ReDim parts2000(0 To chainLen - 1)
        For i = 0 To chainLen - 1
            parts2000(i) = "(defmacro (link" & i & ") (link" & (i + 1) & "))"
        Next
        Dim src2000 As String
        src2000 = Join(parts2000, vbCrLf) & vbCrLf & _
                  "(defmacro (link" & chainLen & ") (debug-print ""done""))" & vbCrLf & _
                  "(sub t () (link0))"
        Dim vba2000 As String
        On Error Resume Next
        Err.Clear
        vba2000 = VlaTranspile(src2000)
        Dim n2000 As Long, d2000 As String
        n2000 = Err.Number
        d2000 = Err.Description
        On Error GoTo 0
        Report "listops-budget: a 2000-deep chain expands completely - realistic table scale, well past the old native-stack ceiling", _
               n2000 = 0 And InStr(1, vba2000, "done", vbTextCompare) > 0, _
               "err: " & d2000 & " / vba: " & Left$(vba2000, 200)

        chainLen = 5500
        Dim parts5500() As String
        ReDim parts5500(0 To chainLen - 1)
        For i = 0 To chainLen - 1
            parts5500(i) = "(defmacro (far" & i & ") (far" & (i + 1) & "))"
        Next
        Dim src5500 As String
        src5500 = Join(parts5500, vbCrLf) & vbCrLf & _
                  "(defmacro (far" & chainLen & ") (debug-print ""done""))" & vbCrLf & _
                  "(sub t () (far0))"
        Dim vba5500 As String
        On Error Resume Next
        Err.Clear
        vba5500 = VlaTranspile(src5500)
        Dim n5500 As Long, d5500 As String
        n5500 = Err.Number
        d5500 = Err.Description
        On Error GoTo 0
        Report "listops-budget: a 5500-deep chain - past the trampoline's own 5000 cap - fails loudly, never a silent partial expansion", _
               n5500 <> 0 And Len(vba5500) = 0 And InStr(1, d5500, "5000", vbTextCompare) > 0, _
               "err: " & d5500 & " / vba: " & Left$(vba5500, 200)
        VLA_DevRig.VlaProfileScale False
    End If

    ' Volume alone - many INDEPENDENT (never chained) macro calls, the
    ' shape (begin call1 call2 ... callN) splicing already produces
    ' today - carries no depth risk at all, at any N: depth only grows
    ' through CHAINED re-expansion at one position, never across
    ' independent siblings. The realistic wide-table shape is entirely
    ' safe regardless of row count; only the naive-recursive shape
    ' above needs the ceiling raised.
    Dim wideSrc As String, wi As Long
    wideSrc = "(defmacro (leaf n) (debug-print n))" & vbCrLf & "(sub w ()" & vbCrLf
    For wi = 1 To 1000
        wideSrc = wideSrc & "(leaf " & wi & ")" & vbCrLf
    Next
    wideSrc = wideSrc & ")"
    Dim wideVba As String
    On Error Resume Next
    Err.Clear
    wideVba = VlaTranspile(wideSrc)
    Dim nWide As Long, dWide As String
    nWide = Err.Number
    dWide = Err.Description
    On Error GoTo 0
    Report "listops-budget: 1000 independent (non-chained) macro calls carry no depth risk at all", _
           nWide = 0 And InStr(1, wideVba, "Debug.Print 1000", vbTextCompare) > 0, _
           "err: " & dWide & " / len: " & Len(wideVba)
End Sub

' ---------------------------------------------------------------------
'  LISTOPS-CONFLUENCE: prove ExpandMacros's walk produces the same
'  result regardless of sibling-expansion order for recursive-over-
'  recursive expansion specifically - nothing before LISTOPS forced
'  two arbitrary recursive expansions to interact, so this property
'  was never exercised.
'
'  Closed the same way LISTOPS-PURITY was - by reading, backed here by
'  a concrete test, not asserted from the read alone. The structural
'  argument: `ExpandMacros`'s own `depth` is `ByVal` (no cross-call
'  mutation - VBA value semantics, not a convention); `mMacros` is
'  fully populated in pass 1, before any expansion begins, and never
'  written again during the walk (`VlaTranspile`/`VlaExpandText`'s own
'  two-pass shape - collect every defmacro, THEN expand body forms);
'  and `Substitute` (re-read for this pass) touches ONLY its own four
'  parameters plus pure helpers - no module-level state at all, not
'  `mExpandFired`, not `mAtLine`, nothing. A macro's own expansion
'  result is therefore a pure function of its own template and the
'  arguments explicitly bound to it - there is no channel through
'  which one sibling's expansion could observably affect another's,
'  regardless of which one a walk touches first. Order is already
'  fixed today (VBA Collections iterate in insertion order, no
'  randomization possible) - the test below cannot literally vary
'  order, so it proves the CONSEQUENCE order-independence predicts
'  instead: two unrelated, independently-recursive macro chains,
'  brought together as siblings by a third macro, both resolve to
'  their own correct fixpoint with no cross-contamination, in either
'  argument order.
' ---------------------------------------------------------------------
Private Sub TestListopsConfluence()
    Dim i As Long, chainLen As Long
    chainLen = 50

    ' Two INDEPENDENT recursive chains (never calling each other),
    ' brought together as siblings by one combining macro - the actual
    ' new shape LISTOPS-CONFLUENCE names: two arbitrary recursive
    ' expansions interacting, not just coexisting in one file.
    Dim chains As String
    chains = "(defmacro (combine-two a b) (begin (debug-print a) (debug-print b)))" & vbCrLf
    For i = 0 To chainLen - 2
        chains = chains & "(defmacro (stepC" & i & ") (stepC" & (i + 1) & "))" & vbCrLf
        chains = chains & "(defmacro (stepD" & i & ") (stepD" & (i + 1) & "))" & vbCrLf
    Next
    chains = chains & "(defmacro (stepC" & (chainLen - 1) & ") ""TAGC"")" & vbCrLf
    chains = chains & "(defmacro (stepD" & (chainLen - 1) & ") ""TAGD"")" & vbCrLf

    Dim vbaFwd As String, nFwd As Long, dFwd As String
    On Error Resume Next
    Err.Clear
    vbaFwd = VlaTranspile(chains & "(sub t () (combine-two (stepC0) (stepD0)))")
    nFwd = Err.Number
    dFwd = Err.Description
    On Error GoTo 0
    Report "listops-confluence: two independent 50-deep sibling chains both resolve correctly, in order", _
           nFwd = 0 And InStr(1, vbaFwd, "TAGC", vbTextCompare) > 0 And _
           InStr(1, vbaFwd, "TAGD", vbTextCompare) > InStr(1, vbaFwd, "TAGC", vbTextCompare), _
           "err: " & dFwd & " / vba: " & Left$(vbaFwd, 200)

    ' The same two chains, arguments swapped at the call site - proves
    ' the result tracks the CALL's own argument order, not some
    ' incidental artifact of which chain happened to be defined first
    ' in the source text.
    Dim vbaRev As String, nRev As Long, dRev As String
    On Error Resume Next
    Err.Clear
    vbaRev = VlaTranspile(chains & "(sub t () (combine-two (stepD0) (stepC0)))")
    nRev = Err.Number
    dRev = Err.Description
    On Error GoTo 0
    Report "listops-confluence: swapping the sibling call order swaps the output order, cleanly", _
           nRev = 0 And InStr(1, vbaRev, "TAGD", vbTextCompare) > 0 And _
           InStr(1, vbaRev, "TAGC", vbTextCompare) > InStr(1, vbaRev, "TAGD", vbTextCompare), _
           "err: " & dRev & " / vba: " & Left$(vbaRev, 200)

    ' Recursive-INTO-recursive, not just recursive-BESIDE-recursive: a
    ' value threaded through one recursive macro FAMILY that hands off,
    ' mid-chain, into a SECOND independent recursive family, arrives at
    ' the far terminal uncorrupted - proving argument bindings stay
    ' isolated across a nested recursive handoff, not just across
    ' sibling recursions.
    Dim halfLen As Long
    halfLen = 25
    Dim nestedSrc As String
    nestedSrc = ""
    For i = 0 To halfLen - 2
        nestedSrc = nestedSrc & "(defmacro (stepA" & i & " tag) (stepA" & (i + 1) & " tag))" & vbCrLf
    Next
    nestedSrc = nestedSrc & "(defmacro (stepA" & (halfLen - 1) & " tag) (stepB0 tag))" & vbCrLf   ' the handoff
    For i = 0 To halfLen - 2
        nestedSrc = nestedSrc & "(defmacro (stepB" & i & " tag) (stepB" & (i + 1) & " tag))" & vbCrLf
    Next
    nestedSrc = nestedSrc & "(defmacro (stepB" & (halfLen - 1) & " tag) (debug-print tag))" & vbCrLf
    nestedSrc = nestedSrc & "(sub t () (stepA0 ""PAYLOAD""))"

    Dim vbaNested As String, nNested As Long, dNested As String
    On Error Resume Next
    Err.Clear
    vbaNested = VlaTranspile(nestedSrc)
    nNested = Err.Number
    dNested = Err.Description
    On Error GoTo 0
    Report "listops-confluence: a value threaded through a nested two-family recursive handoff arrives uncorrupted", _
           nNested = 0 And InStr(1, vbaNested, "PAYLOAD", vbTextCompare) > 0, _
           "err: " & dNested & " / vba: " & Left$(vbaNested, 200)
End Sub

' ---------------------------------------------------------------------
'  QUASIQUOTE: the full bundle - (quasiquote ...), (unquote ...),
'  (unquote-splicing ...), (symbol ...). Every assertion here mirrors
'  a live-verified Immediate Window check from the scoping/build
'  session (VlaExpandStep), now pinned as a permanent regression.
'  Grouped in build order: symbol (both call sites), the four reserved
'  names, quasiquote/unquote's core shielding behavior, then every
'  guard rail (nesting, wrong-context, wrong-arity, non-list splice
'  operand) that exists specifically to fail loud instead of silently
'  misbehaving - each one is a distinct code path, not a duplicate.
' ---------------------------------------------------------------------
Private Sub TestQuasiquote()
    Dim t As String
    Dim fired As Long

    ' --- symbol: standalone (ExpandMacros) and inside a template
    '     (Substitute) - the one primitive of the four recognized
    '     generally, since it needs no ambient bindings environment.
    t = VlaExpandText("(symbol ""make-"" ""bold"")", True, fired)
    CheckFrags "quasiquote: symbol fuses standalone", t, Array("make-bold")

    t = VlaExpandText("(symbol ""bold"")", True, fired)
    CheckFrags "quasiquote: symbol single-argument is legal (string-literal coercion, not a no-op error)", t, Array("bold")

    CheckExpandErr "quasiquote: symbol refuses zero arguments", _
        "(symbol)", "symbol expects at least 1 argument, got 0"

    t = VlaExpandText("(defmacro (make-getter suffix) (function (symbol ""get-"" suffix) () String (return ""hi""))) (make-getter widget)", True, fired)
    CheckFrags "quasiquote: symbol fuses inside a macro template - closes METAVOCAB's stated limit", t, _
               Array("(function get-widget () String (return ""hi""))")

    ' --- reserved names: none of the four can be shadowed as a macro
    '     name - each would be permanently unreachable if defined.
    CheckExpandErr "quasiquote: 'symbol' refused as a macro name", _
        "(defmacro (symbol x) x)", "'symbol' is the identifier-fusion primitive and cannot be a macro name"
    CheckExpandErr "quasiquote: 'quasiquote' refused as a macro name", _
        "(defmacro (quasiquote x) x)", "'quasiquote' is the template-shielding form and cannot be a macro name"
    CheckExpandErr "quasiquote: 'unquote' refused as a macro name", _
        "(defmacro (unquote x) x)", "'unquote' is the quasiquote escape form and cannot be a macro name"
    CheckExpandErr "quasiquote: 'unquote-splicing' refused as a macro name", _
        "(defmacro (unquote-splicing x) x)", "'unquote-splicing' is the quasiquote splice form and cannot be a macro name"

    ' --- core behavior: quasiquote shields, unquote punches through -
    '     the same param name in both roles in one template, so a
    '     regression in either direction (shield leaks, or unquote
    '     stays shielded) shows up as the wrong output, not a crash.
    t = VlaExpandText("(defmacro (demo x) (quasiquote (x (unquote x)))) (demo hello)", True, fired)
    CheckFrags "quasiquote: shields a literal symbol while unquote punches through it, same name both roles", t, _
               Array("(x hello)")

    ' unquote-splicing generalizes the existing bare-restName splice
    ' beyond the implicit case, explicit inside a shield.
    t = VlaExpandText("(defmacro (demo & rest) (quasiquote (literal (unquote-splicing rest) end))) (demo a b c)", True, fired)
    CheckFrags "quasiquote: unquote-splicing splices a rest param explicitly inside a shield", t, _
               Array("(literal a b c end)")

    ' Ordinary (non-quasiquoted) template substitution is untouched -
    ' the backward-compatibility guarantee inQuasi's False default
    ' exists for, pinned directly rather than just asserted.
    t = VlaExpandText("(defmacro (make-adder n) (begin (dim total Long) (set! total (+ total n)))) (make-adder 5)", True, fired)
    CheckFrags "quasiquote: ordinary template substitution is unaffected by inQuasi's existence", t, _
               Array("(set! total (+ total 5))")

    ' --- guard rails: every one fails loud, never silently, by design.
    CheckExpandErr "quasiquote: nested quasiquote refused (data-structure mismatch, not a stack risk)", _
        "(defmacro (demo x) (quasiquote (a (quasiquote (unquote x))))) (demo hello)", _
        "nested quasiquote is not supported"

    CheckExpandErr "quasiquote: unquote with no enclosing macro at all (ExpandMacros's own guard)", _
        "(unquote x)", "'unquote' only has meaning inside a defmacro's own template"

    CheckExpandErr "quasiquote: unquote inside a macro that never opens a quasiquote (Substitute's own guard)", _
        "(defmacro (demo x) (unquote x)) (demo hello)", "unquote used outside quasiquote"

    CheckExpandErr "quasiquote: unquote-splicing inside a macro that never opens a quasiquote", _
        "(defmacro (demo x) (unquote-splicing x)) (demo hello)", "unquote-splicing used outside quasiquote"

    CheckExpandErr "quasiquote: unquote-splicing used as a bare value, not a list element", _
        "(defmacro (demo x) (quasiquote (unquote-splicing x))) (demo hello)", _
        "unquote-splicing must appear as a list element, not as a value"

    CheckExpandErr "quasiquote: unquote-splicing operand that doesn't resolve to a list", _
        "(defmacro (demo x) (quasiquote (a (unquote-splicing x) b))) (demo hello)", _
        "unquote-splicing: operand did not resolve to a list"

    CheckExpandErr "quasiquote: wrong arity refused explicitly", _
        "(defmacro (demo x) (quasiquote a b)) (demo hello)", _
        "quasiquote expects exactly 1 argument, got 2"

    CheckExpandErr "quasiquote: unquote wrong arity refused explicitly", _
        "(defmacro (demo x) (quasiquote (unquote x y))) (demo hello)", _
        "unquote expects exactly 1 argument, got 2"

    CheckExpandErr "quasiquote: unquote-splicing wrong arity refused explicitly", _
        "(defmacro (demo x) (quasiquote (a (unquote-splicing x y) b))) (demo hello)", _
        "unquote-splicing expects exactly 1 argument, got 2"
End Sub

' ---------------------------------------------------------------------
'  LISTOPS.0: the complete expand-time data bundle - car/cdr/cddr/cons/
'  list/null?/eq?/equal?/quote-if. Reopens L-TIER3's declined
'  "procedural macros" question, owner-gated the same way QUASIQUOTE's
'  bundle was, in two rounds: first the general L-TIER3 reading (a
'  recursive expand-time walker over quoted data), then the 9th
'  primitive (quote-if) specifically, once no expand-time conditional
'  anywhere in the codebase turned out to make the named 8-primitive
'  bundle alone insufficient for genuine termination. Grouped in build
'  order: each eager primitive standalone (including the quote-
'  unwrapping LISTOPS-PURITY's own data boundary requires), reserved
'  names, a bound-template-parameter case, the quasiquote-shielding
'  interaction (decided differently from `symbol` - see EvalListopsPrim's
'  own header comment), then the acceptance test - a self-terminating
'  recursive walker composing all nine, proving TABLESPEC's own
'  predicted shape actually works, not just that the primitives exist
'  in isolation.
' ---------------------------------------------------------------------
Private Sub TestListops()
    Dim t As String
    Dim fired As Long

    ' --- car/cdr/cddr: standalone, unwrapping (quote ...) to the
    '     literal data underneath - the data boundary LISTOPS-PURITY
    '     names, not something Substitute does for ordinary templates.
    t = VlaExpandText("(car (quote (1 2 3)))", True, fired)
    CheckFrags "listops: car returns the first element, unwrapping quote", t, Array("1")

    t = VlaExpandText("(cdr (quote (1 2 3)))", True, fired)
    CheckFrags "listops: cdr returns a new list of the remaining elements", t, Array("(2 3)")

    t = VlaExpandText("(cddr (quote (1 2 3 4)))", True, fired)
    CheckFrags "listops: cddr skips two elements", t, Array("(3 4)")

    CheckExpandErr "listops: car refuses an empty list", _
        "(car (quote ()))", "car: expected a non-empty list"

    CheckExpandErr "listops: cdr refuses an empty list", _
        "(cdr (quote ()))", "cdr: expected a list of at least 1 element(s), got 0"

    CheckExpandErr "listops: cddr refuses a 1-element list", _
        "(cddr (quote (1)))", "cddr: expected a list of at least 2 element(s), got 1"

    CheckExpandErr "listops: car refuses a non-list argument", _
        "(car 5)", "car: expected a list, got '5'"

    CheckExpandErr "listops: car refuses the wrong arity", _
        "(car (quote (1 2)) (quote (3 4)))", "car expects exactly 1 argument, got 2"

    ' --- cons/list: build NEW lists, unwrapping quote on every argument.
    t = VlaExpandText("(cons 1 (quote (2 3)))", True, fired)
    CheckFrags "listops: cons prepends an item to a list", t, Array("(1 2 3)")

    CheckExpandErr "listops: cons refuses a non-list second argument", _
        "(cons 1 2)", "cons: second argument must be a list, got '2'"

    t = VlaExpandText("(list 1 2 3)", True, fired)
    CheckFrags "listops: list builds a list from N arguments", t, Array("(1 2 3)")

    t = VlaExpandText("(list)", True, fired)
    CheckFrags "listops: list with zero arguments builds the empty list", t, Array("()")

    ' --- null?/eq?/equal?: return the SYMBOL true/false, never a raw
    '     VBA Boolean - see EvalListopsPrim's own header comment in
    '     VLA.bas for why a raw Boolean would be unsafe here.
    t = VlaExpandText("(null? (quote ()))", True, fired)
    CheckFrags "listops: null? is true for the empty list", t, Array("true")

    t = VlaExpandText("(null? (quote (1)))", True, fired)
    CheckFrags "listops: null? is false for a non-empty list", t, Array("false")

    t = VlaExpandText("(null? 5)", True, fired)
    CheckFrags "listops: null? is false for a non-list atom, never an error", t, Array("false")

    t = VlaExpandText("(eq? (quote a) (quote a))", True, fired)
    CheckFrags "listops: eq? is true for two equal symbols", t, Array("true")

    t = VlaExpandText("(eq? (quote a) (quote b))", True, fired)
    CheckFrags "listops: eq? is false for two different symbols", t, Array("false")

    CheckExpandErr "listops: eq? refuses a list operand (use equal? instead)", _
        "(eq? (quote (1)) (quote (1)))", "eq?: expected an atom, got a list"

    t = VlaExpandText("(equal? (quote (1 2 (3 4))) (quote (1 2 (3 4))))", True, fired)
    CheckFrags "listops: equal? is true for deeply-equal structures", t, Array("true")

    t = VlaExpandText("(equal? (quote (1 2 (3 4))) (quote (1 2 (3 5))))", True, fired)
    CheckFrags "listops: equal? is false when a nested element differs", t, Array("false")

    ' --- quote-if: the one special form - only the SELECTED branch is
    '     ever resolved, proven by an untaken branch that would raise
    '     if it were ever touched.
    t = VlaExpandText("(quote-if (null? (quote ())) (debug-print ""base"") (car (quote ())))", True, fired)
    CheckFrags "listops: quote-if never resolves the untaken branch (would raise if it did)", t, Array("base")

    t = VlaExpandText("(quote-if (null? (quote (1))) (car (quote ())) (debug-print ""recurse""))", True, fired)
    CheckFrags "listops: quote-if resolves the taken branch when the test is false", t, Array("recurse")

    CheckExpandErr "listops: quote-if refuses a non-true/false test", _
        "(quote-if 5 (debug-print ""a"") (debug-print ""b""))", "quote-if: test must resolve to true or false"

    CheckExpandErr "listops: quote-if refuses the wrong arity", _
        "(quote-if (null? (quote ())) (debug-print ""a""))", "quote-if expects exactly 3 arguments"

    ' --- reserved names: none of the nine can be shadowed as a macro
    '     name - each would be permanently unreachable if defined.
    CheckExpandErr "listops: 'car' refused as a macro name", _
        "(defmacro (car x) x)", "'car' is the list-head primitive and cannot be a macro name"
    CheckExpandErr "listops: 'cdr' refused as a macro name", _
        "(defmacro (cdr x) x)", "'cdr' is the list-tail primitive and cannot be a macro name"
    CheckExpandErr "listops: 'cddr' refused as a macro name", _
        "(defmacro (cddr x) x)", "'cddr' is the list-tail primitive and cannot be a macro name"
    CheckExpandErr "listops: 'cons' refused as a macro name", _
        "(defmacro (cons x) x)", "'cons' is the list-construction primitive and cannot be a macro name"
    CheckExpandErr "listops: 'list' refused as a macro name", _
        "(defmacro (list x) x)", "'list' is the list-construction primitive and cannot be a macro name"
    CheckExpandErr "listops: 'null?' refused as a macro name", _
        "(defmacro (null? x) x)", "'null?' is the empty-list primitive and cannot be a macro name"
    CheckExpandErr "listops: 'eq?' refused as a macro name", _
        "(defmacro (eq? x) x)", "'eq?' is the atom-comparison primitive and cannot be a macro name"
    CheckExpandErr "listops: 'equal?' refused as a macro name", _
        "(defmacro (equal? x) x)", "'equal?' is the structural-comparison primitive and cannot be a macro name"
    CheckExpandErr "listops: 'quote-if' refused as a macro name", _
        "(defmacro (quote-if x) x)", "'quote-if' is the expand-time conditional and cannot be a macro name"

    ' --- inside a defmacro template, using the enclosing macro's own
    '     bindings/restName/restItems - the same machinery car/cdr/cons
    '     resolve their own arguments through, no new evaluation model.
    t = VlaExpandText("(defmacro (first-of xs) (car xs)) (first-of (quote (7 8 9)))", True, fired)
    CheckFrags "listops: car resolves a bound template parameter, not just a literal", t, Array("7")

    ' --- quasiquote interaction: an explicit unquote is the real,
    '     intended way to combine LISTOPS with quasiquote - computing a
    '     primitive's value INSIDE the shield, not leaving the bare form
    '     for later (see VLA.bas's own LISTOPS.0 header comment for why
    '     a shielded-but-never-unquoted call was always a dead end
    '     either way, not something this pass needs to make bulletproof).
    t = VlaExpandText("(defmacro (demo xs) (quasiquote (unquote (car xs)))) (demo (quote (1 2 3)))", True, fired)
    CheckFrags "listops: an explicit unquote inside a shield evaluates car normally", t, Array("1")

    ' --- TABLESPEC-shaped acceptance test: a self-terminating recursive
    '     macro walking a 5-element quoted list via quote-if/null?/car/
    '     cdr, emitting one statement per row - proof the bundle
    '     composes the way the roadmap's own TABLESPEC entry predicts,
    '     not a TABLESPEC ship. Base case is bare (begin), NOT
    '     (quote (begin)) - quote-if's branches are CODE (resolved by
    '     plain Substitute), not data, and EmitStmt's own "quote is an
    '     expression, not a statement" refusal would fire if a quoted
    '     form ever reached statement position here.
    Dim walker As String
    walker = "(defmacro (walk-rows lst) " & _
             "(quote-if (null? lst) " & _
             "(begin) " & _
             "(begin (debug-print (car lst)) (walk-rows (cdr lst)))))"
    Dim vbaWalk As String, nWalk As Long, dWalk As String
    On Error Resume Next
    Err.Clear
    vbaWalk = VlaTranspile(walker & vbCrLf & "(sub t () (walk-rows (quote (10 20 30 40 50))))")
    nWalk = Err.Number
    dWalk = Err.Description
    On Error GoTo 0
    Report "listops: a self-terminating recursive walker emits one statement per row, in order", _
           nWalk = 0 And _
           InStr(1, vbaWalk, "Debug.Print 10", vbTextCompare) > 0 And _
           InStr(1, vbaWalk, "Debug.Print 50", vbTextCompare) > InStr(1, vbaWalk, "Debug.Print 10", vbTextCompare), _
           "err: " & dWalk & " / vba: " & Left$(vbaWalk, 300)
End Sub

' ---------------------------------------------------------------------
'  LISTOPS-EXPAND: the seven expand-time arithmetic/comparison
'  primitives (+expand/=expand/<>expand/>expand/<expand/>=expand/
'  <=expand) - constant folding over LITERAL numeric operands only,
'  scoped and adjudicated in BETA_REARVIEW.md before a line of this was
'  written (see VLA_CORE_VERSION's own LISTOPSEXPAND.0 comment,
'  VLA.bas). Non-numeric-operand cases prove the strict gate (guardrail
'  2) rather than a silent coercion; the "not a canonical literal"
'  cases prove IsNumericLiteralText's own scope, not VBA's IsNumeric,
'  is what decides - the locale-invariance guarantee itself needs
'  Application.International actually switched to observe directly,
'  which a single-locale CI run cannot do (stated honestly in the
'  roadmap entry, not silently skipped here).
' ---------------------------------------------------------------------
Private Sub TestListopsExpand()
    Dim t As String
    Dim fired As Long

    ' --- +expand: folds two literal numbers to a new literal number.
    t = VlaExpandText("(+expand 2 3)", True, fired)
    CheckFrags "listops-expand: +expand folds two literals", t, Array("5")

    t = VlaExpandText("(+expand -2 3)", True, fired)
    CheckFrags "listops-expand: +expand accepts a negative literal", t, Array("1")

    t = VlaExpandText("(+expand 2.5 1.5)", True, fired)
    CheckFrags "listops-expand: +expand folds fractional literals", t, Array("4")

    ' --- the six comparisons: return the SYMBOL true/false, same
    '     convention null?/eq?/equal? already use.
    t = VlaExpandText("(=expand 5 5)", True, fired)
    CheckFrags "listops-expand: =expand is true for equal numbers", t, Array("true")

    t = VlaExpandText("(=expand 5 6)", True, fired)
    CheckFrags "listops-expand: =expand is false for unequal numbers", t, Array("false")

    t = VlaExpandText("(<>expand 5 6)", True, fired)
    CheckFrags "listops-expand: <>expand is true for unequal numbers", t, Array("true")

    t = VlaExpandText("(>expand 5 3)", True, fired)
    CheckFrags "listops-expand: >expand is true when the first is greater", t, Array("true")

    t = VlaExpandText("(>expand 3 5)", True, fired)
    CheckFrags "listops-expand: >expand is false when the first is not greater", t, Array("false")

    t = VlaExpandText("(<expand 3 5)", True, fired)
    CheckFrags "listops-expand: <expand is true when the first is smaller", t, Array("true")

    t = VlaExpandText("(>=expand 5 5)", True, fired)
    CheckFrags "listops-expand: >=expand is true on equality", t, Array("true")

    t = VlaExpandText("(<=expand 5 5)", True, fired)
    CheckFrags "listops-expand: <=expand is true on equality", t, Array("true")

    ' --- strict, not heuristic: a non-numeric operand raises, never
    '     coerces (guardrail 2, BETA_REARVIEW.md's own LISTOPS-EXPAND
    '     entry) - same discipline eq?'s atom-only requirement holds.
    CheckExpandErr "listops-expand: +expand refuses a non-numeric operand", _
        "(+expand 2 (quote x))", "+expand: expected a number, got 'x'"

    CheckExpandErr "listops-expand: >expand refuses a list operand", _
        "(>expand (quote (1)) 2)", ">expand: expected a number, got a list"

    ' --- IsNumericLiteralText's own strict scope - no thousands
    '     separator, no exponent notation - deliberately NOT VBA's own
    '     IsNumeric, which would accept locale-specific variants of
    '     these and break "same source text, same result everywhere".
    CheckExpandErr "listops-expand: +expand refuses a thousands separator", _
        "(+expand (quote 1,000) 1)", "+expand: expected a number, got '1,000'"

    ' --- arity: exactly 2 arguments, same convention every LISTOPS
    '     primitive already holds.
    CheckExpandErr "listops-expand: +expand refuses the wrong arity", _
        "(+expand 2)", "+expand expects exactly 2 arguments, got 1"

    ' --- reserved names: none of the seven can be shadowed as a macro
    '     name, same treatment the original nine already get.
    CheckExpandErr "listops-expand: '+expand' refused as a macro name", _
        "(defmacro (+expand x) x)", "'+expand' is the expand-time addition primitive and cannot be a macro name"
    CheckExpandErr "listops-expand: '>expand' refused as a macro name", _
        "(defmacro (>expand x) x)", "'>expand' is the expand-time comparison primitive and cannot be a macro name"

    ' --- standalone AND nested, same dual-site treatment LISTOPS.0's
    '     own nine already get - proof the two new recognition-site
    '     Select Case additions (ExpandMacros/Substitute, VLA.bas) both
    '     actually fired, not just one of them.
    t = VlaExpandText("(quote-if (>expand 5 3) (debug-print ""yes"") (debug-print ""no""))", True, fired)
    CheckFrags "listops-expand: >expand composes as quote-if's own test, standalone", t, Array("yes")

    t = VlaExpandText("(defmacro (bigger x) (quote-if (>expand x 10) (quote yes) (quote no))) (bigger 20)", True, fired)
    CheckFrags "listops-expand: >expand resolves a bound template parameter, nested inside a macro", t, Array("yes")
End Sub

' ---------------------------------------------------------------------
'  VLA.3: the expand-time object model - ten primitives in the LISTOPS
'  family, each a pure fold over literals in the source (LISTOPS-PURITY's
'  wall), each recognized alone and inside a macro's template, each
'  refusing by name, each reserved as a macro name. scripts/expand.txt
'  holds these cases and the seventeen's, and vla-lang is held to its
'  golden; these pins keep the reference's own suite honest with no file.
' ---------------------------------------------------------------------
Private Sub TestListopsObjectModel()
    ' --- arithmetic: -expand and *expand as +expand; quotient-expand and
    '     mod-expand Excel's QUOTIENT and MOD over whole numbers.
    CheckV "object-model: -expand subtracts", ExpandTrimmed("(-expand 5 2)"), "3"
    CheckV "object-model: -expand goes below zero", ExpandTrimmed("(-expand 2 5)"), "-3"
    CheckV "object-model: -expand keeps a fraction", ExpandTrimmed("(-expand 2.5 1)"), "1.5"
    CheckV "object-model: *expand multiplies", ExpandTrimmed("(*expand 6 7)"), "42"
    CheckV "object-model: *expand of a fraction", ExpandTrimmed("(*expand 1.5 2)"), "3"
    CheckV "object-model: quotient-expand truncates", ExpandTrimmed("(quotient-expand 7 2)"), "3"
    CheckV "object-model: quotient-expand truncates toward zero, as QUOTIENT", ExpandTrimmed("(quotient-expand -7 2)"), "-3"
    CheckV "object-model: mod-expand is the remainder", ExpandTrimmed("(mod-expand 7 3)"), "1"
    CheckV "object-model: mod-expand takes the divisor's sign, as MOD", ExpandTrimmed("(mod-expand -7 2)"), "1"
    CheckV "object-model: mod-expand of a negative divisor", ExpandTrimmed("(mod-expand 7 -2)"), "-1"
    CheckExpandErr "object-model: quotient-expand refuses a fraction", _
        "(quotient-expand 7.5 2)", "quotient-expand: expected a whole number, got '7.5'"
    CheckExpandErr "object-model: mod-expand refuses a zero divisor", _
        "(mod-expand 7 0)", "mod-expand: cannot divide by zero"
    CheckExpandErr "object-model: -expand takes two arguments", _
        "(-expand 1)", "-expand expects exactly 2 arguments, got 1"
    CheckExpandErr "object-model: *expand refuses a string", _
        "(*expand 2 ""3"")", "*expand: expected a number, got '""3'"

    ' --- text: &expand joins atoms into a string; characters-expand
    '     splits a text into one-character strings.
    CheckV "object-model: &expand joins into a string", ExpandTrimmed("(&expand ""A"" 1)"), """A1"""
    CheckV "object-model: &expand of a symbol is a string", ExpandTrimmed("(&expand x)"), """x"""
    CheckV "object-model: &expand writes a formula's text", _
        ExpandTrimmed("(&expand ""=SUM("" (address-expand 1 2) "":"" (address-expand 9 2) "")"")"), """=SUM(B1:B9)"""
    CheckExpandErr "object-model: &expand needs something to join", _
        "(&expand)", "&expand expects at least 1 argument, got 0"
    CheckExpandErr "object-model: &expand refuses a list, counting it", _
        "(&expand ""a"" (quote (b)))", "&expand: argument 2 is a list"
    CheckV "object-model: characters-expand splits a text", ExpandTrimmed("(characters-expand ""ab#"")"), "(""a"" ""b"" ""#"")"
    CheckV "object-model: characters-expand of the empty text", ExpandTrimmed("(characters-expand """")"), "()"
    CheckV "object-model: characters-expand's items are a list's items", _
        ExpandTrimmed("(car (cdr (characters-expand ""xyz"")))"), """y"""
    Dim pair As String
    pair = ChrW$(&HD83D) & ChrW$(&HDE00)
    CheckV "object-model: characters-expand keeps a surrogate pair whole", _
        ExpandTrimmed("(car (cdr (characters-expand ""a" & pair & "b"")))"), """" & pair & """"
    CheckV "object-model: characters-expand counts a surrogate pair once", _
        ExpandTrimmed("(null? (cdr (cdr (cdr (characters-expand ""a" & pair & "b"")))))"), "true"
    CheckExpandErr "object-model: characters-expand refuses a list", _
        "(characters-expand (quote (a)))", "characters-expand: argument 1 is a list"
    CheckExpandErr "object-model: characters-expand takes one argument", _
        "(characters-expand ""a"" ""b"")", "characters-expand expects exactly 1 argument(s), got 2"

    ' --- addresses: a row and a column written as an address and read
    '     back by one grammar, within Excel's bounds.
    CheckV "object-model: address-expand writes B3", ExpandTrimmed("(address-expand 3 2)"), """B3"""
    CheckV "object-model: address-expand reaches XFD", ExpandTrimmed("(address-expand 1 16384)"), """XFD1"""
    CheckV "object-model: address-expand reaches the last row", ExpandTrimmed("(address-expand 1048576 27)"), """AA1048576"""
    CheckExpandErr "object-model: address-expand refuses row 0", _
        "(address-expand 0 1)", "address-expand: a row is a whole number from 1 to 1048576, got '0'"
    CheckExpandErr "object-model: address-expand refuses a column past XFD", _
        "(address-expand 1 16385)", "address-expand: a column is a whole number from 1 to 16384, got '16385'"
    CheckExpandErr "object-model: address-expand refuses a fractional row", _
        "(address-expand 1.5 1)", "a row is a whole number from 1 to 1048576, got '1.5'"
    CheckV "object-model: row-expand reads a row", ExpandTrimmed("(row-expand ""B3"")"), "3"
    CheckV "object-model: column-expand reads past the $ marks", ExpandTrimmed("(column-expand ""$AA$10"")"), "27"
    CheckV "object-model: column-expand reads either case", ExpandTrimmed("(column-expand ""xfd1"")"), "16384"
    CheckV "object-model: column-expand reads a column's letters alone", ExpandTrimmed("(column-expand ""AA"")"), "27"
    CheckExpandErr "object-model: row-expand refuses letters alone", _
        "(row-expand ""AA"")", "row-expand: expected an address such as B3, got 'AA'"
    CheckExpandErr "object-model: row-expand refuses a sheet's name", _
        "(row-expand ""Sheet1!B3"")", "got 'Sheet1!B3'"
    CheckExpandErr "object-model: column-expand refuses a range", _
        "(column-expand ""B3:C4"")", "got 'B3:C4'"
    CheckExpandErr "object-model: row-expand refuses row 0", _
        "(row-expand ""B0"")", "got 'B0'"
    CheckV "object-model: column-letters-expand writes AB", ExpandTrimmed("(column-letters-expand 28)"), """AB"""
    CheckExpandErr "object-model: column-letters-expand refuses column 0", _
        "(column-letters-expand 0)", "column-letters-expand: a column is a whole number from 1 to 16384, got '0'"

    ' --- inside a macro's template, the other recognition site.
    CheckV "object-model: a macro offsets an address it was given", _
        ExpandTrimmed("(defmacro (below a) (address-expand (+expand (row-expand a) 1) (column-expand a))) (below ""C7"")"), """C8"""
    Dim t As String
    t = ExpandTrimmed("(defmacro (picture r txt) (picture-from r 1 (characters-expand txt))) " & _
        "(defmacro (picture-from r c m) (quote-if (null? m) (begin) (begin " & _
        "(quote-if (eq? (car m) ""#"") (cell ""S"" (address-expand r c) 1) (begin)) " & _
        "(picture-from r (+expand c 1) (cdr m))))) (picture 2 "".#.#"")")
    CheckFrags "object-model: a picture macro writes a cell for each mark", t, Array("""B2""", """D2""")
    Report "object-model: a picture macro writes no cell for a dot", _
        InStr(1, t, """A2""", vbBinaryCompare) = 0 And InStr(1, t, """C2""", vbBinaryCompare) = 0, t

    ' --- reserved: none of the ten can be a macro's name.
    CheckExpandErr "object-model: '-expand' refused as a macro name", _
        "(defmacro (-expand x) x)", "'-expand' is the expand-time subtraction primitive and cannot be a macro name"
    CheckExpandErr "object-model: 'address-expand' refused as a macro name", _
        "(defmacro (address-expand x) x)", "'address-expand' is the expand-time address primitive and cannot be a macro name"
    CheckExpandErr "object-model: 'characters-expand' refused as a macro name", _
        "(defmacro (characters-expand x) x)", "'characters-expand' is the expand-time text-splitting primitive and cannot be a macro name"
End Sub

' ---------------------------------------------------------------------
'  VLA.5: the loop at expand time, (each (name list) form ...) and
'  (each-index (index name list start) form ...), and assoc-expand. A
'  loop standing alone is one begin of its results, as a list's element
'  its results are spliced in, and where a value is read they are a list;
'  each refusal is by name. scripts/expand.txt holds these cases' whole
'  records and vla-lang is held to its golden; these pins say what each
'  one means, with no file.
' ---------------------------------------------------------------------
Private Sub TestEachForms()
    ' --- each: a template once for each element.
    CheckV "each: a loop standing alone is one begin of its rows", _
        ExpandTrimmed("(each (x (quote (a b))) (f x))"), "(begin (f a) (f b))"
    CheckV "each: its rows expand, a macro among them firing", _
        ExpandTrimmed("(each (x (quote (a b))) (when x (f)))"), "(begin (if a (then (f))) (if b (then (f))))"
    CheckV "each: a loop that is a macro's template is one begin", _
        ExpandTrimmed("(defmacro (cells sheet & entries) (each (entry entries) (cell sheet (car entry) (car (cdr entry))))) " & _
            "(cells ""S"" (""A1"" 1) (""B1"" 2))"), "(begin (cell ""S"" ""A1"" 1) (cell ""S"" ""B1"" 2))"
    CheckV "each: the empty list writes nothing", _
        ExpandTrimmed("(each (x (quote ())) (f x))"), "(begin)"
    CheckV "each: several forms an element, in order", _
        ExpandTrimmed("(each (x (quote (a b))) (f x) (g x))"), "(begin (f a) (g a) (f b) (g b))"
    CheckV "each: a template's loop of atoms keeps every one", _
        ExpandTrimmed("(defmacro (seq & xs) (each (x xs) x)) (seq 1 2 3)"), "(begin 1 2 3)"

    ' --- each-index: a count beside the name, from the start its binding names.
    CheckV "each-index: counts from 0", _
        ExpandTrimmed("(each-index (i x (quote (a b c)) 0) (f i x))"), "(begin (f 0 a) (f 1 b) (f 2 c))"
    CheckV "each-index: counts from 1", _
        ExpandTrimmed("(each-index (i x (quote (a b)) 1) (f i x))"), "(begin (f 1 a) (f 2 b))"
    CheckV "each-index: counts from a row an address gives", _
        ExpandTrimmed("(each-index (row x (quote (a b)) (row-expand ""C7"")) (f row x))"), "(begin (f 7 a) (f 8 b))"
    CheckV "each-index: counts from below zero", _
        ExpandTrimmed("(each-index (i x (quote (a b)) -1) (f i))"), "(begin (f -1) (f 0))"

    ' --- spliced where a loop is a list's element, outside a template and in one.
    CheckV "each: as an element its results are spliced", _
        ExpandTrimmed("(+ (each (c (quote (A1 B1 C1))) c))"), "(+ A1 B1 C1)"
    CheckV "each: spliced inside a template too", _
        ExpandTrimmed("(defmacro (total & cells) (+ (each (c cells) c))) (total A1 B1)"), "(+ A1 B1)"
    CheckV "each: a sum inside formula-expand", _
        ExpandTrimmed("(formula-expand (+ (each (c (quote (A1 B1))) c)))"), """=A1+B1"""
    CheckV "each: a loop inside a loop gives one flat run", _
        ExpandTrimmed("(each (r (quote ((a b) (c)))) (each (x r) (f x)))"), "(begin (f a) (f b) (f c))"

    ' --- where a value is read, the list of its results.
    CheckV "each: a primitive takes the list of its results", _
        ExpandTrimmed("(car (cdr (each (x (quote (a b c))) (f x))))"), "(f b)"
    CheckV "each: a loop walks another's results", _
        ExpandTrimmed("(each (y (each (x (quote (a b))) (f x))) (g y))"), "(begin (g (f a)) (g (f b)))"
    CheckV "each: unquote-splicing splices its results", _
        ExpandTrimmed("(defmacro (m & xs) (quasiquote (f (unquote-splicing (each (x xs) (g x)))))) (m a b)"), "(f (g a) (g b))"
    CheckV "each: shielded it is data, and walked where it lands", _
        ExpandTrimmed("(defmacro (m) (quasiquote (each (x (quote (a b))) x))) (m)"), "(begin a b)"

    ' --- the loop's refusals, each by name.
    CheckExpandErr "each: a binding and no form refused", _
        "(each (x (quote (a))))", "each: write (each (name list) form ...)"
    CheckExpandErr "each: a binding not written as a list refused", _
        "(each x (quote (a)) (f x))", "each: write (each (name list) form ...)"
    CheckExpandErr "each: a name that is a text refused", _
        "(each (""x"" (quote (a))) (f))", "each: write (each (name list) form ...)"
    CheckExpandErr "each-index: a binding of three refused", _
        "(each-index (i x (quote (a))) (f x))", "each-index: write (each-index (index name list start) form ...)"
    CheckExpandErr "each: an expand-time name refused as a loop's name", _
        "(each (car (quote (a))) (f car))", "each 'car': 'car' is the list-head primitive and cannot be a name each binds"
    CheckExpandErr "each: the macro's parameter refused as a loop's name", _
        "(defmacro (m xs) (each (xs xs) (f xs))) (m (quote (a)))", "each: 'xs' is already a name in this template"
    CheckExpandErr "each: the rest parameter refused as a loop's name", _
        "(defmacro (m & xs) (each (xs xs) (f xs))) (m a)", "each: 'xs' is already a name in this template"
    CheckExpandErr "each: an enclosing loop's name refused", _
        "(each (x (quote ((a)))) (each (x x) (f x)))", "each: 'x' is already a name in this template"
    CheckExpandErr "each-index: its two names alike refused", _
        "(each-index (x x (quote (a)) 0) (f x))", "each-index: 'x' is already a name in this template"
    CheckExpandErr "each: an atom is no list to walk", _
        "(each (x y) (f x))", "each: expected a list, got 'y'"
    CheckExpandErr "each: a macro's call is no list to walk", _
        "(each (x (when a b)) (f x))", "each: the list to walk is a call of the macro 'when'"
    CheckExpandErr "each-index: a start that is no number refused", _
        "(each-index (i x (quote (a)) one) (f i))", "each-index: expected a number, got 'one'"
    CheckExpandErr "each-index: a start that is a list refused", _
        "(each-index (i x (quote (a)) (quote (1))) (f i))", "each-index: expected a number, got a list"
    CheckExpandErr "each-index: a start that is no whole number refused", _
        "(each-index (i x (quote (a)) 1.5) (f i))", "each-index: expected a whole number, got '1.5'"

    ' --- assoc-expand: the first entry whose head is the one asked for.
    CheckV "assoc-expand: finds the first entry by its head", _
        ExpandTrimmed("(assoc-expand (quote b) (quote ((a 1) (b 2) (b 3))))"), "(b 2)"
    CheckV "assoc-expand: the empty list when no entry has the head", _
        ExpandTrimmed("(assoc-expand (quote z) (quote ((a 1))))"), "()"
    CheckV "assoc-expand: a symbol by its folded text", _
        ExpandTrimmed("(assoc-expand (quote SHEET) (quote ((sheet ""Tower""))))"), "(sheet ""Tower"")"
    CheckV "assoc-expand: never a text to a symbol", _
        ExpandTrimmed("(assoc-expand ""a"" (quote ((a 1))))"), "()"
    CheckV "assoc-expand: a list head by its structure", _
        ExpandTrimmed("(assoc-expand (quote (1 2)) (quote (((1 2) x))))"), "((1 2) x)"
    CheckV "assoc-expand: an entry past the one found is never read", _
        ExpandTrimmed("(assoc-expand (quote a) (quote ((a 1) junk)))"), "(a 1)"
    CheckV "assoc-expand: a named piece read in a template", _
        ExpandTrimmed("(defmacro (put at & pieces) (cell (car (cdr (assoc-expand sheet pieces))) at)) " & _
            "(put ""A2"" (value 1) (sheet ""Tower""))"), "(cell ""Tower"" ""A2"")"
    CheckExpandErr "assoc-expand: takes two arguments", _
        "(assoc-expand (quote a))", "assoc-expand expects exactly 2 argument(s), got 1"
    CheckExpandErr "assoc-expand: its entries are a list", _
        "(assoc-expand (quote a) b)", "assoc-expand: expected a list, got 'b'"
    CheckExpandErr "assoc-expand: an entry is a list with a head", _
        "(assoc-expand (quote a) (quote (x (a 1))))", "assoc-expand: an entry is a list with a head, got 'x'"
    CheckExpandErr "assoc-expand: an empty entry refused", _
        "(assoc-expand (quote a) (quote (())))", "assoc-expand: an entry is a list with a head, got '()'"

    ' --- reserved: none of the three can be a macro's name, and the one
    '     table still refuses the names it held before.
    CheckExpandErr "each: 'each' refused as a macro name", _
        "(defmacro (each x) x)", "'each' is the expand-time loop form and cannot be a macro name"
    CheckExpandErr "each: 'each-index' refused as a macro name", _
        "(defmacro (each-index x) x)", "'each-index' is the expand-time counting loop form and cannot be a macro name"
    CheckExpandErr "each: 'assoc-expand' refused as a macro name", _
        "(defmacro (assoc-expand x) x)", "'assoc-expand' is the expand-time entry-lookup primitive and cannot be a macro name"
    CheckExpandErr "each: the one table refuses quote in any case", _
        "(defmacro (QUOTE x) x)", "defmacro 'quote': 'quote' is the data-literal form and cannot be a macro name"

    ' --- the trampoline keeps a begin's forms set aside before its last
    '     atom, found while building the loop: it returned the atom alone.
    CheckV "each: a begin a macro made keeps its forms before an atom", _
        ExpandTrimmed("(defmacro (m) (debug-print 1) x) (m)"), "(begin (debug-print 1) x)"

    ' --- past the walker's cap: 2,500 rows in one application, where a
    '     walk of the same list stops at 2,499 (its chain of 5,000 links).
    Dim parts() As String
    ReDim parts(1 To 2500)
    Dim i As Long
    For i = 1 To 2500
        parts(i) = "(""A" & i & """ " & i & ")"
    Next
    Dim t As String
    t = ExpandTrimmed("(defmacro (cells sheet & entries) (each (entry entries) (cell sheet (car entry) (car (cdr entry))))) " & _
        "(cells ""S"" " & Join(parts, " ") & ")")
    Report "each: 2,500 rows in one loop, past the walker's 2,499", _
        InStr(1, t, "(cell ""S"" ""A2500"" 2500)", vbBinaryCompare) > 0, Left$(t, 160)
End Sub

' ---------------------------------------------------------------------
'  VLA.16: a list of names where a loop's name stands, each bound to its
'  part of the element, (each ((address value) entries) form ...) and
'  (each-index (index (color name) entries 0) form ...); an element that
'  is no list of as many parts refused by name, the entry shown.
'  scripts/expand.txt holds these cases' whole records and vla-lang is
'  held to its golden; these pins say what each one means, with no file.
' ---------------------------------------------------------------------
Private Sub TestEachNames()
    ' --- each name bound to its part of the element.
    CheckV "each names: each part of an entry", _
        ExpandTrimmed("(each ((a b) (quote ((1 2) (3 4)))) (f a b))"), "(begin (f 1 2) (f 3 4))"
    CheckV "each names: cells by address and value, the rows car and cdr wrote", _
        ExpandTrimmed("(defmacro (cells sheet & entries) (each ((address value) entries) (cell sheet address value))) " & _
            "(cells ""S"" (""A1"" 1) (""C1:C3"" 0))"), "(begin (cell ""S"" ""A1"" 1) (cell ""S"" ""C1:C3"" 0))"
    CheckV "each names: one name in a list reads an entry of one", _
        ExpandTrimmed("(each ((a) (quote ((x) (y)))) (f a))"), "(begin (f x) (f y))"
    CheckV "each names: a part that is a list", _
        ExpandTrimmed("(each ((at fill) (quote ((A1 (1 2)) (B1 ())))) (f at fill))"), "(begin (f A1 (1 2)) (f B1 ()))"
    CheckV "each names: the empty list writes nothing", _
        ExpandTrimmed("(each ((a b) (quote ())) (f a b))"), "(begin)"
    CheckV "each-index names: the count beside the parts", _
        ExpandTrimmed("(each-index (i (color name) (quote ((c0 black) (c1 blue))) 0) (f i color name))"), "(begin (f 0 c0 black) (f 1 c1 blue))"
    CheckV "each names: inside another loop of names", _
        ExpandTrimmed("(each ((row xs) (quote ((1 (a b)) (2 (c))))) (each ((x) (quote ((p)))) (f row x xs)))"), "(begin (f 1 p (a b)) (f 2 p (c)))"
    CheckV "each names: spliced as a list's element", _
        ExpandTrimmed("(+ (each ((c k) (quote ((A1 2) (B1 3)))) (* c k)))"), "(+ (* A1 2) (* B1 3))"

    ' --- the names' refusals, each by name.
    CheckExpandErr "each names: an entry too short refused", _
        "(each ((a b) (quote ((1 2) (3)))) (f a b))", "each: the names (a b) read each entry as a list of 2, a part for each name, and the entry (3) is a list of 1"
    CheckExpandErr "each names: an entry too long refused", _
        "(each ((a b) (quote ((1 2 3)))) (f a b))", "and the entry (1 2 3) is a list of 3"
    CheckExpandErr "each names: an atom entry refused", _
        "(each ((a b) (quote (x))) (f a b))", "and the entry x is no list"
    CheckExpandErr "each-index names: a text entry refused", _
        "(each-index (i (a b) (quote (""t"")) 0) (f a b))", "each-index: the names (a b) read each entry as a list of 2, a part for each name, and the entry ""t"" is no list"
    CheckExpandErr "each names: no names refused", _
        "(each (() (quote ((1)))) (f))", "each: write (each (name list) form ...)"
    CheckExpandErr "each names: a text among them refused", _
        "(each ((a ""b"") (quote ((1 2)))) (f a))", "each: write (each (name list) form ...)"
    CheckExpandErr "each names: a list among them refused", _
        "(each ((a (b c)) (quote ((1 (2 3))))) (f a))", "each: write (each (name list) form ...)"
    CheckExpandErr "each-index names: a text among them refused", _
        "(each-index (i (a ""b"") (quote ((1 2))) 0) (f a))", "each-index: write (each-index (index name list start) form ...)"
    CheckExpandErr "each names: two alike refused", _
        "(each ((a A) (quote ((1 2)))) (f a))", "each: 'A' is already a name in this template"
    CheckExpandErr "each-index names: the index among them refused", _
        "(each-index (i (x i) (quote ((1 2))) 0) (f x))", "each-index: 'i' is already a name in this template"
    CheckExpandErr "each names: an expand-time name refused", _
        "(each ((at car) (quote ((1 2)))) (f at))", "each 'car': 'car' is the list-head primitive and cannot be a name each binds"
    CheckExpandErr "each names: the macro's parameter refused", _
        "(defmacro (m sheet & xs) (each ((sheet v) xs) (f v))) (m ""S"" (1 2))", "each: 'sheet' is already a name in this template"
End Sub

' VLA.6: a name at expand time, (define name form), and a reference's twin,
' (last X), with a reference's two parts, sheet-expand and range-expand: a
' define binding the forms after its own, replaced where the walk meets its
' word as an expression and, since VLA.8, where a primitive reads it as a
' value, a define a macro and a loop write,
' the stop rule by names writing the row its twin by addresses writes, one
' pass leaving a define whole, every refusal by its words or its id, the
' three reserved names, and the trampoline keeping a begin's forms before a
' quote, a formula and a primitive. scripts/expand_golden.txt holds the
' same cases' whole records to vla-lang's; these pins say what each means.
Private Sub TestDefineForms()
    ' --- define: a word for a form, from the next form of the source on.
    CheckV "define: binds the forms after it, writing nothing where it stands", _
        ExpandTrimmed("(define stop State!B12) (f stop)"), "(begin)" & vbCrLf & "(f State!B12)"
    CheckV "define: a word replaced inside a formula", _
        ExpandTrimmed("(define stop State!B12) (formula-expand (if (= stop 1) 1 0))"), _
        "(begin)" & vbCrLf & """=IF(State!B12=1,1,0)"""
    CheckV "define: a list's head is never replaced", _
        ExpandTrimmed("(define left State!B5) (formula-expand (left left 1))"), _
        "(begin)" & vbCrLf & """=LEFT(State!B5,1)"""
    CheckV "define: never inside a quote or a text", _
        ExpandTrimmed("(define stop State!B12) (f (quote stop) ""stop"" stop)"), _
        "(begin)" & vbCrLf & "(f (quote stop) ""stop"" State!B12)"
    ' VLA.8, decision 5, a changed meaning: a primitive reads a define's word
    ' as its form, where it read the word as data.
    CheckV "define: a primitive reads the word as its form", _
        ExpandTrimmed("(define stop State!B12) (eq? stop (quote stop))"), "(begin)" & vbCrLf & "false"
    CheckV "define: a macro's parameter shadows it, its argument replaced where it lands", _
        ExpandTrimmed("(defmacro (twice stop) (+ stop stop)) (define stop State!B12) (twice 5) (twice stop)"), _
        "(begin)" & vbCrLf & "(+ 5 5)" & vbCrLf & "(+ State!B12 State!B12)"
    CheckV "define: names another defined before it", _
        ExpandTrimmed("(define last-column State!B24) (define right-end last-column) (f right-end)"), _
        "(begin)" & vbCrLf & "(begin)" & vbCrLf & "(f State!B24)"
    CheckV "define: names another defined after it", _
        ExpandTrimmed("(define right-end last-column) (define last-column State!B24) (f right-end)"), _
        "(begin)" & vbCrLf & "(begin)" & vbCrLf & "(f State!B24)"
    CheckV "define: its form expands where its word stands, a macro firing there", _
        ExpandTrimmed("(defmacro (pressed-now button) (and (= button 1) (= (last button) 0))) " & _
            "(define press-edge (pressed-now Input!B5)) (formula-expand (if press-edge 1 0))"), _
        "(begin)" & vbCrLf & """=IF(AND(Input!B5=1,Input.last!B5=0),1,0)"""
    CheckV "define: a macro writes one", _
        ExpandTrimmed("(defmacro (name-cell word sheet address) (define word (ref sheet address))) " & _
            "(name-cell stop ""State"" ""B12"") (formula-expand (+ stop 1))"), _
        "(begin)" & vbCrLf & """=State!B12+1"""
    CheckV "define: in a begin written by hand, nothing left where it stood", _
        ExpandTrimmed("(begin (define stop State!B12) (f 1)) (f stop)"), "(begin (f 1))" & vbCrLf & "(f State!B12)"
    Dim firedN As Long
    Dim t As String
    t = VlaExpandText("(define stop State!B12) (f stop)", True, firedN)
    CheckV "define: a word replaced is no macro's application", firedN, 0
    t = VlaExpandText("(define stop (when a b)) (f stop)", False, firedN)
    CheckV "define: one pass leaves a define whole and replaces no word", t, _
        "(define stop (when a b))" & vbCrLf & "(f stop)" & vbCrLf

    ' --- a block's labels and its names from one list, by a loop: the stop
    '     rule by names writes the row its twin by addresses writes.
    Dim namesMacros As String
    namesMacros = "(defmacro (names sheet top & words) (each-index (row word words top) (label-and-name sheet row word))) " & _
        "(defmacro (label-and-name sheet row word) (cell sheet (address-expand row 1) (&expand word)) " & _
        "(define word (ref sheet (address-expand row 2)))) "
    CheckV "define: a loop writes labels and names from one list, every label kept", _
        ExpandTrimmed(namesMacros & "(names ""State"" 1 phase since) (formula-expand (if (= phase 1) since 0))"), _
        "(begin (begin (cell ""State"" ""A1"" ""phase"")) (cell ""State"" ""A2"" ""since""))" & vbCrLf & _
        """=IF(State!B1=1,State!B2,0)"""
    CheckV "define: the stop rule by names, Kairos's row", _
        LastLineOf(ExpandTrimmed(namesMacros & _
            "(defmacro (rule name expression) (formula (sheet-expand name) (range-expand name) (formula-expand expression))) " & _
            "(define sliding 1) (names ""State"" 1 phase) (names ""State"" 9 press take start stop) " & _
            "(rule stop (if (and (= (last phase) sliding) (= press 1)) 1 0))")), _
        "(formula ""State"" ""B12"" ""=IF(AND(State.last!B1=1,State!B9=1),1,0)"")"
    CheckV "define: the stop rule by addresses, the same row", _
        ExpandTrimmed("(defmacro (rule sheet range expression) (formula sheet range (formula-expand expression))) " & _
            "(rule ""State"" ""B12"" (if (and (= State.last!B1 1) (= State!B9 1)) 1 0))"), _
        "(formula ""State"" ""B12"" ""=IF(AND(State.last!B1=1,State!B9=1),1,0)"")"
    CheckV "define: a loop's begin ending in a define keeps every row", _
        ExpandTrimmed("(each (w (quote (p q))) (cell (&expand w)) (define w (ref ""S"" ""A1"")))"), _
        "(begin (cell ""p"") (cell ""q""))"

    ' --- a define's refusals, each by its id or the words that name it.
    CheckV "define: a word alone is no define", ExpandRefusalId("(define stop)"), "vla-define-shape"
    CheckV "define: two forms are no define", ExpandRefusalId("(define stop A1 B1)"), "vla-define-shape"
    CheckExpandErr "define: a text is no word", "(define ""stop"" A1)", _
        "define: write (define name form), a name and the one form it stands for - got (define ""stop"" A1)"
    CheckExpandErr "define: a word read as a cell refused", "(define B12 1)", _
        "define 'B12': 'B12' reads as a cell, and a define gives a reference a word of its own"
    CheckExpandErr "define: a word read as a column refused", "(define A:A 1)", "'A:A' reads as a column"
    CheckExpandErr "define: a sheet's name refused", "(define Sheet1!stop 1)", "'Sheet1!stop' reads as a name on a sheet"
    CheckExpandErr "define: a word in R1C1 notation refused", "(define R1C1 1)", "'R1C1' reads as a reference in R1C1 notation"
    CheckExpandErr "define: a number refused", "(define 12 A1)", _
        "define '12': '12' is a number, and a define binds a word of the source's own"
    CheckExpandErr "define: a truth value refused", "(define true 1)", "'true' is a truth value"
    CheckExpandErr "define: a keyword refused", "(define :stop 1)", "':stop' is a keyword argument"
    CheckExpandErr "define: a form of the language refused", "(define if A1)", "'if' is a form of the language"
    CheckExpandErr "define: an alias of one refused too", "(define si A1)", "'si' is a form of the language"
    CheckExpandErr "define: an expand-time name refused", "(define car A1)", "'car' is the list-head primitive"
    CheckExpandErr "define: the formula syntax's own form refused", "(define last State!B24)", _
        "'last' is a form of the formula syntax's own"
    CheckExpandErr "define: define itself refused", "(define define A1)", "'define' is the expand-time naming form"
    CheckExpandErr "define: a macro's name refused", "(defmacro (since event) event) (define since State!B2)", _
        "define 'since': 'since' is a macro's name in this source - a word names one thing"
    CheckExpandErr "define: a word defined twice refused", "(define stop A1) (define stop B1)", _
        "'stop' is defined already in this source"
    CheckExpandErr "define: twice in one form refused", "(begin (define stop A1) (define stop B1))", _
        "'stop' is defined already in this source"
    CheckV "define: inside a row refused", ExpandRefusalId("(cell ""S"" ""A1"" (define stop A1))"), "vla-define-not-a-statement"
    CheckV "define: inside a formula refused", ExpandRefusalId("(formula-expand (+ 1 (define stop A1)))"), "vla-define-not-a-statement"
    CheckV "define: a define's form holding a define refused", ExpandRefusalId("(define stop (define press A1))"), _
        "vla-define-not-a-statement"
    CheckExpandErr "define: a word used in its own form refused", "(begin (define stop State!B12) (f stop))", _
        "'stop' is used in the form of the source that defines it, where it is not yet a name"
    CheckV "define: used in its own form by a formula refused", _
        ExpandRefusalId("(begin (define stop State!B12) (formula-expand (+ stop 1)))"), "vla-define-used-in-its-form"
    CheckV "define: used before it in a macro's begin refused", _
        ExpandRefusalId("(defmacro (use-then-define) (f stop) (define stop A1)) (use-then-define)"), "vla-define-used-in-its-form"
    CheckExpandErr "define: words in a ring refused, the ring named", "(define start-row end-row) (define end-row start-row)", _
        "define 'end-row': the words end-row -> start-row -> end-row stand for one another in a ring"
    CheckExpandErr "define: a word naming itself refused", "(define total (+ total 1))", _
        "the words total -> total stand for one another"
    CheckExpandErr "define: 'define' refused as a macro name", "(defmacro (define x) x)", _
        "'define' is the expand-time naming form and cannot be a macro name"
    CheckExpandErr "define: 'define' refused as a loop's name", "(each (define (quote (a))) (f define))", _
        "each 'define': 'define' is the expand-time naming form and cannot be a name each binds"

    ' --- last: a reference's twin, in the formula syntax.
    CheckV "last: a cell's twin", ExpandTrimmed("(formula-expand (+ (last Input!B13) 1))"), """=Input.last!B13+1"""
    CheckV "last: a range's twin", ExpandTrimmed("(formula-expand (sum (last Tally!B1:E10)))"), """=SUM(Tally.last!B1:E10)"""
    CheckV "last: a quoted sheet's twin, quoted by the one rule", _
        ExpandTrimmed("(formula-expand (last (ref ""Q1 Data"" ""A1"")))"), """='Q1 Data.last'!A1"""
    CheckV "last: its $ marks as written", ExpandTrimmed("(formula-expand (last State!$B$3))"), """=State.last!$B$3"""
    CheckV "last: a column's twin", ExpandTrimmed("(formula-expand (sum (last Screen!A:A)))"), """=SUM(Screen.last!A:A)"""
    CheckV "last: of a word a define binds", _
        ExpandTrimmed("(define level State!B3) (formula-expand (+ (last level) 1))"), "(begin)" & vbCrLf & """=State.last!B3+1"""
    CheckExpandErr "last: a reference with no sheet refused", "(formula-expand (last B13))", _
        "last: 'B13' names no sheet, and a formula does not know the sheet it will stand on"
    CheckExpandErr "last: a twin's twin refused", "(formula-expand (last Input.last!B13))", _
        "last: 'Input.last!B13' is a twin already, and a twin has none"
    CheckExpandErr "last: a name refused", "(formula-expand (last stop))", "got 'stop', a name"
    CheckExpandErr "last: a span of sheets refused", "(formula-expand (last Jan:Dec!A1))", "got 'Jan:Dec!A1', a span of sheets"
    CheckExpandErr "last: a number refused", "(formula-expand (last 5))", "got '5', no reference"
    CheckV "last: takes one reference", ExpandRefusalId("(formula-expand (last A1 B1))"), "vla-formula-arity"
    CheckV "last: a ref with no sheet refused", ExpandRefusalId("(formula-expand (last (ref ""A1"")))"), "vla-reference-no-sheet"

    ' --- a reference's two parts, forms of the walk: a row at a name.
    CheckV "sheet-expand and range-expand: a row at a name", _
        ExpandTrimmed("(define stop State!B12) (formula (sheet-expand stop) (range-expand stop) (formula-expand (+ stop 1)))"), _
        "(begin)" & vbCrLf & "(formula ""State"" ""B12"" ""=State!B12+1"")"
    CheckV "range-expand: a range's cells", ExpandTrimmed("(range-expand Tally!B1:E10)"), """B1:E10"""
    CheckV "sheet-expand: a quoted sheet's name as it is", ExpandTrimmed("(sheet-expand (ref ""Q1 Data"" ""A1""))"), """Q1 Data"""
    CheckExpandErr "sheet-expand: a reference with no sheet refused", "(sheet-expand B12)", "sheet-expand: 'B12' names no sheet"
    CheckExpandErr "range-expand: a name refused", "(range-expand stop)", "range-expand: expected one reference on a sheet"
    CheckExpandErr "sheet-expand: takes one argument", "(sheet-expand A1 B1)", "sheet-expand expects exactly 1 argument(s), got 2"
    CheckExpandErr "sheet-expand: refused as a macro name", "(defmacro (sheet-expand x) x)", _
        "'sheet-expand' is the expand-time reference-sheet operation and cannot be a macro name"
    CheckExpandErr "range-expand: refused as a macro name", "(defmacro (range-expand x) x)", _
        "'range-expand' is the expand-time reference-range operation and cannot be a macro name"

    ' --- the trampoline keeps a begin's forms before every return of its
    '     own, found while scoping: it returned the quote, the formula's text
    '     and the primitive's result alone.
    CheckV "define: a begin a macro made keeps its forms before a quote", _
        ExpandTrimmed("(defmacro (m) (debug-print 1) (quote (a b))) (m)"), "(begin (debug-print 1) (quote (a b)))"
    CheckV "define: a begin a macro made keeps its forms before a formula", _
        ExpandTrimmed("(defmacro (m) (debug-print 1) (formula-expand (+ A1 1))) (m)"), "(begin (debug-print 1) ""=A1+1"")"
    CheckV "define: a begin a macro made keeps its forms before a primitive", _
        ExpandTrimmed("(defmacro (m) (quasiquote (begin (debug-print 1) (car (quote (a b)))))) (m)"), "(begin (debug-print 1) a)"
End Sub

' VLA.15: a name where an address stands - list?, a word told from a list;
' the three marks, a reference's $ marks in the formula syntax; and
' first-cell-expand, a reference's first cell, a third form of the walk.
Private Sub TestAddressForms()
    ' --- list?: a word told from a list, refusing neither.
    CheckV "list?: a list", ExpandTrimmed("(list? (quote (a b)))"), "true"
    CheckV "list?: the empty list is a list", ExpandTrimmed("(list? (quote ()))"), "true"
    CheckV "list?: a word is no list", ExpandTrimmed("(list? (quote a))"), "false"
    CheckV "list?: a text is no list", ExpandTrimmed("(list? ""a"")"), "false"
    CheckV "list?: a number is no list", ExpandTrimmed("(list? 5)"), "false"
    CheckV "list?: a loop where it reads is its results' list", ExpandTrimmed("(list? (each (x (quote (a b))) x))"), "true"
    CheckV "list?: a view a cdr made is a list", ExpandTrimmed("(list? (cdr (quote (a b))))"), "true"
    CheckV "list?: a word a define binds is read as data", _
        ExpandTrimmed("(define stop State!B12) (list? stop)"), "(begin)" & vbCrLf & "false"
    CheckV "list?: a template tells a word from a pair", _
        ExpandTrimmed("(defmacro (entry-label entry) (quote-if (list? entry) (car entry) (&expand entry))) " & _
            "(cell ""State"" ""A1"" (entry-label phase)) (cell ""State"" ""A2"" (entry-label (""stopped at"" stopped-at)))"), _
        "(cell ""State"" ""A1"" ""phase"")" & vbCrLf & "(cell ""State"" ""A2"" ""stopped at"")"
    Dim namesMacros As String
    namesMacros = "(defmacro (names sheet top & entries) (each-index (row entry entries top) (name-entry sheet row entry))) " & _
        "(defmacro (name-entry sheet row entry) (quote-if (list? entry) " & _
        "(label-and-name sheet row (car entry) (car (cdr entry))) (label-and-name sheet row (&expand entry) entry))) " & _
        "(defmacro (label-and-name sheet row label word) (cell sheet (address-expand row 1) label) " & _
        "(define word (ref sheet (address-expand row 2)))) "
    CheckV "list?: a block's labels and words from words and pairs", _
        ExpandTrimmed(namesMacros & "(names ""State"" 1 phase (""stopped at"" stopped-at)) (formula-expand (if (= phase 1) stopped-at 0))"), _
        "(begin (begin (cell ""State"" ""A1"" ""phase"")) (cell ""State"" ""A2"" ""stopped at""))" & vbCrLf & _
        """=IF(State!B1=1,State!B2,0)"""
    CheckExpandErr "list?: takes one argument", "(list? (quote a) (quote b))", "list? expects exactly 1 argument(s), got 2"
    CheckV "list?: takes one argument, not none", ExpandRefusalId("(list?)"), "vla-expand-arity"
    CheckExpandErr "list?: refused as a macro name", "(defmacro (list? x) x)", _
        "'list?' is the list-test primitive and cannot be a macro name"
    CheckExpandErr "list?: refused as a define's word", "(define list? A1)", "'list?' is the list-test primitive"

    ' --- the three marks: a reference's $ marks in the formula syntax, each
    '     added and none taken away, so that they commute with last.
    CheckV "absolute: a cell's both marks", ExpandTrimmed("(formula-expand (+ (absolute State!B12) 1))"), """=State!$B$12+1"""
    CheckV "absolute-row: the row's mark", ExpandTrimmed("(formula-expand (absolute-row Gate!A4))"), """=Gate!A$4"""
    CheckV "absolute-column: the column's mark", ExpandTrimmed("(formula-expand (absolute-column Gate!D1))"), """=Gate!$D1"""
    CheckV "absolute: a range's two corners", _
        ExpandTrimmed("(formula-expand (sum (absolute Tally!B1:E10)))"), """=SUM(Tally!$B$1:$E$10)"""
    CheckV "absolute-row: a range's two rows", _
        ExpandTrimmed("(formula-expand (sum (absolute-row Tally!B1:E10)))"), """=SUM(Tally!B$1:E$10)"""
    CheckV "absolute-column: a range's two columns", _
        ExpandTrimmed("(formula-expand (sum (absolute-column Tally!B1:E10)))"), """=SUM(Tally!$B1:$E10)"""
    CheckV "absolute: a whole column's columns", ExpandTrimmed("(formula-expand (sum (absolute Screen!A:A)))"), """=SUM(Screen!$A:$A)"""
    CheckV "absolute-column: a whole column's columns", _
        ExpandTrimmed("(formula-expand (sum (absolute-column Screen!A:C)))"), """=SUM(Screen!$A:$C)"""
    CheckV "absolute: a whole row's rows", ExpandTrimmed("(formula-expand (sum (absolute 3:3)))"), """=SUM($3:$3)"""
    CheckV "absolute-row: a whole row's rows", ExpandTrimmed("(formula-expand (sum (absolute-row Screen!3:5)))"), """=SUM(Screen!$3:$5)"""
    CheckV "absolute: a reference with no sheet", ExpandTrimmed("(formula-expand (+ (absolute B6) 1))"), """=$B$6+1"""
    CheckV "absolute-row: a mark written stands", ExpandTrimmed("(formula-expand (absolute-row $B12))"), """=$B$12"""
    CheckV "absolute: a quoted sheet, quoted by the one rule", _
        ExpandTrimmed("(formula-expand (absolute (ref ""Q1 Data"" ""A1"")))"), """='Q1 Data'!$A$1"""
    CheckV "absolute: a twin's cells", ExpandTrimmed("(formula-expand (absolute Input.last!B5))"), """=Input.last!$B$5"""
    CheckV "absolute: of a word a define binds, and its twin", _
        ExpandTrimmed("(define stop State!B12) (formula-expand (+ (absolute stop) (last (absolute stop))))"), _
        "(begin)" & vbCrLf & """=State!$B$12+State.last!$B$12"""
    CheckV "absolute and last: either way round", _
        ExpandTrimmed("(define stop State!B12) (formula-expand (= (last (absolute stop)) (absolute (last stop))))"), _
        "(begin)" & vbCrLf & """=State.last!$B$12=State.last!$B$12"""
    CheckV "absolute-row of absolute-column: absolute", _
        ExpandTrimmed("(formula-expand (absolute-row (absolute-column Input!B5)))"), """=Input!$B$5"""
    CheckV "absolute: twice is once", ExpandTrimmed("(formula-expand (absolute (absolute Input!B5)))"), """=Input!$B$5"""
    CheckV "absolute: a fill citing a word anchored, the row its addresses write", _
        LastLineOf(ExpandTrimmed("(defmacro (rule sheet range expression) (formula sheet range (formula-expand expression))) " & _
            "(define stop State!B12) (rule ""Gate"" ""A1:O1"" (if (= (absolute stop) 1) (last (absolute stop)) 0))")), _
        "(formula ""Gate"" ""A1:O1"" ""=IF(State!$B$12=1,State.last!$B$12,0)"")"
    CheckV "absolute: takes one reference", ExpandRefusalId("(formula-expand (absolute A1 B1))"), "vla-formula-arity"
    CheckExpandErr "absolute: a name refused", "(formula-expand (absolute stop))", _
        "absolute: expected a cell, a range, a column or a row, such as Input!B5"
    CheckExpandErr "absolute: a number refused", "(formula-expand (absolute 5))", "got '5', no reference"
    CheckExpandErr "absolute: a span of sheets refused", "(formula-expand (absolute Jan:Dec!A1))", "got 'Jan:Dec!A1', a span of sheets"
    CheckExpandErr "absolute: a text refused", "(formula-expand (absolute ""B12""))", "', a text"
    CheckExpandErr "absolute-row: a whole column refused", "(formula-expand (absolute-row Screen!A:A))", _
        "absolute-row: 'Screen!A:A' is a whole column, and absolute-row takes a reference with a row to mark"
    CheckExpandErr "absolute-column: a whole row refused", "(formula-expand (absolute-column 3:3))", _
        "absolute-column: '3:3' is a whole row, and absolute-column takes a reference with a column to mark"
    CheckExpandErr "last of an anchored reference with no sheet refused", "(formula-expand (last (absolute B12)))", _
        "last: '(absolute B12)' names no sheet"
    CheckV "absolute of a twin's twin refused", _
        ExpandRefusalId("(formula-expand (absolute (last Input.last!B5)))"), "vla-formula-last-twin"
    CheckExpandErr "last of last refused as a twin's twin", "(formula-expand (last (last Input!B5)))", _
        "last: '(last Input!B5)' is a twin already"
    CheckExpandErr "absolute: refused as a define's word", "(define absolute A1)", _
        "'absolute' is a form of the formula syntax's own"
    CheckExpandErr "absolute-row: refused as a define's word", "(define absolute-row A1)", _
        "'absolute-row' is a form of the formula syntax's own"
    CheckExpandErr "absolute-column: refused as a define's word", "(define absolute-column A1)", _
        "'absolute-column' is a form of the formula syntax's own"

    ' --- first-cell-expand: a reference's first cell, a third form of the walk.
    CheckV "first-cell-expand: a range's first cell", ExpandTrimmed("(first-cell-expand Tally!B1:E10)"), """B1"""
    CheckV "first-cell-expand: a cell's own address", ExpandTrimmed("(first-cell-expand State!B12)"), """B12"""
    CheckV "first-cell-expand: its marks as written", ExpandTrimmed("(first-cell-expand Tally!$B$1:$E$10)"), """$B$1"""
    CheckV "first-cell-expand: a range written backwards, its top-left", _
        ExpandTrimmed("(first-cell-expand Tally!E10:B1)"), """B1"""
    CheckV "first-cell-expand: each lesser with the mark written on it", _
        ExpandTrimmed("(first-cell-expand Tally!E$10:$B1)"), """$B1"""
    CheckV "first-cell-expand: of a word a define binds", _
        ExpandTrimmed("(define tally Tally!B1:E10) (first-cell-expand tally)"), "(begin)" & vbCrLf & """B1"""
    CheckV "first-cell-expand: of a word's two parts made one by ref", _
        ExpandTrimmed("(define tally Tally!B1:E10) (first-cell-expand (ref (sheet-expand tally) (range-expand tally)))"), _
        "(begin)" & vbCrLf & """B1"""
    CheckV "first-cell-expand: of an anchored word", _
        ExpandTrimmed("(define tally Tally!B1:E10) (first-cell-expand (absolute tally))"), "(begin)" & vbCrLf & """$B$1"""
    Dim countMacro As String
    countMacro = "(defmacro (count sheet range event) (formula sheet range " & _
        "(formula-expand (+ (last (ref sheet (first-cell-expand (ref sheet range)))) event)))) "
    CheckV "first-cell-expand: count at a word", _
        LastLineOf(ExpandTrimmed(countMacro & _
            "(defmacro (at word call) (quasiquote ((unquote (car call)) (sheet-expand (unquote word)) " & _
            "(range-expand (unquote word)) (unquote-splicing (cdr call))))) " & _
            "(define tally Tally!B1:E10) (at tally (count Input!B16))")), _
        "(formula ""Tally"" ""B1:E10"" ""=Tally.last!B1+Input!B16"")"
    CheckV "first-cell-expand: count at addresses, the same row", _
        ExpandTrimmed(countMacro & "(count ""Tally"" ""B1:E10"" Input!B16)"), _
        "(formula ""Tally"" ""B1:E10"" ""=Tally.last!B1+Input!B16"")"
    CheckExpandErr "first-cell-expand: a whole column refused", "(first-cell-expand Screen!A:A)", _
        "first-cell-expand: 'Screen!A:A' is a whole column, and first-cell-expand takes a cell or a range, such as Tally!B1:E10"
    CheckExpandErr "first-cell-expand: a whole row refused", "(first-cell-expand Screen!3:3)", "'Screen!3:3' is a whole row"
    CheckExpandErr "first-cell-expand: no sheet refused", "(first-cell-expand B1:E10)", "first-cell-expand: 'B1:E10' names no sheet"
    CheckExpandErr "first-cell-expand: a name refused", "(first-cell-expand tally)", _
        "first-cell-expand: expected one reference on a sheet"
    CheckExpandErr "first-cell-expand: a text refused", "(first-cell-expand ""B1:E10"")", "', a text"
    CheckExpandErr "first-cell-expand: takes one argument", "(first-cell-expand A1 B1)", _
        "first-cell-expand expects exactly 1 argument(s), got 2"
    CheckV "first-cell-expand: no primitive's argument", _
        ExpandRefusalId("(&expand (first-cell-expand Tally!B1:E10))"), "vla-expand-arg-is-list"
    CheckExpandErr "first-cell-expand: refused as a macro name", "(defmacro (first-cell-expand x) x)", _
        "'first-cell-expand' is the expand-time reference-first-cell operation and cannot be a macro name"

    ' --- one reading of a reference: the walk's forms read what a head writes;
    '     and the trampoline keeps a begin's forms before the first cell.
    CheckV "range-expand: an anchored word's cell", _
        ExpandTrimmed("(define stop State!B12) (range-expand (absolute stop))"), "(begin)" & vbCrLf & """$B$12"""
    CheckV "sheet-expand: a twin's sheet", _
        ExpandTrimmed("(define stop State!B12) (sheet-expand (last stop))"), "(begin)" & vbCrLf & """State.last"""
    CheckV "first-cell-expand: a begin a macro made keeps its forms before it", _
        ExpandTrimmed("(defmacro (m) (debug-print 1) (first-cell-expand Tally!B1:E10)) (m)"), "(begin (debug-print 1) ""B1"")"
End Sub

' VLA.9: named pieces with defaults - a declaration, one call in two orders,
' a default substituted under the parameters bound before it, the walks
' around a call, every refusal by its id or its whole text, in one order, and
' the line a call's refusal names. scripts/expand_golden.txt holds the same
' cases' whole records to vla-lang's; these pins say what each one means.
Private Sub TestNamedPieces()
    Dim ruleMacro As String, frameMacro As String, twoMacro As String, putMacro As String, onMacro As String, needMacro As String, outerMacro As String
    ruleMacro = "(defmacro (rule range (sheet ""Screen"") (text ""=1"")) (formula sheet range text)) "
    frameMacro = "(defmacro (frame sheet (top 1) (bottom top)) (box sheet top bottom)) "
    twoMacro = "(defmacro (two p q (a) (b)) (f p q a b)) "
    putMacro = "(defmacro (put w at (sheet ""S"") (value 0)) (f w at sheet value)) "
    onMacro = "(defmacro (on sheet & forms) (quote-if (null? forms) (begin) (begin (cons (car (car forms)) (cons sheet (cdr (car forms)))) (quasiquote (on (unquote sheet) (unquote-splicing (cdr forms))))))) "
    needMacro = "(defmacro (need (sheet)) (f sheet))" & vbLf
    outerMacro = "(defmacro (outer (inner (need))) inner)" & vbLf

    ' --- a piece's value or its default, in any order, by its fold.
    CheckV "pieces: a piece left out takes its default", _
        ExpandTrimmed(ruleMacro & "(rule ""B2"")"), "(formula ""Screen"" ""B2"" ""=1"")"
    CheckV "pieces: a piece given takes its value", _
        ExpandTrimmed(ruleMacro & "(rule ""B2"" (sheet ""Tower""))"), "(formula ""Tower"" ""B2"" ""=1"")"
    CheckV "pieces: the second piece alone", _
        ExpandTrimmed(ruleMacro & "(rule ""B2"" (text ""=2""))"), "(formula ""Screen"" ""B2"" ""=2"")"
    CheckV "pieces: one call's pieces in one order", _
        ExpandTrimmed(ruleMacro & "(rule ""B2"" (sheet ""Tower"") (text ""=2""))"), "(formula ""Tower"" ""B2"" ""=2"")"
    CheckV "pieces: and in the other", _
        ExpandTrimmed(ruleMacro & "(rule ""B2"" (text ""=2"") (sheet ""Tower""))"), "(formula ""Tower"" ""B2"" ""=2"")"
    CheckV "pieces: a call's words fold", _
        ExpandTrimmed(ruleMacro & "(RULE ""B2"" (TEXT ""=2"") (Sheet ""Tower""))"), "(formula ""Tower"" ""B2"" ""=2"")"
    CheckV "pieces: a declaration's word folds", _
        ExpandTrimmed("(defmacro (m (Sheet 1)) (f SHEET)) (m (sheet 2))"), "(f 2)"
    CheckV "pieces: a piece the call must give", _
        ExpandTrimmed("(defmacro (mark (at)) (cell ""S"" at 1)) (mark (at ""A1""))"), "(cell ""S"" ""A1"" 1)"
    CheckV "pieces: a macro of pieces alone, left to its defaults", _
        ExpandTrimmed("(defmacro (mark (at ""A1"")) (cell ""S"" at 1)) (mark)"), "(cell ""S"" ""A1"" 1)"
    CheckV "pieces: a value is a form as written until it lands", _
        ExpandTrimmed(ruleMacro & "(rule ""B2"" (text (formula-expand (+ A1 1))))"), "(formula ""Screen"" ""B2"" ""=A1+1"")"
    CheckV "pieces: a value's macro expands where it lands", _
        ExpandTrimmed(ruleMacro & "(defmacro (home) ""Home"") (rule ""B2"" (sheet (home)))"), "(formula ""Home"" ""B2"" ""=1"")"
    CheckV "pieces: a docstring beside a piece", _
        ExpandTrimmed("(defmacro (m (a 1)) ""the doc"" (f a)) (m)"), "(f 1)"
    CheckV "pieces: a lone text is the template beside a piece", _
        ExpandTrimmed("(defmacro (m (a 1)) ""a lone text"") (m (a 2))"), """a lone text"""

    ' --- a default, substituted under the parameters bound before it.
    CheckV "default: its piece left out, its earlier piece too", _
        ExpandTrimmed(frameMacro & "(frame ""S"")"), "(box ""S"" 1 1)"
    CheckV "default: naming an earlier piece", _
        ExpandTrimmed(frameMacro & "(frame ""S"" (top 3))"), "(box ""S"" 3 3)"
    CheckV "default: the earlier piece given after it", _
        ExpandTrimmed(frameMacro & "(frame ""S"" (bottom 9) (top 3))"), "(box ""S"" 3 9)"
    CheckV "default: naming a positional parameter", _
        ExpandTrimmed("(defmacro (titled sheet (title sheet)) (cell sheet ""A1"" title)) (titled ""T"")"), "(cell ""T"" ""A1"" ""T"")"
    CheckV "default: a primitive reading an earlier piece", _
        ExpandTrimmed("(defmacro (span (from 1) (to (+expand from 9))) (f from to)) (span (from 3))"), "(f 3 12)"
    CheckV "default: leaning on a default", _
        ExpandTrimmed("(defmacro (chain (a 1) (b a) (c b)) (f a b c)) (chain (a 7))"), "(f 7 7 7)"
    CheckV "default: naming a piece inside a list", _
        ExpandTrimmed("(defmacro (m (s ""A"") (h (ref s ""A1""))) (f h)) (m (s ""B""))"), "(f (ref ""B"" ""A1""))"
    CheckV "default: a macro expands where the call does", _
        ExpandTrimmed("(defmacro (m (a (home))) (f a)) (defmacro (home) ""Home"") (m)"), "(f ""Home"")"
    CheckV "default: used twice, standing twice", _
        ExpandTrimmed("(defmacro (m (x (g 1))) (f x x)) (m)"), "(f (g 1) (g 1))"
    CheckV "default: a word reads the define the call sees", _
        ExpandTrimmed("(defmacro (m (at home)) (f at)) (define home ""B2"") (m)"), "(begin)" & vbCrLf & "(f ""B2"")"
    CheckV "default: a word above its define is written", _
        ExpandTrimmed("(defmacro (m (at home)) (f at)) (m) (define home ""B2"")"), "(f home)" & vbCrLf & "(begin)"
    CheckV "default: a text names no piece", _
        ExpandTrimmed("(defmacro (m (a ""b"") (b 1)) (f a b)) (m)"), "(f ""b"" 1)"
    CheckV "default: not read when its piece is given", _
        ExpandTrimmed("(defmacro (m (a (car ""t""))) (f a)) (m (a 1))"), "(f 1)"
    CheckV "default: refused where its piece is left out", _
        ExpandRefusalId("(defmacro (m (a (car ""t""))) (f a)) (m)"), "vla-car-expected-list"
    CheckV "default: a loop is one begin", _
        ExpandTrimmed("(defmacro (m (a (each (x (quote (1 2))) (g x)))) a) (m)"), "(begin (g 1) (g 2))"
    CheckV "default: the empty list", _
        ExpandTrimmed("(defmacro (m (a ())) (f a)) (m)"), "(f ())"
    CheckV "pieces: a value of the empty list", _
        ExpandTrimmed("(defmacro (m (a 1)) (f a)) (m (a ()))"), "(f ())"

    ' --- the walks around a call.
    CheckV "walks: pieces through on", _
        ExpandTrimmed(putMacro & onMacro & "(on ""W"" (put 1 (sheet ""T"")) (put 2 (value 3)))"), "(begin (f ""W"" 1 ""T"" 0) (f ""W"" 2 ""S"" 3) (begin))"
    CheckV "walks: a template's parameter filled in inside a piece", _
        ExpandTrimmed(putMacro & "(defmacro (writes o) (put 1 2 (value o))) (writes 7)"), "(f 1 2 ""S"" 7)"
    CheckV "walks: a call a quasiquote writes", _
        ExpandTrimmed(ruleMacro & "(defmacro (rule-on s r) (quasiquote (rule (unquote r) (sheet (unquote s))))) (rule-on ""T"" ""B2"")"), "(formula ""T"" ""B2"" ""=1"")"
    CheckV "walks: pieces in a loop", _
        ExpandTrimmed(ruleMacro & "(defmacro (rules-on s & ranges) (each (r ranges) (rule r (sheet s)))) (rules-on ""T"" ""B2"" ""B3"")"), "(begin (formula ""T"" ""B2"" ""=1"") (formula ""T"" ""B3"" ""=1""))"
    CheckV "walks: pieces among forms a macro set aside", _
        ExpandTrimmed(ruleMacro & "(defmacro (m) (debug-print 1) (rule ""B2"") (rule ""B3"" (sheet ""T""))) (m)"), "(begin (debug-print 1) (formula ""Screen"" ""B2"" ""=1"") (formula ""T"" ""B3"" ""=1""))"
    CheckV "walks: an atom by a piece after forms set aside", _
        ExpandTrimmed("(defmacro (w (a ""none"")) a) (defmacro (m) (debug-print 1) (w)) (m)"), "(begin (debug-print 1) ""none"")"
    CheckV "walks: a macro calling itself by a piece, shielded", _
        ExpandTrimmed("(defmacro (down (n 2)) (quote-if (=expand n 0) (done) (quasiquote (down (n (unquote (-expand n 1))))))) (down)"), "(done)"
    CheckV "pieces: a macro calling itself by its own piece", _
        ExpandTrimmed("(defmacro (down (n 2)) (quote-if (=expand n 0) (done) (down (n (-expand n 1))))) (down)"), "(done)"
    CheckV "heads: a parameter at the head of the piece it hands on, refused", _
        ExpandTrimmed(ruleMacro & "(defmacro (tower sheet) (rule ""B2"" (sheet sheet))) (tower ""T"")"), _
        "refused: defmacro 'tower': 'sheet' stands at the head of (sheet sheet), where a parameter is never replaced - give it another name to write the word itself there, write (call-expand sheet ...) to call what it holds, or (list sheet ...) to build a list headed by it"
    CheckV "pieces: a piece's word at a head of its template is the form it spells", _
        ExpandTrimmed("(defmacro (m (formula ""x"")) (formula ""S"" ""A1"" 1)) (m)"), "(formula ""S"" ""A1"" 1)"
    CheckV "reading: a positional argument of another word", _
        ExpandTrimmed(ruleMacro & "(rule (ref ""S"" ""A1""))"), "(formula ""Screen"" (ref ""S"" ""A1"") ""=1"")"
    CheckV "reading: a macro with no piece takes any list", _
        ExpandTrimmed("(defmacro (m x) (f x)) (m (x 1))"), "(f (x 1))"
    CheckV "reading: a macro with no piece counts as it did", _
        ExpandRefusalId("(defmacro (m x) x) (m 1 (x 1))"), "vla-macro-arity"
    CheckV "reading: a rest macro takes any list", _
        ExpandTrimmed("(defmacro (m x & more) (f x more)) (m (x 1) (x 2))"), "(f (x 1) (x 2))"

    ' --- the rest's mark and the text-joining operator: the mark an atom among a
    '     signature's parameters, the operator a list's head anywhere else.
    CheckV "amp: a rest takes lists headed by the operator", _
        ExpandTrimmed("(defmacro (m x & more) (f x more)) (m (& ""a"" ""b"") (& ""c"" ""d""))"), "(f (& ""a"" ""b"") (& ""c"" ""d""))"
    CheckV "amp: a positional argument headed by the operator", _
        ExpandTrimmed(ruleMacro & "(rule (& ""B"" 2))"), "(formula ""Screen"" (& ""B"" 2) ""=1"")"
    CheckV "amp: a piece's value headed by the operator", _
        ExpandTrimmed(ruleMacro & "(rule ""B2"" (sheet (& ""T"" 1)))"), "(formula (& ""T"" 1) ""B2"" ""=1"")"
    CheckV "amp: a default headed by the operator", _
        ExpandTrimmed("(defmacro (m (top 1) (label (& ""row "" top))) (f label)) (m (top 3))"), "(f (& ""row "" 3))"
    CheckV "amp: a template's operator beside a piece", _
        ExpandTrimmed("(defmacro (m a (b ""x"")) (formula-expand (& a b))) (m A1)"), """=A1&\""x\"""""
    CheckV "amp: the operator where a piece goes", _
        ExpandTrimmed(ruleMacro & "(rule ""B2"" (& ""T"" 1))"), "refused: macro 'rule': '(& ""T"" 1)' stands after its positional arguments, where only its pieces go: sheet, text (vla line 1)"
    CheckV "amp: a rest spelled as its mark at the operator, refused", _
        ExpandRefusalId("(defmacro (m & &) (& ""a"" ""b"")) (m 1 2)"), "vla-name-at-a-head"

    ' --- a declaration's refusals.
    CheckV "declare: nothing", _
        ExpandTrimmed("(defmacro (m ()) 1)"), _
        "refused: defmacro 'm': a named piece is declared (word) or (word default), got '()'"
    CheckV "declare: three forms", _
        ExpandTrimmed("(defmacro (m (a 1 2)) 1)"), _
        "refused: defmacro 'm': a named piece is declared (word) or (word default), got '(a 1 2)'"
    CheckV "declare: a text for its word", _
        ExpandRefusalId("(defmacro (m (""a"" 1)) 1)"), "vla-defmacro-piece-shape"
    CheckV "declare: a list for its word", _
        ExpandRefusalId("(defmacro (m ((a b) 1)) 1)"), "vla-defmacro-piece-shape"
    CheckV "declare: the rest's mark for its word", _
        ExpandRefusalId("(defmacro (m (& rest)) 1)"), "vla-defmacro-piece-shape"
    CheckV "declare: a parameter after a piece", _
        ExpandTrimmed("(defmacro (m (a 1) b) 1)"), _
        "refused: defmacro 'm': the parameter 'b' follows a named piece, and the positional parameters come first"
    CheckV "declare: a rest beside a piece", _
        ExpandTrimmed("(defmacro (m (a 1) & more) 1)"), _
        "refused: defmacro 'm': named pieces and a rest parameter cannot stand together, since an argument after the positional ones would be either"
    CheckV "declare: a rest's mark alone beside a piece", _
        ExpandRefusalId("(defmacro (m (a 1) &) 1)"), "vla-defmacro-piece-with-rest"
    CheckV "declare: a piece after a rest", _
        ExpandRefusalId("(defmacro (m & more (a 1)) 1)"), "vla-defmacro-rest-param-not-last"
    CheckV "declare: a list for the rest's word", _
        ExpandRefusalId("(defmacro (m & (a 1)) 1)"), "vla-expected-symbol-got-list"
    CheckV "declare: a word twice", _
        ExpandTrimmed("(defmacro (m a a) 1)"), _
        "refused: defmacro 'm': 'a' is declared twice"
    CheckV "declare: a word twice by its fold", _
        ExpandRefusalId("(defmacro (m a A) 1)"), "vla-defmacro-param-twice"
    CheckV "declare: a piece spelled as a parameter", _
        ExpandRefusalId("(defmacro (m a (A 1)) 1)"), "vla-defmacro-param-twice"
    CheckV "declare: a piece twice", _
        ExpandRefusalId("(defmacro (m (a 1) (a 2)) 1)"), "vla-defmacro-param-twice"
    CheckV "declare: a rest spelled as a parameter", _
        ExpandRefusalId("(defmacro (m a & a) 1)"), "vla-defmacro-param-twice"
    CheckV "declare: a piece spelled as a loop", _
        ExpandTrimmed("(defmacro (m (each 1)) 1)"), _
        "refused: defmacro 'm': the piece 'each' is spelled as the expand-time loop form, which the expander reads as its own form"
    CheckV "declare: a piece spelled as a primitive, folded", _
        ExpandRefusalId("(defmacro (m (CAR)) 1)"), "vla-defmacro-piece-reserved"
    CheckV "declare: a piece spelled as quote", _
        ExpandRefusalId("(defmacro (m (quote 1)) 1)"), "vla-defmacro-piece-reserved"
    CheckV "declare: a piece spelled as define", _
        ExpandRefusalId("(defmacro (m (define 1)) 1)"), "vla-defmacro-piece-reserved"
    CheckV "declare: a default naming its own word", _
        ExpandTrimmed("(defmacro (m (a a)) 1)"), _
        "refused: defmacro 'm': the default of 'a' names 'a', which is not bound before it - a default may name only the parameters declared before it"
    CheckV "declare: a default naming a later piece", _
        ExpandTrimmed("(defmacro (m (a b) (b 1)) 1)"), _
        "refused: defmacro 'm': the default of 'a' names 'b', which is not bound before it - a default may name only the parameters declared before it"
    CheckV "declare: a default naming a later piece in a list, folded", _
        ExpandRefusalId("(defmacro (m (a (g (h B))) (b 1)) 1)"), "vla-defmacro-piece-default-unbound"
    CheckV "declare: a default naming its own word at a head", _
        ExpandRefusalId("(defmacro (m (a (a 1))) 1)"), "vla-defmacro-piece-default-unbound"
    CheckV "declare: a default naming a later piece under a quote", _
        ExpandRefusalId("(defmacro (m (a (quote b)) (b 1)) 1)"), "vla-defmacro-piece-default-unbound"
    CheckV "declare: the signature is read before a default", _
        ExpandRefusalId("(defmacro (m (a a) b) 1)"), "vla-defmacro-param-after-piece"
    CheckV "declare: a default before a missing template", _
        ExpandRefusalId("(defmacro (m (a a)))"), "vla-defmacro-piece-default-unbound"
    CheckV "declare: a piece's macro with no template", _
        ExpandRefusalId("(defmacro (m (a 1)))"), "vla-defmacro-missing-template"

    ' --- a call's refusals, in one order.
    CheckV "call: the count before a piece", _
        ExpandRefusalId(twoMacro & "(two (a 1))"), "vla-macro-arity-min"
    CheckV "call: a positional argument written as a piece", _
        ExpandTrimmed(twoMacro & "(two (a 1) (b 2))"), _
        "refused: macro 'two': '(a 1)' stands for the positional argument 'p' and is written as the piece 'a' - the positional arguments come first (vla line 1)"
    CheckV "call: the second, by its fold", _
        ExpandTrimmed(twoMacro & "(two 1 (B 2) (x 3))"), _
        "refused: macro 'two': '(B 2)' stands for the positional argument 'q' and is written as the piece 'b' - the positional arguments come first (vla line 1)"
    CheckV "call: an unknown piece first", _
        ExpandTrimmed(twoMacro & "(two 1 2 (x 3) (a))"), _
        "refused: macro 'two': '(x 3)' stands after its positional arguments, where only its pieces go: a, b (vla line 1)"
    CheckV "call: a piece with no value first", _
        ExpandTrimmed(twoMacro & "(two 1 2 (a) (x 3))"), _
        "refused: macro 'two': the piece 'a' holds 0 form(s), and a piece holds one, as (a value) (vla line 1)"
    CheckV "call: a piece with two values", _
        ExpandTrimmed(twoMacro & "(two 1 2 (a 1 2))"), _
        "refused: macro 'two': the piece 'a' holds 2 form(s), and a piece holds one, as (a value) (vla line 1)"
    CheckV "call: a piece given twice, by its fold", _
        ExpandTrimmed(twoMacro & "(two 1 2 (a 1) (A 2))"), _
        "refused: macro 'two': the piece 'a' is given twice (vla line 1)"
    CheckV "call: a word for a piece", _
        ExpandTrimmed(twoMacro & "(two 1 2 x)"), _
        "refused: macro 'two': 'x' stands after its positional arguments, where only its pieces go: a, b (vla line 1)"
    CheckV "call: a text for a piece", _
        ExpandTrimmed(twoMacro & "(two 1 2 ""x"")"), _
        "refused: macro 'two': '""x""' stands after its positional arguments, where only its pieces go: a, b (vla line 1)"
    CheckV "call: an empty list for a piece", _
        ExpandTrimmed(twoMacro & "(two 1 2 ())"), _
        "refused: macro 'two': '()' stands after its positional arguments, where only its pieces go: a, b (vla line 1)"
    CheckV "call: a list headed by a list", _
        ExpandTrimmed(twoMacro & "(two 1 2 ((a) 1))"), _
        "refused: macro 'two': '((a) 1)' stands after its positional arguments, where only its pieces go: a, b (vla line 1)"
    CheckV "call: a list headed by a text", _
        ExpandTrimmed(twoMacro & "(two 1 2 (""a"" 1))"), _
        "refused: macro 'two': '(""a"" 1)' stands after its positional arguments, where only its pieces go: a, b (vla line 1)"
    CheckV "call: the first piece left out", _
        ExpandTrimmed(twoMacro & "(two 1 2)"), _
        "refused: macro 'two': the piece 'a' has no default, and the call does not give it (vla line 1)"
    CheckV "call: the second piece left out", _
        ExpandTrimmed(twoMacro & "(two 1 2 (a 1))"), _
        "refused: macro 'two': the piece 'b' has no default, and the call does not give it (vla line 1)"
    CheckV "call: the macro as the call writes it", _
        ExpandTrimmed(twoMacro & "(TWO 1 2 (x 3))"), _
        "refused: macro 'TWO': '(x 3)' stands after its positional arguments, where only its pieces go: a, b (vla line 1)"
    CheckV "call: a piece left out before a default is read", _
        ExpandRefusalId("(defmacro (m (a (car ""t"")) (b)) (f a b)) (m)"), "vla-macro-piece-missing"
    CheckV "call: too few for a macro with pieces", _
        ExpandTrimmed(ruleMacro & "(rule)"), _
        "refused: macro 'rule' expects at least 1 argument(s), got 0"

    ' --- the line a call's refusal names.
    CheckV "line: the call's own", _
        ExpandTrimmed(needMacro & vbLf & "(need)"), _
        "refused: macro 'need': the piece 'sheet' has no default, and the call does not give it (vla line 3)"
    CheckV "line: a begin's element", _
        ExpandTrimmed(needMacro & "(begin" & vbLf & "  (need (x 1)))"), _
        "refused: macro 'need': '(x 1)' stands after its positional arguments, where only its pieces go: sheet (vla line 3)"
    CheckV "line: in a formula", _
        ExpandTrimmed(needMacro & "(formula-expand" & vbLf & "  (if (need) 1 0))"), _
        "refused: macro 'need': the piece 'sheet' has no default, and the call does not give it (vla line 3)"
    CheckV "line: in a define's form", _
        ExpandTrimmed(needMacro & "(define b (need))" & vbLf & vbLf & "b"), _
        "refused: macro 'need': the piece 'sheet' has no default, and the call does not give it (vla line 2)"
    CheckV "line: none for a call a template writes", _
        ExpandTrimmed(needMacro & "(defmacro (t) (need))" & vbLf & "(t)"), _
        "refused: macro 'need': the piece 'sheet' has no default, and the call does not give it"
    CheckV "line: none for a call a quasiquote writes", _
        ExpandTrimmed(needMacro & "(defmacro (t) (quasiquote (need)))" & vbLf & "(t)"), _
        "refused: macro 'need': the piece 'sheet' has no default, and the call does not give it"
    CheckV "line: none for a call a cons rebuilds", _
        ExpandTrimmed(needMacro & "(defmacro (t & c) (cons (car (car c)) (cdr (car c))))" & vbLf & "(t (need))"), _
        "refused: macro 'need': the piece 'sheet' has no default, and the call does not give it"
    CheckV "line: none for a call a loop writes", _
        ExpandTrimmed(needMacro & "(each (x (quote (1))) (need))"), _
        "refused: macro 'need': the piece 'sheet' has no default, and the call does not give it"
    CheckV "line: a given piece's call keeps its own", _
        ExpandTrimmed(needMacro & outerMacro & "(outer" & vbLf & "  (inner (need)))"), _
        "refused: macro 'need': the piece 'sheet' has no default, and the call does not give it (vla line 4)"
    CheckV "line: a default's call names none", _
        ExpandTrimmed(needMacro & outerMacro & "(outer)"), _
        "refused: macro 'need': the piece 'sheet' has no default, and the call does not give it"

    ' --- the record: the doc and the name read at items 4 and 5 as before.
    ExpandTrimmed "(defmacro (m (a 1)) ""the doc"" (f a)) (m)"
    CheckV "record: the doc reads as before", VlaMacroDoc("M"), "the doc"
    CheckV "record: apropos reads the name and the doc as before", _
        InStr(1, VlaAproposText("when"), "run the body when the test is true", vbTextCompare) > 0, True

    ' --- one pass: a piece bound, a default written, and neither walked.
    CheckV "one pass: a piece bound and no default walked", _
        OnePassRecord("(defmacro (m (a (g))) (h a)) (defmacro (g) 1) (m) (m (a (g)))"), "2: (h (g))" & vbCrLf & "(h (g))"
    CheckV "one pass: a refusal names the call's line", _
        OnePassRecord("(defmacro (m (a)) a)" & vbLf & "(m)"), _
        "refused: macro 'm': the piece 'a' has no default, and the call does not give it (vla line 2)"
End Sub

' VLA.10: the fill's own place as a word - a binding and its read, a verb over it, a
' reference moved, the binding's extent, a free word refused where it would be read,
' the words that mean one thing, a primitive over the word, every refusal by its id
' or its whole text, the stepper's frames and one pass. Each expected value is the
' port's record of the pin's source. scripts/expand_golden.txt holds the same cases'
' whole records to vla-lang's; these pins say what each one means. Then the wall's
' one condition, built as TestListopsConfluence is: VlaSelfDepth is 0 after every
' refusal (CheckSelfRefused), and siblings and a recursive hand-off keep each binding.
Private Sub TestSelfForms()
    Dim ruleMacro As String, runningMacro As String, aboveMacro As String, aroundMacro As String, bothMacro As String, twinMacro As String, rulesMacro As String, onMacro As String
    ruleMacro = "(defmacro (rule sheet range expression) (bind-expand ((self (ref sheet (first-cell-expand (ref sheet range))))) (formula sheet range (formula-expand expression)))) "
    runningMacro = "(defmacro (running event) (+ (last self) event)) "
    aboveMacro = "(defmacro (above at) (offset-expand at -1 0)) "
    aroundMacro = "(defmacro (around at radius) (offset-expand at (-expand 0 radius) (-expand 0 radius) (+expand (*expand radius 2) 1) (+expand (*expand radius 2) 1))) "
    bothMacro = "(defmacro (both first-verb second-verb) (begin first-verb second-verb)) "
    twinMacro = "(defmacro (twin) (last self)) "
    rulesMacro = "(defmacro (rules sheet & entries) (quote-if (null? entries) (begin) (begin (rule sheet (car (car entries)) (car (cdr (car entries)))) (quasiquote (rules (unquote sheet) (unquote-splicing (cdr entries))))))) "
    onMacro = "(defmacro (on sheet & forms) (quote-if (null? forms) (begin) (begin (cons (car (car forms)) (cons sheet (cdr (car forms)))) (quasiquote (on (unquote sheet) (unquote-splicing (cdr forms))))))) "

    ' --- a binding and its read: the word, by the fold, where it stands as an expression.
    CheckV "self: a binding's read through last", _
        ExpandTrimmed("(bind-expand ((self Screen!B2)) (formula-expand (last self)))"), """=Screen.last!B2"""
    CheckV "self: a quoted sheet", _
        ExpandTrimmed("(bind-expand ((self (ref ""Q1 Data"" ""B2""))) (formula-expand (last self)))"), """='Q1 Data.last'!B2"""
    CheckV "self: the word folds", _
        ExpandTrimmed("(bind-expand ((SELF Screen!B2)) (formula-expand (last SeLf)))"), """=Screen.last!B2"""
    CheckV "self: bare, its reference", _
        ExpandTrimmed("(bind-expand ((self Screen!B2)) (formula-expand self))"), """=Screen!B2"""
    CheckV "self: a row's two fields", _
        ExpandTrimmed("(bind-expand ((self Screen!B2)) (cell (sheet-expand self) (range-expand self) 1))"), "(cell ""Screen"" ""B2"" 1)"
    CheckV "self: its first cell", _
        ExpandTrimmed("(bind-expand ((self Screen!B2)) (first-cell-expand self))"), """B2"""
    CheckV "self: a define's word for a value", _
        ExpandTrimmed("(define stop State!B12) (bind-expand ((self stop)) (formula-expand (last self)))"), "(begin)" & vbCrLf & """=State.last!B12"""
    CheckV "self: a macro's call for a value", _
        ExpandTrimmed("(defmacro (home) Screen!B2) (bind-expand ((self (home))) (formula-expand (last self)))"), """=Screen.last!B2"""
    CheckV "self: a mark on its value", _
        ExpandTrimmed("(bind-expand ((self (absolute Screen!B2))) (formula-expand (last self)))"), """=Screen.last!$B$2"""
    CheckV "self: several forms are one begin", _
        ExpandTrimmed("(bind-expand ((self Screen!B2)) (cell ""S"" ""A1"" 1) (formula-expand (last self)))"), "(begin (cell ""S"" ""A1"" 1) ""=Screen.last!B2"")"
    CheckV "self: a binding in a statement", _
        ExpandTrimmed("(bind-expand ((self Screen!B2)) (set! x (formula-expand (last self))))"), "(set! x ""=Screen.last!B2"")"
    CheckV "self: a binding in an expression", _
        ExpandTrimmed("(formula-expand (+ 1 (bind-expand ((self A!B2)) (last self))))"), """=1+A.last!B2"""
    CheckV "self: a program's word is replaced inside a binding", _
        ExpandTrimmed("(bind-expand ((self Screen!B2)) (debug-print self))"), "(debug-print Screen!B2)"
    CheckV "self: a head is no word", _
        ExpandTrimmed("(bind-expand ((self A!B2)) (formula-expand (self 1)))"), """=SELF(1)"""
    CheckV "self: a text is no word", _
        ExpandTrimmed("(bind-expand ((self A!B2)) (formula-expand ""self""))"), """=\""self\"""""
    CheckV "self: a quote is no word", _
        ExpandTrimmed("(bind-expand ((self A!B2)) (quote self))"), "(quote self)"
    CheckV "self: ref writes a name so spelled", _
        ExpandTrimmed("(bind-expand ((self A!B2)) (formula-expand (ref ""self"")))"), """=self"""

    ' --- a verb binds its range's first cell, and a verb is an expression over it.
    CheckV "verb: a fill's first cell", _
        ExpandTrimmed(ruleMacro & "(rule ""Screen"" ""B2:K11"" (last self))"), "(formula ""Screen"" ""B2:K11"" ""=Screen.last!B2"")"
    CheckV "verb: one cell", _
        ExpandTrimmed(ruleMacro & "(rule ""Tally"" ""B16"" (+ (last self) Input!B16))"), "(formula ""Tally"" ""B16"" ""=Tally.last!B16+Input!B16"")"
    CheckV "verb: a range written backwards", _
        ExpandTrimmed(ruleMacro & "(rule ""Screen"" ""K11:B2"" (last self))"), "(formula ""Screen"" ""K11:B2"" ""=Screen.last!B2"")"
    CheckV "verb: a quoted sheet", _
        ExpandTrimmed(ruleMacro & "(rule ""Q1 Data"" ""B2:K11"" (last self))"), "(formula ""Q1 Data"" ""B2:K11"" ""='Q1 Data.last'!B2"")"
    CheckV "verb: an expression macro reads the verb's place", _
        ExpandTrimmed(ruleMacro & runningMacro & "(rule ""Tally"" ""B16"" (running Input!B16))"), "(formula ""Tally"" ""B16"" ""=Tally.last!B16+Input!B16"")"
    CheckV "verb: Life's neighbors", _
        ExpandTrimmed(ruleMacro & aroundMacro & "(rule ""Screen"" ""B2:LG199"" (- (sum (last (around self 1))) (last self)))"), "(formula ""Screen"" ""B2:LG199"" ""=SUM(Screen.last!A1:C3)-Screen.last!B2"")"
    CheckV "verb: the sound card's row above", _
        ExpandTrimmed(ruleMacro & aboveMacro & "(rule ""Screen"" ""A2:AV24"" (last (above self)))"), "(formula ""Screen"" ""A2:AV24"" ""=Screen.last!A1"")"
    CheckSelfRefused "verb: a verb inside a verb stays refused", _
        ruleMacro & "(rule ""S"" ""B1"" (+ (rule ""S"" ""B2"" 1) 1))", "vla-formula-expand-nested"
    CheckSelfRefused "verb: a whole column at the verb", _
        ruleMacro & "(rule ""S"" ""A:A"" 1)", "vla-reference-whole-line"

    ' --- a reference moved, as Excel's OFFSET moves it.
    CheckV "offset: a cell", _
        ExpandTrimmed("(formula-expand (offset-expand Tally!B2 1 2))"), """=Tally!D3"""
    CheckV "offset: up and left", _
        ExpandTrimmed("(formula-expand (offset-expand Tally!C3 -1 -2))"), """=Tally!A2"""
    CheckV "offset: a range keeps its size", _
        ExpandTrimmed("(formula-expand (offset-expand Tally!B2:E10 1 1))"), """=Tally!C3:F11"""
    CheckV "offset: a height and a width", _
        ExpandTrimmed("(formula-expand (offset-expand Screen!B2 -1 -1 3 3))"), """=Screen!A1:C3"""
    CheckV "offset: one by one is a cell", _
        ExpandTrimmed("(formula-expand (offset-expand Screen!B2 1 1 1 1))"), """=Screen!C3"""
    CheckV "offset: a size from a backward range's top-left", _
        ExpandTrimmed("(formula-expand (offset-expand Tally!E10:B2 0 0 2 2))"), """=Tally!B2:C3"""
    CheckV "offset: a backward range, corner by corner", _
        ExpandTrimmed("(formula-expand (offset-expand Tally!E10:B2 1 1))"), """=Tally!F11:C3"""
    CheckV "offset: each corner's marks", _
        ExpandTrimmed("(formula-expand (offset-expand Tally!$B2:C$3 1 1))"), """=Tally!$C3:D$4"""
    CheckV "offset: a size takes the top-left's marks", _
        ExpandTrimmed("(formula-expand (offset-expand Tally!$B$2 0 0 2 2))"), """=Tally!$B$2:$C$3"""
    CheckV "offset: no sheet stays no sheet", _
        ExpandTrimmed("(formula-expand (offset-expand B2 1 0))"), """=B3"""
    CheckV "offset: a quoted sheet", _
        ExpandTrimmed("(formula-expand (offset-expand (ref ""Q1 Data"" ""B2"") 1 0))"), """='Q1 Data'!B3"""
    CheckV "offset: a twin", _
        ExpandTrimmed("(formula-expand (offset-expand (last Stay!C2) 1 1))"), """=Stay.last!D3"""
    CheckV "offset: a mark", _
        ExpandTrimmed("(formula-expand (offset-expand (absolute Stay!C2) 1 1))"), """=Stay!$D$3"""
    CheckV "offset: its answer a ref", _
        ExpandTrimmed("(offset-expand Tally!B2 1 0)"), "(ref ""Tally"" ""B3"")"
    CheckV "offset: last reads it", _
        ExpandTrimmed("(formula-expand (last (offset-expand Stay!C2 1 1)))"), """=Stay.last!D3"""
    CheckV "offset: a mark reads it", _
        ExpandTrimmed("(formula-expand (absolute-column (offset-expand Stay!C2 0 -1)))"), """=Stay!$B2"""
    CheckV "offset: the walk's forms read it", _
        ExpandTrimmed("(cell (sheet-expand (offset-expand Tally!B2 1 0)) (range-expand (offset-expand Tally!B2 1 0)) (first-cell-expand (offset-expand Tally!B2:C3 1 0)))"), "(cell ""Tally"" ""B3"" ""B3"")"
    CheckV "offset: a define's word for a reference", _
        ExpandTrimmed("(define stop State!B12) (formula-expand (offset-expand stop 1 0))"), "(begin)" & vbCrLf & """=State!B13"""
    CheckV "offset: a define's word for a number", _
        ExpandTrimmed("(define rows 2) (formula-expand (offset-expand Tally!B2 rows 0))"), "(begin)" & vbCrLf & """=Tally!B4"""
    CheckV "offset: a macro's call for a number", _
        ExpandTrimmed("(defmacro (one-down) 1) (formula-expand (offset-expand Tally!B2 (one-down) 0))"), """=Tally!B3"""
    CheckV "offset: a template's arithmetic", _
        ExpandTrimmed(aroundMacro & "(formula-expand (around Screen!C3 2))"), """=Screen!A1:E5"""
    CheckV "offset: a statement a macro set aside before it", _
        ExpandTrimmed("(defmacro (m) (debug-print 1) (offset-expand Tally!B2 1 0)) (m)"), "(begin (debug-print 1) (ref ""Tally"" ""B3""))"
    CheckV "offset: to the sheet's last cell", _
        ExpandTrimmed("(formula-expand (offset-expand Tally!A1 1048575 16383))"), """=Tally!XFD1048576"""
    CheckV "offset: past the top, by its text", _
        ExpandTrimmed("(offset-expand Tally!B2 -2 0)"), "refused: offset-expand: a row is a whole number from 1 to 1048576, got '0'"
    CheckV "offset: past the left, by its text", _
        ExpandTrimmed("(offset-expand Tally!B2 0 -2)"), "refused: offset-expand: a column is a whole number from 1 to 16384, got '0'"
    CheckV "offset: a size past the bottom, by its text", _
        ExpandTrimmed("(offset-expand Tally!A1048576 0 0 2 1)"), "refused: offset-expand: a row is a whole number from 1 to 1048576, got '1048577'"
    CheckV "offset: a size past any sheet, by its text", _
        ExpandTrimmed("(offset-expand Tally!A1 0 0 99999999999999999999999 1)"), "refused: offset-expand: a row is a whole number from 1 to 1048576, got '1E+23'"
    CheckSelfRefused "offset: a row before a column", _
        "(offset-expand Tally!B2 -9 -9)", "vla-address-expand-row"
    CheckSelfRefused "offset: a whole column", _
        "(offset-expand Tally!A:A 0 1)", "vla-reference-whole-line"
    CheckSelfRefused "offset: a whole row", _
        "(offset-expand Tally!3:3 1 0)", "vla-reference-whole-line"
    CheckV "offset: too few arguments, by its text", _
        ExpandTrimmed("(offset-expand Tally!B2 1)"), "refused: offset-expand: write (offset-expand reference rows columns), or (offset-expand reference rows columns height width) - got 2 argument(s)"
    CheckSelfRefused "offset: a height alone", _
        "(offset-expand Tally!B2 1 1 2)", "vla-offset-expand-arity"
    CheckSelfRefused "offset: a text for a number", _
        "(offset-expand Tally!B2 ""1"" 0)", "vla-arith-expand-not-number-value"
    CheckSelfRefused "offset: a word for a number", _
        "(offset-expand Tally!B2 rows 0)", "vla-arith-expand-not-number-value"
    CheckSelfRefused "offset: a fraction", _
        "(offset-expand Tally!B2 1.5 0)", "vla-arith-expand-not-whole"
    CheckSelfRefused "offset: a list for a number", _
        "(offset-expand Tally!B2 (+ 1 1) 0)", "vla-arith-expand-not-number-list"
    CheckV "offset: a size of zero, by its text", _
        ExpandTrimmed("(offset-expand Tally!B2 0 0 0 1)"), "refused: offset-expand: a height and a width are whole numbers from 1, got '0'"
    CheckSelfRefused "offset: a name", _
        "(offset-expand stop 1 0)", "vla-reference-expected"
    CheckSelfRefused "offset: a text", _
        "(offset-expand ""B2"" 1 0)", "vla-reference-expected"
    CheckSelfRefused "offset: its numbers before its reference", _
        "(offset-expand ""B2"" ""x"" 0)", "vla-arith-expand-not-number-value"
    CheckSelfRefused "offset: a whole line before a size", _
        "(offset-expand Tally!A:A 0 0 0 0)", "vla-reference-whole-line"
    CheckSelfRefused "offset: a size before a corner", _
        "(offset-expand Tally!B2 -9 0 0 1)", "vla-offset-expand-size"

    ' --- the extent: the body to its fixpoint inside, an inner binding hiding the outer.
    CheckV "extent: an inner hides the outer, which stands again", _
        ExpandTrimmed("(bind-expand ((self A!B2)) (formula-expand (last self)) (bind-expand ((self C!D4)) (formula-expand (last self))) (formula-expand (last self)))"), "(begin ""=A.last!B2"" ""=C.last!D4"" ""=A.last!B2"")"
    CheckV "extent: a value reads the outer", _
        ExpandTrimmed("(bind-expand ((self A!B2)) (bind-expand ((self (offset-expand self 1 0))) (formula-expand (last self))))"), """=A.last!B3"""
    CheckV "extent: a walk's siblings", _
        ExpandTrimmed(ruleMacro & rulesMacro & "(rules ""S"" (""B1"" (last self)) (""B2"" (last self)) (""B3"" self))"), "(begin" & vbCrLf & "    (formula ""S"" ""B1"" ""=S.last!B1"")" & vbCrLf & "    (formula ""S"" ""B2"" ""=S.last!B2"")" & vbCrLf & "    (formula ""S"" ""B3"" ""=S!B3"")" & vbCrLf & "    (begin))"
    CheckV "extent: on's siblings", _
        ExpandTrimmed(ruleMacro & onMacro & "(on ""S"" (rule ""B1"" (last self)) (rule ""B2"" (last self)))"), "(begin (formula ""S"" ""B1"" ""=S.last!B1"") (formula ""S"" ""B2"" ""=S.last!B2"") (begin))"
    CheckV "extent: a loop's siblings", _
        ExpandTrimmed(ruleMacro & "(each (at (quote (""B1"" ""B2""))) (rule ""S"" at (last self)))"), "(begin (formula ""S"" ""B1"" ""=S.last!B1"") (formula ""S"" ""B2"" ""=S.last!B2""))"
    CheckV "extent: a loop in a body", _
        ExpandTrimmed("(bind-expand ((self A!B2)) (each (n (quote (1 2))) (formula-expand (+ (last self) n))))"), "(begin ""=A.last!B2+1"" ""=A.last!B2+2"")"
    CheckV "extent: a loop among a body's forms", _
        ExpandTrimmed("(bind-expand ((self A!B2)) (cell ""A"" ""A1"" 1) (each (n (quote (1 2))) (cell ""A"" (range-expand self) n)))"), "(begin (cell ""A"" ""A1"" 1) (begin (cell ""A"" ""B2"" 1) (cell ""A"" ""B2"" 2)))"
    CheckV "extent: a macro-made begin as a body keeps its forms inside", _
        ExpandTrimmed("(defmacro (two) (debug-print (formula-expand (last self))) (formula-expand (+ (last self) 1))) (bind-expand ((self A!B2)) (two))"), "(begin (debug-print ""=A.last!B2"") ""=A.last!B2+1"")"
    CheckV "extent: a statement set aside before a binding", _
        ExpandTrimmed("(defmacro (m) (debug-print 1) (bind-expand ((self A!B2)) (formula-expand (last self)))) (m)"), "(begin (debug-print 1) ""=A.last!B2"")"
    CheckV "extent: a form set aside around a binding reads the outer", _
        ExpandTrimmed("(defmacro (m) (formula-expand (last self)) (bind-expand ((self C!D4)) (formula-expand (last self)))) (bind-expand ((self A!B2)) (m))"), "(begin ""=A.last!B2"" ""=C.last!D4"")"
    CheckSelfRefused "extent: and at no outer is free", _
        "(defmacro (m) (formula-expand (last self)) (bind-expand ((self C!D4)) (formula-expand (last self)))) (m)", "vla-self-free"
    CheckV "extent: a define's form read at each use", _
        ExpandTrimmed("(define me self) (bind-expand ((self A!B2)) (formula-expand (last me))) (bind-expand ((self C!D4)) (formula-expand (last me)))"), "(begin)" & vbCrLf & """=A.last!B2""" & vbCrLf & """=C.last!D4"""
    CheckV "extent: a rule by name reads where it stands", _
        ExpandTrimmed("(define neighbors-last (last (offset-expand self -1 -1 3 3))) (bind-expand ((self Screen!B2)) (formula-expand (sum neighbors-last))) (bind-expand ((self Screen!C3)) (formula-expand (sum neighbors-last)))"), "(begin)" & vbCrLf & """=SUM(Screen.last!A1:C3)""" & vbCrLf & """=SUM(Screen.last!B2:D4)"""
    CheckSelfRefused "extent: a define's self at no binding", _
        "(define me self) (formula-expand (last me))", "vla-self-free"
    CheckV "extent: a define in a body binds the forms after", _
        ExpandTrimmed("(bind-expand ((self A!B2)) (define me self)) (bind-expand ((self C!D4)) (formula-expand (last me)))"), "(begin)" & vbCrLf & """=C.last!D4"""
    CheckSelfRefused "extent: a define in a formula's binding", _
        "(formula-expand (bind-expand ((self A!B2)) (define me self)))", "vla-define-not-a-statement"
    CheckV "extent: a piece's default reads where the call stands", _
        ExpandTrimmed("(defmacro (twin-of (at self)) (last at)) (bind-expand ((self A!B2)) (formula-expand (twin-of)))"), """=A.last!B2"""
    CheckV "extent: the piece given", _
        ExpandTrimmed("(defmacro (twin-of (at self)) (last at)) (bind-expand ((self A!B2)) (formula-expand (twin-of (at Tally!B1))))"), """=Tally.last!B1"""
    CheckSelfRefused "extent: the default at no binding", _
        "(defmacro (twin-of (at self)) (last at)) (formula-expand (twin-of))", "vla-self-free"
    CheckV "extent: a parameter holding the word", _
        ExpandTrimmed(aboveMacro & "(bind-expand ((self A!B2)) (formula-expand (above self)))"), """=A!B1"""
    CheckV "extent: one macro, two bindings", _
        ExpandTrimmed(twinMacro & "(bind-expand ((self A!B2)) (formula-expand (twin))) (bind-expand ((self C!D4)) (formula-expand (twin)))"), """=A.last!B2""" & vbCrLf & """=C.last!D4"""
    CheckV "extent: self moved down a row at each level", _
        ExpandTrimmed("(defmacro (down n) (quote-if (=expand n 0) (formula-expand (last self)) (bind-expand ((self (offset-expand self 1 0))) (down (-expand n 1))))) (bind-expand ((self A!B2)) (down 20))"), """=A.last!B22"""

    ' --- a free word: refused where it would be read, and nowhere else.
    CheckSelfRefused "free: in a formula", _
        "(formula-expand (last self))", "vla-self-free"
    CheckSelfRefused "free: bare in a formula", _
        "(formula-expand (+ self 1))", "vla-self-free"
    CheckSelfRefused "free: a function's argument", _
        "(formula-expand (sum self 1))", "vla-self-free"
    CheckSelfRefused "free: a macro's result", _
        twinMacro & "(formula-expand (twin))", "vla-self-free"
    CheckSelfRefused "free: a lambda's parameter named self, a formula's name taken (VLA.11)", _
        "(formula-expand (lambda (self) (+ self 1)))", "vla-formula-name-taken"
    CheckSelfRefused "free: the sheet part", _
        "(sheet-expand self)", "vla-self-free"
    CheckSelfRefused "free: the range part", _
        "(range-expand self)", "vla-self-free"
    CheckSelfRefused "free: the range part through last", _
        "(range-expand (last self))", "vla-self-free"
    CheckSelfRefused "free: the first cell", _
        "(first-cell-expand self)", "vla-self-free"
    CheckSelfRefused "free: offset", _
        "(offset-expand self 1 0)", "vla-self-free"
    CheckSelfRefused "free: a binding that reads itself", _
        "(bind-expand ((self self)) (formula-expand (last self)))", "vla-self-free"
    CheckSelfRefused "free: a standalone branch goes unread in a binding", _
        "(bind-expand ((self A!B2)) (formula-expand (quote-if (null? (quote ())) self 1)))", "vla-self-free"
    CheckSelfRefused "free: a standalone branch's head goes unread", _
        "(bind-expand ((self A!B2)) (formula-expand (quote-if (null? (quote ())) (last self) 1)))", "vla-self-free"
    CheckSelfRefused "free: a standalone branch at no binding", _
        "(formula-expand (quote-if (null? (quote ())) self 1))", "vla-self-free"
    CheckV "free: a template's branch is expanded and reads it", _
        ExpandTrimmed("(defmacro (m) (quote-if (null? (quote ())) (last self) 1)) (bind-expand ((self A!B2)) (formula-expand (m)))"), """=A.last!B2"""
    CheckV "free: its text", _
        ExpandTrimmed("(formula-expand self)"), "refused: self: nothing reads it here - self is the place a verb writes, and it stands only inside (bind-expand ((self reference)) form ...), which a verb writes around its row"
    CheckV "free: a statement keeps the word", _
        ExpandTrimmed("(set! self 1)"), "(set! self 1)"
    CheckV "free: a procedure keeps the word", _
        ExpandTrimmed("(sub main () (dim self) (set! self 1) (debug-print self))"), "(sub main () (dim self) (set! self 1) (debug-print self))"
    CheckV "free: a row's field keeps the word", _
        ExpandTrimmed("(cell ""S"" ""A1"" self)"), "(cell ""S"" ""A1"" self)"
    CheckV "free: ref writes a name", _
        ExpandTrimmed("(formula-expand (ref ""self""))"), """=self"""

    ' --- one meaning: the table, and a parameter that hides the word.
    CheckSelfRefused "reserved: a define of the word", _
        "(define self A!B1)", "vla-define-name-reserved"
    CheckSelfRefused "reserved: a define of bind-expand", _
        "(define bind-expand A!B1)", "vla-define-name-reserved"
    CheckSelfRefused "reserved: a define of offset-expand", _
        "(define offset-expand A!B1)", "vla-define-name-reserved"
    CheckV "reserved: a macro of the word, by its text", _
        ExpandTrimmed("(defmacro (self) 1)"), "refused: defmacro 'self': 'self' is the place a verb writes and cannot be a macro name"
    CheckSelfRefused "reserved: a macro of bind-expand", _
        "(defmacro (bind-expand) 1)", "vla-defmacro-reserved-name"
    CheckSelfRefused "reserved: a macro of offset-expand", _
        "(defmacro (offset-expand) 1)", "vla-defmacro-reserved-name"
    CheckSelfRefused "reserved: a loop's name", _
        "(each (self (quote (1 2))) (debug-print self))", "vla-each-name-reserved"
    CheckSelfRefused "reserved: a counting loop's index", _
        "(each-index (self word (quote (a b)) 1) (debug-print word))", "vla-each-name-reserved"
    CheckSelfRefused "reserved: a piece's word", _
        "(defmacro (m (self A!B1)) (last self)) (m)", "vla-defmacro-piece-reserved"
    CheckV "reserved: a parameter hides the word", _
        ExpandTrimmed("(defmacro (m self) (formula-expand (last self))) (m Tally!B1)"), """=Tally.last!B1"""
    CheckV "reserved: and hides a binding", _
        ExpandTrimmed("(defmacro (m self) (formula-expand (last self))) (bind-expand ((self A!B2)) (m Tally!B1))"), """=Tally.last!B1"""
    CheckV "reserved: a rest hides it", _
        ExpandTrimmed("(defmacro (m & self) (f self)) (m 1 2)"), "(f 1 2)"
    CheckV "reserved: its binding declares the word, the parameter's value its place", _
        ExpandTrimmed("(defmacro (m self) (bind-expand ((self self)) (formula-expand (last self)))) (m Tally!B1)"), """=Tally.last!B1"""

    ' --- a primitive that reads a word's text, and the ones that carry it as data.
    CheckV "primitive: &expand, by its text", _
        ExpandTrimmed("(&expand ""x"" self)"), "refused: &expand takes its arguments as data, and self is read only where a form stands as an expression - write the words over it, such as (offset-expand self rows columns), or (range-expand self) where a row's field wants its address"
    CheckSelfRefused "primitive: characters-expand", _
        "(characters-expand self)", "vla-self-in-a-primitive"
    CheckSelfRefused "primitive: row-expand", _
        "(row-expand self)", "vla-self-in-a-primitive"
    CheckSelfRefused "primitive: column-expand", _
        "(column-expand self)", "vla-self-in-a-primitive"
    CheckSelfRefused "primitive: symbol", _
        "(symbol self ""x"")", "vla-self-in-a-primitive"
    CheckSelfRefused "primitive: in a template, bound", _
        "(defmacro (row-of at) (row-expand at)) (bind-expand ((self A!B2)) (formula-expand (row-of self)))", "vla-self-in-a-primitive"
    CheckSelfRefused "primitive: in any case", _
        "(row-expand SELF)", "vla-self-in-a-primitive"
    CheckSelfRefused "primitive: quoted", _
        "(&expand (quote self))", "vla-self-in-a-primitive"
    CheckV "primitive: a text so spelled", _
        ExpandTrimmed("(&expand ""self"")"), """self"""
    CheckV "primitive: a word fused from a text so spelled", _
        ExpandTrimmed("(symbol ""self"" ""-x"")"), "self-x"
    CheckV "primitive: data carried", _
        ExpandTrimmed("(car (quote (self 1))) (list? self) (cons self (quote (a))) (eq? self (quote self)) (equal? (quote (self)) (list self))"), "self" & vbCrLf & "false" & vbCrLf & "(self a)" & vbCrLf & "true" & vbCrLf & "true"

    ' --- a binding's shape, its word and its value, in one order.
    CheckV "shape: no form, by its text", _
        ExpandTrimmed("(bind-expand ((self A!B2)))"), "refused: bind-expand: write (bind-expand ((word reference) ...) form ...), a list of bindings, each a word and the one cell it stands for, and at least one form after it - got (bind-expand ((self A!B2)))"
    CheckSelfRefused "shape: an atom", _
        "(bind-expand self (formula-expand 1))", "vla-bind-expand-shape"
    CheckSelfRefused "shape: no binding", _
        "(bind-expand () (formula-expand 1))", "vla-bind-expand-shape"
    CheckSelfRefused "shape: an entry that is an atom", _
        "(bind-expand (self) (formula-expand 1))", "vla-bind-expand-shape"
    CheckSelfRefused "shape: an entry of one form", _
        "(bind-expand ((self)) (formula-expand 1))", "vla-bind-expand-shape"
    CheckSelfRefused "shape: an entry of three forms", _
        "(bind-expand ((self A!B2 A!B3)) (formula-expand 1))", "vla-bind-expand-shape"
    CheckSelfRefused "shape: a text for a word", _
        "(bind-expand ((""self"" A!B2)) (formula-expand 1))", "vla-bind-expand-shape"
    CheckSelfRefused "shape: a list for a word", _
        "(bind-expand (((self) A!B2)) (formula-expand 1))", "vla-bind-expand-shape"
    CheckV "word: another word is bound (VLA.21)", _
        ExpandTrimmed("(bind-expand ((stop A!B2)) (formula-expand (last stop)))"), """=A.last!B2"""
    CheckSelfRefused "word: self bound twice (VLA.21)", _
        "(bind-expand ((self A!B2) (self C!D4)) (formula-expand (last self)))", "vla-bind-expand-word"
    CheckV "word: self beside another word (VLA.21)", _
        ExpandTrimmed("(bind-expand ((self A!B2) (stop C!D4)) (formula-expand (last self)))"), """=A.last!B2"""
    CheckV "value: a range, by its text", _
        ExpandTrimmed("(bind-expand ((self A!B2:C3)) (formula-expand (last self)))"), "refused: bind-expand: self is one cell on a sheet, and 'A!B2:C3' is a range - a fill binds its first cell, (first-cell-expand reference)"
    CheckV "value: a whole column, by its text", _
        ExpandTrimmed("(bind-expand ((self A!B:B)) (formula-expand (last self)))"), "refused: bind-expand: self is one cell on a sheet, and 'A!B:B' is a whole column - a fill binds its first cell, (first-cell-expand reference)"
    CheckV "value: a whole row, by its text", _
        ExpandTrimmed("(bind-expand ((self A!3:3)) (formula-expand (last self)))"), "refused: bind-expand: self is one cell on a sheet, and 'A!3:3' is a whole row - a fill binds its first cell, (first-cell-expand reference)"
    CheckSelfRefused "value: no sheet", _
        "(bind-expand ((self B2)) (formula-expand (last self)))", "vla-reference-no-sheet"
    CheckSelfRefused "value: a text", _
        "(bind-expand ((self ""B2"")) (formula-expand (last self)))", "vla-reference-expected"
    CheckSelfRefused "value: a name", _
        "(bind-expand ((self stop)) (formula-expand (last stop)))", "vla-reference-expected"
    CheckSelfRefused "value: a span", _
        "(bind-expand ((self Jan:Dec!A1)) (formula-expand 1))", "vla-reference-expected"
    CheckSelfRefused "value: before its body", _
        "(bind-expand ((self (range-expand ""x""))) (formula-expand (no-such-function-name 1)))", "vla-reference-expected"
    CheckSelfRefused "value: a binding that never ends stops at the depth", _
        "(defmacro (forever) (bind-expand ((self A!B2)) (forever))) (forever)", "vla-form-too-deep"

    ' --- the stepper: each form of the walk stands at a spent budget (found while scoping).
    CheckV "stepper: formula-expand stands, a macro unfired", _
        SelfStepFrame("(defmacro (my-m) (+ 1 2)) (formula-expand (my-m))", 0), "(formula-expand (my-m))"
    CheckV "stepper: a part stands", _
        SelfStepFrame("(defmacro (m) Sheet1!B2) (range-expand (m))", 0), "(range-expand (m))"
    CheckV "stepper: the first cell stands", _
        SelfStepFrame("(defmacro (m) Sheet1!B2:C3) (first-cell-expand (m))", 0), "(first-cell-expand (m))"
    CheckV "stepper: offset stands", _
        SelfStepFrame("(defmacro (m) 1) (offset-expand A!B2 (m) 0)", 0), "(offset-expand A!B2 (m) 0)"
    CheckV "stepper: a binding stands, a macro in its value", _
        SelfStepFrame("(defmacro (m) A!B2) (bind-expand ((self (m))) (formula-expand (last self)))", 0), "(bind-expand ((self (m))) (formula-expand (last self)))"
    CheckV "stepper: a verb's first frame", _
        SelfStepFrame(ruleMacro & runningMacro & "(rule ""Tally"" ""B1"" (running Input!B1))", 0), "(rule ""Tally"" ""B1"" (running Input!B1))"
    CheckV "stepper: its second", _
        SelfStepFrame(ruleMacro & runningMacro & "(rule ""Tally"" ""B1"" (running Input!B1))", 1), "(bind-expand" & vbCrLf & "    ((self (ref ""Tally"" (first-cell-expand (ref ""Tally"" ""B1"")))))" & vbCrLf & "    (formula ""Tally"" ""B1"" (formula-expand (running Input!B1))))"
    CheckV "stepper: a read inside a macro left unfired", _
        SelfStepFrame("(defmacro (a) 1) (defmacro (m x) x) (bind-expand ((self A!B2)) (formula-expand (+ (a) (m self))))", 1), "(formula-expand (+ 1 (m A!B2)))"
    CheckV "stepper: a binding reached after the last application stands whole", _
        SelfStepFrame("(defmacro (m x) x) (defmacro (n) (bind-expand ((self A!B2)) (formula-expand (m self)))) (n)", 1), "(bind-expand ((self A!B2)) (formula-expand (m self)))"

    ' --- one pass: the form walked as a list, and no word replaced.
    CheckV "one pass: a binding walked as a list", _
        OnePassRecord("(defmacro (m) (last self)) (bind-expand ((self (m))) (formula-expand (m)))"), "2: (bind-expand ((self (last self))) (formula-expand (last self)))"

    ' --- the wall's condition: a refusal leaves no place bound, and the next form
    ' reads none, each read before the next expansion's own reset.
    CheckSelfRefused "depth: a refusal in a body", _
        "(bind-expand ((self A!B2)) (formula-expand (no-such-function-name 1)))", "vla-formula-head-not-a-function"
    CheckV "depth: and formula-expand is not left open", ExpandTrimmed("(formula-expand 1)"), """=1"""
    CheckSelfRefused "depth: and the next form reads no stale place", _
        "(formula-expand (last self))", "vla-self-free"
    CheckSelfRefused "depth: a refusal in a body's second form", _
        "(bind-expand ((self A!B2)) (cell ""A"" ""A1"" 1) (range-expand ""x""))", "vla-reference-expected"
    CheckSelfRefused "depth: two bindings deep", _
        "(bind-expand ((self A!B2)) (bind-expand ((self C!D4)) (row-expand self)))", "vla-self-in-a-primitive"
    CheckSelfRefused "depth: a third binding's value, with two open", _
        "(bind-expand ((self A!B2)) (bind-expand ((self C!D4)) (bind-expand ((self B7)) 1)))", "vla-reference-no-sheet"
    CheckSelfRefused "depth: a verb inside a verb, a binding open in a formula", _
        ruleMacro & "(rule ""S"" ""B1"" (rule ""S"" ""B2"" 1))", "vla-formula-expand-nested"
    CheckSelfRefused "depth: a set-aside form refused after an inner pop", _
        "(defmacro (m) (range-expand ""x"") (bind-expand ((self C!D4)) 1)) (bind-expand ((self A!B2)) (m))", "vla-reference-expected"
    CheckV "depth: and on the way out that succeeds", _
        ExpandTrimmed("(bind-expand ((self A!B2)) (bind-expand ((self C!D4)) 1))") & " at depth " & VlaSelfDepth(), "1 at depth 0"

    ' --- LISTOPS-CONFLUENCE, as TestListopsConfluence proves it: two independent
    ' 50-deep chains brought together as siblings by one macro, each ending in self
    ' under its own binding, in either order; and a value threaded through one chain
    ' that hands off into a second, its binding and its value arriving uncorrupted.
    Dim i As Long, chainLen As Long
    chainLen = 50
    Dim chains As String
    For i = 0 To chainLen - 2
        chains = chains & "(defmacro (stepC" & i & ") (stepC" & (i + 1) & ")) "
        chains = chains & "(defmacro (stepD" & i & ") (stepD" & (i + 1) & ")) "
    Next
    chains = chains & "(defmacro (stepC" & (chainLen - 1) & ") (formula-expand (last self))) "
    chains = chains & "(defmacro (stepD" & (chainLen - 1) & ") (formula-expand (last self))) "
    chains = chains & bothMacro
    Dim boundC As String, boundD As String
    boundC = "(bind-expand ((self A!B2)) (stepC0))"
    boundD = "(bind-expand ((self C!D4)) (stepD0))"
    CheckV "confluence: two 50-deep chains as siblings, each its own place", _
        ExpandTrimmed(chains & "(both " & boundC & " " & boundD & ")"), "(begin ""=A.last!B2"" ""=C.last!D4"")"
    CheckV "confluence: swapping the siblings swaps the rows, cleanly", _
        ExpandTrimmed(chains & "(both " & boundD & " " & boundC & ")"), "(begin ""=C.last!D4"" ""=A.last!B2"")"
    Dim halfLen As Long
    halfLen = 25
    Dim handing As String
    For i = 0 To halfLen - 2
        handing = handing & "(defmacro (stepA" & i & " tag) (stepA" & (i + 1) & " tag)) "
        handing = handing & "(defmacro (stepB" & i & " tag) (stepB" & (i + 1) & " tag)) "
    Next
    handing = handing & "(defmacro (stepA" & (halfLen - 1) & " tag) (stepB0 tag)) "
    handing = handing & "(defmacro (stepB" & (halfLen - 1) & " tag) (f tag (formula-expand (last self)))) "
    CheckV "confluence: a recursive verb handing off into another keeps its binding and its value", _
        ExpandTrimmed(handing & "(bind-expand ((self A!B2)) (stepA0 ""PAYLOAD""))"), "(f ""PAYLOAD"" ""=A.last!B2"")"
End Sub

' VLA.10: a pin of a refusal by its id, and of the wall's one condition: the stack
' empty at the refusal's exit, read before the next expansion's own reset.
Private Sub CheckSelfRefused(ByVal name As String, ByVal source As String, ByVal wantId As String)
    Dim gotId As String
    gotId = ExpandRefusalId(source)
    CheckV name, gotId & " at depth " & VlaSelfDepth(), wantId & " at depth 0"
End Sub

' VLA.10: one frame of the stepper, its last break dropped, or "refused: " and the
' refusal's text, so that a frame the walk refuses fails its pin and not the suite.
Private Function SelfStepFrame(ByVal source As String, ByVal stepN As Long) As String
    Dim total As Long
    Dim t As String, d As String
    On Error GoTo refused
    t = VlaExpandStepText(source, stepN, total)
    If Right$(t, 2) = vbCrLf Then t = Left$(t, Len(t) - 2)
    SelfStepFrame = t
    Exit Function
refused:
    d = Err.Description
    On Error GoTo 0
    SelfStepFrame = "refused: " & d
End Function

' VLA.9: one pass under the prelude: the applications fired and the text, its
' last break dropped, or "refused: " and the refusal's text.
Private Function OnePassRecord(ByVal source As String) As String
    Dim fired As Long
    Dim t As String, d As String
    On Error GoTo refused
    t = VlaExpandText(source, False, fired)
    If Right$(t, 2) = vbCrLf Then t = Left$(t, Len(t) - 2)
    OnePassRecord = fired & ": " & t
    Exit Function
refused:
    d = Err.Description
    On Error GoTo 0
    OnePassRecord = "refused: " & d
End Function

' VLA.6: a text's last line, all of it when it has one line.
Private Function LastLineOf(ByVal t As String) As String
    Dim breakAt As Long
    breakAt = InStrRev(t, vbCrLf)
    If breakAt = 0 Then
        LastLineOf = t
    Else
        LastLineOf = Mid$(t, breakAt + 2)
    End If
End Function

' VLA.3: one form's expansion under the prelude, its last break dropped,
' or "refused: " and the refusal's text, so a pin that meets an
' unexpected refusal fails instead of stopping the suite.
Private Function ExpandTrimmed(ByVal source As String) As String
    Dim fired As Long
    Dim t As String, d As String
    On Error GoTo refused
    t = VlaExpandText(source, True, fired)
    If Right$(t, 2) = vbCrLf Then t = Left$(t, Len(t) - 2)
    ExpandTrimmed = t
    Exit Function
refused:
    d = Err.Description
    On Error GoTo 0
    ExpandTrimmed = "refused: " & d
End Function

' VLA.4: the id of the refusal an expansion raises, or "" when it expands.
Private Function ExpandRefusalId(ByVal source As String) As String
    Dim fired As Long
    Dim gotId As String
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    VlaExpandText source, True, fired
    If Err.Number <> 0 Then gotId = VLA_Messages.VlaLastRaisedMsgId()
    On Error GoTo 0
    ExpandRefusalId = gotId
End Function

' VLA.4: the formula syntax at expand time (formula-expand, FormulaSyntaxWrite)
' - the canonical spelling, the walk expanding the argument first, every
' refusal by its id, and the walk outside every formula-expand again after a
' refusal. scripts/expand_golden.txt holds the same cases' whole records to
' vla-lang's; these pins say what each one means.
Private Sub TestFormulaSyntax()
    CheckV "formula: a row's formula is written in the canonical spelling", _
        ExpandTrimmed("(formula ""Hustle"" ""B13"" (formula-expand (if (= B11 1) (+ Day.last!$B$3 $B$6) Hustle.last!B13)))"), _
        "(formula ""Hustle"" ""B13"" ""=IF(B11=1,Day.last!$B$3+$B$6,Hustle.last!B13)"")"
    CheckV "formula: the fewest parentheses Excel's precedence allows", _
        ExpandTrimmed("(formula-expand (f (+ 1 (* 2 3)) (* (+ 1 2) 3) (- (ref ""a"") (- (ref ""b"") (ref ""c""))) (- (ref ""a"") (ref ""b"") (ref ""c""))))"), _
        """=F(1+2*3,(1+2)*3,a-(b-c),a-b-c)"""
    CheckV "formula: a sign binds tighter than power, as in Excel", _
        ExpandTrimmed("(formula-expand (f (- (^ (ref ""x"") 2)) (^ (- (ref ""x"")) 2) (^ -2 2) (^ 2 3 2)))"), _
        """=F(-(x^2),-x^2,-2^2,2^3^2)"""
    CheckV "formula: a percent of a sign, and a sign of a percent", _
        ExpandTrimmed("(formula-expand (f (% -5) (- (% 5))))"), """=F((-5)%,-5%)"""
    CheckV "formula: #N/A before a / is parenthesized", _
        ExpandTrimmed("(formula-expand (/ (error ""#n/a"") (ref ""x"")))"), """=(#N/A)/x"""
    CheckV "formula: references in the canonical spelling", _
        ExpandTrimmed("(formula-expand (f a1 'Input'!b5 '2026'!A1 (ref ""Q1 Data"" ""c3"") (ref ""Input"" (address-expand 5 2))))"), _
        """=F(A1,Input!B5,'2026'!A1,'Q1 Data'!C3,Input!B5)"""
    CheckV "formula: truth values, errors and a name", _
        ExpandTrimmed("(formula-expand (f True (error ""#div/0!"") (ref ""Model"" ""Local"")))"), _
        """=F(TRUE,#DIV/0!,Model!Local)"""
    CheckV "formula: an alias reaches its form, and xor and type are Excel's", _
        ExpandTrimmed("(formula-expand (si (xor (type A1) 1) (lambda (y) (+ y 1)) 0))"), _
        """=IF(XOR(TYPE(A1),1),LAMBDA(y,y+1),0)"""
    CheckV "formula: a macro inside the expression fires before it is written", _
        ExpandTrimmed("(defmacro (edge cell twin) (and (= cell 1) (= twin 0)))" & vbLf & _
                      "(formula-expand (if (edge Input!B5 Input.last!B5) 1 0))"), _
        """=IF(AND(Input!B5=1,Input.last!B5=0),1,0)"""
    CheckV "formula: a template's parameters are filled in inside it", _
        ExpandTrimmed("(defmacro (rule sheet range expr) (formula sheet range (formula-expand expr)))" & vbLf & _
                      "(rule ""Board"" ""A1:B2"" (+ A1 1))"), _
        "(formula ""Board"" ""A1:B2"" ""=A1+1"")"

    CheckV "formula: tax-rate is no name, never renamed", ExpandRefusalId("(formula-expand tax-rate)"), "vla-formula-atom-unspelled"
    CheckV "formula: a keyword is no atom of a formula", ExpandRefusalId("(formula-expand (f :key 1))"), "vla-formula-atom-unspelled"
    CheckV "formula: &HFF is a number no formula spells", ExpandRefusalId("(formula-expand &HFF)"), "vla-formula-numeral-unspelled"
    CheckV "formula: a list is no function's name", ExpandRefusalId("(formula-expand ((lambda (x) x) 1))"), "vla-formula-head-not-a-function"
    CheckV "formula: a statement is refused", ExpandRefusalId("(formula-expand (set! x 1))"), "vla-formula-head-refused"
    CheckV "formula: VBA's own form is refused", ExpandRefusalId("(formula-expand (new x))"), "vla-formula-head-refused"
    CheckV "formula: an operator needs its operands", ExpandRefusalId("(formula-expand (+))"), "vla-formula-arity"
    CheckV "formula: not takes one argument", ExpandRefusalId("(formula-expand (not a b))"), "vla-formula-arity"
    CheckV "formula: an array constant, a row and rows (KERNEL.8)", _
        ExpandTrimmed("(formula-expand (sum (quote (1 2)) (quote ((1 ""a"") (true (error ""#n/a""))))))"), _
        """=SUM({1,2},{1,\""a\"";TRUE,#N/A})"""
    CheckV "formula: an array constant's rows are of one length", ExpandRefusalId("(formula-expand (quote ((1 2) (3))))"), "vla-formula-unsupported"
    CheckV "formula: : between two expressions (KERNEL.8)", _
        ExpandTrimmed("(formula-expand (sum (: a1 (index a:a 5))))"), """=SUM(A1:INDEX(A:A,5))"""
    CheckV "formula: a spill is outside this version", ExpandRefusalId("(formula-expand A1#)"), "vla-formula-unsupported"
    CheckV "formula: a lambda's parameters are names", ExpandRefusalId("(formula-expand (lambda ((x)) x))"), "vla-formula-lambda-params"
    CheckV "formula: ref names one reference", ExpandRefusalId("(formula-expand (ref ""Data"" ""A1+1""))"), "vla-formula-ref-invalid"
    CheckV "formula: a text holds at most 255 characters", ExpandRefusalId("(formula-expand """ & String$(256, "a") & """)"), "vla-formula-text-too-long"
    CheckV "formula: 255 characters are written", Len(ExpandTrimmed("(formula-expand """ & String$(255, "a") & """)")), 262
    CheckV "formula-expand takes one expression", ExpandRefusalId("(formula-expand)"), "vla-formula-expand-arity"
    CheckV "formula-expand inside another is refused", ExpandRefusalId("(formula-expand (+ (formula-expand A1) 1))"), "vla-formula-expand-nested"
    CheckV "formula-expand after a refusal stands outside every formula-expand again", _
        ExpandTrimmed("(formula-expand A1)"), """=A1"""
    CheckV "formula-expand is no argument of &expand", ExpandRefusalId("(&expand (formula-expand A1))"), "vla-expand-arg-is-list"
    CheckV "formula-expand is a reserved name", ExpandRefusalId("(defmacro (formula-expand x) x)"), "vla-defmacro-reserved-name"
End Sub

' VLA.17: (funcall f a ...) in the formula syntax, what f answers called with
' its arguments: a name by its name, and a call, a LAMBDA or a funcall where
' it is written, curried calls one after another; refused by id where there
' is no function, or one no formula calls. The port's tests hold the same
' strings (formula_syntax.rs).
Private Sub TestFormulaFuncall()
    CheckV "funcall: a name is called by its name", _
        ExpandTrimmed("(formula-expand (funcall sq 3))"), """=SQ(3)"""
    CheckV "funcall: a call is called where it is written", _
        ExpandTrimmed("(formula-expand (funcall (if (ref ""c"") (ref ""SQ"") (ref ""PLUS1"")) 5))"), """=IF(c,SQ,PLUS1)(5)"""
    CheckV "funcall: and a LAMBDA", _
        ExpandTrimmed("(formula-expand (funcall (lambda (x) (+ x 1)) 5))"), """=LAMBDA(x,x+1)(5)"""
    CheckV "funcall: curried, one call after another", _
        ExpandTrimmed("(formula-expand (funcall (funcall (make 3) 4) 5))"), """=MAKE(3)(4)(5)"""
    CheckV "funcall: of no argument", _
        ExpandTrimmed("(formula-expand (funcall (lambda () 42)))"), """=LAMBDA(42)()"""
    CheckV "funcall: an operand needs no parentheses", _
        ExpandTrimmed("(formula-expand (* 2 (funcall (if (ref ""c"") (ref ""SQ"") (ref ""PLUS1"")) 5)))"), """=2*IF(c,SQ,PLUS1)(5)"""
    CheckV "funcall: a LET's name called", _
        ExpandTrimmed("(formula-expand (let f (choose (ref ""k"") (ref ""SQ"") (ref ""PLUS1"")) (+ (funcall f 2) 1)))"), """=LET(f,CHOOSE(k,SQ,PLUS1),F(2)+1)"""
    CheckV "funcall: no function", ExpandRefusalId("(formula-expand (funcall))"), "vla-formula-arity"
    CheckV "funcall: a number is no function", ExpandRefusalId("(formula-expand (funcall 3 4))"), "vla-formula-head-not-a-function"
    CheckV "funcall: nor a text", ExpandRefusalId("(formula-expand (funcall ""sq"" 4))"), "vla-formula-head-not-a-function"
    CheckV "funcall: nor an operator", ExpandRefusalId("(formula-expand (funcall + 1 2))"), "vla-formula-head-not-a-function"
    CheckV "funcall: nor a sum", ExpandRefusalId("(formula-expand (funcall (+ a b) 1))"), "vla-formula-head-not-a-function"
    CheckV "funcall: nor an array", ExpandRefusalId("(formula-expand (funcall (quote (1 2)) 1))"), "vla-formula-head-not-a-function"
    CheckV "funcall: nor a reference", ExpandRefusalId("(formula-expand (funcall (ref ""Data"" ""A1"") 1))"), "vla-formula-head-not-a-function"
    CheckV "funcall: nor what IFERROR answers, which Excel calls nothing in place of", _
        ExpandRefusalId("(formula-expand (funcall (iferror SQ PLUS1) 3))"), "vla-formula-not-called-in-place"
End Sub

' ---------------------------------------------------------------------
'  COND.0: the tenth engine primitive, unifying the expand-time and
'  runtime halves of `cond` under one name (BETA_REARVIEW.md's own COND
'  entry - a first pass split them into two separate roadmap items that
'  both wanted the name `cond`, caught before either was built).
' ---------------------------------------------------------------------
Private Sub TestCond()
    Dim t As String
    Dim fired As Long

    ' --- expand-time folding: a test that resolves to true/false is
    '     folded immediately, the untaken branch never touched (proven
    '     the same way quote-if's own test already proves it - a branch
    '     that would raise if it were ever resolved).
    t = VlaExpandText("(cond (true (debug-print ""a"")) (false (car (quote ()))))", True, fired)
    CheckFrags "cond: a true clause folds immediately, the untaken clause never touched", t, Array("a")

    t = VlaExpandText("(cond (false (car (quote ()))) (true (debug-print ""b"")))", True, fired)
    CheckFrags "cond: a false clause is skipped, never resolved, the next clause tried", t, Array("b")

    ' --- the standalone case that broke the original naive defmacro-
    '     based attempt (BETA_REARVIEW.md's own COND entry history) - a
    '     compound LISTOPS test, called at the TOP LEVEL, no enclosing
    '     defmacro. This is the entire reason cond became an engine
    '     primitive instead of staying a prelude.vla macro.
    t = VlaExpandText("(cond ((null? (quote ())) (debug-print ""yes"")) (else (debug-print ""no"")))", True, fired)
    CheckFrags "cond: a compound LISTOPS test folds correctly when called standalone", t, Array("yes")

    t = VlaExpandText("(cond ((null? (quote (1))) (debug-print ""wrong"")) (else (debug-print ""right"")))", True, fired)
    CheckFrags "cond: falls through to else when no test matches", t, Array("right")

    ' --- runtime deferral: a genuine runtime expression (a real
    '     variable, not a literal) is spliced unresolved into a native
    '     if/then/else, evaluated at RUNTIME exactly like a hand-written
    '     `if` - real Lisp cond semantics for the traditional use.
    Dim vba1 As String, n1 As Long, d1 As String
    On Error Resume Next
    Err.Clear
    vba1 = VlaTranspile("(sub t () (dim x) (set! x 5) (cond ((> x 0) (debug-print ""pos"")) (else (debug-print ""nonpos""))))")
    n1 = Err.Number
    d1 = Err.Description
    On Error GoTo 0
    Report "cond: a runtime test defers to a native If/Else, never folded", _
           n1 = 0 And _
           InStr(1, vba1, "If (x > 0) Then", vbTextCompare) > 0 And _
           InStr(1, vba1, "Debug.Print ""pos""", vbTextCompare) > 0 And _
           InStr(1, vba1, "Else", vbTextCompare) > 0 And _
           InStr(1, vba1, "Debug.Print ""nonpos""", vbTextCompare) > 0, _
           "err: " & d1 & " / vba: " & Left$(vba1, 300)

    ' --- a later clause that DOES fold true gets hoisted straight into
    '     the enclosing else slot, not wrapped in another redundant
    '     `if` - no "If True Then" anywhere in the emitted VBA.
    Dim vba2 As String, n2 As Long, d2 As String
    On Error Resume Next
    Err.Clear
    vba2 = VlaTranspile("(sub t () (dim x) (set! x 5) (cond ((> x 0) (debug-print ""pos"")) (true (debug-print ""fallback""))))")
    n2 = Err.Number
    d2 = Err.Description
    On Error GoTo 0
    Report "cond: a later folded-true clause is hoisted into else, not re-wrapped", _
           n2 = 0 And _
           InStr(1, vba2, "If (x > 0) Then", vbTextCompare) > 0 And _
           InStr(1, vba2, "Debug.Print ""fallback""", vbTextCompare) > 0 And _
           InStr(1, vba2, "If True Then", vbTextCompare) = 0, _
           "err: " & d2 & " / vba: " & Left$(vba2, 300)

    ' --- no match and no else: expands to (begin), a deliberate no-op,
    '     not an error - matches walk-rows's own base-case convention.
    Dim vba3 As String, n3 As Long, d3 As String
    On Error Resume Next
    Err.Clear
    vba3 = VlaTranspile("(sub t () (cond (false (debug-print ""a""))))")
    n3 = Err.Number
    d3 = Err.Description
    On Error GoTo 0
    Report "cond: no match and no else is a silent no-op, never an error", _
           n3 = 0 And InStr(1, vba3, "Debug.Print", vbTextCompare) = 0, _
           "err: " & d3 & " / vba: " & Left$(vba3, 300)

    t = VlaExpandText("(cond)", True, fired)
    CheckFrags "cond: zero clauses also expands to (begin), not an error", t, Array("begin")

    ' --- strictness: a misplaced else, and a malformed clause, both
    '     raise loudly - the strictness-over-smoothing value this
    '     project holds everywhere else.
    CheckExpandErr "cond: a misplaced 'else' (not last) raises", _
        "(cond (else (debug-print ""a"")) (true (debug-print ""b"")))", "cond: 'else' must be the last clause"

    CheckExpandErr "cond: a malformed clause (wrong element count) raises", _
        "(cond ((> 1 0)))", "cond: each clause must be (test form) or (else form), got 1 element(s)"

    ' --- reserved name: 'cond' cannot be shadowed as a macro name.
    CheckExpandErr "cond: 'cond' refused as a macro name", _
        "(defmacro (cond x) x)", "'cond' is the multi-clause conditional"

    ' --- nested inside an ordinary defmacro - the case that already
    '     worked for quote-if, must keep working identically for cond.
    t = VlaExpandText("(defmacro (branch x) (cond ((null? x) (quote empty)) (else (quote nonempty)))) (branch (quote ()))", True, fired)
    CheckFrags "cond: composes inside an ordinary defmacro, resolving a bound parameter's own argument", t, Array("empty")
End Sub

' ---------------------------------------------------------------------
'  LISTOPS.0 / LISTOPS-BUDGET follow-up. FIRST version of this test
'  guessed the depth guard's raise to 1000 was safe at 900 rows -
'  disproven by a live host run: VBA's real native stack exhausted with
'  "Out of stack space" at 900, AND at the pre-existing 250-deep
'  TestListopsBudget chain, which used to pass cleanly at the guard's
'  prior value of 200. The guard is reverted to 200 (VLA.bas); this
'  test no longer asserts that any SPECIFIC large row-count is
'  physically safe for the heavier walk-rows shape - that claim is
'  exactly what already went wrong once.
'
'  TABLESPEC-SCALE / TABLESPECSCALE.0: the claim that went wrong is now
'  actually true, because the mechanism it was wrong about (native VBA
'  stack growing per chain link) no longer exists - `ExpandMacros`'s own
'  head-resolution chain is hand-trampolined (VLA.bas), uncoupling
'  chain length from stack usage entirely, regardless of how much extra
'  work (like walk-rows's own quote-if/car/cdr/begin, heavier than a
'  bare substitution chain) each link does. The 900-row case below now
'  expands cleanly; a new 5500-row case (past the trampoline's own new,
'  purely-logical 5000 cap) proves the heavier shape ALSO hits that cap
'  loudly, not just the lighter chain TestListopsBudget already covers.
' ---------------------------------------------------------------------
Private Sub TestListopsDepthSafety()
    Dim walker As String
    walker = "(defmacro (walk-rows lst) " & _
             "(quote-if (null? lst) " & _
             "(begin) " & _
             "(begin (debug-print (car lst)) (walk-rows (cdr lst)))))"

    ' 20 rows: a modest step up from TestListops's own already-passing
    ' 5-row acceptance test, still far below any boundary this session
    ' has live evidence for in either direction.
    Dim items As String, i As Long
    items = ""
    For i = 1 To 20
        If Len(items) > 0 Then items = items & " "
        items = items & i
    Next
    Dim src20 As String
    src20 = walker & vbCrLf & "(sub t () (walk-rows (quote (" & items & "))))"
    Dim vba20 As String, n20 As Long, d20 As String
    On Error Resume Next
    Err.Clear
    vba20 = VlaTranspile(src20)
    n20 = Err.Number
    d20 = Err.Description
    On Error GoTo 0
    Report "listops-depth: a 20-row walk-rows recursion expands completely", _
           n20 = 0 And InStr(1, vba20, "Debug.Print 20", vbTextCompare) > 0, _
           "err: " & d20 & " / len: " & Len(vba20)

    ' TABLESPEC-SCALE / TABLESPECSCALE.0: 900 rows used to fail past the
    ' (reverted) 200 ceiling either way - now expands cleanly, the
    ' trampolined head-chain no longer costing a VBA stack frame per row
    ' regardless of walk-rows's own heavier per-link work.
    ' TABLESPEC-SCALE / TABLESPECSCALE.0: pre-sized array + Join, not
    ' `items2 = items2 & ...` in the loop - see the matching note on
    ' TestListopsBudget's own src250/src2000/src5500 for why (VLA.bas's
    ' SbAdd comment: naive concatenation is O(n^2), "dominant at 5,000" -
    ' confirmed live, Excel visibly hanging on this test's own 5500-row
    ' sibling below before this fix).
    Dim parts900() As String
    ReDim parts900(1 To 900)
    For i = 1 To 900
        parts900(i) = CStr(i)
    Next
    Dim items2 As String
    items2 = Join(parts900, " ")
    Dim src900 As String
    src900 = walker & vbCrLf & "(sub t () (walk-rows (quote (" & items2 & "))))"
    Dim vba900 As String, n900 As Long, d900 As String
    On Error Resume Next
    Err.Clear
    vba900 = VlaTranspile(src900)
    n900 = Err.Number
    d900 = Err.Description
    On Error GoTo 0
    Report "listops-depth: a 900-row walk-rows recursion now expands completely - the trampolined chain has no native-stack cost per row", _
           n900 = 0 And InStr(1, vba900, "Debug.Print 900", vbTextCompare) > 0, _
           "err: " & d900 & " / len: " & Len(vba900)

    ' TABLESPEC-SCALE / TABLESPECSCALE.0: past the trampoline's own new,
    ' purely-logical 5000 cap (ExpandMacros, VLA.bas) - fails loudly for
    ' the HEAVIER walk-rows shape too, not just the bare substitution
    ' chain TestListopsBudget's own 5500-row case already covers
    ' (gated there too - see its own comment, corrected: GetMacro's
    ' registry lookup turned out to share this same cost family, not
    ' cheap the way this comment originally assumed).
    ' Gated on mRunScaleTests: cdr/ListTail (VLA.bas) copies the ENTIRE
    ' remaining tail on every call, so walking 5000+ of a 5500-element
    ' list to reach the cap costs ~15M element copies - several minutes,
    ' confirmed live - a pre-existing O(n^2) cost the trampoline never
    ' touched, not something worth paying on every ordinary VlaSelfTest
    ' run. See mRunScaleTests's own declaration above for the full
    ' reasoning; run VlaSelfTestScale instead of VlaSelfTest to include
    ' this when a change actually touches ExpandMacros/cdr/ListTail.
    If mRunScaleTests Then
        VLA_DevRig.VlaProfileScale True   ' P-PRELUDE: the scale leg
        Dim parts5500w() As String
        ReDim parts5500w(1 To 5500)
        For i = 1 To 5500
            parts5500w(i) = CStr(i)
        Next
        Dim items3 As String
        items3 = Join(parts5500w, " ")
        Dim src5500w As String
        src5500w = walker & vbCrLf & "(sub t () (walk-rows (quote (" & items3 & "))))"
        Dim vba5500w As String, n5500w As Long, d5500w As String
        On Error Resume Next
        Err.Clear
        vba5500w = VlaTranspile(src5500w)
        n5500w = Err.Number
        d5500w = Err.Description
        On Error GoTo 0
        Report "listops-depth: a 5500-row walk-rows recursion - past the trampoline's own 5000 cap - fails loudly, never a silent partial expansion", _
               n5500w <> 0 And Len(vba5500w) = 0 And InStr(1, d5500w, "5000", vbTextCompare) > 0, _
               "err: " & d5500w & " / vba: " & Left$(vba5500w, 200)
        VLA_DevRig.VlaProfileScale False
    End If
End Sub

' ---------------------------------------------------------------------
'  VLA.1: a list nested past VLA_FORM_DEPTH_LIMIT (64) is refused by name,
'  vla-form-too-deep, by the reader and by the expander's walk, where both
'  used to recurse until VBA ran out of stack; a list at the limit reads
'  and expands as before. The expander's pair: a ten-deep macro called
'  inside 54 lists expands to exactly 64, and inside 55 to 65, which the
'  walk refuses although the text itself is only 56 deep. vla-lang pins
'  the same four cases (reader.rs, expand.rs). The walk-rows chains above
'  stay three deep, so they meet the 5000 cap and never this limit.
' ---------------------------------------------------------------------
Private Sub TestFormTooDeep()
    Dim c As Collection
    Dim dRead As String
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    Set c = VlaReadForms(String(64, "(") & String(64, ")"))
    dRead = Err.Description
    On Error GoTo 0
    Report "vla.1: 64 nested lists read", _
           VLA_Messages.VlaLastRaisedMsgId() = "" And Len(dRead) = 0, _
           "raised: " & VLA_Messages.VlaLastRaisedMsgId() & " / " & dRead

    Dim dRead65 As String
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    Set c = VlaReadForms(String(65, "(") & String(65, ")"))
    dRead65 = Err.Description
    On Error GoTo 0
    Report "vla.1: a 65th nested list is refused by name, at its line", _
           VLA_Messages.VlaLastRaisedMsgId() = "vla-form-too-deep" And _
           InStr(1, dRead65, "more than 64 deep", vbBinaryCompare) > 0 And _
           InStr(1, dRead65, "line 1", vbBinaryCompare) > 0, _
           "raised: " & VLA_Messages.VlaLastRaisedMsgId() & " / " & dRead65

    Dim deep10 As String
    deep10 = "(defmacro (deep10) (a (a (a (a (a (a (a (a (a (a 1)))))))))))" & vbCrLf
    Dim out64 As String, dExp As String, fired64 As Long
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    out64 = VlaExpandText(deep10 & String(54, "(") & "(deep10)" & String(54, ")"), True, fired64)
    dExp = Err.Description
    On Error GoTo 0
    Report "vla.1: a macro that nests a call to exactly 64 expands", _
           VLA_Messages.VlaLastRaisedMsgId() = "" And Len(dExp) = 0 And fired64 = 1, _
           "raised: " & VLA_Messages.VlaLastRaisedMsgId() & " / " & dExp & " / fired " & fired64

    Dim out65 As String, dExp65 As String, fired65 As Long
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    out65 = VlaExpandText(deep10 & String(55, "(") & "(deep10)" & String(55, ")"), True, fired65)
    dExp65 = Err.Description
    On Error GoTo 0
    Report "vla.1: a macro that nests a call past 64 is refused by the expander's walk", _
           VLA_Messages.VlaLastRaisedMsgId() = "vla-form-too-deep" And _
           InStr(1, dExp65, "more than 64 deep", vbBinaryCompare) > 0 And Len(out65) = 0, _
           "raised: " & VLA_Messages.VlaLastRaisedMsgId() & " / " & dExp65 & " / out " & Left$(out65, 80)
End Sub

' ---------------------------------------------------------------------
' VLA.18: a raw string, #"..."#, as the reader reads it, and Undo's roster
' reading a sheet's name written as one.
Private Sub TestRawStrings()
    Dim q As String
    q = Chr$(34)
    Dim got As String, twin As String
    Dim c As Collection, lns As Collection

    got = RawFirstForm("#" & q & "a " & q & "b" & q & " \ c \\ d" & q & "#")
    Report "vla.18: a raw string reads as written, its quotes and backslashes standing", _
           got = q & "a " & q & "b" & q & " \ c \\ d", "got: " & got

    got = RawFirstForm("##" & q & "x " & q & "# y" & q & "##")
    Report "vla.18: a text holding a quote and a # takes two #, closed by a quote and two", _
           got = q & "x " & q & "# y", "got: " & got

    got = RawFirstForm("#" & q & q & "#")
    Report "vla.18: the empty raw string", got = q, "got: " & got

    got = RawReadAll("#" & q & "a" & q & "#b a#" & q & "b" & q)
    Report "vla.18: a word right after a raw string's close, and a # inside a word the word's", _
           got = q & "a" & q & " | b | a# | " & q & "b" & q, "got: " & got

    got = RawFirstForm("(f #" & q & "(" & q & "# x #" & q & "x;y" & q & "#)")
    Report "vla.18: a paren and a semicolon inside a raw string are its text", _
           got = "(f " & q & "(" & q & " x " & q & "x;y" & q & ")", "got: " & got

    got = RawFirstForm("#" & q & "a" & q & "b\c" & q & "#")
    twin = RawFirstForm(q & "a\" & q & "b\\c" & q)
    Report "vla.18: a raw string is the string its escaped twin is", _
           got = twin And got = q & "a" & q & "b\c", "raw: " & got & " / escaped: " & twin

    got = RawFirstForm("#" & q & "a" & vbCrLf & "b" & vbCr & "c" & vbLf & "d" & q & "#")
    Report "vla.18: a raw string reads a CRLF as LF and keeps a lone CR", _
           got = q & "a" & vbLf & "b" & vbCr & "c" & vbLf & "d", _
           "got: " & Replace(Replace(got, vbCr, "<CR>"), vbLf, "<LF>")

    got = RawFirstForm(q & "a" & vbCrLf & "b" & q)
    Report "vla.18: an escaped string keeps its CR, as it always has", _
           got = q & "a" & vbCrLf & "b", _
           "got: " & Replace(Replace(got, vbCr, "<CR>"), vbLf, "<LF>")

    got = ""
    Set c = VlaReadFormsWithLines("#" & q & "one" & vbLf & "two" & vbCrLf & "three" & q & "# (x)", lns)
    If lns.Count = 2 Then got = CStr(lns.Item(2))
    Report "vla.18: a list after a raw string of three lines stands on the third", got = "3", "got: " & got

    got = RawReadRefused("(a #" & q & "open")
    Report "vla.18: an unclosed raw string is refused by name, at its opener's line", _
           got = "vla-raw-string-unclosed: unclosed raw string (vla line 1): it ends at " & q & "#, a quote and as many # as open it", _
           "got: " & got

    got = RawReadRefused("(a" & vbLf & "##" & q & "x" & q & "#" & vbLf)
    Report "vla.18: a close of too few # closes nothing", _
           got = "vla-raw-string-unclosed: unclosed raw string (vla line 2): it ends at " & q & "##, a quote and as many # as open it", _
           "got: " & got

    got = RawReadRefused("(f" & vbLf & "#x)")
    Report "vla.18: a word that begins with # is refused by name, at its line", _
           got = "vla-hash-word: '#x' (vla line 2): no word begins with # - an error is written (error " & q & "#N/A" & q & "), and a raw string #" & q & "..." & q & "#, closed by its quote and as many # as open it", _
           "got: " & got

    got = RawReadRefused("#" & q & "a" & q & "##")
    Report "vla.18: a close of one # too many leaves a word of #, refused", _
           Left$(got, 33) = "vla-hash-word: '#' (vla line 1): ", "got: " & got

    got = RawReadRefused(")" & vbLf & "#" & q & "open")
    Report "vla.18: each refusal where a parse meets it, a stray ) before an unclosed raw string", _
           Left$(got, 27) = "vla-unexpected-close-paren:", "got: " & got

    got = VlaIdeScanTargets("(delete-sheet #" & q & "Q4 " & q & "final" & q & q & "#)")
    Report "vla.18: Undo's roster reads a sheet named by a raw string", _
           got = "Q4 " & q & "final" & q, "got: " & got

    got = VlaIdeScanTargets("(rename-sheet #" & q & "Old" & q & "# " & q & "New" & q & ")")
    Report "vla.18: a raw string counts as its row's argument beside a quoted one", _
           got = "Old,New", "got: " & got
End Sub

' VLA.8: functions at expand time and let-expand - a function's call computed
' at the top, in a template, in a primitive's argument and as a helper's value,
' its value walked again, a constant, a rest, a call of one defined after it,
' a predicate, a filter, a run of numbers and a map; a call in a tail place
' looping to the fuel and a cond's; the depth and the fuel refused by name,
' and the trail of calls a refusal stands in, cut, and a vast value written as
' dots; a function handed to a function and a parameter hiding one; self
' passing through to the walk's forms and refused by a primitive; let-expand
' in a template, in order, of several forms and in a function's tail, and its
' refusals; a define's word and a call handed in read as values; every
' refusal of a definition by its id; and the stepper showing a call and then
' its value. scripts/expand_golden.txt holds the same cases' whole records to
' vla-lang's; these pins say what each means.
Private Sub TestFunctions()
    Const FN_SQUARE As String = "(defexpand (square x) (*expand x x)) "
    ' --- a function's call computed where a primitive's would be.
    CheckV "functions: a call at the top", _
        ExpandTrimmed(FN_SQUARE & "(cell ""S"" ""A1"" (square 7))"), "(cell ""S"" ""A1"" 49)"
    CheckV "functions: a call in a primitive's argument", _
        ExpandTrimmed(FN_SQUARE & "(+expand (square 3) 1)"), "10"
    CheckV "functions: a call in a template", _
        ExpandTrimmed(FN_SQUARE & "(defmacro (area-cell at side) (cell ""S"" at (square side))) (area-cell ""A1"" 5)"), "(cell ""S"" ""A1"" 25)"
    CheckV "functions: a helper's value where &expand reads it", _
        ExpandTrimmed("(defexpand (beside at columns) (address-expand (row-expand at) (+expand (column-expand at) columns))) " & _
            "(cell ""S"" (&expand (beside ""A1"" 1) "":C9"") 1)"), "(cell ""S"" ""B1:C9"" 1)"
    CheckV "functions: a docstring", _
        ExpandTrimmed("(defexpand (twice x) ""two of x"" (*expand 2 x)) (cell ""S"" ""A1"" (twice 21))"), "(cell ""S"" ""A1"" 42)"
    CheckV "functions: a constant is a function of no arguments", _
        ExpandTrimmed("(defexpand (wall-width) 14) (cell ""S"" ""A1"" (+expand (wall-width) 1))"), "(cell ""S"" ""A1"" 15)"
    CheckV "functions: the rest's values", _
        ExpandTrimmed("(defexpand (all-after x & more) more) (cell ""S"" ""A1"" (all-after 1 2 3))"), "(cell ""S"" ""A1"" (2 3))"
    CheckV "functions: one calls another defined after it", _
        ExpandTrimmed("(defexpand (outer x) (inner x)) (defexpand (inner x) (+expand x 1)) (cell ""S"" ""A1"" (outer 1))"), "(cell ""S"" ""A1"" 2)"
    CheckV "functions: a value built as an expression is walked again", _
        ExpandTrimmed("(defmacro (edge b) (and (= b 1) (= (last b) 0))) (defexpand (pressed-test b) (list (quote edge) b)) " & _
            "(formula-expand (if (pressed-test Input!B13) 1 0))"), """=IF(AND(Input!B13=1,Input.last!B13=0),1,0)"""
    CheckV "functions: a function as quote-if's test", _
        ExpandTrimmed("(defexpand (big? x) (>expand x 2)) (defexpand (first-big xs) (quote-if (big? (car xs)) (car xs) (first-big (cdr xs)))) " & _
            "(cell ""S"" ""A1"" (first-big (quote (1 2 3 4))))"), "(cell ""S"" ""A1"" 3)"
    CheckV "functions: a filter", _
        ExpandTrimmed("(defexpand (keep-big xs) (quote-if (null? xs) (quote ()) (quote-if (>expand (car xs) 2) (cons (car xs) (keep-big (cdr xs))) (keep-big (cdr xs))))) " & _
            "(cell ""S"" ""A1"" (keep-big (quote (1 5 2 7))))"), "(cell ""S"" ""A1"" (5 7))"
    CheckV "functions: a loop over a run of numbers", _
        ExpandTrimmed("(defexpand (numbers from last) (numbers-onto last from (quote ()))) " & _
            "(defexpand (numbers-onto at from acc) (quote-if (<expand at from) acc (numbers-onto (-expand at 1) from (cons at acc)))) " & _
            "(each (n (numbers 1 3)) (cell ""S"" (address-expand n 1) n))"), _
        "(begin (cell ""S"" ""A1"" 1) (cell ""S"" ""A2"" 2) (cell ""S"" ""A3"" 3))"
    CheckV "functions: a map is a loop in a function's body", _
        ExpandTrimmed(FN_SQUARE & "(defexpand (squares xs) (each (x xs) (square x))) (cell ""S"" ""A1"" (squares (quote (1 2 3))))"), "(cell ""S"" ""A1"" (1 4 9))"

    ' --- a call in a tail place loops; the fuel and the depth refused by name.
    Const FN_DOWN As String = "(defexpand (down n) (quote-if (=expand n 0) 0 (down (-expand n 1)))) "
    CheckV "functions: a call in a tail place loops to the last of the fuel", _
        ExpandTrimmed(FN_DOWN & "(cell ""S"" ""A1"" (down 4999))"), "(cell ""S"" ""A1"" 0)"
    CheckExpandErr "functions: one call past the fuel refused", FN_DOWN & "(down 5000)", _
        "function 'down': more than 5000 calls working out one value"
    CheckExpandErr "functions: the fuel's refusal names the call under way", FN_DOWN & "(down 5000)", "(computing (down 0))"
    CheckV "functions: a cond in a tail place loops", _
        ExpandTrimmed("(defexpand (count-down n) (cond ((=expand n 0) 0) (else (count-down (-expand n 1))))) (cell ""S"" ""A1"" (count-down 3000))"), _
        "(cell ""S"" ""A1"" 0)"
    CheckV "functions: a cond that waits writes the running program's if", _
        ExpandTrimmed("(defexpand (sign x) (cond ((> x 0) 1) (else 0))) (sign 5)"), "(if (> 5 0) (then 1) (else 0))"
    Const FN_NEST As String = "(defexpand (nest n) (quote-if (=expand n 0) 0 (+expand 1 (nest (-expand n 1))))) "
    CheckV "functions: calls nested to the depth", _
        ExpandTrimmed(FN_NEST & "(cell ""S"" ""A1"" (nest 13))"), "(cell ""S"" ""A1"" 13)"
    CheckExpandErr "functions: one level past the depth refused", FN_NEST & "(nest 14)", _
        "function 'nest': calls nested more than 14 deep"
    CheckExpandErr "functions: past four calls, the outermost and the three innermost", FN_NEST & "(nest 14)", _
        "(computing (nest 14) > ... > (nest 3) > (nest 2) > (nest 1))"
    CheckExpandErr "functions: a refusal inside names its calls, outermost first", _
        "(defexpand (inner x) (+expand x 1)) (defexpand (outer x) (list (inner x))) (outer (quote (a)))", _
        "+expand: expected a number, got a list (computing (outer (a)) > (inner (a)))"
    CheckExpandErr "functions: a long call in the trail is cut", _
        "(defexpand (bump xs) (+expand xs 1)) (bump (quote (1 2 3 4 5 6 7 8 9 10 11 12 13 14 15 16 17 18 19 20 21 22 23 24 25)))", _
        "(computing (bump (1 2 3 4 5 6 7 8 9 10 11 12 13 14 15 16 17 18 19 20...)"
    CheckExpandErr "functions: a vast value in the trail is written as dots", _
        "(defexpand (grow x n) (quote-if (=expand n 0) (+expand x 1) (grow (list x x) (-expand n 1)))) (grow 1 40)", _
        "(computing (grow ... 0))"

    ' --- a function handed to a function, and a parameter hiding one.
    CheckV "functions: a function handed to a function", _
        ExpandTrimmed(FN_SQUARE & "(defexpand (apply-to f x) (call-expand f x)) (cell ""S"" ""A1"" (apply-to square 4))"), "(cell ""S"" ""A1"" 16)"
    CheckV "functions: a macro's parameter at a function's head, refused", _
        ExpandRefusalId(FN_SQUARE & "(defmacro (m square) (square 2)) (m 5)"), "vla-name-at-a-head"

    ' --- self passes through a function as a word.
    CheckV "functions: self reaches the walk's forms in a function's value", _
        ExpandTrimmed("(defexpand (ring at) (offset-expand at -1 -1 3 3)) (bind-expand ((self Screen!B2)) (formula-expand (sum (ring self))))"), _
        """=SUM(Screen!A1:C3)"""
    CheckExpandErr "functions: a primitive in a function refuses self", _
        "(defexpand (column-of at) (column-expand at)) (bind-expand ((self Screen!B2)) (formula-expand (+ (column-of self) 1)))", _
        "column-expand takes its arguments as data"

    ' --- let-expand, a value bound for one form.
    CheckV "let-expand: in a template", _
        ExpandTrimmed("(defmacro (fit h) (let-expand ((last-row (+expand h 9))) (cell ""Fit"" (&expand ""A10:A"" last-row) last-row))) (fit 24)"), _
        "(cell ""Fit"" ""A10:A33"" 33)"
    CheckV "let-expand: each value under the names before it", _
        ExpandTrimmed("(let-expand ((a 2) (b (*expand a 3))) (cell ""S"" ""A1"" b))"), "(cell ""S"" ""A1"" 6)"
    CheckV "let-expand: several forms write a begin", _
        ExpandTrimmed("(let-expand ((a 1)) (cell ""S"" ""A1"" a) (cell ""S"" ""A2"" a))"), "(begin (cell ""S"" ""A1"" 1) (cell ""S"" ""A2"" 1))"
    CheckV "let-expand: in a function's tail", _
        ExpandTrimmed("(defexpand (hyp a b) (let-expand ((a2 (*expand a a)) (b2 (*expand b b))) (+expand a2 b2))) (cell ""S"" ""A1"" (hyp 3 4))"), _
        "(cell ""S"" ""A1"" 25)"
    CheckExpandErr "let-expand: a reserved name refused", "(let-expand ((car 1)) car)", _
        "let-expand 'car': 'car' is the list-head primitive and cannot be a name let-expand binds"
    CheckExpandErr "let-expand: a name twice refused", "(let-expand ((a 1) (A 2)) a)", "let-expand: 'A' is already a name in this template"
    CheckExpandErr "let-expand: a parameter's name refused", "(defmacro (m x) (let-expand ((x 1)) x)) (m 2)", _
        "let-expand: 'x' is already a name in this template"
    CheckV "let-expand: no form refused by its shape", ExpandRefusalId("(let-expand ((a 1)))"), "vla-let-expand-shape"
    CheckV "let-expand: a bare binding refused by its shape", ExpandRefusalId("(let-expand (a 1) a)"), "vla-let-expand-shape"
    CheckExpandErr "let-expand: two forms where a value is read refused", "(+expand (let-expand ((a 1)) a a) 1)", _
        "let-expand: where its value is read it holds one form, and this one holds 2"

    ' --- a define's word and a call handed in, read as values.
    CheckV "values: a define's number in a template's arithmetic", _
        ExpandTrimmed("(define wall-height 24) (defmacro (fit) (cell ""Fit"" (&expand ""A10:A"" (+expand wall-height 9)) 0)) (fit)"), _
        "(begin)" & vbCrLf & "(cell ""Fit"" ""A10:A33"" 0)"
    CheckV "values: a loop walks a defined list", _
        ExpandTrimmed("(define digits (1 2 3)) (each (d digits) (cell ""S"" (address-expand d 1) d))"), _
        "(begin)" & vbCrLf & "(begin (cell ""S"" ""A1"" 1) (cell ""S"" ""A2"" 2) (cell ""S"" ""A3"" 3))"
    Const MAC_PLUS_ONE As String = "(defmacro (plus-one x) (+expand x 1)) "
    CheckV "values: a primitive's call handed in reads at the top as in a template", _
        ExpandTrimmed(MAC_PLUS_ONE & "(cell ""S"" ""A1"" (plus-one (+expand 2 3)))"), "(cell ""S"" ""A1"" 6)"
    CheckV "values: a function's call handed in", _
        ExpandTrimmed(FN_SQUARE & MAC_PLUS_ONE & "(cell ""S"" ""A1"" (plus-one (square 3)))"), "(cell ""S"" ""A1"" 10)"
    CheckV "values: a quoted call handed in stays data", _
        ExpandTrimmed("(defmacro (first-word call) (car call)) (cell ""S"" ""A1"" (first-word (quote (+expand 1 2))))"), "(cell ""S"" ""A1"" +expand)"
    CheckV "values: the rest's list is never a call", _
        ExpandTrimmed("(defmacro (first-of & xs) (car xs)) (cell ""S"" ""A1"" (first-of +expand 1 2))"), "(cell ""S"" ""A1"" +expand)"
    CheckExpandErr "values: a macro's call handed in stays a list", _
        "(defmacro (beside-m at) (address-expand (row-expand at) 2)) " & MAC_PLUS_ONE & "(plus-one (beside-m ""A1""))", _
        "+expand: expected a number, got a list"

    ' --- a definition's refusals, each by its id.
    CheckV "defexpand: no body refused by its shape", ExpandRefusalId("(defexpand (f x))"), "vla-defexpand-shape"
    CheckV "defexpand: a bare name refused by its shape", ExpandRefusalId("(defexpand f x)"), "vla-defexpand-shape"
    CheckV "defexpand: two forms refused", ExpandRefusalId("(defexpand (f x) x x)"), "vla-defexpand-body"
    CheckV "defexpand: a name like a cell refused", ExpandRefusalId("(defexpand (B12 x) x)"), "vla-defexpand-name-reference"
    CheckV "defexpand: a primitive's name refused", ExpandRefusalId("(defexpand (car x) x)"), "vla-defexpand-name-reserved"
    CheckV "defexpand: a form of the language refused", ExpandRefusalId("(defexpand (if x) x)"), "vla-defexpand-name-reserved"
    CheckExpandErr "defexpand: its own word refused", "(defexpand (defexpand x) x)", "'defexpand' is the expand-time function-defining form"
    CheckExpandErr "defexpand: a macro's name refused", "(defmacro (m x) x) (defexpand (m x) x)", "'m' is a macro's name in this source"
    CheckExpandErr "defexpand: a second definition refused", "(defexpand (f x) x) (defexpand (f y) y)", "'f' is defined already in this source"
    CheckV "defmacro: a function's name refused", ExpandRefusalId("(defexpand (f x) x) (defmacro (f x) x)"), "vla-defmacro-name-taken"
    CheckExpandErr "define: a function's name refused", "(defexpand (f x) x) (define f A1)", "'f' is a function's name in this source"
    CheckExpandErr "defmacro: let-expand refused", "(defmacro (let-expand x) x)", "'let-expand' is the expand-time value-binding form"
    CheckV "defexpand: a named piece refused", ExpandRefusalId("(defexpand (f x (y 1)) x)"), "vla-defexpand-piece"
    CheckV "defexpand: a rest not last refused", ExpandRefusalId("(defexpand (f & xs ys) xs)"), "vla-defexpand-rest"
    CheckV "defexpand: a parameter twice refused", ExpandRefusalId("(defexpand (f x X) x)"), "vla-defexpand-param-twice"
    CheckExpandErr "functions: a call's arity", "(defexpand (f x) x) (f 1 2)", "function 'f' expects 1 argument(s), got 2"
    CheckExpandErr "functions: a call's arity, at least", "(defexpand (f x & more) x) (f)", "function 'f' expects at least 1 argument(s), got 0"

    ' --- the stepper: a call at the walk is one application, standing before it.
    Dim stepTotal As Long
    Dim stepText As String
    stepText = VlaExpandStepText(FN_SQUARE & "(cell ""S"" ""A1"" (square 7))", 0, stepTotal)
    If Right$(stepText, 2) = vbCrLf Then stepText = Left$(stepText, Len(stepText) - 2)
    CheckV "functions: the stepper counts a call at the walk as one application", stepTotal, 1
    CheckV "functions: the stepper shows the call before its value", stepText, "(cell ""S"" ""A1"" (square 7))"
    stepText = VlaExpandStepText(FN_SQUARE & "(cell ""S"" ""A1"" (square 7))", 1, stepTotal)
    If Right$(stepText, 2) = vbCrLf Then stepText = Left$(stepText, Len(stepText) - 2)
    CheckV "functions: the stepper shows the value at the next step", stepText, "(cell ""S"" ""A1"" 49)"
End Sub

' VLA.11: a text expanded to its fixpoint with a door's values given before
' it (VlaSetParameters) and forgotten after it on every way out: the text, or
' "refused: " with the refusal's id and its text.
Private Function HygieneGiven(ByVal door As String, ByVal source As String) As String
    Dim fired As Long
    Dim t As String, d As String
    On Error GoTo refused
    VLA_Messages.VlaClearLastRaisedMsg
    VLA.VlaClearParameters
    VLA.VlaSetParameters door
    t = VlaExpandText(source, True, fired)
    VLA.VlaClearParameters
    If Right$(t, 2) = vbCrLf Then t = Left$(t, Len(t) - 2)
    HygieneGiven = t
    Exit Function
refused:
    d = Err.Description
    On Error GoTo 0
    VLA.VlaClearParameters
    HygieneGiven = "refused: " & VLA_Messages.VlaLastRaisedMsgId() & ": " & d
End Function

' VLA.11: hygiene by design, its first slice, the definitions: a macro defined
' once in a compile, its second definition refused by name with the first
' one's line, the prelude's among them, one used before its one definition
' standing; a parameter, a define a door may give a value, binding the forms
' after its own and read as a value; a door's value in its place, by the
' word's fold, a list for a list; a door's value of another kind, one no
' parameter declares, one for a define, a word given twice and a form of
' another shape, each refused by name; the switch forgotten after it; one pass
' holding no door's value; a parameter's refusals naming it and a define's
' reading as they did; and the word reserved. scripts/expand_golden.txt holds
' the same cases' whole records to vla-lang's; these pins say what each means.
Private Sub TestHygiene()
    Const SIDE_SOURCE As String = "(parameter side 3) (cell ""S"" ""A1"" (+expand side 1))"
    ' --- a macro defined once in a compile.
    CheckV "hygiene: a macro defined twice refused", ExpandRefusalId("(defmacro (m) 1) (defmacro (m) 2)"), "vla-defmacro-twice"
    CheckExpandErr "hygiene: the second by its fold, the first one's line named", "(cell ""S"" ""A1"" 0)" & vbLf & "(defmacro (m) 1)" & vbLf & "(defmacro (M) 2)", _
        "defmacro 'M': 'M' is defined already (vla line 2) - a word names one thing, and a value a door changes is a (parameter ...)"
    CheckV "hygiene: a prelude macro's second definition refused", ExpandRefusalId("(defmacro (when c & body) 0)"), "vla-defmacro-twice"
    CheckExpandErr "hygiene: the prelude's line named as none", "(defmacro (when c & body) 0)", _
        "defmacro 'when': 'when' is defined already - a word names one thing"
    CheckV "hygiene: a macro used before its one definition", _
        ExpandTrimmed("(cell ""S"" ""A1"" (m)) (defmacro (m) 1)"), "(cell ""S"" ""A1"" 1)"

    ' --- a parameter, a define a door may give a value.
    CheckV "hygiene: a parameter binds the forms after its own", _
        ExpandTrimmed("(parameter side 3) (cell ""S"" ""A1"" side)"), "(begin)" & vbCrLf & "(cell ""S"" ""A1"" 3)"
    CheckV "hygiene: a parameter's word is a value a primitive reads", _
        ExpandTrimmed(SIDE_SOURCE), "(begin)" & vbCrLf & "(cell ""S"" ""A1"" 4)"
    CheckV "hygiene: a door gives a parameter its value", _
        HygieneGiven("(parameter side 9)", SIDE_SOURCE), "(begin)" & vbCrLf & "(cell ""S"" ""A1"" 10)"
    CheckV "hygiene: a door gives a word by its fold", _
        HygieneGiven("(parameter SIDE 9)", SIDE_SOURCE), "(begin)" & vbCrLf & "(cell ""S"" ""A1"" 10)"
    CheckV "hygiene: a door gives a list for a list", _
        HygieneGiven("(parameter digits (7))", "(parameter digits (1 2)) (each (d digits) (cell ""S"" (address-expand d 1) d))"), _
        "(begin)" & vbCrLf & "(cell ""S"" ""A7"" 7)"
    CheckV "hygiene: a door's value of another kind refused", HygieneGiven("(parameter side ""9"")", SIDE_SOURCE), _
        "refused: vla-parameter-kind: parameter 'side': the door gives ""9"", a text, where the source's value is 3, a number - a door's value is of its parameter's kind"
    CheckV "hygiene: a door's value no parameter declares refused", HygieneGiven("(parameter other 1)", SIDE_SOURCE), _
        "refused: vla-parameter-undeclared: parameter 'other': a door gives it a value, and no (parameter other ...) of the source declares it"
    CheckV "hygiene: a door gives a define nothing", _
        HygieneGiven("(parameter side 9)", "(define side 3) (cell ""S"" ""A1"" side)"), _
        "refused: vla-parameter-undeclared: parameter 'side': a door gives it a value, and no (parameter side ...) of the source declares it"
    CheckV "hygiene: a door giving a word twice refused", HygieneGiven("(parameter side 1) (parameter Side 2)", SIDE_SOURCE), _
        "refused: vla-parameter-given-twice: parameter 'Side': a door gives it a value twice, and a parameter takes one"
    CheckV "hygiene: a door's form of another shape refused", HygieneGiven("(define side 9)", SIDE_SOURCE), _
        "refused: vla-define-shape: parameter: write (parameter name form), a name and the one form it stands for - got (define side 9)"
    CheckV "hygiene: the door's values forgotten after it", ExpandTrimmed(SIDE_SOURCE), "(begin)" & vbCrLf & "(cell ""S"" ""A1"" 4)"
    Dim onePass As String
    Dim onePassFired As Long
    VLA.VlaSetParameters "(parameter other 1)"
    On Error Resume Next
    onePass = VlaExpandText(SIDE_SOURCE, False, onePassFired)
    If Err.Number <> 0 Then onePass = "refused: " & Err.Description
    On Error GoTo 0
    VLA.VlaClearParameters
    If Right$(onePass, 2) = vbCrLf Then onePass = Left$(onePass, Len(onePass) - 2)
    CheckV "hygiene: one pass holds no door's value, taking no define", onePass, _
        "(parameter side 3)" & vbCrLf & "(cell ""S"" ""A1"" (+expand side 1))"

    ' --- a parameter's refusals name it; a define's read as they did.
    CheckV "hygiene: a parameter of a cell's name refused", ExpandRefusalId("(parameter A1 1)"), "vla-define-name-reference"
    CheckExpandErr "hygiene: a parameter's refusal names it", "(parameter A1 1)", _
        "parameter 'A1': 'A1' reads as a cell, and a parameter gives a reference a word of its own"
    CheckExpandErr "hygiene: a parameter defined twice refused", "(parameter side 1) (parameter side 2)", _
        "parameter 'side': 'side' is defined already in this source - a word names one thing"
    CheckExpandErr "hygiene: a parameter of a define's word refused", "(define side 1) (parameter side 2)", _
        "parameter 'side': 'side' is defined already in this source"
    CheckExpandErr "hygiene: a parameter inside a formula refused", "(formula-expand (+ 1 (parameter side 1)))", _
        "parameter 'side': a parameter stands as a form of the source"
    CheckExpandErr "hygiene: a parameter used in its own form refused", "(begin (parameter side 3) (cell ""S"" ""A1"" side))", _
        "- a parameter binds the forms after its own"
    CheckExpandErr "hygiene: a parameter in a ring refused", "(begin (parameter a b) (define b a))", _
        "parameter 'a': the words a -> b -> a stand for one another in a ring - a parameter names a form"
    CheckExpandErr "hygiene: a parameter of no value refused", "(parameter side)", _
        "parameter: write (parameter name form), a name and the one form it stands for - got (parameter side)"
    CheckExpandErr "hygiene: a define's refusal reads as it did", "(define 5 1)", _
        "define '5': '5' is a number, and a define binds a word of the source's own"
    CheckV "hygiene: a macro named parameter refused", ExpandRefusalId("(defmacro (parameter x) x)"), "vla-defmacro-reserved-name"
    CheckV "hygiene: a define named parameter refused", ExpandRefusalId("(define parameter 1)"), "vla-define-name-reserved"
End Sub

' VLA.11: hygiene by design, its second slice, the heads: a parameter, a rest,
' a function's parameter, a loop's name and a let-expand's name at a list's
' head, refused by name where each binds, inside a loop's body too, the kit's
' old trap's text whole; a quote's datum data, a parameter's word, a piece's
' and a loop's name replaced at a head there, a function's argument there
' data, and a function's body, a call handed in and an unquote under a
' quasiquote's quote keeping the rule; a parameter unquoted at a head reading, a
' piece handed on under its own word, a nested signature's name replaced;
' call-expand calling a function, a macro and a
' primitive, the prelude's quote-filter over null?, a tail call through it
' looping past the depth, a define's word its callee at the top, and its
' refusals; and dotimes' binding built by list. scripts/expand_golden.txt
' holds the same cases' whole records to vla-lang's.
Private Sub TestHeads()
    ' --- a binder at a list's head, refused where it binds.
    CheckV "heads: a parameter at a head refused, the kit's old trap", _
        ExpandTrimmed("(defmacro (label name text) (name ""S"" ""A1"" text)) (label ""Board"" 1)"), _
        "refused: defmacro 'label': 'name' stands at the head of (name ""S"" ""A1"" text), where a parameter is never replaced - give it another name to write the word itself there, write (call-expand name ...) to call what it holds, or (list name ...) to build a list headed by it"
    CheckV "heads: a rest at a head refused", ExpandRefusalId("(defmacro (progn-of & forms) (forms)) (progn-of 1 2)"), "vla-name-at-a-head"
    CheckExpandErr "heads: a function's parameter at a head refused at its definition", "(defexpand (apply-to f x) (f x)) (cell ""S"" ""A1"" 0)", _
        "defexpand 'apply-to': 'f' stands at the head of (f x), where a parameter is never replaced"
    CheckV "heads: a parameter at a head in a loop's body refused", _
        ExpandRefusalId("(defmacro (each-of f xs) (each (x xs) (f x))) (cell ""S"" ""A1"" 0)"), "vla-name-at-a-head"
    CheckExpandErr "heads: a loop's name at a head refused", "(each (cell (quote (1 2))) (cell ""S"" ""A1"" cell))", _
        "each: 'cell' stands at the head of (cell ""S"" ""A1"" cell), where a loop's name is never replaced"
    CheckExpandErr "heads: a let-expand's name at a head refused", "(let-expand ((cell 1)) (cell ""S"" ""A1"" 2))", _
        "let-expand: 'cell' stands at the head of (cell ""S"" ""A1"" 2), where a let-expand's name is never replaced"
    CheckV "heads: a let-expand's name at a head in a later value refused", _
        ExpandRefusalId("(let-expand ((f 1) (g (f 2))) (cell ""S"" ""A1"" g))"), "vla-name-at-a-head"
    CheckV "heads: a function's body keeps its rule inside a quote", _
        ExpandRefusalId("(defexpand (pairs xs) (each (x xs) (x 1))) (defmacro (m) (cell ""S"" ""A1"" (quote (a (pairs (quote (1 2))))))) (m)"), "vla-name-at-a-head"
    CheckV "heads: a call handed in keeps its rule inside a quote", _
        ExpandRefusalId("(defmacro (m c) (cell ""S"" ""A1"" (quote (a (car c))))) (m (list (each (x (quote (1 2))) (x 1))))"), "vla-name-at-a-head"
    CheckV "heads: an unquote under a quasiquote's quote is code", _
        ExpandRefusalId("(defmacro (m c) (cell ""S"" ""A1"" (quasiquote (quote ((unquote (c 1))))))) (m red)"), "vla-name-at-a-head"

    ' --- a quote's datum is data, every head in it a value's place.
    CheckV "heads: a parameter at a head inside a quote reads", _
        ExpandTrimmed("(defmacro (m f) (quote (f 1))) (m 5)"), "(quote (5 1))"
    CheckV "heads: a piece's word at a head inside a quote is its value", _
        ExpandTrimmed("(defmacro (m (sheet ""S"")) (quote (sheet 1))) (m)"), "(quote (""S"" 1))"
    CheckV "heads: a loop's name at a head inside a quote reads", _
        ExpandTrimmed("(defmacro (m) (cell ""S"" ""A1"" (quote ((each (x (quote (1 2))) (x 1)))))) (m)"), "(cell ""S"" ""A1"" (quote ((1 1) (2 1))))"
    CheckV "heads: a function's argument inside a quote is data", _
        ExpandTrimmed("(defexpand (id x) x) (defmacro (m c) (cell ""S"" ""A1"" (quote (id (c 1))))) (m red)"), "(cell ""S"" ""A1"" (quote (red 1)))"

    ' --- where a head reads.
    CheckV "heads: a parameter unquoted at a head reads", _
        ExpandTrimmed("(defmacro (m f x) (quasiquote ((unquote f) (unquote x)))) (m cell 2)"), "(cell 2)"
    CheckV "heads: a piece handed on under its own word", _
        ExpandTrimmed("(defmacro (rule range (sheet ""Screen"")) (formula sheet range ""=1"")) (defmacro (tower-rule (sheet ""Tower"")) (rule ""B2"" (sheet sheet))) (tower-rule)"), _
        "(formula ""Tower"" ""B2"" ""=1"")"
    CheckV "heads: a nested signature's name is replaced", _
        ExpandTrimmed("(defmacro (make-const name value) (defmacro (name) value)) (make-const answer 42)"), "(defmacro (answer) 42)"

    ' --- call-expand, the call through a word.
    Const FN_SQUARE_H As String = "(defexpand (square x) (*expand x x)) "
    CheckV "call-expand: a function", _
        ExpandTrimmed(FN_SQUARE_H & "(defexpand (apply-to f x) (call-expand f x)) (cell ""S"" ""A1"" (apply-to square 4))"), "(cell ""S"" ""A1"" 16)"
    CheckV "call-expand: a macro, its call left for the walk", _
        ExpandTrimmed("(defmacro (row-of kind at value) (call-expand kind ""S"" at value)) (row-of cell ""A1"" 2)"), "(cell ""S"" ""A1"" 2)"
    CheckV "call-expand: a primitive", _
        ExpandTrimmed("(defexpand (test-first t xs) (call-expand t (car xs))) (cell ""S"" ""A1"" (test-first null? (quote (() 1))))"), "(cell ""S"" ""A1"" true)"
    CheckV "call-expand: the prelude's quote-filter over null?", _
        ExpandTrimmed("(cell ""S"" ""A1"" (quote-filter null? (quote ((a) () (b)))))"), "(cell ""S"" ""A1"" (()))"
    CheckV "call-expand: a tail call through it loops past the depth", _
        ExpandTrimmed("(defexpand (count-down n) (quote-if (=expand n 0) 0 (call-expand next-down n))) (defexpand (next-down n) (count-down (-expand n 1))) (cell ""S"" ""A1"" (count-down 2000))"), _
        "(cell ""S"" ""A1"" 0)"
    CheckV "call-expand: a define's word its callee at the top", _
        ExpandTrimmed("(define how cell) (call-expand how ""S"" ""A1"" 1)"), "(begin)" & vbCrLf & "(cell ""S"" ""A1"" 1)"
    CheckV "call-expand: a text refused", ExpandRefusalId("(call-expand ""cell"" ""S"" ""A1"" 1)"), "vla-call-expand-not-a-word"
    CheckV "call-expand: a number refused", ExpandRefusalId("(defmacro (m f) (call-expand f 1)) (m 5)"), "vla-call-expand-not-a-word"
    CheckExpandErr "call-expand: a list refused", "(defmacro (m f) (call-expand f 1)) (m (1 2))", _
        "call-expand: (1 2) is no word, and call-expand calls what a word names"
    CheckExpandErr "call-expand: nothing refused", "(call-expand)", _
        "call-expand: write (call-expand word argument ...), the word naming what is called and its arguments - got (call-expand)"
    CheckV "call-expand: a macro of its name refused", ExpandRefusalId("(defmacro (call-expand x) x)"), "vla-defmacro-reserved-name"

    ' --- the prelude's dotimes builds its binding by list.
    CheckV "heads: dotimes builds its binding by list", _
        ExpandTrimmed("(sub s () (dotimes i 3 (debug-print i)))"), "(sub s () (for (i 1 3) (debug-print i)))"
End Sub

' VLA.11: hygiene by design, its third slice, the formula: a word a formula
' writes as one of Excel's names, on a sheet or not, that no lambda or let
' around it binds, refused once its form has expanded, the word, the text and
' the ref that writes it named, a let's names bound in order, a lambda's in its
' body, and a define's word in its own form keeping its own refusal; a ref, a
' head, funcall's function by name, a reference, a truth value, a numeral and a
' text passing; a lambda's parameter or a let's name spelled as a define's
' word, a parameter's or self refused where the walk meets it, a define's word
' elsewhere in the formula and a lambda outside one reading as they did.
' scripts/expand_golden.txt holds the same cases' whole records to vla-lang's.
Private Sub TestFormulaNames()
    ' --- a free word, refused once its form has expanded.
    CheckExpandErr "formula: a free word refused", "(formula-expand (+ taxrate 1))", _
        "formula: 'taxrate' in =taxrate+1 is no reference, and no lambda or let around it names it - write the reference it stands for, or (ref ""taxrate"") for one of Excel's names"
    CheckExpandErr "formula: a free word on a sheet refused", "(formula-expand (+ Model!Local 1))", _
        "or (ref ""Model"" ""Local"") for one of Excel's names"
    CheckExpandErr "formula: a let's name used before it binds refused", "(formula-expand (let x y y 1 x))", _
        "'y' in =LET(x,y,y,1,x)"
    CheckExpandErr "formula: a word outside its lambda refused", "(formula-expand (+ (funcall (lambda (x) x) 1) x))", _
        "'x' in =LAMBDA(x,x)(1)+x"
    CheckExpandErr "formula: a function handed in by its name refused", "(formula-expand (map (sequence 3) square))", _
        "(ref ""square"")"
    CheckExpandErr "formula: a free word in a macro's formula refused", _
        "(defmacro (total range) (formula-expand (* (sum range) rate))) (cell ""S"" ""A1"" (total A1:A9))", _
        "'rate' in =SUM(A1:A9)*rate"
    CheckExpandErr "formula: the form's first free word named", _
        "(begin (cell ""S"" ""A1"" (formula-expand (+ one 1))) (cell ""S"" ""A2"" (formula-expand (+ two 1))))", _
        "'one' in =one+1"
    CheckV "formula: a define's word in its own form keeps its refusal", _
        ExpandRefusalId("(begin (define rate A!B1) (cell ""S"" ""A1"" (formula-expand (+ rate 1))))"), "vla-define-used-in-its-form"

    ' --- what is no free word.
    CheckV "formula: a ref writes one of Excel's names", _
        ExpandTrimmed("(formula-expand (+ (ref ""taxrate"") (ref ""Model"" ""Local"")))"), """=taxrate+Model!Local"""
    CheckV "formula: a lambda binds its parameters", _
        ExpandTrimmed("(formula-expand (map (sequence 3) (lambda (x) (* x x))))"), """=MAP(SEQUENCE(3),LAMBDA(x,x*x))"""
    CheckV "formula: a let binds each name for what follows", _
        ExpandTrimmed("(formula-expand (let x 1 y (+ x 1) (* x y)))"), """=LET(x,1,y,x+1,x*y)"""
    CheckV "formula: a head is a function's name", _
        ExpandTrimmed("(formula-expand (myfunction 1))"), """=MYFUNCTION(1)"""
    CheckV "formula: funcall's function by name is a function's name", _
        ExpandTrimmed("(formula-expand (funcall sq 5))"), """=SQ(5)"""
    CheckV "formula: an array constant holds no name", _
        ExpandTrimmed("(formula-expand (sum (quote (1 2 3))))"), """=SUM({1,2,3})"""
    CheckV "formula: references, truth values, numerals and texts are no names", _
        ExpandTrimmed("(formula-expand (sum A1 Data!B2 A:A TRUE -2 ""text""))"), """=SUM(A1,Data!B2,A:A,TRUE,-2,\""text\"")"""

    ' --- a formula's own names, never the expander's words.
    CheckExpandErr "formula: a lambda's parameter spelled as a define refused", _
        "(define x 5) (formula-expand (lambda (x) (+ x 1)))", _
        "formula: a lambda's parameter 'x' is a define's word in this source - a word names one thing, so the formula's own name needs another"
    CheckV "formula: a lambda's later parameter spelled as a define refused", _
        ExpandRefusalId("(define x 5) (formula-expand (lambda (y x) (+ x y)))"), "vla-formula-name-taken"
    CheckExpandErr "formula: a let's name spelled as a define refused", _
        "(define x 5) (formula-expand (let x 1 (+ x 1)))", "a let's name 'x' is a define's word"
    CheckExpandErr "formula: a let's later name spelled as a define refused", _
        "(define x 5) (formula-expand (let y 1 x 2 (+ x y)))", "a let's name 'x'"
    CheckExpandErr "formula: a lambda's parameter spelled as a parameter refused", _
        "(parameter side 3) (formula-expand (lambda (side) side))", "'side' is a parameter's word in this source"
    CheckExpandErr "formula: a lambda's parameter named self refused", _
        "(formula-expand (lambda (self) 1))", "a lambda's parameter 'self' is the place a verb writes"
    CheckExpandErr "formula: a let's name self in a binding refused", _
        "(bind-expand ((self Tally!B1)) (formula-expand (let self 1 self)))", "a let's name 'self' is the place a verb writes"
    CheckV "formula: a define's word beside a lambda's parameter is replaced", _
        ExpandTrimmed("(define rate 5) (formula-expand (lambda (x) (* x rate)))"), "(begin)" & vbCrLf & """=LAMBDA(x,x*5)"""
    CheckV "formula: a define's word in a let's value is replaced", _
        ExpandTrimmed("(define rate 5) (formula-expand (let x rate (* x 2)))"), "(begin)" & vbCrLf & """=LET(x,5,x*2)"""
    CheckV "formula: a lambda outside a formula is a program's", _
        ExpandTrimmed("(define x 5) (cell ""S"" ""A1"" (lambda (x) x))"), "(begin)" & vbCrLf & "(cell ""S"" ""A1"" (lambda (x) 5))"
End Sub

' VLA.21: TestBoundWords - bind-expand binds the words its form names, 39 pins:
' any word of the source's own, as many as the form names, each read by the
' fold where it stands as a value and never at a head, in a text or in a quote;
' a value read under the bindings outside its form, the innermost binding of a
' word winning and one of other words hiding none, self a word among them; a
' macro's call reading the words, a primitive taking one as data, and a word a
' word again after its form; a module said as its rows, each row's word bound
' by the macro to the cell a function counted, and a define of the form taking
' a word the form bound; a word that names something else refused by what it
' already is, the first at fault before any value is read; a value that is no
' cell naming its word; a formula's own name never a word bound around it;
' and VlaSelfDepth 0 after every refusal. Each expected value is the port's
' record of the pin's source. scripts/expand_golden.txt holds the same
' meanings' whole records to vla-lang's. Wired after TestFormulaNames.
Private Sub TestBoundWords()
    ' --- any word of the source's own, as many as the form names.
    CheckV "bound: two words in a formula", _
        ExpandTrimmed("(bind-expand ((rate Patch!$B$4) (depth Patch!$B$5)) (formula-expand (* rate depth)))"), """=Patch!$B$4*Patch!$B$5"""
    CheckV "bound: a word under last", _
        ExpandTrimmed("(bind-expand ((rate Patch!$B$4) (depth Patch!$B$5)) (formula-expand (+ rate (last depth))))"), """=Patch!$B$4+Patch.last!$B$5"""
    CheckV "bound: read without case", _
        ExpandTrimmed("(bind-expand ((rate Patch!$B$4) (depth Patch!$B$5)) (f RATE Depth))"), "(f Patch!$B$4 Patch!$B$5)"
    CheckV "bound: a part of a word's place", _
        ExpandTrimmed("(bind-expand ((rate Patch!$B$4) (depth Patch!$B$5)) (range-expand depth))"), """$B$5"""
    CheckV "bound: a word's place moved", _
        ExpandTrimmed("(bind-expand ((rate Patch!$B$4) (depth Patch!$B$5)) (offset-expand rate 1 0))"), "(ref ""Patch"" ""$B$5"")"

    ' --- a head, a text and a quote are no places the walk reads a word.
    CheckV "bound: a head is no place", _
        ExpandTrimmed("(bind-expand ((rate Patch!$B$4) (depth Patch!$B$5)) (rate depth))"), "(rate Patch!$B$5)"
    CheckV "bound: a text and a quote are none", _
        ExpandTrimmed("(bind-expand ((rate Patch!$B$4) (depth Patch!$B$5)) (f ""rate"" (quote rate)))"), "(f ""rate"" (quote rate))"

    ' --- a value is read under the bindings outside its form, the innermost binding of a word wins,
    ' and a binding of other words hides none.
    CheckV "bound: a value is read outside its form", _
        ExpandTrimmed("(bind-expand ((rate A!B2)) (bind-expand ((depth (offset-expand rate 1 0)) (rate C!D4)) (f rate depth)))"), "(f C!D4 (ref ""A"" ""B3""))"
    CheckV "bound: the innermost wins and hides no other word", _
        ExpandTrimmed("(bind-expand ((self A!B2) (rate A!B3)) (bind-expand ((rate C!D4)) (f self rate)))"), "(f A!B2 C!D4)"
    CheckV "bound: self beside a word, as VLA.10 bound it", _
        ExpandTrimmed("(bind-expand ((self A!B2) (stop C!D4)) (formula-expand (+ (last self) stop)))"), """=A.last!B2+'C'!D4"""

    ' --- a macro's call reads the words, a primitive takes one as data, and a word is a word again after its form.
    CheckV "bound: a macro's call reads the words", _
        ExpandTrimmed("(defmacro (was word) (last word)) (bind-expand ((rate Patch!B4)) (formula-expand (- rate (was rate))))"), """=Patch!B4-Patch.last!B4"""
    CheckV "bound: a primitive takes a word as data", _
        ExpandTrimmed("(bind-expand ((rate A!B2)) (f (&expand ""x-"" rate) (symbol rate ""-before"")))"), "(f ""x-rate"" rate-before)"
    CheckV "bound: a word is a word again after its form", _
        ExpandTrimmed("(bind-expand ((rate A!B2)) (f rate)) (f rate)"), "(f A!B2)" & vbCrLf & "(f rate)"

    ' --- what the item is for: a module said as its rows, each row's word its cell, and a jack defined for the forms after.
    CheckV "bound: a macro binds the words its caller names", _
        ExpandTrimmed("(defexpand (places-from rows at) (quote-if (null? rows) (quote ()) (cons (list (car (car rows)) (ref ""Patch"" (&expand ""$B$"" at))) (places-from (cdr rows) (+expand at 1))))) (defmacro (circuit at & rows) (bind-expand (places-from rows at) (each-index (k row rows 0) (formula ""Patch"" (&expand ""B"" (+expand at k)) (formula-expand (car (cdr row))))))) (circuit 4 (rate 2) (depth (* rate 3)) (out (+ rate depth (last out))))"), "(begin" & vbCrLf & "    (formula ""Patch"" ""B4"" ""=2"")" & vbCrLf & "    (formula ""Patch"" ""B5"" ""=Patch!$B$4*3"")" & vbCrLf & "    (formula ""Patch"" ""B6"" ""=Patch!$B$4+Patch!$B$5+Patch.last!$B$6""))"
    CheckV "bound: a define of the form takes a word the form bound", _
        ExpandTrimmed("(bind-expand ((out Patch!$B$6)) (formula ""Patch"" ""B6"" (formula-expand (+ 1 (last out)))) (define out (ref ""Patch"" ""$B$6""))) (formula ""Mix"" ""B2"" (formula-expand (* 2 out)))"), "(begin (formula ""Patch"" ""B6"" ""=1+Patch.last!$B$6""))" & vbCrLf & "(formula ""Mix"" ""B2"" ""=2*Patch!$B$6"")"

    ' --- a word that names something else, each by what it already is.
    CheckV "word: one that reads as a cell", _
        ExpandTrimmed("(bind-expand ((B4 A!B2)) (f 1))"), "refused: bind-expand: 'B4' reads as a cell - a word names one thing, so give the place a word of its own"
    CheckV "word: one that reads as a cell on a sheet", _
        ExpandTrimmed("(bind-expand ((Data!B4 A!B2)) (f 1))"), "refused: bind-expand: 'Data!B4' reads as a cell - a word names one thing, so give the place a word of its own"
    CheckV "word: a number", _
        ExpandTrimmed("(bind-expand ((12 A!B2)) (f 1))"), "refused: bind-expand: '12' is a number - a word names one thing, so give the place a word of its own"
    CheckV "word: a truth value", _
        ExpandTrimmed("(bind-expand ((true A!B2)) (f 1))"), "refused: bind-expand: 'true' is a truth value - a word names one thing, so give the place a word of its own"
    CheckV "word: a keyword", _
        ExpandTrimmed("(bind-expand ((:rate A!B2)) (f 1))"), "refused: bind-expand: ':rate' is a keyword argument - a word names one thing, so give the place a word of its own"
    CheckV "word: a form of the language", _
        ExpandTrimmed("(bind-expand ((if A!B2)) (f 1))"), "refused: bind-expand: 'if' is a form of the language - a word names one thing, so give the place a word of its own"
    CheckV "word: an expand-time name", _
        ExpandTrimmed("(bind-expand ((each A!B2)) (f 1))"), "refused: bind-expand: 'each' is the expand-time loop form - a word names one thing, so give the place a word of its own"
    CheckV "word: a form of the formula syntax's own", _
        ExpandTrimmed("(bind-expand ((last A!B2)) (f 1))"), "refused: bind-expand: 'last' is a form of the formula syntax's own - a word names one thing, so give the place a word of its own"
    CheckV "word: a macro's name", _
        ExpandTrimmed("(defmacro (rate x) x) (bind-expand ((rate A!B2)) (f rate))"), "refused: bind-expand: 'rate' is a macro's name - a word names one thing, so give the place a word of its own"
    CheckV "word: a function's name", _
        ExpandTrimmed("(defexpand (rate x) x) (bind-expand ((rate A!B2)) (f rate))"), "refused: bind-expand: 'rate' is a function's name - a word names one thing, so give the place a word of its own"
    CheckV "word: a define's word", _
        ExpandTrimmed("(define rate A!B9) (bind-expand ((rate A!B2)) (f rate))"), "refused: bind-expand: 'rate' is a define's word in this source - a word names one thing, so give the place a word of its own"
    CheckV "word: a parameter's word", _
        ExpandTrimmed("(parameter rate 3) (bind-expand ((rate A!B2)) (f rate))"), "refused: bind-expand: 'rate' is a parameter's word in this source - a word names one thing, so give the place a word of its own"
    CheckV "word: bound twice in one form", _
        ExpandTrimmed("(bind-expand ((rate A!B2) (depth A!B3) (Rate A!B4)) (f rate))"), "refused: bind-expand: 'Rate' is bound twice in this form - a word names one thing, so give the place a word of its own"
    CheckV "word: self bound twice", _
        ExpandTrimmed("(bind-expand ((self A!B2) (self C!D4)) (formula-expand (last self)))"), "refused: bind-expand: 'self' is bound twice in this form - a word names one thing, so give the place a word of its own"
    CheckSelfRefused "word: the first at fault, before a value is read", _
        "(bind-expand ((rate (no-sheet-here B7)) (12 A!B2)) (f 1))", "vla-bind-expand-word"

    ' --- a value that is no cell names its word, and a formula's own name is never a word bound around it.
    CheckV "value: a range names its word", _
        ExpandTrimmed("(bind-expand ((rate A!B2) (depth A!B2:C3)) (f 1))"), "refused: bind-expand: depth is one cell on a sheet, and 'A!B2:C3' is a range - a fill binds its first cell, (first-cell-expand reference)"
    CheckSelfRefused "value: a word of no sheet", _
        "(bind-expand ((rate B2)) (f rate))", "vla-reference-no-sheet"
    CheckV "formula: a let's name spelled as a bound word", _
        ExpandTrimmed("(bind-expand ((rate A!B2)) (formula-expand (let rate 1 (+ rate 1))))"), "refused: formula: a let's name 'rate' is a word a bind-expand binds here - a word names one thing, so the formula's own name needs another"
    CheckV "formula: a lambda's later parameter spelled as one", _
        ExpandTrimmed("(bind-expand ((rate A!B2)) (formula-expand (lambda (x rate) (+ x rate))))"), "refused: formula: a lambda's parameter 'rate' is a word a bind-expand binds here - a word names one thing, so the formula's own name needs another"
    CheckSelfRefused "formula: a word no binding names is left free", _
        "(bind-expand ((rate A!B2)) (formula-expand (+ rate depth)))", "vla-formula-word-free"

    ' --- the wall's condition: a refusal leaves no word bound, at any depth.
    CheckSelfRefused "depth: a refusal in a body of two words", _
        "(bind-expand ((rate A!B2) (depth A!B3)) (formula-expand (no-such-function-name rate)))", "vla-formula-head-not-a-function"
    CheckSelfRefused "depth: a second value that is no cell", _
        "(bind-expand ((rate A!B2) (depth A!B2:B3)) (formula-expand rate))", "vla-bind-expand-not-a-cell"
    CheckSelfRefused "depth: an inner form's word at fault, one open", _
        "(bind-expand ((rate A!B2)) (bind-expand ((depth A!B3) (depth A!B4)) 1))", "vla-bind-expand-word"
    CheckV "depth: and a word is a word once its binding has closed", _
        ExpandTrimmed("(f rate)"), "(f rate)"
End Sub

' VLA.22: TestRefuseExpand - a refusal a source raises in its own words, 14 pins:
' reached, (refuse-expand piece ...) refuses with the words it was given, an
' atom's text as &expand joins it and a list as data, a brace in them the
' source's own; a branch that is not chosen never reaches it, in a function,
' in a template and standing alone, and a test left to run time reaches both;
' quoted, it is data; its own three refusals, no piece, pieces that come to
' no words and the word self among them; and its name the language's. Each
' expected value is the port's record of the pin's source. Wired after
' TestBoundWords.
Private Sub TestRefuseExpand()
    ' --- reached, it refuses with the words it was given: an atom's text as &expand joins it, a list as data.
    CheckV "refuse: its words, a list among them", _
        ExpandTrimmed("(refuse-expand ""a row is a knob, a keep, or a jack, and "" (quote (dial rate ""Rate"")) "" is none of the "" 3)"), "refused: a row is a knob, a keep, or a jack, and (dial rate ""Rate"") is none of the 3"
    CheckV "refuse: a text, a word, a number and a list", _
        ExpandTrimmed("(refuse-expand ""text "" word "" "" 1.5 "" "" (quote (""a"" b (c 2))))"), "refused: text word 1.5 (""a"" b (c 2))"
    CheckV "refuse: a brace is the source's own", _
        ExpandTrimmed("(refuse-expand ""a {slot} in a refusal's words is the source's own"")"), "refused: a {slot} in a refusal's words is the source's own"

    ' --- a branch that is not chosen never reaches it: in a function, in a template and standing alone.
    CheckV "refuse: a function's chosen branch, with what it was computing", _
        ExpandTrimmed("(defexpand (kind-of row) (cond ((eq? (car row) (quote knob)) ""a knob"") ((eq? (car row) (quote jack)) ""a jack"") (else (refuse-expand ""a row is a knob or a jack, and "" row "" is neither"")))) (f (kind-of (quote (dial out))))"), "refused: a row is a knob or a jack, and (dial out) is neither (computing (kind-of (dial out)))"
    CheckV "refuse: a function's branch not chosen", _
        ExpandTrimmed("(defexpand (kind-of row) (cond ((eq? (car row) (quote knob)) ""a knob"") ((eq? (car row) (quote jack)) ""a jack"") (else (refuse-expand ""a row is a knob or a jack, and "" row "" is neither"")))) (f (kind-of (quote (jack out))))"), "(f ""a jack"")"
    CheckV "refuse: a macro's chosen branch", _
        ExpandTrimmed("(defmacro (at-least n) (quote-if (<expand n 1) (refuse-expand ""at-least: "" n "" is under 1"") (f n))) (at-least 0)"), "refused: at-least: 0 is under 1"
    CheckV "refuse: a macro's branch not chosen", _
        ExpandTrimmed("(defmacro (at-least n) (quote-if (<expand n 1) (refuse-expand ""at-least: "" n "" is under 1"") (f n))) (at-least 2)"), "(f 2)"
    CheckV "refuse: standing alone in a branch not chosen", _
        ExpandTrimmed("(quote-if false (refuse-expand ""never"") (f 1))"), "(f 1)"
    CheckSelfRefused "refuse: under a test left to run time, reached", _
        "(cond ((> x 1) (refuse-expand ""a test left to run time reaches its branch"")) (else 1))", "vla-refuse-expand"
    CheckV "refuse: quoted, it is data", _
        ExpandTrimmed("(quote (refuse-expand ""kept""))"), "(quote (refuse-expand ""kept""))"

    ' --- its own three refusals, and its name the language's.
    CheckV "refuse: no piece", _
        ExpandTrimmed("(refuse-expand)"), "refused: refuse-expand expects at least 1 argument, got 0"
    CheckV "refuse: pieces that come to no words", _
        ExpandTrimmed("(refuse-expand """" """")"), "refused: refuse-expand: its pieces come to no words - a refusal says what is wrong, so give it a text that does"
    CheckSelfRefused "refuse: the word self among the pieces", _
        "(bind-expand ((self A!B2)) (refuse-expand ""at "" self))", "vla-self-in-a-primitive"
    CheckSelfRefused "refuse: its name is no macro's", _
        "(defmacro (refuse-expand x) x)", "vla-defmacro-reserved-name"
End Sub

' VLA.23: TestBinderAsBoundWord - a binder's name written as a bind-expand's
' word, 17 pins: refused where the binder is read, by what binds the word, a
' macro's parameter before any call, a rest parameter, a function's parameter,
' a loop's name and its index, a let-expand's name, any binding of the list
' and without case, the outer definition's in a nested one, and the word
' bound to another form of its own value; a binding's value and bindings that
' are computed read as any form is, a parameter at a head among them refused
' as VLA.11 refuses it; and the way the refusal names, the bindings computed,
' with what was never refused: the word bound to the binder's own value, a
' word of the template's own, a quote's datum and a quasiquote's shield. Each
' expected value is the port's record of the pin's source. Wired after
' TestRefuseExpand.
Private Sub TestBinderAsBoundWord()
    ' --- a binder's name written as a binding's word is refused where the binder is read, by what binds it.
    CheckV "binder: a macro's parameter, before any call", _
        ExpandTrimmed("(defmacro (row-at word at) (bind-expand ((word (ref ""Patch"" (&expand ""$B$"" at)))) (formula-expand (+ (last word) 1))))"), "refused: defmacro 'row-at': 'word' is the word of bind-expand's binding (word (ref ""Patch"" (&expand ""$B$"" at))), where a parameter is never replaced - give it another name to bind that word itself, or compute the bindings to bind the word it holds, (bind-expand (list (list word reference)) form ...)"
    CheckV "binder: a rest parameter", _
        ExpandTrimmed("(defmacro (places & word) (bind-expand ((word A!B2)) (f 1)))"), "refused: defmacro 'places': 'word' is the word of bind-expand's binding (word A!B2), where a rest parameter is never replaced - give it another name to bind that word itself, or compute the bindings to bind the word it holds, (bind-expand (list (list word reference)) form ...)"
    CheckV "binder: a function's parameter", _
        ExpandTrimmed("(defexpand (placed word) (bind-expand ((word A!B2)) (list word)))"), "refused: defexpand 'placed': 'word' is the word of bind-expand's binding (word A!B2), where a parameter is never replaced - give it another name to bind that word itself, or compute the bindings to bind the word it holds, (bind-expand (list (list word reference)) form ...)"
    CheckV "binder: a loop's name", _
        ExpandTrimmed("(each (word (quote (rate depth))) (bind-expand ((word A!B2)) (f word)))"), "refused: each: 'word' is the word of bind-expand's binding (word A!B2), where a loop's name is never replaced - give it another name to bind that word itself, or compute the bindings to bind the word it holds, (bind-expand (list (list word reference)) form ...)"
    CheckV "binder: a loop's index", _
        ExpandTrimmed("(each-index (k word (quote (rate depth)) 1) (bind-expand ((rate A!B2) (k A!B3)) (f word)))"), "refused: each-index: 'k' is the word of bind-expand's binding (k A!B3), where a loop's name is never replaced - give it another name to bind that word itself, or compute the bindings to bind the word it holds, (bind-expand (list (list k reference)) form ...)"
    CheckV "binder: a let-expand's name", _
        ExpandTrimmed("(let-expand ((word (quote rate))) (bind-expand ((word A!B2)) (f word)))"), "refused: let-expand: 'word' is the word of bind-expand's binding (word A!B2), where a let-expand's name is never replaced - give it another name to bind that word itself, or compute the bindings to bind the word it holds, (bind-expand (list (list word reference)) form ...)"
    CheckV "binder: any binding of the list, without case", _
        ExpandTrimmed("(defmacro (two word) (begin (f 1) (bind-expand ((rate A!B2) (WORD A!B3)) (f rate))))"), "refused: defmacro 'two': 'WORD' is the word of bind-expand's binding (WORD A!B3), where a parameter is never replaced - give it another name to bind that word itself, or compute the bindings to bind the word it holds, (bind-expand (list (list WORD reference)) form ...)"
    CheckV "binder: the outer definition's, in a nested one", _
        ExpandTrimmed("(defmacro (outer word) (defmacro (inner x) (bind-expand ((word A!B2)) (f word x))))"), "refused: defmacro 'outer': 'word' is the word of bind-expand's binding (word A!B2), where a parameter is never replaced - give it another name to bind that word itself, or compute the bindings to bind the word it holds, (bind-expand (list (list word reference)) form ...)"
    CheckV "binder: bound to another form of its own value", _
        ExpandTrimmed("(defmacro (m rate) (bind-expand ((rate (offset-expand rate 1 0))) (f rate)))"), "refused: defmacro 'm': 'rate' is the word of bind-expand's binding (rate (offset-expand rate 1 0)), where a parameter is never replaced - give it another name to bind that word itself, or compute the bindings to bind the word it holds, (bind-expand (list (list rate reference)) form ...)"

    ' --- a binding's value and bindings that are computed are read as any form is.
    CheckV "binder: a parameter at a head in a binding's value", _
        ExpandTrimmed("(defmacro (m f) (bind-expand ((rate (f 1))) (g rate)))"), "refused: defmacro 'm': 'f' stands at the head of (f 1), where a parameter is never replaced - give it another name to write the word itself there, write (call-expand f ...) to call what it holds, or (list f ...) to build a list headed by it"
    CheckV "binder: a parameter at a head in bindings computed", _
        ExpandTrimmed("(defmacro (m word) (bind-expand (list (word A!B2)) (f word)))"), "refused: defmacro 'm': 'word' stands at the head of (word A!B2), where a parameter is never replaced - give it another name to write the word itself there, write (call-expand word ...) to call what it holds, or (list word ...) to build a list headed by it"
    CheckV "binder: a parameter at the head of bindings computed", _
        ExpandTrimmed("(defmacro (m pairs) (bind-expand (pairs 1) (f 1)))"), "refused: defmacro 'm': 'pairs' stands at the head of (pairs 1), where a parameter is never replaced - give it another name to write the word itself there, write (call-expand pairs ...) to call what it holds, or (list pairs ...) to build a list headed by it"

    ' --- the way the refusal names, and what was never refused.
    CheckV "binder: the bindings computed bind the word a parameter holds", _
        ExpandTrimmed("(defmacro (row-at word at) (bind-expand (list (list word (ref ""Patch"" (&expand ""$B$"" at)))) (formula-expand (+ (last word) 1)))) (row-at tally 4)"), """=Patch.last!$B$4+1"""
    CheckV "binder: the word bound to the binder's own value", _
        ExpandTrimmed("(defmacro (m rate form) (bind-expand ((rate rate)) (f rate form))) (m Patch!B4 (g rate))"), "(f Patch!B4 (g Patch!B4))"
    CheckV "binder: a word of the template's own beside a parameter", _
        ExpandTrimmed("(defmacro (m at) (bind-expand ((rate (ref ""Patch"" at))) (f rate at))) (m ""B4"")"), "(f (ref ""Patch"" ""B4"") ""B4"")"
    CheckV "binder: a quote's datum is data", _
        ExpandTrimmed("(defmacro (m word) (f (quote (bind-expand ((word A!B2)) word)))) (m rate)"), "(f (quote (bind-expand ((rate A!B2)) rate)))"
    CheckV "binder: a quasiquote's shield keeps the word", _
        ExpandTrimmed("(defmacro (m word) (quasiquote (bind-expand ((word A!B2)) (f word (unquote word))))) (m rate)"), "(f A!B2 rate)"
End Sub

' VLA.24: TestWordTest - (word? x), a word told from a text, a number and a
' list, 14 pins: a word, a text and the empty text, numbers, a list and the
' empty list, the truth values, a keyword and a word that reads as a cell;
' what a primitive answers told the same way; a define's word by its form's
' kind, a word a form binds and self words; a writer that tells a bare word
' from a value and an expression; its count, and its name the language's.
' Each expected value is the port's record of the pin's source. Wired after
' TestBinderAsBoundWord.
Private Sub TestWordTest()
    ' --- a word is an atom that is no text and no number, and a list is none.
    CheckV "word?: a word", _
        ExpandTrimmed("(word? (quote rate))"), "true"
    CheckV "word?: a text", _
        ExpandTrimmed("(word? ""rate"")"), "false"
    CheckV "word?: the empty text", _
        ExpandTrimmed("(word? """")"), "false"
    CheckV "word?: numbers", _
        ExpandTrimmed("(list (word? 5) (word? -3) (word? 2.5) (word? 1e3))"), "(false false false false)"
    CheckV "word?: a list, the empty list and a view cdr made", _
        ExpandTrimmed("(list (word? (quote (a b))) (word? (quote ())) (word? (cdr (quote (a b)))))"), "(false false false)"
    CheckV "word?: the truth values, a keyword and a word that reads as a cell", _
        ExpandTrimmed("(list (word? true) (word? false) (word? (quote :rate)) (word? (quote B5)))"), "(true true true true)"

    ' --- what a primitive answers is told the same way.
    CheckV "word?: a word fused, a text joined, a number computed and a list's first", _
        ExpandTrimmed("(list (word? (symbol ""gate-"" 2)) (word? (&expand ""gate-"" 2)) (word? (+expand 1 2)) (word? (car (quote (a b)))))"), "(true false false true)"

    ' --- read as every primitive's argument is: a define's word is its form's kind, and a word a form binds is a word.
    CheckV "word?: a define's word, by its form", _
        ExpandTrimmed("(define stop State!B12) (define side (ref ""Side"" ""A1"")) (define size 9) (list (word? stop) (word? side) (word? size))"), "(begin)" & vbCrLf & "(begin)" & vbCrLf & "(begin)" & vbCrLf & "(true false false)"
    CheckV "word?: a word a form binds, and self", _
        ExpandTrimmed("(bind-expand ((rate Patch!$B$4)) (f (word? rate) (list? rate) (word? self)))"), "(f true false true)"

    ' --- what it is for: a writer that takes a bare word, a number, a text or an expression.
    CheckV "word?: a writer tells a bare word from a value and an expression", _
        ExpandTrimmed("(defmacro (knob address value) (quote-if (list? value) (formula ""Patch"" address (formula-expand value)) (quote-if (word? value) (formula ""Patch"" address (formula-expand value)) (cell ""Patch"" address value)))) (bind-expand ((rate Patch!$B$4)) (knob ""C2"" rate) (knob ""C3"" 0.5) (knob ""C4"" ""saw"") (knob ""C5"" (* rate 2)))"), "(begin" & vbCrLf & "    (formula ""Patch"" ""C2"" ""=Patch!$B$4"")" & vbCrLf & "    (cell ""Patch"" ""C3"" 0.5)" & vbCrLf & "    (cell ""Patch"" ""C4"" ""saw"")" & vbCrLf & "    (formula ""Patch"" ""C5"" ""=Patch!$B$4*2""))"

    ' --- its count, and its name the language's.
    CheckV "word?: no argument", _
        ExpandTrimmed("(word?)"), "refused: word? expects exactly 1 argument(s), got 0"
    CheckV "word?: two arguments", _
        ExpandTrimmed("(word? (quote a) (quote b))"), "refused: word? expects exactly 1 argument(s), got 2"
    CheckV "word?: its name is no macro's", _
        ExpandTrimmed("(defmacro (word? x) x)"), "refused: defmacro 'word?': 'word?' is the word-test primitive and cannot be a macro name"
    CheckV "word?: its name is no define's", _
        ExpandTrimmed("(define word? A1)"), "refused: define 'word?': 'word?' is the word-test primitive, and a define binds a word of the source's own"
End Sub

' VLA.8: the reference's stack, measured for a function's nested calls where a
' call stands deepest, at the form depth's own limit (the 64th list): a
' function nesting n calls, for n from 8 by 8 to upTo, each attempt written to
' the log before it is made, so that a run Excel cannot finish still names the
' last depth it held; the limit raised for the run (VlaSetFunctionDepthLimit)
' and restored on every way out. Run it in a workbook with nothing unsaved:
' VlaFunctionDepthProbe "<a folder of yours>\vla8_depth.txt". A stop's trail
' names the innermost call, (nest k) inside (nest n) the call n - k + 1 deep;
' the limit is half the depth the stack gives out at (the scoping's decision
' 7): Excel's ran out 29 deep, (nest 4) inside (nest 32), so 14 (2026-11-18).
Public Sub VlaFunctionDepthProbe(ByVal logPath As String, Optional ByVal upTo As Long = 512)
    Dim n As Long, fired As Long, i As Long
    Dim wrapOpen As String, wrapClose As String, src As String
    For i = 1 To 63
        wrapOpen = wrapOpen & "(f "
        wrapClose = wrapClose & ")"
    Next
    ProbeLogLine logPath, "VlaFunctionDepthProbe: nested calls at list depth 64, from 8 by 8 to " & upTo
    VLA.VlaSetFunctionDepthLimit upTo + 1
    On Error GoTo failed
    For n = 8 To upTo Step 8
        ProbeLogLine logPath, "trying " & n
        src = "(defexpand (nest n) (quote-if (=expand n 0) 0 (+expand 1 (nest (-expand n 1))))) " & wrapOpen & "(nest " & n & ")" & wrapClose
        VLA.VlaExpandText src, True, fired
        ProbeLogLine logPath, "held " & n
    Next
    VLA.VlaSetFunctionDepthLimit 0
    ProbeLogLine logPath, "done: every depth to " & upTo & " held"
    Exit Sub
failed:
    Dim d As String, num As Long
    num = Err.Number: d = Err.Description
    VLA.VlaSetFunctionDepthLimit 0
    ProbeLogLine logPath, "stopped at " & n & ": error " & num & ", " & d
End Sub

' VLA.8: one line appended to the probe's log, the file closed after it, so
' that a run Excel cannot finish keeps every line written before.
Private Sub ProbeLogLine(ByVal logFile As String, ByVal lineText As String)
    Dim fh As Integer
    fh = FreeFile
    Open logFile For Append As #fh
    Print #fh, lineText
    Close #fh
End Sub

' VLA.18: the first form a text reads as, a string as its token (its leading
' quote and its text) and a list written flat, or "(no form)".
Private Function RawFirstForm(ByVal src As String) As String
    Dim c As Collection
    Set c = VlaReadForms(src)
    If c.Count = 0 Then
        RawFirstForm = "(no form)"
    ElseIf IsObject(c.Item(1)) Then
        RawFirstForm = VlaWriteForm(c.Item(1))
    Else
        RawFirstForm = CStr(c.Item(1))
    End If
End Function

' VLA.18: every form a text reads as, each written flat, joined by " | ".
Private Function RawReadAll(ByVal src As String) As String
    Dim c As Collection
    Dim v As Variant
    Dim r As String
    Set c = VlaReadForms(src)
    For Each v In c
        If Len(r) > 0 Then r = r & " | "
        r = r & VlaWriteForm(v)
    Next v
    RawReadAll = r
End Function

' VLA.18: the reader's refusal of a text, its id and its words, or "".
Private Function RawReadRefused(ByVal src As String) As String
    Dim c As Collection
    Dim d As String
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    Set c = VlaReadForms(src)
    d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then RawReadRefused = VLA_Messages.VlaLastRaisedMsgId() & ": " & d
End Function

' ---------------------------------------------------------------------
'  TABLESPEC (BETA_REARVIEW.md's own entry) depth-safety proof - the
'  same TestListopsDepthSafety discipline applied to tablespec/
'  tablespec-row (scripts/english.vla) instead of the acceptance test's
'  own walk-rows: tablespec is ALSO a self-recursive macro, so it
'  inherits the identical ExpandMacros depth>200 guard, unchanged.
'  tablespec/tablespec-row are redefined inline here rather than loaded
'  from scripts/english.vla - this test proves the WALK MECHANISM in
'  isolation via bare VlaExpandText (no vocabulary loader needed, same
'  reason TestListopsStdlib tests prelude.vla functions directly) -
'  TestTablespec (VLA_Tests_Grammar.bas) separately proves the REAL
'  copy composes with the vocabulary loader end to end.
'  20 rows, not a larger guessed number: tablespec does MORE work per
'  row than walk-rows (seven field accessors plus a tablespec-row call,
'  not one debug-print), so 20 - walk-rows' own already-proven-safe
'  number - is the honest, evidence-grounded claim; LISTOPS-BUDGET's
'  own first-round mistake was guessing a larger number was safe
'  without a live test, disproven by a real host run.
'
'  TABLESPEC-SCALE / TABLESPECSCALE.0: 250 rows - this item's own
'  original documented ceiling - now expands cleanly instead of failing,
'  `ExpandMacros`'s trampolined head-chain (VLA.bas) having uncoupled
'  row count from native VBA stack usage entirely, regardless of
'  tablespec's own heavier per-row work. A new 2000-row case proves this
'  at genuinely large, realistic table scale (TABLESPEC-SCALE's own
'  motivating case: "a 250-row pricing sheet is entirely ordinary" no
'  longer needs hedging); a new 5500-row case proves the trampoline's
'  own new, purely-logical 5000 cap still fires loudly for TABLESPEC's
'  own heavier shape, not just the lighter ones TestListopsBudget/
'  TestListopsDepthSafety already cover.
' ---------------------------------------------------------------------
Private Sub TestTablespecDepthSafety()
    Dim t As String
    Dim fired As Long
    Dim gen As String
    gen = "(defmacro (tablespec-row name doc body pattern call testsentence testcall) " & _
          "(begin (defmacro (name n) doc body) (english-vla pattern call) (test-success testsentence testcall))) " & _
          "(defmacro (tablespec spec) (quote-if (null? spec) (begin) " & _
          "(begin (tablespec-row (car (car spec)) (cadr (car spec)) (car (cddr (car spec))) " & _
          "(cadr (cddr (car spec))) (caddr (cddr (car spec))) " & _
          "(cadr (cddr (cddr (car spec)))) (caddr (cddr (cddr (car spec))))) " & _
          "(tablespec (cdr spec)))))"

    Dim items As String, i As Long
    items = ""
    For i = 1 To 20
        If Len(items) > 0 Then items = items & " "
        items = items & "(row" & i & " ""d"" (debug-print " & i & ") ""p"" (c) ""s"" (c))"
    Next
    Dim n20 As Long, d20 As String
    On Error Resume Next
    Err.Clear
    t = VlaExpandText(gen & " (tablespec (quote (" & items & ")))", True, fired)
    n20 = Err.Number
    d20 = Err.Description
    On Error GoTo 0
    ' First live run found this substring check itself broken, not the
    ' walk: VlaExpandText renders through WritePretty (VLA.bas), which
    ' line-wraps any list whose flat form exceeds 90 columns (indent
    ' included) - a 20-row nested-begin tree trips that well before row
    ' 20, splitting "debug-print" and "20" across a line break, so the
    ' contiguous substring was never going to be there regardless of
    ' whether the walk itself was correct. Stripping whitespace first
    ' makes the check indifferent to how the pretty-printer wraps.
    Dim tFlat As String
    tFlat = Replace(Replace(t, vbCrLf, ""), " ", "")
    Report "tablespec-depth: a 20-row walk expands completely, reaching the last row", _
           n20 = 0 And InStr(1, tFlat, "debug-print20", vbTextCompare) > 0, _
           "err: " & d20 & " / len: " & Len(t)

    ' TABLESPEC-SCALE / TABLESPECSCALE.0: pre-sized array + Join, not
    ' `items2 = items2 & ...` in the loop - naive concatenation is
    ' O(n^2) in the result's length (VLA.bas's own SbAdd comment,
    ' "dominant at 5,000"), confirmed live - Excel visibly hanging on
    ' this test's own 2000/5500-row siblings below before this fix, this
    ' test's own rows being wider strings per item than the plain-number
    ' chains elsewhere, making the blowup worse, not better.
    Dim parts250t() As String
    ReDim parts250t(1 To 250)
    For i = 1 To 250
        parts250t(i) = "(row" & i & " ""d"" (debug-print " & i & ") ""p"" (c) ""s"" (c))"
    Next
    Dim items2 As String
    items2 = Join(parts250t, " ")
    Dim n250 As Long, d250 As String
    ' Second bug this test's own first live run found: `t` reused across
    ' calls without resetting - fixed the same way below (each block now
    ' clears `t` before its own VlaExpandText call, honest about what
    ' THIS call actually produced, not a stale carry-over).
    t = ""
    On Error Resume Next
    Err.Clear
    t = VlaExpandText(gen & " (tablespec (quote (" & items2 & ")))", True, fired)
    n250 = Err.Number
    d250 = Err.Description
    On Error GoTo 0
    Dim t250Flat As String
    t250Flat = Replace(Replace(t, vbCrLf, ""), " ", "")
    Report "tablespec-depth: a 250-row walk now expands completely - the trampolined chain has no native-stack cost per row", _
           n250 = 0 And InStr(1, t250Flat, "debug-print250", vbTextCompare) > 0, _
           "err: " & d250 & " / len: " & Len(t)

    ' TABLESPEC-SCALE / TABLESPECSCALE.0: 2000/5500 rows - genuinely
    ' large, realistic table scale, not just a token step past the old
    ' ceiling. Gated on mRunScaleTests, same reasoning as
    ' TestListopsDepthSafety's own 5500-row case above: tablespec walks
    ' via the same cdr/ListTail (VLA.bas), which copies the ENTIRE
    ' remaining tail on every call - O(n^2) total, several minutes at
    ' 5500 rows (worse than walk-rows's own equivalent case, since
    ' tablespec does more work per row too), a pre-existing cost the
    ' trampoline never touched. See mRunScaleTests's own declaration
    ' above; run VlaSelfTestScale instead of VlaSelfTest to include
    ' this when a change actually touches ExpandMacros/cdr/ListTail/
    ' tablespec's own walk.
    If mRunScaleTests Then
        VLA_DevRig.VlaProfileScale True   ' P-PRELUDE: the scale leg
        Dim parts2000t() As String
        ReDim parts2000t(1 To 2000)
        For i = 1 To 2000
            parts2000t(i) = "(row" & i & " ""d"" (debug-print " & i & ") ""p"" (c) ""s"" (c))"
        Next
        Dim items2000 As String
        items2000 = Join(parts2000t, " ")
        Dim n2000 As Long, d2000 As String
        t = ""
        On Error Resume Next
        Err.Clear
        t = VlaExpandText(gen & " (tablespec (quote (" & items2000 & ")))", True, fired)
        n2000 = Err.Number
        d2000 = Err.Description
        On Error GoTo 0
        Dim t2000Flat As String
        t2000Flat = Replace(Replace(t, vbCrLf, ""), " ", "")
        Report "tablespec-depth: a 2000-row walk expands completely - realistic table scale, well past the old native-stack ceiling", _
               n2000 = 0 And InStr(1, t2000Flat, "debug-print2000", vbTextCompare) > 0, _
               "err: " & d2000 & " / len: " & Len(t)

        ' TABLESPEC-SCALE / TABLESPECSCALE.0: past the trampoline's own
        ' new, purely-logical 5000 cap (ExpandMacros, VLA.bas) - fails
        ' loudly for TABLESPEC's own heavier per-row shape too.
        Dim parts5500t() As String
        ReDim parts5500t(1 To 5500)
        For i = 1 To 5500
            parts5500t(i) = "(row" & i & " ""d"" (debug-print " & i & ") ""p"" (c) ""s"" (c))"
        Next
        Dim items5500 As String
        items5500 = Join(parts5500t, " ")
        Dim n5500 As Long, d5500 As String
        t = ""
        On Error Resume Next
        Err.Clear
        t = VlaExpandText(gen & " (tablespec (quote (" & items5500 & ")))", True, fired)
        n5500 = Err.Number
        d5500 = Err.Description
        On Error GoTo 0
        Report "tablespec-depth: a 5500-row walk - past the trampoline's own 5000 cap - fails loudly, never a silent partial expansion", _
               n5500 <> 0 And Len(t) = 0 And InStr(1, d5500, "5000", vbTextCompare) > 0, _
               "err: " & d5500 & " / text: " & Left$(t, 200)
        VLA_DevRig.VlaProfileScale False
    End If
End Sub

' ---------------------------------------------------------------------
'  LISTOPS.0 follow-up: identity/cadr/caddr/length/reverse/append/
'  quote-map/quote-reduce, prelude.vla's own new small standard library
'  over the nine LISTOPS primitives. Always loaded (prelude.vla is
'  prepended to every compile), so tested directly via VlaExpandText,
'  same as TestListops's own primitives - no vocabulary/English layer
'  involved at all. VLA.8, its second slice: length, reverse, append,
'  quote-map, quote-reduce and the filter this header once called
'  absent, quote-filter, are functions (defexpand), so a value they
'  compute reaches a primitive, a test and a loop's list. The nine pins
'  first written stand, the arity's text a function's; the twelve after
'  them hold what the macros could not do, a long list looping in a
'  tail call, a source's own definition of a name refused by name (a
'  macro of it replaced the prelude's in silence), and the docstrings
'  (doc) and apropos read.
'  First live run (768/3... no, 781/2) found TWO real bugs, both fixed
'  in prelude.vla, neither caught by tracing beforehand: (1) append's
'  first version produced garbage - (append (quote (1 2)) (quote (3
'  4))) came back "((1 2) reverse 3 4)", not "(1 2 3 4)" - fixed by a
'  continuation-passing redesign (append-reverse-onto), see prelude.vla
'  for the full trace. (2) "map"/"reduce" were already Excel's own
'  native dynamic-array function names, already in real use inside
'  alonzo.vla's own deflambda bodies - a global macro of the same name
'  silently intercepted them and broke TestAlonzoLib. Renamed to
'  quote-map/quote-reduce; the assertions below were updated to match,
'  not just the append fix.
' ---------------------------------------------------------------------
Private Sub TestListopsStdlib()
    Dim t As String
    Dim fired As Long
    Dim longList As String
    Dim k As Long

    t = VlaExpandText("(identity 5)", True, fired)
    CheckFrags "listops-stdlib: identity returns its argument unchanged", t, Array("5")

    t = VlaExpandText("(cadr (quote (1 2 3)))", True, fired)
    CheckFrags "listops-stdlib: cadr is the second element", t, Array("2")

    t = VlaExpandText("(caddr (quote (1 2 3)))", True, fired)
    CheckFrags "listops-stdlib: caddr is the third element", t, Array("3")

    ' COND.0/LISTOPS-EXPAND follow-up: length now folds to a genuine
    ' compile-time literal via +expand (was a runtime sum of 1s before
    ' - see prelude.vla's own comment at length's definition for the
    ' full accumulator-safety trace). Expands all the way to the bare
    ' atom "3", no wrapping form left at all - same shape cadr/caddr's
    ' own pins above already check for.
    t = VlaExpandText("(length (quote (a b c)))", True, fired)
    CheckFrags "listops-stdlib: length folds to a compile-time literal via +expand", t, Array("3")

    CheckExpandErr "listops-stdlib: length still refuses the wrong arity, a function's now", _
        "(length (quote (a b c)) (quote (d e)))", "function 'length' expects 1 argument(s), got 2"

    t = VlaExpandText("(reverse (quote (1 2 3)))", True, fired)
    CheckFrags "listops-stdlib: reverse, accumulator-style, reverses a quoted list", t, Array("(3 2 1)")

    t = VlaExpandText("(append (quote (1 2)) (quote (3 4)))", True, fired)
    CheckFrags "listops-stdlib: append concatenates two quoted lists in order (regression pin - this exact call produced garbage before the fix)", t, Array("(1 2 3 4)")

    t = VlaExpandText("(defmacro (double x) (+ x x)) (quote-map double (quote (1 2 3)))", True, fired)
    CheckFrags "listops-stdlib: quote-map applies an ordinary macro to every element, in order", t, _
               Array("(+ 1 1)", "(+ 2 2)", "(+ 3 3)")

    t = VlaExpandText("(defmacro (add a b) (+ a b)) (quote-reduce add 0 (quote (1 2 3)))", True, fired)
    CheckFrags "listops-stdlib: quote-reduce folds an ordinary macro left to right, starting from init", t, _
               Array("(+ (+ (+ 0 1) 2) 3)")

    ' VLA.8, its second slice: what a function of the library computes is a
    ' value where a value is read.
    t = VlaExpandText("(cell ""S"" ""A1"" (+expand (length (quote (a b c))) 1))", True, fired)
    CheckFrags "listops-stdlib: length's value is a number a primitive adds to", t, _
               Array("(cell ""S"" ""A1"" 4)")

    t = VlaExpandText("(cell ""S"" ""A1"" (append (reverse (quote (2 1))) (quote (3 4))))", True, fired)
    CheckFrags "listops-stdlib: append reads a call handed in as the list it computes", t, _
               Array("(cell ""S"" ""A1"" (1 2 3 4))")

    t = VlaExpandText("(cell ""S"" ""A1"" (reverse (quote ())))", True, fired)
    CheckFrags "listops-stdlib: reverse of the empty list is the empty list", t, _
               Array("(cell ""S"" ""A1"" ())")

    t = VlaExpandText("(defexpand (square x) (*expand x x)) (cell ""S"" ""A1"" (quote-map square (quote (1 2 3))))", True, fired)
    CheckFrags "listops-stdlib: quote-map over a function computes each value", t, _
               Array("(cell ""S"" ""A1"" (1 4 9))")

    t = VlaExpandText("(defexpand (add a b) (+expand a b)) (cell ""S"" ""A1"" (quote-reduce add 0 (quote (1 2 3 4))))", True, fired)
    CheckFrags "listops-stdlib: quote-reduce over a function folds to a number", t, _
               Array("(cell ""S"" ""A1"" 10)")

    t = VlaExpandText("(defexpand (big? n) (>expand n 2)) (cell ""S"" ""A1"" (quote-filter big? (quote (1 5 2 7))))", True, fired)
    CheckFrags "listops-stdlib: quote-filter keeps what its test answers true for, in order", t, _
               Array("(cell ""S"" ""A1"" (5 7))")

    t = VlaExpandText("(defexpand (big? n) (>expand n 9)) (cell ""S"" ""A1"" (quote-filter big? (quote (1 5 2 7))))", True, fired)
    CheckFrags "listops-stdlib: quote-filter keeping nothing is the empty list", t, _
               Array("(cell ""S"" ""A1"" ())")

    CheckExpandErr "listops-stdlib: quote-filter refuses a macro's test by name, naming its calls", _
        "(defmacro (big? n) (> n 2)) (quote-filter big? (quote (1 5)))", _
        "test must resolve to true or false, got a list (computing (quote-filter big? (1 5)) > (quote-filter-onto big? (1 5) ()))"

    ' A long list loops: each walk's call of itself stands in a tail place,
    ' so it spends no stack, 3,002 calls of the fuel's 5,000.
    longList = ""
    For k = 1 To 3000
        longList = longList & " a"
    Next k
    t = VlaExpandText("(cell ""S"" ""A1"" (length (quote (" & longList & "))))", True, fired)
    CheckFrags "listops-stdlib: length of 3,000 elements loops in a tail call", t, _
               Array("(cell ""S"" ""A1"" 3000)")

    CheckExpandErr "listops-stdlib: a source's macro of a library function's name is refused by name", _
        "(defmacro (length x) x) (length 1)", "defmacro 'length': 'length' is a function's name in this source"

    t = TryTranspile("listops-stdlib: (doc) reads a function's docstring", "(sub t () (doc length))")
    If Len(t) > 0 Then
        CheckFrags "listops-stdlib: (doc) reads a function's docstring", t, _
                   Array("Debug.Print ""length: how many elements a quoted list has""")
    End If

    Report "listops-stdlib: apropos lists the library's functions, each said to be one", _
           InStr(1, VlaAproposText("reverse"), "reverse - a quoted list's elements in the other order (expand-time function)", vbTextCompare) > 0, _
           Left$(VlaAproposText("reverse"), 160)
End Sub

' ---------------------------------------------------------------------
'  S2 pins: rule-usage profiling. Firings count once each and
'  accumulate; the claiming construct counts once per top-level
'  sentence; vocab test: proofs deliberately do NOT count; counters
'  are text-keyed, so they outlive grammar resets; the report lists
'  loaded-but-never-fired rules (the dead-rule view G1 will read).
' ---------------------------------------------------------------------
Private Sub TestRuleUsage()
    EnglishRuleUsageReset
    EnglishResetGrammar
    Dim junk As String
    junk = EnglishToVla("Create a number called t." & vbCrLf & "Set t to 5.")
    CheckV "usage: a fired rule is counted once", _
           EnglishRuleUsageCount("rule: set {v:var} to {e:expr}"), 1
    CheckV "usage: the claiming construct is counted", _
           EnglishRuleUsageCount("form: the Create declaration"), 1
    junk = EnglishToVla("Set t to 6.")
    CheckV "usage: counts accumulate across translations", _
           EnglishRuleUsageCount("rule: set {v:var} to {e:expr}"), 2

    EnglishRuleUsageReset
    EnglishResetGrammar
    Dim v As String
    v = "(english-vla ""warm cell {r:text}""" & vbLf & _
        "    (set! (. (range {r}) interior.color) vbyellow))" & vbLf & _
        "(test-success ""Warm cell B2.""" & vbLf & _
        "    (set! (. (range ""b2"") interior.color) vbyellow))"
    EnglishLoadVocabularyText v, "usage-vocab"
    CheckV "usage: vocab proofs are not usage", _
           EnglishRuleUsageCount("rule: warm cell {r:text}"), 0
    junk = EnglishToVla("Warm cell C3.")
    CheckV "usage: a loaded rule's real firing counts", _
           EnglishRuleUsageCount("rule: warm cell {r:text}"), 1
    EnglishResetGrammar
    CheckV "usage: counters survive a grammar reset", _
           EnglishRuleUsageCount("rule: warm cell {r:text}"), 1
    Dim rep As String
    rep = EnglishRuleUsage()
    Report "usage: never-fired rules are listed", _
           InStr(1, rep, "grow {v:var} by {e:expr}", vbTextCompare) > 0, _
           Left$(rep, 200)
    EnglishRuleUsageReset
    CheckV "usage: reset clears counts", _
           EnglishRuleUsageCount("rule: warm cell {r:text}"), 0
End Sub

' ---------------------------------------------------------------------
'  S3 pins: the message seam. Dialog CONTENT is now a pinnable
'  artifact - the V5.2 class of defect (a dialog talking nonsense,
'  invisible to every test) gets its regression home here. The
'  capture flag is restored OFF at section end no matter what, so a
'  dev session after a self-test still gets real dialogs.
' ---------------------------------------------------------------------
Private Sub TestMessageSeam()
    VlaMessageCapture True
    VlaShowError "boom happened"
    Dim cap As String
    cap = VlaCapturedMessages()
    Report "seam: captured message carries text and default title", _
           InStr(1, cap, "Frazaro: boom happened", vbTextCompare) > 0, cap
    VlaShowError "second thing"
    cap = VlaCapturedMessages()
    Report "seam: messages accumulate in order", _
           InStr(1, cap, "boom happened", vbTextCompare) > 0 And _
           InStr(1, cap, "second thing", vbTextCompare) > InStr(1, cap, "boom happened", vbTextCompare), cap
    VlaShowError "titled thing", "My Title"
    cap = VlaCapturedMessages()
    Report "seam: a custom title is honored", _
           InStr(1, cap, "My Title: titled thing", vbTextCompare) > 0, cap
    VlaMessageCapture True
    CheckV "seam: re-enabling capture clears the log", VlaCapturedMessages(), ""

    ' The generated step-failure dialog routes through the seam; the
    ' user's own Show dialog does NOT - both pinned on one program.
    ' U.25: by way of VlaReportStop, which shows it through the seam
    ' when nothing armed it (TestRunStops pins that half).
    EnglishResetGrammar
    Dim vla As String
    vla = EnglishToVla("Create a number called t." & vbCrLf & "Show t.")
    CheckFrags "seam: step infra routes through the seam", vla, _
               Array("(vlareportstop vla-step (vla-step-text vla-step) err.description)")
    Report "u25: the step infra no longer says ""Excel says""", _
           InStr(1, vla, "Excel says", vbTextCompare) = 0, Left$(Norm(vla), 200)
    Report "seam: the user's Show keeps its own dialog", _
           InStr(1, vla, "(msgbox t)", vbTextCompare) > 0, Left$(Norm(vla), 200)
    Report "seam: no raw msgbox remains in the step infra", _
           InStr(1, Replace(vla, "(msgbox t)", ""), "(msgbox", vbTextCompare) = 0, _
           Left$(Norm(vla), 200)

    ' S3.2: the informational sibling rides the same capture.
    VlaMessageCapture True
    VlaShowInfo "gentle news"
    Report "seam: info messages ride the same capture", _
           InStr(1, VlaCapturedMessages(), "Frazaro: gentle news", vbTextCompare) > 0, _
           VlaCapturedMessages()

    ' S3.2 (owner catch): the step table quotes the user's ORIGINAL
    ' sentence - binary compare, because case is the whole point
    ' (the parsed rendition would read "create a number called Total"
    ' in lowercase).
    Dim vla2 As String
    EnglishStepTracking True   ' the step table only exists when
                               ' tracking is on (its resting default)
    vla2 = EnglishToVla("Create a number called Total.")
    Report "seam: step table quotes the original sentence", _
           InStr(1, vla2, "Create a number called Total. [line 1]", vbBinaryCompare) > 0, _
           Left$(Norm(vla2), 240)
    VlaMessageCapture False
End Sub

' ---------------------------------------------------------------------
'  METAPROOF.1 pins: RaiseMsg remembers the refusal it raised - its id and
'  its finished words - so a proof can name WHICH refusal fired by its
'  stable id, not by English words a rewording breaks. Err is read into
'  locals before On Error GoTo 0, which clears it.
'
'  NOT pinned here, and why: that a raise which fails before it has words
'  - an unknown id, a slot left unfilled - remembers nothing. Writing either
'  call would need a RaiseMsg that tools/check_message_slots.ps1 refuses
'  anywhere in src/, tests included, and rightly. The property holds by
'  construction instead (RaiseMsg builds the words before it remembers
'  anything), and the proof runner does not lean on it: a remembered id
'  counts only when the error caught carries the remembered words.
' ---------------------------------------------------------------------
Private Sub TestMessageRecorder()
    Dim d As String
    Dim n As Long

    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    Err.Clear
    VLA_Messages.RaiseMsg "vla-source-not-found", "path", "zz-recorder.vla"
    n = Err.Number
    d = Err.Description
    On Error GoTo 0
    Report "recorder: a refusal raised by id is remembered by that id", _
           VLA_Messages.VlaLastRaisedMsgId() = "vla-source-not-found", _
           "got [" & VLA_Messages.VlaLastRaisedMsgId() & "], err " & n
    Report "recorder: ...with the very words it raised", _
           Len(d) > 0 And VLA_Messages.VlaLastRaisedMsgText() = d And InStr(1, d, "zz-recorder.vla", vbBinaryCompare) > 0, _
           "remembered [" & VLA_Messages.VlaLastRaisedMsgText() & "] against raised [" & d & "]"

    VLA_Messages.VlaClearLastRaisedMsg
    Report "recorder: clearing forgets the id and the words", _
           Len(VLA_Messages.VlaLastRaisedMsgId()) = 0 And Len(VLA_Messages.VlaLastRaisedMsgText()) = 0, _
           "still [" & VLA_Messages.VlaLastRaisedMsgId() & "]"
End Sub

' ---------------------------------------------------------------------
'  KERNEL.2 pins: the distro manifest as the add-in builder reads it
'  (VLA_Build.bas, one directive a line): the phrasebook chain in load
'  order with its paths collapsed under the folder, the add-in's file
'  name, a line's quoted strings with their escapes, and the refusals a
'  manifest earns by name, pinned through the message recorder.
' ---------------------------------------------------------------------
Private Sub TestDistroManifest()
    Dim m As String
    m = "; a note" & vbCrLf & _
        "(distro ""mine""" & vbCrLf & _
        "  (title ""T"")" & vbCrLf & _
        "  (prelude ""../../scripts/prelude.vla"")" & vbCrLf & _
        "  (phrasebook ""english"" ""../../scripts/polyglotta/english.vla"")" & vbCrLf & _
        "  (dialect ""pirate"" ""../../scripts/polyglotta/pirate.vla"")" & vbCrLf & _
        "  (addin ""Frazaro_Mine.xlam""))" & vbCrLf
    Dim chain As Variant
    chain = VLA_Build.VlaDistroChain(m, "C:\repo\distros\mine")
    Report "distro: a manifest with no overlay gives a chain of one", _
           UBound(chain) = LBound(chain), "got " & (UBound(chain) - LBound(chain) + 1) & " file(s)"
    Report "distro: the base's path is resolved under the folder with its .. collapsed", _
           chain(LBound(chain)) = "C:\repo\scripts\polyglotta\english.vla", "got " & chain(LBound(chain))
    Dim m2 As String
    m2 = Replace(m, "  (dialect", "  (overlay ""espanol"" ""../../scripts/polyglotta/espanol.vla"")" & vbCrLf & "  (dialect")
    chain = VLA_Build.VlaDistroChain(m2, "C:\repo\distros\espanol")
    ' Two files, then the last one: asked in two steps, since VBA's And
    ' would index the array whatever the count was.
    Dim overlayOk As Boolean
    overlayOk = (UBound(chain) - LBound(chain) = 1)
    If overlayOk Then overlayOk = (chain(UBound(chain)) = "C:\repo\scripts\polyglotta\espanol.vla")
    Report "distro: an overlay follows the base in the chain", overlayOk, "got " & Join(chain, " | ")
    Report "distro: the add-in's file name comes off (addin ...)", _
           VLA_Build.VlaDistroAddin(m, "C:\repo\distros\mine") = "Frazaro_Mine.xlam", _
           "got " & VLA_Build.VlaDistroAddin(m, "C:\repo\distros\mine")
    Dim s As Collection
    Set s = VLA_Build.VlaDistroStrings("  (title ""say \""hi\"" and \\ back"")")
    Dim escapesOk As Boolean
    escapesOk = (s.Count = 1)
    If escapesOk Then escapesOk = (s(1) = "say ""hi"" and \ back")
    Report "distro: a line's quoted strings read \"" and \\ as the reader does", escapesOk, _
           "got " & s.Count & " string(s)"
    Report "distro: a manifest naming no phrasebook is refused by name", _
           DistroRefusalId(Replace(m, "(phrasebook ", "(phrasebok "), "C:\repo\distros\mine", False) = "distro-manifest-invalid", _
           "got [" & VLA_Messages.VlaLastRaisedMsgId() & "]"
    Report "distro: two (distro ...) forms are refused by name", _
           DistroRefusalId(m & "(distro ""two"")", "C:\repo\distros\mine", False) = "distro-manifest-invalid", _
           "got [" & VLA_Messages.VlaLastRaisedMsgId() & "]"
    Report "distro: a second overlay is refused by name", _
           DistroRefusalId(Replace(m2, "  (overlay", "  (overlay ""x"" ""x.vla"")" & vbCrLf & "  (overlay"), "C:\repo\distros\espanol", False) = "distro-manifest-invalid", _
           "got [" & VLA_Messages.VlaLastRaisedMsgId() & "]"
    Report "distro: a manifest naming no add-in file is refused by name", _
           DistroRefusalId(Replace(m, "  (addin ""Frazaro_Mine.xlam""))", "  (readme ""README.md""))"), "C:\repo\distros\mine", True) = "distro-manifest-invalid", _
           "got [" & VLA_Messages.VlaLastRaisedMsgId() & "]"
End Sub

' The id of the refusal a manifest earns from the chain reader, or from
' the add-in-name reader when forAddin is True; empty when nothing refused.
Private Function DistroRefusalId(ByVal manifestText As String, ByVal folder As String, ByVal forAddin As Boolean) As String
    Dim v As Variant
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    If forAddin Then
        v = VLA_Build.VlaDistroAddin(manifestText, folder)
    Else
        v = VLA_Build.VlaDistroChain(manifestText, folder)
    End If
    On Error GoTo 0
    DistroRefusalId = VLA_Messages.VlaLastRaisedMsgId()
End Function

' ---------------------------------------------------------------------
'  TER-10 and U.25 pins: a Run that stops names its sentence and row,
'  and puts its sheets back. The put-back is sheet surgery the pure
'  suite cannot reach (the live steps own it); what is pinned here is
'  every piece it stands on - the line marks the interpreter's Run asks
'  for, the interpreter's at-line (a stop leaves the innermost line, a
'  finished block puts its own back, a Try's labels still resolve
'  inside its wrapper), the compiled program's stop hook both ways, and
'  the words the Run ends with.
' ---------------------------------------------------------------------
Private Sub TestRunStops()
    Dim vla As String
    EnglishResetGrammar

    ' The line marks: at-line alone, and only when asked for.
    EnglishStepTracking False
    EnglishLineMarks True
    vla = EnglishToVla("Create a number called t." & vbCrLf & "Set t to 5.")
    EnglishLineMarks False
    CheckFrags "ter10: line marks wrap each sentence in its own line", vla, _
               Array("(at-line 1", "(at-line 2")
    Report "ter10: line marks carry no step machinery", _
           InStr(1, vla, "vla-step", vbTextCompare) = 0 And InStr(1, vla, "vlatraceon", vbTextCompare) = 0 _
           And InStr(1, vla, "vla-fail", vbTextCompare) = 0, Left$(Norm(vla), 200)
    vla = EnglishToVla("Create a number called t." & vbCrLf & "Set t to 5.")
    EnglishStepTracking True
    Report "ter10: without them an untracked translation is as it was", _
           InStr(1, vla, "(at-line", vbTextCompare) = 0, Left$(Norm(vla), 200)

    ' The interpreter's at-line: run as a begin, the line back to 0 after.
    Dim frame As Object
    Set frame = VLA_Interpreter.VlaInterpret("(sub main () (at-line 3 (dim x) (set! x 1)) (at-line 4 (dim y) (set! y (+ x 1))))")
    CheckV "ter10: the interpreter runs what an at-line wraps", VLA_Runtime.VlaDictGet(frame, "y"), 2
    CheckV "ter10: a finished run leaves no line", VLA_Interpreter.VlaInterpreterLine(), 0

    ' A stop leaves the line it happened on, the innermost one...
    Dim stopLine As Long, stopWhat As String
    RunStopProbe "(sub main () (at-line 2 (dim x) (set! x 1)) (at-line 5 (vlatextbeside ""abc"" ""#"" ""before"" ""first"")))", _
                 stopLine, stopWhat
    CheckV "ter10: a stop names its line", stopLine, 5
    Report "ter10: and the stop keeps its own words", InStr(1, stopWhat, "'#' is not in 'abc'", vbTextCompare) > 0, stopWhat
    RunStopProbe "(sub main () (at-line 2 (if true (then (at-line 3 (vlatextbeside ""abc"" ""#"" ""before"" ""first""))))))", _
                 stopLine, stopWhat
    CheckV "ter10: a stop inside a block names the sentence inside it", stopLine, 3
    ' ...and a sentence that finished puts its block's line back.
    RunStopProbe "(sub main () (at-line 2 (begin (at-line 3 (dim x)) (vlatextbeside ""abc"" ""#"" ""before"" ""first""))))", _
                 stopLine, stopWhat
    CheckV "ter10: a finished inner sentence puts the block's line back", stopLine, 2

    ' Through the translator: a Try's labels sit inside its own wrapper
    ' and still resolve, and a stop after it names its own row.
    EnglishStepTracking False
    EnglishLineMarks True
    vla = EnglishToVla("Create a number called q." & vbCrLf & _
                       "Try:" & vbCrLf & _
                       "  (vlatextbeside ""abc"" ""#"" ""before"" ""first"")" & vbCrLf & _
                       "" & vbCrLf & _
                       "Set q to 1.")
    Dim vlaStop As String
    vlaStop = EnglishToVla("Create a number called q." & vbCrLf & _
                           "If q is 0:" & vbCrLf & _
                           "  Set q to 2." & vbCrLf & _
                           "  (vlatextbeside ""abc"" ""#"" ""after"" ""last"")" & vbCrLf & _
                           "" & vbCrLf & _
                           "Set q to 3.")
    EnglishLineMarks False
    EnglishStepTracking True
    Dim tryOk As Boolean
    On Error Resume Next
    Set frame = Nothing
    Set frame = VLA_Interpreter.VlaInterpret(vla)
    tryOk = (Err.Number = 0)
    On Error GoTo 0
    Report "ter10: a Try inside its line mark still catches", tryOk, Left$(Norm(vla), 240)
    If tryOk Then
        CheckV "ter10: and the sentence after it runs", VLA_Runtime.VlaDictGet(frame, "q"), 1
    Else
        Report "ter10: and the sentence after it runs", False, "the run raised"
    End If
    CheckV "ter10: a caught failure leaves no line", VLA_Interpreter.VlaInterpreterLine(), 0
    RunStopProbe vlaStop, stopLine, stopWhat
    CheckV "ter10: a translated program's stop names its row", stopLine, 4

    ' The compiled program's stop hook: shown through the seam when
    ' nothing armed it, recorded - the first one only - when the Run
    ' button did.
    VlaMessageCapture True
    VlaArmStopReport False
    VlaReportStop 3, "Set t to 5. [line 3]", "boom"
    Dim cap As String
    cap = VlaCapturedMessages()
    Report "u25: an unarmed stop is shown through the seam, step and sentence first", _
           InStr(1, cap, "Something went wrong at step 3:", vbTextCompare) > 0 And _
           InStr(1, cap, "Set t to 5. [line 3]", vbTextCompare) > 0 And _
           InStr(1, cap, "boom", vbTextCompare) > 0, cap
    Report "u25: without ""Excel says""", InStr(1, cap, "Excel says", vbTextCompare) = 0, cap
    CheckV "u25: and nothing is recorded", VlaStopReport(), ""
    VlaMessageCapture True
    VlaArmStopReport True
    VlaReportStop 4, "A. [line 4]", "first"
    VlaReportStop 9, "B. [line 9]", "second"
    CheckV "u25: an armed stop is recorded, the first one kept", VlaStopReport(), "A. [line 4]" & vbLf & "first"
    CheckV "u25: and shows nothing", VlaCapturedMessages(), ""
    VlaArmStopReport False
    CheckV "u25: disarming clears the record", VlaStopReport(), ""
    VlaMessageCapture False

    ' The step text a compiled stop hands back, split into sentence and line.
    Dim ln As Long, sent As String
    sent = VlaIdeSplitStepText("Put x into cell A1. [line 12]", ln)
    CheckV "u25: step text splits into its sentence and line", sent & "|" & ln, "Put x into cell A1.|12"
    sent = VlaIdeSplitStepText("Say ""[line 3]"" now. [line 4]", ln)
    CheckV "u25: the last [line N] is the line", sent & "|" & ln, "Say ""[line 3]"" now.|4"
    sent = VlaIdeSplitStepText("an unknown step", ln)
    CheckV "u25: no line on the end leaves the text whole", sent & "|" & ln, "an unknown step|0"
    sent = VlaIdeSplitStepText("x [line 1a]", ln)
    CheckV "u25: a line that is not a whole number is no line", sent & "|" & ln, "x [line 1a]|0"

    ' The words the Run ends with.
    Dim m As String
    m = VlaIdeStopMessage(12, "Set part to the text before ""#"" in code.", "'#' is not in 'abc'.", "", "", "Output, GText", "")
    CheckFrags "u25: the stop message names line, sentence, words and what went back", m, _
               Array("The run stopped at line 12:" & vbCrLf & "Set part to the text before ""#"" in code.", _
                     "'#' is not in 'abc'.", "Put back as they were before the run: Output, GText.", _
                     "stays as it is.")
    Report "u25: and says nothing of a removal that did not happen", InStr(1, m, "Removed", vbTextCompare) = 0, m
    m = VlaIdeStopMessage(0, "", "boom", "", "", "Output", "Summary, Notes")
    CheckFrags "u25: a stop with no line, and the sheets the run made", m, _
               Array("The run stopped." & vbCrLf, "Removed the sheets the run had created: Summary, Notes.")
    m = VlaIdeStopMessage(3, "Go to sheet Q.", "boom", "Permission denied", "GText", "Output", "")
    CheckFrags "u25: a put-back that failed says which sheet, and names Undo", m, _
               Array("Put back as they were before the run: Output.", _
                     "The sheet 'GText' could not be put back (Permission denied) - Undo Last Run can try again.")
    m = VlaIdeStopMessage(3, "Go to sheet Q.", "boom", "", "", "", "")
    CheckFrags "u25: nothing to put back is said plainly", m, Array("There was nothing to put back.")
End Sub

' TER-10: run VLA the interpreter must stop in, and hand back the line it
' stopped on and what it said (-1 and "" when it did not stop).
Private Sub RunStopProbe(ByVal vla As String, ByRef stopLine As Long, ByRef stopWhat As String)
    stopLine = -1
    stopWhat = ""
    On Error Resume Next
    VLA_Interpreter.VlaInterpret vla
    If Err.Number <> 0 Then
        stopWhat = Err.Description
        stopLine = VLA_Interpreter.VlaInterpreterLine()
    End If
    On Error GoTo 0
End Sub


' ---------------------------------------------------------------------
'  S4.2 pins: the resolve check - the probe's replacement, and unlike
'  the probe it is PURE STRING WORK, so the self-test can hold the
'  whole contract: clean programs pass (live, against the real
'  manifest), a typo'd vla-helper is named, in-program definitions
'  count, hyphen/underscore spellings unify, string literals never
'  trip it, and the at-line marker threads the source line to the
'  refusal. The sheet-target gate (S4.3) is sheet surgery the
'  self-test cannot reach - the verification loop and D3 own it.
' ---------------------------------------------------------------------
Private Sub TestResolveCheck()
    Dim missing As String
    Dim ml As Long

    ' Live end-to-end: a real tracked translation resolves cleanly -
    ' the step infra's own (vlareportstop ...) call proves the manifest
    ' path against the actual runtime module.
    EnglishResetGrammar
    EnglishStepTracking True
    Dim vla As String
    vla = EnglishToVla("Create a number called t.")
    missing = EnglishResolveCheck(vla, ml)
    CheckV "resolve: a real tracked program resolves cleanly", missing, ""

    missing = EnglishResolveCheck("(sub main () (vlacolr ""#fff""))", ml)
    CheckV "resolve: a typo'd helper is named", missing, "vlacolr"

    missing = EnglishResolveCheck("(sub vla-mine () (set! x 1))" & vbCrLf & _
                                  "(sub main () (vla-mine))", ml)
    CheckV "resolve: in-program definitions count", missing, ""

    missing = EnglishResolveCheck("(sub main () (vla-show-error ""x""))", ml)
    CheckV "resolve: hyphen and underscore spellings unify", missing, ""

    missing = EnglishResolveCheck("(sub main () (debug-print ""(vlacolr)""))", ml)
    CheckV "resolve: string literals never trip it", missing, ""

    missing = EnglishResolveCheck("(sub main () (at-line 7 (vlacolr 1)))", ml)
    Report "resolve: the at-line marker threads the line", _
           missing = "vlacolr" And ml = 7, "got '" & missing & "' at line " & ml

    Dim man As String
    man = VlaHelperManifest()
    Report "resolve: the manifest is live and populated", _
           InStr(1, man, " vlacolor ", vbTextCompare) > 0 And _
           InStr(1, man, " vlashowerror ", vbTextCompare) > 0, Left$(man, 160)
End Sub

' ---------------------------------------------------------------------
'  S5 pins: the runtime trace. The emission contract (every tracked
'  step carries the guarded call, and it survives to VBA under the
'  names the runtime provides) plus the seam's own semantics (order,
'  clearing, off-means-silent). The full Run-with-trace is the
'  verification loop's smoke; F1's parity harness is the consumer.
'  The trace flag is restored OFF at section end unconditionally.
' ---------------------------------------------------------------------
Private Sub TestRuntimeTrace()
    EnglishResetGrammar
    EnglishStepTracking True
    ' L2.2 (owner-directed hardening): the two engine calls here were
    ' bare - the exact hazard L2.1 hit one section down - so a
    ' translation or transpile raise killed the suite mid-run. Both
    ' now ride the guards; each pin still reports exactly once on
    ' every path (a skipped dependent pin reports FAIL explicitly,
    ' never silently vanishing from the printout).
    Dim vla As String
    vla = TryEnglish("trace: every tracked step carries the guarded call", _
                     "Create a number called t." & vbCrLf & "Set t to 5.")
    Dim vbaOut As String
    If Len(vla) > 0 Then
        CheckFrags "trace: every tracked step carries the guarded call", vla, _
                   Array("(if (vlatraceon) (then (vlatracestep 1 (vla-step-text 1))))", _
                         "(if (vlatraceon) (then (vlatracestep 2 (vla-step-text 2))))")
        vbaOut = TryTranspile("trace: the calls survive to VBA under runtime names", vla)
        If Len(vbaOut) > 0 Then
            Report "trace: the calls survive to VBA under runtime names", _
                   InStr(1, vbaOut, "vlatraceon", vbTextCompare) > 0 And _
                   InStr(1, vbaOut, "vlatracestep", vbTextCompare) > 0, _
                   Left$(Norm(vbaOut), 200)
        End If
    Else
        Report "trace: the calls survive to VBA under runtime names", False, _
               "skipped - the translation above failed"
    End If

    VlaTrace True
    VlaTraceStep 1, "Alpha. [line 1]"
    VlaTraceStep 2, "Beta. [line 2]"
    Dim rep As String
    rep = VlaTraceReport()
    Report "trace: steps log in execution order with their text", _
           InStr(1, rep, "Alpha. [line 1]", vbTextCompare) > 0 And _
           InStr(1, rep, "Beta. [line 2]", vbTextCompare) > InStr(1, rep, "Alpha. [line 1]", vbTextCompare), _
           rep
    VlaTrace True
    Report "trace: re-enabling clears the log", _
           InStr(1, VlaTraceReport(), "Alpha", vbTextCompare) = 0, VlaTraceReport()
    VlaTrace False
    VlaTraceStep 3, "Gamma. [line 3]"
    Report "trace: off means silent", _
           InStr(1, VlaTraceReport(), "Gamma", vbTextCompare) = 0, VlaTraceReport()
    CheckV "trace: the guard reads the flag", VlaTraceOn(), False
End Sub

' ---------------------------------------------------------------------
'  L2: VlaTry's pure half. VlaTryBuild (VLA_DevRig - dev-only calling
'  dev-only, both absent from the add-in by the same build list) is
'  plain string work, so the self-test holds its whole contract:
'  splitting, hoisting, string/comment paren-blindness, the refusal.
'  The inject/run/delete half mutates the live project (module-level
'  state loss included), so it belongs to the verification loop's
'  Immediate-window smoke - the trace's precedent (S5).
'
'  L2.1 (maiden-run incident, owner-caught): the defmacro pin was
'  written in the WRONG DIALECT - "(defmacro twice (x) ...)" where
'  this engine's shape is "(defmacro (twice x) ...)", name and
'  params in one signature list (the prelude and the L1 pins both
'  say so) - and the raise it drew (NthList, "expected a list at
'  position 2") escaped a BARE VlaTranspile call and killed the
'  whole suite mid-run. Two fixes: the pin now speaks the engine's
'  dialect, and every transpile in this section rides TryTranspile,
'  which reports FAIL under the pin's own name instead of crashing -
'  a self-test must never be able to die on the code it judges.
'  (TestRuntimeTrace's bare VlaTranspile calls carried the same
'  latent hazard on engine-generated input; hardened at the owner's
'  word as L2.2 - see that section and TryEnglish below.)
' ---------------------------------------------------------------------
Private Sub TestVlaTry()
    Dim b As String, t As String
    b = VlaTryBuild("(debug-print 1)")
    CheckFrags "vlatry: a bare statement wraps in the scratch sub", b, _
               Array("(sub vla-scratch ()", "(debug-print 1)")
    t = TryTranspile("vlatry: the scratch transpiles runnable", b)
    If Len(t) > 0 Then
        CheckFrags "vlatry: the scratch transpiles runnable", t, _
                   Array("Sub vla_scratch", "Debug.Print 1", "End Sub")
    End If

    b = VlaTryBuild("(defmacro (twice x) (begin x x))" & vbCrLf & "(twice (debug-print 7))")
    t = TryTranspile("vlatry: a defmacro hoists top-level and its body call expands", b)
    If Len(t) > 0 Then
        Dim p1 As Long
        p1 = InStr(1, t, "Debug.Print 7", vbTextCompare)
        Report "vlatry: a defmacro hoists top-level and its body call expands", _
               p1 > 0 And InStr(p1 + 1, t, "Debug.Print 7", vbTextCompare) > p1, _
               Left$(Norm(t), 160)
    End If

    b = VlaTryBuild("(debug-print 9) (sub helper () (debug-print 2)) (helper)")
    Dim ps As Long
    ps = InStr(1, b, "(sub vla-scratch", vbTextCompare)
    Report "vlatry: definitions hoist above the scratch; calls ride the body in order", _
           ps > 0 And InStr(1, b, "(sub helper", vbTextCompare) > 0 And _
           InStr(1, b, "(sub helper", vbTextCompare) < ps And _
           InStr(ps, b, "(debug-print 9)", vbTextCompare) > ps And _
           InStr(ps, b, "(helper)", vbTextCompare) > InStr(ps, b, "(debug-print 9)", vbTextCompare), _
           Left$(Norm(b), 160)

    b = VlaTryBuild("(debug-print "");smile("")" & vbCrLf & _
                    "; a comment (with parens" & vbCrLf & "(debug-print 3)")
    Report "vlatry: strings and comments never miscount parens", _
           InStr(1, b, "(debug-print "");smile("")", vbTextCompare) > 0 And _
           InStr(1, b, "(debug-print 3)", vbTextCompare) > 0 And _
           InStr(1, b, "a comment", vbTextCompare) = 0, _
           Left$(Norm(b), 160)

    b = VlaTryBuild("(dim g Long) (set! g 3)")
    t = TryTranspile("vlatry: dim stays a procedure local in the scratch body", b)
    If Len(t) > 0 Then
        Dim pm As Long
        pm = InStr(1, t, "Sub vla_scratch", vbTextCompare)
        Report "vlatry: dim stays a procedure local in the scratch body", _
               pm > 0 And InStr(pm, t, "Dim g As Long", vbTextCompare) > pm And _
               InStr(pm, t, "g = 3", vbTextCompare) > pm, _
               Left$(Norm(t), 160)
    End If

    t = TryTranspile("vlatry: empty input still builds a runnable scratch", VlaTryBuild(""))
    If Len(t) > 0 Then
        CheckFrags "vlatry: empty input still builds a runnable scratch", t, _
                   Array("Sub vla_scratch")
    End If

    ' Rule 9's caveat honored: this refusal is VlaTryBuild's own
    ' (the raise exists by construction in the splitter), so the pin
    ' proves the shipped message, not an assumed strictness.
    Dim errd As String
    On Error Resume Next
    b = VlaTryBuild("(debug-print 1")
    errd = Err.Description
    On Error GoTo 0
    Report "vlatry: an unclosed '(' refuses at build", _
           InStr(1, errd, "unclosed", vbTextCompare) > 0, "got: " & errd
End Sub

' ---------------------------------------------------------------------
'  L3 goldens: the prelude growth - binding forms and control
'  spellings, templates only. Same conventions as the C1 prelude
'  pins (AssertVla fragments) plus one expansion golden through
'  L1's instrument; every manual engine call rides a guard, the
'  L2.1 rule - a section must not be able to crash the suite.
' ---------------------------------------------------------------------
Private Sub TestPreludeGrowth()
    AssertVla "macro: let-one binds, assigns, and runs the body", _
              "(sub t () (let-one x 5 (debug-print x)))", _
              "x As Variant", "x = 5", "Debug.Print x"
    AssertVla "macro: let-one splices a multi-statement body", _
              "(sub t () (let-one x 5 (debug-print x) (set! x 6)))", _
              "x = 6"
    AssertVla "macro: let-one-as carries the type", _
              "(sub t () (let-one-as n Long 5 (debug-print n)))", _
              "n As Long", "n = 5"
    AssertVla "macro: if-not is unless's twin spelling", _
              "(sub t () (if-not (> x 1) (debug-print x)))", _
              "If (Not (x > 1)) Then"
    AssertVla "macro: while-not compiles to Do While Not", _
              "(sub t () (while-not (= x 3) (inc! x)))", _
              "Do While (Not (x = 3))", "Loop"

    ' comment: the positive and the negative in one pin - the
    ' neighbor statement survives, the disabled code truly vanishes.
    Dim t As String
    t = TryTranspile("macro: comment vanishes, neighbors survive", _
                     "(sub t () (comment (set! x 999)) (set! y 1))")
    If Len(t) > 0 Then
        Report "macro: comment vanishes, neighbors survive", _
               InStr(1, t, "y = 1", vbTextCompare) > 0 And _
               InStr(1, t, "999", vbTextCompare) = 0, Left$(Norm(t), 160)
    End If
    t = TryTranspile("macro: empty comment is legal", "(sub t () (comment))")
    If Len(t) > 0 Then
        CheckFrags "macro: empty comment is legal", t, Array("Sub t", "End Sub")
    End If

    ' The expansion golden through L1's instrument: the roadmap's
    ' let-one expansion, verbatim (Norm rides over the printer's
    ' line breaks - only the datums are the contract).
    Dim fired As Long
    Dim d As String
    On Error Resume Next
    t = VlaExpandText("(let-one x 5 (debug-print x))", True, fired)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "expand: let-one golden", False, "expand error: " & d
    Else
        CheckFrags "expand: let-one golden", t, _
                   Array("(begin (dim x) (set! x 5) (debug-print x))")
    End If
End Sub

' ---------------------------------------------------------------------
'  L5: the guide's quoted refusals, kept honest. VLA_GUIDE's new
'  template-limits section quotes two loader messages verbatim;
'  rule 9 says a documented refusal must be proven to exist, so
'  these pins lock doc and code together. The second is doubly a
'  SENTINEL: the keyword-delimited split ("& body :rescue & handler")
'  is RECORDED in the guide as the approved future shape but not
'  implemented - it must refuse today, and whoever implements it
'  will fail this pin and be sent to update the guide's paragraph.
' ---------------------------------------------------------------------
Private Sub TestTemplateLimits()
    Dim d As String
    Dim junk As String
    On Error Resume Next
    junk = VlaTranspile("(defmacro (bad-mac x &) (begin x))")
    d = Err.Description
    On Error GoTo 0
    Report "limits: '&' without a rest name refuses as the guide quotes", _
           InStr(1, d, "'&' must be followed by a rest parameter", vbTextCompare) > 0, _
           "got: " & d
    d = ""
    On Error Resume Next
    junk = VlaTranspile("(defmacro (try-mac & body :rescue & handler) (begin body))")
    d = Err.Description
    On Error GoTo 0
    Report "limits: the guide's future shape still refuses today (sentinel)", _
           InStr(1, d, "rest parameter must be last", vbTextCompare) > 0, _
           "got: " & d
End Sub

' IN.1: the head table is new machinery with no caller yet (VLA.bas's
' Select Case arms are still authoritative), so these are sanity
' checks on the catalog itself, not behavior pins - the count is a
' printed baseline (LESSONS.md: "baselines must print themselves"),
' not a magic number to defend.
Private Sub TestHeadTable()
    Report "headtable: builds without a duplicate-key error", _
           VlaHeadTableCount() > 0, "count: " & VlaHeadTableCount()

    Report "headtable: row count is the printed baseline (66)", _
           VlaHeadTableCount() = 66, "got: " & VlaHeadTableCount()

    Dim ifRow As Collection
    Set ifRow = VlaHeadTableRow("if")
    Report "headtable: 'if' resolves to EmitIf, formula-supported", _
           Not ifRow Is Nothing, "if: not found"
    If Not ifRow Is Nothing Then
        Report "headtable: 'if' row detail", _
               CStr(ifRow.Item(HT_VBA)) = "EmitIf" And CStr(ifRow.Item(HT_FORMULA)) = "yes", _
               "vba=[" & CStr(ifRow.Item(HT_VBA)) & "] formula=[" & CStr(ifRow.Item(HT_FORMULA)) & "]"
        Report "headtable: the interpreter column is empty for every row (IN.2 not built)", _
               Len(CStr(ifRow.Item(HT_INTERP))) = 0, "if row's interpreter cell: [" & CStr(ifRow.Item(HT_INTERP)) & "]"
    End If

    Dim rawRow As Collection
    Set rawRow = VlaHeadTableRow("raw")
    Report "headtable: 'raw' is flagged export-only", _
           Not rawRow Is Nothing, "raw: not found"
    If Not rawRow Is Nothing Then
        Report "headtable: 'raw' export-only flag", _
               CBool(rawRow.Item(HT_EXPORTONLY)) = True, "got: " & CBool(rawRow.Item(HT_EXPORTONLY))
    End If

    Report "headtable: lookup folds case invariantly (SET! finds set!)", _
           Not VlaHeadTableRow("SET!") Is Nothing, "SET!: not found"

    Report "headtable: an unknown symbol returns Nothing, not an error", _
           VlaHeadTableRow("not-a-real-form") Is Nothing, "expected Nothing"

    Report "headtable: the summary line names the row count", _
           InStr(1, VlaHeadTableSummary(), "66 forms", vbBinaryCompare) > 0, _
           "got: " & VlaHeadTableSummary()

    ' LX.4: VlaHeadTableRow's own alias scan (the catalog-lookup path,
    ' not VlaHeadTableAliasMap - the emitter's own O(1) path is proven
    ' separately by TestHeadAlias below).
    Dim aliasRow As Collection
    Set aliasRow = VlaHeadTableRow("fijar!")
    Report "headtable: alias 'fijar!' resolves to the 'set!' row", _
           (Not aliasRow Is Nothing), "fijar!: not found via VlaHeadTableRow"
    If Not aliasRow Is Nothing Then
        CheckV "headtable: 'fijar!' row's own symbol reads 'set!'", _
               CStr(aliasRow.Item(HT_SYMBOL)), "set!"
    End If
    Report "headtable: alias lookup also folds case (FIJAR! finds set!)", _
           Not VlaHeadTableRow("FIJAR!") Is Nothing, "FIJAR!: not found"
End Sub

' IN5.0: pins the export-only column IN.5 adjudicated - the exact set
' of symbols, not just "some are true," so a future accidental edit to
' BuildRows fails loudly instead of drifting unnoticed. Also proves the
' negative for the nine corrected rows (sub/function/type/enum/public/
' private/include/at-line/doc) by name, not just by the total count -
' two wrong rows swapping True for False on DIFFERENT symbols could
' still sum to the right total. The finding this item made: nine forms
' were marked export-only by rote in an earlier pass, not by reason
' checked against the actual emitter code, and turned out not to be.
Private Sub TestHeadTableExportOnly()
    Dim rows As Collection
    Set rows = VlaHeadTableRows()
    Dim gotList As String
    Dim row As Variant
    For Each row In rows
        If CBool(row.Item(HT_EXPORTONLY)) Then
            If Len(gotList) > 0 Then gotList = gotList & ","
            gotList = gotList & CStr(row.Item(HT_SYMBOL))
        End If
    Next
    CheckV "in5: the adjudicated export-only set is exactly raw, deflambda, lambda", _
           gotList, "raw,deflambda,lambda"

    Dim corrected As Variant
    corrected = Array("sub", "function", "type", "enum", "public", "private", "include", "at-line", "doc")
    Dim i As Long
    Dim allFalse As Boolean
    allFalse = True
    Dim detail As String
    For i = LBound(corrected) To UBound(corrected)
        Dim r As Collection
        Set r = VlaHeadTableRow(CStr(corrected(i)))
        If r Is Nothing Then
            allFalse = False
            detail = detail & CStr(corrected(i)) & "=not-found "
        ElseIf CBool(r.Item(HT_EXPORTONLY)) Then
            allFalse = False
            detail = detail & CStr(corrected(i)) & "=still-True "
        End If
    Next
    Report "in5: the nine corrected rows (sub/function/type/enum/public/private/include/at-line/doc) are all False", _
           allFalse, IIf(Len(detail) > 0, detail, "all correct")
End Sub

' VLA.4 (F.7's test): every row of the head table declares its form's
' standing in a formula, "yes" or "refused", never "undeclared"; the formula
' syntax refuses every refused head by name; EmitFormula, deflambda's
' dialect, refuses a head it used to write as a call, (new x) as new(x);
' and type and xor, "yes", stay Excel's TYPE and XOR there.
Private Sub TestHeadTableFormulaDeclared()
    Dim rows As Collection
    Set rows = VlaHeadTableRows()
    Dim row As Variant
    Dim sym As String, st As String
    Dim undeclared As String, notRefused As String, gotId As String
    For Each row In rows
        sym = CStr(row.Item(HT_SYMBOL))
        st = CStr(row.Item(HT_FORMULA))
        If st <> "yes" And st <> "refused" Then undeclared = undeclared & " " & sym
        If st = "refused" Then
            gotId = ExpandRefusalId("(formula-expand (" & sym & " 1 2))")
            If gotId <> "vla-formula-head-refused" Then notRefused = notRefused & " " & sym & "=" & gotId
        End If
    Next
    CheckV "vla4: no head of the table is undeclared in a formula", undeclared, ""
    CheckV "vla4: the formula syntax refuses every refused head by name", notRefused, ""
    CheckV "vla4: the table's count, its formula column declared whole", VlaHeadTableSummary(), _
           "66 forms (formula: 20 supported, 46 refused, 0 undeclared; 3 export-only; 0 with an interpreter routine - IN.2 not built)"

    Dim d As String, t As String
    VLA_Messages.VlaClearLastRaisedMsg
    On Error Resume Next
    t = VlaTranspile("(sub t () (deflambda bad (x) (new x)))")
    If Err.Number <> 0 Then d = VLA_Messages.VlaLastRaisedMsgId()
    On Error GoTo 0
    CheckV "vla4: deflambda refuses a head it used to write as a call", d, "vla-formula-head-refused"

    t = TryTranspile("vla4: deflambda still writes type and xor as Excel's", _
                     "(sub t () (deflambda either (a b) (xor a (type b))))")
    If Len(t) > 0 Then
        CheckFrags "vla4: deflambda still writes type and xor as Excel's", t, _
                   Array("RefersTo:=""=LAMBDA(a, b, xor(a, type(b)))""")
    End If
End Sub

' LX.4: the actual chokepoint, proven at the emitter, not just the
' catalog - VlaTranspile of an aliased head must produce BYTE-IDENTICAL
' VBA to its canonical spelling, since ResolveHeadAlias runs before the
' Select Case that does the real emitting, not a second emitter beside
' it. Three separate Emit* dispatchers exercised: EmitStmt (set!/
' fijar!, debug-print/depurar) and EmitStmt's own EmitIf (if/si).
Private Sub TestHeadAlias()
    Dim canon As String, aliased As String
    canon = VlaTranspile("(sub t () (set! x 5) (if (> x 1) (then (debug-print x))))")
    aliased = VlaTranspile("(sub t () (fijar! x 5) (si (> x 1) (then (depurar x))))")
    CheckV "lx4: an aliased program emits byte-identical VBA to its canonical spelling", _
           aliased, canon
End Sub

' LX.6: non-ASCII identifiers transliterate rather than reaching
' generated VBA source untouched. Built via ChrW$ code points, never a
' literal accented character in this file's own text - the same
' encoding-safety reason TransliterateChar's own table uses hex case
' labels instead (LESSONS.md's string-literal hazard: the .bas
' import/export round trip is not guaranteed UTF-8).
Private Sub TestNonAsciiIdentifiers()
    Dim accented As String
    accented = "caf" & ChrW$(&HE9)                ' "cafe" + U+00E9 (e-acute) = "cafe with an accent"
    Dim t As String
    t = TryTranspile("lx6: an accented sub name transliterates", _
                     "(sub " & accented & " () (debug-print 1))")
    If Len(t) > 0 Then
        CheckFrags "lx6: an accented sub name transliterates", t, Array("Sub cafe(")
    End If

    Dim unmappable As String
    unmappable = ChrW$(&H4E2D) & ChrW$(&H6587)    ' two CJK characters - no table entry, on purpose
    Dim d As String
    On Error Resume Next
    VlaTranspile "(sub " & unmappable & " () (debug-print 1))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "lx6: an entirely unmappable name refuses in words, not silently", _
           InStr(1, d, "no plain letters", vbTextCompare) > 0, _
           "expected the LX.6 refusal, got: [" & d & "]"
End Sub

' F.1: the published scoreboard, pinned. Zero was reached by converting
' every rule template that reached the object model directly - both
' "(. " forms and bare-dotted application.worksheetfunction.* calls -
' into a call on a named macro; this assertion is what keeps that
' number from drifting back up unnoticed the next time someone adds a
' rule under deadline. Two known exceptions (Collection.Add in the
' "Append to <list>" core-language proofs) are excluded BY NAME in
' VlaDotCount itself, not absorbed into a bigger tolerance here.
Private Sub TestDotCount()
    ' AS.6 (owner-caught class, same shape as L2.1/L2.2): this call
    ' was bare - VlaDotCount's FindDevFile raises loudly when
    ' english.vla is missing, and an unguarded raise here would
    ' escape TestDotCount and kill VlaSelfTest mid-run, the exact
    ' hazard TryTranspile/TryEnglish exist to prevent elsewhere. A
    ' self-test must never be able to die on the corpus it judges;
    ' TestCorpusFamily (dispatched first) already names a missing
    ' file explicitly, but this guard holds regardless of dispatch
    ' order, on its own.
    Dim n As Long
    Dim d As String
    On Error Resume Next
    n = VlaDotCount()
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "f1: the phrasebook's dot count is zero", False, "VlaDotCount error: " & d
        Exit Sub
    End If
    Report "f1: the phrasebook's dot count is zero", _
           n = 0, "got: " & n & " (see VlaDotCount's own header for what counts)"
End Sub

' IN0.5: a correctness pin for the walking-skeleton interpreter
' (VLA_Interpreter.bas) - dev-rig only, no error handling, no parity
' with the emitter, but its ten forms still get one deterministic
' proof rather than eyeballing VlaInterpretDemo's Immediate-window
' output. Hand-written VLA, not English (VLA_Interpreter's own demo
' covers the English-in half); exercises all ten forms this pass
' supports (dim, set!, if, for, while, begin, debug-print, +, -, >)
' in one trace: dim x=0, set! x=10, set! x=(10-3)=7, if(7>5) true so
' set! x=(7+1)=8, for i=1..3 accumulating x=9,11,14, while(x>12)
' subtracting 1 each pass: 13, then 12 (stops, 12 is not > 12).
Private Sub TestInterpreterSkeleton()
    Dim frame As Object
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin" & _
        "  (dim x Double)" & _
        "  (set! x 10)" & _
        "  (set! x (- x 3))" & _
        "  (if (> x 5) (then (set! x (+ x 1))) (else (set! x 0)))" & _
        "  (for (i 1 3) (set! x (+ x i)))" & _
        "  (while (> x 12) (set! x (- x 1)))" & _
        "  (debug-print x))")
    CheckV "in0.5: the walking skeleton's ten forms (dim/set!/if/for/while/begin/debug-print/+/-/>) land on the right value", _
           VLA_Runtime.VlaDictGet(frame, "x"), 12
End Sub

' IN3_5.0: proves the effect log's CONTENT, not just that VlaInterpret
' still returns the right frame - a small, hand-built program (three
' debug-prints: a literal, an arithmetic result, a string) whose
' expected log text is fixed and does not drift as the walking
' skeleton's own demo program changes, the same "small, hand-built
' sample" discipline F.9's TestSectionMarkers already uses for the
' emitter-side goldens.
Private Sub TestInterpreterEffectLog()
    VLA_Interpreter.VlaInterpret _
        "(begin (debug-print 1) (debug-print (+ 2 3)) (debug-print ""hi""))"
    CheckV "in3.5: effect log records debug-print effects in order", _
           VLA_Interpreter.VlaInterpreterEffectLog(), _
           "debug-print: 1" & vbCrLf & "debug-print: 5" & vbCrLf & "debug-print: hi" & vbCrLf
End Sub

' IN2.0: the bounded-builtin tier (TryEvalBuiltin) and the
' VLA_Runtime-helper fallback tier (TryRuntimeHelper), pure - see this
' file's own IN2.0 history note for why msgbox/inputbox are absent on
' purpose. obj-set! to a plain variable is pinned identical to set!,
' proving ExecSet's own claim that the two are the SAME operation for
' this interpreter's dict-backed frame, not merely similar.
' IN.17: instr at each of its three argument counts, the three text
' conditions exactly as English writes them (each held, and each not),
' and the arity refusal. msgbox and inputbox stay out even for their
' refusal - a regression that showed the dialog would hang the suite.
Private Sub TestInterpreterDynamicHead()
    CheckV "in2: len via the bounded builtin tier", _
           VLA_Interpreter.VlaEvalExpression("(len ""hello"")"), 5
    CheckV "in2: trim via the bounded builtin tier", _
           VLA_Interpreter.VlaEvalExpression("(trim ""  hi  "")"), "hi"
    CheckV "in2: ucase via the bounded builtin tier", _
           VLA_Interpreter.VlaEvalExpression("(ucase ""ok"")"), "OK"
    CheckV "in2: left via the bounded builtin tier", _
           VLA_Interpreter.VlaEvalExpression("(left ""hello"" 3)"), "hel"
    CheckV "in2: round (2-arg) via the bounded builtin tier", _
           VLA_Interpreter.VlaEvalExpression("(round 3.14159 2)"), 3.14
    CheckV "in2: instr via the bounded builtin tier", _
           VLA_Interpreter.VlaEvalExpression("(instr ""hello world"" ""world"")"), 7
    CheckV "in.17: instr (2 arguments) compares case exactly, as VBA's own default does", _
           VLA_Interpreter.VlaEvalExpression("(instr ""Hello"" ""h"")"), 0
    CheckV "in.17: instr (3 arguments) starts looking where it is told", _
           VLA_Interpreter.VlaEvalExpression("(instr 3 ""abcabc"" ""b"")"), 5
    CheckV "in.17: instr (4 arguments) with vbtextcompare finds a part in any case", _
           VLA_Interpreter.VlaEvalExpression("(instr 1 ""xyz"" ""Y"" vbtextcompare)"), 2
    CheckV "in.17: instr (4 arguments) with a binary compare matches case exactly", _
           VLA_Interpreter.VlaEvalExpression("(instr 1 ""xyz"" ""Y"" 0)"), 0

    ' The forms ParseCondSimple writes for contains, does not contain and
    ' starts with. Before IN.17 this program collected "Nn": contains
    ' never held, does not contain always did, starts with never held.
    Dim condFrame As Object
    Set condFrame = VLA_Interpreter.VlaInterpret( _
        "(begin (dim code String) (set! code ""Banana"") (dim hits String) (set! hits """")" & _
        " (if (positive? (instr 1 code ""NAN"" vbtextcompare)) (then (set! hits (& hits ""c""))))" & _
        " (if (zero? (instr 1 code ""nan"" vbtextcompare)) (then (set! hits (& hits ""N""))))" & _
        " (if (zero? (instr 1 code ""kiwi"" vbtextcompare)) (then (set! hits (& hits ""n""))))" & _
        " (if (= (instr 1 code ""BAN"" vbtextcompare) 1) (then (set! hits (& hits ""s""))))" & _
        " (if (= (instr 1 code ""nan"" vbtextcompare) 1) (then (set! hits (& hits ""S"")))))")
    CheckV "in.17: contains, does not contain and starts with, as English writes them, each held and each not", _
           VLA_Runtime.VlaDictGet(condFrame, "hits"), "cns"

    ' Any other count is refused by name before the call runs - one pin
    ' for each kind of arm: several counts (instr, round), one count
    ' (len), none (now). Five or more never reach an arm: EvalPositionalArgs
    ' refuses them first. Err is read into locals before On Error GoTo 0
    ' clears it.
    Dim arityCases As Variant, arityWant As Variant, ai As Long
    Dim arityN As Long, arityD As String, aritySrc As String, arityMsg As String
    arityCases = Array("(instr ""abc"")", "(round 1 2 3)", "(len ""a"" ""b"")", "(now 1)")
    arityWant = Array("'instr' takes 2, 3 or 4 arguments, but this call gives it 1.", _
                      "'round' takes 1 or 2 arguments, but this call gives it 3.", _
                      "'len' takes 1 argument, but this call gives it 2.", _
                      "'now' takes no arguments, but this call gives it 1.")
    For ai = LBound(arityCases) To UBound(arityCases)
        aritySrc = CStr(arityCases(ai))
        arityMsg = CStr(arityWant(ai))
        VLA_Messages.VlaClearLastRaisedMsg
        On Error Resume Next
        Err.Clear
        VLA_Interpreter.VlaEvalExpression aritySrc
        arityN = Err.Number
        arityD = Err.Description
        On Error GoTo 0
        Report "in.17: " & aritySrc & " is refused by name, before it runs", _
               arityN <> 0 And VLA_Messages.VlaLastRaisedMsgId() = "interp-builtin-arity" And InStr(1, arityD, arityMsg, vbBinaryCompare) > 0, _
               "err " & arityN & " [" & VLA_Messages.VlaLastRaisedMsgId() & "] " & arityD
    Next ai

    ' VLA_Runtime.VlaColor, reached through Application.Run against the
    ' module by name (tier 4) - not a hand-written branch for this
    ' specific helper. VlaColor's own contract (VLA_Runtime.bas): a
    ' "#RRGGBB" string, hex-decoded through RGB() - #FF0000 is red.
    CheckV "in2: VLA_Runtime helper dispatch (vlacolor)", _
           VLA_Interpreter.VlaEvalExpression("(vlacolor ""#FF0000"")"), RGB(255, 0, 0)

    ' obj-set! to a plain variable, aliased straight to ExecSet.
    Dim frame As Object
    Set frame = VLA_Interpreter.VlaInterpret("(begin (dim x Double) (obj-set! x 42))")
    CheckV "in2: obj-set! to a plain variable acts exactly like set!", _
           VLA_Runtime.VlaDictGet(frame, "x"), 42
End Sub

' SEC.4: the rule that keeps a value a program writes from becoming a
' formula, purely. Since SEC.26 the rule is VLA_Runtime.VlaValueAsWritten,
' which the interpreter's value sink (VlaPutValue) writes through; these
' pins held VLA_Interpreter.NeutralizeFormulaInjection until then, and
' hold the same answers. Covers: all four OWASP-named trigger characters
' (=/+/-/@), each neutralized with a leading apostrophe; an ordinary
' string with none of them, untouched; an empty string, untouched; a
' trigger character appearing INSIDE a string but not at its own start,
' untouched (position-specific, not a substring search); every non-string
' VarType (a real number, a Boolean) left completely alone; and an object
' that holds no value of its own handed back as the same object (a cell,
' which does hold one, is the host suite's: TestSec26ValueSinkHost).
Private Sub TestInterpreterCsvInjectionGuard()
    CheckV "sec.4: an ordinary string is left untouched", _
           VLA_Runtime.VlaValueAsWritten("hello"), "hello"
    CheckV "sec.4: a leading = is neutralized with a leading apostrophe", _
           VLA_Runtime.VlaValueAsWritten("=SUM(A1:A2)"), "'=SUM(A1:A2)"
    CheckV "sec.4: a leading + is neutralized", _
           VLA_Runtime.VlaValueAsWritten("+1234"), "'+1234"
    CheckV "sec.4: a leading - is neutralized", _
           VLA_Runtime.VlaValueAsWritten("-5 days"), "'-5 days"
    CheckV "sec.4: a leading @ is neutralized", _
           VLA_Runtime.VlaValueAsWritten("@SUM"), "'@SUM"
    CheckV "sec.4: an empty string is left untouched, not crashed on", _
           VLA_Runtime.VlaValueAsWritten(""), ""
    CheckV "sec.4: a trigger character NOT at the string's own start is left untouched", _
           VLA_Runtime.VlaValueAsWritten("total=5"), "total=5"
    CheckV "sec.4: a real number is left completely untouched", _
           VLA_Runtime.VlaValueAsWritten(CDbl(5)), 5
    CheckV "sec.4: a real Boolean is left completely untouched", _
           VLA_Runtime.VlaValueAsWritten(True), True

    Dim probe As New Collection
    probe.Add "marker"
    Dim resultObj As Variant
    Set resultObj = VLA_Runtime.VlaValueAsWritten(probe)
    Report "sec.4: an object input passes through unchanged (Set, not a bare assignment)", _
           resultObj Is probe, "expected the same object reference back"
End Sub

' SEC.26: VLA_Runtime.VlaValueAsWritten over lists, purely - SEC.4's rule
' where it never reached. A list of one dimension, as a program makes one,
' and of two, as a range's values are: each text that begins as a formula
' does comes back behind an apostrophe and is counted, every other entry
' comes back as it is, and the list keeps its shape and its bounds. A list
' holding no such text comes back as it was. The count answers for one
' call: it starts again at nothing each time.
Private Sub TestSec26ValueAsWritten()
    Dim marked As Long
    Dim wrote As Variant

    wrote = VLA_Runtime.VlaValueAsWritten(Array("=1+1", "x", 5, "-3", "@a", "+b", ""), marked)
    CheckV "sec.26: each text of a list that begins as a formula does is marked, and no other entry", _
           wrote(0) & "|" & wrote(1) & "|" & wrote(2) & "|" & wrote(3) & "|" & wrote(4) & "|" & wrote(5) & "|" & wrote(6), _
           "'=1+1|x|5|'-3|'@a|'+b|"
    CheckV "sec.26: and the texts marked are counted", marked, 4
    Report "sec.26: a number in the list is still a number", VarType(wrote(2)) <> vbString, _
           "its type came back as " & VarType(wrote(2))

    wrote = VLA_Runtime.VlaValueAsWritten(Array("a=b", 2, "c"), marked)
    CheckV "sec.26: a list holding no such text comes back as it was", _
           wrote(0) & "|" & wrote(1) & "|" & wrote(2), "a=b|2|c"
    CheckV "sec.26: and nothing is counted, the count starting again each call", marked, 0

    Dim grid(1 To 2, 1 To 2) As Variant
    grid(1, 1) = "=A1"
    grid(1, 2) = 7
    grid(2, 1) = "ok"
    grid(2, 2) = "-x"
    wrote = VLA_Runtime.VlaValueAsWritten(grid, marked)
    CheckV "sec.26: a list of two dimensions, as a range's values are, is held to the rule entry by entry", _
           wrote(1, 1) & "|" & wrote(1, 2) & "|" & wrote(2, 1) & "|" & wrote(2, 2), "'=A1|7|ok|'-x"
    CheckV "sec.26: and it keeps its shape and its bounds", _
           LBound(wrote, 1) & "-" & UBound(wrote, 1) & " by " & LBound(wrote, 2) & "-" & UBound(wrote, 2) & ", " & marked & " marked", _
           "1-2 by 1-2, 2 marked"

    Dim fromThree(3 To 4) As Variant
    fromThree(3) = "=late"
    fromThree(4) = "kept"
    wrote = VLA_Runtime.VlaValueAsWritten(fromThree, marked)
    CheckV "sec.26: a list that does not start at nothing keeps where it starts", _
           LBound(wrote) & ":" & wrote(3) & "|" & UBound(wrote) & ":" & wrote(4), "3:'=late|4:kept"

    wrote = VLA_Runtime.VlaValueAsWritten("=one", marked)
    CheckV "sec.26: a single text marked is counted once", wrote & ", " & marked, "'=one, 1"
End Sub

' IN2.6: Excel's named enum constants, purely - one per enum family this
' corpus's own measured set spans (XlSortOrder/XlYesNoGuess/XlDirection/
' XlPasteType/XlLineStyle/XlFixedFormatType/XlCalculation - XlHAlign
' covered by xlascending's sibling xlcenter below), not all 13 - a
' representative sample plus the regression case matters more than
' exhaustively re-listing VLA_Interpreter.bas's own table here. The
' regression case is the point as much as the constants are: a real
' variable whose value happens to equal what a constant WOULD have
' resolved to must still come from the frame, not the table - proving
' ResolveExcelConstant is consulted before, and does not shadow, a normal
' variable lookup for any name outside its own 13.
Private Sub TestInterpreterExcelConstants()
    CheckV "in2.6: xlascending resolves to 1 (XlSortOrder)", _
           VLA_Interpreter.VlaEvalExpression("xlascending"), 1
    CheckV "in2.6: xldescending resolves to 2 (XlSortOrder)", _
           VLA_Interpreter.VlaEvalExpression("xldescending"), 2
    CheckV "in2.6: xlyes resolves to 1 (XlYesNoGuess)", _
           VLA_Interpreter.VlaEvalExpression("xlyes"), 1
    CheckV "in2.6: xlcenter resolves to -4108 (XlHAlign)", _
           VLA_Interpreter.VlaEvalExpression("xlcenter"), -4108
    CheckV "in2.6: xlup resolves to -4162 (XlDirection)", _
           VLA_Interpreter.VlaEvalExpression("xlup"), -4162
    CheckV "in2.6: xlpastevalues resolves to -4163 (XlPasteType)", _
           VLA_Interpreter.VlaEvalExpression("xlpastevalues"), -4163
    CheckV "in2.6: xltypepdf resolves to 0 (XlFixedFormatType)", _
           VLA_Interpreter.VlaEvalExpression("xltypepdf"), 0
    CheckV "in2.6: xlcalculationmanual resolves to -4135 (XlCalculation)", _
           VLA_Interpreter.VlaEvalExpression("xlcalculationmanual"), -4135
    CheckV "in2.6: resolution is case-insensitive, like every other head symbol", _
           VLA_Interpreter.VlaEvalExpression("XlAscending"), 1

    ' G-FORMAT slice 1: every constant that pass added, not a sample -
    ' an edge index typed one off still draws A border, just the wrong
    ' one, so the live GFormat check alone could pass a swapped pair.
    CheckV "g-format: xltop resolves to -4160 (XlVAlign)", _
           VLA_Interpreter.VlaEvalExpression("xltop"), -4160
    CheckV "g-format: xlbottom resolves to -4107 (XlVAlign)", _
           VLA_Interpreter.VlaEvalExpression("xlbottom"), -4107
    CheckV "g-format: xlunderlinestylesingle resolves to 2 (XlUnderlineStyle)", _
           VLA_Interpreter.VlaEvalExpression("xlunderlinestylesingle"), 2
    CheckV "g-format: xlunderlinestylenone resolves to -4142 (XlUnderlineStyle)", _
           VLA_Interpreter.VlaEvalExpression("xlunderlinestylenone"), -4142
    CheckV "g-format: xledgeleft resolves to 7 (XlBordersIndex)", _
           VLA_Interpreter.VlaEvalExpression("xledgeleft"), 7
    CheckV "g-format: xledgetop resolves to 8 (XlBordersIndex)", _
           VLA_Interpreter.VlaEvalExpression("xledgetop"), 8
    CheckV "g-format: xledgebottom resolves to 9 (XlBordersIndex)", _
           VLA_Interpreter.VlaEvalExpression("xledgebottom"), 9
    CheckV "g-format: xledgeright resolves to 10 (XlBordersIndex)", _
           VLA_Interpreter.VlaEvalExpression("xledgeright"), 10
    ' G-SORTFILTER: both constants that pass added.
    CheckV "g-sortfilter: xland resolves to 1 (XlAutoFilterOperator)", _
           VLA_Interpreter.VlaEvalExpression("xland"), 1
    CheckV "g-sortfilter: xlcelltypevisible resolves to 12 (XlCellType)", _
           VLA_Interpreter.VlaEvalExpression("xlcelltypevisible"), 12
    ' G-TEXT: the LookAt replace-in now pins.
    CheckV "g-text: xlpart resolves to 2 (XlLookAt)", _
           VLA_Interpreter.VlaEvalExpression("xlpart"), 2

    ' Regression: a bound variable takes priority over nothing, because a
    ' name outside the 13-constant table was never touched by this pass -
    ' still just a frame lookup.
    Dim frame As Object
    Set frame = VLA_Interpreter.VlaInterpret("(begin (dim my-order Double) (set! my-order 99))")
    CheckV "in2.6: an ordinary variable is unaffected by the constant table", _
           VLA_Runtime.VlaDictGet(frame, "my-order"), 99
End Sub

' IN.3: VBA's own intrinsic constants (VLA_Interpreter.bas's own
' ResolveVbConstant note has the full reasoning - found live, "Make cell
' C4 yellow." raised "there is nothing stored at key 'vbyellow'" the
' first time instructions.txt reached it). Same shape as
' TestInterpreterExcelConstants above, a different source, deliberately
' not folded into the same pin.
Private Sub TestInterpreterVbConstants()
    CheckV "in.3: vbred resolves to 255", _
           VLA_Interpreter.VlaEvalExpression("vbred"), 255
    CheckV "in.3: vbyellow resolves to 65535", _
           VLA_Interpreter.VlaEvalExpression("vbyellow"), 65535
    CheckV "in.3: vbtextcompare resolves to 1", _
           VLA_Interpreter.VlaEvalExpression("vbtextcompare"), 1
    CheckV "in.3: resolution is case-insensitive, like every other head symbol", _
           VLA_Interpreter.VlaEvalExpression("VbYellow"), 65535
    ' G-FORMAT slice 1: the other six colors "make cell ... {d:red|...}"
    ' offered but the interpreter could not resolve. Literal numbers, not
    ' vbBlack etc., so the pin and the table are two independent sources.
    CheckV "g-format: vbblack resolves to 0", _
           VLA_Interpreter.VlaEvalExpression("vbblack"), 0
    CheckV "g-format: vbblue resolves to 16711680", _
           VLA_Interpreter.VlaEvalExpression("vbblue"), 16711680
    CheckV "g-format: vbcyan resolves to 16776960", _
           VLA_Interpreter.VlaEvalExpression("vbcyan"), 16776960
    CheckV "g-format: vbgreen resolves to 65280", _
           VLA_Interpreter.VlaEvalExpression("vbgreen"), 65280
    CheckV "g-format: vbmagenta resolves to 16711935", _
           VLA_Interpreter.VlaEvalExpression("vbmagenta"), 16711935
    CheckV "g-format: vbwhite resolves to 16777215", _
           VLA_Interpreter.VlaEvalExpression("vbwhite"), 16777215

    ' Regression: an ordinary variable is unaffected by the constant table.
    Dim frame As Object
    Set frame = VLA_Interpreter.VlaInterpret("(begin (dim my-flag Double) (set! my-flag 7))")
    CheckV "in.3: an ordinary variable is unaffected by the vb-constant table", _
           VLA_Runtime.VlaDictGet(frame, "my-flag"), 7
End Sub

' G-FORMAT slice 2: VLA_Runtime.VlaNumberFormatCode, purely - it is a
' string function, so every code it builds is pinned here rather than
' only through a sheet. One pin is an agreement: "percent" with 1
' decimal must equal the SHIPPED format-as-percent literal ("0.0%"), so
' the old sentence and the new one mean the same thing. One is a
' deliberate DISagreement: "dollars" must NOT be the shipped
' format-as-currency literal "$#,##0.00" - a bare "$" in a format code
' is the reading machine's currency symbol (a UK-region run showed
' "£1,234.56" for it, owner's run, 2026-09-10), so "dollars" escapes it.
' The refusals are pinned by message fragment, the same way a load's
' fail: proofs are.
Private Sub TestNumberFormatCodes()
    CheckV "g-format: number, 2 decimals", VLA_Runtime.VlaNumberFormatCode("number", 2), "0.00"
    CheckV "g-format: number, 0 decimals has no point", VLA_Runtime.VlaNumberFormatCode("number", 0), "0"
    CheckV "g-format: number with separators, 2 decimals", VLA_Runtime.VlaNumberFormatCode("number-separated", 2), "#,##0.00"
    CheckV "g-format: percent, 1 decimal equals the shipped format-as-percent", _
           VLA_Runtime.VlaNumberFormatCode("percent", 1), "0.0%"
    CheckV "g-format: percent, 0 decimals", VLA_Runtime.VlaNumberFormatCode("percent", 0), "0%"
    CheckV "g-format: dollars, 2 decimals - the $ escaped, so it stays a dollar on any machine", _
           VLA_Runtime.VlaNumberFormatCode("dollars", 2), "\$#,##0.00"
    Report "g-format: dollars is deliberately not the shipped format-as-currency code (a bare $ follows the machine)", _
           VLA_Runtime.VlaNumberFormatCode("dollars", 2) <> "$#,##0.00", "dollars came back as the bare-$ code"
    CheckV "g-format: euros, 0 decimals - the sign built with ChrW and escaped", _
           VLA_Runtime.VlaNumberFormatCode("euros", 0), "\" & ChrW$(8364) & "#,##0"
    CheckV "g-format: pounds, 2 decimals", _
           VLA_Runtime.VlaNumberFormatCode("pounds", 2), "\" & ChrW$(163) & "#,##0.00"
    CheckV "g-format: accounting in dollars, 2 decimals", _
           VLA_Runtime.VlaNumberFormatCode("accounting-dollars", 2), _
           "_(\$* #,##0.00_);_(\$* (#,##0.00);_(\$* ""-""??_);_(@_)"
    CheckV "g-format: accounting in euros, 0 decimals - no point, no ? after the dash", _
           VLA_Runtime.VlaNumberFormatCode("accounting-euros", 0), _
           "_(\" & ChrW$(8364) & "* #,##0_);_(\" & ChrW$(8364) & "* (#,##0);_(\" & ChrW$(8364) & "* ""-""_);_(@_)"
    CheckV "g-format: a numeric string is a decimal count", VLA_Runtime.VlaNumberFormatCode("number", "3"), "0.000"

    Dim bad As Variant
    Dim desc As String
    Dim ignored As String
    For Each bad In Array(-1, 2.5, 31, "two", True, Empty)
        desc = ""
        On Error Resume Next
        Err.Clear
        ignored = VLA_Runtime.VlaNumberFormatCode("number", bad)
        desc = Err.Description
        On Error GoTo 0
        Report "g-format: decimals '" & IIf(IsEmpty(bad), "(empty)", CStr(bad)) & "' refuses by name", _
               InStr(1, desc, "is not a number of decimal places", vbTextCompare) > 0, "got: " & desc
    Next bad

    desc = ""
    On Error Resume Next
    Err.Clear
    ignored = VLA_Runtime.VlaNumberFormatCode("yen", 2)
    desc = Err.Description
    On Error GoTo 0
    Report "g-format: an unknown kind refuses by name", _
           InStr(1, desc, "unknown kind 'yen'", vbTextCompare) > 0, "got: " & desc
End Sub

' G-SORTFILTER: VLA_Runtime.VlaFilterCriterion, purely - every condition
' a "Filter ... to show rows where" sentence can build. The number pins
' are the locale guard: 2.5 must come out "2.5" on every machine (Str$,
' not CStr, which writes "2,5" on a comma-decimal one), and 0.5 must keep
' its leading zero. "is" is pinned as its two halves, the way the macro
' passes them; text is the same "=" on both, and its wildcards come back
' escaped. The refusals are pinned by message fragment.
Private Sub TestFilterCriteria()
    CheckV "g-sortfilter: is 100, lower half", VLA_Runtime.VlaFilterCriterion("at-least", 100), ">=100"
    CheckV "g-sortfilter: is 100, upper half", VLA_Runtime.VlaFilterCriterion("at-most", 100), "<=100"
    CheckV "g-sortfilter: is 2.5 writes a point on every machine", VLA_Runtime.VlaFilterCriterion("at-least", 2.5), ">=2.5"
    CheckV "g-sortfilter: is -0.5 keeps its leading zero", VLA_Runtime.VlaFilterCriterion("at-most", -0.5), "<=-0.5"
    CheckV "g-sortfilter: is text, lower half is equals", VLA_Runtime.VlaFilterCriterion("at-least", "West"), "=West"
    CheckV "g-sortfilter: is text, upper half is the same equals", VLA_Runtime.VlaFilterCriterion("at-most", "West"), "=West"
    CheckV "g-sortfilter: is text, wildcards escaped", VLA_Runtime.VlaFilterCriterion("at-least", "A*?~"), "=A~*~?~~"
    CheckV "g-sortfilter: is text that looks like a number stays text", VLA_Runtime.VlaFilterCriterion("at-least", "007"), "=007"
    CheckV "g-sortfilter: is nothing is Excel's blank condition", VLA_Runtime.VlaFilterCriterion("at-least", Empty), "="
    CheckV "g-sortfilter: is an empty string is the blank condition too", VLA_Runtime.VlaFilterCriterion("at-most", ""), "="
    CheckV "g-sortfilter: contains, wildcards escaped", VLA_Runtime.VlaFilterCriterion("contains", "5*3"), "*5~*3*"
    CheckV "g-sortfilter: contains a number", VLA_Runtime.VlaFilterCriterion("contains", 0.25), "*0.25*"
    CheckV "g-sortfilter: greater than", VLA_Runtime.VlaFilterCriterion("greater", 150), ">150"
    CheckV "g-sortfilter: less than a decimal", VLA_Runtime.VlaFilterCriterion("less", 99.5), "<99.5"

    Dim desc As String
    Dim ignored As String
    Dim bad As Variant
    For Each bad In Array("100", "abc", Empty)
        desc = ""
        On Error Resume Next
        Err.Clear
        ignored = VLA_Runtime.VlaFilterCriterion("greater", bad)
        desc = Err.Description
        On Error GoTo 0
        Report "g-sortfilter: greater than '" & IIf(IsEmpty(bad), "(empty)", CStr(bad)) & "' refuses by name", _
               InStr(1, desc, "is not a number", vbTextCompare) > 0, "got: " & desc
    Next bad

    desc = ""
    On Error Resume Next
    Err.Clear
    ignored = VLA_Runtime.VlaFilterCriterion("between", 1)
    desc = Err.Description
    On Error GoTo 0
    Report "g-sortfilter: an unknown kind refuses by name", _
           InStr(1, desc, "unknown kind 'between'", vbTextCompare) > 0, "got: " & desc
End Sub

' G-TEXT slice 1: VLA_Runtime.VlaTextOp, purely - each change a "text
' changed in place" sentence can make. The two capitalize rules are
' pinned on the same inputs so their one difference shows: what may come
' right before a letter that starts a word. Non-ASCII inputs are built
' with ChrW so this file stays ASCII. The host suite holds the Excel-
' named changes against Excel's own worksheet functions; these pin the
' rule as written down.
Private Sub TestTextOps()
    CheckV "g-text: upper", VLA_Runtime.VlaTextOp("abc Def 12", "upper"), "ABC DEF 12"
    CheckV "g-text: lower", VLA_Runtime.VlaTextOp("ABC Def 12", "lower"), "abc def 12"

    ' Excel's PROPER: a capital after any character that is not a letter.
    CheckV "g-text: after any non-letter, an apostrophe starts a word", _
           VLA_Runtime.VlaTextOp("o'neil", "capitalize-after-non-letter"), "O'Neil"
    CheckV "g-text: after any non-letter, a hyphen starts a word", _
           VLA_Runtime.VlaTextOp("smith-jones", "capitalize-after-non-letter"), "Smith-Jones"
    CheckV "g-text: after any non-letter, PROPER's own quirk", _
           VLA_Runtime.VlaTextOp("don't", "capitalize-after-non-letter"), "Don'T"
    CheckV "g-text: after any non-letter, a digit starts a word", _
           VLA_Runtime.VlaTextOp("3rd quarter", "capitalize-after-non-letter"), "3Rd Quarter"
    CheckV "g-text: after any non-letter, a bracket starts a word", _
           VLA_Runtime.VlaTextOp("(note) hello", "capitalize-after-non-letter"), "(Note) Hello"
    CheckV "g-text: every other letter is made small", _
           VLA_Runtime.VlaTextOp("MCDONALD AND CO", "capitalize-after-non-letter"), "Mcdonald And Co"

    ' A capital only right after a space, a tab or a line break.
    CheckV "g-text: after any space, an apostrophe does not start a word", _
           VLA_Runtime.VlaTextOp("don't stop", "capitalize-after-space"), "Don't Stop"
    CheckV "g-text: after any space, o'neil keeps a small n", _
           VLA_Runtime.VlaTextOp("o'neil", "capitalize-after-space"), "O'neil"
    CheckV "g-text: after any space, a hyphen does not start a word", _
           VLA_Runtime.VlaTextOp("smith-jones", "capitalize-after-space"), "Smith-jones"
    CheckV "g-text: after any space, 3rd stays - its letter is not right after the space", _
           VLA_Runtime.VlaTextOp("3rd quarter", "capitalize-after-space"), "3rd Quarter"
    CheckV "g-text: after any space, (note) stays - its letter follows the bracket", _
           VLA_Runtime.VlaTextOp("(note) HELLO", "capitalize-after-space"), "(note) Hello"
    CheckV "g-text: after any space, a tab counts as a space", _
           VLA_Runtime.VlaTextOp("tab" & vbTab & "word", "capitalize-after-space"), "Tab" & vbTab & "Word"
    CheckV "g-text: after any space, a line break counts as a space", _
           VLA_Runtime.VlaTextOp("line" & vbLf & "break", "capitalize-after-space"), "Line" & vbLf & "Break"
    CheckV "g-text: after any space, a non-breaking space counts as a space", _
           VLA_Runtime.VlaTextOp("nb" & ChrW$(160) & "space", "capitalize-after-space"), "Nb" & ChrW$(160) & "Space"
    CheckV "g-text: a Latin-1 letter is a letter (e-acute)", _
           VLA_Runtime.VlaTextOp(ChrW$(233) & "lan vital", "capitalize-after-space"), ChrW$(201) & "lan Vital"
    CheckV "g-text: the sharp s is a letter, so the letter after it stays small", _
           VLA_Runtime.VlaTextOp("stra" & ChrW$(223) & "e", "capitalize-after-non-letter"), "Stra" & ChrW$(223) & "e"
    CheckV "g-text: capitalizing nothing is nothing", VLA_Runtime.VlaTextOp("", "capitalize-after-space"), ""

    ' Excel's TRIM, a non-breaking space counted as a space.
    CheckV "g-text: extra spaces - both ends and the inside", _
           VLA_Runtime.VlaTextOp("  a   b  c ", "remove-extra-spaces"), "a b c"
    CheckV "g-text: extra spaces - non-breaking spaces count, and become ordinary ones", _
           VLA_Runtime.VlaTextOp(ChrW$(160) & "a" & ChrW$(160) & ChrW$(160) & "b " & ChrW$(160), "remove-extra-spaces"), "a b"
    CheckV "g-text: extra spaces - a tab is not a space (TRIM leaves it; CLEAN takes it)", _
           VLA_Runtime.VlaTextOp("a" & vbTab & "b", "remove-extra-spaces"), "a" & vbTab & "b"
    CheckV "g-text: extra spaces - only spaces leaves nothing", VLA_Runtime.VlaTextOp("   ", "remove-extra-spaces"), ""
    CheckV "g-text: extra spaces - nothing extra is unchanged", _
           VLA_Runtime.VlaTextOp("no extra", "remove-extra-spaces"), "no extra"

    ' Excel's CLEAN: characters 0 to 31, and nothing past them.
    CheckV "g-text: non-printing - tab, line breaks and NUL go", _
           VLA_Runtime.VlaTextOp("a" & vbTab & "b" & vbCrLf & "c" & Chr$(0) & "d", "remove-non-printing"), "abcd"
    CheckV "g-text: non-printing - 127 stays, as CLEAN leaves it", _
           VLA_Runtime.VlaTextOp("a" & Chr$(127) & "b", "remove-non-printing"), "a" & Chr$(127) & "b"
    CheckV "g-text: non-printing - spaces stay, non-breaking ones too", _
           VLA_Runtime.VlaTextOp("a b" & ChrW$(160) & "c", "remove-non-printing"), "a b" & ChrW$(160) & "c"

    Dim desc As String
    Dim ignored As String
    Dim bad As Variant
    For Each bad In Array("sideways", "")
        desc = ""
        On Error Resume Next
        Err.Clear
        ignored = VLA_Runtime.VlaTextOp("abc", CStr(bad))
        desc = Err.Description
        On Error GoTo 0
        Report "g-text: an unknown change '" & CStr(bad) & "' refuses by name", _
               InStr(1, desc, "unknown change '" & CStr(bad) & "'", vbTextCompare) > 0, "got: " & desc
    Next bad
End Sub

' G-TEXT slice 2: text in a variable, purely - the marker helper, the pad,
' and how one value reads as text. Numbers here are whole, so no pin
' depends on this machine's decimal mark. Every refusal is pinned by the
' fragment that names it; the cell-reading halves are the host suite's.
Private Sub TestTextValues()
    CheckV "g-text: text before the first marker", VLA_Runtime.VlaTextBeside("AB-CD-EF", "-", "before", "first"), "AB"
    CheckV "g-text: text after the first marker", VLA_Runtime.VlaTextBeside("AB-CD-EF", "-", "after", "first"), "CD-EF"
    CheckV "g-text: text before the last marker", VLA_Runtime.VlaTextBeside("AB-CD-EF", "-", "before", "last"), "AB-CD"
    CheckV "g-text: text after the last marker", VLA_Runtime.VlaTextBeside("AB-CD-EF", "-", "after", "last"), "EF"
    CheckV "g-text: a marker of several characters", VLA_Runtime.VlaTextBeside("Total: 42", ": ", "after", "first"), "42"
    CheckV "g-text: the marker is found in any case, as contains finds it", _
           VLA_Runtime.VlaTextBeside("aXb", "x", "after", "first"), "b"
    CheckV "g-text: a marker at the very start leaves nothing before it", _
           VLA_Runtime.VlaTextBeside("-x", "-", "before", "first"), ""
    CheckV "g-text: a number reads as its text", VLA_Runtime.VlaTextBeside(1234, "2", "before", "first"), "1"

    CheckV "g-text: padded on the left with zeros", VLA_Runtime.VlaTextPad("42", "0", 5, "left"), "00042"
    CheckV "g-text: a number padded on the left", VLA_Runtime.VlaTextPad(42, "0", 5, "left"), "00042"
    CheckV "g-text: padded on the right with spaces", VLA_Runtime.VlaTextPad("ab", " ", 5, "right"), "ab   "
    CheckV "g-text: text already that long is unchanged", VLA_Runtime.VlaTextPad("abcde", "0", 5, "left"), "abcde"
    CheckV "g-text: text longer than the width is never cut", VLA_Runtime.VlaTextPad("123456", "0", 3, "left"), "123456"
    CheckV "g-text: nothing padded is all pad", VLA_Runtime.VlaTextPad(Empty, "*", 3, "right"), "***"

    ' How one value reads as text, through VlaTextOp.
    CheckV "g-text: TRUE reads as Excel shows it", VLA_Runtime.VlaTextOp(True, "lower"), "true"
    CheckV "g-text: FALSE reads as Excel shows it", VLA_Runtime.VlaTextOp(False, "upper"), "FALSE"
    CheckV "g-text: nothing reads as nothing", VLA_Runtime.VlaTextOp(Empty, "upper"), ""
    CheckV "g-text: a whole number reads as its digits", VLA_Runtime.VlaTextOp(42, "remove-extra-spaces"), "42"

    CheckTextRefusal "g-text: a marker that is not there refuses by name", _
                     "AB-CD", "#", "before", "first", Empty, "'#' is not in 'AB-CD'"
    CheckTextRefusal "g-text: an empty marker refuses by name", _
                     "AB-CD", "", "after", "first", Empty, "the text to look for is empty"
    CheckTextRefusal "g-text: an unknown side refuses by name", _
                     "AB-CD", "-", "around", "first", Empty, "unknown kind 'around'"
    CheckTextRefusal "g-text: an unknown occurrence refuses by name", _
                     "AB-CD", "-", "before", "middle", Empty, "unknown kind 'middle'"
    CheckTextRefusal "g-text: a pad of two characters refuses by name", _
                     "42", "00", "left", "", 5, "'00' is not one character"
    CheckTextRefusal "g-text: an empty pad refuses by name", _
                     "42", "", "left", "", 5, "is not one character"
    CheckTextRefusal "g-text: a width that is not whole refuses by name", _
                     "42", "0", "left", "", 2.5, "is not a number of characters"
    CheckTextRefusal "g-text: a negative width refuses by name", _
                     "42", "0", "left", "", -1, "is not a number of characters"
    CheckTextRefusal "g-text: a width given as text refuses by name", _
                     "42", "0", "left", "", "5", "'5' is not a number of characters"
    CheckTextRefusal "g-text: an unknown pad side refuses by name", _
                     "42", "0", "middle", "", 5, "unknown kind 'middle'"

    Dim desc As String
    Dim ignored As String
    desc = ""
    On Error Resume Next
    Err.Clear
    ignored = VLA_Runtime.VlaTextOp(CVErr(2042), "upper")
    desc = Err.Description
    On Error GoTo 0
    Report "g-text: an error value refuses by name", InStr(1, desc, "is an error", vbTextCompare) > 0, "got: " & desc
    desc = ""
    On Error Resume Next
    Err.Clear
    ignored = VLA_Runtime.VlaTextOp(New Collection, "upper")
    desc = Err.Description
    On Error GoTo 0
    Report "g-text: a list where one value belongs refuses by name", _
           InStr(1, desc, "this needs one value", vbTextCompare) > 0, "got: " & desc
End Sub

' One refusal from VlaTextBeside (when width is Empty) or VlaTextPad
' (when it is not): pad and side ride the marker and side arguments.
Private Sub CheckTextRefusal(ByVal name As String, ByVal txt As Variant, ByVal marker As Variant, _
                             ByVal side As String, ByVal which As String, ByVal width As Variant, _
                             ByVal wantFrag As String)
    Dim desc As String
    Dim ignored As String
    On Error Resume Next
    Err.Clear
    If IsEmpty(width) Then
        ignored = VLA_Runtime.VlaTextBeside(txt, marker, side, which)
    Else
        ignored = VLA_Runtime.VlaTextPad(txt, marker, width, side)
    End If
    desc = Err.Description
    On Error GoTo 0
    Report name, InStr(1, desc, wantFrag, vbTextCompare) > 0, "got: " & desc
End Sub

' IN2.7: EvalOpChain's 18 operators, purely - AS.8's own scan found only
' +/-/> had interpreter cases; this pins the rest. 'is' is deliberately
' absent (needs real object identity - a live-host concern, the same
' "not exhaustive" precedent msgbox/inputbox and IN2.0's object-dispatch
' pins already set for this suite - see VLA_Tests_Host.bas for a real
' Range comparison instead). The 3-operand '<' case is the point as much
' as any single operator: (< 3 2 1) is True, NOT False - EvalOpChain is a
' literal left-to-right FOLD, matching what EmitChain's own generated
' VBA text does ("((3 < 2) < 1)"), not mathematical range-chaining. VBA
' folds (3 < 2) to False, coerces False to 0, then evaluates (0 < 1),
' which is True - pinned exactly so a future reader trusts the fold
' model instead of "fixing" it into something EmitChain doesn't do.
Private Sub TestInterpreterOperators()
    CheckV "in2.7: * chains N-ary, like EmitChain's own text", _
           VLA_Interpreter.VlaEvalExpression("(* 2 3 4)"), 24
    CheckV "in2.7: & concatenates, not forced through CDbl", _
           VLA_Interpreter.VlaEvalExpression("(& ""a"" ""b"" ""c"")"), "abc"
    CheckV "in2.7: / divides", _
           VLA_Interpreter.VlaEvalExpression("(/ 10 4)"), 2.5
    CheckV "in2.7: backslash is VBA's integer division", _
           VLA_Interpreter.VlaEvalExpression("(\ 10 3)"), 3
    CheckV "in2.7: = compares equal", _
           VLA_Interpreter.VlaEvalExpression("(= 1 1)"), True
    CheckV "in2.7: <> compares unequal", _
           VLA_Interpreter.VlaEvalExpression("(<> 1 2)"), True
    CheckV "in2.7: < now supports strings, not just CDbl-forced numbers", _
           VLA_Interpreter.VlaEvalExpression("(< ""abc"" ""abd"")"), True
    CheckV "in2.7: > folds N-ary, closing its own pre-existing 2-operand-only gap", _
           VLA_Interpreter.VlaEvalExpression("(> 5 3 1)"), False
    CheckV "in2.7: < folds left-to-right, not mathematical range-chaining (see this Sub's own header note)", _
           VLA_Interpreter.VlaEvalExpression("(< 3 2 1)"), True
    CheckV "in2.7: <= compares", _
           VLA_Interpreter.VlaEvalExpression("(<= 5 5)"), True
    CheckV "in2.7: >= compares", _
           VLA_Interpreter.VlaEvalExpression("(>= 3 5)"), False
    CheckV "in2.7: and", _
           VLA_Interpreter.VlaEvalExpression("(and true false)"), False
    CheckV "in2.7: or", _
           VLA_Interpreter.VlaEvalExpression("(or false true)"), True
    CheckV "in2.7: xor", _
           VLA_Interpreter.VlaEvalExpression("(xor true true)"), False
    CheckV "in2.7: imp", _
           VLA_Interpreter.VlaEvalExpression("(imp false true)"), True
    CheckV "in2.7: eqv", _
           VLA_Interpreter.VlaEvalExpression("(eqv true false)"), False
    CheckV "in2.7: mod", _
           VLA_Interpreter.VlaEvalExpression("(mod 10 3)"), 1
    CheckV "in2.7: like, VBA pattern matching", _
           VLA_Interpreter.VlaEvalExpression("(like ""hello"" ""h*"")"), True
    CheckV "in2.7: not", _
           VLA_Interpreter.VlaEvalExpression("(not true)"), False

    ' Regression: existing +/- chains (EvalChain, untouched by this pass)
    ' still work exactly as before.
    CheckV "in2.7: + still chains via the original EvalChain, unchanged", _
           VLA_Interpreter.VlaEvalExpression("(+ 1 2 3)"), 6
    CheckV "in2.7: unary - still negates, unchanged", _
           VLA_Interpreter.VlaEvalExpression("(- 5)"), -5
End Sub

' ---------------------------------------------------------------------
'  REPLEVAL.0: EvalExpr's own new "quote" case (VLA_Interpreter.bas) -
'  found live, via eval's own first real use, when eval "(quote (1 2
'  3))" raised "'1' is not a form ..." instead of yielding an array.
'  TestArrayPrimitive's own precedent followed exactly: an array result
'  is checked structurally (IsArray/LBound/UBound/elements), never
'  CStr'd - CStr on a VBA array raises Type mismatch, the same hazard
'  that test's own header note already names.
' ---------------------------------------------------------------------
Private Sub TestInterpreterQuote()
    Dim arr As Variant
    arr = VLA_Interpreter.VlaEvalExpression("(quote (1 2 3))")
    Dim ok As Boolean, detail As String
    If IsArray(arr) Then
        ok = (LBound(arr) = 0) And (UBound(arr) = 2) _
             And Arr1DItemIs(arr, 0, "1") And Arr1DItemIs(arr, 1, "2") And Arr1DItemIs(arr, 2, "3")
        detail = "array, length " & (UBound(arr) - LBound(arr) + 1)
    Else
        detail = "not an array: " & CStr(arr)
    End If
    Report "repl-eval: (quote (1 2 3)) evaluates to a real array of numbers, not a call", ok, detail

    ' A quoted bare symbol becomes a STRING at runtime - QuoteDatum's
    ' own convention on the compile side (VLA.bas), mirrored exactly:
    ' quoting a symbol never invents a distinct "symbol" runtime value.
    CheckV "repl-eval: (quote foo) yields the string ""foo"", matching QuoteDatum's own convention", _
           VLA_Interpreter.VlaEvalExpression("(quote foo)"), "foo"

    ' A string literal inside quote stays exactly that string - never
    ' re-wrapped, never treated as a symbol.
    CheckV "repl-eval: a string literal inside quote is unwrapped to its own content", _
           VLA_Interpreter.VlaEvalExpression("(quote ""hi"")"), "hi"

    ' Mixed data - number, string literal, bare symbol - each converted
    ' by its OWN rule, recursively, never by evaluating any element as
    ' code (a symbol here, "three", would raise if EvalExpr's dynamic
    ' dispatch ever touched it as a call head).
    Dim mixed As Variant
    mixed = VLA_Interpreter.VlaEvalExpression("(quote (1 ""two"" three))")
    Dim mixedOk As Boolean, mixedDetail As String
    If IsArray(mixed) Then
        mixedOk = Arr1DItemIs(mixed, 0, "1") And Arr1DItemIs(mixed, 1, "two") And Arr1DItemIs(mixed, 2, "three")
        mixedDetail = "elements: " & Arr1DText(mixed, 0) & " / " & Arr1DText(mixed, 1) & " / " & Arr1DText(mixed, 2)
    Else
        mixedDetail = "not an array: " & CStr(mixed)
    End If
    Report "repl-eval: quote converts each element by its own rule - number, string, symbol-as-string", mixedOk, mixedDetail

    ' The empty list quotes to a real zero-length array, not an error -
    ' TestArrayPrimitive's own (array) pin, same shape, same reason.
    ' NOT named "empty" - that collides with VBA's own Empty keyword
    ' (the uninitialized-Variant literal), a real compile-time syntax
    ' error caught live, not a style choice.
    Dim emptyArr As Variant
    emptyArr = VLA_Interpreter.VlaEvalExpression("(quote ())")
    Report "repl-eval: (quote ()) is a real zero-length array, not an error", _
           Arr1DIsEmpty(emptyArr), "got: " & TypeName(emptyArr)

    ' Arity: exactly one datum, same message EmitQuote's own compile-side
    ' check raises (VLA.bas) - checked directly against the interpreter,
    ' not assumed to match just because the wording was copied.
    Dim d As String
    On Error Resume Next
    Err.Clear
    VLA_Interpreter.VlaEvalExpression("(quote a b)")
    d = Err.Description
    On Error GoTo 0
    Report "repl-eval: quote refuses more than one datum", _
           InStr(1, d, "quote takes exactly one datum", vbTextCompare) > 0, "got: " & d
End Sub

' ---------------------------------------------------------------------
'  G6: `array` - list-valued slots' own new runtime primitive
'  (VLA.bas's EmitExpr, VLA_Interpreter.bas's EvalExpr). Pinned
'  directly against both backends here, not only through a translated
'  English sentence (TestG6, VLA_Tests_Grammar.bas, covers that
'  composition) - so a break in either backend's own case arm is
'  caught even if TestG6 didn't happen to exercise this exact shape,
'  matching AS.8's own backend-parity discipline. The interpreter side
'  can't go through CheckV: CStr on a VBA array raises "Type mismatch",
'  the same class of gotcha CStr on a possible Object already needed a
'  guard for elsewhere in this codebase (quote-if's own error message,
'  VLA.bas) - checked structurally instead, never CStr'd.
' ---------------------------------------------------------------------
Private Sub TestArrayPrimitive()
    ' Compile backend: a real VBA Array(...) literal.
    Dim vbaOut As String
    vbaOut = TryTranspile("g6-array: emits a VBA Array(...) literal", _
                          "(sub t () (debug-print (array ""a"" ""b"" ""c"")))")
    If Len(vbaOut) > 0 Then
        CheckFrags "g6-array: emits a VBA Array(...) literal", vbaOut, Array("Array(""a"", ""b"", ""c"")")
    End If

    ' Interpreter backend: a real Variant array, right length and
    ' elements, in order.
    Dim arrResult As Variant
    arrResult = VLA_Interpreter.VlaEvalExpression("(array ""a"" ""b"" ""c"")")
    Dim arrOk As Boolean, arrDetail As String
    If IsArray(arrResult) Then
        arrOk = (LBound(arrResult) = 0) And (UBound(arrResult) = 2) _
                And Arr1DItemIs(arrResult, 0, "a") And Arr1DItemIs(arrResult, 1, "b") And Arr1DItemIs(arrResult, 2, "c")
        arrDetail = "array, length " & (UBound(arrResult) - LBound(arrResult) + 1)
    Else
        arrDetail = "not an array: " & CStr(arrResult)
    End If
    Report "g6-array: the interpreter evaluates (array ...) to a real Variant array, right length and order", _
           arrOk, arrDetail

    ' Zero items - (array) with nothing to list - is a real zero-length
    ' array, never an error. A field-list slot always matches at least
    ' one item (MatchRefToken, VLA_English.bas), but the primitive
    ' itself makes no such assumption, so this is checked directly
    ' rather than left implicit.
    Dim arrEmpty As Variant
    arrEmpty = VLA_Interpreter.VlaEvalExpression("(array)")
    Dim emptyOk As Boolean
    emptyOk = Arr1DIsEmpty(arrEmpty)
    Report "g6-array: (array) with no items is a real zero-length array, not an error", _
           emptyOk, "got: " & TypeName(arrEmpty)
End Sub

' L-INTERPOLATE: (interpolate tpl :key val ...) - both backends' own
' header notes (VLA.bas's EmitInterpolateCall, VLA_Interpreter.bas's
' EvalInterpolateCall) have the full design. Named "interpolate", not
' CL's "format" - this codebase's own format-as-currency/-percent/
' -date (english.vla) already own "format" for visual cell styling.
' Pure throughout - VlaEvalExpression needs no live workbook for any
' expression here, and TryTranspile only ever inspects generated text,
' never runs it.
Private Sub TestLInterpolate()
    ' Compile backend: an ordinary "&" chain, same shape the two
    ' DATALOG macros this primitive replaces already hand-spliced.
    Dim vbaOut As String
    vbaOut = TryTranspile("l-interpolate: emits a literal/hole ""&"" chain", _
                          "(sub t () (debug-print (interpolate ""a{x}b"" :x 5)))")
    If Len(vbaOut) > 0 Then
        CheckFrags "l-interpolate: emits a literal/hole ""&"" chain", vbaOut, _
                   Array("""a"" & 5 & ""b""")
    End If

    ' A hole reused twice in one template - the whole reason this
    ' primitive uses named holes rather than positional {0}/{1}
    ' (datalog-filter-place/datalog-chain-place each reuse a hole this
    ' way) - costs the caller nothing extra; the value is supplied once.
    vbaOut = TryTranspile("l-interpolate: a repeated hole reuses its one supplied value", _
                          "(sub t () (debug-print (interpolate ""{a}-{a}"" :a ""hi"")))")
    If Len(vbaOut) > 0 Then
        CheckFrags "l-interpolate: a repeated hole reuses its one supplied value", vbaOut, _
                   Array("""hi"" & ""-"" & ""hi""")
    End If

    ' "{{"/"}}" escape to literal braces - no hole, no keyword args
    ' needed at all.
    vbaOut = TryTranspile("l-interpolate: doubled braces escape to a literal brace", _
                          "(sub t () (debug-print (interpolate ""{{literal}}"")))")
    If Len(vbaOut) > 0 Then
        CheckFrags "l-interpolate: doubled braces escape to a literal brace", vbaOut, _
                   Array("""{literal}""")
    End If

    ' Interpreter backend: real substitution, real VBA "&" coercion on
    ' a non-string hole value (42, a Double) - no separate coercion
    ' rule, matching EvalOpChain's own "&" case exactly.
    CheckV "l-interpolate: the interpreter substitutes named holes", _
           VLA_Interpreter.VlaEvalExpression("(interpolate ""Hello {name}!"" :name ""World"")"), _
           "Hello World!"
    CheckV "l-interpolate: a non-string hole value coerces the same way ""&"" does", _
           VLA_Interpreter.VlaEvalExpression("(interpolate ""n={n}"" :n 42)"), _
           "n=42"
    CheckV "l-interpolate: a repeated hole reuses its one supplied value (interpreter)", _
           VLA_Interpreter.VlaEvalExpression("(interpolate ""{a}-{a}"" :a ""hi"")"), _
           "hi-hi"

    ' Refusals - every malformed-template/argument case gets its own
    ' named id (VLA_Messages.bas), never a bare type-mismatch.
    CheckInterpolateRefusal "l-interpolate: an unknown hole refuses by name", _
        "(interpolate ""{oops}"")", "'oops'"
    CheckInterpolateRefusal "l-interpolate: an unused keyword argument refuses by name", _
        "(interpolate ""no holes here"" :x 1)", "'x'"
    CheckInterpolateRefusal "l-interpolate: a computed (non-literal) template refuses", _
        "(interpolate somevar :y 1)", "computed value"
    CheckInterpolateRefusal "l-interpolate: an unclosed hole refuses", _
        "(interpolate ""abc{def"")", "unclosed hole"
    CheckInterpolateRefusal "l-interpolate: an empty hole refuses", _
        "(interpolate ""abc{}def"")", "empty hole"
    CheckInterpolateRefusal "l-interpolate: a positional argument where a keyword is expected refuses", _
        "(interpolate ""{x}"" 5)", "keyword pairs"
    CheckInterpolateRefusal "l-interpolate: a dangling keyword with no value refuses", _
        "(interpolate ""{x}"" :x)", "missing its value"
End Sub

' L-INTERPOLATE: exercises a refusal through BOTH backends from one
' bare interpolate expression - the interpreter via VlaEvalExpression,
' the compiler via VlaTranspile with the SAME expression wrapped in
' "(sub t () (debug-print ...))" (TestArrayPrimitive's own compile-
' backend shape). Both sides must refuse, and the SAME wantFrag must
' appear in both descriptions - AS.8 parity applied to a refusal, not
' just a success. Every case here is a STRUCTURAL check (a literal-
' template test, an arg-shape test) that never needs a bound variable -
' "somevar"/"{x}" et al never have to actually resolve, since both
' refusals fire by inspecting the raw form, before either backend would
' ever evaluate/emit the pieces inside it.
Private Sub CheckInterpolateRefusal(ByVal name As String, ByVal interpolateExpr As String, ByVal wantFrag As String)
    Dim d As String
    On Error Resume Next
    VLA_Interpreter.VlaEvalExpression interpolateExpr
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report name & " (interpreter)", InStr(1, d, wantFrag, vbTextCompare) > 0, "got: " & d

    d = ""
    On Error Resume Next
    VlaTranspile "(sub t () (debug-print " & interpolateExpr & "))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report name & " (compiler)", InStr(1, d, wantFrag, vbTextCompare) > 0, "got: " & d
End Sub

' IN2.3: do-until and select, purely - no worksheet needed (for-each's
' own pin lives in VLA_Tests_Host.bas instead, over a real Range,
' matching how the corpus actually uses it - "Remember range B2:B4 as
' results. For each r in results..." - rather than the interpreter's
' unsupported (new Collection), a separate, pre-existing gap this item
' does not touch). exit-do is proven through a nested if, not a bare
' loop body, specifically to prove mLoopBreak really propagates through
' ExecBody/ExecIf rather than only working when exit-do is the loop's
' own direct child.
Private Sub TestInterpreterControlFlow()
    Dim frame As Object

    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin (dim n Double) (set! n 1)" & _
        " (do-until (> n 5) (set! n (+ n 1))))")
    CheckV "in2.3: do-until loops while its condition is false, testing before each pass", _
           VLA_Runtime.VlaDictGet(frame, "n"), 6

    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin (dim n Double) (set! n 1)" & _
        " (do-until (> n 100)" & _
        "   (set! n (+ n 1))" & _
        "   (if (> n 3) (then (exit-do)))))")
    CheckV "in2.3: exit-do stops the loop immediately, from inside a nested if", _
           VLA_Runtime.VlaDictGet(frame, "n"), 4

    ' exit-do's own sibling (ExecFor shares the same mLoopBreak check) -
    ' functionally supported since IN2.3 but never pinned by name until
    ' now (AS.8's own scanner found the gap).
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin (dim n Double) (set! n 0)" & _
        " (for (i 1 10)" & _
        "   (set! n (+ n 1))" & _
        "   (if (> n 3) (then (exit-for)))))")
    CheckV "in2.3: exit-for stops the loop immediately, from inside a nested if", _
           VLA_Runtime.VlaDictGet(frame, "n"), 4

    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin (dim label)" & _
        " (select 2" & _
        "   (case (1) (set! label ""one""))" & _
        "   (case (2 3) (set! label ""two-or-three""))" & _
        "   (case-else (set! label ""other""))))")
    CheckV "in2.3: select matches a multi-value case, first match wins", _
           VLA_Runtime.VlaDictGet(frame, "label"), "two-or-three"

    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin (dim label)" & _
        " (select 99" & _
        "   (case (1) (set! label ""one""))" & _
        "   (case (2 3) (set! label ""two-or-three""))" & _
        "   (case-else (set! label ""other""))))")
    CheckV "in2.3: select falls to case-else when nothing matches", _
           VLA_Runtime.VlaDictGet(frame, "label"), "other"
End Sub

' IN.10: user-procedure call/return - pins mirroring the real shapes
' instructions_golden.vla's own 8 call sites use (positional, named-with-
' defaults, nullary-as-value, nullary-statement), plus recursion,
' exit-sub's unwind, and the latent bug this item's own roadmap text
' named directly: before this pass, EVERY top-level sub's body ran
' once unconditionally, param-blind, in file order - "never-called"
' below proves a declared-but-uncalled procedure now stays dormant.
Private Sub TestInterpreterCallReturn()
    Dim frame As Object

    ' Positional binding + (return <expr>) - instructions.txt's own (tax 100).
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(function double-it ((amount Variant)) (return (* amount 2)))" & vbCrLf & _
        "(sub main () (dim total) (set! total (double-it 21)))")
    CheckV "in.10: positional argument binding + return", _
           VLA_Runtime.VlaDictGet(frame, "total"), 42

    ' Named binding, every default omitted - instructions.txt's own (stamp).
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(function stamp ((optional row-number Variant 1) (optional value Variant ""ok""))" & _
        " (return (& row-number ""-"" value)))" & vbCrLf & _
        "(sub main () (dim result) (set! result (stamp)))")
    CheckV "in.10: named-argument call with every default applied", _
           VLA_Runtime.VlaDictGet(frame, "result"), "1-ok"

    ' Named binding, both supplied - instructions.txt's own
    ' (stamp :row-number 2 :value "beta").
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(function stamp ((optional row-number Variant 1) (optional value Variant ""ok""))" & _
        " (return (& row-number ""-"" value)))" & vbCrLf & _
        "(sub main () (dim result) (set! result (stamp :row-number 2 :value ""beta"")))")
    CheckV "in.10: named-argument call with both arguments supplied", _
           VLA_Runtime.VlaDictGet(frame, "result"), "2-beta"

    ' Nullary function called bare, as a value - instructions.txt's own (vat-rate).
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(function half () (return (/ 10 2)))" & vbCrLf & _
        "(sub main () (dim r) (set! r (half)))")
    CheckV "in.10: nullary function call in expression position", _
           VLA_Runtime.VlaDictGet(frame, "r"), 5

    ' Nullary sub called as a statement - instructions.txt's own (tidy-up) -
    ' observed through the effect log (the callee's own locals are not
    ' visible to the caller, by design, so debug-print is the only
    ' externally observable proof the body actually ran).
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(sub announce () (debug-print ""tidied""))" & vbCrLf & _
        "(sub main () (announce))")
    CheckV "in.10: nullary statement call actually runs the callee's body", _
           CBool(InStr(VLA_Interpreter.VlaInterpreterEffectLog(), "tidied") > 0), True

    ' Recursion through a real call stack (not the emitter's L18 TCO -
    ' an explicit non-goal for this item, real recursion is correct
    ' without it).
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(function fact ((n Variant))" & _
        " (if (> n 1) (then (return (* n (fact (- n 1))))) (else (return 1))))" & vbCrLf & _
        "(sub main () (dim r) (set! r (fact 5)))")
    CheckV "in.10: recursive user-procedure calls via a real call stack", _
           VLA_Runtime.VlaDictGet(frame, "r"), 120

    ' exit-sub unwinds immediately, through an enclosing if - mLoopBreak's
    ' own shape (IN2.3), scoped to the call frame instead of a loop.
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(sub early ((flag Variant)) (debug-print ""before"")" & _
        " (if flag (then (exit-sub))) (debug-print ""after""))" & vbCrLf & _
        "(sub main () (early true))")
    Dim logTrue As String
    logTrue = VLA_Interpreter.VlaInterpreterEffectLog()
    CheckV "in.10: exit-sub stops the callee immediately, skipping later statements", _
           CBool(InStr(logTrue, "before") > 0 And InStr(logTrue, "after") = 0), True

    Set frame = VLA_Interpreter.VlaInterpret( _
        "(sub early ((flag Variant)) (debug-print ""before"")" & _
        " (if flag (then (exit-sub))) (debug-print ""after""))" & vbCrLf & _
        "(sub main () (early false))")
    Dim logFalse As String
    logFalse = VLA_Interpreter.VlaInterpreterEffectLog()
    CheckV "in.10: without exit-sub the callee's remaining statements still run", _
           CBool(InStr(logFalse, "before") > 0 And InStr(logFalse, "after") > 0), True

    ' exit-sub's function-shaped sibling (same "Case exit-sub, exit-function"
    ' line) - a bare exit-function unwinds immediately AND leaves the
    ' return value at Empty, the same default an unassigned real VBA
    ' Function returns (mProcReturnValue is never touched, since
    ' (return 99) never runs).
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(function early-return ((flag Variant))" & _
        " (if flag (then (exit-function))) (return 99))" & vbCrLf & _
        "(sub main () (dim r) (set! r (early-return true)))")
    CheckV "in.10: exit-function stops the callee immediately, before its own return", _
           VLA_Runtime.VlaDictGet(frame, "r"), ""

    ' The bug this item's own roadmap text named: before this pass,
    ' EVERY top-level sub's body ran once, param-blind, in file order.
    ' "never-called" must now stay dormant, and main must still run.
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(sub never-called () (debug-print ""should-not-run""))" & vbCrLf & _
        "(sub main () (dim x) (set! x 1))")
    CheckV "in.10: a declared-but-uncalled procedure no longer executes", _
           CBool(InStr(VLA_Interpreter.VlaInterpreterEffectLog(), "should-not-run") > 0), False
    CheckV "in.10: main still runs normally alongside other declared procedures", _
           VLA_Runtime.VlaDictGet(frame, "x"), 1
End Sub

' IN.3: module-level scope visibility, IN.10's own named non-goal
' ("a call frame is fresh and ISOLATED - it does not see the caller's/
' module's own top-level dim/const bindings") measured against the real
' corpus rather than left an open question: instructions.txt's "Define
' hot-pink as ..." is a true top-level (const hot-pink ...), and
' "To tidy-up:" - a real called procedure - reads it. Also regresses the
' "const" ExecStmt case this same corpus read found missing entirely
' (grepped: no "const" case existed anywhere in this module before this
' pass) - both fixes are exercised by every check below, since none of
' them would get past the top-level (const ...) declaration otherwise.
Private Sub TestInterpreterModuleScope()
    Dim frame As Object

    ' The real gap: a module-level const, read from inside a CALLED
    ' procedure's own isolated frame (instructions.txt's hot-pink/tidy-up
    ' shape exactly - a nullary sub reading a top-level const).
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(const greeting ""hi"")" & vbCrLf & _
        "(function echo () (return greeting))" & vbCrLf & _
        "(sub main () (dim r) (set! r (echo)))")
    CheckV "in.3: a called procedure reads a module-level const (hot-pink/tidy-up shape)", _
           VLA_Runtime.VlaDictGet(frame, "r"), "hi"

    ' Shadowing: a same-named PARAMETER in the callee must win over the
    ' module-level fallback, not be silently overridden by it - the
    ' fallback only fires when the call frame itself has no binding.
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(const x 1)" & vbCrLf & _
        "(function shadow ((x Variant)) (return x))" & vbCrLf & _
        "(sub main () (dim r) (set! r (shadow 99)))")
    CheckV "in.3: a callee's own parameter shadows a same-named module-level const", _
           VLA_Runtime.VlaDictGet(frame, "r"), 99

    ' A genuinely undefined name - present in NEITHER the call frame nor
    ' module scope - still raises loudly, proving the fallback narrows
    ' the miss rather than swallowing every unbound-name error.
    Dim raised As Boolean
    On Error Resume Next
    VLA_Interpreter.VlaInterpret _
        "(function bad () (return nowhere))" & vbCrLf & "(sub main () (bad))"
    raised = (Err.Number <> 0)
    On Error GoTo 0
    Report "in.3: a name unbound in both the call frame and module scope still raises", _
           raised, "VlaInterpret did not raise for a truly undefined name"
End Sub

' IN.3: (new Collection) - VLA_Interpreter.bas's own EvalExpr "new" Case
' note has the full reasoning. Found live, not read: english.vla's
' V3.1 "Create a list called ..."/"Append ... to ..." macros
' ((begin (dim found-items Collection) (obj-set! found-items (new
' Collection)))) raised "there is nothing stored at key 'Collection'" -
' the type-name argument was being evaluated as an EXPRESSION (a plain
' variable lookup) before this fix, since EvalExpr had no dedicated case
' for "new" and fell through to the generic dynamic-head dispatch, which
' evaluates every remaining list element as an argument.
Private Sub TestInterpreterNewCollection()
    Dim frame As Object
    Set frame = VLA_Interpreter.VlaInterpret("(begin (dim c) (obj-set! c (new Collection)))")
    Report "in.3: (new Collection) returns a real Collection object", _
           TypeName(VLA_Runtime.VlaDictGet(frame, "c")) = "Collection", _
           "got " & TypeName(VLA_Runtime.VlaDictGet(frame, "c"))

    ' A genuinely unsupported type still refuses in words - not the
    ' misleading "undefined variable" miss this fix replaces.
    Dim raised As Boolean
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (dim c) (obj-set! c (new Dictionary)))"
    raised = (Err.Number <> 0)
    On Error GoTo 0
    Report "in.3: an unsupported (new ...) type still refuses in words", raised, _
           "VlaInterpret did not raise for an unsupported new-type"

    ' IN.11: the actual real-corpus shape this pin's own siblings never
    ' exercised - creating a Collection AND appending a real value AND
    ' reading it back. "Set pick-check to item 2 of found-items."
    ' (instructions.txt line 243, "found-items" built exactly this way -
    ' Create a list called .../Append ... to ...) returned a raw-
    ' pointer-shaped garbage number instead of the real appended value
    ' once VerifyReportInterpreter finally reached it live - the real
    ' cause was a genuine VBA quirk in CallByNameArgs/CallByNameArgsVoid
    ' (VLA_Interpreter.bas's own IN.11 note on CallByNameArgs has the
    ' full mechanism, found only after a standalone, zero-shared-state
    ' repro outside this project's own test infrastructure - a throwaway
    ' scratch module, not kept here), now fixed at its source. This pin
    ' is the real-corpus-shaped regression proof.
    Dim frame2 As Object
    Set frame2 = VLA_Interpreter.VlaInterpret( _
        "(begin (dim c) (obj-set! c (new Collection)) (. c add 300) (. c add 400) (dim x) (set! x (vlaitem c 2)))")
    CheckV "in.11: appending a number to a (new Collection) and reading it back (via vlaitem)", _
           VLA_Runtime.VlaDictGet(frame2, "x"), 400

    ' The same append, read back via real VBA .Item directly on the
    ' Collection pulled out of the frame - not through this
    ' interpreter's own read dispatch at all (ruling out a SEPARATE
    ' read-side bug were this ever to regress: if this pin passes but
    ' the one above does not, the problem moved to TryRuntimeHelper's
    ' own Application.Run path, not .add's own storage). A first
    ' attempt read back via "(. c item 2)" instead - DynamicGet's own
    ' CallByNameArgs path - but Collection's "Item" turned out to be
    ' its own separate, unrelated gap (unresolvable via CallByName's
    ' VbGet/VbMethod fallback at all, the same "Borders"-shaped
    ' parameterized-default-property issue found once already) -
    ' raising before ever reaching this comparison, a distraction from
    ' the actual question, not chased further here.
    Dim frame3 As Object
    Set frame3 = VLA_Interpreter.VlaInterpret( _
        "(begin (dim c) (obj-set! c (new Collection)) (. c add 300) (. c add 400))")
    Dim rawColl As Collection
    Set rawColl = VLA_Runtime.VlaDictGet(frame3, "c")
    CheckV "in.11: appending a number to a (new Collection), read back via real VBA .Item (bypassing this interpreter's own read dispatch entirely)", _
           rawColl.Item(2), 400
End Sub

' SEC.1 Tier 2: the CallByName fallback that used to sit at the bottom
' of DynamicGet/DynamicCall/DynamicSet is gone - anything not in their
' own native Select Case now refuses in words instead of reaching
' arbitrary late-bound dispatch. Collection.Remove is real, host-free
' (no Excel needed, unlike almost every other member this pass
' touched), and was perfectly resolvable through the old CallByName
' fallback - a plain method, none of the parameterized-default-property
' sharp edges IN.3/IN.11 hit elsewhere - so proving it is refused now
' proves the fallback itself is gone, not merely that this one member
' was never reached before. Pre-seeded real state (a genuine
' (new Collection) with one real element), not a bypass toggle -
' SEC.2's own "no test-bypass toggle" discipline, applied here too.
Private Sub TestInterpreterSec1DynamicMemberRefused()
    Dim raised As Boolean
    Dim desc As String
    On Error Resume Next
    Err.Clear
    VLA_Interpreter.VlaInterpret "(begin (dim c) (obj-set! c (new Collection)) (. c add 5) (. c remove 1))"
    raised = (Err.Number <> 0)
    desc = Err.Description
    On Error GoTo 0
    Report "sec.1 tier 2: '.remove' on a real Collection (real, CallByName-resolvable before this fix) is refused in words, not silently dispatched", _
           raised And InStr(1, desc, "'remove'", vbBinaryCompare) > 0 And InStr(1, desc, "fixed list of Excel's features", vbBinaryCompare) > 0, _
           "wanted the refusal naming 'remove' and the Interpreter's fixed list, got: raised=" & raised & " desc=" & desc
    ' IN.16: the words are a person's. They named CallByName, the module
    ' and its three procedures, which say how the interpreter is built and
    ' not what the step cannot do.
    Report "in.16: the refusal names no part of how the interpreter is built", _
           raised And InStr(1, desc, "CallByName", vbTextCompare) = 0 And InStr(1, desc, "VLA_Interpreter", vbTextCompare) = 0 _
           And InStr(1, desc, "allowlist", vbTextCompare) = 0 And InStr(1, desc, "Dynamic", vbTextCompare) = 0 _
           And InStr(1, desc, "SEC.1", vbTextCompare) = 0, _
           "got: raised=" & raised & " desc=" & desc
    ' The owner's ruling at the item's pass: the refusal ends on the way
    ' on, the button that runs the same program and is not held to the
    ' list, said as the catalogue says Interpret and Run elsewhere.
    Report "in.16: the refusal ends on Compile and Run, which is not held to the list", _
           raised And InStr(1, desc, "Press Compile and Run instead", vbBinaryCompare) > 0 _
           And InStr(1, desc, "is not held to this list", vbBinaryCompare) > 0, _
           "got: raised=" & raised & " desc=" & desc
End Sub

' IN.16: what a '.' place says after its member is the member's
' arguments, and ExecSet never read them: a write carried a value and
' nothing else, so (set! (. (worksheets s) range r) e), the phrasebook's
' write to a cell of a sheet named, was refused, and any other member was
' set with what followed it dropped unread. Held here on a real
' Collection, host-free: a member that takes no argument handed one is
' refused by name (it went to the member itself before, the 1 dropped);
' Range, the one member set with an argument, is refused with two and
' with none; and an argument is evaluated, so one that cannot be is what
' stops the row. The write itself needs a sheet: the host suite's
' TestCellOfSheetHost.
Private Sub TestInterpreterSetPlaceArguments()
    CheckV "in.16: a member that takes no argument, handed one in a set, is refused by name", _
           SetPlaceRefusal("(set! (. c name 1) ""x"")", "'name'"), "refused"
    CheckV "in.16: Range, the one member set with an argument, is refused with two", _
           SetPlaceRefusal("(set! (. c range ""a1"" ""b2"") 5)", "'range'"), "refused"
    CheckV "in.16: and with none, as it always was", _
           SetPlaceRefusal("(set! (. c range) 5)", "'range'"), "refused"
    Dim desc As String
    On Error Resume Next
    Err.Clear
    VLA_Interpreter.VlaInterpret "(begin (dim c) (obj-set! c (new Collection)) (set! (. c name (nosuchhelperatall)) ""x""))"
    desc = Err.Description
    On Error GoTo 0
    Report "in.16: an argument of the place is evaluated before the write, so one that cannot be is what stops the row", _
           InStr(1, desc, "nosuchhelperatall", vbTextCompare) > 0, "got: " & desc
End Sub

' One set on a (new Collection) named c, through the interpreter:
' "refused" when it is refused in the words of the Interpreter's fixed
' list with the member it names, and what it said otherwise.
Private Function SetPlaceRefusal(ByVal setForm As String, ByVal naming As String) As String
    Dim desc As String
    On Error Resume Next
    Err.Clear
    VLA_Interpreter.VlaInterpret "(begin (dim c) (obj-set! c (new Collection)) " & setForm & ")"
    desc = Err.Description
    On Error GoTo 0
    If Len(desc) = 0 Then
        SetPlaceRefusal = "no refusal"
    ElseIf InStr(1, desc, naming, vbBinaryCompare) > 0 And InStr(1, desc, "fixed list of Excel's features", vbBinaryCompare) > 0 Then
        SetPlaceRefusal = "refused"
    Else
        SetPlaceRefusal = desc
    End If
End Function

' IN3.6: on-error/goto/label/resume - pinned directly against raw VLA
' in Case "try"'s own shape (VLA_English.bas's ParseStmt), not just the
' four bare forms parity already checks: (on-error goto <label>) armed,
' a real error jumps to recovery; the SAME shape with no error skips
' recovery via its own (goto <label-past-it>); (on-error resume-next)
' silently absorbs a real error and continues to the next statement;
' and - the item's own named correctness hazard, checked directly, not
' assumed - this interpreter's OWN diagnostic signaling (an unresolved
' head) still escapes an armed handler rather than being swallowed as
' if it were the program's own recoverable error. All five use "(/ 1
' 0)" for the real, genuinely-trappable error: real VBA division,
' unwrapped by any of this project's own Err.Raise calls, so it always
' carries VBA's own default Source - never one of the three this
' project's own diagnostics use - the same real-vs-own distinction a
' live Excel run (instructions.txt's "Go to sheet Nowhere-Land") exercises
' with a COM error instead, without needing Excel to pin it here.
Private Sub TestInterpreterOnError()
    Dim frame As Object

    ' A real error under (on-error goto ...): the failing statement's
    ' own remainder ((set! result 999), never reached) is skipped, the
    ' recovery paragraph runs, and vla-problem's own shape (a plain
    ' variable set from err.description) reads the real failure text.
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin" & vbCrLf & _
        "  (dim problem)" & vbCrLf & _
        "  (dim result)" & vbCrLf & _
        "  (on-error goto errf)" & vbCrLf & _
        "  (set! result (/ 1 0))" & vbCrLf & _
        "  (set! result 999)" & vbCrLf & _
        "  (goto trydone)" & vbCrLf & _
        "  (label errf)" & vbCrLf & _
        "  (set! problem err.description)" & vbCrLf & _
        "  (resume tryr)" & vbCrLf & _
        "  (label tryr)" & vbCrLf & _
        "  (on-error goto 0)" & vbCrLf & _
        "  (set! result -1)" & vbCrLf & _
        "  (label trydone)" & vbCrLf & _
        "  (on-error goto 0))")
    CheckV "in3.6: a real error under (on-error goto ...) runs the recovery, not the rest of the body", _
           VLA_Runtime.VlaDictGet(frame, "result"), -1
    Report "in3.6: err.description is readable in recovery, before (resume ...) clears it", _
           Len(CStr(VLA_Runtime.VlaDictGet(frame, "problem"))) > 0, _
           "problem was empty - err.description did not read the real failure"

    ' No error: the body's own (goto <past-recovery>) fires instead,
    ' and the recovery paragraph never runs at all.
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin" & vbCrLf & _
        "  (dim result)" & vbCrLf & _
        "  (on-error goto errf)" & vbCrLf & _
        "  (set! result 42)" & vbCrLf & _
        "  (goto trydone)" & vbCrLf & _
        "  (label errf)" & vbCrLf & _
        "  (set! result -1)" & vbCrLf & _
        "  (label trydone)" & vbCrLf & _
        "  (on-error goto 0))")
    CheckV "in3.6: (on-error goto ...) with no error skips the recovery paragraph entirely", _
           VLA_Runtime.VlaDictGet(frame, "result"), 42

    ' (on-error resume-next) - show-all-rows's own shape: a real error
    ' is silently absorbed (the failing statement's own assignment
    ' never happens), and execution just continues at the next one.
    Set frame = VLA_Interpreter.VlaInterpret( _
        "(begin" & vbCrLf & _
        "  (dim x)" & vbCrLf & _
        "  (on-error resume-next)" & vbCrLf & _
        "  (set! x (/ 1 0))" & vbCrLf & _
        "  (set! x 5)" & vbCrLf & _
        "  (on-error goto 0))")
    CheckV "in3.6: (on-error resume-next) absorbs a real error and continues at the next statement", _
           VLA_Runtime.VlaDictGet(frame, "x"), 5

    ' The named correctness hazard, checked directly: this
    ' interpreter's OWN diagnostic (an unresolved head - no such form,
    ' place helper, dotted global, built-in, or user procedure) must
    ' still escape an armed handler, not be swallowed as a "recoverable
    ' program error" the way the real (/ 1 0) failure above correctly
    ' was.
    Dim raisedOwn As Boolean
    On Error Resume Next
    VLA_Interpreter.VlaInterpret _
        "(begin (on-error goto errf) (totally-unresolved-head-in3-6) (label errf))"
    raisedOwn = (Err.Number <> 0)
    On Error GoTo 0
    Report "in3.6: this interpreter's own diagnostic raise still escapes an armed on-error handler", _
           raisedOwn, "VlaInterpret did not raise - an interpreter-internal error was silently trapped as if it were a program error"

    ' A goto/resume target that does not exist anywhere is a real bug
    ' (a mistyped label), not a silently stuck flag - raised loudly by
    ' name, the same AS.6 discipline this whole module already follows.
    Dim raisedMissing As Boolean
    On Error Resume Next
    VLA_Interpreter.VlaInterpret "(begin (goto nowhere-in3-6))"
    raisedMissing = (Err.Number <> 0)
    On Error GoTo 0
    Report "in3.6: a goto/resume target label that is never found still raises, rather than silently doing nothing", _
           raisedMissing, "VlaInterpret did not raise for an unresolved goto target"
End Sub

' F5.0: proves VlaPushContext/VlaPopContext round-trip VLA.bas's
' compile-time state, not just that the depth counter moves. Two
' transpiles that each define a differently-named macro, observed
' through the existing Public VlaMacroDoc (reads mMacros/mSubDocs, the
' two object-typed fields most likely to reveal a shallow-copy or
' missed-field bug - mMacros a Dictionary since PDICT.0, mSubDocs still
' a Collection, both captured by reference the same way): the nested
' compile's "beta" must not leak out, and
' popping must bring "alpha" back exactly as it was, not merely make
' VlaContextDepth read 0 again. Guarded the same way TestDotCount is
' (AS.6): a raise anywhere here reports FAIL under this pin's own name
' instead of escaping and killing the suite.
Private Sub TestContextPushPop()
    Dim d As String
    Dim startDepth As Long
    startDepth = VlaContextDepth()

    On Error Resume Next
    VlaTranspile "(defmacro (alpha x) ""alpha's docstring"" (+ x 1))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "f5: context push/pop round-trips compile state", False, "outer transpile error: " & d
        Exit Sub
    End If
    Dim outerDoc As String
    outerDoc = VlaMacroDoc("alpha")

    On Error Resume Next
    VlaPushContext
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "f5: context push/pop round-trips compile state", False, "VlaPushContext error: " & d
        Exit Sub
    End If
    Dim depthAfterPush As Long
    depthAfterPush = VlaContextDepth()

    On Error Resume Next
    VlaTranspile "(defmacro (beta y) ""beta's docstring"" (- y 1))"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "f5: context push/pop round-trips compile state", False, "nested transpile error: " & d
        VlaPopContext   ' balance the stack even after a failed nested compile
        Exit Sub
    End If
    Dim innerAlphaDoc As String, innerBetaDoc As String
    innerAlphaDoc = VlaMacroDoc("alpha")
    innerBetaDoc = VlaMacroDoc("beta")

    On Error Resume Next
    VlaPopContext
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "f5: context push/pop round-trips compile state", False, "VlaPopContext error: " & d
        Exit Sub
    End If
    Dim depthAfterPop As Long
    depthAfterPop = VlaContextDepth()
    Dim restoredAlphaDoc As String, restoredBetaDoc As String
    restoredAlphaDoc = VlaMacroDoc("alpha")
    restoredBetaDoc = VlaMacroDoc("beta")

    Dim ok As Boolean
    ok = (depthAfterPush = startDepth + 1)
    ok = ok And (depthAfterPop = startDepth)
    ok = ok And (Len(outerDoc) > 0)
    ok = ok And (innerAlphaDoc = "")
    ok = ok And (innerBetaDoc = "beta's docstring")
    ok = ok And (restoredAlphaDoc = outerDoc)
    ok = ok And (restoredBetaDoc = "")
    Report "f5: context push/pop round-trips compile state", ok, _
           "depths " & startDepth & "/" & depthAfterPush & "/" & depthAfterPop & _
           ", outerDoc=[" & outerDoc & "] innerAlpha=[" & innerAlphaDoc & "] innerBeta=[" & innerBetaDoc & _
           "] restoredAlpha=[" & restoredAlphaDoc & "] restoredBeta=[" & restoredBetaDoc & "]"
End Sub

' F5.0: the underflow guard - VlaPopContext must raise, not silently
' no-op, when called with nothing left to restore. Same On-Error-and-
' check shape AssertClaimRefusal uses elsewhere in this file for
' "this must fail." Assumes TestContextPushPop (dispatched immediately
' before this one) left the stack balanced at 0; the precondition check
' below reports that assumption's own failure honestly rather than
' misreporting the underflow guard as broken if it does not hold.
Private Sub TestContextUnderflow()
    Dim startDepth As Long
    startDepth = VlaContextDepth()
    If startDepth <> 0 Then
        Report "f5: an unbalanced VlaPopContext raises", False, _
               "test precondition failed: context depth is " & startDepth & ", expected 0 (a prior test left it unbalanced)"
        Exit Sub
    End If
    Dim d As String
    On Error Resume Next
    VlaPopContext
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f5: an unbalanced VlaPopContext raises", Len(d) > 0, "expected a raise, got: " & IIf(Len(d) > 0, d, "(no error)")
End Sub









' CO.4 - grammar semantic versioning. VLA.bas's own CO.4 banner carries
' the decision (the grammar's compatibility version IS
' VLA_RELEASE_VERSION under SD-14's triggers; no second axis); these
' pins hold the ORDERING and the REFUSAL that decision leans on.
'
' The pin that matters most is "0.9.0 is older than 0.10.0": a string
' compare gets that backwards, and it is the one wrong answer that
' would silently mis-gate a phrasebook's `requires: version:` for real
' once minor numbers reach double digits. It is pinned first, and on
' purpose, rather than left to be noticed at 0.10.0.
Private Sub TestCo4VersionSemver()
    Dim mj As Long, mn As Long, pt As Long
    Dim ok As Boolean
    Dim d As String

    ' --- parse: the shapes that must read ---
    ok = VlaVersionParse("0.5.1", mj, mn, pt)
    Report "co4: 0.5.1 parses to 0/5/1", _
           ok And mj = 0 And mn = 5 And pt = 1, _
           "got ok=" & ok & " " & mj & "/" & mn & "/" & pt
    ok = VlaVersionParse("  0.5.1  ", mj, mn, pt)
    Report "co4: surrounding whitespace is trimmed", _
           ok And mj = 0 And mn = 5 And pt = 1, _
           "got ok=" & ok & " " & mj & "/" & mn & "/" & pt
    ok = VlaVersionParse("999999999.0.0", mj, mn, pt)
    Report "co4: a 9-digit part still parses (Long headroom)", _
           ok And mj = 999999999, "got ok=" & ok & " major=" & mj

    ' --- parse: the shapes that must NOT read, each for its own reason ---
    Report "co4: empty text is not a version", _
           Not VlaVersionParse("", mj, mn, pt), "empty text parsed"
    Report "co4: two numbers is not a version", _
           Not VlaVersionParse("1.2", mj, mn, pt), "1.2 parsed"
    Report "co4: four numbers is not a version", _
           Not VlaVersionParse("1.2.3.4", mj, mn, pt), "1.2.3.4 parsed"
    Report "co4: an empty part is not a number", _
           Not VlaVersionParse("1..3", mj, mn, pt), "1..3 parsed"
    Report "co4: a trailing dot is not a version", _
           Not VlaVersionParse("1.2.", mj, mn, pt), "1.2. parsed"
    Report "co4: words are not a version", _
           Not VlaVersionParse("banana", mj, mn, pt), "banana parsed"
    ' The deliberate scope line, pinned so a future author who adds
    ' pre-release ordering has to change a test that states the reason.
    Report "co4: a -beta suffix does not parse (no ordering defined)", _
           Not VlaVersionParse("0.5.1-beta", mj, mn, pt), "0.5.1-beta parsed"
    Report "co4: a signed part is not a version", _
           Not VlaVersionParse("-1.2.3", mj, mn, pt), "-1.2.3 parsed"
    Report "co4: a 10-digit part is refused, not overflowed", _
           Not VlaVersionParse("1234567890.0.0", mj, mn, pt), "1234567890.0.0 parsed"

    ' A failed parse leaves the out-params at 0, never half-filled.
    mj = 7: mn = 7: pt = 7
    VlaVersionParse "1.2", mj, mn, pt
    Report "co4: a failed parse zeroes its out-params", _
           mj = 0 And mn = 0 And pt = 0, "got " & mj & "/" & mn & "/" & pt

    ' --- ordering ---
    Report "co4: 0.9.0 is OLDER than 0.10.0 (numeric, not string, order)", _
           VlaVersionCompare("0.9.0", "0.10.0") = -1, _
           "got " & VlaVersionCompare("0.9.0", "0.10.0") & " - a string compare would say +1 here"
    Report "co4: 0.10.0 is NEWER than 0.9.0", _
           VlaVersionCompare("0.10.0", "0.9.0") = 1, _
           "got " & VlaVersionCompare("0.10.0", "0.9.0")
    Report "co4: equal versions compare 0", _
           VlaVersionCompare("0.5.1", "0.5.1") = 0, _
           "got " & VlaVersionCompare("0.5.1", "0.5.1")
    Report "co4: MAJOR outranks MINOR and PATCH", _
           VlaVersionCompare("1.0.0", "0.99.99") = 1, _
           "got " & VlaVersionCompare("1.0.0", "0.99.99")
    Report "co4: MINOR outranks PATCH", _
           VlaVersionCompare("0.6.0", "0.5.99") = 1, _
           "got " & VlaVersionCompare("0.6.0", "0.5.99")
    Report "co4: PATCH breaks the tie", _
           VlaVersionCompare("0.5.2", "0.5.1") = 1, _
           "got " & VlaVersionCompare("0.5.2", "0.5.1")

    ' --- the refusal: malformed compares as nothing, on either side ---
    d = ""
    On Error Resume Next
    VlaVersionCompare "banana", "0.5.1"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "co4: a malformed LEFT side refuses in words", _
           InStr(d, "not a version this build can compare") > 0, _
           "expected the vla-version-malformed refusal, got: " & IIf(Len(d) > 0, d, "(no error)")

    d = ""
    On Error Resume Next
    VlaVersionCompare "0.5.1", "banana"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "co4: a malformed RIGHT side refuses in words", _
           InStr(d, "not a version this build can compare") > 0, _
           "expected the vla-version-malformed refusal, got: " & IIf(Len(d) > 0, d, "(no error)")

    ' --- VlaVersionAtLeast, against the real running VLA_RELEASE_VERSION ---
    Report "co4: this build is at least 0.0.0", _
           VlaVersionAtLeast("0.0.0"), _
           "VLA_RELEASE_VERSION=" & VLA_RELEASE_VERSION & " did not clear 0.0.0"
    Report "co4: this build is at least its own version", _
           VlaVersionAtLeast(VLA_RELEASE_VERSION), _
           "VLA_RELEASE_VERSION=" & VLA_RELEASE_VERSION & " did not clear itself"
    Report "co4: this build is NOT at least 999.0.0", _
           Not VlaVersionAtLeast("999.0.0"), _
           "VLA_RELEASE_VERSION=" & VLA_RELEASE_VERSION & " claimed to clear 999.0.0"

    ' A typo'd requires: line refuses; it does not quietly read as unmet.
    d = ""
    On Error Resume Next
    VlaVersionAtLeast "0.5"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "co4: a typo'd minimum refuses rather than reading as unmet", _
           InStr(d, "not a version this build can compare") > 0, _
           "expected the vla-version-malformed refusal, got: " & IIf(Len(d) > 0, d, "(no error)")

    ' The shipped constant itself must be readable by the very scheme
    ' that now depends on it - the pin that would fire the day someone
    ' hand-edits VLA_RELEASE_VERSION into a shape release.ps1's regex
    ' still accepts but this ordering cannot read.
    Report "co4: VLA_RELEASE_VERSION itself parses as MAJOR.MINOR.PATCH", _
           VlaVersionParse(VLA_RELEASE_VERSION, mj, mn, pt), _
           "VLA_RELEASE_VERSION=" & VLA_RELEASE_VERSION & " is not readable by CO.4's own ordering"
End Sub

' F.10 - (requires-<namespace> "<value>") in phrasebooks. The parse is
' shared; the ENFORCEMENT deliberately is not, and several of these
' pins exist to keep that split from being quietly collapsed later.
'
' The two that matter most:
'   - "version is checked before any other tag" holds the owner's own
'     unknown-namespace decision together. Refusing an unknown
'     namespace is only humane because a phrasebook that declares its
'     version gets the precise message instead of the vague one, and
'     that is purely a matter of evaluation order, which nothing else
'     would catch if it regressed.
'   - "capability is NOT checked on the host-free text path" is
'     SEC.2's own trap, pinned so it cannot be re-learned live: that
'     path is VLA_Browser.bas's, documented as never showing a dialog
'     and tracked by name in check_translate_purity.ps1.
Private Sub TestF10Requires()
    Dim v As String
    Dim d As String
    Dim got As String

    ' --- met, unmet, and the two malformed shapes ---
    EnglishResetGrammar
    v = "(requires-version ""0.0.0"")" & vbLf & _
        "(english-vla ""zzmet cell {r:text}"" (set! (range {r}) 1))"
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    d = Err.Description
    On Error GoTo 0
    Report "f10: a met version requirement loads normally", Err.Number = 0, d

    EnglishResetGrammar
    v = "(requires-version ""999.0.0"")"
    d = ""
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f10: an unmet version requirement refuses, naming both versions", _
           InStr(d, "needs Frazaro 999.0.0") > 0 And InStr(d, VLA_RELEASE_VERSION) > 0, _
           "expected the unmet-version refusal naming 999.0.0 and " & VLA_RELEASE_VERSION & ", got: " & IIf(Len(d) > 0, d, "(no error)")

    ' A typo'd version must refuse AS a typo - never read as merely
    ' unmet, which would tell an author to upgrade Frazaro to fix a
    ' spelling mistake. CO.4's VlaVersionParse is what makes this
    ' checkable with no error handler around it.
    EnglishResetGrammar
    v = "(requires-version ""banana"")"
    d = ""
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f10: a malformed version refuses as malformed, not as unmet", _
           InStr(d, "is not a version") > 0, _
           "expected the malformed-version refusal, got: " & IIf(Len(d) > 0, d, "(no error)")

    EnglishResetGrammar
    v = "(requires-version)"
    d = ""
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f10: a requirement with no value refuses", _
           InStr(d, "names no value") > 0, _
           "expected the missing-value refusal, got: " & IIf(Len(d) > 0, d, "(no error)")

    ' --- the unknown-namespace policy, and what makes it humane ---
    EnglishResetGrammar
    v = "(requires-signature ""acme"")"
    d = ""
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f10: an unknown namespace refuses rather than being ignored", _
           InStr(d, "is not a kind of requirement") > 0, _
           "expected the unknown-namespace refusal, got: " & IIf(Len(d) > 0, d, "(no error)")

    ' VERSION-FIRST ORDERING. The unknown tag is written FIRST here on
    ' purpose: file order must not decide which refusal an author
    ' sees. Without the ordering rule this reports "unknown
    ' requirement 'signature'" and the author never learns the one
    ' fact that would have told them what to do.
    EnglishResetGrammar
    v = "(requires-signature ""acme"")" & vbLf & _
        "(requires-version ""999.0.0"")"
    d = ""
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f10: version is checked before any other tag, whatever the file order", _
           InStr(d, "needs Frazaro 999.0.0") > 0, _
           "expected the version refusal to win over the unknown-namespace one, got: " & IIf(Len(d) > 0, d, "(no error)")

    ' --- the two-site split (SEC.2's trap, pinned) ---
    EnglishResetGrammar
    v = "(requires-capability ""sendmail"")" & vbLf & _
        "(english-vla ""zzcap cell {r:text}"" (set! (range {r}) 1))"
    d = ""
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f10: capability is NOT checked on the host-free text path", _
           Len(d) = 0, _
           "the host-free path enforced a consent-shaped namespace, which is SEC.2's own correction undone: " & d

    ' --- form: recognized, refused, not silently passed ---
    EnglishResetGrammar
    v = "(requires-form ""paint cell"")"
    d = ""
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f10: form is understood but refuses as not-yet-enforceable", _
           InStr(d, "not yet enforceable") > 0, _
           "expected the form-unsupported refusal, got: " & IIf(Len(d) > 0, d, "(no error)")

    ' --- the scan is lexical: comments and string literals are not
    '     declarations (VocabTextHasRawForm's own reason, same shape) ---
    EnglishResetGrammar
    v = "; (requires-version ""999.0.0"")" & vbLf & _
        "(english-vla ""zzcomment cell {r:text}"" (set! (range {r}) 1))"
    d = ""
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f10: a requirement inside a comment is not a requirement", _
           Len(d) = 0, "a commented-out declaration gated the load: " & d

    EnglishResetGrammar
    v = "(english-vla ""zzsay cell {r:text}""" & vbLf & _
        "    (set! (range {r}) ""(requires-version \""999.0.0\"")""))"
    d = ""
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f10: a requirement inside a string literal is not a requirement", _
           Len(d) = 0, "a declaration quoted inside string data gated the load: " & d

    ' --- refuses BEFORE anything registers, wherever the tag sits ---
    ' The declaration is written BELOW the rule deliberately: the
    ' pre-pass reads the whole file before dispatch begins, so
    ' position cannot change what loads. A dispatch-time arm would
    ' have registered this rule first and then refused.
    EnglishResetGrammar
    v = "(english-vla ""zzlate cell {r:text}"" (set! (range {r}) 1))" & vbLf & _
        "(requires-version ""999.0.0"")"
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    On Error GoTo 0
    got = ""
    On Error Resume Next
    Err.Clear
    got = EnglishToVla("Zzlate cell B2.")
    On Error GoTo 0
    Report "f10: an unmet requirement refuses before a single rule registers", _
           Len(got) = 0, _
           "a rule from a refused phrasebook registered anyway: " & got

    ' --- a generator cannot smuggle one in ---
    ' The pre-pass reads raw source text, so a declaration that only
    ' exists after macro expansion was never checked. Honouring it
    ' would be honouring an unchecked requirement.
    EnglishResetGrammar
    v = "(defmacro (zzgen) ""g"" (requires-version ""0.0.0""))" & vbLf & _
        "(zzgen)"
    d = ""
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabularyText v, "selftest-vocab"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "f10: a requirement produced by expansion refuses rather than counting", _
           InStr(d, "produced by a generator's expansion") > 0, _
           "expected the from-expansion refusal, got: " & IIf(Len(d) > 0, d, "(no error)")

    ' --- the shipped corpus declares nothing, and must keep loading ---
    EnglishResetGrammar
End Sub

' L2.1: transpile that cannot crash the suite - a raise reports FAIL
' under the pin's own name and returns "", so the caller skips its
' check (exactly one Report per pin either way) and every section
' after this one still runs.
Public Function TryTranspile(ByVal name As String, ByVal src As String) As String
    VLA_Provenance.VlaClosedToCells "TryTranspile"
    Dim d As String
    On Error Resume Next
    TryTranspile = VlaTranspile(src)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report name, False, "transpile error: " & d
        TryTranspile = ""
    End If
End Function

' L2.2: TryTranspile's sibling for the English half of an
' engine-generated pipeline - same contract, same reason.
Public Function TryEnglish(ByVal name As String, ByVal sentences As String) As String
    VLA_Provenance.VlaClosedToCells "TryEnglish"
    Dim d As String
    On Error Resume Next
    TryEnglish = EnglishToVla(sentences)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report name, False, "translate error: " & d
        TryEnglish = ""
    End If
End Function

Public Sub AssertVla(ByVal name As String, ByVal src As String, ParamArray frags() As Variant)
    Dim t As String, d As String
    On Error Resume Next
    t = VlaTranspile(src)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "emit: " & name, False, "transpile error: " & d
        Exit Sub
    End If
    ' VBA forbids forwarding a ParamArray to another procedure;
    ' copying it into a plain Variant first is the sanctioned move.
    Dim fr As Variant
    fr = frags
    CheckFrags "emit: " & name, t, fr
End Sub

Public Sub AssertEnglish(ByVal name As String, ByVal sentence As String, ByVal frag As String)
    Dim t As String, d As String
    On Error Resume Next
    t = EnglishToVla(sentence)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "english: " & name, False, "translate error: " & d
        Exit Sub
    End If
    Report "english: " & name, InStr(1, Norm(t), Norm(frag), vbTextCompare) > 0, _
           "missing '" & frag & "' in: " & Left$(Norm(t), 160)
End Sub

' ---------------------------------------------------------------------
'  SEC.35: the guard's rule. A formula in a cell of any open workbook
'  can call a public Function of the add-in by its name, and
'  VLA_Provenance.VlaClosedToCells, the first statement of every entry
'  that is not for a cell, refuses when Excel says a cell is calling.
'  This holds the rule itself, VlaCallerIsACell, over the type of each
'  caller Excel can name, with no cell at hand, and that the guard
'  passes whoever began this run. TestCellCallersHost, in the host
'  suite, types every closed entry into a cell.
' ---------------------------------------------------------------------
Private Sub TestCellCallerRule()
    CheckV "sec.35: a Range calling is a cell (a formula in a cell, or in an array of cells)", _
           VLA_Provenance.VlaCallerIsACell("Range"), True
    CheckV "sec.35: a text is not (a button on a sheet, named by its shape)", _
           VLA_Provenance.VlaCallerIsACell("String"), False
    CheckV "sec.35: an error value is not (a ribbon command, a key, a developer at the Immediate window)", _
           VLA_Provenance.VlaCallerIsACell("Error"), False
    CheckV "sec.35: a list is not (a command of a menu)", VLA_Provenance.VlaCallerIsACell("Variant()"), False
    CheckV "sec.35: no type at all is not", VLA_Provenance.VlaCallerIsACell(""), False
    CheckV "sec.35: the type's name is compared exactly, so another spelling is no cell's", _
           VLA_Provenance.VlaCallerIsACell("range"), False
    CheckV "sec.35: nor is a longer name that begins as it does", VLA_Provenance.VlaCallerIsACell("Ranges"), False
    CheckV "sec.35: and another object of Excel's is no cell", VLA_Provenance.VlaCallerIsACell("Worksheet"), False
    CheckV "sec.35: no cell is calling this suite, by the question the silent readers ask", _
           VLA_Provenance.VlaACellIsCalling(), False

    Dim d As String
    On Error Resume Next
    VLA_Provenance.VlaClosedToCells "TestCellCallerRule"
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report "sec.35: the guard passes this suite, which no cell began", Len(d) = 0, "refused: " & d
End Sub

' ---------------------------------------------------------------------
'  SEC.35, Found 8: the command that solves an OPTIMIZE cell reads its
'  arguments from their text and never hands Excel the text to evaluate,
'  so a function the text names never runs while no cell is calling. This
'  holds the reading, VLA_Optimize.OptimizeArgShapeOf: a text in quotes, an
'  address with or without its sheet, a name with or without a Table's
'  brackets, and everything else refused, step 9b's formula of
'  VlaCellCallerSteps among them.
' ---------------------------------------------------------------------
Private Sub TestOptimizeArgShape()
    ArgShapeIs "a text in quotes", """x + y <= 3""", 1, "", "x + y <= 3"
    ArgShapeIs "a text with a quote in it", """say """"hi""""""", 1, "", "say ""hi"""
    ArgShapeIs "a cell", "A1", 2, "", "A1"
    ArgShapeIs "a range, fixed", "$B$2:$C$9", 2, "", "$B$2:$C$9"
    ArgShapeIs "two columns", "B:C", 2, "", "B:C"
    ArgShapeIs "two rows", "3:5", 2, "", "3:5"
    ArgShapeIs "a range of another sheet", "Sheet2!A1:B4", 2, "Sheet2", "A1:B4"
    ArgShapeIs "a range of a sheet whose name needs quotes", "'My ''own'' sheet'!D4", 2, "My 'own' sheet", "D4"
    ArgShapeIs "a Table", "Table1", 3, "", "Table1"
    ArgShapeIs "a Table with its brackets", "Costs[[#Headers],[Unit Price]]", 3, "", _
               "Costs[[#Headers],[Unit Price]]"
    ArgShapeIs "a defined name", "Rules", 3, "", "Rules"
    ArgShapeIs "a name of a sheet", "Sheet1!Rules", 3, "Sheet1", "Rules"
    ArgShapeIs "a function of the add-in's, as step 9b names it", "'VLA.xlsm'!VlaCellRefusals()", 0, "", ""
    ArgShapeIs "a function that reads a file", "VlaReadFile(""C:\x.txt"")", 0, "", ""
    ArgShapeIs "a formula", "A1&A2", 0, "", ""
    ArgShapeIs "a function of Excel's", "INDIRECT(""A1"")", 0, "", ""
    ArgShapeIs "a range of another workbook", "[Book2.xlsx]Sheet1!A1", 0, "", ""
    ArgShapeIs "a range of another workbook, quoted", "'[Book2.xlsx]Sheet1'!A1", 0, "", ""
    ArgShapeIs "a number", "5", 0, "", ""
    ArgShapeIs "half an address", "A1:B", 0, "", ""
    ArgShapeIs "a Table's brackets that call", "Table1[Col](1)", 0, "", ""
    ArgShapeIs "nothing", "", 0, "", ""
End Sub

' One reading of OptimizeArgShapeOf, its kind, its sheet and its rest.
Private Sub ArgShapeIs(ByVal label As String, ByVal argText As String, ByVal wantKind As Long, _
                       ByVal wantSheet As String, ByVal wantRest As String)
    Dim gotKind As Long
    Dim gotSheet As String, gotRest As String
    VLA_Optimize.OptimizeArgShapeOf argText, gotKind, gotSheet, gotRest
    CheckV "sec.35 optimize argument: " & label, CStr(gotKind) & "|" & gotSheet & "|" & gotRest, _
           CStr(wantKind) & "|" & wantSheet & "|" & wantRest
End Sub

Public Sub CheckFrags(ByVal name As String, ByVal text As String, frags As Variant)
    Dim i As Long
    Dim nt As String
    nt = Norm(text)
    For i = LBound(frags) To UBound(frags)
        If InStr(1, nt, Norm(CStr(frags(i))), vbTextCompare) = 0 Then
            Report name, False, "missing '" & frags(i) & "' in: " & Left$(nt, 160)
            Exit Sub
        End If
    Next
    Report name, True, ""
End Sub

Public Sub CheckV(ByVal name As String, ByVal got As Variant, ByVal want As Variant)
    Report name, CStr(got) = CStr(want), "got '" & got & "', wanted '" & want & "'"
End Sub

' QUASIQUOTE: factors out TestVlaExpand's own inline "expect
' VlaExpandText to raise, check the message" pattern (its "reader
' error raises" case) - reused here often enough (every reserved-name
' and guard-rail assertion) to earn a shared helper rather than
' repeating the On Error dance at each call site.
Public Sub CheckExpandErr(ByVal name As String, ByVal source As String, ByVal wantFrag As String)
    Dim d As String
    Dim fired As Long
    On Error Resume Next
    VlaExpandText source, True, fired
    d = ""
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    Report name, InStr(1, d, wantFrag, vbTextCompare) > 0, "got: " & d
End Sub

' ---------------------------------------------------------------------
'  PROLOG.20 stage 2: the guarded assertion helpers, for the same reason
'  VLA_Tests_Query.bas has its own set.
'
'  VBA's `And` does not short-circuit, so an assertion written as one
'  expression evaluates every operand however the earlier ones answered:
'  `IsArray(a) And UBound(a) = 2 And a(2) = 3` still reads a(2) on a
'  two-element array and raises "Subscript out of range" - on exactly the
'  run where the test had something to report, killing it instead. An
'  assertion that cannot survive its own failure is not a test.
'
'  Each of these answers False for a shape it cannot read, rather than
'  raising, so a failing assertion FAILS. tools/check_test_assertion
'  _safety.ps1 holds every test module to using them.
'
'  PUBLIC, beside Report and for the identical reason: VLA_Tests_Grammar
'  .bas has no Report of its own and resolves the unqualified call to
'  this module, so this is already the suite's shared-helper home.
'  VLA_Tests_Host.bas and VLA_Tests_Query.bas each keep PRIVATE copies,
'  matching the isolation they already chose for Report itself and for
'  ReadTextFileUtf8 - a deliberate duplication, not an oversight.
' ---------------------------------------------------------------------

' A 1-D array with no elements at all - what `(quote ())` and `(array)`
' must evaluate to. Never `IsArray(a) And UBound(a) < LBound(a)`, which
' calls UBound on the very scalar IsArray just answered False about.
Public Function Arr1DIsEmpty(ByVal a As Variant) As Boolean
    If Not IsArray(a) Then Exit Function
    Arr1DIsEmpty = (UBound(a) < LBound(a))
End Function

' One element of a 1-D array, compared as TEXT - the same convention
' VLA_Tests_Query.bas's own ResultCellIs uses, so a numeric 1 and the
' text "1" are one assertion rather than two spellings of it.
'
' The index is bounds-checked against the array's OWN LBound/UBound
' rather than assumed 0-based: these arrays come from the interpreter,
' and its base is the thing under test in some of these very tests.
Public Function Arr1DItemIs(ByVal a As Variant, ByVal ix As Long, ByVal expected As String) As Boolean
    If Not IsArray(a) Then Exit Function
    If ix < LBound(a) Then Exit Function
    If ix > UBound(a) Then Exit Function
    If IsObject(a(ix)) Then Exit Function
    Arr1DItemIs = (CStr(a(ix)) = expected)
End Function

' One element as DISPLAY TEXT, for a Report's detail argument. A detail
' is evaluated on EVERY call, pass or fail, so a raw index there kills the
' run on exactly the failing case the assertion beside it was just made
' safe for. Says what went wrong rather than raising: a detail string that
' crashes destroys the run that was about to explain itself.
Public Function Arr1DText(ByVal a As Variant, ByVal ix As Long) As String
    If Not IsArray(a) Then Arr1DText = "<not an array>": Exit Function
    If ix < LBound(a) Then Arr1DText = "<below LBound>": Exit Function
    If ix > UBound(a) Then Arr1DText = "<above UBound>": Exit Function
    If IsObject(a(ix)) Then Arr1DText = "<object>": Exit Function
    Arr1DText = CStr(a(ix))
End Function

' One item of a Collection. `c.Count = 2 And CStr(c.Item(2)) = "x"` is the
' array defect in a different container: Item(2) on a one-element
' Collection raises, on precisely the run where the count was wrong.
'
' IsObject checked before CStr - an item may be a nested Collection, and
' CStr of an object raises a type mismatch of its own.
Public Function CollItemIs(ByVal c As Collection, ByVal ix As Long, ByVal expected As String) As Boolean
    If c Is Nothing Then Exit Function
    If ix < 1 Then Exit Function
    If ix > c.Count Then Exit Function
    If IsObject(c.Item(ix)) Then Exit Function
    CollItemIs = (CStr(c.Item(ix)) = expected)
End Function

Public Sub Report(ByVal name As String, ByVal ok As Boolean, ByVal detail As String)
    ' P-PRELUDE: under VlaProfileAll, the pin's lap (the work since the last
    ' pin, its arguments' among it) and then its line's printing.
    If VLA.mProfileOn Then VLA_DevRig.VlaProfilePin name
    If ok Then
        mPass = mPass + 1
        Debug.Print "  PASS  " & name
    Else
        mFail = mFail + 1
        Debug.Print "  FAIL  " & name & " - " & detail
        ' Immediate Window scrollback is finite and this suite is long
        ' enough to outrun it - the recap at the end of VlaSelfTest
        ' reprints name + detail together so a failure near the start
        ' is not lost by the time the summary line prints.
        If Not mFailedNames Is Nothing Then mFailedNames.Add name & " - " & detail
    End If
    If VLA.mProfileOn Then VLA_DevRig.VlaProfilePinShown
End Sub

' AS7.1: see this module's own top-of-file note.
Public Sub VlaSelfTestLastResult(ByRef outPass As Long, ByRef outFail As Long, ByRef outFailed As Collection)
    outPass = mPass
    outFail = mFail
    Set outFailed = mFailedNames
End Sub

Public Function Norm(ByVal s As String) As String
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Norm = Trim$(s)
End Function

' L-SHEET-HELPERS: VlaIsFrazaroSheetName, pure - the names the sheet
' helpers refuse to copy, move, rename, hide, show, clear or delete, the
' IDE's IsFrazaroSheetName copied into the runtime so the injected copy
' needs no VLA_IDE. Each shape of the IDE's rule, and names a user may
' use, pinned here without a workbook.
Private Sub TestSheetHelperNames()
    Dim own As Variant
    For Each own In Array("VLAu_Main_Data", "vlad_main_q1", "VLAn_Main_Output", "VLAs_Main_Sheets", "VLA_Log", "vlar_source", _
                          "Phrasebook", "Generated VBA", "Trace", "feedback", "Frazaro", "FRAZARO", _
                          "Frazaro (Sales)", "frazaro (x)")
        Report "sheet helpers: '" & own & "' is Frazaro's own", VLA_Runtime.VlaIsFrazaroSheetName(CStr(own)), "said it is a user's"
    Next own
    Dim theirs As Variant
    For Each theirs In Array("Data", "Output", "English", "Frazaro Data", "Frazaro ()", "My Frazaro (x)", _
                             "VLA", "vlaux", "Log", "")
        Report "sheet helpers: '" & theirs & "' is a user's sheet name", Not VLA_Runtime.VlaIsFrazaroSheetName(CStr(theirs)), "said Frazaro's"
    Next theirs
End Sub

' L-SHEET-HELPERS: the sheet macros of english.vla, expanded through the
' emitter from a raw row, so the VBA each sentence will compile to is
' pinned before G-TABS writes the sentences: the helper each calls, its
' arguments in order, "" where a bare copy has no name. delete-sheet's
' body is the guarded VlaDeleteSheet now; sheet-name is a dot-form with no
' helper. G-TABS slice 1: sheet-count is the runtime's VlaSheetCount, where
' it was Excel's own count; and with the phrasebook loaded, each sentence
' that gives a sheet a name is translated by its own rule and Undo's scan
' is held over the sentence and that translation, which carries every
' macro of the vocabulary (CheckSheetSentenceScan). SEC.24: open-workbook
' is the runtime's VlaOpenWorkbook, where it was Excel's own open.
' G-PARAPHRASE: activate-sheet asks the runtime's VlaCheckSheetPresent
' for its sheet first, and then goes to it as it always did.
Private Sub TestSheetMacros()
    EnglishResetGrammar
    Dim loadErr As String
    On Error Resume Next
    Err.Clear
    EnglishLoadVocabulary FindDevFile("english.vla")
    If Err.Number <> 0 Then loadErr = Err.Description
    On Error GoTo 0
    Report "sheet macros: english.vla loads", Len(loadErr) = 0, loadErr
    If Len(loadErr) = 0 Then
        CheckSheetMacro "add-sheet-at", "(add-sheet-at ""Report"" ""after"" ""Data"")", "Call vlaaddsheetat(""Report"", ""after"", ""Data"")"
        CheckSheetMacro "copy-sheet, bare: Excel names the copy", "(copy-sheet ""Data"" ""last"" """")", "Call vlacopysheet(""Data"", ""last"", """", """")"
        CheckSheetMacro "copy-sheet-named", "(copy-sheet-named ""Data"" ""Archive"" ""before"" ""Data"")", "Call vlacopysheet(""Data"", ""before"", ""Data"", ""Archive"")"
        CheckSheetMacro "move-sheet", "(move-sheet ""Data"" ""after"" ""Report"")", "Call vlamovesheet(""Data"", ""after"", ""Report"")"
        CheckSheetMacro "rename-sheet", "(rename-sheet ""Data"" ""Archive"")", "Call vlarenamesheet(""Data"", ""Archive"")"
        CheckSheetMacro "hide-sheet", "(hide-sheet ""Scratch"")", "Call vlahidesheet(""Scratch"")"
        CheckSheetMacro "show-sheet", "(show-sheet ""Scratch"")", "Call vlashowsheet(""Scratch"")"
        CheckSheetMacro "clear-sheet", "(clear-sheet ""Scratch"")", "Call vlaclearsheet(""Scratch"")"
        CheckSheetMacro "delete-sheet, guarded now", "(delete-sheet ""Old"")", "Call vladeletesheet(""Old"")"
        CheckSheetMacro "sheet-exists", "(debug-print (sheet-exists ""Data""))", "Debug.Print vlasheetexists(""Data"")"
        CheckSheetMacro "sheet-count, the sheets a sentence may act on", "(debug-print (sheet-count))", "Debug.Print vlasheetcount()"
        CheckSheetMacro "sheet-name", "(debug-print (sheet-name))", "Debug.Print activesheet.name"
        CheckSheetMacro "open-workbook, the runtime's guarded open", "(open-workbook ""book.xlsx"")", "Call vlaopenworkbook(""book.xlsx"")"
        CheckSheetMacro "activate-sheet asks for its sheet first", "(activate-sheet ""Data"")", "Call vlachecksheetpresent(""Data"")"
        CheckSheetMacro "activate-sheet, the act as it was", "(activate-sheet ""Data"")", "Call worksheets(""Data"").activate"
        ' G-PARAPHRASE, the fold-in: the three sentences that write to a
        ' sheet named ask for it first too, each act the line it was.
        CheckSheetMacro "put-into-cell-of-sheet asks for its sheet first", "(put-into-cell-of-sheet 5 ""b2"" ""Ledger"")", "Call vlachecksheetpresent(""Ledger"")"
        CheckSheetMacro "put-into-cell-of-sheet, the act as it was", "(put-into-cell-of-sheet 5 ""b2"" ""Ledger"")", "worksheets(""Ledger"").range(""b2"") = 5"
        CheckSheetMacro "copy-range-to-sheet asks for its sheet first", "(copy-range-to-sheet (range ""a1:d10"") ""Archive"" ""a1:d10"")", "Call vlachecksheetpresent(""Archive"")"
        CheckSheetMacro "copy-range-to-sheet, the act as it was", "(copy-range-to-sheet (range ""a1:d10"") ""Archive"" ""a1:d10"")", "Call range(""a1:d10"").copy(destination:=worksheets(""Archive"").range(""a1:d10""))"
        CheckSheetMacro "set-tab-color asks for its sheet first", "(set-tab-color ""Totals"" 255)", "Call vlachecksheetpresent(""Totals"")"
        CheckSheetMacro "set-tab-color, the act as it was", "(set-tab-color ""Totals"" 255)", "worksheets(""Totals"").tab.color = 255"
        CheckSheetSentenceScan "Rename sheet Jan to January.", "jan,january"
        CheckSheetSentenceScan "Rename sheet ""Jan"" to ""January 2026"".", "Jan,January 2026"
        CheckSheetSentenceScan "Copy sheet Jan and call it Feb.", "jan,feb"
        CheckSheetSentenceScan "Copy sheet Jan.", "jan"
        CheckSheetSentenceScan "Add sheet called Notes after sheet Jan.", "notes,jan"
        CheckSheetSentenceScan "Move sheet Jan before sheet Feb.", "jan,feb"
        CheckSheetSentenceScan "Clear everything from sheet Scratch.", "scratch"
        CheckSheetSentenceScan "Set n to the number of sheets.", ""
        CheckSheetRowScan "Work on sheet Jan.", "jan"
        CheckSheetRowScan "Go to sheet Data.", "data"
        ' G-PARAPHRASE: the same sheets from every wording. A sentence that
        ' says tab or worksheet is read by its rows alone, the scan of the
        ' sentences knowing a sheet by the word sheet; four of those rows
        ' Undo's scan did not read before, and they keep Frazaro's own out.
        CheckSheetRowScan "Work on Jan.", "jan"
        CheckSheetRowScan "Switch to tab Jan.", "jan"
        CheckSheetRowScan "Go to worksheet Data.", "data"
        CheckSheetSentenceScan "Rename tab Jan to January.", "jan,january"
        CheckSheetSentenceScan "Delete worksheet Old.", "old"
        CheckSheetSentenceScan "Put 5 into B2 of tab Data.", "data"
        CheckSheetSentenceScan "Copy A1:D10 to worksheet Archive.", "archive"
        CheckSheetSentenceScan "Set tab-color of tab Data to ""red"".", "data"
        CheckSheetSentenceScan "Protect worksheet Data with password ""abc"".", "data"
        CheckSheetSentenceScan "Set tab-color of tab Frazaro to ""red"".", ""
        CheckSheetSentenceScan "Protect tab ""Frazaro (Payroll)"" with password ""abc"".", ""
        CheckSheetSentenceScan "Set remote to B2 of tab Data.", ""
        CheckSheetContextOf "Work on Sheet1.", "1 work on sheet1|1 go to sheet1"
        CheckSheetContextOf "Work on sheet Sheet1.", "1 work on sheet1|1 go to sheet1"
        CheckSheetContextOf "Switch to tab ""Q1 Data"".", "1 work on Q1 Data|1 go to Q1 Data"
        CheckSheetContextOf "Go to Data.", "1 go to data"
        CheckSheetContextOf "Put 5 into B2.", ""
        CheckSheetContextOf "Put 5 into B2." & vbCrLf & "Switch to worksheet Results.", "2 work on results|2 go to results"
        CheckWorkspaceOf "Work on Sheet1." & vbCrLf & "Put 23 into cell A1.", "sheet1"
        CheckWorkspaceOf "Go to Data." & vbCrLf & "Switch to tab Results." & vbCrLf & "Work on Later.", "results"
        CheckWorkspaceOf "Go to Data." & vbCrLf & "Put 5 into B2.", ""
        CheckOwnSheetSentence "Delete tab Frazaro.", OwnSheetAct("frazaro", "delete")
        CheckOwnSheetSentence "Work on ""Frazaro (New)"".", OwnSheetAct("Frazaro (New)", "work on")
        CheckOwnSheetSentence "Switch to worksheet ""Frazaro (New)"".", OwnSheetAct("Frazaro (New)", "work on")
        CheckOwnSheetSentence "Put 5 into B2 of tab Frazaro.", OwnSheetAct("frazaro", "write to")
        CheckOwnSheetSentence "Hide sheet Frazaro.", OwnSheetAct("frazaro", "hide")
        CheckOwnSheetSentence "Show sheet ""Frazaro (Payroll)"".", OwnSheetAct("Frazaro (Payroll)", "show")
        CheckOwnSheetSentence "Rename sheet Frazaro to January.", OwnSheetAct("frazaro", "rename")
        CheckOwnSheetSentence "Rename sheet Jan to ""Frazaro (Jan)"".", OwnSheetName("Frazaro (Jan)")
        CheckOwnSheetSentence "Copy sheet Frazaro.", OwnSheetAct("frazaro", "copy")
        CheckOwnSheetSentence "Copy sheet Jan and call it Trace.", OwnSheetName("trace")
        CheckOwnSheetSentence "Move sheet Frazaro after sheet Jan.", OwnSheetAct("frazaro", "move")
        CheckOwnSheetSentence "Move sheet Jan after sheet Frazaro.", ""
        CheckOwnSheetSentence "Clear everything from sheet VLA_Log.", OwnSheetAct("vla_log", "clear")
        CheckOwnSheetSentence "Delete sheet Frazaro.", OwnSheetAct("frazaro", "delete")
        CheckOwnSheetSentence "Add sheet called ""Frazaro (Payroll)"".", OwnSheetName("Frazaro (Payroll)")
        CheckOwnSheetSentence "Add sheet called Notes after sheet Frazaro.", ""
        CheckOwnSheetSentence "Work on sheet ""Frazaro (New)"".", OwnSheetAct("Frazaro (New)", "work on")
        CheckOwnSheetSentence "Put 5 into cell B2 of sheet Frazaro.", OwnSheetAct("frazaro", "write to")
        CheckOwnSheetSentence "Copy range A1:D10 to sheet Frazaro.", OwnSheetAct("frazaro", "write to")
        CheckOwnSheetSentence "Unprotect sheet Frazaro with password ""abc"".", OwnSheetAct("frazaro", "unprotect")
        CheckOwnSheetSentence "Set remote to cell B2 of sheet Frazaro.", ""
        CheckOwnSheetSentence "Put ""Hide sheet Frazaro."" into cell A1.", ""
        CheckOwnSheetSentence "Hide sheet Jan.", ""
    End If
    EnglishResetGrammar
End Sub

' G-TABS slice 1: one sentence translated by the loaded phrasebook
' (EnglishToVla, the vocabulary's macros appended, as a Run's Check hands
' it over), and Undo's scan of the sentence with that translation: the
' targets, in order. The vocabulary's macro definitions add none.
Private Sub CheckSheetSentenceScan(ByVal sentence As String, ByVal expected As String)
    Dim vla As String
    vla = TryEnglish("sheet sentences: " & sentence, sentence)
    If Len(vla) = 0 Then Exit Sub
    CheckV "sheet sentences: Undo's scan of '" & sentence & "' with its translation", VlaIdeScanTargets(sentence, vla), expected
End Sub

' U.35: one sentence translated by the loaded phrasebook, and Undo's scan
' of that translation with the sentence left unread, which is how it reads
' a sentence in a language whose word for a sheet it does not know.
Private Sub CheckSheetRowScan(ByVal sentence As String, ByVal expected As String)
    Dim vla As String
    vla = TryEnglish("sheet sentences: " & sentence, sentence)
    If Len(vla) = 0 Then Exit Sub
    CheckV "sheet sentences: Undo's scan of the translation of '" & sentence & "', the sentence unread", VlaIdeScanTargets("", vla), expected
End Sub

' G-PARAPHRASE: a program translated by the loaded phrasebook, and the
' sheets it works on or goes to as a Run's workspace and S4.3's gate read
' them from that translation (SheetContextSaid's one line).
Private Sub CheckSheetContextOf(ByVal program As String, ByVal expected As String)
    Dim vla As String
    vla = TryEnglish("sheet context: " & program, program)
    If Len(vla) = 0 Then Exit Sub
    CheckV "sheet sentences: the sheets '" & Replace(program, vbCrLf, " / ") & "' works on or goes to", _
           SheetContextSaid(VlaIdeSheetContext(vla)), expected
End Sub

' G-PARAPHRASE: a program translated by the loaded phrasebook, and the
' sheet a Run of it takes for its workspace, "" for the Output sheet.
Private Sub CheckWorkspaceOf(ByVal program As String, ByVal expected As String)
    Dim vla As String
    vla = TryEnglish("sheet workspace: " & program, program)
    If Len(vla) = 0 Then Exit Sub
    CheckV "sheet sentences: the workspace of '" & Replace(program, vbCrLf, " / ") & "'", VlaIdeDeclaredSheet(vla), expected
End Sub

' U.34: one sentence translated by the loaded phrasebook, the second line
' of a program, and what Validate says of it, "" when it lets it through;
' a line other than that one is said too.
Private Sub CheckOwnSheetSentence(ByVal sentence As String, ByVal expected As String)
    Dim vla As String
    vla = TryEnglish("own sheets: " & sentence, "Show sheet Dec." & vbCrLf & sentence)
    If Len(vla) = 0 Then Exit Sub
    Dim ln As Long
    Dim why As String
    why = VlaIdeSheetRefusal(vla, "Frazaro", ln)
    If Len(why) > 0 And ln <> 2 Then why = "line " & ln & ": " & why
    CheckV "own sheets: Validate on '" & sentence & "'", why, expected
End Sub

' One raw row, translated as a program row is (EnglishToVla, the carried
' macros appended) and compiled (VlaTranspile); the fragment is looked for
' in the VBA whole.
Private Sub CheckSheetMacro(ByVal name As String, ByVal rawRow As String, ByVal fragment As String)
    Dim vla As String
    vla = TryEnglish("sheet macros: " & name, rawRow)
    If Len(vla) = 0 Then Exit Sub
    Dim vba As String, d As String
    On Error Resume Next
    vba = VlaTranspile(vla)
    If Err.Number <> 0 Then d = Err.Description
    On Error GoTo 0
    If Len(d) > 0 Then
        Report "sheet macros: " & name, False, "transpile error: " & d
        Exit Sub
    End If
    Report "sheet macros: " & name & " compiles to " & fragment, InStr(1, vba, fragment, vbBinaryCompare) > 0, _
           "no such line in the VBA; it begins: " & Left$(vba, 300)
End Sub
