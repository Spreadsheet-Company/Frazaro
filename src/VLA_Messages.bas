Attribute VB_Name = "VLA_Messages"
Option Explicit
Option Private Module
Public Const VLA_MESSAGES_VERSION As String = "LE.12"
' LE.12 (found at slice 2): english-vocab-negating-word - a phrasebook's
' (negating-word ...) declaration that names no one word.
' AXM.11 (step 2): six under VLA-IDE, what the ribbon's "What changed?"
' says when it makes no list. ide-diff-needs-two-workbooks - fewer than
' two workbooks are open that it can compare; ide-diff-same-workbook -
' one workbook named as both versions; ide-diff-no-such-workbook - what
' was typed is no number of the list; ide-diff-not-compared - the reader
' stopped, in the reader's own words; ide-diff-list-not-written - Excel
' refused a write of the list; ide-diff-list-held-a-formula - a cell of
' the list held a formula, which the list is written never to hold.
' AXM.14 (slice 2): english-control-tolerance says the one way a control
' allows a difference, "be within 5 of" and "be within 5% of", which are
' read now, and names the word it met, {word}: "within" out of its place,
' or roughly, approximately, about or around, which allow a difference
' and name no number. It said a control could not allow a difference yet.
' VLA.23: a binder's name written as the word of a bind-expand's binding, one
' under VLA. vla-bind-expand-word-a-name - the binding form, the word, the
' binding and what binds the word, a parameter, a rest parameter, a loop's
' name or a let-expand's, with the two ways out, another name or the bindings
' computed. VLA.24's word? adds none: its count is vla-expand-arity's.
' IN.16: interp-dynamic-member-refused is said to the person whose step it
' stops: what the step asked Excel for, and that the Interpreter runs a
' fixed list of Excel's features and nothing outside it. It named the
' module and the three procedures a developer adds a member to. At the
' owner's ruling of the item's pass it ends on the way on: Compile and
' Run, which writes the program into the workbook as code and is not held
' to the list.
' VLA.22: a refusal a source raises, three under VLA. vla-refuse-expand - the
' words (refuse-expand piece ...) was given, whole and nothing more, since
' the sentence is the source's own; vla-refuse-expand-arity - the primitive
' with no piece; vla-refuse-expand-empty - pieces that come to the empty
' text, since Err.Raise puts a sentence of VBA's in an empty description's
' place.
' VLA.21: bind-expand binds the words its form names, three of VLA.10's
' reworded and none more. vla-bind-expand-shape - a list of bindings, each a
' word and the one cell it stands for; vla-bind-expand-word - a word the
' form may not bind, with what it already is, a slot the more; and
' vla-bind-expand-not-a-cell - the word named where self was written, its
' text for self as it was.
'
' AXM.2 (slice 2), a control's row: two entries under VLA-IDE, each said
' beside a row and never raised to stop anything. ide-control-not-run -
' what Check writes on a control it has read and no Run has checked;
' ide-control-no-sheet - a control of a program of controls alone that
' reads cells of no named sheet with no Go to sheet above it.
' AXM.2, the act seam and the control's first arm: ten refusals under
' VLA-English. english-act-question - a sentence that ends with a question
' mark, an act not read yet; english-act-topic - a row that ends with a
' colon and opens no block; and a control's eight: english-control-shape -
' what was expected in it and what stood there; -not-alone - a control in a
' block, in an action or after an opener's comma; -joined - and or or in
' one; -quantified - a subject of many cells; -tolerance - within out of
' its place, or a word that allows a difference and names no number
' (AXM.14, slice 2: "be within 5 of" and "be within 5% of" are read);
' -of-sheet - a cell said with of sheet; -quoted-sheet - a cell on a sheet
' named in quotes, which a value reads as a text; -negation - a not that no
' condition says. Each shows the sentence and says what it can be instead.
'
' SEC.35: one refusal, sec35-closed-to-cells, raised by
' VLA_Provenance.VlaClosedToCells when a formula in a cell names an entry
' of the add-in that is not a worksheet function. Excel shows #VALUE! in
' the cell and discards the words, so they are read by the suite and by
' whoever reads this catalogue. The two readers of the last refusal
' raised, VlaLastRaisedMsgId and VlaLastRaisedMsgText, answer a cell with
' nothing (VLA_Provenance.VlaACellIsCalling): a refusal's words can quote
' what a person typed. They leave quietly where the other entries refuse,
' because code a worksheet function runs reads them (PROLOG's recorder),
' and a refusal there would be raised inside that function. The module
' says Option Private Module.
' U.34: Validate's refusal of a row aimed at one of Frazaro's own sheets,
' two under VLA-IDE: ide-sheet-is-frazaros - the row would hide, rename,
' write to ... such a sheet, the sheet and the act named - and
' ide-sheet-name-is-frazaros - it would give a sheet a name Frazaro keeps
' for its own. Word for word the runtime's rt-sheet-is-frazaros and
' rt-sheet-name-is-frazaros, which a Run would stop with (the two suites
' hold each pair alike).
'
' KERNEL.55: a legacy array formula's block in an engine, one refusal under
' VLA-Grid: grid-write-block - a write changing part of a block, its anchor's
' formula written again with the word array or the whole block written aside,
' as Excel refuses to change part of an array; the block and its anchor named.
'
' VLA.11, its third slice, the formula: two refusals under VLA:
' vla-formula-word-free - a word formula-expand would write as one of Excel's
' names, on a sheet or not, that no lambda or let around it binds, outside a
' quote and a ref and never a head, the word, the formula's text and the ref
' that writes it shown; and vla-formula-name-taken - a lambda's parameter or a
' let's name spelled as a define's word, a parameter's or self, where the walk
' meets the lambda or the let inside a formula, before it replaces a word.
'
' VLA.11, its second slice, the heads: three refusals under VLA:
' vla-name-at-a-head - a parameter, a rest, a loop's name or a let-expand's
' name standing at a list's head where it binds, which substitution never
' replaces, the word and the list shown, the fix named;
' vla-call-expand-shape - call-expand with no callee; and
' vla-call-expand-not-a-word - a callee whose value is a text, a number or a
' list.
'
' VLA.11: hygiene by design, its first slice, four refusals under VLA:
' vla-defmacro-twice - a macro defined a second time in a compile, the first
' one's line named; vla-parameter-given-twice - a door giving one parameter
' two values; vla-parameter-kind - a door's value of another kind than the
' source's, a number, a text, a word or a list; vla-parameter-undeclared - a
' door's value no parameter of the source took. And the seven of a define
' name their form, define or parameter, by a slot of their own, {head}, a
' define's text as it was.
'
' VLA.8: functions at expand time and let-expand, fifteen refusals under VLA.
' Eight of a function's definition, each naming it: vla-defexpand-shape - the
' form (defexpand (name parameter ...) form); vla-defexpand-name-reference,
' vla-defexpand-name-reserved and vla-defexpand-name-taken - its name a word
' of the source's own, by a define's rules, neither a macro's nor a function's
' already; vla-defexpand-piece - no named piece; vla-defexpand-rest - one rest,
' the last; vla-defexpand-param-twice; vla-defexpand-body - one form. One of a
' macro's: vla-defmacro-name-taken - a function's name. Four of a call:
' vla-function-arity and vla-function-arity-min; vla-function-fuel - past the
' calls one working-out may make; vla-function-depth - past the calls it may
' nest. Two of let-expand: vla-let-expand-shape, and vla-let-expand-value-forms
' - one form where its value is read. A let-expand's names are refused as a
' loop's are, by vla-each-name-reserved and vla-each-name-bound.
'
' KERNEL.55: a dynamic formula an engine cannot bound, one refusal under
' VLA-Calc: calc-spill-unbounded - a dynamic-array formula whose text bounds
' no size for its answer, refused at an engine's load and at a write, since
' an engine fixes the cells a spill may fill when it plans.
'
' KERNEL.29: a function of cells, two refusals under VLA-Grid:
' grid-function-sheet - a function row naming a sheet the grid does not
' hold; grid-name-taken - a name row naming a function of cells, or a
' function row naming a name, which a formula calls alike.
'
' VLA.18: a raw string, #"..."#, two refusals of the reader under VLA:
' vla-raw-string-unclosed - a raw string that never closes, at the line its
' opener stands on, saying the close it lacks; vla-hash-word - a word that
' begins with #, which the reader keeps for the raw string's opener.
'
' VLA.17: funcall in the formula syntax, one refusal under VLA:
' vla-formula-not-called-in-place - a funcall of what IFERROR answers, which
' Excel removes from a workbook (KERNEL.29's third save), telling the author
' to bind it with let and call the name.
'
' KERNEL.58: a conditional format and a merged range, two refusals under VLA-Grid.
' grid-rule-cells - a rule's range past the cells one grid's rules answer for;
' grid-merge-overlap - a merged range over one already merged.
'
' KERNEL.70: a row's word for a dynamic formula, one refusal under VLA-Grid.
' grid-dynamic-range - the word over a range, a dynamic formula being written
' one cell at a time here.
'
' VLA.10: the fill's own place as a word, seven refusals under VLA.
' vla-self-free - the word self nothing reads, free, or in a branch the walk
' does not expand; vla-self-in-a-primitive - a primitive that reads a word's
' text over it; vla-bind-expand-shape - one binding and at least one form;
' vla-bind-expand-word - every word but self; vla-bind-expand-not-a-cell - a
' range, a whole column or a whole row where one cell goes;
' vla-offset-expand-arity - three arguments or five; and vla-offset-expand-size -
' a height or a width under 1. And vla-formula-expand-nested says where a verb
' that stands inside an expression goes, its id as it was.
'
' VLA.9: named pieces with defaults, eleven refusals under VLA. Six of the
' definition, each naming the macro: vla-defmacro-piece-shape - a declaration
' is (word) or (word default); vla-defmacro-param-after-piece - the positional
' parameters come first; vla-defmacro-piece-with-rest - an argument after the
' positional ones would be either; vla-defmacro-param-twice - a word declared
' twice, positional, piece or rest; vla-defmacro-piece-reserved - a piece
' spelled as an expand-time name; and vla-defmacro-piece-default-unbound - a
' default naming its own word or a later piece's. Five of the call, each
' naming the macro as the call writes it and ending in the call's line, or
' nothing for a call a macro made: vla-macro-piece-unknown - an argument
' after the positional ones that is no piece, naming the pieces it takes;
' vla-macro-piece-arity - a piece holds one form; vla-macro-piece-twice;
' vla-macro-piece-missing - a piece without a default left out; and
' vla-macro-piece-for-param - a positional argument written as a piece.
'
' VLA.15: a name where an address stands, one refusal under VLA,
' vla-reference-whole-line - a whole column or row where a form needs a
' cell or the other axis: first-cell-expand's, since a whole column or row
' is no fill's range, and a mark a whole column or row has no place for,
' (absolute-row A:A) and (absolute-column 3:3), named with what the form
' takes. And vla-reference-expected gains its want slot, what the reading
' asks for: one reference on a sheet for last and the walk's three forms,
' as before, and a cell, a range, a column or a row for the three marks.
'
' VLA.6: a name at expand time and a reference's twin, ten refusals under
' VLA. Seven of define, each naming the word the author wrote:
' vla-define-shape - (define name form), a name and one form;
' vla-define-name-reference - a word the reference scanner reads as a
' reference, or one in R1C1 notation; vla-define-name-reserved - a word
' the language already has, a number, a truth value, a keyword, a form of
' the head table, an expand-time name or a form of the formula syntax's
' own; vla-define-name-taken - a macro's name, or a word defined already;
' vla-define-not-a-statement - a define inside another form or a formula;
' vla-define-used-in-its-form - a word used in the form of the source that
' defines it, where it is not yet bound; and vla-define-cycle - words that
' stand for one another in a ring. Two of the reading of one reference on a
' sheet that last, sheet-expand and range-expand share:
' vla-reference-no-sheet and vla-reference-expected. And last's own,
' vla-formula-last-twin, a twin's twin.
'
' VLA.5: the loop at expand time and assoc-expand, six refusals under VLA,
' each naming its form: vla-each-shape - a loop's binding as its shape
' asks, (name list) or (index name list start), then at least one form;
' vla-each-name-reserved and vla-each-name-bound - a name a loop binds that
' is an expand-time name, or one the template already binds;
' vla-each-list-a-call - a list written as a macro's call, which is never
' expanded where a list is walked; vla-expand-expected-list - an atom where
' a list belongs, a loop's list or assoc-expand's entries; and
' vla-assoc-expand-entry - an entry that is no list with a head.
'
' VLA.16: a list of names where a loop's name stands, one refusal under VLA:
' vla-each-entry-shape - an element the names read that is no list of as
' many parts as there are names, shown with the names and what it is.
'
' KERNEL.49: view-projection-unknown names the fifth projection, fills,
' the rows of a window with each fill's formula once over each of its
' rectangles, what a save prints and the loader reads as the fills.
'
' KERNEL.50: grid-format-property under VLA-Grid - a format row's font,
' alignment or border group holding what a format does not take (a
' word, a size, a color, a second weight, an edge twice), named with what
' the group takes; and grid-cell-unwritten - a style or sentence row
' naming a cell that no row before it wrote, the cell named, since a
' style row may now name a range. Raised by the language's loader alone;
' no VBA site raises them, the add-in's formats being Excel's own.
'
' KERNEL.47: grid-format-code under VLA-Grid - a format row's number format
' may be a code of Excel's in quotes, such as "0.00", and a code holding
' what this version does not draw (a color, a date's letter, an exponent,
' a fraction, a width or a fill) is refused naming it and what draws
' instead. Raised by the language's loader alone; no VBA site raises it,
' the add-in's formats being Excel's own.
'
' VLA.4: the formula syntax's thirteen refusals under VLA, worded for a
' formula rather than for deflambda, whose eight keep their words:
' vla-formula-atom-unspelled and vla-formula-numeral-unspelled - an atom
' a formula cannot spell (tax-rate, &HFF); vla-formula-head-not-a-function
' and vla-formula-head-refused - a head no function has, and a head the
' head table declares no formula's; vla-formula-arity,
' vla-formula-unsupported, vla-formula-lambda-params,
' vla-formula-ref-invalid and vla-formula-text-too-long; the expander's
' vla-formula-expand-arity and vla-formula-expand-nested; and the reader's
' vla-formula-read-malformed and vla-formula-read-unsupported, a text that
' is no formula and one Excel reads that the syntax does not yet, raised
' by no VBA site.
'
' KERNEL.42: view-projection-unknown names the fourth projection, changes,
' the values' rows of the cells the last frame changed.
'
' KERNEL.37: view-projection-unknown names the third projection, values,
' the rows of a window without the formulas' texts, beside grid and plane.
'
' VLA.3: the expand-time object model, eight refusals under VLA.
' vla-arith-expand-not-whole and vla-arith-expand-divide-by-zero - the
' integer quotient and remainder take whole numbers and no zero divisor;
' vla-expand-arity and vla-expand-arg-is-list - the new primitives' shape,
' each naming the primitive; vla-concat-expand-arity - &expand with
' nothing to join; vla-address-expand-row and vla-address-expand-column -
' a row or a column outside Excel's bounds; vla-address-expand-not-address
' - a text that is not an address such as B3.
'
' VLA.1: text a stranger wrote is refused by name, never a crash.
' vla-form-too-deep under VLA - lists nested more than 64 deep, refused by
' the reader (VLA.bas's ParseForm and vla-lang's) and by the expander's
' walk (ExpandMacros), where both implementations used to recurse until
' the stack gave out. vla-macro-expansion-too-large under VLA - one macro
' application wrote more than 1,000,000 forms; raised by vla-lang alone,
' which copies a macro's arguments into its template, so that a macro that
' doubles its argument ran its memory out. This module's Substitute shares
' an argument by reference, builds no copies, and meets the 5000 chain
' limit instead. calc-formula-too-deep and calc-formula-too-long
' under VLA-Calc - a formula nested more than 64 levels deep, or longer
' than 8,192 characters, Excel's own two limits; raised by no VBA site,
' since Excel computes the add-in's formulas itself.
'
' U.32: ide-undo-roster-unreadable under VLA-IDE - the Run's roster (the
' record of every sheet's name, visibility and the active sheet that Undo
' Last Run puts back) could not be read; said as a line of the Undo dialog
' and of a stopped Run's message, the copies still put back.
'
' KERNEL.23: the machine's refusals name what they refuse and leave the
' line to the answer's own field, where an engine's host reads it:
' grid-row-unknown, grid-row-malformed, grid-cell-written-twice,
' grid-sheet-name-invalid, grid-sheet-unknown, grid-write-last,
' grid-write-derived and grid-too-many-cells no longer open with the
' line, so a write of one row never reads Line 1; grid-write-last names
' the cell to write, not only its sheet; and calc-function-not-computed
' drops a sentence true only of frazaro calc, which never raises it.
' Raised by no VBA site, as before.
'
' KERNEL.22: the machine's refusals. A new family, grid, under the source
' VLA-Grid: grid-handle-unknown, grid-handle-limit, grid-row-unknown,
' grid-row-malformed, grid-cell-written-twice, grid-sheet-name-invalid,
' grid-sheet-unknown, grid-write-last, grid-write-during-step,
' grid-write-derived and grid-too-many-cells; view-projection-unknown and
' view-window-too-large under VLA-View; calc-construct-not-read under
' VLA-Calc; and view-sheet-unknown and view-window-not-a-range reworded so
' that they are true at every door, an engine's view as well as frazaro
' view. The language's machine (vla-lang, machine) keeps a grid under a
' handle for an engine, and loads, writes, steps and views it. Raised by
' no VBA site: the add-in's grid is Excel's.
'
' KERNEL.7: calc-cycle and calc-function-not-computed under the source
' VLA-Calc, recalculation's refusals: the language's evaluator (vla-lang,
' calc) computes a grid's formulas in dependency order, and an engine's
' load of a cartridge refuses a cycle naming the cells that close it, and
' a function this version does not compute naming it and its cell. Raised
' by no VBA site: Excel computes the add-in's formulas itself, and the
' core's frazaro calc over a saved workbook never refuses, each cell
' saying what it can (not computed here, the function named).
'
' KERNEL.2: distro-manifest-missing and distro-manifest-invalid under the
' source VLA-Distro, the distro folder's refusals, raised by the add-in
' builder (VLA_Build.bas reads distros\<edition>\distro.vla for the
' edition's phrasebook chain) and by the core's frazaro prove <folder>;
' the same ids in the same situations, the fifth oracle's rule.
'
' KERNEL.4: view-sheet-unknown and view-window-not-a-range under the source
' VLA-View, the view record's refusals, raised by the core's frazaro view
' (and a page through frazaro_view) and by no VBA site, as the writer's
' and the reader's are: the add-in shows the sheet itself.
'
' SEC.15: build-formula-egress under VLA-Build, the writer's refusal of a
' formula that reaches outside the workbook on its own, raised by the
' core's frazaro build (and the web page through it) and by no VBA site;
' the add-in's two backends refuse the same text with the runtime's own
' rt-formula-egress (VLA_Runtime.bas), which is not exported.
'
' PORT.8 (slice 8a): reflect-not-a-workbook, reflect-xml-refused and
' reflect-unsupported under the source VLA-Reflect, the reader's refusals,
' raised by the core's frazaro reflect and by no VBA site, as the writer's
' are (the VBA reads a workbook through Excel's object model and never
' opens the file).
'
' PORT.7 (slice 7a): build-output-exists and build-workbook-too-large, the
' writer's refusals, raised by the core's frazaro build and by no VBA
' site: the catalogue is one and the VBA is its source, so they are
' registered here and exported with the rest (tools/export_messages.ps1).
'
' LX.14: a function phrase's refusals - the directive's arity, a phrase's
' shape, a word read after a value, two phrases with the same words, a
' word a keyword alias rewrites, a template that loses a word - and
' english-phrase-incomplete, a phrase that stops partway in a sentence.
' english-function-word-not-one-word is retired.
'
' U.30: english-engine-call-name, beside the other name refusals - a name
' the code Frazaro writes calls by name (VBA's functions, Excel's objects,
' what a built-in function word compiles to), where any name is made.
'
' LX.13: english-cell-shaped-name, beside the other name refusals - a
' word shaped like a cell where a name is made or a value is read. One
' entry for both, since the fix is the same either way.
'
' IN.17: interp-builtin-arity, beside the other interpreter arity entries
' - a bounded built-in called with an argument count its VBA function
' does not take. One entry for all fourteen, since the refusal is the
' same shape for each and only the counts differ.
'
' METAPROOF.1: RaiseMsg remembers the last refusal it raised - its id and
' its finished text - and VlaLastRaisedMsgId/VlaLastRaisedMsgText hand them
' back. A proof can now pin WHICH refusal fired, by its stable id, where it
' could only pin an English fragment of the words (which a reworded message
' breaks) or, in five DATALOG pins, merely that SOME error was raised - a
' raw VBA crash passed those. Nothing about a raise changes: the same
' number, source and text, in the same order; the text is built first and
' remembered, then raised. A raise that fails before it has words to say -
' an unknown id, a slot left unfilled - remembers nothing, so the latch
' never names a refusal the user did not see. The id and the text are kept
' TOGETHER on purpose: a caller checks that the error it caught carries the
' remembered text, so an id left over from an earlier, caught refusal
' cannot be mistaken for the one that reached the user. Module-level, like
' VLA_Runtime's own capture flag, and for the same reason: it is read back
' immediately, by the caller that just watched the raise.
'
' OPTIMIZE.3 (slice 1): datalog-ground-internal, beside DATALOG's other
' entries - the integer grounder (VLA_Datalog.DatalogGroundRules) handed a
' batch it cannot answer in one pass. Only OPTIMIZE builds those batches,
' so a user who meets it has met a Frazaro bug, and it says so.
'
' OPTIMIZE.3 (slice 2): the first search. optimize-choice-not-yet and
' optimize-effort-not-yet retired - a choice is made and an effort spent
' now, so both were false - and the three not-yet refusals left
' (preference, objective, kept) REWORDED, since each justified itself
' with "with no choice there is exactly one answer"; each keeps the
' fragment its pins match. Twelve new optimize-* entries beside
' OPTIMIZE's others: what a choice program may not do yet, in OPTIMIZE's
' own words, and one internal refusal for a grounding that contradicts
' itself.
'
' OPTIMIZE.3 (slice 3): the ceilings. Three optimize-* entries for a
' program too large for a formula to lay out - a choice form with too
' many rows to choose from in one step, a rule that pairs too many in one
' step, and a program past the total - each naming the form and the
' number. VLA_Optimize memoizes them: finding one is not cheap.
'
' CLI.5: interp-console-no-result, at the foot of AddEntries - a CLI
' command asking for *, ** or *** before that many results exist - and
' cli-history-list-not-a-command retired: the history list goes to the
' transcript now, so there is no list in the box to run by mistake.
'
' CLI.3: three cli-history-* entries, at the foot of AddEntries - the
' console's own refusals: !N with nothing kept yet, !N naming a number
' the history does not hold (it says which it does), and the history
' list itself run as though it were a command. Raised from
' VLA_Console.VlaConsoleWordAnswer; shown by VlaConsoleAnswer the way
' VlaCliRun shows every other refusal in the CLI.
'
' OPTIMIZE.2: twenty optimize-* entries now - OPTIMIZE.1's eighteen,
' less optimize-constraint-not-yet (retired, never re-minted: a
' constraint IS checked now, so "this version checks none" became
' false), plus three of OPTIMIZE.2's own - the reserved `vla-` prefix,
' and the two ways a (require ...) consequent can be written that the
' engine must not silently turn into a question about negation.
'
' OPTIMIZE.1: eighteen new optimize-* entries, at the foot of
' AddEntries - the six forms of OPTIMIZE's three ingredients, refused
' by name in the version that settles their spellings and executes
' none of them, plus their shape refusals, three table-argument twins
' (PROLOG's and SQL's own precedent), one reserved refusal for
' recursion through a choice (OPTIMIZE.5's, unreachable until a choice
' runs), and one internal guard over the five reserved result states.
' What OPTIMIZE deliberately does NOT re-word: every refusal the shared
' engine raises for a fact, rule or query form keeps DATALOG's wording,
' since DATALOG raised it. See the comment above the block itself.
' DATALOG.15: seven new relation-* entries - a table argument that is an
' error value, and a spilled range's missing or doubled name and its
' header row (blank, not text, duplicated), plus a guard for a reason no
' refusal is written for. Raised from VLA_Relation.RaiseTableArgRefusal.
' LINTERPOLATE.0: twelve new entries (six vla-interpolate-*/six
' interp-interpolate-*) for L-INTERPOLATE's new
' (interpolate tpl :key val ...) primitive - VLA.bas's EmitExpr and
' VLA_Interpreter.bas's EvalExpr each own an "interpolate" Case; see
' either module's own LINTERPOLATE.0 header note for the full design.
' Named "interpolate", not CL's "format" - this codebase's own
' format-as-currency/-percent/-date (english.vla) already own "format"
' for visual cell styling; a second, unrelated "format" primitive doing
' string substitution would collide in READING even with no symbol
' collision in the code (owner's own call, this session). A dangling
' ":key" with no value reuses the existing vla-keyword-arg-missing-
' value/interp-keyword-arg-missing-value instead of minting a 13th id -
' already generic, already accurate, no interpolate-specific wording
' needed.
' PF4C.0: one new entry, interp-for-each-row-needs-range - PF.4c's own
' interpreter-side refusal when for-each-row's range slot doesn't
' evaluate to a real Range.

' =====================================================================
'  VLA_Messages - SD-2/LX.2: every refusal goes through RaiseMsg with a
'  stable id and named parameters, instead of a hand-built string at
'  the call site. English is the only catalogue today - LX.2's own
'  "English is the default catalogue" scoping; a future non-English
'  catalogue would swap AddEntries' bodies without any call site
'  changing, since a call site only ever names an id plus values.
'
'  LAYER:     0
'  MAY CALL:  (nothing, with one named exception: AddEntries references
'             VLA.VLA_ERR_INTERPRETER_ONLY by its fully-qualified name,
'             for the one catalogue entry that must preserve that
'             specific non-5/53 error number - VLA_Tests_Host.bas
'             already references it the same fully-qualified way, so
'             this is an existing cross-module contract, not a new one)
'  SHIPS:     add-in
'  PAYS INTO: every refusal site migrated off raw Err.Raise (F.14 tracks
'             the remaining raw count per module, and its own held
'             ceiling drops as each module migrates).
'  REASON:    SD-2 declared this; LX.2 is the artifact. Ids are semantic
'             slugs (SD-9's never-reused-never-re-minted discipline, at
'             message-id scale rather than section-id scale) so a
'             stable id survives the English text next to it being
'             edited freely.
'
'  NOT cached at module level - Catalogue() rebuilds the Collection on
'  every RaiseMsg call. This deliberately does NOT match LX.2's own
'  scoping note, which described this as the "lazy, build-once shape
'  VlaHeadTableAliasMap already proved" - checked against that
'  function's actual body (VLA_HeadTable.bas) rather than trusted, and
'  it builds fresh on every call, on purpose: "a recompile drops module
'  state" (LESSONS.md XXXII) is that function's own stated reason, and
'  it applies here at least as strongly, since a refusal is exactly the
'  code path most likely to run once, unpredictably, in the middle of a
'  live dev-reload session where a stale cache would be hardest to
'  notice. A refusal is never a hot loop; rebuilding a few hundred
'  Collection.Add calls costs nothing a human would notice.
' =====================================================================

' METAPROOF.1: the last refusal RaiseMsg raised - see the note at the top.
Private mLastRaisedId As String
Private mLastRaisedText As String

Private Function Catalogue() As Collection
    Dim m As New Collection
    AddEntries m
    Set Catalogue = m
End Function

' One AddMsg call per id: id, then the VBA error number and Err.Source
' tag exactly as the site used before migration (SD-2 adds the id
' alongside what a raise already carries, it does not change
' Err.Number/Err.Source semantics), then the English template.
' {slotName} is VLA_English.bas's own phrase-rule slot syntax
' (AddPhraseRule's "{v:var}", "{e:expr}", ...), reused on the
' substitution side rather than inventing a second templating syntax.
'
' Migrated so far (LX.2): VLA_Loader.bas (3), VLA_Lint.bas (2),
' VLA_IDE.bas (15 of 16 - line ~1978's `Err.Raise Err.Number, Err.Source,
' Err.Description` stays raw on purpose: a bare re-raise inside a
' cleanup block, propagating whatever error was already caught, not an
' origination of new English text - there is no id for an arbitrary
' caught error, so it is infrastructure like VLA_Messages's own three
' internal checks, not a refusal site in SD-2's sense). The remaining
' ~262 raw sites across VLA.bas/VLA_English.bas/VLA_Interpreter.bas/
' VLA_Runtime.bas are unmigrated - each still raises its own inline
' Err.Raise, tracked by F.14's ratchet.
Private Sub AddEntries(ByVal m As Collection)
    AddMsg m, "vla-source-not-found", 53, "VLA", "VLA source file not found: {path}"
    AddMsg m, "vla-protected-module-name", 5, "VLA", "'{name}' would overwrite the VLA transpiler itself; rename the file or pass an explicit module name"
    AddMsg m, "vla-file-not-found", 53, "VLA", "File not found: {path}"
    AddMsg m, "vla-file-not-replaced", 75, "VLA", "Could not write {path}: the file already there could not be replaced - it may be read-only or open in another program - so it has not been changed."
    AddMsg m, "lint-trailing-tokens", 5, "VLA-Lint", "trailing tokens after top-level form: {text}"
    AddMsg m, "lint-not-a-list", 5, "VLA-Lint", "top-level form is not a list: {form}"
    AddMsg m, "ide-no-workbook", 5, "VLA-IDE", "Open a workbook first"
    AddMsg m, "ide-program-name-too-long", 5, "VLA-IDE", "That name is too long for a sheet tab - up to 20 characters, please"
    AddMsg m, "ide-sheet-name-bad-char", 5, "VLA-IDE", "Sheet names cannot contain {char} - pick a name without it"
    AddMsg m, "ide-program-name-too-similar", 5, "VLA-IDE", "'{new}' is too similar to the existing program '{existing}' (both shorten to '{tag}') - pick a more different name"
    AddMsg m, "ide-compile-needs-windows", 5, "VLA-IDE", "Compiling needs Windows Excel for now: compiling a program generates VBA into the workbook, and Mac Excel does not allow that kind of access. Check Instructions works here - write and check on Mac, or use Interpret Instructions, which needs no VBA access at all."
    AddMsg m, "ide-compile-needs-trust", 5, "VLA-IDE", "Compiling instructions needs ""Trust access to the VBA project object model"" (File > Options > Trust Center > Trust Center Settings > Macro Settings), which this Excel does not currently grant - use Interpret Instructions instead; it runs the same program without needing that access."
    AddMsg m, "ide-export-needs-trust", 5, "VLA-IDE", "Exporting needs ""Trust access to the VBA project object model"" (File > Options > Trust Center > Trust Center Settings > Macro Settings), which this Excel does not currently grant."
    AddMsg m, "ide-lint-folder-needs-windows", 5, "VLA-IDE", "Linting a whole folder needs Windows Excel's folder-picker dialog, which Mac Excel does not provide - use Lint VLA on one file at a time instead; it works the same on both."
    AddMsg m, "ide-lint-generated-file", 5, "VLA-IDE", "{path} is a generated file - its first line says so - and Lint VLA never rewrites one: any change would be lost the next time it is re-made. Change the file it was made from, then make this one again - its first line says how."
    AddMsg m, "ide-lint-not-utf8", 5, "VLA-IDE", "{path} is not saved as UTF-8 - byte {offset}, on line {line}, is not valid UTF-8 - so Lint VLA has not changed it: rewriting it would change characters it cannot read. Open it in a text editor, save it with UTF-8 encoding, and lint it again."
    AddMsg m, "ide-lint-unreadable-vla", 5, "VLA-IDE", "Lint VLA could not read {path} as VLA, so it has not changed it: {reason}"
    AddMsg m, "ide-lint-would-change-text", 5, "VLA-IDE", "Lint VLA has not changed {path}: reformatting it would change more than spaces and line breaks, starting on line {line}: {text} - Lint VLA drops a ; comment written inside a form's parentheses, and doubles a lone \ inside a quoted string. Move that comment onto its own line outside the form, or write the backslash as \\, then lint again."
    AddMsg m, "ide-lint-file-changed", 5, "VLA-IDE", "{path} changed while Lint VLA was working on it - another program or window saved it - so Lint VLA has not rewritten it. Lint it again to format the new version."
    AddMsg m, "ide-lint-write-not-verified", 5, "VLA-IDE", "Lint VLA has not changed {path}: the reformatted copy it wrote beside it did not read back byte for byte, so that copy was deleted. Check that the disk has space, then lint it again."
    AddMsg m, "ide-lint-cannot-replace", 5, "VLA-IDE", "Lint VLA could not replace {path} - it may be read-only or open in another program - so the file has not been changed. Close whatever has it open, or clear its read-only setting, and lint it again."
    AddMsg m, "ide-vocab-not-found", 53, "VLA-IDE", "Frazaro could not find its phrasebook: it looked for {path}, and this copy of Frazaro carries no built-in one either, so it cannot read any sentence. Reinstall Frazaro to put its phrasebook back."
    AddMsg m, "ide-no-workspace-sheet", 5, "VLA-IDE", "No '{sheet}' sheet yet - run Set Up Workspace first"
    AddMsg m, "ide-workspace-ambiguous", 5, "VLA-IDE", "This workbook has {count} programs ({names}) - go to the program's own sheet and use its buttons"
    AddMsg m, "ide-programs-share-short-name", 5, "VLA-IDE", "The programs '{a}' and '{b}' would share the short name '{tag}' - rename one of them so each program keeps its own module and its own Undo"
    AddMsg m, "ide-autoload-no-slot", 5, "VLA-IDE", "Could not register for auto-load - no free OPEN slot found in 50 tries ({key})."
    AddMsg m, "ide-program-file-moved", 53, "VLA-IDE", "The program file has moved: {path} - use Import to pick it again"
    ' SOP.1 - Word and PDF intake. The text of ide-word-read-failed was
    ' rewritten here (its id kept, SD-9): it no longer guesses "is Word
    ' installed?", which is now ide-word-not-available's own answer, and
    ' no longer says "Word document", since the file may be a PDF.
    AddMsg m, "ide-word-read-failed", 5, "VLA-IDE", "Word could not open {file}: {detail} - the program on this sheet has not been changed."
    AddMsg m, "ide-word-not-available", 5, "VLA-IDE", "Frazaro reads Word documents through Microsoft Word, and could not start it on this computer: {detail}. Save the procedure as plain text (.txt) and load that instead - a text file needs nothing extra. The program on this sheet has not been changed."
    AddMsg m, "ide-word-needs-windows", 5, "VLA-IDE", "Loading a Word document needs Windows Excel: Frazaro reads one through Microsoft Word, which Mac Excel cannot drive. Save the procedure as plain text (.txt) and load that instead - it works the same on both. The program on this sheet has not been changed."
    ' SOP.1, owner's call 2026-09-19: PDF intake is deferred, and a PDF
    ' says so by name rather than being read badly. The warning about
    ' the conversion is not padding - it is this item's own measurement,
    ' and it applies to the person doing the conversion by hand exactly
    ' as it applied to Frazaro doing it.
    AddMsg m, "ide-pdf-not-supported", 5, "VLA-IDE", "Frazaro does not read PDFs: {file} has not been loaded, and the program on this sheet has not been changed. Open the PDF in Word, save it as a Word document (.docx) or as plain text (.txt), and load that. Read it over before you run it - Word rebuilds the lines when it converts a PDF, and it can join two steps into one line and drop the blank line that ends an indented block."
    AddMsg m, "ide-word-no-text", 5, "VLA-IDE", "Word found no text in {file}, so nothing was loaded. A scanned or photographed page is a picture of text rather than text, and Frazaro does not read pictures - it has no OCR. Load the document the scan was made from, if you have it, or type the procedure into this sheet. The program on this sheet has not been changed."
    AddMsg m, "ide-word-password", 5, "VLA-IDE", "{file} is protected by a password, and Frazaro never asks for one - a password box on a window you cannot see would simply stop Excel. Open the file in Word, remove the password (File > Info > Protect Document > Encrypt with Password, then clear the box), save it, and load it again. The program on this sheet has not been changed."
    ' SOP.6 - the <Frazaro> tag. Every one of these is raised by
    ' VlaIdeTaggedProgram BEFORE PourProgram, so each ends truthfully with
    ' "the program on this sheet has not been changed", the promise SOP.1's
    ' Word refusals make for the same reason. A template may not hold a
    ' literal brace (SubstituteSlots reads every one as a slot), so a
    ' placeholder is only ever shown through a slot's value.
    AddMsg m, "ide-tag-malformed", 5, "VLA-IDE", "{file}, line {line}, looks like a Frazaro tag, but Frazaro cannot read it: {problem}. A tag sits alone on its own line: <Frazaro> above the instructions, and </Frazaro> below them. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-opener-inside-section", 5, "VLA-IDE", "{file}, line {line}: this <Frazaro> starts a new section while the one started on line {open} is still open. Put </Frazaro> on a line of its own where that section ends. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-closer-without-opener", 5, "VLA-IDE", "{file}, line {line}: </Frazaro> ends a section, but no <Frazaro> above it started one. Put <Frazaro> on a line of its own where the instructions begin, or delete this line. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-unknown-word", 5, "VLA-IDE", "{file}, line {line}: Frazaro does not know the word '{word}' in a tag. A word on its own in a tag is for Frazaro - a version like 0.6.2, or a language like espanol. To keep it as a note for people, put it in parentheses: ({word}). To make it a value the section can use, give it a name, like status={word}. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-quoted-name", 5, "VLA-IDE", "{file}, line {line}: a quoted name on its own in a tag, like {text}, is kept for naming sections in a later version of Frazaro. For now, put it in parentheses as a note, or give it a name as a value, like title={text}. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-twice", 5, "VLA-IDE", "{file}, line {line}: this tag gives {what} twice - keep one. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-bad-name", 5, "VLA-IDE", "{file}, line {line}: '{name}' cannot name a value. A value's name starts with a letter and holds only letters, digits, hyphens and underscores, like period or cost-center. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-value-needs-quotes", 5, "VLA-IDE", "{file}, line {line}: the value of {name} needs double quotes around it. Without them a value is a single word or number, with no spaces, quotes, parentheses, braces or angle brackets - {name}=""Week 39"" needs its quotes, and year=2026 does not. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-version-malformed", 5, "VLA-IDE", "{file}, line {line}: {version} is not a Frazaro version. A version is three numbers with dots between them, like 0.6.2. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-needs-newer", 5, "VLA-IDE", "{file}, line {line}: this section needs Frazaro {need} or later, and this copy is Frazaro {have}. Update Frazaro, then load the file again. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-language-missing", 5, "VLA-IDE", "{file}, line {line}: this section is written for the {language} phrasebook, which this copy of Frazaro does not have. Add it with Load Phrasebook, or use the edition of Frazaro made for it. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-placeholder-unknown", 5, "VLA-IDE", "{file}, line {line}: {placeholder} is not one of this section's values - the tag on line {open} gives {names}. Add it to that tag, or fix the spelling. To write a brace itself, type it twice. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-placeholder-malformed", 5, "VLA-IDE", "{file}, line {line}: {problem}. A placeholder is the name of one of this section's values between braces, and a brace typed twice stands for the brace itself. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-apostrophe-in-sheet-name", 5, "VLA-IDE", "{file}, line {line}: the value of {name} contains an apostrophe, and this line puts it inside a sheet name written between apostrophes, like 'Q1 Data'!A1, where an apostrophe ends the name early. Change the value, or name the sheet another way. Nothing was loaded, and the program on this sheet has not been changed."
    AddMsg m, "ide-tag-sections-empty", 5, "VLA-IDE", "The <Frazaro> sections in {file} have no instructions in them, so nothing was loaded, and the program on this sheet has not been changed."
    ' U.19 - a Run whose Undo copy cannot be made stops before its first sentence, and leaves nothing behind.
    AddMsg m, "ide-undo-snapshot-failed", 5, "VLA-IDE", "'{program}' has not run. Before a Run changes anything, Frazaro saves each sheet the Run can change, so Undo Last Run can put it back - and it could not save the sheet '{sheet}' ({reason}). None of the program's sentences ran, and nothing Frazaro made for Undo was left behind. If the workbook is protected (Review > Protect Workbook), unprotect it; then run the program again."
    AddMsg m, "ide-undo-snapshot-failed-copies-left", 5, "VLA-IDE", "'{program}' has not run. Before a Run changes anything, Frazaro saves each sheet the Run can change, so Undo Last Run can put it back - and it could not save the sheet '{sheet}' ({reason}). None of the program's sentences ran, but Frazaro could not remove these sheets it had made for Undo: {left}. Delete them (right-click each tab, then Delete), then run the program again."
    AddMsg m, "ide-undo-snapshot-copy-not-found", 5, "VLA-IDE", "Excel's copy could not be told apart from the other sheets: {count} new sheets appeared where one was expected"
    ' U.32 - the Run's roster could not be read; a line of the Undo dialog, the copies still put back.
    AddMsg m, "ide-undo-roster-unreadable", 5, "VLA-IDE", "The sheets' order, visibility and active sheet were not put back: the record Frazaro kept of them before the last Run, on its sheet '{sheet}', could not be read ({why}). The sheets named above were still put back. The next Run makes a new record."
    ' U.34 - a row aimed at one of Frazaro's own sheets, refused at Validate in the words a Run would stop with (the runtime's rt-sheet-is-frazaros, rt-sheet-name-is-frazaros). {act} is the verb.
    AddMsg m, "ide-sheet-is-frazaros", 5, "VLA-IDE", "the sheet ""{name}"" is Frazaro's own - a program tab, its log, or an Undo copy - so a program can't {act} it."
    AddMsg m, "ide-sheet-name-is-frazaros", 5, "VLA-IDE", "the name ""{name}"" is one Frazaro keeps for its own sheets - pick another name."
    ' AXM.2 (slice 2): a control's row. Neither is raised to stop anything:
    ' Check writes each beside a row (VLA_IDE's ControlNotRunWords and
    ' ControlNoSheetWords), the first on a control it has read and no Run
    ' has checked, the second on a control of a program of controls alone
    ' that would read the program's own sheet.
    AddMsg m, "ide-control-not-run", 5, "VLA-IDE", "Not run yet."
    ' AXM.11 (step 2): "What changed?" where it makes no list. Each says
    ' what the person can do next, and that nothing was changed where a
    ' person could fear it was.
    AddMsg m, "ide-diff-needs-two-workbooks", 5, "VLA-IDE", "What changed? compares two workbooks that are open in Excel, and Frazaro found {count} that it can compare. Open the older version and the newer version, then choose What changed? again. A workbook in Protected View does not count until you choose Enable Editing, and a hidden workbook or an add-in never counts."
    AddMsg m, "ide-diff-same-workbook", 5, "VLA-IDE", "The older workbook and the newer workbook are both '{name}'. What changed? compares two different workbooks. Choose What changed? again and name two."
    AddMsg m, "ide-diff-no-such-workbook", 5, "VLA-IDE", "'{typed}' is not the number of a workbook in the list. Choose What changed? again and type a number from 1 to {count}."
    AddMsg m, "ide-diff-not-compared", 5, "VLA-IDE", "Frazaro did not compare the two workbooks: {why}. No list was made, and nothing in either workbook was changed."
    AddMsg m, "ide-diff-list-not-written", 5, "VLA-IDE", "Frazaro could not write the list of what changed ({reason}). The list was closed without being saved, and nothing in either workbook was changed."
    AddMsg m, "ide-diff-list-held-a-formula", 5, "VLA-IDE", "Frazaro closed the list of what changed without saving it. A cell of the list held a formula, and the list holds values only. Nothing in either workbook was changed."
    AddMsg m, "ide-control-no-sheet", 5, "VLA-IDE", "This control does not say which sheet it reads, and no row above it goes to one. Put 'Go to sheet Summary.' above it, with your sheet's name, or say the sheet with each cell: 'Summary!B9 must equal GL!C4.' A row that says 'Work on sheet', 'Switch to sheet', or 'Use sheet' does not count, since each makes a sheet that is missing, and a control would then hold on an empty sheet."
    ' SEC.9 deliberately adds NO id here. Every refusal it can produce is
    ' a decision the person just made in a dialog, not a fault to report
    ' back to them - the gate skips and records rather than raising, so
    ' that a declined phrasebook cannot trap them in an error on every
    ' command (nothing in this codebase removes an entry from
    ' VLA_LoadedPhrasebooks). See VLA_IDE.bas's SEC.9 header for why that
    ' departs from SEC.2's raise-on-decline shape, and the roadmap entry
    ' for the reporting gap it accepts.
    ' LX2.0 correction, same session: 22 VLA_Runtime.bas entries that
    ' briefly lived here (runtime-not-a-color through
    ' runtime-pivot-sort-ambiguous-field) were removed after a live
    ' crash - see VLA_Runtime.bas's own header comment for the full
    ' story. That module's EN_RUNTIME INJECT BOUNDARY discipline means
    ' code above the boundary ships into user workbooks with no other
    ' add-in module present, VLA_Messages included, so those 22 sites
    ' went back to raw Err.Raise. Only the one call below the boundary
    ' (add-in-side only, never shipped standalone) stays migrated.
    AddMsg m, "runtime-helpers-unreadable", 5, "VLA-Runtime", "Frazaro could not read the helpers a compiled program runs on, so this program cannot be compiled - this copy of Frazaro is missing part of itself. Reinstall Frazaro, or press Interpret and Run, which runs the program without compiling it."
    ' VLA_Interpreter.bas (60 of 61 - line ~1199's `Err.Raise num, src,
    ' desc` inside ExecStmtTrapped stays raw on purpose: a re-raise of an
    ' already-caught error escaping a local On Error Resume Next, not an
    ' origination of new English text, same category as VLA_IDE.bas's
    ' line ~1972). Several ids below are deliberately reused across more
    ' than one call site: same conceptual refusal, same exact English
    ' text, different place in the file that can trigger it (the
    ' goto/resume-label-not-found id fires from 3 sites, the two
    ' '.'-form-shape ids and the dispatch-arg-count id each from 2) -
    ' one id per REFUSAL, not one per call site, matching this project's
    ' own semantic-slug naming intent.
    AddMsg m, "interp-goto-label-not-found", 5, "VLA-Interpreter", "IN3.6: goto/resume target label '{label}' was never found"
    AddMsg m, "interp-entry-proc-not-found", 5, "VLA-Interpreter", "VlaInterpretEntry: no procedure named '{proc}' in this source"
    AddMsg m, "interp-expr-not-single", 5, "VLA-Interpreter", "VlaEvalExpression: expected exactly one expression, got {count}"
    AddMsg m, "interp-on-error-bad-shape", 5, "VLA-Interpreter", "IN3.6: on-error: expected (on-error resume-next) or (on-error goto <label|0>)"
    AddMsg m, "interp-resume-bare-unsupported", 5, "VLA-Interpreter", "IN3.6: bare (resume) is not supported - this interpreter's Try:-shaped on-error only ever generates (resume <label>)"
    AddMsg m, "interp-resume-next-unsupported", 5, "VLA-Interpreter", "IN3.6: (resume next) is not supported - this interpreter's Try:-shaped on-error only ever generates (resume <label>)"
    AddMsg m, "interp-dot-needs-object-member", 5, "VLA-Interpreter", "(. obj member) needs an object and a member"
    AddMsg m, "interp-dot-needs-object-left", 5, "VLA-Interpreter", "IN.2: '.' needs an object to the left of the member - got a plain value"
    AddMsg m, "interp-set-place-not-object", 5, "VLA-Interpreter", "IN.2: computed set! place did not evaluate to an object"
    AddMsg m, "interp-for-each-row-needs-range", 5, "VLA-Interpreter", "PF.4c: for-each-row's second header slot must evaluate to a Range"
    AddMsg m, "interp-select-bad-clause", 5, "VLA-Interpreter", "select: expected (case (values...) ...) or (case-else ...), got '({head} ...)'"
    AddMsg m, "interp-dot-call-needs-object-member", 5, "VLA-Interpreter", "(. obj member ...) needs an object and a member"
    AddMsg m, "interp-err-field-unsupported", 5, "VLA-Interpreter", "IN3.6: 'err.{field}' is not supported - this interpreter's caught-error shadow only tracks description/number/source"
    AddMsg m, "interp-new-unsupported-type", 5, "VLA-Interpreter", "IN.3: '(new {type})' - this interpreter only supports (new Collection) today"
    AddMsg m, "interp-quote-arity", 5, "VLA-Interpreter", "quote takes exactly one datum - wrap a list to quote several: (quote (a b c))"
    AddMsg m, "interp-range-arity", 5, "VLA-Interpreter", "IN.2: 'range' takes 1 or 2 arguments, got {n}"
    AddMsg m, "interp-cells-arity", 5, "VLA-Interpreter", "IN.2: 'cells' takes 0 or 2 arguments, got {n}"
    AddMsg m, "interp-rows-arity", 5, "VLA-Interpreter", "IN.2: 'rows' takes 0 or 1 argument, got {n}"
    AddMsg m, "interp-columns-arity", 5, "VLA-Interpreter", "IN.2: 'columns' takes 0 or 1 argument, got {n}"
    AddMsg m, "interp-worksheets-arity", 5, "VLA-Interpreter", "IN.2: 'worksheets' takes 0 or 1 argument, got {n}"
    AddMsg m, "interp-workbooks-arity", 5, "VLA-Interpreter", "IN.2: 'workbooks' takes 0 or 1 argument, got {n}"
    AddMsg m, "interp-make-button-arity", 5, "VLA-Interpreter", "IN.7: 'make-button' takes 2 arguments (caption, cell), got {n}"
    AddMsg m, "interp-sum-arity", 5, "VLA-Interpreter", "IN.3: 'sum' takes 1 argument, got {n}"
    AddMsg m, "interp-average-arity", 5, "VLA-Interpreter", "IN.3: 'average' takes 1 argument, got {n}"
    AddMsg m, "interp-max-arity", 5, "VLA-Interpreter", "IN.3: 'max' takes 1 argument, got {n}"
    AddMsg m, "interp-min-arity", 5, "VLA-Interpreter", "IN.3: 'min' takes 1 argument, got {n}"
    AddMsg m, "interp-countif-arity", 5, "VLA-Interpreter", "IN.3: 'countif' takes 2 arguments, got {n}"
    AddMsg m, "interp-sumif-arity", 5, "VLA-Interpreter", "IN.3: 'sumif' takes 3 arguments, got {n}"
    AddMsg m, "interp-vlookup-arity", 5, "VLA-Interpreter", "IN.3: 'vlookup' takes 4 arguments, got {n}"
    ' IN.17: one entry for every bounded built-in (TryEvalBuiltin), raised
    ' before the call runs. {takes} is the counts that function takes,
    ' written out ("2, 3 or 4 arguments", "no arguments").
    AddMsg m, "interp-builtin-arity", 5, "VLA-Interpreter", "'{head}' takes {takes}, but this call gives it {n}."
    AddMsg m, "interp-head-unresolved", 5, "VLA-Interpreter", "'{head}' is not a form, place helper, dotted global, built-in, or VLA_Runtime helper this interpreter can reach yet - IN.2's remaining hand-work"
    ' IN.15: the OTHER half of the question interp-head-unresolved used to
    ' answer alone. TryRuntimeHelper now settles "is this a real helper"
    ' by name against VlaHelperManifest BEFORE calling anything, so an
    ' error after the call can no longer mean "unknown name" - it means a
    ' helper the manifest vouched for could not be called with these
    ' arguments. Saying that is the point: reporting it as "not a form"
    ' was a confident wrong answer, which this project holds to be worse
    ' than a crash.
    AddMsg m, "interp-runtime-helper-call-failed", 5, "VLA-Interpreter", "IN.15: '{head}' is a runtime helper, but this call to it could not be completed - Excel reported error {num}: {desc}. Check the number and kind of values being passed to it."
    AddMsg m, "interp-make-button-not-cell", 5, "VLA-Interpreter", "IN.7: 'make-button' needs a cell for its place, got {type}"
    ' IN.16: in a person's words. It was SEC.1's note to a developer. The
    ' way round it is not said: the list is a limit on what a program run
    ' here can reach, and a refusal of it does not point past it.
    AddMsg m, "interp-dynamic-member-refused", 5, "VLA-Interpreter", "The Interpreter cannot run this step: it asks Excel for '{member}' in a way that is not on the Interpreter's fixed list of Excel's features. The list is fixed so that a program the Interpreter runs can reach nothing else in Excel. Press Compile and Run instead, which writes the program into the workbook as code and is not held to this list."
    ' SEC.8: provenance, not verb. SEC.1's refusal above asks "is this
    ' member reachable at all"; this one asks "may the workbook CARRYING
    ' this program reach outside the workbook". The remedy named in the
    ' text is Windows' own Unblock deliberately - SEC.8 keeps no trust
    ' store of its own, so there is nothing for Frazaro to offer here
    ' and nothing a hostile workbook can pre-fill. See VLA_Provenance.
    AddMsg m, "sec8-untrusted-workbook-effect", 5, "VLA-Provenance", "SEC.8: '{verb}' would have an effect outside this workbook, and {why} - so it is refused. The workbook is {path}. If you trust it: close it, right-click the file in File Explorer, choose Properties, tick Unblock, then reopen it. (Frazaro deliberately has no button of its own for this - a workbook that arrives from outside must not be able to carry its own permission slip.)"
    ' SEC.35: caller, not provenance. SEC.8's refusal above asks where the
    ' workbook carrying a program came from; this one is raised where no
    ' program runs at all, when a formula in a cell names an entry of the
    ' add-in that is not a worksheet function. Excel shows #VALUE! in that
    ' cell and discards these words; they are here for the suite and for
    ' the reader of this catalogue. See VLA_Provenance.VlaClosedToCells.
    AddMsg m, "sec35-closed-to-cells", 5, "VLA-Provenance", "SEC.35: {name} is not a worksheet function, so a formula in a cell cannot call it. Frazaro's worksheet functions are SQL, DATALOG, PROLOG, OPTIMIZE, OPTIMIZE_STATUS and OPTIMIZE_VIOLATIONS."
    AddMsg m, "interp-member-chain-not-object", 5, "VLA-Interpreter", "IN.2: '{segment}' in '{path}' did not return an object - cannot continue the member chain"
    AddMsg m, "interp-positional-args-too-many", 5, "VLA-Interpreter", "IN.2: this interpreter's dynamic dispatch supports up to 4 positional arguments; got {n}"
    AddMsg m, "interp-named-args-not-supported-here", 5, "VLA-Interpreter", "IN.2: named arguments ({tok} ...) are not supported here - a statement-position '.' call where EVERY argument is a keyword pair goes through IN2.5's named-argument dispatch instead; this one either mixes positional and named arguments, or is in expression position, neither of which is supported yet"
    AddMsg m, "interp-expected-keyword-arg", 5, "VLA-Interpreter", "IN.2: expected a keyword argument (':name value') at position {pos}, got a plain value - this call mixes positional and named arguments, which this interpreter's named-argument dispatch does not support yet"
    AddMsg m, "interp-keyword-arg-missing-value", 5, "VLA-Interpreter", "IN.2: keyword argument '{tok}' is missing its value"
    AddMsg m, "interp-interpolate-template-must-be-literal", 5, "VLA-Interpreter", "L-INTERPOLATE: interpolate's first argument must be a literal string template, not a computed value - got {got}"
    AddMsg m, "interp-interpolate-expected-keyword-arg", 5, "VLA-Interpreter", "L-INTERPOLATE: interpolate's arguments after the template must all be keyword pairs (a colon-prefixed name, then its value) - expected one at position {pos}, got a plain value"
    AddMsg m, "interp-interpolate-unclosed-hole", 5, "VLA-Interpreter", "L-INTERPOLATE: interpolate template has an unclosed hole - an opening brace needs a matching closing brace before the template ends; double a brace to use it as a literal character"
    AddMsg m, "interp-interpolate-empty-hole-name", 5, "VLA-Interpreter", "L-INTERPOLATE: interpolate template has an empty hole - every hole needs a name between its braces"
    AddMsg m, "interp-interpolate-unknown-key", 5, "VLA-Interpreter", "L-INTERPOLATE: interpolate template references '{key}', which was never given as a keyword argument"
    AddMsg m, "interp-interpolate-unused-argument", 5, "VLA-Interpreter", "L-INTERPOLATE: interpolate was given the keyword argument '{key}', but it is never used as a hole in the template"
    AddMsg m, "interp-missing-keyword-arg", 5, "VLA-Interpreter", "IN.2: missing required keyword argument '{key}'"
    AddMsg m, "interp-too-many-positional-args", 5, "VLA-Interpreter", "IN.10: call passes {given} positional argument(s) but only {declared} parameter(s) are declared"
    AddMsg m, "interp-missing-required-arg", 5, "VLA-Interpreter", "IN.10: call is missing required argument '{name}'"
    AddMsg m, "interp-missing-required-named-arg", 5, "VLA-Interpreter", "IN.10: call is missing required named argument '{name}'"
    AddMsg m, "interp-paramarray-unsupported", 5, "VLA-Interpreter", "IN.10: this interpreter's user-procedure call/return does not support (paramarray ...) parameters yet"
    AddMsg m, "interp-named-args-unsupported-member", 5, "VLA-Interpreter", "IN.2: named arguments to '{member}' are not supported yet - only add/protect/unprotect/close/printout/exportasfixedformat/copy/sort/pastespecial/replace/removeduplicates/autofilter, this corpus's own real uses"
    AddMsg m, "interp-dispatch-missing-arg", 5, "VLA-Interpreter", "IN.2: dynamic dispatch call is missing argument {n}"
    AddMsg m, "interp-opchain-unknown-operator", 5, "VLA-Interpreter", "IN2.7: '{op}' is not one of EvalOpChain's 18 operators"
    AddMsg m, "interp-form-missing-element", 5, "VLA-Interpreter", "form is missing required element {n}"
    AddMsg m, "interp-expected-symbol-got-list", 5, "VLA-Interpreter", "expected a symbol, got a list"
    AddMsg m, "interp-expected-symbol-got-string", 5, "VLA-Interpreter", "expected a symbol, got a string literal"
    AddMsg m, "interp-empty-form", 5, "VLA-Interpreter", "empty form ()"
    AddMsg m, "interp-expected-string-got-list", 5, "VLA-Interpreter", "expected a string literal, got a list"
    AddMsg m, "interp-expected-string-got-other", 5, "VLA-Interpreter", "expected a string literal, got '{value}'"
    AddMsg m, "interp-dev-file-not-found", 53, "VLA-Interpreter", "{filename} not found - looked beside the workbook ({beside}), in its scripts folder ({scripts}), and in scripts/polyglotta ({polyglotta})"
    ' VLA_English.bas (96 of 97 - line ~7648's `Err.Raise errNum, errSrc,
    ' errDesc` inside EnglishAuditText's cleanup stays raw on purpose,
    ' same re-raise category as VLA_IDE.bas/VLA_Interpreter.bas's own
    ' exceptions; its own comment already documents exactly why: Err's
    ' properties are captured to locals before re-raising because live
    ' Err access during Err.Raise's own argument evaluation can misbehave.
    ' Several sites here embed LITERAL curly braces in their static
    ' English text (this file's whole domain is slot syntax, which uses
    ' {name}/{name:category} literally) - those are passed as ordinary
    ' string VALUES (e.g. "example", "{name}"), never written as literal
    ' braces inside a template, so RaiseMsg's own {slot} scanner never
    ' misreads them as a substitution it must resolve.
    AddMsg m, "english-sheet-change-dup", 5, "VLA-English", "there is already a 'When the sheet changes:' handler in this program - one program, one handler{loc}"
    AddMsg m, "english-click-handler-dup", 5, "VLA-English", "there is already a 'When ""{caption}"" is clicked:' handler in this program - one handler per button{loc}"
    AddMsg m, "english-click-handler-slug-collision", 5, "VLA-English", "'When ""{a}"" is clicked:' and 'When ""{b}"" is clicked:' compile to the same internal name once punctuation and spacing fold away - Compile could not tell the two handlers apart; rename one of the two button captions{loc}"
    AddMsg m, "english-param-name-taken", 5, "VLA-English", "'{name}' already means something (a built-in or vocabulary word) - pick another parameter name{loc}"
    AddMsg m, "english-param-missing-default", 5, "VLA-English", "parameter '{name}' has no default, but an earlier parameter does - once one parameter has a default ('of ...'), all the ones after it need defaults too{loc}"
    AddMsg m, "english-param-required-after-optional", 5, "VLA-English", "parameter '{name}' is required, but an earlier parameter is optional - once one parameter is optional (or has a default), all the ones after it must be too{loc}"
    AddMsg m, "english-old-slot-spelling", 5, "VLA-English", "'{t}' uses the old question-mark slot spelling - slots are written in braces now: {suggested} in the pattern, and {example} in the template"
    AddMsg m, "english-slot-not-closed", 5, "VLA-English", "'{t}' looks like a slot but isn't closed - slots are {ex1} or {ex2}, no spaces"
    AddMsg m, "english-malformed-slot", 5, "VLA-English", "'{t}' is a malformed slot - write {ex1} or {ex2}"
    AddMsg m, "english-malformed-default", 5, "VLA-English", "'{t}' is a malformed default - write {ex}, both sides non-empty"
    AddMsg m, "english-empty-pattern", 5, "VLA-English", "empty phrase pattern"
    AddMsg m, "english-override-no-match", 5, "VLA-English", "the override '{pattern}' matches no earlier rule - use the plain (non-override) directive, or check that the rule it replaces still exists (and loads first)"
    AddMsg m, "english-override-ambiguous", 5, "VLA-English", "the override '{pattern}' is ambiguous - it matches {count} earlier rules ({list}) and an override replaces exactly one"
    AddMsg m, "english-override-matches-builtin", 5, "VLA-English", "the override '{pattern}' matches the built-in rule '{builtin}' - the built-in core is not overridable; write a differently-worded rule instead"
    AddMsg m, "english-rule-shadow", 5, "VLA-English", "{dupMsg}" & vbCrLf & "  If this replacement is intentional, use this rule's own <lingua>-vla-override directive instead of <lingua>-vla."
    AddMsg m, "english-template-not-well-formed", 5, "VLA-English", "template does not parse as well-formed VLA: {template}{detail}"
    AddMsg m, "english-slot-value-not-one-form", 5, "VLA-English", "F.2: bound value for slot '{slot}' did not read back as exactly one form ({count}) - {value}"
    AddMsg m, "english-slot-glued-to-identifier", 5, "VLA-English", "F.2: slot '{quoted}' is glued onto a larger identifier in its template - only a bare word can bind there, got: {value}"
    AddMsg m, "english-render-no-category-renderer", 5, "VLA-English", "G-RENDER: no renderer for slot category ':{cat}'"
    AddMsg m, "english-render-no-matching-rule", 5, "VLA-English", "G-RENDER: no loaded rule's template form matches {form}"
    AddMsg m, "english-render-not-single-form", 5, "VLA-English", "G-RENDER: EnglishRenderText expects exactly one top-level form, got {count}"
    AddMsg m, "english-alternation-empty-branch", 5, "VLA-English", "pattern '{pattern}': alternation '{token}' has an empty branch - write {example}, every branch a word"
    AddMsg m, "english-unknown-slot-category", 5, "VLA-English", "pattern '{pattern}': unknown slot category ':{cat}' - categories are name, var, text, expr, cond, conditions, role, relation, range, cell, column, sheet, color, path (or a list of one: text-list, range-list, cell-list, column-list, sheet-list, color-list); or write an alternation {example}"
    ' G-PROLOG: the two lessons the conditions sub-grammar can give at
    ' Check, because it owns its own parser. Both are SEMANTIC - the
    ' sentence parsed, and means something the writer did not intend -
    ' so both raise rather than falling through to a near-miss.
    AddMsg m, "english-conditions-unbound-role", 5, "VLA-English", "nothing in this rule says which {role} it means: ""the {role}"" is only ever compared or ruled out, never listed by a table or named by a relation. Add a condition that finds the {role} first, like ""Staff lists the {role} as <Column>""."
    AddMsg m, "english-conditions-reserved-name", 5, "VLA-English", "'{name}' is one of this grammar's own words, so it cannot also name a relation or a set - is, as, lists, not, and, if, contains, and alone are reserved. Pick another name, like ""{name}-of""."
    AddMsg m, "english-conditions-reserved-prefix", 5, "VLA-English", "'{name}' starts with vla-, and Frazaro keeps that prefix for the rules it writes itself - a relation or set named that way could merge with one of them and change an answer. Pick a name without it, like ""{suggest}""."
    ' G-PROLOG slice 2: constants, the clause and the question. Each is a
    ' sentence that parsed and would mean something the writer did not
    ' say, or answer differently in the two engines - so each raises.
    AddMsg m, "english-conditions-equality-constant", 5, "VLA-English", """the {role} is {value}"" compares the {role} to one fixed value, and this grammar writes that value where the {role} is read instead: put {value} in the {role}'s place in that condition, like ""Staff lists the person as Name and {value} as <Column>""."
    AddMsg m, "english-conditions-compare-needs-number", 5, "VLA-English", """the {role}"" is compared with the text ""{text}"", and a comparison needs a number on each side - PROLOG cannot compare text, and DATALOG would compare it by spelling. Write a number without quotes, or read the value from a Table and compare the two roles."
    AddMsg m, "english-constant-quoted-number", 5, "VLA-English", """{text}"" is a number written in quotes. Write it as {text}, without them: a number cell holds a number, and the quoted text ""{text}"" matches it in DATALOG and silently does not in PROLOG."
    AddMsg m, "english-clause-unbound-head-role", 5, "VLA-English", "nothing in this rule says which {role} it means: ""a {role}"" is in what the rule concludes, but none of its conditions finds a {role}, so the rule would hold for every {role} there could be. Add a condition that finds it, like ""Staff lists the {role} as <Column>""."
    AddMsg m, "english-clause-fact-needs-values", 5, "VLA-English", "'{role}' is a role, not a value, and this sentence has no ""if"" - a fact names only values. Quote the name you mean, like ""Bob"", or add ""if"" and the conditions that find the {role}."
    AddMsg m, "english-question-same-unknown", 5, "VLA-English", "this question asks for {unknown} twice, and one name is one answer, so both would have to be the same thing. Name the two unknowns differently, like ""which employee manages which report""."
    AddMsg m, "english-question-whether-unknown", 5, "VLA-English", "a ""whether"" question names every value and answers TRUE or FALSE, but this one also asks for {unknown}. Drop ""whether"" to list the answers, or quote the value you mean."
    AddMsg m, "english-question-range-splits-relation", 5, "VLA-English", "'{relation}' is also written in cell {cell}, which {range} leaves out, so this question would answer from only part of '{relation}' and say nothing about the rest. Widen the range to include {cell}, or move that rule inside {range}.{loc}"
    ' G-PROLOG slice 3: "directly or not", and the two recursion hazards the
    ' clause sub-grammar can see (VLA_SentenceEngine.bas, its slice-3 section).
    AddMsg m, "english-conditions-closure-needs-relation", 5, "VLA-English", """directly or not"" can only follow a relation between two things, like ""the person reports-to the boss directly or not"" - it means one step along that relation, or more. Here it follows {shape}, which is not a relation."
    AddMsg m, "english-clause-closure-in-head", 5, "VLA-English", """directly or not"" belongs in a condition or a question, not in what a rule concludes. Say it after the relation a condition reads, like ""a person is-under a boss if the person {relation} the boss directly or not""."
    AddMsg m, "english-clause-left-recursion", 5, "VLA-English", "this rule's first condition asks '{relation}' again before any other condition has found a value, so PROLOG would ask it again and again and never finish. Put that condition last, after the conditions that find its values, like ""... if the person reports-to the middle, and the middle {relation} the boss""."
    AddMsg m, "english-clause-relation-names-table", 5, "VLA-English", "'{relation}' names both this rule and the table it reads, and a relation named after a table IS that table - so the rule only reads itself: PROLOG never finishes, and the rule adds nothing to what the table says. Give the relation a name of its own."
    ' G-PROLOG slice 5: first match with "otherwise", and a list in one cell.
    AddMsg m, "english-clause-otherwise-shape", 5, "VLA-English", """otherwise"" gives '{relation}' a different value for the same thing when the conditions before it do not hold, so it needs a rule about a role and a second value, like: a customer has-tier ""Gold"" if ..., otherwise ""Silver"" if .... This rule concludes about a fixed value, or has no second value to give."
    AddMsg m, "english-clause-otherwise-needs-if", 5, "VLA-English", "each value after ""otherwise"" needs its own ""if"" and the conditions that choose it, like: ..., otherwise ""Bronze"" if Customers lists the customer as Customer. A value with no conditions would hold for everything '{relation}' could be about."
    AddMsg m, "english-clause-otherwise-reads-itself", 5, "VLA-English", "a rule that chooses its first match with ""otherwise"" cannot also ask '{relation}' in its own conditions, because which value holds would then depend on which value holds. Read what the choice needs from a table or from another relation."
    AddMsg m, "english-program-first-match-split", 5, "VLA-English", "'{relation}' is chosen with ""otherwise"" in cell {cell}, and cell {othercell} writes '{relation}' again, so a value from {othercell} would stand beside the one ""otherwise"" chose. Put every choice for '{relation}' in the one sentence in {cell}.{loc}"
    AddMsg m, "english-question-list-shape", 5, "VLA-English", """as one list"" joins the answers to a who, what or which question with one unknown in one cell, like: who can-cover ""Night"" as one list - or gives one list for each member of a set, like: who can-cover each shift that is listed as one list. It cannot follow {shape}."
    AddMsg m, "english-program-relation-names-table", 5, "VLA-English", "'{relation}' is written in cell {cell}, and the rule in cell {tablecell} reads a table also called '{relation}' - a relation named after a table IS that table, so these rules read themselves: PROLOG never finishes, and the relation adds nothing to what the table says. Give the relation a name of its own.{loc}"
    AddMsg m, "english-optional-empty-branch", 5, "VLA-English", "pattern '{pattern}': optional '{token}' has an empty branch - write [word] or [word|word]"
    AddMsg m, "english-bare-alternation-empty-branch", 5, "VLA-English", "pattern '{pattern}': alternation '{token}' has an empty branch - write word|word, every branch a word"
    AddMsg m, "english-optional-not-closed", 5, "VLA-English", "'{token}' looks like an optional literal but isn't closed - optionals are [word], one word, no spaces"
    AddMsg m, "english-surface-spec-multi-slash", 5, "VLA-English", "pattern '{pattern}': {where} '{spec}' has more than one '/' - a form is word or stem/suffix; write further spellings as separate branches"
    AddMsg m, "english-surface-spec-empty-side", 5, "VLA-English", "pattern '{pattern}': {where} '{spec}' has an empty side around '/' - write stem/suffix, both parts non-empty"
    AddMsg m, "english-form-never-closes", 5, "VLA-English", "this VLA form never closes - {depth} '(' still open by the end of the program{loc}"
    AddMsg m, "english-unknown-character", 5, "VLA-English", "I don't understand the character '{char}'{hint}{loc}"
    AddMsg m, "english-library-name-not-quoted", 5, "VLA-English", "The library name must be quoted - file names contain periods, and a period ends a sentence. Write: Use library ""helpers.vla"". near: '{context}'{loc}"
    AddMsg m, "english-path-not-quoted", 5, "VLA-English", "A file path must be quoted - file names contain periods, and a period ends a sentence. Write: Open workbook ""C:\Reports\file.xlsx"". (or bind a variable first: Set report-path to ""C:\Reports\file.xlsx"". then Open workbook report-path.) near: '{context}'{loc}"
    AddMsg m, "english-expected-near", 5, "VLA-English", "Expected {what} near: '{context}'{loc}"
    AddMsg m, "english-name-has-colon", 5, "VLA-English", "A name cannot contain ':' - got '{word}' near: '{context}'{loc}"
    AddMsg m, "english-expected-word-near", 5, "VLA-English", "Expected '{word}' near: '{context}'{loc}"
    AddMsg m, "english-top-level-definition-in-row", 5, "VLA-English", "'({head} ...)' is a top-level VLA definition - a sheet row is a statement inside your program. Define subs, macros, and types in a module or vocabulary instead{loc}"
    AddMsg m, "english-form-balance-hint", 5, "VLA-English", "{hint}{loc}"
    AddMsg m, "english-form-doesnt-transpile", 5, "VLA-English", "this VLA form doesn't transpile - {detail}{loc}"
    AddMsg m, "english-expected-sentence-blank-line", 5, "VLA-English", "Expected a sentence but found a blank line"
    AddMsg m, "english-if-fails-misplaced", 5, "VLA-English", "'If that fails:' must start its own paragraph right after the Try block it rescues - add a blank line (or 'Done.') before it, and make sure a 'Try:' comes first - near: '{context}'{loc}"
    AddMsg m, "english-stop-loop-outside-loop", 5, "VLA-English", "'Stop the loop.' only makes sense inside a loop - near: '{context}'"
    AddMsg m, "english-percent-mixed-amount", 5, "VLA-English", "'{sentence}' mixes % into a longer amount - a plain share works ('Increase total by 10%.' grows it by 10%), and a plain number works, but a blend has two readings and I will not pick one. Compute the amount first ('Set step to ...') and then {suggestion}{loc}"
    AddMsg m, "english-standalone-get", 5, "VLA-English", "'Get {fn} using ...' is a value, not an instruction - put the value somewhere: 'Set fee to get {fn} using ...' (or use it inside a condition){loc}"
    AddMsg m, "english-give-back-outside-action", 5, "VLA-English", "'Give back' only makes sense inside a value-returning action ('To tax of amount: ... Give back ...') - to show a value use Show, to stop use Stop - near: '{context}'{loc}"
    AddMsg m, "english-when-it-is-first", 5, "VLA-English", "'When it is ...' continues a choice - the first sentence names the value being examined, like 'When region is ""North"":' - near: '{context}'{loc}"
    AddMsg m, "english-click-handler-needs-quotes", 5, "VLA-English", "a button click handler's name needs quotes - use 'When ""{tok}"" is clicked:' instead of 'When {tok} is clicked:'{loc}"
    AddMsg m, "english-clicked-misspelled", 5, "VLA-English", "'When {tok} is {misspelled}:' looks like a button click handler with 'clicked' misspelled as '{misspelled}' - use 'When {tok} is clicked:'{loc}"
    AddMsg m, "english-button-not-created-with-create", 5, "VLA-English", "a button isn't created with 'Create ... called ...' - use 'Make a button ""<caption>"" at cell <cell>.' instead{loc}"
    AddMsg m, "english-pivot-not-created-with-create", 5, "VLA-English", "a pivot table isn't created with 'Create ... called ...' - use 'Make a pivot table from <range> at <cell> called ""<name>"".' instead{loc}"
    AddMsg m, "english-create-unknown-kind", 5, "VLA-English", "Create what? Say 'a number', 'a text', 'a value', 'a list', or 'a lookup', not '{kind}'"
    AddMsg m, "english-to-not-top-level", 5, "VLA-English", "'To ...' definitions must be at the top level, not inside a block"
    AddMsg m, "english-define-not-top-level", 5, "VLA-English", "'Define ...' must be at the top level, not inside a block"
    AddMsg m, "english-unexpected-token-block", 5, "VLA-English", "Unexpected '{tok}' - is there a stray 'Done.' or a missing block?"
    AddMsg m, "english-parse-error", 5, "VLA-English", "{msg}"
    AddMsg m, "english-act-question", 5, "VLA-English", "'{sentence}' ends with a question mark, and Frazaro does not answer questions yet. To have something done, end the sentence with a period: 'Show cell A1.' To say what must be true, write a control: 'Cell A1 must not be empty.'{loc}"
    AddMsg m, "english-act-topic", 5, "VLA-English", "'{sentence}' ends with a colon. A row that ends with a colon opens a block, and it begins with If, Otherwise, Repeat, Count, While, For each, Try, When or To. If this row is an instruction, end it with a period. A row that only says what the rows under it are about, like 'About sheet Invoices:', is not read yet.{loc}"
    AddMsg m, "english-control-shape", 5, "VLA-English", "'{sentence}' says '{modal}', so it is a control, and in it I expected {expected} but found {found}. A control reads like 'Cell B9 must equal cell C4.', 'Cell D2 must not be empty.' or 'Column G should not contain ""Unpaid"".' The words must and should are never names.{loc}"
    AddMsg m, "english-control-not-alone", 5, "VLA-English", "'{sentence}' says '{modal}', so it is a control, and a control stands on a row of its own, outside every block and action. A control reports whether it holds and never changes what a program does. To act on a condition, use If: 'If cell B9 is not cell C4, stop.'{loc}"
    AddMsg m, "english-control-joined", 5, "VLA-English", "'{sentence}' joins two checks with '{word}', and a control makes one. For 'and', write two controls, each on a row of its own. A control cannot say 'or' yet.{loc}"
    AddMsg m, "english-control-quantified", 5, "VLA-English", "'{sentence}' begins with '{word}', which speaks of many cells at once, and a control cannot do that yet. A control checks one value, like 'Cell G2 must not be empty.', or looks for a text in a range or a column, like 'Column G must not contain ""Unpaid"".'{loc}"
    AddMsg m, "english-control-tolerance", 5, "VLA-English", "'{sentence}' says '{word}', and a control allows a difference only as a number, said this way: 'Cell B9 must be within 5 of cell C4.' or 'Cell B9 must be within 5% of cell C4.'{loc}"
    AddMsg m, "english-control-of-sheet", 5, "VLA-English", "'{sentence}' names a cell with 'of sheet', which a control cannot read yet. Name a cell on another sheet as Excel does, with the sheet's name, an exclamation mark and the cell: 'Summary!B9 must equal GL!C4.'{loc}"
    AddMsg m, "english-control-quoted-sheet", 5, "VLA-English", "'{sentence}' names {ref}, a cell on a sheet whose name stands in quotes, and Frazaro would compare those words and not the cell. Go to the sheet first and then name the cell alone: 'Go to sheet ""Q1 Data"".' and then 'Cell B9 must equal GL!C4.'{loc}"
    AddMsg m, "english-control-negation", 5, "VLA-English", "'{sentence}' says '{modal} not {phrase}', and a control says 'not' in five ways only: not be empty, not contain, not equal, not be equal to, not be. Say what must hold instead: for 'must not be more than 100', write 'must be at most 100'.{loc}"
    AddMsg m, "english-unknown-slot-category-runtime", 5, "VLA-English", "Unknown slot category ':{cat}' in a phrase pattern"
    AddMsg m, "english-action-unknown-param", 5, "VLA-English", "the action '{action}' has no parameter called '{param}'. Its parameters are: {list}{loc}"
    AddMsg m, "english-param-given-twice", 5, "VLA-English", "the parameter '{param}' was given twice in this call to '{action}'{loc}"
    AddMsg m, "english-call-missing-required-param", 5, "VLA-English", "the call to '{action}' is missing its required parameter '{param}'. Its parameters are: {list}{loc}"
    AddMsg m, "english-expected-value", 5, "VLA-English", "Expected a value near: '{context}'"
    AddMsg m, "english-expected-condition", 5, "VLA-English", "Expected a condition near: '{context}'"
    AddMsg m, "english-define-value-immutable", 5, "VLA-English", "'{name}' was given a fixed value by Define and cannot be changed - use a different name{loc}"
    AddMsg m, "english-reserved-word-name", 5, "VLA-English", "'{name}' is a reserved word in Excel's programming language and cannot be used as a name - a hyphenated name like '{name}-row' or 'my-{name}' always works"
    AddMsg m, "english-value-word-name", 5, "VLA-English", "'{name}' is a language word for a value and cannot be used as a name - try '{name}-stamp' or similar"
    ' LX.13: a word shaped like a cell, where a name is made (CheckName) or
    ' a value is read (RefuseCellShapedRead) - one message for both, since
    ' the fix is the same either way. {cell} is the word in capitals, as a
    ' cell is written; {loc} is the sentence's line, or nothing in a proof.
    AddMsg m, "english-cell-shaped-name", 5, "VLA-English", "'{name}' is shaped like a cell, so it cannot be a name. To mean cell {cell}, write the word cell in front of it: 'Put 5 into cell {cell}.' or 'Set total to cell {cell} plus 1.' To keep a value under a name, choose one that is not shaped like a cell, like '{name}-total'.{loc}"
    ' U.30: a name the code Frazaro writes calls by name - VBA's functions,
    ' Excel's objects, what the engine's function words compile to
    ' (IsEngineCallName). Where every name is made, like the reserved-word
    ' refusal above; {loc} is the sentence's line, or nothing in a proof.
    AddMsg m, "english-engine-call-name", 5, "VLA-English", "'{name}' already means something to Excel, and the code Frazaro writes for your sentences uses it by that name, so it cannot be one of your names: yours would take Excel's place. A hyphenated name like 'my-{name}' or '{name}-value' always works.{loc}"
    AddMsg m, "english-action-name-taken", 5, "VLA-English", "there is already an action called '{name}' in this program - one name, one definition{loc}"
    AddMsg m, "english-action-name-means-something", 5, "VLA-English", "'{name} of ...' already means something (a built-in or vocabulary word) - pick another name for the action{loc}"
    AddMsg m, "english-vocab-file-not-found", 53, "VLA-English", "Vocabulary file not found: {path}"
    AddMsg m, "english-vocab-nesting-too-deep", 5, "VLA-English", "{loc}: a generator's own expansion nests (begin ...) more than 20 levels deep - almost certainly a mistake, not a real vocabulary"
    AddMsg m, "english-vocab-expected-directive", 5, "VLA-English", "{loc}: expected a directive (a parenthesized form), got a bare word '{word}'"
    AddMsg m, "english-vocab-at-row-arity", 5, "VLA-English", "{loc}: (at-row label form) takes exactly two arguments - a row label and one wrapped form (use (begin ...) to wrap several)"
    AddMsg m, "english-vocab-test-fail-empty-fragment", 5, "VLA-English", "{loc}: a test-fail proof protects the MESSAGE, not just the refusal - give a non-empty fragment"
    AddMsg m, "english-vocab-expansion-not-directive", 5, "VLA-English", "{loc}: a generator's expansion produced '{head}', which is not a vocabulary directive (english-vla/test-success/test-fail/defmacro/english-function, or an override) - check the generator macro's own body"
    AddMsg m, "english-vocab-unrecognized-directive", 5, "VLA-English", "{loc}: unrecognized top-level directive '{head}'"
    AddMsg m, "english-vocab-negating-word", 5, "VLA-English", "{loc}: a (negating-word ...) declaration names one word that negates in this language, in quotes and without a space, like (negating-word ""nunca"") - write one declaration for each word"
    ' F.10: a phrasebook's own declared preconditions. Every one of
    ' these refuses BEFORE a single rule from the file registers, so a
    ' phrasebook is never half-loaded on the strength of a requirement
    ' that turned out not to hold.
    AddMsg m, "english-vocab-requires-version-unmet", 5, "VLA-English", "{loc}: this phrasebook needs Frazaro {wanted} or newer; this is {have} - upgrade Frazaro, or use a build of the phrasebook written for {have}"
    AddMsg m, "english-vocab-requires-version-malformed", 5, "VLA-English", "{loc}: '{wanted}' is not a version - a (requires-version ...) declaration takes a plain MAJOR.MINOR.PATCH number in quotes, like (requires-version ""0.5.2"")"
    AddMsg m, "english-vocab-requires-missing-value", 5, "VLA-English", "{loc}: this (requires-{namespace} ...) declaration names no value - it takes exactly one, in quotes, like (requires-{namespace} ""...""); a bare word is not one"
    AddMsg m, "english-vocab-requires-unknown-namespace", 5, "VLA-English", "{loc}: '{namespace}' is not a kind of requirement this build understands (it knows version, capability and form), so it cannot confirm the requirement was met and will not load the phrasebook - this phrasebook was most likely written for a newer Frazaro than {have}, and a (requires-version ...) declaration would have said exactly which one"
    AddMsg m, "english-vocab-requires-capability-ungranted", 5, "VLA-English", "{loc}: this phrasebook requires the '{capability}' capability, and no capability can be granted yet - the consent step that would let you approve one is not built (SEC.7). Nothing can load this phrasebook today; remove the declaration only if the phrasebook genuinely does not use that capability"
    AddMsg m, "english-vocab-requires-form-unsupported", 5, "VLA-English", "{loc}: (requires-form ""{form}"") is understood but not yet enforceable - the record of which release each form first worked in (docs/GRAMMAR_SINCE.md) is not carried inside Frazaro yet, so this build cannot check it and refuses rather than passing it silently. Use (requires-version ...) for now"
    AddMsg m, "english-vocab-requires-from-expansion", 5, "VLA-English", "{loc}: '{head}' was produced by a generator's expansion, not written in the file - a requirement is read from the source text before anything loads, so one that only appears after expansion is never actually checked. Write it literally, at the top of the phrasebook"
    AddMsg m, "english-vocab-macro-expansion-failed", 5, "VLA-English", "{loc}: this directive names a macro ('{head}') but its own expansion failed - {detail}"
    AddMsg m, "english-vocab-file-already-carried-same", 5, "VLA-English", "{loc}: this session already carries this file, and loading it again would define every one of its words twice - press Reload Instructions, which starts from a fresh grammar"
    AddMsg m, "english-vocab-macro-name-collision", 5, "VLA-English", "{loc}: a macro named '{name}' is already carried by {prev} - rename this one (macro override semantics are not defined)"
    AddMsg m, "english-vocab-macro-form-invalid", 5, "VLA-English", "{loc}: this macro form does not stand - {detail}"
    AddMsg m, "english-extra-words-after-statement", 5, "VLA-English", "extra words after the first statement"
    AddMsg m, "english-test-failed", 5, "VLA-English", "{loc}: test FAILED" & vbCrLf & "  sentence: {sentence}" & vbCrLf & "  expected: {expected}" & vbCrLf & "  got:      {got}"
    AddMsg m, "english-test-failed-to-translate", 5, "VLA-English", "{loc}: test FAILED to translate" & vbCrLf & "  sentence: {sentence}" & vbCrLf & "  error:    {error}"
    AddMsg m, "english-failtest-translated", 5, "VLA-English", "{loc}: fail: proof FAILED - the sentence translated instead of refusing" & vbCrLf & "  sentence: {sentence}" & vbCrLf & "  became:   {became}"
    AddMsg m, "english-failtest-message-drifted", 5, "VLA-English", "{loc}: fail: proof FAILED - the refusal message drifted" & vbCrLf & "  sentence: {sentence}" & vbCrLf & "  wanted:   {wanted}" & vbCrLf & "  message:  {message}"
    AddMsg m, "english-call-unknown-param", 5, "VLA-English", "'{call}': the action '{action}' has no parameter called '{param}'. Its parameters are: {list}{loc}"
    AddMsg m, "english-call-missing-param", 5, "VLA-English", "'{call}': the action '{action}' requires '{param}' - add: with {param} of ...{loc}"
    AddMsg m, "english-program-file-not-found", 53, "VLA-English", "Program file not found: {path}"
    AddMsg m, "english-translate-vla-overwrite", 5, "VLA-English", "Translate to VLA: refusing to overwrite the source file ({path}) - point this at a .txt/.en program, not an already-.vla file."
    AddMsg m, "english-translate-vba-overwrite", 5, "VLA-English", "Translate to VBA: refusing to overwrite the source file ({path}) - point this at a .txt/.en program, not an already-.vba file."
    AddMsg m, "english-define-needs-fixed-value", 5, "VLA-English", "Define needs a fixed value - quoted text (""#FF69B4""), a number, or an earlier alias - near: '{context}'"
    ' LX.14 retired english-function-word-not-one-word: a pattern of several
    ' words is a phrase now, and a phrase's shape has refusals of its own,
    ' below. The id is not re-minted (SD-9).
    ' LX.14: a function directive's shape, and a phrase's, audited as it
    ' registers (RegisterFunctionWord); then the refusal of a phrase that
    ' stops partway in a sentence (RefusePhrase), in the teaching frame.
    AddMsg m, "english-function-arity", 5, "VLA-English", "{loc}: a function directive takes a quoted pattern and one target, like {example}"
    AddMsg m, "english-function-phrase-shape", 5, "VLA-English", "{loc}: the phrase '{pattern}' {why}. A phrase is fixed words, then one value - {holes} - then at most one closing clause of fixed words and one choice of words, like {choice}."
    AddMsg m, "english-function-phrase-after-value-word", 5, "VLA-English", "{loc}: the phrase '{pattern}' uses '{word}' after its first word, and a value is already read with '{word}' after it, so a sentence that reads today would read differently. Choose another word."
    AddMsg m, "english-function-phrase-duplicate", 5, "VLA-English", "{loc}: the phrase '{pattern}' has the same words before its value as '{other}', so a value would have two readings."
    AddMsg m, "english-function-phrase-alias-word", 5, "VLA-English", "{loc}: '{word}' is both a keyword alias and a word of the phrase '{pattern}' - an alias rewrites its word in every sentence before any phrase is read, so no sentence could say the phrase."
    AddMsg m, "english-function-phrase-template", 5, "VLA-English", "{loc}: the phrase '{pattern}': its template {why}."
    AddMsg m, "english-phrase-incomplete", 5, "VLA-English", "I understood '{understood}' - then I expected {expected} but found {found}. The phrase is '{phrase}'.{loc}"
    ' SEC.2: raw behind explicit, per-phrasebook consent.
    AddMsg m, "english-vocab-raw-consent-declined", 5, "VLA-English", "'{source}' was not loaded - it contains a (raw ...) form, which runs unrestricted VBA once a program using it runs, and consent for it was declined"
    ' VLA.bas (134 of 141 - lines ~563/565/568/570 (VlaTranspile's
    ' emitfail handler), ~688 and ~1084 (VlaReadForms/a second parse
    ' path's own fail: handlers), and ~2186 (VlaExpandStepText's
    ' restoreBudget) all stay raw on purpose: every one re-raises an
    ' ALREADY-CAUGHT error (VlaTranspile's own emitfail additionally
    ' appends a location suffix to Err.Description before re-raising,
    ' but Err.Number/Source and the substance of Description still come
    ' from whatever inner call already failed - often itself already
    ' migrated, with its own id - so this is propagation/annotation, not
    ' origination of new English text, the same category as every other
    ' file's own re-raise exception). "vla-defmacro-reserved-name" alone
    ' covers 32 call sites - every reserved primitive name defmacro
    ' refuses - sharing one id with two named slots rather than 32
    ' near-identical entries; "vla-keyword-misuse" covers 4 sites that
    ' each just relay KwMisuseMsg's own return value verbatim.
    ' "vla-interpreter-only-handler" preserves VLA_ERR_INTERPRETER_ONLY
    ' (VLA.bas's own named non-5 error number, vbObjectError + 7001) via
    ' a fully-qualified cross-module reference - see this module's own
    ' header note on why that is the one deliberate exception to Layer 0.
    AddMsg m, "vla-pop-context-empty", 5, "VLA", "VlaPopContext: no matching VlaPushContext - the context stack is empty"
    AddMsg m, "vla-module-not-ours", 5, "VLA", "'{name}' already exists in this workbook's VBA project and was not created by Frazaro - overwriting it would destroy whatever code is there. Frazaro chooses this name itself, so changing the program will not help. Press Interpret and Run instead, which runs the program without writing any code into the workbook, or ask whoever wrote the '{name}' code to rename it."
    AddMsg m, "vla-prelude-not-found", 53, "VLA", "prelude.vla not found - looked beside this workbook and in its scripts folder, and this add-in carries no built-in copy either. Every VLA compile needs it."
    AddMsg m, "vla-include-too-deep", 5, "VLA", "include: nesting deeper than 16 files - is a file including itself? (while splicing '{label}')"
    AddMsg m, "vla-include-cannot-read", 5, "VLA", "include: cannot read '{name}' (looked at '{path}')"
    AddMsg m, "vla-unbalanced-parens", 5, "VLA", "unbalanced parentheses: missing ')'{loc}"
    AddMsg m, "vla-unexpected-close-paren", 5, "VLA", "unexpected ')'{loc}"
    ' VLA.1 - the reader and the expander's walk stop at one depth, so no stage after them recurses deeper.
    AddMsg m, "vla-form-too-deep", 5, "VLA", "lists nested more than {limit} deep{loc} - no program needs that many"
    ' VLA.18 - a raw string's two refusals, each where the reader meets it among the others.
    AddMsg m, "vla-raw-string-unclosed", 5, "VLA", "unclosed raw string{loc}: it ends at {closer}, a quote and as many # as open it"
    AddMsg m, "vla-hash-word", 5, "VLA", "'{word}'{loc}: no word begins with # - an error is written (error ""#N/A""), and a raw string #""...""#, closed by its quote and as many # as open it"
    AddMsg m, "vla-form-missing-element", 5, "VLA", "form is missing required element {n}"
    AddMsg m, "vla-expected-list-at-position", 5, "VLA", "expected a list at position {n}, got '{value}'"
    AddMsg m, "vla-expected-symbol-got-list", 5, "VLA", "expected a symbol, got a list"
    AddMsg m, "vla-expected-symbol-got-string", 5, "VLA", "expected a symbol, got a string literal"
    AddMsg m, "vla-empty-form", 5, "VLA", "empty form ()"
    AddMsg m, "vla-expected-string-got-list", 5, "VLA", "expected a string literal, got a list"
    AddMsg m, "vla-expected-string-got-other", 5, "VLA", "expected a string literal, got '{value}'"
    AddMsg m, "vla-defmacro-reserved-name", 5, "VLA", "defmacro '{word}': '{word}' is the {desc} and cannot be a macro name"
    AddMsg m, "vla-defmacro-rest-param-missing", 5, "VLA", "defmacro '{name}': '&' must be followed by a rest parameter"
    AddMsg m, "vla-defmacro-rest-param-not-last", 5, "VLA", "defmacro '{name}': rest parameter must be last"
    AddMsg m, "vla-defmacro-missing-template", 5, "VLA", "defmacro '{name}': missing template body"
    AddMsg m, "vla-defmacro-piece-shape", 5, "VLA", "defmacro '{name}': a named piece is declared (word) or (word default), got '{value}'"
    AddMsg m, "vla-defmacro-param-after-piece", 5, "VLA", "defmacro '{name}': the parameter '{word}' follows a named piece, and the positional parameters come first"
    AddMsg m, "vla-defmacro-piece-with-rest", 5, "VLA", "defmacro '{name}': named pieces and a rest parameter cannot stand together, since an argument after the positional ones would be either"
    AddMsg m, "vla-defmacro-param-twice", 5, "VLA", "defmacro '{name}': '{word}' is declared twice"
    AddMsg m, "vla-defmacro-piece-reserved", 5, "VLA", "defmacro '{name}': the piece '{word}' is spelled as the {desc}, which the expander reads as its own form"
    AddMsg m, "vla-defmacro-piece-default-unbound", 5, "VLA", "defmacro '{name}': the default of '{word}' names '{other}', which is not bound before it - a default may name only the parameters declared before it"
    AddMsg m, "vla-doc-arity", 5, "VLA", "(doc <macro-name>) names one macro"
    AddMsg m, "vla-macro-expansion-too-deep", 5, "VLA", "macro expansion too deep (recursive macro?)"
    AddMsg m, "vla-quasiquote-outside-template", 5, "VLA", "'{head}' only has meaning inside a defmacro's own template - there is no substitution environment outside one"
    AddMsg m, "vla-macro-self-expansion-limit", 5, "VLA", "macro self-expansion exceeded 5000 applications in one chain (infinite macro?)"
    ' VLA.1 - raised by vla-lang alone, which copies a macro's arguments: this module's expander shares them and meets the 5000 chain limit instead.
    AddMsg m, "vla-macro-expansion-too-large", 5, "VLA", "one macro application wrote more than {limit} forms (a macro that doubles its argument?)"
    AddMsg m, "vla-macro-arity", 5, "VLA", "macro '{name}' expects {n} argument(s), got {given}"
    AddMsg m, "vla-macro-arity-min", 5, "VLA", "macro '{name}' expects at least {n} argument(s), got {given}"
    AddMsg m, "vla-macro-piece-unknown", 5, "VLA", "macro '{name}': '{value}' stands after its positional arguments, where only its pieces go: {pieces}{loc}"
    AddMsg m, "vla-macro-piece-arity", 5, "VLA", "macro '{name}': the piece '{word}' holds {n} form(s), and a piece holds one, as ({word} value){loc}"
    AddMsg m, "vla-macro-piece-twice", 5, "VLA", "macro '{name}': the piece '{word}' is given twice{loc}"
    AddMsg m, "vla-macro-piece-missing", 5, "VLA", "macro '{name}': the piece '{word}' has no default, and the call does not give it{loc}"
    AddMsg m, "vla-macro-piece-for-param", 5, "VLA", "macro '{name}': '{value}' stands for the positional argument '{param}' and is written as the piece '{word}' - the positional arguments come first{loc}"
    AddMsg m, "vla-quasiquote-nested", 5, "VLA", "quasiquote: nested quasiquote is not supported"
    AddMsg m, "vla-quasiquote-arity", 5, "VLA", "quasiquote expects exactly 1 argument, got {n}"
    AddMsg m, "vla-unquote-outside-quasiquote", 5, "VLA", "unquote used outside quasiquote"
    AddMsg m, "vla-unquote-arity", 5, "VLA", "unquote expects exactly 1 argument, got {n}"
    AddMsg m, "vla-unquote-splicing-outside-quasiquote", 5, "VLA", "unquote-splicing used outside quasiquote"
    AddMsg m, "vla-unquote-splicing-not-element", 5, "VLA", "unquote-splicing must appear as a list element, not as a value"
    AddMsg m, "vla-unquote-splicing-arity", 5, "VLA", "unquote-splicing expects exactly 1 argument, got {n}"
    AddMsg m, "vla-unquote-splicing-not-list", 5, "VLA", "unquote-splicing: operand did not resolve to a list"
    AddMsg m, "vla-symbol-arity", 5, "VLA", "symbol expects at least 1 argument, got 0"
    AddMsg m, "vla-symbol-arg-is-list", 5, "VLA", "symbol: argument {n} is a list, expected an atom or string literal"
    AddMsg m, "vla-quote-arity", 5, "VLA", "quote takes exactly one datum - wrap a list to quote several: (quote (a b c))"
    AddMsg m, "vla-car-arity", 5, "VLA", "car expects exactly 1 argument, got {n}"
    AddMsg m, "vla-car-expected-list", 5, "VLA", "car: expected a list, got '{value}'"
    AddMsg m, "vla-car-empty-list", 5, "VLA", "car: expected a non-empty list"
    AddMsg m, "vla-list-too-short", 5, "VLA", "{caller}: expected a list of at least {n} element(s), got {count}"
    AddMsg m, "vla-cdr-arity", 5, "VLA", "cdr expects exactly 1 argument, got {n}"
    AddMsg m, "vla-cdr-expected-list", 5, "VLA", "cdr: expected a list, got '{value}'"
    AddMsg m, "vla-cddr-arity", 5, "VLA", "cddr expects exactly 1 argument, got {n}"
    AddMsg m, "vla-cddr-expected-list", 5, "VLA", "cddr: expected a list, got '{value}'"
    AddMsg m, "vla-cons-arity", 5, "VLA", "cons expects exactly 2 arguments, got {n}"
    AddMsg m, "vla-cons-second-not-list", 5, "VLA", "cons: second argument must be a list, got '{value}'"
    AddMsg m, "vla-nullq-arity", 5, "VLA", "null? expects exactly 1 argument, got {n}"
    AddMsg m, "vla-eq-arity", 5, "VLA", "eq? expects exactly 2 arguments, got {n}"
    AddMsg m, "vla-eq-expected-atom", 5, "VLA", "eq?: expected an atom, got a list (use equal? for structural comparison)"
    AddMsg m, "vla-equal-arity", 5, "VLA", "equal? expects exactly 2 arguments, got {n}"
    AddMsg m, "vla-quote-if-arity", 5, "VLA", "quote-if expects exactly 3 arguments (test then-form else-form), got {n}"
    AddMsg m, "vla-quote-if-test-is-list", 5, "VLA", "quote-if: test must resolve to true or false, got a list"
    AddMsg m, "vla-quote-if-test-invalid", 5, "VLA", "quote-if: test must resolve to true or false, got '{value}'"
    AddMsg m, "vla-arith-expand-arity", 5, "VLA", "{op} expects exactly 2 arguments, got {n}"
    AddMsg m, "vla-arith-expand-not-number-list", 5, "VLA", "{op}: expected a number, got a list"
    AddMsg m, "vla-arith-expand-not-number-value", 5, "VLA", "{op}: expected a number, got '{value}'"
    ' VLA.3 - the expand-time object model: four arithmetic primitives,
    ' a row and a column read from an address and back, a text joined and
    ' a text split, each refusing by name.
    AddMsg m, "vla-arith-expand-not-whole", 5, "VLA", "{op}: expected a whole number, got '{value}'"
    AddMsg m, "vla-arith-expand-divide-by-zero", 5, "VLA", "{op}: cannot divide by zero"
    AddMsg m, "vla-expand-arity", 5, "VLA", "{op} expects exactly {want} argument(s), got {n}"
    AddMsg m, "vla-expand-arg-is-list", 5, "VLA", "{op}: argument {n} is a list, expected an atom or string literal"
    AddMsg m, "vla-concat-expand-arity", 5, "VLA", "&expand expects at least 1 argument, got 0"
    AddMsg m, "vla-address-expand-row", 5, "VLA", "{op}: a row is a whole number from 1 to 1048576, got '{value}'"
    AddMsg m, "vla-address-expand-column", 5, "VLA", "{op}: a column is a whole number from 1 to 16384, got '{value}'"
    AddMsg m, "vla-address-expand-not-address", 5, "VLA", "{op}: expected an address such as B3, got '{value}'"
    AddMsg m, "vla-cond-clause-shape", 5, "VLA", "cond: each clause must be (test form) or (else form), got {n} element(s)"
    AddMsg m, "vla-cond-else-not-last", 5, "VLA", "cond: 'else' must be the last clause"
    AddMsg m, "vla-module-level-decl-after-proc", 5, "VLA", "a module-level ({what} ...) must come before the first (sub ...) or (function ...) - VBA ignores declarations placed after a procedure, and every use of the name then fails Option Explicit. Move the declaration above the procedures. (A library include splices whole procedures and belongs at the BOTTOM of the program; libraries should carry procedures, not module-level declarations.)"
    AddMsg m, "vla-top-level-not-list", 5, "VLA", "top-level form must be a list, got '{value}'"
    AddMsg m, "vla-deflambda-runs", 5, "VLA", "(deflambda ...) runs when the program runs - put it inside a sub (main is the usual place); it registers the worksheet function there"
    AddMsg m, "vla-include-must-stand-alone", 5, "VLA", "'(include ...)' splices a whole file and must stand alone on its own line at the top level - it cannot appear inside a procedure, an expression, or beside other forms"
    AddMsg m, "vla-unknown-top-level-form", 5, "VLA", "unknown top-level form '{head}' (executable statements must live inside a sub or function)"
    AddMsg m, "vla-interpreter-only-handler", VLA.VLA_ERR_INTERPRETER_ONLY, "VLA", "'{name}' (IN.7) is an interpreter-native event handler and cannot be compiled into VBA - Interpret this program instead of using Compile/Compile and Trace"
    ' OPTIMIZE.3 slice 5: VLA.bas's RefuseInterpreterOnlyCall, at transpile.
    ' IN.7's number, so Check's transpile probe takes it as expected.
    AddMsg m, "vla-interpreter-only-command", VLA.VLA_ERR_INTERPRETER_ONLY, "VLA", "the sentence 'Optimize cell ...' runs OPTIMIZE's command, which only the interpreter can reach - a compiled program runs in your workbook without the OPTIMIZE engine beside it. Interpret this program instead of using Compile/Compile and Trace, or choose Frazaro > Logic Engines > Optimize Selected Cell."
    AddMsg m, "vla-bare-atom-statement", 5, "VLA", "bare atom used as a statement: '{value}'"
    AddMsg m, "vla-type-enum-module-level-only", 5, "VLA", "({head} ...) is module-level only - move it outside the sub or function"
    AddMsg m, "vla-on-error-bad-shape", 5, "VLA", "on-error: expected (on-error resume-next) or (on-error goto <label|0>)"
    AddMsg m, "vla-quote-in-statement-position", 5, "VLA", "'(quote ...)' is an expression, not a statement - use its value, as in (set! x (quote ...))"
    AddMsg m, "vla-at-line-arity", 5, "VLA", "at-line expects a line number and at least one statement"
    AddMsg m, "vla-at-line-missing-number", 5, "VLA", "at-line expects a line number"
    AddMsg m, "vla-at-line-not-a-number", 5, "VLA", "at-line expects a line number, got '{value}'"
    AddMsg m, "vla-gen-row-arity", 5, "VLA", "gen-row expects a row label and at least one statement"
    AddMsg m, "vla-clause-outside-parent", 5, "VLA", "clause '({head} ...)' used outside its parent form"
    AddMsg m, "vla-operator-in-statement-position", 5, "VLA", "'({op} ...)' is an expression, not a statement - use its value, as in (set! x ({op} ...))"
    AddMsg m, "vla-keyword-misuse", 5, "VLA", "{msg}"
    AddMsg m, "vla-return-outside-function", 5, "VLA", "(return <value>) is only valid inside a function"
    AddMsg m, "vla-tco-arity", 5, "VLA", "tail call to '{name}' passes {given} argument(s) but it takes {declared}"
    AddMsg m, "vla-if-bad-clause", 5, "VLA", "if: expected (then ...), (elseif ...), or (else ...), got '({head} ...)'"
    AddMsg m, "vla-select-bad-clause", 5, "VLA", "select: expected (case (values...) ...) or (case-else ...), got '({head} ...)'"
    AddMsg m, "vla-decl-bad-type", 5, "VLA", "declaration of '{name}': expected a type name or (array ...), got '({head} ...)'"
    AddMsg m, "vla-array-bound-arity", 5, "VLA", "array bound: (to lower upper) needs exactly two bounds"
    AddMsg m, "vla-redim-missing-bound", 5, "VLA", "redim '{name}': at least one bound is required (ReDim a() is not legal VBA)"
    AddMsg m, "vla-type-no-members", 5, "VLA", "type '{name}': VBA requires at least one member"
    AddMsg m, "vla-enum-no-members", 5, "VLA", "enum '{name}': VBA requires at least one member"
    AddMsg m, "vla-visibility-wraps-unknown", 5, "VLA", "({vis} ...) wraps a sub, function, dim, const, type, or enum - got '({head} ...)'"
    AddMsg m, "vla-dot-needs-object-member", 5, "VLA", "(. obj member ...) needs an object and a member"
    AddMsg m, "vla-deflambda-arity", 5, "VLA", "deflambda: (deflambda name (params) [""doc""] body-expression)"
    AddMsg m, "vla-deflambda-body-not-one-formula", 5, "VLA", "deflambda '{name}': the body is ONE formula expression (got {n} forms) - statements cannot run inside a worksheet function"
    AddMsg m, "vla-deflambda-params-not-plain", 5, "VLA", "deflambda '{name}': parameters are plain names"
    AddMsg m, "vla-formula-no-named-args", 5, "VLA", "deflambda: '{tok}' - formulas have no named arguments"
    AddMsg m, "vla-formula-mod-arity", 5, "VLA", "deflambda: Excel's MOD takes two operands - (mod a b)"
    AddMsg m, "vla-formula-if-then-block", 5, "VLA", "deflambda: formula if is the three-arg spelling - (if test then-value else-value) - not the statement (then ...) blocks"
    AddMsg m, "vla-formula-if-arity", 5, "VLA", "deflambda: formula if is (if test then-value else-value)"
    AddMsg m, "vla-formula-lambda-arity", 5, "VLA", "deflambda: (lambda (params) body-expression)"
    AddMsg m, "vla-formula-lambda-params-not-plain", 5, "VLA", "deflambda: lambda parameters are plain names"
    AddMsg m, "vla-formula-is-statement", 5, "VLA", "deflambda: '({head} ...)' is a statement - a worksheet function's body is ONE formula expression"
    AddMsg m, "vla-formula-array-no-nest", 5, "VLA", "deflambda: Excel array constants do not nest - (quote ...) in a formula must be flat"
    AddMsg m, "vla-keyword-arg-missing-value", 5, "VLA", "keyword argument '{tok}' is missing its value"
    AddMsg m, "vla-interpolate-template-must-be-literal", 5, "VLA", "L-INTERPOLATE: interpolate's first argument must be a literal string template, not a computed value - got {got}"
    AddMsg m, "vla-interpolate-expected-keyword-arg", 5, "VLA", "L-INTERPOLATE: interpolate's arguments after the template must all be keyword pairs (a colon-prefixed name, then its value) - expected one at position {pos}, got a plain value"
    AddMsg m, "vla-interpolate-unclosed-hole", 5, "VLA", "L-INTERPOLATE: interpolate template has an unclosed hole - an opening brace needs a matching closing brace before the template ends; double a brace to use it as a literal character"
    AddMsg m, "vla-interpolate-empty-hole-name", 5, "VLA", "L-INTERPOLATE: interpolate template has an empty hole - every hole needs a name between its braces"
    AddMsg m, "vla-interpolate-unknown-key", 5, "VLA", "L-INTERPOLATE: interpolate template references '{key}', which was never given as a keyword argument"
    AddMsg m, "vla-interpolate-unused-argument", 5, "VLA", "L-INTERPOLATE: interpolate was given the keyword argument '{key}', but it is never used as a hole in the template"
    AddMsg m, "vla-operator-needs-two-operands", 5, "VLA", "operator '{op}' needs at least two operands"
    AddMsg m, "vla-name-no-plain-letters", 5, "VLA", "'{value}' has no plain letters or digits once its accented characters are converted - give it a name with at least one a-z letter in it"

    ' VLA.4 - the formula syntax: VLA.bas's FormulaSyntaxWrite, the
    ' expander's formula-expand, and vla-lang's formula_syntax. The two
    ' vla-formula-read- ids are raised by no VBA site: the reader is
    ' vla-lang's alone, as Excel reads the add-in's formulas itself.
    AddMsg m, "vla-formula-atom-unspelled", 5, "VLA", "formula: '{tok}' is not a number, a truth value, a reference or a name a formula can spell"
    AddMsg m, "vla-formula-numeral-unspelled", 5, "VLA", "formula: '{tok}' is a number a formula does not spell - write it in decimals, such as 255 or 1.5e3"
    AddMsg m, "vla-formula-head-not-a-function", 5, "VLA", "formula: '{head}' cannot name a function - a function's name is letters, digits, . and _, beginning with a letter"
    AddMsg m, "vla-formula-head-refused", 5, "VLA", "formula: '({head} ...)' is a form of a program, which no formula has - a formula is one expression of values, references, operators and function calls"
    AddMsg m, "vla-formula-arity", 5, "VLA", "formula: ({head} ...) takes {want}, got {n}"
    AddMsg m, "vla-formula-unsupported", 5, "VLA", "formula: {construct} is not in this version's formula syntax"
    AddMsg m, "vla-formula-not-called-in-place", 5, "VLA", "formula: Excel calls nothing in place that {head} answers - bind it with let first and call the name, (let f ({head} ...) (funcall f ...))"
    AddMsg m, "vla-formula-lambda-params", 5, "VLA", "formula: a lambda's parameters are names, got '{tok}'"
    AddMsg m, "vla-formula-ref-invalid", 5, "VLA", "formula: (ref ...) names one reference from a sheet and an address, such as (ref ""Data"" ""B2"") - '{text}' is not one"
    AddMsg m, "vla-formula-text-too-long", 5, "VLA", "formula: a text in a formula holds at most 255 characters, Excel's own limit - this one holds {n}"
    AddMsg m, "vla-formula-expand-arity", 5, "VLA", "formula-expand: takes one expression, got {n}"
    AddMsg m, "vla-formula-expand-nested", 5, "VLA", "formula-expand: one inside another would write the inner formula as a text - write the inner expression itself, and a verb meant to stand inside an expression as an expression macro over self"
    AddMsg m, "vla-formula-read-malformed", 5, "VLA", "formula text: {what}, so it is not a formula"
    AddMsg m, "vla-formula-read-unsupported", 5, "VLA", "formula text: Excel reads {construct}, and this version's formula syntax does not yet"
    ' VLA.5 - the loop at expand time, (each (name list) form ...) and
    ' (each-index (index name list start) form ...), and assoc-expand, a
    ' piece found by its head: each refusal names its form, and a name or a
    ' list the author wrote.
    AddMsg m, "vla-each-shape", 5, "VLA", "{op}: write ({op} {binding} form ...): the binding a list of that shape, its names symbols, and at least one form after it"
    AddMsg m, "vla-each-name-reserved", 5, "VLA", "{op} '{word}': '{word}' is the {desc} and cannot be a name {op} binds"
    AddMsg m, "vla-each-name-bound", 5, "VLA", "{op}: '{word}' is already a name in this template - give the name {op} binds a word of its own"
    AddMsg m, "vla-each-list-a-call", 5, "VLA", "{op}: the list to walk is a call of the macro '{head}', which does not expand where a list is walked - give the list itself, quoted or as a parameter"
    ' VLA.16 - a list of names where a loop's name stands, each bound to its
    ' part of the element: an element read by them that is no list of as
    ' many parts, shown with the names.
    AddMsg m, "vla-each-entry-shape", 5, "VLA", "{op}: the names {names} read each entry as a list of {n}, a part for each name, and the entry {entry} is {held}"
    AddMsg m, "vla-expand-expected-list", 5, "VLA", "{op}: expected a list, got '{value}'"
    AddMsg m, "vla-assoc-expand-entry", 5, "VLA", "assoc-expand: an entry is a list with a head, got '{value}'"
    ' VLA.6 - a name at expand time, (define name form), binding the forms of
    ' the source after its own; and the reading of one reference on a sheet
    ' that the formula syntax's last and the walk's sheet-expand and
    ' range-expand share: each refusal names the word or the reference the
    ' author wrote.
    AddMsg m, "vla-define-shape", 5, "VLA", "{head}: write ({head} name form), a name and the one form it stands for - got {form}"
    AddMsg m, "vla-define-name-reference", 5, "VLA", "{head} '{word}': '{word}' reads as {what}, and a {head} gives a reference a word of its own, such as stop"
    AddMsg m, "vla-define-name-reserved", 5, "VLA", "{head} '{word}': '{word}' is {desc}, and a {head} binds a word of the source's own"
    AddMsg m, "vla-define-name-taken", 5, "VLA", "{head} '{word}': '{word}' is {what} in this source - a word names one thing"
    AddMsg m, "vla-define-not-a-statement", 5, "VLA", "{head} '{word}': a {head} stands as a form of the source, or as a statement of a begin that stands as one, and never inside another form or a formula"
    ' VLA.8 - a function at expand time, its definition, its call and its
    ' working-out, and let-expand, a value bound for one form: each refusal
    ' names the function or the form the author wrote.
    AddMsg m, "vla-defexpand-shape", 5, "VLA", "defexpand: write (defexpand (name parameter ...) form), a name, its parameters and the one form it computes - got {form}"
    AddMsg m, "vla-defexpand-name-reference", 5, "VLA", "defexpand '{word}': '{word}' reads as {what}, and a function's name is a word of its own, such as numbers"
    AddMsg m, "vla-defexpand-name-reserved", 5, "VLA", "defexpand '{word}': '{word}' is {desc}, and a function's name is a word of the source's own"
    AddMsg m, "vla-defexpand-name-taken", 5, "VLA", "defexpand '{word}': '{word}' is {what} in this source - a word names one thing"
    AddMsg m, "vla-defexpand-piece", 5, "VLA", "defexpand '{name}': {value} declares a named piece, and a function takes none - its arguments are values, so a call could not tell a piece from a call of another function"
    AddMsg m, "vla-defexpand-rest", 5, "VLA", "defexpand '{name}': '&' is followed by one rest parameter, the last"
    AddMsg m, "vla-defexpand-param-twice", 5, "VLA", "defexpand '{name}': '{word}' is declared twice"
    AddMsg m, "vla-defexpand-body", 5, "VLA", "defexpand '{name}': a function's body is one form, its value, and this one holds {n}"
    AddMsg m, "vla-defmacro-name-taken", 5, "VLA", "defmacro '{name}': '{name}' is a function's name in this source - a word names one thing"
    AddMsg m, "vla-function-arity", 5, "VLA", "function '{name}' expects {n} argument(s), got {given}"
    AddMsg m, "vla-function-arity-min", 5, "VLA", "function '{name}' expects at least {n} argument(s), got {given}"
    AddMsg m, "vla-function-fuel", 5, "VLA", "function '{name}': more than {limit} calls working out one value (a function that never stops calling?)"
    AddMsg m, "vla-function-depth", 5, "VLA", "function '{name}': calls nested more than {limit} deep - a call that is the function's value, its body, a chosen branch or a let-expand's form, loops and nests none"
    AddMsg m, "vla-let-expand-shape", 5, "VLA", "let-expand: write (let-expand ((name value) ...) form ...): each binding a name and its value, and at least one form after them"
    AddMsg m, "vla-let-expand-value-forms", 5, "VLA", "let-expand: where its value is read it holds one form, and this one holds {n}"
    ' VLA.11 - a macro defined once in a compile, and a parameter, a define
    ' whose value a door may give: each refusal names the word, and a door's
    ' the value it gave.
    AddMsg m, "vla-defmacro-twice", 5, "VLA", "defmacro '{name}': '{name}' is defined already{loc} - a word names one thing, and a value a door changes is a (parameter ...)"
    AddMsg m, "vla-parameter-given-twice", 5, "VLA", "parameter '{word}': a door gives it a value twice, and a parameter takes one"
    AddMsg m, "vla-parameter-kind", 5, "VLA", "parameter '{word}': the door gives {value}, {kind}, where the source's value is {default}, {wants} - a door's value is of its parameter's kind"
    AddMsg m, "vla-parameter-undeclared", 5, "VLA", "parameter '{word}': a door gives it a value, and no (parameter {word} ...) of the source declares it"
    ' VLA.11, its second slice - a binder's word where substitution never
    ' replaces one, a list's head, and call-expand, the call through a word.
    AddMsg m, "vla-name-at-a-head", 5, "VLA", "{form}: '{word}' stands at the head of {list}, where {what} is never replaced - give it another name to write the word itself there, write (call-expand {word} ...) to call what it holds, or (list {word} ...) to build a list headed by it"
    AddMsg m, "vla-call-expand-shape", 5, "VLA", "call-expand: write (call-expand word argument ...), the word naming what is called and its arguments - got {form}"
    AddMsg m, "vla-call-expand-not-a-word", 5, "VLA", "call-expand: {value} is no word, and call-expand calls what a word names"
    AddMsg m, "vla-formula-word-free", 5, "VLA", "formula: '{word}' in {text} is no reference, and no lambda or let around it names it - write the reference it stands for, or {ref} for one of Excel's names"
    AddMsg m, "vla-formula-name-taken", 5, "VLA", "formula: {binder} '{word}' is {what} - a word names one thing, so the formula's own name needs another"
    AddMsg m, "vla-define-used-in-its-form", 5, "VLA", "'{word}' is used in the form of the source that defines it, where it is not yet a name - a {head} binds the forms after its own"
    AddMsg m, "vla-define-cycle", 5, "VLA", "{head} '{word}': the words {ring} stand for one another in a ring - a {head} names a form that does not come back to it"
    AddMsg m, "vla-reference-no-sheet", 5, "VLA", "{op}: '{value}' names no sheet, and a formula does not know the sheet it will stand on - write the reference with its sheet, such as Input!B5"
    AddMsg m, "vla-reference-expected", 5, "VLA", "{op}: expected {want}, such as Input!B5 or (ref ""Q1 Data"" ""A1""), got '{value}', {what}"
    AddMsg m, "vla-formula-last-twin", 5, "VLA", "last: '{value}' is a twin already, and a twin has none - (last X) takes the reference X itself"
    ' VLA.15 - a name where an address stands: a whole column or row where a
    ' form needs a cell or the other axis, the reference and what the form
    ' takes named.
    AddMsg m, "vla-reference-whole-line", 5, "VLA", "{op}: '{value}' is a whole {line}, and {op} takes {want}"
    ' VLA.10 - the fill's own place as a word, and a reference moved.
    AddMsg m, "vla-self-free", 5, "VLA", "self: nothing reads it here - self is the place a verb writes, and it stands only inside (bind-expand ((self reference)) form ...), which a verb writes around its row"
    AddMsg m, "vla-self-in-a-primitive", 5, "VLA", "{op} takes its arguments as data, and self is read only where a form stands as an expression - write the words over it, such as (offset-expand self rows columns), or (range-expand self) where a row's field wants its address"
    AddMsg m, "vla-bind-expand-shape", 5, "VLA", "bind-expand: write (bind-expand ((word reference) ...) form ...), a list of bindings, each a word and the one cell it stands for, and at least one form after it - got {form}"
    AddMsg m, "vla-bind-expand-word", 5, "VLA", "bind-expand: '{word}' {what} - a word names one thing, so give the place a word of its own"
    AddMsg m, "vla-bind-expand-not-a-cell", 5, "VLA", "bind-expand: {word} is one cell on a sheet, and '{value}' is {what} - a fill binds its first cell, (first-cell-expand reference)"
    AddMsg m, "vla-offset-expand-arity", 5, "VLA", "offset-expand: write (offset-expand reference rows columns), or (offset-expand reference rows columns height width) - got {n} argument(s)"
    AddMsg m, "vla-offset-expand-size", 5, "VLA", "offset-expand: a height and a width are whole numbers from 1, got '{value}'"
    ' VLA.22 - a refusal a source raises: its own words, whole; the
    ' primitive given no piece; and pieces that come to no words.
    AddMsg m, "vla-refuse-expand", 5, "VLA", "{words}"
    AddMsg m, "vla-refuse-expand-arity", 5, "VLA", "refuse-expand expects at least 1 argument, got 0"
    AddMsg m, "vla-refuse-expand-empty", 5, "VLA", "refuse-expand: its pieces come to no words - a refusal says what is wrong, so give it a text that does"
    ' VLA.23 - a binder's name written as the word of a bind-expand's binding,
    ' refused where the binder is read: the binding form, the word, the binding
    ' and what binds the word.
    AddMsg m, "vla-bind-expand-word-a-name", 5, "VLA", "{form}: '{word}' is the word of bind-expand's binding {list}, where {what} is never replaced - give it another name to bind that word itself, or compute the bindings to bind the word it holds, (bind-expand (list (list {word} reference)) form ...)"

    ' CO.4 - the one refusal grammar semantic versioning needs. A
    ' version that cannot be read is never treated as satisfied AND
    ' never quietly treated as unmet: either alone would hide the typo
    ' that caused it. Names the shape wanted, not just the value
    ' rejected (LX.8's doctrine).
    AddMsg m, "vla-version-malformed", 5, "VLA", "'{value}' is not a version this build can compare. A version is three whole numbers separated by dots, like 0.5.1 - MAJOR.MINOR.PATCH (SD-14). A suffix such as '-beta' is not read here. Fix the version text: a version that cannot be read is never treated as satisfied."

    ' PROLOG.1 - VLA_Unify.bas's own refusal: a malformed glued-slot
    ' atom (two embedded slots in one atom) is a template/program-
    ' authoring defect regardless of which DSL is calling, so this
    ' module owns the wording directly rather than deferring it to each
    ' caller the way VLA_Relation's own LAYER 0.5 functions do. Replaces
    ' the former "english-render-glue-multiple-slots" (VLA_English.bas's
    ' own UnifyForm raised it directly before this item hoisted the
    ' check into the shared walker) - no caller raises the old id
    ' anymore.
    AddMsg m, "unify-glue-multiple-slots", 5, "VLA-Unify", "'{atom}' glues more than one slot into a single atom - not supported yet"
    AddMsg m, "prolog-occurs-check", 5, "VLA-Unify", "variable {var} can't bind to a term that contains itself - that would build an infinite term, which can never render, spill to a worksheet, or be audited"

    ' PROLOG.3/PROLOG.4 - VLA_Prolog.bas's own refusals: parse-time shape
    ' checks for (fact ...)/(rule ...)/(query ...) forms, cross-
    ' definition arity consistency (DATALOG's own RecordArity precedent,
    ' repeated - see VLA_Prolog.bas's own header for why this is a
    ' deliberate small duplication, not a missed hoist), the resolution-
    ' step ceiling (PROLOG.4's own termination guarantee - PROLOG has
    ' none by construction, unlike DATALOG's provably-terminating
    ' fixpoint), and the worksheet-facing signature's own stated limit
    ' (table-sourced facts are PROLOG.6's job, not yet built - a table
    ' argument passed before then is refused by name, never silently
    ' ignored).
    AddMsg m, "prolog-top-form-not-a-list", 5, "VLA-Prolog", "expected a form like (fact ...), (rule ...), or (query ...), but found something else."
    AddMsg m, "prolog-top-form-empty", 5, "VLA-Prolog", "found an empty () where a top-level (fact ...)/(rule ...)/(query ...) form was expected."
    AddMsg m, "prolog-top-form-bad-head", 5, "VLA-Prolog", "a top-level form's own head must be a plain word (fact/rule/query), not a nested form or a quoted string."
    AddMsg m, "prolog-unknown-top-form", 5, "VLA-Prolog", "'{head}' isn't a form PROLOG recognizes at the top level - only (fact ...), (rule ...), and (query ...) are supported."
    AddMsg m, "prolog-atom-not-a-list", 5, "VLA-Prolog", "expected a predicate form like (name arg1 arg2 ...) in {context}, but found something else."
    AddMsg m, "prolog-atom-empty", 5, "VLA-Prolog", "found an empty () where a predicate form was expected, in {context}."
    AddMsg m, "prolog-predicate-name-not-symbol", 5, "VLA-Prolog", "a predicate's name must be a plain word, in {context} - not a nested form or a quoted string."
    AddMsg m, "prolog-fact-bad-shape", 5, "VLA-Prolog", "(fact ...) takes exactly one predicate form, like (fact (parent tom bob))."
    AddMsg m, "prolog-fact-has-variable", 5, "VLA-Prolog", "predicate '{predicate}' in a (fact ...) has a variable ({var}) - facts must be fully ground; a variable only ever belongs in a (query ...)."
    AddMsg m, "prolog-rule-needs-body", 5, "VLA-Prolog", "(rule ...) needs a head plus at least one body predicate, like (rule (grandparent X Z) (parent X Y) (parent Y Z)) - a head with no body at all is just a fact, so write it as (fact ...) instead."
    AddMsg m, "prolog-arity-mismatch", 5, "VLA-Prolog", "predicate '{predicate}' is used with {a} argument(s) in one place and {b} in another - every use of one predicate must have the same arity."
    AddMsg m, "prolog-query-bad-shape", 5, "VLA-Prolog", "(query ...) needs at least one predicate form, like (query (parent tom X))."
    AddMsg m, "prolog-query-missing", 5, "VLA-Prolog", "this program has no (query ...) - PROLOG needs exactly one, naming what to answer."
    ' TER-8: text with no form at all, which VLA.bas's reader used to refuse
    ' as VBA's own "Subscript out of range".
    AddMsg m, "prolog-clauses-empty", 5, "VLA-Prolog", "the clauses text is empty, or holds only comments, so PROLOG has nothing to read - if the formula reads a cell or a range, check that it holds the clauses. A program needs at least a (query ...), like (fact (p a)) (query (p X))."
    AddMsg m, "prolog-query-ambiguous", 5, "VLA-Prolog", "this program has {count} (query ...) forms - PROLOG needs exactly one."
    ' PROLOG.28: an Excel cell holds at most 32,767 characters. Before the
    ' work budget was sized for real Tables a findall bag stayed under
    ' ~118 elements; now a bag of every row is an ordinary result, and one
    ' rendered into a cell can be longer than the cell.
    ' PROLOG.28: a list is a chain of cons cells, and VBA releases such a
    ' chain recursively - measured (archive/VLA_Diag3.bas): 5,000 cells drop
    ' cleanly, 8,000 raise "Out of stack space" on the way out. The budget
    ' is on what a query GATHERS, never on what it reads, so the message
    ' says so and points at the engine that has no such limit.
    AddMsg m, "prolog-list-ceiling", 5, "VLA-Prolog", "{form} tried to gather {count} things into one list, and PROLOG gathers at most {max} into one - reading a Table of any size is fine, it is holding it all in one value that is not. Ask it as a DATALOG question instead, which counts a set of any size."
    AddMsg m, "prolog-value-too-long-for-a-cell", 5, "VLA-Prolog", "the answer for {var} is {length} characters long, and an Excel cell holds at most 32,767 - ask for its length with (length ...), or ask for the rows one at a time instead of gathering them into one list."
    ' PROLOG.28: `prolog-step-ceiling` ("this query took more than {steps}
    ' resolution steps without finishing, which is almost certainly a rule
    ' that recurses...") is retired - one budget was doing two jobs, and its
    ' text blamed a runaway rule for every big Table too. Removed outright,
    ' the `prolog-cut-not-yet-supported` precedent below: no code path can
    ' raise it. Its two successors each say only what is true of them.
    ' DEPTH names all three honest causes, because a chain of data deeper
    ' than the budget is not a runaway rule either, and points at DATALOG,
    ' which follows a chain of any depth.
    AddMsg m, "prolog-depth-ceiling", 5, "VLA-Prolog", "this query went more than {depth} rules deep without finishing. That is a rule that calls itself without ever getting closer to a fact, data that loops back on itself (A to B to C and back to A), or a chain deeper than PROLOG follows - a DATALOG question answers a chain of any depth, and never loops."
    ' WORK: a large Table, or a join of several, spends it - never a
    ' runaway rule, which reaches the depth ceiling first.
    AddMsg m, "prolog-work-ceiling", 5, "VLA-Prolog", "this query tried more than {work} facts and rules without finishing. That is how much SEARCHING one question may do, never how large a Table may be: reading a Table spends one try per row, and joining two spends one per pair, so this is a large Table or a join of several - never a runaway rule. Put a quoted value where the query has an unknown, so there is less to try, or ask it as a DATALOG question, which joins large Tables without trying every pair."

    ' PROLOG.5.1 - `is`/arithmetic. `is`/`not`/`findall`/`!` are reserved
    ' words - forward-declared for PROLOG.5.2-5.4 too, even though only
    ' `is` is built this item, so a knowledge base written against 5.1
    ' alone can never be silently broken once the other three ship.
    ' PROLOG.7 extends the same list, and this text with it: the six
    ' comparison operators are reserved on the identical precedent. A
    ' message that still enumerated only four would be quietly wrong about
    ' which names it had just refused, which is the same class of
    ' confidently-wrong answer the {form} rewrite above exists to remove.
    ' PROLOG.18 adds the seven text goals and eight alias spellings, and
    ' corrects the number-type clause, which still said those names were
    ' "refused until PROLOG tells one kind of number from another" after
    ' PROLOG.17 had settled that it never will.
    ' PROLOG.19 adds the impure goals on a line of their own - the names
    ' refused for good because a formula must answer from what it is
    ' given - and phrases that family with NO count: it has more names
    ' than check_prolog_reserved_names.ps1's rule B can read as a word.
    ' WRITTEN ACROSS CONTINUATION LINES, and it has to be: the VBA editor
    ' holds a physical line to 1023 characters and splits a longer one on
    ' import into a syntax error that stops the whole project compiling.
    ' This entry was 1004 characters at v0.5.5 and PROLOG.18 took it to
    ' 1196; the owner's compile caught it. One clause per line, so the next
    ' item that adds a family adds a line. check_prolog_reserved_names.ps1
    ' joins the pieces before reading them, and its rule F holds every line
    ' of this file to the limit.
    AddMsg m, "prolog-reserved-predicate-name", 5, "VLA-Prolog", "'{name}' is a reserved word in PROLOG (is/not/findall/!/between/list/or/if, the six comparisons < > =< >= =:= =\=, the four term-matching goals = \= == \==, " & _
        "the ten type tests var? nonvar? atom? number? atomic? compound? callable? is-list? ground? whole?, the six list goals length member nth append reverse sum-list, " & _
        "the ten text goals atom-length atom-concat sub-atom atom-number upcase-atom downcase-atom atomic-list-concat text-starts-with text-ends-with text-contains, " & _
        "the nine ISO spellings var nonvar atom number atomic compound callable is_list ground - reserved only so PROLOG can point you at the question-mark form instead of failing silently - " & _
        "the four number-type names integer? float? integer float, reserved and refused because PROLOG has one kind of number, " & _
        "the fourteen alias spellings is-list is_list? sum_list whole atom_length atom_concat sub_atom atom_number upcase_atom downcase_atom atomic_list_concat text_starts_with text_ends_with text_contains, reserved only so PROLOG can point you at the spelling it does use, " & _
        "the impure goals assert asserta assertz retract retractall abolish write writeln print nl format writeq write_canonical write-canonical write_term write-term read read_term read-term consult halt b_setval b-setval b_getval b-getval nb_setval nb-setval nb_getval nb-getval gensym random random_between random-between random_member random-member random_permutation random-permutation get_time get-time, refused for good because a formula must answer from what it is given and nothing else, " & _
        "and the two control spellings -> \+, reserved the same way so PROLOG can point you at the word it writes instead) and can't be used as a predicate name in a (fact ...) or (rule ...)."
    ' `prolog-cut-not-yet-supported` (PROLOG.5.1-5.3-era: "cut (!) isn't
    ' supported yet.") is retired at PROLOG.5.4 - cut is real now, no
    ' code path can raise it anymore, and this project's own precedent
    ' (`unify-glue-multiple-slots`, replacing the former
    ' `english-render-glue-multiple-slots`, this file's own header above)
    ' is to remove a superseded id from the catalogue outright rather
    ' than keep an unreachable entry around.

    ' PROLOG.5.2 - negation-as-failure (`not`). Only the malformed-shape
    ' refusal is new; a malformed inner Goal (a bare non-! atom - a bare
    ' ! is legal from PROLOG.5.4 onward, real Prolog's own opaque-cut
    ' rule) reuses prolog-atom-not-a-list directly via ValidateBodyItem's
    ' own recursive call, rather than inventing a not-specific twin.
    AddMsg m, "prolog-not-bad-shape", 5, "VLA-Prolog", "(not ...) needs exactly one argument - the goal to negate, like (not (likes bob pizza))."

    ' PROLOG.5.3 - findall. Only the malformed-shape refusal is new; a
    ' malformed inner Goal reuses whatever ValidateBodyItem's own
    ' recursive call would already raise for it (the same reuse `not`
    ' already established).
    AddMsg m, "prolog-findall-bad-shape", 5, "VLA-Prolog", "(findall ...) needs exactly three arguments - a template, a goal, and a target list, like (findall X (likes bob X) Bag)."
    AddMsg m, "prolog-is-bad-shape", 5, "VLA-Prolog", "(is ...) needs exactly two arguments - a target and an arithmetic expression, like (is Total (+ X Y))."

    ' PROLOG.14 - disjunction and if-then-else. Two shape refusals, each
    ' naming its own form, so neither is {form}-templated: unlike the
    ' comparison/type-test/list families there are only two forms here and
    ' they do not share an arity rule, so one shared text could not say
    ' anything useful about either. A malformed BRANCH is not their
    ' business - ValidateBodyItem recurses into each one, so a bad branch
    ' reuses whatever refusal it earns on its own, the reuse `not` and
    ' `findall` already established.
    AddMsg m, "prolog-or-bad-shape", 5, "VLA-Prolog", "(or ...) needs at least two goals to choose between, like (or (parent X) (guardian X)) - one alternative on its own is almost always a branch that was deleted by mistake. PROLOG writes disjunction as (or ...) rather than the ';' real Prolog uses, because a ';' here starts a comment that runs to the end of the line."
    AddMsg m, "prolog-if-bad-shape", 5, "VLA-Prolog", "(if ...) needs a condition and a then-goal, and may take an else-goal after them - like (if (member X L) (found X) (missing X)), or (if (member X L) (found X)) with no else. PROLOG has no else-if chain: write a further (if ...) as the else-goal."

    ' PROLOG.14 - the ISO control spellings. ONE id for both, so it is
    ' {form}/{fixed}-templated exactly like its type-test sibling above and
    ' is held to that by tools/check_prolog_form_attribution.ps1, whose
    ' multi-form baseline this id joins. The ';' sentence is carried here
    ' deliberately: ';' can never be reserved (VLA.Tokenize eats it as a
    ' comment before any reader sees it), so the only place its guidance
    ' can reach an author is the refusal for the arrow they typed beside
    ' it.
    AddMsg m, "prolog-control-iso-spelling", 5, "VLA-Prolog", "{form} is how real Prolog spells this; PROLOG writes {fixed} instead, with the control word first like every other form here. Note that ';' cannot separate alternatives in PROLOG at all - it starts a comment that runs to the end of the line, so a ';' in a rule body quietly changes the rule rather than splitting it."

    ' PROLOG.7 - the six comparison goals. ONE id for all six, not a
    ' sibling each: the shape rule is identical, so six texts would be six
    ' chances to drift. It is {form}-templated for the same reason the
    ' arithmetic refusals above are - it serves six forms and cannot know
    ' which one is running - and is pinned by the same script, which reads
    ' its own second baseline list for ids that serve more than one form
    ' without being raised from inside the shared evaluator.
    ' `prolog-is-bad-shape` (above) and its not/findall siblings stay
    ' form-SPECIFIC and correctly so: each is raised by exactly one arm,
    ' about exactly one form, and can therefore name it.
    AddMsg m, "prolog-comparison-bad-shape", 5, "VLA-Prolog", "{form} needs exactly two arguments - the two numbers to compare, like (> Salary 80000)."
    ' PROLOG.8 - the four term-matching goals, on the identical terms: ONE
    ' id for all four, {form}-templated because it serves four forms and
    ' cannot know which is running, and carried in the same script's own
    ' multi-form baseline. Kept SEPARATE from the comparison id above even
    ' though both say "exactly two arguments": what the two arguments ARE
    ' differs, and that is the part a user who got the shape wrong needs.
    ' A comparison's operands are NUMBERS - arithmetic expressions the
    ' evaluator will reduce to two Doubles - whereas these four take any
    ' two TERMS at all, atoms and compounds included, and never evaluate
    ' them. Folding the two into one message would have to drop that
    ' distinction to stay true of both, which would make it useless to
    ' both.
    AddMsg m, "prolog-unification-bad-shape", 5, "VLA-Prolog", "{form} needs exactly two arguments - the two terms to match, like (= X 1)."
    ' PROLOG.9 - the type tests, the widest fan-out of the three: ONE
    ' id for every one of them, {form}-templated for the same reason and
    ' carried in the same script's own multi-form baseline (added to it
    ' BEFORE this message existed, so the check failed on it until it
    ' did). PROLOG.15 took the family from six to nine and this text did
    ' not have to move, which is what taking the form from the caller is
    ' for. Kept
    ' separate from both ids above on the identical reasoning: these take
    ' ONE argument rather than two, and what that argument is - any term
    ' at all, classified rather than compared or evaluated - is exactly
    ' what a user who wrote (atom X Y) needs told.
    AddMsg m, "prolog-type-test-bad-shape", 5, "VLA-Prolog", "{form} needs exactly one argument - the term to classify, like (number? Salary)."
    ' PROLOG.9 - the BARE ISO spellings. This engine writes a type
    ' test with a trailing question mark, the convention VLA's own macro
    ' layer already uses for null?/eq?/equal?, so a Prolog author's first
    ' instinct - (atom X) - would otherwise be an unknown predicate, and
    ' an unknown predicate in PROLOG is a SILENT dead end: no rows, no
    ' explanation. One id for every one of them, {form}-templated for the
    ' same reason its five siblings above are, and carried in the same
    ' script's multi-form baseline. It is the only refusal in this module
    ' whose entire job is to name a spelling.
    '
    ' PROLOG.15: the text said "all six of them end in a question mark"
    ' and there are nine. A count word standing in prose is a hand count,
    ' and this one sat where NO check could see it - rule B of
    ' tools/check_prolog_reserved_names.ps1 reads
    ' prolog-reserved-predicate-name and nothing else. Rewritten with no
    ' count at all rather than with a corrected one, which is the only
    ' version that cannot go stale again.
    AddMsg m, "prolog-type-test-iso-spelling", 5, "VLA-Prolog", "{form} isn't how PROLOG spells this type test - every one of them ends in a question mark, so write {fixed} instead, like (number? Salary)."
    ' PROLOG.15 - the two number-type tests this engine cannot honestly
    ' answer, and the ONE id that refuses all four of their spellings.
    '
    ' PROLOG has only Doubles. NumberToTerm is Trim$(Str$(v)), so 3.0 and
    ' 3 are the SAME ground atom "3" and no amount of looking at a term
    ' can recover which one was meant. So (integer? X) could only ever be
    ' answered as "is this number whole-valued", which is a question about
    ' a VALUE wearing the name of a question about a TYPE - and ISO's own
    ' float(3.0) is TRUE where that reading says FALSE. Shipping it would
    ' mint a name whose meaning PROLOG.17 then has to BREAK.
    '
    ' Reserved AND dispatched, PROLOG.9's own bare-ISO shape and
    ' PROLOG.21's own `list` shape: the alternative is a silent dead end
    ' for the name a Prolog author reaches for first. All four spellings
    ' land here in ONE hop rather than being bounced through the
    ' question-mark refusal first, which is why integer and float are in
    ' this table and not in TypeTestIsoSpellingFor.
    '
    ' {fixed} names the question-mark form deliberately, even though it
    ' refuses too: a reader who typed (integer X) learns BOTH that the
    ' spelling here has a question mark and that the test is not
    ' available, in one message instead of two.
    AddMsg m, "prolog-type-test-number-type", 5, "VLA-Prolog", "{form} isn't available: PROLOG has one kind of number, so nothing here tells an integer from a float - 3 and 3.0 are the same value here, and that is settled rather than pending. Ask (number? X) for 'is this a number at all', or (whole? X) for 'is this a number with no fractional part' - the question {fixed} was reaching for, under a name that promises no type. {fixed} stays reserved, and so does the spelling without the question mark, so a program you write today keeps working."
    ' PROLOG.15's alias follow-up - the NEAR-MISS spellings of a name that
    ' does exist. `is-list`, `is_list?` and `sum_list` are each one small
    ' slip away from a real predicate, and an unknown predicate in PROLOG
    ' is a SILENT dead end, so without this the slip costs a user an empty
    ' result and no explanation.
    '
    ' ONE id for all three, {form}-templated, though unlike its siblings
    ' the forms it serves do not even share a FAMILY: two are type tests
    ' and one is a list goal. That is exactly why it cannot name a form in
    ' its own text, and why the text below explains the two SPELLING RULES
    ' rather than anything about what the predicate does - the rules are
    ' the only thing all three misses have in common.
    '
    ' The class is closed and mechanically derived rather than a list of
    ' names someone thought of: swap hyphen for underscore, or drop a
    ' trailing question mark, over the reserved set. See AliasSpellingFor.
    AddMsg m, "prolog-alias-spelling", 5, "VLA-Prolog", "{form} isn't how PROLOG spells this - write {fixed} instead. PROLOG joins the words of a name with a hyphen rather than an underscore, and ends a name that ASKS something with a question mark."
    ' PROLOG.19 - the IMPURE GOALS, refused for good: the goals whose
    ' answer would depend on something other than their arguments and the
    ' program text, or that would do something other than bind. A formula
    ' in a cell must be a function of what it is given - Excel recalculates
    ' it whenever and as often as it likes - and these break that in five
    ' different ways, so there are five refusals, each saying its own
    ' reason and what to do instead. Reserved AND dispatched, the shape
    ' TypeTestDeferredFor set: the name is reached, and what reaching it
    ' does is teach. Each serves several spellings (hyphen twins
    ' included) from one raise site, VLA_Prolog.RefuseImpureGoal, so each
    ' takes {form} from the caller and is registered in
    ' tools/check_prolog_form_attribution.ps1's multi-form baseline, where
    ' all five were added before the code and failed until it existed.
    '
    ' database and state are NOT condemned by recalculation on the
    ' reading that could be built here: every PROLOG() call starts again
    ' from its program text, so a fact asserted inside one call would be
    ' deterministic. They are refused because that reading is not what the
    ' names promise - in Prolog an asserted fact or a global value outlives
    ' the query, which is exactly the cross-recalculation state a formula
    ' must not have - and because, scoped to one call, the answer would
    ' depend on the ORDER goals ran rather than on the facts and rules as
    ' written. The texts say the first reason; VLA_Prolog's PROLOG.19
    ' header carries both. None of the texts carries a count.
    AddMsg m, "prolog-impure-database", 5, "VLA-Prolog", "{form} is refused for good: PROLOG never changes its own facts and rules while it answers. Excel recalculates a formula whenever it chooses, as often as it chooses, so a fact one run added would change the next run's answer - and since every run starts again from the program text, no other formula could ever see it. To collect answers, use (findall X Goal Bag); to count them, (length Bag N). A fact that should exist belongs in the program, or in a table you pass to PROLOG."
    AddMsg m, "prolog-impure-output", 5, "VLA-Prolog", "{form} is refused for good: a formula in a cell has nowhere to print - what PROLOG returns IS its output. To see a value, name its variable in the query and it fills a column of the result, one row per answer; to build a piece of text, use atom-concat or atomic-list-concat."
    AddMsg m, "prolog-impure-state", 5, "VLA-Prolog", "{form} is refused for good: PROLOG keeps no values between goals except in their arguments. In Prolog a value set this way outlives the query that set it, and Excel recalculates a formula whenever it chooses, as often as it chooses - so a counter or a remembered value would make the answer depend on how many times it had run. Pass the value along as an argument instead, working out the next one with is, like (is N1 (+ N 1)); to number the answers, collect them with findall and count them with length."
    AddMsg m, "prolog-impure-volatile", 5, "VLA-Prolog", "{form} is refused for good: its answer would change every time Excel recalculates, even when nothing it was given has changed, and a PROLOG answer must depend only on the program and the tables you pass it. Excel's own RAND(), RANDBETWEEN() and NOW() do this job in the open - put one in a cell of a table you pass to PROLOG, and PROLOG reads that value like any other."
    AddMsg m, "prolog-impure-outside", 5, "VLA-Prolog", "{form} is refused for good: PROLOG reads nothing but its own program text and the tables you pass it, and there is no session for it to end. Excel recalculates a formula only when something the formula names has changed, so anything read from a file or a prompt could leave the answer silently out of date. Put the data in a table and pass the table to PROLOG."
    ' PROLOG.22 - an unknown predicate refuses, before anything is solved:
    ' every predicate the query can reach, directly or through a rule, must
    ' have a fact, a rule or a table argument behind it. It used to fail
    ' silently, which under (not ...) was a confidently wrong TRUE and under
    ' findall a confidently wrong empty bag. VLA_Prolog's
    ' RefuseUnknownPredicates carries the decision and the options it was
    ' chosen over. {predicate} is the name folded, like every PROLOG name.
    AddMsg m, "prolog-unknown-predicate", 5, "VLA-Prolog", "'{predicate}' is called by this query - directly or through a rule it uses - but nothing defines it: no (fact ...), no (rule ...) and no table argument has that name, so no goal naming it could ever be proved. Check the spelling, or that its table is passed to PROLOG and named to match; if it is a built-in of another Prolog, PROLOG does not have it."
    ' PROLOG.24 - cut in parentheses. A bare ! is cut; (! ...) was a compound
    ' goal named "!" that nothing can define, and it failed silently.
    AddMsg m, "prolog-cut-not-a-form", 5, "VLA-Prolog", "cut is written on its own - a bare ! between the goals of a rule or query, like (rule (first X) (p X) !) - never in parentheses: (! ...) is not a goal PROLOG can run."
    ' PROLOG.10 - the adjudication. A text cell reading eng becomes the
    ' term ""eng, and a bare eng written in a query is a DIFFERENT term;
    ' that stays true, and this message does not change it. What changes
    ' is that comparing the two no longer answers silently - (\= D eng)
    ' succeeding on every row of a table was a confidently wrong answer.
    ' Raised ONLY from the four explicit comparison goals, never from
    ' clause matching, so a query that found a real answer is never
    ' aborted by a near-miss against some other clause; VLA_Prolog.bas's
    ' RefuseIfQuotedVersusBare carries the four reasons for that scope.
    ' {kind} is "name" or "number" because the same near-miss happens
    ' between a TEXT 42 and a NUMERIC 42, where calling 42 a name would
    ' be wrong - PROLOG.10's own open sub-question, surfacing in the
    ' wording rather than being papered over.
    AddMsg m, "prolog-quoted-versus-bare", 5, "VLA-Prolog", "the text ""{text}"" and the {kind} {text} are different things in PROLOG - a text cell keeps its quotes, so if you meant the cell's own value write it as ""{text}""."
    ' PROLOG.12 - the same mistake, found the other way round. This one is
    ' raised POST HOC, only when the whole query found nothing at all, so
    ' it opens by saying so: the user is looking at an empty result and
    ' needs to know the empty result is the symptom, not the subject.
    ' Never raised while a query is still solving, and never when it found
    ' anything, so it can only ever turn an empty answer into an explained
    ' one - it cannot break a query that works.
    AddMsg m, "prolog-quoted-versus-bare-no-rows", 5, "VLA-Prolog", "this query found no rows at all, and the likeliest reason is a quoting mismatch: the text ""{text}"" and the {kind} {text} are different things in PROLOG. A text cell keeps its quotes, so if you meant the cell's own value write it as ""{text}""."
    ' PROLOG.9 - between's own four refusals. All four name "(between
    ' ...)" in their own text, and that is CORRECT rather than the defect
    ' the {form} rewrite above removes: this form is the only caller of
    ' any of them, so naming it can never tell a user about a form they
    ' did not write. The three ids above are templated because they serve
    ' six, four and six forms respectively; these serve one.
    ' PROLOG.13 - the six list goals' own shared SHAPE refusal. The
    ' widest fan-out of any id in this module: one raise site serving
    ' length, member, nth, append, reverse and sum-list, and the first
    ' family whose members do not even agree on an arity - length,
    ' reverse and sum-list take two arguments, nth and append three. So
    ' it takes {count} from the caller as well as {form}, and naming
    ' either in its own text would be wrong five times out of six.
    ' Carried in tools/check_prolog_form_attribution.ps1's multi-form
    ' baseline, added there BEFORE this message existed, and the check
    ' failed on it until it did.
    AddMsg m, "prolog-list-bad-shape", 5, "VLA-Prolog", "{form} needs exactly {count} arguments. The six list goals are (length L N), (member X L), (nth N L X), (append A B C), (reverse L R) and (sum-list L N)."
    ' PROLOG.13 - and their shared refusal for an argument that is not a
    ' PROPER LIST. Its whole job is to teach the spelling, because a
    ' list is the one term in PROLOG whose written form a user cannot
    ' guess: there is no [a,b,c] here, since the reader treats [ ] and |
    ' as ordinary letters. So the message shows a real list rather than
    ' describing one. {form}-templated for the same reason as its
    ' sibling above, and in the same baseline.
    '
    ' It fires for a partial list - (cons a T) with T unbound - as well
    ' as for an outright non-list, deliberately. Real Prolog would solve
    ' some of those; this engine says so instead, because the
    ' alternative is a query that quietly finds nothing and cannot be
    ' told apart from one that correctly found nothing.
    ' PROLOG.21 - a list written where a GOAL belongs. The sugar expands
    ' a list in a DATA position at parse time, so a `list` functor can
    ' only reach the solver from a goal position, where a list is not a
    ' thing that can be proved. Reserved AND dispatched to this refusal,
    ' which is what lets `list` satisfy check_prolog_reserved_names.ps1's
    ' rule C honestly rather than by exemption - PROLOG.9's own
    ' bare-ISO-spelling shape, reused.
    '
    ' Names no {form}: there is exactly one form this can ever be about,
    ' so it can spell that form in its own text without ever being wrong.
    AddMsg m, "prolog-list-is-not-a-goal", 5, "VLA-Prolog", "(list ...) builds a list, it is not something PROLOG can prove - so it belongs in an argument, not where a goal goes. To ask something ABOUT a list, use a list goal: (member X L), (length L N), (nth N L X), (append A B C), (reverse L R) or (sum-list L N)."
    AddMsg m, "prolog-list-not-a-list", 5, "VLA-Prolog", "{form} needs a list, but found '{value}'. A list is built with cons and ends in nil - (cons a (cons b nil)) is the list a, b - and the empty list is written nil. A findall bag is already one."
    ' PROLOG.18 - the seven text goals, and the list refusal that points a
    ' user holding a piece of text at the goal they wanted. Every {form}-
    ' templated id here serves more than one goal from one raise site, so
    ' each names its form through the slot and never in its own text -
    ' all eight are registered in tools/check_prolog_form_attribution.ps1,
    ' where they were added before the code that raises them and failed
    ' until it existed. None carries a count of its own ("the seven text
    ' goals" lives only in prolog-reserved-predicate-name, where rule B of
    ' check_prolog_reserved_names.ps1 holds it to the table): a bare count
    ' anywhere else goes stale with nothing to catch it, PROLOG.15's
    ' finding. prolog-list-given-text keeps both phrases of
    ' prolog-list-not-a-list's own text, so a test written against that
    ' refusal still reads true of this one.
    AddMsg m, "prolog-list-given-text", 5, "VLA-Prolog", "{form} needs a list, but found the text '{value}' - for text, {fixed} is the goal that does this job. A list is built with cons and ends in nil - (cons a (cons b nil)) is the list a, b."
    AddMsg m, "prolog-text-bad-shape", 5, "VLA-Prolog", "{form} needs exactly {count} arguments. The text goals are (atom-length Text N), (atom-concat A B Whole), (sub-atom Text Before Length After Part), (atom-number Text N), (upcase-atom Text Upper), (downcase-atom Text Lower), (atomic-list-concat Parts Separator Whole), (text-starts-with Text Start), (text-ends-with Text End) and (text-contains Text Part)."
    AddMsg m, "prolog-text-unbound", 5, "VLA-Prolog", "{form} can't run yet - {need}, and {var} is still unbound. Bind it first, from a table or an earlier goal in the query."
    AddMsg m, "prolog-text-not-text", 5, "VLA-Prolog", "{form} works on text - a quoted string, a name or a number - but found '{value}', which is a compound term."
    AddMsg m, "prolog-text-not-a-number", 5, "VLA-Prolog", "{form} expected a number there but found '{value}', which isn't one - note that a text cell reading 5 is not the number 5."
    AddMsg m, "prolog-text-too-many-ways", 5, "VLA-Prolog", "{form} would have to try {count} ways of taking apart a text {length} characters long, and a whole query can try at most {max} - bind more of its arguments so it has fewer ways to try."
    AddMsg m, "prolog-text-outside-bmp", 5, "VLA-Prolog", "{form} counts characters, and '{value}' holds one that Excel stores as two - an emoji, or a letter from a rarely used script. Excel's LEN counts it as 2 and Prolog counts it as 1, so PROLOG refuses rather than guess which you meant."
    AddMsg m, "prolog-text-case-unsupported", 5, "VLA-Prolog", "{form} changes the case of Latin letters - A to Z and the accented letters of Western and Central European languages - but will not guess at '{char}' (U+{code}): either its script's case rules are not carried here, or, like the Turkish dotless i, its case depends on the language it is written in."
    AddMsg m, "prolog-text-empty-separator", 5, "VLA-Prolog", "(atomic-list-concat ...) can't split text on an empty separator - there is no one way to cut text at every nothing. Give it a separator, such as a comma; joining with an empty separator is fine."
    AddMsg m, "prolog-between-bad-shape", 5, "VLA-Prolog", "(between ...) needs exactly three arguments - a low bound, a high bound, and the value to generate or test, like (between 1 10 X)."
    ' Raised for a bound OR for a bound third argument, since the answer
    ' is the same in both cases and so is the fix: between counts, and a
    ' fractional value has no next value to count to.
    AddMsg m, "prolog-between-not-whole-number", 5, "VLA-Prolog", "(between ...) counts in whole numbers, but '{value}' isn't one."
    ' Deliberately a refusal and not a quiet failure. Answering FALSE here
    ' would be indistinguishable from an in-range miss, so a user could
    ' not tell 'out of range' from 'not the kind of thing between talks
    ' about' - and it is what keeps testing and generating the SAME
    ' relation, since testing then succeeds on exactly the values
    ' generating would produce.
    AddMsg m, "prolog-between-not-a-number", 5, "VLA-Prolog", "(between ...) generates or tests numbers, but its third argument is '{value}', which isn't one - note that a text cell reading 5 is not the number 5."
    ' The range ceiling IS the query's own work budget, not a second
    ' budget - see VLA_Prolog.bas's own PROLOG.9 header. This message
    ' exists because without it the same query stops with the work
    ' ceiling a value later, naming a budget rather than the range that
    ' spent it (before PROLOG.28, prolog-step-ceiling, which blamed a
    ' runaway rule the user did not have).
    AddMsg m, "prolog-between-range-too-wide", 5, "VLA-Prolog", "(between {low} {high} ...) would generate {count} values, and a whole query can try at most {max} - narrow the range, or bind the third argument to test one value instead of generating them all."
    ' PROLOG.7: {form}, not a hard-coded "(is ...)". These five refusals
    ' are raised by ValidateArithExpr/EvalArithTerm, which from PROLOG.7
    ' onward serve TWO callers - `(is Var Expr)` and each of the six
    ' comparison goals - so neither procedure can know which form the
    ' user actually wrote. Naming the wrong one is a confidently wrong
    ' answer, which this project holds to be worse than a crash (IN.15).
    ' The caller passes the form label it already knows; a {form}-
    ' templated text was chosen over generalized per-form siblings
    ' precisely so the two wordings cannot drift apart, the same
    ' single-source-of-truth reasoning ValidateArithExpr's own header
    ' already uses for not re-checking numeric-ness at parse time.
    ' tools/check_prolog_form_attribution.ps1 holds this mechanically:
    ' every refusal these two procedures raise must carry {form} and must
    ' not spell a form into its own text. DATALOG.6 inherits this shape
    ' for `datalog-sum-needs-one-value-variable`, whose text is
    ' `sum`-specific for the identical reason.
    ' PROLOG.17: the operator list here is held against VLA_Prolog's own
    ' ArithOpArityFor table by tools/check_prolog_arith_operators.ps1.
    ' Before that check, this text said "only +, -, *, and / are
    ' supported" and NOTHING would have noticed it going stale the moment
    ' an operator was added - the reserved-name check reads a different
    ' message and its own operator pattern matches none of these symbols.
    AddMsg m, "prolog-arith-unknown-operator", 5, "VLA-Prolog", "'{op}' isn't an arithmetic operator PROLOG recognizes inside {form} - the ones it knows are + - * / mod rem // min max ** abs sign sqrt truncate round ceiling floor."
    ' {count} carries the whole noun phrase ("two operands" / "one
    ' operand") rather than a digit, so this renders BYTE FOR BYTE as
    ' PROLOG.5.1's own text for a binary operator - which is why three
    ' long-standing assertions on "exactly two operands" did not move.
    AddMsg m, "prolog-arith-wrong-arity", 5, "VLA-Prolog", "'{op}' inside {form} needs exactly {count}, like {example}."
    AddMsg m, "prolog-arith-domain-error", 5, "VLA-Prolog", "{form} can't compute '{op}' of that value - the answer isn't a real number. The square root of a negative, or a negative raised to a fractional power, has no answer PROLOG can give."
    AddMsg m, "prolog-arith-overflow", 5, "VLA-Prolog", "{form} can't compute '{op}' of those values - the answer is larger than any number PROLOG can represent."
    AddMsg m, "prolog-arith-unbound-variable", 5, "VLA-Prolog", "{form} can't compute a value that still has an unbound variable ({var}) in it."
    AddMsg m, "prolog-arith-not-numeric", 5, "VLA-Prolog", "{form} expected a number but found '{value}', which isn't one."
    AddMsg m, "prolog-arith-divide-by-zero", 5, "VLA-Prolog", "{form} tried to divide by zero."

    ' `prolog-tables-not-yet-supported` (PROLOG.3-5.4-era: "table-sourced
    ' facts aren't supported yet...") is retired at PROLOG.6 - tables are
    ' real now, no code path can raise it anymore, the same retirement
    ' this file's own `unify-glue-multiple-slots` header already
    ' precedents.
    '
    ' PROLOG.6 - table-sourced and named-column facts. The first three
    ' mirror DATALOG's own table-argument wording exactly (VLA_Relation.
    ' TableArgResolve's own shared category codes, turned back into
    ' PROLOG's own wording by VLA_Prolog.bas's own thin TableArgName
    ' wrapper, the identical DATALOG precedent). The last three mirror
    ' DATALOG.5's own keyed-atom wording, adapted for PROLOG's own single
    ' unified "not consistently keyed" refusal - PROLOG has no separate
    ' pre-existing compound-term ban to fall back on the way DATALOG does
    ' (PROLOG allows compound-term arguments everywhere), so a malformed
    ' pair shape against a table-sourced predicate is refused here
    ' directly rather than left to a DIFFERENT check to catch.
    AddMsg m, "prolog-table-not-a-range", 5, "VLA-Prolog", "every PROLOG table argument must be a cell range - pass a reference like Employees, not a computed value."
    AddMsg m, "prolog-table-needs-a-name", 5, "VLA-Prolog", "this range has no name PROLOG can use as a predicate - make it an Excel Table (Ctrl+T) or give it a defined name, then reference that name in the formula."
    AddMsg m, "prolog-table-noncontiguous-columns", 5, "VLA-Prolog", "a table argument spanning multiple disjoint areas (a Ctrl-selected, non-contiguous range) isn't supported - select one contiguous block of the table's own columns instead."
    AddMsg m, "prolog-atom-mixed-keying", 5, "VLA-Prolog", "'{predicate}' is table-sourced, but its own arguments here aren't consistently keyed - either key every argument by its own column name, like (name Alice), or use plain positional arguments throughout, never a mix."
    AddMsg m, "prolog-unknown-column", 5, "VLA-Prolog", "'{column}' isn't a column of '{predicate}' - its own columns are: {columns}."
    AddMsg m, "prolog-keyed-column-repeated", 5, "VLA-Prolog", "'{column}' is keyed more than once in the same '{predicate}' atom - each column name may appear at most once per (predicate (col val) ...) form."

    ' DATALOG.0 - VLA_Datalog.bas's own refusals: parse-time shape
    ' checks (compound terms, malformed fact/rule/query forms), the
    ' Datalog safety condition (every head variable must appear in the
    ' body), cross-definition arity consistency, the runaway-recursion
    ' safety valve, and the worksheet-facing table-argument checks.
    AddMsg m, "datalog-compound-term", 5, "VLA-Datalog", "DATALOG doesn't allow one predicate nested inside another's argument, in {context} - write two rules instead of nesting them (this is what keeps every DATALOG() query guaranteed to finish)."
    AddMsg m, "datalog-atom-not-a-list", 5, "VLA-Datalog", "expected a predicate form like (name arg1 arg2 ...) in {context}, but found something else."
    AddMsg m, "datalog-atom-empty", 5, "VLA-Datalog", "found an empty () where a predicate form was expected, in {context}."
    AddMsg m, "datalog-predicate-name-not-symbol", 5, "VLA-Datalog", "a predicate's name must be a plain word, in {context} - not a nested form or a quoted string."
    AddMsg m, "datalog-predicate-needs-argument", 5, "VLA-Datalog", "'{predicate}' has no arguments - DATALOG predicates need at least one, e.g. (fact ({predicate} some-value)) rather than (fact ({predicate}))."
    AddMsg m, "datalog-top-form-not-a-list", 5, "VLA-Datalog", "every top-level line in a DATALOG program must be a (fact ...), (rule ...), or (query ...) form."
    AddMsg m, "datalog-top-form-empty", 5, "VLA-Datalog", "found an empty () at the top level - expected (fact ...), (rule ...), or (query ...)."
    AddMsg m, "datalog-top-form-bad-head", 5, "VLA-Datalog", "a top-level form's first word must be fact, rule, or query - not a nested form."
    AddMsg m, "datalog-fact-bad-shape", 5, "VLA-Datalog", "(fact ...) takes exactly one predicate form, like (fact (parent tom bob))."
    AddMsg m, "datalog-fact-has-variable", 5, "VLA-Datalog", "fact '{predicate}' uses '{arg}', which looks like a variable (it starts with a capital letter) - facts must be fully specific; did you mean to write a rule instead?"
    AddMsg m, "datalog-rule-needs-body", 5, "VLA-Datalog", "a (rule head ...) needs at least one body predicate after the head - a rule with no body is a fact; use (fact ...) instead."
    AddMsg m, "datalog-query-bad-shape", 5, "VLA-Datalog", "(query ...) takes exactly one thing: a relation's name, like (query indirect_report), to list its rows; one fact written out whole, like (query (route ""A"" ""D"")), to answer TRUE or FALSE; or one fact under (not ...), which may hold blanks, like (query (not (route ""A"" X))), to answer TRUE when nothing matches."
    AddMsg m, "datalog-headless-bad-shape", 5, "VLA-Datalog", "(headless) takes no arguments - write it exactly as (headless) to skip the header row and return only data rows."
    AddMsg m, "datalog-query-missing", 5, "VLA-Datalog", "add (query predicate-name) to say which relation DATALOG should return - for example (query indirect_report) - or (query (route ""A"" ""D"")) to ask whether one fact holds, or (query (not (route ""A"" X))) to ask whether nothing matches."
    ' TER-8: text with no form at all, which VLA.bas's reader used to refuse
    ' as VBA's own "Subscript out of range".
    AddMsg m, "datalog-rules-empty", 5, "VLA-Datalog", "the rules text is empty, or holds only comments, so DATALOG has nothing to read - if the formula reads a cell or a range, check that it holds the rules. A program needs at least a (query ...), like (fact (p a)) (query p)."

    ' DATALOG.9 - a query written as one fact answers TRUE or FALSE; these
    ' are the shapes it refuses, each pointing at the spelling that works.
    ' (datalog-query-not-a-symbol retired with it: a nested form is now read
    ' as an atom, and an ill-formed one gets ParseAtom's own words.)
    AddMsg m, "datalog-query-atom-has-variable", 5, "VLA-Datalog", "(query ({predicate} ...)) holds the variable '{var}', and a query written as a fact answers only TRUE or FALSE, so every value in it must be written in. To list the values '{var}' can take, put the question in a rule and query the rule by name, like (rule (answer {var}) ({predicate} ...)) (query answer)."
    AddMsg m, "datalog-query-keyed-atom", 5, "VLA-Datalog", "(query ({predicate} (column value) ...)) keys its values by column name, and a query answers TRUE or FALSE only for a fact written out whole - one value per column, in order, like (query ({predicate} value1 value2)). To ask by column name, write a rule that reads the table that way and query the rule by name."
    AddMsg m, "datalog-query-headless-answer", 5, "VLA-Datalog", "(headless) asks for rows without their header, but (query ({predicate} ...)) answers a single TRUE or FALSE, which has neither - remove (headless), or query a relation by name to get rows."
    AddMsg m, "datalog-query-ambiguous", 5, "VLA-Datalog", "found {count} (query ...) forms - DATALOG needs exactly one, naming the single relation to return."
    AddMsg m, "datalog-unknown-top-form", 5, "VLA-Datalog", "'{head}' is not a DATALOG form - expected fact, rule, or query."
    AddMsg m, "datalog-unsafe-head-variable", 5, "VLA-Datalog", "in the rule deriving '{predicate}', the variable '{var}' appears in the head but never in the body - DATALOG can't know what values it should take. Every head variable must also appear in at least one body predicate."
    AddMsg m, "datalog-arity-mismatch", 5, "VLA-Datalog", "predicate '{predicate}' is used with {a} argument(s) in one place and {b} in another - every DATALOG predicate needs one fixed number of arguments everywhere it appears."
    AddMsg m, "datalog-ground-internal", 5, "VLA-Datalog", "internal: the integer grounder was handed {detail} - OPTIMIZE builds these rules itself, so this is a Frazaro bug; please report it."
    AddMsg m, "datalog-round-ceiling", 5, "VLA-Datalog", "this DATALOG program is still deriving new facts after {rounds} rounds, which is almost certainly a mistake rather than a very large answer - check for a rule whose recursion never narrows."
    ' OPTIMIZE.1's follow-up: both of these ended at "check that the name
    ' matches" without saying what names there WERE, and that gap turned a
    ' fixture slip into an apparent engine bug twice in one live pass. The
    ' {defined} slot is a whole sentence (VLA_Datalog.DefinedNamesSentence),
    ' appended at the END on purpose: every existing assertion over these
    ' two ids matches a prefix fragment, so nothing that was pinned moved.
    AddMsg m, "datalog-query-unknown-predicate", 5, "VLA-Datalog", "(query {predicate}) names a predicate with no facts, no rule, and no matching table - check the spelling, or that the table argument's name matches. {defined}"
    AddMsg m, "datalog-unknown-predicate", 5, "VLA-Datalog", "'{predicate}' is used in a rule, but nothing defines it: no (fact ...), no rule deriving it, and no table argument has that name - so every rule reading it would silently find nothing, and an empty answer would look like ""nothing matched"". Check the spelling, or that its table is passed to DATALOG and named to match. {defined}"
    AddMsg m, "datalog-table-not-a-range", 5, "VLA-Datalog", "every DATALOG table argument must be a cell range - pass a reference like Employees, not a computed value."
    AddMsg m, "datalog-table-needs-a-name", 5, "VLA-Datalog", "this range has no name DATALOG can use as a predicate - make it an Excel Table (Ctrl+T) or give it a defined name, then reference that name in the formula."
    AddMsg m, "datalog-not-bad-shape", 5, "VLA-Datalog", "(not ...) takes exactly one predicate form, like (not (excluded X)) - not zero, and not more than one."
    AddMsg m, "datalog-negation-unsafe-variable", 5, "VLA-Datalog", "in '{predicate}' under (not ...), the variable '{var}' hasn't been given a value by any body predicate written before it - DATALOG can't evaluate a negation over a value it doesn't already know; move a predicate that binds '{var}' earlier in the rule's body."
    AddMsg m, "datalog-negation-not-stratifiable", 5, "VLA-Datalog", "predicate '{predicate}' depends on itself through a (not ...), (count ...), (sum ...), or (textjoin ...) - directly, or through a chain of rules - and DATALOG requires every one of those to be safely stratifiable (the predicate being negated or aggregated must be fully known before the rule using it can run), so a cycle running back through one can't be evaluated."
    AddMsg m, "datalog-aggregate-bad-shape", 5, "VLA-Datalog", "({form} ...) takes exactly a result variable then a predicate form, like ({form} N (weight X W))."
    AddMsg m, "datalog-aggregate-result-not-a-variable", 5, "VLA-Datalog", "({form} ...)'s first argument must be a bare variable (a word starting with a capital letter) - the name that will hold the result, not the predicate itself."
    AddMsg m, "datalog-sum-needs-one-value-variable", 5, "VLA-Datalog", "(sum ...) over '{predicate}' needs EXACTLY ONE argument left unbound (the value to add up) - found {count}. Bind every other argument to a variable from earlier in the body (the group), or a constant, and leave only the value column free."
    AddMsg m, "datalog-aggregate-result-reused", 5, "VLA-Datalog", "'{var}' is already bound earlier in this rule's body - an aggregate's own result variable must be a brand-new name, not one already in use."
    AddMsg m, "datalog-table-noncontiguous-columns", 5, "VLA-Datalog", "a table argument spanning multiple disjoint areas (a Ctrl-selected, non-contiguous range) isn't supported - select one contiguous block of the table's own columns instead."

    ' DATALOG.4 - comparison filters ((> X 50000) and the rest of the
    ' </<=/>/>=/=/<> set) and the (let Z (+ X Y)) arithmetic binding
    ' form, both new rule-body shapes.
    ' PROLOG.17: {expected} and {example} carry the whole noun phrase and
    ' the worked form, so this one message serves a binary comparison, a
    ' binary let and a UNARY let. Rendered for the binary case it
    ' reproduces DATALOG.4's own text byte for byte. The id keeps its
    ' "two-operands" name deliberately - renaming it would retire a
    ' stable id for a cosmetic reason, which SD-9 forbids.
    AddMsg m, "datalog-builtin-needs-two-operands", 5, "VLA-Datalog", "'{operator}' needs exactly {expected}, like {example} - found {count}."
    AddMsg m, "datalog-builtin-unsafe-variable", 5, "VLA-Datalog", "in '{operator}', the variable '{var}' hasn't been given a value by any body predicate written before it - a comparison, text test or arithmetic built-in can't evaluate a value it doesn't already know; move a predicate that binds '{var}' earlier in the rule's body."
    AddMsg m, "datalog-unknown-arithmetic-operator", 5, "VLA-Datalog", "'{operator}' isn't one of DATALOG's own arithmetic built-ins - refused by name rather than guessed. The ones it knows are + - * / mod rem // min max ** abs sign sqrt truncate round ceiling floor."
    AddMsg m, "datalog-arithmetic-domain-error", 5, "VLA-Datalog", "'{operator}' has no real answer for those operands - the square root of a negative, or a negative raised to a fractional power."
    AddMsg m, "datalog-arithmetic-overflow", 5, "VLA-Datalog", "'{operator}' gives an answer larger than any number DATALOG can represent."
    AddMsg m, "datalog-let-bad-shape", 5, "VLA-Datalog", "(let ...) takes exactly a result variable then an arithmetic expression, like (let Z (+ X Y))."
    AddMsg m, "datalog-let-result-not-a-variable", 5, "VLA-Datalog", "(let ...)'s first argument must be a bare variable (a word starting with a capital letter) - the name that will hold the result, not the expression itself."
    AddMsg m, "datalog-let-result-reused", 5, "VLA-Datalog", "'{var}' is already bound earlier in this rule's body - a (let ...) result variable must be a brand-new name, not one already in use."
    AddMsg m, "datalog-arithmetic-non-numeric-operand", 5, "VLA-Datalog", "(let ...) using '{operator}' needs two numeric operands - at least one side wasn't a number."
    AddMsg m, "datalog-division-by-zero", 5, "VLA-Datalog", "(let ...) using '/' would divide by zero."

    ' DATALOG.5 - named-column atoms: a rule-BODY atom's arguments may be
    ' (header var-or-const) pairs instead of bare positional tokens,
    ' resolved against the target predicate's own header row and
    ' desugared back to the positional atom it stands for.
    AddMsg m, "datalog-atom-mixed-keying", 5, "VLA-Datalog", "'{predicate}' mixes keyed arguments like (column value) with plain positional ones in the same atom - key every argument by its own column name, or none of them."
    AddMsg m, "datalog-keyed-atom-needs-header", 5, "VLA-Datalog", "'{predicate}' has no column headers to key against (it comes from a (fact ...) block, a plain named range, or a rule - none of those have column names) - use plain positional arguments instead, like ({predicate} X Y)."
    AddMsg m, "datalog-unknown-column", 5, "VLA-Datalog", "'{column}' isn't a column of '{predicate}' - its own columns are: {columns}."
    AddMsg m, "datalog-keyed-column-repeated", 5, "VLA-Datalog", "'{column}' is keyed more than once in the same '{predicate}' atom - each column name may appear at most once per (predicate (col val) ...) form."

    ' DATALOG.11 - text tests, textjoin, and PROLOG's goals refused by name.
    AddMsg m, "datalog-text-test-name-reserved", 5, "VLA-Datalog", "'{name}' is one of DATALOG's text tests - (text-starts-with Text Start), (text-ends-with Text End) and (text-contains Text Part) - so it can't name a relation, a fact or a table. Choose another name."
    AddMsg m, "datalog-text-test-in-query", 5, "VLA-Datalog", "(query ({name} ...)) asks a text test on its own, and a text test is a condition inside a rule - write it there and query the rule, like (rule (answer X) (codes X) ({name} X ""GL-4"")) (query answer)."
    AddMsg m, "datalog-textjoin-bad-shape", 5, "VLA-Datalog", "(textjoin ...) takes exactly a result variable, a separator and a predicate form, like (textjoin Names "", "" (can-cover Name ""Night""))."
    AddMsg m, "datalog-textjoin-separator-not-text", 5, "VLA-Datalog", "(textjoin ...)'s second argument is the separator, written out like "", "" - not a variable or a nested form."
    AddMsg m, "datalog-textjoin-needs-one-value-variable", 5, "VLA-Datalog", "(textjoin ...) over '{predicate}' needs EXACTLY ONE argument left unbound (the value to join) - found {count}. Bind every other argument to a variable from earlier in the body (the group), or a constant, and leave only the value column free."
    AddMsg m, "datalog-textjoin-too-long-for-a-cell", 5, "VLA-Datalog", "(textjoin ...) would put {length} characters into '{var}', and an Excel cell holds at most 32,767 - narrow the rule, or list the values as rows instead."
    AddMsg m, "datalog-prolog-goal", 5, "VLA-Datalog", "'{name}' is one of PROLOG's goals, and nothing in this program defines it, so DATALOG can't read it: {hint}."

    ' VLA_Relation.bas - the shared table substrate SQL/DATALOG/PROLOG all
    ' read ranges through. Each engine refuses a non-contiguous selection
    ' by its own name first (sql-/datalog-/prolog-table-noncontiguous-
    ' columns); this is the substrate's own last-line guard, for a caller
    ' that reached SourceToArray without one. Migrated from a raw Err.Raise
    ' at 0.5.1's pre-flight (2026-09-07), where F.14's ratchet caught it.
    AddMsg m, "relation-table-noncontiguous-areas", 5, "VLA-Relation", "a table argument spanning multiple disjoint areas is not supported - select one contiguous block of the table's own columns instead."
    ' DATALOG.15: a spilled range as a table argument (its first row is its
    ' headers), and an argument that arrives as an error value - raised by
    ' VLA_Relation.RaiseTableArgRefusal from every engine's own wrapper, so
    ' one wording serves DATALOG, SQL and PROLOG alike.
    AddMsg m, "relation-table-is-an-error", 5, "VLA-Relation", "a table argument is an error value, not a range. A reference ending in # (like N2#) gives #REF! when its cell is not spilling a table right now - check that cell shows its table, and not an error or a single value."
    AddMsg m, "relation-spill-needs-a-name", 5, "VLA-Relation", "this spilled range has no name the rules can use for it. In Name Manager, add a name (for example Schedule) that refers to {refers}, then pass that name in the formula instead of the reference."
    AddMsg m, "relation-spill-two-names", 5, "VLA-Relation", "this spilled range has more than one name ({names}), so it is not clear which one the rules mean - keep one of them in Name Manager."
    AddMsg m, "relation-spill-header-blank", 5, "VLA-Relation", "a spilled range's first row is its headers, and cell {cell} is blank - every column needs a name there."
    AddMsg m, "relation-spill-header-not-text", 5, "VLA-Relation", "a spilled range's first row is its headers, and cell {cell} holds a number, TRUE/FALSE or an error rather than a column name - that row looks like data. Spill a header row first, for example =VSTACK(HSTACK(""Name"", ""Shift""), ...)."
    AddMsg m, "relation-spill-header-duplicate", 5, "VLA-Relation", "a spilled range's first row is its headers, and cells {cells} hold the same name - give every column its own name."
    AddMsg m, "relation-table-reason-unknown", 5, "VLA-Relation", "a table argument was refused for a reason ('{reason}') no refusal is written for - this is a Frazaro bug, please report it."

    AddMsg m, "sql-table-not-a-range", 5, "VLA-Sql", "SQL's table argument must be a cell range - pass a reference like Employees, not a computed value."
    AddMsg m, "sql-table-noncontiguous-columns", 5, "VLA-Sql", "a table argument spanning multiple disjoint areas (a Ctrl-selected, non-contiguous range) isn't supported - select one contiguous block of the table's own columns instead."
    AddMsg m, "sql-table-needs-a-name", 5, "VLA-Sql", "this range has no name SQL can use as a table - make it an Excel Table (Ctrl+T) or give it a defined name, then reference that name in the formula."
    AddMsg m, "sql-table-needs-real-table", 5, "VLA-Sql", "SQL needs a real Excel Table (select the range, Ctrl+T) so it has real column names to SELECT/WHERE by - a plain named range has no column names of its own."
    AddMsg m, "sql-needs-exactly-one-table", 5, "VLA-Sql", "SQL takes exactly one table for now (found {count}) - multi-table queries (JOIN) aren't built yet."
    AddMsg m, "sql-from-table-mismatch", 5, "VLA-Sql", "the query's own FROM {from} isn't among the table(s) actually passed to this call - FROM must name one of the passed table arguments, the same way a DATALOG rule must name its own table's real predicate."
    AddMsg m, "sql-unterminated-string", 5, "VLA-Sql", "this query has a string literal that's never closed with a matching quote character."
    AddMsg m, "sql-unterminated-comment", 5, "VLA-Sql", "this query has a /* block comment */ that's never closed with a matching */."
    AddMsg m, "sql-unexpected-character", 5, "VLA-Sql", "'{char}' isn't a character SQL.1 recognizes anywhere in a query."
    AddMsg m, "sql-expected-token", 5, "VLA-Sql", "expected {expected}, found {found}."
    AddMsg m, "sql-unsupported-keyword", 5, "VLA-Sql", "'{keyword}' isn't part of SQL's own supported subset yet (SELECT DISTINCT/FROM/WHERE, AS, AND/OR/NOT, = <> < <= > >=, + - * /, parentheses) - it's refused by name rather than silently ignored or misread."
    AddMsg m, "sql-unknown-column", 5, "VLA-Sql", "'{column}' isn't a column of any table this query reads - check the spelling against the table's own header row (or, once a JOIN is involved, qualify it as tablename.{column})."

    ' SQL.2 - computed SELECT expressions (arithmetic), AS aliases, DISTINCT.
    AddMsg m, "sql-computed-column-needs-alias", 5, "VLA-Sql", "a computed SELECT expression needs its own alias (AS name) - only a bare column reference can be selected without one, since GROUP BY/ORDER BY and the output header both need a real name to refer back to."
    AddMsg m, "sql-arithmetic-non-numeric-operand", 5, "VLA-Sql", "'{operator}' needs two numeric operands - at least one side wasn't a real number (a text column that merely looks numeric is never silently promoted)."
    AddMsg m, "sql-division-by-zero", 5, "VLA-Sql", "'/' would divide by zero."
    AddMsg m, "sql-arithmetic-domain-error", 5, "VLA-Sql", "'{operator}' has no real answer for those operands - the square root of a negative, or a negative raised to a fractional power."
    AddMsg m, "sql-arithmetic-overflow", 5, "VLA-Sql", "'{operator}' gives an answer larger than any number SQL can represent."
    AddMsg m, "sql-arithmetic-unknown-operator", 5, "VLA-Sql", "'{operator}' isn't an arithmetic operator SQL can compute - refused by name rather than guessed."
    AddMsg m, "sql-scalar-function-arity", 5, "VLA-Sql", "{function} takes exactly {expected}. ABS, SIGN, SQRT, TRUNCATE, FLOOR, CEILING and ROUND take one; MOD, REMAINDER, DIV, LEAST, GREATEST and POWER take two."

    ' SQL.3 - INNER JOIN ... ON, multiple tables folded left-to-right.
    AddMsg m, "sql-needs-at-least-one-table", 5, "VLA-Sql", "SQL needs at least one table argument (found {count})."
    AddMsg m, "sql-join-table-not-passed", 5, "VLA-Sql", "the query's own JOIN {table} isn't among the table(s) actually passed to this call."
    AddMsg m, "sql-duplicate-join-table", 5, "VLA-Sql", "'{table}' is named more than once across FROM/JOIN - a self-join needs table aliasing (AS), which isn't supported yet."
    AddMsg m, "sql-outer-join-not-supported", 5, "VLA-Sql", "'{keyword}' isn't supported yet - only INNER JOIN (or a bare JOIN, which means the same thing) is built so far; LEFT/RIGHT/FULL/OUTER/CROSS JOIN are refused by name rather than silently misread."
    AddMsg m, "sql-ambiguous-column", 5, "VLA-Sql", "'{column}' exists in more than one joined table - qualify it (e.g. tablename.{column}) to say which one you mean."

    ' SQL.4 - GROUP BY / aggregates (COUNT/SUM/MIN/MAX/AVG) / HAVING.
    AddMsg m, "sql-aggregate-star-only-count", 5, "VLA-Sql", "{function}(*) isn't allowed - only COUNT(*) may use '*' as its own argument; SUM/MIN/MAX/AVG need a real column or expression."
    AddMsg m, "sql-aggregate-nested", 5, "VLA-Sql", "an aggregate function (COUNT/SUM/MIN/MAX/AVG) can't itself contain another aggregate call - aggregate over a plain column or expression instead."
    AddMsg m, "sql-aggregate-not-allowed-in-where", 5, "VLA-Sql", "COUNT/SUM/MIN/MAX/AVG can't appear in WHERE - WHERE filters rows before grouping ever happens; filter on an aggregate's own result with HAVING instead."
    AddMsg m, "sql-aggregate-not-allowed-in-on", 5, "VLA-Sql", "COUNT/SUM/MIN/MAX/AVG can't appear in a JOIN's own ON condition - ON filters rows before grouping ever happens; filter on an aggregate's own result with HAVING instead."
    AddMsg m, "sql-group-by-needs-column", 5, "VLA-Sql", "GROUP BY needs a plain column reference (optionally qualified, like tablename.column) - a computed expression or an aggregate call isn't a valid GROUP BY item."
    AddMsg m, "sql-aggregate-select-star-not-allowed", 5, "VLA-Sql", "SELECT * can't be combined with GROUP BY or an aggregate function - name the columns/aggregates actually wanted instead."
    AddMsg m, "sql-select-item-not-grouped", 5, "VLA-Sql", "SELECT item #{position} is neither a GROUP BY column nor wrapped in an aggregate (COUNT/SUM/MIN/MAX/AVG) - once a query groups or aggregates, every OTHER SELECT item must be one or the other."
    AddMsg m, "sql-aggregate-non-numeric-operand", 5, "VLA-Sql", "{function} needs a numeric operand - at least one grouped value wasn't a real number (a text column that merely looks numeric is never silently promoted)."
    AddMsg m, "sql-aggregate-empty-no-rows", 5, "VLA-Sql", "{function} over zero matching rows has no defined answer (unlike COUNT/SUM, which are 0 there) - the query matched no rows, and with no GROUP BY there's no group for {function} to summarize."

    ' SQL.5 - ORDER BY / LIMIT.
    AddMsg m, "sql-order-by-invalid-position", 5, "VLA-Sql", "ORDER BY position '{value}' isn't valid - a 1-based output position must be a positive whole number."
    AddMsg m, "sql-order-by-position-out-of-range", 5, "VLA-Sql", "ORDER BY {position} is out of range - this query's own SELECT list only has {count} output column(s)."
    AddMsg m, "sql-order-by-unknown-column", 5, "VLA-Sql", "ORDER BY '{column}' isn't one of this query's own output columns - order by a SELECT-list column's own name/alias, or its 1-based position."
    AddMsg m, "sql-order-by-ambiguous-column", 5, "VLA-Sql", "ORDER BY '{column}' matches more than one output column - use its 1-based position instead to say which one you mean."
    AddMsg m, "sql-limit-needs-nonneg-integer", 5, "VLA-Sql", "LIMIT '{value}' isn't a valid row count - it must be a non-negative whole number."

    ' SQL.6 - UNION / UNION ALL / INTERSECT / EXCEPT.
    AddMsg m, "sql-set-op-column-mismatch", 5, "VLA-Sql", "{operator}'s two sides SELECT a different number of columns - the left side has {left}, the right side has {right}; only the column COUNT has to match, never the names or types, but it does have to match."

    ' SQL.7 - WITH CTEs, then recursive WITH.
    AddMsg m, "sql-cte-unterminated-definition", 5, "VLA-Sql", "a WITH clause's own '(' definition is never closed with a matching ')'."
    AddMsg m, "sql-cte-duplicate-name", 5, "VLA-Sql", "'{name}' is named more than once in the same WITH clause - each CTE needs its own distinct name."
    AddMsg m, "sql-cte-self-reference-needs-recursive", 5, "VLA-Sql", "'{name}' references itself inside its own definition, but this WITH clause doesn't say RECURSIVE - add WITH RECURSIVE if a self-referencing CTE is really what's wanted."
    AddMsg m, "sql-cte-recursive-shape", 5, "VLA-Sql", "'{name}' is marked RECURSIVE (or references itself) but doesn't match the one shape this engine supports - exactly `base UNION ALL step`, with neither side itself a further UNION/INTERSECT/EXCEPT/UNION ALL, and the self-reference only in the step (the second) side."
    AddMsg m, "sql-cte-recursive-base-self-references", 5, "VLA-Sql", "'{name}''s own base (the FIRST side of its UNION ALL) references '{name}' itself - the base case must be non-recursive; only the step (the second side) may reference the CTE being defined."
    AddMsg m, "sql-cte-recursive-step-single-reference", 5, "VLA-Sql", "'{name}''s own step references '{name}' more than once (e.g. joining the recursive CTE against itself) - not supported; a recursive step may reference the CTE being defined exactly once."
    AddMsg m, "sql-cte-recursive-no-order-by-limit", 5, "VLA-Sql", "'{name}' is a recursive CTE and can't have its own ORDER BY/LIMIT inside its own definition - per-round ordering has no defined meaning here; ORDER BY/LIMIT the query that USES '{name}' instead."
    AddMsg m, "sql-cte-round-ceiling", 5, "VLA-Sql", "'{name}' didn't converge within {rounds} rounds - a self-referencing step over data with a cycle can keep producing new rows forever; check whether '{name}''s own step is really supposed to still be finding new rows this far in."

    ' Internal consistency checks, not user refusals: each names a state
    ' the SQL evaluator's own earlier passes are supposed to make
    ' unreachable. Catalogued anyway - SD-2 has no "internal" exemption,
    ' and F.14's ratchet caught all three raw at 0.5.1's pre-flight
    ' (2026-09-07) - so if one ever fires live, the report carries a
    ' stable id to search for rather than a one-off string.
    AddMsg m, "sql-internal-aggregate-unregistered", 5, "VLA-Sql", "internal: aggregate '{key}' not registered in the grouped colMap"
    AddMsg m, "sql-internal-scalar-node-shape", 5, "VLA-Sql", "internal: EvalScalar called on a non-scalar AST node"
    AddMsg m, "sql-internal-bool-node-shape", 5, "VLA-Sql", "internal: EvalBool called on a non-boolean AST node"

    ' OPTIMIZE.1. Two families, and the split is the item's own point.
    '
    ' The SHAPE refusals below say how one of the six forms is written,
    ' and they are the reason the forms are parsed at all in a version
    ' that executes none of them: a spelling settled now and refused
    ' clearly now is a spelling nobody has to change later (SD-4).
    '
    ' The NOT-YET refusals say plainly that this version makes no
    ' choices, checks no constraints and searches nothing, and each one
    ' points at the engine that CAN answer the rest of the program -
    ' because it is the same engine. One id per ingredient, not one per
    ' spelling: a user who wrote choose-at-most and one who wrote
    ' choose-between have the same problem, and the form they actually
    ' wrote is in the message either way.
    '
    ' The refusals OPTIMIZE does NOT own: everything the shared engine
    ' raises for a (fact ...)/(rule ...)/(query ...) form keeps
    ' DATALOG's own wording, because DATALOG raised it. Only the cell's
    ' #OPTIMIZE! prefix says which function the user called. The three
    ' table-argument ids below are the exception, and they exist for the
    ' same reason PROLOG's and SQL's do: VLA_Relation returns a reason
    ' code and never raises, so the wording is each engine's own, and
    ' "every DATALOG table argument..." inside an #OPTIMIZE! cell would
    ' name the wrong function.
    AddMsg m, "optimize-choose-bare", 5, "VLA-Optimize", "'choose' on its own does not say how many to choose - write choose-exactly, choose-at-least, choose-at-most, choose-between, or choose-any (each pool row in or out). One word per meaning, so a message can name the whole thing."
    AddMsg m, "optimize-unknown-top-form", 5, "VLA-Optimize", "'{head}' is not an OPTIMIZE form - expected fact, rule or query, or one of choose-exactly, choose-at-least, choose-at-most, choose-between, choose-any, require, forbid, prefer, avoid, minimize, maximize, fewest-changes-from or effort."
    AddMsg m, "optimize-form-bad-shape", 5, "VLA-Optimize", "({form} ...) is written wrong: it needs {expected}. For example {example}."
    AddMsg m, "optimize-count-not-a-number", 5, "VLA-Optimize", "({form} ...) needs a count first, and '{count}' is neither a whole number of zero or more nor a name. Write the number, or a name a (per ...) row binds - for example (choose-exactly N (assign S P) (Eligible S P) (per (Shifts S N))), where every shift's own N comes from the Shifts table."
    AddMsg m, "optimize-choose-range-inverted", 5, "VLA-Optimize", "choose-between {low} and {high} asks for at least {low} and at most {high}, which nothing can satisfy - write the smaller number first."
    AddMsg m, "optimize-not-a-row", 5, "VLA-Optimize", "({form} ...) expects a row for {role}, and '{text}' is not one. A row is written like (assign Shift Person) - a name, then what it is about."
    AddMsg m, "optimize-effort-unknown-level", 5, "VLA-Optimize", "'{level}' is not an effort level - write quick, normal or thorough, or a whole number of units of work greater than none. Effort is counted in WORK and never in seconds, so the same workbook answers the same on a fast machine and a slow one."
    ' OPTIMIZE.3 slice 2 retired optimize-choice-not-yet. Its words said
    ' "this version makes none", which a program that chooses now makes
    ' false. The id is not re-minted for anything else (SD-9).
    ' OPTIMIZE.2 retired optimize-constraint-not-yet. Its words said
    ' "this version checks none", which this version makes false: a
    ' constraint is now a check over the one world, so a program with
    ' one either answers or says no schedule satisfies every rule. The
    ' id is not re-minted for anything else (SD-9).
    '
    ' The three below are OPTIMIZE.2's own. Every one of them is about
    ' a form the USER wrote - which is why they are worded here and not
    ' inherited from DATALOG, whose own refusals would name `not` and
    ' `vla-check-1`, neither of which appears in the program a user is
    ' looking at.
    AddMsg m, "optimize-reserved-predicate", 5, "VLA-Optimize", "'{name}' starts with '{prefix}', which Frazaro keeps for the names it writes itself - OPTIMIZE turns each of your rules into one, so a name of your own that started the same way could quietly collect your rows alongside its own. Rename it to anything that does not begin '{prefix}'. An Excel Table cannot be named with a hyphen, so no table argument is affected."
    ' Two more of OPTIMIZE.2's own, both about a (require ...)
    ' consequent. Worded here rather than inherited because DATALOG's
    ' own refusals for the same programs would name `not` and
    ' `vla-check-1`, and neither appears in what the user wrote.
    AddMsg m, "optimize-require-unbound-consequent", 5, "VLA-Optimize", "(require ({predicate} ...) ...) says '{predicate}' must hold wherever the rest holds, and '{var}' appears only in '{predicate}' - nothing else in the rule says which row it is. So this is asking whether SOME row exists, which is a question a rule answers, not a requirement. Write the rule first and require its head: (rule (has-senior S) (assign S P) (senior P)), then (require (has-senior S) (night S))."
    AddMsg m, "optimize-require-consequent-not-a-row", 5, "VLA-Optimize", "(require ...) needs a row first - what must be true - and '{word}' is a test rather than a row. A test belongs in the part that follows, which says when the requirement applies, or in a (forbid ...), which says what may never all hold at once. For example (require (senior P) (reviews T P)), or (forbid (holds P T) (count N (holds P T2)) (> N 2))."
    ' OPTIMIZE.3 slice 2 reworded the three below: each said "with no
    ' choice there is exactly one answer", which a program that chooses
    ' makes false. Their words now hold of every program, and each keeps
    ' the fragment its pins match.
    AddMsg m, "optimize-preference-not-yet", 5, "VLA-Optimize", "({form} ...) says what a good answer looks like, and this version does not weigh one answer against another yet: it gives the first answer that breaks no rule, deciding the rows in the order your Tables list them. Remove it for that answer."
    AddMsg m, "optimize-objective-not-yet", 5, "VLA-Optimize", "({form} ...) names what to make as small or as large as possible, and this version does not compare one answer with another yet: it gives the first answer that breaks no rule, deciding the rows in the order your Tables list them. Remove it for that answer."
    AddMsg m, "optimize-kept-not-yet", 5, "VLA-Optimize", "({form} ...) names a schedule to stay close to, and this version does not measure an answer against another yet: it gives the first answer that breaks no rule, deciding the rows in the order your Tables list them. Remove it for that answer."
    ' OPTIMIZE.3 slice 2 retired optimize-effort-not-yet: a search spends
    ' the effort now. Not re-minted (SD-9).
    AddMsg m, "optimize-recursion-through-choices", 5, "VLA-Optimize", "the rule for '{predicate}' reads rows that are themselves being chosen, and calls itself - so an answer could support itself, which this version will not accept. Rules over the DATA may recurse freely (who reports to Alice, directly or not); only recursion through a CHOICE is refused. Nothing changes about what a rule means: the same rule will answer, unchanged, when this is built."
    AddMsg m, "optimize-unknown-result-state", 5, "VLA-Optimize", "internal: result state {state} is not one of the five OPTIMIZE reserves - this is a Frazaro bug, please report it."
    ' OPTIMIZE.3 slice 2: a program that chooses. Each is about a form the
    ' user wrote, in OPTIMIZE's own words - DATALOG's refusals for the
    ' same programs would name the vla-check- rules this engine writes.
    AddMsg m, "optimize-chosen-is-defined", 5, "VLA-Optimize", "'{name}' is being chosen, and the program also gives it rows, as {how} - a row cannot be both given and chosen. Choose into a name the program defines nowhere else, the way assign is chosen in (choose-exactly 2 (assign S P) (eligible S P) (per (shifts S)))."
    AddMsg m, "optimize-chosen-arity", 5, "VLA-Optimize", "'{name}' is chosen with {arity} names after it in ({form} ...), and with {other} by an earlier choice form - every form choosing the same rows must agree on how many names a row has."
    AddMsg m, "optimize-rule-over-choice-not-yet", 5, "VLA-Optimize", "the rule for '{predicate}' reads '{chosen}', which is being chosen, and this version answers rules over the data, not over the choices, yet. A condition on chosen rows can be written as a (forbid ...) or a (require ...), which may read them: for example (forbid (assign S P) (assign T P) (next S T))."
    AddMsg m, "optimize-pool-reads-choice", 5, "VLA-Optimize", "({form} ...) chooses from '{name}', which is itself being chosen - a pool, and the rows a (per ...) groups by, must be rows the program already has: a Table, a fact, or a rule over them."
    AddMsg m, "optimize-count-over-choice-not-yet", 5, "VLA-Optimize", "a ({word} ...) in a rule counts rows of '{chosen}', which are still being chosen, and this version cannot count what it has not decided yet. A limit on how many is a second choice form over the same rows, which is kept as the rows are chosen: for example (choose-at-most 5 (assign S P) (week-eligible S P W) (per (person-week P W)))."
    AddMsg m, "optimize-choice-unbound", 5, "VLA-Optimize", "({form} ...) chooses rows with '{var}' in them, and neither the pool nor the (per ...) says what '{var}' is - so there is no end to the rows it could mean. Name '{var}' in the pool or in a (per ...) row."
    AddMsg m, "optimize-count-unbound", 5, "VLA-Optimize", "({form} ...) takes its count from '{var}', and no (per ...) row names '{var}' - a count read from a Table comes from the row it counts for, like N in (per (shifts S N))."
    AddMsg m, "optimize-count-bad-value", 5, "VLA-Optimize", "({form} ...) takes its count from '{var}', and for {group} it is '{value}', which is not a whole number of zero or more."
    AddMsg m, "optimize-negated-choice-unbound", 5, "VLA-Optimize", "a rule says a '{predicate}' row is not chosen, and '{var}' in that row appears nowhere else in the rule - so it asks about every possible '{var}' at once. Name '{var}' in a row the rule already reads."
    AddMsg m, "optimize-effort-twice", 5, "VLA-Optimize", "this program says (effort ...) twice - write it once, so there is one answer to how much work the search may do."
    AddMsg m, "optimize-effort-too-large", 5, "VLA-Optimize", "'{level}' is more work than one search may be given - at most 2147483647 units, each a decision or a dead end. Effort is counted in WORK and never in seconds, so the same workbook answers the same on a fast machine and a slow one."
    AddMsg m, "optimize-internal", 5, "VLA-Optimize", "internal: OPTIMIZE {detail} - this is a Frazaro bug; please report it."
    ' OPTIMIZE.3 slice 3: past a formula's ceilings, raised by
    ' VLA_Optimize.RaiseSizeRefusal whether found now or held in the memo.
    ' {why} is one of SizeWhyWords' shapes, ending on the rows the step
    ' would have made; {rows} and {ceiling} are whole numbers with commas.
    ' Slice 5: {who} is "a formula" or "a command", and {then} is where a
    ' formula's refusal points - the command, and how to reach it - or
    ' nothing, for a command's.
    AddMsg m, "optimize-choice-too-large", 5, "VLA-Optimize", "{form} has more rows to choose from than {who} lays out in one step: {why}, and {who} lays out at most {ceiling}. Choose from a smaller pool - a rule that keeps only the rows that could really be chosen.{then}"
    AddMsg m, "optimize-rule-too-large", 5, "VLA-Optimize", "{form} pairs more rows than {who} lays out in one step: {why}, and {who} lays out at most {ceiling}. A condition that ties its rows together pairs fewer, and so does a smaller pool.{then}"
    AddMsg m, "optimize-too-large", 5, "VLA-Optimize", "this program lays out more rows than {who} may: with {form}, its choices and the rules over them reach {rows} rows, and {who} lays out at most {ceiling} in all. Smaller pools, or rules that pair fewer rows, lay out less.{then}"
    ' OPTIMIZE.3 slice 5: the command, VLA_Optimize.VlaOptimizeCell - a
    ' cell's own =OPTIMIZE(...) call run again as a command. {cell} is the
    ' cell as "Sheet1!C1"; a refusal met while it runs - the program's own,
    ' or a size refusal at the command's ceiling - arrives through
    ' optimize-command-failed, its words in {detail}, once the command has
    ' put the status bar and the Esc setting back.
    AddMsg m, "optimize-command-no-cell", 5, "VLA-Optimize", "select the cell that holds the =OPTIMIZE(...) formula first - what is selected now is {what}, not a cell."
    AddMsg m, "optimize-command-one-cell", 5, "VLA-Optimize", "the command runs one cell's OPTIMIZE formula, and {range} is {count} cells - choose just the cell that holds it."
    AddMsg m, "optimize-command-no-formula", 5, "VLA-Optimize", "{cell} has no OPTIMIZE formula to run as a command: {why}. The command runs a cell whose whole formula is one call to OPTIMIZE, OPTIMISE, OPTIMIZE_STATUS or OPTIMIZE_VIOLATIONS."
    AddMsg m, "optimize-command-argument", 5, "VLA-Optimize", "the command could not read {cell}'s {which}, {arg}: {why}."
    AddMsg m, "optimize-command-stopped", 5, "VLA-Optimize", "the command running {cell} was stopped by Esc, and nothing was written."
    AddMsg m, "optimize-command-failed", 5, "VLA-Optimize", "the command could not run {cell}: {detail}"
    AddMsg m, "optimize-table-not-a-range", 5, "VLA-Optimize", "every OPTIMIZE table argument must be a cell range - pass a reference like Employees, not a computed value."
    AddMsg m, "optimize-table-needs-a-name", 5, "VLA-Optimize", "this range has no name OPTIMIZE can use for it - make it an Excel Table (Ctrl+T) or give it a defined name, then reference that name in the formula."
    AddMsg m, "optimize-table-noncontiguous-columns", 5, "VLA-Optimize", "a table argument spanning multiple disjoint areas (a Ctrl-selected, non-contiguous range) isn't supported - select one contiguous block of the table's own columns instead."
    ' CLI.3 - the console's own refusals, raised from
    ' VLA_Console.VlaConsoleWordAnswer. The words are the console's, not
    ' the language's, so none of these names a form: each says what the
    ' history holds and which word gets at it.
    AddMsg m, "cli-history-empty", 5, "VLA-Console", "There is no entry {n} to bring back: nothing has been kept in this console's history yet. Every command run here is kept, even one that is refused, and typing history lists them with their numbers."
    AddMsg m, "cli-history-no-such-entry", 5, "VLA-Console", "There is no entry {n} in this console's history - it holds entries {first} to {last}. Type history to see them with their numbers, then ! and one of those numbers, like !{last}, to bring that command back."
    ' CLI.5 retired cli-history-list-not-a-command: the history list is
    ' written into the transcript now, never into the box, so there is no
    ' list left to run by mistake. The id is not re-minted (SD-9).
    ' CLI.5 - raised from VLA_Interpreter's EvalExpr, and only in a run the
    ' CLI started: the names are the console's, bound there and nowhere else.
    AddMsg m, "interp-console-no-result", 5, "VLA-Interpreter", "'{name}' holds one of the CLI's last three results - * the newest, ** the one before it, *** the one before that - and there is no such result yet. Only a command that works something out, like (+ 2 3), leaves one behind."

    ' PORT.7 (slice 7a): the writer's refusals. frazaro build (the core's
    ' command-line door; the VBA has no such command) raises them from
    ' scripts/messages.vla, the export of this catalogue, so that every
    ' refusal of every implementation comes from the one catalogue (SD-2,
    ' and the treaty's fifth oracle). No VBA site raises them, which
    ' check_message_slots.ps1 notes as raised from a path it cannot see.
    ' Error 58 is VBA's "File already exists"; 7 its "Out of memory".
    AddMsg m, "build-output-exists", 58, "VLA-Build", "Refusing to write {path}: a file is already there, and it has not been changed. Add --replace to replace it, or name another file with --out."
    AddMsg m, "build-workbook-too-large", 7, "VLA-Build", "The workbook would not fit its file format: a part, or the whole, is over 4 GB. Nothing was written."
    ' Slice 7b: the static subset. A sentence the build cannot write as
    ' cells is refused with the sentence quoted (17, "Can't perform
    ' requested operation"); a sheet named before anything made it, with
    ' VBA's 9, the error Worksheets("x") raises for a missing sheet.
    AddMsg m, "build-not-representable", 17, "VLA-Build", "frazaro build writes only what a sheet can hold with nothing running: a value or a formula into a cell, a range or rows of a column, and which sheet it goes on. Line {line} asks for more: {sentence} Nothing was written; run the program with the add-in, or take the sentence out."
    AddMsg m, "build-sheet-unknown", 9, "VLA-Build", "Line {line} names sheet {name}, but nothing before it has made that sheet. Write Work on sheet {name}. first, which makes the sheet when it is missing. Nothing was written."
    ' A sheet name Excel would refuse, as VlaCheckSheetName (VLA_Runtime.bas)
    ' refuses it at run time with the runtime's own catalogue, which is not
    ' exported; 1004 is Excel's error for it.
    AddMsg m, "build-sheet-name-invalid", 1004, "VLA-Build", "Line {line} names sheet {name}, which Excel would refuse: {reason}. A sheet name is 1 to 31 characters, holds none of : \ / ? * [ ], and does not begin or end with an apostrophe. Nothing was written."
    ' Slice 7c: frazaro rebuild on a file that is not a build it can
    ' verify (not a zip, parts no longer stored as the writer stores them
    ' because a host saved it, or no Frazaro.Build stamp).
    AddMsg m, "rebuild-not-a-build", 5, "VLA-Build", "This workbook cannot be verified as a Frazaro build: {why}. frazaro rebuild checks a workbook that frazaro build wrote and nothing has saved since."
    ' Slice 7d: frazaro build --into model.xlsx. The model is a file someone
    ' else made: not a workbook at all; a workbook whose part has a shape
    ' this version does not edit; a sentence that writes into one of the
    ' model's own sheets, which the build leaves untouched by promise.
    AddMsg m, "build-into-not-a-workbook", 5, "VLA-Build", "{path} is not a workbook frazaro build can add sheets to: {why}. Nothing was written."
    AddMsg m, "build-into-unsupported", 5, "VLA-Build", "{path} has a part this version does not know how to edit: {part}, {why}. Nothing was written."
    AddMsg m, "build-into-model-sheet", 5, "VLA-Build", "Line {line} writes into sheet {name}, which belongs to the workbook the build adds to, and the build leaves that workbook's own sheets as they are. Write to a sheet of the program's own (Work on sheet Results.) and read the model's cells from there. Nothing was written."
    ' The sheet the build always makes, Frazaro, must not already be a
    ' sheet of the model's, or the workbook would hold the name twice.
    AddMsg m, "build-into-sheet-name-taken", 5, "VLA-Build", "{path} already has a sheet named {name}, and the build needs that name for the sheet that holds the sentences. Rename that sheet, or build into a copy without it. Nothing was written."
    ' SEC.15: the writer's formula sink. frazaro build (and the web page's
    ' Workbook strip through it) refuses a formula that reaches outside the
    ' workbook on its own, naming the function and quoting the sentence,
    ' as the add-in's two backends refuse it at run time with the runtime's
    ' own catalogue (rt-formula-egress, VLA_Runtime.bas, which is not
    ' exported). No VBA site raises this one.
    AddMsg m, "build-formula-egress", 5, "VLA-Build", "Line {line} would write a formula that uses {name}, which can reach outside the workbook on its own (the network, another program, or a link to one), and Frazaro never writes one: {sentence} Nothing was written."

    ' PORT.8 (slice 8a): the reader's refusals. frazaro reflect (the core's
    ' command-line door; the VBA reads a workbook through Excel's object
    ' model and never opens the file) raises them from the export, as the
    ' writer's are raised, and no VBA site does. A file that is not a
    ' workbook, with why (not a zip, an older .xls, zip64, no workbook
    ' part, a damaged part); a part holding a DOCTYPE or an entity, which
    ' the reader never expands (THREAT_MODEL.md section 5), or markup that
    ' never closes; a shape this version does not read, named with its
    ' part and its cell.
    AddMsg m, "reflect-not-a-workbook", 5, "VLA-Reflect", "{path} is not a workbook frazaro reflect can read: {why}."
    AddMsg m, "reflect-xml-refused", 5, "VLA-Reflect", "{path} has a part this version refuses to read: {part}, {why}. Nothing past that point was read."
    AddMsg m, "reflect-unsupported", 5, "VLA-Reflect", "{path} has a shape this version does not read: {part}, {why}."

    ' KERNEL.22: the machine's refusals. The language's machine (vla-lang,
    ' machine) keeps a grid in memory under a handle for an engine, and an
    ' engine's four calls load it from rows, write rows into it, step it a
    ' frame at a time with a budget in cells, and view a window of it. What
    ' the machine refuses is a handle it does not hold or one too many, a
    ' row it does not take or whose shape is wrong, a cell or a setting the
    ' rows write twice, a sheet's name it cannot hold, a write to a sheet it
    ' does not hold or to a twin (the previous frame, read-only), a write
    ' while a frame is in progress, a derived write over a formula, and a
    ' grid past its million cells. Raised from the export by an engine
    ' alone; the add-in's grid is Excel's, so no VBA site raises them.
    AddMsg m, "grid-handle-unknown", 9, "VLA-Grid", "No grid is loaded under the handle {handle}; a handle is the number a load answered, and it ends with the unload."
    AddMsg m, "grid-handle-limit", 5, "VLA-Grid", "{limit} grids are loaded already, the most one module holds at once; unload one before loading another."
    ' KERNEL.23 - the line a row stands on is the answer's own field, so no text says it.
    AddMsg m, "grid-row-unknown", 5, "VLA-Grid", "A ({head} ...) row is not one taken here; the rows taken here are {kinds}."
    AddMsg m, "grid-row-malformed", 5, "VLA-Grid", "The row {row} is not in its shape, {shape}. In a shape, <value> is a number, a text in quotes, true, false or an error such as (error ""#N/A"")."
    ' KERNEL.47 - a format row's code of Excel's, the construct it holds that this version does not draw named, and what draws instead.
    AddMsg m, "grid-format-code", 5, "VLA-Grid", "The format code {code} holds {what}, which this version does not draw; {fix}."
    ' KERNEL.50 - a format row's font, alignment or border group holding what a format does not take, named with what the group takes.
    AddMsg m, "grid-format-property", 5, "VLA-Grid", "The format {index}'s {group} holds {what}, which a format does not take; {fix}."
    AddMsg m, "grid-cell-written-twice", 5, "VLA-Grid", "{what} was already written by line {first}; a grid's rows say one thing about each cell and each setting, so write it once."
    ' KERNEL.50 - a style or sentence row naming a cell no row before it wrote, the cell named.
    AddMsg m, "grid-cell-unwritten", 5, "VLA-Grid", "The row {row} names {cell}, which no row before it wrote; a {kind} row follows the row that writes its cell."
    AddMsg m, "grid-sheet-name-invalid", 5, "VLA-Grid", "A grid cannot hold a sheet named {name}. A sheet's name is 1 to 26 characters, so that the name of its twin, the previous frame, fits Excel's 31; it holds none of \ / ? * [ ] : and no apostrophe at either end; and a name ending in .last is a twin's own."
    AddMsg m, "grid-sheet-unknown", 9, "VLA-Grid", "A write cannot go into {target}: the grid holds no sheet named {name}; it holds {sheets}. A write changes the cells of the sheets a grid holds and makes no sheet."
    AddMsg m, "grid-write-last", 5, "VLA-Grid", "{target} is a cell of {sheet}, the previous frame, which is read-only: write {source}, and the end of the next step copies it there."
    AddMsg m, "grid-write-during-step", 5, "VLA-Grid", "Frame {frame} is being computed, {evaluated} of {of} cells; a write waits until the step that finishes it."
    AddMsg m, "grid-dynamic-range", 5, "VLA-Grid", "A dynamic formula is written one cell at a time here, and {target} is a range."
    AddMsg m, "grid-write-derived", 5, "VLA-Grid", "A derived write cannot go into {target}: {cell} holds a formula, and a derived write lands only in a value cell, since the grid's own writes carry values and never replace a formula."
    ' KERNEL.55 - a write changing part of a legacy array formula's block, refused as Excel refuses to change part of an array.
    AddMsg m, "grid-write-block", 5, "VLA-Grid", "A write cannot go into {target}: it is part of {block}, the block of the legacy array formula in {cell}, and a block changes whole, as Excel changes an array. Write the formula in {cell} again with the word array, or write the whole of {block}."
    AddMsg m, "grid-too-many-cells", 5, "VLA-Grid", "Writing {target} would bring the grid to {cells} cells, past the {limit} one grid holds beside its twins."
    AddMsg m, "grid-rule-cells", 5, "VLA-Grid", "The rule over {target} would bring the cells rules answer for to {cells}, past the {limit} one grid computes beside its own; name a narrower range."
    AddMsg m, "grid-merge-overlap", 5, "VLA-Grid", "The merged range {target} overlaps {held}, merged already, and two merged ranges cannot share a cell."
    ' KERNEL.29 - a function of cells' room on a sheet the grid lacks, and a name a function and a name row both claim.
    AddMsg m, "grid-function-sheet", 9, "VLA-Grid", "The function {name} reads its body from the sheet {sheet}, which the grid does not hold; it holds {sheets}."
    AddMsg m, "grid-name-taken", 5, "VLA-Grid", "{name} is a {held} of this grid already; a formula calls a function and a name alike, so a {kind} row cannot take the name."

    ' KERNEL.7: recalculation's refusals. The language's evaluator (vla-lang,
    ' calc) computes a grid's formulas in dependency order, reading its
    ' references through the same scanner VLA_Refers.bas is the reference
    ' for. Two things stop a whole grid from being stepped, and an engine's
    ' load refuses each by name before the first step: a cycle, the cells
    ' that read one another in a circle, and a function this version does
    ' not compute. Raised from the export by an engine alone: Excel computes
    ' the add-in's formulas itself, and frazaro calc over a saved workbook
    ' never refuses, since each cell says what it can (not computed here,
    ' the function named).
    AddMsg m, "calc-cycle", 5, "VLA-Calc", "The formulas in {cells} read one another in a circle, so none of them can be computed first. Break the circle: one of them must read a value, not a formula that reads it back."
    ' KERNEL.23 - raised only where a load or a write is refused, so it says no more than that.
    AddMsg m, "calc-function-not-computed", 5, "VLA-Calc", "The formula in {cell} calls {function}, which this version does not compute."
    ' KERNEL.22 - a formula whose text this version does not read stops an engine's load too.
    AddMsg m, "calc-construct-not-read", 5, "VLA-Calc", "The formula in {cell} reaches {construct}, which this version does not read, so the formula cannot be computed."
    ' KERNEL.55 - an engine plans the cells a spill may fill at its load, so a dynamic formula whose text bounds no size for its answer stops the load, and a write.
    AddMsg m, "calc-spill-unbounded", 5, "VLA-Calc", "The formula in {cell} is a dynamic-array formula whose text does not bound its answer, so this version cannot plan the cells it may spill into. State the size in its text: SEQUENCE(4), not SEQUENCE(B1)."
    ' VLA.1 - Excel's own two limits on a formula, so no formula Excel holds is refused.
    AddMsg m, "calc-formula-too-deep", 5, "VLA-Calc", "The formula in {cell} nests more than {limit} levels deep, more than Excel itself allows, so the formula cannot be computed."
    AddMsg m, "calc-formula-too-long", 5, "VLA-Calc", "The formula in {cell} is longer than {limit} characters, more than Excel itself allows, so the formula cannot be computed."

    ' KERNEL.4: the view record's refusals. frazaro view (the core's
    ' command-line door, and a page through frazaro_view) builds a program
    ' into the sheet model in memory, writes nothing, and prints one window
    ' of one sheet as the lines a viewport draws from. A sheet the program
    ' does not make is refused naming the ones it does; a window that is
    ' not a rectangle of cells is refused as written. Raised from the
    ' export by the core alone, as the writer's and the reader's are; the
    ' add-in shows the sheet itself, so no VBA site raises them.
    AddMsg m, "view-sheet-unknown", 9, "VLA-View", "The grid holds no sheet named {name}; it holds {sheets}."
    AddMsg m, "view-window-not-a-range", 5, "VLA-View", "{text} is not a window of a sheet. Write two corners of a rectangle, A1:F20, or one cell, B2; a whole column or row is not a window."
    ' KERNEL.22 - an engine's view: a projection this version does not have, and a plane too large to hold.
    AddMsg m, "view-projection-unknown", 5, "VLA-View", "{name} is not a projection of the grid; the projections are grid, the rows of a window, values, those rows without the formulas' texts, changes, the values' rows of the cells the last frame changed, fills, the rows with each fill's formula once over each of its rectangles, and plane, a byte a cell."
    AddMsg m, "view-window-too-large", 5, "VLA-View", "The window {window} holds {cells} cells, past the {limit} one plane holds; view it in parts."

    ' KERNEL.2: the distro folder's refusals. An edition is a folder,
    ' distros\<name>\, whose distro.vla names the prelude, the phrasebooks
    ' in load order, the dialects and the add-in's file, by reference.
    ' VlaBuildAddin (VLA_Build.bas) reads it for the edition it builds and
    ' frazaro prove <folder> reads it to prove the distro whole; both raise
    ' these, the VBA from this catalogue and the core from its export.
    AddMsg m, "distro-manifest-missing", 53, "VLA-Distro", "There is no distro named {edition}: {path} is not there. A distro is a folder holding a distro.vla that names its prelude and its phrasebooks; distros\english\README.md shows the shape."
    AddMsg m, "distro-manifest-invalid", 5, "VLA-Distro", "{path} is not a distro manifest this version can read: {why}. The shape is distros\english\README.md's: one (distro ""name"" ...) form, one directive a line, every path relative to the folder with forward slashes."
End Sub

Private Sub AddMsg(ByVal m As Collection, ByVal id As String, ByVal errNum As Long, _
                    ByVal source As String, ByVal template As String)
    On Error GoTo dup
    m.Add Array(errNum, source, template), id
    Exit Sub
dup:
    ' Raw by necessity, not oversight: the chokepoint that would report
    ' this via RaiseMsg is the thing that just failed to build its own
    ' lookup table, so it cannot depend on itself here.
    Err.Raise 5, "VLA-Messages", "message id '" & id & "' is already registered - ids are never reused (SD-9's discipline, at message-id scale); pick a different one"
End Sub

' The one chokepoint every migrated refusal calls. Named parameters as
' an alternating name/value ParamArray: kv(0)/kv(2)/... are names,
' kv(1)/kv(3)/... are the values substituted for each template's
' {name} slot. Err.Number/Err.Source come from the catalogue entry, not
' the call site - the id is now the single source of truth for what a
' refusal fundamentally is.
Public Sub RaiseMsg(ByVal id As String, ParamArray kv() As Variant)
    Dim cat As Collection
    Set cat = Catalogue()          ' outside the id-lookup's own error scope below, so a genuine AddMsg bug (e.g. a duplicate id) surfaces as itself, never masked as "unknown id"
    Dim rec As Variant
    On Error GoTo unknown
    rec = cat.Item(id)
    On Error GoTo 0
    ' VBA forbids forwarding a ParamArray identifier itself into another
    ' call's array parameter ("Invalid ParamArray use", compile-time,
    ' live-caught) - copy it into a plain Variant first, the standard
    ' workaround. SubstituteSlots/SlotValue below take a bare "kv As
    ' Variant" rather than "kv() As Variant" for the same reason: once
    ' copied out, it is no longer a ParamArray, but keeping every
    ' downstream signature untyped-array-free sidesteps the restriction
    ' entirely rather than tripping it one hop later.
    Dim kvArr As Variant
    kvArr = kv
    ' METAPROOF.1: the words first, then remembered, then raised - so a
    ' slot left unfilled (SlotValue's own raise) remembers nothing.
    Dim finished As String
    finished = SubstituteSlots(CStr(rec(2)), kvArr)
    mLastRaisedId = id
    mLastRaisedText = finished
    Err.Raise CLng(rec(0)), CStr(rec(1)), finished
    Exit Sub
unknown:
    Err.Raise 5, "VLA-Messages", "RaiseMsg: unknown message id '" & id & "'"
End Sub

' METAPROOF.1: the id of the last refusal RaiseMsg raised, or "" since
' VlaClearLastRaisedMsg. Read it right after the raise it describes, and
' check VlaLastRaisedMsgText against the error actually caught (the text
' may have gained a suffix on its way out, like " (near vla line 3)").
Public Function VlaLastRaisedMsgId() As String
    If VLA_Provenance.VlaACellIsCalling() Then Exit Function
    VlaLastRaisedMsgId = mLastRaisedId
End Function

' METAPROOF.1: the finished words of that same refusal, slots filled.
Public Function VlaLastRaisedMsgText() As String
    If VLA_Provenance.VlaACellIsCalling() Then Exit Function
    VlaLastRaisedMsgText = mLastRaisedText
End Function

' METAPROOF.1: forget it - a proof clears before the call it watches, so
' an earlier refusal cannot answer for this one.
Public Sub VlaClearLastRaisedMsg()
    mLastRaisedId = ""
    mLastRaisedText = ""
End Sub

' Same embedded-{slot}-scan shape as VLA_English.bas's own
' SpliceEmbeddedSlots, over a flat name/value ParamArray instead of
' that function's bn/bv bound-form Collections - a template here only
' ever substitutes a plain string, never a VLA form, so the heavier
' form-substitution machinery (FormSubstitute) would be a mismatch, not
' a reuse.
Private Function SubstituteSlots(ByVal tmpl As String, ByRef kv As Variant) As String
    Dim r As String, i As Long, openPos As Long, closePos As Long
    i = 1
    Do While i <= Len(tmpl)
        openPos = InStr(i, tmpl, "{")
        If openPos = 0 Then
            r = r & Mid$(tmpl, i)
            Exit Do
        End If
        closePos = InStr(openPos, tmpl, "}")
        If closePos = 0 Then
            r = r & Mid$(tmpl, i)
            Exit Do
        End If
        r = r & Mid$(tmpl, i, openPos - i)
        r = r & CStr(SlotValue(Mid$(tmpl, openPos + 1, closePos - openPos - 1), kv))
        i = closePos + 1
    Loop
    SubstituteSlots = r
End Function

Private Function SlotValue(ByVal slotName As String, ByRef kv As Variant) As Variant
    Dim i As Long
    For i = LBound(kv) To UBound(kv) Step 2
        If CStr(kv(i)) = slotName Then
            SlotValue = kv(i + 1)
            Exit Function
        End If
    Next i
    Err.Raise 5, "VLA-Messages", "RaiseMsg: no value supplied for slot '{" & slotName & "}'"
End Function
