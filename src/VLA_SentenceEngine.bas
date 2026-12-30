Attribute VB_Name = "VLA_SentenceEngine"
Option Explicit
Option Private Module
Public Const VLA_SENTENCEENGINE_VERSION As String = "AXM.14"
' AXM.14 (slice 3): an If compares as a control does (the owner's ruling
' at the first slice's pass). CondForm, the one writer of a comparison,
' writes one of the six operators over the order the runtime's
' VlaCompare gives the two values, (> (vlacompare l r) 0) where it wrote
' (> l r), for a condition wherever one is read: an If and its Otherwise
' if, a While, an Until, and each side of an and or an or. So two
' numbers a cell's formula holds equal are equal to an If, 0.1 + 0.2 and
' 0.3 among them; two texts are compared with their capitals set aside,
' as a cell's = compares them; and a number beside a text is the lesser
' and never its equal, under both backends, where a compiled If held a
' number equal to the text of its digits and stopped on any other text.
' An idiom (contains, starts with, is empty, is divisible by) is as it
' was. ControlCondForm, a control's own writing of the six, is gone: a
' control and a condition are written by the one function.
' LE.12 (found at slice 2): a phrasebook names its own words that negate.
' DispatchVocabForm reads (negating-word "nunca"), one word a declaration,
' in quotes, of the letters the tokenizer makes a word of (NegatingWordOf),
' and hands it to VLA_English.RegisterNegatingWord; any other shape is
' refused as english-vocab-negating-word, and a reset of the grammar
' forgets the words as it forgets an alias. The port's loader reads the
' same form (core\src\english\vocab.rs), and its second reading of a
' refused sentence takes none of the words out. Nothing else in the
' reference reads them yet.
' LE.12 (found at slice 2): an apostrophe inside a word. EnTokenize
' refuses "Don't" and "Bob's" with a hint of their own, the word named as
' it was written (ApostropheWord, RefuseApostropheInWord); the refusal is
' english-unknown-character as before, and an apostrophe that begins a
' word keeps the hint it had.
' LE.12 (found at slice 2): three seams of the port's second reading that
' the reference lacked, none of them read by the reference yet. The place
' of the statement no rule reads (mUnreadAt, which ParseStmt sets where it
' raises english-parse-error and EnglishUnreadPlace hands back); the words
' a block's first line begins with as one list (EnglishBlockOpeners, which
' OpensBlock reads); and a phrasebook's alias words, listed
' (VLA_English.KeywordAliasesInto, emptied here with the aliases).
' AXM.14 (slice 2): a control that allows a difference. "Cell B9 must be
' within 5 of cell C4." and "Cell B9 should be within 5% of cell C4." are
' read (ControlWithin, which ControlOfAValue hands "be within"): the
' difference allowed is any value, and one said last as a percent, "5%"
' or "5 percent", is a percent of the value after "of" and the whole of
' the difference (WholePercent). It is read into a third name,
' vla-control-allowed, and the control is one call, (vlacontrolwithin
' <line> "<modal>" "<said>" vla-control-left vla-control-right
' vla-control-allowed), said being "is within" or "is within percent
' of". "must not be within"
' is refused as every "not" outside the five is; "within" out of its
' place, and roughly, approximately, about and around, which allow a
' difference and name no number, are refused by name under
' english-control-tolerance, which now names the word.
' AXM.14 (slice 1): a control's comparison is its own writing
' (ControlCondForm). Where the comparison is one of the six operators,
' "equal", "be at least", "be less than" and their kin, the operator is
' asked of the order the runtime's VlaCompare gives the two values,
' (= (vlacompare l r) 0), and between two numbers that is the order a
' cell's formula holds: equal to fifteen significant digits is equal. It
' was VBA's own operator over the two, to which a cell holding =0.1+0.2
' is not 0.3. An idiom ("contain", "be empty", "start with") is the
' condition's own form as before, and so is every comparison of an If.
' AXM.2 (slice 2): a control compares its two values only where each is
' one value a comparison can take. ParseControl hands a control of two
' values to the runtime's VlaComparable first: where it says yes, the one
' call of VlaControl as before; where it says no, an error value a cell
' shows (#N/A) or a list, a call of VlaControlUnchecked, which records
' the control as not checked. VBA stopped such a comparison in its own
' words, "Type mismatch", and the run with it (the item's Found 5). A
' control that searches a range or a column is as it was: the search
' passes over a cell that shows an error.
' AXM.2 (slice 1): the act seam, and the control, its first arm
' (docs/SINGULARITY.md, Stage 1.1). A sentence is one of four acts, and
' which one is read from its tokens before a word of it is parsed
' (RowAct): a question ends with a question mark, which EnTokenize gives a
' token of its own where it gave a period; a control says must or should
' as a bare word, anywhere; a topic line ends its row with a colon and
' opens no block; every other sentence is a directive, the whole grammar
' before this item, read by the code that read it. ParseStmt asks the seam
' once and dispatches on its answer alone, and EnglishToVla's loop asks it
' before a first word is looked at, so "To must:" is refused as the
' control it would be. A control (ParseControl) is a value, must or
' should, one of the comparisons a condition makes, and its value, "Cell
' B9 must equal cell C4.", or a range or a column searched for a text,
' "Column G should not contain "Unpaid"."; it stands on a row of its own
' at the top of a program (mTopSentence) and is translated to forms the
' language has: each side read once into a name of the engine's own, the
' condition over the two names, and one call of the runtime's vlacontrol,
' which the item's second slice writes. The comparisons are one table
' (CondRow), read by ParseCondSimple and by the control, so that a
' comparison granted to one is granted to the other; CondAfterModal says
' a condition's phrase as it stands after must or should. A question and
' a topic line are refused by name until their arms are built, as is
' every shape of a control this slice withholds. And a cell said with its
' sheet as Excel says it, Summary!B9, is that cell where a value is read
' (ParsePrimCore's last arm, IsCellSaidBare), as it was where a place is
' named.
' G-PARAPHRASE: the engine's half of saying a thing more than one way. A
' word shaped like a cell is the cell where a value is read, "Set total to
' B2 plus 1." (ParsePrimCore's last arm), and the word range that ends a
' function phrase's words may be left out before a range said bare, "the
' sum of B2:B10" (TryFunctionPhrase, RangeSaidBare; there and nowhere
' else, a bare range being no value). A rule that would make a name
' of such a word no longer ends the walk: it steps aside, the walk keeps
' the word (mCellNamed) and raises LX.13's lesson only when no later rule
' takes the sentence, so "Set A1 to 5." and "Add border to A1." are the
' phrasebook's (TryPhrase, ParseStmt). The Create declaration stands aside
' for a sheet, "Create a sheet called Report." (CreateNamesASheet). And
' "this sheet" is never a sheet called this: the bare word is refused where
' a sheet is named (MatchRefToken), since a name may now stand before its
' word. Each is the port's arm, core/src/english, written again.
' And the phrasebook audit asks a shape twice before it calls it one that
' never fires (AuditCrossRuleShadow): with each reference in quotes, as it
' did, and where an earlier rule takes that sentence, with each a bare
' token of its own shape (CategoryBareValue), since a rule that reads a
' range now stands after its twin that reads a cell with no word between
' them to tell the two apart. The port's twin of the audit is a test,
' core/src/english/audit.rs, written from this one the same day.
' SEC.35: a formula in a cell of any open workbook can call a public
' Function of this module by its name. These are not for cells, and each
' asks VLA_Provenance.VlaClosedToCells first: EnglishToVla, EnglishToVba,
' EnglishRenderForm, EnglishRenderText, EnglishRenderSelfCheck,
' EnglishTokenReport, EnglishLastErrorLine, EnglishClickHandlerNames,
' EnglishClickHandlerProcs, EnglishLastClaim, EnglishLoadVocabulary,
' EnglishExpandedVocabularyText, EnglishSourceHash,
' EnglishRuleCoverageReport, EnglishVocabHasRawForm,
' EnglishLoadVocabularyText, EnglishDiffVocabularyText,
' EnglishDiffVocabulary, EnglishVocabStats, EnglishLoadedSourcesReport,
' EnglishResolveCheck, EnglishRuleUsage, EnglishRuleUsageCount,
' EnglishLintReport, EnglishRuleCount, EnglishListRefSlots,
' EnglishRuleSource, EnglishListPhrases, TranslatedPathFor,
' EnglishTranslateToVla, EnglishTranslateToVba, EnglishLastNotes,
' EnglishListFunctionWords, EnglishAuditPhrasebook and EnglishAuditText.
' The module says Option Private Module, which keeps its functions out of
' Excel's lists and closes nothing by itself.
' P-PRELUDE, its first slice, the instrument: behind VLA.mProfileOn alone, a
' phrasebook's load counted and timed, its tests apart (mProfLoads and its
' kin), and the load's two calls into VLA each named to VLA.bas just before it
' is made (VLA.mProfCaller), a macro call's VlaExpandText in
' ExpandVocabMacroCall and the republish's VlaCompileToForms, so that each is
' counted against a row of its own, and the vocabulary each carried kept with
' its calls (mProfVocabTexts). Nothing changes with the switch off.
' VLA.18: the phrasebook's two gates read a text as the reader reads it.
' VocabTextHasRawForm (SEC.2) and VocabRequiresScan (F.10) each walked the
' raw source text by a copy of the reader's rules, which a raw string
' (#"..."#) would mislead, and which already differed from the reader:
' a head after a line break, a tab or a comment went unseen, and a
' requirement's value read a backslash before any character as an escape.
' Both now read VLA.VlaListHeads, every list's head by the reader's own
' tokens, still from the raw source text before any macro expands; a
' requirement's line is its "(" token's, RequiresLineOf and
' RequiresReadValue retired. EnglishVocabHasRawForm exposes the SEC.2 gate
' pure for the self-test. The port's vocab_text_has_raw_form and
' vocab_requires_scan read list_heads the same way.
'
' F.18: two latent bugs the refusal golden found (PORT.6, slice 6f).
' ParseStmt's Case "get" line stood twice, so the first, empty, arm matched
' and the standalone-Get guard never ran; it is one line now. AddPhraseRule
' reads the template and joins the signatures before any of its five Adds,
' so a template that does not read leaves the rule store the length it was
' (it used to leave mPatItems one longer, and EnglishResetGrammar carried
' the misalignment into the built-in zone for the rest of the session).
' TemplateForms raises its refusal once, with the reader's detail or none.
' U.31: IsReservedName gains the seven reserved identifiers it lacked
' (return, gosub, global, scale, circle, decimal, longlong): a value or a
' step of such a name checked clean and failed to compile; each is refused
' where the name is made, as the other reserved words are.
' PORT.6 (slice 6b): EnglishTokenReport writes EnTokenize's reading of a
' text, one token per line with its line number, for the token golden
' (scripts/tokenize_golden.txt, written by VlaWriteTokenGolden in
' VLA_Tests.bas) that holds the core's tokenizer to this one.
' LE.11: EnglishPhraseRows hands back each row's category in place of
' header rows - a sentence's first word, a built-in shape's included
' (PhraseShapeCategory), and "value" for each function word and phrase -
' so "What can I say?" can show it in a column of its own and filter on it.
' LX.14 (slice 2): function phrases. A -function directive may declare a
' phrase of several words - fixed words, one hole ({x:value}, or a range,
' column or cell reference), at most one closing clause of fixed words and
' one alternation - with a template for its target (RegisterFunctionWord,
' which audits each as it registers). ParsePrimCore tries a phrase,
' longest first, before any one-word reading (TryFunctionPhrase); once its
' words have matched it completes or is refused there, from where its
' sentence began (ParseStmt records mSentenceStart). A form target was a
' crash before; english-function-word-not-one-word is retired.
' LX.14 (call 2): a program's own "To <word> of <param>:" masks a
' vocabulary's one-word head inside that program instead of being refused
' (CheckDupAction), and leaves a note for Check (EnglishLastNotes); the next
' translation gives the vocabulary's word back (RestoreMaskedWords). A
' parameter, a plain step or a value word of the same name masks nothing,
' since "<word> of" is now read before a value word. The engine's own
' words still refuse.
' U.30: CheckName refuses a name the code Frazaro writes calls by name
' (IsEngineCallName: VBA's functions, Excel's objects, and what the
' engine's own function words compile to), wherever a name is made. A
' program's own procedure of that name answered those calls first on
' both backends, and a variable of that name broke them in compiled code
' alone. IsReservedName gains the rest of VBA's reserved group that len
' and abs belong to, the conversions among them.

' SEC.2: EnglishLoadVocabulary's raw-consent gate result codes. Plain
' Long + Const, not an Enum - this codebase's own 27 modules use Enum
' nowhere else. Declared HERE, in the module's own top-of-file
' Declarations block, not near where they're used (EnglishLoadVocabulary,
' far below) - three live compiles (owner-caught) demonstrated in
' sequence that VBA requires every bare module-level Const/Dim/Enum/Type
' declaration to live together in this one block, before the first
' Sub/Function/Property in the module, full stop - not merely "declared
' above its own first use," which is what the second attempt (still
' misplaced, just relocated to a different mid-file spot) got wrong.
Private Const RawConsentDeclined As Long = 0
Private Const RawConsentWorkbook As Long = 1
Private Const RawConsentDevice As Long = 2
' SEC.11, 0.5.3: where a remembered raw-consent grant is filed - the
' registry section under "Frazaro" for device scope, and the prefix of
' the CustomDocumentProperty name for workbook scope.
'
' The "V2" is the whole point, and it is a deliberate owner decision
' rather than a naming accident. Every grant written before 0.5.3 is
' keyed by the OLD 32-bit polynomial value; after SEC.11 no such key can
' ever match again, so every one of them is dead weight. Giving the new
' generation its own section means old and new keys CANNOT collide even
' in principle, the re-prompt is guaranteed rather than merely likely,
' and the stale entries sit inert under a name that says what they are.
'
' Nothing migrates and nothing is deleted, both on purpose. Re-prompting
' is the fail-safe direction - the worst case is that a person is asked
' once more about a phrasebook they already trust, which is exactly the
' question SEC.2 exists to ask. And SEC.10 is about to move workbook-
' scope consent device-side anyway, so any migration machinery written
' here would be thrown away before it ever paid for itself.
Private Const RAW_CONSENT_SECTION As String = "SEC2RawConsentV2"
' PPROF.0: EnglishToVla gains the translate-side half of P-PROF's
' per-phase timing (VLA.bas's own PPROF.0 note has the full mechanism
' and gating reasoning) - trans-tokenize/trans-build, behind the same
' VLA.mProfileOn switch VlaTranspile's compile-side phases check, added
' specifically because P-TOK's own named hotspot (TokAt, this file -
' positional Collection indexing, confirmed still present) lives here,
' not in VlaTranspile, and the archived compile-side phase list never
' covered it. Zero cost when the switch is off: Timer is never read.
' EDITIONMANIFEST.1: EnglishAuditPhrasebook now also accepts a single
' pre-built Variant array (VLA_Build.bas's own per-edition phrasebook
' chains, assembled at runtime) alongside its existing ParamArray of
' literal paths - VBA has no array-unpacking syntax, so a caller
' holding an array couldn't spread it across positional arguments the
' way every existing caller already does. See the function's own
' header, just above its body, for the detection rule.
' LX5.2: split out of VLA_English.bas (BETA_ROADMAP.md's LX.5, phase 2)
' - this module is the language-neutral sentence machinery: grammar
' registration, the DCG phrase-matching engine, G-RENDER, statement/
' condition/expression parsing, vocabulary-file loading/diff/profiling/
' audit tooling, sub-assembly bookkeeping, diagnostics, and the Public
' front door (EnglishToVla and friends - kept their exact names; VBA
' resolves an unqualified Public call project-wide regardless of which
' module hosts it, so this move needed no caller-side change anywhere
' in the project). VLA_English.bas keeps only this language's own
' vocabulary tables (NumberWord/OrdinalWord/ExprOpWord/IsNoiseWord/
' SkipArticles/IsColorWord/SlotDesc/StrayCharHint) and LX5.1's
' keyword-alias seam - see its own header for the full reasoning and
' the variable-usage audit that decided this exact boundary. A
' phrasebook's (keyword-alias "si" "if") directive still resolves
' through VLA_English.RegisterKeywordAlias; CanonicalizeStructuralWords
' still runs (from VLA_English.bas) right after every EnTokenize call
' below that feeds ParseStmt.
' Below this point is VLA_English.bas's own pre-split header,
' unedited: the DCG design spec and the full development changelog
' this module's code carries forward from where it was written.

' PROLOG.1: UnifyForm (G-RENDER's own one-way unifier, the FormSubstitute
' inverse) is now a thin pass-through to VLA_Unify.UnifyOneWay
' (VLA_Unify.bas, new module) rather than its own implementation -
' BETA_ROADMAP.md's own PROLOG entry, "the unifier is substrate, not
' engine-private." Read in full before touching it: every one of
' UnifyForm's four cases (bare {name} slot, glued slot make-{d}/xl{d},
' literal atom, list recursion) turned out to be completely DSL-
' ignorant on inspection - the glued-slot branch is pure prefix/suffix
' string arithmetic over its own two arguments, nothing English-
' specific about it - so there was no atom-level hook left to keep
' here; UnifyForm is a one-line call now, not a partial reimplementation.
' One real behavior change rides along, found by reading UnifyForm and
' its own RenderBoundLookup together rather than assumed: the original
' never checked that a slot NAME repeated within one template bound the
' same value both times (RenderBoundLookup silently returned whichever
' occurrence it scanned first); VLA_Unify.UnifyOneWay now enforces that,
' real unification's own rule. See VLA_Unify.bas's own header for the
' real corpus case this protects (english_expanded.vla's own
' "paste-values", two templates - one with distinct {a}/{b}, one
' reusing {r} twice for the paste-in-place shorthand) and
' VLA_Tests_Query.bas's own TestGRenderUnify (via TestDSLs) for the pin.
' LX2.0: this module's 96 of 97 raw Err.Raise refusal sites now route
' through VLA_Messages.RaiseMsg with a stable id - SD-2/LX.2. The 97th
' (EnglishAuditText's cleanup, ~line 7606) is a bare re-raise of an
' already-caught error, not an origination of new English text, and
' stays raw by design, same category as VLA_IDE.bas/VLA_Interpreter.bas's
' own exceptions. Several ids share text with a sibling call site
' elsewhere in this file (the "extra words after the first statement"
' and "Program file not found" refusals each fire from 2-3 places).
' Several templates needed literal curly braces moved out of the stored
' template text and into a passed value (e.g. "example", "{name}") since
' this file's own domain is slot syntax, which uses {name}/{name:category}
' literally in several messages - VLA_Messages.bas's own header explains
' why that is safe (substitution is a single, non-recursive scan).
' Rendered text and Err.Number/Err.Source are unchanged (verified by
' manual trace at migration time for every site).
' RULECOVERAGE.0: BETA_REARVIEW.md's AS.1, VBA-native this time - see the
' owner's own "why isn't this shipped with Frazaro" challenge to the
' PowerShell-only version. EnglishRuleCoverageReport (new, public) does
' a fresh EnglishResetGrammar+EnglishLoadVocabulary, the same contract
' EnglishExpandedVocabularyText already uses, then walks mPatItems in
' registration order bucketing each rule by mRuleTestCounts (new state,
' populated in RunVocabTest via BumpUsage's own remove-and-readd
' counting idiom, keyed by mLastRuleIdx - the REAL rule TryPhrase
' matched, not a text-position guess). Strictly stronger than tools/
' check_rule_coverage.ps1's own positional heuristic: a shadowed rule
' whose "own" test-success actually fires an earlier, more general rule
' (F.4's own found instance) shows a real 0 here, where the PowerShell
' scanner - reading only where the text SITS - would still show 1.
' "Phrasebook Test Coverage" ribbon button (VLA_Build.bas) and
' EnglishIdeRuleCoverageReport (VLA_IDE.bas, Save-As export, same shape
' as Export Expanded Phrasebook) wire it to the UI. Not yet
' owner-verified.
' G6.0: list-valued slots - {name:cat-list} (cat one of text/range/
' cell/column/sheet/color) parses one or more comma-separated
' MatchRefToken items (the extracted, shared body of every singular
' typed slot's own token-consumption logic - TryPhrase used to inline
' this once per category; now every category and every "-list" sibling
' call the same function), lowering to a new runtime primitive,
' `(array item1 item2 ...)` (VLA.bas's EmitExpr, VLA_Interpreter.bas's
' EvalExpr) - deliberately NOT a LISTOPS primitive, since a pivot's
' field names are a real value the emitted/interpreted PROGRAM uses,
' never expand-time compiler data (LISTOPS-STDLIB's own "different
' family from the runtime accessors" line, the mirror image of it).
' Oxford comma REQUIRED, by construction rather than a rejection rule:
' "and" is only ever consumed as a silent no-op immediately after an
' already-consumed comma, never as a standalone separator - so "rows of
' A, B and columns of C" (pareto.txt section 10's own motivating
' sentence) stops the rows list cleanly at "B" with zero lookahead
' against the surrounding pattern, while a genuinely dropped Oxford
' comma on a real 3-item list produces the ordinary "I understood... -
' then expected X but found Y" refusal every other slot failure already
' gives, not a silent misparse. Unblocks G-PIVOT's own still-open
' pivot-rows/-columns/-filters and L-PIVOT-HELPERS (both named G6 as
' their dependency) and dropdown-list; also lets a future multi-column
' sort generalize past sort-two's own fixed two-slot shape. No caller
' wired into the real corpus yet - shipped as infrastructure, matching
' how LISTOPS-STDLIB's own functions shipped ahead of any real caller.
' Two item categories pinned (TestG6, VLA_Tests_Grammar.bas), not one,
' to prove the mechanism is generic: text-shaped and column-shaped
' (RefShapeOk's own IsColLetters, reused unchanged).
' GEXPANDERLINT.0: BETA_REARVIEW.md's AS.1 scoping pass - "Export Expanded
' Vocabulary" now returns house-style, pretty-printed text (VLA_Lint.
' VlaLintFormat over GEXPANDER.0's own flat blob) instead of one line per
' directive forever. Owner's own standing preference: every .vla this
' project writes is linted by default, not just the two hand-edited
' corpus files VlaLintCheck already gates. See EnglishExpandedVocabularyText's
' own comment for the reuse argument (SplitSegments already accepts
' GEXPANDER.0's flat text as valid input, so this is a re-flow of forms
' already built, not a second formatter). TestGExpander's three text-shape
' assertions (splice-flattening, row-tag placement) updated to match the
' new multi-line rendering, hand-derived against VLA_Lint.bas's own PpForm
' (english-vla/test-success are IsDirectiveShaped, so both ALWAYS
' verticalize as "(head arg1" / "  arg2)", regardless of width) - not yet
' live-verified, needs an owner run.
' ANTONYMSWEEP.0: BETA_REARVIEW.md's ANTONYM-SWEEP - the five hand-
' copied verb-antonym macro pairs (hide|unhide column, wrap|unwrap
' text, merge|unmerge range, protect|unprotect sheet, hide|unhide row)
' refactored through two real generators, both pure vocabulary
' additions (scripts/english.vla) - no VBA engine change at all, same
' as COLOR-FAMILY. `bool-antonym-family` (target-and-property shape,
' a boolean flip: hide-column, wrap-text, hide-row - 3 of 5) and
' `method-antonym-family` (target-and-method shape, the antonym is two
' method names: merge-range - 1 of 5), both deriving the negative
' macro's own name via QUASIQUOTE's `(symbol "un" name)` fusion, never
' needing LISTOPS at all (this is a generator CALLED ONCE PER PAIR,
' TABLE-FAMILY's own shape, not a table-walking recursive one -
' ANTONYM-SWEEP's roadmap entry names both QUASIQUOTE and LISTOPS as
' its gate, but only the former turned out load-bearing). Every
' generated macro is byte-for-byte what the hand-written pair used to
' emit; the english-vla rule and test-success proofs for each pair are
' UNTOUCHED - G11r's own {d:hide|unhide}-style glued-identifier
' dispatch already reaches whichever macro name results, hand-written
' or generated, so only the macro PAIR itself needed replacing.
' protect-sheet/unprotect-sheet (1 of 5) stays hand-written on purpose,
' table-to-range's own precedent - its keyword-argument-plus-extra-
' parameter shape genuinely does not fit either family. `TestAntonymSweep`
' (VLA_Tests_Grammar.bas) wired into VlaSelfTest right after
' TestListopsDepthSafety.
' ATROW.0: BETA_REARVIEW.md's LISTOPS-PROVENANCE - a rule/test/macro a
' generator produces from row N of a table must be traceable to row N,
' not just to the generator's own call site (today every spliced form
' inherits the call site's line only - fine for a five-line antonym
' pair, not fine for fifty rules from one call). Needed real design,
' not just a wider error string, so a new (at-row label form) directive
' joins "begin" as a second transparent wrapper DispatchVocabForm
' recognizes structurally: label rides through untouched (rowTag, a new
' parameter threaded everywhere startLine already was - begin passes it
' to every sibling unchanged, at-row is the only place it ever changes,
' ExpandVocabMacroCall/RegisterVocabMacro/RunVocabTest/RunVocabFailTest
' all take it too now), and ProvLoc appends "(label)" to every failure
' inside that form - test-success/test-fail proof failures, a macro's
' own arity mismatch, its own reserved-name refusal, an unrecognized
' directive - all of it, not just one message string. rowTag="" (every
' existing rule, untouched) reproduces the OLD wording byte-for-byte -
' ProvLoc's own guard is `If Len(rowTag) > 0`. test-success/test-fail
' are QUEUED at dispatch time and RUN later (EnglishLoadVocabularyText's
' own second pass) - rowTag is captured into a new parallel collection
' (testRowTags) the same moment testLines.Add startLine already is, not
' read live from a global at failure time, for the identical reason
' startLine itself was never a global. Not LISTOPS-only: usable today,
' by hand, in any large hand-written block - TestAtRow's own last pin
' proves the actual future shape (a generator's own expansion emitting
' several at-row-wrapped children, nested begin inside each) works
' today, without LISTOPS existing yet, because the mechanism only cares
' about splicing and dispatch, never about how the forms got generated.
' The load-time half above was the first cut; the owner's own follow-up
' asked for the emitted-CODE half too - a row's own provenance visible
' in the COMPILED VBA's trailing comment, not just in an error message
' at load time. RegisterVocabMacro now rewraps a row-tagged macro's own
' TEMPLATE half (signature/docstring untouched) in (gen-row "label"
' ...), a new form VLA.bas's EmitStmt recognizes structurally alongside
' at-line - so EVERY future call to that macro, in ANY program, emits
' with a trailing " vla-row:label" (separate from, never combined into,
' the existing " vla:N" line-tag). Deliberately carries NO ObjPtr/
' TagLine involvement at all: label is ordinary DATA inside the
' template, copied by Substitute like any other literal, so gen-row can
' never suffer the S3.1 heap-address staleness bug the line-tag system
' already had to fix once - see VLA.bas's own mGenRow declaration and
' MapTag's widened gate for the full reasoning. mGenRow joins mAtLine
' in VlaFrame's snapshot (twenty fields now, was nineteen) for the same
' reentrancy discipline every other per-compile module variable already
' gets. TestGenRow (VLA_Tests.bas, 2 assertions) pins the emitter
' mechanism directly; TestAtRow's own two new pins (now 9 total) prove
' the full round trip - an at-row-tagged macro's real compiled output
' carries the tag on every call, and an ordinary macro's does not.
' TABLEFAMILY.0: BETA_REARVIEW.md's TABLE-FAMILY, the first real generator
' macro METAVOCAB's own mechanism carries - not a test of the mechanism
' (TestMetaVocab already did that with synthetic macros), the mechanism
' put to real use in scripts/english.vla. table-property-family
' (english.vla) generates table-style/table-totals-on/table-totals-off's
' own (defmacro (name n ...) doc (set! (. (activesheet.listobjects n)
' property) value)) / (english-vla ...) / (test-success ...) triple.
' `name` and `property`, bare symbols, substitute as a WHOLE value into
' the nested defmacro's own head position and its set!'s member-access
' position respectively - exactly the "bare symbol passed as a whole
' argument into a nested (defmacro (nameparam n) ...)" TABLE-FAMILY's
' own roadmap entry named as already working. The three macros do NOT
' share one arity (table-style's VALUE is a second user-supplied slot;
' table-totals-on/-off's is a fixed true/false with no second slot at
' all), so the generator threads it rather than assuming a uniform
' shape: a trailing `& extras` rest param collects zero or more bare
' param names from the generator's own call and splices them, in
' order, after `n` in the generated macro's signature - zero items
' vanishes cleanly (no dangling "&"), never surfacing in any generated
' macro's own signature since none of these three instances actually
' need a rest param there. `value` is a separate, ordinary argument,
' bound to whatever the generator's call passes - the bare symbol that
' names the just-spliced extra param, or a fixed literal, either way
' whole-value substitution, never gluing. Every generated macro, call
' template, and test-success form is byte-for-byte what the hand-
' written macros used to emit - scripts/instructions_golden.vla's own
' table-style/table-totals-on/-off lines are untouched by this pass.
' METAVOCAB.0: vocabulary that writes vocabulary. The loader's dispatch
' (formerly one flat If/ElseIf inside EnglishLoadVocabularyText's own
' loop) is now DispatchVocabForm, a Sub that calls itself: its final
' Else used to raise "unrecognized top-level directive" immediately;
' now it first tries ExpandVocabMacroCall, which expands the form as a
' call to a macro this file has carried so far (mVocabMacros) plus the
' prelude, via VLA.VlaExpandText's existing toFixpoint expansion - no
' new macro engine, the one VLA.bas already runs for defmacro/deflambda
' everywhere else. If that expansion changes nothing, the ORIGINAL
' message fires unchanged (a genuine typo looks exactly as it always
' did). If it changes something and the result is (begin dir1 dir2
' ...), each child is spliced back through DispatchVocabForm itself,
' recursively, so a generator macro's output is indistinguishable from
' rules a human typed by hand - including running through the SAME
' test-success/test-fail proof machinery. Nested (begin ...) - one
' generator calling another - is capped at 20 levels, a splice-depth
' guard only; VlaExpandText's own fixpoint expansion (VLA.bas's own
' 200-deep macro-recursion guard) does the actual macro-expansion
' work, once, per top-level form. Two real limits, stated plainly, not
' hidden: a generator can only build the TEMPLATE half of a rule from
' whole pre-written forms passed as arguments - it cannot glue a bound
' word into part of a new identifier the way make-{d} does, because
' defmacro's own Substitute has no such operation (only the English
' matcher's FormSubstitute does, and only for {slot} bindings); and
' generated rules carry no test-success proofs of their own unless the
' generator's own body emits them alongside its rules, same as any
' hand-written rule would need.
' APROPOSPLUS.0: apropos gains the English-sentence tier. AproposRulesBlob
' builds one "pattern -> template" line per loaded rule from mPatTexts/
' mPatForms (the same pair EnglishListRefSlots already reads), and both
' load-time call sites of VlaAproposCarry now pass it as a second
' argument (VLA.bas's own new optional parameter) alongside the macro
' text already carried - so a search for a macro name now also
' surfaces the English sentence that reaches it, and a search for a
' word that lives only in a sentence's own wording now finds it too,
' where before only macro names and docstrings were searchable. See
' VLA.bas's own APROPOSPLUS.0 note for the carry-mechanism half of
' this (VlaFrame's new field, threaded through VlaPushContext/
' VlaPopContext the same way AproposCarry already was).
' VOCABDIFF.0: structural vocabulary diff. EnglishDiffVocabularyText/
' EnglishDiffVocabulary compare two vocabulary sources by walking both
' through VLA.VlaReadFormsWithLines (the same reader every other vocab
' tool uses) and keying each top-level directive by its own stable
' identity - a rule's/override's pattern text, a test's sentence, a
' macro's name, a function word's phrase - rather than by line
' position, so a reflow or a reordering that touches no rule's content
' reports as no change (VLA.VlaWriteForm decides CHANGED vs UNCHANGED
' for a matched key). No new equality walker: the reader and the
' writer are the only machinery, both already load-bearing elsewhere.
' Deliberately does not attempt cross-language rule matching (a
' dialect file diffed against its own base reports as a full add/
' remove, correctly - recognizing "the same rule, different words"
' would need matching template forms up to slot-renaming, out of
' scope here); the intended use is two revisions of one vocabulary,
' or a staged candidate against a committed one. Read-only and
' state-independent - no EnglishResetGrammar, no rule registration,
' safe to run without touching whatever grammar is currently loaded.
' GROWLOOP.0: the row-loop family. Checked against the live grammar
' before writing anything: "Count <name> [down] from <a> to <b>:"
' already covered ascending and the safe bottom-up descending shape -
' a first draft invented a parallel "For each row from ... to ...:"
' surface before that check caught the duplication, reverted whole
' (see VLA_Tests_Grammar.bas's GROWLOOP.0 note for the fuller account).
' The one shape actually missing was a custom step for skip-N row
' loops ("every other row"), so Case "count" gained an optional "step
' <s>" clause: ascending steps by {s} as given; "down" negates it in
' the emitted form, (- 0 {s}), rather than asking the user to type a
' negative number - this grammar has no unary minus in words. Both
' EmitFor (VLA.bas) and ExecFor (VLA_Interpreter.bas) already evaluate
' the step slot as an arbitrary expression, not just a literal, so
' this needed no emitter or interpreter change at all - F.1's grammar/
' emitter ABI paying for itself exactly as designed.
' G8.0: number words and ordinals. NumberWord (the tokenizer's existing
' zero..twelve table) gains thirteen..twenty - safe unconditionally,
' checked against the whole vocab first, none of those thirteen words
' claimed anywhere else. Ordinals (first..twentieth) are deliberately
' NOT at the tokenizer: "first" is already reserved by mFnOf's "first
' of X" list-accessor idiom (first of found-items -> vlafirst) and by a
' shipped pattern-literal rule ("first {n} letters of"); a blanket
' rewrite the way cardinals get one would silently break both every
' time "first" appeared anywhere. New OrdinalWord is instead checked
' only inside ParsePrimCore's expr grammar, as a new ElseIf positioned
' right after the existing "<word> of <value>" check - reached only
' once that check has already failed, so "first of X" keeps first
' claim whenever "of" actually follows, and "first {n} letters of"
' (a pattern literal, never routed through this expr grammar at all)
' is unaffected regardless. Shipped example: a second delete-row rule,
' `delete {n:expr} row`, alongside the existing `delete row {n:expr}` -
' genuinely different word orders (quantity-after-noun vs. ordinal-
' before-noun), so two rules sharing one macro, not an alternation on
' one. "the" is a dropped noise word (IsDroppedWord) either way, so it
' has no place in either pattern.
' G7.0: slot defaults - {name:category=text}. IsSlotTok splits an
' optional '=text' off the category (last '=' wins) and hands it back
' through two new Optional ByRef params, hasDefault/defaultVal, that
' existing callers who don't ask for them never see - cat comes back
' stripped either way, so ValidateRuleItems/LintRule/EnglishListRefSlots
' etc. are unchanged. TryPhrase's slot Select Case now sets a matchOk
' flag instead of NoteFail-and-Exit-Function on every failure branch;
' after the Select Case, a default softens matchOk=False into val =
' defaultVal (pure substitution, never re-parsed) with p left wherever
' the failed parse left it - true for every parser here (ParseExpr/
' ParseCond/RefShapeOk all leave pos untouched on their own failure
' path, checked one call down to ParsePrimCore). ExpandedSignatures
' grows a "" (absent) branch for a defaulted slot alongside its normal
' piece, same present/absent duality IsOptTok already gets - so a
' defaulted slot audits like an optional, not like a second rule.
' BuildDispatchIndex needed no change: any typed slot, defaulted or
' not, already marks a rule universal (any token can start it), which
' is the same conservative bucket a default would otherwise earn.
' LX3.0: every identity-deciding LCase$ site now folds through
' VLA_Identity.Fold (invariant ASCII, never locale-dependent) - R6/SD-8.
' GEXPANDER.0: BETA_REARVIEW.md's G-EXPANDER. Every EnglishLoadVocabulary
' file load now writes a fully macro-expanded sibling next to the
' source (english_expanded.vla for english.vla) - every real directive
' DispatchVocabForm actually dispatches (english-vla/override/test-
' success/test-fail/defmacro/english-function/keyword-alias [LX5.1]),
' in the exact order it reaches them, rendered back to literal text via
' VLA.VlaWriteForm -
' AproposRulesBlob's own precedent (walk a loaded-forms collection,
' write each, join), applied to the whole directive stream instead of
' just phrase-rule templates. DispatchVocabForm already flattens both
' structural wrappers before a leaf is ever recorded: a generator's
' (begin ...) splice and an (at-row label ...) wrap are never
' themselves directives, so RecordExpandedForm only fires from the
' branches that ARE - meaning the artifact shows the POST-expansion
' grammar, never a generator's own one-line call. rowTag (the at-row
' label, threaded the same way ATROW.0 already threads it everywhere
' else) prints as a "; row: <label>" comment directly above the form it
' labels when non-empty, same LISTOPS-PROVENANCE half ATROW.0 shipped
' for load-time failures, now visible in the artifact itself. expTexts/
' expTags are new parallel Collections threaded through
' DispatchVocabForm/ExpandVocabMacroCall exactly the way testSents/
' testExps/.../testRowTags already are - no new module state, so nested
' or repeated loads can never see another load's leftovers. The write
' itself (WriteExpandedSibling) happens in EnglishLoadVocabulary alone,
' strictly after EnglishLoadVocabularyText returns - never reachable
' from inside ExpandMacros/VlaExpandText, which stay pure by LISTOPS-
' PURITY's own wall - and is best-effort: a write failure (read-only
' install dir, a locked file) never fails the vocabulary load itself,
' VlaRefreshBetaCopy's own "never fails the build" precedent for an
' auxiliary side artifact. The sibling's own header stamps the source
' file's mtime+size at read time, so a future static consumer (AS.1)
' can compare that stamp against the CURRENT source file on disk and
' refuse loudly on a mismatch instead of silently reading a stale
' expansion - the same fail-loud-over-silent-misreport instinct AS.6/
' F.12 already hold elsewhere in this file.
' LX5.1: BETA_ROADMAP.md's LX.5, phase 1 - the structural-keyword
' canonicalization seam. ParseStmt/ParseCond/ParseExpr/ParsePrim/the
' Oxford-comma list logic (887, 967, 4306, 4510-4540, 4916-4949) compare
' tokens against dozens of literal English words (if/repeat/until/times/
' while/for/each/in/stop/loop/increase/decrease/add/get/give/try/that/
' fails/when/clicked/create/define/done/otherwise/and/or/is/equals/
' greater/less/at/least/most/does/not/plus/minus/divided/joined/with/
' percent/of), not just the four headline ones LX.1 named - none of it
' goes through VLA_HeadTable's alias map, which only ever resolves
' EMITTED s-expression heads inside VLA.bas, never English sentence
' tokens. Rather than touch every comparison site, one new
' CanonicalizeStructuralWords pass runs right after every EnTokenize
' call that feeds ParseStmt (EnglishToVla's own translate path, and the
' five internal EnTokenize+ParseStmt pairs test-success/test-fail
' proofs, G-RENDER's self-check, and EnglishExplain each already ran):
' it rewrites any bare-word token a phrasebook has aliased (via a new
' `(keyword-alias "si" "if")` directive,
' DispatchVocabForm) to its canonical English spelling, so every
' downstream comparison keeps comparing against English unchanged -
' language-neutral by construction, not by rewrite. Same alias-map
' shape VlaHeadTableAliasMap already proved, staged one step earlier;
' same IsWordTok-only protection SkipArticles/IsNoiseWord already rely
' on, so quoted text and numbers are never touched. English's own load
' path registers zero aliases, so this is a no-op for the shipped
' product until a language file asks for it - verified by an unchanged
' VlaSelfTests()/VlaGoldens() diff. The Oxford-comma list grammar's own
' POSITIONAL consumption rule stays universal, fixed core syntax, per
' LX.1's own "keep, structural" ruling - only its trigger words go
' through the same table as everything else.

' =====================================================================
'  VLA_English - a DCG-style controlled-English front-end for VLA.
'
'  Pipeline:   English sentences -> VLA forms -> VBA
'              (every layer is plain text you can inspect)
'
'  The grammar is a set of phrase rules, each a DCG production:
'
'      sentence -> "set" var "to" expr        =>  (set! {v} {e})
'
'  written here as a pattern string with typed slots:
'
'      EnglishAddPhrase "set {v:var} to {e:expr}", "(set! {v} {e})"
'
'  Slot categories (the grammar's nonterminals):
'      {x:name}   one word, used as an identifier
'      {x:var}    like name, but marks the word as an assigned
'                variable (feeds auto-declaration)
'      {x:expr}   an English expression: numbers, "strings", names,
'                plus/minus/times/divided by/joined with
'      {x:cond}   a comparison: is / equals / is greater than /
'                is at least / is divisible by / ... with and, or
'
'  Sentences end with "." â€” one sentence, one statement. Control flow
'  is structural (built in), ending blocks with "Done.":
'      To <name>: ... Done.              define an action (a Sub)
'      To <name> of <param>: ... Give back <value>.   (a Function -
'          the name then composes everywhere: "tax of subtotal")
'      To [get] <name> using <p> of <default> and <q>: ...   (named
'          parameters; call: "tax using income of 5 and rate of 2",
'          omitted parameters take their defaults)
'      If <cond>: ... Otherwise, if <cond>: ... Otherwise: ... Done.
'      If <cond>, <sentence>.            one-line if
'      When <value> is <case>: ... When it is <case>: ... Otherwise: ...
'      Try: ... If that fails: ...       (recovery paragraph optional)
'      Repeat <n> times: ... Done.       (loop counter: "counter")
'      Repeat until <cond>: ... Done.
'      While <cond>: ... Done.
'      For each <x> in <coll>: ... Done.
'      Create a number/text/value/list/lookup called <x>.
'
'  Friendliness rules: "the/a/an/please" are noise words; number words
'  zero..twelve work; assigned variables are auto-declared; loose
'  sentences outside any "To ..." become (sub main () ...).
'
'  Public API:
'      EnglishToVla(text)                 -> VLA source
'      EnglishToVba(text)                 -> VBA source
'      EnglishCompileToModule(text, name) -> inject into a module
'      EnglishAddPhrase(pattern, template)-> extend the grammar
' =====================================================================

Private mPatItems As Collection    ' each item: Collection of pattern tokens
Private mPatForms As Collection    ' F.2: parallel - template pre-parsed
                                    ' into forms (Collection of top-level
                                    ' forms). AddPhraseRule refuses to
                                    ' register a rule whose template
                                    ' doesn't parse as at least one form -
                                    ' forms are the only path a rule's
                                    ' template ever takes (the dual-path
                                    ' era, and its Replace()-text fallback
                                    ' mPatTmpls, retired once F.2's own
                                    ' closure bar was met - see
                                    ' BETA_REARVIEW.md's F.2 entry).
Private mLastRenderUsedFallback As Boolean  ' G-RENDER: set by
                                    ' RenderExprForm whenever an
                                    ' :expr/:cond binding fell outside
                                    ' the known operator table and was
                                    ' spliced in as raw VLA text instead
                                    ' - EnglishRenderSelfCheck reads this
                                    ' right after each render call to
                                    ' know which results are round-trip
                                    ' testable and which aren't.
Private mInited As Boolean

Private mPreludeCount As Long      ' rules 1..mPreludeCount are built-in
Private mPatTexts As Collection    ' original pattern strings (for messages)
Private mPatSigs As Collection     ' rule shape signatures (for lint checks)
Private mSigOwner As Collection    ' G3 perf: one exact signature string -> the
                                    ' earliest rule index that claims it (the
                                    ' same "first match always wins" semantics
                                    ' real dispatch enforces) - turns the
                                    ' override-target lookup and the duplicate-
                                    ' shape check from O(corpus size) per
                                    ' registration into O(this rule's own
                                    ' signature count). See AddSigOwner/
                                    ' RebuildSigOwner for how it stays correct
                                    ' across overrides and EnglishTryRule's
                                    ' snapshot/restore.
Private mLintWarnings As Collection ' accumulated lint warnings

' Step mapping: each translated statement gets a number and its
' sentence text, so runtime errors can point at the user's sentence.
Private mStepCount As Long
Private mStepTexts As Collection
Private mStepTracking As Boolean   ' set True in EnsureInit (default on)
Private mLineMarks As Boolean      ' TER-10: at-line alone, for the
                                   ' interpreter - EnglishLineMarks

' Action signatures and recorded calls, for translation-time call
' checking (converts would-be VBA compile errors into clean messages).
Private mActNames As Collection    ' lcase action names
Private mActParams As Collection   ' parallel: Collection of lcase param names
Private mActReq As Collection      ' parallel: Collection of "1"(required)/"0"
Private mCallNames As Collection   ' lcase action name per recorded call
' G-PROLOG slice 2: the range lint's records (ValidateQuestionRanges).
' Per clause sentence: its head relation, its cell, the relations its
' conditions read. Per question: its relation, its rules range, its line.
Private mRuleCellRels As Collection
Private mRuleCellAddrs As Collection
Private mRuleCellBodies As Collection
' G-PROLOG slice 3: ...and per clause sentence the tables its conditions read,
' and its line (ValidateRelationTableNames).
Private mRuleCellTables As Collection
Private mRuleCellLines As Collection
' G-PROLOG slice 5: ...and whether its sentence chose a first match with
' "otherwise" (ValidateFirstMatchCells).
Private mRuleCellFirst As Collection
Private mAskRels As Collection
Private mAskRanges As Collection
Private mAskLines As Collection
Private mCallArgs As Collection    ' parallel: Collection of lcase arg names
Private mCallTexts As Collection   ' parallel: the call sentence, for messages
Private mCallLines As Collection   ' parallel: the call sentence's line

' Aliases: "Define hot-pink as "#FF69B4"." at top level becomes a
' module-level Const, visible in every sub and unassignable.
Private mAliasNames As Collection  ' keyed lcase alias names
Private mAliasDefs As String       ' the (const ...) lines to prepend

' Worked examples: the first test sentence that matches each rule,
' keyed "r<index>". Populated as vocabulary tests run, shown beside
' patterns in EnglishListPhrases.
Private mRuleExamples As Collection
' AS.1: the REAL per-rule test-success count, keyed "r<index>" like
' mRuleExamples - but a genuine count, not just one worked example.
' Populated in RunVocabTest from mLastRuleIdx, the same real matcher
' TryPhrase already runs - this is a firing count, not a text-position
' heuristic (that's tools/check_rule_coverage.ps1's own, weaker, no-
' live-host substitute). Never suspended by mUsageSuspended - unlike
' BumpUsage/mUsageCounts (real-PROGRAM usage, S2's own reason those ARE
' suspended during test loading), a proof firing IS exactly what this
' counts.
Private mRuleTestCounts As Collection
Private mLastRuleIdx As Long       ' rule matched by the last TryPhrase
Private mPatSources As Collection  ' G3: per-rule provenance, lockstep with mPatTexts
Private mLoadSource As String      ' G3: the file being loaded ("" = API/direct)
Private mAuditMode As Boolean      ' G3: audits report what a load would refuse
Private mVocabMacros As String     ' L4: defmacro text carried by phrasebooks, load order
Private mIncludeLines As String    ' G12: top-matter (include ...) lines
Private mIncludeSeen As Collection ' G12: dedup keys, case-insensitive
Private mVocabMacroNames As Collection ' L4: keyed macro name -> carrying file
Private mTestsRun As Long          ' U.10: pass-proofs run since reset
Private mFailsRun As Long          ' U.10: fail-proofs run since reset
Private mLastLoadSource As String  ' U.10: the last load's source name
Private mLastExpandedBlob As String ' GEXPANDER.0: the last load's own expanded-form text
Private mProofSentences As Collection ' the readings: every proof's sentence the loads
                                   ' ran since EnglishReadingsInto asked for them, in
                                   ' order; Nothing unless it is asking, and after a reset
Private mUsageCounts As Collection ' S2: firing counts, keyed by display
                                   ' key ("rule: <pattern>" for phrase
                                   ' rules, "form: <construct>" for the
                                   ' structural form that claimed a
                                   ' top-level sentence). Keyed by TEXT,
                                   ' so counts survive grammar resets
                                   ' and vocabulary reloads.
Private mUsageKeys As Collection   ' first-seen order (a Collection
                                   ' hides its keys from enumeration)
Private mUsageSuspended As Boolean ' S2: True while vocab test: proofs
                                   ' run - a proof firing is evidence
                                   ' of loading, not of usage
Private mClaim As String           ' A4: the construct that claimed the
                                   ' current top-level sentence, for the
                                   ' Explain trace. First claim wins within
                                   ' a sentence (the OUTERMOST form is the
                                   ' headline); reset per top-level sentence
                                   ' by the translation loop and by Explain.
Private mLoopStack As Collection   ' enclosing loop kinds ("for"/"do"),
                                   ' so "Stop the loop." emits the right Exit

' B4: value-returning actions. mInFuncDef is true while a
' "To <name> of <param>:" body parses (gates "Give back" and flips
' Stop./failure exits to Exit Function). mUserFnWords remembers the
' function words a translation registered, so the NEXT translation
' can unregister them first - a program-defined word must not leak
' into programs that never defined it. mFnActNames feeds the
' duplicate-definition guard.
Private mInFuncDef As Boolean
Private mInRecovery As Boolean     ' B7: gates 'the problem' to Try recovery
Private mSawSheetChangeEvent As Boolean   ' IN.7: one 'When the sheet
                                    ' changes:' per program - see its
                                    ' dispatch site for why a second
                                    ' one is refused rather than
                                    ' silently overwriting the first
' IN.7 (button-click half): mClickCaptions guards one handler per
' button NAME (unlike sheet-change's single program-wide flag, a
' program may declare several - "one name, one definition" per
' caption, CheckDupAction's own discipline). The internal proc name
' each 'When "<caption>" is clicked:' compiles to is CAPTION-derived
' ("on:click:" & ClickHandlerSlug(caption), not a plain counter as
' first shipped) - compiled parity's own EmitStmt "make-button" case
' (VLA.bas) needs to compute the SAME target name independently, from
' nothing but the caption sitting in its own make-button call, and a
' counter has no way to be recomputed from outside the parse that
' handed it out. Two captions whose slug collides (punctuation aside,
' e.g. "Go!" and "Go?") would otherwise produce the same raw proc
' name and ride into VBA's own "duplicate declaration" compile error
' the moment Compile actually ran - mClickSlugs (below) catches that
' HERE instead, with words and a line number, the moment the second
' colliding caption is parsed, rather than leaving it to the
' pre-existing "VBA's own compile step is the loud judge" gap
' RecordSubDoc's own doc comment accepts for a LITERAL duplicate name
' (hand-authored VLA repeating a sub name outright is still that
' gap - this only closes the NEW way English itself can introduce one).
' mClickNames/mClickProcs are the parallel pair VLA_IDE.bas's
' InterpretProgram reads right after translating, to register each
' declared handler with
' VLA_Events - VLA_Events.bas's own mWb/mSrc idiom, at the English
' layer instead of the registry's.
Private mClickCaptions As Collection
Private mClickSlugs As Collection     ' Fold(slug) -> the FIRST caption that claimed it
Private mClickNames As Collection
Private mClickProcs As Collection
Private mUserFnWords As Collection
Private mFnActNames As Collection

' B6: using-style value actions. Keyed by lowercase name: the ordered
' parameter-name list and matching "1"/"0" required flags. Purely
' per-translation state (reset at each EnglishToVla), so program-
' defined names cannot leak between programs.
Private mFnUsingNames As Collection
Private mFnUsingReq As Collection

' V3: lookup names declared by "Create a lookup called ..." in the
' CURRENT translation. Purely per-translation state, reset at each
' EnglishToVla like the action registries, so a program's lookups
' never leak into programs that never declared them. This registry
' is what SCOPES the keyed-read syntax: "<name> for <key>" is a
' value only when <name> is a declared lookup - everywhere else,
' "for" stays inert in expressions and no existing rule's greediness
' contract changes.
Private mDictNames As Collection

' B3: each Try block numbers its generated labels (vla-tryf-N /
' vla-tryr-N / vla-tryd-N) so several Trys - nested or sequential -
' can share a procedure. Reset per translation.
Private mTryCount As Long

' Function words: expression-level vocabulary. Unary words read as
' "<word> of <value>" (length of code); nullary words are values
' themselves (today). Extensible from vocab files via function: lines.
Private mFnOf As Collection        ' unary: word -> VBA function name
Private mFnNullary As Collection   ' nullary: word -> VBA function name
Private mFnDisplay As Collection   ' display strings for the phrase list

' LX.14 (call 2): a program's own definition masks a phrasebook's one-word
' head inside that program, with a note at Check. mVocabOfWords holds each
' "<word> of" a vocabulary declared (EnglishAddFunctionWord), keyed by the
' folded word, its value the vocabulary's name; the engine's own words
' (RegisterBuiltinFuncWords) are never in it, so they still refuse, a
' closed set. mMaskWords/mMaskTargets remember each word a translation
' masked and the vocabulary's target for it, so the next translation puts
' the vocabulary's back; mMaskNotes holds Check's note for each, as
' "line|words".
Private mVocabOfWords As Collection
Private mMaskWords As Collection
Private mMaskTargets As Collection
Private mMaskNotes As Collection

' LX.14: function phrases - a value said in several words, beside the
' one-word heads above. A phrase is one index into the parallel
' collections: its folded words before the hole, the hole's name and kind
' ("value", "range", "column" or "cell"), its closing clause's items as
' registered (words, and at most one {name:a|b}), its template's forms,
' and its shape as "What can I say?" and its refusal show it.
' mPhraseBuckets maps "k:" & a first word to the indexes that begin with
' it, longest first. mSentenceStart is where the sentence being read
' began, so a phrase that stops partway can say what it understood.
Private mPhraseWords As Collection
Private mPhraseHole As Collection
Private mPhraseCat As Collection
Private mPhraseClause As Collection
Private mPhraseForms As Collection
Private mPhraseShapes As Collection
Private mPhraseBuckets As Collection
Private mPhraseFirsts As String        ' " w1 w2 ... " - every bucket's word, a cheap test before the lookup
Private mSentenceStart As Long

' AXM.2: the act seam. What a sentence is (RowAct's answers), and whether
' the sentence handed to ParseStmt stands at a program's top level: raised
' where such a sentence is handed over and taken by ParseStmt at once, so
' a sentence inside a block, an action or a comma's body finds it down.
' The two names are the ones a control reads its sides into, under the
' engine's own prefix, which no name a person writes may begin with.
' COND_COUNT is the number of CondRow's rows.
Private Const ACT_DIRECTIVE As Long = 0
Private Const ACT_CONTROL As Long = 1
Private Const ACT_QUESTION As Long = 2
Private Const ACT_TOPIC As Long = 3
Private Const CONTROL_LEFT As String = "vla-control-left"
Private Const CONTROL_RIGHT As String = "vla-control-right"
' AXM.14 (slice 2): and the name the difference a control allows is read
' into, declared only in a program that has such a control.
Private Const CONTROL_ALLOWED As String = "vla-control-allowed"
Private Const COND_COUNT As Long = 20
Private mTopSentence As Boolean

' A1: tokens carry their source line. mTokLines parallels the token
' Collection of the most recent EnTokenize; mErrLine is the line of
' the most recent translation error (0 = unknown), exposed via
' EnglishLastErrorLine for exact IDE row attribution.
Private mTokLines() As Long        ' P-TOK: was a Collection - see
                                   ' VLA.bas's own mTokLines for the
                                   ' identical materialize-once shape
Private mErrLine As Long
' LE.12 (found at slice 2): where the statement no rule reads began, the
' place of its first token counted from 1 as every pos here is (and as
' the port's Parser::unread_at is), or 0 where the last translation was
' refused for another reason or for none. ParseStmt sets it at the one
' place english-parse-error is raised; EnglishToVla empties it before it
' tokenizes, and the readings' fresh state empties it (ReadingsFreshState).
' A second reading of a block's first line finds the block's body by it.
Private mUnreadAt As Long

' Paragraph marker emitted by the tokenizer for blank lines: closes
' all open blocks, means nothing at top level. "|" can never be
' produced any other way (it is not a word character).
Private Const PARA_TOK As String = "|"

' Best partial match across rule attempts for the current sentence,
' used to build helpful "I understood X, expected Y" errors.
Private mBestProgress As Long      ' furthest token position any rule reached
' G-PARAPHRASE: the word shaped like a cell that a rule of the walk in hand
' would have made a name of, "" when none has (TryPhrase, ParseStmt).
Private mCellNamed As String
Private mBestExpect As String      ' human description of what it wanted there
Private mBestTieIdx As Collection  ' LE.2: every rule idx tied at mBestProgress (leader included), up to 3

' Per-sub bookkeeping for auto-declaration.
Private mDeclared As Collection    ' names declared via Create ...
Private mAssigned As Collection    ' names bound by :var slots / loops

' V1: the first line each name was assigned on, keyed lcase name,
' translation-global (first assignment wins, which AddKeyed-style
' duplicate-key silence gives for free). Exists so the ONE Check
' refusal raised AFTER parsing - BuildSub's assigned-a-Defined-alias
' - can still name its sentence's line now that the IDE attributes
' from a single translation instead of re-translating prefixes.
' mCurLine is the source line of the statement currently being
' parsed, stamped by ParseTracked.
Private mAssignedLines As Collection
Private mCurLine As Long
Private mSrcLines As Variant       ' S3.2: the translation's original
                                   ' source, split per line - the step
                                   ' table quotes the USER's sentence,
                                   ' not the parser's rendition

' V7: first-token rule dispatch. Rules are bucketed by every token
' that can BEGIN a match - a first literal; every surface of every
' branch of a first bare or braced alternation (expanded by the same
' BareSurfaces/SurfaceForms every signature uses - never a parallel
' expansion); the surfaces of any leading optionals PLUS whatever
' follows them (an optional is free when absent, so the next item
' also begins the rule). A rule whose first non-optional item is a
' value slot (:var, :expr, :cell ...) can begin at ANY token, so it
' lives in the universal list and is always tried. Dispatch merges
' the sentence's bucket with the universal list in ascending rule
' index, so first-match order is preserved by construction: every
' rule NOT in the merge provably cannot match (its entire first-token
' set excludes the sentence's key), and its only observable side
' effect - the near-miss NoteFail at the article-skipped position,
' with its first item's description - is simulated exactly, in rule
' order, so error wording cannot drift (the G4 pins stay honest).
' The index is invalidated by every rule-store mutation (add,
' override, reset, G5 restore) and rebuilt lazily at the next
' dispatch - which during a vocabulary load is the next test: proof,
' i.e. rebuilt at load, as the roadmap specifies.
Private mDspValid As Boolean       ' False whenever the rule store mutates
Private mDspBuckets As Collection  ' keyed "k:"&token -> Collection of rule
                                   ' indices (ascending, built 1..N)
Private mDspUniversal As Collection ' always-try rule indices, ascending
Private mDspFailDesc() As String   ' per bucketed rule: its first item's
                                   ' NoteFail description ("" = universal)
Private mDspN As Long

' V8: the helper manifest, cached per session (the checklist item).
' The manifest derives from VLA_Runtime's source, which cannot change
' under a running session - a VBE edit wipes module state (clearing
' this cache with it) and a rebuilt add-in is a new session - so one
' successful read serves every resolve check. Cached only when
' non-empty: a failed read (no VBE trust, missing sheet) retries per
' call, exactly the old behavior for the soft-failure mode.
Private mManifestCache As String

' V8: the ADODB stream, created once and reused (the checklist
' item) - CreateObject is the cost, Open/Close per read is not.
' Any failure drops the cache so a wedged stream cannot persist.
Private mVocabStream As Object              ' rule count the index was built over

' PPROF.0: the translate-side half of P-PROF's per-phase timing,
' checking the SAME switch VlaTranspile's own compile-side phases do
' (VLA.mProfileOn, VLA.bas) rather than a second one - the roadmap's own
' "behind one switch" - so both files light up together. Two buckets,
' not four: EnglishToVla has no clean expand/emit seam of its own (it
' builds VLA source text while it parses, fused, not staged), so
' everything past tokenize is one "trans-build" bucket. Added because
' P-TOK's own named hotspot (TokAt's positional Collection indexing,
' this file) lives on THIS side, not inside VlaTranspile, and the
' compile-side phase list (ALPHA6_ROADMAP's own tokenize/parse/expand/
' emit) never covered it.
Public mProfMsTransTokenize As Double
Public mProfMsTransBuild As Double
Public mProfTransCalls As Long

' P-PRELUDE: a phrasebook's load (EnglishLoadVocabularyText, which the file
' loader calls too), behind the same switch: the loads, those that returned,
' their characters and time, and of that time the file's tests. Each of the
' load's two calls into VLA, a macro call's expansion and the republish of
' its macros, is counted by VLA.bas against a row of its own, named in
' VLA.mProfCaller just before the call.
Public mProfLoads As Double
Public mProfLoadsDone As Double
Public mProfLoadChars As Double
Public mProfMsLoad As Double
Public mProfLoadTests As Double
Public mProfMsLoadTests As Double
' And each vocabulary those two calls carried (mVocabMacros, the text its
' key), with the calls that carried it, so that a cache keyed by the text
' can be costed by its hits.
Public mProfVocabTexts As Object

' PPROF.0: Rule-12 duplicate of VLA.bas's own Private ProfMs (itself a
' duplicate of VLA_DevRig.bas's DevMs) - same midnight-wrap handling,
' not visible across modules.
Private Function ProfMs(ByVal t0 As Double) As Double
    Dim d As Double
    d = Timer - t0
    If d < 0 Then d = d + 86400#
    ProfMs = d * 1000#
End Function

' P-PRELUDE: the vocabulary a call into VLA carries, counted (the switch is
' checked by the caller).
Private Sub ProfVocabCarried()
    If mProfVocabTexts Is Nothing Then Set mProfVocabTexts = CreateObject("Scripting.Dictionary")
    mProfVocabTexts.Item(mVocabMacros) = mProfVocabTexts.Item(mVocabMacros) + 1
End Sub

' =====================================================================
'  Public API
' =====================================================================

Public Function EnglishToVla(ByVal text As String) As String
    VLA_Provenance.VlaClosedToCells "EnglishToVla"
    EnsureInit
    mUnreadAt = 0      ' LE.12: before the tokenizer, which may refuse the text itself
    mSrcLines = Split(Replace(text, vbCrLf, vbLf), vbLf)   ' S3.2
    ' PPROF.0: trans-tokenize, then trans-build (everything below, to
    ' this function's own return line) - see the header comment above
    ' mProfMsTransTokenize for why this stays a two-way split. Honest
    ' limit, not fixed: unlike VlaTranspile's own emitfail (VLA.bas),
    ' this function has no shared error handler to credit a mid-loop
    ' raise, so a call that fails partway through the Do While loop
    ' below loses its own trans-build time rather than crediting a
    ' partial one - acceptable for a corpus expected to translate
    ' cleanly (the self-test suite's real vocabulary/instructions.txt),
    ' not the deliberately-failing shape TestListopsBudget's 5500-deep
    ' case exercises on the compile side.
    Dim ptProf As Double
    If VLA.mProfileOn Then ptProf = Timer
    Dim toks() As String
    toks = CanonicalizeStructuralWords(EnTokenize(text))   ' LX5.1
    If VLA.mProfileOn Then
        mProfMsTransTokenize = mProfMsTransTokenize + ProfMs(ptProf)
        mProfTransCalls = mProfTransCalls + 1
        ptProf = Timer
    End If

    mStepCount = 0
    mErrLine = 0
    Set mStepTexts = New Collection
    Set mActNames = New Collection
    Set mActParams = New Collection
    Set mActReq = New Collection
    Set mCallNames = New Collection
    Set mCallArgs = New Collection
    Set mCallTexts = New Collection
    Set mCallLines = New Collection
    Set mRuleCellRels = New Collection
    Set mRuleCellAddrs = New Collection
    Set mRuleCellBodies = New Collection
    Set mRuleCellTables = New Collection
    Set mRuleCellLines = New Collection
    Set mRuleCellFirst = New Collection
    Set mAskRels = New Collection
    Set mAskRanges = New Collection
    Set mAskLines = New Collection
    Set mAliasNames = New Collection
    mAliasDefs = ""
    Set mLoopStack = New Collection
    mTryCount = 0
    mInFuncDef = False
    mInRecovery = False
    mSawSheetChangeEvent = False
    Set mClickCaptions = New Collection
    Set mClickSlugs = New Collection
    Set mClickNames = New Collection
    Set mClickProcs = New Collection
    ' Unregister the previous translation's user-defined function
    ' words: they belong to that program, not to the grammar.
    If Not mUserFnWords Is Nothing Then
        Dim ufw As Variant
        For Each ufw In mUserFnWords
            On Error Resume Next
            mFnOf.Remove CStr(ufw)
            mFnNullary.Remove CStr(ufw)
            On Error GoTo 0
        Next
    End If
    ' LX.14: and give back each vocabulary word the previous program's own
    ' definition masked.
    RestoreMaskedWords
    Set mUserFnWords = New Collection
    Set mFnActNames = New Collection
    Set mFnUsingNames = New Collection
    Set mFnUsingReq = New Collection
    Set mAssignedLines = New Collection
    mCurLine = 0
    mTopSentence = False             ' AXM.2: no sentence has been handed over yet
    Set mDictNames = New Collection
    mIncludeLines = ""               ' G12
    Set mIncludeSeen = New Collection

    Dim pos As Long
    pos = 1
    Dim outParts As String
    Dim mainStmts As New Collection
    Dim mainDecl As New Collection
    Dim mainAsgn As New Collection
    Set mDeclared = mainDecl
    Set mAssigned = mainAsgn

    Dim subName As String
    Dim body As Collection
    Dim paramSpec As String
    Dim pOpt As Boolean
    Dim pName As String
    Dim pDef As String
    Dim sigParams As Collection
    Dim sigReq As Collection

    Do While pos <= UBound(toks)
        mClaim = ""                      ' claim tracking is per top-level sentence
        ' LX.13: the line a refusal names while a header is read here
        ' (To, its parameters, Define) - ParseTracked sets it again for
        ' every sentence, so it is only ever a header's own line.
        mCurLine = TokLine(pos)
        If TokAt(toks, pos) = PARA_TOK Then
            pos = pos + 1                ' blank lines at top level are decoration
        ElseIf RowAct(toks, pos) <> ACT_DIRECTIVE Then
            ' AXM.2, the act seam: a sentence that is no directive goes to
            ' ParseStmt's arms whatever its first word, so "To must:" and
            ' "Define must as 5." are refused as the controls they would be.
            mTopSentence = True
            mainStmts.Add ParseTracked(toks, pos, 1)
        ElseIf PeekWord(toks, pos) = "define" Then
            ParseDefine toks, pos
        ElseIf (PeekWord(toks, pos) = "use" Or PeekWord(toks, pos) = "import") And _
               (WordAt(toks, pos + 1) = "library" Or WordAt(toks, pos + 1) = "code") Then
            ' G12: gated on the second word, so sentences merely
            ' starting with use/import keep falling through to the
            ' machinery that owns them (the To-get gate's pattern).
            ParseUseLibrary toks, pos
        ElseIf AtSheetChangeEvent(toks, pos) Then
            ' IN.7: "When the sheet changes:" - a top-level-only
            ' declaration, registered like a "To ...:" action rather
            ' than folded into mainStmts (a handler is not a step in
            ' the main script; it runs later, on a real Excel event,
            ' maybe never during this run at all). "the" is dropped by
            ' the tokenizer (IsDroppedWord), so this is the literal
            ' 3-word shape when/sheet/changes plus the block colon -
            ' AtSheetChangeEvent gates on that exact 4-token lookahead
            ' so it can never shadow "When <value> is <case>:", the
            ' choices form ParseStmt's own Case "when" already owns.
            pos = pos + 4                    ' when sheet changes :
            If mSawSheetChangeEvent Then
                VLA_Messages.RaiseMsg "english-sheet-change-dup", "loc", LineTag(pos - 1)
            End If
            mSawSheetChangeEvent = True
            Set mDeclared = New Collection
            Set mAssigned = New Collection
            Set body = ParseBlock(toks, pos)
            outParts = outParts & BuildSub("on:sheet-change", body) & vbCrLf
            Set mDeclared = mainDecl
            Set mAssigned = mainAsgn
        ElseIf AtButtonClickEvent(toks, pos) Then
            ' IN.7 (button-click half): 'When "<caption>" is clicked:'
            ' - a top-level-only declaration, the same shape as
            ' AtSheetChangeEvent's own 'When the sheet changes:' just
            ' above (a handler, not a step in the main script; it
            ' runs later, on a real click, maybe never during this
            ' run). Multiple named buttons per program means this
            ' gate cannot be a fixed "one program, one handler" flag
            ' like mSawSheetChangeEvent - each caption gets its own
            ' registration, refused only on an exact repeat (CheckName/
            ' CheckDupAction's own "one name, one definition" reflex).
            ' AtButtonClickEvent's own exact 5-token lookahead keeps
            ' this from ever shadowing ParseStmt's 'When <value> is
            ' <case>:' choices form - see its comment for the one
            ' contrived case (a case literally named "clicked") that
            ' shape sharing still allows, accepted on the same terms
            ' IN.7's sheet-change gate already accepted for "sheet"/
            ' "changes".
            Dim btnCaption As String
            btnCaption = Mid$(TokAt(toks, pos + 1), 2)   ' strip the token's leading quote mark
            pos = pos + 5                     ' when "caption" is clicked :
            If CollHasKey(mClickCaptions, btnCaption) Then
                VLA_Messages.RaiseMsg "english-click-handler-dup", "caption", btnCaption, "loc", LineTag(pos - 1)
            End If
            AddKeyed mClickCaptions, btnCaption
            Dim clickSlug As String
            clickSlug = ClickHandlerSlug(btnCaption)
            Dim slugFound As Boolean, priorCaption As Variant
            priorCaption = CollGet(mClickSlugs, clickSlug, slugFound)
            If slugFound Then
                VLA_Messages.RaiseMsg "english-click-handler-slug-collision", "a", btnCaption, "b", priorCaption, "loc", LineTag(pos - 1)
            End If
            On Error Resume Next
            mClickSlugs.Add btnCaption, VLA_Identity.Fold(clickSlug)
            On Error GoTo 0
            Dim clickProcName As String
            clickProcName = "on:click:" & clickSlug
            Set mDeclared = New Collection
            Set mAssigned = New Collection
            Set body = ParseBlock(toks, pos)
            outParts = outParts & BuildSub(clickProcName, body) & vbCrLf
            Set mDeclared = mainDecl
            Set mAssigned = mainAsgn
            mClickNames.Add btnCaption
            mClickProcs.Add clickProcName
        ElseIf PeekWord(toks, pos) = "to" Then
            ' "To <name>[, with [optional] p [of default] [and ...]]: ..."
            ' or, B4: "To <name> of <param>: ... Give back <value>."
            ' or, B6: "To [get] <name> using <p> [of <default>] ...: ..."
            pos = pos + 1
            ' "get" is header sugar marking a value-returning action.
            ' Recognized only when a name follows and then "using",
            ' "of", or ":". (An action named get was never possible -
            ' Get is VBA-reserved and CheckName refuses it, as a
            ' self-test pin discovered when it asserted otherwise;
            ' the gate's real job is letting sentences that merely
            ' START with get - vocabulary rules, the standalone-Get
            ' refusal - fall through to the machinery that owns
            ' them.) "To get answer:" is B7.2's NULLARY value action:
            ' no parameters, the name becomes a value word usable
            ' anywhere ("If answer is 42, ...").
            Dim getNullary As Boolean
            getNullary = False
            If PeekWord(toks, pos) = "get" And Len(WordAt(toks, pos + 1)) > 0 Then
                If TokAt(toks, pos + 2) = "using" Or TokAt(toks, pos + 2) = "of" Then
                    pos = pos + 1
                ElseIf TokAt(toks, pos + 2) = ":" Then
                    pos = pos + 1
                    getNullary = True
                End If
            End If
            subName = ExpectWord(toks, pos, "an action name after 'To'")
            CheckName subName
            CheckDupAction subName, pos - 1
            If getNullary Then
                ExpectTok toks, pos, ":", "':' after 'To get " & subName & "'"
                Set mDeclared = New Collection
                Set mAssigned = New Collection
                ' LX.14: a value word beside a vocabulary's "<word> of"
                ' masks nothing - "<word> of" still reaches the vocabulary's -
                ' but the next translation's clean-up takes the word out of
                ' both tables, so the vocabulary's is kept to give back.
                MaskVocabOfWord subName, False
                AddFnEntry mFnNullary, subName, subName
                mUserFnWords.Add VLA_Identity.Fold(subName)
                mFnActNames.Add VLA_Identity.Fold(subName)
                mInFuncDef = True
                Set body = ParseBlock(toks, pos)
                mInFuncDef = False
                outParts = outParts & BuildSub(subName, body, "", True) & vbCrLf
                Set mDeclared = mainDecl
                Set mAssigned = mainAsgn
            ElseIf TokAt(toks, pos) = "using" Then
                ' B6: named parameters, "of" giving a default exactly
                ' as in sub-action "with" clauses. Registered before
                ' the body parses (recursion composes). VBA requires
                ' optional parameters last, so a required parameter
                ' after a defaulted one is refused here with words
                ' instead of surfacing as a compile error.
                pos = pos + 1
                Set mDeclared = New Collection
                Set mAssigned = New Collection
                paramSpec = ""
                Set sigParams = New Collection
                Set sigReq = New Collection
                Dim sawDefault As Boolean
                sawDefault = False
                Do
                    pName = ExpectWord(toks, pos, "a parameter name after 'using'")
                    ' LX.14: a vocabulary's own "<word> of" may name a
                    ' parameter - "<word> of" still reaches the vocabulary's,
                    ' and the bare word is the parameter.
                    If IsFnWord(mFnOf, VLA_Identity.Fold(pName)) Or IsFnWord(mFnNullary, VLA_Identity.Fold(pName)) Then
                        If Not IsMaskableFnWord(pName) Then
                            VLA_Messages.RaiseMsg "english-param-name-taken", "name", pName, "loc", LineTag(pos - 1)
                        End If
                    End If
                    pDef = ""
                    If TokAt(toks, pos) = "of" Then
                        pos = pos + 1
                        pDef = ParseExprReq(toks, pos)
                        RefuseCellShapedRead pDef, mCurLine   ' LX.13: a default is a value
                    End If
                    If Len(pDef) > 0 Then
                        sawDefault = True
                    ElseIf sawDefault Then
                        VLA_Messages.RaiseMsg "english-param-missing-default", "name", pName, "loc", LineTag(pos - 1)
                    End If
                    If Len(paramSpec) > 0 Then paramSpec = paramSpec & " "
                    If Len(pDef) > 0 Then
                        paramSpec = paramSpec & "(optional " & pName & " Variant " & pDef & ")"
                    Else
                        paramSpec = paramSpec & "(" & pName & " Variant)"
                    End If
                    MarkDeclared pName
                    sigParams.Add VLA_Identity.Fold(pName)
                    sigReq.Add IIf(Len(pDef) > 0, "0", "1")
                    If TokAt(toks, pos) = "and" Then
                        pos = pos + 1
                    Else
                        Exit Do
                    End If
                Loop
                ExpectTok toks, pos, ":", "':' after the 'using' parameters"
                mFnUsingNames.Add sigParams, VLA_Identity.Fold(subName)
                mFnUsingReq.Add sigReq, VLA_Identity.Fold(subName)
                mFnActNames.Add VLA_Identity.Fold(subName)
                mInFuncDef = True
                Set body = ParseBlock(toks, pos)
                mInFuncDef = False
                outParts = outParts & BuildSub(subName, body, paramSpec, True) & vbCrLf
                Set mDeclared = mainDecl
                Set mAssigned = mainAsgn
            ElseIf TokAt(toks, pos) = "of" Then
                ' Value-returning action: one parameter, named in the
                ' header the same way it will be used at call sites
                ' ("tax of subtotal") - the definition rhymes with the
                ' call. Registered BEFORE the body parses, so the
                ' action can use itself (recursion composes too).
                pos = pos + 1
                pName = ExpectWord(toks, pos, "a parameter name after 'of'")
                ExpectTok toks, pos, ":", "':' after 'To " & subName & " of " & pName & "'"
                Set mDeclared = New Collection
                Set mAssigned = New Collection
                MarkDeclared pName          ' the parameter is never auto-dimmed
                MaskVocabOfWord subName, True   ' LX.14: a vocabulary's own word, kept to give back
                AddFnEntry mFnOf, subName, subName
                mUserFnWords.Add VLA_Identity.Fold(subName)
                mFnActNames.Add VLA_Identity.Fold(subName)
                mInFuncDef = True
                Set body = ParseBlock(toks, pos)
                mInFuncDef = False
                outParts = outParts & BuildSub(subName, body, "(" & pName & " Variant)", True) & vbCrLf
                Set mDeclared = mainDecl
                Set mAssigned = mainAsgn
            Else
            Set mDeclared = New Collection
            Set mAssigned = New Collection
            paramSpec = ""
            Set sigParams = New Collection
            Set sigReq = New Collection
            sawDefault = False
            If TokAt(toks, pos) = "," Then
                pos = pos + 1
                ExpectWordIs toks, pos, "with"
                Do
                    pOpt = False
                    If TokAt(toks, pos) = "optional" Then
                        pOpt = True
                        pos = pos + 1
                    End If
                    pName = ExpectWord(toks, pos, "a parameter name after 'with'")
                    pDef = ""
                    If TokAt(toks, pos) = "of" Then
                        pos = pos + 1
                        pDef = ParseExprReq(toks, pos)
                        RefuseCellShapedRead pDef, mCurLine   ' LX.13: a default is a value
                    End If
                    If Len(paramSpec) > 0 Then paramSpec = paramSpec & " "
                    ' A default makes the parameter optional even
                    ' without the keyword (VBA requires it anyway).
                    ' B6 retrofit: VBA requires optional parameters
                    ' last - refuse the ordering here with words
                    ' instead of a compile crash (the hole existed
                    ' since with-clauses shipped).
                    If pOpt Or Len(pDef) > 0 Then
                        sawDefault = True
                    ElseIf sawDefault Then
                        VLA_Messages.RaiseMsg "english-param-required-after-optional", "name", pName, "loc", LineTag(pos - 1)
                    End If
                    If pOpt Or Len(pDef) > 0 Then
                        paramSpec = paramSpec & "(optional " & pName & " Variant" & _
                                    IIf(Len(pDef) > 0, " " & pDef, "") & ")"
                    Else
                        paramSpec = paramSpec & "(" & pName & " Variant)"
                    End If
                    MarkDeclared pName          ' params are never auto-dimmed
                    sigParams.Add VLA_Identity.Fold(pName)
                    sigReq.Add IIf(pOpt Or Len(pDef) > 0, "0", "1")
                    If TokAt(toks, pos) = "and" Then
                        pos = pos + 1
                    Else
                        Exit Do
                    End If
                Loop
            End If
            ExpectTok toks, pos, ":", "':' after the action name (or its 'with' clause)"
            Set body = ParseBlock(toks, pos)
            outParts = outParts & BuildSub(subName, body, paramSpec) & vbCrLf
            mActNames.Add VLA_Identity.Fold(subName)
            mActParams.Add sigParams
            mActReq.Add sigReq
            Set mDeclared = mainDecl
            Set mAssigned = mainAsgn
            End If
        Else
            mTopSentence = True          ' AXM.2: a row of the program's top level
            mainStmts.Add ParseTracked(toks, pos, 1)
        End If
    Loop

    ' Every definition is now known: check the recorded calls.
    ValidateActionCalls
    ' G-PROLOG slice 3: ...no relation may be named after a table another
    ' rule cell reads...
    ValidateRelationTableNames
    ' G-PROLOG slice 5: ...no relation chosen with "otherwise" may be written
    ' in a second cell...
    ValidateFirstMatchCells
    ' ...and every rule cell is now known: check each question's range.
    ValidateQuestionRanges

    If mainStmts.Count > 0 Then
        outParts = outParts & BuildSub("main", mainStmts) & vbCrLf
    End If

    ' Step infrastructure: the step variable, the error reporter, and
    ' the step-number -> sentence lookup, all generated as VLA.
    If mStepTracking And mStepCount > 0 Then
        outParts = "(dim vla-step Long)" & vbCrLf & vbCrLf & outParts & BuildStepInfra()
    End If
    If mTryCount > 0 Then
        ' B7: the problem - what went wrong, captured before the
        ' Resume hop clears Err, readable in recovery paragraphs.
        outParts = "(dim vla-problem String)" & vbCrLf & vbCrLf & outParts
    End If
    If Len(mAliasDefs) > 0 Then
        outParts = mAliasDefs & vbCrLf & outParts
    End If

    If Len(mIncludeLines) > 0 Then
        ' G12.1 (owner-incident correction): library imports ride at
        ' the BOTTOM. The G12.0 top placement put spliced library
        ' PROCEDURES above the program's module-level declarations,
        ' and VBA ignores declarations after the first procedure -
        ' Option Explicit's "Variable not defined" modal at Run, the
        ' brief's own hazard list in generated-module form. Bottom
        ' placement is topology-safe (procedures after procedures)
        ' and absolutely source-map neutral (nothing above it moves,
        ' even in importing programs - stronger than the L4.2 claim
        ' the top placement borrowed). The core's new TopoGuard
        ' refuses the broken shape in words at Check regardless.
        outParts = outParts & vbCrLf & "; ---- libraries (G12) ----" & vbCrLf & mIncludeLines
    End If
    If Len(mVocabMacros) > 0 Then
        ' L4.2 (owner-incident revision): phrasebook macros ride at
        ' the BOTTOM of every translation. Pass 1 collects top-level
        ' defmacros order-independently, so bottom is semantically
        ' identical to top - and it is SOURCE-MAP NEUTRAL: prepending
        ' shifted every ' vla:N tag in the emitted VBA by the block's
        ' height (the owner's golden diff, +4 on every line), so any
        ' future macro change would have re-shifted the whole .vba
        ' golden - noise exactly where the instrument shows signal.
        ' Appended, macro changes touch only the goldens' tail.
        outParts = outParts & vbCrLf & "; ---- carried by phrasebooks (L4) ----" & vbCrLf & _
                   mVocabMacros & vbCrLf
    End If
    EnglishToVla = outParts
    If VLA.mProfileOn Then mProfMsTransBuild = mProfMsTransBuild + ProfMs(ptProf)
End Function

' Parse one statement, assigning it a step number and recording its
' sentence text; the emitted statement is preceded by a step marker.
' Tests and comma-bodies call ParseStmt directly and stay unmarked.
' S3.2: the original text of source line ln, trimmed; falls back to
' the parsed rendition when the line isn't recoverable (defensive -
' tracked steps always carry a line, and direct ParseStmt callers
' never reach the step table).
Private Function SrcLineText(ByVal ln As Long, toks() As String, ByVal pos As Long) As String
    If IsArray(mSrcLines) Then
        If ln - 1 >= LBound(mSrcLines) And ln - 1 <= UBound(mSrcLines) Then
            Dim s As String
            s = Trim$(CStr(mSrcLines(ln - 1)))
            If Len(s) > 0 Then
                SrcLineText = s
                Exit Function
            End If
        End If
    End If
    SrcLineText = RenderSentenceAt(toks, pos)
End Function

Private Function ParseTracked(toks() As String, ByRef pos As Long, ByVal ind As Long) As String
    mCurLine = TokLine(pos)            ' V1: assignment-line bookkeeping
    ' LX.13: this sentence's own line, kept for the cell-shape check on
    ' its translation - a block body resets mCurLine sentence by sentence.
    Dim startLn As Long
    startLn = mCurLine
    If Not mStepTracking Then
        ' TER-10: the interpreter's Run asks for the line marks alone -
        ' the same (at-line N ...) wrapper as below, without the step
        ' machinery it has no use for - so a stop can name the sentence
        ' and its row, as a compiled Run's does.
        Dim lmLn As Long
        lmLn = TokLine(pos)
        Dim lmStmt As String
        lmStmt = ParseStmt(toks, pos, ind)
        RefuseCellShapedRead lmStmt, startLn
        If mLineMarks And lmLn > 0 Then
            ParseTracked = String$(ind * 2, " ") & "(at-line " & lmLn & vbCrLf & _
                           lmStmt & ")"
        Else
            ParseTracked = lmStmt
        End If
        Exit Function
    End If
    mStepCount = mStepCount + 1
    Dim myN As Long
    myN = mStepCount
    Dim stpLn As Long
    stpLn = TokLine(pos)
    ' S3.2 (owner catch, first standalone dialog): the step table
    ' quotes the user's ORIGINAL sentence - their case, their
    ' spacing - not the parser's lowercased rendition, which read
    ' as a stranger's paraphrase of what they wrote.
    If stpLn > 0 Then
        mStepTexts.Add SrcLineText(stpLn, toks, pos) & " [line " & stpLn & "]"
    Else
        mStepTexts.Add RenderSentenceAt(toks, pos)
    End If
    Dim stmt As String
    stmt = ParseStmt(toks, pos, ind)
    RefuseCellShapedRead stmt, startLn
    ' V4: wrap the sentence's form(s) in (at-line N ...) so every VBA
    ' statement they become carries ' vla:X src:N - the three-layer
    ' round trip, VBA statement -> vla line -> sentence line, readable
    ' in the generated module itself. One wrapper covers everything
    ' the sentence produced (Try translates to a train of sibling
    ' forms; the emitter's at-line loops over all of them), and block
    ' bodies re-wrap per sentence, overriding within their extent.
    ' The step MARKER stays outside the wrapper: it is machinery, and
    ' the map marks the user's statements - the same rationale that
    ' keeps macro-template lines unmapped. Textual wrapping is safe
    ' because s-expressions are their own terminators.
    Dim pad As String
    pad = String$(ind * 2, " ")
    If stpLn > 0 Then
        ' S5: the guarded trace call rides between the step marker and
        ' the sentence - one Boolean check per step when the trace is
        ' off, the step's number and ORIGINAL text logged when on.
        ParseTracked = pad & "(set! vla-step " & myN & ")" & vbCrLf & _
                       pad & "(if (vlatraceon) (then (vlatracestep " & myN & " (vla-step-text " & myN & "))))" & vbCrLf & _
                       pad & "(at-line " & stpLn & vbCrLf & stmt & ")"
    Else
        ParseTracked = pad & "(set! vla-step " & myN & ")" & vbCrLf & _
                       pad & "(if (vlatraceon) (then (vlatracestep " & myN & " (vla-step-text " & myN & "))))" & vbCrLf & stmt
    End If
End Function

' Render the sentence (or block header) starting at a token position,
' for step lookup: stops after the first "." or ":".
Private Function RenderSentenceAt(toks() As String, ByVal start As Long) As String
    Dim r As String, i As Long, t As String
    ' L0: a raw VLA token IS the sentence - render it alone (trimmed
    ' for the step table) instead of walking into the next sentence.
    t = TokAt(toks, start)
    If Left$(t, 1) = "(" Then
        If Len(t) > 60 Then t = Left$(t, 57) & "..."
        RenderSentenceAt = t
        Exit Function
    End If
    For i = start To start + 29
        t = TokAt(toks, i)
        If Len(t) = 0 Then Exit For
        If t = PARA_TOK Then Exit For
        If IsStrTok(t) Then t = """" & Mid$(t, 2) & """"
        If Len(r) > 0 And t <> "." And t <> "," And t <> ":" And t <> "?" Then r = r & " "
        r = r & t
        If t = "." Or t = ":" Or t = "?" Then Exit For
    Next
    RenderSentenceAt = r
End Function

' The generated error reporter and step lookup, emitted as VLA so the
' whole program remains inspectable at every layer.
Private Function BuildStepInfra() As String
    ' V8: builder - the per-step case loop below grows with the
    ' program (one case per sentence), the pass's textbook quadratic.
    Dim sb As String, sbU As Long
    ' S3: the step-failure dialog goes through the message seam - a
    ' runtime helper resolvable in BOTH topologies (Frazaro_EN_Runtime beside
    ' the generated module in a user workbook; VLA_Runtime in the
    ' add-in and the dev workbook) - so the dialog's CONTENT is
    ' readable by the test harness. Styling (vbexclamation, title)
    ' now lives in the helper: one place, not every generated program.
    ' U.25: the stop goes to VlaReportStop, which shows it through the
    ' seam as before when the program runs on its own, and hands it to
    ' the Run button when that is what started it, so the sheets are put
    ' back before anything is said. The words no longer say "Excel says":
    ' most stops are Frazaro's own refusals.
    SbAdd sb, sbU, "(sub vla-report-error ()" & vbCrLf
    SbAdd sb, sbU, "  (vlareportstop vla-step (vla-step-text vla-step) err.description))" & vbCrLf & vbCrLf
    SbAdd sb, sbU, "(function vla-step-text ((byval n Long)) String" & vbCrLf
    SbAdd sb, sbU, "  (select n" & vbCrLf
    Dim i As Long
    For i = 1 To mStepTexts.Count
        SbAdd sb, sbU, "    (case (" & i & ") (return " & VlaStringLit(CStr(mStepTexts.Item(i))) & "))" & vbCrLf
    Next
    SbAdd sb, sbU, "    (case-else (return ""an unknown step""))))" & vbCrLf
    ' (S4.1: a "sacrificial compile probe" no-op briefly lived here -
    ' the theory being that entering one procedure compiles the whole
    ' module inside the IDE's error handling. The owner's deliberate-
    ' defect test disproved BOTH assumptions on a real machine: VBA's
    ' default Compile On Demand compiles per PROCEDURE, so the no-op
    ' verified nothing beyond itself - and when a defective procedure
    ' did compile under Application.Run, the error crossed as VBA's
    ' untrappable MODAL, not as a trappable Err. No in-VBA probe
    ' survives that second fact; S4 is re-scoped to a static resolve
    ' check on the generated text, per the Alpha 3 roadmap.)
    BuildStepInfra = SbText(sb, sbU)
End Function

' Enable/disable step mapping for subsequent translations (default on).
Public Sub EnglishStepTracking(ByVal enabled As Boolean)
    EnsureInit
    mStepTracking = enabled
End Sub

' TER-10: with step mapping off, wrap each sentence in (at-line N ...)
' anyway - the line alone, no step number, no trace call, no handler.
' Default off; the interpreter's Run turns it on around its own
' translation and off again, as it does EnglishStepTracking, so every
' other translation stays as it was.
Public Sub EnglishLineMarks(ByVal enabled As Boolean)
    EnsureInit
    mLineMarks = enabled
End Sub

Public Function EnglishToVba(ByVal text As String) As String
    VLA_Provenance.VlaClosedToCells "EnglishToVba"
    EnglishToVba = VlaTranspile(EnglishToVla(text))
End Function

Public Sub EnglishCompileToModule(ByVal text As String, ByVal moduleName As String, _
                                  Optional ByVal targetWb As Workbook)
    ' D1: the IDE passes its captured host so the injection cannot be
    ' misdirected by a focus change; omitted, ActiveWorkbook applies.
    VlaCompileToModule EnglishToVla(text), moduleName, targetWb
End Sub

' Extend the grammar with one production. First matching rule wins;
' rules are tried in registration order after the built-in prelude.
Public Sub EnglishAddPhrase(ByVal pattern As String, ByVal template As String)
    EnsureInit
    AddPhraseRule pattern, template
End Sub

' =====================================================================
'  Grammar registration
' =====================================================================

Private Sub EnsureInit()
    If mInited Then Exit Sub
    Set mPatItems = New Collection
    Set mPatSources = New Collection
    mVocabMacros = ""
    Set mVocabMacroNames = New Collection
    Set VLA_English.mKeywordAlias = New Collection
    Set VLA_English.mKeywordAliasWords = New Collection
    Set VLA_English.mNegatingOwn = New Collection
    Set mPatForms = New Collection
    Set mPatTexts = New Collection
    Set mPatSigs = New Collection
    Set mSigOwner = New Collection
    Set mLintWarnings = New Collection
    Set mRuleExamples = New Collection
    Set mRuleTestCounts = New Collection
    RegisterBuiltinFuncWords
    mStepTracking = True
    mLineMarks = False
    ' The prelude vocabulary. Each line is one DCG production.
    mLoadSource = "(built-in)"
    AddPhraseRule "set {v:var} to {e:expr}", "(set! {v} {e})"
    AddPhraseRule "add {e:expr} to {v:var}", "(add! {v} {e})"
    AddPhraseRule "increase {v:var} by {e:expr}", "(add! {v} {e})"
    AddPhraseRule "decrease {v:var} by {e:expr}", "(set! {v} (- {v} {e}))"
    ' B7: the multiplicative verbs. "Grow total by 10%." means x1.10 -
    ' the reading every typist intends - while Increase/Decrease/Add
    ' stay purely additive and REFUSE percent-tailed amounts loudly
    ' (see the sniff cases in ParseStmt). One verb, one mechanism.
    AddPhraseRule "grow {v:var} by {e:expr}", "(set! {v} (* {v} (+ 1 {e})))"
    AddPhraseRule "shrink {v:var} by {e:expr}", "(set! {v} (* {v} (- 1 {e})))"
    ' Lists (B1). "Append" claims a fresh verb so arithmetic "add"
    ' never means two mechanisms. The list slot is :var deliberately,
    ' not :name: appending to a name the program never Created then
    ' auto-declares it, so the mistake surfaces as a step-numbered
    ' runtime message ("Object variable not set" at YOUR sentence)
    ' instead of a VBA compile error - the failure class no runtime
    ' handler can catch (the renamed-parameter incident).
    AddPhraseRule "append {e:expr} to {v:var}", "(. {v} add {e})"
    AddPhraseRule "show {e:expr}", "(msgbox {e})"
    AddPhraseRule "say {e:expr}", "(msgbox {e})"
    AddPhraseRule "log {e:expr}", "(debug-print {e})"
    AddPhraseRule "stop", "(exit-sub)"
    mLoadSource = ""
    mPreludeCount = mPatItems.Count
    mInited = True
End Sub

' G0: slot spelling is {name} / {name:category} - braces both sides
' (pattern and template), owner revision. The closing brace is load-
' bearing, not cosmetic: it delimits the slot completely, so template
' substitution of {t} can never touch {total} - the prefix-collision
' class the old ?-sigil carried a longest-first workaround for.
' Returns True and fills name/cat when t is a well-formed slot;
' raises with directions on a malformed one; False for a literal.
Private Function IsSlotTok(ByVal t As String, ByRef slotName As String, ByRef cat As String, _
                            Optional ByRef hasDefault As Boolean, Optional ByRef defaultVal As String) As Boolean
    hasDefault = False
    defaultVal = ""
    If Left$(t, 1) <> "{" Then
        If Left$(t, 1) = "?" Then
            VLA_Messages.RaiseMsg "english-old-slot-spelling", "t", t, "suggested", "{" & Mid$(t, 2) & "}", "example", "{name} (no category)"
        End If
        Exit Function
    End If
    If Right$(t, 1) <> "}" Or Len(t) < 3 Then
        VLA_Messages.RaiseMsg "english-slot-not-closed", "t", t, "ex1", "{name}", "ex2", "{name:category}"
    End If
    Dim inner As String
    inner = Mid$(t, 2, Len(t) - 2)
    Dim cp As Long
    cp = InStr(inner, ":")
    If cp = 0 Then
        slotName = inner
        cat = "name"
    Else
        slotName = Left$(inner, cp - 1)
        cat = Mid$(inner, cp + 1)
    End If
    If Len(slotName) = 0 Or (cp > 0 And Len(cat) = 0) Then
        VLA_Messages.RaiseMsg "english-malformed-slot", "t", t, "ex1", "{name}", "ex2", "{name:category}"
    End If
    ' G7: an optional default - {name:category=text} - splits off after
    ' the category, last '=' wins. Pure substitution: whatever follows
    ' '=' is the exact VLA text used when the slot goes unmatched, never
    ' re-parsed or re-typed. Every caller that only wants slotName/cat
    ' (lint, validation, ref-slot listing) sees the same stripped cat
    ' as before - defaults are invisible unless a caller asks for them.
    Dim eq As Long
    eq = InStrRev(cat, "=")
    If eq > 0 Then
        hasDefault = True
        defaultVal = Mid$(cat, eq + 1)
        cat = Left$(cat, eq - 1)
        If Len(cat) = 0 Or Len(defaultVal) = 0 Then
            VLA_Messages.RaiseMsg "english-malformed-default", "t", t, "ex", "{name:category=text}"
        End If
    End If
    IsSlotTok = True
End Function

Private Sub AddPhraseRule(ByVal pattern As String, ByVal template As String, _
                          Optional ByVal isOverride As Boolean = False)
    Dim items As New Collection
    Dim parts() As String
    Dim i As Long, w As String
    parts = Split(pattern, " ")
    For i = LBound(parts) To UBound(parts)
        w = VLA_Identity.Fold(Trim$(parts(i)))
        If Len(w) > 0 Then
            ' G-TEXT slice 2: a number word is read here the way the
            ' tokenizer reads it in a sentence (EnTokenize writes "one" as
            ' 1), or "as one list" could never match "as one list". Only a
            ' plain literal can be exactly a number word - a slot, an
            ' optional or an alternation never is - and no pattern before
            ' this one held one, so no shipped rule changes. The pattern's
            ' own text, which every refusal and "What can I say?" shows,
            ' keeps the word.
            If Not IsNoiseWord(w) Then items.Add NumberWord(w)
        End If
    Next
    If items.Count = 0 Then VLA_Messages.RaiseMsg "english-empty-pattern"

    ValidateRuleItems pattern, items

    Dim src As String
    src = mLoadSource
    If Len(src) = 0 Then src = "(added directly)"

    If isOverride Then
        ' G3: an override REPLACES exactly one earlier same-shape
        ' rule, in place - position (and thus match order relative to
        ' every other rule) is preserved, and the slot's provenance
        ' records both files. The marker must be earned: matching
        ' nothing is an error (a stale override after the base rule
        ' was reworded should scream, not silently append), matching
        ' several is an error (one override, one rule), and the
        ' built-in core is not overridable (an overridden prelude
        ' slot would survive EnglishResetGrammar as a stale ghost -
        ' write a differently-worded rule instead).
        ' G3 perf: mSigOwner turns "which already-registered rule(s)
        ' does this override's shape match" from an O(corpus size) scan
        ' into O(this override's own signature count) - see AddSigOwner/
        ' RebuildSigOwner's own header for the full reasoning. Dedupe by
        ' OWNER INDEX, not by signature: an override with several
        ' branches routinely matches the SAME earlier rule through
        ' several of its own signatures, and that must count as one
        ' hit, not several - "ambiguous" means genuinely different
        ' target rules, never the same one found twice.
        Dim newSigs As Collection
        Set newSigs = ExpandedSignatures(items)
        Dim hits As New Collection
        Dim k As Long
        Dim e As Variant
        For Each e In newSigs
            If CollHasKey(mSigOwner, CStr(e)) Then
                k = CLng(mSigOwner.Item(CStr(e)))
                If Not CollHasKey(hits, "i" & k) Then hits.Add k, "i" & k
            End If
        Next
        If hits.Count = 0 Then
            VLA_Messages.RaiseMsg "english-override-no-match", "pattern", pattern
        End If
        If hits.Count > 1 Then
            Dim lst As String
            For k = 1 To hits.Count
                If Len(lst) > 0 Then lst = lst & "; "
                lst = lst & "'" & mPatTexts.Item(CLng(hits.Item(k))) & "'"
            Next
            VLA_Messages.RaiseMsg "english-override-ambiguous", "pattern", pattern, "count", hits.Count, "list", lst
        End If
        Dim tgt As Long
        tgt = CLng(hits.Item(1))
        If tgt <= mPreludeCount Then
            VLA_Messages.RaiseMsg "english-override-matches-builtin", "pattern", pattern, "builtin", mPatTexts.Item(tgt)
        End If
        LintRule pattern, items, tgt

        Dim oldSrc As String
        oldSrc = mPatSources.Item(tgt)
        ' G3 perf: capture tgt's own OLD signature lines before ReplaceAt
        ' overwrites mPatSigs.Item(tgt) - mSigOwner needs to stop
        ' crediting tgt for a shape it no longer has, not just start
        ' crediting it for its new one.
        Dim oldSigLines() As String
        oldSigLines = Split(mPatSigs.Item(tgt), vbLf)
        ReplaceAt mPatItems, tgt, items
        ReplaceAt mPatForms, tgt, TemplateForms(template)
        ReplaceAt mPatTexts, tgt, pattern
        ReplaceAt mPatSigs, tgt, JoinSigs(newSigs)
        ReplaceAt mPatSources, tgt, src & " (overrides " & oldSrc & ")"
        Dim osl As Variant
        For Each osl In oldSigLines
            ' only clear an entry tgt itself still owns - a signature
            ' tgt merely SHARED with something else (mAuditMode's own
            ' tolerated-duplicate case) is not tgt's to remove.
            If CollHasKey(mSigOwner, CStr(osl)) Then
                If CLng(mSigOwner.Item(CStr(osl))) = tgt Then mSigOwner.Remove CStr(osl)
            End If
        Next
        Dim nsv As Variant
        For Each nsv In newSigs
            AddSigOwner CStr(nsv), tgt
        Next
        Dim exf As Boolean
        exf = False
        CollGet mRuleExamples, "r" & tgt, exf
        If exf Then mRuleExamples.Remove "r" & tgt   ' the old rule's worked example is stale
        mDspValid = False   ' V7: an override can reword the pattern's
                            ' head in place - count unchanged, so the
                            ' flag is the only honest invalidation
        Exit Sub
    End If

    Dim dupMsg As String
    dupMsg = LintRule(pattern, items)
    If Len(dupMsg) > 0 And Not mAuditMode Then
        ' G3: a silent same-shape shadow was the linter's oldest
        ' complaint recast as a mechanism; now it refuses the load
        ' unless the replacement is earned with the marker. In audit
        ' mode the warning is recorded and the walk continues - the
        ' audit's contract is to report everything a load would refuse.
        ' F.13: the suggested fix used to be a literal, copy-pastable
        ' "override: <pattern>" line - the old DSL's own single
        ' spelling. The new grammar has no single spelling to suggest
        ' (english-vla-override, deutsche-vla-override, ... - whichever
        ' <lingua>-vla this rule's own directive already used), so the
        ' message names the shape instead of a snippet.
        VLA_Messages.RaiseMsg "english-rule-shadow", "dupMsg", dupMsg
    End If

    Dim appendSigs As Collection
    Set appendSigs = ExpandedSignatures(items)
    ' F.18: everything that can refuse runs before the first Add, so a
    ' refusal leaves the five parallel collections the length they were.
    ' The words used to be added first; a template that did not read then
    ' left mPatItems one longer than the rest, EnglishResetGrammar popped
    ' the same count from each, and every rule loaded after it, for the
    ' rest of the Excel session, carried the next rule's template.
    Dim tf As Collection
    Set tf = TemplateForms(template)
    Dim sigText As String
    sigText = JoinSigs(appendSigs)
    mPatItems.Add items
    mPatForms.Add tf
    mPatTexts.Add pattern
    mPatSigs.Add sigText
    mPatSources.Add src
    mDspValid = False   ' V7: rebuilt lazily at the next dispatch
    Dim asv As Variant
    For Each asv In appendSigs
        AddSigOwner CStr(asv), mPatItems.Count   ' G3 perf: this rule's own index, just appended
    Next
End Sub

' G3: in-place replacement for the parallel rule collections.
Public Sub ReplaceAt(coll As Collection, ByVal idx As Long, ByVal v As Variant)
    coll.Remove idx
    If idx > coll.Count Then
        If IsObject(v) Then coll.Add v Else coll.Add v
    Else
        If IsObject(v) Then coll.Add v, , idx Else coll.Add v, , idx
    End If
End Sub

' F.2: pre-parse a template into forms, once, at registration time -
' the reader half of the double round-trip (English substitutes text,
' VlaTranspile re-tokenizes it) never has to run twice per sentence.
' Forms are the ONLY path a rule's template takes now (the dual-path
' era's Replace()-text fallback is retired - see BETA_REARVIEW.md's F.2
' entry), so a template that doesn't parse as at least one well-formed
' VLA form is a load-time bug, not a degradation to fall back from -
' raises here, with the template text in the message, at the exact
' same load-time gate every other malformed-rule refusal already goes
' through (AddPhraseRule's own ValidateRuleItems/LintRule checks,
' caught the same way by EnglishTryRule's own audition tool). A
' template that DOES parse may still yield more than one top-level
' form (a multi-statement template, several sibling forms) -
' FormSubstitute and TryFormPath below splice every one of them, in
' order.
Private Function TemplateForms(ByVal template As String) As Collection
    Dim d As String
    On Error GoTo fail
    Set TemplateForms = VLA.VlaReadForms(template)
    On Error GoTo 0
    If TemplateForms Is Nothing Then GoTo noforms
    If TemplateForms.Count = 0 Then GoTo noforms
    Exit Function
fail:
    ' F.18: the reader's description is taken before the handler is
    ' disarmed (any On Error statement clears Err), and the raise below
    ' runs with no handler of this procedure's own. An empty template used
    ' to reach fail: by GoTo while "On Error GoTo fail" was still armed, so
    ' the refusal raised there was caught here and raised again, with the
    ' first message as its detail.
    d = Err.Description
    On Error GoTo 0
noforms:
    VLA_Messages.RaiseMsg "english-template-not-well-formed", "template", template, "detail", IIf(Len(d) > 0, " (" & d & ")", "")
End Function

' F.2: deep-copy tmplForm, substituting bound values in as FORMS, never
' text - so a bound value can never collide with a slot delimiter or
' corrupt a sibling slot's braces the way the old Replace()-based text
' path could (retired; see BETA_REARVIEW.md's F.2 entry). Two shapes,
' both real in the shipped phrasebook: an atom that reads EXACTLY
' "{slotname}" splices the
' bound value's FULL form in structurally (a LIST, when the slot is an
' :expr/:cond - "total plus 1" binds a (+ total 1) list, not text); a
' slot GLUED onto a larger atom - "make-{d}", "xl{d}", BETA_REARVIEW.md's
' own documented idiom for building a keyword from an alternation's
' matched word - text-splices just that bound word into the identifier,
' the one place a text-level operation is still correct because the
' result must stay ONE atom, not become a list.
'
' G0 hazard, the reason BoundLookup below is a Sub with a ByRef out
' parameter and not a Variant-returning Function: a VBA Collection's
' hidden default member is Item, which takes an index. "target =
' expr" where expr evaluates to an object with no zero-argument
' default member raises 450 ("wrong number of arguments") - exactly
' what the form path's first live run surfaced, on the FIRST :expr
' slot whose bound value was a list rather than a bare atom. Set is
' the only safe way to move an object reference; BoundLookup Sets
' directly into the caller's variable, and the caller below branches
' on IsObject(that variable) - never on the raw call expression -
' before choosing Set or Let for its OWN assignment.
Private Function FormSubstitute(tmplForm As Variant, bn As Collection, bv As Collection) As Variant
    If Not IsObject(tmplForm) Then
        Dim s As String
        s = CStr(tmplForm)
        If Left$(s, 1) = "{" And Right$(s, 1) = "}" And Len(s) > 2 And InStr(2, s, "{") = 0 Then
            Dim bf As Variant
            BoundLookup Mid$(s, 2, Len(s) - 2), bn, bv, bf
            If IsObject(bf) Then
                Set FormSubstitute = bf
            Else
                FormSubstitute = bf
            End If
        ElseIf InStr(s, "{") > 0 Then
            FormSubstitute = SpliceEmbeddedSlots(s, bn, bv)
        Else
            FormSubstitute = tmplForm
        End If
        Exit Function
    End If
    Dim src As Collection, dst As New Collection
    Set src = tmplForm
    Dim e As Variant
    For Each e In src
        dst.Add FormSubstitute(e, bn, bv)
    Next
    Set FormSubstitute = dst
End Function

' F.2: bv's own form for slotName, whole - a list when the slot is
' :expr/:cond, an atom otherwise - Set into outVal (see FormSubstitute's
' own comment for why a Function return would be unsafe here). Every bv
' entry is already independently-valid single-form VLA text today
' (VlaStringLit's quoted literals, ParseExpr's/ParseCond's built forms,
' an alternation's matched surface word) - the same guarantee the text
' path has always silently depended on - so VLA.VlaReadForms(val) below
' always yields exactly one form. Falls back to the literal "{slotname}"
' text, unresolved, when bn has no entry by that name - the same no-op
' the old Replace() loop had for a template brace naming no declared
' pattern slot.
Private Sub BoundLookup(ByVal slotName As String, bn As Collection, bv As Collection, ByRef outVal As Variant)
    Dim k As Long
    For k = 1 To bn.Count
        If CStr(bn.Item(k)) = slotName Then
            Dim bound As Collection
            Set bound = VLA.VlaReadForms(CStr(bv.Item(k)))
            If bound.Count <> 1 Then
                VLA_Messages.RaiseMsg "english-slot-value-not-one-form", "slot", slotName, "count", bound.Count, "value", CStr(bv.Item(k))
            End If
            If IsObject(bound.Item(1)) Then
                Set outVal = bound.Item(1)
            Else
                outVal = bound.Item(1)
            End If
            Exit Sub
        End If
    Next
    outVal = "{" & slotName & "}"
End Sub

' F.2: scan atomText for every "{slotname}" run and replace it with
' EmbeddedSlotText's contribution - the general form of the "make-{d}"
' idiom (a slot anywhere inside a larger atom, not just as a suffix).
Private Function SpliceEmbeddedSlots(ByVal atomText As String, bn As Collection, bv As Collection) As String
    Dim r As String, i As Long, openPos As Long, closePos As Long
    i = 1
    Do While i <= Len(atomText)
        openPos = InStr(i, atomText, "{")
        If openPos = 0 Then
            r = r & Mid$(atomText, i)
            Exit Do
        End If
        closePos = InStr(openPos, atomText, "}")
        If closePos = 0 Then
            r = r & Mid$(atomText, i)
            Exit Do
        End If
        r = r & Mid$(atomText, i, openPos - i)
        r = r & EmbeddedSlotText(Mid$(atomText, openPos + 1, closePos - openPos - 1), bn, bv)
        i = closePos + 1
    Loop
    SpliceEmbeddedSlots = r
End Function

' F.2: the text one embedded slot contributes when it is glued onto a
' larger atom. Only a bare symbol can be glued into an identifier this
' way - a list or a quoted string spliced there would not be valid VLA
' under the OLD Replace() path either (raw text glued into the middle
' of a bareword, failing one stage later at VlaTranspile's own
' tokenizer); this raises the same failure earlier, with a clearer
' message, instead of reproducing the old path's garbage.
Private Function EmbeddedSlotText(ByVal slotName As String, bn As Collection, bv As Collection) As String
    Dim k As Long
    For k = 1 To bn.Count
        If CStr(bn.Item(k)) = slotName Then
            Dim bound As Collection
            Set bound = VLA.VlaReadForms(CStr(bv.Item(k)))
            If bound.Count <> 1 Then
                VLA_Messages.RaiseMsg "english-slot-value-not-one-form", "slot", slotName, "count", bound.Count, "value", CStr(bv.Item(k))
            End If
            ' VBA's Or does not short-circuit - CStr() on an object
            ' argument raises its own confusing error, so the object
            ' check must be a separate branch, never the left side of
            ' an Or evaluated alongside a CStr() on the same value.
            Dim badGlue As Boolean
            If IsObject(bound.Item(1)) Then
                badGlue = True
            Else
                badGlue = (Left$(CStr(bound.Item(1)), 1) = Chr$(34))
            End If
            If badGlue Then
                VLA_Messages.RaiseMsg "english-slot-glued-to-identifier", "quoted", "{" & slotName & "}", "value", CStr(bv.Item(k))
            End If
            EmbeddedSlotText = CStr(bound.Item(1))
            Exit Function
        End If
    Next
    EmbeddedSlotText = "{" & slotName & "}"
End Function

' F.2: the form path for one rule match. AddPhraseRule refuses to
' register a rule whose template doesn't parse as at least one form
' (TemplateForms raises there), so every loaded rule's forms collection
' is always non-empty by the time a match reaches here. Multiple
' top-level template forms join on their own lines, matching how
' EnglishToVla joins multi-statement text.
Private Function TryFormPath(ByVal idx As Long, bn As Collection, bv As Collection) As String
    Dim forms As Collection
    Set forms = mPatForms.Item(idx)
    Dim r As String
    Dim f As Variant
    For Each f In forms
        If Len(r) > 0 Then r = r & vbCrLf
        r = r & VLA.VlaWriteForm(FormSubstitute(f, bn, bv))
    Next
    TryFormPath = r
End Function

' F.2's dual-path era ended here. EnglishSetFormPath/EnglishFormPathEnabled
' (the dev/test on-off toggle) and EnglishFormPathSelfCheck (the A/B
' proof that comparing the two paths agreed) are retired along with
' mPatTmpls and TryPhrase's own Replace()-text fallback - there is only
' one path now, so there is nothing left to toggle or compare against.
' See BETA_REARVIEW.md's F.2 entry for the full retirement story;
' docs/TESTING.md's old Pass 2 (which called EnglishFormPathSelfCheck)
' is retired for the same reason - ordinary vocabulary loading already
' re-verifies every test:/fail: proof through the one remaining path.

' =====================================================================
'  G-RENDER: forms back to sentences - the reverse of this file's own
'  FormSubstitute. Given one concrete top-level VLA form (already past
'  its own {slot} placeholders - a real macro call, not a template),
'  find the loaded rule whose cached template form it structurally
'  matches and render that rule's English pattern with the concrete
'  bindings spliced back in.
'
'  v1 scope (BETA_REARVIEW.md's G-RENDER entry has the full design):
'  a rule is a render candidate only when its template compiles to
'  EXACTLY ONE top-level form (mPatForms(idx).Count = 1) - a
'  multi-statement template is not renderable yet. Ambiguity is real
'  and already present in the shipped corpus (delete-row's two
'  identical-shape rules; put-today/put-expr's literal-vs-wildcard
'  overlap), so a match is scored by specificity - how much of the
'  concrete form a template pins down with literal text rather than a
'  wildcard slot - and the most specific match wins; a true tie keeps
'  whichever rule was found first (registration order), the same
'  precedent G3's own duplicate-shape audit already uses. Original
'  word casing can never be recovered (VLA_Identity.Fold lowercases
'  every bareword at English-tokenize time, before any binding ever
'  exists) - a :range/:cell/:column value is canonicalized to
'  uppercase on render as a readability choice, not a restoration;
'  every other category prints its stored (lowercase) text as-is.
' =====================================================================

' The FormSubstitute inverse - now a thin pass-through to
' VLA_Unify.UnifyOneWay (PROLOG.1; see this file's own header note).
' bn/bv keep their G-RENDER-only convention unchanged: bn holds slot
' names, bv holds the RAW bound form (an atom or a Collection, never
' VLA text) - distinct from FormSubstitute's own bn/bv, which hold
' text; the two are never passed to each other's functions. Callers
' must still pass a FRESH bn/bv pair per attempt (UnifyOneWay leaves
' them however far the walk got the moment anything fails to unify) -
' FindRenderRule's own comment already names why ("As New" inside a
' loop only auto-instantiates once).
Private Function UnifyForm(tmplForm As Variant, concreteForm As Variant, _
                            bn As Collection, bv As Collection) As Boolean
    UnifyForm = VLA_Unify.UnifyOneWay(tmplForm, concreteForm, bn, bv)
End Function

' G0 hazard (same one BoundLookup's own comment names): a Collection's
' hidden default member takes an index, so "target = bv.Item(k)" for an
' object-valued item raises 450. A ByRef-out Sub, branching on
' IsObject(bv.Item(k)) before choosing Set or Let, is the only safe shape.
Private Sub RenderBoundLookup(ByVal slotName As String, bn As Collection, bv As Collection, ByRef outVal As Variant)
    Dim k As Long
    For k = 1 To bn.Count
        If CStr(bn.Item(k)) = slotName Then
            If IsObject(bv.Item(k)) Then
                Set outVal = bv.Item(k)
            Else
                outVal = bv.Item(k)
            End If
            Exit Sub
        End If
    Next
End Sub

' Match quality: the count of tmplForm's literal leaf atoms (no braces
' at all) - a template that pins down more of the concrete form with
' its OWN vocabulary, rather than a wildcard slot, is the more specific
' match. An :expr/:cond slot's bare-brace atom unifies with ANY
' subform, so a general rule (put {e:expr} into cell {r:cell}) always
' also matches whatever a specific one does (put today into cell
' {r:cell}) - this score is what lets the specific one win instead.
Private Function TemplateSpecificity(ByVal tmplForm As Variant) As Long
    If Not IsObject(tmplForm) Then
        If InStr(CStr(tmplForm), "{") = 0 Then TemplateSpecificity = 1
        Exit Function
    End If
    Dim lst As Collection
    Set lst = tmplForm
    Dim e As Variant
    For Each e In lst
        TemplateSpecificity = TemplateSpecificity + TemplateSpecificity(e)
    Next
End Function

' Structural unification alone is blind to a slot's DECLARED category -
' two rules with the identical template shape but different typed slots
' (put into cell {r:cell} vs. put into range {r:range}; ...column
' {c:column}... vs. ...column number {c:expr}...) tie on both form and
' specificity score, since a brace is a brace regardless of what
' category follows the colon in the PATTERN text (invisible to the
' template FORM entirely). This gate re-runs each candidate's OWN typed
' slots through the same RefShapeOk check the forward grammar itself
' enforces, against the bound text UnifyForm actually extracted, and
' disqualifies a candidate outright when a bound value doesn't fit the
' shape its own rule declares - e.g. a multi-cell "a1:b2" bound to a
' :cell slot, or a bare number "1" bound to a :column slot. A slot bound
' to a LIST (not a single atom) can never satisfy any typed-reference
' category, so it disqualifies immediately without calling RefShapeOk.
Private Function CandidateShapeOk(ByVal idx As Long, bn As Collection, bv As Collection) As Boolean
    Dim items As Collection
    Set items = mPatItems.Item(idx)
    Dim it As Variant, t As String, slotName As String, cat As String
    Dim hasDefault As Boolean, defaultVal As String
    For Each it In items
        t = CStr(it)
        If IsSlotTok(t, slotName, cat, hasDefault, defaultVal) Then
            Select Case cat
                Case "cell", "range", "column", "sheet", "color"
                    Dim bound As Variant
                    RenderBoundLookup slotName, bn, bv, bound
                    If IsObject(bound) Then Exit Function
                    If Not RefShapeOk(cat, StripQuoteSigil(CStr(bound))) Then Exit Function
            End Select
        End If
    Next
    CandidateShapeOk = True
End Function

' Scans every single-top-level-form rule for one whose template
' unifies against concreteForm AND whose own typed slots actually fit
' the bound text's shape (CandidateShapeOk), keeping the most specific
' match found (a strictly higher score replaces the current best; a
' tie keeps whichever rule was found FIRST, i.e. registration order -
' the same first-loaded-wins precedent G3's duplicate-shape audit
' already uses).
Private Function FindRenderRule(ByVal concreteForm As Variant, ByRef bestIdx As Long, _
                                 ByRef bestBn As Collection, ByRef bestBv As Collection) As Boolean
    Dim idx As Long, bestScore As Long
    bestIdx = 0
    bestScore = -1
    Dim bn As Collection, bv As Collection
    For idx = 1 To mPatItems.Count
        Dim forms As Collection
        Set forms = mPatForms.Item(idx)
        If forms.Count = 1 Then
            ' G0: a FRESH pair every attempt - "Dim ... As New" inside
            ' this loop would auto-instantiate lazily and then reuse the
            ' SAME Collection for every rule (As New only allocates once
            ' per procedure, on first Nothing access), silently leaking
            ' one rule's bindings into the next rule's unify attempt.
            ' An explicit Set after a plain Dim is the only shape that
            ' actually allocates a new object each iteration.
            Set bn = New Collection
            Set bv = New Collection
            If UnifyForm(forms.Item(1), concreteForm, bn, bv) Then
                If CandidateShapeOk(idx, bn, bv) Then
                    Dim score As Long
                    score = TemplateSpecificity(forms.Item(1))
                    If score > bestScore Then
                        bestScore = score
                        bestIdx = idx
                        Set bestBn = bn
                        Set bestBv = bv
                    End If
                End If
            End If
        End If
    Next
    FindRenderRule = (bestIdx > 0)
End Function

' The first branch of a bare/braced alternation spec, stem only - the
' deterministic choice render makes wherever the form carries no trace
' of which branch/surface was actually typed (a bare "into|in" binds
' nothing at all; a bound alternation slot's value IS its stem, already
' unambiguous - see RenderSlotValue).
Private Function FirstAltSurface(ByVal spec As String) As String
    Dim alts() As String
    alts = Split(spec, "|")
    Dim first As String
    first = alts(LBound(alts))
    Dim sp As Long
    sp = InStr(first, "/")
    If sp > 0 Then
        FirstAltSurface = Left$(first, sp - 1)
    Else
        FirstAltSurface = first
    End If
End Function

Private Function StripQuoteSigil(ByVal s As String) As String
    If Left$(s, 1) = Chr$(34) Then
        StripQuoteSigil = Mid$(s, 2)
    Else
        StripQuoteSigil = s
    End If
End Function

' LE.12: the one word a (negating-word "...") declaration names, folded,
' or the empty text where it names no one word: one argument, in quotes,
' of the letters the tokenizer makes a word of (a to z, a digit, the
' underscore and the hyphen), the first of them a letter. Each character
' is judged by its number, so the answer is the same under any Option
' Compare.
Private Function NegatingWordOf(ByVal flc As Collection) As String
    If flc.Count <> 2 Then Exit Function
    If IsObject(flc.Item(2)) Then Exit Function
    Dim said As String
    said = CStr(flc.Item(2))
    If Left$(said, 1) <> Chr$(34) Then Exit Function
    Dim w As String
    w = VLA_Identity.Fold(Mid$(said, 2))
    If Len(w) = 0 Then Exit Function
    Dim i As Long
    For i = 1 To Len(w)
        Select Case AscW(Mid$(w, i, 1))
            Case 97 To 122
            Case 48 To 57, 95, 45
                If i = 1 Then Exit Function
            Case Else
                Exit Function
        End Select
    Next i
    NegatingWordOf = w
End Function

' Formats one resolved slot binding for splicing into English text, per
' its pattern-declared category (read from mPatItems, never from
' mPatForms - the template form carries no category info at all, only
' the pattern text does).
Private Function RenderSlotValue(ByVal cat As String, ByVal bound As Variant) As String
    If IsAltCat(cat) Then
        ' bound is the matched STEM (TryPhrase's own Case Else binds
        ' the stem, never the full surface) - print it as-is. Which of
        ' the branch's one or two surfaces (stem alone, or stem+suffix)
        ' produced it is not recoverable from the form, so the stem is
        ' what prints: always legal VLA, occasionally the less fluent
        ' of two English spellings ("ascend" for a stem/suffix branch
        ' like ascend/ing, never "ascending").
        RenderSlotValue = CStr(bound)
        Exit Function
    End If
    Select Case cat
        Case "range", "cell", "column"
            RenderSlotValue = UCase$(StripQuoteSigil(CStr(bound)))
        Case "sheet", "color", "text"
            RenderSlotValue = StripQuoteSigil(CStr(bound))
        Case "var", "name"
            RenderSlotValue = CStr(bound)
        Case "role"
            ' G-PROLOG: the variable back to the noun that named it.
            ' RoleToVarName only ever raises the first letter, so
            ' lowering it is the exact inverse and the sentence
            ' round-trips - unlike the conditions slot below.
            RenderSlotValue = LCase$(StripQuoteSigil(CStr(bound)))
        Case "relation"
            ' G-PROLOG: a relation name prints as the word it was.
            RenderSlotValue = StripQuoteSigil(CStr(bound))
        Case "expr", "cond"
            RenderSlotValue = RenderExprForm(bound)
        Case "conditions", "clause", "question"
            ' G-PROLOG: this sub-grammar has no reverse yet. It prints
            ' the clause text it parsed to - readable, and honest about
            ' what it is - and sets the fallback flag, so the render
            ' self-check counts the rule as "not round-trip tested"
            ' rather than claiming a round trip it cannot make. The
            ' fallback is RenderExprForm's own existing category for
            ' exactly this: something printable that is not promised to
            ' re-parse. Writing the reverse grammar is slice 2's, beside
            ' the multi-word relation that needs the same machinery.
            mLastRenderUsedFallback = True
            RenderSlotValue = StripQuoteSigil(CStr(bound))
        Case Else
            VLA_Messages.RaiseMsg "english-render-no-category-renderer", "cat", cat
    End Select
End Function

' The one place a slot's bound value can be an arbitrary sub-form
' rather than a single atom - its own small, separate grammar, mirroring
' ParseSum/ParseProd/ParseCond's operator table in reverse. Two English
' surfaces can parse to the same operator symbol ("times" and
' "multiplied by" both read as *) so render commits to exactly one
' canonical word per symbol. Anything outside this known table (the
' blank?/contains/divisible/mod-based idioms ParseCondSimple's own
' special forms expand into) falls back to raw VLA text spliced into
' the sentence - always legal-looking, never a rendering failure, just
' occasionally inelegant - and sets mLastRenderUsedFallback so a caller
' auditing round-trip fidelity (EnglishRenderSelfCheck) knows this
' particular render was never round-trip tested.
Private Function RenderExprForm(ByVal v As Variant) As String
    If Not IsObject(v) Then
        RenderExprForm = StripQuoteSigil(CStr(v))
        Exit Function
    End If
    Dim lst As Collection
    Set lst = v
    If lst.Count = 3 Then
        Dim head As String
        head = CStr(lst.Item(1))
        Dim opWord As String
        opWord = ExprOpWord(head)
        If Len(opWord) > 0 Then
            RenderExprForm = RenderExprForm(lst.Item(2)) & " " & opWord & " " & RenderExprForm(lst.Item(3))
            Exit Function
        End If
        If head = "and" Or head = "or" Then
            RenderExprForm = RenderExprForm(lst.Item(2)) & " " & head & " " & RenderExprForm(lst.Item(3))
            Exit Function
        End If
    End If
    mLastRenderUsedFallback = True
    RenderExprForm = VLA.VlaWriteForm(v)
End Function

' The public entry point: render one concrete top-level form as an
' English sentence. Raises when no loaded rule's cached template form
' unifies against it - a caller wanting a softer "can this be rendered"
' check should trap this rather than pre-testing, since FindRenderRule
' is the only thing that actually knows.
Public Function EnglishRenderForm(ByVal concreteForm As Variant) As String
    VLA_Provenance.VlaClosedToCells "EnglishRenderForm"
    EnsureInit
    mLastRenderUsedFallback = False
    Dim idx As Long, bn As Collection, bv As Collection
    If Not FindRenderRule(concreteForm, idx, bn, bv) Then
        VLA_Messages.RaiseMsg "english-render-no-matching-rule", "form", VLA.VlaWriteForm(concreteForm)
    End If
    Dim items As Collection
    Set items = mPatItems.Item(idx)
    Dim r As String
    Dim it As Variant, t As String, slotName As String, cat As String
    Dim hasDefault As Boolean, defaultVal As String, ow As String
    Dim word As String
    For Each it In items
        t = CStr(it)
        word = ""
        If IsSlotTok(t, slotName, cat, hasDefault, defaultVal) Then
            Dim bound As Variant
            RenderBoundLookup slotName, bn, bv, bound
            word = RenderSlotValue(cat, bound)
        ElseIf IsOptTok(t, ow) Then
            ' v1 policy: an optional literal never prints - the form
            ' carries no trace of whether one was present in the
            ' original sentence, so render always takes the shortest
            ' legal reading.
            word = ""
        ElseIf InStr(t, "|") > 0 Or InStr(t, "/") > 0 Then
            ' A bare alternation ("into|in") binds nothing - same
            ' reasoning, print the first branch deterministically.
            word = FirstAltSurface(t)
        Else
            word = t
        End If
        If Len(word) > 0 Then
            If Len(r) > 0 Then r = r & " "
            r = r & word
        End If
    Next
    If Len(r) > 0 Then r = UCase$(Left$(r, 1)) & Mid$(r, 2)
    EnglishRenderForm = r & "."
End Function

' Convenience wrapper over EnglishRenderForm for a caller holding VLA
' source text rather than an already-parsed form.
Public Function EnglishRenderText(ByVal vlaText As String) As String
    VLA_Provenance.VlaClosedToCells "EnglishRenderText"
    Dim forms As Collection
    Set forms = VLA.VlaReadForms(vlaText)
    If forms.Count <> 1 Then
        VLA_Messages.RaiseMsg "english-render-not-single-form", "count", forms.Count
    End If
    EnglishRenderText = EnglishRenderForm(forms.Item(1))
End Function

' Builds a synthetic-but-legal binding for every slot in rule idx's own
' pattern, one representative value per category - not real user data,
' just enough to instantiate the rule's template into a concrete form
' via FormSubstitute (this is FormSubstitute's OWN bn/bv convention,
' text values, NOT UnifyForm's raw-form convention - the two never mix).
' Returns False (bn/bv left partial) the moment a slot's category isn't
' one of the ones this function knows how to synthesize - today that
' never happens (the list matches ValidateRuleItems's own known-category
' set exactly), but a future category addition should fail this loudly
' rather than synthesize nonsense.
Private Function BuildSyntheticBindings(ByVal idx As Long, bn As Collection, bv As Collection) As Boolean
    Dim items As Collection
    Set items = mPatItems.Item(idx)
    Dim it As Variant, t As String, slotName As String, cat As String
    Dim hasDefault As Boolean, defaultVal As String
    For Each it In items
        t = CStr(it)
        If IsSlotTok(t, slotName, cat, hasDefault, defaultVal) Then
            Dim val As String
            If IsAltCat(cat) Then
                val = FirstAltSurface(cat)         ' a bare stem atom
            Else
                Select Case cat
                    Case "range":            val = """a1:b2"""
                    Case "cell":             val = """a1"""
                    Case "column":           val = """a"""
                    Case "sheet", "color", "text": val = """stub"""
                    Case "var", "name":      val = "stubvar"
                    Case "expr":             val = "1"
                    Case "cond":             val = "(> 1 0)"
                    ' G-PROLOG: a conditions slot binds TWO names, the
                    ' goals and the projection rules beside them, so the
                    ' stub supplies both - the render self-check would
                    ' otherwise find a template hole with no binding.
                    Case "role":             val = """Stubrole"""
                    Case "relation":         val = """stubrel"""
                    Case "conditions":       val = """(stub Stubrole)"""
                    Case "clause":           val = """(fact (stub x))"""
                    Case "question":         val = """(query (stub x))"""
                    Case Else
                        BuildSyntheticBindings = False
                        Exit Function
                End Select
            End If
            bn.Add slotName
            bv.Add val
            If cat = "conditions" Then
                bn.Add slotName & "-rules"
                bv.Add """"""
            End If
            If cat = "question" Then
                bn.Add slotName & "-engine"
                bv.Add """PROLOG"""
            End If
        End If
    Next
    BuildSyntheticBindings = True
End Function

' Re-parses a single already-rendered sentence through the SAME
' machinery RunVocabTest uses for every test:/fail: line (state
' save/restore included - this exact minimal save/restore is already
' exercised at full corpus scale on every vocabulary load, not a novel
' pattern) and reads the resulting VLA text back into a form. Returns
' False on any failure to translate or to read back as exactly one
' form - never raises.
Private Function ReparseSentenceToForm(ByVal sentence As String, ByRef outForm As Variant) As Boolean
    Dim savedD As Collection, savedA As Collection
    Set savedD = mDeclared
    Set savedA = mAssigned
    Set mDeclared = New Collection
    Set mAssigned = New Collection
    Dim savedSusp As Boolean
    savedSusp = mUsageSuspended
    mUsageSuspended = True

    Dim toks() As String, pos As Long, got As String
    On Error GoTo fail
    toks = CanonicalizeStructuralWords(EnTokenize(sentence))   ' LX5.1
    pos = 1
    mTopSentence = True            ' AXM.2: a rendered sentence stands as a program's row does
    got = ParseStmt(toks, pos, 0)
    On Error GoTo 0

    Set mDeclared = savedD
    Set mAssigned = savedA
    mUsageSuspended = savedSusp

    Dim forms As Collection
    On Error Resume Next
    Set forms = VLA.VlaReadForms(got)
    On Error GoTo 0
    If forms Is Nothing Then Exit Function
    If forms.Count <> 1 Then Exit Function
    If IsObject(forms.Item(1)) Then
        Set outForm = forms.Item(1)
    Else
        outForm = forms.Item(1)
    End If
    ReparseSentenceToForm = True
    Exit Function

fail:
    Set mDeclared = savedD
    Set mAssigned = savedA
    mUsageSuspended = savedSusp
End Function

' G-RENDER's own corpus-wide prover, in EnglishFormPathSelfCheck's own
' spirit: for every single-top-level-form rule, synthesize a legal
' instance of its template, render it, and (when the render didn't fall
' back to raw VLA text for an out-of-scope :expr/:cond shape) re-parse
' the rendered sentence and confirm it reproduces the IDENTICAL form -
' never a text-identity check, since original word casing is never
' recoverable by construction (see this section's own opening comment).
' Deliberately does not require the WINNING rule to be idx itself:
' under real ambiguity (delete-row's pair, put-today/put-expr's overlap)
' a different, equally-or-more-specific rule may legitimately render the
' same synthetic instance - the invariant this checks is that SOME
' render-then-reparse cycle preserves the form, not that idx's own
' English wins the vote, which is the correct, general thing to assert
' about an ambiguity-tolerant renderer. Run after a normal vocabulary
' load; operates on whatever grammar is currently loaded.
Public Function EnglishRenderSelfCheck() As String
    VLA_Provenance.VlaClosedToCells "EnglishRenderSelfCheck"
    EnsureInit
    Dim idx As Long
    Dim total As Long, rendered As Long, roundTripped As Long, usedFallback As Long, failedCount As Long
    Dim report As String
    Dim bn As Collection, bv As Collection
    For idx = 1 To mPatItems.Count
        Dim forms As Collection
        Set forms = mPatForms.Item(idx)
        If forms.Count = 1 Then
            total = total + 1
            ' G0: same "As New in a loop" hazard FindRenderRule's own
            ' comment names - a fresh pair every rule, explicitly.
            Set bn = New Collection
            Set bv = New Collection
            If BuildSyntheticBindings(idx, bn, bv) Then
                mLastRenderUsedFallback = False
                Dim sentence As String
                On Error Resume Next
                Err.Clear
                sentence = EnglishRenderForm(FormSubstitute(forms.Item(1), bn, bv))
                Dim errDesc As String
                errDesc = Err.Description
                Dim hadErr As Boolean
                hadErr = (Err.Number <> 0)
                On Error GoTo 0
                If hadErr Then
                    failedCount = failedCount + 1
                    report = report & "  [" & idx & "] '" & mPatTexts.Item(idx) & "' - render FAILED: " & errDesc & vbCrLf
                Else
                    rendered = rendered + 1
                    If mLastRenderUsedFallback Then
                        usedFallback = usedFallback + 1
                    Else
                        Dim reForm As Variant
                        If Not ReparseSentenceToForm(sentence, reForm) Then
                            failedCount = failedCount + 1
                            report = report & "  [" & idx & "] '" & mPatTexts.Item(idx) & "' -> """ & sentence & _
                                """ did not re-parse at all" & vbCrLf
                        ElseIf VLA.VlaWriteForm(reForm) <> VLA.VlaWriteForm(FormSubstitute(forms.Item(1), bn, bv)) Then
                            failedCount = failedCount + 1
                            report = report & "  [" & idx & "] '" & mPatTexts.Item(idx) & "' -> """ & sentence & _
                                """ re-parsed to a DIFFERENT form (got " & VLA.VlaWriteForm(reForm) & ")" & vbCrLf
                        Else
                            roundTripped = roundTripped + 1
                        End If
                    End If
                End If
            End If
        End If
    Next
    EnglishRenderSelfCheck = "G-RENDER self-check: " & total & " single-form rules, " & _
        rendered & " rendered, " & roundTripped & " round-tripped to an identical form, " & _
        usedFallback & " used the raw expr/cond fallback (not round-trip tested), " & _
        failedCount & " failed." & vbCrLf & report
End Function

' G1: registration-time validation. Before this, an unknown slot
' category raised at MATCH time - during the first Check of any
' sentence - which is the wrong moment and the wrong audience. A
' vocabulary's shape errors now refuse at load, where the test:
' gates already live. Checks: a non-alternation category must be a
' known one; every alternation branch must be a word (empty branches
' come from typos like {d:left|}); optional literals must be closed
' and non-empty (IsOptTok raises its own directions).
Private Sub ValidateRuleItems(ByVal pattern As String, items As Collection)
    Dim it As Variant
    Dim t As String, sn As String, ct As String, ow As String
    Dim alts() As String
    Dim ai As Long
    Dim altv As Variant
    For Each it In items
        t = it
        If IsSlotTok(t, sn, ct) Then
            If IsAltCat(ct) Then
                alts = Split(ct, "|")
                For ai = LBound(alts) To UBound(alts)
                    If Len(Trim$(alts(ai))) = 0 Then
                        VLA_Messages.RaiseMsg "english-alternation-empty-branch", "pattern", pattern, "token", t, "example", "{name:word|word}"
                    End If
                    ValidateSurfaceSpec pattern, "branch", VLA_Identity.Fold(alts(ai))
                Next
            Else
                Select Case ct
                    Case "name", "var", "text", "expr", "cond", "conditions", "role", "relation", "clause", "question", _
                         "range", "cell", "column", "sheet", "color", "path"
                        ' known category (the five before "path" are
                        ' G2's typed reference slots - :text plus a
                        ' shape check; "path" is G-PATH's own, quoted-
                        ' or-variable, see MatchPathToken's header note)
                    Case "text-list", "range-list", "cell-list", _
                         "column-list", "sheet-list", "color-list"
                        ' G6: list-valued slots - same six shapes, one
                        ' or more comma-separated items instead of one.
                        ' This whitelist is a SEPARATE gate from
                        ' TryPhrase's own Select Case cat dispatch
                        ' (below in this file) - found live, the hard
                        ' way, the first time TestG6 actually ran: this
                        ' registration-time check (runs before a
                        ' sentence is ever matched) has to know about a
                        ' new category too, or a real rule using one
                        ' never gets past load, regardless of whether
                        ' TryPhrase itself is correct.
                    Case Else
                        VLA_Messages.RaiseMsg "english-unknown-slot-category", "pattern", pattern, "cat", ct, "example", "{name:word|word}"
                End Select
            End If
        Else
            If IsOptTok(t, ow) Then
                For Each altv In Split(ow, "|")
                    If Len(Trim$(CStr(altv))) = 0 Then
                        VLA_Messages.RaiseMsg "english-optional-empty-branch", "pattern", pattern, "token", t
                    End If
                    ValidateSurfaceSpec pattern, "optional literal", VLA_Identity.Fold(CStr(altv))
                Next
            ElseIf InStr(t, "|") > 0 Or InStr(t, "/") > 0 Then
                ' G10: bare surface tokens validate branch by branch,
                ' the same rules as braced alternations.
                For Each altv In Split(t, "|")
                    If Len(Trim$(CStr(altv))) = 0 Then
                        VLA_Messages.RaiseMsg "english-bare-alternation-empty-branch", "pattern", pattern, "token", t
                    End If
                    ValidateSurfaceSpec pattern, "branch", VLA_Identity.Fold(CStr(altv))
                Next
            End If
        End If
    Next
End Sub

' G1: optional literal spelling is [word] - one word, matched when
' present, free when absent. Returns True and fills word for a
' well-formed optional; raises with directions on a malformed one;
' False for anything not starting with "[".
Private Function IsOptTok(ByVal t As String, ByRef word As String) As Boolean
    If Left$(t, 1) <> "[" Then Exit Function
    If Right$(t, 1) <> "]" Or Len(t) < 3 Then
        VLA_Messages.RaiseMsg "english-optional-not-closed", "token", t
    End If
    word = VLA_Identity.Fold(Mid$(t, 2, Len(t) - 2))
    IsOptTok = True
End Function

' G1.1 (owner design): a branch or optional literal may carry ONE
' slash - stem/suffix - matching the stem surface OR the stem+suffix
' surface, and the STEM is what binds: {d:left|right|center/ed}
' accepts "center" and "centered" and binds "center" either way, so
' a template's xl{d} stays xlcenter whichever surface the writer
' chose. A slash can never collide with sentence text: "/" is not a
' word character in the tokenizer, so no sentence token contains one.
' G1.2 (maiden-run fix): the alternation classifier. "Contains a
' pipe" was too narrow - a SINGLE-branch surface form {d:center/ed}
' (one branch, two surfaces) has no pipe, yet is the documented
' idiom for a bare word with two spellings. A category is a surface
' slot when it carries either marker; real categories (name, var,
' text, expr, cond) contain neither, so nothing legitimate moves.
Private Function IsAltCat(ByVal cat As String) As Boolean
    IsAltCat = (InStr(cat, "|") > 0 Or InStr(cat, "/") > 0)
End Function

Private Function SurfaceMatch(ByVal spec As String, ByVal tok As String, ByRef stem As String) As Boolean
    Dim sp As Long
    sp = InStr(spec, "/")
    If sp = 0 Then
        stem = spec
        SurfaceMatch = (tok = spec)
    Else
        stem = Left$(spec, sp - 1)
        SurfaceMatch = (tok = stem) Or (tok = stem & Mid$(spec, sp + 1))
    End If
End Function

' G10: every surface of every branch of a bare spec - left|center/ed
' yields left, center, centered. Serves lint and signatures.
Private Function BareSurfaces(ByVal spec As String) As Collection
    Dim r As New Collection
    Dim alts() As String
    Dim ai As Long
    Dim f As Variant
    alts = Split(spec, "|")
    For ai = LBound(alts) To UBound(alts)
        For Each f In SurfaceForms(VLA_Identity.Fold(alts(ai)))
            r.Add CStr(f)
        Next
    Next
    Set BareSurfaces = r
End Function

' G10: match a token against a bare surface spec - branches split on
' |, each branch a word or stem/suffix - binding nothing. Serves the
' bare-alternation pattern tokens and alternation-carrying optionals.
Private Function BareAltMatch(ByVal spec As String, ByVal tok As String) As Boolean
    Dim alts() As String
    Dim ai As Long
    Dim dummy As String
    alts = Split(spec, "|")
    For ai = LBound(alts) To UBound(alts)
        If SurfaceMatch(VLA_Identity.Fold(alts(ai)), tok, dummy) Then
            BareAltMatch = True
            Exit Function
        End If
    Next
End Function

' G1.1: the surface forms a branch/optional spec can present - one
' for a plain word, two for stem/suffix. Serves the near-miss
' description, the operator-word lint, and signature expansion.
Private Function SurfaceForms(ByVal spec As String) As Collection
    Dim r As New Collection
    Dim sp As Long
    sp = InStr(spec, "/")
    If sp = 0 Then
        r.Add spec
    Else
        r.Add Left$(spec, sp - 1)
        r.Add Left$(spec, sp - 1) & Mid$(spec, sp + 1)
    End If
    Set SurfaceForms = r
End Function

' G1.1: validation shared by branches and optionals - at most one
' slash, both sides non-empty. Raises with directions.
Private Sub ValidateSurfaceSpec(ByVal pattern As String, ByVal where As String, ByVal spec As String)
    Dim first As Long
    first = InStr(spec, "/")
    If first = 0 Then Exit Sub
    If InStr(first + 1, spec, "/") > 0 Then
        VLA_Messages.RaiseMsg "english-surface-spec-multi-slash", "pattern", pattern, "where", where, "spec", spec
    End If
    If first = 1 Or first = Len(spec) Then
        VLA_Messages.RaiseMsg "english-surface-spec-empty-side", "pattern", pattern, "where", where, "spec", spec
    End If
End Sub

' G3 perf: record ONE rule as the owner of ONE exact signature string -
' idempotent (never overwrites an existing owner), which is what makes
' this safe under mAuditMode's own tolerance for an unmarked duplicate
' actually registering anyway: the FIRST rule to claim a shape keeps
' owning it in mSigOwner, exactly matching what real dispatch would
' actually do (first match wins, in registration order) - a later
' rule sharing the same shape is real, load-bearing information (it's
' the whole reason the duplicate check exists), not a bug to silently
' overwrite away.
' ---------------------------------------------------------------------
'  Registration-time linting. Warnings accumulate (they never block
'  registration); read them with EnglishLintReport.
' ---------------------------------------------------------------------
Private Sub AddSigOwner(ByVal sig As String, ByVal idx As Long)
    If Not CollHasKey(mSigOwner, sig) Then mSigOwner.Add idx, sig
End Sub

' G3 perf: rebuild mSigOwner from scratch against whatever mPatItems/
' mPatSigs currently hold. Only two callers, both cold paths where an
' O(corpus size) rebuild is the right trade for correctness over
' incremental bookkeeping: EnsureInit's own fresh-grammar case (empty,
' trivially correct either way) and RestoreRules (EnglishTryRule's
' snapshot/discard flow) - a candidate rule's AddPhraseRule call
' already added its OWN temporary entries into mSigOwner via the
' incremental path below, and RestoreRules's whole job is discarding
' that candidate, so mSigOwner has to be re-derived from the RESTORED
' table, not patched - the same reasoning RestoreRules's own
' `mDspValid = False` line already states for the dispatch index.
Private Sub RebuildSigOwner()
    Set mSigOwner = New Collection
    Dim i As Long, sigv As Variant
    For i = 1 To mPatItems.Count
        For Each sigv In ExpandedSignatures(mPatItems.Item(i))
            AddSigOwner CStr(sigv), i
        Next
    Next
End Sub

' F.4 (shape 2): a noise word ("a"/"an"/"the"/"please") is stripped from
' every PATTERN at registration (IsNoiseWord, called from AddPhraseRule)
' before this function or the matcher ever sees it. When one of those
' words sits immediately before a {...} slot in the raw pattern, the
' slot silently swallows whatever token the input leaves in the noise
' word's place instead of its intended value - confirmed live in
' espanol.vla's "envia un correo a {who:expr} ..." (the French "a"/
' Spanish "a" preposition collides with the English article list this
' engine shares across every <lingua>-vla dialect). Purely lexical: a
' scan of the raw pattern string, before noise-word stripping, needs
' no grammar reasoning.
Private Sub LintNoiseWordBeforeSlot(ByVal pattern As String)
    Dim parts() As String
    Dim i As Long
    Dim w As String, nxt As String
    parts = Split(pattern, " ")
    For i = LBound(parts) To UBound(parts) - 1
        w = VLA_Identity.Fold(Trim$(parts(i)))
        If IsNoiseWord(w) Then
            nxt = Trim$(parts(i + 1))
            If Left$(nxt, 1) = "{" Then
                mLintWarnings.Add "pattern '" & pattern & "': noise word '" & w & _
                    "' immediately precedes slot " & nxt & " - '" & w & _
                    "' is stripped from the pattern at registration, so the slot will silently swallow whatever token the input leaves in its place"
            End If
        End If
    Next
End Sub

Private Function LintRule(ByVal pattern As String, items As Collection, _
                          Optional ByVal skipIdx As Long = 0) As String
    Dim it As Variant
    Dim t As String, prevCat As String
    Dim sn As String, ct As String, ow As String
    Dim alts() As String
    Dim ai As Long
    Dim sfv As Variant
    LintNoiseWordBeforeSlot pattern
    prevCat = ""
    For Each it In items
        t = it
        If IsSlotTok(t, sn, ct) Then
            If IsAltCat(ct) Then
                ' G1: an alternation consumes a literal token, so a
                ' branch that IS an operator word after an expression
                ' slot is unreachable - same class as the literal
                ' warning below, per branch.
                If prevCat = "expr" Or prevCat = "cond" Then
                    alts = Split(ct, "|")
                    For ai = LBound(alts) To UBound(alts)
                        ' G1.1: check every surface a branch presents.
                        For Each sfv In SurfaceForms(VLA_Identity.Fold(alts(ai)))
                            If IsExprOpWord(CStr(sfv)) Or _
                               (prevCat = "cond" And (CStr(sfv) = "and" Or CStr(sfv) = "or")) Then
                                mLintWarnings.Add "pattern '" & pattern & "': alternative '" & CStr(sfv) & _
                                    "' directly follows a {:" & prevCat & "} slot - the expression will consume it and that branch can never match"
                            End If
                        Next
                    Next
                End If
                prevCat = ""
            Else
                prevCat = ct
            End If
        ElseIf InStr(t, "|") > 0 Or InStr(t, "/") > 0 Then
            ' G10: a bare surface token consumes a literal - the same
            ' per-branch, per-surface operator check as a braced
            ' alternation, and prevCat resets for the same reason.
            If prevCat = "expr" Or prevCat = "cond" Then
                For Each sfv In BareSurfaces(t)
                    If IsExprOpWord(CStr(sfv)) Or _
                       (prevCat = "cond" And (CStr(sfv) = "and" Or CStr(sfv) = "or")) Then
                        mLintWarnings.Add "pattern '" & pattern & "': alternative '" & CStr(sfv) & _
                            "' directly follows a {:" & prevCat & "} slot - the expression will consume it and that branch can never match"
                    End If
                Next
            End If
            prevCat = ""
        ElseIf IsOptTok(t, ow) Then
            ' G1: an optional operator word after an expression slot
            ' is consumed whenever present; and because it may be
            ' ABSENT, the expression stays adjacent to whatever
            ' follows - prevCat deliberately persists.
            If (prevCat = "expr" Or prevCat = "cond") And IsExprOpWord(ow) Then
                mLintWarnings.Add "pattern '" & pattern & "': optional literal '" & ow & _
                    "' directly follows a {:" & prevCat & "} slot - the expression will consume it whenever it is present"
            ElseIf prevCat = "cond" And (ow = "and" Or ow = "or") Then
                mLintWarnings.Add "pattern '" & pattern & "': optional literal '" & ow & _
                    "' directly follows a {:cond} slot - the condition will consume it whenever it is present"
            End If
        Else
            If (prevCat = "expr" Or prevCat = "cond") And IsExprOpWord(t) Then
                mLintWarnings.Add "pattern '" & pattern & "': literal '" & t & _
                    "' directly follows a {:" & prevCat & "} slot - the expression will consume it and the rule can never match"
            ElseIf prevCat = "cond" And (t = "and" Or t = "or") Then
                mLintWarnings.Add "pattern '" & pattern & "': literal '" & t & _
                    "' directly follows a {:cond} slot - the condition will consume it and the rule can never match"
            End If
            prevCat = ""
        End If
    Next

    ' Duplicate check against already-registered rules, over EXPANDED
    ' signatures (G1): every alternation branch and every optional
    ' include/omit is its own shape, so two rules that can claim the
    ' same sentence are flagged even when their spellings differ -
    ' "fix {w:cell|range} {r:text}" collides with "fix cell {r:text}"
    ' on the cell branch, and "warm cell {r:text} [up]" collides with
    ' "warm cell {r:text}" on the omitted branch. (An earlier
    ' prefix-extension warning was removed: under whole-sentence
    ' matching, a general rule registered before a longer one that
    ' extends it simply fails at its period and falls through - it
    ' cannot shadow.)
    ' G3 perf: mSigOwner (one exact signature -> its earliest owner)
    ' answers "does anything already own this shape" in O(1)-ish
    ' Collection-key time, replacing an O(already-registered rules)
    ' InStr scan per signature - was O(corpus size) per registration,
    ' O(corpus size squared) per full load, unmeasured as a problem
    ' today at ~114 rules but exactly the cost class the 10-20-more-
    ' languages plan would eventually make felt (shape 1's own
    ' AuditCrossRuleShadow regression is the concrete precedent).
    ' Semantically identical to the scan it replaces - same exact-
    ' signature-string equality, same skipIdx exclusion for an
    ' override checking against its own not-yet-replaced target - with
    ' one cosmetic difference documented where it matters less: a rule
    ' that collides with MULTIPLE different earlier rules across
    ' different branches may report them in signature order here
    ' rather than earlier-rule-index order: the same complete set of
    ' warnings reaches mLintWarnings either way, just not necessarily
    ' in the same sequence, and only the single first message actually
    ' surfaces in the raised error text.
    Dim newSigs As Collection
    Set newSigs = ExpandedSignatures(items)
    Dim e As Variant
    Dim w As String
    Dim ownerIdx As Long
    For Each e In newSigs
        If CollHasKey(mSigOwner, CStr(e)) Then
            ownerIdx = CLng(mSigOwner.Item(CStr(e)))
            If ownerIdx <> skipIdx Then
                w = "pattern '" & pattern & "' duplicates '" & mPatTexts.Item(ownerIdx) & _
                    "' (same shape: " & CStr(e) & ") - the earlier rule always wins"
                mLintWarnings.Add w
                If Len(LintRule) = 0 Then LintRule = w
            End If
        End If
    Next
End Function

' G1: all signatures a rule can present, one per alternation branch
' and optional include/omit combination - literals as themselves,
' category slots as {category}. The cartesian growth is tiny in
' practice (branches <= 4, optionals <= 2) and only runs at load.
Private Function ExpandedSignatures(items As Collection) As Collection
    Dim sigs As New Collection
    sigs.Add ""
    Dim it As Variant
    Dim t As String, sn As String, ct As String, ow As String
    Dim pieces As Collection
    Dim grown As Collection
    Dim s As Variant, pc As Variant
    Dim alts() As String
    Dim ai As Long
    Dim hasDefault As Boolean, defaultVal As String
    For Each it In items
        t = it
        Set pieces = New Collection
        If IsSlotTok(t, sn, ct, hasDefault, defaultVal) Then
            If IsAltCat(ct) Then
                alts = Split(ct, "|")
                For ai = LBound(alts) To UBound(alts)
                    ' G1.1: a stem/suffix branch is TWO shapes.
                    For Each pc In SurfaceForms(VLA_Identity.Fold(alts(ai)))
                        pieces.Add CStr(pc)
                    Next
                Next
            Else
                pieces.Add "{" & ct & "}"
            End If
            ' G7: a default makes the slot omissible - the same
            ' present/absent duality IsOptTok gets below, generalized
            ' from literals to slots.
            If hasDefault Then pieces.Add ""
        ElseIf IsOptTok(t, ow) Then
            pieces.Add ""
            For Each pc In BareSurfaces(ow)
                pieces.Add CStr(pc)
            Next
        ElseIf InStr(t, "|") > 0 Or InStr(t, "/") > 0 Then
            ' G10: shape-identical to the braced spelling, so the
            ' audit sees bare and braced twins as the duplicates
            ' they are.
            For Each pc In BareSurfaces(t)
                pieces.Add CStr(pc)
            Next
        Else
            pieces.Add t
        End If
        Set grown = New Collection
        For Each s In sigs
            For Each pc In pieces
                If Len(CStr(pc)) = 0 Then
                    grown.Add CStr(s)
                ElseIf Len(CStr(s)) = 0 Then
                    grown.Add CStr(pc)
                Else
                    grown.Add CStr(s) & "|" & CStr(pc)
                End If
            Next
        Next
        Set sigs = grown
    Next
    Set ExpandedSignatures = sigs
End Function

Private Function JoinSigs(sigs As Collection) As String
    Dim e As Variant
    Dim sb As String, sbU As Long
    For Each e In sigs
        If sbU > 0 Then SbAdd sb, sbU, vbLf
        SbAdd sb, sbU, CStr(e)
    Next
    JoinSigs = SbText(sb, sbU)
End Function

' F.4 (shape 1): one representative concrete token per slot category,
' used to turn an ExpandedSignatures shape back into a real sentence
' the actual matcher can be probed with. Chosen against the real
' validators, not guessed: a quoted string satisfies MatchRefToken
' unconditionally for every reference category (IsStrTok short-
' circuits RefShapeOk's own per-category shape check), so ONE
' placeholder covers text/range/cell/column/sheet/color and their
' -list forms; "5" bottoms out ParseExpr's recursive descent; "5 is
' empty" is ParseCondSimple's one nullary comparator, the cheapest
' valid :cond; name/var just need a colon-free word.
Private Function CategoryPlaceholderValue(ByVal cat As String) As String
    Select Case cat
        Case "name", "var"
            CategoryPlaceholderValue = "x"
        Case "expr"
            CategoryPlaceholderValue = "5"
        Case "cond"
            CategoryPlaceholderValue = "5 is empty"
        Case "role", "relation"
            ' G-PROLOG: one bare word, never quoted - quotes mark a
            ' constant in this grammar; a role is a variable and a
            ' relation is a predicate name. "x" is neither a grammar
            ' word nor vla-prefixed, so it passes both slots' checks.
            CategoryPlaceholderValue = "x"
        Case "conditions"
            ' G-PROLOG: the cheapest phrase this sub-grammar accepts is
            ' one set condition, "the x is y" - one shape, no comma, no
            ' Table. It has to satisfy the SEMANTIC checks too, not just
            ' the syntax: a set binds its own role, so no role is left
            ' unbound, and neither word is one of the grammar's own.
            CategoryPlaceholderValue = "the x is y"
        Case "clause"
            ' G-PROLOG slice 2: the cheapest clause is a set fact - one
            ' quoted value, "is", one set name - with no conditions to
            ' satisfy and no role left unbound.
            CategoryPlaceholderValue = """x"" is y"
        Case "question"
            ' ...and the cheapest question asks whether that fact holds.
            CategoryPlaceholderValue = "whether ""x"" is y"
        Case Else
            CategoryPlaceholderValue = """x"""
    End Select
End Function

' G-PARAPHRASE: the token of a reference category's own shape that needs
' no quotes - what RefShapeOk asks of a bare word - or "" where the
' category has none. A quoted name passes every reference slot alike
' (MatchRefToken), so the placeholder above cannot tell a rule that reads
' a range from its twin that reads a cell: "put 5 into ""x""." is the
' cell rule's, and the range rule's own sentence is "put 5 into a1:b2.",
' which the cell rule refuses. A sheet's is a word no other category
' takes: four letters, so no column, and no digit, so no cell.
Private Function CategoryBareValue(ByVal cat As String) As String
    Select Case cat
        Case "cell": CategoryBareValue = "a1"
        Case "range": CategoryBareValue = "a1:b2"
        Case "column": CategoryBareValue = "x"
        Case "sheet": CategoryBareValue = "xxxx"
        Case "color": CategoryBareValue = "red"
    End Select
End Function

' F.4 (shape 1): rebuild one concrete sentence from one
' ExpandedSignatures shape - literal pieces travel through as-is (an
' alternation/optional branch is already a real surface word, never a
' placeholder), a bare "{category}" piece becomes that category's
' representative token, and an omitted optional (the empty piece)
' contributes nothing. The trailing period is TryPhrase's own hard
' requirement (it will not set mLastRuleIdx without one - confirmed by
' reading the real matcher, not assumed).
' G-PARAPHRASE: with bare, a reference slot whose category has a bare
' token of its own shape takes that token (CategoryBareValue), and every
' other piece is as it was - the second sentence AuditCrossRuleShadow asks.
Private Function SignatureToSentence(ByVal sig As String, Optional ByVal bare As Boolean = False) As String
    Dim pieces() As String
    pieces = Split(sig, "|")
    Dim i As Long
    Dim piece As String
    Dim cat As String, filler As String
    Dim sb As String, sbU As Long
    For i = LBound(pieces) To UBound(pieces)
        piece = pieces(i)
        If Len(piece) = 0 Then
            ' an omitted optional - nothing to add
        ElseIf Left$(piece, 1) = "{" And Right$(piece, 1) = "}" Then
            cat = Mid$(piece, 2, Len(piece) - 2)
            filler = ""
            If bare Then filler = CategoryBareValue(cat)
            If Len(filler) = 0 Then filler = CategoryPlaceholderValue(cat)
            If sbU > 0 Then SbAdd sb, sbU, " "
            SbAdd sb, sbU, filler
        Else
            If sbU > 0 Then SbAdd sb, sbU, " "
            SbAdd sb, sbU, piece
        End If
    Next
    SignatureToSentence = SbText(sb, sbU) & "."
End Function

' F.4 (shape 1) performance: which rules could dispatch even TRY
' before this one, for this exact shape - the real basis for whether a
' probe can possibly find a shadow, not a heuristic. Mirrors
' BuildDispatchIndex's own walk (a leading optional contributes its
' own surface as a key without stopping - "the NEXT item can also
' begin the rule" - and a bare, non-alternation slot leading the
' pattern is "universal", always a candidate) but reads it off the
' already-expanded SIGNATURE string instead of raw pattern items:
' ExpandedSignatures already turned "included"/"omitted" into separate
' concrete strings, so an empty leading piece IS the omitted case, and
' skipping forward to the next piece reproduces the real dispatcher
' exactly. Literal pieces already arrive Fold-ed (AddPhraseRule folds
' every pattern word at registration; SurfaceForms folds every
' alternation branch) - no re-folding needed here.
'
' A universal (bare-slot-leading) signature still gets a real key,
' not an empty one: the SYNTHESIZED sentence for that shape has a
' concrete first word too (the category's own CategoryPlaceholderValue
' - "5" for :expr, "x" for :name/:var), and real dispatch for THAT
' SPECIFIC sentence would also try whatever bucket that word maps to,
' not only the universal list. Skipping this would be a genuine (if
' narrow) false-negative risk: an earlier LITERAL rule whose own first
' word happened to equal a placeholder like "x" would be a real
' candidate the caller's anyUniversalSeen check alone could not see.
' Harmless for the six quoted-string categories (text/range/cell/
' column/sheet/color, +"-list"): a quoted VALUE token can never equal
' a bucket key, which is always drawn from bare pattern literals - so
' this key simply never collides there, exactly as it should.
Private Function SignatureLeadKey(ByVal sig As String, ByRef isUniversal As Boolean) As String
    Dim pieces() As String
    pieces = Split(sig, "|")
    Dim i As Long
    isUniversal = True
    For i = LBound(pieces) To UBound(pieces)
        If Len(pieces(i)) > 0 Then
            If Left$(pieces(i), 1) = "{" And Right$(pieces(i), 1) = "}" Then
                isUniversal = True
                SignatureLeadKey = CategoryPlaceholderValue(Mid$(pieces(i), 2, Len(pieces(i)) - 2))
            Else
                SignatureLeadKey = pieces(i)
                isUniversal = False
            End If
            Exit Function
        End If
    Next
    ' every piece omitted (a pattern of nothing but optionals) - the
    ' only honest answer is "could match anything," same as universal.
End Function

' F.4 (shape 1) performance: fold one rule's own signatures into the
' running "what could an EARLIER rule look like" state AuditCrossRuleShadow
' walks in ascending index order - once a key (or universal) is seen,
' every LATER rule sharing it must be probed for real; nothing yet
' seen means no earlier rule could have claimed the shape.
Private Sub RecordDispatchKeys(sigs As Collection, seenKeys As Collection, ByRef anyUniversalSeen As Boolean)
    Dim s As Variant
    Dim k As String, u As Boolean
    For Each s In sigs
        k = SignatureLeadKey(CStr(s), u)
        If u Then
            anyUniversalSeen = True
        ElseIf Not CollHasKey(seenKeys, k) Then
            seenKeys.Add True, k
        End If
    Next
End Sub

' F.4 (shape 1): does an EARLIER-registered rule's slot swallow a
' LATER rule's own literal continuation, for every shape (branch/
' optional combination) it can present? Automates EnglishTryRule's
' (G5) own one-at-a-time verdict ("an EARLIER rule matched - ... - the
' candidate never fired") for the whole corpus: synthesize a real
' sentence per signature, dispatch it through the actual matcher, and
' read mLastRuleIdx - the same field AS.1's firing counts and G5's
' verdict already trust as the real answer, not a re-implementation of
' matching semantics that could drift from it.
'
' AUDIT-TIME ONLY, deliberately not hooked into every registration:
' an early version hooked this into AddPhraseRule itself, so every
' rule paid for a dispatch probe proportional to however much of the
' corpus was already loaded - O(N) per rule, O(N^2) per full corpus
' load, paid again on every test function's own EnglishAddPhrase/
' EnglishLoadVocabulary call across the whole suite (most of which
' never audit anything). Measured live: VlaSelfTest went from ~9s to
' ~37s. F.4 was always framed as something "a human can still
' audition by hand," not a load-time gate (unlike shape 2, cheap
' enough to run everywhere) - so this now runs exactly once per
' EnglishAuditText/EnglishAuditPhrasebook call, over the FINISHED
' corpus, not once per rule as it registers.
'
' G-PARAPHRASE: a shape is asked twice before it is reported. The first
' sentence says each reference in quotes (CategoryPlaceholderValue), and a
' quoted name passes every reference slot alike, so it goes to the
' earliest rule with those words, whatever that rule's slot reads. Where
' another rule takes it, the second sentence says each reference as a bare
' token of its own shape (CategoryBareValue: a1, a1:b2, x, xxxx, red),
' which a slot of another category may refuse, and the shape is reported
' only when that sentence does not reach this rule either. So a rule that
' reads a range is alive after its twin that reads a cell ("put 5 into
' a1:b2." is its own), and the same two the other way round are reported,
' a range's slot taking every cell. What stays true of the first sentence
' and is not reported: a quoted name goes to the earlier rule.
Private Sub AuditCrossRuleShadow()
    Dim savedD As Collection, savedA As Collection
    Set savedD = mDeclared
    Set savedA = mAssigned
    Set mDeclared = New Collection
    Set mAssigned = New Collection
    Dim savedSusp As Boolean
    savedSusp = mUsageSuspended
    mUsageSuspended = True
    ' A synthesized sentence is not a real translation, so
    ' mCallNames/mCallArgs/mCallTexts/mCallLines are set aside (set to
    ' Nothing, which RecordCall's own guard - "vocab tests outside a
    ' translation" - already treats as a safe no-op) for the duration:
    ' an arbitrary synthesized sentence is far more likely than
    ' authored test prose to fall through to the bare-call-to-an-
    ' undefined-action path, and letting that pollute the real
    ' corpus's call-vs-definition check would be a new bug in service
    ' of catching an old one.
    Dim savedCN As Collection, savedCA As Collection, savedCT As Collection, savedCL As Collection
    Dim savedRR As Collection, savedRA As Collection, savedRB As Collection
    Dim savedRT As Collection, savedRL As Collection, savedRF As Collection
    Dim savedQR As Collection, savedQA As Collection, savedQL As Collection
    Set savedRR = mRuleCellRels
    Set savedRA = mRuleCellAddrs
    Set savedRB = mRuleCellBodies
    Set savedRT = mRuleCellTables
    Set savedRL = mRuleCellLines
    Set savedRF = mRuleCellFirst
    Set savedQR = mAskRels
    Set savedQA = mAskRanges
    Set savedQL = mAskLines
    Set mRuleCellRels = Nothing
    Set mRuleCellAddrs = Nothing
    Set mRuleCellBodies = Nothing
    Set mRuleCellTables = Nothing
    Set mRuleCellLines = Nothing
    Set mRuleCellFirst = Nothing
    Set mAskRels = Nothing
    Set mAskRanges = Nothing
    Set mAskLines = Nothing
    Set savedCN = mCallNames
    Set savedCA = mCallArgs
    Set savedCT = mCallTexts
    Set savedCL = mCallLines
    Set mCallNames = Nothing
    Set mCallArgs = Nothing
    Set mCallTexts = Nothing
    Set mCallLines = Nothing

    ' F.4 (shape 1) performance: measured live at ~25-30s for a single
    ' full audit of the real ~102-rule corpus (owner's own timed
    ' VlaSelfTest runs isolated it to this one call, after the O(N^2)
    ' registration-time hook was already removed) - too slow to be
    ' worth pinning into the routine self-test even once (see
    ' TestF4RealCorpusShadow, VLA_Tests_Grammar.bas, for where that
    ' real-corpus confirmation now lives instead). seenKeys/
    ' anyUniversalSeen (RecordDispatchKeys, SignatureLeadKey) skip the
    ' expensive tokenize-and-dispatch probe whenever NO earlier rule
    ' could possibly claim this exact shape - provably correct, not a
    ' sampling shortcut, since it uses the identical ascending-index/
    ' first-key logic the real dispatcher's own BuildDispatchIndex
    ' relies on. Most of the ~102 rules have a first verb no other
    ' rule shares, so most probes are skipped outright; only the
    ' genuinely-collidable ones (like "show"/"show", "set"/"set" -
    ' the four real findings this pass turned up) pay the real cost.
    Dim idx As Long
    Dim sigv As Variant
    Dim sentence As String
    Dim toks() As String
    Dim pos As Long
    Dim seen As Collection
    Dim ruleSigs As Collection
    Dim seenKeys As New Collection
    Dim anyUniversalSeen As Boolean
    Dim leadKey As String, isUniv As Boolean
    Dim claimedBy As Long
    Dim bareSentence As String
    Dim reached As Boolean
    For idx = 1 To mPatItems.Count
        Set ruleSigs = ExpandedSignatures(mPatItems.Item(idx))
        If idx > mPreludeCount Then
            Set seen = New Collection   ' dedupe identical synthesized sentences across one rule's own branches
            For Each sigv In ruleSigs
                leadKey = SignatureLeadKey(CStr(sigv), isUniv)
                If anyUniversalSeen Or CollHasKey(seenKeys, leadKey) Then
                    sentence = SignatureToSentence(CStr(sigv))
                    If Not CollHasKey(seen, sentence) Then
                        seen.Add True, sentence
                        mLastRuleIdx = 0
                        On Error Resume Next
                        toks = CanonicalizeStructuralWords(EnTokenize(sentence))   ' LX5.1
                        pos = 1
                        mTopSentence = False   ' AXM.2: the audit asks which rule takes it, and no more
                        ParseStmt toks, pos, 0
                        On Error GoTo 0
                        If mLastRuleIdx > 0 And mLastRuleIdx <> idx Then
                            ' G-PARAPHRASE: asked once more, each
                            ' reference a bare token of its own shape,
                            ' and reported only when that sentence does
                            ' not reach this rule either (this Sub's head).
                            claimedBy = mLastRuleIdx
                            reached = False
                            bareSentence = SignatureToSentence(CStr(sigv), True)
                            If bareSentence <> sentence Then
                                mLastRuleIdx = 0
                                On Error Resume Next
                                toks = CanonicalizeStructuralWords(EnTokenize(bareSentence))   ' LX5.1
                                pos = 1
                                mTopSentence = False
                                ParseStmt toks, pos, 0
                                On Error GoTo 0
                                reached = (mLastRuleIdx = idx)
                            End If
                            If Not reached Then
                                mLintWarnings.Add "pattern '" & mPatTexts.Item(idx) & "': its own shape '" & CStr(sigv) & _
                                    "' (synthesized sentence: """ & sentence & """) is claimed by an earlier rule, '" & _
                                    mPatTexts.Item(claimedBy) & "' [from " & RuleSourceOf(claimedBy) & _
                                    "] - this rule can never fire for that shape"
                            End If
                        End If
                    End If
                End If
            Next
        End If
        RecordDispatchKeys ruleSigs, seenKeys, anyUniversalSeen
    Next

    Set mDeclared = savedD
    Set mAssigned = savedA
    mUsageSuspended = savedSusp
    Set mCallNames = savedCN
    Set mCallArgs = savedCA
    Set mCallTexts = savedCT
    Set mCallLines = savedCL
    Set mRuleCellRels = savedRR
    Set mRuleCellAddrs = savedRA
    Set mRuleCellBodies = savedRB
    Set mRuleCellTables = savedRT
    Set mRuleCellLines = savedRL
    Set mRuleCellFirst = savedRF
    Set mAskRels = savedQR
    Set mAskRanges = savedQA
    Set mAskLines = savedQL
End Sub

' =====================================================================
'  English tokenizer
'  Tokens: lowercased words (incl. numbers), "." "," ":", and string
'  literals tagged with a leading quote char (same trick as VLA.bas).
'  Noise words are dropped; ! and ? count as full stops; number words
'  zero..twelve become digits.
' =====================================================================

Private Function EnTokenize(ByVal text As String) As String()
    ' B5: curly double quotes (Word's autocorrect) are silently
    ' accepted as straight quotes - defense in depth below the
    ' importer's own cleanup, so pasted text behaves too.
    text = Replace(text, ChrW$(8220), """")
    text = Replace(text, ChrW$(8221), """")
    Dim outc As New Collection
    Dim outLn As New Collection
    Dim lineNo As Long
    lineNo = 1
    Dim i As Long, n As Long
    Dim c As String, w As String
    Dim nlRun As Long                ' consecutive line breaks seen;
                                     ' starts at 1 so char 1 counts as
                                     ' a line start (L0 uses this)
    Dim qEnd As Long, refEnd As Long, rc As String   ' 'Sheet Name'! scan
    nlRun = 1
    n = Len(text)
    i = 1
    Do While i <= n
        c = Mid$(text, i, 1)
        If c = vbLf Then
            nlRun = nlRun + 1
            lineNo = lineNo + 1
            ' A blank line (two breaks with only whitespace between)
            ' becomes one paragraph marker: "close any open blocks".
            If nlRun = 2 And outc.Count > 0 Then
                If outc.Item(outc.Count) <> PARA_TOK Then
                    outc.Add PARA_TOK
                    outLn.Add lineNo
                End If
            End If
            i = i + 1
        ElseIf c = vbCr Or c = " " Or c = vbTab Then
            i = i + 1
        ElseIf c = "#" Then          ' comment to end of line
            Do While i <= n
                c = Mid$(text, i, 1)
                If c = vbCr Or c = vbLf Then Exit Do
                i = i + 1
            Loop
            nlRun = 0                ' a comment line counts as content
        ElseIf c = """" Then
            nlRun = 0
            i = i + 1
            w = ""
            Do While i <= n
                c = Mid$(text, i, 1)
                If c = """" Then
                    ' B7: VBA's own doubling escape - "" inside a
                    ' literal reads as one quote, so SOP text can
                    ' quote terms: "He said ""hi""".
                    If Mid$(text, i + 1, 1) = """" Then
                        w = w & """"
                        i = i + 2
                    Else
                        i = i + 1
                        Exit Do
                    End If
                Else
                    w = w & c
                    i = i + 1
                End If
            Loop
            outc.Add Chr$(34) & w
            outLn.Add lineNo
        ElseIf c = "." Or c = "!" Then
            nlRun = 0
            outc.Add "."
            outLn.Add lineNo
            i = i + 1
        ElseIf c = "?" Then
            ' AXM.2: a question mark ends a question and is a token of its
            ' own, where it was a period; the act seam reads it.
            nlRun = 0
            outc.Add "?"
            outLn.Add lineNo
            i = i + 1
        ElseIf c = "," Then
            nlRun = 0
            outc.Add ","
            outLn.Add lineNo
            i = i + 1
        ElseIf c = "%" Then
            ' B6.3, owner decision: % is a real token - a postfix
            ' operator handled at the primary level (15% reads as
            ' 15 divided by 100, exactly as Excel reads it).
            nlRun = 0
            outc.Add "%"
            outLn.Add lineNo
            i = i + 1
        ElseIf c = ":" Then
            nlRun = 0
            outc.Add ":"
            outLn.Add lineNo
            i = i + 1
        ElseIf c = "(" And nlRun >= 1 Then
            ' L0.2 (this pass): a row that BEGINS with an opening
            ' parenthesis is a raw VLA form - the middle layer as a
            ' first-class citizen of the sheet. Captured as ONE token
            ' (recognizable ever after by its "(" first character),
            ' balanced across as many rows as it takes - L0's own
            ' comment (preserved in spirit below) already named this as
            ' unblocked: the one-row rule existed only because the OLD
            ' progressive-prefix Check could show false-red interior
            ' rows of a still-incomplete form, and V1 replaced that with
            ' a translate-once Check, which has no such interior state
            ' to be wrong about - a row is marked only after the WHOLE
            ' program has already translated. Balancing honors VLA's
            ' own strings (backslash escapes) and its ; comments, so a
            ' ')' inside either never miscounts. Parentheses are the
            ' terminator - no period wanted, though a trailing period or
            ' ; comment on the row is politely consumed. A '(' anywhere
            ' ELSE stays a stray character (see the hint below).
            '
            ' Narrow, deliberate exception: a double-quoted STRING that
            ' itself breaks across a row boundary still ends the row (the
            ' inner string-scanning loop below is unchanged) - spanning
            ' rows mid-string is a much rarer, odder thing to author than
            ' spanning rows between forms, and out of scope for this
            ' pass; a split string still surfaces as a normal unclosed-
            ' form/stray-token refusal rather than silently misreading.
            Dim vDepth As Long, vStart As Long, vForm As String
            vStart = lineNo
            vDepth = 0
            vForm = ""
            Do While i <= n
                c = Mid$(text, i, 1)
                If c = vbLf Then
                    ' Still open (vDepth is >0 by the time any newline
                    ' is reached - the branch's very first character
                    ' always bumps it from 0 to 1 before this check is
                    ' ever revisited). Swallow the break and keep
                    ' reading; lineNo must still advance so every token
                    ' after this one keeps reporting its true row.
                    vForm = vForm & vbLf
                    lineNo = lineNo + 1
                    i = i + 1
                ElseIf c = vbCr Then
                    i = i + 1   ' matches the outer loop's own bare-vbCr handling
                ElseIf c = """" Then
                    vForm = vForm & c
                    i = i + 1
                    Do While i <= n
                        c = Mid$(text, i, 1)
                        If c = vbCr Or c = vbLf Then Exit Do
                        If c = "\" Then
                            vForm = vForm & c & Mid$(text, i + 1, 1)
                            i = i + 2
                        Else
                            vForm = vForm & c
                            i = i + 1
                            If c = """" Then Exit Do
                        End If
                    Loop
                ElseIf c = ";" Then
                    Do While i <= n
                        c = Mid$(text, i, 1)
                        If c = vbCr Or c = vbLf Then Exit Do
                        vForm = vForm & c
                        i = i + 1
                    Loop
                ElseIf c = "(" Then
                    vDepth = vDepth + 1
                    vForm = vForm & c
                    i = i + 1
                ElseIf c = ")" Then
                    vDepth = vDepth - 1
                    vForm = vForm & c
                    i = i + 1
                    If vDepth = 0 Then Exit Do
                Else
                    vForm = vForm & c
                    i = i + 1
                End If
            Loop
            If vDepth <> 0 Then
                ' L0.2: reachable now only by running out of PROGRAM
                ' text entirely with a form still open (the row-bounded
                ' version of this message is retired - a form may
                ' legitimately span rows now), so this names the real
                ' remaining cause plainly instead of the old, now-wrong
                ' "close it on this row" advice.
                mErrLine = vStart
                VLA_Messages.RaiseMsg "english-form-never-closes", "depth", vDepth, "loc", LineSuf(vStart)
            End If
            outc.Add vForm
            outLn.Add vStart
            nlRun = 0
            ' politely consume a trailing period and/or ; comment
            Do While i <= n And (Mid$(text, i, 1) = " " Or Mid$(text, i, 1) = vbTab)
                i = i + 1
            Loop
            If Mid$(text, i, 1) = "." Then i = i + 1
            Do While i <= n And (Mid$(text, i, 1) = " " Or Mid$(text, i, 1) = vbTab)
                i = i + 1
            Loop
            If Mid$(text, i, 1) = ";" Then
                Do While i <= n
                    c = Mid$(text, i, 1)
                    If c = vbCr Or c = vbLf Then Exit Do
                    i = i + 1
                Loop
            End If
        ElseIf IsWordChar(c) Then
            nlRun = 0
            w = ""
            Do While i <= n
                c = Mid$(text, i, 1)
                If IsWordChar(c) Then
                    w = w & c
                    i = i + 1
                ElseIf c = ":" And IsWordChar(Mid$(text, i + 1, 1)) Then
                    ' A colon glued between word characters is a range
                    ' colon (A1:B10), not a block colon (which is
                    ' always followed by whitespace or end of line).
                    w = w & ":"
                    i = i + 1
                ElseIf c = "!" And IsWordChar(Mid$(text, i + 1, 1)) Then
                    ' B5.2, owner decision: a bang glued between word
                    ' characters is Excel's sheet qualifier (Data!B2),
                    ' not a full stop - a full stop is never glued to
                    ' the next word. Free-standing "!" still ends a
                    ' sentence, so "Show total!" keeps working; only
                    ' the formula-habit reference binds. Chains with
                    ' the range colon: Data!A1:B10 is one token.
                    w = w & "!"
                    i = i + 1
                ElseIf c = "." And Len(w) > 0 Then
                    ' A period glued between digits is a decimal point
                    ' (3.14159), not a full stop (which is never
                    ' digit-flanked on both sides).
                    If Right$(w, 1) Like "[0-9]" And Mid$(text, i + 1, 1) Like "[0-9]" Then
                        w = w & "."
                        i = i + 1
                    Else
                        Exit Do
                    End If
                ElseIf c = "," And Len(w) > 0 Then
                    ' A comma is a thousands separator only in the
                    ' strict shape digit,DDD(non-digit) - then it is
                    ' swallowed, so 1,000,000 reads as 1000000.
                    ' Anything looser (a clause comma, or a typo like
                    ' 1,00) stays a comma token and fails loudly
                    ' rather than silently changing a magnitude.
                    If Right$(w, 1) Like "[0-9]" _
                       And Mid$(text, i + 1, 1) Like "[0-9]" _
                       And Mid$(text, i + 2, 1) Like "[0-9]" _
                       And Mid$(text, i + 3, 1) Like "[0-9]" _
                       And Not Mid$(text, i + 4, 1) Like "[0-9]" Then
                        i = i + 1              ' swallow the separator
                    Else
                        Exit Do
                    End If
                Else
                    Exit Do
                End If
            Loop
            w = VLA_Identity.Fold(w)
            If Not IsDroppedWord(w) Then
                outc.Add NumberWord(w)
                outLn.Add lineNo
            End If
        ElseIf c = "'" Then
            ' B5.3, owner decision: Excel's own spaced-sheet syntax
            ' works bare - 'Q1 Data'!A1 - the single quotes already
            ' delimit the name, so double-quoting it again was belt
            ' over suspenders. Complete-or-refuse: the quote must
            ' close on this line AND be followed by !reference, or
            ' the apostrophe is refused exactly as before (so
            ' contractions still fail loudly; since LE.12 an
            ' apostrophe inside a word with a hint of its own, see
            ' RefuseApostropheInWord).
            qEnd = i + 1
            Do While qEnd <= n
                rc = Mid$(text, qEnd, 1)
                If rc = "'" Then Exit Do
                If rc = vbCr Or rc = vbLf Then
                    qEnd = 0
                    Exit Do
                End If
                qEnd = qEnd + 1
            Loop
            If qEnd > n Then qEnd = 0
            If qEnd > 0 Then
                If Mid$(text, qEnd + 1, 1) = "!" And IsWordChar(Mid$(text, qEnd + 2, 1)) Then
                    refEnd = qEnd + 2
                    Do While refEnd <= n
                        rc = Mid$(text, refEnd, 1)
                        If IsWordChar(rc) Then
                            refEnd = refEnd + 1
                        ElseIf rc = ":" And IsWordChar(Mid$(text, refEnd + 1, 1)) Then
                            refEnd = refEnd + 1   ' range colon chains
                        Else
                            Exit Do
                        End If
                    Loop
                    ' String-tagged, case preserved: flows through
                    ' every :text slot and ReadTextRef unchanged,
                    ' and emits as Range("'Q1 Data'!A1") verbatim.
                    outc.Add Chr$(34) & Mid$(text, i, refEnd - i)
                    outLn.Add lineNo
                    nlRun = 0
                    i = refEnd
                Else
                    qEnd = 0
                End If
            End If
            If qEnd = 0 Then
                mErrLine = lineNo
                RefuseApostropheInWord text, i, lineNo
                VLA_Messages.RaiseMsg "english-unknown-character", "char", c, "hint", StrayCharHint(c), "loc", LineSuf(lineNo)
            End If
        Else
            ' B5: an unrecognized character is refused with words,
            ' never skipped. Silent skipping ran "Set price to $5."
            ' as 5 and turned "5 + 3" into the baffling "5 3" - the
            ' dangerous branch. Formula habits get the word to use
            ' instead; the message names the character and its line.
            mErrLine = lineNo
            RefuseApostropheInWord text, i, lineNo
            VLA_Messages.RaiseMsg "english-unknown-character", "char", c, "hint", StrayCharHint(c), "loc", LineSuf(lineNo)
        End If
    Loop
    ' P-TOK: materialize once into arrays for O(1) positional access -
    ' the scan above is untouched, still building via cheap sequential
    ' Collection.Add calls; only the destination changes. ReDim to
    ' size 0 (not left undimmed) even for an empty sentence, so
    ' TokAt/TokLine's own UBound checks never hit an unallocated-array
    ' error on a zero-token input.
    ' MUST be For Each, not "For k = 1 To .Count: x = .Item(k)" - a
    ' Collection's own Item(k) is itself an O(k) positional walk, so an
    ' indexed copy loop is O(n^2), the exact cost this item exists to
    ' remove (caught live on the compile side: it relocated parse's own
    ' slowdown into Tokenize instead of eliminating it). For Each uses
    ' the Collection's real enumerator - true O(n) for the whole copy.
    Dim toksArr() As String
    If outc.Count = 0 Then
        ' TER-7: (1 To 0) is not "size 0" - VBA refuses it with error 9,
        ' "Subscript out of range", which is exactly what an empty,
        ' whitespace-only or comments-only program hit before a single
        ' sentence was read. (0 To 0) is the empty token list every reader
        ' here already expects: tokens live at 1..UBound, and UBound is 0.
        ReDim toksArr(0 To 0)
        ReDim mTokLines(0 To 0)
    Else
        ReDim toksArr(1 To outc.Count)
        ReDim mTokLines(1 To outLn.Count)
    End If
    Dim k As Long, v As Variant
    k = 0
    For Each v In outc
        k = k + 1
        toksArr(k) = v
    Next v
    k = 0
    For Each v In outLn
        k = k + 1
        mTokLines(k) = v
    Next v
    EnTokenize = toksArr
End Function

' PORT.6: EnTokenize's reading of a text, one token per line as
' "<line><TAB><token>", for the token golden (scripts/tokenize_golden.txt,
' written by VlaWriteTokenGolden in VLA_Tests.bas) that holds the core's
' tokenizer to this one. A token is written as it stands - a text with its
' leading quote mark, the paragraph marker as |, a raw VLA row whole - with
' a backslash, a line feed, a carriage return and a tab escaped as \\, \n,
' \r and \t, so that a report line is one token. Keyword aliases are a
' loaded phrasebook's (CanonicalizeStructuralWords), not the tokenizer's,
' so none is applied. A refusal raises as it does for a program.
Public Function EnglishTokenReport(ByVal text As String) As String
    VLA_Provenance.VlaClosedToCells "EnglishTokenReport"
    EnsureInit
    Dim toks() As String
    toks = EnTokenize(text)
    Dim r As String, i As Long, t As String
    For i = 1 To UBound(toks)
        t = toks(i)
        t = Replace(t, "\", "\\")
        t = Replace(t, vbLf, "\n")
        t = Replace(t, vbCr, "\r")
        t = Replace(t, vbTab, "\t")
        r = r & TokLine(i) & vbTab & t & vbCrLf
    Next i
    EnglishTokenReport = r
End Function

Private Function IsWordChar(ByVal c As String) As Boolean
    IsWordChar = (c Like "[A-Za-z0-9_-]")
End Function

' LE.12 (found at slice 2): the word an apostrophe stands inside, as it was
' written, or the empty text where the character at i is no apostrophe or
' stands inside no word. It stands inside one where the character directly
' before it is a letter or a digit ("Don't", "Bob's", "Smiths'"): the
' word's characters before it, the apostrophe, straight or curled, and the
' letters after it. A quote that opens a text and Excel's spaced sheet name
' begin after no letter. Each step asks Mid$ for a place inside the text,
' VBA working out both sides of an And.
Private Function ApostropheWord(ByRef text As String, ByVal i As Long) As String
    Dim c As String
    c = Mid$(text, i, 1)
    If c <> "'" And c <> ChrW$(8217) Then Exit Function
    If i < 2 Then Exit Function
    If Not (Mid$(text, i - 1, 1) Like "[A-Za-z0-9]") Then Exit Function
    Dim first As Long
    first = i
    Do While first > 1
        If Not IsWordChar(Mid$(text, first - 1, 1)) Then Exit Do
        first = first - 1
    Loop
    Dim past As Long
    past = i + 1
    Do While past <= Len(text)
        If Not (Mid$(text, past, 1) Like "[A-Za-z]") Then Exit Do
        past = past + 1
    Loop
    ApostropheWord = Mid$(text, first, past - first)
End Function

' LE.12 (found at slice 2): an apostrophe inside a word is refused with a
' hint of its own, the word named as it was written; any other character
' is the caller's to refuse, as before. It was told of a spaced sheet's
' name and of names without apostrophes, which is no lesson for "Don't".
' The refusal is the one it was, english-unknown-character, so a proof
' and a golden that name it stand; its hint is VLA_English's, asked for
' by name, the word put at its {word}.
Private Sub RefuseApostropheInWord(ByRef text As String, ByVal i As Long, ByVal lineNo As Long)
    Dim w As String
    w = ApostropheWord(text, i)
    If Len(w) = 0 Then Exit Sub
    Dim hint As String
    hint = Replace(VLA_English.StrayCharHint("apostrophe-in-word"), "{word}", w)
    VLA_Messages.RaiseMsg "english-unknown-character", "char", Mid$(text, i, 1), "hint", hint, "loc", LineSuf(lineNo)
End Sub

' ---------------------------------------------------------------------
'  Token access helpers (all total: safe past end of stream)
' ---------------------------------------------------------------------

' G12: "Use library "helpers.vla"." - the English entry point for
' the reader's (include ...). Surfaces: use|import library|code
' [at|from] "name". The wording adjudication (owner deferred):
' "code" joins "library" so the sentence says it grabs CODE, not
' books; "VLA" was dropped as jargon - "Import code from ..." says
' the same thing in words a non-programmer owns. The name MUST be
' quoted, and the refusal teaches why: file names contain periods,
' and a period ends a sentence - the same rule as spaced sheet
' names. Sentences collect into BOTTOM-matter wherever they appear
' (an import applies to the whole program); repeats of one file
' splice once (case-insensitive, first-mention order), because a
' double splice would define every library procedure twice and die
' at VBA's duplicate-definition compile step.
Private Sub ParseUseLibrary(toks() As String, ByRef pos As Long)
    pos = pos + 2                          ' use|import library|code
    If WordAt(toks, pos) = "at" Or WordAt(toks, pos) = "from" Then pos = pos + 1
    Dim ftok As String
    ftok = TokAt(toks, pos)
    If Not IsStrTok(ftok) Then
        VLA_Messages.RaiseMsg "english-library-name-not-quoted", "context", SentenceContext(toks, pos), "loc", LineTag(pos)
    End If
    pos = pos + 1
    Dim fname As String
    fname = Mid$(ftok, 2)
    ExpectTok toks, pos, ".", "'.' after the library name"
    Dim k As String
    k = VLA_Identity.Fold(fname)
    On Error Resume Next
    mIncludeSeen.Add k, k
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Sub                           ' seen before - splice once
    End If
    On Error GoTo 0
    mIncludeLines = mIncludeLines & "(include """ & fname & """)" & vbCrLf
End Sub

Public Function TokAt(toks() As String, ByVal p As Long) As String
    If p < 1 Or p > UBound(toks) Then Exit Function
    TokAt = toks(p)
End Function

Private Function IsStrTok(ByVal t As String) As Boolean
    IsStrTok = (Left$(t, 1) = Chr$(34))
End Function

Private Function IsNumTok(ByVal t As String) As Boolean
    If Len(t) = 0 Then Exit Function
    If IsStrTok(t) Then Exit Function
    IsNumTok = IsNumeric(t)
End Function

Public Function IsWordTok(ByVal t As String) As Boolean
    If Len(t) = 0 Then Exit Function
    IsWordTok = (Left$(t, 1) Like "[a-z]")
End Function

' Returns the word at p, or "" if the token there isn't a usable word.
Private Function WordAt(toks() As String, ByVal p As Long) As String
    Dim t As String
    t = TokAt(toks, p)
    If Not IsWordTok(t) Then Exit Function
    If t = "done" Or t = "otherwise" Then Exit Function
    WordAt = t
End Function

Private Function PeekWord(toks() As String, ByVal p As Long) As String
    Dim t As String
    t = TokAt(toks, p)
    If IsWordTok(t) Then PeekWord = t
End Function

' Match a space-separated word sequence; advances pos only on success.
Private Function MatchWords(toks() As String, ByRef pos As Long, ByVal phrase As String) As Boolean
    Dim parts() As String
    Dim i As Long
    parts = Split(phrase, " ")
    For i = LBound(parts) To UBound(parts)
        If TokAt(toks, pos + i) <> parts(i) Then Exit Function
    Next
    pos = pos + (UBound(parts) - LBound(parts) + 1)
    MatchWords = True
End Function

Private Function SentenceContext(toks() As String, ByVal pos As Long) As String
    Dim r As String, i As Long, t As String
    For i = pos To pos + 11
        t = TokAt(toks, i)
        If Len(t) = 0 Then Exit For
        If t = PARA_TOK Then Exit For
        If IsStrTok(t) Then t = """" & Mid$(t, 2) & """"
        ' Punctuation attaches to the preceding word, as written.
        If Len(r) > 0 And t <> "." And t <> "," And t <> ":" And t <> "?" Then r = r & " "
        r = r & t
        If t = "." Or t = "?" Then Exit For
    Next
    SentenceContext = r
End Function

Private Function ExpectWord(toks() As String, ByRef pos As Long, ByVal what As String) As String
    Dim w As String
    w = WordAt(toks, pos)
    If Len(w) = 0 Then VLA_Messages.RaiseMsg "english-expected-near", "what", what, "context", SentenceContext(toks, pos), "loc", LineTag(pos)
    If InStr(w, ":") > 0 Then VLA_Messages.RaiseMsg "english-name-has-colon", "word", w, "context", SentenceContext(toks, pos), "loc", LineTag(pos)
    pos = pos + 1
    ExpectWord = w
End Function

' The source line of the token at pos (EOF errors report the last
' line; 0 = no token info).
Private Function TokLine(ByVal pos As Long) As Long
    On Error GoTo notReady   ' mTokLines never allocated - no
                             ' EnTokenize has run yet (mirrors the old
                             ' "Is Nothing" guard for a Collection)
    Dim hi As Long
    hi = UBound(mTokLines)
    If pos >= 1 And pos <= hi Then
        TokLine = mTokLines(pos)
    ElseIf pos > hi And hi > 0 Then
        TokLine = mTokLines(hi)
    End If
    Exit Function
notReady:
End Function

' Formats " (line N)" for error messages, recording N as the last
' error line. Only ever evaluated on failure paths.
Private Function LineTag(ByVal pos As Long) As String
    mErrLine = TokLine(pos)
    LineTag = LineSuf(mErrLine)
End Function

Private Function LineSuf(ByVal n As Long) As String
    If n > 0 Then LineSuf = " (line " & n & ")"
End Function

' The line of the most recent translation error (0 = unknown).
Public Function EnglishLastErrorLine() As Long
    VLA_Provenance.VlaClosedToCells "EnglishLastErrorLine"
    EnglishLastErrorLine = mErrLine
End Function

' LE.12 (found at slice 2): where the statement the most recent translation
' refused as no sentence began (mUnreadAt), counted from 1, or 0. A Sub: it
' reads what a translation left, and no formula in a cell can call a Sub
' (SEC.35).
Public Sub EnglishUnreadPlace(ByRef place As Long)
    place = mUnreadAt
End Sub

' IN.7 (button-click half): the parallel pair naming every
' 'When "<caption>" is clicked:' handler the LAST EnglishToVla call
' declared - VLA_IDE.bas's InterpretProgram reads these right after
' translating (the same moment it already checks
' VLA_Interpreter.VlaHasProc("on:sheet-change")) to register each one
' with VLA_Events, caption bound to its internal proc name.
Public Function EnglishClickHandlerNames() As Collection
    VLA_Provenance.VlaClosedToCells "EnglishClickHandlerNames"
    Set EnglishClickHandlerNames = mClickNames
End Function

Public Function EnglishClickHandlerProcs() As Collection
    VLA_Provenance.VlaClosedToCells "EnglishClickHandlerProcs"
    Set EnglishClickHandlerProcs = mClickProcs
End Function

' A4: the construct that claimed the last top-level sentence parsed -
' a structural case, a value/action call, or "" when a phrase rule
' (or nothing) handled it. Read by EnglishExplain and the self-test.
Public Function EnglishLastClaim() As String
    VLA_Provenance.VlaClosedToCells "EnglishLastClaim"
    EnglishLastClaim = mClaim
End Function

' First claim wins within a sentence: the outermost form that commits
' to a sentence owns the headline, and inner forms (a one-line If's
' body, a branch block's sentences) cannot overwrite it. Set only at
' COMMIT points - never in a case that can still fall through to the
' phrase rules, or the fall-through would carry a false claim.
Private Sub Claim(ByVal what As String)
    If Len(mClaim) = 0 Then
        mClaim = what
        BumpUsage "form: " & what   ' S2: one per top-level sentence
                                    ' (mClaim resets per sentence, and
                                    ' first claim wins, so nested
                                    ' constructs ride their sentence)
    End If
End Sub

Private Sub ExpectWordIs(toks() As String, ByRef pos As Long, ByVal word As String)
    If TokAt(toks, pos) <> word Then VLA_Messages.RaiseMsg "english-expected-word-near", "word", word, "context", SentenceContext(toks, pos), "loc", LineTag(pos)
    pos = pos + 1
End Sub

Private Sub ExpectTok(toks() As String, ByRef pos As Long, ByVal t As String, ByVal what As String)
    If TokAt(toks, pos) <> t Then VLA_Messages.RaiseMsg "english-expected-near", "what", what, "context", SentenceContext(toks, pos), "loc", LineTag(pos)
    pos = pos + 1
End Sub

' =====================================================================
'  Statement and block parsing
' =====================================================================

' Statements until the block closes: "Done." (consumed - closes just
' this block), a paragraph marker (NOT consumed - unwinds every open
' block up the stack; the top level discards it), or end of input.
Private Function ParseBlock(toks() As String, ByRef pos As Long) As Collection
    Dim outc As New Collection
    Do
        If pos > UBound(toks) Then Exit Do                 ' EOF closes blocks
        If TokAt(toks, pos) = PARA_TOK Then Exit Do      ' leave marker for outer blocks
        If TokAt(toks, pos) = "done" Then
            pos = pos + 1
            ExpectTok toks, pos, ".", "'.' after 'Done'"
            Exit Do
        End If
        outc.Add ParseTracked(toks, pos, 2)
    Loop
    Set ParseBlock = outc
End Function

' Branch body of a chained block (If/Otherwise or When/When it is):
' stops at a continuation word from contWords - "otherwise"/"when" -
' whether it appears mid-paragraph or after blank lines (the natural
' prose layout), leaving pos ON that word and reporting it in
' contWord. Also stops at "Done." (consumed, contWord = ""), at a
' paragraph marker with no continuation beyond it (marker left for
' outer blocks), or at EOF. contWords is space-delimited with spaces
' at both ends, e.g. " when otherwise ".
Private Function ParseBranchBlock(toks() As String, ByRef pos As Long, _
                                  ByVal contWords As String, ByRef contWord As String) As Collection
    Dim outc As New Collection
    contWord = ""
    Do
        If pos > UBound(toks) Then Exit Do                 ' EOF closes blocks
        If TokAt(toks, pos) = PARA_TOK Then
            ' Look past paragraph markers: a continuation word there
            ' means this break separates branches rather than ending
            ' the statement; absorb it and hand over.
            contWord = ContinuationAhead(toks, pos, contWords)
            Exit Do
        End If
        If InStr(contWords, " " & TokAt(toks, pos) & " ") > 0 Then
            contWord = TokAt(toks, pos)
            Exit Do
        End If
        If TokAt(toks, pos) = "done" Then
            pos = pos + 1
            ExpectTok toks, pos, ".", "'.' after 'Done'"
            Exit Do
        End If
        outc.Add ParseTracked(toks, pos, 2)
    Loop
    Set ParseBranchBlock = outc
End Function

' After a branch: does a continuation word follow, possibly across
' blank lines? If so, advance pos to it and return it; otherwise pos
' is untouched (the paragraph marker stays for outer blocks).
Private Function ContinuationAhead(toks() As String, ByRef pos As Long, _
                                   ByVal contWords As String) As String
    Dim j As Long
    j = pos
    Do While TokAt(toks, j) = PARA_TOK
        j = j + 1
    Loop
    Dim t As String
    t = TokAt(toks, j)
    If Len(t) > 0 And InStr(contWords, " " & t & " ") > 0 Then
        pos = j
        ContinuationAhead = t
    End If
End Function

' B3: body of a Try block. Like ParseBranchBlock, but the continuation
' is the three-word phrase "If that fails" (followed by ':') rather
' than a single word - checked at statement boundaries only, so a
' genuine If sentence inside the body is untouched. Consumes the
' phrase and its colon itself; hasRecovery reports whether one exists
' (a Try without recovery means: on failure, just skip to the end).
Private Function ParseTryBody(toks() As String, ByRef pos As Long, ByRef hasRecovery As Boolean) As Collection
    Dim outc As New Collection
    Dim j As Long
    hasRecovery = False
    Do
        If pos > UBound(toks) Then Exit Do                 ' EOF closes blocks
        If TokAt(toks, pos) = PARA_TOK Then
            j = pos
            Do While TokAt(toks, j) = PARA_TOK
                j = j + 1
            Loop
            If AtFailIntro(toks, j) Then
                pos = j                                  ' blank line separates body and recovery
            Else
                Exit Do                                  ' leave marker for outer blocks
            End If
        End If
        If AtFailIntro(toks, pos) Then
            pos = pos + 3                                ' "if" "that" "fails"
            ExpectTok toks, pos, ":", "':' after 'If that fails'"
            hasRecovery = True
            Exit Do
        End If
        If TokAt(toks, pos) = "done" Then
            pos = pos + 1
            ExpectTok toks, pos, ".", "'.' after 'Done'"
            Exit Do
        End If
        outc.Add ParseTracked(toks, pos, 2)
    Loop
    Set ParseTryBody = outc
End Function

Private Function AtFailIntro(toks() As String, ByVal p As Long) As Boolean
    AtFailIntro = (TokAt(toks, p) = "if" And TokAt(toks, p + 1) = "that" _
                   And TokAt(toks, p + 2) = "fails")
End Function

' IN.7: read-only 4-token lookahead for "When the sheet changes:" -
' "the" never reaches the token stream (IsDroppedWord), so the literal
' shape is when/sheet/changes/":" . Deliberately exact (not a prefix
' match) so no other "when ..." sentence - least of all ParseStmt's
' own "When <value> is <case>:" choices form - is ever mistaken for it.
Private Function AtSheetChangeEvent(toks() As String, ByVal p As Long) As Boolean
    AtSheetChangeEvent = (TokAt(toks, p) = "when" And TokAt(toks, p + 1) = "sheet" _
                   And TokAt(toks, p + 2) = "changes" And TokAt(toks, p + 3) = ":")
End Function

' IN.7 (button-click half): read-only 5-token lookahead for
' 'When "<caption>" is clicked:' - deliberately exact (not a prefix
' match), AtSheetChangeEvent's own reasoning: a quoted string in the
' second slot is what tells this apart from ParseStmt's 'When <value>
' is <case>:' choices form, which also reads "when"/word/"is"/.../
' ":" - the two shapes only collide if a program names a choices-form
' case literally "clicked", a contrived corner this project already
' accepts for "sheet"/"changes" just above.
Private Function AtButtonClickEvent(toks() As String, ByVal p As Long) As Boolean
    AtButtonClickEvent = (TokAt(toks, p) = "when" And IsStrTok(TokAt(toks, p + 1)) _
                   And TokAt(toks, p + 2) = "is" And TokAt(toks, p + 3) = "clicked" _
                   And TokAt(toks, p + 4) = ":")
End Function

' The VLA that re-arms the surrounding error story after a Try: the
' per-sub step handler when step tracking is on, VBA's default when
' it is off (a developer running untracked wants raw errors back).
Private Function RestoreHandlerVla() As String
    If mStepTracking Then
        RestoreHandlerVla = "(on-error goto vla-fail)"
    Else
        RestoreHandlerVla = "(on-error goto 0)"
    End If
End Function

' One or more case values joined by "or": "North" or "South" or edge.
' Full expressions are allowed (quoted text is typical); "or" cannot
' be consumed by ParseExprReq (it is a condition joiner, not an
' expression operator), so it reliably separates the values.
Private Function ParseCaseValues(toks() As String, ByRef pos As Long) As String
    Dim r As String
    r = "(" & ParseExprReq(toks, pos)
    Do While TokAt(toks, pos) = "or"
        pos = pos + 1
        r = r & " " & ParseExprReq(toks, pos)
    Loop
    ParseCaseValues = r & ")"
End Function

' L0: Check-time validation of a raw VLA row. Two gates: top-level
' definition heads are refused with directions (a row is a statement
' inside the program; a (sub ...) would emit as a garbage call), and
' the form is probe-transpiled inside a scratch Sub so the reader,
' macro expander, and emitter all get their say - their message
' arrives line-attributed to the row.
Private Sub ValidateRawVla(ByVal formText As String, ByVal pos As Long)
    Dim j As Long, hd As String, ch As String
    j = 2
    Do While j <= Len(formText)
        ch = Mid$(formText, j, 1)
        If ch = " " Or ch = vbTab Or ch = "(" Or ch = ")" Then Exit Do
        hd = hd & ch
        j = j + 1
    Loop
    Select Case VLA_Identity.Fold(hd)
        Case "sub", "function", "defmacro", "type", "enum", "public", "private"
            VLA_Messages.RaiseMsg "english-top-level-definition-in-row", "head", hd, "loc", LineTag(pos)
    End Select
    ' L12: the balance count in words BEFORE the probe - an
    ' unbalanced form reaching here gets the friendly arithmetic
    ' instead of the parser's structural message. (The row CAPTURE
    ' already refuses unbalanced rows with its own count - this
    ' covers every other door into raw validation.)
    Dim balHint As String
    balHint = VlaBalanceHint(formText)
    If Len(balHint) > 0 Then
        VLA_Messages.RaiseMsg "english-form-balance-hint", "hint", balHint, "loc", LineTag(pos)
    End If
    On Error Resume Next
    Dim junk As String
    junk = VlaTranspile("(sub vla-check-probe () " & formText & ")")
    Dim en As Long, d As String
    en = Err.Number
    d = Err.Description
    On Error GoTo 0
    If en <> 0 Then
        VLA_Messages.RaiseMsg "english-form-doesnt-transpile", "detail", d, "loc", LineTag(pos)
    End If
End Sub

Private Function ParseStmt(toks() As String, ByRef pos As Long, ByVal ind As Long) As String
    Dim pad As String
    pad = String$(ind * 2, " ")
    ' AXM.2: whether this sentence stands at a program's top level, said by
    ' the caller and taken here, so a sentence under it finds it down.
    Dim atTop As Boolean
    atTop = mTopSentence
    mTopSentence = False
    ' LX.14: where this sentence began, for a function phrase that stops
    ' partway. A comma body ("If x, show ...") keeps its sentence's start,
    ' so the refusal quotes the whole sentence.
    Select Case TokAt(toks, pos - 1)
        Case "", ".", ":", "?", PARA_TOK
            mSentenceStart = pos
    End Select
    If TokAt(toks, pos) = PARA_TOK Then
        VLA_Messages.RaiseMsg "english-expected-sentence-blank-line"
    End If

    ' L0: a token beginning with "(" is a raw VLA form the tokenizer
    ' captured whole. It is a statement wherever a sentence can stand
    ' (top level, block bodies, action bodies); Check validates it by
    ' probe-transpiling, so a bad form goes red in the sheet instead
    ' of erupting at Run - first-class means check-before-run parity.
    ' Step tracking wraps it like any sentence, so a runtime failure
    ' still says which row.
    If Left$(TokAt(toks, pos), 1) = "(" Then
        Claim "a raw VLA form"
        Dim rawF As String
        rawF = TokAt(toks, pos)
        ValidateRawVla rawF, pos
        pos = pos + 1
        ParseStmt = pad & rawF
        Exit Function
    End If

    ' AXM.2, the act seam: what the sentence is, read from its tokens before
    ' a word of it is parsed. A directive goes on as it always did; every
    ' other act is an arm here.
    Select Case RowAct(toks, pos)
        Case ACT_CONTROL
            ParseStmt = ParseControl(toks, pos, pad, atTop)
            Exit Function
        Case ACT_QUESTION
            RefuseQuestion toks, pos
        Case ACT_TOPIC
            RefuseTopic toks, pos
    End Select

    Dim w As String
    w = PeekWord(toks, pos)

    Dim c As String, e As String, v As String, kind As String
    Dim inner As String
    Dim thenC As Collection, elseC As Collection, body As Collection
    Dim contW As String
    Dim tn As Long
    Dim hasRec As Boolean
    Dim r As String
    Dim i As Long
    Dim txt As String

    Select Case w
        Case "if"
            If AtFailIntro(toks, pos) Then
                Claim "the Try recovery intro ('If that fails:')"
                VLA_Messages.RaiseMsg "english-if-fails-misplaced", "context", SentenceContext(toks, pos), "loc", LineTag(pos)
            End If
            Claim "the If form"
            pos = pos + 1
            c = ParseCondReq(toks, pos)
            If TokAt(toks, pos) = "," Then
                ' one-line if: "If <cond>, <sentence>."
                pos = pos + 1
                inner = ParseStmt(toks, pos, 0)
                ParseStmt = pad & "(if " & c & " (then " & inner & "))"
                Exit Function
            End If
            ExpectTok toks, pos, ":", "',' or ':' after the If condition"
            Set thenC = ParseBranchBlock(toks, pos, " otherwise ", contW)
            r = pad & "(if " & c & vbCrLf & pad & "  (then" & vbCrLf & JoinStmts(thenC) & ")"
            ' B2: "Otherwise, if <cond>:" chains (VLA elseif); a final
            ' plain "Otherwise:" closes the chain. Each branch may end
            ' at a blank line - the next Otherwise continues the same
            ' If, exactly as the two-branch form always worked.
            Do While contW = "otherwise"
                pos = pos + 1                            ' the word itself
                If TokAt(toks, pos) = "," Then pos = pos + 1
                If TokAt(toks, pos) = "if" Then
                    pos = pos + 1
                    c = ParseCondReq(toks, pos)
                    If TokAt(toks, pos) = "," Then
                        ' one-line branch: "Otherwise, if <cond>, <sentence>."
                        pos = pos + 1
                        inner = ParseTracked(toks, pos, 2)
                        contW = ContinuationAhead(toks, pos, " otherwise ")
                    Else
                        ExpectTok toks, pos, ":", "',' or ':' after the Otherwise-if condition"
                        Set thenC = ParseBranchBlock(toks, pos, " otherwise ", contW)
                        inner = JoinStmts(thenC)
                    End If
                    r = r & vbCrLf & pad & "  (elseif " & c & vbCrLf & inner & ")"
                Else
                    ExpectTok toks, pos, ":", "':' (or ', if <condition>:') after 'Otherwise'"
                    Set elseC = ParseBlock(toks, pos)
                    r = r & vbCrLf & pad & "  (else" & vbCrLf & JoinStmts(elseC) & ")"
                    contW = ""
                End If
            Loop
            ParseStmt = r & ")"
            Exit Function

        Case "repeat"
            Claim "the Repeat loop"
            pos = pos + 1
            If TokAt(toks, pos) = "until" Then
                ' B2: "Repeat until <cond>:" - keep going until it
                ' holds, tested before each pass (While with the sense
                ' flipped). No implicit counter: nothing is counted.
                ' Feeds the loop stack as "do", so "Stop the loop."
                ' emits Exit Do.
                pos = pos + 1
                c = ParseCondReq(toks, pos)
                If TokAt(toks, pos) = "," Then
                    pos = pos + 1
                    PushLoop "do"
                    inner = ParseStmt(toks, pos, 0)
                    PopLoop
                    ParseStmt = pad & "(do-until " & c & " " & inner & ")"
                    Exit Function
                End If
                ExpectTok toks, pos, ":", "',' or ':' after 'Repeat until ...'"
                PushLoop "do"
                Set body = ParseBlock(toks, pos)
                PopLoop
                ParseStmt = pad & "(do-until " & c & vbCrLf & JoinStmts(body) & ")"
                Exit Function
            End If
            e = ParseExprReq(toks, pos)
            ExpectWordIs toks, pos, "times"
            MarkAssigned "counter"
            If TokAt(toks, pos) = "," Then
                ' one-line: "Repeat <n> times, <sentence>."
                pos = pos + 1
                PushLoop "for"
                inner = ParseStmt(toks, pos, 0)
                PopLoop
                ParseStmt = pad & "(dotimes counter " & e & " " & inner & ")"
                Exit Function
            End If
            ExpectTok toks, pos, ":", "',' or ':' after 'Repeat ... times'"
            PushLoop "for"
            Set body = ParseBlock(toks, pos)
            PopLoop
            ParseStmt = pad & "(dotimes counter " & e & vbCrLf & JoinStmts(body) & ")"
            Exit Function

        Case "count"
            ' "Count <name> [down] from <a> to <b> [step <s>][:|,]" - the
            ' loop for when the variable matters: named in the sentence,
            ' any start, any direction. (Repeat keeps the implicit
            ' "counter", which always runs 1..N.)
            ' G-ROWLOOP: "step <s>" (the missing shape for skip-N row
            ' loops - "every other row," bottom-up in twos) rides this
            ' form rather than a new one - "Count row from 2 to
            ' f-last:" already covers ascending and "Count row down
            ' from f-last to 2:" already covers the safe bottom-up
            ' shape (nothing new needed there, checked directly against
            ' this Case before adding anything). A "down" step is
            ' negated in the emitted form, (- 0 s), rather than asking
            ' the user to type a negative literal - this grammar has no
            ' unary minus in words.
            Claim "the Count loop"
            pos = pos + 1
            v = ExpectWord(toks, pos, "a name after 'Count'")
            MarkAssigned v
            Dim cntDown As Boolean
            If TokAt(toks, pos) = "down" Then
                cntDown = True
                pos = pos + 1
            End If
            ExpectWordIs toks, pos, "from"
            e = ParseExprReq(toks, pos)
            ExpectWordIs toks, pos, "to"
            c = ParseExprReq(toks, pos)
            kind = ""
            If TokAt(toks, pos) = "step" Then
                pos = pos + 1
                Dim cntStep As String
                cntStep = ParseExprReq(toks, pos)
                kind = IIf(cntDown, " (- 0 " & cntStep & ")", " " & cntStep)
            ElseIf cntDown Then
                kind = " -1"
            End If
            If TokAt(toks, pos) = "," Then
                pos = pos + 1
                PushLoop "for"
                inner = ParseStmt(toks, pos, 0)
                PopLoop
                ParseStmt = pad & "(for (" & v & " " & e & " " & c & kind & ") " & inner & ")"
                Exit Function
            End If
            ExpectTok toks, pos, ":", "',' or ':' after 'Count ... from ... to ...'"
            PushLoop "for"
            Set body = ParseBlock(toks, pos)
            PopLoop
            ParseStmt = pad & "(for (" & v & " " & e & " " & c & kind & ")" & vbCrLf & JoinStmts(body) & ")"
            Exit Function

        Case "stop"
            If TokAt(toks, pos + 1) = "loop" Then
                Claim "the Stop form"
                If Len(CurrentLoop()) = 0 Then
                    VLA_Messages.RaiseMsg "english-stop-loop-outside-loop", "context", SentenceContext(toks, pos)
                End If
                pos = pos + 2
                ExpectTok toks, pos, ".", "'.' after 'Stop the loop'"
                ParseStmt = pad & IIf(CurrentLoop() = "do", "(exit-do)", "(exit-for)")
                Exit Function
            ElseIf TokAt(toks, pos + 1) = "." Then
                ' B4: inside a value-returning action this must be
                ' Exit Function - Exit Sub there is a compile error.
                Claim "the Stop form"
                pos = pos + 2
                ParseStmt = pad & IIf(mInFuncDef, "(exit-function)", "(exit-sub)")
                Exit Function
            End If
            ' anything else starting with "stop" tries the phrase rules

        Case "while"
            Claim "the While loop"
            pos = pos + 1
            c = ParseCondReq(toks, pos)
            If TokAt(toks, pos) = "," Then
                ' one-line: "While <cond>, <sentence>."
                pos = pos + 1
                PushLoop "do"
                inner = ParseStmt(toks, pos, 0)
                PopLoop
                ParseStmt = pad & "(while " & c & " " & inner & ")"
                Exit Function
            End If
            ExpectTok toks, pos, ":", "',' or ':' after the While condition"
            PushLoop "do"
            Set body = ParseBlock(toks, pos)
            PopLoop
            ParseStmt = pad & "(while " & c & vbCrLf & JoinStmts(body) & ")"
            Exit Function

        Case "for"
            Claim "the For each loop"
            pos = pos + 1
            ExpectWordIs toks, pos, "each"
            v = ExpectWord(toks, pos, "a name after 'For each'")
            MarkAssigned v
            ExpectWordIs toks, pos, "in"
            ' V3.1 (owner revision of V3): "For each pair in
            ' prices:" walks the lookup's ENTRIES - each loop value
            ' is a (key, value) pair, read with "key of pair" /
            ' "value of pair" - the baseline dictionary iteration of
            ' every mainstream language, granted on the owner's ask.
            ' V3 REFUSED the direct walk because Excel's two possible
            ' representations disagree about what it yields (a
            ' Dictionary enumerates keys, a Collection values); the
            ' revision DISSOLVES that ambiguity rather than guarding
            ' it - the English layer never emits a raw walk over the
            ' lookup object, it emits VlaDictPairs, which answers
            ' identically under both representations (insertion
            ' order; values as of the walk's start). "keys of"
            ' remains for key-only walks.
            If IsDictName(TokAt(toks, pos)) And _
               (TokAt(toks, pos + 1) = "," Or TokAt(toks, pos + 1) = ":") Then
                e = "(vladictpairs " & TokAt(toks, pos) & ")"
                pos = pos + 1
            Else
                e = ParseExprReq(toks, pos)
            End If
            If TokAt(toks, pos) = "," Then
                ' one-line: "For each <x> in <coll>, <sentence>."
                pos = pos + 1
                PushLoop "for"
                inner = ParseStmt(toks, pos, 0)
                PopLoop
                ParseStmt = pad & "(for-each (" & v & " " & e & ") " & inner & ")"
                Exit Function
            End If
            ExpectTok toks, pos, ":", "',' or ':' after 'For each ... in ...'"
            PushLoop "for"
            Set body = ParseBlock(toks, pos)
            PopLoop
            ParseStmt = pad & "(for-each (" & v & " " & e & ")" & vbCrLf & JoinStmts(body) & ")"
            Exit Function

        Case "increase", "decrease", "add"
            ' B7.4 (owner revision of B7): "Increase total by 10%."
            ' is the idiomatic spelling of growth, so a SIMPLE share -
            ' one number or name wearing % or the word percent - now
            ' MEANS Grow/Shrink, emitting their exact template. The
            ' original hazard (a % amount silently composing as 0.1
            ' into the additive rules) is guarded HARDER, not softer:
            ' any other amount carrying % or percent - arithmetic
            ' around the share, like "5 plus 5%" or "10% times 2" -
            ' refuses with directions. (B7 refused the first shape
            ' but let the second fall through to a silent additive
            ' read; B7.4 closes that.) Amounts without % fall through
            ' to the phrase rules untouched, so "Add sheet called
            ' ..." and every vocabulary rule keep working. The sniff
            ' is a pure peek: pos moves only when a share commits.
            Dim shN As String, shTgt As String, shOp As String
            Dim shScan As Long, shStop As String, shHit As Boolean
            If w = "add" Then
                ' Add <N><%|percent> to <name>.
                shN = TokAt(toks, pos + 1)
                If (TokAt(toks, pos + 2) = "%" Or TokAt(toks, pos + 2) = "percent") _
                   And TokAt(toks, pos + 3) = "to" _
                   And Len(WordAt(toks, pos + 4)) > 0 _
                   And TokAt(toks, pos + 5) = "." _
                   And (IsNumTok(shN) Or Len(WordAt(toks, pos + 1)) > 0) Then
                    shTgt = WordAt(toks, pos + 4)
                    Claim "the percent form of Increase/Decrease/Add"
                    MarkAssigned shTgt
                    pos = pos + 6
                    ParseStmt = pad & "(set! " & shTgt & " (* " & shTgt & " (+ 1 (/ " & shN & " 100))))"
                    Exit Function
                End If
                shStop = "to"
            Else
                ' Increase/Decrease <name> by <N><%|percent>.
                shTgt = WordAt(toks, pos + 1)
                shN = TokAt(toks, pos + 3)
                If Len(shTgt) > 0 And TokAt(toks, pos + 2) = "by" _
                   And (TokAt(toks, pos + 4) = "%" Or TokAt(toks, pos + 4) = "percent") _
                   And TokAt(toks, pos + 5) = "." _
                   And (IsNumTok(shN) Or Len(WordAt(toks, pos + 3)) > 0) Then
                    shOp = IIf(w = "increase", "+", "-")
                    Claim "the percent form of Increase/Decrease/Add"
                    MarkAssigned shTgt
                    pos = pos + 6
                    ParseStmt = pad & "(set! " & shTgt & " (* " & shTgt & " (" & shOp & " 1 (/ " & shN & " 100))))"
                    Exit Function
                End If
                shStop = "."
            End If
            ' Not the simple share: if % or percent appears anywhere
            ' in the AMOUNT - after the verb up to "to" for Add,
            ' after "by" up to the period for the others - refuse
            ' with directions rather than let either reading win
            ' silently. Only the amount region is scanned, so a
            ' variable merely NAMED percent stays usable as a target
            ' ("Increase percent by 5." / "Add 5 to percent.").
            shHit = False
            If w = "add" Then
                shScan = pos + 1
            ElseIf TokAt(toks, pos + 2) = "by" Then
                shScan = pos + 3
            Else
                shScan = pos + 1
            End If
            Do While shScan <= UBound(toks)
                If TokAt(toks, shScan) = "." Or TokAt(toks, shScan) = shStop _
                   Or TokAt(toks, shScan) = PARA_TOK Then Exit Do
                If TokAt(toks, shScan) = "%" Or TokAt(toks, shScan) = "percent" Then
                    shHit = True
                    Exit Do
                End If
                shScan = shScan + 1
            Loop
            If shHit Then
                Claim "the percent guard on Increase/Decrease/Add"
                VLA_Messages.RaiseMsg "english-percent-mixed-amount", "sentence", RenderSentenceAt(toks, pos), "suggestion", IIf(w = "add", "'Add step to <name>.'", "'" & StrConv(w, vbProperCase) & " <name> by step.'"), "loc", LineTag(pos)
            End If
            ' no % in the amount: hand the sentence to the rules

        Case "get"
            ' B7: a bare using-call is a value, not an instruction. (F.18:
            ' this Case line stood twice, and VBA runs the first matching
            ' arm, the empty one, so the guard below never ran.)
            If IsUsingFn(TokAt(toks, pos + 1)) And TokAt(toks, pos + 2) = "using" Then
                Claim "the standalone-Get guard"
                VLA_Messages.RaiseMsg "english-standalone-get", "fn", TokAt(toks, pos + 1), "loc", LineTag(pos)
            End If
            ' otherwise fall through: variables and rules named get

        Case "give"
            ' B4: "Give back <value>." - the result of a value-
            ' returning action. Meaningless anywhere else, so refuse
            ' it there with directions rather than generating VBA
            ' that cannot compile.
            Claim "the Give back form"
            pos = pos + 1
            ExpectWordIs toks, pos, "back"
            If Not mInFuncDef Then
                VLA_Messages.RaiseMsg "english-give-back-outside-action", "context", SentenceContext(toks, pos - 2), "loc", LineTag(pos - 2)
            End If
            e = ParseExprReq(toks, pos)
            ExpectTok toks, pos, ".", "'.' at the end of the sentence"
            ParseStmt = pad & "(return " & e & ")"
            Exit Function

        Case "try"
            ' B3: error tolerance. The body runs under a local handler;
            ' the first failing sentence jumps - silently, that is the
            ' point - to the recovery paragraph ("If that fails:"),
            ' or straight past the block when no recovery exists.
            '
            ' The step-tracking interaction, designed deliberately:
            '   - step numbers keep advancing inside the body, so a
            '     failure AFTER the Try still reports its exact sentence;
            '   - a failure IN the body is not reported (Try's purpose);
            '   - the recovery paragraph runs under the RESTORED step
            '     handler, so a failure there is reported normally;
            '   - both exits re-arm the step handler ((on-error goto 0)
            '     when tracking is off, so untracked runs stay raw).
            ' The (resume ...) hop matters: VBA cannot trap an error
            ' raised while a handler is active, so recovery must not
            ' run inside the handler - Resume exits that state (and
            ' clears Err) before any recovery sentence executes.
            Claim "the Try block"
            pos = pos + 1
            ExpectTok toks, pos, ":", "':' after 'Try'"
            mTryCount = mTryCount + 1
            tn = mTryCount
            Set body = ParseTryBody(toks, pos, hasRec)
            If hasRec Then
                mInRecovery = True
                Set elseC = ParseBlock(toks, pos)
                mInRecovery = False
            Else
                Set elseC = New Collection
            End If
            r = pad & "(on-error goto vla-tryf-" & tn & ")" & vbCrLf
            If body.Count > 0 Then r = r & JoinStmts(body) & vbCrLf
            r = r & pad & "(goto vla-tryd-" & tn & ")" & vbCrLf
            r = r & pad & "(label vla-tryf-" & tn & ")" & vbCrLf
            r = r & pad & "(set! vla-problem err.description)" & vbCrLf
            r = r & pad & "(resume vla-tryr-" & tn & ")" & vbCrLf
            r = r & pad & "(label vla-tryr-" & tn & ")" & vbCrLf
            r = r & pad & RestoreHandlerVla() & vbCrLf
            If elseC.Count > 0 Then r = r & JoinStmts(elseC) & vbCrLf
            r = r & pad & "(label vla-tryd-" & tn & ")" & vbCrLf
            r = r & pad & RestoreHandlerVla()
            ParseStmt = r
            Exit Function

        Case "when"
            ' B2: choices. "When <value> is <case>:" opens the block
            ' and names the value being examined; following paragraphs
            ' continue it with "When it is <case>:" (several values
            ' join with "or") and an optional "Otherwise:" catches
            ' everything else. English Select Case.
            Claim "the When choices form"
            pos = pos + 1
            If TokAt(toks, pos) = "it" Then
                VLA_Messages.RaiseMsg "english-when-it-is-first", "context", SentenceContext(toks, pos - 1), "loc", LineTag(pos - 1)
            End If
            ' IN.7 (button-click half), owner-found live gap: reaching
            ' HERE with a bare (unquoted) name followed by "is clicked:"
            ' means AtButtonClickEvent's own 5-token lookahead (top of
            ' ParseDo) already tried the click-handler shape and missed
            ' ONLY on the missing quotes - IsStrTok is the one thing
            ' that lookahead checks that this generic path does not.
            ' Almost certainly a forgotten pair of quotes, not a real
            ' choices-form case that happens to be spelled "clicked" -
            ' AtButtonClickEvent's own comment already named this
            ' "contrived corner" as accepted, but never taught a way
            ' out of it: left alone, ParseExprReq below treats the bare
            ' name as a variable reference, emitting a real
            ' "Select Case <name>" VBA statement against a variable
            ' that was never declared - an untrappable "Variable not
            ' defined" VBA compile error the first time anyone actually
            ' clicked Compile (S4's own territory), not a Frazaro-level
            ' refusal at all. Caught here instead, with words, before
            ' ParseExprReq ever turns the name into an expression.
            If Not IsStrTok(TokAt(toks, pos)) And TokAt(toks, pos + 1) = "is" And _
               TokAt(toks, pos + 2) = "clicked" And TokAt(toks, pos + 3) = ":" Then
                VLA_Messages.RaiseMsg "english-click-handler-needs-quotes", "tok", TokAt(toks, pos), "loc", LineTag(pos)
            End If
            ' Sibling gap, same owner-found live shape, the other half:
            ' the name QUOTED correctly but "clicked" itself misspelled
            ' ("clocked", "cliked", ...). AtButtonClickEvent's own exact
            ' 4-token shape (quoted name/"is"/"clicked"/":") misses on
            ' word 3 only, same as the guard above misses on word 1 -
            ' and a quoted STRING LITERAL as a choices-form scrutinee is
            ' never sensible on its own (the case never varies), so this
            ' exact shape is always the click-handler idiom, never a
            ' real 'When <value> is <case>:' - left alone, ParseCaseValues
            ' below treats the misspelled word as a bare, undeclared
            ' variable reference, the same untrappable VBA "Variable not
            ' defined" compile error the guard above already heads off.
            If IsStrTok(TokAt(toks, pos)) And TokAt(toks, pos + 1) = "is" And _
               IsWordTok(TokAt(toks, pos + 2)) And TokAt(toks, pos + 2) <> "clicked" And _
               TokAt(toks, pos + 3) = ":" Then
                VLA_Messages.RaiseMsg "english-clicked-misspelled", "tok", RenderTok(TokAt(toks, pos)), "misspelled", TokAt(toks, pos + 2), "loc", LineTag(pos)
            End If
            e = ParseExprReq(toks, pos)
            ExpectWordIs toks, pos, "is"
            c = ParseCaseValues(toks, pos)
            ExpectTok toks, pos, ":", "':' after 'When ... is ...'"
            Set body = ParseBranchBlock(toks, pos, " when otherwise ", contW)
            r = pad & "(select " & e & vbCrLf & pad & "  (case " & c & vbCrLf & JoinStmts(body) & ")"
            Do While Len(contW) > 0
                pos = pos + 1                            ' "when" or "otherwise"
                If contW = "when" Then
                    ExpectWordIs toks, pos, "it"
                    ExpectWordIs toks, pos, "is"
                    c = ParseCaseValues(toks, pos)
                    ExpectTok toks, pos, ":", "':' after 'When it is ...'"
                    Set body = ParseBranchBlock(toks, pos, " when otherwise ", contW)
                    r = r & vbCrLf & pad & "  (case " & c & vbCrLf & JoinStmts(body) & ")"
                Else
                    ExpectTok toks, pos, ":", "':' after 'Otherwise'"
                    Set body = ParseBlock(toks, pos)
                    r = r & vbCrLf & pad & "  (case-else" & vbCrLf & JoinStmts(body) & ")"
                    contW = ""
                End If
            Loop
            ParseStmt = r & ")"
            Exit Function

        Case "create"
            ' G-PARAPHRASE: "Create a [new] sheet ...", a tab or a
            ' worksheet, is a phrase rule's sentence, so the Create
            ' declaration stands aside for it: no declaration begins
            ' that way (CreateNamesASheet).
            If CreateNamesASheet(toks, pos) Then GoTo PhraseRules
            Claim "the Create declaration"
            pos = pos + 1
            SkipArticles toks, pos
            kind = ExpectWord(toks, pos, "'number', 'text', 'value', 'list', or 'lookup' after 'Create'")
            ' IN.7 (button-click half), owner-found live gap: 'Create a
            ' button called "..." at cell ...:' is a natural sentence
            ' to reach for (it matches every other 'Create a <kind>
            ' called <name>.' sentence's own shape), but a button is
            ' never one of this handler's five real kinds, and its own
            ' shape diverges immediately after 'called' anyway (a
            ' QUOTED caption, then 'at cell <cell>', never a bare name
            ' plus a period) - the generic Case Else below would only
            ' ever be reached AFTER those two mismatches already threw
            ' a confusing 'expected a name'/'expected .' error, so the
            ' redirect belongs HERE, before either one fires, not down
            ' there. The working sentence is 'Make a button ...'
            ' (english.vla's own phrasebook rule) - a genuinely
            ' different grammar shape, not a synonym this keyword-
            ' dispatched handler could ever fall through to (phrase
            ' rules are only tried when the sentence's first word
            ' matches none of this Select Case's own labels, and
            ' "create" always does).
            If kind = "button" Then
                VLA_Messages.RaiseMsg "english-button-not-created-with-create", "loc", LineTag(pos - 1)
            End If
            ' G-PIVOT: the same collision as "button" above, hit live
            ' the same way - pareto.txt's own surface text for
            ' pivot-create literally starts with "Create a pivot table
            ' from ... called ...", which reads as this handler's own
            ' five-kind shape right up until "table" where "called"
            ' would be. Redirected here, before that mismatch fires,
            ' to english.vla's actual phrase rule: "Make a pivot table
            ' from <range> at <cell> called <name>."
            If kind = "pivot" Then
                VLA_Messages.RaiseMsg "english-pivot-not-created-with-create", "loc", LineTag(pos - 1)
            End If
            ExpectWordIs toks, pos, "called"
            v = ExpectWord(toks, pos, "a name after 'called'")
            ExpectTok toks, pos, ".", "'.' at the end of the sentence"
            MarkDeclared v
            Select Case kind
                Case "number": ParseStmt = pad & "(dim " & v & " Double)"
                Case "text": ParseStmt = pad & "(dim " & v & " String)"
                Case "value": ParseStmt = pad & "(dim " & v & ")"
                Case "list"
                    ' A list is a VBA Collection, declared and born in
                    ' one sentence - Set-vs-Let (obj-set!) resolved
                    ' here, once, so users never meet it.
                    ParseStmt = pad & "(begin (dim " & v & " Collection) (obj-set! " & v & " (new Collection)))"
                Case "lookup"
                    ' V3: keyed memory - store values at keys and
                    ' read them back by key, the "prices by part
                    ' number" shape (the store verb is V3.2's owner
                    ' revision: Remember binds names, Store fills
                    ' containers - one verb, one mechanism). Declared Object because the
                    ' representation is the VlaDict helper family's
                    ' business (Scripting.Dictionary where it exists,
                    ' a pair-Collection where it doesn't); Set-vs-Let
                    ' and that split are both resolved once, in the
                    ' helpers. Registering the name here is what
                    ' turns on the "<name> for <key>" read syntax.
                    If mDictNames Is Nothing Then Set mDictNames = New Collection
                    AddKeyed mDictNames, v
                    ParseStmt = pad & "(begin (dim " & v & " Object) (obj-set! " & v & " (vladictnew)))"
                Case Else
                    VLA_Messages.RaiseMsg "english-create-unknown-kind", "kind", kind
            End Select
            Exit Function

        Case "to"
            Claim "the To definition"
            VLA_Messages.RaiseMsg "english-to-not-top-level"

        Case "define"
            Claim "the Define declaration"
            VLA_Messages.RaiseMsg "english-define-not-top-level"

        Case "done", "otherwise"
            Claim "the block structure (Done/Otherwise placement)"
            VLA_Messages.RaiseMsg "english-unexpected-token-block", "tok", w
    End Select

PhraseRules:
    ' Phrase rules (DCG productions), in order; first match wins.
    ' Track the furthest any rule gets so failures can explain themselves.
    ' V7: instead of trying every rule, jump to the bucket keyed by the
    ' sentence's first non-article token, merged with the universal
    ' (slot-first) list in ascending rule index - first-match order
    ' preserved within and across buckets. A rule outside the merge
    ' would have failed at its first item, at exactly the article-
    ' skipped position, with its recorded description; within one gap
    ' all such failures share that position, and NoteFail keeps only
    ' the first at any new furthest position, so ONE simulated call
    ' per gap - with the gap's FIRST rule's description - reproduces
    ' the old loop's near-miss record exactly.
    mBestProgress = -1
    mBestExpect = ""
    Set mBestTieIdx = Nothing
    mCellNamed = ""
    If (Not mDspValid) Or mDspN <> mPatItems.Count Then BuildDispatchIndex
    Dim dspStar As Long
    dspStar = pos
    SkipArticles toks, dspStar
    Dim dspB As Collection
    Set dspB = DspBucketFor("k:" & VLA_Identity.Fold(TokAt(toks, dspStar)))
    Dim dspBi As Long, dspUi As Long, dspLast As Long
    Dim dspNb As Long, dspNu As Long, dspNext As Long, dspSim As Long
    dspBi = 1
    dspUi = 1
    dspLast = 0
    Do
        dspNb = mDspN + 1
        If Not dspB Is Nothing Then
            If dspBi <= dspB.Count Then dspNb = dspB.Item(dspBi)
        End If
        dspNu = mDspN + 1
        If dspUi <= mDspUniversal.Count Then dspNu = mDspUniversal.Item(dspUi)
        dspNext = dspNb
        If dspNu < dspNext Then dspNext = dspNu
        ' Simulate the skipped rules between the last candidate and
        ' this one (or the tail, when no candidate remains).
        dspSim = dspNext - 1
        If dspSim > mDspN Then dspSim = mDspN
        If dspLast + 1 <= dspSim Then
            If Len(mDspFailDesc(dspLast + 1)) > 0 Then NoteFail dspStar, mDspFailDesc(dspLast + 1), dspLast + 1
        End If
        If dspNext > mDspN Then Exit Do
        If TryPhrase(dspNext, toks, pos, txt) Then
            mCellNamed = ""
            ParseStmt = pad & txt
            Exit Function
        End If
        dspLast = dspNext
        If dspNext = dspNb Then dspBi = dspBi + 1 Else dspUi = dspUi + 1
    Loop
    ' G-PARAPHRASE: no rule took the sentence, so the lesson a rule stepped
    ' aside with is the sentence's refusal, as it was (LX.13).
    If Len(mCellNamed) > 0 Then
        Dim cellNamed As String
        cellNamed = mCellNamed
        mCellNamed = ""
        RefuseCellShaped cellNamed, mCurLine
    End If

    ' Fallback: a name is a call to a defined action - bare ("Greet.")
    ' or with named arguments ("Stamp with row of 2 and value of "x".").
    ' Every call is recorded and checked against the definitions once
    ' the whole file has parsed.
    If Len(w) > 0 Then
        If TokAt(toks, pos + 1) = "." Then
            Claim "a call to the action '" & w & "'"
            RecordCall w, New Collection, RenderSentenceAt(toks, pos), TokLine(pos)
            pos = pos + 2
            ParseStmt = pad & "(" & w & ")"
            Exit Function
        ElseIf TokAt(toks, pos + 1) = "with" Then
            Claim "a call to the action '" & w & "' with arguments"
            Dim callArgs As New Collection
            Dim callTxt As String
            Dim callLine As Long
            callTxt = RenderSentenceAt(toks, pos)
            callLine = TokLine(pos)
            pos = pos + 2
            inner = ""
            Do
                v = ExpectWord(toks, pos, "a parameter name after 'with'")
                ExpectWordIs toks, pos, "of"
                e = ParseExprReq(toks, pos)
                inner = inner & " :" & v & " " & e
                callArgs.Add VLA_Identity.Fold(v)
                If TokAt(toks, pos) = "and" Then
                    pos = pos + 1
                Else
                    Exit Do
                End If
            Loop
            ExpectTok toks, pos, ".", "'.' at the end of the sentence"
            RecordCall w, callArgs, callTxt, callLine
            ParseStmt = pad & "(" & w & inner & ")"
            Exit Function
        End If
    End If

    ' LE.12: where the statement no rule reads began, for the second
    ' reading of a block's body on its line.
    mUnreadAt = pos
    VLA_Messages.RaiseMsg "english-parse-error", "msg", BuildParseError(toks, pos)
End Function

' V8: the string builder - rule-12 twin of the pair in VLA (see the
' full rationale there): pre-sized buffer, doubling growth, Mid$
' assignment; r = r & piece is O(n^2) in the result, this is linear.
Private Sub SbAdd(ByRef buf As String, ByRef used As Long, ByVal s As String)
    Dim n As Long
    n = Len(s)
    If n = 0 Then Exit Sub
    If used + n > Len(buf) Then
        Dim cap As Long
        cap = Len(buf)
        If cap < 64 Then cap = 64
        Do While used + n > cap
            cap = cap * 2
        Loop
        buf = buf & Space$(cap - Len(buf))
    End If
    Mid$(buf, used + 1, n) = s
    used = used + n
End Sub

Private Function SbText(ByRef buf As String, ByVal used As Long) As String
    SbText = Left$(buf, used)
End Function

Private Function JoinStmts(stmts As Collection) As String
    ' V8: builder - main's body joins here; the old loop copied the
    ' whole join once per statement.
    Dim sb As String, sbU As Long
    Dim e As Variant
    For Each e In stmts
        If sbU > 0 Then SbAdd sb, sbU, vbCrLf
        SbAdd sb, sbU, CStr(e)
    Next
    JoinStmts = SbText(sb, sbU)
End Function

' =====================================================================
'  Phrase matching (the DCG engine proper)
' =====================================================================

' G6: one reference token - quoted string, bare word, or number,
' shape-checked against cat unless cat is "text" (unconstrained). This
' is TryPhrase's own former inline "text"/"range"/"cell"/"column"/
' "sheet"/"color" case body, extracted so a list-valued slot
' ({name:cat-list}) can call it once per item in a loop instead of
' duplicating the token-shape logic. Same contract every other slot
' matcher in this file already has: on failure, p is left untouched.
Private Function MatchRefToken(ByVal cat As String, toks() As String, ByRef p As Long, ByRef val As String) As Boolean
    Dim t As String
    t = TokAt(toks, p)
    If IsStrTok(t) Then
        val = VlaStringLit(Mid$(t, 2))
        p = p + 1
        MatchRefToken = True
    ElseIf Len(WordAt(toks, p)) > 0 Or IsNumTok(t) Then
        If cat <> "text" Then
            If Not RefShapeOk(cat, t) Then Exit Function
        End If
        ' G-PARAPHRASE: "this sheet" is the sheet one is on, and never a
        ' sheet called this. A name may stand before its word ("the Data
        ' tab"), so the bare word is refused where a sheet is named; in
        ' quotes it is a name like any other.
        If cat = "sheet" Then
            If t = "this" Then Exit Function
        End If
        val = VlaStringLit(t)
        p = p + 1
        MatchRefToken = True
    End If
End Function

' G-PATH (pareto.txt SS15's own preamble: "needs a new {p:path} slot
' type (quoted, period-safe) - the G12 rule already solved exactly
' this problem for library names; reuse that decision"). Reuses G12's
' POLICY (a path must be quoted, and the refusal teaches why), not its
' MECHANISM: ParseUseLibrary is a bespoke top-level statement parser,
' fine for one special form, but SS15 has ~13 ordinary phrase-rule
' verbs that need this, so it rides the same G2 typed-ref-slot
' machinery every other reference category already uses instead of 13
' hand-written parsers.
'
' A quoted token always wins outright (same as every other category) -
' its content is opaque string data by then, so a period or backslash
' inside the quotes is no more dangerous than inside "abc" (the
' shipped password rule already proves this works). An unquoted bare
' word is accepted too, as a bound VARIABLE NAME - the six already-
' shipped file rules ({p:expr}) already lean on "Open workbook
' report-path." for a computed/reused path, and a strict quote-only
' slot would silently regress that capability for any new rule that
' adopted it.
'
' The loud refusal: EnTokenize itself (this file) already makes a
' genuine unquoted path impossible to parse correctly before this
' function ever runs - a period is NEVER glued onto a preceding
' non-digit word (a full stop is never letter-flanked), so
' "file.xlsx" unquoted is always three tokens ("file" "." "xlsx"), and
' a colon is only glued into a word when BOTH neighbors are word
' characters (IsWordChar has no "\"), so a drive letter's own colon in
' "C:\Reports\..." always arrives as its own free-standing ":" token
' immediately after the bareword. That is a reliable, low-false-
' positive signal - an ordinary sentence essentially never has a bare
' word immediately followed by a lone ":" token here - so it's caught
' with a specific, teaching refusal instead of falling through to
' whatever confusing generic mismatch the fragments would otherwise
' produce a few tokens later. Rarer unquoted shapes (a relative path,
' a UNC share) aren't specifically detected - they still fail, just
' through the ordinary near-miss reporting every other slot category
' already falls back on, not silently.
Private Function MatchPathToken(toks() As String, ByRef p As Long, ByRef val As String) As Boolean
    Dim t As String
    t = TokAt(toks, p)
    If IsStrTok(t) Then
        val = VlaStringLit(Mid$(t, 2))
        p = p + 1
        MatchPathToken = True
        Exit Function
    End If
    If Len(WordAt(toks, p)) = 0 Then Exit Function
    If TokAt(toks, p + 1) = ":" Then
        VLA_Messages.RaiseMsg "english-path-not-quoted", "context", SentenceContext(toks, p), "loc", LineTag(p)
    End If
    ' Unquoted: a VARIABLE REFERENCE (an identifier, unquoted in the
    ' emitted form), matching {:expr}'s existing "Open workbook
    ' report-path." ergonomics - deliberately NOT VlaStringLit(t) the
    ' way MatchRefToken's cell/range/sheet categories wrap a bare
    ' token, since there the bare token itself IS the reference's
    ' string-valued address/name; here it names a variable holding one.
    val = t
    p = p + 1
    MatchPathToken = True
End Function

Private Function TryPhrase(ByVal idx As Long, toks() As String, ByRef pos As Long, ByRef outText As String) As Boolean
    Dim items As Collection
    Set items = mPatItems.Item(idx)
    Dim p As Long
    p = pos
    Dim bn As New Collection      ' binding names
    Dim bv As New Collection      ' binding values (VLA text)
    Dim varNames As New Collection
    Dim it As Variant
    Dim t As String, slotName As String, cat As String
    Dim cp As Long
    Dim val As String
    Dim ok As Boolean
    Dim alts() As String
    Dim ai As Long
    Dim hit As Boolean
    Dim ow As String
    Dim osm As String
    Dim hasDefault As Boolean, defaultVal As String
    Dim matchOk As Boolean
    Dim condPre As String
    ' G-PROLOG slice 2: what a clause or question slot matched, and the
    ' one cell or range slot beside it, for the range lint.
    Dim clauseRel As String, questionRel As String, questionEngine As String, questionRel2 As String
    Dim clauseNames As Collection, clauseTables As Collection
    Dim sawClause As Boolean, sawQuestion As Boolean
    Dim clauseFirst As Boolean
    Dim lintCell As String, lintRange As String
    Dim lintCellCount As Long, lintRangeCount As Long

    For Each it In items
        t = it
        If IsSlotTok(t, slotName, cat, hasDefault, defaultVal) Then
            matchOk = True
            Select Case cat
                Case "name", "var"
                    val = WordAt(toks, p)
                    If Len(val) = 0 Or InStr(val, ":") > 0 Then
                        matchOk = False
                    Else
                        p = p + 1
                        If cat = "var" Then varNames.Add val
                    End If
                Case "text", "range", "cell", "column", "sheet", "color"
                    ' A reference: quoted string, bare word, or number -
                    ' always becomes a VBA string literal. G2: the typed
                    ' categories ride the same binding, then shape-check
                    ' the BARE token - a quoted reference asserts (named
                    ' ranges, spaced sheets: the author's explicit form
                    ' is never second-guessed), and a shape failure
                    ' falls through (to a default when the slot has one,
                    ' G7; otherwise to a later rule), the teaching text
                    ' riding the I-understood frame when nothing does.
                    matchOk = MatchRefToken(cat, toks, p, val)
                    If matchOk And cat = "cell" Then
                        lintCellCount = lintCellCount + 1
                        lintCell = val
                    ElseIf matchOk And cat = "range" Then
                        lintRangeCount = lintRangeCount + 1
                        lintRange = val
                    End If
                Case "path"
                    ' G-PATH: quoted literal (any content - periods,
                    ' backslashes, colons are just string content once
                    ' inside quotes) OR a bound variable name (matches
                    ' {:expr}'s existing ergonomics on the six
                    ' already-shipped file rules, so a computed/reused
                    ' path stays possible - a strict quote-only slot
                    ' would silently regress that). MatchPathToken's own
                    ' header note has the full reasoning for the loud
                    ' refusal on the unquoted case.
                    matchOk = MatchPathToken(toks, p, val)
                Case "text-list", "range-list", "cell-list", "column-list", "sheet-list", "color-list"
                    ' G6: list-valued slots. One or more MatchRefToken
                    ' items (shape-checked against the category before
                    ' the "-list" suffix - {c:column-list} reuses the
                    ' exact IsColLetters check {c:column} already has),
                    ' comma-separated. Oxford comma REQUIRED, by
                    ' construction rather than by a special rejection
                    ' rule: "and" is only ever consumed as a silent
                    ' no-op immediately after an already-consumed comma
                    ' (SkipArticles's own "a"/"an" skip, same shape) -
                    ' never as a standalone separator. This is what
                    ' makes the design unambiguous with NO lookahead
                    ' against the surrounding pattern's own next
                    ' literal: "rows of A, B and columns of C" stops
                    ' the list cleanly after "B" (no comma before
                    ' "and"), while a dropped Oxford comma ("A, B and
                    ' C" meant as three items) simply produces the
                    ' ordinary "I understood '...B' - then expected X
                    ' but found 'and'" refusal every other slot failure
                    ' already gives - the missing-comma teaching moment
                    ' falls out of existing machinery, not new code.
                    ' Lowers to `(array item1 item2 ...)` - G6's own new
                    ' runtime primitive (EmitExpr/VLA.bas, EvalExpr/
                    ' VLA_Interpreter.bas), deliberately NOT a LISTOPS
                    ' primitive: this is a real value the emitted/
                    ' interpreted PROGRAM uses (a pivot's field names),
                    ' never expand-time quote-literal compiler data -
                    ' LISTOPS-STDLIB's own "different family from the
                    ' runtime accessors" line, the other direction.
                    Dim itemCat As String
                    itemCat = Left$(cat, Len(cat) - Len("-list"))
                    matchOk = MatchRefToken(itemCat, toks, p, val)
                    If matchOk Then
                        val = "(array " & val
                        Dim listTryP As Long, listItemVal As String
                        Do While TokAt(toks, p) = ","
                            listTryP = p + 1
                            If TokAt(toks, listTryP) = "and" Then listTryP = listTryP + 1
                            If Not MatchRefToken(itemCat, toks, listTryP, listItemVal) Then Exit Do
                            val = val & " " & listItemVal
                            p = listTryP
                        Loop
                        val = val & ")"
                    End If
                Case "expr"
                    val = ParseExpr(toks, p, ok)
                    If Not ok Then matchOk = False
                Case "cond"
                    val = ParseCond(toks, p, ok)
                    If Not ok Then matchOk = False
                Case "role"
                    ' G-PROLOG: a role noun IS a variable. The slot
                    ' consumes one bare word and binds the variable that
                    ' word names, through the same RoleToVarName the
                    ' conditions sub-grammar uses - so a head's "person"
                    ' and a body's "the person" are the same Person
                    ' without the phrasebook having to say so. A quoted
                    ' token is not accepted: quotes mark a CONSTANT in
                    ' this grammar, and a constant in a head position is
                    ' a fact, which is slice 2's sentence.
                    val = WordAt(toks, p)
                    If Len(val) = 0 Then
                        matchOk = False
                    Else
                        val = VlaStringLit(RoleToVarName(val))
                        p = p + 1
                    End If
                Case "relation"
                    ' G-PROLOG: a relation's name, which IS the predicate
                    ' name both engines see. One bare word: a quoted token
                    ' is not a relation, because a quote would let a space
                    ' or a bracket into a predicate name ({rel:text} took
                    ' one, which is why this category replaced it). One of
                    ' the conditions grammar's own words simply fails the
                    ' slot, so a later rule may still try; a name starting
                    ' "vla-" RAISES by name, because that prefix is where
                    ' the generated rules live (vla-ask-, vla-not-) and a
                    ' writer's name must never merge with one of them.
                    val = WordAt(toks, p)
                    If Len(val) = 0 Then
                        matchOk = False
                    ElseIf IsConditionsGrammarWord(val) Then
                        matchOk = False
                    Else
                        RefuseGeneratedPrefix val
                        val = VlaStringLit(val)
                        p = p + 1
                    End If
                Case "conditions"
                    ' G-PROLOG: SD-16's third built-in sub-grammar. The
                    ' goals bind under the slot's own name; any
                    ' projection rules a negated Table row generated
                    ' bind beside them, under "<slot>-rules", because
                    ' they belong OUTSIDE the (rule ...) the template
                    ' builds and a template cannot close a parenthesis
                    ' it never opened. Both are VLA string literals: a
                    ' template splices them into the formula text it
                    ' writes, the way interpolate's holes are spliced.
                    condPre = ""
                    val = ParseConditions(toks, p, condPre, ok)
                    If ok Then
                        val = VlaStringLit(val)
                    Else
                        matchOk = False
                    End If
                Case "clause"
                    ' G-PROLOG slice 2: a rule or a fact, whole - see
                    ' ParseClause's section header. Binds the cell text.
                    Set clauseNames = New Collection
                    Set clauseTables = New Collection
                    val = ParseClause(toks, p, clauseRel, clauseNames, clauseTables, ok, clauseFirst)
                    If ok Then
                        val = VlaStringLit(val)
                        sawClause = True
                    Else
                        matchOk = False
                    End If
                Case "question"
                    ' G-PROLOG slice 2: binds the program tail, already
                    ' doubled for Excel's string literal, and - under
                    ' "<slot>-engine" - the engine its shape routes it to.
                    val = ParseQuestion(toks, p, questionEngine, questionRel, questionRel2, ok)
                    If ok Then
                        val = VlaStringLit(val)
                        sawQuestion = True
                    Else
                        matchOk = False
                    End If
                Case Else
                    If Not IsAltCat(cat) Then
                        VLA_Messages.RaiseMsg "english-unknown-slot-category-runtime", "cat", cat
                    End If
                    ' G1: alternation - the sentence token must be one
                    ' of the branch literals, and the MATCHED literal
                    ' binds into the template ({d:left|right} with a
                    ' template writing xl{d} becomes xlleft/xlright).
                    ' Branches try in written order; articles skip
                    ' first, exactly as before any literal.
                    SkipArticles toks, p
                    alts = Split(cat, "|")
                    hit = False
                    For ai = LBound(alts) To UBound(alts)
                        ' G1.1: a branch may be stem/suffix - either
                        ' surface matches, the STEM binds.
                        If SurfaceMatch(VLA_Identity.Fold(alts(ai)), TokAt(toks, p), val) Then
                            p = p + 1
                            hit = True
                            Exit For
                        End If
                    Next
                    If Not hit Then matchOk = False
            End Select
            If Not matchOk Then
                ' G7: a default makes the slot's absence a successful
                ' match, not a failure - the pure-substitution text
                ' binds and no token is consumed (every parser above
                ' leaves p untouched on its own failure path).
                If hasDefault Then
                    val = defaultVal
                ElseIf IsAltCat(cat) Then
                    NoteFail p, AltDesc(cat), idx
                    Exit Function
                Else
                    NoteFail p, SlotDesc(cat), idx
                    Exit Function
                End If
            End If
            bn.Add slotName
            bv.Add val
            If cat = "conditions" Then
                bn.Add slotName & "-rules"
                bv.Add VlaStringLit(condPre)
            End If
            If cat = "question" Then
                bn.Add slotName & "-engine"
                bv.Add VlaStringLit(questionEngine)
            End If
        ElseIf IsOptTok(t, ow) Then
            ' G1: optional literal - consumed when present, free when
            ' absent, and it can never fail the match. G1.1: the word
            ' may be stem/suffix. G10: it may also be a bare
            ' alternation - [in|into] - any surface of any branch.
            SkipArticles toks, p
            If BareAltMatch(ow, TokAt(toks, p)) Then p = p + 1
        ElseIf InStr(t, "|") > 0 Or InStr(t, "/") > 0 Then
            ' G10 (owner design): a BARE surface token - in|into, or
            ' sort/ed - matches one branch surface and binds NOTHING.
            ' Braces now mean exactly one thing: the matched word
            ' travels into the template; bare means just match one
            ' of these. A pipe or slash can never appear in a
            ' sentence token (not word characters), so the notation
            ' costs the sentence side nothing, the G1.1 proof reused.
            SkipArticles toks, p
            If Not BareAltMatch(t, TokAt(toks, p)) Then
                NoteFail p, AltDesc(t), idx
                Exit Function
            End If
            p = p + 1
        Else
            SkipArticles toks, p
            If TokAt(toks, p) <> t Then
                NoteFail p, "'" & t & "'", idx
                Exit Function
            End If
            p = p + 1
        End If
    Next

    SkipArticles toks, p
    If TokAt(toks, p) <> "." Then
        NoteFail p, "'.' to end the sentence", idx
        Exit Function
    End If
    p = p + 1

    ' G-PARAPHRASE: a name shaped like a cell is never made (LX.13), and
    ' the rule that would have made it no longer ends the walk. It steps
    ' aside, ParseStmt's walk keeps the word, and the lesson is raised only
    ' when no later rule takes the sentence: "Set A1 to 5." is the
    ' phrasebook's "set [cell] {r:cell} to {e:expr}", and "Add border to
    ' A1." its "add border to". A reserved word is refused below, as it
    ' was.
    For Each it In varNames
        If IsReservedName(CStr(it)) Then Exit For
        If IsCellPart(VLA_Identity.Fold(CStr(it))) Then
            If Len(mCellNamed) = 0 Then mCellNamed = VLA_Identity.Fold(CStr(it))
            Exit Function
        End If
    Next

    ' Success: substitute bindings into the template via the cached
    ' form - the only path now (F.2's dual-path era is retired; see
    ' BETA_REARVIEW.md's F.2 entry).
    For Each it In varNames
        MarkAssigned CStr(it)
    Next
    pos = p
    ' G-PROLOG slice 2: only a rule that matched is recorded, and only when
    ' it names exactly one cell (a clause) or one range (a question).
    If sawClause And lintCellCount = 1 Then RecordRuleCell lintCell, clauseRel, clauseNames, clauseTables, clauseFirst
    If sawQuestion And lintRangeCount = 1 Then
        RecordQuestionRange lintRange, questionRel
        ' G-PROLOG slice 4: EACH, NONE and EVERY read a second relation - a set.
        If Len(questionRel2) > 0 Then RecordQuestionRange lintRange, questionRel2
    End If
    outText = TryFormPath(idx, bn, bv)
    mLastRuleIdx = idx
    BumpUsage "rule: " & mPatTexts.Item(idx)   ' S2: every firing counts
    TryPhrase = True
End Function

' V7: build the first-token dispatch index over the current rule
' store. Per rule, walk the pattern items exactly as TryPhrase would
' at position zero: leading optionals contribute their surfaces AND
' fall through (free when absent); the first non-optional item
' decides - a literal contributes itself, a bare or braced
' alternation contributes every surface of every branch (via
' BareSurfaces, the same expansion ExpandedSignatures rides - never
' a parallel one), and a value slot makes the rule universal (any
' token can begin it, so it is always tried for real). A pattern of
' nothing but optionals is classified universal too - conservative,
' and exact, because universal rules run through TryPhrase itself.
' For each bucketed rule the description its first item would
' NoteFail with is precomputed here, once, so dispatch can simulate
' a skipped rule's near-miss without matching it.
Private Sub BuildDispatchIndex()
    Set mDspBuckets = New Collection
    Set mDspUniversal = New Collection
    mDspN = mPatItems.Count
    If mDspN > 0 Then
        ReDim mDspFailDesc(1 To mDspN)
    End If
    Dim i As Long
    Dim items As Collection
    Dim it As Variant, f As Variant, kv As Variant
    Dim t As String, sn As String, ct As String, ow As String
    Dim keys As Collection
    Dim b As Collection
    Dim universal As Boolean, done As Boolean
    Dim desc As String
    For i = 1 To mDspN
        Set items = mPatItems.Item(i)
        Set keys = New Collection
        universal = False
        done = False
        desc = ""
        For Each it In items
            t = it
            If IsSlotTok(t, sn, ct) Then
                If IsAltCat(ct) Then
                    For Each f In BareSurfaces(ct)
                        DspAddKey keys, CStr(f)
                    Next
                    desc = AltDesc(ct)
                Else
                    universal = True
                End If
                done = True
            ElseIf IsOptTok(t, ow) Then
                ' Free when absent - keep walking: the NEXT item can
                ' also begin the rule.
                For Each f In BareSurfaces(ow)
                    DspAddKey keys, CStr(f)
                Next
            ElseIf InStr(t, "|") > 0 Or InStr(t, "/") > 0 Then
                For Each f In BareSurfaces(t)
                    DspAddKey keys, CStr(f)
                Next
                desc = AltDesc(t)
                done = True
            Else
                DspAddKey keys, t
                desc = "'" & t & "'"
                done = True
            End If
            If done Then Exit For
        Next
        If Not done Then universal = True
        If universal Then
            mDspUniversal.Add i
            mDspFailDesc(i) = ""
        Else
            mDspFailDesc(i) = desc
            For Each kv In keys
                Set b = DspBucketFor("k:" & CStr(kv))
                If b Is Nothing Then
                    Set b = New Collection
                    mDspBuckets.Add b, "k:" & CStr(kv)
                End If
                b.Add i
            Next
        End If
    Next
    mDspValid = True
End Sub

' V7: collect a distinct key - a keyed self-add is the duplicate
' guard (branches like left|left contribute one bucket entry, not
' two, so a bucket list can never carry the same index twice).
Private Sub DspAddKey(keys As Collection, ByVal k As String)
    On Error Resume Next
    keys.Add k, "k:" & k
    On Error GoTo 0
End Sub

' V7: keyed bucket lookup - Nothing when the token heads no rule.
Private Function DspBucketFor(ByVal key As String) As Collection
    On Error Resume Next
    Set DspBucketFor = mDspBuckets.Item(key)
    On Error GoTo 0
End Function

' =====================================================================
'  English expressions -> VLA expression text
'  Precedence (loosest to tightest):
'    joined with / followed by   ->  &
'    plus / minus                ->  + -
'    times / divided by / multiplied by  ->  * /
'    primary: number | "string" | name
'  Each operator level backtracks if the right operand fails, so words
'  like "times" in "Repeat 10 times:" are left for the sentence.
' =====================================================================

Private Function ParseExpr(toks() As String, ByRef pos As Long, ByRef ok As Boolean) As String
    Dim a As String, b As String
    Dim ok2 As Boolean
    Dim sp As Long
    a = ParseSum(toks, pos, ok)
    If Not ok Then Exit Function
    Do
        sp = pos
        If MatchWords(toks, pos, "joined with") Then
            ' matched
        ElseIf MatchWords(toks, pos, "followed by") Then
            ' matched
        Else
            Exit Do
        End If
        b = ParseSum(toks, pos, ok2)
        If Not ok2 Then
            pos = sp
            Exit Do
        End If
        a = "(& " & a & " " & b & ")"
    Loop
    ParseExpr = a
    ok = True
End Function

Private Function ParseSum(toks() As String, ByRef pos As Long, ByRef ok As Boolean) As String
    Dim a As String, b As String
    Dim ok2 As Boolean
    Dim sp As Long
    Dim w As String, op As String
    a = ParseProd(toks, pos, ok)
    If Not ok Then Exit Function
    Do
        w = TokAt(toks, pos)
        If w = "plus" Then
            op = "+"
        ElseIf w = "minus" Then
            op = "-"
        Else
            Exit Do
        End If
        sp = pos
        pos = pos + 1
        b = ParseProd(toks, pos, ok2)
        If Not ok2 Then
            pos = sp
            Exit Do
        End If
        a = "(" & op & " " & a & " " & b & ")"
    Loop
    ParseSum = a
    ok = True
End Function

Private Function ParseProd(toks() As String, ByRef pos As Long, ByRef ok As Boolean) As String
    Dim a As String, b As String
    Dim ok2 As Boolean
    Dim sp As Long
    Dim op As String
    a = ParsePrim(toks, pos, ok)
    If Not ok Then Exit Function
    Do
        sp = pos
        If TokAt(toks, pos) = "times" Then
            op = "*"
            pos = pos + 1
        ElseIf MatchWords(toks, pos, "divided by") Then
            op = "/"
        ElseIf MatchWords(toks, pos, "multiplied by") Then
            op = "*"
        Else
            Exit Do
        End If
        b = ParsePrim(toks, pos, ok2)
        If Not ok2 Then
            pos = sp
            Exit Do
        End If
        a = "(" & op & " " & a & " " & b & ")"
    Loop
    ParseProd = a
    ok = True
End Function

' B6.3: the percent postfix. Any primary followed by % is that value
' divided by 100 - Excel's own reading (15% is 0.15; A1% works in
' formulas too). Handled here, at the primary level, so it binds
' tighter than times/divided (2 times 50% is 1) and composes on
' names and numbers alike; each extra % divides again, as in Excel.
Private Function ParsePrim(toks() As String, ByRef pos As Long, ByRef ok As Boolean) As String
    ParsePrim = ParsePrimCore(toks, pos, ok)
    If Not ok Then Exit Function
    Do While TokAt(toks, pos) = "%" Or TokAt(toks, pos) = "percent"
        ' B7.2: the word "percent" is a synonym for the % postfix,
        ' so dictated sentences work: "10 percent" is 10%.
        pos = pos + 1
        ParsePrim = "(/ " & ParsePrim & " 100)"
    Loop
End Function

Private Function ParsePrimCore(toks() As String, ByRef pos As Long, ByRef ok As Boolean) As String
    Dim t As String
    Dim sp As Long
    Dim cref As String
    Dim okc As Boolean
    Dim n2 As String
    Dim ok2 As Boolean
    t = TokAt(toks, pos)
    ' LX.14: a function phrase, longest first, ahead of any one-word
    ' reading. Once its words match it completes, or it is refused there.
    If TryFunctionPhrase(toks, pos, n2) Then
        ParsePrimCore = n2
        ok = True
        Exit Function
    End If
    If IsNumTok(t) Then
        pos = pos + 1
        ParsePrimCore = t
        ok = True
    ElseIf IsStrTok(t) Then
        pos = pos + 1
        ParsePrimCore = VlaStringLit(Mid$(t, 2))
        ok = True
    ElseIf IsFnWord(mFnOf, t) And TokAt(toks, pos + 1) = "of" Then
        ' "<word> of <value>": binds tightly and composes -
        ' "length of cell B2", "month of today", "day of now". LX.14:
        ' read before a value word, so a program's own "To get sum:" leaves
        ' a vocabulary's "sum of" where it was. No word was ever both
        ' before a vocabulary's word could be masked, so nothing that read
        ' before reads differently.
        sp = pos
        pos = pos + 2
        n2 = ParsePrim(toks, pos, ok2)
        If ok2 Then
            ParsePrimCore = "(" & FnTarget(mFnOf, t) & " " & n2 & ")"
            ok = True
        Else
            pos = sp + 1             ' no operand: the word is a name
            ParsePrimCore = t
            ok = True
        End If
    ElseIf IsFnWord(mFnNullary, t) Then
        pos = pos + 1
        ParsePrimCore = "(" & FnTarget(mFnNullary, t) & ")"
        ok = True
    ElseIf Len(OrdinalWord(t)) > 0 Then
        ' G8: ordinal words, checked only here in the expr grammar,
        ' never at the tokenizer - and only reached once the "<word> of
        ' <value>" check above has already failed. "first" is claimed
        ' by mFnOf's list-accessor idiom (first of found-items ->
        ' vlafirst) ONLY when followed by "of"; that check runs first
        ' and wins whenever "of" is actually there, so "first of X"
        ' never reaches this branch. A shipped pattern-literal rule
        ' ("first {n} letters of") is unaffected regardless - pattern
        ' literals are matched by TryPhrase directly and never pass
        ' through this expr grammar at all. A blanket tokenizer rewrite
        ' the way cardinals get one would have broken both (every
        ' "first" everywhere, unconditionally); scoping the lookup to
        ' this one call site is what makes "Delete the third row." (and
        ' any other {n:expr}-slotted rule) get transparent ordinal
        ' support without touching either.
        pos = pos + 1
        ParsePrimCore = OrdinalWord(t)
        ok = True
    ElseIf (IsUsingFn(t) And TokAt(toks, pos + 1) = "using") _
        Or (t = "get" And IsUsingFn(TokAt(toks, pos + 1)) And TokAt(toks, pos + 2) = "using") Then
        ' B6: a using-style value action call - named arguments, in
        ' any order, omitted ones taking their defaults via VBA named
        ' arguments. "get" is optional sugar. The recorded and-
        ' collision resolves by PARAMETER LOOKAHEAD: after "and", a
        ' known parameter name followed by "of" continues the
        ' argument list; anything else hands the "and" back to the
        ' condition. Unknown and missing-required parameters are
        ' refused here, at Check, with the parameter list named -
        ' before VBA could ever object obscurely.
        If t = "get" Then
            pos = pos + 1
            t = TokAt(toks, pos)
        End If
        Dim fnPos As Long
        fnPos = pos
        Claim "a value call: '" & t & " using ...'"
        pos = pos + 2                        ' the name and "using"
        Dim pNames As Collection, pReq As Collection
        Dim fOk As Boolean
        Set pNames = CollGet(mFnUsingNames, VLA_Identity.Fold(t), fOk)
        Set pReq = CollGet(mFnUsingReq, VLA_Identity.Fold(t), fOk)
        Dim kwArgs As String
        Dim seen As New Collection
        Dim aName As String
        Do
            aName = ExpectWord(toks, pos, "a parameter name after 'using'")
            If Not InParamList(pNames, aName) Then
                VLA_Messages.RaiseMsg "english-action-unknown-param", "action", t, "param", aName, "list", JoinParamNames(pNames), "loc", LineTag(pos - 1)
            End If
            If CollHasKey(seen, VLA_Identity.Fold(aName)) Then
                VLA_Messages.RaiseMsg "english-param-given-twice", "param", aName, "action", t, "loc", LineTag(pos - 1)
            End If
            seen.Add "1", VLA_Identity.Fold(aName)
            ExpectWordIs toks, pos, "of"
            kwArgs = kwArgs & " :" & aName & " " & ParseExprReq(toks, pos)
            ' Parameter lookahead: does this "and" continue the call?
            If TokAt(toks, pos) = "and" _
               And InParamList(pNames, TokAt(toks, pos + 1)) _
               And TokAt(toks, pos + 2) = "of" Then
                pos = pos + 1
            Else
                Exit Do
            End If
        Loop
        ' Every required parameter must have been supplied.
        Dim ri As Long
        For ri = 1 To pNames.Count
            If pReq.Item(ri) = "1" And Not CollHasKey(seen, CStr(pNames.Item(ri))) Then
                VLA_Messages.RaiseMsg "english-call-missing-required-param", "action", t, "param", pNames.Item(ri), "list", JoinParamNames(pNames), "loc", LineTag(fnPos)
            End If
        Next
        ParsePrimCore = "(" & t & kwArgs & ")"
        ok = True
        Exit Function

    ElseIf t = "problem" And mInRecovery Then
        ' B7: inside an "If that fails:" paragraph, "the problem" is
        ' what went wrong ("the" is a noise word, so the token is just
        ' "problem"). Elsewhere, problem stays an ordinary name.
        pos = pos + 1
        ParsePrimCore = "vla-problem"
        ok = True
        Exit Function
    ElseIf t = "item" Then
        ' B7: "item <n> of <list>" fetches an element (lists and
        ' ranges alike, via VlaItem). Falls back to the plain name
        ' when the shape does not follow, so variables named item
        ' keep working.
        sp = pos
        pos = pos + 1
        n2 = ParseExpr(toks, pos, ok2)
        If ok2 And TokAt(toks, pos) = "of" Then
            pos = pos + 1
            cref = ParsePrim(toks, pos, okc)
            If okc Then
                ParsePrimCore = "(vlaitem " & cref & " " & n2 & ")"
                ok = True
                Exit Function
            End If
        End If
        pos = sp + 1
        ParsePrimCore = t
        ok = True
        Exit Function
    ElseIf t = "cell" Or (t = "value" And TokAt(toks, pos + 1) = "in") Then
        ' Cell references are values: "cell B2" and
        ' "cell in column C row k" work anywhere an expression does.
        ' B5.2: "value in column ..." / "value in cell B2" are the
        ' honest synonyms - 5 is the VALUE in the cell, not the cell -
        ' so conditions read as written. Cell = the place (Put/Clear
        ' keep it); value = what is in it. The word "value" only takes
        ' this reading when "in" follows, so variables named value are
        ' untouched.
        sp = pos
        pos = pos + 1
        If TokAt(toks, pos) = "in" Then
            pos = pos + 1
            If t = "value" And TokAt(toks, pos) = "cell" Then
                pos = pos + 1
                cref = ReadTextRef(toks, pos, okc)
                If okc Then
                    ParsePrimCore = "(range " & cref & ")"
                    ok = True
                    Exit Function
                End If
            ElseIf TokAt(toks, pos) = "column" Then
                pos = pos + 1
                If TokAt(toks, pos) = "number" Then
                    ' B5: "cell in column number <expr> row <expr>" -
                    ' the column chosen by the program, as everywhere
                    ' else "column number" already worked in sentence
                    ' forms; this branch makes it a VALUE too, so it
                    ' composes in conditions and arithmetic.
                    pos = pos + 1
                    cref = ParseExpr(toks, pos, okc)
                Else
                    cref = ReadTextRef(toks, pos, okc)
                End If
                If okc Then
                    If TokAt(toks, pos) = "row" Then
                        pos = pos + 1
                        n2 = ParseExpr(toks, pos, ok2)
                        If ok2 Then
                            ParsePrimCore = "(cells " & n2 & " " & cref & ")"
                            ok = True
                            Exit Function
                        End If
                    End If
                End If
            End If
        ElseIf t = "cell" Then
            cref = ReadTextRef(toks, pos, okc)
            If okc Then
                ParsePrimCore = "(range " & cref & ")"
                ok = True
                Exit Function
            End If
        End If
        pos = sp + 1                 ' no reference followed: the word is a name
        ParsePrimCore = t
        ok = True
    ElseIf Len(WordAt(toks, pos)) > 0 Then
        If InStr(t, ":") > 0 Then
            ok = False               ' bare ranges belong in reference slots
        ElseIf IsDictName(t) And TokAt(toks, pos + 1) = "for" Then
            ' V3: the keyed read - "<lookup> for <key>" is a value
            ' anywhere an expression goes, conditions included:
            ' "Set p to prices for part-code.", "If prices for code
            ' is greater than 5, ...". Scoped HARD to names declared
            ' by "Create a lookup called ..." in this program, so
            ' "for" stays inert in every other expression and no
            ' vocabulary rule's greediness changes. The key binds
            ' tightly (a primary), like "length of" - compound keys
            ' get computed into a name first - so keyed reads chain
            ' in arithmetic: "prices for a plus prices for b" is a
            ' sum of two reads. A miss is a loud step error naming
            ' the key (VlaDictGet), the form-79 lookup precedent.
            sp = pos
            pos = pos + 2
            n2 = ParsePrim(toks, pos, ok2)
            If ok2 Then
                ParsePrimCore = "(vladictget " & t & " " & n2 & ")"
                ok = True
            Else
                pos = sp + 1         ' no key followed: the word is a name
                ParsePrimCore = t
                ok = True
            End If
        Else
            pos = pos + 1
            ' G-PARAPHRASE: a word shaped like a cell is the cell, read as
            ' "cell B2" is read. No name has that shape (CheckName refuses
            ' each one where it is made), so no word a program names is
            ' read differently.
            ' AXM.2: and so is a cell said with its sheet as Excel says
            ' it, Summary!B9, which is a cell where a place is named.
            If IsCellSaidBare(t) Then
                ParsePrimCore = "(range " & VlaStringLit(t) & ")"
            Else
                ParsePrimCore = t
            End If
            ok = True
        End If
    Else
        ok = False
    End If
End Function

' V3: is this word a lookup declared by the current translation?
' Total on any state (Nothing-safe) - direct ParseStmt callers
' (vocab tests, Explain) run without EnglishToVla's init.
Private Function IsDictName(ByVal w As String) As Boolean
    If mDictNames Is Nothing Then Exit Function
    IsDictName = CollHasKey(mDictNames, w)
End Function

' One reference token (quoted, bare word, or number) as a VBA string
' literal - the :text slot's acceptance rule, reusable in expressions.
' G-PARAPHRASE: is the word at p a range said with no word before it,
' "B2:B10" or "B2"? A bare word of the shape a range's slot takes; a
' quoted text is a text.
Private Function RangeSaidBare(toks() As String, ByVal p As Long) As Boolean
    If Len(WordAt(toks, p)) = 0 Then Exit Function
    RangeSaidBare = RefShapeOk("range", TokAt(toks, p))
End Function

Private Function ReadTextRef(toks() As String, ByRef pos As Long, ByRef ok As Boolean) As String
    Dim t As String
    t = TokAt(toks, pos)
    If IsStrTok(t) Then
        ReadTextRef = VlaStringLit(Mid$(t, 2))
        pos = pos + 1
        ok = True
    ElseIf IsNumTok(t) Or IsWordTok(t) Then
        ReadTextRef = VlaStringLit(t)
        pos = pos + 1
        ok = True
    Else
        ok = False
    End If
End Function

Private Sub PushLoop(ByVal kind As String)
    If mLoopStack Is Nothing Then Set mLoopStack = New Collection
    mLoopStack.Add kind
End Sub

Private Sub PopLoop()
    If mLoopStack Is Nothing Then Exit Sub
    If mLoopStack.Count > 0 Then mLoopStack.Remove mLoopStack.Count
End Sub

Private Function CurrentLoop() As String
    If mLoopStack Is Nothing Then Exit Function
    If mLoopStack.Count = 0 Then Exit Function
    CurrentLoop = mLoopStack.Item(mLoopStack.Count)
End Function

Private Function ParseExprReq(toks() As String, ByRef pos As Long) As String
    Dim ok As Boolean
    ParseExprReq = ParseExpr(toks, pos, ok)
    If Not ok Then VLA_Messages.RaiseMsg "english-expected-value", "context", SentenceContext(toks, pos)
End Function

' =====================================================================
'  G-PROLOG: the `conditions` sub-grammar
' =====================================================================
' SD-16's 2026-09-11 precision amendment names this the THIRD built-in
' sub-grammar, beside expr and cond, and holds it to more than either of
' them: `conditions` is REGULAR. Five fixed condition shapes joined by
' `and`, each named by its own tokens, with no nesting, no parentheses,
' no pronouns and single terms as operands. It lives in the engine and
' can never be written in a phrasebook; its whole slot is one opaque
' placeholder to the shadow audit, exactly as cond's already is.
'
'   Conditions := Condition ( Sep Condition )*
'   Sep        := ","? "and"                (at least one of the two)
'   Condition  := "not"? ( TableRow | Relation | Set | Comparison )
'   TableRow   := <table> "lists" Column ( Sep Column )*
'   Column     := Operand "as" <header>
'   Relation   := Operand <rel> Operand ( "directly" "or" "not" )?   (slice 3)
'   Set        := <role> "is" <set>
'   Comparison := <role> "is" Op ( <role> | <number> )
'   Op         := "at least" | "at most" | "greater than" | "less than"
'   Operand    := <role> | <constant>
'   Constant   := <quoted text> | <number>
'
' WHERE "the" WENT. A writer says "the person", and the grammar above has
' no "the" in it: EnTokenize drops "the" (and "please") from every
' sentence before any rule sees it (IsDroppedWord), so this sub-grammar
' reads the token stream the engine actually produces. The first draft
' required "the" before every role, passed a transliteration whose own
' tokenizer kept the word, and refused to load live - the vocabulary's
' own test-success line was the first real sentence it ever saw. "Staff
' lists the person as Name" and "Staff lists person as Name" are one
' sentence, which is the dropped-word rule's whole point.
'
' ROLE NOUNS ARE THE VARIABLES. "the person" becomes Person, and the
' same noun is the same variable, which is how a join is said. The fold
' has already happened - every bare word in a sentence is folded - so
' the only work is raising the first letter, and that is done by CODE
' POINT rather than with UCase$: a locale that raises "i" to a dotted
' capital would mint a different variable on a different machine, and
' SD-8 says identity never depends on a locale.
'
' CONSTANTS STAND WHERE ROLES DO, AND THERE IS NO "=" (G-PROLOG slice 2,
' the owner's call). A quoted text or a bare number may fill a Table
' row's column, either side of a relation, or the right of a comparison:
' "Roster lists the person as Name and "Ops" as Dept", "the person
' reports-to "Alice"", "the amount is greater than 10000". Measured in
' both engines before this was decided, every one of those agreed, while
' every spelling of equality did not: (= Dept "Ops") written before its
' Table row is refused by DATALOG's order rule and answered by PROLOG;
' (= L "3") answers in DATALOG and refuses in PROLOG; (== ...) is an
' undefined predicate to DATALOG. So "the dept is "Ops"" refuses by name
' and teaches the column spelling instead, and a comparison refuses
' quoted text (PROLOG's arithmetic cannot compare it; DATALOG would, by
' spelling). A constant is TYPED by how it was written - TakeConstant.
'
' THE TWO DECISIONS THAT NEED A WINDOW, each exactly the width of the
' shape it recognizes. Which shape a condition is: its SECOND token
' decides - "lists" makes a Table row, "is" a set or a comparison,
' anything else a relation. And after a Table row's column, whether a
' separator continues the column list or begins a new condition, since
' the two spellings start alike: ", and level as Level" is another
' column, ", and level is at least min" a comparison, so the parser
' reads <operand> "as". Neither window looks past the shape it is
' matching, so this stays one deterministic left-to-right scan with no
' backtracking, and the language stays regular.
'
' WHERE A FAILURE GOES, and why the two kinds differ. A SYNTAX failure
' sets ok = False and touches nothing, exactly as ParseExpr and
' ParseCond do, so the slot falls through to the ordinary near-miss
' machinery and the writer gets "I understood '...' - then expected X
' but found Y". A SEMANTIC failure - a role nothing binds, a relation
' named with one of the grammar's own words - RAISES by name instead:
' by then the sentence has matched and what the writer meant is known,
' and "expected a condition" would point at the wrong place entirely.
' These are the lessons the parser can give at Check because it owns
' this sub-grammar (G-PROLOG's own entry).
'
' A NEGATED TABLE ROW IS ALWAYS WRITTEN THROUGH A GENERATED PROJECTION
' RULE. DATALOG turns a keyed atom's unmentioned column into a fresh
' anonymous variable (its own DATALOG.5 header), and a fresh variable
' inside `not` can never be bound by anything earlier, so DATALOG
' refuses the rule - naming a column the writer never typed. The
' sentence is compiled with no workbook in hand, so the column count
' cannot be known here; the projection rule is therefore unconditional,
' and it is what the corpus's own KB1 writes by hand (on-leave-for).
' The rule is named from its own CONTENT - the table and the columns it
' reads - never from an ordinal: two sentences in one rules range would
' give one name to two different rules, and `not` would then be asking
' about the wrong thing. A CONSTANT in a negated row goes in the CALL,
' never into the rule: "not Leave lists the person as Name and "Night"
' as Shift" writes (not (vla-not-leave-name-shift Person "Night")) over
' the same all-variable rule. Written into the rule instead, "Night" and
' "Day" would be two different rules under one name - the injectivity
' hole this section's names were already closed against. Such a rule's
' variables are its columns' (Shift from "shift"), which cannot collide,
' since a row's headers are already distinct.
'
' NAMES A READER CAN REDO BY HAND, AND ONLY ONE WAY (the owner's gensym
' question, 2026-09-13). Content alone was not enough: the parts are
' joined with "-", and "-" is a legal character INSIDE a word, so the
' headers [needs-by, shift] and [needs, by-shift] gave one name to two
' different rules. A "-" inside a part is therefore written "--", and a
' single "-" only ever separates parts (EscapeNamePart) - unambiguous by
' construction and still derivable with a pencil. And each generator
' owns a prefix: vla-not- here, vla-ask- for a question's narrowing rule,
' while nothing a writer types may start with vla- at all
' (RefuseGeneratedPrefix). Deterministic names are only safe to use where
' gensym would have been if their namespaces can never meet each other,
' or meet a writer's.
'
' namesOut and boundOut are for the clause sub-grammar (ParseClause): the
' relation and set names the conditions read, which the Check-time range
' lint walks, and the roles they bind positively, which a rule's head
' roles are checked against. Either may be Nothing. G-PROLOG slice 3:
' tablesOut receives the tables its Table rows read, and firstRel the
' relation or set its FIRST condition names when that condition is positive
' ("" otherwise) - the self-name and left-recursion checks' inputs.
Private Function ParseConditions(toks() As String, ByRef pos As Long, _
                                 ByRef preRules As String, ByRef ok As Boolean, _
                                 Optional ByVal namesOut As Collection, _
                                 Optional ByVal boundOut As Collection, _
                                 Optional ByVal tablesOut As Collection, _
                                 Optional ByRef firstRel As String = "", _
                                 Optional ByVal preSeenIn As Collection) As String
    Dim goals As String
    Dim pre As String
    Dim preSeen As Collection
    Dim posRoles As Collection
    Dim allRoles As Collection
    Dim p As Long
    Dim negated As Boolean
    Dim goal As String
    Dim isRow As Boolean
    Dim rowTable As String, rowHeaders As String, rowArgs As String
    Dim rowProjVars As String, rowProjBody As String
    Dim q As Long
    Dim sawSep As Boolean
    Dim projName As String
    Dim rv As Variant
    Dim condIndex As Long
    Dim condKind As String
    Dim condName As String
    Dim condClosure As Boolean
    Dim closureNm As String

    ok = False
    preRules = ""
    ' G-PROLOG slice 5: the branches of one "otherwise" sentence share one
    ' record, so a projection or closure two branches need is written once.
    If preSeenIn Is Nothing Then
        Set preSeen = New Collection
    Else
        Set preSeen = preSeenIn
    End If
    Set posRoles = New Collection
    Set allRoles = New Collection
    p = pos
    firstRel = ""

    Do
        condIndex = condIndex + 1
        negated = False
        If TokAt(toks, p) = "not" Then
            negated = True
            p = p + 1
        End If

        isRow = False
        rowTable = ""
        rowHeaders = ""
        rowArgs = ""
        rowProjVars = ""
        rowProjBody = ""
        If TokAt(toks, p + 1) = "lists" Then
            goal = ParseOneTableRow(toks, p, negated, posRoles, allRoles, _
                                    rowTable, rowHeaders, rowArgs, rowProjVars, rowProjBody, ok)
            If Not ok Then Exit Function
            isRow = True
            ' G-PROLOG slice 3: "directly or not" follows a relation, never a row.
            If AtDirectlyOrNot(toks, p) Then
                VLA_Messages.RaiseMsg "english-conditions-closure-needs-relation", "shape", "a table row"
            End If
            NoteName tablesOut, rowTable
        Else
            goal = ParseOneRoleCondition(toks, p, negated, posRoles, allRoles, namesOut, _
                                         condKind, condName, condClosure, ok)
            If Not ok Then Exit Function
            ' G-PROLOG slice 3: a closure's two generated rules are written once
            ' per cell, beside any projection rules (this module's slice-3 section).
            If condClosure Then
                closureNm = ClosureName(condName)
                If Not CollHasKey(preSeen, closureNm) Then
                    preSeen.Add True, closureNm
                    pre = pre & ClosureRules(condName)
                End If
            End If
            If condIndex = 1 And Not negated Then
                If condKind = "relation" Or condKind = "set" Then firstRel = condName
            End If
        End If

        If negated Then
            If isRow Then
                projName = "vla-not-" & EscapeNamePart(rowTable) & "-" & rowHeaders
                If Not CollHasKey(preSeen, projName) Then
                    preSeen.Add True, projName
                    pre = pre & "(rule (" & projName & " " & rowProjVars & ") " & rowProjBody & ") "
                End If
                goal = "(" & projName & " " & rowArgs & ")"
            End If
            goal = "(not " & goal & ")"
        End If
        If Len(goals) > 0 Then goals = goals & " "
        goals = goals & goal

        ' G-PROLOG slice 5: ", otherwise" ends this branch's conditions, and
        ' the clause reads the next branch.
        If OtherwiseWidth(toks, p) > 0 Then Exit Do
        q = p
        sawSep = False
        If TokAt(toks, q) = "," Then
            q = q + 1
            sawSep = True
        End If
        If TokAt(toks, q) = "and" Then
            q = q + 1
            sawSep = True
        End If
        If Not sawSep Then Exit Do
        p = q
    Loop

    ' DATALOG's safety rule, and PROLOG's silently wrong answer, said as
    ' a sentence. A role that is only ever negated or only ever compared
    ' is bound by nothing: DATALOG refuses such a rule in its own words
    ' about a variable the writer never saw, and PROLOG quietly answers
    ' from an unbound variable. Caught here, where the role noun the
    ' writer actually typed can be named back to them.
    For Each rv In CollKeysOf(allRoles)
        If Not CollHasKey(posRoles, CStr(rv)) Then
            VLA_Messages.RaiseMsg "english-conditions-unbound-role", _
                "role", LCase$(CStr(rv))
        End If
    Next rv

    If Not boundOut Is Nothing Then
        For Each rv In CollKeysOf(posRoles)
            If Not CollHasKey(boundOut, CStr(rv)) Then boundOut.Add CStr(rv), CStr(rv)
        Next rv
    End If

    pos = p
    preRules = pre
    ParseConditions = goals
    ok = True
End Function

' "<operand> ..." - a relation, a set, or a comparison. The token after
' the first operand decides, and it decides on the token itself, never on
' a guess: "is" opens a set or a comparison, anything else is a relation.
' A constant may begin a relation, but a set or a comparison is always
' said about a role. (The writer's "the" never arrives - see this
' section's header.)
Private Function ParseOneRoleCondition(toks() As String, ByRef p As Long, ByVal negated As Boolean, _
                                       posRoles As Collection, allRoles As Collection, _
                                       ByVal namesOut As Collection, ByRef condKind As String, _
                                       ByRef condName As String, ByRef isClosure As Boolean, _
                                       ByRef ok As Boolean) As String
    Dim v1 As String, v2 As String
    Dim v1IsRole As Boolean, v2IsRole As Boolean
    Dim nm As String
    Dim a As String, b As String, t As String
    Dim op As String
    Dim swapped As Boolean
    Dim tt As String
    Dim ttWidth As Long

    ok = False
    condKind = ""
    condName = ""
    isClosure = False
    If Not TakeOperand(toks, p, allRoles, v1, v1IsRole) Then Exit Function

    ' G-PROLOG slice 5: "contains", or "starts" or "ends" before "with", is a
    ' text test, which checks two values and binds neither.
    tt = TextTestAt(toks, p, ttWidth)
    If Len(tt) > 0 Then
        If Not v1IsRole Then Exit Function
        p = p + ttWidth
        ParseOneRoleCondition = ParseTextTestRest(toks, p, allRoles, tt, v1, ok)
        If ok Then condKind = "text"
        Exit Function
    End If

    If TokAt(toks, p) <> "is" Then
        ' a relation: <operand> <relation> <operand>
        nm = WordAt(toks, p)
        If Len(nm) = 0 Then Exit Function
        RefuseGrammarWordAsName nm
        p = p + 1
        If Not TakeOperand(toks, p, allRoles, v2, v2IsRole) Then Exit Function
        If Not negated Then
            If v1IsRole Then NoteRoleBound posRoles, v1
            If v2IsRole Then NoteRoleBound posRoles, v2
        End If
        NoteName namesOut, nm
        condKind = "relation"
        condName = nm
        ' G-PROLOG slice 3: "directly or not" after the second operand asks for
        ' one step or more along the relation, through its generated closure.
        If AtDirectlyOrNot(toks, p) Then
            p = p + 3
            isClosure = True
            ParseOneRoleCondition = "(" & ClosureName(nm) & " " & v1 & " " & v2 & ")"
        Else
            ParseOneRoleCondition = "(" & nm & " " & v1 & " " & v2 & ")"
        End If
        ok = True
        Exit Function
    End If

    If Not v1IsRole Then Exit Function
    p = p + 1                                  ' "is"
    a = TokAt(toks, p)
    b = TokAt(toks, p + 1)
    op = ""
    swapped = False
    ' cond's own words for the comparisons. Only >, < and >= reach the
    ' cell: the shared PROLOG/DATALOG subset has no <=, so "at most" is
    ' written as a swapped >= rather than as an operator one engine
    ' spells =< and the other <=.
    If a = "at" And b = "least" Then
        op = ">="
        p = p + 2
    ElseIf a = "at" And b = "most" Then
        op = ">="
        swapped = True
        p = p + 2
    ElseIf a = "greater" And b = "than" Then
        op = ">"
        p = p + 2
    ElseIf a = "less" And b = "than" Then
        op = "<"
        p = p + 2
    End If

    If Len(op) > 0 Then
        ' A comparison's right side is a role or a NUMBER. Quoted text is
        ' refused by name: PROLOG's arithmetic cannot compare it and
        ' DATALOG would compare it by spelling, so one cell would answer
        ' two ways. A quoted numeral reaches TakeConstant's own refusal.
        t = TokAt(toks, p)
        If IsStrTok(t) Then
            If Not IsCanonicalNumeral(Mid$(t, 2)) Then
                VLA_Messages.RaiseMsg "english-conditions-compare-needs-number", _
                    "role", LCase$(v1), "text", Mid$(t, 2)
            End If
        End If
        If Not TakeOperand(toks, p, allRoles, v2, v2IsRole) Then Exit Function
        If AtDirectlyOrNot(toks, p) Then
            VLA_Messages.RaiseMsg "english-conditions-closure-needs-relation", "shape", "a comparison"
        End If
        condKind = "comparison"
        If swapped Then
            ParseOneRoleCondition = "(" & op & " " & v2 & " " & v1 & ")"
        Else
            ParseOneRoleCondition = "(" & op & " " & v1 & " " & v2 & ")"
        End If
        ok = True
        Exit Function
    End If

    ' "the dept is "Ops"" - equality with a constant, which this grammar
    ' does not write (this section's header has the measurements). Refused
    ' by name, and taught: the value belongs where the role is read.
    t = TokAt(toks, p)
    If IsConstantTok(t) Then
        VLA_Messages.RaiseMsg "english-conditions-equality-constant", _
            "role", LCase$(v1), "value", ConstantAsWritten(t)
    End If

    ' a set: <role> is <set>
    nm = WordAt(toks, p)
    If Len(nm) = 0 Then Exit Function
    RefuseGrammarWordAsName nm
    p = p + 1
    If AtDirectlyOrNot(toks, p) Then
        VLA_Messages.RaiseMsg "english-conditions-closure-needs-relation", "shape", "a set"
    End If
    If Not negated Then NoteRoleBound posRoles, v1
    NoteName namesOut, nm
    condKind = "set"
    condName = nm
    ParseOneRoleCondition = "(" & nm & " " & v1 & ")"
    ok = True
End Function

' "<Table> lists <operand> as <Header>, ... and <operand> as <Header>"
' The header is the column as typed (folded, the way DATALOG folds its
' own header names) and the operand is the writer's noun or a constant.
' outArgs is what a negated row's CALL passes; outProjVars and
' outProjBody are its projection rule's head variables and body, which
' are the row itself unless a column holds a constant - see this
' section's header on why a constant never goes into the rule.
Private Function ParseOneTableRow(toks() As String, ByRef p As Long, ByVal negated As Boolean, _
                                  posRoles As Collection, allRoles As Collection, _
                                  ByRef outTable As String, ByRef outHeaders As String, _
                                  ByRef outArgs As String, ByRef outProjVars As String, _
                                  ByRef outProjBody As String, ByRef ok As Boolean) As String
    Dim tbl As String
    Dim pairs As String
    Dim term As String
    Dim isRole As Boolean
    Dim hdr As String
    Dim headerVars As String, headerPairs As String
    Dim anyConstant As Boolean
    Dim q As Long
    Dim windowOk As Boolean

    ok = False
    tbl = WordAt(toks, p)
    If Len(tbl) = 0 Then Exit Function
    p = p + 1
    If TokAt(toks, p) <> "lists" Then Exit Function
    p = p + 1

    Do
        If Not TakeOperand(toks, p, allRoles, term, isRole) Then Exit Function
        If TokAt(toks, p) <> "as" Then Exit Function
        p = p + 1
        hdr = WordAt(toks, p)
        If Len(hdr) = 0 Then Exit Function
        p = p + 1
        If Len(pairs) > 0 Then pairs = pairs & " "
        pairs = pairs & "(" & hdr & " " & term & ")"
        If Len(outHeaders) > 0 Then outHeaders = outHeaders & "-"
        outHeaders = outHeaders & EscapeNamePart(hdr)
        If Len(outArgs) > 0 Then outArgs = outArgs & " "
        outArgs = outArgs & term
        If Len(headerVars) > 0 Then headerVars = headerVars & " "
        headerVars = headerVars & RoleToVarName(hdr)
        If Len(headerPairs) > 0 Then headerPairs = headerPairs & " "
        headerPairs = headerPairs & "(" & hdr & " " & RoleToVarName(hdr) & ")"
        If isRole Then
            If Not negated Then NoteRoleBound posRoles, term
        Else
            anyConstant = True
        End If

        ' Another column, or the end of the row? See this section's own
        ' header note on the <operand> "as" window.
        q = p
        If TokAt(toks, q) = "," Then q = q + 1
        If TokAt(toks, q) = "and" Then q = q + 1
        If q = p Then Exit Do
        windowOk = (Len(WordAt(toks, q)) > 0) Or IsConstantTok(TokAt(toks, q))
        If windowOk Then windowOk = (TokAt(toks, q + 1) = "as")
        If Not windowOk Then Exit Do
        p = q
    Loop

    outTable = tbl
    ParseOneTableRow = "(" & tbl & " " & pairs & ")"
    If anyConstant Then
        outProjVars = headerVars
        outProjBody = "(" & tbl & " " & headerPairs & ")"
    Else
        outProjVars = outArgs
        outProjBody = ParseOneTableRow
    End If
    ok = True
End Function

' An operand: a role noun (its variable, recorded as seen) or a typed
' constant. False, with nothing consumed, when the token is neither.
Private Function TakeOperand(toks() As String, ByRef p As Long, allRoles As Collection, _
                             ByRef term As String, ByRef isRole As Boolean) As Boolean
    term = TakeRoleVar(toks, p, allRoles)
    If Len(term) > 0 Then
        isRole = True
        TakeOperand = True
        Exit Function
    End If
    isRole = False
    TakeOperand = TakeConstant(toks, p, term)
End Function

' The role noun at p -> its variable, recorded as seen. Empty when the
' token is not a word, which every caller reads as a syntax failure.
Private Function TakeRoleVar(toks() As String, ByRef p As Long, allRoles As Collection) As String
    Dim w As String
    Dim v As String
    w = WordAt(toks, p)
    If Len(w) = 0 Then Exit Function
    v = RoleToVarName(w)
    If Not CollHasKey(allRoles, v) Then allRoles.Add v, v
    p = p + 1
    TakeRoleVar = v
End Function

' The folded role noun with its first ASCII letter raised - by code
' point, never UCase$ (SD-8: identity never depends on a locale).
Private Function RoleToVarName(ByVal w As String) As String
    Dim c As Long
    If Len(w) = 0 Then Exit Function
    c = AscW(Left$(w, 1))
    If c >= 97 And c <= 122 Then
        RoleToVarName = ChrW$(c - 32) & Mid$(w, 2)
    Else
        RoleToVarName = w
    End If
End Function

' Stores the name as its own value, so CollKeysOf can hand the bound
' roles back to a caller that asked for them (boundOut).
Private Sub NoteRoleBound(posRoles As Collection, ByVal v As String)
    If Not CollHasKey(posRoles, v) Then posRoles.Add v, v
End Sub

Private Sub NoteName(ByVal names As Collection, ByVal nm As String)
    If names Is Nothing Then Exit Sub
    If Not CollHasKey(names, nm) Then names.Add nm, nm
End Sub

' A relation or a set may not be named with one of this sub-grammar's
' own words: the sentence would still parse, and would then mean
' something the writer did not say. ("the" is not listed: the tokenizer
' drops it before any name could be read.)
Private Sub RefuseGrammarWordAsName(ByVal nm As String)
    If IsConditionsGrammarWord(nm) Then
        VLA_Messages.RaiseMsg "english-conditions-reserved-name", "name", nm
    End If
    RefuseGeneratedPrefix nm
End Sub

Private Function IsConditionsGrammarWord(ByVal nm As String) As Boolean
    Select Case nm
        Case "is", "as", "lists", "not", "and", "if", "alone", "contains"
            IsConditionsGrammarWord = True
    End Select
End Function

' vla- is where the rules Frazaro writes for itself live - vla-ask- for a
' question's narrowing rule, vla-not- for a negated row's projection - so
' a relation or set the writer names may never start with it: a same-
' arity collision would merge the writer's clauses with a generated rule
' and change an answer without a word. Names arrive folded, so VLA- and
' vla- are one case.
Private Sub RefuseGeneratedPrefix(ByVal nm As String)
    Dim suggest As String
    If Left$(nm, 4) <> "vla-" Then Exit Sub
    suggest = Mid$(nm, 5)
    If Len(suggest) = 0 Then suggest = "can-cover"
    VLA_Messages.RaiseMsg "english-conditions-reserved-prefix", "name", nm, "suggest", suggest
End Sub

' One part of a generated name, with each "-" inside it doubled, so a
' single "-" in the finished name only ever separates two parts. See
' this section's header note on names a reader can redo by hand.
Private Function EscapeNamePart(ByVal part As String) As String
    EscapeNamePart = Replace(part, "-", "--")
End Function

' A Collection keyed by name has no key enumerator, and the values here
' ARE the names, so the roles collection stores its own key as its value
' and this hands them back in insertion order - the order the writer
' typed them, which is the order the refusal should name them in.
Private Function CollKeysOf(c As Collection) As Collection
    Dim outc As Collection
    Dim v As Variant
    Set outc = New Collection
    For Each v In c
        outc.Add v
    Next v
    Set CollKeysOf = outc
End Function

' =====================================================================
'  G-PROLOG slice 2: constants, the clause, and the question
' =====================================================================
' Two more built-in sub-grammars under SD-16's amendment, both regular,
' both one opaque placeholder to the shadow audit, and both the owner's
' calls while scoping slice 2 (2026-09-13).
'
' A CONSTANT IS TYPED BY HOW IT WAS WRITTEN. A quoted token is text and
' is written quoted; a number token is a number and is written bare.
' Measured before this was decided: slice 1's question templates quoted
' EVERY constant, so "whether "Ann" has-level 3" wrote "3", and PROLOG -
' where a text cell keeps its quote marker and a number cell does not -
' answered FALSE with nothing to warn anyone, while the same question as
' WHO answered Ann in DATALOG, which strips the marker. A fact carrying
' "10000" joined to a Table's 10000 split the same way. So a quoted
' numeral is refused by name (TakeConstant): writing it bare is the one
' spelling both engines read alike. "Numeral" means canonical - "3",
' "2.5", "-4" - since "007" and "1.50" are the shapes a text CODE takes.
'
' THE CLAUSE is everything after "that" in a rule or a fact sentence:
'
'   Clause   := Operand ( "is" [a|an] <set> | <rel> Operand ) ( "if" Conditions )?
'   Operand  := [a|an] <role> | <constant>
'
' Its shape is decided by its own tokens: "is" after the first operand
' makes a set, anything else a relation; "if" opens conditions, and with
' no "if" the clause is a FACT, whose operands must all be constants. One
' slot for all four head shapes and the fact is the owner's call, made
' because only a sub-grammar that sees the head and the body together
' can refuse a head role no condition binds: measured, "a person
' can-cover a shift if Staff lists the person as Name" was refused by
' DATALOG (naming a variable, Shift) and answered TRUE by PROLOG for
' "Bob" and any shift at all. A relation is one hyphenated word; declared
' multi-word relations are G-RELATIONS', the owner's call.
'
' THE QUESTION is everything between "show in cell ..." and "by applying":
'
'   Question := "whether" <constant> Predicate
'             | Unknown Predicate
'             | Unknown <constant> <rel>          (the object asked first)
'   Predicate := "is" [a|an] <set> | <rel> ( <constant> | Unknown )
'   Unknown  := "who" | "what" | "which" <noun>
'
' Its SHAPE routes it, decision 5 made literal: no unknown ("whether") is
' a ground TRUE/FALSE - which went to PROLOG until slice 3 and now goes to
' DATALOG as one ground atom (DATALOG.9; the slice-3 section below has
' why) - and one or two unknowns go to
' DATALOG through a narrowing rule, vla-ask-<relation>, whose head is the
' unknowns in argument order. The answer's headers are the question's
' own words - Who, What, or the noun after "which" - and never the rules'
' role nouns: measured, a direct query takes its headers from whichever
' rule cell comes first, and Col1|Col2 when only facts define the
' relation. The slot binds the program text already doubled for Excel's
' string literal, because only this sub-grammar knows where a typed
' constant's quotes are - and doubling EVERY quote is also what stops a
' quote inside a constant from ending the formula's string early.
'
' THE RANGE LINT ("or" by repetition, the owner's call). A second rule
' sentence with the same head is Prolog's own "or", and a question whose
' rules range holds one of those cells but not the other answers from
' part of the relation, silently, in both engines - measured: FALSE in
' PROLOG where TRUE was right. Neither engine can see it, because the
' relation IS defined. This sub-grammar can, within one program: each
' clause sentence records its cell, its head relation and the relations
' its conditions read; each question records its range; and after the
' whole program has translated, ValidateQuestionRanges refuses a question
' whose range splits any relation it can reach. Named limit: rules typed
' by hand, or written by another program, are invisible to it, and so is
' a cell or range it cannot place (sheet-qualified, or a quoted name).

' A constant at p: a quoted token (text, written quoted) or a number
' token (written bare). False, with nothing consumed, when it is neither.
Private Function TakeConstant(toks() As String, ByRef p As Long, ByRef termText As String) As Boolean
    Dim t As String
    t = TokAt(toks, p)
    If IsStrTok(t) Then
        If IsCanonicalNumeral(Mid$(t, 2)) Then
            VLA_Messages.RaiseMsg "english-constant-quoted-number", "text", Mid$(t, 2)
        End If
        termText = VlaStringLit(Mid$(t, 2))
        p = p + 1
        TakeConstant = True
    ElseIf IsInvariantNumeral(t) Then
        termText = t
        p = p + 1
        TakeConstant = True
    End If
End Function

Private Function IsConstantTok(ByVal t As String) As Boolean
    IsConstantTok = IsStrTok(t) Or IsInvariantNumeral(t)
End Function

Private Function ConstantAsWritten(ByVal t As String) As String
    If IsStrTok(t) Then
        ConstantAsWritten = """" & Mid$(t, 2) & """"
    Else
        ConstantAsWritten = t
    End If
End Function

' Digits with at most one ".", and an optional leading "-" - the shape
' both engines' IsInvariantNumericString reads as a number. VBA's own
' IsNumeric is locale-dependent and accepts "1e3", so it is not used.
Private Function IsInvariantNumeral(ByVal s As String) As Boolean
    Dim i As Long, first As Long
    Dim c As String
    Dim sawDigit As Boolean, sawDot As Boolean
    If Len(s) = 0 Then Exit Function
    first = 1
    If Left$(s, 1) = "-" Then first = 2
    If first > Len(s) Then Exit Function
    For i = first To Len(s)
        c = Mid$(s, i, 1)
        If c Like "[0-9]" Then
            sawDigit = True
        ElseIf c = "." And Not sawDot Then
            sawDot = True
        Else
            Exit Function
        End If
    Next i
    IsInvariantNumeral = sawDigit
End Function

' A numeral written the one way a number cell prints it: no leading
' zero, no trailing fractional zero, no bare "." - so "3" and "2.5" are
' numerals, and "007" and "1.50" are the text codes they look like.
Private Function IsCanonicalNumeral(ByVal s As String) As Boolean
    Dim body As String, intPart As String, fracPart As String
    Dim dotAt As Long
    body = s
    If Left$(body, 1) = "-" Then body = Mid$(body, 2)
    If Len(body) = 0 Then Exit Function
    dotAt = InStr(body, ".")
    If dotAt > 0 Then
        intPart = Left$(body, dotAt - 1)
        fracPart = Mid$(body, dotAt + 1)
        If Not IsDigitRun(fracPart) Then Exit Function
        If Right$(fracPart, 1) = "0" Then Exit Function
    Else
        intPart = body
    End If
    If Not IsDigitRun(intPart) Then Exit Function
    If Len(intPart) > 1 And Left$(intPart, 1) = "0" Then Exit Function
    IsCanonicalNumeral = True
End Function

Private Function IsDigitRun(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Not (Mid$(s, i, 1) Like "[0-9]") Then Exit Function
    Next i
    IsDigitRun = True
End Function

' A head operand: [a|an] <role> -> its variable, or a constant.
Private Function TakeHeadOperand(toks() As String, ByRef p As Long, _
                                 ByRef term As String, ByRef isRole As Boolean) As Boolean
    Dim w As String
    SkipArticles toks, p
    w = WordAt(toks, p)
    If Len(w) > 0 Then
        term = RoleToVarName(w)
        isRole = True
        p = p + 1
        TakeHeadOperand = True
        Exit Function
    End If
    isRole = False
    TakeHeadOperand = TakeConstant(toks, p, term)
End Function

' The clause sub-grammar - see this section's header. Returns the cell
' text; headRelation and bodyNames feed the range lint.
Private Function ParseClause(toks() As String, ByRef pos As Long, ByRef headRelation As String, _
                             ByVal bodyNames As Collection, ByVal bodyTables As Collection, _
                             ByRef ok As Boolean, Optional ByRef firstMatch As Boolean) As String
    Dim p As Long
    Dim subj As String, obj As String
    Dim subjRole As Boolean, objRole As Boolean
    Dim rel As String
    Dim headText As String
    Dim goals As String, pre As String
    Dim condOk As Boolean
    Dim bound As Collection
    Dim firstRel As String
    Dim isSetHead As Boolean
    Dim preSeen As Collection

    ok = False
    firstMatch = False
    p = pos
    If Not TakeHeadOperand(toks, p, subj, subjRole) Then Exit Function

    If TokAt(toks, p) = "is" Then
        p = p + 1
        SkipArticles toks, p
        rel = WordAt(toks, p)
        If Len(rel) = 0 Then Exit Function
        RefuseGrammarWordAsName rel
        p = p + 1
        headText = "(" & rel & " " & subj & ")"
        isSetHead = True
    Else
        rel = WordAt(toks, p)
        If Len(rel) = 0 Then Exit Function
        RefuseGrammarWordAsName rel
        p = p + 1
        If Not TakeHeadOperand(toks, p, obj, objRole) Then Exit Function
        headText = "(" & rel & " " & subj & " " & obj & ")"
    End If
    ' G-PROLOG slice 3: a closure is asked for in a condition or a question,
    ' never concluded.
    If AtDirectlyOrNot(toks, p) Then
        VLA_Messages.RaiseMsg "english-clause-closure-in-head", "relation", rel
    End If

    If TokAt(toks, p) = "if" Then
        p = p + 1
        Set bound = New Collection
        Set preSeen = New Collection
        goals = ParseConditions(toks, p, pre, condOk, bodyNames, bound, bodyTables, firstRel, preSeen)
        If Not condOk Then Exit Function
        ' A head role no condition binds would make the rule true of
        ' every value that role could take - see this section's header.
        If subjRole Then RefuseUnboundHeadRole subj, bound
        If objRole Then RefuseUnboundHeadRole obj, bound
        ' G-PROLOG slice 3: a relation named after a table this rule reads, and
        ' a rule whose first condition asks its own relation again.
        If Not bodyTables Is Nothing Then
            If CollHasKey(bodyTables, rel) Then
                VLA_Messages.RaiseMsg "english-clause-relation-names-table", "relation", rel
            End If
        End If
        If OtherwiseWidth(toks, p) > 0 Then
            ' G-PROLOG slice 5: a first match, one branch per "otherwise".
            ParseClause = ParseOtherwiseBranches(toks, p, rel, subj, subjRole, isSetHead, obj, goals, pre, _
                                                 preSeen, bodyNames, bodyTables, condOk)
            If Not condOk Then Exit Function
            firstMatch = True
        Else
            If firstRel = rel Then
                VLA_Messages.RaiseMsg "english-clause-left-recursion", "relation", rel
            End If
            ParseClause = pre & "(rule " & headText & " " & goals & ")"
        End If
    Else
        ' No "if": a fact, which names only values.
        If subjRole Then VLA_Messages.RaiseMsg "english-clause-fact-needs-values", "role", LCase$(subj)
        If objRole Then VLA_Messages.RaiseMsg "english-clause-fact-needs-values", "role", LCase$(obj)
        ParseClause = "(fact " & headText & ")"
    End If

    headRelation = rel
    pos = p
    ok = True
End Function

Private Sub RefuseUnboundHeadRole(ByVal v As String, bound As Collection)
    If CollHasKey(bound, v) Then Exit Sub
    VLA_Messages.RaiseMsg "english-clause-unbound-head-role", "role", LCase$(v)
End Sub

' who -> Who, what -> What, which <noun> -> the noun's variable. False,
' with nothing consumed, for anything else.
Private Function TakeUnknown(toks() As String, ByRef p As Long, ByRef varName As String) As Boolean
    Dim w As String, noun As String
    w = TokAt(toks, p)
    If w = "who" Then
        varName = "Who"
        p = p + 1
        TakeUnknown = True
    ElseIf w = "what" Then
        varName = "What"
        p = p + 1
        TakeUnknown = True
    ElseIf w = "which" Then
        noun = WordAt(toks, p + 1)
        If Len(noun) = 0 Then Exit Function
        If IsConditionsGrammarWord(noun) Then Exit Function
        varName = RoleToVarName(noun)
        p = p + 2
        TakeUnknown = True
    End If
End Function

' The question sub-grammar - see this section's header. Returns the
' program tail with every quote doubled for Excel's string literal; engine
' is DATALOG or PROLOG, and relation feeds the range lint.
Private Function ParseQuestion(toks() As String, ByRef pos As Long, ByRef engine As String, _
                               ByRef relation As String, ByRef relation2 As String, _
                               ByRef ok As Boolean) As String
    Dim p As Long
    Dim a1 As String, a2 As String
    Dim u1 As Boolean, u2 As Boolean
    Dim isWhether As Boolean
    Dim rel As String
    Dim goal As String, headVars As String, tail As String
    Dim closure As Boolean
    Dim goalPred As String
    Dim pre As String
    Dim shaped As Boolean
    Dim listGoal As String

    ok = False
    relation2 = ""
    p = pos
    ' G-PROLOG slice 4: an answer shape is named by its own opening tokens -
    ' "how many", "whether every", "which <noun> that is", or "alone" after
    ' the subject - and writes its own tail (this module's slice-4 section).
    If TokAt(toks, p) = "how" And TokAt(toks, p + 1) = "many" Then
        p = p + 2
        tail = ParseHowManyQuestion(toks, p, rel, relation2, shaped)
        If Not shaped Then Exit Function
    ElseIf TokAt(toks, p) = "whether" And TokAt(toks, p + 1) = "every" Then
        p = p + 2
        tail = ParseEveryQuestion(toks, p, rel, relation2, shaped)
        If Not shaped Then Exit Function
    ElseIf TokAt(toks, p) = "which" And TokAt(toks, p + 2) = "that" And IsSetVerb(TokAt(toks, p + 3)) Then
        p = p + 1
        tail = ParseNoneQuestion(toks, p, rel, relation2, shaped)
        If Not shaped Then Exit Function
    ElseIf TokAt(toks, p) = "whether" Then
        isWhether = True
        p = p + 1
        If Not TakeConstant(toks, p, a1) Then Exit Function
        If AtAloneShape(toks, p) Then
            p = p + 1
            tail = ParseAloneQuestion(toks, p, "", a1, rel, shaped)
            If Not shaped Then Exit Function
        End If
    Else
        If Not TakeUnknown(toks, p, a1) Then Exit Function
        u1 = True
        If AtAloneShape(toks, p) Then
            p = p + 1
            tail = ParseAloneQuestion(toks, p, a1, "", rel, shaped)
            If Not shaped Then Exit Function
        End If
    End If
    If shaped Then
        ' G-PROLOG slice 5: none of these shapes has one list to join.
        If AtOneListShape(toks, p) Then RefuseListShape ListShapeKind(toks, pos)
        engine = "DATALOG"
        relation = rel
        pos = p
        ParseQuestion = Replace(tail, """", """""")
        ok = True
        Exit Function
    End If

    If TokAt(toks, p) = "is" Then
        p = p + 1
        SkipArticles toks, p
        rel = WordAt(toks, p)
        If Len(rel) = 0 Then Exit Function
        RefuseGrammarWordAsName rel
        p = p + 1
        If AtDirectlyOrNot(toks, p) Then
            VLA_Messages.RaiseMsg "english-conditions-closure-needs-relation", "shape", "a set"
        End If
        goal = "(" & rel & " " & a1 & ")"
        listGoal = "(" & rel & " VlaListed)"
        If u1 Then headVars = a1
    ElseIf u1 And IsConstantTok(TokAt(toks, p)) Then
        ' "what "Bob" can-cover": the unknown is the OBJECT, asked first
        If Not TakeConstant(toks, p, a2) Then Exit Function
        rel = WordAt(toks, p)
        If Len(rel) = 0 Then Exit Function
        RefuseGrammarWordAsName rel
        p = p + 1
        goalPred = rel
        If AtDirectlyOrNot(toks, p) Then
            p = p + 3
            closure = True
            goalPred = ClosureName(rel)
        End If
        goal = "(" & goalPred & " " & a2 & " " & a1 & ")"
        listGoal = "(" & goalPred & " " & a2 & " VlaListed)"
        headVars = a1
    Else
        rel = WordAt(toks, p)
        If Len(rel) = 0 Then Exit Function
        RefuseGrammarWordAsName rel
        p = p + 1
        ' G-PROLOG slice 5: "each <noun> that is <set> as one list" - one
        ' joined list for each member of the set.
        If u1 And TokAt(toks, p) = "each" Then
            p = p + 1
            tail = ParseEachListQuestion(toks, p, rel, a1, relation2, shaped)
            If Not shaped Then Exit Function
            engine = "DATALOG"
            relation = rel
            pos = p
            ParseQuestion = Replace(tail, """", """""")
            ok = True
            Exit Function
        End If
        If Not TakeConstant(toks, p, a2) Then
            If Not TakeUnknown(toks, p, a2) Then Exit Function
            u2 = True
        End If
        goalPred = rel
        If AtDirectlyOrNot(toks, p) Then
            p = p + 3
            closure = True
            goalPred = ClosureName(rel)
        End If
        If isWhether And u2 Then
            VLA_Messages.RaiseMsg "english-question-whether-unknown", "unknown", LCase$(a2)
        End If
        If u1 And u2 And LCase$(a1) = LCase$(a2) Then
            VLA_Messages.RaiseMsg "english-question-same-unknown", "unknown", LCase$(a1)
        End If
        goal = "(" & goalPred & " " & a1 & " " & a2 & ")"
        listGoal = "(" & goalPred & " VlaListed " & a2 & ")"
        If u1 Then headVars = a1
        If u2 Then
            If Len(headVars) > 0 Then headVars = headVars & " "
            headVars = headVars & a2
        End If
    End If

    ' G-PROLOG slice 3: a closure question carries its own two rules, and every
    ' question goes to DATALOG - a whether as one ground atom (DATALOG.9),
    ' which answers over data that loops back on itself, where PROLOG could not.
    If closure Then pre = ClosureRules(rel)
    engine = "DATALOG"
    If AtOneListShape(toks, p) Then
        ' G-PROLOG slice 5: one unknown's answers, joined in one cell.
        If isWhether Then RefuseListShape "a whether question"
        If u2 Then RefuseListShape "a question with two unknowns"
        p = p + 3
        tail = pre & ListTail(rel, a1, listGoal)
    ElseIf isWhether Then
        tail = pre & "(query " & goal & ")"
    Else
        tail = pre & "(rule (vla-ask-" & rel & " " & headVars & ") " & goal & ") (query vla-ask-" & rel & ")"
    End If
    relation = rel
    pos = p
    ParseQuestion = Replace(tail, """", """""")
    ok = True
End Function

' =====================================================================
'  G-PROLOG slice 3: recursion and closure
' =====================================================================
' The owner's calls, 2026-09-14, each measured first through slice 2's
' transliterations (BETA_REARVIEW.md, G-PROLOG slice 3). A rule calling
' itself was already sayable; this slice adds the phrase, and closes the
' hazards recursion brings that the clause sub-grammar can see.
'
' "DIRECTLY OR NOT" TRAILS A RELATION, in a condition or a question: "the
' person reports-to the boss directly or not", "who reports-to "Alice"
' directly or not". These are the words 0.5.0 already shipped in
' G-DATALOG's row, and the long view put to the owner: logic programming
' has no closure operator, OWL declares a relation transitive once (so the
' bare relation would mean the closure everywhere, the undecided spelling
' SD-19 forbids), and SPARQL's p+, Cypher's * and SQL's WITH RECURSIVE mark
' each use, as this does. It means one step or more, never zero. After a
' set, a comparison or a Table row it is refused by name, and in a rule's
' head too: a closure is asked for, never concluded.
'
' IT WRITES TWO GENERATED RULES, always RIGHT-recursive - the base step,
' then one step and the rest - under vla-any-<relation>, the corpus's own
' -any names: (rule (vla-any-reports--to X Y) (reports-to X Y)) (rule
' (vla-any-reports--to X Y) (reports-to X Z) (vla-any-reports--to Z Y)).
' Right, because the left-recursive order loops in PROLOG while DATALOG
' answers either. The name is a fixed prefix and ONE escaped part, so it is
' injective, can never meet vla-not- or vla-ask-, and a writer cannot type
' it (RefuseGeneratedPrefix). In a clause the rules go where a negated
' row's projection goes, before the rule, once per cell; a question carries
' its own.
'
' EVERY QUESTION GOES TO DATALOG. A whether is written as one ground atom,
' which DATALOG answers TRUE or FALSE since DATALOG.9. Measured, PROLOG
' collects every proof before a ground query says TRUE, so over a closure
' whose data loops it refused by DEPTH whether or not a route existed, and
' it followed a generated closure only 39 links deep. Every clause this
' grammar writes is in the shared subset, and 0.6.0 is untagged, so no
' released formula moved. What moves is DATALOG.8's scope: it checks the
' whole program where PROLOG.22 walked from the query, so a rules range
' holding a rule the question never uses, over an undefined relation or a
' Table not passed, now refuses where PROLOG answered.
'
' LEFT RECURSION IS REFUSED AT CHECK: a rule whose FIRST condition, positive,
' names its own head relation - plainly or as a closure - loops in PROLOG
' for a TRUE and a FALSE alike. Exact within one sentence. A cycle through
' several cells is a named limit, left to PROLOG's DEPTH refusal, and no
' question this grammar writes reaches PROLOG any more.
'
' A RELATION NAMED AFTER A TABLE IS REFUSED ACROSS THE PROGRAM: a relation
' and a table with one name are one predicate in both engines, so the rule
' reads itself - PROLOG never finishes, and DATALOG merges the rule into the
' table, a no-op. Refused in the sentence that names both, and after the
' whole program has translated when the name and the table meet in two
' cells (ValidateRelationTableNames), the range lint's own scope. Named
' limit: a table passed only in a question's list, or rules typed by hand.
'
' OUT OF SCOPE, recorded and not refused: a quantity rolled up along a
' closure (bom-qty) and a topological order (pre-order).

' "directly or not" at p - the whole three-token phrase, or nothing.
Private Function AtDirectlyOrNot(toks() As String, ByVal p As Long) As Boolean
    If TokAt(toks, p) <> "directly" Then Exit Function
    If TokAt(toks, p + 1) <> "or" Then Exit Function
    AtDirectlyOrNot = (TokAt(toks, p + 2) = "not")
End Function

Private Function ClosureName(ByVal rel As String) As String
    ClosureName = "vla-any-" & EscapeNamePart(rel)
End Function

' The two generated rules for rel's closure, with the trailing space a
' projection rule's text also carries.
Private Function ClosureRules(ByVal rel As String) As String
    Dim nm As String
    nm = ClosureName(rel)
    ClosureRules = "(rule (" & nm & " X Y) (" & rel & " X Y)) " & _
                   "(rule (" & nm & " X Y) (" & rel & " X Z) (" & nm & " Z Y)) "
End Function

' A relation written in one cell and a table of the same name read by a rule
' in ANOTHER cell of the same program; the same-sentence case was refused at
' parse. Records are set aside by the shadow audit, as the range lint's are.
Private Sub ValidateRelationTableNames()
    Dim ci As Long, cj As Long
    Dim rel As String
    Dim tb As Variant
    If mRuleCellRels Is Nothing Then Exit Sub
    For ci = 1 To mRuleCellRels.Count
        rel = CStr(mRuleCellRels.Item(ci))
        For cj = 1 To mRuleCellRels.Count
            If cj <> ci Then
                For Each tb In mRuleCellTables.Item(cj)
                    If CStr(tb) = rel Then
                        mErrLine = CLng(mRuleCellLines.Item(ci))
                        VLA_Messages.RaiseMsg "english-program-relation-names-table", _
                            "relation", rel, "cell", UCase$(CStr(mRuleCellAddrs.Item(ci))), _
                            "tablecell", UCase$(CStr(mRuleCellAddrs.Item(cj))), "loc", LineSuf(mErrLine)
                    End If
                Next tb
            End If
        Next cj
    Next ci
End Sub

' =====================================================================
'  G-PROLOG slice 4: answer shapes
' =====================================================================
' The owner's calls, 2026-09-14, each measured first through both engines
' (BETA_REARVIEW.md, G-PROLOG slice 4). Four shapes join the question
' sub-grammar, each named by its own opening tokens, so the sub-grammar
' stays one deterministic left-to-right scan and stays regular:
'
'   Count := "how" "many" <noun> ( <rel> <constant> DON?
'                                | <constant> <rel> DON?
'                                | <rel> "each" <noun> "that" Is [a|an] <set> )
'   None  := "which" <noun> "that" Is [a|an] <set> Is "not" [a|an] <set>
'   Every := "whether" "every" <noun> "that" Is [a|an] <set> Is [a|an] <set>
'   Alone := ( Unknown | "whether" <constant> ) "alone" <rel> <constant> DON?
'   Is    := "is" | "are"                    DON := "directly" "or" "not"
'
' HOW MANY COUNTS THE SET, and answers in one cell. DATALOG's count counts
' distinct tuples; measured, PROLOG's findall counts a bill that is a
' violation two ways twice. The count is taken through the relation with its
' other argument fixed - read straight off a Table row it would count rows,
' and with the other argument left open it would count pairs - and it is
' written (headless), so the cell holds the number alone, the way a whether
' holds TRUE or FALSE. 0 when nothing matches.
'
' A DOMAIN IS NAMED AFTER "THAT IS". EACH gives every member of that set its
' count, the zero group included - measured, grouping over the relation
' itself left Weekend silently out, SQL's GROUP BY trap - and NONE and EVERY
' range over it. The noun stays a label, as everywhere in this grammar, and
' names a header; a set is only ever named after "is". "are" reads as "is" in
' these four shapes (the owner's call), which have no shipped spelling.
'
' NONE WRITES ONE RULE, the domain's members not in the second set, and lists
' them. EVERY WRITES THE SAME RULE and asks, through DATALOG.10, whether it
' holds no row: (query (not (vla-none-listed-covered Shift))). TRUE over an
' empty domain, as PROLOG answers. Both range over sets and never over a
' relation in the question, since English leaves "whether somebody can-cover
' every shift" ambiguous in scope.
'
' ALONE FOLLOWS THE SUBJECT: the relation holds, and a count of everyone it
' holds for is 1. "only" was weighed and not chosen - it floats in English -
' and "alone" joins the reserved names, since "who alone "Bob"" would
' otherwise also read as a relation named alone.
'
' EACH GENERATOR OWNS A PREFIX - vla-count-, vla-each-, vla-alone-, vla-none-
' - beside vla-not-, vla-ask- and vla-any-, and every part is escaped
' (EscapeNamePart), so no two names can meet. The count's own variables,
' VlaCounted and VlaCount, carry a second capital no writer's noun can
' spell, since a role raises only its first letter.
'
' OUT OF SCOPE, recorded, with no row: "name one" (no stable answer without
' an order), a list in one cell (slice 5), and a quantity summed along a
' closure (a sum over a set merges equal quantities from different paths).

Private Function IsSetVerb(ByVal t As String) As Boolean
    IsSetVerb = (t = "is" Or t = "are")
End Function

' "alone" followed by a relation's word: the ALONE shape. Anything else after
' it is left to the older reading, which refuses alone as a reserved name.
Private Function AtAloneShape(toks() As String, ByVal p As Long) As Boolean
    If TokAt(toks, p) <> "alone" Then Exit Function
    AtAloneShape = (Len(WordAt(toks, p + 1)) > 0)
End Function

' A domain or count noun: a word, and not one of the grammar's own.
Private Function TakeShapeNoun(toks() As String, ByRef p As Long) As String
    Dim w As String
    w = WordAt(toks, p)
    If Len(w) = 0 Then Exit Function
    If IsConditionsGrammarWord(w) Then Exit Function
    p = p + 1
    TakeShapeNoun = w
End Function

' "is"|"are", [a|an], <set> at p. Empty, with p untouched, when it is not there.
Private Function TakeSetAfterVerb(toks() As String, ByRef p As Long) As String
    Dim q As Long
    Dim nm As String
    If Not IsSetVerb(TokAt(toks, p)) Then Exit Function
    q = p + 1
    SkipArticles toks, q
    nm = WordAt(toks, q)
    If Len(nm) = 0 Then Exit Function
    RefuseGrammarWordAsName nm
    p = q + 1
    TakeSetAfterVerb = nm
End Function

Private Sub RefuseSetClosure(toks() As String, ByVal p As Long)
    If AtDirectlyOrNot(toks, p) Then
        VLA_Messages.RaiseMsg "english-conditions-closure-needs-relation", "shape", "a set"
    End If
End Sub

' vla-<prefix>-<part1>[-<part2>], every part escaped.
Private Function ShapeName(ByVal prefix As String, ByVal part1 As String, Optional ByVal part2 As String = "") As String
    Dim nm As String
    nm = "vla-" & prefix & "-" & EscapeNamePart(part1)
    If Len(part2) > 0 Then nm = nm & "-" & EscapeNamePart(part2)
    ShapeName = nm
End Function

' "how many" <noun> ... - COUNT, or EACH. Returns the tail, quotes undoubled.
Private Function ParseHowManyQuestion(toks() As String, ByRef p As Long, ByRef relation As String, _
                                      ByRef relation2 As String, ByRef ok As Boolean) As String
    Dim noun As String, noun2 As String
    Dim nv As String, v2 As String
    Dim rel As String, setName As String
    Dim c As String, gp As String, pre As String, nm As String

    ok = False
    noun = TakeShapeNoun(toks, p)
    If Len(noun) = 0 Then Exit Function
    nv = RoleToVarName(noun)

    If IsConstantTok(TokAt(toks, p)) Then
        ' the object counted: how many shifts "Bob" can-cover
        If Not TakeConstant(toks, p, c) Then Exit Function
        rel = WordAt(toks, p)
        If Len(rel) = 0 Then Exit Function
        RefuseGrammarWordAsName rel
        p = p + 1
        gp = rel
        If AtDirectlyOrNot(toks, p) Then
            p = p + 3
            gp = ClosureName(rel)
            pre = ClosureRules(rel)
        End If
        nm = ShapeName("count", rel)
        ParseHowManyQuestion = pre & "(headless) (rule (" & nm & " " & nv & ") (count " & nv & " (" & gp & " " & c & " VlaCounted))) (query " & nm & ")"
        relation = rel
        ok = True
        Exit Function
    End If

    ' "how many bills are violations" - a count over a set - is not one of
    ' these shapes: it gets the ordinary near miss, never a refusal naming
    ' "is" as a relation the writer did not mean to name.
    If IsSetVerb(TokAt(toks, p)) Then Exit Function
    rel = WordAt(toks, p)
    If Len(rel) = 0 Then Exit Function
    RefuseGrammarWordAsName rel
    p = p + 1

    If TokAt(toks, p) = "each" Then
        ' EACH: a count for every member of a set, the zero group in
        p = p + 1
        noun2 = TakeShapeNoun(toks, p)
        If Len(noun2) = 0 Then Exit Function
        v2 = RoleToVarName(noun2)
        If TokAt(toks, p) <> "that" Then Exit Function
        p = p + 1
        setName = TakeSetAfterVerb(toks, p)
        If Len(setName) = 0 Then Exit Function
        RefuseSetClosure toks, p
        If LCase$(v2) = LCase$(nv) Then
            VLA_Messages.RaiseMsg "english-question-same-unknown", "unknown", LCase$(noun)
        End If
        nm = ShapeName("each", rel)
        ParseHowManyQuestion = "(rule (" & nm & " " & v2 & " " & nv & ") (" & setName & " " & v2 & ") (count " & nv & " (" & rel & " VlaCounted " & v2 & "))) (query " & nm & ")"
        relation = rel
        relation2 = setName
        ok = True
        Exit Function
    End If

    ' the subject counted: how many people can-cover "Night"
    If Not TakeConstant(toks, p, c) Then Exit Function
    gp = rel
    If AtDirectlyOrNot(toks, p) Then
        p = p + 3
        gp = ClosureName(rel)
        pre = ClosureRules(rel)
    End If
    nm = ShapeName("count", rel)
    ParseHowManyQuestion = pre & "(headless) (rule (" & nm & " " & nv & ") (count " & nv & " (" & gp & " VlaCounted " & c & "))) (query " & nm & ")"
    relation = rel
    ok = True
End Function

' "which" <noun> "that" is <set> is "not" <set> - NONE, a list.
Private Function ParseNoneQuestion(toks() As String, ByRef p As Long, ByRef relation As String, _
                                   ByRef relation2 As String, ByRef ok As Boolean) As String
    Dim noun As String, v As String
    Dim set1 As String, set2 As String, nm As String

    ok = False
    noun = TakeShapeNoun(toks, p)
    If Len(noun) = 0 Then Exit Function
    v = RoleToVarName(noun)
    If TokAt(toks, p) <> "that" Then Exit Function
    p = p + 1
    set1 = TakeSetAfterVerb(toks, p)
    If Len(set1) = 0 Then Exit Function
    RefuseSetClosure toks, p
    If Not IsSetVerb(TokAt(toks, p)) Then Exit Function
    If TokAt(toks, p + 1) <> "not" Then Exit Function
    p = p + 2
    SkipArticles toks, p
    set2 = WordAt(toks, p)
    If Len(set2) = 0 Then Exit Function
    RefuseGrammarWordAsName set2
    p = p + 1
    RefuseSetClosure toks, p
    nm = ShapeName("none", set1, set2)
    ParseNoneQuestion = "(rule (" & nm & " " & v & ") (" & set1 & " " & v & ") (not (" & set2 & " " & v & "))) (query " & nm & ")"
    relation = set1
    relation2 = set2
    ok = True
End Function

' "whether" "every" <noun> "that" is <set> is <set> - EVERY, TRUE or FALSE
' through DATALOG.10's negated query.
Private Function ParseEveryQuestion(toks() As String, ByRef p As Long, ByRef relation As String, _
                                    ByRef relation2 As String, ByRef ok As Boolean) As String
    Dim noun As String, v As String
    Dim set1 As String, set2 As String, nm As String

    ok = False
    noun = TakeShapeNoun(toks, p)
    If Len(noun) = 0 Then Exit Function
    v = RoleToVarName(noun)
    If TokAt(toks, p) <> "that" Then Exit Function
    p = p + 1
    set1 = TakeSetAfterVerb(toks, p)
    If Len(set1) = 0 Then Exit Function
    RefuseSetClosure toks, p
    If IsSetVerb(TokAt(toks, p)) And TokAt(toks, p + 1) = "not" Then Exit Function
    set2 = TakeSetAfterVerb(toks, p)
    If Len(set2) = 0 Then Exit Function
    RefuseSetClosure toks, p
    nm = ShapeName("none", set1, set2)
    ParseEveryQuestion = "(rule (" & nm & " " & v & ") (" & set1 & " " & v & ") (not (" & set2 & " " & v & "))) (query (not (" & nm & " " & v & ")))"
    relation = set1
    relation2 = set2
    ok = True
End Function

' <subject> "alone" <rel> <constant> - ALONE. The subject is an unknown
' (headVar, a list) or, for a whether, a constant (askConst, TRUE or FALSE).
Private Function ParseAloneQuestion(toks() As String, ByRef p As Long, ByVal headVar As String, _
                                    ByVal askConst As String, ByRef relation As String, ByRef ok As Boolean) As String
    Dim rel As String, c As String, gp As String, pre As String
    Dim nm As String, hv As String, askText As String

    ok = False
    rel = WordAt(toks, p)
    If Len(rel) = 0 Then Exit Function
    RefuseGrammarWordAsName rel
    p = p + 1
    If Not TakeConstant(toks, p, c) Then Exit Function
    gp = rel
    If AtDirectlyOrNot(toks, p) Then
        p = p + 3
        gp = ClosureName(rel)
        pre = ClosureRules(rel)
    End If
    nm = ShapeName("alone", rel)
    If Len(askConst) > 0 Then
        hv = "Who"
        askText = "(query (" & nm & " " & askConst & "))"
    Else
        hv = headVar
        askText = "(query " & nm & ")"
    End If
    ParseAloneQuestion = pre & "(rule (" & nm & " " & hv & ") (" & gp & " " & hv & " " & c & ") (count VlaCount (" & gp & " VlaCounted " & c & ")) (= VlaCount 1)) " & askText
    relation = rel
    ok = True
End Function

' =====================================================================
'  G-PROLOG slice 5: text, first match, and a list in one cell
' =====================================================================
' The owner's calls, 2026-09-14, each measured first through both engines
' (BETA_REARVIEW.md, G-PROLOG slice 5), on DATALOG.11 and PROLOG.30, which
' shipped first so that every clause stays in the shared subset and every
' question stays on DATALOG:
'
'   Text      := <role> ( "starts" "with" | "ends" "with" | "contains" ) Operand
'   Clause    := ... "if" Conditions ( [","] "otherwise" Operand "if" Conditions )*
'   Question  := ... ( Unknown Predicate | Unknown <rel> "each" <noun> "that" Is <set> ) "as" "one" "list"
'
' A TEXT TEST is cond's own words, exact case, and "contains" is reserved.
' It checks two values and binds neither, as a comparison does, so the role
' before it must be found by another condition. A quoted numeral is text on
' its right side ("10" ends GL-4010), and a number cell is read as its text.
' It writes text-starts-with, text-ends-with or text-contains, which both
' engines read.
'
' FIRST MATCH IS "OTHERWISE", PER KEY, IN ONE SENTENCE: a customer has-tier
' "Gold" if ..., otherwise "Silver" if .... The key is the head's subject,
' which must be a role; each branch is its own conditions plus the negation
' of every earlier branch's generated guard, vla-first-<relation>-<n>, the
' earlier branch's conditions kept to the key. Measured: PROLOG's if chose per
' ROW (a customer with two rows was Gold and Bronze), and "or" by repetition
' chose every tier that held. A branch may not read its own relation, and the
' relation may not be written in a second cell (ValidateFirstMatchCells), or
' a second value would stand beside the chosen one.
'
' A LIST IN ONE CELL READS "AS ONE LIST" after a question with one unknown -
' headless, the joined answers alone - or after "each <noun> that is <set>",
' one list per member, the empty ones blank. It writes DATALOG.11's
' (textjoin <unknown> ", " ...) under vla-list-<relation>, the values each
' once, in the relation's own row order. The tokenizer writes "one" as 1.
' Named limit: a value holding ", " reads ambiguously.

' [","] "otherwise" at p: its width in tokens, or 0.
Private Function OtherwiseWidth(toks() As String, ByVal p As Long) As Long
    If TokAt(toks, p) = "otherwise" Then
        OtherwiseWidth = 1
    ElseIf TokAt(toks, p) = "," And TokAt(toks, p + 1) = "otherwise" Then
        OtherwiseWidth = 2
    End If
End Function

' The text test named at p, and its width in tokens; empty when there is none.
Private Function TextTestAt(toks() As String, ByVal p As Long, ByRef width As Long) As String
    Dim t As String
    width = 0
    t = TokAt(toks, p)
    If t = "contains" Then
        width = 1
        TextTestAt = "text-contains"
    ElseIf TokAt(toks, p + 1) = "with" Then
        If t = "starts" Then
            width = 2
            TextTestAt = "text-starts-with"
        ElseIf t = "ends" Then
            width = 2
            TextTestAt = "text-ends-with"
        End If
    End If
End Function

' A text test's right side, and the goal. Quoted text is text here, a
' numeral included; a role or a bare number goes through TakeOperand.
Private Function ParseTextTestRest(toks() As String, ByRef p As Long, allRoles As Collection, _
                                   ByVal testName As String, ByVal v1 As String, ByRef ok As Boolean) As String
    Dim t As String, v2 As String
    Dim v2IsRole As Boolean
    ok = False
    t = TokAt(toks, p)
    If IsStrTok(t) Then
        v2 = VlaStringLit(Mid$(t, 2))
        p = p + 1
    ElseIf Not TakeOperand(toks, p, allRoles, v2, v2IsRole) Then
        Exit Function
    End If
    If AtDirectlyOrNot(toks, p) Then
        VLA_Messages.RaiseMsg "english-conditions-closure-needs-relation", "shape", "a text test"
    End If
    ParseTextTestRest = "(" & testName & " " & v1 & " " & v2 & ")"
    ok = True
End Function

Private Function FirstGuardName(ByVal rel As String, ByVal branch As Long) As String
    FirstGuardName = ShapeName("first", rel, CStr(branch))
End Function

' The branches after the first, at p just before its first "otherwise".
' Returns the cell text: the shared generated rules, a guard for every branch
' but the last, and one rule per branch.
Private Function ParseOtherwiseBranches(toks() As String, ByRef p As Long, ByVal rel As String, _
                                        ByVal subj As String, ByVal subjRole As Boolean, _
                                        ByVal isSetHead As Boolean, ByVal firstObj As String, _
                                        ByVal firstGoals As String, ByVal pre As String, _
                                        ByVal preSeen As Collection, ByVal bodyNames As Collection, _
                                        ByVal bodyTables As Collection, ByRef ok As Boolean) As String
    Dim objs As Collection, goalsOf As Collection
    Dim obj As String, objRole As Boolean
    Dim goals As String, bpre As String, firstRel As String
    Dim bound As Collection
    Dim condOk As Boolean
    Dim k As Long, j As Long
    Dim guards As String, rules As String, body As String

    ok = False
    If isSetHead Or Not subjRole Then
        VLA_Messages.RaiseMsg "english-clause-otherwise-shape", "relation", rel
    End If
    Set objs = New Collection
    Set goalsOf = New Collection
    objs.Add firstObj
    goalsOf.Add firstGoals
    Do While OtherwiseWidth(toks, p) > 0
        p = p + OtherwiseWidth(toks, p)
        If Not TakeHeadOperand(toks, p, obj, objRole) Then Exit Function
        If TokAt(toks, p) <> "if" Then
            VLA_Messages.RaiseMsg "english-clause-otherwise-needs-if", "relation", rel
        End If
        p = p + 1
        Set bound = New Collection
        goals = ParseConditions(toks, p, bpre, condOk, bodyNames, bound, bodyTables, firstRel, preSeen)
        If Not condOk Then Exit Function
        pre = pre & bpre
        RefuseUnboundHeadRole subj, bound
        If objRole Then RefuseUnboundHeadRole obj, bound
        objs.Add obj
        goalsOf.Add goals
    Loop
    If Not bodyNames Is Nothing Then
        If CollHasKey(bodyNames, rel) Then
            VLA_Messages.RaiseMsg "english-clause-otherwise-reads-itself", "relation", rel
        End If
    End If
    If Not bodyTables Is Nothing Then
        If CollHasKey(bodyTables, rel) Then
            VLA_Messages.RaiseMsg "english-clause-relation-names-table", "relation", rel
        End If
    End If
    For k = 1 To goalsOf.Count
        If k < goalsOf.Count Then
            guards = guards & "(rule (" & FirstGuardName(rel, k) & " " & subj & ") " & CStr(goalsOf.Item(k)) & ") "
        End If
        body = CStr(goalsOf.Item(k))
        For j = 1 To k - 1
            body = body & " (not (" & FirstGuardName(rel, j) & " " & subj & "))"
        Next j
        If Len(rules) > 0 Then rules = rules & " "
        rules = rules & "(rule (" & rel & " " & subj & " " & CStr(objs.Item(k)) & ") " & body & ")"
    Next k
    ParseOtherwiseBranches = pre & guards & rules
    ok = True
End Function

' "as one list" at p - the tokenizer writes "one" as 1.
Private Function AtOneListShape(toks() As String, ByVal p As Long) As Boolean
    If TokAt(toks, p) <> "as" Then Exit Function
    If TokAt(toks, p + 1) <> "1" Then Exit Function
    AtOneListShape = (TokAt(toks, p + 2) = "list")
End Function

Private Sub RefuseListShape(ByVal shape As String)
    VLA_Messages.RaiseMsg "english-question-list-shape", "shape", shape
End Sub

' Which slice-4 shape starts at p, named for the list refusal.
Private Function ListShapeKind(toks() As String, ByVal p As Long) As String
    If TokAt(toks, p) = "how" Then
        ListShapeKind = "a how many question"
    ElseIf TokAt(toks, p) = "whether" And TokAt(toks, p + 1) = "every" Then
        ListShapeKind = "a whether every question"
    ElseIf TokAt(toks, p) = "which" And TokAt(toks, p + 2) = "that" Then
        ListShapeKind = "a which ... is not question"
    Else
        ListShapeKind = "an alone question"
    End If
End Function

' One unknown's answers joined in one cell, headless.
Private Function ListTail(ByVal rel As String, ByVal v As String, ByVal listGoal As String) As String
    Dim nm As String
    nm = ShapeName("list", rel)
    ListTail = "(headless) (rule (" & nm & " " & v & ") (textjoin " & v & " "", "" " & listGoal & ")) (query " & nm & ")"
End Function

' <unknown> <rel> "each" <noun> "that" is <set> "as one list", at p after "each".
Private Function ParseEachListQuestion(toks() As String, ByRef p As Long, ByVal rel As String, _
                                       ByVal headVar As String, ByRef relation2 As String, _
                                       ByRef ok As Boolean) As String
    Dim noun2 As String, v2 As String, setName As String, nm As String
    ok = False
    noun2 = TakeShapeNoun(toks, p)
    If Len(noun2) = 0 Then Exit Function
    v2 = RoleToVarName(noun2)
    If TokAt(toks, p) <> "that" Then Exit Function
    p = p + 1
    setName = TakeSetAfterVerb(toks, p)
    If Len(setName) = 0 Then Exit Function
    RefuseSetClosure toks, p
    If Not AtOneListShape(toks, p) Then Exit Function
    p = p + 3
    If LCase$(v2) = LCase$(headVar) Then
        VLA_Messages.RaiseMsg "english-question-same-unknown", "unknown", LCase$(noun2)
    End If
    nm = ShapeName("list", rel)
    ParseEachListQuestion = "(rule (" & nm & " " & v2 & " " & headVar & ") (" & setName & " " & v2 & ") (textjoin " & headVar & " "", "" (" & rel & " VlaListed " & v2 & "))) (query " & nm & ")"
    relation2 = setName
    ok = True
End Function

' A relation chosen with "otherwise" in one cell and written again in another
' cell of the same program; records are set aside by the shadow audit.
Private Sub ValidateFirstMatchCells()
    Dim ci As Long, cj As Long
    Dim rel As String
    If mRuleCellRels Is Nothing Then Exit Sub
    For ci = 1 To mRuleCellRels.Count
        If CBool(mRuleCellFirst.Item(ci)) Then
            rel = CStr(mRuleCellRels.Item(ci))
            For cj = 1 To mRuleCellRels.Count
                If cj <> ci And CStr(mRuleCellRels.Item(cj)) = rel Then
                    mErrLine = CLng(mRuleCellLines.Item(cj))
                    VLA_Messages.RaiseMsg "english-program-first-match-split", _
                        "relation", rel, "cell", UCase$(CStr(mRuleCellAddrs.Item(ci))), _
                        "othercell", UCase$(CStr(mRuleCellAddrs.Item(cj))), "loc", LineSuf(mErrLine)
                End If
            Next cj
        End If
    Next ci
End Sub

' ---- the range lint: recorded during translation, checked after it ----

Private Sub RecordRuleCell(ByVal cellLit As String, ByVal rel As String, ByVal names As Collection, _
                           ByVal tables As Collection, Optional ByVal firstMatch As Boolean = False)
    If mRuleCellRels Is Nothing Then Exit Sub    ' outside a translation
    mRuleCellRels.Add rel
    mRuleCellAddrs.Add UnquoteRefLit(cellLit)
    mRuleCellBodies.Add names
    mRuleCellTables.Add tables
    mRuleCellLines.Add mCurLine
    mRuleCellFirst.Add firstMatch
End Sub

Private Sub RecordQuestionRange(ByVal rangeLit As String, ByVal rel As String)
    If mAskRels Is Nothing Then Exit Sub
    mAskRels.Add rel
    mAskRanges.Add UnquoteRefLit(rangeLit)
    mAskLines.Add mCurLine
End Sub

' A reference slot binds a VLA string literal ("h2"); its content, folded.
Private Function UnquoteRefLit(ByVal lit As String) As String
    If Len(lit) >= 2 And Left$(lit, 1) = """" And Right$(lit, 1) = """" Then
        lit = Mid$(lit, 2, Len(lit) - 2)
    End If
    UnquoteRefLit = LCase$(lit)
End Function

Private Sub ValidateQuestionRanges()
    Dim qi As Long, ci As Long, k As Long
    Dim reach As Collection, cellsOf As Collection
    Dim nm As String, addr As String, missing As String
    Dim total As Long, inside As Long
    Dim unplaced As Boolean
    Dim bn As Variant
    If mAskRels Is Nothing Then Exit Sub
    For qi = 1 To mAskRels.Count
        Set reach = New Collection
        reach.Add CStr(mAskRels.Item(qi)), CStr(mAskRels.Item(qi))
        k = 1
        Do While k <= reach.Count
            nm = CStr(reach.Item(k))
            Set cellsOf = New Collection
            total = 0
            inside = 0
            missing = ""
            unplaced = False
            For ci = 1 To mRuleCellRels.Count
                If CStr(mRuleCellRels.Item(ci)) = nm Then
                    For Each bn In mRuleCellBodies.Item(ci)
                        If Not CollHasKey(reach, CStr(bn)) Then reach.Add CStr(bn), CStr(bn)
                    Next bn
                    addr = CStr(mRuleCellAddrs.Item(ci))
                    If Not CollHasKey(cellsOf, addr) Then
                        cellsOf.Add addr, addr
                        total = total + 1
                        Select Case RefInRange(addr, CStr(mAskRanges.Item(qi)))
                            Case 1
                                inside = inside + 1
                            Case 0
                                If Len(missing) = 0 Then missing = addr
                            Case Else
                                unplaced = True
                        End Select
                    End If
                End If
            Next ci
            If Not unplaced And inside > 0 And inside < total Then
                mErrLine = CLng(mAskLines.Item(qi))
                VLA_Messages.RaiseMsg "english-question-range-splits-relation", _
                    "relation", nm, "cell", UCase$(missing), _
                    "range", UCase$(CStr(mAskRanges.Item(qi))), "loc", LineSuf(mErrLine)
            End If
            k = k + 1
        Loop
    Next qi
End Sub

' 1 inside, 0 outside, -1 when either reference cannot be placed here (a
' sheet-qualified one, a quoted name) - which the lint never guesses at.
Private Function RefInRange(ByVal cellRef As String, ByVal rangeRef As String) As Long
    Dim parts() As String
    Dim cc As Long, cr As Long
    Dim c1 As Long, r1 As Long, c2 As Long, r2 As Long
    Dim swapTmp As Long
    RefInRange = -1
    If InStr(cellRef, "!") > 0 Or InStr(rangeRef, "!") > 0 Then Exit Function
    If Not SplitA1(cellRef, cc, cr) Then Exit Function
    parts = Split(rangeRef, ":")
    If UBound(parts) = 0 Then
        If Not SplitA1(parts(0), c1, r1) Then Exit Function
        c2 = c1
        r2 = r1
    ElseIf UBound(parts) = 1 Then
        If Not SplitA1(parts(0), c1, r1) Then Exit Function
        If Not SplitA1(parts(1), c2, r2) Then Exit Function
    Else
        Exit Function
    End If
    If c1 > c2 Then
        swapTmp = c1
        c1 = c2
        c2 = swapTmp
    End If
    If r1 > r2 Then
        swapTmp = r1
        r1 = r2
        r2 = swapTmp
    End If
    If cc >= c1 And cc <= c2 And cr >= r1 And cr <= r2 Then
        RefInRange = 1
    Else
        RefInRange = 0
    End If
End Function

' "h12" -> column 8, row 12. False for anything that is not letters then
' digits (at most three letters, as Excel's own columns are).
Private Function SplitA1(ByVal s As String, ByRef colNum As Long, ByRef rowNum As Long) As Boolean
    Dim i As Long
    Dim ch As String, letters As String, digits As String
    s = LCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch Like "[a-z]") And Len(digits) = 0 Then
            letters = letters & ch
        ElseIf (ch Like "[0-9]") And Len(letters) > 0 Then
            digits = digits & ch
        Else
            Exit Function
        End If
    Next i
    If Len(letters) = 0 Or Len(letters) > 3 Then Exit Function
    If Len(digits) = 0 Or Len(digits) > 7 Then Exit Function
    colNum = 0
    For i = 1 To Len(letters)
        colNum = colNum * 26 + (AscW(Mid$(letters, i, 1)) - 96)
    Next i
    rowNum = CLng(digits)
    If rowNum < 1 Then Exit Function
    SplitA1 = True
End Function

' =====================================================================
'  English conditions -> VLA condition text
' =====================================================================

Private Function ParseCond(toks() As String, ByRef pos As Long, ByRef ok As Boolean) As String
    Dim c As String, c2 As String
    Dim ok2 As Boolean
    Dim sp As Long
    Dim w As String
    c = ParseCondSimple(toks, pos, ok)
    If Not ok Then Exit Function
    Do
        w = TokAt(toks, pos)
        If w <> "and" And w <> "or" Then Exit Do
        sp = pos
        pos = pos + 1
        c2 = ParseCondSimple(toks, pos, ok2)
        If Not ok2 Then
            pos = sp
            Exit Do
        End If
        c = "(" & w & " " & c & " " & c2 & ")"
    Loop
    ParseCond = c
    ok = True
End Function

Private Function ParseCondSimple(toks() As String, ByRef pos As Long, ByRef ok As Boolean) As String
    Dim l As String, r As String
    Dim i As Long, hit As Long
    Dim rangeCond As String
    If TryRangeContains(toks, pos, rangeCond) Then
        ParseCondSimple = rangeCond
        ok = True
        Exit Function
    End If
    l = ParseExpr(toks, pos, ok)
    If Not ok Then Exit Function
    ok = False

    ' DF1 (dogfood pass): the five idiomatic conditions read through
    ' the P-layer's predicates instead of hand-assembled comparisons -
    ' the generated VLA now says (blank? x), (zero? (mod x n)),
    ' (positive? (instr ...)) where it used to spell the plumbing.
    ' Expansion makes divisible/contains/does-not-contain emit
    ' byte-identical VBA; is-empty/is-not-empty emit the equivalent
    ' len-trim test (blank?'s own spelling), the one deliberate VBA
    ' change of the pass - predicted in the goldens, proven by the
    ' vocabulary's rewritten-in-lockstep test: lines.
    ' AXM.2: the comparisons in their table's order (CondRow), which tries
    ' the two that take no value first and then the longest phrases first,
    ' the order the chain of tests here had. A control reads the same table.
    For i = 1 To COND_COUNT
        If MatchWords(toks, pos, CondSaid(i)) Then
            hit = i
            Exit For
        End If
    Next
    If hit = 0 Then Exit Function
    If CondAlone(hit) Then
        ParseCondSimple = CondForm(hit, l, "")
        ok = True
        Exit Function
    End If
    r = ParseExpr(toks, pos, ok)
    If Not ok Then Exit Function
    ParseCondSimple = CondForm(hit, l, r)
    ok = True
End Function

' G-TEXT slice 3 (pareto.txt section 12, "contains-text ... extend to
' ranges"): "If range A1:D50 contains "x"" and "If column C does not
' contain "x"". A range or a column contains a text when one of its
' cells' values does, matched exactly as "contains" matches one value -
' in any case - by the same walk "the row of the first cell in ...
' containing" makes (VlaFindText), so a program can ask before it looks.
' Only a range or column reference with the contains words right after
' it takes this road; anything else, a variable that happens to be named
' "column" included, is left untouched for the ordinary condition below,
' so no condition that read before reads differently.
Private Function TryRangeContains(toks() As String, ByRef pos As Long, ByRef cond As String) As Boolean
    Dim kind As String
    kind = TokAt(toks, pos)
    If kind <> "range" And kind <> "column" Then Exit Function
    Dim p As Long
    p = pos + 1
    Dim ref As String
    If Not MatchRefToken(kind, toks, p, ref) Then Exit Function
    Dim negated As Boolean
    If MatchWords(toks, p, "does not contain") Then
        negated = True
    ElseIf Not MatchWords(toks, p, "contains") Then
        Exit Function
    End If
    Dim ok As Boolean
    Dim r As String
    r = ParseExpr(toks, p, ok)
    If Not ok Then Exit Function
    cond = CondFound(negated, CondFindInPlace(kind, ref, r))
    pos = p
    TryRangeContains = True
End Function

Private Function ParseCondReq(toks() As String, ByRef pos As Long) As String
    Dim ok As Boolean
    ParseCondReq = ParseCond(toks, pos, ok)
    If Not ok Then VLA_Messages.RaiseMsg "english-expected-condition", "context", SentenceContext(toks, pos)
End Function

' =====================================================================
'  The comparisons (AXM.2)
'
'  A comparison a condition makes between a value and the value after
'  it. One table, read by If and its kin (ParseCondSimple) and by a
'  control (ParseControl), so that a comparison granted to one is granted
'  to the other. A row is the phrase as a condition says it, its
'  operator, and its idiom where it is no operator (blank, nblank,
'  contains, ncontains, starts, ends or divisible), a bar between them.
'  The rows stand in the order they are tried: the two that take no
'  value, then the longest phrases first. The port's twin is
'  core/src/english/expr.rs, COMPARISONS.
' =====================================================================
Private Function CondRow(ByVal i As Long) As String
    Select Case i
        Case 1: CondRow = "is not empty||nblank"
        Case 2: CondRow = "is empty||blank"
        Case 3: CondRow = "is greater than or equal to|>=|"
        Case 4: CondRow = "is less than or equal to|<=|"
        Case 5: CondRow = "is at least|>=|"
        Case 6: CondRow = "is at most|<=|"
        Case 7: CondRow = "is greater than|>|"
        Case 8: CondRow = "is more than|>|"
        Case 9: CondRow = "is less than|<|"
        Case 10: CondRow = "does not contain||ncontains"
        Case 11: CondRow = "contains||contains"
        Case 12: CondRow = "starts with||starts"
        Case 13: CondRow = "ends with||ends"
        Case 14: CondRow = "is divisible by||divisible"
        Case 15: CondRow = "is not equal to|<>|"
        Case 16: CondRow = "does not equal|<>|"
        Case 17: CondRow = "is not|<>|"
        Case 18: CondRow = "is equal to|=|"
        Case 19: CondRow = "equals|=|"
        Case 20: CondRow = "is|=|"
    End Select
End Function

' The phrase as a condition says it: "is at least".
Private Function CondSaid(ByVal i As Long) As String
    CondSaid = Split(CondRow(i), "|")(0)
End Function

' Its operator, or "" where it is an idiom.
Private Function CondOp(ByVal i As Long) As String
    CondOp = Split(CondRow(i), "|")(1)
End Function

' Its idiom, or "" for an operator.
Private Function CondIdiom(ByVal i As Long) As String
    CondIdiom = Split(CondRow(i), "|")(2)
End Function

' Whether the comparison stands alone, with no value after it.
Private Function CondAlone(ByVal i As Long) As Boolean
    Select Case CondIdiom(i)
        Case "blank", "nblank"
            CondAlone = True
    End Select
End Function

' The condition over a left value and a right one. DF1 (dogfood pass):
' the idiomatic conditions read through the P-layer's predicates, so the
' generated VLA says (blank? x), (zero? (mod x n)), (positive? (instr ...)).
' AXM.14: one of the six operators is asked of the order the runtime's
' VlaCompare gives the two values, which between two numbers is the order
' a cell's formula holds, equal to fifteen digits being equal, and
' between two texts that order too, capitals set aside. A control
' compared so from the item's first slice, and an If and its kin from
' its third, which wrote the operator over the two values until then.
Private Function CondForm(ByVal i As Long, ByVal l As String, ByVal r As String) As String
    Select Case CondIdiom(i)
        Case "nblank": CondForm = "(not (blank? " & l & "))"
        Case "blank": CondForm = "(blank? " & l & ")"
        Case "contains": CondForm = "(positive? (instr 1 " & l & " " & r & " vbtextcompare))"
        Case "ncontains": CondForm = "(zero? (instr 1 " & l & " " & r & " vbtextcompare))"
        Case "starts": CondForm = "(= (instr 1 " & l & " " & r & " vbtextcompare) 1)"
        Case "ends": CondForm = "(= (lcase (right " & l & " (len " & r & "))) (lcase " & r & "))"
        Case "divisible": CondForm = "(zero? (mod " & l & " " & r & "))"
        Case Else: CondForm = "(" & CondOp(i) & " (vlacompare " & l & " " & r & ") 0)"
    End Select
End Function

' A condition's phrase as it is said after must or should, by one rule:
' "is" is "be", "is not" is "not be", "does not" is "not", and a verb
' loses its third person's s ("equals" is "equal", "starts with" is
' "start with").
Private Function CondAfterModal(ByVal said As String) As String
    Dim sp As Long
    Dim verb As String, rest As String
    If said = "is" Then
        CondAfterModal = "be"
    ElseIf Left$(said, 6) = "is not" Then
        CondAfterModal = "not be" & Mid$(said, 7)
    ElseIf Left$(said, 3) = "is " Then
        CondAfterModal = "be " & Mid$(said, 4)
    ElseIf Left$(said, 9) = "does not " Then
        CondAfterModal = "not " & Mid$(said, 10)
    Else
        sp = InStr(said, " ")
        If sp > 0 Then
            verb = Left$(said, sp - 1)
            rest = Mid$(said, sp)
        Else
            verb = said
        End If
        If Right$(verb, 1) = "s" Then verb = Left$(verb, Len(verb) - 1)
        CondAfterModal = verb & rest
    End If
End Function

' Where a text is found in a range or a column, its row, or 0
' (VlaFindText).
Private Function CondFindInPlace(ByVal kind As String, ByVal ref As String, ByVal sought As String) As String
    If kind = "range" Then
        CondFindInPlace = "(vlafindtext (range " & ref & ") " & sought & " ""row"")"
    Else
        CondFindInPlace = "(vlafindtext (columns " & ref & ") " & sought & " ""row"")"
    End If
End Function

' The condition that a search found its text, or found none.
Private Function CondFound(ByVal negated As Boolean, ByVal found As String) As String
    If negated Then
        CondFound = "(zero? " & found & ")"
    Else
        CondFound = "(positive? " & found & ")"
    End If
End Function

' =====================================================================
'  The act seam, and the control, its first arm (AXM.2)
'
'  A sentence is one of four acts, and which one is read from its tokens
'  before a word of it is parsed (RowAct): a question ends with a
'  question mark; a control says must or should as a bare word,
'  anywhere; a topic line ends its row with a colon and opens no block;
'  every other sentence is a directive, the whole grammar before this
'  item. ParseStmt asks the seam once and dispatches on its answer alone,
'  so each later act is one arm there and never a second way in.
'
'  The control is the first arm. "Cell B9 must equal cell C4." is a
'  value, must or should, one of the comparisons a condition makes
'  (CondRow, said after the modal by CondAfterModal) and its value;
'  "Column G should not contain "Unpaid"." is a range or a column
'  searched for a text. A control stands on a row of its own at the top
'  of a program. It is translated to forms the language has: each side
'  read once into a name of the engine's own, the condition over the two
'  names, and one call of the runtime's vlacontrol, handed the row's
'  line, the modal, the comparison as a condition says it, whether it
'  holds, and the two sides. Two values are compared only where each is
'  one value a comparison can take (vlacomparable): an error value, a
'  cell that shows #N/A, would stop the run inside the comparison, so
'  the control is recorded as not checked instead (vlacontrolunchecked).
'  A control reports and never steers: nothing in its translation stops,
'  and it branches on nothing but that. The port's twin is
'  core/src/english/act.rs.
' =====================================================================

' The two words that make a sentence a control. Neither is a name.
Private Function IsModalWord(ByVal t As String) As Boolean
    Select Case t
        Case "must", "should"
            IsModalWord = True
    End Select
End Function

' The words a row that ends with a colon begins with, the engine's own
' and no phrasebook's.
Private Function OpensBlock(ByVal t As String) As Boolean
    Dim w As Variant
    For Each w In EnglishBlockOpeners()
        If t = CStr(w) Then
            OpensBlock = True
            Exit Function
        End If
    Next w
End Function

' LE.12 (found at slice 2): the words a block's first line begins with, the
' engine's own and no phrasebook's, in the order the port holds them
' (OPENERS in core\src\english\act.rs). The one list: OpensBlock reads it,
' and a second reading reads a sentence's misspelled first word as one of
' them. It reads nothing and keeps nothing.
Public Function EnglishBlockOpeners() As Variant
    EnglishBlockOpeners = Array("if", "otherwise", "repeat", "count", "while", "for", "try", "when", "to")
End Function

' The three words a sheet is said with.
Private Function IsSheetWord(ByVal t As String) As Boolean
    Select Case t
        Case "sheet", "tab", "worksheet"
            IsSheetWord = True
    End Select
End Function

' The token of a reference on a sheet named in quotes, 'Q1 Data'!B9,
' which the tokenizer tags as a text.
Private Function IsQuotedSheetCell(ByVal t As String) As Boolean
    If Left$(t, 2) <> Chr$(34) & "'" Then Exit Function
    IsQuotedSheetCell = (InStr(3, t, "'!") > 0)
End Function

' A word that is a cell where a value is read: shaped like one, B2
' (G-PARAPHRASE), or said with its sheet as Excel says it, Summary!B9.
Private Function IsCellSaidBare(ByVal t As String) As Boolean
    If IsCellPart(VLA_Identity.Fold(t)) Then
        IsCellSaidBare = True
    ElseIf InStr(t, "!") > 0 Then
        IsCellSaidBare = RefShapeOk("cell", t)
    End If
End Function

' What the sentence at pos is, from its tokens alone. A raw VLA form is a
' statement of the first gear.
Private Function RowAct(toks() As String, ByVal pos As Long) As Long
    Dim i As Long
    Dim t As String
    Dim sawModal As Boolean, colonEnds As Boolean
    RowAct = ACT_DIRECTIVE
    If Left$(TokAt(toks, pos), 1) = "(" Then Exit Function
    i = pos
    Do
        t = TokAt(toks, i)
        If Len(t) = 0 Then Exit Do
        If t = PARA_TOK Or t = "." Then Exit Do
        If t = "?" Then
            RowAct = ACT_QUESTION
            Exit Function
        End If
        If t = ":" Then
            If ColonEndsRow(toks, i) Then
                colonEnds = True
                Exit Do
            End If
        End If
        If IsModalWord(t) Then sawModal = True
        i = i + 1
    Loop
    If sawModal Then
        RowAct = ACT_CONTROL
    ElseIf colonEnds Then
        If Not OpensBlock(TokAt(toks, pos)) Then RowAct = ACT_TOPIC
    End If
End Function

' A colon with nothing after it on its line. A colon inside a row ("Open
' the file c: reports.") ends nothing.
Private Function ColonEndsRow(toks() As String, ByVal i As Long) As Boolean
    Dim nxt As String
    nxt = TokAt(toks, i + 1)
    If Len(nxt) = 0 Then
        ColonEndsRow = True
    ElseIf nxt = PARA_TOK Then
        ColonEndsRow = True
    Else
        ColonEndsRow = (TokLine(i + 1) > TokLine(i))
    End If
End Function

' A question's arm has not shipped.
Private Sub RefuseQuestion(toks() As String, ByVal pos As Long)
    Claim "a question"
    VLA_Messages.RaiseMsg "english-act-question", "sentence", RenderSentenceAt(toks, pos), "loc", LineTag(pos)
End Sub

' A topic line's arm has not shipped.
Private Sub RefuseTopic(toks() As String, ByVal pos As Long)
    Claim "a topic line"
    VLA_Messages.RaiseMsg "english-act-topic", "sentence", RenderSentenceAt(toks, pos), "loc", LineTag(pos)
End Sub

' One control from pos, as VLA text. atTop says the sentence stands at the
' top of a program, where alone a control may.
Private Function ParseControl(toks() As String, ByRef pos As Long, ByVal pad As String, ByVal atTop As Boolean) As String
    Dim start As Long, m As Long, i As Long, p As Long
    Dim modalWord As String, sentence As String, t As String
    Dim reads As String, said As String, cond As String, allowed As String
    Dim row As String, sides As String, judged As String
    Dim afterOpener As Boolean, compares As Boolean
    Claim "a control"
    start = pos
    m = start
    Do While m <= UBound(toks)
        If IsModalWord(TokAt(toks, m)) Then Exit Do
        m = m + 1
    Loop
    modalWord = TokAt(toks, m)
    sentence = RenderSentenceAt(toks, start)
    ' A control stands alone: not in a block or an action's body, and not
    ' after an opener's comma or colon on its own row.
    If OpensBlock(TokAt(toks, start)) Then
        For i = start To m - 1
            t = TokAt(toks, i)
            If t = "," Or t = ":" Then afterOpener = True
        Next
    End If
    If (Not atTop) Or afterOpener Then
        VLA_Messages.RaiseMsg "english-control-not-alone", "sentence", sentence, "modal", modalWord, "loc", LineTag(m)
    End If
    ' A cell on a sheet named in quotes, 'Q1 Data'!B9, is a text where a
    ' value is read (the tokenizer's B5.3), so a control over one would
    ' compare its words: refused, never read.
    i = start
    Do
        t = TokAt(toks, i)
        If Len(t) = 0 Then Exit Do
        If t = "." Or t = PARA_TOK Then Exit Do
        If IsQuotedSheetCell(t) Then
            VLA_Messages.RaiseMsg "english-control-quoted-sheet", "sentence", sentence, "ref", Mid$(t, 2), "loc", LineTag(i)
        End If
        i = i + 1
    Loop
    ' A search reads its text as text and gives a row's number; a control
    ' of two values compares the values themselves.
    If Not ControlOfAPlace(toks, start, m, modalWord, sentence, reads, said, cond, p) Then
        ControlOfAValue toks, start, m, modalWord, sentence, reads, said, cond, allowed, p
        compares = True
    End If
    If TokAt(toks, p) <> "." Then RefuseControlEnd toks, p, modalWord, sentence
    pos = p + 1
    ' The two names are the program's, declared once with its others.
    AddKeyed mAssigned, CONTROL_LEFT
    AddKeyed mAssigned, CONTROL_RIGHT
    row = mCurLine & " """ & modalWord & """ """ & said & """"
    sides = CONTROL_LEFT & " " & CONTROL_RIGHT
    judged = "(vlacontrol " & row & " " & cond & " " & sides & ")"
    If Len(allowed) > 0 Then
        ' AXM.14 (slice 2): a difference allowed is read into a name of
        ' its own, as the two values are, so that a cell is handed on as
        ' what it holds; and the control is one call, which says for
        ' itself whether its three values are numbers.
        AddKeyed mAssigned, CONTROL_ALLOWED
        judged = "(set! " & CONTROL_ALLOWED & " " & allowed & ") (vlacontrolwithin " & row & " " & sides & " " & _
                 CONTROL_ALLOWED & ")"
    ElseIf compares Then
        judged = "(if (vlacomparable " & sides & ") (then " & judged & ") (else (vlacontrolunchecked " & _
                 row & " " & sides & ")))"
    End If
    ParseControl = pad & "(begin " & reads & " " & judged & ")"
End Function

' "Range A1:D50 must contain x", "column G should not contain x": the
' place searched once, the row found on the left and the text sought on
' the right. False where the sentence does not begin with a range or a
' column and its reference; then nothing is read.
Private Function ControlOfAPlace(toks() As String, ByVal start As Long, ByVal m As Long, ByVal modalWord As String, _
                                 ByVal sentence As String, ByRef reads As String, ByRef said As String, _
                                 ByRef cond As String, ByRef endPos As Long) As Boolean
    Dim kind As String, ref As String, r As String
    Dim p As Long
    Dim negated As Boolean, ok As Boolean
    kind = TokAt(toks, start)
    If kind <> "range" And kind <> "column" Then Exit Function
    p = start + 1
    If Not MatchRefToken(kind, toks, p, ref) Then Exit Function
    If p <> m Then Exit Function
    p = m + 1
    If MatchWords(toks, p, CondAfterModal("does not contain")) Then
        negated = True
    ElseIf Not MatchWords(toks, p, CondAfterModal("contains")) Then
        RefuseControlShape toks, p, modalWord, sentence, "'contain' or 'not contain' after '" & modalWord & "'"
    End If
    r = ParseExpr(toks, p, ok)
    If Not ok Then RefuseControlShape toks, p, modalWord, sentence, "a value to look for"
    reads = "(set! " & CONTROL_RIGHT & " " & r & ") (set! " & CONTROL_LEFT & " " & _
            CondFindInPlace(kind, ref, CONTROL_RIGHT) & ")"
    If negated Then
        said = kind & " does not contain"
    Else
        said = kind & " contains"
    End If
    cond = CondFound(negated, CONTROL_LEFT)
    endPos = p
    ControlOfAPlace = True
End Function

' A value, the modal, a comparison and its value. Or (AXM.14, slice 2) a
' value, the modal, "be within", the difference allowed, "of" and a
' value: then allowed comes back holding the difference as
' VlaControlWithin is handed it, and cond comes back empty.
Private Sub ControlOfAValue(toks() As String, ByVal start As Long, ByVal m As Long, ByVal modalWord As String, _
                            ByVal sentence As String, ByRef reads As String, ByRef said As String, _
                            ByRef cond As String, ByRef allowed As String, ByRef endPos As Long)
    Dim p As Long, i As Long, hit As Long, positive As Long
    Dim l As String, r As String, phrase As String
    Dim ok As Boolean, negated As Boolean
    p = start
    l = ParseExpr(toks, p, ok)
    If (Not ok) Or p <> m Then RefuseControlSubject toks, start, m, modalWord, sentence
    p = m + 1
    negated = (TokAt(toks, p) = "not")
    If negated Then p = p + 1
    ' AXM.14 (slice 2): a difference allowed is said one way, "be within 5
    ' of" or "be within 5% of". "within" anywhere else, and a word that
    ' allows a difference and names no number, are refused by name.
    If TokAt(toks, p) = "be" And TokAt(toks, p + 1) = "within" Then
        ControlWithin toks, l, m, p, negated, modalWord, sentence, reads, said, allowed, endPos
        Exit Sub
    End If
    If TokAt(toks, p) = "within" Or IsVagueWord(TokAt(toks, p)) Then RefuseControlTolerance toks, p, sentence
    If TokAt(toks, p) = "be" And IsVagueWord(TokAt(toks, p + 1)) Then RefuseControlTolerance toks, p + 1, sentence
    ' The comparison as it stands after the modal, the ones that say no
    ' "not" of their own, in the table's order.
    For i = 1 To COND_COUNT
        phrase = CondAfterModal(CondSaid(i))
        If Left$(phrase, 4) <> "not " Then
            If MatchWords(toks, p, phrase) Then
                positive = i
                Exit For
            End If
        End If
    Next
    If positive = 0 Then
        If negated Then
            RefuseControlShape toks, p, modalWord, sentence, "a comparison after '" & modalWord & " not'"
        Else
            RefuseControlShape toks, p, modalWord, sentence, "a comparison after '" & modalWord & "'"
        End If
    End If
    ' "not" is said only where a condition says it: the comparison whose
    ' phrase after the modal is "not" and the positive one's.
    hit = positive
    If negated Then
        hit = 0
        phrase = "not " & CondAfterModal(CondSaid(positive))
        For i = 1 To COND_COUNT
            If CondAfterModal(CondSaid(i)) = phrase Then
                hit = i
                Exit For
            End If
        Next
        If hit = 0 Then
            VLA_Messages.RaiseMsg "english-control-negation", "sentence", sentence, "modal", modalWord, _
                                  "phrase", CondAfterModal(CondSaid(positive)), "loc", LineTag(m)
        End If
    End If
    If CondAlone(hit) Then
        r = """"""
    Else
        If IsVagueWord(TokAt(toks, p)) Then RefuseControlTolerance toks, p, sentence
        r = ParseExpr(toks, p, ok)
        If Not ok Then
            RefuseControlShape toks, p, modalWord, sentence, _
                               "a value after '" & modalWord & " " & CondAfterModal(CondSaid(hit)) & "'"
        End If
    End If
    reads = "(set! " & CONTROL_LEFT & " " & l & ") (set! " & CONTROL_RIGHT & " " & r & ")"
    said = CondSaid(hit)
    cond = CondForm(hit, CONTROL_LEFT, CONTROL_RIGHT)
    endPos = p
End Sub

' AXM.14 (slice 2): "be within 5 of cell C4", "be within 5% of cell C4":
' the difference allowed, the word "of", and the value the first is held
' near. bePos stands at "be"; l is the value before the modal. allowed
' comes back as VlaControlWithin is handed it: the difference as it was
' written, and for a percent the percent itself, said telling which.
Private Sub ControlWithin(toks() As String, ByVal l As String, ByVal m As Long, ByVal bePos As Long, _
                          ByVal negated As Boolean, ByVal modalWord As String, ByVal sentence As String, _
                          ByRef reads As String, ByRef said As String, ByRef allowed As String, ByRef endPos As Long)
    Dim p As Long
    Dim amount As String, r As String
    Dim ok As Boolean
    If negated Then
        VLA_Messages.RaiseMsg "english-control-negation", "sentence", sentence, "modal", modalWord, _
                              "phrase", "be within", "loc", LineTag(m)
    End If
    p = bePos + 2
    ' "within of cell C4": the difference is missing, and "of" is no name for it.
    ok = (TokAt(toks, p) <> "of")
    If ok Then amount = ParseExpr(toks, p, ok)
    If Not ok Then
        RefuseControlShape toks, p, modalWord, sentence, "the difference allowed after 'within', a number or a percent"
    End If
    If TokAt(toks, p) <> "of" Then RefuseControlShape toks, p, modalWord, sentence, "'of' after the difference allowed"
    ' A value says a part in a hundred its own way, "5%" or "5 percent"
    ' (ParsePrim). Said last, it is a percent of the value after "of", and
    ' then it is the whole of the difference allowed: "2 plus 5%" is
    ' refused, since it could be read two ways.
    said = "is within"
    allowed = amount
    If TokAt(toks, p - 1) = "%" Or TokAt(toks, p - 1) = "percent" Then
        allowed = WholePercent(amount)
        If Len(allowed) = 0 Then
            RefuseControlShapeFound bePos + 2, modalWord, sentence, _
                                    "a percent that is the whole of the difference allowed, as in 'within 5% of'", _
                                    "'" & RenderTokens(toks, bePos + 2, p - 1) & "'"
        End If
        said = "is within percent of"
    End If
    p = p + 1
    r = ParseExpr(toks, p, ok)
    If Not ok Then RefuseControlShape toks, p, modalWord, sentence, "a value after 'of'"
    reads = "(set! " & CONTROL_LEFT & " " & l & ") (set! " & CONTROL_RIGHT & " " & r & ")"
    endPos = p
End Sub

' AXM.14 (slice 2): the percent a value's form says, where the whole form
' is one percent: "(/ 5 100)" gives "5", and "(/ (range ""d1"") 100)" its
' range. "" where the form is anything else, "(+ 2 (/ 5 100))".
Private Function WholePercent(ByVal form As String) As String
    Dim inner As String
    If Len(form) < 9 Then Exit Function
    If Left$(form, 3) <> "(/ " Then Exit Function
    If Right$(form, 5) <> " 100)" Then Exit Function
    inner = Mid$(form, 4, Len(form) - 8)
    If IsOneForm(inner) Then WholePercent = inner
End Function

' AXM.14 (slice 2): whether a text is one VLA form and nothing after it:
' a list from its opening parenthesis to the one that closes it, a text
' in quotes, or a word or a number with no space in it. A text in quotes
' is read as the reader reads it, \" and \\ being escapes.
Private Function IsOneForm(ByVal s As String) As Boolean
    Dim i As Long, depth As Long
    Dim c As String
    Dim inText As Boolean
    If Len(s) = 0 Then Exit Function
    i = 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        If inText Then
            If c = "\" Then
                i = i + 1
            ElseIf c = """" Then
                inText = False
                If depth = 0 Then
                    IsOneForm = (i = Len(s))
                    Exit Function
                End If
            End If
        ElseIf c = """" Then
            inText = True
        ElseIf c = "(" Then
            depth = depth + 1
        ElseIf c = ")" Then
            depth = depth - 1
            If depth <= 0 Then
                IsOneForm = (depth = 0 And i = Len(s))
                Exit Function
            End If
        ElseIf depth = 0 Then
            If c = " " Then Exit Function
        End If
        i = i + 1
    Loop
    IsOneForm = (depth = 0 And Not inText)
End Function

' AXM.14 (slice 2): a word that allows a difference and names no number.
' A tolerance is a number, so a control that says one of these is refused
' by name (RefuseControlTolerance).
Private Function IsVagueWord(ByVal t As String) As Boolean
    Select Case t
        Case "roughly", "approximately", "about", "around"
            IsVagueWord = True
    End Select
End Function

' Why no value stands before the modal: many cells at once, a cell said
' with "of sheet", two things joined, or no value at all.
Private Sub RefuseControlSubject(toks() As String, ByVal start As Long, ByVal m As Long, ByVal modalWord As String, _
                                 ByVal sentence As String)
    Dim first As String, quant As String, found As String
    Dim i As Long
    first = TokAt(toks, start)
    Select Case first
        Case "no", "every", "each", "all", "any", "some", "exactly"
            quant = first
        Case "at"
            Select Case TokAt(toks, start + 1)
                Case "most", "least"
                    quant = "at " & TokAt(toks, start + 1)
            End Select
    End Select
    If Len(quant) > 0 Then
        VLA_Messages.RaiseMsg "english-control-quantified", "sentence", sentence, "word", quant, "loc", LineTag(start)
    End If
    For i = start To m - 1
        If TokAt(toks, i) = "of" Then
            If IsSheetWord(TokAt(toks, i + 1)) Then RefuseControlOfSheet start, sentence
        End If
    Next
    For i = start To m - 1
        If TokAt(toks, i) = "and" Or TokAt(toks, i) = "or" Then RefuseControlJoined toks, i, sentence
    Next
    If m > start Then
        found = "'" & RenderTokens(toks, start, m - 1) & "'"
    Else
        found = "nothing"
    End If
    RefuseControlShapeFound start, modalWord, sentence, "a value before '" & modalWord & "'", found
End Sub

' What stands where the control should end.
Private Sub RefuseControlEnd(toks() As String, ByVal p As Long, ByVal modalWord As String, ByVal sentence As String)
    Dim t As String
    t = TokAt(toks, p)
    If t = "and" Or t = "or" Then RefuseControlJoined toks, p, sentence
    If t = "within" Then RefuseControlTolerance toks, p, sentence
    If t = "of" Then
        If IsSheetWord(TokAt(toks, p + 1)) Then RefuseControlOfSheet p, sentence
    End If
    RefuseControlShape toks, p, modalWord, sentence, "the end of the sentence"
End Sub

' A difference allowed that is not said as "be within 5 of": "within" out
' of its place, or a word that allows a difference and names no number
' (IsVagueWord). p stands at the word.
Private Sub RefuseControlTolerance(toks() As String, ByVal p As Long, ByVal sentence As String)
    VLA_Messages.RaiseMsg "english-control-tolerance", "sentence", sentence, "word", TokAt(toks, p), "loc", LineTag(p)
End Sub

' A cell said with "of sheet".
Private Sub RefuseControlOfSheet(ByVal p As Long, ByVal sentence As String)
    VLA_Messages.RaiseMsg "english-control-of-sheet", "sentence", sentence, "loc", LineTag(p)
End Sub

' Two checks joined by "and" or "or".
Private Sub RefuseControlJoined(toks() As String, ByVal p As Long, ByVal sentence As String)
    VLA_Messages.RaiseMsg "english-control-joined", "sentence", sentence, "word", TokAt(toks, p), "loc", LineTag(p)
End Sub

' The control's shape, what was expected at p and what stands there.
Private Sub RefuseControlShape(toks() As String, ByVal p As Long, ByVal modalWord As String, ByVal sentence As String, _
                               ByVal expected As String)
    Dim t As String, found As String
    t = TokAt(toks, p)
    If Len(t) = 0 Or t = "." Or t = PARA_TOK Then
        found = "the end of the sentence"
    Else
        found = "'" & RenderTok(t) & "'"
    End If
    RefuseControlShapeFound p, modalWord, sentence, expected, found
End Sub

Private Sub RefuseControlShapeFound(ByVal p As Long, ByVal modalWord As String, ByVal sentence As String, _
                                    ByVal expected As String, ByVal found As String)
    VLA_Messages.RaiseMsg "english-control-shape", "sentence", sentence, "modal", modalWord, _
                          "expected", expected, "found", found, "loc", LineTag(p)
End Sub

' =====================================================================
'  Sub assembly and bookkeeping
' =====================================================================

Private Function BuildSub(ByVal name As String, stmts As Collection, _
                          Optional ByVal paramSpec As String = "", _
                          Optional ByVal asFunc As Boolean = False) As String
    ' V8: builder - the per-statement loop below grows with the
    ' procedure (main IS the program for a typical script).
    Dim sb As String, sbU As Long
    Dim e As Variant
    Dim instrument As Boolean
    instrument = mStepTracking And stmts.Count > 0
    SbAdd sb, sbU, "(" & IIf(asFunc, "function", "sub") & " " & name & " (" & paramSpec & ")" & vbCrLf
    ' Auto-declare anything assigned but never Created. A Create or a
    ' parameter may shadow an alias (legal VBA); assigning a bare
    ' alias would be a compile error, so refuse it here with words.
    For Each e In mAssigned
        If CollHasKey(mDeclared, CStr(e)) Then
            ' declared locally (Create / parameter) - nothing to do
        ElseIf CollHasKey(mAliasNames, CStr(e)) Then
            ' V1: name the assigning sentence's line. This refusal is
            ' raised during sub assembly, AFTER parsing - LineTag's
            ' token position is long gone - so the line was recorded
            ' at MarkAssigned time instead. Without it, the IDE's
            ' translate-once Check (which retired the prefix loop)
            ' could only attribute this error to the last row.
            Dim aFound As Boolean
            Dim aLine As Variant
            aLine = CollGet(mAssignedLines, CStr(e), aFound)
            If aFound Then mErrLine = CLng(aLine)
            VLA_Messages.RaiseMsg "english-define-value-immutable", "name", e, "loc", IIf(aFound, LineSuf(CLng(aLine)), "")
        Else
            SbAdd sb, sbU, "  (dim " & e & ")" & vbCrLf
        End If
    Next
    If instrument Then SbAdd sb, sbU, "  (on-error goto vla-fail)" & vbCrLf
    For Each e In stmts
        SbAdd sb, sbU, CStr(e) & vbCrLf
    Next
    If instrument Then
        SbAdd sb, sbU, "  " & IIf(asFunc, "(exit-function)", "(exit-sub)") & vbCrLf
        SbAdd sb, sbU, "  (label vla-fail)" & vbCrLf
        SbAdd sb, sbU, "  (vla-report-error)" & vbCrLf
    End If
    ' S1.2 (owner aesthetic revision): the procedure closer stacks on
    ' the last body line, traditional Lisp style - own-line closers
    ' read as Java, the goldens' first audit finding.
    BuildSub = StackCloser(SbText(sb, sbU), ")") & vbCrLf
End Function

' S1.2: append a closer to the LAST line of already-built text
' (strip trailing line breaks, then append). Safe by construction:
' emitted VLA carries no ';' comments, and captured raw rows cannot
' retain one (interior comments force the doesn't-close refusal;
' trailing ones are never captured) - so a stacked closer can never
' be swallowed by a comment.
Private Function StackCloser(ByVal built As String, ByVal closer As String) As String
    Do While Len(built) > 0
        Dim ch As String
        ch = Right$(built, 1)
        If ch <> vbCr And ch <> vbLf Then Exit Do
        built = Left$(built, Len(built) - 1)
    Loop
    StackCloser = built & closer
End Function

Private Sub MarkAssigned(ByVal name As String)
    CheckName name
    AddKeyed mAssigned, name
    ' V1: remember WHERE (first assignment wins - the duplicate key
    ' is silently ignored, which is exactly the semantics wanted).
    ' Nothing-guarded: direct ParseStmt callers (vocab tests, comma
    ' bodies mid-test) can arrive before any EnglishToVla ran.
    If Not mAssignedLines Is Nothing Then
        If mCurLine > 0 Then
            On Error Resume Next
            mAssignedLines.Add CStr(mCurLine), VLA_Identity.Fold(name)
            On Error GoTo 0
        End If
    End If
End Sub

' G-PARAPHRASE: does "Create" begin a sentence about a sheet? "Create a
' [new] sheet ...", a tab or a worksheet. The Create declaration's kinds are
' a number, a text, a value, a list and a lookup, so none begins that way.
Private Function CreateNamesASheet(toks() As String, ByVal pos As Long) As Boolean
    Dim p As Long
    p = pos + 1
    SkipArticles toks, p
    If TokAt(toks, p) = "new" Then p = p + 1
    Select Case TokAt(toks, p)
        Case "sheet", "tab", "worksheet"
            CreateNamesASheet = True
    End Select
End Function

Private Sub MarkDeclared(ByVal name As String)
    CheckName name
    AddKeyed mDeclared, name
End Sub

' VBA reserves these words at the language level: a variable, action,
' or alias with one of these names would be a compile error - the
' class of failure no runtime handler can catch. Refuse in English
' instead. Hyphenated names always dodge the problem (seek-row is
' fine: it becomes seek_row). U.30: the conversions (cbool through
' cverr) and doevents, fix, int, lenb, pset and sgn joined the list -
' VBA's language specification reserves them beside len, abs, date and
' string, and a Dim of one (cVar, VLA.bas's own header) is a bare Syntax
' error. len and abs are refused by IsEngineCallName, below, since the
' generated code calls them too.
Private Function IsReservedName(ByVal n As String) As Boolean
    Dim list As String
    list = " and as boolean byref byval byte call case cbool cbyte ccur cdate cdbl cdec cint circle clng clnglng clngptr close const csng cstr currency cvar cverr date decimal declare dim do doevents double each else elseif empty end enum eqv erase error event exit false fix for friend function get global gosub goto if imp implements in input int integer is lenb let like lock long longlong loop lset me mod new next not nothing null object on open option optional or paramarray preserve print private property pset public put raiseevent redim rem resume return rset scale seek select set sgn single static stop string sub then time to true type typeof unlock until variant wend while with withevents write xor "
    IsReservedName = (InStr(list, " " & VLA_Identity.Fold(n) & " ") > 0)
End Function

' U.30: the names the code Frazaro writes calls by name, bare. A program's
' own name spelled the same takes the call over. In compiled code a
' procedure of the program's answers before VBA's library and Excel's, and
' the interpreter looks the program's procedures up before its builtins
' (EvalDynamicHead), so an action called trim changed every "is empty",
' which compiles to len(trim(...)), on both backends. A variable or
' parameter of the name shadows it inside its procedure, which breaks the
' compiled call alone, while Interpret still answers from its builtins;
' len and abs are reserved outright. Four sources, all the engine's own:
' TryEvalBuiltin's arms (VBA's functions as the interpreter answers them),
' RegisterBuiltinFuncWords's targets (what the engine's function words
' compile to), the Excel objects EvalDynamicHead and ResolveGlobalReceiver
' name, and the words the emitter writes itself (VLA.bas's Array, LBound,
' UBound, Debug.Print, ThisWorkbook and Len; this module's err.description).
' tools/check_engine_call_names.ps1 reads each source and fails when this
' list and theirs differ.
Private Function IsEngineCallName(ByVal n As String) As Boolean
    Dim list As String
    list = " abs activesheet activewindow activeworkbook application array cells columns date day debug err hour inputbox instr isempty lbound lcase left len make-button minute month msgbox now range right round rows thisworkbook time trim ubound ucase vlacount vlafirst vlalast vlapairkey vlapairvalue workbooks worksheets year "
    IsEngineCallName = (InStr(list, " " & VLA_Identity.Fold(n) & " ") > 0)
End Function

' U.30: the refusal for a name the generated code calls. ln is the
' sentence's own line, 0 when there is none (a phrasebook's proofs), as
' RefuseCellShaped's is.
Private Sub RefuseEngineCallName(ByVal n As String, ByVal ln As Long)
    Dim loc As String
    If ln > 0 Then
        mErrLine = ln
        loc = LineSuf(ln)
    End If
    VLA_Messages.RaiseMsg "english-engine-call-name", "name", VLA_Identity.Fold(n), "loc", loc
End Sub

Private Sub CheckName(ByVal n As String)
    If IsReservedName(n) Then
        VLA_Messages.RaiseMsg "english-reserved-word-name", "name", n
    End If
    ' LX.13: a word shaped like a cell - one to three letters, then one
    ' to seven digits, the test a cell slot makes (IsCellPart) - is a
    ' cell, never a name, wherever a name is made. G-PARAPHRASE: a phrase
    ' rule's {v:var} of that shape no longer reaches here. TryPhrase steps
    ' aside before it makes the name, and ParseStmt's walk raises this
    ' lesson when no later rule takes the sentence.
    If IsCellPart(VLA_Identity.Fold(n)) Then RefuseCellShaped VLA_Identity.Fold(n), mCurLine
    If Not mFnNullary Is Nothing Then
        Dim f As Boolean, v As Variant
        v = CollGet(mFnNullary, n, f)
        If f Then
            VLA_Messages.RaiseMsg "english-value-word-name", "name", n
        End If
    End If
    ' U.30: last, so date and time keep the reserved-word refusal and now
    ' the value-word one.
    If IsEngineCallName(n) Then RefuseEngineCallName n, mCurLine
End Sub

' LX.13: the one refusal for a word shaped like a cell where a name is
' made (CheckName) or a value is read (RefuseCellShapedRead). ln is the
' sentence's own line, 0 when there is none (a phrasebook's proofs).
Private Sub RefuseCellShaped(ByVal word As String, ByVal ln As Long)
    Dim loc As String
    If ln > 0 Then
        mErrLine = ln
        loc = LineSuf(ln)
    End If
    VLA_Messages.RaiseMsg "english-cell-shaped-name", "name", word, "cell", CellWordShown(word), "loc", loc
End Sub

' LX.13: values. A sentence that has matched a rule may still read a word
' shaped like a cell as a value - ParsePrimCore turns any word left over
' into a name - and no name of that shape can exist, since CheckName
' refuses each one where it is made. So a bare cell-shaped word in the
' translation is a cell written without the word "cell". Checked on the
' finished translation, after every rule has had its turn. G-PARAPHRASE:
' ParsePrimCore's last arm now reads such a word as the cell, so this
' finds only what another path leaves bare.
Private Sub RefuseCellShapedRead(ByVal vla As String, ByVal ln As Long)
    Dim word As String
    word = FirstCellShapedWord(vla)
    If Len(word) > 0 Then RefuseCellShaped word, ln
End Sub

' LX.13: the first bare word in VLA text that is shaped like a cell, or "".
' Quoted text is skipped (a reference slot's cell is always quoted); a
' :keyword, a dotted member and a sheet-qualified word are never shaped
' like a cell, so IsCellPart itself turns them away.
Private Function FirstCellShapedWord(ByVal vla As String) As String
    Dim i As Long, n As Long, ch As String, word As String
    n = Len(vla)
    i = 1
    Do While i <= n
        ch = Mid$(vla, i, 1)
        If ch = """" Then
            i = i + 1
            Do While i <= n
                ch = Mid$(vla, i, 1)
                If ch = "\" Then
                    i = i + 2
                ElseIf ch = """" Then
                    Exit Do
                Else
                    i = i + 1
                End If
            Loop
            i = i + 1
        ElseIf ch = "(" Or ch = ")" Or ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Then
            i = i + 1
        Else
            word = ""
            Do While i <= n
                ch = Mid$(vla, i, 1)
                If ch = "(" Or ch = ")" Or ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Or ch = """" Then Exit Do
                word = word & ch
                i = i + 1
            Loop
            If IsCellPart(VLA_Identity.Fold(word)) Then
                FirstCellShapedWord = VLA_Identity.Fold(word)
                Exit Function
            End If
        End If
    Loop
End Function

' LX.13: a cell-shaped word as a cell is written, its letters in capitals.
' ASCII only, VLA_Identity.Fold's mirror, so the words shown never depend
' on the machine's locale (SD-8).
Private Function CellWordShown(ByVal word As String) As String
    Dim buf As String, i As Long, c As Long
    buf = word
    For i = 1 To Len(buf)
        c = AscW(Mid$(buf, i, 1))
        If c >= 97 And c <= 122 Then Mid$(buf, i, 1) = ChrW$(c - 32)
    Next i
    CellWordShown = buf
End Function

' B4: one name, one definition. A second 'To' with a used name - sub
' or value-returning - would become two VBA procedures and crash the
' user into a compile error no handler can catch; a name that is
' already a function word ('length', 'count', or one this program
' defined) would silently shadow it. Refuse both with words, before
' anything is generated. LX.14 (call 2): a vocabulary's own "<word> of"
' is no longer refused - the program's definition masks it inside the
' program, and Check notes it (MaskVocabOfWord) - since a phrasebook
' grows every release and a refusal would break a shipped program the
' day its word arrived. The engine's words, a closed set, still refuse.
Private Sub CheckDupAction(ByVal name As String, ByVal namePos As Long)
    Dim n As String
    n = VLA_Identity.Fold(name)
    Dim e As Variant
    If Not mActNames Is Nothing Then
        For Each e In mActNames
            If CStr(e) = n Then VLA_Messages.RaiseMsg "english-action-name-taken", "name", name, "loc", LineTag(namePos)
        Next
    End If
    If Not mFnActNames Is Nothing Then
        For Each e In mFnActNames
            If CStr(e) = n Then VLA_Messages.RaiseMsg "english-action-name-taken", "name", name, "loc", LineTag(namePos)
        Next
    End If
    If IsFnWord(mFnOf, n) Or IsFnWord(mFnNullary, n) Then
        If Not IsMaskableFnWord(n) Then
            VLA_Messages.RaiseMsg "english-action-name-means-something", "name", name, "loc", LineTag(namePos)
        End If
    End If
    If IsUsingFn(n) Then
        VLA_Messages.RaiseMsg "english-action-name-taken", "name", name, "loc", LineTag(namePos)
    End If
End Sub

' Is this word a using-style value action defined by this program?
' Total on any state (Nothing-safe) - direct ParseStmt callers (tests,
' comma bodies) run without EnglishToVla's init.
Private Function IsUsingFn(ByVal word As String) As Boolean
    ' CollHasKey, not CollGet: the stored value is a Collection, and
    ' Let-copying an object Variant invokes a default property that
    ' Collections do not have (error 438). Set-vs-Let, absorbed once
    ' more - existence is all this asks.
    If mFnUsingNames Is Nothing Then Exit Function
    IsUsingFn = CollHasKey(mFnUsingNames, VLA_Identity.Fold(word))
End Function

Private Function InParamList(pNames As Collection, ByVal word As String) As Boolean
    If pNames Is Nothing Then Exit Function
    Dim e As Variant
    For Each e In pNames
        If CStr(e) = VLA_Identity.Fold(word) Then
            InParamList = True
            Exit Function
        End If
    Next
End Function

Private Function JoinParamNames(pNames As Collection) As String
    Dim e As Variant
    For Each e In pNames
        If Len(JoinParamNames) > 0 Then JoinParamNames = JoinParamNames & ", "
        JoinParamNames = JoinParamNames & CStr(e)
    Next
End Function

Private Sub AddKeyed(col As Collection, ByVal s As String)
    On Error Resume Next
    col.Add s, VLA_Identity.Fold(s)
    On Error GoTo 0
End Sub

' IN.7 (button-click half): turns a free-text button caption into the
' suffix of its internal handler proc name ("on:click:" & this). A
' caption is free text - spaces, punctuation, anything a real Excel
' button caption allows - but the VLA reader's own token boundaries
' (space/tab/CR/LF, "(", ")", ";", '"') cannot survive inside a
' single symbol token, and VBA's identifier rules are stricter still.
' Folding everything outside A-Z/a-z/0-9/_ to '_' satisfies both at
' once - deliberately NOT VLA.bas's own SymName (which preserves '.'
' for dotted member access; a literal '.' in a caption would silently
' become member-access syntax instead of a name character, exactly
' the untrappable-modal risk this whole feature exists to avoid).
' Twin of the identical helper in VLA.bas's EmitStmt "make-button"
' case, which must recompute this SAME slug from nothing but the
' caption in its own call, independently of this parse (CollGet's own
' neighboring comment: "each module stays self-contained").
Private Function ClickHandlerSlug(ByVal caption As String) As String
    Dim i As Long, n As Long, c As String
    Dim buf As String
    n = Len(caption)
    For i = 1 To n
        c = Mid$(caption, i, 1)
        If (c >= "a" And c <= "z") Or (c >= "A" And c <= "Z") Or (c >= "0" And c <= "9") Or c = "_" Then
            buf = buf & c
        Else
            buf = buf & "_"
        End If
    Next i
    ClickHandlerSlug = buf
End Function

' Keyed Collection lookup that reports absence instead of raising.
' (A twin of the helper in VLA.bas, which is Private there and thus
' invisible to this module - each module stays self-contained.)
Private Function CollGet(col As Collection, ByVal key As String, ByRef found As Boolean) As Variant
    On Error GoTo missing
    If IsObject(col.Item(VLA_Identity.Fold(key))) Then
        Set CollGet = col.Item(VLA_Identity.Fold(key))
    Else
        CollGet = col.Item(VLA_Identity.Fold(key))
    End If
    found = True
    Exit Function
missing:
    found = False
End Function

' G0's own hazard, a third module in: "target = expr" where expr is a
' Variant that happens to hold an object (CollGet's own return, when
' the stored item is a Collection) raises 450 ("wrong number of
' arguments") - VBA tries the object's hidden zero-argument default
' member (a Collection's is Item, which takes one) rather than just
' copying the reference. AssignVar branches on IsObject and picks Set
' or Let itself so no caller has to. (A twin of the helper in VLA.bas
' and VLA_Interpreter.bas, each Private and thus invisible here - see
' CollGet's own neighboring comment: "each module stays self-
' contained.")
Private Sub AssignVar(ByRef target As Variant, ByVal v As Variant)
    If IsObject(v) Then
        Set target = v
    Else
        target = v
    End If
End Sub

Private Function CollHasKey(col As Collection, ByVal key As String) As Boolean
    ' Object-safe existence probe. The old Let-copy (v = col.Item(k))
    ' raised 438 on OBJECT items - inside the error trap - so stored
    ' Collections reported as missing: B6.1 shipped with using-call
    ' parameter lists invisible to their own lookup, and the five
    ' using-form pins caught it on their maiden run. IsObject takes
    ' its argument as a Variant, copying an object REFERENCE without
    ' the default-property coercion, so existence is proven for
    ' object and plain items alike. (Set-vs-Let's third appearance
    ' in this registry family; see also CollGet and IsUsingFn.)
    On Error GoTo missing
    Dim isObj As Boolean
    isObj = IsObject(col.Item(VLA_Identity.Fold(key)))
    CollHasKey = True
    Exit Function
missing:
End Function

' Escape a raw string into a VLA string literal (\" and \\ escapes).
Private Function VlaStringLit(ByVal content As String) As String
    Dim c As String
    c = Replace(content, "\", "\\")
    c = Replace(c, """", "\""")
    VlaStringLit = """" & c & """"
End Function

' =====================================================================
'  Vocabulary files: load many phrase rules from a standalone file.
'
'  File format - every directive is a parenthesized form, and ";"
'  starts a comment. (Corrected while building F.10: this header
'  still described the "pattern =>" line format that F.13 RETIRED -
'  see EnglishLoadVocabularyText's own note, "No custom line/paren
'  scanning left here at all - forms are the only path." Nothing
'  reads the old shape any more, so the example below is the real
'  one.)
'      ; a comment
'      (english-vla
'          "put {e:expr} into cell {r:cell}"
'          (set! (range {r}) {e}))
'  A rule's own source language rides in the head (english-vla,
'  espanol-vla, ...); english-function's target is a bare atom,
'  because it names a function rather than English prose. Rules
'  register in file order, after the prelude and anything loaded
'  earlier. A phrasebook may declare its own preconditions with
'  (requires-version "X") - see this module's F.10 section.
'
'  Typical setup for a reload button:
'      EnglishResetGrammar
'      EnglishLoadVocabulary ThisWorkbook.Path & "\vocab\office.vocab"
'      EnglishLoadVocabulary ThisWorkbook.Path & "\vocab\finance.vocab"
' =====================================================================

' Load rules from a file. Returns the number of rules added.
Public Function EnglishLoadVocabulary(ByVal filePath As String) As Long
    VLA_Provenance.VlaClosedToCells "EnglishLoadVocabulary"
    EnsureInit
    If Len(Dir$(filePath)) = 0 Then
        VLA_Messages.RaiseMsg "english-vocab-file-not-found", "path", filePath
    End If
    Dim text As String
    text = VocabReadFile(filePath)

    ' F.10: both requires- gates run BEFORE SEC.2's raw prompt, so a
    ' phrasebook this build cannot run is refused outright rather than
    ' being refused only after the user has been asked to approve raw
    ' VBA access for it. The pure half runs first (version-first
    ' ordering holds across both sites, not just within one), then the
    ' consent-shaped half. EnglishLoadVocabularyText re-runs the pure
    ' half below - it is idempotent, and that is where the host-free
    ' translate path gets its own gate.
    VocabRequiresCheckPure text, filePath
    VocabRequiresCheckCapability text, filePath

    ' SEC.2: gate BEFORE a single rule from this file registers - see
    ' the raw-consent block above EnglishLoadVocabularyText for the
    ' full design and why this is the right chokepoint, not that
    ' shared, documented-host-free function.
    If VocabTextHasRawForm(text) Then
        Dim contentHash As String
        contentHash = EnglishSourceHash(filePath)

        ' D1-shaped capture (VLA_IDE.bas's own CaptureHost): ActiveWorkbook,
        ' never ThisWorkbook - inside a built .xlam, ThisWorkbook is the
        ' add-in itself ("add-ins never appear [as ActiveWorkbook], which
        ' is why [CaptureHost] was never ThisWorkbook" - that function's
        ' own comment). Using ThisWorkbook here would silently turn
        ' "approve for this workbook" into "approve for every workbook
        ' this add-in ever serves," defeating the whole point of the
        ' narrower option. Captured once, before the prompt below, not
        ' re-read after - a live dialog round-trip is exactly the kind of
        ' pause a focus change could land in.
        Dim hostWb As Workbook
        Set hostWb = ActiveWorkbook

        If Not VlaRawConsentGranted(contentHash, hostWb) Then
            Dim choice As Long
            choice = VlaAskRawConsent(filePath)
            Select Case choice
                Case RawConsentWorkbook
                    VlaRawConsentRecordWorkbook contentHash, hostWb
                Case RawConsentDevice
                    VlaRawConsentRecordDevice contentHash
                Case Else
                    VLA_Messages.RaiseMsg "english-vocab-raw-consent-declined", "source", filePath
            End Select
        End If
    End If

    EnglishLoadVocabulary = EnglishLoadVocabularyText(text, filePath)
End Function

' GEXPANDER.1: owner reversal of GEXPANDER.0's own original design -
' "every phrasebook load writes a fully macro-expanded sibling
' automatically" was adjudicated overkill (99.99% of loads never want
' one) and is GONE from EnglishLoadVocabulary above. The expanded text
' itself is still exactly what it always was - not a separate artifact
' from the grammar, a pure, deterministic function of the forms
' EnglishLoadVocabularyText just finished registering (mLastExpandedBlob,
' built fresh by the EnglishLoadVocabularyText call below, never carried
' over from an earlier load) - only WHEN it gets produced changed: now
' a deliberate, occasional, human-triggered export (VLA_IDE.bas's
' EnglishIdeExportExpandedVocabulary, a Save-As dialog on every click,
' the same category as the file-to-file Translate to VLA/VBA pipeline
' below), never an automatic side effect a self-test or VlaWriteGoldens
' run would trip over. Always
' reloads fresh (EnglishResetGrammar + EnglishLoadVocabulary) rather
' than trusting whatever happened to be loaded last, so the exported
' text is guaranteed to reflect vocabPath's own CURRENT on-disk content
' at export time, never a stale in-session snapshot.
Public Function EnglishExpandedVocabularyText(ByVal vocabPath As String) As String
    VLA_Provenance.VlaClosedToCells "EnglishExpandedVocabularyText"
    EnglishResetGrammar
    EnglishLoadVocabulary vocabPath

    ' Owner correction (kept from GEXPANDER.0): the header names the
    ' source by its bare filename (Dir$ strips the directory), never a
    ' machine-specific absolute path, and carries source-size but not
    ' mtime - see ExpandedSiblingPath's own neighbor note below and
    ' BETA_REARVIEW.md's G-EXPANDER entry for the full reasoning (both
    ' still apply unchanged; only the automatic-write half was reversed).
    ' 0.5.1 (owner call, 2026-09-07): the staleness stamp is a hash over the
    ' source's NON-WHITESPACE bytes, not its byte size. The byte size read a
    ' Lint VLA re-indent, a CRLF/LF checkout difference, or any other
    ' whitespace-only touch as "stale", and Beta's history shows what that
    ' cost: at least four commits to english_expanded.vla changed nothing
    ' but the stamp line (one titled "Re-stamp ... source-size"). Whitespace
    ' between tokens never changes what the phrasebook means, so it must
    ' not change whether the export of it counts as current. Computed from
    ' raw file bytes on both sides (here and tools/check_rule_coverage.ps1's
    ' Get-SourceHash), so no text-encoding step can make the two disagree.
    ' 0.5.3 (SEC.11): the same non-whitespace byte stream, but SHA-256 over
    ' it instead of a 32-bit polynomial, stamped with an explicit "sha256:"
    ' prefix so old and new stamps can never be confused for one another.
    ' check_rule_coverage.ps1 still READS the old 8-hex stamp (and the
    ' older byte-size one before it) - an artifact exported before this
    ' change keeps working and is upgraded by its next re-export, exactly
    ' how the byte-size stamp was retired in 0.5.1.
    Dim stamp As String
    stamp = "; GENERATED by EnglishExpandedVocabularyText from " & Dir$(vocabPath) & _
        " - do not hand-edit, re-export via Export Expanded Phrasebook if the source changes." & vbCrLf & _
        "; source-hash: " & EnglishSourceHash(vocabPath) & " - hash of the CURRENT source file's non-whitespace bytes (re-indenting or re-saving the source never changes it); a mismatch means this export is stale for it; re-export before trusting it." & vbCrLf & vbCrLf

    ' GEXPANDERLINT.0: the owner's own standing preference - every .vla
    ' this project writes is linted by default, the expanded artifact
    ' included, not just the two hand-edited corpus files VlaLintCheck
    ' already gates. mLastExpandedBlob (GEXPANDER.0's own flat, one-
    ' line-per-directive text, "; row:" tags included) is already valid
    ' house-style INPUT - VLA_Lint.SplitSegments reads a comment line or
    ' a balanced-paren form per line either way - so this is a straight
    ' reuse, not a second formatter: VLA_Lint.VlaLintFormat re-flows the
    ' same forms this pass already built, never re-derives them.
    EnglishExpandedVocabularyText = stamp & VLA_Lint.VlaLintFormat(mLastExpandedBlob)
End Function

' The identity of a phrasebook's CONTENT, used for two different jobs:
' the staleness stamp EnglishExpandedVocabularyText writes (and
' tools/check_rule_coverage.ps1 verifies), and - the load-bearing one -
' the key SEC.2's raw-consent records are filed under.
'
' 0.5.3 (SEC.11): this is now SHA-256, emitted as
' "sha256:<64 uppercase hex> over N non-whitespace bytes". Until 0.5.3 it
' was h = (h * 31 + b) mod 2^32, a Java-string-hash-class polynomial
' rendered as eight hex digits. That was fine for the staleness job and
' completely inadequate for the consent job: second preimages against a
' 31-polynomial are constructible BY HAND (flip two bytes of a ; comment
' so the running value lands back where it was), so a grant a person gave
' to a phrasebook they had actually read transferred, silently, to a
' crafted phrasebook they had never seen. See VLA_Digest.bas for the
' digest itself, and for why it is 150 lines of VBA arithmetic rather
' than the CreateObject("System.Security.Cryptography.SHA256Managed")
' SEC.11 was minted proposing - that class does not activate on the
' owner's own machine, or on a default Windows 11.
'
' WHAT IS HASHED, decided deliberately rather than inherited. Only bytes
' that are NOT tab, LF, CR or space take part - exactly the filter the
' polynomial used. Keeping it is a real decision with a real reason:
' .gitattributes checks .bas and .vla out as CRLF while the repository
' stores LF, so a raw whole-file digest would give ONE phrasebook two
' different identities on two machines - re-prompting for consent that
' was already granted, and marking every exported artifact stale, purely
' because of how a file was checked out. It costs nothing
' cryptographically: an attacker searching for a second preimage was
' always free to vary the non-whitespace bytes, and that is the entire
' space SHA-256 is hard over. Whitespace between tokens has never changed
' what a phrasebook MEANS, so it must not change what it IS.
'
' N (the count of participating bytes) is kept as a cheap human-readable
' second opinion, not as security - it was never load-bearing and is not
' now.
'
' Whole-file BYTES, never decoded text, on both sides: a UTF-8 BOM or a
' non-ASCII character hashes identically here and in PowerShell because
' neither side decodes anything.
'
' THE TWIN. Get-SourceHash in tools/check_rule_coverage.ps1 must produce
' the same digest for the same file. That agreement is no longer held
' together by this comment alone - tools/check_hash_twin.ps1 pins both
' sides to the same written-down vectors, and fails if either drifts.
Public Function EnglishSourceHash(ByVal filePath As String) As String
    VLA_Provenance.VlaClosedToCells "EnglishSourceHash"
    Dim f As Integer
    f = FreeFile
    Open filePath For Binary Access Read As #f
    Dim n As Long
    n = LOF(f)
    Dim buf() As Byte
    If n > 0 Then
        ReDim buf(0 To n - 1)
        Get #f, , buf
    End If
    Close #f
    Dim counted As Long, hx As String
    hx = VLA_Digest.VlaSha256HexSkippingWhitespace(buf, n, counted)
    EnglishSourceHash = "sha256:" & hx & " over " & counted & " non-whitespace bytes"
End Function

' AS.1: "Phrasebook Test Coverage" - which rules have no test-success;
' which have only one. The VBA-native answer, not tools/check_rule_
' coverage.ps1's own weaker substitute: that script attributes a test to
' a rule by TEXT POSITION in an exported artifact (a heuristic, stated as
' such in its own header) - this function counts real FIRINGS, straight
' from mRuleTestCounts, which RunVocabTest already populates from
' mLastRuleIdx (TryPhrase's own real match, not a text-adjacency guess).
' Same fresh-load contract as EnglishExpandedVocabularyText - no
' staleness is possible here at all, because nothing is cached; every
' call re-derives the answer from vocabPath's own current content.
Public Function EnglishRuleCoverageReport(ByVal vocabPath As String) As String
    VLA_Provenance.VlaClosedToCells "EnglishRuleCoverageReport"
    EnglishResetGrammar
    EnglishLoadVocabulary vocabPath

    Dim r As String
    r = "=== PHRASEBOOK TEST COVERAGE: " & Dir$(vocabPath) & " ===" & vbCrLf
    Dim ruleCount As Long
    ruleCount = mPatItems.Count - mPreludeCount   ' EnglishVocabStats's own convention
    r = r & "Rules: " & ruleCount & vbCrLf & vbCrLf

    ' firedTotal walks EVERY loaded rule, prelude included - any real
    ' TryPhrase match (an mRuleTestCounts entry) means the test fired an
    ' actual phrase rule, core built-in or not; only the true remainder
    ' (mTestsRun - firedTotal) is genuinely structural (if/repeat/create
    ' a number/..., forms TryPhrase never sees at all). The zero/one/2+
    ' BUCKETING below, by contrast, only walks THIS PHRASEBOOK'S OWN
    ' rules (index > mPreludeCount), the same convention
    ' EnglishVocabStats already uses for "loaded: N rules" - a core
    ' rule's own coverage isn't this report's job; english.vla didn't
    ' write it.
    Dim firedTotal As Long
    Dim i As Long
    For i = 1 To mPatItems.Count
        Dim found0 As Boolean
        Dim cur0 As Variant
        cur0 = CollGet(mRuleTestCounts, "r" & i, found0)
        If found0 Then firedTotal = firedTotal + CLng(cur0)
    Next

    Dim zero As String, one As String
    Dim zeroCount As Long, oneCount As Long, twoPlusCount As Long
    For i = mPreludeCount + 1 To mPatItems.Count
        Dim found As Boolean
        Dim cur As Variant
        cur = CollGet(mRuleTestCounts, "r" & i, found)
        Dim n As Long
        n = 0
        If found Then n = CLng(cur)
        Dim line As String
        line = "  " & mPatTexts.Item(i) & " [" & RuleSourceOf(i) & "]" & vbCrLf
        Select Case n
            Case 0
                zero = zero & line
                zeroCount = zeroCount + 1
            Case 1
                one = one & line
                oneCount = oneCount + 1
            Case Else
                twoPlusCount = twoPlusCount + 1
        End Select
    Next

    r = r & "--- Zero tests, " & zeroCount & " rule(s) ---" & vbCrLf & zero & vbCrLf
    r = r & "--- Exactly one test, " & oneCount & " rule(s) ---" & vbCrLf & one & vbCrLf

    r = r & "test-fail proofs (file-level, never attributed to a rule): " & mFailsRun & vbCrLf
    r = r & "test-success proofs for a structural form, not a phrase rule: " & _
            (mTestsRun - firedTotal) & vbCrLf & vbCrLf

    r = r & "=== SUMMARY: " & twoPlusCount & "/" & ruleCount & " rules have 2+ tests; " & _
            oneCount & " have exactly one; " & zeroCount & " have zero ==="
    EnglishRuleCoverageReport = r
End Function

' "english.vla" -> "english_expanded.vla"; a source with no extension
' gets a bare "_expanded" suffix rather than a bogus trailing dot.
' Public (GEXPANDER.1): now also the SUGGESTED filename for the Export
' Expanded Vocabulary save dialog (VLA_IDE.bas), a genuine cross-module
' caller, not just this module's own former auto-write path.
Public Function ExpandedSiblingPath(ByVal filePath As String) As String
    Dim dotPos As Long, slashPos As Long
    dotPos = InStrRev(filePath, ".")
    slashPos = InStrRev(filePath, "\")
    If dotPos > slashPos Then
        ExpandedSiblingPath = Left$(filePath, dotPos - 1) & "_expanded" & Mid$(filePath, dotPos)
    Else
        ExpandedSiblingPath = filePath & "_expanded"
    End If
End Function

' AS.1: the SUGGESTED filename for the Phrasebook Test Coverage save
' dialog (VLA_IDE.bas) - same sibling-naming shape as ExpandedSiblingPath
' above, but a fixed .txt extension: a coverage report is prose, never
' valid VLA source, so it should never masquerade as a re-importable
' .vla file the way an _expanded sibling legitimately can.
Public Function CoverageReportPath(ByVal filePath As String) As String
    Dim dotPos As Long, slashPos As Long
    dotPos = InStrRev(filePath, ".")
    slashPos = InStrRev(filePath, "\")
    If dotPos > slashPos Then
        CoverageReportPath = Left$(filePath, dotPos - 1) & "_coverage.txt"
    Else
        CoverageReportPath = filePath & "_coverage.txt"
    End If
End Function

' =====================================================================
'  The readings: every sentence a phrasebook offers, and what is made
'  of each
' =====================================================================
' A proof holds one sentence to one translation, and only a sentence
' somebody wrote a proof for. The readings ask the others too: every
' shape of every rule (ExpandedSignatures), the engine's own rules
' first, made a sentence as the audit makes one (SignatureToSentence),
' once with each reference a name in quotes and once with each a bare
' token of its own shape; and after them every proof's sentence in the
' order loaded, a refusal's proof among them. A sentence is asked once,
' by its fold, and read alone, as a proof's sentence is read
' (RunVocabTest's translation). A row a sentence, a form on a line, in
' the order asked:
'     (asked "<the sentence>" (read "<the rule's pattern>" <the VLA>))
'     (asked "<the sentence>" (read engine <the VLA>))
'     (asked "<the sentence>" (refused <the refusal's id>))
' the VLA with its white space as a proof compares it (NormalizeWs), and
' the word engine where a form of the engine's own read the sentence and
' no rule did.
'
' The port writes the same rows of the same text (core/src/english/
' readings.rs, english_readings_report) and is held to this engine's by
' the file VLA_Tests.VlaWriteReadingsGolden writes: the two engines on
' every sentence the rules can make, where the proofs hold them on the
' sentences somebody wrote. So the sentences and their order here are the
' port's, and a change to either is a change to both.
'
' A fresh load, as EnglishRuleCoverageReport's: the grammar is reset and
' the text loaded under sourceName, so the grammar holds that phrasebook
' alone afterwards and no translation's state, and a phrasebook whose
' proof fails has no readings (the load's refusal goes to the caller). A
' Sub, since a test calls it and no cell can: the rows come back in
' report, parted by a line break with none after the last, and summary
' says how many sentences were read each way.
Public Sub EnglishReadingsInto(ByVal text As String, ByVal sourceName As String, _
                               ByRef report As String, ByRef summary As String)
    EnglishResetGrammar
    Set mProofSentences = New Collection    ' asking: the load below keeps its proofs' sentences
    EnglishLoadVocabularyText text, sourceName

    ' The sentences, each once, in the order offered.
    Dim sentences As New Collection
    Dim seen As New Collection
    Dim idx As Long
    Dim ruleSigs As Collection
    Dim sigv As Variant
    For idx = 1 To mPatItems.Count
        Set ruleSigs = ExpandedSignatures(mPatItems.Item(idx))
        For Each sigv In ruleSigs
            ReadingsOffer sentences, seen, SignatureToSentence(CStr(sigv))
            ReadingsOffer sentences, seen, SignatureToSentence(CStr(sigv), True)
        Next
    Next
    Dim proved As Variant
    For Each proved In mProofSentences
        ReadingsOffer sentences, seen, CStr(proved)
    Next
    Set mProofSentences = Nothing

    ' The session's settings are set aside for the walk and put back after
    ' it. A sentence is read as a fresh translation reads one, step
    ' tracking on and line marks off (EnsureInit's defaults), and a reading
    ' is no program's use of a rule (S2).
    Dim keptTracking As Boolean, keptMarks As Boolean, keptSuspended As Boolean
    keptTracking = mStepTracking
    keptMarks = mLineMarks
    keptSuspended = mUsageSuspended
    mStepTracking = True
    mLineMarks = False
    mUsageSuspended = True

    Dim buf As String, used As Long
    Dim byRule As Long, byEngine As Long, refused As Long, stopped As Long
    Dim asked As Variant
    For Each asked In sentences
        If used > 0 Then SbAdd buf, used, vbCrLf
        SbAdd buf, used, "(asked " & VlaStringLit(CStr(asked)) & " " & _
                         ReadingSideOf(CStr(asked), byRule, byEngine, refused, stopped) & ")"
    Next

    ReadingsFreshState                      ' the last sentence's state is nobody's
    mStepTracking = keptTracking
    mLineMarks = keptMarks
    mUsageSuspended = keptSuspended

    report = SbText(buf, used)
    summary = sentences.Count & " sentences, " & byRule & " read by a rule, " & byEngine & _
              " by a form of the engine's own, " & refused & " refused"
    If stopped > 0 Then
        summary = summary & ", and " & stopped & " stopped by an error that is no refusal"
    End If
End Sub

' One sentence offered to the readings: taken unless a sentence of the same
' fold was taken before it, whose spelling is then the one asked.
Private Sub ReadingsOffer(ByVal sentences As Collection, ByVal seen As Collection, ByVal sentence As String)
    Dim key As String
    key = ReadingsKey(sentence)
    If CollHasKey(seen, key) Then Exit Sub
    seen.Add True, key
    sentences.Add sentence
End Sub

' A sentence's key among the sentences asked: its fold, a character four
' hex digits, after a letter so that no key is empty. A Collection compares
' its keys without case and by the locale's rules, which are not the fold's
' (VLA_Identity); written so, two keys are one only where the folds are
' equal character for character, which is how the port's set compares.
Private Function ReadingsKey(ByVal sentence As String) As String
    Dim folded As String
    folded = VLA_Identity.Fold(sentence)
    Dim key As String
    Dim i As Long
    key = "k"
    For i = 1 To Len(folded)
        key = key & Right$("000" & Hex$(AscW(Mid$(folded, i, 1)) And &HFFFF&), 4)
    Next
    ReadingsKey = key
End Function

' The engine as a translation finds it before its first sentence, with the
' program's own records set aside: what EnglishToVla sets at its start,
' and the calls, the rule cells and the questions Nothing, which their
' recorders take for "outside a translation", as the audit sets them.
' Before each sentence of the readings, so that a sentence is read alone:
' nothing an earlier one declared, opened or defined is part of its
' reading, and nothing the session's last translation left. (The port
' reads each with a parser of its own, Parser::new.) A program's own
' function words need no undoing here: the reset before the load dropped
' them, and no sentence read by ParseStmt defines one.
Private Sub ReadingsFreshState()
    mStepCount = 0
    mErrLine = 0
    mUnreadAt = 0
    mSrcLines = Empty
    Set mStepTexts = New Collection
    Set mActNames = New Collection
    Set mActParams = New Collection
    Set mActReq = New Collection
    Set mCallNames = Nothing
    Set mCallArgs = Nothing
    Set mCallTexts = Nothing
    Set mCallLines = Nothing
    Set mRuleCellRels = Nothing
    Set mRuleCellAddrs = Nothing
    Set mRuleCellBodies = Nothing
    Set mRuleCellTables = Nothing
    Set mRuleCellLines = Nothing
    Set mRuleCellFirst = Nothing
    Set mAskRels = Nothing
    Set mAskRanges = Nothing
    Set mAskLines = Nothing
    Set mAliasNames = New Collection
    mAliasDefs = ""
    Set mLoopStack = New Collection
    mTryCount = 0
    mInFuncDef = False
    mInRecovery = False
    mSawSheetChangeEvent = False
    Set mClickCaptions = New Collection
    Set mClickSlugs = New Collection
    Set mClickNames = New Collection
    Set mClickProcs = New Collection
    Set mFnActNames = New Collection
    Set mFnUsingNames = New Collection
    Set mFnUsingReq = New Collection
    Set mAssignedLines = New Collection
    mCurLine = 0
    mTopSentence = False
    Set mDictNames = New Collection
    mIncludeLines = ""
    Set mIncludeSeen = New Collection
    mClaim = ""
    Set mDeclared = New Collection
    Set mAssigned = New Collection
End Sub

' One sentence read alone, as a row says it: the rule that read it and the
' VLA it wrote, or its refusal's id, and the count of its kind raised by
' one. The translation is RunVocabTest's, line for line. A refusal is known
' by the message seam's own record (VLA_Messages), held to the error that
' was caught; an error that is no refusal of the catalogue is said as
' (raised <its number> "<its words>"), which the port never writes, so the
' comparison shows it.
Private Function ReadingSideOf(ByVal sentence As String, ByRef byRule As Long, ByRef byEngine As Long, _
                               ByRef refused As Long, ByRef stopped As Long) As String
    ReadingsFreshState
    VLA_Messages.VlaClearLastRaisedMsg

    Dim toks() As String
    Dim pos As Long
    Dim got As String

    On Error GoTo notRead
    toks = CanonicalizeStructuralWords(EnTokenize(sentence))   ' LX5.1
    pos = 1
    mLastRuleIdx = 0
    mCurLine = 0                   ' LX.13: a sentence asked alone has no program line
    mTopSentence = True            ' AXM.2: it stands as a program's row does
    got = ParseStmt(toks, pos, 0)
    RefuseCellShapedRead got, 0    ' LX.13: the check a program's sentence meets in ParseTracked
    Do While TokAt(toks, pos) = PARA_TOK
        pos = pos + 1
    Loop
    If pos <= UBound(toks) Then
        VLA_Messages.RaiseMsg "english-extra-words-after-statement"
    End If
    On Error GoTo 0

    If mLastRuleIdx > 0 Then
        byRule = byRule + 1
        ReadingSideOf = "(read " & VlaStringLit(CStr(mPatTexts.Item(mLastRuleIdx))) & " " & NormalizeWs(got) & ")"
    Else
        byEngine = byEngine + 1
        ReadingSideOf = "(read engine " & NormalizeWs(got) & ")"
    End If
    Exit Function

notRead:
    ' The number and the words are taken before the handler is cleared
    ' (On Error GoTo 0 resets Err), as TokenReportOrRefusal takes them.
    Dim errNum As Long, errText As String
    errNum = Err.Number
    errText = Err.Description
    On Error GoTo 0
    Dim id As String, said As String
    id = VLA_Messages.VlaLastRaisedMsgId()
    said = VLA_Messages.VlaLastRaisedMsgText()
    If Len(id) > 0 And Len(said) > 0 And Left$(errText, Len(said)) = said Then
        refused = refused + 1
        ReadingSideOf = "(refused " & id & ")"
    Else
        stopped = stopped + 1
        ReadingSideOf = "(raised " & errNum & " " & VlaStringLit(NormalizeWs(errText)) & ")"
    End If
End Function

' APROPOSPLUS: one line per loaded rule, "pattern -> template", built
' from mPatTexts/mPatForms (the same parallel-Collection pair
' EnglishListRefSlots already reads) - VLA.VlaWriteForm resolves each
' rule's template to its final call text, so this is the ENGLISH
' SENTENCE half of apropos, carried down to VLA.bas the same way
' vocabulary macro text already is. Pushed at the end of every load,
' cleared at every reset - see the two VlaAproposCarry call sites.
Private Function AproposRulesBlob() As String
    Dim r As String
    Dim i As Long
    For i = 1 To mPatTexts.Count
        Dim forms As Collection
        Set forms = mPatForms.Item(i)
        Dim tmplText As String
        tmplText = ""
        Dim f As Variant
        For Each f In forms
            If Len(tmplText) > 0 Then tmplText = tmplText & " "
            tmplText = tmplText & VLA.VlaWriteForm(f)
        Next
        r = r & mPatTexts.Item(i) & "  ->  " & tmplText & vbCrLf
    Next
    AproposRulesBlob = r
End Function

' LISTOPS-PROVENANCE: sourceName+startLine names the CALL SITE only -
' fine when one directive produces one rule, not fine when a generator
' (today, one written by hand; eventually a LISTOPS table-walker)
' produces many from one call, since every spliced child shares that
' one line. ProvLoc adds the one thing a call site can never carry on
' its own: which of the several a failure came from, when the
' generator (or a human, directly - at-row is not LISTOPS-only) said
' so via at-row. Empty rowTag reproduces the exact old wording,
' unchanged - a genuine typo/failure with no at-row in play looks
' exactly as it always did.
Private Function ProvLoc(ByVal sourceName As String, ByVal lineNo As Long, ByVal rowTag As String) As String
    ProvLoc = sourceName & " line " & lineNo
    If Len(rowTag) > 0 Then ProvLoc = ProvLoc & " (" & rowTag & ")"
End Function

Private Sub DispatchVocabForm(fl As Variant, ByVal startLine As Long, ByVal rowTag As String, ByVal sourceName As String, _
                               ByRef count As Long, testSents As Collection, testExps As Collection, _
                               testLines As Collection, testKinds As Collection, testRowTags As Collection, _
                               expTexts As Collection, expTags As Collection, _
                               ByVal allowExpansion As Boolean, ByVal depth As Long)
    If depth > 20 Then
        VLA_Messages.RaiseMsg "english-vocab-nesting-too-deep", "loc", ProvLoc(sourceName, startLine, rowTag)
    End If
    ' G0: every real directive is a parenthesized form (a list) - a
    ' bare atom (a typo, or old-format text fed to this reader by
    ' mistake) is not one, and `Set flc = fl` on a non-object value
    ' raises VBA's own opaque "Object required" (424) - a real crash,
    ' not a teaching refusal. Caught here instead, with the line and
    ' the atom - reachable both for a raw top-level form and for
    ' whatever a generator's own (begin ...) spliced in.
    If Not IsObject(fl) Then
        VLA_Messages.RaiseMsg "english-vocab-expected-directive", "loc", ProvLoc(sourceName, startLine, rowTag), "word", CStr(fl)
    End If
    Dim flc As Collection
    Set flc = fl
    Dim head As String
    head = CStr(flc.Item(1))

    ' A generator's own expansion may be (begin dir1 dir2 ...) - splice
    ' its children back in as separate directives, recursively (one
    ' generator calling another nests this way). Runs regardless of
    ' allowExpansion - a spliced child is already fully expanded, so
    ' checking for "begin" here is free and handles a generator body
    ' that itself contains a nested (begin ...). rowTag passes through
    ' UNCHANGED to every sibling - begin does not itself distinguish
    ' rows; at-row does.
    If head = "begin" Then
        Dim j As Long
        For j = 2 To flc.Count
            DispatchVocabForm flc.Item(j), startLine, rowTag, sourceName, count, testSents, testExps, testLines, testKinds, testRowTags, expTexts, expTags, False, depth + 1
        Next
        Exit Sub
    End If

    ' LISTOPS-PROVENANCE: (at-row label form) - a transparent wrapper,
    ' checked alongside "begin" for the same reason (both are
    ' structural, not directives themselves). label is whatever the
    ' caller wrote (a bare number, a bare word, or a quoted string -
    ' StripQuoteSigil handles either); form is dispatched exactly as
    ' if unwrapped, EXCEPT every failure inside it (including nested
    ' ones - a defmacro's own arity error, a test-success proof
    ' failure run later) now names label too. Not LISTOPS-only: usable
    ' today, by hand, anywhere a human wants failures inside a large
    ' hand-written block distinguished from one another.
    If head = "at-row" Then
        If flc.Count <> 3 Then
            VLA_Messages.RaiseMsg "english-vocab-at-row-arity", "loc", ProvLoc(sourceName, startLine, rowTag)
        End If
        Dim newRowTag As String
        newRowTag = StripQuoteSigil(CStr(flc.Item(2)))
        DispatchVocabForm flc.Item(3), startLine, newRowTag, sourceName, count, testSents, testExps, testLines, testKinds, testRowTags, expTexts, expTags, allowExpansion, depth + 1
        Exit Sub
    End If

    If Len(head) > 13 And Right$(head, 13) = "-vla-override" Then
        ' G3: an explicit, earned replacement - see AddPhraseRule.
        RecordExpandedForm expTexts, expTags, flc, rowTag   ' GEXPANDER.0
        AddPhraseRule StripQuoteSigil(CStr(flc.Item(2))), JoinFormsText(flc, 3), True
        count = count + 1
    ElseIf Len(head) > 4 And Right$(head, 4) = "-vla" Then
        ' F.13: the source language rides in the head on purpose -
        ' see BETA_REARVIEW.md's F.13 entry - and every one of them
        ' is a phrase-rule directive, no per-language dispatch
        ' needed. Polyglot files are deliberate, not tolerated:
        ' this never checks which prefix a file already committed
        ' to, because it never commits to one.
        RecordExpandedForm expTexts, expTags, flc, rowTag   ' GEXPANDER.0
        AddPhraseRule StripQuoteSigil(CStr(flc.Item(2))), JoinFormsText(flc, 3)
        count = count + 1
    ElseIf head = "test-success" Then
        ' Collected now, run after every rule in the file exists -
        ' rowTag captured NOW, at dispatch time, into its own parallel
        ' collection (testRowTags), because the proof itself doesn't
        ' run until well after this whole dispatch pass unwinds (see
        ' EnglishLoadVocabularyText's second loop) - by then rowTag
        ' the PARAMETER is long gone, same reason startLine is already
        ' captured into testLines instead of read live.
        RecordExpandedForm expTexts, expTags, flc, rowTag   ' GEXPANDER.0
        testSents.Add StripQuoteSigil(CStr(flc.Item(2)))
        testExps.Add JoinFormsText(flc, 3)
        testLines.Add startLine
        testKinds.Add "t"
        testRowTags.Add rowTag
    ElseIf head = "test-fail" Then
        ' G4: the negative proof. The sentence must REFUSE, and the
        ' refusal must contain the fragment - so a phrasebook
        ' protects its refusal decisions the way test-success
        ' protects its translations.
        Dim tfFragment As String
        tfFragment = StripQuoteSigil(CStr(flc.Item(3)))
        If Len(tfFragment) = 0 Then
            VLA_Messages.RaiseMsg "english-vocab-test-fail-empty-fragment", "loc", ProvLoc(sourceName, startLine, rowTag)
        End If
        RecordExpandedForm expTexts, expTags, flc, rowTag   ' GEXPANDER.0
        testSents.Add StripQuoteSigil(CStr(flc.Item(2)))
        testExps.Add tfFragment
        testLines.Add startLine
        testKinds.Add "f"
        testRowTags.Add rowTag
    ElseIf head = "defmacro" Then
        ' L4: phrasebooks carry (defmacro ...) forms, appended to
        ' every translation (bottom, source-map neutral - L4.2) so
        ' the transpiler's own pass-1 collection registers them -
        ' the macro system and the vocabulary system compose. See
        ' RegisterVocabMacro for the name-uniqueness and probe-
        ' transpile validation, unchanged from the old loader.
        RecordExpandedForm expTexts, expTags, flc, rowTag   ' GEXPANDER.0
        RegisterVocabMacro flc, sourceName, startLine, rowTag
    ElseIf Len(head) > 9 And Right$(head, 9) = "-function" Then
        ' function-word target is a bare atom, never quoted - it
        ' names a VLA/VBA function, the same role a template
        ' argument plays elsewhere, never English prose (the
        ' owner's own catch during this migration's build).
        RecordExpandedForm expTexts, expTags, flc, rowTag   ' GEXPANDER.0
        RegisterFunctionDirective flc, ProvLoc(sourceName, startLine, rowTag)
    ElseIf head = "keyword-alias" Then
        ' LX5.1: (keyword-alias "si" "if") - a language file's own
        ' control-flow vocabulary, the same directive shape as every
        ' other real directive here, so a second language never touches
        ' a .bas file to gain if/repeat/while/etc. See
        ' CanonicalizeStructuralWords for the consumer.
        RecordExpandedForm expTexts, expTags, flc, rowTag   ' GEXPANDER.0
        ' LX.14: an alias rewrites its word in every sentence before a
        ' phrase is read, so a phrase that uses the word could never match.
        RefusePhraseWordAlias StripQuoteSigil(CStr(flc.Item(2))), ProvLoc(sourceName, startLine, rowTag)
        RegisterKeywordAlias StripQuoteSigil(CStr(flc.Item(2))), StripQuoteSigil(CStr(flc.Item(3)))
    ElseIf head = "negating-word" Then
        ' LE.12: (negating-word "nunca") - a language file's own word that
        ' negates, takes away, forbids or takes back, beside the table
        ' VLA_English.IsNegatingWord holds for English. The second reading
        ' of a refused sentence takes none of them out and reads none as
        ' another word.
        Dim nwWord As String
        nwWord = NegatingWordOf(flc)
        If Len(nwWord) = 0 Then
            VLA_Messages.RaiseMsg "english-vocab-negating-word", "loc", ProvLoc(sourceName, startLine, rowTag)
        End If
        RecordExpandedForm expTexts, expTags, flc, rowTag   ' GEXPANDER.0
        VLA_English.RegisterNegatingWord nwWord
    ElseIf Len(head) > 9 And Left$(head, 9) = "requires-" Then
        ' F.10: the tag was already read, checked and (if unmet)
        ' refused by the lexical pre-pass, long before this dispatch
        ' pass started - see this module's F.10 section. Reaching it
        ' here at top level therefore means it PASSED, and this arm
        ' exists only so a legitimately-placed declaration isn't
        ' reported as an unrecognized directive.
        '
        ' depth > 0 means it arrived spliced out of a (begin ...) or
        ' produced by a generator's expansion - which the pre-pass,
        ' reading raw source text, could not have seen and therefore
        ' never checked. Honouring it here would be honouring an
        ' unchecked requirement; ignoring it silently would let a
        ' generator emit a declaration that does nothing while
        ' looking, to a reader, exactly like one that does. Refused
        ' instead, naming why.
        If depth > 0 Then
            VLA_Messages.RaiseMsg "english-vocab-requires-from-expansion", _
                "loc", ProvLoc(sourceName, startLine, rowTag), "head", head
        End If
        RecordExpandedForm expTexts, expTags, flc, rowTag   ' GEXPANDER.0
    ElseIf allowExpansion Then
        ExpandVocabMacroCall flc, head, sourceName, startLine, rowTag, count, testSents, testExps, testLines, testKinds, testRowTags, expTexts, expTags, depth
    Else
        VLA_Messages.RaiseMsg "english-vocab-expansion-not-directive", "loc", ProvLoc(sourceName, startLine, rowTag), "head", head
    End If
End Sub

' GEXPANDER.0: appends one real directive's own literal text (already
' fully macro-expanded, and already flattened out of any "begin"/
' "at-row" wrapper by DispatchVocabForm's own recursion above) to the
' running expanded-form record, in the exact order this dispatch pass
' reaches each real directive - called from every branch above that IS
' one, never for the two structural wrappers themselves.
Private Sub RecordExpandedForm(expTexts As Collection, expTags As Collection, fl As Variant, ByVal rowTag As String)
    expTexts.Add VLA.VlaWriteForm(fl)
    expTags.Add rowTag
End Sub

' METAVOCAB: the one real attempt. flc's head named nothing this
' module recognizes as a directive - try it as a call to a macro this
' FILE has itself carried so far (mVocabMacros, the exact accumulated
' text RegisterVocabMacro's own probe already re-transpiles on every
' defmacro) plus the prelude (VLA.VlaExpandText always includes it).
' toFixpoint:=True means one call expands any nested macro calls too -
' a generator calling another generator needs no help from here, only
' DispatchVocabForm's own (begin ...) splicing above does.
' Unrecognized-and-unexpandable (a genuine typo, or a name this file
' never carries) comes back byte-identical to what went in - VLA's own
' engine makes no other promise about a call it can't expand - so an
' unchanged round-trip is the signal to raise the ORIGINAL message,
' unchanged, not a new one: this pass changes nothing about what a
' plain mistake looks like.
Private Sub ExpandVocabMacroCall(flc As Collection, ByVal head As String, ByVal sourceName As String, _
                                  ByVal startLine As Long, ByVal rowTag As String, ByRef count As Long, _
                                  testSents As Collection, testExps As Collection, _
                                  testLines As Collection, testKinds As Collection, testRowTags As Collection, _
                                  expTexts As Collection, expTags As Collection, ByVal depth As Long)
    Dim callText As String
    callText = VLA.VlaWriteForm(flc)

    Dim expandedText As String
    On Error GoTo expandFailed
    Dim fired As Long
    If VLA.mProfileOn Then   ' P-PRELUDE: a row of its own
        ProfVocabCarried
        VLA.mProfCaller = VLA.VLA_PROF_ROW_VOCAB
    End If
    expandedText = VLA.VlaExpandText(mVocabMacros & vbLf & callText, True, fired)
    On Error GoTo 0

    Dim expandedForms As Collection
    Set expandedForms = VLA.VlaReadForms(expandedText)
    If expandedForms.Count <> 1 Then GoTo unrecognized
    Dim ef As Variant
    AssignVar ef, expandedForms.Item(1)
    If Not IsObject(ef) Then GoTo unrecognized
    If VLA.VlaWriteForm(ef) = callText Then GoTo unrecognized   ' no macro matched - unchanged

    DispatchVocabForm ef, startLine, rowTag, sourceName, count, testSents, testExps, testLines, testKinds, testRowTags, expTexts, expTags, False, depth + 1
    Exit Sub

unrecognized:
    VLA_Messages.RaiseMsg "english-vocab-unrecognized-directive", "loc", ProvLoc(sourceName, startLine, rowTag), "head", head
    Exit Sub
expandFailed:
    ' A real macro DID match, but its own expansion raised (wrong
    ' arity, a reserved name...) - captured to a local before use, per
    ' this codebase's own G0 doctrine on live Err properties (VLA's
    ' own VlaReadForms/VlaReadFormsWithLines fail: handlers already
    ' guard this the same way). Re-raised with THIS file's real line -
    ' VlaExpandText's own line numbers describe a synthetic blob
    ' (mVocabMacros & callText), not this file, so passing its message
    ' through raw would name the wrong place.
    Dim errDesc As String
    errDesc = Err.Description
    VLA_Messages.RaiseMsg "english-vocab-macro-expansion-failed", "loc", ProvLoc(sourceName, startLine, rowTag), "head", head, "detail", errDesc
End Sub

' =====================================================================
'  SEC.2: raw behind explicit, per-phrasebook consent. THREAT_MODEL.md
'  SS1.4: a (raw "...") form splices its own string content verbatim
'  into the emitted VBA module - full VBA privilege, a gap "no static
'  analysis can ever bound... by design," so it is gated by consent
'  instead.
'
'  Gated at EnglishLoadVocabulary (the FILE-path loader, below) rather
'  than the shared EnglishLoadVocabularyText primitive both this file's
'  file-based loaders AND VLA_Browser.bas's host-free translate API
'  call - checked, not assumed, and it matters: VLA_Browser.bas
'  (PORT.1, already shipped) documents EnglishTranslateTextToVla/ToVba
'  as callers that "never touch a file, never show a MsgBox," and
'  tools/check_translate_purity.ps1 (PORT.2) pins EnglishLoadVocabularyText
'  itself as one of the tracked host-free functions. A first draft of
'  this gate lived inside EnglishLoadVocabularyText and only APPEARED
'  to pass that ratchet because the MsgBox sat in a sibling function
'  outside the line range the script scans - a loophole, not real
'  compliance, and a real regression against VLA_Browser.bas's own
'  documented contract (it calls EnglishLoadVocabularyText directly,
'  with phrasebook TEXT it already holds in memory - a raw-bearing
'  phrasebook passed through it would have popped a live dialog from
'  a function explicitly promised never to show one). EnglishLoadVocabulary
'  already does file I/O (Dir$/Open, both already "host" operations by
'  this codebase's own definition) and is NOT one of PORT.2's tracked
'  functions, so a consent prompt belongs there instead - it also
'  means only FILE-based loads are gated (the real "org phrasebook" /
'  "community phrasebook" tiers THREAT_MODEL.md SS2 describes are
'  files on disk), while the shipped base corpus's embedded-sheet path
'  (VLA_IDE.IdeLoadVocab's embedded-chain fallback) and VLA_Browser.bas's
'  text-based path stay exactly as host-free as documented - correct,
'  not merely convenient: embedded/shipped content is THREAT_MODEL's
'  own tier-1 "trusted by construction" tier, and a host-free caller
'  has no dialog to show in the first place.
'
'  Declining means the WHOLE phrasebook does not load - not just its
'  raw-bearing rules - so "before its rules become reachable" (SEC.2's
'  own roadmap wording) is exactly true: a partial load would leave a
'  program author unable to tell, from one missing rule alone, whether
'  that was a security refusal or a bug.
'
'  Consent is remembered per exact CONTENT, not per path - keyed by
'  EnglishSourceHash(filePath) (already-audited, already used for the
'  Expanded Phrasebook's own staleness stamp) rather than a new hash
'  function, since a real file path is always available here. A path
'  can be reused across different content, and THREAT_MODEL.md SS2
'  already found no provenance tag distinguishes phrasebooks today, so
'  editing the phrasebook at all - even a comment - invalidates prior
'  consent and re-prompts, deliberately stricter than a path-keyed
'  record.
'
'  SEC.11, 0.5.3 - the hash that keying rests on is now SHA-256.
'  Reusing EnglishSourceHash was right; what was wrong was that
'  EnglishSourceHash was a 32-bit polynomial, which made "keyed per
'  exact content" a claim the key could not actually support. A second
'  preimage against h*31+b is constructible by hand, so "editing the
'  phrasebook at all invalidates prior consent" held only against an
'  editor who was not trying to defeat it. It now holds against one who
'  is. Nothing above this paragraph changed shape - the same function is
'  called at the same place for the same reason; only its strength did.
'
'  TWO REMEMBER SCOPES, an owner-requested refinement over a single
'  blanket "remember" - offered as an explicit, disclosed choice, not
'  a silent default:
'    - WORKBOOK scope (CustomDocumentProperties on the captured
'      ActiveWorkbook, keyed by the same content hash): forging this
'      approval needs write access to that one specific file. An
'      attacker who already has that could just as easily inline the
'      payload directly - so this buys real containment, not
'      obscurity.
'    - DEVICE scope (SaveSetting/GetSetting, "Frazaro"/RAW_CONSENT_SECTION,
'      unchanged from the mechanism's first draft): ANY code able to
'      run as this Windows user can read or WRITE this exact registry
'      location - it is scoped only by the app-name string "Frazaro",
'      which is public (this project is open source), and the content
'      hash is a public, documented, easily-reproduced algorithm. A
'      forged device-scope grant does not require ever having run
'      Frazaro, still less this phrasebook - only some unrelated
'      foothold on the same Windows account, staged separately from
'      the phrasebook itself. This is a REAL, named limitation, not
'      hidden from the person choosing it - VlaAskRawConsent's own
'      prompt text says exactly this, in plain language, so "device"
'      is something a user opts INTO informed, not something they
'      silently inherit as the only option.
'  Neither scope defends against an attacker who ALREADY has arbitrary
'  code execution as this Windows user, or against raw VBA that has
'  ALREADY run once with full privilege writing a future consent
'  record itself - no persisted secret written by same-process VBA can
'  be made unforgeable by more privileged same-process VBA; nothing
'  here claims otherwise. What workbook-scope changes is the SHAPE of
'  the remaining risk: a forged grant then affects one artifact a
'  person can watch (this file), not every Frazaro use by this Windows
'  account forever.
'
'  ActiveWorkbook, never ThisWorkbook, for the workbook-scoped record -
'  see EnglishLoadVocabulary's own comment at the capture site.
'
'  Deliberately NO test-bypass toggle anywhere in this mechanism - a
'  settable "skip the real prompt" surface, however narrowly scoped,
'  is itself a standing backdoor (any other code in the project, or a
'  forgotten debug leftover, could set it and silently defeat consent
'  for the rest of the session with no audit trail). The "already
'  consented" path is instead tested by pre-seeding the exact state a
'  real click would have left, for EACH scope (see this section's own
'  tests), which exercises the real code path with no shortcut built
'  in. The live prompt-and-decline/accept interaction itself is
'  owner-verified manually, the same precedent DI.1's own trust dialog
'  already set in this codebase (BETA_REARVIEW.md DI.1: "Owner-verified
'  live, all three trust states in sequence" - never folded into the
'  automated VlaSelfTestsAll suite).
'
'  TWO CHAINED STOCK MsgBox DIALOGS, not one custom UserForm - VBA's
'  MsgBox cannot relabel its own buttons ("Approve for this workbook"
'  is not an available caption for any MsgBox button set), and this
'  codebase's one existing custom UserForm (frmCLI.frm) carries its own
'  documented dev-reload fragility (a prior "Can't move focus" VBIDE
'  error traced to corrupted import/reload state, not a code bug) -
'  not worth risking, or worth an artifact this text-based house style
'  cannot review as plainly as everything else here, for a two-question
'  flow two ordinary dialogs already answer cleanly. MsgBox is
'  otherwise used only in VLA_IDE.bas; it appears here as a deliberate,
'  narrow exception - a callback indirection into the IDE layer would
'  only add a second settable bypass surface for no real safety gain.
' =====================================================================

' Does this vocabulary TEXT carry a (raw ...) form anywhere - top-level
' (VLA.bas's EmitTop) or nested inside a statement body (VLA.bas's
' EmitStmt) both dispatch "raw" verbatim into the emitted module, so
' detection reads every list's own head rather than trusting a substring
' search, which would false-positive on a rule whose own English sentence
' text or a nearby comment merely contains the word "raw" (this file has
' several). VLA.18: the heads are the reader's own, VLA.VlaListHeads over
' its Tokenize, where this used to walk the text by a copy of the
' reader's rules: a head after a line break, a tab or a comment is a head,
' and a list inside a string, raw or not, is text, so that no form the
' loader reads can pass this gate by. Still read from the phrasebook's
' raw source text, before any macro expands.
Private Function VocabTextHasRawForm(ByVal text As String) As Boolean
    Dim h As Variant
    For Each h In VLA.VlaListHeads(text)
        If VLA_Identity.Fold(CStr(h(0))) = "raw" Then
            VocabTextHasRawForm = True
            Exit Function
        End If
    Next h
End Function

' VLA.18: SEC.2's gate, exposed pure for the self-test, as VlaIdeScanTargets
' exposes Undo's roster: whether a phrasebook's text holds a (raw ...) form
' anywhere, read as the reader reads it.
Public Function EnglishVocabHasRawForm(ByVal text As String) As Boolean
    VLA_Provenance.VlaClosedToCells "EnglishVocabHasRawForm"
    EnglishVocabHasRawForm = VocabTextHasRawForm(text)
End Function

' hostWb may be Nothing (no active workbook at the moment of a raw-
' bearing load - rare, but not impossible, e.g. a dev-rig context with
' nothing open) - workbook-scope simply has nowhere to check in that
' case, so only device-scope can ever answer True for it.
Private Function VlaRawConsentGranted(ByVal contentHash As String, ByVal hostWb As Workbook) As Boolean
    If GetSetting("Frazaro", RAW_CONSENT_SECTION, contentHash, "") = "granted" Then
        VlaRawConsentGranted = True
        Exit Function
    End If
    If hostWb Is Nothing Then Exit Function
    Dim v As String
    On Error Resume Next
    v = hostWb.CustomDocumentProperties(RawConsentPropName(contentHash)).Value
    On Error GoTo 0
    VlaRawConsentGranted = (v = "granted")
End Function

Private Function RawConsentPropName(ByVal contentHash As String) As String
    RawConsentPropName = RAW_CONSENT_SECTION & " " & contentHash
End Function

Private Sub VlaRawConsentRecordDevice(ByVal contentHash As String)
    SaveSetting "Frazaro", RAW_CONSENT_SECTION, contentHash, "granted"
End Sub

' No workbook to scope to (hostWb Is Nothing) is not fatal - this
' load already succeeded via the live prompt; only a FUTURE load would
' have benefited from the record, so it silently no-ops and the next
' load simply asks again.
Private Sub VlaRawConsentRecordWorkbook(ByVal contentHash As String, ByVal hostWb As Workbook)
    If hostWb Is Nothing Then Exit Sub
    Dim propName As String
    propName = RawConsentPropName(contentHash)
    On Error Resume Next
    hostWb.CustomDocumentProperties(propName).Value = "granted"
    If Err.Number <> 0 Then
        Err.Clear
        hostWb.CustomDocumentProperties.Add Name:=propName, LinkToContent:=False, Type:=4, Value:="granted"   ' 4 = msoPropertyTypeString - the literal, not the named Office constant, so this compiles with no dependency on the Office Object Library being a checked reference
    End If
    On Error GoTo 0
End Sub

' The DI.1-shaped prompt SEC.2 asks for, as two chained stock dialogs
' (see this section's own header for why not one custom dialog): names
' the specific phrasebook, states the actual capability in plain
' language rather than a generic "trust this file" (DI.1's own finding
' was that a generic trust rubber-stamp is not what a reviewer should
' be asked to click), then - only if the first answer was yes - asks
' ONE further, purely escalating question: also remember this for
' every workbook, not just this one. Owner correction to this pin,
' this session: an earlier wording asked "remember this approval?"
' with Yes=workbook/No=device, which read as the second dialog merely
' re-confirming the first "yes" (both answered "Yes") rather than as a
' distinct choice - a user skimming two Yes/No dialogs in a row could
' misread which scope they landed on. The load itself is ALREADY
' settled by the first dialog; workbook-scope is what "yes, load it"
' already implies at minimum, so the second dialog now asks only
' whether to go further, with Yes=the broader, riskier scope and
' No=the default, narrower one - the answer that matches "no further
' action" also matches the safer outcome, so skimming past this dialog
' can no longer land on the riskier choice by mis-reading Yes/Yes as
' agreement twice. Fails toward the SAFER, narrower scope on any
' answer that is not unambiguously "yes, go wider" - never toward the
' broader one.
Private Function VlaAskRawConsent(ByVal sourceName As String) As Long
    Dim loadPrompt As String
    loadPrompt = "'" & sourceName & "' wants to load a rule that runs unrestricted VBA - file access, other applications, anything VBA itself can do, not just Excel actions." & vbCrLf & vbCrLf & _
                 "Only allow this if you trust where this phrasebook came from." & vbCrLf & vbCrLf & _
                 "Load it anyway?"
    If MsgBox(loadPrompt, vbYesNoCancel Or vbExclamation Or vbDefaultButton2, "Frazaro - phrasebook needs raw VBA access") <> vbYes Then
        VlaAskRawConsent = RawConsentDeclined
        Exit Function
    End If

    Dim scopePrompt As String
    scopePrompt = "This loads into THIS workbook, and that approval is remembered here either way." & vbCrLf & vbCrLf & _
                  "Also approve it for EVERY workbook on this device, so you are never asked again anywhere?" & vbCrLf & vbCrLf & _
                  "Yes - more convenient, but a wider target: any other code able to run as you on this computer could forge this approval for a phrasebook of its own choosing." & vbCrLf & vbCrLf & _
                  "No - keep it to this workbook only. Safer: forging this approval would require tampering with this specific file."
    If MsgBox(scopePrompt, vbYesNo Or vbQuestion Or vbDefaultButton2, "Frazaro - approve for every workbook on this device?") = vbYes Then
        VlaAskRawConsent = RawConsentDevice
    Else
        VlaAskRawConsent = RawConsentWorkbook
    End If
End Function

' =====================================================================
'  F.10: (requires-<namespace> "<value>") - a phrasebook's own
'  declared preconditions, parsed and checked BEFORE a single rule
'  from the file registers.
'
'  SYNTAX. The namespace rides in the HEAD, not in an argument:
'      (requires-version "0.5.2")
'      (requires-capability "sendmail")
'      (requires-form "paint cell")
'  BETA_REARVIEW.md's own F.10 entry spells this "requires:
'  <namespace>:<value>", which is prose predating F.13's migration to
'  an all-forms file format - there is no line-oriented "key: value"
'  syntax left in a .vla file for it to be. Head-carried namespace is
'  this format's dominant pattern already (english-vla/espanol-vla -
'  "the source language rides in the head on purpose"; english-
'  function; -vla-override), and it is the only spelling that reads
'  correctly: a BARE atom in argument position names a FUNCTION here
'  ((english-function "keys of" vladictkeys) - that directive's own
'  comment: "a bare atom, never quoted - it names a VLA/VBA function"),
'  so (requires version "0.5.2") would claim `version` is a function.
'  The Lisp answer, (requires 'version "0.5.2"), is unavailable: this
'  dialect has no quote sigil at all (StripQuoteSigil strips a leading
'  double-quote and nothing else), and inventing one for a single
'  directive is a language change, not a tag.
'
'  WHY A LEXICAL PRE-PASS, not a DispatchVocabForm arm. Dispatch runs
'  in FILE ORDER, so a (requires-...) sitting below a rule would be
'  read only after that rule had already registered - SEC.2's gate,
'  the precedent this follows, fires "BEFORE a single rule from this
'  file registers." So the check reads the raw source text, as
'  VocabTextHasRawForm does and for the same reason: a substring search
'  would false-positive on prose. VLA.18: both read the reader's own
'  tokens, VLA.VlaListHeads, where each walked the text by a copy of the
'  reader's rules that a raw string, a line break before a head or a
'  backslash in a value could mislead. Being lexical and PRE-expansion also closes a
'  real hole - a phrasebook cannot disguise a requirement by defining
'  a macro of the same name, which ExpandVocabMacroCall would
'  otherwise happily expand into something else entirely. The
'  pre-pass is authoritative; DispatchVocabForm's own requires- arm
'  below is a no-op that exists only so a legitimately-placed tag
'  isn't reported as an unrecognized directive, and refuses outright
'  if one arrives from a generator's expansion (which the pre-pass,
'  reading raw text, could never have seen).
'
'  WHERE EACH NAMESPACE IS CHECKED - one parser, deliberately TWO
'  enforcement sites, because refusing and asking are not the same
'  act:
'    - version / form / unknown are pure yes-or-no refusals. They
'      touch no host object, so they belong in
'      EnglishLoadVocabularyText - which is also the only way
'      VLA_Browser.bas's host-free translate path gets gated at all.
'      A phrasebook that genuinely needs 0.7.0 is genuinely unusable
'      there too, and saying so raises a message; it opens no dialog.
'    - capability has to ASK (SEC.7's own two-scope consent UX), and
'      a MsgBox in EnglishLoadVocabularyText is precisely the trap
'      SEC.2 was corrected for: VLA_Browser.bas documents its own
'      callers as functions that "never touch a file, never show a
'      MsgBox," and check_translate_purity.ps1 tracks that function
'      by name. So capability is checked one level up, in
'      EnglishLoadVocabulary, beside SEC.2's raw gate.
'  This is NOT the F.10/CO.3 near-duplication that had to be
'  corrected: that was two SYNTAXES for one idea. Here one syntax and
'  one parser feed two sites that genuinely differ.
'
'  VERSION-FIRST ORDERING (owner decision, with the unknown-namespace
'  policy below). Every requires-version tag is evaluated before any
'  other tag, regardless of where it sits in the file. This is what
'  makes deny-by-default humane: a phrasebook written for a newer
'  build that declares its version gets "needs 0.7.0, this is 0.5.1"
'  - the precise, actionable message - instead of a vague complaint
'  about whatever unknown tag happened to come first.
'
'  UNKNOWN NAMESPACE: REFUSE (owner decision). Deny-by-default is
'  SD-15's posture, but the deciding argument is narrower and does
'  not depend on it. First, the head word settles it semantically:
'  every requires- tag is a PRECONDITION by construction - there is
'  no advisory one - so a requirement this build cannot understand is
'  a requirement it cannot confirm was met, and ignoring it is
'  loading a phrasebook whose stated precondition was never checked.
'  Second, and decisively, the forward-compatibility cost is ALREADY
'  PAID everywhere else in this format: DispatchVocabForm already
'  refuses any unrecognized top-level directive head, so an 0.5 build
'  already refuses an 0.7 phrasebook that uses any new directive.
'  Ignoring unknown namespaces would make requires- uniquely more
'  permissive than every other directive in the language - failing
'  open in the one construct whose whole job is gating. The namespace
'  set is closed and grows only by release.
'
'  ONE CORNER, STATED RATHER THAN HIDDEN: the pre-pass walks every
'  paren, not only top-level ones, so a (requires-...) written inside
'  a defmacro BODY is seen and checked even though it is not a
'  top-level declaration. That is conservative in the right direction
'  and never silently wrong: if its requirement holds, the dispatch
'  arm below still refuses the form the moment the generator is
'  actually called; if it does not hold, the file refuses earlier,
'  with the unmet message rather than the from-expansion one. Either
'  way a requirement inside a macro body is an error, and either way
'  it is reported - only the wording differs by which check reaches it
'  first.
' =====================================================================

' One parsed (requires-...) tag per entry, in file order. Returns the
' count. Namespaces come back folded; a value is the string directly after
' the head, its text as the reader reads it, or "" when no string stands
' there (a bare (requires-version) or (requires-version 0.5.2) with the
' quotes forgotten), which the caller turns into the missing-value
' refusal; lineOut is the line of each tag's "(". VLA.18: read from the
' reader's own tokens (VLA.VlaListHeads), where this walked the text by a
' copy of the reader's rules and read a backslash before any character as
' an escape, which the reader does before a quote and a backslash alone.
' lineNo, never `line`, in the callers: Line is a VBA keyword (Line Input
' #, and the Line method on a drawing surface).
Private Function VocabRequiresScan(ByVal text As String, ByRef nsOut As Collection, _
                                    ByRef valOut As Collection, ByRef lineOut As Collection) As Long
    Set nsOut = New Collection
    Set valOut = New Collection
    Set lineOut = New Collection
    Dim h As Variant
    Dim head As String
    For Each h In VLA.VlaListHeads(text)
        head = VLA_Identity.Fold(CStr(h(0)))
        If Len(head) > 9 And Left$(head, 9) = "requires-" Then
            nsOut.Add Mid$(head, 10)
            valOut.Add CStr(h(2))
            lineOut.Add CLng(h(3))
        End If
    Next h
    VocabRequiresScan = nsOut.Count
End Function

' The host-free half: version, form, and the unknown-namespace
' refusal. Safe to call from EnglishLoadVocabularyText (and therefore
' from VLA_Browser.bas's host-free translate path) because every exit
' is a RaiseMsg, never a dialog. Idempotent and cheap, which is why
' the file-path loader calls it too rather than reordering the gates.
Private Sub VocabRequiresCheckPure(ByVal text As String, ByVal sourceName As String)
    Dim ns As Collection, vals As Collection, lns As Collection
    If VocabRequiresScan(text, ns, vals, lns) = 0 Then Exit Sub

    ' Pass 1 - every version tag, before anything else in the file is
    ' considered. See VERSION-FIRST ORDERING above.
    Dim i As Long
    For i = 1 To ns.Count
        If CStr(ns.Item(i)) = "version" Then
            RequiresCheckVersion CStr(vals.Item(i)), CLng(lns.Item(i)), sourceName
        End If
    Next

    ' Pass 2 - everything else this site owns, in file order.
    For i = 1 To ns.Count
        Dim nm As String
        nm = CStr(ns.Item(i))
        Select Case nm
            Case "version", "capability"
                ' version done above; capability belongs to the
                ' consent-shaped site, not this one.
            Case "form"
                ' CO.6 built docs/GRAMMAR_SINCE.md, which is what a
                ' per-form gate would have to read, but the ledger is
                ' a repo document and nothing carries it into a
                ' running add-in yet. The namespace is RECOGNIZED
                ' here on purpose - so the syntax was designed
                ' against it rather than bent to fit later - and
                ' refuses in words as not-yet-implemented, which is
                ' honest, rather than passing silently.
                VLA_Messages.RaiseMsg "english-vocab-requires-form-unsupported", _
                    "loc", ProvLoc(sourceName, CLng(lns.Item(i)), ""), _
                    "form", CStr(vals.Item(i))
            Case Else
                VLA_Messages.RaiseMsg "english-vocab-requires-unknown-namespace", _
                    "loc", ProvLoc(sourceName, CLng(lns.Item(i)), ""), _
                    "namespace", nm, "have", VLA.VLA_RELEASE_VERSION
        End Select
    Next
End Sub

Private Sub RequiresCheckVersion(ByVal wanted As String, ByVal lineNo As Long, _
                                  ByVal sourceName As String)
    Dim loc As String
    loc = ProvLoc(sourceName, lineNo, "")
    If Len(wanted) = 0 Then
        VLA_Messages.RaiseMsg "english-vocab-requires-missing-value", "loc", loc, "namespace", "version"
    End If
    ' CO.4 built VlaVersionParse as a pure predicate that never raises
    ' precisely so this line can validate user-typed text with no
    ' error handler around it.
    ' vMaj/vMin/vPat, matching CO.4's own aMaj/aMin/aPat naming rather
    ' than the bare min/max spellings a reader could mistake for
    ' intrinsics.
    Dim vMaj As Long, vMin As Long, vPat As Long
    If Not VLA.VlaVersionParse(wanted, vMaj, vMin, vPat) Then
        VLA_Messages.RaiseMsg "english-vocab-requires-version-malformed", "loc", loc, "wanted", wanted
    End If
    If Not VLA.VlaVersionAtLeast(wanted) Then
        VLA_Messages.RaiseMsg "english-vocab-requires-version-unmet", "loc", loc, _
            "wanted", wanted, "have", VLA.VLA_RELEASE_VERSION
    End If
End Sub

' The consent-shaped half. Today every capability refuses: SEC.7 owns
' the grant side (its own two-scope, hash-keyed consent UX, reused
' from SEC.2 rather than DI.1's blanket per-publisher trust), and
' until it exists nothing can grant anything - so "refuse, naming the
' capability" is the correct and complete answer, not a placeholder.
' SEC.7 replaces the refusal below with its ask; the parse, the
' syntax, and this call site all stay exactly as they are.
Private Sub VocabRequiresCheckCapability(ByVal text As String, ByVal sourceName As String)
    Dim ns As Collection, vals As Collection, lns As Collection
    If VocabRequiresScan(text, ns, vals, lns) = 0 Then Exit Sub
    Dim i As Long
    For i = 1 To ns.Count
        If CStr(ns.Item(i)) = "capability" Then
            Dim loc As String
            loc = ProvLoc(sourceName, CLng(lns.Item(i)), "")
            If Len(CStr(vals.Item(i))) = 0 Then
                VLA_Messages.RaiseMsg "english-vocab-requires-missing-value", "loc", loc, "namespace", "capability"
            End If
            VLA_Messages.RaiseMsg "english-vocab-requires-capability-ungranted", _
                "loc", loc, "capability", CStr(vals.Item(i))
        End If
    Next
End Sub

' F.13: load rules from a string of real VLA - read whole via
' VLA.VlaReadFormsWithLines (so every directive keeps a precise source
' line for its own error messages, the same way the old line-oriented
' scanner did), then dispatched by each top-level form's own head
' symbol. No custom line/paren scanning left here at all - forms are
' the only path, same as everywhere else since F.2's dual-path
' retirement. Returns rules added (matches the old contract exactly;
' EnglishLoadVocabulary and every other caller are unaffected).
Public Function EnglishLoadVocabularyText(ByVal text As String, _
                                          Optional ByVal sourceName As String = "vocabulary") As Long
    VLA_Provenance.VlaClosedToCells "EnglishLoadVocabularyText"
    Dim profAt As Double, profStep As Double   ' P-PRELUDE
    If VLA.mProfileOn Then
        mProfLoads = mProfLoads + 1
        profAt = Timer
    End If
    EnsureInit

    ' F.10: the phrasebook's own declared preconditions, checked
    ' before a single rule registers - the host-free namespaces only
    ' (see this module's F.10 section for why capability cannot be
    ' checked from here). This is the gate VLA_Browser.bas's host-free
    ' translate path gets, and it opens no dialog to get it.
    VocabRequiresCheckPure text, sourceName

    mLoadSource = sourceName   ' G3: provenance for every rule this load registers

    Dim forms As Collection, formLines As Collection
    Set forms = VLA.VlaReadFormsWithLines(text, formLines)

    Dim count As Long
    Dim testSents As New Collection
    Dim testExps As New Collection
    Dim testLines As New Collection
    Dim testKinds As New Collection   ' G4: "t" = test-success, "f" = test-fail
    Dim testRowTags As New Collection ' LISTOPS-PROVENANCE: "" unless at-row wrapped it
    Dim expTexts As New Collection    ' GEXPANDER.0: one entry per real directive, in dispatch order
    Dim expTags As New Collection     ' GEXPANDER.0: parallel - "" unless at-row wrapped it

    Dim k As Long
    k = 0
    Dim f As Variant
    For Each f In forms
        k = k + 1
        Dim startLine As Long
        startLine = CLng(formLines.Item(k))
        DispatchVocabForm f, startLine, "", sourceName, count, testSents, testExps, testLines, testKinds, testRowTags, expTexts, expTags, True, 0
    Next

    ' Run the file's proofs against the fully loaded grammar, in
    ' file order - positives (test-success) and negatives (test-fail)
    ' alike.
    If VLA.mProfileOn Then profStep = Timer
    Dim i As Long
    For i = 1 To testSents.Count
        ' The readings ask every proof's sentence beside the rules' own
        ' (EnglishReadingsInto), so it is kept while they are asking.
        If Not mProofSentences Is Nothing Then mProofSentences.Add CStr(testSents.Item(i))
        If CStr(testKinds.Item(i)) = "f" Then
            mFailsRun = mFailsRun + 1
            RunVocabFailTest CStr(testSents.Item(i)), CStr(testExps.Item(i)), _
                             sourceName, CLng(testLines.Item(i)), CStr(testRowTags.Item(i))
        Else
            mTestsRun = mTestsRun + 1
            RunVocabTest CStr(testSents.Item(i)), CStr(testExps.Item(i)), _
                         sourceName, CLng(testLines.Item(i)), CStr(testRowTags.Item(i))
        End If
    Next
    If VLA.mProfileOn Then
        mProfMsLoadTests = mProfMsLoadTests + ProfMs(profStep)
        mProfLoadTests = mProfLoadTests + testSents.Count
    End If

    mLoadSource = ""
    mLastLoadSource = sourceName

    ' P-PROBE round 2, correctness fix: VlaMacroDoc's own documented
    ' LIFETIME contract (VLA.bas, right above its declaration) says
    ' vocabulary-carried macros stay visible there "because their
    ' probe-transpile and every subsequent parse carry them through
    ' this same table" - a real, load-bearing side effect of the OLD
    ' per-macro probe (it called VlaTranspile directly, un-pushed, so
    ' mMacros was left holding prelude + every accumulated macro after
    ' the LAST registration). RegisterVocabMacro's own probe is now
    ' context-pushed/popped (VLA.VlaProbeMacroForm) specifically so it
    ' does NOT leak into mMacros per call - which silently broke this
    ' contract until a live test caught it (L17: "a vocabulary-carried
    ' docstring survives the probe and reads back"). Fixed by doing,
    ' ONCE per load instead of once per macro, exactly what the old
    ' per-macro probe did as a side effect: a real Pass-1-only compile
    ' (VLA.VlaCompileToForms, no context push - deliberately left to
    ' leak into mMacros, same as the old probe) over the FULL
    ' accumulated mVocabMacros, republishing prelude + every vocab
    ' macro into mMacros for VlaMacroDoc/apropos/GetMacro to read
    ' post-load. O(1) calls per load, not O(macros) - the quadratic
    ' cost this whole item exists to remove never comes back.
    If VLA.mProfileOn Then   ' P-PRELUDE: a row of its own
        ProfVocabCarried
        VLA.mProfCaller = VLA.VLA_PROF_ROW_LOAD
    End If
    VLA.VlaCompileToForms mVocabMacros

    ' L11.1: push the carried vocabulary down so apropos answers
    ' state-independently (see VlaAproposCarry). APROPOSPLUS: the
    ' second argument carries every loaded rule's own pattern text
    ' alongside its macro text, so apropos can answer with the English
    ' sentence too, not just the macro it reaches.
    VlaAproposCarry mVocabMacros, AproposRulesBlob()

    mLastExpandedBlob = BuildExpandedBlob(expTexts, expTags)   ' GEXPANDER.0

    EnglishLoadVocabularyText = count
    If VLA.mProfileOn Then   ' P-PRELUDE
        mProfLoadsDone = mProfLoadsDone + 1
        mProfLoadChars = mProfLoadChars + Len(text)
        mProfMsLoad = mProfMsLoad + ProfMs(profAt)
    End If
End Function

' GEXPANDER.0: one line per real directive, in expTexts' own order
' (registration order - see RecordExpandedForm); an at-row label
' (expTags's parallel entry, "" when none) prints as its own comment
' line directly above the form it labels. AproposRulesBlob's own
' precedent (walk a loaded-forms collection, VLA.VlaWriteForm each
' entry, join) applied to the whole directive stream, not just
' phrase-rule templates.
Private Function BuildExpandedBlob(expTexts As Collection, expTags As Collection) As String
    Dim r As String
    Dim i As Long
    For i = 1 To expTexts.Count
        Dim tag As String
        tag = CStr(expTags.Item(i))
        If Len(tag) > 0 Then r = r & "; row: " & tag & vbCrLf
        r = r & CStr(expTexts.Item(i)) & vbCrLf
    Next
    BuildExpandedBlob = r
End Function

' F.13: joins VLA.VlaWriteForm of fl's elements from fromIdx onward,
' space-separated - reconstructs "template text" (or "expected VLA
' text") from a directive's own trailing forms, so AddPhraseRule/
' RunVocabTest/RunVocabFailTest (all unchanged, still text-based)
' never need to know their caller now holds real forms instead of
' hand-scanned text. A directive with more than one trailing form (a
' multi-statement template) joins all of them, in order - unexercised
' by any real rule today (see G-RENDER's own note on this), but the
' old format supported it and this preserves that.
Private Function JoinFormsText(fl As Collection, ByVal fromIdx As Long) As String
    Dim r As String
    Dim idx As Long
    For idx = fromIdx To fl.Count
        If Len(r) > 0 Then r = r & " "
        r = r & VLA.VlaWriteForm(fl.Item(idx))
    Next
    JoinFormsText = r
End Function

' =====================================================================
'  VOCABDIFF: structural diff between two vocabulary sources - see the
'  header note at this module's own version stamp for the design.
' =====================================================================

' One record per top-level form, in file order: (kind, key, canonical
' text, source line). Does NOT call EnglishLoadVocabularyText - a diff
' must not register rules, run macro probes, or touch whatever grammar
' is currently loaded; it only reads and classifies, mirroring that
' function's own head-symbol dispatch without any of its side effects.
' An unrecognized or malformed top-level form still gets a record
' (kind "other") instead of raising - this tool reports differences,
' it does not validate a vocabulary, so it is deliberately more
' tolerant than a real load.
Private Function DiffCollectItems(ByVal text As String) As Collection
    Dim forms As Collection, formLines As Collection
    Set forms = VLA.VlaReadFormsWithLines(text, formLines)

    Dim out As New Collection
    Dim k As Long
    k = 0
    Dim f As Variant
    For Each f In forms
        k = k + 1
        Dim ln As Long
        ln = CLng(formLines.Item(k))

        Dim kind As String, key As String, canon As String
        If Not IsObject(f) Then
            kind = "other"
            key = CStr(f) & " #" & k
            canon = CStr(f)
        Else
            Dim fl As Collection
            Set fl = f
            Dim head As String
            head = CStr(fl.Item(1))
            canon = VLA.VlaWriteForm(fl)

            If Len(head) > 13 And Right$(head, 13) = "-vla-override" Then
                kind = "override"
                key = StripQuoteSigil(CStr(fl.Item(2)))
            ElseIf Len(head) > 4 And Right$(head, 4) = "-vla" Then
                kind = "rule"
                key = StripQuoteSigil(CStr(fl.Item(2)))
            ElseIf head = "test-success" Then
                kind = "test-success"
                key = StripQuoteSigil(CStr(fl.Item(2)))
            ElseIf head = "test-fail" Then
                kind = "test-fail"
                key = StripQuoteSigil(CStr(fl.Item(2)))
            ElseIf head = "defmacro" Then
                kind = "macro"
                If fl.Count >= 2 And IsObject(fl.Item(2)) Then
                    Dim nf As Collection
                    Set nf = fl.Item(2)
                    key = CStr(nf.Item(1))
                Else
                    key = canon   ' malformed defmacro - fall back to itself
                End If
            ElseIf Len(head) > 9 And Right$(head, 9) = "-function" Then
                kind = "function"
                key = StripQuoteSigil(CStr(fl.Item(2)))
            Else
                kind = "other"
                key = head & " #" & k
            End If
        End If

        ' NOT "As New" - a New-typed Dim inside a loop auto-instantiates
        ' once and every later iteration reuses that SAME instance
        ' (Dim is hoisted; only the first Nothing access triggers New),
        ' so every record would end up pointing at one shared,
        ' ever-growing Collection instead of getting its own. Set
        ' fresh, explicitly, every iteration.
        Dim rec As Collection
        Set rec = New Collection
        rec.Add kind
        rec.Add key
        rec.Add canon
        rec.Add ln
        out.Add rec
    Next
    Set DiffCollectItems = out
End Function

' A record's own (kind, key) folded into one lookup key - kind keeps a
' rule and a same-named macro from colliding; folding keeps the match
' case/whitespace-blind, matching CollGet's own convention elsewhere
' in this module.
Private Function DiffItemKey(ByVal kind As String, ByVal key As String) As String
    DiffItemKey = VLA_Identity.Fold(kind & "|" & key)
End Function

Private Function DiffCounts(items As Collection) As String
    Dim rules As Long, overrides As Long, tsucc As Long, tfail As Long
    Dim macros As Long, funcs As Long, other As Long
    Dim it As Variant
    For Each it In items
        Dim rec As Collection
        Set rec = it
        Select Case CStr(rec.Item(1))
            Case "rule": rules = rules + 1
            Case "override": overrides = overrides + 1
            Case "test-success": tsucc = tsucc + 1
            Case "test-fail": tfail = tfail + 1
            Case "macro": macros = macros + 1
            Case "function": funcs = funcs + 1
            Case Else: other = other + 1
        End Select
    Next
    DiffCounts = rules & " rules, " & overrides & " overrides, " & macros & " macros, " & _
                 tsucc & " tests (" & tfail & " expected fails), " & funcs & " functions" & _
                 IIf(other > 0, ", " & other & " unrecognized", "")
End Function

' Keyed by DiffItemKey so a rule/override/test/macro/function-word
' each occupy their own namespace. A key present on both sides is
' UNCHANGED or CHANGED by comparing VLA.VlaWriteForm's canonical text
' (immune to reflow/reindent/reordering); present only on one side is
' REMOVED or ADDED. Report order: A's own order for CHANGED/REMOVED,
' then B's own order for ADDED - each side keeps its real order, this
' never invents one merged ordering neither file actually has.
Private Function DiffReport(itemsA As Collection, itemsB As Collection, _
                             ByVal labelA As String, ByVal labelB As String) As String
    Dim lookupB As New Collection
    Dim it As Variant
    For Each it In itemsB
        Dim rb0 As Collection
        Set rb0 = it
        Dim dkb As String
        dkb = DiffItemKey(CStr(rb0.Item(1)), CStr(rb0.Item(2)))
        If Not CollHasKey(lookupB, dkb) Then lookupB.Add rb0, dkb   ' first occurrence wins
    Next

    Dim matchedB As New Collection
    Dim added As Long, removed As Long, changed As Long, sameCount As Long
    Dim body As String

    For Each it In itemsA
        Dim ra As Collection
        Set ra = it
        Dim kindA As String, keyA As String, canonA As String, lineA As Long
        kindA = CStr(ra.Item(1))
        keyA = CStr(ra.Item(2))
        canonA = CStr(ra.Item(3))
        lineA = CLng(ra.Item(4))
        Dim dk As String
        dk = DiffItemKey(kindA, keyA)

        Dim found As Boolean
        Dim matchB As Variant
        AssignVar matchB, CollGet(lookupB, dk, found)
        If Not found Then
            removed = removed + 1
            body = body & "  REMOVED " & kindA & " " & labelA & ":" & lineA & " """ & keyA & """" & vbCrLf
        Else
            Dim rbm As Collection
            Set rbm = matchB
            If Not CollHasKey(matchedB, dk) Then matchedB.Add True, dk
            If CStr(rbm.Item(3)) = canonA Then
                sameCount = sameCount + 1
            Else
                changed = changed + 1
                body = body & "  CHANGED " & kindA & " """ & keyA & """" & vbCrLf
                body = body & "    " & labelA & ":" & lineA & "  " & canonA & vbCrLf
                body = body & "    " & labelB & ":" & CLng(rbm.Item(4)) & "  " & CStr(rbm.Item(3)) & vbCrLf
            End If
        End If
    Next

    For Each it In itemsB
        Dim rc As Collection
        Set rc = it
        Dim kindC As String, keyC As String, lineC As Long
        kindC = CStr(rc.Item(1))
        keyC = CStr(rc.Item(2))
        lineC = CLng(rc.Item(4))
        If Not CollHasKey(matchedB, DiffItemKey(kindC, keyC)) Then
            added = added + 1
            body = body & "  ADDED " & kindC & " " & labelB & ":" & lineC & " """ & keyC & """" & vbCrLf
        End If
    Next

    Dim r As String
    r = "VocabDiff: " & labelA & " (" & DiffCounts(itemsA) & ")" & vbCrLf
    r = r & "        vs " & labelB & " (" & DiffCounts(itemsB) & ")" & vbCrLf
    r = r & body
    r = r & changed & " changed, " & added & " added, " & removed & " removed, " & sameCount & " unchanged" & vbCrLf
    DiffReport = r
End Function

' Compares two vocabulary sources given as text. See this module's own
' VOCABDIFF.0 version-stamp note for the full design and its stated
' scope (two revisions of one vocabulary, not cross-language matching).
Public Function EnglishDiffVocabularyText(ByVal textA As String, ByVal textB As String, _
                                           Optional ByVal labelA As String = "A", _
                                           Optional ByVal labelB As String = "B") As String
    VLA_Provenance.VlaClosedToCells "EnglishDiffVocabularyText"
    EnglishDiffVocabularyText = DiffReport(DiffCollectItems(textA), DiffCollectItems(textB), labelA, labelB)
End Function

' File-path convenience wrapper, the same pairing EnglishLoadVocabulary
' takes over EnglishLoadVocabularyText.
Public Function EnglishDiffVocabulary(ByVal pathA As String, ByVal pathB As String) As String
    VLA_Provenance.VlaClosedToCells "EnglishDiffVocabulary"
    EnglishDiffVocabulary = EnglishDiffVocabularyText(VocabReadFile(pathA), VocabReadFile(pathB), pathA, pathB)
End Function

' LISTOPS-PROVENANCE: mirrors DefineMacro's own L17 docstring-index
' rule (VLA.bas) exactly - RegisterVocabMacro needs to know where the
' TEMPLATE half of a defmacro form starts, to wrap ONLY that half in
' (gen-row ...), leaving the signature and any docstring untouched.
' Small, stable, and duplicated rather than shared because DefineMacro
' is Private to a different module - the rule itself (L17: a string
' literal at form 3 is documentation only when at least one more form
' follows) is narrow and has not changed since it shipped.
Private Function MacroBodyStartIdx(macForm As Collection) As Long
    MacroBodyStartIdx = 3
    If macForm.Count >= 4 Then
        Dim d3 As Variant
        AssignVar d3, macForm.Item(3)
        If Not IsObject(d3) Then
            If Left$(CStr(d3), 1) = Chr$(34) Then MacroBodyStartIdx = 4
        End If
    End If
End Function

' F.13: registers one (defmacro ...) form - the same validation the
' old macro: handling did (name uniqueness, probe-transpile through
' the engine's own gates), but the name comes from the form's own
' structure (Item(2).Item(1), the "(name params...)" list's own first
' element) instead of VocabMacroName's hand-rolled text scan, and
' there is no "carries (defmacro ...) forms only" check left to make -
' the dispatch above only ever calls this when the form's own head
' symbol already proved that structurally.
Private Sub RegisterVocabMacro(macForm As Collection, ByVal sourceName As String, ByVal startLine As Long, _
                                Optional ByVal rowTag As String = "")
    ' LISTOPS-PROVENANCE: rowTag<>"" (this defmacro came from an
    ' (at-row label (defmacro ...)) directive, hand-written or
    ' generator-emitted) rewraps the TEMPLATE half only - signature and
    ' any docstring pass through untouched - in (gen-row "label" ...),
    ' VLA.bas's own EmitStmt case, so EVERY future call to this macro,
    ' in any program, carries the row it was generated from. rowTag=""
    ' (every macro before this pass, and any macro not at-row-wrapped)
    ' skips this entirely - effForm is macForm itself, byte-for-byte
    ' the old behavior.
    Dim effForm As Collection
    Set effForm = macForm
    If Len(rowTag) > 0 Then
        Dim bodyStart As Long
        bodyStart = MacroBodyStartIdx(macForm)
        Dim wrapped As New Collection
        wrapped.Add "gen-row"
        wrapped.Add Chr$(34) & rowTag
        Dim bi As Long
        For bi = bodyStart To macForm.Count
            wrapped.Add macForm.Item(bi)
        Next
        Dim rebuilt As New Collection
        rebuilt.Add "defmacro"
        rebuilt.Add macForm.Item(2)
        If bodyStart = 4 Then rebuilt.Add macForm.Item(3)   ' the docstring, untouched
        rebuilt.Add wrapped
        Set effForm = rebuilt
    End If

    Dim macText As String
    macText = VLA.VlaWriteForm(effForm)

    Dim nameForm As Collection
    Set nameForm = macForm.Item(2)
    Dim macName As String
    macName = CStr(nameForm.Item(1))

    Dim mnFound As Boolean
    mnFound = False
    Dim mnPrev As Variant
    mnPrev = CollGet(mVocabMacroNames, VLA_Identity.Fold(macName), mnFound)
    If mnFound Then
        ' U.9: the guard's teaching matches the case. Same path
        ' re-carried = a raw re-load without a reset (the loader is
        ' ADDITIVE by design for L4 composition - the resetting
        ' wrappers are what made weeks of reloads clean) - so say the
        ' fix. Different paths = the cross-file collision the guard
        ' was built for - the pinned wording stands.
        If CStr(mnPrev) = sourceName Then
            VLA_Messages.RaiseMsg "english-vocab-file-already-carried-same", "loc", ProvLoc(sourceName, startLine, rowTag)
        End If
        VLA_Messages.RaiseMsg "english-vocab-macro-name-collision", "loc", ProvLoc(sourceName, startLine, rowTag), "name", macName, "prev", CStr(mnPrev)
    End If
    ' P-PROBE: this used to re-transpile mVocabMacros (every macro
    ' registered so far) & macText on EVERY new registration -
    ' O(macros^2) in the number of vocab macros, confirmed the
    ' dominant cost of a full corpus load (BETA_REARVIEW.md's own
    ' P-PROBE entry). Read against VlaTranspile's actual Pass 1/Pass 2
    ' split (VLA.bas) before changing it: Pass 1 (DefineMacro) collects
    ' every top-level defmacro form into a FRESH mMacros Collection on
    ' every call regardless of what's fed in, and allows silent
    ' redefinition (`mMacros.Remove` then `Add`, no collision check);
    ' Pass 2 only expands/emits non-defmacro top forms, and the probe's
    ' old trailing "(sub vla-macro-check ())" called nothing - so no
    ' macro in the corpus is ever invoked or cross-checked against
    ' another here. The only thing this probe actually proves is that
    ' THIS macro's own form is well-formed (DefineMacro's reserved-
    ' name/param/template checks) and that its VlaWriteForm text
    ' round-trips through the reader - both entirely local to macText,
    ' independent of every other macro already carried. Re-feeding the
    ' whole accumulated corpus each time was pure waste; the name-
    ' collision case is already caught above (mVocabMacroNames), before
    ' this probe ever runs.
    ' Second round, found live: dropping the accumulated corpus above
    ' alone barely moved a real load's own wall time - VlaTranspile
    ' ALSO splices in and re-parses PreludeMacros() (prelude.vla, 34 KB
    ' / 46 macros) and re-registers all 46 of them via DefineMacro on
    ' EVERY call, a fixed ~8-15 ms cost (Timer-confirmed) paid by every
    ' registration regardless of the corpus fix above - the real
    ' dominant cost at today's corpus size. VLA.VlaProbeMacroForm
    ' (VLA.bas, same F5.0 push/pop-context discipline as VlaReadForms)
    ' runs exactly DefineMacro's own check with no prelude splice and
    ' no Pass 2 at all - the "(sub vla-macro-check ())" wrapper is gone
    ' too, since Pass 2 never validated anything macro-specific to
    ' begin with.
    On Error GoTo macroProbeFailed
    VLA.VlaProbeMacroForm macText
    On Error GoTo 0
    mVocabMacros = mVocabMacros & IIf(Len(mVocabMacros) > 0, vbCrLf, "") & macText
    mVocabMacroNames.Add sourceName, VLA_Identity.Fold(macName)
    Exit Sub

macroProbeFailed:
    Dim macErr As String
    macErr = Err.Description
    On Error GoTo 0
    VLA_Messages.RaiseMsg "english-vocab-macro-form-invalid", "loc", ProvLoc(sourceName, startLine, rowTag), "detail", macErr
End Sub

' U.10: the load-report counters line - one honest copy instead of
' an assembled memory. Counts are cumulative since the last reset
' (multi-file composition adds up, exactly like the rule store);
' the source names the LAST load.
Public Function EnglishVocabStats() As String
    VLA_Provenance.VlaClosedToCells "EnglishVocabStats"
    EnsureInit
    Dim nr As Long
    nr = mPatItems.Count - mPreludeCount
    Dim r As String
    r = "loaded: " & nr & " rule" & IIf(nr = 1, "", "s") & ", " & _
        mVocabMacroNames.Count & " macro" & IIf(mVocabMacroNames.Count = 1, "", "s") & ", " & _
        mTestsRun & " test" & IIf(mTestsRun = 1, "", "s") & _
        " (" & mFailsRun & " expected fail" & IIf(mFailsRun = 1, "", "s") & ")"
    If Len(mLastLoadSource) > 0 Then r = r & " from " & mLastLoadSource
    EnglishVocabStats = r
End Function

' GO.6: one line per distinct phrasebook source currently registered
' (the built-in prelude excluded), in first-load order, with a rule
' count - the "can a user see what they've loaded" visibility GO.6's
' own open question #3 asked for, alongside the ADD-not-replace
' semantics EnglishIdeLoadPhrasebook (VLA_IDE.bas) actually uses.
' AddPhraseRule's own override provenance format is "newSrc (overrides
' oldSrc)" - only the part before " (overrides" names who currently
' OWNS the rule, so that is the bucket key here; the full string still
' prints per rule wherever Explain already shows it (RuleSourceOf) -
' this report only answers "which files are active", not "who
' overrode whom". Linear same-name scan, not a keyed lookup: the
' number of distinct sources is always tiny (a base corpus plus a
' handful of loaded phrasebooks, per PersistPhrasebookPath's own
' 8-slot ceiling), so an O(n^2) scan over n sources costs nothing a
' human would notice - matching EnglishLintReport's own simplicity.
Public Function EnglishLoadedSourcesReport() As String
    VLA_Provenance.VlaClosedToCells "EnglishLoadedSourcesReport"
    EnsureInit
    Dim names As New Collection
    Dim counts() As Long
    ReDim counts(1 To mPatSources.Count + 1)
    Dim distinctCount As Long
    distinctCount = 0
    Dim i As Long
    For i = mPreludeCount + 1 To mPatSources.Count
        Dim src As String
        src = CStr(mPatSources.Item(i))
        Dim cut As Long
        cut = InStr(src, " (overrides ")
        If cut > 0 Then src = Left$(src, cut - 1)
        Dim foundAt As Long
        foundAt = 0
        Dim j As Long
        For j = 1 To distinctCount
            If CStr(names.Item(j)) = src Then
                foundAt = j
                Exit For
            End If
        Next j
        If foundAt = 0 Then
            distinctCount = distinctCount + 1
            names.Add src
            foundAt = distinctCount
            counts(foundAt) = 0
        End If
        counts(foundAt) = counts(foundAt) + 1
    Next i
    If distinctCount = 0 Then
        EnglishLoadedSourcesReport = "No phrasebook loaded beyond the built-in grammar."
        Exit Function
    End If
    Dim r As String
    For j = 1 To distinctCount
        r = r & CStr(names.Item(j)) & " - " & counts(j) & " rule" & IIf(counts(j) = 1, "", "s") & vbCrLf
    Next j
    EnglishLoadedSourcesReport = r
End Function

' Translate one test sentence and compare against the expected VLA
' (whitespace-normalized). Failures raise loudly with file and line:
' a vocabulary does not load unless its proofs hold.
Private Sub RunVocabTest(ByVal sentence As String, ByVal expected As String, _
                         ByVal sourceName As String, ByVal lineNo As Long, Optional ByVal rowTag As String = "")
    Dim savedD As Collection, savedA As Collection
    Set savedD = mDeclared
    Set savedA = mAssigned
    Set mDeclared = New Collection
    Set mAssigned = New Collection
    ' S2: a proof firing is evidence of loading, not of usage - the
    ' counters measure real programs, so every rule with a test: line
    ' does not arrive pre-counted at every load. Restored on BOTH
    ' exit paths.
    Dim savedSusp As Boolean
    savedSusp = mUsageSuspended
    mUsageSuspended = True

    Dim toks() As String
    Dim pos As Long
    Dim got As String
    Dim d As String

    On Error GoTo failed
    toks = CanonicalizeStructuralWords(EnTokenize(sentence))   ' LX5.1
    pos = 1
    mLastRuleIdx = 0
    mCurLine = 0                   ' LX.13: a proof has no program line; ProvLoc names its own
    mTopSentence = True            ' AXM.2: a proof's sentence stands as a program's row does
    got = ParseStmt(toks, pos, 0)
    RefuseCellShapedRead got, 0    ' LX.13: the check a program's sentence meets in ParseTracked
    Do While TokAt(toks, pos) = PARA_TOK
        pos = pos + 1
    Loop
    If pos <= UBound(toks) Then
        VLA_Messages.RaiseMsg "english-extra-words-after-statement"
    End If
    On Error GoTo 0
    ' The passing sentence becomes the rule's worked example.
    If mLastRuleIdx > 0 Then
        On Error Resume Next
        mRuleExamples.Add sentence, "r" & mLastRuleIdx
        On Error GoTo 0
        BumpRuleTestCount mLastRuleIdx   ' AS.1: the real firing count
    End If
    Set mDeclared = savedD
    Set mAssigned = savedA
    mUsageSuspended = savedSusp

    If NormalizeWs(got) <> NormalizeWs(expected) Then
        VLA_Messages.RaiseMsg "english-test-failed", "loc", ProvLoc(sourceName, lineNo, rowTag), "sentence", sentence, "expected", NormalizeWs(expected), "got", NormalizeWs(got)
    End If
    Exit Sub

failed:
    d = Err.Description
    Set mDeclared = savedD
    Set mAssigned = savedA
    mUsageSuspended = savedSusp
    VLA_Messages.RaiseMsg "english-test-failed-to-translate", "loc", ProvLoc(sourceName, lineNo, rowTag), "sentence", sentence, "error", d
End Sub

' AS.1: the counting primitive for mRuleTestCounts - same "Collections
' cannot update in place, remove and re-add under the same key" idiom
' BumpUsage already established (see there for the fuller reasoning),
' minus BumpUsage's own case-folding (a rule INDEX, not an author-typed
' key, is already canonical) and minus its mUsageSuspended gate (a
' proof firing is never suspended - see this file's own field comment
' on mRuleTestCounts).
Private Sub BumpRuleTestCount(ByVal ruleIdx As Long)
    If mRuleTestCounts Is Nothing Then Set mRuleTestCounts = New Collection
    Dim key As String
    key = "r" & ruleIdx
    Dim found As Boolean
    Dim cur As Variant
    cur = CollGet(mRuleTestCounts, key, found)
    If found Then
        mRuleTestCounts.Remove key
        mRuleTestCounts.Add CLng(cur) + 1, key
    Else
        mRuleTestCounts.Add 1&, key
    End If
End Sub

' G4: the negative proof. Translate the sentence with the same
' machinery as RunVocabTest (state saved, usage suspended - a proof
' firing is evidence of loading, not usage, negatives included).
' If it TRANSLATES, the proof fails: the vocabulary was supposed to
' refuse this. If it refuses but the message lacks the fragment
' (whitespace-normalized, case-blind - the suite's Norm philosophy),
' the wording drifted and the proof fails naming both texts. Either
' failure refuses the whole load, exactly like test:.
Private Sub RunVocabFailTest(ByVal sentence As String, ByVal fragment As String, _
                             ByVal sourceName As String, ByVal lineNo As Long, Optional ByVal rowTag As String = "")
    Dim savedD As Collection, savedA As Collection
    Set savedD = mDeclared
    Set savedA = mAssigned
    Set mDeclared = New Collection
    Set mAssigned = New Collection
    Dim savedSusp As Boolean
    savedSusp = mUsageSuspended
    mUsageSuspended = True

    Dim toks() As String
    Dim pos As Long
    Dim got As String
    Dim d As String

    On Error GoTo refused
    toks = CanonicalizeStructuralWords(EnTokenize(sentence))   ' LX5.1
    pos = 1
    mCurLine = 0                   ' LX.13: a proof has no program line
    mTopSentence = True            ' AXM.2: a proof's sentence stands as a program's row does
    got = ParseStmt(toks, pos, 0)
    RefuseCellShapedRead got, 0    ' LX.13: the check a program's sentence meets in ParseTracked
    Do While TokAt(toks, pos) = PARA_TOK
        pos = pos + 1
    Loop
    If pos <= UBound(toks) Then
        VLA_Messages.RaiseMsg "english-extra-words-after-statement"
    End If
    On Error GoTo 0
    Set mDeclared = savedD
    Set mAssigned = savedA
    mUsageSuspended = savedSusp
    VLA_Messages.RaiseMsg "english-failtest-translated", "loc", ProvLoc(sourceName, lineNo, rowTag), "sentence", sentence, "became", NormalizeWs(got)
    Exit Sub

refused:
    d = Err.Description
    Set mDeclared = savedD
    Set mAssigned = savedA
    mUsageSuspended = savedSusp
    If InStr(1, NormalizeWs(d), NormalizeWs(fragment), vbTextCompare) = 0 Then
        VLA_Messages.RaiseMsg "english-failtest-message-drifted", "loc", ProvLoc(sourceName, lineNo, rowTag), "sentence", sentence, "wanted", fragment, "message", d
    End If
End Sub

' Collapse all whitespace runs to single spaces for test comparison.
Private Function NormalizeWs(ByVal s As String) As String
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormalizeWs = Trim$(s)
End Function

' =====================================================================
'  S2: rule-usage profiling - what does the grammar ACTUALLY do?
'  The parse-failure log captures what users couldn't say; these
'  counters capture what the loaded grammar really does: which phrase
'  rules fire (every firing, nested included), which structural form
'  claimed each top-level sentence, and - just as important - which
'  loaded rules NEVER fire. Counters are in-memory and session-scoped,
'  keyed by pattern text so they survive grammar resets and reloads;
'  vocab test: proofs are deliberately not counted (a proof firing is
'  evidence of loading, not of usage). Consumers on the roadmap: G1
'  merges the rule families that fire and reviews the dead ones for
'  deletion; U2 pins the most-used sentences on evidence; latency work
'  names its dead weight. Persistence across sessions is deliberately
'  deferred - the pilot's corpus pipeline (M2a) is the durable home
'  for usage data; this instrument is for the dev loop first.
'
'    Debug.Print EnglishRuleUsage()      the report, sorted by count
'    EnglishRuleUsageCount("rule: set {v:var} to {e:expr}")
'    EnglishRuleUsageReset               start a fresh measurement
' =====================================================================

' =====================================================================
'  S4.2: the resolve check - S4's re-scope after the probe's empirical
'  death. We generate the code and we know every name it may call, so
'  helper resolution needs no VBA compiler: every called name that
'  starts with "vla" must be either defined in the program's own VLA
'  (its subs/functions, pass 1) or provided by the runtime
'  (VlaHelperManifest, cross-module - the S3 precedent). Anything
'  else is the V5.3 class - a dialect template's typo'd helper, a
'  program expecting a newer Frazaro - and refuses at CHECK, naming
'  the helper and its line, before anything is injected. Names not
'  vla-prefixed pass: VBA builtins and user-word calls belong to
'  VBA's own judgement (the recorded residual). String literals are
'  skipped; (at-line N ...) markers thread the source line to the
'  refusal - and source line IS sheet row since S3.3. An empty
'  manifest means "cannot verify" and passes: the check is auxiliary
'  machinery and fails softer than the Run it guards.
' =====================================================================
Public Function EnglishResolveCheck(ByVal vlaText As String, _
                                    Optional ByRef lineOut As Long) As String
    VLA_Provenance.VlaClosedToCells "EnglishResolveCheck"
    lineOut = 0
    Dim manifest As String
    ' V8: one manifest read per session (see mManifestCache).
    If Len(mManifestCache) = 0 Then
        On Error Resume Next
        mManifestCache = VlaHelperManifest()
        On Error GoTo 0
    End If
    manifest = mManifestCache
    If Len(Trim$(manifest)) = 0 Then Exit Function

    Dim defined As String
    defined = " "
    Dim n As Long
    n = Len(vlaText)
    Dim pass As Long
    For pass = 1 To 2
        Dim inLit As Boolean
        inLit = False
        Dim curLine As Long
        curLine = 0
        Dim i As Long
        i = 1
        Do While i <= n
            Dim c As String
            c = Mid$(vlaText, i, 1)
            If inLit Then
                If c = "\" Then
                    i = i + 2
                ElseIf c = """" Then
                    inLit = False
                    i = i + 1
                Else
                    i = i + 1
                End If
            ElseIf c = """" Then
                inLit = True
                i = i + 1
            ElseIf c = "(" Then
                Dim j As Long
                j = i + 1
                Do While j <= n And Mid$(vlaText, j, 1) = " "
                    j = j + 1
                Loop
                Dim h As Long
                h = j
                Do While h <= n
                    If InStr(" ()" & vbCr & vbLf & vbTab, Mid$(vlaText, h, 1)) > 0 Then Exit Do
                    h = h + 1
                Loop
                Dim head As String
                head = Mid$(vlaText, j, h - j)
                Dim keyName As String
                keyName = VLA_Identity.Fold(Replace(Replace(head, "-", ""), "_", ""))
                If pass = 1 Then
                    If keyName = "sub" Or keyName = "function" Then
                        ' the next symbol is a defined name
                        Dim j2 As Long
                        j2 = h
                        Do While j2 <= n And Mid$(vlaText, j2, 1) = " "
                            j2 = j2 + 1
                        Loop
                        Dim h2 As Long
                        h2 = j2
                        Do While h2 <= n
                            If InStr(" ()" & vbCr & vbLf & vbTab, Mid$(vlaText, h2, 1)) > 0 Then Exit Do
                            h2 = h2 + 1
                        Loop
                        If h2 > j2 Then
                            defined = defined & VLA_Identity.Fold(Replace(Replace(Mid$(vlaText, j2, h2 - j2), "-", ""), "_", "")) & " "
                        End If
                    ElseIf keyName = "defmacro" Then
                        ' L4.1 (maiden-run incident, owner-caught): a
                        ' carried macro DEFINES its name for resolution
                        ' - the call expands away at transpile and can
                        ' never miss at runtime - but pass 1 predated
                        ' L4 and only read sub/function, so the first
                        ' vocabulary macro drew the missing-helper
                        ' dialog at Reload. This engine's defmacro puts
                        ' the name INSIDE the signature list -
                        ' (defmacro (name params...) ...) - the L2.1
                        ' dialect lesson, third appearance, so skip to
                        ' the inner "(" before reading the name. Also
                        ' covers a raw-row defmacro a program carries
                        ' itself (L0), for free.
                        Dim j3 As Long
                        j3 = h
                        Do While j3 <= n And InStr(" " & vbCr & vbLf & vbTab, Mid$(vlaText, j3, 1)) > 0
                            j3 = j3 + 1
                        Loop
                        If Mid$(vlaText, j3, 1) = "(" Then
                            j3 = j3 + 1
                            Do While j3 <= n And InStr(" " & vbCr & vbLf & vbTab, Mid$(vlaText, j3, 1)) > 0
                                j3 = j3 + 1
                            Loop
                            Dim h3 As Long
                            h3 = j3
                            Do While h3 <= n
                                If InStr(" ()" & vbCr & vbLf & vbTab, Mid$(vlaText, h3, 1)) > 0 Then Exit Do
                                h3 = h3 + 1
                            Loop
                            If h3 > j3 Then
                                defined = defined & VLA_Identity.Fold(Replace(Replace(Mid$(vlaText, j3, h3 - j3), "-", ""), "_", "")) & " "
                            End If
                        End If
                    End If
                Else
                    If keyName = "atline" Then
                        curLine = CLng(Val(Mid$(vlaText, h)))
                    ElseIf Left$(keyName, 3) = "vla" Then
                        If InStr(defined, " " & keyName & " ") = 0 And _
                           InStr(manifest, " " & keyName & " ") = 0 Then
                            lineOut = curLine
                            EnglishResolveCheck = head
                            Exit Function
                        End If
                    End If
                End If
                If h > i Then i = h Else i = i + 1
            Else
                i = i + 1
            End If
        Loop
    Next
End Function

Public Function EnglishRuleUsage() As String
    VLA_Provenance.VlaClosedToCells "EnglishRuleUsage"
    EnsureInit
    Dim r As String
    r = "===== RULE USAGE (this session) =====" & vbCrLf
    Dim n As Long
    If Not mUsageKeys Is Nothing Then n = mUsageKeys.Count
    If n = 0 Then
        r = r & "  (no sentences translated yet this session)" & vbCrLf
    Else
        ' Copy to arrays and selection-sort descending; ties keep
        ' first-seen order (strict > leaves earlier entries in place).
        Dim keys() As String
        Dim cnts() As Long
        ReDim keys(1 To n)
        ReDim cnts(1 To n)
        Dim i As Long, j As Long
        Dim found As Boolean
        For i = 1 To n
            keys(i) = mUsageKeys.Item(i)
            cnts(i) = CLng(CollGet(mUsageCounts, VLA_Identity.Fold(keys(i)), found))
        Next
        Dim best As Long, tk As String, tc As Long
        For i = 1 To n - 1
            best = i
            For j = i + 1 To n
                If cnts(j) > cnts(best) Then best = j
            Next
            If best <> i Then
                tk = keys(i): keys(i) = keys(best): keys(best) = tk
                tc = cnts(i): cnts(i) = cnts(best): cnts(best) = tc
            End If
        Next
        r = r & "fired:" & vbCrLf
        For i = 1 To n
            r = r & Right$("      " & cnts(i), 6) & "  " & keys(i) & vbCrLf
        Next
    End If

    ' Dead-rule view: every currently loaded phrase rule with no
    ' count. (Counts for rules no longer loaded still show above -
    ' text-keyed counters outlive the rules they measured.)
    Dim deadCount As Long
    Dim dead As String
    Dim k As Long
    For k = 1 To mPatTexts.Count
        If Not UsageHasKey("rule: " & mPatTexts.Item(k)) Then
            dead = dead & "        " & mPatTexts.Item(k) & vbCrLf
            deadCount = deadCount + 1
        End If
    Next
    If deadCount > 0 Then
        r = r & "never fired (" & deadCount & " of " & mPatTexts.Count & _
                " loaded phrase rules):" & vbCrLf & dead
    Else
        r = r & "  (every loaded phrase rule has fired)" & vbCrLf
    End If
    r = r & "  (vocab test: proofs are not counted; counters survive" & vbCrLf & _
            "   Reload - EnglishRuleUsageReset starts a fresh measurement)" & vbCrLf
    EnglishRuleUsage = r
End Function

' Programmatic accessor (the self-test's window, and any future tool's):
' the full display key, e.g. "rule: set {v:var} to {e:expr}" or
' "form: the Create declaration". Unknown keys read 0.
Public Function EnglishRuleUsageCount(ByVal key As String) As Long
    VLA_Provenance.VlaClosedToCells "EnglishRuleUsageCount"
    If mUsageCounts Is Nothing Then Exit Function
    Dim found As Boolean
    Dim v As Variant
    v = CollGet(mUsageCounts, VLA_Identity.Fold(key), found)
    If found Then EnglishRuleUsageCount = CLng(v)
End Function

Public Sub EnglishRuleUsageReset()
    Set mUsageCounts = Nothing
    Set mUsageKeys = Nothing
End Sub

' The counting primitive. Keys are lowercased (every text comparison
' in this project is case-insensitive; patterns arrive in the case
' their author wrote). Collections cannot update in place - remove
' and re-add under the same key.
Private Sub BumpUsage(ByVal key As String)
    If mUsageSuspended Then Exit Sub
    If mUsageCounts Is Nothing Then
        Set mUsageCounts = New Collection
        Set mUsageKeys = New Collection
    End If
    Dim disp As String
    disp = key                       ' the report shows author's case
    key = VLA_Identity.Fold(key)                ' the count key is case-blind
    Dim found As Boolean
    Dim cur As Variant
    cur = CollGet(mUsageCounts, key, found)
    If found Then
        mUsageCounts.Remove key
        mUsageCounts.Add CLng(cur) + 1, key
    Else
        mUsageCounts.Add 1&, key
        mUsageKeys.Add disp
    End If
End Sub

Private Function UsageHasKey(ByVal key As String) As Boolean
    If mUsageCounts Is Nothing Then Exit Function
    UsageHasKey = CollHasKey(mUsageCounts, VLA_Identity.Fold(key))
End Function

' All accumulated grammar warnings from rule registration, or a clean
' bill of health. Print after loading vocabularies:
'   Debug.Print EnglishLintReport()
Public Function EnglishLintReport() As String
    VLA_Provenance.VlaClosedToCells "EnglishLintReport"
    EnsureInit
    If mLintWarnings.Count = 0 Then
        EnglishLintReport = "No grammar warnings."
        Exit Function
    End If
    Dim r As String
    Dim e As Variant
    For Each e In mLintWarnings
        r = r & "WARNING: " & e & vbCrLf
    Next
    EnglishLintReport = r
End Function

' Remove all loaded/added rules, keeping only the built-in prelude.
' Call before reloading vocabulary files so reloads are idempotent.
Public Sub EnglishResetGrammar()
    EnsureInit
    Do While mPatItems.Count > mPreludeCount
        mPatItems.Remove mPatItems.Count
        mPatForms.Remove mPatForms.Count
        mPatTexts.Remove mPatTexts.Count
        mPatSigs.Remove mPatSigs.Count
        mPatSources.Remove mPatSources.Count
    Loop
    mLoadSource = ""
    mVocabMacros = ""
    Set mVocabMacroNames = New Collection
    Set VLA_English.mKeywordAlias = New Collection     ' LX5.1: no aliases survive a reset
    Set VLA_English.mKeywordAliasWords = New Collection ' LE.12: nor the list of their words
    Set VLA_English.mNegatingOwn = New Collection      ' LE.12: nor a phrasebook's words that negate
    mTestsRun = 0                         ' U.10
    mFailsRun = 0
    mLastLoadSource = ""
    Set mProofSentences = Nothing         ' the readings: nobody is asking after a reset
    VlaAproposCarry "", ""                ' L11.1/APROPOSPLUS: apropos back to prelude-only
    ' (Overrides never reach the prelude zone - the built-in core is
    ' not overridable, so popping to mPreludeCount restores exactly
    ' the built-ins, provenance included.)
    Set mLintWarnings = New Collection
    Set mRuleExamples = New Collection    ' indices shift on reset
    Set mRuleTestCounts = New Collection  ' AS.1: same reason - indices shift
    RegisterBuiltinFuncWords              ' drop user-added function words
    mDspValid = False                     ' V7: indices shifted here too
    RebuildSigOwner                       ' G3 perf: same reason - popping
                                           ' back to mPreludeCount leaves
                                           ' mSigOwner's own entries for
                                           ' every removed rule stale (live
                                           ' bug, caught this way: a LATER
                                           ' registration's duplicate check
                                           ' looked up a stale index and
                                           ' mPatTexts.Item(that index)
                                           ' subscripted out of range,
                                           ' since the freshly-reset table
                                           ' doesn't have that many rows
                                           ' yet) - cheap even called this
                                           ' often, since it only ever
                                           ' walks back down to the small,
                                           ' fixed prelude
End Sub

Public Function EnglishRuleCount() As Long
    VLA_Provenance.VlaClosedToCells "EnglishRuleCount"
    EnsureInit
    EnglishRuleCount = mPatItems.Count
End Function

' Read a text file as UTF-8 with an ANSI fallback. (Kept private and
' duplicated from VLA_Loader so this module stays self-contained.)
Private Function VocabReadFile(ByVal filePath As String) As String
    On Error GoTo ansiFallback
    Dim st As Object
    ' V8: reuse the session's stream (see mVocabStream).
    If mVocabStream Is Nothing Then Set mVocabStream = CreateObject("ADODB.Stream")
    Set st = mVocabStream
    st.Type = 2                              ' adTypeText
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile filePath
    VocabReadFile = st.ReadText(-1)
    st.Close
    Exit Function

ansiFallback:
    ' A failed UTF-8 read may leave the stream open or wedged - drop
    ' the cached object entirely; the next call recreates it.
    On Error Resume Next
    mVocabStream.Close
    On Error GoTo 0
    Set mVocabStream = Nothing
    On Error GoTo 0
    Dim f As Integer
    Dim b() As Byte
    f = FreeFile
    Open filePath For Binary Access Read As #f
    If LOF(f) = 0 Then
        Close #f
        VocabReadFile = ""
        Exit Function
    End If
    ReDim b(0 To LOF(f) - 1)
    Get #f, , b
    Close #f
    VocabReadFile = StrConv(b, vbUnicode)
End Function

' =====================================================================
'  Diagnostics: best-partial-match error messages
' =====================================================================

' Record a rule-attempt failure at token position p, keeping the
' attempt that got furthest. The earliest-registered rule to reach
' mBestProgress leads (mBestExpect, the grammar's own precedence
' order, unchanged) - LE.2: ruleIdx (the mPatItems/mPatTexts index of
' the rule that was attempting the match) rides alongside in
' mBestTieIdx, growing past that one leader whenever a LATER rule
' reaches the exact same furthest position (a genuine tie: same
' prefix, different next word), so DidYouMean can offer every rule
' that got equally far, not just whichever was registered first.
Private Sub NoteFail(ByVal p As Long, ByVal expected As String, ByVal ruleIdx As Long)
    If p > mBestProgress Then
        mBestProgress = p
        mBestExpect = expected
        Set mBestTieIdx = New Collection
        mBestTieIdx.Add ruleIdx
    ElseIf p = mBestProgress And mBestTieIdx.Count < 3 Then
        Dim tv As Variant
        For Each tv In mBestTieIdx
            If CLng(tv) = ruleIdx Then Exit Sub
        Next
        mBestTieIdx.Add ruleIdx
    End If
End Sub

' Human description of a slot category, for error messages.
' G1: expected-token description for an alternation slot -
' "one of 'into'/'in'" - used by the near-miss reporting the same
' way SlotDesc serves the category slots.
Private Function AltDesc(ByVal cat As String) As String
    Dim alts() As String
    Dim ai As Long
    Dim r As String
    Dim sf As Collection
    Dim f As Variant
    alts = Split(cat, "|")
    For ai = LBound(alts) To UBound(alts)
        ' G1.1: a stem/suffix branch lists BOTH surfaces - the reader
        ' of a near-miss sees words, never the notation.
        Set sf = SurfaceForms(VLA_Identity.Fold(alts(ai)))
        For Each f In sf
            If Len(r) > 0 Then r = r & "/"
            r = r & "'" & CStr(f) & "'"
        Next
    Next
    AltDesc = "one of " & r
End Function

' =====================================================================
'  G2: reference shape validators. Check-time can judge SHAPE, never
'  existence - a well-formed range may still be missing at runtime,
'  and that stays runtime's step-numbered job. Quoted references
'  never arrive here (quotes assert at the binding site). A bang
'  splits an optional sheet qualifier (data!b2, and the chained
'  data!a1:b10) from the reference; 'Q1 Data'!A1 forms are string-
'  tagged by the tokenizer and thus assert as quoted. The honest
'  limits, recorded: a 1-3 letter word passes the column shape
'  ("cat" is a legal-looking column), and :sheet validates nothing -
'  any word can name a sheet, so that category exists for the touch
'  data below, not for refusals.
' =====================================================================
Private Function RefShapeOk(ByVal cat As String, ByVal tok As String) As Boolean
    Dim tail As String
    Dim bp As Long
    tail = tok
    If cat = "cell" Or cat = "range" Then
        bp = InStrRev(tail, "!")
        If bp > 0 Then
            If bp = 1 Or bp = Len(tail) Then Exit Function
            tail = Mid$(tail, bp + 1)
        End If
    End If
    Select Case cat
        Case "cell": RefShapeOk = IsCellPart(tail)
        Case "range": RefShapeOk = IsRangePart(tail)
        Case "column": RefShapeOk = IsColLetters(tail)
        Case "sheet": RefShapeOk = True
        Case "color": RefShapeOk = IsColorWord(tail)
    End Select
End Function

Private Function IsColLetters(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) < 1 Or Len(s) > 3 Then Exit Function
    For i = 1 To Len(s)
        If Not Mid$(s, i, 1) Like "[a-z]" Then Exit Function
    Next
    IsColLetters = True
End Function

Private Function IsRowDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) < 1 Or Len(s) > 7 Then Exit Function
    For i = 1 To Len(s)
        If Not Mid$(s, i, 1) Like "[0-9]" Then Exit Function
    Next
    IsRowDigits = True
End Function

' Letters then digits - A1, aa100 - both parts present and sized.
Private Function IsCellPart(ByVal s As String) As Boolean
    Dim i As Long
    i = 1
    Do While i <= Len(s)
        If Mid$(s, i, 1) Like "[a-z]" Then i = i + 1 Else Exit Do
    Loop
    If i = 1 Or i > Len(s) Then Exit Function
    IsCellPart = IsColLetters(Left$(s, i - 1)) And IsRowDigits(Mid$(s, i))
End Function

' A cell IS a range; a span pairs two parts of ONE kind - cells
' (A1:C50), column letters (A:C), or row numbers (1:5).
Private Function IsRangePart(ByVal s As String) As Boolean
    Dim cp As Long
    cp = InStr(s, ":")
    If cp = 0 Then
        IsRangePart = IsCellPart(s)
        Exit Function
    End If
    Dim a As String, b As String
    a = Left$(s, cp - 1)
    b = Mid$(s, cp + 1)
    If InStr(b, ":") > 0 Then Exit Function
    IsRangePart = (IsCellPart(a) And IsCellPart(b)) _
               Or (IsColLetters(a) And IsColLetters(b)) _
               Or (IsRowDigits(a) And IsRowDigits(b))
End Function

' G2: the machine-readable "what does this rule touch" surface,
' pre-registered for U1's Rehearse (one band later). One line per
' loaded rule carrying typed reference slots: the pattern, then its
' slotname:category pairs. Shape-blind rules are omitted - the
' report answers "which rules touch the workbook, and through what".
'   ?EnglishListRefSlots   in the Immediate window prints it.
Public Function EnglishListRefSlots() As String
    VLA_Provenance.VlaClosedToCells "EnglishListRefSlots"
    EnsureInit
    Dim r As String
    Dim i As Long
    Dim items As Collection
    Dim it As Variant
    Dim t As String, sn As String, ct As String
    Dim lineTxt As String
    For i = 1 To mPatItems.Count
        Set items = mPatItems.Item(i)
        lineTxt = ""
        For Each it In items
            t = it
            If IsSlotTok(t, sn, ct) Then
                Select Case ct
                    Case "range", "cell", "column", "sheet", "color", "path"
                        If Len(lineTxt) > 0 Then lineTxt = lineTxt & ", "
                        lineTxt = lineTxt & sn & ":" & ct
                End Select
            End If
        Next
        If Len(lineTxt) > 0 Then
            r = r & mPatTexts.Item(i) & "  ->  " & lineTxt & vbCrLf
        End If
    Next
    EnglishListRefSlots = r
End Function

' G3: which file a rule came from - "(built-in)", "(added directly)",
' or the phrasebook's source name, with " (overrides <file>)" when an
' override: replaced an earlier rule. Explain prints it, so "which
' file won this sentence" is one Explain away - the load-order
' question answered per sentence instead of by archaeology.
' G3: the provenance of the rule that matched the last translated
' sentence - the machine-readable half of Explain's "[from ...]",
' for pins and future tooling (the phrasebook manager's "which file
' won this rule" column is this function walked over a program).
Public Function EnglishRuleSource() As String
    VLA_Provenance.VlaClosedToCells "EnglishRuleSource"
    If mLastRuleIdx > 0 Then EnglishRuleSource = RuleSourceOf(mLastRuleIdx)
End Function

Private Function RuleSourceOf(ByVal idx As Long) As String
    If idx >= 1 And idx <= mPatSources.Count Then
        RuleSourceOf = mPatSources.Item(idx)
    Else
        RuleSourceOf = "(unknown)"
    End If
End Function

' Render one token back into user-facing form.
Private Function RenderTok(ByVal t As String) As String
    If IsStrTok(t) Then
        RenderTok = """" & Mid$(t, 2) & """"
    Else
        RenderTok = t
    End If
End Function

' Render tokens first..last as readable text.
Private Function RenderTokens(toks() As String, ByVal first As Long, ByVal last As Long) As String
    Dim r As String
    Dim i As Long
    For i = first To last
        If Len(r) > 0 Then r = r & " "
        r = r & RenderTok(TokAt(toks, i))
    Next
    RenderTokens = r
End Function

' Build the failure message for an ununderstood sentence, using the
' best partial match if any rule made real progress, and suggesting
' registered phrases that start with the same first word.
Private Function BuildParseError(toks() As String, ByVal pos As Long) As String
    Dim msg As String
    Dim found As String

    If mBestProgress > pos Then
        found = TokAt(toks, mBestProgress)
        If Len(found) = 0 Or found = "." Then
            found = "the end of the sentence"
        Else
            found = "'" & RenderTok(found) & "'"
        End If
        msg = "I understood '" & RenderTokens(toks, pos, mBestProgress - 1) & _
              "' - then I expected " & mBestExpect & " but found " & found & "."
    Else
        msg = "Don't understand: '" & SentenceContext(toks, pos) & "'"
    End If

    Dim suggest As String
    Dim bestTies As Collection
    If mBestProgress > pos Then Set bestTies = mBestTieIdx
    suggest = DidYouMean(PeekWord(toks, pos), bestTies)
    If Len(suggest) > 0 Then
        msg = msg & " Did you mean: " & suggest
    ElseIf mPatItems.Count <= mPreludeCount Then
        ' No sentence starts with this word AND nothing beyond the
        ' prelude is registered: almost always a missing/lost
        ' EnglishLoadVocabulary (VBA state resets clear the grammar).
        ' The message says what happened, never how to fix it in VBA:
        ' a person reading a red row neither knows nor needs VBA (the
        ' owner's rule, 2026-09-26; docs/IMMEDIATE.md has the commands).
        msg = msg & " Only the " & mPatItems.Count & " built-in phrases are loaded: Frazaro's phrasebook did not load, so it can read almost no sentence. If this happens again after Validate Instructions, reinstall Frazaro."
    Else
        ' SOP.6's live pass: this pointed at a "Known Sentences" button
        ' the ribbon has not had since LE.1 - it is "What can I say?".
        msg = msg & " No loaded sentence starts with '" & PeekWord(toks, pos) & _
              "' - press What can I say? on the Frazaro tab to see all " & mPatItems.Count & _
              " sentences this program understands."
    End If
    Dim ep As Long
    ep = pos
    If mBestProgress > pos Then ep = mBestProgress
    msg = msg & LineTag(ep)
    BuildParseError = msg
End Function

' Up to three registered phrase patterns to suggest. LE.2: bestTies
' (every rule NoteFail recorded as tied for the furthest progress into
' THIS sentence, earliest-registered first, wired through from
' BuildParseError) leads when present - a relevance-scored near-miss
' list, not a guess, and no longer a single pick: two rules that
' genuinely diverge at the exact same token (same prefix, different
' next word) both surface, instead of only the earlier-registered one
' winning silently. The first-word scan that used to be the whole
' function now only fills any slots ties left open, skipping every
' tied index so none is ever repeated.
Private Function DidYouMean(ByVal firstWord As String, bestTies As Collection) As String
    Dim r As String
    Dim i As Long, hits As Long
    Dim items As Collection
    Dim tv As Variant

    If Not bestTies Is Nothing Then
        For Each tv In bestTies
            If hits > 0 Then r = r & "  |  "
            r = r & "'" & mPatTexts.Item(CLng(tv)) & "'"
            hits = hits + 1
        Next
    End If

    If Len(firstWord) > 0 And hits < 3 Then
        For i = 1 To mPatItems.Count
            If Not TiedAt(bestTies, i) Then
                Set items = mPatItems.Item(i)
                If items.Item(1) = firstWord Then
                    If hits > 0 Then r = r & "  |  "
                    r = r & "'" & mPatTexts.Item(i) & "'"
                    hits = hits + 1
                    If hits = 3 Then Exit For
                End If
            End If
        Next
    End If

    DidYouMean = r
End Function

' Whether rule idx is already in DidYouMean's tie list, so the
' first-word fallback never repeats a suggestion the tie already gave.
Private Function TiedAt(ties As Collection, ByVal idx As Long) As Boolean
    If ties Is Nothing Then Exit Function
    Dim tv As Variant
    For Each tv In ties
        If CLng(tv) = idx Then
            TiedAt = True
            Exit Function
        End If
    Next
End Function

' The structural shapes: they live in the parser, not the rule list,
' so they are written out by hand here - shared by EnglishListPhrases
' (the flat cheat-sheet text) and EnglishPhraseRows (the structured
' Category/Template/Example table, LE.1 and LE.11) so the two never drift
' apart. Kept honest by a self-test that asserts each one appears in
' EnglishListPhrases's own output, so adding a structural form without
' updating this list fails a named test rather than silently hiding
' the form from users.
Private Function PhraseBuiltinShapes() As Variant
    PhraseBuiltinShapes = Array( _
        "Create a number/text/value/list/lookup called <name>.", _
        "If <condition>, <sentence>.", _
        "If <condition>: ...  Otherwise, if <condition>: ...  Otherwise: ...", _
        "When <value> is <case>: ...  When it is <case>: ...  Otherwise: ...", _
        "Try: ...  If that fails: ...", _
        "Repeat <n> times: ...        (the word ""counter"" runs 1 to N)", _
        "Repeat until <condition>: ...", _
        "While <condition>: ...", _
        "Count <name> from <a> to <b>: ...   (also ""down from"")", _
        "For each <x> in <collection>: ...", _
        "Stop the loop.   Done.", _
        "To <name>: ...  then  <name>.       (your own actions; ""with"" adds parameters)", _
        "To <name> of <param>: ...  Give back <value>.   (then ""<name> of x"" works anywhere a value goes)", _
        "To [get] <name> using <p> of <default> and <q>: ...   (named parameters; call: <name> using <p> of 5, defaults fill the rest)", _
        "To get <name>: ...  Give back <value>.   (no parameters; then <name> alone is a value anywhere)", _
        "Define <name> as <fixed value>.")
End Function

' A "what can I say" cheat sheet: every registered phrase (prelude +
' loaded), grouped by first word in first-encounter order. Generated
' from the live grammar, so it is never out of date.
Public Function EnglishListPhrases() As String
    VLA_Provenance.VlaClosedToCells "EnglishListPhrases"
    EnsureInit
    Dim r As String
    r = "built into the language (every vocabulary shares these):" & vbCrLf
    Dim shapes As Variant, si As Long
    shapes = PhraseBuiltinShapes()
    For si = LBound(shapes) To UBound(shapes)
        r = r & "    " & shapes(si) & vbCrLf
    Next
    r = r & vbCrLf
    Dim firstWords As New Collection
    Dim items As Collection
    Dim i As Long
    Dim f As String
    ' Collect distinct first words in registration order.
    For i = 1 To mPatItems.Count
        Set items = mPatItems.Item(i)
        f = items.Item(1)
        On Error Resume Next
        firstWords.Add f, f
        On Error GoTo 0
    Next
    ' Emit each group.
    Dim fw As Variant
    Dim exv As Variant
    Dim exf As Boolean
    For Each fw In firstWords
        r = r & CStr(fw) & ":" & vbCrLf
        For i = 1 To mPatItems.Count
            Set items = mPatItems.Item(i)
            If items.Item(1) = CStr(fw) Then
                r = r & "    " & mPatTexts.Item(i) & vbCrLf
                exf = False
                exv = CollGet(mRuleExamples, "r" & i, exf)
                If exf Then r = r & "        e.g. " & CStr(exv) & vbCrLf
            End If
        Next
    Next
    r = r & "values (usable anywhere a value goes):" & vbCrLf & EnglishListFunctionWords()
    EnglishListPhrases = r
End Function

' LE.1 (thin slice): the same walk EnglishListPhrases performs, over
' the same live grammar state, handed back as parallel rows - category,
' template, and worked example (from a rule's own passing test:
' sentence, "" when none) - instead of one preformatted text blob, so a
' caller can render a real table (VLA_IDE.bas's "What can I say?"
' button) instead of re-parsing text back apart. Deliberately its own pass rather than a refactor of
' EnglishListPhrases into a shared row-then-format helper: that walk is
' small, stable, and self-test-pinned (VLA_Tests.bas's "listing covers
' structural forms" fragment check) - duplicating it here is lower-risk
' than restructuring a working, pinned function.
' LE.11: no header rows, as there were (the built-ins, each first word,
' "values"). Each row carries its category instead, beside its
' template: the word a sentence starts with - a built-in shape's too
' (PhraseShapeCategory: if, repeat, to), so filtering on count shows the
' built-in Count loop beside any phrasebook rule that starts with count -
' and "value" for every function word and phrase, which fit anywhere a
' value goes. The rows keep their order: built-in shapes, then each first
' word's rules as they were registered, then the values.
Public Sub EnglishPhraseRows(ByRef outCategories As Collection, ByRef outTemplates As Collection, _
                              ByRef outExamples As Collection)
    EnsureInit
    Set outCategories = New Collection
    Set outTemplates = New Collection
    Set outExamples = New Collection

    Dim shapes As Variant, si As Long
    shapes = PhraseBuiltinShapes()
    For si = LBound(shapes) To UBound(shapes)
        AddPhraseRow outCategories, outTemplates, outExamples, _
                     PhraseShapeCategory(CStr(shapes(si))), CStr(shapes(si)), ""
    Next

    Dim firstWords As New Collection
    Dim items As Collection
    Dim i As Long
    Dim f As String
    For i = 1 To mPatItems.Count
        Set items = mPatItems.Item(i)
        f = items.Item(1)
        On Error Resume Next
        firstWords.Add f, f
        On Error GoTo 0
    Next

    Dim fw As Variant
    Dim exv As Variant
    Dim exf As Boolean
    Dim fwCategory As String
    For Each fw In firstWords
        fwCategory = PhraseRuleCategory(CStr(fw))
        For i = 1 To mPatItems.Count
            Set items = mPatItems.Item(i)
            If items.Item(1) = CStr(fw) Then
                exf = False
                exv = CollGet(mRuleExamples, "r" & i, exf)
                AddPhraseRow outCategories, outTemplates, outExamples, _
                             fwCategory, CStr(mPatTexts.Item(i)), IIf(exf, CStr(exv), "")
            End If
        Next
    Next

    Dim fnLines() As String
    fnLines = Split(EnglishListFunctionWords(), vbCrLf)
    Dim vi As Long
    For vi = LBound(fnLines) To UBound(fnLines)
        If Len(Trim$(fnLines(vi))) > 0 Then _
            AddPhraseRow outCategories, outTemplates, outExamples, "value", Trim$(fnLines(vi)), ""
    Next
End Sub

Private Sub AddPhraseRow(categories As Collection, templates As Collection, examples As Collection, _
                          ByVal category As String, ByVal tmpl As String, ByVal example As String)
    categories.Add category
    templates.Add tmpl
    examples.Add example
End Sub

' LE.11: a built-in shape's category - the word it starts with, as a
' phrasebook sentence's is, without the punctuation after it ("Try: ..."
' is try, "Stop the loop." is stop), folded as a rule's words are.
Private Function PhraseShapeCategory(ByVal shape As String) As String
    Dim w As String, sp As Long
    w = Trim$(shape)
    sp = InStr(w, " ")
    If sp > 0 Then w = Left$(w, sp - 1)
    Do While Len(w) > 0
        If InStr(".,:;", Right$(w, 1)) = 0 Then Exit Do
        w = Left$(w, Len(w) - 1)
    Loop
    PhraseShapeCategory = VLA_Identity.Fold(w)
End Function

' LE.11: a phrasebook rule's category - its first word, or, for a rule
' that opens with a choice of words ({d:protect|unprotect}), the choice
' as its template reads it, protect|unprotect.
Private Function PhraseRuleCategory(ByVal firstItem As String) As String
    Dim sn As String, ct As String
    If IsSlotTok(firstItem, sn, ct) Then
        PhraseRuleCategory = ct
    Else
        PhraseRuleCategory = firstItem
    End If
End Function

' =====================================================================
'  Translation-time call checking. Named-argument mismatches and
'  missing required parameters are VBA COMPILE errors - they happen
'  before any code runs, so the runtime step handler can never catch
'  them. The English layer sees definitions and calls together, so it
'  refuses the translation instead, with the sentence quoted back.
' =====================================================================

Private Sub RecordCall(ByVal name As String, args As Collection, ByVal sentence As String, ByVal lineNo As Long)
    If mCallNames Is Nothing Then Exit Sub   ' e.g. vocab tests outside a translation
    mCallNames.Add VLA_Identity.Fold(name)
    mCallArgs.Add args
    mCallTexts.Add sentence
    mCallLines.Add lineNo
End Sub

Private Function FindAction(ByVal name As String) As Long
    Dim i As Long
    For i = 1 To mActNames.Count
        If mActNames.Item(i) = name Then
            FindAction = i
            Exit Function
        End If
    Next
End Function

Private Function InNameList(col As Collection, ByVal name As String) As Boolean
    Dim e As Variant
    For Each e In col
        If CStr(e) = name Then
            InNameList = True
            Exit Function
        End If
    Next
End Function

Private Function JoinNames(col As Collection) As String
    Dim e As Variant, r As String
    For Each e In col
        If Len(r) > 0 Then r = r & ", "
        r = r & e
    Next
    If Len(r) = 0 Then r = "(none)"
    JoinNames = r
End Function

Private Sub ValidateActionCalls()
    Dim i As Long, j As Long, idx As Long
    Dim params As Collection, reqs As Collection, args As Collection
    Dim a As Variant
    For i = 1 To mCallNames.Count
        idx = FindAction(CStr(mCallNames.Item(i)))
        If idx = 0 Then
            ' Not defined in this file: might live in another module,
            ' so warn rather than refuse.
            mLintWarnings.Add "'" & mCallTexts.Item(i) & "' calls '" & mCallNames.Item(i) & _
                "', which is not defined in this file - if it is not defined elsewhere, running will fail"
        Else
            Set params = mActParams.Item(idx)
            Set reqs = mActReq.Item(idx)
            Set args = mCallArgs.Item(i)
            For Each a In args
                If Not InNameList(params, CStr(a)) Then
                    mErrLine = CLng(mCallLines.Item(i))
                    VLA_Messages.RaiseMsg "english-call-unknown-param", "call", mCallTexts.Item(i), "action", mCallNames.Item(i), "param", a, "list", JoinNames(params), "loc", LineSuf(mErrLine)
                End If
            Next
            For j = 1 To params.Count
                If reqs.Item(j) = "1" Then
                    If Not InNameList(args, CStr(params.Item(j))) Then
                        mErrLine = CLng(mCallLines.Item(i))
                        VLA_Messages.RaiseMsg "english-call-missing-param", "call", mCallTexts.Item(i), "action", mCallNames.Item(i), "param", params.Item(j), "loc", LineSuf(mErrLine)
                    End If
                End If
            Next
        End If
    Next
End Sub

' =====================================================================
'  The safe front door for buttons: reset, load vocabularies, read,
'  translate, compile, run - with every failure presented as a plain
'  message box (which has no Debug button, so no path into the VBE).
'  Wire worksheet buttons to a one-line sub calling this.
' =====================================================================
Public Sub EnglishRunProgram(ByVal programPath As String, _
                             ByVal moduleName As String, _
                             ParamArray vocabPaths() As Variant)
    On Error GoTo failed
    EnglishResetGrammar
    Dim i As Long
    For i = LBound(vocabPaths) To UBound(vocabPaths)
        EnglishLoadVocabulary CStr(vocabPaths(i))
    Next
    ' Lint warnings go to the Immediate window: visible to a developer,
    ' invisible to a button user.
    Debug.Print EnglishLintReport()

    If Len(Dir$(programPath)) = 0 Then
        VLA_Messages.RaiseMsg "english-program-file-not-found", "path", programPath
    End If
    EnglishCompileToModule VocabReadFile(programPath), moduleName
    Application.Run "'" & ActiveWorkbook.Name & "'!" & moduleName & ".main"
    Exit Sub

failed:
    ' S3: through the message seam (VLA_Runtime ships inside the
    ' add-in, so the call resolves in every world this Sub runs in).
    VlaShowError Err.Description
End Sub

' =====================================================================
'  Translate to VLA / Translate to VBA - the same auditability
'  G-EXPANDER gave vocabulary files, for FILE-BASED PROGRAMS. Today the
'  only way to see what a program actually compiles to is
'  EnglishRunProgram itself - which compiles AND RUNS, leaving no
'  readable trace behind. These two are EnglishRunProgram's own
'  sibling, same shape, minus the compile-and-run tail: reset, load
'  vocab, translate, WRITE - never execute. Targets English-prose
'  program files (instructions.txt-shaped) - not scripts/alonzo.vla,
'  which is a raw-VLA (include ...) library with no main, not a
'  standalone runnable program.
'  Named "Translate", not "Export" (owner correction, renamed from
'  EnglishExportVla/EnglishExportVba): this pipeline never touches
'  workbook content at all - a picked SOURCE file becomes an OUTPUT
'  file, purely external. "Export" implies something moving OUT of the
'  workbook (which EnglishExpandedVocabularyText's own export genuinely
'  does - it exports the currently-loaded LIVE grammar state); this is
'  a pure file-to-file transformation, the same shape as translating a
'  document from one language to another.
' =====================================================================

' <folder>\<base><ext> - instructions.txt -> instructions.vla, no infix
' (GoldenPathFor's own "_golden" infix is that function's own concern,
' not this one's - a translation is the primary artifact, not a
' golden). Public: also the SUGGESTED filename for VLA_IDE.bas's own
' Save-As dialog (TranslateViaRibbon) - a genuine cross-module caller
' now, not just this module's own default-path computation.
Public Function TranslatedPathFor(ByVal programPath As String, ByVal ext As String) As String
    VLA_Provenance.VlaClosedToCells "TranslatedPathFor"
    Dim sep As String
    sep = Application.PathSeparator
    Dim i As Long
    i = InStrRev(programPath, sep)
    Dim folder As String, base As String
    folder = Left$(programPath, i)
    base = Mid$(programPath, i + 1)
    Dim d As Long
    d = InStrRev(base, ".")
    If d > 0 Then base = Left$(base, d - 1)
    TranslatedPathFor = folder & base & ext
End Function

' Translate to VLA's and Translate to VBA's writer.
' TER-6: the two outputs want different encodings, so the caller says
' which. A .vla translation is UTF-8 (utf8:=True): every reader of .vla
' text here - VlaReadFile, the loader, Lint VLA - decodes UTF-8, and this
' writer's ANSI Print # is the shape that turned a pound sign into the
' lone byte A3 (U.20's incident). A .vba translation stays ANSI on
' purpose: it is VBA source, and VBA's own tools - the editor's File >
' Import, a VBA project itself - hold source in the system code page, so
' UTF-8 would turn an e-acute in a string literal into two wrong
' characters there. Both keep the one trailing line break Print # adds,
' so ASCII output is byte-identical either way.
Private Sub WriteTextFileVla(ByVal filePath As String, ByVal content As String, _
                             Optional ByVal utf8 As Boolean = False)
    If utf8 Then
        Dim b() As Byte, n As Long
        n = VLA_Loader.VlaUtf8Encode(content & vbCrLf, b)
        VLA_Loader.VlaWriteFileBytes filePath, b, n
        Exit Sub
    End If
    If Len(Dir$(filePath)) > 0 Then Kill filePath
    Dim f As Integer
    f = FreeFile
    Open filePath For Output As #f
    Print #f, content
    Close #f
End Sub

' Both return True on success - a workbook's own button, wired the same
' way EnglishRunProgram's own callers are, can ignore the return value
' entirely (self-contained: shows its own message box on failure,
' matching EnglishRunProgram's "safe front door" contract exactly). The
' return value exists for a caller that ALSO wants its own success
' confirmation (VLA_IDE.bas's TranslateViaRibbon) - without it, that
' caller could not tell an internally-swallowed failure (which already
' showed its own error box) from a real success, and would show a
' bogus "Translated" confirmation on top of the error.
' outPathOverride (owner-reported gap): pass "" for a workbook's own
' button - gets the auto-derived <base>.vla/.vba sibling, same as
' always. TranslateViaRibbon passes an explicit path here - the one a
' human just chose via its own Save-As dialog - because the ORIGINAL
' ribbon flow only ever showed an OPEN dialog (to pick the SOURCE) and
' then silently auto-wrote the output with no dialog at all; typing a
' not-yet-existing name into that Open dialog hit Windows' own native
' "file not found" refusal - an Open dialog enforces existence, a Save
' dialog does not. Required, not Optional: VBA does not allow Optional
' parameters before a ParamArray at all (confirmed live - a compile
' error, not a style choice) - ParamArray must stay last, so the
' override sits between programPath and vocabPaths, not appended
' after, and every caller must pass it explicitly.
Public Function EnglishTranslateToVla(ByVal programPath As String, ByVal outPathOverride As String, _
                                  ParamArray vocabPaths() As Variant) As Boolean
    VLA_Provenance.VlaClosedToCells "EnglishTranslateToVla"
    On Error GoTo failed
    EnglishResetGrammar
    Dim i As Long
    For i = LBound(vocabPaths) To UBound(vocabPaths)
        EnglishLoadVocabulary CStr(vocabPaths(i))
    Next
    Debug.Print EnglishLintReport()

    If Len(Dir$(programPath)) = 0 Then
        VLA_Messages.RaiseMsg "english-program-file-not-found", "path", programPath
    End If
    Dim outPath As String
    outPath = outPathOverride
    If Len(outPath) = 0 Then outPath = TranslatedPathFor(programPath, ".vla")
    If StrComp(outPath, programPath, vbTextCompare) = 0 Then
        VLA_Messages.RaiseMsg "english-translate-vla-overwrite", "path", programPath
    End If

    Dim vla As String
    vla = EnglishToVla(VocabReadFile(programPath))
    ' TER-5: stamp the translation as generated, so Lint VLA refuses it
    ' by name (VLA_Lint.VlaLintIsGenerated) rather than reformatting a
    ' file the next translation overwrites. No date and no folder in the
    ' stamp: translating one program twice must stay byte-identical.
    Dim srcName As String
    srcName = Mid$(programPath, InStrRev(programPath, Application.PathSeparator) + 1)
    WriteTextFileVla outPath, VLA_Lint.VlaLintFormat( _
        "; GENERATED by Translate to VLA from " & srcName & _
        " - do not hand-edit; translate the program again if it changes." & vbCrLf & vla), utf8:=True
    EnglishTranslateToVla = True
    Exit Function

failed:
    VlaShowError Err.Description
End Function

' outPathOverride: same contract as EnglishTranslateToVla's own (above) -
' required, not Optional, for the identical reason (VBA disallows
' Optional before a ParamArray).
Public Function EnglishTranslateToVba(ByVal programPath As String, ByVal outPathOverride As String, _
                                  ParamArray vocabPaths() As Variant) As Boolean
    VLA_Provenance.VlaClosedToCells "EnglishTranslateToVba"
    On Error GoTo failed
    EnglishResetGrammar
    Dim i As Long
    For i = LBound(vocabPaths) To UBound(vocabPaths)
        EnglishLoadVocabulary CStr(vocabPaths(i))
    Next
    Debug.Print EnglishLintReport()

    If Len(Dir$(programPath)) = 0 Then
        VLA_Messages.RaiseMsg "english-program-file-not-found", "path", programPath
    End If
    Dim outPath As String
    outPath = outPathOverride
    If Len(outPath) = 0 Then outPath = TranslatedPathFor(programPath, ".vba")
    If StrComp(outPath, programPath, vbTextCompare) = 0 Then
        VLA_Messages.RaiseMsg "english-translate-vba-overwrite", "path", programPath
    End If

    ' No lint pass - VLA_Lint understands .vla S-expression text only,
    ' not generated VBA; VlaTranspile's own output is already
    ' deterministic (TestGoldens's own pin).
    Dim code As String
    code = EnglishToVba(VocabReadFile(programPath))
    WriteTextFileVla outPath, code
    EnglishTranslateToVba = True
    Exit Function

failed:
    VlaShowError Err.Description
End Function

' =====================================================================
'  "Define <name> as <fixed value>." - program-wide named constants.
'  Emits a module-level Const, so the name exists before any code
'  runs, is visible in every action, and cannot be assigned.
'  Values must be fixed: quoted text, a number, or an earlier alias.
' =====================================================================
Private Sub ParseDefine(toks() As String, ByRef pos As Long)
    pos = pos + 1                              ' past "define"
    Dim name As String
    name = ExpectWord(toks, pos, "a name after 'Define'")
    CheckName name
    ExpectWordIs toks, pos, "as"
    Dim t As String, val As String
    t = TokAt(toks, pos)
    If IsStrTok(t) Then
        val = VlaStringLit(Mid$(t, 2))
        pos = pos + 1
    ElseIf IsNumTok(t) Then
        val = t
        pos = pos + 1
    ElseIf Len(WordAt(toks, pos)) > 0 And CollHasKey(mAliasNames, t) Then
        val = t                                ' an earlier alias
        pos = pos + 1
    Else
        VLA_Messages.RaiseMsg "english-define-needs-fixed-value", "context", SentenceContext(toks, pos)
    End If
    ExpectTok toks, pos, ".", "'.' at the end of the sentence"
    AddKeyed mAliasNames, name
    mAliasDefs = mAliasDefs & "(const " & name & " " & val & ")" & vbCrLf
End Sub

' V5.3: the runtime helper zoo (VlaColor, VlaCount, VlaItem, the
' VlaDict family, VlaFindRow, VlaSendMail, VlaEnsureSheet) moved to
' module VLA_Runtime - a generated program calls them from the
' user's workbook, where an add-in Private cannot reach, so they
' must ship as their own injectable module. See VLA_Runtime.bas.

' =====================================================================
'  Function-word registry: the extension API for expressions, the way
'  EnglishAddPhrase is for sentences. One line per value-word:
'      EnglishAddFunctionWord "largest", "application.worksheetfunction.max"
'      EnglishAddFunctionWord "today", "date", True
'  or in a vocab file:
'      function: largest of => application.worksheetfunction.max
'      function: today => date
' =====================================================================

Public Sub EnglishAddFunctionWord(ByVal word As String, ByVal target As String, _
                                  Optional ByVal nullary As Boolean = False)
    EnsureInit
    If nullary Then
        AddFnEntry mFnNullary, word, target
        mFnDisplay.Add VLA_Identity.Fold(word)
    Else
        AddFnEntry mFnOf, word, target
        mFnDisplay.Add VLA_Identity.Fold(word) & " of ..."
        ' LX.14 (call 2): a vocabulary's own "<word> of", which a program's
        ' own definition may mask. Its value is the vocabulary's name, for
        ' Check's note.
        Dim src As String
        src = mLoadSource
        If Len(src) = 0 Then src = "(added directly)"
        On Error Resume Next
        mVocabOfWords.Remove VLA_Identity.Fold(word)
        On Error GoTo 0
        mVocabOfWords.Add src, VLA_Identity.Fold(word)
    End If
End Sub

' LX.14 (call 2): whether a program's own definition may take this word -
' a vocabulary's "<word> of", never one the engine itself seeds.
Private Function IsMaskableFnWord(ByVal word As String) As Boolean
    If mVocabOfWords Is Nothing Then Exit Function
    IsMaskableFnWord = CollHasKey(mVocabOfWords, VLA_Identity.Fold(word))
End Function

' LX.14 (call 2): a program's own action takes a vocabulary's word. The
' vocabulary's target is kept, so RestoreMaskedWords can give it back at
' the next translation, and - when the action is "To <word> of <param>:",
' the one form that takes "<word> of" over - Check is told, on the
' definition's own line. A value word ("To get <word>:") masks nothing,
' since "<word> of" is read before a value word, but the clean-up takes a
' program's word out of both tables, so its vocabulary word is kept too.
Private Sub MaskVocabOfWord(ByVal word As String, ByVal withNote As Boolean)
    If Not IsMaskableFnWord(word) Then Exit Sub
    If Not IsFnWord(mFnOf, VLA_Identity.Fold(word)) Then Exit Sub
    Dim f As Boolean, src As Variant, srcName As String, cut As Long
    src = CollGet(mVocabOfWords, VLA_Identity.Fold(word), f)
    mMaskWords.Add VLA_Identity.Fold(word)
    mMaskTargets.Add FnTarget(mFnOf, VLA_Identity.Fold(word))
    If withNote Then
        ' The phrasebook by its file's name - a load from disk names it by
        ' its whole path.
        srcName = CStr(src)
        cut = InStrRev(srcName, "\")
        If InStrRev(srcName, "/") > cut Then cut = InStrRev(srcName, "/")
        If cut > 0 Then srcName = Mid$(srcName, cut + 1)
        mMaskNotes.Add CStr(mCurLine) & "|" & "OK. In this program, '" & VLA_Identity.Fold(word) & _
                       " of ...' means its own " & VLA_Identity.Fold(word) & ", not the phrasebook's (" & srcName & ")."
    End If
End Sub

' LX.14 (call 2): give back every vocabulary word the last translation's
' program masked, after its own words have been taken out - the overlay
' lasts one translation. A grammar reset clears it instead
' (RegisterBuiltinFuncWords), since the reload brings every word back.
Private Sub RestoreMaskedWords()
    If Not mMaskWords Is Nothing Then
        Dim i As Long
        For i = 1 To mMaskWords.Count
            AddFnEntry mFnOf, CStr(mMaskWords.Item(i)), CStr(mMaskTargets.Item(i))
        Next
    End If
    Set mMaskWords = New Collection
    Set mMaskTargets = New Collection
    Set mMaskNotes = New Collection
End Sub

' LX.14 (call 2): the notes the last translation left for Check, each
' "line|words" - a vocabulary word the program's own definition masks. The
' IDE writes each beside OK on its line; nothing is refused.
Public Function EnglishLastNotes() As Collection
    VLA_Provenance.VlaClosedToCells "EnglishLastNotes"
    If mMaskNotes Is Nothing Then Set mMaskNotes = New Collection
    Set EnglishLastNotes = mMaskNotes
End Function

' =====================================================================
'  LX.14: function phrases. A (<lang>-function "<pattern>" <target>)
'  directive declares a function word or a phrase:
'    - one word and no hole: a value word ("today"), the shipped shape;
'    - a word and "of", then a value, called by name: a one-word head
'      ("sum of"), read by the machinery the shipped words use, and the
'      one a program's own definition may mask (call 2);
'    - anything else: a phrase - fixed words, then one hole, then at most
'      one closing clause of fixed words and one alternation (SD-16's
'      precision amendment of 2026-09-30). The hole is {name:value}, the
'      engine's innermost value, as a function word takes it, or a
'      reference, one token as a rule's reference slot reads it:
'      {name:range}, {name:column} or {name:cell}.
'  A pattern of two or more words with no hole takes a value after them,
'  so "sum of" reads as it always has and "suma de" is a phrase with its
'  own connector. The target is a bare atom, called with the value, or a
'  form: a template in which the hole's name and the alternation's are
'  spliced as a rule's are. A phrase is matched where a value is read,
'  longest first and ahead of any one-word reading (TryFunctionPhrase);
'  once its words before the hole have matched, it completes or is
'  refused, saying what it expected. Each phrase is audited as it
'  registers: its shape; no word after its first that the value or
'  condition grammar reads right after a value, so no value that reads
'  today reads differently; no two phrases with the same words before the
'  hole; no word a keyword alias rewrites.
' =====================================================================

' LX.14: a -function directive, checked and handed on - its pattern, and
' its target as a name or as a form's text.
Private Sub RegisterFunctionDirective(flc As Collection, ByVal context As String)
    If flc.Count <> 3 Then
        VLA_Messages.RaiseMsg "english-function-arity", "loc", context, "example", "(english-function ""sum of"" sum-of)"
    End If
    If IsObject(flc.Item(2)) Then
        VLA_Messages.RaiseMsg "english-function-arity", "loc", context, "example", "(english-function ""sum of"" sum-of)"
    End If
    If IsObject(flc.Item(3)) Then
        RegisterFunctionWord StripQuoteSigil(CStr(flc.Item(2))), VLA.VlaWriteForm(flc.Item(3)), True, context
    Else
        RegisterFunctionWord StripQuoteSigil(CStr(flc.Item(2))), CStr(flc.Item(3)), False, context
    End If
End Sub

Private Sub RegisterFunctionWord(ByVal lhs As String, ByVal target As String, ByVal targetIsForm As Boolean, _
                                 ByVal context As String)
    EnsureInit
    Dim raw() As String, items As Collection, i As Long, w As String
    Set items = New Collection
    raw = Split(Trim$(lhs), " ")
    For i = LBound(raw) To UBound(raw)
        w = VLA_Identity.Fold(Trim$(raw(i)))
        If Len(w) > 0 Then
            If Not IsNoiseWord(w) Then items.Add NumberWord(w)
        End If
    Next
    If items.Count = 0 Then RefusePhraseShape context, lhs, "has no words"

    ' The hole, and the one alternation after it.
    Dim holeAt As Long, altAt As Long, sn As String, ct As String, hasDef As Boolean, defV As String
    For i = 1 To items.Count
        w = CStr(items.Item(i))
        If IsSlotTok(w, sn, ct, hasDef, defV) Then
            If hasDef Then RefusePhraseShape context, lhs, "gives a slot a default, and a phrase's value is always said"
            If IsAltCat(ct) Then
                If holeAt = 0 Then RefusePhraseShape context, lhs, "has a choice of words before its value"
                If altAt > 0 Then RefusePhraseShape context, lhs, "has a second choice of words"
                altAt = i
            Else
                If holeAt > 0 Then RefusePhraseShape context, lhs, "takes a second value, which makes it a sentence rule, not a phrase"
                Select Case ct
                    Case "value", "range", "column", "cell"
                    Case Else
                        RefusePhraseShape context, lhs, "takes a '" & ct & "', where a phrase takes a value, a range, a column or a cell"
                End Select
                holeAt = i
            End If
        ElseIf Left$(w, 1) = "[" Or InStr(w, "|") > 0 Or InStr(w, "/") > 0 Then
            RefusePhraseShape context, lhs, "has an optional word or a choice of words outside {braces}, where a phrase's words are fixed"
        End If
    Next

    ' No hole: one word is a value word; two or more take a value after them.
    If holeAt = 0 Then
        If items.Count = 1 Then
            If targetIsForm Then RefusePhraseShape context, lhs, "is a value word, whose target is one name"
            EnglishAddFunctionWord CStr(items.Item(1)), target, True
            Exit Sub
        End If
        items.Add "{x:value}"
        holeAt = items.Count
    End If
    If holeAt = 1 Then RefusePhraseShape context, lhs, "begins with its value, where a phrase begins with a word"
    Dim holeName As String, holeCat As String
    IsSlotTok CStr(items.Item(holeAt)), holeName, holeCat

    ' A word and "of", then a value, called by name: a one-word head.
    If holeAt = 3 And items.Count = 3 And CStr(items.Item(2)) = "of" And holeCat = "value" And Not targetIsForm Then
        RefuseSamePhraseWords CStr(items.Item(1)) & " of", context, lhs
        EnglishAddFunctionWord CStr(items.Item(1)), target, False
        Exit Sub
    End If

    ' A phrase: its words before the hole, then its closing clause.
    Dim words As Collection, clause As Collection, joined As String
    Set words = New Collection
    Set clause = New Collection
    For i = 1 To holeAt - 1
        w = CStr(items.Item(i))
        AuditPhraseWord w, (i > 1), context, lhs
        words.Add w
        If Len(joined) > 0 Then joined = joined & " "
        joined = joined & w
    Next
    Dim altName As String, altCat As String, br() As String, bi As Long
    For i = holeAt + 1 To items.Count
        w = CStr(items.Item(i))
        If i = altAt Then
            IsSlotTok w, altName, altCat
            br = Split(altCat, "|")
            For bi = LBound(br) To UBound(br)
                AuditPhraseWord StemOf(VLA_Identity.Fold(br(bi))), True, context, lhs
            Next
        Else
            AuditPhraseWord w, True, context, lhs
        End If
        clause.Add w
    Next
    RefuseSamePhraseWords joined, context, lhs
    If words.Count = 2 Then
        If CStr(words.Item(2)) = "of" And IsFnWord(mFnOf, CStr(words.Item(1))) Then
            VLA_Messages.RaiseMsg "english-function-phrase-duplicate", "loc", context, "pattern", lhs, "other", CStr(words.Item(1)) & " of ..."
        End If
    End If

    ' Its template: one form, using the value and the word chosen.
    Dim template As String
    If targetIsForm Then
        template = target
    Else
        template = "(" & target & " {" & holeName & "})"
    End If
    If InStr(template, "{" & holeName & "}") = 0 Then
        RefusePhraseTemplate context, lhs, "never uses {" & holeName & "}, so the value would be lost"
    End If
    If altAt > 0 Then
        If InStr(template, "{" & altName & "}") = 0 Then
            RefusePhraseTemplate context, lhs, "never uses {" & altName & "}, so the word chosen would be lost"
        End If
    End If
    Dim forms As Collection
    Set forms = TemplateForms(template)
    If forms.Count <> 1 Then RefusePhraseTemplate context, lhs, "is " & forms.Count & " forms, where a value is one"

    ' Its shape, as "What can I say?" and its refusal show it.
    Dim shape As String
    shape = joined & " " & PhraseHoleShape(holeCat)
    Dim cv As Variant
    For Each cv In clause
        If IsSlotTok(CStr(cv), sn, ct) Then
            shape = shape & " " & ct
        Else
            shape = shape & " " & CStr(cv)
        End If
    Next

    mPhraseWords.Add words
    mPhraseHole.Add holeName
    mPhraseCat.Add holeCat
    mPhraseClause.Add clause
    mPhraseForms.Add forms
    mPhraseShapes.Add shape
    AddPhraseToBucket mPhraseWords.Count
    mFnDisplay.Add shape
End Sub

' LX.14: a branch's stem - "center/ed" is "center" - for the audit.
Private Function StemOf(ByVal spec As String) As String
    Dim sp As Long
    sp = InStr(spec, "/")
    If sp > 0 Then StemOf = Left$(spec, sp - 1) Else StemOf = spec
End Function

' LX.14: what a phrase's hole shows in its shape.
Private Function PhraseHoleShape(ByVal cat As String) As String
    If cat = "value" Then PhraseHoleShape = "..." Else PhraseHoleShape = "<" & cat & ">"
End Function

' LX.14: the words the value and condition grammars read right after a
' value - ParseExpr, ParseSum and ParseProd's operators, the % postfix
' ParsePrim reads, ParseCondSimple's comparators and ParseCond's
' connectives, a lookup's keyed read and a value action's call. A phrase
' may use none after its first word: "standard plus 5" reads today, and a
' phrase "standard plus ..." would change what it means (SD-4). "of" is
' the connector every shipped function word uses, and stays allowed.
Private Function IsAfterValueWord(ByVal w As String) As Boolean
    If VLA_English.IsExprOpWord(w) Then
        IsAfterValueWord = True
        Exit Function
    End If
    Select Case w
        Case "%", "percent", "is", "does", "contains", "starts", "ends", "equals", "and", "or", "for", "using"
            IsAfterValueWord = True
    End Select
End Function

' LX.14: one word of a phrase, audited as it registers.
Private Sub AuditPhraseWord(ByVal w As String, ByVal afterFirst As Boolean, ByVal context As String, ByVal lhs As String)
    If afterFirst And IsAfterValueWord(w) Then
        VLA_Messages.RaiseMsg "english-function-phrase-after-value-word", "loc", context, "pattern", lhs, "word", w
    End If
    If CollHasKey(VLA_English.mKeywordAlias, w) Then
        VLA_Messages.RaiseMsg "english-function-phrase-alias-word", "loc", context, "pattern", lhs, "word", w
    End If
End Sub

' LX.14: no two phrases with the same words before the hole - a value
' would have two readings.
Private Sub RefuseSamePhraseWords(ByVal joined As String, ByVal context As String, ByVal lhs As String)
    Dim idx As Long, other As String, wv As Variant
    For idx = 1 To mPhraseWords.Count
        other = ""
        For Each wv In mPhraseWords.Item(idx)
            If Len(other) > 0 Then other = other & " "
            other = other & CStr(wv)
        Next
        If other = joined Then
            VLA_Messages.RaiseMsg "english-function-phrase-duplicate", "loc", context, "pattern", lhs, "other", CStr(mPhraseShapes.Item(idx))
        End If
    Next
End Sub

' LX.14: a keyword alias rewrites its word in every sentence before any
' phrase is read, so a phrase that uses the word could never be said -
' refused whichever of the two a phrasebook declares first.
Private Sub RefusePhraseWordAlias(ByVal surface As String, ByVal context As String)
    If mPhraseWords Is Nothing Then Exit Sub
    Dim k As String, idx As Long, wv As Variant, sn As String, ct As String, br() As String, bi As Long
    k = VLA_Identity.Fold(surface)
    For idx = 1 To mPhraseWords.Count
        For Each wv In mPhraseWords.Item(idx)
            If CStr(wv) = k Then GoTo refuse
        Next
        For Each wv In mPhraseClause.Item(idx)
            If IsSlotTok(CStr(wv), sn, ct) Then
                br = Split(ct, "|")
                For bi = LBound(br) To UBound(br)
                    If StemOf(VLA_Identity.Fold(br(bi))) = k Then GoTo refuse
                Next
            ElseIf CStr(wv) = k Then
                GoTo refuse
            End If
        Next
    Next
    Exit Sub
refuse:
    VLA_Messages.RaiseMsg "english-function-phrase-alias-word", "loc", context, "pattern", CStr(mPhraseShapes.Item(idx)), "word", k
End Sub

Private Sub RefusePhraseShape(ByVal context As String, ByVal lhs As String, ByVal why As String)
    VLA_Messages.RaiseMsg "english-function-phrase-shape", "loc", context, "pattern", lhs, "why", why, _
        "holes", "{x:value}, or {r:range}, {c:column} or {c:cell} for a reference", "choice", "{k:sample|population}"
End Sub

Private Sub RefusePhraseTemplate(ByVal context As String, ByVal lhs As String, ByVal why As String)
    VLA_Messages.RaiseMsg "english-function-phrase-template", "loc", context, "pattern", lhs, "why", why
End Sub

' LX.14: a phrase joins its first word's bucket, longest first - more
' words before the hole go earlier, so "median of range" is tried before
' "median of", and a tie keeps registration order.
Private Sub AddPhraseToBucket(ByVal idx As Long)
    Dim first As String, bucket As Collection, n As Long, k As Long
    first = CStr(mPhraseWords.Item(idx).Item(1))
    Set bucket = PhraseBucketFor(first)
    If bucket Is Nothing Then
        Set bucket = New Collection
        mPhraseBuckets.Add bucket, "k:" & first
        mPhraseFirsts = mPhraseFirsts & first & " "
    End If
    n = mPhraseWords.Item(idx).Count
    For k = 1 To bucket.Count
        If mPhraseWords.Item(CLng(bucket.Item(k))).Count < n Then
            bucket.Add idx, , k
            Exit Sub
        End If
    Next
    bucket.Add idx
End Sub

Private Function PhraseBucketFor(ByVal word As String) As Collection
    If mPhraseBuckets Is Nothing Then Exit Function
    On Error Resume Next
    Set PhraseBucketFor = mPhraseBuckets.Item("k:" & word)
    On Error GoTo 0
End Function

' LX.14: a function phrase where a value is read - its first word at pos,
' then each word before its hole, longest phrase first. The first whose
' words all match owns the value: it completes, or CompleteFunctionPhrase
' refuses. None matching leaves pos alone and answers False.
' G-PARAPHRASE: the word "range" that ends a phrase's words before a
' range's hole may be left out where the range is said bare, so "sum of
' B2:B10" is "sum of range B2:B10". Only there: a function word with no
' such phrase reads no bare range, and anywhere else a bare range is no
' value, so that a rule whose slot takes a range goes on answering for it.
Private Function TryFunctionPhrase(toks() As String, ByRef pos As Long, ByRef outText As String) As Boolean
    ' The string test first: ParsePrimCore asks for every value read, and a
    ' keyed lookup that misses raises inside VBA, which costs far more.
    If InStr(mPhraseFirsts, " " & TokAt(toks, pos) & " ") = 0 Then Exit Function
    Dim bucket As Collection
    Set bucket = PhraseBucketFor(TokAt(toks, pos))
    If bucket Is Nothing Then Exit Function
    Dim bv As Variant, idx As Long, p As Long, wi As Long, allWords As Boolean
    For Each bv In bucket
        idx = CLng(bv)
        p = pos + 1
        allWords = True
        For wi = 2 To mPhraseWords.Item(idx).Count
            SkipArticles toks, p
            If TokAt(toks, p) <> CStr(mPhraseWords.Item(idx).Item(wi)) Then
                If wi = mPhraseWords.Item(idx).Count Then
                    If CStr(mPhraseWords.Item(idx).Item(wi)) = "range" Then
                        If CStr(mPhraseCat.Item(idx)) = "range" Then
                            If RangeSaidBare(toks, p) Then Exit For
                        End If
                    End If
                End If
                allWords = False
                Exit For
            End If
            p = p + 1
        Next
        If allWords Then
            outText = CompleteFunctionPhrase(idx, toks, pos, p)
            pos = p
            TryFunctionPhrase = True
            Exit Function
        End If
    Next
End Function

' LX.14: a phrase whose words have matched, from its hole on - the value
' or the reference, then the closing clause - substituted into its
' template. startPos is the phrase's first word, for a refusal.
Private Function CompleteFunctionPhrase(ByVal idx As Long, toks() As String, ByVal startPos As Long, _
                                        ByRef p As Long) As String
    Dim bn As Collection, bv As Collection
    Set bn = New Collection
    Set bv = New Collection
    Dim cat As String, v As String, ok2 As Boolean
    cat = CStr(mPhraseCat.Item(idx))
    If cat = "value" Then
        v = ParsePrim(toks, p, ok2)
        If Not ok2 Then RefusePhrase idx, toks, startPos, p, VLA_English.SlotDesc("value")
    Else
        If Not MatchRefToken(cat, toks, p, v) Then RefusePhrase idx, toks, startPos, p, VLA_English.SlotDesc(cat)
    End If
    bn.Add CStr(mPhraseHole.Item(idx))
    bv.Add v
    Dim it As Variant, sn As String, ct As String, alts() As String, ai As Long, hit As Boolean, stem As String
    For Each it In mPhraseClause.Item(idx)
        SkipArticles toks, p
        If IsSlotTok(CStr(it), sn, ct) Then
            alts = Split(ct, "|")
            hit = False
            For ai = LBound(alts) To UBound(alts)
                If SurfaceMatch(VLA_Identity.Fold(alts(ai)), TokAt(toks, p), stem) Then
                    hit = True
                    Exit For
                End If
            Next
            If Not hit Then RefusePhrase idx, toks, startPos, p, AltDesc(ct)
            bn.Add sn
            bv.Add stem
        ElseIf TokAt(toks, p) <> CStr(it) Then
            RefusePhrase idx, toks, startPos, p, "'" & CStr(it) & "'"
        End If
        p = p + 1
    Next
    CompleteFunctionPhrase = VLA.VlaWriteForm(FormSubstitute(mPhraseForms.Item(idx).Item(1), bn, bv))
End Function

' LX.14: a phrase that stopped partway, refused in the teaching frame from
' where its sentence began (or from the phrase, when that is unknown),
' naming the phrase's shape.
Private Sub RefusePhrase(ByVal idx As Long, toks() As String, ByVal startPos As Long, ByVal p As Long, _
                         ByVal expected As String)
    Dim found As String, st As Long
    found = TokAt(toks, p)
    If Len(found) = 0 Or found = "." Or found = PARA_TOK Then
        found = "the end of the sentence"
    Else
        found = "'" & RenderTok(found) & "'"
    End If
    st = startPos
    If mSentenceStart >= 1 And mSentenceStart <= startPos Then st = mSentenceStart
    VLA_Messages.RaiseMsg "english-phrase-incomplete", "understood", RenderTokens(toks, st, p - 1), _
        "expected", expected, "found", found, "phrase", CStr(mPhraseShapes.Item(idx)), "loc", LineTag(p)
End Sub

Private Sub RegisterBuiltinFuncWords()
    Set mFnOf = New Collection
    Set mFnNullary = New Collection
    Set mFnDisplay = New Collection
    ' LX.14 (call 2): a fresh table holds no program's words and no mask;
    ' the vocabularies loaded next declare their own words again.
    Set mVocabOfWords = New Collection
    Set mUserFnWords = New Collection
    Set mMaskWords = New Collection
    Set mMaskTargets = New Collection
    Set mMaskNotes = New Collection
    ' LX.14: and no phrase - every one is a vocabulary's.
    Set mPhraseWords = New Collection
    Set mPhraseHole = New Collection
    Set mPhraseCat = New Collection
    Set mPhraseClause = New Collection
    Set mPhraseForms = New Collection
    Set mPhraseShapes = New Collection
    Set mPhraseBuckets = New Collection
    mPhraseFirsts = " "
    AddFnEntry mFnOf, "length", "len"
    AddFnEntry mFnOf, "uppercase", "ucase"
    AddFnEntry mFnOf, "lowercase", "lcase"
    AddFnEntry mFnOf, "absolute", "abs"
    AddFnEntry mFnOf, "month", "month"
    AddFnEntry mFnOf, "year", "year"
    AddFnEntry mFnOf, "day", "day"
    AddFnEntry mFnOf, "hour", "hour"
    AddFnEntry mFnOf, "minute", "minute"
    ' count is core since B1 (lists live in the core language), backed
    ' by VlaCount so one word answers lists and ranges alike. Vocab
    ' files must NOT redefine it back to worksheetfunction.count, or
    ' loading them would silently break "count of" over lists.
    AddFnEntry mFnOf, "count", "vlacount"
    ' B7: element access over lists and ranges.
    AddFnEntry mFnOf, "first", "vlafirst"
    AddFnEntry mFnOf, "last", "vlalast"
    ' V3.1: reading a lookup entry inside "For each pair in <lookup>".
    ' Engine-seeded, not vocabulary: the pair walk is STRUCTURAL, and
    ' a structural feature must not emit calls whose reading depends
    ' on a vocab file being loaded. Safe as of-words: "value" only
    ' takes this reading when "of" follows ("value in cell B2" checks
    ' for "in", the Create kind is its own parser, with/using
    ' parameters named value are parameter-name-driven, and of-words
    ' are legal as plain names everywhere else - CheckName refuses
    ' only nullary words).
    AddFnEntry mFnOf, "key", "vlapairkey"
    AddFnEntry mFnOf, "value", "vlapairvalue"
    AddFnEntry mFnNullary, "today", "date"
    AddFnEntry mFnNullary, "now", "now"
    Dim w As Variant
    For Each w In Array("length of ...", "uppercase of ...", "lowercase of ...", _
                        "absolute of ...", "month of ...", "year of ...", "day of ...", _
                        "hour of ...", "minute of ...", "count of ...", _
                        "first of ...", "last of ...", "item <n> of <list>", _
                        "key of <pair>", "value of <pair>", "today", "now")
        mFnDisplay.Add CStr(w)
    Next
End Sub

Private Sub AddFnEntry(col As Collection, ByVal word As String, ByVal target As String)
    On Error Resume Next
    col.Remove VLA_Identity.Fold(word)               ' allow redefinition
    On Error GoTo 0
    col.Add target, VLA_Identity.Fold(word)
End Sub

Private Function IsFnWord(col As Collection, ByVal word As String) As Boolean
    If col Is Nothing Then Exit Function
    Dim f As Boolean, v As Variant
    v = CollGet(col, word, f)
    IsFnWord = f
End Function

Private Function FnTarget(col As Collection, ByVal word As String) As String
    Dim f As Boolean
    FnTarget = CStr(CollGet(col, word, f))
End Function

' The function words, for the "Known Sentences" listing.
Public Function EnglishListFunctionWords() As String
    VLA_Provenance.VlaClosedToCells "EnglishListFunctionWords"
    EnsureInit
    Dim r As String
    Dim w As Variant
    For Each w In mFnDisplay
        r = r & "    " & w & vbCrLf
    Next
    EnglishListFunctionWords = r
End Function


' =====================================================================
'  EnglishExplain - the "why did it do that?" tool. Prints the tokens,
'  then: the construct that claimed the sentence (a structural form,
'  a value call, an action call) or the matched phrase rule - plus
'  the inner rule when both apply (a one-line If body) - then the
'  VLA, the macro expansion when one fired (L1: VlaExpandText to
'  fixpoint - what the emitter sees), and the VBA. On failure, a
'  CLAIMED sentence shows who claimed
'  it and what it refused; a true no-match shows the failure with
'  first-word candidates. For developers and phrasebook authors.
'  Program-scoped words (To-actions, using-calls) are those of the
'  most recent translation - run Check Sentences first, then Explain.
' =====================================================================
' =====================================================================
'  G5: the rule scratchpad. One Immediate-window call auditions a
'  candidate rule against the FINISHED authoring surface -
'  alternations, surface forms, typed slots, overrides, carried
'  macros - without editing a file or reloading two hundred proofs:
'
'    EnglishTryRule "zap cell {r:cell}", "(debug-print {r})", "Zap cell B2."
'    EnglishTryRule "warm cell {r:cell}", "(debug-print 2)", "Warm cell B2.", True   ' audition an override
'
'  The candidate registers into the live grammar, the probe runs
'  through EnglishExplain (tokens, claim, matched rule with its
'  [from ...] provenance, VLA, macro panel), a VERDICT line says
'  whether the CANDIDATE fired or an earlier rule shadowed it (the
'  audition fact that matters most), any lint findings the candidate
'  drew are printed - and then everything is discarded: the five
'  rule collections are snapshot before and restored after, so
'  append and in-place override replacement restore uniformly, lint
'  warnings roll back, usage counters and declared-name state are
'  suspended and restored (a try is not usage), and the grammar is
'  byte-for-byte as before. A registration the load would refuse
'  (an unmarked duplicate, an unearned override, a bad shape) is
'  REPORTED as the audition finding it is, never a crash. In a
'  fresh workbook, call it through the add-in:
'    Application.Run "Frazaro.xlam!EnglishTryRule", "...", "...", "..."
'  Macros audition through VlaExpand/VlaTry, not here - this bench
'  is for sentences.
' =====================================================================
Public Sub EnglishTryRule(ByVal pattern As String, ByVal template As String, _
                          ByVal probe As String, Optional ByVal asOverride As Boolean = False)
    EnsureInit
    Debug.Print "=== EnglishTryRule"
    Debug.Print "  candidate: " & IIf(asOverride, "override: ", "") & pattern

    Dim sIt() As Variant, sTx() As Variant
    Dim sSg() As Variant, sSr() As Variant, sFo() As Variant
    SnapshotRules sIt, sTx, sSg, sSr, sFo
    Dim lintBefore As Long
    lintBefore = mLintWarnings.Count
    Dim savedD As Collection, savedA As Collection
    Set savedD = mDeclared
    Set savedA = mAssigned
    Set mDeclared = New Collection
    Set mAssigned = New Collection
    Dim savedSusp As Boolean
    savedSusp = mUsageSuspended
    mUsageSuspended = True
    Dim savedSource As String
    savedSource = mLoadSource
    mLoadSource = "(try)"

    On Error GoTo regFailed
    AddPhraseRule pattern, template, asOverride
    On Error GoTo 0

    Dim li As Long
    For li = lintBefore + 1 To mLintWarnings.Count
        Debug.Print "  lint: " & mLintWarnings.Item(li)
    Next

    Debug.Print "  probe: " & probe
    mLastRuleIdx = 0
    Dim probeErr As String
    On Error Resume Next
    EnglishExplain probe
    If Err.Number <> 0 Then probeErr = Err.Description
    On Error GoTo 0
    If Len(probeErr) > 0 Then Debug.Print "  probe refused: " & probeErr

    If mLastRuleIdx > 0 Then
        If mPatTexts.Item(mLastRuleIdx) = pattern Then
            Debug.Print "  verdict: the CANDIDATE matched the probe"
        Else
            Debug.Print "  verdict: an EARLIER rule matched - '" & mPatTexts.Item(mLastRuleIdx) & _
                        "' [from " & RuleSourceOf(mLastRuleIdx) & "] - the candidate never fired"
        End If
    Else
        Debug.Print "  verdict: no phrase rule fired (a structural form claimed it, or it refused - see above)"
    End If
    GoTo cleanup

regFailed:
    Debug.Print "  registration would refuse the load: " & Err.Description
    On Error GoTo 0

cleanup:
    RestoreRules sIt, sTx, sSg, sSr, sFo
    Do While mLintWarnings.Count > lintBefore
        mLintWarnings.Remove mLintWarnings.Count
    Loop
    Set mDeclared = savedD
    Set mAssigned = savedA
    mUsageSuspended = savedSusp
    mLoadSource = savedSource
    Debug.Print "  (discarded - the grammar is exactly as before)"
End Sub

' G5: full snapshot of the five parallel rule collections. Uniform
' restore whether the try appended or replaced in place. EnsureInit
' guarantees the prelude exists, so the count is never zero.
Private Sub SnapshotRules(ByRef it() As Variant, _
                          ByRef tx() As Variant, ByRef sg() As Variant, ByRef sr() As Variant, _
                          ByRef fo() As Variant)
    Dim n As Long
    n = mPatItems.Count
    ReDim it(1 To n)
    ReDim tx(1 To n)
    ReDim sg(1 To n)
    ReDim sr(1 To n)
    ReDim fo(1 To n)
    Dim i As Long
    For i = 1 To n
        Set it(i) = mPatItems.Item(i)
        tx(i) = mPatTexts.Item(i)
        sg(i) = mPatSigs.Item(i)
        sr(i) = mPatSources.Item(i)
        Set fo(i) = mPatForms.Item(i)
    Next
End Sub

Private Sub RestoreRules(ByRef it() As Variant, _
                         ByRef tx() As Variant, ByRef sg() As Variant, ByRef sr() As Variant, _
                         ByRef fo() As Variant)
    Set mPatItems = New Collection
    Set mPatTexts = New Collection
    Set mPatSigs = New Collection
    Set mPatSources = New Collection
    Set mPatForms = New Collection
    Dim i As Long
    For i = LBound(it) To UBound(it)
        mPatItems.Add it(i)
        mPatTexts.Add tx(i)
        mPatSigs.Add sg(i)
        mPatSources.Add sr(i)
        mPatForms.Add fo(i)
    Next
    mDspValid = False   ' V7: a try's audition indexed the candidate;
                        ' the restored store must never consult that
                        ' index (a stale entry can point past the end)
    RebuildSigOwner     ' G3 perf: same reasoning - the candidate's own
                        ' AddPhraseRule call already added ITS entries
                        ' into mSigOwner; re-derive from the restored
                        ' table rather than trying to patch them back
                        ' out (this is EnglishTryRule's own one-rule-
                        ' at-a-time dev bench, not a hot path - an
                        ' O(corpus size) rebuild here costs nothing
                        ' that matters)
End Sub

Public Sub EnglishExplain(ByVal sentence As String)
    EnsureInit
    Dim savedD As Collection, savedA As Collection
    Set savedD = mDeclared
    Set savedA = mAssigned
    Set mDeclared = New Collection
    Set mAssigned = New Collection

    Debug.Print "=== Explain: " & sentence
    Dim toks() As String
    Dim t As Variant
    Dim r As String
    On Error GoTo restore
    toks = CanonicalizeStructuralWords(EnTokenize(sentence))   ' LX5.1
    For Each t In toks
        If IsStrTok(CStr(t)) Then
            r = r & " [""" & Mid$(CStr(t), 2) & """]"
        Else
            r = r & " [" & t & "]"
        End If
    Next
    Debug.Print "  tokens:" & r

    Dim pos As Long
    Dim got As String
    Dim failMsg As String
    mLastRuleIdx = 0
    mClaim = ""
    pos = 1
    mTopSentence = True            ' AXM.2: the sentence explained stands as a program's row does
    On Error Resume Next
    got = ParseStmt(toks, pos, 0)
    If Err.Number <> 0 Then failMsg = Err.Description
    On Error GoTo restore

    If Len(failMsg) > 0 Then
        ' A4: two different failures wear different traces. When a
        ' construct CLAIMED the sentence (a structural case, a value
        ' call, an action call) and then stopped, the sentence was
        ' recognized - the useful trace is who claimed it and what it
        ' refused, and the first-word candidate list would be noise
        ' (structural words own no phrase rules, so it used to print
        ' an empty header here). Only a true no-match - nothing
        ' claimed, no rule consumed the whole sentence - gets the
        ' candidate listing.
        If Len(mClaim) > 0 Then
            Debug.Print "  claimed by: " & mClaim
            Debug.Print "  refused: " & failMsg
            If EnglishLastErrorLine() > 0 Then Debug.Print "  error line: " & EnglishLastErrorLine()
            GoTo restore
        End If
        Debug.Print "  NO MATCH: " & failMsg
        If EnglishLastErrorLine() > 0 Then Debug.Print "  error line: " & EnglishLastErrorLine()
        ' Candidates sharing the first word, with examples.
        Dim fw As String
        fw = WordAt(toks, 1)
        If Len(fw) > 0 Then
            Dim i As Long
            Dim items As Collection
            Dim exv As Variant
            Dim exf As Boolean
            Debug.Print "  rules starting with '" & fw & "':"
            For i = 1 To mPatItems.Count
                Set items = mPatItems.Item(i)
                If items.Item(1) = fw Then
                    Debug.Print "    " & mPatTexts.Item(i)
                    exf = False
                    exv = CollGet(mRuleExamples, "r" & i, exf)
                    If exf Then Debug.Print "        e.g. " & exv
                End If
            Next
        End If
    Else
        If pos <= UBound(toks) Then Debug.Print "  (note: sentence continued past the first statement)"
        ' A4: the headline is the OUTERMOST construct. A structural
        ' claim wins it; a phrase rule that fired inside (a one-line
        ' If body, say) is still shown, as the inner rule. A plain
        ' phrase sentence keeps its old line exactly.
        If Len(mClaim) > 0 Then
            Debug.Print "  matched: " & mClaim
            If mLastRuleIdx > 0 Then Debug.Print "  inner rule: " & mPatTexts.Item(mLastRuleIdx) & "   [from " & RuleSourceOf(mLastRuleIdx) & "]"
        ElseIf mLastRuleIdx > 0 Then
            Debug.Print "  matched rule: " & mPatTexts.Item(mLastRuleIdx) & "   [from " & RuleSourceOf(mLastRuleIdx) & "]"
        Else
            Debug.Print "  matched: a core sentence form"
        End If
        Debug.Print "  VLA: " & got
        ' L1: the macro panel. English emits macro calls in everyday
        ' sentences (add! for Increase, dotimes for Repeat), so when
        ' any macro fires in this sentence's VLA, print the fixpoint
        ' expansion - the middle layer becomes readable without
        ' inferring it back from the VBA below. Soft-failure doctrine:
        ' an expansion problem never kills the Explain - the panel is
        ' simply skipped and the VBA panel tells the story slower.
        Dim expFired As Long
        Dim expText As String
        On Error Resume Next
        expText = VlaExpandText(got, True, expFired)
        On Error GoTo restore
        If expFired > 0 And Len(expText) > 0 Then
            Debug.Print "  expands to (" & expFired & " macro application" & _
                        IIf(expFired = 1, "", "s") & "):"
            Dim xl As Variant
            For Each xl In Split(Replace(expText, vbCrLf, vbLf), vbLf)
                If Len(Trim$(CStr(xl))) > 0 Then Debug.Print "    " & xl
            Next
        End If
        Dim vba As String
        On Error Resume Next
        ' V4: the probe rides the same (at-line ...) wrapper a Run
        ' would give this sentence, so the VBA panel shows the real
        ' three-layer map tags (the probe's sentence line is 1).
        vba = VlaTranspile("(sub explain-probe ()" & vbCrLf & _
                           "(at-line 1" & vbCrLf & got & vbCrLf & "))")
        If Err.Number <> 0 Then vba = "(transpile error: " & Err.Description & ")"
        On Error GoTo restore
        Debug.Print "  VBA:"
        Dim ln As Variant
        For Each ln In Split(Replace(vba, vbCrLf, vbLf), vbLf)
            If Len(Trim$(CStr(ln))) > 0 Then Debug.Print "    " & ln
        Next
        If InStr(1, vba, "src:") > 0 Then
            Debug.Print "  (map: ' vla:N src:M = vla line N of the generated middle layer," & _
                        " sentence line M of the program - the probe is line 1)"
        End If
    End If

restore:
    If Err.Number <> 0 Then Debug.Print "  (explain error: " & Err.Description & ")"
    Set mDeclared = savedD
    Set mAssigned = savedA
End Sub

' =====================================================================
'  The phrasebook audit, shipped. Loads the given phrasebook(s) into
'  a fresh grammar and returns "" when clean, or the registration
'  warnings (duplicate signatures, operator-words-after-expression-
'  slots, noise-word-before-slot - F.4 shape 2) when not, PLUS one
'  post-load pass over the finished corpus for cross-rule shadowing
'  (F.4 shape 1, AuditCrossRuleShadow - audit-time only, deliberately
'  not a registration-time hook: see its own header for why). Loading
'  also runs every test: line, so a failing proof raises before the
'  audit even reports - three gates in one call. Leaves the audited
'  phrasebook loaded.
' =====================================================================

' EDITIONMANIFEST.1: also accepts a single pre-built array (VLA_Build's
' own edition phrasebook chains) - VBA's ParamArray has no unpacking
' syntax, so a caller holding a Variant array built at runtime (not a
' fixed, hand-typed list of literal paths) cannot spread it across
' positional arguments the way every existing caller here already
' does. Detected, not a second entry point: exactly one argument that
' is itself an array means "here is the list," the same way a caller
' passing several bare paths already meant "here they are, in order."
Public Function EnglishAuditPhrasebook(ParamArray filePaths() As Variant) As String
    VLA_Provenance.VlaClosedToCells "EnglishAuditPhrasebook"
    EnglishResetGrammar
    Dim paths As Variant
    If UBound(filePaths) = LBound(filePaths) And IsArray(filePaths(LBound(filePaths))) Then
        paths = filePaths(LBound(filePaths))
    Else
        paths = filePaths
    End If
    Dim i As Long
    For i = LBound(paths) To UBound(paths)
        EnglishLoadVocabulary CStr(paths(i))
    Next
    AuditCrossRuleShadow   ' F.4 shape 1: audit-time only, see its own header
    EnglishAuditPhrasebook = AuditWarnings()
End Function

' Same audit from a string - used by the self-test.
Public Function EnglishAuditText(ByVal text As String, Optional ByVal sourceName As String = "phrasebook") As String
    VLA_Provenance.VlaClosedToCells "EnglishAuditText"
    ' G3: audit mode - unmarked same-shape duplicates REFUSE a real
    ' load, but the audit's contract is to report everything a load
    ' would refuse, so duplicates stay recorded warnings here and the
    ' walk continues. The flag restores on every exit, error included.
    EnglishResetGrammar
    mAuditMode = True
    On Error GoTo cleanup
    EnglishLoadVocabularyText text, sourceName
    mAuditMode = False
    AuditCrossRuleShadow   ' F.4 shape 1: audit-time only, see its own header
    EnglishAuditText = AuditWarnings()
    Exit Function
cleanup:
    mAuditMode = False
    ' G0: capture Err's properties to locals BEFORE re-raising - a
    ' documented VBA fragility, the same hazard VlaReadForms's/
    ' VlaReadFormsWithLines's own fail: handlers already guard against
    ' (VLA.bas): Err.Raise Err.Number/Err.Source/Err.Description
    ' passed live can misbehave, since Err.Raise's own invocation can
    ' disturb Err's properties before all three arguments finish
    ' evaluating. This exact line crashed with an opaque "Object
    ' required" instead of relaying the real underlying error, caught
    ' live during the F.13 migration.
    Dim errNum As Long, errDesc As String, errSrc As String
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    Err.Raise errNum, errSrc, errDesc
End Function

Private Function AuditWarnings() As String
    If mLintWarnings.Count = 0 Then Exit Function
    Dim r As String
    Dim e As Variant
    For Each e In mLintWarnings
        r = r & "AUDIT: " & e & vbCrLf
    Next
    AuditWarnings = r
End Function
