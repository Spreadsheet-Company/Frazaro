Attribute VB_Name = "VLA_Datalog"
Option Explicit
Public Const VLA_DATALOG_VERSION As String = "SEC.35"
' SEC.35: a formula in a cell of any open workbook can call a public
' Function of this module by its name. These are not for cells, and each
' asks VLA_Provenance.VlaClosedToCells first: DatalogGroundIntegerRules
' and DatalogGroundVariantRules. The module does not say Option Private
' Module: DATALOG is a worksheet function, meant to stand in Excel's
' lists.
' DATALOG.16: count, sum and textjoin group text EXACTLY, as a join has
' always matched it. ComputeAggregateGroups kept its groups in
' VLA_Runtime.VlaDictNew(), which compares without case, and
' ApplyAggregate looked each row up in the same dictionary, so "Bob" and
' "bob" were one group to an aggregate and two values to everything else.
' Measured live: =DATALOG over p("Bob", x), p("bob", y) and who("Bob")
' spilled Bob 2 under (count N (p W V)) (2026-09-28), where (who W)
' (p W V) spills Bob's row alone (2026-09-29). It broke two promises this
' header makes - a constant compares case-sensitively, and a textjoin's
' values come out distinct with no dedupe: likes("Bob", "tea") beside
' likes("bob", "tea") joined as "tea, tea" for Bob. Both procedures keep
' their groups in VLA_Relation's exact map now (RelExactMapNew, and that
' module's DATALOG.16 note), with the key string and the walk unchanged,
' so VlaDict is back to what MAY CALL, below, allows it: names, never
' tuple data. The integer grounder sends every aggregate rule to
' EvalRuleBody and OPTIMIZE hands its aggregate rules to this engine, so
' both answer the same way. Four proofs in scripts/proofs/datalog.vla pin
' it over "Bob" and "bob": the join, then count, sum and textjoin.
'
' METAPROOF.1: DatalogAnswer - the worksheet answer for one run's result,
' the lines that turn DatalogRun's Collection into what =DATALOG(...) shows
' (a Boolean for a one-fact query, otherwise the spilled rows with their
' header, generic, rule-named or none), moved out of DATALOG unchanged.
' DATALOG keeps the table arguments and the "#DATALOG! " refusal text and
' now ends in one call. The reason is the proof corpus
' (scripts/proofs/datalog.vla, run by VLA_Tests_Query's TestDatalogProofs):
' a proof pins the answer a person sees, and it should reach that answer
' through the very lines that make it, not through a copy of them in the
' test module that could drift from these.
'
' OPTIMIZE.3 (slice 1): THE INTEGER GROUNDER - DatalogGroundRules, a second
' evaluator of this module's own parsed rules for OPTIMIZE to ground its
' choices and constraints with. Nothing a user types reaches it yet. It
' parses through ParseProgram, refuses in DATALOG's own words, and then
' evaluates each rule once over VLA_Relation's integer relations: joins,
' anti-joins, comparisons and text tests in Longs; any other body item
' sends the whole rule to EvalRuleBody. Its own header, beside it, has why
' the answer is the same row for row and in order, and the one shape of
' batch it accepts. DatalogRun, DatalogRunForms and DATALOG are unchanged.
'
' DATALOG.15: a spilled range's first row counts as its headers, so a
' question can read an OPTIMIZE answer or any spill as a data table
' ("Schedule lists the person as Name"). The change is VLA_Relation's
' (its own DATALOG.15 note); here, TableArgName passes every reason it
' does not word itself to VLA_Relation.RaiseTableArgRefusal. SQL and
' PROLOG read tables through the same three substrate functions, so they
' read a spill identically.
' DATALOG.11: TEXT TESTS, TEXTJOIN, AND PROLOG'S GOALS REFUSED BY NAME.
' Minted by G-PROLOG slice 5's scoping and built in that session, before the
' slice's grammar; the owner's calls throughout.
'
' WHY. G-PROLOG's decision 5 keeps every clause a sentence writes readable by
' both engines. Measured: a text rule written with PROLOG's sub-atom made this
' engine refuse EVERY question over its rules range (DATALOG.8 named sub-atom
' as a misspelling), a sub-atom "contains" answered one row per occurrence in
' PROLOG (Banana twice), and a list in one cell had no DATALOG spelling. None
' of it needed PROLOG's search - only builtins this engine lacked.
'
' THREE TEXT TESTS: (text-starts-with Text Start), (text-ends-with Text End)
' and (text-contains Text Part), the names and meaning PROLOG.30 gives PROLOG.
' Each is a FILTER read the way a comparison is: both operands bound by an
' earlier positive atom (datalog-builtin-unsafe-variable), no stratum edge,
' never a delta position, one answer per row. Case is exact. A number cell is
' read as its canonical invariant text (VLA_Relation.InvariantNumberText, the
' reading PROLOG's text goals already make: 4010 starts with 40, and 0.5 reads
' 0.5 on every machine); a constant is its text as written. Every text
' contains the empty text. Under (not ...) a text test stays one, answered
' inverted, since PROLOG reads that clause the same way. The three names may
' not name a relation, a fact or a table (datalog-text-test-name-reserved),
' and one asked as a query on its own is refused, teaching the rule spelling
' (datalog-text-test-in-query).
'
' TEXTJOIN: (textjoin Result Separator (pred ...)) - count's and sum's shape
' with the separator between, in Excel TEXTJOIN's order. Exactly one argument
' left unbound, the value (datalog-textjoin-needs-one-value-variable), and the
' separator written out, never a variable. Per group, the values in the
' aggregated relation's own row order - the order its WHO spill shows -
' joined; an empty group holds "", never a missing row. They come out
' distinct with no dedupe: with one value variable every other position is a
' group key or a constant, and a relation holds each row once. A join longer
' than a cell's 32,767 characters is refused by name, at the join.
'
' PROLOG'S GOALS: a word PROLOG solves that this program never defines -
' sub-atom, if, findall, cut, =< and the rest of PROLOG's reserved set, less
' the words this engine reads itself - is refused as PROLOG's, pointing at
' this engine's own spelling where there is one (datalog-prolog-goal). It
' used to be called a misspelling, nesting, or mixed keying. Checked on a
' form's bare head word before keyed desugaring or the nesting check: in a
' rule body, under not, inside an aggregate, and in a query. A program that
' DEFINES such a name - a relation called member - keeps it, since DATALOG
' shipped reserving none of them. PrologGoalFamilyFor holds the set, and
' tools/check_prolog_reserved_names.ps1's rule H holds it equal to PROLOG's
' reserved set less this engine's own words: this module may not call
' VLA_Prolog.
'
' DATALOG.10: A QUERY MAY BE ONE ATOM UNDER NOT, and it answers TRUE when
' nothing matches - (query (not (uncovered X))). Minted by G-PROLOG slice 4's
' scoping, for its EVERY; the owner's calls throughout.
'
' WHY. Whether every member of a set has a property is whether no member
' lacks it, and DATALOG.9's query was one positive atom with every value
' written in: the corpus's every-covered program was refused as nesting,
' which blamed the wrong thing, while PROLOG answered it. A way round already
' answered here - count what matches and ask for 0, which agreed with PROLOG
' everywhere PROLOG finished - and the owner chose the engine saying it.
'
' ONE ATOM UNDER ONE NOT, WITH VALUES AND BLANKS. A blank (a variable) is any
' value, and a blank repeated is the same value, so (query (not (link "A"
' X))) is TRUE when nothing links from A, and (query (not (link X X))) when
' nothing links to itself. That is SQL's NOT EXISTS, SPARQL's FILTER NOT
' EXISTS, and PROLOG's own negation as failure, which answers this text the
' same way - measured, everywhere PROLOG finishes, and over data that loops,
' where PROLOG refuses by DEPTH. A blank is safe here, though a rule body
' refuses one under not: a query is checked once, after the whole fixpoint,
' against a finished relation, where a rule's negation would have to range
' over values nothing bound.
'
' THE ANSWER is DATALOG.9's match inverted - FilterAtomRelation over the
' queried relation, TRUE when it keeps no row - so it cannot disagree with a
' rule reading the same atom, and it stays an Excel Boolean.
'
' WHAT STAYS REFUSED, each in words that name the right thing. A blank
' OUTSIDE not keeps datalog-query-atom-has-variable: measured, PROLOG reads
' (query (p X)) as a list of X's values, so the same text answering TRUE or
' FALSE here would mean two things in two engines. (not) and (not a b) get the
' rule body's datalog-not-bad-shape, (not p) ParseAtom's "expected a predicate
' form", and (not (not ...)) stays nesting - where before, (not p) was read as
' a query NAMED not, and (not) as a predicate "not" with no arguments. A keyed
' atom, (headless) beside it, a wrong arity and a name nothing defines refuse
' exactly as DATALOG.9's ground atom does.
'
' DATALOG.9: A QUERY MAY BE ONE FACT WRITTEN OUT WHOLE, and it answers TRUE
' or FALSE - (query (route "A" "D")) beside the query by name that lists
' rows. Minted by G-PROLOG slice 3's scoping; the owner's calls throughout.
'
' WHY. A question with no unknown went to PROLOG, because this engine's
' query took only a bare name. PROLOG collects every proof before a ground
' query says TRUE, so over a closure whose data loops it never finishes -
' measured, it refuses by DEPTH whether or not a route exists - and it
' follows a generated closure only 39 links deep. This engine answers both
' and stops. Nothing honest was possible without it: a zero-argument rule
' head is refused by design (ParseAtom), count answers N over 1 or 0, and a
' formula wrapped round the spill reads a refusal's text as FALSE.
'
' ONE GROUND ATOM, AND NOTHING WIDER. Every argument is a constant, which
' is exactly the text G-PROLOG's whether tail already writes. An atom
' holding a variable is refused by name (datalog-query-atom-has-variable),
' teaching the rule-and-name spelling that already lists rows, so one
' question never gains two spellings; a conjunction stays
' datalog-query-bad-shape. A keyed atom is refused (datalog-query-keyed-
' atom): keyed atoms are a rule-body position (DATALOG.5), and the columns a
' query left out would need a meaning of their own. (headless) beside it is
' refused (datalog-query-headless-answer), since it asks for rows a TRUE or
' FALSE does not have. Strict first, as DATALOG.8 was: widening any of these
' later only turns a refusal into an answer.
'
' THE ANSWER is an Excel Boolean, as PROLOG() returns for a query with no
' unknown, so =IF and a conditional format read it and a refusal stays
' text. It is decided by the SAME match a rule body uses - FilterAtomRelation
' over the queried relation, after the whole fixpoint - so it can never
' disagree with a rule reading the same atom: a number cell holding 3
' matches 3 (and "3", the quote marker stripped as everywhere in this
' engine), and text matches case-sensitively. Its arity is checked like any
' other use (datalog-arity-mismatch), a name nothing defines keeps
' datalog-query-unknown-predicate, and DATALOG.8's whole-program check is
' unchanged. datalog-query-not-a-symbol is retired: a nested form is now
' read as an atom, and an ill-formed one gets ParseAtom's own words.
'
' DatalogRun gains a fifth item, Empty for a query by name and the Boolean
' for a ground query; DATALOG() returns that Boolean in place of a spill.
'
' DATALOG.8: AN UNDEFINED PREDICATE REFUSES, statically, anywhere in the
' program - PROLOG.22's twin, decided again on DATALOG's own terms rather
' than inherited.
'
' Until this item only the QUERY position refused a name nothing defines
' (datalog-query-unknown-predicate, checked after the fixpoint). In a rule
' BODY the same name read as an empty relation and said nothing: the
' positive arm of EvalRuleBody returned no rows, FilterOutMatching kept
' every row under a `not` over it, and ComputeAggregateGroups counted and
' summed it to zero. Two of those three are confidently WRONG answers - a
' (not (bannd X)) beside a real `banned` lists the people who ARE banned -
' and G-PROLOG's WHO and WHAT questions put the relation a writer names
' into a body, through their narrowing rule, so a misspelled relation
' spilled an empty column that looked exactly like "nobody".
'
' STATIC, before any rule runs (RefuseUndefinedPredicates, called by
' DatalogRun once the facts, the rule heads and the table arguments are
' all known). Refusing where EvalRuleBody meets the missing name would
' depend on the data - that arm is reached only after every earlier atom
' matched something - and refusing only an empty answer would miss both
' wrong answers above, which come back WITH rows. A static check does not
' look at the data at all: no row added or removed can make it fire, and
' defining the name or passing its table is the only thing that stops it.
' It is exact because DATALOG has no assert, so a program's predicate set
' is fixed before evaluation, and a name with no fact, no rule head and no
' table argument cannot be one its author meant to be empty. A table
' argument with no rows is DEFINED: DATALOG() registers a relation per
' table argument, rows or none.
'
' THE WHOLE PROGRAM, not only what the query reaches - the owner's call,
' and deliberately stricter than PROLOG.22's walk. The query's own name is
' checked first and keeps its own id and text; then every body name of
' every rule, positive, negated and aggregated alike, in the order
' written. A comparison's or a let's head is an operator and never a
' relation, so it is skipped. The first undefined name met is the one
' named. Strict first, because relaxing it later only ever turns a refusal
' into an answer, where tightening it later would break a workbook.
'
' A KEYED atom over a name nothing defines refuses as undefined BEFORE the
' header check. ParseProgram collects every fact and rule-head name, and
' the table arguments, before it reads a single form (CollectDefinedNames),
' so DesugarBodyAtomForm can tell a misspelled Table - undefined - from a
' fact block or a plain named range, which is defined but has no headers to
' key against. That atom refused before this item too, as needing headers,
' which blamed the wrong thing; only its words change.
'
' DATALOG.5: named-column atoms - a rule-BODY atom's arguments may now
' be (header var-or-const) pairs, keyed by the target predicate's own
' column name, instead of bare positional tokens: (staffing (name X)
' (salary S)) rather than (staffing X _ S). Found by a phrasebook
' lookahead, not engine work: the first English sentence anyone would
' say about a table ("...salary is over 80000") binds a column NAME,
' and DATALOG's own purely positional engine had no way to turn that
' into "column 2" without reading the live header at translate time.
'
' DATALOG stays positional INTERNALLY - a keyed atom desugars, once, at
' parse time, to exactly the positional atom it stands for
' (DesugarBodyAtomForm, called from ParseProgram's own rule-body loop,
' BEFORE ParseAtom ever sees the form). Every column the atom does NOT
' key becomes a fresh anonymous variable (AnonymousColumnVarName) -
' deterministic, derived only from the atom's own WRITTEN position in
' its rule's body (the same `bi` index ParseProgram's own body loop
' already walks by) and the column's own 1-based header position, never
' a counter or random name (this project's own standing veto on
' gensym-style identifier invention, BETA_REARVIEW.md's LANGUAGE +
' MACHINE section). Deliberately UNIQUE PER ATOM OCCURRENCE, not per
' column alone: two different keyed atoms both omitting the same
' column - even against the same table, even within the same rule body
' - must never be silently joined on that column's own value, so each
' gets its own fresh name. Because desugaring happens before ParseAtom
' ever runs, CheckRuleSafety and EvalRuleBody see a perfectly ordinary
' positional atom either way - neither needed a single new case for
' this (verified, not assumed): a keyed atom's own anonymous columns
' bind (or, under `not`, must already be bound) exactly the way any
' other fresh positional variable already does.
'
' Only a rule BODY position may be keyed - rule heads stay positional
' by definition (a derived predicate has no header of its own to key
' against): ParseAtom is called directly on a rule's head, never routed
' through DesugarBodyAtomForm, so a keyed-looking head argument simply
' falls through to ParseAtom's own pre-existing "no compound-term
' nesting" refusal (datalog-compound-term), unchanged. A keyed atom
' against a predicate with no header of its own - a (fact ...) block, a
' plain named range, or any rule-derived predicate, none of which
' headerMap (below) ever has an entry for - is refused the same way
' (datalog-keyed-atom-needs-header). Keyed and positional arguments may
' not mix in one atom (datalog-atom-mixed-keying); an unknown header
' name is refused listing the names that actually exist
' (datalog-unknown-column - DATALOG's own id, not a reuse of SQL's
' identically-shaped sql-unknown-column, SD-9's discipline); the same
' column keyed twice in one atom is refused (datalog-keyed-column-
' repeated). A keyed pair whose own VALUE position is itself a nested
' compound term - (salary (foo X)) - is deliberately left untouched by
' DesugarBodyAtomForm and falls through to ParseAtom's own existing
' compound-term check instead of inventing a second way to say the same
' thing - the one place this item is carving a genuinely new, narrow
' exception into that check's "no list argument, ever" rule (a keyed
' pair is a 2-element list ONLY when both its own elements are bare
' tokens), so this fallthrough is what keeps that exception exactly as
' narrow as intended.
'
' headerMap (predicate's own folded name -> VLA_Relation.RangeColumnNames'
' own (folded, original) pair Collection) is built by DATALOG()/
' DatalogRun BEFORE ParseProgram ever runs - the call ordering
' baseRelations already needed - and threaded through as ParseProgram's
' own new parameter; a predicate with no entry in headerMap is exactly
' a predicate with no header (the three cases above, uniformly).
' Consumes SQL.1's own header-name substrate directly (RangeColumnNames)
' rather than growing a twin - the earlier-simplifies-later move this
' section keeps making, one more time; VLA_Relation.bas's own DATALOG.5
' header note has the RangeColumnNames narrowing this item needed
' (keyed names resolve within a DATALOG.3 column slice only) and the
' RelFromRange has-header flag this item's own pure test needed.
'
' DATALOG.4: comparison and arithmetic built-ins in rule bodies - the
' MVP's own second and last stated limit closed (the first,
' column-scoped table arguments, was DATALOG.3 above). Two new rule-
' body shapes, both reusing ParseAtom's own atom-record shape directly
' rather than inventing a second one: a comparison filter, (> X 50000)
' with the full </<=/>/>=/=/<> set, parsed AS an atom whose own
' "predicate" is the operator symbol and whose two "args" are its
' operands (ParseAtom neither knows nor cares that the head symbol
' isn't a relation name); and an arithmetic binding form, (let Z
' (+ X Y)) - +, -, *, /, exactly one brand-new result variable, the
' same one-new-variable discipline datalog-aggregate-result-reused
' already enforces for count/sum, reused here as its own
' datalog-let-result-reused. BI_CMP/BI_LET join the BI_* family
' (MakeBodyItem/BodyItemKind); CheckRuleSafety extends the SAME
' written-order walk `not` already established - every operand variable
' must already be bound by an earlier positive body atom
' (datalog-builtin-unsafe-variable), because a comparison can never
' itself enumerate "every value greater than 50000." Unlike not/count/
' sum, neither kind touches stratification at all: BodyItemNeedsFullRelation
' stays False for both (redefined from "kind <> BI_POS" to an explicit
' BI_NOT/BI_COUNT/BI_SUM check now that a SECOND non-full-relation kind
' exists - the two concepts "doesn't need the full relation" and "is a
' valid semi-naive delta position" used to coincide when BI_POS was the
' only such kind, and no longer do), and ComputeStrata skips a BI_CMP/
' BI_LET body item entirely when building its own predicate-dependency
' graph (its own atom's "predicate" is an operator symbol, never a real
' relation - counting it would risk colliding with an actual predicate
' someone chose to name "+", however unlikely). Both evaluate INLINE,
' per row, in EvalRuleBody (ResolveOperand/BuiltinOperandIsNumeric are
' the new small helpers) - a parser case plus one evaluator branch, per
' this item's own roadmap words.
'
' The numeric-vs-text policy is DATALOG's own, not SQL's borrowed
' unchanged: DATALOG's own rule-text constants and fact-block values
' are ALWAYS plain VBA Strings (never a real Excel cell type, unlike a
' table-sourced value read via RelFromRange's own Value2 path), so
' BuiltinOperandIsNumeric treats a numeric-LOOKING string as numeric too
' (VLA_Relation.IsInvariantNumericString) - more lenient than SQL's own
' WHERE clause on purpose (VLA_Relation.bas's own DATALOG.4 header note
' has the full reasoning), or a filter like (> Salary 50000) could never
' fire on a hand-written fact at all. The actual mechanical compare/
' compute (VLA_Relation.CompareValues/ComputeArithmetic) is genuinely
' shared with VLA_Sql.bas now, not a twin grown alongside it - this
' section's own SQL.1 sequencing note, honored.
'
' DATALOG.3: column-scoped table arguments - the first of the MVP's two
' remaining stated limits to actually get built (the second, avoiding a
' full re-parse/re-fixpoint per recalc, stays deliberately unbuilt
' pending a real profiling signal - BETA_ROADMAP.md's own scoping note).
' TableArgName gains an early refusal (datalog-table-noncontiguous-
' columns) for a multi-area (Ctrl-selected) Range, before .ListObject
' even gets a chance to resolve unpredictably against one. The actual
' narrowing lives in VLA_Relation.SourceToArray (its own DATALOG.2
' history note has the full mechanism) - TableArgName's own job, naming
' the predicate off the table's ListObject.Name, is UNCHANGED by how many
' of that table's own columns were actually passed.
'
' DATALOG.1: stratified negation (`not`), the item's own first Stretch
' sub-item, built second (after the MVP, ahead of grouped aggregation on
' purpose - the roadmap's own sequencing note: aggregation reuses this
' same stratification rather than inventing its own). A rule body
' position can now be (not (pred args...)) as well as a plain atom -
' every body item is parsed into a (kind, atom, resultVar) record
' (MakeBodyItem/BodyItemAtom/BodyItemKind) rather than a bare atom.
' CheckRuleSafety walks the body in WRITTEN order and refuses
' (datalog-negation-unsafe-variable) any (not ...) whose own variables
' aren't already bound by an earlier POSITIVE body atom in the same rule
' - negation can never itself introduce a variable, since DATALOG has no
' way to enumerate "every value not in this relation." ComputeStrata
' builds the whole program's predicate dependency graph (an edge per
' body item, tagged strict/non-strict) and solves each predicate's
' stratum via Bellman-Ford-shaped relaxation (non-strict edge:
' stratum(head) >= stratum(body); strict edge: strictly greater) - a
' predicate depending on itself through a strict edge, directly or
' through a cycle, is refused at parse time
' (datalog-negation-not-stratifiable), never detected live.
' RunStratifiedFixpoint replaces the old flat RunFixpoint (renamed
' RunFixpointForRules, unchanged internally) as DatalogRun's own entry
' point: rules are bucketed by their head predicate's stratum and run to
' a full fixpoint one stratum at a time, ascending, sharing one relations
' dict throughout - by construction, every predicate a stratum's own
' rules negate or aggregate already finished, in full, in a strictly
' earlier stratum. EvalRuleBody's negation branch (FilterOutMatching,
' VLA_Relation.RelContainsTuple) is a plain anti-join: for each row
' already accumulated, substitute its own bound values into the negated
' atom and keep the row only if that fully-resolved tuple is ABSENT from
' the target predicate's relation. A program using no `not`/`count`/
' `sum` anywhere folds every rule into stratum 0, so
' RunStratifiedFixpoint degenerates back to exactly the old single
' RunFixpointForRules call - DATALOG.0's own behavior, unchanged.
'
' DATALOG.2: grouped aggregation (`count`/`sum`), sequenced deliberately
' AFTER negation, reusing its stratification rather than inventing a
' second copy (the roadmap's own words: "an aggregate over predicate P
' is exactly as unsafe as a negated use of P if P is not fully computed
' first"). A rule body position may now also be (count Var (pred ...))
' or (sum Var (pred ...)) - BI_COUNT/BI_SUM, the same BodyItemKind
' family `not` (BI_NOT) already lives in, and BodyItemNeedsFullRelation
' is true for all three: they share one code path everywhere it matters
' (ComputeStrata's own strict-edge tagging, RunFixpointForRules' own
' delta-position skip, EvalRuleBody's own "read relations() in full,
' never deltas()" branch). Unlike `not`, an aggregate's own atom
' variables may be a MIX of already-bound (the GROUP-BY key) and not-yet-
' bound (the thing counted, or - for `sum`, exactly one such variable,
' checked at parse time, datalog-sum-needs-one-value-variable - the
' value added up); its own resultVar is a brand-new bound variable
' (refused if it collides with one already in scope,
' datalog-aggregate-result-reused), the same way a normal atom's unbound
' argument introduces one. ComputeAggregateGroups makes one pass over the
' fully-computed target relation, grouping by exactly the atom's already-
' bound positions (BoundPositionPairs/KeyFromPositions - the same
' ordering used again, against colOf's ACCUM columns instead of the
' atom's own positions, so the two sides' group keys compare equal for
' equal values); ApplyAggregate then extends every accum row with its own
' group's result (a group with no matching tuples is a real, meaningful
' zero, unlike negation's anti-join - an aggregate never drops a row).
'
' =====================================================================
'  VLA_Datalog - the QUERY AND LOGIC section's own sequencing note,
'  built: the smallest of the four engines (no compound-term
'  unification, no backtracking, no cut), proving the shared
'  VLA_Relation.bas substrate cheaply instead of discovering its
'  problems mid-way through SQL's full-relational tier or PROLOG's
'  ceiling. MVP scope: function-free Horn clauses, facts sourced from a
'  range (VLA_Relation.RelFromRange) or a (fact ...) block, semi-naive
'  bottom-up fixpoint evaluation, results as a spilled array. Stratified
'  negation and grouped aggregation (DATALOG.1/.2, above) are both built
'  - the item's own two Stretch sub-items, done.
'
'  Program text is VLA's own S-expression syntax (VLA.VlaReadForms -
'  "the one architectural gift this item gets for free from already
'  being a Lisp", the item's own words), never Prolog's dot-syntax:
'
'      (fact (predicate const1 const2 ...))
'      (rule (head-pred V1 V2 ...) (body-pred1 ...) (body-pred2 ...))
'      (rule (head-pred V1 V2 ...) (body-pred1 ...) (not (excluded V1)))
'      (rule (head-pred X N) (body-pred1 X ...) (count N (source X Y)))
'      (rule (head-pred X S) (body-pred1 X ...) (sum S (source X Amount)))
'      (rule (head-pred X) (body-pred1 X Salary) (> Salary 50000))
'      (rule (head-pred X Total) (body-pred1 X A) (body-pred2 X B) (let Total (+ A B)))
'      (rule (rich X) (staffing (name X) (salary S)) (> S 80000))
'      (query predicate-name)
'
'  A rule BODY atom's own arguments may be keyed by column name instead
'  of position, DATALOG.5 - (staffing (name X) (salary S)) rather than
'  (staffing X _ S) - resolved against the target predicate's own
'  header row (a live Table argument's own column names; never a
'  (fact ...) block, a plain named range, or a rule-derived predicate,
'  none of which have one) and desugared to the equivalent positional
'  atom before this engine ever evaluates it - see this module's own
'  header above for the full mechanism.
'
'  A rule body position may be a plain atom, (not (predicate ...)) -
'  stratified negation, DATALOG.1 - (count Var (predicate ...))/
'  (sum Var (predicate ...)) - grouped aggregation, DATALOG.2 - a
'  comparison filter, (op X Y) where op is one of </<=/>/>=/=/<>, or an
'  arithmetic binding, (let Z (op X Y)) where op is one of +/-/*// -
'  both DATALOG.4. `not`'s own variables, and a comparison/arithmetic
'  built-in's own operand variables, must ALL already be bound by an
'  earlier (written-order) POSITIVE body atom in the same rule (a
'  comparison/arithmetic built-in can no more enumerate "every value
'  greater than 50000" than negation can enumerate "every value not in
'  this relation"); `count`/`sum` may mix already-bound (group-by) and
'  not-yet-bound (aggregated-over) variables, but `sum` requires
'  EXACTLY ONE not-yet-bound variable (the value), and `let` binds
'  exactly one brand-new result variable of its own (refused if it
'  collides with one already in scope, the same discipline count/sum's
'  own result variable already follows). Either way, the predicate
'  being negated or aggregated must be fully computable before the rule
'  using it runs (checked at parse time; a cycle running back through
'  one is refused, never silently mis-evaluated) - a comparison/
'  arithmetic built-in touches no predicate at all, so this concern
'  never applies to either of DATALOG.4's own two new shapes.
'
'  A bare token whose first letter is A-Z is a VARIABLE (the classical
'  Prolog/Datalog convention); anything else - lowercase words,
'  numbers, quoted strings - is a CONSTANT, compared case-sensitively
'  (VLA_Relation.bas's own tuple-identity discipline). Exactly one
'  (query ...) is required per program - naming the relation DATALOG
'  should return - rather than guessing "the last rule's head", which
'  would silently change meaning if rules were reordered. Renaming a
'  table-derived predicate (whose name is always the Range's own
'  ListObject/defined name - see DATALOG's own header below) needs no
'  new syntax: (rule (reports_to X Y) (Employees X Y)) already
'  expresses it with the one mechanism this engine has.
'
'  Every predicate has ONE fixed arity everywhere it appears (facts,
'  rule heads, rule bodies, and any table argument sharing its name) -
'  checked and refused, never truncated or padded. Every rule's head
'  variables must all also appear in its body (the standard Datalog
'  safety/range-restriction condition) - refused otherwise, since an
'  unsafe rule's result would depend on something this engine has no
'  way to enumerate.
'
'  LAYER:     1 (VLA_Relation)
'  MAY CALL:  VLA (VlaReadForms only), VLA_Identity (Fold), VLA_Runtime
'             (VlaDictNew/Set/Get/Has/Keys - predicate-NAME lookups
'             only, never tuple data; SD-8's identifier fold is correct
'             for a predicate/variable name and wrong for a fact's own
'             values, which is why VLA_Relation.bas keeps its own,
'             separate, case-sensitive index instead), VLA_Messages
'             (RaiseMsg), VLA_Relation (the whole join/storage
'             substrate, plus DATALOG.4's own shared CompareValues/
'             ComputeArithmetic/IsInvariantNumericString, and
'             DATALOG.16's exact map for a key made of tuple data).
'  Duplicates VLA.bas's own Private IsList/Nth rather than widen its
'  public surface for a second, unrelated reader - VLA_Interpreter.bas's
'  own precedent (its header note) for the identical situation.
'  SHIPS:     add-in only, as a real Excel worksheet function
'             (=DATALOG(...)) the moment the add-in loads - no
'             VBProject trust, no export, no emitted code. SEC.1 Tier-0
'             by construction: reads only the ranges/text it is given,
'             writes nothing, calls nothing outside itself. Stated
'             limit, same as deflambda's own: an exported standalone
'             workbook using =DATALOG() needs the add-in present.
'  PAYS INTO: QUERY AND LOGIC's DATALOG item; the shared-substrate bet
'             VLA_Relation.bas exists to prove, ahead of SQL/PROLOG.
' =====================================================================

' Body-item kind tags (DATALOG.1/.2/.4) - which of the six shapes a rule
' body position is: a plain atom, (not ...), (count ...), (sum ...),
' a comparison (op X Y), or (let Var (op X Y)). Declared here, at the
' top of the module, rather than next to MakeBodyItem further down, so
' every one of their many call sites below sees an ordinary top-of-
' module Const, not a declaration sandwiched between two Function
' bodies (a real, unexplained compile error this codebase hit once
' already from exactly that sandwiching, per this module's own
' defensive habit since).
Private Const BI_POS As Long = 0
Private Const BI_NOT As Long = 1
Private Const BI_COUNT As Long = 2
Private Const BI_SUM As Long = 3
Private Const BI_CMP As Long = 4
Private Const BI_LET As Long = 5
' DATALOG.11: a text test (text-starts-with T P), and (textjoin R Sep (pred ...)).
Private Const BI_TEXT As Long = 6
Private Const BI_JOIN As Long = 7

' OPTIMIZE.3 slice 1: how many rules the LAST DatalogGroundRules call
' evaluated in integers and how many it sent to EvalRuleBody. Read only by
' pins, which would otherwise pass vacuously: a rule that silently fell back
' to EvalRuleBody agrees with EvalRuleBody by definition. Declared here, in
' the declarations section, because a module-level variable may not follow
' a procedure.
Private mGroundIntegerRules As Long
Private mGroundVariantRules As Long

' OPTIMIZE.3 slice 3: THE CEILINGS a DatalogGroundRules call may be held
' to, and what the call LAID OUT - every join's output and every rule's
' own (head) rows, counted as they are made; a filter only drops rows, so
' it lays out none. A STEP is one join. Both ceilings are 0, and off,
' unless the caller sets them, which only OPTIMIZE does: with them off
' nothing is refused and the parity pins see slice 1's grounder exactly.
' When a ceiling stops a call, mOver* say what stopped it. The call stops
' there, and DatalogGroundOverflow hands the account to the caller, whose
' words name the rule the user wrote.
Public Const DATALOG_GROUND_OVER_STEP As Long = 1
Public Const DATALOG_GROUND_OVER_TOTAL As Long = 2
Private mCeilStep As Double
Private mCeilTotal As Double
Private mRowsLaid As Double
Private mPeakStep As Double
Private mPlanned As Boolean
Private mOverKind As Long
Private mOverRule As Long
Private mOverRows As Double
Private mOverStepRows As Double
Private mOverAccRows As Double
Private mOverAtomRows As Double
Private mOverApart As Boolean
Private mOverFirst As Boolean
Private mOverVariant As Boolean
Private mOverPred As String

' ---- minimal S-expression accessors, duplicated from VLA.bas's own
'      Private IsList/Nth (cross-module Private calls do not exist in
'      VBA) - kept small on purpose; this module needs no more of the
'      reader's surface than "is this a list" and "fetch element i".
Private Function IsList(ByVal v As Variant) As Boolean
    IsList = IsObject(v)
End Function

Private Function Nth(ByVal lst As Collection, ByVal i As Long) As Variant
    If IsObject(lst.Item(i)) Then
        Set Nth = lst.Item(i)
    Else
        Nth = lst.Item(i)
    End If
End Function

' The one safe way to STORE Nth's result into a variable, as opposed to
' passing it straight through as another call's argument (Nth(lst, i)
' used directly as a function argument, e.g. ParseAtom(Nth(lst, 2), ...),
' is fine on its own - VBA's argument-binding preserves an object
' reference without touching it).
'
' A bare `dest = Nth(lst, i)` is a live-caught VBA trap: whenever
' lst.Item(i) is itself a list (a compound term; or - DATALOG.1/.2's own
' addition - a rule-BODY item, ALWAYS a list), Nth returns an object, and
' a plain Let assignment of an object into a Variant invokes that
' object's own DEFAULT MEMBER rather than storing the reference -
' Collection's default member is Item, which needs an index argument, so
' `dest = Nth(...)` on an object result raises runtime error 450
' ("Wrong number of arguments...") rather than storing the list.
' Live-caught exactly this way the instant DATALOG.1/.2's own body-parsing
' loop reached its first rule with a body (every body position is a list,
' so this fired unconditionally, on the very first non-fact-only
' DatalogRun call) - a bare fact-only program never reaches ParseAtom's
' own analogous spots with a compound argument outside the one existing
' test built to exercise that path, which is why DATALOG.0's own pure
' tests never surfaced this same trap already latent in Nth's OTHER
' callers (predRaw/raw/h/qRaw, fixed alongside this one, all the same
' shape, all now routed through NthInto). NthInto sidesteps this the
' same way Nth's own body already does internally (IsObject-gated
' Set-vs-Let), just one call further out, ByRef into the caller's own
' variable.
Private Sub NthInto(ByRef dest As Variant, ByVal lst As Collection, ByVal i As Long)
    If IsObject(lst.Item(i)) Then
        Set dest = lst.Item(i)
    Else
        dest = lst.Item(i)
    End If
End Sub

' Same trap, same fix, for copying one already-fetched Variant into
' another (e.g. "start atomForm off as a copy of bodyForm, then maybe
' override it") rather than fetching fresh from a list - a bare
' `dest = src` invokes src's own default member whenever src currently
' holds an object; passing src as this Sub's own ByVal Variant argument
' preserves the reference correctly (argument-binding, unlike a bare
' Let-assignment statement, does not invoke a default member), so the
' IsObject check inside sees the truth and picks Set vs plain assignment
' correctly.
Private Sub CopyVariant(ByRef dest As Variant, ByVal src As Variant)
    If IsObject(src) Then
        Set dest = src
    Else
        dest = src
    End If
End Sub

' A raw reader token -> its atom text. Refuses if v is itself a list
' (a compound term - the one restriction that makes every DATALOG()
' query provably terminate). A leading Chr$(34) marks a quoted string
' literal (VLA.bas's own reader convention); its content, already
' escape-resolved by the tokenizer, is the constant's text. A bare
' token's text is used as-is, whether it turns out to be a variable or
' a constant (IsVariableAtom decides that separately, from the SAME
' raw value, before this stripping happens).
Private Function AtomText(ByVal raw As Variant, ByVal ctx As String) As String
    If IsObject(raw) Then VLA_Messages.RaiseMsg "datalog-compound-term", "context", ctx
    Dim s As String
    s = CStr(raw)
    If Left$(s, 1) = Chr$(34) Then
        AtomText = Mid$(s, 2)
    Else
        AtomText = s
    End If
End Function

' A quoted string ("Bob") is always a constant, even if its content
' starts with a capital letter - only a BARE token starting A-Z is a
' variable.
Private Function IsVariableAtom(ByVal raw As Variant) As Boolean
    If IsObject(raw) Then Exit Function
    Dim s As String
    s = CStr(raw)
    If Left$(s, 1) = Chr$(34) Then Exit Function
    If Len(s) = 0 Then Exit Function
    Dim c As Integer
    c = AscW(Left$(s, 1))
    IsVariableAtom = (c >= 65 And c <= 90)
End Function

' ---- atom records: a plain Collection, this codebase's own ad-hoc-
'      record convention. Item(1) = folded predicate name (String).
'      Item(2) = args, a Collection of 2-item Collections, each
'      (isVariable As Boolean, text As String).
Private Function ParseAtom(ByVal form As Variant, ByVal ctx As String) As Collection
    If Not IsList(form) Then VLA_Messages.RaiseMsg "datalog-atom-not-a-list", "context", ctx
    Dim lst As Collection
    Set lst = form
    If lst.Count < 1 Then VLA_Messages.RaiseMsg "datalog-atom-empty", "context", ctx
    Dim predRaw As Variant
    NthInto predRaw, lst, 1
    If IsObject(predRaw) Then VLA_Messages.RaiseMsg "datalog-predicate-name-not-symbol", "context", ctx
    Dim predName As String
    predName = VLA_Identity.Fold(AtomText(predRaw, ctx))
    Dim args As New Collection
    Dim i As Long
    For i = 2 To lst.Count
        Dim raw As Variant
        NthInto raw, lst, i
        ' `As New` inside a loop is a real VBA trap: the auto-
        ' instantiate rule only fires when the variable is currently
        ' Nothing, which after the first iteration it never is again -
        ' every argument past the first would silently APPEND onto the
        ' SAME rec object rather than start fresh, and args.Add rec
        ' would then store that one shared, ever-growing object for
        ' every argument. Since ArgIsVar/ArgText only ever read
        ' Item(1)/Item(2), the symptom is invisible whenever an atom's
        ' arguments happen to share the same text (edge(X,X)) and
        ' silently wrong whenever they don't (grandparent(X,Z) would
        ' read "X" back for its own second argument) - live-caught via
        ' exactly that shape. Explicit Set each iteration is the fix.
        Dim rec As Collection
        Set rec = New Collection
        rec.Add IsVariableAtom(raw)
        rec.Add AtomText(raw, ctx & " (predicate '" & predName & "')")
        args.Add rec
    Next i
    ' MVP scope boundary, not an incidental restriction: a zero-
    ' argument (propositional) predicate would need an arity-0
    ' Relation, and constructing one's own arrays safely runs into the
    ' identical inverted-bounds ReDim hazard VLA_Relation.bas's own
    ' RelUnit/SourceToArray headers document - refused here, at the
    ' one chokepoint every atom (fact, rule head, rule body) already
    ' passes through, rather than partially hardened deep inside the
    ' shared substrate for a shape nothing in this engine's own corpus
    ' or tests ever needs.
    If args.Count = 0 Then VLA_Messages.RaiseMsg "datalog-predicate-needs-argument", "predicate", predName
    Dim atom As New Collection
    atom.Add predName
    atom.Add args
    ' DATALOG.14: Item(3) is the match plan, built here because this is the
    ' one chokepoint every atom passes through and because the plan depends
    ' on nothing but the arguments just parsed. AtomPred/AtomArity/AtomArgAt
    ' read Item(1)/Item(2) and are the only readers of the record, so the
    ' third item is invisible to every existing caller.
    atom.Add BuildAtomPlan(args)
    Set ParseAtom = atom
End Function

Private Function AtomPred(ByVal atom As Collection) As String
    AtomPred = atom.Item(1)
End Function

Private Function AtomArity(ByVal atom As Collection) As Long
    AtomArity = atom.Item(2).Count
End Function

Private Function AtomArgAt(ByVal atom As Collection, ByVal i As Long) As Collection
    Set AtomArgAt = atom.Item(2).Item(i)
End Function

Private Function ArgIsVar(ByVal a As Collection) As Boolean
    ArgIsVar = a.Item(1)
End Function

Private Function ArgText(ByVal a As Collection) As String
    ArgText = a.Item(2)
End Function

' ---- body-item records: a rule body is a Collection of these, not of
'      bare atoms, now that a body position can be a negated atom
'      (`not`, DATALOG.1), a grouped aggregate (`count`/`sum`,
'      DATALOG.2), a comparison filter, or an arithmetic binding
'      (`let`, both DATALOG.4) as well as a plain one. Item(1) = kind
'      (Long, one of the BI_* constants declared near the top of this
'      module). Item(2) = the atom itself (Collection, ParseAtom's own
'      shape) - for BI_COUNT/BI_SUM this is the SOURCE predicate being
'      aggregated, not the head; for BI_CMP/BI_LET the operator symbol
'      (">", "+", ...) stands in as ParseAtom's own "predicate", its two
'      operands as the "args" - never a real predicate at all. Item(3) =
'      resultVar (String) - an aggregate's or a `let`'s own brand-new
'      result variable name; "" and unused for BI_POS/BI_NOT/BI_CMP.
Private Function MakeBodyItem(ByVal kind As Long, ByVal atom As Collection, ByVal resultVar As String, _
                              Optional ByVal extra As String = "") As Collection
    Dim item As New Collection
    item.Add kind
    item.Add atom
    item.Add resultVar
    ' DATALOG.11: Item(4) - a textjoin's separator, or "not" for a negated
    ' text test; "" for every other kind.
    item.Add extra
    Set MakeBodyItem = item
End Function

Private Function BodyItemKind(ByVal item As Collection) As Long
    BodyItemKind = item.Item(1)
End Function

Private Function BodyItemAtom(ByVal item As Collection) As Collection
    Set BodyItemAtom = item.Item(2)
End Function

Private Function BodyItemResultVar(ByVal item As Collection) As String
    BodyItemResultVar = item.Item(3)
End Function

Private Function BodyItemExtra(ByVal item As Collection) As String
    BodyItemExtra = item.Item(4)
End Function

' Both negation and grouped aggregation need the SAME guarantee the
' roadmap's own DATALOG.2 sequencing note names: the predicate being
' negated or aggregated must be fully, finally computed before the rule
' using it can run - never mid-fixpoint, never read through a delta.
' BI_POS is the only kind that may ever be a semi-naive delta position
' or contribute a non-strict (>=) stratum edge; BI_NOT/BI_COUNT/BI_SUM
' force a strictly higher stratum (ComputeStrata) and always read
' relations() in full (EvalRuleBody, RunFixpointForRules's own round
' loop).
'
' DATALOG.4: BI_CMP/BI_LET also return False here (a comparison or
' arithmetic built-in touches no predicate at all, so "needs the full
' relation" is meaningless for either) - but, UNLIKE BI_POS, neither is
' a valid semi-naive DELTA position either, since neither one reads any
' predicate's relations()/deltas() dict by name in the first place.
' Before DATALOG.4, "does not need the full relation" and "is a valid
' delta position" were the SAME set ({BI_POS}), so callers could use
' this one function for both questions; now that a body item can be
' BI_CMP/BI_LET too, they are two DIFFERENT sets, and a caller asking
' "is this a valid delta position" must check "kind = BI_POS" directly
' rather than "Not BodyItemNeedsFullRelation(kind)" - RunFixpointForRules'
' own round loop does exactly that now.
Private Function BodyItemNeedsFullRelation(ByVal kind As Long) As Boolean
    ' DATALOG.11: textjoin is an aggregate, so it reads its relation whole too.
    BodyItemNeedsFullRelation = (kind = BI_NOT Or kind = BI_COUNT Or kind = BI_SUM Or kind = BI_JOIN)
End Function

' =====================================================================
'  DATALOG.11: text tests, textjoin, and PROLOG's goals
' =====================================================================
' This module's header has the decisions and what was measured first.

Private Function IsTextTestName(ByVal nm As String) As Boolean
    Select Case nm
    Case "text-starts-with", "text-ends-with", "text-contains"
        IsTextTestName = True
    End Select
End Function

' A form whose head is a BARE text test's name. A quoted "text-contains" is a
' name, never the test - the wrapper words' own rule.
Private Function IsTextTestForm(ByVal form As Variant) As Boolean
    If Not IsList(form) Then Exit Function
    Dim lst As Collection
    Set lst = form
    If lst.Count < 1 Then Exit Function
    If IsObject(lst.Item(1)) Then Exit Function
    If Left$(CStr(lst.Item(1)), 1) = Chr$(34) Then Exit Function
    IsTextTestForm = IsTextTestName(VLA_Identity.Fold(CStr(lst.Item(1))))
End Function

Private Sub RefuseTextTestName(ByVal nm As String)
    If IsTextTestName(nm) Then VLA_Messages.RaiseMsg "datalog-text-test-name-reserved", "name", nm
End Sub

' Exact case, the binary compare this module runs under. InStr finds the
' empty text at 1, so every text contains it, as every text starts and ends
' with it.
Private Function TextTestHolds(ByVal op As String, ByVal txt As String, ByVal part As String) As Boolean
    Select Case op
    Case "text-starts-with"
        TextTestHolds = (Left$(txt, Len(part)) = part)
    Case "text-ends-with"
        TextTestHolds = (Right$(txt, Len(part)) = part)
    Case "text-contains"
        TextTestHolds = (InStr(1, txt, part, vbBinaryCompare) > 0)
    End Select
End Function

' A tuple value as text: a real number type by its canonical invariant text
' (VLA_Relation.InvariantNumberText, which PROLOG's text goals read too),
' anything else - a constant, a text cell - as it is.
Private Function DatalogValueText(ByVal v As Variant) As String
    If VLA_Relation.ValueIsNumericType(v) Then
        DatalogValueText = VLA_Relation.InvariantNumberText(CDbl(v))
    Else
        DatalogValueText = CStr(v)
    End If
End Function

' One group's values joined, through VBA's Join so a long group costs one
' pass. A group holds at least one piece: ComputeAggregateGroups creates it
' on its first value.
Private Function JoinPieces(ByVal pieces As Collection, ByVal separator As String, ByVal resultVar As String) As String
    Dim parts() As String
    ReDim parts(0 To pieces.Count - 1)
    Dim pc As Variant
    Dim k As Long
    For Each pc In pieces
        parts(k) = CStr(pc)
        k = k + 1
    Next pc
    Dim joined As String
    joined = Join(parts, separator)
    If Len(joined) > 32767 Then
        VLA_Messages.RaiseMsg "datalog-textjoin-too-long-for-a-cell", "var", resultVar, "length", CStr(Len(joined))
    End If
    JoinPieces = joined
End Function

' A bare word PROLOG solves, refused as PROLOG's unless this program defines
' it. rawName is the token as read: a leading quote mark makes it a name.
Private Sub RefusePrologGoal(ByVal rawName As String, ByVal definedNames As Object)
    If Left$(rawName, 1) = Chr$(34) Then Exit Sub
    Dim nm As String
    nm = VLA_Identity.Fold(rawName)
    Dim family As String
    family = PrologGoalFamilyFor(nm)
    If Len(family) = 0 Then Exit Sub
    If VLA_Runtime.VlaDictHas(definedNames, nm) Then Exit Sub
    VLA_Messages.RaiseMsg "datalog-prolog-goal", "name", nm, "hint", PrologGoalHintFor(family)
End Sub

Private Sub RefusePrologGoalForm(ByVal form As Variant, ByVal definedNames As Object)
    If Not IsList(form) Then Exit Sub
    Dim lst As Collection
    Set lst = form
    If lst.Count < 1 Then Exit Sub
    If IsObject(lst.Item(1)) Then Exit Sub
    RefusePrologGoal CStr(lst.Item(1)), definedNames
End Sub

' A query written as a fact, or under not: a text test asked on its own is
' refused with the rule spelling, and a PROLOG goal as PROLOG's.
Private Sub RefuseQueryGoal(ByVal qForm As Variant, ByVal negated As Boolean, ByVal definedNames As Object)
    Dim target As Variant
    CopyVariant target, qForm
    If negated Then
        Dim nLst As Collection
        Set nLst = qForm
        If nLst.Count < 2 Then Exit Sub
        CopyVariant target, nLst.Item(2)
    End If
    If IsTextTestForm(target) Then
        Dim tLst As Collection
        Set tLst = target
        VLA_Messages.RaiseMsg "datalog-text-test-in-query", "name", VLA_Identity.Fold(CStr(tLst.Item(1)))
    End If
    RefusePrologGoalForm target, definedNames
End Sub

' PROLOG's reserved set, less the words this engine reads itself (not, the
' comparisons < > >= = it shares, and the three text tests) - each name ->
' the family its hint comes from. tools/check_prolog_reserved_names.ps1's
' rule H holds this table to exactly that set.
Private Function PrologGoalFamilyFor(ByVal nm As String) As String
    Select Case nm
    Case "atom-length", "atom-concat", "sub-atom", "atom-number", "upcase-atom", "downcase-atom", "atomic-list-concat"
        PrologGoalFamilyFor = "text"
    Case "atom_length", "atom_concat", "sub_atom", "atom_number", "upcase_atom", "downcase_atom", "atomic_list_concat"
        PrologGoalFamilyFor = "text"
    Case "text_starts_with", "text_ends_with", "text_contains"
        PrologGoalFamilyFor = "text"
    Case "findall", "list", "length", "member", "nth", "append", "reverse", "sum-list", "sum_list"
        PrologGoalFamilyFor = "list"
    Case "if", "or", "!", "->", "\+"
        PrologGoalFamilyFor = "control"
    Case "=:=", "=\=", "=<", "\=", "\==", "==", "is"
        PrologGoalFamilyFor = "compare"
    Case "var?", "nonvar?", "atom?", "number?", "atomic?", "compound?", "callable?", "is-list?", "ground?", "whole?"
        PrologGoalFamilyFor = "types"
    Case "var", "nonvar", "atom", "number", "atomic", "compound", "callable", "is_list", "ground"
        PrologGoalFamilyFor = "types"
    Case "is-list", "is_list?", "whole", "integer?", "float?", "integer", "float", "between"
        PrologGoalFamilyFor = "types"
    Case "assert", "asserta", "assertz", "retract", "retractall", "abolish", "consult", "halt"
        PrologGoalFamilyFor = "impure"
    Case "write", "writeln", "print", "nl", "format", "writeq", "write_canonical", "write-canonical", "write_term", "write-term"
        PrologGoalFamilyFor = "impure"
    Case "read", "read_term", "read-term", "gensym", "get_time", "get-time"
        PrologGoalFamilyFor = "impure"
    Case "b_setval", "b-setval", "b_getval", "b-getval", "nb_setval", "nb-setval", "nb_getval", "nb-getval"
        PrologGoalFamilyFor = "impure"
    Case "random", "random_between", "random-between", "random_member", "random-member", "random_permutation", "random-permutation"
        PrologGoalFamilyFor = "impure"
    End Select
End Function

Private Function PrologGoalHintFor(ByVal family As String) As String
    Select Case family
    Case "text": PrologGoalHintFor = "DATALOG's own text tests are (text-starts-with Text Start), (text-ends-with Text End) and (text-contains Text Part), and (textjoin Result "", "" (pred ...)) joins a column's values into one cell"
    Case "list": PrologGoalHintFor = "DATALOG holds no lists - (count N (pred ...)), (sum S (pred ...)) and (textjoin Result "", "" (pred ...)) read a whole relation instead"
    Case "control": PrologGoalHintFor = "DATALOG has no if, or or cut - write one rule for each case, with (not ...) for its exceptions"
    Case "compare": PrologGoalHintFor = "DATALOG compares with < > <= >= = and <>, and computes a value with (let Z (+ X Y))"
    Case "types": PrologGoalHintFor = "DATALOG has no type tests and generates no ranges - a value compares as a number when both sides are numbers, and as text otherwise"
    Case "impure": PrologGoalHintFor = "a DATALOG formula answers only from its rules and tables, so it has nothing that changes them, prints, or reads the clock"
    End Select
End Function

Private Function TopHead(ByVal form As Variant) As String
    If Not IsList(form) Then VLA_Messages.RaiseMsg "datalog-top-form-not-a-list"
    Dim lst As Collection
    Set lst = form
    If lst.Count < 1 Then VLA_Messages.RaiseMsg "datalog-top-form-empty"
    Dim h As Variant
    NthInto h, lst, 1
    If IsObject(h) Then VLA_Messages.RaiseMsg "datalog-top-form-bad-head"
    TopHead = VLA_Identity.Fold(CStr(h))
End Function

' Every head variable must also appear in the rule's own body - the
' standard Datalog safety/range-restriction condition. Refused rather
' than silently producing an unbound (or infinite) result. Walks
' bodyItems in WRITTEN order, deliberately: a `not`'s own variables (and,
' as of DATALOG.2, a `count`/`sum`'s own GROUP-BY variables - whichever
' of its atom's variables are already bound) must already be bound by an
' EARLIER positive atom in the same body (not merely "somewhere" in the
' body) - the same left-to-right order EvalRuleBody itself evaluates in,
' so a safety pass that accepts a program is a guarantee the evaluator
' can actually satisfy, not just a necessary condition checked against
' the wrong order.
'
' Per body-item kind:
'   BI_POS   - every variable is bound (or re-bound, harmlessly) here.
'   BI_NOT   - every variable must ALREADY be bound; contributes none.
'   BI_COUNT - any mix is fine (bound = group key, unbound = counted,
'              wildcard-style); contributes exactly its own resultVar.
'   BI_SUM   - same as BI_COUNT, but EXACTLY ONE of its atom's variables
'              may be unbound (the value being summed) - refused
'              otherwise, since summing zero or several undesignated
'              columns has no defined meaning here.
' Both aggregate kinds also refuse a resultVar name that collides with
' an already-bound variable (datalog-aggregate-result-reused) - a
' silent double-binding would be a confusing way to fail later instead.
Private Sub CheckRuleSafety(ByVal headAtom As Collection, ByVal bodyItems As Collection)
    Dim boundVars As Object
    Set boundVars = VLA_Runtime.VlaDictNew()
    Dim bi As Variant
    For Each bi In bodyItems
        Dim item As Collection
        Set item = bi
        Dim atom As Collection
        Set atom = BodyItemAtom(item)
        Dim kind As Long
        kind = BodyItemKind(item)
        Select Case kind
        Case BI_NOT
            Dim ni As Long
            For ni = 1 To AtomArity(atom)
                Dim na As Collection
                Set na = AtomArgAt(atom, ni)
                If ArgIsVar(na) Then
                    If Not VLA_Runtime.VlaDictHas(boundVars, ArgText(na)) Then
                        VLA_Messages.RaiseMsg "datalog-negation-unsafe-variable", "predicate", AtomPred(atom), "var", ArgText(na)
                    End If
                End If
            Next ni
        Case BI_COUNT, BI_SUM, BI_JOIN
            Dim newVarsSeen As Object
            Set newVarsSeen = VLA_Runtime.VlaDictNew()
            Dim gi As Long
            For gi = 1 To AtomArity(atom)
                Dim ga As Collection
                Set ga = AtomArgAt(atom, gi)
                If ArgIsVar(ga) Then
                    If Not VLA_Runtime.VlaDictHas(boundVars, ArgText(ga)) Then
                        VLA_Runtime.VlaDictSet newVarsSeen, ArgText(ga), True
                    End If
                End If
            Next gi
            If kind = BI_SUM Then
                If VLA_Runtime.VlaDictKeys(newVarsSeen).Count <> 1 Then
                    VLA_Messages.RaiseMsg "datalog-sum-needs-one-value-variable", "predicate", AtomPred(atom), "count", VLA_Runtime.VlaDictKeys(newVarsSeen).Count
                End If
            ElseIf kind = BI_JOIN Then
                ' DATALOG.11: sum's rule, for the value textjoin joins.
                If VLA_Runtime.VlaDictKeys(newVarsSeen).Count <> 1 Then
                    VLA_Messages.RaiseMsg "datalog-textjoin-needs-one-value-variable", "predicate", AtomPred(atom), "count", VLA_Runtime.VlaDictKeys(newVarsSeen).Count
                End If
            End If
            Dim resultVar As String
            resultVar = BodyItemResultVar(item)
            If VLA_Runtime.VlaDictHas(boundVars, resultVar) Then
                VLA_Messages.RaiseMsg "datalog-aggregate-result-reused", "var", resultVar
            End If
            VLA_Runtime.VlaDictSet boundVars, resultVar, True
        Case BI_CMP, BI_LET, BI_TEXT
            ' DATALOG.11: a text test is held to this rule too.
            ' Same rule as BI_NOT, applied to a comparison/arithmetic
            ' built-in's own two operands: every variable must ALREADY
            ' be bound (a comparison/arithmetic built-in contributes no
            ' new binding of its own from its operands - only BI_LET's
            ' own separate resultVar, below, ever does). Written-order,
            ' the same walk the whole Sub already performs.
            Dim bvi As Long
            For bvi = 1 To AtomArity(atom)
                Dim bva As Collection
                Set bva = AtomArgAt(atom, bvi)
                If ArgIsVar(bva) Then
                    If Not VLA_Runtime.VlaDictHas(boundVars, ArgText(bva)) Then
                        VLA_Messages.RaiseMsg "datalog-builtin-unsafe-variable", "operator", AtomPred(atom), "var", ArgText(bva)
                    End If
                End If
            Next bvi
            If kind = BI_LET Then
                ' (let Z (op X Y)) binds its own brand-new Z, the same
                ' "refused if it collides with one already in scope"
                ' discipline BI_COUNT/BI_SUM's own resultVar already
                ' follows, above.
                Dim letResultVar As String
                letResultVar = BodyItemResultVar(item)
                If VLA_Runtime.VlaDictHas(boundVars, letResultVar) Then
                    VLA_Messages.RaiseMsg "datalog-let-result-reused", "var", letResultVar
                End If
                VLA_Runtime.VlaDictSet boundVars, letResultVar, True
            End If
        Case Else ' BI_POS
            Dim ai As Long
            For ai = 1 To AtomArity(atom)
                Dim a As Collection
                Set a = AtomArgAt(atom, ai)
                If ArgIsVar(a) Then VLA_Runtime.VlaDictSet boundVars, ArgText(a), True
            Next ai
        End Select
    Next bi
    Dim hi As Long
    For hi = 1 To AtomArity(headAtom)
        Dim ha As Collection
        Set ha = AtomArgAt(headAtom, hi)
        If ArgIsVar(ha) Then
            If Not VLA_Runtime.VlaDictHas(boundVars, ArgText(ha)) Then
                VLA_Messages.RaiseMsg "datalog-unsafe-head-variable", "predicate", AtomPred(headAtom), "var", ArgText(ha)
            End If
        End If
    Next hi
End Sub

' DATALOG.5's own deterministic, gensym-free anonymous variable name for
' a keyed atom's own UNMENTIONED column - derived ONLY from the atom's
' own written position within its rule's body (bodyItemIndex, exactly
' the `bi` loop index ParseProgram's own body-item loop already uses -
' no separate counter invented) and the column's own 1-based position
' in the target predicate's header - fully reproducible from the rule
' text alone, never a counter or random name (this project's own
' standing veto on gensym-style identifier invention). Deliberately
' UNIQUE PER ATOM OCCURRENCE, not per column alone: two different keyed
' atoms both omitting the SAME column - even against the same table,
' even within the same rule body - must never be silently joined on
' that column's own value; each occurrence gets its own fresh name, the
' same "fresh" an ordinary unbound positional variable already means.
' Starts with an uppercase letter (VLA_Datalog's own IsVariableAtom
' rule) so it re-enters ParseAtom/CheckRuleSafety/EvalRuleBody as an
' ordinary VARIABLE, not a constant, indistinguishable from one a user
' typed by hand.
Private Function AnonymousColumnVarName(ByVal bodyItemIndex As Long, ByVal colIndex As Long) As String
    AnonymousColumnVarName = "VlaAnonB" & bodyItemIndex & "C" & colIndex
End Function

' Comma-joined ORIGINAL (unfolded) column names, for datalog-unknown-
' column's own teaching-refusal wording ("its own columns are: ...") -
' mirrors sql-unknown-column's shape (BETA_ROADMAP.md's own DATALOG.5
' words) without literally reusing its id (SD-9: ids are never reused).
Private Function JoinOriginalNames(ByVal headerPairs As Collection) As String
    Dim r As String
    Dim j As Long
    For j = 1 To headerPairs.Count
        Dim hp As Collection
        Set hp = headerPairs.Item(j)
        If j > 1 Then r = r & ", "
        r = r & CStr(hp.Item(2))
    Next j
    JoinOriginalNames = r
End Function

' DATALOG.5's own desugaring: recognizes a rule-body atom whose
' arguments are ALL (header var-or-const) pairs - a 2-element list,
' first element a bare token (the column name), second element itself
' never a list (the value: a variable or a constant) - and rewrites the
' whole atom into the exact positional form it stands for, resolved
' against headerMap's own predicate-name -> VLA_Relation.RangeColumnNames'
' own (folded, original) pair Collection. Returns atomForm UNTOUCHED
' whenever it is already fully positional (no argument is a list) - the
' overwhelmingly common case, and every prior DATALOG.x item's own only
' case.
'
' Classification, once, over every argument:
'   - no argument is a list             -> unchanged (ordinary atom).
'   - EVERY argument is a well-formed
'     (header value) pair               -> a genuine keyed atom, resolved.
'   - a mix of list and non-list args   -> datalog-atom-mixed-keying.
'   - every argument is a LIST, but at least one fails the strict
'     2-element (bare, bare) pair shape - left UNTOUCHED, deliberately:
'     this function invents no second way to say "not a valid form
'     here" - ParseAtom's own pre-existing "no compound-term nesting"
'     check (datalog-compound-term) already refuses it correctly the
'     moment it walks that argument itself, including the one case this
'     item's own roadmap specifically calls out: a keyed pair whose OWN
'     value position is itself a nested compound term, e.g.
'     (salary (foo X)) - NOT silently accepted through this new opening.
'
' Called only for a body item whose atom stands for a real predicate
' reference (BI_POS/BI_NOT/BI_COUNT/BI_SUM's own source atom) - never
' BI_CMP/BI_LET's synthetic operator form (ParseProgram's own call site
' gates this), so an operand list like (> (a b) X) still reaches
' ParseAtom untouched and is refused as a compound term, not
' misdiagnosed as "mixed keying".
'
' DATALOG.8: definedNames (CollectDefinedNames) tells a keyed atom over a
' name nothing defines - refused as undefined - from one over a defined
' relation that has no headers, which is refused as needing them.
Private Function DesugarBodyAtomForm(ByVal bodyItemIndex As Long, ByVal atomForm As Variant, ByVal headerMap As Object, ByVal definedNames As Object) As Variant
    Dim result As Variant
    CopyVariant result, atomForm

    If IsList(atomForm) Then
        Dim lst As Collection
        Set lst = atomForm
        If lst.Count >= 2 Then
            Dim anyList As Boolean, anyBare As Boolean, allValidPairs As Boolean
            allValidPairs = True
            Dim i As Long
            For i = 2 To lst.Count
                Dim raw As Variant
                NthInto raw, lst, i
                If IsObject(raw) Then
                    anyList = True
                    Dim pairLst As Collection
                    Set pairLst = raw
                    If pairLst.Count <> 2 Then
                        allValidPairs = False
                    Else
                        Dim headerRaw As Variant, valueRaw As Variant
                        NthInto headerRaw, pairLst, 1
                        NthInto valueRaw, pairLst, 2
                        If IsObject(headerRaw) Or IsObject(valueRaw) Then allValidPairs = False
                    End If
                Else
                    anyBare = True
                End If
            Next i

            If anyList Then
                Dim predRaw As Variant
                NthInto predRaw, lst, 1
                If Not IsObject(predRaw) Then
                    Dim predFolded As String
                    predFolded = VLA_Identity.Fold(CStr(predRaw))
                    If anyBare Then
                        VLA_Messages.RaiseMsg "datalog-atom-mixed-keying", "predicate", predFolded
                    ElseIf allValidPairs Then
                        If Not VLA_Runtime.VlaDictHas(headerMap, predFolded) Then
                            ' DATALOG.8: a name nothing defines is a
                            ' misspelling, not a relation without headers -
                            ' said first, so the header text never blames
                            ' the wrong thing.
                            If Not VLA_Runtime.VlaDictHas(definedNames, predFolded) Then
                                ' OPTIMIZE.1's follow-up: definedNames,
                                ' not relations - it is what this scope
                                ' has, and CollectDefinedNames builds it
                                ' table arguments FIRST too, so the
                                ' sentence's own claim about the order
                                ' holds here as well.
                                VLA_Messages.RaiseMsg "datalog-unknown-predicate", "predicate", predFolded, _
                                    "defined", DefinedNamesSentence(definedNames)
                            End If
                            VLA_Messages.RaiseMsg "datalog-keyed-atom-needs-header", "predicate", predFolded
                        End If
                        Dim headerPairs As Collection
                        Set headerPairs = VLA_Runtime.VlaDictGet(headerMap, predFolded)
                        Dim arity As Long
                        arity = headerPairs.Count
                        Dim slots() As Variant
                        ReDim slots(1 To arity)
                        Dim filled() As Boolean
                        ReDim filled(1 To arity)

                        For i = 2 To lst.Count
                            Dim pRaw As Variant
                            NthInto pRaw, lst, i
                            Dim pLst As Collection
                            Set pLst = pRaw
                            Dim hRaw As Variant, vRaw As Variant
                            NthInto hRaw, pLst, 1
                            NthInto vRaw, pLst, 2
                            Dim hText As String
                            hText = CStr(hRaw)
                            Dim hFolded As String
                            hFolded = VLA_Identity.Fold(hText)
                            Dim pos As Long
                            pos = 0
                            Dim j As Long
                            For j = 1 To headerPairs.Count
                                Dim hpPair As Collection
                                Set hpPair = headerPairs.Item(j)
                                If StrComp(CStr(hpPair.Item(1)), hFolded, vbBinaryCompare) = 0 Then
                                    pos = j
                                    Exit For
                                End If
                            Next j
                            If pos = 0 Then
                                VLA_Messages.RaiseMsg "datalog-unknown-column", "predicate", predFolded, "column", hText, "columns", JoinOriginalNames(headerPairs)
                            End If
                            If filled(pos) Then
                                VLA_Messages.RaiseMsg "datalog-keyed-column-repeated", "predicate", predFolded, "column", hText
                            End If
                            filled(pos) = True
                            CopyVariant slots(pos), vRaw
                        Next i

                        Dim outLst As New Collection
                        outLst.Add predRaw
                        For j = 1 To arity
                            If filled(j) Then
                                outLst.Add slots(j)
                            Else
                                outLst.Add AnonymousColumnVarName(bodyItemIndex, j)
                            End If
                        Next j
                        CopyVariant result, outLst
                    End If
                    ' Else: every argument is list-shaped, none of them
                    ' bare, but at least one fails the strict pair shape
                    ' - left as the default passthrough (result already
                    ' set to atomForm, above); ParseAtom's own existing
                    ' compound-term check refuses the malformed argument.
                End If
            End If
        End If
    End If

    ' Same Set-vs-Let care as Nth/NthInto's own bodies (this module's
    ' own top-of-file precedent) - result may hold an object (the
    ' unchanged passthrough, or a freshly-built desugared Collection)
    ' or a non-object (only if atomForm itself was never a list to
    ' begin with); a bare `DesugarBodyAtomForm = result` on an object
    ' value would invoke ITS OWN default member instead of returning
    ' the reference.
    If IsObject(result) Then
        Set DesugarBodyAtomForm = result
    Else
        DesugarBodyAtomForm = result
    End If
End Function

' DATALOG.8: the predicate names a program defines - its table arguments
' (relations' keys) and the head predicate of every (fact ...) and (rule
' ...) form - collected from the reader's forms before ParseProgram checks
' any of them. It never refuses: a form too malformed to name anything is
' skipped here and refused by ParseProgram itself, in its own order. A name
' is unquoted and folded exactly as ParseAtom does it (AtomText strips one
' leading quote mark), so a keyed atom and the form that defines its
' predicate agree about the spelling.
Private Function CollectDefinedNames(ByVal forms As Collection, ByVal relations As Object) As Object
    Dim defined As Object
    Set defined = VLA_Runtime.VlaDictNew()
    Dim k As Variant
    For Each k In VLA_Runtime.VlaDictKeys(relations)
        VLA_Runtime.VlaDictSet defined, CStr(k), True
    Next k
    Dim f As Variant
    For Each f In forms
        If IsList(f) Then
            Dim lst As Collection
            Set lst = f
            If lst.Count >= 2 Then
                If Not IsObject(lst.Item(1)) Then
                    Dim formHead As String
                    formHead = VLA_Identity.Fold(CStr(lst.Item(1)))
                    If formHead = "fact" Or formHead = "rule" Then
                        If IsObject(lst.Item(2)) Then
                            Dim atomLst As Collection
                            Set atomLst = lst.Item(2)
                            If atomLst.Count >= 1 Then
                                If Not IsObject(atomLst.Item(1)) Then
                                    Dim nm As String
                                    nm = CStr(atomLst.Item(1))
                                    If Left$(nm, 1) = Chr$(34) Then nm = Mid$(nm, 2)
                                    VLA_Runtime.VlaDictSet defined, VLA_Identity.Fold(nm), True
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next f
    Set CollectDefinedNames = defined
End Function

' Parses rulesText into facts (a Collection of ground atoms), rules (a
' Collection of 2-item Collections: headAtom, bodyAtoms), and the one
' required query predicate name. DATALOG.8: relations is the table
' arguments, read here only for their names (CollectDefinedNames).
' DATALOG.9: queryAtom is the query's atom when the query is one fact
' written out whole (ParseGroundQueryAtom), and Nothing for a query by name.
' DATALOG.10: queryNegated is True when that atom was written under (not ...)
' (ParseNegatedQueryAtom), and DatalogRun then answers its match inverted.
' OPTIMIZE.2: takes the FORMS, not the text. The one line that read
' them (VLA.VlaReadForms) moved up to DatalogRun, so that a caller which
' built a program rather than parsing one - OPTIMIZE.2's constraint
' rewriting - enters here with the identical objects the reader would
' have produced, and no serialiser sits in between.
Private Sub ParseProgram(ByVal forms As Collection, ByRef facts As Collection, ByRef rules As Collection, ByRef queryName As String, ByRef headless As Boolean, ByVal headerMap As Object, ByVal relations As Object, ByRef queryAtom As Collection, ByRef queryNegated As Boolean)
    Set facts = New Collection
    Set rules = New Collection
    queryName = ""
    headless = False
    Set queryAtom = Nothing
    queryNegated = False
    ' TER-8: text with no form - empty, only whitespace or only comments, most
    ' often a formula reading a blank cell - is refused by name. Until TER-8
    ' the reader raised VBA's own "Subscript out of range" here.
    If forms.Count = 0 Then VLA_Messages.RaiseMsg "datalog-rules-empty"
    ' DATALOG.8: every name this program defines, before any form is
    ' checked - a keyed atom may read a relation a later form defines.
    Dim definedNames As Object
    Set definedNames = CollectDefinedNames(forms, relations)
    Dim queryCount As Long
    Dim f As Variant
    For Each f In forms
        Dim lst As Collection
        Set lst = f
        Dim head As String
        head = TopHead(f)
        Select Case head
        Case "fact"
            If lst.Count <> 2 Then VLA_Messages.RaiseMsg "datalog-fact-bad-shape"
            Dim factAtom As Collection
            Set factAtom = ParseAtom(Nth(lst, 2), "a fact")
            RefuseTextTestName AtomPred(factAtom)
            Dim ai As Long
            For ai = 1 To AtomArity(factAtom)
                If ArgIsVar(AtomArgAt(factAtom, ai)) Then
                    VLA_Messages.RaiseMsg "datalog-fact-has-variable", "predicate", AtomPred(factAtom), "arg", ArgText(AtomArgAt(factAtom, ai))
                End If
            Next ai
            facts.Add factAtom
        Case "rule"
            If lst.Count < 3 Then VLA_Messages.RaiseMsg "datalog-rule-needs-body"
            Dim headAtom As Collection
            Set headAtom = ParseAtom(Nth(lst, 2), "a rule head")
            RefuseTextTestName AtomPred(headAtom)
            ' Same `As New`-in-a-loop trap as ParseAtom's own rec: this
            ' whole Case sits inside the For Each f In forms loop, so a
            ' SECOND (rule ...) form in one program would find
            ' bodyAtoms/ruleRec already non-Nothing from the first
            ' rule and silently append onto (and share) that rule's
            ' own objects instead of starting fresh - live-caught: a
            ' two-rule program derived nothing at all, because the
            ' second rule's own body had been merged onto the first's.
            Dim bodyAtoms As Collection
            Set bodyAtoms = New Collection
            Dim bi As Long
            For bi = 3 To lst.Count
                Dim bodyForm As Variant
                NthInto bodyForm, lst, bi
                Dim kind As Long
                kind = BI_POS
                Dim resultVarName As String
                resultVarName = ""
                ' DATALOG.11: a textjoin's separator, or "not" for a negated text
                ' test - reset every pass, since a Dim inside a loop is not.
                Dim bodyExtra As String
                bodyExtra = ""
                ' DATALOG.11: a bare word here - cut, or nl - may be PROLOG's.
                If Not IsObject(bodyForm) Then RefusePrologGoal CStr(bodyForm), definedNames
                Dim atomForm As Variant
                CopyVariant atomForm, bodyForm
                ' (not (pred ...)) / (count Var (pred ...)) / (sum Var
                ' (pred ...)) / (let Var (op X Y)) / (op X Y) - detected
                ' the same way TopHead reads a top-level form's own head
                ' symbol (VLA_Identity.Fold, so NOT/Not/not and COUNT/
                ' Count/count etc. all match - a no-op for the operator
                ' symbols below, none of which contain a letter to fold),
                ' but scoped to exactly these wrapper shapes rather than
                ' reusing TopHead itself, which would wrongly demand a
                ' (fact ...)/(rule ...)/(query ...) head here instead. A
                ' plain atom whose own predicate happens to be named
                ' "not"/"count"/"sum"/"let" or one of the six comparison
                ' operators is not reachable here - the same reserved-
                ' word tradeoff fact/rule/query/headless already make at
                ' the top level.
                If IsList(bodyForm) Then
                    Dim bLst As Collection
                    Set bLst = bodyForm
                    If bLst.Count >= 1 Then
                        Dim wrapperRaw As Variant
                        NthInto wrapperRaw, bLst, 1
                        If Not IsObject(wrapperRaw) Then
                            Dim wrapperWord As String
                            wrapperWord = VLA_Identity.Fold(CStr(wrapperRaw))
                            Select Case wrapperWord
                            Case "not"
                                If bLst.Count <> 2 Then VLA_Messages.RaiseMsg "datalog-not-bad-shape"
                                kind = BI_NOT
                                NthInto atomForm, bLst, 2
                                ' DATALOG.11: a text test under not stays a text test,
                                ' answered inverted - PROLOG reads the same clause so.
                                If IsTextTestForm(atomForm) Then
                                    kind = BI_TEXT
                                    bodyExtra = "not"
                                Else
                                    RefusePrologGoalForm atomForm, definedNames
                                End If
                            Case "count", "sum"
                                If bLst.Count <> 3 Then VLA_Messages.RaiseMsg "datalog-aggregate-bad-shape", "form", wrapperWord
                                Dim rvRaw As Variant
                                NthInto rvRaw, bLst, 2
                                If IsObject(rvRaw) Then
                                    VLA_Messages.RaiseMsg "datalog-aggregate-result-not-a-variable", "form", wrapperWord
                                End If
                                If Not IsVariableAtom(rvRaw) Then
                                    VLA_Messages.RaiseMsg "datalog-aggregate-result-not-a-variable", "form", wrapperWord
                                End If
                                resultVarName = AtomText(rvRaw, "an aggregate's own result variable")
                                If wrapperWord = "count" Then kind = BI_COUNT Else kind = BI_SUM
                                NthInto atomForm, bLst, 3
                                RefusePrologGoalForm atomForm, definedNames
                            Case "let"
                                ' (let Z (+ X Y)) - DATALOG.4's own
                                ' arithmetic binding form. Same shape as
                                ' count/sum's own (Var, source-form) pair
                                ' above (a result variable, then a nested
                                ' form to parse as an atom), so the same
                                ' two checks apply; kept as its own Case
                                ' (rather than folded into "count", "sum"
                                ' above) so a malformed (let ...) gets its
                                ' own wording, not "aggregate", which
                                ' would misname the problem.
                                If bLst.Count <> 3 Then VLA_Messages.RaiseMsg "datalog-let-bad-shape"
                                Dim letRvRaw As Variant
                                NthInto letRvRaw, bLst, 2
                                If IsObject(letRvRaw) Then
                                    VLA_Messages.RaiseMsg "datalog-let-result-not-a-variable"
                                End If
                                If Not IsVariableAtom(letRvRaw) Then
                                    VLA_Messages.RaiseMsg "datalog-let-result-not-a-variable"
                                End If
                                resultVarName = AtomText(letRvRaw, "a let's own result variable")
                                kind = BI_LET
                                NthInto atomForm, bLst, 3
                            Case ">", "<", "<=", ">=", "=", "<>"
                                ' (op X Y) - DATALOG.4's own comparison
                                ' filter. atomForm already defaults to a
                                ' COPY of the whole bodyForm (set above,
                                ' before this Select Case ever runs) - a
                                ' comparison IS the whole (op left right)
                                ' form, parsed as an atom whose own
                                ' "predicate" is the operator symbol and
                                ' whose two "args" are its operands, so no
                                ' NthInto override is needed here, unlike
                                ' every other wrapper case above.
                                kind = BI_CMP
                            Case "text-starts-with", "text-ends-with", "text-contains"
                                ' DATALOG.11: a text test - the whole form is the atom, its
                                ' two operands the args, exactly as a comparison is read.
                                kind = BI_TEXT
                            Case "textjoin"
                                ' DATALOG.11: (textjoin Result Separator (pred ...)) - count's
                                ' shape with the separator between, TEXTJOIN's order.
                                If bLst.Count <> 4 Then VLA_Messages.RaiseMsg "datalog-textjoin-bad-shape"
                                Dim joinRvRaw As Variant
                                NthInto joinRvRaw, bLst, 2
                                If IsObject(joinRvRaw) Then VLA_Messages.RaiseMsg "datalog-aggregate-result-not-a-variable", "form", "textjoin"
                                If Not IsVariableAtom(joinRvRaw) Then VLA_Messages.RaiseMsg "datalog-aggregate-result-not-a-variable", "form", "textjoin"
                                resultVarName = AtomText(joinRvRaw, "an aggregate's own result variable")
                                Dim joinSepRaw As Variant
                                NthInto joinSepRaw, bLst, 3
                                If IsObject(joinSepRaw) Then VLA_Messages.RaiseMsg "datalog-textjoin-separator-not-text"
                                If IsVariableAtom(joinSepRaw) Then VLA_Messages.RaiseMsg "datalog-textjoin-separator-not-text"
                                bodyExtra = AtomText(joinSepRaw, "a textjoin's separator")
                                kind = BI_JOIN
                                NthInto atomForm, bLst, 4
                                RefusePrologGoalForm atomForm, definedNames
                            Case Else
                                ' DATALOG.11: a word PROLOG solves, which this program never
                                ' defines, is refused as PROLOG's here - before keyed
                                ' desugaring or the nesting check can name the wrong thing.
                                RefusePrologGoal wrapperWord, definedNames
                            End Select
                        End If
                    End If
                End If
                If kind <> BI_CMP And kind <> BI_LET And kind <> BI_TEXT Then
                    ' DATALOG.5: a keyed atom is only ever a real
                    ' predicate reference - BI_POS's own atom, BI_NOT's
                    ' negated atom, or BI_COUNT/BI_SUM's own source atom
                    ' - never BI_CMP/BI_LET's synthetic operator form,
                    ' whose two "args" are plain operands, not a real
                    ' predicate's own columns. Desugars BEFORE ParseAtom
                    ' ever sees the form, so a keyed atom's own
                    ' anonymous/resolved columns reach ParseAtom (and
                    ' everything downstream of it - CheckRuleSafety,
                    ' EvalRuleBody) as a perfectly ordinary positional
                    ' atom, needing no new case anywhere else in this
                    ' module.
                    CopyVariant atomForm, DesugarBodyAtomForm(bi, atomForm, headerMap, definedNames)
                End If
                Dim biAtom As Collection
                Set biAtom = ParseAtom(atomForm, "a rule body")
                If kind = BI_CMP Then
                    ' A COMPARISON is still exactly two operands - all six
                    ' of </<=/>/>=/=/<> are binary and none of PROLOG.17's
                    ' widening touches them. ParseAtom alone only enforces
                    ' "at least one", so the exact count is checked here.
                    If AtomArity(biAtom) <> 2 Then
                        VLA_Messages.RaiseMsg "datalog-builtin-needs-two-operands", "operator", AtomPred(biAtom), "count", AtomArity(biAtom), "expected", "two operands", "example", "(> X 50000) or (+ X Y)"
                    End If
                ElseIf kind = BI_TEXT Then
                    ' DATALOG.11: a text test is two operands too - the text, then the
                    ' start, end or part it is tested for.
                    If AtomArity(biAtom) <> 2 Then
                        VLA_Messages.RaiseMsg "datalog-builtin-needs-two-operands", "operator", AtomPred(biAtom), "count", AtomArity(biAtom), "expected", "two operands", "example", "(" & AtomPred(biAtom) & " Code ""GL-4"")"
                    End If
                ElseIf kind = BI_LET Then
                    ' PROLOG.17: the operator set is no longer written
                    ' here. VLA_Relation.ArithOpArity is asked instead -
                    ' the SAME table PROLOG asks and the same one
                    ' ComputeArithmetic's own Case arms are checked
                    ' against - so DATALOG cannot drift into recognizing a
                    ' different set of operators from the substrate that
                    ' computes them. Refused by name, never guessed, the
                    ' identical discipline datalog-compound-term already
                    ' established for this whole engine.
                    '
                    ' ARITY COMES FROM THE OPERATOR, not from the shape:
                    ' this arm used to share the flat "exactly two" test
                    ' above with BI_CMP, which is why (let Z (abs X)) was
                    ' unwritable rather than merely unimplemented.
                    Dim wantArgsLet As Long
                    wantArgsLet = VLA_Relation.ArithOpArity(AtomPred(biAtom))
                    If wantArgsLet = 0 Then
                        VLA_Messages.RaiseMsg "datalog-unknown-arithmetic-operator", "operator", AtomPred(biAtom)
                    End If
                    If AtomArity(biAtom) <> wantArgsLet Then
                        VLA_Messages.RaiseMsg "datalog-builtin-needs-two-operands", "operator", AtomPred(biAtom), "count", AtomArity(biAtom), "expected", ArithArityWordsFor(wantArgsLet), "example", ArithArityExampleFor(wantArgsLet)
                    End If
                End If
                bodyAtoms.Add MakeBodyItem(kind, biAtom, resultVarName, bodyExtra)
            Next bi
            CheckRuleSafety headAtom, bodyAtoms
            Dim ruleRec As Collection
            Set ruleRec = New Collection
            ruleRec.Add headAtom
            ruleRec.Add bodyAtoms
            rules.Add ruleRec
        Case "query"
            If lst.Count <> 2 Then VLA_Messages.RaiseMsg "datalog-query-bad-shape"
            Dim qRaw As Variant
            NthInto qRaw, lst, 2
            queryCount = queryCount + 1
            If IsObject(qRaw) Then
                ' DATALOG.9: one fact written out whole, answered TRUE or
                ' FALSE - the module header has the shape and why no wider.
                ' DATALOG.10: or one atom under (not ...), which may hold
                ' blanks and answers TRUE when nothing matches.
                If IsNegatedQueryForm(qRaw) Then
                    queryNegated = True
                    RefuseQueryGoal qRaw, True, definedNames
                    Set queryAtom = ParseNegatedQueryAtom(qRaw)
                Else
                    RefuseQueryGoal qRaw, False, definedNames
                    Set queryAtom = ParseGroundQueryAtom(qRaw)
                End If
                queryName = AtomPred(queryAtom)
            Else
                queryName = VLA_Identity.Fold(AtomText(qRaw, "a query"))
            End If
        Case "headless"
            ' Opt-in, per-program, not a formula argument: ParamArray
            ' tables() must be DATALOG's own last parameter (a hard VBA
            ' rule), so a literal third argument would sit BETWEEN
            ' rulesText and the table arguments - every table-bearing
            ' formula would need a filler comma just to reach past it.
            ' A rules-text directive costs nothing for anyone not using
            ' it and needs no comma-skipping for anyone who is.
            If lst.Count <> 1 Then VLA_Messages.RaiseMsg "datalog-headless-bad-shape"
            headless = True
        Case Else
            VLA_Messages.RaiseMsg "datalog-unknown-top-form", "head", head
        End Select
    Next f
    If queryCount = 0 Then VLA_Messages.RaiseMsg "datalog-query-missing"
    If queryCount > 1 Then VLA_Messages.RaiseMsg "datalog-query-ambiguous", "count", queryCount
    ' DATALOG.9: checked once every form is read, since (headless) may be
    ' written on either side of the query it contradicts.
    If headless And Not queryAtom Is Nothing Then
        VLA_Messages.RaiseMsg "datalog-query-headless-answer", "predicate", AtomPred(queryAtom)
    End If
End Sub

' DATALOG.9: the query's atom, when the query is one fact written out whole.
' A keyed shape is refused first, because its (column value) pairs would
' otherwise be refused as nesting, which blames the wrong thing; then every
' argument must be a constant (the module header has why). ParseAtom refuses
' the rest in its own words - a nested form, a name that is not a word, an
' atom with no arguments. A wrapper word (not, count, sum, let) is never read
' as a keyed table: (query (count N (p X))) is nesting, and says so. A query
' under (not ...) never reaches here (DATALOG.10, ParseNegatedQueryAtom).
Private Function ParseGroundQueryAtom(ByVal qForm As Variant) As Collection
    RefuseKeyedQueryAtom qForm
    Dim atom As Collection
    Set atom = ParseAtom(qForm, "a query")
    Dim ai As Long
    For ai = 1 To AtomArity(atom)
        If ArgIsVar(AtomArgAt(atom, ai)) Then
            VLA_Messages.RaiseMsg "datalog-query-atom-has-variable", "predicate", AtomPred(atom), "var", ArgText(AtomArgAt(atom, ai))
        End If
    Next ai
    Set ParseGroundQueryAtom = atom
End Function

' The keyed-shape check both query atoms make first - DATALOG.9's, moved here
' unchanged when DATALOG.10 gave it a second caller. A (column value) pair in
' every argument place is a keyed atom, refused as keyed rather than as
' nesting; a wrapper word (not, count, sum, let) is never read as a keyed
' table; and a form that is not a list is left to ParseAtom's own words.
Private Sub RefuseKeyedQueryAtom(ByVal qForm As Variant)
    If Not IsList(qForm) Then Exit Sub
    Dim lst As Collection
    Set lst = qForm
    If lst.Count >= 2 Then
        Dim predRaw As Variant
        NthInto predRaw, lst, 1
        If Not IsObject(predRaw) Then
            Dim predFolded As String
            predFolded = VLA_Identity.Fold(AtomText(predRaw, "a query"))
            Dim allPairs As Boolean
            allPairs = True
            Select Case predFolded
            Case "not", "count", "sum", "let"
                allPairs = False
            End Select
            Dim i As Long
            For i = 2 To lst.Count
                Dim raw As Variant
                NthInto raw, lst, i
                If IsObject(raw) Then
                    Dim pairLst As Collection
                    Set pairLst = raw
                    If pairLst.Count <> 2 Then
                        allPairs = False
                    ElseIf IsObject(pairLst.Item(1)) Or IsObject(pairLst.Item(2)) Then
                        allPairs = False
                    End If
                Else
                    allPairs = False
                End If
            Next i
            If allPairs Then
                VLA_Messages.RaiseMsg "datalog-query-keyed-atom", "predicate", predFolded
            End If
        End If
    End If
End Sub

' DATALOG.10: is the query form (not ...)? Read the way ParseProgram reads a
' rule body's wrapper word - the bare head, folded - so a quoted "not" is a
' name, never the wrapper.
Private Function IsNegatedQueryForm(ByVal qForm As Variant) As Boolean
    Dim lst As Collection
    Set lst = qForm
    If lst.Count < 1 Then Exit Function
    Dim headRaw As Variant
    NthInto headRaw, lst, 1
    If IsObject(headRaw) Then Exit Function
    IsNegatedQueryForm = (VLA_Identity.Fold(CStr(headRaw)) = "not")
End Function

' DATALOG.10: the atom under (query (not ...)). One predicate form, which may
' hold blanks - the module header has why a blank is safe here. Each shape
' that is not one atom refuses in words that already say it: (not) and (not a
' b) as a rule body's not does, (not p) through ParseAtom, a keyed atom as
' DATALOG.9's ground atom is, and (not (not ...)) as nesting.
Private Function ParseNegatedQueryAtom(ByVal qForm As Variant) As Collection
    Dim lst As Collection
    Set lst = qForm
    If lst.Count <> 2 Then VLA_Messages.RaiseMsg "datalog-not-bad-shape"
    Dim inner As Variant
    NthInto inner, lst, 2
    RefuseKeyedQueryAtom inner
    Set ParseNegatedQueryAtom = ParseAtom(inner, "a query")
End Function

Private Sub RecordArity(ByVal predArityDict As Object, ByVal predName As String, ByVal arity As Long)
    If VLA_Runtime.VlaDictHas(predArityDict, predName) Then
        Dim prev As Long
        prev = VLA_Runtime.VlaDictGet(predArityDict, predName)
        If prev <> arity Then
            VLA_Messages.RaiseMsg "datalog-arity-mismatch", "predicate", predName, "a", prev, "b", arity
        End If
    Else
        VLA_Runtime.VlaDictSet predArityDict, predName, arity
    End If
End Sub

Private Function GetOrCreateRelation(ByVal relations As Object, ByVal predName As String, ByVal arity As Long) As Collection
    If VLA_Runtime.VlaDictHas(relations, predName) Then
        Set GetOrCreateRelation = VLA_Runtime.VlaDictGet(relations, predName)
    Else
        Dim rel As Collection
        Set rel = VLA_Relation.RelNew(arity)
        VLA_Runtime.VlaDictSet relations, predName, rel
        Set GetOrCreateRelation = rel
    End If
End Function

' Filters rel down to tuples consistent with atom's own constants and
' within-atom repeated variables (e.g. (edge X X), (reports_to Y "bob")) -
' unification-lite, since no compound terms exist to unify structurally.
' RelJoin itself knows nothing about constants or repeats; this is
' where a single atom's own shape actually gets resolved, before it
' ever reaches the cross-atom join.
' DATALOG.14: the checks an atom imposes, worked out ONCE per atom instead
' of once per tuple. The old body built a fresh Scripting.Dictionary for
' every tuple it tested, to answer a question that depends only on the
' atom's own shape - measured at 0.157 ms a call (DATALOG.12 pass 2), and
' the largest single term left in the engine after DATALOG.13 removed the
' TypeName guard. A closure over a hundred-link chain paid it about 21,000
' times, which is 3.3s of the 4.125s that pass measured.
'
' The plan is three parallel arrays in ATOM POSITION ORDER, so this walks
' the positions in exactly the order the dictionary version did and stops
' at the same one:
'   pos(i)  - the 1-based argument position to test
'   cmp(i)  - 0 to compare against a constant, otherwise the position whose
'             value this one must equal (a repeated variable's first use)
'   txt(i)  - the constant's text when cmp(i) = 0, "" otherwise
' A position holding a variable's FIRST occurrence imposes nothing and is
' absent from all three. An atom with no entries at all - every argument a
' distinct free variable, which is what the grammar's own closure rule
' writes - constrains NOTHING, and FilterAtomRelation below hands the
' relation straight back rather than copying it tuple by tuple.
'
' Built with VlaDictNew and VlaDictHas/Set, the same wrappers the per-tuple
' version used, so "the same variable twice" keeps its exact former
' meaning on both hosts - a Scripting.Dictionary at vbTextCompare here, a
' folded-key Collection on a host without the Scripting runtime - rather
' than being re-derived from StrComp and argued to be equivalent.
Private Function BuildAtomPlan(ByVal args As Collection) As Collection
    Dim n As Long
    n = args.Count
    Dim pos() As Long, cmp() As Long
    Dim txt() As String
    ReDim pos(1 To n + 1)
    ReDim cmp(1 To n + 1)
    ReDim txt(1 To n + 1)
    Dim used As Long
    used = 0

    Dim seen As Object
    Set seen = VLA_Runtime.VlaDictNew()
    Dim i As Long
    For i = 1 To n
        Dim a As Collection
        Set a = args.Item(i)
        If CBool(a.Item(1)) Then
            Dim nm As String
            nm = a.Item(2)
            If VLA_Runtime.VlaDictHas(seen, nm) Then
                used = used + 1
                pos(used) = i
                cmp(used) = CLng(VLA_Runtime.VlaDictGet(seen, nm))
                txt(used) = vbNullString
            Else
                VLA_Runtime.VlaDictSet seen, nm, i
            End If
        Else
            used = used + 1
            pos(used) = i
            cmp(used) = 0
            txt(used) = a.Item(2)
        End If
    Next i

    Dim plan As New Collection
    plan.Add used                       ' Item(1): how many checks, 0 = constrains nothing
    plan.Add pos                        ' Item(2)
    plan.Add cmp                        ' Item(3)
    plan.Add txt                        ' Item(4)
    Set BuildAtomPlan = plan
End Function

Private Function AtomPlan(ByVal atom As Collection) As Collection
    Set AtomPlan = atom.Item(3)
End Function

' ComputeAggregateGroups' own plan, in the same three arrays, with the one
' rule that differs: a variable ALREADY bound in colOf selects which group a
' tuple belongs to and is never a filter, so it imposes nothing here where
' the atom plan would have treated its repeat as a check. valuePos comes
' back by reference - the last position holding a not-yet-bound variable's
' first use, which for BI_SUM and BI_JOIN is the value being aggregated
' (CheckRuleSafety guarantees there is exactly one) and for BI_COUNT is
' unused.
Private Function BuildAggregatePlan(ByVal atom As Collection, ByVal colOf As Object, _
                                     ByVal kind As Long, ByRef valuePos As Long) As Collection
    Dim n As Long
    n = AtomArity(atom)
    Dim pos() As Long, cmp() As Long
    Dim txt() As String
    ReDim pos(1 To n + 1)
    ReDim cmp(1 To n + 1)
    ReDim txt(1 To n + 1)
    Dim used As Long
    used = 0
    valuePos = 0

    Dim seenLocal As Object
    Set seenLocal = VLA_Runtime.VlaDictNew()
    Dim i As Long
    For i = 1 To n
        Dim a As Collection
        Set a = AtomArgAt(atom, i)
        If ArgIsVar(a) Then
            Dim nm As String
            nm = ArgText(a)
            If Not VLA_Runtime.VlaDictHas(colOf, nm) Then
                If VLA_Runtime.VlaDictHas(seenLocal, nm) Then
                    used = used + 1
                    pos(used) = i
                    cmp(used) = CLng(VLA_Runtime.VlaDictGet(seenLocal, nm))
                    txt(used) = vbNullString
                Else
                    VLA_Runtime.VlaDictSet seenLocal, nm, i
                    If kind = BI_SUM Or kind = BI_JOIN Then valuePos = i
                End If
            End If
        Else
            used = used + 1
            pos(used) = i
            cmp(used) = 0
            txt(used) = ArgText(a)
        End If
    Next i

    Dim plan As New Collection
    plan.Add used
    plan.Add pos
    plan.Add cmp
    plan.Add txt
    Set BuildAggregatePlan = plan
End Function

Private Function AtomPlanConstrains(ByVal atom As Collection) As Boolean
    AtomPlanConstrains = (CLng(AtomPlan(atom).Item(1)) > 0)
End Function

' Filters rel down to tuples consistent with atom's own constants and
' within-atom repeated variables (e.g. (edge X X), (reports_to Y "bob")) -
' unification-lite, since no compound terms exist to unify structurally.
' RelJoin itself knows nothing about constants or repeats; this is
' where a single atom's own shape actually gets resolved, before it
' ever reaches the cross-atom join.
' DATALOG.14: the one walker every filter uses, and what used to be
' AtomMatches. Both filters share it - FilterAtomRelation, whose plan lives
' on the atom record, and ComputeAggregateGroups, whose plan depends on colOf
' and so cannot - and both therefore run the identical comparisons in the
' identical order. It takes the plan's three arrays UNPACKED and ByRef rather
' than the plan record, because it runs once per tuple: reading plan.Item(2)
' here would copy a Variant array per tuple, which is a smaller version of
' exactly the per-tuple cost this item exists to remove. Each caller unpacks
' once, outside its own loop.
Private Function PlanMatches(ByVal used As Long, ByRef pos As Variant, ByRef cmp As Variant, _
                             ByRef txt As Variant, ByRef tup() As Variant) As Boolean
    Dim i As Long
    For i = 1 To used
        If cmp(i) = 0 Then
            If StrComp(txt(i), CStr(tup(pos(i))), vbBinaryCompare) <> 0 Then Exit Function
        Else
            If StrComp(CStr(tup(cmp(i))), CStr(tup(pos(i))), vbBinaryCompare) <> 0 Then Exit Function
        End If
    Next i
    PlanMatches = True
End Function

' The plan's three arrays and its count, in one place, so no caller reaches
' into the record's positions itself.
Private Sub PlanUnpack(ByVal plan As Collection, ByRef used As Long, ByRef pos As Variant, _
                        ByRef cmp As Variant, ByRef txt As Variant)
    used = plan.Item(1)
    pos = plan.Item(2)
    cmp = plan.Item(3)
    txt = plan.Item(4)
End Sub

' DATALOG.14: an atom that constrains nothing gets its relation back
' UNCHANGED, with no copy and no per-tuple work at all. The grammar's own
' closure rule is exactly this case twice over - (reports-to X Z) and
' (vla-any-reports--to Z Y) each hold two distinct free variables, so the
' old body spent a COM object allocation per row to decide to keep every
' row, once per fixpoint round, over the whole relation.
'
' Returning rel ITSELF is safe here and was checked rather than assumed:
' the one caller reads the result through RelCount and hands it to RelJoin,
' which touches a relation only through RelArity/RelTuples/RelCount and
' never mutates it, and which has finished with it before RunOneRulePass
' adds anything to relations(head). The copy also cannot be doing quiet
' dedup work: every relation that reaches here was built by RelNew plus
' RelTryAdd (a table through RelFromRange, a fact and every derived tuple
' directly), so it is already a set. RelWrapBag, the one constructor that
' makes a BAG, is VLA_Sql.bas's alone and no Datalog relation comes from it.
Private Function FilterAtomRelation(ByVal rel As Collection, ByVal atom As Collection) As Collection
    If Not AtomPlanConstrains(atom) Then
        Set FilterAtomRelation = rel
        Exit Function
    End If
    Dim used As Long
    Dim pos As Variant, cmp As Variant, txt As Variant
    PlanUnpack AtomPlan(atom), used, pos, cmp, txt
    Dim outp As Collection
    Set outp = VLA_Relation.RelNew(VLA_Relation.RelArity(rel))
    Dim t As Variant, arr() As Variant
    For Each t In VLA_Relation.RelTuples(rel)
        arr = t
        If PlanMatches(used, pos, cmp, txt, arr) Then VLA_Relation.RelTryAdd outp, arr
    Next t
    Set FilterAtomRelation = outp
End Function

' =====================================================================
'  DATALOG.14: the question's own bound argument, pushed into a
'  recursive predicate BEFORE it materialises
' =====================================================================
' The grammar writes "directly or not" as a right-recursive closure and
' then asks it about ONE person, so the whole transitive closure is built
' and all but a handful of its pairs are thrown away: 5,050 pairs for a
' hundred-link chain, 10,770 for a three-thousand-person org. This is the
' magic-sets idea in the one shape that shape takes here - not the general
' adorned rewrite with a growing magic predicate, but the case where the
' binding passes STRAIGHT THROUGH, which is exactly what a right-recursive
' closure asked about a constant does. Where it does not pass straight
' through the rewrite is declined and the program runs as it always did.
'
' It is a SPECIALISATION, so it must be answer-identical, and every
' condition below exists to keep it so. For predicate P at argument
' position k, with constant c:
'
'   1. P is not the query's own predicate. That relation IS the answer,
'      spilled whole, so narrowing it would narrow what the cell shows.
'      This also declines a ground query written over P itself.
'   2. No fact and no Table already puts rows into P. Those rows would not
'      pass through the rewrite, and reasoning about which of them still
'      belong is not worth the two lines it would save.
'   3. P is DIRECTLY self-recursive through a positive body atom. Mutual
'      recursion is declined: the binding would have to be traced around
'      the cycle, which is the general rewrite this deliberately is not.
'   4. EVERY occurrence of P outside its own rules - another rule's body,
'      at any body kind, or a ground query atom - holds the SAME constant c
'      at position k, and there is at least one such occurrence. This is
'      what makes the narrowing invisible: every reader already discards
'      the rows the rewrite never builds. It also means no reader can
'      PROJECT position k (a constant argument contributes no column), so
'      the value stored there can never reach a cell.
'   5. In every P-headed rule, the head names a variable V at position k,
'      every P atom in that rule's body names V at position k too, and V is
'      mentioned by no body item that is not a plain positive atom.
'      A comparison, a `let`, a text test, a negation or an aggregate reads
'      a VALUE; substituting the constant's text there could compare as
'      text what used to compare as a number, so the rewrite is declined
'      rather than made clever.
'
' Then V := c throughout each P-headed rule. What P derives afterwards is
' exactly what it derived before restricted to t(k) = c, and the stored
' value at position k becomes the constant's own text - which is the same
' string it was, because the body atom that bound V only matched rows where
' CStr(value) already equalled c.
'
' Measured against DATALOG.13's own ladder, modelled in
' tools/datalog14_model.ps1: this alone buys 1.8-1.9x, because the number
' of ROUNDS does not change and every round still re-reads the base
' relation in full. It is the filter fix above that carries the rest.
Private Sub PushBoundArguments(ByVal rules As Collection, ByVal relations As Object, _
                                ByVal queryName As String, ByVal queryAtom As Collection)
    Dim headPreds As Object
    Set headPreds = VLA_Runtime.VlaDictNew()
    Dim r As Variant, ruleRec As Collection
    For Each r In rules
        Set ruleRec = r
        VLA_Runtime.VlaDictSet headPreds, AtomPred(ruleRec.Item(1)), True
    Next r
    Dim k As Variant
    For Each k In VLA_Runtime.VlaDictKeys(headPreds)
        SpecialisePredicate CStr(k), rules, relations, queryName, queryAtom
    Next k
End Sub

' Variable identity as the EVALUATOR decides it, not as StrComp would:
' colOf, BuildJoinPlan's seenInAtom and the atom plan all key variables
' through VlaDictSet/Has, which is a Scripting.Dictionary at vbTextCompare
' on this host and a folded-key Collection on one without the Scripting
' runtime. Asking the same wrapper keeps the two hosts' answers together
' instead of pinning one and arguing the other matches.
Private Function SameVariableName(ByVal a As String, ByVal b As String) As Boolean
    Dim d As Object
    Set d = VLA_Runtime.VlaDictNew()
    VLA_Runtime.VlaDictSet d, a, True
    SameVariableName = VLA_Runtime.VlaDictHas(d, b)
End Function

Private Function SubstituteVarInAtom(ByVal atom As Collection, ByVal varName As String, _
                                      ByVal constText As String) As Collection
    Dim args As New Collection
    Dim changed As Boolean
    Dim i As Long
    For i = 1 To AtomArity(atom)
        Dim a As Collection
        Set a = AtomArgAt(atom, i)
        ' Explicit Set each iteration - ParseAtom's own header has why a
        ' `Dim rec As New Collection` here would silently share one record
        ' across every argument.
        Dim rec As Collection
        Set rec = New Collection
        If ArgIsVar(a) And SameVariableName(ArgText(a), varName) Then
            rec.Add False
            rec.Add constText
            changed = True
        Else
            rec.Add ArgIsVar(a)
            rec.Add ArgText(a)
        End If
        args.Add rec
    Next i
    If Not changed Then
        Set SubstituteVarInAtom = atom
        Exit Function
    End If
    Dim outAtom As New Collection
    outAtom.Add AtomPred(atom)
    outAtom.Add args
    outAtom.Add BuildAtomPlan(args)
    Set SubstituteVarInAtom = outAtom
End Function

Private Function BodyItemMentionsVar(ByVal item As Collection, ByVal v As String) As Boolean
    If Len(BodyItemResultVar(item)) > 0 Then
        If SameVariableName(BodyItemResultVar(item), v) Then
            BodyItemMentionsVar = True
            Exit Function
        End If
    End If
    Dim atom As Collection
    Set atom = BodyItemAtom(item)
    Dim i As Long
    For i = 1 To AtomArity(atom)
        Dim a As Collection
        Set a = AtomArgAt(atom, i)
        If ArgIsVar(a) Then
            If SameVariableName(ArgText(a), v) Then
                BodyItemMentionsVar = True
                Exit Function
            End If
        End If
    Next i
End Function

' True when this occurrence pins position kk to a constant that agrees with
' every occurrence seen so far. False the moment one holds a variable, is
' too short, or names a different constant - which declines the position.
Private Function OccurrencePinsPosition(ByVal atom As Collection, ByVal kk As Long, _
                                         ByRef wanted As String, ByRef haveOne As Boolean) As Boolean
    If AtomArity(atom) < kk Then Exit Function
    Dim a As Collection
    Set a = AtomArgAt(atom, kk)
    If ArgIsVar(a) Then Exit Function
    If haveOne Then
        If StrComp(wanted, ArgText(a), vbBinaryCompare) <> 0 Then Exit Function
    Else
        wanted = ArgText(a)
        haveOne = True
    End If
    OccurrencePinsPosition = True
End Function

Private Sub SpecialisePredicate(ByVal p As String, ByVal rules As Collection, ByVal relations As Object, _
                                 ByVal queryName As String, ByVal queryAtom As Collection)
    ' Condition 1.
    If StrComp(p, queryName, vbBinaryCompare) = 0 Then Exit Sub
    ' Condition 2.
    If VLA_Runtime.VlaDictHas(relations, p) Then
        If VLA_Relation.RelCount(VLA_Runtime.VlaDictGet(relations, p)) > 0 Then Exit Sub
    End If

    ' Condition 3, and P's arity while we are walking its rules.
    Dim selfRec As Boolean
    Dim arity As Long
    Dim r As Variant, ruleRec As Collection
    Dim b As Variant, item As Collection
    selfRec = False
    arity = 0
    For Each r In rules
        Set ruleRec = r
        If StrComp(AtomPred(ruleRec.Item(1)), p, vbBinaryCompare) = 0 Then
            arity = AtomArity(ruleRec.Item(1))
            For Each b In ruleRec.Item(2)
                Set item = b
                If BodyItemKind(item) = BI_POS Then
                    If StrComp(AtomPred(BodyItemAtom(item)), p, vbBinaryCompare) = 0 Then selfRec = True
                End If
            Next b
        End If
    Next r
    If Not selfRec Then Exit Sub
    If arity = 0 Then Exit Sub

    ' Condition 4, position by position. The first position that survives is
    ' taken; a closure has one bound argument, never two, so there is no
    ' ordering question worth settling here.
    Dim kk As Long
    For kk = 1 To arity
        Dim wanted As String
        Dim haveOne As Boolean, ok As Boolean
        wanted = vbNullString
        haveOne = False
        ok = True
        If Not queryAtom Is Nothing Then
            If StrComp(AtomPred(queryAtom), p, vbBinaryCompare) = 0 Then
                If Not OccurrencePinsPosition(queryAtom, kk, wanted, haveOne) Then ok = False
            End If
        End If
        If ok Then
            For Each r In rules
                Set ruleRec = r
                If StrComp(AtomPred(ruleRec.Item(1)), p, vbBinaryCompare) <> 0 Then
                    For Each b In ruleRec.Item(2)
                        Set item = b
                        If StrComp(AtomPred(BodyItemAtom(item)), p, vbBinaryCompare) = 0 Then
                            If Not OccurrencePinsPosition(BodyItemAtom(item), kk, wanted, haveOne) Then ok = False
                        End If
                    Next b
                End If
            Next r
        End If
        If ok And haveOne Then
            If SpecialiseAtPosition(p, kk, wanted, rules) Then Exit Sub
        End If
    Next kk
End Sub

Private Function SpecialiseAtPosition(ByVal p As String, ByVal kk As Long, ByVal c As String, _
                                       ByVal rules As Collection) As Boolean
    Dim r As Variant, ruleRec As Collection
    Dim b As Variant, item As Collection
    Dim headArg As Collection
    Dim v As String

    ' Condition 5, checked over EVERY P-headed rule before a single one is
    ' rewritten - a half-applied specialisation would be a wrong answer.
    For Each r In rules
        Set ruleRec = r
        If StrComp(AtomPred(ruleRec.Item(1)), p, vbBinaryCompare) = 0 Then
            If AtomArity(ruleRec.Item(1)) < kk Then Exit Function
            Set headArg = AtomArgAt(ruleRec.Item(1), kk)
            If Not ArgIsVar(headArg) Then Exit Function
            v = ArgText(headArg)
            For Each b In ruleRec.Item(2)
                Set item = b
                If BodyItemKind(item) <> BI_POS Then
                    If BodyItemMentionsVar(item, v) Then Exit Function
                    ' P read under `not`, `count`, `sum` or `textjoin` from
                    ' inside its own rule would read the NARROWED relation
                    ' while meaning the whole one. Stratification refuses
                    ' such a program later; this runs first, so it declines.
                    If StrComp(AtomPred(BodyItemAtom(item)), p, vbBinaryCompare) = 0 Then Exit Function
                ElseIf StrComp(AtomPred(BodyItemAtom(item)), p, vbBinaryCompare) = 0 Then
                    If AtomArity(BodyItemAtom(item)) < kk Then Exit Function
                    Dim ba As Collection
                    Set ba = AtomArgAt(BodyItemAtom(item), kk)
                    If Not ArgIsVar(ba) Then Exit Function
                    If Not SameVariableName(ArgText(ba), v) Then Exit Function
                End If
            Next b
        End If
    Next r

    For Each r In rules
        Set ruleRec = r
        If StrComp(AtomPred(ruleRec.Item(1)), p, vbBinaryCompare) = 0 Then
            Set headArg = AtomArgAt(ruleRec.Item(1), kk)
            v = ArgText(headArg)
            Dim newHead As Collection
            Set newHead = SubstituteVarInAtom(ruleRec.Item(1), v, c)
            ruleRec.Remove 1
            ruleRec.Add newHead, , 1
            For Each b In ruleRec.Item(2)
                Set item = b
                If BodyItemKind(item) = BI_POS Then
                    Dim newAtom As Collection
                    Set newAtom = SubstituteVarInAtom(BodyItemAtom(item), v, c)
                    item.Remove 2
                    item.Add newAtom, , 2
                End If
            Next b
        End If
    Next r
    SpecialiseAtPosition = True
End Function

' The anti-join half of negation: keeps only accum's own rows whose
' natom instantiation (every argument resolved through colOf's running
' variable->column map, or used as-is if it's a constant - CheckRuleSafety
' already guarantees every variable natom uses is already bound) is
' ABSENT from negRel. negRel Is Nothing means the negated predicate has
' no relation at all yet (never appeared as a fact/table/rule head) -
' vacuously true for every row, same as probing a genuinely empty
' relation, so every row survives unfiltered. Since DATALOG.8 no program
' that reaches evaluation can negate such a name - RefuseUndefinedPredicates
' refuses it first - so that silence is a dead end, never an answer.
Private Function FilterOutMatching(ByVal accum As Collection, ByVal natom As Collection, _
                                    ByVal colOf As Object, ByVal negRel As Collection) As Collection
    Dim outp As Collection
    Set outp = VLA_Relation.RelNew(VLA_Relation.RelArity(accum))
    Dim nArity As Long
    nArity = AtomArity(natom)
    Dim t As Variant, arr() As Variant
    For Each t In VLA_Relation.RelTuples(accum)
        arr = t
        Dim keep As Boolean
        keep = True
        If Not negRel Is Nothing Then
            Dim probe() As Variant
            ReDim probe(1 To nArity)
            Dim i As Long
            For i = 1 To nArity
                Dim a As Collection
                Set a = AtomArgAt(natom, i)
                If ArgIsVar(a) Then
                    probe(i) = arr(CLng(VLA_Runtime.VlaDictGet(colOf, ArgText(a))))
                Else
                    probe(i) = ArgText(a)
                End If
            Next i
            keep = Not VLA_Relation.RelContainsTuple(negRel, probe)
        End If
        If keep Then VLA_Relation.RelTryAdd outp, arr
    Next t
    Set FilterOutMatching = outp
End Function

' A grouped aggregate's own atom position, in order, whose variable is
' already bound (i.e. a GROUP-BY key) - the shared ordering both
' ComputeAggregateGroups (reading the target relation, where a tuple's
' own values sit at these ATOM positions) and the per-accum-row lookup
' below (where the same values sit at colOf's ACCUM columns) must walk
' identically, so the two sides' own group-key strings compare equal
' for the same underlying values despite coming from different arrays.
Private Sub BoundPositionPairs(ByVal atom As Collection, ByVal colOf As Object, _
                                ByRef atomPositions As Collection, ByRef accumCols As Collection)
    Set atomPositions = New Collection
    Set accumCols = New Collection
    Dim i As Long
    For i = 1 To AtomArity(atom)
        Dim a As Collection
        Set a = AtomArgAt(atom, i)
        If ArgIsVar(a) Then
            If VLA_Runtime.VlaDictHas(colOf, ArgText(a)) Then
                atomPositions.Add i
                accumCols.Add CLng(VLA_Runtime.VlaDictGet(colOf, ArgText(a)))
            End If
        End If
    Next i
End Sub

Private Function KeyFromPositions(ByRef arr() As Variant, ByVal positions As Collection) As String
    Dim r As String
    Dim p As Variant
    For Each p In positions
        r = r & CStr(arr(CLng(p))) & Chr$(31)
    Next p
    KeyFromPositions = r
End Function

' The grouped-aggregate core: one pass over the FULLY-COMPUTED target
' relation (never a delta - BodyItemNeedsFullRelation's own guarantee),
' building groupKeyString -> running total (Long for BI_COUNT, Double
' for BI_SUM), keyed on exactly the atom's own already-bound (group-by)
' argument positions. A tuple is skipped (does not contribute to any
' group) if it is inconsistent with the atom's own UNBOUND-variable
' repeats or CONSTANT arguments - the identical consistency rule
' the atom plan enforces for a normal atom (DATALOG.14 renamed the walker
' from AtomMatches to PlanMatches), restricted here to the
' not-yet-globally-bound positions, since a globally-bound position is
' instead what SELECTS which group a tuple belongs to, not a filter to
' apply before grouping. For BI_SUM, CheckRuleSafety already guarantees
' exactly one such not-yet-bound variable exists (valuePos) - the value
' summed into that group's own running total. targetRel Is Nothing (the
' aggregated predicate has no relation at all, e.g. an EDB predicate no
' fact/table ever populated) returns an empty dict - every group
' defaults to zero at lookup time, below, the same as probing a
' genuinely empty relation. Since DATALOG.8 that zero can no longer come
' from a name nothing defines: RefuseUndefinedPredicates refuses it before
' any rule runs, so a Nothing targetRel is a dead end.
' DATALOG.16: groups is VLA_Relation's exact map, so two keys are one group
' only when their text is equal exactly - "Bob" and "bob" are two groups,
' as they are two rows to RelJoin. It was a VlaDict, which folds case.
Private Function ComputeAggregateGroups(ByVal kind As Long, ByVal atom As Collection, _
                                         ByVal colOf As Object, ByVal targetRel As Collection) As Object
    Dim groups As Object
    Set groups = VLA_Relation.RelExactMapNew()
    If targetRel Is Nothing Then
        Set ComputeAggregateGroups = groups
        Exit Function
    End If
    Dim atomPositions As Collection, accumCols As Collection
    BoundPositionPairs atom, colOf, atomPositions, accumCols
    ' DATALOG.14: the same per-tuple Scripting.Dictionary FilterAtomRelation
    ' used to build, in the aggregate's own consistency check - DATALOG.12's
    ' pass 2 named this site beside the atom filter and it was left alone then.
    ' The plan cannot live on the atom record, because which positions are
    ' group KEYS rather than filters depends on colOf, which changes with the
    ' body position and the round; it is built once per CALL instead, which
    ' is one dictionary where there were as many as the relation has rows.
    ' valuePos was already the same for every tuple - the last not-yet-bound
    ' variable's position, read only on a consistent row - so hoisting it out
    ' of the loop changes nothing it could have decided.
    Dim valuePos As Long
    Dim tuplePlan As Collection
    Set tuplePlan = BuildAggregatePlan(atom, colOf, kind, valuePos)
    Dim used As Long
    Dim pos As Variant, cmp As Variant, txt As Variant
    PlanUnpack tuplePlan, used, pos, cmp, txt
    Dim t As Variant, arr() As Variant
    For Each t In VLA_Relation.RelTuples(targetRel)
        arr = t
        Dim consistent As Boolean
        consistent = PlanMatches(used, pos, cmp, txt, arr)
        If consistent Then
            Dim gk As String
            gk = KeyFromPositions(arr, atomPositions)
            If kind = BI_COUNT Then
                If VLA_Relation.RelExactMapHas(groups, gk) Then
                    VLA_Relation.RelExactMapSet groups, gk, CLng(VLA_Relation.RelExactMapGet(groups, gk)) + 1
                Else
                    VLA_Relation.RelExactMapSet groups, gk, 1&
                End If
            ElseIf kind = BI_JOIN Then
                ' DATALOG.11: the group's values, in the relation's own row order.
                ' No dedupe: with one value variable every other position is a
                ' group key or a constant, so each row here holds a new value.
                Dim pieces As Collection
                If VLA_Relation.RelExactMapHas(groups, gk) Then
                    Set pieces = VLA_Relation.RelExactMapGet(groups, gk)
                Else
                    Set pieces = New Collection
                    VLA_Relation.RelExactMapSet groups, gk, pieces
                End If
                pieces.Add DatalogValueText(arr(valuePos))
            Else
                Dim addend As Double
                addend = CDbl(arr(valuePos))
                If VLA_Relation.RelExactMapHas(groups, gk) Then
                    VLA_Relation.RelExactMapSet groups, gk, CDbl(VLA_Relation.RelExactMapGet(groups, gk)) + addend
                Else
                    VLA_Relation.RelExactMapSet groups, gk, addend
                End If
            End If
        End If
    Next t
    Set ComputeAggregateGroups = groups
End Function

' Extends accum with ONE new column (the aggregate's own resultVar): for
' every existing row, its own group-key (accumCols side of
' BoundPositionPairs) is looked up in groups; a group with no matching
' target-relation tuples at all (lookup miss) is a real, meaningful
' zero - not a row that gets dropped the way FilterOutMatching would
' drop one, so every accum row survives unconditionally here.
Private Function ApplyAggregate(ByVal kind As Long, ByVal accum As Collection, ByVal atom As Collection, _
                                 ByVal colOf As Object, ByVal groups As Object, _
                                 Optional ByVal separator As String = "", Optional ByVal resultVar As String = "") As Collection
    Dim atomPositions As Collection, accumCols As Collection
    BoundPositionPairs atom, colOf, atomPositions, accumCols
    Dim inArity As Long
    inArity = VLA_Relation.RelArity(accum)
    Dim outp As Collection
    Set outp = VLA_Relation.RelNew(inArity + 1)
    Dim t As Variant, arr() As Variant
    For Each t In VLA_Relation.RelTuples(accum)
        arr = t
        Dim gk As String
        gk = KeyFromPositions(arr, accumCols)
        Dim aggVal As Variant
        If kind = BI_JOIN Then
            ' DATALOG.11: a group with no values is empty text, never a lost row.
            If VLA_Relation.RelExactMapHas(groups, gk) Then
                aggVal = JoinPieces(VLA_Relation.RelExactMapGet(groups, gk), separator, resultVar)
            Else
                aggVal = ""
            End If
        ElseIf VLA_Relation.RelExactMapHas(groups, gk) Then
            aggVal = VLA_Relation.RelExactMapGet(groups, gk)
        ElseIf kind = BI_COUNT Then
            aggVal = 0&
        Else
            aggVal = 0#
        End If
        Dim nt() As Variant
        ReDim nt(1 To inArity + 1)
        Dim i As Long
        For i = 1 To inArity
            nt(i) = arr(i)
        Next i
        nt(inArity + 1) = aggVal
        VLA_Relation.RelTryAdd outp, nt
    Next t
    Set ApplyAggregate = outp
End Function

Private Function ColOfCount(ByVal colOf As Object) As Long
    ColOfCount = VLA_Runtime.VlaDictKeys(colOf).Count
End Function

' SQL.3: this module's own former CollToLongArray hoisted into
' VLA_Relation.bas (Public there now) the moment VLA_Sql.bas needed the
' identical Collection-of-Longs -> RelJoin's own leftCols()/rightCols()
' conversion for its own equi-condition join keys - the same second-
' consumer move as TableArgResolve/RangeColumnNames/CompareValues
' before it. Every call site below now reads VLA_Relation.CollToLongArray
' directly; behavior unchanged. CollToStringArray stays here, Private -
' DATALOG's own newVarNames are variable NAMES, not a generically
' useful shape SQL ever needs.
Private Function CollToStringArray(ByVal c As Collection) As Variant
    If c.Count = 0 Then
        CollToStringArray = Array()
    Else
        Dim r() As Variant
        ReDim r(1 To c.Count)
        Dim i As Long
        For i = 1 To c.Count: r(i) = CStr(c.Item(i)): Next i
        CollToStringArray = r
    End If
End Function

' Which of atom's own variable positions are already bound (join
' columns on both sides, via colOf's running variable->column map) vs
' brand new (kept, appended to the accumulator). A second occurrence
' of the same variable WITHIN this atom carries no new information
' (the atom plan already enforced its equality with the first
' occurrence) and is skipped entirely, on both sides.
Private Sub BuildJoinPlan(ByVal colOf As Object, ByVal atom As Collection, _
                          ByRef leftCols As Variant, ByRef rightCols As Variant, _
                          ByRef newVarCols As Variant, ByRef newVarNames As Variant)
    Dim lc As New Collection, rc As New Collection
    Dim nc As New Collection, nn As New Collection
    Dim seenInAtom As Object
    Set seenInAtom = VLA_Runtime.VlaDictNew()
    Dim i As Long
    For i = 1 To AtomArity(atom)
        Dim a As Collection
        Set a = AtomArgAt(atom, i)
        If ArgIsVar(a) Then
            Dim nm As String
            nm = ArgText(a)
            If VLA_Runtime.VlaDictHas(seenInAtom, nm) Then
                ' repeated within this atom - nothing new, nothing to join on again
            ElseIf VLA_Runtime.VlaDictHas(colOf, nm) Then
                lc.Add CLng(VLA_Runtime.VlaDictGet(colOf, nm))
                rc.Add i
                VLA_Runtime.VlaDictSet seenInAtom, nm, True
            Else
                nc.Add i
                nn.Add nm
                VLA_Runtime.VlaDictSet seenInAtom, nm, True
            End If
        End If
    Next i
    leftCols = VLA_Relation.CollToLongArray(lc)
    rightCols = VLA_Relation.CollToLongArray(rc)
    newVarCols = VLA_Relation.CollToLongArray(nc)
    newVarNames = CollToStringArray(nn)
End Sub

' joined's tuples are accum's own accumArity columns followed by the
' filtered atom-relation's full columns (RelJoin's own left++right
' concatenation) - keep the accumulator columns as-is and append only
' the atom's brand-new variable columns (newVarCols, 1-based positions
' WITHIN the atom, offset by accumArity to land in joined).
'
' joined is RelJoin's own return value directly - a bare Collection of
' tuple arrays, per RelJoin's own header ("every matching pair,
' concatenated left-then-right"), NOT a Relation record (RelNew's own
' 3-item wrapper: arity, tuples, index). Iterated as-is; wrapping it
' through VLA_Relation.RelTuples() here would try to unwrap an already-
' unwrapped Collection, reading its SECOND TUPLE as if it were the
' outer wrapper's own tuples-sub-collection at Item(2) - live-caught:
' runtime error 424 ("Object required") on the `Set` inside RelTuples,
' since a tuple array is a Variant, not an object.
Private Function ProjectAfterJoin(ByVal joined As Collection, ByVal accumArity As Long, ByRef newVarCols As Variant) As Collection
    Dim newCount As Long
    newCount = UBound(newVarCols) - LBound(newVarCols) + 1
    Dim outArity As Long
    outArity = accumArity + newCount
    Dim outp As Collection
    Set outp = VLA_Relation.RelNew(outArity)
    Dim t As Variant, arr() As Variant
    For Each t In joined
        arr = t
        Dim nt() As Variant
        If outArity = 0 Then
            ' A body position that binds NOTHING: the accumulator has no
            ' columns yet and the atom brought no new variable, which
            ' happens when every argument is a constant - (p "a") as the
            ' first body item. The projection is then the empty tuple,
            ' and `ReDim nt(1 To 0)` is the inverted-bounds ReDim
            ' VLA_Relation.RelUnit's own header documents as unreliable:
            ' it raises 9, "Subscript out of range", on a real Windows
            ' Excel session. Array() is the reliable empty array, and is
            ' exactly what RelUnit itself uses to build the join
            ' identity this path is projecting back down to.
            '
            ' OPTIMIZE.2 is what reached this, not what caused it: a
            ' rule with an all-constant body has always crashed here
            ' ((fact (p a)) (rule (h "x") (p a)) (query h)), and nothing
            ' had written one until a constraint needed to say
            ' "carbon wheels need the carbon frame", which names two
            ' items and no variables at all.
            nt = Array()
        Else
            ReDim nt(1 To outArity)
        End If
        Dim i As Long
        For i = 1 To accumArity
            nt(i) = arr(i)
        Next i
        For i = 1 To newCount
            nt(accumArity + i) = arr(accumArity + newVarCols(LBound(newVarCols) + i - 1))
        Next i
        VLA_Relation.RelTryAdd outp, nt
    Next t
    Set ProjectAfterJoin = outp
End Function

' Evaluates one rule's body for one semi-naive "delta position":
' deltaPos = 0 means round 1's bootstrap (every atom reads relations()
' in full - full(IDB) is empty at that point regardless, so this is
' exactly the general formula's own round-1 case, not an
' approximation of it); deltaPos = 1..n means "body atom at that
' position reads deltas(), every other atom reads relations() in
' full" - the standard semi-naive construction. Builds the join chain
' via VLA_Relation.RelJoin starting from RelUnit() (arity 0, one empty
' tuple - the join identity), so the first body atom needs no special
' case: joining against RelUnit() with no shared columns degenerates
' to exactly that atom's own (filtered) relation.

' DATALOG.4's own comparison/arithmetic built-ins: resolves ONE operand
' (a ParseAtom-shaped arg record - already-bound VARIABLE or CONSTANT,
' CheckRuleSafety's own guarantee, never anything else) against a row
' currently being built up, arr() - the identical resolution
' FilterOutMatching's own probe-building loop already performs for a
' negated atom's operands, reused here for a comparison/arithmetic
' operand instead. A tuple cell is always a scalar (a fact's own
' constant text, or a table-sourced Value2 read) - never an object - so
' a plain assignment is safe, no CopyVariant needed.
Private Function ResolveOperand(ByVal a As Collection, ByVal colOf As Object, ByRef arr() As Variant) As Variant
    If ArgIsVar(a) Then
        ResolveOperand = arr(CLng(VLA_Runtime.VlaDictGet(colOf, ArgText(a))))
    Else
        ResolveOperand = ArgText(a)
    End If
End Function

' DATALOG's OWN numeric-ness policy for an already-resolved comparison/
' arithmetic operand - deliberately MORE LENIENT than VLA_Sql.bas's own
' WHERE-clause policy (VLA_Relation.ValueIsNumericType alone): a real
' Excel numeric type (a table-sourced value, read via RelFromRange's own
' Value2 path) counts, exactly as it does for SQL, but so does a
' numeric-LOOKING STRING (VLA_Relation.IsInvariantNumericString) - since
' DATALOG's own rule-text constants (the "50000" in (> X 50000)) and
' fact-block values are ALWAYS plain VBA Strings, never a real Excel
' cell type at all, unlike anything SQL's own WHERE clause ever
' compares. Without this, a filter like (> Salary 50000) could never
' fire on a hand-written fact - VLA_Relation.bas's own DATALOG.4 header
' note has the fuller reasoning for why this is a second, deliberate
' policy rather than a bug to reconcile with SQL's.
' PROLOG.17: the operand-count phrase and worked example a `let` refusal
' shows, given the arity VLA_Relation.ArithOpArity reported. Two small
' functions rather than one message per arity, so that
' datalog-builtin-needs-two-operands stays ONE id serving the comparison
' shape and both arithmetic shapes - and so that its BINARY rendering is
' byte-identical to DATALOG.4's own original text, which is what keeps
' this widening invisible to every test that already existed.
Private Function ArithArityWordsFor(ByVal wantArgs As Long) As String
    If wantArgs = 1 Then
        ArithArityWordsFor = "one operand"
    Else
        ArithArityWordsFor = "two operands"
    End If
End Function

Private Function ArithArityExampleFor(ByVal wantArgs As Long) As String
    If wantArgs = 1 Then
        ArithArityExampleFor = "(abs X)"
    Else
        ArithArityExampleFor = "(+ X Y)"
    End If
End Function

Private Function BuiltinOperandIsNumeric(ByVal v As Variant) As Boolean
    If VLA_Relation.ValueIsNumericType(v) Then
        BuiltinOperandIsNumeric = True
    ElseIf VarType(v) = vbString Then
        BuiltinOperandIsNumeric = VLA_Relation.IsInvariantNumericString(CStr(v))
    End If
End Function

Private Function EvalRuleBody(ByVal headAtom As Collection, ByVal bodyItems As Collection, _
                               ByVal deltaPos As Long, ByVal relations As Object, ByVal deltas As Object) As Collection
    Dim accum As Collection
    Set accum = VLA_Relation.RelUnit()
    Dim colOf As Object
    Set colOf = VLA_Runtime.VlaDictNew()

    Dim bi As Long
    For bi = 1 To bodyItems.Count
        Dim item As Collection
        Set item = bodyItems.Item(bi)
        Dim atom As Collection
        Set atom = BodyItemAtom(item)

        Dim kind As Long
        kind = BodyItemKind(item)

        If BodyItemNeedsFullRelation(kind) Then
            ' Negation and both aggregate kinds always read relations() in
            ' full, never deltas() - stratification (RunStratifiedFixpoint)
            ' guarantees the predicate they read finished, in full, before
            ' this rule's own stratum ever began, so it can never itself be
            ' mid-fixpoint here. RunFixpointForRules' own round loop never
            ' passes one of these body positions as deltaPos, for the
            ' identical reason - the "bi = deltaPos" branch below is
            ' unreachable for them, so it is not even checked.
            Dim fullRel As Collection
            Set fullRel = Nothing
            If VLA_Runtime.VlaDictHas(relations, AtomPred(atom)) Then
                Set fullRel = VLA_Runtime.VlaDictGet(relations, AtomPred(atom))
            End If
            Select Case kind
            Case BI_NOT
                Set accum = FilterOutMatching(accum, atom, colOf, fullRel)
                If VLA_Relation.RelCount(accum) = 0 Then
                    Set EvalRuleBody = New Collection
                    Exit Function
                End If
            Case BI_COUNT, BI_SUM, BI_JOIN
                Dim groups As Object
                Set groups = ComputeAggregateGroups(kind, atom, colOf, fullRel)
                Set accum = ApplyAggregate(kind, accum, atom, colOf, groups, BodyItemExtra(item), BodyItemResultVar(item))
                VLA_Runtime.VlaDictSet colOf, BodyItemResultVar(item), VLA_Relation.RelArity(accum)
                ' An aggregate always succeeds (even a zero-tuple group
                ' yields a real, meaningful 0) - RelCount can never
                ' legitimately reach 0 here unless accum itself was
                ' already empty coming in, in which case this is simply
                ' propagating that, not a new empty-result case to guard.
                If VLA_Relation.RelCount(accum) = 0 Then
                    Set EvalRuleBody = New Collection
                    Exit Function
                End If
            End Select
        ElseIf kind = BI_CMP Then
            ' DATALOG.4's own comparison filter, (op X Y) - evaluated
            ' INLINE, per row, directly against accum's own rows so far
            ' (no predicate lookup, no join: neither operand can be
            ' anything but already-bound-variable-or-constant,
            ' CheckRuleSafety's own guarantee). ResolveOperand reads a
            ' variable's own value positionally through colOf, exactly
            ' the way FilterOutMatching's own probe-building loop already
            ' resolves a negated atom's operands.
            Dim filteredCmp As Collection
            Set filteredCmp = VLA_Relation.RelNew(VLA_Relation.RelArity(accum))
            Dim tCmp As Variant, arrCmp() As Variant
            For Each tCmp In VLA_Relation.RelTuples(accum)
                arrCmp = tCmp
                Dim lValC As Variant, rValC As Variant
                lValC = ResolveOperand(AtomArgAt(atom, 1), colOf, arrCmp)
                rValC = ResolveOperand(AtomArgAt(atom, 2), colOf, arrCmp)
                If VLA_Relation.CompareValues(AtomPred(atom), lValC, rValC, _
                        BuiltinOperandIsNumeric(lValC) And BuiltinOperandIsNumeric(rValC)) Then
                    VLA_Relation.RelTryAdd filteredCmp, arrCmp
                End If
            Next tCmp
            Set accum = filteredCmp
            If VLA_Relation.RelCount(accum) = 0 Then
                Set EvalRuleBody = New Collection
                Exit Function
            End If
        ElseIf kind = BI_TEXT Then
            ' DATALOG.11: a text test, filtered per row the comparison arm's way.
            ' Both operands are bound (CheckRuleSafety), each read as its text
            ' (DatalogValueText); "not" in the item's extra field inverts it.
            Dim filteredTxt As Collection
            Set filteredTxt = VLA_Relation.RelNew(VLA_Relation.RelArity(accum))
            Dim tTxt As Variant, arrTxt() As Variant
            Dim txtNegated As Boolean
            txtNegated = (BodyItemExtra(item) = "not")
            For Each tTxt In VLA_Relation.RelTuples(accum)
                arrTxt = tTxt
                If TextTestHolds(AtomPred(atom), DatalogValueText(ResolveOperand(AtomArgAt(atom, 1), colOf, arrTxt)), _
                        DatalogValueText(ResolveOperand(AtomArgAt(atom, 2), colOf, arrTxt))) <> txtNegated Then
                    VLA_Relation.RelTryAdd filteredTxt, arrTxt
                End If
            Next tTxt
            Set accum = filteredTxt
            If VLA_Relation.RelCount(accum) = 0 Then
                Set EvalRuleBody = New Collection
                Exit Function
            End If
        ElseIf kind = BI_LET Then
            ' DATALOG.4's own arithmetic binding, (let Z (op X Y)) -
            ' extends every one of accum's own rows with ONE new column
            ' (Z, its own resultVar), the same "extend, never drop" shape
            ' ApplyAggregate's own aggregate-column extension already
            ' uses, since a let - unlike a comparison filter - always
            ' succeeds for a row once its operands are numeric.
            Dim inArityLet As Long
            inArityLet = VLA_Relation.RelArity(accum)
            Dim extendedLet As Collection
            Set extendedLet = VLA_Relation.RelNew(inArityLet + 1)
            Dim tLet As Variant, arrLet() As Variant
            For Each tLet In VLA_Relation.RelTuples(accum)
                arrLet = tLet
                Dim lValL As Variant, rValL As Variant
                Dim okArith As Boolean, reasonArith As String
                Dim computedVal As Variant
                ' PROLOG.17: unary and binary dispatch off the SAME shared
                ' table the parse-time gate above consulted, so the two
                ' cannot disagree about an operator's arity.
                If VLA_Relation.ArithOpArity(AtomPred(atom)) = 1 Then
                    lValL = ResolveOperand(AtomArgAt(atom, 1), colOf, arrLet)
                    computedVal = VLA_Relation.ComputeArithmeticUnary(AtomPred(atom), lValL, _
                            BuiltinOperandIsNumeric(lValL), okArith, reasonArith)
                Else
                    lValL = ResolveOperand(AtomArgAt(atom, 1), colOf, arrLet)
                    rValL = ResolveOperand(AtomArgAt(atom, 2), colOf, arrLet)
                    computedVal = VLA_Relation.ComputeArithmetic(AtomPred(atom), lValL, rValL, _
                            BuiltinOperandIsNumeric(lValL) And BuiltinOperandIsNumeric(rValL), okArith, reasonArith)
                End If
                ' PROLOG.17: EVERY reason is mapped, not only the two this
                ' site used to be able to receive. The substrate now
                ' returns "domain-error", "overflow" and
                ' "unknown-operator" as well, and the old two-branch shape
                ' would have reported a (sqrt -1) as a NON-NUMERIC OPERAND
                ' - a confidently wrong explanation of a real refusal. The
                ' final Else keeps its original meaning as the
                ' not-numeric case AND catches any reason added later,
                ' which is refused rather than computed.
                If Not okArith Then
                    Select Case reasonArith
                    Case "divide-by-zero"
                        VLA_Messages.RaiseMsg "datalog-division-by-zero"
                    Case "domain-error"
                        VLA_Messages.RaiseMsg "datalog-arithmetic-domain-error", "operator", AtomPred(atom)
                    Case "overflow"
                        VLA_Messages.RaiseMsg "datalog-arithmetic-overflow", "operator", AtomPred(atom)
                    Case "unknown-operator"
                        VLA_Messages.RaiseMsg "datalog-unknown-arithmetic-operator", "operator", AtomPred(atom)
                    Case Else
                        VLA_Messages.RaiseMsg "datalog-arithmetic-non-numeric-operand", "operator", AtomPred(atom)
                    End Select
                End If
                Dim ntLet() As Variant
                ReDim ntLet(1 To inArityLet + 1)
                Dim iLet As Long
                For iLet = 1 To inArityLet
                    ntLet(iLet) = arrLet(iLet)
                Next iLet
                ntLet(inArityLet + 1) = computedVal
                VLA_Relation.RelTryAdd extendedLet, ntLet
            Next tLet
            Set accum = extendedLet
            VLA_Runtime.VlaDictSet colOf, BodyItemResultVar(item), VLA_Relation.RelArity(accum)
            If VLA_Relation.RelCount(accum) = 0 Then
                Set EvalRuleBody = New Collection
                Exit Function
            End If
        Else
            Dim srcRel As Collection
            Dim havePred As Boolean
            If bi = deltaPos Then
                havePred = VLA_Runtime.VlaDictHas(deltas, AtomPred(atom))
                If havePred Then Set srcRel = VLA_Runtime.VlaDictGet(deltas, AtomPred(atom))
            Else
                havePred = VLA_Runtime.VlaDictHas(relations, AtomPred(atom))
                If havePred Then Set srcRel = VLA_Runtime.VlaDictGet(relations, AtomPred(atom))
            End If
            ' DATALOG.8: a miss against relations() is unreachable now -
            ' RefuseUndefinedPredicates refused every undefined name before
            ' evaluation. A miss against deltas() is the ordinary case: a
            ' predicate that gained no new tuples last round has no delta,
            ' and nothing new can join through it.
            If Not havePred Then
                Set EvalRuleBody = New Collection
                Exit Function
            End If

            Dim filtered As Collection
            Set filtered = FilterAtomRelation(srcRel, atom)
            If VLA_Relation.RelCount(filtered) = 0 Then
                Set EvalRuleBody = New Collection
                Exit Function
            End If

            Dim leftCols As Variant, rightCols As Variant
            Dim newVarCols As Variant, newVarNames As Variant
            BuildJoinPlan colOf, atom, leftCols, rightCols, newVarCols, newVarNames

            Dim accumArity As Long
            accumArity = ColOfCount(colOf)
            Dim joined As Collection
            Set joined = VLA_Relation.RelJoin(accum, leftCols, filtered, rightCols)
            Dim projected As Collection
            Set projected = ProjectAfterJoin(joined, accumArity, newVarCols)

            Dim ni As Long
            For ni = LBound(newVarNames) To UBound(newVarNames)
                accumArity = accumArity + 1
                VLA_Runtime.VlaDictSet colOf, newVarNames(ni), accumArity
            Next ni
            Set accum = projected

            If VLA_Relation.RelCount(accum) = 0 Then
                Set EvalRuleBody = New Collection
                Exit Function
            End If
        End If
    Next bi

    Dim outp As New Collection
    Dim rowV As Variant, rowArr() As Variant
    For Each rowV In VLA_Relation.RelTuples(accum)
        rowArr = rowV
        Dim head() As Variant
        ReDim head(1 To AtomArity(headAtom))
        Dim hi2 As Long
        For hi2 = 1 To AtomArity(headAtom)
            Dim harg As Collection
            Set harg = AtomArgAt(headAtom, hi2)
            If ArgIsVar(harg) Then
                head(hi2) = rowArr(CLng(VLA_Runtime.VlaDictGet(colOf, ArgText(harg))))
            Else
                head(hi2) = ArgText(harg)
            End If
        Next hi2
        outp.Add head
    Next rowV
    Set EvalRuleBody = outp
End Function

' Runs one rule at one delta position, merging any newly-derived
' tuples into relations(head) (the running "full" set) and, for
' whichever of them are genuinely new, into newDeltas(head) (next
' round's delta). Returns True iff at least one tuple was new.
Private Function RunOneRulePass(ByVal ruleRec As Collection, ByVal deltaPos As Long, _
                                 ByVal relations As Object, ByVal deltas As Object, ByVal newDeltas As Object) As Boolean
    Dim headAtom As Collection, bodyAtoms As Collection
    Set headAtom = ruleRec.Item(1)
    Set bodyAtoms = ruleRec.Item(2)
    Dim derived As Collection
    Set derived = EvalRuleBody(headAtom, bodyAtoms, deltaPos, relations, deltas)
    If derived.Count = 0 Then Exit Function
    Dim headPred As String
    headPred = AtomPred(headAtom)
    Dim full As Collection
    Set full = GetOrCreateRelation(relations, headPred, AtomArity(headAtom))
    Dim newRel As Collection
    If VLA_Runtime.VlaDictHas(newDeltas, headPred) Then
        Set newRel = VLA_Runtime.VlaDictGet(newDeltas, headPred)
    Else
        Set newRel = VLA_Relation.RelNew(AtomArity(headAtom))
        VLA_Runtime.VlaDictSet newDeltas, headPred, newRel
    End If
    Dim t As Variant, arr() As Variant
    Dim foundNew As Boolean
    For Each t In derived
        arr = t
        If VLA_Relation.RelTryAdd(full, arr) Then
            VLA_Relation.RelTryAdd newRel, arr
            foundNew = True
        End If
    Next t
    RunOneRulePass = foundNew
End Function

' The semi-naive round loop: round 1 evaluates every rule once, fully
' (deltaPos=0); every later round evaluates every rule once PER body
' position, substituting the previous round's delta at that one
' position - the standard construction, correct for both simple and
' mutually-recursive rule sets, and guaranteed to terminate because
' function-free Horn clauses (this engine's own parse-time-enforced
' restriction) bound the whole universe of derivable tuples. MAX_ROUNDS
' is a named, loud safety valve for a buggy rule set, not a normal exit.
'
' Renamed from RunFixpoint (DATALOG.0) to RunFixpointForRules once
' stratified negation needed to call this same flat algorithm once per
' stratum rather than once over the whole program - this sub itself
' still knows nothing about strata; RunStratifiedFixpoint below owns
' that. A negated body position is never chosen as deltaPos (skipped in
' the round loop below) - stratification guarantees the predicate it
' negates already finished, in full, in an earlier call to this same
' sub, so it has no delta of its own to contribute here.
Private Sub RunFixpointForRules(ByVal rules As Collection, ByVal relations As Object)
    Const MAX_ROUNDS As Long = 10000
    Dim emptyDeltas As Object
    Set emptyDeltas = VLA_Runtime.VlaDictNew()

    Dim newDeltas As Object
    Set newDeltas = VLA_Runtime.VlaDictNew()
    Dim r As Variant, ruleRec As Collection
    Dim anyNew As Boolean
    anyNew = False
    For Each r In rules
        Set ruleRec = r
        If RunOneRulePass(ruleRec, 0, relations, emptyDeltas, newDeltas) Then anyNew = True
    Next r

    Dim round As Long
    round = 1
    Do While anyNew
        round = round + 1
        If round > MAX_ROUNDS Then VLA_Messages.RaiseMsg "datalog-round-ceiling", "rounds", MAX_ROUNDS
        Dim deltas As Object
        Set deltas = newDeltas
        Set newDeltas = VLA_Runtime.VlaDictNew()
        anyNew = False
        For Each r In rules
            Set ruleRec = r
            Dim bodyItems As Collection
            Set bodyItems = ruleRec.Item(2)
            Dim bi As Long
            For bi = 1 To bodyItems.Count
                ' BI_POS only - DATALOG.4's note above BodyItemNeedsFullRelation
                ' has the reasoning: since it added BI_CMP/BI_LET, "does not
                ' need the full relation" no longer implies "is a valid
                ' delta position" (a comparison/arithmetic built-in reads no
                ' predicate's relations()/deltas() dict at all, by name or
                ' otherwise), so this checks the narrower, correct condition
                ' directly rather than "Not BodyItemNeedsFullRelation(...)".
                If BodyItemKind(bodyItems.Item(bi)) = BI_POS Then
                    If RunOneRulePass(ruleRec, bi, relations, deltas, newDeltas) Then anyNew = True
                End If
            Next bi
        Next r
    Loop
End Sub

' Builds the predicate dependency graph (an edge bodyPred -> headPred per
' body item, tagged strict/non-strict via BodyItemNeedsFullRelation - a
' BI_NOT, BI_COUNT, or BI_SUM body item all demand the SAME "fully,
' finally computed first" guarantee, so all three tag their own edge
' identically) and solves for each predicate's stratum number via the
' standard Bellman-Ford-shaped relaxation: a non-strict (BI_POS) edge
' requires stratum(head) >= stratum(body); a strict edge requires
' stratum(head) > stratum(body) (the dependency must be fully computed
' in an earlier stratum before the rule using it may begin). Every
' predicate not otherwise constrained (a bare EDB fact/table predicate,
' or a rule head with no `not`/`count`/`sum` anywhere upstream of it)
' settles at stratum 0.
'
' preds.Count relaxation passes are always enough to reach a fixed point
' for any STRATIFIABLE program (the longest possible dependency chain
' visits every predicate at most once); one further verification pass
' that still finds a required increase is therefore proof of a cycle
' carrying at least one strict edge - some predicate negates or
' aggregates itself, directly or through a chain of rules - refused by
' name rather than looped forever or silently mis-evaluated.
Private Sub ComputeStrata(ByVal rules As Collection, ByRef strataOf As Object)
    Dim preds As Object
    Set preds = VLA_Runtime.VlaDictNew()
    Dim edgeFrom As New Collection, edgeTo As New Collection, edgeNeg As New Collection

    Dim r As Variant, ruleRec As Collection
    For Each r In rules
        Set ruleRec = r
        Dim headAtom As Collection, bodyItems As Collection
        Set headAtom = ruleRec.Item(1)
        Set bodyItems = ruleRec.Item(2)
        Dim headPred As String
        headPred = AtomPred(headAtom)
        VLA_Runtime.VlaDictSet preds, headPred, True
        Dim bi As Variant
        For Each bi In bodyItems
            Dim item As Collection
            Set item = bi
            Dim bik As Long
            bik = BodyItemKind(item)
            If bik = BI_CMP Or bik = BI_LET Or bik = BI_TEXT Then
                ' DATALOG.4's own comparison/arithmetic built-ins
                ' contribute NO edge here: BodyItemAtom's own "predicate"
                ' for either kind is an OPERATOR symbol (">", "+", ...),
                ' never a real relation - counting it as one would risk
                ' colliding with an actual predicate someone separately
                ' chose to name "+" elsewhere in the same program
                ' (ParseAtom itself never forbids that), however unlikely
                ' in practice. Consistent with BodyItemNeedsFullRelation's
                ' own False for both - neither kind touches stratification
                ' at all, this item's own roadmap words.
            Else
                Dim bodyPred As String
                bodyPred = AtomPred(BodyItemAtom(item))
                VLA_Runtime.VlaDictSet preds, bodyPred, True
                edgeFrom.Add bodyPred
                edgeTo.Add headPred
                edgeNeg.Add BodyItemNeedsFullRelation(bik)
            End If
        Next bi
    Next r

    Set strataOf = VLA_Runtime.VlaDictNew()
    Dim k As Variant
    For Each k In VLA_Runtime.VlaDictKeys(preds)
        VLA_Runtime.VlaDictSet strataOf, CStr(k), 0&
    Next k

    Dim nPreds As Long
    nPreds = VLA_Runtime.VlaDictKeys(preds).Count

    Dim pass As Long, changed As Boolean
    For pass = 1 To nPreds
        changed = False
        Dim ei As Long
        For ei = 1 To edgeFrom.Count
            Dim need As Long
            need = CLng(VLA_Runtime.VlaDictGet(strataOf, edgeFrom.Item(ei)))
            If edgeNeg.Item(ei) Then need = need + 1
            If CLng(VLA_Runtime.VlaDictGet(strataOf, edgeTo.Item(ei))) < need Then
                VLA_Runtime.VlaDictSet strataOf, edgeTo.Item(ei), need
                changed = True
            End If
        Next ei
        If Not changed Then Exit For
    Next pass

    ' Verification pass: a stratifiable program is already stable by
    ' here (nPreds passes is provably enough); anything still wanting to
    ' rise proves a cycle carrying at least one negative edge.
    Dim ej As Long
    For ej = 1 To edgeFrom.Count
        Dim need2 As Long
        need2 = CLng(VLA_Runtime.VlaDictGet(strataOf, edgeFrom.Item(ej)))
        If edgeNeg.Item(ej) Then need2 = need2 + 1
        If CLng(VLA_Runtime.VlaDictGet(strataOf, edgeTo.Item(ej))) < need2 Then
            VLA_Messages.RaiseMsg "datalog-negation-not-stratifiable", "predicate", CStr(edgeTo.Item(ej))
        End If
    Next ej
End Sub

' Runs every rule to a full fixpoint, one stratum at a time, in
' ascending stratum order, sharing ONE relations dict across all of
' them - by the time stratum S's own rules run, every predicate any of
' them negates (necessarily a strictly lower stratum, ComputeStrata's
' own guarantee) is already sitting in relations() fully and finally
' computed, so EvalRuleBody's negation branch never observes a partial
' answer. Replaces the flat, single-call RunFixpoint (DATALOG.0) that
' had no notion of strata at all - a program with no `not` anywhere
' folds every rule into stratum 0, so this degenerates back to exactly
' one RunFixpointForRules call, identical to the old behavior.
Private Sub RunStratifiedFixpoint(ByVal rules As Collection, ByVal relations As Object)
    If rules.Count = 0 Then Exit Sub

    Dim strataOf As Object
    ComputeStrata rules, strataOf

    Dim byStratum As Object
    Set byStratum = VLA_Runtime.VlaDictNew()
    Dim maxStratum As Long
    maxStratum = 0

    Dim r As Variant, ruleRec As Collection
    For Each r In rules
        Set ruleRec = r
        Dim s As Long
        s = CLng(VLA_Runtime.VlaDictGet(strataOf, AtomPred(ruleRec.Item(1))))
        If s > maxStratum Then maxStratum = s
        Dim key As String
        key = CStr(s)
        Dim bucket As Collection
        If VLA_Runtime.VlaDictHas(byStratum, key) Then
            Set bucket = VLA_Runtime.VlaDictGet(byStratum, key)
        Else
            Set bucket = New Collection
            VLA_Runtime.VlaDictSet byStratum, key, bucket
        End If
        bucket.Add ruleRec
    Next r

    Dim s2 As Long
    For s2 = 0 To maxStratum
        Dim key2 As String
        key2 = CStr(s2)
        If VLA_Runtime.VlaDictHas(byStratum, key2) Then
            RunFixpointForRules VLA_Runtime.VlaDictGet(byStratum, key2), relations
        End If
    Next s2
End Sub

' DATALOG.8: AN UNDEFINED PREDICATE REFUSES, over the whole program, before
' any rule runs. The module header has the decision and the options it was
' chosen over. By this point relations holds every name the program can
' ever define: the table arguments, every fact's predicate, and every rule
' head (DatalogRun creates each head's relation before evaluating). The
' query's own name is checked first and keeps its own id; then every body
' item that reads a relation - a plain atom, a `not`, a `count`, a `sum` -
' in the order written. A comparison's or a let's "predicate" is its
' operator symbol, never a relation, so both kinds are skipped. The first
' undefined name met is the one named.
' OPTIMIZE.1's follow-up (the owner's call, 2026-09-19), from its own live
' pass: both refusals below told the reader to "check that the table
' argument's name matches" without saying WHAT names there were to match
' against. Twice in one pass that turned a fixture slip - a name typed into
' Excel's Name Box, which makes a defined name and leaves the Table called
' Table1 - into a refusal that looked like an engine bug, and the owner
' reasonably doubted Excel rather than the instructions.
'
' The list is in VlaDictKeys order, which is TABLE ARGUMENTS FIRST (the
' caller registers them before ParseProgram runs), then fact predicates,
' then rule heads - so the very names this failure is usually about come
' first rather than being sorted away. Capped, because a large program's
' full list would bury the sentence it is attached to.
'
' The names are FOLDED, as every predicate name in these messages is, and
' that is the useful form: it is what a rule has to write.
' OPTIMIZE.2: a name under the reserved `vla-check-` prefix is never
' offered here. OPTIMIZE.2 rewrites each of its constraints into an
' ordinary rule whose head is `vla-check-N`, and those rules reach this
' engine through DatalogRunForms like any others - so without this
' filter, a user who mistyped a predicate would be told to match their
' name against an internal one they never wrote and cannot use. That
' prefix is refused at OPTIMIZE's parse (optimize-reserved-predicate),
' which is why hiding it here cannot hide a name a user could
' legitimately have meant.
'
' NARROWLY `vla-check-`, not `vla-`. The sentence layer's own generated
' predicates - `vla-ask-can-cover`, `vla-not-leave-name-shift` - reach
' this engine under the same umbrella prefix and are a different
' generator's business, not this one's to hide.
Private Function DefinedNamesSentence(ByVal relations As Object) As String
    Dim names As Collection
    Set names = VLA_Runtime.VlaDictKeys(relations)
    Dim offered As Collection
    Set offered = New Collection
    Dim k As Variant
    For Each k In names
        If Not IsReservedPredicateName(CStr(k)) Then offered.Add CStr(k)
    Next k
    If offered.Count = 0 Then
        DefinedNamesSentence = "This program defines no names at all."
        Exit Function
    End If
    Dim s As String
    Dim shown As Long
    For Each k In offered
        If shown >= 12 Then Exit For
        If shown > 0 Then s = s & ", "
        s = s & CStr(k)
        shown = shown + 1
    Next k
    If offered.Count > shown Then s = s & ", and " & (offered.Count - shown) & " more"
    DefinedNamesSentence = "The names this program does define, table arguments first, are: " & s & "."
End Function

' The one place the reserved prefix is spelled in this module. Names
' arrive here folded (ParseAtom folds every predicate name), so a plain
' Left$ comparison against the lower-case prefix is exact and needs no
' case handling of its own.
Private Function IsReservedPredicateName(ByVal nm As String) As Boolean
    IsReservedPredicateName = (Left$(nm, 10) = "vla-check-")
End Function

Private Sub RefuseUndefinedPredicates(ByVal queryName As String, ByVal rules As Collection, ByVal relations As Object)
    If Not VLA_Runtime.VlaDictHas(relations, queryName) Then
        VLA_Messages.RaiseMsg "datalog-query-unknown-predicate", "predicate", queryName, _
            "defined", DefinedNamesSentence(relations)
    End If
    Dim r As Variant
    For Each r In rules
        Dim ruleRec As Collection
        Set ruleRec = r
        Dim bi As Variant
        For Each bi In ruleRec.Item(2)
            Dim item As Collection
            Set item = bi
            Select Case BodyItemKind(item)
            Case BI_POS, BI_NOT, BI_COUNT, BI_SUM, BI_JOIN
                Dim pred As String
                pred = AtomPred(BodyItemAtom(item))
                If Not VLA_Runtime.VlaDictHas(relations, pred) Then
                    VLA_Messages.RaiseMsg "datalog-unknown-predicate", "predicate", pred, _
                        "defined", DefinedNamesSentence(relations)
                End If
            End Select
        Next bi
    Next r
End Sub

' The pure core, with no Excel dependency at all: parses rulesText,
' merges its (fact ...) forms and any supplied baseRelations (a VlaDict
' of predicate-name -> Relation, typically built via
' VLA_Relation.RelFromRange) into one working set, runs the fixpoint,
' and returns a 5-item Collection: (1) the queried predicate's own
' folded name, (2) the full VlaDict of every relation (EDB and IDB
' alike) after evaluation, (3) that predicate's own head-variable
' names as a Variant array (e.g. "X","Y" for a rule-derived predicate),
' or Empty when no rule defines it (a raw fact/table predicate has no
' variable names to offer - DATALOG falls back to "Col1".."ColN"),
' (4) whether the program's own (headless) directive was present, and
' (5) DATALOG.9: Empty for a query by name, or the Boolean answer to a
' query written as one fact - or, since DATALOG.10, to one under (not ...).
' VLA_Tests_Query.TestDatalog was this function's own first caller; since
' METAPROOF.4 the proof corpus's tables reach it through the parity pins.
'
' Checks "baseRelations Is Nothing", not IsMissing(baseRelations) - a
' real, live-caught VBA trap: IsMissing only reliably detects an
' omitted argument for an Optional parameter typed As Variant. For a
' typed Optional Object parameter like this one, IsMissing returns
' False even when the caller omitted it entirely, so the omitted
' parameter's own default value (Nothing, for any omitted Object
' parameter) is the only thing that can be checked correctly. An
' omitted-so-False IsMissing here fell through to `Set relations =
' baseRelations` with baseRelations still Nothing, and the first
' VlaDictKeys call on it raised runtime error 424 ("Object required").
'
' DATALOG.5: headerMap (predicate's own folded name -> VLA_Relation.
' RangeColumnNames' own (folded, original) pair Collection) is built by
' the caller (DATALOG() UDF; VLA_Tests_Query's own pure tests build one
' by hand) BEFORE this function ever runs, the same call-ordering
' baseRelations already needed - threaded straight through to
' ParseProgram, which is where a keyed rule-body atom actually gets
' desugared. Omitted (Nothing) is treated as "no table has a header at
' all" (an empty VlaDict), never a crash - the same Is-Nothing-not-
' IsMissing discipline baseRelations above already established, for the
' identical reason (a typed Optional Object parameter).
'
' OPTIMIZE.2: this function is now the two-line half of a pair. It
' READS, and DatalogRunForms below RUNS - the whole of the old body,
' moved down unchanged. The split exists because OPTIMIZE.2 rewrites a
' (forbid ...)/(require ...) into an ordinary (rule ...) FORM and needs
' to hand the rewritten program over without serialising it back to
' text first: a read-write-read round trip would put VLA.VlaWriteForm
' into the path between what a user wrote and what this engine answers,
' where a writer bug becomes a wrong answer rather than a refusal.
'
' WHAT THE SEAM PROMISES, and it is deliberately the narrowest thing
' that works: "a program is a list of forms, and here is the entry that
' takes them." NOTHING about how a rule body is ground is exposed -
' EvalRuleBody, RunOneRulePass and RunFixpointForRules stay Private, as
' they were. OPTIMIZE.2 reaches DATALOG's own join by BEING a rule
' body, never by borrowing the join, which is why this file needed one
' entry point and not a grounding API.
Public Function DatalogRun(ByVal rulesText As String, Optional ByVal baseRelations As Object, Optional ByVal headerMap As Object) As Collection
    Set DatalogRun = DatalogRunForms(VLA.VlaReadForms(rulesText), baseRelations, headerMap)
End Function

' The same engine, entered one step later: the forms are already read.
' Every caller that has text calls DatalogRun above; a caller that BUILT
' a program calls this. The two share every line that follows.
Public Function DatalogRunForms(ByVal forms As Collection, Optional ByVal baseRelations As Object, Optional ByVal headerMap As Object) As Collection
    Dim relations As Object
    If baseRelations Is Nothing Then
        Set relations = VLA_Runtime.VlaDictNew()
    Else
        Set relations = baseRelations
    End If

    Dim hMap As Object
    If headerMap Is Nothing Then
        Set hMap = VLA_Runtime.VlaDictNew()
    Else
        Set hMap = headerMap
    End If

    Dim predArity As Object
    Set predArity = VLA_Runtime.VlaDictNew()
    Dim k As Variant
    For Each k In VLA_Runtime.VlaDictKeys(relations)
        ' DATALOG.11: a table argument may not be named as a text test.
        RefuseTextTestName CStr(k)
        RecordArity predArity, CStr(k), VLA_Relation.RelArity(VLA_Runtime.VlaDictGet(relations, k))
    Next k

    Dim facts As Collection, rules As Collection, queryName As String
    Dim headless As Boolean
    Dim queryAtom As Collection
    Dim queryNegated As Boolean
    ParseProgram forms, facts, rules, queryName, headless, hMap, relations, queryAtom, queryNegated

    Dim fa As Variant, factAtom As Collection
    For Each fa In facts
        Set factAtom = fa
        RecordArity predArity, AtomPred(factAtom), AtomArity(factAtom)
    Next fa
    Dim rr As Variant, ruleRec As Collection
    For Each rr In rules
        Set ruleRec = rr
        RecordArity predArity, AtomPred(ruleRec.Item(1)), AtomArity(ruleRec.Item(1))
        Dim ba As Variant
        For Each ba In ruleRec.Item(2)
            Dim baItem As Collection
            Set baItem = ba
            RecordArity predArity, AtomPred(BodyItemAtom(baItem)), AtomArity(BodyItemAtom(baItem))
        Next ba
    Next rr
    ' DATALOG.9: a query written as one fact uses its predicate like any
    ' other form does, so it is held to the same one-arity rule.
    If Not queryAtom Is Nothing Then RecordArity predArity, AtomPred(queryAtom), AtomArity(queryAtom)

    For Each fa In facts
        Set factAtom = fa
        Dim rel As Collection
        Set rel = GetOrCreateRelation(relations, AtomPred(factAtom), AtomArity(factAtom))
        Dim t() As Variant
        ReDim t(1 To AtomArity(factAtom))
        Dim ti As Long
        For ti = 1 To AtomArity(factAtom)
            t(ti) = ArgText(AtomArgAt(factAtom, ti))
        Next ti
        VLA_Relation.RelTryAdd rel, t
    Next fa

    ' every IDB head predicate is queryable as "zero rows", not
    ' "undefined", even before the fixpoint derives anything for it -
    ' GetOrCreateRelation is idempotent, so calling it again once rows
    ' actually exist is safe.
    For Each rr In rules
        Set ruleRec = rr
        GetOrCreateRelation relations, AtomPred(ruleRec.Item(1)), AtomArity(ruleRec.Item(1))
    Next rr

    ' DATALOG.8: before any rule runs. Facts, rule heads and table
    ' arguments are, by here, every name this program can ever define.
    RefuseUndefinedPredicates queryName, rules, relations

    ' DATALOG.14: after every refusal, before any rule runs. Placed here on
    ' purpose - it rewrites rules, and no refusal's wording may depend on
    ' whether it fired. It changes no predicate's name, arity or dependency
    ' edge, so ComputeStrata below sees the same graph either way.
    PushBoundArguments rules, relations, queryName, queryAtom

    RunStratifiedFixpoint rules, relations

    ' Unreachable since DATALOG.8, which refuses an undefined query name
    ' above, before evaluation, with this same id. Kept, not deleted: the
    ' alternative on a missing key is DATALOG()'s bare VlaDictGet, which
    ' says nothing.
    If Not VLA_Runtime.VlaDictHas(relations, queryName) Then
        VLA_Messages.RaiseMsg "datalog-query-unknown-predicate", "predicate", queryName, _
            "defined", DefinedNamesSentence(relations)
    End If

    ' The first rule (encounter order) whose own head names a given
    ' predicate lends that predicate its column names - X, Y, not
    ' Col1, Col2 - for the one case Datalog's own positional-only
    ' predicates actually have real names to offer. A predicate with
    ' no defining rule (a raw fact or table relation, queried
    ' directly) has no such names; VlaDictHas below correctly stays
    ' False for it, and DATALOG falls back to its own generic headers.
    Dim headNamesByPred As Object
    Set headNamesByPred = VLA_Runtime.VlaDictNew()
    For Each rr In rules
        Set ruleRec = rr
        Dim hAtom As Collection
        Set hAtom = ruleRec.Item(1)
        Dim hp As String
        hp = AtomPred(hAtom)
        If Not VLA_Runtime.VlaDictHas(headNamesByPred, hp) Then
            Dim names() As Variant
            ReDim names(1 To AtomArity(hAtom))
            Dim hi3 As Long
            For hi3 = 1 To AtomArity(hAtom)
                names(hi3) = ArgText(AtomArgAt(hAtom, hi3))
            Next hi3
            VLA_Runtime.VlaDictSet headNamesByPred, hp, names
        End If
    Next rr

    Dim outp As New Collection
    outp.Add queryName
    outp.Add relations
    If VLA_Runtime.VlaDictHas(headNamesByPred, queryName) Then
        outp.Add VLA_Runtime.VlaDictGet(headNamesByPred, queryName)
    Else
        outp.Add Empty
    End If
    outp.Add headless
    ' DATALOG.9: Empty for a query by name. For a query written as one fact,
    ' whether the queried relation holds it, decided after the whole fixpoint
    ' by the same match a rule body makes (this module's header). DATALOG.10:
    ' for one written under (not ...), that match inverted - TRUE when the
    ' relation holds no row the atom matches.
    If queryAtom Is Nothing Then
        outp.Add Empty
    Else
        Dim answerRel As Collection
        Set answerRel = VLA_Runtime.VlaDictGet(relations, queryName)
        Dim matched As Boolean
        matched = (VLA_Relation.RelCount(FilterAtomRelation(answerRel, queryAtom)) > 0)
        If queryNegated Then
            outp.Add (Not matched)
        Else
            outp.Add matched
        End If
    End If
    Set DatalogRunForms = outp
End Function

' =====================================================================
'  OPTIMIZE.3 slice 1: THE INTEGER GROUNDER
' =====================================================================
'
'  WHAT IT IS. A second evaluator of THIS module's own parsed rules - not a
'  second parser. OPTIMIZE grounds its choices and its constraints by
'  writing them as ordinary rules over relations already in hand (the
'  certain part, then the choice pools), and this evaluates each such rule
'  once, over integer relations (VLA_Relation's VlaSymbols ids), where
'  EvalRuleBody builds a Variant array, a string key and a dictionary entry
'  for every row a join produces - about 7.6 us a produced row, measured by
'  the OPTIMIZE.3 pre-flight after DATALOG.14 had removed everything else.
'  The owner's calls, 2026-09-24: build it in this item rather than defer
'  it (OPTIMIZE.3's fork 2), here in DATALOG as the item's first slice.
'
'  WHAT IT SHARES, WHICH IS EVERYTHING BUT THE LOOPS. The rules are read by
'  ParseProgram - keyed atoms desugared, every refusal DATALOG's own,
'  CheckRuleSafety applied - and held to the arity and undefined-name rules
'  DatalogRunForms applies, in its order. Only EVALUATION differs, and only
'  for four body-item kinds: a positive atom (a hash join), a negated atom
'  (an anti-join), a comparison and a text test (filters). Any other kind -
'  let, count, sum, textjoin, or one added after this - sends the WHOLE rule
'  to EvalRuleBody itself, so a new DATALOG body item can never be
'  evaluated here by accident.
'
'  WHAT MAKES IT THE SAME ANSWER, row for row and in order:
'    identity - a symbol id is a spelling, CStr's text, which is exactly
'      what TupleKey and PartialKey compare;
'    order - a join builds on the smaller side and probes with the larger,
'      as RelJoin chooses (ties to the left), and each bucket keeps its
'      insertion order, so rows come out in RelJoin's order; the head keeps
'      each row's first occurrence, which is what RunOneRulePass's
'      RelTryAdd keeps;
'    values - a comparison or a text test calls the same CompareValues,
'      BuiltinOperandIsNumeric, DatalogValueText and TextTestHolds, on each
'      symbol's value. When one spelling stands for two different values
'      (VlaSymbols.ambiguous), a rule that reads values goes to EvalRuleBody
'      instead, because one rep could not stand for both.
'  No intermediate row needs de-duplicating: rows so far are distinct, a
'  relation's rows are distinct, and two relation rows that join one row
'  differ in some column only a NEW variable can hold - so what
'  ProjectAfterJoin's RelTryAdd would absorb never arises.
'
'  WHAT IT MAY BE GIVEN. Rules that read only relations already in hand:
'  none may read what another rule of the same batch derives, and no head
'  may name a relation that already exists. That is what makes ONE pass of
'  each rule the whole answer - a non-recursive rule's fixpoint over fixed
'  relations is its first round, and its second round finds no delta - and
'  it is exactly the shape OPTIMIZE generates. Either condition broken is a
'  caller's defect, refused as one (datalog-ground-internal).
'
'  PushBoundArguments is not run: a batch has no recursive rule for it to
'  specialise. Keeping a narrowed relation honest ACROSS OPTIMIZE's passes
'  is the caller's job.
'
'  OPTIMIZE.3 slice 3 adds three things a caller may ask for, and only
'  OPTIMIZE asks. A PLANNED body is walked in the order PlanBodyItems
'  gives - the atom matching fewest rows first, then always the smallest
'  that shares a name with what is joined - so a rule written as "every
'  shift of a person against every other, then (next S T)" is grounded
'  as next first; the rows are the same set, in the planned order rather
'  than RelJoin's. A STEP CEILING and a TOTAL CEILING bound the rows
'  laid out (the declarations section says what counts): before a join
'  makes a row, its rows are known - at most the product of its two
'  sides, and, when that could pass what is left, counted exactly from
'  the keys - so no step past a ceiling is ever made. A rule the integer
'  path cannot evaluate is held to them by the rows it makes, after the
'  fact, since EvalRuleBody's own steps are not seen here. rowsBefore
'  carries a count on from an earlier call, so two passes share one
'  total. A ceiling passed stops the call; DatalogGroundOverflow says
'  where. Without them - every call before slice 3, and every parity pin
'  - the grounder is slice 1's, answer for answer.
'
'  Returns one item per rule, in written order: Array(head predicate,
'  arity, row count, rows), rows an integer relation in VLA_Relation's
'  layout (row r, 0-based, column c at r * arity + c; element 0 unused).
'  variantOnly sends every rule through EvalRuleBody - the parity pins run
'  each rule both ways and require the two to agree. A call a ceiling
'  stopped returns the rules before the one it stopped in, and nothing
'  of that one.
Public Function DatalogGroundRules(ByVal ruleForms As Collection, ByVal relations As Object, _
                                   ByVal headerMap As Object, ByRef syms As VlaSymbols, _
                                   Optional ByVal variantOnly As Boolean = False, _
                                   Optional ByVal planned As Boolean = False, _
                                   Optional ByVal stepCeiling As Double = 0, _
                                   Optional ByVal totalCeiling As Double = 0, _
                                   Optional ByVal rowsBefore As Double = 0) As Collection
    Dim outp As Collection
    Set outp = New Collection
    Set DatalogGroundRules = outp
    mGroundIntegerRules = 0
    mGroundVariantRules = 0
    mPlanned = planned
    mCeilStep = stepCeiling
    mCeilTotal = totalCeiling
    mRowsLaid = rowsBefore
    mPeakStep = 0
    mOverKind = 0
    mOverRule = 0
    If ruleForms.Count = 0 Then Exit Function

    ' The run's own dictionary: a head relation created below can never
    ' reach the caller's (OPTIMIZE.2's lesson about a reused dictionary).
    Dim rels As Object
    Set rels = VLA_Runtime.VlaDictNew()
    Dim predArity As Object
    Set predArity = VLA_Runtime.VlaDictNew()
    Dim k As Variant
    For Each k In VLA_Runtime.VlaDictKeys(relations)
        RefuseTextTestName CStr(k)
        VLA_Runtime.VlaDictSet rels, CStr(k), VLA_Runtime.VlaDictGet(relations, k)
        RecordArity predArity, CStr(k), VLA_Relation.RelArity(VLA_Runtime.VlaDictGet(relations, k))
    Next k
    Dim hMap As Object
    If headerMap Is Nothing Then
        Set hMap = VLA_Runtime.VlaDictNew()
    Else
        Set hMap = headerMap
    End If

    ' ParseProgram reads a PROGRAM, which has exactly one query, so the
    ' batch is given a placeholder. Nothing looks its name up.
    Dim forms As Collection
    Set forms = New Collection
    Dim f As Variant
    For Each f In ruleForms
        forms.Add f
    Next f
    Dim qForm As Collection
    Set qForm = New Collection
    qForm.Add "query"
    qForm.Add "vla-ground-query"
    forms.Add qForm

    Dim facts As Collection, rules As Collection, queryName As String
    Dim headless As Boolean, queryAtom As Collection, queryNegated As Boolean
    ParseProgram forms, facts, rules, queryName, headless, hMap, rels, queryAtom, queryNegated
    If facts.Count > 0 Then
        VLA_Messages.RaiseMsg "datalog-ground-internal", "detail", "a (fact ...) among the rules to ground"
    End If
    If rules.Count = 0 Then Exit Function

    Dim heads As Object
    Set heads = VLA_Runtime.VlaDictNew()
    Dim rr As Variant, ruleRec As Collection
    Dim ba As Variant, baItem As Collection
    Dim hp As String
    For Each rr In rules
        Set ruleRec = rr
        hp = AtomPred(ruleRec.Item(1))
        If VLA_Runtime.VlaDictHas(rels, hp) Then
            VLA_Messages.RaiseMsg "datalog-ground-internal", "detail", _
                "a rule whose head '" & hp & "' is already a relation"
        End If
        VLA_Runtime.VlaDictSet heads, hp, True
        RecordArity predArity, hp, AtomArity(ruleRec.Item(1))
        For Each ba In ruleRec.Item(2)
            Set baItem = ba
            RecordArity predArity, AtomPred(BodyItemAtom(baItem)), AtomArity(BodyItemAtom(baItem))
        Next ba
    Next rr
    ' No rule may read what the batch itself derives - the condition that
    ' makes one pass the answer.
    For Each rr In rules
        Set ruleRec = rr
        For Each ba In ruleRec.Item(2)
            Set baItem = ba
            Select Case BodyItemKind(baItem)
            Case BI_POS, BI_NOT, BI_COUNT, BI_SUM, BI_JOIN
                If VLA_Runtime.VlaDictHas(heads, AtomPred(BodyItemAtom(baItem))) Then
                    VLA_Messages.RaiseMsg "datalog-ground-internal", "detail", _
                        "a rule that reads '" & AtomPred(BodyItemAtom(baItem)) & "', which the same batch derives"
                End If
            End Select
        Next ba
    Next rr
    For Each rr In rules
        Set ruleRec = rr
        GetOrCreateRelation rels, AtomPred(ruleRec.Item(1)), AtomArity(ruleRec.Item(1))
    Next rr
    Set ruleRec = rules.Item(1)
    RefuseUndefinedPredicates AtomPred(ruleRec.Item(1)), rules, rels

    Dim cache As Object
    Set cache = VLA_Runtime.VlaDictNew()
    Dim rows() As Long
    Dim nRows As Long
    Dim ruleNo As Long
    For Each rr In rules
        Set ruleRec = rr
        ruleNo = ruleNo + 1
        GroundOneRule ruleRec, rels, cache, syms, variantOnly, rows, nRows
        If mOverKind <> 0 Then
            mOverRule = ruleNo
            Exit Function
        End If
        outp.Add Array(AtomPred(ruleRec.Item(1)), AtomArity(ruleRec.Item(1)), nRows, rows)
    Next rr
End Function

' One rule, down whichever path can give its answer. A rule of joins and
' anti-joins alone reads only identities, so it is exact whatever the data;
' a comparison or a text test reads VALUES, so it needs every spelling to
' stand for one value - the table unambiguous once this rule's own
' relations are interned; and any other body-item kind is EvalRuleBody's.
Private Sub GroundOneRule(ByVal ruleRec As Collection, ByVal rels As Object, ByVal cache As Object, _
                          ByRef syms As VlaSymbols, ByVal variantOnly As Boolean, _
                          ByRef rows() As Long, ByRef nRows As Long)
    Dim useInt As Boolean
    useInt = Not variantOnly
    Dim readsValues As Boolean
    Dim b As Variant, item As Collection
    For Each b In ruleRec.Item(2)
        Set item = b
        Select Case BodyItemKind(item)
        Case BI_POS, BI_NOT
            If useInt Then EnsureIntRelation AtomPred(BodyItemAtom(item)), rels, cache, syms
        Case BI_CMP, BI_TEXT
            readsValues = True
        Case Else
            useInt = False
        End Select
    Next b
    If useInt And readsValues And syms.ambiguous Then useInt = False
    If useInt Then
        mGroundIntegerRules = mGroundIntegerRules + 1
        GroundRuleInteger ruleRec, cache, syms, rows, nRows
    Else
        mGroundVariantRules = mGroundVariantRules + 1
        GroundRuleVariant ruleRec, rels, syms, rows, nRows
    End If
End Sub

' The last DatalogGroundRules call's two counts - see the declarations
' section. Public for the pins alone.
Public Function DatalogGroundIntegerRules() As Long
    VLA_Provenance.VlaClosedToCells "DatalogGroundIntegerRules"
    DatalogGroundIntegerRules = mGroundIntegerRules
End Function

Public Function DatalogGroundVariantRules() As Long
    VLA_Provenance.VlaClosedToCells "DatalogGroundVariantRules"
    DatalogGroundVariantRules = mGroundVariantRules
End Function

' OPTIMIZE.3 slice 3: the last call's rows laid out - counted on from its
' rowsBefore - and its largest step.
Public Function DatalogGroundRowsLaid() As Double
    DatalogGroundRowsLaid = mRowsLaid
End Function

Public Function DatalogGroundPeakStep() As Double
    DatalogGroundPeakStep = mPeakStep
End Function

' Empty unless a ceiling stopped the last call. Otherwise: (0) which
' ceiling, DATALOG_GROUND_OVER_STEP or _TOTAL; (1) the rule it stopped
' in, its 1-based place in the batch; (2) the rows laid out by then,
' that step included; (3) the step's own rows - a join's, or the rule's
' when the rule was EvalRuleBody's; (4) the rows the join started from;
' (5) the joined atom's own rows, after its constants; (6) True when that
' atom shared no name with them; (7) True when it was the rule's first
' atom, with nothing before it; (8) True when EvalRuleBody made the rows;
' (9) the atom's predicate.
Public Function DatalogGroundOverflow() As Variant
    If mOverKind = 0 Then Exit Function
    DatalogGroundOverflow = Array(mOverKind, mOverRule, mOverRows, mOverStepRows, mOverAccRows, _
                                  mOverAtomRows, mOverApart, mOverFirst, mOverVariant, mOverPred)
End Function

' One rule through EvalRuleBody itself, the reference evaluator, with its
' head rows then interned and kept in first-occurrence order - what
' RunOneRulePass's RelTryAdd keeps. A variable's value is interned as a
' value (it came from a relation, a let or an aggregate); a constant the
' head writes is interned as a spelling, so a rule's own "3" never claims
' a spelling a Table's 3 should.
Private Sub GroundRuleVariant(ByVal ruleRec As Collection, ByVal rels As Object, ByRef syms As VlaSymbols, _
                              ByRef rows() As Long, ByRef nRows As Long)
    Dim headAtom As Collection
    Set headAtom = ruleRec.Item(1)
    Dim w As Long
    w = AtomArity(headAtom)
    Dim isConst() As Boolean
    ReDim isConst(1 To w)
    Dim i As Long
    For i = 1 To w
        isConst(i) = Not ArgIsVar(AtomArgAt(headAtom, i))
    Next i
    Dim emptyDeltas As Object
    Set emptyDeltas = VLA_Runtime.VlaDictNew()
    Dim derived As Collection
    Set derived = EvalRuleBody(headAtom, ruleRec.Item(2), 0, rels, emptyDeltas)

    Dim cand() As Long
    ReDim cand(1 To w)
    Dim setSlot() As Long, setMask As Long
    IntSetInit setSlot, setMask, derived.Count
    nRows = 0
    ReDim rows(0 To 0)
    Dim t As Variant, arr() As Variant
    For Each t In derived
        arr = t
        For i = 1 To w
            If isConst(i) Then
                cand(i) = VLA_Relation.VlaSymInternSpelling(syms, CStr(arr(i)))
            Else
                cand(i) = VLA_Relation.VlaSymIntern(syms, arr(i))
            End If
        Next i
        IntSetAddRow rows, nRows, w, cand, setSlot, setMask
    Next t
    ReDim Preserve rows(0 To nRows * w)

    ' OPTIMIZE.3 slice 3: EvalRuleBody's own steps are not seen from
    ' here, so such a rule is held to the ceilings by the rows it made -
    ' after the fact, the work already done. Its rows are its one step.
    mRowsLaid = mRowsLaid + nRows
    If nRows > mPeakStep Then mPeakStep = nRows
    If mCeilStep > 0 And nRows > mCeilStep Then
        mOverKind = DATALOG_GROUND_OVER_STEP
    ElseIf mCeilTotal > 0 And mRowsLaid > mCeilTotal Then
        mOverKind = DATALOG_GROUND_OVER_TOTAL
    End If
    If mOverKind <> 0 Then
        mOverRows = mRowsLaid
        mOverStepRows = nRows
        mOverAccRows = 0
        mOverAtomRows = 0
        mOverApart = False
        mOverFirst = False
        mOverVariant = True
        mOverPred = AtomPred(headAtom)
    End If
End Sub

' One rule over integer relations: EvalRuleBody's walk, item by item, with
' the rows so far held as one Long array (acc, accW columns, accN rows) and
' the join identity RelUnit is - one row of no columns - as the start.
Private Sub GroundRuleInteger(ByVal ruleRec As Collection, ByVal cache As Object, ByRef syms As VlaSymbols, _
                              ByRef rows() As Long, ByRef nRows As Long)
    Dim headAtom As Collection
    Set headAtom = ruleRec.Item(1)
    Dim bodyItems As Collection
    If mPlanned Then
        Set bodyItems = PlanBodyItems(ruleRec.Item(2), cache, syms)
    Else
        Set bodyItems = ruleRec.Item(2)
    End If
    nRows = 0
    ReDim rows(0 To 0)

    Dim acc() As Long, accW As Long, accN As Long
    ReDim acc(0 To 0)
    accW = 0
    accN = 1
    Dim colOf As Object
    Set colOf = VLA_Runtime.VlaDictNew()
    ' What a comparison and a text test need to know about each symbol's
    ' value, worked out the first time a row asks and kept for the rest.
    ' The table cannot grow while the body is walked: constants are looked
    ' up there, never interned.
    Dim numKnown() As Byte, dvKnown() As Byte, dvText() As String
    ReDim numKnown(0 To syms.n)
    ReDim dvKnown(0 To syms.n)
    ReDim dvText(0 To syms.n)

    Dim bi As Long
    Dim item As Collection, atom As Collection
    For bi = 1 To bodyItems.Count
        Set item = bodyItems.Item(bi)
        Set atom = BodyItemAtom(item)
        Select Case BodyItemKind(item)
        Case BI_POS
            IntJoinAtom atom, colOf, cache, syms, acc, accW, accN
            ' A ceiling stopped the step before it made a row.
            If mOverKind <> 0 Then Exit Sub
            mRowsLaid = mRowsLaid + accN
            If accN > mPeakStep Then mPeakStep = accN
        Case BI_NOT
            IntAntiJoinAtom atom, colOf, cache, syms, acc, accW, accN
        Case BI_CMP
            IntCompareFilter atom, colOf, syms, numKnown, acc, accW, accN
        Case BI_TEXT
            IntTextFilter atom, colOf, syms, dvKnown, dvText, (BodyItemExtra(item) = "not"), acc, accW, accN
        End Select
        If accN = 0 Then Exit Sub
    Next bi

    ' The head, as EvalRuleBody builds it: a variable from its column, a
    ' constant as its own spelling.
    Dim w As Long
    w = AtomArity(headAtom)
    Dim hCol() As Long, hConst() As Long
    ReDim hCol(1 To w)
    ReDim hConst(1 To w)
    Dim i As Long
    Dim ha As Collection
    For i = 1 To w
        Set ha = AtomArgAt(headAtom, i)
        If ArgIsVar(ha) Then
            hCol(i) = CLng(VLA_Runtime.VlaDictGet(colOf, ArgText(ha)))
        Else
            hConst(i) = VLA_Relation.VlaSymInternSpelling(syms, ArgText(ha))
        End If
    Next i
    Dim cand() As Long
    ReDim cand(1 To w)
    Dim setSlot() As Long, setMask As Long
    IntSetInit setSlot, setMask, accN
    Dim r As Long, rowBase As Long
    For r = 1 To accN
        rowBase = (r - 1) * accW
        For i = 1 To w
            If hCol(i) > 0 Then
                cand(i) = acc(rowBase + hCol(i))
            Else
                cand(i) = hConst(i)
            End If
        Next i
        IntSetAddRow rows, nRows, w, cand, setSlot, setMask
    Next r
    ReDim Preserve rows(0 To nRows * w)

    ' OPTIMIZE.3 slice 3: the rule's own rows are laid out too. There are
    ' no more of them than the rows its last step made, which the step
    ' ceiling already held, so only the total can pass here.
    mRowsLaid = mRowsLaid + nRows
    If mCeilTotal > 0 And mRowsLaid > mCeilTotal Then
        mOverKind = DATALOG_GROUND_OVER_TOTAL
        mOverRows = mRowsLaid
        mOverStepRows = nRows
        mOverAccRows = 0
        mOverAtomRows = 0
        mOverApart = False
        mOverFirst = False
        mOverVariant = False
        mOverPred = AtomPred(headAtom)
    End If
End Sub

' A positive atom. Its relation is first filtered by the atom's own
' constants and repeated variables (FilterAtomRelation's checks, the same
' positions), then hash-joined with the rows so far on the variables
' already bound (BuildJoinPlan's columns): built on the SMALLER side and
' probed with the larger, ties to the left, exactly as RelJoin chooses, so
' the rows come out in RelJoin's order. Each output row is the row so far
' plus one column per variable this atom binds (ProjectAfterJoin's
' projection), and those variables then join colOf in position order.
Private Sub IntJoinAtom(ByVal atom As Collection, ByVal colOf As Object, ByVal cache As Object, _
                        ByRef syms As VlaSymbols, ByRef acc() As Long, ByRef accW As Long, ByRef accN As Long)
    Dim k As Long, n As Long
    Dim rel() As Long
    IntRelationOf AtomPred(atom), cache, k, n, rel

    ' The atom's plan, worked out once. Arrays are sized k + 1 so an atom
    ' with none of a kind never meets an inverted ReDim.
    Dim cPos() As Long, cId() As Long, nC As Long
    Dim qPos() As Long, qOf() As Long, nQ As Long
    Dim keyAcc() As Long, keyPos() As Long, nKey As Long
    Dim newPos() As Long, nNew As Long
    ReDim cPos(1 To k + 1): ReDim cId(1 To k + 1)
    ReDim qPos(1 To k + 1): ReDim qOf(1 To k + 1)
    ReDim keyAcc(1 To k + 1): ReDim keyPos(1 To k + 1)
    ReDim newPos(1 To k + 1)
    Dim newNames As Collection
    Set newNames = New Collection
    Dim seen As Object
    Set seen = VLA_Runtime.VlaDictNew()
    Dim p As Long
    Dim a As Collection
    Dim nm As String
    For p = 1 To k
        Set a = AtomArgAt(atom, p)
        If Not ArgIsVar(a) Then
            ' A constant no relation value spells gets id 0, which no row
            ' holds - the atom matches nothing, as PlanMatches would find.
            nC = nC + 1
            cPos(nC) = p
            cId(nC) = VLA_Relation.VlaSymFind(syms, ArgText(a))
        Else
            nm = ArgText(a)
            If VLA_Runtime.VlaDictHas(seen, nm) Then
                nQ = nQ + 1
                qPos(nQ) = p
                qOf(nQ) = CLng(VLA_Runtime.VlaDictGet(seen, nm))
            Else
                VLA_Runtime.VlaDictSet seen, nm, p
                If VLA_Runtime.VlaDictHas(colOf, nm) Then
                    nKey = nKey + 1
                    keyAcc(nKey) = CLng(VLA_Runtime.VlaDictGet(colOf, nm))
                    keyPos(nKey) = p
                Else
                    nNew = nNew + 1
                    newPos(nNew) = p
                    newNames.Add nm
                End If
            End If
        End If
    Next p

    ' The filter: which rows of the relation this atom can match, in the
    ' relation's own order (0-based row numbers).
    Dim fIdx() As Long, fN As Long
    ReDim fIdx(0 To n)
    Dim ri As Long, rb As Long, j As Long
    Dim ok As Boolean
    For ri = 0 To n - 1
        rb = ri * k
        ok = True
        For j = 1 To nC
            If rel(rb + cPos(j)) <> cId(j) Then
                ok = False
                Exit For
            End If
        Next j
        If ok Then
            For j = 1 To nQ
                If rel(rb + qPos(j)) <> rel(rb + qOf(j)) Then
                    ok = False
                    Exit For
                End If
            Next j
        End If
        If ok Then
            fN = fN + 1
            fIdx(fN) = ri
        End If
    Next ri
    If fN = 0 Then
        accN = 0
        Exit Sub
    End If

    ' OPTIMIZE.3 slice 3: the ceilings, before a row of this step is made.
    ' It makes at most accN * fN rows; when that could pass what is left,
    ' IntJoinCount counts them exactly from the keys, still making none.
    ' A step past a ceiling is not made at all - the caller is told why.
    If mCeilStep > 0 Or mCeilTotal > 0 Then
        Dim room As Double
        room = -1
        If mCeilStep > 0 Then room = mCeilStep
        If mCeilTotal > 0 Then
            If room < 0 Or mCeilTotal - mRowsLaid < room Then room = mCeilTotal - mRowsLaid
        End If
        Dim stepRows As Double
        stepRows = CDbl(accN) * CDbl(fN)
        If stepRows > room Then
            If nKey > 0 Then stepRows = IntJoinCount(acc, accW, accN, keyAcc, nKey, rel, k, fIdx, fN, keyPos)
            If mCeilStep > 0 And stepRows > mCeilStep Then
                mOverKind = DATALOG_GROUND_OVER_STEP
            ElseIf mCeilTotal > 0 And mRowsLaid + stepRows > mCeilTotal Then
                mOverKind = DATALOG_GROUND_OVER_TOTAL
            End If
            If mOverKind <> 0 Then
                mOverRows = mRowsLaid + stepRows
                mOverStepRows = stepRows
                mOverAccRows = accN
                mOverAtomRows = fN
                mOverApart = (nKey = 0)
                mOverFirst = (accW = 0)
                mOverVariant = False
                mOverPred = AtomPred(atom)
                Exit Sub
            End If
        End If
    End If

    ' The index over the build side: a chain per slot, appended at its
    ' tail, so equal keys keep their insertion order as RelJoin's buckets
    ' do. Different keys may share a chain; the probe compares every key.
    Dim buildLeft As Boolean
    buildLeft = (accN <= fN)
    Dim bN As Long
    If buildLeft Then bN = accN Else bN = fN
    Dim size As Long
    size = 1024
    Do While size < 2 * bN
        size = size * 2
    Loop
    Dim mask As Long
    mask = size - 1
    Dim hd() As Long, tl() As Long, nx() As Long
    ReDim hd(0 To mask)
    ReDim tl(0 To mask)
    ReDim nx(0 To bN)
    Dim e As Long, h As Long, s As Long, eb As Long
    For e = 1 To bN
        h = 5381
        If buildLeft Then
            eb = (e - 1) * accW
            For j = 1 To nKey
                h = IntHashStep(h, acc(eb + keyAcc(j)))
            Next j
        Else
            eb = fIdx(e) * k
            For j = 1 To nKey
                h = IntHashStep(h, rel(eb + keyPos(j)))
            Next j
        End If
        s = h And mask
        If hd(s) = 0 Then
            hd(s) = e
        Else
            nx(tl(s)) = e
        End If
        tl(s) = e
    Next e

    ' The probe, in the probe side's own order.
    Dim newW As Long
    newW = accW + nNew
    Dim outA() As Long, outN As Long
    ReDim outA(0 To 0)
    Dim pN As Long
    If buildLeft Then pN = fN Else pN = accN
    Dim pr As Long, pb As Long, ab As Long, relB As Long, ob As Long
    Dim c As Long
    Dim same As Boolean
    For pr = 1 To pN
        h = 5381
        If buildLeft Then
            pb = fIdx(pr) * k
            For j = 1 To nKey
                h = IntHashStep(h, rel(pb + keyPos(j)))
            Next j
        Else
            pb = (pr - 1) * accW
            For j = 1 To nKey
                h = IntHashStep(h, acc(pb + keyAcc(j)))
            Next j
        End If
        e = hd(h And mask)
        Do While e <> 0
            If buildLeft Then
                ab = (e - 1) * accW
                relB = pb
            Else
                ab = pb
                relB = fIdx(e) * k
            End If
            same = True
            For j = 1 To nKey
                If acc(ab + keyAcc(j)) <> rel(relB + keyPos(j)) Then
                    same = False
                    Exit For
                End If
            Next j
            If same Then
                outN = outN + 1
                EnsureRowCapacity outA, outN, newW
                ob = (outN - 1) * newW
                For c = 1 To accW
                    outA(ob + c) = acc(ab + c)
                Next c
                For c = 1 To nNew
                    outA(ob + accW + c) = rel(relB + newPos(c))
                Next c
            End If
            e = nx(e)
        Loop
    Next pr

    Dim oldW As Long
    oldW = accW
    acc = outA
    accW = newW
    accN = outN
    For c = 1 To nNew
        VLA_Runtime.VlaDictSet colOf, CStr(newNames.Item(c)), oldW + c
    Next c
End Sub

' OPTIMIZE.3 slice 3: how many rows the join IntJoinAtom is about to make
' will make, counted without making one. The smaller side's keys go into a
' table once each, with how many of that side's rows carry them; the
' larger side's keys are then looked up and those counts summed - linear
' in the two sides however large the product, so a step of a billion rows
' costs no more to count than its inputs. The sides and the hash are
' IntJoinAtom's own.
Private Function IntJoinCount(ByRef acc() As Long, ByVal accW As Long, ByVal accN As Long, _
                              ByRef keyAcc() As Long, ByVal nKey As Long, ByRef rel() As Long, _
                              ByVal k As Long, ByRef fIdx() As Long, ByVal fN As Long, _
                              ByRef keyPos() As Long) As Double
    Dim buildLeft As Boolean
    buildLeft = (accN <= fN)
    Dim bN As Long, pN As Long
    If buildLeft Then
        bN = accN
        pN = fN
    Else
        bN = fN
        pN = accN
    End If
    Dim size As Long
    size = 1024
    Do While size < 2 * bN
        size = size * 2
    Loop
    Dim mask As Long
    mask = size - 1
    ' slotE: the first build row (1-based) carrying the key that lives in
    ' this slot, 0 when the slot is empty; slotN: how many carry it.
    Dim slotE() As Long, slotN() As Long
    ReDim slotE(0 To mask)
    ReDim slotN(0 To mask)
    Dim e As Long, pr As Long, j As Long, s As Long, h As Long
    Dim eb As Long, fb As Long
    Dim same As Boolean
    For e = 1 To bN
        h = 5381
        If buildLeft Then
            eb = (e - 1) * accW
            For j = 1 To nKey
                h = IntHashStep(h, acc(eb + keyAcc(j)))
            Next j
        Else
            eb = fIdx(e) * k
            For j = 1 To nKey
                h = IntHashStep(h, rel(eb + keyPos(j)))
            Next j
        End If
        s = h And mask
        Do
            If slotE(s) = 0 Then
                slotE(s) = e
                slotN(s) = 1
                Exit Do
            End If
            same = True
            If buildLeft Then
                fb = (slotE(s) - 1) * accW
                For j = 1 To nKey
                    If acc(fb + keyAcc(j)) <> acc(eb + keyAcc(j)) Then
                        same = False
                        Exit For
                    End If
                Next j
            Else
                fb = fIdx(slotE(s)) * k
                For j = 1 To nKey
                    If rel(fb + keyPos(j)) <> rel(eb + keyPos(j)) Then
                        same = False
                        Exit For
                    End If
                Next j
            End If
            If same Then
                slotN(s) = slotN(s) + 1
                Exit Do
            End If
            s = (s + 1) And mask
        Loop
    Next e
    Dim total As Double
    For pr = 1 To pN
        h = 5381
        If buildLeft Then
            eb = fIdx(pr) * k
            For j = 1 To nKey
                h = IntHashStep(h, rel(eb + keyPos(j)))
            Next j
        Else
            eb = (pr - 1) * accW
            For j = 1 To nKey
                h = IntHashStep(h, acc(eb + keyAcc(j)))
            Next j
        End If
        s = h And mask
        Do While slotE(s) <> 0
            same = True
            If buildLeft Then
                fb = (slotE(s) - 1) * accW
                For j = 1 To nKey
                    If acc(fb + keyAcc(j)) <> rel(eb + keyPos(j)) Then
                        same = False
                        Exit For
                    End If
                Next j
            Else
                fb = fIdx(slotE(s)) * k
                For j = 1 To nKey
                    If rel(fb + keyPos(j)) <> acc(eb + keyAcc(j)) Then
                        same = False
                        Exit For
                    End If
                Next j
            End If
            If same Then
                total = total + slotN(s)
                Exit Do
            End If
            s = (s + 1) And mask
        Loop
    Next pr
    IntJoinCount = total
End Function

' OPTIMIZE.3 slice 3: how many rows of its relation a positive atom matches
' on its own - by its constants and any name it repeats - which is what a
' planned body ranks its atoms by. IntJoinAtom's own filter, counted.
Private Function IntAtomMatchCount(ByVal atom As Collection, ByVal cache As Object, _
                                   ByRef syms As VlaSymbols) As Long
    Dim k As Long, n As Long
    Dim rel() As Long
    IntRelationOf AtomPred(atom), cache, k, n, rel
    Dim cPos() As Long, cId() As Long, nC As Long
    Dim qPos() As Long, qOf() As Long, nQ As Long
    ReDim cPos(1 To k + 1): ReDim cId(1 To k + 1)
    ReDim qPos(1 To k + 1): ReDim qOf(1 To k + 1)
    Dim seen As Object
    Set seen = VLA_Runtime.VlaDictNew()
    Dim p As Long
    Dim a As Collection
    Dim nm As String
    For p = 1 To k
        Set a = AtomArgAt(atom, p)
        If Not ArgIsVar(a) Then
            nC = nC + 1
            cPos(nC) = p
            cId(nC) = VLA_Relation.VlaSymFind(syms, ArgText(a))
        Else
            nm = ArgText(a)
            If VLA_Runtime.VlaDictHas(seen, nm) Then
                nQ = nQ + 1
                qPos(nQ) = p
                qOf(nQ) = CLng(VLA_Runtime.VlaDictGet(seen, nm))
            Else
                VLA_Runtime.VlaDictSet seen, nm, p
            End If
        End If
    Next p
    If nC = 0 And nQ = 0 Then
        IntAtomMatchCount = n
        Exit Function
    End If
    Dim ri As Long, rb As Long, j As Long, cnt As Long
    Dim ok As Boolean
    For ri = 0 To n - 1
        rb = ri * k
        ok = True
        For j = 1 To nC
            If rel(rb + cPos(j)) <> cId(j) Then
                ok = False
                Exit For
            End If
        Next j
        If ok Then
            For j = 1 To nQ
                If rel(rb + qPos(j)) <> rel(rb + qOf(j)) Then
                    ok = False
                    Exit For
                End If
            Next j
        End If
        If ok Then cnt = cnt + 1
    Next ri
    IntAtomMatchCount = cnt
End Function

' OPTIMIZE.3 slice 3: the order a PLANNED body is walked in. Written order
' pairs rows in whatever order the rule was written, and "(forbid (assign
' S P) (assign T P) (next S T))" written so pairs every shift of a person
' with every other before (next S T) can drop one - 352,800 rows at the
' reference roster, where 4,150 survive. So: the positive atom matching
' the fewest rows first; then, again and again, the one matching fewest
' among those that share a name with what is joined so far, or - when
' none does - among all that are left; a tie to the one written first.
' An atom of constants alone shares nothing and needs nothing - it matches
' one row or none - so it competes from the start, where it is cheapest.
' Each filter (a negated atom, a comparison, a text test) goes in as soon
' as every name it reads is bound, in written order, which keeps the body
' as safe as CheckRuleSafety found it. Only rules on the integer path are
' planned; their items are those four kinds alone.
Private Function PlanBodyItems(ByVal bodyItems As Collection, ByVal cache As Object, _
                               ByRef syms As VlaSymbols) As Collection
    Dim outp As Collection
    Set outp = New Collection
    Dim n As Long
    n = bodyItems.Count
    If n = 0 Then
        Set PlanBodyItems = outp
        Exit Function
    End If
    Dim isPos() As Boolean, used() As Boolean, size() As Long
    ReDim isPos(1 To n)
    ReDim used(1 To n)
    ReDim size(1 To n)
    Dim names() As Collection
    ReDim names(1 To n)
    Dim i As Long, p As Long
    Dim item As Collection, atom As Collection
    For i = 1 To n
        Set item = bodyItems.Item(i)
        Set atom = BodyItemAtom(item)
        Set names(i) = New Collection
        For p = 1 To AtomArity(atom)
            If ArgIsVar(AtomArgAt(atom, p)) Then names(i).Add ArgText(AtomArgAt(atom, p))
        Next p
        isPos(i) = (BodyItemKind(item) = BI_POS)
        If isPos(i) Then size(i) = IntAtomMatchCount(atom, cache, syms)
    Next i

    Dim bound As Object
    Set bound = VLA_Runtime.VlaDictNew()
    PlanPlaceFilters bodyItems, isPos, used, names, bound, outp
    Dim best As Long, sweep As Long
    Do
        best = 0
        For sweep = 1 To 2
            For i = 1 To n
                If isPos(i) And Not used(i) Then
                    If sweep = 2 Or names(i).Count = 0 Or PlanSharesName(names(i), bound) Then
                        If best = 0 Then
                            best = i
                        ElseIf size(i) < size(best) Then
                            best = i
                        End If
                    End If
                End If
            Next i
            If best > 0 Then Exit For
        Next sweep
        If best = 0 Then Exit Do
        used(best) = True
        outp.Add bodyItems.Item(best)
        For p = 1 To names(best).Count
            VLA_Runtime.VlaDictSet bound, CStr(names(best).Item(p)), True
        Next p
        PlanPlaceFilters bodyItems, isPos, used, names, bound, outp
    Loop
    If outp.Count <> n Then
        VLA_Messages.RaiseMsg "datalog-ground-internal", "detail", _
            "a planned body with an item whose names nothing before it binds"
    End If
    Set PlanBodyItems = outp
End Function

' Every filter not yet placed whose names are all bound, in written order.
Private Sub PlanPlaceFilters(ByVal bodyItems As Collection, ByRef isPos() As Boolean, ByRef used() As Boolean, _
                             ByRef names() As Collection, ByVal bound As Object, ByVal outp As Collection)
    Dim i As Long, p As Long
    Dim ready As Boolean
    For i = 1 To bodyItems.Count
        If Not isPos(i) And Not used(i) Then
            ready = True
            For p = 1 To names(i).Count
                If Not VLA_Runtime.VlaDictHas(bound, CStr(names(i).Item(p))) Then
                    ready = False
                    Exit For
                End If
            Next p
            If ready Then
                used(i) = True
                outp.Add bodyItems.Item(i)
            End If
        End If
    Next i
End Sub

Private Function PlanSharesName(ByVal nms As Collection, ByVal bound As Object) As Boolean
    Dim p As Long
    For p = 1 To nms.Count
        If VLA_Runtime.VlaDictHas(bound, CStr(nms.Item(p))) Then
            PlanSharesName = True
            Exit Function
        End If
    Next p
End Function

' (not ATOM): keep each row whose instantiation of the atom is NOT a row of
' the relation - FilterOutMatching's anti-join, in ids. CheckRuleSafety has
' bound every variable the atom names. A constant no relation value spells
' can match no row, so then every row is kept.
Private Sub IntAntiJoinAtom(ByVal atom As Collection, ByVal colOf As Object, ByVal cache As Object, _
                            ByRef syms As VlaSymbols, ByRef acc() As Long, ByVal accW As Long, ByRef accN As Long)
    Dim k As Long, n As Long
    Dim rel() As Long
    IntRelationOf AtomPred(atom), cache, k, n, rel
    Dim pCol() As Long, pId() As Long
    ReDim pCol(1 To k)
    ReDim pId(1 To k)
    Dim p As Long
    Dim a As Collection
    For p = 1 To k
        Set a = AtomArgAt(atom, p)
        If ArgIsVar(a) Then
            pCol(p) = CLng(VLA_Runtime.VlaDictGet(colOf, ArgText(a)))
        Else
            pId(p) = VLA_Relation.VlaSymFind(syms, ArgText(a))
            If pId(p) = 0 Then Exit Sub
        End If
    Next p
    If n = 0 Then Exit Sub

    Dim setSlot() As Long, setMask As Long
    IntSetInit setSlot, setMask, n
    Dim ri As Long
    For ri = 1 To n
        IntSetPlace rel, ri, k, setSlot, setMask
    Next ri

    Dim probe() As Long
    ReDim probe(1 To k)
    Dim kept As Long, r As Long, rb As Long, c As Long
    For r = 1 To accN
        rb = (r - 1) * accW
        For p = 1 To k
            If pCol(p) > 0 Then
                probe(p) = acc(rb + pCol(p))
            Else
                probe(p) = pId(p)
            End If
        Next p
        If Not IntSetHasRow(rel, k, probe, setSlot, setMask) Then
            kept = kept + 1
            If kept <> r Then
                For c = 1 To accW
                    acc((kept - 1) * accW + c) = acc(rb + c)
                Next c
            End If
        End If
    Next r
    accN = kept
End Sub

' (op X Y): CompareValues itself, on each operand's value - a variable's
' symbol's rep, or the constant's own text, as ResolveOperand gives it -
' with BuiltinOperandIsNumeric's verdict worked out once per symbol. The
' caller sent this rule to EvalRuleBody if any spelling was ambiguous, so
' a rep here stands for every value that has its spelling.
Private Sub IntCompareFilter(ByVal atom As Collection, ByVal colOf As Object, ByRef syms As VlaSymbols, _
                             ByRef numKnown() As Byte, ByRef acc() As Long, ByVal accW As Long, ByRef accN As Long)
    Dim op As String
    op = AtomPred(atom)
    Dim lCol As Long, rCol As Long
    Dim lConst As Variant, rConst As Variant
    Dim lConstNum As Boolean, rConstNum As Boolean
    IntOperandPlan AtomArgAt(atom, 1), colOf, lCol, lConst, lConstNum
    IntOperandPlan AtomArgAt(atom, 2), colOf, rCol, rConst, rConstNum
    Dim lv As Variant, rv As Variant
    Dim ln As Boolean, rn As Boolean
    Dim kept As Long, r As Long, rb As Long, c As Long, id As Long
    For r = 1 To accN
        rb = (r - 1) * accW
        If lCol > 0 Then
            id = acc(rb + lCol)
            lv = syms.rep(id)
            ln = IntSymIsNumeric(syms, numKnown, id)
        Else
            lv = lConst
            ln = lConstNum
        End If
        If rCol > 0 Then
            id = acc(rb + rCol)
            rv = syms.rep(id)
            rn = IntSymIsNumeric(syms, numKnown, id)
        Else
            rv = rConst
            rn = rConstNum
        End If
        If VLA_Relation.CompareValues(op, lv, rv, ln And rn) Then
            kept = kept + 1
            If kept <> r Then
                For c = 1 To accW
                    acc((kept - 1) * accW + c) = acc(rb + c)
                Next c
            End If
        End If
    Next r
    accN = kept
End Sub

' (text-starts-with T P) and its two siblings, with "not" inverting them -
' TextTestHolds on DatalogValueText of each operand, the text worked out
' once per symbol.
Private Sub IntTextFilter(ByVal atom As Collection, ByVal colOf As Object, ByRef syms As VlaSymbols, _
                          ByRef dvKnown() As Byte, ByRef dvText() As String, ByVal negated As Boolean, _
                          ByRef acc() As Long, ByVal accW As Long, ByRef accN As Long)
    Dim op As String
    op = AtomPred(atom)
    Dim lCol As Long, rCol As Long
    Dim lConst As Variant, rConst As Variant
    Dim unusedNum As Boolean
    IntOperandPlan AtomArgAt(atom, 1), colOf, lCol, lConst, unusedNum
    IntOperandPlan AtomArgAt(atom, 2), colOf, rCol, rConst, unusedNum
    Dim lText As String, rText As String
    If lCol = 0 Then lText = DatalogValueText(lConst)
    If rCol = 0 Then rText = DatalogValueText(rConst)
    Dim kept As Long, r As Long, rb As Long, c As Long
    For r = 1 To accN
        rb = (r - 1) * accW
        If lCol > 0 Then lText = IntSymText(syms, dvKnown, dvText, acc(rb + lCol))
        If rCol > 0 Then rText = IntSymText(syms, dvKnown, dvText, acc(rb + rCol))
        If TextTestHolds(op, lText, rText) <> negated Then
            kept = kept + 1
            If kept <> r Then
                For c = 1 To accW
                    acc((kept - 1) * accW + c) = acc(rb + c)
                Next c
            End If
        End If
    Next r
    accN = kept
End Sub

' An operand of a comparison or a text test: a bound variable's column, or
' (column 0) a constant's own text, with BuiltinOperandIsNumeric's verdict
' on that text - what ResolveOperand and EvalRuleBody's comparison arm give
' a constant.
Private Sub IntOperandPlan(ByVal a As Collection, ByVal colOf As Object, ByRef col As Long, _
                           ByRef constValue As Variant, ByRef constNumeric As Boolean)
    If ArgIsVar(a) Then
        col = CLng(VLA_Runtime.VlaDictGet(colOf, ArgText(a)))
    Else
        col = 0
        constValue = ArgText(a)
        constNumeric = BuiltinOperandIsNumeric(constValue)
    End If
End Sub

Private Function IntSymIsNumeric(ByRef syms As VlaSymbols, ByRef numKnown() As Byte, ByVal id As Long) As Boolean
    If numKnown(id) = 0 Then
        If BuiltinOperandIsNumeric(syms.rep(id)) Then numKnown(id) = 2 Else numKnown(id) = 1
    End If
    IntSymIsNumeric = (numKnown(id) = 2)
End Function

Private Function IntSymText(ByRef syms As VlaSymbols, ByRef dvKnown() As Byte, ByRef dvText() As String, _
                            ByVal id As Long) As String
    If dvKnown(id) = 0 Then
        dvText(id) = DatalogValueText(syms.rep(id))
        dvKnown(id) = 1
    End If
    IntSymText = dvText(id)
End Function

' A relation the batch reads, as an integer relation, interned the first
' time any rule of the batch asks for it.
Private Sub EnsureIntRelation(ByVal pred As String, ByVal rels As Object, ByVal cache As Object, ByRef syms As VlaSymbols)
    If VLA_Runtime.VlaDictHas(cache, pred) Then Exit Sub
    Dim rel As Collection
    Set rel = VLA_Runtime.VlaDictGet(rels, pred)
    Dim rows() As Long
    Dim n As Long
    VLA_Relation.VlaSymInternRelation rel, syms, rows, n
    VLA_Runtime.VlaDictSet cache, pred, Array(VLA_Relation.RelArity(rel), n, rows)
End Sub

Private Sub IntRelationOf(ByVal pred As String, ByVal cache As Object, ByRef k As Long, ByRef n As Long, ByRef rel() As Long)
    Dim rec As Variant
    rec = VLA_Runtime.VlaDictGet(cache, pred)
    k = rec(0)
    n = rec(1)
    rel = rec(2)
End Sub

' ---- sets of integer rows: an open-addressing table of row numbers
'      (1-based) over a rows array in VLA_Relation's layout, kept at most
'      half full. Used for a head's first-occurrence de-duplication and for
'      an anti-join's membership test.

Private Sub IntSetInit(ByRef setSlot() As Long, ByRef setMask As Long, ByVal expected As Long)
    Dim size As Long
    size = 1024
    Do While size < 2 * expected
        size = size * 2
    Loop
    setMask = size - 1
    ReDim setSlot(0 To setMask)
End Sub

' The hash of w ids starting after offset, one IntHashStep per id.
Private Function IntRowHash(ByRef ids() As Long, ByVal offset As Long, ByVal w As Long) As Long
    Dim h As Long
    h = 5381
    Dim c As Long
    For c = 1 To w
        h = IntHashStep(h, ids(offset + c))
    Next c
    IntRowHash = h
End Function

' One id folded into a hash: the id added, then twice over, multiplied (by
' 1021, then 1019) and the high bits folded back into the low ones. It never
' leaves 21 bits, so nothing overflows a Long (2,097,151 x 1021 < 2^31).
' Every hash over ids in this grounder is made of these steps, and so is
' OPTIMIZE's own tuple index (VLA_Optimize.TupHashStep, the same four lines).
' OPTIMIZE.3 slice 3's timing is why. These tables are probed in line - a
' collision takes the next free slot - and the h * 33 + id they used packed
' a two-part key, a shift and a person, into a run of neighbouring values,
' so each new key walked the whole run: 33,120 keys took 246 million probes
' (16.6 s) and 49,500 atoms 1.5 billion (48.5 s). One multiply alone was not
' enough - its low bits stayed a lattice, and the 60 x 30 roster's atoms
' still took 17 probes a key - and neither was mixing once per KEY, which
' cannot split two keys that already share a hash. Mixed per id, as here, a
' simulation of every key shape tried probes about as often as a truly
' random hash would: the worst 1.2 a key, against random's 1.1.
Private Function IntHashStep(ByVal h As Long, ByVal id As Long) As Long
    h = (((h + id) And &H1FFFFF) * 1021) And &H1FFFFF
    h = h Xor (h \ 2048)
    h = (h * 1019) And &H1FFFFF
    IntHashStep = h Xor (h \ 1024)
End Function

' Row number ri of rows (already stored) into the set, with no equality
' check - for building a set over a relation, whose rows are distinct.
Private Sub IntSetPlace(ByRef rows() As Long, ByVal ri As Long, ByVal w As Long, _
                        ByRef setSlot() As Long, ByRef setMask As Long)
    Dim p As Long
    p = IntRowHash(rows, (ri - 1) * w, w) And setMask
    Do While setSlot(p) <> 0
        p = (p + 1) And setMask
    Loop
    setSlot(p) = ri
End Sub

Private Function IntSetHasRow(ByRef rows() As Long, ByVal w As Long, ByRef cand() As Long, _
                              ByRef setSlot() As Long, ByRef setMask As Long) As Boolean
    Dim p As Long
    p = IntRowHash(cand, 0, w) And setMask
    Dim ri As Long, c As Long, rb As Long
    Dim same As Boolean
    Do
        ri = setSlot(p)
        If ri = 0 Then Exit Function
        rb = (ri - 1) * w
        same = True
        For c = 1 To w
            If rows(rb + c) <> cand(c) Then
                same = False
                Exit For
            End If
        Next c
        If same Then
            IntSetHasRow = True
            Exit Function
        End If
        p = (p + 1) And setMask
    Loop
End Function

' cand(1..w) appended to rows as row nRows + 1, unless an equal row is
' already there. True when it was new.
Private Function IntSetAddRow(ByRef rows() As Long, ByRef nRows As Long, ByVal w As Long, _
                              ByRef cand() As Long, ByRef setSlot() As Long, ByRef setMask As Long) As Boolean
    If IntSetHasRow(rows, w, cand, setSlot, setMask) Then Exit Function
    nRows = nRows + 1
    EnsureRowCapacity rows, nRows, w
    Dim c As Long
    For c = 1 To w
        rows((nRows - 1) * w + c) = cand(c)
    Next c
    If 2 * nRows > setMask + 1 Then
        ' Rebuilding places every row, this one included.
        Dim size As Long
        size = setMask + 1
        Do While size < 2 * nRows
            size = size * 2
        Loop
        setMask = size - 1
        ReDim setSlot(0 To setMask)
        Dim ri As Long
        For ri = 1 To nRows
            IntSetPlace rows, ri, w, setSlot, setMask
        Next ri
    Else
        IntSetPlace rows, nRows, w, setSlot, setMask
    End If
    IntSetAddRow = True
End Function

' Room for needRows rows of w columns, doubling. A zero-width row needs no
' room at all: the count alone is the relation.
Private Sub EnsureRowCapacity(ByRef rows() As Long, ByVal needRows As Long, ByVal w As Long)
    If w = 0 Then Exit Sub
    Dim need As Long
    need = needRows * w
    If need <= UBound(rows) Then Exit Sub
    Dim cap As Long
    cap = UBound(rows)
    If cap < 64 Then cap = 64
    Do While cap < need
        cap = cap * 2
    Loop
    ReDim Preserve rows(0 To cap)
End Sub

' A table argument's own name: an Excel Table's ListObject.Name, or a
' plain Range's own defined name (its sheet-qualifying "Sheet1!"
' prefix, if any, stripped) - never a name the caller chooses in the
' formula. This is what makes "an Employees table IS a relation with
' no authoring step" true, and it is also why renaming what a table
' means to DATALOG is a one-line (rule (reports_to X Y) (Employees X Y))
' rather than a second naming mechanism.
'
' SQL.1: the actual resolution now lives in VLA_Relation.TableArgResolve,
' shared with VLA_Sql.bas the moment a second engine needed the identical
' mechanism (this module's own header note, "the substrate/engine split
' doing its job"). VLA_Relation.bas cannot itself call VLA_Messages (its
' own LAYER 0 contract), so the shared function returns a category code
' rather than raising - this thin wrapper is what turns that code back
' into DATALOG's own, already-shipped wording, unchanged.
'
' DATALOG.15: every other reason - an error value, and a spill's name or
' headers - is worded once, in VLA_Relation.RaiseTableArgRefusal.
Private Function TableArgName(ByVal v As Variant) As String
    Dim ok As Boolean, reason As String, detail As String
    TableArgName = VLA_Relation.TableArgResolve(v, ok, reason, detail)
    If ok Then Exit Function
    Select Case reason
    Case "not-a-range"
        VLA_Messages.RaiseMsg "datalog-table-not-a-range"
    Case "noncontiguous"
        VLA_Messages.RaiseMsg "datalog-table-noncontiguous-columns"
    Case "needs-a-name"
        VLA_Messages.RaiseMsg "datalog-table-needs-a-name"
    Case Else
        VLA_Relation.RaiseTableArgRefusal reason, detail
    End Select
End Function

' The worksheet-facing entry point - =DATALOG(rules, table1, table2, ...).
' rulesText: a single cell or a literal string; for a multi-cell rule
' set, join it in the formula itself first (TEXTJOIN(CHAR(10), TRUE,
' rules_range)), the ordinary Excel idiom for a text-taking function -
' DATALOG does not flatten a range on its own. Each further argument is
' a cell range: an Excel Table (name = its own ListObject name, header
' row auto-stripped) or a plain named range (name = its defined name,
' every row a fact, no header assumed), or (DATALOG.15) a spilled range
' such as another formula's answer, whose first row is its headers and
' whose name is a defined name referring to it (=Sheet1!$N$2#). Passing the WHOLE table is still
' the common case, but a NARROWER, contiguous block of the table's own
' columns is honored too (DATALOG.3): the predicate name stays the
' table's own ListObject.Name regardless, only the arity and values
' narrow to exactly those columns, positionally - VLA_Relation.
' SourceToArray's own header has the full mechanism. A multi-area
' (Ctrl-selected, non-contiguous) column selection is refused by name
' (datalog-table-noncontiguous-columns), not silently guessed.
'
' Errors return as readable TEXT in the cell ("#DATALOG! ...") rather
' than Excel's own opaque #VALUE! - a worksheet function has no other
' visible surface for a refusal's words to reach the person who wrote
' the formula, and swallowing them into #VALUE! would undo LX.8's own
' "name the problem" doctrine at the one surface this engine has.
Public Function DATALOG(ByVal rulesText As String, ParamArray tables() As Variant) As Variant
    On Error GoTo fail
    Dim relations As Object
    Set relations = VLA_Runtime.VlaDictNew()
    ' DATALOG.5: alongside each table argument's own Relation, also
    ' capture its header row (VLA_Relation.RangeColumnNames - Nothing
    ' added for a plain named range, which has no header of its own to
    ' offer) so a keyed rule-body atom can resolve a column NAME against
    ' it. Built here, before DatalogRun/ParseProgram ever run, the same
    ' way baseRelations already had to be.
    Dim headerMap As Object
    Set headerMap = VLA_Runtime.VlaDictNew()
    Dim i As Long
    For i = LBound(tables) To UBound(tables)
        Dim nm As String
        nm = TableArgName(tables(i))
        Dim rel As Collection
        Set rel = VLA_Relation.RelFromRange(tables(i))
        VLA_Runtime.VlaDictSet relations, nm, rel
        Dim colsOk As Boolean
        Dim cols As Collection
        Set cols = VLA_Relation.RangeColumnNames(tables(i), colsOk)
        If colsOk Then VLA_Runtime.VlaDictSet headerMap, nm, cols
    Next i

    Dim result As Collection
    Set result = DatalogRun(rulesText, relations, headerMap)
    ' METAPROOF.1: the rest of what this function did is DatalogAnswer
    ' now, unchanged - a raise inside it still lands at fail: below.
    DATALOG = DatalogAnswer(result)
    Exit Function
fail:
    DATALOG = "#DATALOG! " & Err.Description
End Function

' METAPROOF.1: the worksheet answer for one DatalogRun/DatalogRunForms
' result - the lines DATALOG above used to end with, moved here unchanged
' so that a proof reaches the answer a person sees through them and not
' through a copy (this module's METAPROOF.1 note). Raises what those lines
' raised; DATALOG turns a raise into its "#DATALOG! " text, and a proof
' reads the raise itself.
Public Function DatalogAnswer(ByVal result As Collection) As Variant
    ' DATALOG.9: a query written as one fact answers a Boolean, not a spill.
    If Not IsEmpty(result.Item(5)) Then
        DatalogAnswer = result.Item(5)
        Exit Function
    End If
    Dim queryName As String
    queryName = result.Item(1)
    Dim allRel As Object
    Set allRel = result.Item(2)
    Dim queried As Collection
    Set queried = VLA_Runtime.VlaDictGet(allRel, queryName)
    ' result.Item(3) is the queried predicate's own rule-head variable
    ' names (e.g. "X","Y"), or Empty when no rule defines it - DatalogRun's
    ' own header comment. A raw fact/table predicate, queried directly
    ' with no defining rule, still falls back to RelToSpilledArray's own
    ' generic "Col1".."ColN". result.Item(4) is the program's own
    ' (headless) directive - when present, RelToSpilledArray ignores
    ' whichever header source result.Item(3) would otherwise have named.
    Dim isHeadless As Boolean
    isHeadless = result.Item(4)
    If IsEmpty(result.Item(3)) Then
        DatalogAnswer = VLA_Relation.RelToSpilledArray(queried, , isHeadless)
    Else
        DatalogAnswer = VLA_Relation.RelToSpilledArray(queried, result.Item(3), isHeadless)
    End If
End Function
