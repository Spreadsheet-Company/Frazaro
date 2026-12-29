# THE ID REGISTRY

*SD-9 ("IDs are never reused across documents, and a retired ID is never
re-minted") made mechanical, per F.12. The sibling of REBUILD.md's R11 +
Appendix D, which does the identical job one level down — R11 is names for
`.bas` modules; this is names for roadmap items. Same failure class, same
fix: a rule, one audit against it, and a check that runs again forever.*

---

## The rule

Two IDs collide if they are the same after **normalizing**: strip every `.`
and `-`, uppercase what remains. `F1` and `F.1` normalize to the same string
and are therefore the same identity question, whatever the punctuation
suggests — this is the exact shape of SD-9's founding incident (Alpha 1's
interpreter mode, `F1`, collided with this file's grammar/emitter ABI,
`F.1`, during promotion into strategy, and the item with the homograph is the
one that quietly failed to arrive).

1. **One namespace.** An ID is minted once, in one document, and means one
   thing everywhere it is then cited.
2. **A retired ID is never re-minted.** Not reused for an unrelated item, not
   reissued after a rename — retired means permanently out of circulation.
   The register below is the retired list; it is hand-maintained because
   retirement is a judgment call, not something a script can infer.
3. **New IDs use the family's established form.** Most families are dotted
   numeric (`F.13` follows `F.12`); a few are word-suffixed (`G-STRUCT`,
   `P-PROBE`, `L-TIER2`) and a new member of those families follows the same
   pattern, not a numeric one. Never introduce a bare numeric form (`F13`)
   into a family that has already gone dotted — that is exactly how the
   founding incident happened.
4. **Check before minting, and check at version-close.** Run
   [`tools/check_id_registry.ps1`](../tools/check_id_registry.ps1). It prints
   the next free ID per family and fails (non-zero exit) if a governed
   collision, a duplicate definition, or a re-minted retired ID exists.

## Governed set, and why it stops there

**Governed:** `docs/BETA_ROADMAP.md` + `docs/BETA_REARVIEW.md` + `docs/ALPHA*_ROADMAP.md` (today, just
`ALPHA6_ROADMAP.md`; the glob picks up `ALPHA7_ROADMAP.md` unmodified when
this version closes). This is the promotion path SD-9 describes in its own
telling — a ledger mints an item, the strategy file carries it forward or
promotes it — so it is the only place a new ID gets minted, and the only
place this script treats a collision as an error.

Since 2026-09-27 the roadmap holds open items only, and each closed item's
one-paragraph entry moves to THE CLOSED LEDGER at the end of
`docs/BETA_REARVIEW.md`, where its full build record already lives. The check
reads that ledger as its own mirrored file, so the pair is reported as
MIRRORED (informational), never as a DUPLICATE DEFINITION - the same
relationship the two files had before the rename.

**Advisory, not governed:** `docs/REBUILD.md`, `docs/LESSONS.md`,
`docs/AUDIT.md`, `docs/PROJECT_BRIEF.md`. Each keeps its own internal
numbering for its own purpose — REBUILD.md's `R1`–`R11` are naming/lint
rules and its plate/layer steps are a target-architecture sketch, not
backlog items; LESSONS.md and AUDIT.md number findings from sessions that
predate this file. Renumbering any of them is out of scope for an `~hours`
item and is not what SD-9 asks for — but BETA_REARVIEW.md's own prose already
cites REBUILD.md IDs inline (`R7`, `R9`, `R10`, `S3.1`, ...) in the same
breath as its own items, so a token free in the governed set can still read
as ambiguous next to an advisory one. The script reports that overlap so it
is a documented choice, the same discipline Appendix D applied to module
names: audit once, record the reasons, don't re-litigate it by hand every
time.

## Current state — measured 2026-08-28 (second refresh, same day)

Ran clean: **0 governed collisions, 0 duplicate definitions, 0 retired IDs
re-minted.** SD-9's discipline has held across every item since the founding
incident. *Refreshed again, same day, after `SIG.0`–`SIG.5` plus `F.15`,
`LX.12`, `IN.14`, and `AS.9` were minted* — all six checked clean before
landing in BETA_REARVIEW.md. This mint again coexisted with a concurrent
session's own in-flight, uncommitted work (a G3/`mSigOwner` follow-up inside
`F.4`'s own entry, not itself a new ID mint) — the two edit streams were kept
apart at the git-hunk level too, not just the ID level, so the concurrent
session's own paragraph stayed unstaged for its own commit.

High-water mark per prefix family (next free ID), from the script's own
output:

| Prefix | Highest today | Next free |
|---|---|---|
| AC | AC.4 | AC.5 |
| AS | AS.10 | AS.11 |
| AXM | AXM.16 | AXM.17 |
| CO | CO.5 | CO.6 |
| DI | DI.7 | DI.8 |
| DO | DO.6 | DO.7 |
| DR | DR2 (bare) | DR3 |
| EN | EN.8 | EN.9 |
| F | F.15 | F.16 |
| G (bare numeric sub-family) | G11r | G12 |
| GO | GO.5 | GO.6 |
| IN | IN.16 | IN.17 |
| IO | IO.6 | IO.7 |
| KERNEL | KERNEL.78 | KERNEL.79 |
| L | L17 (bare) | L18 |
| LE | LE.12 | LE.13 |
| LX | LX.16 | LX.17 |
| PF | PF.6 | PF.7 |
| PI | PI.7 | PI.8 |
| PORT | PORT.19 | PORT.20 |
| S | S6 (bare) | S7 |
| SEC | SEC.35 | SEC.36 |
| SIG | SIG.8 | SIG.9 (SIG.6, SIG.7 reserved — see below) |
| U | U.36 | U.37 |
| V | V8 (bare) | V9 |
| VLA | VLA.24 | VLA.25 |

Word-suffix families in use (next member follows the same pattern, not a
number): `G-` (FILES/FORMAT/FORMULA/PARAPHRASE/PATH/PIVOT/RENDER/ROWLOOP/
SORTFILTER/STRUCT/TABLES/TABS/TAIL/WORDORDER), `L-` (FILE-HELPERS/
PIVOT-HELPERS/SHEET-HELPERS/
TIER2/TIER3), `P-` (BULK/DICT/INCLUDE/KW/NTH/PRED/PRELUDE/PROBE/PROF/QUOTE/
SUBDOC/TOK/TRYELSE/WHENLET), `SD-` (numeric, governed separately as the
standing-decision register — SD-16 is next, after SD-15 (dynamic-dispatch
capability doctrine — no reach beyond the native tier without a declared,
granted capability; default deny), minted while scoping `SEC.*`).

`P-PRELUDE`, an `~hours` line since Alpha 5 marked "largely subsumed by
F.3", was rewritten as a full item and scoped 2026-11-22 at the owner's
word, its first slice the instrument (`VlaProfileAll`'s P-PRELUDE report):
the prelude read, parsed and defined once a run, so that the VBA suite's
wall time comes back down. Its ten decisions were approved as recommended
the same day; the scoping minted nothing. Its second slice, the prelude's
definitions kept, was owner-tested and committed 2026-11-24; its third, the
vocabulary's, was built, measured and withdrawn uncommitted the same day,
and the item closed on its second slice.

`LE.12` and `G-WORDORDER` were minted 2026-12-15 at the owner's word ("Mint
roadmap items for the refusal reader and either-order"), from the sitting of
that day on Constraint Grammar. `LE.12` is the refusal tutor, a refused
sentence read a second time and answered with the sentence that works, under
PRODUCT · LEARNABILITY. `G-WORDORDER` is either order, a sentence that ends
in its place said with its place first, under LANGUAGE · GRAMMAR, a
word-suffixed member of the `G-` family as rule 3 asks. What the sitting
found beside them is under each record's *Found* and took no number. The `LE`
row above had stood at `LE.10` since before `LE.11` was minted (2026-10-01);
`LE.13` is next free.

`DI.6`, `LX.16`, `U.33` and `PORT.19` were minted 2026-12-17 at the owner's
word ("Mint, fold, and kill the items you suggested in line with SD-17, then
scope the 'git diff for workbooks' idea"), from the outside review of
2026-12-15, held before the Store: a panel of buyers, two companies'
executives weighing the purchase of this one. `SD-17`'s list of seats has an
executive among those used; this one sat as a buyer, and the next review
takes another seat. `DI.6` is the trust chain, the macro project signed by a
script and a release run under Defender's rules, under PRODUCT ·
DISTRIBUTION; `LX.16` a letter outside ASCII in a sentence, under Part A;
`U.33` a procedure that says when it is performed, under PRODUCT ·
INTERFACE; `PORT.19` git reading a workbook, under Part B. The same word
folded a door for agents into `PORT.11` and the public corpora into `AS.9`,
and struck the Tauri desktop shell from `PORT.11`, a slice and not an ID, so
nothing is retired. What the scoping of `PORT.19` found beside it is under
its record's *Found* and took no number. The rows above for `LX` and `U` had
stood at `LX.12` and `U.24` since before `LX.15` and `U.32`; `DI.7`,
`LX.17` and `PORT.20` are next free.

`U.34` was minted 2026-12-17 at the owner's word ("Yes, go ahead with the
Validate and Undo fix"), from their question after the pass of `G-TABS`
slice 1, why Validate approves hiding the Frazaro sheet. It is under PRODUCT
· INTERFACE. What it found beside it is under its record's *Found*, and one
part in `TER-12`'s, and took no number.

`U.35` was minted the same day at the owner's word ("Yes, go ahead with the
three Undo fixes"), for the three of those findings they chose: a sheet
whose name is too long for its Undo copy's, the sheet a program in another
language works on, and a sheet made by hand that Undo Last Run deleted. It
is under PRODUCT · INTERFACE, and `TER-12` keeps its other half. What it
found is under its record's *Found* and took no number.

`U.36` was minted 2026-12-23 at the owner's word ("Commit G-PARAPHRASE,
then build the Undo change"), from their live test of `G-PARAPHRASE`, where
Undo Last Run left standing the copy that `Duplicate sheet Summary.` had
made under Excel's own name: a Run's end marks the sheets it made under
names it did not say, so that Undo removes them. It is under PRODUCT ·
INTERFACE. What it found is under its record's *Found* and took no number;
`U.37` is next free.

`DI.7` was minted 2026-12-18 at the owner's word ("Yes, go ahead with the
installer changes"), for what the Microsoft Store's checklist had asked of
the installer and needed no certificate to build: the uninstaller signed,
the signer described in one file, no certificate made unasked, the legal
name as the publisher, and the two texts that still called closed security
items open. It is under PRODUCT · DISTRIBUTION. `DI.6` is the macro
project's signature and stays apart; the uninstall's leftovers stay
`SEC.33`'s. What it found is under its record's *Found* and took no number;
`DI.8` is next free.

`G-PARAPHRASE` was minted 2026-12-23 from the owner's two asks after his
first demo of Frazaro, where the first sentence a person typed, `Work on
Sheet1.`, was refused: the sheet worked on said with `sheet`, with `tab` or
with neither, and `Switch to` beside it; and "fill in as many legal sentence
variants as we can now so the tool doesn't feel broken on first use". He
named no ID: the name is the builder's and his to change, a word-suffixed
member of the `G-` family as rule 3 asks, under LANGUAGE · GRAMMAR. It is
three laws of the phrasebook and no rule: a cell or a range named without
its keyword, a sheet called a tab or a worksheet, and the sheet worked on
named with the keyword or with none. Its second pass, at his word the same
day ("Add all of the still-refused sentences too to prepare for LE.12"),
keeps the ID: 58 rules at the phrasebook's end, the name before its word
and the verbs a person tries first, and five arms of the engine. What it
found is under its record's *Found* and took no number.

**`SEC` is a wholly new family, minted the same day as this second refresh's
own `SIG` mint, both declared in the prefix inventory at the moment of
minting** (`BETA_REARVIEW.md`'s "HOW THIS ROADMAP IS ORDERED" section) rather
than found missing by a later audit — the L./V./DR gap's own lesson, applied
instead of repeated twice. Six items, `SEC.0`–`SEC.6`, under a new sixth
department, 🛡 THE ADVERSARY. `SD-15` (dynamic dispatch beyond the native
tier requires a declared capability, default deny) is `SEC.1`'s decision
half, appended to the standing-decision register in the same pass.

**`SIG` is this refresh's own new family: six items, `SIG.0`–`SIG.5`, under
a new seventh department, 🖋 THE SIGNATORY** ("what has to be true before
someone with budget authority can say yes") — the second department
`docs/CONSULTANT.md`'s own addendum proposed alongside the Adversary, in the
same breath. The remaining, non-department-shaped findings from that same
assessment landed as new items under their own existing families instead of
a new one: `F.15` (Fortifications — the two hardcoded module manifests),
`LX.12` (Linguistics — UI chrome outside `LX.2`'s catalogue), `IN.14` (the
interpreter — cancel/`DoEvents` in the execution loop), `AS.9` (Assurance —
coverage against real external text), plus two hydrations of already-minted
items with no new ID (`IO.4`, `G-PATH`) and two `U.*` mints (`U.17`, `U.18`,
already reflected in the table above, for snapshot-before-run and a
user-facing per-run log).

**`AXM` is a new family, minted 2026-09-30 at the owner's call: twelve
items, `AXM.1`–`AXM.12`, under a new line, 🗣🔧🪟 LANGUAGE + MACHINE +
PRODUCT · THE SINGULARITY LINE**, the steps of `docs/SINGULARITY.md` picked
up in the order that each makes the next cheap, with every engine behind its
microscope. Declared in the prefix inventory at the moment of minting, as
`SEC` and `SIG` were. The doc's own handles (Stage 3, step 3.2; `REFLECT`,
`ABDUCE`) stay handles: only a filed step carries an ID, and `SINGULARITY.md`
§12 maps each filed step to its `AXM` number. `METAPROOF.4`, `V.1`, `U.18`
and `LE.7` are steps of the same road and keep their own families and
places.

**`AXM.13` minted 2026-10-03 at the owner's call**: `AXM.1`'s run on a real
fifty-sheet model, taken out of `AXM.1` when it closed as the instrument
with no real model or manager's questions to hand. It is placed after
`AXM.7`, and `AXM.8` waits on it.

**`AXM.14`, `AXM.15` and `AXM.16` minted 2026-12-28 at the owner's word**
("mint tolerances, qualifiers, and the Controls sheet as new items"): what
`AXM.2`'s filing kept as its later slices, taken out as that item closed on
the act seam and the control. `AXM.14` is a control's tolerance and what
`equal` means in a tie-out (Stage 1.3). `AXM.15` is a control over many
cells, the quantifiers of Stage 1.2, with Stage 1.4's reconciliation as its
last slice: his word said "qualifiers", read as the quantifiers, and
reconciliation was not asked for apart, so it rides there, his to take out.
`AXM.16` is the Controls sheet of a built workbook, the writer's slice that
`PORT.7`'s scoping moved to `AXM.2`. They stand in `AXM.2`'s place on the
line. `AXM.17` is next free.

**`KERNEL` is a new family, minted 2026-10-06 at the owner's call:
twenty-one items, `KERNEL.1`–`KERNEL.21`, under a new line, 🔧🪟🌍 MACHINE +
PRODUCT + COMMONS · THE KERNEL LINE**, the Frazaro spreadsheet (working
title CALLOSUM) built from `web/CALLOSUM.md`'s scope as a kernel with five
seams, in the order that each item makes the next cheap, the instrument
before the operation. Declared in the prefix inventory at the moment of
minting, as `AXM` was. CALLOSUM's own handles (slice 2, decision 3, the
Commandments' numbers) stay handles; CALLOSUM §14 maps each to its `KERNEL`
number. `PORT.9`–`PORT.11`, `G-USE`, `AXM.2`, `AXM.3` and `AXM.9` are steps
of the same road and keep their own families and places. `SD-20`–`SD-37`,
the eighteen commandments blessed the same day, are standing decisions in
the register, not items, and take no row here. The `PORT` family (minted
2026-10-01, `PORT.1`–`PORT.11`) had no row in the inventory above until this
pass; it has one now. `PORT.12` was minted 2026-10-08: the cut of `vla-lang`,
the language as a crate of its own before `KERNEL.7`, the boundary decided the
same day in Alonzo's sessions and scoped in `BETA_REARVIEW.md`, Part B;
`PORT.13` is next free. `KERNEL.22` was minted 2026-10-09 for the scoping
of the handle and the four calls, the language's half of Alonzo's
`ENGINE.1` (`BETA_REARVIEW.md`, under the KERNEL line, after `KERNEL.7`'s
record), the owner choosing it over `PORT.13` the same day as that
scoping's first decision. `KERNEL.23` was minted 2026-10-09 for the
machine's refusals, the texts Alonzo's `ENGINE.1` found opening with the
row's line, at the owner's approval of that scoping the same day.
`KERNEL.24` was minted 2026-10-09 for the plane kept at the frame's end,
the language's half of Alonzo's `ENGINE.2`, at the owner's approval of its
scoping the same day; the Alonzo session's note had named it `KERNEL.23`,
which the refusals had taken an hour before. `KERNEL.25` was minted
2026-10-09 at its scoping, for the evaluator's hot path made cheaper bit
for bit, the seven fixes Alonzo's `CART.1` measured (its decision 9).
`KERNEL.26` was minted 2026-10-10 at the owner's word, for the two
decisions `KERNEL.20`'s third slice left to the owner over its frame of
19 ms, the language's own functions computed by a run and the rows' values
kept as arrays, filed as one item to be adjudicated together. `KERNEL.27`
was minted 2026-10-10 at the owner's word, for the two further gains
`KERNEL.26`'s profile of its own frame named, the twins' cells made only
when read and a part repeated in one formula computed once, filed as one
item. `KERNEL.28` was minted 2026-10-11 at the owner's word, for the
language's remaining functions computed by a run, `ROW`, `COLUMN`, `MOD`,
`INT`, `ABS`, `SIN` and `CHOOSE`, the ask of Alonzo's `CART.2` (its decision
14), and scoped the same day. `KERNEL.29` was minted 2026-10-12 at the
owner's word, for `LET` and `LAMBDA`, the slice of their own `KERNEL.8`
names, with a parity floor, a named function as fast as the formula it
stands for, and three decisions for its scoping, recursion, functions as
values and visibility, from the owner's requirement, given in an Alonzo
session, that a function written in formulas be first-class. `KERNEL.30`
and `KERNEL.31` were minted 2026-10-12 at the owner's word, from the speed
half of an Alonzo session's audit of the architecture, after `KERNEL.28`
had closed: `KERNEL.30` for the shapes printed, each formula shape of a
plan as rows, its cells, its width at each level of the order and the
reads it makes; `KERNEL.31` for a sheet a range reads this frame kept as
an array, as a `.last` twin is, so that a reduction over the frame's own
cells walks an array. The one-cell-wide chain the same audit named was
left unminted, `KERNEL.28` having brought the running balance level with
Excel's twenty threads. `KERNEL.32` was minted 2026-10-12 at the owner's
word, from `KERNEL.20`'s close, for the doors computing through the
machine, the larger step behind the line's last clause, the view's window
and its cone, which the close ruled out. `KERNEL.33` was minted 2026-10-12
at the owner's word, the three changes Alonzo's playtest pass of Sand asked
of the language filed as one item: the plan's edges found once a shape, a
column a reference holds read once a row, and a row of single cells reached
as one; scoped, built, owner-tested and committed the same day. `KERNEL.34`,
`KERNEL.35` and `KERNEL.36` were minted 2026-10-12 at the owner's word,
from the measurement asked with 0.9.2's preparation of what costs every one
of Alonzo's cartridges and which items move it: `KERNEL.34` for a formula's
write in time with its cells, a fill's write being quadratic today;
`KERNEL.35` for a sheet's readers found by the rows a changed cell stands
on, so that a grid written one fill a row is marked as cheaply as one fill;
`KERNEL.36` for a frame's end copying its changed cells however many they
are. The fourth cost the measurement named, the evaluator's own, 80 to 83%
of a steady frame with a Life written by hand twelve times faster than the
engine's, is the VLA-to-WebAssembly emitter of Alonzo's `CHARTER.md` §4,
left unminted. `KERNEL.38` and `KERNEL.39` were minted 2026-10-12 at the
owner's word, from the findings of `KERNEL.35`'s scoping: `KERNEL.38` for a
fill's shape found by its formula's R1C1 text, as a plain formula's is, so
that one formula written as many fills loads, marks and runs as one fill,
which also answers the scoping's finding that a grid spelled by columns
runs nothing together; `KERNEL.39` for a part the same at every cell
computed once a frame for every shape that holds it. `KERNEL.37` is held
for the `values` projection Alonzo's `ENGINE.8` asks of the language for
its second slice, the view record less its formula rows, named by that
number in Alonzo's roadmap when it was this registry's next free, its
prompt with the owner to relay. `KERNEL.40` is next free. `KERNEL.37` was
minted 2026-10-12 at the owner's word, the prompt relayed, for that
projection, `values`, a window's grid record less its formula rows, so
that an engine's host draws a grid every frame without moving every
formula's text; `KERNEL.40` stays next free. `KERNEL.40` and `KERNEL.41`
were minted 2026-10-12 at the owner's word, from the findings of
`KERNEL.36`'s scoping: `KERNEL.40` for a twin cell a formula's first value
gains, kept in its array and made a cell only when a reader asks, so that a
grid's first frame ends without making every twin again; `KERNEL.41` for a
copy into a twin read through its cells that walks the changed cells in the
twin's order, so that a frame's end copies at any share on every sheet.
`KERNEL.42` is next free. `KERNEL.42` was minted 2026-10-15 at the owner's
word, from Alonzo's `ENGINE.17`, for a window's changes, the cells of a
window whose values changed since a frame, so that an engine's host skips
the view of a still window and repaints only the cells that changed.
`KERNEL.43` is next free. `KERNEL.43`, `KERNEL.44` and `KERNEL.45` were
minted 2026-10-16 at the owner's word of 2026-10-15, from the measurement of
a frame's formulas over 0.9.4 that scoped them: `KERNEL.43` for a run's
lanes typed end to end, a twin's numbers kept beside its slots and read by
stride, so that a fill's frame costs a few nanoseconds a cell; `KERNEL.44`
for a cell alone lowered once to a register program; `KERNEL.45` for a shape
whose changed reads reach most of it computed whole and its readers not
marked. The VLA-to-WebAssembly emitter Alonzo's charter recommends was
measured beside them and not minted. `KERNEL.46` is next free.
`KERNEL.46` was minted 2026-10-16 at the owner's word, from Alonzo's
`ENGINE.7` (decision 4), for a write that empties a cell, a row the
machine's write takes beside `cell`, `formula` and `derived`, so that a host
gives a cell back to no value, as a rebuilt cartridge that no longer writes
it asks, scoped and approved 2026-11-22, built in two slices, owner-tested
and committed 2026-11-22. `KERNEL.47` is next free.
`KERNEL.47` was minted 2026-10-17 at the owner's word, from Buffet's
`POT.10` hand test of 2026-10-16 and its ledger's row in `MISE.6`, for a
number format in the record, Excel's format codes beside `general` and
`text`, so that a cell holding 1 under `0.00` draws 1.00, right-aligned as a
number. `KERNEL.48` is next free.
`KERNEL.48` was minted 2026-10-18 at the owner's word, from Alonzo's
`CART.12` scoping (the large board at rate zero, a cascade settled inside an
edit), for a frame's own count, the formula cells whose values the last
complete frame changed, read in constant time on `vla-lang`'s `Machine`, so
that a host steps again while a cascade still moves. `KERNEL.49` is next
free.
`KERNEL.49` was minted 2026-10-19 at the owner's word, after Alonzo's
`CART.12` hand test (a board of 798,731 formula cells holding 401 bytes a
formula cell after its first frame and loading in 0.68 s), for the grid
held as what a person wrote: a fill one record, every value by place in
nine bytes, a twin kept only where a formula reads it, and the plan by
fills and levels, so that a formula cell costs bytes and a load its rows.
`KERNEL.50` is next free.
`KERNEL.50` was minted 2026-10-20 at the owner's word of 2026-10-19, from
Alonzo's `CART.14` (Seiyaku, whose scoping found a format to be a fill, a
number format and a wrap, and whose hand test asked for a text's size), for
a format's appearance in the language: a cell's borders, its text's weight,
color and size, and its alignment, held by `vla-lang`'s model and the
record, and written and read by `frazaro-core`. `KERNEL.51` is next free.
`KERNEL.51` was minted 2026-10-20 at the owner's word, from `KERNEL.8`'s
fifth slice (Excel 365's first save of its criteria fixture, which cut a
formula's literals of sixteen digits to fifteen), for such a literal read
as Excel reads it, or kept whole and named where Excel would cut it.
`KERNEL.52` is next free. `KERNEL.52` was minted the same day at the
owner's word, from the same slice's labelled rows, for Excel's computed
criteria: a database function's formula computed at each record with its
relative references moved there. `KERNEL.53` is next free.
`KERNEL.53` was minted 2026-10-21 at the owner's word of 2026-10-20, given
at Alonzo's `SPEC.5` hand test beside Alonzo's `ENGINE.29`, from `CART.9`
(Naught, whose decision 20 keeps a level's gates by its words and stars, no
formula reading which formula another cell holds), for `FORMULATEXT` and
`ISFORMULA` in `vla-lang`'s library: whether a cell holds a formula, and
the formula's text, read by a formula from the cell's reference, so that a
cartridge reads which formula a person wrote. `KERNEL.54` is next free.
`KERNEL.54` was minted 2026-10-21 at the owner's word, from Alonzo's
`CART.9` (Naught, whose scoping probe measured three costs of `vla-lang`
that grow with the grid where they should grow with the change), for a
change's cost its change's: a far-apart shape's readers filed by its pieces,
a write's extent grown by its own cells, and a frame passing from one marked
cell to the next. `KERNEL.55` is next free.
`KERNEL.55` was minted 2026-10-21 at the owner's word, from `KERNEL.8`'s
sixth slice (its Found, and the spills its scoping left to an item of
their own), for the dynamic-array behaviours it left: a spill laid into
the cells beside its formula, a legacy array formula over many cells
computed at each, a formula written dynamic as Excel 365 stores one typed,
and a dynamic shape lowered to its program. `KERNEL.56` is next free.
`KERNEL.56` was minted 2026-10-21 at the owner's word, from `KERNEL.54`'s
scoping (its Found, and its second slice's probe), for a value written into
a cell the grid does not hold costing its write and its readers: today the
write refits the frame to the grid and the next two frames compute every
formula. `KERNEL.57` is next free.
`KERNEL.57` was minted 2026-10-22 at the owner's word of 2026-10-21, from
`KERNEL.50`'s scoping (its decision 8, approved with it: the readers' half
left to an item of its own) and `KERNEL.47`'s *Found*, for a file's looks
as rows: `frazaro reflect` printing a workbook's gridlines, its columns'
widths and formats, its rows' heights and each cell's format, for `.xlsx`
and `.ods` alike, so that a reflected workbook keeps its looks and, behind
a manifest, loads as a cartridge with them. `KERNEL.58` is next free.
`KERNEL.58` was minted 2026-10-22 at the owner's word, from `KERNEL.57`'s
decisions 8 and 9 and `KERNEL.50`'s decision 1, for the looks the record
counts and does not hold: a merged range, a conditional format, and a
font's family, underline and strike, in the model and the record, written
and read, so that a reflected workbook keeps them. `KERNEL.59` is next
free.
`KERNEL.59` was minted 2026-10-22 at the owner's word, from `KERNEL.57`'s
*Found*, for a number format's code kept through a file: the writer's
built-ins 37 and 39 written as the codes the record says, and an
OpenDocument data style's locale read back as Excel's tag. `KERNEL.60` is
next free.
`KERNEL.60` was minted 2026-10-23 at the owner's word, from the sitting of
2026-10-22 on the helper-hungry style, for `ADDRESS` computed, a cell's
address as a text from its row and column, entering on its fixture alone,
so that a Write sheet row names its target by number. `KERNEL.61` is next
free.
`KERNEL.61`, `KERNEL.62`, `KERNEL.63`, `KERNEL.64` and `KERNEL.65` were
minted 2026-10-25 at the owner's word, from the Delta-wide sitting of
2026-10-25 on what Alonzo needs to make Excel look like a toy (Alonzo's
`docs/REARVIEW.md`, THE SITTINGS): `KERNEL.61` for a cell's cone through
the machine's handle, its precedents and dependents to a depth with the
twin edges, Alonzo's `ENGINE.31` its client; `KERNEL.62` for the step
across threads, a level's shapes stepped side by side bit for bit with one
thread, and the `CELLS` cap raised on the measured slope, Alonzo's `SPEC.6`
its client; `KERNEL.63` for the shape compiler, a frame's shapes emitted to
WebAssembly as the language's third backend and held to the machine's step;
`KERNEL.64` for the model fixture, a real multi-sheet financial model
measured beside Excel; `KERNEL.65` for the composite projection, a Screen
and a Sprites sheet to one plane with blank transparent, Alonzo's `SPEC.7`
its client. `KERNEL.66` is next free.
`KERNEL.66` was minted 2026-10-25 at the owner's word, from the third sitting
of that day, VLA in 2030 (Alonzo's `docs/2030.md` §7.3, item 11), for kinds:
a column's or a range's kind declared once, cents, a count, a date, a flag,
a text, a ratio, held by the model and the record, a formula mixing kinds
refused by name at the load and a kind's representation exact. `KERNEL.67`
is next free.
`KERNEL.67` was minted 2026-10-30 at the owner's word, from Alonzo's
`ENGINE.28` (its *Found* after the close, for `vla-lang`: one `style` row over
Superposition's 512 by 512 Field raised the frame floors' heap from 10.8 MB
to 26.0 MB), for a style row over a range held by the machine as one range
and never a style a cell, so that its heap stops growing with the area it
covers. `KERNEL.68` is next free.
`KERNEL.68`, `KERNEL.69` and `KERNEL.70` were minted 2026-10-30 at the owner's
word, three asks from Alonzo's `CART.9` (`docs/REARVIEW.md`, the short slice's
*Found* and its correction): `KERNEL.68` for the information functions in the
language, the twelve a cartridge's load refuses by name, `ISNUMBER` and
`ISBLANK` moved down from the core; `KERNEL.69` for a formula write's frame
costing its reach, the written cells and those reading their values or their
text, where it computed every cell; and `KERNEL.70` for a formula read as Excel
365 reads it typed, a row's word for a dynamic formula of one cell, its spill
labelled by name, a small item beside `KERNEL.55`, which keeps the spills and
the writer's rule. `KERNEL.71` is next free.
`KERNEL.71` was minted 2026-10-30 at the owner's word, from Alonzo's
`CART.14.1` (`docs/REARVIEW.md`, "What the language and the engine still
lack"), for `BITAND`, `BITOR` and `BITXOR` computed by `vla-lang`'s `language()`
as one item, so that a game's marks read as bit masks by one call where it
writes `MOD(INT(x/2^k),2)` at every site. `KERNEL.72` is next free.
`KERNEL.72` was minted 2026-11-01 at the owner's word of 2026-10-30, from the
assessment of saving and persistence and `KERNEL.67`'s first *Found*, for the
save's shape: `fills` printing a format over each rectangle, no row a load
ignores, a formula's values over ranges, and a read that holds no file as forms,
so that a grid's save stays small and loading it costs about what the grid
holds. The brief named `KERNEL.68`, which `KERNEL.68` to `KERNEL.71` had taken.
`KERNEL.73` is next free.
`KERNEL.73` was minted 2026-11-17 at the owner's word, from `KERNEL.29`'s third slice's
third part (its first *Found*), for a run reading a reference that holds its column
once only where every cell of its selection stands in one row, where it read it once
where the first and the last did, so that a run carried into the next level's block,
leaving a row and coming back to it, reads each row's own cell, a wrong answer in every
release from 0.9.2. `KERNEL.74` is next free.
`KERNEL.74` was minted 2026-11-17 at the owner's word, from `KERNEL.55`'s first slice (its first
*Found*), for a cell computed alone by its program, which a build for size made call the machine
at every cell it read where 0.13.0 read it in place, so that the chain's frame took half again its
time in 0.14.0. `KERNEL.75` is next free.
`KERNEL.75` and `KERNEL.76` were minted 2026-11-25 at the owner's word ("Mint the language
requests"), from Alonzo's `CART.17`, Cycles, the first game against an opponent written in cells,
whose first slice asked four things of the language (Alonzo's `docs/REARVIEW.md`, `CART.17`,
"Asked of the language"; `VLA.20` and `PORT.17` are the other two). `KERNEL.75` is for a fixed
point inside a step: a sheet the machine computes K rounds a step, each round reading the round
before, where a cartridge at a rate unrolls the rounds as sheets, nine a wave in Cycles.
`KERNEL.76` is for a helper's `LAMBDA` lowered once and run over its places, where `MAKEARRAY` and
`REDUCE` call it once a place, some twenty-five times what the same wave costs as fills.
`KERNEL.77` is next free.
`KERNEL.77` and `KERNEL.78` were minted 2026-12-23 at the owner's word, for immediate
implementation ("Mint the language requests for immediate (NOW) implementation"), from Alonzo's
`CART.5`, Fragments, the rack of modules (Alonzo's `docs/REARVIEW.md`, `CART.5`, Found 1 and the
lifts of that day). `KERNEL.77` is for `SIN` and `^` computed by the language's own sine and power
on every target, where a native build and the browser's module differed on 1.6% and 9.7% of
146,000 inputs (measured 2026-10-14, when the fix was chosen and deferred unminted; the number it
was called that day, `KERNEL.42`, has been another item's since 2026-10-15). `KERNEL.78` is for a
defined name that names cells read as its reference, where a fill reading a name computes every
cell at every frame, 9.3 ms where the address costs 0.12. A third request listed with them, a
default for a named piece, was the language's already (`VLA.9`, 0.13.0) and minted nothing.
`KERNEL.79` is next free.
`PORT.13` was minted 2026-10-10 at the owner's word, for the
writer's fills Excel cannot hold as one shared formula, found when Excel
refused the Life fixture of `KERNEL.20`'s sixth slice; `PORT.14` is next
free.
`PORT.14` was minted 2026-10-20 at the owner's word, from `KERNEL.8`'s
fifth slice, whose first build wrote `SUBTOTAL(9,5)`, a formula Excel's
opening repaired by taking it out, for a formula no Excel cell holds
refused by name at the build; `PORT.15` is next free.
`PORT.15` was minted 2026-10-25 at the owner's word, from the same sitting
as `KERNEL.61` to `KERNEL.65`, for the language server: diagnostics,
completion, hover, definition and references over `.vla` files answered by
`vla-lang` through the Language Server Protocol, a VS Code extension its
first client and the pages' boxes its second, its code's home the owner's
call under Alonzo's `AD-2`; `PORT.16` is next free.
`PORT.16` was minted 2026-10-25 at the owner's word, from the third sitting
of that day (Alonzo's `docs/2030.md` §7.3, item 17), for sentences in a
cartridge's source: a source's English lines translated by the door into the
forms they mean before the pass, the sentence kept as a comment above them;
`PORT.17` is next free.
`PORT.17` was minted 2026-11-25 at the owner's word ("Mint the language
requests"), from Alonzo's `CART.17` (the fourth of its asks of the language;
`KERNEL.75`'s paragraph above), for DATALOG and its proofs in the language:
the reference's fixpoint ported into `vla-lang` ahead of `PORT.9`'s other
engines, a function of the machine's library, so that a cartridge's cells
reason by rules and show the proof, where the engines are the core's and a
game reaches only the language; where it lands is the owner's call, the
question Alonzo's `docs/ALGEBRA.md` §11.1 left for `PORT.9`'s scoping;
`PORT.18` is next free.
`PORT.18` was minted 2026-12-05 at the owner's word ("Go with A; mint and
scope the Frazaro item"), from his request of that day under the heading
"Spreadsheet Prolog" ("The time has come to port Frazaro's Prolog runtime to
Alonzo"), for PROLOG in the language: the reference's solver ported into
`vla-lang` ahead of `PORT.9`'s other engines, a function of the machine's
library whose clauses are a text and whose facts are ranges, so that a
cartridge's cells ask a question of rules and facts; A was the first of six
designs laid before him, the language crate, which answers for this engine
the question `PORT.17`'s paragraph above leaves open, and `PORT.17`'s fourth
decision, whether PROLOG follows by the same door; `PORT.19` is next free.

The `VLA` family had its row in the inventory above and no sentence here
until 2026-10-12, when the owner asked where `VLA.3` was minted. Its items
are the language's own, in both its implementations (`vla-lang` and the
VBA reference) and the treaty between them, and a closed one leaves
`BETA_ROADMAP.md` for the closed ledger as every item does. `VLA.1` was
minted 2026-10-10 at the owner's word, the day `vla-lang` 0.8.1 went to
crates.io, as the family's first item: the language tests itself, its
fixtures travelling with the crate, its laws holding on generated programs
and text a stranger wrote refused by name, never a crash; scoped, built,
owner-tested and committed the same day. `VLA.2` was minted 2026-10-10 at
the owner's word, the day `VLA.1` closed, from that item's A/B: the port's
expander sharing what the reference shares, so that a macro walking a list
costs its length, not its length squared; scoped, built, owner-tested and
committed 2026-10-12. `VLA.3` was minted
2026-10-10 at the owner's word, on Alonzo's request after its `SPEC.3`,
whose §12 named it the cartridge pass's next step: the expand-time object
model, a template macro reaching a column, an address and a text's
characters as it reaches a row; scoped, built, owner-tested and committed
the same day (`494100a`), and released in 0.9.0. `VLA.4` was minted
2026-10-17 at the owner's word, approving a scoping asked for in chat: the
formula syntax, a VLA expression written as a formula's text and read back,
the expander's `formula-expand` its writer at expand time, so that a
cartridge composes a formula from expressions; it takes the number two
records had given an unminted candidate for the same need (a macro's text
inside `&expand`, `KERNEL.28`'s note and Alonzo's `CART.2` decision 14),
and folds in what remained of `F.7`; scoped, built, owner-tested and
committed the same day, `F.7` closing with it. `VLA.5`, `VLA.6` and `VLA.7` were minted
2026-10-23 at the owner's word, from the sitting of 2026-10-22 on the
helper-hungry style (`BETA_REARVIEW.md`, THE METAMETAMACRO LINE): `VLA.5`,
`each`, a loop at expand time, and `assoc-expand`, a piece by its head,
so that a kit macro says what its rows are and never how to walk them,
scoped, approved, built, owner-tested and committed 2026-10-24;
`VLA.6`, a name at expand time, `define`, resolved by the pass before the
formula syntax sees the symbol, and `last`, a reference's twin, in the
syntax, with a reference's two parts, `sheet-expand` and `range-expand`,
scoped, approved, built, owner-tested and committed 2026-10-25; `VLA.7`,
the house style of VLA source, its rule-set, a formatter
that keeps comments and is proved by expansion, and the lint's refusals
by name. `VLA.8` is next free. `VLA.8` to `VLA.14` were minted 2026-10-25
at the owner's word ("Mint items to cover the 2030 gaps"), from the third
sitting of that day, VLA in 2030 (Alonzo's `docs/2030.md` §7.3;
`BETA_REARVIEW.md`, THE METAMETAMACRO LINE, the sitting of 2026-10-25):
`VLA.8`, functions at expand time with values and `let-expand`, its first
decision the doctrine's wording, the owner's, scoped, approved, built in
two slices, owner-tested and committed 2026-11-18; `VLA.9`, named pieces with
defaults, a macro's options named at the call, scoped, approved, built,
owner-tested and committed 2026-10-30; `VLA.10`, verbs that compose, the
fill's own place as a word, `self`, bound by `bind-expand` and read by the
walk alone, with `offset-expand` brought forward from `VLA.13`, and a verb an
expression over it, the nest staying refused, scoped, approved, built,
owner-tested and committed 2026-10-30; `VLA.11`, hygiene by
design, a parameter never a head, a redefinition refused unless declared a
`parameter`, a free symbol in a formula refused, scoped and approved
2026-11-19, built in three slices, owner-tested and committed 2026-11-19 to
2026-11-21; `VLA.12`, modules and `use`,
exports, qualified names and `describe` listing the macros loaded;
`VLA.13`, geometry as a value and the expander's shadow of the rows written;
`VLA.14`, the macro's proof and its trail, `example` under a `defmacro` and
every row's origin, `macroexpand-1` at a door. `VLA.15` was minted
2026-10-29 at the owner's word, from Alonzo's `KIT.6`, whose first slice
found what its third slice asks of the language (`BETA_REARVIEW.md`, THE
METAMETAMACRO LINE, the owner's word of 2026-10-29): `list?`, a word told
from a list; the anchored reference, written by the formula syntax beside
`last`; and a reference's first cell, a third form of the walk beside
`sheet-expand` and `range-expand`; one item for one need, scoped,
approved, built, owner-tested and committed 2026-10-29. `VLA.16` was
minted 2026-11-16 at the owner's word ("proceed with implementing option
#3 to improve readability"), from Alonzo's `KIT.6`, whose second slice
showed the kit's `cells` reading an entry's parts as `(car entry)` and
`(car (cdr entry))` (`BETA_REARVIEW.md`, THE METAMETAMACRO LINE): a list
of names where a loop's name stands, each bound to its part of the
element; scoped, built, owner-tested and committed 2026-11-16. `VLA.17` was
minted 2026-11-16 at the owner's word ("Add a funcall form to VLA's formula
syntax"), from `KERNEL.29`'s question of whether a function's `#VALUE!`
throws `APPLY` out: `(funcall f a ...)`, what `f` answers called with its
arguments, written `IF(c,SQ,PLUS1)(5)` where it stands and read back from
a call in place, which the reader refused. `VLA.18` was minted 2026-11-16
at the owner's word ("Mint, scope and build one VLA item: a raw string
literal"), from Alonzo's `ENGINE.40`, whose saved file writes each box a
person typed as `(draft "<box>" "<name>" #"<text>"#)`: a raw string,
`#"…"#`, a text written as it stands with no escape, read alike by the
reference, the port and `each_form`; approved, built, owner-tested and
committed 2026-11-17. `VLA.19` was minted 2026-11-17 at the owner's word
("Mint all three found items where they belong"), from `VLA.18`'s Found:
the string rule's other copies, each reading a raw string by the reader's
own rule. `VLA.20` is next free. `VLA.20` was minted 2026-11-25 at the
owner's word ("Mint the language requests"), from Alonzo's `CART.17` (the
third of its asks of the language; `KERNEL.75`'s paragraph above): a word
read before its form, a source's defines bound for the whole source, where
a `define` binds from the next form on and Cycles' Mind keeps its names
three hundred lines above its own section; held to the determinism wall at
its scoping, a declaration the smaller door. `VLA.21` and `VLA.22` were
minted 2026-12-28 at the owner's word ("we should prioritize adding
language features to Frazaro to reduce code bloat downstream in Alonzo. If
there's anything that can be added to Frazaro's 0.16.0, do so"), from
Alonzo's `CART.5`, whose rack said a module as its rows over stand-ins for
what the language lacked: `VLA.21`, `bind-expand` binding the words its form
names where it bound `self` alone, so that a macro gives each row of a block
a word for its cell; and `VLA.22`, `refuse-expand`, a refusal a source raises
in its own words, where a library wrote a form no load takes. `VLA.23` and
`VLA.24` were minted 2026-12-28 at the owner's word ("proceed with Found 3 &
7"), from `VLA.21`'s Found, its third and its seventh, which the measurement
on Alonzo's whole rack had left unminted that morning: `VLA.23`, a binder's
name written as a `bind-expand`'s word refused where the binder is read,
where the form bound the name itself and said nothing; and `VLA.24`, `(word?
x)`, a word told from a text, a number and a list. `VLA.25` is next free.

`SEC.19`, `SEC.20` and `SEC.21` were minted 2026-11-24 at the owner's word
("Go ahead with B4, B1 with B2, and B6"), the freeze fixes of the Microsoft
Store checklist built from the terrarium audit of 2026-09-27: the formula
Replace held to `SEC.15`'s list, a workbook a program opens opened as a
person would open it by hand, the Trust Center deciding about its macros
(the audit's `C59`), and the feedback log keeping no sentence that names a
secret (the log's half of `C18`). `SEC.22`, `SEC.23`, `SEC.24` and `TER-14`
were minted the same day, again at the owner's word ("The Founds should be
handled as open items in this security review, since we're preparing for an
official audit"), from what building those three found: the interpreter's
`Range.Replace` member, the standalone export's open of its own copy, a
compiled program's open, and a formula Replace that stops part-way where
Excel will not write a cell. `SEC.25` and `SEC.26` were minted the same
day from the owner's live tests, under the same word: the diagnostic report
naming files and not their folders, from the report he pasted back, and a
value that is a cell or a list past `SEC.4`'s guard, the interpreter's half
of the audit's `C6`, with what his test of it measured. `SEC.27` to
`SEC.33` were minted 2026-11-28 at the owner's word ("mint the September
audit's other open security candidates"), the audit's other open security
findings, each read against the code again that day: what a shared
workbook carries (`C18`'s rest), a value spliced into a formula Frazaro
writes (`C58`), a raw consent that survives a change of line breaks
(`C23`), a compiled program's value writes (`C6`'s compiled half), a line
break inside a text reaching the compiled module (`C30`), no way back from
a phrasebook "no" without the ribbon (`C65`), and an uninstall that can
leave Excel's auto-load entry behind (`C53`). The first three and the last
were named to him two days before; the other three the re-read added.
`SEC.34` was minted the same day by the build of `SEC.26`, under the
owner's standing word for this review that what a build finds is an open
item: whether Excel enters a text that begins with a full-width `＝` as a
formula, a question until it is measured. `SEC.35` was minted 2026-12-18
at the owner's word ("Yes, commit it and mint SEC.35"), under the same
standing word: found that day by `AXM.11`'s build, when its reader of two
open workbooks was made to ship, and measured by the owner in one cell. A
formula in any open workbook can call the add-in's public functions, and
one of them reads a file. `SEC.36` and `TER-15` are next free.

**`SIG.8` minted 2026-09-12 (owner), and `SIG.6`/`SIG.7` deliberately
skipped rather than spent.** The new item is the signing certificate as a
separately published artifact, so an IT department can deploy Frazaro as a
trusted publisher — scoped while closing `SIG.1`, which found that the
certificate exists but is distributed nowhere. It did **not** take the
family's nominal next free slot: `SIG.6` (one practicing auditor's verbatim
reaction, proposed by `ADVOCATUS.md`) is already cited as if real in
`VENTURE.md` §6.3 and §7 and in `MARKETING.md` §3.10, and `SIG.7` (the win
condition with an expiry, proposed by `VIABILITY.md`) is named in its own
review — both recorded as unminted candidates in `CONTEMPLATIONS.md`'s
collection table of 2026-09-09. Minting either number for a different item
would have resolved an outward-facing unbound symbol to the wrong
definition, which is the founding incident's own failure mode (SD-9) one
level up. They stay reserved for the items that already bear their names;
whoever collects them mints them as cited or declines them in writing.

**IN advanced between the 2026-08-18 and 2026-08-19 snapshots (recorded
then, left as-is here per this file's own nothing-is-pruned convention):**
`IN.9` → `IN.10` (user-procedure call/return, BETA_REARVIEW.md,
adjudication/scoping only — see the item's own "buy the decision now, defer
the artifact" framing). Several other families (`F`, `IN`, `G-`) advanced
further between the 2026-08-19 and 2026-08-28 snapshots via a different,
concurrent session's own grammar/interpreter work, not itemized here in
either refresh — each refresh's own scope is its own mint; the table itself
already reflects the current high-water marks regardless of who minted them.

**A second finding, same shape as the L./V./DR gap the founding audit
closed, surfaced by this refresh rather than by that one:** the `L`, `V`,
and `S` rows above jumped far past their prior snapshot (`L.11`→`L17`,
`V.1`→`V8`, and `S` is a wholly new row at `S6`) with no new item minted in
either quantity — because the **governed set includes every historical
`ALPHAn_ROADMAP.md` the glob matches (1 through 6 today), not only the
currently-open ledger**, and closed ledgers `ALPHA4_ROADMAP.md`/
`ALPHA5_ROADMAP.md` already carried bare-numeric tokens (`S6`, `L14`-`L17`,
`V2`-`V8`) in that shape before this file was ever written. Those are each
ledger's own internal sequencing, the same kind of thing REBUILD.md's `R1`-
`R11` is for that document — not draws against the rotating `L.`/`V.`
*dotted* families this file's own prefix inventory declares — but the
script's prefix grouping keys on the leading letters only, so a bare `V8`
and a dotted `V.1` land in the same high-water row and the bare form wins
on magnitude. **Not fixed by this pass** (the script's governed-set scope
and prefix-grouping logic are a design question, not a snapshot-staleness
one, and out of scope for a table refresh) — recorded here so the next
person minting a `V.*` or `L.*` ID reads `V9`/`L18` as noise from old,
closed ledgers, not as this file's own count, and reads the dotted form
(`V.2`, `L.12`) as the one actually free in the *live* rotating family.

**Three prefixes the founding audit found live but undeclared:** `L.` and
`V.` were already minted (`L.11`, `V.1`) and cited throughout BETA_REARVIEW.md,
but missing from this file's own prefix inventory (the "ordering" section,
now fixed). `DR` (`DR1`, `DR2`, both on `ALPHA6_ROADMAP.md`, DR2 currently
⛔ parked) was never declared anywhere. None of the three were ever
actually ambiguous — that was a documentation gap the audit closed, not a
collision the audit found.

**Spot-checked, not exhaustively reviewed:** the advisory-overlap output is
large (most of BETA_REARVIEW.md's own items are, unsurprisingly, *also* mentioned
in REBUILD.md and AUDIT.md's prose — that is normal cross-referencing, not a
collision). One family was checked by hand: the bare `G6`/`G7`/`G8`/`G9`/
`G11r` tokens that PROJECT_BRIEF.md and both ledgers share are the *same*
grammar items in both places (PROJECT_BRIEF.md line 53: "bucket 3 (Grammar)
in ledger order G.1 G11r → G.2 G7 → ..." — its own `G.1`–`G.5` is a
*sequencing* label over the same bare IDs, not a second meaning for them).
The remaining advisory-overlap entries were not individually verified; that
is future vigilance the script now makes cheap, not a claim this pass
makes about every row.

## Retired — never re-mint

| ID | Reason |
|---|---|
| `F1` (bare) | Alpha 1's interpreter-mode item. Collided with this file's `F.1` (the grammar/emitter ABI) during promotion into strategy — SD-9's founding incident, and the reason SD-9 and this registry exist. `IN.*` is where that work lives now; REBUILD.md still glosses `IN.*` as "Alpha 1's `F1`" for historical continuity, which is a citation of the retired form, not a re-mint of it. |

## What this pass did not do

Did not renumber REBUILD.md, LESSONS.md, AUDIT.md, or PROJECT_BRIEF.md —
out of scope, per the governed/advisory split above. Did not build fuzzy
meaning-comparison between documents; the governed-collision check is exact
and narrow by design (same normalized token, different punctuation, in the
one namespace that mints IDs), which is precisely SD-9's failure shape and
nothing broader was promised. Did not wire the script into an automated gate
— there is no CI runner in this project (`AS.6`'s "in CI" already means "in
`VlaSelfTest`," run by the human at the Windows box); running this script is
now a version-close step the same way running `VlaSelfTest` is.
