# The conformance treaty

*What holds every implementation of Frazaro to one meaning. `PORT.4`, slice 0
of `docs/HORIZON.md` section 12. The runner is `tools/prove.ps1`; this page is
the contract it enforces. Append-only, as every ledger in `docs/` is: a change
to the treaty is added and dated, never written over.*

## The reference, and how it testifies

The VBA in `src/` is the reference implementation (`SD-18`: a second-host
engine follows the goldens, never leads them). It cannot run outside Excel, so
it does not run in CI and never will. It testifies through the goldens it
produced, committed in `scripts/` by the owner after each live pass. An
implementation that reproduces the goldens has matched the reference without
the reference being present, which is the only arrangement under which a VBA
program and a Rust crate can be held to one meaning on every push.

The day an implementation passes every oracle below and the reference cannot
run where the suite runs, the reference changes hands. That is a dated
amendment to `SD-18`, written by the owner, never inferred by a script.

## The oracles

One corpus, read by every implementation unchanged. The runner's inventory
mode (`powershell -File tools\prove.ps1`) lists them with their counts.

1. **The translate goldens.** `scripts/instructions.txt`, the corpus program
   in English, with `scripts/prelude.vla` and `scripts/polyglotta/english.vla`
   as inputs, translates to `scripts/instructions_golden.vla` and to
   `scripts/instructions_golden.vba`. The comparison is byte for byte after
   line endings are normalized to LF and trailing blank lines are dropped.
2. **The interpreter golden.** `scripts/interpreter_golden.txt`, the Interpret
   backend's report over the corpus. It needs a workbook model (slice 6); it
   is inventoried now and scored then.
3. **The phrasebook proofs.** Every `(test ...)` form in a source phrasebook
   under `scripts/polyglotta/` (`english_expanded.vla` is an export, not a
   source, and is not an oracle).
4. **The engine proofs.** Every `(test-<engine> ...)` form under
   `scripts/proofs/`, with clingo as the second-lineage oracle wherever
   `tools/*_lp.ps1` exports a proof; `tools/check_proofs.ps1` holds their
   floors.
5. **The message catalogue.** Every refusal id in `src/VLA_Messages.bas`. An
   implementation refuses with the same id in the same situation; the proofs
   that pin a refusal are the test of this, not a separate count.
6. **The pins** in `src/VLA_Tests*.bas`. VBA today, so the reference's alone;
   they join the suite as the METAPROOF line turns them into proof files,
   which land under `conformance/pins/` when they exist.

A level passed is a floor that never goes down, as `check_proofs.ps1` holds
the proof corpus and `run_checks.ps1` holds its own count.

## The contract an implementation implements

A command line, so that a Rust binary, a PowerShell wrapper around anything,
or a future door can all be scored by the same runner.

- `<impl> translate-vla <program.txt> --prelude <prelude.vla> --phrasebook <file.vla>`
  writes the VLA text to stdout and exits 0. A refusal writes its message to
  stderr and exits 1.
- `<impl> translate-vba <program.txt> --prelude <prelude.vla> --phrasebook <file.vla>`
  writes the VBA text to stdout and exits 0, with the same refusal rule.
- `<impl> prove <proofs.vla>` runs every proof in the file and writes, as its
  last line, `PASS <n>/<n>` or `FAIL <k>/<n>` where `n` is the number of
  proof forms the runner counts in the file; it exits 0 only when every
  proof passes.

An implementation attempts the oracles its slice reaches and says so by
exiting 3 for an oracle kind it does not attempt; the runner reports those as
*not attempted*, never as passed. The runner takes `-Impl <path>`, the path
to an executable or a `.ps1`; arguments to the implementation itself go in a
wrapper script, so that what was run is a file someone can read.

## The runner proves itself first

`tools/prove.ps1 -Control` writes a fake implementation that answers each
oracle from the golden itself, and a mutant that answers with one byte
changed and one proof failed. The control must pass and the mutant must
fail, or the runner is not trusted to score anything. `tools/run_checks.ps1
-WithExtras` runs that control.

## Amendment of 2026-10-01: oracle 1b, the compile golden (`PORT.5`)

`PORT.5` ports the reader, the macroexpander and the emitters before it
ports English, so the first implementation to be scored reads VLA, not
sentences. The translate goldens already hold the two ends of that road,
and the step between them is a golden of its own:

- **1b. The compile golden.** `scripts/instructions_golden.vla`, read with
  `scripts/prelude.vla`, compiles to `scripts/instructions_golden.vba`. The
  comparison is the one oracle 1 makes: byte for byte after line endings
  are normalized to LF and trailing blank lines are dropped.

The input is the golden *without its first line*. `VlaWriteGoldens`
(`src/VLA_Tests.bas`) transpiles the VLA text and only then writes it to
disk under a `; GENERATED` stamp line, so that Lint VLA refuses the file by
name; every `' vla:N` tag in the `.vba` therefore numbers the lines of the
text that was transpiled, which is the file from its second line on. The
runner drops that one line and hands the implementation the rest as a
file whose path the result names, so that what was compiled is a file
someone can read. The stamp is the writer's mark, not part of the program,
and the language's reader never learns of it.

The contract gains one command:

- `<impl> compile <program.vla> --prelude <prelude.vla>` writes the VBA
  text to stdout and exits 0. A refusal writes its message to stderr and
  exits 1; exit 3 says the oracle is not attempted, as above.

Until an implementation reproduces the whole golden, `tools/check_compile_prefix.ps1`
holds the length of the prefix it matches as a floor that never goes down,
in the shape every other check keeps: a hardcoded, reviewable number, and a
`-Control` on a fake and a mutant. The day the prefix reaches the end is
the first reproduction of a golden by anything but the VBA, and the commit
that lands it says so.

`-Control` covers the new kind: the fake answers `compile` from the `.vba`
golden and the mutant changes one byte of it.

## Amendment of 2026-10-02: oracle 1's stamp, oracle 3's count, the proofs floor, and the data both read (`PORT.6`)

`PORT.6` ports English to the core, slice by slice, and its step 0 read the
goldens writer and the phrasebook loader before the first slice. What it
found is recorded here before any implementation attempts the oracles it
touches.

**Oracle 1's `.vla` golden begins with the writer's stamp.** `VlaWriteGoldens`
writes `instructions_golden.vla` under the same `; GENERATED` line the
amendment of 2026-10-01 describes for 1b, for the same reason. The runner
drops that one line before comparing, as `Write-CompileInput` does, and the
control's fake answers `translate-vla` from the golden less its first line.
The `.vba` golden carries no stamp.

**Oracle 1's goldens also carry `F.9`'s section markers, which the product
path does not write.** Beside the stamp, the writer splices one
`(raw "' ---- instructions.txt:N label ----")` line before the first
statement of every paragraph of `instructions.txt` (`InsertSectionMarkers`,
`VLA_Tests.bas`): 153 lines in the `.vla` golden, 153 comment lines in the
`.vba` golden, and every `' vla:N` tag in the `.vba` numbers the lines of the
marked text. `EnglishToVla` and `EnglishToVba`, the functions this contract
names and `VLA_Browser.bas` exports, write no marker. So no implementation of
`translate-vla` can reproduce the `.vla` golden as it stands, and none of
`translate-vba` the `.vba`, with or without markers, since the tags would
differ. The owner decides between two readings; the decision is a later
dated amendment:

- (a) the goldens keep the markers, and the runner marks the implementation's
  `translate-vla` output before comparing (a port of `EnglishParagraphs` and
  `InsertSectionMarkers` into the runner); the `.vba` golden is then scored
  as the implementation's `compile` of the runner's marked text, and
  `translate-vba` the command is scored only against that; or
- (b) the goldens are regenerated without the markers, `VlaWriteGoldens`
  writing `EnglishToVla`'s text under the stamp alone, so that oracle 1 is
  exactly what the product's Compile does; `check_compile_prefix.ps1`'s
  floor is lowered once to the new whole golden (predicted 291,316
  characters), with its reason, and the `src:N` tags remain the diff
  reader's anchor.

Until the decision, no implementation attempts oracle 1, and the runner
scores it as the goldens stand.

**Oracle 3's count.** The runner counted a phrasebook's proofs as the lines
beginning `(test` at any indentation: 481 for `english.vla`, which is its 479
top-level forms plus two `(test-success` lines inside generator templates,
and not the three proofs the generators make. The loader runs 482: 460
`test-success` and 22 `test-fail`, as `english_expanded.vla` shows. From this
date n is the number of `test-success` and `test-fail` forms the loader runs
after the phrasebook's own generators have expanded: the runner reads it from
the `<name>_expanded.vla` export beside the source when there is one, after
checking the export's `source-hash` stamp against the source (a stale export
fails the oracle rather than counting), and from the source's own top-level
forms otherwise. An implementation's `prove` prints the n it ran. In
`FAIL k/n`, k is the number of proofs that passed, so that a floor can read it.

**The proofs floor.** Until an implementation passes a file whole,
`tools/check_prove_floors.ps1` holds, per source phrasebook, the number of
proofs the built door passes as a floor that never goes down, in the house
style, with its own `-Control`; an exit of 3 counts as 0 passed. The `core`
CI job runs it after the build.

**What a `test-fail` form pins.** The words: the sentence must refuse, and the
refusal's text must contain the fragment, compared without case and with
whitespace collapsed (`RunVocabFailTest`). The id is not pinned by the form;
the fifth oracle pins it through the proofs' own refusals.

**The data both implementations read grows.** `core/data/words.vla`
(`VLA_English.bas`'s nine word tables) and `core/data/names.vla`
(`VLA_SentenceEngine.bas`'s six name lists), exported by
`tools/export_words.ps1` and `tools/export_names.ps1` and held to the VBA by
`tools/check_data_exports.ps1`, in the shape of the head table and the
message catalogue. And `scripts/tokenize.txt` with `scripts/tokenize_golden.txt`:
programs, and the reference's token report of each (`VlaWriteTokenGolden`,
`VLA_Tests.bas`), a golden the core's own tests hold its tokenizer to, not a
runner kind.

**`SEC.2`'s consent is a door's question.** No shipped phrasebook holds a
`(raw ...)` form. The core's loader takes a flag: without it a phrasebook
holding one is refused with `english-vocab-raw-consent-declined`, the
reference's own id for consent declined; with it the text loads, as the
reference's text path loads it for `VLA_Browser.bas`. The runner's phrasebook
is the shipped `english.vla`, and the runner passes no flag. A door grants the
flag only by a person's explicit act, never by default: the command line's
`--allow-raw`, the page's checkbox.

## Amendment of 2026-10-02, later the same day: the section markers leave the goldens (`PORT.6`)

The owner's call, on reading step 0: reading (b). `VlaWriteGoldens` writes
`EnglishToVla`'s text under the stamp alone, so oracle 1's `.vla` golden is,
less its first line, exactly what the translate path produces, and its `.vba`
golden is exactly what the product's Compile makes of it. `F.9`'s markers,
and the writer's machinery that made them, are gone; the `' vla:N src:N` tag
every statement carries remains the reader's anchor into the corpus. The
regenerated goldens carry no writer's mark but the stamp. Oracle 1b's input is
unchanged in kind, the golden less its first line, now 229,156 characters;
`tools/check_compile_prefix.ps1`'s floor is lowered once, from 301,861 to
291,316, the whole of the regenerated `.vba`, with this amendment as its
reason. Reading (a) is not taken: a mark the product never writes does not
enter the contract, and the one stamp line the amendment of 2026-10-01
tolerated is the whole of the exception.

## Amendment of 2026-10-02, the third that day: a library is inventoried, not scored (`LX.15`)

Oracle 3 scores every `.vla` under `scripts/polyglotta/` that is not an
export. `alien.vla` is not a phrasebook: it declares no `<lingua>-vla` rule
and carries no proof form; it is a library of macros a program includes
(`Use library "alien.vla"`), and its one top-level call expands to a
`(sub ...)`, which the reference refuses as no directive and the port
reproduced. So: a file under `scripts/polyglotta/` with no rule and no proof
form is a library. The runner inventories it under its own kind (`library`),
attempts nothing on it and counts it in neither column;
`tools/check_prove_floors.ps1` keeps no floor for it; the control's attempted
count leaves it out. The rule is lexical, read from the file (a rule is
`^\([a-z]+-vla(-override)?\b`, a proof the form at column 0), so an
implementation needs no list of names, and a library that one day declares a
rule or a proof is a phrasebook from that commit, scored whole. Of the other
seven dialects beside `english.vla`, five were refused by the reference at
load for defects in the files, found when the port's loader read them;
`LX.15` mends the files and leaves the treaty as it was: oracle 3 is every
proof the reference passes, and after `LX.15` that is every proof in every
phrasebook.

## Amendment of 2026-10-02, the fourth that day: the refusal golden (`PORT.6`, slice 6f)

The fifth oracle says an implementation refuses with the same id in the same
situation, and that the proofs pin it. The proofs pin the refusals the
phrasebooks happen to provoke, twenty-two `test-fail` forms, by their words;
the English modules raise 125 ids. So the data both implementations read
grows by one more golden, in the token golden's shape: `scripts/refusals.txt`,
cases under `=== program <name>` and `=== phrasebook <name>` lines, each
named for the id it means to reach (a program translated after `english.vla`
loads, a `---` line dividing a phrasebook the case needs from its program;
or a phrasebook loaded after `english.vla` under the case's name), and
`scripts/refusals_golden.txt`, the reference's reading of each
(`VlaWriteRefusalGolden`, `VLA_Tests.bas`): one record per case,
`REFUSED<TAB><line><TAB><id><TAB><text>`, the line `EnglishLastErrorLine()`
for a program and `-` for a phrasebook, or `TRANSLATED` or `LOADED<TAB><n>
rules` where the reference does not refuse. It is a golden an
implementation's own tests hold to (`core/src/english/refusals.rs`), not a
runner kind; `tools/check_refusal_golden.ps1` holds its shape and its
coverage: the fixture's cases and the golden's agree, every case refuses,
every id is the catalogue's, and the distinct ids never go down, 113 of the
125 at this amendment. A case is named for an intention; the golden records
what the reference says, and a case the reference does not refuse is mended
or removed, never kept.

The twelve the golden cannot reach are a door's, elsewhere, or unreachable.
`english-program-file-not-found` and `english-vocab-file-not-found` are a
door's: the contract's commands refuse a missing program or phrasebook with
those ids and exit 1, a missing prelude with `vla-file-not-found` and a
missing VLA source with `vla-source-not-found`, the catalogue's text in every
case. `english-vocab-raw-consent-declined` and
`english-vocab-requires-capability-ungranted` are the door's two gates
(above), which the reference's text loader never asks. The two `-overwrite`
ids belong to file-writing commands the contract does not have. G-RENDER's
three are the reverse direction, VLA to English, not this path.
`english-extra-words-after-statement` reaches a caller only wrapped in
`english-test-failed-to-translate`, whose text carries it. And
`english-slot-value-not-one-form` and `english-unknown-slot-category-runtime`
are defensive arms that registration keeps unreachable.

## Amendment of 2026-10-03: oracle 7, the build golden (`PORT.7`)

`PORT.7` writes workbooks from the core: `frazaro build` turns a program's
sentences into an `.xlsx`, and the roadmap's oracle for it is "fixture
sentences to a golden `.xlsx`, byte for byte; the file opened in Excel,
Sheets, Calc and Numbers". This golden differs in kind from every other
golden here, and the treaty says so plainly. The VBA reference writes no
workbook file; it writes cells through Excel's object model, and Excel
saves. So there is no reference output to reproduce. The golden is the
core's own output, blessed by the owner opening it in Excel and looking at
what the slice promised, each live pass recorded in `docs/BETA_REARVIEW.md`
under `PORT.7`. What the oracle then holds is that the writer never drifts
from what was blessed without a regenerated golden committed beside the
change, and that a second implementation of the writer gives the same
bytes. `SD-18` is untouched: the language's meaning still flows from the
VBA through oracles 1 to 6; what the writer adds is a file format, whose
reference is ISO/IEC 29500 and the hosts that open it.

- **7. The build golden.** `scripts/build/fixture.txt`, a program in
  English, with `scripts/prelude.vla` and `scripts/polyglotta/english.vla`,
  builds to `scripts/build/fixture_golden.xlsx`. The comparison is byte for
  byte with no normalization: a workbook is a zip, and a zip is bytes. The
  golden is the one `.xlsx` the repository tracks (`.gitignore` names it).

The contract gains one command:

- `<impl> build <program.txt> --prelude <prelude.vla> --phrasebook <file.vla>
  [--phrasebook ...] --out <file.xlsx>` writes the workbook to the path
  `--out` names, writes nothing else anywhere, and exits 0. A refusal writes
  its message to stderr and exits 1; exit 3 says the oracle is not attempted,
  as above. The runner gives a path in its scratch directory and names it in
  the result, so that what was built is a file someone can open.

**Deterministic bytes, as a property of the golden.** Every entry of the
archive is stored, so a part's bytes are the bytes in the file; every entry
is stamped 1980-01-01 00:00:00, the zip epoch, the one value that reads as
no clock; the entries go in a fixed order with no extra field and no
comment; the two property parts name Frazaro and carry no date and no
person. The same sentences and the same core give the same bytes on every
machine. `tools/check_build_golden.ps1` holds the golden's length as a floor
that never goes down, in the house style; compares the door's build to the
golden, naming the first differing part and offset; and reads the methods
and the stamps off the golden itself, so that a clock, a compressor or a
dependency reaching the writer fails on every push even with a regenerated
golden. Its `-Control` passes a fake that copies the golden, fails a mutant
with one byte changed inside the worksheet part, and catches a copy with one
stamp moved. The `core` CI job runs it after the build. The runner's
`-Control` covers the kind too: the fake copies the golden to `--out`, and
the mutant changes one byte of it.

**What slice 7a's golden holds.** One sheet, `Frazaro`: the fixture's lines
in column B from row 1 exactly as written, blank lines included, and `OK`
in column C beside every line that is not blank, which is what the add-in's
Check marks (`DoCheck`, `VLA_IDE.bas`); the widths, the fills, the hidden
column A and the gridlines are `BuildWorkspace`'s. The fixture's sentences
are chosen from what slice 7b renders into cells (a value into a cell, a
formula into a cell and into rows of a column, `Work on sheet`, a write into
a cell of a named sheet), so that the golden grows by sheets, slice by
slice, and the fixture stays a program the add-in runs as well.

## Amendment of 2026-10-03, later: `rebuild` joins oracle 7 (`PORT.7`, slice 7c)

A built workbook carries a defined name, `Frazaro.Build`, holding one
string: the core's version and, for the sentences, the prelude and each
phrasebook in order, `sha256:<hex> over <n> non-whitespace bytes`, the
digest `EnglishSourceHash` gives a phrasebook (`VlaSha256HexSkippingWhitespace`,
`VLA_Digest.bas`), so that the stamp reads the same whatever line endings
the sources had. `core/src/sha256.rs` is that digest's third
implementation, and `tools/check_hash_twin.ps1` holds it to the same FIPS
vectors as the VBA and the PowerShell.

The contract gains one command:

- `<impl> rebuild <file.xlsx> --prelude <prelude.vla> --phrasebook <file.vla>
  [--phrasebook ...]` reads the sentences back out of the workbook's
  `Frazaro` sheet, checks the stamp against them and against the files
  given, builds again, compares the bytes whole, and prints one line:
  `This workbook was built from these N sentences by Frazaro <version>:
  yes.` or `...: no. <why>`, exiting 0 for yes and 1 for no. A workbook
  with no stamp, or one a host has saved since (its parts are no longer
  stored as the writer stores them), is refused with `rebuild-not-a-build`
  and exit 1; exit 3 says not attempted.

Oracle 7 now asks both: the build is the golden byte for byte, and
`rebuild` of what was built says yes. The runner's control fakes answer
`rebuild` by comparing the file to the golden, and `check_build_golden.ps1`
runs `rebuild` on the golden itself.

## Amendment of 2026-10-03, the third that day: a second golden, built into a workbook (`PORT.7`, slice 7d)

`frazaro build` takes `--into <model.xlsx>`: the program's sheets are added
to a workbook someone else made, whose parts are copied as the compressed
bytes they already are, byte for byte, and only the parts that must know
about the new sheets are edited at the one place each needs (the workbook's
sheet list, names and `calcPr`; its relationships; the content types; the
styles, whose lists grow at their ends). A sentence that writes into one of
the model's own sheets is refused (`build-into-model-sheet`), as is a file
that is not a workbook (`build-into-not-a-workbook`) or one whose part has
a shape this version does not edit (`build-into-unsupported`).

Oracle 7 gains a row. `scripts/build/into.txt`, built into
`scripts/build/model.xlsx` with the prelude and `english.vla`, is
`scripts/build/into_golden.xlsx` byte for byte. The model is a fixture
written by `tools/build_model_fixture.ps1`: deflated throughout, with a
string table, a calculation chain, a defined name and two sheets, the
shape Excel saves, so that the core's own inflate decodes real streams and
the merge is held against a package with everything a model has. The
contract's `build` takes `--into <model.xlsx>` for this row.

`rebuild` of a workbook a build was added to checks the stamp and the
build's own sheets, rendered again from what the stamp recorded of the
model (its fingerprint, how many cell formats it had, the metadata index),
and says so: the model's own parts cannot be remade without the model, so
the answer is `yes` for the sheets the build added, never for the workbook
whole. The fakes answer `rebuild` for this row as for the first, by
comparing the file to its golden.

The determinism pin (`check_build_golden.ps1`) reads the second golden
against the model: every entry is either one of the model's, copied with
the model's own method, checksum and size, or stored by this writer; every
stamp is the epoch either way, since the writer rewrites every header.

## Amendment of 2026-10-03, the fourth that day: the web door's build (`PORT.7`, slice 7e)

The web page builds the workbook too, through the core's C-ABI
(`frazaro_build_xlsx`): the rows typed are the program, the prelude and
phrasebooks inside the page are the files, and *Download as .xlsx* hands
the bytes over with their SHA-256 shown beside the button. The runner
scores an executable or a script, not a page, so the web door is held to
oracle 7 where its bytes are made: the core's own test puts
`scripts/build/fixture.txt` through the C-ABI record and requires the
first golden byte for byte, with the golden's digest as the record's id.
A page and the command-line door built from the same core therefore give
the same file for the same sentences, and the digest the page shows is the
line `frazaro build` prints, which is the check a person makes by eye.

## Amendment of 2026-10-03, the fifth that day: oracle 8, the reflect golden (`PORT.8`, slice 8a)

`PORT.8` reads workbooks in the core: `frazaro reflect` prints a workbook's
file as the relations of `REFLECT` (Stage 0.1 of `docs/SINGULARITY.md`;
the roadmap's `AXM.8`), with no host on the machine. As with oracle 7, the
VBA reference has no output to reproduce here: it reads a workbook through
Excel's object model and never opens the file, and `AXM.8`'s `REFLECT` over
COM is not built. So the relations' shape is fixed here in words before any
implementation prints them; the expected-relations files are the core's own
output, blessed by the owner opening each fixture in Excel and reading it by
eye, the fixture, the cell, the formula and the precedent named in
`docs/BETA_REARVIEW.md` under `PORT.8`; and the VBA's `REFLECT`, when it
comes, is held to the same files over COM through the `(workbook …)` clause
`AXM.8` names. The reference reader for a formula's references (`AXM.7`,
the `refers` relation) is the language's: it lands in the VBA first, with a
golden of its own in the token golden's shape, and slice 8b ports it; until
then a reader prints no `refers` row. `SD-18` is untouched.

**The relations, their order and their spelling.** One form a row, in the
proof corpus's notation. A reader prints `(sheet "<name>" <state>)` for
every sheet in tab order, the state `visible`, `hidden` or `very-hidden`;
then `(name "<name>" "<refers-to>")` for every defined name sorted by its
name without case, a sheet-scoped name spelled `Sheet!Name` with the sheet
quoted as a reference quotes it, the refers-to text as the file holds it,
and Excel's own `_xlfn.` placeholder names, which no one defined, left out;
then `(table "<name>" "<sheet>" "<range>")` for every Table by its sheet's
tab order then its name; then sheet by sheet in tab order, cell by cell in
document order (row-major), each cell's `(cell "<sheet>" "<addr>" <value>)`
when the file holds a value, then its `(formula "<sheet>" "<addr>"
"<text>")` when it holds a formula, then, from 8b, its `(refers
"<sheet>!<addr>" <to>)` rows sorted by their second field. A value is the
file's own text for a number, never a float round trip; a VLA string as
`WriteDatum` writes one for a text; `true` or `false`; `(error "#DIV/0!")`;
`(date "2026-10-03")` for an ISO date cell. A formula's text begins with
`=` and drops `_xlfn.`, `_xlfn._xlws.` and `_xlpm.`, which is what
`Range.Formula` returns and the formula bar shows; a shared formula's
children carry the first cell's text with its references moved by the
cell's distance, as Excel shows them; an array formula, legacy or dynamic,
is its anchor's text, and the cells it spills into are values alone; a
reference to another workbook keeps the file's `[n]` until 8b resolves it.
A formatted cell with no value has no row. A formula cell has a `cell` row
only when the file holds its cached value, so a workbook the writer built
and no host has opened has `formula` rows and no `cell` rows for them.
`changed` comes from `diff` (8c) alone and `ran` from no file: a reader
prints seven of the eight.

- **8. The reflect golden.** Four rows, each a fixture workbook to its
  expected relations: `scripts/reflect/fixture.xlsx` (written by
  `tools/build_reflect_fixture.ps1`, deflated, in Excel's shape, holding
  every case the walker has an arm for) to
  `scripts/reflect/fixture_relations.vla`; the two build goldens read back,
  `scripts/build/fixture_golden.xlsx` to
  `scripts/reflect/build_fixture_relations.vla` and
  `scripts/build/into_golden.xlsx` to
  `scripts/reflect/build_into_relations.vla`, which ties oracle 7 to oracle
  8 (what the writer wrote is what the reader reads); and the model the
  into golden was built into, `scripts/build/model.xlsx` to
  `scripts/reflect/model_relations.vla`. A fixture a host saved joins as a
  row the day the owner commits one (the Excel-saved copy of the first
  build golden, predicted in the rear-view to read as that golden's
  relations plus five `cell` rows). The comparison is the one oracle 1
  makes: byte for byte after line endings are normalized to LF and trailing
  blank lines are dropped; the goldens carry no stamp.

The contract gains one command:

- `<impl> reflect <file.xlsx>` writes the relations to stdout in the order
  above and exits 0. A refusal writes its message to stderr and exits 1,
  and the rows written before it stand, since a reader streams; exit 3 says
  the oracle is not attempted. A file that is not a workbook, a part holding
  a `DOCTYPE` or an entity (no entity is ever expanded), and a shape a
  version does not read are refused through the catalogue, under the source
  `VLA-Reflect`.

`tools/check_reflect_golden.ps1` holds each golden's line count as a floor
that never goes down, in the house style; compares the door's output to
each golden whole, naming the first differing line; and reads the fixed
order off each golden itself (the `sheet` rows first, then `name`, then
`table`, then the cell rows grouped by sheet in the order the `sheet` rows
gave), so that a golden regenerated by a printer that drifted fails on
every push. Its `-Control` passes a fake that prints the golden, fails a
mutant that changes one value, naming the line, and fails a copy of a
golden with a row out of order. The `core` CI job runs it after the build.
The runner's `-Control` covers the kind: the fake prints the golden beside
its fixture and the mutant changes one character.

`--counts` is a door's mode, not an oracle: counts and times alone, one line
a sheet by position and one for the workbook, so that a measurement over a
confidential model leaves nothing but numbers on the screen; it is how the
reader gives `AXM.1` its second number.

## Amendment of 2026-10-04: oracle 8's fifth row, a host's save (`PORT.8`, slice 8a's live pass)

The owner saved `scripts/build/fixture_golden.xlsx` from Excel 365 with
nothing changed, as `scripts/reflect/saved.xlsx`; it is kept as Excel wrote
it, as `model.xlsx` is, and its relations are
`scripts/reflect/saved_relations.vla`. They read as the amendment above
predicted: the first build golden's thirty rows, and a `cell` row before
each formula's `formula` row for the value the host computed, five in all.
One spelling the prediction did not name: a defined name whose text
constant is longer than 255 characters is rewritten by Excel on save as
`_xlfn._LONGTEXT("…","…")`, the literal split in two, and a `name` row
prints that text, since a `name` row holds what the file holds. A later
slice that reads names' formulas (8b, `refers`) meets it as a call with
two string arguments and no reference. The row joins the check's floors
(35) and the runner's kind; the fake answers it from its golden.

## Amendment of 2026-10-04, later: the refers golden (`AXM.7`, for `PORT.8` slice 8b)

The reference reader for a formula's references landed in the VBA first, as
the amendment of 2026-10-03 said it would: `src/VLA_Refers.bas`, `AXM.7`.
Its golden joins the data both implementations read, in the token golden's
shape: `scripts/refers.txt`, cases under `=== <name>` lines, each the cell
holding the formula spelled as a `refers` row spells its first field
(`Model!B3`, `'Q1 Data'!C5`) and then the formula with its `=`; and
`scripts/refers_golden.txt`, the reference's reading of each
(`VlaWriteRefersGolden`, `VLA_Tests.bas`): one record per reference in
formula order, `<kind><TAB><the token as written><TAB><the second field of
its refers row>`, or `NONE` where the formula holds none, then one record
`R1C1<TAB><the formula in R1C1 relative to the cell>`. The kinds are eleven:
`cell`, `range`, `column`, `row`, `name`, `structured`, `external`, `3d`,
`spill`, `unreadable` and `broken`, the last for `#REF!`, which the earlier
amendment did not name and which a real model holds after every deleted
row. The third field is the second field of oracle 8's `refers` row exactly:
a bare reference is qualified by the case's sheet, `$` marks are dropped and
letters upper-cased (`Model!B1`, `Data!A:A`, `'Q1 Data'!A1:B2`); a name, a
structured reference, an external reference and a 3D span stand as written;
a spill is its cell with `#` (`Model!A1#`); `(unreadable "INDIRECT")` and
`(unreadable "OFFSET")` come once per call, with the read going on inside
the call, so `OFFSET(A1,1,0)` still yields `A1`; a broken reference is
`Model!#REF!`, or `#REF!A1` as written after a deleted sheet. A sheet
qualifier is quoted when the name holds a character outside letters, digits,
the underscore and the period, starts with a digit, or is itself cell-shaped
or R1C1-shaped, an apostrophe inside doubled (the period's place and the two
shapes were settled by the owner's pass of 2026-10-04: `Q1.Data` is written
unquoted, `R1C1` and `A1` quoted); the same rule spells both ends of a row,
so the relation joins to itself whatever Excel's rule does in a corner. The R1C1 record is Excel's `FormulaR1C1` spelling: `R[-2]C[-1]`,
`R1C1`, `RC`, a whole column or row written once when its two ends render
alike (`C[-1]`, never `C[-1]:C[-1]`), every qualifier kept as written. Two
limits are in the fixture, not hidden: `LET` and `LAMBDA` binders read as
names, and an external name as the formula bar shows it (`Book.xlsx!Rate`)
reads as a sheet-qualified name, since without the workbook a book's name
and a sheet's are one shape; the file's `[1]!Rate` reads as external.

It is a golden an implementation's own tests hold to (`core/src/refers.rs`,
from slice 8b), not a runner kind. `tools/check_refers_golden.ps1` holds its
shape and its coverage, host-free, with a `-Control`: the fixture's cases and
the golden's agree, every case is a cell then a formula, every golden case
ends in its R1C1 record, every kind is one of the eleven, and the distinct
kinds never go down, all eleven at this amendment from 85 cases. The golden
was written by hand ahead of the reference's first run and is committed as
the prediction, so that the owner's empty `git diff` after
`? VlaWriteRefersGolden()` witnesses something. When 8b lands, the shared
formula's children of the earlier amendment are moved by the ported
scanner's third renderer, the writer's mover, which the build golden holds
and this golden does not.

## Amendment of 2026-10-04, the third that day: `refers` rows, a link's book named, two more counts and `--cone` (`PORT.8`, slice 8b)

Slice 8b ports `AXM.7`'s reader into the core, `core/src/refers.rs`, one arm
per arm of `src/VLA_Refers.bas`, held to the refers golden by its own test
as the amendment above says; and the reader prints what the amendment of
2026-10-03 deferred to it. Oracle 8's rows change in two ways, and the two
build goldens, the model and the saved copy change with the fixture:

- After a cell's `formula` row come its `refers` rows, `(refers
  "<sheet>!<addr>" <to>)`: the first field the cell as a reference spells
  it (`Model!B3`, `'Q1 Data'!B3`), the second the spelling the amendment
  above fixed for the refers golden's third field (`Model!B1`, `Data!A:A`,
  `Model!1:3`, `Rate`, `Sales[Amount]`, `Model:Scratch!B1`, `Model!A1#`,
  `[Rates.xlsx]Sheet1!A1`, `Model!#REF!`, `(unreadable "INDIRECT")`), one
  row per distinct second field, sorted by the second field as printed, so
  that a quoted reference comes before an unreadable form (`"` sorts before
  `(`). A formula with no reference has no `refers` row, and a cell with no
  formula has none. The relation is a set; the scanner's duplicates, kept in
  formula order, serve its renderers.
- A `formula` row's text names a linked workbook by its file: the file's
  `[1]` becomes `[Rates.xlsx]` through the external link's relationship, as
  the formula bar shows it while the linked book is open and as the first
  amendment predicted; a link with no file name keeps its `[n]`. The
  `refers` row spells the same. While the linked book is closed, Excel's
  bar shows the path it resolved for the link
  (`'C:\...\scripts\reflect\[Rates.xlsx]Sheet1'!A1`, the owner's pass of
  2026-10-04); the file holds no such path, and a row never prints one.

The five goldens are regenerated by the door, the owner reads the fixture
beside them, and the check's floors rise: 70 to 90, 30 to 38, 30 to 35, 11
to 13 and 35 to 43, the refers rows being 20, 8, 5, 2 and 8. Every row's
sheet is quoted by the reader's one rule (`quote_sheet`, the port of
`RefersQuoteSheet`), which quotes a cell-shaped or an R1C1-shaped sheet
name as the amendment above says; no golden changed by it. The writer's
mover, which moves a filled formula's references and renders a shared
formula's children, is a renderer over the ported scan from this slice;
the build golden and every shared child in the reflect goldens hold it
unchanged.

Two door's modes, not oracles, since each prints a time or holds nothing
a golden could compare:

- `--counts` gains two numbers a sheet and for the workbook: `distinct-r1c1`,
  the formulas compared in R1C1 relative to their cells so that a formula
  filled down counts once (the workbook's number is the distinct across its
  sheets; both are capped at 2^20), and `unreadable`, the `INDIRECT` and
  `OFFSET` calls, where a cone is blind. `AXM.1`'s instrument printed the
  same two numbers over COM.
- `--cone <Sheet!A1>`, given once or more: one line a root, `cone <root>:
  cells N formulas N inputs N blanks N sheets N depth N blind N names N
  tables N external N broken N unresolved N`, then `truncated` when the
  walk stopped at its cap of four million cells, then the times. The root
  is the one address printed, since the caller typed it. The cone is
  walked breadth-first from the root over the references the reader finds
  in each formula: a cell is one cell; a range, a column or a row is the
  cells inside it that the file holds (a blank inside a range feeds nothing
  and is not counted); a name is what the `name` relation says it refers
  to, scanned in turn, a sheet-scoped name found by the sheet written in
  front of it, then the formula's own sheet, then the workbook; a
  structured reference is its Table's whole range, the Table named in front
  of the brackets or the one the cell sits in; a 3D span is the sheets
  between its ends in tab order; a spill is its anchor; an external
  reference is counted and not followed; `#REF!` is counted as broken,
  `INDIRECT` and `OFFSET` as blind, and a sheet, name or Table the file
  does not have as unresolved. `cells` counts the distinct cells reached
  that the file holds, the root among them, `formulas` and `inputs`
  dividing them; `blanks` the single-cell references to cells the file does
  not hold; `depth` the longest chain, each cell counted at the shortest
  chain that reaches it. A root that is not a cell as `Sheet!A1` or
  `'Q1 Data'!A1`, or one naming no sheet, exits 2. This is `AXM.1`'s rule's
  clause 3 made exact: the cone Excel's `Precedents` could only put between
  a floor and a ceiling is sized through the file. The ten cones on a real
  model wait for `AXM.13`, as the counts do.

## Amendment of 2026-10-04, the fourth that day: oracle 9, the diff golden (`PORT.8`, slice 8c)

Slice 8c compares two workbooks' files through the reader of oracle 8:
`frazaro diff <old.xlsx> <new.xlsx>` prints the `changed` relation of
`REFLECT` (Stage 0.3 of `docs/SINGULARITY.md`; the roadmap's `AXM.11`,
whose `changed(addr, old, new)` from a saved copy or from another file this
is, with no host on the machine) and the sheets in one file alone. As with
oracle 8, the VBA reference has no output to reproduce: `AXM.11`'s `DIFF`
over COM is not built, so the rows' shape is fixed here in words first, the
goldens are the core's own output, blessed by the owner reading both files
of each pair in Excel, and the VBA's `DIFF`, when it comes, is held to the
same rows from its saved-copy and other-file sources. `SD-18` is untouched.

**The rows, their order and their spelling.** Sheets are matched by name
without case, as Excel names them. A sheet of the old file with no match is
`(sheet-removed "<name>" <state>)`, in the old file's tab order; a sheet of
the new file with none is `(sheet-added "<name>" <state>)`, in the new
file's tab order; then a matched sheet whose state differs is
`(sheet-changed "<name>" <old-state> <new-state>)`, in the new file's tab
order, the name as the new file spells it; the states are the `sheet` row's.
A sheet in one file alone is never matched and its cells are not listed, so
a renamed sheet is a removal and an addition, as `AXM.11` says. Every other
difference is one row of one relation, `(changed "<key>" <old> <new>)`:
first the names and Tables, which share one namespace in a workbook,
matched by name without case and sorted by it, the key a name as its `name`
row spells it (`Rate`, `Model!Local`) or a Table's name, a name's side its
refers-to text quoted and a Table's its sheet and range as `Data!A1:B5`,
`blank` where that file has none; then sheet by sheet in the new file's tab
order, cell by cell in document order, the key the cell as a reference
spells it (`Model!B3`, `'Q1 Data'!B2`), which is the spelling `refers` uses
for its second field, so that `AXM.11`'s rules join `changed` to `refers`
with no parser and a repointed name is a changed precedent of every formula
that refers to it. A cell's side is `blank` where the file holds nothing at
the address, its value as a `cell` row prints it, `(formula "<text>")` for
a formula whose cached value the file does not hold, or `(formula "<text>"
<value>)` for one it does. A cell is changed when its formula's text or its
value differs; two numbers are one value when both read as a number and are
equal (`800` and `800.0`), since a writer other than Excel spells a float
with its point and a model touched by a script would otherwise show every
float cell changed; every other value compares by kind and text, so a text
`"5"` over a number `5` is a change. A formula whose text is unchanged and
whose cached value moved is a change, which is what `cause` needs.

- **9. The diff golden.** Three rows, each a pair of fixture workbooks to
  their difference: the first build golden against its Excel-saved copy,
  `scripts/build/fixture_golden.xlsx` and `scripts/reflect/saved.xlsx` to
  `scripts/reflect/build_fixture_saved_diff.vla` (the stamp name's
  `_xlfn._LONGTEXT` rewrite and the five cached values, six rows); the
  model against the into golden built into it, `scripts/build/model.xlsx`
  and `scripts/build/into_golden.xlsx` to
  `scripts/reflect/model_into_diff.vla` (what `--into` added: three sheets
  and the stamp name, four rows); and the reader's fixture against a
  changed copy of it, `scripts/reflect/fixture.xlsx` and
  `scripts/reflect/changed.xlsx` to
  `scripts/reflect/fixture_changed_diff.vla` (one edit for each arm, listed
  in `tools/build_reflect_fixture.ps1`, which writes the copy with
  `-Changed`; twenty-four rows, and no row for a `800` that became
  `800.0`). The changed copy joins oracle 8 as its sixth row,
  `scripts/reflect/changed_relations.vla`. The comparison is the one oracle
  1 makes: byte for byte after line endings are normalized to LF and
  trailing blank lines are dropped; the goldens carry no stamp.

The contract gains one command:

- `<impl> diff <old.xlsx> <new.xlsx>` writes the rows to stdout in the order
  above and exits 0, rows or none: the rows are the answer, as `reflect`'s
  are, and two files that hold the same sheets, names, Tables and cells
  print nothing. A refusal, which is the reader's (oracle 8's three, raised
  for whichever file raised it), writes its message to stderr and exits 1,
  the rows written before it standing; exit 3 says the oracle is not
  attempted.

`tools/check_diff_golden.ps1` holds each golden's line count as a floor
that never goes down; compares the door's output to each golden whole,
naming the first differing line; and reads the fixed order off each golden
itself (the `sheet-removed`, `sheet-added` and `sheet-changed` rows in that
order and first, then the `changed` rows whose key is not shaped like a
cell, then the cell rows grouped by sheet and ascending within one), so that
a golden a drifted printer regenerated fails on every push. Its `-Control`
passes a fake that prints the golden, fails a mutant that changes one value,
naming the line, and fails a copy of a golden with a row out of order. The
`core` CI job runs it after the build, and `tools/prove.ps1` scores the
three pairs as the kind `diff`, its `-Control` covering the kind as it does
for oracle 8.

`--counts` is a door's mode, not an oracle: `sheets-removed N sheets-added N
sheets-changed N names N tables N cells N compared N` and the times,
`compared` being the addresses either file holds on the matched sheets,
nothing from inside either file.

## Amendment of 2026-10-05: oracle 10, the audit golden (`PORT.8`, slice 8d)

Slice 8d asks Stage 2.3's audit list of a workbook's file: `frazaro audit
<file.xlsx>` prints where the workbook's risks are, six of the seven
questions of the roadmap's `AXM.10` (the totals that do not foot wait for a
meaning of "total"), each a named walk over the reader's relations with no
engine and no host. As with oracles 8 and 9, the VBA reference has no
output to reproduce: `AXM.10`'s queries over the live workbook are not
built, so each walk is defined here in words first, the goldens are the
core's own output blessed by the owner reading the fixture in Excel, and the
VBA's audit, when it comes as `DATALOG` over `REFLECT`, is held to the same
findings. `SD-18` is untouched.

**The walks, in words.** A *typed-over constant* is a cell holding a value
and no formula whose nearest cells above and below in its column that the
file holds both hold formulas with one text in R1C1 relative to their own
cells. An *inconsistent formula* is a formula cell whose nearest such
neighbours agree in R1C1 while it differs. A cell at either end of a
column, or whose two neighbours do not agree, is never judged; a blank
between is passed over, since "nearest the file holds" is the rule; an
array formula's spilled cells are values, so one between two like formulas
reads as typed over, a limit the fixture avoids and this sentence records.
An *unused name* is a defined name that no formula's `refers` names and no
other name's refers-to names, a name matched by its bare text without case
and without scope; Excel's own `_xlfn.` placeholders and its `_xlnm.` names
(print areas, filter databases) are never reported, nor are Frazaro's own
marks, the build stamp `Frazaro.Build` that `rebuild` reads and the add-in's
`VLAt_` names, which no formula refers to by design (a finding every built
workbook carried would teach the reader to skip the line). An *empty reference* is
a single-cell reference in a formula, not a range, a column, a row, a name,
a spill or a link, to a sheet the file has, whose cell has no row: a
formatted blank is empty, and a sheet the file lacks is not judged here
(the cone's `unresolved` counts it). A *hidden sheet* is a `sheet` row whose
state is not `visible`. An *external link* is a formula's reference into
another workbook, as `refers` spells it.

**The rows, their order and their spelling.** One finding is one row:
`(typed-over "<cell>" <value> "<expected>")`, the cell as a reference
spells it, its value as a `cell` row prints it, and the neighbours' formula
rendered at the cell, which is the formula a fill would have put there;
`(inconsistent "<cell>" "<formula>" "<expected>")`, the formula as written
and the neighbours' rendered at the cell; `(unused-name "<name>"
"<refers-to>")`, the name as its `name` row spells it; `(empty-reference
"<cell>" "<target>")`, the formula's cell and the target as its `refers`
row spells it; `(hidden-sheet "<name>" <state>)`; `(external-link "<cell>"
"<target>")`. The order: the six relations in that order; inside one, sheet
by sheet in tab order and cell by cell in document order, a formula's
targets sorted as its `refers` rows are and listed once each, the names by
name without case, the hidden sheets in tab order.

- **10. The audit golden.** Three rows, each a fixture to its findings:
  `scripts/reflect/fixture.xlsx` to `scripts/reflect/fixture_audit.vla`
  (the fixture gains a sheet, `Review`, holding one case of each column
  walk and the two empty references; nine findings with the unused names,
  the hidden sheets and the link it had); the changed copy,
  `scripts/reflect/changed.xlsx` to `scripts/reflect/changed_audit.vla`
  (six: no hidden sheet, `Deep` unused, one empty reference, since the
  copy fills `Model!H1`); and the first build golden,
  `scripts/build/fixture_golden.xlsx` to
  `scripts/reflect/build_fixture_audit.vla` (three: `Output!C3` and `C4`
  refer to `B4` and `B5`, which nothing holds, a finding in a file the
  writer made from a sentence that filled a formula past its data). The
  reflect goldens of the fixture and the changed copy grow by the new
  sheet's forty rows, and the diff golden of the pair by one row,
  `Review!D2`, recomputed in the copy. The comparison is the one oracle 1
  makes.

The contract gains one command:

- `<impl> audit <file.xlsx>` writes the findings to stdout in the order
  above and exits 0, findings or none: a workbook with nothing to report
  prints nothing. A refusal is the reader's, exits 1, and since the index is
  built before any walk, no finding is printed before one; exit 3 says the
  oracle is not attempted.

`tools/check_audit_golden.ps1` holds each golden's line count as a floor
that never goes down; compares the door's output to each golden whole,
naming the first differing line; and reads the fixed order off each golden
itself (the six relations in order, the cell rows of one grouped by sheet
and never descending, the names never descending), so that a golden a
drifted printer regenerated fails on every push; its `-Control` passes a
fake, fails a mutant naming the line, and fails a copy with a row out of
order. The `core` CI job runs it after the build, and `tools/prove.ps1`
scores the three rows as the kind `audit`.

`--counts` is a door's mode, not an oracle: `typed-over N inconsistent N
unused-names N empty-references N hidden-sheets N external-links N` and the
times, nothing from inside the file: the number internal audit wants of a
model it may not show.

## Amendment of 2026-10-05, later: OpenDocument, the reader's second format (`PORT.8`, slice 8e)

Slice 8e reads an OpenDocument spreadsheet, `.ods`, into the same relations:
`frazaro reflect`, `diff` and `audit` take either file, and oracles 8, 9 and
10 hold both formats to one spelling. The VBA reference opens an `.ods`
through Excel, which converts it on the way in, so as with every row of
these oracles the goldens are the core's own output, blessed by the owner
opening the fixture in Excel, which opens `.ods`, and reading it by eye.

**What is read.** The `mimetype` entry must say spreadsheet; another
OpenDocument kind is refused by name. Everything else is read from
`content.xml`: the automatic styles, for a table style whose `display` is
`false` (a hidden sheet; the format has no very-hidden); each `table:table`
as a sheet in document order; the named expressions, a sheet-local one
behind its sheet as `Model!Local` (the fixture carries none sheet-local,
since Excel's reader of `.ods` removed one as unreadable content on
2026-10-05 and a fixture Excel is to open keeps its names workbook-level;
the reader's own test holds the sheet-local case), a named range's address
and a named expression's text both spelled as a `name` row's refers-to; the database
ranges as `table` rows (Calc's named rectangle with a header row, the
nearest kin of a Table; the anonymous ones autofilters leave are not); and
the other files the formulas reach. Styles, settings, the manifest and the
metadata are never decoded, and a `DOCTYPE` is refused as in a package.

**A cell's value** is what the file holds: `office:value` as written for a
float, a percentage or a currency, never a float round trip; a boolean; a
date, or a time as its ISO duration, under `date`; a string from its
paragraphs, each `text:p` a line, a `text:s` its spaces, with annotations
and drawings passed over; an error where Calc's `calcext:value-type` says
`error` or, lacking that marker, where a formula cell's string is one of
Excel's seven error literals, the gap the format leaves, or where Excel's
own writing says `office:value-type="error"`, a value type the format does
not define. A repeated row or cell is read once per repetition, which is
what the file says, and an empty one, however often repeated, costs
nothing (Excel writes the empty rows below the data as one row repeated a
million times holding one cell repeated sixteen thousand); a matrix
formula is its anchor's, an array anchor, and the cells it spills into are
values; a formatted cell with nothing in it has no row, as in a package.

**A formula's text** is OpenFormula (`of:=SUM([.B1:.B2];[Data.A1])`) and is
printed as the formula bar shows it in Excel and in Calc alike
(`=SUM(B1:B2,Data!A1)`): the namespace prefix dropped; each bracketed
reference spelled in A1, the sheet quoted by the one rule and a sheet
marked absolute with `$` unmarked, two sheets as a 3D span
(`Model:Scratch!B1`, `'Q1 Data:Q4 Data'!A1`), a source as the file's name
in brackets (`['file:///…/Rates.xlsx'#$Sheet1.A1]` as
`[Rates.xlsx]Sheet1!A1`); `;` between arguments as `,`; the reference
operators `~` and `!` as `,` and a space; `COM.MICROSOFT.` dropped from a
function's name, so that `COM.MICROSOFT.SEQUENCE(2)` reads `SEQUENCE(2)`.
Excel's own writing is read too: a name written `$$Name` reads `Name`, and
`COM.MICROSOFT.SINGLE(x)`, Excel's spelling of implicit intersection, reads
`@x`, which is what Excel's bar shows for it. A link whose address is
relative, which the format allows, Excel's reader drops as unreadable
content (the owner's openings of 2026-10-05), so the fixture's is absolute
(`'file:///C:/Rates.xlsx'#$Sheet1.A1`), and a reader prints the file's
name alone either way. So the one reference reader reads both formats and
every `refers` row keeps its spelling.

- **The rows oracles 8, 9 and 10 gain.** The fixture written again in
  ODF's terms, `scripts/reflect/opendocument.ods`
  (`tools/build_reflect_ods_fixture.ps1`, its stored `mimetype` first as
  the format requires), to `scripts/reflect/opendocument_relations.vla`
  (oracle 8's seventh row: the package fixture's 130 lines less `Broken`'s,
  with `Secret` hidden, E1 a plain range and A6 a date value); the package
  fixture against it, `scripts/reflect/fixture.xlsx` and
  `scripts/reflect/opendocument.ods` to
  `scripts/reflect/fixture_opendocument_diff.vla` (oracle 9's fourth pair:
  six rows, four of them things one format cannot say and two the scope of
  the name `Local`, sheet-local in the package and workbook-level in the
  twin for Excel's sake, and nothing else); and
  its findings, `scripts/reflect/opendocument_audit.vla` (oracle 10's
  fourth row: eight). And the twin as Excel 365 saved it on 2026-10-05,
  `scripts/reflect/opendocument_saved.ods`, kept as Excel wrote it: oracle
  8's eighth row, `scripts/reflect/opendocument_saved_relations.vla` (127
  lines: Excel's own dialect, `Q1 Data` renamed `Q1_Data`, the link's
  formula gone); oracle 9's fifth pair, the twin against it,
  `scripts/reflect/opendocument_opendocument_saved_diff.vla` (nine rows,
  what Excel's ODF writing changes and nothing else); oracle 10's fifth
  row, `scripts/reflect/opendocument_saved_audit.vla` (seven, the link's
  finding gone with its formula). The comparison is the one oracle 1
  makes.

`tools/check_reflect_golden.ps1`, `check_diff_golden.ps1` and
`check_audit_golden.ps1` each gain the rows with their floors, and
`tools/prove.ps1` the six rows.

## Amendment of 2026-10-05, later still: the web door's reader (`PORT.8`, slice 8f)

The web page reads a workbook too, through the core's C-ABI
(`frazaro_reflect`, `frazaro_audit`, `frazaro_diff`): a file the person
picks is read by the browser into the module's memory, and the Reflect
pane prints the record's text, the lines `frazaro reflect`, `audit` or
`diff` print for the same file. The runner scores an executable or a
script, not a page, so the web door is held to oracles 8, 9 and 10 where
its text is made: the core's own test puts `scripts/reflect/fixture.xlsx`,
its changed copy and the OpenDocument twin through the C-ABI records and
requires the goldens whole, `fixture_relations.vla`, `fixture_audit.vla`,
`fixture_changed_diff.vla` and `opendocument_relations.vla`. A page and
the command-line door built from the same core therefore print the same
lines for the same file, and what a person copies from the pane is what
the door prints. A refusal names the file as the page gave its name, where
the door prints its path, and is otherwise the catalogue's text; a name
the page does not give reads `the file`.

## Amendment of 2026-10-05, the egress golden (`SEC.15`, the formula sink)

Every formula a program writes now passes one sink per implementation,
and the sink refuses by name a formula that reaches outside the workbook on
its own: in the reference, `VlaSetFormula` (`src/VLA_Runtime.bas`, above
the inject boundary, so the compiled program carries it), which Compile's
emitted code calls where it wrote `.Formula2 =` and Interpret's `Formula`
member calls too; in the core, `build`'s `write_formula`, so that
`frazaro build` and the web page's download refuse the same text
(`build-formula-egress`, the line, the function and the sentence; the
reference's two backends say it with the runtime's own `rt-formula-egress`,
the function and the cell, through the program's step report). The scan
is the reference's `VlaFormulaEgress`, ported as `core/src/egress.rs`: any
text written through the formula member, whatever it begins with; a string
literal, a quoted name and a bracket group stepped over; a run of
identifier characters followed by spaces, tabs or line breaks and then `(`
a call, the file prefixes `_xlfn.` and `_xlws.` stripped from its front,
the rest compared without case to the list whole; a `|` outside the three
groups a DDE link; the first hit in text order named in upper case, a DDE
link as `DDE`. The list is 23 names, each with its reason in SEC.15's
entry: `WEBSERVICE`, `FILTERXML`, `HYPERLINK`, `RTD`, `IMAGE`,
`STOCKHISTORY`, `CALL`, `REGISTER`, `REGISTER.ID`, `EXEC`, `INITIATE`,
`EXECUTE`, `POKE`, `REQUEST`, `SEND.MAIL`, `DDE`, `IMPORTXML`,
`IMPORTDATA`, `IMPORTHTML`, `IMPORTRANGE`, `IMPORTFEED`, `GOOGLEFINANCE`
and `GOOGLETRANSLATE`.

The golden joins the data both implementations read, in the token golden's
shape: `scripts/egress.txt`, cases under `=== <name>` lines, each one text
as the sink receives it (joined with a line break where there are more
than one); and `scripts/egress_golden.txt`, the reference's reading of each
(`VlaWriteEgressGolden`, `VLA_Tests.bas`): one record, `REFUSED<TAB><the
name>` or `WRITTEN`. It is a golden an implementation's own tests hold to
(`core/src/egress.rs`, `the_egress_golden_is_reproduced`), not a runner
kind. `tools/check_egress_golden.ps1` holds its shape and its coverage,
host-free, with a `-Control`: the fixture's cases and the golden's agree in
order, every record is `WRITTEN` or `REFUSED` with a listed name or `DDE`,
the reference's list (the `listed = "…"` line of `VlaFormulaEgress`) and
the core's (`EGRESS_NAMES`) hold the same names, every listed name is
reached by a `REFUSED` record and `DDE` by the link shape, and the list
never shrinks below its floor, 23 at this amendment from 55 cases, 37
refused. The golden was written by hand ahead of the reference's first run
and is committed as the prediction, so that the owner's empty `git diff`
after `? VlaWriteEgressGolden()` witnesses something. Oracle 1b's golden
changes with the emitter, its eighteen formula writes now calls to
`VlaSetFormula`; the comparison is unchanged in kind.

## Amendment of 2026-10-07: oracle 11, the view golden (`KERNEL.4`, the view record)

`KERNEL.4` draws one window of the sheet model as the view record, the
first implementation of the kernel's projections seam (`CONTRIBUTING.md`,
"The kernel and its seams"; `web/CALLOSUM.md` §7, decisions 1 and 2):
`frazaro view` translates a program and builds it as `frazaro build`
builds it, into the model in memory, writes nothing, and prints one window
of one sheet as the lines a viewport draws from. As with oracles 7 to 10,
the VBA reference has no output to reproduce here: it draws nothing, since
Excel is its view. So the record's shape is fixed here in words before a
viewport reads it; the goldens are the core's own output, blessed by the
owner reading each against the fixture workbook open in Excel; and
`SD-18` is untouched, the record being a projection of the model the
writer builds and the reader reads, never a new meaning.

**The record, its order and its spelling.** One form a row, in the proof
corpus's notation. First `(sheet "<name>" visible)` for every sheet of
the model in tab order (a model nothing has hidden); then one `(window
"<sheet>" "<range>")`, the window as asked, its sheet spelled as the
model spells it and its range as a reference spells one (`B2` for one
cell, `A1:F20` for more); then one `(extent "<sheet>" "<range>")`, the
sheet's used rectangle, or `(extent "<sheet>" none)` for a sheet with no
cell; then one `(gridlines "<sheet>" on|off)`; then `(column "<sheet>"
"<letters>" <width|none> shown|hidden <format|none>)` for every column of
the window's span that has settings, in column order, the width in
characters as `ColumnWidth` counts them; then `(format <index> <fill|none>
general|text wrap|nowrap)` for format 0 and every format the window's
columns and cells use, ascending, the fill six hex digits; then the cells
of the window in row-major order, each as the reader spells it, `(cell
"<sheet>" "<addr>" <value>)` for a value or `(formula "<sheet>" "<addr>"
"<text>")` for a formula, followed by `(style "<sheet>" "<addr>" <index>)`
when the cell's format is not 0 and `(sentence "<sheet>" "<addr>" <row>)`
when a sentence wrote it, the row being the program line, which is the row
of the `Frazaro` sheet holding that sentence. A value is a literal or a
folded formula; a formula is text the host would compute, and the record
never shows one as the other, since the core computes nothing until
recalculation lands (`KERNEL.7`). A shared formula's children show the
master's text with its references moved, as the reader shows them; a
dynamic-array formula shows its text in each cell it was written to.

**Without a window** the door shows the sheet's whole extent, or `A1`
alone for a sheet with no cell. A sheet the program does not make is
refused naming the ones it does (`view-sheet-unknown`); a text that is not
a rectangle of cells, a whole column or row included, is refused as
written (`view-window-not-a-range`); both under the source `VLA-View`, and
both the core's alone, as the writer's and the reader's refusals are.

- **11. The view golden.** Six rows, each a fixture program, a sheet and a
  window to its expected record under `scripts/view/`:
  `scripts/build/fixture.txt`, sheet `Frazaro`, no window, to
  `fixture_frazaro.vla`; sheet `Output`, window `A1:F20`, to
  `fixture_output.vla`; sheet `Output`, window `B2:C3`, to
  `fixture_output_b2_c3.vla`; sheet `Data`, no window, to
  `fixture_data.vla`; `scripts/build/into.txt`, sheet `Output`, no window,
  to `into_output.vla`, and sheet `Checks`, no window, to
  `into_checks.vla` (the second fixture viewed without its model: its
  formulas read the model as text, which a view can show). The comparison
  is the one oracle 8 makes: byte for byte after line endings are
  normalized to LF and trailing blank lines are dropped; the goldens carry
  no stamp.

**The free oracle.** The window is drawn from the model; the file the
writer writes is written from the model; the reader reads the file. So the
`sheet`, `cell` and `formula` rows of a built model's sheet viewed whole
are `reflect`'s rows for that sheet of the written file, row for row, and
the core's own test (`core/src/view.rs`,
`the_view_of_a_built_model_is_the_reflect_of_its_file`) holds it for both
build fixtures. Oracles 7, 8 and 11 are one model seen three ways.

The contract gains one command:

- `<impl> view <program.txt> --sheet <name> [--window <A1:F20>] --prelude
  <prelude.vla> --phrasebook <file.vla>` writes the record to stdout in
  the order above and exits 0. A refusal, the translation's, the build's
  or the view's, writes its message to stderr and exits 1; exit 3 says the
  oracle is not attempted.

`tools/check_view_golden.ps1` holds each golden's line count as a floor
that never goes down, in the house style; compares the door's output to
each golden whole, the corpus prelude and `english.vla` named, naming the
first differing line; and reads the fixed order off each golden itself
(the `sheet` rows, one `window`, one `extent`, one `gridlines`, the
`column` rows, the `format` rows with 0 first and ascending, then the
cells in row-major order with each cell's `style` and `sentence` rows
right after it, every body row on the window's sheet), so that a golden
regenerated by a printer that drifted fails on every push. Its `-Control`
passes a fake that prints the golden, fails a mutant that changes one
value, naming the line, and fails a copy of a golden with a format row
moved below a cell row. The `core` CI job runs it after the build. The
runner gains the kind: `tools/prove.ps1` inventories the six rows and
scores them as it scores the reflect kind, the corpus prelude and
`english.vla` named as the build kind names them; its `-Control` fake
answers each from the golden of the window, found by the program's name,
the sheet and the window, and its mutant changes one character.

## Amendment of 2026-10-07, later: `prove` over a distro folder (`KERNEL.2`)

A distro is a folder, the unit the build tools take (`web/CALLOSUM.md`
§14.1; `distros/english/README.md` has the shape): its `distro.vla` names
the prelude, the base phrasebook, an overlay an edition loads after it, the
dialects a language picker offers, the libraries and the examples, by
reference, each path relative to the folder. Three readers take the one
file, the page builder, the add-in builder and the core, and
`tools/check_distro.ps1` holds every manifest to the shape all three rely
on. The treaty gains no new golden: a distro is proved by the proofs its
phrasebooks already carry, oracle 3 applied to the folder.

The contract gains the folder form of one command:

- `<impl> prove <folder>`, the folder holding `distro.vla`, proves the
  distro whole and writes one line a book: the base phrasebook alone, as
  oracle 3 proves a file (`english: PASS 800/800`), then the overlay and
  each dialect loaded over the base, as the page and the add-in load them
  (`pirate over english: PASS 20/20`), a library listed and not scored, and
  as its last line the total, `PASS n/n` or `FAIL k/n`, where n is the sum
  over the books the manifest names; exit 0 only when every book passes.
  Each failing proof is printed before its book's line, as the file form
  prints it. The manifest's prelude is the prelude unless `--prelude` names
  another; a folder with no `distro.vla` is refused
  (`distro-manifest-missing`), a manifest the implementation cannot read
  is refused naming what is wrong (`distro-manifest-invalid`), and a file
  the manifest names that is not there is refused as a named file is.

The runner gains the kind: `tools/prove.ps1` inventories `distros/english`
and `distros/espanol` and scores each as it scores a phrasebook, n summed
over the manifest's books with each book counted as the file form counts
it (a book the manifest names twice, as the espanol distro names its
overlay among the dialects, counts twice, since the door proves it twice);
its `-Control` fake reads the manifest and answers `PASS` per book and in
total, and its mutant answers `FAIL`. At this amendment: english, 632
proofs over eight books; espanol, 662 over nine.

## Amendment of 2026-10-08: oracle 12, the calc golden, and oracle 11's `value` row (`KERNEL.7`, recalculation)

`KERNEL.7` lands recalculation's first slice: a parser for operators and
calls over the reference scanner `refers.rs` already has, the dependency
graph from `refers`, evaluation in topological order, a cycle refused by
name, Excel's error values as a value kind, and a registry seam for
functions, in the language crate (`vla-lang/src/calc/`), with Excel's
library registered through the seam from `frazaro-core` (`core/src/excel.rs`)
as the declared subset. The VBA reference has no recalculation of its own:
Excel is its evaluator, so the reference for this oracle is Excel's own
saved values, as `web/CALLOSUM.md` §7 decision 3 recorded when it amended
`HORIZON.md` §12.2 and as this treaty's decision 7 there foresaw. `SD-18`
is untouched: the language's forms, the grid and the references are still
held to the goldens the add-in writes, and what this amendment adds is a
second reference for one thing the add-in never did.

**The subset, by measurement.** A function enters the subset with its
fixture and its measured frequency, never by taste (`KERNEL.6`'s rule).
At this amendment the subset is the fourteen functions the engine's first
cartridges need (`Alonzo/SPEC.md` §13: `IF`, `AND`, `OR`, `NOT`, `SUM`,
`MIN`, `MAX`, `ABS`, `INT`, `MOD`, `ROW`, `COLUMN`, `CHOOSE`, `SIN`, the
comparisons and the arithmetic), which are the language's own; six more by
the two corpora of Jansen and Hermans (2015, Table IV: `AVERAGE`, `ROUND`,
`SUMIF`, `COUNTIF`, `ISNUMBER`, `ISBLANK`); and `IFS`, on its fixture
`scripts/reflect/saved.xlsx`. Every function's evidence is a row of
`excel::SUBSET`, and the one line that admits a function is a row there with
its fixture. A formula outside the subset is not an error: its cell shows
`not computed here` with the function named, and a cell that reads it
inherits the label.

**The tolerance, stated before the oracle.** The language's own functions
carry none: their tests hold exact values. The agreement of a computed
value with a host's cached one carries one stated tolerance: two numbers
agree when they round to the same fifteen significant digits, the
precision Excel documents for its arithmetic; two texts when equal byte for
byte; two truth values or two errors when the same. A number the file
spells that no double holds, a date cell, and an error outside the seven a
cell can hold (`#NULL!`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`,
`#N/A`) are not compared. The negative zero a double can hold is spelled
`0`, since no cell holds one.

**The record, its order and its spelling.** `frazaro calc <file>` reads
the workbook through the reader of oracle 8 into the grid, computes every
formula, and prints one form a row, in the proof corpus's notation. First
`(cycle "<Sheet!A1>" "<Sheet!B2>" ...)` for every cycle, its cells sorted,
the cycles by their first cell; then one `(calc "<sheet>" "<addr>"
"<formula>" <computed> <cached> <verdict>)` per formula cell, sheets in tab
order and cells in row-major order within a sheet, the formula as the bar
shows it with its `=`, the computed value spelled as a `cell` row's value
is (`15`, `"big"`, `true`, `(error "#DIV/0!")`) or `(not-computed
"<name>")` naming the function or the construct this version does not
read, or `(not-computed cycle)` for a cell in a cycle or reading one; the
cached value the file holds, spelled as the reader spells it, or `none`;
and the verdict, `agree`, `differ` or `unchecked`, the last whenever there
is nothing to compare. The constructs not read in this slice, each named
as written: an array constant, implicit intersection by `@` or by a space,
a union in parentheses, a spill range, a structured reference, a link into
another workbook, and a range where one value is wanted, which a legacy
formula intersects and a dynamic one spills, and which the text alone does
not tell apart (`KERNEL.8` takes them with the `@` operator). A cycle, an
unreadable reference and a function outside the subset refuse nothing
here, since a workbook is read as it is; the engine's `load` refuses the
first two by name (`calc-cycle`, `calc-function-not-computed`, under the
source `VLA-Calc`, the language's own), as `Alonzo/SPEC.md` §2 asks.

- **12. The calc golden.** Seven rows, each a fixture workbook to its
  recalculation under `scripts/recalc/`: `scripts/reflect/saved.xlsx`, the
  first build golden as Excel 365 saved it, to `saved_calc.vla`, every row
  `agree`; `scripts/reflect/fixture.xlsx`, the reader's fixture with every
  reference kind, to `fixture_calc.vla`, no row `differ`; its OpenDocument
  twin `scripts/reflect/opendocument.ods` to `opendocument_calc.vla`, no
  row `differ`; `scripts/build/fixture_golden.xlsx`, the core's own build
  with no cached value, to `build_fixture_calc.vla`, every row `unchecked`;
  `scripts/recalc/subset.xlsx`, the subset's fixture, built by the door
  from `scripts/recalc/subset.txt` with one formula per function and per
  coercion this slice claims, to `subset_calc.vla`, every row `unchecked`;
  `scripts/recalc/subset_saved.xlsx`, the owner's save of that fixture from
  Excel 365, to `subset_saved_calc.vla`, no row `differ` and 102 `agree`,
  the four this slice does not compute named; and `scripts/recalc/edges.xlsx`,
  built from `edges.txt`, to `edges_calc.vla`, every row `unchecked` until an
  Excel save of it beside, `edges_saved.xlsx`, joins this list at no row
  `differ`. That is how every rule of coercion enters the oracle with the
  fixture that shows it: Excel's save of the subset corrected two of this
  slice's first rules the evening it was made, a number's General spelling
  (fixed while the decimal exponent is between -14 and 14, scientific
  outside, the boundaries LibreOffice's automatic number format draws and
  the edges fixture holds) and a text read through a reference in a logical
  test (`IF` coerces the text `TRUE` found in a cell as it coerces a typed
  one). The comparison is the one oracle 8 makes: byte for byte after line
  endings are normalized to LF and trailing blank lines are dropped; the
  goldens carry no stamp.

**Oracle 11 gains a row.** After each `(formula ...)` row of the view record
comes `(value "<sheet>" "<addr>" <v>)`, the formula's computed value under
the same library, spelled as a `cell` row's value is, or `(not-computed
...)` as above: the row `Alonzo/SPEC.md` §4.5 and decision 14 named for
this item, so that the record stays the oracle of the engine's plane. A
view of a program built without its model shows the values its own sheets
give, so a reference to a sheet or a name the model lacks is `#REF!` or
`#NAME?`, as Excel would show them in a workbook lacking them
(`into_checks.vla`). The six view goldens were regenerated with the row,
`check_view_golden.ps1`'s floors rose with them (26, 18, 12 and 10; the two
windows with no formula unchanged), and its order rule places the `value`
row right after its formula row, before the `style` and `sentence` rows. A
grid before its first step shows no `value` row, which is `view_text`'s
record and the engine's at load.

**The free oracle.** The study's workbooks (`scripts/study/`, `KERNEL.3`)
carry cached values a PowerShell evaluator computed, so they are no
fixture of this oracle; but `check_recalc_golden.ps1` holds their
agreement, 80, 80, 8 and 8 formulas with none differing, two lineages of
evaluation agreeing on every value, with no golden stored.

The contract gains one command and one mode:

- `<impl> calc <file.xlsx|.ods>` writes the rows to stdout in the order
  above and exits 0 whenever the calculation ran, `agree` or `differ`;
  with `--counts`, one line of counts and times alone (`formulas`,
  `computed`, `not-computed`, `cycles`, `agree`, `differ`, `unchecked`).
  A refusal, the reader's, writes its message to stderr and exits 1; exit 3
  says the oracle is not attempted.
- `<impl> reflect <file> --functions` is a door's mode, not an oracle:
  one `(function "<NAME>" <n>)` row per function the formulas call, `n`
  the formula cells calling it, most called first, counts alone, so that
  `KERNEL.6`'s histogram can be taken over anyone's models.

`tools/check_recalc_golden.ps1` holds each golden's line count and its
`agree` count as floors that never go down, in the house style; the fixed
order and the row shapes read off the golden itself; each fixture's pin
(every row `agree`, no row `differ`, or every row `none unchecked`); the
door's rows against each golden whole, naming the first differing line;
and the study's agreement. Its `-Control` passes a fake that prints the
golden and the agreement, fails a mutant that changes one value and reports
one `differ`, fails a copy of the saved golden with one `agree` turned to
`differ`, and fails a copy with a cycle row after the calc rows. The `core`
CI job runs it after the view check. The runner gains the kind:
`tools/prove.ps1` inventories the seven rows and scores them as it scores
the reflect kind; its `-Control` fake answers each from the golden by the
fixture's name, and its mutant changes one character.

## Amendment of 2026-10-09: oracle 11's `row` and `look` rows, a sheet's own state, and the loader its inverse (`KERNEL.22`, the handle and the four calls)

An engine keeps a grid in the language's memory and views it through the
same record (`vla_lang::machine`; `Alonzo/SPEC.md` §4), which asks three
things of oracle 11 and moves no golden, since no model a program builds
holds any of them:

- **A `(sheet ...)` row prints the sheet's own state**, `visible`, `hidden`
  or `very-hidden`, the reader's three words, where every row said
  `visible` before. An engine's twin of a sheet `X`, `X.last`, the previous
  frame, is `hidden` and listed after the sheets it twins, in their order.
- **`(row "<sheet>" <n> <height|none> shown|hidden)`**, one row per row of
  the window that has settings, ascending, after the `column` rows: the
  `column` row's twin (`Alonzo/SPEC.md` decision 19).
- **`(look "<sheet>" <value> <format>)`**, one row per entry of the sheet's
  look map, in the order declared, after the `format` rows, each look's
  format among the formats printed: every cell of the sheet holding the
  value draws with that format in place of its own (the same decision).

**The record's inverse.** The language's loader (`vla_lang::machine::load`)
takes every row the record and the reader print, `sheet`, `cell` and
`formula` over a cell or a range, `value` after its formula, `name`,
`gridlines`, `column`, `row`, `format`, `look`, `style` and `sentence`, and
skips by name `window`, `extent`, `refers` and `table`; a record of a whole
sheet loaded and viewed again is the same record, row for row. That is
held by the language's test over the five view goldens whose window holds
the sheet's extent (the sixth, `fixture_output_b2_c3`, clips its window
inside the sheet, so its `extent` row is not the loaded cells') and over a
model holding every row kind, stepped and saved, as an engine's save is
made. No new oracle number: the four calls are one implementation's
surface, with no second to hold to them; 13 stays the expansion golden's.

## Amendment of 2026-10-10: a fresh build holds the values it computes (`KERNEL.20`, its fifth slice)

A workbook the core builds is computed once under the declared subset, as
the view record's `value` rows are, and each formula cell the subset
computes holds its value, as a file a host saved holds the values the host
computed: a number in the writer's spelling, zero as `0`; a text with
`t="str"`; a truth value with `t="b"`; an error with `t="e"`; a number no
cell can hold as `#NUM!`, as a value cell spells it. A formula the subset
does not compute (a function outside it, a construct not read, a cycle, a
cell reading one) holds none. The workbook's `calcPr` still asks the host
to compute every formula when it opens the file, so a host shows its own
values and a reader that does not calculate reads the build's. A build
added to a model (`--into`) holds no value, since its formulas may read the
model's own cells and names, which the build does not read.

What it moves:

- **Oracle 7.** The first build golden is regenerated, each of its five
  formulas holding its value (11,443 bytes, the floor raised); the into
  golden is the same bytes. `rebuild` builds again and compares whole, as
  before, and says yes to both.
- **Oracle 8.** The slice-8a sentence that a workbook the writer built and
  no host has opened has no `cell` rows for its formulas now holds only for
  a build added to a model: `build_fixture_relations.vla` gains a `cell` row
  before each of its five formula rows, the five `saved_relations.vla`
  shows Excel computing, and is 43 rows.
- **Oracle 9.** `build_fixture_saved_diff.vla`, the build golden against
  Excel's save of it, loses its five `changed` rows: the values the build
  holds are the ones Excel computed and saved, spelled as Excel spelled
  them. The stamp's rewrite is the one row left, and the floor is lowered
  from 6 to 1 for that reason.
- **Oracle 12.** The three fixtures the door builds, `fixture_golden.xlsx`,
  `subset.xlsx` and `edges.xlsx`, are built again and hold the build's own
  values, so their rows read `agree` where the subset computes (5, 102 and
  16) and `none unchecked` where it does not (the subset's four). Their
  `agree` is agreement with the build's own evaluation, not with a host;
  the rows that hold the evaluator to a host stay `saved_calc.vla` and
  `subset_saved_calc.vla`. `check_recalc_golden.ps1` pins the three
  `built`: no row differs, and no value the evaluator computes is missing
  from the file.

The measurement the amendment rests on: the subset's fixture built again
and compared with the owner's Excel 365 save of it (`subset_saved.xlsx`)
differs in six rows, where the build without values differed in 107: the
stamp, a formula Excel respelled (`1E307` as `1E+307`, both `#NUM!`), and
the four formulas this version does not compute. Every one of the 102
values the build holds is the value Excel saved, spelled as Excel saved it.

## Amendment of 2026-10-10: a fill Excel cannot share, written one formula a cell (`PORT.13`)

The writer held every formula filled into a range as one shared formula,
and Excel refused to open a build whose fill read another sheet: [MS-XLS]
`SharedParsedFormula` forbids a shared formula a reference to another sheet
or workbook, an array constant, a union, an intersection, a range operator
and a `#REF!`, and Excel writes such a fill one formula a cell. Now, so
does the writer: each cell of a fill holding any of these, or a table's
column, a spill, a newer function, or a text the evaluator's parser does
not read, holds its own formula, the first cell's with its references
moved. A fill that holds none of them is one shared formula as before, the
shared formulas left in a sheet numbered from 0 in their order.

- **Oracle 7 gains a row.** `scripts/build/sheets.txt`, built with the
  prelude and `english.vla`, is `scripts/build/sheets_golden.xlsx` byte for
  byte: two fills that read the sheet `data`, each cell its own formula,
  beside a fill that reads only its own sheet and stays shared, blessed as
  the build goldens are, by the owner opening it in Excel. The two goldens
  before it are the same bytes, neither holding a fill Excel cannot share;
  `rebuild` says yes to all three, and the runner's fakes answer the new row
  as the first, by its golden.
- **Oracles 8 to 12 are unchanged.** A reader prints each cell of a fill as
  its formula, whether the file shares it or not, so no relation, change,
  finding, view or recalculation row moves.

## Amendment of 2026-10-12: oracle 11's values, the record less its formula rows (`KERNEL.37`)

An engine draws a running grid from the view record every frame, and the
record spells every formula's text at every view, each shared formula's
cell its master's text moved to it: an 80 by 50 window of one short fill is
viewed in about 10 ms where the frame computing it takes 0.2. A host draws
values; a formula's text is the bar's, one cell at a time. So the language
prints a second projection of the same window, the values: the view record
with its `formula` rows left out.

- **The values record.** Every row of the view record of the same window
  over the same values, in the record's order and spelling, but the
  `(formula ...)` rows: the `sheet`, `window`, `extent`, `gridlines`,
  `column`, `row`, `format` and `look` rows, then each cell's `cell` row, or
  its formula's `value` row once it has one, then the cell's `style` and
  `sentence` rows. A formula with no value prints no row of its own, its
  `style` and `sentence` rows kept; a shared formula's cell whose master the
  sheet no longer holds has no text, and prints nothing in either record. So
  for any window the values record is the view record with its lines that
  open `(formula ` removed, byte for byte, which is the oracle and the
  record's whole definition.
- **No golden moves and none is added.** No door prints the values yet: an
  engine asks for them by name (`values`, beside `grid` and `plane`), and a
  door's choice among projections waits for the projections seam
  (`KERNEL.12`). The six view goldens, each less its `formula` lines, are
  the values of their windows, held by the core's test through the door's
  own recalculation and by the language's over the drafts loaded from five
  of them, and a law holds the oracle over generated grids before a frame,
  after each and after each write between frames.
- **The extent where the values keep it.** Both records read a sheet's
  `extent` row, and the window of a sheet asked for without a range, from
  the extent their values keep, where they keep one: an engine's machine
  keeps every sheet's for its evaluator, and a recalculation those of the
  model it was made over. The rows are the ones a walk of the sheet gives,
  which the same law holds.

## Amendment of 2026-10-15: oracle 11's changes, the rows a frame changed (`KERNEL.42`)

A host drawing a running grid's values viewed its whole window at every
frame to learn whether anything had changed, and most frames of a game's
sheets change nothing. An engine's machine knows which cells a frame
changed, so it answers a window's changes: what to replace in the values a
host holds, and nothing when nothing changed.

- **The changes.** A `(changes "<sheet>" "<range>" <since> <at> <n>)` row,
  the sheet and the range as the values' own `window` row spells them,
  `at` the last complete frame and `since` the one before it, `n` the cells
  changed; then each changed cell's rows as the values of the same window
  print them, in their order: its `cell` row or its formula's `value` row,
  then its `style` and `sentence` rows; a cell that prints no row now,
  `(empty "<sheet>" "<addr>")`. A cell is changed when its rows are, as the
  values spell them: a formula's 0 turned to -0, its `value` row 0 both
  times, is not, where a twin's `cell` row, which spells -0, is.
- **Whole.** Where the machine cannot say which cells changed, the row ends
  `whole` in place of `n` and no row follows: before the first frame; at a
  frame that changed more cells than it keeps room for, or gave a twin a
  cell or took one; after a write that changed a formula or added a cell,
  until the next frame's end and at it; and while a value written since the
  last frame lies in the window. The host then views the window's values.
- **The oracle, free.** A window's values at frame `since`, each cell the
  changes name given their rows in place of its own, are its values now,
  byte for byte, and the changes name a cell exactly when its rows
  changed, so none exactly when the two are equal, or the changes answer
  whole: held by the language's eleventh law
  over generated grids, every sheet's and twin's window, right after a
  frame, after the writes before the next and while it yields, and by the
  count of the cells a view visits, a still window's changes visiting none.
  No door prints them, a door having no frames, and no golden moves.

## Amendment of 2026-10-17: oracle 11's number formats, a code and a number's text (`KERNEL.47`)

The record's formats were `general` or `text`, and it spells a number at
its shortest round trip, which a viewport never respells, so a cell
holding 1 drew `1` where a workbook's author wrote `0.00`. A format may now
hold a code of Excel's, and the record prints the text the code draws.

- **The code.** A `format` row's third field is `general`, `text` or a code
  in quotes, written as `Range.NumberFormat` takes it, spelled the same on
  every machine: `(format 2 none "0.00" nowrap)`. The language draws one to
  four sections, `0` and `#`, the point, the thousands, thousandths and
  percents, and literals; a code holding anything else is refused by name
  (`grid-format-code`), and so are `"General"` and `"@"`, which are spelled
  `general` and `text`.
- **The text.** A cell whose number draws under a code, or whose text draws
  under a code's fourth section, prints `(text "<sheet>" "<addr>" "<text>")`
  after its `cell` or `value` row and before its `style` row: the text
  Excel's `Range.Text` gives it in a column wide enough, under the code of
  the format it draws with, its look's where its value has one. A number
  is taken at its nearest fifteen significant digits, an exact tie toward
  zero, then rounded half away from zero to the code's decimals, and one
  section's minus is dropped where the number draws as zero, as Excel
  draws them. The grid, the values and a window's changes print the row
  alike; a load skips it, so that a save loads as before; and a record
  whose formats hold no code prints none, so that no golden of oracle 11
  moves.
- **The oracle.** Excel's own text: `scripts/formats.txt` holds codes and
  the values each draws, and `scripts/formats_golden.txt` is what
  `VlaWriteFormatsGolden` (`VLA_Tests.bas`) writes of them in Excel, each
  code as Excel reads it back, or Excel's refusal, and each value's
  `Range.Text`. The language's test (`vla-lang/tests/formats_golden.rs`)
  holds every case to that file whole, and
  `tools/check_formats_golden.ps1` holds the pair's shape and the
  constructs the cases reach. The language's third, ninth and eleventh laws
  hold over grids whose formats hold codes.
- **The writer.** A code that is a built-in Excel draws alike in every
  locale is written by its id, as Excel writes it, and any other is defined
  in the styles part's `<numFmts>` from 164; into a workbook of one's own,
  a code the workbook defines takes its id and the rest take ids past its
  highest. The readers print no format yet, as they print no look at all.

## Amendment of 2026-10-18: oracle 12's lookups, each answered as its scan (`KERNEL.8`, its first slice)

The language computes the lookups and the error tests a lookup's miss is
read by: `INDEX`, `MATCH`, `XMATCH`, `VLOOKUP`, `HLOOKUP`, `LOOKUP` and
`XLOOKUP`; `IFERROR`, `IFNA`, `ISERROR` and `ISNA`; and `SUMIF` and
`COUNTIF`, moved down from `frazaro-core` with their meanings and their
tests, since a vector's index keys by a criterion's equality. Each is a row
of `excel::SUBSET` with its evidence, the slice's fixture, so the subset is
thirty-two functions. Each rule is Excel's as its documentation states it;
where the documentation is silent, the fixture's row and the owner's save of
it decide.

**The index.** A lookup or a criterion asked of one range again and again
answers from the range's index (`vla_lang::calc::Indexes`), built at its
second probe in one evaluation and kept until a cell of its range changes;
an approximate match takes a stated bisection over the vector as it stands,
and needs none. The scan stays the meaning: it answers every first probe,
every pattern and every criterion by size, and a test switch answers every
probe both ways and compares, over the generated grids with writes between
frames, so that an index a change should have reached fails by name. The
index moves no answer, only the time a probe takes.

**Labelled, not read.** Excel reads `SUMIF`'s sum range from its top-left
cell in the range's shape, and `LOOKUP`'s results however far past their
end: cells the formula's references do not name, which a plan orders after
nothing. A sum range smaller than its range, and results read past their
end, are labelled as written (`(not-computed "B1")`), where reading them
could read a formula not computed yet. A larger sum range is read in the
range's shape, as Excel reads it. `INDEX`'s pick of many cells where one
value is wanted is labelled as a range is, until implicit intersection
(the item's second slice).

**The fixture.** `scripts/recalc/lookups.txt`, built by the door into
`lookups.xlsx`, holds 165 formulas over three sheets: a Table of vectors
ascending, descending, of texts in two cases, of every kind with an empty
cell, an error and duplicates, and unsorted, on which the bisection's
candidate rules answer differently; a Lookups sheet of one formula per
function, mode, search and rule, `INDEX`'s every form, every error a
function answers, and the idioms (`LOOKUP(9.99E+307,...)`,
`IFERROR(VLOOKUP(...),0)`, `IF(ISNA(MATCH(...)),...)`); and a Criteria
sheet of `SUMIF` and `COUNTIF` over the index's equality and the scan's
sizes and patterns, an error in a sum range at a row met and at a row not
met, an empty cell as a criterion, and the two questions the equality turns
on: a letter's case beyond ASCII (`=F1=F2` over `É` and `é`) and two
numbers equal to fifteen digits and not to the bit (`=0.1+0.2=0.3`, and
`MATCH` of the one in a cell holding the other). `lookups_calc.vla` is the
door's record of it: 161 rows `agree` with the values the build folded and
four labelled holding none, pinned `built`. The owner's Excel 365 save of
it, `lookups_saved.xlsx`, joins the table at `no-differ`, its agreements a
floor; where Excel's save answers otherwise, the rule changes, in the
lookups alone or in every comparison at once.

**The subset's fixture.** `VLOOKUP(10,A1:B2,2)` and the cell reading it
compute, so `subset.xlsx`, built again, agrees in 104 rows, and the owner's
save of it, `subset_saved.xlsx`, agrees in the same 104, the build's
prediction; `CONCATENATE` and the range where one value is wanted stay
named.

## Amendment of 2026-10-19: oracle 12 held to Excel's save of the lookups (`KERNEL.8`, its first slice)

The owner's Excel 365 save of the lookups' fixture,
`scripts/recalc/lookups_saved.xlsx`, joins the table at `no-differ`:
`lookups_saved_calc.vla` holds its 165 rows, 160 `agree` and five
labelled, its census beside the fixture's and its calc row `prove.ps1`'s
ninth. It answered otherwise than the build in twelve rows, and seven rules
changed to its answers:

- `MATCH`'s type -1 walks the vector from its first cell, keeping each cell
  of the value's kind not under it and stopping at the first under it,
  where the build bisected (`Lookups!A26`: 1 over an unsorted vector, where
  every bisection keeps a later cell). Type 1 and every other approximate
  match keep the bisection, which the save agreed with over the same
  unsorted vectors.
- `XMATCH`'s and `XLOOKUP`'s match mode 3, Excel's regular expressions, is
  taken and labelled `(not-computed "match mode 3")`, where the build
  answered `#VALUE!` (`A46`).
- A criterion's `<>` of a number holds of a text spelling the number
  (`"<>20"` counts `"20"`, `Criteria!H4` and `H20`), while `=` counts it
  equal (`H1` to `H3`): a text spelling a number meets `=` alone.
- An empty cell given as a criterion is the number 0, counting the zeros
  and not the blanks (`H16`).
- An error in `SUMIF`'s sum range answers only at a row the criterion meets
  (`H23`; `H24`, at a row met, answers it).
- Two texts compare without case beyond A to Z too, by Unicode's simple
  lowercase mapping: `="É"="é"` is TRUE (`H29`), and so in `COUNTIF`,
  `SUMIF` and the lookups (`H34` to `H36`); an accent is no case.
- Two numbers equal to fifteen significant digits are equal to the
  comparison operators and to the criteria, `=0.1+0.2=0.3` TRUE and
  `COUNTIF` of the one against the other 1 (`H30`, `H32`), while a lookup
  matches a number to the bit, as the save's `MATCH` and `VLOOKUP` of the
  one in the other answer `#N/A` (`H31`, `H33`).

The build was made again, and its rows agree with the values it folds: 160,
since `XMATCH`'s mode 3 is labelled now, holding none, so the agree floor of
`lookups_calc.vla` moved from 161 to 160 with that reason written. Five
rows are labelled in both files, `LOOKUP`'s results read past their end,
`INDEX`'s pick of many cells twice and `SUMIF`'s smaller sum range; Excel's
values for them (`"r8"`, 20, `#VALUE!`, 11) wait for the slices that compute
them. The identity of a name is untouched: the language's `fold`, which
decides that two names are one, stays ASCII's alone.

## Amendment of 2026-10-19: oracle 12's implicit intersection and a formula's kind (`KERNEL.8`, its second slice)

A legacy formula reads a range where one value is wanted at its own cell,
Excel's implicit intersection: an area one column wide at the formula's row,
one a row high at its column, any other at both, on any sheet; `#VALUE!`
where the area holds no such cell, and `#REF!` for a reference spanning
sheets, as Excel's save holds them. A dynamic-array formula's range where
one value is wanted is an array, labelled as written until the item's
arrays. `SINGLE`, Excel's `@` as the file spells it (`_xlfn.SINGLE`, without
which prefix Excel reads a function of no add-in, `#NAME?`), meets the range
at the cell in a formula of either kind and answers a reference to the cell
met, a span `#REF!`.

The kind comes from the file. The xlsx reader tells an array formula's
anchor (`t="array"`) dynamic where its `cm` names the dynamic-array
metadata (`XLDAPR`) and legacy where it does not, and the OpenDocument
reader tells a matrix formula, legacy, its format telling no dynamic one
from it; each tells it to the sink beside the formula row, and the printer
ignores it, so that oracle 8's records are unchanged. `frazaro calc` loads
an array formula of either kind as a dynamic one: a legacy array formula
over single values computes as Excel's array evaluation computes it.

**The fixture.** `scripts/recalc/intersect.txt`, built by the door into
`intersect.xlsx`, holds 31 formulas over a Data sheet's column, row and
block: 21 written legacy, each met inside its area and past it, through an
operator, a condition, a sign, `&`, a whole column, a whole row, a span of
sheets alone and through `SINGLE`, and `SINGLE`; and 10 written dynamic by
the functions they call, their arrays labelled and `SINGLE` meeting them all
the same. `intersect_calc.vla` is the door's record of it: 28 rows `agree`
with the values the build folded and three labelled holding none, pinned
`built`. Excel 365's first save of it, of a build older than the writer's
prefix, read `SINGLE` as a function of no add-in (`_xludf.SINGLE`, `#NAME?`)
in its eight cells and the span as `#REF!` where the door had answered
`#VALUE!`, its other eighteen rows agreeing. Built again, its second save,
`intersect_saved.xlsx`, joins the table at `no-differ`: 31 rows, 28 agreeing
and the three arrays unchecked beside the values Excel spilled. Excel writes
`@` bare where a legacy formula's top holds it (`C1`, `C10`, `B6`), the
value the same, and keeps `_xlfn.SINGLE` under `ROW` and in the dynamic
formulas.

**The subset's fixture.** `IF(A1>5,A1:A2,0)`, met at row 27 outside
`A1:A2`, is `#VALUE!`, as Excel's save holds it, so `subset.xlsx`, built
again, and `subset_saved.xlsx` agree in 105 rows each.

**An engine's load and its twins.** A defined name whose text the parse
does not read, read by a formula or by a name it reads, is refused at an
engine's load with the constructs (`calc-construct-not-read`); and a
`.last` twin holding a reason beside its cells answers it to a range over
the twin as its sheet answers a range over itself, the twin offering no
array to a walk while the reason stands.

## Amendment of 2026-10-19: oracle 12's text functions and oracle 11's dates (`KERNEL.8`, its third slice)

The language computes twenty-five text functions, `CONCATENATE`, `CONCAT`,
`TEXTJOIN`, `LEFT`, `RIGHT`, `MID`, `LEN`, `FIND`, `SEARCH`, `SUBSTITUTE`,
`REPLACE`, `UPPER`, `LOWER`, `PROPER`, `TRIM`, `REPT`, `EXACT`, `VALUE`,
`T`, `N`, `UNICODE`, `UNICHAR`, `CHAR`, `CODE` and `TEXT`, each as Excel's
documentation states it and as Excel 365's save of the fixture answers. A
text is counted by its characters, as Excel counts it, an emoji one; a
count, a start or an instance is read down to the whole number at or below
it, so that `LEFT(text,-0.5)` is `#VALUE!`. Excel's limit on a text, 32,767,
is in UTF-16 units, an emoji two: a text `REPT`, `SUBSTITUTE`, `REPLACE`,
`CONCAT`, `TEXTJOIN` or `TEXT` would make past it is `#VALUE!`, and one `&`
or `CONCATENATE` makes is cut to it, labelled where the cut would halve a
surrogate pair, a text of the language holding no half. `UPPER` and
`LOWER` map a letter by Unicode's simple mapping, one character for one,
`LOWER("İ")` an `i` and `UPPER("ß")` a `ß`. `CHAR` and `CODE` compute over
ASCII and label a code page's 128 to 255; `VALUE` labels a text holding a
digit that no operator reads, which a host reads by its locale; `TEXT`
draws by a number format's code and labels a code this version does not
draw. `FIXED` and `DOLLAR`, a locale's separators and currency, are not
computed.

**The order of texts.** Two texts compare as Excel's save ranks them: by
their characters' places (the space, the punctuation and the currency, the
other signs, the digits, then the letters, each with its accented forms,
then the save's five of other scripts), then by their accents (none, acute,
grave, circumflex, diaeresis, ring), case aside, and last by their
apostrophes, hyphens and em dashes, passed by until then, a text without one
first and of two with one at different places the later first; `ß` is `ss`
and `æ` is `ae`. The operators, a lookup's search, an index's keys and a
criterion all take it. The table of places holds the characters the save
ranks and what its levels give: ASCII's printable characters, nine signs
beyond it, the em dash, the letters with an acute, a grave, a circumflex or
a diaeresis, `å`, `ç`, `ñ`, `æ`, `ß`, `α`, `ω`, `ж`, `😀` and `日`, each
letter in both its cases. A comparison by size that a character beyond the
table decides, its place unknown, is labelled `(not-computed "a character's
order")`; whether two texts are one is answered always, by the fold beyond
the table.

**Oracle 11's dates.** A number format's code may hold a date's and a
time's parts: the year, the month by number or English name, the day or
the weekday's English name, the hour, the minute, the second and its
decimals, an elapsed time and a twelve-hour clock, drawn over Excel's 1900
calendar, its 29 February 1900 among its days; a negative number and one
past 31 December 9999 draw no date. `scripts/formats.txt` holds nine cases
of them beside its first date's, which was refused and draws now, and
`scripts/formats_golden.txt` the text Excel draws for each, written ahead
as the prediction and written again by the reference's
`VlaWriteFormatsGolden` unchanged.

**The fixture.** `scripts/recalc/texts.txt`, built by the door into
`texts.xlsx`, holds 357 formulas: a Functions sheet of 192, one a function
and a rule, `TEXT`'s dates among them, and the comparisons the order of
texts answers; and an Order sheet of 163 characters and texts, each ranked
among them by `SUMPRODUCT`, which this version does not compute, so that
Excel's save holds its own order of texts for the language to be held to.
`texts_calc.vla` is the door's record of it: 190 rows `agree` with the
values the build folded, an empty text among them, and 167 labelled, pinned
`built`. The owner's Excel 365 save of it, `texts_saved.xlsx`, joins the
table at `no-differ`, its 190 computed rows agreeing with Excel's and its
Order sheet's 163 ranks the order the language's own tests hold rank for
rank. The save differed in 17 rows until the language counted characters,
cut `&` and `CONCATENATE` at the limit, read a count down, lowered `İ` and
ordered texts as Excel does.

**A formula's empty text.** The xlsx reader reads `t="str"` and an empty
`<v>`, as a host saves a formula's `""`, as the empty text, where it read
nothing; any other kind's empty `<v>` still holds nothing.

**The subset's fixture.** `CONCATENATE("a","b")` computes `"ab"`, as
Excel's save holds it, so that `subset.xlsx`, built again, and
`subset_saved.xlsx` agree in 106 rows each.

## Amendment of 2026-10-20: oracle 12's date functions (`KERNEL.8`, its fourth slice)

The language computes seventeen date functions, `DATE`, `YEAR`, `MONTH`,
`DAY`, `WEEKDAY`, `EOMONTH`, `EDATE`, `DAYS`, `NETWORKDAYS`, `WORKDAY`,
`TIME`, `HOUR`, `MINUTE`, `SECOND`, `DATEDIF`, `YEARFRAC` and `WEEKNUM`,
each as Excel's documentation states it and, where it is silent, as Excel
365's own save answers. A date is a serial of Excel's 1900 calendar: 1 is 1
January 1900, 60 the 29 February 1900 that never was, which Excel keeps, 0
the day before the first, and 2,958,465 31 December 9999; a serial below 0
or past the last day is `#NUM!`, as is a date `DATE`, `EOMONTH` or `EDATE`
would make outside them, or a month they reach before 1900 or after 9999.
February 1900 has 28 days to `EOMONTH`, `EDATE` and `YEARFRAC`, and 1900 is
no leap year to `YEARFRAC`. A date's parts, its weekday among them, and a
time's are read from the serial rounded to the second, as `numfmt` draws it,
so that a time a hair before midnight is the next day's. A whole number an
argument asks for is read as Excel's save reads it: `DATE`'s and `TIME`'s
parts, `WORKDAY`'s days, a type and a basis by their floor, `EOMONTH`'s and
`EDATE`'s months truncated toward zero. `NETWORKDAYS` and `WORKDAY` pass by
Saturdays, Sundays and their holidays, each holiday counted once.
`DATEDIF`'s `"YD"` walks the months past the years from the start's own
month in its own year and adds the days past the months, as Excel's saves
reckon it. Two edges are labelled, where two of Excel's saves of one formula
answered differently: a year outside 0 to 9999 that `DATE`'s months carry
back into it, `(not-computed "a year outside the calendar")`, and
`WEEKNUM`'s types past 21, which its documentation does not name,
`(not-computed "WEEKNUM's undocumented type")`.

**A locale's number.** An argument of a date function, an operand of `+`,
`-`, `*`, `/`, `^`, `%` and the unary minus, and `VALUE`'s, read as a
number: a text spelling one by the language's rule its number, a text
holding a digit that rule does not read, `"1,000"` or `"1/1/2026"`, labelled
`(not-computed "a locale's number")`, since a host reads it by its locale,
and any other text `#VALUE!`. The operators answered `#VALUE!` for such a
text before. `DATEVALUE`, `TIMEVALUE`, `TODAY` and `NOW` are not computed,
named.

**The 1904 system.** The xlsx reader reads `workbookPr`'s `date1904`, a
Mac's workbook counting its dates from 1904, and a door computing it labels
every function whose answer turns on the calendar, `(not-computed "the 1904
date system")`, and `TEXT` of a date's code, while `DAYS`, `TIME`, `HOUR`,
`MINUTE` and `SECOND` compute; a workbook without the attribute counts from
1900.

**The fixture.** `scripts/recalc/dates.txt`, built by the door into
`dates.xlsx`, holds 1,377 formulas: a Functions sheet of 364, one a function
and a rule, the edges Excel's documentation leaves unsaid among them (a
fraction where a whole number is asked, a time a hair before midnight, the
1900 calendar's first days, `DATEDIF`'s `"MD"`, `YEARFRAC`'s bases), and
arithmetic over the texts a locale reads; and a Calendar sheet of every year
from 1900 to 2101, its first day's serial, February's length, the first
day's weekday and ISO week, the day before's date and the last day's ISO
week, from which with the months' fixed lengths every day's date and weekday
follow, as a test of the core holds every day of them to Excel's save.
Excel 365's first save of the first 297 differed in 25 rows, each folded to
its answer; the 51 after them are the edges the fold chose, for its second.
The second differed in 13: two of the 297 answered otherwise than in the
first, whose edges are labelled, and the rest folded; the 11 after the 348
are `DATEDIF`'s `"YD"` and the two edges again, for its third. The third
differed in one, `"YD"` from 22 June 1988 to 11 May 2012, 323, whose rule
it corrected; the 5 after the 359 are where that rule parts from the
anniversary's, and its fourth agreed with each. `dates_calc.vla` is the
door's record of it: 1,329 rows `agree` with the values the build folded
and 48 labelled, pinned `built`; the owner's fourth save of it,
`dates_saved.xlsx`, joins the table at `no-differ` as
`dates_saved_calc.vla`, its 1,329 computed agreeing with Excel's.

## Amendment of 2026-10-20: oracle 12's aggregates by criteria (`KERNEL.8`, its fifth slice)

The language computes thirty-one functions more, each as Excel's
documentation states it and, where it is silent, as Excel 365's own save
answers: `SUMIFS`, `COUNTIFS`, `AVERAGEIF`, `AVERAGEIFS`, `MAXIFS` and
`MINIFS`; `SUBTOTAL`; the database functions `DSUM`, `DAVERAGE`, `DCOUNT`,
`DCOUNTA`, `DGET`, `DMAX`, `DMIN`, `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DVAR`
and `DVARP`; and the aggregates `SUBTOTAL` names, `AVERAGE`, `COUNT`,
`COUNTA`, `PRODUCT`, `STDEV`, `STDEVP`, `VAR` and `VARP`, with `STDEV.S`,
`STDEV.P`, `VAR.S` and `VAR.P`. A criterion reads as `COUNTIF`'s (the
amendment of 2026-10-18), and the ranges of `SUMIFS` and its family are of
one shape, `#VALUE!` otherwise. A criterion's text with no `*` or `?` is
compared as written, its tildes too: Excel's save met no `~tilde` with
`"~~tilde"`, where its documentation reads `~~` as one `~`. A lookup's
reads every `~` as that documentation does: its second save found
`~tilde` with `MATCH` of `"~~tilde"` and nothing with `"~tilde"`.
A database's criteria are rows of tests under its columns' names, found
without case: a record meets a row whose every test it meets, and the
criteria where it meets any row, a blank row meeting every record; a text
with no operator is a record's text beginning with it, as Excel's filters
read one; a criteria range of one row, its names alone, is `#VALUE!`. A
database's rows end with its sheet's last cell, so that a whole column's
records are the rows its sheet holds anything in, and `DGET` of an empty
cell is `#VALUE!`. A sum and a mean add in the order a range is walked,
from -0.0, as `SUM`'s do, and a variance is taken in two passes, the mean
first.

**A hidden row.** The xlsx reader reads a row's `hidden`, and the
OpenDocument reader a row's `table:visibility` of `collapse` or `filter`,
as one flag. `SUBTOTAL`'s 101 to 111 pass every hidden row by. Its 1 to 11
count a row hidden by hand and pass by a row a filter hides, which an xlsx
file tells apart only by its filter's range, which the reader does not
read: where a hidden row holds a cell of a reference they are labelled
`(not-computed "a row a filter may hide")`, and where none does they
compute. Every `SUBTOTAL` passes by a cell whose formula calls `SUBTOTAL`.

**Labelled.** A database's test under a name no column of it holds: a
formula there, which Excel computes record by record, `(not-computed "a
computed criterion")`, and a value there `(not-computed "a criterion of no
field")`; and an `AVERAGEIF` whose average range is smaller than its range,
the range named, as `SUMIF`'s is.

**The tolerance, amended.** Two numbers agree when their fifteen significant
digits, as each spells them, are at most one unit of the fifteenth apart,
the unit the larger spelling's; until this amendment they had to round to
the same fifteen. Two computations of one quantity a few units in the last
place apart then agree whichever side of a rounding boundary each falls on:
Excel's save gave `VARP` of the amounts 9174.2080555555549 where the
language's two passes give 9174.208055555557, 0.21 of a unit apart and
spelled ...555 and ...556, and `VAR(0.1,0.2,0.3)` 0.009999999999999988 where
they give 0.009999999999999998, spelled 0.00999999999999999 and
0.0100000000000000, a tenth of the larger's unit apart. Past the fifteen
digits Excel documents, its variance family follows no one formulation its
save shows. Every earlier row of the table agrees under both readings.

**The fixture.** `scripts/recalc/criteria.txt`, built by the door into
`criteria.xlsx`, holds 228 formulas: a Functions sheet of 219, one a
function and a rule, the edges Excel's documentation leaves unsaid among
them, over a Data sheet of twelve records, its criteria ranges and a
`SUBTOTAL` among the cells it sums, and a Far sheet whose cells reach below
its database's. `criteria_calc.vla` is the door's record of it: 225 rows
`agree` with the values the build wrote and 3 labelled, pinned `built`.
The owner's save hides the Data sheet's row 6 before Excel computes it, so
that `SUBTOTAL`'s 101 to 111 pass a row by and its 1 to 11 are labelled
over it. Excel's first save of it differed in seven rows, four of them the
rules above that it settled, three the variance's last digits; its second,
of the rules' reach, in two, `MATCH`'s tilde, which keeps the documented
reading. The owner's second save, `criteria_saved.xlsx`, joins the table
at `no-differ` as `criteria_saved_calc.vla`, its 213 computed agreeing
with Excel's, 205 to the bit and the variance family's 8 within one unit
of the fifteenth digit, and the 15 labelled.

## Amendment of 2026-10-20: oracle 12's arrays within a formula (`KERNEL.8`, its sixth slice)

**An array** is rows by columns of values that a formula computes and no
cell holds: an array constant, `{1,2;3,4}`, `,` between the values of a row
and `;` between rows, each a number, a text, a truth value or an error; a
range read whole, every place of it, an empty cell an empty value; and a
function's answer. An operator, and a function of one value given an array,
compute at each of its values, Excel's lift: the answer has the most rows
and the most columns of its operands, an operand of one row standing at
every row and one of one column at every column, and `#N/A` at a place one
of them does not reach. `SUM`, the aggregates, the lookups' vectors and
every function reading a range read an array as a range; `COUNTIF`'s and
the database functions' ranges are references, an array there `#VALUE!`.

**A formula's kind and its parameters' classes.** A dynamic-array formula
reads a range where one value is wanted whole, as an array; a legacy one
meets it at its cell, implicit intersection (the amendment of 2026-10-19),
but inside a parameter Excel reads as an array, `SUMPRODUCT`'s, `MMULT`'s,
`TRANSPOSE`'s, `ROWS`' and `COLUMNS`', `INDEX`'s reference, a lookup's
vector and table, `XLOOKUP`'s arrays and every array function's array, the
argument's expression is read as arrays in a formula of either kind. A
parameter of one value lifts its function over an array given, and over a
range where the formula reads arrays: `LEN(B1:B6)` is six lengths there, and
`COUNTIF(A1:A9,{1,3})` two counts in any formula. A parameter of one value
forced, `IFERROR`'s and `IFNA`'s, and every one of `VLOOKUP`'s and
`HLOOKUP`'s but the table, is one value in a legacy formula: its expression
is computed as outside every array parameter, a range met at the cell, and
an array given is its first value, as Excel's own saves compute
`IFERROR({1,#N/A,3},0)` as 1, `VLOOKUP(3,A1:C6,{1,3},FALSE)` as its first
column and `VLOOKUP({3,4},A1:C6,3,FALSE)` as the row of 3, where
`MATCH({4,9},A1:A6,0)` lifts; a dynamic formula lifts the function over it.
`IF`'s condition and `CHOOSE`'s index keep their own class in a legacy
formula: an array lifts the function, and a range is met at the cell even
inside an array parameter, as `SUMPRODUCT(IF(A1:A9>2,1,0))` asks for
Ctrl+Shift+Enter in Excel. `ROW` and `COLUMN` of a range read as arrays are
its rows' and columns' numbers. A legacy array formula, entered with
Ctrl+Shift+Enter, reads as arrays as a dynamic one does.

**A cell's answer.** An array of one value is that value. An answer of many
is, in a legacy formula and a legacy array formula, its first value, as
Excel's `@` takes the top-left value of an array; in a dynamic formula a
spill, labelled `(not-computed "a spill")` at its cell until spills come, as
a dynamic formula's range answered is labelled by its text (the amendment of
2026-10-19). An array with nothing in it is `#CALC!`, the eighth error
value, which no formula writes as a literal. The file holds it only as a
rich value, `#VALUE!` beside a `vm` naming an `_error` of `errorType` 13
([MS-XLSX] 2.3.6.1.3), `#SPILL!` its 8, and the reader reads the error the
rich value names; the build writes a `#CALC!` answer with no cached value,
since Excel repairs a bare one. An array of more than 1,048,576 values, the
grid's own limit, is labelled `(not-computed "an array past the grid's
limit")`; Excel's own save answers `SEQUENCE(2000000)` `#VALUE!`, which its
documentation does not state, and the label stands at the owner's decision
of 2026-10-21, since that answer is of a sequence past the sheet's rows, and
an array past the limit within them may compute in Excel. An array a
function wanting one value meets where the formula reads arrays is
`(not-computed "an array where one value is wanted")`.

**A correction to the amendment of 2026-10-19.** `TEXTJOIN` and `CONCAT`
past the text limit are `#CALC!`, not the `#VALUE!` their documentation and
that amendment state: Excel's own save of the text fixture holds its `A142`,
`LEN(TEXTJOIN(",",FALSE,data!B:B))`, as a rich `#CALC!` whose fallback
`#VALUE!` the reader took before it read rich values, and its second save of
the arrays' fixture holds `LEN(CONCAT(REPT("x",20000),REPT("y",20000)))`
(`A214`) the same. `REPT`, `SUBSTITUTE`, `REPLACE` and `TEXT` past it stay
`#VALUE!`, and `&` and `CONCATENATE` cut their text to it.

**The functions.** `SEQUENCE`, `FILTER`, `SORT`, `SORTBY`, `UNIQUE`,
`TRANSPOSE`, `SUMPRODUCT`, `MMULT`, `ROWS` and `COLUMNS`, and `CHOOSECOLS`,
`CHOOSEROWS`, `TAKE`, `DROP`, `HSTACK`, `VSTACK`, `TOCOL`, `TOROW`,
`WRAPROWS`, `WRAPCOLS` and `EXPAND`, each as Excel documents it: `FILTER`
keeping no row is its third argument or `#CALC!`; `SORT` and `SORTBY` order
numbers, then texts in Excel's order of texts, then FALSE and TRUE, then the
errors, an empty value last either way, rows of one order keeping theirs;
`UNIQUE` tells two texts one without case; `SUMPRODUCT` counts a value that
is no number as 0 and adds place by place in rows from 0, `MMULT` along each
row from its first column (`Alonzo/docs/ALGEBRA.md` section 7); the shapers
pad with `#N/A`. `IF`, `CHOOSE`, `IFERROR` and `IFNA` lifted take at each
place the value of the operand they choose there, `#N/A` where that one
falls short, an operand not chosen free to: Excel's own save computes
`IF({FALSE,FALSE,FALSE},{1,2},5)` as three 5s. `COUNTA` counts an array's
empty value, where it passes a range's empty cell by, as Excel's save
counts `COUNTA(TRANSPOSE(B1:B6))` over an empty `B6`.

**`:` between expressions.** `A1:INDEX(A:A,5)`, `INDEX(A1:A9,2):A9` and
`IF(c,A1,B1):C5` are the rectangle spanning the two references their ends
answer, on their one sheet; an end that answers no reference is `#VALUE!`.
The plan's edges for such a range are its reach, the rectangle spanning
every reference either end may answer (a reference's own, `INDEX`'s its
reference's, `IF`'s and `CHOOSE`'s their branches'); a range whose end is a
defined name, which no plan bounds, is labelled `(not-computed "a range
between computed ends")`.

**The goldens it moves.** The reflect fixture's legacy array formula,
`=B1:B2*2` (`fixture.xlsx`'s `E3`), and the OpenDocument fixture's matrix
formula, the same `E3`, compute their first value, 2400, and agree; the
reflect fixture's dynamic `=SEQUENCE(2)` is labelled a spill, and the
OpenDocument fixture's, a plain formula there, computes its first value
and agrees. The intersection fixture's dynamic `=CHOOSE(1,Data!B1:F1)+0` is
labelled a spill where its range was. The text fixture's 163 `SUMPRODUCT`
ranks of its Order sheet, labelled `SUMPRODUCT` before, compute and compare
texts the save did not rank, labelled `a character's order`.

**The fixture.** `scripts/recalc/arrays.txt`, built by the door into
`arrays.xlsx`, holds 210 formulas: a Functions sheet of 205 from row 10, one
a rule, array constants and the lift in legacy formulas, `SUMPRODUCT`,
`ROWS` and `COLUMNS`, the array functions, a range read whole in a dynamic
formula, the lookups over arrays and `:` between expressions, the edges
Excel's documentation leaves unsaid among them, and two spills with room
beside them, over a Data sheet; the build writes a formula calling an array
function as a dynamic one, as it writes every such formula.
`arrays_calc.vla` is the door's record of it: 198 rows `agree` with the
values the build wrote, 9 `#CALC!` answers it holds no value for, and 3
labelled, the two spills and the grid's limit. Excel's first save of it, on
2026-10-21, agreed at every cell the door computes once the classes, the
lifts and the reading above were folded to it; its second, the same day,
with three legacy array formulas typed in and 15 rows of the folds' reach
(`A200` to `A214`), agreed too once the value `VLOOKUP` seeks was forced and
`CONCAT` past the limit was `#CALC!`. That save, `arrays_saved.xlsx`, joins
the table at `no-differ` (`arrays_saved_calc.vla`): 213 formulas, the 210
the door computes agreeing with Excel's, the legacy array formulas among
them, and 3 labelled, the two spills and the grid's limit.

## Amendment of 2026-10-21: oracle 11's appearance, a format's font,
alignment and border (`KERNEL.50`)

A format was a fill, a number format and a wrap, so a record could not say a
cell's borders, its text's weight, slant, size or color, or where its text
sits in its cell, and a viewport that paints the record and nothing of its
own could not draw them. A format now says them, each property said or not.

- **The groups.** A `format` row's wrap may be followed by what the format
  says of a font, an alignment and a border, each a group given at most
  once, printed in this order and read in any.
  `(font bold italic 22 "FFFFFF")`: a weight, `bold` or `not-bold`; a slant,
  `italic` or `not-italic`; a size in points from 1 to 409.55 by twentieths,
  as Office keeps one; a color of six hex digits. `(align center middle)`: a
  horizontal alignment, `general`, `left`, `center` or `right`, and a
  vertical, `top`, `middle` or `bottom`.
  `(border (left thin) (top medium "6B4FC8"))`: each of a cell's four edges
  said whole, its line one of Excel's fourteen, `none` among them, and its
  color, Excel's automatic where none is said. A group holding what a format
  does not take is refused by name with what the group takes
  (`grid-format-property`); a group given twice, or a head that is none of
  the three, is out of the row's shape. A format that says none of them
  prints as it did, byte for byte, so that no golden of oracle 11 moves.
- **A look over a cell's own format.** A format says what its row spells. A
  look draws a cell with its format's fill, number format and wrap, which
  every format row spells, as before, and with what its format says of a
  font, an alignment and a border, the cell's own format giving the rest
  (`Style::over`). So every look of a record whose formats say no group
  draws as it did, and a property of a cell's place, a box's edge, stands
  under a look of its value. A said default, `not-bold`, `not-italic`,
  `general`, `bottom` or an edge's `none`, takes the cell's own back.
- **A style row over a range.** A `style` row may name a range, every cell
  of it written by an earlier row, as `cell` and `formula` rows may; the
  record prints one `style` row a cell, as before. A `style` or `sentence`
  row naming a cell no earlier row wrote is refused naming that cell
  (`grid-cell-unwritten`), where it was refused as out of its shape. Since
  `KERNEL.46` a `style` row's cell no earlier row wrote keeps the format and
  nothing else, as Excel's save writes a cell its `ClearContents` emptied,
  and a `sentence` row's alone is refused.
- **The oracle.** The language's third, ninth and eleventh laws hold over
  grids whose formats say a font, an alignment and borders
  (`vla-lang/tests/laws.rs`), and `vla-lang/tests/appearance.rs` holds each
  group, each refusal and the range row. The painter's fixture,
  `vla-lang/testdata/appearance/`, is a record whose looks fall over cells
  that say their own font, alignment and borders, `appearance.vla`, beside
  the same window with every look applied by `Style::over` and its looks
  dropped, `appearance_drawn.vla`, which a painter draws alike.
- **The writer.** `frazaro-core`'s styles part writes each font and border
  its formats draw with once, after the workbook's first, Calibri 11 and an
  empty border, in the order the style table first uses it. A font is the
  workbook's first with what its format says in its place, so that a font
  saying only `bold` keeps the first's family and size; an edge with no
  color is Excel's automatic, `indexed="64"`. A format's alignment is
  written where it says a horizontal other than `general` or a vertical
  other than `bottom`, `middle` as Excel's `center`, beside its wrap, each
  part with the `apply` flag Excel writes beside it. A build into a host's
  workbook (`--into`) builds its fonts over the host's first font and adds
  its fonts and borders at the ends of the host's lists. A table whose
  formats say no font, alignment or border writes the part it wrote before,
  byte for byte, so that no golden of the writer moves.
- **Excel's reading.** `scripts/appearance.txt` holds 46 cases, each a
  format as the record spells it, two of them refused by the language.
  `VlaWriteAppearanceGolden` (`src/VLA_Tests.bas`) has Excel set each case
  on a cell through its object model and read it back, saves that workbook
  as `scripts/appearance_saved.xlsx`, and reads back each cell of
  `scripts/appearance_written.xlsx`, the cases as the core's writer writes
  them, a case every other row so that no two cells share an edge; it writes
  `scripts/appearance_golden.txt`, each reading in the record's spelling
  with Excel's defaults left out. The language's
  `tests/appearance_golden.rs` holds each case's print and both readings to
  the case; the core's tests hold the written workbook byte for byte, and
  each case's font, fill, border and alignment in Excel's own save of the
  cases, `scripts/appearance_saved.xlsx`, property by property to the
  writer's; and `tools/check_appearance_golden.ps1` holds the golden's shape
  and the properties its cases reach. Excel's reading, 2026-10-22: every
  case as the record spells it. Its object model takes a size from 1 to
  409.55 points by twentieths, the language's own bounds and its file's,
  past the 409 its font box allows, and keeps a size that is no half whole.

## Amendment of 2026-10-21: oracle 12's formulas read by a formula (`KERNEL.53`)

**The functions.** `ISFORMULA(reference)` is TRUE where the cell holds a
formula and FALSE where it holds a value or nothing; `FORMULATEXT(reference)`
is the formula's text as Excel's formula bar shows it, `#N/A` for a cell
holding none and for a text longer than Excel's 8,192 characters, its `=`
aside. Each reads a reference and never a value: a value or an array given
is `#VALUE!`, and so is a reference over a span of sheets, as Excel 365's
save answers both functions there; an error the error; and a reference of
many cells its first cell's answer where one value is wanted, as
Microsoft's page on `FORMULATEXT` has it, and each of its cells' where the
expression is read as arrays, as `ROW`'s is, so that
`SUMPRODUCT(--ISFORMULA(A1:A9))` counts a range's formulas.

**The text.** The text is the one the view record prints for the cell, an
`=` before it: the formula as its file writes it, the file's prefixes
dropped, a fill's cell its master's text moved to it, a legacy array formula
in the braces the bar shows. Where the bar may spell a formula otherwise the
text is labelled, never guessed: `(not-computed "a formula Excel shows with
@")` for `SINGLE`, and for a legacy formula holding, where one value is
wanted, a reference of more than one cell or a call that may answer one,
which Microsoft's page on the `@` says Excel 365 marks; `(not-computed "a
formula Excel shows with #")` for `ANCHORARRAY`; and a construct the
language does not read by its own name, a table's reference and another
workbook's among them.

**Labelled.** A cell reading its own formula, `(not-computed cycle)`, as a
reference to its own cell is everywhere (`=ROW(A1)` in `A1`), where Excel
computes it: the owner's decision of 2026-10-21, a reference read for its
place or its formula being an edge of the plan.

**The fixture.** `scripts/recalc/formulas.txt`, built by the door into
`formulas.xlsx`, holds 93 formulas: a Data sheet of the formulas read, every
kind the text spells among them and the legacy formulas the bar may mark
with an `@` beside those it does not, a fill, and a sum the owner enters
again as a legacy array formula; an Other sheet of one; and a Functions
sheet of 63, one a rule. `formulas_calc.vla` is the door's record of it: 82
rows `agree` with the values the build wrote, and 11 labelled, the eight
texts Excel may mark with an `@`, the two cells reading their own formulas,
and a function the language does not hold. Excel 365's first save of it, on
2026-10-22, agreed at every cell the door computes, showed an `@` in every
text the rule marks and in none it does not, and answered a span of sheets
`#VALUE!`, which the door then computed alike. Its second, the same day,
with `Data!D1` entered again as a legacy array formula, showed its text in
the braces as built. That save, `formulas_saved.xlsx`, joins the table at
`no-differ` (`formulas_saved_calc.vla`): 93 formulas, the 82 the door
computes agreeing with Excel's, and 11 labelled.

## Amendment of 2026-10-22: oracle 8's looks, a workbook read as the record prints it (`KERNEL.57`)

The readers printed the relations and no look, so a reflected workbook
lost every width, height, fill and number format, every font, alignment
and border; and what `reflect` printed did not load, a formula's saved
value being a `cell` row before its formula, which the record's inverse
refuses as a cell written twice. Behind a flag, the reader now prints a
workbook as oracle 11 prints each of its sheets whole.

- **The flag.** `<impl> reflect <file> --looks`. Without it the relations
  are as before, byte for byte, and `diff` and `audit` read no look.
- **The order and the spelling.** The `sheet`, `name` and `table` rows as
  oracle 8 prints them; then sheet by sheet in tab order: the sheet's
  `(gridlines "<sheet>" on|off)`; the `column` rows of its extent that have
  settings, ascending; its `row` rows, ascending; format 0 and every format
  its printed cells and columns use, ascending; then cell by cell in row
  order the cell's `cell` or `formula` row, a formula's saved value as
  oracle 11's `(value "<sheet>" "<addr>" <value>)` after its formula, a
  date as its serial in the workbook's calendar, the cell's `style` row
  where its format is not 0, and its `refers` rows. Each row is spelled as
  oracle 11 spells it, by the language's one spelling of the record's rows
  (`vla_lang::rows::record_line`).
- **What a row says.** A format is the file's own cell format at its own
  index, its own font, fill, border, alignment and number format, whatever
  its `apply` flags and its cell style say. A property the workbook's
  default font, the Normal style's, has is unsaid, and so is Excel's
  automatic color. A color is resolved to six hex digits through the
  workbook's theme, its slots counted as Excel counts them, a tint as Excel
  applies one (ECMA's rule in Windows' HLS, each product truncated), and
  the palette, the workbook's own where it has one, the system's paper
  white. A number format is the file's code as written, a built-in id by
  Excel's English reading of it, a locale's id as the id Excel reads it as,
  and a code the language does not draw is printed all the same, for a load
  to refuse by name (`grid-format-code`). A column's width is read as
  Excel reads it, to whole pixels at the record's 7 a character, then to
  characters in hundredths, Excel's default of 64 pixels `none`; a row's
  height is the one a person set (`customHeight`). What the record cannot
  hold is left out of its row and counted, and the door says so on stderr:
  a cell that keeps a format and no value, a look the record has no word
  for, a merged range, a conditional format, a row's own format.
- **The oracle.** Oracle 8 gains a row kind: each fixture's
  `reflect --looks` is its `<name>_looks.vla` beside its relations, eight of
  them, the two OpenDocument twins' among them, held whole and at their
  floors by `tools/check_reflect_golden.ps1`, with an order of their own. Oracle 11's free oracle reaches the looks: a
  built model's sheet viewed whole, its values computed, is
  `reflect --looks`'s reading of the file the writer writes from it, its
  `gridlines`, `column`, `row`, `format`, `cell`, `formula`, `value` and
  `style` rows row for row. A round trip holds the writer to it too: a
  record holding every look the writer writes, written, read and loaded,
  is each sheet's record again, byte for byte, the writer now writing a
  row's height and hidden and a sheet's state, which it dropped. Excel 365's
  own save of the build golden reads as the build's record, its widths
  respelled by Excel read as the model's, and its save of `KERNEL.50`'s
  cases as Excel's object model read each, 44 of 44.
- **Excel's golden.** What neither Excel's writer nor the core's writes is
  read by Excel itself: two workbooks the core's tests write byte for byte,
  `scripts/reflect/looks.xlsx` and `looks_book.xlsx`, a case a row (each of
  a theme's slots untinted and at its tints, the default palette, a
  workbook's own palette and a workbook with no theme part, every built-in
  number format by its id, the `apply` flags off beside a cell style that
  says otherwise, each look the record has no word for, widths and
  heights, a row's format, a merge, conditional formats and a sheet's own
  defaults), each case's targets read by the reference through Excel's
  object model into `scripts/reflect/looks_golden.txt`
  (`VlaWriteLooksGolden`), and Excel's own saves of the two beside it. An
  implementation's reading of each workbook, and of each save, agrees with
  the golden target by target: a cell's look as drawn, a theme's slot and
  tint, a width by Excel's rule at the screen's own pixels a character and
  the record's at 7, a height within a pixel, the gridlines, and its counts
  of what the record cannot hold with what Excel's reading shows of it.
  `tools/check_looks_golden.ps1` holds the golden's shape and the looks its
  cases reach.
- **OpenDocument.** An `.ods` file's looks are the same rows (`PORT.8`'s
  8e rule), read from its styles: a cell's style its own, else its row's
  default cell style, else its column's, resolved up its chain to the
  `Default` style and the family's default style, a property said nearer
  winning; format 0 the `Default` style and the others numbered in the
  order the file declares its cell styles, `content.xml`'s automatic ones
  then `styles.xml`'s named ones, a style that draws as format 0 read as 0;
  a fill, a font's weight, slant, size and ink, the alignment, the wrap and
  each edge as Excel's line; a data style as a code in Excel's syntax, its
  conditions as the code's sections; a column's width from its length at
  96 dots to the inch by Excel's rule at the record's 7, and a row's height
  where the file does not mark it fitted; the gridlines each sheet's own
  from `settings.xml`, else on. What the record has no word for is counted
  as a package's is, a run of a style of its own among it. An
  implementation's reading of Excel's own `.ods` save of `looks.xlsx`
  (`scripts/reflect/looks_saved.ods`) agrees with Excel's golden case by
  case but for the save's own gaps, each named: an automatic edge and the
  palette's 64 written black, a padding of a character's width written as
  a space, `centerContinuous` and `distributed` written as `start`, no
  `settings.xml`, the looks it writes not at all, and a locale's tag, which
  the file says as a language and a country, not read back; its widths are
  the screen's own pixels at the screen's dots, Excel's rule giving each
  width Excel read. A document in LibreOffice Calc's dialect, written by
  hand, holds what Excel's writer does not write: a family's default style
  and a named chain, a column's and a row's default cell style,
  conditional formats beside the table, and each sheet's gridlines.
  LibreOffice's own save of `looks.xlsx` (`scripts/reflect/looks_calc.ods`)
  agrees with the golden but for its own gaps, each named. Those are: the
  palette's 64 and an automatic edge written black, a pattern written as
  one color, `centerContinuous` written as `center`, a rotated text's
  alignment written, a column of no width shown, a cell of format 0 under
  a formatted column or row written with no style, and the looks it does
  not write. Its widths are the package's times one digit of LibreOffice's
  own, each within a hundredth of a character, and its tints are within 3
  of Excel's in each channel. LibreOffice's extensions of a data style, a
  padding (`loext:blank-width-char`) and a digit's space
  (`loext:max-blank-integer-digits`), are read; an empty currency symbol is
  its country's own. The family's default wrap, which LibreOffice's own
  drawing does not follow, is passed over.
- **The C linkage and the page.** `frazaro_reflect_looks` answers with the
  rows `reflect --looks` prints, its record's id what the record could not
  hold, in words, empty where it held everything. The core's test holds its
  record to the looks goldens, a package's and its OpenDocument twin's, and
  the page's Reflect pane prints it as the fourth choice of its Show list.

## Amendment of 2026-10-30: oracle 11's format of groups alone (`KERNEL.58`, its first slice)

A format row spelled a fill, a number format and a wrap whatever it had to
say, so that a look could not color a text over whatever fill a cell has, and
a conditional format, which says only what it says, had no format to name. A
format may now say no more than its groups.

- **The row.** `(format 64 (fill "FFE699") (font "800020"))`: where a fill's
  place holds a list, the row is its groups alone, each given at most once,
  read in any order and printed `fill`, `number`, `wrap`, `font`, `align`,
  `border`. Three groups join the three: `(fill "<RRGGBB>")` or `(fill none)`;
  `(number general)`, `(number text)` or `(number "<code>")`; `(wrap wrap)` or
  `(wrap nowrap)`. A row spelling the three in their places takes none of those
  three groups. A format whose groups say all three prints as a format that
  spells them, and every format of today prints as it did, byte for byte, so
  that no golden of oracle 11 moves. A group holding what it does not take is
  refused by name with what it takes (`grid-format-property`), and a code this
  version does not draw by its own refusal (`grid-format-code`); a row saying
  nothing, and a group given twice, are out of the row's shape.
- **A look over a cell's own format.** A format draws with the cell's own for
  each of the three it leaves unsaid, as it does for a font, an alignment and a
  border (`Style::over`). A said `none`, `general` or `nowrap` is said, and
  takes the cell's own away. A `text` row draws under the look's code where the
  look says a number format and under the cell's own where it does not. As a
  cell's own format, what it leaves unsaid draws as the default, and the writer
  writes the default.
- **The oracle.** The language's third, ninth and eleventh laws hold over grids
  with looks of groups alone (`vla-lang/tests/laws.rs`), and
  `vla-lang/tests/appearance.rs` holds each group, each refusal and each row's
  print. A second painter's fixture, `vla-lang/testdata/appearance/partial.vla`
  and `partial_drawn.vla`, is a record whose looks are of groups alone beside
  the same window with every look applied by `Style::over`, its `text` rows the
  drawn record's. No reading of Excel's holds this slice: the spelling is the
  language's, and a differential format, Excel's twin of it, joins a later
  slice with its golden.

## Amendment of 2026-10-30: oracle 12's `ADDRESS` (`KERNEL.60`)

**The function.** `ADDRESS(row, column, [abs], [a1], [sheet])` is a cell's
address as a text: `abs` 1 `$B$3`, 2 `B$3`, 3 `$B3` and 4 `B3`, after a sheet's
name and a `!` where one is given. It reads no cell and looks for no sheet.
Each number reads down to a whole one. An argument left out, or handed on as
nothing by `CHOOSE`, takes its default, `abs` 1, `a1` TRUE and no sheet, and a
row or a column reads 0. A reference to an empty cell, and an empty place of an
array it is lifted over, reads as any value does: 0, FALSE or the empty text.
Every argument is read first, left to right, so that an error or a text spelling
no number answers there. Then `#VALUE!` for `abs` outside 1 to 4 and for a name
past 255 UTF-16 units; then `a1` FALSE, labelled; then `#VALUE!` for a row
outside 1 to 1,048,576 or a column outside 1 to 16,384. An array given lifts it
and a range is met at the formula's cell in a legacy formula, as any parameter
of one value.

**The sheet's name.** The empty text writes nothing, `!A1`. Any other name is
quoted, its apostrophes doubled, unless it could be a defined name: a letter, `_`
or `\` first, and only letters, digits, `_`, `.`, `?` and `\` after it; and,
without case, neither `TRUE`, `FALSE`, `R`, `C` nor `RC`, nor a cell's address
within the grid's limits, nor opening on `R` and a row's number or on `C` or `RC`
and a column's within those limits, whatever follows but a period (`R2D2` quoted,
`R1.x` and `R0X` bare). This is not `refers::quote_sheet`, which spells a
reference.

**Labelled.** `(not-computed "an address in R1C1")`, no notation of the house, for
any `a1` FALSE that reaches it, where Excel's relative form reaches rows no A1
address has (`ADDRESS(0,0,4,FALSE)` is `RC`); `(not-computed "an address into
another workbook")` for a name holding `[` or `]`; `(not-computed "a sheet's name
with a character beyond ASCII that is no letter")`, which Excel quotes by a table
no class states; `(not-computed "a sheet's name opening on a row's or a column's
number")` where a later period, a `?`, a `\` or a letter beyond ASCII follows that
number, which no save reaches; `(not-computed "an address past 258 characters")`,
past which Excel cuts its answer by no stated rule; and `(not-computed "a branch of
IF left out as an argument of ADDRESS")`, at `abs`, `a1` or the sheet, which Excel
hands on as nothing and the language's `IF` reads as 0.

**The fixture.** `scripts/recalc/address.txt`, built by the door into
`address.xlsx`, holds 538 formulas: a Data sheet of the values read; a Functions
sheet of 195, one a rule; a Lift sheet where a legacy formula's row meets a range
and where it does not, and a fill; and a Names sheet of 328 at the boundaries of
the name's rule. `address_calc.vla` is the door's record of it: 403 rows `agree`
with the values the build wrote, and 135 labelled. Excel 365's first save of 210
of them, on 2026-10-30, differed at sixteen rows, all of a sheet's name or an empty
place of a lift; its second, the same day, with the Names sheet, located each
boundary those rows showed. That save, `address_saved.xlsx`, joins the table at
`no-differ` (`address_saved_calc.vla`): 538 formulas, the 403 the door computes
agreeing with Excel's, and 135 labelled, Excel's answer to each standing in the
golden.

## Amendment of 2026-10-30: oracle 11's font, its underline, strike and family (`KERNEL.58`, its second slice)

`KERNEL.50` kept these three out of the record for want of a consumer. A font
now says them, words of its group, each at most once and printed after its
color.

- **The words.** `underline`, `double-underline`, `accounting-underline`,
  `double-accounting-underline` or `not-underline`, Excel's five; `strike` or
  `not-strike`; and `(family "Consolas" mono)`, a name of 1 to 31 characters in
  quotes, since a text alone in a font is its color, and after it the generic
  that draws where a reading machine lacks the name: `serif`, `sans`, `mono`,
  `script` or `decorative`, a file's `<family val>` and an OpenDocument file's
  `style:font-family-generic`. A record saying none of them prints as it did,
  byte for byte, so that no golden of oracle 11 moves. Each falls over a cell's
  own as the rest of a font does (`Style::over`); a said `not-underline` or
  `not-strike` takes the cell's own away. A word a font does not take is refused
  by name with what it takes (`grid-format-property`).
- **The writer.** `<strike/>` and `<u/>` where Excel writes them, an underline's
  `val` where it is not a single one, and `<name>` and `<family>` in place of the
  base's, whose `charset` and `scheme` go with them, since Excel would follow a
  `scheme` over the name. A font saying none of them is the font it was.
- **The readers.** A package's `strike`, `u`, `name` and `family`, an OpenDocument
  file's `style:text-underline-style` and `-type`, `style:text-line-through-style`,
  and a font face's name and generic, each said where it differs from the
  workbook's default font, as a size is; a name the record cannot hold, and a line
  other than solid in an OpenDocument file, stay counted, and these three leave the
  looks the record has no word for.
- **The oracle.** Excel's own: `scripts/appearance.txt` holds fourteen more cases,
  each applied by `VlaWriteAppearanceGolden` and read back, and the written
  workbook's cells beside them, a family by its name alone, Excel's object model
  saying no generic, which Excel's save of the same cells shows as `<family val>`.
  `scripts/reflect/looks_golden.txt` reads `looks.xlsx`'s and `looks_book.xlsx`'s
  families, underlines and strikes in the same words where it said them after its
  `!`. Both `.ods` saves of `looks.xlsx` agree but for one gap, each writer's, named:
  an accounting underline written as a single one. The language's third, ninth and
  eleventh laws hold over grids saying them.

## Amendment of 2026-10-30: oracle 12's information functions (`KERNEL.68`)

**What joins it.** `ISNUMBER`, `ISTEXT`, `ISNONTEXT`, `ISLOGICAL`, `ISBLANK`, `ISERR`,
`ISREF`, `ISEVEN`, `ISODD`, `ERROR.TYPE`, `TYPE` and `NA` in the language's library,
with `ROUND` and `IFS`, which the core's library computed alone.

**The fixture.** `scripts/recalc/info.txt`, built by the door into `info.xlsx`, holds
787 formulas: each of the twelve over each kind of cell, over a value given directly,
over a range met at its row and off it and read as arrays, and each at its own edges.
`info_calc.vla` is the door's record of it, 783 agreeing with what the build held; the
three of `#CALC!`, which the build writes no value for, and `ISREF(A25)` in `A25`, a cycle
as `ROW` of its own cell is, where Excel answers `TRUE`, unchecked. Excel 365's save,
`info_saved.xlsx`, joins the table at `no-differ` (`info_saved_calc.vla`), 786 agreeing.

**What it does not hold.** `ISREF` of a sign inside another's answer,
`ISREF(IF(TRUE,+A1))`, true here, which no save witnesses.

## Amendment of 2026-10-30: oracle 12's formula read as typed (`KERNEL.70`)

**What joins it.** A `formula` row's word, `dynamic`, of one cell, which reads a formula
as `Content::DynamicFormula` reads it, as Excel 365 reads the same text typed.

**The fixture.** `scripts/recalc/typed.txt`, built into `typed.xlsx`, holds 56 formulas as
texts; the owner writes each into the cell beside it through `Range.Formula2`, as Excel's
own typing is, and saves it. That save, `typed_saved.xlsx`, joins at `no-differ`
(`typed_saved_calc.vla`), 49 agreeing, none differing and nine answers of many labelled
`(not-computed "a spill")`, each read as Excel's writer held it: 36 dynamic, 20 plain.
The core's own test writes each of the 54 without an `@` by a row with the word into a
machine and holds its value to Excel's.

**What it does not hold.** Excel's rule for which formula it stores dynamic, which the
save shows and `KERNEL.55` takes; a spill's other cells; and a typed `@`, refused by name
where the file's `SINGLE` computes.

## Amendment of 2026-10-30: oracle 12's `BITAND`, `BITOR` and `BITXOR` (`KERNEL.71`)

**The functions.** `BITAND(number1, number2)`, `BITOR(number1, number2)` and
`BITXOR(number1, number2)` are the bitwise and, or and exclusive or of two whole
numbers, one meaning under three operators. Both arguments are read first, left to
right, as an operand reads: a truth value 1 or 0, a text spelling a number its
number, another text `#VALUE!`, an error that error, and a span of sheets `#REF!`.
An empty cell, an empty place of an array it is lifted over and an argument left out
read 0, however the nothing reaches it, `CHOOSE(1,,2)` and `IF(TRUE,,2)` too. Only
then is each held: whole and from 0 to 2^48-1, exactly, or `#NUM!`, on all three,
where the pages of `BITOR` and `BITXOR` do not say. There is no tolerance at any
magnitude: `0.1*3*10`, `1+2^-52` and `2^47+0.5` are `#NUM!`. An array given lifts each
and a range is met at the formula's cell in a legacy formula, as any parameter of one
value.

**The fixture.** `scripts/recalc/bits.txt`, built by the door into `bits.xlsx`, holds
895 formulas: a Data sheet of the values read; a Functions sheet of 589, one a rule,
among them 152 at a ladder of whole numbers above and below by 2^j units in the last
place at seven magnitudes; a Bits sheet of four fills over every one of the 48 bits;
and a Lift sheet where a legacy formula's row or column meets a range and where it does
not, and four fills. `bits_calc.vla` is the door's record of it: 893 rows `agree` with
the values the build wrote, and two labelled, `(not-computed "a formula Excel shows
with @")`. Excel 365's one save, on 2026-10-30, `bits_saved.xlsx`, joins the table at
`no-differ` (`bits_saved_calc.vla`): 895 formulas, the 893 the door computes agreeing
with Excel's as built, no fold wanted, and the two labelled, Excel's texts standing in
the golden, `=BITAND(@data!C1:C3,3)` and `=SUM(BITAND(@data!C1:C3,1))`, the `@` on the
range and never on the name.

**What it does not hold.** A text a locale reads, `"1,000"` or `"$5"`, which the
operand's rule leaves to the host for every function; a union of references; a whole
column read as arrays; and a call of any count but two, which Excel refuses at entry
and the language answers `#VALUE!`, held by a unit test.

## Amendment of 2026-11-01: oracle 12's `TRUE()` and `FALSE()` (`KERNEL.58`'s *Found* 14)

`TRUE()` and `FALSE()` answer the values their literals are, given nothing, and `#VALUE!`
given anything, as `NA` is: Excel's entry refuses an argument and a file may hold one.
OpenFormula has no boolean literal, so that LibreOffice writes every one so. No Excel save
holds either: their oracle is LibreOffice's `rules_calc.ods`, whose 54 such cells stand
where Excel read the literals they were saved from, drawn to Excel's reading of that workbook
with no fold, and the library's own tests.

## Amendment of 2026-11-01: oracle 11's conditional format (`KERNEL.58`, its third slice)

A sheet holds a rule as a row of its own, a machine computes its answer, and the
record says what each cell draws. Nothing else moves: a grid holding no rule plans,
steps and prints as it did, byte for byte, and no golden of oracle 11 moves.

- **The row.** `(conditional "<sheet>" <priority> "<range>" <test> <format>|none
  [stop])`: a whole number, the lowest first; a rectangle or several, as a file's
  `sqref` spells them, whose cells need no earlier row; a formula, `"=<text>"`, or
  `(cell <operator> "=<bound>" ["=<bound>"])`, the operator one of `less`,
  `less-or-equal`, `equal`, `not-equal`, `greater-or-equal`, `greater`, `between` and
  `not-between`, the last two taking two bounds; a format or `none`; and `stop`. A
  second row of one priority is taken alike and refused unlike, and a twin holds no
  rule. It is printed in every record of its sheet by priority, after the `look` rows
  and before the cells, unclipped, and the formats rules name join the `format` rows.
- **What a formula reads.** It moves from the corner of the range, the top left of the
  rectangle around its rectangles, whatever order they are written in and whether or
  not a rectangle holds that cell, a bound the same. A reference naming no sheet reads
  the rule's, and a defined name is found from there.
- **What is true.** As `IF` reads an answer: a number not 0, `TRUE` and the text `TRUE`;
  an error and any other text are false. A bound reading a cell holding nothing is the
  number 0 under every operator, whatever the cell compared holds, and a `between`
  takes its two bounds in either order.
- **The answer.** `(lit "<sheet>" "<addr>" <priority> ...)`, the rules true at a cell
  by priority, up to the first that stops, after the cell's `style` row and before its
  `sentence` row, in the grid, the values and the fills; a cell holding nothing prints
  it alone at its place. A stop ends every later rule over the cell, whatever its range.
  A load takes the row as a rule's last answer, as a `value` row is a formula's, and a
  rule with no such row waits for the first step. A door computes no rule, and prints
  the rule's row and no answer.
- **What a cell draws.** Each rule that applies over the next, the last over the
  cell's look and its own (`Style::over`), each property the first's that says it.
  A `text` row draws under the first rule's code that says one, else as it did.
- **A rule moves no value** (`SD-32`). Its answer stands on a sheet of its own that no
  reference can spell, `Board[1]`, which no name finds and no record lists, so nothing
  reads an answer and no cycle passes through one. `Machine::sheets`, `loaded` and
  `formulas` keep the rows' own counts; a step's `of` holds the rules' cells, at most
  1,048,576 in all beside the grid's (`grid-rule-cells`). A window's changes name a
  cell a rule's answer moved, even under a stop, and `changed` and `changed_on` count
  it on the rule's own sheet.
- **The oracle.** Excel's own. `scripts/reflect/rules.xlsx`, `rules_plain.xlsx` and
  `rules_x14.xlsx`, the core's hand-made workbooks of a case a row, are read through
  `Range.DisplayFormat`, `Range.Text` and `Range.FormatConditions` by
  `VlaWriteRulesGolden` into `scripts/reflect/rules_golden.txt`, 195 cases, with
  Excel's `.xlsx` and `.ods` saves beside them and LibreOffice's `rules_calc.ods`;
  `check_looks_golden` holds its shape. The core's
  `the_machine_draws_each_case_as_excel_draws_it` loads their cells by the package
  reader and their rules under Excel's library, and holds each target to it, every
  difference named: a range read as an array (`KERNEL.55`), a reference moved past the
  sheet's bottom or right, which Excel wraps, a look the record has no word for, the
  kinds not computed, and what `DisplayFormat` reads and Excel's screen does not draw,
  by the owner's look: a stop reaching only its own range, a rule's font name and its
  vertical alignment. The language's `tests/rules.rs` holds the free laws over generated
  grids: every frame's values equal to the same grid's without its rules, each `lit`
  row to the rule's test written as ordinary formulas on ordinary sheets of a twin
  grid, a window's values patched by its changes (`KERNEL.42`), and a grid viewed whole and loaded again
  viewing and stepping the same. The painter's fixture
  `vla-lang/testdata/appearance/rules.vla` is a record with rules, beside the same
  record drawn.

## Amendment of 2026-11-01: rules past the room (`KERNEL.58`'s *Found* 15)

A grid whose rules ask for at most the 1,048,576 cells beside its own plans each whole, as
the last amendment has it, and a rule lights an empty cell anywhere it answers for. Rules
asking more are each planned only inside their sheet's extent, its rectangle of held cells:
the window of a record of the sheet whole, which shows no other. They answer for nothing past
it, so that a rule true of an empty cell, `=ISBLANK(A1)` or `=MOD(ROW(),2)=0`, lights none
there where Excel lights it, a gap this names. A cell written past the extent grows it and its
sheet's rules with it, so that a value typed below the data is answered for at the next frame,
and a refused write takes that back. What still passes the room is refused by name
(`grid-rule-cells`), at the load or at the write that grows to it. The free laws hold it: such
a grid's save loaded again views and steps the same through writes that grow its sheets.

## Amendment of 2026-11-01: a conditional format through a file (`KERNEL.58`, its fourth slice)

Oracles 7 and 8 take the rule the third slice's amendment defines, a package's
through the writer and the reader. No golden of either moves: none of their workbooks
holds a rule, and `looks.xlsx`, whose rules no `<name>_looks.vla` reads, gains its rows
alone.

- **The writer.** Each format a written rule names is one `dxf` of the styles part's
  `dxfs`, after `cellStyles`, each different one once, saying what the format says and
  no more: a fill as `bgColor`, `(fill none)` a pattern of `none`; a word said off an
  element with `val="0"`; `(wrap nowrap)` `wrapText="0"`; an edge said `none` an empty
  side and one not said no side. A format's family and vertical alignment are left out,
  which Excel reads and does not draw. Each rule stands under a `conditionalFormatting`
  element after the sheet's data, the rules of one range under one, as `expression` or
  `cellIs`, its formula under its file prefixes and escaped. A rule reading another sheet
  stands in the sheet's extension, `x14:cfRule`, its format beside it and its id from
  the sheet's name and its priority, as Excel's save writes one; a rule reading a sheet's
  last frame or another workbook, which a file cannot spell, is left out whole.
  `ooxml::rules_left_out` names each. A workbook holding no rule writes what it wrote,
  byte for byte. `--into` appends a build's formats past the host's, a host's own rules
  naming what they named.
- **The package reader,** under `--looks` alone; the relations print no rule. Each
  `cfRule` of a sheet's part and its extension is a `conditional` row, after the
  `format` rows and before the cells: `cellIs` a cell's value against its bounds, and
  every other kind holding a formula that formula, the bar's text, `notContainsBlanks`
  written `IFERROR(<formula>,TRUE)`, since Excel lights an error as not blank where the
  kind's own formula answers the error. A file's priority stands, and a tie moves up by
  as little as it can, in one element the later rule first and of two elements the
  first. A rule's format is a format of groups alone at the cell formats' count and its
  `dxfId`, an extension's inline ones after them, each different one once, its colors
  resolved as any and the default font not subtracted; one that says nothing is `none`.
  Left out and counted: `colorScale`, `dataBar`, `iconSet`, `top10`, `aboveAverage`,
  `duplicateValues` and `uniqueValues`, under `not-computed`, a rule the part's element
  names a twin of in the extension being one; a rule whose formula a load would refuse,
  `Rule::computable` asking what the load asks, under `not-computed` too, so that one rule
  does not keep a workbook out, a `timePeriod`'s `TODAY` among them and any function the
  library lacks, a text or a defined name the parse does not read, and a reference a move
  takes off the sheet; and what the record has no word for, or
  says too little to be a row, under `unheld`. `--counts` gains `not-computed` and
  `rule-cells`, and `conditional` leaves the note's list. An OpenDocument file's rules are
  the next amendment's.
- **The oracle.** The core's `the_machine_draws_each_case_as_excel_draws_it` loads the
  reader's own rows of `rules.xlsx`, `rules_plain.xlsx` and `rules_x14.xlsx`, and its
  `the_machine_draws_excel_s_own_saves_as_excel_drew_them` those of Excel's `.xlsx` saves
  of them, a tie of two elements renumbered, formats written again and rules moved to the
  extension, each of 752 targets to Excel's reading, 722 agreeing and 30 named.
  `the_reader_reads_each_rule_as_excel_reads_it` holds each rule of both, 476, to
  `Range.FormatConditions`: where it applies, its kind, its operator, stop or go and its
  formulas, by the order of its priority.
  `the_reader_says_each_rule_as_its_builder_wrote_it` holds each to the row the builder
  keeps beside its element, a format to the words `format_words` gives it. The writer's
  own workbook, `scripts/reflect/rules_written.xlsx`, held byte for byte, is every form it
  writes, 115 cases, read by `VlaWriteRulesWrittenGolden` into
  `scripts/reflect/rules_written_golden.txt` with Excel's save beside it, each form drawn
  there as the language draws it and each rule read as Excel reads it, which takes the name
  of a rule's own sheet out of its formula; and `a_rule_written_and_read_is_itself` holds the rows
  through the writer and the reader, what `rules_left_out` names apart.
  `check_looks_golden` holds that golden as it holds the other two.

## Amendment of 2026-11-01: a conditional format in an OpenDocument file (`KERNEL.58`, its fifth slice)

Oracle 8 takes an `.ods` file's rules, the same rows as a package's. No golden of it
moves, none of its workbooks holding a rule.

- **The reader,** under `--looks` alone. LibreOffice's `calcext:conditional-format`
  elements where a sheet holds any, its style conditions being the same rules again; else
  each cell style's `style:map` over the cells naming it, a cell's own style, else its
  row's, else its column's, a repeated cell by each column it spans, one row a condition,
  the rectangles gathered in the order rows come. So that a cell names one style, rules of
  two styles share no cell, and their order is nothing. A file's rules are numbered as they
  are met.
- **What a row says.** `is-true-formula(<formula>)` and `formula-is(<formula>)` a formula,
  `cell-content()<5` and `<5` a cell's value against a bound,
  `cell-content-is-between(a,b)` and `between(a,b)` against two and their `not-` twins,
  with an `of:` or another namespace or none; each formula the bar's text as a cell's is
  read. LibreOffice's `contains-text`, `not-contains-text`, `begins-with`, `ends-with`,
  `is-error` and `is-no-error` are Excel's formula for their kin, read at the rule's corner.
  A formula read at a `base-cell-address` other than the rule's corner moves from it, as a
  row's are read at the corner. Each row stops: a cell takes the style of the first
  condition true over it and no other, across formats too (LibreOffice's help, and its
  `ScDocument::GetCondResult`), where a package's rule goes on unless it says.
- **A rule's format** is what the applied style's chain says less `Default`, by its name or
  the name it shows (`ConditionalStyle_1`, named `ConditionalStyle_5f_1`), as a format of
  groups alone past the cell formats, each different one once: `transparent` a fill said
  none, `normal` and an underline or a strike of `none` said off, an edge of `none` said
  none, a data style a code and one of General `(number general)`. A font's family and a
  vertical alignment are left out and count nothing, as a package's. A word of no row, an
  automatic ink or a code the language does not draw counts under `unheld`, and a style the
  file does not declare applies nothing, as LibreOffice takes it, counted the same.
- **Left out and counted,** under `not-computed`: `duplicate`, `unique`, each average and
  rank, `date-is`, `color-scale`, `data-bar` and `icon-set`, and a rule whose formula a load
  would refuse, by `Rule::computable`. A text this version does not read counts under
  `unheld`. `LooksStats` holds no `rules_unread`, which these rows replace.
- **The oracle.** The core's `the_machine_draws_the_opendocument_saves_as_excel_drew_them`
  loads the reader's rows of Excel's three `.ods` saves and of LibreOffice's `rules_calc.ods`
  against Excel's reading of the workbooks they were saved from: of Excel's 752 targets 707
  agree and 45 are named, of LibreOffice's 722, 661 and 61. Each named difference is read off
  the file's own text or stands in the package's gaps too: the first true condition, what a
  save drops or its import changes. `the_looks_read_each_case_as_excel_reads_it`'s `cf:`
  target holds the rows of `looks_saved.ods` and `looks_calc.ods`. The reader's tests hold
  each spelling, the gathering, the move, and a format's every word.

## Amendment of 2026-11-01: a merged range (`KERNEL.58`, its sixth slice)

A sheet's merged ranges are rows. No golden of oracles 7 or 8 moves but `rules_written.xlsx`,
the writer's own workbook, which gains seven cases: no build golden and no `<name>_looks.vla`
holds a merge.

- **The row.** `(merge "Report" "C6:E6")`, of more than one cell, prints in every record of its
  sheet after its `conditional` rows, by first cell and row by row, whatever the window shows, a
  range being the sheet's. A second alike is the first, and one overlapping another is refused by
  name (`grid-merge-overlap`), as Excel by prediction repairs a file holding two. A load takes it,
  `Sheet::merges` holds it, and no write row writes one.
- **It moves no value and no plan.** A covered cell holds what its rows wrote, nothing where it
  holds nothing, and a formula reads it as it stands. `Machine::sheets`, `loaded` and `formulas`
  and a frame's values are what they are without it.
- **It draws by its first cell.** Each cell of a merged range prints the rules true at its first,
  in a window of any of them, that first inside it or not: a rule over the first cell alone lights
  the range, one over a covered cell alone lights none of it, and a stop at the first ends the walk
  at every cell. So a `lit` row at a covered cell says its first cell's answers, and names rules over
  that cell. Only the first cell's row is its answers to a load. A window's changes name the range's
  cells in the window when the first cell's answer moves, and none when a covered cell's own does.
  Of a covered cell's own format the screen draws its edges on the range's rim and nothing else,
  which, with the range drawn as one, is a page's. Where a sheet's
  merged cells by its rules pass the 1,048,576 cells rules may answer for, a range's rules print at
  its first cell alone and the `merge` row says the rest, so that a merge of the whole sheet does
  not cost a record a row a cell: a gap this names, for a page that reads no `merge` row.
- **The writer** writes `<mergeCells>` after `</sheetData>` and before `conditionalFormatting`, as
  Excel orders them, by first cell. A sheet merging nothing writes no byte of it, every build golden
  standing.
- **The readers.** A package's `mergeCell`, and an OpenDocument cell's
  `table:number-columns-spanned` and `table:number-rows-spanned`, are rows, a repeated spanning
  cell's first alone and a span past the sheet's edge kept to it. One of no more than a cell, no
  range, or overlapping one before it is left out and counted under `unheld`. `merged` stays a count
  of `--counts` and leaves the note's list.
- **The oracle.** The cases of `rules.xlsx` over a merged range close, so that of the 752 targets of
  the fourth slice's oracle 726 now agree and 26 are named, of Excel's `.ods` saves 709 and 43, and of
  LibreOffice's 722, 665 and 57. `rules_written.xlsx` is 122 cases, read with a `merge:` target,
  `Range.MergeArea`: a first cell true and false, a rule over the first alone and over a covered cell
  alone, a covered cell holding a value a formula reads, one in a format of its own, and a range of
  two rows. Excel opened it with no repair, and reads a covered cell's value, a formula reading it,
  its own format and every `merge:` target as the language holds them, and a rule over a whole range
  by its first cell. Four targets it reads otherwise than its screen draws, by the owner's look, named
  in `WRITTEN_GAPS`: at a covered cell `DisplayFormat` reads the rules over that cell, each answered at
  the range's first, where the screen draws the range as one by its first cell's rules, as the rows
  say; and `Borders` reads a neighbor's edge as the cell's own, where none draws inside a range.
  `the_looks_read_each_case_as_excel_reads_it`'s `merge:` target holds each reader's row,
  packages and `.ods` alike. The language's free laws take grids holding merged ranges: every frame's
  values are the same grid's without them, each `lit` row is its first cell's answers as ordinary
  formulas compute them, and a window's changes and a save hold it as they hold any lit cell.

## Amendment of 2026-11-02: the kinds no formula says (`KERNEL.58`, its seventh slice)

A rule of a kind that says no formula of its own is a row of its own words, which the language
holds and does not compute. No golden of oracles 7 or 8 moves but `rules_written.xlsx`, and each
workbook of the third slice's oracle prints the rows it left out, every target standing.

- **The rows,** in a test's place: `(color-scale (min) (percentile 50) (max) "F8696B" "FFEB84"
  "63BE7B")`, two stops or three and a color for each; `(data-bar (min) (max) "638EC6" (length 5 95)
  no-value)`, the length and the word optional; `(icon-set "3Arrows" (percent 0) (percent 33 greater)
  (percent 67) reverse no-value)`, one of the seventeen sets a file's own `iconSet` names and a stop
  for each icon; `(top 10)`, `(bottom 20 percent)`; `(above-average)`, `(below-average equal)`,
  `(above-average (deviations 1))`; `(duplicate)`; `(unique)`. A stop is `(min)`, `(max)`, `(number 5)`,
  `(percent 33)`, `(percentile 50)` or `(formula "=$A$1")`, a number's place holding a formula in
  its quotes. A rank, an average, a duplicate and a value alone take a format and `stop`, and a scale, a
  bar and a set of icons neither. What Excel's dialogs do not let a rule say a load refuses
  (`Uncomputed::well_said`, `grid-row-malformed`): a rank past 1,000, or 100 by percent, an average of
  more than 3 deviations or of equal and deviations both, a bar's length past 100.
- **Not computed.** A load takes each and plans nothing: no answer sheet, no cell toward the room, and
  a `lit` row naming one is refused. A record prints it back and a save keeps it. It draws nothing and
  stops nothing, a gap this names: `(top 1) 7 stop` lights no cell and ends no rule where Excel's does. A
  stop's formula is parsed and never run, so that a function no library holds is no matter, and
  `Rule::formulas` lists it, for an engine's check of what a formula may call.
- **The writer** writes each in the part, as a file says it, what a row leaves unsaid unwritten. One
  whose stop reads another sheet, which only the extension spells, is left out and named
  (`ooxml::rules_left_out`).
- **The readers.** A package's part, each color resolved as any, a stop's `gte` at an icon's alone. What
  a bar's twin in the extension adds, its negative color and its axis among it, is counted under
  `unheld`, its part's row standing, and a rule the extension alone holds is left out, under
  `not-computed`. LibreOffice's `calcext` elements are the same words, its automatic stops the plain
  ones and what its bar says past them counted the same, and a condition's rows stop as each of a
  file's do. What no row says is counted under `unheld`. `--counts` gains `undrawn-rules`, and the note
  says how many are printed and draw nothing (`SD-30`); `not-computed` falls to what is left out.
- **The oracle.** `rules_written.xlsx` gains 40 cases at its end, each with a `held:` target: what Excel's
  object model says of the rule (`ColorScaleCriteria`, `MinPoint`, `IconCriteria`, `Rank`, `AboveBelow`,
  `DupeUnique` and the rest), in the row's own words, by `VlaWriteRulesWrittenGolden`. The third slice's
  gaps for what these kinds draw stand, and the reader's rules of them join `rule:`. The free laws take
  grids holding four such rules between the others by priority, one that stops: each moves no value,
  draws nothing and stops nothing, and a save keeps it.

## Amendment of 2026-11-15: `LET`, `LAMBDA` and the functions that take a function (`KERNEL.29`, its first slice)

Oracle 12 gains its first fixture a sentence cannot write, since it holds defined names.

- **What is held.** `LET(name, value, ..., body)`, a name standing for its expression wherever its
  scope reads it, a defined name of its spelling shadowed; `LAMBDA(parameter, ..., body)`, called in
  place, bound, called by its name, handed to a function and held by a defined name, its arguments'
  values bound where the call stands; `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL` and `MAKEARRAY`, a
  range's cells handed to the function as references to them; `ISOMITTED`. A count of arguments not
  a function's parameters, a value called that is no function nor reference, a defined name's among
  them, and a `MAKEARRAY` count not a whole number, `#VALUE!`; a reference called, a cell's or a
  range's, by its name or a local's, `#REF!`; a function's value read where one value is wanted,
  `#VALUE!`, but by the information functions, which read it as a kind of its own (`ISERROR` and
  `ISNUMBER` FALSE, `ISNONTEXT` TRUE, `ERROR.TYPE` `#N/A`, `TYPE` 128); and a cell's answer that is
  one, `#CALC!`; a recursion past 4,096 calls
  open, or a cell's evaluation past a million calls, `#NUM!`. The writer spells each name a `LET` or a
  `LAMBDA` binds under `_xlpm.`, in a cell, a rule and a defined name; the reader reads a defined
  name's text without the file's prefixes, as a cell's formula.
- **The fixture.** `scripts/recalc/lambda.xlsx`, written by the core with its eighteen defined names
  (`core/src/reflect/lambda_golden.rs`, `FRAZARO_BLESS=1`), holds 104 formulas over a Data sheet, one a
  probe, and a ladder of recursions from 251 calls deep to 4,097, so that Excel's save measures its own
  limit. `lambda_calc.vla` is the door's record of it at `built`: 99 rows `agree` with the values it
  wrote, four `#CALC!` with no value held, since a file holds that error as a rich value alone, and the
  spill of `MAP` labelled until spills come (`KERNEL.55`). Excel 365's third save, `lambda_saved.xlsx`,
  made at the owner's word of a copy Excel repaired, joins the table at `no-differ` (2026-11-16). Excel
  removed two formulas, each calling in place what `IFERROR` answers, and kept 102: 100 rows `agree`,
  the rules three saves showed folded; the spill unchecked; and `CNT(4096)` left out of the pin by
  name and held to differ, a recursion 4,097 calls deep that Excel computes and the language answers
  `#NUM!` past its depth, Excel's own limit measured no further. The fixture writes those two through
  a name, `LET(f,IFERROR(SQ,PLUS1),f(3))`, so that Excel opens the build whole.
- **What it does not hold.** A `LET` or a `LAMBDA` Excel refuses to read, a binder that is no name or
  a parameter twice, which a file cannot carry without Excel repairing it, held by the language's unit
  tests as `#VALUE!`; a parameter in brackets, `LAMBDA(x,[y],...)`, a construct not read; and a
  sheet-defined function, `KERNEL.29`'s third slice.

## Amendment of 2026-11-18: a block, `#SPILL!` and `A1#` (`KERNEL.55`, its second slice)

Oracle 12 gains a block's cells and a fixture Excel saved.

- **What is held.** A legacy array formula entered with Ctrl+Shift+Enter over a block of more than
  its cell is computed once, and its array laid into the block, each cell its place, as Excel lays
  one: a row repeated down the block, a column across it, one value everywhere, and `#N/A` past the
  array. Each cell of the block is a `calc` row of its own, in its place in the row-major order, its
  formula the block's, as Excel holds it at every cell, its computed value its place and its cached
  value the one the file gives the cell; a formula reading a block's cell reads the value laid there,
  never the file's. Both readers tell the block: the xlsx reader from the anchor's `ref`, and the
  OpenDocument reader from a matrix's spans. `#SPILL!` is a value of the language, `ERROR.TYPE` 9,
  with no literal, read from a file's rich error 8 and from a cell's text, and a build caches none, as
  `#CALC!`. `A1#` is read as the file spells it, `ANCHORARRAY(A1)`, and written so; a cell holding no
  dynamic formula holds no spill, `#REF!`. A legacy array formula forces `HLOOKUP`'s and `VLOOKUP`'s
  value sought and match kind to one value, as a legacy formula does, and both kinds force `INDEX`'s
  row and column of a reference; a dynamic formula alone lifts either.
- **The fixture.** `scripts/recalc/spills_saved.xlsx`, Excel 365's save of the item's probe
  (`core/src/reflect/spills_golden.rs`), joins the table at `no-differ` (`spills_saved_calc.vla`):
  180 rows, 128 `agree`, none differing. Every row of its Blocks sheet, twelve blocks and five
  readers of them in 59 rows, and of its 30 legacy edges agrees; 52 are a spill or a reader of one,
  labelled. The reflect fixture and its OpenDocument twin gain their blocks' cells, each agreeing:
  `fixture_calc.vla`'s `E4`, and `opendocument_calc.vla`'s `E4` and `F2`.
- **What it does not hold.** A dynamic formula's spill, its extent and its `#SPILL!`, and a spill read
  through `A1#`, labelled `(not-computed "a spill")` until the item's next slice; a defined name's
  spill, `Rate#`, a construct not read; `A1#` of a legacy array formula, which no save shows, labelled
  by the function's name; and the record's rows for a block's cells, the item's next slice.

## Amendment of 2026-11-18: a dynamic formula's spill (`KERNEL.55`, its third slice)

Oracle 12 gains a spill's cells, and the door's builds hold them.

- **What is held.** A dynamic formula whose answer holds many values spills: the door plans each by
  the most rows and columns its text can answer (a `SEQUENCE` of constants, a range, an operator or a
  function of one value over one, `FILTER`'s array whole, `INDEX` of a row or a column, `A1#` its
  anchor's), the extent its file saved where its text gives none, and computes its anchor once, laying its
  answer into the cells beside and below it, each its place, as Excel's save of the item's probe lays
  one. Each spilled cell is a `calc` row of its own, its formula its anchor's, its computed value its
  place and its cached value the one the file saved there; a cell the file saved its spill reaching
  and its answer no longer does holds nothing. A spill meeting a value, a formula, a merged range, a
  legacy array formula's block or the sheet's last row or column is `#SPILL!` at its anchor, its
  would-be cells empty, as Excel blocks one; a spill whose anchor stands in another's box is blocked
  by that anchor where its answer reaches it. `A1#` is the extent an anchor spilled into, its own cell
  for an answer of one value, and `#SPILL!` for a blocked anchor, as the save answers it. A formula
  reading a spilled cell, by its address, by a range or by `A1#`, reads the value laid there, never
  the file's. The door's build writes a spill as Excel saves one: its anchor's `ref` the extent, and
  each of its other cells holding its value.
- **The fixtures.** `spills_saved_calc.vla`: 232 rows, 219 `agree`, none differing; every spill of
  the probe's Spills and Typed sheets agrees with the extent and the values Excel saved. The saves
  that held a spill move to `agree` at it: `typed_saved_calc.vla` 107 rows, every one agreeing, its
  nine extents among them; `lookups_saved_calc.vla`'s `A106:B106` and its `A107` `#SPILL!`;
  `intersect_saved_calc.vla` 49, every one agreeing; `arrays_saved_calc.vla`'s `D1:E2` and `G1:G2`;
  `lambda_saved_calc.vla`'s `MAP`, `#SPILL!`; `fixture_calc.vla`'s `F1:F2`. The door's builds of the
  lookups, intersection and arrays fixtures are built again, each spill held with its values, and agree
  where they spill; no other row of them moves.
- **What it does not hold.** Two spills whose cells may meet, neither anchor in the other's box, which
  Excel settles by the order it computes them in (the probe's `K1` and `J3`), and what reads them:
  labelled `(not-computed "a spill meeting another")`, as the stop rule holds an edge Excel answers by
  its order. A spill no plan bounds, one whose text gives no bound and whose file saved no extent, or
  that answers past both, labelled `(not-computed "a spill no plan bounds")`. A spill in an engine's
  machine, labelled `(not-computed "a spill")` until the item's fifth slice; and the record's rows for a
  spilled cell and a block's, the item's own next step.

## Amendment of 2026-11-18: a spill's rows in the record (`KERNEL.55`, its third slice, its second part)

Oracles 8 and 11 gain a formula's kind and a spill's rows (the scoping's decision 2).

- **What is held.** Every record says an array formula's kind after its text, `dynamic` for a dynamic-array
  formula and `array` for a legacy array formula, a door's as a machine's, where a door's said none
  (`KERNEL.70`'s decision 6 left it to this item). After an array formula's `value` row, a `spill` row names
  the range its answer fills where more than its cell, `(spill "<sheet>" "<anchor>" "<range>")`, a spill's
  or a block's, and each other cell of the range is a `value` row with nothing before it: the view prints
  the value the anchor's answer lays there, the model holding the cell or not, and none where the answer
  leaves a cell its file saved it in empty; reflect prints the value the file saved there, from the
  anchor's `ref` or a matrix's spans, in its relations as in its looks, where it printed a `cell` row. A
  blocked anchor's `#SPILL!` has no `spill` row. An engine's load takes the words, a `spill` row after an
  array formula's anchor, and the `value` and `style` rows of the cells its range fills, setting them aside
  until the item's fifth slice, and refuses a `spill` row anywhere else, as it refuses a `value` row at a
  cell no formula and no spill fills.
- **The oracles.** Oracle 11's free form over a model holding spills: a model holding a spill, a blocked one
  and a reader of one, viewed whole with its values, is `reflect --looks`'s reading of the file the writer
  writes from it, row for row, `spill` rows among the rows compared, a `#SPILL!` the file caches as none
  left out of the view's side, as a label is. The reflect goldens move by the words and the rows: the
  reflect fixture's `F1:F2` and `E3:E4`, its changed twin's and its OpenDocument twins' alike, and the
  `IFS` of `saved.xlsx` and of the two build goldens; the view goldens by the `IFS` word. The diff goldens
  do not move: the diff reads cells through a sink of its own, which takes a spilled cell as the `cell` row
  it was.

## Amendment of 2026-11-18: a formula stored as Excel stores it typed (`KERNEL.55`, its fourth slice)

Oracles 7 and 12 gain the writer's rule (the scoping's decision 3).

- **What is held.** The door's build writes a formula as Excel 365 stores the same text typed into a
  cell, and as the reference's `Formula2` writes it: dynamic wherever its legacy reading could differ,
  legacy everywhere else, where the build wrote it dynamic exactly where it called a function of the
  array-capable list. Dynamic: a range, a whole column or row, a range between expressions or an array
  constant where one value is wanted (a formula's top, a parameter of one value, an operator's operand,
  an `IF`'s condition, a `CHOOSE`'s index); an operator over many values wherever it stands, inside an
  array parameter too; a function answering an array where one value is wanted, at any size; `ROW`,
  `COLUMN`, `ISFORMULA`, `FORMULATEXT` and `TYPE` of what would be dynamic at the top, outside an array
  parameter; `INDEX` where one value is wanted but at a row and a column each a number past 0; `IFS`,
  `SWITCH` and `INDIRECT` by name, `OFFSET` given a height or a width or moving a range where one value is
  wanted, and a function called in place; a `LET`'s names read as what they stand for, where they stand.
  A span of sheets at one cell, which no save typed, stays legacy, as Excel loaded and saved it. `@`
  before a reference, which the parse refused, reads as `SINGLE` of it, and is written as Excel writes it:
  left out of a legacy formula, as `SINGLE` of a reference alone is, and `_xlfn.SINGLE` in a dynamic one.
  Where no save typed a text of the kind, the rule leans dynamic, which reads the text as typed. A text
  the parse does not read is written as before.
- **The oracles.** The rule against Excel's own writer: the 90 texts the item's probe and `typed.txt`
  typed through `Range.Formula2`, each stored dynamic or legacy and as the text Excel saved
  (`the_writer_stores_each_typed_text_as_excel_s_writer_did`). The rule against Excel's computation: of
  the door's eleven built fixtures Excel saved, every formula the rule writes legacy where the build had
  written it dynamic, 131, computes the value Excel's save of it holds, none differing
  (`a_formula_the_writer_stores_legacy_computes_what_excel_computed_it_dynamic`). Oracle 7's goldens
  do not move: their `IFS` stays dynamic by name, and `rebuild` answers yes. Oracle 12's: the door's nine
  builds a formula of which moved are built again, their goldens with them, and the Excel saves do not
  move: `subset_calc.vla` 108 rows, every one agreeing, `IF(A1>5,A1:A2,0)` and `COLUMN(B1:C2)` spilling;
  `intersect_calc.vla` 49, every one agreeing, its legacy sheet saying `SINGLE` where it means the
  intersection, written bare as Excel's second save wrote it; `arrays_calc.vla` 217, 207 agreeing,
  `formulas_calc.vla` 95, 82, and `bits_calc.vla` 915, 905, the lift summed whole and spilled, a range a
  neighbor blocks `#SPILL!`; `info_calc.vla` 788, 702 agreeing, its agree floor lowered by 81, each `IS`
  function of an array constant typed beside its neighbors a blocked spill, its legacy reading held by
  `info_saved_calc.vla` still; and the kinds alone in the lookups, texts and address fixtures.
- **What it does not hold.** Excel's writer where no save typed the text: an `@` before a call or a
  parenthesis, which the parse still refuses and the build writes as it was; `SINGLE` of anything but a
  reference; a span of sheets; and the kinds of the functions no probe typed, each the rule's reading.
  Excel's save of the nine builds made again, the owner's, joins them at `no-differ`.

## Amendment of 2026-11-18: an engine's plan of a spill, and its refusal (`KERNEL.55`, its fifth slice, its first part)

Oracle 12's engine gains a spill's plan and a refusal (the scoping's decision 4).

- **What is held.** An engine's load, and a write of a formula, fixes each dynamic formula's bound by its
  text, as the door's plan does, a name read as the text it stands for and a spill read through `#` as its
  anchor's bound, and orders every formula reading a cell the spill may fill after the formula that spills,
  whether the cell is empty or not. A dynamic formula whose text bounds no answer, a count read from a cell
  (`SEQUENCE(A1)`), `OFFSET`, `INDIRECT` or a function of one's own, is refused by name at the load, by its
  line, and at a write, the grid as it was (`calc-spill-unbounded`, under the source `VLA-Calc`); the same
  text without the word loads, a legacy formula. An engine still answers a spill `(not-computed "a spill")`,
  so that no value it computes moves.
- **The oracles.** Every plan the language's tests make held cell for cell to the reference planner, which
  reads a spill's cells as its anchor's alike; the bound's cases, the probe's eighteen spills and the forms;
  the crossing labels held to every pair compared over random grids; the order and the refusal at a load and
  at a write.
- **What it does not hold.** A spill computed and laid in an engine, the slice's next part. The extent a
  file saved, which the door plans by where a text gives no bound and an engine does not: a door's record of
  such a formula is refused by an engine's load.

## Amendment of 2026-11-18: an engine lays a spill (`KERNEL.55`, its fifth slice, its second part)

Oracle 12's engine computes a spill (the scoping's decision 6).

- **What is held.** An engine's machine computes a dynamic formula whose answer holds many values as the
  door does: its answer laid into the cells from its anchor, each cell's value in its slot, read by its
  address, by a range and through `A1#`; `#SPILL!` at the anchor where the extent meets a value, a formula,
  a merged range, a cell another spill laid or the sheet's last row or column, the cells its last answer
  laid emptied; a labelled spill its label, whatever its formula computes, and an empty cell of its box
  read as its label, by a read and through a program, never by a walk, as the door reads one. A spill
  reaching past its sheet's extent grows it. A write over a laid cell makes it a value cell, written even
  where it holds the value laid, and a write of any cell a box holds computes the anchor again; an anchor
  written away gives its cells up.
- **The oracles.** Every cell the machine computes, a formula's and each a spill laid, against `Calc::run`
  over the grid it lends: random grids of dynamic formulas at their first frame, by runs, programs and
  `Ctx`, and every frame against a machine computing every cell, writes between; a test of each path by
  name, every frame against `Calc`; and the item's typed probe, Excel's nine spills laid where Excel laid
  them, each cell holding the value Excel saved there.
- **What it does not hold.** A save of a spill, which leaves its cells out, its first frame after a load
  laying it again; a window's changes told cell by cell at a frame that lays or empties one, told whole;
  and a later frame's twin of a formula's reason, which the grid lent holds as no cell.

## Amendment of 2026-11-19: a save keeps a spill (`KERNEL.55`, its fifth slice, its third part)

Oracles 11 and 12 gain a spill saved and its changes (the scoping's decisions 2 and 6).

- **What is held.** A machine's save, each sheet's `fills` view, prints each spill's `spill` row after the
  values, and after it the values the spill laid, each a `value` row with nothing before it, kept by
  rectangles as a formula's; the extent a spill grew past the cells the sheet holds is its `extent` row,
  which a load now reads. A load lays each saved spill again where its formula's text bounds it so, at the
  cells no row writes, and its twin holds the values, so that a formula reading the twin of a spilled cell
  at the first frame after the load reads what the save kept; a `spill` row past its anchor's bound, a
  labelled anchor's, or one meeting a merged range or a spill kept before it is set aside, its anchor's
  first frame laying what it computes. A door's model viewed as fills prints a spill as its grid view
  does, a value it holds inside a spill's box the spill's, and a door's workbook an engine loads takes
  those values as the spill's. A window's changes at a frame that lays or empties a spill's cells name each
  by its place, and the anchor whose `spill` row moved; while a step yields, a view of the spills is the
  last frame's. A write that shrinks a spill's box gives up the cells laid past it at the next frame's
  start, before any cell reads one.
- **The oracles.** Law 18 of the language's laws: a grid of spills saved at rest, its view and its fills,
  loads as it was, and resumed and written as the grid is, is the grid frame after frame, every frame
  `Calc` over the grid as it began; law 11 over the same grids, each spill's cells and its anchor named by
  the changes; the save, the load's set-asides, a door's workbook, the changes and a shrunk box by name.
- **What it does not hold.** A save between a write and its frame, which no host takes; a format at a cell a
  spill fills, which a load sets aside; and a legacy array formula's block in an engine, which computes its
  anchor alone.

## Amendment of 2026-11-19: Excel's second save of the probe (`KERNEL.55`)

Oracles 7 and 12 gain the second save's rules.

- **What is held.** `INDEX`'s row and column of an array are forced to one value in a legacy formula and a legacy
  array formula alike, an array given its first value, as of a reference; a dynamic formula alone lifts the pick. A
  legacy array formula holds its formula at every cell of its block: `ISFORMULA` of any of them is TRUE and
  `FORMULATEXT` the block's text in braces, where a spilled cell holds none. `A1#` of a legacy array formula's anchor
  is its block, read whole, and of any other cell of a block `#REF!`; the plan orders a formula reading a block so
  after each of its cells. The writer's rule takes three kinds the fourth slice left leaning: `TYPE` of an array
  constant or of an array function's answer, legacy; `INDEX` of a reference one column wide or one row high at one
  number past 0, legacy; and `@`, `SINGLE`, before an `INDEX` of a reference, read at the cell and left out of a legacy
  formula with its closing bracket.
- **The oracles.** `spills_saved_calc.vla`, Excel's second save of the probe, made over the first's file: 279 rows, the
  first's 232 each as the first read them, 262 `agree`, none differing. The writer against Excel's own writer: 104
  texts the three saves typed, two of them an `@` before a call, which the parse refuses, named; against Excel's
  computation: 151 formulas of the door's eleven built fixtures the rule writes legacy, each computing what Excel's
  save of it computed dynamic. The door's four builds a formula of which moved are built again: `lookups_calc.vla` and
  `info_calc.vla` as they read; `intersect_calc.vla`, its two `SINGLE(INDEX(...))` of a reference written bare; and
  `formulas_calc.vla` 95 rows, 81 agreeing, its agree floor lowered by one, `FORMULATEXT` of `=INDEX(C1:C3,2)`, now
  legacy, labelled as a text Excel may show with an `@`. An engine's machine over the save: at 202 of the 262 cells
  the door agrees at, the machine agrees, every spill among them.
- **What it does not hold.** Two spills whose boxes meet though their answers do not (`AW1` and `AV3`, each 9 in
  Excel's save), labelled as `K1` and `J3` are; an `@` before a call; `INDEX` of an array at one number and the other
  kinds no save typed, the rule's lean; and in an engine, a legacy array formula, computed as the legacy kind, its
  block's cells left empty and `A1#` of its anchor labelled: 60 cells of the save, named, until the fifth slice's
  fourth part.

## Amendment of 2026-11-19: a legacy array formula in an engine (`KERNEL.55`, its fifth slice, its fourth part)

Oracles 11 and 12 gain an engine's legacy array formulas (the scoping's decision 7 in an engine).

- **What is held.** An engine reads a `formula` row with the word `array` as a legacy array formula: read as arrays,
  its cell holding its answer's first value. A `spill` row after its anchor fixes its block, which the plan reads as a
  spill whose box is the block, never labelled; its anchor's answer is laid into each cell of the block as a door lays
  one, a cell holding a formula of its own passed by, its reason at every cell where it holds one, and nothing blocks
  it; a spill meeting a block is `#SPILL!`. A block meeting a merged range or a block kept before it is set aside, its
  anchor computed alone, and a saved spill meeting a block is set aside. `ISFORMULA` and `FORMULATEXT` of a block's
  cell read its anchor's formula, `A1#` of its anchor the block. A save prints a block as a spill, and the grid lent
  holds it as a file does. A write that changes part of a block is refused (`grid-write-block`); its anchor's legacy
  array formula written again keeps it, and a write holding it whole gives it up.
- **The oracles.** The core's engine over Excel's second save of the probe: every one of the 262 cells the door
  agrees with Excel at, where 202 and 60 named. Law 18 over grids of spills and blocks, every frame `Calc` over the grid
  as it began; law 11's family over them, each cell a block lays named by the changes; and a test of each path.
- **What it does not hold.** A format at a cell a block fills, which a load sets aside as a spill's.

## Amendment of 2026-12-17: rows and columns that moved (`PORT.19`, slice 2)

Oracle 9 compares what stands in the same row and column of two versions of a sheet, where it compared what stands
at the same address. The comparison has no reference in VBA, so the rows are fixed here in words before their
goldens, as they were at slice 8c.

- **Four rows.** `(row-removed "<sheet>" <row>)`, its number the old file's; `(row-added "<sheet>" <row>)`,
  `(column-removed "<sheet>" "<letters>")` and `(column-added "<sheet>" "<letters>")`, an added one's the new
  file's; the sheet as the new file spells it. What one put in holds is listed, a `changed` row from `blank` for each
  cell, since a person typed it there. What one taken out held is not: its address is another cell's in the new file,
  or no cell's, and the old file's own relations hold it.
- **Their place.** On each matched sheet, before its cells: rows removed, rows added, columns removed, columns added,
  each ascending. The cells of one put in stand in their own places among the sheet's. The sheets, the names and the
  Tables come first, as before.
- **What a move is not.** Each formula, name and Table of the old file is read as Excel would have rewritten it when
  those rows and columns were put in and taken out: a reference follows its cell, a range grows where a row is put in
  inside it and shrinks where one of its own is taken out, and a reference with nothing left is `#REF!`. What then
  reads alike is no change. A `changed` row's key is the new file's address, which the new file's `refers` rows join,
  and its old side is the old formula so rewritten: one text with two values is a formula nobody touched, and two
  texts are an edit. Where the reference itself was lost, the old side is the old file's own text, which says what it
  was.
- **Which rows moved.** Columns are matched first by what they hold, then rows, a formula counted by its text with
  its references left out: lines equal at both ends, then lines found once in each version and alike, then, between
  those, the pairing with the most equal cells, two lines at least half alike. The answer by address stands wherever it has
  no more to say: the changed cells are counted both ways, a line in one version alone counting as its cells and one
  more, and the moves are told only where that count is smaller. So a sheet sorted or replaced compares by address;
  a row typed under the last one fills blank cells and is not a row added; a row taken out with another put in its
  very place reads as that row changed, which it cannot be told from; and the moves are the fewest that explain the
  two files, not a record of what a person did.
- **The command.** `<impl> diff <old> <new>` answers so. `<impl> diff --by-address <old> <new>` answers as before this
  amendment, no line of any sheet moved. `--counts` gains `rows-removed N rows-added N columns-removed N columns-added
  N` before `cells`, and `compared` counts what either file holds, but for the lines the old file holds alone.
- **The oracle.** Two pairs more, each `scripts/reflect/ledger.xlsx`, written by `tools/build_reflect_fixture.ps1
  -Ledger`, against Excel's save of it, the owner's, edited: `ledger_rows.xlsx`, two rows put in and one taken out,
  to `ledger_rows_diff.vla`, seventeen rows where by address there are thirty-three; and `ledger_columns.xlsx`, a
  column put in and one number typed, to `ledger_columns_diff.vla`, seventeen where by address there are thirty-six.
  LibreOffice's saves of the same two edits print both goldens too. The five pairs that stood are unchanged, each a
  difference in which nothing moved.

`--git`, on `diff` and on `reflect`, is a door's mode and not an oracle (`PORT.19`, slice 1): the same rows for git to
show, each on one line whatever a text holds, with the rows that name the file. `cli/README.md` states them and
`tools/check_git_reader.ps1` holds them, asked by git itself.

## Amendment of 2026-12-23: oracle 12's elementary functions (`KERNEL.77`, its third, fourth and fifth slices)

**The functions.** `COS(number)`, `EXP(number)`, `LN(number)`, `LOG10(number)`, `LOG(number, [base])`,
`SQRT(number)`, `PI()` and `POWER(number, power)`, beside `SIN(number)` and `^`, which the subset had. Each argument
is read as an operand reads: a truth value 1 or 0, a text spelling a number its number, another text `#VALUE!`, an
error that error, the first argument's before the second's. An empty cell, an empty place of an array and an argument
left out read 0. `LOG` of one argument is to the base 10. An array given lifts each, and a formula of a range spills
as Excel 365 stores it typed.

**The value.** Each answers the double nearest the true value, a tie going to the even double: `SIN` and `COS` of an
angle in radians of any size, e to a number, each logarithm, and a power. `SQRT` is the square root IEEE 754 rounds,
`PI` the double nearest pi, `POWER` the power `^` is. A row's computed value is printed in the shortest digits that
read back as its double, so a second implementation prints this oracle's rows only by computing that double, which
is what the rounding is for: the value is the mathematics' and can be checked with arithmetic of many digits and no
copy of the reference's code. Against a value a host saved the tolerance stands, fifteen significant digits.

**The errors.** `LN`, `LOG10` and `LOG` of 0 or of a negative number are `#NUM!`, and `LOG` to such a base; `LOG`
to the base 1 is `#DIV/0!`, the number's error before the base's; `SQRT` of a negative number is `#NUM!`; `POWER`'s
are the operator's, `#NUM!` for 0 to the power 0 and for a negative base to a power that is no whole number and no
root of it (below), `#DIV/0!` for 0 to a negative power; and an answer past the greatest double is `#NUM!`,
`EXP(710)` among them. A wrong count of arguments is `#VALUE!`.

**Where the language answers and Excel does not.** Excel answers `#NUM!` to a sine or a cosine of an angle of 2^27,
134,217,728, or more in size, of either sign, and answers the double under it (the owner's second save, 2026-12-24,
the fixture's column M). The language answers the nearest double there as anywhere: the limit is Excel's reduction's
and no meaning of the function. The seven cells that ask it are left out of the saved fixture's pin by name.

**Where Excel's arithmetic is short** (the owner's first save, 2026-12-24). Excel reduces an angle by a pi of some 66
bits, so its sine and cosine leave the true value as the angle grows, a part in 10^14 at 100,000 and parts in 10^12 at
2^27 - 1, and at a multiple of pi they differ from the first digit: `SIN(PI())` is 1.22514845490862E-16 there and
1.2246467991473532E-16 here, the sine of that double. A whole power Excel multiplies out in doubles, square by square
from the exponent's lowest bit, so `POWER(1.0001,10000)` is 2.7181459268243562 there and 2.7181459268249255 here, the
true power's double. A power that is no whole power Excel computes as e to the product of the power and the base's
logarithm, in doubles (its answers in the second save are that expression's to the bit or a double from it), which
stands a double or two from the true power at a sheet's numbers and further at a large one: `POWER(-1E+300,1/3)` is
-9.9999999999998273E+99 there and -9.999999999999872E+99 here, 23 doubles and four units of the fifteenth digit apart.
The language keeps the nearest double, and each such cell is left out of the saved fixture's pin by name.

**The root of a negative number** (the owner's second save, 2026-12-24). A negative base to a power that is no whole
number is `#NUM!`, but for a root: where one over the power, at the fifteen significant digits by which two numbers
are equal, is an odd whole number under 2^31 - 1, the answer is the power of the base's size, made negative, by the
power as it is given. So `(-8)^(1/3)` is -2, `(-8)^0.2` the fifth root, `(-8)^(-1/3)` -0.5 and
`(-8)^0.333333333333333` -1.9999999999999984, where `(-8)^0.33333333333333`, `(-8)^(1/2)`, `(-8)^(2/3)` and
`(-8)^(1/(2^31-1))` are `#NUM!`; `^` and `POWER` alike. The rule is Excel 365's as that save shows it: of the 96
powers of a negative base in the fixture's columns K and L, the 49 Excel answers are these and the 47 it refuses are
not. What the save does not ask is this oracle's own, and a second implementation follows the rule as it is stated
here: every odd root under 2^31 - 1 is taken, the save asking of none between the 100,001st and that one; the line
between a reciprocal that fifteen digits merge with its whole number and one they do not is the digits', the save
asking a part in 10^15, taken, and 2.7 parts, refused; and a power they merge with 1 or -1 is the first root.

**The fixture.** `scripts/recalc/elementary.txt`, built by the door into `elementary.xlsx`, holds 1,111 formulas: a
Data sheet of the values read; a Functions sheet of 752, a column a function, the exact values, a ladder of rounded
ones, the kinds at each argument, the errors and their order, and the three columns that ask Excel, K, L and M, 105
formulas; a Readers sheet of 118, the lift read by `SUM`, `SUMPRODUCT`, `INDEX`, `ROWS` and `COLUMNS`, `FORMULATEXT` of
five and the consumers' shapes; and a Lift sheet of 232, a function over a range as Excel 365 reads it typed, and
fills. `elementary_calc.vla` is the door's record of it: 1,100 rows `agree` with the values the build wrote, ten are a
spill its neighbors block, `#SPILL!`, which holds no value, and one a whole column's, `(not-computed "a spill no plan
bounds")`. No number a formula spells is past 9.99999999999999E+307 in size, the greatest Excel lets one spell: the
fixture's first form spelled 1E+308 in five formulas, and Excel opened it by repair and took them out. Of the 1,001
formulas left in that save, 981 agreed with Excel's values. The second save, of the fixture as it stands, is
`elementary_saved.xlsx`, and `elementary_saved_calc.vla` the door's record of it: every formula kept, 1,082 rows
`agree`, the ten blocked spills among them, `#SPILL!` in both, the whole column's is `unchecked`, and 28 `differ`,
each named above and left out of the pin by name: sixteen sines and cosines and the two under 2^27, by Excel's pi;
the seven of 2^27 and past it; two whole powers; and the power at 1E+300.

**What it does not hold.** A text a locale reads; a union of references; a whole column read as arrays; a number
written with more than fifteen digits or past 9.99999999999999E+307; an argument or an answer under
2.2250738585072014E-308 in size but 0; an angle of 2^27 or more outside the column that asks; and a call of too few or
too many arguments, which Excel refuses at entry and the language answers `#VALUE!`, held by a unit test.

## Amendment of 2026-12-29: oracle 4's second engine, PROLOG's proofs (`PORT.18`)

Oracle 4 gains its second engine. `scripts/proofs/prolog.vla` holds PROLOG's proofs and is the reference's own
writing, never a hand's: `? VlaWritePrologProofs()` (`src/VLA_Tests_Query.bas`) runs the suite of the query engines
with a recorder set in `src/VLA_Prolog.bas`, keeps each run of the solver with what it was handed and what it
answered, and writes a proof a run, a run made twice written once, each read back from its own text and held before
it is written, and nothing unless the suite was green. Its first writing, the owner's of 2026-12-29: 855 runs, 831
of the suite's and 24 of the writer's own; 816 proofs; 35 runs that repeated an earlier one; and four not carried,
each named with its reason in the writer's report.

- **The proof.** `(test-prolog "<the assertion that followed the run>" (tables ...) (program #"..."#) <answer>
  (work N))`. The tables are written as `datalog.vla` writes them. The program is one text, a raw string, the
  characters `=PROLOG`'s first argument would be: a program read into forms and written out again is another text,
  and a refusal can be of the reading itself. The answer is one of `(rows HEADER ROW ...)` with `(kinds ...)`, the
  spill in the solver's one order under the query's variables; `(answer true)` or `(answer false)`, for a query that
  names no variable; or `(refuses <id>)` with `(says #"..."#)`, a refusal by its catalogued id and the words its cell
  shows after `#PROLOG! `. `(work N)` is on every proof.
- **What an implementation answers to.** Each cell of an answer as a text, character for character, so `"007"` and
  `7` are two answers; each cell's kind, `number`, `atom`, `text`, `compound` or `variable`; a refusal's id and its
  words whole; and the work its run spent, a unit a candidate tried, counted as the reference counts it. A port
  passes a proof only with the reference's work.
- **A number's text.** A number a goal computes, or a table's numeric cell, is the text `Str$` writes, fifteen
  digits, a fraction's leading zero restored. At 1E+15 and above that text carries an exponent, `1E+15`, which the
  next goal reads as an atom: `(number? X)` fails on it, and its kind is `atom`. 1E+14 is `100000000000000`, a
  number, and so are `0.0001` and `0.00001`, the smallest measured (the first writing's probes).
- **Two names for one range.** Where two defined names cover the range a table is given as, the table is named by the
  one first in the alphabet by its own name, the sheet's prefix aside, whichever was made first and whichever scope
  each has, and folded as any table's name is (measured six ways in the first writing). A spill with two is refused,
  `relation-spill-two-names`.
- **What no proof carries.** A program past 20,000 characters (two of the suite's, of 100,027 and 40,031 characters,
  which the suite holds alone); a run handed a table no proof's table can say, a cell of a number with an exponent or
  a rule or a compound among a predicate's clauses; a text holding a carriage return, a control character other than
  a tab and a line feed, or half a surrogate pair; and an error no catalogued refusal raised. A variable an answer
  leaves unbound is spelled as the reference renames it, with the step, `Y#3`, which a port carries with the work or
  names among its differences. A table's Boolean, error or date cell becomes a text in the reference, and no proof's
  table says a cell's type: a port's rule for those is held by the tests of its seam, not here.
- **The floors.** `tools/check_proofs.ps1` holds `prolog.vla` at 816 proofs and its clingo export at none: clingo is
  DATALOG's second lineage alone, and no PROLOG proof is exported. `TestPrologProofs`, inside `TestDSLs`, runs each
  proof on the shared judge and then holds what is PROLOG's own, after forty controls of the judge shown both ways,
  at the same floor. A test added, an answer meant to change, a goal's work moved or a refusal reworded moves the
  corpus: the writer runs again, and the floors rise with its count.
