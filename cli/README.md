# frazaro

**The Frazaro command line: English sentences in, spreadsheets out, with
nothing installed.**

Frazaro is a language for spreadsheet work. You write the steps of a
procedure as English sentences; Frazaro checks every sentence, refuses the
ones it cannot read, in words, and carries out the rest. In Excel it is an
add-in. Here it is one executable, `frazaro`, which

- translates a text file of sentences into VLA, the language's own form, and
  into the VBA the add-in would run;
- builds an `.xlsx` workbook from the sentences, the same bytes on every
  machine, and proves later that a workbook is that build;
- reads any workbook back as relations, says what differs between two
  workbooks, and lists where a workbook's risks are, all from the file, with
  no Excel on the machine;
- loads and proves a phrasebook, the file that teaches the language its
  sentences.

It depends on nothing outside the repository (its two crates, `frazaro-core`
and `vla-lang`, are its own), opens no network connection, executes nothing,
and writes no file but the one you name. It is the same engine as the add-in,
held to the same corpus of tests, so a sentence means the same thing at the
prompt as on the Frazaro tab, and is refused in the same words.

## Installing

```text
cargo install frazaro
```

needs a Rust toolchain of 1.75 or newer and downloads only the repository's
own two crates, `frazaro-core` and `vla-lang`, and nothing from anyone else.
From a clone of [the
repository](https://github.com/Spreadsheet-Company/Frazaro), `cargo build
--release --workspace` puts the same program at `target/release/frazaro`. The
repository's test suite builds and runs it on Linux on every push; it is
developed on Windows. The commands on this page are the same in PowerShell and
in a Unix shell.

Nothing else is needed. The two files the language is made of, the
**prelude** (its standard library) and the **phrasebook** `english.vla` (its
English sentences), are inside the executable, byte for byte the
repository's
[scripts/prelude.vla](https://raw.githubusercontent.com/Spreadsheet-Company/Frazaro/main/scripts/prelude.vla)
and
[scripts/polyglotta/english.vla](https://raw.githubusercontent.com/Spreadsheet-Company/Frazaro/main/scripts/polyglotta/english.vla),
and a command uses them unless `--prelude` or `--phrasebook` names other
files.

## Five minutes

Save these seven sentences as `hello.txt`:

```text
Put 5 into cell B2.
Put formula "=B2*2" into cell B3.
Put formula "=B2+B3" into rows 2 to 4 of column C.
Put formula "=IFS(B2>3,""big"",TRUE,""small"")" into cell D2.

Work on sheet Data.
Put "west" into cell A1.
Put 7 into cell B1 of sheet Output.
```

Each step says what it prints, so the walk doubles as a check that the
program you installed is the one this page describes.

1. **The version.** `frazaro version` prints `frazaro 0.16.0 (core abi 1)`:
   the release's version, which is the add-in's, and the number an embedding
   checks before calling the core.

2. **What the sentences mean.**

   ```text
   frazaro translate-vla hello.txt
   ```

   prints the program in VLA: `(dim vla-step Long)` and `(sub main ()` first,
   then each sentence under its line, `(at-line 1 (set! (range "b2") 5))` for
   `Put 5 into cell B2.`, the text the add-in writes, character for
   character. `frazaro translate-vba` with the same arguments prints `Option
   Explicit`, `Dim vla_step As Long` and `Public Sub main()` onward: the VBA
   the add-in would write into a module.

3. **A workbook.**

   ```text
   frazaro build hello.txt --out hello.xlsx
   ```

   prints `wrote hello.xlsx: 10972 bytes, sha256
   45D059BDE84E96A18E168DFE871FAE8B57C56C689E1FF66C9B4A115F865124E5` and
   nothing else. The digest is the file's: whoever builds these seven
   sentences with this version gets these bytes, on any machine, whether the
   file was saved with Windows or Unix line endings. Open it: a `Frazaro`
   sheet holds the sentences in column B with OK beside each, `Output` holds
   the values and formulas, each formula holding the value it computes, so
   that a viewer that calculates nothing still shows 15 in `C2`, `data` its
   one cell, and nothing asks to be enabled.

4. **The workbook proves its build.**

   ```text
   frazaro rebuild hello.xlsx
   ```

   prints `This workbook was built from these 7 sentences by Frazaro 0.16.0:
   yes.` and exits 0. Save the file from Excel and ask again: it is refused
   as a host's save, because Excel rewrites every part on save, by design.

5. **One file is written, and guarded.** Run step 3 again: `Refusing to
   write hello.xlsx: a file is already there, and it has not been changed.
   Add --replace to replace it, or name another file with --out.`, exit 1.

6. **The workbook read back as relations.** `frazaro reflect hello.xlsx`
   prints what the file holds, one form a line, in an order that never
   changes: `(sheet "Frazaro" visible)` and its two sister sheets, the
   `Frazaro.Build` name with its fingerprints, the sentences as `(cell
   "Frazaro" "B1" "Put 5 into cell B2.")` rows with an `"OK"` cell beside
   each, then `Output`'s two values and five formulas, each followed by what
   it refers to, `(formula "Output" "C3" "=B3+B4")` then `(refers "Output!C3"
   "Output!B3")` and `(refers "Output!C3" "Output!B4")`, since a filled
   formula shows in each cell as Excel shows it, and `(cell "data" "A1"
   "west")` last: 39 lines. Each formula has a `cell` row before it for the
   value the file holds, `(cell "Output" "C2" 15)` then `(formula "Output"
   "C2" "=B2+B3")`, the value the build computed; save the file from Excel
   and ask again, and the values are the ones Excel computed, which are the
   same. `frazaro reflect hello.xlsx --counts` prints counts and times alone,
   nothing from inside the file, and `frazaro reflect hello.xlsx --cone
   Output!C2` one line of counts for C2's cone: `cells 3 formulas 2 inputs
   1`, C2 itself, B3 that it adds and B2 that both read.

7. **Where the risks are.** `frazaro audit hello.xlsx` prints three lines:
   `(empty-reference "Output!C3" "Output!B4")`, then C4's to B4 and to B5.
   The third sentence filled `=B2+B3` down rows 2 to 4 of column C, past the
   two values in column B, so two of the three formulas add cells nothing
   holds. Nothing else: no constant typed over a formula, no inconsistent
   formula, no unused name, no hidden sheet, no link. `frazaro audit
   hello.xlsx --counts` prints the six counts alone.

8. **A sentence the language refuses.** Add `Set total to $5.` as a ninth
   line of `hello.txt` and translate it again: `I don't understand the
   character '$' - write the plain number (or 'Format ... as currency.' for
   display) (line 9)` on stderr, exit 1, the add-in's own words with the
   line.

9. **A sentence the writer cannot hold.** Make that line `Say "hello".`
   instead and build: `frazaro build writes only what a sheet can hold with
   nothing running: a value or a formula into a cell, a range or rows of a
   column, and which sheet it goes on. Line 9 asks for more: Say "hello".
   Nothing was written; run the program with the add-in, or take the
   sentence out.`, exit 1. The same program through `translate-vla` is fine:
   it is good English that needs the add-in's Run.

10. **A phrasebook of your own.** Save this as `own.vla`, one rule and its
    proof:

    ```text
    (english-vla
        "wobble {x:expr}"
        (debug-print {x}))
    (test-success
        "Wobble 5."
        (debug-print 5))
    ```

    `frazaro prove own.vla` prints `PASS 1/1`, and `frazaro load own.vla`
    prints `loaded: 1 rule, 0 macros, 1 test (0 expected fails) from
    own.vla`, the line the add-in's Load Phrasebook shows. Make the ninth
    line of `hello.txt` `Wobble 5.` and translate it with English and your
    phrasebook named in that order:

    ```text
    frazaro translate-vla hello.txt --phrasebook english.vla --phrasebook own.vla
    ```

    prints `(at-line 9 (debug-print 5))` under the other eight; `english.vla`
    here is the phrasebook inside the executable, since no file of that name
    is beside you. Without `--phrasebook own.vla` the ninth line is refused,
    `Don't understand: 'wobble 5.' No loaded sentence starts with 'wobble'
    ...`, and with `own.vla` alone the first line is, since `--phrasebook`
    names the whole list and English is no longer in it.

Two more steps need a clone of the repository, whose `scripts/build/` holds
these seven sentences under two comment lines as `fixture.txt`, built as
`fixture_golden.xlsx`, the golden the test suite holds the door to byte for
byte:

11. **Into a workbook of your own.**

    ```text
    frazaro build scripts/build/into.txt --into scripts/build/model.xlsx --out tour-into.xlsx
    ```

    prints `wrote tour-into.xlsx: 13698 bytes, sha256
    74A995BE286BA2DB7A6155F0B49D3F244D16E8E8F36A0F215F1BACCEA2091748`: the
    model's own sheets `Model` and `Notes` copied byte for byte, the
    sentences' `Frazaro`, `Output` and `checks` added, `Output!B1` reading
    `=Model!B3*Rate`. `frazaro rebuild tour-into.xlsx` prints `This
    workbook's Frazaro sheets were built from these 6 sentences by Frazaro
    0.16.0, into a workbook whose own sheets are not checked: yes.`

12. **What changed between two workbooks.**

    ```text
    frazaro diff scripts/build/fixture_golden.xlsx scripts/reflect/saved.xlsx
    ```

    compares the build golden with the copy Excel saved of it: one line,
    `(changed "Frazaro.Build" ...)` for the stamp Excel rewrote as
    `_xlfn._LONGTEXT`. The build's five formulas already hold the values
    Excel computed, spelled as Excel spells them, so nothing else differs,
    which is what saving a file should do. Two files that hold the same
    sheets, names, Tables and cells print nothing.

## The commands

| Command | What it prints |
|---|---|
| `frazaro translate-vla <program.txt> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...]` | the program in VLA |
| `frazaro translate-vba <program.txt> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...]` | the VBA the add-in would write into a module |
| `frazaro build <program.txt> [--prelude ...] [--phrasebook ...] --out <file.xlsx> [--into <model.xlsx>] [--replace]` | one line, the workbook's size and digest; the file is written |
| `frazaro rebuild <file.xlsx> [--prelude ...] [--phrasebook ...]` | one line: yes, this is that build, or no with why |
| `frazaro reflect <file.xlsx|.ods> [--looks] [--counts] [--cone <Sheet!A1> ...]` | the workbook as relations, or with its looks as the record prints it, or counts alone |
| `frazaro diff <old.xlsx|.ods> <new.xlsx|.ods> [--counts]` | what differs between two workbooks |
| `frazaro audit <file.xlsx|.ods> [--counts]` | where the risks are, one finding a line |
| `frazaro view <program.txt> --sheet <name> [--window <A1:F20>] [--prelude ...] [--phrasebook ...]` | one window of the program's build as the view record, the lines a viewport draws from |
| `frazaro load <phrasebook.vla> [--prelude <prelude.vla>] [--allow-raw]` | what the phrasebook holds, its proofs run |
| `frazaro prove <phrasebook.vla|folder> [--prelude <prelude.vla>] [--allow-raw]` | every failing proof, then `PASS n/n` or `FAIL k/n`; a distro folder proved whole, one line a book |
| `frazaro audit-phrasebook <phrasebook.vla ...|folder> [--prelude <prelude.vla>] [--allow-raw]` | every defect no proof shows, a line each, then `CLEAN` or `DEFECTS n`; a distro folder audited whole, one line a book |
| `frazaro diff-phrasebook [<old.vla>] <new.vla> [--over <base.vla> ...] [--old-over <base.vla> ...] [--readings <old_readings.txt>] [--prelude <prelude.vla>] [--old-prelude <prelude.vla>] [--allow-raw] [--counts] [--kept]` | what two phrasebooks read differently, a row a sentence: `changed`, `lost`, `moved` or `gained`; with `--kept`, exit 1 where one is `changed` or `lost`; with `--readings`, the older side is a file of readings |
| `frazaro compile <program.vla> [--prelude <prelude.vla>]` | a program already in VLA, compiled to VBA |
| `frazaro version`, `frazaro help` | the version; the usage text |

Every command that translates takes `--allow-raw`, explained below.

### What every command shares

- **Files in, text out.** The door reads the files it is named and prints
  the answer to stdout. The core sees text, or a workbook's bytes, and gives
  text back; the one file the door ever writes is `build`'s `--out`.
- **Built in.** The prelude and `english.vla` are inside the executable, so
  a command given neither flag below needs no file beside the program, and
  `frazaro build hello.txt --out hello.xlsx` is a complete command.
- **`--prelude <prelude.vla>`** names another standard library. `prove`
  looks beside the phrasebook and in its parent folder first, then uses the
  built-in one.
- **`--phrasebook <file.vla>`**, repeatable, names the whole list, in order:
  `english.vla` first, then an edition's dialect, then an organization's
  own, as the add-in loads them. `--phrasebook english.vla` with no such
  file beside you is the one inside the executable, so your own phrasebook
  over English is `--phrasebook english.vla --phrasebook own.vla` with one
  file. Each loads with its proofs run, and a failing proof refuses the
  load, as Load Phrasebook refuses it on the tab.
- **`--allow-raw`**, the consent a phrasebook with a `(raw ...)` form needs:
  the same checkbox the add-in and the web page ask. Without it such a
  phrasebook is refused by name. A phrasebook that requires a capability is
  refused always, since none can be granted yet.
- **Exit codes.** 0, the answer is on stdout. 1, a refusal: its words, the
  add-in's own, went to stderr, and nothing was written. 2, a usage error or
  a file that could not be read (the usage line, or `frazaro: cannot read
  ...`). 3, something this version declines to attempt (today only `prove`
  on an engine proof file).
- **Files** are UTF-8; a byte-order mark is dropped; line endings are left
  as they are, since the core and the add-in both leave them alone.

### `frazaro translate-vla` and `frazaro translate-vba`

```text
frazaro translate-vla <program.txt> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] [--allow-raw]
frazaro translate-vba <program.txt> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] [--allow-raw]
```

The program is a text file of sentences, one per line, a comment line
starting with `#`, a block indented by two spaces, exactly what the Frazaro
sheet's column B or a `<Frazaro>` section holds. `translate-vla` prints the
program's VLA, the text the add-in's own translator writes; in the
repository, `scripts/instructions.txt` translates to
`scripts/instructions_golden.vla` byte for byte, which the test suite holds.
`translate-vba` compiles that VLA with the prelude and prints the VBA the
add-in would write into a module, held to the `.vba` golden the same way.

A refusal is the sentence's own, with its line, on stderr, exit 1. Files it
cannot find are refused through the message catalogue: `Program file not
found: ...` (`english-program-file-not-found`), the prelude
(`vla-file-not-found`) and a phrasebook (`english-vocab-file-not-found`).

### `frazaro build`

```text
frazaro build <program.txt> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] --out <file.xlsx> [--into <model.xlsx>] [--replace] [--allow-raw]
```

The program is translated exactly as `translate-vla` translates it, then
written as a workbook at `--out`, the one file the door writes. The
`Frazaro` sheet holds the sentences in column B, exactly as written, with OK
beside each non-blank line in column C, in the add-in's own layout and
colours, so the file is a live workspace the moment the add-in is loaded.
The other sheets hold what a sheet holds with nothing running: a value or a
formula into a cell, a range, or rows of a column, on the sheet the program
names (`Work on sheet Data.`, `... of sheet Output`). A filled formula is
stored shared, as Excel stores one, unless it reads another sheet or holds
anything else a shared formula cannot, when each cell holds its own
formula, as Excel writes it; a newer function is stored under its file
prefix (`_xlfn.`); and each formula is stored as Excel 365 stores the same
text typed into a cell: as a dynamic-array formula wherever its legacy
reading could differ (a range or an array where one value is wanted, an
operator over many values, a function that answers an array, `IFS` and
`INDIRECT` by name), so no `@` appears, and as a legacy formula everywhere
else. An `@` typed before a reference, Excel's `SINGLE`, is written as Excel
writes it: left out of a legacy formula, `_xlfn.SINGLE` in a dynamic one; so
a formula meant to meet a range at its own cell says `@` or `SINGLE`, and
`=A1:A3` alone spills. Each formula the
declared subset computes holds its value, as a file a host saved holds the
values the host computed, so that a viewer or a script that calculates
nothing reads them; a formula outside the subset holds none, and the host
computes every formula when it opens the file. The workbook carries its
stamp, the defined name `Frazaro.Build`: the core's version and, for the
sentences, the prelude and each phrasebook, the SHA-256 of their
non-whitespace bytes.

The bytes are deterministic: the same sentences and the same core give the
same file on every machine (stored entries stamped 1980-01-01, a fixed part
order, no author and no date in the properties), which is what makes
`scripts/build/fixture_golden.xlsx` a golden and the web page's download the
same file. On success the door prints `wrote <out>: <n> bytes, sha256
<hex>`, the digest the web page shows beside its Download button.

With `--into <model.xlsx>`, the sentences' sheets are added to a workbook of
yours and written to `--out`; the model itself is never written. Every part
of the model is copied as the bytes it already is; only the workbook's sheet
list, names and calculation flag, its relationships, the content types and
the ends of its style lists are edited, so the model's own cells, strings,
theme and calculation chain are exactly what they were. A sentence may go to
one of the model's sheets but not write into it; new sheets' formulas read
the model's cells and names as any formula would, and hold no value, since
the build never reads the model's cells; the host computes them when it
opens the file. Building into a workbook an earlier build added sheets to
replaces those sheets.

Refusals, all exit 1 with nothing written: a file already at `--out`
without `--replace` (`build-output-exists`); a sentence that needs the
add-in's Run, quoted with its line (`build-not-representable`); a formula
that would reach outside the workbook on its own, `WEBSERVICE`, `HYPERLINK`,
a DDE link and their kin, named with its line and its sentence
(`build-formula-egress`, the same screen the add-in's two Run buttons
apply); a sheet a
sentence names that the program never made (`build-sheet-unknown`), or a
sheet name Excel would not take (`build-sheet-name-invalid`); a workbook too
large for the container (`build-workbook-too-large`); with `--into`, a file
that is not a workbook, an older `.xls` or an encrypted one, zip64, a broken
directory (`build-into-not-a-workbook`), a model that already has a
`Frazaro` sheet (`build-into-sheet-name-taken`), a sentence writing into one
of the model's own sheets (`build-into-model-sheet`), and a model that
cannot take a dynamic-array formula (`build-into-unsupported`). The
translation's own refusals come first, as in `translate-vla`.

### `frazaro rebuild`

```text
frazaro rebuild <file.xlsx> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] [--allow-raw]
```

Reads the sentences back out of a built workbook's `Frazaro` sheet, checks
the stamp against them and against the prelude and phrasebooks given, builds
the workbook again and compares the bytes whole, then prints one line:
`This workbook was built from these N sentences by Frazaro <version>: yes.`
(exit 0) or `... : no, <why>.` (exit 1), the why naming what differs: a
phrasebook given that is not the one the stamp names, a part whose bytes
changed. For a workbook built `--into` a model the line says `This
workbook's Frazaro sheets were built from these N sentences ..., into a
workbook whose own sheets are not checked`: the build's own sheets are
rendered again from what the stamp recorded of the model and compared part
by part; the model's own parts cannot be remade without the model.

A file that is not a build is refused (`rebuild-not-a-build`, exit 1) with
what it is: not a zip; parts no longer stored, so a host has saved it since,
which Excel does on every save; no stamp. That refusal is the design, not a
gap: a workbook anyone has saved is no longer the build.

### `frazaro reflect`

```text
frazaro reflect <file.xlsx|.ods> [--looks] [--counts] [--cone <Sheet!A1> ...]
frazaro reflect [--looks] --git <file.xlsx|.ods>
```

The workbook's file is read, never Excel: its sheets, names and Tables, then
every cell, sheet by sheet in tab order and cell by cell in row order,
printed as relations in the notation of the language's proof corpus, one
form a line, in an order that never changes, so that the output is a golden
and two readings of one file compare line for line:

```text
(sheet "Model" visible)
(sheet "Scratch" hidden)
(name "Rate" "0.2")
(table "Sales" "Data" "A1:B4")
(cell "Model" "B1" 1200)
(cell "Model" "B3" 400)
(formula "Model" "B3" "=B1-B2")
(refers "Model!B3" "Model!B1")
(refers "Model!B3" "Model!B2")
```

A `sheet` row's state is `visible`, `hidden` or `very-hidden`. A `name` row
holds what the name refers to as the file does, a name scoped to one sheet
spelled `Sheet!Name`; Excel's own `_xlfn.` placeholders are left out. A
`cell` row holds the value the file holds: a number as the file spells it,
a text, `true` or `false`, `(error "#DIV/0!")`, or `(date "...")` for an
ISO date cell; a date entered in Excel is its serial number. A `formula`
row holds the formula as the formula bar shows it, `=` first, the file's
`_xlfn.` prefixes dropped and a link to another workbook named by its file
(`=[Rates.xlsx]Sheet1!A1`, the spelling Excel shows while that book is
open; closed, Excel shows the path it resolved, which the file does not
hold); a formula filled down shows in each cell with its references moved,
as Excel shows it; an array formula shows in its first cell, its kind's
word after its text, `dynamic` for one Excel 365 spills and `array` for one
entered with Ctrl+Shift+Enter, and where its range holds more than its cell
a `spill` row after it names that range, each of whose other cells is a
`value` row, `(value "Model" "B2" 4)`, the value the file saved there, never
a `cell` row. After a formula come its `refers` rows, one per
distinct thing it refers to, sorted: a cell or a range qualified by its
sheet with its `$` marks dropped (`Model!B1`, `Data!A:A`), a name, a
structured reference, a 3D span or a reference into another workbook as
written (`Rate`, `Sales[Amount]`, `Model:Scratch!B1`,
`[Rates.xlsx]Sheet1!A1`), a spill as its cell with `#`, a `#REF!` as
`Model!#REF!`, and `(unreadable "INDIRECT")` or `(unreadable "OFFSET")` for
the two calls whose targets no reader can know from the text; the reading
inside such a call goes on, so `=OFFSET(B1,1,0)` refers to `Model!B1` and
is unreadable both. The reading of references is the add-in's own reader,
ported arm by arm and held to its golden. A formula cell has a `cell` row
only when the file holds its last computed value, so a workbook `frazaro
build` wrote and nothing has opened has `formula` rows alone for its
formulas, and the same workbook saved from Excel gains a `cell` row for
each. A formatted cell with nothing in it has no row. Two files are compared
by `diff` and the audit questions asked by `audit`, below, both over this
reading.

An OpenDocument spreadsheet (`.ods`) reads the same: its sheets in document
order, a sheet hidden by its table style, its named expressions (a
sheet-local one as `Sheet!Name`), its database ranges as `table` rows
(Calc's named rectangle with a header row, the nearest kin of a Table) and
every cell as the file holds it, a date or a time value under `date`, a
time as its ISO duration, an error where Calc marks one or where a formula
cell's text is an Excel error literal. A formula's OpenFormula text prints
as the formula bar shows it in Excel and in Calc alike:
`of:=SUM([.B1:.B2];[Data.A1])` is `=SUM(B1:B2,Data!A1)`, a sheet quoted by
the one rule, two sheets as a 3D span, a link's file in brackets, and
`COM.MICROSOFT.` dropped from a function's name, so the `refers` rows read
the same from either file and `frazaro diff model.xlsx model.ods` says
exactly what one format holds that the other cannot. The fixture's own
twin, `scripts\reflect\opendocument.ods`, differs from
`scripts\reflect\fixture.xlsx` in six rows: a very-hidden sheet that ODF
can only hide, a `#REF!` name it cannot spell, a Table column summed as a
plain range, a date held as a value where the package holds a serial, and
a sheet-local name held workbook-level, since Excel's reading of `.ods`
keeps no sheet-local name. Excel's own `.ods` writing reads too, its
`$$Name`, its `COM.MICROSOFT.SINGLE` as `@`, its error cells and its empty
rows repeated a million times; the twin as Excel saved it,
`scripts\reflect\opendocument_saved.ods`, is a fixture of all three
oracles, and its diff against the twin is what Excel's writing changes,
nine rows.

With `--counts`, nothing from inside the workbook is printed: one line a
sheet, by position, with its counts of cells, formulas, distinct formulas
(compared in R1C1 relative to their cells, so that a formula filled down
counts once), unreadable calls (`INDIRECT` and `OFFSET`) and array formulas,
the last row and column holding anything, the part's size and the time it
took to read, then one line for the workbook with its totals, names, Tables,
links to other workbooks and strings. This is for measuring a model whose
contents must not leave the machine; the lines can be pasted anywhere.

With `--functions`, one row per function the formulas call, most called
first, `(function "SUM" 1365)`, the number being the formula cells calling
it (a cell calling `SUM` twice counts once); counts alone, nothing of the
workbook's contents, so it can be run over anyone's models. This is the
instrument the recalculation subset grows by (KERNEL.6): a function enters
the subset `calc` computes with its measured frequency and a fixture, never
by taste.

With `--cone Sheet!A1`, once or more, a cell's cone is sized through the
file, one line a root with counts alone: the cells reached through every
reference, through names and Tables and across sheets, how many of them hold
formulas and how many are inputs, the blank cells referred to, the sheets
touched, the depth of the longest chain, where the cone is blind (`INDIRECT`
and `OFFSET`), the names and Tables resolved, the references into other
workbooks (counted, not followed), the `#REF!`s met and what the file does
not have. Excel's own Trace Precedents stops at the sheet boundary; this
does not. The root is the one address printed, because you typed it. A root
that is not a cell as `Sheet!A1` or `'Q1 Data'!A1`, or one naming no sheet,
exits 2.

With `--looks` (KERNEL.57), the workbook is printed as the view record
prints each of its sheets whole, so that a reflected workbook keeps its
looks and its rows load as a machine's or, behind a manifest, as a
cartridge's: the sheet, name and Table rows as above, then sheet by sheet a
block its `gridlines` row begins, the `column` rows of the sheet's extent
that have settings (a width as Excel reads it, in characters, `none` for
Excel's default; `hidden`; a format), its `row` rows (a height a person
set, in points, and `hidden`; a height Excel fitted to its text is none),
format 0 and every format its cells and columns use, then each cell's rows.
A format is the file's own cell format at its own index, spelled as the
record spells one, a property the workbook's default font has left unsaid,
each color resolved to six hex digits through the workbook's theme, its
tints and its palette, a number format as the file holds it and a built-in
one as Excel reads it in English. An OpenDocument file's looks (`.ods`) are
the same rows, read from its styles: a cell's style its own, else its row's
default, else its column's, up its chain to the `Default` style, the
formats numbered from that style in the order the file declares them, a
data style as a code in Excel's syntax, a width and a height from their
lengths at 96 dots to the inch, and the gridlines from its `settings.xml`.
A formula's saved value is a `value` row after the formula and a date its
serial number, as the record spells them, and a cell's `style` row follows
its rows, its `refers` rows last:

```text
(gridlines "Frazaro" off)
(column "Frazaro" "B" 72 shown 1)
(format 0 none general nowrap)
(format 1 "F7F4FC" text nowrap)
(cell "Frazaro" "B1" "Put 5 into cell B2.")
(style "Frazaro" "B1" 1)
(formula "Output" "B3" "=B2*2")
(value "Output" "B3" 10)
(refers "Output!B3" "Output!B2")
```

What the record cannot hold is left out of its row, the rest of the row
printed, and one line on stderr says how much was: a cell that keeps a
format and no value, a look the record has no word for (a raised text, an
outline, a pattern, a rotation, an indent, a diagonal, a run of rich text),
a conditional format the language does not compute, a row formatted whole. A
number format the language does not draw is printed as the file holds it,
and a load refuses it by name. With `--counts` beside it, each line gains
the looks' counts, the formats, the cells styled, each kind left out, a
sheet's `merged` ranges and its `conditional` rules, those `undrawn-rules`, those
`not-computed` and the `rule-cells` they answer for.

A workbook's conditional formats print as rows of their own, after the formats
and before the cells, each with the format it names, a format of its own past
the cell formats that says what the file's differential format says and no more:

```text
(format 12 (fill "FFE699") (font bold))
(conditional "Board" 1 "B2:J10" "=Lit!A1=1" 12 stop)
(conditional "Board" 2 "B2:J10" (cell greater "=5") none)
```

Each kind holding a formula of its own is that formula, a rule reading another
sheet from the sheet's extension as from its part, its formula printed and never
run. A file's tied priorities read as Excel reads them, in one element the later
first and of two elements the first, each moved up by as little as it can. A
rule whose formula a load would refuse, one calling a function the language does
not compute among them, is left out, counted and said, so that one rule does not
keep a workbook out; a load still refuses that row written by hand, as it refuses
that call in a cell. What Excel reads and does not draw of
a rule's format, a font's name and a vertical alignment, is left out and not
counted. Rules asking for more than the 1,048,576 cells a load keeps beside the grid's
each answer only inside their sheet's extent, which a record of the sheet whole shows, and
follow it as writes grow it, so that rules over whole columns cost what their sheets hold.

An `.ods` file's rules are the same rows: LibreOffice's own elements where a sheet
holds any, else the conditions on its cell styles, each over the cells naming its
style, as Excel's save writes them. A cell of such a file takes the style of the
first condition true over it and no other, so each of its rows stops. LibreOffice's
kinds over a text or an error are Excel's formula for their kin, its duplicates,
averages, ranks, scales, bars and icons the words below, and its dates are left out,
counted and said.

A color scale, a data bar, a set of icons, a top or bottom value, an average, a
duplicate and a value alone say no formula of their own and are rows of their own
words, which the language does not compute: a load takes each and plans nothing, it
draws nothing and stops nothing, a record prints it back and the writer writes it. The
note says how many, and `--counts` counts them under `undrawn-rules`:

```text
(conditional "Board" 3 "B2:J10" (color-scale (min) (percentile 50) (max) "F8696B" "FFEB84" "63BE7B") none)
(conditional "Board" 4 "B2:J10" (data-bar (min) (max) "638EC6" (length 5 95) no-value) none)
(conditional "Board" 5 "B2:J10" (icon-set "3Arrows" (percent 0) (percent 33 greater) (percent 67) reverse) none)
(conditional "Board" 6 "B2:J10" (top 10 percent) 12 stop)
(conditional "Board" 7 "B2:J10" (below-average equal) 12)
(conditional "Board" 8 "B2:J10" (above-average (deviations 1)) none)
(conditional "Board" 9 "B2:J10" (duplicate) 12)
(conditional "Board" 10 "B2:J10" (unique) none)
```

A stop says `(min)`, `(max)`, `(number 5)`, `(percent 33)`, `(percentile 50)` or
`(formula "=$A$1")`, a number's place holding a formula in its quotes, parsed and never
run. What a bar's twin in a file's extension adds, its negative color and its axis among
it, is counted under `unheld`, and a rule only the extension holds is left out, counted
under `not-computed`. What Excel's dialogs do not let a rule say, a load refuses and a
reader counts under `unheld`.

A merged range is a row of its own after a sheet's rules, `(merge "Report" "C6:E6")`,
from a package's `mergeCell` and an `.ods` file's spanning cell alike; one of no more
than a cell, or overlapping one before it, is left out and counted under `unheld`. It
moves no value, and a load prints each of its cells by the rules true at its first, or
its first alone where a sheet's merged cells by its rules pass 1,048,576.

Refusals, exit 1: a file that is not a workbook, with why
(`reflect-not-a-workbook`: not a zip, an older `.xls` or an encrypted one,
zip64, no workbook part, a damaged part, or an OpenDocument file that is
not a spreadsheet); a part this version refuses to read
(`reflect-xml-refused`: one declaring a `DOCTYPE` or an entity, which the
reader never expands, or markup that never closes); a shape this version
does not read, named with its part and cell (`reflect-unsupported`: a
data-table formula, a shared formula whose first cell is missing, a string
index past the table; under `--looks`, a cell or a column naming a cell
format past the styles part's list). The
reader streams, so the rows printed before a refusal stand on stdout. With
`--git` each row is one line and a refusal is a row (*Workbooks under git*,
below).

### `frazaro diff`

```text
frazaro diff <old.xlsx|.ods> <new.xlsx|.ods> [--by-address] [--counts]
frazaro diff [--by-address] --git <git's own arguments>
```

Two workbooks' files are read as `reflect` reads them and compared, and
what differs is printed one form a line, in an order that never changes, so
that the output is a golden too:

```text
(sheet-removed "Secret" very-hidden)
(sheet-added "Audit" visible)
(sheet-changed "Scratch" hidden visible)
(changed "Rate" "0.2" "0.25")
(changed "Sales" "Data!A1:B4" "Data!A1:B5")
(changed "Model!B1" 1200 1300)
(changed "Model!B3" (formula "=B1-B2" 400) 500)
(changed "Model!C1" (formula "=B1*2" 2400) (formula "=B1*2" 2600))
(changed "Model!H1" blank 1)
```

Sheets are matched by name, without case. A sheet in one file alone is one
row, with its state, and its cells are not listed, so a renamed sheet is a
removal and an addition; a matched sheet whose state changed is a
`sheet-changed` row. Every other difference is a `changed` row with the old
and the new side by side: first the names and Tables, by name (a name's
sides are what it refers to, a Table's its sheet and range, `blank` where
that file has none), then sheet by sheet in the new file's tab order and
cell by cell in row order, the cell spelled as a reference spells it, each
side a value as `reflect` prints one, `(formula "...")` for a formula whose
cached value the file does not hold, `(formula "..." value)` for one it
does, or `blank`. So a formula typed over by a constant reads `(changed
"Model!B3" (formula "=B1-B2" 400) 500)`, and a formula left alone whose
result moved reads as two values under one text. A cell counts as changed
when its formula's text or its value differs; numbers are compared as
numbers, so `800` and `800.0` are one value, and everything else by kind and
text, so a text `"5"` typed over the number `5` is a change. Two files that
hold the same sheets, names, Tables and cells print nothing. The exit code
is 0 whenever the comparison ran, rows or none: the rows are the answer.

A row or a column put in or taken out is one row, what a new one holds is
listed with the sheet's other cells, and what only moved with it is no change.
Two rows put in a ledger above row 6, and its row 8 taken out, print this for
that sheet:

```text
(row-removed "Ledger" 8)
(row-added "Ledger" 6)
(row-added "Ledger" 7)
(changed "Ledger!A6" blank "freight")
(changed "Ledger!B6" blank 1)
(changed "Ledger!C6" blank 400)
(changed "Ledger!D6" blank (formula "=B6*C6" 400))
(changed "Ledger!A7" blank "insurance")
(changed "Ledger!B7" blank 1)
(changed "Ledger!C7" blank 250)
(changed "Ledger!D7" blank (formula "=B7*C7" 250))
(changed "Ledger!D11" (formula "=SUM(D2:D10)" 2000) (formula "=SUM(D2:D10)" 2500))
(changed "Ledger!D13" (formula "=D4/$D$11" 0.25) (formula "=D4/$D$11" 0.2))
(changed "Ledger!B14" (formula "=B8" 30) (formula "=#REF!" (error "#REF!")))
```

A removed row or column is named as the old file has it, and everything else
as the new file has it. The old side of a `changed` row reads as Excel would
have rewritten it for the rows and columns that moved, so one text with two
values is a formula nobody touched, and two texts are an edit, or a formula
the edit should have moved and did not. Where a formula lost what it referred
to, the old side is the old file's own text. What a removed row or column held
is not listed, since its address is another cell's in the new file; `reflect`
of the old file has it.

The rows and columns that moved are worked out from the two files, the fewest
that explain them, and are told only where that leaves less to say than
comparing each cell with the one at its own address. So a sheet that was
sorted, or replaced, is compared by address, a row typed under the last one
fills blank cells, and a row taken out with another put in its very place
reads as that row changed. `--by-address` compares by address always.

With `--counts`, one line and nothing from inside either file: `diff:
sheets-removed 1 sheets-added 1 sheets-changed 1 names 3 tables 1 rows-removed
0 rows-added 0 columns-removed 0 columns-added 0 cells 17 compared 42 open 0.9
ms compared 1.8 ms`, `compared` being the cells either file holds on the
matched sheets, those of a removed row or column left out.

Refusals, exit 1, are the reader's (under `reflect`, above), raised for
whichever file raised them; the rows printed before one stand. Two files
are read and nothing is written.

### Workbooks under git

Git keeps a workbook as bytes and can say only that two versions differ. With
three lines of settings it answers in rows instead, for every workbook in a
repository. The first is a file in the repository, `.gitattributes`, saying
which files are workbooks:

```text
*.xlsx diff=workbook
*.xlsm diff=workbook
*.ods  diff=workbook
```

The other two each person types once, with `frazaro` on the path, since git
never takes a command from a repository it cloned:

```text
git config --global diff.workbook.command "frazaro diff --git"
git config --global diff.workbook.textconv "frazaro reflect --git"
```

The first answers `git diff`. With the ledger above as two commits of
`close.xlsx`, `git diff HEAD~1` prints its rows after one that names the file
and the contents of each version, by git's own ids:

```text
(file "close.xlsx" "a942ff2f50dd6932592c334add69525a4fd7e6ac" "a89eb05a0b86a6cf5912937f44f0194d29b80d30")
(row-removed "Ledger" 8)
(row-added "Ledger" 6)
(row-added "Ledger" 7)
(changed "Ledger!A6" blank "freight")
```

and so on. Beside the rows of `frazaro diff` there are these, each said under
its file's:

| Row | What happened |
|---|---|
| `(file "close.xlsx" "<old id>" "<new id>")` | begins each file; `.` where a version has no such file, zeros where it is not committed |
| `(workbook-added)`, `(workbook-removed)` | the file is in one version alone; its cells are not listed |
| `(file-renamed "old.xlsx" "close.xlsx")` | its path changed |
| `(file-unmerged "close.xlsx")` | a merge left two versions of it, and neither is the answer |
| `(refused "close.xlsx" "<why>")` | a version does not read, one with a password for example; every other file is still answered |
| `(changed-elsewhere "close.xlsx")` | the two differ, and in nothing these rows say: a look, a column's width, a macro |

The second setting gives git a text of each version, one fact a line, for the
commands that compare, search and blame by the line:

| Asked | Answered |
|---|---|
| `git blame --date=short close.xlsx` | who last changed each formula and each value, and when |
| `git log -S"=SUM(D2:D9)" -- close.xlsx` | the commits where a formula's text came or went |
| `git log -p -- close.xlsx` | the history, each commit's changed lines under it |
| `git grep --textconv "=B8" HEAD~1` | where a formula stands at a commit |
| `git show --textconv HEAD~1:close.xlsx` | the whole workbook as it was |

For the history in the first setting's rows, add `--ext-diff` to `git log -p`
or `git show`. With a format that is a row too, one command prints a
workbook's history as facts, which can be kept in a file and asked questions:

```text
git log -p --ext-diff --reverse --format="(commit %x22%h%x22 %x22%as%x22)" -- close.xlsx
```

What to know before relying on it:

- With `--git` every fact is one line. A character that would break the line,
  begin a terminal's command or turn the text's direction is spelled as a
  workbook's file spells it, `_x000A_` for a line's break, so a stranger's
  workbook cannot write to your terminal. Without the word, `diff` and
  `reflect` print a text as the file holds it, for a program to read back.
- A changed look is said and not shown. To see looks as lines, set
  `diff.workbook.textconv` to `frazaro reflect --looks --git` and ask `git diff
  --no-ext-diff`.
- By lines, a row inserted in a sheet moves every cell below it and each is
  shown, and `800` and `800.0` are two lines. `git diff` with the first
  setting has neither fault.
- A repository that says `*.xlsx binary` has turned the readers off. Say
  `*.xlsx diff=workbook` on a later line.
- Git can keep each text, which is worth it for large workbooks: `git config
  --global diff.workbook.cachetextconv true`. It keeps them past an update of
  `frazaro`, so after one, type `git update-ref -d
  refs/notes/textconv/workbook` in the repository.
- VBA modules are not read, and a website that shows a repository does not run
  either setting.

### `frazaro audit`

```text
frazaro audit <file.xlsx|.ods> [--counts]
```

The audit list: where a workbook's risks are, read from the file. Six
questions, each a walk over what `reflect` reads, one finding a line, in an
order that never changes:

```text
(typed-over "Review!B3" 61 "=A3*2")
(inconsistent "Review!C3" "=A3+2" "=A3+1")
(unused-name "Range1" "Data!$A$2:$B$4")
(empty-reference "Review!D1" "Review!Z9")
(hidden-sheet "Scratch" hidden)
(external-link "Model!E2" "[Rates.xlsx]Sheet1!A1")
```

A **typed-over constant** is a value whose nearest neighbours above and
below in its column both hold formulas that agree in R1C1; the row shows the
value and the formula those neighbours would have put there. An
**inconsistent formula** differs in R1C1 from two such neighbours that
agree; the row shows the formula as written and the neighbours'. A cell at
the top or bottom of a column, or between neighbours that disagree, is never
reported, so a finding is one worth acting on. An **unused name** is a
defined name no formula and no other name refers to (Excel's own `_xlnm.`
names, print areas and filter databases, and Frazaro's own marks, the build
stamp and the add-in's `VLAt_` names, are never reported). An **empty
reference** is a formula's reference to one cell, on a sheet the file has,
that holds nothing: a formatted blank counts, a range is never expanded. A
**hidden sheet** is what its `sheet` row says, and an **external link** is
a formula that reaches another workbook. The order is those six, and inside
each sheet by sheet in tab order and cell by cell in row order, names by
name. A workbook with nothing to report prints nothing, and the exit code is
0 either way: the findings are the answer. A seventh question, totals that
do not foot, is not asked yet.

With `--counts`, one line and nothing from inside the file: `audit:
typed-over 1 inconsistent 1 unused-names 2 empty-references 2 hidden-sheets
2 external-links 1 open 0.9 ms indexed 1.4 ms walked 0.3 ms`, the number
internal audit wants of a model it may not show.

Refusals, exit 1, are the reader's (under `reflect`, above); the whole file
is read before the first finding, so nothing is printed before one.

### `frazaro view`

```text
frazaro view <program.txt> --sheet <name> [--window <A1:F20>] [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] [--allow-raw]
```

The program is translated and built exactly as `build` builds it, into the
sheet model in memory, and nothing is written; one window of one sheet of
that model is printed as the view record, the lines a viewport draws from,
one form a line in the notation of the language's proof corpus, in an
order that never changes, so that the output is a golden. For the seven
sentences of `hello.txt` above:

```text
frazaro view hello.txt --sheet Output --window A1:F20
```

prints

```text
(sheet "Frazaro" visible)
(sheet "Output" visible)
(sheet "data" visible)
(window "Output" "A1:F20")
(extent "Output" "B1:D4")
(gridlines "Output" on)
(format 0 none general nowrap)
(cell "Output" "B1" 7)
(sentence "Output" "B1" 8)
(cell "Output" "B2" 5)
(sentence "Output" "B2" 1)
(formula "Output" "C2" "=B2+B3")
(value "Output" "C2" 15)
(sentence "Output" "C2" 3)
(formula "Output" "D2" "=IFS(B2>3,\"big\",TRUE,\"small\")")
(value "Output" "D2" "big")
(sentence "Output" "D2" 4)
(formula "Output" "B3" "=B2*2")
(value "Output" "B3" 10)
(sentence "Output" "B3" 2)
(formula "Output" "C3" "=B3+B4")
(value "Output" "C3" 10)
(sentence "Output" "C3" 3)
(formula "Output" "C4" "=B4+B5")
(value "Output" "C4" 0)
(sentence "Output" "C4" 3)
```

First every sheet of the model, in tab order; then the window as asked, its
sheet spelled as the model spells it; the sheet's `extent`, the rectangle
that holds its cells, or `none` for a sheet with nothing in it, so that a
viewport knows how far there is to scroll; whether the sheet shows
gridlines; a `column` row for each column of the window that has settings
(its width in characters or `none`, `shown` or `hidden`, its format or
`none`), which is how a window over the `Frazaro` sheet learns that its
column A is hidden and its columns B and C are wide and coloured; a
`format` row for format 0 and every format the window uses (the fill as
six hex digits or `none`, `general`, `text` or a code of Excel's in quotes
such as `"0.00"` (KERNEL.47), `wrap` or `nowrap`); then
the cells in row order, each as `reflect` prints the same cell of the
written file, a `cell` row for a value or a `formula` row for a formula's
text, followed by its `value` row for a formula (KERNEL.7), its `text`
row where its number draws under a code, the text Excel draws for it
(KERNEL.47), its `style`
row when its format is not 0 and its `sentence` row, the row of the
sentence that wrote it, which is the
program's line and the row of the `Frazaro` sheet that holds the sentence.
So `B1` holds 7 because of line 8, `Put 7 into cell B1 of sheet Output.`,
and `C2`, `C3` and `C4` hold the one filled formula of line 3, each with
its references moved as Excel shows them. A `cell` row is a value the
sentences put there; a `formula` row is text the host computes when the
file opens, and the record never shows one as the other. Since
recalculation landed (KERNEL.7) each formula row is followed by its
`value` row, the formula's value as the declared subset computes it,
spelled as a `cell` row's value is, or `(not-computed "<name>")` for a
formula that calls a function outside the subset, naming it, so a viewport
can show the value or the honest label; a program viewed without the model
its formulas read shows `#REF!` and `#NAME?` where the sheets and names are
missing, as Excel would.

Without `--window` the sheet's whole extent is shown: `frazaro view
hello.txt --sheet Frazaro` prints the room, both columns with their widths
and formats and every sentence with its OK mark, each by its own row. A
sheet's name is matched as Excel matches one, without case, and printed as
the model spells it. The record is drawn from the model, never from a
file, so `view` runs wherever `build` would and needs no `--out`; the same
record comes out of the engine's C surface as `frazaro_view`, for a
viewport to draw from.

Refusals, exit 1: a sheet the program does not make, naming the ones it
does (`view-sheet-unknown`); a window that is not a rectangle of cells, a
whole column or row included (`view-window-not-a-range`); and before
those, the translation's and the build's refusals, as in `build`. A
missing `--sheet` is a usage error, exit 2.

### `frazaro calc`

```text
frazaro calc <file.xlsx|.ods> [--counts | --shapes]
```

Recalculation (KERNEL.7): the workbook is read as `reflect` reads it into
the grid, every formula is computed in dependency order, and one row per
formula cell is printed, the sheet, the cell, the formula, the value
computed, the value the file holds, and a verdict, sheet by sheet in row
order, every cycle named first by its cells. A legacy array formula entered
with Ctrl+Shift+Enter over a block is computed once and its array laid into
the block, each cell its place, so each cell of the block is a row of its
own, its formula the block's, as Excel holds it at every cell (KERNEL.55):

```text
frazaro calc scripts\reflect\saved.xlsx
```

prints

```text
(calc "Output" "C2" "=B2+B3" 15 15 agree)
(calc "Output" "D2" "=IFS(B2>3,\"big\",TRUE,\"small\")" "big" "big" agree)
(calc "Output" "B3" "=B2*2" 10 10 agree)
(calc "Output" "C3" "=B3+B4" 10 10 agree)
(calc "Output" "C4" "=B4+B5" 0 0 agree)
```

The verdict is `agree` when the computed value and the saved one are the
same, two numbers to fifteen significant digits, the precision Excel
documents for its arithmetic, their fifteen digits as each spells them at
most one unit of the last apart, and texts, truth values and errors exactly;
`differ` when both exist and are not; `unchecked` when there is nothing to
compare: a file with no saved values (one `build` wrote, which prints
`none`), or a formula that was not computed. The subset computed is chosen
by measurement, never by taste: the functions the two public spreadsheet
corpora use most that are arithmetic and logic over values (`IF`, `SUM`,
`AVERAGE`, `ROUND`, `SUMIF`, `COUNTIF`, `AND`, `OR`, `MIN`, `MAX`,
`ISNUMBER`, `ISBLANK`), the ones a game's rule needs on day one (`NOT`,
`ABS`, `INT`, `MOD`, `ROW`, `COLUMN`, `CHOOSE`, `SIN`), `IFS` on its
fixture, the lookups (`INDEX`, `MATCH`, `XMATCH`, `VLOOKUP`, `HLOOKUP`,
`LOOKUP`, `XLOOKUP`) and the tests their misses are read by (`IFERROR`,
`IFNA`, `ISERROR`, `ISNA`) on theirs, the text functions (`CONCATENATE`,
`CONCAT`, `TEXTJOIN`, `LEFT`, `RIGHT`, `MID`, `LEN`, `FIND`, `SEARCH`,
`SUBSTITUTE`, `REPLACE`, `UPPER`, `LOWER`, `PROPER`, `TRIM`, `REPT`,
`EXACT`, `VALUE`, `T`, `N`, `UNICODE`, `UNICHAR`, `CHAR`, `CODE`, `TEXT`) on
theirs, a text counted as Excel counts it, an emoji one character, the date
functions (`DATE`, `YEAR`, `MONTH`, `DAY`, `WEEKDAY`, `EOMONTH`, `EDATE`,
`DAYS`, `NETWORKDAYS`, `WORKDAY`, `TIME`, `HOUR`, `MINUTE`, `SECOND`,
`DATEDIF`, `YEARFRAC`, `WEEKNUM`) on theirs, over Excel's 1900 calendar, a
workbook of the 1904 system showing them `(not-computed "the 1904 date
system")`, the aggregates by criteria (`SUMIFS`, `COUNTIFS`, `AVERAGEIF`,
`AVERAGEIFS`, `MAXIFS`, `MINIFS`, `SUBTOTAL` and the database functions
`DSUM`, `DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`, `DPRODUCT`,
`DSTDEV`, `DSTDEVP`, `DVAR`, `DVARP`) and the aggregates `SUBTOTAL` names
(`COUNT`, `COUNTA`, `PRODUCT`, `STDEV`, `STDEV.S`, `STDEVP`, `STDEV.P`,
`VAR`, `VAR.S`, `VARP`, `VAR.P`) on theirs, a row the file hides passed by
at `SUBTOTAL`'s 101 to 111 and its 1 to 11 over one showing `(not-computed
"a row a filter may hide")`, the array functions (`SEQUENCE`, `FILTER`,
`SORT`, `SORTBY`, `UNIQUE`, `TRANSPOSE`, `SUMPRODUCT`, `MMULT`, `ROWS`,
`COLUMNS` and the shapers `CHOOSECOLS`, `CHOOSEROWS`, `TAKE`, `DROP`,
`HSTACK`, `VSTACK`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`, `EXPAND`) on
theirs, with array constants (`{1,2;3,4}`) and `:` between two expressions
that answer references (`A1:INDEX(A:A,5)`), `ISFORMULA` and `FORMULATEXT`
on theirs, a cell's formula read by its reference, a text Excel 365 may show
with an `@` showing `(not-computed "a formula Excel shows with @")`, the
information functions (`ISNUMBER`, `ISTEXT`, `ISNONTEXT`, `ISLOGICAL`, `ISBLANK`,
`ISERR`, `ISREF`, `ISEVEN`, `ISODD`, `ERROR.TYPE`, `TYPE`, `NA`) on theirs, `ADDRESS`
on its own, a cell's address as a text, an address in R1C1 showing
`(not-computed "an address in R1C1")`, `BITAND`, `BITOR` and `BITXOR` on
theirs, over whole numbers below 2^48, the elementary functions (`COS`, `EXP`,
`LN`, `LOG`, `LOG10`, `SQRT`, `PI`, `POWER`) on theirs, each the double nearest
its true value as `SIN` and `^` are, a negative number's odd root as Excel
takes it, `(-8)^(1/3)` being -2, and the
comparisons, the
arithmetic, `&` and `%`, with Excel's coercions and its eight error values,
`#CALC!` among them. A comparison and a criterion hold two numbers equal to
fifteen significant digits equal, `=0.1+0.2=0.3` TRUE as in Excel, where a
lookup matches a number exactly, as Excel's do; two texts compare as Excel
orders them, punctuation before digits and digits before letters, an
accent after the plain letter, case aside, hyphens and apostrophes last,
and a comparison that a character Excel's save did not rank decides shows
`(not-computed "a character's order")`. A text a locale reads as a number
or a date, `"1,000"` or `"1/1/2026"`, shows `(not-computed "a locale's
number")` in arithmetic, `VALUE` and the date functions. A formula that
calls anything else shows `(not-computed "LARGE")` with the function
named, a cell that reads it inherits the label. A range where one value is
wanted is met at the formula's cell in a legacy formula, Excel's implicit
intersection, `#VALUE!` where the range holds no cell there and `#REF!`
for a reference spanning sheets; it is read whole, as an array, in a
dynamic-array formula and in a legacy array formula, entered with
Ctrl+Shift+Enter, and in any formula inside an argument Excel reads as an
array (`SUMPRODUCT`'s, a lookup's vector). An operator, or a function of
one value, given an array computes at each of its values, Excel's lift.
An answer of many values is its first in a legacy formula and a legacy
array formula, and spills in a dynamic one: its values laid into the cells
beside and below it, each a row of its own with its anchor's text, the
extent the file saved held to it; `#SPILL!` where they would meet a value,
a formula, a merged range, a legacy array formula's block or the sheet's
edge, as Excel blocks one; `(not-computed "a spill meeting another")` for
two that may meet, which Excel settles by the order it computes them in,
and `(not-computed "a spill no plan bounds")` for one whose text bounds no
extent where the file saved none, or that answers past both. `A1#` is the
extent an anchor spilled into. An array of more than 1,048,576 values shows
`(not-computed "an array past the grid's limit")`. `SINGLE` is Excel's `@`,
meeting the range at the cell in a formula of either kind. A reference this
version does not read (a link into another workbook, a structured
reference) is named as written; a cell in a cycle shows `(not-computed cycle)`
and the cycle's cells come first as `(cycle "Sheet!A1" "Sheet!B1")`.
Nothing is ever claimed that was not computed. Exit 0 whenever the
calculation ran, agree or differ.

With `--counts`, one line of counts and times alone: formulas, computed,
not computed, cycles, agree, differ, unchecked, so that a model whose
contents must not leave the machine can still say how far the subset
reaches into it. Refusals, exit 1: the reader's, as in `reflect`.

With `--shapes`, nothing is computed: the workbook is planned as an
engine's machine plans a grid, and the plan is printed, its census
(KERNEL.30), so that what a model costs is read before anything computes
it. One `plan` row of totals comes first; then a `readers` row for each
sheet a change to which is followed, how many readers a changed cell of it
is checked against; then a `shape` row for each formula shape, a formula
filled or repeated over many cells: its first cell, its formula in R1C1,
its cells, the levels of the dependency order it spans (the first, the
last, how many, the most cells at one), its runs, the cells of one level
computed together (how many, their cells, the fewest and the most in one),
its cells computed one at a time, and the path each of its reads takes:

```text
frazaro calc scripts\reflect\saved.xlsx --shapes
```

prints

```text
(plan (shapes 3) (texts 3) (formulas 5) (levels 2) (runs 0) (lanes 0) (alone 5) (every-frame 0) (cycles 0))
(readers "Output" 4)
(shape 0 "Output" "C2" "=RC[-1]+R[1]C[-1]" (cells 3) (levels 0 1 2 2) (runs 0 0 0 0) (alone 3) (reads lookup))
(shape 1 "Output" "D2" "=IFS(RC[-2]>3,\"big\",TRUE,\"small\")" (cells 1) (levels 0 0 1 1) (runs 0 0 0 0) (alone 1) (reads lookup each) (calls "IFS") (unlowered form))
(shape 2 "Output" "B3" "=R[-1]C*2" (cells 1) (levels 0 0 1 1) (runs 0 0 0 0) (alone 1) (reads lookup))
```

The reads, each named by what it costs. A sheet is kept as an array where
its formulas read a range of it, or many cells computed together read its
cells as they move, and its cells stand close enough together (an engine's
previous frame is kept so too): `stride`, a cell of such a sheet read for
many cells at once as one slice of its numbers, or a range folded over its
rows' slices; `slot`, one cell of such a sheet read by its index; `array`,
a range of such a sheet walked by index; `lookup`, one cell found by its
place; `cells`, a range walked through its cells at each cell; `once`, a
cell every `$` holds, read once for many cells; `start`, a part the same at
every cell, compared once before the rest; `each`, a part computed at each
cell on its own, a defined name or a function such as `IFS`; `keyed`, a
range every `$` holds that a lookup or a criterion searches, the same at
every cell, by the index the cells share. `(calls ...)`
names the functions called at each cell, `(missing ...)` those not
computed, `(same k)` a shape whose formula an earlier shape already is,
`(every-frame ...)` a shape computed whenever anything is, since no change
is followed to it, and why, and `(unlowered ...)` a shape whose cells
computed one at a time an engine walks node by node, its formula holding
something its compiled form does not (a text, `&`, a form such as `IFS`, a
range where one value is wanted, two kinds compared, an array) or of a
kind that reads its ranges whole, a dynamic formula or a legacy array
formula, where every other such cell runs its formula compiled once. A
workbook is read as it is: a cycle, a function outside the subset and a
reference this version does not read are facts of the plan, never
refusals. Exit 0 whenever the plan ran; `--counts` and `--shapes` together
are a usage error, exit 2.

### `frazaro load`

```text
frazaro load <phrasebook.vla> [--prelude <prelude.vla>] [--allow-raw]
```

Loads a phrasebook through the core's loader as Load Phrasebook loads it,
with the door's two gates first: a required capability refuses always, and a
`(raw ...)` form refuses unless `--allow-raw` gives the consent. Every proof
in the phrasebook runs at load, and a failing one refuses the load with its
words. On success the line the add-in shows: `loaded: 312 rules, 232
macros, 769 tests (31 expected fails) from <file>`, followed by the
grammar's lint warnings when there are any. Exit 0, or 1 on a refusal.

### `frazaro prove`

```text
frazaro prove <phrasebook.vla|folder> [--prelude <prelude.vla>] [--allow-raw]
```

Every proof in the phrasebook is run as loading it in Excel runs it, every
failure is printed as the add-in would have refused it, and the last line is
`PASS n/n` (exit 0) or `FAIL k/n`, k passed of n (exit 1). The prelude is
`prelude.vla` beside the file or in its parent folder, which is how
`scripts/polyglotta/english.vla` finds `scripts/prelude.vla` in the
repository, else the one inside the executable; `--prelude` names another.
A load that refuses before its
proofs (a malformed rule, a library file with no rule and no proof) prints
the refusal and exits 1 with no verdict line. An engine proof file
(`scripts/proofs/datalog.vla` in the repository) is not attempted in this
version: `frazaro: 'prove' attempts a phrasebook's proofs; engine proofs are
not attempted in this version (PORT.9)`, exit 3, which the repository's
conformance runner reads as *not attempted*, never as passed. Today
`english.vla` is `PASS 800/800` and each dialect passes its own.

A folder holding `distro.vla` is a distro, the unit the build tools take
(`distros/english/README.md` says what one is and how to make your own),
and `frazaro prove <folder>` proves it whole: the base phrasebook alone,
then the overlay and each dialect loaded over the base, as the web page and
the add-in load them, one line a book, a library listed and not scored, and
the total last. In the repository:

```text
frazaro prove distros\english
```

prints

```text
english: PASS 800/800
dansk over english: PASS 20/20
deutsche over english: PASS 20/20
espanol over english: PASS 30/30
esperanto over english: PASS 20/20
francais over english: PASS 20/20
latin over english: PASS 20/20
pirate over english: PASS 20/20
alien: a library of macros, not scored
PASS 950/950
```

and exits 0; a book that fails prints its failures before its line and
turns the last line into `FAIL k/n`, exit 1. The manifest's prelude is the
prelude unless `--prelude` names another. A folder with no `distro.vla` is
refused naming the folder (`distro-manifest-missing`); a manifest this
version cannot read is refused naming what is wrong
(`distro-manifest-invalid`); a file the manifest names that is not there is
refused as a named file is.

### `frazaro audit-phrasebook`

```text
frazaro audit-phrasebook <phrasebook.vla> [<phrasebook.vla> ...] [--prelude <prelude.vla>] [--allow-raw]
frazaro audit-phrasebook <folder> [--prelude <prelude.vla>] [--allow-raw]
```

The phrasebook audit: the first thing the add-in's build asks of an
edition's phrasebooks, and it refuses to build on any line of it. The
phrasebooks load in the order given, as the add-in loads them, every proof
run, and the audit then looks for three defects that no proof shows:

- a rule whose every sentence an earlier rule reads, so that it can never
  fire; its proofs may still pass, where the earlier rule writes the same;
- a word of a rule that the expression before it would take (`plus` after an
  `{e:expr}` slot), so that the rule can never match;
- a word the engine drops, standing before a slot (`the {r:range}`), so
  that the slot takes whatever a sentence has in its place.

Each is one line after `AUDIT: `, in the add-in's words, and the last line
is `CLEAN` (exit 0) or `DEFECTS n` (exit 1). A load that refuses (a failing
proof, a rule that duplicates another without `override`, a malformed rule)
prints the refusal and exits 1 with no verdict line, so the one command is
the build's whole first gate. The prelude is the one inside the executable
unless `--prelude` names another.

`english.vla` with no such file beside you is the one inside the
executable, so a phrasebook of your own is audited over the shipped one
with one file:

```text
frazaro audit-phrasebook english.vla phrasebook.vla
```

Where its rule `stamp [cell] {r:cell}` stands after its rule `stamp [range]
{r:range}`, this prints

```text
AUDIT: pattern 'stamp [cell] {r:cell}': its own shape 'stamp|{cell}' (synthesized sentence: "stamp "x".") is claimed by an earlier rule, 'stamp [range] {r:range}' [from phrasebook.vla] - this rule can never fire for that shape
DEFECTS 1
```

and exits 1: a range's slot takes every cell, so the second rule reads
nothing. The other way round both are alive and the audit says nothing. It
asks each shape of a rule twice, first with every reference a name in
quotes, which any reference slot takes, then with a bare token of the
slot's own shape (`a1`, `a1:b2`), and reports the shape only when neither
sentence reaches its rule.

A folder holding `distro.vla` is audited as `prove` proves it: the base
phrasebook alone, then the overlay and each dialect over the base, one line
a book, the lines a book adds printed before its line, a library listed and
not audited, and the total last. In the repository:

```text
frazaro audit-phrasebook distros\english
```

prints

```text
english: CLEAN
dansk over english: CLEAN
deutsche over english: CLEAN
espanol over english: CLEAN
esperanto over english: CLEAN
francais over english: CLEAN
latin over english: CLEAN
pirate over english: CLEAN
alien: a library of macros, not audited
CLEAN
```

and exits 0.

### `frazaro diff-phrasebook`

```text
frazaro diff-phrasebook <old.vla> <new.vla> [--over <base.vla> ...] [--old-over <base.vla> ...] [--prelude <prelude.vla>] [--old-prelude <prelude.vla>] [--allow-raw] [--counts] [--kept]
frazaro diff-phrasebook <new.vla> [--over <base.vla> ...] [--prelude <prelude.vla>] [--allow-raw] [--counts] [--kept]
frazaro diff-phrasebook <new.vla> --readings <old_readings.txt> [--over <base.vla> ...] [--prelude <prelude.vla>] [--allow-raw] [--counts] [--kept]
```

What changed in a phrasebook. A proof holds one sentence somebody wrote
down to one translation; an edit to a rule may change what the rule makes
of a sentence nobody wrote down. So both phrasebooks load, each over the
books `--over` names in the order given, and every sentence either can be
asked is read by both: each shape of each rule made a sentence twice, as
`audit-phrasebook` makes them, once with every reference a name in quotes
and once with a bare token of its own shape (`a1`, `a1:b2`), and each
proof's sentence. A sentence the two read differently is one row, one form
a line: the kind, the sentence, and its two sides, the first phrasebook's
and then the second's.

| Row | The sentence |
| --- | --- |
| `(changed ...)` | both read it, and write different VLA |
| `(lost ...)` | the first read it, and the second refuses it |
| `(moved ...)` | both write the same, by another rule, and the rule that read it still stands in the second |
| `(gained ...)` | the first refused it, and the second reads it |

A side is `(read "<the rule's pattern>" <the VLA it wrote>)`, with `engine`
in the pattern's place where a form of the engine's own read the sentence
(`If`, `Repeat`, `Create`), or `(refused <the refusal's id>)`. What was
written is compared as a proof compares it, white space apart. The rows
stand by kind in the order of the table, and in each kind in the order
asked, which never changes, so the output is a golden too. A rule written
again in other words has not moved; a rule that lost a sentence to another
has, and that is how a rule starts to be a line of the audit.

A phrasebook of your own, before and after an edit, over the shipped one:

```text
frazaro diff-phrasebook before\phrasebook.vla phrasebook.vla --over english.vla
```

Where the edit made the word `cell` optional in `flag cell {r:cell}`, wrote
its template again, and took the rule `close month {n:expr}` out, this
prints

```text
(changed "flag cell \"x\"." (read "flag cell {r:cell}" (make-bold (range "x"))) (read "flag [cell] {r:cell}" (make-italic (range "x"))))
(changed "flag cell a1." (read "flag cell {r:cell}" (make-bold (range "a1"))) (read "flag [cell] {r:cell}" (make-italic (range "a1"))))
(changed "Flag cell B2." (read "flag cell {r:cell}" (make-bold (range "b2"))) (read "flag [cell] {r:cell}" (make-italic (range "b2"))))
(lost "close month 5." (read "close month {n:expr}" (debug-print 5)) (refused english-parse-error))
(gained "flag \"x\"." (refused english-parse-error) (read "flag [cell] {r:cell}" (make-italic (range "x"))))
(gained "flag a1." (refused english-parse-error) (read "flag [cell] {r:cell}" (make-italic (range "a1"))))
```

the third row a proof's sentence and the rest made from the rules' shapes.
With one phrasebook named, the first side is the books it stands over,
alone: `frazaro diff-phrasebook phrasebook.vla --over english.vla` prints
what the phrasebook adds to the shipped one and what it takes from it, and
with no `--over` every sentence it reads is a `gained` row. `english.vla`
with no such file beside you is the one inside the executable, here too.

With `--counts`, one line and nothing from inside either phrasebook:
`diff-phrasebook: changed 3 lost 1 moved 0 gained 2 asked 3345 loaded 66.3
ms compared 711.8 ms`, `asked` being the sentences read by both.

The exit code is 0 whenever the comparison ran, rows or none: the rows are
the answer. A phrasebook that does not load (a malformed rule, a duplicate
unmarked, a raw form without `--allow-raw`) is a refusal, exit 1. A failing
proof stops nothing here, since a phrasebook written for an older engine is
compared all the same: it is one note on stderr for each such book, and
`frazaro prove` says which proof. Both sides are read by this executable's
engine, so the rows are what the phrasebooks' texts change and never what
an engine's release did; `--readings`, below, is what sees that.

**Kept, as an exit code.** A sentence somebody wrote last month should mean
today what it meant then. With `--kept` the command exits 1 where a
sentence is `changed` or `lost`, after printing its rows or its counts as
before, and says the two counts on stderr:

```text
frazaro diff-phrasebook before\phrasebook.vla phrasebook.vla --over english.vla --kept
```

prints the six rows above, then `frazaro: 4 of the 3345 sentences asked are
read differently or refused now: 3 changed and 1 lost`, and exits 1. A
sentence that `moved` writes what it wrote, and one `gained` had no meaning
to keep, so neither fails. A script that holds a phrasebook to its last
version is this one line.

**An older side of its own.** `--over` puts both phrasebooks over the same
books. Where the older one stood over other books then, `--old-over` names
those, and `--old-prelude` the prelude it was read under, so that each side
is its own whole chain. This matters because a rule put into a base stands
before the rules of the book over it, and can take a sentence that book
read. So a phrasebook of your own is held across a new release of the
shipped one by naming it twice:

```text
frazaro diff-phrasebook phrasebook.vla phrasebook.vla --old-over before\english.vla --over english.vla --kept
```

Both words belong to the first of two phrasebooks, and with one named they
are a usage error.

**The older side as a record.** With `--readings` and one phrasebook, the
older side is no phrasebook but a file of readings, written when it was
current: a row a sentence,

```text
(asked "flag cell a1." (read "flag cell {r:cell}" (make-bold (range "a1"))))
(asked "close month 5." (read "close month {n:expr}" (debug-print 5)))
(asked "flag a1." (refused english-parse-error))
```

the sentence and one side as the rows above write a side. Each sentence the
file holds is read by the phrasebook, over the books `--over` names, and a
row is printed where the two sides differ; no other sentence is asked, so
a rule that is new shows only where it reads a sentence the file holds
as refused. The file says what was read
then by whatever engine read it, which is what two phrasebooks under one
executable cannot say: a release whose engine reads a sentence otherwise
shows as a `changed` row though no phrasebook was touched. The repository's
`scripts/polyglotta/english_readings.txt` is such a file, the add-in's own
reading of every sentence `english.vla` can make, and this is how a release
is held to the readings of the one before it. A line that is no reading
(the file's rows are exact, to the character) is said by its number, exit
2. This executable does not write such a file yet.

### `frazaro compile`

```text
frazaro compile <program.vla> [--prelude <prelude.vla>]
```

A program already written in VLA, compiled with the prelude: its VBA to
stdout, the text the add-in would write into a module. In the repository,
`scripts/instructions_golden.vla` less its stamp line compiles to
`scripts/instructions_golden.vba` whole. A missing program is
`vla-source-not-found`, a missing prelude `vla-file-not-found`; a compile
refusal is the compiler's own, exit 1.

### `frazaro version`, `frazaro help`

`version` (also `--version`, `-V`) prints `frazaro <version> (core abi N)`.
`help` (also no arguments, `--help`, `-h`) prints the usage text. A word that
is not a command exits 2 with `frazaro: '<word>' is not a command in this
version; 'frazaro help' lists the commands.`

## Not in this version

The usage text lists `check`, `run` and `ask` under *Not in this version*,
so that a reader who guesses a command learns where it is. Each is an item
of the repository's roadmap (`docs/BETA_ROADMAP.md`), and this page gains
its section when the item closes:

- **`frazaro ask <model.xlsx> "<question>"`**: a question in English over a
  workbook, answered from the file by the engines the add-in runs, the audit
  list's questions first (AXM.9, with PORT.9).
- **The engines in the core**: SQL, DATALOG, PROLOG and OPTIMIZE over tables,
  and `frazaro prove` attempting an engine proof file instead of exiting 3
  (PORT.9).
- **`frazaro run <program.txt> --into <model.xlsx>`**: a program carried out
  in memory against a workbook's cells, the interpreter over the sheet
  model, with a sentence that needs Excel itself refused by name (PORT.10).
- **`frazaro check`** over a repository of sentence files, the GitHub Action
  among the doors (PORT.11).

## If you use the add-in

| On the Frazaro tab | At the prompt |
|---|---|
| Validate Instructions (a refusal names its line) | `frazaro translate-vla` |
| Translate File to VLA, Translate File to VBA | `frazaro translate-vla`, `frazaro translate-vba` |
| Show me the VBA | `frazaro translate-vba` |
| Compile and Run, Interpret and Run | nothing runs here; `frazaro build` writes what a sheet holds without running |
| Load Phrasebook, and the consent it asks for a `(raw ...)` form | `frazaro load`, `--allow-raw` |
| the proofs Load Phrasebook runs | `frazaro prove` |
| Open CLI, one sentence at a time | the shell; the door takes files, so a one-line file is the sentence |
| nothing yet: the workbook as relations, the difference and the audit over the live workbook are roadmap items | `frazaro reflect`, `diff` and `audit`, from the file |
| `? VlaSelfTests()` in the Immediate pane | `cargo test --workspace`, then `powershell -File tools/prove.ps1 -Impl target/debug/frazaro` |

The web page in the repository's `web/` is the same core compiled to
WebAssembly behind a second door: its rows are the program, its *Download as
.xlsx* is `frazaro build` with the digest shown beside the button, and
`frazaro rebuild` says yes to what it downloads.

## For contributors

This page is the reference for the door, and the `USAGE` text in
`cli/src/main.rs` is its short form (`frazaro help`); when a command
changes, both change.

The add-in in the repository's `src/` is the reference implementation of
the language, and the goldens it wrote under `scripts/` are what this door
is held to, by the treaty in `conformance/README.md`:
`tools/prove.ps1 -Impl target/debug/frazaro` scores the door against it,
the corpus program translated and compiled, every phrasebook proved, both
build goldens built and `rebuild` run on each, the reflect fixtures read,
the diff pairs compared and the audit rows walked, the OpenDocument twin of
the fixture and Excel's save of it among the rows of all three; `31 passed,
0 failed, 2 not attempted, 1 library` today, the two not attempted being the
interpreter golden (PORT.10) and the engine proofs (PORT.9). `-Control`
first proves the runner on a fake door and a mutant. The checks under
`tools/` hold floors on it (`check_compile_prefix.ps1`,
`check_translate_prefix.ps1`, `check_prove_floors.ps1`,
`check_build_golden.ps1`, `check_reflect_golden.ps1`,
`check_diff_golden.ps1` and `check_audit_golden.ps1`, each taking
`-Impl`), and the `core` job of `.github/workflows/checks.yml` builds the
workspace, formats, lints and tests it, builds the wasm, and runs every one
of them on every push. Before a change to the door is committed: `cargo fmt
--all -- --check`, `cargo clippy --workspace --all-targets -- -D warnings`,
`cargo test --workspace`, and `powershell -File tools/run_checks.ps1`.

## Licence

Apache-2.0 AND MPL-2.0: the door's own code is Apache-2.0, and the
`english.vla` it carries is MPL-2.0, per file, so a phrasebook you write is
yours. The repository's `REUSE.toml` maps every file to its licence.
